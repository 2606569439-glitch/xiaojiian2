"""
小剪2 — WPS文案驱动的视频自动剪辑工具

核心方法: 双重对比
  1. WPS 文案 (标准答案) → Qwen3 强制对齐到音频 → 得到脚本字的时间戳
  2. SenseVoice 转录 (实际说的话) → Qwen3 强制对齐到同一音频 → 得到转录字的时间戳
  3. difflib 对比两边文字 → SenseVoice有但WPS没有的 = 多余内容 → 裁切
  4. 字间空隙 >1.5s → 静音裁切
  5. 保留区间 + WPS文案字幕 → FFmpeg 渲染

依赖:
  - Python: json, re, subprocess, sys, os, olefile, difflib
  - Qwen3-ForcedAligner-0.6B (qwen_asr) — 需要单独的 venv (小剪/.venv)
  - FFmpeg + ffprobe
  - SenseVoice Small (用于初始转录, 离线步骤)
"""
import json, re, subprocess, sys, os, olefile
from difflib import SequenceMatcher

VIDEO = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯，物业怎么管？.mp4"
OUT = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯_OpenMontage_v9.mp4"
DIR = "/tmp/om_sensevoice"
XIAOJIAN = "/home/共享文件夹/视频生产相关/小剪/.venv/bin/python3"

# ============================================================
# Step 1: 提取并清理 WPS 文案
# ============================================================
print("=== Step 1: WPS 文案 ===")
wps_file = '/home/共享文件夹/视频生产相关/原始视频/20260629锂电池进电梯，物业怎么管？.wps'
ole = olefile.OleFileIO(wps_file)
data = ole.openstream('WordDocument').read()
text = data.decode('utf-16-le', errors='ignore')

clean = []
for c in text:
    if '一' <= c <= '鿿' or c in '，。！？、；：""''（）《》…— \n\r\t0123456789%':
        clean.append(c)
script = ''.join(clean)
start_pos = script.find('锂电池进电梯')
if start_pos > 0:
    script = script[start_pos:]
for end_marker in ['聊聊。', '聊聊', '评论区聊聊', '怎么看']:
    idx = script.rfind(end_marker)
    if idx > 0:
        script = script[:idx + len(end_marker)]
        break
script = re.sub(r'\s+', '', script)
print(f"WPS文案: {len(script)} 字符")

# 去标点版本(给 Qwen3)
script_nopunct = re.sub(r'[，。！？、；：""''（）《》…—\s%\-]', '', script)
with open(f"{DIR}/script_ref.txt", 'w') as f:
    f.write(script_nopunct)

# ============================================================
# Step 2: 双重对齐 — WPS脚本 + SenseVoice转录
# ============================================================
print("\n=== Step 2: 双重对齐 ===")

if not os.path.exists(f"{DIR}/script_aligned.json"):
    print("需要重新对齐WPS...")
    sys.exit(1)

if not os.path.exists(f"{DIR}/qwen3_alignment.json"):
    print("需要重新对齐SenseVoice...")
    sys.exit(1)

with open(f"{DIR}/script_aligned.json") as f:
    sc = json.load(f)
with open(f"{DIR}/qwen3_alignment.json") as f:
    sv = json.load(f)

# ============================================================
# Step 3: 展开多字token + difflib对比
# ============================================================
print("\n=== Step 3: difflib 双重对比 ===")

# 展开 SV 中的多字token (数字,如 "101"→"1","0","1")
sv_expanded = []
for c in sv:
    ch = c['char']
    if len(ch) == 1:
        sv_expanded.append(c)
    else:
        dur = c['end'] - c['start']
        per_char = dur / len(ch)
        for j, sub_ch in enumerate(ch):
            sv_expanded.append({
                "char": sub_ch,
                "start": round(c['start'] + j * per_char, 3),
                "end": round(c['start'] + (j+1) * per_char, 3),
            })

punct_set = set('，。！？、；：""''（）《》…—')
sc_text = ''.join(c['char'] for c in sc)
sv_text = ''.join(c['char'] for c in sv_expanded)

print(f"WPS对齐文本: {len(sc_text)} 字 (1:1 {len(sc)} 条目)")
print(f"SV展开文本: {len(sv_text)} 字 ({len(sv_expanded)} 条目)")

matcher = SequenceMatcher(None, sc_text, sv_text)
match_blocks = matcher.get_matching_blocks()
MIN_MATCH = 4
match_blocks = [m for m in match_blocks if m.size >= MIN_MATCH]

print(f"\n匹配块: {len(match_blocks)}")
for m in match_blocks[:5]:
    wps_slice = sc_text[m.a:m.a+m.size]
    sv_slice = sv_text[m.b:m.b+m.size]
    print(f"  WPS[{m.a}:{m.a+m.size}] → SV[{m.b}:{m.b+m.size}] "
          f"\"{wps_slice[:20]}\" ↔ \"{sv_slice[:20]}\"")

# ============================================================
# Step 4: 基于匹配块构建保留/裁切区间
# ============================================================
print("\n=== Step 4: 构建区间 ===")

opcodes = matcher.get_opcodes()
keep_intervals = []
cut_intervals = []

for tag, i1, i2, j1, j2 in opcodes:
    if tag == 'equal':
        if i2 > i1:
            t_s = sc[i1]['start']
            t_e = sc[i2-1]['end']
            keep_intervals.append(('equal', t_s, t_e, f'WPS[{i1}:{i2}]'))

    elif tag == 'delete':
        # WPS有，SV无 → 保留
        if i2 > i1:
            t_s = sc[i1]['start']
            t_e = sc[i2-1]['end']
            keep_intervals.append(('delete', t_s, t_e, f'WPS-only[{i1}:{i2}]'))

    elif tag == 'insert':
        # SV有，WPS无 → 裁切 (>=4字, >0.4s)
        if j2 > j1 and j2 - j1 >= 4:
            t_s = sv_expanded[j1]['start']
            t_e = sv_expanded[j2-1]['end']
            if t_e - t_s > 0.4:
                cut_text = sv_text[j1:j2]
                cut_intervals.append(('insert', t_s, t_e, f'SV-extra[{j1}:{j2}] "{cut_text[:30]}"'))

    elif tag == 'replace':
        # 两边都有但不同 → 保留
        if i2 > i1:
            t_s = sc[i1]['start']
            t_e = sc[i2-1]['end']
            keep_intervals.append(('replace', t_s, t_e, f'WPS[{i1}:{i2}]'))

keep_intervals.sort(key=lambda x: x[1])

merged_keep = []
for tag, t_s, t_e, info in keep_intervals:
    if merged_keep and t_s - merged_keep[-1][1] < 0.5:
        merged_keep[-1] = (merged_keep[-1][0], max(merged_keep[-1][1], t_e))
    else:
        merged_keep.append((t_s, t_e))

tag_counts = {}
for tag, i1, i2, j1, j2 in opcodes:
    tag_counts[tag] = tag_counts.get(tag, 0) + 1
print(f"Opcodes: {tag_counts}")

print(f"\n裁切 (SV独有): {len(cut_intervals)} 处")
for tag, t_s, t_e, info in cut_intervals:
    if t_e - t_s > 0.2:
        print(f"  [{t_s:.1f}s-{t_e:.1f}s] ({t_e-t_s:.1f}s) {info[:80]}")

# ============================================================
# Step 4b: 静音检测 — WPS对齐字间空隙 >1.5s
# ============================================================
print("\n=== Step 4b: 静音检测 ===")

MIN_SILENCE = 1.5
PAD = 0.3

for i in range(1, len(sc)):
    gap = sc[i]['start'] - sc[i-1]['end']
    if gap > MIN_SILENCE:
        cs = sc[i-1]['end'] + PAD
        ce = sc[i]['start'] - PAD
        if ce - cs > 0.3:
            ctx_before = sc_text[max(0,i-5):i]
            ctx_after = sc_text[i:min(len(sc_text),i+5)]
            cut_intervals.append(('silence', cs, ce, f'静音{gap:.1f}s "{ctx_before}|{ctx_after}"'))

silence_count = sum(1 for t, _, _, _ in cut_intervals if t == 'silence')
print(f"静音裁切: {silence_count} 处")
for tag, t_s, t_e, info in cut_intervals:
    if tag == 'silence':
        print(f"  [{t_s:.1f}s-{t_e:.1f}s] ({t_e-t_s:.1f}s) {info}")

# ============================================================
# Step 5: 构建最终保留区间 (segments)
# ============================================================
print("\n=== Step 5: 构建保留区间 ===")

all_cuts = []
for tag, t_s, t_e, info in cut_intervals:
    if t_e - t_s > 0.25:
        all_cuts.append((max(0, t_s - 0.15), min(sc[-1]['end'], t_e + 0.15)))

all_cuts.sort()

merged_cuts = []
for cs, ce in all_cuts:
    if merged_cuts and cs - merged_cuts[-1][1] < 1.0:
        merged_cuts[-1] = (merged_cuts[-1][0], max(merged_cuts[-1][1], ce))
    else:
        merged_cuts.append((cs, ce))

raw_segments = []
prev = 0.0
for cs, ce in merged_cuts:
    if cs > prev + 0.3:
        raw_segments.append((prev, cs))
    prev = ce
if sc[-1]['end'] > prev + 0.3:
    raw_segments.append((prev, sc[-1]['end'] + 0.5))

segments = []
for s, e in raw_segments:
    if segments and e - s < 2.0:
        segments[-1] = (segments[-1][0], e)
    else:
        segments.append((s, e))

orig_dur = sc[-1]['end']
keep_dur = sum(e-s for s, e in segments)
print(f"原片: {orig_dur:.1f}s, 保留: {keep_dur:.1f}s, 裁切: {(1-keep_dur/orig_dur)*100:.1f}%")
print(f"段数: {len(segments)}")
for i, (s, e) in enumerate(segments):
    print(f"  [{i}] {s:.1f}s-{e:.1f}s ({e-s:.1f}s)")

print(f"\n裁切: {len(merged_cuts)} 处")
for cs, ce in merged_cuts:
    cut_sv_chars = [c for c in sv_expanded if c['start'] >= cs-0.1 and c['end'] <= ce+0.1]
    cut_text = ''.join(c['char'] for c in cut_sv_chars)
    print(f"  [{cs:.1f}s-{ce:.1f}s] ({ce-cs:.1f}s) \"{cut_text[:80]}\"")

# ============================================================
# Step 5b: 闭环校验 — 确保WPS每个字都在保留区间内
# ============================================================
print("\n=== Step 5b: 闭环校验 ===")

missed = 0
recovered = 0
edge_missed = 0
for i, c in enumerate(sc):
    t = c['start']
    in_segment = any(s - 0.05 <= t <= e + 0.05 for s, e in segments)
    if not in_segment:
        missed += 1
        # 只恢复靠近段边界的遗漏字 (切边精度问题)
        # 深入裁切区内部的字 → Qwen3可能对齐到了错误take → 不恢复
        nearest_dist = min(
            min(abs(t - s), abs(t - e)) for s, e in segments
        ) if segments else 999
        if nearest_dist < 1.5:
            segments.append((t - 0.08, c['end'] + 0.08))
            recovered += 1
        else:
            edge_missed += 1

# 重排 + 合并相邻段
segments.sort()
merged_segs = []
for s, e in segments:
    if merged_segs and s - merged_segs[-1][1] < 1.0:
        merged_segs[-1] = (merged_segs[-1][0], max(merged_segs[-1][1], e))
    else:
        merged_segs.append((max(0, s), e))
# 短段合并到前段 (内容不丢)
final_segs = []
for s, e in merged_segs:
    if final_segs and (e - s < 0.8 or s - final_segs[-1][1] < 1.0):
        final_segs[-1] = (final_segs[-1][0], max(final_segs[-1][1], e))
    else:
        final_segs.append((max(0, s), e))
segments = final_segs

if missed > 0:
    print(f"校验: WPS字遗漏 {missed} 个 → 恢复 {recovered} 个, 跳过(深入裁切区) {edge_missed} 个")
    print(f"修正后: {len(segments)} 段")
    for i, (s, e) in enumerate(segments):
        print(f"  [{i}] {s:.1f}s-{e:.1f}s ({e-s:.1f}s)")
else:
    print("校验: WPS文案所有字均已保留 ✓")

# ============================================================
# Step 6: 字幕 → 来自 WPS 文案（有标点）
# ============================================================
print("\n=== Step 6: 字幕 ===")

script_chars_with_punct = []
a_idx = 0
for ch in script:
    if ch in punct_set:
        is_end = ch in '。！？'
        script_chars_with_punct.append((ch, None, is_end))
    else:
        if a_idx < len(sc):
            script_chars_with_punct.append((ch, a_idx, False))
            a_idx += 1
        else:
            script_chars_with_punct.append((ch, None, False))

script_to_aligned = []
a_idx = 0
for ch in script:
    if ch in punct_set:
        script_to_aligned.append((ch, None))
    else:
        if a_idx < len(sc):
            script_to_aligned.append((ch, a_idx))
            a_idx += 1
        else:
            script_to_aligned.append((ch, None))

MAX_CHARS = 13
subs = []
buf_chars = []
buf_start = None

for i, (ch, a_idx, is_end) in enumerate(script_chars_with_punct):
    if ch in punct_set:
        if ch in '。！？':
            if buf_chars:
                text = ''.join(buf_chars) + ch
                end_t = sc[script_to_aligned[i-1][1]]["end"] if i > 0 and script_to_aligned[i-1][1] is not None else buf_start + 1
                for j in range(i-1, -1, -1):
                    if script_to_aligned[j][1] is not None:
                        end_t = sc[script_to_aligned[j][1]]["end"]
                        break
                subs.append({"text": text, "start": buf_start, "end": end_t})
                buf_chars = []
                buf_start = None
        elif ch == '，' and len(buf_chars) >= MAX_CHARS - 2:
            if buf_chars:
                text = ''.join(buf_chars) + '，'
                end_t = sc[script_to_aligned[i-1][1]]["end"]
                subs.append({"text": text, "start": buf_start, "end": end_t})
                buf_chars = []
                buf_start = None
        continue

    if a_idx is None:
        continue

    if not buf_chars:
        buf_start = sc[a_idx]["start"]

    buf_chars.append(ch)

    if len(buf_chars) >= MAX_CHARS:
        text = ''.join(buf_chars)
        subs.append({"text": text, "start": buf_start, "end": sc[a_idx]["end"]})
        buf_chars = []
        buf_start = None

if buf_chars and len(buf_chars) >= 2:
    text = ''.join(buf_chars)
    last_aligned = script_to_aligned[-1][1]
    if last_aligned is not None:
        subs.append({"text": text, "start": buf_start, "end": sc[last_aligned]["end"]})

print(f"字幕行: {len(subs)}")
for s in subs[:12]:
    print(f"  [{s['start']:.1f}s] {s['text'][:55]}")

# ============================================================
# Step 7: ASS + SRT + 渲染
# ============================================================
print("\n=== Step 7: 渲染 ===")

def to_ass(sec):
    h, m = int(sec//3600), int((sec%3600)//60)
    return f"{h}:{m:02d}:{sec%60:05.2f}"

ass_events, srt_events = [], []
t_off = 0.0

for seg_s, seg_e in segments:
    sd = seg_e - seg_s
    slines = [s for s in subs if s["start"] >= seg_s-0.1 and s["end"] <= seg_e+0.1]
    for s in slines:
        rs = s["start"] - seg_s + t_off
        re = max(s["end"] - seg_s + t_off, rs + 0.7)
        te = s["text"].replace('\\', '\\\\')
        ass_events.append(f"Dialogue: 0,{to_ass(rs)},{to_ass(re)},Default,,0,0,0,,{te}")
        srt_events.append((rs, re, s["text"]))
    t_off += sd

ass_path = f"{DIR}/subtitle_v9.ass"
hdr = """[Script Info]
Title: 小剪2
ScriptType: v4.00+
PlayResX: 1080
PlayResY: 1920
WrapStyle: 0

[V4+ Styles]
Format: Name, Fontname, Fontsize, PrimaryColour, SecondaryColour, OutlineColour, BackColour, Bold, Italic, Underline, StrikeOut, ScaleX, ScaleY, Spacing, Angle, BorderStyle, Outline, Shadow, Alignment, MarginL, MarginR, MarginV, Encoding
Style: Default,Noto Sans CJK SC,80,&H00FFFF&,&H000000&,&H000000&,&H80000000&,-1,0,0,0,100,100,0,0,1,2,2,2,40,40,230,1

[Events]
Format: Layer, Start, End, Style, Name, MarginL, MarginR, MarginV, Effect, Text
"""
with open(ass_path, 'w', encoding='utf-8') as f:
    f.write(hdr + '\n'.join(ass_events) + '\n')

with open(f"{DIR}/subtitle_v9.srt", 'w') as f:
    for i, (s, e, t) in enumerate(srt_events, 1):
        def sts(x):
            h, m = int(x//3600), int((x%3600)//60)
            return f"{h:02d}:{m:02d}:{int(x%60):02d},{int((x%1)*1000):03d}"
        f.write(f"{i}\n{sts(s)} --> {sts(e)}\n{t}\n\n")

# FFmpeg
ass_fixed = ass_path.replace('\\', '/').replace(':', '\\:')
vtrims, atrims = [], []
for i, (s, e) in enumerate(segments):
    vtrims.append(f"[0:v]trim=start={s:.6f}:end={e:.6f},setpts=PTS-STARTPTS[v{i}]")
    atrims.append(f"[0:a]atrim=start={s:.6f}:end={e:.6f},asetpts=PTS-STARTPTS[a{i}]")

vi = ''.join(f'[v{i}]' for i in range(len(segments)))
ai = ''.join(f'[a{i}]' for i in range(len(segments)))

fc = (
    ';\n'.join(vtrims + atrims) + ';\n'
    f"{vi}concat=n={len(segments)}:v=1:a=0[outv];\n"
    f"{ai}concat=n={len(segments)}:v=0:a=1[outa];\n"
    f"[outv]scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,setsar=1,"
    f"ass='{ass_fixed}'[finalv]"
)

probe = subprocess.run(
    ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_streams", VIDEO],
    capture_output=True, text=True
)
fps = 30
for s in json.loads(probe.stdout).get('streams', []):
    if s['codec_type'] == 'video':
        n, d = s.get('r_frame_rate', '30/1').split('/')
        fps = int(n) // int(d)

r = subprocess.run([
    "ffmpeg", "-y", "-i", VIDEO, "-filter_complex", fc,
    "-map", "[finalv]", "-map", "[outa]",
    "-c:v", "libx264", "-preset", "ultrafast", "-crf", "23",
    "-c:a", "aac", "-b:a", "128k",
    "-pix_fmt", "yuv420p", "-r", str(fps), OUT
], capture_output=True, text=True, timeout=600)

if r.returncode == 0:
    sz = os.path.getsize(OUT)/1024/1024
    print(f"成功! {sz:.1f}MB, {t_off:.1f}s, 裁切 {(1-t_off/orig_dur)*100:.1f}%")
else:
    print("失败:", r.stderr[-800:])
    sys.exit(1)

print(f"\n=== 小剪2 完成 ===")
print(f"方法: 双重对比 — WPS脚本 vs SenseVoice转录 → difflib → SV独有=裁切")
print(f"静音检测: {MIN_SILENCE}s 阈值, 保留 {PAD}s 过渡")
print(f"原片: {orig_dur:.1f}s → 成片: {t_off:.1f}s (裁切 {(1-t_off/orig_dur)*100:.1f}%)")
print(f"段数: {len(segments)}, 字幕行: {len(ass_events)}")
print(f"输出: {OUT}")
