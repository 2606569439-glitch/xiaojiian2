"""
小剪2 — WPS文案驱动的视频自动剪辑工具

核心方法: 双重对比
  1. 文案 (标准答案) → Qwen3 强制对齐到音频 → 得到脚本字的时间戳
  2. SenseVoice 转录 (实际说的话) → Qwen3 强制对齐到同一音频 → 得到转录字的时间戳
  3. difflib 对比两边文字 → SenseVoice有但文案没有的 = 多余内容 → 裁切
  4. 字间空隙 >1.5s → 静音裁切
  5. 保留区间 + 文案字幕 → FFmpeg 渲染

用法:
  python3 xiaojiian2.py --video <视频> --script <文案.docx/.wps> [--out <输出>] [--dir <工作目录>]

依赖:
  - Python: json, re, subprocess, sys, os, olefile, python-docx, difflib
  - Qwen3-ForcedAligner-0.6B (qwen_asr) — 需要单独的 venv
  - FFmpeg + ffprobe
  - SenseVoice Small (用于初始转录, 离线步骤)
"""
import json, re, subprocess, sys, os, argparse
from difflib import SequenceMatcher

# 默认路径（无参数时使用）
DEF_VIDEO = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯，物业怎么管？.mp4"
DEF_SCRIPT = '/home/共享文件夹/视频生产相关/原始视频/20260629锂电池进电梯，物业怎么管？.wps'
DEF_OUT = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯_OpenMontage_v9.mp4"
DEF_DIR = "/tmp/om_sensevoice"

args = argparse.ArgumentParser(description='小剪2 — 文案驱动的视频自动剪辑')
args.add_argument('--video', default=DEF_VIDEO)
args.add_argument('--script', default=DEF_SCRIPT)
args.add_argument('--out', default=DEF_OUT)
args.add_argument('--dir', default=DEF_DIR)
args = args.parse_args()

VIDEO = args.video
SCRIPT_FILE = args.script
OUT = args.out
DIR = args.dir
XIAOJIAN = "/home/共享文件夹/视频生产相关/小剪/.venv/bin/python3"

os.makedirs(DIR, exist_ok=True)

# ============================================================
# Step 1: 提取并清理文案 (.wps 或 .docx)
# ============================================================
print("=== Step 1: 文案 ===")

if SCRIPT_FILE.endswith('.wps'):
    import olefile
    ole = olefile.OleFileIO(SCRIPT_FILE)
    data = ole.openstream('WordDocument').read()
    text = data.decode('utf-16-le', errors='ignore')
elif SCRIPT_FILE.endswith('.docx'):
    from docx import Document
    doc = Document(SCRIPT_FILE)
    text = '\n'.join(p.text for p in doc.paragraphs)
else:
    # Assume plain text
    with open(SCRIPT_FILE) as f:
        text = f.read()

clean = []
for c in text:
    if '一' <= c <= '鿿' or c in '，。！？、；：""''（）《》…— \n\r\t0123456789%':
        clean.append(c)
script = ''.join(clean)

# 找到真正的开头 — 第一个有意义字符（只跳过明显的前导垃圾）
for keyword in ['培训管家', '锂电池进电梯']:
    start_pos = script.find(keyword)
    if 0 < start_pos < 50:
        script = script[start_pos:]
        break

for end_marker in ['聊聊。', '聊聊', '评论区聊聊', '怎么看', '聊聊哈']:
    idx = script.rfind(end_marker)
    if idx > 0:
        script = script[:idx + len(end_marker)]
        break
script = re.sub(r'\s+', '', script)
print(f"文案: {len(script)} 字符")

# 去标点版本(给 Qwen3)
script_nopunct = re.sub('[，。！？、；：“”‘’（）《》…—\\s%]', '', script)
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
opcodes = matcher.get_opcodes()
MIN_MATCH = 4
match_blocks = [m for m in match_blocks if m.size >= MIN_MATCH]

print(f"\n匹配块: {len(match_blocks)}")
for m in match_blocks[:5]:
    wps_slice = sc_text[m.a:m.a+m.size]
    sv_slice = sv_text[m.b:m.b+m.size]
    print(f"  WPS[{m.a}:{m.a+m.size}] → SV[{m.b}:{m.b+m.size}] "
          f"\"{wps_slice[:20]}\" ↔ \"{sv_slice[:20]}\"")

# ============================================================
# Step 4: 基于WPS对齐质量构建保留区间
# 核心原理: WPS字对齐密度正常(>2.5字/秒) → Qwen3有信心 → 讲者在念稿 → 保留
#           密度偏低(<2.0字/秒) → Qwen3在勉强拉伸对齐 → 讲者卡壳/跑题 → 裁切
# ============================================================
print("\n=== Step 4: 对齐质量分析 ===")

WINDOW = 15        # 滑动窗口字数
MIN_DENSITY = 2.0  # 最低正常密度 (字/秒)

n = len(sc)
density = []
for i in range(n):
    half = WINDOW // 2
    w_s = max(0, i - half)
    w_e = min(n, i + half + 1)
    span = sc[w_e-1]['end'] - sc[w_s]['start']
    if span > 0:
        density.append((w_e - w_s) / span)
    else:
        density.append(0)

bad = [d < MIN_DENSITY for d in density]

# 输出密度统计
bad_count = sum(bad)
print(f"WPS对齐: {n}字, 低质量(<{MIN_DENSITY}字/秒): {bad_count}字 ({100*bad_count/n:.1f}%)")

# ============================================================
# Step 4b: SV自重复检测 — 用insert块验证嘴瓢
# ============================================================
MIN_REPEAT = 6
MAX_GAP_S = 30

repeat_count = 0
used_sv = set()
for i in range(len(sv_text) - MIN_REPEAT):
    if i in used_sv:
        continue
    t1 = sv_expanded[i]['start']
    best_j, best_len = -1, 0

    for j in range(i + MIN_REPEAT, len(sv_text)):
        t2 = sv_expanded[j]['start']
        if t2 - t1 > MAX_GAP_S:
            break
        ml = 0
        while (i + ml < len(sv_text) and j + ml < len(sv_text)
               and sv_text[i + ml] == sv_text[j + ml]):
            ml += 1
        if ml > best_len:
            best_len = ml
            best_j = j

    if best_len >= MIN_REPEAT:
        # 验证: 第一遍必须与difflib insert块重叠 (SV有WPS没有)
        cut_s = sv_expanded[i]['start']
        cut_e = sv_expanded[best_j]['start']
        has_overlap = False
        for tag, i1, i2, j1, j2 in opcodes:
            if tag == 'insert' and j2 - j1 >= 4:
                ins_s = sv_expanded[j1]['start']
                ins_e = sv_expanded[j2-1]['end']
                if cut_s - 0.5 <= ins_e and cut_e + 0.5 >= ins_s:
                    has_overlap = True
                    break
        if has_overlap:
            for w_i, c in enumerate(sc):
                if cut_s - 0.3 <= c['start'] <= cut_e + 0.3:
                    if not bad[w_i]:
                        bad[w_i] = True
            repeat_count += 1
            for k in range(i, best_j):
                used_sv.add(k)

print(f"SV自重复: {repeat_count} 处 (insert块验证)")

# 构建保留段: 连续高质量字序列
raw_segs = []
i = 0
while i < n:
    if bad[i]:
        i += 1
        continue
    seg_start = i
    while i < n and not bad[i]:
        if i + 1 < n and sc[i+1]['start'] - sc[i]['end'] > 1.5:
            i += 1
            break
        i += 1
    seg_end = i
    t_s = sc[seg_start]['start']
    t_e = sc[seg_end-1]['end'] if seg_end > seg_start else t_s
    raw_segs.append((t_s, t_e))

# 合并: 间隙<2.5s合并
raw_segs.sort()
segments = []
for s, e in raw_segs:
    if segments and s - segments[-1][1] < 2.5:
        segments[-1] = (segments[-1][0], max(segments[-1][1], e))
    else:
        segments.append((s, e))

orig_dur = sc[-1]['end']
keep_dur = sum(e-s for s, e in segments)
print(f"原片: {orig_dur:.1f}s, 保留: {keep_dur:.1f}s, 裁切: {(1-keep_dur/orig_dur)*100:.1f}%")
print(f"段数: {len(segments)}")
for i, (s, e) in enumerate(segments):
    print(f"  [{i}] {s:.1f}s-{e:.1f}s ({e-s:.1f}s)")

# 裁切区间
print(f"\n裁切区间:")
for i in range(len(segments) - 1):
    gap_s = segments[i][1]
    gap_e = segments[i+1][0]
    if gap_e - gap_s > 0.3:
        cut_sv = [c for c in sv_expanded if gap_s <= c['start'] <= gap_e]
        cut_text = ''.join(c['char'] for c in cut_sv)[:80]
        print(f"  [{gap_s:.1f}s-{gap_e:.1f}s] ({gap_e-gap_s:.1f}s) \"{cut_text}\"")

# 闭环校验
missed = sum(1 for c in sc if not any(s-0.05 <= c['start'] <= e+0.05 for s,e in segments))
if missed > 0:
    # 把遗漏字合并到最近段
    for c in sc:
        t = c['start']
        if not any(s-0.05 <= t <= e+0.05 for s, e in segments):
            best_d = 999
            best_idx = -1
            for idx, (s, e) in enumerate(segments):
                d = min(abs(t-s), abs(t-e))
                if d < best_d:
                    best_d = d
                    best_idx = idx
            if best_idx >= 0:
                s, e = segments[best_idx]
                segments[best_idx] = (min(s, t-0.08), max(e, c['end']+0.08))
    # 重合并
    segments.sort()
    merged = []
    for s, e in segments:
        if merged and s - merged[-1][1] < 2.5:
            merged[-1] = (merged[-1][0], max(merged[-1][1], e))
        else:
            merged.append((s, e))
    segments = merged
    print(f"\n闭环校验: {missed}字遗漏 → 已合并到最近段")
else:
    print(f"\n闭环校验: 所有WPS字均在保留段内 ✓")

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
print(f"方法: WPS对齐质量 — 局部密度<{MIN_DENSITY}字/秒 → 裁切")
print(f"窗口: {WINDOW}字, 低质量: {bad_count}/{n}字")
print(f"原片: {orig_dur:.1f}s → 成片: {t_off:.1f}s (裁切 {(1-t_off/orig_dur)*100:.1f}%)")
print(f"段数: {len(segments)}, 字幕行: {len(ass_events)}")
print(f"输出: {OUT}")
