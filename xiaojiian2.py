"""
小剪2 — WPS文稿绑定的视频自动剪辑工具
========================================
🔒 2026-07-01 v7 锁定版本 — 用户确认: "完全拿得出手了"
   修改前必须获得用户明确许可！
========================================

核心方法: 文稿编号绑定 (Step 1-4) + 小剪流式字幕 (Step 5-6)
  1. FunASR 全量转录原始音频 → 每个字有真实时间戳
  2. Qwen3 强制对齐 → 文稿字级精准时间戳 (~30ms)
  3. difflib 逐字对齐 WPS 文稿 ↔ ASR 转录 → 文稿编号绑定
  4. 裁切: wps_idx == -1 的字裁掉；小替换容错视为等价
  5. 字幕: build_char_stream (统一时间基准) + build_sentence 分组 + map_time 映射
  6. FFmpeg 渲染 → ASS 字幕叠加 + 封面封底拼接

用法:
  python3 xiaojiian2.py --video <视频> --script <文案.docx/.wps> [--out <输出>] [--dir <工作目录>]

依赖:
  - FunASR (transcribe_funasr) + Qwen3-ForcedAligner (align_script)
  - FFmpeg + ffprobe
  - Python: json, re, difflib, olefile, python-docx
"""
import json, re, subprocess, sys, os, argparse

# ── 默认路径 ──
DEF_VIDEO = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯，物业怎么管？.mp4"
DEF_SCRIPT = '/home/共享文件夹/视频生产相关/原始视频/20260629锂电池进电梯，物业怎么管？.wps'
DEF_OUT = "/home/共享文件夹/视频生产相关/原始视频/锂电池进电梯_OpenMontage_v10.mp4"
DEF_DIR = "/tmp/om_sensevoice"

args = argparse.ArgumentParser(description='小剪2 — 文稿编号绑定')
args.add_argument('--video', default=DEF_VIDEO)
args.add_argument('--script', default=DEF_SCRIPT)
args.add_argument('--out', default=DEF_OUT)
args.add_argument('--dir', default=DEF_DIR)
args.add_argument('--title', default='', help='顶部常驻标题')
args.add_argument('--presenter', nargs='*', default=['黎叔', 'MBA，十五年物企高管', '万物生咨询创始人'], help='主播信息，最多3行（名字 头衔 公司）')
args.add_argument('--cover', default='', help='封面图片 (PNG)')
args.add_argument('--endcard', default='', help='封底视频或图片')
args = args.parse_args()

VIDEO, SCRIPT_FILE, OUT, DIR = args.video, args.script, args.out, args.dir
# 根据视频文件名推导 ASR 缓存路径
_script_stem = os.path.splitext(os.path.basename(SCRIPT_FILE))[0]
SUBS_JSON = os.path.join(os.path.dirname(SCRIPT_FILE), f"_{_script_stem}_subs_wordlevel.json")

# 标题自动提取：去掉日期前缀（如20260703），其余作为标题
if not args.title:
    _title = re.sub(r'^20\d{4,6}', '', _script_stem).strip()
    if _title:
        args.title = _title
os.makedirs(DIR, exist_ok=True)

sys.path.insert(0, "/home/共享文件夹/视频生产相关/小剪")

PUNCT_SET = set('，。！？、；：""''（）《》…—')

# ══════════════════════════════════════════════════════════════
# Step 1: 加载 WPS 文稿
# ══════════════════════════════════════════════════════════════
print("=== Step 1: 加载文稿 ===")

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
    with open(SCRIPT_FILE) as f:
        text = f.read()

clean = []
for c in text:
    if '一' <= c <= '鿿' or c in '，。！？、；：""''（）《》…— \n\r\t0123456789%':
        clean.append(c)
wps_full = ''.join(clean)

# 去头尾
for keyword in ['培训管家', '锂电池进电梯']:
    start_pos = wps_full.find(keyword)
    if 0 < start_pos < 50:
        wps_full = wps_full[start_pos:]
        break
for end_marker in ['聊聊。', '聊聊', '评论区聊聊', '怎么看', '聊聊哈']:
    idx = wps_full.rfind(end_marker)
    if idx > 0:
        wps_full = wps_full[:idx + len(end_marker)]
        break
wps_full = re.sub(r'\s+', '', wps_full)

# 去掉标题行（标题作为overlay单独渲染，不在字幕中重复）
if args.title:
    _title_np = re.sub('[，。！？、；：“”‘’（）《》…—\\s%]', '', args.title)
    _wps_np = re.sub('[，。！？、；：“”‘’（）《》…—\\s%]', '', wps_full)
    _pos = _wps_np.find(_title_np)
    if _pos >= 0:
        # 找到标题在原文中的结束位置
        _char_count = 0
        _cut = 0
        for _i, _c in enumerate(wps_full):
            if _c not in PUNCT_SET and _c != '%':
                _char_count += 1
            if _char_count >= _pos + len(_title_np):
                _cut = _i + 1
                break
        wps_full = wps_full[_cut:].lstrip('。！？、；： \n\r\t')
        print(f"去掉标题后: {wps_full[:60]}...")

# 去标点版本 → difflib 对齐用
wps_nopunct = re.sub('[，。！？、；：“”‘’（）《》…—\\s%]', '', wps_full)
# 记录每个去标点字在原文中的位置
wps_np_to_full = [i for i, c in enumerate(wps_full) if c not in PUNCT_SET and c != '%']
print(f"文稿: {len(wps_full)} 字符 (含标点), {len(wps_nopunct)} 字 (纯文本)")

# ══════════════════════════════════════════════════════════════
# Step 2: 加载 FunASR 全量转录 (已有数据或重新转录)
# ══════════════════════════════════════════════════════════════
print("\n=== Step 2: FunASR 全量转录 ===")

if os.path.exists(SUBS_JSON):
    with open(SUBS_JSON, encoding='utf-8') as f:
        subs_data = json.load(f)
    funasr_raw = subs_data['funasr_chars']
    print(f"从缓存加载: {len(funasr_raw)} 字符")
else:
    from subtitle_engine import transcribe_funasr, extract_audio
    _video_stem = os.path.splitext(os.path.basename(VIDEO))[0]
    WAV = os.path.join(os.path.dirname(VIDEO), f"_{_video_stem}_audio.wav")
    if not os.path.exists(WAV):
        extract_audio(VIDEO, WAV)
    funasr_raw = transcribe_funasr(WAV)
    # 保存缓存供后续使用
    with open(SUBS_JSON, 'w', encoding='utf-8') as f:
        json.dump({'funasr_chars': [{'char': c[0], 'start': c[1], 'end': c[2]} for c in funasr_raw]}, f, ensure_ascii=False)

# 拆分: 有/无时间戳 + 标点/非标点
asr_np = []       # 非标点字，有时间戳 → difflib 对齐用
asr_np_full = []  # 非标点字，包含无时间戳的（标点附属）
for c in funasr_raw:
    if isinstance(c, dict):
        ch, s, e = c['char'], c.get('start'), c.get('end')
    else:
        ch, s, e = c[0], c[1], c[2]
    if ch not in PUNCT_SET and s is not None:
        asr_np.append({'char': ch, 'start': s, 'end': e})

asr_text = ''.join(c['char'] for c in asr_np)
asr_dur = asr_np[-1]['end'] if asr_np else 0
print(f"ASR 非标点字: {len(asr_np)}, 覆盖 {asr_dur:.1f}s")
print(f"ASR 前100字: {asr_text[:100]}")

# ══════════════════════════════════════════════════════════════
# Step 2.5: Qwen3 强制对齐 → 文稿字级精准时间戳 (~30ms精度)
# ══════════════════════════════════════════════════════════════
print("\n=== Step 2.5: Qwen3 强制对齐 (文稿→音频) ===")

from subtitle_engine import align_script, _flatten_qwen_chars, _arabic_to_chinese
from difflib import SequenceMatcher as QwenMatcher

# 确保 WAV 已提取
_video_stem = os.path.splitext(os.path.basename(VIDEO))[0]
WAV = os.path.join(os.path.dirname(VIDEO), f"_{_video_stem}_audio.wav")
if not os.path.exists(WAV):
    from subtitle_engine import extract_audio
    extract_audio(VIDEO, WAV)

QWEN_CACHE = os.path.join(os.path.dirname(SCRIPT_FILE), f"_{_script_stem}_qwen.json")
if os.path.exists(QWEN_CACHE):
    with open(QWEN_CACHE, encoding='utf-8') as f:
        qwen_data = json.load(f)
    qwen_flat = [(c['char'], c['start'], c['end']) for c in qwen_data]
    print(f"Qwen3 缓存加载: {len(qwen_flat)} 字")
else:
    qwen_raw = align_script(WAV, wps_full)
    qwen_flat = _flatten_qwen_chars(qwen_raw)
    with open(QWEN_CACHE, 'w', encoding='utf-8') as f:
        json.dump([{'char': c, 'start': s, 'end': e} for c, s, e in qwen_flat], f, ensure_ascii=False)
    print(f"Qwen3 对齐完成: {len(qwen_flat)} 字")

# 构建 Qwen3 时间戳映射: wps_nopunct_index → (start, end)
qwen_np_text = ''.join(c for c, _, _ in qwen_flat)
matcher_qwen = QwenMatcher(None, wps_nopunct, qwen_np_text)
qwen_ts = {}  # wps_nopunct_idx → (start, end)
for tag, i1, i2, j1, j2 in matcher_qwen.get_opcodes():
    if tag == 'equal':
        for offset in range(i2 - i1):
            if j1 + offset < len(qwen_flat):
                qwen_ts[i1 + offset] = (qwen_flat[j1 + offset][1], qwen_flat[j1 + offset][2])
    elif tag == 'replace':
        # 数字转换差异: WPS用阿拉伯数字, Qwen3用中文数字
        wps_chunk = wps_nopunct[i1:i2]
        wps_chunk_cn = _arabic_to_chinese(wps_chunk)
        qwen_chunk = qwen_np_text[j1:j2]
        # 构建 cn_pos → wps_chunk_pos 映射 (处理数字转换长度变化)
        cn_to_wps = []
        for m in re.finditer(r'\d+|\D', wps_chunk):
            token = m.group()
            if token.isdigit():
                cn_token = _arabic_to_chinese(token)
                for _ in cn_token:
                    cn_to_wps.append(m.start())
            else:
                cn_to_wps.append(m.start())
        inner = QwenMatcher(None, wps_chunk_cn, qwen_chunk)
        for itag, ii1, ii2, ij1, ij2 in inner.get_opcodes():
            if itag == 'equal':
                for offset in range(ii2 - ii1):
                    cn_pos = ii1 + offset
                    if cn_pos < len(cn_to_wps):
                        wps_pos = i1 + cn_to_wps[cn_pos]
                        qp = j1 + ij1 + offset
                        if qp < len(qwen_flat):
                            qwen_ts[wps_pos] = (qwen_flat[qp][1], qwen_flat[qp][2])

qwen_hits = len(qwen_ts)
print(f"Qwen3 时间戳映射: {qwen_hits}/{len(wps_nopunct)} 字 ({100*qwen_hits/max(1,len(wps_nopunct)):.1f}%)")


# ══════════════════════════════════════════════════════════════
# 🔒 Step 3: difflib 对齐 → 文稿编号绑定 [禁止修改]
# ══════════════════════════════════════════════════════════════
print("\n=== Step 3: 文稿编号绑定 ===")

from difflib import SequenceMatcher
matcher = SequenceMatcher(None, wps_nopunct, asr_text)
opcodes = matcher.get_opcodes()

REPLACE_TOLERANCE = 12  # 替换容错字数: 双方≤此值视为等价

bindings = []  # [{char, start, end, wps_idx, source}, ...]
for tag, i1, i2, j1, j2 in opcodes:
    if tag == 'equal':
        for k in range(j2 - j1):
            bindings.append({
                'char': asr_np[j1 + k]['char'],
                'start': asr_np[j1 + k]['start'],
                'end': asr_np[j1 + k]['end'],
                'wps_idx': i1 + k,
                'source': 'equal',
            })

    elif tag == 'replace':
        wps_len = i2 - i1
        asr_len = j2 - j1
        if wps_len <= REPLACE_TOLERANCE and asr_len <= REPLACE_TOLERANCE:
            # 小替换: 比例映射视为等价
            for k in range(asr_len):
                wpos = i1 + int(k * wps_len / asr_len) if wps_len > 0 else i1
                bindings.append({
                    'char': asr_np[j1 + k]['char'],
                    'start': asr_np[j1 + k]['start'],
                    'end': asr_np[j1 + k]['end'],
                    'wps_idx': min(wpos, i2 - 1),
                    'source': 'replace_small',
                })
        else:
            # 大替换: 讲者自由发挥，无法可靠绑定文稿编号
            for k in range(asr_len):
                bindings.append({
                    'char': asr_np[j1 + k]['char'],
                    'start': asr_np[j1 + k]['start'],
                    'end': asr_np[j1 + k]['end'],
                    'wps_idx': -1,
                    'source': 'replace_large',
                })

    elif tag == 'insert':
        # ASR 有、文稿没有 → 稿外内容
        for k in range(j2 - j1):
            bindings.append({
                'char': asr_np[j1 + k]['char'],
                'start': asr_np[j1 + k]['start'],
                'end': asr_np[j1 + k]['end'],
                'wps_idx': -1,
                'source': 'insert',
            })

    # 'delete': 文稿有、ASR 没有 → 讲者漏念，无音频，跳过

# 统计
total = len(bindings)
on_script = sum(1 for b in bindings if b['wps_idx'] >= 0)
off_script = total - on_script
print(f"绑定: {total} ASR字, {on_script} 稿内字, {off_script} 稿外字")

# 稿外字明细
insert_only = [b for b in bindings if b['source'] == 'insert']
replace_large = [b for b in bindings if b['source'] == 'replace_large']
print(f"  其中 insert(稿外): {len(insert_only)} 字")
print(f"  其中 replace_large(无法绑定): {len(replace_large)} 字")

# ── 重录检测: equal→insert 模式 (嘴瓢后重录) ──
# difflib 先匹配第一遍(嘴瓢)为equal, 第二遍(纠正)变insert被裁
# 检测到后交换: 裁equal(嘴瓢), 留insert(纠正)
retake_count = 0
i = 0
while i < len(bindings):
    if bindings[i]['source'] not in ('equal', 'replace_small'):
        i += 1
        continue
    # 收集一段稿内字
    eq_start = i
    eq_text = ''
    eq_wps = []
    while i < len(bindings) and bindings[i]['wps_idx'] >= 0:
        eq_text += bindings[i]['char']
        eq_wps.append(bindings[i]['wps_idx'])
        i += 1
    eq_end = i
    eq_dur = bindings[eq_end-1]['end'] - bindings[eq_start]['start'] if eq_end > eq_start else 0

    # 跳过间隙字(wps_idx=-1)，看后面是否紧跟着insert块
    gap_end = i
    while gap_end < len(bindings) and bindings[gap_end]['wps_idx'] < 0:
        gap_end += 1
    # 收集间隙中的 insert 字
    ins_start = i
    ins_text = ''
    while i < len(bindings) and bindings[i]['wps_idx'] < 0:
        if bindings[i]['source'] == 'insert':
            ins_text += bindings[i]['char']
        i += 1
    ins_end = i

    # 条件: equal块>=4字, insert块>=4字, 间隙<12s
    if len(eq_text) >= 4 and len(ins_text) >= 4 and ins_end > ins_start:
        time_gap = bindings[ins_start]['start'] - bindings[eq_end-1]['end'] if ins_start < len(bindings) else 99
        if time_gap < 12:
            s = SequenceMatcher(None, eq_text, ins_text)
            if s.ratio() > 0.6:
                # 校验: INSERT必须比EQUAL更接近WPS原文，才交换
                # 避免把"干净版→噪音重复版"误判为重录
                wps_text = ''.join(wps_nopunct[idx] for idx in eq_wps if 0 <= idx < len(wps_nopunct))
                eq_wps_ratio = SequenceMatcher(None, wps_text, eq_text).ratio()
                ins_wps_ratio = SequenceMatcher(None, wps_text, ins_text).ratio()
                if ins_wps_ratio > eq_wps_ratio:
                    for k in range(eq_start, eq_end):
                        bindings[k]['wps_idx'] = -1
                        bindings[k]['source'] = 'retake_bad'
                    n_eq = len(eq_wps)
                    ins_chars = [k for k in range(ins_start, ins_end) if bindings[k]['source'] == 'insert']
                    for ki, k in enumerate(ins_chars):
                        wpos = eq_wps[int(ki * n_eq / len(ins_chars))] if n_eq > 0 else eq_wps[0] if eq_wps else -1
                        bindings[k]['wps_idx'] = wpos
                        bindings[k]['source'] = 'retake_good'
                    retake_count += 1
                    i = eq_start
                    continue
    # 跳到间隙结束处继续
    if i < ins_end:
        pass  # i already at ins_end from the while loop

if retake_count > 0:
    on_script = sum(1 for b in bindings if b['wps_idx'] >= 0)
    off_script = total - on_script
    print(f"重录检测: {retake_count} 处 → 绑定更新为 {on_script} 稿内 / {off_script} 稿外")

# ══════════════════════════════════════════════════════════════
# 🔒 Step 4: 构建保留段 → 裁切 [禁止修改]
# ══════════════════════════════════════════════════════════════
print("\n=== Step 4: 构建保留段 ===")

# 找到连续的稿内字序列 (wps_idx >= 0)
raw_segments = []
i = 0
while i < len(bindings):
    if bindings[i]['wps_idx'] < 0:
        i += 1
        continue
    seg_start = i
    while i < len(bindings) and bindings[i]['wps_idx'] >= 0:
        i += 1
    seg_end = i
    t_s = bindings[seg_start]['start']
    t_e = bindings[seg_end - 1]['end']
    wps_start = bindings[seg_start]['wps_idx']
    wps_end = bindings[seg_end - 1]['wps_idx']
    raw_segments.append({
        't_start': t_s,
        't_end': t_e,
        'wps_start': wps_start,
        'wps_end': wps_end,
        'chars': seg_end - seg_start,
    })

# ── 🔒 裁切参数 [禁止修改] ──
SILENCE_GAP = 0.8
split_segments = []
for seg in raw_segments:
    seg_bindings = [(idx, b) for idx, b in enumerate(bindings) if seg['t_start'] <= b['start'] <= seg['t_end'] and b['wps_idx'] >= 0]
    if not seg_bindings:
        continue
    chunk_start_idx = 0
    for j in range(1, len(seg_bindings)):
        gap = seg_bindings[j][1]['start'] - seg_bindings[j-1][1]['end']
        if gap > SILENCE_GAP:
            chunk = seg_bindings[chunk_start_idx:j]
            split_segments.append({
                't_start': chunk[0][1]['start'],
                't_end': chunk[-1][1]['end'],
                'wps_start': chunk[0][1]['wps_idx'],
                'wps_end': chunk[-1][1]['wps_idx'],
                'chars': len(chunk),
            })
            chunk_start_idx = j
    # 最后一段
    chunk = seg_bindings[chunk_start_idx:]
    split_segments.append({
        't_start': chunk[0][1]['start'],
        't_end': chunk[-1][1]['end'],
        'wps_start': chunk[0][1]['wps_idx'],
        'wps_end': chunk[-1][1]['wps_idx'],
        'chars': len(chunk),
    })
raw_segments = split_segments

# 合并小间隙 (<2.5s)，不做最小段长过滤——稿内字一律保留
MERGE_GAP = 1.2
segments = []
for seg in raw_segments:
    if segments and seg['t_start'] - segments[-1]['t_end'] < MERGE_GAP:
        prev = segments[-1]
        prev['t_end'] = max(prev['t_end'], seg['t_end'])
        prev['wps_end'] = max(prev['wps_end'], seg['wps_end'])
        prev['chars'] += seg['chars']
    else:
        segments.append(seg)

orig_dur = asr_dur
keep_dur = sum(s['t_end'] - s['t_start'] for s in segments)
cut_dur = orig_dur - keep_dur
print(f"原片: {orig_dur:.1f}s → 保留: {keep_dur:.1f}s → 裁切: {cut_dur:.1f}s ({100*cut_dur/orig_dur:.1f}%)")
print(f"段数: {len(segments)} (合并间隙<{MERGE_GAP}s)")

# ── 裁切清单 (可审计) ──
print(f"\n── 保留段 ──")
for i, seg in enumerate(segments):
    wps_slice = wps_full[wps_np_to_full[seg['wps_start']]:wps_np_to_full[min(seg['wps_end'], len(wps_np_to_full)-1)]+1]
    print(f"  [{i}] {seg['t_start']:.1f}s-{seg['t_end']:.1f}s "
          f"({seg['t_end']-seg['t_start']:.1f}s, WPS[{seg['wps_start']}:{seg['wps_end']}]) "
          f"\"{wps_slice[:50]}\"")

print(f"\n── 裁切段 ──")
for i in range(len(segments) - 1):
    gap_s = segments[i]['t_end']
    gap_e = segments[i+1]['t_start']
    gap_dur = gap_e - gap_s

    # 收集裁切段中的稿外文字
    cut_asr = [b for b in bindings if gap_s <= b['start'] < gap_e]
    cut_text = ''.join(b['char'] for b in cut_asr)
    insert_chars = sum(1 for b in cut_asr if b['source'] == 'insert')
    replace_chars = sum(1 for b in cut_asr if b['source'] == 'replace_large')

    # 检查裁切段中是否有被牵连的稿内字
    caught_wps = [b for b in bindings if gap_s <= b['start'] < gap_e and b['wps_idx'] >= 0]

    reason_parts = []
    if insert_chars > 0:
        reason_parts.append(f"{insert_chars}字稿外")
    if replace_chars > 0:
        reason_parts.append(f"{replace_chars}字无法绑定")
    if caught_wps:
        wps_text = ''.join(b['char'] for b in caught_wps)
        reason_parts.append(f"牵连稿内字: \"{wps_text[:30]}\"")

    print(f"  [{gap_s:.1f}s-{gap_e:.1f}s] ({gap_dur:.1f}s, {len(cut_asr)}字) "
          f"{', '.join(reason_parts)}")
    if cut_text:
        print(f"    裁切内容: \"{cut_text[:100]}\"")

# 检查完全丢失的 WPS 段落 (delete块 >= 5字)
print(f"\n── 文稿缺失 (讲者未念) ──")
for tag, i1, i2, j1, j2 in opcodes:
    if tag == 'delete' and i2 - i1 >= 5:
        wps_slice = wps_full[wps_np_to_full[i1]:wps_np_to_full[min(i2-1, len(wps_np_to_full)-1)]+1]
        # 找到时间参考点
        ref_time = None
        if j1 < len(asr_np):
            ref_time = asr_np[j1]['start']
        elif j1 > 0 and j1 - 1 < len(asr_np):
            ref_time = asr_np[min(j1-1, len(asr_np)-1)]['end']
        print(f"  WPS[{i1}:{i2}] {i2-i1}字 \"{wps_slice[:80]}\""
              + (f" (约{ref_time:.1f}s处)" if ref_time else ""))

# ══════════════════════════════════════════════════════════════
# 🔒 Step 5: 字幕 — 小剪流式 (build_char_stream + build_sentence + map_time)
# ══════════════════════════════════════════════════════════════
print("\n=== Step 5: 字幕生成 (小剪流式) ===")

from subtitle_engine import build_char_stream
from subtitles import _ass_from_groups

# 转换 FunASR 为 tuple 格式
funasr_tuples = []
for c in funasr_raw:
    if isinstance(c, dict):
        funasr_tuples.append((c['char'], c.get('start'), c.get('end')))
    else:
        funasr_tuples.append((c[0], c[1], c[2]))

stream = build_char_stream(wps_full, qwen_flat, funasr_tuples)
print(f"字级流: {len(stream)} 字, 文稿字: {sum(1 for c in stream if c.get('source')=='script')}, 即兴字: {sum(1 for c in stream if c.get('source')=='adlib')}")

# ── 抄小剪 build_sentence 的分组逻辑 ──
_PUNCT = set("，。！？、；：")
_FILLER = set("呢啊呀吧嘛哦嘞啦哈嗯哎唉啧呵喔嗐了")
GAP_SPLIT = 0.5

groups = []
buf_text = ""
buf_start = None
buf_end = None

for ch in stream:
    c = ch["char"]
    ch_start = ch.get("start", 0)

    # 跳过孤立的 adlib 语气填充字
    if ch.get("source") == "adlib" and len(c) == 1 and c in _FILLER:
        if ch["end"] is not None:
            buf_end = ch["end"]
        continue

    # 字间间隔过大 → 强制断句
    if buf_end is not None and ch_start - buf_end > GAP_SPLIT and buf_text.strip():
        groups.append({"text": buf_text, "start": buf_start, "end": buf_end})
        buf_text = ""
        buf_start = None
        buf_end = None

    if buf_start is None:
        buf_start = ch["start"]

    buf_text += c
    if ch["end"] is not None:
        buf_end = ch["end"]

    if c in _PUNCT:
        if buf_text.strip():
            groups.append({"text": buf_text, "start": buf_start, "end": buf_end or ch["start"]})
        buf_text = ""
        buf_start = None
        buf_end = None

if buf_text.strip():
    groups.append({"text": buf_text, "start": buf_start, "end": buf_end or buf_start})

# 后处理：组首语气词移到前一组尾
for i in range(len(groups) - 1, 0, -1):
    g = groups[i]
    prev = groups[i - 1]
    text = g["text"]
    if len(text) >= 2 and text[0] in _FILLER:
        prev["text"] += text[0]
        g["text"] = text[1:]
        g["start"] = prev["end"]
    elif len(text) >= 3 and text[:2] in ("那个", "这个", "然后", "就是"):
        prev["text"] += text[:2]
        g["text"] = text[2:]

# 后处理：合并孤立极短组
i = 0
while i < len(groups):
    g = groups[i]
    dur = g["end"] - g["start"]
    text = g["text"].strip()
    if len(text) <= 2 and dur < 0.5:
        if i + 1 < len(groups):
            nxt = groups[i + 1]
            nxt["text"] = text + nxt["text"]
            nxt["start"] = g["start"]
            groups.pop(i)
        elif i > 0:
            prev = groups[i - 1]
            prev["text"] += text
            prev["end"] = g["end"]
            groups.pop(i)
        else:
            i += 1
    else:
        i += 1

# 超宽换行
MAX_CHARS = 13
for g in groups:
    text = g["text"]
    if len(text) > MAX_CHARS:
        best = MAX_CHARS
        for j in range(MAX_CHARS, max(0, MAX_CHARS - 4), -1):
            if text[j] in _PUNCT:
                best = j + 1
                break
        g["text"] = text[:best] + "\\N" + text[best:]

print(f"字幕组: {len(groups)} (原始时间轴)")

# ══════════════════════════════════════════════════════════════
# Step 6: 渲染 — 抄小剪的 map_time 时间映射 (无边界过滤)
# ══════════════════════════════════════════════════════════════
print("\n=== Step 6: 渲染 ===")

# 🔒 时间轴参数 [禁止修改]
LEAD_IN = 0.5
TAIL_OUT = 0.3
SEGMENT_PAD = 0.2
BOTTOM_BAR_H = 120  # 底部评论区黑边高度 (1cm)

# 构建 trim clips
clips = []
for i, seg in enumerate(segments):
    s, e = seg['t_start'], seg['t_end']
    if i == 0:
        s = max(0, s - LEAD_IN)
    if i == len(segments) - 1:
        e = min(orig_dur, e + TAIL_OUT)
    else:
        e = min(orig_dur, e + SEGMENT_PAD)
    clips.append((s, e))

def map_time(orig):
    """原始时间 → 输出时间 (抄小剪)"""
    cum = 0.0
    for cs, ce in clips:
        if cs <= orig <= ce:
            return cum + (orig - cs)
        cum += (ce - cs)
    return None

def clamp_time(t):
    """将时间吸附到最近的有效区间边界"""
    if t is None:
        return None
    for cs, ce in clips:
        if cs <= t <= ce:
            return t
    boundaries = [cs for cs, ce in clips] + [ce for cs, ce in clips]
    return min(boundaries, key=lambda b: abs(t - b)) if boundaries else t

# 映射字幕时间到输出时间轴
mapped_groups = []
for g in groups:
    st = clamp_time(g['start'])
    et = clamp_time(g['end'])
    if st is None or et is None:
        continue
    ns = map_time(st)
    ne = map_time(et)
    if ns is None or ne is None or ne - ns < 0.1:
        continue
    mapped_groups.append({"text": g['text'], "start": ns, "end": ne})

print(f"映射后字幕组: {len(mapped_groups)}")
for g in mapped_groups[:15]:
    print(f"  [{g['start']:.1f}s] {g['text'][:55]}")

# 写 ASS — 使用小剪的 _ass_from_groups，底部留出评论区边距
ass_path = f"{DIR}/subtitle_v10.ass"
ass_text = _ass_from_groups(mapped_groups)
# 字幕上移 BOTTOM_BAR_H，避免被底部黑边遮挡
ass_text = re.sub(r'(Style:.*?,)(\d+)(,1\s*\n)',
    lambda m: f'{m.group(1)}{int(m.group(2))+BOTTOM_BAR_H}{m.group(3)}', ass_text)
with open(ass_path, 'w', encoding='utf-8') as f:
    f.write(ass_text)

# 写 SRT
with open(f"{DIR}/subtitle_v10.srt", 'w') as f:
    for i, g in enumerate(mapped_groups, 1):
        def sts(x):
            h, m = int(x // 3600), int((x % 3600) // 60)
            return f"{h:02d}:{m:02d}:{int(x % 60):02d},{int((x % 1) * 1000):03d}"
        f.write(f"{i}\n{sts(g['start'])} --> {sts(g['end'])}\n{g['text'].replace(chr(92)+'N', '')}\n\n")

# 构建 filter_complex
vtrims, atrims = [], []
for i, seg in enumerate(segments):
    s, e = seg['t_start'], seg['t_end']
    if i == 0:
        s = max(0, s - LEAD_IN)
    if i == len(segments) - 1:
        e = min(orig_dur, e + TAIL_OUT)
    else:
        e = min(orig_dur, e + SEGMENT_PAD)  # 段间缓冲
    vtrims.append(f"[0:v]trim=start={s:.6f}:end={e:.6f},setpts=PTS-STARTPTS[v{i}]")
    atrims.append(f"[0:a]atrim=start={s:.6f}:end={e:.6f},asetpts=PTS-STARTPTS[a{i}]")

vi = ''.join(f'[v{i}]' for i in range(len(segments)))
ai = ''.join(f'[a{i}]' for i in range(len(segments)))
ass_fixed = ass_path.replace('\\', '/').replace(':', '\\:')

# 字体路径
TITLE_FONT = "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc"
FONT_ESCAPED = TITLE_FONT.replace('\\', '/').replace(':', '\\:')

# 标题栏（顶部金色标题 + 黑底）
# 🔒 布局规则: 14字以内单行(bar_h=180), 超14字双行(bar_h=360), 优先标点处分行去标点
overlay_extras = []
if args.title:
    title = args.title
    if len(title) > 14:
        # 尝试在标点处分行（去掉标点符号）
        punct_positions = [i for i, c in enumerate(title) if c in '，。！？、；：']
        if punct_positions:
            best = min(punct_positions, key=lambda p: abs(p - len(title)//2))
            title_lines = [title[:best], title[best+1:]]
        else:
            mid = len(title) // 2
            title_lines = [title[:mid], title[mid:]]
        bar_h = 360
    else:
        title_lines = [title]
        bar_h = 180
    overlay_extras.append(f"drawbox=x=0:y=0:w=1080:h={bar_h}:color=black@1:t=fill")
    for li, line in enumerate(title_lines):
        y_pos = bar_h // (len(title_lines) + 1) * (li + 1) - 32
        overlay_extras.append(
            f"drawtext=fontfile='{FONT_ESCAPED}':"
            f"text='{line}':fontcolor=#FAC01A:fontsize=64:"
            f"x=(w-text_w)/2:y={y_pos}:"
            f"shadowcolor=black@0.8:shadowx=2:shadowy=2:"
            f"bordercolor=black@0.5:borderw=1.5"
        )

# 底部评论区黑边
overlay_extras.append(f"drawbox=x=0:y={1920-BOTTOM_BAR_H}:w=1080:h={BOTTOM_BAR_H}:color=black@1:t=fill")

# 主播介绍（左下角，3行）
if args.presenter:
    sizes = [58, 40, 40]
    y_offsets = [1020, 1095, 1150]
    for idx, line in enumerate(args.presenter[:3]):
        sz = sizes[idx] if idx < len(sizes) else 40
        y = y_offsets[idx] if idx < len(y_offsets) else 1220 + idx * 75
        overlay_extras.append(
            f"drawtext=fontfile='{FONT_ESCAPED}':"
            f"text='{line}':fontcolor=white:fontsize={sz}:"
            f"x=40:y={y}:bordercolor=black@0.5:borderw=2.5"
        )

overlay_chain = "scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,setsar=1"
if overlay_extras:
    overlay_chain += "," + ",".join(overlay_extras)
overlay_chain += f",ass='{ass_fixed}'"

fc = (
    ';\n'.join(vtrims + atrims) + ';\n'
    f"{vi}concat=n={len(segments)}:v=1:a=0[outv];\n"
    f"{ai}concat=n={len(segments)}:v=0:a=1[outa];\n"
    f"[outv]{overlay_chain}[finalv]"
)

# FFmpeg — 渲染主视频
fc_path = f"{DIR}/filter_complex.txt"
with open(fc_path, 'w') as f:
    f.write(fc)

probe = subprocess.run(
    ["ffprobe", "-v", "quiet", "-print_format", "json", "-show_streams", VIDEO],
    capture_output=True, text=True
)
fps = 30
for s in json.loads(probe.stdout).get('streams', []):
    if s['codec_type'] == 'video':
        n, d = s.get('r_frame_rate', '30/1').split('/')
        fps = int(n) // int(d)

main_output = f"{DIR}/_main.mp4"
r = subprocess.run([
    "ffmpeg", "-y", "-i", VIDEO, "-filter_complex_script", fc_path,
    "-map", "[finalv]", "-map", "[outa]",
    "-c:v", "libx264", "-preset", "ultrafast", "-crf", "23",
    "-c:a", "aac", "-b:a", "128k",
    "-pix_fmt", "yuv420p", "-r", str(fps), main_output
], capture_output=True, text=True, timeout=600)

if r.returncode != 0:
    print("主视频渲染失败:", r.stderr[-800:])
    sys.exit(1)

total_out = sum(ce - cs for cs, ce in clips)
print(f"主视频: {os.path.getsize(main_output)/1024/1024:.1f}MB, {total_out:.1f}s, 裁切 {(1 - total_out / orig_dur) * 100:.1f}%")

# ── 拼接封面 + 封底 ──
concat_parts = []

# 封面
if args.cover and os.path.exists(args.cover):
    cover_clip = f"{DIR}/_cover.mp4"
    print(f"封面: {args.cover} → {cover_clip}")
    subprocess.run([
        "ffmpeg", "-y", "-loop", "1", "-framerate", str(fps), "-i", args.cover,
        "-t", "2.5", "-f", "lavfi", "-i", "anullsrc=r=44100:cl=mono", "-shortest",
        "-vf", "scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,setsar=1",
        "-c:v", "libx264", "-preset", "ultrafast", "-crf", "23",
        "-c:a", "aac", "-b:a", "128k", "-pix_fmt", "yuv420p", "-r", str(fps), cover_clip
    ], check=True, capture_output=True, text=True)
    concat_parts.append(cover_clip)

concat_parts.append(main_output)

# 封底
if args.endcard and os.path.exists(args.endcard):
    endcard_clip = f"{DIR}/_endcard.mp4"
    ext = os.path.splitext(args.endcard)[1].lower()
    print(f"封底: {args.endcard} → {endcard_clip}")
    if ext in ('.png', '.jpg', '.jpeg', '.webp'):
        subprocess.run([
            "ffmpeg", "-y", "-loop", "1", "-framerate", str(fps), "-i", args.endcard,
            "-t", "2.0", "-f", "lavfi", "-i", "anullsrc=r=44100:cl=mono", "-shortest",
            "-vf", "scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,setsar=1",
            "-c:v", "libx264", "-preset", "ultrafast", "-crf", "23",
            "-c:a", "aac", "-b:a", "128k", "-pix_fmt", "yuv420p", "-r", str(fps), endcard_clip
        ], check=True, capture_output=True, text=True)
    else:
        subprocess.run([
            "ffmpeg", "-y", "-i", args.endcard,
            "-vf", "scale=1080:1920:force_original_aspect_ratio=increase,crop=1080:1920,setsar=1",
            "-c:v", "libx264", "-preset", "ultrafast", "-crf", "23",
            "-ac", "1", "-c:a", "aac", "-b:a", "128k",
            "-pix_fmt", "yuv420p", "-r", str(fps), endcard_clip
        ], check=True, capture_output=True, text=True)
    concat_parts.append(endcard_clip)

# 拼接或直接输出
if len(concat_parts) > 1:
    concat_inputs = []
    v_labels, a_labels = [], []
    for i, p in enumerate(concat_parts):
        concat_inputs.extend(["-i", p])
        v_labels.append(f"[{i}:v]")
        a_labels.append(f"[{i}:a]")
    concat_fc = (
        f"{''.join(v_labels)}concat=n={len(concat_parts)}:v=1:a=0[outv];"
        f"{''.join(a_labels)}concat=n={len(concat_parts)}:v=0:a=1[outa]"
    )
    subprocess.run([
        "ffmpeg", "-y", *concat_inputs, "-filter_complex", concat_fc,
        "-map", "[outv]", "-map", "[outa]",
        "-c:v", "libx264", "-preset", "medium", "-crf", "23",
        "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart",
        "-pix_fmt", "yuv420p", OUT
    ], check=True, capture_output=True, text=True)
else:
    subprocess.run([
        "ffmpeg", "-y", "-i", main_output,
        "-c:v", "libx264", "-preset", "medium", "-crf", "23",
        "-c:a", "aac", "-b:a", "128k", "-movflags", "+faststart",
        "-pix_fmt", "yuv420p", OUT
    ], check=True, capture_output=True, text=True)

sz = os.path.getsize(OUT) / 1024 / 1024
print(f"输出: {sz:.1f}MB, {OUT}")

print(f"\n=== 小剪2 v2 完成 ===")
print(f"方法: 文稿编号绑定 — FunASR全量转录 → difflib对齐 → 裁稿外字")
print(f"原片: {orig_dur:.1f}s → 成片: {total_out:.1f}s (裁切 {(1 - total_out / orig_dur) * 100:.1f}%)")
print(f"段数: {len(segments)}, 字幕行: {len(mapped_groups)}")
if args.title:
    print(f"标题: {args.title}")
if args.presenter:
    print(f"主播: {' | '.join(args.presenter)}")
if args.cover:
    print(f"封面: {args.cover}")
if args.endcard:
    print(f"封底: {args.endcard}")
