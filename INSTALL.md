# 小剪2 安装文档

## 项目概述

小剪2 是一款 WPS 文稿绑定的短视频自动剪辑工具。输入一段口播视频和对应的 WPS/DOCX 文稿，自动完成：语音识别 → 文稿对齐 → 去冗余裁切 → 字幕叠加 → 封面封底拼接，最终输出 1080×1920 竖屏成品视频。

**核心管线**：FunASR（ASR转录）→ Qwen3（文稿强制对齐）→ difflib（编号绑定）→ FFmpeg（渲染合成）

**版本**：v8（2026-07-01）

**GitHub**：[github.com/2606569439-glitch/xiaojiian2](https://github.com/2606569439-glitch/xiaojiian2)

```bash
git clone https://github.com/2606569439-glitch/xiaojiian2.git
```

---

## 系统要求

| 项目 | 最低要求 | 推荐配置 |
|------|----------|----------|
| 操作系统 | Ubuntu 22.04+ / Debian 12+ | Ubuntu 24.04 |
| Python | 3.10+ | 3.12 |
| GPU | 无（CPU可跑，极慢） | NVIDIA RTX 3060+，16GB 显存 |
| CUDA | — | 12.x |
| 内存 | 8 GB | 16 GB+ |
| 磁盘 | 10 GB | 50 GB+（视频文件大） |

**注意**：无 GPU 时 FunASR 转录一次约 15-25 分钟，GPU 约 1-3 分钟。强烈建议使用 GPU。

---

## 依赖清单

### 1. 系统工具

```bash
# ffmpeg + ffprobe（视频编解码核心，必须）
sudo apt install -y ffmpeg

# 验证版本
ffmpeg -version   # 当前环境: 6.1.1
ffprobe -version  # 当前环境: 6.1.1
```

### 2. 字体文件

字幕渲染依赖 Noto Sans CJK 字体，需提前安装：

```bash
sudo apt install -y fonts-noto-cjk
```

安装后的路径（config.py 中硬编码）：
- `/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc` — 字幕
- `/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc` — 标题

### 3. Python 虚拟环境

```bash
python3 -m venv /home/共享文件夹/视频生产相关/小剪/.venv
source /home/共享文件夹/视频生产相关/小剪/.venv/bin/activate
```

### 4. Python 包

| 包名 | 版本 | 用途 |
|------|------|------|
| `funasr` | 1.3.14 | SenseVoiceSmall 语音识别引擎 |
| `modelscope` | 1.37.0 | 模型下载与管理 |
| `qwen-asr` | 0.0.6 | Qwen3 强制对齐（文稿字级时间戳） |
| `torch` | 2.12.0 | 深度学习运行时（CUDA 12.x） |
| `torchaudio` | 2.11.0 | 音频张量处理 |
| `numpy` | 1.26.4 | 数组运算 |
| `python-docx` | 1.2.0 | 读取 .docx 文稿 |
| `olefile` | 0.46 | 解析 .wps 二进制格式 |
| `openai-whisper` | 20250625 | 备用识别模型 |
| `pillow` | 10.2.0 | 封面图片处理 |

**一键安装**：

```bash
pip install funasr==1.3.14 modelscope==1.37.0 qwen-asr==0.0.6 \
    torch==2.12.0 torchaudio==2.11.0 numpy==1.26.4 \
    python-docx==1.2.0 olefile==0.46 openai-whisper pillow
```

> 如果 CUDA 版本不同，请参考 [PyTorch 官方](https://pytorch.org/get-started/locally/) 调整 torch 安装命令。

### 5. 本地共享库

小剪2 从小剪目录导入以下三个共享库，必须放在 Python path 中：

| 文件 | 行数 | 功能 |
|------|------|------|
| `../小剪/subtitle_engine.py` | 931 | FunASR 转录、音频提取、字符流构建 |
| `../小剪/subtitles.py` | 397 | ASS 字幕生成、句子分组、后处理 |
| `../小剪/config.py` | 124 | 全局配置常量（字体/颜色/裁切参数） |

这三个文件是小剪2的**硬依赖**。确保运行前设置好 `PYTHONPATH`：

```bash
export PYTHONPATH="/home/共享文件夹/视频生产相关/小剪:$PYTHONPATH"
```

### 6. 模型文件（首次运行自动下载）

首次运行时会从 ModelScope 自动下载，无需手动操作：

| 模型 | 大小 | 用途 |
|------|------|------|
| SenseVoiceSmall | ~200 MB | FunASR 语音识别 |
| Qwen3-ForcedAligner | ~100 MB | 文稿字级时间戳对齐 |

下载目录：`~/.cache/modelscope/hub/`

---

## 完整安装步骤

```bash
# Step 1: 系统依赖
sudo apt install -y ffmpeg fonts-noto-cjk

# Step 2: 创建虚拟环境
python3 -m venv /home/共享文件夹/视频生产相关/小剪/.venv
source /home/共享文件夹/视频生产相关/小剪/.venv/bin/activate

# Step 3: 安装 Python 包
pip install funasr modelscope qwen-asr torch torchaudio \
    numpy python-docx olefile openai-whisper pillow

# Step 4: 设置环境变量（写入 ~/.bashrc 持久化）
echo 'export PYTHONPATH="/home/共享文件夹/视频生产相关/小剪:$PYTHONPATH"' >> ~/.bashrc
source ~/.bashrc
```

---

## 验证安装

```bash
source /home/共享文件夹/视频生产相关/小剪/.venv/bin/activate

# 1. 检查 Python 包
python3 -c "
import funasr, torch, docx, olefile, whisper
from subtitle_engine import build_char_stream, transcribe_funasr
from subtitles import _ass_from_groups
import config as cfg
print('所有依赖导入成功')
print(f'FunASR: {funasr.__version__}')
print(f'Torch: {torch.__version__}')
print(f'CUDA可用: {torch.cuda.is_available()}')
print(f'字幕字体: {cfg.SUBTITLE_FONT}, 大小: {cfg.SUBTITLE_SIZE}')
"

# 2. 检查外部工具
ffmpeg -version > /dev/null && echo "ffmpeg ✓"
ffprobe -version > /dev/null && echo "ffprobe ✓"

# 3. 检查字体
ls /usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc && echo "字体 ✓"
```

---

## 使用方法

```bash
source /home/共享文件夹/视频生产相关/小剪/.venv/bin/activate
export PYTHONPATH="/home/共享文件夹/视频生产相关/小剪:$PYTHONPATH"

python3 xiaojiian2.py \
  --video "原始视频.mp4" \
  --script "同名文稿.docx" \
  --out "成品输出.mp4" \
  --presenter "黎叔" "MBA，十五年物企高管" "万物生咨询创始人" \
  --endcard "短视频封底.mp4"
```

### 参数说明

| 参数 | 必填 | 说明 |
|------|------|------|
| `--video` | 是 | 原始口播视频路径 |
| `--script` | 是 | WPS/DOCX 文稿路径（同名） |
| `--out` | 否 | 输出路径，默认同目录下 `_小剪2.mp4` |
| `--dir` | 否 | 工作目录（存放中间文件），默认 `/tmp/om_sensevoice` |
| `--title` | 否 | 顶部标题，不传则自动从文稿名提取 |
| `--presenter` | 否 | 3行主播介绍，默认 黎叔/MBA/万物生 |
| `--cover` | 否 | 封面图片路径（PNG） |
| `--endcard` | 否 | 封底视频或图片 |

### 运行时间参考

| 视频时长 | GPU | CPU |
|----------|-----|-----|
| 3 分钟 | ~2 分钟 | ~18 分钟 |
| 5 分钟 | ~3 分钟 | ~30 分钟 |
| 10 分钟 | ~5 分钟 | ~60 分钟 |

---

## 文件结构

```
/home/共享文件夹/视频生产相关/
├── 小剪/                          # 旧版（半成品，保留不删）
│   ├── .venv/                     # Python 虚拟环境
│   ├── subtitle_engine.py         # ← 小剪2 依赖
│   ├── subtitles.py               # ← 小剪2 依赖
│   └── config.py                  # ← 小剪2 依赖
├── 小剪2/                         # 成品（v8 锁定）
│   ├── xiaojiian2.py              # 主程序 (870行)
│   └── INSTALL.md                 # 本文档
├── 原始视频/                      # 上传入口、原始素材
│   └── 短视频封底.mp4             # 固定封底
├── 短视频文案/                    # 文稿备份
└── 成品视频/                      # 剪辑输出
```

---

## 故障排除

### FunASR 下载模型失败

```bash
# 手动设置 ModelScope 镜像
export MODELSCOPE_CACHE=/home/共享文件夹/视频生产相关/.cache/modelscope
# 如果网络不通，可尝试设置代理
export HTTP_PROXY=http://proxy:port
export HTTPS_PROXY=http://proxy:port
```

### CUDA out of memory

显存不足时错误信息包含 `CUDA out of memory`。解决方案：

```bash
# 方案1: 限制显存使用
export PYTORCH_CUDA_ALLOC_CONF=max_split_size_mb:512

# 方案2: 回退到 CPU（极慢）
export CUDA_VISIBLE_DEVICES=""
```

### 字体渲染乱码或 fallback

```bash
# 检查字体是否安装
fc-list | grep -i "Noto Sans CJK"
# 如果没有，重新安装
sudo apt install --reinstall fonts-noto-cjk
```

### 找不到共享库

```bash
# 确认 PYTHONPATH 设置正确
echo $PYTHONPATH | grep "小剪"
# 如果没有，重新 export
export PYTHONPATH="/home/共享文件夹/视频生产相关/小剪:$PYTHONPATH"
```

### .wps 文件解析失败

确认文稿是 WPS 文字旧格式（.wps）。WPS 新格式（.wpsx）不被 `olefile` 支持。如果是 .wpsx 文件，请在 WPS 中另存为 .docx 格式。

---

## 当前环境信息

| 项目 | 值 |
|------|-----|
| 服务器 | Ubuntu 24.04 |
| Python | 3.12.3 |
| GPU | NVIDIA GeForce RTX 5070 Ti, 16GB |
| CUDA | 595.71.05 |
| ffmpeg | 6.1.1 |
| 小剪2 版本 | v8 (锁定) |
| 代码行数 | 870 行 |
| 共享库 | 1452 行 (subtitle_engine 931 + subtitles 397 + config 124) |

---

## 更新日志

| 日期 | 版本 | 变更 |
|------|------|------|
| 2026-07-01 | v8 | 增加底部120px评论区黑边 |
| 2026-07-01 | v7 | 字幕改用小剪流式方法（字符流+map_time），解决同步漂移 |
| 2026-06-28 | v6 | WPS原稿字幕、大字体、封面封底 |
