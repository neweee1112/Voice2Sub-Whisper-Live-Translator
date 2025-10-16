# Voice2Sub

Real-time speech-to-subtitle and translation overlay for your screen, built with WhisperX and PyQt5.

---

## What is Voice2Sub?

Voice2Sub is a lightweight desktop tool that listens to your voice, transcribes it using WhisperX, translates it into your target language (like Chinese), and displays **bilingual subtitles** as an overlay on your screen — in real time.

It works fully offline (for transcription) and requires no API key for translation (via Google Translate).

---

## Features

- 🎙️ Real-time microphone transcription (WhisperX)
- 🌐 Bilingual translation overlay (e.g. English → 中文)
- 🖥️ Simultaneous PPT slide translation with auto slide tracking (Windows)
- 🪟 Frameless always-on-top subtitle window (PyQt5)
- 🔇 Noise filtering + text de-duplication
- 📜 Auto logging of raw and translated text
- ⚙️ Customizable language, font, opacity, model size

---

## Installation

### 1. Clone the repo

```bash
git clone https://github.com/light12222/voice2sub.git
cd voice2sub
````

### 2. Create and activate a virtual environment

```bash
python3 -m venv venv
source venv/bin/activate       # Windows: venv\Scripts\activate
```

### 3. Install dependencies

```bash
pip install -r requirements.txt
```

---

## Usage

```bash
python main_debug.py
```

> A floating subtitle box will appear. Speak into your microphone, and see live translation.

---

## Configuration

You can edit `config.py` to change:

```python
MODEL_SIZE = "medium.en"     # WhisperX model
TARGET_LANG = "zh-cn"        # Translation language
FONT_SIZE = 20               # Subtitle font size
WINDOW_OPACITY = 0.85        # 0 = transparent, 1 = solid
ENABLE_PPT_TRANSLATION = True
PPT_FILE = Path("slides/example.pptx")
PPT_POLL_INTERVAL = 1.0      # seconds between slide checks
```

### PPT 同传工作流

1. 将待汇报的 PPT 文件放在 `slides/` 目录下，并在 `config.py` 中更新 `PPT_FILE` 路径。
2. 在 Windows 上播放幻灯片放映，程序会自动轮询当前页码并推送翻译。
3. macOS / Linux 上可调用 `ppt_controller.manual_update(page_index)` 手动同步页码，或在演讲前提前导出翻译稿。
4. 界面会同时显示**语音实时字幕**与**当前 PPT 页面的原文 + 译文**，方便会场听众跟进。

---

## Tech Stack

* [WhisperX](https://github.com/m-bain/whisperx) for ASR
* [googletrans](https://pypi.org/project/googletrans/) for translation
* [PyQt5](https://pypi.org/project/PyQt5/) for the UI
* [PyAudio](https://pypi.org/project/PyAudio/) for mic input
* [python-pptx](https://python-pptx.readthedocs.io/) for slide parsing
* [pywin32](https://pypi.org/project/pywin32/) for slide-show monitoring (Windows)
* [loguru](https://github.com/Delgan/loguru) for logging

---

## Roadmap

* [x] Real-time ASR + translation
* [x] Frameless PyQt5 overlay
* [ ] OBS plugin / livestream support
* [ ] Offline translation (Argos)
* [ ] Voice activity segmentation (VAD)

---

## 文档

- [语音 + PPT 同声翻译架构设计](docs/dual_channel_architecture.md)

---

## License

MIT License © 2025 [light12222](https://github.com/light12222)

---

## Credits

* OpenAI Whisper / WhisperX
* Silero VAD (planned)
* PyQt5, googletrans, loguru

---
