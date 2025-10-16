import sys
from PyQt5.QtWidgets import QApplication
from loguru import logger

from config import (
    ENABLE_PPT_TRANSLATION,
    MODEL_SIZE,
    PPT_FILE,
    PPT_POLL_INTERVAL,
    PPT_TARGET_LANG,
    TARGET_LANG,
)
from log_writer import LogWriter
from mic_listener import MicTranscriberVAD
from ppt_service import PPTTranslationController
from subtitle_window import SubtitleWindow
from translator import TextTranslator

# ---------- 初始化 ----------
app = QApplication(sys.argv)
subtitle_window = SubtitleWindow()
subtitle_window.show()
subtitle_window.set_text("👃 Listening...", "正在监听中…")
subtitle_window.set_ppt_text(0, "PPT 翻译初始化中…", "")

translator = TextTranslator(dest_lang=TARGET_LANG)
log_writer = LogWriter()

# ---------- 文本处理逻辑 ----------
def handle_text(text: str):
    text = text.strip()
    if not text:
        return
    logger.info(f"📋 Whisper: {text}")
    try:
        translated = translator.translate(text) or "(翻译失败)"
    except Exception as e:
        logger.warning(f"🌐 翻译失败: {e}")
        translated = "(翻译失败)"

    logger.info(f"🌐 Translated: {translated}")
    subtitle_window.set_text(text, translated)
    log_writer.write(text, translated)


def handle_ppt(slide_index: int, source: str, translated: str):
    subtitle_window.set_ppt_text(slide_index, source, translated)

# ---------- 麦克风监听器 ----------
listener = MicTranscriberVAD(model_size=MODEL_SIZE, on_text=handle_text)
listener.start()

# ---------- PPT 翻译控制器 ----------
ppt_controller = None
if ENABLE_PPT_TRANSLATION:
    ppt_controller = PPTTranslationController(
        ppt_path=PPT_FILE,
        poll_interval=PPT_POLL_INTERVAL,
        target_lang=PPT_TARGET_LANG,
        on_slide_text=handle_ppt,
    )
    ppt_controller.start()
else:
    subtitle_window.set_ppt_text(0, "已关闭 PPT 翻译", "")


_cleanup_state = {"done": False}


def cleanup():
    if _cleanup_state["done"]:
        return
    _cleanup_state["done"] = True

    logger.info("🧹 正在清理资源…")
    listener.stop()
    if ppt_controller:
        ppt_controller.stop()
    log_writer.close()


app.aboutToQuit.connect(cleanup)

# ---------- 主线程保持运行 ----------
try:
    exit_code = app.exec_()
except KeyboardInterrupt:
    logger.info("⛘️ 捕获 Ctrl+C，程序退出")
    exit_code = 0
finally:
    cleanup()

sys.exit(exit_code)
