from PyQt5.QtCore import Qt
from PyQt5.QtWidgets import QWidget, QVBoxLayout, QLabel
from config import FONT_SIZE, WINDOW_OPACITY
from loguru import logger

class SubtitleWindow(QWidget):
    def __init__(self):
        # ✅ 使用普通窗口方便调试，避免隐藏在后台
        super().__init__(flags=Qt.Window | Qt.WindowStaysOnTopHint)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setWindowOpacity(WINDOW_OPACITY)

        layout = QVBoxLayout()
        layout.setContentsMargins(10, 10, 10, 10)
        layout.setSpacing(5)

        # 🔤 英文原文
        self.label_en = QLabel("...")
        self.label_en.setAlignment(Qt.AlignCenter)
        self.label_en.setStyleSheet(f"color: white; font-size: {FONT_SIZE}pt; background-color: black; padding: 6px;")

        # 🈶 中文翻译
        self.label_zh = QLabel("...")
        self.label_zh.setAlignment(Qt.AlignCenter)
        self.label_zh.setStyleSheet(f"color: #80ff80; font-size: {FONT_SIZE - 2}pt; background-color: black; padding: 6px;")

        # 📝 幻灯片原文与翻译
        self.label_slide_header = QLabel("📑 PPT - 第 0 页")
        self.label_slide_header.setAlignment(Qt.AlignCenter)
        self.label_slide_header.setStyleSheet(
            f"color: #ffd166; font-size: {FONT_SIZE - 4}pt; background-color: black; padding: 4px;"
        )

        self.label_slide_source = QLabel("...")
        self.label_slide_source.setAlignment(Qt.AlignCenter)
        self.label_slide_source.setWordWrap(True)
        self.label_slide_source.setStyleSheet(
            f"color: #f8f9fa; font-size: {FONT_SIZE - 4}pt; background-color: rgba(0, 0, 0, 0.65); padding: 6px;"
        )

        self.label_slide_translated = QLabel("...")
        self.label_slide_translated.setAlignment(Qt.AlignCenter)
        self.label_slide_translated.setWordWrap(True)
        self.label_slide_translated.setStyleSheet(
            f"color: #80ff80; font-size: {FONT_SIZE - 6}pt; background-color: rgba(0, 0, 0, 0.65); padding: 6px;"
        )

        layout.addWidget(self.label_en)
        layout.addWidget(self.label_zh)
        layout.addWidget(self.label_slide_header)
        layout.addWidget(self.label_slide_source)
        layout.addWidget(self.label_slide_translated)
        self.setLayout(layout)

        self.resize(780, 240)
        self.move(100, 100)

        logger.info("🪟 SubtitleWindow 双语模式初始化完成 ✅")

    def set_text(self, text_en: str, text_zh: str = ""):
        logger.debug(f"[Subtitle] 英文: {text_en} ｜ 中文: {text_zh}")
        self.label_en.setText(text_en)
        self.label_zh.setText(text_zh)

    def set_ppt_text(self, slide_index: int, source: str, translated: str):
        logger.debug(
            f"[PPT] 第 {slide_index} 页 ｜ 原文: {source!r} ｜ 翻译: {translated!r}"
        )
        self.label_slide_header.setText(f"📑 PPT - 第 {slide_index} 页")
        self.label_slide_source.setText(source or "(该页无文字内容)")
        self.label_slide_translated.setText(translated or "(未提供翻译)")
