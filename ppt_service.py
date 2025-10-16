"""Utilities for monitoring and translating PowerPoint slides in real time."""

from __future__ import annotations

import platform
import threading
import time
from pathlib import Path
from typing import Callable, Dict, List, Optional, Tuple

from loguru import logger

from config import PPT_FILE, PPT_POLL_INTERVAL, PPT_TARGET_LANG
from translator import TextTranslator

try:
    from pptx import Presentation

    HAS_PYTHON_PPTX = True
except ImportError:  # pragma: no cover - optional dependency
    HAS_PYTHON_PPTX = False

HAS_WIN32 = False
win32com = None  # type: ignore[assignment]
if platform.system() == "Windows":  # pragma: no cover - platform specific
    try:
        import win32com.client  # type: ignore

        HAS_WIN32 = True
    except ImportError:
        HAS_WIN32 = False


SlideChangeCallback = Callable[[int, str, str], None]


def _normalize_text(chunks: List[str]) -> str:
    """Join text runs while removing excessive whitespace."""

    joined = "\n".join(chunk.strip() for chunk in chunks if chunk and chunk.strip())
    return "\n".join(line.strip() for line in joined.splitlines() if line.strip())


class SlideTextRepository:
    """Load slide text and cache translations for quick reuse."""

    def __init__(self, ppt_path: Path, target_lang: str):
        self.ppt_path = ppt_path
        self.target_lang = target_lang
        self.translator = TextTranslator(dest_lang=target_lang)
        self.slides: List[str] = []
        self._translations: Dict[int, str] = {}

    def load(self) -> None:
        if not HAS_PYTHON_PPTX:
            logger.error("python-pptx 未安装，无法解析 PPT 文本。")
            return

        if not self.ppt_path.exists():
            logger.warning(f"未找到 PPT 文件: {self.ppt_path}")
            return

        presentation = Presentation(self.ppt_path)
        slides: List[str] = []

        for slide_idx, slide in enumerate(presentation.slides, start=1):
            text_chunks: List[str] = []
            for shape in slide.shapes:
                if hasattr(shape, "has_text_frame") and shape.has_text_frame:
                    for paragraph in shape.text_frame.paragraphs:
                        text_chunks.append(paragraph.text)

            normalized = _normalize_text(text_chunks)
            slides.append(normalized)
            logger.debug(f"加载幻灯片 {slide_idx}: {normalized!r}")

        self.slides = slides
        self._translations.clear()
        self._pretranslate_slides()

    def _pretranslate_slides(self) -> None:
        if not self.slides:
            return

        for index, text in enumerate(self.slides, start=1):
            if not text:
                self._translations[index] = ""
                continue

            translated = self._safe_translate(text)
            self._translations[index] = translated or "(PPT 翻译失败)"
            logger.debug(
                f"幻灯片 {index} 预翻译完成: {self._translations[index]!r}"
            )

    def _safe_translate(self, text: str) -> Optional[str]:
        try:
            return self.translator.translate(text)
        except Exception as exc:  # pragma: no cover - translation backend
            logger.warning(f"幻灯片翻译失败: {exc}")
            return None

    def get_slide(self, index: int) -> Tuple[str, str]:
        if index <= 0 or index > len(self.slides):
            return "", ""

        source = self.slides[index - 1]
        translated = self._translations.get(index, "")
        if not translated and source:
            translated = self._safe_translate(source) or "(PPT 翻译失败)"
            self._translations[index] = translated

        return source, translated


class PowerPointSlideMonitor(threading.Thread):
    """Query the running PowerPoint slide show and emit slide changes."""

    def __init__(self, on_change: SlideChangeCallback, poll_interval: float):
        super().__init__(daemon=True)
        self.on_change = on_change
        self.poll_interval = poll_interval
        self._running = threading.Event()
        self._running.set()
        self._current_slide: Optional[int] = None
        self._app = None

    def run(self) -> None:  # pragma: no cover - requires PowerPoint
        if not HAS_WIN32:
            logger.warning("未检测到 Windows PowerPoint，无法自动跟踪幻灯片。")
            return

        self._ensure_app()
        logger.info("🔁 PPT 幻灯片监控线程启动")

        while self._running.is_set():
            try:
                slide_index = self._get_current_slide_index()
            except Exception as exc:
                logger.debug(f"读取 PowerPoint 状态失败: {exc}")
                slide_index = None

            if slide_index and slide_index != self._current_slide:
                self._current_slide = slide_index
                logger.info(f"📑 检测到幻灯片切换: {slide_index}")
                self.on_change(slide_index, "", "")

            time.sleep(self.poll_interval)

    def stop(self) -> None:
        self._running.clear()

    def _ensure_app(self) -> None:  # pragma: no cover - requires PowerPoint
        if not HAS_WIN32:
            return

        try:
            self._app = win32com.client.GetActiveObject("PowerPoint.Application")
        except Exception:
            try:
                self._app = win32com.client.Dispatch("PowerPoint.Application")
            except Exception as exc:
                logger.warning(f"连接 PowerPoint 失败: {exc}")
                self._app = None

    def _get_current_slide_index(self) -> Optional[int]:  # pragma: no cover
        if not self._app:
            self._ensure_app()

        if not self._app:
            return None

        try:
            windows = self._app.SlideShowWindows
            if windows.Count > 0:
                view = windows.Item(1).View
                return int(view.CurrentShowPosition)
        except Exception as exc:
            logger.debug(f"无法从 PowerPoint 读取当前幻灯片: {exc}")

        return None


class PPTTranslationController:
    """High level orchestrator for PPT translation delivery."""

    def __init__(
        self,
        ppt_path: Path = PPT_FILE,
        poll_interval: float = PPT_POLL_INTERVAL,
        target_lang: str = PPT_TARGET_LANG,
        on_slide_text: Optional[SlideChangeCallback] = None,
    ) -> None:
        self.repository = SlideTextRepository(ppt_path, target_lang)
        self.poll_interval = poll_interval
        self.on_slide_text = on_slide_text
        self.monitor: Optional[PowerPointSlideMonitor] = None

    def start(self) -> None:
        self.repository.load()
        if not self.repository.slides:
            logger.warning("PPT 文本为空或加载失败，跳过 PPT 翻译功能。")
            if self.on_slide_text:
                self.on_slide_text(0, "(未加载 PPT 内容)", "")
            return

        logger.info(
            "PPT 共加载 %d 页，已完成预翻译。", len(self.repository.slides)
        )

        if HAS_WIN32:
            self.monitor = PowerPointSlideMonitor(
                on_change=self._emit_slide_index,
                poll_interval=self.poll_interval,
            )
            self.monitor.start()
        else:
            logger.warning(
                "当前系统非 Windows，无法自动监控幻灯片。请手动调用"
                " manual_update(index)。"
            )

        # 在启动时推送第一页内容
        self._emit_slide_index(1)

    def stop(self) -> None:
        if self.monitor:
            self.monitor.stop()
            self.monitor.join(timeout=2)

    def manual_update(self, index: int) -> None:
        """Allow manual update for non-Windows hosts."""

        self._emit_slide_index(index)

    def _emit_slide_index(self, index: int, _text: str = "", _translated: str = "") -> None:
        source, translated = self.repository.get_slide(index)
        if self.on_slide_text:
            self.on_slide_text(index, source, translated)

