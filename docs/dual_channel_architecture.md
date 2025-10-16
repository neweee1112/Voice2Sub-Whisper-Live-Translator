# 语音 + PPT 同声翻译架构设计

本说明概述新版 Voice2Sub 在学术会议场景下实现“语音字幕 + 幻灯片翻译”双通道的核心流程与关键模块。

## 总体流程

```
┌─────────────┐     ┌─────────────┐     ┌────────────────┐
│ 麦克风输入  │──▶──│ WhisperX ASR │──▶──│ SubtitleWindow  │
└─────────────┘     └─────────────┘     │ 语音原文 & 译文 │
                                         └────────┬───────┘
                                                  │
                                                  ▼
                                   ┌────────────────────────┐
                                   │ PPTTranslationController│
                                   ├─────────────┬──────────┤
                                   │ Slide Loader│ Slide V2V │
                                   └─────────────┴──────────┘
                                                  │
                                                  ▼
                                         ┌────────────────┐
                                         │ SubtitleWindow │
                                         │ PPT 原文 & 译文│
                                         └────────────────┘
```

## 核心模块

### 1. `MicTranscriberVAD`
- 基于 WhisperX 提供实时语音识别。
- 通过缓冲去重与音量阈值保证识别稳定性。
- 回调 `handle_text` 将识别结果交给翻译与 UI。

### 2. `TextTranslator`
- 优先使用 Google 翻译（在线），自动回退 Argos Translate（离线）。
- 提供统一的 `translate(text)` 接口，被语音字幕与 PPT 翻译共用。

### 3. `PPTTranslationController`
- `SlideTextRepository`
  - 使用 `python-pptx` 解析幻灯片文字。
  - 启动阶段预翻译全部页，提高切换响应速度。
- `PowerPointSlideMonitor`
  - Windows 平台通过 `pywin32` 访问正在播放的 PowerPoint 幻灯片。
  - 以 1s（可配置）轮询页码，触发 UI 更新。
  - 非 Windows 平台提供 `manual_update()` 以便手动同步。
- 统一回调 `handle_ppt` 更新 UI。

### 4. `SubtitleWindow`
- 新增 PPT 译文区域，展示页码、原文、译文。
- 语音字幕与 PPT 内容共享窗口，便于投影或屏幕共享。

## 部署建议

| 角色 | 硬件 | 系统 | 备注 |
| --- | --- | --- | --- |
| 演讲者 | 标准笔记本 | Windows 10/11 | 需安装 PowerPoint，运行本工具。|
| 会场大屏 | HDMI 复制或推流 | 任意 | 投影 Voice2Sub 窗口，或使用 OBS 捕获。|
| 远程参会 | — | — | 可通过会议软件共享 Voice2Sub 窗口。|

## 实时性策略

1. **并行处理**：语音识别与 PPT 翻译在独立线程中运行，互不阻塞。
2. **预翻译缓存**：PPT 在会前预翻译，切换页码时直接展示缓存结果。
3. **轻量 UI**：PyQt5 仅渲染简单文本，保证刷新流畅。
4. **日志追踪**：`log_writer.LogWriter` 记录所有字幕，便于会后校对。

## 未来增强

- 引入 OCR 支持 PDF/图片型幻灯片。
- 和会议软件（如 Zoom、腾讯会议）联动，自动共享字幕窗口。
- 引入多语种并发翻译，支持多语言观众。
- 集成云端 TTS，生成目标语言语音播报。

