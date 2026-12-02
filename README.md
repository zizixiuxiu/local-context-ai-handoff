# 本地零外发客户沟通沉淀与 AI 需求转交工作台 · Local Context AI Handoff

[中文](#中文) · [English](#english)

## 中文

严格绑定 `127.0.0.1` 的纯本地客户沟通沉淀与 AI 研发上下文转交工作台（零云端外发、只读挂载加密库、Swift 端侧离线语音转写）。

### 核心架构
- **严格零外发网络边界**：仅监听 `127.0.0.1` 同源访问，只读挂载 SQLCipher 本地消息库，支持多群上下文检索。
- **端侧离线语音转写（macOS Swift）**：内含 [wx_speech.swift](./wx_speech.swift)，直接调用 Apple `SpeechAnalyzer` 进行全离线长语音转写（SILK → WAV → 文本回写 SQLite FTS 索引，检索 `<30ms`）。
- **无损结构化导出**：将口头需求、语音逐字稿与报价表关联上下文一键整理为结构化 Markdown，直接投喂 AI 编程助手。

### 编译离线语音组件 & 启动（macOS）

```bash
swiftc -O -parse-as-library wx_speech.swift -o wx_speech
python3 server.py
```

---

## English

A strict `127.0.0.1` loopback, zero-outbound workbench that converts local chat archives and voice notes into structured context for AI-assisted software delivery.

### Highlights
- **Zero-Outbound Local Boundary**: Strict `127.0.0.1` server, read-only SQLCipher mounting, and `<30ms` SQLite FTS retrieval.
- **On-Device Speech-to-Text (`wx_speech.swift`)**: Offline SILK-to-WAV transcription via macOS Apple `SpeechAnalyzer`.

```bash
swiftc -O -parse-as-library wx_speech.swift -o wx_speech
python3 server.py
```
