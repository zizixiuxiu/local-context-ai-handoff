#!/usr/bin/env python3
"""Local-only HTTP API & static server for wx-dashboard (127.0.0.1 only)."""

from __future__ import annotations

import argparse
import csv
import hashlib
import html as html_lib
import io
import json
import mimetypes
import os
import re
import shutil
import sqlite3
import subprocess
import tempfile
import threading
import time
import uuid
import xml.etree.ElementTree as ET
import zipfile
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import parse_qs, quote, urlparse

try:
    import pilk  # type: ignore
except ImportError:
    pilk = None

try:
    import httpx  # type: ignore
except ImportError:
    httpx = None

try:
    import openpyxl  # type: ignore
except ImportError:
    openpyxl = None

try:
    import xlrd  # type: ignore
except ImportError:
    xlrd = None

try:
    import docx  # type: ignore
except ImportError:
    docx = None

try:
    import fitz  # type: ignore
except ImportError:
    fitz = None

BASE_DIR = Path(__file__).resolve().parent
INDEX_HTML = BASE_DIR / "index.html"
WX_CLI_DIR = Path.home() / ".wx-cli"
ATTACH_CACHE_DIR = WX_CLI_DIR / "dashboard_attach_cache"
VOICE_CACHE_DIR = WX_CLI_DIR / "dashboard_voice_cache"
AI_CONFIG_PATH = WX_CLI_DIR / "dashboard_ai_config.json"
AI_HISTORY_PATH = WX_CLI_DIR / "dashboard_summaries.json"

ALLOWED_MSG_TYPES = {
    "text", "image", "voice", "video", "card", "sticker",
    "location", "link", "file", "appmsg", "call", "system", "revoke",
}
ALLOWED_FAV_TYPES = {
    "text", "image", "article", "card", "video", "voice", "file",
    "chat_record", "note", "record_note", "location", "other",
}
ALLOWED_EXPORT_FORMATS = {"markdown", "txt", "json", "yaml"}
DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
ATTACH_ID_RE = re.compile(r"^[A-Za-z0-9_-]{8,512}$")
SVR_ID_RE = re.compile(r"^\d{1,22}$")
SUMMARY_ID_RE = re.compile(r"^[a-f0-9]{8,32}$")

DEFAULT_SYSTEM_PROMPT = (
    "你是一位严谨、简洁的中文个人微信档案与信息整理助手。"
    "严格依据提供的聊天记录进行归纳，不编造不存在的事实；"
    "保留关键人名、时间点、数字、链接与明确结论，使用结构化 Markdown 输出。"
)

SUMMARY_TEMPLATES: dict[str, str] = {
    "digest": (
        "请对以下微信聊天记录生成【综合纪要】：\n"
        "1. **核心概览**（2-3 句话概括讨论主题与整体状态）\n"
        "2. **主要议题与结论**（按主题分点，注明关键发言人、数据或结论）\n"
        "3. **待办与后续跟进**（如有明确任务、时间节点或需回复事项请列出；若无则写“无明确待办”）\n"
        "4. **重要链接 / 文件 / 关键信息摘录**（如有）"
    ),
    "action_items": (
        "请从以下微信聊天记录中精准提取【待办事项、决策与风险点】：\n"
        "1. **待办清单 (Action Items)**：用表格或列表写明「事项 / 相关人 / 截止或时间线索 / 当前状态」\n"
        "2. **已达成结论与决策**\n"
        "3. **悬而未决或需要我回复确认的问题**"
    ),
    "group_report": (
        "请将以下群聊记录整理为【群聊脱水日报】：\n"
        "- 自动忽略寒暄、表情和无信息量水群\n"
        "- 按话题聚类，每条话题给出：核心观点、关键人物、高价值信息/资源\n"
        "- 最后附一段「最值得关注的 3 件事」"
    ),
    "qa": "请严格基于以下微信聊天记录，直接、准确地回答用户问题，并引用对应发言人与时间作为依据。",
}

DEFAULT_AI_CONFIG: dict[str, Any] = {
    "provider": "deepseek",
    "base_url": "https://api.deepseek.com/v1",
    "api_key": "",
    "model": "deepseek-chat",
    "temperature": 0.3,
    "max_tokens": 8192,
    "system_prompt": DEFAULT_SYSTEM_PROMPT,
}

_cache_lock = threading.Lock()
_ttl_cache: dict[str, tuple[float, Any]] = {}
_key_locks_guard = threading.Lock()
_key_locks: dict[str, threading.Lock] = {}
_ai_cfg_lock = threading.Lock()
_ai_hist_lock = threading.Lock()


def get_key_lock(key: str) -> threading.Lock:
    with _key_locks_guard:
        lk = _key_locks.get(key)
        if lk is None:
            lk = threading.Lock()
            _key_locks[key] = lk
        return lk


def find_wx_bin() -> str:
    found = shutil.which("wx")
    if found:
        return found
    candidate = Path.home() / ".local" / "bin" / "wx"
    if candidate.exists():
        return str(candidate)
    raise RuntimeError("wx binary not found in PATH or ~/.local/bin/wx")


WX_BIN = find_wx_bin()
FFMPEG_BIN = shutil.which("ffmpeg")
WX_SPEECH_BIN = BASE_DIR / "wx_speech"


def cache_get(key: str, ttl: float) -> Any | None:
    now = time.monotonic()
    with _cache_lock:
        item = _ttl_cache.get(key)
        if item and (now - item[0]) < ttl:
            return item[1]
    return None


def cache_set(key: str, val: Any) -> None:
    with _cache_lock:
        _ttl_cache[key] = (time.monotonic(), val)


def cache_clear() -> None:
    with _cache_lock:
        _ttl_cache.clear()


def run_wx(args: list[str], timeout: float = 25.0, parse_json: bool = True) -> Any:
    cmd = [WX_BIN, *args]
    t0 = time.monotonic()
    proc = subprocess.run(
        cmd,
        capture_output=True,
        text=True,
        timeout=timeout,
        check=False,
    )
    elapsed_ms = int((time.monotonic() - t0) * 1000)
    if proc.returncode != 0:
        err_msg = (proc.stderr or proc.stdout or f"wx exited with {proc.returncode}").strip()
        raise RuntimeError(err_msg)
    if not parse_json:
        return {"text": proc.stdout, "elapsed_ms": elapsed_ms}
    raw = proc.stdout.strip()
    if not raw:
        return None
    try:
        return json.loads(raw)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Invalid JSON from wx {' '.join(args[:2])}: {exc}") from exc


def clamp_int(val: str | None, default: int, lo: int, hi: int) -> int:
    if not val:
        return default
    try:
        n = int(val)
    except ValueError:
        return default
    return max(lo, min(hi, n))


def clean_date(val: str | None) -> str | None:
    if not val:
        return None
    val = val.strip()
    return val if DATE_RE.match(val) else None


def guess_mime(data: bytes, fmt: str = "") -> str:
    fmt = (fmt or "").lower()
    if data.startswith(b"\xff\xd8\xff") or fmt in ("jpg", "jpeg"):
        return "image/jpeg"
    if data.startswith(b"\x89PNG\r\n\x1a\n") or fmt == "png":
        return "image/png"
    if data.startswith((b"GIF87a", b"GIF89a")) or fmt == "gif":
        return "image/gif"
    if (data[:4] == b"RIFF" and data[8:12] == b"WEBP") or fmt == "webp":
        return "image/webp"
    if fmt in ("heic", "hevc", "heif"):
        return "image/heic"
    return "application/octet-stream"


def mask_key(key: str) -> str:
    if not key:
        return ""
    if len(key) <= 8:
        return "*" * len(key)
    return f"{key[:4]}{'*' * min(12, len(key) - 8)}{key[-4:]}"


# ── AI Config & History Persistence ─────────────────────────────────────────

def load_ai_config() -> dict[str, Any]:
    with _ai_cfg_lock:
        cfg = dict(DEFAULT_AI_CONFIG)
        if AI_CONFIG_PATH.exists():
            try:
                saved = json.loads(AI_CONFIG_PATH.read_text(encoding="utf-8"))
                if isinstance(saved, dict):
                    cfg.update(saved)
            except Exception:
                pass
        return cfg


def public_ai_config(cfg: dict[str, Any]) -> dict[str, Any]:
    key = str(cfg.get("api_key") or "")
    return {
        "provider": cfg.get("provider", "deepseek"),
        "base_url": cfg.get("base_url", DEFAULT_AI_CONFIG["base_url"]),
        "model": cfg.get("model", DEFAULT_AI_CONFIG["model"]),
        "temperature": float(cfg.get("temperature", 0.3)),
        "max_tokens": int(cfg.get("max_tokens", 2048)),
        "system_prompt": cfg.get("system_prompt", DEFAULT_SYSTEM_PROMPT),
        "has_api_key": bool(key),
        "api_key_masked": mask_key(key),
    }


def save_ai_config(update: dict[str, Any]) -> dict[str, Any]:
    with _ai_cfg_lock:
        cfg = dict(DEFAULT_AI_CONFIG)
        if AI_CONFIG_PATH.exists():
            try:
                saved = json.loads(AI_CONFIG_PATH.read_text(encoding="utf-8"))
                if isinstance(saved, dict):
                    cfg.update(saved)
            except Exception:
                pass

        if "provider" in update and isinstance(update["provider"], str):
            cfg["provider"] = update["provider"].strip()[:40] or "deepseek"
        if "base_url" in update and isinstance(update["base_url"], str):
            base = update["base_url"].strip().rstrip("/")
            if base and not re.match(r"^https?://", base, re.I):
                raise ValueError("Base URL 必须以 http:// 或 https:// 开头")
            if base:
                cfg["base_url"] = base
        if "model" in update and isinstance(update["model"], str):
            m = update["model"].strip()[:120]
            if m:
                cfg["model"] = m
        if "temperature" in update:
            try:
                t = float(update["temperature"])
                cfg["temperature"] = max(0.0, min(2.0, t))
            except (TypeError, ValueError):
                pass
        if "max_tokens" in update:
            try:
                mt = int(update["max_tokens"])
                cfg["max_tokens"] = max(256, min(32768, mt))
            except (TypeError, ValueError):
                pass
        if "system_prompt" in update and isinstance(update["system_prompt"], str):
            sp = update["system_prompt"].strip()
            cfg["system_prompt"] = sp or DEFAULT_SYSTEM_PROMPT

        if update.get("clear_api_key"):
            cfg["api_key"] = ""
        elif isinstance(update.get("api_key"), str) and update["api_key"].strip():
            cfg["api_key"] = update["api_key"].strip()

        WX_CLI_DIR.mkdir(parents=True, exist_ok=True)
        AI_CONFIG_PATH.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")
        os.chmod(AI_CONFIG_PATH, 0o600)
        return public_ai_config(cfg)


def load_ai_history() -> list[dict[str, Any]]:
    with _ai_hist_lock:
        if not AI_HISTORY_PATH.exists():
            return []
        try:
            data = json.loads(AI_HISTORY_PATH.read_text(encoding="utf-8"))
            return data if isinstance(data, list) else []
        except Exception:
            return []


def append_ai_history(record: dict[str, Any]) -> None:
    with _ai_hist_lock:
        items = []
        if AI_HISTORY_PATH.exists():
            try:
                loaded = json.loads(AI_HISTORY_PATH.read_text(encoding="utf-8"))
                if isinstance(loaded, list):
                    items = loaded
            except Exception:
                items = []
        items.insert(0, record)
        items = items[:50]
        WX_CLI_DIR.mkdir(parents=True, exist_ok=True)
        AI_HISTORY_PATH.write_text(json.dumps(items, ensure_ascii=False, indent=2), encoding="utf-8")
        os.chmod(AI_HISTORY_PATH, 0o600)


def delete_ai_history(item_id: str) -> bool:
    if not SUMMARY_ID_RE.match(item_id):
        return False
    with _ai_hist_lock:
        if not AI_HISTORY_PATH.exists():
            return False
        try:
            items = json.loads(AI_HISTORY_PATH.read_text(encoding="utf-8"))
            if not isinstance(items, list):
                return False
        except Exception:
            return False
        new_items = [x for x in items if x.get("id") != item_id]
        if len(new_items) == len(items):
            return False
        AI_HISTORY_PATH.write_text(json.dumps(new_items, ensure_ascii=False, indent=2), encoding="utf-8")
        os.chmod(AI_HISTORY_PATH, 0o600)
        return True


def chat_completions_url(base_url: str) -> str:
    base = base_url.strip().rstrip("/")
    if base.endswith("/chat/completions"):
        return base
    return f"{base}/chat/completions"


# ── Media Extraction (Image .dat & Voice .silk -> .wav) ────────────────────

def transcode_to_jpeg_if_needed(raw: bytes, fmt: str) -> tuple[bytes, str]:
    """Convert WeChat wxgf/HEVC or HEIC images into browser-universal JPEG."""
    is_wxgf = raw.startswith(b"wxgf")
    is_heic = (fmt or "").lower() in ("hevc", "heic", "heif") or (len(raw) > 12 and raw[4:8] == b"ftyp" and any(b in raw[8:16] for b in (b"heic", b"heix", b"mif1", b"msf1")))
    if not is_wxgf and not is_heic:
        return raw, fmt

    if is_wxgf and FFMPEG_BIN:
        idx = raw.find(b"\x00\x00\x00\x01\x40\x01")
        if idx < 0:
            idx = raw.find(b"\x00\x00\x00\x01")
        if idx >= 0:
            proc = subprocess.run(
                [FFMPEG_BIN, "-loglevel", "error", "-f", "hevc", "-i", "pipe:0",
                 "-frames:v", "1", "-q:v", "3", "-f", "image2pipe", "-vcodec", "mjpeg", "pipe:1"],
                input=raw[idx:],
                capture_output=True,
                timeout=15.0,
            )
            if proc.returncode == 0 and proc.stdout.startswith(b"\xff\xd8\xff"):
                return proc.stdout, "jpg"

    if is_heic:
        with tempfile.TemporaryDirectory(prefix="wx_heic_") as td:
            in_p = Path(td) / "in.heic"
            out_p = Path(td) / "out.jpg"
            in_p.write_bytes(raw)
            if shutil.which("sips"):
                r = subprocess.run(["sips", "-s", "format", "jpeg", str(in_p), "--out", str(out_p)], capture_output=True, timeout=15.0)
                if r.returncode == 0 and out_p.exists() and out_p.stat().st_size > 0:
                    return out_p.read_bytes(), "jpg"
            if FFMPEG_BIN:
                r = subprocess.run([FFMPEG_BIN, "-loglevel", "error", "-y", "-i", str(in_p), "-frames:v", "1", "-q:v", "3", str(out_p)], capture_output=True, timeout=15.0)
                if r.returncode == 0 and out_p.exists() and out_p.stat().st_size > 0:
                    return out_p.read_bytes(), "jpg"

    return raw, fmt


def extract_attachment(attachment_id: str) -> tuple[bytes, str]:
    if not ATTACH_ID_RE.match(attachment_id):
        raise ValueError("Invalid attachment_id format")

    ATTACH_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    os.chmod(ATTACH_CACHE_DIR, 0o700)

    digest = hashlib.sha256(attachment_id.encode("utf-8")).hexdigest()[:32]
    data_path = ATTACH_CACHE_DIR / f"{digest}.bin"
    meta_path = ATTACH_CACHE_DIR / f"{digest}.json"

    with get_key_lock(f"att:{digest}"):
        if data_path.exists() and data_path.stat().st_size > 0:
            fmt = ""
            if meta_path.exists():
                try:
                    fmt = json.loads(meta_path.read_text(encoding="utf-8")).get("format", "")
                except Exception:
                    fmt = ""
            raw = data_path.read_bytes()
            new_raw, new_fmt = transcode_to_jpeg_if_needed(raw, fmt)
            if new_raw is not raw:
                data_path.write_bytes(new_raw)
                os.chmod(data_path, 0o600)
                meta_path.write_text(json.dumps({"format": new_fmt}), encoding="utf-8")
                os.chmod(meta_path, 0o600)
                raw, fmt = new_raw, new_fmt
            return raw, guess_mime(raw, fmt)

        res = run_wx(
            ["extract", "--json", "--overwrite", "-o", str(data_path), "--", attachment_id],
            timeout=20.0,
        )
        fmt = res.get("format", "") if isinstance(res, dict) else ""
        if data_path.exists() and data_path.stat().st_size > 0:
            raw = data_path.read_bytes()
            raw, fmt = transcode_to_jpeg_if_needed(raw, fmt)
            data_path.write_bytes(raw)
            os.chmod(data_path, 0o600)
            meta_path.write_text(json.dumps({"format": fmt}), encoding="utf-8")
            os.chmod(meta_path, 0o600)
            return raw, guess_mime(raw, fmt)
        raise RuntimeError("图片解密失败：本地可能未下载原图或缓存已清理")


def extract_voice_wav(svr_id: str, chat: str = "") -> tuple[bytes, str]:
    if not SVR_ID_RE.match(svr_id):
        raise ValueError("Invalid svr_id format")

    VOICE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    os.chmod(VOICE_CACHE_DIR, 0o700)

    wav_path = VOICE_CACHE_DIR / f"{svr_id}.wav"
    with get_key_lock(f"voice:{svr_id}"):
        if wav_path.exists() and wav_path.stat().st_size > 44:
            return wav_path.read_bytes(), "audio/wav"

        with tempfile.TemporaryDirectory(prefix="wx_voice_") as td:
            silk_path = Path(td) / f"{svr_id}.silk"
            args = ["media", "voice", "-o", str(silk_path)]
            if chat:
                args.extend(["--chat", chat])
            args.extend(["--", svr_id])
            run_wx(args, timeout=20.0, parse_json=False)
            if not silk_path.exists() or silk_path.stat().st_size == 0:
                raise RuntimeError("未找到对应语音音频数据")

            raw_head = silk_path.read_bytes()[:16]
            tmp_wav = Path(td) / f"{svr_id}.wav"

            if b"#!SILK_V3" in raw_head:
                if pilk is None:
                    raise RuntimeError("未安装 pilk，无法解码微信 SILK 语音")
                pilk.silk_to_wav(str(silk_path), str(tmp_wav))
            elif FFMPEG_BIN:
                proc = subprocess.run(
                    [FFMPEG_BIN, "-y", "-i", str(silk_path), "-ar", "24000", "-ac", "1", str(tmp_wav)],
                    capture_output=True,
                    text=True,
                    timeout=20.0,
                )
                if proc.returncode != 0:
                    raise RuntimeError(f"ffmpeg 语音转码失败: {proc.stderr[-160:]}")
            else:
                raise RuntimeError("无法识别的语音格式且缺少 ffmpeg")

            if not tmp_wav.exists() or tmp_wav.stat().st_size <= 44:
                raise RuntimeError("语音转码输出为空")

            wav_bytes = tmp_wav.read_bytes()
            wav_path.write_bytes(wav_bytes)
            os.chmod(wav_path, 0o600)
            return wav_bytes, "audio/wav"


def get_cached_voice_transcript(svr_id: str) -> str | None:
    if not svr_id or not SVR_ID_RE.match(svr_id):
        return None
    txt_path = VOICE_CACHE_DIR / f"{svr_id}.txt"
    if not txt_path.exists():
        return None
    try:
        return txt_path.read_text(encoding="utf-8")
    except Exception:
        return None


def attach_cached_transcripts(messages: list[dict[str, Any]]) -> None:
    for m in messages:
        if is_voice_msg(m) and m.get("svr_id"):
            cached = get_cached_voice_transcript(str(m["svr_id"]))
            if cached is not None:
                m["transcript"] = cached


def transcribe_voice(svr_id: str, chat: str = "") -> dict[str, Any]:
    if not SVR_ID_RE.match(svr_id):
        raise ValueError("Invalid svr_id format")
    if not WX_SPEECH_BIN.exists():
        raise RuntimeError("未找到 macOS 语音识别组件 wx_speech")

    VOICE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    os.chmod(VOICE_CACHE_DIR, 0o700)
    txt_path = VOICE_CACHE_DIR / f"{svr_id}.txt"

    with get_key_lock(f"stt:{svr_id}"):
        if txt_path.exists():
            return {"ok": True, "svr_id": svr_id, "text": txt_path.read_text(encoding="utf-8"), "cached": True}

        extract_voice_wav(svr_id, chat)
        wav_path = VOICE_CACHE_DIR / f"{svr_id}.wav"
        proc = subprocess.run(
            [str(WX_SPEECH_BIN), str(wav_path)],
            capture_output=True,
            text=True,
            timeout=45.0,
        )
        if proc.returncode != 0:
            raise RuntimeError((proc.stderr or proc.stdout or "macOS Speech 识别失败").strip()[:240])
        data = json.loads(proc.stdout)
        item = (data.get("results") or [{}])[0]
        if not item.get("ok"):
            raise RuntimeError(item.get("error") or "语音转写失败")
        text = str(item.get("text") or "").strip()
        txt_path.write_text(text, encoding="utf-8")
        os.chmod(txt_path, 0o600)
        return {"ok": True, "svr_id": svr_id, "text": text, "cached": False}


def transcribe_voices_batch(items: list[tuple[str, str]], max_count: int = 25) -> dict[str, str]:
    """Batch-transcribe voice messages via macOS native SpeechAnalyzer with disk cache."""
    if not WX_SPEECH_BIN.exists() or not items:
        return {}
    VOICE_CACHE_DIR.mkdir(parents=True, exist_ok=True)
    os.chmod(VOICE_CACHE_DIR, 0o700)

    deduped: list[tuple[str, str]] = []
    seen: set[str] = set()
    for sid, chat in items:
        if sid and SVR_ID_RE.match(sid) and sid not in seen:
            seen.add(sid)
            deduped.append((sid, chat))
            if len(deduped) >= max_count:
                break

    out: dict[str, str] = {}
    missing: list[tuple[str, str]] = []
    for sid, chat in deduped:
        cached = get_cached_voice_transcript(sid)
        if cached is not None:
            out[sid] = cached
        else:
            missing.append((sid, chat))

    if not missing:
        return out

    wav_map: dict[str, str] = {}

    def _prep(pair: tuple[str, str]) -> tuple[str, str | None]:
        sid, chat = pair
        try:
            extract_voice_wav(sid, chat)
            p = VOICE_CACHE_DIR / f"{sid}.wav"
            return sid, str(p) if p.exists() else None
        except Exception:
            return sid, None

    with ThreadPoolExecutor(max_workers=4) as pool:
        for sid, wp in pool.map(_prep, missing):
            if wp:
                wav_map[wp] = sid

    if not wav_map:
        return out

    try:
        proc = subprocess.run(
            [str(WX_SPEECH_BIN), *wav_map.keys()],
            capture_output=True,
            text=True,
            timeout=90.0,
        )
        if proc.returncode == 0 and proc.stdout.strip():
            parsed = json.loads(proc.stdout)
            for res in parsed.get("results", []):
                wp = res.get("path")
                sid = wav_map.get(wp)
                if sid and res.get("ok"):
                    text = str(res.get("text") or "").strip()
                    txt_path = VOICE_CACHE_DIR / f"{sid}.txt"
                    txt_path.write_text(text, encoding="utf-8")
                    os.chmod(txt_path, 0o600)
                    out[sid] = text
    except Exception:
        pass
    return out


def is_image_msg(m: dict[str, Any]) -> bool:
    return (
        m.get("type_id") == "image"
        or m.get("type") in ("image", "图片")
        or m.get("type_code") == 3
    )


def is_voice_msg(m: dict[str, Any]) -> bool:
    return (
        m.get("type_id") == "voice"
        or m.get("type") in ("voice", "语音")
        or m.get("type_code") == 34
    )


def enrich_history_images(chat: str, messages: list[dict[str, Any]], since: str | None, until: str | None) -> None:
    """Attach official attachment_id onto image messages by matching local_id."""
    img_msgs = [m for m in messages if is_image_msg(m) and m.get("local_id") is not None]
    if not img_msgs:
        return
    try:
        args = ["attachments", "--json", "--kind", "image", "-n", "120"]
        if since:
            args.extend(["--since", since])
        if until:
            args.extend(["--until", until])
        args.extend(["--", chat])
        att = run_wx(args, timeout=20.0)
        by_lid: dict[int, str] = {}
        for a in (att or {}).get("attachments", []):
            lid = a.get("local_id")
            aid = a.get("attachment_id")
            if lid is not None and aid:
                by_lid[int(lid)] = aid
        for m in img_msgs:
            lid = int(m["local_id"])
            if lid in by_lid:
                m["attachment_id"] = by_lid[lid]
    except Exception:
        pass


def fetch_global_images(limit: int, since: str | None, until: str | None) -> list[dict[str, Any]]:
    args = ["timeline", "--json", "--type", "image", "-n", str(limit)]
    if since:
        args.extend(["--since", since])
    if until:
        args.extend(["--until", until])
    tl = run_wx(args, timeout=25.0) or {}
    msgs = list(reversed(tl.get("messages", [])))
    if not msgs:
        return []

    distinct_chats = list(dict.fromkeys(m["username"] for m in msgs if m.get("username")))[:18]
    att_map: dict[tuple[str, int], str] = {}

    def fetch_one(uname: str) -> list[tuple[str, int, str]]:
        a_args = ["attachments", "--json", "--kind", "image", "-n", "60"]
        if since:
            a_args.extend(["--since", since])
        if until:
            a_args.extend(["--until", until])
        a_args.extend(["--", uname])
        res = run_wx(a_args, timeout=15.0) or {}
        out: list[tuple[str, int, str]] = []
        for a in res.get("attachments", []):
            if a.get("local_id") is not None and a.get("attachment_id"):
                out.append((uname, int(a["local_id"]), a["attachment_id"]))
        return out

    with ThreadPoolExecutor(max_workers=6) as pool:
        for res in pool.map(lambda u: fetch_one(u) if u else [], distinct_chats):
            for uname, lid, aid in res:
                att_map[(uname, lid)] = aid

    enriched = []
    for m in msgs:
        uname = m.get("username", "")
        lid = m.get("local_id")
        aid = att_map.get((uname, int(lid))) if lid is not None else None
        if aid:
            enriched.append({
                "attachment_id": aid,
                "chat": m.get("chat") or uname,
                "username": uname,
                "chat_type": m.get("chat_type", ""),
                "is_group": bool(m.get("is_group")),
                "sender": m.get("sender") or "",
                "local_id": lid,
                "timestamp": m.get("timestamp"),
                "time": m.get("time"),
            })
    return enriched


# ── Overview Builder ────────────────────────────────────────────────────────

def build_overview(limit: int, force_refresh: bool = False) -> dict[str, Any]:
    cache_key = f"overview:{limit}"
    if not force_refresh:
        cached = cache_get(cache_key, ttl=8.0)
        if cached is not None:
            return cached

    t0 = time.monotonic()
    with ThreadPoolExecutor(max_workers=5) as pool:
        f_sessions = pool.submit(run_wx, ["sessions", "--json", "-n", str(limit)])
        f_unread = pool.submit(run_wx, ["unread", "--json", "-n", "100"])
        f_timeline = pool.submit(run_wx, ["timeline", "--json", "-n", "200"])
        f_doctor = pool.submit(run_wx, ["doctor", "--json"])
        f_keys = pool.submit(run_wx, ["key", "list", "--json"])

        sessions_res = f_sessions.result() or {}
        unread_res = f_unread.result() or {}
        timeline_res = f_timeline.result() or {}
        doctor_res = f_doctor.result() or {}
        keys_res = f_keys.result() or {}

    sessions = sessions_res.get("sessions", [])
    unread_sessions = unread_res.get("sessions", [])
    timeline_msgs = timeline_res.get("messages", [])
    fill_private_senders(timeline_msgs)
    checks = doctor_res.get("checks", [])

    type_counts = Counter(s.get("chat_type", "unknown") for s in sessions)
    human_unread = [s for s in unread_sessions if s.get("chat_type") in ("private", "group")]
    unread_human_msgs = sum(int(s.get("unread", 0)) for s in human_unread)
    unread_total_msgs = sum(int(s.get("unread", 0)) for s in unread_sessions)

    now_dt = datetime.now()
    today_start = int(datetime(now_dt.year, now_dt.month, now_dt.day).timestamp())
    hourly = [0] * 24
    today_msgs = 0
    today_chats: set[str] = set()
    recent_chat_counts: Counter[tuple[str, str, str]] = Counter()
    recent_type_counts: Counter[str] = Counter()

    for m in timeline_msgs:
        ts = int(m.get("timestamp") or 0)
        if ts > 0:
            dt = datetime.fromtimestamp(ts)
            hourly[dt.hour] += 1
            if ts >= today_start:
                today_msgs += 1
                if m.get("username"):
                    today_chats.add(m["username"])
        uname = m.get("username", "")
        cname = m.get("chat") or uname
        ctype = m.get("chat_type", "unknown")
        if uname:
            recent_chat_counts[(uname, cname, ctype)] += 1
        recent_type_counts[m.get("type", "unknown")] += 1

    top_recent_chats = [
        {"username": u, "chat": c, "chat_type": t, "count": cnt}
        for (u, c, t), cnt in recent_chat_counts.most_common(8)
    ]

    daemon_ok = any(c.get("name") == "daemon socket" and c.get("ok") for c in checks)
    fts_ok = any(c.get("name") == "message_fts 密钥" and c.get("ok") for c in checks)
    doctor_all_ok = all(bool(c.get("ok")) for c in checks) if checks else False

    meta = sessions_res.get("meta") or {}
    payload = {
        "ok": True,
        "elapsed_ms": int((time.monotonic() - t0) * 1000),
        "generated_at": int(time.time()),
        "summary": {
            "sessions_loaded": len(sessions),
            "sessions_by_type": {
                "private": type_counts.get("private", 0),
                "group": type_counts.get("group", 0),
                "official_account": type_counts.get("official_account", 0),
                "folded": type_counts.get("folded", 0),
            },
            "unread_human_chats": len(human_unread),
            "unread_human_msgs": unread_human_msgs,
            "unread_total_chats": len(unread_sessions),
            "unread_total_msgs": unread_total_msgs,
            "today_messages": today_msgs,
            "today_active_chats": len(today_chats),
            "timeline_sample_size": len(timeline_msgs),
            "hourly": [{"hour": h, "count": hourly[h]} for h in range(24)],
            "recent_types": [
                {"type": t, "count": c} for t, c in recent_type_counts.most_common(8)
            ],
            "top_recent_chats": top_recent_chats,
            "health": {
                "keys_count": keys_res.get("count", 0),
                "keys_total": keys_res.get("count", 0)
                + keys_res.get("critical_missing", 0)
                + keys_res.get("optional_missing", 0),
                "critical_missing": keys_res.get("critical_missing", 0),
                "optional_missing": keys_res.get("optional_missing", 0),
                "daemon_ok": daemon_ok,
                "fts_ok": fts_ok,
                "doctor_all_ok": doctor_all_ok,
                "status": meta.get("status", "ok"),
                "unknown_shards": meta.get("unknown_shards", []),
                "latest_timestamp": meta.get("chat_latest_timestamp", 0),
            },
        },
        "sessions": sessions,
        "unread_sessions": unread_sessions,
        "timeline": list(reversed(timeline_msgs))[:60],
        "meta": meta,
    }
    cache_set(cache_key, payload)
    return payload


# ── Real Address Book Contacts (contact.db + session.db) ───────────────────

INTERNAL_SYSTEM_ACCOUNTS = {
    "brandsessionholder",
    "notifymessage",
    "fmessage",
    "medianote",
    "floatbottle",
    "qmessage",
    "tmessage",
    "qqmail",
    "weibo",
    "newsapp",
    "mphelper",
    "weixin",
    "qqsync",
    "qbrowser",
    "exmail_tool",
    "feedsapp",
    "masssendapp",
    "voiceinputapp",
    "linkedinplugin",
    "blogapp",
    "lbsapp",
    "shakeapp",
    "readerapp",
    "officialaccounts",
    "service_officialaccounts",
}


def wx_cached_db_path(rel_key: str) -> Path:
    digest = hashlib.md5(rel_key.encode("utf-8")).hexdigest()
    return WX_CLI_DIR / "cache" / f"{digest}.db"


def is_no_history_error(exc: Exception) -> bool:
    msg = str(exc)
    return ("找不到" in msg and "消息记录" in msg) or ("no messages" in msg.lower())


def _known_msg_md5s() -> set[str]:
    md5s: set[str] = set()
    sm_path = WX_CLI_DIR / "shard-meta.json"
    if sm_path.exists():
        try:
            sm = json.loads(sm_path.read_text(encoding="utf-8"))
            for sinfo in (sm.get("shards") or {}).values():
                if not isinstance(sinfo, dict):
                    continue
                tables = sinfo.get("tables")
                if isinstance(tables, dict):
                    for tname in tables.keys():
                        if isinstance(tname, str) and tname.startswith("Msg_"):
                            md5s.add(tname[4:].lower())
        except Exception:
            pass
    biz_db = wx_cached_db_path("message/biz_message_0.db")
    if biz_db.exists():
        try:
            bc = sqlite3.connect(f"file:{biz_db}?mode=ro", uri=True)
            try:
                for (tname,) in bc.execute(
                    "SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Msg_%'"
                ):
                    md5s.add(tname[4:].lower())
            finally:
                bc.close()
        except Exception:
            pass
    return md5s


def _load_contacts_catalog(force_refresh: bool = False) -> list[dict[str, Any]]:
    cache_key = "contacts:catalog:v1"
    if not force_refresh:
        cached = cache_get(cache_key, ttl=15.0)
        if cached is not None:
            return cached

    contact_db = wx_cached_db_path("contact/contact.db")
    session_db = wx_cached_db_path("session/session.db")
    if not contact_db.exists() or not session_db.exists():
        try:
            run_wx(["sessions", "--json", "-n", "1"], timeout=15.0)
        except Exception:
            pass

    if not contact_db.exists():
        raw = run_wx(["contacts", "--json", "-n", "1000"], timeout=20.0)
        raw_items = raw if isinstance(raw, list) else (raw.get("contacts", []) if isinstance(raw, dict) else [])
        fallback: list[dict[str, Any]] = []
        for item in raw_items:
            u = item.get("username") or ""
            d = item.get("display") or u
            fallback.append({
                "username": u,
                "alias": "",
                "display": d,
                "remark": "",
                "nick_name": d,
                "category": "group" if u.endswith("@chatroom") else ("official" if u.startswith("gh_") else "friend"),
                "is_group": u.endswith("@chatroom"),
                "is_wecom": u.endswith("@openim"),
                "has_history": False,
                "last_timestamp": 0,
                "unread_count": 0,
                "pinyin": d.lower(),
            })
        cache_set(cache_key, fallback)
        return fallback

    sess_info: dict[str, tuple[int, int, int]] = {}
    if session_db.exists():
        try:
            sc = sqlite3.connect(f"file:{session_db}?mode=ro", uri=True)
            try:
                for u, lts, unread, lmid in sc.execute(
                    "SELECT username, COALESCE(last_timestamp,0), COALESCE(unread_count,0), COALESCE(last_msg_locald_id,0) FROM SessionTable"
                ):
                    sess_info[u] = (int(lts or 0), int(unread or 0), int(lmid or 0))
            finally:
                sc.close()
        except Exception:
            pass

    msg_md5s = _known_msg_md5s()

    items: list[dict[str, Any]] = []
    cc = sqlite3.connect(f"file:{contact_db}?mode=ro", uri=True)
    try:
        rows = cc.execute(
            """
            SELECT username,
                   COALESCE(local_type, 0),
                   COALESCE(alias, ''),
                   COALESCE(flag, 0),
                   COALESCE(delete_flag, 0),
                   COALESCE(verify_flag, 0),
                   COALESCE(remark, ''),
                   COALESCE(nick_name, ''),
                   COALESCE(remark_quan_pin, ''),
                   COALESCE(quan_pin, '')
            FROM contact
            """
        ).fetchall()
    finally:
        cc.close()

    for username, local_type, alias, flag, delete_flag, verify_flag, remark, nick_name, r_qp, n_qp in rows:
        if not username or delete_flag != 0:
            continue
        if (
            username in INTERNAL_SYSTEM_ACCOUNTS
            or username.startswith("@placeholder")
            or username.startswith("fake_")
            or username.endswith("@weclaw")
            or username.endswith("@kefu.openim")
        ):
            continue

        lts, unread, lmid = sess_info.get(username, (0, 0, 0))
        md5_hex = hashlib.md5(username.encode("utf-8")).hexdigest()
        has_history = bool(lts > 0 or lmid > 0 or md5_hex in msg_md5s)

        is_group = username.endswith("@chatroom")
        is_wecom = username.endswith("@openim")
        is_official = bool(
            verify_flag != 0
            or username.startswith("gh_")
            or username.startswith("biz_")
            or username.endswith("@opencustomerservicemsg")
        )

        category = ""
        if is_group:
            category = "group"
        elif is_official:
            if local_type == 1 or has_history:
                category = "official"
            else:
                continue
        elif local_type == 1 and (flag & 1) == 1:
            category = "friend"
        elif local_type == 5 and is_wecom:
            category = "friend"
        elif local_type == 6 and is_wecom and has_history:
            category = "friend"
        elif local_type == 3 or (local_type == 6 and not has_history):
            category = "group_member"
        elif has_history and username == "filehelper":
            category = "friend"
        elif has_history and local_type in (0, 1, 2):
            category = "friend"
        else:
            continue

        display = remark or nick_name or username
        pinyin = (r_qp or n_qp or display).strip().lower()
        items.append({
            "username": username,
            "alias": alias,
            "display": display,
            "remark": remark,
            "nick_name": nick_name,
            "category": category,
            "is_group": is_group,
            "is_wecom": is_wecom,
            "has_history": has_history,
            "last_timestamp": lts,
            "unread_count": unread,
            "pinyin": pinyin,
        })

    cache_set(cache_key, items)
    return items


def resolve_contact_display(chat: str) -> str:
    try:
        for item in _load_contacts_catalog():
            if item["username"] == chat:
                return item["display"]
    except Exception:
        pass
    return chat


def list_contacts(
    q: str = "",
    ctype: str = "all",
    only_history: bool = False,
    limit: int = 200,
) -> dict[str, Any]:
    catalog = _load_contacts_catalog()
    counts = {
        "all": 0,
        "friend": 0,
        "group": 0,
        "official": 0,
        "group_member": 0,
        "with_history": 0,
    }
    for c in catalog:
        cat = c["category"]
        if cat in counts:
            counts[cat] += 1
        if cat != "group_member":
            counts["all"] += 1
            if c["has_history"]:
                counts["with_history"] += 1

    kw = q.strip().lower()
    valid_types = {"all", "friend", "group", "official", "group_member"}
    if ctype not in valid_types:
        ctype = "all"

    filtered: list[dict[str, Any]] = []
    for c in catalog:
        if ctype == "all":
            if c["category"] == "group_member":
                continue
        elif c["category"] != ctype:
            continue
        if only_history and not c["has_history"]:
            continue
        if kw:
            hay = " ".join(
                (c["display"], c["remark"], c["nick_name"], c["alias"], c["username"], c["pinyin"])
            ).lower()
            if kw not in hay:
                continue
        filtered.append(c)

    filtered.sort(
        key=lambda c: (
            0 if c["has_history"] else 1,
            -c["last_timestamp"],
            0 if c["remark"] else 1,
            c["pinyin"],
            c["display"].lower(),
        )
    )

    total = len(filtered)
    sliced = filtered[:limit]
    return {
        "ok": True,
        "count": len(sliced),
        "total": total,
        "counts": counts,
        "contacts": sliced,
    }


# ── Parsed Favorites (favorite.db XML + Contact Name Resolution) ───────────

FAV_TYPE_MAP: dict[int, tuple[str, str]] = {
    1: ("text", "文本"),
    2: ("image", "图片"),
    3: ("voice", "语音"),
    4: ("video", "视频"),
    5: ("article", "文章"),
    6: ("location", "位置"),
    7: ("music", "音乐"),
    8: ("file", "文件"),
    14: ("chat_record", "聊天记录"),
    16: ("card", "卡券"),
    17: ("chat_record", "聊天记录"),
    18: ("note", "笔记"),
    19: ("card", "小程序"),
    20: ("video", "视频号"),
    21: ("card", "音乐"),
}

FAV_DATAITEM_TYPE_LABELS: dict[str, str] = {
    "1": "文本",
    "2": "图片",
    "3": "语音",
    "4": "视频",
    "5": "链接",
    "6": "位置",
    "8": "文件",
    "17": "聊天记录",
    "19": "小程序",
}


def _detect_self_wxid() -> str:
    root = get_wx_file_root()
    if root is not None:
        # .../xwechat_files/<wxid>_<hash>/msg/file
        acct_dir = root.parent.parent.name
        m = re.match(r"^(wxid_[A-Za-z0-9]+)", acct_dir)
        if m:
            return m.group(1)
    return ""


def _load_all_contact_names() -> dict[str, str]:
    cached = cache_get("contacts:all_names:v1", ttl=30.0)
    if cached is not None:
        return cached
    names: dict[str, str] = {
        "filehelper": "文件传输助手",
        "weixin": "微信团队",
        "fmessage": "朋友推荐消息",
    }
    contact_db = wx_cached_db_path("contact/contact.db")
    if contact_db.exists():
        try:
            cc = sqlite3.connect(f"file:{contact_db}?mode=ro", uri=True)
            try:
                for u, remark, nick in cc.execute(
                    "SELECT username, COALESCE(remark,''), COALESCE(nick_name,'') FROM contact"
                ):
                    if u:
                        disp = (remark or nick).strip()
                        if disp:
                            names[u] = disp
            finally:
                cc.close()
        except Exception:
            pass
    cache_set("contacts:all_names:v1", names)
    return names


def _xml_text(el: ET.Element | None, path: str) -> str:
    if el is None:
        return ""
    node = el.find(path)
    if node is None or node.text is None:
        return ""
    return html_lib.unescape(node.text).strip()


def _parse_fav_item(
    local_id: int,
    raw_type: int,
    update_time: int,
    fromusr: str,
    realchatname: str,
    xml_str: str,
    name_map: dict[str, str],
    self_wxid: str,
    local_files_by_name: dict[str, str],
) -> dict[str, Any]:
    type_id, type_label = FAV_TYPE_MAP.get(raw_type, ("other", "其他"))
    title = ""
    desc = ""
    url = ""
    chips: list[str] = []
    file_name = ""
    local_file_rel = ""
    src_from = (fromusr or "").strip()
    src_chat = (realchatname or "").strip()
    src_brand = ""

    root: ET.Element | None = None
    if xml_str and xml_str.lstrip().startswith("<"):
        try:
            root = ET.fromstring(xml_str)
        except Exception:
            root = None

    if root is not None:
        src_el = root.find("source")
        if src_el is not None:
            if not src_from:
                src_from = _xml_text(src_el, "fromusr")
            if not src_chat:
                src_chat = _xml_text(src_el, "realchatname")
            src_brand = _xml_text(src_el, "brandid")
            url = _xml_text(src_el, "link")

        top_title = _xml_text(root, "title")
        top_desc = _xml_text(root, "desc")
        web_el = root.find("weburlitem")
        web_title = _xml_text(web_el, "pagetitle")
        web_desc = _xml_text(web_el, "pagedesc")
        web_link = _xml_text(web_el, "link")
        if not url and web_link:
            url = web_link

        data_items = root.findall("./datalist/dataitem")
        first_di = data_items[0] if data_items else None
        di_title = _xml_text(first_di, "datatitle")
        di_desc = _xml_text(first_di, "datadesc")
        di_fmt = _xml_text(first_di, "datafmt").upper()
        di_url = _xml_text(first_di, "stream_weburl")
        if not url and di_url:
            url = di_url

        def _int_val(el: ET.Element | None, tag: str) -> int:
            raw = _xml_text(el, tag)
            return int(raw) if raw.isdigit() else 0

        if type_id == "text":
            desc = top_desc or top_title or di_desc
        elif type_id == "article":
            title = web_title or di_title or top_title or url or "网页收藏"
            desc = web_desc or di_desc or top_desc
            if desc == title:
                desc = ""
            if url:
                host = urlparse(url).netloc
                if host:
                    chips.append(host)
        elif type_id == "file":
            file_name = di_title or top_title or "未命名文件"
            title = file_name
            size_b = _int_val(first_di, "fullsize")
            if di_fmt:
                chips.append(di_fmt)
            if size_b > 0:
                chips.append(fmt_size(size_b))
            matched_rel = local_files_by_name.get(file_name.lower())
            if matched_rel:
                local_file_rel = matched_rel
        elif type_id == "image":
            title = di_title or top_title or "收藏图片"
            desc = di_desc or top_desc
            size_b = _int_val(first_di, "fullsize")
            if len(data_items) > 1:
                chips.append(f"共 {len(data_items)} 张")
            if di_fmt:
                chips.append(di_fmt)
            if size_b > 0:
                chips.append(fmt_size(size_b))
            if not desc and not chips:
                desc = "图片附件（云端/本地加密收藏）"
        elif type_id == "voice":
            dur_ms = _int_val(first_di, "duration")
            size_b = _int_val(first_di, "fullsize")
            sec_str = f"{dur_ms / 1000:.1f} 秒" if dur_ms >= 100 else (f"{dur_ms} 秒" if dur_ms > 0 else "")
            title = f"语音收藏{f'（{sec_str}）' if sec_str else ''}"
            if di_fmt:
                chips.append(di_fmt)
            if size_b > 0:
                chips.append(fmt_size(size_b))
        elif type_id == "video":
            dur_s = _int_val(first_di, "duration")
            size_b = _int_val(first_di, "fullsize")
            title = di_title or top_title or "收藏视频"
            if dur_s > 0:
                chips.append(f"{dur_s} 秒")
            if di_fmt:
                chips.append(di_fmt)
            if size_b > 0:
                chips.append(fmt_size(size_b))
        elif type_id == "card":
            title = top_title or di_title or "小程序卡片"
            desc = top_desc or di_desc
            if desc == title:
                desc = ""
            chips.append("小程序")
        elif type_id == "location":
            loc_el = root.find("locitem")
            title = _xml_text(loc_el, "poiname") or _xml_text(loc_el, "label") or "收藏位置"
            desc = _xml_text(loc_el, "label")
            if desc == title:
                desc = ""
        elif type_id == "chat_record":
            title = top_title or f"合并聊天记录（共 {len(data_items)} 条）"
            sub_counts: Counter[str] = Counter()
            src_names: list[str] = []
            text_snippets: list[str] = []
            for di in data_items:
                dt = di.attrib.get("datatype", "")
                sub_counts[FAV_DATAITEM_TYPE_LABELS.get(dt, "条目")] += 1
                sn = _xml_text(di, "datasrcname")
                if sn and sn not in src_names:
                    src_names.append(sn)
                dd = _xml_text(di, "datadesc") or _xml_text(di, "datatitle")
                if dd and len(text_snippets) < 3:
                    text_snippets.append(f"{sn + ': ' if sn else ''}{dd[:80]}")
            for k, v in sub_counts.most_common(4):
                chips.append(f"{k} × {v}")
            if text_snippets:
                desc = "\n".join(text_snippets)
            elif src_names:
                desc = f"发言来源：{'、'.join(src_names[:4])}"
        elif type_id == "note":
            title = top_title or "微信笔记"
            desc = top_desc
            sub_counts = Counter()
            total_bytes = 0
            for di in data_items:
                htmlid = di.attrib.get("htmlid", "")
                dt = di.attrib.get("datatype", "")
                if htmlid == "WeNoteHtmlFile":
                    continue
                sub_counts[FAV_DATAITEM_TYPE_LABELS.get(dt, "附件")] += 1
                total_bytes += _int_val(di, "fullsize")
                dd = _xml_text(di, "datadesc") or _xml_text(di, "datatitle")
                if dd and not desc:
                    desc = dd
            for k, v in sub_counts.most_common(4):
                chips.append(f"含 {k} × {v}")
            if total_bytes > 0:
                chips.append(fmt_size(total_bytes))
            if not desc:
                desc = "富文本笔记（含媒体附件）" if sub_counts else "微信笔记条目"
        else:
            title = top_title or di_title or web_title or f"{type_label}收藏"
            desc = top_desc or di_desc or web_desc
    else:
        desc = html_lib.unescape(xml_str or "").strip()

    def _resolve_user(u: str) -> str:
        if not u:
            return ""
        if self_wxid and u == self_wxid:
            return "我自己"
        if u in name_map:
            return name_map[u]
        return u

    from_display = _resolve_user(src_from)
    chat_display = _resolve_user(src_chat) if src_chat and src_chat != src_from else ""
    brand_display = _resolve_user(src_brand) if src_brand else ""

    source_primary = from_display or chat_display or brand_display or "--"
    source_secondary = ""
    if chat_display and chat_display != source_primary:
        source_secondary = f"群聊: {chat_display}" if src_chat.endswith("@chatroom") else chat_display
    elif brand_display and brand_display != source_primary:
        source_secondary = f"公众号: {brand_display}"

    time_str = datetime.fromtimestamp(update_time).strftime("%Y-%m-%d %H:%M") if update_time > 0 else ""

    return {
        "id": local_id,
        "type_id": type_id,
        "type": type_label,
        "title": title,
        "desc": desc,
        "preview": (f"{title} — {desc}" if title and desc else (title or desc or type_label)),
        "url": url,
        "chips": chips,
        "file_name": file_name,
        "local_file_rel": local_file_rel,
        "from": src_from,
        "chat": source_primary,
        "source_secondary": source_secondary,
        "timestamp": update_time,
        "time": time_str,
    }


def list_favorites(ftype: str = "", q: str = "", limit: int = 120) -> dict[str, Any]:
    fav_db = wx_cached_db_path("favorite/favorite.db")
    if not fav_db.exists():
        try:
            run_wx(["favorites", "--json", "-n", "1"], timeout=15.0)
        except Exception:
            pass

    if not fav_db.exists():
        args = ["favorites", "--json", "-n", str(limit)]
        if ftype in {"text", "image", "article", "card", "video"}:
            args.extend(["--type", ftype])
        if q:
            args.extend(["-q", q])
        data = run_wx(args, timeout=20.0)
        items = data if isinstance(data, list) else (data.get("favorites", []) if isinstance(data, dict) else [])
        return {"ok": True, "count": len(items), "total": len(items), "counts": {}, "favorites": items}

    name_map = _load_all_contact_names()
    self_wxid = _detect_self_wxid()

    local_files_by_name: dict[str, str] = {}
    froot = get_wx_file_root()
    if froot is not None:
        try:
            for p, rel, _ in iter_wx_files(froot):
                local_files_by_name.setdefault(p.name.lower(), rel)
        except Exception:
            pass

    conn = sqlite3.connect(f"file:{fav_db}?mode=ro", uri=True)
    try:
        rows = conn.execute(
            """
            SELECT local_id, COALESCE(type, 0), COALESCE(update_time, 0),
                   COALESCE(fromusr, ''), COALESCE(realchatname, ''), COALESCE(content, '')
            FROM fav_db_item
            ORDER BY update_time DESC, local_id DESC
            """
        ).fetchall()
    finally:
        conn.close()

    parsed = [
        _parse_fav_item(lid, tp, ut, fu, rc, content, name_map, self_wxid, local_files_by_name)
        for lid, tp, ut, fu, rc, content in rows
    ]

    counts: dict[str, int] = {"all": len(parsed), "record_note": 0}
    for item in parsed:
        tid = item["type_id"]
        counts[tid] = counts.get(tid, 0) + 1
        if tid in ("chat_record", "note"):
            counts["record_note"] += 1

    kw = q.strip().lower()
    filtered: list[dict[str, Any]] = []
    for item in parsed:
        if ftype:
            if ftype == "record_note":
                if item["type_id"] not in ("chat_record", "note"):
                    continue
            elif item["type_id"] != ftype:
                continue
        if kw:
            hay = " ".join((
                item["title"],
                item["desc"],
                item["chat"],
                item["source_secondary"],
                item["url"],
                item["type"],
                " ".join(item["chips"]),
            )).lower()
            if kw not in hay:
                continue
        filtered.append(item)

    sliced = filtered[:limit]
    return {
        "ok": True,
        "count": len(sliced),
        "total": len(filtered),
        "counts": counts,
        "favorites": sliced,
    }


# ── Local Received Files Indexing & Multi-Format Preview ────────────────────

TEXT_PREVIEW_EXTS = {
    ".txt", ".json", ".yaml", ".yml", ".xml", ".sql", ".py", ".js", ".ts",
    ".tsx", ".jsx", ".vue", ".css", ".html", ".htm", ".sh", ".log", ".ini",
    ".toml", ".conf", ".bat", ".rtf",
}
IMAGE_PREVIEW_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".svg"}
AUDIO_PREVIEW_EXTS = {".mp3", ".m4a", ".wav", ".aac", ".ogg"}
VIDEO_PREVIEW_EXTS = {".mp4", ".mov", ".webm"}
DUP_SUFFIX_RE = re.compile(r"(?:[\s_-]*\(\d+\)|_\d+)$")


def fmt_size(n: int) -> str:
    if n < 1024:
        return f"{n} B"
    if n < 1024 * 1024:
        return f"{n / 1024:.1f} KB"
    if n < 1024 * 1024 * 1024:
        return f"{n / (1024 * 1024):.1f} MB"
    return f"{n / (1024 * 1024 * 1024):.2f} GB"


def file_category(ext: str) -> str:
    e = ext.lower()
    if e in (".xlsx", ".xls", ".xlsm", ".csv", ".tsv"):
        return "sheet"
    if e == ".pdf":
        return "pdf"
    if e in (".docx", ".doc", ".pptx", ".ppt"):
        return "doc"
    if e in (".md", ".markdown") or e in TEXT_PREVIEW_EXTS:
        return "text"
    if e in (".zip", ".rar", ".7z", ".gz", ".tar"):
        return "archive"
    if e in IMAGE_PREVIEW_EXTS:
        return "image"
    return "other"


def get_wx_file_root() -> Path | None:
    cfg_path = WX_CLI_DIR / "config.json"
    if not cfg_path.exists():
        return None
    try:
        db_dir = json.loads(cfg_path.read_text(encoding="utf-8")).get("db_dir")
        if not db_dir:
            return None
        file_root = (Path(db_dir).parent / "msg" / "file").resolve()
        return file_root if file_root.is_dir() else None
    except Exception:
        return None


def iter_wx_files(root: Path, max_depth: int = 2) -> list[tuple[Path, str, os.stat_result]]:
    items: list[tuple[Path, str, os.stat_result]] = []
    root_parts = len(root.parts)
    for cur, dirs, files in os.walk(root):
        cur_p = Path(cur)
        depth = len(cur_p.parts) - root_parts
        dirs[:] = [d for d in dirs if not d.startswith(".") and depth < max_depth]
        for fn in files:
            if fn.startswith("."):
                continue
            fp = cur_p / fn
            try:
                st = fp.stat()
            except OSError:
                continue
            rel = fp.relative_to(root).as_posix()
            items.append((fp, rel, st))
    return items


def list_local_files(q: str = "", cat: str = "", limit: int = 150) -> list[dict[str, Any]]:
    root = get_wx_file_root()
    if not root:
        return []
    q_low = q.strip().lower()
    cat = cat.strip().lower()
    raw = iter_wx_files(root, max_depth=3 if q_low else 2)
    raw.sort(key=lambda x: x[2].st_mtime, reverse=True)

    out: list[dict[str, Any]] = []
    for fp, rel, st in raw:
        ext = fp.suffix.lower()
        c = file_category(ext)
        if cat and cat != "all" and c != cat:
            continue
        if q_low and q_low not in fp.name.lower() and q_low not in rel.lower():
            continue
        month = rel.split("/", 1)[0] if "/" in rel else ""
        out.append({
            "rel": rel,
            "name": fp.name,
            "ext": ext.lstrip("."),
            "category": c,
            "size": st.st_size,
            "size_human": fmt_size(st.st_size),
            "mtime": int(st.st_mtime),
            "month": month,
        })
        if len(out) >= limit:
            break
    return out


def resolve_local_file(rel: str = "", name: str = "") -> tuple[Path, Path]:
    root = get_wx_file_root()
    if not root:
        raise FileNotFoundError("未找到本地微信文件目录 (msg/file)")

    if rel:
        candidate = (root / rel).resolve()
        try:
            candidate.relative_to(root)
        except ValueError as exc:
            raise ValueError("非法文件路径") from exc
        if candidate.is_file():
            return candidate, root
        raise FileNotFoundError(f"本地未找到文件: {rel}")

    target_name = os.path.basename(name.strip())
    if not target_name:
        raise ValueError("缺少文件名参数")

    all_files = iter_wx_files(root, max_depth=3)
    all_files.sort(key=lambda x: x[2].st_mtime, reverse=True)

    # 1) Exact name match
    for fp, _, _ in all_files:
        if fp.name == target_name:
            return fp, root

    # 2) Case-insensitive match
    low = target_name.lower()
    for fp, _, _ in all_files:
        if fp.name.lower() == low:
            return fp, root

    # 3) Stem + ext match ignoring WeChat duplicate suffix like " (1)"
    t_stem, t_ext = os.path.splitext(low)
    t_stem_clean = DUP_SUFFIX_RE.sub("", t_stem).strip()
    for fp, _, _ in all_files:
        f_stem, f_ext = os.path.splitext(fp.name.lower())
        if f_ext == t_ext and DUP_SUFFIX_RE.sub("", f_stem).strip() == t_stem_clean:
            return fp, root

    # 4) Substring match if query has meaningful length
    if len(t_stem_clean) >= 4:
        for fp, _, _ in all_files:
            f_stem, f_ext = os.path.splitext(fp.name.lower())
            if (not t_ext or f_ext == t_ext) and t_stem_clean in f_stem:
                return fp, root

    raise FileNotFoundError(f"本地 msg/file 目录未找到「{target_name}」（可能尚未在微信电脑端点击下载该文件）")


def read_text_smart(path: Path, max_bytes: int = 200_000) -> tuple[str, bool]:
    raw = path.read_bytes()
    truncated = len(raw) > max_bytes
    chunk = raw[:max_bytes]
    for enc in ("utf-8-sig", "utf-8", "gb18030", "utf-16"):
        try:
            return chunk.decode(enc), truncated
        except UnicodeDecodeError:
            continue
    return chunk.decode("utf-8", errors="replace"), truncated


def build_file_preview(path: Path, root: Path) -> dict[str, Any]:
    rel = path.relative_to(root).as_posix()
    st = path.stat()
    ext = path.suffix.lower()
    raw_url = f"/api/file-raw?rel={quote(rel)}"
    download_url = f"/api/file-raw?rel={quote(rel)}&download=1"

    base: dict[str, Any] = {
        "ok": True,
        "rel": rel,
        "name": path.name,
        "ext": ext.lstrip("."),
        "size": st.st_size,
        "size_human": fmt_size(st.st_size),
        "mtime": int(st.st_mtime),
        "raw_url": raw_url,
        "download_url": download_url,
        "kind": "binary",
    }

    if ext in (".xlsx", ".xlsm") and openpyxl is not None:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        sheets = []
        try:
            for sname in wb.sheetnames[:12]:
                ws = wb[sname]
                rows = []
                total_rows = 0
                for idx, row in enumerate(ws.iter_rows(values_only=True)):
                    total_rows = idx + 1
                    if idx < 200:
                        vals = ["" if v is None else str(v) for v in row[:30]]
                        while vals and vals[-1] == "":
                            vals.pop()
                        rows.append(vals)
                max_cols = max((len(r) for r in rows), default=0)
                if max_cols > 0:
                    rows = [r + [""] * (max_cols - len(r)) for r in rows]
                sheets.append({
                    "name": sname,
                    "rows": rows,
                    "cols": max_cols,
                    "total_rows": total_rows,
                    "truncated": total_rows > 200,
                })
        finally:
            wb.close()
        base["kind"] = "spreadsheet"
        base["sheets"] = sheets
        return base

    if ext == ".xls" and xlrd is not None:
        wb = xlrd.open_workbook(str(path))
        sheets = []
        for sname in wb.sheet_names()[:12]:
            ws = wb.sheet_by_name(sname)
            n_rows = min(ws.nrows, 200)
            n_cols = min(ws.ncols, 30)
            rows = []
            for r in range(n_rows):
                rows.append(["" if ws.cell_value(r, c) is None else str(ws.cell_value(r, c)) for c in range(n_cols)])
            sheets.append({
                "name": sname,
                "rows": rows,
                "cols": n_cols,
                "total_rows": ws.nrows,
                "truncated": ws.nrows > 200,
            })
        base["kind"] = "spreadsheet"
        base["sheets"] = sheets
        return base

    if ext in (".csv", ".tsv"):
        text, truncated = read_text_smart(path, max_bytes=300_000)
        delim = "\t" if ext == ".tsv" else ","
        reader = csv.reader(io.StringIO(text), delimiter=delim)
        rows = []
        total_rows = 0
        for idx, row in enumerate(reader):
            total_rows = idx + 1
            if idx < 250:
                rows.append(row[:30])
        max_cols = max((len(r) for r in rows), default=0)
        if max_cols > 0:
            rows = [r + [""] * (max_cols - len(r)) for r in rows]
        base["kind"] = "spreadsheet"
        base["sheets"] = [{
            "name": path.name,
            "rows": rows,
            "cols": max_cols,
            "total_rows": total_rows,
            "truncated": truncated or total_rows > 250,
        }]
        return base

    if ext == ".pdf":
        page_count = None
        if fitz is not None:
            try:
                doc = fitz.open(str(path))
                page_count = doc.page_count
                doc.close()
            except Exception:
                pass
        base["kind"] = "pdf"
        base["pdf_url"] = raw_url
        base["page_count"] = page_count
        return base

    if ext == ".docx" and docx is not None:
        d = docx.Document(str(path))
        paragraphs = [p.text.strip() for p in d.paragraphs if p.text and p.text.strip()][:400]
        tables = []
        for tb in d.tables[:15]:
            t_rows = []
            for row in tb.rows[:100]:
                t_rows.append([cell.text.strip() for cell in row.cells[:20]])
            if t_rows:
                tables.append(t_rows)
        base["kind"] = "docx"
        base["paragraphs"] = paragraphs
        base["tables"] = tables
        return base

    if ext in (".md", ".markdown"):
        text, truncated = read_text_smart(path)
        base["kind"] = "markdown"
        base["text"] = text
        base["truncated"] = truncated
        return base

    if ext in TEXT_PREVIEW_EXTS:
        text, truncated = read_text_smart(path)
        base["kind"] = "text"
        base["text"] = text
        base["truncated"] = truncated
        return base

    if ext in IMAGE_PREVIEW_EXTS:
        base["kind"] = "image"
        base["image_url"] = raw_url
        return base

    if ext in AUDIO_PREVIEW_EXTS:
        base["kind"] = "audio"
        base["audio_url"] = raw_url
        return base

    if ext in VIDEO_PREVIEW_EXTS:
        base["kind"] = "video"
        base["video_url"] = raw_url
        return base

    if ext == ".zip":
        entries = []
        with zipfile.ZipFile(path, "r") as zf:
            for info in zf.infolist()[:150]:
                entries.append({
                    "name": info.filename,
                    "size": info.file_size,
                    "size_human": fmt_size(info.file_size),
                    "is_dir": info.is_dir(),
                })
        base["kind"] = "archive"
        base["entries"] = entries
        return base

    return base


# ── AI Context Gathering ────────────────────────────────────────────────────

XML_IMG_RE = re.compile(r"<msg>\s*<img\b[^\n]*|<img\b[^>]*>?", re.I)
FILE_MSG_RE = re.compile(r"^\[文件\]\s*(.+?)(?:\s*\(([^()]+)\))?$")
RAW_URL_RE = re.compile(r"https?://[^\s<>\"'`，。；！？、）】》\]]+", re.I)


def _detect_self_display_name() -> str:
    self_wxid = _detect_self_wxid()
    if not self_wxid:
        return ""
    return _load_all_contact_names().get(self_wxid, "")


def _is_system_msg(m: dict[str, Any]) -> bool:
    return (
        m.get("type_id") in ("system", "revoke")
        or m.get("type") in ("系统", "撤回")
        or m.get("type_code") == 10000
    )


def fill_private_senders(
    messages: list[dict[str, Any]],
    chat_name: str = "",
    chat_username: str = "",
    is_group: bool | None = None,
) -> None:
    """Fill missing `sender` for incoming private-chat messages.

    wx-cli's `sender_label` leaves `sender == ""` whenever `sender_uname == chat_username`
    in a 1:1 private chat (i.e. every message sent by the chat partner).
    """
    for m in messages:
        if not isinstance(m, dict):
            continue
        cur = str(m.get("sender") or "").strip()
        if cur:
            continue
        if _is_system_msg(m):
            m["sender"] = "系统"
            continue
        uname = str(m.get("username") or chat_username or "").strip()
        if "is_group" in m:
            row_is_group = bool(m.get("is_group"))
        elif is_group is not None:
            row_is_group = is_group
        else:
            row_is_group = (m.get("chat_type") == "group") or uname.endswith("@chatroom")
        if row_is_group:
            continue
        partner = str(m.get("chat") or chat_name or "").strip()
        if not partner and uname:
            partner = resolve_contact_display(uname)
        if partner:
            m["sender"] = partner


def _fmt_ai_msg_line(
    m: dict[str, Any],
    cap: int = 450,
    partner_name: str = "",
    self_name: str = "",
) -> str:
    sender = str(m.get("sender") or "").strip()
    if not sender:
        if _is_system_msg(m):
            sender = "系统"
        elif partner_name:
            sender = partner_name
        else:
            sender = "系统"
    if self_name and sender == self_name:
        sender = f"{self_name}（我）"
    if is_voice_msg(m) and m.get("transcript"):
        content = f"[语音转写] {m['transcript']}"[:cap]
    else:
        content = str(m.get("content") or "")
        content = XML_IMG_RE.sub("[图片]", content)
        content = content.replace("\n", " / ")[:cap]
    url = str(m.get("url") or "").strip()
    if url and url not in content:
        content = f"{content} ({url})"
    return f"[{m.get('time', '')}] {sender}: {content}"


def _extract_assets_from_messages(
    chat_batches: list[tuple[str, str, list[dict[str, Any]]]],
    since: str | None,
    until: str | None,
) -> dict[str, Any]:
    images: list[dict[str, Any]] = []
    files: list[dict[str, Any]] = []
    voices: list[dict[str, Any]] = []
    links: list[dict[str, Any]] = []
    seen_img: set[str] = set()
    seen_file: set[str] = set()
    seen_voice: set[str] = set()
    seen_url: set[str] = set()

    for uname, cname, msgs in chat_batches:
        if uname and any(is_image_msg(m) for m in msgs):
            enrich_history_images(uname, msgs, since, until)

        for m in msgs:
            sender = m.get("sender") or ""
            t_str = m.get("time") or ""
            ts = m.get("timestamp")
            raw = str(m.get("content") or "").strip()

            if is_image_msg(m) and m.get("attachment_id"):
                aid = str(m["attachment_id"])
                if aid not in seen_img and len(images) < 36:
                    seen_img.add(aid)
                    images.append({
                        "local_id": m.get("local_id"),
                        "attachment_id": aid,
                        "chat": cname,
                        "sender": sender,
                        "time": t_str,
                        "timestamp": ts,
                    })

            fm = FILE_MSG_RE.match(raw)
            if fm:
                fname = fm.group(1).strip()
                if fname and fname not in seen_file and len(files) < 30:
                    seen_file.add(fname)
                    files.append({
                        "name": fname,
                        "meta": (fm.group(2) or "").strip(),
                        "chat": cname,
                        "sender": sender,
                        "time": t_str,
                    })

            if is_voice_msg(m) and m.get("svr_id"):
                sid = str(m["svr_id"])
                if sid not in seen_voice and len(voices) < 30:
                    seen_voice.add(sid)
                    voices.append({
                        "svr_id": sid,
                        "username": uname,
                        "chat": cname,
                        "sender": sender,
                        "time": t_str,
                        "duration": raw.replace("[语音]", "").strip(),
                    })

            msg_url = str(m.get("url") or "").strip()
            candidate_urls: list[tuple[str, str]] = []
            if msg_url.startswith(("http://", "https://")):
                candidate_urls.append((msg_url, raw.replace("[链接]", "").strip()[:120]))
            for u in RAW_URL_RE.findall(raw):
                u_clean = u.rstrip(".,;:!?)}\\]")
                if u_clean.startswith(("http://", "https://")):
                    candidate_urls.append((u_clean, ""))
            for u, title in candidate_urls:
                if u not in seen_url and len(links) < 30:
                    seen_url.add(u)
                    links.append({
                        "url": u,
                        "title": title,
                        "chat": cname,
                        "sender": sender,
                        "time": t_str,
                    })

    return {"images": images, "files": files, "voices": voices, "links": links}


def collect_messages_for_ai(body: dict[str, Any]) -> tuple[str, dict[str, Any]]:
    mode = str(body.get("mode") or "chat").strip()
    since = clean_date(body.get("since"))
    until = clean_date(body.get("until"))
    limit = clamp_int(str(body.get("limit") or "200"), 200, 10, 800)
    want_stt = body.get("transcribe_voices", True) is not False

    self_name = _detect_self_display_name()
    chats_covered: set[str] = set()
    # (uname, cname, is_group, header_line, msgs, line_cap)
    chat_sections: list[tuple[str, str, bool, str, list[dict[str, Any]], int]] = []
    title = ""

    if mode == "unread_human":
        unread = run_wx(["unread", "--json", "--filter", "private,group", "-n", "30"], timeout=20.0) or {}
        sessions = unread.get("sessions", [])
        if not sessions:
            raise ValueError("当前没有未读真人消息可供总结")
        title = f"未读真人会话汇总（{len(sessions)} 个会话）"
        per_chat = max(15, min(60, limit // max(1, len(sessions))))
        for s in sessions[:15]:
            uname = s.get("username", "")
            cname = s.get("chat") or resolve_contact_display(uname) or uname
            is_grp = bool(s.get("is_group") or s.get("chat_type") == "group" or uname.endswith("@chatroom"))
            chats_covered.add(cname)
            n_fetch = max(per_chat, min(80, int(s.get("unread") or 0) + 10))
            h = run_wx(["history", "--json", "-n", str(n_fetch), "--", uname], timeout=20.0) or {}
            msgs = h.get("messages", [])
            fill_private_senders(msgs, chat_name=cname, chat_username=uname, is_group=is_grp)
            role_note = f"；对方：{cname}{f'，我方：{self_name}' if self_name else ''}" if not is_grp else ""
            header = f"\n### {'群聊' if is_grp else '私聊'}会话：{cname}（未读 {s.get('unread', 0)} 条{role_note}）"
            chat_sections.append((uname, cname, is_grp, header, msgs, 400))

    elif mode == "global_today":
        today_str = datetime.now().strftime("%Y-%m-%d")
        use_since = since or today_str
        args = ["timeline", "--json", "-n", str(limit), "--since", use_since]
        if until:
            args.extend(["--until", until])
        tl = run_wx(args, timeout=25.0) or {}
        msgs = tl.get("messages", [])
        if not msgs:
            raise ValueError(f"{use_since} 以来暂无跨会话消息记录")
        fill_private_senders(msgs)
        title = f"跨会话消息日报（{use_since}{f' ~ {until}' if until else ''}）"
        by_chat: dict[tuple[str, str, bool], list[dict[str, Any]]] = {}
        for m in msgs:
            uname = m.get("username") or ""
            cname = m.get("chat") or resolve_contact_display(uname) or uname or "未知会话"
            is_grp = bool(m.get("is_group") or m.get("chat_type") == "group" or uname.endswith("@chatroom"))
            chats_covered.add(cname)
            by_chat.setdefault((uname, cname, is_grp), []).append(m)
        for (uname, cname, is_grp), cmsgs in by_chat.items():
            role_note = f"；对方：{cname}{f'，我方：{self_name}' if self_name else ''}" if not is_grp else ""
            header = f"\n### {'群聊' if is_grp else '私聊'}会话：{cname}（{len(cmsgs)} 条{role_note}）"
            chat_sections.append((uname, cname, is_grp, header, cmsgs, 400))

    else:
        chat = str(body.get("chat") or "").strip()
        if not chat:
            raise ValueError("请先选择或输入要总结的会话")
        args = ["history", "--json", "-n", str(limit)]
        if since:
            args.extend(["--since", since])
        if until:
            args.extend(["--until", until])
        args.extend(["--", chat])
        h = run_wx(args, timeout=30.0) or {}
        msgs = h.get("messages", [])
        if not msgs:
            raise ValueError("当前筛选条件下该会话没有聊天记录")
        uname = str(h.get("username") or chat)
        cname = str(body.get("chat_name") or h.get("chat") or resolve_contact_display(uname) or chat)
        is_grp = bool(h.get("is_group") or h.get("chat_type") == "group" or uname.endswith("@chatroom"))
        fill_private_senders(msgs, chat_name=cname, chat_username=uname, is_group=is_grp)
        chats_covered.add(cname)
        title = f"{cname} 聊天总结"
        role_note = f"；对方：{cname}{f'，我方：{self_name}' if self_name else ''}" if not is_grp else ""
        header = f"### {'群聊' if is_grp else '私聊'}会话：{cname}（共 {len(msgs)} 条消息{role_note}）"
        chat_sections.append((uname, cname, is_grp, header, msgs, 500))

    # Optional on-device macOS SpeechAnalyzer transcription of voice messages
    voices_transcribed = 0
    if want_stt and WX_SPEECH_BIN.exists():
        voice_pairs: list[tuple[str, str]] = []
        for uname, _, _, _, msgs, _ in chat_sections:
            for m in reversed(msgs):
                if is_voice_msg(m) and m.get("svr_id"):
                    voice_pairs.append((str(m["svr_id"]), uname))
        if voice_pairs:
            stt_map = transcribe_voices_batch(voice_pairs, max_count=25)
            for _, _, _, _, msgs, _ in chat_sections:
                for m in msgs:
                    sid = str(m.get("svr_id") or "")
                    if sid and sid in stt_map and stt_map[sid]:
                        m["transcript"] = stt_map[sid]
                        voices_transcribed += 1

    lines: list[str] = []
    chat_batches: list[tuple[str, str, list[dict[str, Any]]]] = []
    for uname, cname, is_grp, header, msgs, cap in chat_sections:
        chat_batches.append((uname, cname, msgs))
        lines.append(header)
        partner = "" if is_grp else cname
        for m in msgs:
            lines.append(_fmt_ai_msg_line(m, cap, partner_name=partner, self_name=self_name))

    assets = _extract_assets_from_messages(chat_batches, since, until)

    full_text = "\n".join(lines).strip()
    max_chars = 56000
    truncated = False
    if len(full_text) > max_chars:
        full_text = "...（较早内容已截断，保留最近记录）...\n" + full_text[-max_chars:]
        truncated = True

    msg_count = sum(1 for l in lines if l.startswith("["))
    meta = {
        "title": title,
        "mode": mode,
        "messages_used": msg_count,
        "chats_covered": len(chats_covered),
        "voices_transcribed": voices_transcribed,
        "chars_used": len(full_text),
        "truncated": truncated,
        "since": since or "",
        "until": until or "",
        "assets": assets,
    }
    return full_text, meta


# ── HTTP Handler ────────────────────────────────────────────────────────────

class DashboardHandler(BaseHTTPRequestHandler):
    server_version = "wx-dashboard/2.0"

    def log_message(self, format: str, *args: Any) -> None:
        path_only = urlparse(self.path).path
        code = args[1] if len(args) > 1 else ""
        print(f"[{datetime.now().strftime('%H:%M:%S')}] {self.command} {path_only} {code}", flush=True)

    def _send_security_headers(self) -> None:
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "SAMEORIGIN")
        self.send_header("Referrer-Policy", "no-referrer")

    def _read_json_body(self) -> dict[str, Any]:
        length = int(self.headers.get("Content-Length") or "0")
        if length <= 0 or length > 2 * 1024 * 1024:
            return {}
        raw = self.rfile.read(length)
        return json.loads(raw.decode("utf-8"))

    def _send_json(self, payload: Any, status: int = 200) -> None:
        body = json.dumps(payload, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self._send_security_headers()
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def _send_bytes(
        self,
        data: bytes,
        content_type: str,
        status: int = 200,
        cache_control: str = "no-store",
        extra_headers: dict[str, str] | None = None,
        support_range: bool = False,
    ) -> None:
        total = len(data)
        range_hdr = self.headers.get("Range") if support_range else None
        if range_hdr and range_hdr.startswith("bytes="):
            spec = range_hdr[6:].split(",")[0].strip()
            parts = spec.split("-", 1)
            try:
                start = int(parts[0]) if parts[0] else 0
                end = int(parts[1]) if len(parts) > 1 and parts[1] else total - 1
            except ValueError:
                start, end = 0, total - 1
            start = max(0, min(start, total - 1))
            end = max(start, min(end, total - 1))
            chunk = data[start : end + 1]
            self.send_response(206)
            self._send_security_headers()
            self.send_header("Content-Type", content_type)
            self.send_header("Accept-Ranges", "bytes")
            self.send_header("Content-Range", f"bytes {start}-{end}/{total}")
            self.send_header("Cache-Control", cache_control)
            self.send_header("Content-Length", str(len(chunk)))
            self.end_headers()
            self.wfile.write(chunk)
            return

        self.send_response(status)
        self._send_security_headers()
        self.send_header("Content-Type", content_type)
        if support_range:
            self.send_header("Accept-Ranges", "bytes")
        self.send_header("Cache-Control", cache_control)
        if extra_headers:
            for k, v in extra_headers.items():
                self.send_header(k, v)
        self.send_header("Content-Length", str(total))
        self.end_headers()
        self.wfile.write(data)

    def _sse_write(self, event: str, data: Any) -> None:
        payload = f"event: {event}\ndata: {json.dumps(data, ensure_ascii=False)}\n\n".encode("utf-8")
        self.wfile.write(payload)
        self.wfile.flush()

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path
        qs = parse_qs(parsed.query)

        def q1(name: str, default: str = "") -> str:
            vals = qs.get(name)
            return vals[0] if vals else default

        try:
            if path in ("/", "/index.html"):
                self._send_bytes(INDEX_HTML.read_bytes(), "text/html; charset=utf-8")
                return

            if path == "/api/overview":
                limit = clamp_int(q1("limit"), 80, 10, 300)
                force = q1("refresh") == "1"
                self._send_json(build_overview(limit, force_refresh=force))
                return

            if path == "/api/sessions":
                limit = clamp_int(q1("limit"), 100, 10, 500)
                unread_only = q1("unread_only") == "1"
                chat_type = q1("type", "all").strip()
                if unread_only:
                    args = ["unread", "--json", "-n", str(limit)]
                    filter_map = {
                        "private": "private",
                        "group": "group",
                        "official_account": "official",
                        "official": "official",
                        "folded": "folded",
                        "human": "private,group",
                    }
                    if chat_type in filter_map:
                        args.extend(["--filter", filter_map[chat_type]])
                    data = run_wx(args)
                else:
                    data = run_wx(["sessions", "--json", "-n", str(limit)])
                    if chat_type and chat_type != "all" and isinstance(data, dict):
                        items = data.get("sessions", [])
                        if chat_type == "human":
                            items = [s for s in items if s.get("chat_type") in ("private", "group")]
                        else:
                            items = [s for s in items if s.get("chat_type") == chat_type]
                        data["sessions"] = items
                self._send_json({"ok": True, **(data if isinstance(data, dict) else {"sessions": data})})
                return

            if path == "/api/timeline":
                limit = clamp_int(q1("limit"), 100, 10, 500)
                args = ["timeline", "--json", "-n", str(limit)]
                msg_type = q1("type").strip()
                if msg_type in ALLOWED_MSG_TYPES:
                    args.extend(["--type", msg_type])
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                after = q1("after").strip()
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                if after and after.isdigit():
                    args.extend(["--after", after])
                data = run_wx(args)
                if isinstance(data, dict) and isinstance(data.get("messages"), list):
                    data["messages"] = list(reversed(data["messages"]))
                    fill_private_senders(data["messages"])
                    attach_cached_transcripts(data["messages"])
                self._send_json({"ok": True, **(data if isinstance(data, dict) else {"messages": data})})
                return

            if path == "/api/history":
                chat = q1("chat").strip()
                if not chat:
                    self._send_json({"ok": False, "error": "Missing chat parameter"}, 400)
                    return
                limit = clamp_int(q1("limit"), 80, 10, 500)
                args = ["history", "--json", "-n", str(limit)]
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                after = q1("after").strip()
                msg_type = q1("type").strip()
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                if after and after.isdigit():
                    args.extend(["--after", after])
                if msg_type in ALLOWED_MSG_TYPES:
                    args.extend(["--type", msg_type])
                args.extend(["--", chat])
                try:
                    data = run_wx(args, timeout=30.0)
                except RuntimeError as exc:
                    if is_no_history_error(exc):
                        self._send_json({
                            "ok": True,
                            "username": chat,
                            "chat": resolve_contact_display(chat),
                            "messages": [],
                            "no_history": True,
                            "notice": "该联系人在本机暂无聊天记录（可能未在电脑端同步或从未私聊）",
                        })
                        return
                    raise
                if isinstance(data, dict) and isinstance(data.get("messages"), list):
                    uname = data.get("username") or chat
                    cname = data.get("chat") or resolve_contact_display(uname)
                    fill_private_senders(
                        data["messages"],
                        chat_name=cname,
                        chat_username=uname,
                        is_group=data.get("is_group"),
                    )
                    enrich_history_images(uname, data["messages"], since, until)
                    attach_cached_transcripts(data["messages"])
                self._send_json({"ok": True, **(data if isinstance(data, dict) else {"messages": data})})
                return

            if path == "/api/stats":
                chat = q1("chat").strip()
                if not chat:
                    self._send_json({"ok": False, "error": "Missing chat parameter"}, 400)
                    return
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                cache_key = f"stats:{chat}:{since}:{until}"
                cached = cache_get(cache_key, ttl=20.0)
                if cached is not None and q1("refresh") != "1":
                    self._send_json(cached)
                    return
                args = ["stats", "--json"]
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                args.extend(["--", chat])
                try:
                    data = run_wx(args, timeout=45.0)
                except RuntimeError as exc:
                    if is_no_history_error(exc):
                        out = {
                            "ok": True,
                            "username": chat,
                            "chat": resolve_contact_display(chat),
                            "is_group": chat.endswith("@chatroom"),
                            "total": 0,
                            "by_hour": [],
                            "by_type": [],
                            "top_senders": [],
                            "no_history": True,
                            "notice": "该联系人在本机暂无聊天记录（可能未在电脑端同步或从未私聊）",
                        }
                        cache_set(cache_key, out)
                        self._send_json(out)
                        return
                    raise
                out = {"ok": True, **(data if isinstance(data, dict) else {})}
                cache_set(cache_key, out)
                self._send_json(out)
                return

            if path == "/api/members":
                chat = q1("chat").strip()
                if not chat:
                    self._send_json({"ok": False, "error": "Missing chat parameter"}, 400)
                    return
                data = run_wx(["members", "--json", "--", chat], timeout=20.0)
                members = data if isinstance(data, list) else data.get("members", [])
                self._send_json({"ok": True, "count": len(members), "members": members})
                return

            if path == "/api/attachments":
                chat = q1("chat").strip()
                if not chat:
                    self._send_json({"ok": False, "error": "Missing chat parameter"}, 400)
                    return
                limit = clamp_int(q1("limit"), 48, 6, 200)
                args = ["attachments", "--json", "--kind", "image", "-n", str(limit)]
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                args.extend(["--", chat])
                try:
                    data = run_wx(args, timeout=30.0)
                except RuntimeError as exc:
                    if is_no_history_error(exc):
                        self._send_json({
                            "ok": True,
                            "username": chat,
                            "chat": resolve_contact_display(chat),
                            "attachments": [],
                            "no_history": True,
                        })
                        return
                    raise
                self._send_json({"ok": True, **(data if isinstance(data, dict) else {"attachments": data})})
                return

            if path == "/api/images":
                chat = q1("chat").strip()
                limit = clamp_int(q1("limit"), 48, 6, 160)
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if chat:
                    args = ["attachments", "--json", "--kind", "image", "-n", str(limit)]
                    if since:
                        args.extend(["--since", since])
                    if until:
                        args.extend(["--until", until])
                    args.extend(["--", chat])
                    data = run_wx(args, timeout=25.0) or {}
                    uname = data.get("username") or chat
                    cname = data.get("chat") or chat
                    items = [
                        {**a, "chat": cname, "username": uname}
                        for a in data.get("attachments", [])
                    ]
                    self._send_json({"ok": True, "count": len(items), "images": items})
                else:
                    items = fetch_global_images(limit, since, until)
                    self._send_json({"ok": True, "count": len(items), "images": items})
                return

            if path == "/api/voices":
                chat = q1("chat").strip()
                limit = clamp_int(q1("limit"), 60, 6, 200)
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if chat:
                    args = ["history", "--json", "--type", "voice", "-n", str(limit)]
                    if since:
                        args.extend(["--since", since])
                    if until:
                        args.extend(["--until", until])
                    args.extend(["--", chat])
                    data = run_wx(args, timeout=25.0) or {}
                    uname = data.get("username") or chat
                    cname = data.get("chat") or chat
                    msgs = [
                        {**m, "chat": cname, "username": uname}
                        for m in reversed(data.get("messages", []))
                    ]
                    fill_private_senders(msgs, chat_name=cname, chat_username=uname, is_group=data.get("is_group"))
                else:
                    args = ["timeline", "--json", "--type", "voice", "-n", str(limit)]
                    if since:
                        args.extend(["--since", since])
                    if until:
                        args.extend(["--until", until])
                    data = run_wx(args, timeout=25.0) or {}
                    msgs = list(reversed(data.get("messages", [])))
                    fill_private_senders(msgs)
                attach_cached_transcripts(msgs)
                self._send_json({"ok": True, "count": len(msgs), "voices": msgs})
                return

            if path == "/api/attachment-file":
                att_id = q1("id").strip()
                if not att_id:
                    self._send_json({"ok": False, "error": "Missing id"}, 400)
                    return
                raw, mime = extract_attachment(att_id)
                self._send_bytes(raw, mime, cache_control="private, max-age=3600")
                return

            if path == "/api/voice-file":
                svr_id = q1("svr_id").strip()
                chat = q1("chat").strip()
                if not svr_id:
                    self._send_json({"ok": False, "error": "Missing svr_id"}, 400)
                    return
                raw, mime = extract_voice_wav(svr_id, chat)
                self._send_bytes(raw, mime, cache_control="private, max-age=3600", support_range=True)
                return

            if path == "/api/voice-transcribe":
                svr_id = q1("svr_id").strip()
                chat = q1("chat").strip()
                if not svr_id:
                    self._send_json({"ok": False, "error": "Missing svr_id"}, 400)
                    return
                self._send_json(transcribe_voice(svr_id, chat))
                return

            if path == "/api/files":
                limit = clamp_int(q1("limit"), 150, 10, 500)
                q = q1("q").strip()
                cat = q1("cat").strip()
                items = list_local_files(q=q, cat=cat, limit=limit)
                self._send_json({"ok": True, "count": len(items), "files": items})
                return

            if path == "/api/file-preview":
                rel = q1("rel").strip()
                name = q1("name").strip()
                fp, root = resolve_local_file(rel=rel, name=name)
                self._send_json(build_file_preview(fp, root))
                return

            if path == "/api/file-raw":
                rel = q1("rel").strip()
                name = q1("name").strip()
                download = q1("download") == "1"
                fp, _ = resolve_local_file(rel=rel, name=name)
                mime, _ = mimetypes.guess_type(fp.name)
                mime = mime or "application/octet-stream"
                if mime.startswith("text/") and "charset=" not in mime:
                    mime = f"{mime}; charset=utf-8"
                extra = (
                    {"Content-Disposition": f"attachment; filename*=UTF-8''{quote(fp.name)}"}
                    if download
                    else {"Content-Disposition": f"inline; filename*=UTF-8''{quote(fp.name)}"}
                )
                self._send_bytes(
                    fp.read_bytes(),
                    mime,
                    cache_control="private, max-age=600",
                    extra_headers=extra,
                    support_range=True,
                )
                return

            if path == "/api/search":
                kw = q1("q").strip()
                if not kw:
                    self._send_json({"ok": False, "error": "请输入搜索关键词"}, 400)
                    return
                limit = clamp_int(q1("limit"), 100, 10, 500)
                args = ["search", "--json", "-n", str(limit)]
                in_chat = q1("in").strip()
                msg_type = q1("type").strip()
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if in_chat:
                    args.extend(["--in", in_chat])
                if msg_type in ALLOWED_MSG_TYPES:
                    args.extend(["--type", msg_type])
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                args.extend(["--", kw])
                t0 = time.monotonic()
                data = run_wx(args, timeout=45.0)
                elapsed_ms = int((time.monotonic() - t0) * 1000)
                out = {"ok": True, "elapsed_ms": elapsed_ms}
                if isinstance(data, dict):
                    out.update(data)
                else:
                    out["results"] = data or []
                if isinstance(out.get("results"), list):
                    fill_private_senders(out["results"])
                self._send_json(out)
                return

            if path == "/api/biz-articles":
                limit = clamp_int(q1("limit"), 80, 10, 300)
                args = ["biz-articles", "--json", "-n", str(limit)]
                if q1("unread") == "1":
                    args.append("--unread")
                account = q1("account").strip()
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if account:
                    args.extend(["--account", account])
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                data = run_wx(args, timeout=30.0)
                items = data if isinstance(data, list) else (data.get("articles", []) if isinstance(data, dict) else [])
                self._send_json({"ok": True, "count": len(items), "articles": items})
                return

            if path == "/api/sns-feed":
                limit = clamp_int(q1("limit"), 40, 10, 200)
                kw = q1("q").strip()
                user = q1("user").strip()
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if kw:
                    args = ["sns-search", "--json", "-n", str(limit)]
                    if user:
                        args.extend(["--user", user])
                    if since:
                        args.extend(["--since", since])
                    if until:
                        args.extend(["--until", until])
                    args.extend(["--", kw])
                else:
                    args = ["sns-feed", "--json", "-n", str(limit)]
                    if user:
                        args.extend(["--user", user])
                    if since:
                        args.extend(["--since", since])
                    if until:
                        args.extend(["--until", until])
                data = run_wx(args, timeout=30.0)
                items = data if isinstance(data, list) else (data.get("posts", []) if isinstance(data, dict) else [])
                self._send_json({"ok": True, "count": len(items), "posts": items})
                return

            if path == "/api/sns-notifications":
                limit = clamp_int(q1("limit"), 60, 10, 200)
                args = ["sns-notifications", "--json", "-n", str(limit)]
                if q1("include_read", "1") == "1":
                    args.append("--include-read")
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                data = run_wx(args, timeout=20.0)
                items = data if isinstance(data, list) else (data.get("notifications", []) if isinstance(data, dict) else [])
                self._send_json({"ok": True, "count": len(items), "notifications": items})
                return

            if path == "/api/favorites":
                limit = clamp_int(q1("limit"), 120, 10, 500)
                ftype = q1("type").strip()
                kw = q1("q").strip()
                if ftype and ftype not in ALLOWED_FAV_TYPES:
                    ftype = ""
                self._send_json(list_favorites(ftype=ftype, q=kw, limit=limit))
                return

            if path == "/api/contacts":
                limit = clamp_int(q1("limit"), 200, 20, 2000)
                kw = q1("q").strip()
                ctype = q1("type", "all").strip()
                only_history = q1("only_history") == "1"
                self._send_json(list_contacts(q=kw, ctype=ctype, only_history=only_history, limit=limit))
                return

            if path == "/api/doctor":
                with ThreadPoolExecutor(max_workers=3) as pool:
                    f_doc = pool.submit(run_wx, ["doctor", "--json"])
                    f_keys = pool.submit(run_wx, ["key", "list", "--json"])
                    f_dmn = pool.submit(run_wx, ["daemon", "status"], 10.0, False)
                    doc = f_doc.result() or {}
                    keys = f_keys.result() or {}
                    try:
                        dmn = f_dmn.result()["text"].strip()
                    except Exception as exc:
                        dmn = str(exc)
                self._send_json({"ok": True, "doctor": doc, "keys": keys, "daemon": dmn})
                return

            if path == "/api/ai/config":
                self._send_json({"ok": True, "config": public_ai_config(load_ai_config())})
                return

            if path == "/api/ai/history":
                self._send_json({"ok": True, "items": load_ai_history()})
                return

            if path == "/api/export":
                chat = q1("chat").strip()
                if not chat:
                    self._send_json({"ok": False, "error": "Missing chat parameter"}, 400)
                    return
                fmt = q1("format", "markdown").strip()
                if fmt not in ALLOWED_EXPORT_FORMATS:
                    fmt = "markdown"
                limit = clamp_int(q1("limit"), 1000, 10, 5000)
                args = ["export", "-f", fmt, "-n", str(limit)]
                since = clean_date(q1("since"))
                until = clean_date(q1("until"))
                if since:
                    args.extend(["--since", since])
                if until:
                    args.extend(["--until", until])
                args.extend(["--", chat])
                res = run_wx(args, timeout=60.0, parse_json=False)
                ext = {"markdown": "md", "json": "json", "txt": "txt", "yaml": "yaml"}[fmt]
                mime = {
                    "markdown": "text/markdown; charset=utf-8",
                    "json": "application/json; charset=utf-8",
                    "txt": "text/plain; charset=utf-8",
                    "yaml": "text/yaml; charset=utf-8",
                }[fmt]
                safe_name = re.sub(r"[^\w\u4e00-\u9fff.-]+", "_", q1("name") or chat)[:48]
                fname = f"wx_{safe_name}_{datetime.now().strftime('%Y%m%d')}.{ext}"
                self._send_bytes(
                    res["text"].encode("utf-8"),
                    mime,
                    extra_headers={
                        "Content-Disposition": f"attachment; filename*=UTF-8''{quote(fname)}"
                    },
                )
                return

            self._send_json({"ok": False, "error": f"Not found: {path}"}, 404)
        except subprocess.TimeoutExpired:
            self._send_json({"ok": False, "error": "wx 查询超时，请缩小条数或时间范围后重试"}, 504)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except ValueError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 400)
        except Exception as exc:
            self._send_json({"ok": False, "error": str(exc)}, 500)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path

        try:
            if path == "/api/daemon/restart":
                subprocess.run([WX_BIN, "daemon", "stop"], capture_output=True, text=True, timeout=10)
                cache_clear()
                run_wx(["sessions", "--json", "-n", "1"], timeout=15)
                status = run_wx(["daemon", "status"], timeout=10, parse_json=False)["text"].strip()
                self._send_json({"ok": True, "daemon": status})
                return

            if path == "/api/ai/config":
                body = self._read_json_body()
                saved = save_ai_config(body)
                self._send_json({"ok": True, "config": saved})
                return

            if path == "/api/ai/test":
                if httpx is None:
                    self._send_json({"ok": False, "error": "缺少 httpx 依赖，无法调用外部 API"}, 500)
                    return
                body = self._read_json_body()
                cfg = load_ai_config()
                base_url = (body.get("base_url") or cfg.get("base_url") or "").strip()
                api_key = (body.get("api_key") or cfg.get("api_key") or "").strip()
                model = (body.get("model") or cfg.get("model") or "deepseek-chat").strip()
                if not base_url:
                    self._send_json({"ok": False, "error": "请填写 API Base URL"}, 400)
                    return
                if not api_key and "localhost" not in base_url and "127.0.0.1" not in base_url:
                    self._send_json({"ok": False, "error": "请先填写 API Key"}, 400)
                    return

                url = chat_completions_url(base_url)
                headers = {"Content-Type": "application/json"}
                if api_key:
                    headers["Authorization"] = f"Bearer {api_key}"
                req_body: dict[str, Any] = {
                    "model": model,
                    "messages": [{"role": "user", "content": "请仅回复两个字：连接成功"}],
                    "max_tokens": 32,
                }
                if "reasoner" not in model.lower():
                    req_body["temperature"] = 0

                t0 = time.monotonic()
                with httpx.Client(timeout=25.0) as client:
                    resp = client.post(url, headers=headers, json=req_body)
                elapsed_ms = int((time.monotonic() - t0) * 1000)
                if resp.status_code >= 400:
                    detail = resp.text[:300]
                    try:
                        j = resp.json()
                        detail = (j.get("error") or {}).get("message") or detail
                    except Exception:
                        pass
                    self._send_json({"ok": False, "error": f"HTTP {resp.status_code}: {detail}"}, 400)
                    return
                data = resp.json()
                msg = ((data.get("choices") or [{}])[0].get("message") or {})
                reply = (msg.get("content") or msg.get("reasoning_content") or "").strip()
                self._send_json({
                    "ok": True,
                    "model": data.get("model") or model,
                    "reply": reply or "OK",
                    "elapsed_ms": elapsed_ms,
                })
                return

            if path == "/api/ai/summarize":
                self._handle_ai_summarize()
                return

            if path == "/api/file-action":
                body = self._read_json_body()
                action = str(body.get("action") or "reveal").strip()
                fp, _ = resolve_local_file(
                    rel=str(body.get("rel") or "").strip(),
                    name=str(body.get("name") or "").strip(),
                )
                if action == "open":
                    subprocess.Popen(["open", str(fp)])
                elif action == "reveal":
                    subprocess.Popen(["open", "-R", str(fp)])
                else:
                    raise ValueError("Unsupported file action")
                self._send_json({"ok": True, "path": str(fp), "action": action})
                return

            self._send_json({"ok": False, "error": f"Not found: {path}"}, 404)
        except FileNotFoundError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 404)
        except ValueError as exc:
            self._send_json({"ok": False, "error": str(exc)}, 400)
        except Exception as exc:
            self._send_json({"ok": False, "error": str(exc)}, 500)

    def do_DELETE(self) -> None:
        parsed = urlparse(self.path)
        if parsed.path.startswith("/api/ai/history/"):
            item_id = parsed.path.rsplit("/", 1)[-1]
            ok = delete_ai_history(item_id)
            self._send_json({"ok": ok}, 200 if ok else 404)
            return
        self._send_json({"ok": False, "error": "Not found"}, 404)

    def _handle_ai_summarize(self) -> None:
        if httpx is None:
            self._send_json({"ok": False, "error": "缺少 httpx 库"}, 500)
            return

        body = self._read_json_body()
        cfg = load_ai_config()
        base_url = str(cfg.get("base_url") or "").strip()
        api_key = str(cfg.get("api_key") or "").strip()
        model = str(body.get("model") or cfg.get("model") or "deepseek-chat").strip()

        if not base_url:
            self._send_json({"ok": False, "error": "尚未配置 AI API Base URL，请先在「API 配置」中填写"}, 400)
            return
        if not api_key and "localhost" not in base_url and "127.0.0.1" not in base_url:
            self._send_json({"ok": False, "error": "尚未配置 API Key，请点击左下角或顶部「API 配置」填入 DeepSeek API Key"}, 400)
            return

        context_text, meta = collect_messages_for_ai(body)

        template_key = str(body.get("template") or "digest").strip()
        custom_prompt = str(body.get("custom_prompt") or "").strip()
        template_inst = SUMMARY_TEMPLATES.get(template_key, SUMMARY_TEMPLATES["digest"])

        if template_key == "qa":
            if not custom_prompt:
                raise ValueError("自定义提问模式下请输入你的问题")
            user_prompt = f"{template_inst}\n\n用户问题：{custom_prompt}\n\n--- 微信聊天记录 ---\n{context_text}"
        else:
            extra = f"\n\n补充要求：{custom_prompt}" if custom_prompt else ""
            user_prompt = f"{template_inst}{extra}\n\n--- 微信聊天记录 ---\n{context_text}"

        system_prompt = str(cfg.get("system_prompt") or DEFAULT_SYSTEM_PROMPT).strip()
        url = chat_completions_url(base_url)
        headers = {"Content-Type": "application/json"}
        if api_key:
            headers["Authorization"] = f"Bearer {api_key}"

        req_payload: dict[str, Any] = {
            "model": model,
            "stream": True,
            "messages": [
                {"role": "system", "content": system_prompt},
                {"role": "user", "content": user_prompt},
            ],
            "max_tokens": int(cfg.get("max_tokens", 2048)),
        }
        if "reasoner" not in model.lower():
            req_payload["temperature"] = float(cfg.get("temperature", 0.3))

        # Begin SSE Stream
        self.send_response(200)
        self._send_security_headers()
        self.send_header("Content-Type", "text/event-stream; charset=utf-8")
        self.send_header("Cache-Control", "no-store")
        self.send_header("Connection", "close")
        self.end_headers()

        meta["model"] = model
        meta["template"] = template_key
        self._sse_write("meta", meta)

        t0 = time.monotonic()
        content_chunks: list[str] = []
        reasoning_chunks: list[str] = []
        usage_info: dict[str, Any] = {}
        finish_reason = ""

        try:
            with httpx.Client(timeout=httpx.Timeout(180.0, connect=20.0)) as client:
                with client.stream("POST", url, headers=headers, json=req_payload) as resp:
                    if resp.status_code >= 400:
                        err_body = resp.read().decode("utf-8", errors="replace")[:400]
                        try:
                            err_json = json.loads(err_body)
                            err_body = (err_json.get("error") or {}).get("message") or err_body
                        except Exception:
                            pass
                        self._sse_write("error", {"error": f"模型 API 返回 HTTP {resp.status_code}: {err_body}"})
                        return

                    for raw_line in resp.iter_lines():
                        if not raw_line:
                            continue
                        line = raw_line.strip()
                        if not line.startswith("data:"):
                            continue
                        data_str = line[5:].strip()
                        if data_str == "[DONE]":
                            break
                        try:
                            chunk = json.loads(data_str)
                        except json.JSONDecodeError:
                            continue
                        if isinstance(chunk.get("usage"), dict):
                            usage_info = chunk["usage"]
                        choices = chunk.get("choices") or []
                        if not choices:
                            continue
                        fr = choices[0].get("finish_reason")
                        if fr:
                            finish_reason = str(fr)
                        delta = choices[0].get("delta") or {}
                        r_delta = delta.get("reasoning_content")
                        c_delta = delta.get("content")
                        if r_delta:
                            reasoning_chunks.append(r_delta)
                            self._sse_write("reasoning", {"delta": r_delta})
                        if c_delta:
                            content_chunks.append(c_delta)
                            self._sse_write("content", {"delta": c_delta})

            elapsed_ms = int((time.monotonic() - t0) * 1000)
            full_content = "".join(content_chunks).strip()
            full_reasoning = "".join(reasoning_chunks).strip()
            rec_id = uuid.uuid4().hex[:12]
            if full_content:
                append_ai_history({
                    "id": rec_id,
                    "created_at": int(time.time()),
                    "title": meta["title"],
                    "mode": meta["mode"],
                    "chat": str(body.get("chat") or ""),
                    "template": template_key,
                    "custom_prompt": custom_prompt,
                    "model": model,
                    "messages_used": meta["messages_used"],
                    "chats_covered": meta["chats_covered"],
                    "elapsed_ms": elapsed_ms,
                    "usage": usage_info,
                    "finish_reason": finish_reason,
                    "assets": meta.get("assets") or {},
                    "reasoning": full_reasoning[:8000],
                    "content": full_content,
                })
            self._sse_write("done", {
                "id": rec_id,
                "elapsed_ms": elapsed_ms,
                "usage": usage_info,
                "finish_reason": finish_reason,
            })
        except Exception as exc:
            try:
                self._sse_write("error", {"error": str(exc)})
            except Exception:
                pass


def main() -> None:
    parser = argparse.ArgumentParser(description="Local WeChat Archive Dashboard server")
    parser.add_argument("--host", default="127.0.0.1", help="Bind address (default: 127.0.0.1)")
    parser.add_argument("--port", type=int, default=int(os.environ.get("WX_DASHBOARD_PORT", "8787")))
    args = parser.parse_args()

    if args.host not in ("127.0.0.1", "localhost", "::1"):
        raise SystemExit("Refusing to bind non-loopback address for private local WeChat data.")

    server = ThreadingHTTPServer((args.host, args.port), DashboardHandler)
    print(f"wx-dashboard v2 listening on http://{args.host}:{args.port} (wx={WX_BIN}, pilk={'ok' if pilk else 'no'})", flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nShutting down wx-dashboard...", flush=True)
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
