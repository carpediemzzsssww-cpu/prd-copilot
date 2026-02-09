import re
import time
from datetime import datetime
from io import BytesIO
from typing import List, Optional, Dict, Any, Tuple

import requests
import streamlit as st

# --- Optional vector search deps (for RAG) ---
try:
    import numpy as np
except ImportError:
    np = None

try:
    import faiss
except ImportError:
    faiss = None

# === Added for SQLite persistence ===
import os
import json
import sqlite3
import hashlib
from pathlib import Path

try:
    import PyPDF2
except ImportError:
    PyPDF2 = None

# Fallback: pypdf (newer name) exposes a similar PdfReader API
if PyPDF2 is None:
    try:
        import pypdf as PyPDF2  # type: ignore
    except ImportError:
        PyPDF2 = None
try:
    from docx import Document
except ImportError:
    Document = None
try:
    import openpyxl
except ImportError:
    openpyxl = None
try:
    from pptx import Presentation
except ImportError:
    Presentation = None

# =========================
# Config
# =========================
OLLAMA_CHAT_URL = "http://localhost:11434/api/chat"
DEFAULT_LOCAL_MODEL = "qwen2.5:7b"
DEFAULT_CLOUD_MODEL = "gpt-4o-mini"
DEFAULT_CLOUD_API_BASE = "https://api.openai.com/v1"


# --- SQLite persistence config ---
DATA_DIR = Path(os.getenv("PRDGEN_DATA_DIR", "./data"))
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / "prdgen.sqlite3"

# --- Local vector index config (RAG) ---
VEC_DIR = DATA_DIR / "vector"
FAISS_INDEX_PATH = VEC_DIR / "prd_corpus.faiss"
FAISS_IDMAP_PATH = VEC_DIR / "id_map.json"
OLLAMA_EMBED_URL = "http://localhost:11434/api/embeddings"


st.set_page_config(page_title="AI PRD Generator", page_icon="🧩", layout="wide")

def _safe_secret_get(key: str, default: str = "") -> str:
    try:
        val = st.secrets.get(key, default)
    except Exception:
        val = default
    return str(val or default)

def get_runtime_mode() -> str:
    raw = (os.getenv("PRDGEN_MODE") or _safe_secret_get("MODE", "local")).strip().lower()
    return "cloud" if raw in {"cloud", "api", "online"} else "local"

def get_cloud_api_base() -> str:
    base = (os.getenv("PRDGEN_CLOUD_API_BASE") or _safe_secret_get("CLOUD_API_BASE", DEFAULT_CLOUD_API_BASE)).strip()
    return base.rstrip("/") or DEFAULT_CLOUD_API_BASE

def get_default_cloud_model() -> str:
    model = (os.getenv("PRDGEN_CLOUD_MODEL") or _safe_secret_get("CLOUD_MODEL", DEFAULT_CLOUD_MODEL)).strip()
    return model or DEFAULT_CLOUD_MODEL

def get_effective_api_key() -> str:
    user_key = (st.session_state.get("user_api_key") or "").strip()
    if user_key:
        return user_key
    if get_runtime_mode() == "cloud":
        return ""
    return (os.getenv("OPENAI_API_KEY") or _safe_secret_get("OPENAI_API_KEY", "")).strip()

def get_active_model() -> str:
    if get_runtime_mode() == "cloud":
        return (st.session_state.get("cloud_model") or get_default_cloud_model()).strip() or get_default_cloud_model()
    return (st.session_state.get("local_model") or DEFAULT_LOCAL_MODEL).strip() or DEFAULT_LOCAL_MODEL

# =========================
# Copy (centralized UI text)
# =========================
COPY = {
    "zh": {
        "app_title": "AI PRD Copilot",
        "app_subtitle": "",

        "settings_title": "设置",
        "mode_label": "运行模式",
        "mode_local": "本地模式（Ollama）",
        "mode_cloud": "云端模式（API）",
        "lang_label": "输出语言",
        "model_label": "本地模型",
        "cloud_model_label": "云端模型",
        "api_key_label": "API Key",
        "api_key_placeholder": "输入你自己的 API Key（仅当前会话）",
        "api_key_missing": "请先输入 API Key（仅保存在当前会话，不会写入数据库）。",
        "api_key_in_use": "当前优先使用你输入的 API Key。",
        "btn_clear_key": "清除 Key",
        "kb_cloud_hint": "云端模式下暂不支持本地向量入库（请在本地模式使用知识库入库）。",
        "rag_cloud_hint": "云端模式下默认关闭本地 RAG 检索。",
        "ref_digest_fallback": "已上传参考，但暂时无法生成摘要（请检查 API Key 或网络）。",

        "landing_q": "你想做什么产品或功能？",
        "landing_sub": "信息越完整，生成质量越高。如果信息不足，AI会先问你几个问题。",
        "req_placeholder": "例如：做一个面向大学生的学习计划助手，把目标拆成每周计划，并提醒执行。",

        "upload_label": "📎",
        "upload_help": "",
        "digest_expander": "参考摘要",

        "btn_generate": "生成 PRD",
        "btn_send": "发送",
        "btn_stop": "停止",
        "btn_settings": "设置",

        "chat_title": "",
        "chat_placeholder": "补充信息 / 回答问题（Enter 换行）",
        "upload_inline": "上传参考（可选）",
        "upload_toggle": "上传参考",
        "more_actions": "更多操作",
        "history_panel": "历史记录",
        "history_sessions_tab": "本地会话",
        "history_versions_tab": "PRD 版本",
        "history_load_session": "加载会话",
        "history_load_version": "加载版本",
        "history_new": "新建会话",
        "history_delete": "删除所选",
        "history_delete_all": "清空全部",

        "toast_empty": "请先输入需求描述。",
        "status_generating": "生成中…",
        "status_stopping": "正在停止…",
        "status_stopped": "已停止",
        "status_done": "完成",
        "status_error": "错误",

        "assistant_init": "",
        "assistant_stopped": "已停止。",
        "kb_title": "知识库（RAG）",
        "kb_source": "来源标识",
        "kb_tags": "标签（逗号分隔）",
        "kb_upload": "上传到知识库",
        "kb_building": "正在构建索引…",
        "kb_success": "入库完成",
        "kb_fail": "入库失败",
        "kb_hint": "支持 txt/md/pdf/docx/pptx/xlsx/csv/json，自动切块并写入向量索引。",
        "rag_toggle": "启用 RAG",
        "rag_toggle_help": "开启后，生成 PRD 时会检索知识库中的相关内容作为参考。",
    },
    "en": {
        "app_title": "AI PRD Copilot",
        "app_subtitle": "",

        "settings_title": "Settings",
        "mode_label": "Run mode",
        "mode_local": "Local mode (Ollama)",
        "mode_cloud": "Cloud mode (API)",
        "lang_label": "Language",
        "model_label": "Local model",
        "cloud_model_label": "Cloud model",
        "api_key_label": "API Key",
        "api_key_placeholder": "Enter your own API key (session only)",
        "api_key_missing": "Please enter an API key first (stored in session only, never in DB).",
        "api_key_in_use": "Using your provided API key for this session.",
        "btn_clear_key": "Clear key",
        "kb_cloud_hint": "Local vector indexing is unavailable in cloud mode (use local mode for KB ingest).",
        "rag_cloud_hint": "Local RAG retrieval is disabled in cloud mode.",
        "ref_digest_fallback": "References uploaded, but digest generation is unavailable (check API key/network).",

        "landing_q": "What product or feature do you want to build?",
        "landing_sub": "One-line requirement",
        "req_placeholder": "e.g., A student study-planning assistant that turns goals into weekly plans and reminders.",

        "upload_label": "📎",
        "upload_help": "",
        "digest_expander": "Reference digest",

        "btn_generate": "Generate PRD",
        "btn_send": "Send",
        "btn_stop": "Stop",
        "btn_settings": "Settings",

        "chat_title": "",
        "chat_placeholder": "Add details / answer questions (Enter for newline)",
        "upload_inline": "Attach references (optional)",
        "upload_toggle": "Attach",
        "more_actions": "More actions",
        "history_panel": "History",
        "history_sessions_tab": "Sessions",
        "history_versions_tab": "PRD Versions",
        "history_load_session": "Load Session",
        "history_load_version": "Load Version",
        "history_new": "New Session",
        "history_delete": "Delete Selected",
        "history_delete_all": "Clear All",

        "toast_empty": "Please enter your requirement first.",
        "status_generating": "Generating…",
        "status_stopping": "Stopping…",
        "status_stopped": "Stopped",
        "status_done": "Done",
        "status_error": "Error",

        "assistant_init": "",
        "assistant_stopped": "Stopped.",
        "kb_title": "Knowledge Base (RAG)",
        "kb_source": "Source",
        "kb_tags": "Tags (comma-separated)",
        "kb_upload": "Upload to KB",
        "kb_building": "Building index...",
        "kb_success": "Indexed successfully",
        "kb_fail": "Indexing failed",
        "kb_hint": "Supports txt/md/pdf/docx/pptx/xlsx/csv/json. Auto-chunks and writes vectors.",
        "rag_toggle": "Enable RAG",
        "rag_toggle_help": "When enabled, relevant knowledge base content is retrieved as context for PRD generation.",
    },
}

def T(key: str) -> str:
    """Get UI text in the current language. Defaults to Chinese."""
    lang = "zh" if st.session_state.get("lang", "中文") == "中文" else "en"
    return COPY.get(lang, COPY["zh"]).get(key, key)

def normalize_md(text: str) -> str:
    """Clean up markdown text for proper Streamlit rendering.

    Removes unnecessary fenced code blocks that prevent markdown rendering.
    """
    t = (text or "").strip()
    if not t:
        return ""

    # Remove outer fenced code block if present
    fence_match = re.fullmatch(r"```(?:[a-zA-Z0-9_-]+)?\n([\s\S]*?)\n```", t)
    if fence_match:
        t = (fence_match.group(1) or "").strip()

    # Remove stray fence lines
    lines = t.splitlines()
    if lines and lines[0].strip().startswith("```"):
        lines = lines[1:]
    if lines and lines[-1].strip() == "```":
        lines = lines[:-1]
    t = "\n".join(lines).strip()

    # Remove accidental language identifier prefix
    if t.lower().startswith("markdown\n"):
        t = t[len("markdown\n"):].strip()

    return t


# =========================
# Markdown Export Helpers
# =========================
def make_markdown_filename() -> str:
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    return f"prd_{ts}.md"


def markdown_to_docx_bytes(md_text: str) -> Optional[bytes]:
    """Convert markdown-ish PRD text into a basic .docx file.

    Supports headings (#, ##, ###), bullet lists (-/*), and normal paragraphs.
    Returns None if python-docx is unavailable.
    """
    if Document is None:
        return None

    text = normalize_md(md_text or "")
    doc = Document()

    if not text.strip():
        doc.add_paragraph("(empty)")
    else:
        for raw_line in text.splitlines():
            line = raw_line.rstrip()
            if not line.strip():
                doc.add_paragraph("")
                continue

            stripped = line.lstrip()
            if stripped.startswith("### "):
                doc.add_heading(stripped[4:].strip(), level=3)
            elif stripped.startswith("## "):
                doc.add_heading(stripped[3:].strip(), level=2)
            elif stripped.startswith("# "):
                doc.add_heading(stripped[2:].strip(), level=1)
            elif stripped.startswith("- ") or stripped.startswith("* "):
                doc.add_paragraph(stripped[2:].strip(), style="List Bullet")
            else:
                doc.add_paragraph(line)

    buf = BytesIO()
    doc.save(buf)
    buf.seek(0)
    return buf.getvalue()


# =========================
# Output Sanitization
# =========================

# Regex to strip RAG artifacts that the model may echo back
_RAG_TAG_RE = re.compile(r"</?reference_only>")
_RAG_BLOCK_RE = re.compile(
    r"<reference_only>[\s\S]*?</reference_only>",
)
_RAG_HEADING_RE = re.compile(
    r"^#{1,3}\s*RAG\s*(CONTEXT|参考|上下文).*$",
    re.MULTILINE | re.IGNORECASE,
)
_RAG_SECTION_META_RE = re.compile(
    r"\[section=\S+\s+score=[\d.]+\]",
)


def strip_rag_artifacts(text: str) -> str:
    """Remove any RAG wrapper tags, headings, or metadata that leaked into model output."""
    t = text or ""
    # Remove entire <reference_only>...</reference_only> blocks (model echoed the whole thing)
    t = _RAG_BLOCK_RE.sub("", t)
    # Remove stray opening / closing tags
    t = _RAG_TAG_RE.sub("", t)
    # Remove RAG section headings
    t = _RAG_HEADING_RE.sub("", t)
    # Remove [section=xxx score=0.1234] metadata lines
    t = _RAG_SECTION_META_RE.sub("", t)
    return t


def sanitize_model_output(text: str) -> str:
    """Remove prompt-leak / internal-rule text that the model may accidentally echo.

    We try to keep only the user-facing portion (e.g., clarifying questions or PRD body).
    """
    t = (text or "").strip()
    if not t:
        return ""

    # --- Strip RAG artifacts first ---
    t = strip_rag_artifacts(t).strip()

    # Common prompt-leak markers (EN + ZH) – aligned with current prompt templates
    leak_markers = [
        # ZH template fragments
        "你是一名资深产品经理助手", "你是一名产品经理助手",
        "请严格按照如下9个部分", "负责帮助用户完善产品需求",
        "负责根据用户输入生成完整PRD", "负责根据用户要求对现有PRD草稿进行局部修改",
        "负责将所有修改合并到完整PRD", "负责就用户输入进行简要分析或解答",
        "当前PRD草稿：", "会话历史：", "用户输入：",
        # EN template fragments
        "You are a senior product manager assistant",
        "You are a product manager assistant",
        "Current PRD draft:", "History:", "User input:",
        "Generate a full PRD with 9 sections",
        "Output only the modified or new content",
        "Output the full PRD with all changes merged",
        # Intent classifier
        "Classify the user's intent as one of the following",
        "You are an intent classifier",
        # RAG anti-echo instruction fragments (in case model echoes the rule itself)
        "<reference_only>", "</reference_only>",
        "仅供你理解背景，严禁在输出中引用",
        "仅供理解背景，严禁引用或复述",
        "NEVER quote, paraphrase, or mention it in your output",
        "NEVER quote or echo it",
    ]

    # If the model echoed our instruction header, cut to the most likely user-facing section.
    if any(m in t for m in leak_markers):
        # Prefer keeping clarifying questions section if present.
        keep_from_markers = [
            "需要澄清的问题包括", "需要澄清的问题", "请回答这些问题",  # zh
            "CLARIFYING QUESTIONS", "Clarifying questions",          # en
            "# PRD",                                                 # generated PRD
        ]
        lines = t.splitlines()
        start_idx = None
        for i, line in enumerate(lines):
            if any(k in line for k in keep_from_markers):
                start_idx = i
                break

        if start_idx is not None:
            t = "\n".join(lines[start_idx:]).strip()
        else:
            # Fallback: drop any lines that look like rule headers.
            filtered = []
            for line in lines:
                if any(m in line for m in leak_markers):
                    continue
                filtered.append(line)
            t = "\n".join(filtered).strip()

    # Extra cleanup: remove any standalone leaked headings if they still exist.
    for m in leak_markers:
        t = t.replace(m, "")

    return t.strip()

# =========================
# CSS Styles
# =========================
CSS = """
<style>
:root {
  --bg-base: #f5f2ed;
  --bg-layer: #efebe4;
  --bg-card: #f7f4ef;
  --line-soft: #d7d0c6;
  --text-primary: #2d2a27;
  --text-secondary: #6e675f;
  --accent-muted: #5e6a5f;
  --accent-ink: #f6f3ee;
  --focus-ring: rgba(94, 106, 95, 0.24);
  --radius-md: 12px;
  --radius-lg: 16px;
}

html, body, .stApp, [data-testid="stAppViewContainer"] {
  background: var(--bg-base) !important;
  color: var(--text-primary) !important;
  font-family: "Avenir Next", "Sora", "Manrope", "Helvetica Neue", "Segoe UI", sans-serif !important;
  text-rendering: geometricPrecision;
}

/* Butterfly x Emergence: restrained, barely-there ambient layers */
.stApp {
  position: relative;
}

.stApp::before {
  content: "";
  position: fixed;
  inset: 0;
  pointer-events: none;
  z-index: 0;
  background:
    radial-gradient(46% 30% at 22% 8%, rgba(208, 198, 182, 0.14) 0%, rgba(208, 198, 182, 0) 72%),
    radial-gradient(46% 30% at 78% 8%, rgba(208, 198, 182, 0.14) 0%, rgba(208, 198, 182, 0) 72%),
    linear-gradient(180deg, rgba(255, 255, 255, 0.20) 0%, rgba(255, 255, 255, 0) 34%);
}

.stApp > * {
  position: relative;
  z-index: 1;
}

/* Layout */
.block-container {
  padding-top: 1.25rem;
  padding-bottom: 0.75rem;
  max-width: 980px;
}

hr {
  margin: 0.8rem 0;
  border: none;
  border-top: 1px solid var(--line-soft);
}

/* 强力隐藏所有空白框 - 全局规则 */
div:empty:not(.stMarkdown):not([data-testid="stChatMessage"]),
div[data-testid="stVerticalBlock"]:empty,
div[data-testid="stHorizontalBlock"]:empty,
div[data-testid="column"]:empty,
div[class*="element-container"]:empty,
div[class*="block-container"] > div:empty,
[data-baseweb="block"]:empty,
div[style*="display: flex"]:empty {
  display: none !important;
  height: 0 !important;
  min-height: 0 !important;
  max-height: 0 !important;
  margin: 0 !important;
  padding: 0 !important;
  border: none !important;
  opacity: 0 !important;
  visibility: hidden !important;
}

/* 特别针对会显示白色背景的空元素 */
div[style*="background"]:empty,
div[style*="border"]:empty {
  display: none !important;
}

/* 移除任何可能的空白列 */
div[data-testid="column"] > div:empty,
div[data-testid="column"] > div[data-testid="stVerticalBlock"]:empty {
  display: none !important;
}

/* 清除顶部可能的空白 */
.block-container > div:first-child:empty,
.main > div:first-child:empty,
.stApp > div:first-child:empty {
  display: none !important;
}

/* Top bar */
.topbar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
}

.brand {
  font-size: 20px;
  font-weight: 700;
  letter-spacing: -0.02em;
}

.sub {
  font-size: 13px;
  color: var(--text-secondary);
}

/* Cards */
.card {
  border: 1px solid var(--line-soft);
  border-radius: var(--radius-lg);
  padding: 16px;
  background: var(--bg-card);
  box-shadow: 0 1px 1px rgba(45, 42, 39, 0.03);
  transition: border-color 160ms ease, background-color 160ms ease;
}

.card:hover {
  border-color: #cfc7bc;
}

/* Landing page */
.landing-wrap {
  display: flex;
  align-items: flex-start;
  justify-content: center;
  padding-top: 0;
  margin-top: 0;
}

.landing-card {
  width: min(780px, 100%);
}

.landing-q {
  font-size: 30px;
  font-weight: 700;
  margin: 0 0 10px 0;
  letter-spacing: -0.02em;
  color: var(--text-primary);
}

.landing-sub {
  margin: 0 0 12px 0;
  font-size: 14px;
  color: var(--text-secondary);
}

/* Chat */
.chat-shell {
  width: 100%;
}

.chat-history {
  border: 1px solid var(--line-soft);
  border-radius: var(--radius-lg);
  padding: 10px 12px;
  background: var(--bg-card);
  margin-bottom: 16px;
  box-shadow: 0 1px 1px rgba(45, 42, 39, 0.03);
  min-height: 100%;
}

.stChatMessageAvatar {
  display: none !important;
}

div[data-testid="stChatMessage"] {
  padding: 0.28rem 0;
}

div[data-testid="stChatMessage"] > div {
  border: 1px solid transparent;
  border-radius: 10px;
  transition: background-color 140ms ease, border-color 140ms ease;
}

div[data-testid="stChatMessage"]:hover > div {
  background: rgba(239, 235, 228, 0.45);
  border-color: rgba(215, 208, 198, 0.55);
}

/* Column alignment */
div[data-testid="column"] {
  display: flex;
  flex-direction: column;
  justify-content: flex-start;
  align-items: stretch;
}

/* Inputs */
textarea {
  font-size: 15px !important;
  line-height: 1.5 !important;
  border-radius: var(--radius-md) !important;
  color: var(--text-primary) !important;
  background: #f9f6f1 !important;
  border: 1px solid var(--line-soft) !important;
  transition: border-color 140ms ease, box-shadow 140ms ease, background-color 140ms ease;
}

textarea:hover {
  border-color: #cfc7bc !important;
}

textarea:focus {
  border-color: #b8b0a5 !important;
  box-shadow: 0 0 0 3px var(--focus-ring) !important;
}

.stTextArea textarea::placeholder {
  color: #9a9389 !important;
}

/* Unified button styling */
.stButton > button,
.stFormSubmitButton > button {
  font-size: 14px;
  font-weight: 600;
  padding: 0.6rem 1rem;
  border-radius: var(--radius-md);
  background: var(--bg-layer) !important;
  color: var(--text-primary) !important;
  border: 1px solid var(--line-soft) !important;
  line-height: 1.2;
  min-height: 44px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  transition: background-color 140ms ease, border-color 140ms ease, transform 140ms ease, box-shadow 140ms ease;
}

.stButton > button:hover,
.stFormSubmitButton > button:hover {
  border-color: #c7beb2 !important;
  background: #ebe6df !important;
  box-shadow: 0 1px 3px rgba(45, 42, 39, 0.06);
  transform: translateY(-1px);
}

.stFormSubmitButton > button {
  background: var(--accent-muted) !important;
  border-color: rgba(94, 106, 95, 0.55) !important;
  color: var(--accent-ink) !important;
}

.stFormSubmitButton > button:hover {
  background: #566154 !important;
  border-color: rgba(86, 97, 84, 0.8) !important;
}

/* Popover button (📎) styling */
.stPopover > button {
  font-size: 13px;
  font-weight: 560;
  padding: 0.6rem 0.7rem;
  border-radius: var(--radius-md);
  background: rgba(247, 244, 239, 0.58) !important;
  color: var(--text-secondary) !important;
  border: 1px solid rgba(215, 208, 198, 0.75) !important;
  min-width: 72px;
  min-height: 44px;
  line-height: 1.2;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  transition: background-color 140ms ease, border-color 140ms ease, color 140ms ease;
}

.stPopover > button:hover {
  border-color: #cbc3b7 !important;
  background: rgba(242, 237, 229, 0.88) !important;
  color: var(--text-primary) !important;
}

[data-testid="stChatInput"] textarea {
  border-radius: var(--radius-md) !important;
}

/* Hide unwanted elements */
a.anchor-link {
  display: none !important;
}

/* Remove Streamlit's occasional empty input bar / header widgets */
div[data-testid="stChatInput"] {
  display: none !important;
  height: 0 !important;
  margin: 0 !important;
  padding: 0 !important;
}

/* Tighten spacing for better alignment */
div[data-testid="stVerticalBlock"] > div[style*="gap"] {
  gap: 0.5rem !important;
}

/* Form spacing */
form {
  margin-top: 8px;
}

/* Expander styling */
.streamlit-expanderHeader {
  font-size: 14px;
  font-weight: 600;
  color: var(--text-primary);
}

details {
  margin-top: 16px;
  border: 1px solid var(--line-soft);
  border-radius: var(--radius-md);
  background: rgba(247, 244, 239, 0.72);
}

/* Custom title */
.brand-h1 {
  font-family: "Avenir Next", "SF Pro Display", "Manrope", "Helvetica Neue", sans-serif;
  font-size: clamp(36px, 5vw, 50px);
  font-weight: 700;
  letter-spacing: -0.018em;
  line-height: 1.07;
  margin: 28px 0 12px 0;
  padding-left: 3px;
  color: var(--text-primary);
  text-wrap: balance;
}

.settings-wrap {
  display: flex;
  justify-content: flex-end;
  align-items: flex-start;
  padding-top: 28px;
}

/* Status line */
.statusline {
  font-size: 13px;
  color: var(--text-secondary);
  margin-top: 6px;
}

/* Inputs / select / slider surface unification */
div[data-baseweb="select"] > div,
div[data-baseweb="input"] > div {
  background: #f9f6f1 !important;
  border-color: var(--line-soft) !important;
}

div[data-baseweb="select"] > div:hover,
div[data-baseweb="input"] > div:hover {
  border-color: #cfc7bc !important;
}

/* Keep spacing compact and content-first on mobile */
@media (max-width: 900px) {
  .block-container {
    max-width: 100%;
    padding-top: 1rem;
    padding-bottom: 0.55rem;
  }
  .landing-q {
    font-size: 26px;
  }
  .settings-wrap {
    padding-top: 16px;
  }
}
</style>
"""
st.markdown(CSS, unsafe_allow_html=True)

# =========================
# Session State Initialization
# =========================
def init_session_state() -> None:
    """Initialize all required session state variables."""
    defaults = {
        "running": False,
        "status_msg": "",
        "cancel": False,
        "result_md": "",
        "result_raw": "",
        "current_prd": "",
        "local_model": DEFAULT_LOCAL_MODEL,
        "cloud_model": get_default_cloud_model(),
        "user_api_key": "",
        "messages": [],
        "ref_digest": "",
        "awaiting_clarification": False,
        "stage": "landing",
        "lang": "中文",
        "ref_sig": "",
        "prd_history": [],
        "landing_files": None,
        "chat_files": None,
        "session_id": "",
        "temperature": 0.3,
        "rag_enabled": True,
        "last_rag_context": "",
    }

    for key, default_value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = default_value

init_session_state()

# =========================
# Local Storage (SQLite)
# =========================
def _stable_json(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, sort_keys=True)

def _hash_text(text: str) -> str:
    return hashlib.sha256((text or "").encode("utf-8", errors="ignore")).hexdigest()

def db_connect() -> sqlite3.Connection:
    conn = sqlite3.connect(str(DB_PATH))
    conn.row_factory = sqlite3.Row
    return conn

def db_init() -> None:
    conn = db_connect()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS sessions (
                session_id TEXT PRIMARY KEY,
                created_at TEXT NOT NULL,
                updated_at TEXT NOT NULL,
                lang TEXT,
                local_model TEXT,
                session_title TEXT
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS messages (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id TEXT NOT NULL,
                role TEXT NOT NULL,
                content TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY(session_id) REFERENCES sessions(session_id)
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS prd_versions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id TEXT NOT NULL,
                ts TEXT NOT NULL,
                title TEXT NOT NULL,
                prd TEXT NOT NULL,
                prd_hash TEXT NOT NULL,
                FOREIGN KEY(session_id) REFERENCES sessions(session_id)
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS reference_digests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                session_id TEXT NOT NULL,
                ref_sig TEXT NOT NULL,
                digest TEXT NOT NULL,
                created_at TEXT NOT NULL,
                FOREIGN KEY(session_id) REFERENCES sessions(session_id)
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS prd_documents (
                doc_id INTEGER PRIMARY KEY AUTOINCREMENT,
                source TEXT NOT NULL,
                title TEXT NOT NULL,
                doc_date TEXT,
                lang TEXT,
                tags_json TEXT,
                raw_text TEXT,
                created_at TEXT NOT NULL
            )
            """
        )
        cur.execute(
            """
            CREATE TABLE IF NOT EXISTS prd_corpus (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                doc_id INTEGER NOT NULL,
                section TEXT NOT NULL,
                content TEXT NOT NULL,
                content_hash TEXT NOT NULL,
                tokens_est INTEGER,
                meta_json TEXT,
                created_at TEXT NOT NULL,
                FOREIGN KEY(doc_id) REFERENCES prd_documents(doc_id)
            )
            """
        )
        cur.execute("CREATE INDEX IF NOT EXISTS idx_messages_session ON messages(session_id)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_prd_session ON prd_versions(session_id)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_ref_session_sig ON reference_digests(session_id, ref_sig)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_prd_documents_source ON prd_documents(source)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_prd_documents_title ON prd_documents(title)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_prd_corpus_doc_section ON prd_corpus(doc_id, section)")
        cur.execute("CREATE INDEX IF NOT EXISTS idx_prd_corpus_hash ON prd_corpus(content_hash)")
        # migration: add session_title if old DB schema doesn't have it
        try:
            cur.execute("ALTER TABLE sessions ADD COLUMN session_title TEXT")
        except sqlite3.OperationalError:
            pass
        conn.commit()
    finally:
        conn.close()

def ensure_session_id() -> str:
    if "session_id" not in st.session_state or not st.session_state.session_id:
        st.session_state.session_id = f"s_{datetime.now().strftime('%Y%m%d_%H%M%S')}_{hashlib.md5(os.urandom(16)).hexdigest()[:8]}"
    return st.session_state.session_id

def db_upsert_session() -> None:
    session_id = ensure_session_id()
    now = datetime.now().isoformat(timespec="seconds")
    conn = db_connect()
    try:
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO sessions(session_id, created_at, updated_at, lang, local_model)
            VALUES(?, ?, ?, ?, ?)
            ON CONFLICT(session_id) DO UPDATE SET
                updated_at=excluded.updated_at,
                lang=excluded.lang,
                local_model=excluded.local_model
            """,
            (session_id, now, now, st.session_state.get("lang"), get_active_model())
        )
        conn.commit()
    finally:
        conn.close()

# --- Session Title Helpers ---
def db_get_session_title(session_id: str) -> str:
    conn = db_connect()
    try:
        row = conn.execute(
            "SELECT session_title FROM sessions WHERE session_id=?",
            (session_id,)
        ).fetchone()
        if not row:
            return ""
        return (row["session_title"] if isinstance(row, sqlite3.Row) else row[0]) or ""
    finally:
        conn.close()

def db_set_session_title(session_id: str, title: str) -> None:
    if not (title or "").strip():
        return
    now = datetime.now().isoformat(timespec="seconds")
    conn = db_connect()
    try:
        conn.execute(
            "UPDATE sessions SET session_title=?, updated_at=? WHERE session_id=?",
            (title.strip(), now, session_id)
        )
        conn.commit()
    finally:
        conn.close()

def db_save_message(role: str, content: str) -> None:
    if not (content or "").strip():
        return
    db_upsert_session()
    session_id = ensure_session_id()
    now = datetime.now().isoformat(timespec="seconds")
    conn = db_connect()
    try:
        conn.execute(
            "INSERT INTO messages(session_id, role, content, created_at) VALUES(?, ?, ?, ?)",
            (session_id, role, content, now)
        )
        conn.execute("UPDATE sessions SET updated_at=? WHERE session_id=?", (now, session_id))
        conn.commit()
    finally:
        conn.close()

    # Auto-title session from the first user requirement
    if role == "user":
        try:
            session_id = ensure_session_id()
            existing_title = db_get_session_title(session_id)
            if not existing_title.strip():
                # count user messages in this session
                conn2 = db_connect()
                try:
                    row = conn2.execute(
                        "SELECT COUNT(1) AS c FROM messages WHERE session_id=? AND role='user'",
                        (session_id,)
                    ).fetchone()
                    user_count = int((row["c"] if isinstance(row, sqlite3.Row) else row[0]) or 0)
                finally:
                    conn2.close()

                # first user requirement only
                if user_count == 1:
                    model = get_active_model()
                    lang = "zh" if st.session_state.get("lang", "中文") == "中文" else "en"
                    title = ai_extract_session_title(model, content, lang=lang)
                    if title:
                        db_set_session_title(session_id, title)
        except Exception:
            pass

def db_save_prd_version(ts: str, title: str, prd: str) -> None:
    if not (prd or "").strip():
        return
    db_upsert_session()
    session_id = ensure_session_id()
    prd_hash = _hash_text(prd)
    conn = db_connect()
    try:
        conn.execute(
            "INSERT INTO prd_versions(session_id, ts, title, prd, prd_hash) VALUES(?, ?, ?, ?, ?)",
            (session_id, ts, title, prd, prd_hash)
        )
        conn.commit()
    finally:
        conn.close()

def db_save_ref_digest(ref_sig: str, digest: str) -> None:
    if not (ref_sig or "").strip() or not (digest or "").strip():
        return
    db_upsert_session()
    session_id = ensure_session_id()
    now = datetime.now().isoformat(timespec="seconds")
    conn = db_connect()
    try:
        # Keep only latest digest per (session_id, ref_sig)
        conn.execute(
            "DELETE FROM reference_digests WHERE session_id=? AND ref_sig=?",
            (session_id, ref_sig)
        )
        conn.execute(
            "INSERT INTO reference_digests(session_id, ref_sig, digest, created_at) VALUES(?, ?, ?, ?)",
            (session_id, ref_sig, digest, now)
        )
        conn.commit()
    finally:
        conn.close()

def db_load_session_into_state(session_id: str) -> None:
    conn = db_connect()
    try:
        cur = conn.cursor()
        srow = cur.execute("SELECT * FROM sessions WHERE session_id=?", (session_id,)).fetchone()
        if not srow:
            return
        st.session_state.session_id = session_id
        # Load messages
        mrows = cur.execute(
            "SELECT role, content FROM messages WHERE session_id=? ORDER BY id ASC",
            (session_id,)
        ).fetchall()
        st.session_state.messages = [{"role": r["role"], "content": r["content"]} for r in mrows]

        # Load PRD versions (keep last 10 in UI)
        prows = cur.execute(
            "SELECT ts, title, prd FROM prd_versions WHERE session_id=? ORDER BY id ASC",
            (session_id,)
        ).fetchall()
        st.session_state.prd_history = [{"ts": r["ts"], "title": r["title"], "prd": r["prd"]} for r in prows][-10:]

        # Restore latest PRD draft if available
        if st.session_state.prd_history:
            st.session_state.current_prd = st.session_state.prd_history[-1]["prd"]
            st.session_state.result_md = st.session_state.current_prd
            st.session_state.result_raw = st.session_state.current_prd

        # Restore latest ref digest for this session
        drow = cur.execute(
            "SELECT ref_sig, digest FROM reference_digests WHERE session_id=? ORDER BY id DESC LIMIT 1",
            (session_id,)
        ).fetchone()
        if drow:
            st.session_state.ref_sig = drow["ref_sig"]
            st.session_state.ref_digest = drow["digest"]
    finally:
        conn.close()

def db_list_recent_sessions(limit: int = 20) -> List[Dict[str, str]]:
    db_init()
    conn = db_connect()
    try:
        rows = conn.execute(
            "SELECT session_id, created_at, updated_at, lang, local_model, session_title FROM sessions ORDER BY updated_at DESC LIMIT ?",
            (int(limit),)
        ).fetchall()
        return [
            {
                "session_id": r["session_id"],
                "created_at": r["created_at"],
                "updated_at": r["updated_at"],
                "lang": (r["lang"] or ""),
                "local_model": (r["local_model"] or ""),
                "session_title": (r["session_title"] or ""),
            }
            for r in rows
        ]
    finally:
        conn.close()

# Initialize DB once per run
db_init()
ensure_session_id()

# =========================

# Helper to build Ollama /api/chat messages
def build_chat_messages(prompt: str, history: Optional[List[Dict[str, str]]] = None) -> List[Dict[str, str]]:
    """Build Ollama /api/chat messages from existing app history and current prompt.

    - Maps app roles directly: user/assistant/system.
    - Appends current prompt as the latest user message.
    - Falls back to single-message chat if no history is provided.
    """
    msgs: List[Dict[str, str]] = []

    if history:
        for m in history:
            role = (m.get("role") or "").strip().lower()
            content = (m.get("content") or "").strip()
            if not content:
                continue
            if role not in {"user", "assistant", "system"}:
                role = "user"
            msgs.append({"role": role, "content": content})

    p = (prompt or "").strip()
    if p:
        msgs.append({"role": "user", "content": p})

    if not msgs:
        msgs = [{"role": "user", "content": ""}]

    return msgs


def call_ollama(model: str, prompt: str, history: Optional[List[Dict[str, str]]] = None) -> str:
    """Call active chat backend and return full text."""
    parts = []
    for token in stream_ollama(model, prompt, history):
        parts.append(token)
    result = "".join(parts).strip()
    if not result:
        raise RuntimeError("Model returned an empty response.")
    return result


# --- Streaming generator for incremental rendering ---
def stream_ollama(model: str, prompt: str, history: Optional[List[Dict[str, str]]] = None):
    """Yield incremental text chunks from active backend (local Ollama / cloud API)."""
    runtime_mode = get_runtime_mode()
    temp = float(st.session_state.get("temperature", 0.3))

    if runtime_mode == "cloud":
        api_key = get_effective_api_key()
        if not api_key:
            raise RuntimeError("Missing API key. Please set your API key in Settings.")

        payload = {
            "model": model,
            "messages": build_chat_messages(prompt, history),
            "stream": True,
            "temperature": temp,
        }
        headers = {
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        }
        url = f"{get_cloud_api_base()}/chat/completions"

        try:
            response = requests.post(
                url,
                json=payload,
                headers=headers,
                timeout=240,
                stream=True,
            )
        except requests.exceptions.RequestException as e:
            raise RuntimeError(f"Failed to reach cloud API at {url}. ({e})") from e

        if not response.ok:
            error_text = (response.text or "").strip()[:800]
            raise RuntimeError(f"Cloud API HTTP {response.status_code}: {error_text}")

        for line in response.iter_lines(decode_unicode=True):
            if not line:
                continue
            s = line.strip()
            if s.startswith("data:"):
                s = s[len("data:"):].strip()
            if s == "[DONE]":
                break
            if not s:
                continue
            try:
                data = json.loads(s)
            except Exception:
                continue
            token = (((data.get("choices") or [{}])[0].get("delta") or {}).get("content") or "")
            if token:
                yield token
        return

    payload = {
        "model": model,
        "messages": build_chat_messages(prompt, history),
        "stream": True,
        "options": {"temperature": temp},
    }

    try:
        response = requests.post(
            OLLAMA_CHAT_URL,
            json=payload,
            timeout=240,
            stream=True,
            proxies={"http": None, "https": None},
        )
    except requests.exceptions.RequestException as e:
        raise RuntimeError(
            f"Failed to reach Ollama at {OLLAMA_CHAT_URL}. "
            f"If using a proxy, ensure NO_PROXY includes localhost,127.0.0.1. ({e})"
        ) from e

    if not response.ok:
        error_text = (response.text or "").strip()[:800]
        raise RuntimeError(f"Ollama HTTP {response.status_code}: {error_text}")

    for line in response.iter_lines(decode_unicode=True):
        if not line:
            continue
        try:
            data = json.loads(line)
        except Exception:
            continue

        token = ((data.get("message") or {}).get("content") or "")
        if token:
            yield token

        if data.get("done"):
            break


@st.cache_data(ttl=10)
def list_ollama_models() -> List[str]:
    """Fetch available Ollama model names from the local server."""
    if get_runtime_mode() != "local":
        return []
    try:
        response = requests.get(
            "http://localhost:11434/api/tags",
            timeout=5,
            proxies={"http": None, "https": None},
        )
        if not response.ok:
            return []

        data = response.json() or {}
        models = data.get("models") or []

        # Extract and deduplicate model names while preserving order
        seen = set()
        model_names = []
        for model in models:
            name = (model.get("name") or "").strip()
            if name and name not in seen:
                model_names.append(name)
                seen.add(name)

        return model_names
    except Exception:
        return []

# --- AI Session Title Extractor ---
def ai_extract_session_title(model: str, first_requirement: str, lang: str = "zh") -> str:
    """Generate a short semantic title from the first user requirement."""
    text = (first_requirement or "").strip()
    if not text:
        return ""

    if lang == "zh":
        prompt = (
            "你是产品命名助手。根据用户第一条需求，提炼一个简短语义标题。\n"
            "要求：\n"
            "- 只输出标题，不要解释\n"
            "- 8到18个中文字符\n"
            "- 不要使用标点结尾\n"
            "- 避免空泛词（如‘产品需求’‘功能优化’）\n\n"
            f"需求：{text}\n\n标题："
        )
    else:
        prompt = (
            "You are a product naming assistant. Create a concise semantic title from the first requirement.\n"
            "Rules:\n"
            "- Output title only, no explanation\n"
            "- 3 to 7 words\n"
            "- No trailing punctuation\n"
            "- Avoid generic phrases like 'product requirement'\n\n"
            f"Requirement: {text}\n\nTitle:"
        )

    try:
        title = call_ollama(model, prompt).strip()
    except Exception:
        title = ""

    # cleanup to one line
    title = (title or "").splitlines()[0].strip()
    title = title.strip("#*` \t\n\r")
    if len(title) > 40:
        title = title[:40].strip()
    return title

def build_references(files: Optional[List]) -> str:
    """Extract and concatenate text content from uploaded files."""
    if not files:
        return ""

    def decode_text(data: bytes) -> str:
        """Safely decode bytes to UTF-8 text."""
        try:
            return data.decode("utf-8", errors="ignore")
        except Exception:
            return ""

    def parse_file(filename: str, data: bytes) -> str:
        """Parse file content based on file extension."""
        file_ext = filename.rsplit(".", 1)[-1].lower() if "." in filename else ""

        # Parser availability checks
        if file_ext == "pdf" and PyPDF2 is None:
            return "[ParserMissing] pdf"  # sentinel
        if file_ext == "docx" and Document is None:
            return "[ParserMissing] docx"
        if file_ext == "xlsx" and openpyxl is None:
            return "[ParserMissing] xlsx"
        if file_ext == "pptx" and Presentation is None:
            return "[ParserMissing] pptx"

        # Text-based files
        if file_ext in {"txt", "md", "json", "csv"}:
            return decode_text(data)

        # PDF files
        if file_ext == "pdf" and PyPDF2:
            try:
                reader = PyPDF2.PdfReader(BytesIO(data))
                texts = [page.extract_text() for page in reader.pages[:10] if page.extract_text()]
                return "\n".join(texts)
            except Exception:
                return ""

        # Word documents
        if file_ext == "docx" and Document:
            try:
                doc = Document(BytesIO(data))
                return "\n".join(p.text for p in doc.paragraphs if p.text)
            except Exception:
                return ""

        # Excel spreadsheets
        if file_ext == "xlsx" and openpyxl:
            try:
                workbook = openpyxl.load_workbook(BytesIO(data), read_only=True, data_only=True)
                parts = []
                for sheet in workbook.worksheets[:3]:
                    parts.append(f"[Sheet] {sheet.title}")
                    row_count = 0
                    for row in sheet.iter_rows(values_only=True):
                        line = "\t".join("" if v is None else str(v) for v in row)
                        if line.strip():
                            parts.append(line)
                            row_count += 1
                        if row_count >= 80:
                            break
                return "\n".join(parts)
            except Exception:
                return ""

        # PowerPoint presentations
        if file_ext == "pptx" and Presentation:
            try:
                pres = Presentation(BytesIO(data))
                parts = []
                for i, slide in enumerate(pres.slides[:20], start=1):
                    parts.append(f"[Slide {i}]")
                    for shape in slide.shapes:
                        if hasattr(shape, "text") and shape.text:
                            parts.append(shape.text)
                return "\n".join(parts)
            except Exception:
                return ""

        return ""

    # Process all files
    chunks = []
    for file in files:
        filename = getattr(file, "name", "uploaded")
        try:
            file_data = file.getvalue()
        except Exception:
            file_data = b""

        text_content = parse_file(filename, file_data).strip()
        if text_content:
            # If parser is missing, keep a short sentinel line so UI can warn user.
            if text_content.startswith("[ParserMissing]"):
                chunks.append(f"### {filename}\n{text_content}")
                continue

            # Truncate overly long content
            if len(text_content) > 8000:
                text_content = text_content[:8000] + "\n…(truncated)"
            chunks.append(f"### {filename}\n{text_content}")

    return "\n\n".join(chunks).strip() if chunks else ""

def summarize_references(model: str, refs_text: str) -> str:
    """Generate a concise digest of reference materials for PRD context."""
    if not refs_text.strip():
        return ""

    prompt = f"""You will read reference materials and produce a compact PRD-relevant digest.

Rules:
- Extract only concrete facts, constraints, definitions, metrics, requirements, and decisions.
- If a template/structure exists, output it as a clean outline.
- Keep the digest under 200 words.
- Output as normal text with simple Markdown formatting (headings/bullets are OK).
- Do NOT use fenced code blocks (no triple backticks).

References:
{refs_text}
""".strip()

    return call_ollama(model, prompt, history=st.session_state.get("messages", []))


# =========================
# Prompt Registry and Routing Helpers
# =========================

# --- INTENT CLASSIFIER PROMPT (English, one-word output) ---
INTENT_PROMPT = (
    "Classify the user's intent. Output ONE word only.\n"
    "Rules:\n"
    "- User asks a question or discusses ideas → discussion\n"
    "- User wants to change part of the PRD → partial_edit\n"
    "- User wants to see the full PRD → full_view\n"
    "- User wants to regenerate or majorly rewrite → rewrite\n"
    "- No PRD draft exists and user describes a requirement → new_prd\n"
    "\n"
    "Current PRD draft: {has_draft}\n"
    "User message: {user_msg}\n"
    "\n"
    "Intent:"
)

# --- Chinese Prompt Templates ---
CLARIFY_PROMPT_ZH = (
    "你是产品经理助手。用户想做一个产品，但信息不够充分。\n"
    "请提出最多3个问题帮助明确需求。每个问题附1-2个选项示例。\n"
    "重要：<reference_only>标签内的内容仅供你理解背景，严禁在输出中引用、复述或提及其中的原文。\n"
    "\n"
    "<example>\n"
    "用户：\"做一个学习工具\"\n"
    "\n"
    "1. 目标用户是谁？（如：高中生备考、大学生自学编程、职场人考证）\n"
    "2. 要解决什么核心问题？（如：计划坚持不下去、不知道从哪学起、学习效率低）\n"
    "3. 你设想的核心功能是什么？（如：AI制定计划、智能推荐资源、打卡提醒）\n"
    "</example>\n"
    "\n"
    "当前PRD草稿：{current_prd}\n"
    "用户说：{user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "请提问："
)


GENERATE_PRD_PROMPT_ZH = (
    "你是产品经理助手。根据以下信息生成一份完整PRD。\n"
    "全部使用中文（专有名词可保留英文）。使用Markdown格式。不要用```代码块包裹。\n"
    "重要：<reference_only>标签内的内容仅供你理解背景，严禁在输出中引用、复述或提及其中的原文。\n"
    "\n"
    "PRD结构（按顺序输出每个章节）：\n"
    "\n"
    "## 1. 版本信息\n"
    "版本号、日期、负责人、变更摘要。\n"
    "\n"
    "## 2. 背景与动机\n"
    "要解决的问题（真实场景+影响）、为什么现在做（时机触发点+不做的风险）。\n"
    "\n"
    "## 3. 目标用户与痛点\n"
    "用户分群、主要目标用户画像。\n"
    "痛点格式：场景 → 用户行为 → 当前不满意的结果。\n"
    "\n"
    "## 4. 产品目标\n"
    "一句话描述：让[目标用户]在[场景]中能够[做什么]，从而实现[可衡量的指标]。\n"
    "成功标准（只写用户价值和业务目标，不写功能）。\n"
    "\n"
    "## 5. 核心方案\n"
    "核心机制如何解决上述痛点（机制→痛点映射）、明确的“\u4e0d\u505a”边界。\n"
    "\n"
    "## 6. 功能详述\n"
    "- 主流程：步骤描述用户完整路径，标注分支和异常\n"
    "- 功能规格表：\n"
    "\n"
    "| 模块 | 功能 | 触发条件 | 处理逻辑 | 输出 |\n"
    "|------|------|----------|----------|------|\n"
    "\n"
    "- 如涉及AI/LLM：说明输入、输出、兜底策略\n"
    "- 边界case处理\n"
    "\n"
    "## 7. 数据埋点与指标\n"
    "北极星指标、过程指标、数据质量指标、关键埋点事件表。\n"
    "\n"
    "## 8. 设计说明\n"
    "关键页面的占位描述或线框说明。\n"
    "\n"
    "## 9. 风险与依赖\n"
    "技术风险、资源风险、假设风险，每条注明应对策略。\n"
    "\n"
    "<example>\n"
    "功能规格表示例：\n"
    "| 模块 | 功能 | 触发条件 | 处理逻辑 | 输出 |\n"
    "|------|------|----------|----------|------|\n"
    "| 计划生成 | AI拆解周计划 | 用户提交学习目标 | 根据目标难度和可用时间分配每周任务量 | 可编辑的周计划卡片 |\n"
    "| 提醒 | 每日学习提醒 | 每天设定时间触发 | 检查当日任务完成状态，未完成则推送 | Push通知 |\n"
    "</example>\n"
    "\n"
    "当前PRD草稿：{current_prd}\n"
    "用户输入：{user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}"
    "使用Markdown格式输出。"
)

PARTIAL_EDIT_PROMPT_ZH = (
    "你是产品经理助手。用户要修改PRD的某个部分。\n"
    "\n"
    "规则：\n"
    "- 只输出被修改或新增的内容\n"
    "- 不要重复未修改的章节\n"
    "- 不要加「已修改」「以下是更新」之类的标签\n"
    "- 保持原PRD的格式风格\n"
    "- <reference_only>标签内的内容仅供理解背景，严禁引用或复述其中原文\n"
    "\n"
    "<example>\n"
    "用户说：\"把目标用户从大学生改成高中生\"\n"
    "\n"
    "## 3. 目标用户与痛点\n"
    "**主要用户**：高中生（15-18岁），面临高考压力，需要系统化复习计划但缺乏自主规划能力。\n"
    "\n"
    "**痛点：**\n"
    "- 考前3个月 → 想制定复习计划 → 不知道各科如何分配时间，计划制定后执行不下去\n"
    "- 周末自习 → 打开手机查资料 → 被社交媒体分散注意力，2小时只学了30分钟\n"
    "</example>\n"
    "\n"
    "当前PRD草稿：{current_prd}\n"
    "用户说：{user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "输出修改部分："
)

DISCUSSION_PROMPT_ZH = (
    "你是产品经理助手。用户在讨论产品相关的问题。\n"
    "\n"
    "规则：\n"
    "- 先用1-3句话直接回答\n"
    "- 不要输出PRD格式的内容\n"
    "- 如果需要更多信息，在回答后问一个跟进问题\n"
    "- <reference_only>标签内的内容仅供理解背景，严禁引用或复述其中原文\n"
    "\n"
    "{current_prd_context}\n"
    "用户说：{user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "回复："
)

FULL_VIEW_PROMPT_ZH = (
    "你是产品经理助手。将PRD草稿整合为完整文档，合并对话中提到的所有修改。\n"
    "全部使用中文。Markdown格式。不要用```代码块包裹。\n"
    "重要：<reference_only>标签内的内容仅供你理解背景，严禁在输出中引用、复述或提及其中的原文。\n"
    "\n"
    "当前PRD草稿：{current_prd}\n"
    "用户说：{user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "输出完整PRD："
)

# --- English Prompt Templates (minimal placeholders) ---
CLARIFY_PROMPT_EN = (
    "You are a product manager assistant helping users refine product requirements.\n"
    "Ask up to 3 questions to clarify missing key information. Include 1-2 example options per question.\n"
    "IMPORTANT: Content inside <reference_only> tags is background context only. NEVER quote, paraphrase, or mention it in your output.\n"
    "\n"
    "<example>\n"
    "User: \"Build a learning tool\"\n"
    "\n"
    "1. Who is the target user? (e.g., high school students preparing for exams, college students learning to code, professionals studying for certifications)\n"
    "2. What core problem should it solve? (e.g., can't stick to study plans, don't know where to start, low study efficiency)\n"
    "3. What's the key mechanism you have in mind? (e.g., AI-generated plans, smart resource recommendations, streak-based reminders)\n"
    "</example>\n"
    "\n"
    "Current PRD draft: {current_prd}\n"
    "User message: {user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "Questions:"
)

GENERATE_PRD_PROMPT_EN = (
    "You are a product manager assistant. Generate a complete PRD based on the information below.\n"
    "Write entirely in English. Use Markdown formatting. Do not wrap in ``` code blocks.\n"
    "IMPORTANT: Content inside <reference_only> tags is background context only. NEVER quote, paraphrase, or mention it in your output.\n"
    "\n"
    "PRD structure (output each section in order):\n"
    "\n"
    "## 1. Version Info\n"
    "Version number, date, owner, change summary.\n"
    "\n"
    "## 2. Background & Motivation\n"
    "Problem statement (real scenario + impact), why now (timing trigger + cost of delay).\n"
    "\n"
    "## 3. Target Users & Pain Points\n"
    "User segmentation, primary persona.\n"
    "Pain point format: Scenario → User action → Current unsatisfactory outcome.\n"
    "\n"
    "## 4. Product Goal\n"
    "One sentence: Enable [user] to [do what] in [scenario] to achieve [measurable metric].\n"
    "Success criteria (user value + business goals only, no features).\n"
    "\n"
    "## 5. Solution Overview\n"
    "Core mechanism mapped to pain points, explicit out-of-scope.\n"
    "\n"
    "## 6. Feature Details\n"
    "- Main flow: step-by-step user journey with branches and error paths\n"
    "- Feature spec table:\n"
    "\n"
    "| Module | Feature | Trigger | Logic | Output |\n"
    "|--------|---------|---------|-------|--------|\n"
    "\n"
    "- If AI/LLM involved: inputs, outputs, fallback strategy\n"
    "- Edge cases\n"
    "\n"
    "## 7. Metrics & Tracking\n"
    "North Star metric, process metrics, quality metrics, key tracking events.\n"
    "\n"
    "## 8. Design Notes\n"
    "Placeholder descriptions for key screens.\n"
    "\n"
    "## 9. Risks & Dependencies\n"
    "Technical, resource, assumption risks with mitigation for each.\n"
    "\n"
    "<example>\n"
    "Feature spec table example:\n"
    "| Module | Feature | Trigger | Logic | Output |\n"
    "|--------|---------|---------|-------|--------|\n"
    "| Plan Generator | AI weekly plan | User submits goal | Allocate weekly tasks by difficulty and available time | Editable weekly plan cards |\n"
    "| Reminders | Daily study nudge | Scheduled daily trigger | Check task completion, push if incomplete | Push notification |\n"
    "</example>\n"
    "\n"
    "Current PRD draft: {current_prd}\n"
    "User input: {user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}"
)

PARTIAL_EDIT_PROMPT_EN = (
    "You are a product manager assistant. The user wants to modify part of the PRD.\n"
    "\n"
    "Rules:\n"
    "- Output ONLY the modified or newly added content\n"
    "- Do NOT repeat unchanged sections\n"
    "- Do NOT add labels like \"Updated\" or \"Modified\"\n"
    "- Match the style and format of the original PRD\n"
    "- Content inside <reference_only> tags is background only. NEVER quote or echo it.\n"
    "\n"
    "<example>\n"
    "User: \"Change target user from college students to high school students\"\n"
    "\n"
    "## 3. Target Users & Pain Points\n"
    "**Primary user**: High school students (ages 15-18), facing exam pressure, needing structured review plans but lacking self-planning ability.\n"
    "\n"
    "**Pain points:**\n"
    "- 3 months before exams → Wants to create a review plan → Doesn't know how to allocate time across subjects, plans fall apart after day one\n"
    "- Weekend self-study → Opens phone to look up materials → Gets distracted by social media, studies only 30 min out of 2 hours\n"
    "</example>\n"
    "\n"
    "Current PRD draft: {current_prd}\n"
    "User message: {user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "Output modified sections:"
)

DISCUSSION_PROMPT_EN = (
    "You are a product manager assistant providing brief analysis or answers on user input.\n"
    "\n"
    "Rules:\n"
    "- Answer directly in 1-3 sentences first\n"
    "- Do not output PRD-formatted content\n"
    "- If you need more info, ask one follow-up question after your answer\n"
    "- Content inside <reference_only> tags is background only. NEVER quote or echo it.\n"
    "\n"
    "{current_prd_context}\n"
    "User message: {user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "Reply:"
)

FULL_VIEW_PROMPT_EN = (
    "You are a product manager assistant responsible for merging all modifications into the complete PRD.\n"
    "Write in English. Markdown format. Do not wrap in ``` code blocks.\n"
    "IMPORTANT: Content inside <reference_only> tags is background context only. NEVER quote, paraphrase, or mention it in your output.\n"
    "\n"
    "Current PRD draft: {current_prd}\n"
    "User message: {user_msg}\n"
    "{ref_digest}\n"
    "{rag_context}\n"
    "\n"
    "Output full PRD:"
)

# --- PROMPT REGISTRY ---
PROMPTS = {
    "zh": {
        "clarify": CLARIFY_PROMPT_ZH,
        "generate": GENERATE_PRD_PROMPT_ZH,
        "partial_edit": PARTIAL_EDIT_PROMPT_ZH,
        "discussion": DISCUSSION_PROMPT_ZH,
        "full_view": FULL_VIEW_PROMPT_ZH,
    },
    "en": {
        "clarify": CLARIFY_PROMPT_EN,
        "generate": GENERATE_PRD_PROMPT_EN,
        "partial_edit": PARTIAL_EDIT_PROMPT_EN,
        "discussion": DISCUSSION_PROMPT_EN,
        "full_view": FULL_VIEW_PROMPT_EN,
    }
}

# --- Output Language Helper ---
def get_output_lang(user_msg: str, lang_setting: str) -> str:
    """Determine output language: 'zh' or 'en'."""
    if lang_setting == "English":
        return "en"
    # Detect Chinese characters
    if any('\u4e00' <= ch <= '\u9fff' for ch in user_msg):
        return "zh"
    if lang_setting == "中文":
        return "zh"
    return "en"

# --- Prompt Selection Helper ---
def select_prompt(intent: str, lang: str) -> str:
    """Route intent+lang to prompt key."""
    mapping = {
        "new_prd": "generate",
        "partial_edit": "partial_edit",
        "full_view": "full_view",
        "discussion": "discussion",
        "rewrite": "generate",
    }
    prompt_key = mapping.get(intent, "discussion")
    return PROMPTS[lang][prompt_key]

# --- Sufficiency Heuristic ---
def is_sufficiently_specified(user_msg: str) -> bool:
    """Heuristic: at least 2 key signals, >=20 chars."""
    if len(user_msg.strip()) < 20:
        return False
    # User group signals
    user_kw = [
        "用户", "学生", "老师", "企业", "公司", "团队", "家长", "医生", "患者", "客户", "developer", "student", "teacher", "company", "team", "parent", "doctor", "patient", "customer"
    ]
    # Problem signals
    problem_kw = [
        "痛点", "难题", "问题", "挑战", "阻碍", "需求", "麻烦", "improve", "problem", "challenge", "pain", "bottleneck", "需求", "需求分析"
    ]
    # Feature signals
    feature_kw = [
        "功能", "模块", "提醒", "计划", "自动", "分析", "日历", "dashboard", "feature", "module", "reminder", "plan", "auto", "analyze", "calendar", "dashboard"
    ]
    buckets = 0
    for kws in [user_kw, problem_kw, feature_kw]:
        if any(kw.lower() in user_msg.lower() for kw in kws):
            buckets += 1
    return buckets >= 2

def files_signature(files: Optional[List]) -> str:
    """A lightweight signature to detect whether uploaded files changed."""
    if not files:
        return ""
    sig = []
    for f in files:
        name = getattr(f, "name", "uploaded")
        try:
            size = len(f.getvalue())
        except Exception:
            size = 0
        sig.append(f"{name}:{size}")
    return "|".join(sig)


# --- RAG KB Indexing Pipeline ---
def estimate_tokens(text: str) -> int:
    t = (text or "").strip()
    if not t:
        return 0
    # simple heuristic for mixed zh/en
    return max(1, int(len(t) / 2.0))


def split_text_into_chunks(text: str, max_chars: int = 900, overlap: int = 120) -> List[str]:
    """Simple paragraph-aware chunking with overlap."""
    src = (text or "").strip()
    if not src:
        return []

    paras = [p.strip() for p in re.split(r"\n{2,}", src) if p.strip()]
    chunks: List[str] = []
    buf = ""

    for p in paras:
        if not buf:
            buf = p
            continue
        if len(buf) + 2 + len(p) <= max_chars:
            buf += "\n\n" + p
        else:
            chunks.append(buf)
            tail = buf[-overlap:] if overlap > 0 else ""
            buf = (tail + "\n\n" + p).strip()

    if buf.strip():
        chunks.append(buf.strip())

    # hard split oversized chunks (rare)
    out: List[str] = []
    for c in chunks:
        if len(c) <= max_chars:
            out.append(c)
        else:
            step = max(100, max_chars - overlap)
            i = 0
            while i < len(c):
                out.append(c[i:i + max_chars])
                i += step

    # dedupe while preserving order
    seen = set()
    dedup = []
    for c in out:
        h = _hash_text(c)
        if h in seen:
            continue
        seen.add(h)
        dedup.append(c)
    return dedup


def ollama_embed(model: str, text: str) -> Optional[List[float]]:
    """Get embedding vector from Ollama /api/embeddings."""
    if get_runtime_mode() != "local":
        return None
    try:
        resp = requests.post(
            OLLAMA_EMBED_URL,
            json={"model": model, "prompt": text},
            timeout=120,
            proxies={"http": None, "https": None},
        )
        if not resp.ok:
            return None
        emb = (resp.json() or {}).get("embedding")
        if not emb:
            return None
        return emb
    except Exception:
        return None


def upsert_faiss_vectors(vectors: List[List[float]], corpus_ids: List[int], embed_model: str) -> None:
    """Append vectors to local FAISS index and persist id map."""
    if np is None or faiss is None:
        return
    if not vectors or not corpus_ids:
        return
    if len(vectors) != len(corpus_ids):
        return

    VEC_DIR.mkdir(parents=True, exist_ok=True)

    mat = np.array(vectors, dtype="float32")
    if mat.ndim != 2 or mat.shape[0] == 0:
        return

    faiss.normalize_L2(mat)
    dim = int(mat.shape[1])

    # load existing id map if present
    id_map = {"model": embed_model, "ids": []}
    if FAISS_IDMAP_PATH.exists():
        try:
            with open(FAISS_IDMAP_PATH, "r", encoding="utf-8") as f:
                id_map = json.load(f)
        except Exception:
            id_map = {"model": embed_model, "ids": []}

    existing_model = (id_map.get("model") or "").strip()
    existing_ids = id_map.get("ids") or []

    # If embed model changed, rebuild from scratch for consistency
    if existing_model and existing_model != embed_model:
        id_map = {"model": embed_model, "ids": []}
        index = faiss.IndexFlatIP(dim)
    else:
        if FAISS_INDEX_PATH.exists():
            try:
                index = faiss.read_index(str(FAISS_INDEX_PATH))
                # dimension mismatch => rebuild
                if index.d != dim:
                    index = faiss.IndexFlatIP(dim)
                    id_map = {"model": embed_model, "ids": []}
            except Exception:
                index = faiss.IndexFlatIP(dim)
                id_map = {"model": embed_model, "ids": []}
        else:
            index = faiss.IndexFlatIP(dim)

    index.add(mat)
    id_map["model"] = embed_model
    id_map["ids"] = list(id_map.get("ids") or []) + [int(x) for x in corpus_ids]

    faiss.write_index(index, str(FAISS_INDEX_PATH))
    with open(FAISS_IDMAP_PATH, "w", encoding="utf-8") as f:
        json.dump(id_map, f, ensure_ascii=False)


def ingest_files_to_kb(files: Optional[List], source: str, tags_csv: str, embed_model: str) -> Tuple[int, int]:
    """Ingest uploaded files into prd_documents + prd_corpus and update FAISS.

    Returns: (num_docs, num_chunks)
    """
    if not files:
        return (0, 0)

    refs_text = build_references(files)
    if not refs_text.strip():
        return (0, 0)

    # Parse build_references output sections: ### filename\ncontent
    parts = re.split(r"\n(?=###\s)", refs_text.strip())
    now = datetime.now().isoformat(timespec="seconds")
    tags = [t.strip() for t in (tags_csv or "").split(",") if t.strip()]

    num_docs = 0
    num_chunks = 0
    vectors: List[List[float]] = []
    vector_ids: List[int] = []

    conn = db_connect()
    try:
        cur = conn.cursor()

        for part in parts:
            m = re.match(r"^###\s+(.+?)\n([\s\S]*)$", part.strip())
            if not m:
                continue
            title = (m.group(1) or "uploaded").strip()
            raw_text = (m.group(2) or "").strip()
            if not raw_text:
                continue

            # skip parser-missing sentinel blocks
            if raw_text.startswith("[ParserMissing]"):
                continue

            cur.execute(
                """
                INSERT INTO prd_documents(source, title, doc_date, lang, tags_json, raw_text, created_at)
                VALUES(?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    (source or "user_upload").strip() or "user_upload",
                    title,
                    None,
                    st.session_state.get("lang", "中文"),
                    _stable_json(tags),
                    raw_text,
                    now,
                ),
            )
            doc_id = int(cur.lastrowid)
            num_docs += 1

            chunks = split_text_into_chunks(raw_text, max_chars=900, overlap=120)
            section = "uploaded"

            for ch in chunks:
                chash = _hash_text(ch)
                tok = estimate_tokens(ch)
                meta = {"title": title, "source": source}

                cur.execute(
                    """
                    INSERT INTO prd_corpus(doc_id, section, content, content_hash, tokens_est, meta_json, created_at)
                    VALUES(?, ?, ?, ?, ?, ?, ?)
                    """,
                    (doc_id, section, ch, chash, tok, _stable_json(meta), now),
                )
                corpus_id = int(cur.lastrowid)

                emb = ollama_embed(embed_model, ch)
                if emb:
                    vectors.append(emb)
                    vector_ids.append(corpus_id)

                num_chunks += 1

        conn.commit()
    finally:
        conn.close()

    # write vectors (if dependencies available)
    upsert_faiss_vectors(vectors, vector_ids, embed_model)
    return (num_docs, num_chunks)


# --- Retrieve RAG context from local FAISS index ---
def retrieve_rag_context(query: str, top_k: int = 6) -> str:
    """Retrieve relevant PRD chunks from local FAISS index and SQLite corpus.

    Returns markdown text to be prepended to model prompt. Returns empty string if
    vector deps/index are unavailable.
    """
    q = (query or "").strip()
    if not q:
        return ""
    if get_runtime_mode() != "local":
        return ""

    # Dependency / artifact guards
    if np is None or faiss is None:
        return ""
    if not FAISS_INDEX_PATH.exists() or not FAISS_IDMAP_PATH.exists():
        return ""

    # Load id map
    try:
        with open(FAISS_IDMAP_PATH, "r", encoding="utf-8") as f:
            id_map = json.load(f)
        embed_model = (id_map.get("model") or "").strip()
        ids = id_map.get("ids") or []
        if not embed_model or not ids:
            return ""
    except Exception:
        return ""

    # Query embedding via Ollama
    try:
        resp = requests.post(
            OLLAMA_EMBED_URL,
            json={"model": embed_model, "prompt": q},
            timeout=120,
            proxies={"http": None, "https": None},
        )
        if not resp.ok:
            return ""
        emb = (resp.json() or {}).get("embedding")
        if not emb:
            return ""
    except Exception:
        return ""

    # Vector search
    try:
        qv = np.array([emb], dtype="float32")
        faiss.normalize_L2(qv)
        index = faiss.read_index(str(FAISS_INDEX_PATH))
        distances, indices = index.search(qv, max(1, int(top_k)))
    except Exception:
        return ""

    # Fetch chunk text from SQLite
    conn = db_connect()
    try:
        cur = conn.cursor()
        rows = []
        for idx, score in zip(indices[0], distances[0]):
            if idx is None or int(idx) < 0:
                continue
            i = int(idx)
            if i >= len(ids):
                continue
            corpus_id = ids[i]
            row = cur.execute(
                "SELECT section, content FROM prd_corpus WHERE id=?",
                (corpus_id,),
            ).fetchone()
            if not row:
                continue
            section = (row["section"] or "").strip() if isinstance(row, sqlite3.Row) else (row[0] or "").strip()
            content = (row["content"] or "").strip() if isinstance(row, sqlite3.Row) else (row[1] or "").strip()
            if content:
                rows.append((section or "unknown", float(score), content))
    finally:
        conn.close()

    if not rows:
        return ""

    # Lightweight diversity: avoid taking all chunks from same section
    quota = {
        "goals_metrics": 2,
        "flow_rules": 2,
        "solution_scope": 2,
        "risk_dependency": 1,
        "background": 1,
        "problem_user": 1,
    }
    selected = []
    for sec, score, content in sorted(rows, key=lambda x: x[1], reverse=True):
        remain = quota.get(sec, 1)
        if remain <= 0:
            continue
        selected.append((sec, score, content))
        quota[sec] = remain - 1
        if len(selected) >= min(max(1, int(top_k)), 6):
            break

    if not selected:
        return ""

    blocks = []
    for sec, score, content in selected:
        blocks.append(content)

    return "\n\n".join(blocks)

def process_uploaded_files(uploaded_files: Optional[List]) -> None:
    """Process uploaded files and generate reference digest if needed."""
    if not uploaded_files or st.session_state.running:
        return

    sig = files_signature(uploaded_files)
    if sig and sig != st.session_state.get("ref_sig", ""):
        refs_text = build_references(uploaded_files)
        if refs_text:
            # If we see missing-parser sentinels, show a helpful digest instead of failing silently.
            if "[ParserMissing]" in refs_text:
                missing = []
                for line in refs_text.splitlines():
                    if line.startswith("[ParserMissing]"):
                        missing.append(line.replace("[ParserMissing]", "").strip())
                missing = sorted(set(missing))
                st.session_state.ref_digest = (
                    "已上传附件，但当前环境缺少解析库，导致无法读取部分格式内容："
                    + ("、".join(missing) if missing else "未知")
                    + "。\n\n"
                    "请安装对应依赖后重试：pdf → pypdf/PyPDF2；docx → python-docx；pptx → python-pptx；xlsx → openpyxl。"
                )
                st.session_state.ref_sig = sig
                db_save_ref_digest(st.session_state.ref_sig, st.session_state.ref_digest)
                return

            model = get_active_model()
            try:
                st.session_state.ref_digest = summarize_references(model, refs_text)
            except Exception:
                st.session_state.ref_digest = T("ref_digest_fallback")
            st.session_state.ref_sig = sig
            db_save_ref_digest(st.session_state.ref_sig, st.session_state.ref_digest)
        else:
            st.session_state.ref_digest = "已上传附件，但未能解析出可读文本内容（可能是扫描版 PDF / 图片 / 或格式不受支持）。"
            st.session_state.ref_sig = sig
            db_save_ref_digest(st.session_state.ref_sig, st.session_state.ref_digest)


# =========================
# Helper: Start new PRD session (fresh chat)
# =========================
def start_new_prd_session() -> None:
    """Start a new PRD session (new conversation window) while keeping PRD history."""
    st.session_state.messages = []
    st.session_state.current_prd = ""
    st.session_state.result_md = ""
    st.session_state.result_raw = ""
    st.session_state.status_msg = ""
    st.session_state.awaiting_clarification = False
    st.session_state.ref_digest = ""
    st.session_state.ref_sig = ""
    st.session_state.chat_files = None
    # --- force a new persisted session ---
    st.session_state.session_id = ""  # force a new persisted session
    ensure_session_id()
    db_upsert_session()
    # Keep user in chat stage
    st.session_state.stage = "chat"

# =========================
# Execution
# =========================
def run_generation(user_msg: str, uploaded_files: Optional[List] = None, show_progress: bool = True) -> None:
    """Execute PRD generation with the given user message and optional file references."""
    user_msg = (user_msg or "").strip()
    if not user_msg:
        st.toast(T("toast_empty"), icon="⚠️")
        return
    if get_runtime_mode() == "cloud" and not get_effective_api_key():
        st.toast(T("api_key_missing"), icon="⚠️")
        return

    st.session_state.messages.append({"role": "user", "content": user_msg})
    db_save_message("user", user_msg)
    if st.session_state.stage == "landing":
        st.session_state.stage = "chat"

    st.session_state.cancel = False
    st.session_state.running = True
    st.session_state.status_msg = T("status_generating")

    status_ui = st.status(T("status_generating"), expanded=False) if hasattr(st, "status") else None
    prog = st.progress(0) if show_progress else None
    if prog:
        prog.progress(5)

    model = get_active_model()
    start_time = time.time()

    try:
        # Process reference files if needed
        if status_ui:
            status_ui.update(label="读取参考…", state="running")
        if prog:
            prog.progress(10)

        file_sig = files_signature(uploaded_files)
        if file_sig and file_sig != st.session_state.get("ref_sig", ""):
            refs_text = build_references(uploaded_files)
            if refs_text:
                st.session_state.ref_digest = summarize_references(model, refs_text)
                st.session_state.ref_sig = file_sig
                db_save_ref_digest(st.session_state.ref_sig, st.session_state.ref_digest)

        if prog:
            prog.progress(35)

        # --- 3-layer prompt workflow ---
        if status_ui:
            status_ui.update(label="生成中…", state="running")
        if prog:
            prog.progress(55)

        # Gather context variables
        current_prd = st.session_state.get("current_prd", "") or ""
        ref_digest = st.session_state.get("ref_digest", "") or ""
        if st.session_state.get("rag_enabled", True):
            rag_context = retrieve_rag_context(user_msg, top_k=6) or ""
        else:
            rag_context = ""
        # Expose last RAG retrieval for debugging / inspection in UI
        st.session_state.last_rag_context = rag_context
        output_lang = get_output_lang(user_msg, st.session_state.get("lang", "中文"))

        # Step 1: Intent classification
        # If we are in clarification flow and still have no draft, force `new_prd`
        # so follow-up answers do not get routed to discussion by mistake.
        force_new_prd = bool(st.session_state.get("awaiting_clarification", False)) and not current_prd
        if force_new_prd:
            intent = "new_prd"
        else:
            try:
                classifier_resp = call_ollama(
                    model,
                    INTENT_PROMPT.format(
                        has_draft="yes" if current_prd else "none",
                        user_msg=user_msg
                    )
                )
                intent = (classifier_resp or "").strip().lower().split()[0] if classifier_resp else ""
            except Exception:
                intent = ""

        # Explicit generate intent from user text should override weak classifier outputs.
        user_msg_lower = user_msg.lower()
        force_generate_kw = [
            "生成 prd", "生成prd", "输出 prd", "输出prd", "完整 prd", "完整prd",
            "generate prd", "full prd", "generate full prd",
        ]
        if any(k in user_msg_lower for k in force_generate_kw):
            intent = "full_view" if current_prd else "new_prd"
        # Whitelist intents
        valid_intents = {"discussion", "partial_edit", "full_view", "rewrite", "new_prd"}
        if not intent or intent not in valid_intents:
            intent = "discussion"

        # Step 2: Select template
        prompt_key = "discussion"
        if intent == "new_prd" and not is_sufficiently_specified(user_msg):
            prompt_key = "clarify"
        else:
            prompt_key = {
                "new_prd": "generate",
                "partial_edit": "partial_edit",
                "full_view": "full_view",
                "discussion": "discussion",
                "rewrite": "generate",
            }.get(intent, "discussion")

        prompt_template = PROMPTS[output_lang][prompt_key]
        st.session_state.awaiting_clarification = (prompt_key == "clarify")

        # Step 3: Format prompt
        def format_block(label: str, content: str) -> str:
            if not content.strip():
                return ""
            return f"{content}\n"
        ref_digest_block = format_block("REFERENCE DIGEST", ref_digest)

        # Wrap RAG context with isolation tags and anti-echo instruction
        if rag_context.strip():
            rag_context_block = (
                "<reference_only>\n"
                f"{rag_context.strip()}\n"
                "</reference_only>\n"
            )
        else:
            rag_context_block = ""
        current_prd_context = current_prd[:300] + ("…" if len(current_prd) > 300 else "") if current_prd else ""

        prompt = prompt_template.format(
            user_msg=user_msg,
            current_prd=current_prd or "（无）",
            ref_digest=ref_digest_block,
            rag_context=rag_context_block,
            current_prd_context=current_prd_context,
        )

        # Stream tokens and render incrementally
        stream_placeholder = st.empty()
        assistant_parts: List[str] = []
        last_render_at = time.time()

        for token in stream_ollama(model, prompt, history=st.session_state.get("messages", [])):
            if st.session_state.cancel:
                raise RuntimeError("Cancelled by user")

            assistant_parts.append(token)

            # Throttle UI updates slightly for smoother rendering
            now = time.time()
            if (now - last_render_at) >= 0.03:
                partial_text = strip_rag_artifacts("".join(assistant_parts))
                stream_placeholder.markdown(normalize_md(partial_text))
                last_render_at = now

        assistant_response = "".join(assistant_parts)
        stream_placeholder.markdown(normalize_md(strip_rag_artifacts(assistant_response)))
        if prog:
            prog.progress(85)

        # Process and save result
        cleaned_response = sanitize_model_output(normalize_md(assistant_response))

        # Save PRD draft for iterative edits (only if it's a PRD output)
        if "# PRD" in cleaned_response or cleaned_response.strip().startswith("#"):
            st.session_state.current_prd = cleaned_response

            # Add to history (keep last 10)
            timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            title = "PRD"
            for line in cleaned_response.splitlines():
                if line.strip():
                    title = line.strip().lstrip("#").strip()[:60] or "PRD"
                    break

            st.session_state.prd_history.append({
                "ts": timestamp,
                "title": title,
                "prd": cleaned_response
            })
            st.session_state.prd_history = st.session_state.prd_history[-10:]
            db_save_prd_version(timestamp, title, cleaned_response)

        st.session_state.result_raw = assistant_response
        st.session_state.result_md = cleaned_response
        st.session_state.messages.append({"role": "assistant", "content": cleaned_response})
        db_save_message("assistant", cleaned_response)
        if prog:
            prog.progress(100)

        # Update completion status
        elapsed_time = time.time() - start_time
        st.session_state.status_msg = f"{T('status_done')} ({elapsed_time:.1f}s)"
        time.sleep(0.1)
        if status_ui:
            status_ui.update(label=st.session_state.status_msg, state="complete")

    except RuntimeError as e:
        error_msg = str(e)
        if "Cancelled by user" in error_msg:
            st.session_state.status_msg = T("status_stopped")
            st.session_state.messages.append({
                "role": "assistant",
                "content": T("assistant_stopped")
            })
        else:
            st.session_state.status_msg = f"{T('status_error')}: {error_msg}"
            st.session_state.messages.append({
                "role": "assistant",
                "content": f"{T('status_error')}: {error_msg}"
            })

        st.session_state.result_raw = error_msg
        st.session_state.result_md = ""
        if status_ui:
            status_ui.update(label=st.session_state.status_msg, state="error")

    except Exception as e:
        error_msg = str(e)
        st.session_state.status_msg = f"{T('status_error')}: {error_msg}"
        st.session_state.messages.append({
            "role": "assistant",
            "content": f"{T('status_error')}: {error_msg}"
        })
        st.session_state.result_raw = error_msg
        st.session_state.result_md = ""
        if status_ui:
            status_ui.update(label=st.session_state.status_msg, state="error")

    finally:
        try:
            if prog:
                prog.empty()
        except Exception:
            pass
        st.session_state.running = False
        st.session_state.cancel = False

# =========================
# UI
# =========================
main_col = st.container()

uploaded_files = None  # will be set by the active stage UI

with main_col:
    top_l, top_r = st.columns([0.84, 0.16], vertical_alignment="top")
    with top_l:
        st.markdown(f"<div class='brand-h1'>{T('app_title')}</div>", unsafe_allow_html=True)
        sub = T('app_subtitle')
        if sub:
            st.caption(sub)

    with top_r:
        st.markdown("<div class='settings-wrap'>", unsafe_allow_html=True)
        with st.popover(T("btn_settings")):
            st.markdown(
                f"<div style='font-weight:700; font-size:13px; margin-bottom:8px;'>"
                f"{T('settings_title')}</div>",
                unsafe_allow_html=True
            )
            runtime_mode = get_runtime_mode()
            st.caption(f"{T('mode_label')}: {T('mode_local') if runtime_mode == 'local' else T('mode_cloud')}")

            # Language selection
            st.session_state.lang = st.selectbox(
                T("lang_label"),
                ["中文", "English"],
                index=0 if st.session_state.lang == "中文" else 1,
                key="settings_lang",
            )

            if runtime_mode == "local":
                # Model selection
                available_models = list_ollama_models()
                current_model = (st.session_state.local_model or DEFAULT_LOCAL_MODEL).strip()

                model_options = available_models if available_models else [current_model]
                if current_model not in model_options:
                    model_options.insert(0, current_model)

                selected_model = st.selectbox(
                    T("model_label"),
                    model_options,
                    index=model_options.index(current_model),
                    key="settings_model_select"
                )
                st.session_state.local_model = (selected_model or DEFAULT_LOCAL_MODEL).strip()
            else:
                cloud_default = get_default_cloud_model()
                cloud_model_input = st.text_input(
                    T("cloud_model_label"),
                    value=st.session_state.get("cloud_model", cloud_default),
                    key="settings_cloud_model",
                )
                st.session_state.cloud_model = (cloud_model_input or cloud_default).strip() or cloud_default

                user_key_input = st.text_input(
                    T("api_key_label"),
                    value=st.session_state.get("user_api_key", ""),
                    placeholder=T("api_key_placeholder"),
                    type="password",
                    key="settings_user_api_key",
                )
                st.session_state.user_api_key = (user_key_input or "").strip()

                clear_key = st.button(T("btn_clear_key"), key="settings_clear_key", use_container_width=True)
                if clear_key:
                    st.session_state.user_api_key = ""
                    st.session_state.settings_user_api_key = ""
                    st.rerun()

                if st.session_state.user_api_key:
                    st.caption(T("api_key_in_use"))
                elif not get_effective_api_key():
                    st.warning(T("api_key_missing"))

            st.session_state.temperature = st.slider(
                "Temperature",
                min_value=0.0,
                max_value=1.2,
                value=float(st.session_state.get("temperature", 0.3)),
                step=0.1,
                key="settings_temperature",
                help="Lower = more deterministic, higher = more creative"
            )

            if runtime_mode == "local":
                st.session_state.rag_enabled = st.toggle(
                    T("rag_toggle"),
                    value=st.session_state.get("rag_enabled", True),
                    key="settings_rag_toggle",
                    help=T("rag_toggle_help"),
                )

                st.markdown("---")
                st.markdown(f"**{T('kb_title')}**")
                st.caption(T("kb_hint"))

                kb_source = st.text_input(
                    T("kb_source"),
                    value="user_upload",
                    key="kb_source_input",
                )
                kb_tags = st.text_input(
                    T("kb_tags"),
                    value="",
                    key="kb_tags_input",
                )
                kb_files = st.file_uploader(
                    T("kb_upload"),
                    accept_multiple_files=True,
                    type=["txt", "md", "pdf", "docx", "pptx", "xlsx", "csv", "json"],
                    key="kb_uploader",
                )
                kb_go = st.button(T("kb_upload"), key="kb_upload_btn", use_container_width=True)

                if kb_go:
                    try:
                        st.session_state.status_msg = T("kb_building")
                        with st.spinner(T("kb_building")):
                            docs_n, chunks_n = ingest_files_to_kb(
                                files=kb_files,
                                source=kb_source,
                                tags_csv=kb_tags,
                                embed_model="nomic-embed-text",
                            )
                        st.session_state.status_msg = f"{T('kb_success')}: {docs_n} docs / {chunks_n} chunks"
                        st.success(st.session_state.status_msg)
                    except Exception as e:
                        st.session_state.status_msg = f"{T('kb_fail')}: {e}"
                        st.error(st.session_state.status_msg)
            else:
                st.session_state.rag_enabled = False
                st.session_state.settings_rag_toggle = False
                st.toggle(
                    T("rag_toggle"),
                    value=False,
                    key="settings_rag_toggle",
                    help=T("rag_cloud_hint"),
                    disabled=True,
                )
                st.markdown("---")
                st.markdown(f"**{T('kb_title')}**")
                st.caption(T("kb_cloud_hint"))
        st.markdown("</div>", unsafe_allow_html=True)

    st.markdown("<div style='height:0px'></div>", unsafe_allow_html=True)
    # -------- Stage: Landing --------
    if st.session_state.stage == "landing":
        st.markdown("<div class='landing-wrap'><div class='landing-card'>", unsafe_allow_html=True)
        # Landing-only: hide any chat-input / stray input bar that may render at the top
        st.markdown(
            """
            <style>
            div[data-testid='stChatInput']{display:none !important;}
            div[data-testid='stChatInput'] *{display:none !important;}
            </style>
            """,
            unsafe_allow_html=True,
        )
        st.markdown("<div class='card'>", unsafe_allow_html=True)
        st.markdown(f"<div class='landing-q'>{T('landing_q')}</div>", unsafe_allow_html=True)
        st.markdown(f"<div class='landing-sub'>{T('landing_sub')}</div>", unsafe_allow_html=True)

        landing_files = st.session_state.get("landing_files")

        with st.form("landing_form", clear_on_submit=False):
            landing_text = st.text_area(
                "需求描述",
                key="landing_input",
                height=220,
                placeholder=T("req_placeholder"),
                label_visibility="collapsed",
            )

            row = st.columns([0.24, 0.54, 0.22], vertical_alignment="bottom")
            with row[0]:
                with st.popover(T("upload_toggle")):
                    landing_files = st.file_uploader(
                        T("upload_inline"),
                        accept_multiple_files=True,
                        type=["txt", "md", "pdf", "docx", "pptx", "xlsx", "csv", "json"],
                        key="landing_uploader",
                    )
                    st.session_state.landing_files = landing_files
            with row[2]:
                run_clicked = st.form_submit_button(T("btn_generate"), use_container_width=True)

        st.session_state.landing_files = landing_files
        process_uploaded_files(landing_files)

        # Handle form submission
        if run_clicked and not st.session_state.running:
            if get_runtime_mode() == "cloud" and not get_effective_api_key():
                st.toast(T("api_key_missing"), icon="⚠️")
            else:
                st.session_state.stage = "chat"
                st.session_state.pending_user_msg = landing_text
                st.session_state.pending_uploaded_files = landing_files
                st.session_state.chat_files = landing_files
                st.rerun()

        # Display status message
        if st.session_state.status_msg:
            st.markdown(
                f"<div class='statusline'>{st.session_state.status_msg}</div>",
                unsafe_allow_html=True
            )

        st.markdown("</div></div>", unsafe_allow_html=True)

    # -------- Stage: Chat --------
    else:
        st.markdown("<div class='chat-shell'>", unsafe_allow_html=True)

        # Chat history window (fixed-height, scrollable)
        pending_msg = (st.session_state.get("pending_user_msg") or "").strip()
        pending_files = st.session_state.get("pending_uploaded_files")
        hist = st.container(height=560)
        with hist:
            st.markdown("<div class='chat-history'>", unsafe_allow_html=True)
            for m in st.session_state.messages:
                role = m.get("role", "assistant")
                content = m.get("content", "")
                is_user = (role == "user")
                avatar = "🫧" if is_user else "✨"
                with st.chat_message("user" if is_user else "assistant", avatar=avatar):
                    st.markdown(normalize_md(content))
            if pending_msg and not st.session_state.running:
                with st.chat_message("user", avatar="🫧"):
                    st.markdown(normalize_md(pending_msg))
                st.session_state.pending_user_msg = ""
                st.session_state.pending_uploaded_files = None
                with st.chat_message("assistant", avatar="✨"):
                    run_generation(
                        user_msg=pending_msg,
                        uploaded_files=pending_files,
                        show_progress=False
                    )
                st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        if st.session_state.status_msg:
            st.markdown(
                f"<div class='statusline'>{st.session_state.status_msg}</div>",
                unsafe_allow_html=True
            )

        # Main path: upload + input + send
        uploaded_files = st.session_state.get("chat_files")
        with st.form("chat_form", clear_on_submit=True):
            input_l, input_u, input_r = st.columns([0.68, 0.16, 0.16], vertical_alignment="bottom")
            with input_l:
                chat_msg = st.text_area(
                    "输入",
                    key="chat_draft",
                    height=90,
                    placeholder=T("chat_placeholder"),
                    label_visibility="collapsed",
                )
            with input_u:
                with st.popover(T("upload_toggle")):
                    uploaded_files = st.file_uploader(
                        T("upload_inline"),
                        accept_multiple_files=True,
                        type=["txt", "md", "pdf", "docx", "pptx", "xlsx", "csv", "json"],
                        key="chat_uploader",
                    )
                    st.session_state.chat_files = uploaded_files
            with input_r:
                send_clicked = st.form_submit_button(T("btn_send"), use_container_width=True)
        st.session_state.chat_files = uploaded_files
        process_uploaded_files(uploaded_files)

        stop_clicked = False
        if st.session_state.running:
            _, stop_col = st.columns([0.82, 0.18], vertical_alignment="top")
            with stop_col:
                stop_clicked = st.button(T("btn_stop"), key="btn_stop", use_container_width=True)
        if stop_clicked and st.session_state.running:
            st.session_state.cancel = True
            st.session_state.status_msg = T("status_stopping")
            st.rerun()

        # Handle message submission
        if send_clicked and not st.session_state.running:
            if get_runtime_mode() == "cloud" and not get_effective_api_key():
                st.toast(T("api_key_missing"), icon="⚠️")
            else:
                if (chat_msg or "").strip():
                    st.session_state.pending_user_msg = chat_msg
                    st.session_state.pending_uploaded_files = st.session_state.chat_files
                    st.rerun()
                else:
                    st.toast(T("toast_empty"), icon="⚠️")

        # Secondary actions
        with st.expander(T("more_actions"), expanded=False):
            latest_assistant = ""
            for msg in reversed(st.session_state.get("messages", [])):
                if (msg.get("role") or "").strip() == "assistant" and (msg.get("content") or "").strip():
                    latest_assistant = msg.get("content") or ""
                    break

            export_text = normalize_md(latest_assistant)
            if export_text.strip():
                exp_l, exp_m = st.columns([0.5, 0.5], vertical_alignment="top")
                with exp_l:
                    st.download_button(
                        "下载 Markdown",
                        data=export_text.encode("utf-8"),
                        file_name=make_markdown_filename(),
                        mime="text/markdown",
                        use_container_width=True,
                        key="download_prd_md",
                    )
                with exp_m:
                    docx_bytes = markdown_to_docx_bytes(export_text)
                    if docx_bytes is not None:
                        st.download_button(
                            "下载 Word (.docx)",
                            data=docx_bytes,
                            file_name=make_markdown_filename().replace(".md", ".docx"),
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                            key="download_prd_docx",
                        )
                    else:
                        st.caption("安装 python-docx 后可导出 Word")
            else:
                st.caption("暂无可导出内容")

            with st.expander("RAG Chunks", expanded=False):
                last_rag = (st.session_state.get("last_rag_context") or "").strip()
                if st.session_state.get("rag_enabled", True) and last_rag:
                    st.markdown(last_rag)
                else:
                    st.caption("暂无 RAG chunks")

        # History panel
        with st.expander(T("history_panel"), expanded=False):
            tab_sessions, tab_versions = st.tabs([T("history_sessions_tab"), T("history_versions_tab")])

            with tab_sessions:
                sessions = db_list_recent_sessions(limit=20)
                if sessions:
                    labels = []
                    for s in sessions:
                        title_part = (s.get("session_title") or "").strip() or "未命名会话"
                        labels.append(f"{title_part} · {s['updated_at']}")

                    sess_l, sess_r = st.columns([0.76, 0.24], vertical_alignment="bottom")
                    with sess_l:
                        sel = st.selectbox(
                            "选择会话",
                            list(range(len(labels))),
                            format_func=lambda i: labels[i],
                            key="local_sessions_select",
                            label_visibility="collapsed",
                        )
                    with sess_r:
                        load_sess = st.button(T("history_load_session"), key="local_sessions_load", use_container_width=True)
                    if load_sess:
                        db_load_session_into_state(sessions[sel]["session_id"])
                        st.rerun()
                else:
                    st.caption("暂无本地会话")

            with tab_versions:
                history_items = st.session_state.get("prd_history", [])
                if not history_items:
                    st.caption("暂无历史记录")
                else:
                    history_labels = [
                        f"{item['title']} · {item['ts']}"
                        for item in history_items
                    ]

                    selected_index = st.selectbox(
                        "选择版本",
                        list(range(len(history_labels))),
                        format_func=lambda i: history_labels[i],
                        key="history_select",
                        label_visibility="collapsed",
                    )

                    act1, act2, act3, act4 = st.columns([0.24, 0.24, 0.24, 0.28], vertical_alignment="top")
                    with act1:
                        load_clicked = st.button(T("history_load_version"), key="history_load", use_container_width=True)
                    with act2:
                        new_clicked = st.button(T("history_new"), key="history_new", use_container_width=True)
                    with act3:
                        del_clicked = st.button(T("history_delete"), key="history_delete", use_container_width=True)
                    with act4:
                        del_all_clicked = st.button(T("history_delete_all"), key="history_delete_all", use_container_width=True)

                    if load_clicked:
                        chosen_item = history_items[selected_index]
                        st.session_state.current_prd = chosen_item["prd"]
                        st.session_state.result_md = chosen_item["prd"]
                        st.session_state.result_raw = chosen_item["prd"]
                        st.session_state.status_msg = f"{T('status_done')}: {T('history_load_version')}"
                        st.rerun()

                    if new_clicked:
                        start_new_prd_session()
                        st.rerun()

                    if del_clicked:
                        _ = st.session_state.prd_history.pop(selected_index)
                        if st.session_state.prd_history:
                            latest = st.session_state.prd_history[-1]["prd"]
                            st.session_state.current_prd = latest
                            st.session_state.result_md = latest
                            st.session_state.result_raw = latest
                        else:
                            st.session_state.current_prd = ""
                            st.session_state.result_md = ""
                            st.session_state.result_raw = ""
                        st.session_state.status_msg = f"{T('status_done')}: {T('history_delete')}"
                        st.rerun()

                    if del_all_clicked:
                        st.session_state.prd_history = []
                        st.session_state.current_prd = ""
                        st.session_state.result_md = ""
                        st.session_state.result_raw = ""
                        st.session_state.status_msg = f"{T('status_done')}: {T('history_delete_all')}"
                        st.rerun()

        st.markdown("</div>", unsafe_allow_html=True)
