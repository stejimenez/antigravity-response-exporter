#!/usr/bin/env python3
"""
Standalone Antigravity Response Exporter core module.

Parses Antigravity conversation transcripts (clean User prompts + Final Assistant
answers only), manages plugin configuration, and exports to DOCX, XLSX, PDF, PNG,
JSON, Markdown, and staged Markdown/CSV payloads for Google Docs / Google Sheets background upload.
"""

from __future__ import annotations

import contextlib
import csv
from dataclasses import dataclass
from datetime import datetime, timezone
import getpass
import html as html_lib
import ipaddress
import json
import os
from pathlib import Path
import re
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import urllib.error
import urllib.parse
import urllib.request
import uuid

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from PIL import Image, ImageChops

PLUGIN_ROOT = Path(__file__).resolve().parent.parent
CONFIG_PATH = PLUGIN_ROOT / "config.json"
AUDIT_LOG_PATH = PLUGIN_ROOT / "audit.jsonl"
JOBS_DIR = PLUGIN_ROOT / "jobs"
BRAIN_DIR = Path.home() / ".gemini" / "antigravity" / "brain"
SUMMARIES_DB = Path.home() / ".gemini" / "antigravity" / "conversation_summaries.db"
PROJECTS_DIR = Path.home() / ".gemini" / "config" / "projects"
DEFAULT_OUTPUT_DIR = Path.home() / "Downloads" / "Antigravity Exports"
CHROME_BIN = Path("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome")
NO_PROJECT_ID = "outside-of-project"
NO_PROJECT_NAME = "No Project"
_FORBIDDEN_WRITE_ROOTS = (
    Path("/System"),
    Path("/usr"),
    Path("/bin"),
    Path("/sbin"),
    Path("/etc"),
    Path("/private/etc"),
)
_MAX_AUDIT_LINES = 500
_MAX_AUDIT_BYTES = 262144

_USER_REQ_RE = re.compile(r"<USER_REQUEST>\s*(.*?)\s*</USER_REQUEST>", re.DOTALL)
_TAG_STRIP_RE = re.compile(
    r"<(?:ADDITIONAL_METADATA|USER_SETTINGS_CHANGE)>.*?</(?:ADDITIONAL_METADATA|USER_SETTINGS_CHANGE)>",
    re.DOTALL,
)
_ARTIFACT_URI_LINE_RE = re.compile(r"^Comments on artifact URI:\s*file://[^\n]+?/([^/\n]+)[ \t]*$", re.MULTILINE)
_ASK_META_LINE_RE = re.compile(r"^(?:Created At|Completed At|Duration):\s*.*$", re.MULTILINE)
_ASK_A1_RE = re.compile(r"(?m)^A1:\s*")
_GENERIC_TABLE_HEADING_RE = re.compile(r"^(?:Overview|Answer|Question)(?:\s*\([^)]*\))?$", re.IGNORECASE)
_NUMERIC_RE = re.compile(r"^-?\d+(?:\.\d+)?%?$")
_INVALID_SHEET_RE = re.compile(r"[:\\/?*\[\]]")
_INLINE_TOKEN_RE = re.compile(
    r"(`[^`]+`|\[[^\]]+\]\((?:[^()\s]|\([^()\s]*\))+\)|\*\*(?!\s).+?(?<!\s)\*\*|__(?!\s).+?(?<!\s)__|\*[^*\n]+\*|(?<!\w)_[^_\n]+_(?!\w))"
)
_LINK_TOKEN_RE = re.compile(r"^\[([^\]]+)\]\(((?:[^()\s]|\([^()\s]*\))+)\)$")
_INLINE_LINK_SCAN_RE = re.compile(r"\[([^\]]+)\]\(((?:[^()\s]|\([^()\s]*\))+)\)")
_MD_BACKSLASH_ESCAPE_RE = re.compile(r"\\([\\`*_{}\[\]()#+\-.!$%|~<>])")
_BARE_FILE_HOME_URI_RE = re.compile(
    r"\bfile://(?:/(?:Users|home)/[A-Za-z0-9._-]+/|/[A-Za-z]:/Users/[A-Za-z0-9._-]+/)",
    re.IGNORECASE,
)
_BARE_HOME_PATH_RE = re.compile(
    r"(?:(?<![A-Za-z0-9_.\-~])/(?:Users|home)/[A-Za-z0-9._-]+/|(?<![A-Za-z0-9_])(?:[A-Za-z]:\\Users\\[A-Za-z0-9._-]+\\))"
)
_EXTERNAL_URL_PREFIXES = ("http://", "https://", "mailto:")
_RECENT_EXPORTS: set[Path] = set()
_ALLOWED_OPEN_EXTENSIONS: frozenset[str] = frozenset({".docx", ".xlsx", ".pdf", ".png", ".json", ".md"})
_TURN_CACHE: dict[Path, tuple[int, int, list[QATurn]]] = {}
_MAX_TURN_CACHE = 150
_MAX_RETAINED_JOBS = 25
MAX_EXPORT_FILENAME_LEN = 55
MAX_FOOTER_FILENAME_LEN = 38


@dataclass
class QATurn:
    turn_index: int
    question: str
    answer: str
    question_time: str = ""
    answer_time: str = ""


@dataclass
class ExportMeta:
    project_name: str
    conversation_title: str
    specific_question: str = ""
    filename: str = ""
    exported_at: str = ""


def _words_preview(text: str, max_words: int = 10) -> str:
    clean = re.sub(r"\s+", " ", _strip_inline_md(text)).strip()
    if not clean:
        return ""
    words = clean.split(" ")
    if len(words) <= max_words:
        return " ".join(words)
    return " ".join(words[:max_words]) + "..."


def _format_header_text(meta: ExportMeta, max_chars: int = 105) -> str:
    proj = re.sub(r"\s+", " ", (meta.project_name or "").strip()) or NO_PROJECT_NAME
    conv = re.sub(r"\s+", " ", (meta.conversation_title or "").strip()) or "Conversation"
    spec = _words_preview(meta.specific_question, 10) if meta.specific_question else ""

    full = f"{proj} - {conv} - {spec}" if spec else f"{proj} - {conv}"
    if len(full) <= max_chars:
        return full

    overhead = len(proj) + 3 + (3 + len(spec) if spec else 0)
    avail = max_chars - overhead
    if avail >= 6:
        conv_short = conv[: avail - 3].rstrip() + "..."
    else:
        conv_short = (conv[:3].rstrip() + "...") if len(conv) > 3 else conv
    return f"{proj} - {conv_short} - {spec}" if spec else f"{proj} - {conv_short}"


def _format_footer_filename(filename: str, max_chars: int = MAX_FOOTER_FILENAME_LEN) -> str:
    """Middle-truncate a filename for single-line footers while keeping start and tail/extension."""
    name = (filename or "").strip()
    if len(name) <= max_chars or max_chars < 8:
        return name
    avail = max_chars - 3
    suffix = Path(name).suffix
    tail_len = min(max(len(suffix) + 6, 10), avail // 2)
    head_len = avail - tail_len
    head = name[:head_len].rstrip("-_ ")
    if not head:
        head = name[:head_len]
    return f"{head}...{name[-tail_len:]}"


def _slugify_title(text: str, max_len: int = 42) -> str:
    raw = re.sub(r"[^a-zA-Z0-9]+", "-", (text or "").strip()).strip("-").lower()
    if max_len <= 0:
        return ""
    return raw[:max_len].strip("-") or "response"


def _build_export_filename(
    stamp: str,
    slug_source: str,
    scope: str,
    ext: str,
    max_len: int = MAX_EXPORT_FILENAME_LEN,
) -> str:
    """Build YYYYMMDD_HHMMSS_<slug>_<scope>.<ext> capped to max_len by trimming the slug."""
    overhead = len(stamp) + 1 + 1 + len(scope) + 1 + len(ext)
    avail_slug = max(1, max_len - overhead)
    slug = _slugify_title(slug_source, max_len=avail_slug)
    if len(slug) > avail_slug:
        slug = slug[:avail_slug].strip("-") or "r"
    return f"{stamp}_{slug}_{scope}.{ext}"


def _lookup_conversation_title(conv_id: str) -> str:
    db_meta = _load_db_conversation_meta()
    row = db_meta.get(conv_id)
    if row is not None:
        return str(row.get("title") or "").strip()
    return ""


def _resolve_export_context(
    conv_id: str,
    turns: list[QATurn],
    project_name: str | None = None,
    conversation_title: str | None = None,
) -> tuple[str, str]:
    proj = (project_name or "").strip()
    if not proj:
        projects_map = load_projects()
        pid = _infer_project_from_transcript(conv_id, projects_map)
        proj = (
            NO_PROJECT_NAME
            if pid == NO_PROJECT_ID
            else str(projects_map.get(pid, {}).get("name") or f"Project {pid[:8]}")
        )

    conv = (conversation_title or "").strip() or _lookup_conversation_title(conv_id)
    if not conv:
        if turns:
            first_q = re.sub(r"\s+", " ", turns[0].question).strip()
            conv = (first_q[:62] + "...") if len(first_q) > 65 else first_q
        else:
            conv = conv_id[:8]
    return proj, conv or conv_id[:8]


def build_export_meta(
    conv_id: str,
    scope: str,
    turns: list[QATurn],
    filename: str = "",
    project_name: str | None = None,
    conversation_title: str | None = None,
    exported_at: str | None = None,
) -> ExportMeta:
    proj, conv = _resolve_export_context(conv_id, turns, project_name, conversation_title)
    spec_q = _words_preview(turns[0].question, 10) if (scope == "specific_qa" and turns) else ""
    ts = exported_at or datetime.now().strftime("%Y-%m-%d %H:%M")
    return ExportMeta(
        project_name=proj,
        conversation_title=conv,
        specific_question=spec_q,
        filename=filename,
        exported_at=ts,
    )


def _export_info_rows(meta: ExportMeta) -> list[tuple[str, str]]:
    rows = [
        ("Project", meta.project_name or NO_PROJECT_NAME),
        ("Conversation", meta.conversation_title),
    ]
    if meta.specific_question:
        rows.append(("Specific Question", meta.specific_question))
    rows.append(("File Name", meta.filename))
    rows.append(("Exported At", meta.exported_at))
    return rows


def _validate_output_dir(raw_dir: str) -> Path:
    """Resolve and enforce write boundaries, blocking plugin and system directories."""
    resolved = Path(raw_dir).expanduser().resolve()
    plugin_root = PLUGIN_ROOT.resolve()
    if resolved == plugin_root or resolved.is_relative_to(plugin_root):
        raise ValueError("Export directory cannot be inside the plugin installation directory.")
    for forbidden in _FORBIDDEN_WRITE_ROOTS:
        try:
            f_res = forbidden.resolve()
        except OSError:
            continue
        if resolved == f_res or resolved.is_relative_to(f_res):
            raise ValueError("Export directory cannot be inside a protected system directory.")
    return resolved


def _atomic_write_0600(path: Path, text: str) -> None:
    """Write text atomically with 0600 permissions using a unique same-directory temp file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.parent / f".{path.name}.{os.getpid()}.{uuid.uuid4().hex[:8]}.tmp"
    fd = os.open(tmp, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            f.write(text)
        os.chmod(tmp, 0o600)
        os.replace(tmp, path)
    except BaseException:
        with contextlib.suppress(OSError):
            tmp.unlink(missing_ok=True)
        raise


def _trim_audit_log() -> None:
    try:
        if AUDIT_LOG_PATH.stat().st_size <= _MAX_AUDIT_BYTES:
            return
        lines = AUDIT_LOG_PATH.read_text(encoding="utf-8", errors="replace").splitlines()
        kept = "\n".join(lines[-_MAX_AUDIT_LINES:]) + "\n"
        _atomic_write_0600(AUDIT_LOG_PATH, kept)
    except OSError as exc:
        sys.stderr.write(f"response-exporter audit trim error: {exc}\n")


def record_audit_event(
    *,
    tool: str,
    status: str,
    source: str,
    session_id: str,
    detail: dict[str, object] | None = None,
) -> None:
    """Append a 0600 local audit event attributing each tool call to the active OS user and session."""
    try:
        actor_user = getpass.getuser()
    except (OSError, KeyError):
        actor_user = str(os.getuid()) if hasattr(os, "getuid") else "unknown"
    entry: dict[str, object] = {
        "ts": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "session_id": session_id,
        "actor_user": actor_user,
        "actor_uid": os.getuid() if hasattr(os, "getuid") else None,
        "pid": os.getpid(),
        "ppid": os.getppid(),
        "tool": tool,
        "source": source,
        "status": status,
    }
    if detail:
        entry["detail"] = detail
    line = json.dumps(entry, ensure_ascii=True, separators=(",", ":")) + "\n"
    try:
        AUDIT_LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
        fd = os.open(AUDIT_LOG_PATH, os.O_WRONLY | os.O_CREAT | os.O_APPEND, 0o600)
        with os.fdopen(fd, "a", encoding="utf-8") as f:
            f.write(line)
        os.chmod(AUDIT_LOG_PATH, 0o600)
        _trim_audit_log()
    except OSError as exc:
        sys.stderr.write(f"response-exporter audit write error: {exc}\n")


def load_config() -> dict[str, object]:
    default = {
        "output_dir": str(DEFAULT_OUTPUT_DIR),
        "include_timestamps": False,
    }
    if not CONFIG_PATH.is_file():
        return default
    try:
        raw = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
        if isinstance(raw, dict):
            out = str(raw.get("output_dir") or "").strip()
            return {
                "output_dir": out if out else str(DEFAULT_OUTPUT_DIR),
                "include_timestamps": bool(raw.get("include_timestamps", False)),
            }
    except (OSError, json.JSONDecodeError, TypeError, ValueError) as exc:
        sys.stderr.write(f"response-exporter config load error: {exc}\n")
    return default


def save_config(output_dir: str | None = None, include_timestamps: bool | None = None) -> dict[str, object]:
    cfg = load_config()
    if output_dir is not None:
        raw_out = output_dir.strip()
        if raw_out:
            _validate_output_dir(raw_out)
            cleaned = str(Path(raw_out).expanduser())
        else:
            cleaned = str(DEFAULT_OUTPUT_DIR)
        cfg["output_dir"] = cleaned
    if include_timestamps is not None:
        cfg["include_timestamps"] = bool(include_timestamps)

    _atomic_write_0600(CONFIG_PATH, json.dumps(cfg, indent=2))
    return cfg


def _clean_user_text(raw: str) -> str:
    if not raw:
        return ""
    m = _USER_REQ_RE.search(raw)
    req_text = m.group(1).strip() if m else ""
    outside = _USER_REQ_RE.sub("", raw) if m else raw
    outside = _TAG_STRIP_RE.sub("", outside)
    outside = _ARTIFACT_URI_LINE_RE.sub(r"Artifact: \1", outside).strip()
    if req_text and outside:
        return f"{outside}\n\n{req_text}"
    return req_text or outside


def _format_ask_question_suffix(tool_calls: object, existing_content: str) -> str:
    """Format ask_question tool prompts so interactive Q&A context is preserved in exports."""
    if not isinstance(tool_calls, list):
        return ""
    questions: list[str] = []
    for tc in tool_calls:
        if not isinstance(tc, dict) or tc.get("name") != "ask_question":
            continue
        args = tc.get("args")
        if not isinstance(args, dict):
            continue
        raw_qs = args.get("questions")
        if isinstance(raw_qs, str):
            try:
                raw_qs = json.loads(raw_qs)
            except json.JSONDecodeError:
                raw_qs = []
        if not isinstance(raw_qs, list):
            continue
        for item in raw_qs:
            if isinstance(item, dict):
                q_text = str(item.get("question") or "").strip()
                if q_text and q_text not in existing_content:
                    questions.append(q_text)
    if not questions:
        return ""
    if len(questions) == 1:
        return f"**Question:** {questions[0]}"
    numbered = "\n".join(f"{idx}. {q}" for idx, q in enumerate(questions, start=1))
    return f"**Questions:**\n{numbered}"


def _extract_ask_question_answer(raw: str) -> str:
    """Extract user reply text from an ask_question GENERIC tool result."""
    if not raw or not _ASK_A1_RE.search(raw):
        return ""
    body = _ASK_META_LINE_RE.sub("", raw).strip()
    if not body:
        return ""
    if re.search(r"(?m)^A2:\s*", body):
        return body
    return re.sub(r"^A1:\s*", "", body).strip()


def _format_iso_short(ts: str) -> str:
    if not ts:
        return ""
    try:
        dt = datetime.fromisoformat(ts.replace("Z", "+00:00")).astimezone()
        return dt.strftime("%Y-%m-%d %H:%M")
    except (ValueError, TypeError):
        return ts[:16]


def _transcript_path(conv_id: str) -> Path | None:
    if not conv_id or "/" in conv_id or "\\" in conv_id or ".." in conv_id:
        return None
    logs_dir = BRAIN_DIR / conv_id / ".system_generated" / "logs"
    full_p = logs_dir / "transcript_full.jsonl"
    if full_p.is_file():
        return full_p
    compact_p = logs_dir / "transcript.jsonl"
    if compact_p.is_file():
        return compact_p
    return None


def parse_conversation_turns(conv_id: str) -> list[QATurn]:
    path = _transcript_path(conv_id)
    if path is None:
        return []
    try:
        st = path.stat()
    except OSError:
        return []
    cached = _TURN_CACHE.get(path)
    if cached is not None and cached[0] == st.st_mtime_ns and cached[1] == st.st_size:
        return list(cached[2])

    turns: list[QATurn] = []
    cur_q: str | None = None
    cur_q_time = ""
    cur_a = ""
    cur_a_time = ""
    awaiting_ask_answer = False

    def _flush_turn() -> None:
        nonlocal cur_q, cur_q_time, cur_a, cur_a_time
        if cur_q is not None and cur_a:
            turns.append(
                QATurn(
                    turn_index=len(turns) + 1,
                    question=cur_q,
                    answer=cur_a,
                    question_time=cur_q_time,
                    answer_time=cur_a_time,
                )
            )
        cur_q = None
        cur_q_time = ""
        cur_a = ""
        cur_a_time = ""

    try:
        with path.open("r", encoding="utf-8", errors="replace") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                try:
                    obj = json.loads(line)
                except json.JSONDecodeError:
                    continue
                step_type = obj.get("type")
                if step_type == "USER_INPUT":
                    _flush_turn()
                    awaiting_ask_answer = False
                    cleaned_q = _clean_user_text(str(obj.get("content") or ""))
                    if cleaned_q:
                        cur_q = cleaned_q
                        cur_q_time = _format_iso_short(str(obj.get("created_at") or ""))
                elif step_type == "PLANNER_RESPONSE" and cur_q is not None:
                    content = str(obj.get("content") or "").strip()
                    tool_calls = obj.get("tool_calls") or []
                    has_tools = bool(tool_calls)
                    has_ask = isinstance(tool_calls, list) and any(
                        isinstance(tc, dict) and tc.get("name") == "ask_question" for tc in tool_calls
                    )
                    if has_ask:
                        suffix = _format_ask_question_suffix(tool_calls, content)
                        combined = "\n\n".join(part for part in (content, suffix) if part).strip()
                        if combined:
                            cur_a = combined
                            cur_a_time = _format_iso_short(str(obj.get("created_at") or ""))
                        awaiting_ask_answer = True
                    else:
                        awaiting_ask_answer = False
                        if content and (not has_tools or not cur_a):
                            cur_a = content
                            cur_a_time = _format_iso_short(str(obj.get("created_at") or ""))
                elif step_type == "GENERIC" and awaiting_ask_answer:
                    user_reply = _extract_ask_question_answer(str(obj.get("content") or ""))
                    if user_reply:
                        _flush_turn()
                        awaiting_ask_answer = False
                        cur_q = user_reply
                        cur_q_time = _format_iso_short(str(obj.get("created_at") or ""))
    except OSError:
        return []

    _flush_turn()
    if len(_TURN_CACHE) >= _MAX_TURN_CACHE:
        _TURN_CACHE.pop(next(iter(_TURN_CACHE)))
    _TURN_CACHE[path] = (st.st_mtime_ns, st.st_size, turns)
    return list(turns)


def _parse_iso_epoch(ts: str) -> float | None:
    if not ts:
        return None
    try:
        return datetime.fromisoformat(ts.replace("Z", "+00:00")).timestamp()
    except (ValueError, TypeError):
        return None


def load_projects() -> dict[str, dict[str, object]]:
    """Load Antigravity project metadata from ~/.gemini/config/projects/*.json."""
    projects: dict[str, dict[str, object]] = {}
    if not PROJECTS_DIR.is_dir():
        return projects
    for path in PROJECTS_DIR.glob("*.json"):
        try:
            raw = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            continue
        if not isinstance(raw, dict):
            continue
        pid = str(raw.get("id") or path.stem).strip()
        if not pid:
            continue
        folder_paths: list[str] = []
        resources = (raw.get("projectResources") or {}).get("resources") or []
        if isinstance(resources, list):
            for item in resources:
                if not isinstance(item, dict):
                    continue
                uris: list[str] = []
                top_uri = str(item.get("folderUri") or "").strip()
                if top_uri:
                    uris.append(top_uri)
                for val in item.values():
                    if isinstance(val, dict):
                        nested_uri = str(val.get("folderUri") or "").strip()
                        if nested_uri:
                            uris.append(nested_uri)
                for uri in uris:
                    if uri.startswith("file://"):
                        decoded = urllib.parse.unquote(urllib.parse.urlparse(uri).path)
                        if decoded and decoded not in folder_paths:
                            folder_paths.append(decoded)
        name = str(raw.get("name") or "").strip()
        if not name and folder_paths:
            name = Path(folder_paths[0]).name
        projects[pid] = {
            "project_id": pid,
            "name": name or f"Project {pid[:8]}",
            "folder_paths": folder_paths,
        }
    return projects


def _validate_loopback_address(raw_addr: str) -> str | None:
    """Allow only local loopback host:port addresses so CSRF tokens never leave the machine."""
    addr = (raw_addr or "").strip()
    if not addr or any(ch in addr for ch in ("/", "?", "#", "@", "\\", " ", "\t", "\r", "\n")):
        return None
    try:
        parsed = urllib.parse.urlsplit(f"http://{addr}")
    except ValueError:
        return None
    if parsed.path or parsed.query or parsed.fragment or parsed.username or parsed.password:
        return None
    host = (parsed.hostname or "").strip().lower()
    try:
        port = parsed.port
    except ValueError:
        return None
    if not host or port is None or not (1 <= port <= 65535):
        return None
    if host == "localhost":
        return f"localhost:{port}"
    try:
        ip = ipaddress.ip_address(host)
    except ValueError:
        return None
    if not ip.is_loopback:
        return None
    return f"[{ip}]:{port}" if ip.version == 6 else f"{ip}:{port}"


def _fetch_ls_conversations(limit: int = 100) -> list[dict[str, object]] | None:
    """Query Antigravity's local ConversationService for non-archived conversations."""
    ls_addr = _validate_loopback_address(os.environ.get("ANTIGRAVITY_LS_ADDRESS", ""))
    csrf = os.environ.get("ANTIGRAVITY_CSRF_TOKEN", "").strip()
    if not ls_addr or not csrf:
        return None
    url = f"http://{ls_addr}/product.v1.ConversationService/ListConversations"
    body = json.dumps({"pageSize": max(1, min(limit, 100)), "includeArchived": False}).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=body,
        headers={
            "Content-Type": "application/json",
            "Connect-Protocol-Version": "1",
            "x-antigravity-csrf-token": csrf,
        },
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=4) as resp:
            payload = json.loads(resp.read().decode("utf-8"))
        convs = payload.get("conversations")
        return convs if isinstance(convs, list) else []
    except (urllib.error.URLError, TimeoutError, OSError, json.JSONDecodeError, ValueError):
        return None


def _load_db_conversation_meta() -> dict[str, dict[str, object]]:
    """Read authoritative project_id, title, parent, and mtime from Antigravity's local SQLite DB."""
    if not SUMMARIES_DB.is_file():
        return {}
    con: sqlite3.Connection | None = None
    try:
        db_uri = f"{SUMMARIES_DB.resolve().as_uri()}?mode=ro"
        con = sqlite3.connect(db_uri, uri=True, timeout=2.0)
        archived_ids: set[str] = set()
        try:
            for (cid,) in con.execute(
                "SELECT DISTINCT conversation_id FROM conversations_fts WHERE archived != 0"
            ):
                if cid:
                    archived_ids.add(str(cid))
        except sqlite3.Error:
            pass

        meta: dict[str, dict[str, object]] = {}
        for cid, title, project_id, parent_id, last_mod in con.execute(
            "SELECT conversation_id, title, project_id, parent_conversation_id, last_modified_time "
            "FROM conversation_summaries"
        ):
            cid_str = str(cid or "").strip()
            if not cid_str:
                continue
            meta[cid_str] = {
                "title": str(title or "").strip(),
                "project_id": str(project_id or "").strip() or NO_PROJECT_ID,
                "parent_conversation_id": str(parent_id or "").strip(),
                "archived": cid_str in archived_ids,
                "mtime": _parse_iso_epoch(str(last_mod or "")),
            }
        return meta
    except (sqlite3.Error, OSError):
        return {}
    finally:
        if con is not None:
            try:
                con.close()
            except sqlite3.Error as exc:
                sys.stderr.write(f"response-exporter sqlite close error: {exc}\n")


def _infer_project_from_transcript(conv_id: str, projects_map: dict[str, dict[str, object]]) -> str:
    """Best-effort disk fallback matching project folder paths inside the transcript."""
    tp = _transcript_path(conv_id)
    if tp is None or not projects_map:
        return NO_PROJECT_ID
    try:
        with tp.open("r", encoding="utf-8", errors="replace") as f:
            sample = f.read(131072)
    except OSError:
        return NO_PROJECT_ID

    candidates: list[tuple[int, str]] = []
    for pid, meta in projects_map.items():
        for folder in meta.get("folder_paths") or []:
            folder_str = str(folder)
            if folder_str and folder_str in sample:
                candidates.append((len(folder_str), pid))
    if not candidates:
        return NO_PROJECT_ID
    candidates.sort(key=lambda x: x[0], reverse=True)
    return candidates[0][1]


def _build_conversation_entry(
    conv_id: str,
    turns: list[QATurn],
    mtime: float,
    project_id: str,
    project_name: str,
    api_title: str = "",
) -> dict[str, object]:
    clean_api_title = re.sub(r"\s+", " ", api_title).strip()
    if clean_api_title:
        title = (clean_api_title[:62] + "...") if len(clean_api_title) > 65 else clean_api_title
    else:
        first_q = re.sub(r"\s+", " ", turns[0].question).strip()
        title = (first_q[:62] + "...") if len(first_q) > 65 else first_q
    dt_label = datetime.fromtimestamp(mtime).strftime("%b %d %H:%M")
    turn_previews = [
        {
            "turn_index": t.turn_index,
            "question_preview": (re.sub(r"\s+", " ", t.question)[:75] + "...")
            if len(re.sub(r"\s+", " ", t.question)) > 78
            else re.sub(r"\s+", " ", t.question),
            "answer_chars": len(t.answer),
            "question_time": t.question_time,
            "answer_time": t.answer_time,
        }
        for t in turns
    ]
    return {
        "conversation_id": conv_id,
        "project_id": project_id,
        "project_name": project_name,
        "title": title or conv_id[:8],
        "updated_at": mtime,
        "updated_label": dt_label,
        "turn_count": len(turns),
        "turns": turn_previews,
    }


def list_projects_with_conversations(
    limit: int = 100,
) -> tuple[list[dict[str, object]], list[dict[str, object]]]:
    """Return (projects_sorted_by_latest_response, flat_conversations_sorted_by_latest_response)."""
    projects_map = load_projects()
    ls_convs = _fetch_ls_conversations(limit=limit)
    entries: list[dict[str, object]] = []

    if ls_convs is not None:
        for item in ls_convs:
            if not isinstance(item, dict):
                continue
            conv_id = str(item.get("id") or "").strip()
            tp = _transcript_path(conv_id)
            if tp is None:
                continue
            turns = parse_conversation_turns(conv_id)
            if not turns:
                continue
            try:
                file_mtime = tp.stat().st_mtime
            except OSError:
                file_mtime = 0.0
            state = item.get("state") or {}
            api_epoch = _parse_iso_epoch(str(state.get("updateTime") or ""))
            mtime = api_epoch if api_epoch is not None else file_mtime
            meta = item.get("metadata") or {}
            proj_id = str(meta.get("projectId") or "").strip() or NO_PROJECT_ID
            if proj_id == NO_PROJECT_ID:
                proj_name = NO_PROJECT_NAME
            elif proj_id in projects_map:
                proj_name = str(projects_map[proj_id]["name"])
            else:
                proj_name = f"Project {proj_id[:8]}"
            ann = item.get("annotations") or {}
            api_title = str(ann.get("title") or "").strip()
            entries.append(_build_conversation_entry(conv_id, turns, mtime, proj_id, proj_name, api_title=api_title))
    elif BRAIN_DIR.is_dir():
        db_meta = _load_db_conversation_meta()
        candidates: list[tuple[float, str]] = []
        for child in BRAIN_DIR.iterdir():
            if not child.is_dir():
                continue
            tp = _transcript_path(child.name)
            if tp is None:
                continue
            try:
                file_mtime = tp.stat().st_mtime
            except OSError:
                continue
            row_meta = db_meta.get(child.name)
            if row_meta is not None:
                if row_meta.get("parent_conversation_id") or row_meta.get("archived"):
                    continue
                db_mtime = row_meta.get("mtime")
                mtime = float(db_mtime) if isinstance(db_mtime, (int, float)) else file_mtime
            else:
                mtime = file_mtime
            candidates.append((mtime, child.name))
        candidates.sort(key=lambda x: x[0], reverse=True)
        for mtime, conv_id in candidates:
            if len(entries) >= limit:
                break
            turns = parse_conversation_turns(conv_id)
            if not turns:
                continue
            row_meta = db_meta.get(conv_id)
            if row_meta is not None:
                proj_id = str(row_meta.get("project_id") or "").strip() or NO_PROJECT_ID
                api_title = str(row_meta.get("title") or "").strip()
            else:
                proj_id = _infer_project_from_transcript(conv_id, projects_map)
                api_title = ""
            proj_name = (
                NO_PROJECT_NAME
                if proj_id == NO_PROJECT_ID
                else str(projects_map.get(proj_id, {}).get("name") or f"Project {proj_id[:8]}")
            )
            entries.append(_build_conversation_entry(conv_id, turns, mtime, proj_id, proj_name, api_title=api_title))

    entries.sort(key=lambda c: float(c["updated_at"]), reverse=True)

    grouped: dict[str, dict[str, object]] = {}
    for entry in entries:
        pid = str(entry["project_id"])
        if pid not in grouped:
            grouped[pid] = {
                "project_id": pid,
                "name": str(entry["project_name"]),
                "latest_updated": float(entry["updated_at"]),
                "conversations": [],
            }
        grouped[pid]["conversations"].append(entry)
        if float(entry["updated_at"]) > float(grouped[pid]["latest_updated"]):
            grouped[pid]["latest_updated"] = float(entry["updated_at"])

    projects_list = sorted(grouped.values(), key=lambda p: float(p["latest_updated"]), reverse=True)
    for proj in projects_list:
        proj["conversation_count"] = len(proj["conversations"])
        proj.pop("latest_updated", None)

    for entry in entries:
        entry.pop("updated_at", None)

    return projects_list, entries


def build_scoped_markdown(
    conv_id: str,
    scope: str,
    turn_index: int | None = None,
    include_timestamps: bool = False,
    conversation_title: str | None = None,
) -> tuple[str, str, list[QATurn]]:
    """Return (title_slug, markdown_text, selected_turns)."""
    turns = parse_conversation_turns(conv_id)
    if not turns:
        raise ValueError("No completed Q&A turns found in this conversation.")

    scope = (scope or "last_answer").strip().lower()
    if scope == "full_conversation":
        selected = turns
        title_base = turns[0].question
    elif scope == "specific_qa":
        idx = int(turn_index or len(turns))
        matches = [t for t in turns if t.turn_index == idx]
        if not matches:
            raise ValueError(f"Turn #{idx} not found (conversation has {len(turns)} turns).")
        selected = matches
        title_base = matches[0].question
    elif scope == "last_qa":
        selected = [turns[-1]]
        title_base = turns[-1].question
    elif scope == "last_answer":
        selected = [turns[-1]]
        title_base = turns[-1].question
    else:
        raise ValueError(f"Unknown scope: {scope}")

    if scope == "last_answer":
        t = selected[0]
        header = f"<!-- Exported Answer ({t.answer_time}) -->\n\n" if (include_timestamps and t.answer_time) else ""
        md = header + t.answer.strip()
    else:
        parts: list[str] = []
        for t in selected:
            q_ts = f" ({t.question_time})" if (include_timestamps and t.question_time) else ""
            a_ts = f" ({t.answer_time})" if (include_timestamps and t.answer_time) else ""
            if len(selected) > 1:
                parts.append(f"## Turn {t.turn_index}")
            parts.append(f"### Question{q_ts}\n\n{t.question.strip()}")
            parts.append(f"### Answer{a_ts}\n\n{t.answer.strip()}")
            if len(selected) > 1:
                parts.append("---")
        md = "\n\n".join(parts).strip()

    preferred_title = (conversation_title or "").strip()
    slug = _slugify_title(preferred_title or title_base, max_len=42)
    return slug, md, selected


# ---------------------------------------------------------------------------
# Markdown block parser (shared by DOCX, XLSX, HTML/PDF/PNG)
# ---------------------------------------------------------------------------

def _is_table_sep(line: str) -> bool:
    s = line.strip().strip("|")
    if not s or "-" not in s:
        return False
    cells = [c.strip() for c in s.split("|")]
    return all(bool(re.fullmatch(r":?-{3,}:?", c)) for c in cells if c or len(cells) > 1)


def _split_pipe_row(line: str) -> list[str]:
    s = line.strip()
    if s.startswith("|"):
        s = s[1:]
    if s.endswith("|"):
        s = s[:-1]
    return [c.strip() for c in s.split("|")]


def parse_markdown_blocks(md: str) -> list[dict[str, object]]:
    blocks: list[dict[str, object]] = []
    lines = md.splitlines()
    i = 0
    n = len(lines)

    while i < n:
        line = lines[i]
        stripped = line.strip()

        if not stripped or stripped.startswith("<!--"):
            i += 1
            continue

        # Fenced code block
        if stripped.startswith("```"):
            lang = stripped[3:].strip()
            code_lines: list[str] = []
            i += 1
            while i < n and not lines[i].strip().startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < n:
                i += 1
            blocks.append({"type": "code", "lang": lang, "text": "\n".join(code_lines)})
            continue

        # Horizontal rule
        if re.fullmatch(r"[-*_]{3,}", stripped):
            blocks.append({"type": "hr"})
            i += 1
            continue

        # Heading
        hm = re.match(r"^(#{1,6})\s+(.*)$", stripped)
        if hm:
            blocks.append({"type": "heading", "level": len(hm.group(1)), "text": hm.group(2).strip()})
            i += 1
            continue

        # Pipe table
        if "|" in stripped and i + 1 < n and _is_table_sep(lines[i + 1]):
            headers = _split_pipe_row(stripped)
            i += 2
            rows: list[list[str]] = []
            while i < n and "|" in lines[i] and lines[i].strip():
                row = _split_pipe_row(lines[i])
                if len(row) < len(headers):
                    row.extend([""] * (len(headers) - len(row)))
                rows.append(row[: len(headers)])
                i += 1
            blocks.append({"type": "table", "headers": headers, "rows": rows})
            continue

        # Blockquote
        if stripped.startswith(">"):
            q_lines: list[str] = []
            while i < n and lines[i].strip().startswith(">"):
                q_lines.append(re.sub(r"^>\s?", "", lines[i].strip()))
                i += 1
            blocks.append({"type": "quote", "text": "\n".join(q_lines)})
            continue

        # Unordered list
        if re.match(r"^[-*+]\s+", stripped):
            items: list[str] = []
            while i < n and re.match(r"^\s*[-*+]\s+", lines[i]):
                items.append(re.sub(r"^\s*[-*+]\s+", "", lines[i]).strip())
                i += 1
            blocks.append({"type": "ul", "items": items})
            continue

        # Ordered list
        if re.match(r"^\d+\.\s+", stripped):
            items = []
            while i < n and re.match(r"^\s*\d+\.\s+", lines[i]):
                items.append(re.sub(r"^\s*\d+\.\s+", "", lines[i]).strip())
                i += 1
            blocks.append({"type": "ol", "items": items})
            continue

        # Paragraph
        p_lines = [stripped]
        i += 1
        while i < n:
            nxt = lines[i].strip()
            if (
                not nxt
                or nxt.startswith("```")
                or nxt.startswith("#")
                or nxt.startswith(">")
                or re.fullmatch(r"[-*_]{3,}", nxt)
                or re.match(r"^[-*+]\s+", nxt)
                or re.match(r"^\d+\.\s+", nxt)
                or ("|" in nxt and i + 1 < n and _is_table_sep(lines[i + 1]))
            ):
                break
            p_lines.append(nxt)
            i += 1
        blocks.append({"type": "paragraph", "text": " ".join(p_lines)})

    return blocks


def _is_external_export_url(url: str) -> bool:
    return (url or "").strip().lower().startswith(_EXTERNAL_URL_PREFIXES)


def _scrub_local_home_paths(text: str) -> str:
    """Redact local user home directory prefixes in non-code prose to ~/ while leaving URLs untouched."""
    if not text:
        return text
    out = _BARE_FILE_HOME_URI_RE.sub("~/", text)
    out = re.sub(r"\bfile:///", "/", out, flags=re.IGNORECASE)
    return _BARE_HOME_PATH_RE.sub("~/", out)


def _sanitize_prose_segment(text: str) -> str:
    """Unescape CommonMark backslash escapes (such as '\\$') and scrub local home prefixes in prose."""
    if not text:
        return text
    unescaped = _MD_BACKSLASH_ESCAPE_RE.sub(r"\1", text)
    return _scrub_local_home_paths(unescaped)


def _sanitize_markdown_document(md: str) -> str:
    """Clean KaTeX '\\$' escapes, local file:///conversation:// links, and bare home paths outside code blocks."""
    out_lines: list[str] = []
    in_fence = False
    for line in md.splitlines():
        stripped = line.strip()
        if stripped.startswith("```") or stripped.startswith("~~~"):
            in_fence = not in_fence
            out_lines.append(line)
            continue
        if in_fence:
            out_lines.append(line)
            continue
        segments = re.split(r"(`[^`]+`)", line)
        cleaned_Parts: list[str] = []
        for seg in segments:
            if seg.startswith("`") and seg.endswith("`") and len(seg) >= 2:
                cleaned_Parts.append(seg)
                continue

            def _replace_md_link(m: re.Match[str]) -> str:
                lbl, url = m.group(1), m.group(2).strip()
                clean_lbl = _scrub_local_home_paths(lbl.replace(r"\$", "$"))
                if _is_external_export_url(url):
                    return f"[{clean_lbl}]({url})"
                return clean_lbl

            s = _INLINE_LINK_SCAN_RE.sub(_replace_md_link, seg)
            s = _scrub_local_home_paths(s.replace(r"\$", "$"))
            cleaned_Parts.append(s)
        out_lines.append("".join(cleaned_Parts))
    return "\n".join(out_lines)


def _strip_inline_md(text: str) -> str:
    parts: list[str] = []
    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            parts.append(_sanitize_prose_segment(text[pos : m.start()]))
        tok = m.group(0)
        if tok.startswith("`") and tok.endswith("`"):
            parts.append(tok[1:-1])
        elif (tok.startswith("**") and tok.endswith("**")) or (tok.startswith("__") and tok.endswith("__")):
            parts.append(_strip_inline_md(tok[2:-2]))
        elif (tok.startswith("*") and tok.endswith("*")) or (tok.startswith("_") and tok.endswith("_")):
            parts.append(_strip_inline_md(tok[1:-1]))
        elif tok.startswith("["):
            lm = _LINK_TOKEN_RE.match(tok)
            if lm:
                label, url = lm.group(1), lm.group(2).strip()
                clean_label = _strip_inline_md(label)
                if _is_external_export_url(url):
                    parts.append(f"{clean_label} ({url})")
                else:
                    parts.append(clean_label)
            else:
                parts.append(_sanitize_prose_segment(tok))
        pos = m.end()
    if pos < len(text):
        parts.append(_sanitize_prose_segment(text[pos:]))
    return "".join(parts).strip()


def _inline_md_to_html(text: str) -> str:
    parts: list[str] = []
    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            parts.append(html_lib.escape(_sanitize_prose_segment(text[pos : m.start()])))
        tok = m.group(0)
        if tok.startswith("`") and tok.endswith("`"):
            parts.append(f"<code>{html_lib.escape(tok[1:-1])}</code>")
        elif (tok.startswith("**") and tok.endswith("**")) or (tok.startswith("__") and tok.endswith("__")):
            parts.append(f"<strong>{_inline_md_to_html(tok[2:-2])}</strong>")
        elif (tok.startswith("*") and tok.endswith("*")) or (tok.startswith("_") and tok.endswith("_")):
            parts.append(f"<em>{_inline_md_to_html(tok[1:-1])}</em>")
        elif tok.startswith("["):
            lm = _LINK_TOKEN_RE.match(tok)
            if lm:
                label, url = lm.group(1), lm.group(2).strip()
                if _is_external_export_url(url):
                    parts.append(f'<a href="{html_lib.escape(url)}">{_inline_md_to_html(label)}</a>')
                else:
                    parts.append(_inline_md_to_html(label))
            else:
                parts.append(html_lib.escape(_sanitize_prose_segment(tok)))
        pos = m.end()
    if pos < len(text):
        parts.append(html_lib.escape(_sanitize_prose_segment(text[pos:])))
    return "".join(parts)


# ---------------------------------------------------------------------------
# Exporters: DOCX, XLSX, HTML -> PDF / PNG
# ---------------------------------------------------------------------------

def _add_inline_runs(paragraph, text: str, *, bold: bool = False, italic: bool = False) -> None:
    pos = 0
    for m in _INLINE_TOKEN_RE.finditer(text):
        if m.start() > pos:
            r_txt = paragraph.add_run(_sanitize_prose_segment(text[pos : m.start()]))
            if bold:
                r_txt.bold = True
            if italic:
                r_txt.italic = True
        tok = m.group(0)
        if tok.startswith("`") and tok.endswith("`"):
            run = paragraph.add_run(tok[1:-1])
            run.font.name = "Menlo"
            run.font.size = Pt(9.5)
            run.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
            if bold:
                run.bold = True
            if italic:
                run.italic = True
        elif (tok.startswith("**") and tok.endswith("**")) or (tok.startswith("__") and tok.endswith("__")):
            _add_inline_runs(paragraph, tok[2:-2], bold=True, italic=italic)
        elif (tok.startswith("*") and tok.endswith("*")) or (tok.startswith("_") and tok.endswith("_")):
            _add_inline_runs(paragraph, tok[1:-1], bold=bold, italic=True)
        elif tok.startswith("["):
            lm = _LINK_TOKEN_RE.match(tok)
            if lm:
                label, url = lm.group(1), lm.group(2).strip()
                if _is_external_export_url(url):
                    run = paragraph.add_run(f"{_strip_inline_md(label)} ({url})")
                    run.font.color.rgb = RGBColor(0x1D, 0x4E, 0xD8)
                    if bold:
                        run.bold = True
                    if italic:
                        run.italic = True
                else:
                    _add_inline_runs(paragraph, label, bold=bold, italic=italic)
            else:
                r_raw = paragraph.add_run(_sanitize_prose_segment(tok))
                if bold:
                    r_raw.bold = True
                if italic:
                    r_raw.italic = True
        pos = m.end()
    if pos < len(text):
        r_tail = paragraph.add_run(_sanitize_prose_segment(text[pos:]))
        if bold:
            r_tail.bold = True
        if italic:
            r_tail.italic = True


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        '<w:left w:val="none"/><w:right w:val="none"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _set_paragraph_border(paragraph, side: str, color: str = "CBD5E1", sz: str = "4") -> None:
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    edge = OxmlElement(f"w:{side}")
    edge.set(qn("w:val"), "single")
    edge.set(qn("w:sz"), sz)
    edge.set(qn("w:space"), "4")
    edge.set(qn("w:color"), color)
    pBdr.append(edge)
    pPr.append(pBdr)


def _add_docx_field(paragraph, instr: str) -> None:
    for fld_type in ("begin", None, "separate", "end"):
        run = paragraph.add_run()
        run.font.name = "Calibri"
        run.font.size = Pt(8.5)
        run.font.color.rgb = RGBColor(0x64, 0x74, 0x8B)
        if fld_type is None:
            el = OxmlElement("w:instrText")
            el.set(qn("xml:space"), "preserve")
            el.text = f" {instr} "
            run._r.append(el)
        else:
            el = OxmlElement("w:fldChar")
            el.set(qn("w:fldCharType"), fld_type)
            run._r.append(el)


def _apply_docx_header_footer(section, meta: ExportMeta) -> None:
    section.header_distance = Inches(0.35)
    section.footer_distance = Inches(0.35)
    muted = RGBColor(0x64, 0x74, 0x8B)
    content_width = section.page_width - section.left_margin - section.right_margin

    hdr_p = section.header.paragraphs[0]
    hdr_p.paragraph_format.space_before = Pt(0)
    hdr_p.paragraph_format.space_after = Pt(4)
    hdr_run = hdr_p.add_run(_format_header_text(meta))
    hdr_run.font.name = "Calibri"
    hdr_run.font.size = Pt(8.5)
    hdr_run.font.color.rgb = muted
    _set_paragraph_border(hdr_p, "bottom")

    # Remove the empty default footer paragraph gap and use a 3-column table for exact L/C/R alignment + top rule
    empty_ftr_p = section.footer.paragraphs[0]
    empty_ftr_p.paragraph_format.space_before = Pt(0)
    empty_ftr_p.paragraph_format.space_after = Pt(0)
    empty_ftr_p.paragraph_format.line_spacing = Pt(1)

    ftr_tbl = section.footer.add_table(rows=1, cols=3, width=content_width)
    ftr_tbl.autofit = False
    total_twips = int(round(content_width / 635))
    col_twips = (int(total_twips * 0.50), int(total_twips * 0.28), total_twips - int(total_twips * 0.50) - int(total_twips * 0.28))

    tbl_pr = ftr_tbl._tbl.tblPr
    for existing in tbl_pr.findall(qn("w:tblW")):
        tbl_pr.remove(existing)
    tbl_pr.append(parse_xml(f'<w:tblW {nsdecls("w")} w:w="{total_twips}" w:type="dxa"/>'))
    tbl_pr.append(parse_xml(f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>'))
    tbl_borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/>'
        '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(tbl_borders)

    tbl_grid = ftr_tbl._tbl.tblGrid
    if tbl_grid is not None:
        for grid_col, tw in zip(tbl_grid.findall(qn("w:gridCol")), col_twips):
            grid_col.set(qn("w:w"), str(tw))

    aligns = (WD_ALIGN_PARAGRAPH.LEFT, WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.RIGHT)
    cells = [ftr_tbl.cell(0, idx) for idx in range(3)]
    for cell, tw, align in zip(cells, col_twips, aligns):
        tc_pr = cell._tc.get_or_add_tcPr()
        for existing in tc_pr.findall(qn("w:tcW")):
            tc_pr.remove(existing)
        tc_pr.append(parse_xml(f'<w:tcW {nsdecls("w")} w:w="{tw}" w:type="dxa"/>'))
        p = cell.paragraphs[0]
        p.alignment = align
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(0)

    r_left = cells[0].paragraphs[0].add_run(_format_footer_filename(meta.filename))
    r_left.font.name = "Calibri"
    r_left.font.size = Pt(8.5)
    r_left.font.color.rgb = muted

    r_mid = cells[1].paragraphs[0].add_run(meta.exported_at)
    r_mid.font.name = "Calibri"
    r_mid.font.size = Pt(8.5)
    r_mid.font.color.rgb = muted

    p_right = cells[2].paragraphs[0]
    r_pg = p_right.add_run("Page ")
    r_pg.font.name = "Calibri"
    r_pg.font.size = Pt(8.5)
    r_pg.font.color.rgb = muted
    _add_docx_field(p_right, "PAGE")
    r_of = p_right.add_run(" of ")
    r_of.font.name = "Calibri"
    r_of.font.size = Pt(8.5)
    r_of.font.color.rgb = muted
    _add_docx_field(p_right, "NUMPAGES")


def export_docx(md: str, dest: Path, meta: ExportMeta | None = None) -> Path:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.85 if meta else 0.75)
        section.bottom_margin = Inches(0.85 if meta else 0.75)
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        if meta is not None:
            _apply_docx_header_footer(section, meta)

    normal_style = doc.styles["Normal"]
    normal_style.font.name = "Calibri"
    normal_style.font.size = Pt(10.5)
    normal_style.font.color.rgb = RGBColor(0x1F, 0x29, 0x37)

    blocks = parse_markdown_blocks(md)
    for b in blocks:
        btype = b["type"]
        if btype == "heading":
            lvl = min(int(b["level"]), 4)
            h = doc.add_heading("", level=lvl)
            _add_inline_runs(h, str(b["text"]))
        elif btype == "paragraph":
            p = doc.add_paragraph()
            p.paragraph_format.space_after = Pt(6)
            _add_inline_runs(p, str(b["text"]))
        elif btype == "ul":
            for item in b["items"]:
                p = doc.add_paragraph(style="List Bullet")
                p.paragraph_format.space_after = Pt(2)
                _add_inline_runs(p, str(item))
        elif btype == "ol":
            for item in b["items"]:
                p = doc.add_paragraph(style="List Number")
                p.paragraph_format.space_after = Pt(2)
                _add_inline_runs(p, str(item))
        elif btype == "quote":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.3)
            run = p.add_run(_strip_inline_md(str(b["text"])))
            run.italic = True
            run.font.color.rgb = RGBColor(0x47, 0x55, 0x69)
        elif btype == "code":
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Inches(0.15)
            p.paragraph_format.space_before = Pt(4)
            p.paragraph_format.space_after = Pt(6)
            run = p.add_run(str(b["text"]))
            run.font.name = "Menlo"
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
        elif btype == "table":
            headers = list(b["headers"])
            rows = list(b["rows"])
            if not headers:
                continue
            tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
            _set_table_borders(tbl)
            for c_idx, h_text in enumerate(headers):
                cell = tbl.cell(0, c_idx)
                _set_cell_shading(cell, "1E3A5F")
                p = cell.paragraphs[0]
                run = p.add_run(_strip_inline_md(h_text))
                run.bold = True
                run.font.size = Pt(9.5)
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            for r_idx, row_vals in enumerate(rows):
                bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
                for c_idx, val in enumerate(row_vals):
                    cell = tbl.cell(r_idx + 1, c_idx)
                    _set_cell_shading(cell, bg)
                    p = cell.paragraphs[0]
                    run = p.add_run(_strip_inline_md(val))
                    run.font.size = Pt(9.5)
            doc.add_paragraph().paragraph_format.space_after = Pt(2)
        elif btype == "hr":
            p = doc.add_paragraph()
            pPr = p._p.get_or_add_pPr()
            pBdr = OxmlElement("w:pBdr")
            bottom = OxmlElement("w:bottom")
            bottom.set(qn("w:val"), "single")
            bottom.set(qn("w:sz"), "6")
            bottom.set(qn("w:space"), "1")
            bottom.set(qn("w:color"), "CBD5E1")
            pBdr.append(bottom)
            pPr.append(pBdr)

    dest.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(dest))
    return dest


def _safe_excel_val(raw: str) -> str:
    text = _strip_inline_md(raw)
    if text and text[0] in ("=", "+", "-", "@") and not _NUMERIC_RE.match(text):
        return "'" + text
    return text


def _unique_sheet_name(base: str, used: set[str]) -> str:
    clean = _INVALID_SHEET_RE.sub("", base).strip() or "Sheet"
    clean = clean[:28]
    cand = clean
    idx = 2
    while cand.lower() in used:
        cand = f"{clean[:25]} {idx}"
        idx += 1
    used.add(cand.lower())
    return cand


def _style_worksheet(ws) -> None:
    header_fill = PatternFill("solid", fgColor="1E3A5F")
    stripe_fill = PatternFill("solid", fgColor="F8FAFC")
    header_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="1F2937")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(bottom=thin, right=thin)

    for col_idx in range(1, ws.max_column + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(vertical="center", wrap_text=True)

    for row_idx in range(2, ws.max_row + 1):
        for col_idx in range(1, ws.max_column + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            cell.font = body_font
            cell.border = border
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if row_idx % 2 == 1:
                cell.fill = stripe_fill

    ws.freeze_panes = "A2"
    if ws.max_row >= 1 and ws.max_column >= 1:
        ws.auto_filter.ref = f"A1:{get_column_letter(ws.max_column)}{ws.max_row}"

    for col_idx in range(1, ws.max_column + 1):
        max_len = 10
        for row_idx in range(1, min(ws.max_row, 200) + 1):
            val = str(ws.cell(row=row_idx, column=col_idx).value or "")
            longest_line = max((len(x) for x in val.splitlines()), default=0)
            max_len = max(max_len, min(longest_line + 3, 58))
        ws.column_dimensions[get_column_letter(col_idx)].width = max_len


def _escape_excel_hf(text: str) -> str:
    return text.replace("&", "&&")


def _apply_excel_header_footer(ws, meta: ExportMeta) -> None:
    ws.oddHeader.left.text = _escape_excel_hf(_format_header_text(meta))
    ws.oddHeader.left.size = 8
    ws.oddHeader.left.color = "64748B"

    ws.oddFooter.left.text = _escape_excel_hf(_format_footer_filename(meta.filename))
    ws.oddFooter.left.size = 8
    ws.oddFooter.left.color = "64748B"

    ws.oddFooter.center.text = _escape_excel_hf(meta.exported_at)
    ws.oddFooter.center.size = 8
    ws.oddFooter.center.color = "64748B"

    ws.oddFooter.right.text = "Page &P of &N"
    ws.oddFooter.right.size = 8
    ws.oddFooter.right.color = "64748B"


def _build_spreadsheet_sheets(
    md: str,
    meta: ExportMeta | None = None,
) -> list[tuple[str, str, list[list[str]]]]:
    """Convert Markdown blocks into sanitized (kind, sheet_name, rows) tuples shared by Excel and Google Sheets."""
    used_names: set[str] = set()
    blocks = parse_markdown_blocks(md)
    tables: list[tuple[str, list[str], list[list[str]]]] = []
    summary_rows: list[tuple[str, str]] = []
    last_heading = "Overview"

    for b in blocks:
        btype = b["type"]
        if btype == "heading":
            last_heading = _strip_inline_md(str(b["text"])) or "Section"
            summary_rows.append((f"H{b['level']}", last_heading))
        elif btype == "table":
            tables.append((last_heading, list(b["headers"]), list(b["rows"])))
        elif btype == "paragraph":
            summary_rows.append((last_heading, _strip_inline_md(str(b["text"]))))
        elif btype in ("ul", "ol"):
            for item in b["items"]:
                summary_rows.append((last_heading, "• " + _strip_inline_md(str(item))))
        elif btype == "quote":
            summary_rows.append((last_heading, _strip_inline_md(str(b["text"]))))
        elif btype == "code":
            summary_rows.append((last_heading, str(b["text"])))

    sheets: list[tuple[str, str, list[list[str]]]] = []
    for idx, (heading, headers, rows) in enumerate(tables, start=1):
        base_name = f"Table {idx}" if _GENERIC_TABLE_HEADING_RE.match(heading) else heading
        sheet_title = _unique_sheet_name(base_name, used_names)
        sheet_rows = [[_safe_excel_val(h) for h in headers]]
        sheet_rows.extend([_safe_excel_val(v) for v in row] for row in rows)
        sheets.append(("table", sheet_title, sheet_rows))

    if summary_rows or not sheets:
        sum_title = _unique_sheet_name("Summary", used_names)
        sum_rows = [["Section", "Content"]]
        sum_rows.extend([_safe_excel_val(sec), _safe_excel_val(val)] for sec, val in summary_rows)
        sheets.append(("summary", sum_title, sum_rows))

    if meta is not None:
        info_title = _unique_sheet_name("Export Info", used_names)
        info_rows = [["Field", "Value"]]
        info_rows.extend([_safe_excel_val(k), _safe_excel_val(v)] for k, v in _export_info_rows(meta))
        sheets.append(("info", info_title, info_rows))

    return sheets


def export_xlsx(md: str, dest: Path, meta: ExportMeta | None = None) -> Path:
    wb = openpyxl.Workbook()
    sheets = _build_spreadsheet_sheets(md, meta=meta)
    for idx, (_, sheet_title, rows) in enumerate(sheets):
        ws = wb.active if idx == 0 else wb.create_sheet(title=sheet_title)
        ws.title = sheet_title
        for row in rows:
            ws.append(row)
        _style_worksheet(ws)
        if meta is not None:
            _apply_excel_header_footer(ws, meta)

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(dest))
    return dest


def _css_string(text: str) -> str:
    cleaned = re.sub(r"[\r\n]+", " ", text)
    return cleaned.replace("\\", "\\\\").replace('"', '\\"').replace("<", "\\3c ")


def render_styled_html(md: str, title: str, meta: ExportMeta | None = None) -> str:
    blocks = parse_markdown_blocks(md)
    body_parts: list[str] = []

    for b in blocks:
        btype = b["type"]
        if btype == "heading":
            lvl = min(max(int(b["level"]), 1), 6)
            body_parts.append(f"<h{lvl}>{_inline_md_to_html(str(b['text']))}</h{lvl}>")
        elif btype == "paragraph":
            body_parts.append(f"<p>{_inline_md_to_html(str(b['text']))}</p>")
        elif btype == "ul":
            lis = "".join(f"<li>{_inline_md_to_html(str(it))}</li>" for it in b["items"])
            body_parts.append(f"<ul>{lis}</ul>")
        elif btype == "ol":
            lis = "".join(f"<li>{_inline_md_to_html(str(it))}</li>" for it in b["items"])
            body_parts.append(f"<ol>{lis}</ol>")
        elif btype == "quote":
            body_parts.append(f"<blockquote>{_inline_md_to_html(str(b['text']))}</blockquote>")
        elif btype == "code":
            body_parts.append(f"<pre><code>{html_lib.escape(str(b['text']))}</code></pre>")
        elif btype == "hr":
            body_parts.append("<hr/>")
        elif btype == "table":
            ths = "".join(f"<th>{_inline_md_to_html(str(h))}</th>" for h in b["headers"])
            trs = []
            for row in b["rows"]:
                tds = "".join(f"<td>{_inline_md_to_html(str(v))}</td>" for v in row)
                trs.append(f"<tr>{tds}</tr>")
            body_parts.append(f"<table><thead><tr>{ths}</tr></thead><tbody>{''.join(trs)}</tbody></table>")

    if meta is not None:
        hdr_css = _css_string(_format_header_text(meta))
        fn_css = _css_string(_format_footer_filename(meta.filename))
        ts_css = _css_string(meta.exported_at)
        page_css = f"""  @page {{
    margin: 22mm 14mm 20mm 14mm;
    @top-left {{
      content: "{hdr_css}";
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 8.5pt;
      color: #64748b;
      border-bottom: 0.75pt solid #cbd5e1;
      padding-bottom: 4pt;
      margin-bottom: 6pt;
      vertical-align: bottom;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    @top-right {{
      content: "";
      border-bottom: 0.75pt solid #cbd5e1;
      padding-bottom: 4pt;
      margin-bottom: 6pt;
    }}
    @bottom-left {{
      content: "{fn_css}";
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 8.5pt;
      color: #64748b;
      border-top: 0.75pt solid #cbd5e1;
      padding-top: 4pt;
      margin-top: 6pt;
      vertical-align: top;
      white-space: nowrap;
      max-width: 68mm;
      overflow: hidden;
      text-overflow: ellipsis;
    }}
    @bottom-center {{
      content: "{ts_css}";
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 8.5pt;
      color: #64748b;
      border-top: 0.75pt solid #cbd5e1;
      padding-top: 4pt;
      margin-top: 6pt;
      vertical-align: top;
      white-space: nowrap;
    }}
    @bottom-right {{
      content: "Page " counter(page) " of " counter(pages);
      font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
      font-size: 8.5pt;
      color: #64748b;
      border-top: 0.75pt solid #cbd5e1;
      padding-top: 4pt;
      margin-top: 6pt;
      vertical-align: top;
      white-space: nowrap;
    }}
  }}"""
    else:
        page_css = "  @page { margin: 16mm 14mm; }"

    return f"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8"/>
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline';"/>
<title>{html_lib.escape(title)}</title>
<style>
{page_css}
  * {{ box-sizing: border-box; }}
  body {{
    margin: 0;
    padding: 28px 34px;
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Helvetica, Arial, sans-serif;
    font-size: 13.5px;
    line-height: 1.55;
    color: #1f2937;
    background: #ffffff;
  }}
  h1, h2, h3, h4 {{ color: #0f172a; margin: 16px 0 8px; line-height: 1.3; page-break-after: avoid; }}
  h1 {{ font-size: 20px; border-bottom: 2px solid #e2e8f0; padding-bottom: 6px; }}
  h2 {{ font-size: 16.5px; border-bottom: 1px solid #e2e8f0; padding-bottom: 4px; }}
  h3 {{ font-size: 14.5px; }}
  p {{ margin: 0 0 10px; }}
  ul, ol {{ margin: 0 0 10px; padding-left: 22px; }}
  li {{ margin: 3px 0; }}
  blockquote {{
    margin: 10px 0;
    padding: 8px 14px;
    border-left: 3px solid #1e3a5f;
    background: #f8fafc;
    color: #475569;
  }}
  code {{
    font-family: ui-monospace, SFMono-Regular, Menlo, Consolas, monospace;
    font-size: 12px;
    background: #f1f5f9;
    padding: 1px 5px;
    border-radius: 4px;
    color: #0f172a;
  }}
  pre {{
    background: #0f172a;
    color: #f8fafc;
    padding: 12px 14px;
    border-radius: 6px;
    overflow-x: auto;
    font-size: 11.5px;
    line-height: 1.45;
    page-break-inside: avoid;
  }}
  pre code {{ background: transparent; color: inherit; padding: 0; }}
  table {{
    width: 100%;
    border-collapse: collapse;
    margin: 12px 0;
    font-size: 12.5px;
    page-break-inside: auto;
  }}
  thead th {{
    background: #1e3a5f;
    color: #ffffff;
    text-align: left;
    padding: 8px 10px;
    font-weight: 600;
  }}
  tbody td {{
    padding: 7px 10px;
    border-bottom: 1px solid #e2e8f0;
    vertical-align: top;
  }}
  tbody tr:nth-child(even) {{ background: #f8fafc; }}
  hr {{ border: 0; border-top: 1px solid #cbd5e1; margin: 16px 0; }}
  a {{ color: #1d4ed8; text-decoration: none; }}
</style>
</head>
<body>
{''.join(body_parts)}
</body>
</html>"""


def _ensure_chrome() -> Path:
    if CHROME_BIN.is_file():
        return CHROME_BIN
    raise RuntimeError("Google Chrome not found at /Applications/Google Chrome.app for PDF/PNG rendering.")


def export_pdf(md: str, dest: Path, title: str, meta: ExportMeta | None = None) -> Path:
    chrome = _ensure_chrome()
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix="ag_exp_pdf_") as tmp:
        html_path = Path(tmp) / "export.html"
        html_path.write_text(render_styled_html(md, title, meta=meta), encoding="utf-8")
        cmd = [
            str(chrome),
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            "--no-pdf-header-footer",
            f"--print-to-pdf={dest}",
            html_path.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=45)
        if res.returncode != 0 or not dest.is_file():
            raise RuntimeError(f"Chrome PDF export failed: {res.stderr.strip()[:300]}")
    return dest


def export_png(md: str, dest: Path, title: str) -> Path:
    chrome = _ensure_chrome()
    dest.parent.mkdir(parents=True, exist_ok=True)
    wrapped_lines = sum(max(1, (len(line) + 94) // 95) for line in md.splitlines())
    est_height = max(900, min(8000, 350 + wrapped_lines * 28))
    with tempfile.TemporaryDirectory(prefix="ag_exp_png_") as tmp:
        html_path = Path(tmp) / "export.html"
        raw_png = Path(tmp) / "raw.png"
        html_path.write_text(render_styled_html(md, title), encoding="utf-8")
        cmd = [
            str(chrome),
            "--headless=new",
            "--disable-gpu",
            "--no-first-run",
            "--no-default-browser-check",
            "--hide-scrollbars",
            "--force-device-scale-factor=2",
            f"--window-size=1100,{est_height}",
            f"--screenshot={raw_png}",
            html_path.as_uri(),
        ]
        res = subprocess.run(cmd, capture_output=True, text=True, timeout=45)
        if res.returncode != 0 or not raw_png.is_file():
            raise RuntimeError(f"Chrome PNG export failed: {res.stderr.strip()[:300]}")
        with Image.open(raw_png) as img:
            rgb = img.convert("RGB")
            bg = Image.new("RGB", rgb.size, (255, 255, 255))
            diff = ImageChops.difference(rgb, bg)
            bbox = diff.getbbox()
            if bbox:
                pad = 48
                crop_box = (
                    0,
                    0,
                    rgb.width,
                    min(rgb.height, bbox[3] + pad),
                )
                rgb = rgb.crop(crop_box)
            rgb.save(str(dest), format="PNG", optimize=True)
    return dest


def export_json(
    turns: list[QATurn],
    dest: Path,
    scope: str,
    conv_id: str,
    meta: ExportMeta | None = None,
    include_timestamps: bool = False,
) -> Path:
    """Export scoped turns and metadata as structured UTF-8 JSON."""
    turn_rows: list[dict[str, object]] = []
    for t in turns:
        clean_answer = _sanitize_markdown_document(t.answer).strip()
        if scope == "last_answer":
            item: dict[str, object] = {
                "turn_index": t.turn_index,
                "answer": clean_answer,
            }
            if include_timestamps and t.answer_time:
                item["answer_time"] = t.answer_time
        else:
            item = {
                "turn_index": t.turn_index,
                "question": _sanitize_markdown_document(t.question).strip(),
                "answer": clean_answer,
            }
            if include_timestamps:
                if t.question_time:
                    item["question_time"] = t.question_time
                if t.answer_time:
                    item["answer_time"] = t.answer_time
        turn_rows.append(item)

    metadata: dict[str, object] = {
        "project": (meta.project_name if meta and meta.project_name else NO_PROJECT_NAME),
        "conversation_id": conv_id,
        "conversation_title": (meta.conversation_title if meta else ""),
        "scope": scope,
        "filename": (meta.filename if meta and meta.filename else dest.name),
        "exported_at": (meta.exported_at if meta and meta.exported_at else datetime.now().strftime("%Y-%m-%d %H:%M")),
    }
    if meta and meta.specific_question:
        metadata["specific_question"] = meta.specific_question

    payload = {
        "metadata": metadata,
        "turns": turn_rows,
    }
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return dest


def export_markdown(md: str, dest: Path, meta: ExportMeta | None = None) -> Path:
    """Export scoped Markdown with optional inline header and footer matching Google Docs."""
    content = _sanitize_markdown_document(md).strip()
    if meta is not None:
        header_line = _format_header_text(meta)
        footer_line = f"{meta.filename or dest.name} | {meta.exported_at}"
        doc_md = f"{header_line}\n\n---\n\n{content}\n\n---\n\n{footer_line}\n"
    else:
        doc_md = content + "\n"
    dest.parent.mkdir(parents=True, exist_ok=True)
    dest.write_text(doc_md, encoding="utf-8")
    return dest


def _prune_old_jobs(max_keep: int = _MAX_RETAINED_JOBS) -> None:
    if not JOBS_DIR.is_dir():
        return
    job_dirs: list[tuple[float, Path]] = []
    for child in JOBS_DIR.iterdir():
        if not child.is_dir():
            continue
        try:
            job_dirs.append((child.stat().st_mtime, child))
        except OSError:
            continue
    if len(job_dirs) <= max_keep:
        return
    job_dirs.sort(key=lambda x: x[0], reverse=True)
    for _, old_dir in job_dirs[max_keep:]:
        shutil.rmtree(old_dir, ignore_errors=True)


def stage_cloud_export(
    target: str,
    md: str,
    slug: str,
    meta: ExportMeta | None = None,
) -> dict[str, object]:
    """Stage local Markdown/CSV files + a 0600 job status file for hybrid Google Docs/Sheets upload."""
    JOBS_DIR.mkdir(parents=True, exist_ok=True)
    _prune_old_jobs()
    now = datetime.now()
    job_id = f"{target}_{now.strftime('%Y%m%d_%H%M%S')}_{uuid.uuid4().hex[:6]}"
    job_dir = JOBS_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=True)
    status_file = job_dir / "status.json"
    title = f"Antigravity Export - {slug.replace('-', ' ').title()} ({now.strftime('%Y-%m-%d %H:%M')})"
    if meta is not None:
        if not meta.filename:
            meta.filename = title
        if not meta.exported_at:
            meta.exported_at = now.strftime("%Y-%m-%d %H:%M")

    staged_files: list[dict[str, str]] = []
    if target == "gdocs":
        md_file = job_dir / f"{slug}.md"
        export_markdown(md, md_file, meta=meta)
        staged_files.append({"name": "Document", "path": str(md_file)})
    elif target == "gsheets":
        table_idx = 0
        for kind, sheet_name, rows in _build_spreadsheet_sheets(md, meta=meta):
            if kind == "table":
                table_idx += 1
                csv_path = job_dir / f"sheet_{table_idx:02d}.csv"
            elif kind == "summary":
                csv_path = job_dir / "sheet_summary.csv"
            else:
                csv_path = job_dir / "sheet_export_info.csv"
            with csv_path.open("w", encoding="utf-8", newline="") as f:
                csv.writer(f).writerows(rows)
            staged_files.append({"name": sheet_name, "path": str(csv_path)})
    else:
        raise ValueError(f"Unsupported cloud target: {target}")

    initial = {
        "job_id": job_id,
        "target": target,
        "status": "pending",
        "title": title,
        "url": "",
        "error": "",
    }
    fd = os.open(status_file, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump(initial, f, indent=2)
    os.chmod(status_file, 0o600)

    return {
        "job_id": job_id,
        "target": target,
        "title": title,
        "status_file": str(status_file),
        "staged_files": staged_files,
    }


def _is_safe_google_doc_url(url: str) -> bool:
    parsed = urllib.parse.urlsplit((url or "").strip())
    return parsed.scheme == "https" and (parsed.hostname or "").lower() == "docs.google.com"


def read_cloud_job(job_id: str) -> dict[str, object]:
    if not job_id or "/" in job_id or "\\" in job_id or ".." in job_id:
        return {"status": "error", "error": "Invalid job ID."}
    status_file = JOBS_DIR / job_id / "status.json"
    if not status_file.is_file():
        return {"status": "error", "error": "Job not found."}
    try:
        data = json.loads(status_file.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        return {"status": "error", "error": str(exc)}
    if not isinstance(data, dict):
        return {"status": "error", "error": "Invalid job status payload."}
    url = str(data.get("url") or "").strip()
    if url and not _is_safe_google_doc_url(url):
        return {"status": "error", "error": "Refused non-Google Docs/Sheets export URL."}
    return data


def run_local_export(
    conv_id: str,
    scope: str,
    fmt: str,
    turn_index: int | None = None,
    output_dir: str | None = None,
    include_timestamps: bool | None = None,
    project_name: str | None = None,
    conversation_title: str | None = None,
) -> dict[str, object]:
    cfg = load_config()
    out_dir = _validate_output_dir(output_dir or str(cfg["output_dir"]))
    inc_ts = bool(cfg["include_timestamps"] if include_timestamps is None else include_timestamps)
    resolved_title = (conversation_title or "").strip() or _lookup_conversation_title(conv_id)
    slug, md, turns = build_scoped_markdown(
        conv_id,
        scope,
        turn_index=turn_index,
        include_timestamps=inc_ts,
        conversation_title=resolved_title or None,
    )

    now = datetime.now()
    stamp = now.strftime("%Y%m%d_%H%M%S")
    fmt_norm = fmt.strip().lower()
    ext_map = {
        "docx": "docx",
        "word": "docx",
        "xlsx": "xlsx",
        "xls": "xlsx",
        "excel": "xlsx",
        "pdf": "pdf",
        "png": "png",
        "json": "json",
        "md": "md",
        "markdown": "md",
    }
    ext = ext_map.get(fmt_norm)
    if not ext:
        raise ValueError(f"Unsupported local format: {fmt}")

    filename = _build_export_filename(stamp, resolved_title or slug, scope, ext)
    dest = out_dir / filename
    meta = build_export_meta(
        conv_id=conv_id,
        scope=scope,
        turns=turns,
        filename=dest.name,
        project_name=project_name,
        conversation_title=resolved_title or conversation_title,
        exported_at=now.strftime("%Y-%m-%d %H:%M"),
    )
    if ext == "docx":
        export_docx(md, dest, meta=meta)
    elif ext == "xlsx":
        export_xlsx(md, dest, meta=meta)
    elif ext == "pdf":
        export_pdf(md, dest, title=slug.replace("-", " ").title(), meta=meta)
    elif ext == "png":
        export_png(md, dest, title=slug.replace("-", " ").title())
    elif ext == "json":
        export_json(turns, dest, scope=scope, conv_id=conv_id, meta=meta, include_timestamps=inc_ts)
    elif ext == "md":
        export_markdown(md, dest, meta=meta)

    _RECENT_EXPORTS.add(dest.resolve())
    return {
        "ok": True,
        "format": ext,
        "path": str(dest),
        "filename": dest.name,
        "size_bytes": dest.stat().st_size,
        "turns_exported": len(turns),
        "uri": dest.as_uri(),
    }


def open_exported_path(path_str: str, reveal: bool = False) -> dict[str, object]:
    cfg = load_config()
    allowed_root = Path(str(cfg["output_dir"])).expanduser().resolve()
    target = Path(path_str).expanduser().resolve()
    is_allowed = target.is_relative_to(allowed_root) or target in _RECENT_EXPORTS
    if not is_allowed or not target.is_file() or target.suffix.lower() not in _ALLOWED_OPEN_EXTENSIONS:
        raise ValueError("Refused to open unsupported or disallowed path.")
    cmd = ["open", "-R", str(target)] if reveal else ["open", str(target)]
    subprocess.run(cmd, check=True, timeout=10)
    return {"ok": True, "path": str(target), "revealed": reveal}
