#!/usr/bin/env python3
"""
Lightweight standalone Antigravity MCP App server for exporting conversation
responses to Word (.docx), Excel (.xlsx), PDF, PNG, JSON, Markdown, Google Docs, and Google Sheets.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
import warnings

from mcp.server.mcpserver import MCPServer
from mcp.types import CallToolResult, TextContent

import exporter_core

VERSION = "0.2.0"
APP_URI = "ui://response-exporter/app.html"
APP_HTML_PATH = Path(__file__).resolve().parent / "app.html"

_OPEN_META: dict[str, object] = {
    "ui": {"resourceUri": APP_URI},
    "com.google.antigravity/ui": {
        "entrypoints": [
            {"type": "aux_pane", "title": "Export Response"},
            {"type": "global", "title": "Export Response"},
        ]
    },
}

_APP_ONLY_META: dict[str, object] = {
    "ui": {"visibility": ["app"]},
}


def _load_app_html() -> str:
    override = os.environ.get("RESPONSE_EXPORTER_HTML", "").strip()
    target = Path(override).expanduser() if override else APP_HTML_PATH
    return target.read_text(encoding="utf-8").replace("{{VERSION}}", VERSION)


def _state_payload() -> dict[str, object]:
    projects, conversations = exporter_core.list_projects_with_conversations(limit=100)
    return {
        "version": VERSION,
        "config": exporter_core.load_config(),
        "projects": projects,
        "conversations": conversations,
    }


def _build_cloud_prompt(staged: dict[str, object]) -> str:
    target = str(staged["target"])
    title = str(staged["title"])
    status_file = str(staged["status_file"])
    files = list(staged["staged_files"])

    if target == "gdocs":
        md_path = files[0]["path"]
        return (
            f"Export task (background): Use the `gdocs` skill and bare `gdocs` CLI to create a new Google Doc "
            f"titled {json.dumps(title)} by importing the Markdown file at {json.dumps(md_path)}. "
            f"Do not share it publicly. As soon as the document is created, write valid JSON to "
            f"{json.dumps(status_file)} with keys "
            f'{{"status": "done", "url": "<google_doc_url>", "title": {json.dumps(title)}, "error": ""}} '
            f'(or {{"status": "error", "url": "", "title": {json.dumps(title)}, "error": "<reason>"}} on failure). '
            f"Reply with the Google Doc URL and stop."
        )

    sheet_lines = "\n".join(f"- Tab {json.dumps(f['name'])}: {json.dumps(f['path'])}" for f in files)
    return (
        f"Export task (background): Use the `gsheets` skill and bare `gsheets` CLI to create a new Google Sheet "
        f"titled {json.dumps(title)} and import these CSV files as tabs (renaming/creating tabs to match):\n"
        f"{sheet_lines}\n"
        f"Do not share it publicly. As soon as the spreadsheet is ready, write valid JSON to "
        f"{json.dumps(status_file)} with keys "
        f'{{"status": "done", "url": "<google_sheet_url>", "title": {json.dumps(title)}, "error": ""}} '
        f'(or {{"status": "error", "url": "", "title": {json.dumps(title)}, "error": "<reason>"}} on failure). '
        f"Reply with the Google Sheet URL and stop."
    )


def build_server() -> MCPServer:
    mcp = MCPServer(
        name="response-exporter",
        instructions=(
            "Antigravity side-pane UI for 1-click export of conversation turns to "
            "Google Docs, Google Sheets, Word (.docx), Excel (.xlsx), PDF, PNG, JSON, and Markdown. "
            "Call open_response_exporter when the user wants to open the Export Response panel."
        ),
    )

    @mcp.resource(
        APP_URI,
        name="Export Response",
        description="Interactive side-pane exporter for Antigravity conversations.",
        mime_type="text/html;profile=mcp-app",
        meta={"ui": {"prefersBorder": False}},
    )
    def exporter_app_html() -> str:
        return _load_app_html()

    @mcp.tool(
        name="open_response_exporter",
        title="Export Response",
        meta=_OPEN_META,
    )
    def open_response_exporter() -> CallToolResult:
        """Open the Export Response side-pane UI to export conversation turns."""
        payload = _state_payload()
        return CallToolResult(
            content=[TextContent(type="text", text="Opened Export Response side pane.")],
            structuredContent=payload,
        )

    @mcp.tool(name="get_exporter_state", meta=_APP_ONLY_META)
    def get_exporter_state() -> CallToolResult:
        payload = _state_payload()
        return CallToolResult(
            content=[TextContent(type="text", text="Refreshed exporter state.")],
            structuredContent=payload,
        )

    @mcp.tool(name="save_exporter_config", meta=_APP_ONLY_META)
    def save_exporter_config(
        output_dir: str | None = None,
        include_timestamps: bool | None = None,
    ) -> CallToolResult:
        cfg = exporter_core.save_config(output_dir=output_dir, include_timestamps=include_timestamps)
        return CallToolResult(
            content=[TextContent(type="text", text="Saved export settings.")],
            structuredContent={"ok": True, "config": cfg},
        )

    @mcp.tool(name="export_local", meta=_APP_ONLY_META)
    def export_local(
        conversation_id: str,
        scope: str = "last_answer",
        format: str = "pdf",
        turn_index: int | None = None,
        output_dir: str | None = None,
        include_timestamps: bool | None = None,
        project_name: str | None = None,
        conversation_title: str | None = None,
    ) -> CallToolResult:
        res = exporter_core.run_local_export(
            conv_id=conversation_id,
            scope=scope,
            fmt=format,
            turn_index=turn_index,
            output_dir=output_dir,
            include_timestamps=include_timestamps,
            project_name=project_name,
            conversation_title=conversation_title,
        )
        return CallToolResult(
            content=[TextContent(type="text", text=f"Exported {res['filename']}")],
            structuredContent=res,
        )

    @mcp.tool(name="stage_cloud_export", meta=_APP_ONLY_META)
    def stage_cloud_export(
        conversation_id: str,
        scope: str = "last_answer",
        target: str = "gdocs",
        turn_index: int | None = None,
        include_timestamps: bool | None = None,
        project_name: str | None = None,
        conversation_title: str | None = None,
    ) -> CallToolResult:
        cfg = exporter_core.load_config()
        inc_ts = bool(cfg["include_timestamps"] if include_timestamps is None else include_timestamps)
        slug, md, turns = exporter_core.build_scoped_markdown(
            conversation_id,
            scope,
            turn_index=turn_index,
            include_timestamps=inc_ts,
            conversation_title=conversation_title,
        )
        meta = exporter_core.build_export_meta(
            conv_id=conversation_id,
            scope=scope,
            turns=turns,
            project_name=project_name,
            conversation_title=conversation_title,
        )
        staged = exporter_core.stage_cloud_export(target=target, md=md, slug=slug, meta=meta)
        staged["prompt"] = _build_cloud_prompt(staged)
        staged["turns_exported"] = len(turns)
        return CallToolResult(
            content=[TextContent(type="text", text=f"Staged {target} export ({staged['job_id']}).")],
            structuredContent=staged,
        )

    @mcp.tool(name="check_cloud_job", meta=_APP_ONLY_META)
    def check_cloud_job(job_id: str) -> CallToolResult:
        status = exporter_core.read_cloud_job(job_id)
        return CallToolResult(
            content=[TextContent(type="text", text=str(status.get("status", "pending")))],
            structuredContent=status,
        )

    @mcp.tool(name="open_local_file", meta=_APP_ONLY_META)
    def open_local_file(path: str, reveal: bool = False) -> CallToolResult:
        res = exporter_core.open_exported_path(path, reveal=reveal)
        return CallToolResult(
            content=[TextContent(type="text", text="Opened file.")],
            structuredContent=res,
        )

    return mcp


def main() -> None:
    warnings.filterwarnings("ignore")
    mcp = build_server()
    mcp.run(transport="stdio")


if __name__ == "__main__":
    main()
