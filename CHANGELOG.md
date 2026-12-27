# Changelog

All notable changes to **Antigravity Response Exporter** are documented in this file.

This project adheres to [Semantic Versioning](https://semver.org/). Versions `0.x.y` denote beta software.

## [0.3.0] - 2026-12-27 (Beta)

### Security
- Added `ToolAnnotations` and static plain-English descriptions on all 7 tools, plus startup `validate_tool_surface()` checks that reject invisible Unicode/bidi characters, overlong descriptions, prompt-injection patterns, and app-only tool visibility leaks.
- Removed the `RESPONSE_EXPORTER_HTML` environment override so `app.html` loads strictly from the bundled UI file and re-verifies its pinned SHA-256 digest on every read.
- Added anti-rug-pull cryptographic pinning (`--write-lock` / `--verify`): `install.sh` writes `0600` `integrity.lock.json` pinning `tool_manifest_sha256` and all 5 plugin files, and `mcp_config.json` sets `RESPONSE_EXPORTER_REQUIRE_LOCK=1` to fail closed on drift or missing lockfiles.
- Added an ephemeral in-memory per-session `session_token` injected only into `app.html` and verified in constant time on side-effecting UI tools (`save_exporter_config`, `export_local`, `stage_cloud_export`, `open_local_file`), plus `0600` bounded local `audit.jsonl` logging attributing each call to OS user, UID, PID, and session ID.
- Restricted `ANTIGRAVITY_LS_ADDRESS` strictly to validated local loopback `host:port` addresses before sending `x-antigravity-csrf-token`.
- Hardened staged Google Docs/Sheets prompts with sanitized labels, `jobs/` path boundary verification, and literal-data framing; validated `status.json` payloads as JSON objects with `https://docs.google.com/` URLs in both `read_cloud_job()` and `app.html`.
- Escaped `<` in PDF `@page` CSS strings, added a strict Content Security Policy to exported HTML, blocked `output_dir` inside the plugin or protected system directories, and restricted `open_local_file` to regular files with export extensions (`.docx`, `.xlsx`, `.pdf`, `.png`, `.json`, `.md`).
- Pinned exact tested dependency versions in `requirements.txt` (`mcp==2.4.1`, `openpyxl==3.1.5`, `python-docx==1.2.0`, `Pillow==13.0.0`).

### Fixed
- Scrubbed local home directory paths in JSON (`.json`) exports to match all other formats.
- Switched `config.json` and `audit.jsonl` trims to atomic `0600` temp-file writes (`os.replace`) to prevent corruption or races across concurrent windows.
- Narrowed remaining broad exception handlers in `app/exporter_core.py`.

### Changed
- Cached parsed conversation turns in memory by `(path, mtime_ns, size)` (bounded to 150 entries) to speed up panel opens and refreshes.
- Deduplicated Excel/Google Sheets sheet assembly, Markdown/Google Docs header formatting, and UI tool auth/audit/error handling, and removed the unused `list_conversations()` wrapper.
- Expanded `tests/test_exporter.py` to 28 zero-network unit tests covering all security controls, caching, atomic writes, and mocked PDF/PNG export paths.

## [0.2.1] - 2026-12-13 (Beta)

### Fixed
- Unescaped CommonMark backslash-escaped punctuation (such as `\$`, `\_`, `\*`), scrubbed local `file://` paths from exported prose, and guarded PDF footers against overlap (tightened middle-truncation to 38 characters).
- Preserved artifact review comments alongside `<USER_REQUEST>` prompts while scrubbing full `file://` URIs to `Artifact: <filename>`.
- Captured `ask_question` tool prompts and user answers as proper Q&A turns during transcript parsing.
- Replaced generic `Overview`, `Answer`, and `Question` Excel and Google Sheets tab names with `Table N`.

### Changed
- Disabled the Google Docs and Google Sheets buttons when Export Response is opened outside a conversation side pane (where host messaging is unavailable), with an inline hint directing users to the conversation side pane (`+` menu) while keeping all local formats active.

## [0.2.0] - 2026-12-07 (Beta)

### Added
- Structured JSON (`.json`) local zero-token exporter (`metadata` + `turns`, with optional turn timestamps) and side-pane UI button.
- Markdown (`.md`) local zero-token exporter with inline header and footer matching Google Docs, plus side-pane UI button (8 balanced format buttons).

### Changed
- Saved export filenames now derive their slug from Antigravity's sidebar conversation title (falling back to `conversation_summaries.db` and then the prompt text) and trim the slug so the total filename never exceeds 55 characters.
- Document footers across PDF, Excel (`.xlsx`), and Word (`.docx`) middle-truncate displayed filenames over 42 characters while preserving the start and tail/extension, preventing overlap with the centered timestamp (full filenames remain intact on disk and in Excel's `Export Info` sheet).
- Removed the redundant full file path line from the local export success banner in the side pane, keeping the filename, size, **Open File**, and **Reveal in Finder** actions.

## [0.1.0] - 2026-12-06 (Beta)

### Added
- Standalone Antigravity MCP App side-pane and sidebar UI (`Export Response`).
- Project and conversation grouping sorted by most recent response, with `No Project` fallback.
- Four export scopes: `Last Answer`, `Last Q&A`, `Specific Question`, and `Full Conversation`.
- Clean transcript parsing that strips internal thinking, tool calls, and XML wrappers, with optional turn timestamps.
- Local zero-token exporters for Word (`.docx`), Excel (`.xlsx`), PDF (`.pdf`), and 2x Retina PNG (`.png`).
- Hybrid cloud staging for Google Docs and Google Sheets reusing Antigravity's `gdocs` / `gsheets` plugins.
- Document headers (`Project - Conversation`, plus up to 10 words of the selected specific question) with a rule below, and 3-zone footers (file name left, `YYYY-MM-DD HH:MM` center, `Page X of Y` right) with a rule above on Word, PDF, and Excel; inline header/footer for Google Docs; `Export Info` last tab for Excel and Google Sheets; PNG excluded.
- Multi-sheet Excel and Google Sheets output with formula-injection sanitization, freeze panes, and auto-filters.
- Installer (`install.sh`), upgrader (`install.sh --upgrade`), uninstaller (`uninstall.sh`), and zero-network unit test suite (`tests/test_exporter.py`).
- MIT License.
