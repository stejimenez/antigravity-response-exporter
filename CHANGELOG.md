# Changelog

All notable changes to **Antigravity Response Exporter** are documented in this file.

This project adheres to [Semantic Versioning](https://semver.org/). Versions `0.x.y` denote beta software.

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
