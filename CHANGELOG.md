# Changelog

All notable changes to **Antigravity Response Exporter** are documented in this file.

This project adheres to [Semantic Versioning](https://semver.org/). Versions `0.x.y` denote beta software.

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
