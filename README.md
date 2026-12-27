# Antigravity Response Exporter

> **Status:** Beta (`v0.3.0`, [Semantic Versioning](https://semver.org/))  
> **License:** [MIT](LICENSE)

Standalone Google Antigravity MCP App plugin that adds a 1-click **Export Response** panel to the Antigravity side pane (`+` menu) and left sidebar. Export clean conversation turns to Word (`.docx`), Excel (`.xlsx`), PDF (`.pdf`), 2x Retina PNG (`.png`), JSON (`.json`), Markdown (`.md`), Google Docs, and Google Sheets without spending LLM tokens on local formats.

## Features

- **Project & Conversation Grouping:** Lists active projects sorted by latest response, with conversations ordered most-recent-first inside each project (plus a `No Project` group for loose conversations).
- **4 Export Scopes:** Export the **Last Answer**, **Last Q&A**, a **Specific Question** (chosen from numbered prompt previews), or the **Full Conversation**.
- **Clean Transcript Parsing:** Reads Antigravity conversation transcripts from `~/.gemini/antigravity/brain/<conversation-id>/.system_generated/logs/` and exports only clean user prompts and final assistant answers (strips internal thinking, tool calls, and XML wrappers), with an optional turn-timestamps toggle.
- **8 One-Click Formats:**
  - **Local (0 LLM tokens, instant):** Word (`.docx`), Excel (`.xlsx`), PDF (`.pdf`), 2x Retina PNG (`.png`), structured JSON (`.json`), and Markdown (`.md`).
  - **Cloud (hybrid, zero extra OAuth):** Google Docs and Google Sheets reuse Antigravity's connected `gdocs` / `gsheets` plugins via a silent background task and display the live Google link in the side pane. (Requires opening Export Response from a conversation side pane `+` menu; all local formats work in both the sidebar and side pane.)
- **Document Headers & Footers (all document formats except PNG and JSON):**
  - **Header (single line + bottom rule):** `{Project} - {Conversation}`, plus up to 10 words of the selected specific question when exporting a specific turn (truncates the conversation title with `...` to stay on one line).
  - **Footer (top rule + 3-zone layout):** Exported file name (left, middle-truncated to 38 characters if needed to prevent overlap), export timestamp `YYYY-MM-DD HH:MM` (center), and `Page X of Y` (right on Word, PDF, and Excel). Markdown (`.md`) and Google Docs use an inline header and footer separated by `---`. Saved filenames use the Antigravity conversation title and are capped at 55 characters.
  - **PNG (`.png`):** Clean content capture with no header or footer.
  - **JSON (`.json`):** Structured `metadata` (`project`, `conversation_id`, `conversation_title`, `scope`, `filename`, `exported_at`) and `turns` array.
- **Smart Multi-Sheet Spreadsheets:** Each Markdown table becomes its own formatted worksheet (with formula-injection protection, freeze panes, and auto-filters), followed by a `Summary` sheet for prose/Q&A and an `Export Info` sheet placed last.
- **Configurable Local Destination:** Save exports to any local or cloud-synced folder (such as Dropbox or `~/Downloads/Antigravity Exports`), stored in `0600` `config.json` inside the installed plugin directory.

## Security Controls

- **Tool Poisoning & Prompt Injection Defense:** Only `open_response_exporter` (read-only) is exposed to the model; the other 6 tools are restricted to `visibility: ["app"]` with explicit `ToolAnnotations` and static plain-English descriptions. Startup validation rejects invisible Unicode/bidi characters, overlong descriptions, and prompt-injection patterns. The bundled `app.html` UI cannot be overridden via environment variables, and staged Google Docs/Sheets prompts sanitize tab/title labels, verify `jobs/` path boundaries, and mark staged files as literal data.
- **Anti-Rug-Pull Integrity & Dependency Pinning:** `requirements.txt` pins exact package versions (`==`). `install.sh` generates a `0600` `integrity.lock.json` pinning the canonical SHA-256 fingerprint of `tools/list` (instructions, tool descriptions, annotations, schemas, and visibility metadata) and all 5 plugin files (`app/server.py`, `app/exporter_core.py`, `app/app.html`, `plugin.json`, `mcp_config.json`). Installed launches set `RESPONSE_EXPORTER_REQUIRE_LOCK=1` and refuse to start if any tool definition or file drifts without explicit re-approval via `./install.sh --upgrade`. `app.html` is also re-hashed on every UI read.
- **Zero Shared Keys & Human-Actor Attribution:** The plugin stores zero API keys, OAuth tokens, or passwords on disk. `ANTIGRAVITY_LS_ADDRESS` is validated strictly as a local loopback `host:port` before sending ephemeral session CSRF headers. Side-effecting UI tools require an ephemeral per-process `session_token` injected only into the sandboxed UI iframe (never persisted to disk), block export writes into the plugin or protected system directories, and append every call to a `0600` local `audit.jsonl` recording UTC timestamp, OS user, UID, PID, session ID, tool, verification source, and status.

## Requirements

- macOS with Google Antigravity
- Python 3.10+
- Google Chrome (`/Applications/Google Chrome.app`) for PDF and PNG rendering
- Optional: Antigravity `gdocs` and `gsheets` plugins signed in for Google Docs / Google Sheets uploads

## Installation

```bash
git clone https://github.com/stejimenez/antigravity-response-exporter.git
cd antigravity-response-exporter
chmod +x install.sh uninstall.sh
./install.sh
```

`install.sh` installs the plugin and an isolated Python `.venv` into `~/.gemini/config/plugins/response-exporter/` and runs a byte-compile and server self-check.

After installation, click **`+`** in the Antigravity side pane and select **Export Response**.

## Upgrade

```bash
./install.sh --upgrade
```

`--upgrade` refreshes `app/` and plugin manifests while preserving your saved `config.json` and `.venv`. Then open **Antigravity Settings -> MCP Servers** and click **Restart** on `response-exporter_exporter`.

## Uninstall

```bash
./uninstall.sh
# Or keep your saved export folder preference:
./uninstall.sh --keep-config
```

## Project Layout

```text
.
├── app/
│   ├── app.html          # Sandboxed MCP App side-pane UI
│   ├── exporter_core.py  # Transcript parser + DOCX/XLSX/PDF/PNG/JSON/MD/cloud exporters
│   └── server.py         # FastMCP stdio server
├── assets/
│   └── logo.svg          # Plugin icon
├── tests/
│   └── test_exporter.py  # Zero-network unit tests
├── install.sh            # Installer / upgrader
├── uninstall.sh          # Uninstaller
├── mcp_config.json       # MCP server entrypoint manifest
├── plugin.json           # Antigravity plugin manifest
├── requirements.txt      # Python dependencies
├── CHANGELOG.md          # Release history (SemVer)
└── LICENSE               # MIT License
```

## Running Tests

```bash
~/.gemini/config/plugins/response-exporter/.venv/bin/python -m unittest discover -s tests -v
```

## Versioning

This project follows [Semantic Versioning](https://semver.org/) (`MAJOR.MINOR.PATCH`). While in `0.x.y` beta, minor releases may introduce breaking changes. See [CHANGELOG.md](CHANGELOG.md) for release notes.

## License

Licensed under the [MIT License](LICENSE).  
Copyright (c) 2026 Sterling Jimenez, Ph.D. (<development@sterlingjimenez.com>)
