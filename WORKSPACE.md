# Workspace Architectural Overview: docx-pilot

**docx-pilot** is a [Model Context Protocol (MCP)](https://modelcontextprotocol.io/) server built for AI coding assistants (such as Antigravity IDE) to generate, inspect, mutate, format, and export `.docx` documents across three backends: **headless `python-docx`/`lxml`**, **live Microsoft Word (COM)**, and **live LibreOffice Writer (PyUNO)**.

---

## 1. High-Level Mission & Design Principles

Standard automated `.docx` workflows suffer from three common issues in LLM-assisted editing:
1. **Append-Only Limitations**: High-level wrappers lack clean primitives for inserting, replacing, or deleting elements mid-document without rewriting the body.
2. **Token Bloat & Off-by-One Errors**: Exposing dozens of granular tools burns context tokens and encourages index drift.
3. **OpenXML Schema Corruption**: Unordered XML mutations violate ECMA-376 child sequence rules and trigger Word repair dialogs.

docx-pilot addresses these with four pillars:
- **Consolidated 11-Tool API**: Read (`outline`, `full` with pagination, `table`, `metadata`, `search`, `comments`), batch compose, surgical mutation, find-and-replace, page layout, headers/footers & page numbers, styles, table formatting (incl. `col_widths`), structural hygiene, image insertion, and PDF/PNG export.
- **Strict 0-Based Indexing**: Paragraphs (`[p:0]`, `[p:1]`) and top-level tables (`[table:0]`) use consistent 0-based coordinates across inspection and mutation tools.
- **ECMA-376 Safe OpenXML**: Direct `lxml` manipulation with enforced child ordering (`STYLE_ORDER`, `PPR_ORDER`, `RPR_ORDER`) and namespace-aware content guards (`W_NS`, `M_NS`, `MC_NS`).
- **Transparent Multi-Backend Routing**: Automatically attaches to an open document in Microsoft Word (Windows COM) or LibreOffice Writer (PyUNO), or falls back to headless OpenXML on closed files. It never auto-launches Word or LibreOffice.

---

## 2. Workspace Directory Structure

```text
docx-pilot/
├── .agents/                                # Agent configuration, presets, rules, and skills
│   ├── mcp_config.json                     # Portable workspace-level MCP registration
│   ├── presets/                            # YAML formatting profiles
│   │   ├── academic-id.yaml                # Indonesian academic format (A4, 4-4-3-3 cm)
│   │   ├── academic-id-advanced.yaml       # Extended academic preset (H1–H5 & pagination)
│   │   └── clean-uniform.yaml              # General business clean profile (2.54 cm, Calibri)
│   ├── rules/                              # Orchestration rules
│   │   ├── document-styling.md             # 5-step preset styling pipeline
│   │   └── live-word-mode.md               # Live backend usage & safety constraints
│   └── skills/
│       ├── anti-ai-slop-prose/             # Opt-in editorial protocol for technical/academic prose
│       │   ├── references/
│       │   │   └── rewrite-checklist.md
│       │   └── SKILL.md
│       └── live-word-editing/              # Live editing workflow & error triage
│           ├── references/
│           │   └── error-catalog.md
│           └── SKILL.md
├── .github/
│   └── workflows/
│       └── ci.yml                          # GitHub Actions (linux-tests + windows-headless)
├── documents/                              # Working folder for .docx files (binary docs gitignored)
│   ├── .backups/                           # Pre-mutation timestamped backups (latest 20 per stem)
│   └── .gitkeep
├── scratch/                                # Scratch scripts and temporary outputs (gitignored)
│   └── .gitkeep
├── scripts/
│   └── lo-live.sh                          # Starts LibreOffice Writer with UNO socket listener
├── src/                                    # Modular server source (all modules <= 500 lines)
│   ├── __init__.py
│   ├── core/                               # Shared cross-backend infrastructure
│   │   ├── __init__.py
│   │   ├── constants.py                    # W_NS, M_NS, MC_NS, ECMA-376 orders, limits
│   │   ├── exceptions.py                   # LiveWordError & error message catalog
│   │   ├── links.py                        # Conservative inline [label](https://...) parser
│   │   ├── media.py                        # Shared pdftoppm PDF-to-PNG renderer
│   │   ├── paths.py                        # Path normalization, lock detection, uno_url_to_path
│   │   └── worker.py                       # Shared SingleThreadWorker (timeout & poisoned state)
│   ├── headless/                           # Headless OpenXML backend (python-docx + lxml)
│   │   ├── __init__.py
│   │   ├── xml_helpers.py                  # Schema ordering, hyperlinks, images, hygiene guards
│   │   ├── tools_read.py                   # read_document mixin
│   │   ├── tools_edit.py                   # compose, mutate, find_and_replace mixin
│   │   ├── tools_format.py                 # page layout, styles, tables, clean_structure mixin
│   │   ├── tools_media.py                  # insert_image & LibreOffice headless export_pdf
│   │   └── engine.py                       # DocxEngine assembling mixins
│   ├── live/                               # Live Microsoft Word COM backend (Windows)
│   │   ├── __init__.py
│   │   ├── worker.py                       # STA COM worker built on SingleThreadWorker
│   │   ├── undo.py                         # Application.UndoRecord & Track Changes scoping
│   │   ├── router.py                       # Unified pick_backend routing (Word / LO / headless)
│   │   ├── indexer.py                      # Visible 0-based paragraph/table mapping
│   │   ├── links.py                        # Word COM inline hyperlink insertion
│   │   ├── openxml_reader.py               # Single-call WordOpenXML reader (outline/full/table)
│   │   ├── outline_xml.py                  # Compatibility re-export of openxml_reader
│   │   ├── tools_read.py                   # Live Word COM read_document mixin
│   │   ├── tools_edit.py                   # Live Word COM edit/compose (incl. image/hyperlink)
│   │   ├── tools_format.py                 # Live Word COM format/cleanup (keeps link colors & \x0c)
│   │   ├── tools_media.py                  # Live Word COM insert_image + reusable helper
│   │   └── engine.py                       # LiveWordEngine assembling mixins
│   ├── live_lo/                            # Live LibreOffice Writer PyUNO backend (Linux/cross-OS)
│   │   ├── __init__.py
│   │   ├── worker.py                       # PyUNO worker with scoped uno._uno_import hook
│   │   ├── undo.py                         # XUndoManager & Redline scoping
│   │   ├── router.py                       # UNO socket discovery & active document lookup
│   │   ├── indexer.py                      # Visible 0-based map, redline filtering, style aliases
│   │   ├── links.py                        # UNO HyperLinkURL helper & color-preserving normalizer
│   │   ├── tools_read.py                   # Live UNO read_document (document-order full/outline)
│   │   ├── tools_edit.py                   # Live UNO edit/compose (incl. image/hyperlink)
│   │   ├── tools_format.py                 # Live UNO format/cleanup (preserves breaks & link colors)
│   │   ├── tools_media.py                  # Live UNO insert_image, image mutation & storeToURL PDF
│   │   └── engine.py                       # LiveLibreOfficeEngine assembling mixins
│   ├── oxml_engine.py                      # Backward-compatibility facade for headless engine
│   ├── live_engine.py                      # Backward-compatibility facade for live Word engine
│   └── server.py                           # FastMCP server exporting the 10 MCP tools
├── tests/                                  # Pytest verification suite (12 modules)
│   ├── __init__.py
│   ├── test_mutations.py                   # Headless compose, read, XML mutations
│   ├── test_new_tools.py                   # Headless layout, styles, tables, clean_structure
│   ├── test_live_worker.py                 # ComWorker isolation, timeout, path/lock utilities
│   ├── test_live_engine.py                 # Live Word COM integration tests (14 tests)
│   ├── test_live_outline_perf.py           # WordOpenXML outline parity, redlines & single-call perf
│   ├── test_gate_2_parity.py               # academic-id.yaml parity across Word COM & headless
│   ├── test_outline_parity.py              # Live Word COM outline parity & 1,000-para benchmark
│   ├── test_linux_port.py                  # LO lock detection, headless insert_image & export_pdf
│   ├── test_uno_worker.py                  # UnoWorker, URL conversion, mocked Word insert_image
│   ├── test_uno_engine.py                  # Live LibreOffice PyUNO integration & parity (8 tests)
│   ├── test_polish_features.py             # Hyperlinks, opt-in cell_alignment, breaks, full/table XML
│   └── test_data_safety.py                 # P0 cleanup guards, nested tables, backup regex, parity
├── .gitignore
├── .python-version                         # 3.11.9
├── demo.py                                 # End-to-end headless demo script
├── LICENSE
├── pytest.ini                              # Pytest configuration and `live` marker
├── requirements.txt                        # Runtime and test dependencies
├── THIRD_PARTY_NOTICES.md
├── README.md                               # Public-facing documentation
└── WORKSPACE.md                            # This architecture guide
```

---

## 3. Core Engine Architecture (`src/`)

All source modules stay `<= 500` lines (`src/live_lo/tools_edit.py` is the largest at 496 lines, followed by `src/headless/tools_edit.py` at 490 and `src/headless/tools_format.py` at 476).

### Shared Infrastructure (`src/core/`)
- **`constants.py`**: `W_NS`, `M_NS`, `MC_NS`, ECMA-376 ordering sequences (`STYLE_ORDER`, `PPR_ORDER`, `RPR_ORDER`), `OUTLINE_LINE_LIMIT`, `PROJECT_ROOT`.
- **`exceptions.py`**: `LiveWordError` and centralized `ERROR_MESSAGES`.
- **`links.py`**: Conservative inline Markdown link parser (`[label](https://...)`) shared across all 3 backends.
- **`media.py`**: Shared `render_pdf_pages()` wrapper around `pdftoppm`.
- **`paths.py`**: Multi-candidate `normalize_path`, `paths_match`, Word/LibreOffice lock-file detection, and `uno_url_to_path` (`url2pathname` + UNC handling).
- **`worker.py`**: Generic `SingleThreadWorker` providing dedicated thread execution, timeout handling, and poisoned-state recovery.

### Backends
- **Headless (`src/headless/` → `DocxEngine`)**: Operates directly on closed `.docx` archives via `python-docx` and `lxml`. `xml_helpers.py` provides ECMA-376 sorting, hyperlink creation, image embedding, and strict content guards (`is_empty_paragraph_xml`, `is_empty_table_xml`, `extract_single_image_from_table_xml`, `is_inside_hyperlink`). `format_table_grid` queries `body.findall("w:tbl")` to match `read_document`'s top-level `doc.tables` indices.
- **Live Microsoft Word (`src/live/` → `LiveWordEngine`)**: Windows COM STA worker with `Application.UndoRecord` single-step undo, Track Changes scoping, `WordOpenXML` single-call reading (`openxml_reader.py` for `outline`, `full`, and `table` modes), inline hyperlink insertion preserving display labels, reusable `insert_word_image_at_range` for `insert_image`/`compose_document`/`mutate_element`, manual page break (`\x0c`) preservation in `remove_empty_paragraphs`, and hyperlink color restoration on `normalize_all_colors_black`.
- **Live LibreOffice Writer (`src/live_lo/` → `LiveLibreOfficeEngine`)**: PyUNO backend that scopes `uno.py`'s global import hook strictly to `com.sun.star.*`, maps Writer styles (`Normal` → `Standard`, `List Bullet` → `List 1`), filters tracked deletions, reads `mode="full"` in document order, preserves hyperlink colors via `normalize_uno_text_keep_links`, supports `type: "image"` in `compose_document` and `mutate_element`, and exports unsaved buffers to PDF via `storeToURL`.

### Server Entry Point (`src/server.py`)
Runs FastMCP over `stdio`, anchors `cwd` to `PROJECT_ROOT`, routes calls via `pick_backend()`, creates timestamped pre-mutation backups (`BACKUP_KEEP = 20`), and exposes the 10 MCP tools. Backup rotation matches the strict timestamp regex `^{stem}_\d{8}_\d{6}_\d{6}{suffix}$` so sibling stems (e.g. `laporan_revisi`) are never pruned by `laporan`.

---

## 4. The 10 MCP Tools

| # | Tool | Purpose | Notable Parameters / Defaults |
|---|------|---------|-------------------------------|
| 1 | [`read_document`](src/server.py) | Inspect outline, full body, single table, or metadata | `mode` (`"outline"`, `"full"`, `"table"`, `"metadata"`), `table_index` |
| 2 | [`compose_document`](src/server.py) | Batch append headings, paragraphs, list items, hyperlinks, tables, images, page breaks | `actions`, `create_if_missing=True` |
| 3 | [`mutate_element`](src/server.py) | Targeted `insert_before`, `insert_after`, `delete`, `replace` at `[p:N]` (incl. `image` & `hyperlink`) | `target_index`, `action`, `content` |
| 4 | [`find_and_replace`](src/server.py) | Search-and-replace across `all`, `body`, `tables`, or `headers_footers` | `find_text`, `replace_text`, `match_case=True`, `scope="all"` |
| 5 | [`set_page_layout`](src/server.py) | Apply margins, paper size, and orientation to all sections | `top_cm`, `bottom_cm`, `left_cm`, `right_cm`, `page_size`, `orientation` |
| 6 | [`update_styles`](src/server.py) | Configure fonts, sizes, line spacing, spacing, bold, and `keep_next` | `styles_config` |
| 7 | [`format_table_grid`](src/server.py) | Normalize borders, shading, padding, `cantSplit`, `tblHeader`, optional alignment | `table_indices`, `header_shading`, `cell_alignment=None` (opt-in) |
| 8 | [`clean_structure`](src/server.py) | Safe empty paragraph/table removal, optional 1×1 image unwrap, break cap, color normalization | `extract_single_image_tables=False`, `max_consecutive_breaks=1`, `normalize_all_colors_black=False`, `dry_run=False` |
| 9 | [`insert_image`](src/server.py) | Embed/replace an image at a paragraph or table cell | `target_index`, `image_path`, `width_inches=6.0`, `mode`, `align`, `table_index`, `row_index`, `col_index` |
| 10 | [`export_pdf`](src/server.py) | Export PDF (live LibreOffice `storeToURL` or headless LibreOffice) and optional PNG renders | `output_dir`, `render_pngs=False`, `dpi=150` |

---

## 5. Presets, Rules, & Skills (`.agents/`)

### Formatting Presets (`.agents/presets/`)
- **`academic-id.yaml`**: A4 portrait, margins 4.0 / 3.0 / 4.0 / 3.0 cm (top/bottom/left/right), Times New Roman 12pt, 1.5 line spacing, justified, `#F2F2F2` table headers.
- **`academic-id-advanced.yaml`**: Extended Indonesian academic hierarchy (H1–H5), bullet indents, pagination controls.
- **`clean-uniform.yaml`**: Uniform 2.54 cm margins, Calibri typography, clean business layout.

### Pipeline (`.agents/rules/document-styling.md`)
```text
1. set_page_layout   -->  Page size, orientation, margins across all sections
2. update_styles     -->  Fonts, sizes, line spacing, keepNext
3. format_table_grid -->  Borders, header shading, cantSplit, tblHeader (cell_alignment only if requested/YAML)
4. clean_structure   -->  Empty paragraphs/tables (preserving math/OLE/fields/breaks), break caps
5. read_document     -->  Verify final structure
```

### Rules & Skills
- **`rules/live-word-mode.md`**: Invariants for editing documents open in Word or LibreOffice.
- **`skills/live-word-editing/`**: Live editing playbook and error catalog.
- **`skills/anti-ai-slop-prose/`**: Opt-in editorial protocol for analytical/technical/academic `.docx` prose (activated only on explicit user request).

---

## 6. Known Limitations & Deferred Backlog

- **`export_pdf` on live Word COM**: Raises `LiveWordError` (`tool_not_yet_live_capable`) when the document is open in Microsoft Word; works via live LibreOffice PyUNO or headless LibreOffice.
- **`extract_single_image_tables`**: Implemented in headless mode only (`default=False`). Not ported to live backends yet.
- **`read_document(mode="metadata")` schema**: Headless returns flat keys (including `created`, `modified`, `revision`, `category`, `comments`); `live` and `live_lo` return nested `properties` without timestamps/revision.
- **Backups copy the on-disk file**: Unsaved edits inside an open desktop session are not captured until saved.
- **`find_and_replace` scope**: Searches body, tables, and headers/footers; footnotes and endnotes are excluded. No `dry_run` mode.
- **Deferred enhancements**: `col_widths` on `format_table_grid`, `scripts/lo-live.ps1` for Windows, `pyproject.toml`/`ruff` checks in CI, and GitHub repository topics.

---

## 7. Setup & Environment Variables

Workspace MCP registration lives in [`.agents/mcp_config.json`](.agents/mcp_config.json). Python version is pinned to **3.11.9** via [`.python-version`](.python-version) (also tested on Linux Python 3.15 with system PyUNO via `venv --system-site-packages`).

### Packaging Layout (`src/docx_pilot/`) & `0.1.x` Shims
Core code lives under `src/docx_pilot/` (installed via `pyproject.toml`, exposing the `docx-pilot` console script). Thin forwarding shims remain at `src/server.py`, `src/oxml_engine.py`, and `src/live_engine.py` for `0.1.x` compatibility (emitting `DeprecationWarning`, scheduled for removal in `0.2.0`).

### Environment Variables

| Variable | Values / Default | Purpose |
|----------|------------------|---------|
| `WORD_BACKEND` | `auto` (default), `live`, `headless` | Backend routing mode. `live` errors if the file is not open in Word or LibreOffice. |
| `DOCX_PILOT_WORKSPACE` | optional directory | Base directory for resolving relative paths. Without it, relative paths raise `ValueError`. |
| `DOCX_PILOT_BACKUP_DIR` | optional directory | Override backup location outside `documents/` (filenames include an 8-char path hash to prevent collisions). |
| `LIVE_CALL_TIMEOUT` | seconds, default `20` | Per-call worker timeout before entering poisoned state. |
| `LIVE_EXPORT_TIMEOUT` | seconds, default `120` | Timeout for live Word COM and LibreOffice PyUNO PDF exports. |
| `LO_UNO_URL` | optional UNO URL | Explicit LibreOffice UNO connection string. |
| `LO_UNO_HOST` | default `127.0.0.1` | LibreOffice UNO listener host. |
| `LO_UNO_PORT` | default `2002` | LibreOffice UNO listener port. |
| `LO_UNO_PYTHONPATH` | optional path | Custom directory containing system `uno.py`. |

### Dependencies ([`requirements.txt`](requirements.txt))
- `fastmcp>=0.4.0`
- `python-docx>=1.1.2`
- `pydantic>=2.0.0`
- `lxml>=5.0.0`
- `pytest>=8.0.0`
- `pyyaml>=6.0`
- `pywin32>=306; sys_platform == 'win32'`

For live LibreOffice editing on Linux, launch Writer with [`scripts/lo-live.sh`](scripts/lo-live.sh) before opening the document.

---

## 8. Testing & CI

### GitHub Actions ([`.github/workflows/ci.yml`](.github/workflows/ci.yml))
- **`linux-tests`** (`ubuntu-latest`): Installs `libreoffice-writer`, `python3-uno`, `poppler-utils`, creates `.venv --system-site-packages`, and runs `.venv/bin/pytest -v`.
- **`windows-headless`** (`windows-latest`, Python 3.11): Runs `pytest -m "not live" -v`.

### Local Commands
```bash
# Linux (headless + live LibreOffice PyUNO + PDF export)
.venv/bin/pytest -v
```
```powershell
# Windows headless only (no Word required)
.venv\Scripts\python.exe -m pytest -m "not live" -v

# Windows full suite (with Microsoft Word running)
.venv\Scripts\python.exe -m pytest -v -s -rs
```

### Latest Verified Counts (`234d000`, PR #8)
- **Windows (live Word running):** `90 passed, 0 failed, 11 skipped` (1,000-paragraph live Word COM outline median `0.146s`, budget `2.0s`; 11 skipped = LibreOffice/PyUNO tests).
- **Linux (LibreOffice + PyUNO):** `82` active tests passing (`16` skipped = Windows-only Word COM tests); CI `linux-tests` and `windows-headless` green.

---

## 9. Demo

Run [`demo.py`](demo.py) for an end-to-end headless walkthrough (creating `documents/demo_document.docx`, reading the 0-based outline, mutating paragraphs, running `find_and_replace`, and verifying output):
```bash
.venv/bin/python demo.py
```
