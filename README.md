# docx-pilot: Multi-Backend DOCX FastMCP Server

A high-performance, token-efficient Model Context Protocol (MCP) server for inspecting, generating, styling, exporting, and surgically mutating `.docx` documents directly from Antigravity IDE.

Featuring a **transparent multi-backend architecture**, `docx-pilot` automatically detects whether a document is open in **Microsoft Word (Windows COM)** or **LibreOffice Writer (PyUNO)** for real-time live editing with Track Changes and single-step `Ctrl + Z` undo, falling back cleanly to a schema-safe **Headless (`python-docx` + `lxml`)** backend when closed.

---

## Highlights

* **Consolidated 10-Tool Architecture**: Full document lifecycle—outline/full/table/metadata inspection, batch composition with native hyperlinks, surgical DOM mutations, scoped find-and-replace, section/page layout, ECMA-376 style updates, table grid normalization, structural hygiene, inline image embedding, and PDF/PNG export.
* **Transparent Multi-Backend (Live Word COM + Live LibreOffice UNO + Headless)**:
  * **Live Word Backend (`LiveWordEngine`)**: Attaches via Windows COM (`pywin32`) to an active Microsoft Word session. Content edits run under Word's native Track Changes (`TrackRevisions`), and every tool call is grouped into a single `Ctrl + Z` step (`UndoRecord`).
  * **Live LibreOffice Backend (`LiveLibreOfficeEngine`)**: Attaches via PyUNO (`uno`) to an active LibreOffice Writer session launched with a UNO listener (`scripts/lo-live.sh`). Matches Word's Track Changes (`RecordChanges`) and single-step `Ctrl + Z` (`UndoManager`), plus live `insert_image` and live buffer `export_pdf` via `storeToURL`.
  * **Headless Backend (`DocxEngine`)**: Static on-disk manipulation via `python-docx` and `lxml` with ECMA-376 child element ordering (`STYLE_ORDER`, `PPR_ORDER`, `RPR_ORDER`).
* **Single-Call `WordOpenXML` Fast Reader**: In live Microsoft Word mode, `read_document` (`outline`, `full`, and `table`) fetches Flat OPC XML in **one COM call** (`doc.Content.WordOpenXML`) and parses locally with `lxml`, cutting 1,000-paragraph outline latency from `2.238s–2.715s` to `0.239s` median (~9.4×–11.4× faster) with automatic COM fallback.
* **Shared Concurrency & Safety Nets**: Reusable `SingleThreadWorker` (`ComWorker` & `UnoWorker`) with 20s timeout against modal dialogs, poisoned-state fast-failing, cross-platform lock-file detection (`~$*` and `.~lock.*#`), and automatic pre-mutation backups in `documents/.backups/` (latest 20 per file stem).
* **Native Hyperlinks & Conservative Parsing**: Supports `{"type": "hyperlink", "text": "...", "url": "..."}` and inline `[label](https://...)` links across all three backends without misparsing literal brackets like `[p:0]`.
* **Strict 0-Based Coordinate Indexing**: All paragraph (`[p:N]`), table (`[table:N]`), row, and column identifiers are strictly 0-based across every backend, excluding tracked-deleted paragraphs from `[p:N]` numbering.
* **Document-Order Outline Parity**: Interleaves headings, body paragraphs, and tables in document order with a shared `OUTLINE_LINE_LIMIT = 40` cap across Headless, Word COM, and LibreOffice UNO.
* **Python 3.11+ Runtime & CI**: Targets Python 3.11+ on Windows (pre-built wheels for `lxml`, `python-docx`, `pywin32`) and matches the system Python minor version on Linux when using LibreOffice PyUNO. Automated GitHub Actions CI covers Linux headless + PyUNO + PDF export and Windows non-COM suites.

---

## Directory Structure

```text
docx-pilot/
├── .agents/                                # Antigravity agent config, presets, rules & skills
│   ├── mcp_config.json                     # Workspace-level MCP registration
│   ├── presets/                            # Standardized YAML formatting profiles
│   │   ├── academic-id.yaml                # Indonesian academic format (A4, 4-4-3-3 cm)
│   │   ├── academic-id-advanced.yaml       # Extended academic preset with pagination & hygiene
│   │   └── clean-uniform.yaml              # Clean uniform business styling profile
│   ├── rules/                              # Agent behavioral and orchestration rules
│   │   ├── document-styling.md             # 5-step styling pipeline rule
│   │   └── live-word-mode.md               # Live Word / LibreOffice Writer editing rules
│   └── skills/
│       ├── anti-ai-slop-prose/             # Opt-in technical/academic DOCX prose protocol
│       └── live-word-editing/              # Live editing playbook & COM/UNO error catalog
├── .github/workflows/
│   └── ci.yml                              # GitHub Actions (Linux full + Windows non-COM)
├── documents/                              # Working folder for .docx files (gitignored)
│   └── .backups/                           # Pre-mutation backups (latest 20 per stem)
├── scratch/                                # Scratch scripts & rendered previews (gitignored)
├── scripts/
│   └── lo-live.sh                          # Launcher for LibreOffice Writer with UNO socket
├── src/
│   ├── core/                               # Shared constants, exceptions, paths, links, media, worker
│   ├── headless/                           # DocxEngine mixins (read, edit, format, media, xml_helpers)
│   ├── live/                               # LiveWordEngine (Windows COM + OpenXML fast reader)
│   ├── live_lo/                            # LiveLibreOfficeEngine (PyUNO worker, undo, mixins)
│   ├── live_engine.py                      # Backward-compatibility facade for LiveWordEngine
│   ├── oxml_engine.py                      # Backward-compatibility facade for DocxEngine
│   └── server.py                           # FastMCP entry point exporting the 10 tools
├── tests/
│   ├── test_mutations.py                   # Headless compose, read, and DOM mutation tests
│   ├── test_new_tools.py                   # Layout, styles, tables, and hygiene tests
│   ├── test_linux_port.py                  # Lock-file, image, Word live guard, and PDF export tests
│   ├── test_live_worker.py                 # ComWorker safety, timeout, and routing tests
│   ├── test_live_engine.py                 # Live Word COM integration tests (13 tests)
│   ├── test_live_outline_perf.py           # WordOpenXML outline parity, redline, and perf tests
│   ├── test_gate_2_parity.py               # Live Word vs Headless Gate 2 parity test
│   ├── test_outline_parity.py              # Live Word vs Headless outline parity & perf tests
│   ├── test_uno_worker.py                  # UnoWorker, URL routing, and mocked Word insert_image tests
│   ├── test_uno_engine.py                  # Live LibreOffice UNO integration & parity tests (8 tests)
│   └── test_polish_features.py             # Hyperlinks, cell_alignment, break caps, full/table OpenXML tests
├── demo.py                                 # Self-contained end-to-end demo script
├── pytest.ini                              # Pytest configuration and markers
├── requirements.txt                        # Runtime and test dependencies
├── README.md                               # Public-facing documentation
└── WORKSPACE.md                            # Architecture guide
```

> **Package install (0.1.0+):** `pip install -e ".[dev]"` (or `uvx --from git+https://github.com/TheBarli/docx-pilot.git docx-pilot` for headless/Word COM — note `uvx` isolated environments do not include system PyUNO). Existing `python src/server.py` configs remain supported during `0.1.x` via a deprecated forwarding shim (removed in `0.2.0`).

---

## Multi-Backend Architecture & Routing

Every MCP call routes automatically through `pick_backend(file_path, tool_name, is_mutation)`:

```text
Tool Invocation (file_path)
          │
          ▼
   pick_backend()
   ├── 1. Env WORD_BACKEND == "headless" ────────────────────────► Headless
   │      (WORD_BACKEND="live" forces live; raises if not open)
   ├── 2. Windows + Word COM document matched ───────────────────► Live COM (Word)
   ├── 3. LibreOffice UNO listener + Writer document matched ────► Live UNO (LibreOffice)
   ├── 4. Lock file found (~$* or .~lock.*#) but unattached ─────► Reject mutating / Headless read
   └── 5. Default fallback ──────────────────────────────────────► Headless
```

### Response Contract
* **String dumps**: Prefixed with `[backend: live]\n` or `[backend: headless]\n`.
* **JSON / Dictionaries**: Annotated with `"backend": "live"` or `"backend": "headless"`; live calls also include `"live_engine": "word"` or `"live_engine": "libreoffice"`.

### Live Tracking & Undo Policies
| MCP Tool | Word COM | LibreOffice UNO | Tracking Mode | Undo Scope |
|:---|:---:|:---:|:---:|:---:|
| `read_document` | ✅ (OpenXML fast path) | ✅ | Read-only | N/A |
| `compose_document` | ✅ | ✅ | Untracked | 1 `Ctrl + Z` step |
| `mutate_element` | ✅ | ✅ | **Tracked** | 1 `Ctrl + Z` step |
| `find_and_replace` | ✅ | ✅ | **Tracked** | 1 `Ctrl + Z` step |
| `set_page_layout` | ✅ | ✅ | Untracked | 1 `Ctrl + Z` step |
| `update_styles` | ✅ | ✅ | Untracked | 1 `Ctrl + Z` step |
| `format_table_grid` | ✅ | ✅ | Untracked | 1 `Ctrl + Z` step |
| `clean_structure` | ✅ (`dry_run`, breaks*) | ✅ (`dry_run`, breaks*) | Mixed | 1 `Ctrl + Z` step |
| `insert_image` | ✅ | ✅ | **Tracked** | 1 `Ctrl + Z` step |
| `export_pdf` | Guarded (`LiveWordError`) | ✅ (live `storeToURL`) | Read-only | N/A |

*\*Note: `max_consecutive_breaks` runs in all backends; `extract_single_image_tables` is supported in headless mode only.*

---

## Available MCP Tools

### 1. `read_document`
Inspects document structure, outline, tables, or metadata with 0-based indexing.
```python
read_document(
    file_path: str,
    mode: Literal["outline", "full", "table", "metadata"] = "full",
    table_index: Optional[int] = None,
) -> str | dict
```

### 2. `compose_document`
Appends a batch of elements in a single round-trip:
```python
compose_document(
    file_path: str,
    actions: list[dict],
    create_if_missing: bool = True,
) -> dict
```
Supported action types:
* `{"type": "heading", "text": "...", "level": 1}` (levels 1–9)
* `{"type": "paragraph", "text": "... [label](https://...)", "style": "Normal", "bold": False, "italic": False}`
* `{"type": "list_item", "text": "...", "style": "List Bullet"}`
* `{"type": "hyperlink", "text": "...", "url": "https://..."}`
* `{"type": "table", "headers": ["Col 0", "Col 1"], "rows": [["val0", "val1"]], "style": "Table Grid"}`
* `{"type": "image", "image_path": "...", "width_inches": 6.0, "align": "center"}` (headless & LibreOffice UNO)
* `{"type": "page_break"}`

### 3. `mutate_element`
Performs surgical mutations at a 0-based body paragraph index (`[p:N]`). Supports `paragraph`, `list_item`, `heading`, `hyperlink`, `table`, and inline markdown links (`[label](https://...)`).
```python
mutate_element(
    file_path: str,
    target_index: int,
    action: Literal["insert_before", "insert_after", "delete", "replace"],
    content: Optional[dict] = None,
) -> dict
```

### 4. `find_and_replace`
Global or scoped text replacement across document body, tables, and headers/footers.
```python
find_and_replace(
    file_path: str,
    find_text: str,
    replace_text: str,
    match_case: bool = True,
    scope: Literal["all", "body", "tables", "headers_footers"] = "all",
) -> dict
```

### 5. `set_page_layout`
Modifies margins, paper size (`letter`, `a4`, `legal`), and orientation across all `<w:sectPr>` sections (headless/Word) or active `PageStyles` (LibreOffice).
```python
set_page_layout(
    file_path: str,
    top_cm: float = 2.54,
    bottom_cm: float = 2.54,
    left_cm: float = 2.54,
    right_cm: float = 2.54,
    page_size: Literal["letter", "a4", "legal"] = "letter",
    orientation: Literal["portrait", "landscape"] = "portrait",
) -> dict
```

### 6. `update_styles`
Updates font family, size, bold/italic, color, line spacing, space before/after, alignment (including `"both"`/`"justify"`), and `keep_next` on document styles.
```python
update_styles(
    file_path: str,
    styles_config: dict[str, dict],
) -> dict
```

### 7. `format_table_grid`
Normalizes borders, row pagination (`cantSplit`), repeat headers (`tblHeader`), header shading, cell font, and optional `cell_alignment` (opt-in; defaults to `None` so existing alignment is preserved unless requested or specified in a YAML preset).
```python
format_table_grid(
    file_path: str,
    table_indices: Optional[list[int]] = None,
    border_sz: int = 4,                         # 1/8 pt units (4 = 0.5 pt)
    border_color: str = "000000",
    header_shading: Optional[str] = "F2F2F2",
    cant_split: bool = True,
    repeat_header: bool = True,
    font_name: Optional[str] = "Times New Roman",
    font_size_pt: Optional[float] = 11.0,
    cell_alignment: Optional[Literal["left", "center", "right", "justify", "both"]] = None,
) -> dict
```

### 8. `clean_structure`
Removes empty paragraphs and empty tables, caps consecutive page breaks (`max_consecutive_breaks`), optionally normalizes all colors to `#000000`, and extracts single-image container tables (headless only). Supports `dry_run=True`.
```python
clean_structure(
    file_path: str,
    remove_empty_paragraphs: bool = True,
    remove_empty_tables: bool = True,
    extract_single_image_tables: bool = True,
    max_consecutive_breaks: int = 1,
    normalize_all_colors_black: bool = False,
    dry_run: bool = False,
) -> dict
```

### 9. `insert_image`
Embeds an inline image into a body paragraph (`replace`, `insert_before`, `insert_after`) or table cell across Headless, Live Word COM, and Live LibreOffice UNO backends.
```python
insert_image(
    file_path: str,
    target_index: int = 0,
    image_path: str = "",
    width_inches: Optional[float] = 6.0,
    mode: Literal["replace", "insert_before", "insert_after"] = "replace",
    align: Optional[str] = "center",
    table_index: Optional[int] = None,
    row_index: int = 0,
    col_index: int = 0,
) -> dict
```

### 10. `export_pdf`
Exports a `.docx` to PDF via LibreOffice (`storeToURL` directly from the live buffer when open in LibreOffice UNO, or `soffice --headless --convert-to pdf` when closed; raises `LiveWordError` when open in Microsoft Word) and optionally renders page PNGs via `pdftoppm`.
```python
export_pdf(
    file_path: str,
    output_dir: Optional[str] = None,
    render_pngs: bool = False,
    dpi: int = 150,
) -> dict
```

---

## Formatting Presets & Styling Pipeline

Standardized YAML presets live under `.agents/presets/`:
* **`academic-id.yaml`**: Indonesian academic format (A4, 4-4-3-3 cm margins, Times New Roman 12pt, 1.5 line spacing, 0.5pt borders).
* **`academic-id-advanced.yaml`**: Extended academic profile with pagination and hygiene controls.
* **`clean-uniform.yaml`**: General clean business profile.

Recommended styling sequence:
1. `set_page_layout` → margins, paper size, orientation.
2. `update_styles` → fonts, sizes, line spacing, `keep_next`.
3. `format_table_grid` → borders, shading, `cantSplit`, `tblHeader`, optional `cell_alignment`.
4. `clean_structure` → preview with `dry_run=True`, then execute with `dry_run=False`.
5. `read_document(mode="metadata")` (and optionally `export_pdf(..., render_pngs=True)` for visual check).

---

## Environment Variables & Live LibreOffice Setup

| Variable | Values / Default | Effect |
|:---|:---|:---|
| `WORD_BACKEND` | `auto` (default), `live`, `headless` | Controls backend routing. `live` raises `LiveWordError` if the document is not open in Word or LibreOffice UNO. |
| `LIVE_CALL_TIMEOUT` | seconds, default `20` | Per-call COM/UNO timeout before marking the worker poisoned. |
| `LO_UNO_HOST` | hostname/IP, default `127.0.0.1` | Host for LibreOffice Writer UNO socket listener. |
| `LO_UNO_PORT` | port, default `2002` | Port for LibreOffice Writer UNO socket listener. |
| `LO_UNO_URL` | full `uno:...` URL | Overrides `LO_UNO_HOST` and `LO_UNO_PORT`. |
| `LO_UNO_PYTHONPATH` | directory path | Optional extra path to probe for system `uno.py`. |

### Launching LibreOffice for Live Editing (Linux)
```bash
./scripts/lo-live.sh path/to/document.docx
```

---

## Antigravity IDE Integration

### Workspace Registration (`.agents/mcp_config.json`)
```json
{
  "mcpServers": {
    "word-docx": {
      "command": "python",
      "args": ["src/server.py"],
      "env": {
        "PYTHONUNBUFFERED": "1"
      }
    }
  }
}
```
> If your IDE does not activate `.venv` automatically, point `"command"` to `<repo-path>/.venv/Scripts/python.exe` (Windows) or `<repo-path>/.venv/bin/python` (Linux) in your global `~/.gemini/config/mcp_config.json`.

---

## Testing & CI

```bash
# Linux (with LibreOffice + poppler-utils installed; 73 passed, 15 Windows COM tests skipped)
.venv/bin/pytest -v

# Windows (with Microsoft Word running)
.venv\Scripts\python.exe -m pytest -v

# Non-COM suite (headless + worker + OpenXML reader tests)
pytest -m "not live" -v

# Self-contained demo
python demo.py
```

Automated GitHub Actions CI ([.github/workflows/ci.yml](.github/workflows/ci.yml)) runs:
* **`linux-tests`** (`ubuntu-latest`): full headless, LibreOffice PyUNO live integration, and PDF/PNG export suite.
* **`windows-headless`** (`windows-latest`): non-COM suite (`pytest -m "not live" -v`).

---

## License

This project is licensed under the MIT License. See [LICENSE](LICENSE) for details. Third-party notices are documented in [THIRD_PARTY_NOTICES.md](THIRD_PARTY_NOTICES.md).
