# Systematic Office Editing Benchmark Plan (`C × M × P`)

> **Status**: Frozen Benchmark Specification v1.0.0  
> **Baseline Commit**: `22265039` (`feat/systematic-office-editing`, post PR #364 `feat/browser-office-agent`)  
> **Frozen Corpus**: [`tests/editing-benchmark-corpus/`](../../tests/editing-benchmark-corpus/)  
> **Deterministic Generator**: [`scripts/fixtures/generate-editing-benchmark-corpus.mjs`](../../scripts/fixtures/generate-editing-benchmark-corpus.mjs)  
> **Automated Harness**: `scripts/ci/evaluate-editing-benchmark.mjs` & `scripts/ci/verify-office-com-roundtrip.ps1`

This document defines the industry benchmark, internal sleeping-capability audit, quantitative three-dimensional evaluation framework (**Coverage × Completeness × Precision**), frozen editing benchmark corpus, and GO release gates governing systematic browser-side Office editing across **DOCX, XLSX, PPTX, OFD, and PDF**.

---

## Section 1 — Industry & Internal Investigation

### 1.1 External Benchmark References

#### A. OfficeCLI (`iOfficeAI/OfficeCLI`)
OfficeCLI establishes the gold-standard **3-layer agentic editing grammar** for token-efficient OOXML automation:

| Layer | Pattern | Key Semantics | Takeaway for `@arcships/office-agent` |
| --- | --- | --- | --- |
| **L1 — Path/CSS Query** | `query` / `get` | Selector-driven read (e.g., `p:contains(Appendix)`, `Summary!B2:B5`, `slide[2] shape`) avoiding full-document dumps | Expose unified `office/query` & `office/get` over existing object indexes |
| **L2 — Universal Verbs** | `add` / `set` / `remove` / `move` / `swap` / `batch` | Relative anchors (`--before`, `--after find:keyword`, `--from`), atomic multi-op batching with rollback | Expose `office/mutate` & `office/batch` bridging format-native transactions |
| **L3 — Raw XML Escape Hatch** | `raw` / `raw-set` | Direct part-level XML read/patch for edge-case OOXML features not yet wrapped in L2 | Expose `office/rawGet` & `office/rawSet` gated by XML well-formedness + path traversal + OFD seal policy guards |
| **Template Merge** | `merge {{key}}` | Split-run safe placeholder substitution and table-row repeat blocks (`{{#items}}...{{/items}}`) | Crucial for Word/PowerPoint/OFD templates where formatting splits `{{key}}` across multiple `<w:r>` runs |
| **"AI Eyes" Self-Check Loop** | `validate` + `view html/screenshot` | Schema/relationship validation paired with rendered visual preview for closed-loop agent repair | Expose `office/validate` (typed rule codes) + `office/capturePreview` (real PNG bytes + bounding boxes) |
| **Self-Discovery** | `help <format> <elem> --json` | Compact, machine-readable schema discovery to minimize prompt token cost | Expose `office/describe` with `compact: true` mode |

#### B. GenOffice (`genspark-ai/genoffice`)
GenOffice highlights **byte-level fidelity and structured creation**:
- **Surgical Byte-Preserving Block Patching**: Untouched ZIP entries (`docProps/custom.xml`, `word/styles.xml`, `word/footer1.xml`, untouched `xl/worksheets/sheet4.xml`, untouched `ppt/slides/slide3.xml`, `OFD.xml`, `PublicRes.xml`) MUST remain **100% byte-for-byte identical (matching SHA-256)** across targeted edits.
- **Structured Creation (`create`)**: Direct synthesis from clean agent-friendly payloads: Markdown → DOCX, JSON/table schema → XLSX, slide outline → PPTX.
- **Visual & Reviewable Diffs**: Every mutation maps cleanly to `review` mode proposals (accept/reject) or `immediate` mode with atomic undo/redo.
- **Watermark & Multi-Transport Exposure**: Unified MCP/CLI transport parity — our browser runtime already matches this with 6 browser transports.

#### C. Academic & Industry Evaluation Suites

| Suite | Primary Metric | Key Design Adopted Here |
| --- | --- | --- |
| **SpreadsheetBench** | **100% Modification Cells** + **≥99.8% Regression Cells** + visual chart judge | Our XLSX oracle checks every target cell against MS Excel 16.0 COM `CalculateFullRebuild()` within `±1e-9` AND asserts untouched `AuditUntouched` regression sheet stays exact (100% target). |
| **OfficeBench** | Multi-step workflow **Pass Rate** | Our `M4` pillar runs compound 8–12-step workflows combining read → mutate → review/reject → review/accept → undo/redo → export (`T08`, `T16`, `T22`). |
| **PPTEval** | Content / Design / Coherence + **zero overflow/overlap** | Our `P4` pillar uses `audit_layout` to enforce zero shape collisions/out-of-bounds EMU geometry (`F08` fault fixture tests detection recall). |

---

### 1.2 Internal Sleeping-Capability Inventory (Baseline @ `22265039`)

Empirical static audit of the repository shows **58 Agent tools currently exposed** across the 5 formats (`DOCX 11`, `XLSX 11`, `PPTX 17`, `OFD 8`, `PDF 11`), while dozens of mature, production-grade editing functions already exist inside `packages/*` but remain **unwired ("sleeping")** from the Agent tool layer:

| Format / Layer | Currently Exposed Agent Tools | Audited Source Inventory | Referenced in Agent Layer | Sleeping Gap | High-Value Sleeping Capabilities |
| --- | --- | --- | --- | --- | --- |
| **DOCX** (`@arcships/docx-core`) | **11 tools**: `read_document_outline`, `read_paragraphs`, `read_table`, `replace_paragraph_text`, `insert_paragraph`, `delete_paragraph`, `format_text_range`, `edit_table_cells`, `insert_table_row`, `add_comment`, `set_form_field` | `src/editor/*-ops.ts` (7 files, **44** exported fns) + `byte-preserving-export.ts` (5 exports) | **2 / 44** (`addDocumentComment`, `replyToDocumentComment`) | **42 sleeping** (95% direct unwired) | `resolveDocumentComment`, `deleteDocumentComment`, `setPageMargins`, `setPageSize`, `setSectionColumns`, `addHeaderFooter`, `insertSectionBreak`, `deleteSectionBreak`, `duplicateParagraph`, `setParagraphHeading`, `setParagraphAlignment`, `toggleRunStyleFlag`, `setRunHighlight`, `setRunColor`, `replaceTextInDocxParagraphs`, `updateTableCellParagraphTextRecursive`; missing `merge_template` (`{{key}}`), `createDocxFromMarkdown` |
| **XLSX — Authoring** (`@arcships/xlsx-core`) | **11 tools**: `read_workbook_summary`, `read_range`, `write_cells`, `format_range`, `apply_conditional_heatmap`, `insert_or_update_chart`, `create_table`, `set_data_validation`, `set_freeze_panes`, `add_comment`, `set_cell_image` | `src/authoring/*.ts` (7 files, **27** key exported fns) + `src/charts` (13 re-export groups) | **7 / 27** (`setWorkbookFreezePanes`, `setWorkbookCellComment`, `addWorkbookConditionalFormatRule`, `setWorkbookDataValidation`, `addWorkbookTable`, `mergeWorkbookSheetAuthoringAssets`, `normalizeWorkbookDefinedNames`) | **20 sleeping** (74% unwired) | `applyWorkbookAutoFilterOverrides`, `setWorkbookPageSetup`, `setWorkbookCellHyperlink`, `update/delete/replaceWorkbookConditionalFormatRule`, `updateWorkbookConditionalFormatSqrefs`, `replaceWorkbookDataValidations`, `delete/updateWorkbookTable`, `readWorkbookSheetAuthoringState`, `applyWorkbookSheetOrder`, `applyWorkbookSheetRename`, `renameSheetInFormula`, `shiftWorkbookSheetStructure`, `applyWorkbookDefinedNames`, `readWorkbookDefinedNames`, `applyWorkbookSheetVisibility` |
| **XLSX — WASM** (`@arcships/duke-sheets-wasm`) | *(delegated via session driver)* | `dist/duke_sheets_wasm.d.ts` (**27** `Workbook` + **45** `Worksheet` methods) | **3 / 29** key authoring methods (`calculate`, `getFormulaAt`, `usedRange`) | **26 / 29 sleeping** (90% unwired) | `addSheet`, `removeSheet`, `defineName`, `getNamedRange`, `upsertPivotTable`, `removePivotTable`, `refreshPivotTable`, `createPivotChart`, `updatePivotChart`, `pivotDrillDown`, `syncFormControls`, `mergeCells`, `unmergeCells`, `setColumnWidth`, `setRowHeight`, `setProtection`, `setProtectedRanges`, `setWorkbookProtection`, `saveCsvString`, `saveXlsbBytes`, `saveXlsxBytesEncrypted`, `saveXlsBytesEncrypted`, `getCommentAt`, `getHyperlinkAt`, `getRichTextAt`, `getMergeSpan` |
| **PPTX** (`@arcships/pptx-core`) | **17 tools**: `read_deck_outline`, `read_slide`, `audit_layout`, `add_slide`, `delete_slide`, `reorder_slides`, `add_textbox`, `add_shape`, `add_table`, `update_element_text`, `update_element_geometry`, `update_element_style`, `update_table_cell`, `update_chart_data`, `delete_element`, `run_layout_script`, `land_generated_pages` | `src/editor/*.ts` (**18** key editor helpers) | **8 / 18** (`createBlankPptxSlide`, `createTextboxElement`, `createShapeElement`, `createTableElement`, `createChartElement`, `auditPptxSlideLayout`, `auditPptxDeckLayout`, `runSafeLayoutScript`) | **10 sleeping** (56% unwired) | `createBlankPptxDeck` (lifecycle `create`), `createImageElement`, `exportPptxDeckBytes` (direct dirty-slide API), `serializeChartPartXml`, `resolveEditorElementByObjectKey`, `resolveEditorElementByLocator`, EMU/px/pt converters; missing speaker notes editing, slide duplication, deck `merge_template`, `search_replace_deck` |
| **OFD** (`@arcships/ofd-core`) | **8 tools**: `read_ofd_outline_and_tags`, `read_ofd_page_text`, `highlight_ofd_region`, `add_ofd_comment`, `insert_ofd_freetext`, `place_ofd_stamp`, `redact_ofd_region`, `replace_ofd_text_object` | `src/*.ts` (**17** key core helpers) | **2 / 17** (`exportOfdAsPdf`, `createOfdDocumentModel`) *(note: `export-ofd.ts` enforces seal protection & `agent/index.ts` handles `POLICY_DENIED`)* | **15 sleeping** (88% unwired) | `verifyOfdSeals` tool, `decodeSeSeal`, `parseAsn1Der`, `resolveCGTransformText`, `sha256Hex`, geometry/CTM helpers (`applyCtm`, `composeOptionalCtm`, `rectsIntersect`), `unzipOfdSafe`, `zipOfdEntries`; missing `merge_ofd_template` |
| **PDF** (`@arcships/vue-pdf`) | **11 tools**: `read_pdf_outline`, `read_page_text`, `list_annotations`, `list_form_fields`, `highlight_text_range`, `add_review_comment`, `insert_free_text`, `add_shape_annotation`, `fill_form_fields`, `mark_redaction`, `apply_redactions` | `src/pdf/*.ts` (**17** key PDF helpers) | **2 / 17** (`resolveTextRangeRects`, `savePdfBytesToLocal`) | **15 sleeping** (88% unwired) | `mapPdfBookmarks`, `readPdfPageLabels`, `mapPdfAnnotationObjects`, `resolvePdfLinkUrl`, `hasPdfByteRangeSignature`, `appendPdfIncrementalUpdate`, `hasMissingCjkCandidateGlyphs`, `findUnrenderedCjkGlyphs`, `compositeUnrenderedCjkGlyphs`, `createPdfObjectRegistry`, `resolvePdfReference`, `describePdfReference` |
| **Runtime & Bridge** (`@arcships/office-agent`) | **15 RPC methods**: `listSessions`, `openSession`, `closeSession`, `getState`, `listTools`, `callTool`, `applyTransaction`, `acceptProposal`, `rejectProposal`, `acceptAllProposals`, `rejectAllProposals`, `undo`, `redo`, `exportBytes`, `exportOfdAsPdf` | `src/transports/index.ts` (**6 transports**: MCP, WebMCP, WS, postMessage/MessagePort, BroadcastChannel, GlobalHandle) | **6 / 6 transports wired**; **15 RPCs wired** | **7 new RPCs needed** | `office/query`, `office/get`, `office/mutate`, `office/batch`, `office/rawGet`, `office/rawSet`, `office/extractContent`, `office/validate`, `office/capturePreview`, `office/describe` |

> **Key Quantification**: Across the 6 audited internal helper groups (**152** key functions/methods), only **24 (15.8%)** are directly referenced by the Agent tool/session layers — leaving **128 (84.2%) sleeping capabilities** ready to be awakened without inventing new low-level engines or adding third-party dependencies!

*(Note: `packages/docx-core/src/agent/tools.ts` mutates `DocModel` directly for paragraph/table/style operations using `src/engine/*` helpers rather than importing `*-ops.ts`, so the functional DOCX gap is focused on page setup, headers/footers, section breaks, comment reply/resolve/delete, search/replace, template `merge {{key}}`, and Markdown creation.)*

---

## Section 2 — Quantitative 3D Evaluation Framework (`C × M × P`)

Every evaluation run produces three normalized scores from `0%` to `100%` alongside per-format and per-task breakdowns.

### 2.1 Coverage (`C-Score`, 0–100%)

Weighted capability matrix defined in [`tests/editing-benchmark-corpus/capabilities.json`](../../tests/editing-benchmark-corpus/capabilities.json) (**29 probe items**). Each item is scored strictly on **`{0, 0.5, 1.0}`**:
- **`1.0`**: All declared probe symbols/tools/RPCs/transports exist and pass smoke probe.
- **`0.5`**: Partial availability (at least 1 declared probe symbol exists, or stub/partial format coverage).
- **`0.0`**: Missing / not implemented.

| Category | Weight | Scope | Item Count |
| --- | --- | --- | --- |
| **`C1` — Lifecycle** | **20%** | `openOfficeSession` (50+ formats + iWork), `create` (DOCX/XLSX/PPTX), `merge_template`, `extractContent`, `exportBytes` / `exportOfdAsPdf` | 7 |
| **`C2` — 3-Layer Editing** | **50%** | L1 `query`/`get` (5%), L2 `mutate`/`batch` (5%), L3 `rawGet`/`rawSet` (4%), Core + Deep Format Tools across DOCX (8%), XLSX (8%), PPTX (8%), OFD (6%), PDF (6%) | 13 |
| **`C3` — Self-Check & Discovery** | **18%** | `validate` (7%), `capturePreview` (6%), `describe` / compact JSON mode (5%) | 3 |
| **`C4` — 6 Browser Transports** | **12%** | MCP, WebMCP, WebSocket, postMessage/MessagePort, BroadcastChannel, GlobalHandle (2% each) | 6 |
| **Total** | **100%** | — | **29** |

Formula: `C-Score = (Σ (item.weight × item.score) / Σ item.weight) × 100`.

### 2.2 Completeness (`M-Score`, 0–100%)

Measures end-to-end behavioral robustness across six dimensions:

| Dimension | Definition | Verification Method |
| --- | --- | --- |
| **`M1` — Dual-Mode Editing** | Both `review` (proposal queue, `acceptProposal`, `rejectProposal`, `acceptAll`, `rejectAll`) and `immediate` modes work cleanly across all 5 formats | `T04`, `T08`, `T16`, `T22`, `T27` |
| **`M2` — Atomic `undo`/`redo`** | Single-step and multi-step `undo()` / `redo()` restore exact document state without orphaned XML/formula caches | `T08`, `T16`, `T22` |
| **`M3` — Concurrency & Atomicity** | `expectedRevision` mismatch returns `REVISION_CONFLICT` with zero mutation; FIFO per-session queue; `office/batch` rolls back completely on failure | `T15`, `T35` |
| **`M4` — Compound Workflows** | Multi-step 8–12-step real-world editing flows (read → edit → reject → edit → comment → accept → undo → redo → export) | `T08`, `T16`, `T22` |
| **`M5` — Negative / Security / Boundary** | OFD seal tamper blocked (`POLICY_DENIED`), malformed XML rejected (`VALIDATION_FAILED`), ZIP path traversal blocked (`POLICY_DENIED`), unauthorized `postMessage` origin rejected (`UNAUTHORIZED`), `readOnly` policy enforced (`POLICY_DENIED`) | `T25`, `T36` + corrupted/encrypted corpus files |
| **`M6` — Browser Memory Stability** | 20× open/edit/export/dispose lifecycle yields zero WASM/PDFium worker leaks, zero lingering listeners, `0` console/page/network errors | Live Chromium harness |

### 2.3 Precision (`P-Score`, 0–100%)

Measures correctness, safety, fidelity, and diagnostic power:

| Dimension | Requirement | Hard Target |
| --- | --- | --- |
| **`P1` — Target Accuracy** | DOCX UTF-16 CJK+emoji offsets & 3-run split `{{key}}` merge; XLSX target cells + formula recalc vs MS Excel 16.0 COM (`±1e-9`) + row/col shift ref remap; PPTX text/EMU (`±1px`), speaker notes, chart data; OFD/PDF coords & **true redaction text stream removal** | **100%** target assertions |
| **`P2` — Zero Collateral Damage (Blast-Radius)** | SHA-256 hash comparison of every untouched ZIP entry between input and output archive; XLSX `AuditUntouched` Regression Cells; OFD signed original page SHA-256 preservation | **100%** untouched parts, **100%** regression cells, **100%** signed pages |
| **`P3` — External Authoritative Oracle** | Real **MS Office 16.0 COM** (`Word.Application`, `Excel.Application`, `PowerPoint.Application`) open + `CalculateFullRebuild()` + `pdfjs-dist`/PDFium WASM parse | **0** repair/corruption dialogs |
| **`P4` — Visual & Layout Fidelity** | `audit_layout` reports `0` overflow & `0` overlap on valid/edited slides; `0` `#REF!` / `#NAME?` / `#DIV/0!` formula errors; zero clipping | **0** layout/formula defects |
| **`P5` — Self-Check Recall & "AI Eyes"** | `validate()` detects **≥95% (≥10/10 target)** of the 10 fault-injected artifacts (`F01–F10`) with typed rule codes; `capturePreview()` outputs valid PNG bytes (`89 50 4E 47`) + element bounding boxes | **≥95%** recall, valid PNG + bboxes |

### 2.4 Explicit GO Release Thresholds

To pass `--mode gate` and ship **v1 Systematic Office Editing**, ALL thresholds must pass simultaneously:

| Gate Metric | Threshold | Blocking? |
| --- | --- | --- |
| **`C-Score` (Coverage)** | **≥ 92%** | YES |
| **`M-Score` (Completeness)** | **≥ 95%** | YES |
| **`P-Score` (Precision)** | **≥ 98%** | YES |
| **Untouched ZIP Parts SHA-256** | **= 100%** | YES |
| **MS Office 16.0 COM Repair Dialogs** | **= 0** | YES |
| **OFD Seal Tamper Blocks (`POLICY_DENIED`)** | **= 100%** | YES |
| **Fault-Injection `validate()` Recall (`F01–F10`)** | **≥ 95%** | YES |
| **Dark-Theme `axe-core` Violations** | **= 0** | YES |

---

## Section 3 — Frozen Benchmark Corpus & Verification Methodology

### 3.1 Synthetic Deterministic Fixtures (`tests/editing-benchmark-corpus/files/`)

Generated strictly via Node.js built-ins (`node:fs`, `node:path`, `node:crypto`, `node:zlib`) with fixed DOS timestamps (`1980-01-01 00:00:00`) and sorted ZIP entries. Running `node scripts/fixtures/generate-editing-benchmark-corpus.mjs` twice yields **100% byte-identical SHA-256 hashes**.

| Fixture ID | File | Bytes | SHA-256 (prefix) | Purpose & Key Features |
| --- | --- | --- | --- | --- |
| `syn-docx-split-runs` | `tpl-contract-split-runs.docx` | 5,883 | `45da5b33511e5f14` | `{{company_name}}` & `{{total_amount}}` **split across 3 `<w:r>` runs** (with mixed `rPr`); `{{#line_items}}` repeat table row; `header1.xml` (`{{contract_id}}`), `footer1.xml`, bookmark `bm_clause_1`, comment `id=0`, CJK+emoji (`🚀`) UTF-16 offset clause, untouched styled appendix & `docProps/custom.xml` (Blast-Radius guard). |
| `syn-xlsx-financial-v1` | `model-financial-v1.xlsx` | 5,456 | `f35f1829eb8270a2` | 4 sheets (`Assumptions`, `Forecast`, `Summary`, `AuditUntouched`); defined name `GrowthRate = Assumptions!$B$2`; merged headers `A1:D1`; cross-sheet formulas (`=SUM(Forecast!B2:B4)`, `=Forecast!B5*Assumptions!B2`, `=B4*(1-Assumptions!B3)`); currency/percent formats; column widths; untouched `AuditUntouched` regression sheet (`C2 = 42`). |
| `syn-pptx-qbr-deck` | `tpl-qbr-deck.pptx` | 10,753 | `64e1ab5ff83fc99a` | 3-slide 16:9 widescreen themed deck (`slideMaster1`, `slideLayout1`, `theme1`); `{{quarter}}` & `{{revenue}}` in title, shape, table cell & `notesSlide1.xml`; `<p:timing>` fade animation XML on Slide 2; completely untouched Slide 3 (`SLIDE3_UNTOUCHED_MARKER_2026`). |
| `syn-ofd-notice-unsigned` | `tpl-notice-unsigned.ofd` | 1,777 | `2984eda5230d0ba0` | Valid unsigned GB/T 33190 `.ofd` with `{{doc_no}}` & `{{org_name}}` `<ofd:TextObject>` elements, red-header `<ofd:PathObject>`, untouched `OFD.xml` & `PublicRes.xml`. |

### 3.2 Fault-Injected Validation Corpus (`files/fault-injected/`, 10 Artifacts)

| ID | Format | Fault Class | Expected Rule Hint | Injected Defect |
| --- | --- | --- | --- | --- |
| `F01` | DOCX | `broken_relationship` | `BROKEN_REL` | `document.xml.rels` targets nonexistent `missing-header-404.xml` |
| `F02` | DOCX | `malformed_xml` | `MALFORMED_XML` | Unclosed `<w:p>/<w:r>/<w:t>` inside `word/document.xml` |
| `F03` | DOCX | `missing_content_type` | `MISSING_CONTENT_TYPE` | Missing `[Content_Types].xml` Override for `/word/document.xml` |
| `F04` | DOCX | `broken_table_and_empty_heading` | `INVALID_TABLE_STRUCTURE` | Empty `Heading1` paragraph + `<w:tc>` missing required `<w:p>` |
| `F05` | XLSX | `formula_div0` | `FORMULA_ERROR_DIV0` | `Forecast!B5` contains `=1/0` (`#DIV/0!`) |
| `F06` | XLSX | `formula_ref` | `FORMULA_ERROR_REF` | `Summary!B4` contains `=#REF!+B3` (`#REF!`) |
| `F07` | XLSX | `formula_name` | `FORMULA_ERROR_NAME` | `Summary!B5` calls `NO_SUCH_FUNC(B4)` (`#NAME?`) |
| `F08` | PPTX | `layout_overflow_overlap` | `LAYOUT_OVERFLOW_OR_OVERLAP` | Shape overflows `12192000` EMU slide width + colliding box overlaps Revenue Card >50% |
| `F09` | PPTX | `missing_slide_rel` | `BROKEN_REL` | `presentation.xml` references `rId99` absent from `presentation.xml.rels` |
| `F10` | OFD | `missing_ofd_resource` | `MISSING_RESOURCE` | `Page_0/Content.xml` references `ImageObject ResourceID="999"` missing from `PublicRes.xml` |

### 3.3 Curated Real / Dirty Referenced Fixtures (Zero Binary Duplication)

`manifest.json` references **22 existing repository fixtures** by relative path and pinned SHA-256 (zero copied binaries):
- **DOCX (5)**: `legal-contract.docx`, `review-threads.docx`, `chinese-mixed.docx`, `wps-docx-gov-official.docx`, `corrupted.docx`
- **XLSX (5)**: `financial-model.xlsx`, `charts-images.xlsx`, `xlsx-large-scale.xlsx`, `wps-xlsx-dispimg-catalog.xlsx`, `corrupted.xlsx`
- **PPTX (2)**: `deck-structure.pptx`, `wps-pptx-kso-smartlayout.pptx`
- **OFD (4)**: **`ofd-gov-redheader-sealed.ofd`** (GB/T 38540 seal tamper guard!), `ofd-einvoice-vat.ofd`, `ofd-multipage-editable.ofd`, `ofd-ctm-transform-stress.ofd`
- **PDF (5)**: `cjk-report.pdf`, `pdf-acroform-annotations.pdf`, `large-contract.pdf`, `encrypted.pdf`, `corrupted.pdf`
- **iWork (1)**: `iwork-pages-with-preview.pages`

### 3.4 Benchmark Task Matrix (`tasks.json`, 36 Tasks `T01–T36`)

| Pillar | Tasks | Count | Highlights |
| --- | --- | --- | --- |
| **`lifecycle`** | `T01`, `T02`, `T09`, `T17`, `T26`, `T30`, `T31` | 7 | Create DOCX/XLSX/PPTX, split-run `merge_template`, OFD→PDF + `verify_ofd_seals`, iWork `.pages` routing, `extractContent` |
| **`deep_edit`** | `T03`, `T04`, `T05`, `T10`, `T11`, `T12`, `T13`, `T14`, `T18`, `T19`, `T20`, `T23`, `T24`, `T27`, `T29` | 15 | UTF-16 CJK+emoji offsets, review comment lifecycle, page setup/sections, cross-sheet formula recalc ±1e-9, row insert ref remap, PivotTable, sheet authoring, speaker notes & `<p:timing>`, unsigned OFD edit, sealed OFD incremental comment, PDF AcroForm, CJK page labels |
| **`path_ops`** | `T06`, `T15` | 2 | L1 `office/query` + L2 `office/mutate` (`--after find:...`) & `office/batch` atomic rollback |
| **`raw_xml`** | `T07`, `T21` | 2 | L3 `office/rawGet` / `office/rawSet` surgical header patch + `<p:timing>` preservation |
| **`compound`** | `T08`, `T16`, `T22` | 3 | 8–10-step DOCX legal redline, XLSX CFO model update, PPTX QBR assembly |
| **`self_check`** | `T32`, `T33`, `T34` | 3 | `validate` fault-injection recall (10/10), `capturePreview` PNG + bboxes, `describe` compact JSON |
| **`security`** | `T25`, `T28`, `T35`, `T36` | 4 | OFD seal tamper `POLICY_DENIED`, PDF true redaction stream removal, `REVISION_CONFLICT` optimistic lock, malformed XML / path traversal / unauthorized origin / `readOnly` |
| **Total** | **`T01–T36`** | **36** | — |

### 3.5 MS Office 16.0 COM Verification Protocol

On Windows CI / developer hosts with Microsoft Office 16.0 installed, `scripts/ci/verify-office-com-roundtrip.ps1` opens every valid `.docx`, `.xlsx`, and `.pptx` fixture (input + post-edit exported artifacts):
1. Launches COM headless with `Visible = $false` and `DisplayAlerts = 0 / $false` (PowerPoint uses `Open($path, $true, $false, $false)` read-only no-window).
2. Verifies zero open/repair exceptions (`openOk: true`).
3. For **Excel**: executes `CalculateFullRebuild()`, reads target & regression cell values, detects `CVErr` integer codes (`-2146826281` `#DIV/0!`, `-2146826265` `#REF!`, `-2146826259` `#NAME?`), compares against Golden Oracle values within `±1e-9`.
4. For **Word**: records paragraph, table, comment, and bookmark counts plus text samples.
5. For **PowerPoint**: records slide count, shape count, and speaker notes text.
6. Enforces strict `finally` cleanup (`Close`, `Quit`, `Marshal.ReleaseComObject`, `[GC]::Collect()`) so zero orphaned `WINWORD.EXE` / `EXCEL.EXE` / `POWERPNT.EXE` processes remain.
7. On Linux/macOS runners, `evaluate-editing-benchmark.mjs` skips COM gracefully (`status: "SKIPPED_NON_WINDOWS"`).

### 3.6 v0 Baseline → v1 Target Workflow

1. **Freeze Corpus & Spec (this deliverable)**: Commit `systematic-office-editing-benchmark-plan.md`, `generate-editing-benchmark-corpus.mjs`, and `tests/editing-benchmark-corpus/**`.
2. **Capture Honest v0 Baseline**: Run `node scripts/ci/evaluate-editing-benchmark.mjs --mode baseline --office-com --out output/editing-benchmark/v0-baseline` (expected exit `0`; exposes exact sleeping gaps, missing L1/L2/L3/validate/capturePreview/describe RPCs, and confirms corpus fixtures open cleanly in Office 16.0 COM).
3. **Awaken Capabilities (Implementation Waves)**: Implement missing lifecycle (`create`, `merge_template`, `extractContent`), L1/L2/L3 unified verbs, high-value sleeping format tools (DOCX/XLSX/PPTX/OFD/PDF), `validate()`, `capturePreview()`, and `describe()`.
4. **Gate v1 Release**: Run `node scripts/ci/evaluate-editing-benchmark.mjs --mode gate --office-com --out output/editing-benchmark/v1-final` — **must exit `0`** satisfying all thresholds in Section 2.4 (`C ≥ 92%`, `M ≥ 95%`, `P ≥ 98%`, untouched ZIP parts `100%`, COM repair dialogs `0`, OFD seal tamper blocks `100%`, dark `axe-core` `0`).
