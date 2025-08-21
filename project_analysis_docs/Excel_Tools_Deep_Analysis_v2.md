# Excel Tools Deep System Understanding (Version 2 — Extended “Little Essays” Edition)

Purpose: This is an exhaustive, narrative‑style dissection of the codebase. Each point is written as a mini‑essay to preserve context. If your session drops, skim any section and you’ll immediately regain mental alignment. If you need to modify logic, search the “Where this return is consumed” paragraphs to avoid missing downstream side‑effects.

Table of Contents
- 0. Reading Map: How to use this document
- 1. The App’s Identity and Philosophy
- 2. The Entry Point and the Two‑Mode World
- 3. The Normal‑Mode Shell (ExcelFormulaComparator)
- 4. The MVC per Pane: Controller, View, Tabs
- 5. Excel Scanning: from COM to Tuples
- 6. Filtering, Sorting, Selecting, and Navigating
- 7. Reference Parsing and Value Retrieval (Non‑exploder path)
- 8. Dependency Explosion Engine (Exploder path)
- 9. Inspect Mode: Purpose‑built Efficiency
- 10. Workspace Utilities: Operational Muscle
- 11. Export/Import/Summary: I/O around the list
- 12. The OpenPyXL Resolver: Making external links human
- 13. Cross‑References: What returns, who consumes
- 14. Error Handling, Edge Cases, and Stability
- 15. Design Choices and Tradeoffs
- 16. Extensibility Guides
- 17. Troubleshooting Playbook (Deeper)
- 18. End‑to‑End Scenarios (Narrative)
- 19. Appendix: Regexes, Data Shapes, and Pseudocode

---

## 0) Reading Map: How to use this document
If you have 2 minutes, read sections 1–3 and 5 to know where to put breakpoints and what data structures to watch. If you have 10 minutes, add sections 6–8 to understand both the “lightweight details path” and the “heavy exploder path.” If you’re debugging path/quote issues or external references, jump to section 12 and 14. If you’re adding a new dynamic function (e.g., MATCH/XMATCH), scan section 8 then 16. For UI glitches, section 4 and 2 explain the rebuilding and binding life cycle.

---

## 1) The App’s Identity and Philosophy
This tool is a pragmatic bridge between how Excel power‑users think about formulas and how developers treat dependency graphs. Excel itself is great for computing and showing end results, but it hides the topology: where data comes from, how cross‑sheet and cross‑workbook references weave a fabric, and how volatile functions like INDIRECT/INDEX/VLOOKUP/HLOOKUP twist the fabric at runtime. This app tries to reveal that topology in two ways: a flat, filterable list of formula cells (for quick scanning), and an expandable dependency tree (for thorough audits). A small, careful detail: the tool never insists on opening every implicated workbook via COM; it prefers fast, safe reads using openpyxl whenever possible, and it cleans up aggressively to avoid file locks. That bias is deliberate—it’s what keeps the tool from becoming the problem.

---

## 2) The Entry Point and the Two‑Mode World
The `main.py` crafts the root Tk window, instantiates a `ModeManager`, sets up the Normal mode UI (Comparator + Workspace tabs), and registers a callback so that any mode switch reconstructs the proper layout. The Normal mode is familiar: a comparator pane that can grow to two panes and a workspace utility tab. Inspect mode is different by intent: it optimizes for “select a cell in Excel, push a button here, immediately get a laser‑focused one‑row list and a rich detail area.” The `ModeManager` codifies all this as a tiny state machine, but an important design nuance is that we keep all side effects (window title, size, top‑most behavior) encapsulated and reversible; coming back from Inspect restores your previous dignity.

From a debugging perspective, the callback chain is your compass: `ModeManager.toggle_mode` → `_apply_window_config` → ExcelToolsApp’s `on_mode_switch` → `setup_normal_mode` or `setup_inspect_mode`. If you ever find the window’s geometry odd or the tabs missing, walk that chain with breakpoints and watch for exceptions swallowed by Tk event callbacks.

---

## 3) The Normal‑Mode Shell (ExcelFormulaComparator)
Think of `core/formula_comparator.py::ExcelFormulaComparator` as the “orchestra conductor” for Normal mode. It builds the header line (mode toggle for quick/full scans, scan buttons), a horizontal PanedWindow that holds panes, and constructs the left pane (`WorksheetController`) immediately. The right pane is a deferred expense: it exists as a placeholder frame hidden from the PanedWindow until the user selects “Sheet2” or requests a sync.

The scan buttons are deceptively simple, yet they encode user ergonomics: a full worksheet scan is the brute force you need after major workbook changes; a “selected range” scan uses the current selection in Excel. If the selection is a single cell, the code quietly expands it to two vertically adjacent cells to improve UX—there will always be at least one data row and the visuals won’t look broken.

Mode button (Quick vs Full) is a performance knob: Quick avoids the expensive `cell.Text` read (Excel has to render formatted strings) and instead logs a placeholder. Full mode reads `cell.Text` and is truer to what a user sees, but is slower. You can toggle this on the fly; the active controller is determined by which “Sheet” radio is selected.

Sync is not magic; it’s a copy. The left’s `all_formulas` and `cell_addresses` are cloned to the right, then `apply_filter` is invoked for the right controller, so the TreeView mirrors the left. This is designed to move analysis context, not to produce fresh readings from Excel. If a user expects the right pane to reflect a different workbook state after they modified files, they must rescan; sync never COM‑opens files.

The right pane’s existence affects window geometry: when first created, the code doubles the window width. Conversely, hiding the right pane reverts to a single‑pane width. If geometry looks off after exceptions, check the life cycle of `self.paned_window.add/remove` and ensure no extra frames linger.

---

## 4) The MVC per Pane: Controller, View, Tabs
Each pane is a small MVC. `WorksheetController` holds the truth: COM handles (`xl`, `workbook`, `worksheet`), last‑connection breadcrumbs (`last_workbook_path`, `last_worksheet_name`), scanned tuples (`all_formulas`), and a tiny “view‑model” for UI states (filters, current sort column, and a map from Tree item ids to addresses). The controller creates the `WorksheetView`, which in turn delegates widget construction and binding to `ui/worksheet_ui.py` so that the markup (widgets) and glue (event wires) live together.

Design nuance: after UI creation, the controller immediately binds commands by calling `self.view.bind_ui_commands()`. This timing guarantees that the entry widgets and buttons exist before we attempt to wire them up. If you patch the UI structure, keep this ordering intact.

The `TabManager` is a minor but powerful bit. When users click references in the detail pane (think “Navigate to” or “Read Only”), new tabs are created within the same pane. These are not browser tabs—they’re Tk `ttk.Notebook` tabs with a `Text` widget inside, and the tooling inserts styled segments (labels, values, formula content) and even buttons inline. When a name conflict arises (same target reference opened twice), the code appends `(n)` to guarantee a unique title without clobbering earlier tabs. When users press “Close All Tabs”, the manager removes everything except the Main tab.

In practice, this gives the analysis a memory: you can open a trail of cells across workbooks without ever leaving the app, and re‑read the chain later. If performance is a concern after heavy use, consider pruning tabs or offering “close older than N minutes.”

---

## 5) Excel Scanning: from COM to Tuples
The scanning life cycle starts in `core/excel_scanner.py::refresh_data(controller, btn, scan_mode)`. A handful of tactical choices maximize robustness:
- Connection is defensive: try `GetActiveObject("Excel.Application")` first, then `Dispatch`. If we had to spawn Excel because none exists, we don’t auto‑open files to avoid ghost sessions; we instruct the user to open the workbook and press scan again. This avoids brittle automation flows that misfire on locked files or modal dialogues.
- Workbook/sheet binding is explicit: failing to retrieve ActiveWorkbook/ActiveSheet yields a user‑facing error and a clean UI reset rather than a hard crash.
- Range selection is ergonomic: default `UsedRange`, but if we’re in a “selected range scan,” we use `controller.selected_scan_address` obtained earlier from the Comparator or Inspect mode.

The heavy lifting is `_get_formulas_from_excel(worksheet, range, scan_mode, progress_callback)`. It relies on `SpecialCells(xlCellTypeFormulas)` to obtain areas with formulas. For each cell:
- `formula = cell.Formula` (string, potentially empty if Excel returns error values)
- `type = classify_formula_type(formula)` → "external link" if `[file.ext]` is present, "local link" if `!` is present, otherwise "formula".
- `value = cell.Value` and `display_value`: stringified, shortened to 50 chars, `"No Value"` if None.
- `cell_text` is either `"N/A (Quick Scan)"` or `str(cell.Text)` depending on mode.
- Address is `cell.Address` minus `$` signs for sanity.
- The tuple `(type, address, formula, display_value, cell_text)` goes into `all_formulas_local`.

The return value is a two‑layer contract: the list of tuples (consumer: controller) and counts for the progress bar (consumer: refresh_data’s progress callback). After the call, `refresh_data` may optionally project the result down to a single original address (in “single cell” scenarios) and then hands off to `apply_filter()` to materialize the UI rows.

Where this return is consumed:
- `controller.all_formulas` is set to this list.
- `apply_filter(controller)` re‑reads this list under current filters, populating the TreeView and creating `controller.cell_addresses`.
- Export functions read the TreeView values, which reflect the filtered projection of this underlying list.

---

## 6) Filtering, Sorting, Selecting, and Navigating
`core/worksheet_tree.py::apply_filter` is the canonical renderer for the list. The input is always `controller.all_formulas`; there is no separate data source. The address filter is powerful because it uses `utils.range_optimizer.parse_excel_address` to normalize user input like `A`, `A:C`, `10:20`, or `A1:C3`. It then performs a containment test against each row’s address by converting that address to `(col_idx, row_idx)` pairs. This is not just a regex match; it is semantic containment, so column ranges and row ranges behave as users expect.

Sorting keeps state in the controller (`current_sort_column` and a map of directions). The header click toggles ascending/descending and redraws arrow indicators by rewriting the heading text (` ` vs ` `). Because sorting is just a re‑projection of the same underlying list, it doesn’t mutate `controller.all_formulas` itself.

Selection (`on_select`) is where the app earns its keep. Upon row selection:
- The detail view is fully re‑rendered: labels in bold, values in a different style, the formula shown monospaced.
- Two action buttons appear inline:
  - Explode: opens the popup that will run the deep dependency analysis (section 8).
  - Resolve: runs a “single‑layer” dynamic resolution inline and prints a “Resolved Formula.” This is deliberately limited in depth so the UI stays responsive.
- The “Referenced Cell Values (Non‑Range)” block is computed live if Excel is connected. It uses `core.link_analyzer.get_referenced_cell_values` to identify external/local/current references. For each:
  - UI shows a display key (for external: the human part after `|`), a value (from openpyxl/xlrd/COM), and inserts buttons:
    - Navigate to: COM‑jumps to the target cell in Excel (uses `go_to_reference_with_option -> go_to_reference_new_tab` to augment a tab too).
    - Fetch Cell: read‑only fetch via openpyxl, open a tab with data and secondary references.

Double‑click (`on_double_click`) focuses purely on navigation: robustly finds or reopens the workbook, activates Excel, and selects the cell. Errors are user‑visible and recoverable.

Where these returns are consumed:
- `get_referenced_cell_values` returns a dict that the UI prints and uses to craft per‑reference buttons.
- `TabManager.create_detail_tab` returns a Tk `Text` widget into which these narratives and buttons are inserted.

---

## 7) Reference Parsing and Value Retrieval (Non‑exploder path)
The `core/link_analyzer.py` is the glue between formulas as strings and the world of addresses. It maintains an ordered set of regex patterns to:
- Detect external references: optionally quoted paths followed by `[file]sheet!A1` with range support.
- Detect local references with quoted sheet names: `'Sheet With Spaces'!A1`.
- Detect local references without quotes: `Sheet!A1` including Chinese names.
- Detect current‑sheet ranges: `A1:B10` that are not part of an external or local reference.
- Detect current‑sheet singles: `A1` without preceding sheet markup.

The central concern is overlap: the same substring should not be matched twice as different categories. A tiny “span ledger” records processed `(start, end)` ranges; anything overlapping is discarded. This is why the code sorts matches and always checks `is_span_processed`.

Each match is turned into a display key and a value:
- For external singles, it calls `utils.excel_io.read_external_cell_value`, which uses openpyxl/xlrd to read the value without launching Excel. This is crucial in environments with fragile shared paths.
- For local singles, it calls `find_matching_sheet_func(sheet_name, workbook)` (a callback injected from `utils.excel_io.find_matching_sheet`) and reads via COM.
- For ranges, it returns a synthetic string `(Range Reference)`—we deliberately avoid trying to list every value inline.

The return value is a dict keyed by strings like `fullpath|[file.xlsx]Sheet!A1` or `Sheet!A1`. The UI later splits on `|` to show the human tail while keeping the path for button handlers.

---

## 8) Dependency Explosion Engine (Exploder path)
The exploder differs from the lightweight details path in two dimensions: depth and semantics. Depth means it recurses through references, building a tree until a max level is reached. Semantics means it tries to resolve dynamic functions that would otherwise break reference extraction.

`utils/progress_enhanced_exploder.py` provides:
- `ProgressCallback`: threads a message string through a Tk StringVar and a log pane. It supports real‑time updates and an append‑only log with timestamps.
- `EnhancedDependencyExploder(max_depth, range_expand_threshold, progress_callback)`: the worker. It composes an `ExcelComManager` (safe COM wrapper) and four solvers (Indirect/Index/VLookup/HLookup). On each node:
  1) Read the cell via `openpyxl_resolver.read_cell_with_resolved_references`. This gives a “formula with external indices expanded.” This is not evaluation; it’s humanizing the string to include full `'path\[file]sheet'!` targets.
  2) Normalize and inspect the formula: if `INDIRECT` is present, run `IndirectSolver._resolve_indirect_with_excel`, which asks Excel to compute the text to a static reference (e.g., `'Sheet1'!A1`). If successful, splice it back into the formula and mark `has_resolved`.
  3) If `INDEX` is present, run the index solver; same for `VLOOKUP/HLOOKUP`. The result is a further normalized formula better suited for reference extraction.
  4) Parse references via `_parse_formula_references_accurate`. For range references, decide to expand or summarize based on the threshold. For singles, recurse (`explode_dependencies`) with depth+1.
  5) Append range nodes using `range_processor.process_range` to compute RxC and a short hash (so big ranges have a visual anchor without enumerating cells).
  6) Return a node dict with display and diagnostic fields. Parent attaches it as a child.

The summary collects:
- `total_nodes`, `max_depth` reached, `type_distribution` (formula/value/error/range/limit/circular), and detailed dynamic stats (how many INDIRECT/INDEX/V/HLOOKUP nodes, how many resolved, and how many internal refs were found).

Graph generation is a separate but friendly path: convert the tree to `(nodes, edges)` with file‑color coding, layered labels (Address, Formula/Resolved, Value), and modern CSS coloring, then call `GraphGenerator.generate_graph()` to open a vis‑network HTML.

Where these returns are consumed:
- The popup’s `populate_tree` constructs a Tk TreeView from the returned node. It stores a JSON blob of the node’s details in the item’s tags so double‑click navigation can decode them without re‑computing.
- The “Generate Graph” button calls `convert_tree_to_graph_data` and `GraphGenerator.generate_graph`.

---

## 9) Inspect Mode: Purpose‑built Efficiency
Inspect mode isn’t a toy UI; it’s an opinionated tool for analysts living inside Excel. `InspectModeView` starts with only the left pane visible; the right can be toggled. The simplified controller (`SimplifiedWorksheetController`) systematically hides the progress frame and filter/export/import buttons, reduces the main list to height=2 (headers + one row), and injects a top row with “Scan Selected Cell” and “Close All Tabs.”

The scan routine mirrors Normal mode’s “Selected Range”: it connects to Excel, gets the current Selection.Address, expands single cell to two rows, sets the same `controller.selected_scan_*` flags, sleeps 100ms (matching Normal’s cadence), and calls `refresh_data(self, temp_button, scan_mode="quick")`. After scanning, it auto‑selects the first row and calls `on_select`. This preserves mental rhythm: the left panel becomes a “hot mirror” of whatever you click in Excel, and the detail area becomes your notebook.

A UX grace note: hiding or showing the right pane preserves the window’s height and position, doubling/halving width as needed, so you don’t lose where you were.

---

## 10) Workspace Utilities: Operational Muscle
`ui/workspace_view.py` introduces a buffer between you and Excel’s windows. It can enumerate open Excel workbooks (names, full paths) and their active sheets/cells, let you activate them and “cascade” windows, minimize all Excel windows, and save the set to an XLSX for later restoration. When loading, it opens each file under `AskToUpdateLinks = False` to avoid intrusive prompts and then restores sheet/cell if those exist.

This pane is peripheral to scanning but primary to operations. If you’re auditing 10 files and 30 sheets, you’ll love having a dedicated place to save and relaunch that context.

---

## 11) Export/Import/Summary: I/O around the list
Export (`core/worksheet_export.py::export_formulas_to_excel`) is intentionally simple: it respects whatever filters are active (since it reads the TreeView) and saves Address + Formula text (with a leading `'` to force Excel to keep it as text). It also clones a backup sheet named “backup” in the same workbook—your safety net.

Import (`import_and_update_formulas`) is the opposite vector. It prompts for a two‑column XLSX, reads Address/Formula pairs, and writes them into the active `controller.worksheet`. To avoid Excel churn, it temporarily sets Calculation=Manual, disables events, and turns off “CalculateBeforeSave.” It batches updates, updates a progress bar and label, and finally restores settings and performs a quick rescan. Any errors (like invalid addresses) are collected and summarized.

Summaries (`core/worksheet_summary.py`) use `_get_summary_data(controller)` to get the current list projection and pass it to a `SummaryWindow`, which uses regular expressions to aggregate unique external paths.

---

## 12) The OpenPyXL Resolver: Making external links human
The `utils/openpyxl_resolver.py` is a sophisticated shim that wraps `openpyxl` workbook/sheet/cell objects to make formula strings display meaningful external references. Excel stores external links as indices like `[1]Sheet!A1`, backed by an `_external_links` array mapping index → URI. This code builds a map `{index_str → formatted_path}`, where a formatted path is a leading `'path\\[file.xlsx]` string (note the opening quote and normalized backslashes), and then rewrites any `[n]Sheet!` segments into `'path\\[file.xlsx]Sheet'!`.

A key design choice is that this resolver doesn’t compute; it rewrites. The `ResolvedCellView.value` property returns the rewritten formula if the cell’s data type is `f` (formula); otherwise it returns the literal value. The `read_cell_with_resolved_references` then pairs a display formula with a calculated value by loading a second workbook in `data_only=True` (which reads cached results left by Excel). This means you get a plausible “what it shows” value without spinning up COM or recalculating Excel.

This layer is used both in the light path (read‑only tabs) and the heavy path (exploder). If you see odd double slashes in paths or misquoted sheets, start your debugging here. The code attempts quoting heuristics for sheet names with spaces or non‑alphanumerics; it also tries case‑insensitive matches.

---

## 13) Cross‑References: What returns, who consumes
Quick index for hunting return shapes:
- `_get_formulas_from_excel` → List[Tuple[type, address, formula, display_value, cell_text]]
  - Consumer: `refresh_data` → `controller.all_formulas` → `apply_filter` → TreeView rows, `controller.cell_addresses`.
- `apply_filter` (no return, side effects): Tree rows + `cell_addresses` map; used by sort/sync/rescan.
- `get_referenced_cell_values` → Dict[display_key → value_text]
  - Consumer: `on_select` builds a reference block and action buttons; also used in the inline “Resolved” section.
- `read_cell_with_resolved_references` → Dict with keys: `formula|calculated_value|display_value|cell_type|has_external_references` OR `error` variants.
  - Consumers: read‑only tabs and the exploder.
- `explode_cell_dependencies_with_progress` → (dependency_tree, summary)
  - Consumers: popup tree, graph generator, exports.
- Exploder node shape → Dict with `address/short_address/full_address/workbook_path/sheet_name/cell_address/value/calculated_value/formula/full_formula/short_formula/type/depth/children/has_* flags/resolved_formula variants`.
  - Consumers: popup Tree (tags serialized as JSON), graph converter.

---

## 14) Error Handling, Edge Cases, and Stability
There are three important faults we’ve preempted:
1) “No formulas” edge in Excel COM. Excel raises COM exceptions for `SpecialCells` calls when none are found. We recognize known codes and treat it as an empty result. The UI still shows “No Formula Found,” and we reset scan flags to avoid sticky states.
2) Path gymnastics. External references can arrive URL‑encoded or with doubled slashes. We normalize paths (single backslashes), decode URL encodings where appropriate, and keep both a “short” and a “full” address flavor so the UI can switch between compact labels and fully qualified addresses.
3) File locks. Any heavy COM work (exploder) uses an ultra‑safe manager that tears down references and uninitializes COM, even on exceptions. Combined with openpyxl for read‑only operations, it minimizes OS‑level locks.

Other niceties:
- Fallbacks when workbooks move: search open workbooks by basename and partial matches.
- Quoted sheet name heuristics: add quotes when non‑alphanumerics are present; strip extra quotes when necessary.
- Range handling: large ranges are summarized with cell counts and hashes; small ones expand, so you can follow a cascade of references in detail without drowning.

---

## 15) Design Choices and Tradeoffs
- Two paths (Details vs Exploder): The details path is immediate and cheap; it answers “what does this formula reference?” The exploder answers “how do all these references compose?” and “what happens to dynamic functions?” Keeping them separate avoids blocking the UI for a quick browse.
- Quick vs Full scans: Quick mode keeps you in flow during large sheet audits; Full mode is truthier when formatting matters.
- Lazy right pane: The system pays for two panes only when necessary. Forcing two controllers upfront would double COM chatter and RAM for no benefit when users never use Sheet2.
- Inline Resolve vs Popup Explode: Inline is a teaser—resolve one layer and show immediate payoff. The popup is for proper analysis you may export or graph.

---

## 16) Extensibility Guides
- New dynamic function (e.g., MATCH/XMATCH):
  1) Implement a `*Solver` with an API similar to `IndexSolver` and friends—accept `(formula, workbook_path, sheet_name, cell_address)` and return `{success, resolved_formula, internal_references, ...}`.
  2) Wire it into `EnhancedDependencyExploder` next to INDEX/VLOOKUP/HLOOKUP. Ensure `has_resolved` and resolved fields are updated coherently.
  3) Optionally add a light‑path hook in `on_select`’s “Resolve” block.
- New formula classification: expand `core/formula_classifier.classify_formula_type` and adjust tests in `apply_filter` if you add new categories and checkboxes.
- Graph label tweaks: `utils.dependency_converter` is the sanctioned place to adjust multi‑line labels, tooltips, and color assignment.
- Robust path parsing: if you adopt SharePoint/OneDrive paths, add specific normalization rules in `openpyxl_resolver` and `link_analyzer`.

---

## 17) Troubleshooting Playbook (Deeper)
- “Scan finds 0 rows” but you’re sure they exist: Ensure ActiveSheet is the one with formulas (Excel may have a chart sheet active). Try Full mode to confirm; Quick mode skips `cell.Text` but still counts formulas.
- “Navigate to” opens the wrong workbook: The path may have moved. If the key starts with `fullpath|`, copy the left half to verify file existence. If absent, try opening it manually; the code will match open workbooks by name.
- Exploder depth stalls: Increase Max Depth. If ranges shield the depth, lower the Range Expansion threshold so ranges unfold to individual child cells.
- External read errors in read‑only tabs: Some legacy `.xls` sheets are finicky; xlrd is used only for `.xls`. Corrupt files will return errors; the UI shows the error text.
- Odd characters in sheet names: The resolvers quote/unquote aggressively; try adding quotes in the UI address field or change the workbook to avoid exotic punctuation.

---

## 18) End‑to‑End Scenarios (Narrative)
Scenario A: “Triage a broken dashboard quickly.”
- You open the workbook and select a cell with `#N/A`. In Inspect mode, click “Scan Selected Cell.” The list shows one row. The detail panel shows the formula and references. You click “Fetch Cell” on an external ref—it opens a read‑only tab confirming the upstream cell contains `N/A`. You click “Explode,” set Max Depth=5, Range Expansion=4. The tree shows an INDEX that resolves to a stable range; you export CSV to pin the node counts. You now know which upstream workbook is missing data.

Scenario B: “Compare two sheets side by side.”
- In Normal mode, you scan Sheet1 on the left. You switch to Sheet2, scan, then click “Sync 1→2” to copy results. Now sorting and filtering on the right mirrors the left dataset; differences in filter results indicate discrepancies. Double‑click jumps each side to confirm the live Excel state.

Scenario C: “Map an external chain across files.”
- In the details, you see an external `[Budget.xlsx]Summary!C12`. You click “Fetch Cell,” get a resolved formula and a calculated value. You click “Navigate to” to open the file; COM activates the window and selects `C12`. From there, you explode to see how that value is formed inside the other workbook.

---

## 19) Appendix: Regexes, Data Shapes, and Pseudocode
Selected regex snippets (abbreviated for clarity):
- External refs (link_analyzer):
  `'?((?:[A-Z]:\\)?[^']*)\[([^\]]+\.(?:xlsx|xls|xlsm|xlsb))\]([^']*)'?\s*!\s*(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)`
- Local quoted refs: `'([^']+)'!(\$?[A-Z]{1,3}\$?\d{1,7}(...))`
- Local unquoted refs: `([A-Za-z0-9_\u4e00-\u9fa5][A-Za-z0-9_\s\.\u4e00-\u9fa5]{0,30})!(...)`
- Current range: `(?<![!'\[\]A-Za-z0-9_\u4e00-\u9fa5])(\$?[A-Z]{1,3}\$?\d{1,7}:\s*\$?[A-Z]{1,3}\$?\d{1,7})(?![A-Za-z0-9_])`
- Current single: `(?<![!'\[\]A-Za-z0-9_\u4e00-\u9fa5])(\$?[A-Z]{1,3}\$?\d{1,7})(?![A-Za-z0-9_:])`

Primary tuple shape:
- `(type, address, formula, display_value, cell_text)` — ordered per Tree columns: type/address/formula/result/display_value.

Exploder node fields (common):
- `address, short_address, full_address, workbook_path, sheet_name, cell_address, value, calculated_value, formula, full_formula, short_formula, type, depth, children, error` plus `has_indirect/index/vlookup/hlookup` and `full_resolved_formula/short_resolved_formula`.

High‑level pseudocode for scanning:
```
refresh_data(controller, btn, mode):
  connect_excel_or_prompt()
  wb, ws = active_handles()
  save_last_context(wb, ws)
  scan_range = selected_or_used_range()
  tuples, n_found, n_cells = _get_formulas(ws, scan_range, mode)
  controller.all_formulas = (maybe_restrict_to_original_selection(tuples))
  reset_selection_flags()
  apply_filter(controller)
```

Pseudocode for exploder:
```
explode_dependencies(wb_path, sheet, addr, depth):
  if is_range(addr): return range_error_node
  info = read_cell_with_resolved_references(wb_path, sheet, addr)
  formula = clean(info.formula)
  if has(INDIRECT): formula = resolve_indirect(formula)
  if has(INDEX):    formula = resolve_index(formula)
  if has(V/HLOOKUP): formula = resolve_lookup(formula)
  refs = parse_references(formula)
  node = make_node(info, formula, ...)
  for ref in refs:
    node.children += explode_dependencies(ref.workbook_path, ref.sheet, ref.cell, depth+1)
  node.children += range_nodes_from(process_formula_ranges(formula))
  return node
```

This Version 2 aims to be overcomplete by design. Use it as a scaffold: when you add new solvers or change parsing rules, append your rationale and the before/after data shapes here so future readers inherit your hard‑won context.
