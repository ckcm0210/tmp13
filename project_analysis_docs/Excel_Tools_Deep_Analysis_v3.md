# Excel Tools Deep System Understanding (Version 3 — Patterns + Inline Annotations)

This Version 3 is a practitioner‑focused dossier: it retains the deep mental model (v1/v2) but adds (a) concrete code pointers, (b) exact Start Analysis call sites, (c) a precise recipe to reuse the exploder’s Resolved output inside the Main tab’s inline Resolve button, and (d) inline comments/TODO markers in the source so future readers can jump straight to the right places.

Key goals in this v3:
- Nail down “where Start Analysis happens” and the flow of the Resolved column in the popup’s dependency tree.
- Reuse the same resolution logic for the Main tab’s inline Resolve button so results stay consistent.
- Identify extension points in GraphGenerator for future tweaks.
- Ops constraint (2025-08-17): Graph HTML must remain single-file and self-contained. Do not externalize data (nodes/edges JSON) or JS/CSS via <script src>/<link>/fetch in this environment; all resources must be embedded in the generated HTML for offline/air‑gapped viewing.

---

## A) Start Analysis: Exact call graph and file anchors

1) User journey (UI): Main tab → click "Explode" (in the detail panel) → popup appears → click "Start Analysis".
2) Code path:
   - File: `core/worksheet_tree.py`
     - Function: `explode_dependencies_popup(controller, workbook_path, sheet_name, cell_address, reference_display)`
       - v3 inline note added at function header explaining that Start Analysis lives inside this popup.
       - Inner function: `start_analysis()`
         - Calls `from utils.progress_enhanced_exploder import explode_cell_dependencies_with_progress`
           → This is the “single entry point” (see B.2 below) that orchestrates the heavy analysis.
         - Receives `(dependency_tree_data, summary)`.
         - Stores the returned tree in `refresh_tree_display.tree_data` for later UI updates.
         - Calls `populate_tree(dependency_tree_data)` to render the dependency tree.
   - File: `utils/progress_enhanced_exploder.py`
     - Function: `explode_cell_dependencies_with_progress(workbook_path, sheet_name, cell_address, max_depth, range_expand_threshold, progress_callback)`
       - v3 inline note added at function header clarifying this is the single entry‑point used by Start Analysis.
       - Builds `EnhancedDependencyExploder(...)`, runs `exploder.explode_dependencies(...)`, collects a `summary`, performs ultra‑safe cleanup, and returns both.
   - File: `utils/progress_enhanced_exploder.py`
     - Method: `EnhancedDependencyExploder._create_node_with_dynamic_functions(...)`
       - v3 inline note added at method header: this is the authoritative place where nodes gain their
         `full_resolved_formula / short_resolved_formula / has_resolved`. If a dynamic solver (INDIRECT/INDEX/VLOOKUP/HLOOKUP) succeeds, these fields are set here. The popup’s dependency tree reads these as the Resolved column.

Takeaway: Start Analysis ultimately funnels through `explode_cell_dependencies_with_progress` and returns a tree whose nodes carry resolved fields. The UI’s dependency tree Resolved column is a projection of those node fields (see C.1 for where the UI inserts them).

---

## B) Resolved: From solver → node fields → popup Tree’s Resolved column

1) Where Resolved is computed
   - Inside `EnhancedDependencyExploder` (same file): dynamic functions are resolved in this order:
     - If INDIRECT present → `IndirectSolver._resolve_indirect_with_excel(...)`
     - If INDEX present → `IndexSolver._resolve_index_with_excel_corrected_simple(...)`
     - If VLOOKUP/HLOOKUP present → respective solvers.
   - When any resolver succeeds, `_create_node_with_dynamic_functions` sets:
     - `node['has_resolved'] = True`
     - `node['resolved_formula']` (legacy)
     - `node['full_resolved_formula']` and `node['short_resolved_formula']`
   - This normalized formula becomes the source of truth for the "Resolved" column.

2) Where popup tree consumes it
   - File: `core/worksheet_tree.py`
   - Function: `populate_tree(node, parent='')` (inside the popup scope)
     - Computes display tuple per node:
       - `values=(formula, resolved_formula, value, node_type, depth)`
       - The second column (“resolved”) is derived as follows (simplified from code):
         - If node has dynamic resolution → prefer `short_resolved_formula` or `full_resolved_formula`.
         - Else fallback to empty string or raw formula variant.
     - The TreeView columns for the popup are set to `('formula', 'resolved', 'value', 'type', 'depth')` and the second column is the Resolved.

3) Single source of truth (consistency rule)
   - If you want the Inline Resolve (Main tab) to show the same resolved formula as the popup → reuse the exploder with `max_depth=1` so you resolve only one layer and read from the same node fields.

---

## C) Inline Resolve in Main tab: exact reuse plan

Objective: When user clicks "Resolve" (in the Main tab), show the same resolved formula that the popup would show in the Resolved column for the root node, without opening the popup.

1) Where to hook (already partially present):
   - File: `core/worksheet_tree.py`
   - Function: `on_select(controller, event)` → near the button creation for "Resolve" we already had an inline resolve flow.
   - v3 adds a TODO block at the very top of `on_select` summarizing the precise approach:
     - Call `explode_cell_dependencies_with_progress(wb, sh, addr, max_depth=1, range_expand_threshold=<user setting>, progress_callback=_Dummy)`.
     - Use returned `root` (dependency_tree_data) and prefer
       `root.get('full_resolved_formula') or root.get('resolved_formula') or root.get('short_resolved_formula') or root.get('full_formula')`.
     - Insert that into the detail text under "Resolved Formula:". This is already implemented in the existing Resolve handler code path (search for "Resolved Formula:" insertion); the TODO documents the source of truth.

2) Why max_depth=1?
   - The inline resolve is a UX hint rather than a deep analysis. It resolves only the first layer of dynamic functions and prints a readable formula. Users can still press Explode for the full traversal and graph.

3) Addressing your exact requirement
   - You asked to “take the Resolved column’s result and place it into the Main tab when clicking Resolve.” The proposal above does exactly this by calling the same engine with shallow depth and reusing the same source of truth. If precision must match the popup’s Resolved column byte‑for‑byte, read `full_resolved_formula` when present; otherwise fallback in the same order used by the popup.

---

## D) Start Analysis hook points (annotated)

We added inline code annotations to these exact places:
- `core/worksheet_tree.py::explode_dependencies_popup` — comment explains Start Analysis lives here and points to `start_analysis()`.
- `utils/progress_enhanced_exploder.py::explode_cell_dependencies_with_progress` — comment explains this is the entry point, and where the resolved column ultimately originates.
- `utils/progress_enhanced_exploder.py::_create_node_with_dynamic_functions` — comment explains node resolved fields and popup column.
- `core/worksheet_tree.py::on_select` — TODO spells out the reuse approach for Inline Resolve.

These are search‑friendly: search NOTE(v3) / TODO(v3) to jump to them.

---

## E) GraphGenerator focus points (for your “pay attention”) 

1) File: `core/graph_generator.py`
- Class: `GraphGenerator`
  - Method: `generate_graph()`
    - Calculates initial positions in `_calculate_node_positions()` then produces a fully standalone HTML (inline JS/CSS) via `_generate_standalone_html()` and opens it.
    - Nodes include `resolved_formula`, `short_resolved_formula`, `full_resolved_formula`, and a boolean `has_dynamic_function` (fed from the converter). The front‑end script offers toggles to show full/short paths for address/formula/resolved, and wraps long text.
  - Method: `_generate_standalone_html()`
    - Performs additional shortening of resolved formulas (e.g., strip `[file]` path portions for the short variant) and ships the data to the vis‑like JS engine (embedded).
    - Provides UI controls (check boxes and sliders) to switch between short/full address/formula/resolved paths and to control font size, line width (wrapping), vertical spacing, and layout recompute.
  - Method: `_calculate_node_positions()`
    - Computes X coordinates per level; Y is dynamically laid out by the JS; this split keeps Python generation simpler and allows live user adjustments in the browser.

2) Practical customization handles
- If you want the graph to exactly mirror the popup’s “Resolved” preference order, ensure your `nodes_data` (from `utils.dependency_converter.convert_tree_to_graph_data`) already sets `resolved_formula` consistently (prefer full_resolved → resolved → short_resolved). The generator passes those through; front‑end toggles decide short/full display.
- If you need to inject “click to navigate back to Tk detail” hooks, add custom data attributes in `nodes_json` and expose a callback to post a message back to your Tk app (requires IPC or local server). For now, it’s a self‑contained viewer.

---

## F) Step‑by‑Step: Implementing your exact feature (checklist)

Goal: After "Resolve" in Main tab, show the same resolved formula as the popup’s Resolved column.

- [x] Identify Start Analysis entry point and node resolved fields (done; see A/B/D).
- [x] Add inline annotations in code for future maintainers (done; see D and TODOs in code).
- [x] Confirm there’s already an inline resolve path in `on_select` that calls the exploder with `max_depth=1` and writes a “Resolved Formula:” block (confirmed — present around the "build_resolve_handler" in `core/worksheet_tree.py`).
- [x] Align the field preference order with the popup: in the inline resolve section, prefer `full_resolved_formula → resolved_formula → short_resolved_formula → full_formula/short_formula`. (The current code matches this order; keep it.)
- [x] Optionally expose the resolved string also to the top‑level list (TreeView) as a new column if you later want side‑by‑side comparison. This would require adding a column in `ui/worksheet_ui.py` and updating the tuple shape, which is a larger change; for now, we print in the Main tab detail area.

---

## G) Code snippets: What to search for

- Search for `NOTE(v3)` and `TODO(v3)` in:
  - core/worksheet_tree.py — popup + on_select.
  - utils/progress_enhanced_exploder.py — entry point + node creation.
  - core/graph_generator.py — already structured to accept resolved fields.

---

## H) Read Only 統一分析器（新）

- 新增 `analyze_formula_references_for_readonly(controller, text_widget, wb, sh, formula_str, section_title)`：
  - 目標：統一 Read Only 與（未來的）Resolved 引用顯示邏輯，替代零碎重覆片段。
  - 支援：
    - 外部單格引用 `[file]sheet!A1`（以 `utils.excel_io.read_external_cell_value` 讀值）。
    - 本地單格引用 `sheet!A1` 與相對引用（`F16`、`D6` 等），以 `utils.openpyxl_resolver.read_cell_with_resolved_references` 讀值。
    - 按鈕：`Navigate to` / `Fetch Cell` / `Explode` 一致化。
  - Debug：`[READONLY-ANALYZE]`、`[READONLY-ANALYZE->Buttons]`，完整鏈路列印上下文與結果。

- 範圍（Range）顯示：
  - resolver 返回 `(Range Reference: NxM, sha256=...)` 與 `range_rows/cols/hash`，入口優先交由 resolver；例外時 fallback。

---

## H) Future work ideas

- Add a thin wrapper function `get_resolved_formula_for_cell(wb, sh, addr)` that internally calls `explode_cell_dependencies_with_progress(max_depth=1, ...)` and returns a normalized resolved formula string. Then reuse it in both `on_select` and any export logic.
- Consider adding a “Resolved” column in the Normal mode TreeView once UX is agreed: you would update `ui/worksheet_ui.py` column definitions and ensure `apply_filter` constructs 6‑tuples. This adds scope but can be powerful.
- For GraphGenerator, consider persisting user controls (font size, line width) in localStorage inside the HTML so reopening maintains preferences.

---

This v3 bridges the popup resolver and the inline Resolve button via a single, authoritative engine. The inline annotations you’ll find in the code should make it trivial to jump back to the correct place if you revisit this feature months later.
