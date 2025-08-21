# Dynamic Function Solvers – Interface Spec (v1)

This document defines a unified interface for dynamic Excel function solvers and the concrete specs for OFFSET (first), XLOOKUP, and CHOOSE. Goals: reuse one engine, consistent node fields, path normalization, and safe COM evaluation.

## Placement and naming
- Location: `utils/solvers/`.
- Existing solvers moved: `indirect_solver.py`, `index_solver.py`, `vlookup_solver.py`, `hlookup_solver.py`.
- New solvers: `offset_solver.py`, `xlookup_solver.py`, `choose_solver.py`.

## Common constructor
```python
class XXXSolver:
    def __init__(self, excel_manager, progress_callback, main_analyzer=None):
        self.excel_manager = excel_manager
        self.progress_callback = progress_callback
        self.main_analyzer = main_analyzer  # exploder instance, for _parse_formula_references_accurate
```

## Common entry method
- Signature: `resolve_xxx(self, formula, workbook_path, sheet_name, cell_address) -> dict`
- Return dict keys (union):
  - `success: bool`
  - `resolved_formula: str`  (original formula with each matched function replaced by a static A1 reference or rectangular range)
  - `static_references: list[str]`  (every static reference built)
  - `calculation_details: list[dict]` (per-function info: original substring, params, computed offsets/indexes, final cell/range)
  - `original_formula: str`
  - `internal_references: list[dict]` (collected via `main_analyzer._parse_formula_references_accurate` if used)
  - `error: str` (when `success=False`)

## Path and quoting rules
- Windows paths must use single backslash `\` only (no `\\`).
- External references retain Excel-like quoting: `'<path>\\[file.xlsx]Sheet'!A1` but normalized to single `\`.
- Sheet names with spaces/special chars must be single-quoted: `'She et'!B1`.
- Provide both `full_resolved_formula`/`short_resolved_formula` downstream (exploder handles these from `resolved_formula`).

## Exploder integration
- In `EnhancedDependencyExploder.__init__`:
  - `self.offset_solver = OffsetSolver(...)`
  - `self.xlookup_solver = XLookupSolver(...)` (later)
  - `self.choose_solver = ChooseSolver(...)` (later)
- In `explode_dependencies`:
  - Detect and call solver if substring exists in `(resolved_formula or fixed_formula).upper()` (e.g., `OFFSET(`, `XLOOKUP(`, `CHOOSE(`).
  - If solver succeeds, update `resolved_formula` and capture `*_info` dict including `has_xxx`, `success`, `resolved_formula`, `internal_references`.
- In `_create_node_with_dynamic_functions`:
  - Add flags/fields per solver: `has_offset`/`offset_details`, `has_xlookup`/..., `has_choose`/... and `*_internal_references_count`.
  - `node['has_resolved']` must OR all supported dynamic flags.

## Must handle mid-expression occurrences
- Solvers must replace function substrings even when they appear in the middle of expressions, e.g.:
  - `=1+CHOOSE(2, Sheet!A1, Sheet!B1, Sheet!C1)` → `=1+Sheet!B1`
  - `=1+CHOOSE(2, 'She et'!A1, 'She et'!B1, 'She et'!C1)` → `=1+'She et'!B1`

## OFFSET Solver (first)
- File/class: `utils/solvers/offset_solver.py` → `class OffsetSolver`
- Method: `resolve_offset(formula, workbook_path, sheet_name, cell_address)`
- Behavior:
  - Detect/iterate each `OFFSET(...)` by bracket counting.
  - Extract params: `reference, rows, cols, [height], [width]` with correct quote and parentheses handling.
  - Parse `reference` into workbook/sheet and (top-left) start cell + reference size (rows x cols). Use `utils.range_utils.expand_shorthand_range` for `A:B`, `1:10`, `A1:B5` etc. If `reference` is a single cell, size = 1x1.
  - Evaluate `rows/cols/height/width`:
    - If simple numbers → parse directly; else → `excel_manager.calculate_safely(expr, workbook_path, sheet_name, cell_address)` and cast to int per Excel behavior.
  - Compute target top-left cell: `start_row+rows`, `start_col+cols`; compute result height/width: defaults to reference size when omitted.
  - Build final A1 address or rectangle: `Sheet!R1C1`-style A1, i.e., `Sheet!B3:D4`.
  - Replace the exact `OFFSET(...)` substring with the resulting static reference string (quotation preserved for sheet names).
  - Accumulate `internal_references` via `main_analyzer._parse_formula_references_accurate("="+reference, wb, sh)`.
  - Normalize backslashes in `resolved_formula`.
- Edge cases:
  - Range result → represent as `Sheet!A1:B2` (exploder already knows to treat ranges via `process_formula_ranges`).
  - External references path normalization and sheet quoting.

## XLOOKUP Solver (next)
- File/class: `utils/solvers/xlookup_solver.py` → `class XLookupSolver`
- Method: `resolve_xlookup(formula, workbook_path, sheet_name, cell_address)`
- Detect `XLOOKUP(`; compute matched position via safe COM; map to `return_array` cell; replace substring; normalize paths.

## CHOOSE Solver (optional)
- File/class: `utils/solvers/choose_solver.py` → `class ChooseSolver`
- Method: `resolve_choose(formula, workbook_path, sheet_name, cell_address)`
- Detect `CHOOSE(`; evaluate index via COM; if selected arg is a reference/range, replace substring with that reference; support quoted sheet names with spaces.

## Minimal acceptance tests
- OFFSET:
  - `=OFFSET(Sheet!B2, 3, 2)` → `=Sheet!D5`
  - `=SUM(OFFSET(Sheet!B2,1,0,2,3))` → `=SUM(Sheet!B3:D4)`
  - external: `=OFFSET('C:\p\[F.xlsx]Sh'!A1,1,1)`
- XLOOKUP:
  - `=XLOOKUP(A2, Sheet!A:A, Sheet!C:C)` → `=Sheet!C{row}`
- CHOOSE:
  - `=CHOOSE(2, Sheet!A1, Sheet!B1, Sheet!C1)` → `=Sheet!B1`
  - `=1+CHOOSE(2, Sheet!A1, Sheet!B1, Sheet!C1)` → `=1+Sheet!B1`
  - `=1+CHOOSE(2, 'She et'!A1, 'She et'!B1, 'She et'!C1)` → `=1+'She et'!B1`