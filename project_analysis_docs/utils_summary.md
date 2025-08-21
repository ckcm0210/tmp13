# `utils` 資料夾模組深度分析報告 (詳細版 - 更新於 2025年8月16日)

## 摘要（本次更新重點）
- exploder 與 UI 完整對齊：
  - 單一入口 `explode_cell_dependencies_with_progress(...)`（Start Analysis 與 Inline Resolve 共用）。
  - 節點欄位：`full_formula/short_formula`、`full_resolved_formula/short_resolved_formula/resolved_formula`、旗標 `has_resolved`（以及 has_indirect/has_index/has_vlookup/has_hlookup）。
- Graph 與 Popup 的 Resolved 顯示一致化：由節點提供，前端選擇 full/short 投影。
- 建議刪除的舊模組清單維持不變。

---

## 核心分析引擎

### `progress_enhanced_exploder.py`
- 角色：Orchestrator。建立 `EnhancedDependencyExploder`，計算、整理 `summary`，並做 ultra‑safe cleanup。
- 導出：
  - 公式欄位：`full_formula`（含完整路徑）、`short_formula`（去 path 簡化）。
  - 解析欄位：`full_resolved_formula / short_resolved_formula / resolved_formula`（legacy）與 `has_resolved`。
- 解析順序（典型）：INDIRECT → INDEX → VLOOKUP/HLOOKUP（依檢測情況而定）。

### 動態函式解析器
- `indirect_solver.py`、`index_solver.py`、`vlookup_solver.py`、`hlookup_solver.py`
  - 封裝各自的安全計算與組裝靜態引用／公式的邏輯。
  - 由引擎觸發；錯誤容忍、逐步回退（best‑effort）。

---

## Excel I/O 與安全計算

### `excel_com_manager.py`
- 安全的 COM 計算程式；隔離進程、DisplayAlerts/AskToUpdateLinks 保護、僵屍進程清理。
- 提供 `calculate_safely(...)` 供解析器重用。

### `openpyxl_resolver.py`
- 增強開檔與讀值（Read Only 模式），能將 `=[1]Sheet!A1` 轉換為帶完整路徑的公式。
- 與主流程配合：在 Read Only 情境（UI 中的「Fetch Cell/Read Only」）提供資訊。

### `excel_io.py`
- 讀外部檔（xlsx/xls），涵蓋 openpyxl 與 xlrd；提供 `find_matching_sheet`、簡單相似度計算等輔助。

---

## 資料轉換與範圍工具

### `dependency_converter.py`
- 將樹狀資料轉為圖形所需的 nodes/edges；維持 `resolved` 欄位的偏好序（full → resolved → short）。

### `range_processor.py` / `range_optimizer.py` / `range_utils.py`
- 解析、優化與展開範圍；`smart_range_display` 用於摘要與 UI。

---

## 已廢棄/待清理模組（維持）
- `dependency_exploder.py`（舊引擎）
- `workbook_cache.py`（已被 `safe_cache.py` 取代）
- 五個舊 INDIRECT 嘗試：`core_indirect_resolver.py`, `indirect_processor.py`, `pure_indirect_logic.py`, `simple_indirect_resolver.py`, `indirect_solver.py`（注意：現行的 `indirect_solver.py` 若仍被 exploder 使用，請保留；其他舊嘗試可移除）
- `helpers.py`, `excel_utils.py`（未被引用或空內容）

---

## 後續建議

---

## Quick Improvement Suggestions (2025-08-20)
- Add a thin wrapper `get_resolved_formula_for_cell(wb, sh, addr)` in utils, calling `explode_cell_dependencies_with_progress` with `max_depth=1`. Make UI and exporters consume this one API.
- Regex and parsing
  - Promote frequently used regex to module-level constants in `link_analyzer`, `param_evaluator`, `exploder_helpers`, and `range_utils` to avoid recompilation.
  - Add unit-like tests for edge cases: quoted sheet names, CJK, paths with spaces, range variants, external xls/xlsx/xlsm/xlsb.
- Solvers
  - Extend `choose_solver` coverage in the exploder pipeline; add flags and internal reference counting, mirroring other solvers.
  - Consider `OFFSET` range size edge-cases: ensure height/width default to reference size when omitted and normalize to A1 ranges.
- Excel COM manager
  - Add retry/backoff when creating/attaching COM instance; return structured error codes/messages for UI.
  - Track PIDs per calculation to strengthen ultra-safe cleanup on crash paths.
- openpyxl resolver
  - When workbook/sheet not found, surface actionable hints (closest sheet name via `calculate_similarity`).
- Range utilities
  - Add guardrails for huge expansions; show a summarized display (`smart_range_display`) and avoid constructing massive lists in memory.
- Project-wide
  - Introduce module-level logging and type hints; pre-commit check for trailing whitespace and basic lint.
  - Add small smoke scripts in `tmp_rovodev_*/` to validate regex and path normalization locally during development (not shipped).

- 提供薄包裝 `get_resolved_formula_for_cell(wb, sh, addr)`，統一 Inline Resolve 與後續匯出/檢查功能取值來源。
- 逐步移除未用模組，並在 PR 中以簡短說明連結至 `Comprehensive_Analysis_Report.md` 的清理章節。
