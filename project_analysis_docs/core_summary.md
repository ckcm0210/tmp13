# `core` 資料夾模組深度分析報告 (詳細版 - 更新於 2025年8月XX日)

## 摘要（本次更新重點）
- 新增：`analyze_formula_references_for_readonly` 共用函式，整合 Read Only 模式下「解析 → 讀值 → 建按鈕」，支援外部單格、本地單格、相對引用；統一 Debug（READONLY-ANALYZE 家族）。
- Read Only 的「初步引用清單」已切換到上述共用函式，避免重覆顯示；Resolved 區塊保留穩定邏輯（下一輪可切換）。
- Navigate to 分頁補齊 Explode/Resolve 按鈕，與 Main/Read Only 行為一致。
- 範圍（Range）處理：resolver 回傳 (Range Reference: NxM, sha256=...)，入口優先交由 resolver；失敗再 fallback。
- 「Read Only」按鈕全部統一為「Fetch Cell」。
- v3 明確標定「Start Analysis」掛點與資料流：`core/worksheet_tree.py::explode_dependencies_popup -> start_analysis -> utils.progress_enhanced_exploder.explode_cell_dependencies_with_progress`。
- 主分頁「Resolve」行內解析已與彈窗 Resolved 欄一致：在 `on_select` 內透過 exploder（max_depth=1）取得 root 節點的 `full_resolved_formula / resolved_formula / short_resolved_formula`，作為唯一事實來源。
- 依賴彈窗新增：進度日誌面板（可隱藏/顯示）、CSV/Excel 匯出、Graph 產生（呼叫 `core.graph_generator`）。
- GraphGenerator 已以節點旗標（特別是 `has_resolved`）驅動 Resolved 顯示，不再依賴脆弱的字串判斷。
- 清理建議維持：`core/models.py` 與 `core/worksheet_refresh.py` 仍為未使用或空檔，建議刪除。

---

## 核心架構：協調者與管理員

### `worksheet_tree.py`（核心協調者 + 深入分析彈窗宿主）
- 職責：
  - 主清單過濾/排序（`apply_filter`, `sort_column`）。
  - 單擊/雙擊事件協調（`on_select`, `on_double_click`）。
  - 深入分析彈窗（`explode_dependencies_popup`）的建立與顯示選項、進度回饋、結果樹填充、摘要與匯出。
- Start Analysis 精確流程（v3）：
  - `explode_dependencies_popup(...).start_analysis()` 內呼叫 `utils.progress_enhanced_exploder.explode_cell_dependencies_with_progress(...)`。
  - 回傳 `(dependency_tree_data, summary)`，存於 `refresh_tree_display.tree_data`，再以 `populate_tree(...)` 呈現。
- Popup UI 增強：
  - 進度條 + 即時進度標籤 + 累積日誌（可切換顯示）。
  - 顯示選項：Full Address/Full Formula 切換。
  - 匯出：Export CSV / Export Excel（自動展開樹、欄寬優化）。
  - Graph：轉換節點/邊資料後呼叫 `core.graph_generator.GraphGenerator` 產生獨立 HTML。
- Inline Resolve 一致性（Main 分頁）：
  - `on_select` 中「Resolve」按鈕會以 `max_depth=1` 呼叫 exploder，依序取：
    - `full_resolved_formula -> resolved_formula -> short_resolved_formula -> full_formula/short_formula`。
  - 之後可針對該 Resolved 公式再次抓取引用值，並提供導覽/唯讀讀取按鈕。

### `details_manager.py`（詳細資訊管理器）
- 職責：接收主清單選擇，組裝下方詳情（型別/地址/結果/顯示值/公式）並內嵌「Explode」按鈕以開啟深入分析。
- 互動：需要 Excel 連線時才會顯示實取的引用值，無連線仍可提供「Go to Reference」。

### `navigation_manager.py`（導航管理器）
- 職責：集中處理跳轉 Excel/唯讀讀取等動作，是 `go_to_reference_*` 的對外門面（目前部分導覽仍在 `worksheet_tree.py` 內；後續可再收斂）。

---

## 底層服務與核心功能

### `excel_connector.py`（Excel 連接器）
- 外觀模式（Facade）：負責重新連線、前景化 Excel 視窗，並同步 UI 顯示（路徑、工作表、UsedRange）。
- 建議：錯誤處理可改為捕捉更具體的 `pywintypes.com_error`。

### `excel_scanner.py`（掃描器）
- 職責：透過 COM 的 `UsedRange.SpecialCells(xlCellTypeFormulas)` 高效擷取公式範圍。
- 建議：`refresh_data` 函式過長，適合切分為 `_prepare_scan`, `_execute_scan`, `_update_ui_with_results`。

### `graph_generator.py`（圖表產生器）
- 現況：輸入 `utils.dependency_converter` 產出的 `nodes_data`, `edges_data`，輸出完全獨立的 HTML（內嵌 JS/CSS）。
- 重點：
  - 以節點欄位 `resolved_formula/short_resolved_formula/full_resolved_formula/has_resolved` 驅動顯示。
  - 前端提供短/全顯示、字體/寬度/間距控制與重新布局。
- 建議：長 JS/CSS 仍在 Python 字串中，建議外部檔化以利維護。

---

## 輔助模組

- `worksheet_export.py` / `worksheet_summary.py`：分別處理匯出與外部連結摘要（UI 觸發）。
- `formula_classifier.py` / `link_analyzer.py`：前者判斷公式類型，後者正則解析並支援外部引用值讀取；建議將 regex 昇級為模組常數避免重複編譯。
- `mode_manager.py`：簡易模式管理與觀察者回呼。
- `data_processor.py`：彙整摘要所需資料與去重 external link 路徑抽取。

---

## 已廢棄/待清理模組
- `core/models.py`：僅有示範性 dataclass，未被引用。
- `core/worksheet_refresh.py`：空檔案。

以上兩者建議在下一輪清理中移除，以降低讀者認知負擔。

---

## 後續建議
- 將 `go_to_reference*` 導航與唯讀讀取功能進一步收斂到 `navigation_manager.py`，`worksheet_tree.py` 僅保留 UI 事件協調。
- 為 Inline Resolve 提供一個薄包裝函式 `get_resolved_formula_for_cell(wb, sh, addr)`，供其他場景（如匯出/檢查模式）重用。
- 規劃移除未使用檔案的 PR：`core/models.py`, `core/worksheet_refresh.py`。

---

## Quick Improvement Suggestions (2025-08-20)
- Continue decoupling in `worksheet_tree.py` by fully delegating navigation-related actions to `navigation_manager.py`. Keep `worksheet_tree.py` as a slim coordinator for UI events only.
- Provide a thin helper `get_resolved_formula_for_cell(wb, sh, addr)` that internally calls the exploder with `max_depth=1` and returns a normalized string (prefer `full_resolved_formula → resolved_formula → short_resolved_formula → full_formula`). Reuse this in UI and exports.
- `excel_scanner.refresh_data`: split into `_prepare_scan`, `_execute_scan`, `_collect_rows`, `_update_ui_with_results` to reduce cognitive load and allow unit testing of each step.
- `excel_connector`:
  - Catch and branch on `pywintypes.com_error` for clearer user messages. Add a simple retry/backoff when reattaching to Excel.
  - Centralize repeated UI label updates into a small helper to avoid drift in truncation rules and colors.
  - Harden `activate_excel_window` (guard `win32gui` failures; fallback to showing a message with manual switch instructions already present).
- `graph_generator`:
  - Keep the single-file HTML output constraint, but refactor the giant inline JS/CSS into clearly named template chunks or helper methods to improve readability. Consider a minimal templating pattern within Python strings.
  - For very large graphs, add a safety check (node/edge count) and show a warning or auto-collapse beyond a threshold.
- `link_analyzer` / `formula_classifier`:
  - Move heavy regex to module-level compiled constants and reuse across modules to avoid redundant compilation.
  - Add unit tests for external/local reference parsing (quoted/unquoted, CJK sheet names, paths with spaces, xls/xlsx/xlsm/xlsb).
- `details_manager`:
  - Add per-reference action buttons (Go / Fetch / Explode) next to each listed reference, delegated to `navigation_manager` functions. Gracefully handle when Excel is not connected.
- `data_processor.get_unique_external_links`:
  - Precompile regex at module level; normalize paths (os.path.normpath) and case-insensitive dedupe on Windows.
- Project-wide:
  - Introduce lightweight logging (module-level logger) and type hints for public functions; this will help future refactors and static checks.
  - Add small, focused tests for regex-based utilities and range helpers.
