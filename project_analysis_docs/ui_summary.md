# `ui` 資料夾模組深度分析報告 (詳細版 - 更新於 2025年8月XX日)

## 摘要（本次更新重點）
- Read Only 分頁：初步引用清單切換至 `analyze_formula_references_for_readonly`（統一解析/讀值/按鈕），避免重覆顯示。
- Resolved 區塊：本地引用以 openpyxl_resolver 讀值（含空格表名自動加引號重試），與初步清單一致；下一輪可改為共用函式。
- Navigate to 分頁：加入 Explode/Resolve 按鈕，與 Main/Read Only 行為一致。
- 全面把「Read Only」按鈕改名為「Fetch Cell」。
- 範圍（Range）讀取顯示：避免報錯，並可顯示 NxM 與 sha256（由 resolver 提供）。
- 「Explode」彈窗（`DependencyExploderView` + `worksheet_tree.explode_dependencies_popup`）新增：
  - 可切換的進度日誌面板（Hide/Show Log）。
  - Start Analysis 之後支援 CSV/Excel 匯出與 Graph 生成。
  - Resolved 欄位直接來自 exploder 的節點欄位（`full_resolved_formula/short_resolved_formula/resolved_formula`）。
- 主分頁「Resolve」按鈕已重用 exploder 引擎（max_depth=1），確保與彈窗 Resolved 欄一致。
- 「Show full formula path」切換在 UI 層僅做投影（顯示 full/short 兩種），不再自行推斷。
- 作業限制（2025-08-17）：Graph 的 HTML 必須保持單一檔案、自包含；不允許把 nodes/edges 或 JS/CSS 外部載入。

---

## 主應用視圖

### `workspace_view.py`
- 管理工作區檔案清單（非同步重新整理）、儲存/載入工作集。
- 建議：將 win32com 批次操作抽離為輔助模組，降低類別複雜度。

### `modes/inspect_mode.py`
- 提供簡化分析介面與雙窗格版型；目前透過繼承隱藏不必要 UI。
- 建議：以「組合優於繼承」的方式逐步導向 `BaseWorksheetController`。

---

## 核心可複用元件：公式分析面板（`worksheet/`）

### `worksheet/controller.py`
- 控制器（狀態大腦）。持有 `all_formulas`、排序/篩選狀態、Excel 連線資訊等。

### `worksheet/view.py` 與 `worksheet_ui.py`
- 採 UI Factory：`view` 建框架、`worksheet_ui` 建立與綁定元件/事件。
- 主清單欄位：`type`, `address`, `formula`, `result`, `display_value`。
- 事件：
  - `<<TreeviewSelect>>` → `core.worksheet_tree.on_select`
  - `<Double-Button-1>` → `core.worksheet_tree.on_double_click`
  - Filter/CheckBox → `core.worksheet_tree.apply_filter`

### `worksheet/tab_manager.py`
- 管理下方多分頁（新增/切換/關閉、關閉所有）。

---

## 獨立功能視窗

### `dependency_exploder_view.py`
- 以類別封裝獨立 Toplevel 視窗；本輪亦同步存在 `worksheet_tree.explode_dependencies_popup` 的彈窗（兩者並存，逐步融合）。
- 本次新增：
  - Hide/Show Log；Clear Log。
  - 參數控制（Range Expansion, Max Depth）並保存到 controller（`_saved_*`）。
  - 匯出 CSV/Excel 與 Graph 產生（呼叫 `core.graph_generator`）。
- 雙擊節點：導向 Excel 指定儲存格（以儲存的 node tag 詳情導航，較以往更穩健）。

### `summary_window.py`
- 提供外部連結摘要與「取代工具」。
- 建議：拆分巨型 `__init__` 與壓縮 `lambda` 參數，改以物件封裝傳遞。

### `visualizer.py`
- 以 matplotlib 繪製「受影響儲存格」熱圖。

---

## 互動整合重點（v3）
- Start Analysis 掛點：`worksheet_tree.explode_dependencies_popup.start_analysis()` → exploder → `populate_tree`。
- Resolved 欄位來源：節點層的 `full_resolved_formula` 等欄位，UI 僅決定 full/short 顯示，不自行計算。
- Inline Resolve：`on_select` 內以 exploder（max_depth=1）產出與彈窗一致的 Resolved 文字，插入詳情面板；支援值抓取與「Go/Read Only」按鈕。

---

## 待辦與建議

---

## Quick Improvement Suggestions (2025-08-20)
- Unify popup windows: converge `DependencyExploderView` and the inline popup in `worksheet_tree` into a single class component. Keep an adapter for existing call sites.
- Worksheet UI
  - Add a non-blocking progress indicator for long operations (scan/export), reusing the existing progress frame.
  - Encapsulate toolbar button bindings into a small method to simplify `bind_ui_commands`, and centralize lambda parameters into named methods for readability.
- Detail panel UX
  - Add contextual buttons next to each reference: Go (COM), Fetch (read-only), Explode (shallow). Delegate to `navigation_manager` and `utils.exploder_helpers`.
  - When Excel is disconnected, gray out COM buttons and show tooltips explaining the reason.
- Accessibility and i18n
  - Ensure all buttons have keyboard accelerators and tooltip text; move display strings to a constants/i18n module for future translation.
- Stability
  - Guard Treeview callbacks against None selections and race conditions during background updates.
  - Avoid capturing loop variables in lambdas in `bind_ui_commands` by using partials or default-arg lambdas (pattern already used, apply consistently).
- Visual polish
  - Persist user UI preferences (e.g., full/short display, font size) in memory per session; consider storing them in a small config if needed.
- Documentation
  - Add inline comments marking the exact Start Analysis path and the field preference order for Resolved, mirroring v3 notes in docs.
- DependencyExploderView 與 worksheet_tree 內彈窗邏輯重疊，可規劃為單一類別元件（保留 API，集中 UI 狀態）。
- 視覺化 HTML 的 JS/CSS 外部檔化以便長期維運。
