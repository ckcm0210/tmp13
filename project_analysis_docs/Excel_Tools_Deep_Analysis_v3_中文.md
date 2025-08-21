# Excel 工具深度系統理解（版本 3 — 模式與行內註解）

本版本 3 聚焦實務：保留 v1/v2 的深層心智模型，同時新增（a）具體程式碼指引、（b）「Start Analysis」的精確呼叫位置、（c）在主分頁「Resolve」按鈕重用爆炸器 Resolved 輸出的明確做法，以及（d）於原始碼加入行內註解/TODO 記號，方便未來快速定位。

關鍵目標：
- 明確「Start Analysis 發生在哪裡」與彈窗依賴樹「Resolved 欄位」的資料流。
- 讓主分頁的 Resolve 重用相同解析邏輯，確保結果一致。
- 標定 GraphGenerator 的可擴充點，方便後續調整。
- 作業環境限制（2025-08-17）：Graph 產出的 HTML 必須是單一檔案且自包含。禁止把資料（nodes/edges JSON）或 JS/CSS 以 <script src>/<link>/fetch 的方式外部載入；所有資源必須嵌入 HTML 內以支援離線/封閉網路檢視。

---

## A) Start Analysis：精確呼叫圖與檔案座標

1) 使用者旅程（UI）：主分頁 → 在細節區按「Explode」→ 彈窗出現 → 按「Start Analysis」。
2) 程式路徑：
   - 檔案：`core/worksheet_tree.py`
     - 函式：`explode_dependencies_popup(controller, workbook_path, sheet_name, cell_address, reference_display)`
       - v3 在函式註解寫明 Start Analysis 就在這個彈窗裡。
       - 內部函式：`start_analysis()`
         - 呼叫 `from utils.progress_enhanced_exploder import explode_cell_dependencies_with_progress`
           → 這是「唯一入口」（見 B.2），協調整個重分析。
         - 接收 `(dependency_tree_data, summary)`。
         - 把回傳樹存到 `refresh_tree_display.tree_data`，以便後續 UI 更新。
         - 呼叫 `populate_tree(dependency_tree_data)` 繪製依賴樹。
   - 檔案：`utils/progress_enhanced_exploder.py`
     - 函式：`explode_cell_dependencies_with_progress(workbook_path, sheet_name, cell_address, max_depth, range_expand_threshold, progress_callback)`
       - v3 註解說明這是 Start Analysis 使用的單一入口。
       - 建立 `EnhancedDependencyExploder(...)`，執行 `exploder.explode_dependencies(...)`，彙整 `summary`，做超安全清理並回傳兩者。
   - 檔案：`utils/progress_enhanced_exploder.py`
     - 方法：`EnhancedDependencyExploder._create_node_with_dynamic_functions(...)`
       - v3 註解說明：這是節點取得 `full_resolved_formula / short_resolved_formula / has_resolved` 的權威位置。若動態解算器（INDIRECT/INDEX/VLOOKUP/HLOOKUP）成功，會在此設定。彈窗依賴樹的 Resolved 欄即讀取此處欄位。

重點：Start Analysis 最終匯流至 `explode_cell_dependencies_with_progress`，並回傳帶有 resolved 欄位的樹。UI 的 Resolved 欄就是這些欄位的投影（見 C.1 UI 插入位置）。

---

## B) Resolved：從解算器 → 節點欄位 → 彈窗 Resolved 欄

1) Resolved 的計算位置
   - 在 `EnhancedDependencyExploder`：動態函數的解析順序為：
     - 若含 INDIRECT → `IndirectSolver._resolve_indirect_with_excel(...)`
     - 若含 INDEX → `IndexSolver._resolve_index_with_excel_corrected_simple(...)`
     - 若含 VLOOKUP/HLOOKUP → 各自解算器。
   - 任一解算成功時，`_create_node_with_dynamic_functions` 會設定：
     - `node['has_resolved'] = True`
     - `node['resolved_formula']`（沿用）
     - `node['full_resolved_formula']` 與 `node['short_resolved_formula']`
   - 正規化後的公式即成為 Resolved 欄位的事實來源。

2) 彈窗樹如何消費它
   - 檔案：`core/worksheet_tree.py`
   - 函式：`populate_tree(node, parent='')`（彈窗範疇內）
     - 計算每個節點的顯示 tuple：
       - `values=(formula, resolved_formula, value, node_type, depth)`
       - 第二欄（resolved）邏輯（簡化版）：
         - 若節點有動態解析 → 優先使用 `short_resolved_formula` 或 `full_resolved_formula`。
         - 否則回退為空字串或原始公式變體。
     - 彈窗 TreeView 欄位為 `('formula', 'resolved', 'value', 'type', 'depth')`，第二欄即 Resolved。

3) 單一事實來源（一致性規則）
   - 若要主分頁的 Inline Resolve 顯示與彈窗相同的解析結果 → 重用 exploder，但 `max_depth=1` 僅解析一層，並讀取相同的節點欄位。

---

## C) 主分頁 Inline Resolve：精確重用方案

目標：使用者按主分頁的「Resolve」時，不開彈窗也能顯示與彈窗 Resolved 欄一致的根節點解析公式。

1) 掛鉤位置（已部分存在）：
   - 檔案：`core/worksheet_tree.py`
   - 函式：`on_select(controller, event)` → 在建立「Resolve」按鈕附近已有行內解析流程。
   - v3 在 `on_select` 最上方加入 TODO，摘要精確做法：
     - 呼叫 `explode_cell_dependencies_with_progress(wb, sh, addr, max_depth=1, range_expand_threshold=<user setting>, progress_callback=_Dummy)`。
     - 以回傳的 `root`（dependency_tree_data）優先取：
       `root.get('full_resolved_formula') or root.get('resolved_formula') or root.get('short_resolved_formula') or root.get('full_formula')`。
     - 把它插入細節區「Resolved Formula:」之下。現有 Resolve handler 已有此路徑（搜尋 "Resolved Formula:" 插入處）；TODO 只是記錄事實來源。

2) 為何 `max_depth=1`？
   - 行內解析是 UX hint 而非深度分析。只解析第一層動態函數並印出可讀公式；使用者仍可按 Explode 進行完整走訪與圖形。

3) 對你的具體需求的回應
   - 你要求「把彈窗 Resolved 欄位的結果放到主分頁的 Resolve」。以上方案即是透過同一引擎、淺層深度重用相同事實來源。若需與彈窗完全一致，優先讀 `full_resolved_formula`，否則按同順序回退。

---

## D) Start Analysis 掛鉤（含註解）

我們在以下位置加入行內註解：
- `core/worksheet_tree.py::explode_dependencies_popup` — 註解說明 Start Analysis 在此，並指向 `start_analysis()`。
- `utils/progress_enhanced_exploder.py::explode_cell_dependencies_with_progress` — 註解說明此為入口，並指出 Resolved 欄位的源頭在此鏈路上。
- `utils/progress_enhanced_exploder.py::_create_node_with_dynamic_functions` — 註解說明節點解析欄位與彈窗欄位的關係。
- `core/worksheet_tree.py::on_select` — TODO 說明 Inline Resolve 的重用方式。

可搜尋的標記：搜尋 NOTE(v3) / TODO(v3) 即可跳至上述處。

---

## E) GraphGenerator 的重點（你要特別注意）

1) 檔案：`core/graph_generator.py`
- 類別：`GraphGenerator`
  - 方法：`generate_graph()`
    - 先在 `_calculate_node_positions()` 算初始座標，再由 `_generate_standalone_html()` 產生完全自給自足的 HTML（內嵌 JS/CSS）並開啟。
    - 節點包含 `resolved_formula`、`short_resolved_formula`、`full_resolved_formula` 與 `has_dynamic_function`（由 converter 餵入）。前端腳本提供開關以切換地址/公式/解析值的短/完整版顯示，並對長文字換行。
  - 方法：`_generate_standalone_html()`
    - 進一步縮短解析公式（例如對短版去除 `[file]` 路徑段落），並把資料送進（內嵌的）vis 類 JS 引擎。
    - 提供 UI 控制（核取與滑桿）切換短/完整地址/公式/解析值，以及控制字體大小、每行寬度（換行）、垂直間距與重新布局。
  - 方法：`_calculate_node_positions()`
    - 計算各層的 X 座標；Y 由 JS 動態布局。此分工讓 Python 輸出更簡單，且瀏覽器可即時調整。

2) 實務自訂點
- 若你希望圖形精準鏡射彈窗「Resolved」的偏好順序，確保 `nodes_data`（來自 `utils.dependency_converter.convert_tree_to_graph_data`）已一致設定 `resolved_formula`（優先 full_resolved → resolved → short_resolved）。生成器會原樣傳遞；前端開關再決定短/全顯示。
- 若你要「點擊節點回傳 Tk 細節」的互動，請在 `nodes_json` 注入自訂 data attributes，並暴露 callback 回傳訊息到 Tk（需 IPC 或本地服務）。目前 HTML 是自含式檢視器。

---

## F) 步驟清單：實作你的需求

目標：在主分頁按「Resolve」後，顯示與彈窗 Resolved 欄一致的解析公式。

- [x] 找到 Start Analysis 入口與節點解析欄位（完成；見 A/B/D）。
- [x] 在程式加行內註解以助維護者（完成；見 D 與程式中的 TODO）。
- [x] 確認 `on_select` 已存在行內解析路徑，會以 `max_depth=1` 呼叫爆炸器並寫入「Resolved Formula:」（已確認——在 `core/worksheet_tree.py` 內的 build_resolve_handler 附近）。
- [x] 對齊欄位優先順序：行內解析區塊優先 `full_resolved_formula → resolved_formula → short_resolved_formula → full_formula/short_formula`。（現有程式一致；維持即可。）
- [x] 可選：也把解析字串展示到主列表（TreeView）成新欄。這需改 `ui/worksheet_ui.py` 欄位定義與 `apply_filter` 的 tuple 形狀；屬較大變更，目前先在細節區印出即可。

---

## G) 程式片段：該搜尋什麼

- 搜尋 `NOTE(v3)` 與 `TODO(v3)` 於：
  - core/worksheet_tree.py — 彈窗 + on_select。
  - utils/progress_enhanced_exploder.py — 入口 + 節點建立。
  - core/graph_generator.py — 已能接收解析欄位。

---

## H) 後續工作想法

- 新增輕薄包裝 `get_resolved_formula_for_cell(wb, sh, addr)`，內部以 `explode_cell_dependencies_with_progress(max_depth=1, ...)` 呼叫並回傳正規化後的解析公式字串。之後在 `on_select` 與匯出邏輯共用。
- 考慮在一般模式的 TreeView 新增「Resolved」欄（待 UX 決定）：需更新 `ui/worksheet_ui.py` 欄定義並確保 `apply_filter` 產出 6-tuple。範圍較大，但可能很有用。
- GraphGenerator 方面，可在 HTML 內以 localStorage 記住使用者控制（字體、行寬等），下次開啟維持偏好。

---

本 v3 透過單一權威引擎把彈窗解析與主分頁 Resolve 串接。程式中的行內註解讓你在數月後回來也能迅速跳轉到正確位置。
