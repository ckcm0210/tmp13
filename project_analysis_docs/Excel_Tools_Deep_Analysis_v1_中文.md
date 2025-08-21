# Excel 工具深度系統理解（版本 1）

狀態：版本 1 是一份全面但精煉的深度導覽。它映射模組、類別、函式、資料流、副作用與交叉引用，讓任何人都能快速找回脈絡並排除問題。

---

## 1) 心智模型：這個應用是什麼、如何運作

這是一個基於 Tkinter 的桌面工具，內建兩大能力：
- 工作表掃描與檢視器：透過 pywin32 COM 連接到正在執行的 Excel，擷取含公式的儲存格與相關中介資料，並在 TreeView 中列出；選取時顯示豐富細節。
- 依賴關係「爆炸」分析器：對一個根儲存格（可能含 INDIRECT/INDEX/VLOOKUP/HLOOKUP 與跨活頁簿參照）進行依賴圖走訪，並渲染可探索的樹狀結構與可互動的 HTML 圖形。

提供兩種 UX 模式：
- 一般模式（Normal）：Excel 公式比較（左側面板預設；右側延後建立）與工作空間（Workspace）分頁，用於管理開啟中的 Excel 視窗/檔案。
- 檢視模式（Inspect）：簡化的雙窗格體驗，最佳化為「掃描所選儲存格並立即看到細節」。

設計接近每個窗格的 MVC：
- Model/Controller：`ui/worksheet/controller.py::WorksheetController` 持有 Excel COM 控制代碼、掃描結果、UI 篩選狀態，並協調更新。
- View：`ui/worksheet/view.py` 使用 `ui/worksheet_ui.py` 建立元件與綁定事件。
- 細節分頁：`ui/worksheet/tab_manager.py` 管理每個參照的細節分頁。

資料流明確：掃描會填充 `controller.all_formulas`（tuple 清單），`apply_filter` 會將其投影至 TreeView，並建立 `controller.cell_addresses` 以支援導覽。

---

## 2) 進入點與模式管理

### main.py::ExcelToolsApp
- 建立 root 視窗，建立含兩個分頁的 Notebook：公式比較與 Workspace。
- 整合 `core.mode_manager.ModeManager` 切換一般與檢視模式。
- 在模式切換時調整視窗大小並傳遞回呼以重建 UI。

### core/mode_manager.py::ModeManager
- 封裝視窗狀態機：NORMAL vs INSPECT。
- 為每個模式儲存 geometry/title/置頂設定，並在 `_apply_window_config` 中一次性套用。
- 提供 `toggle_mode`、`set_always_on_top`、`center_window`，並維護外部回呼清單以在模式改變時通知。

為何重要：所有「重建 UI」的副作用皆由 `ModeManager` 通知觸發。若切換後 UI 顯示異常，從 `ExcelToolsApp.on_mode_switch` 開始檢查回呼鏈。

---

## 3) 比較器（一般模式外殼）

### core/formula_comparator.py::ExcelFormulaComparator
- 建立頂部控制列：
  - 模式按鈕：切換快速/完整掃描（影響是否讀取 `cell.Text`）。
  - 目標按鈕：掃描整張工作表或僅掃描所選範圍。
- 管理左側窗格 `WorksheetController`，並在首次切換到 Sheet2 或按下同步請求時延後初始化右側窗格。
- 調整大小行為：加入右側窗格時，主視窗寬度加倍以容納兩個控制器。
- 同步按鈕：
  - 「Sync 1 → 2」會將左側的 `all_formulas` 與 `cell_addresses` 複製到右側，然後呼叫 `apply_filter(right)`；反向亦同。
- 隱藏工作表 2：`hide_worksheet2_interface` 會拆除右側窗格並重設寬度。

觀察建議：同步只會轉移記憶體中的 tuples 與目前位址集合，不會重新掃描 Excel。若同步後右側看起來過時，這是設計使然：它鏡射左側資料。

---

## 4) 工作表控制器與檢視（每個窗格）

### ui/worksheet/controller.py::WorksheetController
- 狀態：
  - Excel COM：`xl`、`workbook`、`worksheet`。
  - 資料：`all_formulas`（List[Tuple[type, address, formula, display_value, cell_text]]）、`cell_addresses`（Tree item id → 儲存格位址）。
  - 篩選器：類型勾選（Tk `BooleanVar`）與四個文字輸入（address/formula/result/display_value）。
  - 排序：`sort_directions`、`current_sort_column`。
  - 選取掃描功能：旗標與原始選取的保存，用於事後只保留該儲存格。
- 檢視建立：建立 `WorksheetView` 與 `TabManager`，並請檢視綁定事件。
- 輔助工具：
  - `clear_filter_inputs()`：清理所有篩選輸入；重設位址 placeholder。
  - `_filter_results_to_original_selection()`：若是單儲存格掃描，僅保留原始選取位址。

### ui/worksheet/view.py + ui/worksheet_ui.py
- Widget 建立：
  - 標頭（Path, File, Sheet, Range）、進度列區塊（匯入流程重用）、篩選群組（類型勾選 + 四個輸入框）、動作按鈕（Summarize/Export/Import/Reconnect）、主 TreeView（欄位：type/address/formula/result/display_value）、細節 Notebook（含「Close All Tabs」）。
- 綁定：
  - 勾選與按 Enter 會呼叫 `apply_filter(controller)`。
  - Tree 事件：
    - `<<TreeviewSelect>>` → `on_select` 以填充分頁細節。
    - `<Double-Button-1>` → `on_double_click` 以在 Excel 中導覽。

為何重要：列表重繪都經由 `apply_filter`；排序僅翻轉旗標並再次呼叫 `apply_filter`。每次選取都會重建細節窗格。

---

## 5) 掃描：從 Excel 到列表列

### core/excel_scanner.py::refresh_data(controller, btn, scan_mode)
- 連線 Excel：優先 `GetActiveObject`，否則 `Dispatch` 並提示使用者開啟檔案後中止（待 Excel 準備好後再掃描）。
- 讀取活頁簿/工作表；設定 `last_workbook_path` 與 `last_worksheet_name` 供日後重新連線。
- 決定掃描範圍：
  - 預設：`UsedRange`。
  - 若 `controller.scanning_selected_range` 設定：嘗試 `worksheet.Range(selected_address)`；失敗時回退到 `UsedRange`。
- `_get_formulas_from_excel(worksheet, range, scan_mode)` → 回傳 tuples 與計數：
  - 迭代每個含公式的儲存格（`SpecialCells(xlCellTypeFormulas)`），建立 `(type, address, formula, display_value, cell_text)`。
  - 類型來源：`core.formula_classifier.classify_formula_type`，並使用 `core.link_analyzer.is_external_link_regex_match`。
- 後續：
  - 若是單儲存格掃描，呼叫控制器 `_filter_results_to_original_selection()`。
  - 重設選取旗標到預設值。
  - 呼叫 `apply_filter(controller)` 以實體化列。

邊界行為：若工作表沒有公式（Excel 可能丟出 COM 錯誤），程式會捕捉已知錯誤模式並優雅地視為「0 列」，同時以友善訊息更新 UI。

---

## 6) 篩選、排序、選取與導覽

### core/worksheet_tree.py::apply_filter(controller)
- 清除 Tree 與 `cell_addresses`；讀取所有篩選輸入：
  - 類型勾選：依公式類型（formula/local link/external link）過濾列。
  - 位址篩選字串：使用 `utils.range_optimizer.parse_excel_address` 解析（支援 A1、A:A、1:10、A1:C3 等）。若列的位址落在任一解析規格中即匹配。
  - 其他三個文字篩選：不區分大小寫的包含檢查。
- 排序：若設定了 `current_sort_column`，依該欄位對 `filtered_formulas` 排序；方向在每次點擊表頭時翻轉。
- 插入列並建立 `cell_addresses[item_id] = address` 供雙擊導覽。

### sort_column(controller, col_id)
- 更新方向並觸發 `apply_filter`。

### on_select(controller, event)
- 建立主要細節文字：
  - 類型、位址、計算結果、顯示值、公式內容。
  - 在公式旁加入兩個內嵌按鈕：
    - Explode：開啟依賴爆炸分析（見第 8 節）。
    - Resolve：內嵌嘗試簡化含 INDIRECT/INDEX/VLOOKUP/HLOOKUP 的公式，委派給與爆炸器相同的機制；印出已解析公式，並加入參照導覽按鈕。
  - 參照的儲存格值（非範圍）：若已連線 Excel，`core.link_analyzer.get_referenced_cell_values()` 會抽取參照並透過 COM 或 `utils.excel_io.read_external_cell_value` 讀值。每個參照提供「Navigate to」（COM）與「Fetch Cell」（openpyxl）按鈕。

### on_double_click(controller, event)
- 依 `cell_addresses` 定位位址；如需則重新連線/開啟活頁簿，啟用視窗，並在 Excel 中選取該範圍。

導覽輔助：
- `go_to_reference`、`go_to_reference_new_tab`、`go_to_reference_with_option` 將參照轉為 Excel 導覽或唯讀分頁（外部參照用 openpyxl 解析，不觸發 Excel 彈窗）。

---

## 7) 參照解析與數值讀取

### core/link_analyzer.py
- `is_external_link_regex_match(formula_str)`：偵測是否含 `[file.xlsx]` 類片段。
- `get_referenced_cell_values(formula_str, current_sheet_com_obj, current_workbook_path, read_external_cell_value_func, find_matching_sheet_func)`：
  - 以五個階段掃描（外部、本地帶引號、本地不帶引號、目前工作表範圍、目前工作表單一格），並有嚴謹排序的正則表達式。
  - 跳過重疊片段（以 span 註冊表避免重複/部分匹配）。
  - 單一格：讀取數值；範圍：加註「(Range Reference)」。外部單一格使用 `read_external_cell_value`（openpyxl/xlrd）避免啟動 Excel。
  - 回傳以顯示字串為鍵的字典，如 `fullpath|[file.xlsx]Sheet!A1`（UI 可只顯示右側，同時保留左側路徑供操作）。

此層在選取細節（非爆炸路徑）中使用，確保常見參照在不啟動爆炸器的情況下亦可見且可操作。

---

## 8) 依賴爆炸引擎（支援動態函數）

### utils/progress_enhanced_exploder.py
- `explode_cell_dependencies_with_progress(...)`：
  - 以 `ProgressCallback` 與安全的 `ExcelComManager` 建立 `EnhancedDependencyExploder`。
  - 回傳依賴樹（每個節點為巢狀 dict）與摘要。
- `EnhancedDependencyExploder.explode_dependencies(wb_path, sheet, addr, depth, root)`：
  - 透過 `utils.openpyxl_resolver.read_cell_with_resolved_references` 讀取儲存格，取得「外部連結索引已展開為 `'path\[file.xlsx]Sheet'!A1` 格式」的公式字串。
  - 若公式含動態結構：
    - INDIRECT：交由 `utils.indirect_solver.IndirectSolver` 嘗試解析成靜態參照。
    - INDEX：交由 `utils.index_solver.IndexSolver` 解析。
    - VLOOKUP/HLOOKUP：交由對應解算器。
  - 對 `_parse_formula_references_accurate(...)` 找到的每個參照：
    - 若在展開閾值以內 → 展開為子節點。
    - 否則建立「範圍摘要」子節點，附上 RxC 與內容雜湊。
  - 生成節點欄位：`address/short_address/full_address/workbook_path/sheet_name/cell_address/value/calculated_value/formula/full_formula/short_formula/type/depth/children`，以及動態旗標 `has_indirect/has_index/has_vlookup/has_hlookup`；成功時含 `full_resolved_formula/short_resolved_formula/has_resolved`。
  - 一律安全清理 COM，避免檔案鎖定。

### 繪圖路徑
- `convert_tree_to_graph_data(tree)`（utils）→ `(nodes, edges)`，依檔名配色、多行標籤、對齊的數值區塊。
- `core.graph_generator.GraphGenerator.generate_graph()` 將其轉為 HTML（pyvis/vis-network）視覺化並開啟。

為何有兩條路徑（細節 vs 爆炸）？細節檢視著重輕量、即時洞見；爆炸器進行更深的語義處理、動態解析與多層走訪，較重但具權威性。

---

## 9) 檢視模式（為快速、聚焦分析而生）

### ui/modes/inspect_mode.py
- 建立 `InspectModeView`，承載兩個簡化的 `WorksheetController`（左右），精簡 UI（無篩選/匯出/匯入/重連），頂部有「Scan Selected Cell」，並自動選取首次掃描結果。
- 切換右側窗格時就地調整視窗寬度，不重建控制器。

實務優勢：在 Excel 內手動稽核參照鏈時，選好儲存格、按鈕一下，立即得到單列清單與豐富細節面板，內含導覽或爆炸分析的連結。

---

## 10) 工作空間工具（開啟檔案、帶到前景、儲存/載入工作集）

### ui/workspace_view.py
- 透過 COM 列出目前開啟的 Excel 檔案（名稱、完整路徑、作用中工作表、作用中儲存格位址）。
- 提供啟用、最小化、儲存、關閉按鈕；可將集合儲存為加上時間戳的 XLSX；亦可自 XLSX 載入並重新開啟所有列出的活頁簿，並可選擇性地導向到特定工作表/儲存格。

此分頁屬於操作性支援；不直接輸入掃描資料結構，但在比較多檔案時很實用。

---

## 11) 匯出、匯入與摘要

### core/worksheet_export.py
- `export_formulas_to_excel`：將目前 TreeView（尊重篩選）輸出到 XLSX（位址 + 公式文字），並自動開啟。
- `import_and_update_formulas`：自 XLSX 讀入位址/公式配對，寫回作用中工作表；暫時停用 Excel 事件與自動計算；然後執行快速重新掃描。

### core/worksheet_summary.py + core/data_processor.py
- `summarize_external_links`：蒐集目前列表列並顯示摘要視窗。
- `get_unique_external_links`：以正則從公式提取帶引號的外部路徑，回傳唯一且排序後的清單。

---

## 12) 關鍵資料結構與回傳（小抄）

- 掃描 tuples：`(type, address, formula, display_value, cell_text)`
  - 生產者：`_get_formulas_from_excel`。
  - 消費者：`refresh_data` 指派到 `controller.all_formulas` → `apply_filter` → Tree 列。
- `controller.cell_addresses`：`item_id → address`，供雙擊導覽與 Explode 按鈕使用。
- `get_referenced_cell_values`：`{display_key → value_string}`；外部參照鍵形如 `fullpath|ref`。
- 爆炸節點物件：`address/short_address/full_address/workbook_path/sheet_name/cell_address/value/calculated_value/formula/full_formula/short_formula/type/depth/children/[dynamic flags]/[resolved fields]`。
- openpyxl 解析器結果：
  - 公式儲存格：`{formula（索引 → 完整外部參照）, calculated_value, display_value, cell_type:'formula', has_external_references}`
  - 值儲存格或錯誤的對應表示。

---

## 13) 例外處理、邊界情境與穩定性

- 範圍無公式：COM 對 `SpecialCells` 會丟已知錯誤；程式視為 0 列並以友善訊息更新 UI。
- 路徑/名稱瑣事：解析器嘗試對工作表名稱加/去引號；多個導覽函式嘗試替代活頁簿配對（在已開啟工作簿中以相同檔名等）。
- 檔案鎖：爆炸器在所有 COM 物件上進行超安全清理；載入工作集時在開啟檔案期間停用 `AskToUpdateLinks` 以減少提示。

---

## 14) 可擴充性與掛鉤位置

- 新公式類型：擴充 `core/formula_classifier.classify_formula_type`，必要時也擴充 `core/link_analyzer` 的模式。
- 新細節元件：修改 `on_select`（它是建立細節面板與按鈕的中心位置）。
- 新動態函數：新增解算器，並類似 INDEX/VLOOKUP 集成到 `EnhancedDependencyExploder`。
- 新圖形裝飾：調整 `utils.dependency_converter`（標籤、提示、色彩），讓 `GraphGenerator` 保持簡潔。

---

## 15) 疑難排解手冊

- 掃描後列表為空：確認 Excel 有作用中的活頁簿/工作表；若掃描所選範圍，確保選取合理。查看 UI 狀態列。
- 雙擊無反應：確認 `last_workbook_path` 仍有效；若活頁簿移動，請重連或重新掃描。
- 爆炸分析資訊少：嘗試提高 Max Depth 或降低 Range Expansion 閾值，讓更多範圍展開為子儲存格。
- 細節中外部參照無法讀取：「Fetch Cell」使用 openpyxl/xlrd，不會啟動 Excel；請確保路徑存在（查看鍵中 `|` 左側）。

---

## 16) 實務導覽（端到端）

1) 在 Excel 開啟活頁簿、選定工作表，游標放在含公式的儲存格。
2) 在一般模式點選「Selected Range」（或切到檢視模式按「Scan Selected Cell」）。
3) 列表顯示資料列；點擊其中一列。細節 pane 顯示類型/位址/結果/值/公式，並列出參照與操作按鈕。
4) 點「Explode」開啟依賴分析彈窗；設定 Max Depth 與 Range Expansion；按「Start Analysis」。
5) 查看依賴樹與摘要；需要時「Generate Graph」開啟互動視圖；亦可匯出 CSV/XLSX。

---

本版本 1 提供可靠的大圖與足夠細節，足以追蹤任意呼叫與回傳。版本 2 將在各節進一步擴充步驟推理、範例與內部細節。