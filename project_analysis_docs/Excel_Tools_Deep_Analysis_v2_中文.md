# Excel 工具深度系統理解（版本 2 — 擴充「小論文」版）

目的：這是一份完整且敘事風格的程式碼庫剖析。每個要點都以小段落保存脈絡。若你的作業階段中斷，只要略讀任一節即可迅速找回心智對齊。若你需要修改邏輯，請搜尋「這個回傳被誰消費」段落，以免漏掉下游的副作用。

目錄
- 0. 閱讀地圖：如何使用本文
- 1. 應用的身分與哲學
- 2. 進入點與雙模式世界
- 3. 一般模式外殼（ExcelFormulaComparator）
- 4. 每窗格的 MVC：Controller、View、Tabs
- 5. Excel 掃描：從 COM 到 Tuples
- 6. 篩選、排序、選取與導覽
- 7. 參照解析與數值讀取（非爆炸路徑）
- 8. 依賴爆炸引擎（爆炸路徑）
- 9. 檢視模式：為效率而生
- 10. 工作空間工具：操作肌肉
- 11. 匯出/匯入/摘要：圍繞列表的 I/O
- 12. OpenPyXL 解析器：讓外部連結更「人性」
- 13. 交叉索引：回傳了什麼、誰在用
- 14. 例外處理、邊界與穩定性
- 15. 設計選擇與權衡
- 16. 擴充指南
- 17. 疑難排解（進階）
- 18. 端到端情境（敘事）
- 19. 附錄：Regex、資料形狀與偽程式碼

---

## 0) 閱讀地圖：如何使用本文
若你只有 2 分鐘，讀第 1–3 與 5 節，知道該在哪設中斷點、觀察哪些資料結構。若有 10 分鐘，再看第 6–8 節，了解「輕量細節路徑」與「重量爆炸路徑」。若你在除錯路徑/引號或外部參照，跳到第 12 與 14 節。若你要新增動態函數（例如 MATCH/XMATCH），先看第 8 再看第 16 節。UI 畫面問題，請看第 4 與 2 節解釋的重建與綁定生命週期。

---

## 1) 應用的身分與哲學
此工具是 Excel 高手對公式的思維，與開發者看待依賴圖之間的務實橋梁。Excel 擅長計算與呈現結果，但它隱藏了拓撲：資料來源在哪、跨工作表與跨活頁簿如何交織，以及 INDIRECT/INDEX/VLOOKUP/HLOOKUP 等揮發性函數如何在執行時扭轉拓撲。這個應用試圖以兩種方式顯露該拓撲：一是平面、可篩選的公式儲存格清單（便於快速掃描），二是可遞迴的依賴樹與互動圖形（便於深度理解）。

---

## 2) 進入點與雙模式世界
`main.py` 建立 Tk root 視窗、初始化 `ModeManager`、構建一般模式 UI（比較器 + Workspace 分頁），並註冊回呼以便模式切換時重建正確配置。一般模式熟悉：比較器窗格可長成雙窗格，另有工作空間工具分頁。檢視模式則是刻意不同：它優化為「在 Excel 選一格、在此按一下，一次到位得到聚焦的一列清單與豐富細節」。`ModeManager` 管理視窗幾何與置頂。

對調試而言，回呼鏈是你的羅盤：`ModeManager.toggle_mode` → `_apply_window_config` → `ExcelToolsApp.on_mode_switch` → `setup_normal_mode` 或 `setup_inspect_mode`。若視窗幾何異常或分頁遺失，沿著此鏈下斷點，留意 Tk 事件回呼可能吞掉的例外。

---

## 3) 一般模式外殼（ExcelFormulaComparator）
把 `core/formula_comparator.py::ExcelFormulaComparator` 想成一般模式的「指揮」。它建立頂部列（快速/完整掃描切換、掃描按鈕）、水平 PanedWindow 放入窗格，立即建立左窗格（`WorksheetController`）。右窗格是延後的成本：直到用戶選擇「Sheet2」或請求同步才顯現。

掃描按鈕看似簡單，卻隱藏體驗設計：整表掃描是大變動後的強力手段；「所選範圍」則使用 Excel 目前選取。若是單一儲存格，程式會靜默地把它擴為兩格高，改善視覺：永遠至少有一列資料，畫面不會空洞。

模式按鈕（快速 vs 完整）是效能旋鈕：快速略過昂貴的 `cell.Text` 讀取（Excel 需渲染格式化字串），改記錄 placeholder。完整模式讀 `cell.Text`，更貼近使用者所見，但較慢。你可隨時切換；生效的控制器由「SheetX」單選決定。

同步不是魔法；它是複製。左邊的 `all_formulas` 與 `cell_addresses` 被克隆到右邊，然後對右控制器呼叫 `apply_filter`，因此 TreeView 鏡射左邊。這是為了搬移分析脈絡，不是重新從 Excel 讀取。若使用者在修改檔案後期待右窗格顯示不同狀態，他們必須重掃；同步從不透過 COM 開檔。

右窗格的存在會影響視窗幾何：首次建立時視窗寬度加倍；反之隱藏右窗格則回復單窗格寬度。若幾何亂了，檢查 `self.paned_window.add/remove` 的生命週期，避免殘留 frame。

---

## 4) 每窗格的 MVC：Controller、View、Tabs
每個窗格都是一個小型 MVC。`WorksheetController` 持有真相：COM 控制代碼（`xl`、`workbook`、`worksheet`）、最後連線痕跡（`last_workbook_path`、`last_worksheet_name`）、掃描 tuples（`all_formulas`），以及小型「檢視模型」（篩選、目前排序欄、由 Tree item id 到位址的 map）。控制器建立 `WorksheetView`，其再把元件與綁定交給 `ui/worksheet_ui.py`，讓標記（widgets）與膠水（事件）分離。

設計細節：建立 UI 後，控制器立即呼叫 `self.view.bind_ui_commands()` 綁定事件。此時序確保輸入框與按鈕已存在。若你調整 UI 結構，保持此順序。

`TabManager` 小而強大。當使用者在細節窗格點參照（「Navigate to」或「Read Only」），會在同一窗格建立新分頁。這些分頁是 Tk `ttk.Notebook` + `Text`，工具會插入樣式段落（標籤、數值、公式內容）與內嵌按鈕。若名稱衝突（同一目標開兩次），會附加 `(n)`，確保標題唯一而不覆蓋既有分頁。

實務上，這讓分析有「記憶」。你可以在應用內開啟跨活頁簿的一串儲存格，稍後再重讀。若長時間使用後性能顧慮，考慮清理分頁或提供「關閉 N 分鐘前的分頁」。

---

## 5) Excel 掃描：從 COM 到 Tuples
生命週期始於 `core/excel_scanner.py::refresh_data(controller, btn, scan_mode)`。若干策略選擇提升穩健性：
- 防禦式連線：先 `GetActiveObject("Excel.Application")`，再 `Dispatch`。若必須新啟 Excel，為避免幽靈工作階段，不自動開檔，而是請使用者自行開檔後再掃描。避免鎖檔或模態對話導致的脆弱自動化。
- 活頁簿/工作表繫結顯式：若取不到 ActiveWorkbook/ActiveSheet，給使用者可讀錯誤並清理 UI，而不是當場崩潰。
- 範圍選取人性化：預設 `UsedRange`，若是「所選範圍掃描」，使用先前由比較器或檢視模式取得的 `controller.selected_scan_address`。

重點在 `_get_formulas_from_excel(worksheet, range, scan_mode, progress_callback)`。它靠 `SpecialCells(xlCellTypeFormulas)` 找出含公式區域。對每一格：
- `formula = cell.Formula`（字串；Excel 回錯時可能為空）
- `type = classify_formula_type(formula)` → 若含 `[file.ext]` 則 external link；若含 `!` 則 local link；否則 formula。
- `value = cell.Value` 與 `display_value`：字串化、縮短至 50 字、None 則 "No Value"。
- `cell_text` 依模式為 "N/A (Quick Scan)" 或 `str(cell.Text)`。
- 位址為去 `$` 後的 `cell.Address`。
- tuple `(type, address, formula, display_value, cell_text)` 加入 `all_formulas_local`。

回傳是一個雙層契約：tuples 清單（消費者：controller）與計數（消費者：refresh_data 的進度列）。呼叫後，`refresh_data` 可能在「單格」情境下降維到原位址，接著交給 `apply_filter()` 實體化 UI 列。

回傳的消費者：
- `controller.all_formulas` 設為此清單。
- `apply_filter(controller)` 在目前篩選之下重讀此清單，填充 TreeView 並建立 `controller.cell_addresses`。
- 匯出函式讀取 TreeView（即已篩選的投影）。

---

## 6) 篩選、排序、選取與導覽
`core/worksheet_tree.py::apply_filter` 是正統的列表渲染器。輸入永遠是 `controller.all_formulas`；沒有其他資料來源。位址篩選很強，因為用了 `utils.range_optimizer.parse_excel_address` 正規化使用者輸入，如 `A`、`A:C`、`10:20`、`A1:C3`，再把每列的位址轉成 `(col_idx, row_idx)` 比對，做語義的包含測試，而非 regex 表面匹配。

排序狀態保存在控制器（`current_sort_column` 與方向 map）。點表頭切換升/降，並透過重寫標題文字（箭頭）顯示方向。排序只是再投影，不會改變 `controller.all_formulas` 本體。

選取（`on_select`）是應用發揮價值之處。選到一列時：
- 細節檢視重繪：標籤粗體、數值樣式、公式等寬字體。
- 兩個動作按鈕：
  - Explode：開啟深度依賴分析（第 8 節）。
  - Resolve：執行「單層」動態解析，印出「Resolved Formula」。刻意限制深度以維持回應性。
- 「Referenced Cell Values（非範圍）」若 Excel 已連線則即時計算：用 `core.link_analyzer.get_referenced_cell_values` 找出外部/本地/目前參照；每個參照顯示鍵與值，並插入按鈕：
  - Navigate to：透過 COM 跳至目標（`go_to_reference_with_option -> go_to_reference_new_tab` 亦會建立分頁）。
  - Fetch Cell：openpyxl 唯讀讀取，開分頁呈現資料與二級參照。

雙擊（`on_double_click`）專注在導覽：魯棒地找或重開活頁簿、激活 Excel、選取儲存格。錯誤會顯示給使用者並可復原。

回傳的消費者：
- `get_referenced_cell_values` 的 dict 供 UI 印出並生成每個參照的按鈕。
- `TabManager.create_detail_tab` 回傳 `Text` 供插入敘事與按鈕。

---

## 7) 參照解析與數值讀取（非爆炸路徑）
`core/link_analyzer.py` 連接公式字串與位址世界。它維護一組排序好的 regex 以：
- 偵測外部參照：可選引號路徑 + `[file]sheet!A1`，支援範圍。
- 偵測本地帶引號參照：`'Sheet With Spaces'!A1`。
- 偵測本地不帶引號參照：`Sheet!A1`，含中文名稱。
- 偵測當前工作表範圍：非屬外部或本地參照的一般 `A1:B10`。
- 偵測當前工作表單一格：無前置工作表標記的 `A1`。

核心關切是重疊：同一子字串不應被不同類別重複匹配。一個小型「span 台帳」記錄處理過的 `(start, end)`；任何重疊都會丟棄。因此程式會排序匹配並檢查 `is_span_processed`。

每個匹配被轉為顯示鍵與值：
- 外部單格：呼叫 `utils.excel_io.read_external_cell_value`，以 openpyxl/xlrd 讀值，不啟動 Excel。
- 本地單格：呼叫 `find_matching_sheet_func(sheet_name, workbook)`（由 `utils.excel_io.find_matching_sheet` 注入），再用 COM 讀值。
- 範圍：回傳 `(Range Reference)` 合成字串，刻意不嘗試列舉所有值。

回傳為 dict，鍵如 `fullpath|[file.xlsx]Sheet!A1` 或 `Sheet!A1`。UI 後續以 `|` 分割，顯示右半段但保留左半段給按鈕。

---

## 8) 依賴爆炸引擎（爆炸路徑）
爆炸器與輕量路徑不同在兩點：深度與語義。深度是它會沿參照遞迴建立樹直到達到最大層級；語義是它嘗試解析動態函數，否則參照抽取會失敗。

`utils/progress_enhanced_exploder.py` 提供：
- `ProgressCallback`：以 Tk StringVar 與 log pane 管理訊息；支援即時更新與帶時間戳的追加式日誌。
- `EnhancedDependencyExploder(max_depth, range_expand_threshold, progress_callback)`：工作者。組合安全的 `ExcelComManager` 與四個解算器（Indirect/Index/VLookup/HLookup）。每個節點：
  1) 以 `openpyxl_resolver.read_cell_with_resolved_references` 讀取，取得「外部索引已展開」的公式（非計算）。
  2) 正規化與檢查公式：若含 INDIRECT，呼叫 `IndirectSolver._resolve_indirect_with_excel` 請 Excel 把文字算出靜態參照（如 `'Sheet1'!A1`）；成功則回填、標記 `has_resolved`。
  3) 若含 INDEX/VLOOKUP/HLOOKUP，依序呼叫各自解算器，使公式更利於參照抽取。
  4) 以 `_parse_formula_references_accurate` 解析參照；範圍依閾值決定展開或摘要；單格則以深度+1 遞迴。
  5) 以 `range_processor.process_range` 為範圍附上 RxC 與短雜湊，讓大範圍有視覺錨點。
  6) 回傳包含顯示與診斷欄位的節點，父節點附加為子節點。

摘要統計包括：
- `total_nodes`、達到的 `max_depth`、`type_distribution`（formula/value/error/range/limit/circular）、動態統計（多少 INDIRECT/INDEX/V/HLOOKUP、多少解析成功、多少內部參照）。

圖形產生是友善但獨立的路徑：把樹轉為 `(nodes, edges)`，依檔名著色、分層標籤（位址、公式/解析後、值）、現代 CSS 配色，呼叫 `GraphGenerator.generate_graph()` 開啟 vis-network HTML。

回傳被誰消費：
- 彈窗的 `populate_tree` 以回傳的節點建構 Tk TreeView，並把節點詳情 JSON 放在 item tags，讓雙擊導覽不用重算。
- 「Generate Graph」呼叫 `convert_tree_to_graph_data` 與 `GraphGenerator.generate_graph`。

---

## 9) 檢視模式：為效率而生
檢視模式不是玩具 UI；它是給分析師的強意見工具。`InspectModeView` 預設只顯示左窗格；右窗格可切換。簡化控制器隱藏進度區與篩選/匯出/匯入按鈕，把主清單高度降到 2（表頭 + 一列），並在頂部加入「Scan Selected Cell」與「Close All Tabs」。

掃描流程鏡射一般模式的「所選範圍」：連 Excel、拿 Selection.Address、把單格擴為兩列、設相同 `selected_scan_*` 旗標、sleep 100ms（與一般模式節奏一致），呼叫 `refresh_data(self, temp_button, scan_mode="quick")`。掃描後自動選第一列並呼叫 `on_select`。左面板成為你在 Excel 點擊的「熱鏡」，細節區成為你當下的敘事舞台。

小貼心：隱藏/顯示右窗格會保留視窗的高度與位置，只是寬度對半增減，讓你不會迷失。

---

## 10) 工作空間工具：操作肌肉
`ui/workspace_view.py` 在你與 Excel 視窗之間加一層緩衝。它列舉開啟的活頁簿（名稱、路徑）與作用中工作表/儲存格，讓你啟用、串列化排列、最小化所有 Excel 視窗，並把集合存成 XLSX 以便回復。載入時，在 `AskToUpdateLinks = False` 下開檔以避免干擾提示，再嘗試還原工作表/儲存格。

此分頁對掃描是次要，但對操作是主要。當你稽核 10 個檔案與 30 張工作表時，會很感謝它。

---

## 11) 匯出/匯入/摘要：圍繞列表的 I/O
匯出（`core/worksheet_export.py::export_formulas_to_excel`）刻意保持簡單：尊重當前篩選（因為讀的是 TreeView），儲存位址 + 公式文字（前置 `'` 迫使 Excel 視為文字），並複製一個名為「backup」的備份工作表——你的安全網。

匯入（`import_and_update_formulas`）則反向：對話選取含兩欄的 XLSX，讀入位址/公式並寫入作用中 `controller.worksheet`。為避免 Excel 抖動，暫時把 Calculation=Manual、停用事件、關閉 CalculateBeforeSave；批次更新、更新進度列/標籤、最後復原設定並快速重掃。任何錯誤（如無效位址）都會收集並摘要顯示。

摘要（`core/worksheet_summary.py`）使用 `_get_summary_data(controller)` 取得當前列表投影，交給 `SummaryWindow`，用 regex 彙總唯一外部路徑。

---

## 12) OpenPyXL 解析器：讓外部連結更「人性」
`utils/openpyxl_resolver.py` 是個包裹 `openpyxl` 的精巧墊片，使活頁簿/工作表/儲存格物件能把公式字串改寫成更有意義的外部參照。Excel 會把外部連結存成如 `[1]Sheet!A1` 的索引，背後有 `_external_links` 陣列 mapping index → URI。此程式建立 `{index_str → formatted_path}` 的 map，其中 formatted_path 是以 `'path\[file.xlsx]` 起首的字串（注意引號與反斜線正規化），然後把任何 `[n]Sheet!` 片段改寫。

重要設計：此解析器不計算；只改寫。當儲存格資料型態是 `f`（公式）時，`ResolvedCellView.value` 回傳被改寫的公式；否則回傳原值。`read_cell_with_resolved_references` 會再以 `data_only=True` 載入第二本活頁簿讀取 Excel 留下的快取結果，讓你在不啟動 COM 與不重新計算的情況下取得「所見即所得」的合理值。

此層用於輕量路徑（唯讀分頁）與爆炸路徑（exploder）。若看到路徑有奇怪的雙斜線或引號錯置，從這裡開始除錯。程式嘗試對含空白或特殊字元的工作表名加引號；也嘗試不分大小寫匹配。

---

## 13) 交叉索引：回傳了什麼、誰在用
快速索引回傳形狀：
- `_get_formulas_from_excel` → List[Tuple[type, address, formula, display_value, cell_text]]
  - 消費者：`refresh_data` → `controller.all_formulas` → `apply_filter` → TreeView 列、`controller.cell_addresses`。
- `apply_filter`（無回傳、副作用）：Tree 列 + `cell_addresses` 映射；用於排序/同步/重掃。
- `get_referenced_cell_values` → Dict[display_key → value_text]
  - 消費者：`on_select` 組出參照區塊與按鈕；也用於內嵌「Resolved」。
- `read_cell_with_resolved_references` → Dict，鍵有 `formula|calculated_value|display_value|cell_type|has_external_references` 或錯誤對應。
  - 消費者：唯讀分頁與爆炸器。
- `explode_cell_dependencies_with_progress` → (dependency_tree, summary)
  - 消費者：彈窗樹、圖形產生器、匯出。
- 爆炸節點形狀 → Dict，含 `address/.../resolved_formula variants`。
  - 消費者：彈窗 Tree（tags 序列化 JSON）、圖形轉換器。

---

## 14) 例外處理、邊界與穩定性
重要的三類故障預防：
1) Excel COM 在 `SpecialCells` 無公式時會丟例外。我們辨識已知代碼並視為空結果。UI 仍顯示「No Formula Found」，並重置掃描旗標避免卡住。
2) 路徑把戲。外部參照可能 URL 編碼或雙斜線；我們正規化（單反斜線）、必要時解碼，並保留「短位址」與「完整位址」兩種風味，讓 UI 自如切換。
3) 檔案鎖。任何重型 COM 工作（爆炸器）都用超安全管理器拆解參考並反初始化 COM；配合 openpyxl 的唯讀操作，最大限度降低 OS 鎖定。

其他細節：
- 活頁簿搬家時的備援：以檔名與部分匹配搜尋已開啟活頁簿。
- 帶引號工作表名啟發式：遇到非英數加引號；必要時移除多餘引號。
- 範圍處理：大範圍以計數與雜湊摘要；小範圍展開，避免在細節中淹沒。

---

## 15) 設計選擇與權衡
- 兩條路徑（細節 vs 爆炸）：細節路徑立即而便宜，回答「這個公式參照了什麼？」；爆炸路徑回答「這些參照如何構成？」與「動態函數會怎樣？」分離兩者避免為了快速瀏覽而阻塞 UI。
- 快速 vs 完整掃描：大型稽核用快速保留節奏；重視格式時用完整較貼近事實。
- 延後右窗格：必要時才付出兩窗格的成本。若一開始就建立兩個控制器，COM 流量與記憶體都會加倍，使用者卻未必需要。
- 內嵌解析 vs 彈窗爆炸：內嵌是前菜——解析一層立即回饋；彈窗是正式分析，可匯出或繪圖。

---

## 16) 擴充指南
- 新動態函數（如 MATCH/XMATCH）：
  1) 實作 `*Solver`，API 類似 `IndexSolver`，接受 `(formula, workbook_path, sheet_name, cell_address)`，回傳 `{success, resolved_formula, internal_references, ...}`。
  2) 併入 `EnhancedDependencyExploder`（與 INDEX/VLOOKUP/HLOOKUP 並列）。確保一致更新 `has_resolved` 與解析欄位。
  3) 選擇性在 `on_select` 的「Resolve」區塊加入輕量路徑掛鉤。
- 新公式分類：擴充 `core/formula_classifier.classify_formula_type`，若新增類別/勾選框，調整 `apply_filter` 測試。
- 圖形標籤調整：授權位置在 `utils.dependency_converter`（多行標籤、提示、色彩分配）。
- 路徑強化：若採納 SharePoint/OneDrive 路徑，在 `openpyxl_resolver` 與 `link_analyzer` 補充正規化規則。

---

## 17) 疑難排解（進階）
- 「掃描找到 0 列」但你確定存在：確認 ActiveSheet 為含公式的工作表（Excel 可能選在圖表工作表）。試完整模式；快速模式雖略過 `cell.Text`，但仍會統計公式。
- 「Navigate to」開錯活頁簿：路徑可能已移動。若鍵以 `fullpath|` 開頭，先複製左半確認檔案是否存在；不存在就手動開啟，程式會以名稱匹配已開檔案。
- 爆炸深度停滯：提高 Max Depth。若範圍遮蔽了深度，降低 Range Expansion 閾值讓範圍展開成子格。
- 唯讀分頁的外部讀取錯誤：某些舊 .xls 較敏感；xlrd 只用於 .xls。毀損檔會回錯；UI 會顯示錯誤字串。
- 工作表名特殊字元：解析器積極加/去引號；在 UI 位址欄嘗試加引號或調整活頁簿避免特殊標點。

---

## 18) 端到端情境（敘事）
情境 A：「快速分流一個壞掉的儀表板」。
- 你開啟工作簿並選到一個 `#N/A` 的儲存格。在檢視模式按「Scan Selected Cell」。清單只有一列。細節顯示公式與參照。你對外部參照按「Fetch Cell」——唯讀分頁證實上游是 `N/A`。你按「Explode」，設定 Max Depth=5、Range Expansion=4。樹顯示一個 INDEX 解析到穩定範圍；你匯出 CSV 固定節點數。你知道是哪本上游活頁簿缺資料。

情境 B：「左右兩張表對比」。
- 在一般模式，左掃描 Sheet1。切到 Sheet2 掃描，再按「Sync 1→2」複製結果。此後右邊的排序與篩選鏡射左邊；篩選結果不同就表示差異。雙擊各自跳轉確認。

情境 C：「跨檔案串起外部鏈」。
- 在細節中看到外部 `[Budget.xlsx]Summary!C12`。你按「Fetch Cell」，得到解析後的公式與計算值。你按「Navigate to」開啟該檔；COM 活化視窗並選到 `C12`。接著你再爆炸，看看該值如何在另一工作簿生成。

---

## 19) 附錄：Regex、資料形狀與偽程式碼
節選（為清晰略寫）：
- 外部參照（link_analyzer）：
  `'?((?:[A-Z]:\\)?[^']*)\[([^\]]+\.(?:xlsx|xls|xlsm|xlsb))\]([^']*)'?'\s*!\s*(\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)`
- 本地帶引號：`'([^']+)'!(\$?[A-Z]{1,3}\$?\d{1,7}(...))`
- 本地不帶引號：`([A-Za-z0-9_\u4e00-\u9fa5][A-Za-z0-9_\s\.\u4e00-\u9fa5]{0,30})!(...)`
- 目前範圍：`(?<![!'\[\]A-Za-z0-9_\u4e00-\u9fa5])(\$?[A-Z]{1,3}\$?\d{1,7}:\s*\$?[A-Z]{1,3}\$?\d{1,7})(?![A-Za-z0-9_])`
- 目前單格：`(?<![!'\[\]A-Za-z0-9_\u4e00-\u9fa5])(\$?[A-Z]{1,3}\$?\d{1,7})(?![A-Za-z0-9_:])`

主要 tuple 形狀：
- `(type, address, formula, display_value, cell_text)` —— 與 Tree 欄位順序一致：type/address/formula/result/display_value。

爆炸節點欄位（常見）：
- `address, short_address, full_address, workbook_path, sheet_name, cell_address, value, calculated_value, formula, full_formula, short_formula, type, depth, children, error`，以及 `has_indirect/index/vlookup/hlookup` 與 `full_resolved_formula/short_resolved_formula`。

掃描偽碼：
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

爆炸偽碼：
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

本版本 2 有意識地做到「過度完整」。把它當作鷹架：新增解算器或更動解析規則時，把你的理由與前後資料形狀附在這裡，讓後來者承接你的心智成本。