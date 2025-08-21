# tmp_rovodev_smoke_reference_tool 使用說明（繁體中文）

更新日期：2025-08-20

## 1. 工具簡介
`tmp_rovodev_smoke_reference_tool.py` 是一個「輕量、無需 Excel COM」的字串解析工具，用於快速檢查與示範「Excel 靜態引用」的解析是否正確，並把一段引用（例如 `'C:\路 徑\[檔案.xlsx]表 1'!$A$1:$B$20`）即時「斬件」成為易讀、可比對的結構化欄位。

用途包括：
- 作為日常「smoke 測試」：重構解析邏輯、更新 regex、整合共用常數後，幾秒內驗證是否有回歸（爆煲）。
- 作為「工具箱」：在公司環境不斷丟入真實例子，檢查路徑/檔名/工作表名/範圍是否被正確辨識與正規化。
- 作為「對齊標準」：團隊對「解析與正規化」有共同語言，避免各自解讀不一致。

## 2. 設計重點
- 無需開啟 Excel 或使用 COM，執行速度快、可攜性高。
- 優先重用現有專案內的穩定 regex 與邏輯（utils.exploder_helpers 的 `_EXT_RE`/`_LOC_Q_RE`/`_LOC_U_RE`/`_REL_RE`）。若無法匯入，會使用備援 regex，確保工具仍可運作。
- 支援一般 A1 或 A1:B2；亦在可行時嘗試展開簡寫如 `A:B`、`1:10`（透過 `utils.range_utils.expand_shorthand_range`，若不可用則保守返回原樣）。
- Windows 路徑自動正規化（單反斜線 \）。

## 3. 位置
- 檔案：`tmp_rovodev_smoke_reference_tool.py`（專案根目錄）

## 4. 前置需求
- Python 3.8+（無需安裝 Excel 或 win32com）
- 可選：若要更貼近主系統解析行為，建議確保：
  - `utils/exploder_helpers.py` 可被匯入（提供共用 regex）。
  - `utils/range_utils.py` 可被匯入（提供簡寫範圍展開）。

## 5. 使用方法
### 5.1 互動模式（預設）
```
python tmp_rovodev_smoke_reference_tool.py
```
- 輸入：每行一段引用；輸入 `quit` 或 Ctrl+C 離開。
- 輸出：每行一個 JSON 結果。

### 5.2 單一輸入
```
python tmp_rovodev_smoke_reference_tool.py "'C:\\path with space\\[Sales Q3.xlsm]数据 表'!$B$2:$D$10"
```
- 直接回傳解析後的 JSON。

### 5.3 批次模式（每行一段引用）
```
python tmp_rovodev_smoke_reference_tool.py --file refs.txt
```
- `refs.txt` 每行一段引用。
- 輸出為 JSONL（每行一個 JSON），適合再用其他工具過濾/比對。

## 6. 輸入支援的引用型態（示意）
- 外部引用（External）：
  - `'<dir>\\[file.xlsx]Sheet'!$A$1`、`...!$A$1:$B$20`
  - 允許路徑含空格、中文（CJK）；工作表名含空格需加引號。
- 本地引用（Local）：
  - `'Sheet 名'!A1`、`Sheet_一!C3`、`Sheet!A1:B2`
- 相對引用（Relative）：
  - `C3`（不含 `!` 與檔案/工作表，視為相對儲存格）
- 簡寫範圍（Shorthand Ranges）：
  - `A:B`、`1:10`（在可行時嘗試展開；否則保守返回）

## 7. 輸出欄位定義（JSON）
- `input`：原始輸入字串。
- `kind`：`external` | `local` | `relative` | `unknown`。
- `workbook_path`：完整檔案路徑（external 時）；已正規化（單反斜線）。
- `file_name`：檔名（external 時）。
- `sheet_name`：工作表名稱（local/external 時）。
- `cell_or_range`：A1 或 A1:B2；已去除 `$`。
- `is_range`：是否為範圍（布林值）。
- `normalized_display`：短顯示（如 `[File.xlsx]Sheet!A1:B2`、`Sheet!C3`）。
- `errors`：錯誤列表（字串陣列）。

## 8. 範例
### 8.1 外部引用（含空格 + 中文表）
輸入：
```
'C:\\path with space\\[Sales Q3.xlsm]数据 表'!$B$2:$D$10
```
輸出（示意）：
```json
{
  "kind": "external",
  "workbook_path": "C:\\path with space\\Sales Q3.xlsm",
  "file_name": "Sales Q3.xlsm",
  "sheet_name": "数据 表",
  "cell_or_range": "B2:D10",
  "is_range": true,
  "normalized_display": "[Sales Q3.xlsm]数据 表!B2:D10",
  "errors": []
}
```

### 8.2 本地引用（未加引號的工作表名）
輸入：
```
Sheet_一!C3
```
輸出（示意）：
```json
{
  "kind": "local",
  "workbook_path": "",
  "file_name": "",
  "sheet_name": "Sheet_一",
  "cell_or_range": "C3",
  "is_range": false,
  "normalized_display": "Sheet_一!C3",
  "errors": []
}
```

### 8.3 相對引用
輸入：
```
D40
```
輸出（示意）：
```json
{
  "kind": "relative",
  "sheet_name": "",
  "cell_or_range": "D40",
  "is_range": false,
  "normalized_display": "D40",
  "errors": []
}
```

### 8.4 簡寫範圍（A:B / 1:10）
輸入：
```
'C:\\路 徑\\[檔案.xlsx]表 1'!A:B
```
可能輸出（示意）：
```json
{
  "kind": "external",
  "workbook_path": "C:\\路 徑\\檔案.xlsx",
  "file_name": "檔案.xlsx",
  "sheet_name": "表 1",
  "cell_or_range": "A:B",        
  "is_range": true,
  "normalized_display": "[檔案.xlsx]表 1!A:B",
  "errors": []
}
```
> 註：若 `utils.range_utils.expand_shorthand_range` 可用，工具會嘗試展開為矩形範圍；否則保守返回原簡寫（如需完整展開，可改用主系統內其它功能）。

## 9. 錯誤與回傳碼
- `errors` 欄位：列出本筆解析所遇到的問題（例如 `unrecognized format`）。
- 程式回傳碼（Exit Code）：
  - `0`：成功（或互動模式正常結束）。
  - `1`：批次檔案路徑不存在。
  - `2`：有解析錯誤（單筆輸入失敗，或批次模式包含至少一筆錯誤）。

## 10. 常見問題（FAQ）
- Q：會唔會打開 Excel 檔案？
  - A：不會。呢個工具只做字串層的解析與正規化。
- Q：點解有時簡寫範圍冇展開？
  - A：工具只在 `utils.range_utils` 可用時嘗試展開；否則保守返回原樣，避免誤判。需要強制展開時，建議使用主系統內專門的範圍展開邏輯。
- Q：點樣確保同主系統行為一致？
  - A：工具會優先重用 `utils.exploder_helpers` 內的 regex 與解析規則；若無法匯入，會使用兼容的備援 regex。

## 11. 與主系統一致性
- Regex 來源：
  - 優先使用 `utils.exploder_helpers` 的 `_EXT_RE` / `_LOC_Q_RE` / `_LOC_U_RE` / `_REL_RE`。
  - 這確保 `external/local/relative` 的判斷與欄位提取盡量與主系統同步。
- 路徑正規化：`os.path.normpath` 並轉為單反斜線（Windows 標準）。

## 12. 限制與建議
- 不處理動態函數（如 INDIRECT/INDEX/MATCH 等）——這是「靜態引用」解析工具。
- 不讀檔、不驗證檔案是否存在（只做字串層面）；若要驗真，需要配合主系統的 I/O 模組。
- 若要提升效能與一致性，建議逐步把常用 regex 提升為「模組常數」或集中到共用模組（如 `utils/patterns.py`），並讓工具與主系統共享同一套規則。

## 13. 版本與變更
- 2025-08-20：初版發佈（互動/單一/批次模式；重用主系統 regex；可選展開簡寫範圍）。

## 14. Roadmap（可選）
- 增加 `--json` 輸入模式（一次餵 JSON 陣列，輸出 JSON 陣列）。
- 支援 `=` 開首的公式：自動抽取第一個靜態引用並解析。
- 提供 `--strict` 模式：簡寫範圍必須強行展開；否則列錯。

---
如需示範用的 `refs.txt` 範例或將工具整合到 pre-commit/CI，請告知，我們可再提供模板與最佳實踐建議。