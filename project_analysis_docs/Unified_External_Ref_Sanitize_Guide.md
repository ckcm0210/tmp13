# 外部引用 Sanitize/Normalize 準則（Unified Guide）

更新日期：2025-08-20

本文件定義一套在專案內通用、可重用的外部引用（External Reference）清理與正規化規則，說明何時、如何、在哪些模組應用，並附帶測試清單與常見陷阱。目標是讓 INDEX / VLOOKUP / HLOOKUP / OFFSET 等 solver 以及 Exploder 對外部引用的處理保持一致、可靠。

---

## 1. 什麼是「外部引用」
- Excel 中外部引用的語法為：`'dir\[file.ext]sheet'!A1` 或 `A1:B20`
  - 整段路徑 + 檔名 + 工作表名置於單引號內，末尾接 `!`
  - file.ext 常見：xlsx / xls / xlsm / xlsb
  - sheet 名可含空格/中文/多種符號，只要外層單引號存在，即安全
  - dir 以 Windows 路徑為主（允許含空格、括號與符號）

常見變化（合法）：
- `'<dir>\[Book.xlsx]Sheet 1'!A1`
- `'<dir with ! exclam>\[File.xlsm]工作表(最終)'!C3:D10`

---

## 2. 問題來源（為何會壞掉）
在多個步驟（正規化、字串拼接、替換）後，外部引用片段容易殘留「非法格式」：
- 雙重單引號：`''...''!`（重複正規化或替換造成）
- 引號與驚嘆號之間有空白：`' ... ' !`（字串拼接插入空格）
- 外部引用片段內連續反斜線：`\\`（字串轉義殘留）

這些殘留會讓 Excel COM 在計算參數（如 MATCH、或解析 table/array）時失敗，進而導致 solver 無法得出 row/col 以及最終靜態儲存格，表面上就像「resolve 完同未 resolve 一樣」。

---

## 3. Sanitize（清理）規則（泛化，非硬編碼）
僅在「外部引用片段」生效（即 `'<dir>[file]sheet'!` 這段），其他內容不變：

1) 收合雙重單引號：
- `''([^']*\[[^\]]+\][^']*)''(\s*!\s*)` → `'\1'\2`

2) 移除引號與 `!` 之間的空白：
- `'\s*(\[[^\]]+\][^']*)\s*'\s*!` → `'\1'!`

3) 在外部引用片段內，將連續反斜線收斂為單反斜線：
- 只處理 `'<segment>'!` 中的 `<segment>`，將 `\\` → `\`

為什麼安全？
- 規則只匹配外部引用特徵（單引號包裹 + 中含 `[file]` + 結尾 `!`），不會對公式其他部分動手；
- 即使資料夾名稱含 `!`、`@`、`#`、`;` 等符號，因為判斷依賴外層單引號與 `!` 結尾，不會誤判。

---

## 4. Normalize（整段正規化）規則（Exploder 層）
對整條公式做一次權威正規化，只重寫 `'<dir>[file]sheet'!` 片段：
- 將 `dir` 使用 `os.path.normpath()` 標準化，之後統一為 Windows 單反斜線 `\`；必要時在目錄尾部補 `\`
- 仍然包含上一節 Sanitize 的 1/2 條清理（避免二次處理的殘留）

使用建議：
- Exploder 在呼叫 solver 之前先做 normalize；solver 回傳後（resolved_formula）可再 normalize 一次，確保 display 一致。

---

## 5. 何時使用哪一個
- Exploder（全域）：`Normalize` 整段公式
  - 入口：收到公式 → Normalize → 交給對應 solver
  - 出口：solver 回來的 resolved → Normalize → 回傳 UI/下一步
- Solver（局部）：對「會交給 Excel 計算或要解析的參數」做 `Sanitize`
  - INDEX：array / row / col
  - VLOOKUP：lookup_value / table_array / col_index / range_lookup
  - HLOOKUP：lookup_value / table_array / row_index / range_lookup
  - OFFSET：reference / rows / cols / height / width（以及展開前的 ref_expr）

注意：
- 「只在 solver 的參數層做 Sanitize」，避免 solver 再對整段公式做 Normalize（會造成雙重處理）。

---

## 6. 替換策略（避免錯位與漏換）
- 多函數情況（同一條公式內出現多個 INDEX/VLOOKUP 等）：
  1) 先用抽取器拿到每個函數片段的 `start/end`
  2) 按 `start` 由大至小（右至左）處理
  3) 優先用位置切片 `formula[:start] + static_ref + formula[end:]` 做替換；
     - 若無 `start/end`（舊資料結構），才後備用 `str.replace()`；
- 好處：前一次替換不會影響後續區塊定位；就算經 Normalize 字面有差異，仍能準確替換。

---

## 7. 專案內目前的落地情況（對齊狀態）
- Exploder：`utils/progress_enhanced_exploder.py::_normalize_windows_paths_in_formula`
  - 已包含 Normalize（含 1/2 清理），呼叫 solver 前後會套用
- INDEX：`utils/solvers/index_solver.py`
  - `Sanitize` 已套在 array/row/col；替換改為右至左並使用位置切片；Debug 打點完善
- VLOOKUP：`utils/solvers/vlookup_solver.py`
  - `Sanitize` 已套在 lookup/table/col_index/range_lookup；替換右至左 + 位置切片；Debug 打點完善
- HLOOKUP：`utils/solvers/hlookup_solver.py`
  - `Sanitize` 已套用（建議補全 Debug 打點，便於追查）
- OFFSET：`utils/solvers/offset_solver.py`
  - `Sanitize` 已套用（建議補全 Debug 打點，便於追查）

---

## 8. 測試清單（最少集）
以 `tmp_rovodev_regression_tests.py` 與 `tmp_rovodev_quick_reference_checker.py` 驗證：

A) 外部引用字串（解析層）
- `'C:\path with space\[Sales Q3.xlsm]数据 表'!B2:D10`
- `'C:\中文 路徑\[報表 2025(最終版).xlsm]總 表'!A1:C3`
- `'C:\Has#Hash\[A@B;C.xlsx]Sheet_一'!A10:D20`
- `'C:\..\!space folder\[New Test File.xlsx]工作表 1'!G13:J15`

B) INDEX + MATCH（Resolver 層）
- `=INDEX('…'!F15:H17, MATCH("A", '…'!E15:E17, 0), MATCH("B", '…'!F14:H14, 0))`
- `=INDEX(U12:W14, 1, 3)`（本地 + 當前工作表）

C) VLOOKUP/HLOOKUP（Resolver 層）
- `=VLOOKUP("A", '…'!G13:J15, 2, FALSE)`
- `=VLOOKUP(LEFT(G1,1), '…'!G13:J15, 2, FALSE)`
- `=HLOOKUP("Q2", '…'!A1:Z10, 5, FALSE)`

D) OFFSET（Resolver 層）
- `=OFFSET('…'!B2, 3, 2)`
- `=OFFSET('…'!B2:E5, 1, 1, 2, 3)`

預期：
- 解析層：`quick_reference_checker` 正確拆出 kind=file/sheet/cell_or_range，無錯誤
- Resolver 層：計算（MATCH/row/col）成功，替換為靜態儲存格；Resolved Formula 無 `''…''!` 與 `' … ' !` 殘留

---

## 9. 常見陷阱與避免
- 雙重正規化：同一條公式不要在多處 Normalize；統一在 Exploder 層處理。
- 過度清理：Sanitize 只應作用於外部引用片段，避免改動一般字符串或表達式。
- 替換順序與方法：多函數務必右至左 + 位置切片；字面 replace 僅作後備。
- Debug：為每個 solver 保留可開關的調試輸出（ENTRY/params raw & sanitized/array_info/MATCH/final/ref/replace slice），出事時才容易對位。

---

## 10. 推薦後續工作
- HLOOKUP / OFFSET：補齊完整 Debug 打點（與 INDEX/VLOOKUP 對齊）
- 共用化：當 inline 策略穩定後，可將 Sanitize 規則集中到 `utils/sanitize.py`，所有 solver 與 Exploder 共用；或在 `utils/patterns.py` 暫存正則常數
- 擴充回歸案例：把公司常見公式加入 `tmp_rovodev_cases_*`，配合 `tmp_rovodev_regression_tests.py` 一鍵健檢

---

如需我把本準則應用到文檔或程式碼其他位置（例如 UI 顯示、匯出），或需要我幫你為 HLOOKUP/OFFSET 補全 Debug 打點，請告知。