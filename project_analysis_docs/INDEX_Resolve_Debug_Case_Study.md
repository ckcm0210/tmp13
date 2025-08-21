# INDEX 解析 Debug 案例研究（雙引號/路徑正規化 → 修復）

更新日期：2025-08-20

## 1. 背景與現象
- 使用 INDEX + MATCH 的外部引用公式，在 Resolve 後出現：
  - 雙重單引號：`''C:\... [file.xlsx]工作表 2''!$A$1`（應為 `'C:\... [file.xlsx]工作表 2'!$A$1`）
  - 引號與驚嘆號（!）之間出現空白：`' [file.xlsx]Sheet' !A1`
- 結果導致：
  - MATCH(...) 傳入非法 external ref，Excel COM 計算報錯（-2146827284）
  - INDEX 無法計出 row/col ，最終未替換為靜態儲存格（仍是原範圍）

## 2. 兩次失敗的關鍵原因
- 失敗 #1（雙重引號）
  - 根因：Exploder 與 IndexSolver 各自對整段公式做路徑正規化，出現「重覆處理」
  - 現象：`''...''!` 及 `"' ... ' !"` 這類殘留
  - 影響：MATCH(...) 無法交由 Excel 正常計算數值
- 失敗 #2（Excel 計算失敗）
  - 根因：即使 Exploder 修正，IndexSolver 在將 row/col 交由 Excel 計算時，仍未對參數內的雙引號/空白殘留做清理
  - 現象：row_calc / col_calc 皆失敗（COM 例外）

## 3. 修復方案（成功）
- 單一權威正規化（Exploder 層）
  - `utils/progress_enhanced_exploder.py::_normalize_windows_paths_in_formula`
    - 正規化 `'dir\\[file]sheet'!`
    - 清理 `''...''! → '...'!`
    - 清理 `"' ... ' !" → "'...'!"`
- 停止 IndexSolver 重覆正規化
  - `utils/solvers/index_solver.py::_normalize_windows_paths_in_formula` → no-op
  - `resolved_formula` 直接由 Exploder 統一正規化
- 參數 sanitize（IndexSolver 層）
  - `array/row/col` 在交給 Excel 計算之前，套用通用清理（collapse 雙引號、去除引號與 ! 的空白、收斂 \\ → \）

## 4. Debug 觀察（失敗 → 成功）
- 失敗時（節錄）：
  ```
  [INDEX-DBG] calc row via Excel: MATCH("A",''C:\... [New Test File 28.xlsx]工作表 2''!$E$15:$E$17,0)
  [INDEX-DBG] row_calc: {'success': False, 'error': ... -2146827284 ...}
  ```
- 成功時（節錄）：
  ```
  [INDEX-DBG] params array='C:\... [New Test File 28.xlsx]工作表 2'!$F$15:$H$17 | row=MATCH("A",'C:\... [New Test File 28.xlsx]工作表 2'!$E$15:$E$17,0) | col=MATCH("B",'C:\... [New Test File 28.xlsx]工作表 2'!$F$14:$H$14,0)
  [INDEX-DBG] sanitized params array=...（單引號、無空白）
  [INDEX-DBG] row_calc: {'success': True, 'static_reference': '1.0', 'calculation_result': 1.0, ...}
  [INDEX-DBG] col_calc: {'success': True, 'static_reference': '2.0', 'calculation_result': 2.0, ...}
  [INDEX-DBG] array_info: {'type': 'external', 'prefix': "'C:\\...\\[New Test File 28.xlsx]工作表 2'!", 'start_cell': 'F15'}
  [INDEX-DBG] final_cell=G15
  [INDEX-DBG] built static_ref='C:\... [New Test File 28.xlsx]工作表 2'!G15
  ```

## 5. sanitize 係咩？
- 白話：
  - 將「不應該存在」嘅格式殘留清一清，還原到 Excel 能解析的外部引用語法（外層單引號、'dir\\[file]sheet'!），唔改變合法內容
- 規則（泛化，非硬編碼特定文字）：
  1) 收合雙引號：`''([^']*\[[^\]]+\][^']*)''(\s*!\s*) → '\1'\2`
  2) 去掉引號與 ! 之間空白：`'\s*(\[[^\]]+\][^']*)\s*'\s*! → '\1'!`
  3) 路徑段的雙反斜線 → 單反斜線（僅限於外部引用片段中）
- 用處：
  - 保證傳入 Excel 的 MATCH/INDEX 參數符合語法，避免 COM 計算報錯
  - 不依賴「!space folder」等硬編碼字串；對其他符號（@、#、; 等）同樣有效

## 6. 後續建議
- 調用計算前（所有 solver）統一套用 sanitize，避免類似殘留再現
- 增加 smoke/regression 範例（含空格/中文/括號/混合符號、@/#/; 等符號）
- 保持 Exploder 為唯一正規化入口，solver 層只 sanitize 自己用到的參數（不再全域替換）

## 7. 附：本次修正的檔案
- utils/solvers/index_solver.py
  - 移除內部 normalize（no-op）
  - 加入 _sanitize_external_refs 並在 array/row/col 入參前套用
  - 加入 [INDEX-DBG] 日誌
- utils/progress_enhanced_exploder.py
  - _normalize_windows_paths_in_formula 新增雙引號/空白清理
  - 在 call INDEX solver 前先 normalize；回傳後再次 normalize
  - 加入 [INDEX-DBG] solver 成功/失敗打印

---
如需更多實例驗證，請使用：
- `tmp_rovodev_quick_reference_checker.py`（貼引用 → 立刻拆解）
- `tmp_rovodev_regression_tests.py --file tmp_rovodev_cases_extended.txt`（批次健檢引用/整段公式）
