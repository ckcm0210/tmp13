# ISSUE: INDEX 解析後外部引用被重覆加引號／路徑符號錯亂（修復記錄）

更新日期：2025-08-20

## 1. 現象摘要
- 使用 INDEX 解析（resolve）後，原本正確的外部引用：
  - 原始：`'x:\4 ind\[file.xlsm]worksheet'!A1:B100`
  - 錯誤：`' 'x:\4 ind\[file.xlsm]worksheet' '!A1:B100`
  - 問題：外層多了一對單引號且含空白，變成 `"' '... ' '!"`。
- 另有個案：路徑中的 `\` 變成 `/`，甚至磁碟代號 `X:` 消失，變為 `'/4 pillars/workings/.../file.xlsm'`。

## 2. 影響範圍
- 主要影響 INDEX 解析完成後的 resolved formula 顯示與後續解析，可能導致引用被誤判或無法跳轉。

## 3. 根因分析（程式碼定位）
- 雙重正規化導致的引號重覆：
  - 檔案：`utils/solvers/index_solver.py`
  - 函式：`IndexSolver._normalize_windows_paths_in_formula`
  - 問題：Solver 內對整條公式再做一次路徑正規化替換（pattern.sub），與 Exploder 的權威正規化重覆執行，導致外部引用變成雙重引號格式。
- Exploder 內亦有正規化（保留）：
  - 檔案：`utils/progress_enhanced_exploder.py`
  - 函式：`EnhancedDependencyExploder._normalize_windows_paths_in_formula`（權威正規化點）
- short formula 顯示的 regex 輕微匹配錯誤：
  - 檔案：`utils/progress_enhanced_exploder.py`
  - 函式：`_create_short_formula`
  - 舊 regex 中 `[[` 造成不穩定匹配。

## 4. 修復方案
- 單一權威正規化：
  - 保留 Exploder 內的 `_normalize_windows_paths_in_formula` 作唯一正規化入口。
  - 將 INDEX Solver 內的 `_normalize_windows_paths_in_formula` 改為 no-op（不再修改字串）。
  - 在 INDEX Solver 的 `_resolve_index_with_excel_corrected_simple` 中，`resolved_formula` 直接回傳（不再進一步 normalize）。
- 修正 short formula regex：
  - 由 `r"'[^']*\[(\[[^\]]+\][^']+)'"` 改為 `r"'[^']*(\[[^\]]+\][^']*)'"`。

## 5. 變更細節（已提交）
- `utils/solvers/index_solver.py`
  - `_normalize_windows_paths_in_formula` → no-op。
  - return 結構中 `resolved_formula` 移除 solver 自行 normalize。
- `utils/progress_enhanced_exploder.py`
  - `_create_short_formula` 的 regex 修正。

## 6. 驗證與測試
- 工具：`tmp_rovodev_quick_reference_checker.py`（GUI/CLI）與 `tmp_rovodev_smoke_reference_tool.py`（CLI）。
- 用戶提供案例（已在工具中 PASS）：
  - 輸入：`'X:\\4 pillars\\workings\\2023\\working (2025.08.15 for prelim[ABC_2025 (2025.08.15).xlsm]input for table 1'!Q1`
  - 解析：
    - kind: external
    - workbook_path: `X:\\4 pillars\\workings\\2023\\working (2025.08.15 for prelim\\ABC_2025 (2025.08.15).xlsm`
    - file_name: `ABC_2025 (2025.08.15).xlsm`
    - sheet_name: `input for table 1`
    - cell_or_range: `Q1`
- 回歸測試腳本：`tmp_rovodev_regression_tests.py`（見下節）

## 7. 回歸測試腳本（smoke）
- 目標：
  1) 確認 `IndexSolver._normalize_windows_paths_in_formula` 再呼叫亦不會改變字串（no-op）。
  2) 以 `tmp_rovodev_smoke_reference_tool.parse_reference` 驗證外部引用仍正確拆解（保留 X: 與 `\`）。
- 結果：所有測試 PASS 才可合併。

## 8. 風險與後續建議
- 風險：
  - 若其他 solver（如 CHOOSE/OFFSET）未來加入自己的全域正規化，可能再次引發重覆處理；建議統一規範：路徑正規化只在 Exploder 內做。
- 建議：
  - 將常用 regex 提升為共用常數（`utils/patterns.py`），避免多處定義出現差異。
  - 爾後在 PR 中附上 `smoke_refs.txt` 的測試清單，配合 pre-commit 自動檢查。

## 9. 附錄：手動驗證步驟
1) 執行 GUI 工具：
```
python tmp_rovodev_quick_reference_checker.py
```
貼上你的引用，按「解析」。

2) CLI 批次（可用公司案例）：
```
python tmp_rovodev_smoke_reference_tool.py --file smoke_refs.txt
```

3) 預期：
- 不會出現 `"' '... ' '!"` 雙重引號情況。
- `workbook_path` 使用單反斜線並保留磁碟代號（如 `X:`）。
