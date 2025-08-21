# 將 Smoke 工具整合到 pre-commit（繁體中文）

更新日期：2025-08-20

本指南說明如何把 `tmp_rovodev_smoke_reference_tool.py` 整合成 pre-commit 的輕量檢查，讓你在每次 commit 前自動跑一次靜態引用解析檢查，幾秒內把關是否有回歸。

## 1. 新增檔案（已由工具建立）
- `.pre-commit-config.yaml`
- `tmp_rovodev_run_smoke_precommit.py`
- `smoke_refs_example.txt`（示例，請視需要複製/改名為 `smoke_refs.txt`）

## 2. 安裝 pre-commit
```
pip install pre-commit
pre-commit install
```
- 之後每次 `git commit` 會自動執行 `.pre-commit-config.yaml` 內的本地 hook。

## 3. 設定輸入資料
- 預設讀取專案根目錄下的 `smoke_refs.txt`（一行一個引用）。
- 若檔案不存在，pre-commit 檢查會跳過（不阻擋 commit）。
- 你可以把 `smoke_refs_example.txt` 複製為 `smoke_refs.txt` 再修改：
```
cp smoke_refs_example.txt smoke_refs.txt
# 編輯 smoke_refs.txt，貼上你公司真實案例
```
- 亦可以用環境變數指定路徑：
```
set SMOKE_REFS_FILE=C:\my\cases.txt   # Windows CMD
$env:SMOKE_REFS_FILE="C:\\my\\cases.txt"  # PowerShell
export SMOKE_REFS_FILE=/path/to/cases.txt   # bash
```

## 4. 手動執行 pre-commit 自測
```
pre-commit run --all-files
```
- 會顯示解析結果的 JSONL，若任何一行出現 `errors` 或 `kind=unknown`，會以非 0 結束，阻擋 commit。

## 5. 常見問題
- Q：我未建立 `smoke_refs.txt`，commit 會唔會 fail？
  - A：不會。未找到輸入檔案時，此 hook 會顯示 skip 訊息並通過。
- Q：點解我見到 `kind=unknown`？
  - A：代表該行格式不被識別。請檢查是否屬於動態公式或超出工具支援範圍；或提供例子讓我們增強解析器。
- Q：可唔可以一次過測大量案例？
  - A：可以，把所有案例放入 `smoke_refs.txt`；每次 commit 都會快速掃一遍。

## 6. 進階
- 若你把常用 regex 集中到 `utils/patterns.py`，並讓 `tmp_rovodev_smoke_reference_tool.py` 同主系統共用，pre-commit 檢查的結果會更貼近實際行為。
- 可配合 CI（如 GitHub Actions）在 PR 上同樣跑 `pre-commit run --all-files`。

完成！之後你只要維護 `smoke_refs.txt` 的案例清單，就可以在提交程式前自動做「幾秒 smoke 檢查」。
