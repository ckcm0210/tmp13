# `lib` 資料夾模組分析與改善建議（更新於 2025年8月16日）

> 更新（2025-08-17）
> - 部署限制：Graph 生成的 HTML 必須保持「單一檔案、自包含」形式。禁止將 JS/CSS 或資料（nodes/edges JSON）外部化或以 `<script src>` / `<link>` / fetch 載入外部檔案；所有資源與資料必須嵌入同一份 HTML 內，以符合工作環境要求（離線/封閉網路）。
> - 先前建議「外部檔化 JS/CSS」僅作為一般維護性建議；在本環境中屬於禁行策略。允許的改良是：在 Python 端以模板字串（或內嵌模板）組織 HTML/JS/CSS 結構，但輸出仍是一份完整、可獨立打開的 HTML（不引用外部資源）。


## 概況
- `lib/` 以前端靜態資源為主（JS/CSS），目前未包含 Python 檔案。
- 子資料夾：
  - `lib/bindings/utils.js`（假設由圖表或 UI 控制 HTML 使用）。
   - `lib/tom-select/`：下拉元件套件（`tom-select.complete.min.js`, `tom-select.css`）。
  - `lib/vis-9.1.2/`：圖形網路繪製（`vis-network.min.js`, `vis-network.css`）。

## 與後端的銜接
- `core/graph_generator.py` 目前將 JS/CSS 以巨型字串方式嵌入到輸出的 HTML；若要外部檔化，推薦：
  - 將 `vis-network.min.js/css` 與自訂前端程式（節點標籤切換、字體/寬度控制、重布局）搬到 `lib/` 下，
  - `graph_generator.py` 讀入模板 HTML 並注入 JSON 資料（nodes/edges + 初始 UI 狀態），
  - 以 `<script src>` / `<link>` 方式引入現有 `lib` 中的靜態資源。

## 建議
- 建立 `lib/templates/graph_template.html` 與 `lib/js/graph_viewer.js`，使前端可單獨迭代升級；並在倉庫根目錄加入簡短 README 指出如何在離線環境下正確開啟圖表。
