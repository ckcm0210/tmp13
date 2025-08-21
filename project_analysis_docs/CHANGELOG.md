# 變更紀錄（最近重點）

日期：2025-08-XX

本輪重點（以低侵入方式完成）

- Read Only（Fetch Cell）行為統一
  - 新增共用函式 `analyze_formula_references_for_readonly(controller, text_widget, wb, sh, formula_str, section_title)`，集中處理「解析 → 讀值 → 建按鈕」，支援：
    - 外部單格引用 `[file]sheet!A1`（以 openpyxl/xlrd 讀值）
    - 本地單格引用 `sheet!A1`（以 openpyxl_resolver 讀值）
    - 相對引用（`F16`、`D6` 等，當前工作表）
  - Read Only 分頁「初步引用清單」已改用共用函式，且避免重覆顯示。

- Resolved 區塊（Read Only）
  - 本地引用改以 openpyxl_resolver 讀值，含空格/特殊字元工作表名自動加單引號重試。

- Navigate to 分頁一致化
  - 新增 Explode 與 Resolve 按鈕，與 Main/Read Only 行為一致。

- 介面文字統一
  - 所有「Read Only」按鈕改為「Fetch Cell」。

- 範圍引用（Range）安全處理
  - 在 utils.openpyxl_resolver 中：讀到範圍（openpyxl 回傳 tuple）時，回傳 `(Range Reference: NxM, sha256=...)`，並提供 `range_rows/range_cols/range_hash`。
  - 在 read_reference_openpyxl 入口：範圍優先交由 resolver 處理；若例外再 fallback。

- Debug 規範（部分）
  - 新增/強化標記：`[READONLY-ANALYZE]`、`[READONLY-ANALYZE->Buttons]`、`[RO-Resolved-Local-Read]`、`[NAV-Resolve]`、`[RO-Range]` 等，鏈路清晰。

已知問題 / 待辦

- Explode 視窗的進度 log 偶爾在視窗關閉後仍被更新（需加入 `winfo_exists()` 檢查去噪）。
- Read Only 的「Resolved」引用清單仍使用現有穩定邏輯；建議下一輪完全改為呼叫共用函式以進一步統一。
- 若某些情境未顯示出範圍的 NxM + hash，請回報對應分頁「Calculated/Displayed」段落以便收斂 UI 顯示。
