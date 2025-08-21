# -*- coding: utf-8 -*-
"""
Sanitize/Normalize helpers for Excel external references.
- sanitize_external_refs_in_expr: 清理單段參數字串（供各 solver 在把參數交給 Excel 計算前使用）
- normalize_windows_external_refs: 權威正規化整段公式中的外部引用（供 Exploder 層使用）

規則（泛化，非硬編碼特定字詞）：
1) 收合雙重單引號：''dir[file]sheet''! → 'dir[file]sheet'!
2) 去除引號與 ! 之間空白：'  [file]sheet'! → '[file]sheet'!
3) 在外部引用片段內，將 \\ 收斂為 \（避免字串化後殘留）

注意：僅針對外部引用樣式 'dir[filename.ext]sheet'! 生效，不改其他公式內容。
"""
from __future__ import annotations

import re
import os
from urllib.parse import unquote as _unq

# pattern to match external ref: 'dir[File.xlsx]Sheet'!
_EXT_QUOTED_BANG = re.compile(r"'([^']*\[[^\]]+\][^']*)'!", re.IGNORECASE)


def sanitize_external_refs_in_expr(s: str) -> str:
    """清理單段參數字串中的外部引用殘留（雙引號/空白/重複反斜線）。
    僅對 external ref 片段生效；其他字串不變。
    """
    if not isinstance(s, str) or not s:
        return s
    try:
        # 1) ''dir[file]sheet''! → 'dir[file]sheet'!
        s = re.sub(r"''([^']*\[[^\]]+\][^']*)''(\s*!\s*)", r"'\1'\2", s)
        # 2) '  [file]sheet'! → '[file]sheet'!
        s = re.sub(r"'\s*(\[[^\]]+\][^']*)\s*'\s*!", r"'\1'!", s)
        # 3) 收斂外部引用片段裡的 \\ → \
        def _repl(m: re.Match) -> str:
            seg = m.group(1)
            seg = seg.replace('\\\\', '\\')
            return f"'{seg}'!"
        s = _EXT_QUOTED_BANG.sub(_repl, s)
        return s
    except Exception:
        return s


def normalize_windows_external_refs(formula: str) -> str:
    """權威正規化整段公式中的外部引用，保留單層引號；移除空白；收斂 \\。
    僅針對 'dir[file]sheet'! 片段，不影響其餘部分。
    """
    if not isinstance(formula, str) or not formula:
        return formula
    try:
        # 先按片段 normalize 目錄分隔符
        def _repl_norm(m: re.Match) -> str:
            d_f_sh = m.group(1)
            # split to dir + [file]sheet
            if '[' in d_f_sh:
                dir_part, rest = d_f_sh.split('[', 1)
                dir_part = _unq(dir_part or '')
                dir_norm = os.path.normpath(dir_part).replace('/', '\\').replace('\\\\', '\\')
                if dir_norm and not dir_norm.endswith('\\'):
                    dir_norm += '\\'
                return f"'{dir_norm}[{rest}'!"
            return m.group(0)
        s = re.sub(r"'([^']*\[[^\]]+\][^']*)'!", _repl_norm, formula)
        # 再做清理：''...''! → '...'!，以及移除 ' 與 ! 之間空白
        s = re.sub(r"''([^']*\[[^\]]+\][^']*)''(\s*!\s*)", r"'\1'\2", s)
        s = re.sub(r"'\s*(\[[^\]]+\][^']*)\s*'\s*!", r"'\1'!", s)
        return s
    except Exception:
        return formula
