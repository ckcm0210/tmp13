# -*- coding: utf-8 -*-
"""
CHOOSE Solver - 將 CHOOSE(index, arg1, arg2, ...) 中被選中的「引用/範圍」還原為靜態 A1 引用或範圍。
- 僅當被選的 argK 是引用/範圍時才視為成功（has_resolved）。
- 若被選的是純值（非引用），則不視為成功（讓引擎維持原狀），避免把常值硬塞入公式破壞依賴追蹤。
- 支援公式中間子字串替換，例如：=1+CHOOSE(2, Sheet!A1, Sheet!B1) → =1+Sheet!B1
"""
from __future__ import annotations

import re
from typing import List, Dict, Any, Tuple

from utils.solvers.param_evaluator import eval_to_number
import os

# 參考 ParamEvaluator 的靜態引用模式
_EXT_REF_RE = re.compile(r"'?(?P<file_sheet>[^']*\[[^\]]+\][^']*)'?\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)", re.IGNORECASE)
_LOCAL_Q_RE = re.compile(r"'(?P<sheet>[^']+)'\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)", re.IGNORECASE)
_LOCAL_U_RE = re.compile(r"(?P<sheet>[A-Za-z0-9_\u4e00-\u9fa5][A-Za-z0-9_\s\.\u4e00-\u9fa5]{0,30})\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)", re.IGNORECASE)
_CURR_RE = re.compile(r"^(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)$", re.IGNORECASE)


def _quote_sheet_if_needed(sheet_name: str) -> str:
    if re.search(r"\s|[^A-Za-z0-9_]", sheet_name):
        if not (sheet_name.startswith("'") and sheet_name.endswith("'")):
            return f"'{sheet_name}'"
    return sheet_name


def _norm_path(path: str) -> str:
    p = os.path.normpath(path).replace("/", "\\").replace("\\\\", "\\")
    return p


class ChooseSolver:
    def __init__(self, excel_manager, progress_callback, main_analyzer=None):
        self.excel_manager = excel_manager
        self.progress_callback = progress_callback
        self.main_analyzer = main_analyzer

    # --- extract / split ---
    def _extract_all_choose_functions(self, formula: str) -> List[Dict[str, Any]]:
        res: List[Dict[str, Any]] = []
        s = formula
        i = 0
        upper = s.upper()
        while True:
            k = upper.find('CHOOSE(', i)
            if k == -1:
                break
            j = k + len('CHOOSE(')
            depth = 1
            in_quotes = False
            while j < len(s) and depth > 0:
                ch = s[j]
                if ch == '"':
                    in_quotes = not in_quotes
                elif not in_quotes:
                    if ch == '(':
                        depth += 1
                    elif ch == ')':
                        depth -= 1
                j += 1
            if depth == 0:
                content = s[k+len('CHOOSE('):j-1]
                full_func = s[k:j]
                res.append({'full_function': full_func, 'content': content, 'start': k, 'end': j})
            i = j
        return res

    def _split_params(self, content: str) -> List[str]:
        params = []
        cur = []
        depth = 0
        in_quotes = False
        for ch in content:
            if ch == '"':
                in_quotes = not in_quotes
                cur.append(ch)
                continue
            if not in_quotes:
                if ch == '(':
                    depth += 1
                elif ch == ')':
                    depth -= 1
                elif ch == ',' and depth == 0:
                    params.append(''.join(cur).strip())
                    cur = []
                    continue
            cur.append(ch)
        if cur:
            params.append(''.join(cur).strip())
        return params

    # --- reference parse ---
    def _parse_static_reference(self, s: str, current_wb: str, current_sh: str) -> Tuple[str, str, str] | None:
        s = (s or '').strip()
        # external
        m = _EXT_REF_RE.match(s)
        if m:
            file_sheet = m.group('file_sheet')
            cell = m.group('cell').replace('$', '')
            if ']' in file_sheet:
                path_part, after = file_sheet.split('[', 1)
                file_name, sheet_part = after.split(']', 1)
                path_norm = _norm_path(path_part)
                if path_norm and not path_norm.endswith('\\'):
                    full_path = os.path.join(path_norm, file_name)
                else:
                    full_path = path_norm + file_name
            else:
                full_path = os.path.join(os.path.dirname(current_wb), file_sheet)
                sheet_part = current_sh
            sheet = sheet_part.strip("'")
            return full_path, sheet, cell
        # local quoted
        m = _LOCAL_Q_RE.match(s)
        if m:
            return current_wb, m.group('sheet'), m.group('cell').replace('$', '')
        # local unquoted
        m = _LOCAL_U_RE.match(s)
        if m:
            return current_wb, m.group('sheet'), m.group('cell').replace('$', '')
        # current sheet only cell
        m = _CURR_RE.match(s)
        if m:
            return current_wb, current_sh, m.group('cell').replace('$', '')
        return None

    # --- public API ---
    def resolve_choose(self, formula: str, workbook_path: str, sheet_name: str, cell_address: str) -> Dict[str, Any]:
        try:
            self.progress_callback.update_progress(f"[CHOOSE] 開始解析: {formula}")
            blocks = self._extract_all_choose_functions(formula)
            if not blocks:
                return {'success': False, 'error': 'No CHOOSE functions found', 'original_formula': formula, 'internal_references': []}

            resolved = formula
            static_refs: List[str] = []
            calc_details: List[Dict[str, Any]] = []
            internal_refs: List[Dict[str, Any]] = []

            for i, blk in enumerate(blocks, 1):
                params = self._split_params(blk['content'])
                if len(params) < 2:
                    continue
                index_expr = params[0]
                args = params[1:]

                # 計算 index（交給 Excel；可處理 TEXT/ROW/COL/MATCH 等）
                try:
                    idx_num = int(round(eval_to_number(index_expr, workbook_path, sheet_name, cell_address, self.excel_manager)))
                except Exception as e:
                    self.progress_callback.update_progress(f"[CHOOSE] index 計算失敗: {e}")
                    continue
                if idx_num < 1 or idx_num > len(args):
                    self.progress_callback.update_progress(f"[CHOOSE] index 越界: {idx_num}")
                    continue

                chosen = args[idx_num - 1]
                # 嘗試把 chosen 當「引用/範圍」解析
                ref = self._parse_static_reference(chosen, workbook_path, sheet_name)
                if not ref:
                    # 被選不是引用 → 當不成功處理，保留原樣
                    calc_details.append({'original_function': blk['full_function'], 'content': blk['content'], 'chosen': chosen, 'note': 'chosen is not a reference'})
                    continue
                target_wb, target_sh, target_cell = ref
                # 組合靜態引用字串（標準化路徑、加單引號）
                target_wb = _norm_path(target_wb)
                sheet_quoted = _quote_sheet_if_needed(target_sh)
                if target_wb and (os.path.basename(target_wb) in target_wb):
                    # external
                    static_ref = f"'{os.path.dirname(target_wb)}\\[{os.path.basename(target_wb)}]{target_sh}'!{target_cell}"
                else:
                    # local/current（使用工作表！）
                    static_ref = f"{sheet_quoted}!{target_cell}"

                # 替換子字串
                resolved = resolved.replace(blk['full_function'], static_ref)
                static_refs.append(static_ref)
                calc_details.append({'original_function': blk['full_function'], 'content': blk['content'], 'chosen': chosen, 'static_reference': static_ref})

            return {
                'success': len(static_refs) > 0,
                'resolved_formula': resolved,
                'static_references': static_refs,
                'calculation_details': calc_details,
                'original_formula': formula,
                'internal_references': internal_refs
            }
        except Exception as e:
            return {'success': False, 'error': str(e), 'original_formula': formula, 'internal_references': []}
