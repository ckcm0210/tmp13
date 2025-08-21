# -*- coding: utf-8 -*-
"""
OFFSET Solver - 將 OFFSET(reference, rows, cols, [height], [width]) 還原為靜態 A1 引用或矩形範圍。
符合 solvers_interface_spec.md 的統一介面。
"""
from __future__ import annotations

import re
from typing import List, Dict, Any, Tuple

# inline sanitize for external refs: ''...''! -> '...'!, trim spaces before !, collapse \\ -> \\ inside quoted external ref segments
_SAN_EXT_BANG = re.compile(r"'([^']*\[[^\]]+\][^']*)'!", re.IGNORECASE)

def _sanitize_external_refs(s: str) -> str:
    if not isinstance(s, str) or not s:
        return s
    try:
        s = re.sub(r"''([^']*\[[^\]]+\][^']*)''(\s*!\s*)", r"'\1'\2", s)
        s = re.sub(r"'\s*(\[[^\]]+\][^']*)\s*'\s*!", r"'\1'!", s)
        def _repl(m: re.Match) -> str:
            seg = m.group(1)
            seg = seg.replace('\\\\', '\\')
            return f"'{seg}'!"
        s = _SAN_EXT_BANG.sub(_repl, s)
        return s
    except Exception:
        return s

class OffsetSolver:
    def __init__(self, excel_manager, progress_callback, main_analyzer=None):
        self.excel_manager = excel_manager
        self.progress_callback = progress_callback
        self.main_analyzer = main_analyzer

    # --- Helpers ---
    def _normalize_windows_paths_in_formula(self, formula: str) -> str:
        try:
            if not formula or not isinstance(formula, str):
                return formula
            pattern = re.compile(r"'([^']*\[[^\]]+\][^']*)'!")
            def repl(m):
                text = m.group(1)
                if '[' in text:
                    path_part, rest = text.split('[', 1)
                    import os
                    norm = os.path.normpath(path_part)
                    norm = norm.replace('/', '\\').replace('\\\\', '\\')
                    return f"'{norm}[{rest}'!"
                return m.group(0)
            return pattern.sub(repl, formula)
        except Exception:
            return formula

    def _quote_sheet_if_needed(self, sheet_name: str) -> str:
        try:
            s = str(sheet_name)
            if re.search(r"\s|[^A-Za-z0-9_]", s):
                if not (s.startswith("'") and s.endswith("'")):
                    return f"'{s}'"
            return s
        except Exception:
            return sheet_name

    def _parse_cell_address(self, cell_address: str) -> Tuple[int, int]:
        m = re.match(r'([A-Z]+)(\d+)', cell_address.upper())
        if not m:
            raise ValueError(f"Invalid cell address: {cell_address}")
        col_letters, row_num = m.groups()
        col = 0
        for ch in col_letters:
            col = col * 26 + (ord(ch) - ord('A') + 1)
        return col, int(row_num)

    def _col_num_to_letters(self, col_num: int) -> str:
        res = ""
        n = int(col_num)
        while n > 0:
            n -= 1
            res = chr(ord('A') + (n % 26)) + res
            n //= 26
        return res or 'A'

    def _extract_all_offset_functions(self, formula: str) -> List[Dict[str, Any]]:
        res: List[Dict[str, Any]] = []
        s = formula
        i = 0
        upper = s.upper()
        while True:
            k = upper.find('OFFSET(', i)
            if k == -1:
                break
            # bracket matching
            j = k + len('OFFSET(')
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
                content = s[k+len('OFFSET('):j-1]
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

    def _is_simple_number(self, s: str) -> bool:
        try:
            float(s.strip())
            return True
        except Exception:
            return False

    def _eval_to_int(self, expr: str, wb: str, sh: str, addr: str) -> int:
        from utils.solvers.param_evaluator import eval_to_number
        try:
            return int(round(eval_to_number(expr, wb, sh, addr, self.excel_manager)))
        except Exception as e:
            raise ValueError(f"Failed to eval OFFSET param: {expr}; {e}")

    def _expand_reference(self, ref_expr: str, wb: str, sh: str) -> Tuple[str, str, str]:
        """Return (kind, prefix, start_cell)
        kind: external|local|current
        prefix: "'C:\\p\\[F.xlsx]Sheet'!" or "Sheet!" or "'Sheet'!"
        start_cell: top-left cell of the reference (e.g., A1)
        """
        ref = ref_expr.strip().strip('"').strip("'")
        # external
        if '[' in ref and ']' in ref and '!' in ref:
            m = re.match(r"'?([^']*\[[^\]]+\][^']*)'?!(.+)", ref)
            if m:
                file_sheet_part = m.group(1)
                range_part = m.group(2)
                from utils.range_utils import expand_shorthand_range
                expanded_range, start_cell = expand_shorthand_range(wb, file_sheet_part.split(']')[-1], range_part)
                return 'external', f"'{file_sheet_part}'!", start_cell
        # local sheet
        if '!' in ref:
            sheet_part, range_part = ref.split('!', 1)
            sheet_part = sheet_part.strip("'")
            from utils.range_utils import expand_shorthand_range
            expanded_range, start_cell = expand_shorthand_range(wb, sheet_part, range_part)
            return 'local', f"{self._quote_sheet_if_needed(sheet_part)}!", start_cell
        # current sheet
        from utils.range_utils import expand_shorthand_range
        expanded_range, start_cell = expand_shorthand_range(wb, sh, ref)
        return 'current', f"{self._quote_sheet_if_needed(sh)}!", start_cell

    # --- Public API ---
    def resolve_offset(self, formula: str, workbook_path: str, sheet_name: str, cell_address: str) -> Dict[str, Any]:
        try:
            self.progress_callback.update_progress(f"[OFFSET] 開始解析: {self._normalize_windows_paths_in_formula(formula)}")
            offset_funcs = self._extract_all_offset_functions(formula)
            if not offset_funcs:
                return {'success': False, 'error': 'No OFFSET functions found', 'original_formula': formula, 'internal_references': []}

            resolved = formula
            static_refs: List[str] = []
            calc_details: List[Dict[str, Any]] = []
            internal_refs: List[Dict[str, Any]] = []

            # 由右至左處理，避免替換影響後續區塊定位
            offset_funcs_sorted = sorted(offset_funcs, key=lambda x: x.get('start', 0), reverse=True)
            for i, of in enumerate(offset_funcs_sorted, 1):
                print(f"[OFFSET-DBG] replacing slice {of.get('start')}:{of.get('end')} full='{str(of.get('full_function'))[:120]}'")
                self.progress_callback.update_progress(f"[OFFSET] 處理OFFSET#{i}: {of['content']}")
                params = self._split_params(of['content'])
                if len(params) < 3:
                    self.progress_callback.update_progress("[OFFSET] 參數不足")
                    continue

                raw_ref = params[0]
                raw_rows = params[1]
                raw_cols = params[2]
                raw_height = params[3] if len(params) > 3 else None
                raw_width = params[4] if len(params) > 4 else None

                ref_expr = _sanitize_external_refs(raw_ref)
                rows_expr = _sanitize_external_refs(raw_rows)
                cols_expr = _sanitize_external_refs(raw_cols)
                height_expr = _sanitize_external_refs(raw_height) if raw_height not in (None, '') else None
                width_expr = _sanitize_external_refs(raw_width) if raw_width not in (None, '') else None
                print(f"[OFFSET-DBG] params raw ref={raw_ref} rows={raw_rows} cols={raw_cols} height={raw_height} width={raw_width}")
                print(f"[OFFSET-DBG] params sanitized ref={ref_expr} rows={rows_expr} cols={cols_expr} height={height_expr} width={width_expr}")

                # 內部引用（參考）
                try:
                    if self.main_analyzer:
                        refs = self.main_analyzer._parse_formula_references_accurate(f"={ref_expr}", workbook_path, sheet_name)
                        internal_refs.extend(refs)
                except Exception:
                    pass

                # 展開起點
                kind, prefix, start_cell = self._expand_reference(ref_expr, workbook_path, sheet_name)
                print(f"[OFFSET-DBG] expand kind={kind} prefix={prefix} start_cell={start_cell}")
                start_col, start_row = self._parse_cell_address(start_cell)

                # 參數求值
                r = self._eval_to_int(rows_expr, workbook_path, sheet_name, cell_address)
                c = self._eval_to_int(cols_expr, workbook_path, sheet_name, cell_address)
                h = self._eval_to_int(height_expr, workbook_path, sheet_name, cell_address) if height_expr not in (None, '') else None
                w = self._eval_to_int(width_expr, workbook_path, sheet_name, cell_address) if width_expr not in (None, '') else None

                # 高寬默認為原引用尺寸（若 ref 是單一格，則默認 1x1）
                base_h = 1 if ':' not in ref_expr else None
                base_w = 1 if ':' not in ref_expr else None
                # 如需要，可透過 expand_shorthand_range 取得完整矩形後計算高寬；此處最小可用版本先以 1x1 為基準，
                # 後續可擴展：讀取 expanded_range 以判定 ref 尺寸。

                final_h = h if h and h > 0 else (base_h or 1)
                final_w = w if w and w > 0 else (base_w or 1)

                # 計算目標左上角
                final_row = start_row + r
                final_col = start_col + c
                final_tl = f"{self._col_num_to_letters(final_col)}{final_row}"

                # 構建結果引用
                if final_h == 1 and final_w == 1:
                    static_ref = f"{prefix}{final_tl}"
                else:
                    br = f"{self._col_num_to_letters(final_col + final_w - 1)}{final_row + final_h - 1}"
                    static_ref = f"{prefix}{final_tl}:{br}"

                # 替換（優先使用切片定位）
                try:
                    start_pos = of.get('start', None)
                    end_pos = of.get('end', None)
                    print(f"[OFFSET-DBG] replace using slice start={start_pos} end={end_pos} -> {static_ref}")
                    if isinstance(start_pos, int) and isinstance(end_pos, int) and 0 <= start_pos < end_pos <= len(resolved):
                        before = resolved[:start_pos]
                        after = resolved[end_pos:]
                        resolved = before + static_ref + after
                        print(f"[OFFSET-DBG] replaced snippet before='{before[-60:] if len(before)>60 else before}' after='{after[:60] if len(after)>60 else after}'")
                    else:
                        resolved = resolved.replace(of['full_function'], static_ref)
                        print("[OFFSET-DBG] fallback to string replace")
                except Exception as e:
                    print(f"[OFFSET-DBG] slice replace exception: {e}; fallback to string replace")
                    resolved = resolved.replace(of['full_function'], static_ref)
                static_refs.append(static_ref)
                calc_details.append({
                    'original_function': of['full_function'],
                    'content': of['content'],
                    'static_reference': static_ref,
                    'params': {
                        'reference': ref_expr,
                        'rows': rows_expr,
                        'cols': cols_expr,
                        'height': height_expr,
                        'width': width_expr
                    },
                    'computed': {
                        'start_cell': start_cell,
                        'offset_row': r,
                        'offset_col': c,
                        'final_top_left': final_tl,
                        'final_height': final_h,
                        'final_width': final_w
                    }
                })

            return {
                'success': len(static_refs) > 0,
                'resolved_formula': self._normalize_windows_paths_in_formula(resolved),
                'static_references': static_refs,
                'calculation_details': calc_details,
                'original_formula': formula,
                'internal_references': internal_refs
            }

        except Exception as e:
            self.progress_callback.update_progress(f"[OFFSET] 解析異常: {e}")
            return {'success': False, 'error': str(e), 'original_formula': formula, 'internal_references': []}
