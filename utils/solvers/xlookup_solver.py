# -*- coding: utf-8 -*-
"""
XLOOKUP Solver - 解析並靜態化 XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])
最小可用版：
- 假設精確匹配（match_mode=0 或省略），search_mode 采用預設
- 支援 lookup_array 為單列或單行；return_array 為單列或單行（高度/寬度需與 lookup_array 對齊）
- 對於更複雜矩形 return_array，若無法對齊，先返回不成功（後續可擴充）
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

from utils.solvers.param_evaluator import eval_to_number
from utils.range_utils import expand_shorthand_range

class XLookupSolver:
    def __init__(self, excel_manager, progress_callback, main_analyzer=None):
        self.excel_manager = excel_manager
        self.progress_callback = progress_callback
        self.main_analyzer = main_analyzer

    # ---- extract/split ----
    def _extract_all_xlookup(self, formula: str) -> List[Dict[str, Any]]:
        res: List[Dict[str, Any]] = []
        s = formula
        i = 0
        up = s.upper()
        while True:
            k = up.find('XLOOKUP(', i)
            if k == -1:
                break
            # Include optional legacy prefix _xlfn. if present (older Excel writes _xlfn.XLOOKUP)
            start_k = k
            if start_k >= 6 and up[start_k-6:start_k] == '_XLFN.':
                start_k = start_k - 6
            j = k + len('XLOOKUP(')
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
                content = s[k+len('XLOOKUP('):j-1]
                full_fn = s[start_k:j]
                res.append({'full_function': full_fn, 'content': content, 'start': start_k, 'end': j})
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

    def _parse_ref(self, ref_expr: str, wb: str, sh: str) -> Dict[str, Any]:
        """解析引用，返回資訊字典：
        {
          'success': True/False,
          'type': 'external'|'local'|'current',
          'prefix': "'<file_sheet>'!" or "'Sheet'!"/"Sheet!",
          'expanded': 'A1:A1048576' 之類展開範圍,
          'start_cell': 'A1',
          'target_sheet': 'Sheet 名'
        }
        支援：A:A, 1:1, A1:A99, 'Sh 1'!A:A, 'C:\\p\\[F.xlsx]Sh'!A:A
        """
        try:
            expr = ref_expr.strip().strip('"').strip("'")
            # external
            if '[' in expr and ']' in expr and '!' in expr:
                m = re.match(r"'?([^']*\[[^\]]+\][^']*)'?!(.+)", expr)
                if m:
                    file_sheet = m.group(1)
                    range_part = m.group(2)
                    sheet = file_sheet.split(']')[-1]
                    expanded, start_cell = expand_shorthand_range(wb, sheet, range_part)
                    return {'success': True, 'type': 'external', 'prefix': f"'{file_sheet}'!", 'expanded': expanded, 'start_cell': start_cell, 'target_sheet': sheet}
            # local sheet
            if '!' in expr:
                sh_name, rng = expr.split('!', 1)
                sh_name = sh_name.strip("'")
                expanded, start_cell = expand_shorthand_range(wb, sh_name, rng)
                # quote if needed
                quote = sh_name if not re.search(r"\s|[^A-Za-z0-9_]", sh_name) else f"'{sh_name}'"
                return {'success': True, 'type': 'local', 'prefix': f"{quote}!", 'expanded': expanded, 'start_cell': start_cell, 'target_sheet': sh_name}
            # current sheet
            expanded, start_cell = expand_shorthand_range(wb, sh, expr)
            quote = sh if not re.search(r"\s|[^A-Za-z0-9_]", sh) else f"'{sh}'"
            return {'success': True, 'type': 'current', 'prefix': f"{quote}!", 'expanded': expanded, 'start_cell': start_cell, 'target_sheet': sh}
        except Exception as e:
            return {'success': False, 'error': str(e)}

    def resolve_xlookup(self, formula: str, workbook_path: str, sheet_name: str, cell_address: str) -> Dict[str, Any]:
        try:
            self.progress_callback.update_progress(f"[XLOOKUP] 開始解析: {formula}")
            blocks = self._extract_all_xlookup(formula)
            try:
                print(f"[XLOOKUP-DBG] ENTRY formula[:200]={str(formula)[:200]}")
                print(f"[XLOOKUP-DBG] found {len(blocks)} blocks")
                for _k, _b in enumerate(blocks):
                    print(f"[XLOOKUP-DBG] block meta#{_k+1}: start={_b.get('start')} end={_b.get('end')} full='{str(_b.get('full_function'))[:120]}'")
            except Exception:
                pass
            if not blocks:
                return {'success': False, 'error': 'No XLOOKUP functions found'}

            resolved = formula
            static_refs: List[str] = []
            calc_details: List[Dict[str, Any]] = []
            internal_refs: List[Dict[str, Any]] = []

            # 由右至左處理，避免替換影響後續區塊定位
            blocks_sorted = sorted(blocks, key=lambda x: x.get('start', 0), reverse=True)
            for i, blk in enumerate(blocks_sorted, 1):
                print(f"[XLOOKUP-DBG] replacing slice {blk.get('start')}:{blk.get('end')} full='{str(blk.get('full_function'))[:120]}'")
                params = self._split_params(blk['content'])
                if len(params) < 3:
                    continue
                raw_lookup = params[0]
                raw_lookup_array = params[1]
                raw_return_array = params[2]
                lookup_value = _sanitize_external_refs(raw_lookup)
                lookup_array = _sanitize_external_refs(raw_lookup_array)
                return_array = _sanitize_external_refs(raw_return_array)
                print(f"[XLOOKUP-DBG] params raw lookup={raw_lookup} lookup_array={raw_lookup_array} return_array={raw_return_array}")
                print(f"[XLOOKUP-DBG] params sanitized lookup={lookup_value} lookup_array={lookup_array} return_array={return_array}")
                # ignore optional params in MVP

                # parse arrays（延後到下方用 _parse_ref 返回資訊字典處理）

                # orientation helpers will be used after parsing lu_info/rt_info
                def _is_col_vector(rng: str) -> bool:
                    rng = rng.replace('$','')
                    if ':' not in rng:
                        return True
                    a,b = rng.split(':',1)
                    ac, ar = re.match(r'([A-Z]+)(\d+)', a).groups()
                    bc, br = re.match(r'([A-Z]+)(\d+)', b).groups()
                    return ac==bc and ar!=br
                def _is_row_vector(rng: str) -> bool:
                    rng = rng.replace('$','')
                    if ':' not in rng:
                        return True
                    a,b = rng.split(':',1)
                    ac, ar = re.match(r'([A-Z]+)(\d+)', a).groups()
                    bc, br = re.match(r'([A-Z]+)(\d+)', b).groups()
                    return ar==br and ac!=bc

                # compute MATCH row/col offset using Excel
                try:
                    # 使用 parse 資訊而非單純 expanded range，確保前綴正確
                    lu_info = self._parse_ref(lookup_array, workbook_path, sheet_name)
                    rt_info = self._parse_ref(return_array, workbook_path, sheet_name)
                    if not lu_info.get('success') or not rt_info.get('success'):
                        self.progress_callback.update_progress("[XLOOKUP] 引用解析失敗")
                        continue
                    lu_exp = lu_info['expanded']
                    rt_exp = rt_info['expanded']

                    # 判斷向量方向
                    def _is_col_vector(rng: str) -> bool:
                        rng = rng.replace('$','')
                        if ':' not in rng:
                            return True
                        a,b = rng.split(':',1)
                        ac, ar = re.match(r'([A-Z]+)(\d+)', a).groups()
                        bc, br = re.match(r'([A-Z]+)(\d+)', b).groups()
                        return ac==bc and ar!=br
                    def _is_row_vector(rng: str) -> bool:
                        rng = rng.replace('$','')
                        if ':' not in rng:
                            return True
                        a,b = rng.split(':',1)
                        ac, ar = re.match(r'([A-Z]+)(\d+)', a).groups()
                        bc, br = re.match(r'([A-Z]+)(\d+)', b).groups()
                        return ar==br and ac!=bc

                    lu_is_col = _is_col_vector(lu_exp)
                    lu_is_row = _is_row_vector(lu_exp)
                    rt_is_col = _is_col_vector(rt_exp)
                    rt_is_row = _is_row_vector(rt_exp)
                    if (lu_is_col and not rt_is_col) and (lu_is_row and not rt_is_row):
                        self.progress_callback.update_progress("[XLOOKUP] lookup/return 向量方向不一致")
                        continue

                    # 根據向量方向構建 MATCH 範圍與前綴
                    if lu_is_col:
                        first_col_letter = re.match(r'([A-Z]+)', lu_info['start_cell'].replace('$','').upper()).group(1)
                        m_min_row = re.match(r'[A-Z]+(\d+)', lu_info['expanded'].replace('$','')).group(1)
                        # 將範圍鎖定為完整列（例如 L1:L1048576），再交给 Excel 計算，確保會越過前面空行
                        match_range = f"{first_col_letter}1:{first_col_letter}1048576"
                    else:
                        first_row_num = int(re.match(r'[A-Z]+(\d+)', lu_info['start_cell'].replace('$','')).group(1))
                        # 完整行
                        match_range = f"A{first_row_num}:XFD{first_row_num}"

                    # 加上外部或本地前綴
                    match_prefix = lu_info['prefix'] if lu_info['type'] in ('external','local') else ''
                    safe_match_range = f"{match_prefix}{match_range}"

                    # 送 Excel 計算 MATCH（精確匹配），取得位置（1-based）
                    mres = self.excel_manager.calculate_safely(f"MATCH({lookup_value}, {safe_match_range}, 0)", workbook_path, sheet_name, cell_address)
                    if not mres or not mres.get('success'):
                        self.progress_callback.update_progress(f"[XLOOKUP] MATCH 失敗: {mres}")
                        continue
                    pos = int(float(str(mres['static_reference']).strip()))
                except Exception as e:
                    self.progress_callback.update_progress(f"[XLOOKUP] 位置解析失敗: {e}")
                    continue

                # compute final cell in return_array
                try:
                    def parse_cell(c: str) -> Tuple[int,int]:
                        m = re.match(r'([A-Z]+)(\d+)', c.replace('$','').upper())
                        cc = 0
                        for ch in m.group(1):
                            cc = cc*26 + (ord(ch)-ord('A')+1)
                        return cc, int(m.group(2))
                    def col_letters(n:int)->str:
                        s=''
                        while n>0:
                            n-=1
                            s = chr(ord('A')+(n%26)) + s
                            n//=26
                        return s
                    rt_clean = rt_exp.replace('$','')
                    if ':' in rt_clean:
                        a,b = rt_clean.split(':',1)
                        ac, ar = parse_cell(a)
                        bc, br = parse_cell(b)
                    else:
                        ac, ar = parse_cell(rt_clean)
                        bc, br = ac, ar
                    if rt_is_col:
                        final_col = ac
                        final_row = ar + pos - 1
                    elif rt_is_row:
                        final_col = ac + pos - 1
                        final_row = ar
                    else:
                        # rectangular not yet supported robustly
                        self.progress_callback.update_progress("[XLOOKUP] 暫不支援矩形 return_array")
                        continue
                    final_cell = f"{col_letters(final_col)}{final_row}"
                except Exception as e:
                    self.progress_callback.update_progress(f"[XLOOKUP] 最終 cell 計算失敗: {e}")
                    continue

                # build static reference with robust prefix detection (handle external refs with '!' inside directory names)
                try:
                    # prefer external pattern: '<dir>[file]sheet'!
                    m_ext = re.search(r"'([^']*\[[^\]]+\][^']*)'!", return_array)
                    if m_ext:
                        prefix = f"'{m_ext.group(1)}'!"
                        static_ref = f"{prefix}{final_cell}"
                        print(f"[XLOOKUP-DBG] prefix(external)={prefix}")
                    elif '!' in return_array:
                        # local sheet (sheet names cannot contain '!')
                        sheet_part = return_array.split('!', 1)[0].strip("'")
                        # quote if needed
                        sheet_q = sheet_part if not re.search(r"\s|[^A-Za-z0-9_]", sheet_part) else f"'{sheet_part}'"
                        prefix = f"{sheet_q}!"
                        static_ref = f"{prefix}{final_cell}"
                        print(f"[XLOOKUP-DBG] prefix(local)={prefix}")
                    else:
                        # current sheet fallback
                        sheet_q = sheet_name if not re.search(r"\s|[^A-Za-z0-9_]", sheet_name) else f"'{sheet_name}'"
                        prefix = f"{sheet_q}!"
                        static_ref = f"{prefix}{final_cell}"
                        print(f"[XLOOKUP-DBG] prefix(current)={prefix}")
                except Exception as e:
                    print(f"[XLOOKUP-DBG] build prefix exception: {e}; fallback to current sheet")
                    static_ref = f"{sheet_name}!{final_cell}"

                # replace substring（優先使用切片定位）
                try:
                    start_pos = blk.get('start', None)
                    end_pos = blk.get('end', None)
                    print(f"[XLOOKUP-DBG] replace using slice start={start_pos} end={end_pos} -> {static_ref}")
                    if isinstance(start_pos, int) and isinstance(end_pos, int) and 0 <= start_pos < end_pos <= len(resolved):
                        before = resolved[:start_pos]
                        after = resolved[end_pos:]
                        resolved = before + static_ref + after
                        print(f"[XLOOKUP-DBG] replaced snippet before='{before[-60:] if len(before)>60 else before}' after='{after[:60] if len(after)>60 else after}'")
                    else:
                        resolved = resolved.replace(blk['full_function'], static_ref)
                        print("[XLOOKUP-DBG] fallback to string replace")
                except Exception as e:
                    print(f"[XLOOKUP-DBG] slice replace exception: {e}; fallback to string replace")
                    resolved = resolved.replace(blk['full_function'], static_ref)
                static_refs.append(static_ref)
                calc_details.append({'original_function': blk['full_function'], 'content': blk['content'], 'final_ref': static_ref, 'pos': pos})

            return {
                'success': len(static_refs)>0,
                'resolved_formula': resolved,
                'static_references': static_refs,
                'calculation_details': calc_details,
                'original_formula': formula,
                'internal_references': internal_refs
            }
        except Exception as e:
            return {'success': False, 'error': str(e), 'original_formula': formula, 'internal_references': []}
