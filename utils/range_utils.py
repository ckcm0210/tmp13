# -*- coding: utf-8 -*-
"""
Utilities for expanding Excel shorthand ranges like "1:10" or "A:B" into
rectangular A1-style ranges using the worksheet's used extents.
"""
import re
from typing import Tuple

try:
    import openpyxl
except Exception:
    openpyxl = None

def _col_num_to_letters(col_num: int) -> str:
    res = ''
    n = int(col_num)
    while n > 0:
        n -= 1
        res = chr(ord('A') + (n % 26)) + res
        n //= 26
    return res or 'A'

def expand_shorthand_range(workbook_path: str, sheet_name: str, range_part: str) -> Tuple[str, str]:
    """
    Expand shorthand Excel ranges into rectangular A1 ranges using worksheet extents.

    Examples:
      - "1:10" -> "A1:<last_col_letters>10"
      - "A:B"  -> "A1:B<last_row>"
      - "A1:B10" -> unchanged
      - "A1" -> unchanged

    Returns (expanded_range, start_cell)
    """
    rp = (range_part or '').replace('$', '').strip()
    if not rp:
        return rp, rp

    # Already rectangular (contains a cell reference with row and column)
    if ':' in rp:
        left, right = rp.split(':', 1)
        # If left is a full cell, we can keep it; else compute below
        start_cell = left if re.match(r'^[A-Z]+\d+$', left.upper()) else left
    else:
        start_cell = rp

    # row range like 1:10
    m_row = re.match(r'^(\d+):(\d+)$', rp)
    if m_row and openpyxl is not None:
        start_r = int(m_row.group(1)); end_r = int(m_row.group(2))
        try:
            wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
            sh = wb[sheet_name]
            max_col = getattr(sh, 'max_column', 26) or 26
            letters = _col_num_to_letters(max_col)
            wb.close()
            return f"A{start_r}:{letters}{end_r}", f"A{start_r}"
        except Exception:
            # Fallback to Z
            letters = 'Z'
            return f"A{start_r}:{letters}{end_r}", f"A{start_r}"

    # column range like A:B
    m_col = re.match(r'^([A-Z]+):([A-Z]+)$', rp)
    if m_col and openpyxl is not None:
        start_c = m_col.group(1); end_c = m_col.group(2)
        try:
            wb = openpyxl.load_workbook(workbook_path, data_only=True, read_only=True)
            sh = wb[sheet_name]
            max_row = getattr(sh, 'max_row', 1048576) or 1048576
            wb.close()
            return f"{start_c}1:{end_c}{max_row}", f"{start_c}1"
        except Exception:
            # Fallback to 1048576 rows
            return f"{start_c}1:{end_c}1048576", f"{start_c}1"

    # Single cell or already rectangular
    if ':' in rp:
        left = rp.split(':', 1)[0]
        left_clean = left.replace('$', '')
        if re.match(r'^[A-Z]+\d+$', left_clean.upper()):
            return rp, left_clean
        # If left is row-only or col-only, try to normalize
        m_cell = re.match(r'^([A-Z]+)(\d+)$', left_clean.upper())
        if m_cell:
            return rp, left_clean
        # Can't normalize; return original
        return rp, left_clean
    else:
        return rp, rp
