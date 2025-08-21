# -*- coding: utf-8 -*-
"""
ParamEvaluator - Unified parameter evaluation helper for dynamic solvers.
Converts an arbitrary Excel expression into a numeric value by:
  1) parsing simple numeric literals
  2) delegating to Excel (excel_manager.calculate_safely)
  3) when Excel returns a static reference (e.g. Sheet!L2 or 'C:\path\[File.xlsx]Sh'!A1),
     read that cell's value and convert to number
This keeps ROW/COLUMN/MATCH/TEXT/LEFT/... in Excel, avoiding per-function solvers.
"""
from __future__ import annotations

import re
from typing import Tuple, Any

from utils.openpyxl_resolver import read_cell_with_resolved_references
import os

_NUM_RE = re.compile(r"^[+-]?(?:\d+(?:\.\d+)?|\.\d+)(?:[eE][+-]?\d+)?$")

# Patterns to parse static references
_EXT_REF_RE = re.compile(
    r"'?(?P<file_sheet>[^']*\[[^\]]+\][^']*)'?\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7})",
    re.IGNORECASE,
)
_LOCAL_Q_RE = re.compile(
    r"'(?P<sheet>[^']+)'\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7})",
    re.IGNORECASE,
)
_LOCAL_U_RE = re.compile(
    r"(?P<sheet>[A-Za-z0-9_\u4e00-\u9fa5][A-Za-z0-9_\s\.\u4e00-\u9fa5]{0,30})\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7})",
    re.IGNORECASE,
)


def _is_number_literal(expr: str) -> bool:
    if expr is None:
        return False
    s = str(expr).strip()
    return bool(_NUM_RE.match(s))


def _strip_dollars(cell: str) -> str:
    return cell.replace("$", "")


def _quote_sheet_if_needed(sheet_name: str) -> str:
    s = str(sheet_name)
    if re.search(r"\s|[^A-Za-z0-9_]", s):
        if not (s.startswith("'") and s.endswith("'")):
            return f"'{s}'"
    return s


def _parse_static_reference(ref: str, current_wb: str, current_sheet: str) -> Tuple[str, str, str]:
    """Parse a static reference string into (workbook_path, sheet_name, cell_address).
    Handles:
      - external: 'C:\\p\\[F.xlsx]Sh'!A1
      - local quoted: 'Sheet 1'!A1
      - local unquoted: Sheet!A1
    Raises ValueError if cannot parse.
    """
    ref = (ref or "").strip()
    # external
    m = _EXT_REF_RE.match(ref)
    if m:
        file_sheet = m.group("file_sheet")
        cell = _strip_dollars(m.group("cell"))
        # Split file_sheet into path prefix + [file] + sheet
        if "]" in file_sheet:
            path_part, after = file_sheet.split("[", 1)
            file_name, sheet_part = after.split("]", 1)
            # Normalize path
            path_norm = os.path.normpath(path_part)
            path_norm = path_norm.replace("/", "\\").replace("\\\\", "\\")
            if path_norm and not path_norm.endswith("\\"):
                full_path = os.path.join(path_norm, file_name)
            else:
                full_path = path_norm + file_name
        else:
            # Fallback: same directory as current workbook
            file_name = file_sheet
            full_path = os.path.join(os.path.dirname(current_wb), file_name)
            sheet_part = current_sheet
        sheet = sheet_part.strip("'")
        return full_path, sheet, cell

    # local quoted
    m = _LOCAL_Q_RE.match(ref)
    if m:
        sheet = m.group("sheet")
        cell = _strip_dollars(m.group("cell"))
        return current_wb, sheet, cell

    # local unquoted
    m = _LOCAL_U_RE.match(ref)
    if m:
        sheet = m.group("sheet")
        cell = _strip_dollars(m.group("cell"))
        return current_wb, sheet, cell

    raise ValueError(f"Unrecognized static reference: {ref}")


def eval_to_number(expr: Any, workbook_path: str, sheet_name: str, cell_address: str, excel_manager) -> float:
    """Evaluate an Excel expression to a numeric value.
    Strategy: literal → Excel eval → if static ref → read target cell → cast to float.
    Raises ValueError on failure.
    """
    if expr is None or str(expr).strip() == "":
        return 0.0

    s = str(expr).strip()
    if _is_number_literal(s):
        return float(s)

    # Delegate to Excel
    calc = excel_manager.calculate_safely(s, workbook_path, sheet_name, cell_address)
    if not calc or not calc.get("success"):
        raise ValueError(f"Excel evaluation failed for: {s}")

    result_str = str(calc.get("static_reference", "")).strip()

    # Case 1: numeric string
    if _is_number_literal(result_str):
        return float(result_str)

    # Case 2: static reference → read target cell value
    try:
        target_wb, target_sh, target_cell = _parse_static_reference(result_str, workbook_path, sheet_name)
        # Normalize path backslashes to single
        target_wb = os.path.normpath(target_wb).replace("/", "\\").replace("\\\\", "\\")
        info = read_cell_with_resolved_references(target_wb, target_sh, target_cell)
        if 'error' in info:
            raise ValueError(info['error'])
        val = info.get('calculated_value')
        if val is None:
            val = info.get('display_value')
        # Try cast to float
        if isinstance(val, (int, float)):
            return float(val)
        if isinstance(val, str) and _is_number_literal(val):
            return float(val)
        # If still non-numeric, Excel likely returned a non-numeric; default 0.0 to be safe
        return 0.0
    except Exception as e:
        # As a conservative fallback, try parse any trailing numeric
        m = _NUM_RE.search(result_str)
        if m:
            try:
                return float(m.group(0))
            except Exception:
                pass
        raise ValueError(f"Could not resolve numeric from expression: {s} -> {result_str}; {e}")
