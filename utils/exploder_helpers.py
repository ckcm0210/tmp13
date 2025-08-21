# -*- coding: utf-8 -*-
"""
Exploder helpers – unified shallow resolve and reference extraction.

Provides a single entry function `get_resolved_and_references` that reuses the
same engine as the Main tab (explode_cell_dependencies_with_progress with
max_depth=1) and returns:
- resolved_formula (best-effort chosen by preference order)
- references: list of dicts {kind, display, workbook_path, sheet_name, cell_address}

This helper does not require COM to be present to return the reference list;
it parses the resolved formula text and classifies external/local/relative.
The caller can decide how to fetch values (COM or read-only) and which buttons to render.
"""
from __future__ import annotations

import os
import re
from typing import Dict, Any, List, Optional, Tuple
from urllib.parse import unquote

# Engine entry
from utils.progress_enhanced_exploder import explode_cell_dependencies_with_progress, ProgressCallback

PREF_KEYS = (
    "full_resolved_formula",
    "resolved_formula",
    "short_resolved_formula",
    "full_formula",
    "short_formula",
)

class _DummyProgress(ProgressCallback):
    def __init__(self):
        super().__init__(None, None, None)
    def update_progress(self, *args, **kwargs):
        return None


def _pick_resolved_text(root: Dict[str, Any]) -> str:
    if not isinstance(root, dict):
        return ""
    for k in PREF_KEYS:
        v = root.get(k)
        if isinstance(v, str) and v:
            return v
    return ""


def _normalize_formula_text(s: str) -> str:
    if not isinstance(s, str):
        return s
    try:
        s = unquote(s)
    except Exception:
        pass
    # Normalize backslashes
    s = s.replace("\\\\", "\\")
    return s


_EXT_RE = re.compile(
    r"'?(?P<dir>(?:[A-Za-z]:\\)?[^']*)\[(?P<file>[^\]]+\.(?:xlsx|xls|xlsm|xlsb))\](?P<sheet>[^']*)'?\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)",
    re.IGNORECASE,
)
_LOC_Q_RE = re.compile(
    r"'(?P<sheet>[^']+)'\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)",
    re.IGNORECASE,
)
_LOC_U_RE = re.compile(
    r"(?P<sheet>[A-Za-z0-9_\u4e00-\u9fa5][A-Za-z0-9_\s\.\u4e00-\u9fa5]{0,30})\s*!\s*(?P<cell>\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?)",
    re.IGNORECASE,
)
_REL_RE = re.compile(r"(?<![A-Za-z0-9_!'])(?P<col>[A-Z]{1,3})(?P<row>\d{1,7})(?![A-Za-z0-9_])")


def _parse_references(resolved_formula: str, current_wb: str, current_sh: str) -> List[Dict[str, str]]:
    """Parse references from a resolved formula string.
    Returns list of {kind, display, workbook_path, sheet_name, cell_address}.
    """
    refs: List[Dict[str, str]] = []
    s = _normalize_formula_text(resolved_formula or "")
    if not (isinstance(s, str) and s.startswith("=")):
        return refs

    # 1) external
    for m in _EXT_RE.finditer(s):
        d, f, sh, cell = m.group("dir"), m.group("file"), m.group("sheet"), m.group("cell")
        wb_full = os.path.join(d, f) if d else f
        display = f"[{os.path.basename(wb_full)}]{sh}!{cell.replace('$','')}"
        refs.append({
            "kind": "external",
            "display": display,
            "workbook_path": os.path.normpath(wb_full),
            "sheet_name": sh.strip("'"),
            "cell_address": cell.replace("$", ""),
        })

    # 2) local (quoted/unquoted)
    for m in list(_LOC_Q_RE.finditer(s)) + list(_LOC_U_RE.finditer(s)):
        sh = m.group("sheet").strip("'")
        cell = m.group("cell")
        if sh.lower().endswith((".xlsx", ".xls", ".xlsm", ".xlsb")):
            continue
        display = f"{sh}!{cell.replace('$','')}"
        refs.append({
            "kind": "local",
            "display": display,
            "workbook_path": os.path.normpath(current_wb or ""),
            "sheet_name": sh,
            "cell_address": cell.replace("$", ""),
        })

    # 3) relative (e.g., C1) – scan the string without the leading '='
    noeq = s[1:]
    for m in _REL_RE.finditer(noeq):
        col = m.group("col"); row = m.group("row")
        cell = f"{col}{row}"
        display = f"{current_sh}!{cell}"
        refs.append({
            "kind": "relative",
            "display": display,
            "workbook_path": os.path.normpath(current_wb or ""),
            "sheet_name": current_sh,
            "cell_address": cell,
        })

    # Deduplicate by (sheet, cell, wb)
    seen = set()
    uniq: List[Dict[str, str]] = []
    for r in refs:
        k = (r["workbook_path"], r["sheet_name"], r["cell_address"])
        if k in seen:
            continue
        seen.add(k)
        uniq.append(r)
    return uniq


def get_resolved_and_references(
    workbook_path: str,
    sheet_name: str,
    cell_address: str,
    *,
    formula_override: Optional[str] = None,
    max_depth: int = 1,
    range_expand_threshold: int = 5,
) -> Dict[str, Any]:
    """Unified shallow resolve + reference extraction.

    If `formula_override` is provided and startswith('='), references will be
    parsed from that string (and resolved_formula is set to it). Otherwise the
    engine will resolve from the workbook/sheet/cell context.
    """
    try:
        if formula_override and isinstance(formula_override, str) and formula_override.startswith("="):
            # Use override text directly
            resolved_text = _normalize_formula_text(formula_override)
            refs = _parse_references(resolved_text, workbook_path, sheet_name)
            return {
                "success": True,
                "resolved_formula": resolved_text,
                "references": refs,
                "engine_used": False,
            }

        root, _summary = explode_cell_dependencies_with_progress(
            workbook_path or "", sheet_name or "", cell_address or "",
            max_depth=max_depth,
            range_expand_threshold=range_expand_threshold,
            progress_callback=_DummyProgress(),
        )
        resolved_text = _normalize_formula_text(_pick_resolved_text(root))
        refs = _parse_references(resolved_text, workbook_path, sheet_name)
        return {
            "success": True,
            "resolved_formula": resolved_text,
            "references": refs,
            "engine_used": True,
        }
    except Exception as e:
        return {
            "success": False,
            "error": str(e),
            "resolved_formula": "",
            "references": [],
        }
