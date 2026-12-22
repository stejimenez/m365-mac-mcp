"""Declarative tie-out assertion parser and evaluator for live Excel recalculation & scenario stress tests."""

from __future__ import annotations

import math
import re
from typing import Any, Dict, List, Optional, Tuple

from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

from utils.validators import validate_range_ref

_ERROR_TOKENS = frozenset({
    "#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!",
})

# Matches: quoted sheet ref ('Sheet Name'!A1), unquoted sheet ref (Capital Structure!B8 or 2026_Plan!B5;
# excludes arithmetic operators/parens so 'A1 - Sheet2!B2' and '(A1) - Summary!C1' tokenize cleanly),
# standalone cell ref ($A$1), number literal (123.45), or operator/paren (+ - * / ( ))
_EXPR_TOKEN_RE = re.compile(
    r"""
    (?P<ws>\s+)
    |(?P<qref>'(?:''|[^'])+'!\$?[A-Za-z]{1,3}\$?\d+)
    |(?P<uref>[A-Za-z0-9_][A-Za-z0-9_ .&]*!\$?[A-Za-z]{1,3}\$?\d+)
    |(?P<cell>\$?[A-Za-z]{1,3}\$?\d+)
    |(?P<num>(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?)
    |(?P<op>[+\-*/()])
    """,
    re.VERBOSE,
)


def parse_sheet_and_ref(spec: str, default_sheet: str = "") -> Tuple[str, str]:
    """Split 'Sheet Name!A1:B5' or ''Sheet Name'!A1' into (sheet_name, clean_range_ref)."""
    raw = str(spec or "").strip()
    if not raw:
        raise ValueError("Empty cell or range reference in assert_checks/watch_ranges")
    if "!" in raw:
        sh_raw, ref_raw = raw.rsplit("!", 1)
        sh = sh_raw.strip()
        if sh.startswith("'") and sh.endswith("'") and len(sh) >= 2:
            sh = sh[1:-1].replace("''", "'")
        return sh, validate_range_ref(ref_raw.strip())
    return default_sheet, validate_range_ref(raw)


def _tokenize_expr(expr: str, default_sheet: str = "") -> Tuple[List[Tuple[str, Any]], str]:
    """Tokenize a safe arithmetic/cell-reference expression without eval().

    Returns (tokens, last_sheet_seen) so bare refs in the same expression or sibling `rhs`
    inherit the preceding sheet name (e.g. 'Capital Structure!B8+B9' -> B9 inherits 'Capital Structure').
    """
    tokens: List[Tuple[str, Any]] = []
    pos = 0
    n = len(expr)
    cur_sheet = default_sheet
    while pos < n:
        m = _EXPR_TOKEN_RE.match(expr, pos)
        if not m:
            raise ValueError(f"Unsupported syntax in assertion expression '{expr}' near '{expr[pos:pos+20]}'")
        pos = m.end()
        kind = m.lastgroup
        val = m.group()
        if kind == "ws":
            continue
        if kind in ("qref", "uref"):
            sh, ref = parse_sheet_and_ref(val, cur_sheet)
            cur_sheet = sh
            tokens.append(("REF", (sh, ref)))
        elif kind == "cell":
            ref = validate_range_ref(val)
            tokens.append(("REF", (cur_sheet, ref)))
        elif kind == "num":
            tokens.append(("NUM", float(val)))
        elif kind == "op":
            tokens.append(("OP", val))
    if not tokens:
        raise ValueError(f"Empty assertion expression: '{expr}'")
    return tokens, cur_sheet


def _to_float_or_error(val: Any) -> Tuple[Optional[float], Optional[str]]:
    """Convert a live Excel cell value to float; return (None, error_token) if Excel error, (None, None) if blank."""
    if val is None:
        return None, None
    if isinstance(val, bool):
        return (1.0 if val else 0.0), None
    if isinstance(val, (int, float)):
        if math.isnan(val) or math.isinf(val):
            return None, "#NUM!"
        return float(val), None
    s = str(val).strip()
    if not s:
        return None, None
    su = s.upper()
    if su in _ERROR_TOKENS:
        return None, su
    cleaned = s.replace(",", "").replace("$", "").strip()
    if cleaned.startswith("(") and cleaned.endswith(")") and len(cleaned) >= 3:
        cleaned = "-" + cleaned[1:-1].strip()
    if cleaned.endswith("%"):
        try:
            return float(cleaned[:-1]) / 100.0, None
        except ValueError:
            return None, f"non-numeric({s!r})"
    try:
        return float(cleaned), None
    except ValueError:
        return None, f"non-numeric({s!r})"


def _eval_tokens(tokens: List[Tuple[str, Any]], resolver) -> Tuple[Optional[float], Optional[str]]:
    """Pure recursive-descent evaluator for + - * / unary +/- parentheses over cell refs & numbers."""
    idx = 0
    n = len(tokens)

    def _parse_expr() -> Tuple[Optional[float], Optional[str]]:
        nonlocal idx
        lhs, err = _parse_term()
        if err is not None:
            return None, err
        while idx < n and tokens[idx] == ("OP", "+") or (idx < n and tokens[idx] == ("OP", "-")):
            op = tokens[idx][1]
            idx += 1
            rhs, rerr = _parse_term()
            if rerr is not None:
                return None, rerr
            lhs = (lhs + rhs) if op == "+" else (lhs - rhs)
        return lhs, None

    def _parse_term() -> Tuple[Optional[float], Optional[str]]:
        nonlocal idx
        lhs, err = _parse_unary()
        if err is not None:
            return None, err
        while idx < n and tokens[idx][0] == "OP" and tokens[idx][1] in ("*", "/"):
            op = tokens[idx][1]
            idx += 1
            rhs, rerr = _parse_unary()
            if rerr is not None:
                return None, rerr
            if op == "*":
                lhs = lhs * rhs
            else:
                if rhs == 0.0:
                    return None, "#DIV/0!"
                lhs = lhs / rhs
        return lhs, None

    def _parse_unary() -> Tuple[Optional[float], Optional[str]]:
        nonlocal idx
        if idx < n and tokens[idx] == ("OP", "+"):
            idx += 1
            return _parse_unary()
        if idx < n and tokens[idx] == ("OP", "-"):
            idx += 1
            v, err = _parse_unary()
            return (None if err is not None else -v), err
        return _parse_primary()

    def _parse_primary() -> Tuple[Optional[float], Optional[str]]:
        nonlocal idx
        if idx >= n:
            return None, "unexpected end of expression"
        kind, val = tokens[idx]
        if kind == "NUM":
            idx += 1
            return val, None
        if kind == "REF":
            idx += 1
            return resolver(val[0], val[1])
        if kind == "OP" and val == "(":
            idx += 1
            inner, err = _parse_expr()
            if err is not None:
                return None, err
            if idx >= n or tokens[idx] != ("OP", ")"):
                return None, "missing closing ')'"
            idx += 1
            return inner, None
        return None, f"unexpected token {val!r}"

    val, err = _parse_expr()
    if err is None and idx < n:
        return None, f"trailing token {tokens[idx][1]!r}"
    return val, err


def collect_assert_ranges(assert_checks: List[Dict[str, Any]]) -> List[Dict[str, str]]:
    """Collect deduplicated {'sheet_name', 'range_ref'} specs needed to evaluate `assert_checks`."""
    seen = set()
    out: List[Dict[str, str]] = []

    def _add(sh: str, ref: str) -> None:
        key = (sh.strip().lower(), ref.strip().upper())
        if key not in seen:
            seen.add(key)
            out.append({"sheet_name": sh, "range_ref": ref})

    for idx, chk in enumerate(assert_checks):
        if not isinstance(chk, dict):
            raise ValueError(f"assert_checks[{idx}] must be a dict")
        def_sheet = str(chk.get("sheet_name") or chk.get("sheet") or "").strip()
        if "lhs" in chk or "rhs" in chk:
            if "lhs" not in chk or "rhs" not in chk:
                raise ValueError(f"assert_checks[{idx}] expression check requires both 'lhs' and 'rhs'")
            lhs_raw = chk["lhs"]
            rhs_raw = chk["rhs"]
            lhs_sheet = def_sheet
            if isinstance(lhs_raw, str):
                lhs_toks, lhs_sheet = _tokenize_expr(lhs_raw, def_sheet)
                for kind, val in lhs_toks:
                    if kind == "REF":
                        _add(val[0], val[1])
            if isinstance(rhs_raw, str):
                rhs_toks, _ = _tokenize_expr(rhs_raw, lhs_sheet or def_sheet)
                for kind, val in rhs_toks:
                    if kind == "REF":
                        _add(val[0], val[1])
        else:
            raw_rng = chk.get("range") or chk.get("range_ref") or chk.get("cell_range") or chk.get("cell")
            if not raw_rng:
                raise ValueError(
                    f"assert_checks[{idx}] requires 'range' (with 'equals'/'gt'/'gte'/'lt'/'lte') or 'lhs' + 'rhs'"
                )
            has_comp = any(
                chk.get(k) is not None
                for k in ("equals", "expected", "eq", "not_equals", "gt", "gte", "min", "lt", "lte", "max")
            )
            if not has_comp:
                raise ValueError(
                    f"assert_checks[{idx}] requires a non-null comparator such as 'equals', 'gt', 'gte', 'lt', 'lte', or 'not_equals'"
                )
            sh, ref = parse_sheet_and_ref(str(raw_rng), def_sheet)
            _add(sh, ref)
    return out


def _build_lookup(fetched_results: List[Dict[str, Any]]) -> Tuple[Dict[Tuple[str, str], List[List[Any]]], Dict[Tuple[str, str], Any]]:
    """Build (sheet_low, range_up) -> 2D matrix AND (sheet_low, cell_up) -> scalar value lookups."""
    range_map: Dict[Tuple[str, str], List[List[Any]]] = {}
    cell_map: Dict[Tuple[str, str], Any] = {}
    for item in fetched_results or []:
        sh = str(item.get("sheet_name") or "").strip()
        sh_low = sh.lower()
        rng = str(item.get("range") or "").strip().upper()
        vals = item.get("values") or []
        if rng:
            range_map[(sh_low, rng)] = vals
            # Also register "" sheet key fallback if caller omitted sheet_name
            range_map.setdefault(("", rng), vals)
            try:
                c1, r1, c2, r2 = range_boundaries(rng)
                if c1 and r1:
                    if not vals and c1 == c2 and r1 == r2:
                        # Blank single cell trimmed to [] by live reader still exists (value None -> 0.0)
                        coord = f"{get_column_letter(c1)}{r1}"
                        cell_map[(sh_low, coord)] = None
                        cell_map.setdefault(("", coord), None)
                    for dr, row in enumerate(vals):
                        if not isinstance(row, list):
                            continue
                        for dc, cell_val in enumerate(row):
                            coord = f"{get_column_letter(c1 + dc)}{r1 + dr}"
                            cell_map[(sh_low, coord)] = cell_val
                            cell_map.setdefault(("", coord), cell_val)
            except (ValueError, TypeError):
                pass
    return range_map, cell_map


def evaluate_assert_checks(
    assert_checks: List[Dict[str, Any]],
    fetched_results: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Evaluate declarative tie-out assertions against live fetched ranges and return a compact PASS/FAIL ledger."""
    range_map, cell_map = _build_lookup(fetched_results)
    ledger: List[Dict[str, Any]] = []
    passed = 0
    failed = 0

    def _resolve_cell_num(sh: str, ref: str) -> Tuple[Optional[float], Optional[str]]:
        key = (sh.strip().lower(), ref.strip().upper())
        if key not in cell_map:
            key = ("", ref.strip().upper())
        if key not in cell_map:
            return None, f"missing cell {sh}!{ref}"
        num, err = _to_float_or_error(cell_map[key])
        if err is not None:
            return None, err
        if num is None:
            return 0.0, None
        return num, None

    for idx, chk in enumerate(assert_checks):
        def_sheet = str(chk.get("sheet_name") or chk.get("sheet") or "").strip()
        tol = float(chk.get("tolerance", chk.get("tol", 1e-6)))
        if tol < 0:
            raise ValueError(f"assert_checks[{idx}] tolerance must be >= 0")

        if "lhs" in chk or "rhs" in chk:
            lhs_raw = chk["lhs"]
            rhs_raw = chk["rhs"]
            op = str(chk.get("operator") or "==").strip()
            name = str(chk.get("name") or f"{lhs_raw} {op} {rhs_raw}")
            lhs_sheet = def_sheet
            if isinstance(lhs_raw, (int, float)) and not isinstance(lhs_raw, bool):
                lhs_val, lhs_err = float(lhs_raw), None
            else:
                lhs_toks, lhs_sheet = _tokenize_expr(str(lhs_raw), def_sheet)
                lhs_val, lhs_err = _eval_tokens(lhs_toks, _resolve_cell_num)

            if isinstance(rhs_raw, (int, float)) and not isinstance(rhs_raw, bool):
                rhs_val, rhs_err = float(rhs_raw), None
            else:
                rhs_toks, _ = _tokenize_expr(str(rhs_raw), lhs_sheet or def_sheet)
                rhs_val, rhs_err = _eval_tokens(rhs_toks, _resolve_cell_num)

            if lhs_err is not None or rhs_err is not None:
                failed += 1
                ledger.append({
                    "name": name,
                    "status": "FAIL",
                    "error": lhs_err or rhs_err,
                })
                continue

            dev = abs(lhs_val - rhs_val)
            if op in ("==", "=", "eq", "equal", "equals"):
                ok = dev <= tol
            elif op in ("!=", "<>", "ne", "not_equals"):
                ok = dev > tol
            elif op in (">", "gt"):
                ok = lhs_val > rhs_val
            elif op in (">=", "gte", "min"):
                ok = lhs_val >= rhs_val - tol
            elif op in ("<", "lt"):
                ok = lhs_val < rhs_val
            elif op in ("<=", "lte", "max"):
                ok = lhs_val <= rhs_val + tol
            else:
                raise ValueError(f"Unsupported assertion operator '{op}'")

            if ok:
                passed += 1
            else:
                failed += 1
            ledger.append({
                "name": name,
                "status": "PASS" if ok else "FAIL",
                "lhs": round(lhs_val, 8),
                "rhs": round(rhs_val, 8),
                "deviation": round(dev, 8),
            })
            continue

        # Range / single-cell check
        raw_rng = chk.get("range") or chk.get("range_ref") or chk.get("cell_range") or chk.get("cell")
        sh, ref = parse_sheet_and_ref(str(raw_rng), def_sheet)
        label_ref = f"{sh}!{ref}" if sh else ref
        name = str(chk.get("name") or label_ref)
        vals = range_map.get((sh.lower(), ref.upper()))
        if vals is None:
            vals = range_map.get(("", ref.upper()))
        if vals is None:
            failed += 1
            ledger.append({"name": name, "status": "FAIL", "error": f"range '{label_ref}' not returned"})
            continue

        is_multi_cell = ":" in ref
        ignore_blank = bool(chk.get("ignore_blank", is_multi_cell))

        def _opt_float(*keys: str) -> Optional[float]:
            for k in keys:
                if chk.get(k) is not None:
                    return float(chk[k])
            return None

        eq_target = _opt_float("equals", "expected", "eq")
        ne_target = _opt_float("not_equals")
        gt_target = _opt_float("gt")
        gte_target = _opt_float("gte", "min")
        lt_target = _opt_float("lt")
        lte_target = _opt_float("lte", "max")

        if all(x is None for x in (eq_target, ne_target, gt_target, gte_target, lt_target, lte_target)):
            raise ValueError(
                f"assert_checks[{idx}] ('{name}') requires a non-null comparator such as 'equals', 'gt', 'gte', 'lt', 'lte', or 'not_equals'"
            )

        c1, r1, _, _ = range_boundaries(ref)
        # Blank single cells trimmed to [] by live reader must still be evaluated as a single blank cell
        effective_vals = vals if vals else ([[""]] if not is_multi_cell else [])
        cells_checked = 0
        max_dev = 0.0
        first_failure: Optional[Dict[str, Any]] = None

        for dr, row in enumerate(effective_vals):
            if not isinstance(row, list):
                continue
            for dc, cell_val in enumerate(row):
                coord = f"{get_column_letter(c1 + dc)}{r1 + dr}"
                num, err = _to_float_or_error(cell_val)
                if err is not None:
                    cells_checked += 1
                    if first_failure is None:
                        first_failure = {"cell": coord, "actual": cell_val, "error": err}
                    continue
                if num is None:
                    if ignore_blank:
                        continue
                    num = 0.0
                cells_checked += 1
                cell_ok = True
                if eq_target is not None:
                    dev = abs(num - eq_target)
                    if dev > max_dev:
                        max_dev = dev
                    if dev > tol:
                        cell_ok = False
                if ne_target is not None and abs(num - ne_target) <= tol:
                    cell_ok = False
                if gt_target is not None and not (num > gt_target):
                    cell_ok = False
                if gte_target is not None and not (num >= gte_target - tol):
                    cell_ok = False
                if lt_target is not None and not (num < lt_target):
                    cell_ok = False
                if lte_target is not None and not (num <= lte_target + tol):
                    cell_ok = False
                if not cell_ok and first_failure is None:
                    first_failure = {"cell": coord, "actual": num}
                    if eq_target is not None:
                        first_failure["expected"] = eq_target

        if cells_checked == 0:
            failed += 1
            ledger.append({
                "name": name,
                "status": "FAIL",
                "cells_checked": 0,
                "error": f"range '{label_ref}' contains no non-blank cells",
            })
            continue

        entry_res: Dict[str, Any] = {
            "name": name,
            "status": "PASS" if first_failure is None else "FAIL",
            "cells_checked": cells_checked,
        }
        if eq_target is not None:
            entry_res["max_deviation"] = round(max_dev, 8)
        if first_failure is not None:
            entry_res["first_failure"] = first_failure
            failed += 1
        else:
            passed += 1
        ledger.append(entry_res)

    return {
        "all_passed": failed == 0,
        "passed": passed,
        "failed": failed,
        "results": ledger,
    }
