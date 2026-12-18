from __future__ import annotations

import calendar
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import hashlib
import json
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import column_index_from_string, get_column_letter

EXCEL_ERROR_TOKENS = {"#REF!", "#N/A", "#DIV/0!", "#VALUE!", "#NAME?", "#NUM!", "#NULL!"}
VLOOKUP_RE = re.compile(
    r"VLOOKUP\s*\([^,]+,\s*(?:'[^']+'!|[A-Za-z0-9_\u4e00-\u9fff-]+!)?\$?([A-Za-z]+)(?:\$?\d+)?:\$?([A-Za-z]+)(?:\$?\d+)?\s*,\s*(\d+)\s*,",
    re.IGNORECASE,
)

# Unified corporate financial styling palette
FONT_FAMILY = "Microsoft YaHei"
FILL_TITLE = PatternFill("solid", fgColor="1F3A5F")
FILL_HEADER = PatternFill("solid", fgColor="2B4C7E")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E2F3")
FILL_TOTAL = PatternFill("solid", fgColor="EEF2F7")
FILL_MANUAL = PatternFill("solid", fgColor="FFF8DC")
FILL_WARN = PatternFill("solid", fgColor="FCE4D6")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")
FILL_ZEBRA = PatternFill("solid", fgColor="F9FBFD")

THIN_SIDE = Side(style="thin", color="CFD8E3")
MED_BOTTOM = Side(style="medium", color="1F3A5F")
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=MED_BOTTOM)

FONT_TITLE = Font(name=FONT_FAMILY, size=14, bold=True, color="FFFFFF")
FONT_SUBTITLE = Font(name=FONT_FAMILY, size=10, color="334155")
FONT_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="FFFFFF")
FONT_SUBHEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="1F3A5F")
FONT_BODY = Font(name=FONT_FAMILY, size=10, color="1E293B")
FONT_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="1E293B")
FONT_WARN = Font(name=FONT_FAMILY, size=10, bold=True, color="9C0006")
FONT_MANUAL = Font(name=FONT_FAMILY, size=10, italic=True, color="7F6000")

ALIGN_LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
ALIGN_CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
ALIGN_RIGHT = Alignment(horizontal="right", vertical="center")

FMT_MONEY = "#,##0.00;[Red]-#,##0.00;0.00"
FMT_PRICE = "#,##0.0000;[Red]-#,##0.0000;0.0000"
FMT_QTY = "#,##0.##;[Red]-#,##0.##;0"
FMT_PCT = "0.00%"
FMT_TEXT = "@"


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: Path) -> str:
    return sha256_bytes(path.read_bytes())


def norm_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def parse_decimal(value: Any, default: Decimal | None = None) -> Decimal | None:
    if value is None or value == "":
        return default
    if isinstance(value, Decimal):
        return value if value.is_finite() else default
    if isinstance(value, bool):
        return default
    if isinstance(value, int):
        return Decimal(value)
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return default
        return Decimal(str(value))
    s = str(value).strip().replace(",", "").replace("，", "")
    if not s or s in {"-", "—", "–"}:
        return default
    try:
        d = Decimal(s)
        return d if d.is_finite() else default
    except InvalidOperation:
        return default


def q2(value: Decimal | float | int) -> Decimal:
    d = value if isinstance(value, Decimal) else Decimal(str(value))
    return d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def to_float(value: Decimal | float | int | None, digits: int = 2) -> float:
    if value is None:
        return 0.0
    d = value if isinstance(value, Decimal) else Decimal(str(value))
    if digits == 2:
        return float(d.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    fmt = "0." + "0" * digits
    return float(d.quantize(Decimal(fmt), rounding=ROUND_HALF_UP))


def parse_date(value: Any) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    s = str(value).strip()
    m = re.search(r"(20\d{2})[-/年.](\d{1,2})[-/月.](\d{1,2})", s)
    if m:
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None
    return None


def default_period_bounds(year: int, month: int, period_mode: str) -> tuple[date, date]:
    if period_mode == "cutoff_26_25":
        prev_year = year - 1 if month == 1 else year
        prev_month = 12 if month == 1 else month - 1
        return date(prev_year, prev_month, 26), date(year, month, 25)
    last_day = calendar.monthrange(year, month)[1]
    return date(year, month, 1), date(year, month, last_day)


def canonical_code(value: Any, store: str = "molly") -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        raw = str(int(value))
    elif isinstance(value, int):
        raw = str(value)
    else:
        raw = str(value).strip()
        if re.fullmatch(r"\d+\.0+", raw):
            raw = raw.split(".", 1)[0]
    if not raw:
        return ""
    if store == "molly":
        # Molly ERP rule verified on live data:
        # - 9-digit regular SKUs often have a leading '0' stripped to 8 digits by Excel (01/02/03/04/05/06/07/08...)
        # - 8-digit combo SKUs always start with '61' (e.g. 61000050)
        # - 9-digit SKUs starting with '13' remain 9 digits
        if raw.isdigit() and len(raw) == 8 and not raw.startswith(("0", "61")):
            return "0" + raw
        return raw
    return raw


def code_match_key(value: Any, store: str = "molly") -> str:
    c = canonical_code(value, store)
    if store == "molly" and c.isdigit():
        return c.lstrip("0") or "0"
    return c.upper() if store == "fandeng" else c


def load_category_rules() -> dict[str, Any]:
    path = Path(__file__).resolve().parent / "category_rules.json"
    return json.loads(path.read_text(encoding="utf-8"))


def resolve_policy(rules: dict[str, Any] | None = None) -> dict[str, Any]:
    """Validate and merge ASC rules.json active events into a deterministic policy."""
    policy: dict[str, Any] = {
        "orderDateBasis": "order_date",
        "customCategoryOverrides": {},
        "includeWaterFeeInSubtotal": True,
        "autoFreightFromOrders": True,
        "preferExcelOverPdf": True,
        "strictUnknownCategory": True,
    }
    allowed_keys = set(policy.keys())
    valid_date_basis = {"order_date", "expected_ship_date", "all"}
    valid_cats = {"食品类", "物耗类"}

    seen_basis: dict[str, str] = {}
    seen_override_owner: dict[str, tuple[str, str]] = {}

    for rule_id, rule in (rules or {}).items():
        if not isinstance(rule, dict) or not rule:
            raise ValueError(f"Rule '{rule_id}' must be a non-empty JSON object")
        for key in rule:
            if key not in allowed_keys:
                raise ValueError(f"Unsupported rule key '{key}' in rule '{rule_id}'")

        if "orderDateBasis" in rule:
            val = rule["orderDateBasis"]
            if val not in valid_date_basis:
                raise ValueError(f"Invalid orderDateBasis '{val}' in rule '{rule_id}'")
            if seen_basis and val not in set(seen_basis.values()):
                raise ValueError(f"Conflicting orderDateBasis in rule '{rule_id}': {val} vs {seen_basis}")
            seen_basis[rule_id] = val
            policy["orderDateBasis"] = val

        if "customCategoryOverrides" in rule:
            ov = rule["customCategoryOverrides"]
            if not isinstance(ov, dict) or not ov:
                raise ValueError(f"customCategoryOverrides must be a non-empty object in rule '{rule_id}'")
            for raw_code, cat in ov.items():
                if not isinstance(raw_code, str) or not raw_code.strip():
                    raise ValueError(f"Invalid item code in customCategoryOverrides of '{rule_id}'")
                if cat not in valid_cats:
                    raise ValueError(f"Invalid category '{cat}' for code '{raw_code}' in '{rule_id}'")
                norm_c = canonical_code(raw_code, "molly")
                if norm_c in seen_override_owner and seen_override_owner[norm_c][1] != cat:
                    prev_id, prev_cat = seen_override_owner[norm_c]
                    raise ValueError(
                        f"Conflicting customCategoryOverrides for '{norm_c}': '{prev_id}'={prev_cat} vs '{rule_id}'={cat}"
                    )
                seen_override_owner[norm_c] = (rule_id, cat)
                policy["customCategoryOverrides"][norm_c] = cat

        for bool_key in (
            "includeWaterFeeInSubtotal",
            "autoFreightFromOrders",
            "preferExcelOverPdf",
            "strictUnknownCategory",
        ):
            if bool_key in rule:
                val = rule[bool_key]
                if not isinstance(val, bool):
                    raise ValueError(f"Rule key '{bool_key}' must be boolean in rule '{rule_id}'")
                policy[bool_key] = val

    return policy


def deduplicate_excel_over_pdf(paths: list[Path], prefer_excel: bool = True) -> tuple[list[Path], list[dict[str, str]]]:
    """Skip PDF files when a matching Excel workbook exists in the same input batch."""
    if not prefer_excel:
        return paths, []
    excel_stems = {p.stem.strip().lower(): p.name for p in paths if p.suffix.lower() in {".xlsx", ".xlsm"}}
    kept: list[Path] = []
    skipped: list[dict[str, str]] = []
    for p in paths:
        if p.suffix.lower() != ".pdf":
            kept.append(p)
            continue
        stem = p.stem.strip().lower()
        # Match exact stem OR numeric-prefix_stem (e.g. 1797041122128_11月书野收入明细报表5.pdf)
        matched_excel = excel_stems.get(stem)
        if not matched_excel:
            for ex_stem, ex_name in excel_stems.items():
                if stem.endswith("_" + ex_stem) or stem.endswith("-" + ex_stem) or ex_stem in stem:
                    matched_excel = ex_name
                    break
        if matched_excel:
            skipped.append({"pdf": p.name, "preferred_excel": matched_excel, "reason": "存在同名/对应 Excel，优先读 Excel 跳过冗余 PDF"})
        else:
            kept.append(p)
    return kept, skipped


def style_header_row(ws, row_idx: int, max_col: int, fill=FILL_HEADER, font=FONT_HEADER, height: float = 28) -> None:
    ws.row_dimensions[row_idx].height = height
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = fill
        cell.font = font
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_CELL


def apply_auto_column_widths(ws, min_width: int = 8, max_width: int = 38, extra_pad: int = 3) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = min_width
        for r in range(2, min(ws.max_row + 1, 250)):
            val = ws.cell(r, col_idx).value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                continue
            # Estimate CJK width roughly as 2x ASCII
            width = sum(2 if ord(ch) > 127 else 1 for ch in s) + extra_pad
            if width > best:
                best = width
        ws.column_dimensions[letter].width = min(best, max_width)


def audit_workbook(path: Path) -> dict[str, Any]:
    """Static and cached-value audit of an Excel workbook: formula count, error tokens, VLOOKUP range bounds."""
    wb_f = load_workbook(path, data_only=False)
    wb_v = load_workbook(path, data_only=True)
    sheet_stats: list[dict[str, Any]] = []
    errors: list[dict[str, Any]] = []
    total_formulas = 0

    for sn in wb_f.sheetnames:
        ws_f = wb_f[sn]
        ws_v = wb_v[sn]
        f_count = 0
        for r in range(1, ws_f.max_row + 1):
            for c in range(1, ws_f.max_column + 1):
                fv = ws_f.cell(r, c).value
                vv = ws_v.cell(r, c).value
                coord = f"{get_column_letter(c)}{r}"
                if isinstance(vv, str) and vv.strip().upper() in EXCEL_ERROR_TOKENS:
                    errors.append({"sheet": sn, "cell": coord, "type": "cached_error", "value": vv, "formula": fv})
                if isinstance(fv, str) and fv.startswith("="):
                    f_count += 1
                    for m in VLOOKUP_RE.finditer(fv):
                        c1 = column_index_from_string(m.group(1).upper())
                        c2 = column_index_from_string(m.group(2).upper())
                        col_idx = int(m.group(3))
                        span = abs(c2 - c1) + 1
                        if col_idx < 1 or col_idx > span:
                            errors.append({
                                "sheet": sn,
                                "cell": coord,
                                "type": "vlookup_col_out_of_bounds",
                                "formula": fv,
                                "detail": f"col_idx={col_idx} exceeds range span={span}",
                            })
        total_formulas += f_count
        sheet_stats.append({"sheet": sn, "rows": ws_f.max_row, "cols": ws_f.max_column, "formulas": f_count})

    wb_f.close()
    wb_v.close()
    return {
        "file": str(path),
        "sheet_count": len(sheet_stats),
        "total_formulas": total_formulas,
        "error_count": len(errors),
        "errors": errors,
        "sheets": sheet_stats,
    }
