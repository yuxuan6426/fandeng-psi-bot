from __future__ import annotations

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

# Unified financial styling palette
FONT_FAMILY = "Microsoft YaHei"
FILL_TITLE = PatternFill("solid", fgColor="1F3A5F")
FILL_HEADER = PatternFill("solid", fgColor="2B4C7E")
FILL_SUBHEADER = PatternFill("solid", fgColor="D9E2F3")
FILL_TOTAL = PatternFill("solid", fgColor="EEF2F7")
FILL_MANUAL = PatternFill("solid", fgColor="FFF8DC")
FILL_WARN = PatternFill("solid", fgColor="FCE4D6")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")
FILL_ZEBRA = PatternFill("solid", fgColor="F9FBFD")
FILL_NONE = PatternFill(fill_type=None)

THIN_SIDE = Side(style="thin", color="CFD8E3")
MED_BOTTOM = Side(style="medium", color="1F3A5F")
BORDER_CELL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=THIN_SIDE)
BORDER_TOTAL = Border(left=THIN_SIDE, right=THIN_SIDE, top=THIN_SIDE, bottom=MED_BOTTOM)

# Minimalist black-and-white print styling for Stage 2 finance deliverables
BW_THIN = Side(style="thin", color="000000")
BW_MED = Side(style="medium", color="000000")
BORDER_BW = Border(left=BW_THIN, right=BW_THIN, top=BW_THIN, bottom=BW_THIN)
BORDER_BW_TOTAL = Border(left=BW_THIN, right=BW_THIN, top=BW_THIN, bottom=BW_MED)

FONT_BW_TITLE = Font(name=FONT_FAMILY, size=13, bold=True, color="000000")
FONT_BW_HEADER = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_BW_BODY = Font(name=FONT_FAMILY, size=10, color="000000")
FONT_BW_BOLD = Font(name=FONT_FAMILY, size=10, bold=True, color="000000")
FONT_BW_SUBTITLE = Font(name=FONT_FAMILY, size=10, color="000000")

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

VALID_PRIMARY = {"饮品", "日耗"}
VALID_DAILY_SUBCATS = {
    "拼豆与手作",
    "可售衍生/活动耗材",
    "书籍与绘本采购",
    "文创与陈列采购",
    "门店日常运营耗材",
}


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


def norm_barcode(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, int):
        return str(value)
    s = str(value).strip()
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".", 1)[0]
    return s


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
    if s.endswith("%"):
        try:
            d = Decimal(s[:-1].strip()) / Decimal("100")
            return d if d.is_finite() else default
        except InvalidOperation:
            return default
    try:
        d = Decimal(s)
        return d if d.is_finite() else default
    except InvalidOperation:
        return default


def parse_percent(value: Any) -> float | None:
    """Parse discount/percent values like '100%', '60.00%', 0.6 into ratio 0..1+."""
    if value is None or value == "":
        return None
    if isinstance(value, str):
        s = value.strip()
        if s.endswith("%"):
            d = parse_decimal(s[:-1])
            return float(d / Decimal("100")) if d is not None else None
        d = parse_decimal(s)
        return float(d) if d is not None else None
    d = parse_decimal(value)
    return float(d) if d is not None else None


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


def load_fandeng_rules() -> dict[str, Any]:
    path = Path(__file__).resolve().parent / "fandeng_rules.json"
    return json.loads(path.read_text(encoding="utf-8"))


def resolve_fandeng_policy(rules: dict[str, Any] | None = None) -> dict[str, Any]:
    """Validate and merge ASC rules.json active events for fandeng-bookstore-psi."""
    policy: dict[str, Any] = {
        "skuCostOverrides": {},
        "bookDiscountByPublisher": {},
        "bookDiscountBySource": {},
        "kingdeePrimaryOverrides": {},
        "dailySubcategoryOverrides": {},
        "preferExcelOverPdf": True,
        "kingdeeDateBasis": "all",
        "flagDiscountThresholdHigh": 0.99,
        "flagDiscountThresholdLow": 0.01,
    }
    allowed_keys = set(policy.keys())
    valid_date_basis = {"all", "business_date", "posting_date"}

    seen_date_basis: dict[str, str] = {}
    seen_sku_cost: dict[str, tuple[str, float]] = {}
    seen_pub_disc: dict[str, tuple[str, float]] = {}
    seen_src_disc: dict[str, tuple[str, float]] = {}
    seen_kd_pri: dict[str, tuple[str, str]] = {}
    seen_kd_sub: dict[str, tuple[str, str]] = {}

    for rule_id, rule in (rules or {}).items():
        if not isinstance(rule, dict) or not rule:
            raise ValueError(f"Rule '{rule_id}' must be a non-empty JSON object")
        for key in rule:
            if key not in allowed_keys:
                raise ValueError(f"Unsupported rule key '{key}' in rule '{rule_id}'")

        if "skuCostOverrides" in rule:
            ov = rule["skuCostOverrides"]
            if not isinstance(ov, dict) or not ov:
                raise ValueError(f"skuCostOverrides must be a non-empty object in '{rule_id}'")
            for sku, price in ov.items():
                if not isinstance(sku, str) or not sku.strip():
                    raise ValueError(f"Invalid SKU key in skuCostOverrides of '{rule_id}'")
                if isinstance(price, bool) or not isinstance(price, (int, float)) or price <= 0:
                    raise ValueError(f"Invalid positive price for '{sku}' in '{rule_id}'")
                k = sku.strip()
                p_val = round(float(price), 4)
                if k in seen_sku_cost and abs(seen_sku_cost[k][1] - p_val) > 1e-4:
                    prev_id, prev_p = seen_sku_cost[k]
                    raise ValueError(f"Conflicting skuCostOverrides for '{k}': '{prev_id}'={prev_p} vs '{rule_id}'={p_val}")
                seen_sku_cost[k] = (rule_id, p_val)
                policy["skuCostOverrides"][k] = p_val

        for disc_key, seen_map in (
            ("bookDiscountByPublisher", seen_pub_disc),
            ("bookDiscountBySource", seen_src_disc),
        ):
            if disc_key in rule:
                ov = rule[disc_key]
                if not isinstance(ov, dict) or not ov:
                    raise ValueError(f"{disc_key} must be a non-empty object in '{rule_id}'")
                for name, disc in ov.items():
                    if not isinstance(name, str) or not name.strip():
                        raise ValueError(f"Invalid key in {disc_key} of '{rule_id}'")
                    if isinstance(disc, bool) or not isinstance(disc, (int, float)) or not (0.0 < float(disc) <= 1.0):
                        raise ValueError(f"Invalid discount {disc!r} for '{name}' in '{rule_id}'")
                    k = name.strip()
                    d_val = round(float(disc), 4)
                    if k in seen_map and abs(seen_map[k][1] - d_val) > 1e-4:
                        prev_id, prev_d = seen_map[k]
                        raise ValueError(f"Conflicting {disc_key} for '{k}': '{prev_id}'={prev_d} vs '{rule_id}'={d_val}")
                    seen_map[k] = (rule_id, d_val)
                    policy[disc_key][k] = d_val

        if "kingdeePrimaryOverrides" in rule:
            ov = rule["kingdeePrimaryOverrides"]
            if not isinstance(ov, dict) or not ov:
                raise ValueError(f"kingdeePrimaryOverrides must be a non-empty object in '{rule_id}'")
            for code, cat in ov.items():
                if not isinstance(code, str) or not code.strip():
                    raise ValueError(f"Invalid Kingdee code in '{rule_id}'")
                if cat not in VALID_PRIMARY:
                    raise ValueError(f"Invalid primary category '{cat}' for '{code}' in '{rule_id}'")
                k = code.strip().upper()
                if k in seen_kd_pri and seen_kd_pri[k][1] != cat:
                    prev_id, prev_cat = seen_kd_pri[k]
                    raise ValueError(f"Conflicting kingdeePrimaryOverrides for '{k}': '{prev_id}'={prev_cat} vs '{rule_id}'={cat}")
                seen_kd_pri[k] = (rule_id, cat)
                policy["kingdeePrimaryOverrides"][k] = cat

        if "dailySubcategoryOverrides" in rule:
            ov = rule["dailySubcategoryOverrides"]
            if not isinstance(ov, dict) or not ov:
                raise ValueError(f"dailySubcategoryOverrides must be a non-empty object in '{rule_id}'")
            for code, sub in ov.items():
                if not isinstance(code, str) or not code.strip():
                    raise ValueError(f"Invalid Kingdee code in '{rule_id}'")
                if sub not in VALID_DAILY_SUBCATS:
                    raise ValueError(f"Invalid daily subcategory '{sub}' for '{code}' in '{rule_id}'")
                k = code.strip().upper()
                if k in seen_kd_sub and seen_kd_sub[k][1] != sub:
                    prev_id, prev_sub = seen_kd_sub[k]
                    raise ValueError(f"Conflicting dailySubcategoryOverrides for '{k}': '{prev_id}'={prev_sub} vs '{rule_id}'={sub}")
                seen_kd_sub[k] = (rule_id, sub)
                policy["dailySubcategoryOverrides"][k] = sub

        if "kingdeeDateBasis" in rule:
            val = rule["kingdeeDateBasis"]
            if val not in valid_date_basis:
                raise ValueError(f"Invalid kingdeeDateBasis '{val}' in '{rule_id}'")
            if seen_date_basis and val not in set(seen_date_basis.values()):
                raise ValueError(f"Conflicting kingdeeDateBasis in '{rule_id}': {val} vs {seen_date_basis}")
            seen_date_basis[rule_id] = val
            policy["kingdeeDateBasis"] = val

        if "preferExcelOverPdf" in rule:
            if not isinstance(rule["preferExcelOverPdf"], bool):
                raise ValueError(f"preferExcelOverPdf must be boolean in '{rule_id}'")
            policy["preferExcelOverPdf"] = rule["preferExcelOverPdf"]

        for thr_key in ("flagDiscountThresholdHigh", "flagDiscountThresholdLow"):
            if thr_key in rule:
                val = rule[thr_key]
                if isinstance(val, bool) or not isinstance(val, (int, float)) or not (0.0 <= float(val) <= 1.5):
                    raise ValueError(f"{thr_key} must be numeric in [0, 1.5] in '{rule_id}'")
                policy[thr_key] = float(val)

    if policy["flagDiscountThresholdLow"] >= policy["flagDiscountThresholdHigh"]:
        raise ValueError("flagDiscountThresholdLow must be smaller than flagDiscountThresholdHigh")
    return policy


def deduplicate_excel_over_pdf(paths: list[Path], prefer_excel: bool = True) -> tuple[list[Path], list[dict[str, str]]]:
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


def style_bw_header_row(ws, row_idx: int, max_col: int, height: float = 24) -> None:
    ws.row_dimensions[row_idx].height = height
    for c in range(1, max_col + 1):
        cell = ws.cell(row_idx, c)
        cell.fill = FILL_NONE
        cell.font = FONT_BW_HEADER
        cell.alignment = ALIGN_CENTER
        cell.border = BORDER_BW


def configure_bw_print(ws, landscape: bool = True) -> None:
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0


def apply_auto_column_widths(ws, min_width: int = 8, max_width: int = 38, extra_pad: int = 3) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        best = min_width
        for r in range(2, min(ws.max_row + 1, 200)):
            val = ws.cell(r, col_idx).value
            if val is None:
                continue
            s = str(val)
            if s.startswith("="):
                continue
            width = sum(2 if ord(ch) > 127 else 1 for ch in s) + extra_pad
            if width > best:
                best = width
        ws.column_dimensions[letter].width = min(best, max_width)


def audit_workbook(path: Path) -> dict[str, Any]:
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
