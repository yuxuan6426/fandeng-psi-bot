from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from decimal import Decimal
from io import BytesIO
import json
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from psi_common import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    BORDER_BW,
    BORDER_BW_TOTAL,
    BORDER_CELL,
    BORDER_TOTAL,
    FILL_HEADER,
    FILL_MANUAL,
    FILL_NONE,
    FILL_OK,
    FILL_SUBHEADER,
    FILL_TITLE,
    FILL_TOTAL,
    FILL_WARN,
    FILL_ZEBRA,
    FMT_MONEY,
    FMT_PCT,
    FMT_PRICE,
    FMT_QTY,
    FMT_TEXT,
    FONT_BODY,
    FONT_BOLD,
    FONT_BW_BODY,
    FONT_BW_BOLD,
    FONT_BW_HEADER,
    FONT_BW_SUBTITLE,
    FONT_BW_TITLE,
    FONT_HEADER,
    FONT_MANUAL,
    FONT_SUBHEADER,
    FONT_SUBTITLE,
    FONT_TITLE,
    FONT_WARN,
    VALID_DAILY_SUBCATS,
    apply_auto_column_widths,
    audit_workbook,
    configure_bw_print,
    deduplicate_excel_over_pdf,
    load_fandeng_rules,
    norm_barcode,
    norm_str,
    parse_date,
    parse_decimal,
    parse_percent,
    q2,
    resolve_fandeng_policy,
    sha256_file,
    style_bw_header_row,
    style_header_row,
    to_float,
)


def emit(value: Any) -> None:
    print(json.dumps(value, ensure_ascii=False, allow_nan=False, sort_keys=True))


# ---------------------------------------------------------------------------
# Role detection & job preparation
# ---------------------------------------------------------------------------

def _detect_fandeng_role(path: Path) -> str:
    name = path.name
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return "other"
    if "采购入库单" in name:
        return "kingdee_procurement"
    if "销售统计" in name:
        return "pos_sales"
    if "收入明细报表" in name or "人工复核工作底稿" in name or "发财务" in name:
        return "human_edited_workbook"
    if "入库" in name or "库存" in name:
        return "pos_inventory"
    return "other"


def prepare_job(args: argparse.Namespace) -> dict[str, Any]:
    input_dir = Path(args.input_dir).resolve()
    output_dir = Path(args.output_dir).resolve()
    if not input_dir.is_dir():
        raise FileNotFoundError(f"Input directory not found: {input_dir}")

    raw_files = sorted(
        p.resolve()
        for p in input_dir.iterdir()
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in {".xlsx", ".xlsm", ".pdf"}
    )
    kept, skipped_pdfs = deduplicate_excel_over_pdf(raw_files, prefer_excel=True)

    hashes: dict[str, str] = {}
    inputs: dict[str, Any] = {
        "pos_sales": [],
        "pos_inventory": [],
        "kingdee_procurement": [],
        "human_edited_workbook": None,
        "prior_finance": None,
        "stage1_draft": None,
    }
    edited_candidates: list[Path] = []
    ignored: list[str] = []

    def reg(p: Path) -> str:
        rp = str(p.resolve())
        hashes[rp] = sha256_file(p)
        return rp

    for p in kept:
        role = _detect_fandeng_role(p)
        if role == "pos_sales":
            inputs["pos_sales"].append(reg(p))
        elif role == "pos_inventory":
            inputs["pos_inventory"].append(reg(p))
        elif role == "kingdee_procurement":
            inputs["kingdee_procurement"].append(reg(p))
        elif role == "human_edited_workbook":
            edited_candidates.append(p)
        else:
            ignored.append(p.name)

    if args.edited_workbook:
        inputs["human_edited_workbook"] = reg(Path(args.edited_workbook))
    elif edited_candidates:
        # Prefer workbook matching requested month, otherwise most recently modified
        m_tag = f"{args.month}月"
        picked = next((p for p in edited_candidates if m_tag in p.name), edited_candidates[0])
        inputs["human_edited_workbook"] = reg(picked)

    if args.prior_finance:
        inputs["prior_finance"] = reg(Path(args.prior_finance))
    if args.stage1_draft:
        inputs["stage1_draft"] = reg(Path(args.stage1_draft))

    stage = args.stage
    if not stage:
        stage = "stage2-finalize" if inputs["human_edited_workbook"] else "stage1-draft"

    job = {
        "version": 1,
        "store": "fandeng",
        "stage": stage,
        "year": args.year,
        "month": args.month,
        "preparer": args.preparer or "门店制表人",
        "leader": args.leader or "门店负责人",
        "output_dir": str(output_dir),
        "inputs": inputs,
        "input_hashes": hashes,
        "skipped_pdfs": skipped_pdfs,
        "ignored_files": ignored,
    }
    validate_job(job, {})
    job_path = Path(args.job).resolve()
    job_path.parent.mkdir(parents=True, exist_ok=True)
    job_path.write_text(json.dumps(job, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return job


def validate_job(job: dict[str, Any], rules: dict[str, Any] | None = None) -> dict[str, Any]:
    policy = resolve_fandeng_policy(rules)
    if not isinstance(job, dict) or job.get("version") != 1 or job.get("store") != "fandeng":
        raise ValueError("Invalid fandeng-bookstore-psi job payload")
    stage = job.get("stage")
    if stage not in {"stage1-draft", "stage2-finalize"}:
        raise ValueError(f"Unsupported Fan Deng stage: {stage!r} (expected stage1-draft or stage2-finalize)")
    year = job.get("year")
    month = job.get("month")
    if not isinstance(year, int) or not (2020 <= year <= 2100):
        raise ValueError(f"Invalid year: {year!r}")
    if not isinstance(month, int) or not (1 <= month <= 12):
        raise ValueError(f"Invalid month: {month!r}")
    inputs = job.get("inputs", {})
    if stage == "stage1-draft" and not (inputs.get("pos_sales") or inputs.get("pos_inventory") or inputs.get("kingdee_procurement")):
        raise ValueError("stage1-draft requires at least one of pos_sales, pos_inventory, or kingdee_procurement")
    if stage == "stage2-finalize" and not inputs.get("human_edited_workbook"):
        raise ValueError("stage2-finalize requires human_edited_workbook (e.g. 11月书野收入明细报表5.xlsx or edited Stage 1 draft)")
    for raw_p, expected_sha in job.get("input_hashes", {}).items():
        p = Path(raw_p)
        if not p.is_file():
            raise FileNotFoundError(f"Input file missing: {p}")
        if sha256_file(p) != expected_sha:
            raise ValueError(f"Input file SHA-256 mismatch (modified after prepare): {p.name}")
    return policy


# ---------------------------------------------------------------------------
# Classification helpers (POS routing & Kingdee two-layer)
# ---------------------------------------------------------------------------

def route_pos_category(barcode: str, name: str, domain_rules: dict[str, Any]) -> str:
    bc = norm_barcode(barcode)
    nm = norm_str(name)
    br = domain_rules["barcode_routing"]
    if any(bc.startswith(p) for p in br["book_prefixes"]):
        return "书籍"
    if bc in set(br["drink_exact"]):
        return "饮品"
    if bc in set(br["other_exact"]):
        return "其他"
    if any(k in nm for k in br["other_keywords"]):
        return "其他"
    if any(bc.startswith(p) for p in br["cultural_prefixes"]):
        return "文创产品"
    if any(k in nm for k in br["drink_keywords"]):
        return "饮品"
    return "文创产品"


def default_unit_for_category(cat: str, name: str) -> str:
    if cat == "书籍":
        return "本"
    if cat == "饮品":
        return "杯"
    if cat == "其他":
        if "拼豆" in name:
            return "位"
        if "活动" in name:
            return "场"
        if "本" in name:
            return "本"
        return "个"
    if "手账本" in name or "笔记本" in name:
        return "本"
    if "喷雾" in name or "瓶" in name:
        return "瓶"
    return "个"


def classify_kingdee_two_layer(
    code: str,
    name: str,
    spec: str,
    domain_rules: dict[str, Any],
    policy: dict[str, Any],
    pos_sold_names: set[str],
) -> tuple[str, str, str]:
    """Return (layer1_primary, layer2_subcategory, rule_reason)."""
    c = norm_str(code).upper()
    nm = norm_str(name)
    sp = norm_str(spec)
    text = f"{nm} {sp}"

    # Layer 1: 饮品 vs 日耗
    l1_rules = domain_rules["kingdee_layer1"]
    if c in policy["kingdeePrimaryOverrides"]:
        layer1 = policy["kingdeePrimaryOverrides"][c]
        l1_reason = "rules.json覆写"
    elif c in set(l1_rules["daily_force_codes"]):
        layer1 = "日耗"
        l1_reason = "财务口径强制日耗(清洗/搅拌/收纳)"
    elif c in set(l1_rules["drink_exact_codes"]):
        layer1 = "饮品"
        l1_reason = "饮品原料/杯具编码命中"
    elif any(c.startswith(p) for p in l1_rules["drink_prefixes"]):
        layer1 = "饮品"
        l1_reason = "饮品编码前缀命中"
    elif any(k in text for k in l1_rules["drink_keywords"]):
        layer1 = "饮品"
        l1_reason = "饮品关键词命中"
    else:
        layer1 = "日耗"
        l1_reason = "默认归入日耗"

    if layer1 == "饮品":
        # Sub-tag drinks into 原料 vs 杯具包材 for transparency
        if c.startswith("D01") or any(k in text for k in ("杯", "盖", "吸管", "杯套", "杯托")):
            return "饮品", "饮品杯具与包材", l1_reason
        return "饮品", "饮品原料与茶咖", l1_reason

    # Layer 2 for 日耗 (sales-driven split)
    l2_rules = domain_rules["kingdee_layer2_daily"]
    if c in policy["dailySubcategoryOverrides"]:
        return "日耗", policy["dailySubcategoryOverrides"][c], "rules.json二级覆写"
    if any(k in text for k in l2_rules["beads_keywords"]):
        return "日耗", "拼豆与手作", "关联拼豆活动售卖"
    if any(k in text for k in l2_rules["books_keywords"]):
        return "日耗", "书籍与绘本采购", "用于核对POS书籍采购成本"
    # Check direct sales correlation against POS sold items
    for sold_nm in pos_sold_names:
        if len(sold_nm) >= 2 and (sold_nm in nm or nm in sold_nm):
            if "拼豆" in sold_nm:
                return "日耗", "拼豆与手作", f"POS售卖命中({sold_nm})"
            return "日耗", "可售衍生/活动耗材", f"POS售卖命中({sold_nm})"
    if any(k in text for k in l2_rules["resale_activity_keywords"]):
        return "日耗", "可售衍生/活动耗材", "可售/活动/招待耗材关键词"
    if any(c.startswith(p) for p in l2_rules["cultural_prefixes"]) or any(k in text for k in l2_rules["cultural_keywords"]):
        return "日耗", "文创与陈列采购", "D06/文创陈列采购"
    return "日耗", "门店日常运营耗材", l1_reason


# ---------------------------------------------------------------------------
# Parsers: POS Sales, POS Inventory, Kingdee Procurement
# ---------------------------------------------------------------------------

def parse_pos_sales(paths: list[str], domain_rules: dict[str, Any]) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    """Parse & deduplicate POS retail export workbooks (handling headerless Sheet1/Sheet2 & markers)."""
    records_by_key: dict[tuple[Any, ...], dict[str, Any]] = {}
    ordered_keys: list[tuple[Any, ...]] = []
    raw_count = 0
    dedup_count = 0
    file_stats: list[dict[str, Any]] = []

    for raw_p in paths:
        p = Path(raw_p)
        wb = load_workbook(p, data_only=True)
        f_rows = 0
        for sn in wb.sheetnames:
            ws = wb[sn]
            sheet_tag = "开票" if "开票" in sn else ""
            marker = sheet_tag
            col_idx = {
                "sku_id": 1, "outbound": 2, "receipt": 3, "batch": 4, "name": 5,
                "barcode": 6, "list_price": 7, "retail_price": 11, "discount": 12,
                "qty": 13, "actual_amt": 14, "list_amt": 15, "cost_amt": 16,
                "cost_disc": 17, "gross_profit": 18,
            }
            # Detect explicit header row if present
            for r in range(1, min(6, ws.max_row + 1)):
                vals = [norm_str(ws.cell(r, c).value) for c in range(1, min(25, ws.max_column + 1))]
                if "零售单号" in vals and "商品名称" in vals:
                    cmap = {v: i + 1 for i, v in enumerate(vals) if v}
                    col_idx["sku_id"] = cmap.get("商品唯一码", 1)
                    col_idx["outbound"] = cmap.get("出库", 2)
                    col_idx["receipt"] = cmap.get("零售单号", 3)
                    col_idx["batch"] = cmap.get("零售批号", 4)
                    col_idx["name"] = cmap.get("商品名称", 5)
                    col_idx["barcode"] = cmap.get("条形码", 6)
                    col_idx["list_price"] = cmap.get("定价", 7)
                    col_idx["retail_price"] = cmap.get("零售定价", 11)
                    col_idx["discount"] = cmap.get("折扣", 12)
                    col_idx["qty"] = cmap.get("数量", 13)
                    col_idx["actual_amt"] = cmap.get("实洋", 14)
                    col_idx["list_amt"] = cmap.get("码洋", 15)
                    col_idx["cost_amt"] = cmap.get("成本", 16)
                    col_idx["cost_disc"] = cmap.get("成本折扣", 17)
                    break

            occ_counter: Counter[tuple[Any, ...]] = Counter()
            for r in range(1, ws.max_row + 1):
                c1 = ws.cell(r, col_idx["sku_id"]).value
                receipt = norm_str(ws.cell(r, col_idx["receipt"]).value)
                name = norm_str(ws.cell(r, col_idx["name"]).value)
                qty_d = parse_decimal(ws.cell(r, col_idx["qty"]).value)

                # Skip title/header rows
                if norm_str(c1) in {"商品唯一码", "零售统计-单据明细导出信息", "合计", "总计"}:
                    continue
                if not receipt and not name:
                    txt = norm_str(c1)
                    if txt and txt not in {"None", ""}:
                        if "开票" in txt:
                            marker = "开票"
                        elif "惠邻" in txt:
                            marker = "惠邻"
                        elif re.fullmatch(r"\d{1,2}\.\d{1,2}", txt):
                            marker = f"日期分段:{txt}"
                    continue
                if not name or qty_d is None or qty_d == 0:
                    continue

                raw_count += 1
                f_rows += 1
                sku_id = norm_str(c1)
                barcode = norm_barcode(ws.cell(r, col_idx["barcode"]).value)
                list_price = parse_decimal(ws.cell(r, col_idx["list_price"]).value, Decimal("0")) or Decimal("0")
                actual_amt = parse_decimal(ws.cell(r, col_idx["actual_amt"]).value, Decimal("0")) or Decimal("0")
                cost_amt = parse_decimal(ws.cell(r, col_idx["cost_amt"]).value, Decimal("0")) or Decimal("0")
                cost_disc = parse_percent(ws.cell(r, col_idx["cost_disc"]).value)
                unit_cost = (cost_amt / qty_d) if qty_d else Decimal("0")
                if cost_disc is None and list_price > 0:
                    cost_disc = float(unit_cost / list_price)

                base_key = (receipt, sku_id, name, to_float(qty_d, 4), to_float(actual_amt, 2))
                occ_counter[base_key] += 1
                full_key = base_key + (occ_counter[base_key],)

                if full_key in records_by_key:
                    dedup_count += 1
                    rec = records_by_key[full_key]
                    if marker:
                        rec["tags"].add(marker)
                    rec["sources"].add(f"{p.name}:{sn}")
                else:
                    cat = route_pos_category(barcode, name, domain_rules)
                    tags = {marker} if marker else set()
                    records_by_key[full_key] = {
                        "sku_id": sku_id,
                        "receipt": receipt,
                        "name": name,
                        "barcode": barcode,
                        "category": cat,
                        "unit": default_unit_for_category(cat, name),
                        "list_price": list_price,
                        "qty": qty_d,
                        "actual_amt": actual_amt,
                        "cost_amt": cost_amt,
                        "unit_cost": unit_cost,
                        "cost_disc": cost_disc,
                        "tags": tags,
                        "sources": {f"{p.name}:{sn}"},
                    }
                    ordered_keys.append(full_key)
        wb.close()
        file_stats.append({"file": p.name, "raw_rows": f_rows})

    records = [records_by_key[k] for k in ordered_keys]
    meta = {
        "raw_rows": raw_count,
        "dedup_skipped": dedup_count,
        "unique_rows": len(records),
        "files": file_stats,
    }
    return records, meta


def parse_pos_inventory(paths: list[str], domain_rules: dict[str, Any]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """Parse POS inventory exports into books (978/979*) and cultural items."""
    books: list[dict[str, Any]] = []
    cultural: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()

    for raw_p in paths:
        p = Path(raw_p)
        wb = load_workbook(p, data_only=True)
        for sn in wb.sheetnames:
            ws = wb[sn]
            hdr_r = None
            cmap: dict[str, int] = {}
            for r in range(1, min(6, ws.max_row + 1)):
                vals = [norm_str(ws.cell(r, c).value) for c in range(1, min(25, ws.max_column + 1))]
                if "商品名称" in vals and ("库存" in vals or "条形码" in vals):
                    hdr_r = r
                    cmap = {v: i + 1 for i, v in enumerate(vals) if v}
                    break
            if hdr_r is None:
                continue
            for r in range(hdr_r + 1, ws.max_row + 1):
                name = norm_str(ws.cell(r, cmap.get("商品名称", 4)).value)
                if not name or name in {"总计", "合计"}:
                    continue
                sku_id = norm_str(ws.cell(r, cmap.get("商品唯一码", 1)).value)
                barcode = norm_barcode(ws.cell(r, cmap.get("条形码", 5)).value)
                if (sku_id, barcode) in seen:
                    continue
                seen.add((sku_id, barcode))
                qty = parse_decimal(ws.cell(r, cmap.get("库存", 6)).value, Decimal("0")) or Decimal("0")
                list_price = parse_decimal(ws.cell(r, cmap.get("定价", 7)).value, Decimal("0")) or Decimal("0")
                cost_disc = parse_percent(ws.cell(r, cmap.get("成本折扣", 8)).value)
                cost_price = parse_decimal(ws.cell(r, cmap.get("成本价", 9)).value, Decimal("0")) or Decimal("0")
                inv_actual = parse_decimal(ws.cell(r, cmap.get("库存实洋", 10)).value, Decimal("0")) or Decimal("0")
                inv_list = parse_decimal(ws.cell(r, cmap.get("库存码洋", 11)).value, Decimal("0")) or Decimal("0")
                cat_raw = norm_str(ws.cell(r, cmap.get("分类", 12)).value)
                publisher = norm_str(ws.cell(r, cmap.get("出版社", 13)).value)
                unit = norm_str(ws.cell(r, cmap.get("单位", 14)).value)
                source = norm_str(ws.cell(r, cmap.get("最近货源", 15)).value)
                author = norm_str(ws.cell(r, cmap.get("作者", 16)).value)

                item = {
                    "sku_id": sku_id,
                    "site": norm_str(ws.cell(r, cmap.get("站点", 2)).value) or "帆书樊登书店永联店",
                    "name": name,
                    "barcode": barcode,
                    "qty": qty,
                    "list_price": list_price,
                    "cost_disc": cost_disc,
                    "cost_price": cost_price,
                    "inv_actual": inv_actual,
                    "inv_list": inv_list,
                    "category_raw": cat_raw,
                    "publisher": publisher,
                    "unit": unit,
                    "source": source,
                    "author": author,
                    "file": p.name,
                }
                if any(barcode.startswith(pref) for pref in domain_rules["barcode_routing"]["book_prefixes"]):
                    books.append(item)
                else:
                    cultural.append(item)
        wb.close()
    return books, cultural


def parse_kingdee_procurement(
    paths: list[str],
    domain_rules: dict[str, Any],
    policy: dict[str, Any],
    pos_sold_names: set[str],
) -> tuple[list[dict[str, Any]], dict[str, Any]]:
    rows: list[dict[str, Any]] = []
    status_summary: dict[tuple[str, str, str], dict[str, Any]] = defaultdict(lambda: {"count": 0, "qty": Decimal("0"), "tax_amt": Decimal("0")})

    for raw_p in paths:
        p = Path(raw_p)
        wb = load_workbook(p, data_only=True)
        ws = wb.active
        hdr_r = None
        cmap: dict[str, int] = {}
        for r in range(1, min(6, ws.max_row + 1)):
            vals = [norm_str(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
            if "单据编号" in vals and "物料编码" in vals:
                hdr_r = r
                cmap = {v: i + 1 for i, v in enumerate(vals) if v}
                break
        if hdr_r is None:
            wb.close()
            continue

        for r in range(hdr_r + 1, ws.max_row + 1):
            doc_no = norm_str(ws.cell(r, cmap.get("单据编号", 3)).value)
            code = norm_str(ws.cell(r, cmap.get("物料编码", 15)).value)
            name = norm_str(ws.cell(r, cmap.get("物料名称", 16)).value)
            if not doc_no and not code and not name:
                continue
            b_date = parse_date(ws.cell(r, cmap.get("业务日期", 4)).value)
            p_date = parse_date(ws.cell(r, cmap.get("记账日期", 6)).value)
            status = norm_str(ws.cell(r, cmap.get("单据状态", 5)).value) or "未知"
            doc_type = norm_str(ws.cell(r, cmap.get("单据类型", 8)).value)
            tx_type = norm_str(ws.cell(r, cmap.get("库存事务", 10)).value)
            supplier = norm_str(ws.cell(r, cmap.get("供货供应商", 11)).value)
            spec = norm_str(ws.cell(r, cmap.get("规格型号", 17)).value)
            unit = norm_str(ws.cell(r, cmap.get("计量单位", 19)).value)
            qty = parse_decimal(ws.cell(r, cmap.get("数量", 20)).value, Decimal("0")) or Decimal("0")
            batch_no = norm_str(ws.cell(r, cmap.get("批号", 24)).value)
            amt_excl = parse_decimal(ws.cell(r, cmap.get("金额", 34)).value, Decimal("0")) or Decimal("0")
            amt_incl = parse_decimal(ws.cell(r, cmap.get("价税合计", 35)).value, Decimal("0")) or Decimal("0")
            unit_price_incl = parse_decimal(ws.cell(r, cmap.get("实际含税单价", 36)).value, Decimal("0")) or Decimal("0")

            is_return = ("退" in tx_type) or ("退" in doc_type)
            direction = "退货冲减" if is_return else "采购入库"
            net_qty = -abs(qty) if is_return else qty
            net_amt_incl = -abs(amt_incl) if is_return else amt_incl
            net_amt_excl = -abs(amt_excl) if is_return else amt_excl

            ref_date = p_date if policy["kingdeeDateBasis"] == "posting_date" else b_date
            ym = f"{ref_date.year}-{ref_date.month:02d}" if ref_date else "未知月份"

            layer1, layer2, reason = classify_kingdee_two_layer(code, name, spec, domain_rules, policy, pos_sold_names)
            rec = {
                "doc_no": doc_no,
                "business_date": b_date.isoformat() if b_date else "",
                "posting_date": p_date.isoformat() if p_date else "",
                "ym": ym,
                "status": status,
                "direction": direction,
                "is_return": is_return,
                "tx_type": tx_type,
                "supplier": supplier,
                "code": code,
                "name": name,
                "spec": spec,
                "unit": unit,
                "batch_no": batch_no,
                "raw_qty": qty,
                "net_qty": net_qty,
                "unit_price_incl": unit_price_incl,
                "raw_amt_incl": amt_incl,
                "net_amt_incl": net_amt_incl,
                "net_amt_excl": net_amt_excl,
                "layer1": layer1,
                "layer2": layer2,
                "reason": reason,
            }
            rows.append(rec)
            bucket = status_summary[(ym, status, direction)]
            bucket["count"] += 1
            bucket["qty"] += net_qty
            bucket["tax_amt"] += net_amt_incl
        wb.close()

    meta = {
        "total_rows": len(rows),
        "drink_rows": sum(1 for x in rows if x["layer1"] == "饮品"),
        "daily_rows": sum(1 for x in rows if x["layer1"] == "日耗"),
        "audited_inbound_amt": to_float(sum((x["net_amt_incl"] for x in rows if x["status"] == "已审核" and not x["is_return"]), Decimal("0"))),
        "audited_return_amt": to_float(sum((x["net_amt_incl"] for x in rows if x["status"] == "已审核" and x["is_return"]), Decimal("0"))),
        "pending_rows": sum(1 for x in rows if x["status"] != "已审核"),
        "by_period_status": [
            {"ym": k[0], "status": k[1], "direction": k[2], "count": v["count"], "net_qty": to_float(v["qty"], 2), "net_tax_amt": to_float(v["tax_amt"], 2)}
            for k, v in sorted(status_summary.items())
        ],
    }
    return rows, meta


# ---------------------------------------------------------------------------
# Shared Kingdee two-layer sheet writer (used in both Stage 1 & Stage 2)
# ---------------------------------------------------------------------------

def write_kingdee_sheets(wb: Workbook, kd_rows: list[dict[str, Any]], year: int, month: int, bw_mode: bool = False) -> None:
    drink_rows = [r for r in kd_rows if r["layer1"] == "饮品"]
    daily_rows = [r for r in kd_rows if r["layer1"] == "日耗"]

    t_fill = FILL_NONE if bw_mode else FILL_TITLE
    t_font = FONT_BW_TITLE if bw_mode else FONT_TITLE
    b_font = FONT_BW_BODY if bw_mode else FONT_BODY
    bd_font = FONT_BW_BOLD if bw_mode else FONT_BOLD
    c_border = BORDER_BW if bw_mode else BORDER_CELL
    tot_border = BORDER_BW_TOTAL if bw_mode else BORDER_TOTAL
    tot_fill = FILL_NONE if bw_mode else FILL_TOTAL

    def _hdr(ws, r_idx: int, max_c: int, sub: bool = False, h: float = 24) -> None:
        if bw_mode:
            style_bw_header_row(ws, r_idx, max_c, height=h)
        elif sub:
            style_header_row(ws, r_idx, max_c, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, height=h)
        else:
            style_header_row(ws, r_idx, max_c, height=h)

    def _write_detail(sheet_name: str, title: str, items: list[dict[str, Any]], is_daily: bool) -> int:
        ws = wb.create_sheet(sheet_name)
        ws.views.sheetView[0].showGridLines = True
        headers = [
            "序号", "业务月份", "业务日期", "单据编号", "单据状态", "业务方向", "供货供应商",
            "物料编码", "物料名称", "规格型号", "单位", "净数量", "含税单价", "净价税合计",
            "一层大类", "二级细分去向" if is_daily else "饮品细类", "分类依据",
        ]
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        t = ws.cell(1, 1, title)
        t.fill = t_fill
        t.font = t_font
        t.alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 28

        for ci, h in enumerate(headers, 1):
            ws.cell(2, ci, h)
        _hdr(ws, 2, len(headers), h=26)

        for idx, it in enumerate(items, 1):
            r = 2 + idx
            vals = [
                idx, it["ym"], it["business_date"], it["doc_no"], it["status"], it["direction"],
                it["supplier"], it["code"], it["name"], it["spec"], it["unit"],
                to_float(it["net_qty"], 4), to_float(it["unit_price_incl"], 4),
                f"=ROUND(L{r}*M{r},2)" if abs(to_float(it["net_qty"] * it["unit_price_incl"] - it["net_amt_incl"], 2)) <= 0.05 else to_float(it["net_amt_incl"], 2),
                it["layer1"], it["layer2"], it["reason"],
            ]
            row_fill = None if bw_mode else (FILL_WARN if it["status"] != "已审核" else (FILL_ZEBRA if idx % 2 == 0 else None))
            for ci, v in enumerate(vals, 1):
                cell = ws.cell(r, ci, v)
                cell.font = b_font
                cell.border = c_border
                if row_fill:
                    cell.fill = row_fill
                if ci in {1, 2, 3, 5, 6, 11, 15}:
                    cell.alignment = ALIGN_CENTER
                elif ci in {12, 13, 14}:
                    cell.alignment = ALIGN_RIGHT
                    cell.number_format = FMT_QTY if ci == 12 else (FMT_PRICE if ci == 13 else FMT_MONEY)
                else:
                    cell.alignment = ALIGN_LEFT
                if ci == 8:
                    cell.number_format = FMT_TEXT

        tot_r = 3 + len(items)
        ws.cell(tot_r, 1, "合计")
        if items:
            ws.cell(tot_r, 12, f"=SUM(L3:L{tot_r-1})")
            ws.cell(tot_r, 14, f"=SUM(N3:N{tot_r-1})")
        else:
            ws.cell(tot_r, 12, 0)
            ws.cell(tot_r, 14, 0)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(tot_r, ci)
            c.fill = tot_fill
            c.font = bd_font
            c.border = tot_border
            if ci in {12, 14}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci == 12 else FMT_MONEY
            elif ci == 1:
                c.alignment = ALIGN_CENTER
        ws.freeze_panes = "A3"
        apply_auto_column_widths(ws)
        if bw_mode:
            configure_bw_print(ws, landscape=True)
        return tot_r

    dr_last = max(3, _write_detail("金蝶采购-饮品", f"书野{year}年{month}月金蝶采购明细-饮品", drink_rows, False) - 1)
    dl_last = max(3, _write_detail("金蝶采购-日耗", f"书野{year}年{month}月金蝶采购明细-日耗", daily_rows, True) - 1)

    # Layer-2 daily breakdown sheet with live SUMIFS/COUNTIFS
    ws_sub = wb.create_sheet("日耗按售卖细分")
    ws_sub.views.sheetView[0].showGridLines = True
    ws_sub.merge_cells("A1:I1")
    ws_sub["A1"] = f"书野{year}年{month}月金蝶日耗二层按售卖细分汇总"
    ws_sub["A1"].fill = t_fill
    ws_sub["A1"].font = t_font
    ws_sub["A1"].alignment = ALIGN_CENTER
    ws_sub.row_dimensions[1].height = 28

    sub_headers = ["序号", "日耗二级细分去向", "已审核入库行数", "已审核入库金额", "已审核退货金额", "已审核净额", "已提交(待审核)净额", "全量合计净额", "业务去向说明"]
    for ci, h in enumerate(sub_headers, 1):
        ws_sub.cell(2, ci, h)
    _hdr(ws_sub, 2, len(sub_headers), h=26)

    sub_notes = {
        "拼豆与手作": "转入《拼豆库存明细》核算，对应工作日/节假日拼豆活动收入",
        "可售衍生/活动耗材": "已售项（如笔记本/书签）转入《其他》成本或招待费，并从日用物耗净额中扣减",
        "书籍与绘本采购": "用于核对 POS《书籍库存明细》真实采购成本与折扣，避免 100% 码洋误算",
        "文创与陈列采购": "核对文创商品与陈列摆件采购归属（区分可售文创与门店陈列耗材）",
        "门店日常运营耗材": "计入《日耗明细汇总》与《收入汇总》日用物耗仓库领用",
    }
    ordered_subs = ["拼豆与手作", "可售衍生/活动耗材", "书籍与绘本采购", "文创与陈列采购", "门店日常运营耗材"]
    has_daily = len(daily_rows) > 0
    for idx, sub in enumerate(ordered_subs, 1):
        r = 2 + idx
        ws_sub.cell(r, 1, idx)
        ws_sub.cell(r, 2, sub)
        if has_daily:
            ws_sub.cell(r, 3, f'=COUNTIFS(\'金蝶采购-日耗\'!$P$3:$P${dl_last},$B{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"已审核",\'金蝶采购-日耗\'!$F$3:$F${dl_last},"采购入库")')
            ws_sub.cell(r, 4, f'=SUMIFS(\'金蝶采购-日耗\'!$N$3:$N${dl_last},\'金蝶采购-日耗\'!$P$3:$P${dl_last},$B{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"已审核",\'金蝶采购-日耗\'!$F$3:$F${dl_last},"采购入库")')
            ws_sub.cell(r, 5, f'=SUMIFS(\'金蝶采购-日耗\'!$N$3:$N${dl_last},\'金蝶采购-日耗\'!$P$3:$P${dl_last},$B{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"已审核",\'金蝶采购-日耗\'!$F$3:$F${dl_last},"退货冲减")')
            ws_sub.cell(r, 6, f"=D{r}+E{r}")
            ws_sub.cell(r, 7, f'=SUMIFS(\'金蝶采购-日耗\'!$N$3:$N${dl_last},\'金蝶采购-日耗\'!$P$3:$P${dl_last},$B{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"<>已审核")')
            ws_sub.cell(r, 8, f"=F{r}+G{r}")
        else:
            for ci in range(3, 9):
                ws_sub.cell(r, ci, 0)
        ws_sub.cell(r, 9, sub_notes[sub])
        for ci in range(1, 10):
            c = ws_sub.cell(r, ci)
            c.font = b_font
            c.border = c_border
            if ci in {1, 3}:
                c.alignment = ALIGN_CENTER
                if ci == 3:
                    c.number_format = FMT_QTY
            elif ci in {4, 5, 6, 7, 8}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_MONEY
            else:
                c.alignment = ALIGN_LEFT

    tot_r = 3 + len(ordered_subs)
    ws_sub.cell(tot_r, 1, "合计")
    ws_sub.cell(tot_r, 2, "日耗二级汇总")
    for ci in range(3, 9):
        col_l = get_column_letter(ci)
        ws_sub.cell(tot_r, ci, f"=SUM({col_l}3:{col_l}{tot_r-1})")
    for ci in range(1, 10):
        c = ws_sub.cell(tot_r, ci)
        c.fill = tot_fill
        c.font = bd_font
        c.border = tot_border
        if ci in {4, 5, 6, 7, 8}:
            c.alignment = ALIGN_RIGHT
            c.number_format = FMT_MONEY
        elif ci in {1, 3}:
            c.alignment = ALIGN_CENTER
    ws_sub.freeze_panes = "A3"
    apply_auto_column_widths(ws_sub)
    if bw_mode:
        configure_bw_print(ws_sub, landscape=True)

    # Kingdee audit & period summary sheet
    ws_sum = wb.create_sheet("金蝶审核与期间汇总")
    ws_sum.views.sheetView[0].showGridLines = True
    ws_sum.merge_cells("A1:G1")
    ws_sum["A1"] = f"书野{year}年{month}月金蝶采购一层分类与审核状态总览"
    ws_sum["A1"].fill = t_fill
    ws_sum["A1"].font = t_font
    ws_sum["A1"].alignment = ALIGN_CENTER
    ws_sum.row_dimensions[1].height = 28

    s1_hdr = ["一层大类", "已审核入库行数", "已审核入库金额", "已审核退货金额", "已审核净额", "已提交(待审)净额", "全量合计净额"]
    for ci, h in enumerate(s1_hdr, 1):
        ws_sum.cell(2, ci, h)
    _hdr(ws_sum, 2, len(s1_hdr), h=26)

    has_drink = len(drink_rows) > 0
    for idx, (cat, sh_name, last_r, has_data) in enumerate([
        ("饮品", "'金蝶采购-饮品'", dr_last, has_drink),
        ("日耗", "'金蝶采购-日耗'", dl_last, has_daily),
    ], 1):
        r = 2 + idx
        ws_sum.cell(r, 1, cat)
        if has_data:
            ws_sum.cell(r, 2, f'=COUNTIFS({sh_name}!$E$3:$E${last_r},"已审核",{sh_name}!$F$3:$F${last_r},"采购入库")')
            ws_sum.cell(r, 3, f'=SUMIFS({sh_name}!$N$3:$N${last_r},{sh_name}!$E$3:$E${last_r},"已审核",{sh_name}!$F$3:$F${last_r},"采购入库")')
            ws_sum.cell(r, 4, f'=SUMIFS({sh_name}!$N$3:$N${last_r},{sh_name}!$E$3:$E${last_r},"已审核",{sh_name}!$F$3:$F${last_r},"退货冲减")')
            ws_sum.cell(r, 5, f"=C{r}+D{r}")
            ws_sum.cell(r, 6, f'=SUMIFS({sh_name}!$N$3:$N${last_r},{sh_name}!$E$3:$E${last_r},"<>已审核")')
            ws_sum.cell(r, 7, f"=E{r}+F{r}")
        else:
            for ci in range(2, 8):
                ws_sum.cell(r, ci, 0)
        for ci in range(1, 8):
            c = ws_sum.cell(r, ci)
            c.font = b_font
            c.border = c_border
            if ci in {1, 2}:
                c.alignment = ALIGN_CENTER
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_MONEY

    ws_sum.cell(5, 1, "合计")
    for ci in range(2, 8):
        cl = get_column_letter(ci)
        ws_sum.cell(5, ci, f"=SUM({cl}3:{cl}4)")
    for ci in range(1, 8):
        c = ws_sum.cell(5, ci)
        c.fill = tot_fill
        c.font = bd_font
        c.border = tot_border
        c.alignment = ALIGN_CENTER if ci in {1, 2} else ALIGN_RIGHT
        if ci >= 3:
            c.number_format = FMT_MONEY

    # Monthly breakdown block starting at row 7
    yms = sorted({x["ym"] for x in kd_rows})
    ws_sum.cell(7, 1, "按业务月份 × 单据状态核对（已审核 vs 已提交待审）").font = bd_font if bw_mode else FONT_SUBHEADER
    m_hdr = ["业务月份", "饮品-已审核净额", "日耗-已审核净额", "当月已审核小计", "饮品-待审核净额", "日耗-待审核净额", "当月待审核小计"]
    for ci, h in enumerate(m_hdr, 1):
        ws_sum.cell(8, ci, h)
    _hdr(ws_sum, 8, len(m_hdr), sub=True, h=24)

    for idx, ym in enumerate(yms, 1):
        r = 8 + idx
        ws_sum.cell(r, 1, ym)
        ws_sum.cell(r, 2, f'=SUMIFS(\'金蝶采购-饮品\'!$N$3:$N${dr_last},\'金蝶采购-饮品\'!$B$3:$B${dr_last},$A{r},\'金蝶采购-饮品\'!$E$3:$E${dr_last},"已审核")' if has_drink else 0)
        ws_sum.cell(r, 3, f'=SUMIFS(\'金蝶采购-日耗\'!$N$3:$N${dl_last},\'金蝶采购-日耗\'!$B$3:$B${dl_last},$A{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"已审核")' if has_daily else 0)
        ws_sum.cell(r, 4, f"=B{r}+C{r}")
        ws_sum.cell(r, 5, f'=SUMIFS(\'金蝶采购-饮品\'!$N$3:$N${dr_last},\'金蝶采购-饮品\'!$B$3:$B${dr_last},$A{r},\'金蝶采购-饮品\'!$E$3:$E${dr_last},"<>已审核")' if has_drink else 0)
        ws_sum.cell(r, 6, f'=SUMIFS(\'金蝶采购-日耗\'!$N$3:$N${dl_last},\'金蝶采购-日耗\'!$B$3:$B${dl_last},$A{r},\'金蝶采购-日耗\'!$E$3:$E${dl_last},"<>已审核")' if has_daily else 0)
        ws_sum.cell(r, 7, f"=E{r}+F{r}")
        for ci in range(1, 8):
            c = ws_sum.cell(r, ci)
            c.font = b_font
            c.border = c_border
            c.alignment = ALIGN_CENTER if ci == 1 else ALIGN_RIGHT
            if ci >= 2:
                c.number_format = FMT_MONEY
    m_tot = 9 + len(yms)
    ws_sum.cell(m_tot, 1, "合计")
    for ci in range(2, 8):
        cl = get_column_letter(ci)
        ws_sum.cell(m_tot, ci, f"=SUM({cl}9:{cl}{m_tot-1})" if yms else 0)
    for ci in range(1, 8):
        c = ws_sum.cell(m_tot, ci)
        c.fill = tot_fill
        c.font = bd_font
        c.border = tot_border
        c.alignment = ALIGN_CENTER if ci == 1 else ALIGN_RIGHT
        if ci >= 2:
            c.number_format = FMT_MONEY

    ws_sum.freeze_panes = "A3"
    apply_auto_column_widths(ws_sum)
    if bw_mode:
        configure_bw_print(ws_sum, landscape=True)


# ---------------------------------------------------------------------------
# STAGE 1: Pre-clean raw POS + Kingdee -> Human Review Draft Workbook
# ---------------------------------------------------------------------------

def run_stage1_draft(job: dict[str, Any], policy: dict[str, Any]) -> dict[str, Any]:
    domain_rules = load_fandeng_rules()
    year, month = job["year"], job["month"]
    out_dir = Path(job["output_dir"]).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    inputs = job["inputs"]

    pos_sales, sales_meta = parse_pos_sales(inputs.get("pos_sales", []), domain_rules)
    pos_books, pos_cultural = parse_pos_inventory(inputs.get("pos_inventory", []), domain_rules)
    pos_sold_names = {x["name"] for x in pos_sales}
    kd_rows, kd_meta = parse_kingdee_procurement(inputs.get("kingdee_procurement", []), domain_rules, policy, pos_sold_names)

    # Index SKU cost overrides (from rules.json)
    sku_overrides: dict[str, float] = policy["skuCostOverrides"]
    pub_disc_map = {**domain_rules["default_book_discount_by_publisher"], **policy["bookDiscountByPublisher"]}
    src_disc_map = {**domain_rules["default_book_discount_by_source"], **policy["bookDiscountBySource"]}
    high_thr = policy["flagDiscountThresholdHigh"]
    low_thr = policy["flagDiscountThresholdLow"]

    anomalies: list[dict[str, Any]] = []

    def lookup_sku_cost(barcode: str, name: str) -> tuple[float | None, str]:
        if barcode and barcode in sku_overrides:
            return sku_overrides[barcode], "rules.json(条码)"
        if name and name in sku_overrides:
            return sku_overrides[name], "rules.json(商品名)"
        return None, ""

    # Aggregate POS sales per category for human-review detail tabs
    grouped_sales: dict[str, list[dict[str, Any]]] = {"书籍": [], "饮品": [], "文创产品": [], "其他": []}
    agg_map: dict[tuple[str, str, str, str], dict[str, Any]] = {}
    agg_order: list[tuple[str, str, str, str]] = []

    for rec in pos_sales:
        cat = rec["category"]
        tag_str = " / ".join(sorted(t for t in rec["tags"] if t))
        key = (cat, rec["name"], rec["barcode"], tag_str)
        if key not in agg_map:
            learned_cost, learned_src = lookup_sku_cost(rec["barcode"], rec["name"])
            unit_cost = Decimal(str(learned_cost)) if learned_cost is not None else rec["unit_cost"]
            cost_disc = float(unit_cost / rec["list_price"]) if rec["list_price"] > 0 else rec["cost_disc"]
            flag = ""
            if learned_cost is not None:
                cost_source = f"已学习({learned_src})"
            else:
                cost_source = "POS原始导出"
                if cat in {"文创产品", "书籍"}:
                    if cost_disc is not None and (cost_disc >= high_thr or cost_disc <= low_thr):
                        flag = f"疑似POS错价(成本折扣={cost_disc:.0%}，建议核对进货价)"
                    elif unit_cost <= 0:
                        flag = "POS成本为0，请人工核填"
            agg_map[key] = {
                "category": cat,
                "name": rec["name"],
                "barcode": rec["barcode"],
                "unit": rec["unit"],
                "list_price": rec["list_price"],
                "qty": rec["qty"],
                "actual_amt": rec["actual_amt"],
                "unit_cost": unit_cost,
                "cost_disc": cost_disc,
                "cost_source": cost_source,
                "flag": flag,
                "tag": tag_str,
                "payment": "对公转账" if "开票" in tag_str else "待人工确认(通联/聚合/对公)",
                "receipts": [rec["receipt"]],
            }
            agg_order.append(key)
        else:
            item = agg_map[key]
            item["qty"] += rec["qty"]
            item["actual_amt"] += rec["actual_amt"]
            item["receipts"].append(rec["receipt"])

    for k in agg_order:
        it = agg_map[k]
        grouped_sales[it["category"]].append(it)
        if it["flag"]:
            anomalies.append({
                "sheet": f"收入明细-{it['category']}" if it["category"] == "书籍" else it["category"],
                "item": it["name"],
                "barcode": it["barcode"],
                "pos_cost": to_float(it["unit_cost"], 4),
                "list_price": to_float(it["list_price"], 2),
                "issue": it["flag"],
            })

    wb = Workbook()
    # Sheet 1: 人工复核指南与疑似错项
    ws_guide = wb.active
    ws_guide.title = "人工复核指南与疑似错项"
    ws_guide.views.sheetView[0].showGridLines = True

    # Sheet 2: 收入汇总 (live SUMIF draft)
    ws_rev_sum = wb.create_sheet("收入汇总")
    ws_rev_sum.views.sheetView[0].showGridLines = True

    # Detail sales sheets: 收入明细-书籍, 饮品, 文创产品, 其他 (exact original 4-row multi-row headers in A:L + 3 review cols M:O)
    sales_sheet_meta: dict[str, tuple[str, int, int]] = {}
    for cat, sh_name in [("书籍", "收入明细-书籍"), ("饮品", "饮品"), ("文创产品", "文创产品"), ("其他", "其他")]:
        ws = wb.create_sheet(sh_name)
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells("A1:L1")
        ws["A1"] = f"书野{year}年{month}月商品收入明细"
        ws["A1"].fill = FILL_TITLE
        ws["A1"].font = FONT_TITLE
        ws["A1"].alignment = ALIGN_CENTER
        ws.merge_cells("M1:O1")
        ws["M1"] = "Stage 1 复核辅助列"
        ws["M1"].fill = FILL_SUBHEADER
        ws["M1"].font = FONT_SUBHEADER
        ws["M1"].alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 28

        ws.merge_cells("A2:A4"); ws["A2"] = "产品名称"
        ws.merge_cells("B2:B4"); ws["B2"] = "单位"
        ws.merge_cells("C2:G3"); ws["C2"] = "本月收入"
        ws.merge_cells("H2:I2"); ws["H2"] = "成本"
        if sh_name != "饮品":
            ws.merge_cells("H3:I3"); ws["H3"] = "仓库物资领用"
        ws.merge_cells("J2:J4"); ws["J2"] = "毛利"
        ws.merge_cells("K2:K4"); ws["K2"] = "备注(开票抬头）"
        ws.merge_cells("L2:L4"); ws["L2"] = "开票对接人"
        ws.merge_cells("M2:M4"); ws["M2"] = "条形码"
        ws.merge_cells("N2:N4"); ws["N2"] = "成本来源"
        ws.merge_cells("O2:O4"); ws["O2"] = "疑似错项/复核提示"
        for ci, h in [(3, "数量"), (4, "单价"), (5, "总营业额"), (6, "现金券"), (7, "收款方式"), (8, "商品成本"), (9, "总成本")]:
            ws.cell(4, ci, h)
        style_header_row(ws, 2, 15, height=22)
        style_header_row(ws, 3, 15, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, height=20)
        style_header_row(ws, 4, 15, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, height=22)

        rows_list = grouped_sales[cat]
        start_r = 5
        for idx, it in enumerate(rows_list):
            r = start_r + idx
            ws.cell(r, 1, it["name"])
            ws.cell(r, 2, it["unit"])
            ws.cell(r, 3, to_float(it["qty"], 4))
            ws.cell(r, 4, to_float(it["list_price"], 2))
            ws.cell(r, 5, to_float(it["actual_amt"], 2))
            ws.cell(r, 6, None)
            ws.cell(r, 7, it["payment"])
            ws.cell(r, 8, to_float(it["unit_cost"], 4))
            ws.cell(r, 9, f"=ROUND(C{r}*H{r},2)")
            ws.cell(r, 10, f"=E{r}-I{r}")
            ws.cell(r, 11, it["tag"] or None)
            ws.cell(r, 12, None)
            ws.cell(r, 13, it["barcode"])
            ws.cell(r, 14, it["cost_source"])
            ws.cell(r, 15, it["flag"] or "正常(请确认收款方式)")

            for ci in range(1, 16):
                c = ws.cell(r, ci)
                c.font = FONT_BODY
                c.border = BORDER_CELL
                if ci in {2, 7, 14}:
                    c.alignment = ALIGN_CENTER
                elif ci in {3, 4, 5, 6, 8, 9, 10}:
                    c.alignment = ALIGN_RIGHT
                    c.number_format = FMT_QTY if ci == 3 else (FMT_PRICE if ci == 8 else FMT_MONEY)
                else:
                    c.alignment = ALIGN_LEFT
                if ci == 13:
                    c.number_format = FMT_TEXT
            # Highlight yellow for manual review
            if "待人工确认" in str(it["payment"]):
                ws.cell(r, 7).fill = FILL_MANUAL
                ws.cell(r, 7).font = FONT_MANUAL
            if it["flag"]:
                ws.cell(r, 8).fill = FILL_WARN
                ws.cell(r, 8).font = FONT_WARN
                ws.cell(r, 15).fill = FILL_WARN
                ws.cell(r, 15).font = FONT_WARN
            elif it["cost_source"].startswith("已学习"):
                ws.cell(r, 14).fill = FILL_OK

        last_r = max(start_r, start_r + len(rows_list) - 1)
        tot_r = start_r + len(rows_list)
        ws.cell(tot_r, 1, "合计")
        if rows_list:
            ws.cell(tot_r, 3, f"=SUM(C{start_r}:C{last_r})")
            ws.cell(tot_r, 5, f"=SUM(E{start_r}:E{last_r})")
            ws.cell(tot_r, 9, f"=SUM(I{start_r}:I{last_r})")
            ws.cell(tot_r, 10, f"=E{tot_r}-I{tot_r}")
        else:
            for ci in (3, 5, 9, 10):
                ws.cell(tot_r, ci, 0)
        for ci in range(1, 16):
            c = ws.cell(tot_r, ci)
            c.fill = FILL_TOTAL
            c.font = FONT_BOLD
            c.border = BORDER_TOTAL
            if ci in {3, 5, 9, 10}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci == 3 else FMT_MONEY
        ws.freeze_panes = "A5"
        apply_auto_column_widths(ws)
        sales_sheet_meta[cat] = (sh_name, last_r if rows_list else 0, tot_r)

    # Populate 收入汇总 (exact original A:L headers + col M review check)
    ws_rev_sum.merge_cells("A1:L1")
    ws_rev_sum["A1"] = f"书野{year}年{month}月收入成本汇总报表"
    ws_rev_sum["A1"].fill = FILL_TITLE
    ws_rev_sum["A1"].font = FONT_TITLE
    ws_rev_sum["A1"].alignment = ALIGN_CENTER
    ws_rev_sum["M1"] = "复核校验"
    ws_rev_sum["M1"].fill = FILL_SUBHEADER
    ws_rev_sum["M1"].font = FONT_SUBHEADER
    ws_rev_sum["M1"].alignment = ALIGN_CENTER
    ws_rev_sum.row_dimensions[1].height = 28

    ws_rev_sum.merge_cells("A2:A3"); ws_rev_sum["A2"] = "序号"
    ws_rev_sum.merge_cells("B2:B3"); ws_rev_sum["B2"] = "项目"
    ws_rev_sum.merge_cells("C2:H2"); ws_rev_sum["C2"] = "本月销售"
    ws_rev_sum.merge_cells("I2:J2"); ws_rev_sum["I2"] = "成本"
    ws_rev_sum.merge_cells("K2:K3"); ws_rev_sum["K2"] = "毛利"
    ws_rev_sum.merge_cells("L2:L3"); ws_rev_sum["L2"] = "备注"
    ws_rev_sum.merge_cells("M2:M3"); ws_rev_sum["M2"] = "待确认收款差额"
    channels = domain_rules["payment_channels"]
    for idx, ch in enumerate(channels, 3):
        ws_rev_sum.cell(3, idx, ch)
    ws_rev_sum.cell(3, 8, "总金额")
    ws_rev_sum.cell(3, 9, "仓库领用")
    ws_rev_sum.cell(3, 10, "其他费用")
    style_header_row(ws_rev_sum, 2, 13, height=24)
    style_header_row(ws_rev_sum, 3, 13, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, height=24)

    for idx, cat in enumerate(["书籍", "饮品", "文创产品", "其他"], 1):
        r = 3 + idx
        sh_name, last_r, tot_r = sales_sheet_meta[cat]
        q_sh = f"'{sh_name}'" if "-" in sh_name else sh_name
        ws_rev_sum.cell(r, 1, idx)
        ws_rev_sum.cell(r, 2, cat)
        for ci in range(3, 8):
            col_l = get_column_letter(ci)
            if last_r >= 5:
                ws_rev_sum.cell(r, ci, f"=SUMIF({q_sh}!$G$5:$G${last_r},{col_l}$3,{q_sh}!$E$5:$E${last_r})")
            else:
                ws_rev_sum.cell(r, ci, 0)
        ws_rev_sum.cell(r, 8, f"={q_sh}!E{tot_r}")
        ws_rev_sum.cell(r, 9, f"={q_sh}!I{tot_r}")
        ws_rev_sum.cell(r, 10, 0)
        ws_rev_sum.cell(r, 11, f"=H{r}-I{r}-J{r}")
        ws_rev_sum.cell(r, 12, None)
        ws_rev_sum.cell(r, 13, f"=H{r}-SUM(C{r}:G{r})")
        for ci in range(1, 14):
            c = ws_rev_sum.cell(r, ci)
            c.font = FONT_BODY
            c.border = BORDER_CELL
            c.alignment = ALIGN_CENTER if ci in {1, 2} else ALIGN_RIGHT
            if ci >= 3 and ci != 12:
                c.number_format = FMT_MONEY
        ws_rev_sum.cell(r, 13).fill = FILL_MANUAL

    # Row 8: 会员预充值 (manual)
    ws_rev_sum.cell(8, 1, 5); ws_rev_sum.cell(8, 2, "会员预充值")
    for ci in range(3, 8):
        ws_rev_sum.cell(8, ci, 0).fill = FILL_MANUAL
    ws_rev_sum.cell(8, 8, "=SUM(C8:G8)")
    ws_rev_sum.cell(8, 13, "人工填报会员预充值")
    # Row 9: 日用物耗
    ws_rev_sum.cell(9, 1, 6); ws_rev_sum.cell(9, 2, "日用物耗")
    ws_rev_sum.cell(9, 9, 0).fill = FILL_MANUAL
    ws_rev_sum.cell(9, 10, 0).fill = FILL_MANUAL
    ws_rev_sum.cell(9, 13, "Stage 2 自动联动日耗明细汇总")
    for rr in (8, 9):
        for ci in range(1, 14):
            c = ws_rev_sum.cell(rr, ci)
            c.font = FONT_BODY
            c.border = BORDER_CELL
            c.alignment = ALIGN_CENTER if ci in {1, 2} else (ALIGN_LEFT if ci in {12, 13} else ALIGN_RIGHT)
            if 3 <= ci <= 11:
                c.number_format = FMT_MONEY

    ws_rev_sum.cell(10, 1, "合计")
    for ci in range(3, 9):
        cl = get_column_letter(ci)
        ws_rev_sum.cell(10, ci, f"=SUM({cl}4:{cl}8)")
    ws_rev_sum.cell(10, 9, "=SUM(I4:I9)")
    ws_rev_sum.cell(10, 10, "=SUM(J4:J9)")
    ws_rev_sum.cell(10, 11, "=SUM(K4:K8)")
    ws_rev_sum.cell(10, 13, "=SUM(M4:M7)")
    for ci in range(1, 14):
        c = ws_rev_sum.cell(10, ci)
        c.fill = FILL_TOTAL
        c.font = FONT_BOLD
        c.border = BORDER_TOTAL
        c.alignment = ALIGN_CENTER if ci in {1, 2} else ALIGN_RIGHT
        if ci >= 3 and ci != 12:
            c.number_format = FMT_MONEY
    ws_rev_sum.freeze_panes = "A4"
    apply_auto_column_widths(ws_rev_sum)

    # POS Inventory Pre-clean sheets (aligned to original R1/R2 column names + rightmost review note)
    ws_bk = wb.create_sheet("书籍库存明细(POS预清洗)")
    ws_bk.views.sheetView[0].showGridLines = True
    bk_hdr = ["商品唯一码", "站点", "商品名称", "条形码", "库存", "定价", "成本折扣", "成本价", "库存实洋", "库存码洋", "采购折扣", "采购成本", "折扣后库存", "出版社", "最近货源", "疑似错项/复核提示"]
    ws_bk.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(bk_hdr))
    ws_bk["A1"] = "库存管理导出信息"
    ws_bk["A1"].fill = FILL_TITLE; ws_bk["A1"].font = FONT_TITLE; ws_bk["A1"].alignment = ALIGN_CENTER
    ws_bk.row_dimensions[1].height = 28
    for ci, h in enumerate(bk_hdr, 1):
        ws_bk.cell(2, ci, h)
    style_header_row(ws_bk, 2, len(bk_hdr))

    for idx, b in enumerate(pos_books, 1):
        r = 2 + idx
        pos_d = b["cost_disc"]
        flagged = pos_d is None or pos_d >= high_thr or pos_d <= low_thr or b["cost_price"] <= 0
        # Determine suggested discount
        if not flagged and pos_d is not None:
            sug_disc = round(pos_d, 4)
            note = "POS折扣正常"
        elif b["publisher"] in pub_disc_map:
            sug_disc = pub_disc_map[b["publisher"]]
            note = f"POS折扣异常({pos_d:.0%})，按出版社[{b['publisher']}]建议{sug_disc:.0%}" if pos_d is not None else f"按出版社建议{sug_disc:.0%}"
        elif b["source"] in src_disc_map:
            sug_disc = src_disc_map[b["source"]]
            note = f"POS折扣异常({pos_d:.0%})，按货源[{b['source']}]建议{sug_disc:.0%}" if pos_d is not None else f"按货源建议{sug_disc:.0%}"
        else:
            sug_disc = 0.55
            note = f"POS折扣异常({pos_d:.0%})，默认建议55%，请人工核对进货单" if pos_d is not None else "请人工核对进货折扣"

        if flagged:
            anomalies.append({
                "sheet": "书籍库存明细(POS预清洗)",
                "item": b["name"],
                "barcode": b["barcode"],
                "pos_cost": to_float(b["cost_price"], 2),
                "list_price": to_float(b["list_price"], 2),
                "issue": note,
            })

        vals = [
            b["sku_id"], b["site"], b["name"], b["barcode"], to_float(b["qty"], 2),
            to_float(b["list_price"], 2), pos_d if pos_d is not None else 0, to_float(b["cost_price"], 2),
            to_float(b["inv_actual"], 2), to_float(b["inv_list"], 2), sug_disc,
            f"=ROUND(F{r}*K{r},2)", f"=ROUND(E{r}*L{r},2)", b["publisher"], b["source"], note,
        ]
        for ci, v in enumerate(vals, 1):
            c = ws_bk.cell(r, ci, v)
            c.font = FONT_BODY; c.border = BORDER_CELL
            if ci in {5, 6, 8, 9, 10, 12, 13}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci == 5 else FMT_MONEY
            elif ci in {7, 11}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_PCT
            elif ci == 4:
                c.alignment = ALIGN_LEFT; c.number_format = FMT_TEXT
            else:
                c.alignment = ALIGN_LEFT
        if flagged:
            ws_bk.cell(r, 11).fill = FILL_MANUAL; ws_bk.cell(r, 11).font = FONT_MANUAL
            ws_bk.cell(r, 16).fill = FILL_WARN; ws_bk.cell(r, 16).font = FONT_WARN

    bk_tot = 3 + len(pos_books)
    ws_bk.cell(bk_tot, 3, "总计")
    ws_bk.cell(bk_tot, 5, f"=SUM(E3:E{bk_tot-1})" if pos_books else 0)
    ws_bk.cell(bk_tot, 10, f"=SUM(J3:J{bk_tot-1})" if pos_books else 0)
    ws_bk.cell(bk_tot, 13, f"=SUM(M3:M{bk_tot-1})" if pos_books else 0)
    for ci in range(1, len(bk_hdr) + 1):
        c = ws_bk.cell(bk_tot, ci)
        c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
        if ci in {5, 10, 13}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 5 else FMT_MONEY
    ws_bk.freeze_panes = "A3"
    apply_auto_column_widths(ws_bk)

    ws_cu = wb.create_sheet("文创库存明细(POS预清洗)")
    ws_cu.views.sheetView[0].showGridLines = True
    cu_hdr = ["商品唯一码", "站点", "商品名称", "条形码", "库存", "定价", "成本折扣", "成本价", "建议真实成本", "库存实洋", "最近货源", "疑似错项/复核提示"]
    ws_cu.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cu_hdr))
    ws_cu["A1"] = "库存管理导出信息"
    ws_cu["A1"].fill = FILL_TITLE; ws_cu["A1"].font = FONT_TITLE; ws_cu["A1"].alignment = ALIGN_CENTER
    ws_cu.row_dimensions[1].height = 28
    for ci, h in enumerate(cu_hdr, 1):
        ws_cu.cell(2, ci, h)
    style_header_row(ws_cu, 2, len(cu_hdr))

    for idx, it in enumerate(pos_cultural, 1):
        r = 2 + idx
        learned, lsrc = lookup_sku_cost(it["barcode"], it["name"])
        pos_d = it["cost_disc"]
        flagged = False
        if learned is not None:
            sug_cost = learned
            note = f"已按rules.json({lsrc})自动纠偏"
        elif pos_d is None or pos_d >= high_thr or pos_d <= low_thr or it["cost_price"] <= 0:
            flagged = True
            sug_cost = to_float(it["list_price"] * Decimal(str(domain_rules["default_cultural_discount"])), 2)
            note = f"POS成本折扣异常({pos_d:.0%})，暂按55%参考估算，请人工按进货单修正" if pos_d is not None else "POS成本为0/缺失，请人工核填"
            anomalies.append({
                "sheet": "文创库存明细(POS预清洗)",
                "item": it["name"],
                "barcode": it["barcode"],
                "pos_cost": to_float(it["cost_price"], 2),
                "list_price": to_float(it["list_price"], 2),
                "issue": note,
            })
        else:
            sug_cost = to_float(it["cost_price"], 2)
            note = "POS成本正常"

        vals = [
            it["sku_id"], it["site"], it["name"], it["barcode"], to_float(it["qty"], 2),
            to_float(it["list_price"], 2), pos_d if pos_d is not None else 0, to_float(it["cost_price"], 2),
            sug_cost, f"=ROUND(E{r}*I{r},2)", it["source"], note,
        ]
        for ci, v in enumerate(vals, 1):
            c = ws_cu.cell(r, ci, v)
            c.font = FONT_BODY; c.border = BORDER_CELL
            if ci in {5, 6, 8, 9, 10}:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 5 else FMT_MONEY
            elif ci == 7:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_PCT
            elif ci == 4:
                c.alignment = ALIGN_LEFT; c.number_format = FMT_TEXT
            else:
                c.alignment = ALIGN_LEFT
        if flagged:
            ws_cu.cell(r, 9).fill = FILL_MANUAL; ws_cu.cell(r, 9).font = FONT_MANUAL
            ws_cu.cell(r, 12).fill = FILL_WARN; ws_cu.cell(r, 12).font = FONT_WARN
        elif learned is not None:
            ws_cu.cell(r, 12).fill = FILL_OK

    cu_tot = 3 + len(pos_cultural)
    ws_cu.cell(cu_tot, 3, "总计")
    ws_cu.cell(cu_tot, 5, f"=SUM(E3:E{cu_tot-1})" if pos_cultural else 0)
    ws_cu.cell(cu_tot, 10, f"=SUM(J3:J{cu_tot-1})" if pos_cultural else 0)
    for ci in range(1, len(cu_hdr) + 1):
        c = ws_cu.cell(cu_tot, ci)
        c.fill = FILL_TOTAL; c.font = FONT_BOLD; c.border = BORDER_TOTAL
        if ci in {5, 10}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 5 else FMT_MONEY
    ws_cu.freeze_panes = "A3"
    apply_auto_column_widths(ws_cu)

    # Kingdee two-layer sheets
    write_kingdee_sheets(wb, kd_rows, year, month)

    # Populate Sheet 1: 人工复核指南与疑似错项
    ws_guide.merge_cells("A1:G1")
    ws_guide["A1"] = f"樊登书店（书野）{year}年{month}月 Stage 1 预清洗总览与疑似 POS 错项清单"
    ws_guide["A1"].fill = FILL_TITLE; ws_guide["A1"].font = FONT_TITLE; ws_guide["A1"].alignment = ALIGN_CENTER
    ws_guide.row_dimensions[1].height = 28

    overview = [
        ("POS 销售流水去重", f"原始 {sales_meta['raw_rows']} 行 → 去重剔除 {sales_meta['dedup_skipped']} 行跨表重复 → 净保留 {sales_meta['unique_rows']} 行"),
        ("POS 库存预清洗", f"书籍 {len(pos_books)} 种 / 文创 {len(pos_cultural)} 种"),
        ("金蝶采购两层分类", f"共 {kd_meta['total_rows']} 行（一层：饮品 {kd_meta['drink_rows']} 行 / 日耗 {kd_meta['daily_rows']} 行；已审核入库 {kd_meta['audited_inbound_amt']:,.2f} 元，待审核 {kd_meta['pending_rows']} 行）"),
        ("已标黄疑似错项数", f"共 {len(anomalies)} 项需门店人员优先核对真实进货成本/折扣"),
        ("下一步操作", "请在各表黄底单元格修正成本价、采购折扣、收款方式与开票抬头后保存，交回 fandeng-bookstore-psi 执行 stage2-finalize 定稿发财务"),
    ]
    for idx, (k, v) in enumerate(overview, 2):
        ws_guide.cell(idx, 1, k).font = FONT_BOLD
        ws_guide.cell(idx, 1).fill = FILL_SUBHEADER
        ws_guide.cell(idx, 1).border = BORDER_CELL
        ws_guide.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=7)
        ws_guide.cell(idx, 2, v).font = FONT_BODY
        ws_guide.cell(idx, 2).border = BORDER_CELL

    an_hdr = ["序号", "所属工作表", "商品名称", "条形码", "定价", "POS原成本", "疑似问题与修改建议"]
    for ci, h in enumerate(an_hdr, 1):
        ws_guide.cell(8, ci, h)
    style_header_row(ws_guide, 8, len(an_hdr))
    for idx, a in enumerate(anomalies, 1):
        r = 8 + idx
        vals = [idx, a["sheet"], a["item"], a["barcode"], a["list_price"], a["pos_cost"], a["issue"]]
        for ci, v in enumerate(vals, 1):
            c = ws_guide.cell(r, ci, v)
            c.font = FONT_BODY; c.border = BORDER_CELL
            c.fill = FILL_WARN if ci == 7 else FILL_MANUAL
            if ci == 1:
                c.alignment = ALIGN_CENTER
            elif ci in {5, 6}:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_MONEY
            else:
                c.alignment = ALIGN_LEFT
            if ci == 4:
                c.number_format = FMT_TEXT
    ws_guide.freeze_panes = "A9"
    apply_auto_column_widths(ws_guide)

    draft_path = out_dir / f"樊登书店_{year}年{month}月人工复核工作底稿.xlsx"
    wb.save(draft_path)
    audit = audit_workbook(draft_path)

    # Write Stage 1 markdown checklist
    md_lines = [
        f"# 樊登书店（书野）{year}年{month}月 阶段1 预清洗与疑似错项清单",
        "",
        f"- **工作底稿**：`{draft_path.name}`（{audit['sheet_count']} 张表，{audit['total_formulas']} 条活公式，{audit['error_count']} 处公式错误）",
        f"- **POS 销售去重**：原始 {sales_meta['raw_rows']} 行 → 去重 {sales_meta['dedup_skipped']} 行 → 有效 {sales_meta['unique_rows']} 行",
        f"- **POS 库存预清洗**：书籍 {len(pos_books)} 种，文创 {len(pos_cultural)} 种",
        f"- **金蝶两层分类**：总计 {kd_meta['total_rows']} 行（饮品 {kd_meta['drink_rows']} 行 / 日耗 {kd_meta['daily_rows']} 行；已审核入库 {kd_meta['audited_inbound_amt']:,.2f} 元，已审核退货 {kd_meta['audited_return_amt']:,.2f} 元，待审 {kd_meta['pending_rows']} 行）",
        f"- **疑似错项标黄总数**：{len(anomalies)} 项",
        "",
        "## 疑似 POS 错项清单（前 30 项）",
        "",
        "| # | 所属表 | 商品名称 | 条形码 | 定价 | POS原成本 | 建议说明 |",
        "|---:|---|---|---|---:|---:|---|",
    ]
    for idx, a in enumerate(anomalies[:30], 1):
        md_lines.append(f"| {idx} | {a['sheet']} | {a['item']} | `{a['barcode']}` | {a['list_price']:.2f} | {a['pos_cost']:.2f} | {a['issue']} |")
    if len(anomalies) > 30:
        md_lines.append(f"\n> 其余 {len(anomalies) - 30} 项请详见底稿《人工复核指南与疑似错项》页。")
    md_lines += [
        "",
        "## 下一步（人机协作闭环）",
        "1. 门店人员打开《人工复核工作底稿》，核对标黄的成本价/折扣，补齐收款方式（会员卡/现金/通联/聚合/对公）与开票抬头。",
        "2. 保存修改后的文件，调用 `fandeng-bookstore-psi` 的 `stage2-finalize` 阶段，自动重建全动态 `SUMIF` 活公式定稿发财务，并生成 `asc-rules-proposal.json` 沉淀本次纠偏规则。",
    ]
    md_path = out_dir / f"樊登书店_{year}年{month}月阶段1预清洗与疑似错项清单.md"
    md_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    return {
        "version": 1,
        "store": "fandeng",
        "stage": "stage1-draft",
        "year": year,
        "month": month,
        "summary": {
            "pos_sales": sales_meta,
            "pos_inventory": {"books": len(pos_books), "cultural": len(pos_cultural)},
            "kingdee": kd_meta,
            "anomalies_count": len(anomalies),
            "workbook_formulas": audit["total_formulas"],
            "workbook_errors": audit["error_count"],
        },
        "artifacts": [
            {"role": "stage1_draft_workbook", "path": str(draft_path), "sha256": sha256_file(draft_path)},
            {"role": "stage1_review_report", "path": str(md_path), "sha256": sha256_file(md_path)},
        ],
    }


# ---------------------------------------------------------------------------
# STAGE 2: Ingest Human-Edited Workbook -> Upgrade to Dynamic SUMIF Live
#          Formulas + Kingdee Two-Layer + Self-Growing asc-rules-proposal.json
# ---------------------------------------------------------------------------

def _is_total_label(val: Any) -> bool:
    s = norm_str(val)
    return s in {"合计", "总计", "小计"}


def _parse_human_sales_sheet(ws_f, ws_v, sheet_name: str) -> dict[str, Any]:
    """Parse human-edited revenue detail sheet (书籍/饮品/文创产品/其他), preserving main rows, hospitality block, and prior-month adj."""
    # Find data start row (row right after column header '数量' / '总营业额')
    start_r = 5
    for r in range(1, min(10, ws_f.max_row + 1)):
        vals = [norm_str(ws_f.cell(r, c).value) for c in range(1, 13)]
        if "总营业额" in vals or ("数量" in vals and "收款方式" in vals):
            start_r = r + 1
            break

    main_rows: list[dict[str, Any]] = []
    hosp_rows: list[dict[str, Any]] = []
    extra_blocks: list[tuple[str, list[dict[str, Any]]]] = []
    mode = "main"
    main_tot_r = None
    hosp_tot_r = None
    extra_title = ""
    extra_cur: list[dict[str, Any]] = []
    main_total_cost_val = Decimal("0")

    for r in range(start_r, ws_f.max_row + 1):
        a_f = ws_f.cell(r, 1).value
        a_s = norm_str(a_f)
        c_v = ws_v.cell(r, 3).value
        e_f = ws_f.cell(r, 5).value
        e_v = ws_v.cell(r, 5).value
        g_s = norm_str(ws_v.cell(r, 7).value)
        h_v = ws_v.cell(r, 8).value
        i_f = ws_f.cell(r, 9).value
        i_v = ws_v.cell(r, 9).value
        k_s = norm_str(ws_v.cell(r, 11).value)
        l_s = norm_str(ws_v.cell(r, 12).value)

        # Stop if duplicate blank header template appears at bottom (e.g. 收入明细-书籍 R21)
        if a_s.startswith("产品名称") and r > start_r + 2:
            break
        if k_s.startswith("制表人"):
            continue

        # Check empty row
        if all(ws_f.cell(r, ci).value is None for ci in range(1, 13)):
            continue

        # Cross-sheet check row below total (e.g. 收入明细-书籍 R18 where A is None and E has '=E16+饮品!E18...')
        if mode != "main" and not a_s and isinstance(e_f, str) and ("饮品!" in e_f or "文创产品!" in e_f):
            continue

        if _is_total_label(a_s):
            if mode == "main":
                main_tot_r = r
                main_total_cost_val = parse_decimal(i_v, Decimal("0")) or Decimal("0")
                mode = "post_main"
            elif mode == "hosp":
                hosp_tot_r = r
                mode = "post_hosp"
            continue

        # Detect section title after main/hosp (e.g. '10月活动成本冲销')
        if mode in {"post_main", "post_hosp"} and a_s and c_v is None and e_v is None and h_v is None and not g_s:
            if extra_cur:
                extra_blocks.append((extra_title, extra_cur))
                extra_cur = []
            extra_title = a_s
            mode = "extra"
            continue

        row_obj = {
            "orig_row": r,
            "name": a_s,
            "unit": norm_str(ws_v.cell(r, 2).value),
            "qty": parse_decimal(c_v),
            "unit_price": parse_decimal(ws_v.cell(r, 4).value),
            "rev_formula": e_f if isinstance(e_f, str) and e_f.startswith("=") else None,
            "rev_val": parse_decimal(e_v),
            "coupon": parse_decimal(ws_v.cell(r, 6).value),
            "payment": g_s,
            "unit_cost": parse_decimal(h_v),
            "cost_formula": i_f if isinstance(i_f, str) and i_f.startswith("=") else None,
            "cost_val": parse_decimal(i_v),
            "remark": k_s,
            "contact": l_s,
        }

        if mode == "main":
            main_rows.append(row_obj)
        elif mode == "post_main":
            mode = "hosp"
            hosp_rows.append(row_obj)
        elif mode == "hosp":
            hosp_rows.append(row_obj)
        elif mode == "extra":
            extra_cur.append(row_obj)

    if extra_cur:
        extra_blocks.append((extra_title, extra_cur))

    return {
        "sheet": sheet_name,
        "main_rows": main_rows,
        "hosp_rows": hosp_rows,
        "extra_blocks": extra_blocks,
        "main_tot_r": main_tot_r,
        "hosp_tot_r": hosp_tot_r,
        "main_total_cost_val": main_total_cost_val,
    }


def _recompute_revenue_expr(row: dict[str, Any], new_r: int) -> Any:
    """Safely remap simple row-local formulas like =C14*D14 or =SUM(C5*D5)-17.6 to new_r."""
    rf = row.get("rev_formula")
    orig_r = row["orig_row"]
    if rf and isinstance(rf, str) and rf.startswith("="):
        # Remap references to orig_r on columns C/D only; avoid broken cross-row links
        remapped = re.sub(rf"\b([CD]){orig_r}\b", rf"\g<1>{new_r}", rf)
        # Verify no sheet-external or other-row refs remain unless pure constants
        if "!" not in remapped:
            return remapped
    if row["rev_val"] is not None:
        return to_float(row["rev_val"], 2)
    return None


def _build_stage2_sales_sheet(
    wb: Workbook,
    parsed: dict[str, Any],
    year: int,
    month: int,
    preparer: str,
    drink_cost_tot_row: int | None = None,
    beads_inv_row: int | None = None,
) -> dict[str, Any]:
    sh_name = parsed["sheet"]
    ws = wb.create_sheet(sh_name)
    ws.views.sheetView[0].showGridLines = True

    ws.merge_cells("A1:L1")
    ws["A1"] = f"书野{year}年{month}月商品收入明细"
    ws["A1"].fill = FILL_NONE; ws["A1"].font = FONT_BW_TITLE; ws["A1"].alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:A4"); ws["A2"] = "产品名称"
    ws.merge_cells("B2:B4"); ws["B2"] = "单位"
    ws.merge_cells("C2:G3"); ws["C2"] = "本月收入"
    ws.merge_cells("H2:I2"); ws["H2"] = "成本"
    if sh_name != "饮品":
        ws.merge_cells("H3:I3"); ws["H3"] = "仓库物资领用"
    ws.merge_cells("J2:J4"); ws["J2"] = "毛利"
    ws.merge_cells("K2:K4"); ws["K2"] = "备注(开票抬头）"
    ws.merge_cells("L2:L4"); ws["L2"] = "开票对接人"
    for ci, h in [(3, "数量"), (4, "单价"), (5, "总营业额"), (6, "现金券"), (7, "收款方式"), (8, "商品成本"), (9, "总成本")]:
        ws.cell(4, ci, h)
    style_bw_header_row(ws, 2, 12, height=22)
    style_bw_header_row(ws, 3, 12, height=20)
    style_bw_header_row(ws, 4, 12, height=22)

    main_rows = parsed["main_rows"]
    hosp_rows = parsed["hosp_rows"]
    start_r = 5
    last_main_r = start_r + len(main_rows) - 1
    tot_r = start_r + len(main_rows)

    hosp_start_r = tot_r + 2 if hosp_rows else None
    hosp_tot_r = (hosp_start_r + len(hosp_rows)) if hosp_rows and hosp_start_r else None

    beads_linked = False
    for idx, row in enumerate(main_rows):
        r = start_r + idx
        next_is_split_cont = (idx + 1 < len(main_rows) and not main_rows[idx + 1]["name"] and main_rows[idx + 1]["qty"] is None)
        is_split_cont = (not row["name"] and row["qty"] is None)

        ws.cell(r, 1, row["name"] or None)
        ws.cell(r, 2, row["unit"] or None)
        ws.cell(r, 3, to_float(row["qty"], 4) if row["qty"] is not None else None)
        ws.cell(r, 4, to_float(row["unit_price"], 2) if row["unit_price"] is not None else None)
        ws.cell(r, 5, _recompute_revenue_expr(row, r))
        ws.cell(r, 6, to_float(row["coupon"], 2) if row["coupon"] is not None else None)
        ws.cell(r, 7, row["payment"] or None)
        ws.cell(r, 8, to_float(row["unit_cost"], 4) if row["unit_cost"] is not None else None)

        # Cost formula (Col I)
        if sh_name == "饮品":
            if idx == 0 and drink_cost_tot_row:
                if hosp_tot_r:
                    ws.cell(r, 9, f"=饮品成本明细汇总!O{drink_cost_tot_row}-I{hosp_tot_r}")
                else:
                    ws.cell(r, 9, f"=饮品成本明细汇总!O{drink_cost_tot_row}")
            else:
                ws.cell(r, 9, None)
        elif sh_name == "其他" and "拼豆" in row["name"] and not beads_linked and beads_inv_row:
            ws.cell(r, 9, f"=数据库存汇总!H{beads_inv_row}")
            beads_linked = True
        elif row["qty"] is not None and row["unit_cost"] is not None:
            ws.cell(r, 9, f"=ROUND(C{r}*H{r},2)")
        elif row["cost_val"] is not None and not is_split_cont and sh_name != "饮品" and not ("拼豆" in row["name"]):
            ws.cell(r, 9, to_float(row["cost_val"], 2))
        else:
            ws.cell(r, 9, None)

        # Gross profit formula (Col J)
        if sh_name == "饮品" or (sh_name == "其他" and "拼豆" in row["name"]):
            ws.cell(r, 10, None)
        elif is_split_cont:
            ws.cell(r, 10, None)
        elif next_is_split_cont:
            ws.cell(r, 10, f"=E{r}+E{r+1}-I{r}")
        else:
            ws.cell(r, 10, f"=E{r}-I{r}")

        ws.cell(r, 11, row["remark"] or None)
        ws.cell(r, 12, row["contact"] or None)

        for ci in range(1, 13):
            c = ws.cell(r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            if ci in {2, 7}:
                c.alignment = ALIGN_CENTER
            elif ci in {3, 4, 5, 6, 8, 9, 10}:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci == 3 else (FMT_PRICE if ci == 8 else FMT_MONEY)
            else:
                c.alignment = ALIGN_LEFT

    # Total row
    ws.cell(tot_r, 1, "合计")
    if main_rows:
        ws.cell(tot_r, 3, f"=SUM(C{start_r}:C{last_main_r})")
        ws.cell(tot_r, 4, f"=SUM(D{start_r}:D{last_main_r})")
        ws.cell(tot_r, 5, f"=SUM(E{start_r}:E{last_main_r})")
        ws.cell(tot_r, 6, f"=SUM(F{start_r}:F{last_main_r})")
        ws.cell(tot_r, 8, f"=SUM(H{start_r}:H{last_main_r})")
        ws.cell(tot_r, 9, f"=SUM(I{start_r}:I{last_main_r})")
        ws.cell(tot_r, 10, f"=E{tot_r}-I{tot_r}")
    else:
        for ci in (3, 4, 5, 6, 8, 9, 10):
            ws.cell(tot_r, ci, 0)
    for ci in range(1, 13):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        if ci in {3, 4, 5, 6, 8, 9, 10}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 3 else FMT_MONEY
        elif ci == 1:
            c.alignment = ALIGN_CENTER

    # Hospitality / entertainment rows (clean blank row separator, exact REF layout & B&W style)
    cur_r = tot_r + 1
    if hosp_rows and hosp_start_r and hosp_tot_r:
        for idx, row in enumerate(hosp_rows):
            r = hosp_start_r + idx
            ws.cell(r, 1, row["name"] or None)
            ws.cell(r, 2, row["unit"] or None)
            ws.cell(r, 3, to_float(row["qty"], 4) if row["qty"] is not None else None)
            ws.cell(r, 7, row["payment"] or "应收款")
            ws.cell(r, 8, to_float(row["unit_cost"], 4) if row["unit_cost"] is not None else None)
            ws.cell(r, 9, f"=ROUND(C{r}*H{r},2)")
            ws.cell(r, 10, f"=-I{r}")
            ws.cell(r, 11, row["remark"] or None)
            for ci in range(1, 13):
                c = ws.cell(r, ci)
                c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
                if ci in {2, 7}:
                    c.alignment = ALIGN_CENTER
                elif ci in {3, 8, 9, 10}:
                    c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 3 else FMT_MONEY
                else:
                    c.alignment = ALIGN_LEFT
        ws.cell(hosp_tot_r, 1, "合计")
        ws.cell(hosp_tot_r, 3, f"=SUM(C{hosp_start_r}:C{hosp_tot_r-1})")
        ws.cell(hosp_tot_r, 9, f"=SUM(I{hosp_start_r}:I{hosp_tot_r-1})")
        for ci in range(1, 13):
            c = ws.cell(hosp_tot_r, ci)
            c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
            if ci in {3, 9}:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 3 else FMT_MONEY
            elif ci == 1:
                c.alignment = ALIGN_CENTER
        cur_r = hosp_tot_r + 1

    ws.cell(cur_r, 11, f"制表人：{preparer}").font = FONT_BW_SUBTITLE

    # Extra note blocks (e.g., 10月活动成本冲销)
    for title, block_rows in parsed["extra_blocks"]:
        cur_r += 2
        ws.cell(cur_r, 1, title or "补充备查项").font = FONT_BW_BOLD
        cur_r += 1
        for row in block_rows:
            ws.cell(cur_r, 1, row["name"] or None)
            ws.cell(cur_r, 2, row["unit"] or None)
            ws.cell(cur_r, 3, to_float(row["qty"], 4) if row["qty"] is not None else None)
            ws.cell(cur_r, 4, to_float(row["unit_price"], 2) if row["unit_price"] is not None else None)
            ws.cell(cur_r, 5, to_float(row["rev_val"], 2) if row["rev_val"] is not None else None)
            ws.cell(cur_r, 7, row["payment"] or None)
            ws.cell(cur_r, 8, to_float(row["unit_cost"], 4) if row["unit_cost"] is not None else None)
            ws.cell(cur_r, 9, f"=ROUND(C{cur_r}*H{cur_r},2)" if row["qty"] is not None and row["unit_cost"] is not None else None)
            ws.cell(cur_r, 10, f"=E{cur_r}+I{cur_r}" if (row["unit_cost"] or Decimal("0")) < 0 else f"=E{cur_r}-I{cur_r}")
            ws.cell(cur_r, 11, row["remark"] or None)
            for ci in range(1, 13):
                c = ws.cell(cur_r, ci)
                c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
                if ci in {3, 4, 5, 8, 9, 10}:
                    c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 3 else FMT_MONEY
                else:
                    c.alignment = ALIGN_LEFT
            cur_r += 1

    ws.freeze_panes = "A5"
    apply_auto_column_widths(ws)
    configure_bw_print(ws, landscape=True)

    return {
        "sheet": sh_name,
        "start_r": start_r,
        "last_main_r": last_main_r if main_rows else 0,
        "tot_r": tot_r,
        "hosp_tot_r": hosp_tot_r,
        "main_names": [r["name"] for r in main_rows if r["name"]],
    }


def _copy_daily_or_drink_cost_sheet(wb: Workbook, src_ws_v, src_ws_f, sheet_name: str, title: str) -> tuple[int, set[str], bool]:
    """Rebuild 日耗明细汇总 or 饮品成本明细汇总 with exact original headers, live PSI formulas, and B&W print style."""
    ws = wb.create_sheet(sheet_name)
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells("A1:R1")
    ws["A1"] = title
    ws["A1"].fill = FILL_NONE; ws["A1"].font = FONT_BW_TITLE; ws["A1"].alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 28

    top_hdr = [(1, 1, "物料"), (2, 2, "物料编码"), (3, 3, "物料规格型号"), (4, 4, "批号"), (5, 5, "基本单位"), (6, 6, "币种"),
               (7, 9, "期初结存"), (10, 12, "本期收入"), (13, 15, "本期发出"), (16, 18, "期末结存")]
    for c1, c2, lbl in top_hdr:
        if c1 == c2:
            ws.merge_cells(start_row=2, start_column=c1, end_row=3, end_column=c2)
        else:
            ws.merge_cells(start_row=2, start_column=c1, end_row=2, end_column=c2)
        ws.cell(2, c1, lbl)
    for base in (7, 10, 13, 16):
        ws.cell(3, base, "数量")
        ws.cell(3, base + 1, "单价")
        ws.cell(3, base + 2, "金额")
    style_bw_header_row(ws, 2, 18, height=22)
    style_bw_header_row(ws, 3, 18, height=20)

    out_r = 4
    item_names: set[str] = set()
    has_inbound_j = False
    for r in range(4, src_ws_v.max_row + 1):
        name = norm_str(src_ws_v.cell(r, 1).value)
        code = norm_str(src_ws_v.cell(r, 2).value)
        c3 = norm_str(src_ws_v.cell(r, 3).value)
        if _is_total_label(name) or _is_total_label(c3):
            break
        vals_check = [src_ws_v.cell(r, c).value for c in range(1, 19)]
        if all(v is None for v in vals_check):
            continue
        # Section subheader row like '天天鲜配送'
        if name and all(src_ws_v.cell(r, c).value is None for c in range(2, 19)):
            ws.merge_cells(start_row=out_r, start_column=1, end_row=out_r, end_column=18)
            ws.cell(out_r, 1, name).fill = FILL_NONE
            ws.cell(out_r, 1).font = FONT_BW_BOLD
            ws.cell(out_r, 1).alignment = ALIGN_LEFT
            for ci in range(1, 19):
                ws.cell(out_r, ci).border = BORDER_BW
            out_r += 1
            continue

        item_names.add(name)
        open_q = parse_decimal(src_ws_v.cell(r, 7).value, Decimal("0")) or Decimal("0")
        open_p = parse_decimal(src_ws_v.cell(r, 8).value)
        in_q = parse_decimal(src_ws_v.cell(r, 10).value, Decimal("0")) or Decimal("0")
        in_p = parse_decimal(src_ws_v.cell(r, 11).value)
        out_q = parse_decimal(src_ws_v.cell(r, 13).value, Decimal("0")) or Decimal("0")
        out_p = parse_decimal(src_ws_v.cell(r, 14).value)
        if in_q > 0:
            has_inbound_j = True

        # Pick canonical unit price cleanly
        unit_p = open_p if open_p is not None else (in_p if in_p is not None else (out_p if out_p is not None else Decimal("0")))

        ws.cell(out_r, 1, name)
        ws.cell(out_r, 2, code or None)
        ws.cell(out_r, 3, c3 or None)
        ws.cell(out_r, 4, norm_str(src_ws_v.cell(r, 4).value) or None)
        ws.cell(out_r, 5, norm_str(src_ws_v.cell(r, 5).value) or None)
        ws.cell(out_r, 6, norm_str(src_ws_v.cell(r, 6).value) or "人民币")
        ws.cell(out_r, 7, to_float(open_q, 4))
        ws.cell(out_r, 8, to_float(unit_p, 4))
        ws.cell(out_r, 9, f"=ROUND(G{out_r}*H{out_r},2)")
        ws.cell(out_r, 10, to_float(in_q, 4))
        ws.cell(out_r, 11, f"=H{out_r}" if (in_p is None or open_p is not None and abs(in_p - open_p) < Decimal("1e-4")) else to_float(in_p, 4))
        ws.cell(out_r, 12, f"=ROUND(J{out_r}*K{out_r},2)")
        ws.cell(out_r, 13, to_float(out_q, 4))
        ws.cell(out_r, 14, f"=K{out_r}" if (out_p is None or abs(out_p - unit_p) < Decimal("1e-4")) else to_float(out_p, 4))
        ws.cell(out_r, 15, f"=ROUND(M{out_r}*N{out_r},2)")
        ws.cell(out_r, 16, f"=G{out_r}+J{out_r}-M{out_r}")
        ws.cell(out_r, 17, f"=N{out_r}")
        ws.cell(out_r, 18, f"=ROUND(P{out_r}*Q{out_r},2)")

        for ci in range(1, 19):
            c = ws.cell(out_r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            if ci in {5, 6}:
                c.alignment = ALIGN_CENTER
            elif ci >= 7:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci in {7, 10, 13, 16} else (FMT_PRICE if ci in {8, 11, 14, 17} else FMT_MONEY)
            else:
                c.alignment = ALIGN_LEFT
            if ci == 2:
                c.number_format = FMT_TEXT
        out_r += 1

    tot_r = out_r
    ws.cell(tot_r, 3, "合计")
    if tot_r > 4:
        for ci in (7, 9, 10, 12, 13, 15, 16, 18):
            cl = get_column_letter(ci)
            ws.cell(tot_r, ci, f"=SUM({cl}4:{cl}{tot_r-1})")
    else:
        for ci in (7, 9, 10, 12, 13, 15, 16, 18):
            ws.cell(tot_r, ci, 0)
    for ci in range(1, 19):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        if ci in {7, 9, 10, 12, 13, 15, 16, 18}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci in {7, 10, 13, 16} else FMT_MONEY
        elif ci == 3:
            c.alignment = ALIGN_CENTER
    ws.freeze_panes = "A4"
    apply_auto_column_widths(ws)
    configure_bw_print(ws, landscape=True)
    return tot_r, item_names, has_inbound_j


def _copy_beads_sheet(wb: Workbook, src_ws_v, src_ws_f) -> int:
    """Rebuild 拼豆库存明细 with exact original headers ('成本' in G1), repaired R9 ending formulas, and B&W print style."""
    ws = wb.create_sheet("拼豆库存明细")
    ws.views.sheetView[0].showGridLines = True

    # Top block: 拼豆主料 (rows 1..4)
    ws.merge_cells("A1:A2"); ws["A1"] = "物料"
    ws.merge_cells("B1:B2"); ws["B1"] = "物料规格型号"
    ws.merge_cells("C1:C2"); ws["C1"] = "基本单位"
    ws.merge_cells("D1:F1"); ws["D1"] = "本期收入"
    ws.merge_cells("G1:H1"); ws["G1"] = "成本"
    ws.merge_cells("I1:J1"); ws["I1"] = "已售"
    ws.merge_cells("K1:L1"); ws["K1"] = "期末结存"
    for ci, h in [(4, "数量"), (5, "单价"), (6, "金额"), (7, "商品单价"), (8, "可售出数量"), (9, "数量"), (10, "金额"), (11, "数量"), (12, "金额")]:
        ws.cell(2, ci, h)
    style_bw_header_row(ws, 1, 12, height=22)
    style_bw_header_row(ws, 2, 12, height=20)

    r3_name = norm_str(src_ws_v.cell(3, 1).value) or "拼豆"
    r3_unit = norm_str(src_ws_v.cell(3, 3).value) or "斤"
    r3_qty = to_float(parse_decimal(src_ws_v.cell(3, 4).value, Decimal("0")), 4)
    r3_up = to_float(parse_decimal(src_ws_v.cell(3, 5).value, Decimal("0")), 4)
    r3_amt = to_float(parse_decimal(src_ws_v.cell(3, 6).value, Decimal("0")), 2)
    r3_sale_cost = to_float(parse_decimal(src_ws_v.cell(3, 7).value, Decimal("5")), 4)
    r3_sold_f = src_ws_f.cell(3, 9).value
    r3_sold_v = to_float(parse_decimal(src_ws_v.cell(3, 9).value, Decimal("0")), 4)

    ws.cell(3, 1, r3_name)
    ws.cell(3, 3, r3_unit)
    ws.cell(3, 4, r3_qty)
    ws.cell(3, 5, r3_up)
    ws.cell(3, 6, r3_amt)
    ws.cell(3, 7, r3_sale_cost)
    ws.cell(3, 8, "=IF(G3=0,0,F3/G3)")
    ws.cell(3, 9, r3_sold_f if isinstance(r3_sold_f, str) and r3_sold_f.startswith("=") else r3_sold_v)
    ws.cell(3, 10, "=ROUND(I3*G3,2)")
    ws.cell(3, 11, "=H3-I3")
    ws.cell(3, 12, "=F3-J3")
    for ci in range(1, 13):
        c = ws.cell(3, ci)
        c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
        if ci in {1, 2, 3}:
            c.alignment = ALIGN_CENTER
        else:
            c.alignment = ALIGN_RIGHT
            c.number_format = FMT_QTY if ci in {4, 8, 9, 11} else FMT_MONEY
    note4 = norm_str(src_ws_v.cell(4, 9).value)
    if note4:
        ws.cell(4, 9, note4).font = FONT_BW_SUBTITLE

    # Bottom block: 拼豆工具/耗材 (starting row 7)
    bot_hdr = [(1, 1, "物料"), (2, 2, "物料编码"), (3, 3, "物料规格型号"), (4, 4, "批号"), (5, 5, "基本单位"), (6, 6, "币种"),
               (7, 9, "期初结存"), (10, 12, "本期收入"), (13, 15, "本期发出"), (16, 18, "期末结存")]
    for c1, c2, lbl in bot_hdr:
        if c1 == c2:
            ws.merge_cells(start_row=7, start_column=c1, end_row=8, end_column=c2)
        else:
            ws.merge_cells(start_row=7, start_column=c1, end_row=7, end_column=c2)
        ws.cell(7, c1, lbl)
    for base in (7, 10, 13, 16):
        ws.cell(8, base, "数量"); ws.cell(8, base + 1, "单价"); ws.cell(8, base + 2, "金额")
    style_bw_header_row(ws, 7, 18, height=22)
    style_bw_header_row(ws, 8, 18, height=20)

    out_r = 9
    for r in range(9, src_ws_v.max_row + 1):
        name = norm_str(src_ws_v.cell(r, 1).value)
        if not name or _is_total_label(name):
            if _is_total_label(name):
                break
            continue
        oq = to_float(parse_decimal(src_ws_v.cell(r, 7).value, Decimal("0")), 4)
        op = to_float(parse_decimal(src_ws_v.cell(r, 8).value, Decimal("0")), 4)
        oa = to_float(parse_decimal(src_ws_v.cell(r, 9).value, Decimal("0")), 2)
        iq = to_float(parse_decimal(src_ws_v.cell(r, 10).value, Decimal("0")), 4)
        ip = to_float(parse_decimal(src_ws_v.cell(r, 11).value, Decimal("0")), 4)
        ia = to_float(parse_decimal(src_ws_v.cell(r, 12).value, Decimal("0")), 2)
        mq = to_float(parse_decimal(src_ws_v.cell(r, 13).value, Decimal("0")), 4)

        ws.cell(out_r, 1, name)
        ws.cell(out_r, 2, norm_str(src_ws_v.cell(r, 2).value) or None)
        ws.cell(out_r, 3, norm_str(src_ws_v.cell(r, 3).value) or None)
        ws.cell(out_r, 4, norm_str(src_ws_v.cell(r, 4).value) or None)
        ws.cell(out_r, 5, norm_str(src_ws_v.cell(r, 5).value) or None)
        ws.cell(out_r, 6, norm_str(src_ws_v.cell(r, 6).value) or "人民币")
        ws.cell(out_r, 7, oq); ws.cell(out_r, 8, op); ws.cell(out_r, 9, oa)
        ws.cell(out_r, 10, iq); ws.cell(out_r, 11, ip); ws.cell(out_r, 12, ia)
        ws.cell(out_r, 13, f"=J{out_r}" if abs(mq - iq) < 1e-4 else mq)
        ws.cell(out_r, 14, f"=K{out_r}")
        ws.cell(out_r, 15, f"=L{out_r}" if abs(mq - iq) < 1e-4 else f"=ROUND(M{out_r}*N{out_r},2)")
        # Repaired ending inventory formula on EVERY row including R9!
        ws.cell(out_r, 16, f"=G{out_r}+J{out_r}-M{out_r}")
        ws.cell(out_r, 17, f"=K{out_r}")
        ws.cell(out_r, 18, f"=ROUND(P{out_r}*Q{out_r},2)")
        for ci in range(1, 19):
            c = ws.cell(out_r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            if ci in {5, 6}:
                c.alignment = ALIGN_CENTER
            elif ci >= 7:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci in {7, 10, 13, 16} else (FMT_PRICE if ci in {8, 11, 14, 17} else FMT_MONEY)
            else:
                c.alignment = ALIGN_LEFT
        out_r += 1

    tot_r = out_r
    ws.cell(tot_r, 1, "合计")
    for ci in (7, 9, 10, 12, 13, 15, 16, 18):
        cl = get_column_letter(ci)
        ws.cell(tot_r, ci, f"=SUM({cl}9:{cl}{tot_r-1})" if tot_r > 9 else 0)
    for ci in range(1, 19):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        if ci in {7, 9, 10, 12, 13, 15, 16, 18}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci in {7, 10, 13, 16} else FMT_MONEY
        elif ci == 1:
            c.alignment = ALIGN_CENTER
    ws.freeze_panes = "A9"
    apply_auto_column_widths(ws)
    configure_bw_print(ws, landscape=True)
    return tot_r


def _copy_book_inventory_sheet(wb: Workbook, src_ws_v) -> tuple[int, dict[str, Counter[float]], dict[str, Counter[float]]]:
    """Rebuild 书籍库存明细 (concise 17 cols with exact original column names, live L/M formulas, and B&W print style)."""
    ws = wb.create_sheet("书籍库存明细")
    ws.views.sheetView[0].showGridLines = True
    headers = ["商品唯一码", "站点", "商品名称", "条形码", "库存", "定价", "成本折扣", "成本价", "库存实洋", "库存码洋", "采购折扣", "采购成本", "折扣后库存", "分类", "出版社", "单位", "最近货源"]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = "库存管理导出信息"
    ws["A1"].fill = FILL_NONE; ws["A1"].font = FONT_BW_TITLE; ws["A1"].alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 28
    for ci, h in enumerate(headers, 1):
        ws.cell(2, ci, h)
    style_bw_header_row(ws, 2, len(headers), height=24)

    # Locate columns flexibly (works for both 11月书野收入明细报表5.xlsx and Stage 1 draft!)
    hdr_row = [norm_str(src_ws_v.cell(2, c).value) for c in range(1, min(25, src_ws_v.max_column + 1))]
    cmap = {v: i + 1 for i, v in enumerate(hdr_row) if v}
    c_sku = cmap.get("商品唯一码", 1)
    c_site = cmap.get("站点", 2)
    c_name = cmap.get("商品名称", 3)
    c_bc = cmap.get("条形码", 4)
    c_qty = cmap.get("库存", 5)
    c_price = cmap.get("定价", 6)
    c_pdisc = cmap.get("成本折扣", cmap.get("POS成本折扣", 7))
    c_pcost = cmap.get("成本价", cmap.get("POS成本价", 8))
    c_iact = cmap.get("库存实洋", cmap.get("POS库存实洋", 9))
    c_ilist = cmap.get("库存码洋", 10)
    c_kdisc = cmap.get("采购折扣", cmap.get("建议采购折扣", 11))
    c_cat = cmap.get("分类", 15)
    c_pub = cmap.get("出版社", 16)
    c_unit = cmap.get("单位", 17)
    c_src = cmap.get("最近货源", 18)

    pub_stats: dict[str, Counter[float]] = defaultdict(Counter)
    src_stats: dict[str, Counter[float]] = defaultdict(Counter)
    out_r = 3
    for r in range(3, src_ws_v.max_row + 1):
        name = norm_str(src_ws_v.cell(r, c_name).value)
        if not name or _is_total_label(name):
            continue
        qty = parse_decimal(src_ws_v.cell(r, c_qty).value, Decimal("0")) or Decimal("0")
        price = parse_decimal(src_ws_v.cell(r, c_price).value, Decimal("0")) or Decimal("0")
        pdisc = parse_percent(src_ws_v.cell(r, c_pdisc).value)
        pcost = parse_decimal(src_ws_v.cell(r, c_pcost).value, price) or price
        iact = parse_decimal(src_ws_v.cell(r, c_iact).value, Decimal("0")) or Decimal("0")
        ilist = parse_decimal(src_ws_v.cell(r, c_ilist).value, Decimal("0")) or Decimal("0")
        kdisc = parse_percent(src_ws_v.cell(r, c_kdisc).value)
        if kdisc is None or kdisc <= 0:
            kdisc = 0.55
        pub = norm_str(src_ws_v.cell(r, c_pub).value)
        src = norm_str(src_ws_v.cell(r, c_src).value)
        if 0 < kdisc < 1:
            d_round = round(kdisc, 4)
            if pub:
                pub_stats[pub][d_round] += 1
            if src:
                src_stats[src][d_round] += 1

        row_vals = [
            norm_str(src_ws_v.cell(r, c_sku).value),
            norm_str(src_ws_v.cell(r, c_site).value),
            name,
            norm_barcode(src_ws_v.cell(r, c_bc).value),
            to_float(qty, 2),
            to_float(price, 2),
            pdisc if pdisc is not None else 1.0,
            to_float(pcost, 2),
            to_float(iact, 2),
            to_float(ilist, 2),
            round(kdisc, 4),
            f"=ROUND(H{out_r}*K{out_r},2)",
            f"=ROUND(E{out_r}*L{out_r},2)",
            norm_str(src_ws_v.cell(r, c_cat).value) or None,
            pub or None,
            norm_str(src_ws_v.cell(r, c_unit).value) or None,
            src or None,
        ]
        for ci, val in enumerate(row_vals, 1):
            c = ws.cell(out_r, ci, val)
            c.font = FONT_BW_BODY
            c.border = BORDER_BW
            if ci == 4:
                c.number_format = FMT_TEXT
            elif ci == 5:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY
            elif ci in {7, 11}:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_PCT
            elif ci in {6, 8, 9, 10, 12, 13}:
                c.alignment = ALIGN_RIGHT; c.number_format = FMT_MONEY
        out_r += 1

    tot_r = out_r
    ws.cell(tot_r, 3, "总计")
    ws.cell(tot_r, 5, f"=SUM(E3:E{tot_r-1})" if tot_r > 3 else 0)
    ws.cell(tot_r, 10, f"=SUM(J3:J{tot_r-1})" if tot_r > 3 else 0)
    ws.cell(tot_r, 13, f"=SUM(M3:M{tot_r-1})" if tot_r > 3 else 0)
    for ci in range(1, len(headers) + 1):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        if ci in {5, 10, 13}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 5 else FMT_MONEY
    ws.freeze_panes = "A3"
    ws.column_dimensions["C"].width = 34
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["O"].width = 20
    ws.column_dimensions["Q"].width = 16
    configure_bw_print(ws, landscape=True)
    return tot_r, pub_stats, src_stats


def _copy_cultural_inventory_sheet(wb: Workbook, src_ws_v) -> int:
    ws = wb.create_sheet("文创库存明细")
    ws.views.sheetView[0].showGridLines = True
    headers = ["商品唯一码", "站点", "库房", "商品名称", "条形码", "库存", "定价", "成本折扣", "成本价", "库存实洋", "库存码洋", "最近货源"]
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws["A1"] = "库存管理导出信息"
    ws["A1"].fill = FILL_NONE; ws["A1"].font = FONT_BW_TITLE; ws["A1"].alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 28
    for ci, h in enumerate(headers, 1):
        ws.cell(2, ci, h)
    style_bw_header_row(ws, 2, len(headers), height=24)

    hdr_row = [norm_str(src_ws_v.cell(2, c).value) for c in range(1, min(20, src_ws_v.max_column + 1))]
    cmap = {v: i + 1 for i, v in enumerate(hdr_row) if v}
    out_r = 3
    for r in range(3, src_ws_v.max_row + 1):
        name = norm_str(src_ws_v.cell(r, cmap.get("商品名称", 4)).value)
        if not name or _is_total_label(name):
            continue
        qty = parse_decimal(src_ws_v.cell(r, cmap.get("库存", 6)).value, Decimal("0")) or Decimal("0")
        price = parse_decimal(src_ws_v.cell(r, cmap.get("定价", 7)).value, Decimal("0")) or Decimal("0")
        cdisc = parse_percent(src_ws_v.cell(r, cmap.get("成本折扣", cmap.get("POS成本折扣", 8))).value)
        costp = parse_decimal(src_ws_v.cell(r, cmap.get("建议真实成本", cmap.get("成本价", 9))).value, Decimal("0")) or Decimal("0")

        ws.cell(out_r, 1, norm_str(src_ws_v.cell(r, cmap.get("商品唯一码", 1)).value))
        ws.cell(out_r, 2, norm_str(src_ws_v.cell(r, cmap.get("站点", 2)).value))
        ws.cell(out_r, 3, norm_str(src_ws_v.cell(r, cmap.get("库房", 3)).value))
        ws.cell(out_r, 4, name)
        bc_c = ws.cell(out_r, 5, norm_barcode(src_ws_v.cell(r, cmap.get("条形码", 5)).value))
        bc_c.number_format = FMT_TEXT
        ws.cell(out_r, 6, to_float(qty, 2)).number_format = FMT_QTY
        ws.cell(out_r, 7, to_float(price, 2)).number_format = FMT_MONEY
        ws.cell(out_r, 8, cdisc if cdisc is not None else 0).number_format = FMT_PCT
        ws.cell(out_r, 9, to_float(costp, 2)).number_format = FMT_MONEY
        ws.cell(out_r, 10, f"=ROUND(F{out_r}*I{out_r},2)").number_format = FMT_MONEY
        ws.cell(out_r, 11, f"=ROUND(F{out_r}*G{out_r},2)").number_format = FMT_MONEY
        ws.cell(out_r, 12, norm_str(src_ws_v.cell(r, cmap.get("最近货源", 15)).value) or None)
        for ci in range(1, len(headers) + 1):
            c = ws.cell(out_r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            c.alignment = ALIGN_RIGHT if ci in {6, 7, 8, 9, 10, 11} else ALIGN_LEFT
        out_r += 1

    tot_r = out_r
    ws.cell(tot_r, 4, "总计")
    ws.cell(tot_r, 6, f"=SUM(F3:F{tot_r-1})" if tot_r > 3 else 0)
    ws.cell(tot_r, 10, f"=SUM(J3:J{tot_r-1})" if tot_r > 3 else 0)
    ws.cell(tot_r, 11, f"=SUM(K3:K{tot_r-1})" if tot_r > 3 else 0)
    for ci in range(1, len(headers) + 1):
        c = ws.cell(tot_r, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        if ci in {6, 10, 11}:
            c.alignment = ALIGN_RIGHT; c.number_format = FMT_QTY if ci == 6 else FMT_MONEY
    ws.freeze_panes = "A3"
    apply_auto_column_widths(ws)
    configure_bw_print(ws, landscape=True)
    return tot_r


def run_stage2_finalize(job: dict[str, Any], policy: dict[str, Any]) -> dict[str, Any]:
    domain_rules = load_fandeng_rules()
    year, month = job["year"], job["month"]
    preparer, leader = job.get("preparer", "门店制表人"), job.get("leader", "门店负责人")
    out_dir = Path(job["output_dir"]).resolve()
    out_dir.mkdir(parents=True, exist_ok=True)
    inputs = job["inputs"]

    edited_path = Path(inputs["human_edited_workbook"])
    src_f = load_workbook(edited_path, data_only=False)
    src_v = load_workbook(edited_path, data_only=True)

    # Parse raw POS & Kingdee if available (for Kingdee sheets & self-growth diff learning!)
    pos_sales, sales_meta = parse_pos_sales(inputs.get("pos_sales", []), domain_rules) if inputs.get("pos_sales") else ([], {"raw_rows": 0, "unique_rows": 0})
    pos_books_raw, pos_cultural_raw = parse_pos_inventory(inputs.get("pos_inventory", []), domain_rules) if inputs.get("pos_inventory") else ([], [])
    pos_sold_names = {x["name"] for x in pos_sales}

    # Parse human-edited sales sheets
    parsed_sales: dict[str, dict[str, Any]] = {}
    for sh_name in ["收入明细-书籍", "饮品", "文创产品", "其他"]:
        if sh_name in src_f.sheetnames:
            parsed_sales[sh_name] = _parse_human_sales_sheet(src_f[sh_name], src_v[sh_name], sh_name)
            for rr in parsed_sales[sh_name]["main_rows"]:
                if rr["name"]:
                    pos_sold_names.add(rr["name"])
        else:
            parsed_sales[sh_name] = {"sheet": sh_name, "main_rows": [], "hosp_rows": [], "extra_blocks": [], "main_tot_r": None, "hosp_tot_r": None, "main_total_cost_val": Decimal("0")}

    kd_rows, kd_meta = parse_kingdee_procurement(inputs.get("kingdee_procurement", []), domain_rules, policy, pos_sold_names) if inputs.get("kingdee_procurement") else ([], {"total_rows": 0, "drink_rows": 0, "daily_rows": 0, "audited_inbound_amt": 0.0, "audited_return_amt": 0.0, "pending_rows": 0, "by_period_status": []})

    # Extract human-edited opening/inbound baseline from 数据库存汇总 & 会员预充值 from 收入汇总
    human_inv_baseline: dict[str, dict[str, Decimal]] = {}
    if "数据库存汇总" in src_v.sheetnames:
        ws_iv = src_v["数据库存汇总"]
        for r in range(3, ws_iv.max_row + 1):
            cat = norm_str(ws_iv.cell(r, 2).value)
            if not cat or _is_total_label(cat):
                continue
            human_inv_baseline[cat] = {
                "open_q": parse_decimal(ws_iv.cell(r, 3).value, Decimal("0")) or Decimal("0"),
                "open_a": parse_decimal(ws_iv.cell(r, 4).value, Decimal("0")) or Decimal("0"),
                "in_q": parse_decimal(ws_iv.cell(r, 5).value, Decimal("0")) or Decimal("0"),
                "in_a": parse_decimal(ws_iv.cell(r, 6).value, Decimal("0")) or Decimal("0"),
                "out_q": parse_decimal(ws_iv.cell(r, 7).value, Decimal("0")) or Decimal("0"),
                "out_a": parse_decimal(ws_iv.cell(r, 8).value, Decimal("0")) or Decimal("0"),
                "end_q": parse_decimal(ws_iv.cell(r, 9).value, Decimal("0")) or Decimal("0"),
                "end_a": parse_decimal(ws_iv.cell(r, 10).value, Decimal("0")) or Decimal("0"),
            }

    member_prepay = [Decimal("0")] * 5
    human_rev_totals: dict[str, float] = {}
    if "收入汇总" in src_v.sheetnames:
        ws_rv = src_v["收入汇总"]
        for r in range(4, ws_rv.max_row + 1):
            proj = norm_str(ws_rv.cell(r, 2).value)
            a_lbl = norm_str(ws_rv.cell(r, 1).value)
            if proj == "会员预充值":
                for idx in range(5):
                    member_prepay[idx] = parse_decimal(ws_rv.cell(r, 3 + idx).value, Decimal("0")) or Decimal("0")
            if _is_total_label(a_lbl):
                human_rev_totals = {
                    "member_card": to_float(parse_decimal(ws_rv.cell(r, 3).value, Decimal("0"))),
                    "cash": to_float(parse_decimal(ws_rv.cell(r, 4).value, Decimal("0"))),
                    "allinpay": to_float(parse_decimal(ws_rv.cell(r, 5).value, Decimal("0"))),
                    "aggregate": to_float(parse_decimal(ws_rv.cell(r, 6).value, Decimal("0"))),
                    "corporate": to_float(parse_decimal(ws_rv.cell(r, 7).value, Decimal("0"))),
                    "total_revenue": to_float(parse_decimal(ws_rv.cell(r, 8).value, Decimal("0"))),
                    "warehouse_cost": to_float(parse_decimal(ws_rv.cell(r, 9).value, Decimal("0"))),
                    "other_expense": to_float(parse_decimal(ws_rv.cell(r, 10).value, Decimal("0"))),
                    "gross_profit": to_float(parse_decimal(ws_rv.cell(r, 11).value, Decimal("0"))),
                }

    # Build clean finalized workbook
    wb = Workbook()
    ws_rev = wb.active
    ws_rev.title = "收入汇总"
    ws_rev.views.sheetView[0].showGridLines = True

    ws_inv = wb.create_sheet("数据库存汇总")
    ws_inv.views.sheetView[0].showGridLines = True

    # Write cost/inventory backing sheets first with exact original R1 titles
    daily_tot_r, daily_names, _ = (
        _copy_daily_or_drink_cost_sheet(wb, src_v["日耗明细汇总"], src_f["日耗明细汇总"], "日耗明细汇总", "存货收发存汇总表")
        if "日耗明细汇总" in src_v.sheetnames else (None, set(), False)
    )
    drink_cost_tot_r, _, drink_has_in_j = (
        _copy_daily_or_drink_cost_sheet(wb, src_v["饮品成本明细汇总"], src_f["饮品成本明细汇总"], "饮品成本明细汇总", "饮品成本明细汇总表")
        if "饮品成本明细汇总" in src_v.sheetnames else (None, set(), False)
    )
    beads_tot_r = _copy_beads_sheet(wb, src_v["拼豆库存明细"], src_f["拼豆库存明细"]) if "拼豆库存明细" in src_v.sheetnames else None

    # Build the 4 sales detail sheets cleanly
    bk_meta = _build_stage2_sales_sheet(wb, parsed_sales["收入明细-书籍"], year, month, preparer)
    dr_meta = _build_stage2_sales_sheet(wb, parsed_sales["饮品"], year, month, preparer, drink_cost_tot_row=drink_cost_tot_r)
    cu_meta = _build_stage2_sales_sheet(wb, parsed_sales["文创产品"], year, month, preparer)
    ot_meta = _build_stage2_sales_sheet(wb, parsed_sales["其他"], year, month, preparer, beads_inv_row=7 if beads_tot_r else None)

    # Book & Cultural inventory sheets
    pub_stats: dict[str, Counter[float]] = defaultdict(Counter)
    src_stats: dict[str, Counter[float]] = defaultdict(Counter)
    bk_inv_sh = next((s for s in ("书籍库存明细", "书籍库存明细(POS预清洗)") if s in src_v.sheetnames), None)
    if bk_inv_sh:
        _, pub_stats, src_stats = _copy_book_inventory_sheet(wb, src_v[bk_inv_sh])
    cu_inv_sh = next((s for s in ("文创库存明细", "文创库存明细(POS预清洗)") if s in src_v.sheetnames), None)
    if cu_inv_sh:
        _copy_cultural_inventory_sheet(wb, src_v[cu_inv_sh])

    # Determine resold daily items in 其他 (items present in both 其他 and 日耗明细汇总, e.g., '笔记本')
    resold_daily_items = [nm for nm in ot_meta["main_names"] if nm in daily_names]
    if not resold_daily_items and "笔记本" in ot_meta["main_names"]:
        resold_daily_items = ["笔记本"]

    # Populate 收入汇总 with exact original headers, 100% dynamic SUMIF/SUM live formulas, and B&W print style
    ws_rev.merge_cells("A1:L1")
    ws_rev["A1"] = f"书野{year}年{month}月收入成本汇总报表"
    ws_rev["A1"].fill = FILL_NONE; ws_rev["A1"].font = FONT_BW_TITLE; ws_rev["A1"].alignment = ALIGN_CENTER
    ws_rev.row_dimensions[1].height = 28

    ws_rev.merge_cells("A2:A3"); ws_rev["A2"] = "序号"
    ws_rev.merge_cells("B2:B3"); ws_rev["B2"] = "项目"
    ws_rev.merge_cells("C2:H2"); ws_rev["C2"] = "本月销售"
    ws_rev.merge_cells("I2:J2"); ws_rev["I2"] = "成本"
    ws_rev.merge_cells("K2:K3"); ws_rev["K2"] = "毛利"
    ws_rev.merge_cells("L2:L3"); ws_rev["L2"] = "备注"
    channels = domain_rules["payment_channels"]
    for idx, ch in enumerate(channels, 3):
        ws_rev.cell(3, idx, ch)
    ws_rev.cell(3, 8, "总金额"); ws_rev.cell(3, 9, "仓库领用"); ws_rev.cell(3, 10, "其他费用")
    style_bw_header_row(ws_rev, 2, 12, height=22)
    style_bw_header_row(ws_rev, 3, 12, height=22)

    rev_rows_cfg = [
        (4, 1, "书籍", bk_meta, "'收入明细-书籍'"),
        (5, 2, "饮品", dr_meta, "饮品"),
        (6, 3, "文创产品", cu_meta, "文创产品"),
        (7, 4, "其他", ot_meta, "其他"),
    ]
    for r, seq, label, meta, q_sh in rev_rows_cfg:
        ws_rev.cell(r, 1, seq)
        ws_rev.cell(r, 2, label)
        for ci in range(3, 8):
            cl = get_column_letter(ci)
            if meta["last_main_r"] >= 5:
                ws_rev.cell(r, ci, f"=SUMIF({q_sh}!$G$5:$G${meta['last_main_r']},{cl}$3,{q_sh}!$E$5:$E${meta['last_main_r']})")
            else:
                ws_rev.cell(r, ci, 0)
        ws_rev.cell(r, 8, f"=SUM(C{r}:G{r})")

        if label == "书籍":
            ws_rev.cell(r, 9, f"={q_sh}!I{meta['tot_r']}")
            ws_rev.cell(r, 10, 0)
            ws_rev.cell(r, 11, f"=H{r}-I{r}-J{r}")
        elif label == "饮品":
            ws_rev.cell(r, 9, f"={q_sh}!I{meta['tot_r']}")
            ws_rev.cell(r, 10, f"={q_sh}!I{meta['hosp_tot_r']}" if meta["hosp_tot_r"] else 0)
            ws_rev.cell(r, 11, f"=H{r}-I{r}")
        elif label == "文创产品":
            ws_rev.cell(r, 9, f"={q_sh}!I{meta['tot_r']}")
            ws_rev.cell(r, 10, 0)
            ws_rev.cell(r, 11, f"=H{r}-I{r}-J{r}")
        elif label == "其他":
            if resold_daily_items and meta["last_main_r"] >= 5:
                terms = [f'SUMIF(其他!$A$5:$A${meta["last_main_r"]},"{nm}",其他!$I$5:$I${meta["last_main_r"]})' for nm in resold_daily_items]
                ws_rev.cell(r, 10, "=" + "+".join(terms))
            else:
                ws_rev.cell(r, 10, 0)
            ws_rev.cell(r, 9, f"=其他!I{meta['tot_r']}-J{r}")
            ws_rev.cell(r, 11, f"=H{r}-I{r}-J{r}")
        ws_rev.cell(r, 12, None)

    # Row 8: 会员预充值
    ws_rev.cell(8, 1, 5); ws_rev.cell(8, 2, "会员预充值")
    for idx in range(5):
        ws_rev.cell(8, 3 + idx, to_float(member_prepay[idx], 2))
    ws_rev.cell(8, 8, "=SUM(C8:G8)")
    ws_rev.cell(8, 9, 0); ws_rev.cell(8, 10, 0); ws_rev.cell(8, 11, 0)
    ws_rev.cell(8, 12, None)

    # Row 9: 日用物耗
    ws_rev.cell(9, 1, 6); ws_rev.cell(9, 2, "日用物耗")
    ws_rev.cell(9, 10, f"=其他!I{ot_meta['hosp_tot_r']}" if ot_meta["hosp_tot_r"] else 0)
    ws_rev.cell(9, 9, "=数据库存汇总!H5-J9-J7" if daily_tot_r else 0)
    ws_rev.cell(9, 12, None)

    for r in range(4, 10):
        for ci in range(1, 13):
            c = ws_rev.cell(r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            if ci in {1, 2}:
                c.alignment = ALIGN_CENTER
            elif ci == 12:
                c.alignment = ALIGN_LEFT
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_MONEY

    # Row 10: 合计
    ws_rev.cell(10, 1, "合计")
    for ci in range(3, 9):
        cl = get_column_letter(ci)
        ws_rev.cell(10, ci, f"=SUM({cl}4:{cl}8)")
    ws_rev.cell(10, 9, "=SUM(I4:I9)")
    ws_rev.cell(10, 10, "=SUM(J4:J9)")
    ws_rev.cell(10, 11, "=SUM(K4:K8)")
    for ci in range(1, 13):
        c = ws_rev.cell(10, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        c.alignment = ALIGN_CENTER if ci in {1, 2} else (ALIGN_LEFT if ci == 12 else ALIGN_RIGHT)
        if 3 <= ci <= 11:
            c.number_format = FMT_MONEY
    ws_rev.cell(11, 1, f"事业部领导：{leader}").font = FONT_BW_SUBTITLE
    ws_rev.cell(11, 10, f"制表人：{preparer}").font = FONT_BW_SUBTITLE
    ws_rev.freeze_panes = "A4"
    apply_auto_column_widths(ws_rev)
    configure_bw_print(ws_rev, landscape=True)

    # Populate 数据库存汇总 with exact original headers (R1='书野{month}月进耗汇总', B2=None, A3:A6 merged) and B&W print style
    ws_inv.merge_cells("A1:J1")
    ws_inv["A1"] = f"书野{month}月进耗汇总"
    ws_inv["A1"].fill = FILL_NONE; ws_inv["A1"].font = FONT_BW_TITLE; ws_inv["A1"].alignment = ALIGN_CENTER
    ws_inv.row_dimensions[1].height = 28
    inv_hdr = ["单位", None, "期初数量", "期初金额", "本月入库数量", "入库金额", "本月出库数量", "出库金额", "期末数量", "期末金额"]
    for ci, h in enumerate(inv_hdr, 1):
        ws_inv.cell(2, ci, h)
    style_bw_header_row(ws_inv, 2, 10, height=24)

    def _b(cat: str, k: str) -> float:
        return to_float(human_inv_baseline.get(cat, {}).get(k, Decimal("0")), 3)

    # Row 3: 书籍
    ws_inv.merge_cells("A3:A7")
    ws_inv.cell(3, 1, "樊登书店"); ws_inv.cell(3, 2, "书籍")
    ws_inv.cell(3, 3, _b("书籍", "open_q")); ws_inv.cell(3, 4, _b("书籍", "open_a"))
    ws_inv.cell(3, 5, _b("书籍", "in_q")); ws_inv.cell(3, 6, _b("书籍", "in_a"))
    ws_inv.cell(3, 7, f"='收入明细-书籍'!C{bk_meta['tot_r']}")
    ws_inv.cell(3, 8, f"='收入明细-书籍'!I{bk_meta['tot_r']}")
    # Row 4: 文创产品
    ws_inv.cell(4, 2, "文创产品")
    ws_inv.cell(4, 3, _b("文创产品", "open_q")); ws_inv.cell(4, 4, _b("文创产品", "open_a"))
    ws_inv.cell(4, 5, _b("文创产品", "in_q")); ws_inv.cell(4, 6, _b("文创产品", "in_a"))
    ws_inv.cell(4, 7, f"=文创产品!C{cu_meta['tot_r']}")
    ws_inv.cell(4, 8, f"=文创产品!I{cu_meta['tot_r']}")
    # Row 5: 日用物耗
    ws_inv.cell(5, 2, "日用物耗")
    if daily_tot_r:
        ws_inv.cell(5, 3, f"=日耗明细汇总!G{daily_tot_r}"); ws_inv.cell(5, 4, f"=日耗明细汇总!I{daily_tot_r}")
        ws_inv.cell(5, 5, f"=日耗明细汇总!J{daily_tot_r}"); ws_inv.cell(5, 6, f"=日耗明细汇总!L{daily_tot_r}")
        ws_inv.cell(5, 7, f"=日耗明细汇总!M{daily_tot_r}"); ws_inv.cell(5, 8, f"=日耗明细汇总!O{daily_tot_r}")
    else:
        for ci in range(3, 9):
            ws_inv.cell(5, ci, 0)
    # Row 6: 饮品耗用
    ws_inv.cell(6, 2, "饮品耗用")
    if drink_cost_tot_r:
        if not drink_has_in_j and _b("饮品耗用", "open_q") == 0:
            ws_inv.cell(6, 3, 0); ws_inv.cell(6, 4, 0)
            ws_inv.cell(6, 5, f"=饮品成本明细汇总!G{drink_cost_tot_r}+饮品成本明细汇总!J{drink_cost_tot_r}")
            ws_inv.cell(6, 6, f"=饮品成本明细汇总!I{drink_cost_tot_r}+饮品成本明细汇总!L{drink_cost_tot_r}")
        else:
            ws_inv.cell(6, 3, f"=饮品成本明细汇总!G{drink_cost_tot_r}"); ws_inv.cell(6, 4, f"=饮品成本明细汇总!I{drink_cost_tot_r}")
            ws_inv.cell(6, 5, f"=饮品成本明细汇总!J{drink_cost_tot_r}"); ws_inv.cell(6, 6, f"=饮品成本明细汇总!L{drink_cost_tot_r}")
        ws_inv.cell(6, 7, f"=饮品成本明细汇总!M{drink_cost_tot_r}"); ws_inv.cell(6, 8, f"=饮品成本明细汇总!O{drink_cost_tot_r}")
    else:
        for ci in range(3, 9):
            ws_inv.cell(6, ci, 0)
    # Row 7: 拼豆
    ws_inv.cell(7, 2, "拼豆")
    if beads_tot_r:
        ws_inv.cell(7, 3, f"=拼豆库存明细!G{beads_tot_r}"); ws_inv.cell(7, 4, f"=拼豆库存明细!I{beads_tot_r}")
        ws_inv.cell(7, 5, f"=拼豆库存明细!H3+拼豆库存明细!J{beads_tot_r}")
        ws_inv.cell(7, 6, f"=拼豆库存明细!F3+拼豆库存明细!L{beads_tot_r}")
        ws_inv.cell(7, 7, f"=拼豆库存明细!I3+拼豆库存明细!M{beads_tot_r}")
        ws_inv.cell(7, 8, f"=拼豆库存明细!J3+拼豆库存明细!O{beads_tot_r}")
    else:
        for ci in range(3, 9):
            ws_inv.cell(7, ci, 0)

    for r in range(3, 8):
        ws_inv.cell(r, 9, f"=C{r}+E{r}-G{r}")
        ws_inv.cell(r, 10, f"=D{r}+F{r}-H{r}")
        for ci in range(1, 11):
            c = ws_inv.cell(r, ci)
            c.font = FONT_BW_BODY; c.border = BORDER_BW; c.fill = FILL_NONE
            if ci in {1, 2}:
                c.alignment = ALIGN_CENTER
            else:
                c.alignment = ALIGN_RIGHT
                c.number_format = FMT_QTY if ci in {3, 5, 7, 9} else FMT_MONEY

    ws_inv.cell(8, 1, "合计"); ws_inv.cell(8, 2, "合计")
    for ci in range(3, 11):
        cl = get_column_letter(ci)
        ws_inv.cell(8, ci, f"=SUM({cl}3:{cl}7)")
    for ci in range(1, 11):
        c = ws_inv.cell(8, ci)
        c.fill = FILL_NONE; c.font = FONT_BW_BOLD; c.border = BORDER_BW_TOTAL
        c.alignment = ALIGN_CENTER if ci in {1, 2} else ALIGN_RIGHT
        if ci >= 3:
            c.number_format = FMT_QTY if ci in {3, 5, 7, 9} else FMT_MONEY
    ws_inv.cell(9, 9, f"制表人:{preparer}").font = FONT_BW_SUBTITLE
    ws_inv.freeze_panes = "A3"
    apply_auto_column_widths(ws_inv)
    configure_bw_print(ws_inv, landscape=True)

    # Append 4 live-formula Kingdee two-layer traceability sheets in matching B&W print style
    if kd_rows:
        write_kingdee_sheets(wb, kd_rows, year, month, bw_mode=True)

    # Strictly preserve the exact 11 original sheet order, followed by the 4 Kingdee sheets at the end
    desired_order = [
        "收入汇总", "收入明细-书籍", "饮品", "文创产品", "其他",
        "文创库存明细", "书籍库存明细", "拼豆库存明细", "日耗明细汇总", "数据库存汇总", "饮品成本明细汇总",
        "金蝶审核与期间汇总", "日耗按售卖细分", "金蝶采购-饮品", "金蝶采购-日耗",
    ]
    ordered = [s for name in desired_order for s in wb._sheets if s.title == name]
    remaining = [s for s in wb._sheets if s.title not in desired_order]
    wb._sheets = ordered + remaining

    src_f.close()
    src_v.close()

    fin_path = out_dir / f"樊登书店_{year}年{month}月收入与进耗存发财务.xlsx"
    wb.save(fin_path)
    audit = audit_workbook(fin_path)

    # -----------------------------------------------------------------------
    # Self-Growth Diff Learning Engine -> asc-rules-proposal.json
    # -----------------------------------------------------------------------
    pos_unit_cost_by_name: dict[str, tuple[str, float]] = {}
    for rec in pos_sales:
        pos_unit_cost_by_name[rec["name"]] = (rec["barcode"], to_float(rec["unit_cost"], 4))
    for it in pos_cultural_raw + pos_books_raw:
        pos_unit_cost_by_name.setdefault(it["name"], (it["barcode"], to_float(it["cost_price"], 4)))

    learned_sku_costs: dict[str, float] = {}
    sku_diff_records: list[dict[str, Any]] = []
    for sh_name in ("文创产品", "收入明细-书籍"):
        for row in parsed_sales[sh_name]["main_rows"]:
            nm = row["name"]
            hc = row["unit_cost"]
            if not nm or hc is None or hc <= 0:
                continue
            hc_f = to_float(hc, 4)
            if nm in pos_unit_cost_by_name:
                bc, pc_f = pos_unit_cost_by_name[nm]
                if abs(hc_f - pc_f) > 0.005:
                    key = bc if bc else nm
                    learned_sku_costs[key] = hc_f
                    sku_diff_records.append({
                        "sheet": sh_name,
                        "name": nm,
                        "barcode": bc,
                        "pos_cost": pc_f,
                        "human_cost": hc_f,
                        "delta": round(hc_f - pc_f, 4),
                    })

    # Extract high-confidence publisher & source book discounts (count >= 5 and mode share >= 60%)
    learned_pub_disc: dict[str, float] = {}
    for pub, cnt in sorted(pub_stats.items()):
        total = sum(cnt.values())
        if total >= 5:
            mode_d, mode_n = cnt.most_common(1)[0]
            if mode_n / total >= 0.60 and policy["bookDiscountByPublisher"].get(pub) != mode_d:
                learned_pub_disc[pub] = mode_d

    learned_src_disc: dict[str, float] = {}
    for src, cnt in sorted(src_stats.items()):
        total = sum(cnt.values())
        if total >= 5:
            mode_d, mode_n = cnt.most_common(1)[0]
            if mode_n / total >= 0.50 and policy["bookDiscountBySource"].get(src) != mode_d:
                learned_src_disc[src] = mode_d

    proposal_rule: dict[str, Any] = {}
    if learned_sku_costs:
        proposal_rule["skuCostOverrides"] = learned_sku_costs
    if learned_pub_disc:
        proposal_rule["bookDiscountByPublisher"] = learned_pub_disc
    if learned_src_disc:
        proposal_rule["bookDiscountBySource"] = learned_src_disc

    rule_id = f"fandeng-{year}{month:02d}-hitl-learned"
    proposal_payload = {
        "suite": "fandeng-bookstore-psi",
        "rule_id": rule_id,
        "generated_from": edited_path.name,
        "rules_patch": {rule_id: proposal_rule} if proposal_rule else {},
        "sku_cost_diffs": sku_diff_records,
        "how_to_apply": (
            f"核对无误后可将 rules_patch 合并并执行 ASC 规则演进，使下月 Stage 1 自动回填已纠偏成本与采购折扣。"
        ),
    }
    # Validate proposed rule strictly against our own ASC policy validator!
    if proposal_payload["rules_patch"]:
        resolve_fandeng_policy(proposal_payload["rules_patch"])

    prop_path = out_dir / "asc-rules-proposal.json"
    prop_path.write_text(json.dumps(proposal_payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    # Stage 2 reconciliation report
    md_lines = [
        f"# 樊登书店（书野）{year}年{month}月 阶段2 二次加工事实核对报告",
        "",
        f"- **定稿发财务工作簿**：`{fin_path.name}`（{audit['sheet_count']} 张工作表，**{audit['total_formulas']} 条活公式**，**{audit['error_count']} 处公式错误**）",
        f"- **人工修改源表**：`{edited_path.name}`",
        f"- **自增长演进提案**：`{prop_path.name}`（自动捕获 {len(learned_sku_costs)} 个 SKU 成本纠偏、{len(learned_pub_disc)} 个出版社折扣规律、{len(learned_src_disc)} 个货源折扣规律）",
        "",
        "## 一、活公式升级与结构纠偏摘要",
        "1. **《收入汇总》全面升级为动态 `SUMIF` 活公式**：原手工表采用逐个单元格点选相加（如 `=SUM(文创产品!E20,E19,E15,...)` 与 `='收入明细-书籍'!E16-'收入明细-书籍'!E11`），增删行极易漏算；现已全部升级为按 `收款方式` 自动汇总的 `=SUMIF($G$5:$G$N, C$3, $E$5:$E$N)`，并动态按品名 `SUMIF` 扣减已售出日耗品（如 `笔记本`）。",
        "2. **《数据库存汇总》升级为区间 `SUM` 活公式**：`合计` 行全部改用 `=SUM(C3:C7)` 区间公式，并补齐《拼豆库存明细》第 9 行（`格利特烫布`）缺失的期末结存公式。",
        "3. **剔除源表冗余结构**：移除原表空白 `Sheet2` 及 `收入明细-书籍` 底部重复表头，将 `日耗明细汇总` 中的文本 `'0'` 统一清洗为数值 `0`。",
        "4. **整合 4 张金蝶采购两层分类活公式页**：新增《金蝶审核与期间汇总》《日耗按售卖细分》《金蝶采购-饮品》《金蝶采购-日耗》，实现已审核/待审核与退货冲减透明隔离。",
        "",
    ]
    if human_rev_totals:
        md_lines += [
            "## 二、人工改后基线关键指标锁定（待 LibreOffice 重算校验）",
            "",
            "| 指标 | 人工修改后基线金额（元） | 说明 |",
            "|---|---:|---|",
            f"| 会员卡支付 | {human_rev_totals['member_card']:,.2f} | 动态 `SUMIF` 汇总 |",
            f"| 现金 | {human_rev_totals['cash']:,.2f} | 动态 `SUMIF` 汇总 |",
            f"| 通联支付 | {human_rev_totals['allinpay']:,.2f} | 动态 `SUMIF` 汇总 |",
            f"| 聚合支付 | {human_rev_totals['aggregate']:,.2f} | 含会员预充值 |",
            f"| 对公转账 | {human_rev_totals['corporate']:,.2f} | 含拆分收款行 |",
            f"| **总销售金额** | **{human_rev_totals['total_revenue']:,.2f}** | `=SUM(C10:G10)` |",
            f"| **仓库领用总成本** | **{human_rev_totals['warehouse_cost']:,.2f}** | 含日用物耗净领用 |",
            f"| **其他费用** | **{human_rev_totals['other_expense']:,.2f}** | 饮品招待费 + 笔记本 + 书签招待费 |",
            f"| **商品综合毛利** | **{human_rev_totals['gross_profit']:,.2f}** | 严格延续门店毛利口径 |",
            "",
        ]
    if sku_diff_records:
        md_lines += [
            "## 三、自动比对 POS 与人工改后表捕获的错价纠偏（已沉淀入 `asc-rules-proposal.json`）",
            "",
            "| 所属表 | 商品名称 | 条形码 | POS原成本 | 人工纠偏成本 | 差额 |",
            "|---|---|---|---:|---:|---:|",
        ]
        seen_diff = set()
        for d in sku_diff_records:
            dk = (d["name"], d["barcode"], d["human_cost"])
            if dk in seen_diff:
                continue
            seen_diff.add(dk)
            md_lines.append(f"| {d['sheet']} | {d['name']} | `{d['barcode']}` | {d['pos_cost']:.2f} | **{d['human_cost']:.2f}** | {d['delta']:+.2f} |")
        md_lines.append("")

    if kd_meta["total_rows"]:
        md_lines += [
            "## 四、金蝶采购入库单两层分类统计",
            f"- 共解析 **{kd_meta['total_rows']}** 行（一层：**饮品 {kd_meta['drink_rows']} 行** / **日耗 {kd_meta['daily_rows']} 行**）。",
            f"- 已审核采购入库 **{kd_meta['audited_inbound_amt']:,.2f}** 元，已审核退货冲减 **{kd_meta['audited_return_amt']:,.2f}** 元，已提交（待审核）**{kd_meta['pending_rows']}** 行已单独标示不混入已审净额。",
            "",
        ]

    rep_path = out_dir / f"樊登书店_{year}年{month}月阶段2二次加工事实核对报告.md"
    rep_path.write_text("\n".join(md_lines) + "\n", encoding="utf-8")

    return {
        "version": 1,
        "store": "fandeng",
        "stage": "stage2-finalize",
        "year": year,
        "month": month,
        "summary": {
            "human_baseline_totals": human_rev_totals,
            "kingdee": kd_meta,
            "learned_sku_cost_count": len(learned_sku_costs),
            "learned_publisher_discount_count": len(learned_pub_disc),
            "learned_source_discount_count": len(learned_src_disc),
            "resold_daily_items": resold_daily_items,
            "workbook_formulas": audit["total_formulas"],
            "workbook_errors": audit["error_count"],
        },
        "artifacts": [
            {"role": "finance_workbook", "path": str(fin_path), "sha256": sha256_file(fin_path)},
            {"role": "stage2_reconciliation_report", "path": str(rep_path), "sha256": sha256_file(rep_path)},
            {"role": "asc_rules_proposal", "path": str(prop_path), "sha256": sha256_file(prop_path)},
        ],
    }


def run_job(job: dict[str, Any], rules: dict[str, Any] | None = None) -> dict[str, Any]:
    policy = validate_job(job, rules)
    if job["stage"] == "stage1-draft":
        return run_stage1_draft(job, policy)
    return run_stage2_finalize(job, policy)


def verify_manifest(manifest: dict[str, Any]) -> dict[str, Any]:
    artifacts = manifest.get("artifacts", [])
    if not artifacts:
        raise ValueError("No artifacts in Fan Deng manifest")
    stage = manifest.get("stage")
    checked = []
    for art in artifacts:
        p = Path(art["path"])
        if not p.is_file() or sha256_file(p) != art["sha256"]:
            raise ValueError(f"Artifact missing or SHA-256 mismatch: {p.name}")
        if p.suffix.lower() == ".xlsx":
            aud = audit_workbook(p)
            if aud["error_count"] > 0:
                raise ValueError(f"Workbook errors in {p.name}: {aud['errors'][:3]}")
            sheet_names = {s["sheet"] for s in aud["sheets"]}
            if art["role"] == "stage1_draft_workbook":
                req = {"人工复核指南与疑似错项", "收入汇总", "收入明细-书籍", "饮品", "文创产品", "其他"}
                if not (req <= sheet_names):
                    raise ValueError(f"Missing required Stage 1 sheets: {req - sheet_names}")
            elif art["role"] == "finance_workbook":
                req = {"收入汇总", "数据库存汇总", "收入明细-书籍", "饮品", "文创产品", "其他"}
                if not (req <= sheet_names):
                    raise ValueError(f"Missing required Stage 2 sheets: {req - sheet_names}")
            checked.append({"file": p.name, "formulas": aud["total_formulas"], "errors": aud["error_count"]})
        elif art["role"] == "asc_rules_proposal":
            prop = json.loads(p.read_text(encoding="utf-8"))
            if prop.get("rules_patch"):
                resolve_fandeng_policy(prop["rules_patch"])
            checked.append({"file": p.name, "rules_valid": True})
    return {"ok": True, "store": "fandeng", "stage": stage, "checked": checked}


# ---------------------------------------------------------------------------
# Synthetic end-to-end self-test (Stage 1 -> Human Edit -> Stage 2 -> Self-Growth)
# ---------------------------------------------------------------------------

def _xlsx_bytes(sheets: dict[str, list[list[Any]]]) -> bytes:
    wb = Workbook()
    first = True
    for sn, rows in sheets.items():
        ws = wb.active if first else wb.create_sheet(sn)
        ws.title = sn
        first = False
        for row in rows:
            ws.append(row)
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()


def run_selftest(rules: dict[str, Any] | None = None) -> list[str]:
    checks: list[str] = []

    # 1. Policy schema & conflict guards
    resolve_fandeng_policy(rules or {})
    merged = resolve_fandeng_policy({
        "r1": {"skuCostOverrides": {"6976571203956": 16.45}},
        "r2": {"kingdeePrimaryOverrides": {"D010100143": "日耗"}, "dailySubcategoryOverrides": {"D060200573": "拼豆与手作"}},
    })
    assert merged["skuCostOverrides"]["6976571203956"] == 16.45
    assert merged["kingdeePrimaryOverrides"]["D010100143"] == "日耗"
    for bad in (
        {"a": {"unknownKey": 1}},
        {"a": {"skuCostOverrides": {"6976571203956": 16.45}}, "b": {"skuCostOverrides": {"6976571203956": 17.94}}},
        {"a": {"kingdeePrimaryOverrides": {"B010200117": "饮品"}}, "b": {"kingdeePrimaryOverrides": {"B010200117": "日耗"}}},
        {"a": {"bookDiscountByPublisher": {"中信": 1.5}}},
    ):
        try:
            resolve_fandeng_policy(bad)
        except ValueError:
            pass
        else:
            raise AssertionError(f"Expected ValueError for invalid/conflicting rules: {bad}")
    checks.append("fandeng-rules-schema-and-conflict-guards")

    # 2. Excel-over-PDF dedup (including numeric-prefix PDF)
    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        f1 = root / "11月书野收入明细报表5.xlsx"
        f2 = root / "1797041122128_11月书野收入明细报表5.pdf"
        f1.write_bytes(b"x"); f2.write_bytes(b"y")
        kept, skipped = deduplicate_excel_over_pdf([f1, f2], True)
        assert kept == [f1] and len(skipped) == 1
        checks.append("fandeng-excel-over-pdf-dedup")

        # 3. Stage 1: raw POS (with dupe + 100% cost anomaly) + Kingdee two-layer -> Draft
        in_dir = root / "in"
        s1_dir = root / "s1"
        s2_dir = root / "s2"
        in_dir.mkdir()

        pos_sales_p = in_dir / "11.23销售统计(1).xlsx"
        pos_sales_p.write_bytes(_xlsx_bytes({
            "SheetJS": [
                ["零售统计-单据明细导出信息"],
                ["商品唯一码", "出库", "零售单号", "零售批号", "商品名称", "条形码", "定价", "站点", "台号", "收银员", "零售定价", "折扣", "数量", "实洋", "码洋", "成本", "成本折扣", "毛利"],
                [2255, "已出库", "LS001", "PH01", "小熊虫A5手账本日常款", "6976571203956", 29.9, "永联店", "01", "101", 29.9, "100%", 1, 29.9, 29.9, 17.94, "60%", 11.96],
                [4490, "已出库", "LS002", "PH01", "短款手机挂绳", "111112", 30.0, "永联店", "01", "101", 30.0, "100%", 1, 30.0, 30.0, 30.0, "100%", 0.0],
                [2531, "已出库", "LS003", "PH01", "活着：纪念版", "9787530225158", 69.0, "永联店", "01", "101", 69.0, "80%", 1, 55.2, 69.0, 41.4, "60%", 13.8],
                [4327, "已出库", "LS004", "PH01", "美式咖啡", "99999902", 18.0, "永联店", "01", "101", 18.0, "100%", 2, 36.0, 36.0, 19.8, "55%", 16.2],
                [4429, "已出库", "LS005", "PH01", "工作日拼豆活动", "99999970", 9.9, "永联店", "01", "101", 9.9, "100%", 2, 19.8, 19.8, 19.8, "100%", 0.0],
            ],
            "Sheet1": [
                ["开票"],
                [4327, "已出库", "LS004", "PH01", "美式咖啡", "99999902", 18.0, "永联店", "01", "101", 18.0, "100%", 2, 36.0, 36.0, 19.8, "55%", 16.2],
            ],
        }))

        pos_inv_p = in_dir / "11.23文创书籍入库(1).xlsx"
        pos_inv_p.write_bytes(_xlsx_bytes({
            "SheetJS": [
                ["库存管理导出信息"],
                ["商品唯一码", "站点", "库房", "商品名称", "条形码", "库存", "定价", "成本折扣", "成本价", "库存实洋", "库存码洋", "分类", "出版社", "单位", "最近货源", "作者"],
                [4490, "永联店", "永联店", "短款手机挂绳", "111112", 10, 30, "100%", 30, 300, 300, "", "无版别", "", "河小豚", ""],
                [4492, "永联店", "永联店", "定制文创笔", "1111114", 5, 15, "0%", 0, 0, 75, "", "无版别", "", "河小豚", ""],
                [2405, "永联店", "永联店", "活着：纪念版", "9787530225158", 2, 69, "100%", 69, 138, 138, "", "人民文学", "", "上海樊登书店", "余华"],
            ]
        }))

        kd_p = in_dir / "导出列表_采购入库单_test.xlsx"
        kd_hdr = [""] * 36
        for idx, h in [(0, "序号"), (2, "单据编号"), (3, "业务日期"), (4, "单据状态"), (5, "记账日期"), (7, "单据类型"), (9, "库存事务"), (10, "供货供应商"), (14, "物料编码"), (15, "物料名称"), (16, "规格型号"), (18, "计量单位"), (19, "数量"), (23, "批号"), (33, "金额"), (34, "价税合计"), (35, "实际含税单价")]:
            kd_hdr[idx] = h
        def _kd_row(seq, doc, bdt, st, tx, code, nm, spec, qty, up, amt):
            r = [None] * 36
            r[0], r[2], r[3], r[4], r[5], r[7], r[9], r[10] = seq, doc, bdt, st, bdt, "标准采购入库单", tx, "测试供应商"
            r[14], r[15], r[16], r[18], r[19], r[23], r[33], r[34], r[35] = code, nm, spec, "套", qty, "B01", amt, amt, up
            return r
        kd_p.write_bytes(_xlsx_bytes({
            "列表数据": [
                kd_hdr,
                _kd_row(1, "CGRK-01", "2026-11-10", "已审核", "普通采购入库", "B010200124", "咖啡豆", "454g", 5, 69.19, 345.95),
                _kd_row(2, "CGRK-02", "2026-11-12", "已审核", "普通采购入库", "D060200573", "拼豆烫布", "拼豆专用", 10, 10.0, 100.0),
                _kd_row(3, "CGRK-03", "2026-11-15", "已审核", "普通采购入库", "D030100017", "垃圾袋", "60*80", 6, 20.0, 120.0),
                _kd_row(4, "CGRK-04", "2026-11-20", "已提交", "普通采购退、补、换货", "D030100017", "垃圾袋", "60*80", 2, 20.0, 40.0),
            ]
        }))

        s1_job = {
            "version": 1, "store": "fandeng", "stage": "stage1-draft", "year": 2026, "month": 11,
            "output_dir": str(s1_dir),
            "inputs": {"pos_sales": [str(pos_sales_p)], "pos_inventory": [str(pos_inv_p)], "kingdee_procurement": [str(kd_p)], "human_edited_workbook": None},
            "input_hashes": {str(p): sha256_file(p) for p in (pos_sales_p, pos_inv_p, kd_p)},
        }
        s1_res = run_job(s1_job, rules or {})
        verify_manifest(s1_res)
        assert s1_res["summary"]["pos_sales"]["dedup_skipped"] == 1
        assert s1_res["summary"]["kingdee"]["drink_rows"] == 1 and s1_res["summary"]["kingdee"]["daily_rows"] == 3
        assert s1_res["summary"]["anomalies_count"] >= 3
        checks.append("fandeng-stage1-pos-kingdee-two-layer-and-anomaly-flagging")

        # 4. Stage 2: simulate human editing cost (17.94 -> 16.45) & payment channels -> finalize + self-growth proposal!
        human_p = in_dir / "11月书野收入明细报表_人工改后.xlsx"
        human_p.write_bytes(_xlsx_bytes({
            "收入汇总": [
                ["汇总"], ["序号", "项目", "本月销售"], [None, None, "会员卡支付", "现金", "通联支付", "聚合支付", "对公转账", "总金额", "仓库领用", "其他费用", "毛利"],
                [1, "书籍", 0, 0, 55.2, 0, 0, 55.2, 41.4, 0, 13.8],
                [5, "会员预充值", 0, 0, 0, 200, 0, 200, 0, 0, 0],
                ["合计", None, 0, 0, 85.1, 200, 36.0, 321.1, 57.85, 0, 27.25],
            ],
            "收入明细-书籍": [
                ["明细"], ["产品名称"], [None], [None, None, "数量", "单价", "总营业额", "现金券", "收款方式", "商品成本", "总成本", "毛利"],
                ["活着：纪念版", "本", 1, 69.0, 55.2, None, "通联支付", 41.4, 41.4, 13.8],
                ["合计", None, 1, 69.0, 55.2, 0, None, 41.4, 41.4, 13.8],
            ],
            "饮品": [
                ["明细"], ["产品名称"], [None], [None, None, "数量", "单价", "总营业额", "现金券", "收款方式", "商品成本", "总成本", "毛利"],
                ["美式咖啡", "杯", 2, 18.0, 36.0, None, "对公转账", None, 19.8, None, "测试抬头"],
                ["合计", None, 2, 18.0, 36.0, 0, None, None, 19.8, 16.2],
            ],
            "文创产品": [
                ["明细"], ["产品名称"], [None], [None, None, "数量", "单价", "总营业额", "现金券", "收款方式", "商品成本", "总成本", "毛利"],
                ["小熊虫A5手账本日常款", "本", 1, 29.9, 29.9, None, "通联支付", 16.45, 16.45, 13.45],
                ["合计", None, 1, 29.9, 29.9, 0, None, 16.45, 16.45, 13.45],
            ],
            "其他": [
                ["明细"], ["产品名称"], [None], [None, None, "数量", "单价", "总营业额", "现金券", "收款方式", "商品成本", "总成本", "毛利"],
                ["工作日拼豆活动", "位", 2, 9.9, 19.8, None, "会员卡支付", None, 10.0, None],
                ["合计", None, 2, 9.9, 19.8, 0, None, None, 10.0, 9.8],
            ],
            "数据库存汇总": [
                ["汇总"], ["单位", "大类", "期初数量", "期初金额", "本月入库数量", "入库金额", "本月出库数量", "出库金额", "期末数量", "期末金额"],
                ["樊登书店", "书籍", 10, 400, 2, 80, 1, 41.4, 11, 438.6],
                [None, "文创产品", 5, 100, 0, 0, 1, 16.45, 4, 83.55],
            ],
            "日耗明细汇总": [
                ["汇总"], ["物料"], [None],
                ["垃圾袋", "D030100017", "60*80", "B01", "卷", "人民币", 0, 20, 0, 6, 20, 120, 6, 20, 120, 0, 20, 0],
                [None, None, "合计"],
            ],
            "饮品成本明细汇总": [
                ["汇总"], ["物料"], [None],
                ["咖啡豆", "B010200124", "454g", "B01", "袋", "人民币", 1, 19.8, 19.8, 0, 19.8, 0, 1, 19.8, 19.8, 0, 19.8, 0],
                [None, None, "合计"],
            ],
            "拼豆库存明细": [
                ["物料"], [None],
                ["拼豆", None, "斤", 2, 10, 20, 5, 4, 2, 10, 2, 10],
                [], [], [], ["物料"], [None],
                ["格利特烫布", None, None, None, "套", "人民币", 0, 0, 0, 1, 10, 10, 1, 10, 10, 0, 10, 0],
                ["合计"],
            ],
        }))

        s2_job = {
            "version": 1, "store": "fandeng", "stage": "stage2-finalize", "year": 2026, "month": 11,
            "output_dir": str(s2_dir),
            "inputs": {
                "pos_sales": [str(pos_sales_p)], "pos_inventory": [str(pos_inv_p)],
                "kingdee_procurement": [str(kd_p)], "human_edited_workbook": str(human_p),
            },
            "input_hashes": {str(p): sha256_file(p) for p in (pos_sales_p, pos_inv_p, kd_p, human_p)},
        }
        s2_res = run_job(s2_job, rules or {})
        verify_manifest(s2_res)
        # Verify dynamic SUMIF formula, exact original headers, sheet order, and minimalist B&W print style!
        fin_p = next(Path(a["path"]) for a in s2_res["artifacts"] if a["role"] == "finance_workbook")
        wb_chk = load_workbook(fin_p, data_only=False)
        assert "SUMIF(" in str(wb_chk["收入汇总"]["E4"].value)
        assert "SUMIF(" in str(wb_chk["收入汇总"]["E6"].value)
        assert wb_chk["拼豆库存明细"]["P9"].value == "=G9+J9-M9"
        # Check #5 assertions: exact original headers, exact sheet order (original first, Kingdee last), and B&W style
        assert wb_chk["收入汇总"]["A1"].value == "书野2026年11月收入成本汇总报表"
        assert wb_chk["收入汇总"]["A2"].fill.fill_type is None
        assert wb_chk["收入明细-书籍"]["A1"].value == "书野2026年11月商品收入明细"
        assert wb_chk["收入明细-书籍"]["H3"].value == "仓库物资领用"
        assert wb_chk["饮品"]["A1"].value == "书野2026年11月商品收入明细"
        assert wb_chk["饮品"]["H3"].value is None
        assert wb_chk["拼豆库存明细"]["G1"].value == "成本"
        assert wb_chk["日耗明细汇总"]["A1"].value == "存货收发存汇总表"
        assert wb_chk["数据库存汇总"]["A1"].value == "书野11月进耗汇总"
        assert wb_chk["数据库存汇总"]["B2"].value is None
        assert wb_chk["饮品成本明细汇总"]["A1"].value == "饮品成本明细汇总表"
        assert wb_chk.sheetnames[:5] == ["收入汇总", "收入明细-书籍", "饮品", "文创产品", "其他"]
        assert wb_chk.sheetnames[-4:] == ["金蝶审核与期间汇总", "日耗按售卖细分", "金蝶采购-饮品", "金蝶采购-日耗"]
        wb_chk.close()
        # Verify self-growth proposal learned 小熊虫A5手账本日常款 17.94 -> 16.45 and closes the loop!
        prop_p = next(Path(a["path"]) for a in s2_res["artifacts"] if a["role"] == "asc_rules_proposal")
        prop = json.loads(prop_p.read_text(encoding="utf-8"))
        patch = prop["rules_patch"]
        assert patch and next(iter(patch.values()))["skuCostOverrides"].get("6976571203956") == 16.45
        # Re-run Stage 1 with learned rules -> verify 小熊虫 cost is auto-applied AND Stage 1 headers match original A:L!
        s1_learned_job = {**s1_job, "output_dir": str(root / "s1_learned")}
        s1_learned = run_job(s1_learned_job, {**(rules or {}), **patch})
        wb_l = load_workbook(next(Path(a["path"]) for a in s1_learned["artifacts"] if a["role"] == "stage1_draft_workbook"), data_only=False)
        assert wb_l["文创产品"]["A1"].value == "书野2026年11月商品收入明细"
        assert wb_l["文创产品"]["H3"].value == "仓库物资领用"
        assert wb_l["饮品"]["H3"].value is None
        assert wb_l["文创产品"]["H5"].value == 16.45 or wb_l["文创产品"]["H6"].value == 16.45
        wb_l.close()
        checks.append("fandeng-stage2-hitl-sumif-upgrade-and-self-growth-proposal")
        checks.append("fandeng-original-headers-sheet-order-and-bw-print-style")

    return checks


def main() -> None:
    parser = argparse.ArgumentParser(description="Fan Deng Bookstore (Shuye) Two-Stage HITL & Self-Growing PSI Engine")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prepare")
    p.add_argument("--stage", choices=["stage1-draft", "stage2-finalize"])
    p.add_argument("--year", required=True, type=int)
    p.add_argument("--month", required=True, type=int)
    p.add_argument("--input-dir", required=True)
    p.add_argument("--output-dir", required=True)
    p.add_argument("--job", required=True)
    p.add_argument("--edited-workbook")
    p.add_argument("--prior-finance")
    p.add_argument("--stage1-draft")
    p.add_argument("--preparer")
    p.add_argument("--leader")
    for op in ("validate", "run", "verify", "test"):
        po = sub.add_parser(op)
        po.add_argument("payload", nargs="?")
        po.add_argument("--rules-json")
    args = parser.parse_args()
    if args.cmd == "prepare":
        emit(prepare_job(args))
        return
    rules = json.loads(args.rules_json) if getattr(args, "rules_json", None) else {}
    if args.cmd == "test":
        emit(run_selftest(rules))
        return
    raw = Path(args.payload).read_text(encoding="utf-8-sig") if args.payload else sys.stdin.read()
    payload = json.loads(raw)
    if args.cmd == "validate":
        validate_job(payload, rules)
        emit(payload)
    elif args.cmd == "run":
        emit(run_job(payload, rules))
    elif args.cmd == "verify":
        emit(verify_manifest(payload))


if __name__ == "__main__":
    main()
