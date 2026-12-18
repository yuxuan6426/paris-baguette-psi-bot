from __future__ import annotations

from collections import OrderedDict
from datetime import date
from decimal import Decimal
from io import BytesIO
from pathlib import Path
import re
from typing import Any
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

from psi_common import (
    ALIGN_CENTER,
    ALIGN_LEFT,
    ALIGN_RIGHT,
    BORDER_CELL,
    BORDER_TOTAL,
    FILL_HEADER,
    FILL_MANUAL,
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
    FONT_BOLD,
    FONT_BODY,
    FONT_HEADER,
    FONT_MANUAL,
    FONT_SUBHEADER,
    FONT_SUBTITLE,
    FONT_TITLE,
    FONT_WARN,
    apply_auto_column_widths,
    audit_workbook,
    canonical_code,
    code_match_key,
    default_period_bounds,
    load_category_rules,
    norm_str,
    parse_date,
    parse_decimal,
    q2,
    sha256_file,
    style_header_row,
    to_float,
)

TOTAL_LABELS = {"合计", "总计", "小计", "累计"}


def _decode_zip_name(raw_name: str, flag_bits: int) -> str:
    if flag_bits & 0x800:
        return raw_name
    for enc in ("gbk", "gb18030", "utf-8"):
        try:
            return raw_name.encode("cp437").decode(enc)
        except Exception:
            continue
    return raw_name


def _find_header_row(rows: list[tuple[Any, ...]], required_tokens: set[str], max_scan: int = 25) -> int | None:
    for idx, row in enumerate(rows[:max_scan]):
        cells = {norm_str(v) for v in row if norm_str(v)}
        if required_tokens <= cells:
            return idx
    return None


def _col_index(headers: list[str], *candidates: str) -> int | None:
    for cand in candidates:
        for i, h in enumerate(headers):
            if h == cand:
                return i
    for cand in candidates:
        for i, h in enumerate(headers):
            if cand in h:
                return i
    return None


def parse_order_sheet(ws, source_name: str, store: str) -> dict[str, Any]:
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return {"orders": [], "lines": [], "warnings": []}

    # Detect Molly scattered order format vs Paris Baguette standardized purchase format
    molly_hdr = _find_header_row(rows, {"物品编码", "物品名称", "订货数量"})
    pb_hdr = None
    if molly_hdr is None:
        for req in (
            {"商品代码", "商品名称"},
            {"商品代码", "商品名"},
            {"物料编码", "物料名称", "数量"},
            {"物品编码", "物品名称", "数量"},
            {"编码", "物料名称", "数量"},
        ):
            found = _find_header_row(rows, req)
            if found is not None:
                pb_hdr = found
                break

    if molly_hdr is not None:
        title = norm_str(rows[0][0]) if rows and rows[0] else ""
        m_id = re.search(r"订货单\s*([A-Z0-9]+)", title, re.IGNORECASE)
        order_id = m_id.group(1) if m_id else Path(source_name).stem
        meta: dict[str, Any] = {}
        for row in rows[1:molly_hdr]:
            for i in range(0, len(row) - 1, 2):
                k = norm_str(row[i])
                if k:
                    meta[k] = row[i + 1]
        order_date = parse_date(meta.get("订单日期"))
        supplier = norm_str(meta.get("供货机构"))
        org_name = norm_str(meta.get("订货机构") or meta.get("收货机构"))
        head_amount = parse_decimal(meta.get("合计金额"), Decimal(0)) or Decimal(0)
        ship_fee = parse_decimal(meta.get("配送费用"), Decimal(0)) or Decimal(0)
        ship_custom = parse_decimal(meta.get("配送自定义费用"), Decimal(0)) or Decimal(0)

        headers = [norm_str(v) for v in rows[molly_hdr]]
        i_seq = _col_index(headers, "序号")
        i_code = _col_index(headers, "物品编码")
        i_name = _col_index(headers, "物品名称")
        i_spec = _col_index(headers, "规格型号")
        i_cat = _col_index(headers, "物品类别")
        i_sales_cat = _col_index(headers, "销售分类")
        i_ord_unit = _col_index(headers, "订货单位")
        i_ord_qty = _col_index(headers, "订货数量")
        i_acc_qty = _col_index(headers, "接单数量")
        i_amt = _col_index(headers, "合计金额")
        i_disc_amt = _col_index(headers, "折后合计金额")
        i_base_unit = _col_index(headers, "基准单位")
        i_base_qty = _col_index(headers, "基准单位数量")
        i_exp_ship = _col_index(headers, "预计发货日期")
        i_exp_arr = _col_index(headers, "预计到货日期")
        i_sup = _col_index(headers, "供货机构")
        i_remark = _col_index(headers, "备注")

        lines = []
        line_sum = Decimal(0)
        for r_idx in range(molly_hdr + 1, len(rows)):
            row = rows[r_idx]
            if not any(v is not None and norm_str(v) != "" for v in row):
                continue
            first_nonempty = next((norm_str(v) for v in row if norm_str(v)), "")
            if first_nonempty in TOTAL_LABELS or first_nonempty.startswith("创建日期"):
                continue
            if i_seq is not None and molly_hdr >= 2:
                seq_s = norm_str(row[i_seq])
                if not re.fullmatch(r"\d+", seq_s):
                    continue
            code = canonical_code(row[i_code], store) if i_code is not None else ""
            name = norm_str(row[i_name]) if i_name is not None else ""
            if not code or not name:
                continue
            ord_qty = parse_decimal(row[i_ord_qty], Decimal(0)) if i_ord_qty is not None else Decimal(0)
            acc_qty = parse_decimal(row[i_acc_qty], ord_qty) if i_acc_qty is not None else ord_qty
            base_qty = parse_decimal(row[i_base_qty], None) if i_base_qty is not None else None
            if base_qty is None:
                base_qty = acc_qty if acc_qty is not None else ord_qty
            base_unit = norm_str(row[i_base_unit]) if i_base_unit is not None else ""
            ord_unit = norm_str(row[i_ord_unit]) if i_ord_unit is not None else ""
            if not base_unit:
                base_unit = ord_unit
            amt = parse_decimal(row[i_amt], Decimal(0)) if i_amt is not None else Decimal(0)
            disc_amt = parse_decimal(row[i_disc_amt], None) if i_disc_amt is not None else None
            if disc_amt is None:
                disc_amt = amt
            exp_ship = parse_date(row[i_exp_ship]) if i_exp_ship is not None else None
            exp_arr = parse_date(row[i_exp_arr]) if i_exp_arr is not None else None
            line_sup = norm_str(row[i_sup]) if i_sup is not None else supplier
            line_sum += disc_amt
            lines.append({
                "order_id": order_id,
                "source_file": source_name,
                "source_row": r_idx + 1,
                "order_date": order_date.isoformat() if order_date else "",
                "expected_ship_date": exp_ship.isoformat() if exp_ship else "",
                "expected_arrival_date": exp_arr.isoformat() if exp_arr else "",
                "code": code,
                "name": name,
                "spec": norm_str(row[i_spec]) if i_spec is not None else "",
                "item_category": norm_str(row[i_cat]) if i_cat is not None else "",
                "sales_category": norm_str(row[i_sales_cat]) if i_sales_cat is not None else "",
                "order_unit": ord_unit,
                "order_qty": ord_qty,
                "accepted_qty": acc_qty,
                "base_unit": base_unit,
                "base_qty": base_qty,
                "gross_amount": amt,
                "net_amount": disc_amt,
                "supplier": line_sup or supplier,
                "remark": norm_str(row[i_remark]) if i_remark is not None else "",
            })
        order_meta = {
            "order_id": order_id,
            "source_file": source_name,
            "org_name": org_name,
            "supplier": supplier,
            "order_date": order_date.isoformat() if order_date else "",
            "expected_ship_dates": sorted({x["expected_ship_date"] for x in lines if x["expected_ship_date"]}),
            "line_count": len(lines),
            "header_amount": head_amount,
            "detail_amount": line_sum,
            "shipping_fee": ship_fee,
            "shipping_custom_fee": ship_custom,
        }
        return {"orders": [order_meta], "lines": lines, "warnings": []}

    if pb_hdr is not None:
        headers = [norm_str(v) for v in rows[pb_hdr]]
        i_code = _col_index(headers, "商品代码", "物料编码", "物品编码", "编码")
        i_name = _col_index(headers, "商品名", "商品名称", "物料名称", "物品名称")
        i_unit = _col_index(headers, "基准单位", "单位", "库存单位")
        i_cat = _col_index(headers, "产品类别", "物品类别", "类别", "分类")
        i_qty = _col_index(headers, "基准单位数量", "数量", "采购数量", "入库数量")
        i_amt = _col_index(headers, "折后合计金额", "金额", "合计金额", "采购金额")
        i_date = _col_index(headers, "订单日期", "入库日期", "业务日期", "日期")
        i_ship = _col_index(headers, "预计发货日期", "发货日期")
        i_doc = _col_index(headers, "单据号", "订单号", "单号")
        i_sup = _col_index(headers, "供应商", "供货机构")
        i_spec = _col_index(headers, "规格型号", "规格")

        lines = []
        orders_by_id: dict[str, dict[str, Any]] = {}
        for r_idx in range(pb_hdr + 1, len(rows)):
            row = rows[r_idx]
            first_nonempty = next((norm_str(v) for v in row if norm_str(v)), "")
            if not first_nonempty or first_nonempty in TOTAL_LABELS:
                continue
            code = canonical_code(row[i_code], store) if i_code is not None else ""
            name = norm_str(row[i_name]) if i_name is not None else ""
            if not code or not name:
                continue
            qty = parse_decimal(row[i_qty], Decimal(0)) if i_qty is not None else Decimal(0)
            amt = parse_decimal(row[i_amt], Decimal(0)) if i_amt is not None else Decimal(0)
            od = parse_date(row[i_date]) if i_date is not None else None
            sd = parse_date(row[i_ship]) if i_ship is not None else od
            doc_id = norm_str(row[i_doc]) if i_doc is not None and norm_str(row[i_doc]) else Path(source_name).stem
            sup = norm_str(row[i_sup]) if i_sup is not None else ""
            unit = norm_str(row[i_unit]) if i_unit is not None else ""
            lines.append({
                "order_id": doc_id,
                "source_file": source_name,
                "source_row": r_idx + 1,
                "order_date": od.isoformat() if od else "",
                "expected_ship_date": sd.isoformat() if sd else "",
                "expected_arrival_date": "",
                "code": code,
                "name": name,
                "spec": norm_str(row[i_spec]) if i_spec is not None else "",
                "item_category": norm_str(row[i_cat]) if i_cat is not None else "",
                "sales_category": "",
                "order_unit": unit,
                "order_qty": qty,
                "accepted_qty": qty,
                "base_unit": unit,
                "base_qty": qty,
                "gross_amount": amt,
                "net_amount": amt,
                "supplier": sup,
                "remark": "",
            })
            om = orders_by_id.setdefault(doc_id, {
                "order_id": doc_id,
                "source_file": source_name,
                "org_name": "",
                "supplier": sup,
                "order_date": od.isoformat() if od else "",
                "expected_ship_dates": [],
                "line_count": 0,
                "header_amount": Decimal(0),
                "detail_amount": Decimal(0),
                "shipping_fee": Decimal(0),
                "shipping_custom_fee": Decimal(0),
            })
            om["line_count"] += 1
            om["header_amount"] += amt
            om["detail_amount"] += amt
            if sd and sd.isoformat() not in om["expected_ship_dates"]:
                om["expected_ship_dates"].append(sd.isoformat())
        return {"orders": list(orders_by_id.values()), "lines": lines, "warnings": []}

    return {"orders": [], "lines": [], "warnings": [f"未识别订货/入库表头: {source_name} / {ws.title}"]}


def ingest_orders(
    order_paths: list[Path],
    store: str,
    period_start: date,
    period_end: date,
    date_basis: str = "order_date",
) -> dict[str, Any]:
    all_orders: list[dict[str, Any]] = []
    all_lines: list[dict[str, Any]] = []
    warnings: list[dict[str, Any]] = []
    seen_order_ids: set[str] = set()

    for p in order_paths:
        if p.suffix.lower() == ".zip":
            with zipfile.ZipFile(p) as zf:
                members = [m for m in zf.infolist() if not m.is_dir()]
                if len(members) > 500:
                    raise ValueError(f"ZIP 成员过多 (>500): {p.name}")
                for m in members:
                    decoded = _decode_zip_name(m.filename, m.flag_bits)
                    if not decoded.lower().endswith(".xlsx") or Path(decoded).name.startswith("~$"):
                        continue
                    wb = load_workbook(BytesIO(zf.read(m)), data_only=True)
                    for ws in wb.worksheets:
                        parsed = parse_order_sheet(ws, f"{p.name}/{decoded}", store)
                        for om in parsed["orders"]:
                            oid = om["order_id"]
                            if oid in seen_order_ids:
                                warnings.append({"type": "duplicate_order", "order_id": oid, "source": om["source_file"], "detail": "重复订货单已自动去重"})
                                continue
                            seen_order_ids.add(oid)
                            all_orders.append(om)
                            all_lines.extend([x for x in parsed["lines"] if x["order_id"] == oid])
                    wb.close()
        elif p.suffix.lower() in {".xlsx", ".xlsm"}:
            wb = load_workbook(p, data_only=True)
            for ws in wb.worksheets:
                parsed = parse_order_sheet(ws, p.name, store)
                for om in parsed["orders"]:
                    oid = om["order_id"]
                    if oid in seen_order_ids:
                        warnings.append({"type": "duplicate_order", "order_id": oid, "source": om["source_file"], "detail": "重复订货单已自动去重"})
                        continue
                    seen_order_ids.add(oid)
                    all_orders.append(om)
                    all_lines.extend([x for x in parsed["lines"] if x["order_id"] == oid])
            wb.close()

    included_orders: list[dict[str, Any]] = []
    excluded_orders: list[dict[str, Any]] = []
    cross_month_shipping: list[dict[str, Any]] = []
    included_order_ids: set[str] = set()

    for om in all_orders:
        od = parse_date(om["order_date"])
        ship_dates = [d for d in (parse_date(s) for s in om["expected_ship_dates"]) if d]
        primary_ship = ship_dates[0] if ship_dates else od

        if date_basis == "all":
            keep = True
        elif date_basis == "expected_ship_date":
            keep = (primary_ship is None) or (period_start <= primary_ship <= period_end)
        else:
            # Default: order_date
            keep = (od is None) or (period_start <= od <= period_end)

        if keep:
            included_orders.append(om)
            included_order_ids.add(om["order_id"])
            if primary_ship and not (period_start <= primary_ship <= period_end):
                cross_month_shipping.append({
                    "order_id": om["order_id"],
                    "order_date": om["order_date"],
                    "expected_ship_dates": om["expected_ship_dates"],
                    "line_count": om["line_count"],
                    "amount": to_float(om["detail_amount"]),
                    "shipping_fee": to_float(om["shipping_fee"]),
                    "shipping_custom_fee": to_float(om["shipping_custom_fee"]),
                    "note": "按订单日期口径纳入当期，预计发货日期落在期外（供财务核对）",
                })
        else:
            excluded_orders.append({
                "order_id": om["order_id"],
                "order_date": om["order_date"],
                "expected_ship_dates": om["expected_ship_dates"],
                "line_count": om["line_count"],
                "amount": to_float(om["detail_amount"]),
                "basis": date_basis,
            })

    included_lines = [x for x in all_lines if x["order_id"] in included_order_ids]
    total_ship_fee = sum((o["shipping_fee"] for o in included_orders), Decimal(0))
    total_ship_custom = sum((o["shipping_custom_fee"] for o in included_orders), Decimal(0))

    return {
        "orders": included_orders,
        "excluded_orders": excluded_orders,
        "cross_month_shipping": cross_month_shipping,
        "lines": included_lines,
        "freight": {
            "shipping_fee": total_ship_fee,
            "shipping_custom_fee": total_ship_custom,
            "total": total_ship_fee + total_ship_custom,
        },
        "warnings": warnings,
    }


def ingest_inventory_counts(count_paths: list[Path], store: str) -> dict[str, Any]:
    items_by_code: OrderedDict[str, dict[str, Any]] = OrderedDict()
    seen_doc_ids: dict[str, str] = {}
    warnings: list[dict[str, Any]] = []
    doc_meta: list[dict[str, Any]] = []

    for p in count_paths:
        wb = load_workbook(p, data_only=True)
        for ws in wb.worksheets:
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                continue
            # Check Molly system count sheet
            molly_hdr = _find_header_row(rows, {"物品编码", "实盘合计数"})
            if molly_hdr is not None:
                meta: dict[str, Any] = {}
                for row in rows[1:molly_hdr]:
                    for i in range(0, len(row) - 1, 2):
                        k = norm_str(row[i])
                        if k:
                            meta[k] = row[i + 1]
                doc_id = norm_str(meta.get("单据编号")) or p.stem
                if doc_id in seen_doc_ids:
                    warnings.append({
                        "type": "duplicate_count_sheet",
                        "doc_id": doc_id,
                        "source": p.name,
                        "kept_source": seen_doc_ids[doc_id],
                        "detail": f"重复盘点单 {doc_id}，已自动去重只保留首份",
                    })
                    continue
                seen_doc_ids[doc_id] = p.name
                doc_meta.append({
                    "doc_id": doc_id,
                    "source": p.name,
                    "count_date": norm_str(meta.get("盘点日期")),
                    "reported_amount": to_float(parse_decimal(meta.get("实盘金额"), Decimal(0))),
                })
                headers = [norm_str(v) for v in rows[molly_hdr]]
                i_code = _col_index(headers, "物品编码")
                i_name = _col_index(headers, "物品名称")
                i_spec = _col_index(headers, "规格型号")
                i_cat = _col_index(headers, "物品类别")
                i_qty = _col_index(headers, "实盘合计数")
                i_unit = _col_index(headers, "实盘合计单位")
                i_amt = _col_index(headers, "实盘金额")
                for r_idx in range(molly_hdr + 1, len(rows)):
                    row = rows[r_idx]
                    code = canonical_code(row[i_code], store) if i_code is not None else ""
                    name = norm_str(row[i_name]) if i_name is not None else ""
                    if not code or not name or name in TOTAL_LABELS:
                        continue
                    qty = parse_decimal(row[i_qty], Decimal(0)) or Decimal(0)
                    amt = parse_decimal(row[i_amt], Decimal(0)) if i_amt is not None else Decimal(0)
                    unit = norm_str(row[i_unit]) if i_unit is not None else ""
                    entry = items_by_code.get(code)
                    if entry is None:
                        items_by_code[code] = {
                            "code": code,
                            "name": name,
                            "spec": norm_str(row[i_spec]) if i_spec is not None else "",
                            "item_category": norm_str(row[i_cat]) if i_cat is not None else "",
                            "unit": unit,
                            "qty": qty,
                            "reported_amount": amt or Decimal(0),
                            "explicit_group": "",
                            "source": f"{p.name}/{ws.title}",
                        }
                    else:
                        entry["qty"] += qty
                        entry["reported_amount"] += (amt or Decimal(0))
                continue

            # Check Paris Baguette split count sheet (食品盘点明细 / 物耗盘点明细) or generic count table
            pb_hdr = None
            for req in ({"物料编码", "盘点数量"}, {"物品编码", "盘点量"}, {"商品代码", "盘点数量"}):
                found = _find_header_row(rows, req)
                if found is not None:
                    pb_hdr = found
                    break
            if pb_hdr is not None:
                headers = [norm_str(v) for v in rows[pb_hdr]]
                i_code = _col_index(headers, "物料编码", "物品编码")
                i_name = _col_index(headers, "产品名称", "物品名称", "物料名称")
                i_spec = _col_index(headers, "规格型号")
                i_cat = _col_index(headers, "物品类别", "类别")
                i_unit = _col_index(headers, "库存单位", "单位")
                i_qty = _col_index(headers, "盘点数量", "盘点量", "数量")
                explicit_group = "食品类" if "食品" in ws.title else ("物耗类" if "物耗" in ws.title else "")
                doc_meta.append({"doc_id": f"{p.stem}:{ws.title}", "source": p.name, "sheet": ws.title})
                for r_idx in range(pb_hdr + 1, len(rows)):
                    row = rows[r_idx]
                    code = canonical_code(row[i_code], store) if i_code is not None else ""
                    name = norm_str(row[i_name]) if i_name is not None else ""
                    if not code or not name or name in TOTAL_LABELS:
                        continue
                    qty = parse_decimal(row[i_qty], Decimal(0)) or Decimal(0)
                    unit = norm_str(row[i_unit]) if i_unit is not None else ""
                    entry = items_by_code.get(code)
                    if entry is None:
                        items_by_code[code] = {
                            "code": code,
                            "name": name,
                            "spec": norm_str(row[i_spec]) if i_spec is not None else "",
                            "item_category": norm_str(row[i_cat]) if i_cat is not None else explicit_group,
                            "unit": unit,
                            "qty": qty,
                            "reported_amount": Decimal(0),
                            "explicit_group": explicit_group,
                            "source": f"{p.name}/{ws.title}",
                        }
                    else:
                        entry["qty"] += qty
        wb.close()

    return {"items": items_by_code, "docs": doc_meta, "warnings": warnings}


def ingest_revenue(
    revenue_paths: list[Path],
    period_start: date,
    period_end: date,
    target_year: int,
    target_month: int,
) -> dict[str, Any]:
    total_revenue = Decimal(0)
    matched_days = 0
    matched_sheets: list[dict[str, Any]] = []
    preparer = ""
    warnings: list[dict[str, Any]] = []

    for p in revenue_paths:
        wb = load_workbook(p, data_only=True)
        # Prefer explicit "{month}月" sheet if present; otherwise scan all sheets by date range
        candidate_sheets = []
        month_sheet = f"{target_month}月"
        if month_sheet in wb.sheetnames:
            candidate_sheets = [wb[month_sheet]]
        else:
            candidate_sheets = list(wb.worksheets)

        for ws in candidate_sheets:
            rows = list(ws.iter_rows(values_only=True))
            hdr = _find_header_row(rows, {"日期", "营业收入"})
            if hdr is None:
                continue
            headers = [norm_str(v) for v in rows[hdr]]
            i_date = _col_index(headers, "日期")
            i_rev = _col_index(headers, "营业收入")
            i_net = _col_index(headers, "营收合计", "合计")

            sheet_sum = Decimal(0)
            sheet_days = 0
            reported_total: Decimal | None = None
            last_valid_date: date | None = None
            seen_total_row = False
            for r_idx in range(hdr + 1, len(rows)):
                row = rows[r_idx]
                joined = " ".join(norm_str(v) for v in row if norm_str(v))
                m_prep = re.search(r"制表人?[：:]\s*([^\s]+)", joined)
                if m_prep and not preparer:
                    preparer = m_prep.group(1)
                first_txt = next((norm_str(v) for v in row if norm_str(v)), "")
                if first_txt in TOTAL_LABELS:
                    reported_total = parse_decimal(row[i_rev], None) if i_rev is not None else None
                    seen_total_row = True
                    continue
                if seen_total_row:
                    continue
                d_val = parse_date(row[i_date]) if i_date is not None else None
                rev_val = parse_decimal(row[i_rev], None) if i_rev is not None else None
                if rev_val is None and i_net is not None:
                    rev_val = parse_decimal(row[i_net], None)
                if d_val is not None:
                    last_valid_date = d_val
                elif last_valid_date is not None and rev_val is not None and rev_val != 0:
                    # Handle merged-date multi-entry rows (e.g. corporate group orders sharing the same date cell)
                    d_val = last_valid_date
                if d_val is None:
                    continue
                if period_start <= d_val <= period_end and rev_val is not None:
                    sheet_sum += rev_val
                    sheet_days += 1
            if sheet_days > 0:
                total_revenue += sheet_sum
                matched_days += sheet_days
                info = {
                    "source": p.name,
                    "sheet": ws.title,
                    "days": sheet_days,
                    "sum_revenue": to_float(sheet_sum),
                    "sheet_total_row": to_float(reported_total) if reported_total is not None else None,
                }
                matched_sheets.append(info)
                if reported_total is not None and abs(sheet_sum - reported_total) > Decimal("0.01"):
                    warnings.append({
                        "type": "revenue_total_mismatch",
                        "source": f"{p.name}/{ws.title}",
                        "detail": f"逐日明细求和 {q2(sheet_sum)} 与工作表合计行 {q2(reported_total)} 差额 {q2(sheet_sum - reported_total)}",
                    })
        wb.close()

    return {
        "total_revenue": total_revenue,
        "days": matched_days,
        "sheets": matched_sheets,
        "preparer": preparer,
        "warnings": warnings,
    }


def _extract_master_rows_from_sheet(ws, store: str, group_label: str, take_ending: bool) -> list[dict[str, Any]]:
    rows = list(ws.iter_rows(values_only=True))
    hdr = None
    for idx, row in enumerate(rows[:10]):
        txts = {norm_str(v) for v in row if norm_str(v)}
        if ("物料名称" in txts) and ({"上月结存", "本月结存"} & txts):
            hdr = idx
            break
    if hdr is None:
        return []
    top = [norm_str(v) for v in rows[hdr]]
    sub = [norm_str(v) for v in rows[hdr + 1]] if hdr + 1 < len(rows) else []

    i_name = _col_index(top, "物料名称")
    i_code = _col_index(top, "物料编码", "编码", "物品编码")
    i_unit = _col_index(top, "单位")
    i_sup = _col_index(top, "供应商")

    # Find block start columns for 上月结存 and 本月结存 (each has 数量, 单价, 金额)
    open_col = _col_index(top, "上月结存")
    end_col = _col_index(top, "本月结存")
    target_col = end_col if take_ending else open_col

    items: list[dict[str, Any]] = []
    start_row = hdr + 2 if sub and "数量" in sub else hdr + 1
    for r_idx in range(start_row, len(rows)):
        row = rows[r_idx]
        first_txt = next((norm_str(v) for v in row if norm_str(v)), "")
        if first_txt in TOTAL_LABELS:
            break
        name = norm_str(row[i_name]) if i_name is not None else ""
        code = canonical_code(row[i_code], store) if i_code is not None else ""
        if not name or not code:
            continue
        unit = norm_str(row[i_unit]) if i_unit is not None else ""
        sup = norm_str(row[i_sup]) if i_sup is not None and i_sup < len(row) else ""
        qty = parse_decimal(row[target_col], Decimal(0)) if target_col is not None and target_col < len(row) else Decimal(0)
        price = parse_decimal(row[target_col + 1], Decimal(0)) if target_col is not None and target_col + 1 < len(row) else Decimal(0)
        amt = parse_decimal(row[target_col + 2], Decimal(0)) if target_col is not None and target_col + 2 < len(row) else Decimal(0)
        # Ensure amt consistency if only qty & price exist
        if (amt is None or amt == 0) and qty and price:
            amt = qty * price
        items.append({
            "code": code,
            "name": name,
            "group": group_label,
            "unit": unit,
            "supplier": sup,
            "opening_qty": qty or Decimal(0),
            "opening_amount": amt or Decimal(0),
        })
    return items


def _recompute_uncached_ending(wb_v, wb_f, store: str) -> tuple[dict[str, tuple[Decimal, Decimal]], dict[str, tuple[Decimal, Decimal]], dict[str, Decimal]]:
    """Fallback evaluator when an openpyxl-generated workbook has uncached formula values."""
    def read_inbound_map(sheet_name: str) -> dict[str, tuple[Decimal, Decimal]]:
        out: dict[str, tuple[Decimal, Decimal]] = {}
        if sheet_name not in wb_v.sheetnames:
            return out
        rows = list(wb_v[sheet_name].iter_rows(values_only=True))
        if not rows:
            return out
        hdrs = [norm_str(v) for v in rows[0]]
        ic = _col_index(hdrs, "物品编码", "物料编码")
        iq = _col_index(hdrs, "基准单位数量合计", "基准单位数量", "数量")
        ia = _col_index(hdrs, "折后合计金额", "合计金额", "金额")
        if ic is None or iq is None or ia is None:
            return out
        for row in rows[1:]:
            first = next((norm_str(v) for v in row if norm_str(v)), "")
            if not first or first in TOTAL_LABELS:
                continue
            code = canonical_code(row[ic], store)
            if not code:
                continue
            q = parse_decimal(row[iq], Decimal(0)) or Decimal(0)
            a = parse_decimal(row[ia], Decimal(0)) or Decimal(0)
            pq, pa = out.get(code, (Decimal(0), Decimal(0)))
            out[code] = (pq + q, pa + a)
        return out

    in_food = read_inbound_map("物料入库-食品")
    in_cons = read_inbound_map("物料入库-物耗")
    if not in_food and not in_cons and "物料入库" in wb_v.sheetnames:
        shared = read_inbound_map("物料入库")
        in_food, in_cons = shared, shared

    cnt_map: dict[str, Decimal] = {}
    if "物料盘点结果" in wb_v.sheetnames:
        rows = list(wb_v["物料盘点结果"].iter_rows(values_only=True))
        if rows:
            hdrs = [norm_str(v) for v in rows[0]]
            ic = _col_index(hdrs, "物品编码", "物料编码")
            iq = _col_index(hdrs, "盘点量", "盘点数量")
            if ic is not None and iq is not None:
                for row in rows[1:]:
                    code = canonical_code(row[ic], store)
                    if code:
                        cnt_map[code] = cnt_map.get(code, Decimal(0)) + (parse_decimal(row[iq], Decimal(0)) or Decimal(0))
    return in_food, in_cons, cnt_map


def _sheet_has_uncached_ending(ws_v, ws_f) -> bool:
    rows_v = list(ws_v.iter_rows(values_only=True))
    rows_f = list(ws_f.iter_rows(values_only=True))
    hdr = None
    for idx, row in enumerate(rows_v[:10]):
        txts = {norm_str(v) for v in row if norm_str(v)}
        if ("物料名称" in txts) and ("本月结存" in txts):
            hdr = idx
            break
    if hdr is None:
        return False
    end_col = _col_index([norm_str(v) for v in rows_v[hdr]], "本月结存")
    if end_col is None:
        return False
    for r_idx in range(hdr + 2, min(len(rows_v), len(rows_f))):
        first = next((norm_str(v) for v in rows_v[r_idx] if norm_str(v)), "")
        if first in TOTAL_LABELS:
            break
        if end_col + 2 < len(rows_f[r_idx]):
            fv_w = rows_f[r_idx][end_col]
            fv_y = rows_f[r_idx][end_col + 2]
            vv_w = rows_v[r_idx][end_col]
            vv_y = rows_v[r_idx][end_col + 2]
            if (isinstance(fv_w, str) and fv_w.startswith("=") and vv_w is None) or (
                isinstance(fv_y, str) and fv_y.startswith("=") and vv_y is None
            ):
                return True
    return False


def load_opening_master(path: Path | None, store: str, take_ending: bool = True) -> dict[str, Any]:
    """Load SKU master & opening balances from prior-month finance workbook (ending->opening) or bootstrap baseline (opening->opening).
    Automatically evaluates exact ending balances even if the prior workbook was generated by openpyxl without Excel cached formula values.
    """
    food: OrderedDict[str, dict[str, Any]] = OrderedDict()
    cons: OrderedDict[str, dict[str, Any]] = OrderedDict()
    if not path or not path.exists():
        return {"食品类": food, "物耗类": cons, "source": None, "mode": "empty"}

    wb_v = load_workbook(path, data_only=True)
    wb_f = load_workbook(path, data_only=False) if take_ending else None
    uncached_fallback_used = False
    in_food_map = in_cons_map = cnt_map = None

    for sn in wb_v.sheetnames:
        if sn in {"食品类", "食品类进销存", "食品类明细"}:
            target, grp = food, "食品类"
        elif sn in {"物耗类", "物耗类进销存", "物耗类明细"}:
            target, grp = cons, "物耗类"
        else:
            continue

        if take_ending and wb_f is not None and _sheet_has_uncached_ending(wb_v[sn], wb_f[sn]):
            uncached_fallback_used = True
            if cnt_map is None:
                in_food_map, in_cons_map, cnt_map = _recompute_uncached_ending(wb_v, wb_f, store)
            in_map = in_food_map if grp == "食品类" else in_cons_map
            # Read opening balances (H/J) statically and recompute exact ending qty & weighted amount
            for item in _extract_master_rows_from_sheet(wb_v[sn], store, grp, take_ending=False):
                code = item["code"]
                oq, oa = item["opening_qty"], item["opening_amount"]
                iq, ia = in_map.get(code, (Decimal(0), Decimal(0)))
                eq = cnt_map.get(code, Decimal(0))
                tot_q = oq + iq
                price = (oa + ia) / tot_q if tot_q != 0 else Decimal(0)
                item["opening_qty"] = eq
                item["opening_amount"] = q2(eq * price)
                target[code] = item
        else:
            for item in _extract_master_rows_from_sheet(wb_v[sn], store, grp, take_ending):
                target[item["code"]] = item

    wb_v.close()
    if wb_f is not None:
        wb_f.close()
    mode = (
        "roll_forward_from_prior_ending_recomputed"
        if (take_ending and uncached_fallback_used)
        else ("roll_forward_from_prior_ending" if take_ending else "bootstrap_from_baseline_opening")
    )
    return {
        "食品类": food,
        "物耗类": cons,
        "source": path.name,
        "mode": mode,
    }


def classify_item(
    code: str,
    name: str,
    item_category: str,
    store: str,
    history_map: dict[str, str],
    policy: dict[str, Any],
    store_rules: dict[str, Any],
    explicit_group: str = "",
) -> tuple[str | None, str]:
    """Three-tier deterministic item classifier:
    1) Historical master inheritance (zero drift)
    2) Explicit source group / ASC rule overrides / declarative category_rules.json (category + keywords + prefix)
    3) Unknown -> returned as None for pending classification review (never silently misclassified when strict)
    """
    # Tier 1: History master
    if code in history_map:
        return history_map[code], "历史主表沿用"
    mk = code_match_key(code, store)
    for hc, hg in history_map.items():
        if code_match_key(hc, store) == mk:
            return hg, "历史主表沿用"

    # Tier 2a: Versioned ASC rule override
    overrides = policy.get("customCategoryOverrides", {})
    if code in overrides:
        return overrides[code], "ASC规则词典指定"

    # Tier 2b: Explicit split-sheet tag (e.g. Paris Baguette 食品盘点明细/物耗盘点明细)
    if explicit_group in {"食品类", "物耗类"}:
        return explicit_group, "盘点分表明确归属"

    cat = norm_str(item_category)
    food_cats = set(store_rules.get("food_categories", []))
    cons_cats = set(store_rules.get("consumable_categories", []))
    amb_cats = set(store_rules.get("ambiguous_categories", []))
    food_kws = store_rules.get("food_name_keywords", [])
    cons_kws = store_rules.get("consumable_name_keywords", [])
    food_pfx = tuple(store_rules.get("food_code_prefixes", []))
    cons_pfx = tuple(store_rules.get("consumable_code_prefixes", []))
    amb_pfx = tuple(store_rules.get("ambiguous_code_prefixes", []))

    if cat and cat not in amb_cats:
        if cat in food_cats:
            return "食品类", f"物品类别规则({cat})"
        if cat in cons_cats:
            return "物耗类", f"物品类别规则({cat})"

    # Ambiguous category/prefix (e.g. 610xxxxx 成品套餐, 06/07): keyword disambiguation
    hit_cons_kw = [kw for kw in cons_kws if kw in name]
    hit_food_kw = [kw for kw in food_kws if kw in name]
    if hit_cons_kw and not hit_food_kw:
        return "物耗类", f"名称关键词规则({hit_cons_kw[0]})"
    if hit_food_kw and not hit_cons_kw:
        return "食品类", f"名称关键词规则({hit_food_kw[0]})"

    # Non-ambiguous code prefix fallback
    if not any(code.startswith(p) for p in amb_pfx):
        if any(code.startswith(p) for p in food_pfx):
            return "食品类", f"编码前缀规则({code[:2]})"
        if any(code.startswith(p) for p in cons_pfx):
            return "物耗类", f"编码前缀规则({code[:2]})"

    # Tier 3: Unclassified
    if not policy.get("strictUnknownCategory", True):
        return "物耗类", "兜底默认归入物耗类(非严格模式)"
    return None, "待确认分类"


def _extract_baseline_summary(baseline_path: Path) -> dict[str, Any]:
    """Read key financial figures from an existing manual baseline workbook for 1:1 diff attribution."""
    wb = load_workbook(baseline_path, data_only=True)
    info: dict[str, Any] = {"file": baseline_path.name}
    if "月报表" in wb.sheetnames:
        ws = wb["月报表"]
        current_section = ""
        for r in range(1, ws.max_row + 1):
            label_b = norm_str(ws.cell(r, 2).value)
            if label_b:
                current_section = label_b
            label_c = norm_str(ws.cell(r, 3).value)
            val = parse_decimal(ws.cell(r, 4).value, None)
            if current_section == "收入" and label_c in {"奶茶销售", "面包", "咖啡"} and val is not None:
                info["revenue"] = to_float(val)
            elif current_section == "成本" and label_c in {"食品", "面包"} and val is not None:
                info["food_issued"] = to_float(val)
            elif current_section == "成本" and label_c == "物耗" and val is not None:
                info["cons_issued"] = to_float(val)
            elif label_b == "利润" and val is not None:
                info["profit"] = to_float(val)
            elif current_section == "费用暂估" and label_c == "小计" and val is not None:
                info["expense_subtotal"] = to_float(val)
            elif label_c == "水费" and val is not None:
                info["water_fee"] = to_float(val)
    sum_sheet = next((s for s in ("汇总", "各类物资进耗存报表", "各类物资进耗存") if s in wb.sheetnames), None)
    if sum_sheet:
        ws = wb[sum_sheet]
        for r in range(1, ws.max_row + 1):
            lbl = norm_str(ws.cell(r, 2).value)
            if "食品" in lbl:
                info["food_opening"] = to_float(parse_decimal(ws.cell(r, 3).value, Decimal(0)))
                info["food_in"] = to_float(parse_decimal(ws.cell(r, 4).value, Decimal(0)))
                info["food_issued"] = to_float(parse_decimal(ws.cell(r, 5).value, Decimal(0)))
                info["food_ending"] = to_float(parse_decimal(ws.cell(r, 6).value, Decimal(0)))
            elif "物耗" in lbl:
                info["cons_opening"] = to_float(parse_decimal(ws.cell(r, 3).value, Decimal(0)))
                info["cons_in"] = to_float(parse_decimal(ws.cell(r, 4).value, Decimal(0)))
                info["cons_issued"] = to_float(parse_decimal(ws.cell(r, 5).value, Decimal(0)))
                info["cons_ending"] = to_float(parse_decimal(ws.cell(r, 6).value, Decimal(0)))
            elif "运费" in lbl:
                info["freight"] = to_float(parse_decimal(ws.cell(r, 4).value, Decimal(0)))
    wb.close()
    return info


def _write_inbound_sheet(ws, title: str, rows_data: list[dict[str, Any]], master_sheet_name: str) -> int:
    headers = [
        "序号", "物品编码", "物品名称", "规格型号", "物品类别", "基准单位",
        "基准单位数量合计", "加权平均单价", "折后合计金额", "折前合计金额",
        "订货次数", "来源单据号列表", "归类依据", "主表覆盖校验",
    ]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    for idx, item in enumerate(rows_data, 1):
        r = idx + 1
        ws.cell(r, 1, f"=ROW()-1")
        c_code = ws.cell(r, 2, item["code"])
        c_code.number_format = FMT_TEXT
        ws.cell(r, 3, item["name"])
        ws.cell(r, 4, item["spec"])
        ws.cell(r, 5, item["item_category"])
        ws.cell(r, 6, item["base_unit"])
        ws.cell(r, 7, float(item["base_qty"]))
        ws.cell(r, 8, f"=IFERROR(I{r}/G{r},0)")
        ws.cell(r, 9, float(q2(item["net_amount"])))
        ws.cell(r, 10, float(q2(item["gross_amount"])))
        ws.cell(r, 11, item["order_count"])
        ws.cell(r, 12, ", ".join(item["order_ids"]))
        ws.cell(r, 13, item["classification_reason"])
        ws.cell(r, 14, f'=IF(COUNTIF({master_sheet_name}!C:C,B{r})>0,"已入主表","未入主表")')

        for col in range(1, len(headers) + 1):
            cell = ws.cell(r, col)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if idx % 2 == 0:
                cell.fill = FILL_ZEBRA
            cell.alignment = ALIGN_RIGHT if col in {7, 8, 9, 10, 11} else (ALIGN_CENTER if col in {1, 2, 6, 14} else ALIGN_LEFT)
        ws.cell(r, 7).number_format = FMT_QTY
        ws.cell(r, 8).number_format = FMT_PRICE
        ws.cell(r, 9).number_format = FMT_MONEY
        ws.cell(r, 10).number_format = FMT_MONEY

    total_row = len(rows_data) + 2
    ws.cell(total_row, 1, "合计")
    if rows_data:
        ws.cell(total_row, 7, f"=SUM(G2:G{total_row - 1})")
        ws.cell(total_row, 9, f"=SUM(I2:I{total_row - 1})")
        ws.cell(total_row, 10, f"=SUM(J2:J{total_row - 1})")
        ws.cell(total_row, 11, f"=SUM(K2:K{total_row - 1})")
    else:
        for col in (7, 9, 10, 11):
            ws.cell(total_row, col, 0)
    for col in range(1, len(headers) + 1):
        cell = ws.cell(total_row, col)
        cell.font = FONT_BOLD
        cell.fill = FILL_TOTAL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_RIGHT if col in {7, 9, 10, 11} else ALIGN_CENTER
    ws.cell(total_row, 7).number_format = FMT_QTY
    ws.cell(total_row, 9).number_format = FMT_MONEY
    ws.cell(total_row, 10).number_format = FMT_MONEY

    ws.freeze_panes = "A2"
    apply_auto_column_widths(ws)
    ws.column_dimensions["L"].width = 34
    return total_row


def _write_psi_master_sheet(
    ws,
    title: str,
    group_label: str,
    inbound_sheet: str,
    master_rows: list[dict[str, Any]],
) -> int:
    # Row 1: Title
    ws.merge_cells("A1:AC1")
    tcell = ws.cell(1, 1, title)
    tcell.fill = FILL_TITLE
    tcell.font = FONT_TITLE
    tcell.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 30

    # Row 2 & Row 3: Two-level corporate financial header (100% compatible with 物耗类/食品类 layout)
    top_headers = [
        (1, "序号", True), (2, "物料名称", True), (3, "物料编码", True), (4, "类别", True),
        (5, "购买日期", True), (6, "存放位置", True), (7, "单位", True),
        (8, "上月结存", False), (11, "本月购进", False), (14, "本月领出", False),
        (17, "内部转入", False), (20, "盘盈/盘亏", False), (23, "本月结存", False),
        (26, "金额平衡检验", True), (27, "盘点单位校验", True), (28, "单位一致性", True), (29, "异常提示", True),
    ]
    for col, label, vmerge in top_headers:
        ws.cell(2, col, label)
        if vmerge:
            ws.merge_cells(start_row=2, start_column=col, end_row=3, end_column=col)
        else:
            ws.merge_cells(start_row=2, start_column=col, end_row=2, end_column=col + 2)
            ws.cell(3, col, "数量")
            ws.cell(3, col + 1, "单价")
            ws.cell(3, col + 2, "金额")

    style_header_row(ws, 2, 29, fill=FILL_HEADER, font=FONT_HEADER, height=24)
    style_header_row(ws, 3, 29, fill=FILL_SUBHEADER, font=FONT_SUBHEADER, height=22)
    # Restore top-merged single cells font/fill cleanly
    for col, _, vmerge in top_headers:
        if vmerge:
            ws.cell(2, col).fill = FILL_HEADER
            ws.cell(2, col).font = FONT_HEADER

    for idx, item in enumerate(master_rows, 1):
        r = idx + 3
        ws.cell(r, 1, "=ROW()-3")
        ws.cell(r, 2, item["name"])
        c_code = ws.cell(r, 3, item["code"])
        c_code.number_format = FMT_TEXT
        ws.cell(r, 4, group_label)
        ws.cell(r, 5, "")
        ws.cell(r, 6, "")
        ws.cell(r, 7, item["unit"])

        # 上月结存 (H, I, J)
        ws.cell(r, 8, float(item["opening_qty"]))
        ws.cell(r, 9, f"=IFERROR(J{r}/H{r},0)")
        ws.cell(r, 10, float(q2(item["opening_amount"])))

        # 本月购进 (K, L, M) -> SUMIF from split inbound sheet (unique per SKU!)
        ws.cell(r, 11, f"=SUMIF('{inbound_sheet}'!B:B,C{r},'{inbound_sheet}'!G:G)")
        ws.cell(r, 12, f"=IFERROR(M{r}/K{r},0)")
        ws.cell(r, 13, f"=SUMIF('{inbound_sheet}'!B:B,C{r},'{inbound_sheet}'!I:I)")

        # 本月领出 (N, O, P) -> derived = opening + in - ending, weighted avg price
        ws.cell(r, 14, f"=H{r}+K{r}-W{r}")
        ws.cell(r, 15, f"=X{r}")
        ws.cell(r, 16, f"=N{r}*O{r}")

        # 内部转入 (Q:S) & 盘盈/盘亏 (T:V) reserved columns
        for col in range(17, 23):
            ws.cell(r, col, 0)

        # 本月结存 (W, X, Y) -> FIXED VLOOKUP col 6 in 物料盘点结果!B:G
        ws.cell(r, 23, f"=IFERROR(VLOOKUP(C{r},物料盘点结果!B:G,6,0),0)")
        ws.cell(r, 24, f"=IFERROR((J{r}+M{r})/(H{r}+K{r}),0)")
        ws.cell(r, 25, f"=W{r}*X{r}")

        # 审计与核对列 (Z, AA, AB, AC) -> FIXED VLOOKUP col 5 in 物料盘点结果!B:F
        ws.cell(r, 26, f"=ROUND(J{r}+M{r}-P{r}-Y{r},2)")
        ws.cell(r, 27, f'=IFERROR(VLOOKUP(C{r},物料盘点结果!B:F,5,0),"")')
        ws.cell(r, 28, f'=IF(AA{r}="","无盘点",IF(G{r}=AA{r},"一致","不一致"))')
        ws.cell(r, 29, f'=IF(N{r}<0,"盘盈/负领出",IF(AND(W{r}>0,X{r}=0),"有实盘无单价",""))')

        for col in range(1, 30):
            cell = ws.cell(r, col)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if idx % 2 == 0:
                cell.fill = FILL_ZEBRA
            if col in {1, 3, 4, 7, 27, 28, 29}:
                cell.alignment = ALIGN_CENTER
            elif col in {2, 5, 6}:
                cell.alignment = ALIGN_LEFT
            else:
                cell.alignment = ALIGN_RIGHT

        for col in (8, 11, 14, 17, 20, 23):
            ws.cell(r, col).number_format = FMT_QTY
        for col in (9, 12, 15, 18, 21, 24):
            ws.cell(r, col).number_format = FMT_PRICE
        for col in (10, 13, 16, 19, 22, 25, 26):
            ws.cell(r, col).number_format = FMT_MONEY

    total_row = len(master_rows) + 4
    ws.cell(total_row, 1, "合计")
    sum_cols = (8, 10, 11, 13, 14, 16, 17, 19, 20, 22, 23, 25, 26)
    for col in sum_cols:
        letter = get_column_letter(col)
        if master_rows:
            ws.cell(total_row, col, f"=SUM({letter}4:{letter}{total_row - 1})")
        else:
            ws.cell(total_row, col, 0)
    for col in range(1, 30):
        cell = ws.cell(total_row, col)
        cell.font = FONT_BOLD
        cell.fill = FILL_TOTAL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_RIGHT if col in sum_cols else ALIGN_CENTER
    for col in (8, 11, 14, 17, 20, 23):
        ws.cell(total_row, col).number_format = FMT_QTY
    for col in (10, 13, 16, 19, 22, 25, 26):
        ws.cell(total_row, col).number_format = FMT_MONEY

    ws.freeze_panes = "E4"
    apply_auto_column_widths(ws, min_width=9, max_width=32)
    ws.column_dimensions["A"].width = 7
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 14
    ws.column_dimensions["E"].width = 10
    ws.column_dimensions["F"].width = 10
    return total_row


def _write_count_sheet(ws, count_items: list[dict[str, Any]]) -> None:
    headers = ["序号", "物品编码", "物品名称", "规格型号", "物品类别", "单位", "盘点量", "主表覆盖校验"]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))

    for idx, item in enumerate(count_items, 1):
        r = idx + 1
        ws.cell(r, 1, "=ROW()-1")
        c_code = ws.cell(r, 2, item["code"])
        c_code.number_format = FMT_TEXT
        ws.cell(r, 3, item["name"])
        ws.cell(r, 4, item["spec"])
        ws.cell(r, 5, item["item_category"])
        ws.cell(r, 6, item["unit"])
        ws.cell(r, 7, float(item["qty"]))
        ws.cell(r, 8, f'=IF(COUNTIF(食品类!C:C,B{r})>0,"食品类",IF(COUNTIF(物耗类!C:C,B{r})>0,"物耗类","未匹配"))')
        for col in range(1, 9):
            cell = ws.cell(r, col)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if idx % 2 == 0:
                cell.fill = FILL_ZEBRA
            cell.alignment = ALIGN_RIGHT if col == 7 else (ALIGN_CENTER if col in {1, 2, 6, 8} else ALIGN_LEFT)
        ws.cell(r, 7).number_format = FMT_QTY

    ws.freeze_panes = "A2"
    apply_auto_column_widths(ws)


def _write_summary_sheet(
    ws,
    display_name: str,
    year: int,
    month: int,
    food_total_row: int,
    cons_total_row: int,
    has_freight: bool,
    freight_amount: Decimal | None,
    freight_remark: str,
    preparer: str,
) -> int:
    ws.merge_cells("A1:H1")
    t = ws.cell(1, 1, f"{year}年{month}月{display_name}各类物资进耗存报表")
    t.fill = FILL_TITLE
    t.font = FONT_TITLE
    t.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 30

    headers = ["序号", "类别", "期初库存（元）", "本月购入（元）", "本月发出（元）", "本月结存（元）", "备注", "结存勾稽差"]
    for c, h in enumerate(headers, 1):
        ws.cell(2, c, h)
    style_header_row(ws, 2, len(headers))

    rows_spec = [
        (4, 1, "食品类", f"=食品类!J{food_total_row}", f"=食品类!M{food_total_row}", f"=食品类!P{food_total_row}", "=C4+D4-E4", "", f"=ROUND(F4-食品类!Y{food_total_row},2)"),
        (5, 2, "物耗类", f"=物耗类!J{cons_total_row}", f"=物耗类!M{cons_total_row}", f"=物耗类!P{cons_total_row}", "=C5+D5-E5", "", f"=ROUND(F5-物耗类!Y{cons_total_row},2)"),
    ]
    for r, seq, cat, c_open, c_in, c_out, c_end, rem, chk in rows_spec:
        ws.cell(r, 1, seq)
        ws.cell(r, 2, cat)
        ws.cell(r, 3, c_open)
        ws.cell(r, 4, c_in)
        ws.cell(r, 5, c_out)
        ws.cell(r, 6, c_end)
        ws.cell(r, 7, rem)
        ws.cell(r, 8, chk)
        for col in range(1, 9):
            cell = ws.cell(r, col)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            cell.alignment = ALIGN_RIGHT if col in {3, 4, 5, 6, 8} else (ALIGN_CENTER if col in {1, 2} else ALIGN_LEFT)
        for col in (3, 4, 5, 6, 8):
            ws.cell(r, col).number_format = FMT_MONEY

    next_row = 6
    if has_freight:
        ws.cell(next_row, 1, 3)
        ws.cell(next_row, 2, "运费")
        if freight_amount is not None:
            ws.cell(next_row, 4, float(q2(freight_amount)))
        ws.cell(next_row, 7, freight_remark)
        for col in range(1, 9):
            cell = ws.cell(next_row, col)
            cell.font = FONT_BODY if freight_amount is not None else FONT_MANUAL
            cell.border = BORDER_CELL
            if freight_amount is None and col == 4:
                cell.fill = FILL_MANUAL
            cell.alignment = ALIGN_RIGHT if col in {3, 4, 5, 6, 8} else (ALIGN_CENTER if col in {1, 2} else ALIGN_LEFT)
        ws.cell(next_row, 4).number_format = FMT_MONEY
        next_row += 1

    tot_r = next_row
    ws.cell(tot_r, 1, "合计")
    for col in (3, 4, 5, 6, 8):
        letter = get_column_letter(col)
        ws.cell(tot_r, col, f"=SUM({letter}4:{letter}{tot_r - 1})")
    for col in range(1, 9):
        cell = ws.cell(tot_r, col)
        cell.font = FONT_BOLD
        cell.fill = FILL_TOTAL
        cell.border = BORDER_TOTAL
        cell.alignment = ALIGN_RIGHT if col in {3, 4, 5, 6, 8} else ALIGN_CENTER
    for col in (3, 4, 5, 6, 8):
        ws.cell(tot_r, col).number_format = FMT_MONEY

    ws.cell(tot_r + 2, 1, "部门复核：")
    ws.cell(tot_r + 2, 5, f"制表：{preparer}")
    apply_auto_column_widths(ws, min_width=12, max_width=40)
    return tot_r


def _write_monthly_report_sheet(
    ws,
    store_rules: dict[str, Any],
    year: int,
    month: int,
    period_start: date,
    period_end: date,
    revenue_total: Decimal,
    expenses_input: dict[str, Any],
    include_water_in_subtotal: bool,
    preparer: str,
) -> dict[str, int]:
    display_name = store_rules["display_name"]
    ws.merge_cells("A1:E1")
    t = ws.cell(1, 1, f"{display_name}{year}年{month}月份月报表")
    t.fill = FILL_TITLE
    t.font = FONT_TITLE
    t.alignment = ALIGN_CENTER
    ws.row_dimensions[1].height = 30

    ws.merge_cells("A2:E2")
    sub = ws.cell(2, 1, f"统计周期：{period_start.isoformat()} 至 {period_end.isoformat()}    单位：元")
    sub.font = FONT_SUBTITLE
    sub.alignment = ALIGN_RIGHT
    ws.row_dimensions[2].height = 20

    headers = ["序号", "类别", "明细", "金额（元）", "备注"]
    for c, h in enumerate(headers, 1):
        ws.cell(3, c, h)
    style_header_row(ws, 3, 5)

    # Row 4-5: Revenue
    ws.cell(4, 1, "=ROW()-3")
    ws.cell(4, 2, "收入")
    ws.cell(4, 3, store_rules["revenue_label"])
    ws.cell(4, 4, float(q2(revenue_total)))
    ws.cell(4, 5, "自动取自当期日营收报表")

    ws.cell(5, 1, "=ROW()-3")
    ws.cell(5, 3, "小计")
    ws.cell(5, 4, "=SUM(D4:D4)")

    # Row 6-8: Cost
    ws.cell(6, 1, "=ROW()-3")
    ws.cell(6, 2, "成本")
    ws.cell(6, 3, store_rules["food_cost_label"])
    ws.cell(6, 4, "=汇总!E4")

    ws.cell(7, 1, "=ROW()-3")
    ws.cell(7, 3, store_rules["consumable_cost_label"])
    ws.cell(7, 4, "=汇总!E5")

    ws.cell(8, 1, "=ROW()-3")
    ws.cell(8, 3, "小计")
    ws.cell(8, 4, "=SUM(D6:D7)")

    # Row 9+: Manual estimated expenses (highlighted yellow if blank for human entry!)
    exp_start = 9
    exp_items = store_rules["expense_items"]
    provided_exp = expenses_input.get("expenses", {}) if isinstance(expenses_input, dict) else {}
    provided_remarks = expenses_input.get("expense_remarks", {}) if isinstance(expenses_input, dict) else {}

    r = exp_start
    for idx, item in enumerate(exp_items):
        name = item["name"]
        ws.cell(r, 1, "=ROW()-3")
        if idx == 0:
            ws.cell(r, 2, "费用暂估")
        ws.cell(r, 3, name)
        val = parse_decimal(provided_exp.get(name), None)
        if val is not None:
            ws.cell(r, 4, float(q2(val)))
            ws.cell(r, 5, provided_remarks.get(name, item.get("default_remark", "")))
        else:
            ws.cell(r, 4, None)
            default_rem = item.get("default_remark", "")
            ws.cell(r, 5, f"待人工手填（{default_rem}）" if default_rem else "待人工手填")
        r += 1

    exp_end = r - 1
    exp_sub_row = r
    ws.cell(exp_sub_row, 1, "=ROW()-3")
    ws.cell(exp_sub_row, 3, "小计")
    # FIXED by default: include first row (水费) in expense subtotal!
    sum_start = exp_start if include_water_in_subtotal else min(exp_start + 1, exp_end)
    ws.cell(exp_sub_row, 4, f"=SUM(D{sum_start}:D{exp_end})")

    profit_row = exp_sub_row + 1
    ws.cell(profit_row, 1, "=ROW()-3")
    ws.cell(profit_row, 2, "利润")
    ws.cell(profit_row, 4, f"=D5-D8-D{exp_sub_row}")

    gm_row = profit_row + 1
    ws.cell(gm_row, 1, "=ROW()-3")
    ws.cell(gm_row, 2, "毛利率")
    ws.cell(gm_row, 4, "=IFERROR((D5-D8)/D5,0)")

    nm_row = gm_row + 1
    ws.cell(nm_row, 1, "=ROW()-3")
    ws.cell(nm_row, 2, "利润率")
    ws.cell(nm_row, 4, f"=IFERROR(D{profit_row}/D5,0)")

    traffic_row = nm_row + 1
    ws.cell(traffic_row, 1, "=ROW()-3")
    ws.cell(traffic_row, 2, "客源（人次）")
    traffic_val = parse_decimal(expenses_input.get("customer_traffic"), None) if isinstance(expenses_input, dict) else None
    ws.cell(traffic_row, 4, float(traffic_val) if traffic_val is not None else None)
    if traffic_val is None:
        ws.cell(traffic_row, 5, "待人工手填")

    # Apply borders, fills, fonts, and number formats
    subtotal_rows = {5, 8, exp_sub_row, profit_row}
    for row_i in range(4, traffic_row + 1):
        ws.row_dimensions[row_i].height = 22
        is_manual_blank = (exp_start <= row_i <= exp_end or row_i == traffic_row) and ws.cell(row_i, 4).value is None
        for col in range(1, 6):
            cell = ws.cell(row_i, col)
            cell.border = BORDER_TOTAL if row_i in subtotal_rows else BORDER_CELL
            if row_i in subtotal_rows:
                cell.fill = FILL_TOTAL
                cell.font = FONT_BOLD
            elif is_manual_blank and col in {4, 5}:
                cell.fill = FILL_MANUAL
                cell.font = FONT_MANUAL
            else:
                cell.font = FONT_BODY
            cell.alignment = ALIGN_RIGHT if col == 4 else (ALIGN_CENTER if col in {1, 2} else ALIGN_LEFT)
        if row_i in {gm_row, nm_row}:
            ws.cell(row_i, 4).number_format = FMT_PCT
        elif row_i == traffic_row:
            ws.cell(row_i, 4).number_format = FMT_QTY
        else:
            ws.cell(row_i, 4).number_format = FMT_MONEY

    sign_row = traffic_row + 2
    ws.cell(sign_row, 1, "总监：")
    ws.cell(sign_row, 3, "复核：")
    ws.cell(sign_row, 5, f"制表：{preparer}")
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 18
    ws.column_dimensions["E"].width = 34
    return {"exp_sub_row": exp_sub_row, "profit_row": profit_row}


def write_order_audit_workbook(
    path: Path,
    orders: list[dict[str, Any]],
    lines: list[dict[str, Any]],
    class_map: dict[str, tuple[str | None, str]],
) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "订货单明细汇总"
    headers = [
        "序号", "单据号", "订单日期", "预计发货日期", "物品编码", "物品名称",
        "规格型号", "物品类别", "入库归类", "归类依据", "订货单位", "订货数量",
        "接单数量", "基准单位", "基准单位数量", "合计金额", "折后合计金额", "供货机构", "来源文件",
    ]
    ws.append(headers)
    style_header_row(ws, 1, len(headers))
    for idx, x in enumerate(lines, 1):
        r = idx + 1
        grp, reason = class_map.get(x["code"], (None, "待确认分类"))
        ws.cell(r, 1, idx)
        ws.cell(r, 2, x["order_id"])
        ws.cell(r, 3, x["order_date"])
        ws.cell(r, 4, x["expected_ship_date"])
        c_code = ws.cell(r, 5, x["code"])
        c_code.number_format = FMT_TEXT
        ws.cell(r, 6, x["name"])
        ws.cell(r, 7, x["spec"])
        ws.cell(r, 8, x["item_category"])
        ws.cell(r, 9, grp or "待确认分类")
        ws.cell(r, 10, reason)
        ws.cell(r, 11, x["order_unit"])
        ws.cell(r, 12, float(x["order_qty"]))
        ws.cell(r, 13, float(x["accepted_qty"]))
        ws.cell(r, 14, x["base_unit"])
        ws.cell(r, 15, float(x["base_qty"]))
        ws.cell(r, 16, float(q2(x["gross_amount"])))
        ws.cell(r, 17, float(q2(x["net_amount"])))
        ws.cell(r, 18, x["supplier"])
        ws.cell(r, 19, x["source_file"])
        for col in range(1, len(headers) + 1):
            cell = ws.cell(r, col)
            cell.font = FONT_BODY
            cell.border = BORDER_CELL
            if not grp and col == 9:
                cell.fill = FILL_WARN
                cell.font = FONT_WARN
        ws.cell(r, 15).number_format = FMT_QTY
        ws.cell(r, 16).number_format = FMT_MONEY
        ws.cell(r, 17).number_format = FMT_MONEY
    tot_r = len(lines) + 2
    ws.cell(tot_r, 1, "合计")
    if lines:
        ws.cell(tot_r, 15, f"=SUM(O2:O{tot_r - 1})")
        ws.cell(tot_r, 16, f"=SUM(P2:P{tot_r - 1})")
        ws.cell(tot_r, 17, f"=SUM(Q2:Q{tot_r - 1})")
    for col in range(1, len(headers) + 1):
        ws.cell(tot_r, col).font = FONT_BOLD
        ws.cell(tot_r, col).fill = FILL_TOTAL
        ws.cell(tot_r, col).border = BORDER_TOTAL
    ws.freeze_panes = "A2"
    apply_auto_column_widths(ws)

    # Second sheet: order headers + freight reconciliation
    ws_h = wb.create_sheet("订货单头与运费")
    h_headers = ["序号", "单据号", "订单日期", "预计发货日期", "供货机构", "明细行数", "单头金额", "明细合计", "配送费用", "配送自定义费用", "运费小计", "来源文件"]
    ws_h.append(h_headers)
    style_header_row(ws_h, 1, len(h_headers))
    for idx, o in enumerate(orders, 1):
        r = idx + 1
        ws_h.cell(r, 1, idx)
        ws_h.cell(r, 2, o["order_id"])
        ws_h.cell(r, 3, o["order_date"])
        ws_h.cell(r, 4, ", ".join(o["expected_ship_dates"]))
        ws_h.cell(r, 5, o["supplier"])
        ws_h.cell(r, 6, o["line_count"])
        ws_h.cell(r, 7, float(q2(o["header_amount"])))
        ws_h.cell(r, 8, float(q2(o["detail_amount"])))
        ws_h.cell(r, 9, float(q2(o["shipping_fee"])))
        ws_h.cell(r, 10, float(q2(o["shipping_custom_fee"])))
        ws_h.cell(r, 11, f"=I{r}+J{r}")
        ws_h.cell(r, 12, o["source_file"])
        for col in range(1, len(h_headers) + 1):
            ws_h.cell(r, col).font = FONT_BODY
            ws_h.cell(r, col).border = BORDER_CELL
        for col in (7, 8, 9, 10, 11):
            ws_h.cell(r, col).number_format = FMT_MONEY
    ht = len(orders) + 2
    ws_h.cell(ht, 1, "合计")
    if orders:
        for col in (6, 7, 8, 9, 10, 11):
            ltr = get_column_letter(col)
            ws_h.cell(ht, col, f"=SUM({ltr}2:{ltr}{ht - 1})")
    for col in range(1, len(h_headers) + 1):
        ws_h.cell(ht, col).font = FONT_BOLD
        ws_h.cell(ht, col).fill = FILL_TOTAL
        ws_h.cell(ht, col).border = BORDER_TOTAL
    ws_h.freeze_panes = "A2"
    apply_auto_column_widths(ws_h)

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def write_brief_presentation_workbook(
    path: Path,
    store_rules: dict[str, Any],
    year: int,
    month: int,
    period_start: date,
    period_end: date,
    revenue_total: Decimal,
    food_computed: list[dict[str, Any]],
    cons_computed: list[dict[str, Any]],
    freight_amount: Decimal | None,
    expenses_input: dict[str, Any],
    include_water_in_subtotal: bool,
    preparer: str,
) -> None:
    """Optional 4-sheet executive summary workbook (月度经营报表 / 各类物资进耗存 / 食品类进销存 / 物耗类进销存)."""
    wb = Workbook()
    ws_m = wb.active
    ws_m.title = "月度经营报表"
    ws_s = wb.create_sheet("各类物资进耗存")
    ws_f = wb.create_sheet("食品类进销存")
    ws_c = wb.create_sheet("物耗类进销存")

    def fill_detail(ws, sheet_title: str, rows_data: list[dict[str, Any]], cat_lbl: str) -> int:
        ws.merge_cells("A1:Q1")
        ws.cell(1, 1, sheet_title).fill = FILL_TITLE
        ws.cell(1, 1).font = FONT_TITLE
        ws.cell(1, 1).alignment = ALIGN_CENTER
        ws.row_dimensions[1].height = 28
        ws.merge_cells("A2:Q2")
        ws.cell(2, 1, f"统计周期：{period_start.isoformat()} 至 {period_end.isoformat()}    单位：元").font = FONT_SUBTITLE
        ws.cell(2, 1).alignment = ALIGN_RIGHT

        top = [(1, "序号", True), (2, "物料名称", True), (3, "物料编码", True), (4, "类别", True), (5, "单位", True),
               (6, "上月结存", False), (9, "本月购进", False), (12, "本月领出", False), (15, "本月结存", False)]
        for col, lbl, vm in top:
            ws.cell(3, col, lbl)
            if vm:
                ws.merge_cells(start_row=3, start_column=col, end_row=4, end_column=col)
            else:
                ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + 2)
                ws.cell(4, col, "数量")
                ws.cell(4, col + 1, "单价")
                ws.cell(4, col + 2, "金额")
        style_header_row(ws, 3, 17, FILL_HEADER, FONT_HEADER, 24)
        style_header_row(ws, 4, 17, FILL_SUBHEADER, FONT_SUBHEADER, 22)
        for col, _, vm in top:
            if vm:
                ws.cell(3, col).fill = FILL_HEADER
                ws.cell(3, col).font = FONT_HEADER

        for idx, item in enumerate(rows_data, 1):
            r = idx + 4
            ws.cell(r, 1, idx)
            ws.cell(r, 2, item["name"])
            ws.cell(r, 3, item["code"]).number_format = FMT_TEXT
            ws.cell(r, 4, cat_lbl)
            ws.cell(r, 5, item["unit"])
            ws.cell(r, 6, float(item["open_qty"]))
            ws.cell(r, 7, f"=IFERROR(H{r}/F{r},0)")
            ws.cell(r, 8, float(q2(item["open_amt"])))
            ws.cell(r, 9, float(item["in_qty"]))
            ws.cell(r, 10, f"=IFERROR(K{r}/I{r},0)")
            ws.cell(r, 11, float(q2(item["in_amt"])))
            ws.cell(r, 12, f"=F{r}+I{r}-O{r}")
            ws.cell(r, 13, f"=P{r}")
            ws.cell(r, 14, f"=L{r}*M{r}")
            ws.cell(r, 15, float(item["end_qty"]))
            ws.cell(r, 16, f"=IFERROR((H{r}+K{r})/(F{r}+I{r}),0)")
            ws.cell(r, 17, f"=O{r}*P{r}")
            for col in range(1, 18):
                ws.cell(r, col).font = FONT_BODY
                ws.cell(r, col).border = BORDER_CELL
            for col in (6, 9, 12, 15):
                ws.cell(r, col).number_format = FMT_QTY
            for col in (7, 10, 13, 16):
                ws.cell(r, col).number_format = FMT_PRICE
            for col in (8, 11, 14, 17):
                ws.cell(r, col).number_format = FMT_MONEY

        tot = len(rows_data) + 5
        ws.cell(tot, 1, "合计")
        for col in (6, 8, 9, 11, 12, 14, 15, 17):
            ltr = get_column_letter(col)
            ws.cell(tot, col, f"=SUM({ltr}5:{ltr}{tot - 1})" if rows_data else 0)
        for col in range(1, 18):
            ws.cell(tot, col).font = FONT_BOLD
            ws.cell(tot, col).fill = FILL_TOTAL
            ws.cell(tot, col).border = BORDER_TOTAL
        ws.freeze_panes = "D5"
        apply_auto_column_widths(ws)
        return tot

    dn = store_rules["display_name"]
    f_tot = fill_detail(ws_f, f"{year}年{month}月{dn}进销存报表（食品类）", food_computed, "食品类")
    c_tot = fill_detail(ws_c, f"{year}年{month}月{dn}进销存报表（物耗类）", cons_computed, "物耗类")

    # 各类物资进耗存
    ws_s.merge_cells("A1:G1")
    ws_s.cell(1, 1, f"{year}年{month}月{dn}各类物资进耗存报表").fill = FILL_TITLE
    ws_s.cell(1, 1).font = FONT_TITLE
    ws_s.cell(1, 1).alignment = ALIGN_CENTER
    for c, h in enumerate(["序号", "类别", "期初库存（元）", "本月购入（元）", "本月发出（元）", "本月结存（元）", "备注"], 1):
        ws_s.cell(3, c, h)
    style_header_row(ws_s, 3, 7)
    ws_s.cell(4, 1, 1); ws_s.cell(4, 2, "食品类")
    ws_s.cell(4, 3, f"=食品类进销存!H{f_tot}"); ws_s.cell(4, 4, f"=食品类进销存!K{f_tot}")
    ws_s.cell(4, 5, f"=食品类进销存!N{f_tot}"); ws_s.cell(4, 6, f"=食品类进销存!Q{f_tot}")
    ws_s.cell(5, 1, 2); ws_s.cell(5, 2, "物耗类")
    ws_s.cell(5, 3, f"=物耗类进销存!H{c_tot}"); ws_s.cell(5, 4, f"=物耗类进销存!K{c_tot}")
    ws_s.cell(5, 5, f"=物耗类进销存!N{c_tot}"); ws_s.cell(5, 6, f"=物耗类进销存!Q{c_tot}")
    nr = 6
    if store_rules.get("has_freight_row"):
        ws_s.cell(nr, 1, 3); ws_s.cell(nr, 2, "运费")
        if freight_amount is not None:
            ws_s.cell(nr, 4, float(q2(freight_amount)))
        nr += 1
    ws_s.cell(nr, 1, "合计")
    for col in (3, 4, 5, 6):
        ltr = get_column_letter(col)
        ws_s.cell(nr, col, f"=SUM({ltr}4:{ltr}{nr - 1})")
    for r_i in range(4, nr + 1):
        for col in range(1, 8):
            ws_s.cell(r_i, col).border = BORDER_TOTAL if r_i == nr else BORDER_CELL
            ws_s.cell(r_i, col).font = FONT_BOLD if r_i == nr else FONT_BODY
            if r_i == nr:
                ws_s.cell(r_i, col).fill = FILL_TOTAL
            if col in {3, 4, 5, 6}:
                ws_s.cell(r_i, col).number_format = FMT_MONEY
    apply_auto_column_widths(ws_s)

    # 月度经营报表 (link to 各类物资进耗存)
    _write_monthly_report_sheet(
        ws_m, store_rules, year, month, period_start, period_end,
        revenue_total, expenses_input, include_water_in_subtotal, preparer,
    )
    ws_m.cell(6, 4, "=各类物资进耗存!E4")
    ws_m.cell(7, 4, "=各类物资进耗存!E5")

    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def run_catering_psi(job: dict[str, Any], policy: dict[str, Any]) -> dict[str, Any]:
    store = job["store"]
    rules_db = load_category_rules()
    if store not in rules_db or store not in {"molly", "paris_baguette"}:
        raise ValueError(f"Unsupported catering store profile: {store}")
    store_rules = rules_db[store]

    year = int(job["year"])
    month = int(job["month"])
    default_start, default_end = default_period_bounds(year, month, store_rules["period_mode"])
    period_start = parse_date(job.get("period_start")) or default_start
    period_end = parse_date(job.get("period_end")) or default_end

    inputs = job["inputs"]
    order_paths = [Path(p) for p in inputs.get("orders", [])]
    count_paths = [Path(p) for p in inputs.get("counts", [])]
    revenue_paths = [Path(p) for p in inputs.get("revenues", [])]
    prior_path = Path(inputs["prior_finance"]) if inputs.get("prior_finance") else None
    bootstrap_path = Path(inputs["bootstrap_baseline"]) if inputs.get("bootstrap_baseline") else None
    expenses_input = job.get("expenses_config") or {}

    # 1. Load opening master (either prior month ending->opening OR bootstrap baseline opening->opening)
    if prior_path:
        opening = load_opening_master(prior_path, store, take_ending=True)
    elif bootstrap_path:
        opening = load_opening_master(bootstrap_path, store, take_ending=False)
    else:
        opening = load_opening_master(None, store, take_ending=True)

    history_map: dict[str, str] = {}
    for c in opening["食品类"]:
        history_map[c] = "食品类"
    for c in opening["物耗类"]:
        history_map[c] = "物耗类"

    # 2. Ingest orders, counts, revenue
    ord_res = ingest_orders(order_paths, store, period_start, period_end, policy["orderDateBasis"])
    cnt_res = ingest_inventory_counts(count_paths, store)
    rev_res = ingest_revenue(revenue_paths, period_start, period_end, year, month)

    preparer = norm_str(job.get("preparer")) or norm_str(expenses_input.get("preparer")) or rev_res["preparer"] or ""

    # 3. Merge duplicate SKUs in orders & classify via 3-tier deterministic chain
    merged_inbound: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for x in ord_res["lines"]:
        code = x["code"]
        entry = merged_inbound.get(code)
        if entry is None:
            merged_inbound[code] = {
                "code": code,
                "name": x["name"],
                "spec": x["spec"],
                "item_category": x["item_category"],
                "base_unit": x["base_unit"],
                "base_qty": x["base_qty"],
                "net_amount": x["net_amount"],
                "gross_amount": x["gross_amount"],
                "order_count": 1,
                "order_ids": [x["order_id"]],
                "supplier": x["supplier"],
            }
        else:
            entry["base_qty"] += x["base_qty"]
            entry["net_amount"] += x["net_amount"]
            entry["gross_amount"] += x["gross_amount"]
            entry["order_count"] += 1
            if x["order_id"] not in entry["order_ids"]:
                entry["order_ids"].append(x["order_id"])
            if not entry["base_unit"] and x["base_unit"]:
                entry["base_unit"] = x["base_unit"]

    inbound_food: list[dict[str, Any]] = []
    inbound_cons: list[dict[str, Any]] = []
    unknown_items: list[dict[str, Any]] = []
    class_map: dict[str, tuple[str | None, str]] = {}

    for code, entry in merged_inbound.items():
        grp, reason = classify_item(code, entry["name"], entry["item_category"], store, history_map, policy, store_rules)
        entry["classification_reason"] = reason
        class_map[code] = (grp, reason)
        if grp == "食品类":
            inbound_food.append(entry)
        elif grp == "物耗类":
            inbound_cons.append(entry)
        else:
            unknown_items.append({
                "source": "物料入库",
                "code": code,
                "name": entry["name"],
                "item_category": entry["item_category"],
                "unit": entry["base_unit"],
                "qty": float(entry["base_qty"]),
                "amount": to_float(entry["net_amount"]),
                "reason": reason,
            })

    # 4. Build unified master lists (prior master + newly arrived inbound SKUs + unmatched count SKUs)
    food_master: OrderedDict[str, dict[str, Any]] = OrderedDict(opening["食品类"])
    cons_master: OrderedDict[str, dict[str, Any]] = OrderedDict(opening["物耗类"])
    added_new_skus: list[dict[str, Any]] = []

    for grp_name, target_master, in_list in (("食品类", food_master, inbound_food), ("物耗类", cons_master, inbound_cons)):
        for entry in in_list:
            code = entry["code"]
            if code not in target_master:
                target_master[code] = {
                    "code": code,
                    "name": entry["name"],
                    "group": grp_name,
                    "unit": entry["base_unit"],
                    "supplier": entry["supplier"],
                    "opening_qty": Decimal(0),
                    "opening_amount": Decimal(0),
                }
                added_new_skus.append({"source": "物料入库", "group": grp_name, "code": code, "name": entry["name"], "unit": entry["base_unit"], "reason": entry["classification_reason"]})
            elif not target_master[code]["unit"] and entry["base_unit"]:
                target_master[code]["unit"] = entry["base_unit"]

    # Also ensure every inventory count item is mapped into food_master or cons_master (ZERO #N/A!)
    count_list = list(cnt_res["items"].values())
    for c_item in count_list:
        code = c_item["code"]
        if code in food_master:
            if not food_master[code]["unit"] and c_item["unit"]:
                food_master[code]["unit"] = c_item["unit"]
            continue
        if code in cons_master:
            if not cons_master[code]["unit"] and c_item["unit"]:
                cons_master[code]["unit"] = c_item["unit"]
            continue
        grp, reason = classify_item(
            code, c_item["name"], c_item["item_category"], store, history_map, policy, store_rules,
            explicit_group=c_item.get("explicit_group", ""),
        )
        if grp == "食品类":
            food_master[code] = {
                "code": code, "name": c_item["name"], "group": "食品类", "unit": c_item["unit"],
                "supplier": "", "opening_qty": Decimal(0), "opening_amount": Decimal(0),
            }
            added_new_skus.append({"source": "盘点单", "group": "食品类", "code": code, "name": c_item["name"], "unit": c_item["unit"], "reason": reason})
        elif grp == "物耗类":
            cons_master[code] = {
                "code": code, "name": c_item["name"], "group": "物耗类", "unit": c_item["unit"],
                "supplier": "", "opening_qty": Decimal(0), "opening_amount": Decimal(0),
            }
            added_new_skus.append({"source": "盘点单", "group": "物耗类", "code": code, "name": c_item["name"], "unit": c_item["unit"], "reason": reason})
        else:
            unknown_items.append({
                "source": "盘点单",
                "code": code,
                "name": c_item["name"],
                "item_category": c_item["item_category"],
                "unit": c_item["unit"],
                "qty": float(c_item["qty"]),
                "amount": to_float(c_item["reported_amount"]),
                "reason": reason,
            })

    # 5. Compute exact Python-side shadow numbers for reconciliation & anomaly detection
    in_food_map = {x["code"]: x for x in inbound_food}
    in_cons_map = {x["code"]: x for x in inbound_cons}
    cnt_map = cnt_res["items"]

    def compute_group_metrics(master_dict: OrderedDict[str, dict[str, Any]], in_map: dict[str, dict[str, Any]], grp: str):
        computed_rows = []
        anomalies = []
        tot = {"open_amt": Decimal(0), "in_amt": Decimal(0), "out_amt": Decimal(0), "end_amt": Decimal(0)}
        for code, m in master_dict.items():
            oq = m["opening_qty"]
            oa = m["opening_amount"]
            in_e = in_map.get(code)
            iq = in_e["base_qty"] if in_e else Decimal(0)
            ia = in_e["net_amount"] if in_e else Decimal(0)
            ce = cnt_map.get(code)
            eq = ce["qty"] if ce else Decimal(0)
            tot_q = oq + iq
            price = (oa + ia) / tot_q if tot_q != 0 else Decimal(0)
            out_q = oq + iq - eq
            out_a = out_q * price
            end_a = eq * price
            tot["open_amt"] += oa
            tot["in_amt"] += ia
            tot["out_amt"] += out_a
            tot["end_amt"] += end_a
            if out_q < Decimal("-0.0001"):
                anomalies.append({
                    "type": "negative_issue_surplus",
                    "group": grp, "code": code, "name": m["name"],
                    "opening_qty": float(oq), "in_qty": float(iq), "count_qty": float(eq),
                    "derived_issue_qty": float(out_q),
                    "detail": f"盘点实盘({eq}) > 期初({oq})+购进({iq})，倒挤领出为负({out_q})，请财务核查是否盘盈或漏入库",
                })
            if eq > 0 and price == 0:
                anomalies.append({
                    "type": "count_without_cost_basis",
                    "group": grp, "code": code, "name": m["name"],
                    "count_qty": float(eq), "unit": m["unit"],
                    "detail": f"期末实盘 {eq}{m['unit']} 但期初与本月均无购入成本，加权单价为 0，请财务补核单价",
                })
            if ce and ce["unit"] and m["unit"] and ce["unit"] != m["unit"]:
                anomalies.append({
                    "type": "unit_mismatch",
                    "group": grp, "code": code, "name": m["name"],
                    "master_unit": m["unit"], "count_unit": ce["unit"],
                    "detail": f"主表单位({m['unit']}) 与盘点单位({ce['unit']}) 不一致",
                })
            computed_rows.append({
                "code": code, "name": m["name"], "unit": m["unit"],
                "open_qty": oq, "open_amt": oa, "in_qty": iq, "in_amt": ia,
                "out_qty": out_q, "out_amt": out_a, "end_qty": eq, "end_amt": end_a, "price": price,
            })
        return computed_rows, tot, anomalies

    food_rows_calc, food_tot, food_anom = compute_group_metrics(food_master, in_food_map, "食品类")
    cons_rows_calc, cons_tot, cons_anom = compute_group_metrics(cons_master, in_cons_map, "物耗类")

    # 6. Freight handling
    freight_override = parse_decimal(expenses_input.get("freight_override"), None) if isinstance(expenses_input, dict) else None
    if not store_rules.get("has_freight_row", False):
        freight_amount: Decimal | None = None
        freight_remark = ""
    elif freight_override is not None:
        freight_amount = freight_override
        freight_remark = f"手工覆写运费（订单表头配送费合计 {q2(ord_res['freight']['total'])} 元）"
    elif policy.get("autoFreightFromOrders", True):
        freight_amount = ord_res["freight"]["total"]
        freight_remark = (
            f"自动汇总订货单配送费 {q2(ord_res['freight']['shipping_fee'])} 元"
            f" + 自定义配送费 {q2(ord_res['freight']['shipping_custom_fee'])} 元（支持人工覆写）"
        )
    else:
        freight_amount = None
        freight_remark = "待人工手填"

    # 7. Write primary 7-sheet live-formula Finance Workbook
    out_dir = Path(job["output_dir"])
    out_dir.mkdir(parents=True, exist_ok=True)
    dn = store_rules["display_name"]
    finance_xlsx = out_dir / f"{year}年{month}月{dn}入销存报表发财务.xlsx"

    wb = Workbook()
    ws_month = wb.active
    ws_month.title = "月报表"
    ws_sum = wb.create_sheet("汇总")
    ws_food = wb.create_sheet("食品类")
    ws_cons = wb.create_sheet("物耗类")
    ws_cnt = wb.create_sheet("物料盘点结果")
    ws_in_f = wb.create_sheet("物料入库-食品")
    ws_in_c = wb.create_sheet("物料入库-物耗")

    _write_inbound_sheet(ws_in_f, "物料入库-食品", inbound_food, "食品类")
    _write_inbound_sheet(ws_in_c, "物料入库-物耗", inbound_cons, "物耗类")
    _write_count_sheet(ws_cnt, count_list)
    food_tot_r = _write_psi_master_sheet(ws_food, f"{year}年{month}月{dn}进销存报表（食品类）", "食品类", "物料入库-食品", list(food_master.values()))
    cons_tot_r = _write_psi_master_sheet(ws_cons, f"{year}年{month}月{dn}进销存报表（物耗类）", "物耗类", "物料入库-物耗", list(cons_master.values()))
    _write_summary_sheet(
        ws_sum, dn, year, month, food_tot_r, cons_tot_r,
        bool(store_rules.get("has_freight_row", False)), freight_amount, freight_remark, preparer,
    )
    _write_monthly_report_sheet(
        ws_month, store_rules, year, month, period_start, period_end,
        rev_res["total_revenue"], expenses_input, policy["includeWaterFeeInSubtotal"], preparer,
    )
    wb.save(finance_xlsx)
    finance_audit = audit_workbook(finance_xlsx)

    artifacts: list[dict[str, Any]] = [
        {"role": "finance_workbook", "path": str(finance_xlsx), "sha256": sha256_file(finance_xlsx), "audit": finance_audit}
    ]

    # 8. Optional standalone order detail workbook (default ON when orders exist)
    if job.get("export_order_audit", True) and ord_res["lines"]:
        order_xlsx = out_dir / f"{year}年{month}月{dn}订货单明细汇总.xlsx"
        write_order_audit_workbook(order_xlsx, ord_res["orders"], ord_res["lines"], class_map)
        artifacts.append({
            "role": "order_detail_audit",
            "path": str(order_xlsx),
            "sha256": sha256_file(order_xlsx),
            "audit": audit_workbook(order_xlsx),
        })

    # 9. Optional 4-sheet simplified management presentation workbook
    if job.get("export_brief", False):
        brief_xlsx = out_dir / f"{year}年{month}月{dn}入销存管理汇报精简版.xlsx"
        write_brief_presentation_workbook(
            brief_xlsx, store_rules, year, month, period_start, period_end,
            rev_res["total_revenue"], food_rows_calc, cons_rows_calc,
            freight_amount, expenses_input, policy["includeWaterFeeInSubtotal"], preparer,
        )
        artifacts.append({
            "role": "brief_presentation",
            "path": str(brief_xlsx),
            "sha256": sha256_file(brief_xlsx),
            "audit": audit_workbook(brief_xlsx),
        })

    # 10. Baseline diff attribution (when historical manual baseline is provided)
    baseline_diff: dict[str, Any] | None = None
    if bootstrap_path and bootstrap_path.exists():
        base = _extract_baseline_summary(bootstrap_path)
        new_vals = {
            "revenue": to_float(rev_res["total_revenue"]),
            "food_opening": to_float(food_tot["open_amt"]),
            "food_in": to_float(food_tot["in_amt"]),
            "food_issued": to_float(food_tot["out_amt"]),
            "food_ending": to_float(food_tot["end_amt"]),
            "cons_opening": to_float(cons_tot["open_amt"]),
            "cons_in": to_float(cons_tot["in_amt"]),
            "cons_issued": to_float(cons_tot["out_amt"]),
            "cons_ending": to_float(cons_tot["end_amt"]),
            "freight": to_float(freight_amount) if freight_amount is not None else 0.0,
        }
        items_diff = []
        labels = [
            ("revenue", "营业收入"),
            ("food_opening", "食品类-期初库存"),
            ("food_in", "食品类-本月购入"),
            ("food_issued", "食品类-本月发出"),
            ("food_ending", "食品类-本月结存"),
            ("cons_opening", "物耗类-期初库存"),
            ("cons_in", "物耗类-本月购入"),
            ("cons_issued", "物耗类-本月发出"),
            ("cons_ending", "物耗类-本月结存"),
            ("freight", "运费"),
        ]
        for key, lbl in labels:
            old_v = base.get(key)
            new_v = new_vals.get(key)
            if old_v is not None and new_v is not None:
                items_diff.append({
                    "metric": lbl,
                    "baseline_manual": old_v,
                    "new_automated": new_v,
                    "delta": round(new_v - old_v, 2),
                })
        baseline_diff = {
            "baseline_file": base["file"],
            "comparison": items_diff,
            "root_causes": [
                "订货单按「订单日期」口径纳入当期：将月末下单、次月预计发货的跨月单纳入本月购入（明细见下表）。",
                "修复原底稿「食品类!W」列 99 行 VLOOKUP(..., 物料盘点结果!B:G, 8, 0) 列号越界静默归 0 缺陷，统一使用列号 6 准确拉取实盘结存。",
                "按物品编码合并同类项并拆分为「物料入库-食品」与「物料入库-物耗」，全表统一保留前导零文本编码并补齐基准单位。",
                "自动将盘点单中未进入原主表的物料编码追加进对应主表，消除 #N/A。",
                "修复原底稿「月报表」费用小计 SUM(D10:D14) 漏算水费 D9 的手误，且水电工资等人工暂估项默认留空标黄待手填。",
                "运费自动汇总订货单表头「配送费用 + 配送自定义费用」并在备注列明细（支持手工覆写）。",
            ],
        }

    # 11. Write Markdown Reconciliation & Diff Report
    report_md = out_dir / f"{year}年{month}月{dn}核对与差异报告.md"
    md_lines = [
        f"# {year}年{month}月 {dn} 进销存财务报表核对与差异报告",
        "",
        f"- **统计周期**：{period_start.isoformat()} 至 {period_end.isoformat()}",
        f"- **订货单口径**：`{policy['orderDateBasis']}`（纳入 {len(ord_res['orders'])} 单 / {len(ord_res['lines'])} 原始明细行 → 合并为 食品 {len(inbound_food)} 项 + 物耗 {len(inbound_cons)} 项）",
        f"- **期初来源**：{opening['source'] or '无（空期初）'}（模式：`{opening['mode']}`）",
        f"- **公式静态体检**：共 {finance_audit['total_formulas']} 个活公式，公式错误数 **{finance_audit['error_count']}**",
        "",
        "## 核心财务汇总（元）",
        "",
        "| 指标 | 金额（元） |",
        "| --- | ---: |",
        f"| 营业收入（{store_rules['revenue_label']}） | {to_float(rev_res['total_revenue']):,.2f} |",
        f"| 食品类：期初 / 购入 / 发出 / 结存 | {to_float(food_tot['open_amt']):,.2f} / {to_float(food_tot['in_amt']):,.2f} / {to_float(food_tot['out_amt']):,.2f} / {to_float(food_tot['end_amt']):,.2f} |",
        f"| 物耗类：期初 / 购入 / 发出 / 结存 | {to_float(cons_tot['open_amt']):,.2f} / {to_float(cons_tot['in_amt']):,.2f} / {to_float(cons_tot['out_amt']):,.2f} / {to_float(cons_tot['end_amt']):,.2f} |",
    ]
    if freight_amount is not None:
        md_lines.append(f"| 运费（订货单配送费合计） | {to_float(freight_amount):,.2f} |")
    md_lines.append("")

    if job.get("skipped_pdfs"):
        md_lines.append("## 优先读取 Excel 跳过的同名 PDF")
        md_lines.append("")
        for sp in job["skipped_pdfs"]:
            md_lines.append(f"- 跳过 `{sp['pdf']}` → 优先读取 `{sp['preferred_excel']}`")
        md_lines.append("")

    if ord_res["cross_month_shipping"]:
        md_lines.append("## 跨月发货订货单留痕（按订单日期纳入当期）")
        md_lines.append("")
        md_lines.append("| 单据号 | 订单日期 | 预计发货日期 | 明细行数 | 折后金额（元） | 配送费（元） |")
        md_lines.append("| --- | --- | --- | ---: | ---: | ---: |")
        for cm in ord_res["cross_month_shipping"]:
            md_lines.append(
                f"| {cm['order_id']} | {cm['order_date']} | {', '.join(cm['expected_ship_dates'])} | "
                f"{cm['line_count']} | {cm['amount']:,.2f} | {cm['shipping_fee'] + cm['shipping_custom_fee']:,.2f} |"
            )
        md_lines.append("")

    if baseline_diff:
        md_lines.append(f"## 与人工历史底稿（{baseline_diff['baseline_file']}）逐项差异说明")
        md_lines.append("")
        md_lines.append("| 核算项目 | 历史人工底稿（元） | 本次自动生成（元） | 差异（新 - 旧） |")
        md_lines.append("| --- | ---: | ---: | ---: |")
        for d in baseline_diff["comparison"]:
            md_lines.append(f"| {d['metric']} | {d['baseline_manual']:,.2f} | {d['new_automated']:,.2f} | {d['delta']:+,.2f} |")
        md_lines.append("")
        md_lines.append("**差异成因逐项说明**：")
        for idx, rc in enumerate(baseline_diff["root_causes"], 1):
            md_lines.append(f"{idx}. {rc}")
        md_lines.append("")

    all_anomalies = food_anom + cons_anom
    if all_anomalies:
        md_lines.append("## 业务异常与财务复核告警")
        md_lines.append("")
        for a in all_anomalies:
            md_lines.append(f"- **[{a['group']}]** `{a['code']}` {a['name']}：{a['detail']}")
        md_lines.append("")

    if unknown_items:
        md_lines.append("## 待确认分类新品清单（未静默误分）")
        md_lines.append("")
        md_lines.append("请将以下编码归类（`食品类` 或 `物耗类`）加入 ASC `rules.json` 的 `customCategoryOverrides` 后重跑：")
        md_lines.append("")
        for u in unknown_items:
            md_lines.append(f"- `{u['code']}` {u['name']}（来源：{u['source']}，类别：{u['item_category'] or '空'}，数量：{u['qty']}，金额：{u['amount']:,.2f}）")
        md_lines.append("")

    if added_new_skus:
        md_lines.append(f"## 本期自动追加至主表的新增物料（共 {len(added_new_skus)} 项）")
        md_lines.append("")
        for ns in added_new_skus[:40]:
            md_lines.append(f"- [{ns['group']}] `{ns['code']}` {ns['name']}（单位：{ns['unit'] or '空'}，来源：{ns['source']}，依据：{ns['reason']}）")
        if len(added_new_skus) > 40:
            md_lines.append(f"- ……其余 {len(added_new_skus) - 40} 项详见工作簿明细")
        md_lines.append("")

    report_md.write_text("\n".join(md_lines).strip() + "\n", encoding="utf-8")
    artifacts.append({"role": "reconciliation_report_md", "path": str(report_md), "sha256": sha256_file(report_md)})

    return {
        "version": 1,
        "store": store,
        "display_name": dn,
        "period": {"year": year, "month": month, "start": period_start.isoformat(), "end": period_end.isoformat()},
        "policy": policy,
        "summary": {
            "revenue": to_float(rev_res["total_revenue"]),
            "revenue_days": rev_res["days"],
            "orders_included": len(ord_res["orders"]),
            "orders_excluded": len(ord_res["excluded_orders"]),
            "order_raw_lines": len(ord_res["lines"]),
            "inbound_food_skus": len(inbound_food),
            "inbound_cons_skus": len(inbound_cons),
            "count_skus": len(count_list),
            "food_master_skus": len(food_master),
            "cons_master_skus": len(cons_master),
            "food": {k: to_float(v) for k, v in food_tot.items()},
            "consumable": {k: to_float(v) for k, v in cons_tot.items()},
            "freight": to_float(freight_amount) if freight_amount is not None else None,
            "unknown_category_count": len(unknown_items),
            "needs_classification_review": len(unknown_items) > 0,
            "anomaly_count": len(all_anomalies),
        },
        "skipped_pdfs": job.get("skipped_pdfs", []),
        "cross_month_shipping": ord_res["cross_month_shipping"],
        "unknown_category_items": unknown_items,
        "anomalies": all_anomalies,
        "warnings": ord_res["warnings"] + cnt_res["warnings"] + rev_res["warnings"],
        "baseline_diff": baseline_diff,
        "artifacts": artifacts,
    }
