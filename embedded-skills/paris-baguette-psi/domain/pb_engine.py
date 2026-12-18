from __future__ import annotations

import argparse
from io import BytesIO
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
from typing import Any

from openpyxl import Workbook, load_workbook

from psi_catering import run_catering_psi
from psi_common import audit_workbook, deduplicate_excel_over_pdf, resolve_policy, sha256_file


def emit(value: Any) -> None:
    print(json.dumps(value, ensure_ascii=False, allow_nan=False, sort_keys=True))


def _detect_pb_role(path: Path) -> str:
    name = path.name
    if path.suffix.lower() == ".zip":
        return "orders"
    if path.suffix.lower() not in {".xlsx", ".xlsm"}:
        return "other"
    if "营收" in name:
        return "revenues"
    if "盘点" in name:
        return "counts"
    if "采购" in name or "入库" in name:
        return "orders"
    if "发财务" in name:
        return "finance_candidate"
    wb = load_workbook(path, read_only=True, data_only=True)
    sheets = set(wb.sheetnames)
    wb.close()
    if {"食品盘点明细", "物耗盘点明细"} & sheets:
        return "counts"
    if {"月报表", "食品类", "物耗类"} <= sheets or {"月报表", "食品类明细", "物耗类明细"} <= sheets:
        return "finance_candidate"
    if "日营收报表" in sheets:
        return "revenues"
    return "other"


def export_blank_purchase_template(dest: Path) -> dict[str, Any]:
    wb = Workbook()
    ws = wb.active
    ws.title = "标准采购入库表"
    ws.append(["商品代码", "商品名称", "产品类别", "单位", "数量", "金额", "订单日期", "供应商"])
    ws.append(["100144", "谷物早餐包（示例行，填报前可删）", "食品类", "个", 10, 68.0, "2026-12-05", "上海艾丝碧西食品有限公司"])
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dest)
    return {"ok": True, "template": str(dest), "sha256": sha256_file(dest)}


def prepare_job(args: argparse.Namespace) -> dict[str, Any]:
    input_dir = Path(args.input_dir).resolve()
    output_dir = Path(args.output_dir).resolve()
    raw_files = sorted(
        p.resolve() for p in input_dir.iterdir()
        if p.is_file() and not p.name.startswith("~$") and p.suffix.lower() in {".xlsx", ".xlsm", ".zip", ".pdf"}
    )
    kept, skipped_pdfs = deduplicate_excel_over_pdf(raw_files, prefer_excel=True)
    hashes: dict[str, str] = {}
    inputs: dict[str, Any] = {"orders": [], "counts": [], "revenues": [], "prior_finance": None, "bootstrap_baseline": None}
    fin_cands: list[Path] = []
    ignored: list[str] = []

    def reg(p: Path) -> str:
        s = str(p.resolve())
        hashes[s] = sha256_file(p)
        return s

    for p in kept:
        role = _detect_pb_role(p)
        if role == "orders":
            inputs["orders"].append(reg(p))
        elif role == "counts":
            inputs["counts"].append(reg(p))
        elif role == "revenues":
            inputs["revenues"].append(reg(p))
        elif role == "finance_candidate":
            fin_cands.append(p)
        else:
            ignored.append(p.name)

    if args.orders:
        inputs["orders"] = [reg(Path(o)) for o in args.orders]
    if args.counts:
        inputs["counts"] = [reg(Path(c)) for c in args.counts]
    if args.revenues:
        inputs["revenues"] = [reg(Path(r)) for r in args.revenues]
    if args.prior_finance:
        inputs["prior_finance"] = reg(Path(args.prior_finance))
    if args.bootstrap_baseline:
        inputs["bootstrap_baseline"] = reg(Path(args.bootstrap_baseline))
    if not inputs["prior_finance"] and not inputs["bootstrap_baseline"] and fin_cands:
        tag = f"{args.year}年{args.month}月"
        m = next((p for p in fin_cands if tag in p.name), None)
        if m:
            inputs["bootstrap_baseline"] = reg(m)
        else:
            inputs["prior_finance"] = reg(fin_cands[0])

    exp_cfg = json.loads(Path(args.expenses).read_text(encoding="utf-8-sig")) if args.expenses else {}
    job = {
        "version": 1, "store": "paris_baguette", "year": args.year, "month": args.month,
        "period_start": args.period_start, "period_end": args.period_end,
        "preparer": args.preparer or "", "output_dir": str(output_dir),
        "export_order_audit": not args.no_order_audit, "export_brief": bool(args.brief),
        "inputs": inputs, "input_hashes": hashes, "skipped_pdfs": skipped_pdfs,
        "ignored_files": ignored, "expenses_config": exp_cfg,
    }
    validate_job(job, {})
    jp = Path(args.job).resolve()
    jp.parent.mkdir(parents=True, exist_ok=True)
    jp.write_text(json.dumps(job, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    return job


def validate_job(job: dict[str, Any], rules: dict[str, Any] | None = None) -> dict[str, Any]:
    policy = resolve_policy(rules)
    if not isinstance(job, dict) or job.get("version") != 1 or job.get("store") != "paris_baguette":
        raise ValueError("Invalid paris-baguette-psi job")
    for raw_p, expected_sha in job.get("input_hashes", {}).items():
        p = Path(raw_p)
        if not p.is_file() or sha256_file(p) != expected_sha:
            raise ValueError(f"Input file hash changed: {p.name}")
    return policy


def run_job(job: dict[str, Any], rules: dict[str, Any] | None = None) -> dict[str, Any]:
    return run_catering_psi(job, validate_job(job, rules))


def verify_manifest(manifest: dict[str, Any]) -> dict[str, Any]:
    artifacts = manifest.get("artifacts", [])
    if not artifacts:
        raise ValueError("No artifacts in manifest")
    checked = []
    for art in artifacts:
        p = Path(art["path"])
        if not p.is_file() or sha256_file(p) != art["sha256"]:
            raise ValueError(f"Artifact missing or hash mismatch: {p.name}")
        if p.suffix.lower() == ".xlsx":
            aud = audit_workbook(p)
            if aud["error_count"] > 0:
                raise ValueError(f"Workbook errors in {p.name}: {aud['errors'][:3]}")
            if art["role"] == "finance_workbook":
                req = {"月报表", "汇总", "食品类", "物耗类", "物料盘点结果", "物料入库-食品", "物料入库-物耗"}
                if not (req <= {s["sheet"] for s in aud["sheets"]}):
                    raise ValueError("Missing required Paris Baguette finance sheets")
            checked.append({"file": p.name, "formulas": aud["total_formulas"], "errors": aud["error_count"]})
    return {"ok": True, "store": "paris_baguette", "checked": checked}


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
    resolve_policy(rules or {})
    merged = resolve_policy({"pb1": {"customCategoryOverrides": {"711716": "物耗类"}}})
    assert merged["customCategoryOverrides"]["711716"] == "物耗类"
    checks.append("pb-rules-validation-and-overrides")

    with TemporaryDirectory() as tmp:
        root = Path(tmp)
        tpl = export_blank_purchase_template(root / "template.xlsx")
        assert tpl["ok"] is True
        checks.append("pb-blank-purchase-template-export")

        pi, po = root / "in", root / "out"
        pi.mkdir()
        ord_p = pi / "采购入库.xlsx"
        ord_p.write_bytes(_xlsx_bytes({"采购": [
            ["商品代码", "商品名称", "产品类别", "单位", "数量", "金额", "订单日期"],
            ["100144", "谷物早餐包", "食品类", "个", 20, 136.0, "2026-10-28"],
            ["100144", "谷物早餐包", "食品类", "个", 10, 68.0, "2026-11-20"],
            ["711716", "灰色叉", "物耗类", "包", 5, 25.0, "2026-11-10"],
        ]}))
        cnt_p = pi / "盘点.xlsx"
        cnt_p.write_bytes(_xlsx_bytes({
            "食品盘点明细": [[None, "物料编码", "产品名称", "库存单位", "盘点数量"], [None, "100144", "谷物早餐包", "个", 4], [None, "100144", "谷物早餐包", "个", 2]],
            "物耗盘点明细": [[None, "物料编码", "产品名称", "库存单位", "盘点数量"], [None, "711716", "灰色叉", "包", 2]],
        }))
        rev_p = pi / "巴黎贝甜营收.xlsx"
        rev_p.write_bytes(_xlsx_bytes({"日营收报表": [
            ["2026年11月份巴黎贝甜日营收报表"], ["序号", "部门", "日期", "营业收入", "营收合计"], [],
            [1, "巴黎贝甜", "2026/10/26", 1500.0, 1500.0],
            [None, None, None, 500.0, None],
            [2, "巴黎贝甜", "2026/11/25", 2500.0, 2500.0],
            ["合计", "巴黎贝甜", None, 4500.0, 4500.0],
        ]}))
        job = {"version": 1, "store": "paris_baguette", "year": 2026, "month": 11, "output_dir": str(po), "export_order_audit": True, "export_brief": True, "inputs": {"orders": [str(ord_p)], "counts": [str(cnt_p)], "revenues": [str(rev_p)], "prior_finance": None, "bootstrap_baseline": None}, "input_hashes": {str(p): sha256_file(p) for p in (ord_p, cnt_p, rev_p)}, "skipped_pdfs": [], "expenses_config": {}}
        res = run_job(job, rules or {})
        verify_manifest(res)
        assert res["period"]["start"] == "2026-10-26" and res["period"]["end"] == "2026-11-25"
        assert res["summary"]["revenue"] == 4500.0 and res["summary"]["food"]["in_amt"] == 204.0 and res["summary"]["freight"] is None
        fin_p = next(Path(a["path"]) for a in res["artifacts"] if a["role"] == "finance_workbook")
        # Direct uncached roll-forward into Dec
        dec_job = {"version": 1, "store": "paris_baguette", "year": 2026, "month": 12, "output_dir": str(root / "dec"), "export_order_audit": False, "export_brief": False, "inputs": {"orders": [], "counts": [], "revenues": [], "prior_finance": str(fin_p), "bootstrap_baseline": None}, "input_hashes": {str(fin_p): sha256_file(fin_p)}, "skipped_pdfs": [], "expenses_config": {}}
        dec_res = run_job(dec_job, rules or {})
        verify_manifest(dec_res)
        assert abs(dec_res["summary"]["food"]["open_amt"] - res["summary"]["food"]["end_amt"]) <= 0.02
        checks.append("pb-26-25-merged-date-split-counts-and-uncached-rollforward")
    return checks


def main() -> None:
    parser = argparse.ArgumentParser(description="Paris Baguette Monthly PSI Engine")
    sub = parser.add_subparsers(dest="cmd", required=True)
    p = sub.add_parser("prepare")
    p.add_argument("--year", required=True, type=int)
    p.add_argument("--month", required=True, type=int)
    p.add_argument("--input-dir", required=True)
    p.add_argument("--output-dir", required=True)
    p.add_argument("--job", required=True)
    p.add_argument("--period-start"); p.add_argument("--period-end")
    p.add_argument("--prior-finance"); p.add_argument("--bootstrap-baseline")
    p.add_argument("--orders", nargs="*"); p.add_argument("--counts", nargs="*"); p.add_argument("--revenues", nargs="*")
    p.add_argument("--expenses"); p.add_argument("--preparer")
    p.add_argument("--brief", action="store_true"); p.add_argument("--no-order-audit", action="store_true")
    pt = sub.add_parser("export-template")
    pt.add_argument("dest")
    for op in ("validate", "run", "verify", "test"):
        po = sub.add_parser(op)
        po.add_argument("payload", nargs="?")
        po.add_argument("--rules-json")
    args = parser.parse_args()
    if args.cmd == "prepare":
        emit(prepare_job(args)); return
    if args.cmd == "export-template":
        emit(export_blank_purchase_template(Path(args.dest).resolve())); return
    rules = json.loads(args.rules_json) if getattr(args, "rules_json", None) else {}
    if args.cmd == "test":
        emit(run_selftest(rules)); return
    raw = Path(args.payload).read_text(encoding="utf-8-sig") if args.payload else sys.stdin.read()
    payload = json.loads(raw)
    if args.cmd == "validate":
        validate_job(payload, rules); emit(payload)
    elif args.cmd == "run":
        emit(run_job(payload, rules))
    elif args.cmd == "verify":
        emit(verify_manifest(payload))


if __name__ == "__main__":
    main()
