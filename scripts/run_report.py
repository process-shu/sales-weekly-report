"""Import weekly source files into a local ledger and produce an Excel report."""

import argparse
import calendar
import csv
import hashlib
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict
from contextlib import contextmanager
from datetime import date, timedelta
from decimal import Decimal
from pathlib import Path
from zipfile import ZipFile

SCRIPT_DIR = Path(__file__).resolve().parent
DAY = timedelta(days=1)
FINE_REASONS = (
    "实收金额与水单不符", "收款账号填错", "单据日期不符合要求", "水单未上传或上传错误",
    "重复制单", "图片错误 / 无图片", "其他出错事项",
)
SHIPPING_REASONS = (
    "历史单据清理", "数量或商品行调整", "客户明确取消或不要", "仅写取消或作废",
    "仓库、库存或交货调整", "其他或事由不明 / 备注空白",
)


def csv_rows(path, required):
    with path.open(encoding="utf-8-sig", newline="") as handle:
        reader = csv.DictReader(handle)
        if not required.issubset(reader.fieldnames or []):
            raise ValueError(f"{path.name} 缺少列 {', '.join(sorted(required - set(reader.fieldnames or [])))}")
        for row in reader:
            if any(row.values()):
                yield {key: (value or "").strip() for key, value in row.items() if key is not None}


def month_window(period):
    first = date.fromisoformat(f"{period}-01")
    return first, first.replace(day=calendar.monthrange(first.year, first.month)[1])


def interval_key(first, last):
    return f"{first.isoformat()}/{last.isoformat()}"


def load_controls(args, ledger):
    if args.aliases:
        for row in csv_rows(args.aliases, {"source", "canonical"}):
            if not row["source"] or not row["canonical"]:
                raise ValueError(f"{args.aliases.name} 有空姓名")
            ledger["aliases"][row["source"].casefold()] = row["canonical"]
    if args.receipts:
        for row in csv_rows(args.receipts, {"period", "total"}):
            period = row["period"]
            if "/" in period:
                first, last = map(date.fromisoformat, period.split("/"))
            else:
                first, last = month_window(period)
                if row.get("through"):
                    cutoff = date.fromisoformat(row["through"])
                    if not first <= cutoff <= last:
                        raise ValueError(f"{period} 的 through 必须在该月内")
                    last = cutoff
            if first > last:
                raise ValueError(f"收款单量时段倒挂 {period}")
            total = int(row["total"]) if row["total"] else None
            if total is not None and total < 0:
                raise ValueError(f"收款单量不能为负数 {period}")
            ledger["receipts"][interval_key(first, last)] = total


def load_ledger(path):
    if path.exists():
        ledger = json.loads(path.read_text(encoding="utf-8-sig"))
        if not isinstance(ledger, dict) or ledger.get("version") != 1:
            raise ValueError("台账格式不受此版本支持")
        return ledger
    return {"version": 1, "shipping": {}, "fines": {}, "coverage": {"shipping": [], "fines": []},
            "weeks": [], "aliases": {}, "receipts": {}}


def row_ref(row):
    return f'{row["source"]} / {row["sheet"]} 第 {row["row"]} 行'


def import_shipping(rows, ledger, observed, issues):
    seen = {}
    for row in rows:
        key = json.dumps([row["org"].casefold(), row["doc"].casefold()], ensure_ascii=False)
        new = {**row, "observed": observed}
        for field in ("revoke", "close", "doc_date"):
            new[field] = row[field].isoformat() if row[field] else None
        if new["doc_date"] and any(new[field] and new[field] < new["doc_date"] for field in ("revoke", "close")):
            issues.append(f'{row_ref(row)}：单据 {row["doc"]} 的操作日期早于单据日期，请核实源表。')
        if key in seen:
            for field in ("revoke", "close"):
                if seen[key][field] and new[field] and seen[key][field] != new[field]:
                    issues.append(f'{row_ref(row)}：同次导入中单据 {row["doc"]} 有不同操作日期，暂取较晚日期。')
                    new[field] = max(seen[key][field], new[field])
            for field in ("revoke", "close", "doc_date", "person", "reason", "note"):
                new[field] = new[field] or seen[key][field]
        seen[key] = new
    for key, new in seen.items():
        old = ledger["shipping"].get(key)
        if old:
            newest, older = (new, old) if new["observed"] >= old["observed"] else (old, new)
            for field in ("revoke", "close", "doc_date", "person"):
                newest[field] = newest[field] or older[field]
            if not newest["reason"] and not newest["note"]:
                newest["reason"], newest["note"] = older["reason"], older["note"]
            if (newest["revoke"], newest["close"]) != (old["revoke"], old["close"]):
                issues.append(f'{row_ref(new)}：单据 {new["doc"]} 的操作日期已更新，关联历史周期已重算。')
            new = newest
        ledger["shipping"][key] = new


def import_fines(rows, ledger, observed, issues):
    occurrences = Counter()
    seen = {}
    for row in rows:
        amount = format(row["amount"], ".2f") if row["amount"] is not None else None
        signature = (row["date"].isoformat(), row["person"].casefold(), row["dept"].casefold(),
                     row["reason"], amount, row.get("payment", ""), row.get("remark", ""))
        if row["id"]:
            key = json.dumps([row["date"].year, row["id"].casefold()], ensure_ascii=False)
            if key in seen and seen[key] != signature:
                raise ValueError(f'{row_ref(row)}：登记序号 {row["id"]} 冲突，请核对源表。')
            seen[key] = signature
        else:
            digest = hashlib.sha256(json.dumps(signature, ensure_ascii=False).encode("utf-8")).hexdigest()
            occurrences[digest] += 1
            key = f"anonymous:{digest}:{occurrences[digest]}"
        new = {**row, "date": signature[0], "amount": amount, "observed": observed}
        old = ledger["fines"].get(key)
        if old and old["observed"] > observed:
            continue
        if old and any(old[field] != new[field] for field in ("date", "person", "dept", "reason", "amount")):
            issues.append(f'{row_ref(row)}：罚款登记序号 {row["id"]} 的内容已更新，请复核。')
        ledger["fines"][key] = new
    if occurrences:
        issues.append("部分罚款没有登记序号，使用完整字段与同表出现次数识别重发。")


def complete(intervals, first, last):
    cursor = first
    for start, end in sorted(intervals):
        if start > cursor:
            break
        if end >= cursor:
            if end >= last:
                return True
            cursor = (date.fromisoformat(end) + DAY).isoformat()
    return False


def register_window(ledger, first, last, clean):
    window = [first.isoformat(), last.isoformat()]
    if window not in ledger["weeks"]:
        ledger["weeks"].append(window)
    for family, passed in clean.items():
        ranges = ledger["coverage"][family]
        if passed and window not in ranges:
            ranges.append(window)
        if not passed and window in ranges:
            ranges.remove(window)


def canonical_name(raw, aliases):
    return aliases.get(raw.casefold(), raw) or "未归属"


def classify_fine(reason):
    if reason in FINE_REASONS[:5]:
        return reason
    if reason in {"图片错误", "无图片", "图片错误/无图片", FINE_REASONS[5]}:
        return FINE_REASONS[5]
    return FINE_REASONS[6]


def classify_shipping(reason, note):
    text = (reason + " " + note).translate(str.maketrans({"單": "单", "數": "数", "倉": "仓", "貨": "货"}))
    reason = reason.translate(str.maketrans({"單": "单", "數": "数", "倉": "仓", "貨": "货"}))
    for category, words in (
        (SHIPPING_REASONS[0], ("历史单据", "清理旧单", "清理历史")),
        (SHIPPING_REASONS[1], ("改变数量", "数量调整", "商品行调整", "修改物料")),
        (SHIPPING_REASONS[4], ("改变交货方式", "交货调整", "仓库调整", "库存调整")),
        (SHIPPING_REASONS[2], ("客户整单取消", "客人整单取消")),
    ):
        if any(word in reason for word in words):
            return category
    for category, words in (
        (SHIPPING_REASONS[0], ("历史单据", "清理旧单", "清理历史")),
        (SHIPPING_REASONS[1], ("改数量", "改变数量", "减少数量", "增加数量", "修改物料", "取消两个物料", "取消一部分")),
        (SHIPPING_REASONS[4], ("下错仓", "改交货", "交货方式", "改自取", "自取改", "新店取", "改送", "换仓", "缺货", "库存")),
        (SHIPPING_REASONS[2], ("整单取消", "客户取消", "客人取消", "客户不要", "客人不要")),
    ):
        if any(word in text for word in words):
            return category
    if re.search(r"改[成为]\s*(?:0\b|\d+(?:\.\d+)?\s*[个件箱套])", text):
        return SHIPPING_REASONS[1]
    if (note or reason).strip(" 。.!！") in {"取消", "作废"}:
        return SHIPPING_REASONS[3]
    return SHIPPING_REASONS[5]


def metrics_for(shipping, fines, first=None, last=None, *, coverage=None, receipts=None):
    shipping_complete = bool(first and coverage and complete(coverage["shipping"], first, last))
    fine_complete = bool(first and coverage and complete(coverage["fines"], first, last))
    shipping_reasons = dict.fromkeys(SHIPPING_REASONS, 0)
    fine_reasons = dict.fromkeys(FINE_REASONS, 0)
    amount = Decimal()
    revoke = close = unique = errors = penalties = 0
    if first:
        for row in shipping:
            revoke += bool(row["revoke"] and first <= row["revoke"] <= last)
            close += bool(row["close"] and first <= row["close"] <= last)
            if first <= row["latest"] <= last:
                unique += 1
                shipping_reasons[row["category"]] += 1
        for row in fines:
            if first <= row["date"] <= last:
                errors += 1
                fine_reasons[row["category"]] += 1
                if row["amount"] is not None:
                    penalties += 1
                    amount += Decimal(row["amount"])
    show_shipping = shipping_complete or revoke or close or unique
    show_fines = fine_complete or errors
    return {"revoke": revoke if show_shipping else None, "close": close if show_shipping else None,
            "unique": unique if show_shipping else None, "errors": errors if show_fines else None,
            "fines": penalties if show_fines else None, "amount": float(amount) if show_fines else None,
            "receipts": receipts, "error_rate": errors / receipts if fine_complete and receipts else None,
            "fine_reasons": fine_reasons, "shipping_reasons": shipping_reasons,
            "fine_complete": fine_complete, "shipping_complete": shipping_complete}


def reconciliation(week, people):
    def check(label, detail, equal, complete):
        return {"label": label, "detail": detail,
                "status": ("一致" if complete else "待补覆盖") if equal else "请核对"}

    all_fields = {"revoke": "撤销", "close": "关闭", "unique": "发货去重",
                  "errors": "出错", "fines": "处罚笔数", "amount": "处罚金额"}
    differences = []
    for field, label in all_fields.items():
        if week[field] is not None:
            actual = sum(Decimal(str(row["week"][field] or 0)) for row in people)
            if actual != Decimal(str(week[field])):
                differences.append(label)
    checks = [check("个人合计与部门合计",
                    "、".join(differences) if differences else "核对本周发货三项、出错笔数、处罚笔数和金额。",
                    not differences, week["shipping_complete"] and week["fine_complete"])]
    for label, total, categories, source in (
        ("发货原因合计与发货去重", "unique", "shipping_reasons", "shipping"),
        ("差错原因合计与出错笔数", "errors", "fine_reasons", "fine"),
    ):
        counted = sum(week[categories].values())
        known = week[total]
        checks.append(check(label, "缺少对应明细。" if known is None else f"原因 {counted}，合计 {known}。",
                            known is None or counted == known, week[f"{source}_complete"]))
    return checks


def build_report(args, ledger, issues):
    start, end = args.start.isoformat(), args.end.isoformat()
    shipping, fines = [], []
    for record in ledger["shipping"].values():
        events = {field: record[field] if record[field] and record[field] <= end else None
                  for field in ("revoke", "close")}
        latest = max((value for value in events.values() if value), default=None)
        if latest:
            shipping.append({**record, **events, "latest": latest,
                             "person": canonical_name(record["person"], ledger["aliases"]),
                             "category": classify_shipping(record["reason"], record["note"])})
    for record in ledger["fines"].values():
        if record["date"] <= end:
            fines.append({**record, "person": canonical_name(record["person"], ledger["aliases"]),
                          "category": classify_fine(record["reason"])})

    def report_metrics(first, last, source_shipping=shipping, source_fines=fines, *, receipts=True):
        total = ledger["receipts"].get(f"{first}/{last}") if receipts else None
        return metrics_for(source_shipping, source_fines, first, last,
                           coverage=ledger["coverage"], receipts=total)

    covered_months = [f"{args.end.year}-{month:02d}" for month in range(1, args.end.month + 1)]
    focus_months = []
    cursor = args.start
    while cursor <= args.end:
        focus_months.append(cursor.strftime("%Y-%m"))
        cursor = month_window(focus_months[-1])[1] + DAY
    periods = sorted(set(focus_months) | {f"{args.end.year}-{month:02d}" for month in range(1, 13)})
    month_intervals = {}
    for period in periods:
        month_start, month_end = month_window(period)
        if month_start <= args.end:
            month_intervals[period] = (month_start.isoformat(), min(month_end, args.end).isoformat())
    months = [{"period": period, "metrics": report_metrics(*month_intervals[period]) if period in month_intervals
               else metrics_for([], [])} for period in periods]
    annual_months = [item["metrics"] for item in months if item["period"] in covered_months]
    year = report_metrics(f"{args.end.year}-01-01", end, receipts=False)
    if year["fine_complete"] and all(m["receipts"] is not None and (m["receipts"] or m["errors"] == 0)
                                     for m in annual_months):
        year["receipts"] = sum(m["receipts"] for m in annual_months)
        if year["receipts"]:
            year["error_rate"] = year["errors"] / year["receipts"]

    previous_end = (args.start - DAY).isoformat()
    adjacent = [window for window in ledger["weeks"] if window[1] == previous_end]
    previous_start = max(adjacent)[0] if adjacent else (args.start - DAY - (args.end - args.start)).isoformat()
    week = report_metrics(start, end)
    prior = report_metrics(previous_start, previous_end)

    by_shipping, by_fines = defaultdict(list), defaultdict(list)
    for row in shipping:
        by_shipping[row["person"]].append(row)
    for row in fines:
        by_fines[row["person"]].append(row)
    people = []
    for person in sorted(by_shipping.keys() | by_fines.keys(), key=str.casefold):
        personal = report_metrics(start, end, by_shipping[person], by_fines[person], receipts=False)
        per_month = [{"period": period,
                      "metrics": report_metrics(*month_intervals[period], by_shipping[person], by_fines[person],
                                                receipts=False)} for period in focus_months]
        if any(m.get(field) for m in [personal] + [x["metrics"] for x in per_month]
               for field in ("revoke", "close", "unique", "errors", "fines", "amount")):
            people.append({"person": person, "week": personal, "months": per_month})

    for item in [week, year] + [x["metrics"] for x in months if x["period"] in focus_months]:
        if item["receipts"] == 0 and item["errors"]:
            issues.append("存在登记差错的时段收款单量填 0，请核实统计区间和收款单数。")
    for other_start, other_end in ledger["weeks"]:
        if (other_start, other_end) != (start, end) and other_start <= end and other_end >= start:
            issues.append(f"报告期间与历史区间 {other_start} 至 {other_end} 重叠，请按业务周期核实。")
    if not week["fine_complete"] or not week["shipping_complete"]:
        issues.append("本周存在未读入的明细，已有统计为部分记录，请修正源文件后重跑。")
    if week["receipts"] is None:
        issues.append("缺少本周对应区间的系统收款单数，周出错率待补。")
    checks = reconciliation(week, people)
    issues.extend(f'{item["label"]}：{item["detail"]}' for item in checks if item["status"] == "请核对")

    return {"start": start, "end": end, "prior_start": previous_start, "prior_end": previous_end,
            "reporter": args.reporter, "position": args.position, "recipient": args.recipient,
            "week": week, "prior": prior, "months": months, "year": year, "people": people,
            "focus_months": focus_months, "covered_months": covered_months,
            "weeks": [{"start": a, "end": b, "metrics": report_metrics(a, min(b, end))}
                      for a, b in sorted(ledger["weeks"]) if b <= end],
            "checks": checks, "issues": list(dict.fromkeys(issues)),
            "fine_source": len(fines), "shipping_source": len(shipping)}


def write_json(path, data):
    path.write_text(json.dumps(data, indent=2, ensure_ascii=False, allow_nan=False) + "\n", encoding="utf-8")


def write_xlsx(report_json, output, writer):
    node = os.environ.get("SALES_WEEKLY_NODE") or shutil.which("node")
    if not node:
        raise ValueError("需要 Node.js。请使用 Codex 工作区自带 Node，或将 Node 加入 PATH。")
    command = [node, str(SCRIPT_DIR / "write_report.cjs"), str(report_json), str(output)]
    env = {**os.environ, "PYTHONIOENCODING": "utf-8"}
    if writer != "portable":
        process = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", env=env)
        if process.returncode == 0:
            return "artifact-tool"
        if writer == "artifact" or "SALES_WEEKLY_ARTIFACT_UNAVAILABLE" not in process.stderr:
            raise RuntimeError(process.stderr.strip() or "Excel 生成失败")
    from portable_xlsx import export_xlsx

    spec = output.with_suffix(".schema.json")
    process = subprocess.run([node, str(SCRIPT_DIR / "write_report.cjs"), str(report_json), str(spec), "--spec"],
                             capture_output=True, text=True, encoding="utf-8", env=env)
    if process.returncode:
        raise RuntimeError(process.stderr.strip() or "Excel 布局生成失败")
    export_xlsx(spec, output)
    return "portable"


@contextmanager
def ledger_lock(ledger):
    path = ledger.with_name(ledger.name + ".lock")
    try:
        descriptor = os.open(path, os.O_CREAT | os.O_EXCL | os.O_WRONLY, 0o600)
    except FileExistsError as exc:
        raise ValueError(f"已有任务在使用台账 {ledger.name}（锁文件 {path.name}）") from exc
    try:
        with os.fdopen(descriptor, "w", encoding="utf-8") as handle:
            handle.write(str(os.getpid()))
        yield
    finally:
        path.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--shipping", required=True, type=Path)
    parser.add_argument("--fines", required=True, type=Path)
    parser.add_argument("--start", required=True, type=date.fromisoformat)
    parser.add_argument("--end", required=True, type=date.fromisoformat)
    parser.add_argument("--state", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--receipts", type=Path)
    parser.add_argument("--aliases", type=Path)
    parser.add_argument("--metrics", type=Path)
    parser.add_argument("--reporter", default="")
    parser.add_argument("--position", default="")
    parser.add_argument("--recipient", default="")
    parser.add_argument("--writer", choices=("auto", "artifact", "portable"), default="auto")
    args = parser.parse_args()
    if args.start > args.end or args.start < date(1901, 1, 1):
        raise ValueError("报告起止日期无效")
    if args.output.suffix.lower() != ".xlsx" or args.state.suffix.lower() != ".json":
        raise ValueError("周报输出需使用 .xlsx，台账需使用 .json")
    inputs = {path.resolve() for path in (args.shipping, args.fines, args.receipts, args.aliases) if path}
    targets = [path.resolve() for path in (args.state, args.output, args.metrics) if path]
    if len(set(targets)) != len(targets) or inputs.intersection(targets):
        raise ValueError("源文件、台账、周报和指标 JSON 必须使用不同路径")
    for target in targets:
        target.parent.mkdir(parents=True, exist_ok=True)

    from read_inputs import read_fines, read_shipping

    shipping, shipping_issues = read_shipping(args.shipping)
    fines, fine_issues = read_fines(args.fines)
    issues = [*shipping_issues, *fine_issues]
    if not shipping and shipping_issues or not fines and fine_issues:
        raise ValueError("存在无法导入的来源，请核实。\n" + "\n".join(issues[:10]))
    with ledger_lock(args.state):
        ledger = load_ledger(args.state)
        load_controls(args, ledger)
        import_shipping(shipping, ledger, args.end.isoformat(), issues)
        import_fines(fines, ledger, args.end.isoformat(), issues)
        register_window(ledger, args.start, args.end, {"shipping": not shipping_issues, "fines": not fine_issues})
        report = build_report(args, ledger, issues)
        with tempfile.TemporaryDirectory(dir=args.output.parent) as xlsx_work, \
                tempfile.TemporaryDirectory(dir=args.state.parent) as state_work:
            report_json = Path(xlsx_work) / "report.json"
            xlsx_temp = Path(xlsx_work) / "report.xlsx"
            state_temp = Path(state_work) / "ledger.json"
            write_json(report_json, report)
            write_json(state_temp, ledger)
            writer = write_xlsx(report_json, xlsx_temp, args.writer)
            with ZipFile(xlsx_temp) as workbook:
                if workbook.testzip() or "xl/workbook.xml" not in workbook.namelist():
                    raise ValueError("生成的 Excel 文件完整性校验失败")
            if args.metrics:
                with tempfile.TemporaryDirectory(dir=args.metrics.parent) as metrics_work:
                    metrics_temp = Path(metrics_work) / "report.json"
                    shutil.copyfile(report_json, metrics_temp)
                    metrics_temp.replace(args.metrics)
            xlsx_temp.replace(args.output)
            state_temp.replace(args.state)
    print(f"已生成 {args.output.name}（{writer}），收录待核事项 {len(report['issues'])} 条")


if __name__ == "__main__":
    try:
        main()
    except (ValueError, OSError, RuntimeError, ImportError, KeyError) as error:
        print(str(error), file=sys.stderr)
        raise SystemExit(1) from error
