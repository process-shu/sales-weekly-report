"""Read the weekly shipping and fine detail sources without modifying them."""

import csv
import re
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from html import unescape
from pathlib import Path
from unicodedata import normalize


SHIPPING_FIELDS = {
    "org": ("销售组织", "销售组织名称", "发货组织", "发货组织名称", "组织", "组织名称"),
    "doc": ("发货单号", "发货单编号", "发货通知单号", "发货通知单编号", "单据编号", "单据号", "单号"),
    "revoke": ("撤销日期", "撤销时间", "撤回日期", "撤回时间", "实际撤销日期", "撤销操作日期"),
    "close": ("关闭日期", "关闭时间", "关单日期", "关单时间", "实际关闭日期", "关闭操作日期"),
    "person": ("申请人", "申请人员", "销售员", "销售人员", "业务员", "人员", "姓名", "经办人"),
    "reason": ("改动原因", "原因", "撤销原因", "关闭原因", "撤销/关闭原因", "撤销关闭原因", "申请原因", "事由"),
    "note": ("备注", "说明", "备注说明"),
    "doc_date": ("单据日期", "发货日期", "单据时间", "制单日期", "发货单日期", "开单日期"),
}

FINE_FIELDS = {
    "id": ("序号", "编号", "登记编号"),
    "date": ("登记日期", "日期", "罚款日期", "处罚日期", "登记时间"),
    "person": ("姓名", "人员", "被处罚人", "被罚款人", "责任人"),
    "dept": ("部门", "所属部门"),
    "reason": ("处罚事项", "罚款事项", "处罚事项(原因)", "罚款事项(原因)", "处罚原因", "罚款原因", "处罚", "事项", "原因"),
    "amount": ("罚款金额", "处罚金额", "金额", "罚款金额(元)", "金额(元)"),
    "payment": ("支付方式", "付款方式"),
    "remark": ("备注", "说明"),
    "cashier": ("登记人", "收款人"),
}

FINE_POSITIONS = {
    "id": 0, "date": 1, "person": 2, "dept": 4, "reason": 5,
    "remark": 6, "amount": 7, "payment": 8, "cashier": 9,
}

SHIPPING_REQUIRED = {"org", "doc", "revoke", "close"}
FINE_REQUIRED = {"date", "person", "dept", "reason", "amount"}
TOTAL_LABELS = {"合计", "总计", "小计", "汇总", "总数", "total", "subtotal"}


def _text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _label(value):
    return re.sub(r"\s+", "", normalize("NFKC", _text(value))).lower()


def _date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = normalize("NFKC", _text(value))
    if not raw:
        return None
    match = re.fullmatch(r"(\d{4})年\s*(\d{1,2})月\s*(\d{1,2})日", raw)
    if match is None:
        match = re.fullmatch(r"(\d{4})([-/])(\d{1,2})\2(\d{1,2})", raw)
        if match:
            return date(int(match[1]), int(match[3]), int(match[4]))
    else:
        return date(*(int(part) for part in match.groups()))
    if re.match(r"^\d{4}-\d{2}-\d{2}[T ]", raw):
        return datetime.fromisoformat(raw.removesuffix("Z") + ("+00:00" if raw.endswith("Z") else "")).date()
    raise ValueError("日期应为 YYYY-MM-DD、YYYY/M/D 或 YYYY年M月D日")


def _amount(value):
    raw = normalize("NFKC", _text(value))
    if not raw:
        return None
    raw = raw.removeprefix("¥").removesuffix("元").strip()
    if re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)(?:\.\d+)?", raw) is None:
        raise ValueError("罚款金额应为数字或留空")
    try:
        return Decimal(raw.replace(",", ""))
    except InvalidOperation as exc:
        raise ValueError("罚款金额无法解析") from exc


def _markdown_row(line):
    line = line.strip().removeprefix("|")
    if line.endswith("|") and not line.endswith(r"\|"):
        line = line[:-1]
    return [unescape(cell.replace(r"\|", "|")).strip() for cell in re.split(r"(?<!\\)\|", line)]


def _plain_rows(path):
    with path.open(encoding="utf-8-sig", newline="") as source:
        if path.suffix.lower() == ".csv":
            reader = csv.reader(source)
            start_line = 1
            for values in reader:
                yield start_line, values
                start_line = reader.line_num + 1
        else:
            for number, line in enumerate(source, 1):
                if "\t" in line:
                    yield number, line.rstrip("\r\n").split("\t")
                elif "|" in line:
                    yield number, _markdown_row(line)


def _header(values, aliases):
    indices = {}
    for index, value in enumerate(values):
        field = aliases.get(_label(value))
        if field:
            indices.setdefault(field, index)
    return indices


def _skip(values):
    nonblank = [_label(value) for value in values if _text(value)]
    return (not nonblank or nonblank[0] in TOTAL_LABELS
            or all(re.fullmatch(r":?-{2,}:?", value) for value in nonblank))


def _extract(values, indices):
    return {field: values[index] if index < len(values) else None for field, index in indices.items()}


def _shipping_row(row):
    result = {field: _text(row.get(field)) for field in ("org", "doc", "person", "reason", "note")}
    for field, name in (("org", "销售组织"), ("doc", "发货单号")):
        if not result[field]:
            raise ValueError(f"缺少{name}")
    for field, name in (("revoke", "撤销日期"), ("close", "关闭日期"), ("doc_date", "单据日期")):
        try:
            result[field] = _date(row.get(field))
        except ValueError as exc:
            raise ValueError(f"{name}无效（{row.get(field)}）") from exc
    if result["revoke"] is None and result["close"] is None:
        raise ValueError("缺少撤销日期和关闭日期")
    return result


def _fine_row(row):
    result = {field: _text(row.get(field)) for field in ("id", "person", "dept", "reason", "payment", "remark", "cashier")}
    try:
        result["date"] = _date(row.get("date"))
    except ValueError as exc:
        raise ValueError(f"登记日期无效（{row.get('date')}）") from exc
    if result["date"] is None:
        raise ValueError("缺少登记日期")
    for field, name in (("person", "姓名"), ("dept", "部门"), ("reason", "处罚事项")):
        if not result[field]:
            raise ValueError(f"缺少{name}")
    result["amount"] = _amount(row.get("amount"))
    return result


def _collect(rows, fields, required, convert, source, sheet, records, issues, allow_positions=False):
    aliases = {_label(alias): key for key, names in fields.items() for alias in names}
    indices = None
    positional = False
    for number, values in rows:
        if _skip(values):
            continue
        candidate = _header(values, aliases)
        if required <= candidate.keys():
            indices = candidate
            positional = False
            continue
        if indices is None and allow_positions and len(values) == 10 and len(candidate) < 2:
            indices = FINE_POSITIONS
            positional = True
        if indices is None:
            continue
        location = f"{source} / {sheet} 第 {number} 行" if sheet else f"{source} 第 {number} 行"
        try:
            if positional and len(values) != 10:
                raise ValueError("无表头罚款明细应有 10 列")
            row = _extract(values, indices)
            if not any(_text(value) for value in row.values()):
                continue
            record = convert(row)
        except ValueError as exc:
            issues.append(f"{location}：{exc}")
        else:
            records.append(dict(record, source=source, sheet=sheet, row=number))
    return indices is not None


def _read(path, fields, required, convert, missing, allow_positions=False):
    path = Path(path)
    records, issues = [], []
    suffix = path.suffix.lower()
    if suffix in {".xlsx", ".xlsm"}:
        try:
            from openpyxl import load_workbook
        except ImportError as exc:
            raise ValueError("读取 Excel 需要安装 openpyxl") from exc
        book = load_workbook(path, read_only=True, data_only=True)
        try:
            matched = False
            for sheet in book.worksheets:
                rows = enumerate(sheet.iter_rows(values_only=True), 1)
                if _collect(rows, fields, required, convert, path.name, sheet.title, records, issues):
                    matched = True
        finally:
            book.close()
    elif suffix in {".md", ".txt", ".tsv", ".csv"}:
        matched = _collect(_plain_rows(path), fields, required, convert, path.name, "", records, issues, allow_positions)
    else:
        raise ValueError(f"{path.name}：支持 .xlsx、.xlsm、.md、.txt、.tsv 或 .csv")
    if not matched:
        raise ValueError(f"{path.name}：找不到可识别的明细表头（需有{missing}）")
    return records, issues


def read_shipping(path):
    """Return (shipping records, rejected row diagnostics)."""
    return _read(path, SHIPPING_FIELDS, SHIPPING_REQUIRED, _shipping_row, "销售组织、发货单号、撤销日期、关闭日期")


def read_fines(path):
    """Return (fine records, rejected row diagnostics)."""
    return _read(path, FINE_FIELDS, FINE_REQUIRED, _fine_row, "登记日期、姓名、部门、处罚事项、罚款金额", allow_positions=True)
