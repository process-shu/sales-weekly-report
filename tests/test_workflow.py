"""Black-box acceptance tests using only fictional sales and fine records."""

import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook


CLI = Path(__file__).resolve().parents[1] / "scripts" / "run_report.py"
PRIOR_WEEK = ("2026-11-18", "2026-11-24")
CURRENT_WEEK = ("2026-11-25", "2026-12-01")
SHIPPING_COLUMNS = (
    "组织", "单据日期", "撤销日期", "关闭日期", "撤销及关闭描述", "撤销次数",
    "单据编号", "客户", "销售员", "备注", "改动原因",
)
FINE_COLUMNS = (
    "序号", "登记日期", "姓名", "岗位", "部门", "处罚事项",
    "备注", "罚款金额", "支付方式", "登记人",
)


def write_xlsx(path, columns, rows):
    workbook = Workbook()
    sheet = workbook.active
    sheet.append(columns)
    for row in rows:
        sheet.append(row)
    workbook.save(path)
    workbook.close()


def shipment(org, ticket, revoked=None, closed=None, person="示例甲"):
    return (
        org, date(2026, 11, 15), revoked, closed, "示例说明", 1 if revoked else 0,
        ticket, "虚拟客户", person, None, "虚拟物流原因",
    )


def fine(record, registered, person, reason, amount):
    return (
        record, registered, person, "业务跟单", "虚拟部门", reason, None,
        amount, "现金" if amount is not None else None, "示例登记人",
    )


class ReportWorkflowTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory(prefix="sales-weekly-test-")
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        self.aliases = self.root / "aliases.csv"
        self.aliases.write_text("source,canonical\n示例alfa,示例甲\n", encoding="utf-8")
        self.receipts = self.root / "receipts.csv"
        self.receipts.write_text(
            "period,total\n2026-11-18/2026-11-24,0\n"
            "2026-11-25/2026-12-01,40\n2026-11,0\n",
            encoding="utf-8",
        )

    def run_report(self, label, period, shipping, fines):
        report = self.root / f"{label}.xlsx"
        metrics = self.root / f"{label}.json"
        command = [
            sys.executable, str(CLI), "--shipping", str(shipping), "--fines", str(fines),
            "--start", period[0], "--end", period[1], "--state", str(self.root / "ledger.json"),
            "--output", str(report), "--receipts", str(self.receipts),
            "--aliases", str(self.aliases), "--metrics", str(metrics),
        ]
        if writer := os.environ.get("SALES_WEEKLY_TEST_WRITER"):
            command.extend(("--writer", writer))
        completed = subprocess.run(
            command, capture_output=True, text=True, encoding="utf-8", check=False,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"}, timeout=120,
        )
        self.assertEqual(completed.returncode, 0, completed.stdout + completed.stderr)
        self.assertTrue(report.is_file())
        has_cached_formulas = "（portable）" not in completed.stdout
        return json.loads(metrics.read_text(encoding="utf-8")), report, has_cached_formulas

    def assert_metrics(self, record, *, revoke, close, unique, errors, fines, amount):
        self.assertEqual(
            (record["revoke"], record["close"], record["unique"], record["errors"], record["fines"]),
            (revoke, close, unique, errors, fines),
        )
        self.assertEqual(Decimal(str(record["amount"])), Decimal(amount))

    def test_cross_month_week_and_replayed_history(self):
        north, south = "虚拟一部", "虚拟二部"
        prior_shipping = self.root / "prior-shipping.xlsx"
        old_ticket = shipment(north, "P", date(2026, 11, 22), date(2026, 11, 24))
        write_xlsx(prior_shipping, SHIPPING_COLUMNS, [old_ticket])
        prior_fines = self.root / "prior-fines.xlsx"
        write_xlsx(
            prior_fines, FINE_COLUMNS,
            [fine(101, date(2026, 11, 23), "示例甲", "虚拟账号错误", 10.05)],
        )
        before, _, _ = self.run_report("before", PRIOR_WEEK, prior_shipping, prior_fines)
        self.assert_metrics(before["week"], revoke=1, close=1, unique=1, errors=1, fines=1, amount="10.05")
        self.assertEqual(before["week"]["receipts"], 0)
        self.assertIsNone(before["week"]["error_rate"])

        shipping = self.root / "current-shipping.xlsx"
        write_xlsx(shipping, SHIPPING_COLUMNS, [
            shipment(north, "A", date(2026, 11, 28), date(2026, 12, 1), "示例ALFA"),
            shipment(south, "A", date(2026, 11, 29), person="示例乙"),
            shipment(north, "D", date(2026, 11, 30), date(2026, 11, 25)),
            shipment(north, "P", closed=date(2026, 11, 26)),
            old_ticket,
            shipment(north, "FUTURE", closed=date(2026, 12, 2)),
        ])
        fines = self.root / "current-fines.md"
        fines.write_text(
            "| 101 | 2026年11月23日 | 示例甲 | 业务跟单 | 虚拟部门 | 虚拟账号错误 | | 10.05&#x20; | 现金 | 示例登记人 |\n"
            "| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |\n"
            "| 102 | 2026-11-29 | 示例ALFA | 业务跟单 | 虚拟部门 | 虚拟金额错误 | | 0.10 | 现金 | 示例登记人 |\n"
            "| 102 | 2026-11-29 | 示例ALFA | 业务跟单 | 虚拟部门 | 虚拟金额错误 | | 0.10 | 现金 | 示例登记人 |\n"
            "| 103 | 2026-11-29 | 示例ALFA | 业务跟单 | 虚拟部门 | 虚拟金额错误 | | 0.10 | 现金 | 示例登记人 |\n"
            "| 104 | 2026-12-01 | 示例甲 | 业务跟单 | 虚拟部门 | 虚拟客户错误 | | 0.20 | 现金 | 示例登记人 |\n"
            "| 105 | 2026-12-01 | 示例乙 | 业务跟单 | 虚拟部门 | 虚拟日期错误 | | | | 示例登记人 |\n"
            "| 106 | 2026-12-01 | 示例乙 | 业务跟单 | 虚拟部门 | 虚拟金额错误 | | 0.00 | 现金 | 示例登记人 |\n"
            "| 107 | 2026-12-02 | 示例甲 | 业务跟单 | 虚拟部门 | 虚拟客户错误 | | 5.00 | 现金 | 示例登记人 |\n",
            encoding="utf-8",
        )

        actual, report, has_cached_formulas = self.run_report("current", CURRENT_WEEK, shipping, fines)
        self.assert_metrics(actual["week"], revoke=3, close=3, unique=4, errors=5, fines=4, amount="0.40")
        self.assertEqual(actual["week"]["receipts"], 40)
        self.assertEqual(Decimal(str(actual["week"]["error_rate"])), Decimal("0.125"))
        self.assert_metrics(actual["prior"], revoke=1, close=0, unique=0, errors=1, fines=1, amount="10.05")
        self.assertEqual(actual["prior"]["receipts"], 0)
        self.assertIsNone(actual["prior"]["error_rate"])

        months = {item["period"]: item["metrics"] for item in actual["months"]}
        self.assert_metrics(months["2026-11"], revoke=4, close=2, unique=3, errors=3, fines=3, amount="10.25")
        self.assert_metrics(months["2026-12"], revoke=0, close=1, unique=1, errors=3, fines=2, amount="0.20")
        self.assertIsNone(months["2026-11"]["error_rate"])
        self.assertIsNone(months["2026-12"]["receipts"])
        self.assertIsNone(months["2026-12"]["error_rate"])
        self.assert_metrics(actual["year"], revoke=4, close=3, unique=4, errors=6, fines=5, amount="10.45")
        self.assertIsNone(actual["year"]["error_rate"])

        people = {entry["person"]: entry["week"] for entry in actual["people"]}
        self.assertEqual(set(people), {"示例甲", "示例乙"})
        self.assert_metrics(people["示例甲"], revoke=2, close=3, unique=3, errors=3, fines=3, amount="0.40")
        self.assert_metrics(people["示例乙"], revoke=1, close=0, unique=1, errors=2, fines=1, amount="0.00")

        history = {(row["start"], row["end"]): row["metrics"] for row in actual["weeks"]}
        self.assertEqual(set(history), {PRIOR_WEEK, CURRENT_WEEK})
        self.assertEqual(history[PRIOR_WEEK], actual["prior"])
        self.assertEqual(history[CURRENT_WEEK], actual["week"])
        self.check_workbook(report, has_cached_formulas)

        replay, _, _ = self.run_report("replay", CURRENT_WEEK, shipping, fines)
        for field in ("week", "prior", "months", "year", "people", "weeks"):
            self.assertEqual(replay[field], actual[field], field)

    def test_january_partial_month_and_annual_exact_threshold(self):
        early_week = ("2026-01-01", "2026-01-07")
        later_week = ("2026-01-08", "2026-01-14")
        self.receipts.write_text(
            "period,total,through\n2026-01-01/2026-01-07,50,\n"
            "2026-01-08/2026-01-14,50,\n2026-01,100,2026-01-14\n",
            encoding="utf-8",
        )
        shipping = self.root / "shipping.xlsx"
        fines = self.root / "early-fines.xlsx"
        write_xlsx(shipping, SHIPPING_COLUMNS, [])
        write_xlsx(fines, FINE_COLUMNS, [fine(201, date(2026, 1, 3), "示例甲", "收款账号填错", 20.25)])
        early, _, _ = self.run_report("jan-early", early_week, shipping, fines)
        self.assertEqual(early["week"]["error_rate"], 0.02)
        self.assertEqual(early["year"]["receipts"], 50)
        self.assertEqual(early["year"]["error_rate"], 0.02)

        dangerous_name = "=1+1"
        fines = self.root / "later-fines.md"
        fines.write_text(
            f"| 202 | 2026-01-13 | {dangerous_name} | 业务跟单 | 虚拟部门 | 收款账号填错 | | | | 示例登记人 |\n",
            encoding="utf-8",
        )
        actual, report, has_cached_formulas = self.run_report("jan-later", later_week, shipping, fines)
        self.assert_metrics(actual["week"], revoke=0, close=0, unique=0, errors=1, fines=0, amount="0")
        self.assertEqual(actual["week"]["receipts"], 50)
        self.assertEqual(actual["week"]["error_rate"], 0.02)
        january = next(entry["metrics"] for entry in actual["months"] if entry["period"] == "2026-01")
        for metrics in (january, actual["year"]):
            self.assert_metrics(metrics, revoke=0, close=0, unique=0, errors=2, fines=1, amount="20.25")
            self.assertEqual(metrics["receipts"], 100)
            self.assertEqual(metrics["error_rate"], 0.02)
        workbook = load_workbook(report, data_only=has_cached_formulas)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook["年度汇总"]["K6"].value, 0.02)
        if has_cached_formulas:
            self.assertEqual(workbook["月度处罚统计"]["K6"].value, "达标")
            self.assertEqual(workbook["年度汇总"]["J6"].value, 0.02)
            self.assertEqual(workbook["年度汇总"]["L6"].value, "达标")
        else:
            self.assertIn("<=", workbook["月度处罚统计"]["K6"].value)
            self.assertIn("<=", workbook["年度汇总"]["L6"].value)
        exported = load_workbook(report, data_only=False)
        self.addCleanup(exported.close)
        name_cells = [cell for cell in exported["个人统计"]["B"] if cell.value == dangerous_name]
        self.assertTrue(name_cells)
        self.assertTrue(all(cell.data_type == "s" for cell in name_cells))

    def check_workbook(self, report, has_cached_formulas):
        formulas = load_workbook(report, data_only=False)
        cached = load_workbook(report, data_only=True)
        self.addCleanup(formulas.close)
        self.addCleanup(cached.close)
        self.assertEqual(set(formulas.sheetnames), {
            "周报", "月度处罚统计", "个人统计", "年度汇总", "历史数据", "对账检查",
        })
        errors = [
            f"{sheet.title}!{cell.coordinate}={cell.value}"
            for sheet in cached for row in sheet.iter_rows() for cell in row if cell.data_type == "e"
        ]
        self.assertFalse(errors)

        def records(sheet_name):
            rows = iter(cached[sheet_name].iter_rows(min_row=5, min_col=2, values_only=True))
            headers = next(rows)
            return [dict(zip(headers, row)) for row in rows if row and row[0] is not None]

        historical = {row["周开始"]: row for row in records("历史数据")}
        self.assertEqual(historical[CURRENT_WEEK[0]]["总收款单数"], 40)
        self.assertEqual(historical[PRIOR_WEEK[0]]["关闭条数"], 0)
        months = {row["月份"]: row for row in records("月度处罚统计")}
        self.assertEqual(months["2026-11"]["去重合计"], 3)
        self.assertEqual(months["2026-12"]["处罚金额（兰特）"], 0.2)
        if has_cached_formulas:
            self.assertEqual(months["2026-12"]["出错率"], "待补")

        people = {row["人员"]: row for row in records("个人统计") if row["范围"] == "本周"}
        self.assertEqual(people["示例甲"]["收款单出错笔数"], 3)
        self.assertEqual(people["示例乙"]["收款单出错笔数"], 2)
        self.assertEqual(records("年度汇总")[0]["处罚金额（兰特）"], 10.45)

        self.assertIn("'历史数据'!", formulas["周报"]["C17"].value)
        self.assertEqual(formulas["周报"]["C6"].data_type, "f")
        if has_cached_formulas:
            self.assertEqual(tuple(cached["周报"][f"{column}6"].value for column in "BCDE"), (5, 0.125, 4, 0.4))


if __name__ == "__main__":
    unittest.main()
