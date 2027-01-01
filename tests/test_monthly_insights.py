import unittest
from datetime import date

from utils.monthly_insights import get_monthly_insights


def budget():
    return {"categories": [
        {"project": "食", "main_category": "餐飲", "sub_category": "餐費", "expense_type": "變動支出", "budget": 100},
        {"project": "行", "main_category": "交通", "sub_category": "車費", "expense_type": "變動支出", "budget": 100},
        {"project": "樂", "main_category": "娛樂", "sub_category": "休閒", "expense_type": "變動支出", "budget": 0},
        {"project": "儲蓄", "main_category": "金融", "sub_category": "存款", "expense_type": "儲蓄支出", "budget": 50},
        {"project": "住", "main_category": "房屋", "sub_category": "水費", "expense_type": "固定支出", "budget": 1000},
    ], "sub_category_mapping": {"餐費": ["午餐"]}}


def record(day, sub, amount, kind="支出", main="餐飲"):
    return {"date": day, "type": kind, "main_category": main, "sub_category": sub, "amount": amount}


class MonthlyInsightsTests(unittest.TestCase):
    def setUp(self):
        self.records = [record("2026-12-01", "午餐", 120),
                        record("2026-12-02", "車費", 40, main="交通"),
                        record("2026-12-03", "休閒", 10, main="娛樂"),
                        record("2026-12-04", "存款", 25, main="金融"),
                        record("2026-12-05", "未知", 30),
                        record("2026-12-06", "午餐", 999, kind="轉帳"),
                        record("2026-11-06", "午餐", 999)]

    def test_completed_month_budgets_savings_and_unmatched(self):
        result = get_monthly_insights(self.records, budget(), 2026, 12, date(2027, 1, 1))
        self.assertEqual(result["status"], "ready")
        self.assertEqual(result["period"], "past")
        self.assertEqual([r["sub_category"] for r in result["exceeded"]], ["餐費", "休閒"])
        self.assertEqual([r["sub_category"] for r in result["within_budget"]], ["車費"])
        self.assertEqual(result["within_budget_count"], 1)
        self.assertEqual((result["savings_actual"], result["savings_goal"]), (25, 50))
        self.assertEqual((result["unmatched_count"], result["unmatched_amount"]), (1, 30))

    def test_manual_mapping_updates_savings_and_unmatched(self):
        rule = {"year": 2026, "source_main": "餐飲", "source_sub": "未知",
                "target_project": "儲蓄", "target_main": "金融", "target_sub": "存款"}
        result = get_monthly_insights(self.records, budget(), 2026, 12, date(2027, 1, 1), [rule])
        self.assertEqual(result["savings_actual"], 55)
        self.assertEqual(result["unmatched_count"], 0)
        self.assertEqual(result["exceeded"][0]["actual_total"], 120)

    def test_incomplete_or_future_month_has_no_positive_judgment(self):
        for today, period in [(date(2026, 12, 12), "current"), (date(2026, 11, 1), "future")]:
            result = get_monthly_insights(self.records, budget(), 2026, 12, today)
            self.assertEqual(result["period"], period)
            self.assertFalse(result["within_budget"])
            self.assertIsNone(result["within_budget_count"])
            self.assertTrue(result["exceeded"])

    def test_no_records_budget_or_transfer_only(self):
        self.assertEqual(get_monthly_insights([], budget(), 2026, 12, date(2027, 1, 1))["status"], "no_records")
        self.assertEqual(get_monthly_insights(self.records, None, 2026, 12, date(2027, 1, 1))["status"], "no_budget")
        transfer = [record("2026-12-01", "午餐", 500, kind="轉帳")]
        self.assertEqual(get_monthly_insights(transfer, budget(), 2026, 12, date(2027, 1, 1))["status"], "no_records")


if __name__ == "__main__":
    unittest.main()