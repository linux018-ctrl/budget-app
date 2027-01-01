import unittest

from utils.budget_health import analyze_budget_health, get_health_months, get_health_monthly_comparison


def budget(amount, savings=100):
    return {
        "categories": [
            {"project": "食", "main_category": "餐飲", "sub_category": "伙食費",
             "expense_type": "變動支出", "budget": amount},
            {"project": "儲蓄", "main_category": "金融", "sub_category": "存款",
             "expense_type": "儲蓄支出", "budget": savings},
        ],
        "sub_category_mapping": {"伙食費": ["午餐"]},
    }


def record(day, sub, amount, kind="支出"):
    return {"date": day, "type": kind, "main_category": "餐飲", "sub_category": sub, "amount": amount}


class BudgetHealthTests(unittest.TestCase):
    def test_month_window_crosses_year(self):
        self.assertEqual(get_health_months(2027, 2, 3), ["2026-12", "2027-01", "2027-02"])

    def test_annual_budgets_exclude_savings_and_transfers(self):
        months = get_health_months(2027, 1, 3)
        records = [record("2026-11-01", "午餐", 120), record("2026-11-02", "存款", 300),
                   record("2026-11-03", "午餐", 5000, "轉帳"), record("2027-01-03", "午餐", 210),
                   record("2027-01-04", "未設定", 30)]
        result = analyze_budget_health(records, {2026: budget(100), 2027: budget(200)}, months)
        self.assertEqual(result["analyzed_months"], ["2026-11", "2027-01"])
        self.assertEqual(result["empty_months"], ["2026-12"])
        row = result["categories"][0]
        self.assertEqual((row["budget_total"], row["actual_total"], row["over_months"]), (300, 330, 2))
        self.assertEqual(row["longest_streak"], 1)
        self.assertEqual(result["savings_actual"], 300)
        self.assertEqual(result["unmatched"][0]["amount"], 30)
        self.assertEqual(get_health_monthly_comparison(result), [
            {"month": "2026-11", "budget": 100, "actual": 120},
            {"month": "2027-01", "budget": 200, "actual": 210},
        ])

    def test_missing_budget_and_zero_budget(self):
        months = get_health_months(2027, 2, 2)
        records = [record("2027-01-01", "午餐", 1), record("2027-02-01", "午餐", 3)]
        result = analyze_budget_health(records, {2027: budget(0)}, months)
        self.assertEqual(result["categories"][0]["over_months"], 2)
        self.assertEqual(result["categories"][0]["longest_streak"], 2)
        missing = analyze_budget_health(records, {}, months)
        self.assertEqual(missing["missing_budget_months"], months)
        self.assertFalse(missing["categories"])

    def test_ambiguous_mappings_do_not_double_count(self):
        b = budget(100)
        b["categories"].append({"project": "樂", "main_category": "其他", "sub_category": "伙食費",
                                "expense_type": "變動支出", "budget": 50})
        result = analyze_budget_health([record("2026-12-01", "午餐", 50)], {2026: b}, ["2026-12"])
        self.assertEqual(sum(r["actual_total"] for r in result["categories"]), 0)
        self.assertEqual(result["unmatched"][0]["amount"], 50)

    def test_duplicate_identity_is_rejected(self):
        b = budget(100)
        b["categories"].append(dict(b["categories"][0]))
        with self.assertRaises(ValueError):
            analyze_budget_health([record("2026-12-01", "午餐", 1)], {2026: b}, ["2026-12"])


if __name__ == "__main__":
    unittest.main()