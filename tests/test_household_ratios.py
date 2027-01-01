import unittest

from utils.household_ratios import calculate_household_ratios, summarize_period

BUDGET = {
    "categories": [
        {"project": "P", "main_category": "居住", "sub_category": "房貸", "expense_type": "固定支出", "budget": 1},
        {"project": "P", "main_category": "生活", "sub_category": "餐飲", "expense_type": "變動支出", "budget": 1},
        {"project": "P", "main_category": "理財", "sub_category": "信貸", "expense_type": "儲蓄支出", "budget": 1},
    ],
    "sub_category_mapping": {},
}


def rec(date, type_, sub, amount, main=""):
    return {"date": date, "type": type_, "main_category": main, "sub_category": sub, "amount": amount}


class HouseholdRatiosTest(unittest.TestCase):
    def test_ratios_and_savings_counted_once(self):
        records = [rec("2026-03-01", "收入", "薪資", 100), rec("2026-03-02", "支出", "房貸", 30),
                   rec("2026-03-03", "支出", "餐飲", 20), rec("2026-03-04", "支出", "信貸", 10),
                   rec("2026-03-05", "支出", "儲蓄基金", 15), rec("2026-03-06", "轉帳", "儲蓄基金", 999)]
        result = calculate_household_ratios(records, {2026: BUDGET}, ["2026-03"])
        row = result["monthly"][0]
        self.assertEqual((row["fixed"], row["repayments"], row["savings"], row["unmatched_count"]), (30, 10, 15, 0))
        rates = row["rates"]
        self.assertAlmostEqual(rates["available"], 0.6)
        self.assertAlmostEqual(rates["living"], 0.4)
        self.assertAlmostEqual(rates["unallocated"], 0.25)
        self.assertAlmostEqual(rates["savings"], 0.15)

    def test_zero_income_has_no_rates(self):
        result = calculate_household_ratios([rec("2026-03-02", "支出", "房貸", 30)], {2026: BUDGET}, ["2026-03"])
        self.assertIsNone(result["monthly"][0]["rates"]["available"])
        self.assertIsNone(result["monthly"][0]["rates"]["savings"])

    def test_unmatched_is_flagged_not_guessed(self):
        records = [rec("2026-03-01", "收入", "薪資", 100), rec("2026-03-02", "支出", "未知", 50)]
        row = calculate_household_ratios(records, {2026: BUDGET}, ["2026-03"])["monthly"][0]
        self.assertEqual((row["unmatched_amount"], row["unmatched_count"]), (50, 1))
        self.assertEqual(row["fixed"] + row["variable"], 0)

    def test_summary_uses_summed_amounts(self):
        records = [rec("2026-02-01", "收入", "薪資", 100), rec("2026-02-02", "支出", "房貸", 10),
                   rec("2026-03-01", "收入", "薪資", 300), rec("2026-03-02", "支出", "房貸", 150),
                   rec("2026-02-03", "支出", "儲蓄基金", 40), rec("2026-03-03", "支出", "儲蓄基金", 20)]
        result = calculate_household_ratios(records, {2026: BUDGET}, ["2026-02", "2026-03"])
        total = summarize_period(result, ["2026-02", "2026-03"])
        self.assertAlmostEqual(total["rates"]["available"], 240 / 400)
        self.assertEqual(total["savings"], 60)
        self.assertAlmostEqual(total["rates"]["savings"], 60 / 400)

    def test_manual_mapping_and_missing_budget(self):
        rule = {"year": 2026, "source_main": "雜項", "source_sub": "外食", "target_project": "P",
                "target_main": "生活", "target_sub": "餐飲"}
        records = [rec("2026-03-01", "收入", "薪資", 100), rec("2026-03-02", "支出", "外食", 40, "雜項"),
                   rec("2025-12-01", "收入", "薪資", 100)]
        result = calculate_household_ratios(records, {2026: BUDGET}, ["2025-12", "2026-03"], [rule])
        self.assertEqual(result["monthly"][0]["variable"], 40)
        self.assertEqual(result["missing_budget_months"], ["2025-12"])


if __name__ == "__main__":
    unittest.main()
