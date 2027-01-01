import copy
import unittest
from datetime import date

from utils.cashflow_planning import calculate_cashflow_plan, historical_income_reference, plan_months


class CashflowPlanningTests(unittest.TestCase):
    def setUp(self):
        self.categories = [{"expense_type": "固定支出", "budget": 60},
                           {"expense_type": "儲蓄支出", "budget": 20},
                           {"expense_type": "變動支出", "budget": 10}]

    def test_income_expenses_and_savings_counted_once(self):
        original = copy.deepcopy(self.categories)
        months = plan_months(2027, 11, 3)
        result = calculate_cashflow_plan(self.categories, [60, 20, 10], 120, months)
        self.assertEqual(months, ["2027-11", "2027-12", "2028-01"])
        self.assertEqual(result["expense"], 70)
        self.assertEqual(result["savings"], 20)
        self.assertEqual(result["remaining"], 30)
        self.assertEqual(result["period_remaining"], 90)
        self.assertEqual(result["monthly"][-1]["cumulative_remaining"], 90)
        self.assertEqual(self.categories, original)

    def test_no_income_and_deficit_are_distinct(self):
        months = plan_months(2027, 1, 1)
        missing = calculate_cashflow_plan(self.categories, [60, 20, 10], None, months)
        self.assertIsNone(missing["remaining"])
        deficit = calculate_cashflow_plan(self.categories, [60, 20, 10], 40, months)
        self.assertEqual(deficit["remaining"], -50)

    def test_invalid_inputs_are_rejected(self):
        months = plan_months(2027, 1, 3)
        for bad in (-1, float("nan"), float("inf"), None, "不合法"):
            with self.subTest(bad=bad), self.assertRaises(ValueError):
                calculate_cashflow_plan(self.categories, [60, bad, 10], 100, months)
        with self.assertRaises(ValueError):
            calculate_cashflow_plan(self.categories, [60], 100, months)
        with self.assertRaises(ValueError):
            calculate_cashflow_plan(self.categories, [60, 20, 10], -1, months)
        with self.assertRaises(ValueError):
            plan_months(2027, 1, 13)

    def test_income_reference_excludes_current_future_and_missing_months(self):
        records = [
            {"date": "2026-07-01", "type": "收入", "amount": 100},
            {"date": "2026-07-02", "type": "收入", "amount": 40},
            {"date": "2026-12-03", "type": "收入", "amount": 60},
            {"date": "2026-11-03", "type": "支出", "amount": 500},
            {"date": "2027-01-03", "type": "收入", "amount": 900},
        ]
        result = historical_income_reference(records, 2027, 3, date(2027, 1, 1))
        self.assertEqual(result["window"], ["2026-07", "2026-08", "2026-09", "2026-10", "2026-11", "2026-12"])
        self.assertEqual(result["observed_months"], ["2026-07", "2026-12"])
        self.assertEqual(result["average"], 100)
        self.assertIsNone(historical_income_reference([], 2027, 1, date(2027, 1, 1))["average"])


if __name__ == "__main__":
    unittest.main()