import unittest

from streamlit.testing.v1 import AppTest


APP = '''
from unittest.mock import patch
from utils.household_ratios_view import render_household_ratios

budget = {
    "categories": [
        {"project": "P", "main_category": "居住", "sub_category": "房貸", "expense_type": "固定支出", "budget": 1},
        {"project": "P", "main_category": "生活", "sub_category": "餐飲", "expense_type": "變動支出", "budget": 1},
        {"project": "P", "main_category": "理財", "sub_category": "增貸", "expense_type": "儲蓄支出", "budget": 1},
    ],
    "sub_category_mapping": {},
}
records = [
    {"date": "2026-12-01", "type": "收入", "main_category": "", "sub_category": "薪資", "amount": 100},
    {"date": "2026-12-02", "type": "支出", "main_category": "居住", "sub_category": "房貸", "amount": 30},
    {"date": "2026-12-03", "type": "支出", "main_category": "生活", "sub_category": "餐飲", "amount": 20},
    {"date": "2026-12-04", "type": "支出", "main_category": "其他", "sub_category": "未知", "amount": 5},
    {"date": "2026-12-05", "type": "支出", "main_category": "理財", "sub_category": "儲蓄基金", "amount": 8},
    {"date": "2026-12-06", "type": "支出", "main_category": "理財", "sub_category": "增貸", "amount": 12},
]
with patch("utils.budget_health_view.resolve_budget_for_year", return_value=("test.xlsx", 2026, False)), \\
     patch("utils.budget_health_view.load_budget_from_excel", return_value=budget):
    render_household_ratios(records, 2026, 12, {})
'''


class HouseholdRatiosViewTests(unittest.TestCase):
    def test_view_metrics_and_period(self):
        app = AppTest.from_string(APP, default_timeout=15).run()
        self.assertFalse(app.exception)
        values = {m.label: m.value for m in app.metric}
        self.assertEqual(values["可運用率"], "58.0%")
        self.assertEqual(values["生活結餘率"], "38.0%")
        self.assertEqual(values["未分配結餘率"], "30.0%")
        self.assertEqual(values["實際儲蓄率"], "8.0%")
        self.assertEqual(app.metric[3].delta, "已存 8 元")
        self.assertTrue(any("未能唯一對應" in w.value for w in app.warning))
        app.segmented_control(key="ratios_month_count").set_value(1).run()
        self.assertFalse(app.exception)
        self.assertGreaterEqual(len(app.dataframe), 2)
        allocation = app.dataframe[0].value.set_index("項目")["金額"]
        self.assertEqual(allocation["貸款還款（另列）"], 12)
        self.assertEqual(allocation["實際儲蓄（儲蓄基金）"], 8)


if __name__ == "__main__":
    unittest.main()
