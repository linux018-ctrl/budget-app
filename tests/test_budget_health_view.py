import unittest

from streamlit.testing.v1 import AppTest


APP = '''
from unittest.mock import patch
from utils.budget_health_view import render_budget_health

budget = {
    "categories": [{"project": "食", "main_category": "餐飲", "sub_category": "午餐",
                    "expense_type": "變動支出", "budget": 100}],
    "sub_category_mapping": {},
}
records = [
    {"date": "2026-11-02", "type": "支出", "main_category": "餐飲", "sub_category": "午餐", "amount": 150},
    {"date": "2026-12-03", "type": "支出", "main_category": "餐飲", "sub_category": "午餐", "amount": 200},
]
with patch("utils.budget_health_view.resolve_budget_for_year", return_value=("test.xlsx", 2026, False)), \\
     patch("utils.budget_health_view.load_budget_from_excel", return_value=budget):
    render_budget_health(records, 2026, 12, {})
'''


class BudgetHealthViewTests(unittest.TestCase):
    def test_view_and_period_selection(self):
        app = AppTest.from_string(APP, default_timeout=15).run()
        self.assertFalse(app.exception)
        self.assertTrue(any("預算健檢" in h.value for h in app.header))
        self.assertTrue(any("重點洞察" in h.value for h in app.subheader))
        self.assertTrue(any("最常超支" in m.value for m in app.markdown))
        self.assertTrue(any("沒有收入或支出" in w.value for w in app.warning))
        app.segmented_control(key="health_month_count").set_value(3).run()
        self.assertFalse(app.exception)
        self.assertTrue(any(m.label == "可比較月份" and m.value == "2 / 3" for m in app.metric))
        self.assertGreaterEqual(len(app.dataframe), 2)
        self.assertTrue(any("集中支出" in tab.label for tab in app.tabs))


if __name__ == "__main__":
    unittest.main()