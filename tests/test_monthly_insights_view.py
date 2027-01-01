import unittest

from streamlit.testing.v1 import AppTest


APP = '''
from datetime import date
from utils.monthly_insights_view import render_monthly_insights
budget = {"categories": [
    {"project": "食", "main_category": "餐飲", "sub_category": "午餐", "expense_type": "變動支出", "budget": 100},
    {"project": "儲蓄", "main_category": "金融", "sub_category": "存款", "expense_type": "儲蓄支出", "budget": 20},
], "sub_category_mapping": {}}
records = [
    {"date": "2026-12-01", "type": "支出", "main_category": "餐飲", "sub_category": "午餐", "amount": 150},
    {"date": "2026-12-02", "type": "支出", "main_category": "餐飲", "sub_category": "未知", "amount": 15},
]
render_monthly_insights(records, budget, 2026, 12, 2026, date(2027, 1, 1))
'''


class MonthlyInsightsViewTests(unittest.TestCase):
    def test_warning_and_savings_update_with_manual_mapping(self):
        app = AppTest.from_string(APP, default_timeout=15).run()
        self.assertFalse(app.exception)
        self.assertTrue(any("當月洞察" in item.label for item in app.expander))
        insight_expander = next(item for item in app.expander if "當月洞察" in item.label)
        self.assertFalse(insight_expander.proto.expanded)
        self.assertTrue(any("尚未唯一對應" in w.value for w in app.warning))
        app.session_state["category_mapping_rules"] = [{
            "year": 2026, "source_main": "餐飲", "source_sub": "未知",
            "target_project": "儲蓄", "target_main": "金融", "target_sub": "存款",
        }]
        app.run()
        self.assertFalse(app.exception)
        self.assertFalse(any("尚未唯一對應" in w.value for w in app.warning))
        self.assertTrue(any(m.label == "已對應儲蓄支出" and m.value == "15.00 元" for m in app.metric))
        self.assertGreaterEqual(len(app.get("plotly_chart")), 1)

    def test_in_progress_month_is_labeled(self):
        app = AppTest.from_string(APP.replace("date(2027, 1, 1)", "date(2026, 12, 10)"), default_timeout=15).run()
        self.assertFalse(app.exception)
        self.assertTrue(any("本月尚未結束" in item.value for item in app.info))


if __name__ == "__main__":
    unittest.main()