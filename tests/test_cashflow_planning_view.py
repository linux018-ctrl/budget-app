import unittest

from streamlit.testing.v1 import AppTest


APP = '''
from utils.cashflow_planning_view import render_cashflow_planning
budget = {
    "categories": [
        {"project": "食", "main_category": "餐飲", "sub_category": "午餐", "expense_type": "變動支出", "budget": 60.0},
        {"project": "儲蓄", "main_category": "金融", "sub_category": "存款", "expense_type": "儲蓄支出", "budget": 20.0},
    ],
    "sub_category_mapping": {},
}
records = [{"date": "2026-12-01", "type": "支出", "main_category": "金融", "sub_category": "存款", "amount": 10}]
render_cashflow_planning(budget, 2026, records, 2026, 12)
'''


class CashflowPlanningViewTests(unittest.TestCase):
    def test_income_and_budget_edits_update_scenario(self):
        app = AppTest.from_string(APP, default_timeout=15).run()
        self.assertFalse(app.exception)
        self.assertTrue(any("未來收支規劃" in h.value for h in app.header))
        self.assertTrue(any(m.label == "預估剩餘" and m.value == "尚未輸入收入" for m in app.metric))
        app.number_input(key="planning_income_2026").set_value(100.0).run()
        self.assertFalse(app.exception)
        self.assertTrue(any(m.label == "預估剩餘" and m.value == "20 元" for m in app.metric))
        self.assertTrue(any(m.label == "所選月已對應儲蓄支出" and m.value == "10 元" for m in app.metric))
        app.session_state["planning_editor_1"] = {"edited_rows": {0: {"模擬金額": 90.0}}, "added_rows": [], "deleted_rows": []}
        app.run()
        self.assertFalse(app.exception)
        self.assertTrue(any(m.label == "預估剩餘" and m.value == "-10 元" for m in app.metric))
        self.assertTrue(any("收入不足" in w.value for w in app.warning))
        app.button(key="planning_reset").click().run()
        self.assertFalse(app.exception)
        self.assertTrue(any(m.label == "預估剩餘" and m.value == "20 元" for m in app.metric))

    def test_missing_budget(self):
        app = AppTest.from_string(
            "from utils.cashflow_planning_view import render_cashflow_planning\n"
            "render_cashflow_planning(None, None, [], 2027, 1)"
        ).run()
        self.assertFalse(app.exception)
        self.assertTrue(any("找不到可使用的年度預算" in w.value for w in app.warning))


if __name__ == "__main__":
    unittest.main()