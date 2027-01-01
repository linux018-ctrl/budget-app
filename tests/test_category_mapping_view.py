import json
import unittest

from streamlit.testing.v1 import AppTest


APP = '''
from datetime import date
from unittest.mock import patch
from utils.budget_health_view import render_budget_health
from utils.cashflow_planning_view import render_cashflow_planning
from utils.monthly_insights_view import render_monthly_insights

budget = {
    "categories": [
        {"project": "住", "main_category": "房屋", "sub_category": "居住費", "expense_type": "固定支出", "budget": 50.0},
        {"project": "住", "main_category": "房屋", "sub_category": "預留金", "expense_type": "儲蓄支出", "budget": 20.0},
    ],
    "sub_category_mapping": {},
}
records = [{"date": "2026-12-01", "type": "支出", "main_category": "住宅", "sub_category": "租金", "amount": 100}]
with patch("utils.budget_health_view.resolve_budget_for_year", return_value=("test.xlsx", 2026, False)), \\
     patch("utils.budget_health_view.load_budget_from_excel", return_value=budget):
    render_monthly_insights(records, budget, 2026, 12, 2026, date(2027, 1, 1))
    render_budget_health(records, 2026, 12, {})
    render_cashflow_planning(budget, 2026, records, 2026, 12)
'''

RULE = {"year": 2026, "source_main": "住宅", "source_sub": "租金",
        "target_project": "住", "target_main": "房屋", "target_sub": "預留金"}


class CategoryMappingViewTests(unittest.TestCase):
    def test_apply_and_remove_updates_health_and_savings(self):
        app = AppTest.from_string(APP, default_timeout=20).run()
        self.assertFalse(app.exception)
        self.assertTrue(any(m.label == "未對應支出" and m.value == "100 元" for m in app.metric))
        app.selectbox(key="mapping_source").select("2026 年 · 住宅 → 租金").run()
        self.assertFalse(app.exception)
        app.selectbox(key="mapping_target_2026_2_住宅_租金").select("住 / 房屋 / 預留金 〔儲蓄〕").run()
        app.button(key="mapping_apply").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["category_mapping_rules"], [RULE])
        self.assertTrue(any(m.label == "未對應支出" and m.value == "0 元" for m in app.metric))
        self.assertTrue(any(m.label == "所選月已對應儲蓄支出" and m.value == "100 元" for m in app.metric))
        self.assertTrue(any(m.label == "已對應儲蓄支出" and m.value == "100.00 元" for m in app.metric))
        app.selectbox(key="mapping_remove_source").select("2026 年 · 住宅 → 租金").run()
        app.button(key="mapping_remove").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["category_mapping_rules"], [])
        self.assertTrue(any(m.label == "未對應支出" and m.value == "100 元" for m in app.metric))

    def test_import_invalid_does_not_change_existing_rules(self):
        app = AppTest.from_string(APP, default_timeout=20)
        app.session_state["category_mapping_rules"] = [RULE]
        app.run()
        app.file_uploader(key="mapping_upload").upload("broken.json", b"{bad").run()
        app.button(key="mapping_import").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["category_mapping_rules"], [RULE])
        self.assertTrue(any("匯入失敗" in error.value for error in app.error))

    def test_import_valid_rules(self):
        app = AppTest.from_string(APP, default_timeout=20).run()
        content = json.dumps({"version": 1, "rules": [RULE]}, ensure_ascii=False).encode("utf-8")
        app.file_uploader(key="mapping_upload").upload("mappings.json", content).run()
        app.button(key="mapping_import").click().run()
        self.assertFalse(app.exception)
        self.assertEqual(app.session_state["category_mapping_rules"], [RULE])
        self.assertTrue(any(m.label == "所選月已對應儲蓄支出" and m.value == "100 元" for m in app.metric))

    def test_changing_source_does_not_reuse_previous_target(self):
        app_code = APP.replace(
            '"amount": 100}]',
            '"amount": 100}, {"date": "2026-12-02", "type": "支出", '
            '"main_category": "住宅", "sub_category": "裝修", "amount": 1}]',
        )
        app = AppTest.from_string(app_code, default_timeout=20).run()
        app.selectbox(key="mapping_source").select("2026 年 · 住宅 → 租金").run()
        app.selectbox(key="mapping_target_2026_2_住宅_租金").select("住 / 房屋 / 預留金 〔儲蓄〕").run()
        app.selectbox(key="mapping_source").select("2026 年 · 住宅 → 裝修").run()
        self.assertFalse(app.exception)
        self.assertIsNone(app.selectbox(key="mapping_target_2026_2_住宅_裝修").value)
        self.assertTrue(app.button(key="mapping_apply").disabled)


if __name__ == "__main__":
    unittest.main()