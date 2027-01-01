import json
import unittest

from utils.budget_health import analyze_budget_health
from utils.category_mapping import export_mapping_rules, import_mapping_rules, merge_mapping_rules


def make_rule(year=2026, source_main="住宅", source_sub="租金", target_sub="居住費"):
    return {"year": year, "source_main": source_main, "source_sub": source_sub,
            "target_project": "住", "target_main": "房屋", "target_sub": target_sub}


def make_budget():
    return {"categories": [
        {"project": "住", "main_category": "房屋", "sub_category": "居住費", "expense_type": "固定支出", "budget": 50},
        {"project": "住", "main_category": "房屋", "sub_category": "預留金", "expense_type": "儲蓄支出", "budget": 20},
    ], "sub_category_mapping": {}}


class CategoryMappingTests(unittest.TestCase):
    def setUp(self):
        self.budgets = {2026: make_budget(), 2027: make_budget()}
        self.records = [
            {"date": "2026-12-01", "type": "支出", "main_category": "住宅", "sub_category": "租金", "amount": 100},
            {"date": "2027-01-01", "type": "支出", "main_category": "住宅", "sub_category": "租金", "amount": 150},
            {"date": "2026-12-02", "type": "轉帳", "main_category": "住宅", "sub_category": "租金", "amount": 999},
        ]
        self.months = ["2026-12", "2027-01"]

    def test_explicit_mapping_is_year_scoped_and_counted_once(self):
        result = analyze_budget_health(self.records, self.budgets, self.months, [make_rule()])
        self.assertEqual(result["categories"][0]["actual_total"], 100)
        self.assertEqual(len(result["unmatched"]), 1)
        self.assertEqual(result["unmatched"][0]["year"], 2027)
        self.assertEqual(result["unmatched"][0]["amount"], 150)

    def test_savings_target_is_excluded_from_expense_and_included_in_savings(self):
        result = analyze_budget_health(self.records, self.budgets, self.months, [make_rule(target_sub="預留金")])
        self.assertEqual(result["savings_actual"], 100)
        self.assertEqual(result["categories"][0]["actual_total"], 0)
        self.assertEqual(result["unmatched"][0]["amount"], 150)

    def test_missing_manual_target_does_not_fall_back_to_automatic_match(self):
        rule = make_rule(source_sub="居住費", target_sub="已刪除")
        records = [{"date": "2026-12-01", "type": "支出", "main_category": "住宅", "sub_category": "居住費", "amount": 30}]
        result = analyze_budget_health(records, self.budgets, self.months, [rule])
        self.assertEqual(result["categories"][0]["actual_total"], 0)
        self.assertEqual(result["unmatched"][0]["reason"], "手動對應的預算項目已不存在")

    def test_export_import_and_merge_replace_only_same_key(self):
        original = [make_rule(), make_rule(2027)]
        self.assertEqual(import_mapping_rules(export_mapping_rules(original)), original)
        merged = merge_mapping_rules(original, [make_rule(target_sub="預留金")])
        self.assertEqual(len(merged), 2)
        self.assertEqual(merged[0]["target_sub"], "預留金")
        self.assertEqual(merged[1], original[1])

    def test_import_rejects_malformed_duplicate_and_oversized_content(self):
        bad_inputs = [b'{', b'\xff', b'x' * 1_000_001,
                      json.dumps({"version": True, "rules": []}).encode(),
                      json.dumps({"version": 2, "rules": []}).encode(),
                      json.dumps({"version": 1, "rules": [make_rule(), make_rule()]}).encode()]
        for content in bad_inputs:
            with self.subTest(length=len(content)), self.assertRaises(ValueError):
                import_mapping_rules(content)


if __name__ == "__main__":
    unittest.main()