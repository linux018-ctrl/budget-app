"""多月份預算健檢計算，不依賴 Streamlit。"""

from collections import defaultdict
from datetime import date

from utils.category_mapping import mapping_source_key, validate_mapping_rules


def get_health_months(year: int, month: int, count: int) -> list[str]:
    """取得以指定月份為終點的連續月份。"""
    if count < 1:
        raise ValueError("分析月份數必須大於零")
    date(year, month, 1)
    last = year * 12 + month - 1
    result = []
    for offset in range(count - 1, -1, -1):
        y, m = divmod(last - offset, 12)
        result.append(f"{y:04d}-{m + 1:02d}")
    return result


def get_health_monthly_comparison(result: dict) -> list[dict]:
    """取得已對應、非儲蓄分類的各月預算及實際支出。"""
    return [
        {
            "month": month,
            "budget": sum(row["monthly"].get(month, {}).get("budget", 0) for row in result["categories"]),
            "actual": sum(row["monthly"].get(month, {}).get("actual", 0) for row in result["categories"]),
        }
        for month in result["analyzed_months"]
    ]


def analyze_budget_health(records: list, budgets_by_year: dict, months: list[str],
                          manual_mappings: list | None = None) -> dict:
    """比較有收支紀錄且有預算的月份，轉帳和儲蓄分類不納入支出排名。

    以預算子分類與既有對應表歸類。名稱對應不唯一時，不猜測歸屬，
    將金額列入未對應明細；缺資料的月份不視為零支出。
    """
    monthly_records = defaultdict(list)
    for record in records:
        month = str(record.get("date", ""))[:7]
        if month in months and record.get("type") in ("收入", "支出"):
            monthly_records[month].append(record)

    empty_months = [month for month in months if not monthly_records[month]]
    missing_budget_months = [
        month for month in months
        if monthly_records[month] and not budgets_by_year.get(int(month[:4]))
    ]
    analyzed_months = [
        month for month in months
        if monthly_records[month] and budgets_by_year.get(int(month[:4]))
    ]
    series = defaultdict(dict)
    unmatched = defaultdict(lambda: {"amount": 0.0, "count": 0})
    savings_actual = 0.0
    manual_index = {mapping_source_key(rule): rule for rule in validate_mapping_rules(manual_mappings or [])}

    for month in analyzed_months:
        budget = budgets_by_year[int(month[:4])]
        categories = {}
        by_sub = defaultdict(list)
        for cat in budget.get("categories", []):
            key = (cat["project"], cat["main_category"], cat["sub_category"])
            if key in categories:
                raise ValueError("預算表有重複的專案、主分類與子分類組合，請先檢查預算表。")
            categories[key] = cat
            by_sub[cat["sub_category"]].append(key)

        mapped_names = defaultdict(set)
        for budget_sub, names in budget.get("sub_category_mapping", {}).items():
            for name in names:
                mapped_names[name].add(budget_sub)

        actuals = defaultdict(float)
        for record in monthly_records[month]:
            if record.get("type") != "支出":
                continue
            main_name = record.get("main_category", "") or ""
            name = record.get("sub_category", "") or ""
            rule = manual_index.get((int(month[:4]), main_name, name))
            if rule is not None:
                target_key = (rule["target_project"], rule["target_main"], rule["target_sub"])
                candidates = [target_key] if target_key in categories else []
                reason = "手動對應的預算項目已不存在" if not candidates else ""
            else:
                targets = mapped_names.get(name, {name})
                candidates = [key for target in targets for key in by_sub.get(target, [])]
                reason = "找不到預算對應" if not candidates else "存在多個可能的預算對應"
                if len(targets) != 1:
                    candidates = []
                    reason = "存在多個可能的預算對應"
            amount = float(record.get("amount", 0) or 0)
            if len(candidates) != 1:
                label = (int(month[:4]), main_name, name, reason)
                unmatched[label]["amount"] += amount
                unmatched[label]["count"] += 1
                continue
            key = candidates[0]
            if categories[key].get("expense_type") == "儲蓄支出":
                savings_actual += amount
            else:
                actuals[key] += amount

        for key, cat in categories.items():
            if cat.get("expense_type") == "儲蓄支出":
                continue
            series[key][month] = {
                "budget": float(cat.get("budget", 0) or 0),
                "actual": actuals[key],
            }

    results = []
    for key, values in series.items():
        budget_total = sum(v["budget"] for v in values.values())
        actual_total = sum(v["actual"] for v in values.values())
        streak = longest_streak = 0
        for month in months:
            entry = values.get(month)
            if entry is not None and entry["actual"] > entry["budget"]:
                streak += 1
                longest_streak = max(longest_streak, streak)
            else:
                streak = 0
        amounts = [v["actual"] for v in values.values()]
        positive_total = sum(max(value, 0) for value in amounts)
        peak_share = max((max(value, 0) for value in amounts), default=0) / positive_total if positive_total else 0
        results.append({
            "project": key[0], "main_category": key[1], "sub_category": key[2],
            "months": len(values), "budget_total": budget_total, "actual_total": actual_total,
            "average_budget": budget_total / len(values), "average_actual": actual_total / len(values),
            "difference": actual_total - budget_total,
            "over_months": sum(v["actual"] > v["budget"] for v in values.values()),
            "longest_streak": longest_streak,
            "range": max(amounts) - min(amounts),
            "peak_share": peak_share,
            "monthly": values,
        })

    return {
        "months": months, "analyzed_months": analyzed_months,
        "empty_months": empty_months, "missing_budget_months": missing_budget_months,
        "categories": results, "savings_actual": savings_actual,
        "unmatched": [
            {"year": key[0], "main_category": key[1], "sub_category": key[2], "reason": key[3], **value}
            for key, value in unmatched.items()
        ],
    }