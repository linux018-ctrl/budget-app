"""家庭財務三率的純計算邏輯；不依賴 Streamlit，也不修改記帳或預算資料。

三率皆以同一期間的收入為分母：
- 可運用率 = (收入 - 固定支出 - 另列的貸款還款) / 收入
- 生活結餘率 = 可運用率再扣除變動支出占比
- 未分配結餘率 = 生活結餘率再扣除實際儲蓄率
- 實際儲蓄率 = 儲蓄基金 / 收入
"""

from collections import defaultdict
from math import isfinite

from utils.budget_health import build_budget_index, classify_expense_record
from utils.category_mapping import mapping_source_key, validate_mapping_rules

FIXED = "固定支出"
SAVINGS = "儲蓄支出"
SAVINGS_FUND = "儲蓄基金"


def _amount(record: dict) -> float:
    try:
        value = float(record.get("amount", 0) or 0)
    except (TypeError, ValueError, OverflowError):
        return 0.0
    return value if isfinite(value) else 0.0


def compute_rates(income: float, fixed: float, variable: float, savings: float,
                  repayments: float) -> dict:
    """收入小於等於零時不計算比率，避免除以零或產生誤導的負分母結果。"""
    if income <= 0:
        return {"available": None, "living": None, "unallocated": None, "savings": None}
    available = income - fixed - repayments
    living = available - variable
    return {
        "available": available / income,
        "living": living / income,
        "unallocated": (living - savings) / income,
        "savings": savings / income,
    }


def _empty_month(month: str) -> dict:
    return {"month": month, "income": 0.0, "fixed": 0.0, "variable": 0.0, "savings": 0.0,
            "repayments": 0.0, "unmatched_amount": 0.0, "unmatched_count": 0}


def calculate_household_ratios(records: list, budgets_by_year: dict, months: list[str],
                               manual_mappings: list | None = None) -> dict:
    """依預算的支出類別與既有分類對應，逐月計算收入、支出分配與三率。

    - 只比較有收入或支出紀錄、且有該年度預算的月份；轉帳不計入。
    - 記帳子分類「儲蓄基金」直接計入實際儲蓄，不需預算對應。
    - 其餘依預算分類：「固定支出」歸固定，「儲蓄支出」依此記帳規則歸還款，其他歸變動。
    - 無法唯一對應預算的支出不猜測歸屬，另列未對應金額並提醒資料不完整。
    """
    manual_index = {mapping_source_key(rule): rule
                    for rule in validate_mapping_rules(manual_mappings or [])}
    by_month = defaultdict(list)
    for record in records:
        month = str(record.get("date", ""))[:7]
        if month in months and record.get("type") in ("收入", "支出"):
            by_month[month].append(record)

    empty_months = [month for month in months if not by_month[month]]
    missing_budget_months = [month for month in months
                             if by_month[month] and not budgets_by_year.get(int(month[:4]))]
    analyzed = []
    for month in months:
        if not by_month[month] or not budgets_by_year.get(int(month[:4])):
            continue
        year = int(month[:4])
        categories, by_sub, mapped_names = build_budget_index(budgets_by_year[year])
        row = _empty_month(month)
        for record in by_month[month]:
            amount = _amount(record)
            if record["type"] == "收入":
                row["income"] += amount
                continue
            if (record.get("sub_category") or "").strip() == SAVINGS_FUND:
                row["savings"] += amount
                continue
            key, _reason = classify_expense_record(record, year, categories, by_sub,
                                                   mapped_names, manual_index)
            if key is None:
                row["unmatched_amount"] += amount
                row["unmatched_count"] += 1
                continue
            expense_type = categories[key].get("expense_type")
            if expense_type == SAVINGS:
                row["repayments"] += amount
            elif expense_type == FIXED:
                row["fixed"] += amount
            else:
                row["variable"] += amount
        row["rates"] = compute_rates(row["income"], row["fixed"], row["variable"],
                         row["savings"], row["repayments"])
        analyzed.append(row)

    return {"months": months, "monthly": analyzed, "empty_months": empty_months,
            "missing_budget_months": missing_budget_months}


def summarize_period(result: dict, months: list[str]) -> dict | None:
    """將所選月份的金額加總後再計算比率，不對各月百分比取平均。"""
    rows = [row for row in result["monthly"] if row["month"] in months]
    if not rows:
        return None
    total = _empty_month("合計")
    for row in rows:
        for field in ("income", "fixed", "variable", "savings", "repayments", "unmatched_amount", "unmatched_count"):
            total[field] += row[field]
    total["month_count"] = len(rows)
    total["rates"] = compute_rates(total["income"], total["fixed"], total["variable"],
                                   total["savings"], total["repayments"])
    return total
