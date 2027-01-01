"""收支規劃的純計算邏輯；不寫入預算檔案或記帳資料。"""

from collections import defaultdict
from datetime import date
from math import isfinite


def _amount(value, label: str) -> float:
    try:
        number = float(value)
    except (ValueError, TypeError, OverflowError) as exc:
        raise ValueError(f"{label}必須是大於或等於零的數字。") from exc
    if not isfinite(number) or number < 0:
        raise ValueError(f"{label}必須是大於或等於零的有限數字。")
    return number


def plan_months(year: int, month: int, count: int) -> list[str]:
    """取得從指定年月起算的模擬月份。"""
    date(year, month, 1)
    if not isinstance(count, int) or isinstance(count, bool) or count < 1 or count > 12:
        raise ValueError("模擬期間必須介於 1 到 12 個月。")
    start = year * 12 + month - 1
    months = []
    for offset in range(count):
        current_year, current_month = divmod(start + offset, 12)
        months.append(f"{current_year:04d}-{current_month + 1:02d}")
    return months


def calculate_cashflow_plan(categories: list, planned_amounts: list,
                            monthly_income, months: list[str]) -> dict:
    """以每月固定假設計算規劃，儲蓄分類與其他支出各計算一次。"""
    if not categories or len(categories) != len(planned_amounts):
        raise ValueError("預算分類與模擬金額不一致，請重新載入預算。")
    if not months or len(months) > 12:
        raise ValueError("模擬期間必須介於 1 到 12 個月。")
    expense = savings = 0.0
    for category, raw_amount in zip(categories, planned_amounts):
        amount = _amount(raw_amount, "模擬預算")
        if category.get("expense_type") == "儲蓄支出":
            savings += amount
        else:
            expense += amount
    income = None if monthly_income is None else _amount(monthly_income, "預估收入")
    remaining = None if income is None else income - expense - savings
    return {
        "income": income, "expense": expense, "savings": savings,
        "remaining": remaining,
        "period_expense": expense * len(months),
        "period_savings": savings * len(months),
        "period_remaining": None if remaining is None else remaining * len(months),
        "monthly": [
            {"month": month, "income": income, "expense": expense, "savings": savings,
             "remaining": remaining,
             "cumulative_remaining": None if remaining is None else remaining * (index + 1)}
            for index, month in enumerate(months)
        ],
    }


def historical_income_reference(records: list, year: int, month: int, today: date) -> dict:
    """統計規劃起點之前、最多最近六個已結束月份中有收入紀錄的月平均。"""
    date(year, month, 1)
    start = min(year * 12 + month - 1, today.year * 12 + today.month - 1)
    window = []
    for offset in range(6, 0, -1):
        y, m = divmod(start - offset, 12)
        window.append(f"{y:04d}-{m + 1:02d}")
    totals = defaultdict(float)
    for record in records:
        record_month = str(record.get("date", ""))[:7]
        if record_month in window and record.get("type") == "收入":
            try:
                value = float(record.get("amount", 0))
            except (TypeError, ValueError, OverflowError):
                continue
            if isfinite(value):
                totals[record_month] += value
    observed = [item for item in window if item in totals]
    return {
        "window": window,
        "observed_months": observed,
        "average": sum(totals[item] for item in observed) / len(observed) if observed else None,
    }