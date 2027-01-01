"""當月洞察的規則式計算，不呼叫外部服務。"""

from datetime import date

from utils.budget_health import analyze_budget_health


def get_monthly_insights(records: list, budget: dict | None, year: int, month: int,
                         today: date, manual_mappings: list | None = None) -> dict:
    """使用健檢分類口徑分析單月，不修改記帳紀錄或預算。"""
    date(year, month, 1)
    month_key = f"{year:04d}-{month:02d}"
    period = "past" if (year, month) < (today.year, today.month) else (
        "current" if (year, month) == (today.year, today.month) else "future"
    )
    if not budget or not budget.get("categories"):
        return {"status": "no_budget", "period": period}

    health = analyze_budget_health(records, {year: budget}, [month_key], manual_mappings)
    if not health["analyzed_months"]:
        return {"status": "no_records", "period": period}

    categories = health["categories"]
    exceeded = sorted(
        (item for item in categories if item["actual_total"] > item["budget_total"]),
        key=lambda item: item["difference"], reverse=True,
    )
    # 未結束的月份或未入帳的零支出不可作為「控制良好」的判斷。
    within_budget = [] if period != "past" else sorted(
        (item for item in categories
         if item["budget_total"] > 0 and 0 < item["actual_total"] <= item["budget_total"]),
        key=lambda item: item["actual_total"], reverse=True,
    )
    savings_goal = sum(float(item.get("budget", 0) or 0) for item in budget["categories"]
                       if item.get("expense_type") == "儲蓄支出")
    return {
        "status": "ready", "period": period, "within_budget": within_budget[:3],
        "within_budget_count": len(within_budget) if period == "past" else None,
        "exceeded": exceeded[:3], "exceeded_count": len(exceeded),
        "savings_actual": health["savings_actual"], "savings_goal": savings_goal,
        "unmatched_count": sum(item["count"] for item in health["unmatched"]),
        "unmatched_amount": sum(item["amount"] for item in health["unmatched"]),
    }