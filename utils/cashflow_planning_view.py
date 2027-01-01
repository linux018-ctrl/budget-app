"""未來收支規劃：暫存的預算情境，不修改正式資料。"""

from datetime import date

import pandas as pd
import streamlit as st

from utils.budget_health import analyze_budget_health
from utils.cashflow_planning import calculate_cashflow_plan, historical_income_reference, plan_months
from utils.charts import create_cashflow_plan_chart
from utils.category_mapping_view import SESSION_KEY


@st.fragment
def render_cashflow_planning(budget: dict | None, budget_year: int | None,
                             records: list, year: int, month: int) -> None:
    st.caption("CASH FLOW PLANNING  /  收支規劃")
    st.header("🎯 未來收支規劃")
    st.caption("用年度預算建立假設情境，先看每月支出、儲蓄目標與可能剩餘。")
    st.info("此處僅供模擬，不會修改正式預算或記帳資料；模擬值僅保留於目前瀏覽工作階段。")

    if not budget or not budget.get("categories"):
        st.warning("找不到可使用的年度預算。請先在側邊欄確認預算表。")
        return

    categories = budget["categories"]
    signature = (year, budget_year, tuple(
        (c.get("project"), c.get("main_category"), c.get("sub_category"),
         c.get("expense_type"), c.get("budget")) for c in categories
    ))
    if st.session_state.get("planning_source_signature") != signature:
        st.session_state["planning_source_signature"] = signature
        st.session_state["planning_editor_revision"] = st.session_state.get("planning_editor_revision", 0) + 1

    source_label = f"{budget_year} 年度預算" if budget_year is not None else "所選年度預算"
    st.caption(f"規劃起點：{year} 年 {month} 月  ·  預算來源：{source_label}（來自側邊欄）")
    if budget_year is not None and budget_year != year:
        st.warning(f"目前 {year} 年使用的是 {budget_year} 年預算，模擬結果會沿用這份預算。")
    st.caption("假設所選期間每個月的收入與各分類預算相同；跨年度也不會自動切換預算。結果不是實際預測，也不包含期初帳戶餘額。")

    reference = historical_income_reference(records, year, month, date.today())
    income_key = f"planning_income_{year}"
    with st.container(border=True):
        st.subheader("設定規劃條件")
        if reference["average"] is not None:
            st.caption(
                f"收入參考：{reference['window'][0]} 至 {reference['window'][-1]} 中，"
                f"有收入紀錄的 {len(reference['observed_months'])} 個月平均 "
                f"{reference['average']:,.0f} 元。缺少收入紀錄的月份不納入；請自行確認是否完整。"
            )
            if reference["average"] >= 0 and st.button("採用歷史收入平均", key="planning_use_income"):
                st.session_state[income_key] = float(reference["average"])
        else:
            st.caption("前六個已結束月份沒有可參考的收入紀錄，請自行輸入預估收入。")

        controls = st.columns(2)
        with controls[0]:
            income = st.number_input("預估每月收入（元）", min_value=0.0, value=None, step=1000.0,
                                     format="%.2f", placeholder="請輸入預估收入", key=income_key)
        with controls[1]:
            horizon = st.segmented_control("模擬期間", [3, 6, 12], default=12, required=True,
                                           format_func=lambda value: f"{value} 個月", key="planning_horizon")

    st.subheader("調整每月預算情境")
    st.caption("只需修改「模擬金額」；「儲蓄支出」分類的模擬金額會合計為每月儲蓄目標。")
    if st.button("恢復年度預算金額", key="planning_reset"):
        st.session_state["planning_editor_revision"] += 1
        st.rerun()
    frame = pd.DataFrame([
        {"專案": c["project"], "主分類": c["main_category"], "子分類": c["sub_category"],
         "支出類別": c["expense_type"], "原預算": float(c["budget"]), "模擬金額": float(c["budget"])}
        for c in categories
    ])
    edited = st.data_editor(
        frame, key=f"planning_editor_{st.session_state['planning_editor_revision']}",
        hide_index=True, width="stretch", num_rows="fixed", height=350,
        disabled=["專案", "主分類", "子分類", "支出類別", "原預算"],
        column_config={
            "原預算": st.column_config.NumberColumn(format="localized"),
            "模擬金額": st.column_config.NumberColumn(min_value=0.0, required=True,
                                                    format="localized", help="只影響目前模擬情境"),
        },
        alt="依年度預算分類調整每月模擬金額",
    )

    try:
        months = plan_months(year, month, horizon)
        result = calculate_cashflow_plan(categories, edited["模擬金額"].tolist(), income, months)
    except (ValueError, KeyError) as exc:
        st.error(f"無法計算模擬結果：{exc}")
        return

    st.subheader("每月規劃總覽")
    metrics = st.columns(4)
    metrics[0].metric("預估收入", "尚未輸入" if result["income"] is None else f"{result['income']:,.0f} 元", border=True)
    metrics[1].metric("一般支出預算", f"{result['expense']:,.0f} 元", border=True)
    metrics[2].metric("儲蓄目標", f"{result['savings']:,.0f} 元", border=True)
    metrics[3].metric("預估剩餘", "尚未輸入收入" if result["remaining"] is None else f"{result['remaining']:,.0f} 元", border=True)
    st.caption("預估剩餘 = 預估收入 − 一般支出預算 − 儲蓄目標；儲蓄僅扣除一次。")

    if result["remaining"] is None:
        st.info("請先輸入預估每月收入，才會顯示剩餘金額與期間模擬。")
    else:
        if result["remaining"] < 0:
            st.warning("依目前假設，每月收入不足以同時支付一般支出與儲蓄目標；可調整模擬金額後再比較。")
        st.subheader("期間模擬")
        st.caption(f"{months[0]} — {months[-1]}  ·  每月採用相同假設  ·  累計從零開始，不代表帳戶餘額")
        cols = st.columns(3)
        cols[0].metric("期間一般支出", f"{result['period_expense']:,.0f} 元", border=True)
        cols[1].metric("期間儲蓄目標", f"{result['period_savings']:,.0f} 元", border=True)
        cols[2].metric("期間累計剩餘變化", f"{result['period_remaining']:,.0f} 元", border=True)
        st.plotly_chart(create_cashflow_plan_chart(result["monthly"]), width="stretch",
                        config={"displayModeBar": False},
                        alt="依固定收入、支出與儲蓄假設計算的每月剩餘和累計變化")

    with st.container(border=True):
        st.subheader("所選月份儲蓄參考")
        st.caption("實際儲蓄僅計算記為支出、且能唯一對應至預算表「儲蓄支出」的紀錄；一般轉帳不計入，也不是銀行帳戶餘額。")
        try:
            actual = analyze_budget_health(records, {year: budget}, [f"{year:04d}-{month:02d}"],
                                           st.session_state.get(SESSION_KEY, []))
            if not actual["analyzed_months"]:
                st.info("所選月份沒有可比較的收入或支出紀錄。")
            else:
                values = st.columns(3)
                values[0].metric("所選月已對應儲蓄支出", f"{actual['savings_actual']:,.0f} 元")
                values[1].metric("每月模擬儲蓄目標", f"{result['savings']:,.0f} 元")
                if result["savings"] > 0:
                    values[2].metric("相對模擬目標", f"{actual['savings_actual'] / result['savings'] * 100:,.1f}%")
                else:
                    values[2].metric("相對模擬目標", "尚未設定目標")
                if actual["unmatched"]:
                    st.warning("所選月份有未對應預算的支出，實際儲蓄可能被低估；請先檢查預算健檢的資料完整性。")
                st.caption("此處是與目前模擬目標比較，不代表正式預算的達成率；資料未完整匯出時也可能偏低。")
        except ValueError as exc:
            st.warning(f"目前無法比較儲蓄紀錄：{exc}")