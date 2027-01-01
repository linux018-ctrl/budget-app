"""家庭財務三率頁面的 Streamlit 呈現。"""

import pandas as pd
import streamlit as st

from utils.budget_health import get_health_months
from utils.budget_health_view import load_budgets_for_months
from utils.category_mapping_view import SESSION_KEY
from utils.charts import create_household_ratio_chart
from utils.household_ratios import calculate_household_ratios, summarize_period


def _pct(value: float | None) -> str:
    return "—" if value is None else f"{value * 100:.1f}%"


def render_household_ratios(all_records: list, year: int, month: int, overrides: dict) -> None:
    """以收入為分母，顯示可運用率、生活結餘率與未分配結餘率。"""
    st.subheader("🧮 家庭財務三率")
    st.caption("以收入為分母，區分貸款還款、實際存入儲蓄基金的金額，以及尚未分配的結餘。")
    count = st.segmented_control(
        "三率統計期間", [1, 3, 6, 12], default=3, required=True,
        format_func=lambda value: "當月" if value == 1 else f"近 {value} 個月",
        key="ratios_month_count",
    )
    if not all_records:
        st.info("尚無記帳資料，請先選擇資料來源或上傳記帳檔案。")
        return

    window = get_health_months(year, month, max(count, 6))
    selected = window[-count:]
    budgets, notes, errors = load_budgets_for_months(window, overrides)
    if notes:
        st.info("；".join(notes) + "。2026 年以前套用 2026 年預算僅供參考，並非當時實際預算。")
    for error in errors:
        st.warning(error)
    try:
        result = calculate_household_ratios(all_records, budgets, window, st.session_state.get(SESSION_KEY, []))
    except ValueError as exc:
        st.error(f"無法計算家庭財務三率：{exc}")
        return

    summary = summarize_period(result, selected)
    if summary is None:
        st.info("所選期間沒有同時具備收支紀錄與年度預算的月份，無法計算三率。")
        return
    if summary["income"] <= 0:
        st.warning("所選期間收入合計為零或負數，不計算比率。")

    cards = st.columns(4)
    cards[0].metric("可運用率", _pct(summary["rates"]["available"]), border=True,
                    help="(收入 − 固定支出 − 另列的貸款還款) ÷ 收入。")
    cards[1].metric("生活結餘率", _pct(summary["rates"]["living"]), border=True,
                    help="可運用率再扣除變動支出占比。")
    cards[2].metric("未分配結餘率", _pct(summary["rates"]["unallocated"]), border=True,
                    help="生活結餘率再扣除實際儲蓄率；不等於資產增加。")
    cards[3].metric("實際儲蓄率", _pct(summary["rates"]["savings"]), border=True,
                    delta=f"已存 {summary['savings']:,.0f} 元", delta_color="off",
                    help="記帳子分類「儲蓄基金」的支出金額 ÷ 同期間收入；不含貸款還款或未分配結餘。")
    st.caption(f"統計 {summary['month_count']} 個月；多月比率以金額加總後計算，而非各月百分比平均。")

    if summary["unmatched_count"]:
        st.warning(f"有 {summary['unmatched_count']} 筆、合計 {summary['unmatched_amount']:,.0f} 元的支出"
                   "未能唯一對應預算，未計入三率，結餘率可能被高估；請至預算健檢的分類對應處理。")
    if result["empty_months"]:
        st.caption("沒有收入或支出紀錄的月份，已排除：" + "、".join(result["empty_months"]))
    if result["missing_budget_months"]:
        st.caption("沒有可用預算的月份，已排除：" + "、".join(result["missing_budget_months"]))

    allocation = pd.DataFrame([
        {"項目": label, "金額": summary[key],
         "占收入": summary[key] / summary["income"] if summary["income"] > 0 else None}
        for label, key in [("固定支出", "fixed"), ("貸款還款（另列）", "repayments"),
                           ("變動支出", "variable"), ("實際儲蓄（儲蓄基金）", "savings")]
    ])
    with st.container(border=True):
        st.markdown("**收入分配**")
        st.dataframe(
            allocation, hide_index=True, width="stretch",
            alt="比較固定支出、另列的貸款還款、變動支出與實際儲蓄各占多少收入",
            column_config={
                "金額": st.column_config.NumberColumn(format="%,.0f 元"),
                "占收入": st.column_config.ProgressColumn(format="percent", min_value=0.0, max_value=1.0),
            },
        )

    with st.container(border=True):
        st.markdown("**每月趨勢**")
        st.plotly_chart(create_household_ratio_chart(result["monthly"]), width="stretch",
                        config={"displayModeBar": False}, alt="近期每月可運用率、生活結餘率與未分配結餘率趨勢")
        monthly = pd.DataFrame([
            {"月份": row["month"], "收入": row["income"], "固定支出": row["fixed"],
             "貸款還款（另列）": row["repayments"], "變動支出": row["variable"],
             "實際儲蓄": row["savings"], "實際儲蓄率": row["rates"]["savings"],
             "未對應支出": row["unmatched_amount"]}
            for row in result["monthly"]
        ])
        st.dataframe(monthly, hide_index=True, width="stretch",
                     alt="查看每月收入、各類支出、已存金額及實際儲蓄率",
                     column_config={c: st.column_config.NumberColumn(
                         format="percent" if c == "實際儲蓄率" else "%,.0f")
                         for c in monthly.columns if c != "月份"})
    st.caption("只有記帳子分類「儲蓄基金」算實際儲蓄。預算分類中的其他「儲蓄支出」列為貸款還款；"
               "已歸在固定支出的還款不重複列入。當月尚未結束時，數字可能不完整。")
