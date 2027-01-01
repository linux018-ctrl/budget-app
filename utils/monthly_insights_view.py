"""月報中的可收合當月洞察。"""

from datetime import date

import pandas as pd
import streamlit as st

from utils.category_mapping_view import SESSION_KEY
from utils.charts import create_monthly_insights_chart
from utils.monthly_insights import get_monthly_insights


def _show_categories(items: list, over: bool) -> None:
    rows = []
    for item in items:
        actual, budget = item["actual_total"], item["budget_total"]
        rows.append({
            "分類": f"{item['project']} / {item['main_category']} / {item['sub_category']}",
            "已對應支出": actual,
            "預算": budget,
            "差額": actual - budget,
            "使用率": f"{actual / budget * 100:,.1f}%" if budget > 0 else "無正數預算",
        })
    st.dataframe(
        pd.DataFrame(rows), hide_index=True, width="stretch",
        column_config={
            "已對應支出": st.column_config.NumberColumn(format="localized"),
            "預算": st.column_config.NumberColumn(format="localized"),
            "差額": st.column_config.NumberColumn(format="localized", help="已對應支出減預算"),
        },
        alt="高於預算的分類及金額" if over else "已對應且符合預算的分類及金額",
    )


def render_monthly_insights(records: list, budget: dict | None, year: int, month: int,
                            budget_year: int | None, today: date) -> None:
    """顯示可核對依據與限制的當月洞察。"""
    with st.expander("💡 當月洞察｜查看本月重點", expanded=False):
        st.caption(f"MONTHLY INSIGHTS  /  {year} 年 {month} 月")
        if budget_year is not None and budget_year != year:
            st.info(f"{year} 年 {month} 月的洞察使用 {budget_year} 年預算；歷史或沿用年度僅供參考。")
        try:
            result = get_monthly_insights(records, budget, year, month, today,
                                          st.session_state.get(SESSION_KEY, []))
        except ValueError as exc:
            st.warning(f"目前無法產生洞察：{exc}")
            return
        if result["status"] == "no_budget":
            st.info("沒有可用的年度預算，請先確認側邊欄的預算來源。")
            return
        if result["status"] == "no_records":
            st.info("所選月份沒有收入或支出紀錄，暫時無法產生當月洞察。")
            return

        if result["period"] == "current":
            st.info("本月尚未結束，目前僅顯示已入帳資料，不對預算控制作整月結論。")
        elif result["period"] == "future":
            st.info("所選月份尚未到來，僅顯示已匯入紀錄，不對整月結果作結論。")

        actual, goal = result["savings_actual"], result["savings_goal"]
        savings_rate = f"{actual / goal * 100:,.1f}%" if goal > 0 else "尚無目標"
        within_count = result["within_budget_count"]
        metrics = st.columns(4)
        metrics[0].metric("已對應超支分類", f"{result['exceeded_count']} 項", border=True)
        metrics[1].metric("有支出且符合預算", f"{within_count} 項" if within_count is not None else "待月底評估", border=True)
        metrics[2].metric("儲蓄目標達成", savings_rate, border=True)
        metrics[3].metric("未對應支出筆數", f"{result['unmatched_count']} 筆", border=True)

        if result["unmatched_count"]:
            st.warning(f"有 {result['unmatched_count']} 筆支出尚未唯一對應預算，合計 {result['unmatched_amount']:,.2f} 元；請至預算健檢確認。")

        chart_col, savings_col = st.columns([1.7, 1])
        with chart_col.container(border=True, height="stretch"):
            st.markdown("**⚠️ 優先關注的預算分類**")
            st.caption("依超出金額排序，最多顯示 3 項已對應的非儲蓄分類。")
            if result["exceeded"]:
                st.plotly_chart(
                    create_monthly_insights_chart(result["exceeded"]), width="stretch",
                    config={"displayModeBar": False},
                    alt="當月超出預算最多的分類，逐項比較預算與已對應支出",
                )
            else:
                st.info("目前已對應的非儲蓄分類沒有高於預算的項目。")

        with savings_col.container(border=True, height="stretch"):
            st.markdown("**🏦 儲蓄進度**")
            st.metric("已對應儲蓄支出", f"{actual:,.2f} 元")
            st.caption(f"預算目標：{goal:,.2f} 元")
            if goal > 0:
                st.progress(max(0.0, min(actual / goal, 1.0)), text=f"目標達成 {actual / goal * 100:,.1f}%")
            else:
                st.info("此年度沒有正數儲蓄預算，無法計算達成率。")
            st.caption("僅包含記為支出且對應「儲蓄支出」的紀錄，不代表帳戶餘額；未對應紀錄可能使其低估。")

        st.markdown("**📋 分類明細**")
        within_col, over_col = st.columns(2)
        with within_col.container(border=True, height="stretch"):
            st.markdown("**✅ 預算內的分類**")
            if result["period"] != "past":
                st.caption("月份尚未結束，暫不列出整月預算控制結果。")
            elif result["within_budget"]:
                _show_categories(result["within_budget"], over=False)
                st.caption("僅列出有正數支出及預算的已對應、非儲蓄分類，最多顯示 3 項。")
            else:
                st.caption("目前沒有符合條件的已對應分類。")
        with over_col.container(border=True, height="stretch"):
            st.markdown("**⚠️ 值得關注**")
            if result["exceeded"]:
                _show_categories(result["exceeded"], over=True)
                st.caption(f"共 {result['exceeded_count']} 個已對應分類高於預算，依超出金額最多顯示 3 項。")
            else:
                st.caption("目前已對應的非儲蓄分類沒有高於預算的項目。")

        st.caption("分類與儲蓄依預算健檢的自動及手動對應計算；既有月報卡片與圖表仍使用原有規則，因此數字可能不同。")
        st.caption("未對應支出不列入分類或儲蓄比較；轉帳不計入。洞察僅依已匯入資料，無法確認資料是否完整。")
        st.caption("依匯入資料與年度預算產生的規則式觀察，不會將財務資料傳給外部 AI。差額為已對應支出減預算，正值代表超支。")
        if result["exceeded"] or result["unmatched_count"]:
            st.caption("💡 建議先確認未對應項目，再檢查高於預算的分類明細與預算是否仍合適。")