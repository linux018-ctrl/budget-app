"""預算健檢頁面的 Streamlit 呈現。"""

import pandas as pd
import streamlit as st

from utils.budget_health import analyze_budget_health, get_health_months, get_health_monthly_comparison
from utils.charts import create_health_monthly_comparison_chart
from utils.category_mapping_view import SESSION_KEY, render_category_mapping_manager
from utils.excel_importer import load_budget_from_excel, resolve_budget_for_year


def _show_categories(rows: list, columns: dict, alt: str, column_config: dict | None = None) -> None:
    frame = pd.DataFrame([{label: row[key] for label, key in columns.items()} for row in rows])
    st.dataframe(frame, hide_index=True, width="stretch", alt=alt, column_config=column_config)


def load_budgets_for_months(months: list[str], overrides: dict) -> tuple[dict, list, list]:
    """載入期間內各年度預算，回傳 (預算, 提示, 錯誤)。"""
    budgets = {}
    notes = []
    errors = []
    for selected_year in sorted({int(item[:4]) for item in months}):
        try:
            path, budget_year, fallback = resolve_budget_for_year(selected_year)
            # 不將更晚的預算當作尚未設定年份的歷史預算。
            if budget_year is None or budget_year > max(selected_year, 2026):
                continue
            data = overrides.get(budget_year)
            if data is None and path:
                data = load_budget_from_excel(path)
            if data:
                budgets[selected_year] = data
                if fallback:
                    notes.append(f"{selected_year} 年使用 {budget_year} 年預算")
        except Exception as exc:
            errors.append(f"{selected_year} 年預算無法載入：{exc}")
    return budgets, notes, errors


def render_budget_health(all_records: list, year: int, month: int, overrides: dict) -> None:
    """依側邊欄的資料來源與年月顯示健檢。"""
    st.caption("BUDGET INSIGHTS  /  收支規劃")
    st.header("🩺 預算健檢")
    st.caption("掌握預算差距、支出趨勢，找出下一步值得關注的分類。")
    count = st.segmented_control(
        "分析期間", [3, 6, 12], default=6, required=True,
        format_func=lambda value: f"近 {value} 個月", key="health_month_count",
    )
    months = get_health_months(year, month, count)
    st.caption(f"分析區間：{months[0]} — {months[-1]}  ·  以側邊欄選取的月份為終點")
    st.caption("僅比較有收支紀錄且有預算的月份；資料不完整或當月尚未結束時，結果可能偏低。")

    if not all_records:
        st.info("尚無記帳資料，請先選擇資料來源或上傳記帳檔案。")
        render_category_mapping_manager([], {})
        return

    budgets, notes, errors = load_budgets_for_months(months, overrides)
    if notes:
        st.info("；".join(notes) + "。2026 年以前套用 2026 年預算僅供參考，並非當時實際預算。")
    for error in errors:
        st.warning(error)

    try:
        result = analyze_budget_health(all_records, budgets, months, st.session_state.get(SESSION_KEY, []))
    except ValueError as exc:
        st.error(f"無法完成預算健檢：{exc}")
        return
    if result["empty_months"]:
        st.warning("沒有收入或支出紀錄的月份，已排除：" + "、".join(result["empty_months"]))
    if result["missing_budget_months"]:
        st.warning("沒有可用預算的月份，已排除：" + "、".join(result["missing_budget_months"]))
    if not result["analyzed_months"]:
        st.info("此期間沒有可供比較的收支紀錄和年度預算；請調整側邊欄年月或資料來源。")
        render_category_mapping_manager([], budgets)
        return

    rows = result["categories"]
    unmatched = result["unmatched"]
    totals = st.columns(4)
    totals[0].metric("可比較月份", f"{len(result['analyzed_months'])} / {count}", border=True)
    totals[1].metric("已對應支出合計", f"{sum(r['actual_total'] for r in rows):,.0f} 元", border=True)
    totals[2].metric("已對應支出－預算", f"{sum(r['difference'] for r in rows):+,.0f} 元", border=True)
    totals[3].metric("未對應支出", f"{sum(r['amount'] for r in unmatched):,.0f} 元", border=True)
    st.caption("正差額代表支出高於預算。比較僅包含已對應的非儲蓄支出；轉帳及未對應項目不列入。")

    if not rows:
        st.info("所選期間沒有可比較的非儲蓄預算分類。")
    else:
        over = sorted((r for r in rows if r["over_months"]),
                      key=lambda r: (r["over_months"], r["difference"]), reverse=True)
        ranked = sorted(rows, key=lambda r: abs(r["difference"]), reverse=True)
        varied = sorted((r for r in rows if r["months"] >= 2 and r["range"] > 0),
                        key=lambda r: r["range"], reverse=True)
        concentrated = sorted(
            (r for r in rows if r["months"] >= 3 and r["actual_total"] > 0 and r["peak_share"] >= 0.6),
            key=lambda r: r["actual_total"], reverse=True,
        )

        with st.container(border=True):
            st.subheader("每月預算與支出")
            st.caption("比較已對應的非儲蓄分類；缺少資料或預算的月份不會顯示。")
            fig = create_health_monthly_comparison_chart(get_health_monthly_comparison(result))
            st.plotly_chart(fig, width="stretch", config={"displayModeBar": False},
                            alt="所選期間每月已對應的非儲蓄預算與實際支出比較")

        st.subheader("重點洞察")
        insights = st.columns(3)
        with insights[0].container(border=True, height="stretch"):
            st.caption("最常超支")
            if over:
                st.markdown(f"**{over[0]['sub_category']}**")
                st.caption(f"{over[0]['project']} · {over[0]['main_category']}")
                st.write(f"{over[0]['over_months']} / {over[0]['months']} 個月超支")
            else:
                st.markdown("**目前沒有超支分類**")
                st.caption("以可比較月份為準")
        with insights[1].container(border=True, height="stretch"):
            st.caption("支出波動最大")
            if varied:
                st.markdown(f"**{varied[0]['sub_category']}**")
                st.caption(f"{varied[0]['project']} · {varied[0]['main_category']}")
                st.write(f"最高與最低相差 {varied[0]['range']:,.0f} 元")
            else:
                st.markdown("**資料尚不足比較**")
                st.caption("至少需要兩個可比較月份")
        with insights[2].container(border=True, height="stretch"):
            st.caption("待檢查分類")
            st.markdown(f"**{len(unmatched)} 個年度分類組合**")
            st.caption("未能唯一對應預算")
            st.write(f"共 {sum(item['count'] for item in unmatched)} 筆紀錄")

        st.subheader("分類分析")
        st.caption("切換下方檢視，查看超支、差額、波動與集中支出的完整分析。")
        over_tab, gap_tab, volatility_tab, concentration_tab = st.tabs(
            ["超支頻率", "預算差額", "支出波動", "集中支出"]
        )
        names = {"專案": "project", "主分類": "main_category", "子分類": "sub_category"}
        currency = st.column_config.NumberColumn(format="localized")

        with over_tab:
            st.markdown("**最常超支的分類**")
            st.caption("超支月數以實際支出大於當月預算計算；缺資料的月份會中斷連續超支。")
            if over:
                _show_categories(over[:10], {**names, "可比較月數": "months", "超支月數": "over_months",
                                             "最長連續超支": "longest_streak", "累計差額": "difference"},
                                 "超支頻率最高的預算分類及累計差額",
                                 {"超支月數": st.column_config.ProgressColumn(min_value=0, max_value=count,
                                                                           format="%d 個月"),
                                  "累計差額": currency})
            else:
                st.success("可比較的分類在所選期間沒有超支月份。")

        with gap_tab:
            st.markdown("**預算與實際差額最大的分類**")
            st.caption("依累計差額的絕對值排序；正值為超過預算，負值為低於預算。")
            _show_categories(ranked[:10], {**names, "可比較月數": "months", "平均月預算": "average_budget",
                                          "平均月支出": "average_actual", "累計差額": "difference"},
                             "預算與實際支出累計差額最大的分類",
                             {"平均月預算": currency, "平均月支出": currency, "累計差額": currency})

        with volatility_tab:
            st.markdown("**波動較大的分類**")
            st.caption("波動金額為最高月支出減最低月支出；不是未來預測。")
            if varied:
                _show_categories(varied[:10], {**names, "可比較月數": "months", "平均月支出": "average_actual",
                                              "最高與最低差額": "range"}, "月支出波動金額最大的預算分類",
                                 {"平均月支出": currency, "最高與最低差額": currency})
            else:
                st.info("目前沒有足夠的月份或支出差異可比較波動。")

        with concentration_tab:
            st.markdown("**可能需要預留的集中支出**")
            st.caption("至少三個可比較月份，且單月占期間正支出 60% 以上；僅供檢查，不能判定為年度費用。")
            if concentrated:
                display = [{**r, "peak_percent": round(r["peak_share"] * 100, 1)} for r in concentrated[:10]]
                _show_categories(display, {**names, "可比較月數": "months", "期間支出": "actual_total",
                                         "單月最高占比（%）": "peak_percent"}, "支出集中在單一月份的分類",
                                 {"期間支出": currency,
                                  "單月最高占比（%）": st.column_config.ProgressColumn(min_value=0, max_value=100,
                                                                                      format="%.1f%%")})
            else:
                st.info("所選期間沒有符合條件的集中支出。")

    st.space("small")
    with st.container(border=True):
        st.subheader("資料完整性")
        if unmatched:
            st.warning("部分支出無法唯一對應預算分類，未納入以上比較；請檢查分類名稱與預算對應表。")
            _show_categories(sorted(unmatched, key=lambda r: abs(r["amount"]), reverse=True),
                             {"記帳年度": "year", "記帳主分類": "main_category", "記帳子分類": "sub_category", "原因": "reason", "筆數": "count", "金額": "amount"},
                             "未能唯一對應預算的支出分類及金額",
                             {"金額": st.column_config.NumberColumn(format="localized")})
        else:
            st.success("所選期間的支出皆已唯一對應預算分類。")
        st.caption("儲蓄分類依預算表辨識並排除；未對應項目的性質尚未確認，不計入比較。")
        render_category_mapping_manager(unmatched, budgets)