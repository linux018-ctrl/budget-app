"""預算分類對應管理介面；設定只保存在使用者工作階段。"""

import streamlit as st

from utils.category_mapping import (
    export_mapping_rules, import_mapping_rules, mapping_source_key, merge_mapping_rules,
)

SESSION_KEY = "category_mapping_rules"


def _source_label(key: tuple) -> str:
    year, main, sub = key
    return f"{year} 年 · {main or '（空白主分類）'} → {sub or '（空白子分類）'}"


def _target_label(item: tuple) -> str:
    project, main, sub, expense_type = item
    kind = "儲蓄" if expense_type == "儲蓄支出" else "一般支出"
    return f"{project} / {main} / {sub} 〔{kind}〕"


def render_category_mapping_manager(unmatched: list, budgets: dict) -> None:
    """管理使用者確認的對應與本機設定檔備份。"""
    rules = st.session_state.setdefault(SESSION_KEY, [])
    notice = st.session_state.pop("category_mapping_notice", None)
    if notice:
        st.success(notice)
    with st.expander("🔗 管理記帳與預算分類對應", expanded=bool(unmatched)):
        st.caption("規則依記帳年度、主分類與子分類套用到該年度所有相同的支出紀錄，並優先於預算表的自動對應。")
        st.caption("目標項目的預算類型決定歸為一般支出或儲蓄；若沒有合適項目，請先更新該年度預算表。")
        st.warning("設定只保留在目前瀏覽工作階段；重新整理、關閉分頁或雲端重啟後可能消失。請下載備份，之後可重新匯入。")
        st.caption("目前影響「預算健檢」、「未來收支規劃」的儲蓄參考及「當月洞察」；不會修改記帳資料、Excel 預算表或月報原有卡片與圖表。")

        source_keys = {
            (item["year"], item["main_category"], item["sub_category"])
            for item in unmatched if item["year"] in budgets
        }
        source_keys.update(mapping_source_key(rule) for rule in rules if rule["year"] in budgets)
        if source_keys:
            source = st.selectbox("選擇待處理或已設定的記帳分類", sorted(source_keys), index=None,
                                  format_func=_source_label, placeholder="請選擇年度與記帳分類",
                                  key="mapping_source")
            if source is not None:
                categories = budgets[source[0]].get("categories", [])
                targets = sorted({(cat["project"], cat["main_category"], cat["sub_category"], cat["expense_type"])
                                  for cat in categories})
                target_key = f"mapping_target_{source[0]}_{len(source[1])}_{source[1]}_{source[2]}"
                target = st.selectbox("對應的預算項目", targets, index=None, format_func=_target_label,
                                      placeholder="請選擇預算項目與支出類型", key=target_key)
                st.caption("請確認分類及類型正確：變更會影響該記帳年度同分類的所有支出，而非只有目前篩選月份。")
                if st.button("確認並套用對應", key="mapping_apply", disabled=target is None):
                    # 即使在瀏覽器以外修改選項，也只允許使用目前年份實際存在的預算項目。
                    if source not in source_keys or target not in targets:
                        st.error("所選分類已失效，請重新選擇。")
                    else:
                        rule = {"year": source[0], "source_main": source[1], "source_sub": source[2],
                                "target_project": target[0], "target_main": target[1], "target_sub": target[2]}
                        try:
                            st.session_state[SESSION_KEY] = merge_mapping_rules(rules, [rule])
                        except ValueError as exc:
                            st.error(f"無法套用對應：{exc}")
                        else:
                            st.session_state["category_mapping_notice"] = "已套用對應，健檢結果已重新計算；請下載備份。"
                            st.rerun()
        else:
            st.caption("目前分析期間沒有可設定的未對應分類。")

        if rules:
            st.markdown(f"**目前已設定 {len(rules)} 筆對應**")
            for rule in rules:
                st.text(f"{_source_label(mapping_source_key(rule))}  →  {rule['target_project']} / {rule['target_main']} / {rule['target_sub']}")
            to_delete = st.selectbox("選擇要移除的對應", [mapping_source_key(rule) for rule in rules],
                                     index=None, format_func=_source_label, placeholder="選擇一筆規則",
                                     key="mapping_remove_source")
            if st.button("移除選取的對應", key="mapping_remove", disabled=to_delete is None):
                st.session_state[SESSION_KEY] = [rule for rule in rules if mapping_source_key(rule) != to_delete]
                st.session_state["category_mapping_notice"] = "已移除對應，健檢結果已重新計算。"
                st.rerun()
            st.download_button("下載對應設定備份", data=export_mapping_rules(rules),
                               file_name="budget_category_mappings.json", mime="application/json",
                               key="mapping_download")

        imported = st.file_uploader("匯入先前下載的對應設定", type=["json"], key="mapping_upload")
        if imported is not None:
            st.caption("匯入會合併現有設定；相同年度與記帳分類的規則會以匯入內容取代。請只匯入信任的設定檔。")
            if st.button("確認合併匯入", key="mapping_import"):
                try:
                    incoming = import_mapping_rules(imported.getvalue())
                    merged = merge_mapping_rules(rules, incoming)
                except ValueError as exc:
                    st.error(f"匯入失敗，現有設定未變更：{exc}")
                else:
                    st.session_state[SESSION_KEY] = merged
                    st.session_state["category_mapping_notice"] = f"已合併匯入 {len(incoming)} 筆對應；請確認目標分類與類型。"
                    st.rerun()