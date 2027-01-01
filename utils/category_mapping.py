"""使用者確認的年度分類對應與匯入匯出格式。"""

import json

RULE_FIELDS = ("source_main", "source_sub", "target_project", "target_main", "target_sub")
MAX_RULES = 1000
MAX_FILE_BYTES = 1_000_000


def validate_mapping_rules(rules: object) -> list[dict]:
    """驗證全部規則後回傳副本；重複來源不靜默覆蓋。"""
    if not isinstance(rules, list) or len(rules) > MAX_RULES:
        raise ValueError(f"對應規則必須為清單，且不超過 {MAX_RULES} 筆。")
    result = []
    seen = set()
    for rule in rules:
        if not isinstance(rule, dict) or set(rule) != {"year", *RULE_FIELDS}:
            raise ValueError("對應規則欄位不正確。")
        year = rule["year"]
        if isinstance(year, bool) or not isinstance(year, int) or not 1 <= year <= 9999:
            raise ValueError("對應規則的年度不正確。")
        clean = {"year": year}
        for field in RULE_FIELDS:
            value = rule[field]
            if not isinstance(value, str) or len(value) > 200 or "\x00" in value:
                raise ValueError("對應分類名稱格式不正確。")
            value = value.strip()
            if field.startswith("target_") and not value:
                raise ValueError("預算目標的專案、主分類和子分類不可為空。")
            clean[field] = value
        key = mapping_source_key(clean)
        if key in seen:
            raise ValueError("對應規則中有重複的年度與記帳分類，請檢查後再匯入。")
        seen.add(key)
        result.append(clean)
    return result


def mapping_source_key(rule: dict) -> tuple:
    return rule["year"], rule["source_main"], rule["source_sub"]


def merge_mapping_rules(existing: list, incoming: list) -> list[dict]:
    """合併規則；相同來源以明確匯入或選擇的新規則取代。"""
    merged = {mapping_source_key(rule): rule for rule in validate_mapping_rules(existing)}
    for rule in validate_mapping_rules(incoming):
        merged[mapping_source_key(rule)] = rule
    return validate_mapping_rules(list(merged.values()))


def export_mapping_rules(rules: list) -> bytes:
    payload = {"version": 1, "rules": validate_mapping_rules(rules)}
    return json.dumps(payload, ensure_ascii=False, indent=2).encode("utf-8")


def import_mapping_rules(content: bytes) -> list[dict]:
    if not isinstance(content, bytes) or len(content) > MAX_FILE_BYTES:
        raise ValueError("設定檔過大或格式不正確。")
    try:
        payload = json.loads(content.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError, RecursionError) as exc:
        raise ValueError("設定檔不是有效的 UTF-8 JSON。") from exc
    if not isinstance(payload, dict) or type(payload.get("version")) is not int or payload["version"] != 1 or set(payload) != {"version", "rules"}:
        raise ValueError("不支援此設定檔格式或版本。")
    return validate_mapping_rules(payload["rules"])