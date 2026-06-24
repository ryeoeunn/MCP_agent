import json
import sqlite3

from config import DB_PATH

DECLARATIONS = [
    {
        "name": "load_filter_rules",
        "description": "DB에서 해당 업종의 Hard/Soft Filter 기준을 불러온다. 분석 시작 전 반드시 호출.",
        "parameters": {
            "type": "object",
            "properties": {
                "industry": {"type": "string", "description": "분석 업종 (MFC 고정)"}
            },
            "required": ["industry"],
        },
    },
    {
        "name": "adjust_filter_rules",
        "description": (
            "사용자 요청에 따라 filter_rules를 동적으로 수정한다. "
            "'연면적 500㎡ 이상', '임대료 120% 이하', '수요 밀도 최우선' 같은 "
            "조건을 파싱해서 해당 룰의 value·threshold·weight를 변경한다."
        ),
        "parameters": {
            "type": "object",
            "properties": {
                "industry": {"type": "string"},
                "adjustments": {
                    "type": "array",
                    "description": "수정할 룰 목록",
                    "items": {
                        "type": "object",
                        "properties": {
                            "field":         {"type": "string",  "description": "수정할 필드명"},
                            "new_value":     {"type": "string",  "description": "새 기준값"},
                            "new_threshold": {"type": "number",  "description": "새 제외 임계값 (선택)"},
                            "new_weight":    {"type": "number",  "description": "새 가중치 0~1 (선택)"},
                            "reason":        {"type": "string",  "description": "수정 이유"},
                        },
                        "required": ["field", "reason"],
                    },
                },
            },
            "required": ["industry", "adjustments"],
        },
    },
]


def load_filter_rules(args: dict, run_id: str) -> str:
    industry = args["industry"]
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    rows = conn.execute("""
        SELECT filter_type, field, operator, value, weight, threshold, description
        FROM filter_rules WHERE industry = ? ORDER BY filter_type DESC, id
    """, (industry,)).fetchall()
    conn.close()
    if not rows:
        return json.dumps({"error": f"'{industry}' 룰 없음. db_setup.py 실행 필요."})
    rules = [dict(r) for r in rows]
    print(f"    └ {len(rules)}개 룰 로드")
    return json.dumps({"industry": industry, "rules": rules}, ensure_ascii=False)


def adjust_filter_rules(args: dict, run_id: str) -> str:
    industry    = args["industry"]
    adjustments = args["adjustments"]
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row

    original = [dict(r) for r in conn.execute(
        "SELECT * FROM filter_rules WHERE industry = ?", (industry,)
    ).fetchall()]

    applied = []
    for adj in adjustments:
        field      = adj["field"]
        sets, vals = [], []
        if adj.get("new_value") is not None:
            sets.append("value = ?");     vals.append(str(adj["new_value"]))
        if adj.get("new_threshold") is not None:
            sets.append("threshold = ?"); vals.append(adj["new_threshold"])
        if adj.get("new_weight") is not None:
            sets.append("weight = ?");    vals.append(adj["new_weight"])
        if sets:
            conn.execute(
                f"UPDATE filter_rules SET {', '.join(sets)} WHERE industry=? AND field=?",
                vals + [industry, field],
            )
            applied.append({"field": field, "reason": adj.get("reason", "")})
            print(f"    └ filter_rules 수정: {field} → {adj}")

    modified = [dict(r) for r in conn.execute(
        "SELECT * FROM filter_rules WHERE industry = ?", (industry,)
    ).fetchall()]
    conn.execute("""
        INSERT INTO filter_rules_snapshot (run_id, industry, original, modified, reason)
        VALUES (?, ?, ?, ?, ?)
    """, (run_id, industry,
          json.dumps(original, ensure_ascii=False),
          json.dumps(modified, ensure_ascii=False),
          json.dumps([a["reason"] for a in applied], ensure_ascii=False)))
    conn.commit()
    conn.close()
    return json.dumps(
        {"status": "수정 완료", "applied": applied, "message": f"{len(applied)}개 룰 업데이트됨"},
        ensure_ascii=False,
    )
