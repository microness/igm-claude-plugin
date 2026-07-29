"""
로우데이터(설문 응답 원본) xlsx에서 점수/정성 응답을 "사람이 손으로 옮겨 적지
않고" 코드로 직접 추출하기 위한 유틸리티.

배경 — 왜 이 파일이 필요한가:
과거 파이프라인은 2·3단계에서 Claude가 로우데이터를 읽고 score_counts 딕셔너리나
respondents 튜플 리스트를 "손으로 타이핑"해서 fill_excel_aggregate/fill_nps_summary에
넘기도록 되어 있었다. 이 방식에서 응답자 1명의 점수를 옮겨 적다 오타가 났는데
(7점 -> 9점), 이후 3단계 검산이 "생성된 엑셀집계/NPS요약 파일끼리" 서로 대조하는
방식이었기 때문에 — 둘 다 같은 잘못된 손입력 값에서 파생되었으므로 — 서로는
완벽히 일치해서 검산을 통과해버렸다. 즉 자기 자신과만 비교하는 검증은 입력 단계의
오류를 절대 잡아내지 못한다.

이 파일은 그 근본 원인을 없앤다:
1. extract_records() 가 로우데이터를 코드로 직접 읽어 score_counts/qualitative/
   respondents 를 전부 만들어준다 — Claude가 값을 다시 타이핑할 필요 자체가 없다.
2. verify_against_raw() 가 "새로 연 로우데이터 파일"을 기준으로 저장된 산출물
   (엑셀집계/NPS요약)의 실제 값과 독립적으로 재대조한다 — 산출물끼리의 자기 참조
   비교가 아니라 항상 원본 소스와 직접 비교한다.
"""
from __future__ import annotations
from collections import Counter
from openpyxl import load_workbook

# 헤더 텍스트로 컬럼을 찾는다 (컬럼 위치가 로우데이터마다 달라질 수 있으므로
# 고정 인덱스 대신 헤더 문자열 패턴으로 탐색한다).
HEADER_PATTERNS = {
    "score": "추천하시나요",          # 문항① — 10점 만점 추천 점수
    "work": "본인의 업무에 적용",      # 문항② — 업무 활용 계획
    "improve": "개선할 부분",          # 문항③ — 개선 요청
    "good": "좋았던 점",               # 문항④ — 좋았던 점
    "topic": "추가로 교육",            # 문항⑤ — 희망 주제
}


def _find_columns(header_row) -> dict:
    cols = {}
    for idx, cell in enumerate(header_row):
        if not isinstance(cell, str):
            continue
        for key, pattern in HEADER_PATTERNS.items():
            if key not in cols and pattern in cell:
                cols[key] = idx
    missing = [k for k in HEADER_PATTERNS if k not in cols]
    if missing:
        raise ValueError(
            f"로우데이터 헤더에서 다음 문항 컬럼을 찾지 못했습니다: {missing}. "
            "설문 문항 문구가 바뀌었다면 HEADER_PATTERNS를 갱신하세요."
        )
    return cols


def extract_records(raw_path: str, sheet_name: str = "Sheet1") -> list[tuple]:
    """로우데이터를 코드로 직접 읽어 (id, score, work, improve, good, topic) 튜플
    리스트로 반환한다. 이 리스트를 그대로 fill_nps_summary(respondents=...)에
    넘기고, score_counts_from_records/qualitative_from_records로 2단계 입력도
    만든다 — 어떤 값도 손으로 다시 입력하지 않는다."""
    wb = load_workbook(raw_path, data_only=True)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    header, data = rows[0], rows[1:]
    cols = _find_columns(header)

    records = []
    for r in data:
        if r[0] is None:
            continue
        rid = r[0]
        score = r[cols["score"]]
        work = (r[cols["work"]] or "").strip() if isinstance(r[cols["work"]], str) else (r[cols["work"]] or "")
        improve = (r[cols["improve"]] or "").strip() if isinstance(r[cols["improve"]], str) else (r[cols["improve"]] or "")
        good = (r[cols["good"]] or "").strip() if isinstance(r[cols["good"]], str) else (r[cols["good"]] or "")
        topic = (r[cols["topic"]] or "").strip() if isinstance(r[cols["topic"]], str) else (r[cols["topic"]] or "")
        records.append((rid, int(score), work, improve, good, topic))
    return records


def score_counts_from_records(records: list[tuple]) -> dict:
    """2단계 fill_excel_aggregate(score_counts=...) 인자를 코드로 생성한다."""
    counter = Counter(r[1] for r in records)
    return {s: int(counter.get(s, 0)) for s in range(10, 0, -1)}


def qualitative_from_records(records: list[tuple]) -> dict:
    """2단계 fill_excel_aggregate(qualitative=...) 인자를 코드로 생성한다.
    빈 응답/공백만 제외하고, '없음'류 텍스트는 그대로 남긴다 (5-3/5-4 각주
    통계에 필요)."""
    def nonblank(vals):
        return [v for v in vals if v and str(v).strip()]

    return {
        "업무활용": nonblank([r[2] for r in records]),
        "개선요청": nonblank([r[3] for r in records]),
        "좋았던점": nonblank([r[4] for r in records]),
        "희망주제": nonblank([r[5] for r in records]),
    }


def verify_against_raw(raw_path: str, agg_path: str, nps_path: str, sheet_name: str = "Sheet1") -> dict:
    """3단계 검증의 핵심: 저장된 엑셀집계/NPS요약 파일을, "지금 막 새로 연"
    로우데이터와 직접 대조한다. 절대 2·3단계에서 쓰던 메모리상의 변수를
    재사용하지 않고 raw_path를 다시 읽는다 — 그래야 입력 단계의 오타가 있어도
    검증이 이를 잡아낼 수 있다 (산출물끼리 비교하면 같은 오타를 공유하므로
    항상 "일치"로 나와 무의미하다).

    agg_path/nps_path 는 반드시 data_only=True 로 읽을 수 있는, 즉 한 번
    LibreOffice/Excel에서 열어 수식이 계산된 상태의 파일이어야 한다
    (soffice --headless --convert-to xlsx 로 재계산 라운드트립 권장).

    반환값의 "ok" 가 False 이면 최소 하나의 항목이 불일치한 것이므로, 결과를
    사용자에게 보고하기 전에 반드시 원인을 밝히고 수정해야 한다.
    """
    fresh_records = extract_records(raw_path, sheet_name=sheet_name)
    n = len(fresh_records)
    raw_scores = [r[1] for r in fresh_records]
    raw_counter = Counter(raw_scores)
    raw_avg = sum(raw_scores) / n if n else 0

    agg = load_workbook(agg_path, data_only=True)
    aws = agg[agg.sheetnames[0]]
    score_cols = {10: "J", 9: "K", 8: "L", 7: "M", 6: "N", 5: "O", 4: "P", 3: "Q", 2: "R", 1: "S"}
    agg_counts = {s: aws[f"{col}13"].value or 0 for s, col in score_cols.items()}
    agg_total = aws["T13"].value
    agg_avg = aws["E13"].value

    nps = load_workbook(nps_path, data_only=True)
    nsum = nps["NPS요약"]
    b14, b15, b16, b17 = nsum["B14"].value, nsum["B15"].value, nsum["B16"].value, nsum["B17"].value
    b19, b23 = nsum["B19"].value, nsum["B23"].value

    fresh_promoter = sum(1 for s in raw_scores if s >= 9)
    fresh_passive = sum(1 for s in raw_scores if 7 <= s <= 8)
    fresh_detractor = sum(1 for s in raw_scores if s <= 6)
    fresh_nps = (fresh_promoter - fresh_detractor) / n * 100 if n else 0

    checks = {
        "응답건수 vs 엑셀집계 T13": (n, agg_total, n == agg_total),
        "점수 히스토그램 (로우데이터 vs 엑셀집계 J13:S13)": (
            dict(raw_counter), agg_counts,
            all(int(raw_counter.get(s, 0)) == int(agg_counts.get(s, 0) or 0) for s in range(1, 11)),
        ),
        "평균 (로우데이터 vs 엑셀집계 E13)": (round(raw_avg, 4), agg_avg, abs(raw_avg - (agg_avg or 0)) < 0.001),
        "평균 (로우데이터 vs NPS B23)": (round(raw_avg, 4), b23, abs(raw_avg - (b23 or 0)) < 0.001),
        "Promoter/Passive/Detractor (로우데이터 재계산 vs NPS B15/16/17)": (
            (fresh_promoter, fresh_passive, fresh_detractor), (b15, b16, b17),
            (fresh_promoter, fresh_passive, fresh_detractor) == (b15, b16, b17),
        ),
        "전체 응답 인원 (로우데이터 vs NPS B14)": (n, b14, n == b14),
        "NPS 스코어 (로우데이터 재계산 vs NPS B19)": (round(fresh_nps, 4), b19, abs(fresh_nps - (b19 or 0)) < 0.001),
    }

    ok = all(v[2] for v in checks.values())
    return {"ok": ok, "checks": checks, "n": n}


if __name__ == "__main__":
    import json
    import sys

    with open(sys.argv[1], encoding="utf-8") as f:
        payload = json.load(f)
    result = verify_against_raw(**payload)
    print(json.dumps(result, ensure_ascii=False, default=str, indent=2))
