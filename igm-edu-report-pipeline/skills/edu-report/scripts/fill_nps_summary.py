"""
3단계: "NPS요약" 템플릿을 실제 데이터로 채운다.

이 템플릿은 두 시트로 구성:
- '원본데이터(참고)': 응답자별 원점수 + 정성 응답 + Promoter/Passive/Detractor 분류(G열, 수식)
- 'NPS요약': 위 시트를 COUNTIFS/AVERAGE 로 집계하는 리포트 시트

템플릿의 수식은 예시 데이터가 33명(행 2~34)이라고 가정하고
'원본데이터(참고)'!B2:B34 범위를 참조한다. 실제 응답 인원 n이 33이 아니면
이 범위 참조를 B2:B{n+1} 로 "보정"해야 한다 — 이는 수식을 정적 값으로
덮어쓰는 것이 아니라 수식이 참조하는 범위를 실제 응답자 수에 맞게 바꾸는 것이므로
파이프라인 규칙("수식 셀을 값으로 덮어쓰지 말 것")과 충돌하지 않는다.
반드시 수식 형태(= 로 시작)를 유지한 채로 범위 문자열만 치환한다.

사용법:

    from fill_nps_summary import fill_nps_summary

    fill_nps_summary(
        template_path=".../assets/NPS요약_회사명_과정명_YYMMDD.xlsx",
        output_path=".../3.NPS요약본/NPS요약_회사명_과정명_YYMMDD.xlsx",
        course_info={
            "과정명": "...", "일시": "...", "장소": "...", "강사": "...",
            "참석인원": 42, "응답인원": 33,
        },
        respondents=[
            # (id, 추천점수 1~10, 업무활용계획, 개선점, 좋았던점, 추가희망주제)
            (1, 10, "...", "없어요!", "...", "..."),
            ...
        ],
        promoter_highlight={"id": 33, "text": "실제 응답 원문 그대로 인용"},
        detractor_highlight={"id": 3, "score": 4},  # None 이면 Detractor 없음 처리
    )
"""
from __future__ import annotations
import re
import shutil
from openpyxl import load_workbook

from common import assert_not_formula

RAW_SHEET = "원본데이터(참고)"
SUMMARY_SHEET = "NPS요약"
RAW_HEADER_ROW = 1
RAW_START_ROW = 2
RAW_FORMULA_TEMPLATE = '=IF(B{r}>=9,"Promoter",IF(B{r}>=7,"Passive","Detractor"))'


def _grade_from_avg(avg: float) -> str:
    """엑셀집계 템플릿의 등급 산정 기준(G13 수식)과 동일한 로직을 그대로 인용."""
    if avg >= 9:
        return "A+"
    if avg >= 8:
        return "A"
    if avg >= 7:
        return "B+"
    if avg >= 6:
        return "B"
    if avg >= 5:
        return "C+"
    if avg >= 4:
        return "C"
    if avg >= 3:
        return "D+"
    if avg >= 2:
        return "D"
    return " "


def _rewrite_range(formula: str, n: int) -> str:
    """'원본데이터(참고)'!X2:X34 형태의 범위 참조를 응답 인원 n에 맞게 X2:X{n+1}로 치환.
    수식 형태(=...)는 그대로 유지한다 — 값으로 덮어쓰지 않는다."""
    last_row = RAW_START_ROW + n - 1
    return re.sub(r"(\$?[A-Z]+)\$?2:(\$?[A-Z]+)\$?34", lambda m: f"{m.group(1)}2:{m.group(2)}{last_row}", formula)


def fill_nps_summary(template_path: str, output_path: str, course_info: dict, respondents: list, promoter_highlight: dict | None, detractor_highlight: dict | None):
    shutil.copyfile(template_path, output_path)
    wb = load_workbook(output_path)
    raw = wb[RAW_SHEET]
    summary = wb[SUMMARY_SHEET]

    n = len(respondents)

    # 응답 인원과 참석 인원 검산은 SKILL.md 3단계에서 별도로 수행 — 여기서는 값만 기록
    assert course_info["응답인원"] == n, "응답인원 파라미터와 respondents 리스트 길이가 다릅니다."

    # --- 원본데이터(참고) 시트: 응답자 행 채우기 ---
    # 템플릿은 33행(2~34)까지 미리 서식이 있으므로, n<=33이면 남는 행은 비워두고
    # n>33이면 기존 서식을 마지막 행에서 복사해 아래로 늘린다.
    TEMPLATE_LAST_ROW = 34
    if n > (TEMPLATE_LAST_ROW - RAW_START_ROW + 1):
        from common import copy_row_style
        extra = n - (TEMPLATE_LAST_ROW - RAW_START_ROW + 1)
        for i in range(extra):
            dst = TEMPLATE_LAST_ROW + 1 + i
            copy_row_style(raw, TEMPLATE_LAST_ROW, dst, min_col=1, max_col=8)

    for i, (rid, score, work, improve, good, topic) in enumerate(respondents):
        r = RAW_START_ROW + i
        raw.cell(row=r, column=1, value=rid)
        raw.cell(row=r, column=2, value=int(score))
        raw.cell(row=r, column=3, value=work or "")
        raw.cell(row=r, column=4, value=improve or "")
        raw.cell(row=r, column=5, value=good or "")
        raw.cell(row=r, column=6, value=topic or "")
        raw.cell(row=r, column=7, value=RAW_FORMULA_TEMPLATE.format(r=r))  # G열: 분류 수식 (템플릿과 동일 패턴 복제)

    # n이 33보다 작으면 남는 예시 행(35보다 작은 나머지)은 비워서 COUNTIFS 범위 밖으로 나가지
    # 않게 한다 — 어차피 아래에서 COUNTIFS 참조 범위를 n에 맞게 줄이므로 안전하다.
    for r in range(RAW_START_ROW + n, TEMPLATE_LAST_ROW + 1):
        for c in range(1, 8):
            raw.cell(row=r, column=c, value=None)

    # --- NPS요약 시트: 헤더 ---
    header_cells = {
        "B5": course_info["과정명"],
        "B6": course_info["일시"],
        "B7": course_info["장소"],
        "B8": f"{course_info['강사']} 강사",
        "B9": int(course_info["참석인원"]),
        "B10": int(course_info["응답인원"]),
        "B14": int(course_info["응답인원"]),  # 전체 응답 인원 = 응답 인원과 반드시 일치시켜 검산 통과
    }
    for coord, val in header_cells.items():
        assert_not_formula(summary, coord)
        summary[coord] = val

    # --- NPS요약 시트: 수식 범위를 n에 맞게 보정 (형태는 수식 그대로 유지) ---
    for coord in ["B15", "B16", "B17"]:
        cell = summary[coord]
        assert isinstance(cell.value, str) and cell.value.startswith("=")
        cell.value = _rewrite_range(cell.value, n)
    # B19(NPS 스코어), B23(평균 만족도) 는 B14/B15/B17/B23 자체 수식이 이미 B14 등을
    # 참조하므로 별도 범위 보정 불필요 — 단, B23의 AVERAGE 범위도 34 하드코딩이라면 보정.
    b23 = summary["B23"]
    if isinstance(b23.value, str) and "34" in b23.value:
        b23.value = _rewrite_range(b23.value, n)

    # --- 등급/정성 하이라이트 ---
    avg = sum(r[1] for r in respondents) / n if n else 0
    summary["B24"] = _grade_from_avg(avg)

    if promoter_highlight:
        summary["A29"] = f"ID {promoter_highlight['id']}"
        summary["B29"] = f"\"{promoter_highlight['text']}\""
    if detractor_highlight:
        did = detractor_highlight["id"]
        drow = None
        for i, r in enumerate(respondents):
            if r[0] == did:
                drow = RAW_START_ROW + i
                break
        if drow is None:
            raise ValueError(f"detractor_highlight id={did} 를 respondents 에서 찾지 못했습니다.")
        summary["A33"] = f"ID {did} (10점 만점 중 {detractor_highlight['score']}점)"
        summary["B33"] = f"='{RAW_SHEET}'!D{drow}"  # 수식 형태 유지 (원본 개선점 응답을 그대로 인용)
    else:
        summary["A33"] = "해당 없음 (Detractor 없음)"
        summary["B33"] = ""

    wb.save(output_path)
    return {"respondent_count": n, "avg_score": avg, "grade": _grade_from_avg(avg)}


if __name__ == "__main__":
    import json
    import sys

    with open(sys.argv[1], encoding="utf-8") as f:
        payload = json.load(f)
    result = fill_nps_summary(**payload)
    print(json.dumps(result, ensure_ascii=False))
