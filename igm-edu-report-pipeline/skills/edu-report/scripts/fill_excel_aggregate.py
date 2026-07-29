"""
2단계: "엑셀집계" 템플릿을 실제 데이터로 채운다.

사용법 (Claude가 실제 세션에서 실제 데이터로 이 함수를 import 하거나,
이 파일을 복사해 현재 차수 데이터에 맞게 바로 실행):

    from fill_excel_aggregate import fill_excel_aggregate

    fill_excel_aggregate(
        template_path=".../assets/엑셀집계_회사명_과정명_YYMMDD.xlsx",
        output_path=".../2.강의평가결과(엑셀집계)/엑셀집계_회사명_과정명_YYMMDD.xlsx",
        header={
            "일시": "2026-07-23 (10:00~18:30, 7.5H)",
            "장소": "성수",
            "과목": "크리에이티브 디자인 직무 생성형 AI 활용",  # 과정명
            "강사": "ㅇㅇㅇ 대표",
            "참석": 42,   # 참석 인원 (정수)
        },
        score_counts={10: 8, 9: 12, 8: 7, 7: 3, 6: 2, 5: 1, 4: 0, 3: 0, 2: 0, 1: 0},
        qualitative={
            "업무활용": ["...", "..."],   # 문항② 응답 (빈 문자열/미기재 제외하고 전달)
            "개선요청": ["...", "..."],   # 문항③ 응답
            "좋았던점": ["...", "..."],   # 문항④ 응답
            "희망주제": ["...", "..."],   # 문항⑤ 응답
        },
    )

주의:
- score_counts 의 합계는 반드시 로우데이터의 응답 인원과 일치해야 한다 (3단계 검산 대상).
- qualitative 의 각 리스트는 이 함수 안에서 문장 길이(len) 내림차순으로 자동 정렬한다.
  (공백 포함 글자 수 기준. 빈 문자열/"없음"류는 호출 전에 걸러서 넘길지, 그대로 넘겨
  "없음"으로 표기할지는 SKILL.md 5-3/5-4 규칙을 따른다.)
- E8, E13, G13, I13, T13 등 '='로 시작하는 수식 셀에는 절대 값을 쓰지 않는다
  (이 스크립트는 입력 셀에만 값을 쓰도록 하드코딩되어 있고, assert_not_formula로
  실수로 수식 셀 좌표를 건드리면 즉시 예외를 던진다).
"""
from __future__ import annotations
import shutil
from openpyxl import load_workbook

from common import safe_insert_rows, safe_delete_rows, copy_row_style, assert_not_formula

SHEET = "sheet1"

# 입력 셀 좌표 (엑셀집계_회사명_과정명_YYMMDD.xlsx 기준 고정 좌표)
HEADER_CELLS = {
    "일시": "D4",
    "장소": "D5",
    "과목": "D6",   # 과정정보의 "과정명"과 동일하게 채운다
    "강사": "D7",
    "참석": "D8",   # 참석 인원 (정수) — E8 은 수식이므로 절대 건드리지 않음
}

# 점수 1~10점 응답 인원 입력 셀 (row 13). E13/G13/I13/T13 은 수식.
SCORE_COL = {10: "J", 9: "K", 8: "L", 7: "M", 6: "N", 5: "O", 4: "P", 3: "Q", 2: "R", 1: "S"}
SCORE_ROW = 13
COURSE_LABEL_CELL = "B13"  # 문항① 과목명(=과정명) — 병합 B13:D13

# 정성 문항 섹션: 헤더 텍스트 접두어와 예시행 시작 위치(헤더 바로 다음 행)
QUALITATIVE_SECTIONS = [
    # key,         헤더 텍스트 접두어
    ("업무활용", "2. 이번 강의에서 배운 내용을"),
    ("개선요청", "3. 혹시 강의진행에 있어"),
    ("좋았던점", "4. 이번 강의에서 좋았던 점은"),
    ("희망주제", "5. 추가로 교육 받고 싶은"),
]


def _find_header_row(ws, prefix: str) -> int:
    for row in ws.iter_rows(min_col=2, max_col=2):
        cell = row[0]
        if isinstance(cell.value, str) and cell.value.startswith(prefix):
            return cell.row
    raise ValueError(f"헤더를 찾지 못했습니다: {prefix!r}")


def _fill_qualitative_section(ws, header_prefix: str, answers: list[str]):
    """헤더 다음에 있는 예시행(2개, '>' + 내용 병합) 자리에 실제 답변을 문장 길이
    내림차순으로 정렬해 채운다. 답변 개수가 2개보다 많으면 행을 삽입하고,
    적으면 행을 삭제해서 정확히 answers 개수만큼의 행만 남긴다."""
    header_row = _find_header_row(ws, header_prefix)
    row_a = header_row + 1  # 서식 기준으로 삼을 예시행 (스타일 복사 원본)
    row_b = header_row + 2

    answers_sorted = sorted([a.strip() for a in answers if a and a.strip()], key=len, reverse=True)
    n = len(answers_sorted)

    if n == 0:
        answers_sorted = ["(해당 없음)"]
        n = 1

    if n > 2:
        safe_insert_rows(ws, row_b, amount=n - 2)
        for i in range(n - 2):
            copy_row_style(ws, row_a, row_b + i, min_col=2, max_col=20)
    elif n < 2:
        safe_delete_rows(ws, row_b, amount=2 - n)

    for i, text in enumerate(answers_sorted):
        r = row_a + i
        ws.cell(row=r, column=2, value=">")  # B열 불릿
        target = ws.cell(row=r, column=3)    # C열 (C:T 병합)
        assert not (isinstance(target.value, str) and target.value.startswith("="))
        target.value = text


def fill_excel_aggregate(template_path: str, output_path: str, header: dict, score_counts: dict, qualitative: dict):
    shutil.copyfile(template_path, output_path)
    wb = load_workbook(output_path)
    ws = wb[SHEET]

    # 헤더
    for key, coord in HEADER_CELLS.items():
        assert_not_formula(ws, coord)
        ws[coord] = header[key]
    assert_not_formula(ws, COURSE_LABEL_CELL)
    ws[COURSE_LABEL_CELL] = header["과목"]

    # 점수 히스토그램 (row 13)
    total_from_counts = 0
    for score, col in SCORE_COL.items():
        coord = f"{col}{SCORE_ROW}"
        assert_not_formula(ws, coord)
        count = int(score_counts.get(score, 0))
        ws[coord] = count
        total_from_counts += count

    # 정성 문항 4개 섹션 (뒤에서부터 채우면 앞 섹션 삽입/삭제가 뒤 섹션 헤더 위치에
    # 영향을 주지 않아 더 단순하지만, _find_header_row 로 매번 재탐색하므로 순서는
    # 상관없다 — 삽입/삭제 직후에도 텍스트 기준으로 다시 찾기 때문)
    for key, prefix in QUALITATIVE_SECTIONS:
        _fill_qualitative_section(ws, prefix, qualitative.get(key, []))

    wb.save(output_path)
    return {"total_score_respondents": total_from_counts}


if __name__ == "__main__":
    import json
    import sys

    with open(sys.argv[1], encoding="utf-8") as f:
        payload = json.load(f)
    result = fill_excel_aggregate(**payload)
    print(json.dumps(result, ensure_ascii=False))
