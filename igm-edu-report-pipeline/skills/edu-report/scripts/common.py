"""
공통 유틸리티 — 엑셀집계 / NPS요약 파일을 openpyxl로 채울 때 공통으로 쓰는 함수.

핵심 규칙:
- 절대 수식(=으로 시작하는) 셀을 값으로 덮어쓰지 않는다.
- 응답자 수(행 개수)에 맞춰 병합 행을 늘리거나 줄여야 할 때는 아래
  safe_insert_rows / safe_delete_rows 를 사용한다.
  (openpyxl의 ws.insert_rows / ws.delete_rows는 셀 "값"은 올바르게 밀어주지만
   병합(merge) 범위는 자동으로 따라 움직이지 않는 버그가 있다 — 반드시 이 헬퍼를
   통해 병합을 해제 → 행 삽입/삭제 → 좌표 보정 후 재병합 해야 파일이 깨지지 않는다.
   openpyxl 3.1.5 기준 실측 확인됨.)
"""
from __future__ import annotations
import copy


def safe_insert_rows(ws, idx: int, amount: int = 1):
    """idx번째 행 앞에 amount개의 빈 행을 삽입하면서 병합 범위를 안전하게 보정한다."""
    ranges = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in list(ws.merged_cells.ranges)]
    for (min_row, min_col, max_row, max_col) in ranges:
        ws.unmerge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)

    ws.insert_rows(idx, amount=amount)

    for (min_row, min_col, max_row, max_col) in ranges:
        nr1 = min_row + amount if min_row >= idx else min_row
        nr2 = max_row + amount if max_row >= idx else max_row
        ws.merge_cells(start_row=nr1, start_column=min_col, end_row=nr2, end_column=max_col)


def safe_delete_rows(ws, idx: int, amount: int = 1):
    """idx번째 행부터 amount개의 행을 삭제하면서 병합 범위를 안전하게 보정한다."""
    ranges = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in list(ws.merged_cells.ranges)]
    for (min_row, min_col, max_row, max_col) in ranges:
        ws.unmerge_cells(start_row=min_row, start_column=min_col, end_row=max_row, end_column=max_col)

    ws.delete_rows(idx, amount=amount)

    for (min_row, min_col, max_row, max_col) in ranges:
        if max_row < idx:
            nr1, nr2 = min_row, max_row
        elif min_row >= idx + amount:
            nr1, nr2 = min_row - amount, max_row - amount
        else:
            # 삭제된 블록과 겹치는 병합은 함께 삭제된 것이므로 복원하지 않는다.
            continue
        ws.merge_cells(start_row=nr1, start_column=min_col, end_row=nr2, end_column=max_col)


def copy_row_style(ws, src_row: int, dst_row: int, min_col: int, max_col: int):
    """서식(폰트/테두리/정렬/채우기/행 높이)을 한 행에서 다른 행으로 복사한다."""
    for col in range(min_col, max_col + 1):
        src_cell = ws.cell(row=src_row, column=col)
        dst_cell = ws.cell(row=dst_row, column=col)
        if src_cell.has_style:
            dst_cell.font = copy.copy(src_cell.font)
            dst_cell.border = copy.copy(src_cell.border)
            dst_cell.fill = copy.copy(src_cell.fill)
            dst_cell.number_format = src_cell.number_format
            dst_cell.protection = copy.copy(src_cell.protection)
            dst_cell.alignment = copy.copy(src_cell.alignment)
    if ws.row_dimensions[src_row].height is not None:
        ws.row_dimensions[dst_row].height = ws.row_dimensions[src_row].height


def is_formula_cell(cell) -> bool:
    return isinstance(cell.value, str) and cell.value.startswith("=")


def assert_not_formula(ws, coord: str):
    cell = ws[coord]
    if is_formula_cell(cell):
        raise ValueError(
            f"{ws.title}!{coord} 는 수식 셀입니다 ({cell.value!r}). "
            "절대 값으로 덮어쓰면 안 됩니다 — 입력 셀 매핑을 다시 확인하세요."
        )
