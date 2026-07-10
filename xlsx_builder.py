import copy

from openpyxl import load_workbook

WRAP_UP_COLUMNS = [
    "cell_id", "difficulty", "level_scope", "question_type", "content_question",
    "content_choice_1", "content_choice_2", "content_choice_3", "content_choice_4",
    "content_choice_5", "content_answer", "expected_answer", "content_text_prompt",
    "content_condition_1", "content_condition_2", "content_condition_3", "semester",
    "explanation", "external_ref",
]

CHAPTER_COLUMNS = ["chapter_id", "level", "chapter_no", "title", "textbook_pages"]
CELL_COLUMNS = ["cell_id", "chapter_id", "cell_order", "name", "description", "level"]


def _header_map(ws):
    """1행의 헤더명 -> 열번호(1-based) 매핑. 템플릿의 실제 컬럼 순서를 그대로 존중한다."""
    mapping = {}
    for cell in next(ws.iter_rows(min_row=1, max_row=1)):
        if cell.value:
            mapping[str(cell.value).strip()] = cell.column
    return mapping


def _capture_row_style(ws, row_idx, max_col):
    """서식을 복제해 재사용할 수 있도록 특정 행(보통 첫 데이터 행)의 셀 스타일을 저장."""
    styles = {}
    for col in range(1, max_col + 1):
        cell = ws.cell(row=row_idx, column=col)
        styles[col] = {
            "font": copy.copy(cell.font),
            "border": copy.copy(cell.border),
            "fill": copy.copy(cell.fill),
            "alignment": copy.copy(cell.alignment),
            "number_format": cell.number_format,
            "protection": copy.copy(cell.protection),
        }
    return styles


def _apply_style(cell, style):
    cell.font = style["font"]
    cell.border = style["border"]
    cell.fill = style["fill"]
    cell.alignment = style["alignment"]
    cell.number_format = style["number_format"]
    cell.protection = style["protection"]


def _write_rows(ws, records):
    header_to_col = _header_map(ws)
    max_col = max(header_to_col.values()) if header_to_col else ws.max_column

    # 원본 서식을 유지하기 위해, 기존 데이터 첫 행(있다면) 또는 헤더 행의 스타일을 미리 캡처
    template_row = 2 if ws.max_row >= 2 else 1
    row_style = _capture_row_style(ws, template_row, max_col)
    row_height = ws.row_dimensions[template_row].height if template_row in ws.row_dimensions else None

    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)

    for i, record in enumerate(records, start=2):
        for col_name, value in record.items():
            col_idx = header_to_col.get(col_name)
            if col_idx:
                ws.cell(row=i, column=col_idx, value=value)
        for col_idx in range(1, max_col + 1):
            _apply_style(ws.cell(row=i, column=col_idx), row_style[col_idx])
        if row_height is not None:
            ws.row_dimensions[i].height = row_height


def build_workbook(template_path, chapters, cells, wrap_up_rows, output_path):
    wb = load_workbook(template_path)
    _write_rows(wb["chapter"], chapters)
    _write_rows(wb["cell"], cells)
    _write_rows(wb["wrap_up_item"], wrap_up_rows)
    wb.save(output_path)
    return output_path
