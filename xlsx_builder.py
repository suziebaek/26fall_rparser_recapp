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


def _write_rows(ws, records):
    header_to_col = _header_map(ws)
    if ws.max_row > 1:
        ws.delete_rows(2, ws.max_row - 1)
    for i, record in enumerate(records, start=2):
        for col_name, value in record.items():
            col_idx = header_to_col.get(col_name)
            if col_idx:
                ws.cell(row=i, column=col_idx, value=value)


def build_workbook(template_path, chapters, cells, wrap_up_rows, output_path):
    wb = load_workbook(template_path)
    _write_rows(wb["chapter"], chapters)
    _write_rows(wb["cell"], cells)
    _write_rows(wb["wrap_up_item"], wrap_up_rows)
    wb.save(output_path)
    return output_path
