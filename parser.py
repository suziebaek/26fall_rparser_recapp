import re
from docx import Document

CIRCLED_NUM = "①②③④⑤⑥⑦⑧⑨⑩"
CIRCLED_LETTER = "ⓐⓑⓒⓓⓔⓕⓖⓗⓘⓙⓚⓛⓜⓝⓞⓟ"

DIFFICULTY_MAP = {"상": "H", "중": "M", "하": "L"}


def parse_chapter_map(docx_path, level="H"):
    """FG_H_챕터.docx 형식(CHAPTER NN 제목 / CELL N 이름)을 파싱해서
    chapter/cell 레코드 목록과, (챕터제목, 셀이름) -> ids 매핑 딕셔너리를 반환한다."""
    doc = Document(docx_path)
    chapters = []  # dict: chapter_id, level, chapter_no, title, textbook_pages
    cells = []     # dict: cell_id, chapter_id, cell_order, name, description, level
    lookup = {}    # (chapter_title_norm, cell_name_norm) -> (chapter_id, cell_id)

    cur_chapter_id = None
    cur_chapter_title = None
    cur_chapter_no = 0

    for p in doc.paragraphs:
        text = p.text.strip()
        if not text:
            continue
        m = re.match(r"CHAPTER\s+(\d+)\s+(.+)", text, re.IGNORECASE)
        if m:
            cur_chapter_no = int(m.group(1))
            cur_chapter_title = re.sub(r"\s+", " ", m.group(2)).strip()
            cur_chapter_id = f"GR-{level}-CH{cur_chapter_no:02d}"
            chapters.append({
                "chapter_id": cur_chapter_id,
                "level": level,
                "chapter_no": cur_chapter_no,
                "title": cur_chapter_title,
                "textbook_pages": None,
            })
            continue
        m = re.match(r"CELL\s+(\d+)\s+(.+)", text, re.IGNORECASE)
        if m and cur_chapter_id:
            cell_order = int(m.group(1))
            cell_name = re.sub(r"\s+", " ", m.group(2)).strip()
            cell_id = f"{cur_chapter_id}-C{cell_order}"
            cells.append({
                "cell_id": cell_id,
                "chapter_id": cur_chapter_id,
                "cell_order": cell_order,
                "name": cell_name,
                "description": None,
                "level": level,
            })
            lookup[_norm(cur_chapter_title), _norm(cell_name)] = (cur_chapter_id, cell_id)
    return chapters, cells, lookup


def _norm(s):
    return re.sub(r"\s+", "", s or "").lower()


def match_cell_id(chapter_title, cell_name, lookup):
    """생성 정보 헤더에서 뽑은 챕터/셀 명칭을 매핑 딕셔너리에서 최대한 유사 매칭."""
    key = (_norm(chapter_title), _norm(cell_name))
    if key in lookup:
        return lookup[key]
    # 완전일치 실패 시 부분포함 매칭 시도
    for (ct, cn), ids in lookup.items():
        if (_norm(chapter_title) in ct or ct in _norm(chapter_title)) and \
           (_norm(cell_name) in cn or cn in _norm(cell_name)):
            return ids
    return None, None


def parse_question_doc(docx_path):
    """문제은행 docx(예: 동사의_종류_자동사_...) 파일 하나를 파싱해서
    {'header': {...}, 'questions': [ {...wrap_up_item 필드...}, ... ]} 반환."""
    doc = Document(docx_path)
    paras = [p.text for p in doc.paragraphs]

    header = {"chapter_title": None, "cell_name": None, "sub_desc": None}
    questions = []
    cur_difficulty = None

    for text in paras:
        if not text.strip():
            continue

        m = re.match(r"생성\s*정보\s*[:：]\s*(.+)", text)
        if m:
            parts = [x.strip() for x in m.group(1).split(">")]
            if len(parts) >= 1:
                header["chapter_title"] = parts[0]
            if len(parts) >= 2:
                header["cell_name"] = parts[1]
            if len(parts) >= 3:
                header["sub_desc"] = ">".join(parts[2:]).strip()
            continue

        if re.match(r"^난이도\s*[:：]", text):
            continue

        m = re.match(r"^【\s*(상|중|하)\s*】", text)
        if m:
            cur_difficulty = DIFFICULTY_MAP[m.group(1)]
            continue

        if re.match(r"^문제\s*\d+", text) or re.search(r"문제\s*\d+\.", text):
            q = _parse_single_question(text, cur_difficulty)
            if q:
                questions.append(q)

    return {"header": header, "questions": questions}


def _strip_review_flag(text):
    """🚨 육안 검수 요망 플래그 블록을 제거하고 '문제 N.' 부터 시작하는 본문만 남긴다."""
    m = re.search(r"문제\s*\d+\.", text)
    if not m:
        return text
    return text[m.start():]


def _parse_single_question(raw_text, difficulty):
    text = _strip_review_flag(raw_text).strip()
    text = text.rstrip("-").strip()  # 문서 구분용 '---' 제거

    m = re.match(r"^문제\s*\d+\.\s*\n?(.*)", text, re.S)
    if not m:
        return None
    body = m.group(1)

    m = re.search(r"정답\s*[:：]\s*\n?\s*([①②③④⑤])", body)
    answer_symbol = m.group(1) if m else None
    question_and_choices = body[: m.start()].strip() if m else body

    explanation = ""
    if m:
        after_answer = body[m.end():]
        me = re.search(r"해설\s*[:：]\s*\n?", after_answer)
        if me:
            explanation = after_answer[me.end():].strip()
            explanation = re.sub(r"^\[정답\s*해설\]\s*[:：]\s*", "", explanation)
        explanation = explanation.strip().strip("-").strip()

    parts = question_and_choices.split("\n\n", 1)
    content_question = parts[0].strip()
    remainder = parts[1].strip() if len(parts) > 1 else ""

    first_choice_idx = None
    for ch in CIRCLED_NUM:
        idx = remainder.find(ch)
        if idx != -1 and (first_choice_idx is None or idx < first_choice_idx):
            first_choice_idx = idx

    content_text_prompt = remainder[:first_choice_idx].strip() if first_choice_idx is not None else remainder
    content_text_prompt = re.sub(r"^\(A\)\s*/\s*\(B\)\s*/\s*\(C\)\s*$", "", content_text_prompt, flags=re.M).strip()
    options_text = remainder[first_choice_idx:] if first_choice_idx is not None else ""

    choices = _split_circled(options_text, CIRCLED_NUM)

    letter_map = {}
    if content_text_prompt:
        for line in content_text_prompt.split("\n"):
            line = line.strip()
            if line and line[0] in CIRCLED_LETTER:
                letter_map[line[0]] = line[1:].strip()

    resolved_choices = []
    for c in choices:
        c = c.strip()
        if len(c) == 1 and c in CIRCLED_LETTER and c in letter_map:
            resolved_choices.append(letter_map[c])
        else:
            resolved_choices.append(c)
    while len(resolved_choices) < 5:
        resolved_choices.append(None)

    content_answer = None
    if answer_symbol:
        content_answer = CIRCLED_NUM.index(answer_symbol) + 1

    return {
        "difficulty": difficulty,
        "question_type": "multiple_choice",
        "content_question": content_question,
        "content_text_prompt": content_text_prompt or None,
        "content_choice_1": resolved_choices[0],
        "content_choice_2": resolved_choices[1],
        "content_choice_3": resolved_choices[2],
        "content_choice_4": resolved_choices[3],
        "content_choice_5": resolved_choices[4],
        "content_answer": content_answer,
        "explanation": explanation or None,
    }


def _split_circled(text, markers):
    if not text:
        return []
    pattern = "(?=[" + "".join(markers) + "])"
    pieces = [p.strip() for p in re.split(pattern, text) if p.strip()]
    out = []
    for p in pieces:
        if p and p[0] in markers:
            p = p[1:].strip()
        p = p.replace("\u3000", " ").strip()
        if p:
            out.append(p)
    return out
