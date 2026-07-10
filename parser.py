import re
from docx import Document

CIRCLED_NUM = "①②③④⑤⑥⑦⑧⑨⑩"
CIRCLED_LETTER = "ⓐⓑⓒⓓⓔⓕⓖⓗⓘⓙⓚⓛⓜⓝⓞⓟ"

DIFFICULTY_MAP = {"상": "H", "중": "M", "하": "L"}

STEM_END_RE = re.compile(r"(고르시오\.?|것은[?？]?|것을[?？]?)\s*$")
DIFF_RE = re.compile(r"^【?\s*난이도\s*[:：]?\s*(상|중|하)\s*】?")
DIFF_BRACKET_RE = re.compile(r"^【\s*(상|중|하)\s*】")
PURE_NUM_MARKER_RE = re.compile(r"^\d+\.?\s*$")
ANSWER_HEADING_RE = re.compile(r"^\[?\s*정답\s*(및|/)?\s*해설\s*\]?\s*[:：]?$")


def parse_chapter_map(docx_path, level="H"):
    """FG_H_챕터.docx 형식(CHAPTER NN 제목 / CELL N 이름)을 파싱해서
    chapter/cell 레코드 목록과, (챕터제목, 셀이름) -> ids 매핑 딕셔너리를 반환한다."""
    doc = Document(docx_path)
    chapters = []
    cells = []
    lookup = {}  # (chapter_title_norm, cell_name_norm) -> (chapter_id, cell_id)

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
    """생성 정보/문서 제목에서 뽑은 챕터·셀 명칭을 매핑 딕셔너리에서 최대한 유사 매칭한다.
    chapter_title이 없으면(자유형식 문서) 셀 이름만으로 유일하게 매칭되는 항목을 찾는다."""
    norm_cell = _norm(cell_name)

    if chapter_title:
        key = (_norm(chapter_title), norm_cell)
        if key in lookup:
            return lookup[key]
        for (ct, cn), ids in lookup.items():
            if (_norm(chapter_title) in ct or ct in _norm(chapter_title)) and \
               (norm_cell in cn or cn in norm_cell):
                return ids

    # 챕터명이 없거나 위에서 못 찾은 경우: 셀 이름만으로 유일 매칭 시도
    candidates = [ids for (ct, cn), ids in lookup.items() if cn == norm_cell]
    if not candidates:
        candidates = [ids for (ct, cn), ids in lookup.items() if norm_cell and (norm_cell in cn or cn in norm_cell)]
    if len(candidates) == 1:
        return candidates[0]
    return None, None


def parse_question_doc(docx_path):
    """문제은행 docx 파일 하나를 파싱해서 {'header': {...}, 'questions': [...]} 반환.
    '생성 정보:' 헤더가 있는 정형 포맷과, 그렇지 않은 자유 포맷을 모두 지원한다."""
    doc = Document(docx_path)
    paragraphs = [p.text for p in doc.paragraphs]

    has_legacy_marker = any(
        re.match(r"^생성\s*정보\s*[:：]", p.strip()) for p in paragraphs if p.strip()
    )
    if has_legacy_marker:
        return _parse_legacy_format(paragraphs)
    return _parse_freeform_format(paragraphs)


# ---------------------------------------------------------------------------
# 정형 포맷: '생성 정보: 챕터 > 셀 > 설명' + '문제 N.' 블록 단위
# ---------------------------------------------------------------------------

def _parse_legacy_format(paragraphs):
    header = {"chapter_title": None, "cell_name": None, "sub_desc": None}
    questions = []
    cur_difficulty = None

    for text in paragraphs:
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

        m = DIFF_BRACKET_RE.match(text)
        if m:
            cur_difficulty = DIFFICULTY_MAP[m.group(1)]
            continue

        if re.match(r"^문제\s*\d+", text) or re.search(r"문제\s*\d+\.", text):
            q = _parse_legacy_question(text, cur_difficulty)
            if q:
                questions.append(q)

    return {"header": header, "questions": questions, "warnings": []}


def _strip_review_flag(text):
    """🚨 육안 검수 요망 플래그 블록을 제거하고 '문제 N.' 부터 시작하는 본문만 남긴다."""
    m = re.search(r"문제\s*\d+\.", text)
    if not m:
        return text
    return text[m.start():]


def _parse_legacy_question(raw_text, difficulty):
    text = _strip_review_flag(raw_text).strip()
    text = text.rstrip("-").strip()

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

    content_text_prompt, options_text = _split_stem_and_options(remainder)
    content_text_prompt = re.sub(r"^\(A\)\s*/\s*\(B\)\s*/\s*\(C\)\s*$", "", content_text_prompt, flags=re.M).strip()

    choices = _resolve_choices(options_text, content_text_prompt)
    content_answer = CIRCLED_NUM.index(answer_symbol) + 1 if answer_symbol else None

    return _make_question(difficulty, content_question, content_text_prompt or None,
                           choices, content_answer, explanation or None)


# ---------------------------------------------------------------------------
# 자유 포맷: '생성 정보:' 헤더 없이, 문항이 줄 단위로 이어지는 문서
# 각 문항의 시작은 '~것은?' / '~고르시오.' 로 끝나는 지시문 줄로 판별한다.
# ---------------------------------------------------------------------------

def _parse_freeform_format(paragraphs):
    lines = []
    for p in paragraphs:
        for sub in p.split("\n"):
            sub = sub.strip()
            if sub:
                lines.append(sub)

    if not lines:
        return {"header": {"chapter_title": None, "cell_name": None, "sub_desc": None}, "questions": [], "warnings": []}

    header = {"chapter_title": None, "cell_name": lines[0], "sub_desc": None}
    body_lines = lines[1:]

    blocks = []
    cur_difficulty = None
    current_lines = []

    def flush():
        if current_lines:
            blocks.append((cur_difficulty, list(current_lines)))
            current_lines.clear()

    for raw_line in body_lines:
        m = DIFF_RE.match(raw_line)
        if m:
            flush()
            cur_difficulty = DIFFICULTY_MAP[m.group(1)]
            continue
        if PURE_NUM_MARKER_RE.match(raw_line):
            continue
        if ANSWER_HEADING_RE.match(raw_line):
            continue

        line = re.sub(r"^\d+\.\s*", "", raw_line)
        if STEM_END_RE.search(line) and current_lines:
            flush()
        current_lines.append(line)
    flush()

    questions = []
    warnings = []
    for difficulty, blines in blocks:
        q = _parse_freeform_block(blines, difficulty)
        if q:
            questions.append(q)
        else:
            preview = " ".join(blines)[:40]
            warnings.append(f"정답 표기를 찾을 수 없어 제외된 문항: \"{preview}...\"")

    return {"header": header, "questions": questions, "warnings": warnings}


def _parse_freeform_block(blines, difficulty):
    # (A)/(B)/(C) 라벨만 있는 줄(예: "(A)                          (B)")은 노이즈이므로 제거
    label_only_re = re.compile(r"^\(A\)\s*(\(B\)\s*)?(\(C\)\s*)?$")
    blines = [ln for ln in blines if not label_only_re.match(ln.strip())]

    text = "\n".join(blines).strip()

    m = re.search(r"정답\s*[:：]\s*\n?\s*([①②③④⑤])", text)
    if not m:
        return None
    stem_and_options = text[: m.start()].strip()
    after = text[m.end():]
    answer_symbol = m.group(1)

    me = re.search(r"해설\s*[:：]\s*\n?", after)
    if me:
        explanation = after[me.end():].strip()
        explanation = re.sub(r"^\[정답\s*해설\]\s*[:：]\s*", "", explanation)
    else:
        explanation = after.strip()
    explanation = explanation.strip("- \n")

    content_question, options_text = _split_stem_and_options(stem_and_options)

    choices = _resolve_choices(options_text, None)
    content_answer = CIRCLED_NUM.index(answer_symbol) + 1

    return _make_question(difficulty, content_question, None, choices, content_answer, explanation or None)


# ---------------------------------------------------------------------------
# 공통 헬퍼
# ---------------------------------------------------------------------------

def _split_stem_and_options(text):
    """텍스트에서 첫 원문자(①~⑤)가 나오는 지점을 기준으로 (보기/지문, 보기이후) 를 분리."""
    first_idx = None
    for ch in CIRCLED_NUM:
        idx = text.find(ch)
        if idx != -1 and (first_idx is None or idx < first_idx):
            first_idx = idx
    if first_idx is None:
        return text.strip(), ""
    return text[:first_idx].strip(), text[first_idx:]


def _resolve_choices(options_text, passage_text):
    choices = _split_circled(options_text, CIRCLED_NUM)

    letter_map = {}
    if passage_text:
        for line in passage_text.split("\n"):
            line = line.strip()
            if line and line[0] in CIRCLED_LETTER:
                letter_map[line[0]] = line[1:].strip()

    resolved = []
    for c in choices:
        c = c.strip()
        if len(c) == 1 and c in CIRCLED_LETTER and c in letter_map:
            resolved.append(letter_map[c])
        else:
            resolved.append(c)
    while len(resolved) < 5:
        resolved.append(None)
    return resolved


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


def _make_question(difficulty, content_question, content_text_prompt, choices, content_answer, explanation):
    return {
        "difficulty": difficulty,
        "question_type": "multiple_choice",
        "content_question": content_question,
        "content_text_prompt": content_text_prompt,
        "content_choice_1": choices[0],
        "content_choice_2": choices[1],
        "content_choice_3": choices[2],
        "content_choice_4": choices[3],
        "content_choice_5": choices[4],
        "content_answer": content_answer,
        "explanation": explanation,
    }
