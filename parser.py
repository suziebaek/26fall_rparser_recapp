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

# 해설 본문 앞에 붙는 라벨성 문구를 제거하기 위한 패턴.
# 예: '정답 해설:', '[정답 해설]:', '[해설]', '정답 해설 (③번이 틀린 이유):', 'ⓑ 해설:', '①번이 틀린 이유:'
# 줄 맨 앞에서 '(선택지 표시) + (해설 또는 이유 계열 단어) + 대괄호/콜론'으로 끝나는 부분만 라벨로 보고 제거하며,
# 그 뒤에 바로 이어지는 실제 설명 본문은 그대로 남긴다.
_EXPLANATION_LABEL_PREFIX_RE = re.compile(
    r"(?m)^[ \t]*(?:[ⓐ-ⓩ①-⑩]|\d+\s*번)?[ \t]*"
    r"(?:"
    r"\[\s*(?:정답\s*)?(?:및\s*)?해설\s*(?:\([^)]{0,40}\))?\s*\]"                                  # [해설] / [정답 해설] / [정답 및 해설(...)]
    r"|(?:정답\s*)?(?:및\s*)?해설\s*(?:\([^)]{0,40}\))?\s*[:：]"                                     # 해설: / 정답 해설(...): 
    r"|(?:문장|선택지|보기)?\s*(?:이|가)?\s*(?:틀린|잘못된|올바르지\s*않은)\s*이유\s*(?:\([^)]{0,40}\))?\s*[:：]"  # N번이 틀린 이유:
    r")[ \t]*[:：]?[ \t]*"
)


def _strip_stray_brackets(text):
    """'[정답: X] [해설: ...]' 처럼 정답/해설이 대괄호로 감싸져 있던 흔적으로 남는,
    짝이 맞지 않는 대괄호 찌꺼기를 앞/뒤에서 제거한다."""
    text = re.sub(r"^[\s\]]+", "", text)
    while text.endswith("]") and text.count("[") < text.count("]"):
        text = text[:-1].rstrip()
    return text


def _clean_explanation(after_answer_text):
    """정답 기호 뒤에 오는 텍스트에서 '해설:' 라벨을 찾아 그 뒤 본문만 취하고,
    본문 안에 남아있는 '[해설]' / '정답 해설(...):' / 'N번이 틀린 이유:' 같은 라벨 문구,
    그리고 대괄호 표기의 잔여 찌꺼기도 제거한다."""
    text = _strip_stray_brackets(after_answer_text)

    me = re.search(r"해설\s*[:：\]]\s*\n?", text)
    explanation = text[me.end():].strip() if me else text.strip()

    explanation = _EXPLANATION_LABEL_PREFIX_RE.sub("", explanation)
    explanation = _strip_stray_brackets(explanation)
    explanation = explanation.strip().strip("-").strip()
    return explanation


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


# 로마숫자 유니코드(Ⅰ Ⅱ Ⅲ ... / ⅰ ⅱ ⅲ ...)를 일반 알파벳(I II III ...)으로 통일해서 비교한다.
# chapter_def.docx는 로마숫자 유니코드로, 실제 문제 문서는 일반 알파벳 I/II/III로 적혀 있는 경우가 많아
# 이 변환 없이는 사람 눈에 같은 이름이라도 매칭에 실패한다.
_ROMAN_NUMERAL_MAP = {
    "Ⅰ": "I", "Ⅱ": "II", "Ⅲ": "III", "Ⅳ": "IV", "Ⅴ": "V",
    "Ⅵ": "VI", "Ⅶ": "VII", "Ⅷ": "VIII", "Ⅸ": "IX", "Ⅹ": "X",
    "ⅰ": "I", "ⅱ": "II", "ⅲ": "III", "ⅳ": "IV", "ⅴ": "V",
    "ⅵ": "VI", "ⅶ": "VII", "ⅷ": "VIII", "ⅸ": "IX", "ⅹ": "X",
}


def _norm(s):
    if not s:
        return ""
    for roman, latin in _ROMAN_NUMERAL_MAP.items():
        s = s.replace(roman, latin)
    s = re.sub(r"\s+", "", s)
    return s.lower()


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


FILENAME_CH_CELL_RE = re.compile(r"[Cc][Hh]\s*(\d+)\s*[Cc]\s*(\d+)")


def match_cell_id_from_filename(filename, level, valid_cell_ids):
    """문서 첫 줄에 셀 이름이 없는 등 이름 기반 매칭이 실패했을 때 쓰는 보조 매칭.
    'Ch1C3_타동사_II_H.docx' 처럼 파일명에 챕터/셀 번호가 박혀 있는 경우 이를 읽어
    chapter_id/cell_id를 직접 구성하고, chapter_def에 실제로 존재하는 id인지 검증한다."""
    m = FILENAME_CH_CELL_RE.search(filename or "")
    if not m:
        return None, None
    chapter_no = int(m.group(1))
    cell_order = int(m.group(2))
    chapter_id = f"GR-{level}-CH{chapter_no:02d}"
    cell_id = f"{chapter_id}-C{cell_order}"
    if cell_id in valid_cell_ids:
        return chapter_id, cell_id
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
        explanation = _clean_explanation(after_answer)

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
#
# 문항 경계는 두 가지 신호로 판단한다:
#   1) 이미 '정답'까지 다 나온 블록 뒤에 빈 줄이 나오면 그 지점에서 끊는다.
#      (지시문↔지문 사이, 지문↔보기 사이의 빈 줄은 아직 '정답'이 안 나왔으므로 끊지 않는다)
#   2) 정답까지 다 나온 상태에서 "N." 로 시작하는 새 번호가 나오면 (빈 줄이 없어도) 끊는다.
# 예전에는 '~것은?' / '~고르시오.' 로 끝나는 줄만 새 문항 시작으로 인식했는데,
# '~몇 개인가?' / '~문장은?' 처럼 다른 어미로 끝나는 지시문은 놓쳐서 두 문항이 하나로
# 합쳐지고, 그 결과 뒤 문항의 정답/해설이 앞 문항 설명에 파묻혀 통째로 유실되는 문제가 있었다.
# ---------------------------------------------------------------------------

ANSWER_MARK_RE = re.compile(r"정답")
NEW_NUMBERED_STEM_RE = re.compile(r"^\d+\.\s*\S")


def _parse_freeform_format(paragraphs):
    raw_lines = []
    for p in paragraphs:
        for sub in p.split("\n"):
            raw_lines.append(sub.strip())

    # 맨 앞의 빈 줄은 제거하고, 첫 실제 줄을 셀 이름(header)로 사용한다.
    while raw_lines and not raw_lines[0]:
        raw_lines.pop(0)

    if not raw_lines:
        return {"header": {"chapter_title": None, "cell_name": None, "sub_desc": None}, "questions": [], "warnings": []}

    first_line = raw_lines[0]
    looks_like_cell_name = not (
        DIFF_RE.match(first_line)
        or NEW_NUMBERED_STEM_RE.match(first_line)
        or PURE_NUM_MARKER_RE.match(first_line)
    )
    if looks_like_cell_name:
        header = {"chapter_title": None, "cell_name": first_line, "sub_desc": None}
        body_lines = raw_lines[1:]
    else:
        # 첫 줄이 셀 이름이 아니라 난이도/문제 번호로 곧장 시작하는 문서.
        # 셀 이름으로 잘못 소비하지 않고(그러면 난이도 마커까지 유실된다) 그대로 본문으로 취급한다.
        header = {"chapter_title": None, "cell_name": None, "sub_desc": None}
        body_lines = raw_lines

    blocks = []
    cur_difficulty = None
    current_lines = []
    seen_answer = False

    def flush():
        nonlocal seen_answer
        if current_lines:
            blocks.append((cur_difficulty, list(current_lines)))
            current_lines.clear()
        seen_answer = False

    for raw_line in body_lines:
        if not raw_line:
            # 정답까지 다 나온 뒤의 빈 줄만 문항 경계로 취급한다.
            if seen_answer:
                flush()
            continue

        m = DIFF_RE.match(raw_line)
        if m:
            flush()
            cur_difficulty = DIFFICULTY_MAP[m.group(1)]
            continue
        if PURE_NUM_MARKER_RE.match(raw_line):
            continue
        if ANSWER_HEADING_RE.match(raw_line):
            continue

        # 정답까지 다 나온 상태에서 새 번호("N.")가 시작되면 빈 줄이 없어도 문항 경계로 취급한다.
        if seen_answer and current_lines and NEW_NUMBERED_STEM_RE.match(raw_line):
            flush()

        line = re.sub(r"^\d+\.\s*", "", raw_line)

        # 안전장치: 정답까지 나온 상태에서 옛 방식대로 지시문 종결 어미를 만나도 경계로 취급한다.
        if seen_answer and current_lines and STEM_END_RE.search(line):
            flush()

        current_lines.append(line)
        if ANSWER_MARK_RE.search(raw_line):
            seen_answer = True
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

    explanation = _clean_explanation(after)

    # 첫 줄은 지시문(content_question), 그 다음 줄부터 첫 원문자(①②③...) 직전까지는
    # 지문/본문(content_text_prompt)이다. 지금까지는 이 둘을 나누지 않고 통째로
    # content_question에 넣고 있어서 content_text_prompt가 항상 비어 있었다.
    stem_lines = stem_and_options.split("\n")
    content_question = stem_lines[0].strip()
    remainder = "\n".join(stem_lines[1:]).strip()

    # 지문 없이 지시문 줄 자체에 보기(①②③...)까지 이어 붙어 있는 경우를 보정한다.
    q_before, q_options = _split_stem_and_options(content_question)
    if q_options:
        content_question = q_before
        remainder = (q_options + ("\n" + remainder if remainder else "")).strip()

    content_text_prompt, options_text = _split_stem_and_options(remainder)

    choices = _resolve_choices(options_text, content_text_prompt)
    content_answer = CIRCLED_NUM.index(answer_symbol) + 1

    return _make_question(difficulty, content_question, content_text_prompt or None,
                           choices, content_answer, explanation or None)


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
