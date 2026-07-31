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


# ---------------------------------------------------------------------------
# 굵게/기울임/밑줄 서식 보존
#
# docx 런(run) 단위의 서식을, 파싱 파이프라인 내내 안전하게 통과할 수 있는
# 제어문자 마커로 감싸서 일반 문자열 안에 함께 실어 나른다. 이렇게 하면 기존의
# 모든 정규식 기반 파싱(문항 경계 판별, 정답/해설 위치 찾기 등)은 "서식이 제거된
# 클린 텍스트" 기준으로 100% 그대로 동작시키고, 최종적으로 필드 값을 뽑아낼 때만
# 같은 위치에 대응하는 "서식 포함 텍스트"를 함께 복원한다.
# ---------------------------------------------------------------------------

BOLD_START, BOLD_END = "\x02", "\x03"
ITALIC_START, ITALIC_END = "\x04", "\x05"
UNDERLINE_START, UNDERLINE_END = "\x06", "\x07"

_MARK_CHARS = {BOLD_START, BOLD_END, ITALIC_START, ITALIC_END, UNDERLINE_START, UNDERLINE_END}
_START_MARKS = {BOLD_START, ITALIC_START, UNDERLINE_START}
_END_MARKS = {BOLD_END, ITALIC_END, UNDERLINE_END}
_MARK_PAIR = {BOLD_END: BOLD_START, ITALIC_END: ITALIC_START, UNDERLINE_END: UNDERLINE_START}


def _strip_marks(text):
    if not text:
        return text
    return "".join(ch for ch in text if ch not in _MARK_CHARS)


def _mark_balanced(s):
    stack = []
    for ch in s:
        if ch in _START_MARKS:
            stack.append(ch)
        elif ch in _END_MARKS:
            if not stack or stack[-1] != _MARK_PAIR[ch]:
                return False
            stack.pop()
    return not stack


def _run_marked_text(run):
    text = run.text
    if not text:
        return ""
    s = text
    if run.underline not in (None, False):
        s = UNDERLINE_START + s + UNDERLINE_END
    if run.italic:
        s = ITALIC_START + s + ITALIC_END
    if run.bold:
        s = BOLD_START + s + BOLD_END
    return s


def _paragraph_marked_text(paragraph):
    """단락 텍스트를 굵게/기울임/밑줄 서식 마커가 포함된 형태로 반환한다.
    런 구성이 paragraph.text와 어긋나는 특수한 경우(하이퍼링크 등)에는
    안전하게 서식 없는 원본 텍스트로 대체한다."""
    parts = [_run_marked_text(r) for r in paragraph.runs]
    marked = "".join(parts)
    plain_from_runs = "".join(r.text for r in paragraph.runs)
    if plain_from_runs != paragraph.text:
        return paragraph.text
    return marked


def _split_marked_paragraph_lines(marked_text):
    """단락의 마킹된 텍스트를 '\\n' 기준 줄 단위 (clean, marked) 쌍 리스트로 나눈다.
    혹시 줄바꿈이 서식 런 내부를 가로질러 마커 짝이 깨지면 그 줄만 서식 없이 처리한다."""
    result = []
    for sub in marked_text.split("\n"):
        sub = sub.strip()
        if _mark_balanced(sub):
            result.append((_strip_marks(sub), sub))
        else:
            clean_sub = _strip_marks(sub)
            result.append((clean_sub, clean_sub))
    return result


def _build_index_map(clean_lines, marked_lines):
    """전체 clean 텍스트("\\n".join(clean_lines))의 각 글자 인덱스가
    전체 marked 텍스트("\\n".join(marked_lines))에서 몇 번째 위치인지 매핑한다."""
    idx_map = []
    marked_offset = 0
    n = len(clean_lines)
    for li in range(n):
        cl = clean_lines[li]
        ml = marked_lines[li]
        mi = 0
        for _ in cl:
            while mi < len(ml) and ml[mi] in _MARK_CHARS:
                mi += 1
            idx_map.append(marked_offset + mi)
            mi += 1
        marked_offset += len(ml)
        if li != n - 1:
            idx_map.append(marked_offset)  # '\n' 구분자 위치
            marked_offset += 1
    idx_map.append(marked_offset)
    return idx_map


class _DualText:
    """'서식 제거된 클린 텍스트'와 '서식 마커 포함 텍스트'를 함께 들고 다니며,
    클린 텍스트 기준의 (start, end) 구간을 서식 포함 텍스트로 복원해주는 헬퍼."""

    def __init__(self, clean_lines, marked_lines):
        self.clean = "\n".join(clean_lines)
        self.marked = "\n".join(marked_lines)
        self._map = _build_index_map(clean_lines, marked_lines)

    def marked_slice(self, start, end):
        n = len(self.clean)
        start = max(0, min(start, n))
        end = max(0, min(end, n))
        if start >= end:
            return ""
        m_start = self._map[start]
        m_end = self._map[end]
        # 구간 시작 직전에 열려있는 서식 시작 마커가 있으면 포함시킨다.
        while m_start > 0 and self.marked[m_start - 1] in _START_MARKS:
            m_start -= 1
        raw = self.marked[m_start:m_end]
        if _mark_balanced(raw):
            return raw
        # 구간 경계가 서식 런 중간을 가로질러 마커 짝이 깨지는 드문 경우엔
        # 안전하게 서식 없는 텍스트로 대체한다.
        return self.clean[start:end]


def _range_strip(full, start, end):
    seg = full[start:end]
    l = len(seg) - len(seg.lstrip())
    r = len(seg) - len(seg.rstrip())
    return start + l, end - r


def _find_first_circled_offset(text):
    first_idx = None
    for ch in CIRCLED_NUM:
        idx = text.find(ch)
        if idx != -1 and (first_idx is None or idx < first_idx):
            first_idx = idx
    return first_idx


def _range_split_stem_and_options(full, start, end):
    """(start,end) 구간에서 첫 원문자(①~⑤) 앞/뒤 구간을 (before_range, after_range)로 반환."""
    seg = full[start:end]
    idx = _find_first_circled_offset(seg)
    if idx is None:
        return _range_strip(full, start, end), (end, end)
    split_pos = start + idx
    return _range_strip(full, start, split_pos), (split_pos, end)


def _range_split_circled(full, start, end, markers):
    text = full[start:end]
    positions = [i for i, ch in enumerate(text) if ch in markers]
    if not positions:
        return []
    bounds = positions + [len(text)]
    pieces = []
    for i in range(len(positions)):
        seg_start = bounds[i] + 1  # 마커 문자 자신은 제외
        seg_end = bounds[i + 1]
        seg_text = text[seg_start:seg_end]
        l = len(seg_text) - len(seg_text.lstrip())
        r = len(seg_text) - len(seg_text.rstrip())
        s2, e2 = seg_start + l, seg_end - r
        if s2 < e2:
            pieces.append((start + s2, start + e2))
    return pieces


def _dual_resolve_choices(dual, options_range, passage_range):
    full = dual.clean
    choice_ranges = _range_split_circled(full, options_range[0], options_range[1], CIRCLED_NUM)

    letter_map = {}
    p_start, p_end = passage_range
    if p_end > p_start:
        passage_text = full[p_start:p_end]
        offset = 0
        for line in passage_text.split("\n"):
            stripped = line.strip()
            if stripped and stripped[0] in CIRCLED_LETTER:
                lead = len(line) - len(line.lstrip())
                seg_start = p_start + offset + lead + 1  # 원문자 1글자 제외
                seg_end = p_start + offset + len(line.rstrip())
                if seg_start < seg_end:
                    letter_map[stripped[0]] = (seg_start, seg_end)
            offset += len(line) + 1

    resolved = []
    for (cs, ce) in choice_ranges:
        clean_val = full[cs:ce].replace("\u3000", " ")
        if len(clean_val) == 1 and clean_val in CIRCLED_LETTER and clean_val in letter_map:
            ls, le = letter_map[clean_val]
            clean_final = full[ls:le].replace("\u3000", " ")
            marked_final = dual.marked_slice(ls, le).replace("\u3000", " ")
        else:
            clean_final = clean_val
            marked_final = dual.marked_slice(cs, ce).replace("\u3000", " ")
        resolved.append(marked_final or clean_final or None)
    while len(resolved) < 5:
        resolved.append(None)
    return resolved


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
    '생성 정보:' 헤더가 있는 정형 포맷과, 그렇지 않은 자유 포맷을 모두 지원한다.
    문항 텍스트(지시문/지문/보기)는 원본의 굵게·기울임·밑줄 서식을 보존해서 담는다."""
    doc = Document(docx_path)
    para_marked = [_paragraph_marked_text(p) for p in doc.paragraphs]
    paragraphs_clean = [_strip_marks(t) for t in para_marked]

    has_legacy_marker = any(
        re.match(r"^생성\s*정보\s*[:：]", p.strip()) for p in paragraphs_clean if p.strip()
    )
    if has_legacy_marker:
        return _parse_legacy_format(para_marked)
    return _parse_freeform_format(para_marked)


# ---------------------------------------------------------------------------
# 정형 포맷: '생성 정보: 챕터 > 셀 > 설명' + '문제 N.' 블록 단위
# ---------------------------------------------------------------------------

def _parse_legacy_format(para_marked):
    header = {"chapter_title": None, "cell_name": None, "sub_desc": None}
    questions = []
    cur_difficulty = None

    for marked in para_marked:
        text = _strip_marks(marked)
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
            q = _parse_legacy_question(text, marked, cur_difficulty)
            if q:
                questions.append(q)

    return {"header": header, "questions": questions, "warnings": []}


def _parse_legacy_question(raw_text, raw_marked, difficulty):
    dual = _DualText([raw_text], [raw_marked])
    full = dual.clean

    m0 = re.search(r"문제\s*\d+\.", full)
    scan_start = m0.start() if m0 else 0

    text_start, text_end = _range_strip(full, scan_start, len(full))
    seg = full[text_start:text_end].rstrip("-").rstrip()
    text_end = text_start + len(seg)

    m = re.match(r"^문제\s*\d+\.\s*\n?", full[text_start:text_end])
    if not m:
        return None
    body_start = text_start + m.end()
    body_end = text_end

    m2 = re.search(r"정답\s*[:：]\s*\n?\s*([①②③④⑤])", full[body_start:body_end])
    if m2:
        answer_symbol = m2.group(1)
        qc_start, qc_end = _range_strip(full, body_start, body_start + m2.start())
        explanation = _clean_explanation(full[body_start + m2.end():body_end])
    else:
        answer_symbol = None
        qc_start, qc_end = body_start, body_end
        explanation = ""

    qc_text = full[qc_start:qc_end]
    dn = qc_text.find("\n\n")
    if dn == -1:
        cq_start, cq_end = qc_start, qc_end
        rem_start, rem_end = qc_end, qc_end
    else:
        cq_start, cq_end = qc_start, qc_start + dn
        rem_start, rem_end = qc_start + dn + 2, qc_end
    cq_start, cq_end = _range_strip(full, cq_start, cq_end)
    rem_start, rem_end = _range_strip(full, rem_start, rem_end)

    content_text_prompt_range, options_range = _range_split_stem_and_options(full, rem_start, rem_end)

    ct_clean = re.sub(
        r"^\(A\)\s*/\s*\(B\)\s*/\s*\(C\)\s*$", "",
        full[content_text_prompt_range[0]:content_text_prompt_range[1]], flags=re.M
    ).strip()
    ct_marked = re.sub(
        r"^\(A\)\s*/\s*\(B\)\s*/\s*\(C\)\s*$", "",
        dual.marked_slice(*content_text_prompt_range), flags=re.M
    ).strip()
    if not _mark_balanced(ct_marked):
        ct_marked = ct_clean

    content_question = dual.marked_slice(cq_start, cq_end)
    choices = _dual_resolve_choices(dual, options_range, content_text_prompt_range)
    content_answer = CIRCLED_NUM.index(answer_symbol) + 1 if answer_symbol else None

    return _make_question(difficulty, content_question, ct_marked or None,
                           choices, content_answer, explanation or None)


# ---------------------------------------------------------------------------
# 자유 포맷: '생성 정보:' 헤더 없이, 문항이 줄 단위로 이어지는 문서
#
# 문항 경계는 두 가지 신호로 판단한다:
#   1) 이미 '정답'까지 다 나온 블록 뒤에 빈 줄이 나오면 그 지점에서 끊는다.
#      (지시문↔지문 사이, 지문↔보기 사이의 빈 줄은 아직 '정답'이 안 나왔으므로 끊지 않는다)
#   2) 정답까지 다 나온 상태에서 "N." 로 시작하는 새 번호가 나오면 (빈 줄이 없어도) 끊는다.
# ---------------------------------------------------------------------------

ANSWER_MARK_RE = re.compile(r"정답")
NEW_NUMBERED_STEM_RE = re.compile(r"^\d+\.\s*\S")

# 새 문항이 시작되는 줄은 대부분 이런 말로 열린다. 번호도 없고 '것은/것을/고르시오'로
# 끝나지도 않는(예: '~문장은?') 지시문의 경계를 빈 줄 너머로 미리 내다볼 때 쓰는 보조 신호.
_LIKELY_NEW_QUESTION_START_RE = re.compile(r"^(다음|밑줄|주어진|위)\b")


def _looks_like_new_question(line):
    return bool(
        DIFF_RE.match(line)
        or NEW_NUMBERED_STEM_RE.match(line)
        or STEM_END_RE.search(line)
        or _LIKELY_NEW_QUESTION_START_RE.match(line)
    )


def _strip_marker_prefix_chars(marked_line, clean_prefix_len):
    """marked_line에서, 클린 텍스트 기준 앞의 clean_prefix_len글자(예: '1. ' 번호 접두)를
    서식 마커를 다치지 않게 제거한다."""
    clean_line = _strip_marks(marked_line)
    d = _DualText([clean_line], [marked_line])
    return d.marked_slice(clean_prefix_len, len(clean_line))


def _parse_freeform_format(para_marked):
    raw_pairs = []  # (clean_line, marked_line)
    for p in para_marked:
        raw_pairs.extend(_split_marked_paragraph_lines(p))

    while raw_pairs and not raw_pairs[0][0]:
        raw_pairs.pop(0)

    if not raw_pairs:
        return {"header": {"chapter_title": None, "cell_name": None, "sub_desc": None}, "questions": [], "warnings": []}

    first_line = raw_pairs[0][0]
    looks_like_cell_name = not (
        DIFF_RE.match(first_line)
        or NEW_NUMBERED_STEM_RE.match(first_line)
        or PURE_NUM_MARKER_RE.match(first_line)
    )
    if looks_like_cell_name:
        header = {"chapter_title": None, "cell_name": first_line, "sub_desc": None}
        body_pairs = raw_pairs[1:]
    else:
        # 첫 줄이 셀 이름이 아니라 난이도/문제 번호로 곧장 시작하는 문서.
        # 셀 이름으로 잘못 소비하지 않고(그러면 난이도 마커까지 유실된다) 그대로 본문으로 취급한다.
        header = {"chapter_title": None, "cell_name": None, "sub_desc": None}
        body_pairs = raw_pairs

    blocks = []
    cur_difficulty = None
    current_pairs = []
    seen_answer = False

    def flush():
        nonlocal seen_answer
        if current_pairs:
            blocks.append((cur_difficulty, list(current_pairs)))
            current_pairs.clear()
        seen_answer = False

    n = len(body_pairs)
    i = 0
    while i < n:
        raw_line, marked_line = body_pairs[i]

        if not raw_line:
            # 정답까지 다 나온 뒤의 빈 줄은, 그 너머의 다음 실제 내용이 '새 문항처럼
            # 보일 때만' 문항 경계로 취급한다. 해설이 여러 문단(빈 줄로 구분)에 걸쳐
            # 이어지는 문서에서 중간에 잘리지 않도록 하기 위함이다.
            if seen_answer and current_pairs:
                j = i
                while j < n and not body_pairs[j][0]:
                    j += 1
                if j < n and _looks_like_new_question(body_pairs[j][0]):
                    flush()
            i += 1
            continue

        m = DIFF_RE.match(raw_line)
        if m:
            flush()
            cur_difficulty = DIFFICULTY_MAP[m.group(1)]
            i += 1
            continue
        if PURE_NUM_MARKER_RE.match(raw_line):
            i += 1
            continue
        if ANSWER_HEADING_RE.match(raw_line):
            i += 1
            continue

        # 정답까지 다 나온 상태에서 새 번호("N.")가 시작되면 빈 줄이 없어도 문항 경계로 취급한다.
        if seen_answer and current_pairs and NEW_NUMBERED_STEM_RE.match(raw_line):
            flush()

        num_m = re.match(r"^\d+\.\s*", raw_line)
        if num_m:
            clean_line = raw_line[num_m.end():]
            marked_line = _strip_marker_prefix_chars(marked_line, num_m.end())
        else:
            clean_line = raw_line

        # 안전장치: 정답까지 나온 상태에서 지시문 종결 어미(또는 새 문항 시작 어구)를
        # 만나면(빈 줄이 없어도) 경계로 취급한다.
        if seen_answer and current_pairs and _looks_like_new_question(clean_line):
            flush()

        current_pairs.append((clean_line, marked_line))
        if ANSWER_MARK_RE.search(raw_line):
            seen_answer = True
        i += 1
    flush()

    questions = []
    warnings = []
    for difficulty, pairs in blocks:
        q = _parse_freeform_block(pairs, difficulty)
        if q:
            questions.append(q)
        else:
            preview = " ".join(c for c, _ in pairs)[:40]
            warnings.append(f"정답 표기를 찾을 수 없어 제외된 문항: \"{preview}...\"")

    return {"header": header, "questions": questions, "warnings": warnings}


def _parse_freeform_block(blines, difficulty):
    # (A)/(B)/(C) 라벨만 있는 줄(예: "(A)                          (B)")은 노이즈이므로 제거
    label_only_re = re.compile(r"^\(A\)\s*(\(B\)\s*)?(\(C\)\s*)?$")
    blines = [(c, m) for c, m in blines if not label_only_re.match(c.strip())]
    if not blines:
        return None

    clean_lines = [c for c, _ in blines]
    marked_lines = [m for _, m in blines]
    dual = _DualText(clean_lines, marked_lines)
    full = dual.clean

    m = re.search(r"정답\s*[:：]\s*\n?\s*([①②③④⑤])", full)
    if not m:
        return None
    stem_start, stem_end = _range_strip(full, 0, m.start())
    answer_symbol = m.group(1)

    explanation = _clean_explanation(full[m.end():])

    # 첫 줄은 지시문(content_question), 그 다음 줄부터 첫 원문자(①②③...) 직전까지는
    # 지문/본문(content_text_prompt)이다.
    stem_text = full[stem_start:stem_end]
    nl = stem_text.find("\n")
    if nl == -1:
        cq_raw_start, cq_raw_end = stem_start, stem_end
        rem_raw_start, rem_raw_end = stem_end, stem_end
    else:
        cq_raw_start, cq_raw_end = stem_start, stem_start + nl
        rem_raw_start, rem_raw_end = stem_start + nl + 1, stem_end

    cq_start, cq_end = _range_strip(full, cq_raw_start, cq_raw_end)

    # 지문 없이 지시문 줄 자체에 보기(①②③...)까지 이어 붙어 있는 경우를 보정한다.
    cq_text = full[cq_start:cq_end]
    q_idx = _find_first_circled_offset(cq_text)
    if q_idx is not None:
        split_pos = cq_start + q_idx
        cq_start, cq_end = _range_strip(full, cq_start, split_pos)
        content_source_start, content_source_end = split_pos, rem_raw_end
    else:
        content_source_start, content_source_end = _range_strip(full, rem_raw_start, rem_raw_end)

    content_text_prompt_range, options_range = _range_split_stem_and_options(
        full, content_source_start, content_source_end
    )

    content_question = dual.marked_slice(cq_start, cq_end)
    content_text_prompt = dual.marked_slice(*content_text_prompt_range)
    choices = _dual_resolve_choices(dual, options_range, content_text_prompt_range)
    content_answer = CIRCLED_NUM.index(answer_symbol) + 1

    return _make_question(difficulty, content_question, content_text_prompt or None,
                           choices, content_answer, explanation or None)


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
