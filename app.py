import io
import os
import tempfile

import pandas as pd
import streamlit as st

from parser import parse_chapter_map, parse_question_doc, match_cell_id
from xlsx_builder import build_workbook, WRAP_UP_COLUMNS

st.set_page_config(page_title="p-Learning 콘텐츠 적재 변환기", layout="wide")

st.title("📚 워드 문제 → 엑셀(wrap_up_item) 변환기")
st.caption("문제은행 워드 문서를 p-Learning 엑셀 적재 양식(wrap_up_item)에 맞게 자동 변환합니다.")

with st.sidebar:
    st.header("1. 기준 파일 업로드")
    template_file = st.file_uploader("엑셀 템플릿 (_v2__content_sample.xlsx 형식)", type=["xlsx"])
    chapter_file = st.file_uploader("챕터/셀 정의 문서 (FG_H_챕터.docx 형식)", type=["docx"])
    level = st.selectbox("이 챕터문서의 level", ["H", "E"], index=0)

    st.header("2. 문제 문서 업로드")
    question_files = st.file_uploader(
        "문제은행 워드 문서 (여러 개 선택 가능)", type=["docx"], accept_multiple_files=True
    )

    st.header("3. 기본값")
    default_level_scope = st.selectbox("level_scope 기본값", ["H", "E", "HE"], index=0)

    run = st.button("🔄 변환 실행", type="primary", use_container_width=True)

if "result" not in st.session_state:
    st.session_state.result = None

if run:
    if not template_file or not chapter_file or not question_files:
        st.error("엑셀 템플릿, 챕터 정의 문서, 문제 문서를 모두 업로드해 주세요.")
    else:
        with tempfile.TemporaryDirectory() as tmp:
            chapter_path = os.path.join(tmp, "chapter.docx")
            with open(chapter_path, "wb") as f:
                f.write(chapter_file.getbuffer())

            chapters, cells, lookup = parse_chapter_map(chapter_path, level=level)
            cell_level_map = {c["cell_id"]: c["level"] for c in cells}

            wrap_up_rows = []
            unmatched = []

            for qf in question_files:
                qpath = os.path.join(tmp, qf.name)
                with open(qpath, "wb") as f:
                    f.write(qf.getbuffer())

                parsed = parse_question_doc(qpath)
                header = parsed["header"]
                chapter_id, cell_id = match_cell_id(
                    header.get("chapter_title"), header.get("cell_name"), lookup
                )

                if not cell_id:
                    unmatched.append({
                        "파일명": qf.name,
                        "챕터(문서상)": header.get("chapter_title"),
                        "셀(문서상)": header.get("cell_name"),
                    })

                for q in parsed["questions"]:
                    row = {col: None for col in WRAP_UP_COLUMNS}
                    row.update({
                        "cell_id": cell_id,
                        "difficulty": q.get("difficulty"),
                        "level_scope": default_level_scope,
                        "question_type": q.get("question_type"),
                        "content_question": q.get("content_question"),
                        "content_choice_1": q.get("content_choice_1"),
                        "content_choice_2": q.get("content_choice_2"),
                        "content_choice_3": q.get("content_choice_3"),
                        "content_choice_4": q.get("content_choice_4"),
                        "content_choice_5": q.get("content_choice_5"),
                        "content_answer": q.get("content_answer"),
                        "content_text_prompt": q.get("content_text_prompt"),
                        "explanation": q.get("explanation"),
                    })
                    row["_source_file"] = qf.name
                    wrap_up_rows.append(row)

            template_path = os.path.join(tmp, "template.xlsx")
            with open(template_path, "wb") as f:
                f.write(template_file.getbuffer())

            output_path = os.path.join(tmp, "output.xlsx")
            build_workbook(
                template_path, chapters, cells,
                [{k: v for k, v in r.items() if k != "_source_file"} for r in wrap_up_rows],
                output_path,
            )
            with open(output_path, "rb") as f:
                output_bytes = f.read()

        st.session_state.result = {
            "chapters": chapters,
            "cells": cells,
            "wrap_up_rows": wrap_up_rows,
            "unmatched": unmatched,
            "output_bytes": output_bytes,
        }

result = st.session_state.result
if result:
    st.success(
        f"챕터 {len(result['chapters'])}개 · 셀 {len(result['cells'])}개 · "
        f"문제 {len(result['wrap_up_rows'])}개 변환 완료"
    )

    if result["unmatched"]:
        st.warning("⚠️ cell_id 매칭에 실패한 문서가 있습니다. 챕터/셀 이름 표기를 확인해 주세요.")
        st.dataframe(pd.DataFrame(result["unmatched"]), use_container_width=True)

    st.subheader("wrap_up_item 미리보기")
    df = pd.DataFrame(result["wrap_up_rows"])
    st.dataframe(df, use_container_width=True)

    st.download_button(
        "⬇️ 변환된 엑셀 다운로드",
        data=result["output_bytes"],
        file_name="content_output.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary",
    )
else:
    st.info("왼쪽에서 파일을 업로드하고 '변환 실행'을 눌러주세요.")
    st.markdown("""
**필요 파일**
1. 엑셀 템플릿 — `_v2__content_sample.xlsx` 형식 (chapter/cell/wrap_up_item 시트 포함)
2. 챕터/셀 정의 문서 — `FG_H_챕터.docx` 형식 (`CHAPTER NN 제목` / `CELL N 이름`)
3. 문제은행 워드 문서 — `생성 정보: 챕터 > 셀 > 설명` 헤더로 시작하는 문서, 여러 개 업로드 가능

**현재 지원 범위**
- 객관식(multiple_choice) 문제 자동 파싱 (🚨 검수 플래그는 무시하고 본문만 추출)
- 단답형(short_answer) / 영작(essay) 문제는 아직 실제 샘플 문서가 없어 자동 파싱 로직이 없습니다. 예시 문서를 주시면 추가하겠습니다.
""")
