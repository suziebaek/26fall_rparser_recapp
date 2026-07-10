"""assets/template.xlsx, assets/chapter_def.docx 파일을 base64로 인코딩해
assets_data.py를 (재)생성하는 스크립트.

템플릿이나 챕터 구조가 바뀌면:
1. assets/template.xlsx, assets/chapter_def.docx 파일을 새 파일로 교체
2. python build_assets.py 실행
3. 새로 생성된 assets_data.py를 커밋/배포
"""
import base64
import os

APP_DIR = os.path.dirname(os.path.abspath(__file__))


def encode(path):
    with open(path, "rb") as f:
        return base64.b64encode(f.read()).decode("ascii")


def main():
    template_b64 = encode(os.path.join(APP_DIR, "assets", "template.xlsx"))
    chapter_b64 = encode(os.path.join(APP_DIR, "assets", "chapter_def.docx"))

    out_path = os.path.join(APP_DIR, "assets_data.py")
    with open(out_path, "w") as f:
        f.write('"""엑셀 템플릿 / 챕터 정의 문서를 base64로 내장한 모듈.\n')
        f.write("배포 환경에서 바이너리 파일 누락/손상 문제를 피하기 위해 파일 경로 대신 코드에 내장한다.\n")
        f.write("갱신 방법: python build_assets.py\n" '"""\n\n')
        f.write(f'TEMPLATE_XLSX_B64 = "{template_b64}"\n\n')
        f.write(f'CHAPTER_DEF_DOCX_B64 = "{chapter_b64}"\n')

    print(f"완료: {out_path}")


if __name__ == "__main__":
    main()
