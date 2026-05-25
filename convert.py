"""마크다운 회의록 → Word(.docx) + PDF 변환기.

회의록 템플릿 구조(# / ## / ###, `- ` 불릿, `| 표 |`, **굵게**)에 맞춘 경량 변환기.
PDF는 설치된 MS Word를 docx2pdf(COM)로 호출해 변환한다.

사용법:
    python convert.py "minutes/2026-05-21_주간회의/minutes.md"
"""
import re
import sys
from pathlib import Path

from docx import Document
from docx.shared import Pt


def _add_runs_with_bold(paragraph, text):
    """**굵게** 마크업을 docx run으로 변환."""
    for part in re.split(r"(\*\*.+?\*\*)", text):
        if part.startswith("**") and part.endswith("**"):
            paragraph.add_run(part[2:-2]).bold = True
        elif part:
            paragraph.add_run(part)


def _is_table_separator(line):
    return bool(re.match(r"^\s*\|[\s:|-]+\|\s*$", line))


def md_to_docx(md_text, docx_path):
    """회의록 마크다운을 .docx로 변환."""
    doc = Document()
    # 기본 폰트(한글 가독성)
    style = doc.styles["Normal"]
    style.font.name = "맑은 고딕"
    style.font.size = Pt(10.5)

    lines = md_text.splitlines()
    i = 0
    while i < len(lines):
        line = lines[i].rstrip()
        stripped = line.strip()

        # HTML 주석 스킵
        if stripped.startswith("<!--"):
            while i < len(lines) and "-->" not in lines[i]:
                i += 1
            i += 1
            continue

        # 표: 헤더행 + 구분선 + 데이터행
        if (
            stripped.startswith("|")
            and i + 1 < len(lines)
            and _is_table_separator(lines[i + 1])
        ):
            header = [c.strip() for c in stripped.strip("|").split("|")]
            i += 2
            data_rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                data_rows.append(
                    [c.strip() for c in lines[i].strip().strip("|").split("|")]
                )
                i += 1
            table = doc.add_table(rows=1, cols=len(header))
            table.style = "Light Grid Accent 1"
            for j, h in enumerate(header):
                cell = table.rows[0].cells[j]
                cell.text = ""
                _add_runs_with_bold(cell.paragraphs[0], h)
                for run in cell.paragraphs[0].runs:
                    run.bold = True
            for row in data_rows:
                cells = table.add_row().cells
                for j, val in enumerate(row):
                    if j < len(cells):
                        cells[j].text = ""
                        _add_runs_with_bold(cells[j].paragraphs[0], val)
            doc.add_paragraph()
            continue

        if stripped.startswith("# "):
            doc.add_heading(stripped[2:], level=0)
        elif stripped.startswith("## "):
            doc.add_heading(stripped[3:], level=1)
        elif stripped.startswith("### "):
            doc.add_heading(stripped[4:], level=2)
        elif stripped.startswith("#### "):
            doc.add_heading(stripped[5:], level=3)
        elif stripped.startswith("- ") or stripped.startswith("* "):
            p = doc.add_paragraph(style="List Bullet")
            _add_runs_with_bold(p, stripped[2:])
        elif stripped == "":
            pass
        else:
            _add_runs_with_bold(doc.add_paragraph(), stripped)
        i += 1

    doc.save(str(docx_path))
    return docx_path


def docx_to_pdf(docx_path, pdf_path):
    """설치된 MS Word로 docx → pdf 변환.

    docx2pdf(pywin32) 우선, 미설치(포터블 환경) 시 comtypes로 Word COM 직접 호출.
    """
    try:
        from docx2pdf import convert

        convert(str(docx_path), str(pdf_path))
    except Exception:  # noqa: BLE001 — 포터블 환경 폴백
        import comtypes.client

        word = comtypes.client.CreateObject("Word.Application")
        word.Visible = False
        try:
            doc = word.Documents.Open(str(Path(docx_path).resolve()))
            doc.SaveAs(str(Path(pdf_path).resolve()), FileFormat=17)  # 17=wdFormatPDF
            doc.Close()
        finally:
            word.Quit()
    return pdf_path


def convert_minutes(md_path):
    """minutes.md → minutes.docx + minutes.pdf 생성. (docx_path, pdf_path|None) 반환."""
    md_path = Path(md_path)
    md_text = md_path.read_text(encoding="utf-8")
    docx_path = md_path.with_name("minutes.docx")
    pdf_path = md_path.with_name("minutes.pdf")

    md_to_docx(md_text, docx_path)
    try:
        docx_to_pdf(docx_path, pdf_path)
    except Exception as exc:  # noqa: BLE001
        print(f"[경고] PDF 변환 실패 (Word 확인 필요): {exc}")
        pdf_path = None
    return docx_path, pdf_path


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print('사용법: python convert.py "minutes/<폴더>/minutes.md"')
        sys.exit(1)
    docx_out, pdf_out = convert_minutes(sys.argv[1])
    print(f"Word 생성: {docx_out}")
    print(f"PDF 생성: {pdf_out if pdf_out else '실패'}")
