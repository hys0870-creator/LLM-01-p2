# 메일 첨부(엑셀 .xlsx / 워드 .docx / .csv / .txt)를 글로 바꿔 보여 줍니다.
# 아침 메일 요약 예약 작업이 첨부 내용을 읽을 때 씁니다.
# 사용: python -P read_office.py <파일경로> [<파일경로> ...]
import sys, zipfile, re, io

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def docx_text(data):
    import xml.etree.ElementTree as ET
    root = ET.fromstring(zipfile.ZipFile(io.BytesIO(data)).read("word/document.xml"))
    body = root.find(W + "body")
    out = []
    ptext = lambda p: "".join(t.text or "" for t in p.iter(W + "t"))
    for n in list(body if body is not None else []):
        if n.tag == W + "p":
            t = ptext(n)
            if t.strip():
                out.append(t)
        elif n.tag == W + "tbl":
            for tr in n.iter(W + "tr"):
                out.append(" | ".join(" ".join(ptext(p) for p in tc.iter(W + "p")).strip() for tc in tr.iter(W + "tc")))
    return "\n".join(out)


def xlsx_text(data):
    from openpyxl import load_workbook
    out = []
    vals = load_workbook(io.BytesIO(data), data_only=True)
    forms = load_workbook(io.BytesIO(data), data_only=False)
    for ws in vals.worksheets:
        wf = forms[ws.title]
        out.append(f"[시트] {ws.title}")
        for r, row in enumerate(ws.iter_rows(max_row=min(ws.max_row, 300), values_only=True), start=1):
            cells = []
            for c, v in enumerate(row, start=1):
                if v is None:
                    f = wf.cell(r, c).value
                    v = f"(수식) {f}" if isinstance(f, str) and f.startswith("=") else None
                cells.append("" if v is None else str(v))
            while cells and not cells[-1]:
                cells.pop()
            if any(cells):
                out.append(" | ".join(cells))
    return "\n".join(out)


for p in sys.argv[1:]:
    name = re.split(r"[\\/]", p)[-1]
    print(f"===== {name}")
    try:
        data = open(p, "rb").read()
        names = zipfile.ZipFile(io.BytesIO(data)).namelist() if data[:2] == b"PK" else []
        if "word/document.xml" in names:
            text = docx_text(data)
        elif any(n.startswith("xl/") for n in names):
            text = xlsx_text(data)
        else:
            text = data.decode("utf-8", errors="replace")
        print(text[:8000] if text.strip() else "(내용 없음)")
    except Exception as e:
        print(f"(읽지 못함: {e})")
