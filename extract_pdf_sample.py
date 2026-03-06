# -*- coding: utf-8 -*-
"""PDF 텍스트 추출 - 분석용. PyMuPDF 사용 시 한글 인코딩이 나을 수 있음."""
import sys

path = sys.argv[1] if len(sys.argv) > 1 else r"data\종암9구역-복사.pdf"
out_path = r"data\pdf_sample_text.txt"

try:
    import fitz  # PyMuPDF
    doc = fitz.open(path)
    lines = ["=== pages (PyMuPDF): %d ===\n" % len(doc)]
    for i in range(min(12, len(doc))):
        page = doc[i]
        t = page.get_text()
        lines.append("\n--- Page %d ---\n" % (i + 1))
        lines.append(t[:4500] if len(t) > 4500 else t)
    doc.close()
except ImportError:
    from pypdf import PdfReader
    r = PdfReader(path)
    lines = ["=== pages (pypdf): %d ===\n" % len(r.pages)]
    for i, p in enumerate(r.pages[:12]):
        t = p.extract_text() or ""
        lines.append("\n--- Page %d ---\n" % (i + 1))
        lines.append(t[:4500] if len(t) > 4500 else t)

with open(out_path, "w", encoding="utf-8") as f:
    f.writelines(lines)
print("Wrote", out_path)
