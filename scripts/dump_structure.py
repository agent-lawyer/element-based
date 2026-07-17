"""把一个 .docx 的正文段落与表格单元格按位置打印，辅助人工核对 token 化。
用法: python dump_structure.py <path.docx>"""
import sys
from docx import Document


def main(path):
    doc = Document(path)
    print("=== BODY PARAGRAPHS ===")
    for i, p in enumerate(doc.paragraphs):
        if p.text.strip():
            print(f"[P{i}] {p.text}")
    for ti, t in enumerate(doc.tables):
        print(f"=== TABLE {ti} ({len(t.rows)}x{len(t.columns)}) ===")
        for ri, row in enumerate(t.rows):
            for ci, cell in enumerate(row.cells):
                txt = cell.text.replace("\n", "⏎")
                if txt.strip():
                    print(f"[T{ti} R{ri} C{ci}] {txt}")


if __name__ == "__main__":
    main(sys.argv[1])
