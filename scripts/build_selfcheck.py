"""对每个模板：能否打开、token 数量、能否用空值表无异常填充。并打印 token 覆盖直方图。"""
import glob
import json
import os
import re
from docx import Document
import fill_engine as fe

HERE = os.path.dirname(__file__)
TDIR = os.path.join(HERE, "..", "assets", "templates")
IDX = os.path.join(TDIR, "..", "template_index.json")
TOKEN_RE = re.compile(r"\{\{(T:[^{}]+|C:[^{}]+)\}\}")


def token_count(path):
    doc = Document(path)
    text = "\n".join(p.text for p in fe.iter_all_paragraphs(doc))
    return len(TOKEN_RE.findall(text))


def main():
    idx = json.load(open(IDX, encoding="utf-8"))
    # Ensure output directory exists
    build_dir = os.path.join(HERE, "..", "..", "_build")
    os.makedirs(build_dir, exist_ok=True)
    rows, bad = [], []
    for case, entry in idx.items():
        path = os.path.join(TDIR, entry["file"])
        try:
            n = token_count(path)
            fe.fill_document(path, {"text": {}, "checkboxes": {}},
                             os.path.join(build_dir, "_sc.docx"))
            rows.append((case, n))
            if n == 0:
                bad.append((case, "0 token"))
        except Exception as e:  # noqa: BLE001
            bad.append((case, repr(e)))
    # 覆盖直方图
    buckets = {"0": 0, "1-5": 0, "6-15": 0, "16-30": 0, "31+": 0}
    for _, n in rows:
        if n == 0: buckets["0"] += 1
        elif n <= 5: buckets["1-5"] += 1
        elif n <= 15: buckets["6-15"] += 1
        elif n <= 30: buckets["16-30"] += 1
        else: buckets["31+"] += 1
    print(f"checked {len(idx)} templates; {len(bad)} need attention")
    print("token coverage histogram:", buckets)
    for c, why in sorted(bad):
        print(f"  - {c}: {why}")


if __name__ == "__main__":
    main()
