"""据 _build/manifest.json 的序号给 template_index.json 补 category（粗粒度元数据）。"""
import json
import os

HERE = os.path.dirname(__file__)
IDX = os.path.join(HERE, "..", "assets", "template_index.json")
MAN = os.path.join(HERE, "..", "..", "_build", "manifest.json")


def category_for(idx):
    if idx <= 17:
        return "民事"
    if idx <= 26:
        return "执行"
    if idx <= 37:
        return "行政"
    if idx <= 41:
        return "刑事自诉"
    if idx <= 56:
        return "知识产权"
    if idx <= 59:
        return "公益诉讼"
    if idx <= 63:
        return "国家赔偿"
    return "海事"


def main():
    man = {it["name"]: it["index"] for it in json.load(open(MAN, encoding="utf-8"))}
    idx = json.load(open(IDX, encoding="utf-8"))
    for case, entry in idx.items():
        n = man.get(case)
        if n:
            entry["category"] = category_for(n)
    json.dump(idx, open(IDX, "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print("category applied")


if __name__ == "__main__":
    main()
