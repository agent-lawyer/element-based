"""build_fixup.py – 构建期补全辅助：为要素式诉状模板插入叙事区 token。

该模块是构建期工具，不得被 fill_engine.py 等运行时模块引用。

主要入口：
    add_narrative_tokens(path) -> dict  # 在给定 docx 中插入完整表述 token，幂等
    main()                              # 对 5 个代表性模板批量执行

Token 约定：
    {{T:claims.完整表述}}  诉讼请求完整表述区
    {{T:facts.完整表述}}   事实与理由完整表述区

定位逻辑：
    扫描全文所有段落（含表格内），找到满足以下任一条件的"定位段落"：
      - 文本同时包含（"诉讼请求" or "诉请"）且包含"完整表述"  →  claims token
      - 文本同时包含（"事实与理由" or "事实和理由"）且包含"完整表述"  →  facts token
    将 token 追加到该段落末尾（或该段落所在单元格的第一个段落，见下文说明）。
    若该段落所在单元格与其右侧列存在合并且文本相同，则也在右侧列追加（保持视觉一致，
    但不影响 fill_engine 的填充——fill_engine 遍历所有段落故会填充两处；这是幂等的）。
    若 token 已存在于该单元格，则跳过（幂等）。
"""

import os
import sys

# 确保可以 import fill_engine
HERE = os.path.dirname(__file__)
if HERE not in sys.path:
    sys.path.insert(0, HERE)

from docx import Document
import fill_engine as fe

CLAIMS_TOKEN = "{{T:claims.完整表述}}"
FACTS_TOKEN = "{{T:facts.完整表述}}"

TDIR = os.path.join(HERE, "..", "assets", "templates")

REP_FILES = [
    "01_离婚纠纷民事起诉状.docx",
    "02_民间借贷纠纷民事起诉状.docx",
    "04_买卖合同纠纷民事起诉状.docx",
    "05_劳动争议纠纷民事起诉状.docx",
    "06_机动车交通事故责任纠纷民事起诉状.docx",
]


def _is_claims_header(text):
    """段落文本是诉讼请求完整表述定位段落。"""
    has_claims = "诉讼请求" in text or "诉请" in text
    return has_claims and "完整表述" in text


def _is_facts_header(text):
    """段落文本是事实与理由完整表述定位段落。"""
    has_facts = "事实与理由" in text or "事实和理由" in text
    return has_facts and "完整表述" in text


def _append_token_to_paragraph(para, token):
    """把 token 追加到段落末尾：优先复用最后一个 run，否则新建 run。"""
    if para.runs:
        para.runs[-1].text = para.runs[-1].text.rstrip() + token
    else:
        para.add_run(token)


def _token_in_paragraph_range(paragraphs, token):
    """在段落列表中检查 token 是否已存在。"""
    return any(token in p.text for p in paragraphs)


def _token_anywhere_in_doc(doc, token):
    """全文检查 token 是否已存在。"""
    return any(token in p.text for p in fe.iter_all_paragraphs(doc))


def add_narrative_tokens(path):
    """为 path 处的 docx 插入 claims.完整表述 和 facts.完整表述 token。

    幂等：若 token 已存在则跳过该 token。
    返回 dict，键为 token，值为插入位置描述（或 "already_present"）。
    """
    doc = Document(path)
    result = {}

    # 先检查全文现有情况
    claims_exists = _token_anywhere_in_doc(doc, CLAIMS_TOKEN)
    facts_exists = _token_anywhere_in_doc(doc, FACTS_TOKEN)

    if claims_exists and facts_exists:
        return {CLAIMS_TOKEN: "already_present", FACTS_TOKEN: "already_present"}

    # 遍历所有段落，找定位段落
    # 需要知道段落位于哪个表格、哪个单元格，以便记录位置
    # 策略：扫描顶层 + 表格（不递归子表格，要素式诉状无深层嵌套）
    def _iter_with_location(container, prefix=""):
        """Yield (paragraph, location_str, parent_cell_or_None)."""
        for i, p in enumerate(container.paragraphs):
            yield p, f"{prefix}P{i}", None
        for ti, table in enumerate(container.tables):
            for ri, row in enumerate(table.rows):
                for ci, cell in enumerate(row.cells):
                    loc = f"{prefix}T{ti}R{ri}C{ci}"
                    for pi, p in enumerate(cell.paragraphs):
                        yield p, f"{loc}p{pi}", cell

    for p, loc, cell in _iter_with_location(doc):
        text = p.text
        if not claims_exists and _is_claims_header(text):
            # 插入 claims token 到该段落
            _append_token_to_paragraph(p, CLAIMS_TOKEN)
            result[CLAIMS_TOKEN] = loc
            claims_exists = True
        if not facts_exists and _is_facts_header(text):
            _append_token_to_paragraph(p, FACTS_TOKEN)
            result[FACTS_TOKEN] = loc
            facts_exists = True
        if claims_exists and facts_exists:
            break

    doc.save(path)
    return result


def main():
    """对 5 个代表性模板批量执行 add_narrative_tokens。"""
    for fname in REP_FILES:
        path = os.path.join(TDIR, fname)
        print(f"Processing {fname} ...")
        r = add_narrative_tokens(path)
        for tok, loc in r.items():
            print(f"  {tok} -> {loc}")
    print("Done.")


if __name__ == "__main__":
    main()
