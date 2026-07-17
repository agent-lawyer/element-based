"""规则化首过 token 化：把通用骨架标签与勾选项替换为 token，并收集索引片段。
要素区块的精细映射由逐模板核对补齐（见 plan Task 16）。

注意：本首过 token 化只覆盖"段首标签："与"选项□"等规整模式，是脚手架，
真正的逐模板补全/校验在 Task 16–19 完成。"""
import re
import glob
import json
import os

from docx import Document

import fill_engine as fe  # 复用遍历
# 表结构感知 token 化（重写版）：当事人按角色+子类型、要素值格、勾选 group、调解、具状人。
from build_tokenize2 import tokenize_table_aware  # noqa: F401  (re-exported)

# 通用骨架标签 → token key（按角色加前缀）
LABEL_KEYS = {
    "姓名": "姓名", "性别": "性别", "出生日期": "出生日期", "民族": "民族",
    "工作单位": "工作单位", "职务": "职务", "联系电话": "联系电话",
    "住所地": "住所地", "经常居住地": "经常居住地",
    "证件类型": "证件类型", "证件号码": "证件号码",
    "名称": "名称", "法定代表人": "法定代表人", "统一社会信用代码": "统一社会信用代码",
}

_CHECKBOX_RE = re.compile(r"([一-龥A-Za-z]+)□")
# 段首"标签："，允许标签与：之间有（...）括注，用于确定 group 和 key
_LEADING_LABEL_RE = re.compile(r"^\s*([一-龥]+)(?:（[^）]*）)?：")


def _tokenize_text(text, role_prefix, index):
    """对一段文本做规则替换，返回新文本；同时把 keys/groups 写入 index。"""
    m = _LEADING_LABEL_RE.search(text)
    group_label = m.group(1) if m else None

    def repl_cb(mt):
        opt = mt.group(1)
        grp = group_label or opt
        gkey = f"{role_prefix}.{grp}" if role_prefix else grp
        index["checkbox_groups"].setdefault(gkey, [])
        if opt not in index["checkbox_groups"][gkey]:
            index["checkbox_groups"][gkey].append(opt)
        return f"{opt}{{{{C:{gkey}={opt}}}}}"

    new = _CHECKBOX_RE.sub(repl_cb, text)

    if "{{C:" not in new:
        for label, key in LABEL_KEYS.items():
            # Allow optional （...） after label and before ：
            pat = re.compile(re.escape(label) + r"(?:（[^）]*）)?：(?=\s|$)")
            if pat.search(new):
                tkey = f"{role_prefix}.{key}" if role_prefix else key
                new = pat.sub(f"{label}：{{{{T:{tkey}}}}}", new, count=1)
                if tkey not in index["text_keys"]:
                    index["text_keys"].append(tkey)
    return new


def tokenize_document(src_path, out_path, role_prefix=""):
    """对整个文档首过 token 化；返回该模板的索引片段。"""
    index = {"text_keys": [], "checkbox_groups": {}}
    doc = Document(src_path)
    for p in fe.iter_all_paragraphs(doc):
        if not p.text.strip():
            continue
        new = _tokenize_text(p.text, role_prefix, index)
        if new != p.text and p.runs:
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ""
    doc.save(out_path)
    return index


def _role_for_paragraph_index(paragraphs):
    """返回 list[role]，role∈{'原告','被告','委托代理人','第三人',''}，按段落出现的标题切换。"""
    roles = []
    cur = ""
    for p in paragraphs:
        t = p.text.strip()
        if "委托" in t and "代理" in t:
            cur = "委托代理人"
        elif t.startswith("原告"):
            cur = "原告"
        elif t.startswith("被告"):
            cur = "被告"
        elif t.startswith("第三人"):
            cur = "第三人"
        elif t.startswith(("诉讼请求", "事实与理由", "事实和理由")):
            cur = ""  # 进入要素区，无角色前缀
        roles.append(cur)
    return roles


def preprocess_template(src_path, out_path):
    """整模板 token 化：当事人区按角色前缀，要素区无前缀。返回聚合索引片段。"""
    index = {"text_keys": [], "checkbox_groups": {}}
    doc = Document(src_path)
    paras = list(fe.iter_all_paragraphs(doc))
    roles = _role_for_paragraph_index(paras)
    for p, role in zip(paras, roles):
        if not p.text.strip():
            continue
        new = _tokenize_text(p.text, role, index)
        if new != p.text and p.runs:
            p.runs[0].text = new
            for r in p.runs[1:]:
                r.text = ""
    doc.save(out_path)
    return index


def is_tokenized(path):
    """Return True if the docx at path already contains any {{ token."""
    doc = Document(path)
    for p in fe.iter_all_paragraphs(doc):
        if "{{" in p.text:
            return True
    return False


def extract_index(path):
    """Scan a (tokenized) docx and return {"text_keys": [...], "checkbox_groups": {...}}."""
    _T_RE = re.compile(r"\{\{T:([^}]+)\}\}")
    _C_RE = re.compile(r"\{\{C:([^}=]+)=([^}]+)\}\}")
    text_keys = []
    checkbox_groups = {}
    doc = Document(path)
    for p in fe.iter_all_paragraphs(doc):
        text = p.text
        for m in _T_RE.finditer(text):
            k = m.group(1)
            if k not in text_keys:
                text_keys.append(k)
        for m in _C_RE.finditer(text):
            grp, opt = m.group(1), m.group(2)
            checkbox_groups.setdefault(grp, [])
            if opt not in checkbox_groups[grp]:
                checkbox_groups[grp].append(opt)
    return {"text_keys": text_keys, "checkbox_groups": checkbox_groups}


def main():
    """批处理入口：遍历全部模板，幂等 token 化并从 token 派生 template_index.json。
    若已 token 化则跳过再次 token 化，直接从现有 token 提取索引——保护手工补全的模板。
    保留已有条目的 category 与 required 字段（由 build_apply_category.py 填充）。"""
    here = os.path.dirname(__file__)
    tdir = os.path.join(here, "..", "assets", "templates")
    idx_path = os.path.join(tdir, "..", "template_index.json")
    # 读取已有索引（保留 category / required 等非 token 派生字段）
    existing = {}
    if os.path.exists(idx_path):
        try:
            existing = json.load(open(idx_path, encoding="utf-8"))
        except Exception:
            pass
    raw = sorted(glob.glob(os.path.join(tdir, "*.docx")))
    index = {}
    for path in raw:
        fname = os.path.basename(path)
        case = os.path.splitext(fname)[0].split("_", 1)[-1]  # 去掉序号前缀
        if not is_tokenized(path):
            tokenize_table_aware(path, path)  # 原地：表结构感知 token 化（重写版）
        frag = extract_index(path)  # 总是从 token 派生索引
        prev = existing.get(case, {})
        index[case] = {
            "file": fname,
            "category": prev.get("category", ""),  # 保留 build_apply_category.py 写入的分类
            "text_keys": frag["text_keys"],
            "checkbox_groups": frag["checkbox_groups"],
            "required": prev.get("required", []),   # 保留已设定的必填字段
        }
    with open(idx_path, "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=2)
    print(f"preprocessed {len(index)} templates -> template_index.json")


if __name__ == "__main__":
    main()
