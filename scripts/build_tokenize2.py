"""表结构感知的 token 化（tokenize_table_aware）。

要素式诉状模板几乎 100% 由两列表格构成：每行 [标签格 C0 | 填值格 C1]。
旧的逐段（按整段文本）token 化太浅，导致：
  1. 法人内容串入自然人填空格（自然人行与法人行共用 token key）；
  2. 要素值格（合同主体/标的物/价格…）没有 {{T:}} token，无法填写；
  3. 勾选退化为 {{C:是=是}}，group 无意义、无法定位；
  4. 调解意愿、具状人/日期 不可用。

本模块自顶向下遍历文档（正文段落与表格按文档顺序），跟踪"当前区块"，
按行的语义对 C1（填值格）插入确定性 token：
  - 当事人区：按角色 + 子类型（自然人/法人）加前缀，二者 key 互不冲突；
  - 要素区：base = "{ns}.{slug(C0)}"，勾选 group=base、内联子标签=base.子标签、
    纯空白值格补一个主 token {{T:base}}；
  - 叙事行（可完整表述 / 请求依据）补 {{T:claims.完整表述}} / {{T:facts.完整表述}}
    / {{T:facts.请求依据}}；
  - 正文中的"具状人"段补 {{T:具状人}}，"日期"补 {{T:日期}}。

只编辑 run 文本（首个 run 写入合并结果、清空其余 run，或在空段落 add_run），
与 fill_engine 读取方式一致。对已含 {{ 的文档保持幂等（直接复制并提取索引）。
"""
import copy
import re

from docx import Document
from lxml import etree

import fill_engine as fe  # 复用 iter_all_paragraphs / extract 习惯

# ---- 区块识别 -------------------------------------------------------------

# 区块头字符串（C0 与 C1 文本相等，或命中已知串）→ 命名空间
# 顺序：更具体的串排在前（如"对纠纷解决方式的意愿"含"管辖"无关，但避免子串误命中）。
SECTION_HEADERS = [
    ("当事人信息", "_party"),
    ("诉讼请求", "claims"),
    ("事实与理由", "facts"),
    ("事实和理由", "facts"),
    ("对纠纷解决方式的意愿", "调解"),
    ("约定管辖和诉前保全", "其他"),
    ("诉前保全", "其他"),
    ("管辖", "其他"),
    ("申请信息", "其他"),
    ("担保信息", "其他"),
    ("财产信息", "其他"),
    ("案件信息", "其他"),
    ("证据清单", "_evidence"),
]

# 角色与子类型（民事起诉状为主，并兼容执行/其他类范本的当事人称谓）
# 注意：把更长的复合称谓排在前面，避免 "担保人" 命中 "被担保人" 内部。
_ROLE_RE = re.compile(
    r"(申请执行人|被申请执行人|复议申请人|被担保人|担保人|被申请人|申请人|"
    r"被执行人|被上诉人|上诉人|被起诉人|起诉人|异议人|原告|被告|第三人)"
)

# 内联"标签："空白（标签后紧跟冒号且其后为空白/行尾），用于文本占位
# 例: "姓名："  "住所地（户籍所在地）： 经常居住地："  "出卖人（卖方）： 买受人（买方）："
# 允许标签后带（...）括注；冒号后到下一个标签/行尾之间应为空白。
# 标签是"连续"词：CJK/字母/斜杠，且最多含【单个】内部空格（如"法定代表人 / 负责人"）；
# 不可包含 2+ 连续空格（那是填值区，避免把"年    月    日 ... 民族"当作一个标签）。
_LABEL_BODY = r"[一-龥A-Za-z][一-龥A-Za-z／/]*(?: [一-龥A-Za-z／/]+)*"
_INLINE_LABEL_RE = re.compile(
    r"(" + _LABEL_BODY + r")"   # 标签主体（仅单空格内连）
    r"(（[^）]*）)?"             # 可选括注
    r"："                        # 全角冒号
)

# 勾选项：紧邻 □ 之前的"选项词"（中文/字母/数字/百分号等）
_CHECKBOX_RE = re.compile(r"([一-龥A-Za-z0-9％%]+)□")

# 段首"X：" 标签（用于推断该行勾选 group 的字段名）
_LEADING_LABEL_RE = re.compile(r"^\s*([一-龥]+)(?:（[^）]*）)?：")

# 编号前缀（要素行）："1. " / "1、" / "12." 等
_NUM_PREFIX_RE = re.compile(r"^\s*\d+\s*[.、)）]\s*")


def _norm(text):
    return re.sub(r"\s+", "", text or "")


def _is_header_row(c0, c1):
    """区块头行：两格文本相等（含被合并指向同一 tc），或命中已知头串。"""
    t0 = _norm(c0.text)
    if c0._tc is c1._tc:
        return True
    return _norm(c1.text) == t0 and t0 != ""


def _section_for_header(c0):
    t = _norm(c0.text)
    for needle, ns in SECTION_HEADERS:
        if t == _norm(needle) or _norm(needle) in t:
            return ns
    return None


def _looks_like_unknown_header(c0):
    """合并行但不是已知区块头：判断它像"真·区块头"（短、无编号、非叙事提示），
    用于把未登记的区块名归入"其他"以便其下要素行仍能 token 化。"""
    t = _norm(c0.text)
    if not t or "可完整表述" in t:
        return False
    if _NUM_PREFIX_RE.match(c0.text or ""):
        return False
    if "：" in t or "□" in t:
        return False
    return len(t) <= 12


def _slug(c0_text):
    """要素标签 → 紧凑 slug：去编号、去空白、在首个标点处截断、上限 20 字。"""
    s = c0_text or ""
    # 去掉行首编号：1. / 1、 / 1) / 1） 等
    s = _NUM_PREFIX_RE.sub("", s)
    # 去掉所有空白（包含换行）
    s = re.sub(r"\s+", "", s)
    # 在首个中英文标点处截断（保留标点前的部分）
    m = re.search(r"[，,、；;（(：:]", s)
    if m:
        s = s[:m.start()]
    s = s.strip("：: ")
    return s[:20]


# ---- 段落 token 写入 ------------------------------------------------------

def _write_paragraph(paragraph, new_text):
    """把 new_text 写入段落：复用首个 run、清空其余；空段落则 add_run。"""
    if paragraph.runs:
        paragraph.runs[0].text = new_text
        for r in paragraph.runs[1:]:
            r.text = ""
    else:
        paragraph.add_run(new_text)


def _append_to_paragraph(paragraph, suffix):
    if paragraph.runs:
        paragraph.runs[-1].text = (paragraph.runs[-1].text or "") + suffix
    else:
        paragraph.add_run(suffix)


def _tokenize_checkboxes(text, group, index):
    """把一段里的每个 选项□ 替换为 选项{{C:group=选项}}；登记到 index。"""
    def repl(m):
        opt = m.group(1)
        index["checkbox_groups"].setdefault(group, [])
        if opt not in index["checkbox_groups"][group]:
            index["checkbox_groups"][group].append(opt)
        return f"{opt}{{{{C:{group}={opt}}}}}"
    return _CHECKBOX_RE.sub(repl, text)


def _add_text_key(index, key):
    if key not in index["text_keys"]:
        index["text_keys"].append(key)


# ---- 当事人区行 -----------------------------------------------------------

def _party_prefix(c0_text):
    """从 C0 推断当事人前缀。委托代理人 / {role}.{subtype} / {role}。"""
    norm = _norm(c0_text)
    if "委托" in norm and "代理" in norm:
        return "委托代理人"
    rm = _ROLE_RE.search(norm)
    role = rm.group(1) if rm else None
    if not role:
        return None
    if "自然人" in norm:
        return f"{role}.自然人"
    if "法人" in norm:  # （法人、非法人组织）
        return f"{role}.法人"
    return role  # 无子类型（如离婚模板的单一"原告"）


def _tokenize_party_cell(cell, prefix, index):
    """对当事人填值格按段落 token 化：内联"标签："空白 → {{T:prefix.标签}}；选项□ → 勾选。"""
    last_field = None  # 跨段落记忆勾选 group 字段（如"类型"多行延续）
    for p in cell.paragraphs:
        text = p.text
        if not text.strip():
            continue
        if "{{" in text:
            continue
        # 该行勾选 group 的字段名：段首 "X："，否则沿用上一带标签行的字段
        lead = _LEADING_LABEL_RE.search(text)
        field = lead.group(1) if lead else last_field
        if lead:
            last_field = lead.group(1)

        new = text
        # 1) 勾选
        if "□" in new:
            grp = f"{prefix}.{field}" if field else prefix
            new = _tokenize_checkboxes(new, grp, index)
        # 2) 内联文本标签（在未被勾选占用的部分）
        if "{{C:" not in new:
            def repl_label(m):
                label = m.group(1).strip()
                # 跳过空标签
                if not label:
                    return m.group(0)
                key = f"{prefix}.{label}"
                _add_text_key(index, key)
                # 保留原括注，token 放在冒号后
                paren = m.group(2) or ""
                return f"{label}{paren}：{{{{T:{key}}}}}"
            new = _INLINE_LABEL_RE.sub(repl_label, new)
        if new != text:
            _write_paragraph(p, new)


# ---- 拥挤单元格段落拆分 ---------------------------------------------------

_WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _split_crowded_para(para):
    """将含有 2+ 内联子标签（X：... Y：...）的段落拆分为多个段落（每标签一段）。

    拆分逻辑：
    1. 把段落的全部 runs 合并为文本+run列表。
    2. 按 _INLINE_LABEL_RE 在文本中定位每个标签起始位置。
    3. 若 <2 个标签则不拆，直接返回。
    4. 按标签边界把 runs 切分，在第一个标签后、每个后续标签前各插入一个新段落。
    新段落复制原段落的 <w:pPr>（样式/缩进），以保留格式。
    返回拆分后新增的段落数量（0 表示未拆分）。
    """
    text = para.text
    matches = list(_INLINE_LABEL_RE.finditer(text))
    if len(matches) < 2:
        return 0

    # 每个片段对应文本在整段中的字符范围（按标签起始切分）
    split_starts = [m.start() for m in matches]  # 每个子标签在 text 中的起始位置

    # 把段落的 runs 归集成 (run_element, run_text) 列表（跳过空 run）
    runs = [(r._r, r.text) for r in para.runs]
    if not runs:
        return 0

    # 构建 (char_offset, run_elem) 映射：每个字符属于哪个 run
    run_boundaries = []  # list of (start_char, end_char, run_elem)
    pos = 0
    for r_elem, r_text in runs:
        end = pos + len(r_text)
        run_boundaries.append((pos, end, r_elem))
        pos = end

    def _runs_for_span(char_start, char_end):
        """返回覆盖 [char_start, char_end) 的 run 元素列表（深拷贝，文本截断）。"""
        result = []
        for rb_start, rb_end, r_elem in run_boundaries:
            if rb_end <= char_start or rb_start >= char_end:
                continue
            new_r = copy.deepcopy(r_elem)
            # 找到 w:t 元素并设置截断文本
            t_elems = new_r.findall(f"{{{_WNS}}}t")
            if t_elems:
                # 原 run 的文本在 [rb_start, rb_end) 对应于 r_elem 的 w:t
                # 截取我们需要的子串
                slice_start = max(char_start, rb_start) - rb_start
                slice_end = min(char_end, rb_end) - rb_start
                r_text_orig = r_elem.findall(f"{{{_WNS}}}t")
                orig_text = r_text_orig[0].text if r_text_orig and r_text_orig[0].text else ""
                sub_text = orig_text[slice_start:slice_end]
                t_elems[0].text = sub_text
                if sub_text and (sub_text[0] == " " or sub_text[-1] == " "):
                    t_elems[0].set(
                        "{http://www.w3.org/XML/1998/namespace}space", "preserve"
                    )
            result.append(new_r)
        return result

    # 段落的 pPr 元素（复制给新段落）
    pPr_elem = para._element.find(f"{{{_WNS}}}pPr")

    # 段落的父容器 tc（表格单元格）
    tc = para._element.getparent()

    # 计算每个片段的字符范围
    spans = []
    for i, start in enumerate(split_starts):
        end = split_starts[i + 1] if i + 1 < len(split_starts) else len(text)
        spans.append((start, end))

    # 在原段落后逐个插入新段落（倒序插入可简化位置计算，但正序更直观）
    # 原段落保留第一个片段，后续片段作为新段落插入
    orig_para_elem = para._element
    insert_after = orig_para_elem  # 每次在这个元素后插入

    new_paras = []
    for i, (span_start, span_end) in enumerate(spans):
        fragment_runs = _runs_for_span(span_start, span_end)
        if i == 0:
            # 原段落：清空所有 run，换成第一个片段的 runs
            # 删除原有 w:r 元素
            for r in orig_para_elem.findall(f"{{{_WNS}}}r"):
                orig_para_elem.remove(r)
            for r_elem in fragment_runs:
                orig_para_elem.append(r_elem)
        else:
            # 新段落：复制 pPr，添加新 run
            new_p = etree.SubElement(tc, f"{{{_WNS}}}p")
            # 必须放在 insert_after 之后
            tc.remove(new_p)
            insert_after.addnext(new_p)
            insert_after = new_p
            if pPr_elem is not None:
                new_p.insert(0, copy.deepcopy(pPr_elem))
            for r_elem in fragment_runs:
                new_p.append(r_elem)
            new_paras.append(new_p)

    return len(new_paras)


# ---- 要素区行 -------------------------------------------------------------

def _tokenize_element_cell(cell, base, index):
    """要素填值格：勾选 group=base；内联子标签 base.子标签；纯空白补主 token {{T:base}}。

    新：对含 2+ 内联子标签的段落先拆分为多段（每标签一行），再各自 token 化，
    确保每个子标签的值单独占一个段落，便于 fill_engine 精确填写。
    """
    has_inline_label = False
    touched = False

    # 拆分拥挤段落（含 2+ 内联子标签的段落 → 多段），再重新取段落列表
    for p in list(cell.paragraphs):
        if "{{" not in p.text and "□" not in p.text:
            added = _split_crowded_para(p)
            if added:
                touched = True

    paras = cell.paragraphs
    for p in paras:
        text = p.text
        if "{{" in text:
            touched = True
            continue
        new = text
        if "□" in new:
            new = _tokenize_checkboxes(new, base, index)
        # 内联子标签（仅当该段还含有"X："形式）
        if "{{C:" not in new and "：" in new:
            def repl_label(m):
                sub = m.group(1).strip()
                if not sub:
                    return m.group(0)
                nonlocal has_inline_label
                has_inline_label = True
                key = f"{base}.{sub}"
                _add_text_key(index, key)
                paren = m.group(2) or ""
                return f"{sub}{paren}：{{{{T:{key}}}}}"
            new = _INLINE_LABEL_RE.sub(repl_label, new)
        if new != text:
            _write_paragraph(p, new)
            touched = True

    # 若整格无内联标签、无勾选 → 视为自由文本区，补一个主 token
    cell_text_now = "\n".join(p.text for p in cell.paragraphs)
    has_checkbox = "{{C:" in cell_text_now
    has_text_tok = "{{T:" in cell_text_now
    if not has_inline_label and not has_checkbox and not has_text_tok:
        _add_text_key(index, base)
        # FIX 1: PREPEND the primary token to the FIRST paragraph's run,
        # so the filled value lands before any trailing hint text (e.g. "元（人民币…）").
        first = cell.paragraphs[0] if cell.paragraphs else cell.add_paragraph("")
        tok = f"{{{{T:{base}}}}}"
        if first.runs:
            first.runs[0].text = tok + (first.runs[0].text or "")
        else:
            first.add_run(tok)
        touched = True
    return touched


# ---- 叙事行 / 请求依据 ----------------------------------------------------

def _maybe_narrative_row(c0, c1, section, index):
    """可完整表述 / 请求依据 行：补对应 narrative token。返回是否处理。"""
    j0 = _norm(c0.text)
    j1 = _norm(c1.text)
    target_cell = c1 if c1._tc is not c0._tc else c0  # 合并行写到同一 tc

    # 完整表述
    if "可完整表述" in j0 or "可完整表述" in j1:
        if section == "claims":
            key, tok = "claims.完整表述", "{{T:claims.完整表述}}"
        elif section == "facts":
            key, tok = "facts.完整表述", "{{T:facts.完整表述}}"
        else:
            return False
        if tok not in (c0.text + c1.text):
            _add_text_key(index, key)
            _append_to_paragraph(target_cell.paragraphs[-1], tok)
        return True

    # 请求依据 / 请求承担责任的依据 / 法律依据（事实与理由区）
    if any(k in j0 for k in ("请求依据", "请求承担责任的依据", "法律依据")):
        key, tok = "facts.请求依据", "{{T:facts.请求依据}}"
        if tok not in c1.text:
            _add_text_key(index, key)
            # C1 可能含"合同约定：/法律规定："等子标签——优先就地补，否则末段追加
            _append_to_paragraph(c1.paragraphs[-1], tok)
        return True
    return False


# ---- 正文具状人/日期 ------------------------------------------------------

def _tokenize_signature(doc, index):
    for p in doc.paragraphs:
        if "{{" in p.text:
            continue
        if "具状人" in p.text:
            new = p.text
            # 具状人（…）： → 追加 {{T:具状人}}
            new = re.sub(r"(具状人(?:（[^）]*）)?：)", r"\1{{T:具状人}}", new, count=1)
            if "日期" in new:
                new = re.sub(r"(日期(?:（[^）]*）)?：?)", r"\1{{T:日期}}", new, count=1)
                _add_text_key(index, "日期")
            _add_text_key(index, "具状人")
            if new != p.text:
                _write_paragraph(p, new)


# ---- 主入口 ---------------------------------------------------------------

def _iter_rows_in_doc_order(doc):
    """按文档顺序产出所有顶层表格的行（要素式诉状无深层嵌套需求）。"""
    for table in doc.tables:
        for row in table.rows:
            yield row


def tokenize_table_aware(src_path, out_path):
    """表结构感知 token 化。返回索引片段 {"text_keys":[...], "checkbox_groups":{...}}。

    对已含 {{ 的文档保持幂等：直接另存并从现有 token 提取索引。
    """
    index = {"text_keys": [], "checkbox_groups": {}}
    doc = Document(src_path)

    # 幂等：已 token 化 → 仅复制 + 提取
    already = any("{{" in p.text for p in fe.iter_all_paragraphs(doc))
    if already:
        doc.save(out_path)
        from build_preprocess import extract_index  # 延迟导入避免环
        return extract_index(out_path)

    section = None  # 当前区块命名空间
    # FIX 2: Collision safety — track seen base keys within this template.
    # If two rows produce the same base key, append _2, _3, … to later ones.
    _seen_bases: dict = {}

    def _unique_base(raw_base):
        """Return raw_base if first use; otherwise raw_base_2, _3, …"""
        if raw_base not in _seen_bases:
            _seen_bases[raw_base] = 1
            return raw_base
        _seen_bases[raw_base] += 1
        return f"{raw_base}_{_seen_bases[raw_base]}"

    for row in _iter_rows_in_doc_order(doc):
        cells = row.cells
        c0 = cells[0]
        c1 = cells[-1]  # 最右侧（值格）

        # 区块头行 → 切换区块，不 token 化
        if _is_header_row(c0, c1):
            ns = _section_for_header(c0)
            if ns is not None:
                section = ns
            elif _looks_like_unknown_header(c0):
                # 未知的真·区块头（短、无编号、非"可完整表述"）→ 归入"其他"，
                # 使其后的要素行仍可 token 化（如执行类范本的"担保信息"等已显式登记）。
                section = "其他"
            # 仍可能是"可完整表述"叙事行（C0==C1 合并）
            if _maybe_narrative_row(c0, c1, section, index):
                pass
            continue

        # 叙事 / 请求依据 行（非头行也可能命中）
        if _maybe_narrative_row(c0, c1, section, index):
            continue

        # 当事人区
        if section == "_party":
            prefix = _party_prefix(c0.text)
            if prefix:
                _tokenize_party_cell(c1, prefix, index)
            else:
                # 当事人区里非"角色"行（如执行类范本的"执行案号""担保方式"），
                # 退化为要素行处理，避免整格漏 token。
                slug = _slug(c0.text)
                if slug:
                    base = _unique_base(f"其他.{slug}")
                    _tokenize_element_cell(c1, base, index)
            continue

        # 要素区（claims / facts / 调解 / 其他）
        if section in ("claims", "facts", "调解", "其他"):
            slug = _slug(c0.text)
            if not slug:
                continue
            base = _unique_base(f"{section}.{slug}")
            _tokenize_element_cell(c1, base, index)
            continue

        # 其余区块（说明/证据清单）跳过

    # 正文具状人 / 日期
    _tokenize_signature(doc, index)

    doc.save(out_path)
    return index
