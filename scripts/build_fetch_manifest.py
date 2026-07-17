"""抓取要素式诉状范本目录页，提取 67 个要素式诉状模板的 (序号,案由,URL) → _build/manifest.json

页面结构（实际观察）：
  每条目占两个相邻 <p> 标签：
    <p><span ...>N、案由名称</span></p>
    <p><a href="//img*.chinacourt.cn/...docx">...</a></p>
  序号与案由名在 span 文本中，URL 在紧随的 <a> href 属性里。
"""
import json
import os
import re
import sys
import urllib.request

SOURCE_URL = "https://lx.wxfy.gov.cn/article/detail/2026/01/id/9147338.shtml"

# 匹配形如  N、案由名  的文本行（span 内容），支持 1-2 位数字
_NAME_RE = re.compile(r"^(\d{1,2})[、．.]\s*(.+)$")
# 匹配 .docx 的 href
_URL_RE = re.compile(r'href="([^"]*?\.docx)"', re.IGNORECASE)


def _normalize(url: str) -> str:
    if url.startswith("//"):
        return "https:" + url
    if url.startswith("http://"):
        return "https://" + url[len("http://"):]
    return url


def _strip_tags(s: str) -> str:
    """去掉 HTML 标签，只保留文本。"""
    return re.sub(r"<[^>]+>", "", s)


def parse_manifest(html: str) -> list[dict]:
    """从页面 HTML 中提取 (index, name, url) 列表。

    页面每条目占两个相邻 <p>…</p> 段落：
      段落 A 的纯文本形如 "1、离婚纠纷民事起诉状"
      段落 B 紧随其后，含 <a href="//img*.chinacourt.cn/...docx">
    """
    # 提取所有 <p>…</p> 内容（跨行也可以，但实际页面每 <p> 在一行）
    para_re = re.compile(r"<p\b[^>]*>(.*?)</p>", re.IGNORECASE | re.DOTALL)
    paras = [m.group(1) for m in para_re.finditer(html)]

    items = []
    for i, para in enumerate(paras):
        text = _strip_tags(para).strip()
        # 去掉 &nbsp; 和其他 HTML 实体
        text = re.sub(r"&\w+;", "", text).strip()
        m = _NAME_RE.match(text)
        if not m:
            continue
        idx_str, name = m.group(1), m.group(2).strip()
        # 在接下来最多 2 个段落里找 .docx URL
        for j in range(i + 1, min(i + 3, len(paras))):
            um = _URL_RE.search(paras[j])
            if um:
                url = _normalize(um.group(1))
                items.append({"index": int(idx_str), "name": name, "url": url})
                break

    return items


def fetch_html(url: str = SOURCE_URL) -> str:
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp:
        return resp.read().decode("utf-8", errors="replace")


def main() -> None:
    out_dir = os.path.join(os.path.dirname(__file__), "..", "..", "_build")
    os.makedirs(out_dir, exist_ok=True)
    html = fetch_html()
    with open(os.path.join(out_dir, "page.html"), "w", encoding="utf-8") as f:
        f.write(html)
    items = parse_manifest(html)
    with open(os.path.join(out_dir, "manifest.json"), "w", encoding="utf-8") as f:
        json.dump(items, f, ensure_ascii=False, indent=2)
    print(f"parsed {len(items)} items -> _build/manifest.json")
    if len(items) < 60:
        print(
            "WARNING: 条目数偏少，请核对正则与页面结构（见 _build/page.html）",
            file=sys.stderr,
        )


if __name__ == "__main__":
    main()
