"""读 _build/manifest.json，把每个模板下载到 _build/raw/<序号>_<案由>.doc
（源文件实为老式 .doc，故存为 .doc 扩展名以便后续 Word 转换）。"""
import json
import os
import re
import time
import urllib.request

BUILD = os.path.join(os.path.dirname(__file__), "..", "..", "_build")
RAW = os.path.join(BUILD, "raw")


def safe(name: str) -> str:
    return re.sub(r"[\\/:*?\"<>|\s]+", "_", name)


def main() -> None:
    os.makedirs(RAW, exist_ok=True)
    with open(os.path.join(BUILD, "manifest.json"), encoding="utf-8") as f:
        items = json.load(f)
    ok, fail = 0, []
    for it in items:
        dst = os.path.join(RAW, f"{it['index']:02d}_{safe(it['name'])}.doc")
        if os.path.exists(dst):
            ok += 1
            continue
        try:
            req = urllib.request.Request(it["url"], headers={"User-Agent": "Mozilla/5.0"})
            with urllib.request.urlopen(req, timeout=120) as resp, open(dst, "wb") as out:
                out.write(resp.read())
            ok += 1
            time.sleep(0.3)
        except Exception as e:  # noqa: BLE001
            fail.append((it["index"], it["name"], str(e)))
    print(f"downloaded {ok}/{len(items)}")
    for idx, name, err in fail:
        print(f"  FAIL {idx} {name}: {err}")


if __name__ == "__main__":
    main()
