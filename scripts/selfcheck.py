#!/usr/bin/env python3
"""Skill 自检：扫本仓库自己的文字有没有路线图口气。

判据与 lint.py 同一套正则（writing.md 16–20 条），只是扫描对象从 pptx 换成
Skill 自身的 md / py / json 文件。生成稿用 lint.py，Skill 用这个。

豁免两类，其余一律算命中：
  1) Markdown 表格行（以 | 开头）——禁用词表本身就是表格，必须写出这些词；
  2) 行内含 selfcheck:ok 标记——指认规则的地方（正则定义、规则原文）。

用法：
    python3 scripts/selfcheck.py            # 扫仓库根（本文件的上一级）
    python3 scripts/selfcheck.py --root DIR

退出码：0 干净；1 有命中。
"""

import argparse
import json
import os
import re
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from lint import BANNED_SEQ                     # noqa: E402 同一套规则，不重复维护

EXTS = (".md", ".py", ".json")
SKIP_DIRS = {"preview", "__pycache__", ".git", "node_modules"}
MARKER = "selfcheck:ok"


def allowed(line):
    s = line.lstrip()
    return s.startswith("|") or MARKER in line


def scan(root):
    hits = []
    for dirpath, dirnames, filenames in os.walk(root):
        dirnames[:] = [d for d in dirnames if d not in SKIP_DIRS]
        for fn in filenames:
            if not fn.endswith(EXTS):
                continue
            path = os.path.join(dirpath, fn)
            rel = os.path.relpath(path, root)
            try:
                lines = open(path, encoding="utf-8").read().splitlines()
            except (UnicodeDecodeError, OSError):
                continue
            for no, line in enumerate(lines, 1):
                if allowed(line):
                    continue
                for label, pat in BANNED_SEQ:
                    m = re.search(pat, line)
                    if m:
                        hits.append({"file": rel, "line": no,
                                     "phrase": m.group(0).strip("，、：。； "),
                                     "rule": label,
                                     "text": line.strip()[:80]})
                        break
    return hits


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--root", default=os.path.join(
        os.path.dirname(os.path.abspath(__file__)), ".."))
    ap.add_argument("--json", dest="json_out")
    a = ap.parse_args()

    hits = scan(os.path.abspath(a.root))
    receipt = {"root": os.path.abspath(a.root), "files_scanned": True,
               "hits": hits, "count": len(hits), "pass": not hits}
    text = json.dumps(receipt, ensure_ascii=False, indent=1)
    if a.json_out:
        with open(a.json_out, "w", encoding="utf-8") as f:
            f.write(text)
        print(f"{len(hits)} 处命中  → {'PASS' if not hits else 'FAIL'}"
              f"  收据：{a.json_out}")
    else:
        for h in hits:
            print(f"{h['file']}:{h['line']}  「{h['phrase']}」（{h['rule']}）")
            print(f"    {h['text']}")
        print(f"\n{len(hits)} 处命中  → {'PASS' if not hits else 'FAIL'}")
    return 0 if not hits else 1


if __name__ == "__main__":
    sys.exit(main())
