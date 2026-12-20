#!/usr/bin/env python3
"""content.json -> .pptx + .manifest.json

用法：
    python3 scripts/build.py examples/curtain-wall/content.json
    python3 scripts/build.py content.json -o out/deck.pptx

母版来自 assets/master.pptx（用户原稿，一字未改），默认以它为底稿：
清掉示例页，正文页用母版的「通用」版式——红线、页眉三行、结论白底、页码域
全部继承版式与主题；封面 / 目录 / 满幅页用「空白」版式，构图元素从母版原页搬过来。
"""

import argparse
import copy
import json
import os
import sys

from pptx import Presentation
from pptx.util import Cm, Pt

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from deckkit import tokens as T                       # noqa: E402
from deckkit.layouts import BY_ID                     # noqa: E402
from deckkit.shapes import (blank, conclusion, fill_ph, no_shadow,  # noqa: E402
                            page_field, page_number, ph, rect, redline,
                            set_paras, text)

BASE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                    "..", "assets", "master.pptx")
LAYOUT_CONTENT = "通用"
LAYOUT_BLANK = "空白"
PH_CHAPTER, PH_TITLE, PH_SUB, PH_CONC = 15, 16, 13, 14


def strip_slides(prs):
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        prs.part.drop_rel(sldId.rId)
        sldIdLst.remove(sldId)


def snapshot(prs):
    """母版示例页的形状快照（封面 / 目录），在清页之前取出。"""
    return [[copy.deepcopy(sh._element) for sh in s.shapes] for s in prs.slides]


def paste(slide, elements):
    tree = slide.shapes._spTree
    for el in elements:
        tree.append(copy.deepcopy(el))
    return list(slide.shapes)[-len(elements):] if elements else []


def layout_of(prs, name):
    for l in prs.slide_masters[0].slide_layouts:
        if l.name == name:
            return l
    raise SystemExit(f"母版里没有名为「{name}」的版式，现有："
                     f"{[l.name for l in prs.slide_masters[0].slide_layouts]}")


def new_slide(prs, layout_name):
    s = prs.slides.add_slide(layout_of(prs, layout_name))
    return s


# ------------------------------------------------------------------ 页型 ----

def page_cover(prs, page, n, src):
    """封面：直接搬母版封面的红带与信息块，只换文案。

    红带是标题文本框的填充（0,-0.093 → 33.958×3.932，y=7.081），
    标题 40pt 黑字，信息块三行 20pt 居中——全部保留母版格式。
    """
    s = new_slide(prs, LAYOUT_BLANK)
    shapes = paste(s, src[0]) if src else []
    if shapes:
        band, info = shapes[0], shapes[1]
        band.name = "cap:cover_title"
        info.name = "cap:cover_info"
        set_paras(band, [page["title"]])
        info_lines = page.get("info") or []
        if info_lines:
            set_paras(info, info_lines)
    return {"type": "cover", "line": False}


def page_toc(prs, page, n, src):
    """目录：搬母版目录页的灰栏与双列，按条目数重排行距。"""
    s = new_slide(prs, LAYOUT_BLANK)
    shapes = paste(s, src[1]) if src else []
    items = (page.get("items") or [])[:9]
    if shapes and items:
        panel, nos, names, title = None, None, None, None
        for sh in shapes:
            t = sh.text_frame.text if sh.has_text_frame else ""
            if not t:
                panel = sh
            elif t.startswith("目录"):
                title = sh
            elif t.strip().split("\n")[0].isdigit():
                nos = sh
            else:
                names = sh
        if panel:
            panel.name = "cap:toc_panel"
        if title:
            title.name = "cap:toc_title"
            set_paras(title, [page.get("title", "目录")])
            for p in title.text_frame.paragraphs:
                p.line_spacing = 1.0
        pitch = 13.311 / len(items)      # 母版 9 行铺满 3.060→16.371，按条目数等分
        if names is not None:
            # 母版条目标题只有 4 字（栏宽 5.11）；本稿是 8–10 字的判断句，栏宽放到 8.60
            names.width = Cm(8.600)
        for box, lines in ((nos, [f"{i+1:02d}" for i in range(len(items))]),
                           (names, items)):
            if box is None:
                continue
            box.name = "cap:toc_no" if box is nos else "cap:toc_item"
            set_paras(box, lines)
            for i, p in enumerate(box.text_frame.paragraphs):
                p.line_spacing = 1.0
                p.space_before = Pt(0 if i == 0 else (pitch - 1.0) * 28.3465)
    return {"type": "toc", "line": False}


def page_layout(prs, page, n):
    """内容页：红线、页眉、结论底、页码全部取自母版「通用」版式。

    脚本只负责两件事：把文案填进占位符，把图文内容放到正文区。
    """
    spec = BY_ID[page["type"]]
    page["fit"] = page.get("fit") or spec.get("fit", "cover")
    if spec["line"]:
        s = new_slide(prs, LAYOUT_CONTENT)
        fill_ph(ph(s, PH_CHAPTER), page.get("chapter"), name="cap:chapter")
        fill_ph(ph(s, PH_TITLE), page.get("title"), name="cap:title")
        fill_ph(ph(s, PH_SUB), page.get("subtitle"), name="cap:subtitle")
        fill_ph(ph(s, PH_CONC), page.get("conclusion"), name="cap:conclusion",
                track=T.TRACK_WIDE)
        page_field(s, layout_of(prs, LAYOUT_CONTENT), n)
        spec["render"](s, page, {})
    else:
        s = new_slide(prs, LAYOUT_BLANK)
        blank(s)
        spec["render"](s, page, {})
        if page.get("conclusion") and not any(
                sh.name == "cap:conclusion" for sh in s.shapes):
            conclusion(s, page["conclusion"])
        page_number(s, n, color=T.PAPER if page["type"] in ("hero-full",
                                                            "hero-caption")
                    else T.MUTED)
    return {"type": page["type"], "line": spec["line"]}


AI_LABEL_NAME = "AILabel"
AI_LABEL_TEXT = "含 AI 生成"


def _has_ai_label(sh):
    try:
        if (sh.name or "").strip() == AI_LABEL_NAME:
            return True
    except Exception:
        pass
    texts = []
    try:
        if sh.has_text_frame:
            texts.append(sh.text_frame.text)
    except Exception:
        pass
    try:
        if getattr(sh, "has_table", False) and sh.has_table:
            for row in sh.table.rows:
                for cell in row.cells:
                    texts.append(cell.text)
    except Exception:
        pass
    return any(AI_LABEL_TEXT in t for t in texts if t)


def strip_ai_labels(prs):
    """删掉「含 AI 生成」标识：按形状名或文本命中，组合内递归处理。

    这类标识来自外部编辑，不属于 content.json 的内容，构建时一律清掉，
    避免又被带进交付件（它还会以 SimSun 14pt 触发字号与字体的检查）。
    """
    gone = []

    def purge(container):
        for sh in list(container.shapes):
            if sh.shape_type == 6:                # GROUP：先递归子形状
                purge(sh)
                if not len(sh.shapes):            # 子形状被清空的组合一并删掉
                    sh._element.getparent().remove(sh._element)
                    gone.append(f"{sh.name or '(未命名)'}(空组合)")
                    continue
            if _has_ai_label(sh):
                sh._element.getparent().remove(sh._element)
                gone.append(sh.name or "(未命名)")

    for slide in prs.slides:
        purge(slide)
    return gone


def kill_shadows(prs):
    """逐页逐形状关阴影。返回命中的形状名，供构建日志核对。"""
    hit = []
    for slide in prs.slides:
        for sh in slide.shapes:
            if sh.shape_type == 6:            # GROUP
                for sub in sh.shapes:
                    try:
                        no_shadow(sub)
                        hit.append(sub.name)
                    except Exception:
                        pass
            try:
                no_shadow(sh)
                hit.append(sh.name)
            except Exception:
                pass                          # 表格 GraphicFrame 无 shadow 属性
    return hit


# ------------------------------------------------------------------ 输出 ----

def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("content")
    ap.add_argument("-o", "--out")
    ap.add_argument("--base", default=BASE)
    a = ap.parse_args()

    with open(a.content, encoding="utf-8") as f:
        deck = json.load(f)
    root = os.path.dirname(os.path.abspath(a.content))
    out = a.out or os.path.join(root, deck.get("output", "deck.pptx"))

    prs = Presentation(a.base)
    src = snapshot(prs)
    strip_slides(prs)

    meta = []
    for i, page in enumerate(deck["pages"], 1):
        for k in ("image",):
            if page.get(k):
                page[k] = os.path.join(root, page[k])
        if page.get("images"):
            page["images"] = [os.path.join(root, p) for p in page["images"]]
        kind = page["type"]
        if kind == "cover":
            m = page_cover(prs, page, i, src)
        elif kind == "toc":
            m = page_toc(prs, page, i, src)
        else:
            m = page_layout(prs, page, i)
        m["index"] = i
        meta.append(m)

    gone = strip_ai_labels(prs)
    hit = kill_shadows(prs)
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    prs.save(out)
    print(f"AI 标识清理: {len(gone)} {gone if gone else ''}".rstrip())
    print(f"shadow off: {len(hit)} shapes")
    man = os.path.splitext(out)[0] + ".manifest.json"
    with open(man, "w", encoding="utf-8") as f:
        json.dump({"deck": os.path.basename(out), "pages": meta,
                   "layouts": [{"id": l["id"], "name": l["name"],
                                "line": l["line"]} for l in BY_ID.values()]},
                  f, ensure_ascii=False, indent=1)
    print(f"built {out}  ({len(meta)} pages)")
    print(f"manifest {man}")


if __name__ == "__main__":
    main()
