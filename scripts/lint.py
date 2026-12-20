#!/usr/bin/env python3
"""汇报稿体检。只读 pptx，不改文件，输出 JSON 收据。

用法：
    python3 scripts/lint.py deck.pptx
    python3 scripts/lint.py deck.pptx --manifest deck.manifest.json --json out.json

退出码：0 全过；1 有 error；2 文件读不了。
判据全部来自 references/template.md 与 SKILL.md 的八条底线。
"""

import argparse
import json
import os
import re
import sys
import unicodedata

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.util import Emu

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from deckkit import metrics as M          # noqa: E402
from deckkit import tokens as T          # noqa: E402

# ---- 判据 ----------------------------------------------------------------
SIZES = set(T.SIZES)
# 字号只能出现在指定角色上，防止「用 32pt 冒充标题」
SIZE_ROLE = {
    40: {"cap:cover_title"},
    33.25: {"cap:toc_title"},
    32: {"cap:chapter", "cap:statement", "cap:chapter_big"},
    20: {"cap:title", "cap:toc_no", "cap:toc_item", "cap:cover_info", "cap:label"},
    18: {"cap:subtitle", "cap:lead", "cap:label"},
    16: {"cap:conclusion", "cap:body", "cap:statement"},
    14: {"cap:caption", "cap:page", "cap:table"},
}
CHAR_MAX = {
    "cap:conclusion": 26, "cap:title": 19, "cap:subtitle": 12,
    "cap:lead": 60, "cap:body": 60, "cap:caption": 42,
    "cap:statement": 24, "cap:cover_title": 14,
}
PAGE_CHAR_MAX = 400
BANNED = ["打造", "赋能", "抓手", "闭环", "生态", "一站式", "全方位", "深度融合",
          "助力", "引领", "全面提升", "进一步", "具有重要意义", "新高度",
          "新篇章", "矩阵式", "组合拳"]
# 路线图口气：词义不空，空在结构（writing.md 16–20）。删掉不丢信息，就该删。
BANNED_SEQ = [
    ("下一步", r"下一步"),                  # selfcheck:ok
    ("接下来", r"接下来"),                  # selfcheck:ok
    ("后续我们将", r"后续\s*(?:我们|将|会|工作|计划|安排)"),  # selfcheck:ok
    # 分点腔：句首或标点后的序数词；「最后一道工序」这类真序数放行
    ("首先／其次／最后分点", r"(?:^|[。；！？，、\n])\s*(?:首先|其次|再者|最后(?!一|二|三|两|几|这|那|的))"),  # selfcheck:ok
    ("最后我想说", r"最后\s*(?:我|我们)?\s*(?:还)?\s*想?\s*说"),  # selfcheck:ok
]
TITLE_BAD_TAIL = ("概述", "简介", "分析", "研究", "设计", "方案", "介绍", "总结",
                  "情况", "说明", "探讨", "汇报", "思考", "梳理", "复盘", "的")
TITLE_VERB = ("是", "应", "需", "须", "宜", "要", "不", "无", "让", "把", "由",
              "决定", "取决", "反推", "避开", "收敛", "拆", "压", "救", "写",
              "说清", "统一", "控制", "降低", "提高", "减少", "保证", "避免",
              "取消", "移到", "上移", "下移", "留", "落", "对齐", "错开", "归零",
              "定", "谈", "做", "分", "排", "算", "改", "换", "减", "增",
              "只", "越", "先", "再", "才", "就", "从", "到", "守", "放")
TOL = 0.03          # cm


def emoji(ch):
    o = ord(ch)
    return (0x1F300 <= o <= 0x1FAFF or 0x2600 <= o <= 0x27BF
            or o in (0xFE0F, 0x2B50, 0x2705))


def c(v):
    return round(Emu(v).cm, 3)


def issue(code, msg, shape=None):
    return {"code": code, "msg": msg, **({"shape": shape} if shape else {})}


# ---- 页级检查 ------------------------------------------------------------

def check_canvas(page, ctx):
    prs = ctx["prs"]
    out = []
    if abs(c(prs.slide_width) - T.CANVAS_W) > TOL or \
       abs(c(prs.slide_height) - T.CANVAS_H) > TOL:
        out.append(issue("canvas", f"画幅 {c(prs.slide_width)}×{c(prs.slide_height)}cm，"
                                   f"应为 {T.CANVAS_W}×{T.CANVAS_H}cm（16:9）"))
    return out


def check_sizes(page, ctx):
    out = []
    for r in page["runs"]:
        if not r["text"].strip():
            continue
        if r["size"] is None:
            out.append(issue("size-missing",
                             f"「{r['text'][:12]}」没有显式字号，禁止继承", r["shape"]))
            continue
        if r["size"] not in SIZES:
            out.append(issue("size-whitelist",
                             f"「{r['text'][:12]}」用了 {r['size']}pt，"
                             f"白名单只有 {T.SIZES}", r["shape"]))
        elif r["shape"] not in SIZE_ROLE.get(r["size"], set()):
            out.append(issue("size-role",
                             f"{r['shape']} 不该用 {r['size']}pt"
                             f"（限 {sorted(SIZE_ROLE.get(r['size'], []))}）",
                             r["shape"]))
    return out


def check_fonts(page, ctx):
    out = []
    for r in page["runs"]:
        if not r["text"].strip():
            continue
        if r["latin"] and r["latin"] != T.FONT_LATIN and not r["latin"].startswith("+"):
            if r["latin"] != r["ea"]:      # 数字随中文走（模板本就这样），不算混排
                out.append(issue("font-latin", f"西文字体 {r['latin']}，应为 Arial",
                                 r["shape"]))
        if r["ea"] and r["ea"] != T.FONT_EA and not r["ea"].startswith("+"):
            out.append(issue("font-ea", f"中文字体 {r['ea']}，应为 {T.FONT_EA}", r["shape"]))
        if not r["ea"]:
            out.append(issue("font-ea-missing",
                             "没写中文字体，导出可能回落宋体", r["shape"]))
    return out


def check_redline(page, ctx):
    """红线可以画在页上，也可以由版式带下来；两种情况都核几何。"""
    out = []
    lines = [s for s in page["shapes"] if s["name"] == "cap:redline"]
    ll = page.get("layout_line")
    need = ctx["line"]
    if need and not lines and not ll:
        out.append(issue("redline-missing", "正文页缺红线（页上没有，版式也没带）"))
    if not need and lines:
        out.append(issue("redline-extra", "此页型不应有红线（封面/目录/满幅/章节/结尾）"))
    if not need and ll and page.get("type") not in ("cover", "toc"):
        pass                                    # 满幅页用「空白」版式，不会带线
    for ln in lines:
        if abs(ln["box"][1] - T.LINE_Y) > TOL:
            out.append(issue("redline-y", f"红线 y={ln['box'][1]}cm，应为 {T.LINE_Y}",
                             "cap:redline"))
        if abs(ln["w_pt"] - T.LINE_W_PT) > 0.2:
            out.append(issue("redline-w", f"红线 {ln['w_pt']}pt，应为 3pt", "cap:redline"))
        if (ln["color"] or "").upper() != T.RED:
            out.append(issue("redline-color", f"红线颜色 {ln['color']}，应为 #C00000",
                             "cap:redline"))
        if ln["box"][0] > TOL or abs(ln["box"][2] - T.CANVAS_W) > 0.1:
            out.append(issue("redline-span", "红线未通栏（0 → 33.867cm）", "cap:redline"))
    if need and not lines and ll:
        # 版式带下来的红线，同样要合模板：y / 粗细 / 颜色 / 通栏
        if abs(ll["y"] - T.LINE_Y) > TOL:
            out.append(issue("redline-y", f"版式红线 y={ll['y']}cm，应为 {T.LINE_Y}",
                             f"layout:{page.get('layout')}"))
        if abs(ll["pt"] - T.LINE_W_PT) > 0.2:
            out.append(issue("redline-w", f"版式红线 {ll['pt']}pt，应为 3pt",
                             f"layout:{page.get('layout')}"))
        if (ll["color"] or "").upper() != T.RED:
            out.append(issue("redline-color", f"版式红线颜色 {ll['color']}，应为 #C00000",
                             f"layout:{page.get('layout')}"))
        if ll["x"] > TOL or abs(ll["w"] - T.CANVAS_W) > 0.1:
            out.append(issue("redline-span", "版式红线未通栏", f"layout:{page.get('layout')}"))
    return out


def check_images(page, ctx):
    out = []
    for p in page["pics"]:
        top = p["box"][1]
        if ctx["line"] and top < T.IMG_TOP - TOL:
            if top > T.LINE_Y - 0.06:
                out.append(issue("image-cross-line",
                                 f"图片顶边 {top}cm 与红线相交（下限 {T.IMG_TOP}）",
                                 p["name"]))
            else:
                out.append(issue("image-over-line",
                                 f"图片顶边 {top}cm 越到红线以上（下限 {T.IMG_TOP}）",
                                 p["name"]))
        w, h = p["box"][2], p["box"][3]
        cl, ct, cr, cb = p["crop"]          # crop 顺序：左 上 右 下
        keep = (1 - cl - cr) * (1 - ct - cb)
        if (1 - cl - cr) <= 0 or (1 - ct - cb) <= 0:
            out.append(issue("image-crop", "裁切比例异常", p["name"]))
            continue
        # 判定不拉伸：框的宽高比 == 被保留的那块原图的宽高比
        shown = w / h
        real = (p["px"][0] * (1 - cl - cr)) / (p["px"][1] * (1 - ct - cb))
        if abs(shown / real - 1) > 0.01:
            out.append(issue("image-stretch",
                             f"图片被拉伸：框比 {shown:.2f}，原图可见区比 {real:.2f}"
                             f"（裁切保留 {keep:.0%}）", p["name"]))
    return out


def scan_seq(low, shape):
    """路线图口气扫描；同一句只报一次，避免被两条正则重复命中。"""
    out, spans = [], []
    for label, pat in BANNED_SEQ:
        for m in re.finditer(pat, low):
            s, e = m.span()
            if any(s >= a and e <= b for a, b in spans):
                continue
            spans.append((s, e))
            out.append(issue("banned-word",
                             f"路线图口气「{low[s:e].strip('，、：。； ')}」（{label}）："
                             f"改写为动作＋负责人＋时间，或删", shape))
    return out


def check_ai_label(page, ctx):
    """「含 AI 生成」标识：提示级，不算 error。要保留就保留，只是别用 SimSun 14pt。"""
    out = []
    for sh in page["shapes"]:
        name = (sh.get("name") or "")
        txt = sh.get("text") or ""
        if name.strip() == "AILabel" or "含 AI 生成" in txt:
            out.append({"code": "ai-label", "level": "warn",
                        "msg": "存在「含 AI 生成」标识（build.py 会清掉；如确需保留，"
                               "改用微软雅黑、按页码字号）",
                        "shape": name})
    return out


def check_text(page, ctx):
    out = []
    total = 0
    for sh in page["shapes"]:
        txt = sh["text"].strip()
        if not txt:
            continue
        total += len(txt)
        cap = CHAR_MAX.get(sh["name"])
        if cap and len(txt) > cap:
            out.append(issue("char-budget",
                             f"{sh['name']} {len(txt)} 字 > 上限 {cap}，请退回改写",
                             sh["name"]))
        runs = [r for r in page["runs"] if r["shape"] == sh["name"]]
        if runs:
            size = runs[0]["size"] or 16
            ls = sh["ls"]
            if isinstance(ls, tuple):               # 绝对行距（Pt）换算成倍数
                ls = ls[1] / size
            # 占位符没写行距时，按母版默认 100%（不是脚本正文的 1.5 倍）
            ls = ls or (1.0 if sh.get("ph") is not None else T.LS_BODY)
            need = 0
            avail = sh["box"][3]
            per = size * 0.03528 * ls * 1.02
            for line in txt.split("\n"):            # 逐段估算，高度依次扣减
                h = max(1, M.lines(line, sh["box"][2], size)) * per
                if h > avail + 0.03:
                    need += max(1, round((h - avail) / per))
                avail -= h
            if need:
                out.append(issue("overflow",
                                 f"{sh['name']} 约溢出 {need} 行（{size}pt，"
                                 f"行距 {round(ls, 2)}）", sh["name"]))
        low = unicodedata.normalize("NFKC", txt)
        for w in BANNED:
            if w in low:
                out.append(issue("banned-word", f"禁用词「{w}」", sh["name"]))
        out.extend(scan_seq(low, sh["name"]))
    # 禁用词与 emoji 扫到 run 级，表格单元格也算
    for r in page["runs"]:
        t = r["text"].strip()
        if not t:
            continue
        low = unicodedata.normalize("NFKC", t)
        for w in BANNED:
            if w in low:
                out.append(issue("banned-word", f"禁用词「{w}」", r["shape"]))
        out.extend(scan_seq(low, r["shape"]))
        for ch in t:
            if emoji(ch):
                out.append(issue("emoji", f"emoji {ch} 不要出现在汇报稿", r["shape"]))
                break
    if total > PAGE_CHAR_MAX:
        out.append(issue("page-char", f"本页 {total} 字 > {PAGE_CHAR_MAX}，拆页"))
    return out


def check_title(page, ctx):
    out = []
    for sh in page["shapes"]:
        if sh["name"] not in ("cap:title", "cap:statement", "cap:cover_title"):
            continue
        t = sh["text"].strip().rstrip("。")
        if not t:
            continue
        if sh["name"] != "cap:cover_title":
            if len(t) < 6:
                out.append(issue("title-short", f"「{t}」太短，写不成判断", sh["name"]))
            if t.endswith(TITLE_BAD_TAIL):
                out.append(issue("title-noun",
                                 f"「{t}」是名词短语，改写成带判断的句子", sh["name"]))
            if not any(v in t for v in TITLE_VERB):
                out.append(issue("title-no-claim",
                                 f"「{t}」读不出结论，缺少判断动词", sh["name"]))
    return out


def check_conclusion_style(page, ctx):
    out = []
    for sh in page["shapes"]:
        if sh["name"] != "cap:conclusion":
            continue
        runs = [r for r in page["runs"] if r["shape"] == sh["name"]]
        if not runs:
            continue
        r = runs[0]
        if r["size"] != T.SZ_CONC:
            out.append(issue("conc-size", f"结论 {r['size']}pt，应为 16pt", sh["name"]))
        if not r["bold"]:
            out.append(issue("conc-bold", "结论未加粗", sh["name"]))
        if (r["color"] or "").upper() != T.RED:
            out.append(issue("conc-color", "结论不是 #C00000", sh["name"]))
        if abs((r["track"] or 0) - T.TRACK_WIDE) > 0.11:
            out.append(issue("conc-track", f"结论字距 {r['track']}，应为 1.5 字距",
                             sh["name"]))
        if sh["alpha"] is None or sh["alpha"] < T.CONC_ALPHA - 0.02:
            out.append(issue("conc-plate",
                             f"结论白底 {sh['alpha']}，低于 45%，压图会读不清",
                             sh["name"]))
    return out


# ---- 跨页检查 ------------------------------------------------------------

def check_page_numbers(pages, ctx):
    """封面不编号；自首个编号页起逐页 +1，且页码 = 物理页序。"""
    out = []
    first = None
    for p in pages:
        n = [s["text"].strip() for s in p["shapes"] if s["name"] == "cap:page"]
        if p["type"] == "cover":
            if n:
                out.append(issue("page-on-cover", "封面不编号", "cap:page"))
            continue
        val = int(n[0]) if n and n[0].isdigit() else None
        if first is None:
            if val is None:
                continue                    # 目录可以不编号，允许
            first = (p["index"], val)
            if val != p["index"]:
                out.append(issue("page-offset",
                                 f"首页码 {val} ≠ 物理页序 {p['index']}"))
        elif val is None:
            out.append(issue("page-missing", f"第 {p['index']} 页缺页码", "cap:page"))
        elif val != p["index"]:
            out.append(issue("page-seq",
                             f"第 {p['index']} 页页码为 {val}，应等于页序"))
    if first is None and len(pages) > 1:
        out.append(issue("page-none", "全文没有页码，无法编号连续"))
    return out


def check_layouts(pages, ctx):
    out = []
    seq = [p["type"] for p in pages]
    run = 1
    for i in range(1, len(seq)):
        if seq[i] == seq[i - 1] and seq[i] not in ("cover", "toc"):
            run += 1
            if run >= 3:
                out.append(issue("layout-repeat",
                                 f"第 {i-1}–{i+1} 页连续用「{seq[i]}」，请换版式",
                                 seq[i]))
        else:
            run = 1
    return out


def check_manifest(pages, ctx):
    man = ctx.get("manifest")
    if not man:
        return [{"code": "manifest-missing", "level": "warn",
                 "msg": "没有 manifest，版式名与页型只能按形状推断"}]
    out = []
    if len(man["pages"]) != len(pages):
        out.append(issue("manifest-pages",
                         f"manifest {len(man['pages'])} 页，文件 {len(pages)} 页"))
    for m, p in zip(man["pages"], pages):
        if m["type"] != p["type"]:
            out.append(issue("manifest-type",
                             f"第 {p['index']} 页版式 {p['type']} ≠ manifest {m['type']}"))
    return out


# ---- 读文件 --------------------------------------------------------------

A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def theme_fonts(prs):
    """主题的次要 / 主要字体，用于把 +mn-ea 这类引用解成真实字体名。"""
    out = {"+mn-lt": "Arial", "+mn-ea": "微软雅黑",
           "+mj-lt": "Arial", "+mj-ea": "微软雅黑"}
    try:
        m = prs.slide_masters[0]
        th = m.part.part_related_by(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme")
        x = th.blob.decode("utf-8")
        for tag, key in (("a:minorFont", "mn"), ("a:majorFont", "mj")):
            seg = x[x.find("<%s>" % tag):]
            seg = seg[:seg.find("</%s>" % tag)]
            for attr, kind in (("latin", "lt"), ("ea", "ea")):
                v = re.search(r'<a:%s typeface="([^"]*)"' % attr, seg)
                if v and v.group(1):
                    out["+%s-%s" % (key, kind)] = v.group(1)
    except Exception:
        pass
    return out


SCHEME_HEX = {"TEXT_1": "000000", "BACKGROUND_1": "FFFFFF",
              "DARK_1": "000000", "LIGHT_1": "FFFFFF",
              "TEXT_2": "44546A", "BACKGROUND_2": "E7E6E6"}


def run_color(font):
    """取颜色；主题色（tx1 / bg1）按主题映射成十六进制，取不到就返回 None。"""
    try:
        c = font.color
        if c is None or c.type is None:
            return None
        try:
            return str(c.rgb).upper()
        except Exception:
            pass
        name = str(c.theme_color).split(".")[-1].upper()
        return SCHEME_HEX.get(name)
    except Exception:
        return None


def master_body_size(prs):
    """母版 bodyStyle 第 1 级的字号：占位符没写字号时的最终依据。"""
    try:
        x = prs.slide_masters[0]._element.xml
        seg = x[x.find("<p:bodyStyle>"):]
        lvl = seg[seg.find("<a:lvl1pPr"):]
        lvl = lvl[:lvl.find("</a:lvl1pPr>")]
        m = re.search(r'sz="(\d+)"', lvl)
        return int(m.group(1)) / 100 if m else None
    except Exception:
        return None


def layout_props(lay, idx, fonts):
    """版式里同 idx 占位符的第 1 级默认字符格式；没有的都返回 None。"""
    if lay is None or idx is None:
        return {}
    for p in lay.placeholders:
        if p.placeholder_format.idx != idx:
            continue
        lst = p._element.find(qn("p:txBody"))
        if lst is None:
            return {}
        lvl = lst.find(".//" + A + "lvl1pPr/" + A + "defRPr")
        if lvl is None:
            lvl = p._element.find(".//" + A + "defRPr")
        if lvl is None:
            return {}
        props = {"size": int(lvl.get("sz")) / 100 if lvl.get("sz") else None,
                 "bold": lvl.get("b") == "1" if lvl.get("b") is not None else None,
                 "track": int(lvl.get("spc")) / 100 if lvl.get("spc") else None,
                 "color": None, "latin": None, "ea": None}
        clr = lvl.find(".//" + A + "srgbClr")
        if clr is not None:
            props["color"] = clr.get("val").upper()
        for tag in ("latin", "ea"):
            f = lvl.find(A + tag)
            if f is not None:
                v = f.get("typeface") or ""
                props[tag] = fonts.get(v, v) or None
        return props
    return {}


def layout_alpha(lay, idx):
    if lay is None or idx is None:
        return None
    for p in lay.placeholders:
        if p.placeholder_format.idx == idx:
            xml = p._element.xml
            if "<a:alpha" in xml:
                return int(xml.split('<a:alpha val="')[1].split('"')[0]) / 100000
    return None


def layout_line(lay):
    """版式自带的红线：y / 粗细 / 颜色 / 通栏，全部按模板实测核对。"""
    if lay is None:
        return None
    for sh in lay.shapes:
        if sh.shape_type != MSO_SHAPE_TYPE.LINE:
            continue
        try:
            return {"y": c(sh.top), "x": c(sh.left), "w": c(sh.width),
                    "pt": round(sh.line.width.pt, 2),
                    "color": str(sh.line.color.rgb).upper()}
        except Exception:
            return None
    return None


def read_deck(path, manifest_path):
    prs = Presentation(path)
    man = None
    if manifest_path and os.path.exists(manifest_path):
        with open(manifest_path, encoding="utf-8") as f:
            man = json.load(f)
    types = {p["index"]: p for p in (man["pages"] if man else [])}

    pages = []
    fonts = theme_fonts(prs)
    body_sz = master_body_size(prs)
    for i, s in enumerate(prs.slides, 1):
        shapes, runs, pics = [], [], []
        lay = s.slide_layout
        for sh in s.shapes:
            idx = None
            try:
                if sh.is_placeholder:
                    idx = sh.placeholder_format.idx
            except Exception:
                idx = None
            inh = layout_props(lay, idx, fonts) if idx is not None else {}
            box = [c(sh.left), c(sh.top), c(sh.width), c(sh.height)]
            alpha = None
            try:
                if sh.fill.type is not None and sh.fill.type == 1:
                    xml = sh.fill.fore_color._xFill.xml
                    if "<a:alpha" in xml:
                        alpha = int(xml.split('<a:alpha val="')[1].split('"')[0]) / 100000
            except Exception:
                pass
            if alpha is None and idx is not None:
                alpha = layout_alpha(lay, idx)          # 白底来自版式占位符
            ls = None
            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    if para.line_spacing:
                        v = para.line_spacing
                        ls = ("pt", v.pt) if hasattr(v, "pt") else float(v)
                        break
            item = {"name": sh.name, "box": box,
                    "text": sh.text_frame.text if sh.has_text_frame else "",
                    "alpha": alpha, "w_pt": 0.0, "color": None, "ls": ls,
                    "ph": idx, "inherited": bool(inh)}
            if sh.shape_type == MSO_SHAPE_TYPE.LINE:
                try:
                    item["w_pt"] = round(sh.line.width.pt, 2)
                    item["color"] = str(sh.line.color.rgb)
                except Exception:
                    pass
            shapes.append(item)

            if sh.has_text_frame:
                for para in sh.text_frame.paragraphs:
                    for r in para.runs:
                        rPr = r.font._rPr
                        ea = rPr.find(
                            "{http://schemas.openxmlformats.org/drawingml/2006/main}ea")
                        size = round(r.font.size.pt, 2) if r.font.size else None
                        bold = r.font.bold
                        color = run_color(r.font)
                        latin = r.font.name
                        ea_name = ea.get("typeface") if ea is not None else None
                        src = "run"
                        if size is None or ea_name is None:
                            # 占位符没写字号 / 字体：按版式 → 母版 → 主题继承链取值
                            if inh:
                                src = "layout:%s#%s" % (lay.name, idx)
                                if size is None:
                                    size = inh.get("size") or body_sz
                                if bold is None:
                                    bold = inh.get("bold")
                                if color is None:
                                    color = inh.get("color")
                                if latin is None:
                                    latin = inh.get("latin")
                                if ea_name is None:
                                    ea_name = inh.get("ea")
                            if ea_name is None:
                                ea_name = fonts.get("+mn-ea")
                                src = src if src != "run" else "theme"
                            if latin is None:
                                latin = fonts.get("+mn-lt")
                        runs.append({
                            "shape": sh.name, "text": r.text,
                            "size": size,
                            "bold": bool(bold),
                            "color": color,
                            "latin": latin,
                            "ea": ea_name,
                            "track": int(rPr.get("spc", "0")) / 100
                            if rPr.get("spc") else (inh.get("track") or 0),
                            "src": src,
                        })
            if getattr(sh, "has_table", False):
                for row in sh.table.rows:
                    for cell in row.cells:
                        for para in cell.text_frame.paragraphs:
                            for r in para.runs:
                                runs.append({"shape": "cap:table", "text": r.text,
                                             "size": round(r.font.size.pt, 2)
                                             if r.font.size else None,
                                             "bold": bool(r.font.bold),
                                             "color": None, "latin": T.FONT_LATIN,
                                             "ea": T.FONT_EA, "track": 0})

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                img = sh.image
                pics.append({"name": sh.name, "box": box, "px": img.size,
                             "crop": [sh.crop_left, sh.crop_top,
                                      sh.crop_right, sh.crop_bottom]})

        meta = types.get(i, {})
        ptype = meta.get("type")
        if ptype is None:                       # 无 manifest 时按形状推断
            names = {x["name"] for x in shapes}
            ptype = ("toc" if "cap:toc_item" in names else
                     "cover" if "cap:cover_band" in names else
                     "layout")
        pages.append({"index": i, "type": ptype,
                      "layout": lay.name, "layout_line": layout_line(lay),
                      "line": bool(meta.get("line",
                                            any(x["name"] == "cap:redline" for x in shapes))),
                      "shapes": shapes, "runs": runs, "pics": pics})
    return prs, pages, man


PAGE_CHECKS = [check_canvas, check_sizes, check_fonts, check_redline,
               check_images, check_text, check_title, check_conclusion_style,
               check_ai_label]
DECK_CHECKS = [check_page_numbers, check_layouts, check_manifest]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pptx")
    ap.add_argument("--manifest", default=None)
    ap.add_argument("--json", default=None, help="收据输出路径")
    a = ap.parse_args()
    if not os.path.exists(a.pptx):
        sys.exit(2)
    man_path = a.manifest or os.path.splitext(a.pptx)[0] + ".manifest.json"

    try:
        prs, pages, man = read_deck(a.pptx, man_path)
    except Exception as e:                      # 损坏文件
        print(json.dumps({"file": a.pptx, "pass": False,
                          "error": f"{type(e).__name__}: {e}"},
                         ensure_ascii=False, indent=1))
        sys.exit(2)

    receipt = {"file": os.path.basename(a.pptx), "canvas": [T.CANVAS_W, T.CANVAS_H],
               "pages": [], "errors": 0, "warnings": 0, "pass": True}
    for p in pages:
        ctx = {"line": p["line"], "manifest": man, "prs": prs}
        found = []
        for fn in PAGE_CHECKS:
            found += fn(p, ctx)
        # 同一问题只报一次（同一形状同一 code）
        seen, uniq = set(), []
        for it in found:
            key = (it["code"], it.get("shape"), it["msg"])
            if key not in seen:
                seen.add(key)
                uniq.append(it)
        receipt["pages"].append({"index": p["index"], "type": p["type"],
                                 "line": p["line"], "issues": uniq})
        for it in uniq:
            if it.get("level") == "warn":
                receipt["warnings"] += 1
            else:
                receipt["errors"] += 1

    receipt["issues"] = []

    for fn in DECK_CHECKS:
        for it in fn(pages, {"manifest": man}):
            receipt["issues"].append(it)
            if it.get("level") == "warn":
                receipt["warnings"] += 1
            else:
                receipt["errors"] += 1

    receipt["pass"] = receipt["errors"] == 0
    text = json.dumps(receipt, ensure_ascii=False, indent=1)
    out = a.json or os.path.splitext(a.pptx)[0] + ".lint.json"
    with open(out, "w", encoding="utf-8") as f:
        f.write(text)
    if not a.json:
        print(text)
    print(f"\n{receipt['errors']} error / {receipt['warnings']} warning  "
          f"→ {'PASS' if receipt['pass'] else 'FAIL'}  收据：{out}", file=sys.stderr)
    sys.exit(0 if receipt["pass"] else 1)


if __name__ == "__main__":
    main()
