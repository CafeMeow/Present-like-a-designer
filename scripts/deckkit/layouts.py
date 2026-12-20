"""21 种版式。每种版式 = 一个 render 函数 + 页型元数据。

约定：
- 有红线页（line=True）由 dispatcher 统一画红线 + 页眉 + 结论 + 页码；
- 版式函数只负责红线以下的图形区，图片顶边一律 >= tokens.IMG_TOP；
- 版式 id 唯一，lint 用它检查「不得连续复用同一版式」。
"""

from . import metrics as M
from . import tokens as T
from .shapes import caption, conclusion, picture, rect, table, text

LAYOUTS = []


def layout(id, name, line=True, note="", fit="cover"):
    """fit 是该版式的默认放图方式；页面里写 "fit" 可覆盖。"""
    def deco(fn):
        LAYOUTS.append(dict(id=id, name=name, line=line, note=note,
                            fit=fit, render=fn))
        return fn
    return deco


def _img(slide, page, box, key="image", i=0, fit=None):
    """fit=cover 用于照片；图解释意图纸用 contain，绝不裁掉标注。

    通栏图带（满幅/半幅）只能 cover：contain 会在两侧留出白边，构图就散了。
    """
    src = page[key]
    if isinstance(src, list):
        src = src[i]
    return picture(slide, src, box, fit=fit or page.get("fit", "cover"))


def _docs(slide, box, page, gap=0.30, name="doc"):
    """导语 + 要点，统一 18/16 两级。高度按字数算，行距均匀。"""
    x, y, w, h = box
    cur = y
    if page.get("lead"):
        hh = M.height_cm(page["lead"], w, T.SZ_LEAD, T.LS_TIGHT)
        text(slide, (x, cur, w, hh), page["lead"], T.SZ_LEAD, bold=True,
             color=T.INK, name="cap:lead", line_spacing=T.LS_TIGHT)
        cur += hh + gap * 1.5
    for p in page.get("points", [])[:4]:
        hh = M.height_cm(p, w, T.SZ_BODY, T.LS_BODY)
        text(slide, (x, cur, w, hh), p, T.SZ_BODY, color=T.INK,
             name="cap:body", line_spacing=T.LS_BODY)
        cur += hh + gap
    return cur


# ---------------------------------------------------------------- 图为主 ----

@layout("hero-full", "满幅图 · 结论条", line=False,
        note="一页只放一张图；结论压在图上下三分之一，不遮挡主体")
def hero_full(slide, page, ctx):
    _img(slide, page, (0, 0, T.CANVAS_W, T.CANVAS_H), fit="cover")
    if page.get("conclusion"):
        conclusion(slide, page["conclusion"], box=(0.734, 16.15, 21.0, 1.05))
    if page.get("caption"):
        caption(slide, page["caption"], (0.734, 17.55, 20.0, 0.8), color=T.PAPER)


@layout("hero-caption", "满幅图 · 纯图注", line=False,
        note="图自证时用；没有结论句，只留图注与页码")
def hero_caption(slide, page, ctx):
    _img(slide, page, (0, 0, T.CANVAS_W, T.CANVAS_H), fit="cover")
    caption(slide, page.get("caption", ""), (0.734, 17.55, 24.0, 0.8))


@layout("split-1-3", "左 1/3 文 · 右 2/3 图", line=True,
        note="图文并置的首选；文字区放导语 + 至多三条要点")
def split_1_3(slide, page, ctx):
    tw = T.col(4)
    ix = T.MARGIN + tw + T.GUT
    _img(slide, page, (ix, T.IMG_TOP, T.CANVAS_W - ix,
                       T.CANVAS_H - T.IMG_TOP))
    _docs(slide, (T.MARGIN, T.BODY_TOP, tw, T.BODY_H), page)


@layout("split-2-3", "左 2/3 图 · 右 1/3 文", line=True,
        note="图片信息量大、结论依赖读图时用；文字区限于三条")
def split_2_3(slide, page, ctx):
    iw = 21.6
    _img(slide, page, (0, T.IMG_TOP, iw, T.CANVAS_H - T.IMG_TOP))
    tw = T.CANVAS_W - iw - T.MARGIN - T.GUT
    _docs(slide, (iw + T.GUT + 0.35, T.BODY_TOP, tw, T.BODY_H), page)


@layout("half-top", "上半图 · 下半文", line=True,
        note="图占上半幅时红线仍在；结论压在图上，文字区在下半幅")
def half_top(slide, page, ctx):
    _img(slide, page, (0, T.IMG_TOP, T.CANVAS_W, 8.6), fit="cover")
    y = 11.0
    _docs(slide, (T.MARGIN, y, T.CONTENT_W, T.BODY_BOTTOM - y), page, gap=0.15)


@layout("half-bottom", "上文字 · 下半图", line=True,
        note="适合「先论断后看图」；图贴底出血，文字区不超过三条")
def half_bottom(slide, page, ctx):
    _docs(slide, (T.MARGIN, T.BODY_TOP, T.CONTENT_W, 5.2), page, gap=0.10)
    _img(slide, page, (0, 9.4, T.CANVAS_W, T.CANVAS_H - 9.4), fit="cover")


@layout("grid-2", "双图并置", line=True, fit="contain",
        note="两图必须同尺度同视角，否则读者会误读比例")
def grid_2(slide, page, ctx):
    w = (T.CONTENT_W - T.GUT) / 2
    for i in range(2):
        x = T.MARGIN + i * (w + T.GUT)
        _img(slide, page, (x, T.BODY_TOP, w, 8.9), key="images", i=i)
    for i, c in enumerate(page.get("captions", [])[:2]):
        x = T.MARGIN + i * (w + T.GUT)
        caption(slide, c, (x, T.BODY_TOP + 9.15, w, 0.9))
    if page.get("lead"):
        text(slide, (T.MARGIN, T.BODY_TOP + 10.35, T.CONTENT_W, 4.2),
             page["lead"], T.SZ_BODY, name="cap:body", line_spacing=T.LS_BODY)


@layout("grid-3", "三图并置", line=True, fit="contain",
        note="三图同一逻辑层级；禁止三张风格不一的照片混排")
def grid_3(slide, page, ctx):
    w = (T.CONTENT_W - 2 * T.GUT) / 3
    for i in range(3):
        x = T.MARGIN + i * (w + T.GUT)
        _img(slide, page, (x, T.BODY_TOP, w, 7.6), key="images", i=i)
    for i, c in enumerate(page.get("captions", [])[:3]):
        x = T.MARGIN + i * (w + T.GUT)
        caption(slide, c, (x, T.BODY_TOP + 7.85, w, 0.9))
    for i, c in enumerate(page.get("points", [])[:3]):
        x = T.MARGIN + i * (w + T.GUT)
        text(slide, (x, T.BODY_TOP + 9.05, w, 3.8), c, T.SZ_BODY,
             name="cap:body", line_spacing=T.LS_BODY)


@layout("grid-4", "四图矩阵", line=True, fit="contain",
        note="四图必须构成两组对比关系，否则退回 grid-2")
def grid_4(slide, page, ctx):
    w = (T.CONTENT_W - T.GUT) / 2
    h = 6.15
    for i in range(4):
        r, c = divmod(i, 2)
        x = T.MARGIN + c * (w + T.GUT)
        y = T.BODY_TOP + r * (h + 0.85)
        _img(slide, page, (x, y, w, h), key="images", i=i)
        cap = page.get("captions", [])
        if i < len(cap):
            caption(slide, cap[i], (x, y + h + 0.12, w, 0.7))


@layout("grid-1-2", "主图 + 双小图", line=True, fit="contain",
        note="主图承担结论，小图只做佐证；小图不得比主图更抢眼")
def grid_1_2(slide, page, ctx):
    mw = 20.8
    _img(slide, page, (0, T.IMG_TOP, mw, T.CANVAS_H - T.IMG_TOP), fit="cover")
    sw = T.CANVAS_W - mw - T.MARGIN - T.GUT
    sx = mw + T.GUT + 0.35
    _img(slide, page, (sx, T.BODY_TOP, sw, 5.6), key="images", i=0)
    _img(slide, page, (sx, T.BODY_TOP + 6.35, sw, 5.6), key="images", i=1)
    if page.get("lead"):
        text(slide, (sx, T.BODY_TOP + 12.35, sw, 4.2), page["lead"], T.SZ_BODY,
             name="cap:body", line_spacing=T.LS_BODY)


# ---------------------------------------------------------------- 文为主 ----

@layout("statement", "单句断言", line=True,
        note="全页只有一句话；用 32pt（同章号档），仅限 cap:statement")
def statement(slide, page, ctx):
    text(slide, (T.MARGIN, 5.6, 27.0, 7.2), page.get("statement", ""),
         T.SZ_CHAPTER, bold=True, color=T.INK, anchor="t", name="cap:statement",
         line_spacing=1.35, track=T.TRACK_WIDE)
    if page.get("lead"):
        text(slide, (T.MARGIN, 13.6, 22.0, 3.2), page["lead"], T.SZ_BODY,
             name="cap:body", line_spacing=T.LS_BODY)


@layout("columns-2", "双栏", line=True,
        note="两栏必须是对立关系（现状/目标）；各栏可给 heads 小标题")
def columns_2(slide, page, ctx):
    w = (T.CONTENT_W - T.GUT) / 2
    y = T.BODY_TOP
    if page.get("lead"):
        hh = M.height_cm(page["lead"], T.CONTENT_W, T.SZ_LEAD, T.LS_TIGHT)
        text(slide, (T.MARGIN, y, T.CONTENT_W, hh), page["lead"], T.SZ_LEAD,
             bold=True, name="cap:lead", line_spacing=T.LS_TIGHT)
        y += hh + 1.1
    heads = page.get("heads", [])
    pts = page.get("points", [])[:4]
    half = (len(pts) + 1) // 2
    for i in range(2):
        x = T.MARGIN + i * (w + T.GUT)
        col_y = y
        if i < len(heads):
            text(slide, (x, col_y, w, 1.1), heads[i], T.SZ_TITLE, bold=True,
                 color=T.RED, name="cap:label", line_spacing=1.0)
            col_y += 1.5
        for p in (pts[:half] if i == 0 else pts[half:]):
            hh = M.height_cm(p, w, T.SZ_BODY, T.LS_BODY)
            text(slide, (x, col_y, w, hh), p, T.SZ_BODY, name="cap:body",
                 line_spacing=T.LS_BODY)
            col_y += hh + 0.30


@layout("columns-3", "三栏", line=True,
        note="三栏等权；每栏正文不超过 4 行，超出改 grid-3")
def columns_3(slide, page, ctx):
    w = (T.CONTENT_W - 2 * T.GUT) / 3
    for i, card in enumerate(page.get("cards", [])[:3]):
        x = T.MARGIN + i * (w + T.GUT)
        rect(slide, (x, T.BODY_TOP, w, 5.2), fill=T.GRAY, alpha=0.35)
        text(slide, (x + 0.45, T.BODY_TOP + 0.35, w - 0.9, 1.0),
             card.get("k", ""), T.SZ_TITLE, bold=True, color=T.RED,
             name="cap:label", line_spacing=1.0)
        text(slide, (x + 0.45, T.BODY_TOP + 1.55, w - 0.9, 1.1),
             card.get("t", ""), T.SZ_SUB, bold=True, name="cap:label",
             line_spacing=T.LS_TIGHT)
        text(slide, (x + 0.45, T.BODY_TOP + 2.80, w - 0.9, 2.2),
             card.get("b", ""), T.SZ_BODY, name="cap:body",
             line_spacing=T.LS_BODY)


@layout("bullets-3", "三段并列", line=True,
        note="横向三段，段首用红线串联；每段一句，不得成段文字")
def bullets_3(slide, page, ctx):
    w = (T.CONTENT_W - 2 * T.GUT) / 3
    for i, c in enumerate(page.get("points", [])[:3]):
        x = T.MARGIN + i * (w + T.GUT)
        rect(slide, (x, T.BODY_TOP, w, 0.12), fill=T.RED)
        text(slide, (x, T.BODY_TOP + 0.55, w, 3.0), f"0{i+1}", T.SZ_TITLE,
             bold=True, color=T.RED, name="cap:label", line_spacing=1.0)
        text(slide, (x, T.BODY_TOP + 2.35, w, 5.0), c, T.SZ_BODY,
             name="cap:body", line_spacing=T.LS_BODY)


@layout("list-6", "六格清单", line=True,
        note="2×3 六格；每格一句短语（<=18 字），超出改用 columns-3")
def list_6(slide, page, ctx):
    w = (T.CONTENT_W - 2 * T.GUT) / 3
    h = 5.6
    for i, c in enumerate(page.get("points", [])[:6]):
        r, col = divmod(i, 3)
        x = T.MARGIN + col * (w + T.GUT)
        y = T.BODY_TOP + r * (h + 0.9)
        text(slide, (x, y, 1.4, 1.2), f"{i+1:02d}", T.SZ_SUB, bold=True,
             color=T.RED, name="cap:label", line_spacing=1.0)
        text(slide, (x + 1.5, y, w - 1.5, h), c, T.SZ_BODY, name="cap:body",
             line_spacing=T.LS_BODY)


# ------------------------------------------------------------- 图表 / 结构 ----

@layout("table-full", "全宽表", line=True,
        note="表格 <=6 列、<=8 行；超过拆两页，不做小字号压缩")
def table_full(slide, page, ctx):
    t = page["table"]
    table(slide, (T.MARGIN, T.BODY_TOP, T.CONTENT_W, 11.6), t["head"], t["rows"],
          widths=t.get("widths"))
    if page.get("caption"):
        caption(slide, page["caption"], (T.MARGIN, 15.6, T.CONTENT_W, 1.4))


@layout("table-side", "表 + 旁注", line=True,
        note="表格不需要全宽时用；旁注只放三条，说明读表结论")
def table_side(slide, page, ctx):
    tw = T.col(8)
    t = page["table"]
    table(slide, (T.MARGIN, T.BODY_TOP, tw, 11.6), t["head"], t["rows"])
    x = T.MARGIN + tw + T.GUT
    _docs(slide, (x, T.BODY_TOP, T.CANVAS_W - x - T.MARGIN, T.BODY_H), page,
          gap=0.25)


@layout("diagram-center", "分析图居中", line=True, fit="contain",
        note="一张自绘图承担全页推理；下方注解 <=3 条，编号与图上一致")
def diagram_center(slide, page, ctx):
    _img(slide, page, (3.6, T.IMG_TOP + 0.35, 26.6, 10.2))
    if page.get("caption"):
        caption(slide, page["caption"], (3.6, 12.35, 26.6, 0.8))
    w = (T.CONTENT_W - 2 * T.GUT) / 3
    for i, c in enumerate(page.get("points", [])[:3]):
        x = T.MARGIN + i * (w + T.GUT)
        text(slide, (x, 13.55, w, 3.4), c, T.SZ_BODY, name="cap:body",
             line_spacing=T.LS_BODY)


@layout("timeline", "横向时序", line=True,
        note="节点 3~5 个；时间刻度必须真实，不得画成等距示意")
def timeline(slide, page, ctx):
    y = 9.0
    rect(slide, (T.MARGIN, y, T.CONTENT_W, 0.08), fill=T.RED)
    nodes = page.get("nodes", [])[:5]
    if not nodes:
        return
    step = T.CONTENT_W / max(len(nodes), 1)
    for i, nd in enumerate(nodes):
        x = T.MARGIN + i * step + step / 2
        rect(slide, (x - 0.16, y - 0.12, 0.32, 0.32), fill=T.RED)
        text(slide, (x - step / 2 + 0.2, y - 2.6, step - 0.4, 1.9),
             nd.get("t", ""), T.SZ_TITLE, bold=True, color=T.RED,
             name="cap:label", line_spacing=1.1)
        text(slide, (x - step / 2 + 0.2, y + 0.65, step - 0.4, 1.0),
             nd.get("d", ""), T.SZ_SMALL, color=T.MUTED, name="cap:caption")
        text(slide, (x - step / 2 + 0.2, y + 1.75, step - 0.4, 3.6),
             nd.get("b", ""), T.SZ_BODY, name="cap:body", line_spacing=T.LS_BODY)


@layout("section", "章节过渡", line=False,
        note="一章一次；只有章号、章名、一句目的，禁止放图与要点")
def section(slide, page, ctx):
    rect(slide, (0, 0, 11.2, T.CANVAS_H), fill=T.GRAY, alpha=0.35)
    text(slide, (2.2, 6.9, 8.0, 5.2), page.get("chapter", ""), T.SZ_CHAPTER,
         bold=True, color=T.RED, name="cap:chapter_big", line_spacing=1.0)
    text(slide, (13.4, 8.2, 18.0, 1.6), page.get("title", ""), T.SZ_TITLE,
         bold=True, name="cap:title", line_spacing=T.LS_TIGHT)
    text(slide, (13.4, 10.2, 16.5, 3.2), page.get("lead", ""), T.SZ_BODY,
         color=T.MUTED, name="cap:body", line_spacing=T.LS_BODY)


@layout("closing", "结尾", line=False,
        note="以结论收口，不写「谢谢」；页码到最后一页为止")
def closing(slide, page, ctx):
    rect(slide, (T.MARGIN, 7.30, 6.20, 0.11), fill=T.RED)
    text(slide, (T.MARGIN, 7.85, 26.0, 4.4), page.get("statement", ""),
         T.SZ_CHAPTER, bold=True, name="cap:statement", line_spacing=1.30,
         track=T.TRACK_WIDE)
    text(slide, (T.MARGIN, 13.05, 24.0, 3.6), page.get("lead", ""), T.SZ_BODY,
         name="cap:body", line_spacing=T.LS_BODY)
    if page.get("caption"):
        caption(slide, page["caption"], (T.MARGIN, 16.90, 20.0, 1.2))


BY_ID = {l["id"]: l for l in LAYOUTS}
