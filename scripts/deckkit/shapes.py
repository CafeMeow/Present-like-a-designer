"""绘图基元。所有坐标单位 cm，所有尺寸来自 tokens。"""

import copy

from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, PP_PLACEHOLDER
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Cm, Pt

from . import tokens as T
from . import metrics as M

ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


def no_shadow(sh):
    """显式关掉阴影：删掉 <p:style>（它带 effectRef，会引入主题阴影），
    再写一个空 <a:effectLst/>，保证任何查看器都不继承。"""
    el = sh._element
    style = el.find(qn("p:style"))
    if style is not None:
        el.remove(style)
    try:
        sh.shadow.inherit = False
    except Exception:
        pass
    return sh


def _set_track(run, pt):
    """字距（模板 spc 属性，单位 1/100 pt）。"""
    if pt:
        run.font._rPr.set("spc", str(int(pt * 100)))


def _set_fonts(run):
    """同时写 ea / latin，避免中文回落到宋体。"""
    run.font.name = T.FONT_LATIN
    rPr = run.font._rPr
    ea = rPr.find(qn("a:ea"))
    if ea is None:
        ea = rPr.makeelement(qn("a:ea"), {})
        rPr.append(ea)
    ea.set("typeface", T.FONT_EA)


def _fill_alpha(shape, hex_color, alpha):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hex_color)
    srgb = shape.fill.fore_color._xFill.find(qn("a:srgbClr"))
    el = srgb.makeelement(qn("a:alpha"), {"val": str(int(alpha * 100000))})
    srgb.append(el)


def text(slide, box, s, size, bold=False, color=T.INK, align="l", anchor="t",
         line_spacing=T.LS_BODY, track=T.TRACK_TIGHT, name="cap:body",
         fill=None, fill_alpha=1.0, space_after=0, italic=False):
    """放一个纯文本框。box = (x, y, w, h)，单位 cm。"""
    if not s:
        return None
    x, y, w, h = box
    tb = slide.shapes.add_textbox(Cm(x), Cm(y), Cm(w), Cm(h))
    tb.name = name
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    tf.vertical_anchor = ANCHOR[anchor]
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    lines = s if isinstance(s, (list, tuple)) else [s]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[align]
        p.line_spacing = line_spacing
        if space_after:
            p.space_after = Pt(space_after)
        r = p.add_run()
        r.text = line
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = RGBColor.from_string(color)
        _set_fonts(r)
        _set_track(r, track)
    if fill:
        _fill_alpha(tb, fill, fill_alpha)
    return no_shadow(tb)


def rect(slide, box, fill=None, line=None, line_pt=0.75, name="cap:rect", alpha=1.0):
    x, y, w, h = box
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Cm(x), Cm(y), Cm(w), Cm(h))
    sh.name = name
    sh.shadow.inherit = False
    if fill:
        _fill_alpha(sh, fill, alpha)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = RGBColor.from_string(line)
        sh.line.width = Pt(line_pt)
    else:
        sh.line.fill.background()
    tf = sh.text_frame
    for side in ("margin_left", "margin_right", "margin_top", "margin_bottom"):
        setattr(tf, side, 0)
    return no_shadow(sh)


def redline(slide):
    """正文页红线：全幅、y=1.55、3pt、C00000。"""
    sh = slide.shapes.add_connector(
        1, Cm(T.LINE_X0), Cm(T.LINE_Y), Cm(T.LINE_X1), Cm(T.LINE_Y))
    sh.name = "cap:redline"
    sh.line.color.rgb = RGBColor.from_string(T.RED)
    sh.line.width = Pt(T.LINE_W_PT)
    return no_shadow(sh)


def header(slide, chapter=None, title=None, subtitle=None):
    """页眉三行。chapter="01"，title=判断句，subtitle=右侧限定语。"""
    if chapter:
        text(slide, T.HEAD_CHAPTER, str(chapter), T.SZ_CHAPTER, bold=True,
             color=T.RED, align="l", anchor="m", track=T.TRACK_WIDE,
             name="cap:chapter", line_spacing=T.LS_TIGHT)
    if title:
        text(slide, T.HEAD_TITLE, title, T.SZ_TITLE, bold=True, color=T.INK,
             align="l", anchor="m", track=T.TRACK_WIDE, name="cap:title",
             line_spacing=T.LS_TIGHT)
    if subtitle:
        text(slide, T.HEAD_SUB, subtitle, T.SZ_SUB, bold=False, color=T.INK,
             align="r", anchor="m", track=T.TRACK_WIDE, name="cap:subtitle",
             line_spacing=T.LS_TIGHT)


def conclusion(slide, s, box=None, alpha=T.CONC_ALPHA):
    """结论句：16pt 粗红、1.5 字距、白底 45%。压在图上也能读。"""
    if not s:
        return None
    x, y, w, h = box or T.CONC
    w = min(w, from_metrics(s, T.SZ_CONC) + 0.8)   # 白底贴着字，不拉长条
    return text(slide, (x, y, w, h), s, T.SZ_CONC, bold=True, color=T.RED,
                align="l", anchor="m", track=T.TRACK_WIDE, name="cap:conclusion",
                fill=T.PAPER, fill_alpha=alpha, line_spacing=T.LS_TIGHT)


def from_metrics(s, size_pt):
    return M.width_cm(s, size_pt) * 1.06


def page_number(slide, n, color=T.MUTED):
    """页码：14pt，右缘 32.88，底缘 18.97。满幅图上用白字。"""
    w, h = 4.0, 0.80
    return text(slide, (T.PAGE_RIGHT - w, T.PAGE_BOTTOM - h, w, h), str(n),
                T.SZ_SMALL, bold=False, color=color, align="r", anchor="b",
                name="cap:page", line_spacing=1.0)


def caption(slide, s, box, color=T.MUTED):
    """图注 / 出处：14pt。图上用白色。"""
    return text(slide, box, s, T.SZ_SMALL, color=color, align="l",
                anchor="t", name="cap:caption", line_spacing=T.LS_TIGHT)


def picture(slide, path, box, fit="cover", name="cap:image", caption_text=None):
    """放图。fit:
    - cover  照片：裁掉多余边填满框，绝不拉伸；
    - contain 图纸 / 图解：整张放进去，两侧留白，绝不裁掉标注。
    """
    x, y, w, h = box
    from PIL import Image

    iw, ih = Image.open(path).size
    source = iw / ih
    if fit == "contain":
        target = w / h
        if source > target:
            dw, dh = w, w / source
        else:
            dh, dw = h, h * source
        dx, dy = x + (w - dw) / 2, y + (h - dh) / 2
        pic = slide.shapes.add_picture(path, Cm(dx), Cm(dy), Cm(dw), Cm(dh))
        pic.name = name
    else:
        pic = slide.shapes.add_picture(path, Cm(x), Cm(y), Cm(w), Cm(h))
        pic.name = name
        target = w / h
        if source > target:          # 图更宽：裁左右
            c = (1 - target / source) / 2
            pic.crop_left = c
            pic.crop_right = c
        elif source < target:        # 图更高：裁上下
            c = (1 - source / target) / 2
            pic.crop_top = c
            pic.crop_bottom = c
    if caption_text:
        caption(slide, caption_text, (x + 0.30, y + h - 0.95, w - 0.60, 0.80))
    return no_shadow(pic)


def _cell_border(cell, color=T.GRAY, pt=0.5):
    """只加下边框。必须插在 solidFill 之前，否则 PowerPoint 报结构错。"""
    from pptx.oxml import parse_xml
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("a:lnB")):
        tcPr.remove(old)
    ln = parse_xml(
        '<a:lnB xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
        f' w="{int(pt * 12700)}" cap="flat" cmpd="sng" algn="ctr">'
        f'<a:solidFill><a:srgbClr val="{color}"/></a:solidFill>'
        '<a:prstDash val="solid"/></a:lnB>')
    fill = tcPr.find(qn("a:solidFill"))
    if fill is not None:
        fill.addprevious(ln)
    else:
        tcPr.append(ln)


def table(slide, box, head, rows, name="cap:table", first_col_bold=True,
          widths=None):
    """14pt 表格，无斑马纹，表头灰底，行间只留一条细线。"""
    x, y, w, h = box
    nrow, ncol = len(rows) + 1, len(head)
    gf = slide.shapes.add_table(nrow, ncol, Cm(x), Cm(y), Cm(w), Cm(h))
    gf.name = name
    tbl = gf.table
    # 去掉默认样式的条纹与首行强调，表头自己画
    tblPr = tbl._tbl.tblPr
    tblPr.set("bandRow", "0")
    tblPr.set("firstRow", "0")
    row_h = h / nrow
    for r in range(nrow):
        tbl.rows[r].height = Cm(row_h)
    ratios = widths or [1] * ncol
    total = sum(ratios)
    for c in range(ncol):
        tbl.columns[c].width = Cm(w * ratios[c] / total)
    for r in range(nrow):
        for c in range(ncol):
            cell = tbl.cell(r, c)
            cell.text = ""
            cell.margin_left = Cm(0.25)
            cell.margin_right = Cm(0.20)
            cell.margin_top = Cm(0.10)
            cell.margin_bottom = Cm(0.10)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            cell.fill.fore_color.rgb = RGBColor.from_string(
                T.GRAY if r == 0 else T.PAPER)
            _cell_border(cell, T.INK if r == 0 else T.GRAY, 1.0 if r == 0 else 0.5)
            val = head[c] if r == 0 else rows[r - 1][c]
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            p.line_spacing = T.LS_TIGHT
            run = p.add_run()
            run.text = str(val)
            run.font.size = Pt(T.SZ_SMALL)
            run.font.bold = (r == 0) or (c == 0 and first_col_bold)
            run.font.color.rgb = RGBColor.from_string(T.INK)
            _set_fonts(run)
    return gf


def blank(slide):
    """把默认占位符清掉，保证不出现「单击此处添加文本」。"""
    for ph in list(slide.placeholders):
        ph._element.getparent().remove(ph._element)


# ---------------------------------------------------------------- 母版继承 ----
# 下面几个函数不画图形，只把母版原页的形状、占位符文案搬过来，
# 位置、字号、颜色、白底全部由母版的 layout / theme 决定。

def clone_shapes(src_slide, dst_slide):
    """整段复制形状（含格式），返回复制后的形状列表。"""
    out = []
    tree = dst_slide.shapes._spTree
    for sh in src_slide.shapes:
        tree.append(copy.deepcopy(sh._element))
        out.append(dst_slide.shapes[-1])
    return out


def set_paras(shape, lines):
    """按行替换文案，逐段保留模板自己的段落格式。

    第 i 行写进第 i 段，只换 a:t；段落数不够就复制最后一段。
    这样对齐方式（居中 / 分散）、行距、缩进、字体都还是母版原样。
    """
    tf = shape.text_frame
    lines = list(lines)
    ps = list(tf.paragraphs)
    while len(ps) < len(lines):
        last = ps[-1]._p
        last.addnext(copy.deepcopy(last))
        ps = list(tf.paragraphs)
    for p, line in zip(ps, lines):
        el = p._p
        runs = el.findall(qn("a:r"))
        for extra in runs[1:]:
            el.remove(extra)
        for br in el.findall(qn("a:br")):
            el.remove(br)
        if runs:
            r = runs[0]
        else:
            r = el.makeelement(qn("a:r"), {})
            pPr = el.find(qn("a:pPr"))
            if pPr is not None:
                pPr.addnext(r)
            else:
                el.insert(0, r)
        for t in r.findall(qn("a:t")):
            r.remove(t)
        t = r.makeelement(qn("a:t"), {})
        t.text = line
        r.append(t)
    for p in ps[len(lines):]:
        p._p.getparent().remove(p._p)
    return shape


def ph(slide, idx):
    """按 idx 取版式占位符对应的页内形状。"""
    for p in slide.placeholders:
        if p.placeholder_format.idx == idx:
            return p
    return None


def fill_ph(shape, value, name=None, track=None):
    """把文案写进占位符，不写字号与颜色——让母版版式决定。"""
    if shape is None:
        return None
    if name:
        shape.name = name
    if value is None or value == "":
        set_paras(shape, [""])
        return shape
    set_paras(shape, [value] if not isinstance(value, (list, tuple)) else value)
    if track is not None:
        for r in shape.text_frame.paragraphs[0].runs:
            r.font._rPr.set("spc", str(int(track * 100)))
    return shape


def page_field(slide, layout, n, name="cap:page"):
    """把版式里的页码占位符（slidenum 域）搬进页内，并写入缓存值。

    python-pptx 新建页时不复制页码占位符，这里手工复制一份；
    域本身由母版定义，渲染时 PowerPoint / LibreOffice 会更新成真实页码。
    """
    src = None
    for p in layout.placeholders:
        if p.placeholder_format.type == PP_PLACEHOLDER.SLIDE_NUMBER:
            src = p
            break
    if src is None:
        return None
    slide.shapes._spTree.append(copy.deepcopy(src._element))
    sh = slide.shapes[-1]
    sh.name = name
    fld = sh._element.find(qn("p:txBody")).find(qn("a:p")).find(qn("a:fld"))
    if fld is not None:
        for old in fld.findall(qn("a:t")):
            fld.remove(old)
        t = fld.makeelement(qn("a:t"), {})
        t.text = str(n)
        fld.append(t)
    return sh
