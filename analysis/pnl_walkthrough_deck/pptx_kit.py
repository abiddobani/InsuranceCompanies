"""Native PowerPoint building blocks for the PnL walkthrough deck (python-pptx).

Everything is an editable PowerPoint object: text boxes, autoshapes and connectors, native tables and
native charts. Coordinates are in pixels of a 1280 x 720 canvas (1 px = 1/96 inch on a 13.333 x 7.5 inch
slide), so layouts read like the HTML version of the deck.
"""
import copy
import re

from lxml import etree
from pptx.chart.data import CategoryChartData, XyChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE, XL_TICK_LABEL_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Pt

# ---------------------------------------------------------------- palette (same as the HTML deck)
BLUE = "1F5FA8"      # RBC Life
INK, SUB, REF, GRID = "1F2329", "5D6470", "3B4048", "ECEEF1"
MUTED, FADED = "B9BEC7", "DFE2E7"
C1, C2, C3, C4 = "257DE0", "F47230", "00B894", "F2A600"
GOOD, BAD, RISK = "00875A", "C4524D", "C4524D"
F_BLUE, S_BLUE = "E8F0FA", "9DBBE0"
F_ORNG, S_ORNG = "FDEEE5", "F3B48F"
F_GRN, S_GRN = "E3F6F1", "8FD9C6"
F_GREY, S_GREY = "F3F4F6", "C9CED6"
F_RED, S_RED = "FBEAEA", "E0A3A0"
CARD_LINE = "E1E4E8"
BODY_FONT, TITLE_FONT = "Arial", "Georgia"


_FONTS = {}


def text_w(text, size, bold=False):
    """Rendered width in px of one line of Arial (Liberation Sans metrics) at `size` pt."""
    try:
        from PIL import ImageFont
        key = (bold, size)
        if key not in _FONTS:
            name = "LiberationSans-Bold.ttf" if bold else "LiberationSans-Regular.ttf"
            _FONTS[key] = ImageFont.truetype(f"/usr/share/fonts/truetype/liberation/{name}", int(round(size * 4 / 3 * 10)))
        return _FONTS[key].getlength(text) / 10
    except Exception:
        return len(text) * size * (0.78 if bold else 0.7)


def px(v):
    return Emu(int(round(v * 9525)))


def rgb(h):
    return RGBColor.from_string(h)


ALIGN = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}
ANCHOR = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}


def _runs(p, text, size, color, bold, italic, font):
    """'**bold**' and '{{c:HEX|text}}' (coloured) markup inside one paragraph."""
    parts = re.split(r"(\*\*.+?\*\*|\{\{c:[0-9A-Fa-f]{6}\|.+?\}\})", text)
    for part in parts:
        if not part:
            continue
        b, c, t = bold, color, part
        if part.startswith("**") and part.endswith("**"):
            b, t = True, part[2:-2]
        elif part.startswith("{{c:"):
            c, t = part[4:10], part[11:-2]
            b = True
        r = p.add_run()
        r.text = t
        f = r.font
        f.size, f.bold, f.italic, f.name = Pt(size), b, italic, font
        f.color.rgb = rgb(c)


def fill_tf(tf, text, size=10, color=INK, bold=False, align="l", font=BODY_FONT, italic=False, space=0, line=None):
    paras = text if isinstance(text, list) else str(text).split("\n")
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = ALIGN[align]
        if space:
            p.space_after = Pt(space)
        if line:
            p.line_spacing = line
        _runs(p, para, size, color, bold, italic, font)


def T(s, x, y, w, h, text, size=10, color=INK, bold=False, align="l", anchor="t", font=BODY_FONT, italic=False,
      space=0, line=None, wrap=True, name=None):
    """Text box."""
    tb = s.shapes.add_textbox(px(x), px(y), px(w), px(h))
    tf = tb.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = ANCHOR[anchor]
    fill_tf(tf, text, size, color, bold, align, font, italic, space, line)
    if name:
        tb.name = name
    return tb


def _nostyle(sh):
    """Drop the theme style reference so no theme shadow, outline or font colour leaks in."""
    st = sh._element.find(qn("p:style"))
    if st is not None:
        sh._element.remove(st)


def R(s, x, y, w, h, fill=None, line=None, lw=1.0, round_=0.0, text=None, size=10, color=INK, bold=False, align="c",
      anchor="m", dash=False, shape=None, margin=4, name=None):
    """Rectangle (or rounded rectangle when round_ > 0), optionally with text."""
    kind = shape or (MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE)
    sh = s.shapes.add_shape(kind, px(x), px(y), px(w), px(h))
    if round_ and kind == MSO_SHAPE.ROUNDED_RECTANGLE:
        sh.adjustments[0] = round_
    sh.shadow.inherit = False
    _nostyle(sh)
    if fill:
        sh.fill.solid()
        sh.fill.fore_color.rgb = rgb(fill)
    else:
        sh.fill.background()
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(lw)
        if dash:
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    else:
        sh.line.fill.background()
    tf = sh.text_frame
    tf.margin_left = tf.margin_right = px(margin)
    tf.margin_top = tf.margin_bottom = px(2)
    tf.word_wrap = True
    tf.vertical_anchor = ANCHOR[anchor]
    if text is not None:
        fill_tf(tf, text, size, color, bold, align)
    if name:
        sh.name = name
    return sh


def box(s, x, y, w, h, title, sub="", fill=F_GREY, line=S_GREY, size=10.5, sub_size=8.5, tcol=INK):
    """Diagram box: bold title and grey sub-lines."""
    sh = R(s, x, y, w, h, fill, line, 1.0, round_=0.12)
    tf = sh.text_frame
    fill_tf(tf, f"**{title}**", size, tcol, False, "c")
    for ln in [l for l in sub.split("\n") if l]:
        p = tf.add_paragraph()
        p.alignment = PP_ALIGN.CENTER
        _runs(p, ln, sub_size, SUB, False, False, BODY_FONT)
    return sh


def L(s, x1, y1, x2, y2, color=REF, w=1.5, arrow=False, dash=False, head="triangle"):
    """Straight connector; arrow=True puts a head at (x2, y2)."""
    c = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, px(x1), px(y1), px(x2), px(y2))
    _nostyle(c)
    c.line.color.rgb = rgb(color)
    c.line.width = Pt(w)
    if dash:
        c.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    if arrow:
        ln = c.line._get_or_add_ln()
        te = etree.SubElement(ln, qn("a:tailEnd"))
        te.set("type", head)
        te.set("w", "med")
        te.set("len", "med")
    return c


def path(s, pts, color=REF, w=1.5, arrow=True, dash=False):
    for i, ((xa, ya), (xb, yb)) in enumerate(zip(pts, pts[1:])):
        L(s, xa, ya, xb, yb, color, w, arrow and i == len(pts) - 2, dash)


def tag(s, x, y, text, kind="ill"):
    """Small badge: 'ill' (orange) or 'pub' (blue). Returns its width."""
    text = text.upper()
    w = text_w(text, 6.5, True) + 14
    fill, line, col = (F_ORNG, S_ORNG, "B8521C") if kind == "ill" else (F_BLUE, S_BLUE, BLUE)
    R(s, x, y, w, 15, fill, line, 0.75, round_=0.2, text=text, size=6.5, color=col, bold=True, margin=2)
    return w


def card(s, x, y, w, h, title, tags=(), title_size=10.5, fill="FFFFFF"):
    """Card frame with a heading and optional tags after it. Returns the y where content starts."""
    R(s, x, y, w, h, fill, CARD_LINE, 0.75, round_=0.02)
    tw = min(text_w(title, title_size, True) + 4, w - 24)
    T(s, x + 12, y + 9, w - 24, 18, f"**{title}**", title_size)
    tx = x + 12 + tw + 8
    ty = y + 10
    for t, k in tags:
        tw2 = text_w(t.upper(), 6.5, True) + 14
        if tx + tw2 > x + w - 10:
            tx, ty = x + 12, ty + 19
        tx += tag(s, tx, ty, t, k) + 6
    return ty + 22


# ---------------------------------------------------------------- tables
NO_STYLE = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"


def _borders(cell, sides):
    tcPr = cell._tc.get_or_add_tcPr()
    for t in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for e in tcPr.findall(qn(t)):
            tcPr.remove(e)
    i = 0
    for side in "LRTB":
        if side not in sides:
            continue
        color, w, dash = sides[side]
        ln = etree.Element(qn(f"a:ln{side}"), w=str(int(w * 12700)), cap="flat", cmpd="sng", algn="ctr")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        etree.SubElement(sf, qn("a:srgbClr"), val=color)
        etree.SubElement(ln, qn("a:prstDash"), val=dash)
        tcPr.insert(i, ln)
        i += 1


def table(s, x, y, w, cols, rows, size=9, row_h=20, aligns=None, header=True, head_size=None, fills=None,
          bold_rows=(), rule_rows=(), wrap=True, valign="m", pad=5, head_color=SUB, name=None):
    """Native table. cols = relative widths; rows = list of lists of str (markup allowed).
    fills = {row_index: hex} row backgrounds; rule_rows = rows with a darker rule above."""
    n, m = len(rows), len(cols)
    gf = s.shapes.add_table(n, m, px(x), px(y), px(w), px(row_h * n))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = etree.SubElement(tblPr, qn("a:tableStyleId"))
    sid.text = NO_STYLE
    tbl.first_row = False
    tbl.horz_banding = False
    tot = sum(cols)
    for j, cw in enumerate(cols):
        tbl.columns[j].width = px(w * cw / tot)
    aligns = aligns or (["l"] + ["r"] * (m - 1))
    for i, r in enumerate(rows):
        tbl.rows[i].height = px(row_h)
        for j in range(m):
            cell = tbl.cell(i, j)
            v = r[j] if j < len(r) else ""
            cell.margin_left = cell.margin_right = px(pad)
            cell.margin_top = cell.margin_bottom = px(2)
            cell.vertical_anchor = ANCHOR["b" if (header and i == 0) else valign]
            tf = cell.text_frame
            tf.word_wrap = wrap
            is_head = header and i == 0
            fill_tf(tf, str(v), head_size or size if is_head else size, head_color if is_head else INK,
                    bold=is_head or i in bold_rows, align=aligns[j])
            sides = {}
            if is_head:
                sides["B"] = ("9AA0A8", 0.75, "solid")
            else:
                sides["B"] = (GRID if i < n - 1 else "D5D9DF", 0.75, "solid")
            if i in rule_rows:
                sides["T"] = ("9AA0A8", 1.0, "solid")
            _borders(cell, sides)
            if fills and i in fills:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(fills[i])
            else:
                cell.fill.background()
    if name:
        gf.name = name
    return gf


def tape(s, x, y, w, rows, title, tags=(), foot=None, row_h=21, size=9.5, val_w=0.36, h=None):
    """Calculator tape as a native table inside a card. rows = (op, label, value, kind);
    kind '', 'res' (rule above), 'big' (green, bold), 'head' (section label), 'gap'."""
    data, fills, bold, rules, heads = [], {}, set(), set(), []
    for i, r in enumerate(rows):
        op, lab, val = r[0], r[1], r[2]
        kind = r[3] if len(r) > 3 else ""
        if kind == "gap":
            data.append(["", "", ""])
            continue
        if kind == "head":
            data.append(["", f"{{{{c:{SUB}|{lab.upper()}}}}}", ""])
            heads.append(i)
            continue
        if op in ("+",):
            op = f"{{{{c:{GOOD}|+}}}}"
        elif op in ("−",):
            op = f"{{{{c:{BAD}|−}}}}"
        data.append([op, lab, f"**{val}**" if val else ""])
        if kind in ("res", "big"):
            rules.add(i)
        if kind == "big":
            fills[i] = F_GRN
            data[-1][2] = f"{{{{c:006B47|{val}}}}}"
            data[-1][1] = f"**{lab}**"
    top = card(s, x, y, w, h or 100, title, tags, fill="FBFCFD")
    gf = table(s, x + 10, top, w - 20, [0.06, 1 - val_w - 0.06, val_w], data, size=size, row_h=row_h,
               aligns=["c", "l", "r"], header=False, fills=fills, rule_rows=rules)
    for i in heads:
        gf.table.cell(i, 1).merge(gf.table.cell(i, 2))
    gaps = [i for i, r in enumerate(rows) if len(r) > 3 and r[3] == "gap"]
    for i in gaps:
        gf.table.rows[i].height = px(6)
        for j in range(3):
            _borders(gf.table.cell(i, j), {})
    return gf, top


# ---------------------------------------------------------------- charts
def _style_axis(ax, size=8.5, fmt=None, mn=None, mx=None, unit=None, grid=True, line=True, labels=True):
    ax.tick_labels.font.size = Pt(size)
    ax.tick_labels.font.color.rgb = rgb(SUB)
    ax.tick_labels.font.name = BODY_FONT
    if fmt:
        ax.tick_labels.number_format = fmt
        ax.tick_labels.number_format_is_linked = False
    if mn is not None:
        ax.minimum_scale = mn
    if mx is not None:
        ax.maximum_scale = mx
    if unit:
        ax.major_unit = unit
    ax.has_major_gridlines = grid
    if grid:
        ax.major_gridlines.format.line.color.rgb = rgb(GRID)
        ax.major_gridlines.format.line.width = Pt(0.75)
    if line:
        ax.format.line.color.rgb = rgb("9AA1AB")
        ax.format.line.width = Pt(0.75)
    else:
        ax.format.line.fill.background()
    if not labels:
        ax.tick_label_position = XL_TICK_LABEL_POSITION.NONE


def _base(chart, legend=None, size=8.5):
    chart.font.size = Pt(size)
    chart.font.name = BODY_FONT
    chart.font.color.rgb = rgb(INK)
    chart.has_title = False
    if legend:
        chart.has_legend = True
        chart.legend.position = {"b": XL_LEGEND_POSITION.BOTTOM, "t": XL_LEGEND_POSITION.TOP,
                                 "r": XL_LEGEND_POSITION.RIGHT}[legend]
        chart.legend.include_in_layout = False
        chart.legend.font.size = Pt(size)
    else:
        chart.has_legend = False


def bar_chart(s, x, y, w, h, cats, series, horizontal=True, stacked=False, fmt='0.0', label_fmt=None, labels=True,
              mn=None, mx=None, unit=None, legend=None, gap=55, overlap=None, point_colors=None, label_pos=None,
              size=8.5, val_axis=True, cat_size=None, label_color=None, name=None):
    """Native bar / column chart. series = [(name, values, colour)]; point_colors = {series_idx: {pt_idx: hex}}."""
    cd = CategoryChartData()
    cd.categories = cats
    for nm, vals, _ in series:
        cd.add_series(nm, vals)
    if horizontal:
        kind = XL_CHART_TYPE.BAR_STACKED if stacked else XL_CHART_TYPE.BAR_CLUSTERED
    else:
        kind = XL_CHART_TYPE.COLUMN_STACKED if stacked else XL_CHART_TYPE.COLUMN_CLUSTERED
    gf = s.shapes.add_chart(kind, px(x), px(y), px(w), px(h), cd)
    ch = gf.chart
    _base(ch, legend, size)
    plot = ch.plots[0]
    plot.gap_width = gap
    if overlap is not None:
        plot.overlap = overlap
    elif stacked:
        plot.overlap = 100
    for i, (nm, vals, col) in enumerate(series):
        ser = plot.series[i]
        ser.format.fill.solid()
        ser.format.fill.fore_color.rgb = rgb(col)
        ser.format.line.fill.background()
        ser.invert_if_negative = False
        for k, c in (point_colors or {}).get(i, {}).items():
            pt = ser.points[k]
            pt.format.fill.solid()
            pt.format.fill.fore_color.rgb = rgb(c)
    if labels:
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format = label_fmt or fmt
        dl.number_format_is_linked = False
        dl.font.size = Pt(size)
        if label_color:
            dl.font.color.rgb = rgb(label_color)
        if label_pos:
            dl.position = label_pos
        elif stacked:
            dl.position = XL_LABEL_POSITION.CENTER
        else:
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
    _style_axis(ch.value_axis, size, fmt, mn, mx, unit, grid=val_axis, line=False, labels=val_axis)
    _style_axis(ch.category_axis, cat_size or size, grid=False, line=True)
    if horizontal:
        ch.category_axis.reverse_order = True
    if any(v is not None and v < 0 for _, vals, _ in series for v in vals):
        ch.category_axis.tick_label_position = XL_TICK_LABEL_POSITION.LOW   # keep labels clear of negative bars
    if name:
        gf.name = name
    return ch


def xy_chart(s, x, y, w, h, series, xmn, xmx, ymn, ymx, xfmt="0", yfmt="0.0", xunit=None, yunit=None, legend="b",
             size=8.5, name=None):
    """Native XY scatter with lines. series = [(name, xs, ys, colour, width_pt, dash, marker)]."""
    cd = XyChartData()
    for nm, xs, ys, *_ in series:
        sr = cd.add_series(nm)
        for a, b_ in zip(xs, ys):
            sr.add_data_point(a, b_)
    gf = s.shapes.add_chart(XL_CHART_TYPE.XY_SCATTER_LINES_NO_MARKERS, px(x), px(y), px(w), px(h), cd)
    ch = gf.chart
    _base(ch, legend, size)
    for i, (nm, xs, ys, col, wd, dash, marker) in enumerate(series):
        ser = ch.plots[0].series[i]
        ser.smooth = False
        ln = ser.format.line
        if wd == 0:
            ln.fill.background()
        else:
            ln.color.rgb = rgb(col)
            ln.width = Pt(wd)
        if dash:
            ln.dash_style = MSO_LINE_DASH_STYLE.DASH if dash is True else dash
        if marker:
            ser.marker.style = XL_MARKER_STYLE.CIRCLE
            ser.marker.size = marker
            ser.marker.format.fill.solid()
            ser.marker.format.fill.fore_color.rgb = rgb(col)
            ser.marker.format.line.color.rgb = rgb("FFFFFF")
        else:
            ser.marker.style = XL_MARKER_STYLE.NONE
    _style_axis(ch.value_axis, size, yfmt, ymn, ymx, yunit, grid=True, line=False)
    _style_axis(ch.category_axis, size, xfmt, xmn, xmx, xunit, grid=False, line=True)
    if name:
        gf.name = name
    return ch


def point_label(ser, idx, text, size=8.5, color=INK, bold=True, pos=XL_LABEL_POSITION.RIGHT):
    dl = ser.points[idx].data_label
    tf = dl.text_frame
    tf.text = text
    r = tf.paragraphs[0].runs[0]
    r.font.size, r.font.bold = Pt(size), bold
    r.font.color.rgb = rgb(color)
    dl.position = pos
    return dl


def circle(s, cx, cy, r, fill, line=None, lw=1.0):
    sh = s.shapes.add_shape(MSO_SHAPE.OVAL, px(cx - r), px(cy - r), px(2 * r), px(2 * r))
    sh.shadow.inherit = False
    _nostyle(sh)
    sh.fill.solid()
    sh.fill.fore_color.rgb = rgb(fill)
    if line:
        sh.line.color.rgb = rgb(line)
        sh.line.width = Pt(lw)
    else:
        sh.line.fill.background()
    return sh


def notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


_ = copy
