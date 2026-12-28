"""ppt_kit —— Vance王牌PPT 的 python-pptx 设计库（苹果发布会式：渐变底 + 苹方 + 撞色数据 + 圆角图）

用法：
    import ppt_kit as K
    K.configure(src="基准.pptx", out="输出.pptx", assets="assets/")
    prs = Presentation(K.SRC)
    s = prs.slides[2]; K.clear(s); K.bg_gradient(s); K.h1(s, "标题"); ...
    K.unify_font(prs); prs.save(K.OUTF)

坐标单位是 px（画布 960×540），PX() 负责换算成 EMU。
"""
import os
from PIL import Image
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.ns import qn, nsdecls
from pptx.oxml import parse_xml

W, H = 960, 540
PX = lambda v: Emu(int(round(v * 12700)))

# ---- 色板（可按项目改；改这里一处，全篇跟着变）
INK    = "0E2C27"   # 主字 / 深底
ORANGE = "D9862F"   # 数据强调（全局唯一强调色）
GOLD   = "B08A4F"   # 小标签
ICE    = "2E8FA0"   # 冷色点缀
MUTED  = "5B726D"   # 辅助字
WHITE  = "FFFFFF"
FONT   = "PingFang SC"

# 渐变底 4 段：雾白 → 浅青绿 → 青灰
BG_STOPS = [(0, "F8FCFB"), (42, "E7F2EF"), (78, "D8E9E4"), (100, "C6DBD4")]
GLOWS = [(900, -60, 460, "8FD8E8", 0.10), (-80, 560, 520, "E8A33D", 0.06)]

SRC = OUTF = None
A = "assets/"
TMP = "tmp_img"


def configure(src=None, out=None, assets=None, tmp=None):
    global SRC, OUTF, A, TMP
    if src: SRC = src
    if out: OUTF = out
    if assets: A = assets.rstrip("/") + "/"
    if tmp: TMP = tmp
    os.makedirs(TMP, exist_ok=True)


def strip_style(sh):
    """python-pptx 的 add_shape 自带 p:style(effectRef idx=2)，渲染出主题阴影 → 必删"""
    el = sh._element
    st = el.find(qn("p:style"))
    if st is not None:
        el.remove(st)
    return sh


def soft_shadow(sh, alpha=0.10, dist=6, blur=22):
    sp = sh._element.spPr
    for e in sp.findall(qn("a:effectLst")):
        sp.remove(e)
    sp.append(parse_xml(
        '<a:effectLst %s><a:outerShdw blurRad="%d" dist="%d" dir="5400000" rotWithShape="0">'
        '<a:srgbClr val="0E2C27"><a:alpha val="%d"/></a:srgbClr></a:outerShdw></a:effectLst>'
        % (nsdecls("a"), blur * 12700, dist * 12700, int(alpha * 100000))))
    return sh


def clear(slide):
    for sh in list(slide.shapes):
        sh._element.getparent().remove(sh._element)


def _set_fill_xml(sp, fill_xml):
    spPr = sp.spPr if hasattr(sp, "spPr") else sp._element.spPr
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:pattFill", "a:blipFill", "a:grpFill"):
        for e in spPr.findall(qn(tag)):
            spPr.remove(e)
    ln = spPr.find(qn("a:ln"))
    frag = parse_xml(fill_xml)
    if ln is not None:
        ln.addprevious(frag)
    else:
        spPr.append(frag)


def _srgb(hexv, alpha=None):
    if alpha is None:
        return '<a:srgbClr val="%s"/>' % hexv
    return '<a:srgbClr val="%s"><a:alpha val="%d"/></a:srgbClr>' % (hexv, int(alpha * 100000))


def bg_gradient(slide, stops=None, glows=None):
    """柔和渐变底 + 两处径向柔光。禁止大白底，每页都先铺它。"""
    r = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PX(0), PX(0), PX(W), PX(H))
    strip_style(r)
    r.line.fill.background()
    stops = stops or BG_STOPS
    _set_fill_xml(r,
        '<a:gradFill %s rotWithShape="1"><a:gsLst>%s</a:gsLst>'
        '<a:lin ang="2700000" scaled="1"/></a:gradFill>'
        % (nsdecls("a"), "".join('<a:gs pos="%d">%s</a:gs>' % (p * 1000, _srgb(c)) for p, c in stops)))
    for cx, cy, d, col, al in (glows or GLOWS):
        g = slide.shapes.add_shape(MSO_SHAPE.OVAL, PX(cx), PX(cy), PX(d), PX(d))
        strip_style(g)
        g.line.fill.background()
        _set_fill_xml(g, '<a:gradFill %s rotWithShape="1"><a:gsLst>'
            '<a:gs pos="0">%s</a:gs><a:gs pos="100">%s</a:gs></a:gsLst>'
            '<a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path>'
            '</a:gradFill>' % (nsdecls("a"), _srgb(col, al), _srgb(col, 0)))
    return r


def rect(slide, x, y, w, h, fill=None, line=None, lw=1, r=0):
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE if r else MSO_SHAPE.RECTANGLE, PX(x), PX(y), PX(w), PX(h))
    strip_style(shape)
    if r:
        shape.adjustments[0] = min(0.5, r / float(min(w, h)))
    if fill is None:
        shape.fill.background()
    else:
        shape.fill.solid()
        shape.fill.fore_color.rgb = RGBColor.from_string(fill)
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = RGBColor.from_string(line)
        shape.line.width = Pt(lw)
    shape.text_frame.word_wrap = True
    return shape


def alpha_fill(shape, hexv, alpha):
    _set_fill_xml(shape, '<a:solidFill %s>%s</a:solidFill>' % (nsdecls("a"), _srgb(hexv, alpha)))


def card(slide, x, y, w, h, r=16, alpha=0.92, line="0E2C27:0.10", fill="FFFFFF", shadow=0.09):
    """半透明白卡 + 自绘柔阴影 + 0.10 描边（关键：不要用主题阴影）"""
    s = rect(slide, x, y, w, h, None, None, r=r)
    if shadow:
        soft_shadow(s, alpha=shadow)
    alpha_fill(s, fill, alpha)
    if line:
        hexv, a = line.split(":")
        ln = parse_xml('<a:ln %s w="12700"><a:solidFill>%s</a:solidFill></a:ln>'
                       % (nsdecls("a"), _srgb(hexv, float(a))))
        s._element.spPr.append(ln)
    return s


def _fit_crop(path, w, h, key):
    """按目标宽高比居中裁切，避免图片被拉伸变形"""
    im = Image.open(path)
    iw, ih = im.size
    target = w / float(h)
    cur = iw / float(ih)
    if abs(cur - target) < 0.01:
        return path
    if cur > target:
        nw = int(ih * target); box = ((iw - nw) // 2, 0, (iw + nw) // 2, ih)
    else:
        nh = int(iw / target); box = (0, (ih - nh) // 2, iw, (ih + nh) // 2)
    out = os.path.join(TMP, "%s_%dx%d.jpg" % (key, int(w), int(h)))
    if not os.path.exists(out):
        os.makedirs(TMP, exist_ok=True)
        im.crop(box).convert("RGB").save(out, quality=92)
    return out


def photo(slide, path, x, y, w, h, r=16, key="img"):
    """真圆角图片：圆角矩形 + blipFill 注入。path 可为本地文件或 assets 下的文件名"""
    p = path if os.path.exists(path) else os.path.join(A, path)
    p = _fit_crop(p, w, h, key + os.path.basename(p).replace(".jpg", "").replace(".png", ""))
    shp = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PX(x), PX(y), PX(w), PX(h))
    strip_style(shp)
    shp.adjustments[0] = min(0.5, r / float(min(w, h)))
    shp.line.fill.background()
    part, rid = slide.part.get_or_add_image_part(p)
    _set_fill_xml(shp, '<a:blipFill %s rotWithShape="1"><a:blip r:embed="%s"/>'
                       '<a:stretch><a:fillRect/></a:stretch></a:blipFill>' % (nsdecls("a", "r"), rid))
    return shp


def _runs(p, runs, size, color, bold, ls=None, sp=None, font=FONT):
    for text, o in runs:
        r = p.add_run()
        r.text = text
        f = r.font
        f.size = Pt(o.get("size", size))
        f.bold = o.get("bold", bold)
        f.name = font
        f.color.rgb = RGBColor.from_string(o.get("color", color))
        rPr = r._r.get_or_add_rPr()
        rPr.set("spc", str(int((o.get("sp", sp or 0)) * 100)))
        for tag in ("a:ea", "a:cs"):
            for e in rPr.findall(qn(tag)):
                rPr.remove(e)
        rPr.append(parse_xml('<a:ea %s typeface="%s"/>' % (nsdecls("a"), font)))
        rPr.append(parse_xml('<a:cs %s typeface="%s"/>' % (nsdecls("a"), font)))
    if ls:
        p.line_spacing = ls
    return p


def T(slide, x, y, w, h, lines, size=13, color=MUTED, bold=False, align="l", ls=1.45,
      sp=0, anchor="t", font=FONT, wrap=True):
    """文本。lines: ["行1"] 或 [[("正文",{}),("高亮数字",{"color":ORANGE,"bold":True})], ...]
    中文窄框务必显式拆行，别赌自动折行。"""
    box = slide.shapes.add_textbox(PX(x), PX(y), PX(w), PX(h))
    tf = box.text_frame
    tf.word_wrap = wrap
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "m": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    tf.auto_size = None
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT, "j": PP_ALIGN.JUSTIFY}[align]
        runs = [(line, {})] if isinstance(line, str) else line
        _runs(p, runs, size, color, bold, ls=ls, sp=sp)
    return box


def label(slide, x, y, text, color=GOLD, size=11.5, w=300, align="l"):
    return T(slide, x, y, w, 18, [text], size=size, color=color, ls=1.0, sp=1.2, align=align)


def dot(slide, x, y, d=7, color=INK, alpha=None):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, PX(x), PX(y), PX(d), PX(d))
    strip_style(s)
    s.line.fill.background()
    alpha_fill(s, color, alpha if alpha is not None else 1.0)
    return s


def rule(slide, x, y, w, color=INK, alpha=0.10, lw=1):
    """水平细线：必须用 1px 矩形，不要用 connector（connector 在 Keynote 会加粗变黑）"""
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PX(x), PX(y), PX(w), PX(max(1, lw)))
    strip_style(s)
    s.line.fill.background()
    alpha_fill(s, color, alpha)
    return s


def vline(slide, x, y, h, color=INK, alpha=0.12, lw=1):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PX(x), PX(y), PX(max(1, lw)), PX(h))
    strip_style(s)
    s.line.fill.background()
    alpha_fill(s, color, alpha)
    return s


def topbar(slide, l, r=None, n=None):
    """页眉：左=章节标识，右=关键词，右下=页码"""
    T(slide, 56, 26, 420, 18, [l], size=11.5, color=MUTED, ls=1.0, sp=1.6)
    if r:
        T(slide, 460, 26, 444, 18, [r], size=11.5, color=MUTED, align="r", ls=1.0)
    if n:
        T(slide, 856, 504, 48, 18, ["%02d" % n], size=11.5, color=MUTED, align="r", ls=1.0)


def h1(slide, text, y=54, size=32, w=848, color=INK):
    return T(slide, 56, y, w, size * 1.4, [text], size=size, color=color, bold=True, ls=1.15, sp=-0.3)


def sub(slide, text, y=100, color=None, size=15, w=760):
    return T(slide, 56, y, w, 26, [text], size=size, color=color or MUTED, ls=1.2)


def stepnum(slide, x, y, n, d=30, color=INK, fill=None, alpha=0.0):
    if fill:
        c = slide.shapes.add_shape(MSO_SHAPE.OVAL, PX(x), PX(y), PX(d), PX(d))
        strip_style(c)
        c.line.fill.background()
        alpha_fill(c, fill, alpha if alpha else 1.0)
    T(slide, x, y + d * 0.5 - 9, d, 18, ["%02d" % n], size=11, color=color, bold=True, align="c", ls=1.0)


# ---------------------------------------------------------------- 全局字体
def _iter_runs(shape):
    if shape.has_text_frame:
        for p in shape.text_frame.paragraphs:
            for run in p.runs:
                yield run
    if getattr(shape, "has_table", False) and shape.has_table:
        for row in shape.table.rows:
            for cell in row.cells:
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        yield run
    if shape.shape_type == 6:  # group
        for sp in shape.shapes:
            for run in _iter_runs(sp):
                yield run


def unify_font(prs, font=FONT):
    """整份 pptx 统一字体（含未重做的页）：latin/ea/cs 三处都写"""
    for sl in prs.slides:
        for sh in sl.shapes:
            for run in _iter_runs(sh):
                run.font.name = font
                rPr = run.font._rPr
                for tag in ("a:ea", "a:cs"):
                    e = rPr.find(qn(tag))
                    if e is None:
                        e = rPr.makeelement(qn(tag), {})
                        rPr.append(e)
                    e.set("typeface", font)


def rebuild(src, out, builders, pages=None):
    """整页重建器。builders: {页码: fn(slide)}；pages 必须一次传全部要重做的页，否则先做的页会被回滚"""
    prs = Presentation(src)
    for pno in (pages if pages is not None else sorted(builders)):
        s = prs.slides[pno - 1]
        clear(s)
        builders[pno](s)
    unify_font(prs)
    prs.save(out)
    return out