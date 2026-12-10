# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

NAVY = RGBColor(0x1F, 0x38, 0x64)
GRAY = RGBColor(0x59, 0x59, 0x59)
LGRAY = RGBColor(0x8A, 0x95, 0xA5)
BORDER = RGBColor(0x9D, 0xC3, 0xE0)
ART_BG = RGBColor(0xF7, 0xFA, 0xFD)
GREEN_BG = RGBColor(0xE0, 0xF2, 0xE2)
GREEN_TX = RGBColor(0x1E, 0x7B, 0x34)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x20, 0x20, 0x20)
ORANGE = RGBColor(0xE8, 0x6B, 0x2E)
TAGBLUE = RGBColor(0x2E, 0x75, 0xB6)
ATTR = RGBColor(0xB0, 0x5A, 0x00)
FONT = "Meiryo UI"
MONO = "Consolas"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xFB, 0xFC, 0xFE)


def soft_shadow(shape, alpha=30000):
    spPr = shape._element.spPr
    el = spPr.find(qn('a:effectLst'))
    if el is None:
        el = etree.SubElement(spPr, qn('a:effectLst'))
    shdw = etree.SubElement(el, qn('a:outerShdw'))
    shdw.set('blurRad', '38100')
    shdw.set('dist', '11430')
    shdw.set('dir', '2700000')
    shdw.set('rotWithShape', '0')
    clr = etree.SubElement(shdw, qn('a:srgbClr'))
    clr.set('val', '5B7290')
    a = etree.SubElement(clr, qn('a:alpha'))
    a.set('val', str(alpha))


def set_gradient(shape, hex1, hex2, ang=0):
    sp = shape._element.spPr
    for tag in ('a:noFill', 'a:solidFill', 'a:gradFill', 'a:blipFill', 'a:pattFill', 'a:grpFill'):
        e = sp.find(qn(tag))
        if e is not None:
            sp.remove(e)
    xml = ('<a:gradFill xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" rotWithShape="1">'
           '<a:gsLst>'
           '<a:gs pos="0"><a:srgbClr val="%s"/></a:gs>'
           '<a:gs pos="100000"><a:srgbClr val="%s"/></a:gs>'
           '</a:gsLst>'
           '<a:lin ang="%d" scaled="1"/>'
           '</a:gradFill>') % (hex1, hex2, ang)
    grad = etree.fromstring(xml)
    ln = sp.find(qn('a:ln'))
    if ln is not None:
        ln.addprevious(grad)
    else:
        sp.append(grad)


def box(x, y, w, h, fill=None, line=None, line_w=1.0, round_=False, shadow=False):
    shp_type = MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE
    s = slide.shapes.add_shape(shp_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if round_:
        try:
            s.adjustments[0] = 0.06
        except Exception:
            pass
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(line_w)
    s.shadow.inherit = False
    if shadow:
        soft_shadow(s)
    return s


def oval(x, y, w, h, fill=None, line=None, line_w=1.0):
    s = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    if fill is None:
        s.fill.background()
    else:
        s.fill.solid()
        s.fill.fore_color.rgb = fill
    if line is None:
        s.line.fill.background()
    else:
        s.line.color.rgb = line
        s.line.width = Pt(line_w)
    s.shadow.inherit = False
    return s


def text(x, y, w, h, paras, size=12, bold=False, color=DARK, align=PP_ALIGN.LEFT, font=FONT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Inches(0.04)
    tf.margin_top = tf.margin_bottom = 0
    if isinstance(paras, str):
        paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if isinstance(para, str):
            para = [(para, {})]
        for txt, st in para:
            r = p.add_run()
            r.text = txt
            r.font.size = Pt(st.get("size", size))
            r.font.bold = st.get("bold", bold)
            r.font.name = st.get("font", font)
            r.font.color.rgb = st.get("color", color)
    return tb


def shape_text(s, txt, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER, font=FONT):
    tf = s.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.05)
    tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = txt
    r.font.size = Pt(size)
    r.font.bold = bold
    r.font.name = font
    r.font.color.rgb = color


def file_chip(x, y, w, label, chip_bg, chip_tx, tag):
    box(x, y, w, 0.46, fill=WHITE, line=BORDER, round_=True, shadow=True)
    t = box(x + 0.06, y + 0.09, 0.46, 0.27, fill=chip_bg, round_=True)
    shape_text(t, tag, size=8, color=chip_tx)
    text(x + 0.58, y + 0.1, w - 0.62, 0.28, label, size=10.5, bold=True, color=DARK, font=MONO)


# background deco
oval(11.4, -1.6, 3.6, 3.6, fill=RGBColor(0xEE, 0xF4, 0xFA))
oval(-1.3, 6.0, 3.2, 3.2, fill=RGBColor(0xF0, 0xF6, 0xF3))

strip = box(0, 0, 13.333, 0.1, fill=NAVY)
set_gradient(strip, "1F3864", "359E8F")

text(0.3, 0.26, 12.73, 0.3, "HOW TO USE — MAKE-XML", size=10.5, bold=True,
     color=RGBColor(0x7F, 0xA8, 0xCC), align=PP_ALIGN.CENTER, font=MONO)
text(0.3, 0.52, 12.73, 0.7, "make-xml の使い方", size=29, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
text(0.3, 1.24, 12.73, 0.4, "コンソールログから unit2-config.xml を作って、ブラウザで確認する（4ステップ）",
     size=13, color=GRAY, align=PP_ALIGN.CENTER)
box(6.17, 1.62, 1.0, 0.03, fill=RGBColor(0xBD, 0xD3, 0xEC))

steps = [
    {"num": "1", "grad": ("2E75B6", "4A90C4"), "title": "同じフォルダに置く",
     "desc": ["make-xml.bat と make-xml.ps1 は", "必ず同じフォルダに置く"], "art": "folder"},
    {"num": "2", "grad": ("2E86AB", "4FA8BF"), "title": "ログを落とす",
     "desc": ["コンソールログのファイルを", "make-xml.bat の上に落とす"], "art": "drop"},
    {"num": "3", "grad": ("2E9595", "4FB3AC"), "title": "XMLができあがり",
     "desc": ["ログと同じフォルダに", "unit2-config.xml が作られる"], "art": "xml"},
    {"num": "4", "grad": ("359E8F", "57B8A6"), "title": "ブラウザで確認",
     "desc": ["XMLをブラウザで開いて", "ツリー表示になればOK"], "art": "browser"},
]

X0, Y0, CW, CH, GAP = 0.3, 1.82, 2.98, 4.15, 0.27
for i, st in enumerate(steps):
    x = X0 + i * (CW + GAP)
    box(x, Y0, CW, CH, fill=WHITE, line=BORDER, line_w=1.25, round_=True, shadow=True)
    hd = box(x, Y0, CW, 0.56, fill=NAVY, round_=True)
    set_gradient(hd, st["grad"][0], st["grad"][1])
    tf = hd.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.14)
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = st["num"] + "  "
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.name = FONT
    r.font.color.rgb = RGBColor(0xC9, 0xE2, 0xF5)
    r2 = p.add_run()
    r2.text = st["title"]
    r2.font.size = Pt(13.5)
    r2.font.bold = True
    r2.font.name = FONT
    r2.font.color.rgb = WHITE
    ax, ay, aw, ah = x + 0.18, Y0 + 0.74, CW - 0.36, 2.3
    box(ax, ay, aw, ah, fill=ART_BG, round_=True)
    if st["art"] == "folder":
        box(ax + 0.2, ay + 0.35, 1.0, 0.7, fill=RGBColor(0xFF, 0xE1, 0x8A), line=RGBColor(0xD9, 0xB4, 0x4A), round_=True)
        box(ax + 0.38, ay + 0.53, 1.0, 0.7, fill=RGBColor(0xFF, 0xEC, 0xA8), line=RGBColor(0xD9, 0xB4, 0x4A), round_=True)
        text(ax + 0.44, ay + 0.68, 0.9, 0.28, "フォルダ", size=9.5, bold=True, color=GRAY, align=PP_ALIGN.CENTER)
        file_chip(ax + 0.55, ay + 1.35, 1.95, "make-xml.bat", RGBColor(0xE3, 0xE3, 0xE3), GRAY, "BAT")
        file_chip(ax + 0.55, ay + 0.78, 1.95, "make-xml.ps1", RGBColor(0xD6, 0xE4, 0xF2), NAVY, "PS1")
    elif st["art"] == "drop":
        file_chip(ax + 0.3, ay + 0.22, 1.95, "console.log", RGBColor(0xE3, 0xE3, 0xE3), GRAY, "LOG")
        ar = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(ax + 1.05), Inches(ay + 0.8), Inches(0.36), Inches(0.5))
        ar.fill.solid()
        ar.fill.fore_color.rgb = ORANGE
        ar.line.fill.background()
        ar.shadow.inherit = False
        zone = box(ax + 0.22, ay + 1.38, 2.11, 0.6, fill=RGBColor(0xFF, 0xF1, 0xE4), line=ORANGE, line_w=1.25, round_=True)
        t = box(ax + 0.36, ay + 1.54, 0.46, 0.27, fill=RGBColor(0xE3, 0xE3, 0xE3), round_=True)
        shape_text(t, "BAT", size=8, color=GRAY)
        text(ax + 0.88, ay + 1.55, 1.35, 0.28, "make-xml.bat", size=10.5, bold=True, color=DARK, font=MONO)
        text(ax + 1.5, ay + 2.0, 1.1, 0.28, "ここへ落とす", size=9.5, bold=True, color=ORANGE)
    elif st["art"] == "xml":
        big = box(ax + 0.3, ay + 0.35, aw - 0.6, 1.05, fill=WHITE, line=BORDER, round_=True, shadow=True)
        t = box(ax + 0.42, ay + 0.48, 0.55, 0.3, fill=GREEN_BG, round_=True)
        shape_text(t, "XML", size=9.5, color=GREEN_TX)
        text(ax + 0.42, ay + 0.82, aw - 0.85, 0.32, "unit2-config.xml", size=12.5, bold=True, color=NAVY, font=MONO)
        ok = oval(ax + aw - 0.78, ay + 1.5, 0.56, 0.56, fill=GREEN_BG)
        set_gradient(ok, "57B8A6", "359E8F")
        shape_text(ok, "✔", size=16, color=WHITE)
        text(ax + 0.3, ay + 1.62, 1.6, 0.3, "完成！", size=13, bold=True, color=GREEN_TX)
    elif st["art"] == "browser":
        bx, by, bw, bh = ax + 0.12, ay + 0.15, aw - 0.24, ah - 0.3
        box(bx, by, bw, bh, fill=WHITE, line=BORDER, round_=True, shadow=True)
        box(bx, by, bw, 0.3, fill=RGBColor(0xD6, 0xE4, 0xF2), round_=True)
        for d, dc in enumerate([RGBColor(0xFF, 0x5F, 0x57), RGBColor(0xFE, 0xBC, 0x2E), RGBColor(0x28, 0xC8, 0x40)]):
            oval(bx + 0.09 + d * 0.15, by + 0.1, 0.08, 0.08, fill=dc)
        ub = box(bx + 0.6, by + 0.06, bw - 0.72, 0.19, fill=WHITE, round_=True)
        shape_text(ub, "unit2-config.xml", size=7.5, bold=False, color=GRAY, align=PP_ALIGN.LEFT, font=MONO)
        text(bx + 0.12, by + 0.42, bw - 0.2, 1.3,
             [[("- ", {"color": ORANGE, "bold": True}), ("<config ", {"color": TAGBLUE}),
               ('version="11.1"', {"color": ATTR}), (">", {"color": TAGBLUE})],
              [("   - ", {"color": ORANGE, "bold": True}), ("<devices>", {"color": TAGBLUE})],
              [("      - ", {"color": ORANGE, "bold": True}), ("<entry ", {"color": TAGBLUE}),
               ('name="..."', {"color": ATTR}), (">", {"color": TAGBLUE})],
              [("         <deviceconfig>", {"color": GRAY})],
              [("         ...", {"color": GRAY})]],
             size=8.5, font=MONO)
        okb = box(bx + 0.55, by + bh - 0.42, bw - 1.1, 0.32, fill=GREEN_BG, round_=True)
        shape_text(okb, "✔ ツリー表示 ＝ OK", size=9.5, color=GREEN_TX)
    text(x + 0.12, Y0 + 3.22, CW - 0.24, 0.85, st["desc"], size=11, color=GRAY, align=PP_ALIGN.CENTER)
    if i < 3:
        ar = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x + CW + 0.015), Inches(Y0 + 1.9), Inches(0.24), Inches(0.32))
        ar.fill.solid()
        ar.fill.fore_color.rgb = RGBColor(0x7F, 0xA8, 0xCC)
        ar.line.fill.background()
        ar.shadow.inherit = False

note = box(0.3, 6.22, 12.73, 0.66, fill=NAVY, round_=True, shadow=True)
set_gradient(note, "1F3864", "2E5A88")
text(0.55, 6.38, 12.3, 0.35,
     [[("注意：", {"bold": True, "color": RGBColor(0xFF, 0xD9, 0x66)}),
       ("入力ログのファイル名はなんでもOK。出力される名前は unit2-config.xml で固定。エラー表示が出たらXMLが壊れている。", {"color": WHITE})]],
     size=12)
text(0.3, 7.02, 6.0, 0.22, "make-xml 使い方", size=9, color=LGRAY)
text(10.33, 7.02, 2.7, 0.22, "2026年12月10日", size=9, color=LGRAY, align=PP_ALIGN.RIGHT)

prs.save("/home/hatch/workspace/powerpoint/make-xml-usage.pptx")
print("saved")
