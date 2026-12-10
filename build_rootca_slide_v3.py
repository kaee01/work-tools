# -*- coding: utf-8 -*-
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from lxml import etree

NAVY = RGBColor(0x1F, 0x38, 0x64)
NAVY2 = RGBColor(0x2E, 0x5A, 0x88)
GRAY = RGBColor(0x59, 0x59, 0x59)
LGRAY = RGBColor(0x8A, 0x95, 0xA5)
BORDER = RGBColor(0x9D, 0xC3, 0xE0)
LIGHT_BG = RGBColor(0xF2, 0xF6, 0xFB)
ART_BG = RGBColor(0xF7, 0xFA, 0xFD)
GREEN_BG = RGBColor(0xE0, 0xF2, 0xE2)
GREEN_TX = RGBColor(0x1E, 0x7B, 0x34)
RED_BG = RGBColor(0xFD, 0xE4, 0xE4)
RED_TX = RGBColor(0xC0, 0x00, 0x00)
AMBER_BG = RGBColor(0xFF, 0xF3, 0xD6)
AMBER_TX = RGBColor(0x9C, 0x65, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
DARK = RGBColor(0x20, 0x20, 0x20)
GOLD = RGBColor(0xE8, 0xA8, 0x13)
FONT = "Meiryo UI"
MONO = "Consolas"

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
slide = prs.slides.add_slide(prs.slide_layouts[6])
slide.background.fill.solid()
slide.background.fill.fore_color.rgb = RGBColor(0xFB, 0xFC, 0xFE)


def soft_shadow(shape, blur=38100, dist=11430, alpha=30000):
    spPr = shape._element.spPr
    el = spPr.find(qn('a:effectLst'))
    if el is None:
        el = etree.SubElement(spPr, qn('a:effectLst'))
    shdw = etree.SubElement(el, qn('a:outerShdw'))
    shdw.set('blurRad', str(blur))
    shdw.set('dist', str(dist))
    shdw.set('dir', '2700000')
    shdw.set('rotWithShape', '0')
    clr = etree.SubElement(shdw, qn('a:srgbClr'))
    clr.set('val', '5B7290')
    a = etree.SubElement(clr, qn('a:alpha'))
    a.set('val', str(alpha))


def set_gradient(shape, hex1, hex2, ang=5400000):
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
            s.adjustments[0] = 0.055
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


def text(x, y, w, h, paras, size=12, bold=False, color=DARK, align=PP_ALIGN.LEFT,
         anchor=MSO_ANCHOR.TOP, font=FONT):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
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


# ===== background deco =====
oval(11.3, -1.5, 3.6, 3.6, fill=RGBColor(0xEE, 0xF4, 0xFA))
oval(-1.2, 5.9, 3.2, 3.2, fill=RGBColor(0xF0, 0xF6, 0xF3))

# ===== top accent strip =====
strip = box(0, 0, 13.333, 0.1, fill=NAVY)
set_gradient(strip, "1F3864", "359E8F", ang=0)

# ===== header =====
text(0.3, 0.24, 12.73, 0.3, "ROOT CA CERTIFICATE & PRIVATE KEY — INVESTIGATION SUMMARY",
     size=10.5, bold=True, color=RGBColor(0x7F, 0xA8, 0xCC), align=PP_ALIGN.CENTER, font=MONO)
text(0.3, 0.5, 12.73, 0.72, "ルートCA証明書・秘密鍵の取得対応 調査フローと現状結果",
     size=27, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
text(0.3, 1.22, 12.73, 0.4,
     "調査対象：vManageおよび構築用Windows端末におけるCA証明書と秘密鍵の探索",
     size=13, color=GRAY, align=PP_ALIGN.CENTER)
chip = box(11.35, 0.28, 1.55, 0.42, fill=AMBER_BG, round_=True)
shape_text(chip, "● 対応中", size=11.5, color=AMBER_TX)

cols = [
    {"head": "① vManage GUI からの取得", "grad": ("2E75B6", "4A90C4"),
     "caption": "ルートCA証明書の取得", "badge": "✔ 取得完了 (root-ca.crt)",
     "badge_bg": GREEN_BG, "badge_tx": GREEN_TX,
     "desc": ["vManage管理画面より", "ルートCA証明書を取得"], "art": "gui"},
    {"head": "② vManage CLI (vshell) 調査", "grad": ("2E86AB", "4FA8BF"),
     "caption": "証明書・秘密鍵の格納先調査", "badge": "格納先調査（未検出）",
     "badge_bg": AMBER_BG, "badge_tx": AMBER_TX,
     "desc": ["vshell等で証明書・秘密鍵の", "保管ディレクトリを探索"], "art": "term"},
    {"head": "③ 構築用Windows端末の検索", "grad": ("2E9595", "4FB3AC"),
     "caption": "ファイル検索（.key/.pem）", "badge": "✕ 該当ファイルなし",
     "badge_bg": RED_BG, "badge_tx": RED_TX,
     "desc": ["作業端末内のローカルドライブ、", "構築資材フォルダを検索"], "art": "search"},
    {"head": "④ MMC（証明書ストア）確認", "grad": ("359E8F", "57B8A6"),
     "caption": "Windows証明書ストア確認", "badge": "✕ 秘密鍵なし（証明書のみ）",
     "badge_bg": RED_BG, "badge_tx": RED_TX,
     "desc": ["MMC経由で秘密鍵の有無を", "確認するが保持形跡なし"], "art": "mmc"},
]

X0, Y0, CW, CH, GAP = 0.3, 1.78, 2.98, 3.72, 0.27
for i, c in enumerate(cols):
    x = X0 + i * (CW + GAP)
    box(x, Y0, CW, CH, fill=WHITE, line=BORDER, line_w=1.25, round_=True, shadow=True)
    hd = box(x, Y0, CW, 0.52, fill=NAVY, round_=True)
    set_gradient(hd, c["grad"][0], c["grad"][1], ang=0)
    shape_text(hd, c["head"], size=12.5)
    ax, ay, aw, ah = x + 0.18, Y0 + 0.66, CW - 0.36, 1.24
    box(ax, ay, aw, ah, fill=ART_BG, round_=True)
    if c["art"] == "term":
        t = box(ax + 0.06, ay + 0.06, aw - 0.12, ah - 0.12, fill=RGBColor(0x1E, 0x1E, 0x1E), round_=True)
        for d, dc in enumerate([RGBColor(0xFF, 0x5F, 0x57), RGBColor(0xFE, 0xBC, 0x2E), RGBColor(0x28, 0xC8, 0x40)]):
            oval(ax + 0.18 + d * 0.17, ay + 0.14, 0.09, 0.09, fill=dc)
        tf = t.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.12)
        tf.margin_top = Inches(0.28)
        p = tf.paragraphs[0]
        r = p.add_run()
        r.text = 'vshell: find / -name "*.key"'
        r.font.size = Pt(10.5)
        r.font.name = MONO
        r.font.color.rgb = RGBColor(0x7E, 0xE3, 0x8A)
        p2 = tf.add_paragraph()
        r2 = p2.add_run()
        r2.text = "→ (no results) ▊"
        r2.font.size = Pt(10.5)
        r2.font.name = MONO
        r2.font.color.rgb = RGBColor(0x9A, 0x9A, 0x9A)
    elif c["art"] == "gui":
        gx, gy, gw, gh = ax + 0.14, ay + 0.1, aw - 0.28, ah - 0.2
        box(gx, gy, gw, gh, fill=WHITE, line=BORDER, round_=True)
        box(gx, gy, gw, 0.24, fill=RGBColor(0xD6, 0xE4, 0xF2), round_=True)
        for d in range(3):
            oval(gx + 0.08 + d * 0.15, gy + 0.07, 0.08, 0.08, fill=RGBColor(0x8E, 0xA8, 0xC8))
        text(gx + 0.58, gy + 0.02, gw - 0.65, 0.2, "vManage Web Dashboard", size=7.5, color=GRAY)
        box(gx + 0.09, gy + 0.32, 0.38, gh - 0.4, fill=RGBColor(0xEA, 0xF1, 0xF8), round_=True)
        box(gx + 0.57, gy + 0.34, gw - 0.72, 0.12, fill=RGBColor(0xD6, 0xE4, 0xF2))
        box(gx + 0.57, gy + 0.52, gw - 0.72, 0.12, fill=RGBColor(0xD6, 0xE4, 0xF2))
        oval(gx + 0.6, gy + 0.68, 0.3, 0.3, fill=RGBColor(0x2E, 0x75, 0xB6))
        oval(gx + 0.67, gy + 0.75, 0.16, 0.16, fill=WHITE)
        fc = box(gx + gw - 1.06, gy + 0.66, 0.98, 0.3, fill=GREEN_BG, round_=True)
        shape_text(fc, "✔ root-ca.crt", size=8, color=GREEN_TX, font=MONO)
    elif c["art"] == "search":
        box(ax + 0.26, ay + 0.18, 1.0, 0.68, fill=RGBColor(0xFF, 0xE1, 0x8A), line=RGBColor(0xD9, 0xB4, 0x4A), round_=True)
        box(ax + 0.46, ay + 0.36, 1.0, 0.68, fill=RGBColor(0xFF, 0xEC, 0xA8), line=RGBColor(0xD9, 0xB4, 0x4A), round_=True)
        sb = box(ax + 0.56, ay + 0.28, aw - 0.8, 0.44, fill=WHITE, line=BORDER, round_=True, shadow=True)
        shape_text(sb, "*.key / *.pem", size=12, bold=True, color=GRAY, font=MONO)
        oval(ax + aw - 0.6, ay + 0.56, 0.4, 0.4, fill=None, line=NAVY2, line_w=3.0)
        handle = box(ax + aw - 0.3, ay + 0.9, 0.09, 0.28, fill=NAVY2, round_=True)
        handle.rotation = -45
        xc = oval(ax + 0.24, ay + 0.82, 0.3, 0.3, fill=RED_BG)
        shape_text(xc, "✕", size=10, color=RED_TX)
    elif c["art"] == "mmc":
        mx, my, mw, mh = ax + 0.14, ay + 0.1, aw - 0.28, ah - 0.2
        box(mx, my, mw, mh, fill=WHITE, line=BORDER, round_=True)
        box(mx, my, mw, 0.24, fill=RGBColor(0xE3, 0xE3, 0xE3), round_=True)
        text(mx + 0.1, my + 0.03, mw - 0.2, 0.2, "Microsoft Management Console", size=7, color=GRAY, font=MONO)
        box(mx + 0.12, my + 0.36, 0.72, 0.12, fill=RGBColor(0xD6, 0xE4, 0xF2))
        box(mx + 0.24, my + 0.55, 0.72, 0.12, fill=RGBColor(0xE7, 0xEE, 0xF7))
        box(mx + 0.24, my + 0.74, 0.72, 0.12, fill=RGBColor(0xE7, 0xEE, 0xF7))
        xb = oval(mx + mw - 0.6, my + 0.36, 0.42, 0.42, fill=RED_BG)
        shape_text(xb, "✕", size=14, color=RED_TX)
        text(mx + mw - 0.7, my + 0.82, 0.62, 0.18, "no key", size=7, color=RED_TX, align=PP_ALIGN.CENTER, font=MONO)
    text(x + 0.1, Y0 + 2.0, CW - 0.2, 0.4, c["caption"], size=13, bold=True,
         color=NAVY, align=PP_ALIGN.CENTER)
    b = box(x + 0.28, Y0 + 2.5, CW - 0.56, 0.42, fill=c["badge_bg"], round_=True)
    shape_text(b, c["badge"], size=11, color=c["badge_tx"])
    text(x + 0.12, Y0 + 3.02, CW - 0.24, 0.6, c["desc"], size=10,
         color=GRAY, align=PP_ALIGN.CENTER)
    if i < 3:
        ar = slide.shapes.add_shape(MSO_SHAPE.CHEVRON, Inches(x + CW + 0.015),
                                    Inches(Y0 + 1.6), Inches(0.24), Inches(0.3))
        ar.fill.solid()
        ar.fill.fore_color.rgb = RGBColor(0x7F, 0xA8, 0xCC)
        ar.line.fill.background()
        ar.shadow.inherit = False

BY, BH = 5.72, 1.5
box(X0, BY, 8.35, BH, fill=WHITE, line=BORDER, line_w=1.25, round_=True, shadow=True)
rh = box(X0, BY, 8.35, 0.45, fill=NAVY, round_=True)
set_gradient(rh, "1F3864", "2E5A88", ang=0)
tf = rh.text_frame
tf.word_wrap = True
tf.vertical_anchor = MSO_ANCHOR.MIDDLE
tf.margin_left = Inches(0.15)
p = tf.paragraphs[0]
for txt, st in [("【調査結果】", {"bold": True}),
                ("ルートCA証明書：取得済み（", {}),
                ("✔", {"color": RGBColor(0x7E, 0xE3, 0x8A), "bold": True}),
                ("）／ 対になる秘密鍵：未取得・所在不明（", {}),
                ("✕", {"color": RGBColor(0xFF, 0x8A, 0x8A), "bold": True}),
                ("）", {})]:
    r = p.add_run()
    r.text = txt
    r.font.size = Pt(12.5)
    r.font.name = FONT
    r.font.bold = st.get("bold", False)
    r.font.color.rgb = st.get("color", WHITE)

cert = oval(X0 + 0.28, BY + 0.66, 0.44, 0.44, fill=GREEN_BG)
shape_text(cert, "✔", size=15, color=GREEN_TX)
text(X0 + 0.85, BY + 0.6, 3.3, 0.85,
     [[("Root CA Certificate", {"bold": True, "size": 13.5, "color": NAVY})],
      [("（取得済み）", {"size": 11, "color": GREEN_TX, "bold": True})]])
box(X0 + 4.25, BY + 0.6, 0.014, 0.8, fill=BORDER)
keyc = oval(X0 + 4.5, BY + 0.66, 0.44, 0.44, fill=RGBColor(0xFD, 0xF0, 0xD5))
shape_text(keyc, "？", size=14, color=GOLD)
text(X0 + 5.07, BY + 0.6, 3.1, 0.85,
     [[("未取得・所在不明", {"bold": True, "size": 13.5, "color": RED_TX})],
      [("(No Key Found)", {"size": 11, "color": GRAY, "font": MONO})]])

NX = X0 + 8.6
box(NX, BY, 4.13, BH, fill=LIGHT_BG, line=BORDER, line_w=1.25, round_=True, shadow=True)
env = oval(NX + 0.2, BY + 0.18, 0.4, 0.4, fill=WHITE, line=BORDER)
shape_text(env, "✉", size=14, color=NAVY2)
text(NX + 0.7, BY + 0.14, 3.3, 0.4,
     [[("【次の対応】", {"bold": True, "color": NAVY, "size": 12.5}),
       (" 構築担当者への確認", {"size": 11.5, "color": DARK})]])
text(NX + 0.22, BY + 0.62, 3.75, 0.85,
     [[("構築担当者への確認・ヒアリング実施", {"bold": True, "size": 12, "color": NAVY})],
      [("「構築時の秘密鍵の保管場所・投入方法について確認中」", {"size": 10.5, "color": GRAY})]])

box(0.3, 7.18, 12.73, 0.012, fill=RGBColor(0xD6, 0xE4, 0xF2))
text(0.3, 7.24, 6.0, 0.22, "ルートCA証明書・秘密鍵 取得対応 調査サマリ", size=9, color=LGRAY)
text(10.33, 7.24, 2.7, 0.22, "2026年12月10日", size=9, color=LGRAY, align=PP_ALIGN.RIGHT)

prs.save("/home/hatch/workspace/powerpoint/rootca-investigation-summary.pptx")
print("saved")
