#!/usr/bin/env python3
"""Pop Mart group case, refined from the original deck.

Same slides, same words, same numbers, same photographs. The original
blush paper, red wordmark and white cards stay. Teal, the complement of
the brand red, is used only where the argument turns: the decline, the
back end, a threat, a thin source.

Who presents is not fixed. Edit the ROSTER block and rebuild:

    python3 build_deck.py

- ROADMAP_WHO: the five speaker lines on the roadmap.
- TEAM_NAMES: optional names on the team slide. Empty keeps the photo card.
- SLIDE_SPEAKER: a quiet footer label. Set a slide to "" to hide it.
- The group-members line is ordinary text. Type the names in PowerPoint.

Speaker notes keep the original script.
"""

from __future__ import annotations

import os
import sys
from xml.etree import ElementTree as ET

from lxml import etree
from PIL import Image, ImageChops, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ---------------------------------------------------------------------------
# ROSTER
# ---------------------------------------------------------------------------

SLIDE_SPEAKER: dict[int, str] = {}
for _slides, _label in (
    (range(1, 5), "Speaker 1"),
    (range(5, 8), "Speaker 2"),
    (range(8, 11), "Speaker 3"),
    (range(11, 14), "Speaker 4"),
    (range(14, 17), "Speaker 5"),
    (range(17, 20), "Speaker 6"),
    (range(20, 23), "Speaker 7"),
    (range(23, 26), "Speaker 8"),
    (range(26, 31), "Speaker 9"),
):
    for _n in _slides:
        SLIDE_SPEAKER[_n] = _label

ROADMAP_WHO = [
    "Speakers 1–3",
    "Speakers 4–5",
    "Speaker 6",
    "Speakers 7–8",
    "Speaker 9",
]

TEAM_NAMES: list[str] = []

# ---------------------------------------------------------------------------
# Colour
# Red is the brand. Teal is its complement, and only the counter-argument.
# ---------------------------------------------------------------------------

RED = (194, 65, 75)
RED_DEEP = (150, 42, 54)
TEAL = (14, 99, 105)
TEAL_DEEP = (10, 74, 79)
PAPER = (248, 236, 233)
BLUSH = (231, 196, 186)
BLUSH_SOFT = (240, 214, 206)
SAND = (214, 176, 164)
WHITE = (255, 255, 255)
INK = (32, 28, 29)
MUTED = (116, 106, 104)
LINE = (228, 218, 214)
WASH = (252, 245, 243)
TEAL_WASH = (236, 245, 244)
ON_RED = (255, 226, 224)
ON_TEAL = (214, 236, 234)

SW, SH = 13.333333333333334, 7.5
FONT = "Arial"
FONT_R = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
FONT_B = "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
MEDIA = "/tmp/orig-check/ppt/media"
WARNINGS: list[str] = []

NOTES = {
    1: "Speaker 1. Open with the hook: a toy company whose biggest asset is data about its fans. Introduce the group and the five parts.",
    2: "Speaker 1. Explain the structure: it follows the five parts of the course guidelines. Each speaker has about 2.5 minutes.",
    3: "Speaker 1. Pop Mart describes itself less as a toy maker than as an IP platform. Members generate 92.9% of mainland sales (H1 2026). Sources: HKEX filings.",
    4: "Speaker 1. Pop Mart controls most of its channels itself. This is why it can see its customers: stores, Roboshops and its own digital channels all feed the same member data. Sources: HKEX interim 2026 and press.",
    5: "Speaker 2. Revenue x22 in six years, overseas share 17% to 44%. But Q3 2026 fell 45-50% (Americas -70-75%). Keep this tension in mind: it returns in Part 2.",
    6: "Speaker 2. The customer base is young and urban, and members now make almost all mainland sales: this is the raw material for Pop Mart's CRM. The market estimate is useful context but single-source, so present it as an estimate.",
    7: "Speaker 2. Few stores abroad means much of the overseas boom went through online channels, where demand proved volatile. More physical stores could turn one-off buyers into members, as happened in China. Sources: HKEX annual 2025, press.",
    8: "Speaker 3. The protective force is the weak threat of substitutes: a Labubu fan cannot buy Labubu elsewhere legally. So Pop Mart competes on IP and on knowing its customers, and the second asset depends on information systems.",
    9: "Speaker 3. Explain, don't read. Both strengths come from audited results. The inventory interpretation is ours: say so clearly.",
    10: "Speaker 3. The blind box is the core of the business model, so any restriction hits Pop Mart directly. Fakes take sales and damage collectors' trust.",
    11: "Speaker 4. Introduce the four pain points. For each we explain what the data shows, what it costs and how reliable the evidence is. Speaker 4 covers the first two, Speaker 5 the last two.",
    12: "Speaker 4. A 2021 press report says online and offline stock were not integrated, and the two central warehouses were not in sync with stores and Roboshops. The company's own 2020 figures show the scale: 37.9% of revenue online and 1,351 Roboshops.",
    13: "Speaker 4. The turnover figures are audited. The explanation (orders once per cycle, 6-10 months design to shelf) comes from one 2021 press source.",
    14: "Speaker 5. Customers already bought through stores, Roboshops, Tmall and the mini program, but each channel saw a different anonymous buyer. Source: HKEX annual 2020 (2.2 m members).",
    15: "Speaker 5. Some observers claim Pop Mart kept supply short on purpose; the CEO denied 'hunger marketing' and said factories were at full capacity. Either way, scarcity attracted resellers. The systems recorded every purchase accurately but could not tell a fan from a reseller.",
    16: "Speaker 5. This is the limit of Pop Mart's data. Resellers' purchases entered the sales data as if they were real demand, so the extra supply met a smaller real market. Linking it to the bullwhip effect is our interpretation.",
    17: "Speaker 6. Pop Mart never named its vendors or an ERP suite; its filings only confirm HK$346.9m of IPO money for information systems (marketing, logistics, supply chain, warehousing, membership, stores). Vendor and single-press sources are promotional or unconfirmed: say so.",
    18: "Speaker 6. Pop Mart has not bought one big ERP suite. Vendor case studies are promotional, single press reports are unconfirmed: we label each one so the audience knows how much weight to give it.",
    19: "Speaker 6. Laudon: analytical CRM and BI for customer intimacy; supply chain systems still catching up.",
    20: "Speaker 7. A unified CRM is a precondition for this: without one customer record, members could not even be counted across channels. But do not overclaim: repurchase improved only modestly. Systems are an enabler, Labubu was also a cause.",
    21: "Speaker 7. 2021 not reported in our sources. All values from HKEX filings.",
    22: "Speaker 7. Go through the six indicators. Membership is the clear success; loyalty improved only modestly; inventory tells a mixed story; the OMS figure is a vendor claim. Sources: HKEX filings unless stated.",
    23: "Speaker 8. In August 2026 CEO Wang Ning said the boom exposed weaknesses in supply chain, store operations and inventory management, and that fixing them comes before growth. The interim report plans more automation and digitalisation of the supply chain.",
    24: "Speaker 8. The filings show the IT budget was spent more slowly than planned. In August 2026 the CEO said fixing the back end now comes before growth, and the interim report plans more automation and digitalisation of the supply chain.",
    25: "Speaker 8. Laudon: technology, tasks, structure and people must change together. Pop Mart's answer is organizational: a supply chain centre, fixed monthly planning meetings, one data platform. Training is not documented: a gap in the evidence.",
    26: "Speaker 9. For a business built on scarcity and hype, demand forecasting is the most important system of all.",
    27: "Speaker 9. If the back end becomes as strong as the front end, Pop Mart can outlast the Labubu boom. Otherwise its systems will keep amplifying both the highs and the lows.",
    28: "Speaker 9. Close the argument: Pop Mart's IS is a competitive weapon at the front end, but the 2025-26 cycle shows the back end decides whether the growth lasts.",
    29: "Speaker 9. Show the team photo taken on site in Shanghai before the final thank you.",
    30: "Speaker 9. Close and take questions.",
}


def rgb(c):
    return RGBColor(*c)


def hx(c):
    return "{:02X}{:02X}{:02X}".format(*c)


def media(name):
    return os.path.join(MEDIA, name)


def _font(bold):
    return ImageFont.truetype(FONT_B if bold else FONT_R, 64)


def text_width(text, size, bold=False):
    return _font(bold).getlength(text) * (size / 64) / 72


def shadow(shape, blur=38000, dist=14000, alpha=11000):
    spPr = shape._element.spPr
    for old in spPr.findall(qn("a:effectLst")):
        spPr.remove(old)
    xml = (
        f'<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        f'<a:outerShdw blurRad="{blur}" dist="{dist}" dir="2700000" algn="tl" rotWithShape="0">'
        f'<a:srgbClr val="2C2424"><a:alpha val="{alpha}"/></a:srgbClr>'
        f"</a:outerShdw></a:effectLst>"
    )
    spPr.append(etree.fromstring(xml))


def _solid(shape, fill):
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)


def _line(shape, line, width=1.0):
    if line is None:
        shape.line.fill.background()
    else:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(width)


def rect(slide, l, t, w, h, fill, line=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    _solid(sh, fill)
    _line(sh, line)
    return sh


def rrect(slide, l, t, w, h, fill, line=LINE, radius=0.08, do_shadow=False, line_w=1.0):
    sh = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h)
    )
    try:
        sh.adjustments[0] = radius
    except Exception:
        pass
    _solid(sh, fill)
    _line(sh, line, line_w)
    if do_shadow:
        shadow(sh)
    return sh


def oval(slide, l, t, w, h, fill, line=None):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(l), Inches(t), Inches(w), Inches(h))
    _solid(sh, fill)
    _line(sh, line)
    return sh


def card(slide, l, t, w, h, fill=WHITE, line=LINE, radius=0.08, do_shadow=True):
    return rrect(slide, l, t, w, h, fill, line=line, radius=radius, do_shadow=do_shadow)


def _apply_run(run, text, style):
    run.text = text
    size = style.get("size", 15)
    bold = style.get("bold", False)
    color = style.get("color", INK)
    run.font.name = FONT
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.italic = style.get("italic", False)
    run.font.color.rgb = rgb(color)
    if style.get("spc"):
        run.font._element.set("spc", str(int(style["spc"])))
    return size, bold


def tx(slide, l, t, w, h, content, *, align="left", anchor="top", wrap=True, after=0):
    """content: str, or a list of paragraphs of (text, style) runs."""
    if isinstance(content, str):
        paragraphs = [[(p, {})] for p in content.split("\n")]
    elif content and isinstance(content[0], tuple):
        paragraphs = [content]
    elif content and isinstance(content[0], str):
        paragraphs = [[(p, {})] for p in content]
    else:
        paragraphs = content

    box = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = wrap
    tf.auto_size = None
    tf.margin_left = Emu(0)
    tf.margin_right = Emu(0)
    tf.margin_top = Emu(0)
    tf.margin_bottom = Emu(0)
    tf.anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    align_e = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]

    for i, runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align_e
        p.space_before = Pt(0)
        p.space_after = Pt(after if i < len(paragraphs) - 1 else 0)
        for text, style in runs:
            if text == "":
                continue
            run = p.add_run()
            size, bold = _apply_run(run, text, style)
            if not wrap and "\n" not in text and text_width(text, size, bold) > w + 0.08:
                WARNINGS.append(f"wide {text[:48]!r} {text_width(text, size, bold):.2f}in > {w:.2f}in")
    return box


def note(slide, n):
    slide.notes_slide.notes_text_frame.text = NOTES[n]


def header(slide, kicker, title, title_runs=None):
    tx(slide, 0.60, 0.30, 10.5, 0.32, [[(kicker, {"size": 12, "bold": True, "color": RED, "spc": 160})]])
    if title_runs is None:
        title_runs = [[(title, {"size": 28, "bold": True, "color": INK})]]
    tx(slide, 0.58, 0.62, 12.15, 0.78, title_runs)


def footer(slide, page, speaker=""):
    tx(slide, 0.60, 7.08, 6.4, 0.28, [[("POP MART  ·  MIS II group case", {"size": 11, "color": MUTED})]], anchor="middle")
    if speaker:
        tx(slide, 8.15, 7.08, 3.55, 0.28, [[(speaker, {"size": 11, "color": MUTED})]], align="right", anchor="middle")
    if page:
        tx(slide, 12.15, 7.05, 0.62, 0.32, [[(str(page), {"size": 12, "color": MUTED})]], align="right", anchor="middle")


def content(prs, page, kicker, title, title_runs=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    rect(slide, 0, 0, SW, SH, WHITE)
    header(slide, kicker, title, title_runs)
    footer(slide, page, SLIDE_SPEAKER.get(page, ""))
    note(slide, page)
    return slide


def badge(slide, x, y, d, icon, fill):
    oval(slide, x, y, d, d, fill)
    pad = d * 0.24
    if icon and os.path.exists(icon):
        slide.shapes.add_picture(icon, Inches(x + pad), Inches(y + pad), Inches(d - 2 * pad), Inches(d - 2 * pad))


_ROUNDED = {}


def rounded(path, radius):
    key = (path, radius)
    if key in _ROUNDED:
        return _ROUNDED[key]
    im = Image.open(path).convert("RGBA")
    mask = Image.new("L", im.size, 0)
    ImageDraw.Draw(mask).rounded_rectangle((0, 0, im.size[0] - 1, im.size[1] - 1), radius=radius, fill=255)
    im.putalpha(ImageChops.multiply(im.getchannel("A"), mask))
    out = f"/tmp/corp/r-{abs(hash(key))}.png"
    os.makedirs("/tmp/corp", exist_ok=True)
    im.save(out)
    _ROUNDED[key] = out
    return out


def photo(slide, path, l, t, w, h, radius=48, backing=True):
    if backing:
        rrect(slide, l + 0.08, t + 0.10, w, h, SAND, line=None, radius=0.06, do_shadow=False)
    slide.shapes.add_picture(rounded(path, radius), Inches(l), Inches(t), Inches(w), Inches(h))


def cutout(slide, path, l, t, w, h):
    slide.shapes.add_picture(path, Inches(l), Inches(t), Inches(w), Inches(h))


def wordmark_path():
    im = Image.open(media("image-1-2.png")).convert("RGBA")
    bar = im.crop((0, 575, im.width, im.height - 8))
    bar = bar.crop(bar.getbbox())
    os.makedirs("/tmp/corp", exist_ok=True)
    path = "/tmp/corp/wordmark.png"
    bar.save(path)
    return path


def paper_shapes(slide, quiet=False):
    rect(slide, 0, 0, SW, SH, PAPER)
    big = rrect(slide, 8.15, 0.55, 5.7, 5.5, BLUSH, line=None, radius=0.12)
    big.rotation = 8
    soft = rrect(slide, 9.35, 2.85, 4.5, 4.6, BLUSH_SOFT, line=None, radius=0.14)
    soft.rotation = -7
    if not quiet:
        a = rrect(slide, -0.45, 5.35, 1.7, 1.7, WHITE, line=None, radius=0.16)
        a.rotation = 14
        b = rrect(slide, 6.15, -0.55, 1.35, 1.35, WHITE, line=None, radius=0.18)
        b.rotation = -10


def column_chart(slide, l, t, w, h, title, cats, vals, colors, labels):
    tx(slide, l, t, w, 0.32, [[(title, {"size": 12, "color": MUTED})]], align="center")
    plot_t = t + 0.48
    plot_h = h - 1.15
    base = plot_t + plot_h
    rect(slide, l + 0.15, base, w - 0.3, 0.015, LINE)
    mx = max(vals) * 1.22
    n = len(vals)
    slot = (w - 0.2) / n
    bar_w = min(0.62, slot * 0.46)
    for i, (cat, val, col, lab) in enumerate(zip(cats, vals, colors, labels)):
        bh = max(0.06, plot_h * (val / mx))
        x = l + 0.1 + i * slot + (slot - bar_w) / 2
        y = base - bh
        rect(slide, x, y, bar_w, bh, col)
        tx(slide, x - 0.18, y - 0.32, bar_w + 0.36, 0.30, [[(lab, {"size": 11, "bold": True, "color": col})]], align="center")
        tx(slide, x - 0.22, base + 0.06, bar_w + 0.44, 0.36, [[(cat, {"size": 10, "color": MUTED})]], align="center")


def chip(slide, l, t, w, h, text, fill, color):
    rrect(slide, l, t, w, h, fill, line=None, radius=0.5)
    tx(slide, l, t, w, h, [[(text, {"size": 11, "bold": True, "color": color})]], align="center", anchor="middle")


def pill(slide, l, t, w, h, text, fill, color, size=13):
    rrect(slide, l, t, w, h, fill, line=None, radius=0.5)
    tx(slide, l + 0.08, t, w - 0.16, h, [[(text, {"size": size, "bold": True, "color": color})]], align="center", anchor="middle")


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def s01(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    paper_shapes(s)
    wm = wordmark_path()
    s.shapes.add_picture(wm, Inches(0.78), Inches(1.42), Inches(4.55), Inches(4.55 * 439 / 1685))
    tx(s, 0.80, 3.05, 7.2, 0.36, [[("GROUP CASE · MIS II · TONGJI SEM", {"size": 13, "bold": True, "color": RED, "spc": 140})]])
    tx(
        s, 0.78, 3.52, 7.3, 1.45,
        [[("How information systems power a global designer-toy business", {"size": 28, "bold": True, "color": INK})]],
    )
    tx(s, 0.80, 6.15, 7.4, 0.62, [[("Group members: ______________________", {"size": 15, "color": MUTED})]])
    cutout(s, media("image-1-1.png"), 9.15, 1.35, 2.95, 2.95 * 1560 / 718)
    note(s, 1)


def s02(prs):
    s = content(prs, 2, "ROADMAP", "Five questions, nine voices")
    cols = [
        (0.60, 2.22, "01", "The company and its market", ROADMAP_WHO[0], False),
        (3.08, 2.58, "02", "Pain points", ROADMAP_WHO[1], False),
        (5.56, 2.22, "03", "The systems", ROADMAP_WHO[2], True),
        (8.04, 2.58, "04", "Results, difficulties, impact", ROADMAP_WHO[3], False),
        (10.52, 2.22, "05", "Conclusion and outlook", ROADMAP_WHO[4], False),
    ]
    for x, y, num, title, who, hot in cols:
        if hot:
            card(s, x, y, 2.20, 3.20, RED, line=None, do_shadow=False)
            num_c, title_c, who_c = WHITE, WHITE, ON_RED
        else:
            card(s, x, y, 2.20, 3.20)
            num_c, title_c, who_c = RED, INK, MUTED
        tx(s, x + 0.16, y + 0.22, 1.88, 0.72, [[(num, {"size": 32, "bold": True, "color": num_c})]])
        tx(s, x + 0.16, y + 1.15, 1.88, 1.15, [[(title, {"size": 15, "bold": True, "color": title_c})]])
        tx(s, x + 0.16, y + 2.55, 1.88, 0.42, [[(who, {"size": 12, "color": who_c})]])


def s03(prs):
    s = content(prs, 3, "01 · THE COMPANY", "From a Beijing gift shop to an IP platform")
    tx(
        s, 0.60, 1.78, 5.55, 1.55,
        [
            [("Founded 2010 in Beijing, listed in Hong Kong in December 2020.", {"size": 15, "color": INK})],
            [("It signs artists and turns their characters into collectibles, sold mostly as blind boxes at RMB 59–99.", {"size": 15, "color": INK})],
        ],
        after=8,
    )
    pills = [
        (0.60, 3.48, 1.28, "MOLLY", False),
        (2.00, 3.48, 1.85, "SKULLPANDA", False),
        (3.97, 3.48, 1.48, "CRYBABY", False),
        (0.60, 4.02, 2.95, "THE MONSTERS · Labubu", True),
    ]
    for x, y, w, label, hot in pills:
        if hot:
            pill(s, x, y, w, 0.40, label, RED, WHITE, 11)
        else:
            pill(s, x, y, w, 0.40, label, WASH, RED, 11)
    ph = rrect(s, 0.60, 4.62, 5.45, 2.15, WASH, line=RED, radius=0.08, line_w=1.25)
    ph.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    tx(
        s, 0.80, 5.15, 5.05, 1.05,
        [
            [("PHOTO", {"size": 13, "bold": True, "color": RED, "spc": 120})],
            [("Store photo: to be added", {"size": 13, "italic": True, "color": RED})],
        ],
        align="center",
        after=4,
    )
    stats = [
        (1.78, "RMB 37.1 bn", "revenue in 2025", media("image-3-1.png"), True),
        (3.42, "82.4 m", "members in mainland China, mid-2026", media("image-3-2.png"), False),
        (5.06, "676 + 2,827", "stores and Roboshops worldwide", media("image-3-3.png"), False),
    ]
    for y, big, small, icon, hot in stats:
        if hot:
            card(s, 6.55, y, 6.15, 1.48, RED, line=None, do_shadow=False)
            badge(s, 6.78, y + 0.34, 0.78, icon, RED_DEEP)
            tx(s, 7.75, y + 0.22, 4.7, 0.58, [[(big, {"size": 26, "bold": True, "color": WHITE})]], anchor="middle")
            tx(s, 7.75, y + 0.82, 4.7, 0.42, [[(small, {"size": 13, "color": ON_RED})]])
        else:
            card(s, 6.55, y, 6.15, 1.48)
            badge(s, 6.78, y + 0.34, 0.78, icon, RED)
            tx(s, 7.75, y + 0.22, 4.7, 0.58, [[(big, {"size": 26, "bold": True, "color": INK})]], anchor="middle")
            tx(s, 7.75, y + 0.82, 4.7, 0.42, [[(small, {"size": 13, "color": MUTED})]])


def s04(prs):
    s = content(prs, 4, "01 · CHANNELS", "Where the fans buy")
    photo(s, media("image-4-1.png"), 0.62, 1.78, 5.55, 4.16, radius=36)
    rows = [
        (1.78, media("image-4-2.png"), "676 stores", "Retail stores worldwide, the place where fans meet the brand"),
        (2.95, media("image-4-3.png"), "2,827 Roboshops", "Vending machines that sell blind boxes around the clock"),
        (4.12, media("image-4-4.png"), "Own digital channels", "WeChat mini program and app, including the Pop Draw online blind box"),
        (5.29, media("image-4-5.png"), "Third-party platforms", "Tmall, JD and Douyin in China, plus overseas marketplaces"),
    ]
    for y, icon, title, body in rows:
        badge(s, 6.55, y, 0.72, icon, RED)
        tx(
            s, 7.45, y - 0.04, 5.25, 0.85,
            [
                [(title, {"size": 15, "bold": True, "color": INK})],
                [(body, {"size": 12, "color": MUTED})],
            ],
            after=1,
        )
    tx(
        s, 6.55, 6.22, 6.15, 0.62,
        [[("Most products are blind boxes at RMB 59–99. In 2025 plush toys overtook figures as the largest category.", {"size": 12, "italic": True, "color": RED})]],
    )


def s05(prs):
    s = content(
        prs, 5, "01 · GROWTH", "Growth was fast, but not steady",
        title_runs=[[
            ("Growth was fast, ", {"size": 28, "bold": True, "color": INK}),
            ("but not steady", {"size": 28, "bold": True, "color": TEAL}),
        ]],
    )
    vals = [1.68, 2.51, 4.49, 4.62, 6.3, 13.04, 37.12]
    column_chart(
        s, 0.45, 1.62, 8.15, 5.15,
        "Revenue, RMB billion",
        ["2019", "2020", "2021", "2022", "2023", "2024", "2025"],
        vals, [RED] * 7,
        ["1.7", "2.5", "4.5", "4.6", "6.3", "13.0", "37.1"],
    )
    card(s, 8.85, 1.85, 3.85, 2.15, RED, line=None, do_shadow=False)
    tx(s, 9.05, 2.05, 3.45, 1.85, [
        [("17% → 44%", {"size": 28, "bold": True, "color": WHITE})],
        [("overseas share of revenue, 2023 → 2025", {"size": 13, "color": ON_RED})],
    ], anchor="middle", after=6)
    card(s, 8.85, 4.25, 3.85, 2.15, TEAL, line=None, do_shadow=False)
    tx(s, 9.05, 4.45, 3.45, 1.75, [
        [("−45–50%", {"size": 28, "bold": True, "color": WHITE})],
        [("revenue in Q3 2026 after the Labubu peak", {"size": 13, "color": ON_TEAL})],
    ], anchor="middle", after=6)


def s06(prs):
    s = content(prs, 6, "01 · CUSTOMERS AND MARKET", "Young, urban and very engaged")
    blocks = [
        (0.55, 1.78, 4.05, 2.35, "82.4 m", "registered members in mainland China, mid-2026", RED),
        (4.80, 1.78, 4.05, 2.35, "92.9%", "of mainland sales made by members (H1 2026)", RED),
    ]
    for x, y, w, h, big, small, col in blocks:
        card(s, x, y, w, h)
        tx(s, x + 0.28, y + 0.28, w - 0.5, 0.85, [[(big, {"size": 36, "bold": True, "color": col})]])
        tx(s, x + 0.28, y + 1.20, w - 0.5, 0.85, [[(small, {"size": 14, "color": MUTED})]])
    card(s, 0.55, 4.32, 8.30, 2.15)
    tx(s, 0.85, 4.50, 7.7, 0.7, [[("≈ 20% a year", {"size": 28, "bold": True, "color": INK})]])
    tx(s, 0.85, 5.22, 7.7, 0.55, [[("growth of the Chinese collectible-toy market, which could pass RMB 110 bn in 2026", {"size": 14, "color": MUTED})]])
    tx(s, 0.85, 5.85, 7.7, 0.40, [[("One industry estimate (China Briefing); we found no second source.", {"size": 12, "italic": True, "color": TEAL})]])
    cutout(s, media("image-6-1.png"), 9.35, 1.85, 3.15, 3.15 * 1536 / 1170)


def s07(prs):
    s = content(prs, 7, "01 · GOING GLOBAL", "Abroad: big opportunity, big swing")
    cells = [
        (0.55, 1.78, "16.9% → 43.8%", "overseas share of revenue, 2023 → 2025", RED),
        (4.45, 1.78, "185 of 630", "stores outside mainland China at end-2025", INK),
        (0.55, 4.15, "72 → 100+", "US stores, network now being expanded", RED),
        (4.45, 4.15, "−70–75%", "Americas revenue in Q3 2026", TEAL),
    ]
    for x, y, big, small, col in cells:
        card(s, x, y, 3.70, 2.15)
        tx(s, x + 0.22, y + 0.32, 3.26, 0.75, [[(big, {"size": 26, "bold": True, "color": col})]])
        tx(s, x + 0.22, y + 1.18, 3.26, 0.70, [[(small, {"size": 12, "color": MUTED})]])
    photo(s, media("image-7-1.png"), 8.50, 1.95, 4.15, 4.15, radius=28)


def s08(prs):
    s = content(prs, 8, "01 · PORTER'S FIVE FORCES", "The moat is IP and customer knowledge")
    forces = [
        (0.55, 1.72, "Rivalry  RISING", TEAL, "Top Toy, 52TOYS, Sanrio, Disney"),
        (8.78, 1.72, "Buyers  STRONG", TEAL, "No switching cost, many alternatives"),
        (0.55, 3.85, "Substitutes  WEAK", RED, "Each IP is unique and contract-protected"),
        (8.78, 3.85, "Suppliers  WEAK", RED, "Many factories, but tariff exposure"),
    ]
    for x, y, head, col, body in forces:
        # head is "Label  VERDICT" — colour only the verdict
        label, verdict = head.split("  ", 1)
        card(s, x, y, 4.00, 1.72)
        tx(s, x + 0.22, y + 0.22, 3.55, 0.48, [[
            (label + "  ", {"size": 16, "bold": True, "color": INK}),
            (verdict, {"size": 16, "bold": True, "color": col}),
        ]])
        tx(s, x + 0.22, y + 0.82, 3.55, 0.68, [[(body, {"size": 14, "color": MUTED})]])
    oval(s, 5.22, 2.55, 2.90, 2.90, RED)
    tx(s, 5.40, 3.35, 2.54, 1.30, [
        [("POP MART", {"size": 16, "bold": True, "color": WHITE, "spc": 80})],
        [("IP + customer data", {"size": 13, "color": ON_RED})],
    ], align="center", anchor="middle", after=4)
    card(s, 2.15, 6.05, 9.05, 0.82, do_shadow=False)
    tx(s, 2.35, 6.05, 8.65, 0.82, [[
        ("New entrants  ", {"size": 14, "bold": True, "color": INK}),
        ("LIMITED", {"size": 14, "bold": True, "color": RED}),
        ("  The box is easy to copy, the IP is not", {"size": 14, "color": INK}),
    ]], anchor="middle")


def _swot_pair(prs, page, kicker, title, left, right):
    s = content(prs, page, kicker, title)
    for x, letter, name, items, kind in (
        (0.55, left[0], left[1], left[2], "hot"),
        (6.78, right[0], right[1], right[2], right[3]),
    ):
        if kind == "hot":
            card(s, x, 1.72, 6.00, 5.05, RED, line=None, do_shadow=False)
            lc, nc, tc, bc = WHITE, WHITE, WHITE, ON_RED
        else:
            card(s, x, 1.72, 6.00, 5.05)
            rect(s, x, 1.72, 0.08, 5.05, TEAL)
            lc, nc, tc, bc = TEAL, INK, INK, MUTED
        tx(s, x + 0.28, 1.88, 1.1, 0.85, [[(letter, {"size": 40, "bold": True, "color": lc})]])
        tx(s, x + 1.35, 2.08, 4.3, 0.55, [[(name, {"size": 20, "bold": True, "color": nc})]], anchor="middle")
        y = 2.95
        for head, body in items:
            tx(s, x + 0.32, y, 5.35, 0.38, [[(head, {"size": 15, "bold": True, "color": tc})]])
            tx(s, x + 0.32, y + 0.38, 5.35, 1.15, [[(body, {"size": 13, "color": bc})]])
            y += 1.65
    return s


def s09(prs):
    _swot_pair(
        prs, 9, "01 · SWOT (1/2)", "Strengths and weaknesses",
        ("S", "Strengths", [
            ("It owns the customer relationship", "72.6 m members made 93.7% of mainland sales in 2025. Most toy makers sell through retailers and never learn who the final buyer is."),
            ("Pricing power", "Gross margin rose from 57.5% (2022) to 72.1% (2025): customers pay for the character, not for the plastic."),
        ]),
        ("W", "Weaknesses", [
            ("Dependence on one IP", "THE MONSTERS went from 23.3% to 38.1% of revenue (2024–25). When Labubu cooled, Q3 2026 revenue fell 45–50%."),
            ("A slow back end", "201 inventory days in H1 2026. The company says the stock is for overseas growth; we think part of it is unsold (our reading)."),
        ], "cool"),
    )


def s10(prs):
    _swot_pair(
        prs, 10, "01 · SWOT (2/2)", "Opportunities and threats",
        ("O", "Opportunities", [
            ("Stores abroad, not just sales", "Overseas reached 43.8% of revenue, but only 185 of 630 stores were outside mainland China."),
            ("Turn buyers into members", "More stores (US: 72 → 100+) could build a loyal member base, as happened in China."),
        ]),
        ("T", "Threats", [
            ("Speculation and fakes", "Dutch customs seized about 400,000 fake Labubus in six months of 2025. When resale prices fall, speculators leave."),
            ("Regulation of blind boxes", "Sales to children under 8 are banned. A People's Daily call for tighter rules cut the shares by up to 6.6% in a day."),
        ], "cool"),
    )


def s11(prs):
    s = content(prs, 11, "02 · PAIN POINTS", "Four pain points in two periods")
    pill(s, 0.55, 1.72, 3.55, 0.46, "IPO growth · 2019–2021", WASH, RED, 13)
    pill(s, 9.42, 1.72, 3.32, 0.46, "Labubu boom · 2025–26", TEAL, WHITE, 13)
    pains = [
        (0.55, media("image-11-1.png"), "Disconnected stock", "Online and offline inventory not in one place"),
        (3.72, media("image-11-2.png"), "Slow supply chain", "Months from design to shelf, stock days rising"),
        (6.89, media("image-11-3.png"), "Faceless customers", "No single view of the same buyer across channels"),
        (10.06, media("image-11-4.png"), "Distorted demand", "Resellers' purchases looked like real demand"),
    ]
    for x, icon, title, body in pains:
        card(s, x, 2.45, 2.95, 3.45)
        badge(s, x + 0.24, 2.70, 0.72, icon, TEAL)
        tx(s, x + 0.22, 3.65, 2.52, 0.7, [[(title, {"size": 15, "bold": True, "color": INK})]])
        tx(s, x + 0.22, 4.40, 2.52, 1.15, [[(body, {"size": 13, "color": MUTED})]])
    tx(s, 0.60, 6.15, 12.1, 0.55, [[
        ("In both periods the company was better at the customer side than at the ", {"size": 15, "color": INK}),
        ("back end", {"size": 15, "bold": True, "color": TEAL}),
        (".", {"size": 15, "color": INK}),
    ]], anchor="middle")


def s12(prs):
    s = content(prs, 12, "02 · PAIN POINT 1", "Sold out here, unsold there")
    rrect(s, 0.50, 1.72, 6.85, 5.05, WASH, line=None, radius=0.06)
    for y, name in ((2.15, "Nanjing"), (4.55, "Dongguan")):
        card(s, 0.85, y, 1.85, 1.45, do_shadow=False)
        tx(s, 0.95, y + 0.28, 1.65, 0.90, [
            [("Warehouse", {"size": 12, "color": MUTED})],
            [(name, {"size": 14, "bold": True, "color": INK})],
        ], align="center", anchor="middle", after=2)
    for y, name in ((2.05, "Stores"), (3.55, "Roboshops"), (5.05, "Online")):
        card(s, 4.85, y, 2.20, 1.15, do_shadow=False)
        tx(s, 4.95, y, 2.00, 1.15, [[(name, {"size": 14, "bold": True, "color": INK})]], align="center", anchor="middle")
    for y1, y2 in ((2.85, 2.55), (2.85, 4.05), (5.25, 4.05), (5.25, 5.55)):
        ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(2.75), Inches(y1), Inches(4.80), Inches(y2))
        ln.line.color.rgb = rgb(TEAL)
        ln.line.width = Pt(1.25)
        ln.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    rect(s, 2.90, 3.58, 1.75, 0.42, WASH)
    tx(s, 2.90, 3.58, 1.75, 0.42, [[("not in sync", {"size": 12, "bold": True, "color": TEAL})]], align="center", anchor="middle")
    card(s, 7.60, 1.72, 2.55, 1.55)
    tx(s, 7.75, 1.85, 2.25, 1.30, [
        [("37.9%", {"size": 26, "bold": True, "color": INK})],
        [("of revenue online, 2020", {"size": 12, "color": MUTED})],
    ], align="center", anchor="middle", after=2)
    card(s, 10.30, 1.72, 2.45, 1.55)
    tx(s, 10.40, 1.85, 2.25, 1.30, [
        [("1,351", {"size": 26, "bold": True, "color": INK})],
        [("Roboshops, 2020", {"size": 12, "color": MUTED})],
    ], align="center", anchor="middle", after=2)
    card(s, 7.60, 3.50, 5.15, 3.27, TEAL_WASH, line=None, do_shadow=False)
    rect(s, 7.60, 3.50, 0.08, 3.27, TEAL)
    tx(s, 7.90, 3.68, 4.6, 0.36, [[("What it costs", {"size": 14, "bold": True, "color": TEAL})]])
    tx(s, 7.90, 4.10, 4.6, 1.55, [[("A figure sells out in one channel and sits unsold in another. For limited editions the loss is permanent: the fan buys from a reseller instead.", {"size": 13, "color": INK})]])
    tx(s, 7.90, 5.85, 4.6, 0.70, [[("One press source (2021), consistent with the IPO plan to fund warehouse and inventory systems.", {"size": 11, "italic": True, "color": MUTED})]])


def s13(prs):
    s = content(prs, 13, "02 · PAIN POINT 2", "From six weeks to five months in stock")
    column_chart(
        s, 0.40, 1.62, 6.35, 5.15,
        "Inventory turnover days (HKEX filings)",
        ["2019", "2020", "2022"],
        [46, 78, 156],
        [RED, RED, TEAL],
        ["46", "78", "156"],
    )
    card(s, 6.95, 1.78, 5.75, 1.45)
    tx(s, 7.20, 1.90, 5.3, 1.20, [
        [("Once per sales cycle", {"size": 16, "bold": True, "color": INK})],
        [("Production orders were placed only once per cycle", {"size": 13, "color": MUTED})],
    ], anchor="middle", after=3)
    card(s, 6.95, 3.40, 5.75, 1.45, TEAL, line=None, do_shadow=False)
    tx(s, 7.20, 3.52, 5.3, 1.20, [
        [("6–10 months", {"size": 26, "bold": True, "color": WHITE})],
        [("From design to shelf for a top IP", {"size": 13, "color": ON_TEAL})],
    ], anchor="middle", after=2)
    tx(s, 6.95, 5.15, 5.75, 1.35, [[("What it costs: cash tied up, write-down risk, and no time to react when a series is a hit or a flop.", {"size": 14, "color": INK})]])


def s14(prs):
    s = content(prs, 14, "02 · PAIN POINT 3", "One fan, four anonymous records")
    tx(s, 0.60, 1.68, 12.1, 0.38, [[("same person?", {"size": 18, "bold": True, "color": TEAL})]], align="center")
    channels = ["Store  ?", "Roboshop  ?", "Tmall  ?", "Mini program  ?"]
    for i, label in enumerate(channels):
        x = 0.55 + i * 3.20
        card(s, x, 2.18, 3.00, 1.12)
        tx(s, x + 0.12, 2.18, 2.76, 1.12, [[(label, {"size": 18, "bold": True, "color": INK})]], align="center", anchor="middle")
    card(s, 0.55, 3.62, 3.55, 2.20, RED, line=None, do_shadow=False)
    tx(s, 0.78, 4.08, 3.10, 1.35, [
        [("2.2 m", {"size": 36, "bold": True, "color": WHITE})],
        [("registered members at the end of 2019", {"size": 14, "color": ON_RED})],
    ], after=6)
    card(s, 4.30, 3.62, 8.40, 2.20)
    tx(s, 4.55, 4.00, 7.95, 1.50, [
        [("Why it mattered", {"size": 15, "bold": True, "color": INK})],
        [("The company could not tell if the online buyer and the store buyer were the same person, so it could not see its most loyal collectors. The model depends on fans who buy series after series: later, members made over 90% of sales.", {"size": 14, "color": MUTED})],
    ], anchor="middle", after=6)


def s15(prs):
    s = content(prs, 15, "02 · THE LABUBU CYCLE", "When the data cannot tell a fan from a reseller")
    steps = [
        ("1", "Scarcity", "Labubu constantly sold out (2025)", False),
        ("2", "Resellers buy", "Speculative purchases look like demand", False),
        ("3", "Output ×10", "~30 m plush units a month", False),
        ("4", "Stock piles up", "Inventory 102 → 201 days", True),
        ("5", "Sales fall", "Q3 2026 revenue −45–50%", True),
    ]
    for i, (num, title, body, cool) in enumerate(steps):
        x = 0.48 + i * 2.56
        card(s, x, 1.78, 2.42, 3.55)
        oval(s, x + 0.18, 2.00, 0.52, 0.52, TEAL if cool else RED)
        tx(s, x + 0.18, 2.00, 0.52, 0.52, [[(num, {"size": 16, "bold": True, "color": WHITE})]], align="center", anchor="middle")
        tx(s, x + 0.16, 2.70, 2.10, 0.70, [[(title, {"size": 15, "bold": True, "color": TEAL if cool else INK})]])
        tx(s, x + 0.16, 3.45, 2.10, 1.45, [[(body, {"size": 13, "color": MUTED})]])
    tx(s, 0.55, 5.55, 12.2, 1.25, [[("Bullwhip effect (Laudon, ch. 9): demand information is distorted along the supply chain and creates excess stock. Applying it here is our interpretation.", {"size": 14, "color": INK})]])


def s16(prs):
    s = content(prs, 16, "02 · PAIN POINT 4", "Accurate data, wrong signal")
    tx(s, 0.48, 1.58, 0.7, 0.7, [[("“", {"size": 54, "bold": True, "color": RED})]])
    tx(s, 0.60, 2.28, 10.2, 1.55, [[("The systems recorded every purchase accurately, but they could not tell a fan from a reseller.", {"size": 22, "bold": True, "color": INK})]])
    cutout(s, media("image-16-1.png"), 11.15, 1.58, 1.55, 1.55 * 946 / 524)
    card(s, 0.55, 4.55, 6.05, 2.10, RED, line=None, do_shadow=False)
    tx(s, 0.80, 4.68, 5.55, 1.85, [
        [("×10", {"size": 32, "bold": True, "color": WHITE})],
        [("plush output, to ~30 m units a month (Aug 2025)", {"size": 14, "color": ON_RED})],
    ], anchor="middle", after=4)
    card(s, 6.80, 4.55, 5.90, 2.10)
    rect(s, 6.80, 4.55, 0.08, 2.10, TEAL)
    tx(s, 7.10, 4.68, 5.35, 1.85, [
        [("Scarcity on purpose?", {"size": 16, "bold": True, "color": TEAL})],
        [("Some observers say yes. The CEO denied any “hunger marketing”: factories were at full capacity.", {"size": 14, "color": INK})],
    ], anchor="middle", after=6)


def s17(prs):
    s = content(prs, 17, "03 · THE SYSTEMS", "No single ERP: layers built since 2017")
    tx(s, 0.55, 1.58, 2.4, 0.28, [[("CHANNELS", {"size": 11, "bold": True, "color": RED, "spc": 80})]])
    chans = ["Stores · POS", "Roboshops", "WeChat mini program", "Tmall · JD · Douyin", "Overseas e-commerce"]
    for i, label in enumerate(chans):
        pill(s, 0.55 + i * 2.52, 1.90, 2.40, 0.52, label, WASH, INK, 12)
    tx(s, 0.55, 2.58, 2.6, 0.26, [[("INTEGRATION", {"size": 11, "bold": True, "color": RED, "spc": 80})]])
    card(s, 0.55, 2.88, 12.20, 0.95, do_shadow=False)
    tx(s, 0.80, 2.88, 11.7, 0.95, [
        [("Omnichannel OMS + middle platform (Baison)", {"size": 15, "bold": True, "color": INK})],
        [("Store systems: POS, pricing, promotions (HEADING, 2017)", {"size": 13, "color": MUTED})],
    ], anchor="middle", after=2)
    tx(s, 0.55, 3.98, 3.4, 0.26, [[("DATA & CUSTOMERS", {"size": 11, "bold": True, "color": RED, "spc": 80})]])
    card(s, 0.55, 4.28, 12.20, 0.95, WASH, line=None, do_shadow=False)
    rect(s, 0.55, 4.28, 0.08, 0.95, RED)
    tx(s, 0.85, 4.28, 11.6, 0.95, [
        [("Unified membership / CRM (HEADING 2017; Tencent 2019)", {"size": 15, "bold": True, "color": INK})],
        [("Data middle platform (Alibaba Cloud, 2019)", {"size": 13, "color": MUTED})],
    ], anchor="middle", after=2)
    tx(s, 0.55, 5.38, 2.4, 0.26, [[("BACK END", {"size": 11, "bold": True, "color": TEAL, "spc": 80})]])
    card(s, 0.55, 5.68, 12.20, 0.95, TEAL_WASH, line=None, do_shadow=False)
    rect(s, 0.55, 5.68, 0.08, 0.95, TEAL)
    tx(s, 0.85, 5.68, 11.6, 0.95, [
        [("Warehouses + WMS (Fuller, 2020)", {"size": 14, "bold": True, "color": INK})],
        [("Supply chain centre '3A': daily forecasts, monthly S&OP", {"size": 13, "color": MUTED})],
    ], anchor="middle", after=1)
    tx(s, 0.55, 6.72, 12.2, 0.32, [[("Reconstructed from vendor case studies and press reports; not an official company diagram.", {"size": 12, "italic": True, "color": MUTED})]])


def s18(prs):
    s = content(prs, 18, "03 · SYSTEM INVENTORY", "Six systems, and how sure we are about each")
    rows = [
        ["System (year)", "Type", "What it does", "Evidence"],
        ["HEADING POS + CRM (2017)", "Store system, CRM", "Checkout, pricing by channel, member points and promotions", "Vendor case"],
        ["Tencent Smart Retail (2019)", "CRM, social commerce", "One membership across mini program, WeChat groups and e-commerce", "One press source"],
        ["Alibaba Cloud data platform (2019)", "BI, data platform", "Online and offline data, user tags, product ideas with Tmall", "One press source"],
        ["Baison OMS + middle platform", "Order management", "Orders from 10+ platforms, fulfilment rules, dashboards", "Vendor case"],
        ["Fuller WMS (2020)", "Warehousing", "Links the central hubs to stores and Roboshops", "One press source"],
        ["“3A” supply chain centre (2023)", "SCM, planning", "Daily forecasts, monthly S&OP, central procurement", "Press + HKEX filing"],
    ]
    frame = s.shapes.add_table(7, 4, Inches(0.50), Inches(1.68), Inches(12.30), Inches(4.45))
    table = frame.table
    widths = [3.15, 2.15, 4.70, 2.30]
    for i, w in enumerate(widths):
        table.columns[i].width = Inches(w)
    evidence_color = {
        "Vendor case": MUTED,
        "One press source": TEAL,
        "Press + HKEX filing": RED,
        "Evidence": RED,
    }
    for r, row in enumerate(rows):
        table.rows[r].height = Inches(0.62 if r else 0.48)
        for c, text in enumerate(row):
            cell = table.cell(r, c)
            cell.text = text
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.06)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.02)
            if r == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(WASH)
                color, bold, size = RED, True, 12
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(WHITE if r % 2 else (250, 247, 246))
                if c == 3:
                    color, bold, size = evidence_color[text], True, 12
                elif c == 0:
                    color, bold, size = INK, True, 12
                else:
                    color, bold, size = INK, False, 12
            for p in cell.text_frame.paragraphs:
                p.alignment = PP_ALIGN.LEFT
                for run in p.runs:
                    run.font.name = FONT
                    run.font.size = Pt(size)
                    run.font.bold = bold
                    run.font.color.rgb = rgb(color)
            _cell_bottom(cell, RED if r == 0 else LINE)
    tx(s, 0.55, 6.28, 12.2, 0.62, [[("Confirmed by Pop Mart's own filings: HK$346.9 m of IPO money for marketing, logistics, supply chain, warehousing, membership and store systems. Vendor names were never disclosed.", {"size": 13, "color": INK})]])


def _cell_bottom(cell, color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    for edge in ("lnL", "lnR", "lnT", "lnB"):
        for old in tcPr.findall(qn(f"a:{edge}")):
            tcPr.remove(old)
        ln = etree.SubElement(tcPr, qn(f"a:{edge}"))
        ln.set("w", "6350" if edge == "lnB" else "0")
        sf = etree.SubElement(ln, qn("a:solidFill"))
        node = etree.SubElement(sf, qn("a:srgbClr"))
        node.set("val", hx(color if edge == "lnB" else WHITE))


def s19(prs):
    s = content(prs, 19, "03 · WHAT THE SYSTEMS DO", "The CRM is also a shop window")
    rows = [
        (1.68, media("image-19-1.png"), "One customer, every channel", "Unified membership across stores, app, mini program and social media.", "VENDOR + PRESS"),
        (3.28, media("image-19-2.png"), "Pop Draw", "Online blind-box machine. Online was 37.9% of revenue in 2020, and Pop Draw about half of it.", "HKEX FILING"),
        (4.88, media("image-19-3.png"), "Data shapes the product", "In-house research team (50+ projects a year) and toy-fair data guide IP design and volumes.", "PRESS"),
    ]
    for y, icon, title, body, tag in rows:
        card(s, 0.50, y, 8.05, 1.48, do_shadow=False)
        badge(s, 0.70, y + 0.36, 0.74, icon, RED)
        tx(s, 1.62, y + 0.14, 4.45, 0.36, [[(title, {"size": 15, "bold": True, "color": INK})]])
        tx(s, 1.62, y + 0.52, 4.45, 0.82, [[(body, {"size": 12, "color": MUTED})]])
        tag_fill = RED if tag == "HKEX FILING" else (TEAL if tag == "PRESS" else MUTED)
        chip(s, 6.22, y + 0.56, 2.05, 0.32, tag, tag_fill, WHITE)
    photo(s, media("image-19-4.png"), 8.80, 1.75, 3.90, 4.75, radius=32)


def s20(prs):
    s = content(prs, 20, "04 · BEFORE AND AFTER", "Membership is the clearest success")
    column_chart(
        s, 0.35, 1.58, 7.55, 5.20,
        "Registered members, mainland China (million)",
        ["2019", "2020", "2023", "2024", "2025", "H1 2026"],
        [2.2, 7.4, 34.4, 46.1, 72.6, 82.4],
        [RED] * 6,
        ["2.2", "7.4", "34.4", "46.1", "72.6", "82.4"],
    )
    card(s, 8.15, 1.78, 4.60, 2.20, RED, line=None, do_shadow=False)
    tx(s, 8.35, 1.92, 4.20, 1.95, [
        [("Members' share of sales", {"size": 13, "color": ON_RED})],
        [("88.8%  →  93.7%", {"size": 26, "bold": True, "color": WHITE})],
        [("2020 → 2025", {"size": 13, "color": ON_RED})],
    ], anchor="middle", after=2)
    card(s, 8.15, 4.20, 4.60, 2.20)
    tx(s, 8.35, 4.34, 4.20, 1.95, [
        [("Repurchase rate", {"size": 13, "color": MUTED})],
        [("50.0%  →  55.7%", {"size": 26, "bold": True, "color": INK})],
        [("2023 → 2025: modest", {"size": 13, "color": MUTED})],
    ], anchor="middle", after=2)


def s21(prs):
    s = content(
        prs, 21, "04 · BEFORE AND AFTER", "Stock control improved, then broke under the boom",
        title_runs=[[
            ("Stock control improved, ", {"size": 26, "bold": True, "color": INK}),
            ("then broke under the boom", {"size": 26, "bold": True, "color": TEAL}),
        ]],
    )
    column_chart(
        s, 0.35, 1.58, 8.55, 5.20,
        "Inventory turnover days",
        ["2019", "2020", "2022", "2023", "2024", "2025", "H1 2026"],
        [46, 78, 156, 133, 102, 123, 201],
        [RED, RED, RED, RED, RED, RED, TEAL],
        ["46", "78", "156", "133", "102", "123", "201"],
    )
    card(s, 9.15, 1.78, 3.60, 2.20)
    tx(s, 9.32, 1.92, 3.26, 1.95, [
        [("2022–2024", {"size": 14, "bold": True, "color": RED})],
        [("156 → 102 days as new planning routines arrive", {"size": 13, "color": INK})],
    ], anchor="middle", after=4)
    card(s, 9.15, 4.20, 3.60, 2.20, TEAL, line=None, do_shadow=False)
    tx(s, 9.32, 4.32, 3.26, 1.95, [
        [("2025–2026", {"size": 14, "bold": True, "color": WHITE})],
        [("Back to 201 days: routine planning worked, exceptional demand did not", {"size": 13, "color": ON_TEAL})],
    ], anchor="middle", after=4)


def s22(prs):
    s = content(prs, 22, "04 · BEFORE AND AFTER", "Reading the scoreboard carefully")
    tiles = [
        (0.50, 1.70, "Registered members", "2.2 m → 82.4 m", "2019 → H1 2026", "Clear success", RED),
        (4.70, 1.70, "Members' share of sales", "88.8% → 93.7%", "2020 → 2025", "Strong", RED),
        (8.90, 1.70, "Repurchase rate", "50.0% → 55.7%", "2023 → 2025 (51.6% in H1 2026)", "Modest", MUTED),
        (0.50, 4.05, "Inventory days", "156 → 102 → 201", "2022 → 2024 → H1 2026", "Mixed", TEAL),
        (4.70, 4.05, "Order channels in one OMS", "Separate → 10+", "Vendor claim", "Unconfirmed", TEAL),
        (8.90, 4.05, "Plush capacity / month", "< 3 m → ~30 m", "2024 → Aug 2025", "Scaled up", RED),
    ]
    for x, y, label, value, when, verdict, col in tiles:
        card(s, x, y, 3.95, 2.18)
        tx(s, x + 0.18, y + 0.12, 3.58, 0.32, [[(label, {"size": 12, "color": MUTED})]])
        tx(s, x + 0.18, y + 0.44, 3.58, 0.48, [[(value, {"size": 20, "bold": True, "color": INK})]])
        tx(s, x + 0.18, y + 0.98, 3.58, 0.42, [[(when, {"size": 12, "color": MUTED})]])
        chip_w = 0.36 + text_width(verdict, 11, True) + 0.28
        if col == MUTED:
            chip(s, x + 0.18, y + 1.55, min(chip_w, 2.6), 0.34, verdict, (236, 230, 228), INK)
        else:
            chip(s, x + 0.18, y + 1.55, min(chip_w, 2.6), 0.34, verdict, col, WHITE)
    tx(s, 0.55, 6.40, 12.2, 0.48, [[("The systems were not the only cause: Labubu itself drove much of the change.", {"size": 14, "italic": True, "color": INK})]])


def s23(prs):
    s = content(prs, 23, "04 · IMPLEMENTATION", "Three reasons it was hard")
    items = [
        (0.50, media("image-23-1.png"), "Timing", "HK$242 m of the HK$346.9 m IT budget still unused at end-2023; completion pushed to 2025", "HKEX FILING", RED),
        (4.70, media("image-23-2.png"), "Integration", "Several vendors, one company: stock still not fully connected in 2021", "PRESS", TEAL),
        (8.90, media("image-23-3.png"), "Scale under pressure", "710,000 mini Labubus sold in 30 minutes; resellers competing with fans", "PRESS", TEAL),
    ]
    for x, icon, title, body, tag, col in items:
        card(s, x, 1.85, 3.95, 4.70)
        badge(s, x + 0.28, 2.15, 0.78, icon, col)
        tx(s, x + 0.28, 3.15, 3.40, 0.70, [[(title, {"size": 18, "bold": True, "color": INK})]])
        tx(s, x + 0.28, 3.90, 3.40, 1.55, [[(body, {"size": 14, "color": MUTED})]])
        chip(s, x + 0.28, 5.85, 1.70 if tag != "HKEX FILING" else 1.55, 0.34, tag, col, WHITE)


def s24(prs):
    s = content(prs, 24, "04 · TIMELINE", "Late, slow, then tested by the boom")
    rect(s, 0.85, 4.22, 11.60, 0.025, LINE)
    events = [
        (0.48, 1.85, 1.28, True, "2017", "HEADING store system and CRM", False),
        (2.52, 4.55, 3.34, False, "2019", "Serious digitalisation starts: Tencent, Alibaba Cloud", False),
        (4.56, 1.85, 5.40, True, "Dec 2020", "IPO: HK$346.9 m for systems; WMS vendor signed < 1 month before", False),
        (6.60, 4.55, 7.46, False, "End-2023", "HK$242 m of that budget still unused; 3A supply chain centre", False),
        (8.64, 1.85, 9.52, True, "2025", "Completion of the IT projects postponed to end-2025", False),
        (10.68, 4.55, 11.58, False, "Aug 2026", "CEO: the boom exposed weak supply chain, store ops and inventory", True),
    ]
    for x, y, dot, above, year, body, cool in events:
        oval(s, dot, 4.08, 0.32, 0.32, TEAL if cool else RED)
        card(s, x, y, 2.05, 2.05, do_shadow=True)
        tx(s, x + 0.12, y + 0.12, 1.80, 0.40, [[(year, {"size": 13, "bold": True, "color": TEAL if cool else RED})]])
        tx(s, x + 0.12, y + 0.52, 1.80, 1.40, [[(body, {"size": 12, "color": INK})]])


def s25(prs):
    s = content(prs, 25, "04 · PEOPLE AND PROCESSES", "Who resists, and what changed")
    card(s, 0.50, 1.72, 6.05, 5.00, WASH, line=None, do_shadow=False)
    tx(s, 0.75, 1.92, 5.55, 0.32, [[("OUR ANALYSIS · LAUDON CH. 3", {"size": 12, "bold": True, "color": RED, "spc": 60})]])
    tx(s, 0.75, 2.30, 5.55, 0.70, [[("No public evidence of resistance. The likely friction points:", {"size": 14, "color": INK})]])
    left_roles = [
        ("Store staff", "follow central prices and allocations"),
        ("Merchandisers", "see design and volume choices checked against data"),
    ]
    y = 3.15
    for title, body in left_roles:
        tx(s, 0.75, y, 5.55, 0.32, [[(title, {"size": 15, "bold": True, "color": INK})]])
        tx(s, 0.75, y + 0.32, 5.55, 0.55, [[(body, {"size": 13, "color": MUTED})]])
        y += 1.15
    right = [
        (1.78, media("image-25-1.png"), "Marketing", "Targets known members, not anonymous buyers"),
        (3.48, media("image-25-2.png"), "Product", "Research and toy-fair data, not intuition alone"),
        (5.18, media("image-25-3.png"), "Planning", "Daily forecasts and monthly S&OP; centralised procurement"),
    ]
    for y, icon, title, body in right:
        badge(s, 6.85, y, 0.70, icon, RED)
        tx(s, 7.75, y - 0.02, 4.9, 0.36, [[(title, {"size": 15, "bold": True, "color": INK})]])
        tx(s, 7.75, y + 0.36, 4.9, 0.55, [[(body, {"size": 13, "color": MUTED})]])


def s26(prs):
    s = content(
        prs, 26, "05 · CONCLUSION", "Strong front end, weak back end",
        title_runs=[[
            ("Strong front end, ", {"size": 28, "bold": True, "color": INK}),
            ("weak back end", {"size": 28, "bold": True, "color": TEAL}),
        ]],
    )
    card(s, 0.55, 1.85, 6.00, 4.70, RED, line=None, do_shadow=False)
    badge(s, 0.85, 2.15, 0.85, media("image-26-1.png"), RED_DEEP)
    tx(s, 0.85, 3.25, 5.4, 2.8, [
        [("FRONT END", {"size": 12, "bold": True, "color": ON_RED, "spc": 100})],
        [("Knows who its fans are", {"size": 24, "bold": True, "color": WHITE})],
        [("Unified members, Pop Draw, data-driven IP choices", {"size": 15, "color": ON_RED})],
    ], after=8)
    card(s, 6.80, 1.85, 6.00, 4.70, TEAL, line=None, do_shadow=False)
    badge(s, 7.10, 2.15, 0.85, media("image-26-2.png"), TEAL_DEEP)
    tx(s, 7.10, 3.25, 5.4, 2.8, [
        [("BACK END", {"size": 12, "bold": True, "color": ON_TEAL, "spc": 100})],
        [("Does not know how many they will buy", {"size": 24, "bold": True, "color": WHITE})],
        [("Forecasting and inventory lagged, and broke under the boom", {"size": 15, "color": ON_TEAL})],
    ], after=8)


def s27(prs):
    s = content(prs, 27, "05 · OUTLOOK", "Three priorities for the next stage")
    items = [
        (0.50, "01", media("image-27-1.png"), "Forecast fans, not resellers", "Combine member history, purchase limits and resale prices with AI", True),
        (4.70, "02", media("image-27-2.png"), "One global back end", "One view of stock as production moves to Mexico, Cambodia and Indonesia", False),
        (8.90, "03", media("image-27-3.png"), "Authenticate every product", "QR or NFC codes linked to the member account, against fakes (our proposal)", False),
    ]
    for x, num, icon, title, body, hot in items:
        if hot:
            card(s, x, 1.78, 3.95, 4.05, RED, line=None, do_shadow=False)
            badge(s, x + 0.28, 2.10, 0.78, icon, RED_DEEP)
            num_c, title_c, body_c = ON_RED, WHITE, ON_RED
        else:
            card(s, x, 1.78, 3.95, 4.05)
            badge(s, x + 0.28, 2.10, 0.78, icon, RED)
            num_c, title_c, body_c = BLUSH, INK, MUTED
        tx(s, x + 2.15, 2.15, 1.55, 0.60, [[(num, {"size": 22, "bold": True, "color": num_c})]], align="right")
        tx(s, x + 0.28, 3.10, 3.40, 0.85, [[(title, {"size": 16, "bold": True, "color": title_c})]])
        tx(s, x + 0.28, 4.00, 3.40, 1.40, [[(body, {"size": 13, "color": body_c})]])
    tx(s, 0.55, 6.10, 12.2, 0.70, [[("None of this works unless store and planning staff are trained to trust the data.", {"size": 15, "italic": True, "color": RED})]])


def s28(prs):
    s = content(prs, 28, "05 · TAKEAWAY", "The one lesson to remember")
    tx(s, 0.58, 1.70, 8.15, 1.85, [[("Knowing who your customers are is not the same as knowing how many products they will buy.", {"size": 26, "bold": True, "color": INK})]])
    tx(s, 0.58, 3.70, 8.15, 0.85, [[("For a business built on scarcity and hype, demand forecasting is the most important system of all.", {"size": 16, "italic": True, "color": RED})]])
    card(s, 0.55, 4.75, 4.05, 1.90, RED, line=None, do_shadow=False)
    tx(s, 0.75, 4.90, 3.65, 1.60, [
        [("If the back end catches up", {"size": 15, "bold": True, "color": WHITE})],
        [("Pop Mart can outlast the Labubu boom", {"size": 13, "color": ON_RED})],
    ], anchor="middle", after=4)
    card(s, 4.80, 4.75, 4.05, 1.90, TEAL, line=None, do_shadow=False)
    tx(s, 5.00, 4.90, 3.65, 1.60, [
        [("If it does not", {"size": 15, "bold": True, "color": WHITE})],
        [("Its systems keep amplifying highs and lows", {"size": 13, "color": ON_TEAL})],
    ], anchor="middle", after=4)
    cutout(s, media("image-28-1.png"), 9.15, 1.85, 1.85, 1.85 * 944 / 524)
    cutout(s, media("image-28-2.png"), 11.05, 2.15, 1.85, 1.85 * 946 / 526)


def s29(prs, names):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    paper_shapes(s, quiet=True)
    tx(s, 0.75, 0.48, 8, 0.32, [[("OUR TEAM", {"size": 13, "bold": True, "color": RED, "spc": 140})]])
    tx(s, 0.72, 0.82, 10, 0.6, [[("Nine voices, one case", {"size": 32, "bold": True, "color": INK})]])
    rrect(s, 1.55, 1.85, 9.3, 4.55, SAND, line=None, radius=0.05)
    ph = rrect(s, 1.40, 1.70, 9.3, 4.55, WHITE, line=RED, radius=0.04, line_w=1.25)
    ph.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    cap_y = 3.35 if not names else 3.05
    tx(s, 2.2, cap_y, 7.7, 1.15, [
        [("PHOTO", {"size": 14, "bold": True, "color": RED, "spc": 140})],
        [("Our team in front of the Pop Mart store", {"size": 14, "italic": True, "color": RED})],
    ], align="center", after=4)
    if names:
        size = 18 if len(names) <= 4 else 15 if len(names) <= 8 else 13 if len(names) <= 12 else 12
        tx(s, 1.7, 5.35, 8.7, 0.7, [[("  ·  ".join(names), {"size": size, "color": INK})]], align="center", anchor="middle")
    cutout(s, media("image-29-1.png"), 11.05, 3.85, 1.85, 1.85 * 1560 / 718)
    tx(s, 12.15, 7.05, 0.62, 0.32, [[("29", {"size": 12, "color": MUTED})]], align="right")
    note(s, 29)


def s30(prs):
    s = prs.slides.add_slide(prs.slide_layouts[6])
    paper_shapes(s, quiet=True)
    tx(s, 0.78, 2.05, 6.2, 1.05, [[("Thank you", {"size": 54, "bold": True, "color": RED})]])
    tx(s, 0.80, 3.20, 6.0, 0.7, [[("Questions?", {"size": 32, "color": INK})]])
    tx(s, 0.80, 5.35, 5.6, 0.85, [[("Sources: Pop Mart HKEX filings, press and vendor reports, Laudon & Laudon (2022). Full list in our group report.", {"size": 13, "color": MUTED})]])
    photo(s, media("image-30-1.png"), 6.55, 2.35, 6.05, 2.58, radius=28)
    note(s, 30)


def build_all(path):
    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    prs.core_properties.title = "How information systems power a global designer-toy business"
    prs.core_properties.subject = "MIS II group case · Tongji SEM"
    prs.core_properties.category = "Pop Mart"
    s01(prs)
    s02(prs)
    s03(prs)
    s04(prs)
    s05(prs)
    s06(prs)
    s07(prs)
    s08(prs)
    s09(prs)
    s10(prs)
    s11(prs)
    s12(prs)
    s13(prs)
    s14(prs)
    s15(prs)
    s16(prs)
    s17(prs)
    s18(prs)
    s19(prs)
    s20(prs)
    s21(prs)
    s22(prs)
    s23(prs)
    s24(prs)
    s25(prs)
    s26(prs)
    s27(prs)
    s28(prs)
    s29(prs, TEAM_NAMES)
    s30(prs)
    prs.save(path)
    return prs


def _norm(s):
    return " ".join(s.split())


def verify(prs, original):
    if not original or not os.path.exists(original):
        print("verify skipped")
        return
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
            if getattr(shape, "has_table", False):
                for row in shape.table.rows:
                    for cell in row.cells:
                        parts.append(cell.text)
        if slide.has_notes_slide:
            parts.append(slide.notes_slide.notes_text_frame.text)
    blob = _norm("\n".join(parts))
    missing = []
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    root_dir = "/tmp/orig-check"
    for kind, count in (("slides/slide", 30), ("notesSlides/notesSlide", 30)):
        for i in range(1, count + 1):
            fp = os.path.join(root_dir, "ppt", f"{kind}{i}.xml")
            if not os.path.exists(fp):
                continue
            root = ET.parse(fp).getroot()
            for p in root.iter(ns + "p"):
                bits = []
                for node in p.iter():
                    if node.tag == ns + "t" and node.text:
                        bits.append(node.text)
                    elif node.tag == ns + "br":
                        bits.append("\n")
                line = "".join(bits).strip()
                for piece in line.split("\n"):
                    piece = piece.strip()
                    if piece and _norm(piece) not in blob:
                        missing.append(piece)
    print(f"slides: {len(prs.slides)}")
    print(f"missing strings: {len(missing)}")
    for m in missing:
        print(" -", m[:180])
    if WARNINGS:
        print(f"layout warnings: {len(WARNINGS)}")
        for w in WARNINGS[:30]:
            print(" -", w)


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "/workspace/PopMart_Presentation.pptx"
    original = sys.argv[2] if len(sys.argv) > 2 else "/home/ubuntu/.cursor/projects/workspace/uploads/PopMart_Presentation_e2a2.pptx"
    print("building...")
    prs = build_all(out)
    print("saved", out, os.path.getsize(out))
    verify(prs, original)


if __name__ == "__main__":
    main()
