#!/usr/bin/env python3
"""Pop Mart night-carnival deck for the MIS II group case.

The case text matches the original slides. Who presents is not fixed.

Edit the ROSTER block, then rebuild:

    python3 build_deck.py

- SLIDE_SPEAKER: badge on each slide. Use any short label, or "" to hide it.
  Hiding a badge does not leave a hole; the title uses the freed space.
- ROADMAP_WHO: the five speaker lines on the roadmap. Rewrite them when the
  plan changes. They start as the original script.
- TEAM_NAMES: optional name plates on the team slide. Leave it empty and the
  slide stays a photo card (no headcount). Add or remove names and the shelf
  reflows, from 1 to 16 people.

Badges and the group-members line are ordinary PowerPoint text, so the roster
can also be edited on the slides without rebuilding. Speaker notes keep the
original script; edit those in PowerPoint when the plan changes.
"""

from __future__ import annotations

import io
import math
import os
import sys
from xml.etree import ElementTree as ET

import numpy as np
from lxml import etree
from PIL import Image, ImageDraw, ImageFilter, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Emu, Inches, Pt

# ---------------------------------------------------------------------------
# ROSTER — edit this when the number of presenters changes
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

# Original roadmap lines. Replace any of them; the column just reflows.
ROADMAP_WHO = [
    "Speakers 1–3",
    "Speakers 4–5",
    "Speaker 6",
    "Speakers 7–8",
    "Speaker 9",
]

# Name plates on the team slide only. Empty = no headcount art.
# Example: TEAM_NAMES = ["Ana", "Luka", "Nino"]
TEAM_NAMES: list[str] = []

# ---------------------------------------------------------------------------
# Theme
# ---------------------------------------------------------------------------

SW, SH = 13.333333333333334, 7.5
CARD_L, CARD_T, CARD_W, CARD_H = 0.30, 1.22, 11.42, 5.62
CARD_R = CARD_L + CARD_W
CARD_B = CARD_T + CARD_H
CONTENT_L, CONTENT_R = 0.50, 11.52
CONTENT_T, CONTENT_B = 1.78, 6.64

PINK = (255, 64, 140)
ORANGE = (255, 122, 48)
GOLD = (255, 186, 36)
MINT = (28, 206, 150)
SKY = (46, 186, 255)
GRAPE = (164, 96, 255)
AQUA = (36, 220, 206)
BUBBLE = (255, 140, 190)
CREAM = (255, 250, 244)
INK = (42, 20, 64)
MUTED = (112, 84, 132)
WHITE = (255, 255, 255)
PAL = [PINK, ORANGE, GOLD, MINT, SKY, GRAPE, AQUA, BUBBLE]
SEC = [PINK, ORANGE, SKY, MINT, GOLD]

FONT_B = "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf"
FONT_R = "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf"
FONT_I = "/usr/share/fonts/truetype/liberation/LiberationSans-Italic.ttf"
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


def lighten(c, t):
    return tuple(int(c[i] + (255 - c[i]) * t) for i in range(3))


def darken(c, t):
    return tuple(max(0, int(c[i] * (1 - t))) for i in range(3))


def wash(c, t=0.86):
    return lighten(c, t)


def lum(c):
    return 0.299 * c[0] + 0.587 * c[1] + 0.114 * c[2]


def on(c):
    return INK if lum(c) > 168 else WHITE


def text_width(text, pt, bold=False, italic=False):
    path = FONT_B if bold else FONT_I if italic else FONT_R
    font = ImageFont.truetype(path, pt)
    return max((font.getlength(line) for line in text.split("\n")), default=0) / 72


def fit_pt(text, bold, width, max_pt, min_pt, italic=False):
    for pt in range(max_pt, min_pt - 1, -1):
        if text_width(text, pt, bold, italic) <= max(0.4, width - 0.1):
            return pt
    return min_pt


def wrapped_height(text, pt, bold, width, italic=False):
    path = FONT_B if bold else FONT_I if italic else FONT_R
    font = ImageFont.truetype(path, max(pt, 1))
    limit = max(0.3, width - 0.12) * 72
    lines = 0
    for para in text.split("\n"):
        words = para.split(" ")
        if not words:
            lines += 1
            continue
        cur = ""
        n = 0
        for w in words:
            trial = w if not cur else cur + " " + w
            if font.getlength(trial) <= limit or not cur:
                cur = trial
            else:
                n += 1
                cur = w
        lines += n + 1
    return lines * pt * 1.18 / 72


# ---------------------------------------------------------------------------
# Park art
# ---------------------------------------------------------------------------

def _star(d, x, y, r, fill):
    pts = []
    for i in range(10):
        ang = math.radians(-90 + i * 36)
        rad = r if i % 2 == 0 else r * 0.42
        pts.append((x + rad * math.cos(ang), y + rad * math.sin(ang)))
    d.polygon(pts, fill=fill)


def make_background(path):
    W, H = 1920, 1080
    ys = np.linspace(0, 1, H)
    stops = [0.0, 0.30, 0.58, 0.80, 1.0]
    cols = np.array(
        [[8, 4, 30], [52, 16, 108], [126, 24, 132], [220, 52, 122], [32, 8, 48]],
        dtype=np.float32,
    )
    rgb = np.zeros((H, 3), dtype=np.float32)
    for i in range(len(stops) - 1):
        m = (ys >= stops[i]) & (ys <= stops[i + 1])
        u = ((ys[m] - stops[i]) / (stops[i + 1] - stops[i]))[:, None]
        rgb[m] = cols[i] * (1 - u) + cols[i + 1] * u
    base = Image.fromarray(np.repeat(rgb[:, None, :], W, axis=1).astype(np.uint8), "RGB").convert("RGBA")
    over = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(over)
    # horizon glow
    glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    gd = ImageDraw.Draw(glow)
    gd.ellipse((980, 80, 2100, 980), fill=(255, 70, 150, 70))
    gd.ellipse((1280, 180, 2050, 860), fill=(255, 190, 60, 50))
    glow = glow.filter(ImageFilter.GaussianBlur(50))
    over = Image.alpha_composite(over, glow)
    d = ImageDraw.Draw(over)
    # stars
    rng_pts = [(140, 120), (260, 70), (420, 150), (680, 90), (860, 140), (1040, 80), (90, 220)]
    for x, y in rng_pts:
        _star(d, x, y, 11, (255, 236, 170, 210))
    # ferris wheel in the right rail
    cx, cy, r = 1788, 430, 168
    d.ellipse((cx - r, cy - r, cx + r, cy + r), outline=(255, 228, 245, 210), width=7)
    d.ellipse((cx - 18, cy - 18, cx + 18, cy + 18), fill=(255, 206, 70, 255))
    for i in range(12):
        ang = math.radians(i * 30 - 12)
        x2 = cx + r * math.cos(ang)
        y2 = cy + r * math.sin(ang)
        d.line((cx, cy, x2, y2), fill=(255, 210, 236, 160), width=3)
        d.rounded_rectangle((x2 - 16, y2 - 8, x2 + 16, y2 + 18), radius=6, fill=PAL[i % len(PAL)] + (235,))
    d.line((cx, cy + r - 10, cx - 78, cy + r + 210), fill=(255, 196, 230, 180), width=7)
    d.line((cx, cy + r - 10, cx + 78, cy + r + 210), fill=(255, 196, 230, 180), width=7)
    # balloons under the wheel
    for i, col in enumerate((PINK, GOLD, SKY, MINT)):
        x = 1668 + (i % 2) * 62
        y = 690 + (i // 2) * 78
        d.ellipse((x, y, x + 52, y + 66), fill=col + (255,))
        d.ellipse((x + 12, y + 10, x + 24, y + 22), fill=(255, 255, 255, 170))
        d.line((x + 26, y + 66, x + 18, y + 120), fill=(255, 255, 255, 150), width=2)
    # string lights
    bulbs = [PINK, GOLD, MINT, SKY, ORANGE, GRAPE, AQUA, BUBBLE]
    pts = []
    n = 28
    for i in range(n):
        t = i / (n - 1)
        x = 16 + t * (W - 32)
        y = 18 + 16 * math.sin(t * math.pi)
        pts.append((x, y))
    d.line(pts, fill=(255, 226, 180, 200), width=3)
    for i, (x, y) in enumerate(pts):
        c = bulbs[i % len(bulbs)]
        d.ellipse((x - 16, y - 8, x + 16, y + 22), fill=c + (55,))
        d.ellipse((x - 8, y - 1, x + 8, y + 16), fill=c + (255,))
        d.ellipse((x - 4, y + 2, x - 1, y + 6), fill=(255, 255, 255, 230))
    # confetti
    seed = np.random.default_rng(7)
    for _ in range(90):
        x = int(seed.integers(0, W))
        y = int(seed.integers(40, H - 30))
        # Keep the title band clear so headlines stay readable.
        if y < 200 and x < 1550:
            y = int(seed.integers(220, H - 40))
        cw = int(seed.integers(7, 14))
        ch = int(seed.integers(16, 30))
        col = PAL[int(seed.integers(0, len(PAL)))]
        tile = Image.new("RGBA", (48, 48), (0, 0, 0, 0))
        ImageDraw.Draw(tile).rounded_rectangle((18, 8, 18 + cw, 8 + ch), radius=3, fill=col + (220,))
        tile = tile.rotate(int(seed.integers(0, 180)), resample=Image.BICUBIC)
        over.alpha_composite(tile, (x, y))
    # candy path
    d = ImageDraw.Draw(over)
    stripe = [PINK, GOLD, MINT, SKY]
    for i, x in enumerate(range(0, W, 56)):
        d.rectangle((x, 1044, x + 56, 1072), fill=stripe[i % 4] + (255,))
    d.rectangle((0, 1072, W, H), fill=(24, 8, 42, 255))
    out = Image.alpha_composite(base, over).convert("RGB")
    out.save(path, "PNG", optimize=True)
    return path


def _qmark(d, cx, cy, size, color):
    font = ImageFont.truetype(FONT_B, size)
    text = "?"
    bbox = font.getbbox(text)
    w, h = bbox[2] - bbox[0], bbox[3] - bbox[1]
    d.text((cx - w / 2 - bbox[0], cy - h / 2 - bbox[1] - 6), text, font=font, fill=color)


def _head(kind, color, size):
    im = Image.new("RGBA", (size, size), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    cx = cy = size // 2
    skin = lighten(color, 0.18)
    # ears / accessory behind the head
    if kind % 9 == 0:
        d.ellipse((cx - 150, cy - 170, cx - 40, cy - 40), fill=color + (255,))
        d.ellipse((cx + 40, cy - 170, cx + 150, cy - 40), fill=color + (255,))
        d.ellipse((cx - 128, cy - 148, cx - 62, cy - 70), fill=lighten(color, 0.45) + (255,))
        d.ellipse((cx + 62, cy - 148, cx + 128, cy - 70), fill=lighten(color, 0.45) + (255,))
    elif kind % 9 == 1:
        d.polygon([(cx - 120, cy - 20), (cx - 70, cy - 180), (cx - 10, cy - 30)], fill=color + (255,))
        d.polygon([(cx + 120, cy - 20), (cx + 70, cy - 180), (cx + 10, cy - 30)], fill=color + (255,))
    elif kind % 9 == 3:
        _star(d, cx, cy - 150, 48, GOLD + (255,))
    head_box = (cx - 120, cy - 110, cx + 120, cy + 130)
    d.ellipse(head_box, fill=skin + (255,))
    d.ellipse((cx - 100, cy - 90, cx + 40, cy + 20), fill=lighten(skin, 0.25) + (90,))
    if kind % 9 == 2:
        d.ellipse((cx - 16, cy - 200, cx + 16, cy - 100), fill=darken(MINT, 0.1) + (255,))
        d.ellipse((cx - 10, cy - 190, cx + 70, cy - 130), fill=MINT + (255,))
    eye = (48, 28, 42, 255)
    for dx in (-48, 48):
        ex, ey = cx + dx, cy - 8
        d.ellipse((ex - 36, ey - 44, ex + 36, ey + 44), fill=eye)
        d.ellipse((ex - 22, ey - 30, ex - 2, ey - 6), fill=(255, 255, 255, 245))
        d.ellipse((ex + 10, ey + 8, ex + 20, ey + 18), fill=(255, 255, 255, 210))
    blush = (255, 120, 150, 110)
    d.ellipse((cx - 100, cy + 36, cx - 52, cy + 64), fill=blush)
    d.ellipse((cx + 52, cy + 36, cx + 100, cy + 64), fill=blush)
    d.arc((cx - 26, cy + 40, cx + 26, cy + 78), 15, 165, fill=(48, 28, 42, 255), width=5)
    if kind % 9 == 4:
        d.polygon([(cx + 90, cy - 20), (cx + 160, cy - 70), (cx + 150, cy + 10)], fill=BUBBLE + (255,))
        d.polygon([(cx + 90, cy - 10), (cx + 165, cy + 40), (cx + 120, cy + 20)], fill=PINK + (255,))
        d.ellipse((cx + 78, cy - 28, cx + 112, cy + 8), fill=GOLD + (255,))
    elif kind % 9 == 5:
        d.rounded_rectangle((cx - 110, cy - 150, cx + 130, cy - 70), radius=18, fill=darken(color, 0.15) + (255,))
        d.pieslice((cx - 130, cy - 120, cx + 130, cy - 20), 180, 360, fill=color + (255,))
    elif kind % 9 == 6:
        d.ellipse((cx - 108, cy - 48, cx - 8, cy + 52), outline=INK + (255,), width=6)
        d.ellipse((cx + 8, cy - 48, cx + 108, cy + 52), outline=INK + (255,), width=6)
        d.line((cx - 8, cy + 2, cx + 8, cy + 2), fill=INK + (255,), width=6)
    elif kind % 9 == 7:
        d.ellipse((cx - 28, cy - 190, cx + 8, cy - 140), fill=PINK + (255,))
        d.ellipse((cx - 8, cy - 190, cx + 28, cy - 140), fill=PINK + (255,))
        d.polygon([(cx - 28, cy - 158), (cx + 28, cy - 158), (cx, cy - 118)], fill=PINK + (255,))
    elif kind % 9 == 8:
        for ang in range(0, 360, 72):
            rad = math.radians(ang - 90)
            fx = cx + 18 * math.cos(rad)
            fy = cy - 168 + 18 * math.sin(rad)
            d.ellipse((fx - 16, fy - 16, fx + 16, fy + 16), fill=GOLD + (255,))
        d.ellipse((cx - 14, cy - 182, cx + 14, cy - 154), fill=ORANGE + (255,))
    return im


def render_box(color, mode="q", kind=0):
    W, H = 700, 840
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    if mode == "face":
        body = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        d = ImageDraw.Draw(body)
        d.ellipse((150, 760, 550, 830), fill=(30, 8, 40, 60))
        d.ellipse((170, 430, 530, 760), fill=color + (255,))
        d.ellipse((230, 500, 470, 700), fill=lighten(color, 0.28) + (255,))
        d.ellipse((175, 680, 310, 790), fill=darken(color, 0.12) + (255,))
        d.ellipse((390, 680, 525, 790), fill=darken(color, 0.12) + (255,))
        head = _head(kind, color, 520)
        body.alpha_composite(head, (90, 40))
        return body
    d = ImageDraw.Draw(im)
    d.ellipse((120, 760, 580, 830), fill=(30, 8, 40, 70))
    lid_c = lighten(color, 0.16)
    if mode == "peek":
        glow = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        ImageDraw.Draw(glow).ellipse((160, 40, 540, 420), fill=(255, 220, 80, 170))
        glow = glow.filter(ImageFilter.GaussianBlur(28))
        im = Image.alpha_composite(im, glow)
        d = ImageDraw.Draw(im)
    d.rounded_rectangle((70, 210, 630, 760), radius=48, fill=color + (255,))
    d.polygon([(500, 250), (610, 250), (610, 720), (540, 720)], fill=darken(color, 0.16) + (150,))
    d.polygon([(100, 260), (168, 250), (150, 700), (96, 710)], fill=lighten(color, 0.28) + (130,))
    if mode == "peek":
        lid = Image.new("RGBA", (660, 220), (0, 0, 0, 0))
        ld = ImageDraw.Draw(lid)
        ld.rounded_rectangle((10, 40, 640, 190), radius=40, fill=lid_c + (255,))
        ld.rectangle((10, 150, 640, 200), fill=darken(color, 0.12) + (255,))
        lid = lid.rotate(16, resample=Image.BICUBIC, expand=True)
        im.alpha_composite(lid, (20, 8))
    else:
        d.rounded_rectangle((48, 120, 652, 280), radius=42, fill=lid_c + (255,))
        d.rectangle((48, 210, 652, 280), fill=lid_c + (255,))
        d.rectangle((48, 250, 652, 272), fill=darken(color, 0.18) + (255,))
    d = ImageDraw.Draw(im)
    d.ellipse((210, 340, 490, 620), fill=(255, 248, 238, 255))
    d.ellipse((232, 362, 468, 598), fill=lighten(color, 0.55) + (255,))
    if mode == "q":
        _qmark(d, 350, 470, 170, darken(color, 0.25) + (255,))
    else:
        head = _head(kind, color, 360)
        # shift down so the eyes sit in the window and the chin is clipped
        mask = Image.new("L", (280, 280), 0)
        ImageDraw.Draw(mask).ellipse((4, 4, 276, 276), fill=255)
        cropped = head.resize((280, 280), Image.LANCZOS)
        # take the upper-middle of the head (the eyes)
        eye_band = cropped.crop((20, 70, 300, 350)).resize((280, 280), Image.LANCZOS)
        im.paste(eye_band, (210, 340), mask)
    d = ImageDraw.Draw(im)
    _star(d, 130, 330, 22, (255, 255, 255, 230))
    _star(d, 575, 680, 16, (255, 244, 180, 230))
    d.ellipse((150, 300, 168, 318), fill=(255, 255, 255, 180))
    d.ellipse((560, 360, 574, 374), fill=(255, 255, 255, 160))
    return im


SPRITES: dict = {}


def sprite(color, mode="q", kind=0):
    key = (color, mode, kind)
    if key not in SPRITES:
        SPRITES[key] = render_box(color, mode, kind)
    return SPRITES[key]


def hero_cluster():
    canvas = Image.new("RGBA", (1100, 1300), (0, 0, 0, 0))
    big = sprite(PINK, "peek", 0).resize((820, 984), Image.LANCZOS)
    small_a = sprite(GOLD, "q", 1).resize((280, 336), Image.LANCZOS)
    small_b = sprite(SKY, "q", 2).resize((250, 300), Image.LANCZOS)
    canvas.alpha_composite(small_a, (40, 860))
    canvas.alpha_composite(small_b, (760, 900))
    canvas.alpha_composite(big, (150, 40))
    return canvas


def shelf_slots(n, left, right, top, bottom):
    """Even, non-overlapping name plates. Works for 1 to 16 people."""
    if n < 1 or n > 16:
        raise ValueError("TEAM_NAMES supports 1 to 16 people")
    gap = 0.08 if n > 10 else 0.12 if n > 6 else 0.18
    avail = right - left
    slot_w = (avail - gap * (n - 1)) / n
    height = bottom - top
    box_h = min(height - 0.34, slot_w / 0.78)
    box_w = box_h * 0.78
    slots = []
    for i in range(n):
        cell = left + i * (slot_w + gap)
        x = cell + (slot_w - box_w) / 2
        slots.append((x, top, box_w, box_h, slot_w, cell))
    return slots


def check_shelf():
    for n in (1, 4, 6, 9, 12, 16):
        slots = shelf_slots(n, CONTENT_L, CONTENT_R, 4.6, 6.6)
        prev = None
        for x, y, w, h, slot_w, cell in slots:
            assert CONTENT_L - 0.02 <= x
            assert x + w <= CONTENT_R + 0.02
            assert y >= 4.6 - 0.02
            assert y + h <= 6.6 + 0.02
            if prev:
                assert x >= prev - 0.001
            prev = x + w


# ---------------------------------------------------------------------------
# Slide primitives
# ---------------------------------------------------------------------------

def rrect(slide, l, t, w, h, fill, line=None, lw=1.5, radius=0.12):
    sh = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(l), Inches(t), Inches(w), Inches(h))
    try:
        sh.adjustments[0] = radius
    except Exception:
        pass
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(*fill)
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = RGBColor(*line)
        sh.line.width = Pt(lw)
    return sh


def oval(slide, l, t, w, h, fill):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(l), Inches(t), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = RGBColor(*fill)
    sh.line.fill.background()
    return sh


def write_shape(shape, text, size, bold, color, align="center", anchor="middle", italic=False):
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for edge in ("margin_left", "margin_right"):
        setattr(tf, edge, Inches(0.06))
    tf.margin_top = Inches(0.03)
    tf.margin_bottom = Inches(0.02)
    for i, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        run = p.add_run()
        run.text = line
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        run.font.name = "Arial"
        run.font.color.rgb = RGBColor(*color)
    return shape


def _shadow(run):
    xml = (
        '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
        '<a:outerShdw blurRad="38100" dist="25400" dir="2700000" algn="tl">'
        '<a:srgbClr val="14061E"><a:alpha val="62000"/></a:srgbClr>'
        "</a:outerShdw></a:effectLst>"
    )
    run.font._element.append(etree.fromstring(xml))


class Board:
    def __init__(self, slide):
        self.slide = slide
        self.q = []

    def text(self, l, t, w, h, text, size, bold=False, color=INK, align="left", anchor="top", italic=False, shadow=False):
        if text is None:
            return
        need = wrapped_height(text, size, bold, w, italic)
        if need > h + 0.08:
            WARNINGS.append(f"tight {need:.2f}>{h:.2f}in @{size}pt [{text[:48].replace(chr(10), ' ')}]")
        self.q.append((l, t, w, h, text, size, bold, color, align, anchor, italic, shadow))

    def pic(self, img, l, t, w, h):
        if isinstance(img, str):
            self.slide.shapes.add_picture(img, Inches(l), Inches(t), Inches(w), Inches(h))
            return
        bio = io.BytesIO()
        img.save(bio, format="PNG")
        bio.seek(0)
        self.slide.shapes.add_picture(bio, Inches(l), Inches(t), Inches(w), Inches(h))

    def flush(self):
        for l, t, w, h, text, size, bold, color, align, anchor, italic, shadow in self.q:
            box = self.slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
            tf = box.text_frame
            tf.clear()
            tf.word_wrap = True
            tf.auto_size = MSO_AUTO_SIZE.NONE
            tf.anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
            tf.margin_left = Inches(0.04)
            tf.margin_right = Inches(0.04)
            tf.margin_top = Inches(0.02)
            tf.margin_bottom = Inches(0.02)
            for i, line in enumerate(str(text).split("\n")):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
                p.space_before = Pt(0)
                p.space_after = Pt(0)
                run = p.add_run()
                run.text = line
                run.font.size = Pt(size)
                run.font.bold = bold
                run.font.italic = italic
                run.font.name = "Arial"
                run.font.color.rgb = RGBColor(*color)
                if shadow:
                    _shadow(run)


def stage(slide, accent):
    rrect(slide, CARD_L + 0.07, CARD_T + 0.08, CARD_W, CARD_H, accent, radius=0.055)
    rrect(slide, CARD_L, CARD_T, CARD_W, CARD_H, CREAM, radius=0.055)
    rrect(slide, CARD_L + 0.22, CARD_T + 0.14, CARD_W - 0.44, 0.10, accent, radius=0.5)
    y = CARD_T + 0.36
    x0, x1 = CARD_L + 0.32, CARD_R - 0.32
    for i in range(32):
        x = x0 + (x1 - x0) * i / 31
        oval(slide, x, y, 0.07, 0.07, accent)


def footer(slide, section, page):
    colors = SEC
    for i, c in enumerate(colors):
        active = section is None or section == i
        fill = c if active else (52, 30, 82)
        ink = on(c) if active else (214, 196, 230)
        x = 0.32 + i * 0.62
        sh = rrect(slide, x, 7.02, 0.54, 0.32, fill, radius=0.5)
        write_shape(sh, f"{i + 1:02d}", 11, True, ink)
    pill = rrect(slide, CARD_R - 0.92, 7.02, 0.86, 0.32, CREAM, radius=0.5)
    write_shape(pill, str(page), 12, True, INK)


def badge(slide, label, accent):
    label = (label or "").strip()
    if not label:
        return 0.0
    pt = 12
    tw = text_width(label, pt, True)
    while tw > 3.15 and pt > 9:
        pt -= 1
        tw = text_width(label, pt, True)
    w = min(3.55, max(1.40, tw + 0.40))
    h = 0.46
    l = CARD_R - w
    sh = rrect(slide, l, 0.34, w, h, accent, radius=0.5)
    write_shape(sh, label, pt, True, on(accent))
    return w


def chrome(b, kicker, title, page, section, accent):
    stage(b.slide, accent)
    footer(b.slide, section, page)
    bw = badge(b.slide, SLIDE_SPEAKER.get(page, ""), accent)
    title_w = (CARD_R - bw - 0.16) - 0.38 if bw else CARD_R - 0.50
    pt = fit_pt(title, True, title_w, 26, 15)
    b.text(0.40, 0.28, min(8.6, title_w), 0.28, kicker, 13, True, accent, "left", "middle")
    b.text(0.38, 0.54, title_w, 0.60, title, pt, True, WHITE, "left", "middle", shadow=True)


def cols(n, gap=0.12, left=CONTENT_L, right=CONTENT_R):
    w = (right - left - gap * (n - 1)) / n
    return [(left + i * (w + gap), w) for i in range(n)]


def panel(slide, l, t, w, h, fill, line, radius=0.10):
    return rrect(slide, l, t, w, h, fill, line=line, lw=1.75, radius=radius)


def fmt_num(v):
    if isinstance(v, str):
        return v
    if abs(v - round(v)) < 1e-6:
        return str(int(round(v)))
    return f"{v:.2f}".rstrip("0").rstrip(".")


def bars(b, l, t, w, h, title, labels, values):
    panel(b.slide, l, t, w, h, wash(SKY, 0.9), SKY, radius=0.08)
    b.text(l + 0.12, t + 0.08, w - 0.24, 0.32, title, 13, True, INK, "left", "middle")
    vmax = max(values) * 1.25
    n = len(values)
    plot_top = t + 0.52
    plot_h = h - 1.05
    gap = 0.05
    inner_l = l + 0.14
    inner_w = w - 0.28
    bw = (inner_w - gap * (n + 1)) / n
    base = plot_top + plot_h
    rrect(b.slide, inner_l, base, inner_w, 0.015, INK, radius=0.0)
    for i, (lab, val) in enumerate(zip(labels, values)):
        bh = max(0.05, plot_h * (float(val) / vmax))
        x = inner_l + gap + i * (bw + gap)
        y = base - bh
        rrect(b.slide, x, y, bw, bh, PAL[i % len(PAL)], radius=0.35)
        b.text(x - 0.06, y - 0.24, bw + 0.12, 0.22, fmt_num(val), 9, True, INK, "center", "middle")
        b.text(x - 0.08, base + 0.04, bw + 0.16, 0.36, str(lab), 9, False, MUTED, "center", "top")


def stat(b, l, t, w, h, big, small, accent, big_pt=28):
    panel(b.slide, l, t, w, h, wash(accent, 0.84), accent, radius=0.1)
    pt = fit_pt(big, True, w - 0.2, big_pt, 14)
    b.text(l + 0.12, t + 0.08, w - 0.22, h * 0.48, big, pt, True, accent, "left", "middle")
    b.text(l + 0.12, t + h * 0.50, w - 0.22, h * 0.44, small, 13, False, INK, "left", "top")


def add_fade(slide):
    xml = (
        '<p:transition xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" spd="med">'
        "<p:fade/></p:transition>"
    )
    slide._element.append(etree.fromstring(xml))


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text


# ---------------------------------------------------------------------------
# Slides
# ---------------------------------------------------------------------------

def s01(b, hero):
    footer(b.slide, None, 1)
    badge(b.slide, SLIDE_SPEAKER.get(1, ""), PINK)
    rrect(b.slide, 0.40, 0.95, 7.35, 5.35, (28, 12, 58), radius=0.06)
    rrect(b.slide, 0.40 + 0.06, 0.95 + 0.07, 7.35, 5.35, PINK, radius=0.06)
    # redraw panel on top of its candy shadow
    rrect(b.slide, 0.40, 0.95, 7.35, 5.35, (28, 12, 58), radius=0.06)
    ticket = rrect(b.slide, 0.62, 1.15, 6.9, 0.48, GOLD, radius=0.18)
    write_shape(ticket, "GROUP CASE · MIS II · TONGJI SEM", 13, True, INK)
    b.text(
        0.62,
        1.80,
        6.95,
        2.35,
        "How information systems power a global designer-toy business",
        32,
        True,
        WHITE,
        "left",
        "top",
        shadow=True,
    )
    rrect(b.slide, 0.64, 3.45, 2.1, 0.08, PINK, radius=0.5)
    # Tall on purpose: any number of names can wrap inside this one box.
    members = rrect(b.slide, 0.62, 3.70, 6.9, 2.15, CREAM, radius=0.08)
    write_shape(members, "Group members: ______________________", 18, True, INK, "left", "top")
    b.pic(hero, 7.55, 0.85, 5.35, 6.32)


def s02(b):
    chrome(b, "ROADMAP", "Five questions, nine voices", 2, None, GOLD)
    titles = [
        "The company and its market",
        "Pain points",
        "The systems",
        "Results, difficulties, impact",
        "Conclusion and outlook",
    ]
    colors = SEC
    for i, (x, w) in enumerate(cols(5, 0.10)):
        b.text(x, 1.82, w, 0.40, f"{i + 1:02d}", 22, True, colors[i], "center", "middle")
        bw = min(1.55, w - 0.08)
        b.pic(sprite(colors[i], "q", i), x + (w - bw) / 2, 2.24, bw, bw * 1.2)
        b.text(x + 0.04, 4.20, w - 0.08, 0.95, titles[i], 14, True, INK, "center", "top")
        b.text(x + 0.04, 5.20, w - 0.08, 0.70, ROADMAP_WHO[i], 13, False, MUTED, "center", "top")


def s03(b):
    chrome(b, "01 · THE COMPANY", "From a Beijing gift shop to an IP platform", 3, 0, PINK)
    b.text(
        CONTENT_L,
        1.82,
        7.3,
        0.85,
        "Founded 2010 in Beijing, listed in Hong Kong in December 2020.\n"
        "It signs artists and turns their characters into collectibles, sold mostly as blind boxes at RMB 59–99.",
        14,
        False,
        INK,
    )
    # photo sleeve
    panel(b.slide, 8.05, 1.82, 3.30, 2.55, wash(PINK, 0.75), PINK, 0.08)
    b.pic(sprite(BUBBLE, "q", 3), 8.20, 1.95, 0.85, 1.02)
    b.text(9.10, 1.95, 2.05, 0.40, "PHOTO", 16, True, PINK, "left", "middle")
    b.text(8.20, 3.15, 3.00, 0.95, "Store photo: to be added", 14, False, INK, "left", "top")
    names = ["MOLLY", "SKULLPANDA", "CRYBABY", "THE MONSTERS · Labubu"]
    for i, name in enumerate(names):
        x = CONTENT_L + (i % 4) * 1.85
        y = 2.75
        if i == 3:
            x = CONTENT_L
            # four across would overflow 7.3; use a wrapping row of 4 in the left area
        pass
    xs = cols(4, 0.10, CONTENT_L, 7.90)
    for i, name in enumerate(names):
        x, w = xs[i]
        sh = panel(b.slide, x, 2.78, w, 0.70, wash(PAL[i], 0.8), PAL[i], 0.16)
        write_shape(sh, name, fit_pt(name, True, w, 12, 9), True, INK)
    stats = [
        ("RMB 37.1 bn", "revenue in 2025", PINK),
        ("82.4 m", "members in mainland China, mid-2026", ORANGE),
        ("676 + 2,827", "stores and Roboshops worldwide", MINT),
    ]
    for i, ((x, w), (big, small, c)) in enumerate(zip(cols(3), stats)):
        stat(b, x, 3.70, w, 2.70, big, small, c, 26)


def s04(b):
    chrome(b, "01 · CHANNELS", "Where the fans buy", 4, 0, ORANGE)
    items = [
        ("676 stores", "Retail stores worldwide, the place where fans meet the brand", PINK),
        ("2,827 Roboshops", "Vending machines that sell blind boxes around the clock", GOLD),
        ("Own digital channels", "WeChat mini program and app, including the Pop Draw online blind box", SKY),
        ("Third-party platforms", "Tmall, JD and Douyin in China, plus overseas marketplaces", GRAPE),
    ]
    positions = []
    gap_x, gap_y = 0.12, 0.12
    cw = (CONTENT_R - CONTENT_L - gap_x) / 2
    ch = 1.85
    for i in range(4):
        positions.append((CONTENT_L + (i % 2) * (cw + gap_x), 1.82 + (i // 2) * (ch + gap_y)))
    for (x, y), (title, body, c) in zip(positions, items):
        panel(b.slide, x, y, cw, ch, wash(c, 0.84), c, 0.1)
        b.pic(sprite(c, "q"), x + 0.12, y + 0.28, 0.95, 1.14)
        b.text(x + 1.18, y + 0.18, cw - 1.35, 0.55, title, 16, True, c, "left", "middle")
        b.text(x + 1.18, y + 0.75, cw - 1.35, 0.95, body, 13, False, INK, "left", "top")
    band = rrect(b.slide, CONTENT_L, 5.78, CONTENT_R - CONTENT_L, 0.72, PINK, radius=0.1)
    write_shape(
        band,
        "Most products are blind boxes at RMB 59–99. In 2025 plush toys overtook figures as the largest category.",
        13,
        True,
        WHITE,
        "left",
        "middle",
    )


def s05(b):
    chrome(b, "01 · GROWTH", "Growth was fast, but not steady", 5, 0, GOLD)
    stat(b, CONTENT_L, 1.85, 5.35, 2.15, "17% → 44%", "overseas share of revenue, 2023 → 2025", PINK, 32)
    stat(b, CONTENT_L, 4.15, 5.35, 2.15, "−45–50%", "revenue in Q3 2026 after the Labubu peak", ORANGE, 32)
    bars(
        b,
        6.05,
        1.85,
        5.30,
        4.45,
        "Revenue, RMB billion",
        ["2019", "2020", "2021", "2022", "2023", "2024", "2025"],
        [1.68, 2.51, 4.49, 4.62, 6.3, 13.04, 37.12],
    )


def s06(b):
    chrome(b, "01 · CUSTOMERS AND MARKET", "Young, urban and very engaged", 6, 0, SKY)
    items = [
        ("82.4 m", "registered members in mainland China, mid-2026", PINK),
        ("92.9%", "of mainland sales made by members (H1 2026)", MINT),
        ("≈ 20% a year", "growth of the Chinese collectible-toy market, which could pass RMB 110 bn in 2026", GOLD),
    ]
    for (x, w), item in zip(cols(3, 0.14), items):
        stat(b, x, 1.90, w, 3.55, item[0], item[1], item[2], 28)
    b.text(
        CONTENT_L,
        5.65,
        CONTENT_R - CONTENT_L,
        0.70,
        "One industry estimate (China Briefing); we found no second source.",
        13,
        False,
        MUTED,
        italic=True,
    )


def s07(b):
    chrome(b, "01 · GOING GLOBAL", "Abroad: big opportunity, big swing", 7, 0, GRAPE)
    items = [
        ("16.9% → 43.8%", "overseas share of revenue, 2023 → 2025", PINK),
        ("185 of 630", "stores outside mainland China at end-2025", SKY),
        ("72 → 100+", "US stores, network now being expanded", MINT),
        ("−70–75%", "Americas revenue in Q3 2026", ORANGE),
    ]
    for i, ((big, small, c), (x, w)) in enumerate(zip(items, cols(2, 0.14))):
        # cols(2) only returns 2; place 2x2 manually
        pass
    cw = (CONTENT_R - CONTENT_L - 0.14) / 2
    ch = 2.20
    for i, (big, small, c) in enumerate(items):
        x = CONTENT_L + (i % 2) * (cw + 0.14)
        y = 1.85 + (i // 2) * (ch + 0.14)
        stat(b, x, y, cw, ch, big, small, c, 30)


def s08(b):
    chrome(b, "01 · PORTER'S FIVE FORCES", "The moat is IP and customer knowledge", 8, 0, PINK)
    panel(b.slide, CONTENT_L, 1.82, CONTENT_R - CONTENT_L, 1.15, wash(PINK, 0.82), PINK, 0.1)
    b.pic(sprite(PINK, "q", 4), CONTENT_L + 0.12, 1.90, 0.82, 0.98)
    b.text(CONTENT_L + 1.10, 1.88, 6.5, 0.50, "POP MART", 22, True, PINK, "left", "middle")
    b.text(CONTENT_L + 1.10, 2.38, 6.5, 0.42, "IP + customer data", 14, False, INK, "left", "middle")
    cards = [
        ("Rivalry  RISING", "Top Toy, 52TOYS, Sanrio, Disney", ORANGE),
        ("Buyers  STRONG", "No switching cost, many alternatives", GOLD),
        ("Substitutes  WEAK", "Each IP is unique and contract-protected", MINT),
        ("Suppliers  WEAK", "Many factories, but tariff exposure", SKY),
        ("New entrants  LIMITED  The box is easy to copy, the IP is not", "", GRAPE),
    ]
    for (x, w), (title, body, c) in zip(cols(5, 0.08), cards):
        panel(b.slide, x, 3.15, w, 3.25, wash(c, 0.86), c, 0.1)
        b.text(x + 0.08, 3.28, w - 0.16, 1.35, title, 13, True, c, "left", "top")
        if body:
            b.text(x + 0.08, 4.65, w - 0.16, 1.50, body, 13, False, INK, "left", "top")


def _swot_pair(b, left_letter, left_name, left_color, left_points, right_letter, right_name, right_color, right_points, y=1.82):
    width = (CONTENT_R - CONTENT_L - 0.16) / 2
    for x, letter, name, color, points in (
        (CONTENT_L, left_letter, left_name, left_color, left_points),
        (CONTENT_L + width + 0.16, right_letter, right_name, right_color, right_points),
    ):
        panel(b.slide, x, y, width, 4.65, wash(color, 0.9), color, 0.08)
        oval(b.slide, x + 0.16, y + 0.16, 0.55, 0.55, color)
        # letter sits in the circle via a text box flushed later; draw a shape with text now
        circ = oval(b.slide, x + 0.16, y + 0.16, 0.55, 0.55, color)
        write_shape(circ, letter, 18, True, on(color))
        b.text(x + 0.84, y + 0.18, width - 1.05, 0.50, name, 20, True, color, "left", "middle")
        yy = y + 0.90
        for title, body in points:
            b.text(x + 0.18, yy, width - 0.36, 0.32, title, 14, True, INK)
            b.text(x + 0.18, yy + 0.32, width - 0.36, 1.15, body, 13, False, INK)
            yy += 1.55


def s09(b):
    chrome(b, "01 · SWOT (1/2)", "Strengths and weaknesses", 9, 0, MINT)
    _swot_pair(
        b,
        "S",
        "Strengths",
        MINT,
        [
            (
                "It owns the customer relationship",
                "72.6 m members made 93.7% of mainland sales in 2025. Most toy makers sell through retailers and never learn who the final buyer is.",
            ),
            (
                "Pricing power",
                "Gross margin rose from 57.5% (2022) to 72.1% (2025): customers pay for the character, not for the plastic.",
            ),
        ],
        "W",
        "Weaknesses",
        ORANGE,
        [
            (
                "Dependence on one IP",
                "THE MONSTERS went from 23.3% to 38.1% of revenue (2024–25). When Labubu cooled, Q3 2026 revenue fell 45–50%.",
            ),
            (
                "A slow back end",
                "201 inventory days in H1 2026. The company says the stock is for overseas growth; we think part of it is unsold (our reading).",
            ),
        ],
    )


def s10(b):
    chrome(b, "01 · SWOT (2/2)", "Opportunities and threats", 10, 0, SKY)
    _swot_pair(
        b,
        "O",
        "Opportunities",
        SKY,
        [
            (
                "Stores abroad, not just sales",
                "Overseas reached 43.8% of revenue, but only 185 of 630 stores were outside mainland China.",
            ),
            (
                "Turn buyers into members",
                "More stores (US: 72 → 100+) could build a loyal member base, as happened in China.",
            ),
        ],
        "T",
        "Threats",
        GRAPE,
        [
            (
                "Speculation and fakes",
                "Dutch customs seized about 400,000 fake Labubus in six months of 2025. When resale prices fall, speculators leave.",
            ),
            (
                "Regulation of blind boxes",
                "Sales to children under 8 are banned. A People's Daily call for tighter rules cut the shares by up to 6.6% in a day.",
            ),
        ],
    )


def s11(b):
    chrome(b, "02 · PAIN POINTS", "Four pain points in two periods", 11, 1, ORANGE)
    eras = [("IPO growth · 2019–2021", PINK), ("Labubu boom · 2025–26", GRAPE)]
    cw = (CONTENT_R - CONTENT_L - 0.14) / 2
    for i, (label, c) in enumerate(eras):
        sh = rrect(b.slide, CONTENT_L + i * (cw + 0.14), 1.84, cw, 0.48, c, radius=0.16)
        write_shape(sh, label, 14, True, on(c))
    pains = [
        ("Disconnected stock", "Online and offline inventory not in one place", PINK),
        ("Slow supply chain", "Months from design to shelf, stock days rising", ORANGE),
        ("Faceless customers", "No single view of the same buyer across channels", SKY),
        ("Distorted demand", "Resellers' purchases looked like real demand", GRAPE),
    ]
    for i, (title, body, c) in enumerate(pains):
        x, w = cols(4, 0.10)[i]
        panel(b.slide, x, 2.52, w, 2.85, wash(c, 0.84), c, 0.1)
        b.pic(sprite(c, "q", i), x + (w - 1.15) / 2, 2.66, 1.15, 1.38)
        b.text(x + 0.08, 4.10, w - 0.16, 0.55, title, 13, True, c, "center", "middle")
        b.text(x + 0.08, 4.62, w - 0.16, 0.65, body, 12, False, INK, "center", "top")
    b.text(
        CONTENT_L,
        5.55,
        CONTENT_R - CONTENT_L,
        0.85,
        "In both periods the company was better at the customer side than at the back end.",
        15,
        True,
        INK,
        "left",
        "middle",
    )


def s12(b):
    chrome(b, "02 · PAIN POINT 1", "Sold out here, unsold there", 12, 1, PINK)
    nodes = [
        ("Warehouse", "Nanjing", PINK),
        ("Warehouse", "Dongguan", ORANGE),
        ("Stores", "", GOLD),
        ("Roboshops", "", SKY),
        ("Online", "", GRAPE),
    ]
    for i, ((x, w), (a, c, col)) in enumerate(zip(cols(5, 0.08), nodes)):
        panel(b.slide, x, 1.85, w, 1.35, wash(col, 0.84), col, 0.1)
        b.text(x + 0.06, 1.92, w - 0.12, 0.55, a, 14, True, col, "center", "middle")
        if c:
            b.text(x + 0.06, 2.45, w - 0.12, 0.55, c, 14, False, INK, "center", "middle")
    stamp = rrect(b.slide, 4.35, 3.05, 2.55, 0.42, ORANGE, radius=0.2)
    write_shape(stamp, "not in sync", 13, True, WHITE)
    stat(b, CONTENT_L, 3.60, 5.30, 1.35, "37.9%", "of revenue online, 2020", PINK, 28)
    stat(b, 6.00, 3.60, 5.35, 1.35, "1,351", "Roboshops, 2020", SKY, 28)
    panel(b.slide, CONTENT_L, 5.08, CONTENT_R - CONTENT_L, 1.42, wash(ORANGE, 0.9), ORANGE, 0.08)
    b.text(CONTENT_L + 0.16, 5.14, 10.6, 0.28, "What it costs", 14, True, ORANGE)
    b.text(
        CONTENT_L + 0.16,
        5.42,
        10.7,
        0.58,
        "A figure sells out in one channel and sits unsold in another. For limited editions the loss is permanent: the fan buys from a reseller instead.",
        13,
        False,
        INK,
    )
    b.text(
        CONTENT_L + 0.16,
        6.02,
        10.7,
        0.38,
        "One press source (2021), consistent with the IPO plan to fund warehouse and inventory systems.",
        12,
        False,
        MUTED,
        italic=True,
    )


def s13(b):
    chrome(b, "02 · PAIN POINT 2", "From six weeks to five months in stock", 13, 1, ORANGE)
    stat(b, CONTENT_L, 1.85, 5.45, 1.70, "Once per sales cycle", "Production orders were placed only once per cycle", GOLD, 20)
    stat(b, CONTENT_L, 3.70, 5.45, 1.55, "6–10 months", "From design to shelf for a top IP", ORANGE, 26)
    b.text(
        CONTENT_L,
        5.40,
        5.45,
        1.05,
        "What it costs: cash tied up, write-down risk, and no time to react when a series is a hit or a flop.",
        14,
        False,
        INK,
    )
    bars(
        b,
        6.15,
        1.85,
        5.20,
        4.55,
        "Inventory turnover days (HKEX filings)",
        ["2019", "2020", "2022"],
        [46, 78, 156],
    )


def s14(b):
    chrome(b, "02 · PAIN POINT 3", "One fan, four anonymous records", 14, 1, SKY)
    b.text(CONTENT_L, 1.82, 4.2, 0.45, "same person?", 22, True, GRAPE, "left", "middle")
    channels = ["Store  ?", "Roboshop  ?", "Tmall  ?", "Mini program  ?"]
    for (x, w), label, c in zip(cols(4, 0.10), channels, (PINK, ORANGE, SKY, MINT)):
        panel(b.slide, x, 2.35, w, 1.55, wash(c, 0.84), c, 0.1)
        b.text(x + 0.08, 2.45, w - 0.16, 1.30, label, 16, True, c, "center", "middle")
    stat(b, CONTENT_L, 4.10, 3.3, 2.30, "2.2 m", "registered members at the end of 2019", PINK, 32)
    panel(b.slide, 4.00, 4.10, 7.35, 2.30, wash(SKY, 0.9), SKY, 0.08)
    b.text(4.18, 4.22, 7.0, 0.40, "Why it mattered", 16, True, SKY)
    b.text(
        4.18,
        4.65,
        7.0,
        1.55,
        "The company could not tell if the online buyer and the store buyer were the same person, so it could not see its most loyal collectors. The model depends on fans who buy series after series: later, members made over 90% of sales.",
        14,
        False,
        INK,
    )


def s15(b):
    chrome(b, "02 · THE LABUBU CYCLE", "When the data cannot tell a fan from a reseller", 15, 1, GRAPE)
    steps = [
        ("1", "Scarcity", "Labubu constantly sold out (2025)", PINK),
        ("2", "Resellers buy", "Speculative purchases look like demand", ORANGE),
        ("3", "Output ×10", "~30 m plush units a month", GOLD),
        ("4", "Stock piles up", "Inventory 102 → 201 days", SKY),
        ("5", "Sales fall", "Q3 2026 revenue −45–50%", GRAPE),
    ]
    # conveyor
    rrect(b.slide, CONTENT_L, 3.55, CONTENT_R - CONTENT_L, 0.18, darken(GOLD, 0.05), radius=0.5)
    for (x, w), (num, title, body, c) in zip(cols(5, 0.08), steps):
        oval(b.slide, x + w / 2 - 0.22, 3.42, 0.44, 0.44, c)
        b.text(x, 1.88, w, 0.36, num, 18, True, c, "center", "middle")
        panel(b.slide, x, 2.28, w, 1.15, wash(c, 0.84), c, 0.1)
        b.text(x + 0.06, 2.32, w - 0.12, 0.48, title, 13, True, c, "center", "middle")
        b.text(x + 0.06, 2.78, w - 0.12, 0.58, body, 12, False, INK, "center", "top")
        b.text(x + w / 2 - 0.22, 3.42, 0.44, 0.44, num, 12, True, on(c), "center", "middle")
    panel(b.slide, CONTENT_L, 5.20, CONTENT_R - CONTENT_L, 1.25, wash(GRAPE, 0.9), GRAPE, 0.08)
    b.text(
        CONTENT_L + 0.18,
        5.32,
        CONTENT_R - CONTENT_L - 0.36,
        1.00,
        "Bullwhip effect (Laudon, ch. 9): demand information is distorted along the supply chain and creates excess stock. Applying it here is our interpretation.",
        14,
        False,
        INK,
        "left",
        "middle",
    )


def s16(b):
    chrome(b, "02 · PAIN POINT 4", "Accurate data, wrong signal", 16, 1, ORANGE)
    panel(b.slide, CONTENT_L, 1.85, CONTENT_R - CONTENT_L, 2.15, wash(PINK, 0.88), PINK, 0.08)
    b.text(CONTENT_L + 0.15, 1.95, 1.0, 1.3, "“", 60, True, PINK, "left", "top")
    b.text(
        CONTENT_L + 1.15,
        2.15,
        9.6,
        1.50,
        "The systems recorded every purchase accurately, but they could not tell a fan from a reseller.",
        20,
        True,
        INK,
        "left",
        "middle",
    )
    stat(b, CONTENT_L, 4.20, 4.6, 2.20, "×10", "plush output, to ~30 m units a month (Aug 2025)", ORANGE, 40)
    panel(b.slide, 5.30, 4.20, 6.05, 2.20, wash(GRAPE, 0.88), GRAPE, 0.08)
    b.text(
        5.48,
        4.35,
        5.7,
        1.90,
        "Scarcity on purpose?\nSome observers say yes. The CEO denied any “hunger marketing”: factories were at full capacity.",
        14,
        False,
        INK,
    )


def s17(b):
    chrome(b, "03 · THE SYSTEMS", "No single ERP: layers built since 2017", 17, 2, SKY)
    layers = [
        ("CHANNELS", "Stores · POS    Roboshops    WeChat mini program    Tmall · JD · Douyin    Overseas e-commerce", PINK),
        ("INTEGRATION", "Omnichannel OMS + middle platform (Baison)\nStore systems: POS, pricing, promotions (HEADING, 2017)", GOLD),
        ("DATA & CUSTOMERS", "Unified membership / CRM (HEADING 2017; Tencent 2019)\nData middle platform (Alibaba Cloud, 2019)", SKY),
        ("BACK END", "Warehouses + WMS (Fuller, 2020)\nSupply chain centre '3A': daily forecasts, monthly S&OP", MINT),
    ]
    y = 1.82
    for name, body, c in layers:
        panel(b.slide, CONTENT_L, y, CONTENT_R - CONTENT_L, 1.05, wash(c, 0.86), c, 0.08)
        tag = rrect(b.slide, CONTENT_L + 0.12, y + 0.28, 2.35, 0.48, c, radius=0.14)
        write_shape(tag, name, 11, True, on(c))
        b.text(CONTENT_L + 2.60, y + 0.12, 8.15, 0.82, body, 13, False, INK, "left", "middle")
        y += 1.12
    b.text(
        CONTENT_L,
        6.32,
        CONTENT_R - CONTENT_L,
        0.32,
        "Reconstructed from vendor case studies and press reports; not an official company diagram.",
        12,
        False,
        MUTED,
        italic=True,
    )


def s18(b):
    chrome(b, "03 · SYSTEM INVENTORY", "Six systems, and how sure we are about each", 18, 2, SKY)
    headers = [(CONTENT_L, 3.05, "System (year)"), (3.60, 1.90, "Type"), (5.55, 3.95, "What it does"), (9.55, 1.90, "Evidence")]
    for x, w, label in headers:
        b.text(x, 1.78, w, 0.28, label, 11, True, MUTED, "left", "middle")
    rows = [
        ("HEADING POS + CRM (2017)", "Store system, CRM", "Checkout, pricing by channel, member points and promotions", "Vendor case", MINT),
        ("Tencent Smart Retail (2019)", "CRM, social commerce", "One membership across mini program, WeChat groups and e-commerce", "One press source", GOLD),
        ("Alibaba Cloud data platform (2019)", "BI, data platform", "Online and offline data, user tags, product ideas with Tmall", "One press source", SKY),
        ("Baison OMS + middle platform", "Order management", "Orders from 10+ platforms, fulfilment rules, dashboards", "Vendor case", ORANGE),
        ("Fuller WMS (2020)", "Warehousing", "Links the central hubs to stores and Roboshops", "One press source", GRAPE),
        ("“3A” supply chain centre (2023)", "SCM, planning", "Daily forecasts, monthly S&OP, central procurement", "Press + HKEX filing", PINK),
    ]
    y = 2.10
    for name, typ, what, ev, c in rows:
        panel(b.slide, CONTENT_L, y, CONTENT_R - CONTENT_L, 0.62, wash(c, 0.9), c, 0.08)
        b.text(CONTENT_L + 0.08, y, 2.95, 0.62, name, 11, True, INK, "left", "middle")
        b.text(3.60, y, 1.85, 0.62, typ, 11, False, INK, "left", "middle")
        b.text(5.55, y, 3.90, 0.62, what, 11, False, INK, "left", "middle")
        tag = rrect(b.slide, 9.55, y + 0.12, 1.82, 0.38, c, radius=0.14)
        write_shape(tag, ev, fit_pt(ev, True, 1.7, 10, 8), True, on(c))
        y += 0.66
    b.text(
        CONTENT_L,
        6.10,
        CONTENT_R - CONTENT_L,
        0.52,
        "Confirmed by Pop Mart's own filings: HK$346.9 m of IPO money for marketing, logistics, supply chain, warehousing, membership and store systems. Vendor names were never disclosed.",
        12,
        False,
        INK,
    )


def s19(b):
    chrome(b, "03 · WHAT THE SYSTEMS DO", "The CRM is also a shop window", 19, 2, MINT)
    cards = [
        ("One customer, every channel", "Unified membership across stores, app, mini program and social media.", "VENDOR + PRESS", PINK),
        ("Pop Draw", "Online blind-box machine. Online was 37.9% of revenue in 2020, and Pop Draw about half of it.", "HKEX FILING", GOLD),
        ("Data shapes the product", "In-house research team (50+ projects a year) and toy-fair data guide IP design and volumes.", "PRESS", SKY),
    ]
    for (x, w), (title, body, tag, c) in zip(cols(3, 0.12), cards):
        panel(b.slide, x, 1.88, w, 4.50, wash(c, 0.86), c, 0.1)
        b.pic(sprite(c, "peek" if title == "Pop Draw" else "q", 2), x + (w - 1.7) / 2, 2.05, 1.70, 2.04)
        b.text(x + 0.12, 4.20, w - 0.24, 0.70, title, 15, True, c, "center", "middle")
        b.text(x + 0.12, 4.90, w - 0.24, 0.85, body, 12, False, INK, "center", "top")
        sh = rrect(b.slide, x + 0.35, 5.80, w - 0.70, 0.38, c, radius=0.16)
        write_shape(sh, tag, 11, True, on(c))


def s20(b):
    chrome(b, "04 · BEFORE AND AFTER", "Membership is the clearest success", 20, 3, MINT)
    stat(b, CONTENT_L, 1.85, 5.45, 2.05, "88.8%  →  93.7%", "Members' share of sales\n2020 → 2025", PINK, 26)
    stat(b, CONTENT_L, 4.05, 5.45, 2.05, "50.0%  →  55.7%", "Repurchase rate\n2023 → 2025: modest", GOLD, 26)
    bars(
        b,
        6.15,
        1.85,
        5.20,
        4.50,
        "Registered members, mainland China (million)",
        ["2019", "2020", "2023", "2024", "2025", "H1 2026"],
        [2.2, 7.4, 34.4, 46.1, 72.6, 82.4],
    )


def s21(b):
    chrome(b, "04 · BEFORE AND AFTER", "Stock control improved, then broke under the boom", 21, 3, ORANGE)
    panel(b.slide, CONTENT_L, 1.85, 5.45, 2.05, wash(MINT, 0.84), MINT, 0.1)
    b.text(CONTENT_L + 0.16, 1.98, 5.1, 0.45, "2022–2024", 18, True, MINT)
    b.text(CONTENT_L + 0.16, 2.50, 5.1, 1.10, "156 → 102 days as new planning routines arrive", 16, False, INK)
    panel(b.slide, CONTENT_L, 4.05, 5.45, 2.05, wash(ORANGE, 0.84), ORANGE, 0.1)
    b.text(CONTENT_L + 0.16, 4.18, 5.1, 0.45, "2025–2026", 18, True, ORANGE)
    b.text(CONTENT_L + 0.16, 4.70, 5.1, 1.15, "Back to 201 days: routine planning worked, exceptional demand did not", 16, False, INK)
    bars(
        b,
        6.15,
        1.85,
        5.20,
        4.50,
        "Inventory turnover days",
        ["2019", "2020", "2022", "2023", "2024", "2025", "H1 2026"],
        [46, 78, 156, 133, 102, 123, 201],
    )


def s22(b):
    chrome(b, "04 · BEFORE AND AFTER", "Reading the scoreboard carefully", 22, 3, MINT)
    rows = [
        ("Registered members", "2.2 m → 82.4 m", "2019 → H1 2026", "Clear success", MINT),
        ("Members' share of sales", "88.8% → 93.7%", "2020 → 2025", "Strong", SKY),
        ("Repurchase rate", "50.0% → 55.7%", "2023 → 2025 (51.6% in H1 2026)", "Modest", GOLD),
        ("Inventory days", "156 → 102 → 201", "2022 → 2024 → H1 2026", "Mixed", ORANGE),
        ("Order channels in one OMS", "Separate → 10+", "Vendor claim", "Unconfirmed", GRAPE),
        ("Plush capacity / month", "< 3 m → ~30 m", "2024 → Aug 2025", "Scaled up", PINK),
    ]
    y = 1.82
    for name, change, period, verdict, c in rows:
        panel(b.slide, CONTENT_L, y, CONTENT_R - CONTENT_L, 0.68, wash(c, 0.9), c, 0.1)
        b.text(CONTENT_L + 0.12, y, 3.15, 0.68, name, 13, True, INK, "left", "middle")
        b.text(3.75, y, 2.55, 0.68, change, 14, True, c, "left", "middle")
        b.text(6.35, y, 3.15, 0.68, period, 12, False, MUTED, "left", "middle")
        tag = rrect(b.slide, 9.55, y + 0.14, 1.80, 0.40, c, radius=0.16)
        write_shape(tag, verdict, fit_pt(verdict, True, 1.65, 11, 9), True, on(c))
        y += 0.72
    b.text(
        CONTENT_L,
        6.18,
        CONTENT_R - CONTENT_L,
        0.42,
        "The systems were not the only cause: Labubu itself drove much of the change.",
        13,
        True,
        INK,
    )


def s23(b):
    chrome(b, "04 · IMPLEMENTATION", "Three reasons it was hard", 23, 3, ORANGE)
    cards = [
        ("Timing", "HK$242 m of the HK$346.9 m IT budget still unused at end-2023; completion pushed to 2025", "HKEX FILING", PINK),
        ("Integration", "Several vendors, one company: stock still not fully connected in 2021", "PRESS", ORANGE),
        ("Scale under pressure", "710,000 mini Labubus sold in 30 minutes; resellers competing with fans", "PRESS", GRAPE),
    ]
    for (x, w), (title, body, tag, c) in zip(cols(3, 0.14), cards):
        panel(b.slide, x, 1.90, w, 4.45, wash(c, 0.86), c, 0.1)
        b.pic(sprite(c, "q", 5), x + (w - 1.55) / 2, 2.10, 1.55, 1.86)
        b.text(x + 0.14, 4.10, w - 0.28, 0.55, title, 18, True, c, "center", "middle")
        b.text(x + 0.16, 4.70, w - 0.32, 1.05, body, 13, False, INK, "center", "top")
        sh = rrect(b.slide, x + (w - 1.7) / 2, 5.80, 1.70, 0.36, c, radius=0.16)
        write_shape(sh, tag, 11, True, on(c))


def s24(b):
    chrome(b, "04 · TIMELINE", "Late, slow, then tested by the boom", 24, 3, SKY)
    events = [
        ("2017", "HEADING store system and CRM", PINK),
        ("2019", "Serious digitalisation starts: Tencent, Alibaba Cloud", ORANGE),
        ("Dec 2020", "IPO: HK$346.9 m for systems; WMS vendor signed < 1 month before", GOLD),
        ("End-2023", "HK$242 m of that budget still unused; 3A supply chain centre", MINT),
        ("2025", "Completion of the IT projects postponed to end-2025", SKY),
        ("Aug 2026", "CEO: the boom exposed weak supply chain, store ops and inventory", GRAPE),
    ]
    rrect(b.slide, CONTENT_L, 3.95, CONTENT_R - CONTENT_L, 0.08, darken(SKY, 0.1), radius=0.5)
    for i, (when, what, c) in enumerate(events):
        col = i % 3
        row = i // 3
        w = (CONTENT_R - CONTENT_L - 0.24) / 3
        x = CONTENT_L + col * (w + 0.12)
        y = 1.85 + row * 2.30
        panel(b.slide, x, y, w, 1.95, wash(c, 0.86), c, 0.1)
        b.text(x + 0.12, y + 0.12, w - 0.24, 0.42, when, 16, True, c)
        b.text(x + 0.12, y + 0.58, w - 0.24, 1.20, what, 13, False, INK)


def s25(b):
    chrome(b, "04 · PEOPLE AND PROCESSES", "Who resists, and what changed", 25, 3, GRAPE)
    b.text(CONTENT_L, 1.82, 7.5, 0.36, "OUR ANALYSIS · LAUDON CH. 3", 13, True, GRAPE, "left", "middle")
    b.text(
        CONTENT_L,
        2.18,
        CONTENT_R - CONTENT_L,
        0.40,
        "No public evidence of resistance. The likely friction points:",
        14,
        False,
        INK,
    )
    roles = [
        ("Store staff", "follow central prices and allocations", PINK),
        ("Merchandisers", "see design and volume choices checked against data", ORANGE),
        ("Marketing", "Targets known members, not anonymous buyers", GOLD),
        ("Product", "Research and toy-fair data, not intuition alone", SKY),
        ("Planning", "Daily forecasts and monthly S&OP; centralised procurement", MINT),
    ]
    for (x, w), (role, body, c) in zip(cols(5, 0.10), roles):
        panel(b.slide, x, 2.75, w, 3.55, wash(c, 0.86), c, 0.1)
        b.text(x + 0.08, 2.90, w - 0.16, 0.85, role, 14, True, c, "center", "middle")
        b.text(x + 0.10, 3.80, w - 0.20, 2.10, body, 13, False, INK, "center", "top")


def s26(b):
    chrome(b, "05 · CONCLUSION", "Strong front end, weak back end", 26, 4, GOLD)
    panel(b.slide, CONTENT_L, 1.90, 5.35, 4.45, wash(MINT, 0.82), MINT, 0.1)
    b.pic(sprite(MINT, "peek", 3), CONTENT_L + 1.55, 2.05, 2.15, 2.58)
    b.text(CONTENT_L + 0.2, 4.70, 4.95, 0.70, "FRONT END\nKnows who its fans are", 18, True, MINT, "center", "middle")
    b.text(CONTENT_L + 0.25, 5.45, 4.9, 0.70, "Unified members, Pop Draw, data-driven IP choices", 14, False, INK, "center", "top")
    panel(b.slide, 6.05, 1.90, 5.30, 4.45, wash(ORANGE, 0.82), ORANGE, 0.1)
    b.pic(sprite(ORANGE, "q", 6), 6.05 + 1.55, 2.05, 2.15, 2.58)
    b.text(6.25, 4.70, 4.95, 0.85, "BACK END\nDoes not know how many they will buy", 16, True, ORANGE, "center", "middle")
    b.text(6.30, 5.60, 4.85, 0.60, "Forecasting and inventory lagged, and broke under the boom", 14, False, INK, "center", "top")


def s27(b):
    chrome(b, "05 · OUTLOOK", "Three priorities for the next stage", 27, 4, GOLD)
    items = [
        ("01", "Forecast fans, not resellers", "Combine member history, purchase limits and resale prices with AI", PINK),
        ("02", "One global back end", "One view of stock as production moves to Mexico, Cambodia and Indonesia", SKY),
        ("03", "Authenticate every product", "QR or NFC codes linked to the member account, against fakes (our proposal)", MINT),
    ]
    for (x, w), (num, title, body, c) in zip(cols(3, 0.14), items):
        panel(b.slide, x, 1.88, w, 3.85, wash(c, 0.86), c, 0.1)
        b.pic(sprite(c, "q", int(num)), x + (w - 1.45) / 2, 2.02, 1.45, 1.74)
        b.text(x + 0.1, 3.80, w - 0.2, 0.36, num, 14, True, c, "center", "middle")
        b.text(x + 0.12, 4.15, w - 0.24, 0.55, title, 15, True, INK, "center", "middle")
        b.text(x + 0.14, 4.72, w - 0.28, 0.85, body, 13, False, INK, "center", "top")
    b.text(
        CONTENT_L,
        5.90,
        CONTENT_R - CONTENT_L,
        0.65,
        "None of this works unless store and planning staff are trained to trust the data.",
        15,
        True,
        INK,
        "left",
        "middle",
    )


def s28(b):
    chrome(b, "05 · TAKEAWAY", "The one lesson to remember", 28, 4, PINK)
    b.text(
        CONTENT_L,
        1.90,
        CONTENT_R - CONTENT_L,
        1.45,
        "Knowing who your customers are is not the same as knowing how many products they will buy.",
        26,
        True,
        INK,
        "left",
        "top",
    )
    b.text(
        CONTENT_L,
        3.40,
        CONTENT_R - CONTENT_L,
        0.85,
        "For a business built on scarcity and hype, demand forecasting is the most important system of all.",
        16,
        False,
        MUTED,
    )
    panel(b.slide, CONTENT_L, 4.40, 5.35, 2.00, wash(MINT, 0.8), MINT, 0.1)
    b.text(CONTENT_L + 0.18, 4.55, 5.0, 0.70, "If the back end catches up", 16, True, MINT)
    b.text(CONTENT_L + 0.18, 5.25, 5.0, 0.90, "Pop Mart can outlast the Labubu boom", 16, False, INK)
    panel(b.slide, 6.05, 4.40, 5.30, 2.00, wash(ORANGE, 0.8), ORANGE, 0.1)
    b.text(6.23, 4.55, 4.95, 0.70, "If it does not", 16, True, ORANGE)
    b.text(6.23, 5.25, 4.95, 0.90, "Its systems keep amplifying highs and lows", 16, False, INK)


def s29(b):
    chrome(b, "OUR TEAM", "Nine voices, one case", 29, 4, GOLD)
    names = [n.strip() for n in TEAM_NAMES if n and str(n).strip()]
    photo_h = 4.70 if not names else 2.55
    panel(b.slide, CONTENT_L, 1.85, CONTENT_R - CONTENT_L, photo_h, wash(PINK, 0.78), PINK, 0.08)
    b.pic(sprite(PINK, "q", 0), CONTENT_L + 0.25, 2.15, 1.35, 1.62)
    b.pic(sprite(GOLD, "q", 1), CONTENT_R - 1.70, 2.15, 1.35, 1.62)
    b.text(CONTENT_L, 1.85 + photo_h * 0.28, CONTENT_R - CONTENT_L, 0.55, "PHOTO", 28, True, PINK, "center", "middle")
    b.text(
        CONTENT_L + 0.4,
        1.85 + photo_h * 0.55,
        CONTENT_R - CONTENT_L - 0.8,
        0.70,
        "Our team in front of the Pop Mart store",
        16,
        False,
        INK,
        "center",
        "middle",
    )
    if not names:
        return
    top = 1.85 + photo_h + 0.12
    slots = shelf_slots(len(names), CONTENT_L, CONTENT_R, top, CONTENT_B)
    for i, ((x, y, w, h, slot_w, cell), name) in enumerate(zip(slots, names)):
        b.pic(sprite(PAL[i % len(PAL)], "window", i), x, y, w, h)
        pt = fit_pt(name, True, slot_w - 0.04, 12, 8)
        b.text(cell, y + h + 0.02, slot_w, 0.30, name, pt, True, INK, "center", "middle")


def s30(b):
    footer(b.slide, 4, 30)
    badge(b.slide, SLIDE_SPEAKER.get(30, ""), GOLD)
    rrect(b.slide, 4.95, 1.45, 7.45, 4.15, (28, 12, 58), radius=0.06)
    b.pic(sprite(GOLD, "peek", 8), 0.40, 1.20, 4.35, 4.55)
    b.text(5.15, 2.05, 7.05, 1.25, "Thank you", 54, True, WHITE, "center", "middle", shadow=True)
    b.text(5.15, 3.40, 7.05, 0.90, "Questions?", 32, True, GOLD, "center", "middle")
    bar = rrect(b.slide, 0.35, 6.05, 12.55, 0.82, CREAM, radius=0.08)
    write_shape(
        bar,
        "Sources: Pop Mart HKEX filings, press and vendor reports, Laudon & Laudon (2022). Full list in our group report.",
        13,
        False,
        INK,
        "left",
        "middle",
    )


# The window mode is the sealed box with a face, used when TEAM_NAMES is set.
def render_box_window(color, kind):
    box = render_box(color, "q", kind)
    head = _head(kind, color, 400)
    # Both eyes and the smile, centered in the blind-box window.
    face = head.crop((90, 100, 310, 300)).resize((250, 250), Image.LANCZOS)
    mask = Image.new("L", (250, 250), 0)
    ImageDraw.Draw(mask).ellipse((2, 2, 248, 248), fill=255)
    box.paste(face, (225, 355), mask)
    return box


def sprite(color, mode="q", kind=0):  # noqa: F811
    key = (color, mode, kind)
    if key not in SPRITES:
        if mode == "window":
            SPRITES[key] = render_box_window(color, kind)
        else:
            SPRITES[key] = render_box(color, mode, kind)
    return SPRITES[key]


def build(path, bg_path):
    check_shelf()
    prs = Presentation()
    prs.slide_width = Emu(12192000)
    prs.slide_height = Emu(6858000)
    prs.core_properties.title = "How information systems power a global designer-toy business"
    prs.core_properties.subject = "MIS II · Tongji SEM · Pop Mart"
    prs.core_properties.category = "Group case"
    blank = prs.slide_layouts[6]
    hero = hero_cluster()
    builders = [s01, s02, s03, s04, s05, s06, s07, s08, s09, s10, s11, s12, s13, s14, s15, s16, s17, s18, s19, s20, s21, s22, s23, s24, s25, s26, s27, s28, s29, s30]
    for i, fn in enumerate(builders, start=1):
        slide = prs.slides.add_slide(blank)
        slide.shapes.add_picture(bg_path, 0, 0, prs.slide_width, prs.slide_height)
        board = Board(slide)
        if fn is s01:
            fn(board, hero)
        else:
            fn(board)
        board.flush()
        add_fade(slide)
        add_notes(slide, NOTES[i])
    prs.save(path)
    return prs


def _norm(s):
    return " ".join(s.split())


def verify(prs, original):
    if not original or not os.path.exists(original):
        print("verify skipped (original file not beside the script)")
        return
    parts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                parts.append(shape.text_frame.text)
        if slide.has_notes_slide:
            parts.append(slide.notes_slide.notes_text_frame.text)
    blob = _norm("\n".join(parts))
    missing = []
    ns = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
    root_dir = "/tmp/orig-check"
    if not os.path.isdir(root_dir):
        import zipfile

        os.makedirs(root_dir, exist_ok=True)
        with zipfile.ZipFile(original) as zf:
            zf.extractall(root_dir)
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
                if not line:
                    continue
                for piece in line.split("\n"):
                    piece = piece.strip()
                    if not piece:
                        continue
                    if _norm(piece) not in blob:
                        missing.append(piece)
    print(f"missing strings: {len(missing)}")
    for m in missing:
        print(" -", m[:160])
    if WARNINGS:
        print(f"layout warnings: {len(WARNINGS)}")
        for w in WARNINGS[:40]:
            print(" -", w)


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else "/workspace/PopMart_Mystery_Park.pptx"
    original = sys.argv[2] if len(sys.argv) > 2 else "/home/ubuntu/.cursor/projects/workspace/uploads/PopMart_Presentation_e2a2.pptx"
    bg = "/tmp/park/bg.png"
    os.makedirs("/tmp/park", exist_ok=True)
    print("painting the park...")
    make_background(bg)
    print("building slides...")
    prs = build(out, bg)
    print("saved", out, os.path.getsize(out))
    verify(prs, original)


if __name__ == "__main__":
    main()
