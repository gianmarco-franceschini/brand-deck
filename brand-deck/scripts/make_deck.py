#!/usr/bin/env python3
"""Create a .pptx with a brand's colors, fonts and logo.

Usage: make_deck.py brand.json deck.json output.pptx
Requires python-pptx and Pillow.
"""
import json
import re
import sys
from pathlib import Path

from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt
from lxml import etree

W, H = 13.333, 7.5
# Brand's recurring shape -> shape used instead of the decorative circles.
MOTIFS = {"circle": MSO_SHAPE.OVAL, "square": MSO_SHAPE.RECTANGLE,
          "rounded": MSO_SHAPE.ROUNDED_RECTANGLE, "diamond": MSO_SHAPE.DIAMOND}
# Brand role -> slot in the PowerPoint theme.
THEME_SLOTS = {"text": "dk1", "background": "lt1", "primary": "accent1",
               "secondary": "accent2", "accent": "accent3"}
THEME_COLORS = {"text": MSO_THEME_COLOR.DARK_1, "background": MSO_THEME_COLOR.LIGHT_1,
                "primary": MSO_THEME_COLOR.ACCENT_1, "secondary": MSO_THEME_COLOR.ACCENT_2,
                "accent": MSO_THEME_COLOR.ACCENT_3}
REQUIRED = {"cover": ["title"], "section": ["title"], "bullets": ["title", "bullets"],
            "columns": ["title", "columns"], "quote": ["quote"],
            "image": ["title", "image"], "closing": ["title"]}


def pixels_of(img):
    return getattr(img, "get_flattened_data", img.getdata)()


def luminance(hex_color):
    channels = [int(hex_color[i:i + 2], 16) / 255 for i in (1, 3, 5)]
    r, g, b = [c / 12.92 if c <= 0.04045 else ((c + 0.055) / 1.055) ** 2.4 for c in channels]
    return 0.2126 * r + 0.7152 * g + 0.0722 * b


def mix(a, b, share):
    """Color between a and b: share=0 is a, share=1 is b."""
    return "#" + "".join(f"{round(int(a[i:i + 2], 16) * (1 - share) + int(b[i:i + 2], 16) * share):02X}"
                         for i in (1, 3, 5))


def contrast(a, b):
    la, lb = sorted((luminance(a), luminance(b)), reverse=True)
    return (la + 0.05) / (lb + 0.05)


class Deck:
    def __init__(self, brand, base_dir):
        self.base = base_dir
        self.warnings = []
        self.colors = dict(brand.get("colors", {}))
        for key in ("primary", "background", "text"):
            if key not in self.colors:
                raise ValueError(f"brand.json: missing colors.{key}")
        for key, value in self.colors.items():
            if not re.fullmatch(r"#[0-9A-Fa-f]{6}", value):
                raise ValueError(f"brand.json: colors.{key} is not a #RRGGBB code: {value}")
        self.colors.setdefault("secondary", self.colors["primary"])
        self.colors.setdefault("accent", self.colors["secondary"])
        fonts = brand.get("fonts", {})
        self.heading = fonts.get("heading", "Arial")
        self.body = fonts.get("body", "Arial")
        if "heading" not in fonts or "body" not in fonts:
            self.warn("Fonts not fully specified: using Arial where missing.")
        self.placement = brand.get("logo_placement", "all")
        if self.placement not in ("none", "cover", "all"):
            raise ValueError("brand.json: logo_placement must be none, cover or all")
        logo = brand.get("logo") or {}
        self.logo = self.path(logo.get("file")) if self.placement != "none" else None
        self.logo_dark = self.path(logo.get("on_dark")) if self.placement != "none" else None
        if self.placement != "none" and not self.logo:
            self.warn("No logo file given: slides have no logo.")

        self.signature = brand.get("signature")
        self.numbers = bool(brand.get("page_numbers"))
        self.total = 0
        self.sections = 0
        self.graphics = brand.get("graphics", "simple")
        if self.graphics not in ("simple", "rich", "designer", "professional", "social"):
            raise ValueError("brand.json: graphics must be simple, rich, designer, professional or social")
        self.badge = brand.get("badge", "")
        self.motif = brand.get("motif", "circle")
        if self.motif not in MOTIFS:
            raise ValueError("brand.json: motif must be circle, square, rounded or diamond")
        art = brand.get("art") or {}
        unknown = set(art) - {"cover", "section", "closing"}
        if unknown:
            raise ValueError(f"brand.json: art only accepts cover, section, closing (not {', '.join(unknown)})")
        self.art = {kind: self.path(file) for kind, file in art.items() if file}
        self.photo = self.path(brand.get("photo"))
        if self.photo and self.graphics != "social":
            self.warn("photo only works with graphics social: in other styles use art.cover.")
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(W), Inches(H)
        self.apply_theme()

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    def path(self, name):
        if not name:
            return None
        path = self.base / name
        if not path.is_file():
            raise ValueError(f"File not found: {name}")
        if path.suffix.lower() not in (".png", ".jpg", ".jpeg"):
            raise ValueError(f"Unsupported format ({name}): PNG or JPG required")
        return path

    def apply_theme(self):
        """Write colors and fonts into the theme, so they stay available when editing the file."""
        part = self.prs.slide_master.part.part_related_by(RT.THEME)
        theme = parse_xml(part.blob)
        scheme = theme.find(f".//{qn('a:clrScheme')}")
        for role, slot in THEME_SLOTS.items():
            node = scheme.find(qn(f"a:{slot}"))
            for child in list(node):
                node.remove(child)
            etree.SubElement(node, qn("a:srgbClr"), val=self.colors[role][1:].upper())
        for tag, font in (("a:majorFont", self.heading), ("a:minorFont", self.body)):
            theme.find(f".//{qn(tag)}").find(qn("a:latin")).set("typeface", font)
        part._blob = etree.tostring(theme, xml_declaration=True, encoding="UTF-8", standalone=True)

    def readable_on(self, bg_role):
        """Most readable text color on the background: brand colors first."""
        bg = self.colors[bg_role]
        for role in ("text", "background", "primary"):
            if contrast(self.colors[role], bg) >= 4.5:
                return role
        fallback = max(("#FFFFFF", "#000000"), key=lambda c: contrast(c, bg))
        self.warn(f"No brand color is readable on {bg}: using {fallback} for text.")
        return fallback

    def paint(self, fmt, color):
        if color in THEME_COLORS:
            fmt.theme_color = THEME_COLORS[color]
        else:
            fmt.rgb = RGBColor.from_string(color[1:])

    def box(self, slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        radius = None
        if shape == MSO_SHAPE.OVAL:
            shape = MOTIFS[self.motif]
            radius = 0.3
        elif (shape == MSO_SHAPE.RECTANGLE and self.motif == "rounded" and min(w, h) >= 0.5
              and y > 0.05 and x + w < W - 0.05):
            shape, radius = MSO_SHAPE.ROUNDED_RECTANGLE, 0.1
        item = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
        if radius and shape == MSO_SHAPE.ROUNDED_RECTANGLE:
            item.adjustments[0] = radius
        item.fill.solid()
        self.paint(item.fill.fore_color, color)
        item.line.fill.background()
        item.shadow.inherit = False
        return item

    def text(self, frame, lines, size, color, heading=False, align=PP_ALIGN.LEFT,
             anchor=MSO_ANCHOR.TOP, bullets=False):
        frame.word_wrap = True
        frame.vertical_anchor = anchor
        frame.clear()
        for index, line in enumerate(lines):
            paragraph = frame.paragraphs[0] if index == 0 else frame.add_paragraph()
            paragraph.alignment = align
            paragraph.space_after = Pt(12 if bullets else 0)
            run = paragraph.add_run()
            run.text = f"•  {line}" if bullets else str(line)
            run.font.size = Pt(size)
            run.font.name = "+mj-lt" if heading else "+mn-lt"
            run.font.bold = heading
            self.paint(run.font.color, color)

    def textbox(self, slide, x, y, w, h, lines, size, color, **options):
        frame = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)).text_frame
        self.text(frame, lines, size, color, **options)

    def emblem(self, slide, cx, cy, radius, badge=""):
        """Concentric rings with a solid dot: decoration for opening slides."""
        for scale in (1.75, 1.4):
            r = radius * scale
            ring = slide.shapes.add_shape(MOTIFS[self.motif], Inches(cx - r), Inches(cy - r),
                                          Inches(2 * r), Inches(2 * r))
            ring.fill.background()
            self.paint(ring.line.color, "secondary")
            ring.line.width = Pt(1.25)
            ring.shadow.inherit = False
        dot = self.box(slide, cx - radius, cy - radius, 2 * radius, 2 * radius, "accent", MSO_SHAPE.OVAL)
        if badge:
            ink = max(("primary", "background", "text"),
                      key=lambda r: contrast(self.colors[r], self.colors["accent"]))
            self.text(dot.text_frame, [badge], int(radius * 40), ink, heading=True,
                      align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

    def dots(self, slide, x, y, columns=8, rows=3):
        for row in range(rows):
            for column in range(columns):
                self.box(slide, x + column * 0.34, y + row * 0.26, 0.08, 0.08, "secondary", MSO_SHAPE.OVAL)

    def panel_list(self, slide, number, items):
        """Up to 4 points: one numbered box each. More: a single box."""
        ink = self.readable_on("primary")
        if len(items) <= 4 and all(len(str(i)) <= 80 for i in items):
            mark = "accent" if contrast(self.colors["accent"], self.colors["primary"]) >= 3 else ink
            for index, item in enumerate(items):
                y = 2.15 + index * 1.08
                self.box(slide, 0.9, y, 11.5, 0.9, "primary")
                self.textbox(slide, 1.1, y, 0.9, 0.9, [f"{index + 1:02d}"], 22, mark,
                             heading=True, anchor=MSO_ANCHOR.MIDDLE)
                self.textbox(slide, 2.1, y, 10.1, 0.9, [item], 22, ink, anchor=MSO_ANCHOR.MIDDLE)
            return
        self.box(slide, 0.9, 2.1, 11.5, 4.5, "primary")
        self.box(slide, 0.9, 2.1, 0.08, 4.5, "accent")
        self.bullet_list(slide, number, items, 1.2, 2.35, 11.0, 4.0, ink)

    # --- "designer" style: pixel coordinates on a 1920x1080 canvas (144 px = 1 inch). ---
    def px_box(self, slide, x, y, w, h, color, shape=MSO_SHAPE.RECTANGLE):
        return self.box(slide, x / 144, y / 144, w / 144, h / 144, color, shape)

    def px_dot(self, slide, cx, cy, r, color):
        return self.px_box(slide, cx - r, cy - r, 2 * r, 2 * r, color, MSO_SHAPE.OVAL)

    def px_text(self, slide, x, y, w, h, content, size, color, holder=False, **options):
        if holder:
            item = slide.shapes.title
            item.left, item.top = Inches(x / 144), Inches(y / 144)
            item.width, item.height = Inches(w / 144), Inches(h / 144)
        else:
            item = slide.shapes.add_textbox(Inches(x / 144), Inches(y / 144),
                                            Inches(w / 144), Inches(h / 144))
        frame = item.text_frame
        frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = 0
        self.text(frame, str(content).split("\n"), size / 2, color, **options)

    def fit(self, text, width, size):
        """Shrink the font size until the longest word fits the width."""
        longest = max(len(word) for word in str(text).split())
        if len(text) > 45:
            size = int(size * 0.6)
        elif len(text) > 24:
            size = int(size * 0.85)
        return min(size, int(width / (0.68 * longest)))

    def designer(self, slide, kind, data):
        on = self.readable_on
        if kind == "cover":
            self.px_box(slide, 1240, 0, 680, 1080, "background")
            self.px_dot(slide, 1240, 540, 300, "accent")
            self.px_dot(slide, 1640, 190, 46, "secondary")
            if self.badge:
                self.px_text(slide, 960, 430, 560, 220, self.badge,
                             min(220, int(460 / (0.75 * len(self.badge)))), on("accent"),
                             heading=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            for row in range(4):
                for column in range(6):
                    self.px_dot(slide, 1560 + column * 48, 820 + row * 48, 6, "secondary")
            size = self.fit(data["title"], 800, 136)
            self.px_text(slide, 130, 190, 800, 500, data["title"], size, on("primary"), holder=True,
                         heading=True, anchor=MSO_ANCHOR.BOTTOM)
            self.px_box(slide, 130, 730, 180, 14, "accent")
            if data.get("subtitle"):
                self.px_text(slide, 130, 780, 760, 140, data["subtitle"], 40, on("primary"))
        elif kind == "section":
            self.sections += 1
            ink = on("accent")
            self.px_dot(slide, 1500, 620, 400, "primary")
            self.px_text(slide, 1100, 370, 800, 500, f"{self.sections:02d}", 400, on("primary"),
                         heading=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            self.px_box(slide, 130, 250, 180, 18, ink)
            self.px_text(slide, 130, 320, 900, 560, data["title"], self.fit(data["title"], 900, 128),
                         ink, holder=True, heading=True)
        elif kind == "closing":
            self.px_dot(slide, 1640, 760, 520, "background")
            self.px_dot(slide, 1640, 760, 340, "accent")
            self.px_dot(slide, 1180, 250, 40, "secondary")
            width = 1000 if self.motif == "circle" else 900
            self.px_text(slide, 130, 200, width, 300, data["title"], self.fit(data["title"], width, 230),
                         on("primary"), holder=True, heading=True, anchor=MSO_ANCHOR.BOTTOM)
            self.px_box(slide, 130, 540, 180, 14, "accent")
            parts = [t.strip() for t in str(data.get("subtitle", "")).split("·") if t.strip()]
            for index, part in enumerate(parts[:3]):
                y = 610 + index * 120
                self.px_box(slide, 130, y, 760, 92, "background",
                            MSO_SHAPE.RECTANGLE if self.motif == "square" else MSO_SHAPE.ROUNDED_RECTANGLE)
                self.px_text(slide, 170, y, 700, 92, part, min(40, int(700 / (0.6 * len(part)))),
                             on("background"), anchor=MSO_ANCHOR.MIDDLE)

    def designer_list(self, slide, number, items):
        """3 points or fewer: cards side by side. 4: horizontal path. Otherwise like "rich"."""
        on = self.readable_on
        longest = max(len(str(i)) for i in items)
        if len(items) <= 3 and longest <= 70:
            width = (1660 - 40 * (len(items) - 1)) / len(items)
            for index, item in enumerate(items):
                x = 130 + index * (width + 40)
                fill = "accent" if index == 0 else "primary"
                self.px_box(slide, x, 370, width, 540, fill)
                self.px_text(slide, x + 44, 410, width - 88, 200, f"{index + 1:02d}", 150, on(fill),
                             heading=True)
                self.px_box(slide, x + 44, 640, 90, 10, on(fill))
                self.px_text(slide, x + 44, 690, width - 88, 190, item, 46, on(fill))
        elif len(items) == 4 and longest <= 40:
            self.px_box(slide, 345, 537, 1230, 6, "secondary")
            for index, item in enumerate(items):
                cx = 345 + index * 410
                fill = "accent" if index == 0 else "primary"
                self.px_dot(slide, cx, 540, 104, "secondary")
                self.px_dot(slide, cx, 540, 90, fill)
                self.px_text(slide, cx - 90, 450, 180, 180, f"{index + 1:02d}", 64, on(fill),
                             heading=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
                self.px_text(slide, cx - 180, 700, 360, 180, item, 44, on("background"),
                             align=PP_ALIGN.CENTER)
        else:
            self.panel_list(slide, number, items)

    # --- "professional" style: light background, fixed grid, thin lines, sparing accent. ---
    def pro_palette(self):
        c = self.colors
        paper = mix(c["primary"], "#FFFFFF", 0.96)
        dark = min((c["primary"], c["background"], c["text"]), key=luminance)
        if contrast(dark, paper) < 7:
            dark = "#1A1A1A"
        c["paper"], c["dark"] = paper, dark
        label = next((m for m in (mix(c["secondary"], "#FFFFFF", k / 10) for k in range(3, 11))
                      if contrast(m, dark) >= 4.5), "#FFFFFF")
        return {"paper": paper, "dark": dark, "label": label,
                "mark": c["primary"] if contrast(c["primary"], paper) >= 3 else dark,
                "spark": c["accent"] if contrast(c["accent"], dark) >= 3 else "#FFFFFF",
                "muted": mix(dark, paper, 0.25), "line": mix(dark, paper, 0.75),
                "line_dark": mix(dark, "#FFFFFF", 0.18), "muted_dark": mix("#FFFFFF", dark, 0.35)}

    def pro_header(self, slide, title, pal):
        self.px_box(slide, 140, 120, 48, 6, pal["mark"])
        self.px_text(slide, 140, 160, 1640, 110, title, self.fit(title, 1640, 64), pal["dark"],
                     holder=True, heading=True)
        self.px_box(slide, 140, 290, 1640, 2, pal["line"])

    def pro_bullets(self, slide, number, items, pal):
        longest = max(len(str(i)) for i in items)
        if len(items) <= 3 and longest <= 70:
            width = (1640 - 61 * (len(items) - 1)) / len(items)
            for index, item in enumerate(items):
                x = 140 + index * (width + 61)
                self.px_box(slide, x, 450, width, 4, pal["mark"])
                self.px_text(slide, x, 488, 200, 60, f"{index + 1:02d}", 40, pal["mark"], heading=True)
                self.px_text(slide, x, 590, width - 20, 260, item, 44, pal["dark"])
        elif len(items) == 4 and longest <= 40:
            self.px_box(slide, 140, 559, 1640, 2, pal["line"])
            for index, item in enumerate(items):
                x = 140 + index * 420
                self.px_text(slide, x, 450, 200, 60, f"{index + 1:02d}", 40, pal["mark"], heading=True)
                self.px_dot(slide, x + 14, 560, 14, pal["mark"])
                self.px_text(slide, x, 620, 360, 200, item, 40, pal["dark"])
        else:
            if len(items) > 6 or longest > 90:
                self.warn(f"Slide {number}: too much text, split it in two.")
            step = min(120, 600 / len(items))
            for index, item in enumerate(items):
                y = 340 + index * step
                self.px_text(slide, 140, y + 24, 100, step - 24, f"{index + 1:02d}", 34, pal["mark"],
                             heading=True)
                self.px_text(slide, 260, y + 24, 1520, step - 24, item, 34, pal["dark"])
                self.px_box(slide, 140, y + step, 1640, 1, pal["line"])

    def professional(self, number, slide, kind, data):
        """Draw a slide in the professional style and return its background role."""
        pal = self.pro_palette()
        bg = "dark" if kind in ("section", "closing", "quote") else "paper"
        slide.background.fill.solid()
        self.paint(slide.background.fill.fore_color, pal[bg])
        name, _, role = (part.strip() for part in str(self.signature or "").partition("/"))

        if kind == "cover":
            self.px_box(slide, 1200, 0, 720, 1080, pal["dark"])
            for r in (300, 210, 120):
                ring = self.px_dot(slide, 1560, 540, r, pal["dark"])
                ring.fill.background()
                ring.line.fill.solid()
                self.paint(ring.line.color, "secondary")
                ring.line.width = Pt(1)
            self.px_dot(slide, 1560, 540, 18, pal["spark"])
            eyebrow = str(data.get("eyebrow") or role).upper()
            if eyebrow:
                self.px_box(slide, 140, 158, 48, 6, pal["mark"])
                self.px_text(slide, 208, 143, 900, 40, eyebrow, 26, pal["mark"], heading=True)
            self.px_text(slide, 140, 320, 960, 330, data["title"], self.fit(data["title"], 960, 110),
                         pal["dark"], holder=True, heading=True, anchor=MSO_ANCHOR.BOTTOM)
            if data.get("subtitle"):
                self.px_text(slide, 140, 690, 960, 140, data["subtitle"], 34, pal["muted"])
        elif kind == "section":
            self.sections += 1
            self.px_text(slide, 140, 360, 200, 60, f"{self.sections:02d}", 40, pal["spark"], heading=True)
            self.px_box(slide, 140, 450, 1640, 2, pal["line_dark"])
            self.px_text(slide, 140, 490, 1640, 300, data["title"], self.fit(data["title"], 1640, 92),
                         "#FFFFFF", holder=True, heading=True)
        elif kind == "closing":
            self.px_box(slide, 140, 250, 80, 6, pal["spark"])
            self.px_text(slide, 140, 300, 1600, 240, data["title"], self.fit(data["title"], 1600, 150),
                         "#FFFFFF", holder=True, heading=True)
            self.px_box(slide, 140, 640, 1640, 2, pal["line_dark"])
            parts = [t.strip() for t in str(data.get("subtitle", "")).split("·") if t.strip()][:3]
            for index, part in enumerate(parts):
                x = 140 + index * (620 if len(parts) < 3 else 560)
                width = 1000 if len(parts) < 3 else 520
                digits = sum(ch.isdigit() for ch in part)
                label = "EMAIL" if "@" in part else "PHONE" if digits >= 6 else ""
                if label == "PHONE":
                    part = re.sub(r"^(tel|phone)\b\.?:?\s*", "", part, flags=re.IGNORECASE)
                if label:
                    self.px_text(slide, x, 690, width, 34, label, 22, pal["label"], heading=True)
                self.px_text(slide, x, 735, width, 70, part, min(40, int(width / (0.6 * len(part)))),
                             "#FFFFFF")
        elif kind == "quote":
            self.px_text(slide, 140, 220, 1640, 480, f"“{data['quote']}”", 68, "#FFFFFF",
                         heading=True, anchor=MSO_ANCHOR.BOTTOM)
            self.px_box(slide, 140, 750, 80, 6, pal["spark"])
            if data.get("author"):
                self.px_text(slide, 140, 790, 1640, 60, data["author"], 34, pal["label"])
        else:
            self.pro_header(slide, data["title"], pal)
            if kind == "bullets":
                self.pro_bullets(slide, number, data["bullets"], pal)
            elif kind == "columns":
                columns = data["columns"]
                if len(columns) > 3:
                    raise ValueError(f"Slide {number}: at most 3 columns")
                width = (1640 - 61 * (len(columns) - 1)) / len(columns)
                for index, column in enumerate(columns):
                    x = 140 + index * (width + 61)
                    self.px_box(slide, x, 370, width, 4, pal["mark"])
                    if column.get("heading"):
                        self.px_text(slide, x, 405, width, 70, column["heading"], 40, pal["dark"],
                                     heading=True)
                    self.bullet_list(slide, number, column.get("bullets", []), x / 144, 500 / 144,
                                     width / 144, 420 / 144, pal["dark"])
            else:  # image
                self.picture(slide, self.path(data["image"]), 140 / 144, 340 / 144, 1640 / 144, 560 / 144)
                if data.get("caption"):
                    self.px_text(slide, 140, 920, 1640, 40, data["caption"], 28, pal["muted"])

        foot = pal["muted"] if bg == "paper" else pal["muted_dark"]
        if name:
            self.px_text(slide, 140, 990, 800, 34, name, 22, foot)
        if self.numbers:
            self.px_text(slide, 1566, 990, 214, 34, f"{number:02d} / {self.total:02d}", 22,
                         "#FFFFFF" if kind == "cover" else foot, align=PP_ALIGN.RIGHT)
        return bg

    def px_picture(self, slide, file, x, y, w, h):
        with Image.open(file) as img:
            ratio = img.width / img.height
        picture = slide.shapes.add_picture(str(file), Inches(x / 144), Inches(y / 144),
                                           Inches(w / 144), Inches(h / 144))
        if ratio > w / h:
            picture.crop_left = picture.crop_right = (1 - (w / h) / ratio) / 2
        else:
            picture.crop_top = picture.crop_bottom = (1 - ratio / (w / h)) / 2

    # --- "social" style: echoes the brand's posts (label, number, signature, photo, dots). ---
    def social(self, number, slide, kind, data):
        bg = "background"
        slide.background.fill.solid()
        self.paint(slide.background.fill.fore_color, bg)
        ink = self.readable_on(bg)
        base = self.colors[bg]
        flat = self.colors[ink] if ink in self.colors else ink
        muted = mix(flat, base, 0.13)
        accent = "accent" if contrast(self.colors["accent"], base) >= 3 else ink
        on_panel, on_accent = self.readable_on("primary"), self.readable_on("accent")
        mark = "accent" if contrast(self.colors["accent"], self.colors["primary"]) >= 3 else on_panel

        role = str(self.signature or "").partition("/")[2].strip()
        eyebrow = str(data.get("eyebrow") or role).upper()
        if eyebrow:
            self.px_box(slide, 130, 76, 12, 36, accent)
            self.px_text(slide, 157, 77, 900, 36, eyebrow, 26, accent, heading=True)
        if self.numbers:
            self.px_text(slide, 1576, 77, 214, 36, f"{number:02d} / {self.total:02d}", 26, ink,
                         heading=True, align=PP_ALIGN.RIGHT)
        self.px_box(slide, 130, 978, 1660, 2, "secondary")
        if self.signature:
            self.px_text(slide, 130, 1001, 1100, 34, str(self.signature).upper(), 22, muted, heading=True)

        def rule(y):
            self.px_box(slide, 130, y, 117, 7, accent)

        def rings(cy, badge=""):
            self.emblem(slide, 1520 / 144, cy / 144, 112 / 144, badge)

        def title(y, w, h, size, **options):
            self.px_text(slide, 130, y, w, h, data.get("title", ""), self.fit(data["title"], w, size), ink,
                         holder=True, heading=True, **options)

        parts = [t.strip() for t in str(data.get("subtitle", "")).split("·") if t.strip()]
        if kind == "cover":
            rule(230)
            title(270, 1000, 320, 122)
            first, dot, rest = str(data.get("subtitle", "")).partition(". ")
            if first:
                self.px_text(slide, 130, 620, 960, 90, first + dot.strip(), self.fit(first, 960, 62), accent,
                             heading=True)
            if rest:
                self.px_text(slide, 130, 730, 960, 120, rest, 38, muted)
            if self.photo:
                self.px_picture(slide, self.photo, 1190, 250, 600, 600)
            else:
                rings(540, self.badge)
        elif kind == "section":
            self.sections += 1
            rule(300)
            title(340, 1000, 320, 112)
            for row in range(3):
                for column in range(8):
                    self.px_dot(slide, 137 + column * 62, 750 + row * 56, 8,
                                mix(self.colors["secondary"], base, 0.35))
            rings(540, self.badge)
        elif kind == "closing":
            rule(230)
            title(270, 1000, 220, 160)
            self.px_box(slide, 130, 540, 420, 62, "accent")
            self.px_text(slide, 130, 540, 420, 62, str(data.get("cta", "Get in touch")).upper(), 28, on_accent,
                         heading=True, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            for index, part in enumerate(parts[:3]):
                self.px_text(slide, 130, 650 + index * 75, 1100, 60, part, 46, muted)
            rings(500)
            self.px_box(slide, 130, 878, 500, 7, accent)
            self.px_box(slide, 630, 878, 1160, 7, "secondary")
        elif kind == "quote":
            self.px_text(slide, 130, 230, 1660, 500, f"“{data['quote']}”", 68, ink, heading=True,
                         anchor=MSO_ANCHOR.BOTTOM)
            rule(770)
            if data.get("author"):
                self.px_text(slide, 130, 810, 1660, 60, data["author"], 34, accent)
        else:
            title(190, 1660, 140, 96)
            items = data.get("bullets", [])
            if kind == "bullets" and len(items) == 4 and max(len(str(i)) for i in items) <= 70:
                for index, item in enumerate(items):
                    y = 360 + index * 148
                    self.px_box(slide, 130, y, 1660, 126, "primary")
                    self.px_text(slide, 175, y, 110, 126, f"{index + 1:02d}", 42, mark, heading=True,
                                 anchor=MSO_ANCHOR.MIDDLE)
                    self.px_text(slide, 300, y, 1440, 126, item, 42, on_panel, anchor=MSO_ANCHOR.MIDDLE)
            elif kind == "bullets":
                if len(items) > 6 or sum(len(str(i)) for i in items) > 330:
                    self.warn(f"Slide {number}: too much text, split it in two.")
                self.px_box(slide, 130, 410, 1660, 440, "primary")
                self.px_box(slide, 130, 410, 10, 440, accent)
                step = 400 / max(len(items), 3)
                for index, item in enumerate(items):
                    self.px_text(slide, 200, 430 + index * step, 1520, step, item,
                                 48 if len(items) <= 3 else 34, on_panel, anchor=MSO_ANCHOR.MIDDLE)
            elif kind == "columns":
                columns = data["columns"]
                if len(columns) > 3:
                    raise ValueError(f"Slide {number}: at most 3 columns")
                width = (1660 - 40 * (len(columns) - 1)) / len(columns)
                for index, column in enumerate(columns):
                    x = 130 + index * (width + 40)
                    self.px_box(slide, x, 370, width, 540, "primary")
                    self.px_box(slide, x, 370, width, 8, accent)
                    if column.get("heading"):
                        self.px_text(slide, x + 36, 410, width - 72, 70, column["heading"], 40, on_panel,
                                     heading=True)
                    self.bullet_list(slide, number, column.get("bullets", []), (x + 24) / 144, 510 / 144,
                                     (width - 48) / 144, 380 / 144, on_panel)
            else:  # image
                self.picture(slide, self.path(data["image"]), 130 / 144, 360 / 144, 1660 / 144, 540 / 144)
                if data.get("caption"):
                    self.px_text(slide, 130, 920, 1660, 40, data["caption"], 28, muted)
        return bg

    def art_slide(self, slide, kind, data):
        """Opening slide with a brand graphic on the right and text on the left."""
        professional = self.graphics == "professional"
        if professional:
            pal = self.pro_palette()
            bg = "paper" if kind == "cover" else "dark"
            ink = pal["dark"] if bg == "paper" else "#FFFFFF"
            sub = pal["muted"] if bg == "paper" else pal["label"]
            mark = pal["mark"] if bg == "paper" else pal["spark"]
        else:
            bg = "primary"
            ink = sub = self.readable_on(bg)
            mark = "accent"
        slide.background.fill.solid()
        self.paint(slide.background.fill.fore_color, self.colors[bg] if professional else bg)

        # Fill the frame by cropping the edges: the graphic is not stretched or recolored.
        self.px_picture(slide, self.art[kind], 1200, 0, 720, 1080)

        if kind == "section":
            self.sections += 1
        self.px_text(slide, 140, 220, 960, 470, data["title"], self.fit(data["title"], 960, 110), ink,
                     holder=True, heading=True, anchor=MSO_ANCHOR.BOTTOM)
        self.px_box(slide, 140, 730, 120, 10, mark)
        parts = [t.strip() for t in str(data.get("subtitle", "")).split("·") if t.strip()]
        if parts:
            self.px_text(slide, 140, 780, 960, 190, "\n".join(parts), 34, sub)
        if professional:
            name = str(self.signature or "").partition("/")[0].strip()
            if name:
                self.px_text(slide, 140, 990, 800, 34, name, 22, sub)
        return bg

    def title(self, slide, content, x, y, w, h, size, color, anchor=MSO_ANCHOR.TOP):
        holder = slide.shapes.title
        holder.left, holder.top = Inches(x), Inches(y)
        holder.width, holder.height = Inches(w), Inches(h)
        if len(content) > 70:
            self.warn(f"Long title, check it does not wrap too many times: \"{content[:50]}…\"")
            size = int(size * 0.75)
        self.text(holder.text_frame, [content], size, color, heading=True, anchor=anchor)

    def add_logo(self, slide, bg_role, x, y, max_w, max_h):
        if not self.logo:
            return
        dark_bg = luminance(self.colors[bg_role]) < 0.4
        file = self.logo_dark if dark_bg and self.logo_dark else self.logo
        with Image.open(file) as img:
            ratio = img.width / img.height
            sample = img.convert("RGBA")
            sample.thumbnail((100, 100))
            visible = [p for p in pixels_of(sample) if p[3] > 128]
        width, height = (max_w, max_w / ratio) if max_w / max_h < ratio else (max_h * ratio, max_h)
        x += max_w - width  # right-aligned
        if visible:
            mean = "#%02X%02X%02X" % tuple(sum(p[i] for p in visible) // len(visible)
                                            for i in range(3))
            if contrast(mean, self.colors[bg_role]) < 2:
                self.warn(f"Logo {file.name} is hard to read on {self.colors[bg_role]}: "
                          "added a plate behind it. A version suited to the background is better.")
                plate = max(("#FFFFFF", "#000000"), key=lambda c: contrast(mean, c))
                self.box(slide, x - 0.12, y - 0.12, width + 0.24, height + 0.24, plate,
                         MSO_SHAPE.ROUNDED_RECTANGLE)
        slide.shapes.add_picture(str(file), Inches(x), Inches(y), Inches(width), Inches(height))

    def add(self, number, data):
        kind = data.get("type")
        if kind not in REQUIRED:
            raise ValueError(f"Slide {number}: unknown type '{kind}'")
        for field in REQUIRED[kind]:
            if not data.get(field):
                raise ValueError(f"Slide {number} ({kind}): missing '{field}'")
        layout = self.prs.slide_layouts[6 if kind == "quote" else 5]  # blank / title only
        slide = self.prs.slides.add_slide(layout)
        arted = kind in self.art
        if arted:
            bg = self.art_slide(slide, kind, data)
        elif self.graphics == "professional":
            bg = self.professional(number, slide, kind, data)
        elif self.graphics == "social":
            bg = self.social(number, slide, kind, data)
        else:
            bg = self.standard(slide, number, kind, data)
        ink = self.readable_on(bg) if self.graphics != "professional" else None
        if self.placement == "all" or (self.placement == "cover" and kind == "cover"):
            if arted:
                self.add_logo(slide, bg, *((0.9, 0.6, 2.4, 0.9) if kind == "cover" else (6.2, 6.65, 1.7, 0.55)))
            elif self.graphics == "social":
                self.add_logo(slide, bg, 10.6, 0.85, 1.9, 0.7)
            elif kind == "cover":
                self.add_logo(slide, bg, 9.4, 0.6, 3.2, 1.2)
            else:
                self.add_logo(slide, bg, 11.0, 6.65, 1.7, 0.55)
        if self.graphics not in ("professional", "social") and self.signature:
            self.textbox(slide, 0.8, 6.88, 8.5, 0.4, [self.signature], 12, ink)
        if self.graphics not in ("professional", "social") and self.numbers and not arted:
            self.textbox(slide, 11.0, 0.15, 1.9, 0.4, [f"{number:02d} / {self.total:02d}"], 12, ink,
                         align=PP_ALIGN.RIGHT)
        if data.get("notes"):
            slide.notes_slide.notes_text_frame.text = data["notes"]

    def standard(self, slide, number, kind, data):
        """simple, rich and designer styles: return the background role."""
        strong = kind in ("cover", "section", "closing", "quote")
        bg = "primary" if strong else "background"
        designed = self.graphics == "designer" and kind in ("cover", "section", "closing")
        if designed and kind == "section":
            bg = "accent"
        fill = slide.background.fill
        fill.solid()
        self.paint(fill.fore_color, bg)
        ink = self.readable_on(bg)

        if designed:
            self.designer(slide, kind, data)
        elif kind in ("cover", "closing"):
            rich = self.graphics == "rich"
            self.title(slide, data["title"], 0.9, 1.7, 8.6 if rich else 11.5, 2.3, 48, ink,
                       MSO_ANCHOR.BOTTOM)
            if rich:
                self.emblem(slide, 11.0, 4.0, 0.85, self.badge)
                self.dots(slide, 1.0, 6.0)
            self.box(slide, 1.0, 4.3, 1.6, 0.1, "accent")
            if data.get("subtitle"):
                self.textbox(slide, 0.9, 4.65, 8.6 if rich else 11.5, 1.2, [data["subtitle"]], 22, ink)
        elif kind == "section":
            self.box(slide, 0, 0, 0.35, H, "accent")
            if self.graphics == "rich":
                self.emblem(slide, 11.4, 5.0, 0.55)
                self.dots(slide, 1.2, 5.9)
            self.title(slide, data["title"], 1.1, 2.3, 11, 2.6, 40, ink, MSO_ANCHOR.MIDDLE)
        elif kind == "quote":
            self.textbox(slide, 1.4, 1.3, 10.5, 3.9, [f"“{data['quote']}”"], 34, ink,
                         heading=True, anchor=MSO_ANCHOR.BOTTOM)
            self.box(slide, 1.5, 5.45, 1.2, 0.08, "accent")
            if data.get("author"):
                self.textbox(slide, 1.4, 5.7, 10.5, 0.6, [data["author"]], 18, ink)
        else:
            heading_color = "primary" if contrast(self.colors["primary"], self.colors[bg]) >= 3 else ink
            self.title(slide, data["title"], 0.8, 0.55, 11.7, 1.1, 32, heading_color)
            self.box(slide, 0.9, 1.7, 1.2, 0.08, "accent")
            if kind == "bullets":
                if self.graphics == "designer":
                    self.designer_list(slide, number, data["bullets"])
                elif self.graphics == "rich":
                    self.panel_list(slide, number, data["bullets"])
                else:
                    self.bullet_list(slide, number, data["bullets"], 0.8, 2.15, 11.3, 4.2)
            elif kind == "columns":
                columns = data["columns"]
                if len(columns) > 3:
                    raise ValueError(f"Slide {number}: at most 3 columns")
                width = (11.7 - 0.4 * (len(columns) - 1)) / len(columns)
                for index, column in enumerate(columns):
                    x = 0.8 + index * (width + 0.4)
                    rich = self.graphics != "simple"
                    ink_column = self.readable_on("primary") if rich else ink
                    if rich:
                        self.box(slide, x, 2.05, width, 4.5, "primary")
                        self.box(slide, x, 2.05, width, 0.08, "accent")
                    if column.get("heading"):
                        self.textbox(slide, x, 2.25 if rich else 2.1, width, 0.6, [column["heading"]], 22,
                                     ink_column, heading=True)
                    self.bullet_list(slide, number, column.get("bullets", []), x, 3.0 if rich else 2.85, width, 3.4,
                                     ink_column)
            else:  # image
                self.picture(slide, self.path(data["image"]), 0.9, 2.05, 11.5, 4.1)
                if data.get("caption"):
                    self.textbox(slide, 0.8, 6.3, 9, 0.5, [data["caption"]], 14, ink)

        return bg

    def bullet_list(self, slide, number, items, x, y, w, h, color=None):
        if not items:
            return
        length = sum(len(str(i)) for i in items)
        room = w * h * 11  # characters that fit comfortably in this space
        if len(items) > 6 or length > room:
            self.warn(f"Slide {number}: too much text, split it in two.")
        size = 24 if len(items) <= 5 and length <= room * 0.5 else 18
        self.textbox(slide, x, y, w, h, items, size, color or self.readable_on("background"),
                     bullets=True)

    def picture(self, slide, file, x, y, max_w, max_h):
        with Image.open(file) as img:
            ratio = img.width / img.height
        width, height = (max_w, max_w / ratio) if max_w / max_h < ratio else (max_h * ratio, max_h)
        slide.shapes.add_picture(str(file), Inches(x + (max_w - width) / 2),
                                 Inches(y + (max_h - height) / 2), Inches(width), Inches(height))


def build(brand_file, deck_file, output):
    brand_file, deck_file = Path(brand_file), Path(deck_file)
    brand = json.loads(brand_file.read_text(encoding="utf-8"))
    content = json.loads(deck_file.read_text(encoding="utf-8"))
    deck = Deck(brand, brand_file.resolve().parent)
    slides = content.get("slides") or []
    if not slides:
        raise ValueError("deck.json: no slides")
    deck.total = len(slides)
    for number, data in enumerate(slides, 1):
        # Slide images are relative to deck.json.
        deck.base = deck_file.resolve().parent
        deck.add(number, data)
    deck.prs.save(output)
    return len(slides), deck.warnings


if __name__ == "__main__":
    if len(sys.argv) != 4:
        sys.exit("Usage: make_deck.py brand.json deck.json output.pptx")
    try:
        count, warnings = build(*sys.argv[1:])
    except (ValueError, OSError) as error:
        sys.exit(f"Error: {error}")
    print(f"Created {sys.argv[3]} ({count} slides)")
    for warning in warnings:
        print(f"Warning: {warning}")
