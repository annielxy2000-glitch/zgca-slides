#!/usr/bin/env python3
"""
zgca_kit.py — Reusable python-pptx component library for ZGCA Slides (Blue Academic 2.0).

Features:
- Standard 16:9 widescreen canvas (13.333" x 7.5")
- Blue-anchored academic & executive color palette (C)
- Cross-platform CJK font auto-detection with explicit OOXML <a:ea> / <a:cs> injection
- Signature hexagon cover, section divider, and content slide header
- Flagship components: deep blue banner, soft blue sub-banner, cards, capsule-header cards,
  5/6-node blue cycle loop, big stat callouts, deep navy takeaway bar, academic Source footer,
  and inline SVG-to-transparent-PNG icon helper (via PyMuPDF/fitz).
"""

from __future__ import annotations

import math
import os
import subprocess
import tempfile
from typing import Iterable, Optional

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


class C:
    """ZGCA Slides 2.0 Blue-Anchored Palette."""

    # Primary Blue Spine
    BLUE = "#0134AA"         # Academic primary blue (titles, hex motif, key stats)
    BLUE_DARK = "#0B3AA6"    # Deep royal blue (banners, capsule headers, loop nodes)
    BLUE_COVER = "#0E1E6B"   # Deep cover background
    CYAN_HEX = "#45D1FF"     # Cover hexagon accent
    BLUE_SOFT = "#EDF2FC"    # Soft blue glow (sub-banners, stat band)
    BLUE_BG = "#F4F6FA"      # Light cool card fill
    BLUE_RING = "#D4DDF0"    # Cycle loop ring track
    NAVY = "#13233A"         # Bottom takeaway bar (Deep Navy)
    BORDER = "#D6E0F2"       # Crisp card hairline border

    # Neutrals
    WHITE = "#FFFFFF"
    INK = "#1A1A1A"          # Primary body text
    GRAY = "#3F3F3F"         # Secondary text, lines, outline icons
    MUTED = "#7F7F7F"        # Source footnotes, captions
    LINE = "#E5E7EB"         # Subtle table / divider lines

    # Restrained Semantic Accents (only for multi-track comparison / bottlenecks)
    ORANGE = "#B04C17"
    ORANGE_BG = "#FDF3EE"
    GREEN = "#5B8A3C"
    GREEN_BG = "#F1F7ED"
    RED = "#C0262D"
    RED_BG = "#FEF2F2"


def rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def detect_cjk_font() -> str:
    """Pick the cleanest installed CJK sans-serif font for LibreOffice/PowerPoint."""
    candidates = [
        "Microsoft YaHei",
        "Hiragino Sans GB",
        "PingFang SC",
        "Noto Sans CJK SC",
        "Source Han Sans SC",
        "Heiti SC",
    ]
    try:
        out = subprocess.check_output(
            ["fc-list", ":lang=zh", "family"],
            stderr=subprocess.DEVNULL,
            text=True,
            timeout=3,
        )
        installed = {f.strip() for line in out.splitlines() for f in line.split(",")}
        for font in candidates:
            if font in installed:
                return font
    except Exception:
        pass
    return "Microsoft YaHei"


def set_run_font(
    run,
    font_name: str,
    size_pt: float = 13.0,
    bold: bool = False,
    color_hex: str = C.INK,
    italic: bool = False,
    underline: bool = False,
) -> None:
    """Apply typography with explicit <a:ea> & <a:cs> so CJK renders cleanly everywhere."""
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.italic = italic
    run.font.underline = underline
    run.font.color.rgb = rgb(color_hex)

    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = OxmlElement(tag)
            rPr.append(el)
        el.set("typeface", font_name)


def clear_shadow(shape) -> None:
    """Remove default PowerPoint shape shadow (both effectLst and style effectRef)."""
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    spPr = shape._element.spPr
    effectLst = spPr.find(qn("a:effectLst"))
    if effectLst is not None:
        spPr.remove(effectLst)
    spPr.append(
        parse_xml(
            '<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'
        )
    )
    style = shape._element.find(qn("p:style"))
    if style is not None:
        effectRef = style.find(qn("a:effectRef"))
        if effectRef is not None:
            effectRef.set("idx", "0")


def set_corner_radius(shape, radius: float = 0.08) -> None:
    try:
        shape.adjustments[0] = radius
    except Exception:
        pass


def set_dashed_border(shape, dash_type: str = "dash") -> None:
    ln = shape._element.spPr.find(qn("a:ln"))
    if ln is None:
        return
    prstDash = ln.find(qn("a:prstDash"))
    if prstDash is None:
        prstDash = OxmlElement("a:prstDash")
        ln.append(prstDash)
    prstDash.set("val", dash_type)


def _align_enum(align: str):
    return {
        "left": PP_ALIGN.LEFT,
        "center": PP_ALIGN.CENTER,
        "right": PP_ALIGN.RIGHT,
    }.get(align, PP_ALIGN.LEFT)


def _valign_enum(valign: str):
    return {
        "top": MSO_ANCHOR.TOP,
        "middle": MSO_ANCHOR.MIDDLE,
        "bottom": MSO_ANCHOR.BOTTOM,
    }.get(valign, MSO_ANCHOR.TOP)


class ZgcaDeck:
    """Builder for ZGCA Slides 2.0 (16:9 Blue Academic & Executive Deck)."""

    SLIDE_W = 13.333
    SLIDE_H = 7.5

    def __init__(self, font_name: Optional[str] = None):
        self.prs = Presentation()
        self.prs.slide_width = Inches(self.SLIDE_W)
        self.prs.slide_height = Inches(self.SLIDE_H)
        self.blank_layout = self.prs.slide_layouts[6]
        self.font = font_name or detect_cjk_font()

    def _new_slide(self, bg_hex: str = C.WHITE):
        slide = self.prs.slides.add_slide(self.blank_layout)
        bg = slide.background
        fill = bg.fill
        fill.solid()
        fill.fore_color.rgb = rgb(bg_hex)
        return slide

    # ------------------------------------------------------------------
    # Master Slide Types
    # ------------------------------------------------------------------
    def add_cover_slide(
        self,
        title: str,
        subtitle: str = "",
        speaker: str = "",
        bg_hex: str = C.BLUE_COVER,
    ):
        """Deep blue cover with 6 symmetric cyan hexagons & centered white title."""
        slide = self._new_slide(bg_hex)

        # 6 symmetric hexagons around center
        cx, cy = self.SLIDE_W / 2, self.SLIDE_H / 2
        rx, ry = 3.85, 2.95
        hex_size = 0.28
        for i in range(6):
            angle = math.radians(-90 + i * 60)
            hx = cx + rx * math.cos(angle) - hex_size / 2
            hy = cy + ry * math.sin(angle) - hex_size / 2
            hx_shape = slide.shapes.add_shape(
                MSO_SHAPE.HEXAGON, Inches(hx), Inches(hy), Inches(hex_size), Inches(hex_size)
            )
            hx_shape.fill.solid()
            hx_shape.fill.fore_color.rgb = rgb(C.CYAN_HEX)
            hx_shape.line.fill.background()
            hx_shape.rotation = 90
            clear_shadow(hx_shape)

        # Main Title
        self.add_rich_text(
            slide,
            1.2,
            2.95,
            self.SLIDE_W - 2.4,
            1.2,
            [{"align": "center", "runs": [{"text": title, "size": 40, "bold": True, "color": C.WHITE}]}],
            valign="middle",
        )

        if subtitle:
            self.add_rich_text(
                slide,
                1.5,
                4.15,
                self.SLIDE_W - 3.0,
                0.6,
                [{"align": "center", "runs": [{"text": subtitle, "size": 18, "color": C.BLUE_SOFT}]}],
                valign="middle",
            )

        if speaker:
            self.add_rich_text(
                slide,
                1.5,
                5.45,
                self.SLIDE_W - 3.0,
                0.5,
                [{"align": "center", "runs": [{"text": speaker, "size": 15, "color": C.BLUE_RING}]}],
                valign="middle",
            )
        return slide

    def add_section_slide(self, title: str, tag: str = ""):
        """Minimalist white section divider with blue title, hexagon, and horizontal rule."""
        slide = self._new_slide(C.WHITE)

        if tag:
            self.add_rich_text(
                slide,
                0.65,
                2.55,
                6.0,
                0.4,
                [{"runs": [{"text": tag, "size": 15, "bold": True, "color": C.MUTED}]}],
            )

        self.add_rich_text(
            slide,
            0.65,
            3.0,
            9.5,
            0.9,
            [{"runs": [{"text": title, "size": 38, "bold": True, "color": C.BLUE}]}],
            valign="middle",
        )

        hx = slide.shapes.add_shape(
            MSO_SHAPE.HEXAGON, Inches(7.5), Inches(3.34), Inches(0.24), Inches(0.24)
        )
        hx.fill.solid()
        hx.fill.fore_color.rgb = rgb(C.BLUE)
        hx.line.fill.background()
        hx.rotation = 90
        clear_shadow(hx)

        rule = slide.shapes.add_shape(
            MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(4.02), Inches(self.SLIDE_W - 1.3), Inches(0.03)
        )
        rule.fill.solid()
        rule.fill.fore_color.rgb = rgb(C.BLUE)
        rule.line.fill.background()
        clear_shadow(rule)
        return slide

    def add_content_slide(self, title: str):
        """Standard white content slide with signature top-left blue hexagon + bold blue title."""
        slide = self._new_slide(C.WHITE)

        hx = slide.shapes.add_shape(
            MSO_SHAPE.HEXAGON, Inches(0.55), Inches(0.39), Inches(0.22), Inches(0.22)
        )
        hx.fill.solid()
        hx.fill.fore_color.rgb = rgb(C.BLUE)
        hx.line.fill.background()
        hx.rotation = 90
        clear_shadow(hx)

        self.add_rich_text(
            slide,
            0.86,
            0.28,
            self.SLIDE_W - 1.4,
            0.46,
            [{"runs": [{"text": title, "size": 23, "bold": True, "color": C.BLUE}]}],
            valign="middle",
        )
        return slide

    # ------------------------------------------------------------------
    # Flagship Visual Components
    # ------------------------------------------------------------------
    def add_banner(
        self,
        slide,
        text: str,
        x: float = 0.55,
        y: float = 0.92,
        w: float = 12.233,
        h: float = 0.48,
        fill: str = C.BLUE_DARK,
        text_color: str = C.WHITE,
        size: float = 16.0,
        radius: float = 0.14,
    ):
        """Deep blue rounded judgment banner."""
        box = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
        )
        box.fill.solid()
        box.fill.fore_color.rgb = rgb(fill)
        box.line.fill.background()
        set_corner_radius(box, radius)
        clear_shadow(box)

        tf = box.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf.margin_left = Inches(0.15)
        tf.margin_right = Inches(0.15)
        tf.margin_top = Inches(0.03)
        tf.margin_bottom = Inches(0.03)
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = text
        set_run_font(r, self.font, size_pt=size, bold=True, color_hex=text_color)
        return box

    def add_soft_banner(
        self,
        slide,
        text: str,
        x: float,
        y: float,
        w: float,
        h: float = 0.38,
        size: float = 14.0,
    ):
        """Soft blue glow secondary header bar."""
        return self.add_banner(
            slide,
            text,
            x=x,
            y=y,
            w=w,
            h=h,
            fill=C.BLUE_SOFT,
            text_color=C.BLUE,
            size=size,
            radius=0.06,
        )

    def add_takeaway_bar(
        self,
        slide,
        text: str,
        y: float = 6.42,
        h: float = 0.60,
        size: float = 16.5,
    ):
        """Signature Deep Navy (#13233A) full-width bottom takeaway bar."""
        return self.add_banner(
            slide,
            text,
            x=0.55,
            y=y,
            w=self.SLIDE_W - 1.1,
            h=h,
            fill=C.NAVY,
            text_color=C.WHITE,
            size=size,
            radius=0.14,
        )

    def add_card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        fill: str = C.BLUE_BG,
        border: Optional[str] = C.BORDER,
        border_pt: float = 0.85,
        radius: float = 0.05,
        dashed: bool = False,
    ):
        """Clean flat rounded card container."""
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h)
        )
        card.fill.solid()
        card.fill.fore_color.rgb = rgb(fill)
        if border:
            card.line.color.rgb = rgb(border)
            card.line.width = Pt(border_pt)
            if dashed:
                set_dashed_border(card, "dash")
        else:
            card.line.fill.background()
        set_corner_radius(card, radius)
        clear_shadow(card)
        return card

    def add_header_card(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        header_text: str,
        header_color: str = C.BLUE_DARK,
        header_w: Optional[float] = None,
        header_h: float = 0.36,
        body_fill: str = C.WHITE,
        border: str = C.BORDER,
    ):
        """Card with a crisp top capsule header (P45/P46 benchmark)."""
        card = self.add_card(slide, x, y + header_h * 0.45, w, h - header_h * 0.45, fill=body_fill, border=border)
        hw = header_w if header_w is not None else min(w * 0.46, 2.5)
        self.add_banner(
            slide,
            header_text,
            x=x + 0.14,
            y=y,
            w=hw,
            h=header_h,
            fill=header_color,
            text_color=C.WHITE,
            size=13.5,
            radius=0.18,
        )
        return card

    def add_rich_text(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        paragraphs: Iterable[dict],
        valign: str = "top",
        line_spacing: float = 1.22,
        margin: float = 0.04,
    ):
        """
        Add a multi-paragraph rich text box with inline bold/color runs.
        paragraphs = [
          {"align": "left", "space_after": 4, "runs": [
              {"text": "关键词", "size": 13, "bold": True, "color": C.BLUE},
              {"text": "：正文说明", "size": 13, "color": C.INK}
          ]}
        ]
        """
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = _valign_enum(valign)
        tf.margin_left = Inches(margin)
        tf.margin_right = Inches(margin)
        tf.margin_top = Inches(margin)
        tf.margin_bottom = Inches(margin)

        for idx, pspec in enumerate(paragraphs):
            p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
            p.alignment = _align_enum(pspec.get("align", "left"))
            p.line_spacing = pspec.get("line_spacing", line_spacing)
            if "space_after" in pspec:
                p.space_after = Pt(pspec["space_after"])
            if "space_before" in pspec:
                p.space_before = Pt(pspec["space_before"])
            for rspec in pspec.get("runs", []):
                r = p.add_run()
                r.text = rspec["text"]
                set_run_font(
                    r,
                    font_name=rspec.get("font", self.font),
                    size_pt=rspec.get("size", 13.0),
                    bold=rspec.get("bold", False),
                    color_hex=rspec.get("color", C.INK),
                    italic=rspec.get("italic", False),
                    underline=rspec.get("underline", False),
                )
        return tb

    def add_big_stat(
        self,
        slide,
        x: float,
        y: float,
        w: float,
        h: float,
        number: str,
        label: str,
        color: str = C.BLUE,
        num_size: float = 42.0,
        label_size: float = 13.0,
    ):
        """Big blue statistic callout + concise caption below."""
        self.add_rich_text(
            slide,
            x,
            y,
            w,
            h,
            [
                {"align": "center", "space_after": 4, "runs": [{"text": number, "size": num_size, "bold": True, "color": color}]},
                {"align": "center", "runs": [{"text": label, "size": label_size, "bold": True, "color": C.INK}]},
            ],
            valign="middle",
            line_spacing=1.08,
        )

    def add_source_footer(self, slide, text: str, y: float = 7.04):
        """Academic bottom-left Source citation."""
        self.add_rich_text(
            slide,
            0.55,
            y,
            self.SLIDE_W - 1.1,
            0.36,
            [{"runs": [{"text": text, "size": 9.0, "color": C.MUTED}]}],
            valign="bottom",
            margin=0.0,
        )

    def add_cycle_diagram(
        self,
        slide,
        cx: float,
        cy: float,
        radius: float,
        labels: list[str],
        center_text: str = "",
        node_w: float = 1.68,
        node_h: float = 0.62,
        node_color: str = C.BLUE_DARK,
    ):
        """5 or 6 node clockwise blue cycle loop (P24 / P47 benchmark)."""
        # Outer ring track
        ring = slide.shapes.add_shape(
            MSO_SHAPE.DONUT,
            Inches(cx - radius),
            Inches(cy - radius),
            Inches(radius * 2),
            Inches(radius * 2),
        )
        ring.fill.solid()
        ring.fill.fore_color.rgb = rgb(C.BLUE_RING)
        ring.line.fill.background()
        try:
            ring.adjustments[0] = 0.08
        except Exception:
            pass
        clear_shadow(ring)

        # Nodes around circle (starting at 12 o'clock, clockwise)
        n = len(labels)
        for i, label in enumerate(labels):
            angle = math.radians(-90 + i * (360.0 / n))
            nx = cx + radius * math.cos(angle) - node_w / 2
            ny = cy + radius * math.sin(angle) - node_h / 2
            self.add_banner(
                slide,
                label,
                x=nx,
                y=ny,
                w=node_w,
                h=node_h,
                fill=node_color,
                text_color=C.WHITE,
                size=15.0,
                radius=0.16,
            )

        if center_text:
            self.add_rich_text(
                slide,
                cx - radius * 0.72,
                cy - 0.55,
                radius * 1.44,
                1.1,
                [{"align": "center", "runs": [{"text": center_text, "size": 12.5, "bold": True, "color": C.GRAY}]}],
                valign="middle",
            )

    def add_svg_icon(self, slide, svg_str: str, x: float, y: float, w: float, h: float, px: int = 360):
        """Render an inline SVG to transparent high-DPI PNG via PyMuPDF (fitz) and place on slide."""
        import fitz  # PyMuPDF

        with tempfile.TemporaryDirectory() as td:
            svg_path = os.path.join(td, "icon.svg")
            png_path = os.path.join(td, "icon.png")
            with open(svg_path, "w", encoding="utf-8") as f:
                f.write(svg_str)
            doc = fitz.open(svg_path)
            pdf_bytes = doc.convert_to_pdf()
            pdf = fitz.open("pdf", pdf_bytes)
            page = pdf[0]
            scale = px / max(page.rect.width, 1.0)
            pix = page.get_pixmap(matrix=fitz.Matrix(scale, scale), alpha=True)
            pix.save(png_path)
            return slide.shapes.add_picture(png_path, Inches(x), Inches(y), Inches(w), Inches(h))

    def save(self, path: str) -> str:
        out_dir = os.path.dirname(os.path.abspath(path))
        if out_dir:
            os.makedirs(out_dir, exist_ok=True)
        self.prs.save(path)
        return path
