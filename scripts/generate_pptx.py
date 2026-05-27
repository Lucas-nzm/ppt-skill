#!/usr/bin/env python3
"""
Generate a .pptx presentation from a JSON specification.

Usage:
    python generate_pptx.py < input.json
    python generate_pptx.py --input slides.json

JSON format:
{
  "template": "business | tech | minimal | defense",
  "title": "Presentation Title",
  "subtitle": "Optional subtitle",
  "author": "Optional author",
  "slides": [
    {"type": "title", "title": "...", "subtitle": "..."},
    {"type": "section", "title": "...", "subtitle": "..."},
    {"type": "content", "title": "...", "bullets": ["..."], "notes": "..."},
    {"type": "two_column", "title": "...", "left": ["..."], "right": ["..."]},
    {"type": "end", "title": "...", "contact": "..."}
  ]
}
"""

import json
import sys
import os
from pptx import Presentation
from pptx.util import Inches, Pt, Emu, Cm
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn, nsmap

def hex_to_rgb(h):
    """Convert hex string like '2B579A' to RGBColor."""
    h = h.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def set_slide_bg(slide, color):
    """Set solid matte background color for a slide."""
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _set_alpha(shape, alpha_pct):
    """Set transparency on a shape's fill via XML.
    alpha_pct: 0 (opaque) to 100 (fully transparent).
    """
    alpha_val = str(int((100 - alpha_pct) * 1000))
    # Walk shape XML to find srgbClr and set alpha
    for el in shape._element.iter():
        if el.tag.endswith('}srgbClr'):
            el.set('alpha', alpha_val)
            return
        if el.tag.endswith('}srgbClr'):
            el.set('alpha', str(alpha_val))
            return


def add_textbox(slide, left, top, width, height, text, font_size=18,
                color=None, bold=False, alignment=PP_ALIGN.LEFT,
                font_name="微软雅黑"):
    """Add a text box to a slide."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.name = font_name
    p.alignment = alignment
    if color:
        p.font.color.rgb = color
    return txBox


def add_bullet_list(slide, left, top, width, height, items, font_size=16,
                    color=None, font_name="微软雅黑", spacing=Pt(8)):
    """Add a bullet-point text box."""
    txBox = slide.shapes.add_textbox(left, top, width, height)
    tf = txBox.text_frame
    tf.word_wrap = True

    text_color = color if color else RGBColor(0x33, 0x33, 0x33)

    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = item
        p.font.size = Pt(font_size)
        p.font.name = font_name
        p.font.color.rgb = text_color
        p.space_after = spacing
        p.level = 0
    return txBox


def add_decorated_rect(slide, left, top, width, height, color):
    """Add a simple filled rectangle (no gradient, no reflection)."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def add_flowchart(slide, left, top, width, height, steps, colors):
    """Draw a horizontal process flowchart with balanced sizing.
    steps: list of step label strings (max ~7 recommended).
    The function self-adjusts box size based on step count and text length.
    """
    n = len(steps)
    if n == 0:
        return

    # Dynamically size boxes: fewer steps = wider boxes, more steps = narrower
    max_box_w = Inches(2.0)
    min_box_w = Inches(1.2)
    arrow_w = int(Inches(0.35))
    # Calculate available width per box
    avail_per_step = (int(width) - (n - 1) * arrow_w) // n
    box_w = max(min_box_w, min(max_box_w, avail_per_step))
    total_w = n * int(box_w) + (n - 1) * arrow_w
    start_x = int(left) + (int(width) - total_w) // 2

    # Box height fills the allocated area with 15% margin
    box_h = int(int(height) * 0.7)
    box_y = int(top) + (int(height) - box_h) // 2

    # Font size adapts to box width
    font_size = 10 if n > 5 else (12 if n > 3 else 13)

    for i, step_text in enumerate(steps):
        x = start_x + i * (int(box_w) + arrow_w)

        # Box: small rounded rectangle
        shape = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, x, box_y, int(box_w), box_h
        )
        shape.fill.solid()
        shape.fill.fore_color.rgb = colors["primary"]
        shape.line.fill.background()
        # Reduce corner radius
        for el in shape._element.iter():
            if el.tag.endswith('}prstGeom') and el.get('prst') == 'roundRect':
                av = el.find('{http://schemas.openxmlformats.org/drawingml/2006/main}avLst')
                if av is None:
                    from lxml import etree
                    av = el.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}avLst', {})
                    el.append(av)
                gd = av.find('{http://schemas.openxmlformats.org/drawingml/2006/main}gd')
                if gd is None:
                    from lxml import etree
                    gd = av.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}gd', {})
                    av.append(gd)
                gd.set('name', 'adj')
                gd.set('fmla', 'val 2000')
                break

        # Text in box
        txBox = slide.shapes.add_textbox(x, box_y, int(box_w), box_h)
        tf = txBox.text_frame
        tf.word_wrap = True
        tf.paragraphs[0].alignment = PP_ALIGN.CENTER
        tf.paragraphs[0].text = str(i + 1) + ". " + step_text
        tf.paragraphs[0].font.size = Pt(font_size)
        tf.paragraphs[0].font.color.rgb = colors.get("text_light", RGBColor(0xFF, 0xFF, 0xFF))
        tf.paragraphs[0].font.name = "微软雅黑"
        tf.paragraphs[0].font.bold = True
        txBox.text_frame._txBody.find('{http://schemas.openxmlformats.org/drawingml/2006/main}bodyPr').set('anchor', 'ctr')

        # Arrow between boxes
        if i < n - 1:
            arrow_x = x + int(box_w)
            arrow_h = int(Inches(0.2))
            arrow_y = box_y + box_h // 2 - arrow_h // 2
            arr = slide.shapes.add_shape(
                MSO_SHAPE.RIGHT_ARROW, arrow_x, arrow_y, arrow_w, arrow_h
            )
            arr.fill.solid()
            arr.fill.fore_color.rgb = colors["accent"]
            arr.line.fill.background()


def add_table_to_slide(slide, left, top, width, height, table_data, colors):
    """Render a data table with styled header row and alternating rows."""
    if not table_data or "headers" not in table_data or "rows" not in table_data:
        return
    headers = table_data["headers"]
    rows = table_data["rows"]
    n_rows = len(rows) + 1
    n_cols = len(headers)

    table_shape = slide.shapes.add_table(n_rows, n_cols, left, top, width, height)
    table = table_shape.table

    # Distribute column widths evenly
    col_w = int(int(width) // n_cols)
    for ci in range(n_cols):
        table.columns[ci].width = col_w

    # Style header row
    for ci, header_text in enumerate(headers):
        cell = table.cell(0, ci)
        cell.text = header_text
        cell.fill.solid()
        cell.fill.fore_color.rgb = colors["primary"]
        for paragraph in cell.text_frame.paragraphs:
            paragraph.font.size = Pt(14)
            paragraph.font.bold = True
            paragraph.font.color.rgb = colors["text_light"]
            paragraph.font.name = "微软雅黑"
            paragraph.alignment = PP_ALIGN.CENTER

    # Style data rows
    for ri, row_data in enumerate(rows):
        for ci, cell_text in enumerate(row_data):
            cell = table.cell(ri + 1, ci)
            cell.text = cell_text
            # Alternating row colors
            if ri % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = colors["light_bg"]
            else:
                cell.fill.solid()
                cell.fill.fore_color.rgb = colors["background"]
            for paragraph in cell.text_frame.paragraphs:
                paragraph.font.size = Pt(13)
                paragraph.font.color.rgb = colors["text"]
                paragraph.font.name = "微软雅黑"
                paragraph.alignment = PP_ALIGN.CENTER

    return table_shape


def add_panel_bg(slide, left, top, width, height, color, alpha_pct=60):
    """Add a sharp rectangle as content panel background with transparency."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    if alpha_pct > 0:
        _set_alpha(shape, alpha_pct)
    return shape


def add_rounded_rect(slide, left, top, width, height, color, alpha_pct=0):
    """Add a rounded rectangle with small corner radius.
    corner_size: 0=sharp rectangle, higher=more rounded. Default 1000 = subtle.
    """
    shape = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    # Reduce corner radius (default is ~16667, we set much smaller)
    for el in shape._element.iter():
        if el.tag.endswith('}prstGeom') and el.get('prst') == 'roundRect':
            avLst = el.find('{http://schemas.openxmlformats.org/drawingml/2006/main}avLst')
            if avLst is None:
                from lxml import etree
                avLst = el.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}avLst', {})
                el.append(avLst)
            gd = avLst.find('{http://schemas.openxmlformats.org/drawingml/2006/main}gd')
            if gd is None:
                from lxml import etree
                gd = avLst.makeelement('{http://schemas.openxmlformats.org/drawingml/2006/main}gd', {})
                avLst.append(gd)
            gd.set('name', 'adj')
            gd.set('fmla', f'val {corner_size}')
            break
    if alpha_pct > 0:
        _set_alpha(shape, alpha_pct)
    return shape


def add_circle(slide, left, top, size, color, alpha_pct=15):
    """Add a circle (oval) shape."""
    shape = slide.shapes.add_shape(
        MSO_SHAPE.OVAL, left, top, size, size
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    if alpha_pct > 0:
        _set_alpha(shape, alpha_pct)
    return shape


# ===== Template Color Schemes =====

TEMPLATES = {
    "business": {
        "name": "商务风",
        "colors": {
            "primary":    RGBColor(0x2B, 0x57, 0x9A),
            "secondary":  RGBColor(0x4A, 0x7F, 0xC1),
            "accent":     RGBColor(0xE8, 0x6C, 0x00),
            "background": RGBColor(0xFF, 0xFF, 0xFF),
            "light_bg":   RGBColor(0xF5, 0xF7, 0xFA),
            "text":       RGBColor(0x33, 0x33, 0x33),
            "text_light": RGBColor(0xFF, 0xFF, 0xFF),
            "divider":    RGBColor(0xE0, 0xE0, 0xE0),
            "layer":      RGBColor(0x2B, 0x57, 0x9A),  # for transparent layers
            "panel_bg":   RGBColor(0xF8, 0xF9, 0xFC),
        },
        "font_title": "微软雅黑",
        "font_body": "微软雅黑",
    },
    "tech": {
        "name": "科技风",
        "colors": {
            "primary":    RGBColor(0x1A, 0x1A, 0x2E),
            "secondary":  RGBColor(0x16, 0x27, 0x4F),
            "accent":     RGBColor(0x00, 0xD2, 0xFF),
            "background": RGBColor(0xF0, 0xF4, 0xF8),
            "light_bg":   RGBColor(0xE8, 0xEE, 0xF4),
            "text":       RGBColor(0x1A, 0x1A, 0x2E),
            "text_light": RGBColor(0xFF, 0xFF, 0xFF),
            "divider":    RGBColor(0xCC, 0xCC, 0xCC),
            "layer":      RGBColor(0x1A, 0x1A, 0x2E),
            "panel_bg":   RGBColor(0xE8, 0xEE, 0xF4),
        },
        "font_title": "微软雅黑",
        "font_body": "微软雅黑",
    },
    "minimal": {
        "name": "简约风",
        "colors": {
            "primary":    RGBColor(0x2C, 0x2C, 0x2C),
            "secondary":  RGBColor(0x55, 0x55, 0x55),
            "accent":     RGBColor(0x4A, 0x90, 0xD9),
            "background": RGBColor(0xFF, 0xFF, 0xFF),
            "light_bg":   RGBColor(0xF5, 0xF5, 0xF5),
            "text":       RGBColor(0x1A, 0x1A, 0x1A),
            "text_light": RGBColor(0xFF, 0xFF, 0xFF),
            "divider":    RGBColor(0xDD, 0xDD, 0xDD),
            "layer":      RGBColor(0x2C, 0x2C, 0x2C),
            "panel_bg":   RGBColor(0xF8, 0xF8, 0xF8),
        },
        "font_title": "微软雅黑",
        "font_body": "微软雅黑",
    },
    "defense": {
        "name": "答辩风",
        "colors": {
            "primary":    RGBColor(0x00, 0x45, 0x78),
            "secondary":  RGBColor(0x00, 0x5B, 0x96),
            "accent":     RGBColor(0xE8, 0x6C, 0x00),
            "background": RGBColor(0xFF, 0xFF, 0xFF),
            "light_bg":   RGBColor(0xF2, 0xF2, 0xF2),
            "text":       RGBColor(0x1A, 0x1A, 0x1A),
            "text_light": RGBColor(0xFF, 0xFF, 0xFF),
            "divider":    RGBColor(0xD0, 0xD0, 0xD0),
            "layer":      RGBColor(0x00, 0x45, 0x78),
            "panel_bg":   RGBColor(0xF8, 0xF8, 0xF8),
        },
        "font_title": "微软雅黑",
        "font_body": "微软雅黑",
    },
}


def add_background_layers(slide, colors, slide_type="content"):
    """Add background decorative layers for depth."""
    sw = Inches(13.333)
    sh = Inches(7.5)

    # Large subtle circle in bottom-right
    add_circle(slide, Inches(9.5), Inches(3.5), Inches(5.0),
               colors["layer"], alpha_pct=96)

    # Smaller circle in top-left area
    add_circle(slide, Inches(-1.0), Inches(-1.0), Inches(3.5),
               colors["layer"], alpha_pct=97)

    if slide_type in ("title", "end"):
        # Extra decorative circle
        add_circle(slide, Inches(7.0), Inches(-2.0), Inches(4.0),
                   colors["layer"], alpha_pct=97)


def create_title_slide(prs, template, slide_data):
    """Create a title/cover slide with layered depth."""
    colors = template["colors"]
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, colors["background"])

    title_text = slide_data.get("title", prs.core_properties.title or "")
    subtitle = slide_data.get("subtitle", "")
    author = slide_data.get("author", "")

    # Check if graduate-defense style (with horizontal line dividers)
    if slide_data.get("lines"):
        # Top accent bar
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, Inches(0.06), colors["primary"])

        # Upper line above title
        line_w = Inches(5.5)
        line_left = (int(prs.slide_width) - int(line_w)) // 2
        line_y1 = Inches(2.8)
        add_decorated_rect(slide, line_left, line_y1, line_w, Inches(0.04),
                           colors["primary"])

        # Title (centered)
        add_textbox(slide, Inches(1.5), Inches(2.9), Inches(10.3), Inches(1.2),
                    title_text, font_size=38, bold=True, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

        # Lower line below title
        line_y2 = Inches(4.2)
        add_decorated_rect(slide, line_left, line_y2, line_w, Inches(0.04),
                           colors["primary"])

        # English subtitle (centered, below lower line)
        if subtitle:
            add_textbox(slide, Inches(1.5), Inches(4.4), Inches(10.3), Inches(0.6),
                        subtitle, font_size=18, color=colors["secondary"],
                        alignment=PP_ALIGN.CENTER)

        # Bottom info: date (left) and author (right)
        date_text = slide_data.get("date", "")
        if date_text:
            add_textbox(slide, Inches(0.8), Inches(6.0), Inches(3.0), Inches(0.4),
                        date_text, font_size=13, color=colors["secondary"],
                        alignment=PP_ALIGN.LEFT)

        if author:
            add_textbox(slide, Inches(9.5), Inches(6.0), Inches(3.0), Inches(0.4),
                        author, font_size=13, color=colors["secondary"],
                        alignment=PP_ALIGN.RIGHT)

        # Bottom bars
        add_decorated_rect(slide, Inches(0.6), Inches(6.5),
                           Inches(1.0), Inches(0.03), colors["primary"])
        add_decorated_rect(slide, Inches(11.7), Inches(6.5),
                           Inches(1.0), Inches(0.03), colors["primary"])
    else:
        # Default style: layered depth
        add_background_layers(slide, colors, "title")

        # Top accent bar (primary color)
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, Inches(0.08), colors["primary"])

        # Left decorative block
        add_decorated_rect(slide, Inches(0.6), Inches(0),
                           Inches(0.12), prs.slide_height, colors["primary"])

        # Secondary left block (lighter, below)
        add_decorated_rect(slide, Inches(0.72), Inches(0),
                           Inches(0.06), prs.slide_height, colors["secondary"])

        # Accent vertical stripe
        add_decorated_rect(slide, Inches(1.6), Inches(1.8),
                           Inches(0.08), Inches(2.0), colors["accent"])

        # Title
        add_textbox(slide, Inches(2.0), Inches(1.8), Inches(9.0), Inches(1.2),
                    title_text, font_size=40, bold=True, color=colors["text"],
                    alignment=PP_ALIGN.LEFT)

        # Subtitle
        if subtitle:
            add_textbox(slide, Inches(2.0), Inches(3.0), Inches(8.5), Inches(0.8),
                        subtitle, font_size=20, color=colors["secondary"],
                        alignment=PP_ALIGN.LEFT)

        # Author at bottom
        if author:
            add_textbox(slide, Inches(2.0), Inches(5.0), Inches(5.0), Inches(0.4),
                        author, font_size=13, color=colors["secondary"],
                        alignment=PP_ALIGN.LEFT)

        # Bottom bar
        add_decorated_rect(slide, Inches(0), Inches(7.0),
                           prs.slide_width, Inches(0.06), colors["accent"])

    return slide


def create_section_slide(prs, template, slide_data):
    """Create a section divider slide with dark bg + light card + numbered circle."""
    colors = template["colors"]
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, colors["primary"])

    # Large content card in center
    card_w = Inches(10.5)
    card_h = Inches(4.5)
    card_left = Inches(1.4)
    card_top = Inches(1.5)
    add_decorated_rect(slide, card_left, card_top, card_w, card_h,
                       colors["light_bg"])

    # Numbered circle at top of card
    tag = slide_data.get("tag", "")
    if tag:
        circle_size = Inches(1.2)
        circle_left = int(card_left) + int(card_w) // 2 - int(circle_size) // 2
        add_circle(slide, circle_left, int(card_top) - int(circle_size) // 2,
                   circle_size, colors["primary"], alpha_pct=0)
        add_textbox(slide, circle_left, int(card_top) - int(circle_size) // 2,
                    circle_size, circle_size, tag,
                    font_size=24, bold=True, color=colors["text_light"],
                    alignment=PP_ALIGN.CENTER)

    # Upper horizontal line
    line_y = int(card_top) + Inches(1.6)
    line_w = Inches(3.5)
    line_left = int(card_left) + (int(card_w) - int(line_w)) // 2
    add_decorated_rect(slide, line_left, line_y, line_w, Inches(0.04),
                       colors["primary"])

    # Section title
    add_textbox(slide, int(card_left) + Inches(1.0),
                int(card_top) + Inches(1.8),
                int(card_w) - Inches(2.0), Inches(1.2),
                slide_data.get("title", ""), font_size=36, bold=True,
                color=colors["text"], alignment=PP_ALIGN.CENTER)

    # Lower horizontal line
    line_y2 = int(card_top) + Inches(3.2)
    add_decorated_rect(slide, line_left, line_y2, line_w, Inches(0.04),
                       colors["primary"])

    # Subtitle
    subtitle = slide_data.get("subtitle", "")
    if subtitle:
        add_textbox(slide, int(card_left) + Inches(1.5),
                    int(card_top) + Inches(3.4),
                    int(card_w) - Inches(3.0), Inches(0.6),
                    subtitle, font_size=18, color=colors["secondary"],
                    alignment=PP_ALIGN.CENTER)

    return slide


def create_content_slide(prs, template, slide_data):
    """Create a content slide with title, bullets, and layered depth."""
    colors = template["colors"]
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, colors["background"])

    # Determine if this is a sparse-content slide (needs decorative balancing)
    bullets = slide_data.get("bullets", [])
    flow_steps = slide_data.get("flow_steps", [])
    table_data = slide_data.get("table", None)
    n_bullets = len(bullets)

    # Background decorative layers (behind content for all slides)
    add_background_layers(slide, colors, "content")

    # Get slide data fields
    header = slide_data.get("header", "")

    if header:
        # Graduation-defense style: full-width header bar at top
        header_h = Inches(0.55)
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, header_h, colors["primary"])
        add_textbox(slide, Inches(0.5), Inches(0.05),
                    Inches(10.0), header_h,
                    header, font_size=16, bold=True,
                    color=colors["text_light"], alignment=PP_ALIGN.LEFT)

        # Content card starts below header
        card_top = int(header_h) + Inches(0.15)
        card_h = Inches(6.5)
        add_panel_bg(slide, Inches(0.5), card_top,
                     Inches(12.3), card_h,
                     colors["panel_bg"], alpha_pct=70)

        # Slide title inside card
        title_top = int(card_top) + Inches(0.15)
        add_textbox(slide, Inches(1.0), title_top, Inches(11.0), Inches(0.6),
                    slide_data.get("title", ""), font_size=24, bold=True,
                    color=colors["text"], alignment=PP_ALIGN.LEFT)
        divider_top = int(title_top) + Inches(0.65)
        add_decorated_rect(slide, Inches(1.0), divider_top,
                           Inches(2.0), Inches(0.04), colors["accent"])

        # Offset for content elements below the header + title area
        y_offset = int(divider_top) + Inches(0.15) - Inches(1.2)
    else:
        # No offset in default mode
        y_offset = 0

        # Original design: top accent bar + sidebar
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, Inches(0.05), colors["primary"])

        # Left sidebar accent
        add_decorated_rect(slide, Inches(0), Inches(0),
                           Inches(0.08), prs.slide_height, colors["primary"])

        # Card background for content area
        add_panel_bg(slide, Inches(0.5), Inches(0.3),
                     Inches(12.3), Inches(6.8),
                     colors["panel_bg"], alpha_pct=70)

        # Slide title
        add_textbox(slide, Inches(1.0), Inches(0.35), Inches(11.0), Inches(0.7),
                    slide_data.get("title", ""), font_size=26, bold=True,
                    color=colors["text"], alignment=PP_ALIGN.LEFT)

        # Divider line under title (accent color, wider)
        add_decorated_rect(slide, Inches(1.0), Inches(1.0),
                           Inches(2.0), Inches(0.05), colors["accent"])

    # Content bullets (variables already declared above)
    has_flow = bool(flow_steps)
    has_table = table_data is not None

    # Adaptive layout: adjust font and position based on content density
    if bullets and not has_table and not has_flow:
        if n_bullets <= 2:
            # Very few bullets → large font, centered layout
            bullet_font = 22
            bullet_spacing = Pt(18)
            bullet_top = Inches(2.2)
            bullet_height = Inches(3.5)
            # Side highlight bar for visual balance
            add_decorated_rect(slide, Inches(0.6), int(Inches(2.0)) + int(y_offset),
                               Inches(0.06), Inches(3.0), colors["accent"])
        elif n_bullets <= 4:
            # Moderate content → medium font, slightly centered
            bullet_font = 18
            bullet_spacing = Pt(14)
            bullet_top = Inches(1.6)
            bullet_height = Inches(4.5)
        else:
            # Normal content → standard layout
            bullet_font = 16
            bullet_spacing = Pt(8)
            bullet_top = Inches(1.2)
            bullet_height = Inches(5.5)
    elif bullets and has_table:
        # Content with table → slightly tighter bullets
        bullet_font = 15 if n_bullets > 3 else 17
        bullet_spacing = Pt(8)
        bullet_top = Inches(1.2)
        bullet_height = Inches(2.5)
    else:
        # Fallback
        bullet_font = 16
        bullet_spacing = Pt(8)
        bullet_top = Inches(1.2)
        bullet_height = Inches(5.5)

    # Apply header y_offset to all bullet/table positions
    if int(y_offset) != 0:
        bullet_top = int(bullet_top) + int(y_offset)

    if bullets:
        if has_table:
            add_bullet_list(slide, Inches(1.0), bullet_top,
                            Inches(11.0), bullet_height, bullets,
                            font_size=bullet_font, color=colors["text"], spacing=bullet_spacing)
            add_decorated_rect(slide, Inches(1.0), int(Inches(3.7)) + int(y_offset),
                               Inches(11.0), Inches(0.02), colors["divider"])
        elif has_flow:
            add_bullet_list(slide, Inches(1.0), bullet_top,
                            Inches(11.0), bullet_height, bullets,
                            font_size=bullet_font, color=colors["text"], spacing=bullet_spacing)
            add_decorated_rect(slide, Inches(1.0), int(Inches(4.8)) + int(y_offset),
                               Inches(11.0), Inches(0.02), colors["divider"])
        else:
            add_bullet_list(slide, Inches(1.0), bullet_top,
                            Inches(11.0), bullet_height, bullets,
                            font_size=bullet_font, color=colors["text"], spacing=bullet_spacing)

    # Table zone
    if has_table:
        n_rows = len(table_data.get("rows", [])) + 1
        tbl_height = min(Inches(3.8), Inches(0.45 * n_rows))
        add_table_to_slide(
            slide,
            Inches(1.5), int(Inches(4.0)) + int(y_offset),
            Inches(10.0), tbl_height,
            table_data, colors
        )

    # Flowchart zone at bottom of panel
    if flow_steps:
        add_flowchart(
            slide,
            Inches(1.0), int(Inches(5.0)) + int(y_offset),
            Inches(11.3), int(Inches(1.8)) - int(y_offset),
            flow_steps, colors
        )

    # Auto-balance: add bottom-right decorative circle on top only if
    # the estimated content height leaves that area empty
    CIRCLE_TOP_EMU = int(Inches(3.5)) + int(y_offset)
    TITLE_AREA_EMU = int(Inches(1.1)) + int(y_offset)
    SAFE_MARGIN_EMU = Inches(0.3)
    if bullets and not has_table and not has_flow:
        line_emu = Pt(bullet_font) + bullet_spacing
        content_bottom_emu = int(TITLE_AREA_EMU) + n_bullets * line_emu
        if int(content_bottom_emu) + int(SAFE_MARGIN_EMU) < int(CIRCLE_TOP_EMU):
            add_circle(slide, int(Inches(9.5)) + int(y_offset) // 4, int(Inches(3.5)) + int(y_offset),
                       Inches(5.0), colors["layer"], alpha_pct=96)

    # Speaker notes
    notes = slide_data.get("notes", "")
    if notes:
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = notes

    return slide


def create_two_column_slide(prs, template, slide_data):
    """Create a two-column content slide with layered depth."""
    colors = template["colors"]
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, colors["background"])

    # Background decorative layers
    add_background_layers(slide, colors, "content")

    # Top accent bar
    add_decorated_rect(slide, Inches(0), Inches(0),
                       prs.slide_width, Inches(0.05), colors["primary"])

    # Left sidebar accent
    add_decorated_rect(slide, Inches(0), Inches(0),
                       Inches(0.08), prs.slide_height, colors["primary"])

    # Card background
    add_panel_bg(slide, Inches(0.5), Inches(0.3),
                 Inches(12.3), Inches(6.8),
                 colors["panel_bg"], alpha_pct=70)

    # Slide title
    add_textbox(slide, Inches(1.0), Inches(0.35), Inches(11.0), Inches(0.7),
                slide_data.get("title", ""), font_size=26, bold=True,
                color=colors["text"], alignment=PP_ALIGN.LEFT)

    # Divider line
    add_decorated_rect(slide, Inches(1.0), Inches(1.0),
                       Inches(2.0), Inches(0.05), colors["accent"])

    # Left column card
    add_panel_bg(slide, Inches(0.8), Inches(1.3),
                 Inches(5.4), Inches(5.4),
                 colors["background"], alpha_pct=10)

    # Left column header
    left_header = slide_data.get("left_header", "")
    if left_header:
        add_textbox(slide, Inches(1.0), Inches(1.4), Inches(5.0), Inches(0.5),
                    left_header, font_size=20, bold=True, color=colors["primary"])

    # Left column content
    left_items = slide_data.get("left", [])
    if left_items:
        add_bullet_list(slide, Inches(1.0), Inches(2.0),
                        Inches(5.0), Inches(4.5), left_items,
                        font_size=15, color=colors["text"])

    # Right column card
    add_panel_bg(slide, Inches(6.8), Inches(1.3),
                 Inches(5.4), Inches(5.4),
                 colors["background"], alpha_pct=10)

    # Right column header
    right_header = slide_data.get("right_header", "")
    if right_header:
        add_textbox(slide, Inches(7.0), Inches(1.4), Inches(5.0), Inches(0.5),
                    right_header, font_size=20, bold=True,
                    color=colors["primary"])

    # Right column content
    right_items = slide_data.get("right", [])
    if right_items:
        add_bullet_list(slide, Inches(7.0), Inches(2.0),
                        Inches(5.0), Inches(4.5), right_items,
                        font_size=15, color=colors["text"])

    return slide


def create_end_slide(prs, template, slide_data):
    """Create an ending/thank-you slide with layered depth."""
    colors = template["colors"]
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    set_slide_bg(slide, colors["background"])

    title = slide_data.get("title", "谢谢！")
    contact = slide_data.get("contact", "")
    author = slide_data.get("author", "")

    if slide_data.get("lines"):
        # Top accent bar
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, Inches(0.06), colors["primary"])

        # Upper line
        line_w = Inches(3.0)
        line_left = (int(prs.slide_width) - int(line_w)) // 2
        add_decorated_rect(slide, line_left, Inches(2.8), line_w, Inches(0.04),
                           colors["primary"])

        # Thank you text (centered)
        add_textbox(slide, Inches(1.5), Inches(2.9), Inches(10.3), Inches(1.2),
                    title, font_size=42, bold=True, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

        # Lower line
        add_decorated_rect(slide, line_left, Inches(4.2), line_w, Inches(0.04),
                           colors["primary"])

        # Contact
        if contact:
            add_textbox(slide, Inches(3.5), Inches(4.5), Inches(6.5), Inches(0.5),
                        contact, font_size=18, color=colors["secondary"],
                        alignment=PP_ALIGN.CENTER)

        # Bottom info
        date_text = slide_data.get("date", "")
        if date_text:
            add_textbox(slide, Inches(0.8), Inches(6.0), Inches(3.0), Inches(0.4),
                        date_text, font_size=13, color=colors["secondary"],
                        alignment=PP_ALIGN.LEFT)
        if author:
            add_textbox(slide, Inches(9.5), Inches(6.0), Inches(3.0), Inches(0.4),
                        author, font_size=13, color=colors["secondary"],
                        alignment=PP_ALIGN.RIGHT)

        # Bottom bars
        add_decorated_rect(slide, Inches(0.6), Inches(6.5),
                           Inches(1.0), Inches(0.03), colors["primary"])
        add_decorated_rect(slide, Inches(11.7), Inches(6.5),
                           Inches(1.0), Inches(0.03), colors["primary"])
    else:
        # Original style with layered depth
        add_background_layers(slide, colors, "end")

        # Top accent bar
        add_decorated_rect(slide, Inches(0), Inches(0),
                           prs.slide_width, Inches(0.08), colors["primary"])

        # Left bar
        add_decorated_rect(slide, Inches(0.6), Inches(0),
                           Inches(0.12), prs.slide_height, colors["primary"])

        # Center content panel
        add_panel_bg(slide, Inches(3.0), Inches(1.5),
                     Inches(7.3), Inches(4.5),
                     colors["panel_bg"], alpha_pct=70)

        # Thank you text
        add_textbox(slide, Inches(3.5), Inches(2.0), Inches(6.5), Inches(1.2),
                    title, font_size=42, bold=True, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

        # Contact info
        if contact:
            add_textbox(slide, Inches(3.5), Inches(3.3), Inches(6.5), Inches(0.6),
                        contact, font_size=18, color=colors["secondary"],
                        alignment=PP_ALIGN.CENTER)

        # Bottom accent bar
        add_decorated_rect(slide, Inches(0), Inches(7.0),
                           prs.slide_width, Inches(0.06), colors["accent"])

    return slide


# ===== Defense Template: faithful reproduction of 陆昶旭-毕业答辩.pptx =====

def create_defense_title(prs, template, slide_data):
    """Cover slide: horizontal lines, centered title, date/author bottom (ref. slide 1)."""
    colors = template["colors"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, colors["background"])

    accent_line = hex_to_rgb("004098")
    title_text = slide_data.get("title", "")
    subtitle = slide_data.get("subtitle", "")

    # Upper horizontal line (6.68 in, 1.5pt)
    line_w = Inches(6.68)
    line_left = (int(prs.slide_width) - int(line_w)) // 2
    line_y1 = Inches(3.57)
    add_decorated_rect(slide, line_left, line_y1, line_w, Pt(1.5), accent_line)

    # Title
    add_textbox(slide, Inches(2.2), Inches(3.72), Inches(8.9), Inches(0.84),
                title_text, font_size=44, bold=False, color=colors["text"],
                alignment=PP_ALIGN.CENTER)

    # Lower horizontal line
    line_y2 = Inches(5.12)
    add_decorated_rect(slide, line_left, line_y2, line_w, Pt(1.5), accent_line)

    # English subtitle
    if subtitle:
        add_textbox(slide, Inches(3.3), Inches(5.30), Inches(6.7), Inches(0.44),
                    subtitle, font_size=20, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

    # Bottom info: date (left)
    date_text = slide_data.get("date", "")
    if date_text:
        add_textbox(slide, Inches(0.42), Inches(6.63), Inches(2.58), Inches(0.40),
                    date_text, font_size=14, color=colors["text"],
                    alignment=PP_ALIGN.LEFT)

    # Bottom info: author (right)
    author = slide_data.get("author", "")
    if author:
        add_textbox(slide, Inches(10.95), Inches(6.63), Inches(2.58), Inches(0.40),
                    author, font_size=14, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

    # Bottom decorative bars
    add_decorated_rect(slide, Inches(0.65), Inches(7.03),
                       Inches(0.81), Pt(2.2), accent_line)
    add_decorated_rect(slide, Inches(11.70), Inches(7.03),
                       Inches(1.18), Pt(2.2), accent_line)

    return slide


def create_defense_section(prs, template, slide_data):
    """Section divider: solid #004578 bg, #F2F2F2 card, numbered circle (ref. slide 3/9/37/42)."""
    colors = template["colors"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, colors["primary"])

    accent_line = hex_to_rgb("004098")
    title_text = slide_data.get("title", "")
    tag = slide_data.get("tag", "")
    subtitle = slide_data.get("subtitle", "")

    # Light gray card (12.02 x 6.02 in)
    card_w = Inches(12.02)
    card_h = Inches(6.02)
    card_left = Inches(0.66)
    card_top = Inches(0.74)
    add_decorated_rect(slide, card_left, card_top, card_w, card_h,
                       colors["light_bg"])

    # Numbered circle (diameter 1.59 in), centered at top of card
    if tag:
        circle_d = Inches(1.59)
        circle_left = int(card_left) + (int(card_w) - int(circle_d)) // 2
        circle_top = int(card_top) - int(circle_d) // 3
        add_circle(slide, circle_left, circle_top, circle_d,
                   colors["primary"], alpha_pct=0)
        add_textbox(slide, circle_left, circle_top, circle_d, circle_d,
                    tag, font_size=44, bold=False, color=colors["text_light"],
                    alignment=PP_ALIGN.CENTER)

    # Upper horizontal line (6.68 in, 1.5pt)
    line_w = Inches(6.68)
    line_left = int(card_left) + (int(card_w) - int(line_w)) // 2
    line_y1 = int(card_top) + Inches(2.37)
    add_decorated_rect(slide, line_left, line_y1, line_w, Pt(1.5), accent_line)

    # Title
    add_textbox(slide, int(card_left) + Inches(1.0), int(card_top) + Inches(2.50),
                int(card_w) - Inches(2.0), Inches(0.84),
                title_text, font_size=44, bold=False, color=colors["text"],
                alignment=PP_ALIGN.CENTER)

    # Lower horizontal line
    line_y2 = int(card_top) + Inches(3.89)
    add_decorated_rect(slide, line_left, line_y2, line_w, Pt(1.5), accent_line)

    # Subtitle
    if subtitle:
        add_textbox(slide, int(card_left) + Inches(1.5), int(card_top) + Inches(4.10),
                    int(card_w) - Inches(3.0), Inches(0.44),
                    subtitle, font_size=20, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

    return slide


def create_defense_content(prs, template, slide_data):
    """Content slide: header bar + card area (ref. slides 4-7 style)."""
    colors = template["colors"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, colors["background"])

    title_text = slide_data.get("title", "")
    bullets = slide_data.get("bullets", [])
    header = slide_data.get("header", "")
    table_data = slide_data.get("table", None)

    # Top-left header bar e.g. "第一部分：研究内容概述" (blue bg)
    if header:
        # Header background bar
        add_decorated_rect(slide, Inches(3.95), Inches(0.79),
                           Inches(5.42), Inches(0.40), colors["primary"])
        add_textbox(slide, Inches(4.0), Inches(0.80), Inches(5.3), Inches(0.38),
                    header, font_size=16, bold=False, color=colors["text_light"],
                    alignment=PP_ALIGN.LEFT)

    # Content card area
    n_bullets = len(bullets)
    has_table = table_data is not None

    if has_table:
        # Title
        add_textbox(slide, Inches(0.66), Inches(1.35), Inches(11.0), Inches(0.5),
                    title_text, font_size=24, bold=False, color=colors["text"],
                    alignment=PP_ALIGN.LEFT)

        # Bullets above table
        bullet_top = Inches(1.95)
        if bullets:
            add_bullet_list(slide, Inches(0.66), bullet_top,
                            Inches(11.0), Inches(1.2), bullets,
                            font_size=14, color=colors["text"])

        # Table
        n_rows = len(table_data.get("rows", [])) + 1
        tbl_top = Inches(3.3) if bullets else Inches(2.2)
        tbl_height = min(Inches(3.8), Inches(0.42 * n_rows))
        add_table_to_slide(slide, Inches(0.66), tbl_top,
                           Inches(12.0), tbl_height, table_data, colors)
    else:
        # Bullets-only content
        add_textbox(slide, Inches(0.66), Inches(1.35), Inches(11.0), Inches(0.5),
                    title_text, font_size=24, bold=False, color=colors["text"],
                    alignment=PP_ALIGN.LEFT)

        if bullets:
            if n_bullets <= 2:
                bf, bs = 20, Pt(16)
            elif n_bullets <= 4:
                bf, bs = 16, Pt(12)
            else:
                bf, bs = 14, Pt(8)

            add_bullet_list(slide, Inches(0.66), Inches(2.0),
                            Inches(11.0), Inches(4.5), bullets,
                            font_size=bf, color=colors["text"], spacing=bs)

    return slide


def create_defense_end(prs, template, slide_data):
    """End slide: mirror of cover, centered thank-you text (ref. slide 44)."""
    colors = template["colors"]
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, colors["background"])

    accent_line = hex_to_rgb("004098")
    title_text = slide_data.get("title", "")

    # Upper horizontal line
    line_w = Inches(6.68)
    line_left = (int(prs.slide_width) - int(line_w)) // 2
    add_decorated_rect(slide, line_left, Inches(3.57), line_w, Pt(1.5), accent_line)

    # Title
    add_textbox(slide, Inches(3.3), Inches(3.72), Inches(6.7), Inches(0.84),
                title_text, font_size=44, bold=False, color=colors["text"],
                alignment=PP_ALIGN.CENTER)

    # Lower horizontal line
    add_decorated_rect(slide, line_left, Inches(5.12), line_w, Pt(1.5), accent_line)

    # Bottom info
    date_text = slide_data.get("date", "")
    if date_text:
        add_textbox(slide, Inches(0.42), Inches(6.63), Inches(2.58), Inches(0.40),
                    date_text, font_size=14, color=colors["text"],
                    alignment=PP_ALIGN.LEFT)
    author = slide_data.get("author", "")
    if author:
        add_textbox(slide, Inches(10.95), Inches(6.63), Inches(2.58), Inches(0.40),
                    author, font_size=14, color=colors["text"],
                    alignment=PP_ALIGN.CENTER)

    # Bottom bars
    add_decorated_rect(slide, Inches(0.65), Inches(7.03),
                       Inches(0.81), Pt(2.2), accent_line)
    add_decorated_rect(slide, Inches(11.70), Inches(7.03),
                       Inches(1.18), Pt(2.2), accent_line)

    return slide


def generate_ppt(data, output_path):
    """Main function to generate the presentation."""
    template_name = data.get("template", "business")
    template = TEMPLATES.get(template_name, TEMPLATES["business"])

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    prs.core_properties.title = data.get("title", "")
    prs.core_properties.author = data.get("author", "Claude")
    prs.core_properties.comments = f"Generated with {template['name']} template"

    slide_handlers = {
        "title": create_title_slide,
        "section": create_section_slide,
        "content": create_content_slide,
        "two_column": create_two_column_slide,
        "end": create_end_slide,
    }

    defense_handlers = {
        "title": create_defense_title,
        "section": create_defense_section,
        "content": create_defense_content,
        "end": create_defense_end,
    }

    handlers = defense_handlers if template["name"] == "答辩风" else slide_handlers

    for slide_data in data.get("slides", []):
        slide_type = slide_data.get("type", "content")
        handler = handlers.get(slide_type, create_content_slide)
        handler(prs, template, slide_data)

    prs.save(output_path)
    return output_path


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--input":
        filepath = sys.argv[2]
        with open(filepath, "r", encoding="utf-8") as f:
            data = json.load(f)
    else:
        raw = sys.stdin.read()
        data = json.loads(raw)

    output = data.get("output", "presentation.pptx")
    generate_ppt(data, output)
    print(f"PPT generated: {os.path.abspath(output)}")


if __name__ == "__main__":
    main()
