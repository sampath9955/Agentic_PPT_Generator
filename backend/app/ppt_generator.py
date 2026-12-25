
from pathlib import Path
import re
import uuid

from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt


# ============================================================
# AGENTIC PPT GENERATOR
# 38 editable layout styles | 5 presentation types | 5 themes
# ============================================================

SLIDE_W = 13.333
SLIDE_H = 7.5

THEMES = {
    "Professional": {
        "bg": "F4F6FA", "primary": "142B4A", "accent": "2878B5",
        "secondary": "DCE8F2", "text": "243247", "muted": "64748B",
        "card": "FFFFFF", "highlight": "E8F1F8"
    },
    "Modern": {
        "bg": "F5F3FF", "primary": "35236B", "accent": "7957D5",
        "secondary": "E9E2FF", "text": "292344", "muted": "716B88",
        "card": "FFFFFF", "highlight": "F0EBFF"
    },
    "Minimal": {
        "bg": "FFFFFF", "primary": "202020", "accent": "555555",
        "secondary": "EEEEEE", "text": "333333", "muted": "777777",
        "card": "F7F7F7", "highlight": "F0F0F0"
    },
    "Academic": {
        "bg": "F7F5EF", "primary": "183B32", "accent": "B08A43",
        "secondary": "E9E4D7", "text": "29362F", "muted": "73766D",
        "card": "FFFFFF", "highlight": "F0EBDD"
    },
    "Creative": {
        "bg": "FFF8F1", "primary": "4A234A", "accent": "E07852",
        "secondary": "F8E3D9", "text": "3C2C39", "muted": "826F7D",
        "card": "FFFFFF", "highlight": "FCECE4"
    }
}

PRESENTATION_TYPES = [
    "Educational", "Business", "Technology", "Research", "Startup pitch"
]

# 38 named layouts. Each is editable PowerPoint content.
LAYOUTS = [
    ("Three-card grid", "cards"),
    ("Four-card grid", "cards"),
    ("Six-card grid", "cards"),
    ("Two-column content", "columns"),
    ("Left text split", "columns"),
    ("Right text split", "columns"),
    ("Icon and text grid", "cards"),
    ("Numbered steps", "steps"),
    ("Horizontal process", "steps"),
    ("Vertical process", "steps"),
    ("Horizontal timeline", "timeline"),
    ("Vertical timeline", "timeline"),
    ("Project roadmap", "timeline"),
    ("Circular cycle", "cycle"),
    ("Side-by-side comparison", "comparison"),
    ("Pros and cons", "comparison"),
    ("SWOT analysis", "swot"),
    ("Problem and solution", "comparison"),
    ("Before and after", "comparison"),
    ("Case study", "columns"),
    ("KPI dashboard", "stats"),
    ("Big-number statistics", "stats"),
    ("Editable bar chart", "bar"),
    ("Editable pie chart", "pie"),
    ("Editable line chart", "line"),
    ("Editable data table", "table"),
    ("System architecture", "architecture"),
    ("Flowchart", "steps"),
    ("Hierarchy diagram", "hierarchy"),
    ("Mind map", "hierarchy"),
    ("Step-by-step tutorial", "steps"),
    ("Feature spotlight", "columns"),
    ("Quote highlight", "quote"),
    ("Chapter divider", "divider"),
    ("Checklist", "checklist"),
    ("Visual gallery cards", "cards"),
    ("Agenda", "steps"),
    ("Key takeaways", "cards"),
]


def rgb(hex_color):
    h = hex_color.replace("#", "")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def add_box(slide, x, y, w, h, fill, line=None, radius=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    shape = slide.shapes.add_shape(
        shape_type, Inches(x), Inches(y), Inches(w), Inches(h)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(fill)
    shape.line.fill.background() if not line else None
    if line:
        shape.line.color.rgb = rgb(line)
    return shape


def add_text(slide, text, x, y, w, h, size=18, color="243247",
             bold=False, align=PP_ALIGN.LEFT, font="Aptos",
             valign=MSO_ANCHOR.MIDDLE):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.10)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    tf.vertical_anchor = valign

    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = rgb(color)
    return box


def add_bullets(slide, items, x, y, w, h, theme, size=17):
    box = slide.shapes.add_textbox(
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    tf = box.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.margin_left = Inches(0.12)
    tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.08)

    for i, item in enumerate(items):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = "•  " + str(item)
        p.font.name = "Aptos"
        p.font.size = Pt(size)
        p.font.color.rgb = rgb(theme["text"])
        p.space_after = Pt(12)
    return box


def add_card(slide, title, body, x, y, w, h, theme, number=None):
    add_box(slide, x, y, w, h, theme["card"])
    if number is not None:
        add_text(slide, str(number), x + 0.18, y + 0.12, 0.48, 0.42,
                 17, theme["accent"], True)
        title_y = y + 0.55
    else:
        title_y = y + 0.20

    add_text(slide, title, x + 0.18, title_y, w - 0.36, 0.55,
             17, theme["primary"], True)
    add_text(slide, body, x + 0.18, title_y + 0.60,
             w - 0.36, max(0.45, h - (title_y - y) - 0.75),
             12, theme["muted"])


def add_title(slide, title, theme, subtitle=None):
    add_text(slide, title, 0.65, 0.30, 12.0, 0.62,
             27, theme["primary"], True)
    if subtitle:
        add_text(slide, subtitle, 0.68, 0.94, 11.8, 0.36,
                 11, theme["muted"])


def clean_topic(topic):
    topic = re.sub(r"\s+", " ", str(topic or "")).strip()
    return topic[:140] or "A New Topic"


def make_content(topic, presentation_type):
    """Creates editable starter content without an external AI service."""
    t = clean_topic(topic)
    category = presentation_type.lower()

    if category == "business":
        labels = ["Market opportunity", "Customer needs", "Business strategy",
                  "Operations", "Growth potential", "Next steps"]
    elif category == "technology":
        labels = ["Core technology", "System components", "How it works",
                  "Implementation", "Security and reliability", "Future scope"]
    elif category == "research":
        labels = ["Research context", "Key question", "Methodology",
                  "Observations", "Implications", "Future research"]
    elif category == "startup pitch":
        labels = ["The problem", "Our solution", "Target market",
                  "Business model", "Competitive advantage", "Roadmap"]
    else:
        labels = ["Introduction", "Background", "Key concepts",
                  "Main points", "Applications", "Summary"]

    descriptions = [
        f"Understand the importance of {t} and the context behind it.",
        f"Explore the main challenges, needs, and opportunities related to {t}.",
        f"Examine the essential concepts and components of {t}.",
        f"Review practical approaches and important considerations for {t}.",
        f"Identify potential outcomes, benefits, and areas for improvement.",
        f"Bring together the main insights and recommended next steps."
    ]

    return [
        {"title": labels[i], "body": descriptions[i]}
        for i in range(6)
    ]


def choose_layout(topic, presentation_type, slide_index, content):
    """Content-aware automatic layout selection."""
    text = (topic + " " + presentation_type + " " +
            " ".join(x["title"] for x in content)).lower()

    if slide_index == 0:
        return "cover"

    if any(word in text for word in ["statistic", "percentage", "kpi", "metric"]):
        return "stats"
    if any(word in text for word in ["compare", "versus", " vs ", "difference"]):
        return "comparison"
    if any(word in text for word in ["timeline", "roadmap", "milestone"]):
        return "timeline"
    if any(word in text for word in ["architecture", "system design", "network"]):
        return "architecture"
    if any(word in text for word in ["process", "workflow", "steps", "method"]):
        return "steps"
    if any(word in text for word in ["swot", "strength", "weakness"]):
        return "swot"

    # Different styles across the presentation, while matching its category.
    preferred = {
        "educational": ["cards", "columns", "steps", "timeline", "checklist"],
        "business": ["stats", "comparison", "cards", "timeline", "columns"],
        "technology": ["architecture", "steps", "columns", "cards", "hierarchy"],
        "research": ["columns", "bar", "table", "comparison", "cards"],
        "startup pitch": ["comparison", "stats", "cards", "timeline", "steps"]
    }
    options = preferred.get(presentation_type.lower(),
                            ["cards", "columns", "steps", "timeline"])
    return options[(slide_index - 1) % len(options)]


def render_content_slide(prs, title, items, family, theme, slide_number):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(theme["bg"])
    add_title(slide, title, theme, "Key ideas and information")

    body_items = items or [
        {"title": "Key point", "body": "Important information about this topic."}
    ]

    if family == "cards":
        count = 4 if slide_number % 2 == 0 else 3
        cols = 2 if count == 4 else 3
        rows = 2 if count == 4 else 1
        gap = 0.22
        left, top = 0.68, 1.65
        card_w = (12.0 - gap * (cols - 1)) / cols
        card_h = 2.15 if rows == 2 else 4.45
        for i in range(count):
            col, row = i % cols, i // cols
            item = body_items[i % len(body_items)]
            add_card(slide, item["title"], item["body"],
                     left + col * (card_w + gap),
                     top + row * (card_h + gap),
                     card_w, card_h, theme, i + 1)

    elif family in ("columns", "comparison", "swot"):
        if family == "swot":
            headings = ["Strengths", "Weaknesses", "Opportunities", "Threats"]
            for i, heading in enumerate(headings):
                x = 0.7 + (i % 2) * 6.05
                y = 1.55 + (i // 2) * 2.45
                item = body_items[i % len(body_items)]
                add_card(slide, heading, item["body"], x, y, 5.75, 2.15,
                         theme, i + 1)
        else:
            left_item, right_item = body_items[0], body_items[1]
            add_card(slide, left_item["title"], left_item["body"],
                     0.75, 1.75, 5.75, 4.55, theme, 1)
            add_card(slide, right_item["title"], right_item["body"],
                     6.82, 1.75, 5.75, 4.55, theme, 2)

    elif family in ("steps", "timeline", "hierarchy"):
        count = min(5, len(body_items))
        for i in range(count):
            y = 1.48 + i * 0.98
            add_box(slide, 0.85, y, 11.65, 0.78, theme["card"])
            add_text(slide, f"{i + 1:02}", 1.05, y + 0.08, 0.75, 0.52,
                     18, theme["accent"], True)
            add_text(slide, body_items[i]["title"], 1.95, y + 0.05,
                     3.0, 0.58, 16, theme["primary"], True)
            add_text(slide, body_items[i]["body"], 5.0, y + 0.05,
                     7.1, 0.58, 12, theme["muted"])

    elif family == "cycle":
        positions = [(4.7, 1.55), (8.0, 2.8), (4.7, 4.3), (1.4, 2.8)]
        for i, (x, y) in enumerate(positions):
            item = body_items[i % len(body_items)]
            add_card(slide, item["title"], item["body"], x, y,
                     2.7, 1.35, theme, i + 1)

    elif family == "stats":
        for i in range(4):
            x = 0.75 + i * 3.05
            add_box(slide, x, 2.0, 2.75, 2.8, theme["card"])
            add_text(slide, f"{i + 1}0+", x + 0.15, 2.45, 2.45, 0.85,
                     31, theme["accent"], True, PP_ALIGN.CENTER)
            add_text(slide, body_items[i % len(body_items)]["title"],
                     x + 0.15, 3.5, 2.45, 0.7, 14,
                     theme["primary"], True, PP_ALIGN.CENTER)

    elif family in ("bar", "pie", "line"):
        chart_type = {
            "bar": XL_CHART_TYPE.COLUMN_CLUSTERED,
            "pie": XL_CHART_TYPE.PIE,
            "line": XL_CHART_TYPE.LINE
        }[family]
        from pptx.chart.data import CategoryChartData
        data = CategoryChartData()
        data.categories = ["A", "B", "C", "D"]
        data.add_series("Illustrative values", (35, 55, 42, 70))
        chart = slide.shapes.add_chart(
            chart_type, Inches(1.0), Inches(1.65),
            Inches(11.2), Inches(4.8), data
        ).chart
        chart.has_legend = family == "pie"
        if chart.has_legend:
            chart.legend.position = XL_LEGEND_POSITION.BOTTOM
        if family != "pie":
            chart.has_title = False
            chart.value_axis.has_major_gridlines = True

    elif family == "table":
        rows, cols = 5, 3
        table = slide.shapes.add_table(
            rows, cols, Inches(0.85), Inches(1.7),
            Inches(11.6), Inches(3.9)
        ).table
        headers = ["Area", "Description", "Priority"]
        for c, value in enumerate(headers):
            table.cell(0, c).text = value
        for r in range(1, rows):
            item = body_items[(r - 1) % len(body_items)]
            values = [item["title"], item["body"], "Review"]
            for c, value in enumerate(values):
                table.cell(r, c).text = value
        for r in range(rows):
            for c in range(cols):
                cell = table.cell(r, c)
                cell.fill.solid()
                cell.fill.fore_color.rgb = rgb(
                    theme["secondary"] if r == 0 else theme["card"]
                )
                for p in cell.text_frame.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(12)
                        run.font.name = "Aptos"
                        run.font.bold = (r == 0)
                        run.font.color.rgb = rgb(theme["primary"])

    elif family == "architecture":
        labels = ["Input", "Processing", "Analysis", "Output"]
        for i, label in enumerate(labels):
            x = 0.8 + i * 3.1
            add_box(slide, x, 2.5, 2.35, 1.5, theme["secondary"])
            add_text(slide, label, x + 0.1, 2.9, 2.15, 0.55,
                     17, theme["primary"], True, PP_ALIGN.CENTER)
            if i < 3:
                add_text(slide, "→", x + 2.38, 2.88, 0.65, 0.6,
                         24, theme["accent"], True, PP_ALIGN.CENTER)

    elif family == "quote":
        add_box(slide, 1.0, 1.8, 11.3, 3.7, theme["secondary"])
        add_text(slide, "“", 1.5, 2.0, 1.0, 1.0, 55,
                 theme["accent"], True)
        add_text(slide, body_items[0]["body"], 2.1, 2.55,
                 9.2, 1.6, 24, theme["primary"], True, PP_ALIGN.CENTER)

    elif family == "divider":
        add_box(slide, 0.0, 0.0, SLIDE_W, SLIDE_H, theme["primary"], radius=False)
        add_text(slide, title, 1.0, 2.6, 11.3, 1.0, 34,
                 "FFFFFF", True, PP_ALIGN.CENTER)
        add_text(slide, "A new section", 1.0, 3.65, 11.3, 0.6,
                 16, theme["secondary"], False, PP_ALIGN.CENTER)

    elif family == "checklist":
        for i, item in enumerate(body_items[:6]):
            y = 1.55 + i * 0.78
            add_box(slide, 1.0, y, 11.2, 0.62, theme["card"])
            add_text(slide, "✓", 1.2, y + 0.05, 0.55, 0.48,
                     19, theme["accent"], True)
            add_text(slide, item["title"] + " — " + item["body"],
                     1.9, y + 0.04, 9.9, 0.5, 13, theme["text"])

    else:
        add_bullets(
            slide, [item["title"] + ": " + item["body"]
                    for item in body_items],
            1.0, 1.7, 11.0, 4.8, theme
        )

    # Footer and slide number
    add_text(slide, "AGENTIC PPT GENERATOR", 0.7, 7.08, 5.0, 0.2,
             8, theme["muted"], True)
    add_text(slide, str(slide_number), 11.9, 7.02, 0.65, 0.28,
             9, theme["muted"], False, PP_ALIGN.RIGHT)

    return slide


def add_cover(prs, topic, presentation_type, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(theme["primary"])
    add_box(slide, 0.8, 1.05, 0.16, 4.9, theme["accent"], radius=False)
    add_text(slide, presentation_type.upper(), 1.35, 1.45,
             10.5, 0.45, 13, theme["secondary"], True)
    add_text(slide, topic, 1.35, 2.15, 10.7, 1.8,
             34, "FFFFFF", True)
    add_text(slide, "A structured presentation with editable content",
             1.4, 4.35, 10.5, 0.65, 16, theme["secondary"])
    add_text(slide, "AGENTIC PPT GENERATOR", 1.4, 6.55,
             8.0, 0.3, 9, theme["secondary"], True)
    return slide


def add_closing(prs, topic, theme):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = rgb(theme["primary"])
    add_text(slide, "Thank You", 1.0, 2.3, 11.3, 1.0,
             38, "FFFFFF", True, PP_ALIGN.CENTER)
    add_text(slide, topic, 1.0, 3.45, 11.3, 0.7,
             17, theme["secondary"], False, PP_ALIGN.CENTER)
    add_text(slide, "Questions & Discussion", 1.0, 4.45,
             11.3, 0.5, 14, theme["secondary"], False, PP_ALIGN.CENTER)
    return slide


def generate_presentation(
    topic,
    slide_count=10,
    presentation_type="Educational",
    theme="Professional",
    output_path=None
):
    """
    Generate an editable .pptx file.

    Compatible interface:
    generate_presentation(topic, slide_count, presentation_type, theme, output_path)
    """
    topic = clean_topic(topic)

    try:
        slide_count = int(slide_count)
    except (TypeError, ValueError):
        slide_count = 10

    slide_count = max(3, min(slide_count, 40))

    if presentation_type not in PRESENTATION_TYPES:
        presentation_type = "Educational"

    if theme not in THEMES:
        theme = "Professional"

    colors = THEMES[theme]
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)

    prs.core_properties.title = topic
    prs.core_properties.subject = presentation_type
    prs.core_properties.author = "Agentic PPT Generator"

    content = make_content(topic, presentation_type)

    add_cover(prs, topic, presentation_type, colors)

    for slide_index in range(1, slide_count - 1):
        item = content[(slide_index - 1) % len(content)]
        family = choose_layout(topic, presentation_type, slide_index, content)

        # Rotate among layout styles belonging to the chosen family.
        matching = [name for name, fam in LAYOUTS if fam == family]
        layout_title = matching[(slide_index - 1) % len(matching)] if matching else family

        render_content_slide(
            prs,
            item["title"] if family != "divider" else layout_title,
            content,
            family,
            colors,
            slide_index + 1
        )

    add_closing(prs, topic, colors)

    if output_path is None:
        output_dir = Path(__file__).resolve().parents[2] / "generated"
        output_dir.mkdir(parents=True, exist_ok=True)
        safe_name = re.sub(r"[^A-Za-z0-9_-]+", "_", topic).strip("_")[:45]
        output_path = output_dir / f"{safe_name}_{uuid.uuid4().hex[:8]}.pptx"
    else:
        output_path = Path(output_path)
        output_path.parent.mkdir(parents=True, exist_ok=True)

    prs.save(str(output_path))
    return str(output_path)
