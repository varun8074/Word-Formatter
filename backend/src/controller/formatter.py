import json

from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


# ==========================================
# 1. LOAD JSON CONFIGURATION
# ==========================================

import json
from pathlib import Path


def load_format_config():

    config_path = (
        Path(__file__).parent.parent
        / "formats"
        / "format_manuscript.json"
    )

    with open(config_path, "r", encoding="utf-8") as file:
        config = json.load(file)

    return config


# ==========================================
# 2. PARAGRAPH ALIGNMENT
# ==========================================

def get_alignment(alignment):

    alignment_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY
    }

    return alignment_map.get(
        alignment.lower(),
        WD_ALIGN_PARAGRAPH.LEFT
    )


# ==========================================
# 3. APPLY TEXT FORMATTING
# ==========================================

def apply_format(paragraph, settings):

    paragraph.alignment = get_alignment(
        settings.get("alignment", "left")
    )

    paragraph_format = paragraph.paragraph_format

    if "line_spacing" in settings:
        paragraph_format.line_spacing = settings["line_spacing"]

    if "space_before" in settings:
        paragraph_format.space_before = Pt(
            settings["space_before"]
        )

    if "space_after" in settings:
        paragraph_format.space_after = Pt(
            settings["space_after"]
        )

    for run in paragraph.runs:

        run.font.name = settings.get(
            "font_name",
            "Times New Roman"
        )

        run.font.size = Pt(
            settings.get("font_size", 11)
        )

        run.font.bold = settings.get("bold", False)

        run.font.italic = settings.get("italic", False)

        # Ensure consistent font across Word character sets
        fonts = run._element.get_or_add_rPr().rFonts

        fonts.set(qn("w:eastAsia"), run.font.name)
        fonts.set(qn("w:cs"), run.font.name)


# ==========================================
# 4. PAGE FORMATTING
# ==========================================

def format_page(document, config):

    page = config["page"]

    for section in document.sections:

        section.page_width = Cm(page["width"])

        section.page_height = Cm(page["height"])

        section.top_margin = Cm(page["top_margin"])

        section.bottom_margin = Cm(page["bottom_margin"])

        section.left_margin = Cm(page["left_margin"])

        section.right_margin = Cm(page["right_margin"])


# ==========================================
# 5. IDENTIFY PARAGRAPH TYPE
# ==========================================

def identify_paragraph(paragraph):

    text = paragraph.text.strip().lower()

    style_name = paragraph.style.name.lower()

    # Title
    if style_name == "title":
        return "title"

    # Abstract
    if text.startswith("abstract"):
        return "abstract"

    # Keywords
    if text.startswith(("keywords", "key words", "index terms")):
        return "keywords"

    # Figure caption
    if text.startswith(("fig.", "fig ", "figure ")):
        return "figure_caption"

    # Table caption
    if text.startswith("table "):
        return "table_caption"

    # Heading styles
    if style_name == "heading 1":
        return "heading_1"

    if style_name == "heading 2":
        return "heading_2"

    if style_name == "heading 3":
        return "heading_3"

    # References heading
    if text in ("references", "bibliography"):
        return "heading_1"

    # Default body text
    return "body"


# ==========================================
# 6. FORMAT MANUSCRIPT PARAGRAPHS
# ==========================================

def format_manuscript(document, config):

    for paragraph in document.paragraphs:

        if not paragraph.text.strip():
            continue

        paragraph_type = identify_paragraph(paragraph)

        settings = config.get(
            paragraph_type,
            config["body"]
        )

        apply_format(paragraph, settings)


# ==========================================
# 7. FORMAT TABLES
# ==========================================

def format_tables(document, config):

    settings = config["table"]

    for table in document.tables:

        for row in table.rows:

            for cell in row.cells:

                for paragraph in cell.paragraphs:

                    apply_format(paragraph, settings)


# ==========================================
# 8. PROCESS MANUSCRIPT
# ==========================================

def process_manuscript(content: bytes, filename: str):

    # Load formatting parameters
    config = load_format_config()

    # Read uploaded manuscript
    input_file = BytesIO(content)

    document = Document(input_file)

    # Apply page formatting
    format_page(document, config)

    # Apply paragraph formatting
    format_manuscript(document, config)

    # Apply table formatting
    format_tables(document, config)

    # Create output file
    output_file = BytesIO()

    document.save(output_file)

    output_file.seek(0)

    # Generate formatted filename
    original_name = Path(filename).stem

    journal_name = config["journal_abbreviation"]

    output_name = f"{journal_name}_Formatted_{original_name}.docx"

    return output_file, output_name