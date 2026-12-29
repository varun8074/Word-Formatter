import json
import re

from io import BytesIO
from pathlib import Path

from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

from docxcompose.composer import Composer



# ==========================================
# 1. LOAD CONFIGURATION
# ==========================================

BASE_DIR = Path(__file__).resolve().parent.parent

CONFIG_PATH = (
    BASE_DIR / "formats" / "jsst_template_config.json"
)

TEMPLATE_PATH = (
    BASE_DIR / "formats" / "JSST_Manuscript_Template.docx"
)


def load_format_config():

    with open(CONFIG_PATH, "r", encoding="utf-8") as file:
        return json.load(file)


# ==========================================
# 2. LOAD MASTER TEMPLATE
# ==========================================

def load_master_template():

    if not TEMPLATE_PATH.exists():
        raise FileNotFoundError(
            "JSST manuscript template not found."
        )

    document = Document(str(TEMPLATE_PATH))

    # Remove template body content while
    # retaining section properties.
    body = document.element.body

    for element in list(body):

        if element.tag != qn("w:sectPr"):
            body.remove(element)

    return document


# ==========================================
# 3. PARAGRAPH ALIGNMENT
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
# 4. APPLY FONT AND PARAGRAPH FORMATTING
# ==========================================

def apply_format(paragraph, settings):

    paragraph.alignment = get_alignment(
        settings.get("alignment", "left")
    )

    pf = paragraph.paragraph_format

    pf.line_spacing = settings.get(
        "line_spacing", 1.5
    )

    pf.space_before = Pt(
        settings.get("space_before", 0)
    )

    pf.space_after = Pt(
        settings.get("space_after", 6)
    )

    font_name = settings.get(
        "font_name", "Times New Roman"
    )

    font_size = settings.get("font_size", 11)

    for run in paragraph.runs:

        run.font.name = font_name
        run.font.size = Pt(font_size)

        # Preserve existing emphasis unless
        # explicitly overridden.
        if "bold" in settings:
            run.font.bold = settings["bold"]

        if "italic" in settings:
            run.font.italic = settings["italic"]

        rpr = run._element.get_or_add_rPr()
        fonts = rpr.rFonts

        if fonts is not None:

            fonts.set(qn("w:ascii"), font_name)
            fonts.set(qn("w:hAnsi"), font_name)
            fonts.set(qn("w:eastAsia"), font_name)
            fonts.set(qn("w:cs"), font_name)


# ==========================================
# 5. PAGE SETUP
# ==========================================

def format_page(document, config):

    page = config["page_setup"]
    margins = page["margins_inches"]

    for section in document.sections:

        section.page_width = Inches(
            page["width_inches"]
        )

        section.page_height = Inches(
            page["height_inches"]
        )

        section.top_margin = Inches(
            margins["top"]
        )

        section.bottom_margin = Inches(
            margins["bottom"]
        )

        section.left_margin = Inches(
            margins["left"]
        )

        section.right_margin = Inches(
            margins["right"]
        )

        section.header_distance = Inches(
            page["header_distance_inches"]
        )

        section.footer_distance = Inches(
            page["footer_distance_inches"]
        )


# ==========================================
# 6. IDENTIFY PARAGRAPH TYPE
# ==========================================

def identify_paragraph(paragraph, config):

    text = paragraph.text.strip()
    lower_text = text.lower()

    style_name = (
        paragraph.style.name or ""
    ).lower()

    # Manuscript title
    if style_name == "title":
        return "title"

    # Article type
    if lower_text.startswith("article type:"):
        return "article_type"

    # Abstract heading
    if lower_text in ("abstract", "abstract:"):
        return "abstract_heading"

    # Keywords
    if lower_text.startswith(
        ("keywords", "key words", "index terms")
    ):
        return "keywords"

    # Research highlights
    if lower_text.startswith("research highlights"):
        return "heading_1"

    # Figure captions
    if re.match(
        r"^(figure|fig\.?)\s*\d+",
        lower_text
    ):
        return "figure_caption"

    # Table captions
    if re.match(
        r"^table\s*\d+",
        lower_text
    ):
        return "table_caption"

    # Remove section numbering
    clean_text = re.sub(
        r"^\d+[.)]?\s+",
        "",
        lower_text
    )

    # Main section headings
    for section in config["sections"]:

        if clean_text == section.lower():
            return "heading_1"

    # References
    if lower_text in ("references", "bibliography"):
        return "heading_1"

    # Numbered subheadings
    if re.match(
        r"^\d+\.\d+\.\d+",
        lower_text
    ):
        return "heading_3"

    if re.match(
        r"^\d+\.\d+",
        lower_text
    ):
        return "heading_2"

    # Word heading styles
    if style_name == "heading 1":
        return "heading_1"

    if style_name == "heading 2":
        return "heading_2"

    if style_name == "heading 3":
        return "heading_3"

    # Editorial declarations
    for declaration in config["declarations"]:

        if lower_text.startswith(declaration.lower()):
            return "declaration"

    return "body"


# ==========================================
# 7. GET FORMATTING SETTINGS
# ==========================================

def get_format_settings(paragraph_type, config):

    typography = config["typography"]
    heading = config["heading_format"]

    # Default body formatting
    settings = {
        "font_name": typography["font_family"],
        "font_size": typography["body_size_pt"],
        "alignment": typography["body_alignment"],
        "line_spacing": typography["line_spacing"],
        "space_before": 0,
        "space_after": 6
    }

    # --------------------------------------
    # TITLE
    # --------------------------------------

    if paragraph_type == "title":

        settings.update({
            "font_size": typography["title_size_pt"],
            "bold": typography["title_bold"],
            "alignment": "justify",
            "space_before": 10,
            "space_after": 8
        })

    # --------------------------------------
    # ARTICLE TYPE
    # --------------------------------------

    elif paragraph_type == "article_type":

        settings.update({
            "font_size": typography["article_type_size_pt"],
            "alignment": "left",
            "space_after": 6
        })

    # --------------------------------------
    # AUTHOR AFFILIATION
    # --------------------------------------

    elif paragraph_type == "author_affiliation":

        settings.update({
            "font_size":
                typography["author_affiliation_size_pt"],
            "alignment": "left",
            "space_after": 3
        })

    # --------------------------------------
    # AUTHOR NAME
    # --------------------------------------

    elif paragraph_type == "author_name":

        settings.update({
            "font_size": typography["body_size_pt"],
            "bold": True,
            "alignment": "left",
            "space_after": 4
        })

    # --------------------------------------
    # MAIN HEADINGS
    # --------------------------------------

    elif paragraph_type in (
        "heading_1",
        "abstract_heading"
    ):

        settings.update({
            "font_size": typography["main_heading_size_pt"],
            "bold": typography["main_heading_bold"],
            "alignment": "justify",
            "space_before":
                heading["main_space_before_pt"],
            "space_after":
                heading["main_space_after_pt"]
        })

    # --------------------------------------
    # SUBHEADINGS
    # --------------------------------------

    elif paragraph_type in (
        "heading_2",
        "heading_3"
    ):

        settings.update({
            "font_size": typography["body_size_pt"],
            "bold": typography["subheading_bold"],
            "alignment": "justify",
            "space_before":
                heading["subheading_space_before_pt"],
            "space_after":
                heading["subheading_space_after_pt"]
        })

    # --------------------------------------
    # KEYWORDS
    # --------------------------------------

    elif paragraph_type == "keywords":

        settings.update({
            "alignment": "left",
            "space_before": 6,
            "space_after": 6
        })

    # --------------------------------------
    # TABLE CAPTION
    # --------------------------------------

    elif paragraph_type == "table_caption":

        settings.update({
            "alignment": "justify",
            "space_before": 8,
            "space_after": 4
        })

    # --------------------------------------
    # FIGURE CAPTION
    # --------------------------------------

    elif paragraph_type == "figure_caption":

        settings.update({
            "alignment": "justify",
            "space_before": 4,
            "space_after": 8
        })

    # --------------------------------------
    # DECLARATIONS
    # --------------------------------------

    elif paragraph_type == "declaration":

        settings.update({
            "space_before": 6,
            "space_after": 6
        })

    return settings


# ==========================================
# 8. FORMAT REFERENCES
# ==========================================

def format_reference(paragraph, config):

    typography = config["typography"]

    settings = {
        "font_name": typography["font_family"],
        "font_size": typography["body_size_pt"],
        "alignment": "left",
        "line_spacing": typography["line_spacing"],
        "space_before": 0,
        "space_after": 6
    }

    apply_format(paragraph, settings)

    indent = Inches(
        config["references"]["hanging_indent_inches"]
    )

    paragraph.paragraph_format.left_indent = indent

    paragraph.paragraph_format.first_line_indent = -indent


# ==========================================
# 9. FORMAT MANUSCRIPT PARAGRAPHS
# ==========================================

def format_manuscript(document, config):

    title_found = False
    references_started = False
    abstract_started = False

    for paragraph in document.paragraphs:

        text = paragraph.text.strip()

        if not text:
            continue

        lower_text = text.lower()

        paragraph_type = identify_paragraph(
            paragraph,
            config
        )

        # Detect title
        if paragraph_type == "title":
            title_found = True

        # Fallback title detection
        if not title_found:

            if paragraph_type == "body":

                if not lower_text.startswith(
                    "article type:"
                ):

                    paragraph_type = "title"
                    title_found = True

        # Abstract detection
        if paragraph_type == "abstract_heading":
            abstract_started = True

        if paragraph_type == "keywords":
            abstract_started = False

        # Reference section
        if lower_text in (
            "references",
            "bibliography"
        ):

            references_started = True

            settings = get_format_settings(
                "heading_1",
                config
            )

            apply_format(paragraph, settings)

            continue

        if references_started:

            format_reference(
                paragraph,
                config
            )

            continue

        settings = get_format_settings(
            paragraph_type,
            config
        )

        apply_format(paragraph, settings)

        # Keep headings with next paragraph
        if paragraph_type in (
            "title",
            "heading_1",
            "heading_2",
            "heading_3",
            "abstract_heading"
        ):

            paragraph.paragraph_format.keep_with_next = True

        # Keep table caption with table
        if paragraph_type == "table_caption":

            paragraph.paragraph_format.keep_with_next = True


# ==========================================
# 10. THREE-LINE TABLE BORDERS
# ==========================================

def set_cell_border(cell, **kwargs):

    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()

    borders = tc_pr.first_child_found_in(
        "w:tcBorders"
    )

    if borders is None:

        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)

    for edge, attributes in kwargs.items():

        tag = "w:" + edge

        element = borders.find(qn(tag))

        if element is None:

            element = OxmlElement(tag)
            borders.append(element)

        for key, value in attributes.items():

            element.set(
                qn("w:" + key),
                str(value)
            )


def apply_three_line_table(table):

    # Remove existing table-level borders
    tbl_pr = table._tbl.tblPr

    old_borders = tbl_pr.find(
        qn("w:tblBorders")
    )

    if old_borders is not None:
        tbl_pr.remove(old_borders)

    borders = OxmlElement("w:tblBorders")

    for edge in (
        "top",
        "bottom",
        "left",
        "right",
        "insideH",
        "insideV"
    ):

        element = OxmlElement("w:" + edge)

        element.set(qn("w:val"), "nil")

        borders.append(element)

    tbl_pr.append(borders)

    total_rows = len(table.rows)

    for row_index, row in enumerate(table.rows):

        for cell in row.cells:

            # Remove individual cell borders
            set_cell_border(
                cell,
                top={"val": "nil"},
                bottom={"val": "nil"},
                left={"val": "nil"},
                right={"val": "nil"}
            )

            # Top line and header separator
            if row_index == 0:

                set_cell_border(
                    cell,
                    top={
                        "val": "single",
                        "sz": "12",
                        "color": "000000"
                    },
                    bottom={
                        "val": "single",
                        "sz": "6",
                        "color": "000000"
                    }
                )

            # Bottom line
            if row_index == total_rows - 1:

                set_cell_border(
                    cell,
                    bottom={
                        "val": "single",
                        "sz": "12",
                        "color": "000000"
                    }
                )


# ==========================================
# 11. FORMAT TABLES
# ==========================================

def format_tables(document, config):

    typography = config["typography"]

    settings = {
        "font_name": typography["font_family"],
        "font_size": typography["body_size_pt"],
        "alignment": "left",
        "line_spacing": 1.0,
        "space_before": 0,
        "space_after": 3
    }

    for table in document.tables:

        table.autofit = True

        apply_three_line_table(table)

        for row_index, row in enumerate(table.rows):

            for cell in row.cells:

                for paragraph in cell.paragraphs:

                    apply_format(
                        paragraph,
                        settings
                    )

                    # Bold table header
                    if row_index == 0:

                        for run in paragraph.runs:
                            run.font.bold = True


# ==========================================
# 12. FORMAT DOCUMENT IMAGES
# ==========================================

def format_images(document):

    for paragraph in document.paragraphs:

        drawings = paragraph._element.xpath(
            ".//w:drawing"
        )

        if drawings:

            paragraph.alignment = (
                WD_ALIGN_PARAGRAPH.CENTER
            )

            paragraph.paragraph_format.space_before = Pt(6)

            paragraph.paragraph_format.space_after = Pt(3)

            paragraph.paragraph_format.keep_with_next = True


# ==========================================
# 13. VALIDATE MANUSCRIPT
# ==========================================

def validate_manuscript(document, config):

    warnings = []

    full_text = "\n".join(
        paragraph.text.strip()
        for paragraph in document.paragraphs
    ).lower()

    # Required sections
    for section in config["sections"]:

        if section.lower() not in full_text:

            warnings.append(
                f"Missing section: {section}"
            )

    # Mandatory declarations
    for declaration in config["declarations"]:

        if declaration.lower() not in full_text:

            warnings.append(
                f"Missing declaration: {declaration}"
            )

    return warnings


# ==========================================
# 14. IMPORT MANUSCRIPT INTO TEMPLATE
# ==========================================

def merge_with_template(content):

    # Load author's manuscript
    source_document = Document(
        BytesIO(content)
    )

    # Load JSST master template
    master_document = load_master_template()

    # Import manuscript content, including
    # supported images and relationships.
    composer = Composer(master_document)

    composer.append(source_document)

    return composer.doc


# ==========================================
# 15. PROCESS MANUSCRIPT
# ==========================================

def process_manuscript(
    content: bytes,
    filename: str
):

    # Load JSON configuration
    config = load_format_config()

    # Merge manuscript with JSST template
    document = merge_with_template(content)

    # Apply page formatting
    format_page(document, config)

    # Format paragraphs
    format_manuscript(document, config)

    # Format tables
    format_tables(document, config)

    # Format images
    format_images(document)

    # Validate manuscript
    warnings = validate_manuscript(
        document,
        config
    )

    for warning in warnings:
        print(f"WARNING: {warning}")

    # Save formatted manuscript
    output_file = BytesIO()

    document.save(output_file)

    output_file.seek(0)

    # Generate output filename
    original_name = Path(filename).stem

    output_name = (
        f"JSST_Formatted_{original_name}.docx"
    )

    return output_file, output_name