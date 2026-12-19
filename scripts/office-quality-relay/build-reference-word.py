import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor


def element(name, **attributes):
    node = OxmlElement(f"w:{name}")
    for key, value in attributes.items():
        node.set(qn(f"w:{key}"), str(value))
    return node


def add_numbering(document, numbering_format):
    numbering = document.part.numbering_part.element
    abstract_id = max(int(n.get(qn("w:abstractNumId"))) for n in numbering.findall(qn("w:abstractNum"))) + 1
    definition = element("abstractNum", abstractNumId=abstract_id)
    definition.append(element("multiLevelType", val="multilevel" if numbering_format == "decimal" else "singleLevel"))
    levels = [("decimal", "%1."), ("lowerLetter", "%2.")] if numbering_format == "decimal" else [("bullet", "•")]
    for index, (kind, label) in enumerate(levels):
        level = element("lvl", ilvl=index)
        for tag, value in [("start", 1), ("numFmt", kind), ("lvlText", label), ("lvlJc", "left")]:
            level.append(element(tag, val=value))
        properties = element("pPr")
        properties.append(element("ind", left=270 + index * 270, hanging=240))
        level.append(properties)
        definition.append(level)
    numbering.find(qn("w:num")).addprevious(definition)
    return numbering.add_num(abstract_id).numId


def add_table(document, block):
    rows = [block["columns"], *block["rows"]]
    widths = [3.0, 2.15, 1.65]
    table = document.add_table(rows=len(rows), cols=len(widths))
    table.autofit = False
    properties = table._tbl.tblPr
    borders = element("tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        borders.append(element(edge, val="single", sz=4, color="D9D9D9"))
    properties.insert_element_before(borders, "w:tblLayout")
    margins = element("tblCellMar")
    for edge, width in [("top", 86), ("left", 135), ("bottom", 86), ("right", 135)]:
        margins.append(element(edge, w=width, type="dxa"))
    properties.insert_element_before(margins, "w:tblLook")
    table.rows[0]._tr.get_or_add_trPr().append(element("tblHeader"))
    for column, width in zip(table.columns, widths, strict=True):
        column.width = Inches(width)
    for index, values in enumerate(rows):
        for col, value in enumerate(values):
            cell = table.cell(index, col)
            cell.width = Inches(widths[col])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            fill = "DCE8EF" if index == 0 else ("F6F8F9" if index % 2 == 0 else "FFFFFF")
            cell._tc.get_or_add_tcPr().insert_element_before(element("shd", val="clear", fill=fill), "w:vAlign")
            paragraph = cell.paragraphs[0]
            paragraph.paragraph_format.space_after = Pt(0)
            if col == 2:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            paragraph.add_run(value).bold = index == 0


def build(source, destination):
    document = Document()
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = section.right_margin = Inches(0.85)
    section.top_margin = Inches(0.86)
    section.bottom_margin = Inches(0.73)
    section.header_distance = section.footer_distance = Inches(0.39)
    document.core_properties.title = source["title"]
    document.core_properties.language = source["lang"]
    zoom = document.settings.element.find(qn("w:zoom"))
    zoom.set(qn("w:percent"), "100")

    for name, size, before, after in [
        ("Normal", 11, 0, 6), ("Title", 29, 0, 3), ("Subtitle", 12, 0, 13),
        ("Heading 1", 14, 11, 4), ("Heading 2", 12, 10, 4),
        ("Header", 9, 0, 0), ("Footer", 9, 0, 0),
    ]:
        style = document.styles[name]
        style.font.name = "Arial"
        style.font.size = Pt(size)
        style.font.color.rgb = RGBColor.from_string("000000" if name != "Footer" else "4F5962")
        style.font.bold = name in ("Title", "Heading 1", "Heading 2")
        style.font.italic = False
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)
        style.paragraph_format.line_spacing = 1.12
        if name == "Title":
            for border in style.element.findall(".//" + qn("w:pBdr")):
                border.getparent().remove(border)

    header = section.header.paragraphs[0]
    header.text = source["header"]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    section.footer.paragraphs[0].text = source["footer"]
    document.add_paragraph(source["title"], "Title")
    document.add_paragraph(source["subtitle"], "Subtitle")
    numbering = {"number": add_numbering(document, "decimal"), "bullet": add_numbering(document, "bullet")}

    for block in source["blocks"]:
        match block["kind"]:
            case "heading":
                document.add_heading(block["text"], block["level"])
            case "paragraph":
                paragraph = document.add_paragraph()
                value = block["text"]
                for run in [value] if isinstance(value, str) else value:
                    if isinstance(run, str):
                        paragraph.add_run(run)
                    else:
                        paragraph.add_run(run["text"]).bold = run["bold"]
            case "table":
                add_table(document, block)
            case "list":
                for item in block["items"]:
                    text, depth = (item, 0) if isinstance(item, str) else (item["text"], item["level"])
                    paragraph = document.add_paragraph(text)
                    paragraph.paragraph_format.space_after = Pt(3)
                    properties = paragraph._p.get_or_add_pPr().get_or_add_numPr()
                    properties.get_or_add_ilvl().val = depth
                    properties.get_or_add_numId().val = numbering[block["style"]]

    document.save(destination)


if __name__ == "__main__":
    source, destination = map(Path, sys.argv[1:])
    build(json.loads(source.read_text())["expensePolicy"]["content"], destination)
