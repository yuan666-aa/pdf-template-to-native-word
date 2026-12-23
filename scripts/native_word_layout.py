"""Reusable native Word layout helpers; coordinates and lengths are in points."""
from math import isfinite
import re

from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt


def _element(tag, attributes):
    element = OxmlElement(tag)
    for key, value in attributes.items():
        element.set(qn(key), str(value))
    return element


def _remove(parent, tag):
    for child in parent.findall(qn(tag)):
        parent.remove(child)


def _twips(points):
    return round(points * 20)


def _border_size(width_pt):
    size = round(width_pt * 8)
    if not 2 <= size <= 96:
        raise ValueError("Border thickness must be from 0.25 to 12 points")
    return size


def _validate_color(color):
    if re.fullmatch(r"[0-9a-fA-F]{6}", color) is None:
        raise ValueError("Border color must be six hexadecimal digits")
    return color.upper()


def clear_page_frame(section):
    """Remove an inherited native page border from a section."""
    _remove(section._sectPr, "w:pgBorders")


def configure_page_frame(section, page_size, bounds, clearances=(5, 5, 5, 5),
                         width_pt=0.5, color="000000"):
    """Create a section page border from measured PDF frame center coordinates.

    page_size: (width, height)
    bounds: (left, top, right, bottom), measured from the top-left page corner
    clearances: (left, top, right, bottom) distances from frame to body text.
    The OOXML space attribute is an integer point length; calibrate after render.
    Footer and header settings are retained.
    """
    width, height = page_size
    left, top, right, bottom = bounds
    if not (0 < left < right < width and 0 < top < bottom < height):
        raise ValueError("Frame bounds must be ordered and inside the page")
    spaces = tuple(round(value) for value in clearances)
    if len(spaces) != 4 or any(not 0 <= value <= 31 for value in spaces):
        raise ValueError("Four clearances between 0 and 31 points are required")
    border_size = _border_size(width_pt)
    half_line = border_size / 16
    left_space, top_space, right_space, bottom_space = spaces
    margins = (
        left + left_space + half_line,
        top + top_space + half_line,
        width - right + right_space + half_line,
        height - bottom + bottom_space + half_line,
    )
    if margins[0] + margins[2] >= width or margins[1] + margins[3] >= height:
        raise ValueError("Frame and clearances leave no usable text area")
    section.page_width, section.page_height = Pt(width), Pt(height)
    section.left_margin, section.top_margin = Pt(margins[0]), Pt(margins[1])
    section.right_margin, section.bottom_margin = Pt(margins[2]), Pt(margins[3])

    color = _validate_color(color)
    clear_page_frame(section)
    borders = _element("w:pgBorders", {"w:offsetFrom": "text"})
    for edge, space in zip(("top", "left", "bottom", "right"),
                           (top_space, left_space, bottom_space, right_space)):
        borders.append(_element(f"w:{edge}", {
            "w:val": "single", "w:sz": border_size,
            "w:color": color, "w:space": space,
        }))
    section._sectPr.insert_element_before(
        borders, "w:lnNumType", "w:pgNumType", "w:cols", "w:formProt",
        "w:vAlign", "w:noEndnote", "w:titlePg", "w:docGrid", "w:sectPrChange",
    )


def configure_table_grid(table, widths, *, center=True, indent=0,
                         cell_margins=(0, 5.4, 0, 5.4),
                         borders=True, width_pt=0.5, color="000000"):
    """Size a native, unmerged Word table in points before merging cells.

    cell_margins use (top, right, bottom, left) order. Apply before merging,
    so columns can be mapped one-to-one. Set row heights separately and use
    AT_LEAST for user-fillable cells. The table uses collapsed, single borders.
    """
    if len(widths) != len(table.columns) or any(width <= 0 for width in widths):
        raise ValueError("Provide one positive width per unmerged column")
    if any(len({id(cell._tc) for cell in row.cells}) != len(widths) for row in table.rows):
        raise ValueError("Configure the table before merging cells")
    if len(cell_margins) != 4 or any(value < 0 for value in cell_margins):
        raise ValueError("Four nonnegative cell margins are required")

    color = _validate_color(color)
    border_size = _border_size(width_pt)
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER if center else WD_TABLE_ALIGNMENT.LEFT
    pr = table._tbl.tblPr
    for tag in ("w:tblCellSpacing", "w:tblInd", "w:tblBorders", "w:tblCellMar"):
        _remove(pr, tag)

    table_width = pr.find(qn("w:tblW"))
    table_width.set(qn("w:w"), str(_twips(sum(widths))))
    table_width.set(qn("w:type"), "dxa")
    if not center:
        pr.insert_element_before(
            _element("w:tblInd", {"w:w": _twips(indent), "w:type": "dxa"}),
            "w:tblBorders", "w:shd", "w:tblLayout", "w:tblCellMar", "w:tblLook",
        )

    native_borders = _element("w:tblBorders", {})
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        native_borders.append(_element(f"w:{edge}", {
            "w:val": "single" if borders else "nil",
            "w:sz": border_size, "w:color": color,
        }))
    pr.insert_element_before(native_borders, "w:shd", "w:tblLayout",
                             "w:tblCellMar", "w:tblLook")

    margins = _element("w:tblCellMar", {})
    top, right, bottom, left = cell_margins
    for edge, amount in (("top", top), ("left", left), ("bottom", bottom), ("right", right)):
        margins.append(_element(f"w:{edge}", {
            "w:w": _twips(amount), "w:type": "dxa",
        }))
    pr.insert_element_before(margins, "w:tblLook")

    for column, width in zip(table.columns, widths):
        column.width = Pt(width)
    for row in table.rows:
        for cell, width in zip(row.cells, widths):
            cell.width = Pt(width)


def fit_picture_size(source_size, max_width, max_height):
    """Return (width_pt, height_pt, scale), preserving aspect and native size.

    Bounds describe the space available to the image itself, after reserving
    any caption, paragraph leading, and cell padding. Never upscale.
    """
    width, height = source_size
    if any(not isfinite(value) or value <= 0
           for value in (width, height, max_width, max_height)):
        raise ValueError("Picture size and both available dimensions must be positive")
    scale = min(1.0, max_width / width, max_height / height)
    return width * scale, height * scale, scale


def add_fitted_picture(paragraph, image_path, source_size, *, max_width,
                       max_height, remaining_height=None, min_scale=0.75):
    """Insert an inline image in its own paragraph without clipping.

    Use a normal flowing body paragraph. If a picture fits a full continuation
    page but not the space left on the current page, start a new page. A caller
    working inside a fixed first-page or grading table should instead put the
    picture into the continuation section. Reject a too-small fit for review.
    """
    if paragraph.text.strip() or paragraph._p.xpath(".//w:drawing | .//w:object"):
        raise ValueError("Use a dedicated, empty picture paragraph")
    if not 0 < min_scale <= 1:
        raise ValueError("min_scale must be greater than zero and at most one")
    if remaining_height is not None and (not isfinite(remaining_height) or remaining_height < 0):
        raise ValueError("remaining_height must be nonnegative")
    width, height, scale = fit_picture_size(source_size, max_width, max_height)
    if scale < min_scale:
        raise ValueError("Picture needs a larger page area or a reviewed, safe split")
    if remaining_height is not None and height > remaining_height:
        if paragraph._p.xpath("ancestor::w:tc"):
            raise ValueError("Place the picture in a continuation section outside the table")
        paragraph.paragraph_format.page_break_before = True
    paragraph.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    paragraph.paragraph_format.keep_together = True
    return paragraph.add_run().add_picture(str(image_path), width=Pt(width), height=Pt(height))

