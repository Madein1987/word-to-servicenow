"""Projection des cellules et des propriétés explicites de word/document.xml."""

from dataclasses import dataclass, field
from xml.etree import ElementTree as ET

from wordml import W, NS, integer, prop, rgb, styled


def width(node):
    if node is None:
        return ""
    raw = node.get(W + "w", "")
    kind = node.get(W + "type", "dxa")
    if kind == "dxa" and raw.isdigit():
        return f"{int(raw) / 20:g}pt"
    if kind == "pct":
        if raw.isdigit():
            return f"{int(raw) / 50:g}%"
        if raw.endswith("%") and raw[:-1].replace(".", "", 1).isdigit():
            return raw
    return ""


def border(node):
    kind = node.get(W + "val")
    if kind in {"none", "nil"}:
        return "none"
    pattern = {"single": "solid", "double": "double", "dotted": "dotted", "dashed": "dashed",
               "thick": "solid", "dashSmallGap": "dashed", "dotDash": "dashed", "triple": "double"}.get(kind)
    if not pattern:
        return ""
    size = node.get(W + "sz", "")
    color = rgb(node.get(W + "color", ""))
    return " ".join(x for x in (f"{int(size)/8:g}pt" if size.isdigit() else "", pattern, color) if x)


def sides(node, path):
    result = {}
    if node is not None:
        for side in node.findall(path + "/*", NS):
            name = side.tag.split("}")[-1]
            result[{"start": "left", "end": "right"}.get(name, name)] = side
    return result


def compact_borders(css):
    names = ["border-" + side for side in ("top", "right", "bottom", "left")]
    if all(name in css for name in names) and len({css[name] for name in names}) == 1:
        css["border"] = css[names[0]]
        for name in names:
            del css[name]
    return css


@dataclass
class Cell:
    col: int
    row: int
    cols: int
    rows: int = 1
    sources: list = field(default_factory=list)


def layout(rows):
    matrix = []
    vertical = {}
    ncols = 0
    for i, row in enumerate(rows):
        col = integer(prop(row, "w:trPr/w:gridBefore"))
        line = []
        if col:
            line.append(Cell(0, i, col))
        next_vertical = {}
        horizontal = None
        for tc in row.findall(W + "tc"):
            span = max(1, integer(prop(tc, "w:tcPr/w:gridSpan"), 1))
            vm = tc.find("w:tcPr/w:vMerge", NS)
            hm = tc.find("w:tcPr/w:hMerge", NS)
            prior = vertical.get((col, span))
            if vm is not None and vm.get(W + "val", "continue") == "continue" and prior:
                cell = prior
                cell.rows += 1
            elif hm is not None and hm.get(W + "val", "continue") == "continue" and horizontal:
                cell = horizontal
                cell.cols += span
            else:
                cell = Cell(col, i, span)
                line.append(cell)
            if vm is not None:
                next_vertical[col, span] = cell
            horizontal = cell if hm is not None else None
            cell.sources.append(tc)
            col += span
        after = integer(prop(row, "w:trPr/w:gridAfter"))
        if after:
            line.append(Cell(col, i, after))
        ncols = max(ncols, col + after)
        vertical = next_vertical
        matrix.append(line)
    return matrix, ncols


def table_html(table, render_blocks):
    props = table.find(W + "tblPr")
    outer = sides(props, "w:tblBorders")
    base_margins = sides(props, "w:tblCellMar")
    css = {}
    table_width = width(table.find("w:tblPr/w:tblW", NS))
    if table_width:
        css["width"] = table_width
    align = prop(props, "w:jc")
    if align in {"right", "end", "center"}:
        css["margin-left"] = "auto"
    if align == "center":
        css["margin-right"] = "auto"
    spacing = width(table.find("w:tblPr/w:tblCellSpacing", NS))
    if spacing and spacing != "0pt":
        css["border-spacing"] = spacing
    elif outer or table.find(".//w:tcBorders", NS) is not None:
        css["border-collapse"] = "collapse"
    fill = rgb(prop(props, "w:shd", "fill"))
    if fill:
        css["background-color"] = fill
    for side in ("top", "bottom", "left", "right"):
        if side in outer and border(outer[side]):
            css["border-" + side] = border(outer[side])
    result = styled(ET.Element("table"), compact_borders(css))
    grid = table.findall("w:tblGrid/w:gridCol", NS)
    if grid:
        cols = ET.SubElement(result, "colgroup")
        for g in grid:
            col = ET.SubElement(cols, "col")
            size = width(g)
            if size:
                styled(col, {"width": size})
    rows = table.findall(W + "tr")
    matrix, count = layout(rows)
    for row_no, line in enumerate(matrix):
        tr = ET.SubElement(result, "tr")
        for cell in line:
            td = ET.SubElement(tr, "td")
            if cell.cols > 1:
                td.set("colspan", str(cell.cols))
            if cell.rows > 1:
                td.set("rowspan", str(cell.rows))
            if not cell.sources:
                continue
            tc = cell.sources[0]
            css = {}
            size = width(tc.find("w:tcPr/w:tcW", NS))
            if size:
                css["width"] = size
            fill = rgb(prop(tc, "w:tcPr/w:shd", "fill"))
            if fill:
                css["background-color"] = fill
            align = prop(tc, "w:tcPr/w:vAlign")
            if align in {"top", "center", "bottom"}:
                css["vertical-align"] = "middle" if align == "center" else align
            local = sides(tc, "w:tcPr/w:tcBorders")
            defaults = {"left": "left" if cell.col == 0 else "insideV",
                        "right": "right" if cell.col + cell.cols == count else "insideV",
                        "top": "top" if row_no == 0 else "insideH",
                        "bottom": "bottom" if row_no + cell.rows == len(rows) else "insideH"}
            for side, fallback in defaults.items():
                rule = local.get(side, outer.get(fallback))
                if rule is not None and border(rule):
                    css["border-" + side] = border(rule)
            for side, margin in (base_margins | sides(tc, "w:tcPr/w:tcMar")).items():
                size = width(margin)
                if side in defaults and size:
                    css["padding-" + side] = size
            styled(td, compact_borders(css))
            for i, source in enumerate(cell.sources):
                if i == 0 or any(n.tag in {W+"t", W+"tbl", W+"drawing", W+"pict"} for n in source.iter()):
                    render_blocks(source, td)
    return result
