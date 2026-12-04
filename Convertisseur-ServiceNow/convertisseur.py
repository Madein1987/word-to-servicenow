"""Conversion du corps d’un DOCX en fragment HTML pour la base de connaissances."""

from dataclasses import dataclass
from pathlib import Path
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile, BadZipFile

from tableaux import border, sides, table_html
from wordml import (NS, W, PICTURE, Source, append, blocks, integer, key,
                    paragraph_content, prop, rgb, styled, wrapped)

STYLE = "<style>\ntd {\n  padding: 6px;\n}\n</style>"
ICON_BASE = "https://static.desjardins.com/fw/dsd/assets/1.24.0/icons/svg/alertes_rempli_"
BOXES = {
    "attention": ("rgb(255, 227, 135)", "rgb(173, 132, 5)", "rgb(68, 53, 7)", "attention"),
    "securite": ("rgb(253, 216, 216)", "rgb(213, 106, 100)", "rgb(150, 14, 2)", "avertissement"),
    "referencedag": ("rgb(169, 208, 142)", "rgb(112, 173, 71)", "rgb(0, 0, 0)", ""),
    "modeautonome": ("rgb(213, 228, 230)", "rgb(196, 216, 219)", "rgb(0, 0, 0)", "attention"),
}
STEP = re.compile(r"^\s*(\d+(?:\.\d+)+[.)]?|\d+[.)])\s+")


class ErreurConversion(ValueError):
    pass


@dataclass(frozen=True)
class Resultat:
    html: str
    tiroirs: int
    tableaux: int
    images: int
    avertissements: tuple


def image_panel(caption=()):
    details = ET.Element("details")
    summary = ET.SubElement(details, "summary", {"style": "padding-left: 40px;"})
    under = ET.SubElement(summary, "span", {"style": "text-decoration: underline;"})
    label = ET.SubElement(under, "span", {"style": "color: #0000ff; text-decoration: underline;"})
    append(label, caption or ["Voir image"])
    ET.SubElement(details, "p").text = "IMAGE"
    return details


def put_content(parent, parts, tag="p", css=None):
    """Fractionne au droit de chaque image pour garder l’ordre texte / image."""
    group = []
    for part in parts:
        if part is PICTURE:
            if group:
                parent.append(styled(wrapped(tag, group), css or {}))
                group = []
            parent.append(image_panel())
            ET.SubElement(parent, "p").text = "\u00a0"
        else:
            group.append(part)
    if group or not parts:
        parent.append(styled(wrapped(tag, group), css or {}))


def new_box(parent, name, level):
    style = {"padding": "8px"}
    if name == "informations":
        style.update({"background-color": "#e6e7e8", "margin": "8px 32px", "border": "8px"})
        if level > 0:
            style["margin-left"] = f"{40 * (level + 1)}px"
        return styled(ET.SubElement(parent, "div"), style)
    bg, line, color, icon = BOXES[name]
    style.update({"background-color": bg, "border-radius": "8px", "border": "2px solid " + line, "color": color})
    if icon:
        style["display"] = "flex"
    style["margin"] = "8px 0px"
    box = styled(ET.SubElement(parent, "div"), style)
    if icon:
        ET.SubElement(box, "img", {"style": "margin: 8px; fill: rgb(150, 14, 2);",
                                   "src": ICON_BASE + icon + ".svg", "width": "16", "height": "16", "alt": ""})
    return ET.SubElement(box, "div")


def paragraph_style(p):
    return key(prop(p, "w:pPr/w:pStyle"))


def indentation(p):
    return max(0, integer(prop(p, "w:pPr/w:ind", "start") or prop(p, "w:pPr/w:ind", "left")))


def paragraph_css(p):
    css = {}
    alignment = prop(p, "w:pPr/w:jc")
    if alignment in {"left", "right", "center", "both", "start", "end"}:
        css["text-align"] = "justify" if alignment == "both" else alignment
    if indentation(p):
        css["padding-left"] = f"{indentation(p) / 15:g}px"
    fill = rgb(prop(p, "w:pPr/w:shd", "fill"))
    if fill:
        css["background-color"] = fill
    for side, rule in sides(p, "w:pPr/w:pBdr").items():
        if side in {"left", "right", "top", "bottom"} and border(rule):
            css["border-" + side] = border(rule)
    return css


@dataclass
class ListFrame:
    level: int
    identity: tuple
    node: ET.Element
    last: ET.Element


class ListWriter:
    def __init__(self, converter):
        self.converter = converter
        self.frames = []
        self.indents = {}

    def clear(self):
        self.frames.clear()
        self.indents.clear()

    def level(self, p, name):
        fixed = prop(p, "w:pPr/w:numPr/w:ilvl")
        if fixed:
            return max(0, integer(fixed))
        suffix = re.search(r"(\d+)$", name)
        if suffix:
            return max(0, int(suffix[1]) - 1)
        indent = indentation(p)
        if indent not in self.indents:
            lower = [level for pos, level in self.indents.items() if pos < indent]
            self.indents[indent] = max(lower, default=-1) + 1
        return self.indents[indent]

    def add(self, parent, p, parts, name, num_id):
        level = self.level(p, name)
        if num_id:
            fmt, start, restart = self.converter.source.list_format(num_id, level)
        else:
            fmt, start, restart = ("decimal" if "number" in name else "bullet"), 1, level
        identity = (num_id or name.rstrip("0123456789"), fmt)
        ordered = fmt not in {"bullet", "none"}
        ordinal = start
        counts = self.converter.counters
        if num_id:
            for k in list(counts):
                if k[0] == num_id and k[1] > level and counts[k][1] and level < counts[k][1]:
                    del counts[k]
            if ordered:
                ordinal = counts.get((num_id, level), (start - 1, restart))[0] + 1
                counts[num_id, level] = ordinal, restart
        while self.frames and self.frames[-1].level > level:
            self.frames.pop()
        if self.frames and self.frames[-1].level == level and self.frames[-1].identity != identity:
            self.frames.pop()
        if not self.frames or self.frames[-1].level < level:
            host = self.frames[-1].last if self.frames else parent
            node = ET.SubElement(host, "ol" if ordered else "ul", {"style": "list-style-position: inside;"})
            if ordered and ordinal != 1:
                node.set("start", str(ordinal))
            kind = {"lowerLetter": "a", "upperLetter": "A", "lowerRoman": "i", "upperRoman": "I"}.get(fmt)
            if kind:
                node.set("type", kind)
            if fmt == "none":
                node.set("style", "list-style-type: none;")
            self.frames.append(ListFrame(level, identity, node, node))
        frame = self.frames[-1]
        frame.last = ET.SubElement(frame.node, "li")
        if PICTURE in parts:
            put_content(frame.last, parts)
        else:
            append(frame.last, parts)
        return level


def pretty(node, depth=0):
    """Indenter seulement les conteneurs de blocs, jamais le texte mixte."""
    containers = {"root", "details", "div", "table", "tr", "colgroup", "td", "ul", "ol"}
    if node.tag in containers and len(node) and not node.text:
        node.text = "\n" + "  " * (depth + 1)
        for i, child in enumerate(node):
            pretty(child, depth + 1)
            child.tail = "\n" + "  " * (depth if i + 1 == len(node) else depth + 1)
    else:
        for child in node:
            pretty(child, depth + 1)


class Converter:
    def __init__(self, source):
        self.source = source
        self.counters = {}
        self.drawers = 0
        self.tables = 0
        self.images = 0

    def render(self, word_parent, html_parent):
        drawers = []
        box = None
        box_name = ""
        last_level = 0
        lists = ListWriter(self)
        items = list(blocks(word_parent))
        i = 0
        while i < len(items):
            p = items[i]
            i += 1
            parent = drawers[-1][1] if drawers else html_parent
            name = paragraph_style(p)
            if p.tag == W + "tbl":
                box, box_name, last_level = None, "", 0
                lists.clear()
                self.tables += 1
                parent.append(table_html(p, self.render))
                continue
            parts = paragraph_content(p, self.source)
            pics = parts.count(PICTURE)
            self.images += pics
            text = "".join(n.text or "" for n in p.iter(W + "t"))
            step = STEP.match(text)
            num_id = prop(p, "w:pPr/w:numPr/w:numId")
            list_style = name in {"paragraphedeliste", "listparagraph"} or name.startswith(("listbullet", "listnumber"))
            is_box = name in BOXES or name == "informations"
            drawer = re.fullmatch(r"titren([123])", name)
            structural = is_box or drawer or name in {"fintiroir", "ligne", "image"}
            is_list = not structural and num_id != "0" and bool(num_id or list_style) and not step
            if not is_list or box is not None and pics:
                lists.clear()
            if box is not None and name != box_name and (not is_list or pics):
                box, box_name = None, ""
            if drawer:
                depth = int(drawer[1])
                while drawers and drawers[-1][0] >= depth:
                    drawers.pop()
                host = drawers[-1][1] if drawers else html_parent
                previous_depth = drawers[-1][0] if drawers else 1
                details = ET.SubElement(host, "details")
                if depth > previous_depth:
                    details.set("style", f"margin-left: {(depth - previous_depth) * 40}px;")
                summary = ET.SubElement(details, "summary", {"style": "display: list-item;"})
                append(ET.SubElement(summary, "strong"), [v for v in parts if v is not PICTURE])
                content = ET.SubElement(details, "div", {"style": "padding: 8px;"})
                ET.SubElement(details, "p").text = " "
                drawers.append((depth, content))
                for _ in range(pics):
                    put_content(content, [PICTURE])
                self.drawers += 1
                last_level = 0
            elif name == "fintiroir":
                if drawers:
                    drawers.pop()
                last_level = 0
            elif name == "ligne":
                ET.SubElement(parent, "hr")
                last_level = 0
            elif name == "image":
                caption = [v for v in parts if v is not PICTURE]
                if not pics and i < len(items) and items[i].tag == W + "p" and not paragraph_style(items[i]):
                    following = paragraph_content(items[i], self.source)
                    if PICTURE in following and all(v is PICTURE or isinstance(v, str) and not v.strip() for v in following):
                        pics = following.count(PICTURE)
                        self.images += pics
                        i += 1
                if not pics:
                    self.images += 1
                for j in range(max(1, pics)):
                    parent.append(image_panel(caption if j == 0 else ()))
                    ET.SubElement(parent, "p").text = "\u00a0"
                last_level = 0
            elif is_box:
                if box is None or box_name != name:
                    box = new_box(parent, name, last_level)
                    box_name = name
                put_content(box, parts, css={"margin": "8px 0px"})
            elif is_list:
                last_level = lists.add(box if box is not None else parent, p, parts, name, num_id)
            else:
                heading = re.fullmatch(r"(?:heading|titre)([1-6])", name)
                tag = "h" + heading[1] if heading else "p"
                css = paragraph_css(p)
                last_level = 0
                if step:
                    last_level = max(step[1].rstrip(".)").count("."), round(indentation(p) / 600))
                    if last_level and "padding-left" not in css:
                        css["padding-left"] = f"{last_level * 40}px"
                put_content(parent, parts, tag, css)


def convertir(path):
    path = Path(path)
    if path.suffix.lower() != ".docx":
        raise ErreurConversion("Choisissez un document Word au format .docx.")
    try:
        with ZipFile(path) as archive:
            source = Source(archive)
            root = source.xml("word/document.xml")
            body = root.find(W + "body")
            if body is None:
                raise ErreurConversion("Le document ne contient pas de corps Word lisible.")
            html = ET.Element("root")
            converter = Converter(source)
            converter.render(body, html)
    except FileNotFoundError as exc:
        raise ErreurConversion("Le fichier est introuvable. Choisissez de nouveau votre document.") from exc
    except PermissionError as exc:
        raise ErreurConversion("Accès refusé. Vérifiez que le document est accessible en lecture.") from exc
    except (BadZipFile, KeyError, ET.ParseError, RuntimeError) as exc:
        raise ErreurConversion("Le fichier Word est illisible, incomplet ou protégé par un mot de passe.") from exc
    for node in html:
        pretty(node)
    code = "\n".join([STYLE] + [ET.tostring(n, encoding="unicode", method="html") for n in html])
    return Resultat(code, converter.drawers, converter.tables, converter.images, tuple(source.warnings))
