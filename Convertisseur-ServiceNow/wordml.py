"""Lecture locale des propriétés Word utiles à la conversion."""

from bisect import bisect_right
from dataclasses import dataclass, field
from functools import cached_property
import re
import unicodedata
from urllib.parse import urlsplit
from xml.etree import ElementTree as ET

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
NS = {"w": W[1:-1]}


def key(value):
    return "".join(c for c in unicodedata.normalize("NFKD", value.lower()) if c.isalnum())


def prop(node, path, attr="val", default=""):
    found = node.find(path, NS) if node is not None else None
    return found.get(W + attr, default) if found is not None else default


def integer(value, default=0):
    try:
        return int(value)
    except (ValueError, TypeError):
        return default


def rgb(value):
    return "#" + value.upper() if re.fullmatch("[0-9a-fA-F]{6}", value) else ""


def styled(node, declarations):
    if declarations:
        node.set("style", " ".join(f"{name}: {value};" for name, value in declarations.items()))
    return node


def append(node, parts):
    """Ajoute du contenu mixte sans introduire d’espace entre les segments."""
    for part in parts:
        if isinstance(part, str):
            if len(node):
                node[-1].tail = (node[-1].tail or "") + part
            else:
                node.text = (node.text or "") + part
        else:
            node.append(part)
    return node


def wrapped(tag, parts, attrs=None):
    return append(ET.Element(tag, attrs or {}), parts)


def enabled(rpr, tag):
    node = rpr.find(W + tag)
    return node is not None and node.get(W + "val", "1").lower() not in {"0", "false", "off", "none"}


def format_run(parts, rpr):
    if rpr is None or not parts:
        return parts
    css = {}
    color = rgb(prop(rpr, "w:color"))
    if color and color != "#000000":
        css["color"] = color
    fill = rgb(prop(rpr, "w:shd", "fill"))
    highlight = prop(rpr, "w:highlight")
    if fill:
        css["background-color"] = fill
    if highlight and highlight != "none" and re.fullmatch("[A-Za-z]+", highlight):
        css["background-color"] = {"darkYellow": "olive", "darkCyan": "teal"}.get(highlight, highlight)
    if css:
        parts = [styled(wrapped("span", parts), css)]
    vertical = prop(rpr, "w:vertAlign")
    if vertical in ("subscript", "superscript"):
        parts = [wrapped("sub" if vertical == "subscript" else "sup", parts)]
    for tag, active in (("u", enabled(rpr, "u")), ("s", enabled(rpr, "strike") or enabled(rpr, "dstrike")),
                        ("em", enabled(rpr, "i")), ("strong", enabled(rpr, "b"))):
        if active:
            parts = [wrapped(tag, parts)]
    return parts


def blocks(parent):
    for child in parent:
        if child.tag in {W + "p", W + "tbl"}:
            yield child
        elif child.tag in {W + "sdt", W + "sdtContent", W + "customXml", W + "ins", W + "moveTo"}:
            yield from blocks(child)
        elif child.tag == MC + "AlternateContent":
            choice = child.find(MC + "Choice")
            if choice is None:
                choice = child.find(MC + "Fallback")
            if choice is not None:
                yield from blocks(choice)


class Source:
    def __init__(self, archive):
        self.archive = archive
        self.warnings = []

    def warn(self, message):
        if message not in self.warnings:
            self.warnings.append(message)

    def xml(self, path):
        data = self.archive.read(path)
        root = ET.fromstring(data)
        # Word peut enregistrer le même vocabulaire avec les espaces de noms stricts.
        strict = "{http://purl.oclc.org/ooxml/"
        if root.tag.startswith(strict):
            for node in root.iter():
                node.tag = node.tag.replace(strict + "wordprocessingml/main}", W)
                node.attrib = {k.replace(strict + "wordprocessingml/main}", W)
                               .replace(strict + "officeDocument/relationships}", R): v
                               for k, v in node.attrib.items()}
        return root

    @cached_property
    def relationships(self):
        try:
            root = self.xml("word/_rels/document.xml.rels")
        except KeyError:
            self.warn("Les relations Word sont absentes. Vérifiez les liens et les repères d’image.")
            return {}
        return {n.get("Id"): n for n in root}

    @cached_property
    def numbering(self):
        try:
            root = self.xml("word/numbering.xml")
        except KeyError:
            return {}, {}
        return ({x.get(W + "numId"): x for x in root.findall(W + "num")},
                {x.get(W + "abstractNumId"): x for x in root.findall(W + "abstractNum")})

    def list_format(self, num_id, level):
        nums, abstracts = self.numbering
        num = nums.get(num_id)
        abstract = abstracts.get(prop(num, "w:abstractNumId"))
        path = f'w:lvl[@w:ilvl="{level}"]'
        base = abstract.find(path, NS) if abstract is not None else None
        override = num.find(f'w:lvlOverride[@w:ilvl="{level}"]', NS) if num is not None else None
        local = override.find(W + "lvl") if override is not None else None
        fmt = prop(local, "w:numFmt") or prop(base, "w:numFmt")
        if not fmt:
            self.warn("Un type de liste Word est indéterminé. Vérifiez les puces dans l’aperçu.")
        start = prop(override, "w:startOverride") or prop(local, "w:start") or prop(base, "w:start")
        restart = prop(local, "w:lvlRestart") or prop(base, "w:lvlRestart")
        return fmt or "bullet", integer(start, 1), integer(restart, level)


class Picture:
    """Repère de position. Aucune donnée d’image n’est chargée."""


PICTURE = Picture()


def link(source, target, parts):
    if not target:
        return parts
    try:
        scheme = urlsplit(target).scheme.lower()
    except ValueError:
        scheme = "invalid"
    if scheme in {"javascript", "vbscript", "data", "invalid"}:
        source.warn("Une cible de lien non exploitable a été conservée en texte.")
        return parts or [target]
    return [wrapped("a", parts or [target], {"href": target, "target": "_blank", "rel": "noopener"})]


def field_target(instruction):
    if not re.match(r"\s*HYPERLINK\b", instruction, re.I):
        return ""
    tokens = [a or b for a, b in re.findall(r'"([^"]*)"|(\S+)', instruction.strip())][1:]
    target = tokens[0] if tokens and not tokens[0].startswith("\\") else ""
    if "\\l" in tokens and tokens.index("\\l") + 1 < len(tokens):
        target += "#" + tokens[tokens.index("\\l") + 1]
    return target


@dataclass
class Field:
    instruction: str = ""
    result: bool = False
    parts: list = field(default_factory=list)


def around_images(parts, transform):
    group = []
    for part in parts:
        if part is PICTURE:
            if group:
                yield from transform(group)
                group = []
            yield PICTURE
        else:
            group.append(part)
    if group:
        yield from transform(group)


def bold_variables(parts):
    """Repère les accolades même si Word a découpé la variable en plusieurs runs."""
    full_text = "".join(p if isinstance(p, str) else "\n" if p is PICTURE else "".join(p.itertext()) for p in parts)
    matches = list(re.finditer(r"\{[^\W\d_][\w '’./-]*\}", full_text))
    if not matches:
        return parts
    ends = [m.end() for m in matches]
    offset = 0

    def segment(value, bold):
        nonlocal offset
        begin, end = offset, offset + len(value)
        offset = end
        if bold:
            return [value]
        pieces = []
        cursor = begin
        i = bisect_right(ends, begin)
        while i < len(matches) and matches[i].start() < end:
            left, right = max(begin, matches[i].start()), min(end, ends[i])
            if cursor < left:
                pieces.append(value[cursor-begin:left-begin])
            pieces.append(wrapped("strong", [value[left-begin:right-begin]]))
            cursor = right
            i += 1
        if cursor < end:
            pieces.append(value[cursor-begin:])
        return pieces

    def visit(items, bold=False):
        nonlocal offset
        result = []
        for item in items:
            if item is PICTURE:
                offset += 1
                result.append(item)
            elif isinstance(item, str):
                result.extend(segment(item, bold))
            else:
                inner = [item.text] if item.text else []
                for child in item:
                    inner.append(child)
                    if child.tail:
                        inner.append(child.tail)
                result.append(wrapped(item.tag, visit(inner, bold or item.tag == "strong"), dict(item.attrib)))
        return result
    return visit(parts)


def paragraph_content(paragraph, source):
    fields = []
    output = []

    def emit(parts):
        if fields:
            if fields[-1].result:
                fields[-1].parts.extend(parts)
        else:
            output.extend(parts)

    def finish_field():
        field = fields.pop()
        target = field_target(field.instruction)
        emit(around_images(field.parts, lambda p: link(source, target, p)) if field.parts else link(source, target, []))

    def walk(node, rpr=None):
        tag = node.tag.rsplit("}", 1)[-1]
        if tag in {"pPr", "rPr", "del", "moveFrom", "sdtPr", "proofErr"}:
            return
        if tag == "r":
            rpr = node.find(W + "rPr")
        if tag in {"drawing", "pict", "object"}:
            if any(n.tag.rsplit("}", 1)[-1] in {"blip", "imagedata", "svgBlip"} for n in node.iter()):
                # Vérifier les relations lorsqu’une image est liée sans ouvrir sa cible.
                if any(k in (R + "embed", R + "id", R + "link") for n in node.iter() for k in n.attrib):
                    _ = source.relationships
                emit([PICTURE])
            elif node.find(".//w:txbxContent", NS) is not None:
                for box in node.findall(".//w:txbxContent", NS):
                    for i, p in enumerate(box.findall(W + "p")):
                        if i:
                            emit([ET.Element("br")])
                        walk(p)
            return
        if tag == "fldChar":
            kind = node.get(W + "fldCharType")
            if kind == "begin":
                fields.append(Field())
            elif fields and kind == "separate":
                fields[-1].result = True
            elif fields and kind == "end":
                finish_field()
            return
        if tag == "instrText":
            if fields:
                fields[-1].instruction += node.text or ""
            return
        if tag in {"t", "br", "cr", "tab", "noBreakHyphen", "softHyphen"}:
            values = {"br": ET.Element("br"), "cr": ET.Element("br"), "tab": "\u00a0" * 4,
                      "noBreakHyphen": "\u2011", "softHyphen": "\u00ad"}
            emit(format_run([values.get(tag, node.text or "")], rpr))
            return
        if tag == "bookmarkStart":
            name = node.get(W + "name", "")
            if name and name != "_GoBack":
                emit([ET.Element("a", {"id": name})])
            return
        if tag in {"hyperlink", "fldSimple"}:
            if tag == "hyperlink":
                rid = node.get(R + "id")
                rel = source.relationships.get(rid) if rid else None
                target = rel.get("Target", "") if rel is not None else ""
                if rid and rel is None:
                    source.warn("Un hyperlien Word est sans cible. Son texte a été conservé.")
                anchor = node.get(W + "anchor")
                if anchor:
                    target = (target.split("#")[0] if target else "") + "#" + anchor
            else:
                target = field_target(node.get(W + "instr", ""))
            group = Field(result=True)
            fields.append(group)
            for child in node:
                walk(child)
            fields.pop()
            emit(around_images(group.parts, lambda p: link(source, target, p)) if group.parts else link(source, target, []))
            return
        if node.tag == MC + "AlternateContent":
            choice = node.find(MC + "Choice")
            if choice is None:
                choice = node.find(MC + "Fallback")
            if choice is not None:
                walk(choice, rpr)
            return
        for child in node:
            walk(child, rpr)

    walk(paragraph)
    while fields:
        finish_field()
    return bold_variables(output)
