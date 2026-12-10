"""Conservative effective-format verification for saved Word bibliography entries."""
from posixpath import join, normpath
import re
import unicodedata
from xml.etree import ElementTree as ET

from citation_document import W

REL = "{http://schemas.openxmlformats.org/package/2006/relationships}"
STYLE_TYPES = {
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles",
    "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects",
}
THEMES = {"ascii": ("asciiTheme",), "hAnsi": ("hAnsiTheme",), "eastAsia": ("eastAsiaTheme",),
          "cs": ("cstheme", "csTheme")}
MC_ALT = "{http://schemas.openxmlformats.org/markup-compatibility/2006}AlternateContent"


class Unverified(ValueError):
    pass


class Mismatch(ValueError):
    pass


def node(parent, name):
    matches = [] if parent is None else parent.findall(W + name)
    if len(matches) > 1:
        raise Unverified(f"multiple {name} properties")
    return matches[0] if matches else None


def val(parent, name, attr="val"):
    child = node(parent, name)
    return None if child is None else child.get(W + attr)


def parse(data):
    if b"\x00" in data or b"<!DOCTYPE" in data:
        raise Unverified("unsupported style XML encoding or DTD")
    return ET.fromstring(data)


def style_parts(archive):
    """Use the styles linked to this main story, including the Word effects variant."""
    path = "word/_rels/document.xml.rels"
    if path not in archive.namelist():
        return [Styles(None)]
    chosen = {}
    root = parse(archive.read(path))
    if root.tag != REL + "Relationships":
        raise Unverified("invalid main document relationships")
    for rel in root.findall(REL + "Relationship"):
        kind = rel.get("Type")
        if kind not in STYLE_TYPES:
            continue
        target = rel.get("Target", "")
        mode = rel.get("TargetMode", "Internal")
        if kind in chosen or not target or mode != "Internal" or any(c in target for c in "%?#\\"):
            raise Unverified("ambiguous or unsupported Word style relationship")
        name = normpath(target.lstrip("/") if target.startswith("/") else join("word", target))
        if name in (".", "..") or name.startswith("../") or name not in archive.namelist():
            raise Unverified("linked Word styles part is missing")
        chosen[kind] = Styles(parse(archive.read(name)))
    return list(chosen.values()) or [Styles(None)]


class Styles:
    def __init__(self, root):
        self.styles, self.default = {}, {}
        defaults = node(root, "docDefaults")
        self.r_default = node(node(defaults, "rPrDefault"), "rPr")
        self.p_default = node(node(defaults, "pPrDefault"), "pPr")
        if root is None:
            return
        if root.tag != W + "styles" or root.find(MC_ALT) is not None:
            raise Unverified("unsupported Word styles root or alternatives")
        for style in root.findall(W + "style"):
            kind = style.get(W + "type")
            key = style.get(W + "styleId")
            if kind not in {"paragraph", "character"}:
                continue
            if not key or key in self.styles:
                raise Unverified("duplicate or missing paragraph/character style ID")
            self.styles[key] = style
            if style.get(W + "default") in {"1", "true", "on"}:
                if kind in self.default:
                    raise Unverified("multiple default Word styles")
                self.default[kind] = key

    def hierarchy(self, kind, key):
        chain = []
        seen = set()
        current = key or self.default.get(kind)
        while current:
            style = self.styles.get(current)
            if style is None or current in seen or style.get(W + "type") != kind:
                raise Unverified(f"unresolved {kind} style {current!r}")
            if style.find(MC_ALT) is not None:
                raise Unverified(f"alternate markup in {kind} style {current!r}")
            seen.add(current)
            chain.append(style)
            current = val(style, "basedOn")
        return list(reversed(chain))


def properties(points, name):
    for level in points:
        if level is not None and level.find(MC_ALT) is not None:
            raise Unverified("alternate markup in effective Word properties")
        found = node(level, name)
        if found is not None:
            yield found


def effective(points, name, attribute="val"):
    for element in properties(reversed(points), name):
        if W + attribute in element.attrib:
            return element.get(W + attribute)
    return None


def toggle(points, name):
    for element in properties(reversed(points), name):
        b = element.get(W + "val", "1")
        if b in {"1", "true", "on"}:
            return True
        if b in {"0", "false", "off"}:
            return False
        raise Unverified(f"invalid {name} switch")
    return None


def number(value, label):
    if not re.fullmatch(r"[+-]?[0-9]{1,10}", value or ""):
        raise Unverified(f"{label} has no supported numeric value")
    return int(value)


def expect(actual, wanted, label):
    if actual is None:
        raise Unverified(f"{label} has no supported explicit or inherited value")
    if actual != wanted:
        raise Mismatch(f"{label}: expected {wanted!r}, found {actual!r}")


def expect_value(actual, wanted, label):
    expect(number(actual, label), int(wanted), label)


def section_grids(root):
    result, section = {}, None
    body = node(root, "body")
    for element in reversed(list(body)):
        if element.tag == W + "sectPr":
            section = element
        elif element.tag == W + "p":
            end = node(node(element, "pPr"), "sectPr")
            if end is not None:
                section = end
            result[element] = val(section, "docGrid", "type")
    return result


def expect_paragraph(points, direct, grid, wanted):
    # Numbering can contribute paragraph properties. Check only when its
    # contribution to the requested attributes is overridden explicitly.
    list_id = None
    for num in properties(reversed(points), "numPr"):
        list_id = val(num, "numId")
        if list_id is not None:
            break
    numbered = list_id is not None and number(list_id, "numbered paragraph") != 0
    if "spacing" in wanted:
        settings = wanted["spacing"][0]
        if grid not in (None, "default") and toggle(points, "snapToGrid") is not False:
            raise Unverified("an active section grid may override the line spacing")
        line = effective(points, "spacing", "line")
        rule = effective(points, "spacing", "lineRule")
        if numbered and (val(direct, "spacing", "line") is None or
                         val(direct, "spacing", "lineRule") is None):
            raise Unverified("numbering may determine inherited line spacing")
        expect_value(line, settings["line"], "line spacing")
        expect(rule or "auto", settings["lineRule"], "line-spacing rule")
    if "ind" in wanted:
        settings = wanted["ind"][0]
        all_indent = list(properties(points, "ind"))
        if numbered:
            # List markers may continue to use their numbering definition.
            # Do not infer the paragraph result from incomplete direct values.
            if (val(direct, "ind", "hanging") is None or
                    all(val(direct, "ind", side) is None for side in ("left", "start"))):
                raise Unverified("numbering may determine inherited indentation")
        if toggle(points, "bidi"):
            raise Unverified("right-to-left indentation is not verified")
        for ind in all_indent:
            for char_unit in ("leftChars", "startChars", "firstLineChars", "hangingChars"):
                value = ind.get(W + char_unit)
                if value is not None and number(value, char_unit) != 0:
                    raise Unverified("character-unit indentation may override lengths")
        left = None
        for ind in reversed(all_indent):
            values = {number(ind.get(W + n), "left indentation") for n in ("left", "start")
                      if W + n in ind.attrib}
            if len(values) > 1:
                raise Unverified("conflicting left/start indent values")
            if values:
                left = values.pop()
                break
        hanging = None
        for ind in reversed(all_indent):
            h = ind.get(W + "hanging")
            first = ind.get(W + "firstLine")
            if h is not None and first is not None and number(first, "first-line indent") != 0:
                raise Unverified("competing first-line and hanging indents")
            if h is not None or first is not None:
                if h is None and number(first, "first-line indent") != 0:
                    raise Mismatch("paragraph uses a first-line indent rather than a hanging indent")
                hanging = 0 if h is None else number(h, "hanging indent")
                break
        expect(left, int(settings["left"]), "left indentation")
        expect(hanging, int(settings["hanging"]), "hanging indent")


def key(font):
    return unicodedata.normalize("NFC", font).strip().casefold()


def expect_run(points, wanted):
    for name, (settings, _) in wanted.items():
        if name == "rFonts":
            fonts = list(properties(reversed(points), "rFonts"))
            for slot, family in settings.items():
                value = None
                for candidate in fonts:
                    if any(candidate.get(W + t) for t in THEMES[slot]):
                        raise Unverified(f"{slot} font comes from a Word theme")
                    if W + slot in candidate.attrib:
                        value = candidate.get(W + slot)
                        break
                if value is None or not value.strip():
                    raise Unverified(f"{slot} font has no supported explicit or inherited value")
                if key(value) != key(family):
                    raise Mismatch(f"{slot} font: expected {family!r}, found {value!r}")
        elif name in {"sz", "szCs"}:
            expect_value(effective(points, name), settings["val"], name)


def check_with(styles, selected, grids, wanted_paragraph, wanted_run):
    for i, (para, runs) in enumerate(selected, 1):
        direct = node(para, "pPr")
        para_chain = styles.hierarchy("paragraph", val(direct, "pStyle"))
        para_points = [styles.p_default, *(node(s, "pPr") for s in para_chain), direct]
        where = f"entry {i}"
        try:
            expect_paragraph(para_points, direct, grids.get(para), wanted_paragraph)
            if wanted_run:
                prefix = [styles.r_default, *(node(s, "rPr") for s in para_chain)]
                for j, run in enumerate(runs, 1):
                    where = f"entry {i}, text run {j}"
                    direct_run = node(run, "rPr")
                    char_chain = styles.hierarchy("character", val(direct_run, "rStyle"))
                    run_points = [*prefix, *(node(s, "rPr") for s in char_chain), direct_run]
                    expect_run(run_points, wanted_run)
        except (Mismatch, Unverified) as exc:
            raise type(exc)(f"{where}: {exc}") from exc


def verify(archive, root, selected, paragraph, run):
    """Return only if every supported effective setting matches without ambiguity."""
    try:
        grids = section_grids(root)
        failures = []
        parts = style_parts(archive)
        for styles in parts:
            try:
                check_with(styles, selected, grids, paragraph, run)
            except (Mismatch, Unverified) as exc:
                failures.append(exc)
        if failures:
            if len(parts) > 1 and (len(failures) < len(parts) or
                                  len({(type(e), str(e)) for e in failures}) != 1):
                raise Unverified("Word style parts do not agree on the requested effective formatting")
            raise failures[0]
    except Mismatch as exc:
        raise ValueError(f"Bibliography formatting mismatch: {exc}") from exc
    except (Unverified, ET.ParseError) as exc:
        raise ValueError(f"Cannot verify bibliography formatting: {exc}; check it in Word") from exc
