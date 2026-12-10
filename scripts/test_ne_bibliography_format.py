"""Tests for entry-only bibliography formatting; --fixture creates a synthetic Office sample."""
from hashlib import sha256
from pathlib import Path
import json
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from build_ne_docx import build_citation_xml, field_code, field_runs, normalize_reference, write_docx
from citation_document import Part, W
from field_scan import scan_story
from format_ne_bibliography import locate
from test_citation_guard import field, instruction, marker, paragraph, run_xml
from verify_ne_docx import decode_fields

HERE = Path(__file__).resolve().parent
CLI = HERE / "format_ne_bibliography.py"
MAIN = "word/document.xml"
SETTINGS = "word/settings.xml"
FLAGS = ("--font", "Times New Roman", "--east-asia-font", "宋体", "--font-size-pt", "10.5",
         "--line-spacing", "1.5", "--hanging-cm", "1.27")
BEGIN = marker("begin") + instruction(" ADDIN NE.") + instruction("Bib ") + marker("separate")
END = marker("end")
TITLE = ('<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>'
         + run_xml("参考文献", '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr>') + "</w:p>")
APPENDIX = paragraph(run_xml("附录 Appendix 保持原样。") + field(" PAGE ", "1"))
ENTRIES = (
    '<w:p w:rsidR="00100000"><w:pPr><w:spacing w:before="100" w:after="160" w:line="240"/>'
    '<w:ind w:left="160" w:right="60" w:firstLine="40" w:leftChars="50"/>'
    '<w:jc w:val="left"/></w:pPr>'
    + run_xml("[1] 林甲，高乙。合成数据接收系统示例。示例学术会议，2021。")
    + run_xml("这是一段刻意写长的模拟条目，用来在 Word 和 WPS 查看第二行的悬挂缩进、行距及中文字体。")
    + run_xml("这是供验证换行的额外题名字样，不对应真实论文。")
    + "</w:p>",
    paragraph(run_xml("[2]\t") + run_xml("Example, A. Synthetic Record Two: A Small Sequence Model.",
       '<w:rPr><w:rFonts w:asciiTheme="minorHAnsi" w:hAnsiTheme="minorHAnsi" '
       'w:eastAsiaTheme="minorEastAsia" w:cstheme="minorBidi"/><w:i/><w:color w:val="234567"/></w:rPr>')
       + run_xml(" Example Methods Workshop, 2022, 55–64.") + END)
)
ENTRIES_NUMBERS = ("[1]", "[2]")


def synthetic_fixture(out, *, rows=ENTRIES, title=TITLE, begin=BEGIN, trailer=""):
    raw = json.loads((HERE / "example_refs.json").read_text(encoding="utf-8"))["references"]
    keys = list(raw)[:2]
    refs = {k: normalize_reference(k, raw[k], raw[k]["dbuid"]) for k in keys}
    body = []
    for n, key in enumerate(keys, 1):
        citation = build_citation_xml(dict(uids=[key], pages="", prefix="", suffix=""), refs)
        code = field_code("{00000000-0000-4000-8300-%012d}" % n, citation)
        body.append(paragraph(run_xml("正文对照 Body control " + str(n) + " ")
                              + field_runs(code, "[%d]" % n)))
    body.append(title.replace("</w:pPr>", "</w:pPr>" + begin, 1) if "<w:pPr>" in title else
                title.replace("<w:p>", "<w:p>" + begin, 1) if title else paragraph(begin))
    body.extend(rows)
    body.extend((trailer, APPENDIX))
    write_docx(str(out), "".join(body), "Synthetic NoteExpress 1.1 formatting fixture",
               {"ne_stylename": "fixture only", "KeepMe": "A synthetic document variable"})


def parts(path):
    with ZipFile(path) as z:
        return {name: z.read(name) for name in z.namelist()}


def textof(p):
    return "".join(t.text or "" for t in p.iter(W + "t"))


def children(xml):
    return list(ET.fromstring(xml).find(W + "body"))


def lexical_para(xml, contains):
    part = Part(xml)
    return next(part.bytes(p) for p in part.root.find(W + "body") if contains in textof(p))


def entry(xml, prefix):
    return next(p for p in children(xml) if textof(p).startswith(prefix))


def field_signature(xml):
    _, records = scan_story(xml)
    part = Part(xml)
    _, bib = locate(part, records)
    bib_identity = ("".join(bib.code), part.bytes(part.parent[bib.begin]),
                    part.bytes(part.parent[bib.separate]), part.bytes(part.parent[bib.end]))
    other = [rec[-1] for rec in records if part.resolve(rec[3]) is not bib.begin]
    return bib_identity, other

def word_equivalent(before, out, *, first_style="", font_override=None, line_override=None,
                    active_grid=False, theme=False, effects_conflict=False, indent_as_start=False):
    """Mimic verified Word round-trip serialization, without Word or installed fonts."""
    data = parts(before)
    doc = ET.fromstring(data[MAIN])
    styles = ET.fromstring(data["word/styles.xml"])
    normal = next(s for s in styles.findall(W + "style") if s.get(W + "styleId") == "Normal")
    normal.set(W + "styleId", "a")
    for base in styles.iter(W + "basedOn"):
        if base.get(W + "val") == "Normal":
            base.set(W + "val", "a")
    ET.SubElement(styles, W + "style", {W + "type": "character", W + "styleId": "a0", W + "default": "1"})
    fonts = styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts")
    space = styles.find(f"{W}docDefaults/{W}pPrDefault/{W}pPr/{W}spacing")
    if font_override is not None:
        fonts.set(W + "eastAsia", font_override)
    if line_override is not None:
        space.set(W + "line", line_override)
    if theme:
        fonts.set(W + "eastAsiaTheme", "minorEastAsia")
    for i, p in enumerate(d for d in doc.find(W + "body") if textof(d).startswith(ENTRIES_NUMBERS)):
        pp = p.find(W + "pPr")
        spacing = pp.find(W + "spacing")
        for tag in ("line", "lineRule"):
            spacing.attrib.pop(W + tag)
        if not spacing.attrib:
            pp.remove(spacing)
        if indent_as_start:
            ind = pp.find(W + "ind")
            ind.set(W + "start", ind.attrib.pop(W + "left"))
        for r in p.iter(W + "rPr"):
            font = r.find(W + "rFonts")
            if font is not None:
                r.remove(font)
        if i == 0 and first_style:
            pp.insert(0, ET.Element(W + "pStyle", {W + "val": first_style}))
    if first_style:
        parent = ET.SubElement(styles, W + "style", {W + "type": "paragraph", W + "styleId": "BaseBib"})
        ET.SubElement(parent, W + "basedOn", {W + "val": "a"})
        base_r = ET.SubElement(parent, W + "rPr")
        ET.SubElement(base_r, W + "rFonts", {W + "eastAsia": "宋体"})
        base_p = ET.SubElement(parent, W + "pPr")
        ET.SubElement(base_p, W + "spacing", {W + "line": "360", W + "lineRule": "auto"})
        child = ET.SubElement(styles, W + "style", {W + "type": "paragraph", W + "styleId": first_style})
        ET.SubElement(child, W + "basedOn", {W + "val": "BaseBib"})
    if active_grid:
        doc.find(f"{W}body/{W}sectPr/{W}docGrid").set(W + "type", "lines")
    data[MAIN] = ET.tostring(doc)
    data["word/styles.xml"] = ET.tostring(styles)
    if effects_conflict:
        fonts.set(W + "eastAsia", "黑体")
        data["word/stylesWithEffects.xml"] = ET.tostring(styles)
        rels = ET.fromstring(data["word/_rels/document.xml.rels"])
        ET.SubElement(rels, "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship",
                      {"Id": "rId99", "Type": "http://schemas.microsoft.com/office/2007/relationships/stylesWithEffects",
                       "Target": "stylesWithEffects.xml"})
        data["word/_rels/document.xml.rels"] = ET.tostring(rels)
    with ZipFile(out, "w") as z:
        for name, value in data.items():
            z.writestr(name, value)


class BibliographyStyleTests(unittest.TestCase):
    def setUp(self):
        d = TemporaryDirectory()
        self.addCleanup(d.cleanup)
        self.src = Path(d.name) / "original.docx"
        self.out = Path(d.name) / "formatted.docx"

    def cli(self, source, *args, want=0):
        r = subprocess.run([sys.executable, str(CLI), str(source), *map(str, args)],
                           stdout=subprocess.PIPE, stderr=subprocess.PIPE, encoding="utf-8",
                           env={**__import__("os").environ, "PYTHONIOENCODING": "utf-8"})
        self.assertEqual(r.returncode, want, r.stdout + r.stderr)
        return r

    def test_cli_preserves_title_body_end_marker_appendix_and_parts(self):
        synthetic_fixture(self.src)
        original_hash = sha256(self.src.read_bytes()).digest()
        result = self.cli(self.src, "--out", self.out, *FLAGS)
        self.assertEqual(json.loads(result.stdout), {"entries": 2, "heading_paragraphs_preserved": 1, "changed": True})
        self.assertEqual(sha256(self.src.read_bytes()).digest(), original_hash)
        before, after = parts(self.src), parts(self.out)
        self.assertEqual(set(before), set(after))
        self.assertEqual({k: v for k, v in before.items() if k != MAIN},
                         {k: v for k, v in after.items() if k != MAIN})
        self.assertEqual(field_signature(before[MAIN]), field_signature(after[MAIN]))
        for phrase in ("正文对照 Body control 1", "正文对照 Body control 2", "参考文献", "附录 Appendix"):
            self.assertEqual(lexical_para(before[MAIN], phrase), lexical_para(after[MAIN], phrase))
        self.assertEqual([textof(x) for x in children(before[MAIN])], [textof(x) for x in children(after[MAIN])])
        for prefix in ENTRIES_NUMBERS:
            e = entry(after[MAIN], prefix)
            self.assertEqual(e.find(f"{W}pPr/{W}spacing").get(W + "line"), "360")
            self.assertEqual(e.find(f"{W}pPr/{W}spacing").get(W + "lineRule"), "auto")
            ind = e.find(f"{W}pPr/{W}ind")
            self.assertEqual((ind.get(W + "left"), ind.get(W + "hanging")), ("720", "720"))
            self.assertNotIn(W + "firstLine", ind.attrib)
            self.assertNotIn(W + "leftChars", ind.attrib)
            for r in (r for r in e.findall(W + "r") if r.find(W + "t") is not None):
                fonts = r.find(f"{W}rPr/{W}rFonts")
                self.assertEqual([fonts.get(W + n) for n in ("ascii", "hAnsi", "cs", "eastAsia")],
                                 ["Times New Roman", "Times New Roman", "Times New Roman", "宋体"])
                self.assertFalse(any(k.lower().endswith("theme") for k in fonts.attrib))
                self.assertEqual(r.find(f"{W}rPr/{W}sz").get(W + "val"), "21")
        e1 = entry(after[MAIN], "[1]")
        self.assertEqual(e1.find(f"{W}pPr/{W}spacing").get(W + "after"), "160")
        self.assertEqual(e1.find(f"{W}pPr/{W}ind").get(W + "right"), "60")
        self.assertIsNotNone(entry(after[MAIN], "[2]").find(f".//{W}i"))
        self.assertEqual(entry(after[MAIN], "[2]").find(f".//{W}color").get(W + "val"), "234567")
        self.cli(self.out, "--check", *FLAGS)
        self.cli(self.src, "--check", *FLAGS, want=1)

    def test_spacing_exact_and_indent_reset_do_not_change_fonts(self):
        synthetic_fixture(self.src)
        self.cli(self.src, "--out", self.out, "--line-spacing-pt", "18", "--hanging-cm", "0")
        xml = parts(self.out)[MAIN]
        p = entry(xml, "[2]")
        self.assertEqual(p.find(f"{W}pPr/{W}spacing").attrib, {W + "line": "360", W + "lineRule": "exact"})
        self.assertEqual(p.find(f"{W}pPr/{W}ind").attrib, {W + "left": "0", W + "hanging": "0"})
        self.assertEqual(p.find(f".//{W}rFonts").get(W + "asciiTheme"), "minorHAnsi")

    def test_author_date_needs_unambiguous_heading(self):
        start_title = paragraph(run_xml("Literaturverzeichnis"))
        rows = (paragraph(run_xml("Li, A. (2021). Example title.")),
                paragraph(run_xml("Wang, A. (2023). Another title.") + END))
        synthetic_fixture(self.src, rows=rows, title=start_title)
        self.cli(self.src, "--out", self.out, "--entry-mode", "author-date", "--font", "Arial", want=1)
        self.assertFalse(self.out.exists())
        self.cli(self.src, "--out", self.out, "--entry-mode", "author-date", "--heading-text",
                 "Literaturverzeichnis", "--font", "Arial")
        self.assertEqual(lexical_para(parts(self.src)[MAIN], "Literaturverzeichnis"),
                         lexical_para(parts(self.out)[MAIN], "Literaturverzeichnis"))

    def test_multiple_fields_protected_content_and_mixed_paragraph_fail_closed(self):
        bads = [
            {"rows": (paragraph(run_xml("[1] A") + END + run_xml(" appendix text")), )},
            {"rows": (paragraph(run_xml("[1] A") + field(" PAGE ", "1") + END), )},
            {"rows": (paragraph(run_xml("[1] A") + '<w:ins w:id="1">' + run_xml("new") + "</w:ins>" + END), )},
            {"rows": (paragraph(run_xml("[1] A") + END), paragraph(BEGIN + run_xml("[2] B") + END))},
            {"rows": (paragraph(run_xml("[?]") + END), )},
        ]
        for arguments in bads:
            with self.subTest(arguments=arguments):
                path = Path(self.src.parent) / (str(bads.index(arguments)) + ".docx")
                synthetic_fixture(path, **arguments)
                start = path.read_bytes()
                self.cli(path, "--out", self.out, "--font", "Arial", want=1)
                self.assertFalse(self.out.exists())
                self.assertEqual(start, path.read_bytes())

    def test_no_overwrite_and_invalid_options(self):
        synthetic_fixture(self.src)
        self.out.write_bytes(b"existing")
        self.cli(self.src, "--out", self.out, "--hanging-cm", "1.27", want=1)
        self.assertEqual(self.out.read_bytes(), b"existing")
        self.cli(self.src, "--out", self.out, "--line-spacing", "NaN", want=2)
        self.cli(self.src, "--out", self.out, "--font-size-pt", "10.1", want=2)

    def test_check_accepts_word_normalization_to_document_defaults(self):
        synthetic_fixture(self.src)
        self.cli(self.src, "--out", self.out, *FLAGS)
        saved = self.src.parent / "word_saved.docx"
        word_equivalent(self.out, saved, indent_as_start=True)
        before = sha256(saved.read_bytes()).digest()
        result = self.cli(saved, "--check", *FLAGS)
        self.assertEqual(json.loads(result.stdout)["verification"], "effective_format")
        self.assertEqual(sha256(saved.read_bytes()).digest(), before)
        self.assertEqual(decode_fields(parts(self.out)[MAIN]), decode_fields(parts(saved)[MAIN]))

    def test_check_rejects_different_inherited_font_or_line_value(self):
        synthetic_fixture(self.src)
        self.cli(self.src, "--out", self.out, *FLAGS)
        for n, (setting, expected) in enumerate((
                ({"font_override": "黑体"}, "eastAsia font"),
                ({"line_override": "420"}, "line spacing"))):
            saved = self.src.parent / f"incorrect_{n}.docx"
            word_equivalent(self.out, saved, **setting)
            result = self.cli(saved, "--check", *FLAGS, want=1)
            self.assertIn("formatting mismatch", result.stderr)
            self.assertIn(expected, result.stderr)

    def test_check_reads_named_style_and_its_ancestor(self):
        synthetic_fixture(self.src)
        self.cli(self.src, "--out", self.out, *FLAGS)
        saved = self.src.parent / "word_custom_style.docx"
        word_equivalent(self.out, saved, first_style="BibliographyCustom")
        self.cli(saved, "--check", *FLAGS)

    def test_check_does_not_guess_theme_grid_or_conflicting_style_variants(self):
        synthetic_fixture(self.src)
        self.cli(self.src, "--out", self.out, *FLAGS)
        for n, (setting, expected) in enumerate((
                ({"theme": True}, "Word theme"),
                ({"active_grid": True}, "section grid"),
                ({"effects_conflict": True}, "style parts do not agree"))):
            saved = self.src.parent / f"ambiguous_{n}.docx"
            word_equivalent(self.out, saved, **setting)
            result = self.cli(saved, "--check", *FLAGS, want=1)
            self.assertIn("Cannot verify bibliography formatting", result.stderr)
            self.assertIn(expected, result.stderr)


if __name__ == "__main__":
    if len(sys.argv) == 3 and sys.argv[1] == "--fixture":
        synthetic_fixture(Path(sys.argv[2]))
    else:
        unittest.main()
