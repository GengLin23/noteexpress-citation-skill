"""Regression tests for the NoteExpress citation-preserving DOCX edit CLI."""

from pathlib import Path
import hashlib
import json
import os
import subprocess
import sys
import tempfile
import unittest
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile


HERE = Path(__file__).resolve().parent
CLI = HERE / "protect_citation_fields.py"
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
GUID = "{00000000-0000-4000-8200-000000000010}"
FIRST_UID = "{00000000-0000-4000-8000-000000000011}"
SECOND_UID = "{00000000-0000-4000-8000-000000000012}"
BIB = " ADDIN NE.Bib "


def run_xml(value, properties=""):
    return f'<w:r>{properties}<w:t xml:space="preserve">{escape(value)}</w:t></w:r>'


def instruction(value):
    return f'<w:r><w:instrText xml:space="preserve">{escape(value)}</w:instrText></w:r>'


def marker(kind):
    return f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>'


def paragraph(content):
    return f"<w:p>{content}</w:p>"


def field(code, result="", *, parts=None):
    instructions = "".join(instruction(item) for item in (parts if parts is not None else [code]))
    return marker("begin") + instructions + marker("separate") + run_xml(result) + marker("end")


def citation_xml(uid=FIRST_UID):
    return (
        "<Citation><Group><References><Item>"
        f"<ID>5</ID><UID>{uid}</UID><Title>Sample</Title><Template>Journal Article</Template>"
        "<Star>0</Star><Tag>0</Tag><Author>Li, A</Author><Year>2024</Year><Details/><Extra/>"
        "</Item></References></Group></Citation>"
    )


def citation(result="[1]", *, inline=True, parts=None):
    code = " ADDIN NE.Ref." + GUID + (citation_xml() if inline else "")
    return field(code, result, parts=parts)


def document(*paragraphs):
    return f'<w:document xmlns:w="{W}"><w:body>{"".join(paragraphs)}</w:body></w:document>'


def settings(*variables):
    doc_vars = "".join(
        f"<w:docVar w:name={quoteattr(name)} w:val={quoteattr(value)}/>" for name, value in variables
    )
    return f'<w:settings xmlns:w="{W}"><w:docVars>{doc_vars}</w:docVars></w:settings>'


def open_docx(path):
    with ZipFile(path) as archive:
        return {name: archive.read(name) for name in archive.namelist()}


def save_docx(path, parts):
    with ZipFile(path, "w") as out:
        for name, data in parts.items():
            out.writestr(name, data)


def model_parts(doc_xml, settings_xml=None, **extra):
    return {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Override PartName="/word/document.xml" '
            'ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
            "</Types>"
        ),
        "_rels/.rels": (
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Target="word/document.xml" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"/>'
            "</Relationships>"
        ),
        "word/document.xml": doc_xml,
        "word/settings.xml": settings_xml if settings_xml is not None else settings(),
        **extra,
    }


class CitationGuardTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory(prefix="ne-field-guard-tests-")
        self.addCleanup(self.temp.cleanup)
        self.base = Path(self.temp.name)
        self.source = self.base / "source.docx"
        self.out = self.base / "candidate.docx"

    def make(self, doc_xml, settings_xml=None, **extra):
        save_docx(self.source, model_parts(doc_xml, settings_xml, **extra))

    def cli(self, *args):
        self.assertTrue(CLI.is_file(), f"CLI working copy missing: {CLI}")
        return subprocess.run(
            [sys.executable, str(CLI), *(str(arg) for arg in args)],
            capture_output=True,
            env={**os.environ, "PYTHONIOENCODING": "utf-8"},
            text=True,
            encoding="utf-8",
            errors="replace",
            check=False,
        )

    def assert_passes(self, result):
        self.assertEqual(result.returncode, 0, result.stdout + result.stderr)

    def assert_rejects(self, result):
        self.assertNotEqual(result.returncode, 0, result.stdout + result.stderr)

    def edit(self, old, new, out=None):
        return self.cli("edit", self.source, "--old", old, "--new", new, "--out", out or self.out)

    def verify(self):
        return self.cli("verify", self.source, self.out)

    def mutate(self, name, old, new):
        parts = open_docx(self.source)
        needle = old.encode("utf-8")
        self.assertEqual(parts[name].count(needle), 1)
        parts[name] = parts[name].replace(needle, new.encode("utf-8"), 1)
        save_docx(self.out, parts)

    def visible_paragraphs(self, path):
        from xml.etree import ElementTree

        root = ElementTree.fromstring(open_docx(path)["word/document.xml"])
        return [
            "".join(t.text or "" for t in p.iter(f"{{{W}}}t"))
            for p in root.iter(f"{{{W}}}p")
        ]

    def test_plain_body_edit_keeps_all_other_parts_and_original(self):
        self.make(
            document(paragraph(run_xml("Old wording. ") + citation()), paragraph(run_xml("Appendix."))),
            settings(("NE.Unrelated", "untouched")),
            **{"word/media/figure.bin": b"sample media bytes", "word/styles.xml": f'<w:styles xmlns:w="{W}"/>'},
        )
        before = self.source.read_bytes()
        self.assert_passes(self.edit("Old wording.", "New <&> wording."))
        self.assertEqual(self.source.read_bytes(), before)
        self.assert_passes(self.verify())
        self.assertEqual(self.visible_paragraphs(self.out), ["New <&> wording. [1]", "Appendix."])
        src_parts = open_docx(self.source)
        edited = open_docx(self.out)
        self.assertEqual(src_parts.keys(), edited.keys())
        self.assertEqual(
            {name: value for name, value in edited.items() if name != "word/document.xml"},
            {name: value for name, value in src_parts.items() if name != "word/document.xml"},
        )
        self.assertIn(citation().encode(), edited["word/document.xml"])

    def test_replacement_crosses_adjacent_runs_preserving_properties(self):
        self.make(document(paragraph(run_xml("alpha ", "<w:rPr><w:b/></w:rPr>") + run_xml(" beta ending"))))
        self.assert_passes(self.edit("alpha  beta", "replacement"))
        self.assertEqual(self.visible_paragraphs(self.out), ["replacement ending"])
        self.assertIn(b"<w:rPr><w:b/></w:rPr>", open_docx(self.out)["word/document.xml"])
        self.assert_passes(self.verify())

    def test_protects_split_instruction(self):
        self.make(document(paragraph(run_xml("Prose ") + citation("guarded", parts=[" ADDIN NE.", "Ref." + GUID + citation_xml()]))))
        self.assert_rejects(self.edit("guarded", "changed"))
        self.assertFalse(self.out.exists())

    def test_protects_nested_results_and_outer_cached_tail(self):
        nested = field(" PAGE ", "nested visible")
        complex_ref = (
            marker("begin") + instruction(" ADDIN NE.Ref." + GUID + citation_xml())
            + marker("separate") + run_xml("outer start ") + nested
            + run_xml(" outer tail") + marker("end")
        )
        self.make(document(paragraph(complex_ref + run_xml(" editable prose"))))
        for protected in ("outer start", "nested visible", "outer tail"):
            with self.subTest(protected=protected):
                self.assert_rejects(self.edit(protected, "changed"))
                self.assertFalse(self.out.exists())
        self.assert_passes(self.edit("editable prose", "changed prose"))
        self.assert_passes(self.verify())
        self.assertIn(complex_ref.encode(), open_docx(self.out)["word/document.xml"])

    def test_protects_ne_nested_in_unrelated_word_field(self):
        payload = "Outer result"
        outer = (
            marker("begin") + instruction(" IF ")
            + marker("separate") + run_xml(payload)
            + citation("nested NoteExpress entry") + marker("end")
        )
        self.make(document(paragraph(outer + run_xml(" outside field"))))
        self.assert_rejects(self.edit("nested NoteExpress entry", "changed"))
        self.assertFalse(self.out.exists())
        self.assert_passes(self.edit("outside field", "changed prose"))
        self.assert_passes(self.verify())

    def test_bibliography_can_cross_paragraphs_and_appendix_remains_editable(self):
        self.make(
            document(
                paragraph(run_xml("Body ") + citation()),
                paragraph(marker("begin") + instruction(BIB) + marker("separate") + run_xml("First reference")),
                paragraph(run_xml("Second reference") + marker("end")),
                paragraph(run_xml("Appendix prose")),
            )
        )
        self.assert_rejects(self.edit("Second reference", "changed"))
        self.assertFalse(self.out.exists())
        self.assert_passes(self.edit("Appendix prose", "Expanded appendix"))
        self.assert_passes(self.verify())
        self.assertEqual(self.visible_paragraphs(self.out), ["Body [1]", "First reference", "Second reference", "Expanded appendix"])

    def test_word_simple_field_cache_is_protected(self):
        fld = f'<w:fldSimple w:instr={quoteattr(" ADDIN NE.Ref." + GUID)}>{run_xml("simple protected")}</w:fldSimple>'
        self.make(document(paragraph(fld + run_xml(" ordinary prose"))))
        self.assert_rejects(self.edit("simple protected", "changed"))
        self.assertFalse(self.out.exists())
        self.assert_passes(self.edit("ordinary prose", "new prose"))
        self.assert_passes(self.verify())

    def test_verify_rejects_changed_reference_uid_despite_same_field_counts(self):
        self.make(document(paragraph(citation())))
        self.mutate("word/document.xml", FIRST_UID, SECOND_UID)
        self.assert_rejects(self.verify())

    def test_verify_rejects_document_variable_payload_mutation(self):
        doc_vars = settings(("NE.Ref" + GUID, citation_xml()))
        self.make(document(paragraph(citation(inline=False))), doc_vars)
        self.mutate("word/settings.xml", FIRST_UID, SECOND_UID)
        self.assert_rejects(self.verify())

    def test_verify_rejects_changed_reference_result(self):
        self.make(document(paragraph(citation("original result"))))
        self.mutate("word/document.xml", "original result", "altered result")
        self.assert_rejects(self.verify())

    def test_verify_accepts_plain_text_change_with_unrelated_word_field(self):
        self.make(document(paragraph(run_xml("Old body. ") + field(" PAGE ", "2") + citation())))
        self.mutate("word/document.xml", "Old body.", "Updated body.")
        self.assert_passes(self.verify())

    def test_verify_rejects_changed_reference_in_header(self):
        header = f'<w:hdr xmlns:w="{W}">{paragraph(citation())}</w:hdr>'
        self.make(document(paragraph(run_xml("Main body."))), **{"word/header1.xml": header})
        self.mutate("word/header1.xml", FIRST_UID, SECOND_UID)
        self.assert_rejects(self.verify())

    def test_verifier_rejects_invalid_xml(self):
        self.make(document(paragraph(citation())))
        self.mutate("word/document.xml", "</w:p>", "</w:x>")
        self.assert_rejects(self.verify())

    def test_edit_rejects_unclosed_complex_field(self):
        self.make(
            document(
                paragraph(run_xml("editable prose ") + marker("begin") + instruction(" ADDIN NE.Ref." + GUID))
            )
        )
        self.assert_rejects(self.edit("editable prose", "changed"))
        self.assertFalse(self.out.exists())

    def test_edit_refuses_missing_ambiguous_and_cross_field_matches(self):
        self.make(document(paragraph(run_xml("Same text.")), paragraph(run_xml("Same text.")), paragraph(run_xml("left ") + citation() + run_xml(" right"))))
        for selection in ("missing text", "Same text.", "left  right", "left [1] right"):
            with self.subTest(selection=selection):
                self.assert_rejects(self.edit(selection, "changed"))
                self.assertFalse(self.out.exists())

    def test_batch_changes_both_sides_without_editing_the_field(self):
        self.make(document(paragraph(run_xml("leftside") + citation() + run_xml("rightside"))))
        edits = self.base / "edits.json"
        edits.write_text(json.dumps([{"old": "leftside", "new": "甲&乙"},
                                    {"old": "rightside", "new": " 后文 "}]), encoding="utf-8")
        self.assert_passes(self.cli("edit", self.source, "--edits", edits, "--out", self.out))
        self.assert_passes(self.verify())
        body = open_docx(self.out)["word/document.xml"].decode()
        self.assertIn("甲&amp;乙", body)
        self.assertIn(" 后文 ", body)
        self.assertIn(citation(), body)

    def test_overlapping_batch_fails_without_publishing(self):
        self.make(document(paragraph(run_xml("Original sentence.") + citation())))
        edits = self.base / "edits.json"
        edits.write_text(json.dumps([{"old": "Original sentence", "new": "A"},
                                    {"old": "sentence", "new": "B"}]), encoding="utf-8")
        self.assert_rejects(self.cli("edit", self.source, "--edits", edits, "--out", self.out))
        self.assertFalse(self.out.exists())

    def test_never_overwrites_output_or_opens_source_in_place(self):
        self.make(document(paragraph(run_xml("Old wording. ") + citation())))
        digest = hashlib.sha256(self.source.read_bytes()).digest()
        self.out.write_bytes(b"existing output")
        self.assert_rejects(self.edit("Old wording.", "New wording."))
        self.assert_rejects(self.edit("Old wording.", "New wording.", self.source))
        self.assertEqual(self.out.read_bytes(), b"existing output")
        self.assertEqual(hashlib.sha256(self.source.read_bytes()).digest(), digest)


if __name__ == "__main__":
    unittest.main()

