"""Regression fixtures for the export changes the skill is meant to catch."""

from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

import manuscript_qa as qa


PENDING = "【待核实：单位】"


def fixture(path, *, star="*", images=(b"first", b"second"), pending=PENDING,
            footnote="证据[1,2]。", refs=None):
    if refs is None:
        refs = ["[1] Author A. Title. https://doi.org/10.1234/a",
                "[2] Author B. Title. https://doi.org/10.1234/b"]
    def paragraph(value):
        return f"<w:p><w:r><w:t>{value}</w:t></w:r></w:p>"
    def image(number):
        return (f'<w:p><w:r><w:drawing><a:blip r:embed="rId{number}"/>'
                "</w:drawing></w:r></w:p>")
    parts = [
        paragraph("结果"), paragraph("3.1 固定标题"), paragraph(footnote),
        image(1), paragraph(f"图 1 指标。{star}表示与LOP组比较，*P &lt; 0.05。"),
        image(2), paragraph("图 2 指标。"),
        f'<w:p><w:r><w:rPr><w:color w:val="B00020"/></w:rPr>'
        f'<w:t>{pending}</w:t></w:r></w:p>',
        paragraph("参考文献"), *(paragraph(line) for line in refs),
    ]
    with ZipFile(path, "w") as doc:
        doc.writestr(
            "word/document.xml",
            f'<w:document xmlns:w="{qa.W[1:-1]}" xmlns:a="{qa.A[1:-1]}" '
            f'xmlns:r="{qa.R[1:-1]}"><w:body>{"".join(parts)}</w:body></w:document>',
        )
        doc.writestr(
            "word/_rels/document.xml.rels",
            "<Relationships>" + "".join(
                f'<Relationship Id="rId{i}" Target="media/image{i}.png"/>'
                for i in (1, 2)
            ) + "</Relationships>",
        )
        for i, data in enumerate(images, 1):
            doc.writestr(f"word/media/image{i}.png", data)


class VerifyTests(unittest.TestCase):
    def setUp(self):
        self.directory = TemporaryDirectory(dir=Path.cwd())
        self.addCleanup(self.directory.cleanup)
        self.source = Path(self.directory.name) / "source.docx"
        self.output = Path(self.directory.name) / "output.docx"
        fixture(self.source)
        self.baseline = qa.baseline_candidate(qa.read_docx(self.source))

    def verify(self, baseline=None, **changes):
        fixture(self.output, **changes)
        findings = qa.verify(baseline or self.baseline, self.output)["findings"]
        return {(item["status"], item["code"]) for item in findings}

    def test_unchanged_and_pending_remains_visible(self):
        findings = self.verify()
        self.assertNotIn("ERROR", {status for status, _ in findings})
        self.assertIn(("WARN", "PENDING_RETAINED"), findings)

    def test_lost_literal_star(self):
        self.assertIn(("ERROR", "CAPTION_SYMBOLS"), self.verify(star=""))
        self.assertIn(("ERROR", "CAPTION_LITERAL_MARKUP"), self.verify(star=r"\*"))

    def test_images_swapped_or_duplicated(self):
        self.assertIn(("ERROR", "SWAPPED_OR_DUPLICATE_IMAGE"),
                      self.verify(images=(b"second", b"first")))
        self.assertIn(("ERROR", "SWAPPED_OR_DUPLICATE_IMAGE"),
                      self.verify(images=(b"first", b"first")))

    def test_approved_image_replacement(self):
        baseline = deepcopy(self.baseline)
        baseline["approved_deltas"].append({
            "kind": "image_replaced", "id": "fig_1", "approval": "Author approved this fixture.",
            "expected_new_sha256": qa.digest(b"new image"),
        })
        self.assertIn(("APPROVED_CHANGE", "IMAGE_REPLACED"),
                      self.verify(baseline, images=(b"new image", b"second")))
        self.assertIn(("ERROR", "WRONG_IMAGE_HASH"),
                      self.verify(baseline, images=(b"wrong image", b"second")))
        del baseline["approved_deltas"][0]["expected_new_sha256"]
        self.assertIn(("WARN", "APPROVED_IMAGE_REQUIRES_HASH"),
                      self.verify(baseline, images=(b"new image", b"second")))

    def test_unapproved_and_approved_pending_resolution(self):
        self.assertIn(("ERROR", "UNAPPROVED_PLACEHOLDER_LOST"), self.verify(pending=""))
        baseline = deepcopy(self.baseline)
        baseline["approved_deltas"].append({
            "kind": "placeholder_resolved", "id": "pending_1",
            "approval": "Author confirmed the replacement.", "expected_text": "测量单位已确认。",
        })
        self.assertIn(("APPROVED_CHANGE", "APPROVED_RESOLVED"),
                      self.verify(baseline, pending="测量单位已确认。"))
        self.assertIn(("ERROR", "APPROVED_PLACEHOLDER_REPLACEMENT_MISSING"),
                      self.verify(baseline, pending=""))

    def test_reference_renumbering_and_replacement(self):
        baseline = deepcopy(self.baseline)
        baseline["expected"]["require_all_references_cited"] = True
        baseline["expected"]["require_first_citation_order"] = True
        baseline["approved_deltas"].append({
            "kind": "references_changed", "id": "references", "approval": "Author approved refs.",
            "added_ref_keys": ["doi:10.1234/c"], "removed_ref_keys": ["doi:10.1234/a"],
            "renumber_allowed": True,
        })
        revised = ["[1] Author B. Title. https://doi.org/10.1234/b",
                   "[2] Author C. Title. https://doi.org/10.1234/c"]
        self.assertIn(("ERROR", "REFERENCE_SET"), self.verify(refs=revised))
        findings = self.verify(baseline, refs=revised)
        self.assertNotIn("ERROR", {status for status, _ in findings})
        self.assertIn(("APPROVED_CHANGE", "REFERENCE_DELTA_APPLIED"), findings)
        self.assertIn(("ERROR", "CITATION_TARGETS"),
                      self.verify(baseline, refs=revised, footnote="证据[1–3]。"))

    def test_repeated_caption_before_image_layout(self):
        def p(i, text="", images=()):
            return {"index": i, "text": text, "images": list(images), "direct_italic_cjk": []}
        figures, _ = qa.map_figures(
            [p(1, "图 1 指标"), p(2, images=[{"sha256": "a"}]),
             p(3, "图 2 指标"), p(4, images=[{"sha256": "b"}])]
        )
        self.assertEqual([figure["id"] for figure in figures], ["fig_1", "fig_2"])


if __name__ == "__main__":
    unittest.main()
