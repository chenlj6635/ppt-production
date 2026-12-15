import json
from types import SimpleNamespace
from pathlib import Path
import sys
import tempfile
import unittest

from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt

SCRIPTS = Path(__file__).resolve().parents[1] / "skills/ppt-production/scripts"
sys.path.insert(0, str(SCRIPTS))
import ppt  # noqa: E402
import project_index  # noqa: E402


class DecisionTests(unittest.TestCase):
    def setUp(self):
        self.base = {
            "schema": 1,
            "engine": "wps",
            "tool": "tool-hash",
            "dpi": 120,
            "shared": "shared-hash",
            "pages": [
                {
                    "id": str(i),
                    "part": f"ppt/slides/slide{i}.xml",
                    "source": f"source-{i}",
                    "pixel": f"pixel-{i}",
                }
                for i in range(1, 8)
            ],
        }

    def test_only_changed_target_and_adjacent_pages_need_reading(self):
        changed = json.loads(json.dumps(self.base))
        changed["pages"][3]["pixel"] = "changed-render"
        result = ppt.decide(changed, self.base, [4])
        self.assertEqual(result["changed"], [4])
        self.assertEqual(result["required"], [3, 4, 5])
        self.assertEqual(result["reuse"], [1, 2, 6, 7])

    def test_no_baseline_requires_all_pages(self):
        self.assertEqual(
            ppt.decide(self.base, None, [4])["required"],
            list(range(1, 8)),
        )

    def test_global_changes_require_full_review(self):
        for key, value in (
            ("engine", "powerpoint"),
            ("tool", "new-tool"),
            ("dpi", 144),
            ("shared", "new-shared"),
        ):
            with self.subTest(key=key):
                current = {**self.base, key: value}
                self.assertEqual(
                    ppt.decide(current, self.base, [4])["required"],
                    list(range(1, 8)),
                )

    def test_page_order_changes_require_full_review(self):
        current = {**self.base, "pages": list(reversed(self.base["pages"]))}
        self.assertEqual(
            ppt.decide(current, self.base, [4])["required"],
            list(range(1, 8)),
        )

    def test_final_review_requires_every_page(self):
        self.assertEqual(
            ppt.decide(self.base, self.base, [], final=True)["required"],
            list(range(1, 8)),
        )

    def test_invalid_or_tampered_baseline_is_rejected(self):
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "visual.json"
            path.write_text('{"not": "a receipt"}', encoding="utf8")
            self.assertIsNone(ppt.baseline(path))


class RevisionTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.source = self.root / "source.pptx"
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        shape = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
        run = shape.text_frame.paragraphs[0].add_run()
        run.text = "Before"
        run.font.size = Pt(24)
        deck.save(self.source)
        self.shape_id = str(shape.shape_id)

    def tearDown(self):
        self.tmp.cleanup()

    def test_exact_text_replacement_preserves_source_and_is_no_clobber(self):
        plan = self.root / "edits.json"
        plan.write_text(
            json.dumps(
                [{"page": 1, "id": self.shape_id, "old": "Before", "new": "After"}]
            ),
            encoding="utf8",
        )
        output = self.root / "revised.pptx"
        original_hash = ppt.digest(self.source)
        ppt.replace(SimpleNamespace(src=self.source, out=output, plan=plan))
        self.assertEqual(ppt.digest(self.source), original_hash)
        revised = Presentation(output)
        self.assertEqual(revised.slides[0].shapes[0].text, "After")
        self.assertEqual(
            revised.slides[0].shapes[0].text_frame.paragraphs[0].runs[0].font.size,
            Pt(24),
        )
        with self.assertRaises(FileExistsError):
            ppt.replace(SimpleNamespace(src=self.source, out=output, plan=plan))

    def test_repeated_target_text_is_rejected_without_output(self):
        deck = Presentation(self.source)
        text_box = deck.slides[0].shapes[0]
        text_box.text_frame.paragraphs[0].add_run().text = " Before"
        deck.save(self.source)
        plan = self.root / "edits.json"
        plan.write_text(
            json.dumps(
                [{"page": 1, "id": self.shape_id, "old": "Before", "new": "After"}]
            ),
            encoding="utf8",
        )
        output = self.root / "revised.pptx"
        with self.assertRaises(ValueError):
            ppt.replace(SimpleNamespace(src=self.source, out=output, plan=plan))
        self.assertFalse(output.exists())

    def test_image_extraction_keeps_original_bytes(self):
        image = self.root / "source.png"
        Image.new("RGB", (16, 12), "navy").save(image)
        deck = Presentation(self.source)
        picture = deck.slides[0].shapes.add_picture(str(image), Inches(1), Inches(2))
        deck.save(self.source)
        output = self.root / "extracted.png"
        ppt.extract(
            SimpleNamespace(
                src=self.source, page=1, id=str(picture.shape_id), out=output
            )
        )
        self.assertEqual(output.read_bytes(), image.read_bytes())


class ProjectIndexTests(unittest.TestCase):
    def test_catalog_uses_relative_paths_and_incremental_build(self):
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory) / "project"
            deck_dir = root / "PPT"
            deck_dir.mkdir(parents=True)
            image = root / "figure.png"
            Image.new("RGB", (24, 16), "darkred").save(image)

            deck = Presentation()
            slide = deck.slides.add_slide(deck.slide_layouts[6])
            slide.shapes.add_textbox(
                Inches(1), Inches(0.5), Inches(6), Inches(0.7)
            ).text = "Thermal mechanism"
            slide.shapes.add_picture(str(image), Inches(1), Inches(1.5))
            deck.save(deck_dir / "report.pptx")
            (root / "tmp").mkdir()
            (root / "tmp" / "draft.pptx").write_bytes(b"skipped")
            out = deck_dir / "项目素材索引"

            project_index.build(root, out)
            catalog_path = out / "catalog.json"
            catalog = json.loads(catalog_path.read_text(encoding="utf8"))
            self.assertEqual(list(catalog["files"]), ["PPT/report.pptx"])
            self.assertEqual(sum(map(len, catalog["refs"].values())), 1)
            serialized = catalog_path.read_text(encoding="utf8")
            self.assertNotIn(str(root), serialized)
            self.assertTrue((out / "项目素材检索.html").is_file())

            old_catalog_hash = ppt.digest(catalog_path)
            project_index.build(root, out)
            self.assertEqual(ppt.digest(catalog_path), old_catalog_hash)


if __name__ == "__main__":
    unittest.main()
