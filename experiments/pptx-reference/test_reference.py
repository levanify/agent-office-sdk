import json
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

import pymupdf
from lxml import etree
from PIL import Image

from fixtures import DECKS, HERE, build
from probes import marks, measure
from reference import compare_words, delta, harvest, require_reference
from regression import changed, signatures


class Lab(unittest.TestCase):
    def test_unchanged(self):
        words = [["(12)", 120, 180], ["12%", 157, 190]]
        self.assertEqual(compare_words(words, words), [])
        self.assertEqual(compare_words(words, [["12%", 158, 189], ["(12)", 118, 180]]), [])

    def test_move_each_native_word_in_isolation(self):
        refs = json.loads((HERE / "powerpoint.json").read_text())
        count = 0
        for ref in refs.values():
            for page in ref["pages"]:
                for group in page["words"]:
                    self.assertFalse(compare_words(group, group))
                    for i, (text, x, y) in enumerate(group):
                        shifted = group.copy()
                        shifted[i] = [text, x + 6, y]
                        self.assertTrue(compare_words(group, shifted), shifted[i])
                        count += 1
        self.assertEqual(count, 338)

    def test_same_figure_wrong_bar(self):
        self.assertTrue(compare_words([["42%", 120, 180]], [["42%", 157, 180]]))

    def test_distance_boundary_and_swapped_labels(self):
        target = [["42%", 100, 75]]
        self.assertFalse(compare_words(target, [["42%", 104, 75]]))
        self.assertTrue(compare_words(target, [["42%", 106, 75]]))
        self.assertTrue(compare_words(target, target * 2))
        self.assertTrue(compare_words([["8", 0, 0], ["9", 10, 0]], [["9", 0, 0], ["8", 10, 0]]))

    def test_nearest_first_would_lose_a_match(self):
        self.assertFalse(compare_words([["7", 4, 0], ["7", 0, 0]], [["7", 3, 0], ["7", 8, 0]]))

    def test_sign_and_format(self):
        for label in ("12", "-12", "(12%)", "12.00"):
            self.assertTrue(compare_words([["(12)", 120, 180]], [[label, 120, 180]]))

    def test_repeated_values_need_independent_matches(self):
        self.assertTrue(compare_words([["7", 120, 180], ["7", 125, 180]], [["7", 120, 180]]))
        self.assertTrue(compare_words([], [["7", 125, 180]]))

    def test_missing_marks(self):
        blank = Image.new("RGB", (1440, 810), "white")
        for i in range(1, 6):
            checks = marks("exhibits", i)
            self.assertTrue(checks)
            for check in checks:
                self.assertFalse(measure(blank, check), check)

    def test_stale_or_unidentified_reference(self):
        for data in ({}, {"sha256": "a"}, {"sha256": "b", "build": "16", "fonts": ["Arial"]}):
            with self.assertRaises(ValueError):
                require_reference(data, "a", 1)

    def test_no_figure_on_blank_slide(self):
        with TemporaryDirectory() as temp:
            pdf = Path(temp) / "empty.pdf"
            with pymupdf.open() as doc:
                for _ in range(5):
                    doc.new_page(width=960, height=540)
                doc.save(pdf)
            with self.assertRaises(ValueError):
                harvest("exhibits", pdf)

    def test_a_recovery_cannot_mask_a_new_failure(self):
        row = {"page": 1, "anchors": 1, "probes": 2, "pdf": ["line"], "png": [], "words": []}
        data = {"test": {"pages": [row], "diagnostics": {}}}
        known = signatures(data)
        row["pdf"] = ["bar"]
        self.assertEqual(changed(data, known), ["test/1/pdf"])
        row["pdf"] = []
        self.assertEqual(changed(data, known), ["test/1/pdf"])

    def test_generated_decks_match_the_captured_inputs(self):
        refs = json.loads((HERE / "powerpoint.json").read_text())
        with TemporaryDirectory() as temp:
            for key, count in DECKS.items():
                path, digest = build(key, Path(temp) / key)
                require_reference(refs[key], digest, count)
                with ZipFile(path) as src:
                    charts = [
                        n for n in src.namelist() if n.startswith("ppt/charts/chart") and n.endswith(".xml")
                    ]
                    self.assertEqual(len(charts), 20 if key == "labels" else count)
                    self.assertEqual(len(charts), sum(n.endswith(".xlsx") for n in src.namelist()))
                    if key == "labels":
                        self.paired_inputs(src)

    def paired_inputs(self, src):
        c = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
        for i, flag in enumerate(("showVal", "sourceLinked", "showCatName", "showSerName", "showPercent")):
            variants = set()
            for j, spelling in enumerate(("1", "true", None, "false")):
                root = etree.fromstring(src.read(f"ppt/charts/chart{4 * i + j + 1}.xml"))
                name, key = ("numFmt", flag) if flag == "sourceLinked" else (flag, "val")
                node = root.find(".//" + c + "dLbl/" + c + name)
                self.assertEqual(node.get(key), spelling)
                node.set(key, "1")
                variants.add(etree.tostring(root, method="c14n"))
            self.assertEqual(len(variants), 1)

    def test_identical_images(self):
        a = Image.new("RGB", (12, 12), "white")
        self.assertEqual(delta(a, a)[0], 0)
        b = a.copy()
        b.putpixel((2, 4), (0, 0, 0))
        self.assertGreater(delta(a, b)[0], 0)


if __name__ == "__main__":
    unittest.main()
