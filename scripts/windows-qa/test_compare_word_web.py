"""Small deterministic checks for the optional PDF comparator."""

from pathlib import Path
import runpy
import unittest

tools = runpy.run_path(str(Path(__file__).with_name("compare-word-web.py")))


def line(value, x=0, y=0):
    return [(c, i + x, y) for i, c in enumerate(value)]


class Anchors(unittest.TestCase):
    def test_never_joins_across_pages_or_uses_duplicate_windows(self):
        token = "abcdefghijk"
        shared = tools["index"]([line(token), line(token)])
        self.assertIsNone(shared[token])
        self.assertEqual(tools["index"]([line(token[:6]), line(token[6:])]), {})

    def test_page_and_both_coordinates_must_match(self):
        token = "abcdefghijk"
        compare = tools["compare"]
        self.assertEqual(compare([line(token)], [line(token, 3, -3)])["within3pt"], 1)
        self.assertEqual(compare([line(token)], [line(token, 3.01)])["within3pt"], 0)
        self.assertEqual(compare([line(token)], [line(token, 0, -3.01)])["within3pt"], 0)
        shifted = compare([line(token)], [[], line(token)])
        self.assertEqual((shifted["anchors"], shifted["samePage"], shifted["within3pt"]), (1, 0, 0))

    def test_fixed_denominator_records_both_improvements_and_losses(self):
        a = line("abcdefghijk")
        b = line("12345") + line("678901", 5, 11)
        c = line("zyxwvutsrqp")
        report = tools["common_anchors"]([a, b, c], [a, line("12345678901"), []],
                                         [line("abcdefghijk", 10), b, c])
        self.assertEqual(report, {
            "anchors": 2, "beforeWithin3pt": 1, "afterWithin3pt": 1, "gained": 1, "lost": 1,
            "wordLineStarts": 1, "beforeSharedLineStarts": 0, "afterSharedLineStarts": 1,
        })

    def test_each_conversion_has_its_own_word_reference(self):
        old = line("12345") + line("678901", 5, 11)
        new = line("12345678901", 20)
        moved = line("abcdefghijk")
        repeated = line("zyxwvutsrqp")
        report = tools["common_anchors"](
            [new, moved, repeated], [old, line("abcdefghijk", 10), repeated],
            [new, moved, repeated], [old, moved, repeated, repeated])
        self.assertEqual(report, {
            "anchors": 2, "beforeWithin3pt": 1, "afterWithin3pt": 2, "gained": 1, "lost": 0,
            "beforeWordLineStarts": 1, "wordLineStarts": 0,
            "beforeSharedLineStarts": 1, "afterSharedLineStarts": 0,
        })


class PrintScales(unittest.TestCase):
    def test_detects_the_final_digit_even_in_a_repeated_short_header(self):
        header = line("page2of2")
        wrapped = header[:-1] + line("2", x=1, y=12)
        report = tools["compare_scale"]([header, header], [header, wrapped])
        self.assertFalse(report["ok"])
        self.assertEqual(report["comparedChars"], 16)
        self.assertEqual(report["changedLineStarts"], 1)
        self.assertEqual(report["firstChangedLine"], {"page": 2, "character": 8})
        self.assertEqual(report["outside3pt"], 1)

    def test_changed_content_and_empty_samples_cannot_pass(self):
        compare = tools["compare_scale"]
        self.assertFalse(compare([[]], [[]])["ok"])
        report = compare([line("abc"), line("two")], [line("bac")])
        self.assertEqual(report["differentTextPages"], [1, 2])
        self.assertEqual(report["comparedChars"], 0)
        self.assertFalse(report["ok"])

    def test_each_line_transition_matters_even_inside_coordinate_tolerance(self):
        a = line("ab")
        b = line("a", y=-2.5) + line("b", x=1, y=2.5)
        compare = tools["compare_scale"]
        self.assertTrue(compare([a, a], [line("ab", x=3), line("ab", y=3)])["ok"])
        self.assertFalse(compare([a], [line("ab", x=3.01)])["ok"])
        self.assertFalse(compare([a], [b])["ok"])


if __name__ == "__main__":
    unittest.main()
