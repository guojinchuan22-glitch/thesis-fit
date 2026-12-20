"""Regression tests for bundled synthetic fixtures only. Does not need Office."""

import sys
import tempfile
import unittest
from copy import deepcopy
from pathlib import Path
from unittest.mock import patch

from lxml import etree as X

BASE = Path(__file__).resolve().parent
sys.path.insert(0, str(BASE / "thesis-fit" / "scripts"))
import fit  # noqa: E402

W = fit.W
T = BASE / "cases" / "学校新模板.docx"
S = BASE / "cases" / "毕业论文.docx"
J = BASE / "cases" / "甲刊投稿稿.docx"
K = BASE / "cases" / "乙刊模板.docx"


def red(z):
    return [
        fit.text(r)
        for r in fit.xml(z[fit.MAIN]).iter(W + "r")
        if fit.attr(r.find(W + "rPr/" + W + "color")) == "D52D21"
    ]


def inject(data, kind):
    parts = dict(data)
    tree = fit.xml(data[fit.MAIN])
    if kind == "number":
        next(
            t for t in tree.find(".//" + W + "tbl").iter(W + "t") if t.text == "8"
        ).text = "9"
    elif kind == "citation":
        next(t for t in tree.iter(W + "t") if t.text == "[1]").text = "[2]"
    elif kind == "index":
        next(tree.iter(W + "vertAlign")).set(W + "val", "subscript")
    elif kind == "header":
        parts["word/header1.xml"] += b" "
    elif kind == "page":
        parts["word/footer1.xml"] = parts["word/footer1.xml"].replace(
            b" PAGE ", b" NUMPAGES "
        )
    elif kind == "removed":
        del parts["word/styles.xml"]
    parts[fit.MAIN] = X.tostring(tree, encoding="utf8")
    return parts


class TestFit(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.path = Path(self.tmp.name)
        self.out = self.path / "result"
        self.orig = fit.read_doc(S)

    def saved(self):
        return fit.read_doc(self.out / "换版副本.docx")

    def variant(self, root):
        path = self.path / "test.docx"
        fit.dump(self.orig, root, path)
        return path

    def test_style_ids_and_colors(self):
        prev = T.read_bytes(), S.read_bytes()
        log = fit.run(S, T, self.out, clear="d52d21")
        self.assertEqual(prev, (T.read_bytes(), S.read_bytes()))
        self.assertEqual(red(self.saved()), ["时刻"])
        self.assertEqual(log["checked"]["characters"], 283)
        self.assertEqual(log["checked"]["cells"], 16)
        self.assertEqual(log["checked"]["superscripts"], 1)
        self.assertEqual(log["changed"], 10)
        self.assertEqual([r["n"] for r in log["rows"] if r["review"]], [9, 11, 12])
        self.assertIn("段前　7 磅 → 11 磅", log["rows"][0]["changes"])
        self.assertTrue(any("2.1" in m for m in log["rows"][8]["review"]))
        doc = fit.Document(self.saved())
        for i, size in enumerate((36, 30, 24, 24)):
            self.assertEqual(doc.info(doc.paras[i])[1]["sz"]["val"], str(size))
        self.assertEqual(doc.info(doc.paras[0])[1]["jc"]["val"], "center")
        self.assertEqual(doc.info(doc.paras[3])[1]["ind"]["firstLine"], "480")
        self.assertEqual(
            X.tostring(doc.body.find(W + "tbl")),
            X.tostring(fit.Document(self.orig).body.find(W + "tbl")),
        )
        self.assertEqual(
            fit.run(
                self.out / "换版副本.docx",
                T,
                self.path / "check",
                clear="D52D21",
                audit=True,
            )["changed"],
            0,
        )

    def test_default_color(self):
        fit.run(S, T, self.out)
        self.assertEqual(red(self.saved()), ["只有书包", "时刻"])

    def test_audit_no_docx(self):
        fit.run(S, T, self.out, audit=True)
        self.assertFalse(list(self.out.glob("*.docx")))

    def test_journal(self):
        log = fit.run(J, K, self.out, mode="journal")
        self.assertEqual(log["changed"], 12)
        self.assertEqual(log["checked"]["superscripts"], 1)
        self.assertFalse(any("目录" in v for v in log["notes"]))
        self.assertTrue(any("页眉" in v for v in log["notes"]))
        self.assertEqual(
            fit.Document(self.saved()).info(fit.Document(self.saved()).paras[0])[1][
                "jc"
            ]["val"],
            "center",
        )
        self.assertEqual(
            fit.read_doc(J)["word/header1.xml"], self.saved()["word/header1.xml"]
        )

    def test_guard_injections(self):
        for kind in ["number", "citation", "index", "header", "page", "removed"]:
            with self.subTest(kind=kind), self.assertRaises(ValueError):
                fit.guard(self.orig, inject(self.orig, kind))

    def test_bad_candidate_not_published(self):
        dump = fit.dump

        def broken(original, root, path):
            next(
                t for t in root.find(".//" + W + "tbl").iter(W + "t") if t.text == "8"
            ).text = "9"
            dump(original, root, path)

        with (
            patch.object(fit, "dump", broken),
            self.assertRaisesRegex(ValueError, "第 2 行第 2 列"),
        ):
            fit.run(S, T, self.out)
        self.assertFalse(self.out.exists())
        self.assertFalse(list(self.path.iterdir()))

    def test_manual_skip(self):
        report = fit.run(
            S, T, self.out, mapping={"source": {"7": "skip"}}, clear="D52D21"
        )
        self.assertEqual(report["changed"], 9)
        self.assertEqual(red(self.saved()), ["只有书包", "时刻"])

    def test_ambiguous_template(self):
        root = fit.Document(self.orig)
        p = root.paras[0]
        q = deepcopy(p)
        fit.write_value(fit.prop(q, "pPr"), "jc", {"val": "right"})
        p.addnext(q)
        root.paras = [p, q]
        plans, notes = fit.profile(root, {})
        self.assertNotIn("h1", plans)
        self.assertTrue(notes)
        self.assertEqual(
            fit.profile(root, {"2": "h1"})[0]["h1"][1]["jc"]["val"], "right"
        )

    def test_explicit_mapping(self):
        log = fit.run(S, T, self.out, mapping={"source": {"9": "h2"}})
        self.assertEqual(log["rows"][8]["kind"], "二级标题")
        self.assertTrue(log["rows"][8]["review"])
        self.assertEqual(
            fit.Document(self.saved()).paras[8].find(".//" + W + "sz").get(W + "val"),
            "30",
        )

    def test_mismatch_sections(self):
        doc = fit.Document(self.orig)
        fit.prop(doc.paras[3], "pPr").append(deepcopy(doc.sections[-1]))
        log = fit.run(self.variant(doc.root), T, self.out)
        self.assertFalse(log["margins"])
        self.assertTrue(any("分节数量" in v for v in log["notes"]))

    def test_field_kept(self):
        doc = fit.Document(self.orig)
        p = doc.paras[4]
        X.SubElement(p, W + "fldSimple", {W + "instr": " PAGE "})
        log = fit.run(self.variant(doc.root), T, self.out)
        self.assertTrue(log["rows"][4]["review"])
        self.assertEqual(X.tostring(p), X.tostring(fit.Document(self.saved()).paras[4]))

    def test_escaped_html(self):
        tree = fit.xml(self.orig[fit.MAIN])
        next(tree.iter(W + "t")).text = "</script><span>试验</span>"
        fit.run(self.variant(tree), T, self.out)
        self.assertNotIn(
            "</script><span>", (self.out / "换版报告.html").read_text("utf8")
        )

    def test_prevent_overwrite(self):
        self.out.mkdir()
        with self.assertRaises(ValueError):
            fit.run(S, T, self.out)
        self.assertFalse(list(self.out.iterdir()))

    def test_wrong_files_and_options(self):
        bad = self.path / "bad.docx"
        bad.write_bytes(b"broken")
        with self.assertRaises(fit.BadZipFile):
            fit.run(bad, T, self.out)
        for args in [
            {"clear": "ZZXY00"},
            {"mapping": {"source": {"999": "h2"}}},
            {"mapping": {"invalid": {}}},
        ]:
            with self.assertRaises(ValueError):
                fit.run(S, T, self.out, **args)
        with self.assertRaises(ValueError):
            fit.run(S, S, self.out)
        self.assertFalse(self.out.exists())

    def test_partial_inherited_indent(self):
        original = dict(self.orig)
        styles = fit.xml(original[fit.STYLES])
        normal = next(s for s in styles if fit.attr(s, "styleId") == "Normal")
        normal.find(".//" + W + "ind").set(W + "left", "240")
        original[fit.STYLES] = X.tostring(styles)
        tmp = self.path / "继承测试.docx"
        fit.dump(original, fit.xml(original[fit.MAIN]), tmp)
        log = fit.run(tmp, T, self.out)
        self.assertTrue(any("两侧缩进" in v for v in log["rows"][4]["review"]))
        self.assertEqual(
            fit.run(self.out / "换版副本.docx", T, self.path / "check", audit=True)[
                "changed"
            ],
            0,
        )

    def test_rerun_same_data(self):
        fit.run(S, T, self.out)
        fit.run(S, T, self.path / "new")
        for file in self.out.iterdir():
            self.assertEqual(
                file.read_bytes(), (self.path / "new" / file.name).read_bytes()
            )

    def test_audit_color_code(self):
        info = fit.run(S, T, self.out, audit=True)
        self.assertIn("#D52D21", "".join(info["rows"][6]["review"]))

    def test_empty_document(self):
        doc = fit.Document(self.orig)
        for p in doc.paras:
            doc.body.remove(p)
        with self.assertRaises(ValueError):
            fit.run(self.variant(doc.root), T, self.out)
        self.assertFalse(self.out.exists())


if __name__ == "__main__":
    unittest.main(verbosity=2)
