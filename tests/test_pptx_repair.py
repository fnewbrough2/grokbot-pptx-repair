"""Round-trip tests for the pre-delivery checker and repair CLI."""
from __future__ import annotations

import re
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
PY = sys.executable
CHECK = [PY, str(ROOT / "pptx_check.py"), "--no-libreoffice"]
REPAIR = [PY, str(ROOT / "pptx_repair.py")]


def run(args):
    result = subprocess.run(args, capture_output=True, text=True)
    output = (result.stdout or "") + (result.stderr or "")
    return result.returncode, output


def problem_lines(output):
    return [line for line in output.splitlines() if line.startswith("PROBLEM:")]


def build_raw(path: Path) -> None:
    from pptx import Presentation
    from pptx.util import Inches

    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    shape = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(5), Inches(1))
    shape.text_frame.text = "Hello"
    presentation.save(path)


def load_zip(path):
    with zipfile.ZipFile(path) as zf:
        infos = zf.infolist()
        names = [info.filename for info in infos]
        blobs = {info.filename: zf.read(info.filename) for info in infos}
        dates = {info.filename: info.date_time for info in infos}
    return names, blobs, dates


def save_zip(path, names, blobs, dates, content_types_first=True):
    ordered = []
    if content_types_first and "[Content_Types].xml" in blobs:
        ordered.append("[Content_Types].xml")
    for name in names:
        if name not in ordered and name in blobs:
            ordered.append(name)
    for name in blobs:
        if name not in ordered:
            ordered.append(name)
    with zipfile.ZipFile(path, "w") as zf:
        for name in ordered:
            info = zipfile.ZipInfo(name, dates.get(name, (1980, 1, 1, 0, 0, 0)))
            info.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(info, blobs[name])


def edit_parts(src, dest, mutator, content_types_first=True, names_override=None):
    names, blobs, dates = load_zip(src)
    updated = {}
    for name, blob in blobs.items():
        if name.endswith(".xml") or name.endswith(".rels"):
            text = blob.decode("utf-8")
            text = mutator(name, text)
            updated[name] = text.encode("utf-8")
        else:
            updated[name] = blob
    extra_names, extra_blobs = mutator("__extra__", None) or ([], {})
    for name, blob in extra_blobs.items():
        updated[name] = blob
        if name not in names:
            names.append(name)
    if names_override is not None:
        names = names_override(names)
    save_zip(dest, names, updated, dates, content_types_first=content_types_first)


class RepairTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls._td = tempfile.TemporaryDirectory()
        root = Path(cls._td.name)
        raw = root / "raw.pptx"
        build_raw(raw)
        cls.raw_bytes = raw.read_bytes()
        clean = root / "clean.pptx"
        code, output = run(REPAIR + ["fix", str(raw), "-o", str(clean), "--no-libreoffice"])
        if code != 0:
            raise AssertionError(f"could not produce a clean deck:\n{output}")
        code, output = run(CHECK + [str(clean)])
        if code != 0:
            raise AssertionError(f"repaired baseline is not clean:\n{output}")
        cls.clean_bytes = clean.read_bytes()

    @classmethod
    def tearDownClass(cls):
        cls._td.cleanup()

    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.addCleanup(self.tmp.cleanup)
        self.dir = Path(self.tmp.name)

    def copy_clean(self, name="clean.pptx"):
        path = self.dir / name
        path.write_bytes(self.clean_bytes)
        return path

    def check(self, path):
        return run(CHECK + [str(path)])

    def fix(self, src, dest):
        return run(REPAIR + ["fix", str(src), "-o", str(dest), "--no-libreoffice"])

    def assert_clean(self, path):
        code, output = self.check(path)
        self.assertEqual(code, 0, output)
        self.assertFalse(problem_lines(output), output)
        return output

    def test_generated_deck_has_stale_app_counts_and_fix_clears_them(self):
        raw = self.dir / "raw.pptx"
        raw.write_bytes(self.raw_bytes)
        code, output = self.check(raw)
        self.assertEqual(code, 1, output)
        problems = problem_lines(output)
        self.assertTrue(any("<Slides>=0" in line for line in problems), output)
        self.assertTrue(any("Slide Titles" in line for line in problems), output)
        self.assertFalse(any("placeholder" in line for line in problems), output)
        fixed = self.dir / "raw-fixed.pptx"
        code, output = self.fix(raw, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        self.assertEqual(list(self.dir.glob("*.bak-*")), [])

    def test_stale_slide_count_on_a_clean_deck(self):
        def mutate(name, text):
            if name == "docProps/app.xml":
                text = re.sub(r"(<[^<>]*Slides>)1(</[^<>]*Slides>)", r"\g<1>99\2", text, count=1)
            return text

        broken = self.dir / "stale.pptx"
        edit_parts(self.copy_clean(), broken, mutate)
        code, output = self.check(broken)
        self.assertNotEqual(code, 0)
        self.assertIn("<Slides>=99", output)
        fixed = self.dir / "stale-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)

    def test_xml_space_on_text_runs(self):
        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace("<a:t>", '<a:t xml:space="preserve">', 1)
            return text

        broken = self.dir / "space.pptx"
        edit_parts(self.copy_clean(), broken, mutate)
        code, output = self.check(broken)
        self.assertEqual(code, 1, output)
        self.assertEqual(len(problem_lines(output)), 1, output)
        self.assertIn("xml:space on <a:t>", output)
        fixed = self.dir / "space-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        with zipfile.ZipFile(fixed) as zf:
            slide = zf.read("ppt/slides/slide1.xml")
        self.assertNotIn(b"xml:space", slide)
        self.assertIn(b">Hello<", slide)

    def test_arrow_preset_adjust_guides(self):
        arrow = """<p:sp><p:nvSpPr><p:cNvPr id="40" name="Arrow 40"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="400000" cy="200000"/></a:xfrm><a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 50000"/><a:gd name="adj2" fmla="val 40000"/></a:avLst></a:prstGeom></p:spPr></p:sp>"""

        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace("</p:spTree>", arrow + "</p:spTree>", 1)
            return text

        broken = self.dir / "arrow.pptx"
        edit_parts(self.copy_clean(), broken, mutate)
        code, output = self.check(broken)
        self.assertEqual(code, 1, output)
        self.assertIn("arrow preset rightArrow has adjust guides", output)
        fixed = self.dir / "arrow-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        with zipfile.ZipFile(fixed) as zf:
            slide = zf.read("ppt/slides/slide1.xml")
        self.assertNotIn(b"<a:gd", slide)
        self.assertIn(b'<a:prstGeom prst="rightArrow"><a:avLst/></a:prstGeom>', slide)

    def test_percent_strings(self):
        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace(
                    "<a:p>",
                    '<a:p><a:pPr><a:buSzPct val="100%"/></a:pPr>',
                    1,
                )
            return text

        broken = self.dir / "percent.pptx"
        edit_parts(self.copy_clean(), broken, mutate)
        code, output = self.check(broken)
        self.assertEqual(code, 1, output)
        self.assertIn('val="100%"', output)
        self.assertIn("percent string", output)
        fixed = self.dir / "percent-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        with zipfile.ZipFile(fixed) as zf:
            slide = zf.read("ppt/slides/slide1.xml")
        self.assertIn(b'val="100000"', slide)
        self.assertNotIn(b"100%", slide)

    def test_wrong_zip_entry_order(self):
        src = self.copy_clean()
        names, blobs, dates = load_zip(src)
        relative = [name for name in names if name != "[Content_Types].xml"]
        broken = self.dir / "order.pptx"
        save_zip(
            broken,
            relative + ["[Content_Types].xml"],
            blobs,
            dates,
            content_types_first=False,
        )
        with zipfile.ZipFile(broken) as zf:
            self.assertNotEqual(zf.namelist()[0], "[Content_Types].xml")
        code, output = self.check(broken)
        self.assertEqual(code, 1, output)
        self.assertIn("[Content_Types].xml is not the first entry", output)
        fixed = self.dir / "order-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        with zipfile.ZipFile(fixed) as zf:
            repaired = zf.namelist()
            self.assertEqual(repaired[0], "[Content_Types].xml")
            self.assertEqual(
                [name for name in repaired if name != "[Content_Types].xml"],
                relative,
            )
            self.assertTrue(all(info.compress_type == zipfile.ZIP_DEFLATED for info in zf.infolist()))

    def test_shared_master_theme(self):
        import pptx

        template = (Path(pptx.__file__).parent / "templates" / "notesMaster.xml").read_bytes()
        notes_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>
""".encode("utf-8")

        def mutate(name, text):
            if name == "ppt/presentation.xml":
                text = text.replace(
                    "</p:sldMasterIdLst>",
                    '</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId id="2147483690" r:id="rId20"/></p:notesMasterIdLst>',
                    1,
                )
            elif name == "ppt/_rels/presentation.xml.rels":
                text = text.replace(
                    "</Relationships>",
                    '<Relationship Id="rId20" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster" Target="notesMasters/notesMaster1.xml"/></Relationships>',
                    1,
                )
            elif name == "[Content_Types].xml":
                text = text.replace(
                    "</Types>",
                    '<Override PartName="/ppt/notesMasters/notesMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"/></Types>',
                    1,
                )
            return text

        def extras(_name, _text):
            return [], {
                "ppt/notesMasters/notesMaster1.xml": template,
                "ppt/notesMasters/_rels/notesMaster1.xml.rels": notes_rels,
            }

        def dispatch(name, text):
            if name == "__extra__":
                return extras(name, text)
            return mutate(name, text)

        broken = self.dir / "shared-theme.pptx"
        edit_parts(self.copy_clean(), broken, dispatch)
        code, output = self.check(broken)
        self.assertNotEqual(code, 0)
        self.assertIn("theme ppt/theme/theme1.xml shared by", output)
        self.assertIn("each master needs its own theme part", output)
        fixed = self.dir / "shared-theme-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)
        with zipfile.ZipFile(fixed) as zf:
            rels = zf.read("ppt/notesMasters/_rels/notesMaster1.xml.rels").decode("utf-8")
            self.assertIn("theme2.xml", rels)
            self.assertNotIn("theme1.xml", rels)
            self.assertIn("ppt/theme/theme2.xml", zf.namelist())
            master_rels = zf.read("ppt/slideMasters/_rels/slideMaster1.xml.rels").decode("utf-8")
            self.assertIn("theme1.xml", master_rels)

    def test_combined_repairs(self):
        arrow = """<p:sp><p:nvSpPr><p:cNvPr id="41" name="Down arrow"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="200000" cy="400000"/></a:xfrm><a:prstGeom prst="downArrow"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstGeom></p:spPr></p:sp>"""

        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace("<a:t>", '<a:t xml:space="preserve">', 1)
                text = text.replace(
                    "<a:p>",
                    '<a:p><a:pPr><a:buSzPct val="50%"/></a:pPr>',
                    1,
                )
                text = text.replace("</p:spTree>", arrow + "</p:spTree>", 1)
            elif name == "docProps/app.xml":
                text = re.sub(r"(<[^<>]*Slides>)1(</[^<>]*Slides>)", r"\g<1>7\2", text, count=1)
            return text

        src = self.copy_clean()
        names, blobs, dates = load_zip(src)
        updated = {}
        for name, blob in blobs.items():
            if name.endswith(".xml") or name.endswith(".rels"):
                updated[name] = mutate(name, blob.decode("utf-8")).encode("utf-8")
            else:
                updated[name] = blob
        relative = [name for name in names if name != "[Content_Types].xml"]
        broken = self.dir / "combined.pptx"
        save_zip(broken, relative + ["[Content_Types].xml"], updated, dates, content_types_first=False)
        code, output = self.check(broken)
        self.assertNotEqual(code, 0)
        for needle in (
            "xml:space on <a:t>",
            "arrow preset downArrow has adjust guides",
            "percent string",
            "<Slides>=7",
            "[Content_Types].xml is not the first entry",
        ):
            self.assertIn(needle, output)
        fixed = self.dir / "combined-fixed.pptx"
        code, output = self.fix(broken, fixed)
        self.assertEqual(code, 0, output)
        self.assert_clean(fixed)

    def test_checker_flags_structural_problems_that_are_not_auto_fixed(self):
        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace(
                    "</p:spTree>",
                    '<p:sp r:embed="rId404"><p:nvSpPr><p:cNvPr id="2" name="Dup"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>'
                    "<p:spPr><a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs></a:gsLst></a:gradFill></p:spPr>"
                    "</p:sp></p:spTree>",
                    1,
                )
            elif name == "ppt/slides/_rels/slide1.xml.rels":
                text = text.replace(
                    "</Relationships>",
                    '<Relationship Id="rId50" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/missing.png"/></Relationships>',
                    1,
                )
            elif name == "ppt/presentation.xml":
                text = text.replace(
                    "</p:sldIdLst>",
                    '<p:sldId id="256" r:id="rId7"/></p:sldIdLst>',
                    1,
                )
            return text

        broken = self.dir / "flags.pptx"
        edit_parts(self.copy_clean(), broken, mutate)
        code, output = self.check(broken)
        self.assertNotEqual(code, 0)
        for needle in (
            "duplicate shape id 2",
            "duplicate sldId 256",
            "gradient with fewer than 2 stops",
            "undeclared relationship id",
            "missing part ppt/media/missing.png",
        ):
            self.assertIn(needle, output, output)

    def test_shared_notes_slide_is_flagged(self):
        notes = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld></p:notes>
""".encode("utf-8")

        def mutate(name, text):
            if name in ("ppt/slides/slide1.xml",):
                return text
            if name == "ppt/slides/_rels/slide1.xml.rels":
                text = text.replace(
                    "</Relationships>",
                    '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>',
                    1,
                )
            return text

        def dispatch(name, text):
            if name == "__extra__":
                return [], {
                    "ppt/slides/slide2.xml": load_zip(self.copy_clean("donor.pptx"))[1][
                        "ppt/slides/slide1.xml"
                    ],
                    "ppt/slides/_rels/slide2.xml.rels": (
                        load_zip(self.dir / "donor.pptx")[1]["ppt/slides/_rels/slide1.xml.rels"]
                        .decode("utf-8")
                        .replace(
                            "</Relationships>",
                            '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide" Target="../notesSlides/notesSlide1.xml"/></Relationships>',
                            1,
                        )
                        .encode("utf-8")
                    ),
                    "ppt/notesSlides/notesSlide1.xml": notes,
                }
            return mutate(name, text)

        # copy_clean inside dispatch would recurse awkwardly; build the donor first.
        self.copy_clean("donor.pptx")
        broken = self.dir / "shared-notes.pptx"
        edit_parts(self.dir / "donor.pptx", broken, dispatch)
        code, output = self.check(broken)
        self.assertNotEqual(code, 0)
        self.assertIn("notes slide ppt/notesSlides/notesSlide1.xml is shared by 2 slides", output)

    def test_inplace_fix_writes_a_backup(self):
        deck = self.dir / "deck.pptx"

        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                return text.replace("<a:t>", '<a:t xml:space="preserve">', 1)
            return text

        edit_parts(self.copy_clean(), deck, mutate)
        code, output = run(REPAIR + ["fix", str(deck), "--no-libreoffice"])
        self.assertEqual(code, 0, output)
        self.assertIn("backup:", output)
        backups = list(self.dir.glob("deck.pptx.bak-*"))
        self.assertEqual(len(backups), 1, backups)
        self.assertNotEqual(self.check(backups[0])[0], 0)
        self.assert_clean(deck)
        self.assertFalse(list(self.dir.glob("*.tmp")))

    def test_nomotion_removes_morph_and_timing(self):
        def mutate(name, text):
            if name == "ppt/slides/slide1.xml":
                text = text.replace(
                    "</p:sld>",
                    '<p:transition spd="fast"><p159:morph xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main"/></p:transition>'
                    "<p:timing><p:tnLst/></p:timing></p:sld>",
                    1,
                )
            return text

        src = self.dir / "motion.pptx"
        edit_parts(self.copy_clean(), src, mutate)
        out = self.dir / "motion-static.pptx"
        code, output = run(REPAIR + ["nomotion", str(src), "-o", str(out)])
        self.assertEqual(code, 0, output)
        self.assertIn("Morph->Fade 1", output)
        self.assertIn("animation blocks removed 1", output)
        with zipfile.ZipFile(out) as zf:
            self.assertEqual(zf.namelist()[0], "[Content_Types].xml")
            slide = zf.read("ppt/slides/slide1.xml")
        self.assertNotIn(b"morph", slide)
        self.assertNotIn(b"timing", slide)
        self.assertIn(b"fade", slide)
        self.assert_clean(out)

    def test_check_subcommand_matches_pptx_check(self):
        raw = self.dir / "raw.pptx"
        raw.write_bytes(self.raw_bytes)
        direct = self.check(raw)
        wrapped = run(REPAIR + ["check", str(raw), "--no-libreoffice"])
        self.assertEqual(direct[0], wrapped[0])
        self.assertEqual(problem_lines(direct[1]), problem_lines(wrapped[1]))

    def test_missing_schema_validator_does_not_fail_a_clean_deck(self):
        output = self.assert_clean(self.copy_clean())
        dll = ROOT / "ooxml-validate" / "bin" / "ooxml-validate.dll"
        alt = ROOT / "ooxml-validate" / "bin" / "Release" / "net8.0" / "ooxml-validate.dll"
        if not dll.exists() and not alt.exists():
            self.assertIn("schema validation", output.lower())

    def test_second_fix_stays_clean(self):
        src = self.copy_clean("once.pptx")
        again = self.dir / "twice.pptx"
        code, output = self.fix(src, again)
        self.assertEqual(code, 0, output)
        self.assert_clean(again)

    def test_repository_has_no_internal_references(self):
        needles = [
            "fr" + "ed",
            "zeta" + "ris",
            "cis" + "co",
            "n" + "sw",
            "/workspace/" + "team",
        ]
        skip_dirs = {".git", "__pycache__", ".pytest_cache", "bin", "obj", ".venv", "venv"}
        hits = []
        for path in ROOT.rglob("*"):
            if not path.is_file():
                continue
            if any(part in skip_dirs for part in path.parts):
                continue
            data = path.read_bytes()
            if b"\0" in data:
                continue
            text = data.decode("utf-8", errors="ignore").lower()
            for needle in needles:
                if needle in text:
                    hits.append(f"{path.relative_to(ROOT)}: {needle}")
        self.assertEqual(hits, [])


if __name__ == "__main__":
    unittest.main()
