#!/usr/bin/env python3
"""Package-level repairs for an unpacked .pptx directory.

Run this before packing the directory back into a zip:

    python3 pptx_package_fix.py unpacked_dir/

Repairs:
  * each slide, notes, and handout master gets its own theme part
  * notes-slide placeholder idx values are remapped to the notes master
  * percent strings (val="100%") become thousandths of a percent (100000)
  * xml:space attributes are removed from DrawingML text runs (<a:t>)
  * adjust guides are removed from arrow preset geometries
  * docProps/app.xml slide, notes, and slide-title counts are recomputed
"""
from __future__ import annotations

import re
import shutil
import sys
from pathlib import Path

from lxml import etree

THEME_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
THEME_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.theme+xml"
EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

PH_TAG = re.compile(r"<p:ph\b[^>]*?/?>")
PRST_GEOM = re.compile(r"<a:prstGeom\b([^>]*)>(.*?)</a:prstGeom>", re.DOTALL)
PERCENT_ATTR = re.compile(
    r"""([A-Za-z_][\w:.-]*)\s*=\s*(["'])(-?\d+(?:\.\d+)?)%\2"""
)


def fix_unpacked(root) -> list[str]:
    """Apply every package repair. Returns a log of what changed."""
    root = Path(root)
    if not root.is_dir():
        raise ValueError(f"not a directory: {root}")
    log: list[str] = []
    split_shared_themes(root, log)
    remap_notes_placeholders(root, log)
    rewrite_drawingml(root, log)
    sync_app_xml(root, log)
    log.append("pptx_package_fix: done")
    return log


def split_shared_themes(root: Path, log: list[str]) -> None:
    ppt = root / "ppt"
    if not ppt.is_dir():
        return
    masters = []
    for kind in ("slideMasters", "notesMasters", "handoutMasters"):
        masters.extend(sorted((ppt / kind).glob("*.xml")))
    used = {}
    for master in masters:
        rels_path = master.parent / "_rels" / f"{master.name}.rels"
        if not rels_path.is_file():
            continue
        tree = etree.parse(str(rels_path))
        changed = False
        for rel in list(tree.getroot()):
            if rel.get("Type") != THEME_TYPE:
                continue
            target = rel.get("Target") or ""
            theme_path = _resolve_target(master, target, root)
            if theme_path in used:
                new_path = _next_theme_path(ppt)
                shutil.copyfile(theme_path, new_path)
                rel.set("Target", f"../theme/{new_path.name}")
                used[new_path.resolve()] = master
                _add_override(root, f"/ppt/theme/{new_path.name}", THEME_CONTENT_TYPE)
                log.append(f"theme split: {master.name} -> {new_path.name}")
                changed = True
            else:
                used[theme_path] = master
        if changed:
            tree.write(
                str(rels_path),
                xml_declaration=True,
                encoding="UTF-8",
                standalone=True,
            )


def remap_notes_placeholders(root: Path, log: list[str]) -> None:
    ppt = root / "ppt"
    masters = sorted((ppt / "notesMasters").glob("*.xml")) if ppt.is_dir() else []
    for master in masters:
        idx_for_type = {}
        for tag in PH_TAG.findall(_read(master)):
            kind = _attr(tag, "type") or "body"
            idx_for_type.setdefault(kind, _attr(tag, "idx") or "0")
        if not idx_for_type:
            continue
        for notes in sorted((ppt / "notesSlides").glob("*.xml")):
            original = _read(notes)

            def fix(match, mapping=idx_for_type):
                tag = match.group(0)
                kind = _attr(tag, "type") or "body"
                if kind not in mapping:
                    return tag
                want = mapping[kind]
                found = re.search(r'\bidx="(\d+)"', tag)
                if found and found.group(1) != want:
                    return tag.replace(found.group(0), f'idx="{want}"', 1)
                if found is None and want != "0":
                    return tag.replace("<p:ph", f'<p:ph idx="{want}"', 1)
                return tag

            updated = PH_TAG.sub(fix, original)
            if updated != original:
                notes.write_text(updated, encoding="utf-8")
                log.append(f"notes placeholder idx updated: {notes.name}")


def rewrite_drawingml(root: Path, log: list[str]) -> None:
    for path in sorted(root.rglob("*")):
        if not path.is_file() or path.suffix.lower() not in {".xml", ".rels"}:
            continue
        try:
            original = path.read_text(encoding="utf-8")
        except UnicodeError:
            log.append(f"skipped non-utf8 XML: {path.name}")
            continue
        updated = strip_text_xml_space(original)
        updated = strip_arrow_guides(updated)
        updated = rewrite_percent_strings(updated)
        if updated == original:
            continue
        path.write_text(updated, encoding="utf-8")
        if strip_text_xml_space(original) != original:
            log.append(f"removed xml:space on <a:t>: {path.name}")
        if strip_arrow_guides(original) != original:
            log.append(f"cleared arrow adjust guides: {path.name}")
        if rewrite_percent_strings(original) != original:
            log.append(f"rewrote percent strings: {path.name}")


def strip_text_xml_space(xml: str) -> str:
    def repl(match):
        tag = re.sub(r'\s+xml:space="[^"]*"', "", match.group(0))
        tag = re.sub(r"\s+xml:space='[^']*'", "", tag)
        return tag

    return re.sub(r"<a:t\b[^>]*?>", repl, xml)


def strip_arrow_guides(xml: str) -> str:
    def repl(match):
        attrs, body = match.group(1), match.group(2)
        found = re.search(r"""\bprst\s*=\s*["']([^"']+)["']""", attrs)
        if found is None or not found.group(1).endswith("Arrow") or "<a:gd" not in body:
            return match.group(0)
        body = re.sub(r"<a:avLst\b[^>]*>.*?</a:avLst>", "<a:avLst/>", body, flags=re.DOTALL)
        return f"<a:prstGeom{attrs}>{body}</a:prstGeom>"

    return PRST_GEOM.sub(repl, xml)


def rewrite_percent_strings(xml: str) -> str:
    def repl(match):
        name, quote, number = match.group(1), match.group(2), match.group(3)
        value = int(round(float(number) * 1000))
        return f"{name}={quote}{value}{quote}"

    return PERCENT_ATTR.sub(repl, xml)


def sync_app_xml(root: Path, log: list[str]) -> None:
    path = root / "docProps" / "app.xml"
    if not path.is_file():
        return
    ppt = root / "ppt"
    nslides = len(list((ppt / "slides").glob("slide*.xml"))) if (ppt / "slides").is_dir() else 0
    notes_dir = ppt / "notesSlides"
    nnotes = len(list(notes_dir.glob("*.xml"))) if notes_dir.is_dir() else 0
    tree = etree.parse(str(path))
    node = tree.getroot()
    changed = False
    for tag, want in (("Slides", nslides), ("Notes", nnotes)):
        el = node.find(f"{{{EP_NS}}}{tag}")
        if el is not None and (el.text or "").strip() != str(want):
            el.text = str(want)
            changed = True
    if _sync_heading_pairs(node, nslides):
        changed = True
    if not changed:
        return
    tree.write(str(path), xml_declaration=True, encoding="UTF-8", standalone=True)
    log.append(f"app.xml counts updated: {nslides} slides, {nnotes} notes")


def _sync_heading_pairs(root, nslides: int) -> bool:
    hp = root.find(f"{{{EP_NS}}}HeadingPairs/{{{VT_NS}}}vector")
    tp = root.find(f"{{{EP_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    changed = False
    if hp is not None and tp is not None:
        children = list(hp)
        offset = 0
        for index in range(0, len(children) - 1, 2):
            label_el = children[index].find(f"{{{VT_NS}}}lpstr")
            count_el = children[index + 1].find(f"{{{VT_NS}}}i4")
            if label_el is None or count_el is None or not (count_el.text or "").strip():
                continue
            try:
                count = int(count_el.text)
            except ValueError:
                continue
            if (label_el.text or "") == "Slide Titles" and count != nslides:
                _rewrite_title_slice(tp, offset, count, nslides)
                count_el.text = str(nslides)
                count = nslides
                changed = True
            offset += count
    for vec in root.iter(f"{{{VT_NS}}}vector"):
        if vec.get("size") != str(len(vec)):
            vec.set("size", str(len(vec)))
            changed = True
    return changed


def _rewrite_title_slice(titles, offset, old_count, new_count):
    items = list(titles)
    segment = items[offset : offset + old_count]
    template = next((el.text for el in reversed(segment) if el.text), None)
    for el in segment:
        titles.remove(el)
    for index in range(new_count):
        el = etree.Element(f"{{{VT_NS}}}lpstr")
        if index < len(segment) and segment[index].text:
            el.text = segment[index].text
        elif template:
            el.text = template
        else:
            el.text = f"Slide {index + 1}"
        titles.insert(offset + index, el)


def _resolve_target(part: Path, target: str, root: Path) -> Path:
    if target.startswith("/"):
        return (root / target.lstrip("/")).resolve()
    return (part.parent / target).resolve()


def _next_theme_path(ppt: Path) -> Path:
    theme_dir = ppt / "theme"
    theme_dir.mkdir(parents=True, exist_ok=True)
    numbers = []
    for path in theme_dir.glob("theme*.xml"):
        found = re.findall(r"\d+", path.stem)
        if found:
            numbers.append(int(found[-1]))
    return theme_dir / f"theme{(max(numbers) if numbers else 0) + 1}.xml"


def _add_override(root: Path, part_name: str, content_type: str) -> None:
    path = root / "[Content_Types].xml"
    text = path.read_text(encoding="utf-8")
    if f'PartName="{part_name}"' in text:
        return
    override = f'<Override PartName="{part_name}" ContentType="{content_type}"/>'
    if "</Types>" not in text:
        raise ValueError("[Content_Types].xml has no </Types> element")
    path.write_text(text.replace("</Types>", override + "</Types>", 1), encoding="utf-8")


def _read(path: Path) -> str:
    return path.read_text(encoding="utf-8")


def _attr(tag: str, name: str):
    found = re.search(rf'\b{name}="([^"]*)"', tag)
    return found.group(1) if found else None


def main(argv=None) -> int:
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) != 1 or argv[0] in ("-h", "--help"):
        print(__doc__.strip())
        return 0 if argv and argv[0] in ("-h", "--help") else 2
    try:
        lines = fix_unpacked(argv[0])
    except Exception as exc:
        print(f"pptx_package_fix: {exc}")
        return 2
    for line in lines:
        print(line)
    return 0


if __name__ == "__main__":
    sys.exit(main())
