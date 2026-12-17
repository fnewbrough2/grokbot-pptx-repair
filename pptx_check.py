#!/usr/bin/env python3
"""Pre-delivery integrity checker for .pptx decks.

Usage:
    python3 pptx_check.py deck.pptx [--no-libreoffice]
    python3 pptx_check.py --no-libreoffice deck.pptx

Exit 0 means the deck is clean. Exit 1 means problems were found (each line
starts with PROBLEM:). Exit 2 means the file could not be opened.

LibreOffice and the optional Open XML SDK validator are skipped, with a
warning, when they are not installed. Accessibility notes are warnings and
do not change the exit code.
"""
from __future__ import annotations

import os
import posixpath
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from collections import Counter

from lxml import etree

CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"
VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

NOTES_RT = R_NS + "/notesSlide"
SLIDE_RT = R_NS + "/slide"
THEME_RT = R_NS + "/theme"

HERE = os.path.dirname(os.path.realpath(__file__))

MAGIC = {
    "png": b"\x89PNG",
    "jpg": b"\xff\xd8\xff",
    "jpeg": b"\xff\xd8\xff",
    "gif": b"GIF8",
    "bmp": b"BM",
    "emf": b"\x01\x00\x00\x00",
}
IMG_CT = {
    "png": "image/png",
    "jpg": "image/jpeg",
    "jpeg": "image/jpeg",
    "gif": "image/gif",
    "svg": "image/svg+xml",
    "emf": "image/x-emf",
    "wmf": "image/x-wmf",
    "bmp": "image/bmp",
    "tif": "image/tiff",
    "tiff": "image/tiff",
}

# Public extension URIs that show up in real decks. Anything else is a warning.
KNOWN_EXT_URIS = {
    "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}",
    "{D42A27DB-BD31-4B8C-83A1-F6EECF244321}",
    "{05A4C25C-085E-4340-85A3-A5531E510DB2}",
    "{28A0092B-C50C-407E-A947-70E740481C1C}",
    "{96DAC541-7B7A-43D3-8B79-37D633B846F1}",
    "{EAA2BFC5-9C64-4E11-8CBC-6F86AD0B6CAA}",
    "{E15E10D4-5E07-4A3A-A6BD-FFC1BC2EE4C2}",
    "{2D200454-40CA-4A62-9FC3-DE9A4176ACB9}",
    "{EFAFB233-063F-42B5-8137-9DF3F51BA10A}",
    "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}",
    "{584974FD-D1F6-4A6F-BF2D-37B4F5D8C9A0}",
    "{1BF4F4B6-7F5A-4F7B-9E0E-0B4E1F7C5B2A}",
    "{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}",
    "{C183D7F6-B498-43B3-948B-1728B52AA6E4}",
    "{A7D7AC89-857B-4B46-9C2E-2B86D7B4E2B5}",
    "{56B9EC1D-385E-4148-901F-78D8002777C0}",
    "{9D8B030D-6E8A-4147-A177-3AD203B41FA5}",
    "{0D3B3A5B-0FD6-4E11-9A7E-63E4D4E23D25}",
    "http://schemas.openxmlformats.org/drawingml/2006/table",
    "{3A86A75C-4F4B-4683-9AE1-C65F6400EC91}",
    "{F5C8DF86-1D11-4F7B-8C7C-6B0A5A7C1D5C}",
}

PRES_CHILD_ORDER = [
    "sldMasterIdLst",
    "notesMasterIdLst",
    "handoutMasterIdLst",
    "sldIdLst",
    "sldSz",
    "notesSz",
    "smartTags",
    "embeddedFontLst",
    "custShowLst",
    "photoAlbum",
    "custDataLst",
    "kinsoku",
    "defaultTextStyle",
    "modifyVerifier",
    "extLst",
]

SLIDE_PART = re.compile(
    r"ppt/(slides|slideLayouts|slideMasters|notesSlides|notesMasters|handoutMasters)/"
)
SHAPE_PART = re.compile(
    r"ppt/(slides|slideLayouts|slideMasters|notesSlides|notesMasters)/[^/]+\.xml$"
)


def _as_int(value):
    if value is None:
        return None
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def _local(tag):
    return etree.QName(tag).localname if isinstance(tag, str) else ""


def check_zip(infos, names, problems, warnings):
    if not names or names[0] != "[Content_Types].xml":
        first = names[0] if names else "(empty)"
        problems.append(
            f"zip: [Content_Types].xml is not the first entry (first is {first})"
        )
    for info in infos:
        name = info.filename
        if name.endswith("/"):
            problems.append(f"zip: directory entry {name}")
        if info.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
            problems.append(
                f"zip: {name} uses compression method {info.compress_type} "
                "(only stored/deflate allowed)"
            )
        if info.flag_bits & 0x1:
            problems.append(f"zip: {name} is encrypted")
        if info.flag_bits & 0x8:
            warnings.append(
                f"zip: {name} uses a data descriptor (streamed zip); rezip if Office complains"
            )
        if info.file_size >= 0xFFFFFFFF or info.compress_size >= 0xFFFFFFFF:
            warnings.append(f"zip: {name} needs zip64")
        year, month, day = info.date_time[:3]
        if year < 1980 or month == 0 or day == 0:
            warnings.append(f"zip: {name} has invalid timestamp {info.date_time}")
        if name != name.strip() or "//" in name:
            problems.append(f"zip: odd entry name {name!r}")
    for lowered, count in Counter(n.lower() for n in names).items():
        if count > 1:
            problems.append(f"zip: part names differ only by case: {lowered}")


def check_content_types(z, names, nset, xml, problems):
    ct = xml.get("[Content_Types].xml")
    defaults, overrides = {}, {}
    if ct is not None:
        for default in ct.findall(f"{{{CT_NS}}}Default"):
            ext = (default.get("Extension") or "").lower()
            if ext in defaults:
                problems.append(f"duplicate Default for .{ext}")
            defaults[ext] = default.get("ContentType")
        for override in ct.findall(f"{{{CT_NS}}}Override"):
            part_name = override.get("PartName")
            if part_name in overrides:
                problems.append(f"duplicate Override {part_name}")
            overrides[part_name] = override.get("ContentType")
            if part_name and part_name.lstrip("/") not in nset:
                problems.append(f"Override for missing part {part_name}")
    for name in names:
        if name.endswith("/") or name == "[Content_Types].xml":
            continue
        ext = name.rsplit(".", 1)[-1].lower() if "." in name else ""
        if "/" + name not in overrides and ext not in defaults:
            problems.append(
                f"no content type for part {name} (add Default for .{ext} or Override)"
            )
        if (
            ext in IMG_CT
            and "/" + name not in overrides
            and defaults.get(ext)
            and defaults[ext] != IMG_CT[ext]
        ):
            problems.append(
                f"Default for .{ext} is {defaults[ext]}, expected {IMG_CT[ext]}"
            )
        if name.startswith("ppt/media/"):
            head = z.read(name)[:8]
            if ext in MAGIC and not head.startswith(MAGIC[ext]):
                real = next((k for k, magic in MAGIC.items() if head.startswith(magic)), "unknown")
                problems.append(f"media {name} has .{ext} extension but content is {real}")
            if ext == "svg" and b"<svg" not in z.read(name)[:2000]:
                problems.append(f"media {name} is not SVG")


def parse_relationships(names, nset, xml, problems):
    referenced = set()
    rels_of = {}
    for name in names:
        if not name.endswith(".rels"):
            continue
        src_dir = posixpath.dirname(posixpath.dirname(name))
        src = posixpath.join(src_dir, posixpath.basename(name)[:-5])
        if name != "_rels/.rels" and src not in nset:
            problems.append(f"orphan rels file {name} (source {src} missing)")
        root = xml.get(name)
        if root is None:
            continue
        ids = Counter()
        rels_of[src] = {}
        for rel in root.findall(f"{{{REL_NS}}}Relationship"):
            rel_id = rel.get("Id")
            ids[rel_id] += 1
            if rel.get("TargetMode") == "External":
                rels_of[src][rel_id] = (rel.get("Type"), None)
                continue
            target = rel.get("Target")
            if not target:
                problems.append(f"{name}: {rel_id} has no Target")
                continue
            if target.startswith("/"):
                tgt = posixpath.normpath(target.lstrip("/"))
            else:
                tgt = posixpath.normpath(posixpath.join(src_dir, target))
            rels_of[src][rel_id] = (rel.get("Type"), tgt)
            referenced.add(tgt)
            if tgt not in nset:
                problems.append(f"{name}: {rel_id} -> missing part {tgt}")
        for ident, count in ids.items():
            if count > 1:
                problems.append(f"{name}: duplicate rId {ident}")
    for name in names:
        if name.endswith("/") or name == "[Content_Types].xml" or name.endswith(".rels"):
            continue
        if name not in referenced:
            problems.append(f"unreferenced part (nobody points to it): {name}")
    return rels_of


def check_undeclared_rids(xml, rels_of, problems):
    for name, root in xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        known = rels_of.get(name, {})
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            for attr, value in el.attrib.items():
                if attr.startswith(f"{{{R_NS}}}") and value and value not in known:
                    problems.append(
                        f"{name}: {_local(el.tag)} @{_local(attr)}={value} "
                        "is an undeclared relationship id"
                    )


def check_percent_strings(xml, problems):
    for name, root in xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            for attr, value in el.attrib.items():
                if re.fullmatch(r"-?[0-9.]+%", value or ""):
                    problems.append(
                        f'{name}: <{_local(el.tag)} {_local(attr)}="{value}"> '
                        "uses a percent string; write an integer in thousandths "
                        "of a percent (100% -> 100000)"
                    )


def check_shape_ids(xml, problems):
    for name, root in xml.items():
        if not SHAPE_PART.match(name):
            continue
        ids = Counter(el.get("id") for el in root.iter(f"{{{P_NS}}}cNvPr"))
        for ident, count in ids.items():
            if count > 1:
                problems.append(f"{name}: duplicate shape id {ident} (x{count})")


def check_drawingml(xml, problems):
    """PowerPoint rejects these even when the Open XML schema accepts them."""
    for name, root in xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        for el in root.iter(f"{{{A_NS}}}t"):
            if XML_SPACE in el.attrib:
                problems.append(
                    f"{name}: xml:space on <a:t> "
                    "(PowerPoint rejects this; remove the attribute)"
                )
        for geom in root.iter(f"{{{A_NS}}}prstGeom"):
            prst = geom.get("prst") or ""
            if prst.endswith("Arrow") and any(True for _ in geom.iter(f"{{{A_NS}}}gd")):
                problems.append(
                    f"{name}: arrow preset {prst} has adjust guides; "
                    "replace <a:avLst> with an empty <a:avLst/>"
                )
        for lst in root.iter(f"{{{A_NS}}}gsLst"):
            stops = [
                child
                for child in lst
                if isinstance(child.tag, str) and _local(child.tag) == "gs"
            ]
            if len(stops) < 2:
                problems.append(f"{name}: gradient with fewer than 2 stops")


def check_notes_links(names, rels_of, problems):
    for name in names:
        match = re.match(r"ppt/slides/(slide\d+)\.xml$", name)
        if not match:
            continue
        for _rel_id, (typ, tgt) in rels_of.get(name, {}).items():
            if typ != NOTES_RT or not tgt:
                continue
            back = [target for ty, target in rels_of.get(tgt, {}).values() if ty == SLIDE_RT]
            if back != [name]:
                problems.append(f"{name} -> {tgt} but notes slide points back to {back}")
    for name in names:
        if not re.match(r"ppt/notesSlides/[^/]+\.xml$", name):
            continue
        types = [typ for typ, _tgt in rels_of.get(name, {}).values()]
        if SLIDE_RT not in types:
            problems.append(f"{name} has no slide relationship")
        if R_NS + "/notesMaster" not in types:
            problems.append(f"{name} has no notesMaster relationship")


def check_shared_notes(rels_of, problems):
    owners = {}
    for src, rels in rels_of.items():
        if not re.match(r"ppt/slides/slide[^/]*\.xml$", src):
            continue
        for typ, tgt in rels.values():
            if typ == NOTES_RT and tgt:
                owners.setdefault(tgt, []).append(src)
    for tgt, srcs in owners.items():
        if len(srcs) > 1:
            joined = ", ".join(srcs)
            problems.append(f"notes slide {tgt} is shared by {len(srcs)} slides: {joined}")


def check_theme_ownership(names, rels_of, problems, warnings):
    nset = set(names)
    for req in (
        "ppt/presentation.xml",
        "ppt/presProps.xml",
        "ppt/viewProps.xml",
        "ppt/tableStyles.xml",
        "docProps/app.xml",
        "docProps/core.xml",
    ):
        if req not in nset:
            warnings.append(f"missing usual part {req}")
    if not any(name.startswith("ppt/theme/") for name in names):
        problems.append("no theme part")
    owner = {}
    for src, rels in rels_of.items():
        if not re.match(r"ppt/(slideMasters|notesMasters|handoutMasters)/", src):
            continue
        saw_theme = False
        for typ, tgt in rels.values():
            if typ != THEME_RT or not tgt:
                continue
            saw_theme = True
            if tgt in owner:
                problems.append(
                    f"theme {tgt} shared by {owner[tgt]} and {src} "
                    "(each master needs its own theme part)"
                )
            owner[tgt] = src
        if not saw_theme:
            problems.append(f"{src} has no theme relationship")


def check_app_xml(names, xml, problems):
    app = xml.get("docProps/app.xml")
    if app is None:
        return
    nslides = len([n for n in names if re.match(r"ppt/slides/slide[^/]*\.xml$", n)])
    nnotes = len([n for n in names if re.match(r"ppt/notesSlides/[^/]*\.xml$", n)])
    for tag, want in (("Slides", nslides), ("Notes", nnotes)):
        el = app.find(f"{{{EP_NS}}}{tag}")
        if el is None or el.text is None:
            continue
        got = _as_int(el.text)
        if got is None:
            problems.append(f"app.xml <{tag}>={el.text!r} is not an integer")
        elif got != want:
            problems.append(f"app.xml <{tag}>={el.text} but deck has {want}")
    for vec in app.iter(f"{{{VT_NS}}}vector"):
        declared = _as_int(vec.get("size"))
        if declared is None or declared != len(vec):
            problems.append(
                f"app.xml vector size={vec.get('size')} but has {len(vec)} items"
            )
    hp = app.find(f"{{{EP_NS}}}HeadingPairs/{{{VT_NS}}}vector")
    tp = app.find(f"{{{EP_NS}}}TitlesOfParts/{{{VT_NS}}}vector")
    if hp is None or tp is None:
        return
    total = 0
    bad = False
    for item in hp.iter(f"{{{VT_NS}}}i4"):
        got = _as_int(item.text)
        if got is None:
            bad = True
        else:
            total += got
    if bad:
        problems.append("app.xml HeadingPairs has a non-integer count")
    elif total != len(tp):
        problems.append(f"app.xml HeadingPairs total {total} != TitlesOfParts {len(tp)}")
    for index in range(0, len(hp) - 1, 2):
        label = hp[index].find(f"{{{VT_NS}}}lpstr")
        count = hp[index + 1].find(f"{{{VT_NS}}}i4")
        if label is None or label.text != "Slide Titles" or count is None:
            continue
        got = _as_int(count.text)
        if got is not None and got != nslides:
            problems.append(f"app.xml 'Slide Titles' count {count.text} != {nslides} slides")


def check_presentation(xml, rels_of, names, problems):
    pres = xml.get("ppt/presentation.xml")
    if pres is None:
        return
    prels = rels_of.get("ppt/presentation.xml", {})
    has_notes_master = any(typ == R_NS + "/notesMaster" for typ, _tgt in prels.values())
    has_notes = any(re.match(r"ppt/notesSlides/", name) for name in names)
    if has_notes and pres.find(f"{{{P_NS}}}notesMasterIdLst") is None:
        problems.append("presentation.xml has notes slides but no notesMasterIdLst")
    if pres.find(f"{{{P_NS}}}notesMasterIdLst") is not None and not has_notes_master:
        problems.append("notesMasterIdLst present but no notesMaster relationship")
    sld_ids = [el.get("id") for el in pres.iter(f"{{{P_NS}}}sldId")]
    for ident, count in Counter(sld_ids).items():
        if count > 1:
            problems.append(f"duplicate sldId {ident}")
    for ident in sld_ids:
        number = _as_int(ident)
        if number is None:
            problems.append(f"sldId {ident} is not an integer")
        elif number < 256:
            problems.append(f"sldId {ident} < 256 (invalid)")
    master_ids = []
    for el in pres.iter(f"{{{P_NS}}}sldMasterId"):
        number = _as_int(el.get("id"))
        if number is None:
            problems.append(f"slide master id {el.get('id')!r} is not an integer")
        else:
            master_ids.append(number)
    layout_ids = []
    for name, root in xml.items():
        if not re.match(r"ppt/slideMasters/[^/]+\.xml$", name):
            continue
        for el in root.iter(f"{{{P_NS}}}sldLayoutId"):
            number = _as_int(el.get("id"))
            if number is None:
                problems.append(f"{name}: layout id {el.get('id')!r} is not an integer")
            else:
                layout_ids.append(number)
    for ident, count in Counter(master_ids + layout_ids).items():
        if count > 1:
            problems.append(f"slide master/layout id {ident} reused")
    for ident in master_ids + layout_ids:
        if ident < 2147483648:
            problems.append(f"master/layout id {ident} < 2147483648 (invalid)")
    sequence = [_local(child.tag) for child in pres if isinstance(child.tag, str)]
    indexes = [PRES_CHILD_ORDER.index(item) for item in sequence if item in PRES_CHILD_ORDER]
    if indexes != sorted(indexes):
        problems.append(f"presentation.xml children out of schema order: {sequence}")


def check_part_structure(xml, rels_of, problems, warnings):
    for name, root in xml.items():
        if name.endswith(".rels") or name == "[Content_Types].xml":
            continue
        rels = rels_of.get(name, {})
        for ext in root.iter(f"{{{P_NS}}}ext", f"{{{A_NS}}}ext"):
            uri = ext.get("uri")
            if uri and uri not in KNOWN_EXT_URIS:
                warnings.append(f"{name}: extLst with unrecognised uri {uri}")
        if not SLIDE_PART.match(name):
            continue
        shape_ids = {el.get("id") for el in root.iter(f"{{{P_NS}}}cNvPr")}
        for el in root.iter():
            if not isinstance(el.tag, str):
                continue
            local = _local(el.tag)
            namespace = etree.QName(el).namespace
            if local == "blip" and namespace == A_NS:
                rel_id = el.get(f"{{{R_NS}}}embed") or el.get(f"{{{R_NS}}}link")
                if not rel_id:
                    problems.append(f"{name}: a:blip without r:embed")
                elif rel_id in rels and rels[rel_id][0] != R_NS + "/image":
                    problems.append(
                        f"{name}: blip {rel_id} points to non-image relationship {rels[rel_id][0]}"
                    )
            if local == "svgBlip":
                blip = el
                for _ in range(3):
                    blip = blip.getparent() if blip is not None else None
                if (
                    blip is None
                    or _local(blip.tag) != "blip"
                    or not blip.get(f"{{{R_NS}}}embed")
                ):
                    problems.append(f"{name}: svgBlip without PNG fallback blip")
            if local in ("hlinkClick", "hlinkHover"):
                rel_id = el.get(f"{{{R_NS}}}id")
                if rel_id and rel_id in rels and not rels[rel_id][0].endswith(
                    ("/hyperlink", "/slide")
                ):
                    problems.append(
                        f"{name}: {local} {rel_id} has wrong relationship type {rels[rel_id][0]}"
                    )
            if local == "txBody":
                kids = [_local(child.tag) for child in el if isinstance(child.tag, str)]
                if not kids or kids[0] != "bodyPr":
                    problems.append(f"{name}: txBody without leading a:bodyPr")
                if "p" not in kids:
                    problems.append(f"{name}: txBody with no a:p (PowerPoint repairs this)")
            if local == "p" and namespace == A_NS:
                kids = [_local(child.tag) for child in el if isinstance(child.tag, str)]
                if "endParaRPr" in kids and kids[-1] != "endParaRPr":
                    problems.append(f"{name}: a:endParaRPr is not the last child of a:p")
                if "pPr" in kids and kids[0] != "pPr":
                    problems.append(f"{name}: a:pPr is not the first child of a:p")
            if local == "grpSp" and namespace == P_NS:
                xfrm = el.find(f"{{{P_NS}}}grpSpPr/{{{A_NS}}}xfrm")
                if (
                    xfrm is None
                    or xfrm.find(f"{{{A_NS}}}chOff") is None
                    or xfrm.find(f"{{{A_NS}}}chExt") is None
                ):
                    problems.append(f"{name}: group shape missing grpSpPr/xfrm chOff/chExt")
            if local in ("stCxn", "endCxn") and el.get("id") not in shape_ids:
                problems.append(
                    f"{name}: connector {local} references missing shape id {el.get('id')}"
                )
            if local == "tbl":
                _check_table(name, el, problems, warnings)


def _check_table(name, table, problems, warnings):
    grid = table.find(f"{{{A_NS}}}tblGrid")
    columns = len(grid) if grid is not None else 0
    total_h = 0
    for row in table.findall(f"{{{A_NS}}}tr"):
        height = _as_int(row.get("h")) or 0
        total_h += height
        span = 0
        for cell in row.findall(f"{{{A_NS}}}tc"):
            if cell.get("hMerge"):
                span += 1
            else:
                grid_span = _as_int(cell.get("gridSpan"))
                span += 1 if grid_span is None else grid_span
        if span != columns:
            problems.append(
                f"{name}: table row has {span} cells but {columns} grid columns"
            )
    frame = table
    for _ in range(3):
        frame = frame.getparent() if frame is not None else None
    ext = None
    if frame is not None:
        xfrm = frame.find(f"{{{P_NS}}}xfrm")
        if xfrm is not None:
            ext = xfrm.find(f"{{{A_NS}}}ext")
    frame_cy = _as_int(ext.get("cy")) if ext is not None else None
    if frame_cy is not None and frame_cy < total_h:
        warnings.append(f"{name}: table frame height {frame_cy} < rows total {total_h}")


def check_placeholders(xml, rels_of, problems):
    """Placeholder idx on slides and notes slides must exist on the layout or notes master.

    Masters also point at layouts, which is the opposite direction, so they are
    not compared here.
    """
    for src, rels in rels_of.items():
        if not re.match(r"ppt/(slides|notesSlides)/[^/]+\.xml$", src):
            continue
        parents = [
            tgt
            for typ, tgt in rels.values()
            if typ in (R_NS + "/notesMaster", R_NS + "/slideLayout") and tgt
        ]
        if not parents or src not in xml or parents[0] not in xml:
            continue
        parent = parents[0]
        defined = {
            (ph.get("type", "obj"), ph.get("idx", "0"))
            for ph in xml[parent].iter(f"{{{P_NS}}}ph")
        }
        if not defined:
            continue
        for ph in xml[src].iter(f"{{{P_NS}}}ph"):
            key = (ph.get("type", "obj"), ph.get("idx", "0"))
            if key not in defined and not any(item[1] == key[1] for item in defined):
                problems.append(
                    f"{src}: placeholder type={key[0]} idx={key[1]} has no match on {parent}"
                )


def check_a11y(xml, rels_of, warnings):
    """Accessibility warnings. These never change the exit code."""
    pres = xml.get("ppt/presentation.xml")
    if pres is None:
        return
    prels = rels_of.get("ppt/presentation.xml", {})
    order = []
    for el in pres.iter(f"{{{P_NS}}}sldId"):
        target = prels.get(el.get(f"{{{R_NS}}}id"))
        if target and target[1]:
            order.append(target[1])
    no_title = []
    small = []
    for index, name in enumerate(order, 1):
        root = xml.get(name)
        if root is None:
            continue
        types = [ph.get("type") for ph in root.iter(f"{{{P_NS}}}ph")]
        if not any(typ in ("title", "ctrTitle") for typ in types):
            no_title.append(index)
        small_runs = 0
        for run in root.iter(f"{{{A_NS}}}r"):
            props = run.find(f"{{{A_NS}}}rPr")
            text = run.find(f"{{{A_NS}}}t")
            size = _as_int(props.get("sz")) if props is not None else None
            if size is not None and size < 1000 and text is not None and (text.text or "").strip():
                small_runs += 1
        if small_runs:
            small.append((index, small_runs))
    if no_title:
        slides = ", ".join(str(number) for number in no_title)
        warnings.append(
            f"a11y: {len(no_title)} of {len(order)} slide(s) have no title placeholder "
            f"(screen readers and Outline view use it): slides {slides}"
        )
    if small:
        detail = ", ".join(f"slide {index} x{count}" for index, count in small)
        total = sum(count for _index, count in small)
        warnings.append(f"a11y: {total} text run(s) under 10pt: {detail}")


def check_python_pptx(path, problems, warnings):
    try:
        from pptx import Presentation
    except ImportError:
        warnings.append("python-pptx not installed; skipped load test")
        return
    try:
        presentation = Presentation(path)
        for slide in presentation.slides:
            for shape in slide.shapes:
                _ = shape.shape_type
    except Exception as exc:
        problems.append(f"python-pptx failed to load: {exc}")


def check_libreoffice(path, problems, warnings):
    soffice = shutil.which("soffice")
    if not soffice:
        warnings.append("soffice not found; skipped LibreOffice test")
        return
    work = tempfile.mkdtemp(prefix="pptx-lo-")
    try:
        result = subprocess.run(
            [
                soffice,
                "--headless",
                f"-env:UserInstallation=file://{work}/u",
                "--convert-to",
                "pdf",
                "--outdir",
                work,
                path,
            ],
            capture_output=True,
            text=True,
            timeout=180,
        )
        pdf = os.path.join(work, os.path.splitext(os.path.basename(path))[0] + ".pdf")
        if not os.path.exists(pdf) or os.path.getsize(pdf) == 0:
            problems.append(f"LibreOffice could not convert: {result.stderr.strip()[:300]}")
    except (OSError, subprocess.TimeoutExpired) as exc:
        problems.append(f"LibreOffice could not convert: {exc}")
    finally:
        shutil.rmtree(work, ignore_errors=True)


def _validator_command(path):
    root = os.path.join(HERE, "ooxml-validate")
    dlls = [
        os.path.join(root, "bin", "ooxml-validate.dll"),
        os.path.join(root, "bin", "Release", "net8.0", "ooxml-validate.dll"),
    ]
    exes = [
        os.path.join(root, "bin", "ooxml-validate"),
        os.path.join(root, "bin", "Release", "net8.0", "ooxml-validate"),
    ]
    dotnet = shutil.which("dotnet")
    home_dotnet = os.path.expanduser("~/.dotnet/dotnet")
    if not dotnet and os.path.isfile(home_dotnet):
        dotnet = home_dotnet
    built_dll = next((dll for dll in dlls if os.path.isfile(dll)), None)
    if built_dll:
        if dotnet:
            return [dotnet, built_dll, path], None
        return None, (
            "Open XML SDK validator is built but dotnet was not found; "
            "skipped schema validation (see README.md)"
        )
    for exe in exes:
        if os.path.isfile(exe) and os.access(exe, os.X_OK):
            return [exe, path], None
    return None, (
        "Open XML SDK validator not built; skipped schema validation (see README.md)"
    )


def check_schema(path, problems, warnings):
    command, skip = _validator_command(path)
    if command is None:
        warnings.append(skip)
        return
    try:
        result = subprocess.run(command, capture_output=True, text=True, timeout=300)
    except (OSError, subprocess.TimeoutExpired) as exc:
        warnings.append(f"Open XML SDK validator could not be run ({exc}); continuing")
        return
    for line in (result.stdout or "").splitlines():
        if line.startswith("errors:") or not line.strip():
            continue
        problems.append("schema: " + line)
    if result.returncode not in (0, 1):
        detail = (result.stderr or "").strip()[:300]
        problems.append(f"schema validator failed: {detail}")


def main(path, use_lo=True):
    problems, warnings = [], []
    try:
        zf = zipfile.ZipFile(path)
    except Exception as exc:
        print(f"FATAL: not a valid zip: {exc}")
        return 2
    try:
        infos = zf.infolist()
        names = [info.filename for info in infos]
        for name, count in Counter(names).items():
            if count > 1:
                problems.append(f"duplicate zip entry: {name} (x{count})")
        for name in names:
            if name.startswith("/") or "\\" in name:
                problems.append(f"bad zip entry name: {name}")
        corrupt = zf.testzip()
        if corrupt:
            problems.append(f"corrupt zip member: {corrupt}")
        nset = set(names)
        if "[Content_Types].xml" not in nset:
            print("FATAL: no [Content_Types].xml")
            return 2
        xml = {}
        for name in names:
            if name.endswith(".xml") or name.endswith(".rels"):
                try:
                    xml[name] = etree.fromstring(zf.read(name))
                except etree.XMLSyntaxError as exc:
                    problems.append(f"invalid XML in {name}: {exc}")
        check_zip(infos, names, problems, warnings)
        check_content_types(zf, names, nset, xml, problems)
        rels_of = parse_relationships(names, nset, xml, problems)
        check_undeclared_rids(xml, rels_of, problems)
        check_percent_strings(xml, problems)
        check_shape_ids(xml, problems)
        check_drawingml(xml, problems)
        check_notes_links(names, rels_of, problems)
        check_shared_notes(rels_of, problems)
        check_theme_ownership(names, rels_of, problems, warnings)
        check_app_xml(names, xml, problems)
        check_presentation(xml, rels_of, names, problems)
        check_part_structure(xml, rels_of, problems, warnings)
        check_placeholders(xml, rels_of, problems)
        check_a11y(xml, rels_of, warnings)
    finally:
        zf.close()
    check_python_pptx(path, problems, warnings)
    if use_lo:
        check_libreoffice(path, problems, warnings)
    check_schema(path, problems, warnings)
    for warning in warnings:
        print("WARN:", warning)
    for problem in problems:
        print("PROBLEM:", problem)
    print(f"{path}: {'OK' if not problems else str(len(problems)) + ' problem(s)'}")
    return 1 if problems else 0


def cli(argv):
    if not argv or argv[0] in ("-h", "--help"):
        print(__doc__.strip())
        return 0 if argv else 2
    flags = {arg for arg in argv if arg.startswith("-")}
    unknown = flags - {"--no-libreoffice"}
    if unknown:
        print("unknown option: " + ", ".join(sorted(unknown)))
        return 2
    paths = [arg for arg in argv if not arg.startswith("-")]
    if not paths:
        print(__doc__.strip())
        return 2
    use_lo = "--no-libreoffice" not in flags
    code = 0
    for path in paths:
        code = max(code, main(path, use_lo=use_lo))
    return code


if __name__ == "__main__":
    sys.exit(cli(sys.argv[1:]))
