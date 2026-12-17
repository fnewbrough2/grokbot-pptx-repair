#!/usr/bin/env python3
"""Write a static twin of a deck.

Usage:
    python3 pptx_nomotion.py deck.pptx [-o path.pptx] [--all-transitions]

Writes <name>-static.pptx next to the input unless -o/--out is set. The input
is never overwritten.

  * Morph transitions (p159:morph, including inside mc:AlternateContent) and
    Zoom transitions (p:zoom, p14:flythrough, p14:warp) become a plain Fade.
  * With --all-transitions, every other non-fade transition becomes a Fade too.
  * Animation timelines (p:timing, including inside mc:AlternateContent) are removed.
  * Advance settings (advClick, advTm) are kept.

Slides, layouts, and masters are all processed. Run pptx_check.py on the
output before delivery.
"""
from __future__ import annotations

import argparse
import os
import re
import sys
import zipfile

from lxml import etree

P = "http://schemas.openxmlformats.org/presentationml/2006/main"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"
P159 = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
ZOOM_LIKE = {(P, "zoom"), (P14, "flythrough"), (P14, "warp")}
MORPH = {(P159, "morph")}
FADE = {(P, "fade")}
PART_RE = re.compile(r"ppt/(slides|slideLayouts|slideMasters)/[^/]+\.xml$")


def effect_of(transition):
    for child in transition:
        if isinstance(child.tag, str):
            qname = etree.QName(child)
            if qname.localname not in ("sndAc", "extLst"):
                return (qname.namespace, qname.localname)
    return None


def fade_from(transition):
    new = etree.Element(f"{{{P}}}transition", nsmap={"p": P})
    new.set("spd", "med")
    if transition is not None:
        for attr in ("advClick", "advTm"):
            if transition.get(attr) is not None:
                new.set(attr, transition.get(attr))
    etree.SubElement(new, f"{{{P}}}fade")
    return new


def process(root, all_transitions, stats):
    changed = False
    for alternate in list(root.iter(f"{{{MC}}}AlternateContent")):
        transitions = [node for node in alternate.iter(f"{{{P}}}transition")]
        if not transitions:
            continue
        effects = {effect_of(node) for node in transitions} - {None}
        if effects & (MORPH | ZOOM_LIKE) or (all_transitions and effects - FADE):
            kind = "morph" if effects & MORPH else ("zoom" if effects & ZOOM_LIKE else "other")
            alternate.getparent().replace(alternate, fade_from(transitions[0]))
            stats[kind] += 1
            changed = True
    for transition in list(root.iter(f"{{{P}}}transition")):
        effect = effect_of(transition)
        if effect in MORPH or effect in ZOOM_LIKE or (
            all_transitions and effect is not None and effect not in FADE
        ):
            kind = "morph" if effect in MORPH else ("zoom" if effect in ZOOM_LIKE else "other")
            transition.getparent().replace(transition, fade_from(transition))
            stats[kind] += 1
            changed = True
    for alternate in list(root.iter(f"{{{MC}}}AlternateContent")):
        if any(True for _ in alternate.iter(f"{{{P}}}timing")):
            alternate.getparent().remove(alternate)
            stats["timing"] += 1
            changed = True
    for timing in list(root.iter(f"{{{P}}}timing")):
        timing.getparent().remove(timing)
        stats["timing"] += 1
        changed = True
    return changed


def _safe_date(date_time):
    year, month, day = date_time[:3]
    if year < 1980 or month == 0 or day == 0:
        return (1980, 1, 1, 0, 0, 0)
    return date_time


def write_static(src, out, all_transitions):
    stats = {"morph": 0, "zoom": 0, "other": 0, "timing": 0}
    with zipfile.ZipFile(src) as zin:
        infos = [
            info
            for info in zin.infolist()
            if not info.is_dir() and not info.filename.endswith("/")
        ]
        ordered = [info for info in infos if info.filename == "[Content_Types].xml"]
        ordered += [info for info in infos if info.filename != "[Content_Types].xml"]
        tmp = out + ".tmp"
        with zipfile.ZipFile(tmp, "w") as zout:
            for info in ordered:
                data = zin.read(info.filename)
                if PART_RE.match(info.filename):
                    root = etree.fromstring(data)
                    if process(root, all_transitions, stats):
                        data = etree.tostring(
                            root,
                            xml_declaration=True,
                            encoding="UTF-8",
                            standalone=True,
                        )
                new_info = zipfile.ZipInfo(info.filename, date_time=_safe_date(info.date_time))
                new_info.compress_type = zipfile.ZIP_DEFLATED
                new_info.external_attr = info.external_attr
                zout.writestr(new_info, data)
    os.replace(tmp, out)
    return stats


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(
        description="Write a static twin of a PowerPoint deck with Morph, Zoom, and animations removed."
    )
    parser.add_argument("deck", help="Source .pptx")
    parser.add_argument(
        "-o",
        "--out",
        dest="out",
        help="Output path (default: <name>-static.pptx next to the input)",
    )
    parser.add_argument(
        "--all-transitions",
        action="store_true",
        help="Also turn every non-fade transition into a Fade",
    )
    args = parser.parse_args(argv)
    src = args.deck
    if not os.path.isfile(src):
        print(f"not a file: {src}")
        return 2
    out = args.out
    if out is None:
        base, ext = os.path.splitext(src)
        out = base + "-static" + (ext or ".pptx")
    if os.path.abspath(out) == os.path.abspath(src):
        print("refusing to overwrite the input")
        return 2
    try:
        stats = write_static(src, out, args.all_transitions)
    except zipfile.BadZipFile as exc:
        print(f"not a pptx zip: {exc}")
        return 2
    except etree.XMLSyntaxError as exc:
        print(f"invalid slide XML: {exc}")
        return 2
    print(
        f"{out}: Morph->Fade {stats['morph']}, Zoom->Fade {stats['zoom']}, "
        f"other->Fade {stats['other']}, animation blocks removed {stats['timing']}"
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
