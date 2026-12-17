---
name: pptx-repair-check
description: >-
  Run before delivering any .pptx you built or edited, and whenever someone
  reports that PowerPoint wants to repair a file. Checks and fixes package and
  DrawingML issues that PowerPoint rejects even when LibreOffice opens the
  deck and Open XML schema validation passes. Use pptx_repair.py check, fix,
  and nomotion.
---

# PPTX repair check

PowerPoint can show a repair prompt for a deck that LibreOffice opens and that the Open XML SDK schema validator accepts. Run this skill before you deliver any `.pptx`, including decks you built with a library and decks whose slide XML you edited by hand.

Do not deliver a deck whose check exits non-zero.

## Commands

From a machine where `./install.sh` has been run:

```bash
pptx_repair.py check deck.pptx
pptx_repair.py check deck.pptx --no-libreoffice
pptx_repair.py fix deck.pptx
pptx_repair.py fix deck.pptx -o deck-fixed.pptx
pptx_repair.py nomotion deck.pptx
pptx_repair.py nomotion deck.pptx -o deck-static.pptx
pptx_repair.py nomotion deck.pptx --all-transitions
```

If `pptx_repair.py` is not on `PATH`, run the same commands as `python3 pptx_repair.py ...` from the repository root. If the repository is not on the machine yet, clone https://github.com/fnewbrough2/grokbot-pptx-repair and run `./install.sh`.

`--no-libreoffice` skips the PDF render. Use it when LibreOffice is not installed, or when you want the faster package check. The Python checks still run.

## What to do

1. Run `pptx_repair.py check deck.pptx --no-libreoffice` (add the LibreOffice pass when `soffice` is available).
2. Read every `PROBLEM:` line. `WARN:` lines do not fail the run. Exit `0` means the deck is clean. Exit `1` means problems were found. Exit `2` means the file could not be opened.
3. If there are problems, run `pptx_repair.py fix deck.pptx`. An in-place fix writes a backup named `deck.pptx.bak-YYYYMMDD` first. The command unpacks the package, applies the mechanical repairs, repacks it with `[Content_Types].xml` first and deflate compression, then re-runs the checker.
4. If the re-check still prints `PROBLEM:` lines, those issues are not auto-fixed (duplicate shape ids, a shared notes slide, a gradient with fewer than two stops, a missing part, an undeclared relationship id, and similar). Repair the XML, then check again. Do not hand the broken file over.
5. When the user wants a static copy, run `nomotion`. It turns Morph and Zoom transitions into Fade and removes animation timelines. `--all-transitions` also turns every other non-fade transition into Fade. Check the output before delivering it.

## Repairs `fix` applies

- Removes `xml:space` from `<a:t>` text runs. The schema allows the attribute. PowerPoint does not.
- Replaces adjust guides on arrow presets (`rightArrow`, `downArrow`, and any other `*Arrow`) with an empty `<a:avLst/>`.
- Rewrites percent strings such as `val="100%"` to thousandths of a percent (`100000`).
- Gives each slide, notes, and handout master its own theme part when one theme file is shared.
- Remaps notes-slide placeholder indexes onto the notes master.
- Recomputes `docProps/app.xml` slide, notes, and slide-title counts.
- Repacks the zip so `[Content_Types].xml` is the first entry, using deflate, and keeps the relative order of the other parts.

## While editing slide XML

- Do not put `xml:space` on `<a:t>`.
- Keep `cNvPr` ids unique on each slide, layout, master, and notes page.
- Give every slide its own notes slide.
- Declare new parts in `[Content_Types].xml` and in the relationship parts.
- Write percentages as integers: `100%` is `100000`, `50%` is `50000`.
