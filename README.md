# grokbot-pptx-repair

PowerPoint pre-delivery validator and repair kit for AI-generated decks.

AI slide tools, `python-pptx`, and hand-edited DrawingML often produce a `.pptx` that is a valid zip of well-formed XML. LibreOffice opens it. The Open XML SDK schema validator may report zero errors. PowerPoint still shows "We found a problem with some content" and offers to repair the file.

That prompt is not a bug in one generator. PowerPoint enforces package and DrawingML rules that are outside the XSD and that LibreOffice quietly rewrites on the way in. This kit checks for those rules before a deck is delivered, and it applies the repairs that are safe to do mechanically.

## For Grok Bot users

Paste this repository URL to your bot and ask it to install the skill:

https://github.com/fnewbrough2/grokbot-pptx-repair

The bot clones the repo and runs `./install.sh`. On a Grok Bot computer that copies `skills/pptx-repair-check/SKILL.md` to `/home/box/agent-data/workflows/pptx-repair-check/SKILL.md` and links the CLI. After that, ask the bot to check a deck before it sends any `.pptx`.

## Standalone CLI

Requires Python 3.9+ and the packages in `requirements.txt` (`lxml`, `python-pptx`).

```bash
git clone https://github.com/fnewbrough2/grokbot-pptx-repair.git
cd grokbot-pptx-repair
./install.sh
pptx_repair.py check deck.pptx
pptx_repair.py fix deck.pptx
pptx_repair.py nomotion deck.pptx
```

`./install.sh` installs the Python packages for the current user, links `pptx_repair.py`, `pptx_check.py`, `pptx_package_fix.py`, and `pptx_nomotion.py` into `~/.local/bin`, and prints a `PATH` line if that directory is not already on `PATH`. Pass `--bin-dir DIR` to link the scripts somewhere else, and `--skill-dir DIR` to choose where `SKILL.md` is copied. If `dotnet` is on `PATH`, the installer also builds the optional schema validator. `--with-dotnet` makes that build required.

Without the installer:

```bash
python3 -m pip install -r requirements.txt
python3 pptx_repair.py check deck.pptx --no-libreoffice
python3 pptx_repair.py fix deck.pptx -o deck-fixed.pptx
python3 pptx_repair.py nomotion deck.pptx -o deck-static.pptx
```

Exit codes for `check` (and for `fix`, which re-runs the checker):

| Code | Meaning |
| --- | --- |
| 0 | No problems. Warnings may still be printed. |
| 1 | One or more `PROBLEM:` lines. |
| 2 | The file could not be opened, or the command was used incorrectly. |

`fix` edits the file in place unless `-o` / `--output` is set. An in-place edit first copies the original to `deck.pptx.bak-YYYYMMDD` (and `b`, `c`, ... if that backup already exists). The repair unpacks the package, runs every automatic fix, and repacks it with `[Content_Types].xml` as the first zip entry, `ZIP_DEFLATED`, preserving the relative order of the other parts. New parts created by the repair are appended.

`nomotion` never overwrites its input. By default it writes `<name>-static.pptx`, turns Morph and Zoom transitions into Fade, and removes animation timelines. `--all-transitions` also turns every other non-fade transition into Fade. Advance-on-click and advance-time settings are kept. Check the static twin before you deliver it.

`--no-libreoffice` skips the headless PDF render. The package checks still run. LibreOffice and the .NET validator are optional: if they are missing, the checker prints a `WARN:` and continues.

## Why PowerPoint repairs files the other tools accept

LibreOffice is tolerant. It will open a deck and rewrite odd DrawingML on import, so a file can look fine there and still be rejected by PowerPoint.

The Open XML SDK validator checks each part against the ECMA / Office schema. Several of the failures below are schema-valid:

- `xml:space="preserve"` on a DrawingML text run (`<a:t>`). The schema allows the attribute. PowerPoint asks to repair the file until the attribute is gone.
- Adjust guides (`<a:gd>`) inside `<a:avLst>` on an arrow preset (`rightArrow`, `downArrow`, and the other `*Arrow` geometries). Renaming the guide is not enough. An empty `<a:avLst/>` opens cleanly.
- Strict-style percentages such as `val="100%"`. Transitional OOXML, which is what PowerPoint reads, stores these as integers in thousandths of a percent (`100%` is `100000`, `50%` is `50000`).
- One theme part shared by the slide master and the notes master (or a handout master). Each master needs its own theme part.
- `[Content_Types].xml` not stored as the first zip entry, stale slide counts in `docProps/app.xml`, duplicate shape ids, and two slides pointing at the same notes slide.

Schema validation is still worth running. It catches a different set of mistakes. It is not a substitute for the checks in this repo.

## Checks and automatic fixes

`PROBLEM:` lines fail the run. `WARN:` lines do not.

| Check | Auto-fixed by `fix` |
| --- | --- |
| `[Content_Types].xml` is not the first zip entry | Yes. Repack puts it first and keeps the other entries in their original order. |
| Duplicate zip entries, directory entries, bad entry names, encryption, compression other than store/deflate, corrupt members | Repack writes each extracted part once, drops directory entries, and uses deflate. Encrypted entries cannot be read. |
| Data descriptors, zip64, and invalid timestamps | Warning. Repack clears data descriptors and replaces invalid timestamps. |
| Missing content type, duplicate Default/Override, Override pointing at a missing part, image MIME mismatch, media whose bytes do not match the extension | New theme parts get an Override. Other content-type mistakes are reported. |
| Relationship target missing, duplicate `rId`, orphan `.rels`, unreferenced part, undeclared `r:embed` / `r:id` / `r:link` | Reported, not rewritten. |
| Percent strings such as `val="100%"` | Yes. Rewritten to thousandths of a percent. |
| `xml:space` on `<a:t>` | Yes. The attribute is removed. |
| Adjust guides on `*Arrow` preset geometries | Yes. `<a:avLst>...</a:avLst>` becomes `<a:avLst/>`. |
| Gradient with fewer than 2 stops | Reported. |
| Duplicate `cNvPr` shape id on a slide, layout, master, or notes page | Reported. Renumbering would break connectors. |
| Duplicate `sldId`, `sldId` below 256, reused or out-of-range master/layout ids | Reported. |
| Notes slide shared by more than one slide | Reported. |
| Slide/notes back-links, missing notesMaster relationship, `notesMasterIdLst` wiring | Reported. Notes placeholder `idx` values are remapped onto the notes master. |
| Theme part shared by two masters, or a master with no theme | Yes. The shared theme is copied so each master has its own part. |
| `docProps/app.xml` slide count, notes count, vector sizes, HeadingPairs vs TitlesOfParts, "Slide Titles" count | Yes. Counts are recomputed from the package. |
| `presentation.xml` child order | Reported. |
| `txBody` missing `bodyPr` or `a:p`; `pPr` / `endParaRPr` in the wrong position; group missing `chOff`/`chExt`; connector endpoint pointing at a missing shape; table row width | Reported. A short table frame is a warning. |
| Placeholder `idx` on a slide or notes slide that the layout or notes master does not define | Notes indexes are remapped. Other mismatches are reported. |
| Unrecognised `extLst` URI | Warning. |
| Slide with no title placeholder, text run under 10pt | Warning (`a11y:`). Does not change the exit code. |
| `python-pptx` cannot load the package | Reported. |
| LibreOffice cannot render a PDF | Reported when `soffice` is installed. Otherwise a warning. |
| Open XML SDK schema errors | Reported when `ooxml-validate` is built. Otherwise a warning. |

`pptx_check.py` is the checker. `pptx_package_fix.py` is the unpack-directory repair used by `fix` (it does not zip the result). `pptx_repair.py` is the single entry point most people want.

## Optional Open XML SDK validator

The .NET validator uses [DocumentFormat.OpenXml](https://github.com/dotnet/Open-XML-SDK) and checks the deck against the Office 2016 schema. The Python checker looks for it next to the scripts, at `ooxml-validate/bin/ooxml-validate.dll` (or `ooxml-validate/bin/Release/net8.0/ooxml-validate.dll`). Nothing is hard-coded to a machine path. If `dotnet` or the binary is missing, the checker warns and still runs every other check.

```bash
curl -sSL https://dot.net/v1/dotnet-install.sh | bash -s -- --channel 8.0 --install-dir "$HOME/.dotnet"
export PATH="$HOME/.dotnet:$PATH"
./install.sh --with-dotnet
```

Or build it yourself:

```bash
cd ooxml-validate
dotnet build -c Release -o bin
```

Schema lines from the validator are printed as `PROBLEM: schema: ...`. A validator crash is also a problem. A clean validator prints `errors: 0` and does not fail the run.

## Development

```bash
python3 -m pip install -r requirements.txt
python3 -m unittest discover -s tests -v
```

The tests build synthetic decks (text-run `xml:space`, arrow adjust guides, `val="100%"`, a theme shared by two masters, a stale `docProps/app.xml` slide count, and a zip whose `[Content_Types].xml` is not first). Each case must be reported by `pptx_check.py --no-libreoffice`, repaired by `pptx_repair.py fix`, and then pass the checker with exit code 0.

## License

MIT. See [LICENSE](LICENSE).
