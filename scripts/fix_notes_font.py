#!/usr/bin/env python3
"""Make the speaker notes in existing PowerPoint decks use Hyper Legible Next.

For each .pptx given, this:
  1. sets the heading and body fonts of the notes master's own theme to Hyper Legible Next,
  2. sets every Latin font in the notes master (e.g. Arial) to Hyper Legible Next,
  3. does the same for Latin fonts set on individual notes pages.

Slides are not touched. By default the result is saved as a new file next to the
original, named "<name> (notes fixed).pptx"; pass --in-place to overwrite instead.

Usage:
  python3 fix_notes_font.py deck.pptx [more.pptx ...] [--in-place]
  python3 fix_notes_font.py some/folder            (every .pptx under the folder)
"""

import argparse
import pathlib
import re
import sys

from pptx_package import (
    FONT,
    NS_REL_NOTES_MASTER,
    NS_REL_THEME,
    set_latin_font,
    read_package,
    rel_targets,
    set_theme_fonts,
    write_package,
)

SUFFIX = " (notes fixed)"


def fix_deck(src, dst):
    infos, data = read_package(src)
    names = set(data)

    masters = rel_targets(data, "ppt/presentation.xml", NS_REL_NOTES_MASTER)
    if not masters:
        return "skipped: no notes master (PowerPoint creates one when notes are first added)"
    notes_master = masters[0]

    report = []

    # Themes used by slide masters must not be changed: that would change the slides.
    slide_themes = set()
    for n in names:
        if re.fullmatch(r"ppt/slideMasters/slideMaster\d+\.xml", n):
            slide_themes.update(rel_targets(data, n, NS_REL_THEME))

    for theme in rel_targets(data, notes_master, NS_REL_THEME):
        if theme in slide_themes:
            report.append(f"{theme} is shared with the slides, left unchanged")
            continue
        xml, old = set_theme_fonts(data[theme].decode("utf-8"))
        data[theme] = xml.encode("utf-8")
        report.append(f"notes theme fonts {sorted(set(old))} -> {FONT}")

    xml, n = set_latin_font(data[notes_master].decode("utf-8"))
    data[notes_master] = xml.encode("utf-8")
    report.append(f"notes master: {n} fonts -> {FONT}")

    total = 0
    pages = 0
    for name in sorted(names):
        if re.fullmatch(r"ppt/notesSlides/notesSlide\d+\.xml", name):
            pages += 1
            xml, n = set_latin_font(data[name].decode("utf-8"))
            if n:
                data[name] = xml.encode("utf-8")
                total += n
    report.append(f"{pages} notes pages: {total} fonts -> {FONT}")

    write_package(dst, infos, data)
    return "; ".join(report)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("paths", nargs="+", help=".pptx files or folders")
    ap.add_argument("--in-place", action="store_true", help="overwrite the original files")
    args = ap.parse_args()

    decks = []
    for p in map(pathlib.Path, args.paths):
        if p.is_dir():
            decks += sorted(x for x in p.rglob("*.pptx") if not x.name.startswith("~$"))
        else:
            decks.append(p)

    failed = 0
    for deck in decks:
        if not args.in_place and deck.stem.endswith(SUFFIX):
            continue
        dst = deck if args.in_place else deck.with_name(deck.stem + SUFFIX + deck.suffix)
        try:
            print(f"{deck}\n  -> {dst.name}: {fix_deck(deck, dst)}")
        except Exception as e:  # report and keep going with the other decks
            failed += 1
            print(f"{deck}\n  !! failed: {e}", file=sys.stderr)
    return 1 if failed else 0


if __name__ == "__main__":
    sys.exit(main())
