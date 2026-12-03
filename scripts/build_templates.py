#!/usr/bin/env python3
"""Build a PowerPoint template (.potx) from each theme (.thmx).

A .thmx carries the slide master, layouts and theme, but no notes master, so
speaker notes in decks made from it fall back to PowerPoint's default font.
Each .potx built here has the same slide master, layouts and theme, plus a notes
master whose text is set in Hyper Legible Next.

Usage:
  python3 build_templates.py                 (every .thmx in the folders next to this script)
  python3 build_templates.py path/to/X.thmx  (writes path/to/X.potx)
"""

import datetime
import pathlib
import re
import sys
import zipfile

from pptx_package import NOTES_MASTER_XML, read_package

CT_PRES_TEMPLATE = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"

PRES_PROPS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>
"""
VIEW_PROPS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="80000"/></p:normalViewPr><p:gridSpacing cx="76200" cy="76200"/></p:viewPr>
"""
TABLE_STYLES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>
"""


def rels(*items):
    body = "".join(f'<Relationship Id="{i}" Type="{t}" Target="{g}"/>' for i, t, g in items)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<Relationships xmlns="{PKG_REL}">{body}</Relationships>')


def build(thmx, potx):
    _, src = read_package(thmx)
    title = thmx.stem
    out = {}

    # Slide master, layouts and theme move from theme/ to ppt/. Their relative
    # relationship targets (../slideMasters/..., ../theme/...) stay valid.
    layouts = []
    for name, blob in src.items():
        if name.endswith("/"):
            continue
        if name.startswith(("theme/slideMasters/", "theme/slideLayouts/")):
            out["ppt/" + name[len("theme/"):]] = blob
            if re.fullmatch(r"theme/slideLayouts/slideLayout\d+\.xml", name):
                layouts.append("/ppt/" + name[len("theme/"):])
    theme_xml = src["theme/theme/theme1.xml"]
    out["ppt/theme/theme1.xml"] = theme_xml
    out["ppt/theme/theme2.xml"] = theme_xml  # the notes master gets its own copy of the theme

    pres = src["theme/presentation.xml"].decode("utf-8")
    if "<p:notesMasterIdLst" in pres:
        raise SystemExit(f"{thmx}: already has a notes master")
    pres = pres.replace("</p:sldMasterIdLst>",
                        '</p:sldMasterIdLst><p:notesMasterIdLst><p:notesMasterId r:id="rId2"/></p:notesMasterIdLst>', 1)
    out["ppt/presentation.xml"] = pres.encode("utf-8")
    out["ppt/_rels/presentation.xml.rels"] = rels(
        ("rId1", f"{REL}/slideMaster", "slideMasters/slideMaster1.xml"),
        ("rId2", f"{REL}/notesMaster", "notesMasters/notesMaster1.xml"),
        ("rId3", f"{REL}/theme", "theme/theme1.xml"),
        ("rId4", f"{REL}/presProps", "presProps.xml"),
        ("rId5", f"{REL}/viewProps", "viewProps.xml"),
        ("rId6", f"{REL}/tableStyles", "tableStyles.xml"),
    ).encode("utf-8")

    out["ppt/notesMasters/notesMaster1.xml"] = NOTES_MASTER_XML.encode("utf-8")
    out["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = rels(
        ("rId1", f"{REL}/theme", "../theme/theme2.xml")).encode("utf-8")
    out["ppt/presProps.xml"] = PRES_PROPS.encode("utf-8")
    out["ppt/viewProps.xml"] = VIEW_PROPS.encode("utf-8")
    out["ppt/tableStyles.xml"] = TABLE_STYLES.encode("utf-8")

    now = datetime.datetime.now(datetime.timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    out["docProps/core.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        f"<dc:title>{title}</dc:title>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now}</dcterms:modified>'
        "</cp:coreProperties>").encode("utf-8")
    out["docProps/app.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">'
        "<Application>Microsoft Office PowerPoint</Application><Slides>0</Slides><Notes>0</Notes></Properties>"
    ).encode("utf-8")

    root = [("rId1", f"{REL}/officeDocument", "ppt/presentation.xml"),
            ("rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"),
            ("rId3", f"{REL}/extended-properties", "docProps/app.xml")]
    if "docProps/thumbnail.jpeg" in src:  # preview shown in PowerPoint's template gallery
        out["docProps/thumbnail.jpeg"] = src["docProps/thumbnail.jpeg"]
        root.append(("rId4", f"{PKG_REL}/metadata/thumbnail", "docProps/thumbnail.jpeg"))
    out["_rels/.rels"] = rels(*root).encode("utf-8")

    o = "application/vnd.openxmlformats-officedocument."
    overrides = [("/ppt/presentation.xml", CT_PRES_TEMPLATE),
                 ("/ppt/slideMasters/slideMaster1.xml", o + "presentationml.slideMaster+xml"),
                 *[(p, o + "presentationml.slideLayout+xml") for p in sorted(layouts)],
                 ("/ppt/notesMasters/notesMaster1.xml", o + "presentationml.notesMaster+xml"),
                 ("/ppt/theme/theme1.xml", o + "theme+xml"),
                 ("/ppt/theme/theme2.xml", o + "theme+xml"),
                 ("/ppt/presProps.xml", o + "presentationml.presProps+xml"),
                 ("/ppt/viewProps.xml", o + "presentationml.viewProps+xml"),
                 ("/ppt/tableStyles.xml", o + "presentationml.tableStyles+xml"),
                 ("/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"),
                 ("/docProps/app.xml", o + "extended-properties+xml")]
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Default Extension="jpeg" ContentType="image/jpeg"/>'
          + "".join(f'<Override PartName="{p}" ContentType="{c}"/>' for p, c in overrides)
          + "</Types>")

    with zipfile.ZipFile(potx, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", ct)
        z.writestr("_rels/.rels", out.pop("_rels/.rels"))
        for name in sorted(out):
            z.writestr(name, out[name])


def main():
    args = [pathlib.Path(a) for a in sys.argv[1:]]
    if not args:
        args = sorted(pathlib.Path(__file__).resolve().parent.parent.glob("*/*.thmx"))
    for thmx in args:
        potx = thmx.with_suffix(".potx")
        build(thmx, potx)
        print(f"{thmx} -> {potx.name}")


if __name__ == "__main__":
    main()
