#!/usr/bin/env python3
"""Verify that table effect edits preserve valid OOXML, styles and cell contents.

Run: python3 tests/regression/table_effects.py /path/to/officecli
Uses only the public CLI and reads the generated packages without editing XML.
"""

import os
from pathlib import Path
import subprocess
import sys
import tempfile
from xml.etree import ElementTree as ET
from zipfile import ZipFile


DRAWING = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
EFFECTS = {"shadow": "outerShdw", "glow": "glow"}
VALUES = {"shadow": "000000-4-45-3-40", "glow": "FF0000-4-75"}


def run(cli, *args):
    result = subprocess.run(
        [cli, *map(str, args), "--json"],
        env={**os.environ, "OFFICECLI_NO_AUTO_RESIDENT": "1", "OFFICECLI_SKIP_UPDATE": "1"},
        capture_output=True,
        text=True,
        timeout=60,
    )
    if result.returncode:
        raise AssertionError(
            f"officecli {' '.join(map(str, args))} failed:\n"
            f"{result.stdout}{result.stderr}"
        )


def read_table(path):
    with ZipFile(path) as archive:
        slide = ET.fromstring(archive.read("ppt/slides/slide1.xml"))
    tables = slide.findall(f".//{DRAWING}tbl")
    assert len(tables) == 1, "The edited slide must retain its table"
    return tables[0]


def content_and_style(table):
    props = table.find(f"{DRAWING}tblPr")
    return (
        tuple(sorted(props.attrib.items())),
        tuple(ET.tostring(child) for child in props if child.tag != f"{DRAWING}effectLst"),
        tuple(ET.tostring(child) for child in table if child.tag != f"{DRAWING}tblPr"),
    )


def check(cli, path, original, effects):
    run(cli, "validate", path)
    table = read_table(path)
    assert content_and_style(table) == original, "Effect edit changed table content or styling"
    props = table.find(f"{DRAWING}tblPr")
    effect_list = props.find(f"{DRAWING}effectLst")
    actual = set() if effect_list is None else {child.tag for child in effect_list}
    expected = {f"{DRAWING}{EFFECTS[effect]}" for effect in effects}
    assert actual == expected, f"Expected effects {expected}, got {actual}"


def main(cli):
    with tempfile.TemporaryDirectory(prefix="officecli-table-effects-") as directory:
        for effects in (("shadow",), ("glow",), ("shadow", "glow")):
            path = Path(directory) / f"{'-'.join(effects)}.pptx"
            run(cli, "create", path)
            run(cli, "add", path, "/", "--type", "slide", "--prop", "layout=blank")
            run(cli, "add", path, "/slide[1]", "--type", "table",
                "--prop", "style=medium2", "--prop", "data=Item,Value;A,10;B,20")
            run(cli, "set", path, "/slide[1]/table[1]/tr[2]/tc[1]",
                "--prop", "bold=true", "--prop", "fill=F0F0F0")
            original = content_and_style(read_table(path))
            check(cli, path, original, ())

            properties = [arg for effect in effects for arg in ("--prop", f"{effect}={VALUES[effect]}")]
            run(cli, "set", path, "/slide[1]/table[1]", *properties)
            check(cli, path, original, effects)

            remaining = list(effects)
            for effect in effects:
                run(cli, "set", path, "/slide[1]/table[1]", "--prop", f"{effect}=none")
                remaining.remove(effect)
                check(cli, path, original, remaining)
            print(f"PASS: {' + '.join(effects)} add/remove preserves valid table content and style")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: table_effects.py /path/to/officecli")
    main(sys.argv[1])
