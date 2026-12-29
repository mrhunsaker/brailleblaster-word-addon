#!/usr/bin/env python3
"""Generate the Word add-in style catalog from BrailleBlaster's BANA sources."""
from __future__ import annotations

import argparse
import json
import re
import xml.etree.ElementTree as ET
from collections import defaultdict
from pathlib import Path

PLAIN_NUMERIC = re.compile(r"^\d+-\d+$")
PREFIXED_NUMERIC = re.compile(r"^([A-Za-z]+)(\d+-\d+)$")


def read_properties(path: Path) -> dict[str, str]:
    """Read the simple Java properties syntax used by bana-styles.properties."""
    result: dict[str, str] = {}
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith(("#", "!")):
            continue
        match = re.match(r"((?:\\.|[^=:\s])+)\s*[=:]\s*(.*)$", line)
        if not match:
            continue
        key, value = match.groups()
        key = re.sub(r"\\(.)", r"\1", key)
        value = re.sub(r"\\(.)", r"\1", value)
        result[key] = value
    return result


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--style-defs", required=True, type=Path, help="Path to BANA.styleDefs.xml")
    parser.add_argument("--friendly-names", required=True, type=Path, help="Path to bana-styles.properties")
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--source-commit", default="unrecorded", help="Upstream BrailleBlaster commit used for both input files")
    parser.add_argument("--source-repository", default="aphtech/brailleblaster")
    args = parser.parse_args()

    root = ET.parse(args.style_defs).getroot()
    names: list[str] = []
    definitions: dict[str, dict[str, str]] = {}
    for style in root.findall(".//style"):
        name_node = style.find("name")
        if name_node is None or not (name_node.text or "").strip():
            continue
        name = name_node.text.strip()
        if name not in names:
            names.append(name)
        definitions[name] = {
            child.tag: (child.text or "").strip()
            for child in list(style)
            if child.tag not in {"id", "name"} and len(list(child)) == 0
        }

    friendly = read_properties(args.friendly_names)
    numeric = sorted((n for n in names if PLAIN_NUMERIC.fullmatch(n)),
                     key=lambda n: tuple(map(int, n.split("-"))))
    families: dict[str, list[str]] = defaultdict(list)
    for name in names:
        match = PREFIXED_NUMERIC.fullmatch(name)
        if match:
            families[match.group(1).upper()].append(name)

    catalog = {
        "source": {
            "repository": args.source_repository,
            "commit": args.source_commit,
            "styleDefinitions": str(args.style_defs),
            "friendlyNames": str(args.friendly_names),
        },
        "numericIndentStyles": numeric,
        "prefixedIndentFamilies": {
            prefix: sorted(families[prefix], key=lambda n: (
                tuple(map(int, re.search(r"(\d+-\d+)$", n).group(1).split("-"))), n
            ))
            for prefix in (
                [name for name in ("L", "I", "E", "P", "G", "T") if name in families]
                + sorted(name for name in families if name not in {"L", "I", "E", "P", "G", "T"})
            )
        },
        "semanticStyles": [n for n in names if not PLAIN_NUMERIC.fullmatch(n)
                           and not PREFIXED_NUMERIC.fullmatch(n)],
        "friendlyNames": friendly,
        "styleProperties": definitions,
        "requiredAddonStyles": [
            "BB Page Break First Paragraph",
            "BB Print Page Number",
            "BB Reference Page Number",
        ],
        "notes": [
            "Style names are exact DOCX custom style names; do not normalize or rename them.",
            "Friendly names are display labels only.",
            "The XML and properties files supplied to this generator are the authoritative source.",
        ],
    }
    args.output.parent.mkdir(parents=True, exist_ok=True)
    args.output.write_text(json.dumps(catalog, ensure_ascii=False, indent=2) + "\n",
                           encoding="utf-8")
    print(f"Wrote {args.output}: {len(numeric)} plain numeric styles, "
          f"{sum(map(len, families.values()))} prefixed styles, {len(catalog['semanticStyles'])} semantic styles")


if __name__ == "__main__":
    main()
