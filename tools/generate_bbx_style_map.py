#!/usr/bin/env python3
"""Regenerate the embedded BANA style-name map in bbx/bbx.lua."""
from __future__ import annotations
import argparse
import json
import re
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
BEGIN = "-- BEGIN GENERATED BANA STYLE MAP (tools/generate_bbx_style_map.py)"
END = "-- END GENERATED BANA STYLE MAP"

def unescape_properties(value: str) -> str:
    return value.replace(r"\ ", " ").replace(r"\\", "\\")

def load_names(catalog_path: Path, properties_path: Path) -> dict[str, str]:
    catalog = json.loads(catalog_path.read_text(encoding="utf-8"))
    canonical = (
        list(catalog["numericIndentStyles"])
        + [name for family in catalog["prefixedIndentFamilies"].values() for name in family]
        + list(catalog["semanticStyles"])
    )
    mapping = {name: name for name in canonical}
    for raw in properties_path.read_text(encoding="utf-8-sig").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        key, value = unescape_properties(key), unescape_properties(value)
        if key in mapping:
            mapping[value] = key
    return mapping

def lua_quote(value: str) -> str:
    return '"' + value.replace("\\", "\\\\").replace('"', '\\"').replace("\n", "\\n") + '"'

def render(mapping: dict[str, str]) -> str:
    rows = [BEGIN, "local BANA_STYLE_MAP = {"]
    rows.extend(f"  [{lua_quote(key)}] = {lua_quote(mapping[key])}," for key in sorted(mapping))
    rows.extend(["}", END])
    return "\n".join(rows)

def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--catalog", type=Path, default=ROOT / "catalog/style-catalog.json")
    parser.add_argument("--properties", type=Path, default=ROOT / "catalog/bana-styles.properties")
    parser.add_argument("--writer", type=Path, default=ROOT / "bbx/bbx.lua")
    args = parser.parse_args()
    source = args.writer.read_text(encoding="utf-8")
    pattern = re.compile(re.escape(BEGIN) + r".*?" + re.escape(END), re.DOTALL)
    if not pattern.search(source):
        raise SystemExit("Generated BANA style-map markers were not found in writer.")
    args.writer.write_text(pattern.sub(render(load_names(args.catalog, args.properties)), source, count=1), encoding="utf-8")

if __name__ == "__main__":
    main()
