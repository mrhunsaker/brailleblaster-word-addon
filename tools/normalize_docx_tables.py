#!/usr/bin/env python3
"""Remove Word table merges from a DOCX package and make each table rectangular.

The original cell's text stays in its original (top-left for horizontal spans)
cell. Cells created to replace a horizontal span are blank. Vertical-merge
continuation cells remain as their own cells, with their own content retained.
A review report is emitted because this is structural normalization, not a
semantic reconstruction of the author's intended table layout.
"""
from __future__ import annotations

import argparse
import copy
import io
import json
import os
import re
import tempfile
import zipfile
from xml.sax.saxutils import quoteattr
from pathlib import Path
from xml.etree import ElementTree as ET

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ET.register_namespace("w", W)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")
ET.register_namespace("wp", "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing")
ET.register_namespace("a", "http://schemas.openxmlformats.org/drawingml/2006/main")
ET.register_namespace("pic", "http://schemas.openxmlformats.org/drawingml/2006/picture")

def qn(local: str) -> str:
    return f"{{{W}}}{local}"

def blank_cell_like(cell: ET.Element) -> ET.Element:
    new_cell = ET.Element(qn("tc"))
    props = cell.find(qn("tcPr"))
    if props is not None:
        copied_props = copy.deepcopy(props)
        # Generated cells take widths from the table grid, not the source cell.
        width = copied_props.find(qn("tcW"))
        if width is not None:
            copied_props.remove(width)
        new_cell.append(copied_props)
    ET.SubElement(new_cell, qn("p"))
    return new_cell

def _int_attr(node: ET.Element | None, default: int = 0) -> int:
    if node is None:
        return default
    raw = node.get(qn("val"))
    if raw is None:
        return default
    try:
        value = int(raw)
    except ValueError as exc:
        raise ValueError(f"Invalid Word table grid value: {raw!r}") from exc
    minimum = 1 if default == 1 else 0
    if value < minimum:
        raise ValueError(f"Word table grid value must be at least {minimum}: {value}")
    return value

def normalize_xml(xml_bytes: bytes, part_name: str) -> tuple[bytes, list[dict[str, object]]]:
    namespaces: dict[str, str] = {}
    for _, (prefix, uri) in ET.iterparse(io.BytesIO(xml_bytes), events=("start-ns",)):
        namespaces[prefix] = uri
        if not (prefix.startswith("ns") and prefix[2:].isdigit()):
            ET.register_namespace(prefix, uri)
    root = ET.fromstring(xml_bytes)
    report: list[dict[str, object]] = []
    changed = False

    for table_index, table in enumerate(root.iter(qn("tbl")), start=1):
        rows = table.findall(qn("tr"))
        if not rows:
            continue

        grid = table.find(qn("tblGrid"))
        grid_columns = len(grid.findall(qn("gridCol"))) if grid is not None else 0
        row_records: list[tuple[ET.Element, list[ET.Element], int, int]] = []
        max_columns = grid_columns

        for row_index, row in enumerate(rows, start=1):
            tr_pr = row.find(qn("trPr"))
            before = _int_attr(tr_pr.find(qn("gridBefore")) if tr_pr is not None else None)
            after = _int_attr(tr_pr.find(qn("gridAfter")) if tr_pr is not None else None)
            cells = row.findall(qn("tc"))
            expanded: list[ET.Element] = []
            merge_count = 0

            for cell in cells:
                if cell.find(".//" + qn("tbl")) is not None:
                    raise ValueError(f"{part_name}: nested table found in table {table_index}, row {row_index}; flatten it before normalization")

                props = cell.find(qn("tcPr"))
                span_node = props.find(qn("gridSpan")) if props is not None else None
                span = max(1, _int_attr(span_node, 1))
                vmerge = props.find(qn("vMerge")) if props is not None else None
                hmerge = props.find(qn("hMerge")) if props is not None else None
                if span_node is not None or vmerge is not None or hmerge is not None:
                    changed = True
                if span > 1 or vmerge is not None or hmerge is not None:
                    merge_count += 1

                if props is not None:
                    for tag in ("gridSpan", "vMerge", "hMerge"):
                        node = props.find(qn(tag))
                        if node is not None:
                            props.remove(node)
                    if span > 1:
                        # The original tcW describes the merged span. Once the
                        # span is expanded, tblGrid supplies the per-cell widths.
                        width = props.find(qn("tcW"))
                        if width is not None:
                            props.remove(width)

                expanded.append(cell)
                for _ in range(span - 1):
                    expanded.append(blank_cell_like(cell))

            if tr_pr is not None:
                for tag in ("gridBefore", "gridAfter"):
                    node = tr_pr.find(qn(tag))
                    if node is not None:
                        changed = True
                        tr_pr.remove(node)

            before_template = cells[0] if cells else ET.Element(qn("tc"))
            after_template = cells[-1] if cells else before_template
            if before:
                expanded = [blank_cell_like(before_template) for _ in range(before)] + expanded
            if after:
                expanded.extend(blank_cell_like(after_template) for _ in range(after))
            max_columns = max(max_columns, len(expanded))
            row_records.append((row, expanded, row_index, merge_count))

        if max_columns == 0:
            continue

        # Rebuild each row to the same physical cell count.
        for row, expanded, row_index, merge_count in row_records:
            template = expanded[-1] if expanded else blank_cell_like(ET.Element(qn("tc")))
            if len(expanded) < max_columns:
                changed = True
            while len(expanded) < max_columns:
                expanded.append(blank_cell_like(template))
            for old in row.findall(qn("tc")):
                row.remove(old)
            for cell in expanded:
                row.append(cell)
            if merge_count:
                report.append({
                    "part": part_name,
                    "table": table_index,
                    "row": row_index,
                    "merged_cells_or_spans_removed": merge_count,
                    "resulting_cell_count": len(expanded),
                })

        if grid is not None:
            grid_cols = grid.findall(qn("gridCol"))
            if len(grid_cols) != max_columns:
                changed = True
            while len(grid_cols) < max_columns:
                clone = copy.deepcopy(grid_cols[-1]) if grid_cols else ET.Element(qn("gridCol"))
                grid.append(clone)
                grid_cols.append(clone)
            while len(grid_cols) > max_columns:
                grid.remove(grid_cols.pop())

    if not changed:
        return xml_bytes, report

    serialized = ET.tostring(root, encoding="utf-8", xml_declaration=True).decode("utf-8")
    root_match = re.search(r"<([A-Za-z_][\\w:.-]*)(?=[\\s/>])", serialized)
    if root_match:
        close = serialized.find(">", root_match.end())
        if close >= 0:
            root_tag = serialized[root_match.start():close]
            declarations = []
            for prefix, uri in namespaces.items():
                attribute = "xmlns" if not prefix else "xmlns:" + prefix
                if re.search(r"\\s" + re.escape(attribute) + r"\\s*=", root_tag) is None:
                    declarations.append(" " + attribute + "=" + quoteattr(uri))
            if declarations:
                serialized = serialized[:close] + "".join(declarations) + serialized[close:]
    return serialized.encode("utf-8"), report

def normalize_package(source: Path, destination: Path) -> list[dict[str, object]]:
    if source.resolve() == destination.resolve():
        raise ValueError("source and destination must be different files")
    destination.parent.mkdir(parents=True, exist_ok=True)
    report: list[dict[str, object]] = []
    fd, temporary_name = tempfile.mkstemp(
        prefix=destination.name + ".", suffix=".tmp", dir=destination.parent
    )
    os.close(fd)
    temporary_path = Path(temporary_name)
    try:
        with zipfile.ZipFile(source, "r") as zin, zipfile.ZipFile(
            temporary_path, "w", zipfile.ZIP_DEFLATED
        ) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if item.filename.startswith("word/") and item.filename.endswith(".xml"):
                    # A malformed Word XML part must not be silently shipped as
                    # "normalized"; fail rather than create a misleading output.
                    data, changes = normalize_xml(data, item.filename)
                    report.extend(changes)
                zout.writestr(item, data)
        os.replace(temporary_path, destination)
    except Exception:
        temporary_path.unlink(missing_ok=True)
        raise
    return report

def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("input", type=Path, help="Source DOCX")
    parser.add_argument("output", type=Path, help="Normalized DOCX output (must differ from input)")
    parser.add_argument("--report", type=Path, help="Optional JSON report path")
    args = parser.parse_args()
    if args.input.resolve() == args.output.resolve():
        parser.error("input and output must be different files; keep the original as a backup")
    changes = normalize_package(args.input, args.output)
    report = {
        "input": str(args.input),
        "output": str(args.output),
        "merge_records": len(changes),
        "changes": changes,
        "review_required": True,
        "policy": "Original cell content is retained; horizontal span expansion creates blank cells. Review all tables for semantic layout and content placement.",
    }
    encoded = json.dumps(report, ensure_ascii=False, indent=2)
    if args.report:
        args.report.write_text(encoded + "\n", encoding="utf-8")
    print(encoded)

if __name__ == "__main__":
    main()
