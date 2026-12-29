# Tables

The interchange contract for tables is deliberately strict: **simple rectangular grids only**.

## Supported structure

A supported table has:
- one consistent number of logical columns;
- one cell per column in every row;
- no horizontal merges;
- no vertical merges;
- no nested tables.

A visually rectangular Word table can still contain merged-cell metadata in its underlying WordprocessingML. Inspect the DOCX structure, not only its appearance.

## Why merges are disallowed

Merged cells can be represented using OOXML grid spans, vertical merge continuation records, and legacy horizontal merge properties. Those structures can complicate cell order and the table model emitted by Pandoc. The project chooses a predictable rectangular structure over guessing how a complex table should be linearized.

## Audit in Word

The Ribbon table check audits the current document for unsupported table structures. Treat it as a warning/preflight check, not a semantic repair tool. Nested tables are rejected by the normalizer because flattening them would require editorial decisions.

## Normalize a copy

The Python normalizer removes merge semantics from Word XML parts, expands horizontal spans into blank cells, and pads rows to a rectangular shape. It never overwrites the source file:

```sh
python tools/normalize_docx_tables.py \
  source.docx normalized.docx \
  --report table-review.json
```

Behavior:
- the original cell content remains in its original cell;
- additional cells created for horizontal spans are blank;
- vertical-merge continuation cells remain separate and retain any content they contain;
- malformed grid metadata and nested tables cause an error;
- a JSON report records where merge structures were removed;
- the output is written only after successful processing.

## Mandatory human review

Normalization is structural, not semantic. It cannot know whether a merged heading should be repeated, moved, or represented as a note. Review the report and every normalized table for:
- lost grouping or heading meaning;
- content placement in continuation cells;
- blank cells introduced by horizontal expansion;
- row/column alignment;
- reading order and header association.

Do not delete the original DOCX. Keep the source, normalized output, and review report together.

## Automated coverage

CI creates a DOCX fixture with horizontal and vertical merges, normalizes it, imports it with Pandoc, and verifies that all resulting Pandoc table cells have row span and column span equal to one. This is a regression test of structural output, not a guarantee that the resulting table communicates the original author's intent.
