# Examples

Two kinds of examples live in this tree. Both are self-contained — every
program creates whatever input it needs and writes its results to its own
`out/` directory.

Prerequisites, once (see the [Quick Start](../README.md#quick-start) for
details): Go 1.21+ with cgo, the engine's native libraries on the loader path,
and — optionally — an Aspose.Cells license through the `LicenseFilePath`
environment variable. Without a license the examples run in evaluation mode:
watermarked output, and a budget of 100 workbook loads per process.

## Standalone samples

Each is an independent Go module: `cd` into it and `go run .`. Their `go.mod`
carries a `replace` pointing at this checkout, so they work against the
repository sources; once v26.12.0 is published, drop the `replace` line and run
`go mod tidy` to depend on the released module.

| Sample | What it shows |
| --- | --- |
| [`hello-world/`](hello-world) | Write cells and style one of them — the smallest end-to-end use. Output: `hello.xlsx`. |
| [`report-from-db/`](report-from-db) | Export query results to XLSX with a header row and autofilter, using `editor.WriteRows[T]` and `excel` struct tags. Output: `report.xlsx`. |
| [`template-fill/`](template-fill) | Load a template workbook, fill its dynamic cells, save under a new name. Output: `template.xlsx` (created once) and `invoice.xlsx`. |
| [`xlsx-to-pdf/`](xlsx-to-pdf) | Convert a file to PDF — a file source, a format option, a file sink. Output: `input.xlsx` (created once) and `input.pdf`. |
| [`chart-demo/`](chart-demo) | Build a table and add a preset-styled column chart over it. Output: `chart.xlsx`. |
| [`bulk-export/`](bulk-export) | Write 50,000 rows straight to disk and report throughput (≈55k rows/s on a dev machine). Output: `products.xlsx`. |

```sh
cd hello-world && go run .
```

## CI-verified examples

These are part of the main module and use the fixtures in [`data/`](data),
writing to `examples/<name>/out`. Run them through the scripts; everything they
produce is also compared against a semantic golden file by
[`tools/verify_examples`](../tools/verify_examples):

```sh
./examples/run.sh            # all nine, in this order (Linux/macOS)
examples\run.ps1             # Windows
```

| Example | What it shows |
| --- | --- |
| [`chart/`](chart) | The chart side of the editor DSL: add charts, change type / title / built-in style / legend / placement, re-point source data, grow and shrink series, delete. |
| [`chart-export/`](chart-export) | Export charts as PNG, JPEG, SVG, and real PDF with explicit size and JPEG quality. |
| [`convert/`](convert) | One conversion call per format, with the output shape chosen by the sink: bytes, stream, or file (PDF, Markdown, CSV, JSON, HTML, XLSX). |
| [`edit/`](edit) | Programmatic editing: values, styling, range operations (insert, delete, merge, unmerge, clear), named ranges, comments, and workbook encryption. |
| [`features/`](features) | The v26.12.0 worksheet features end to end: hyperlinks, autofilter, pivot tables, pictures, and shape reads. |
| [`merge-split/`](merge-split) | Merge workbooks into one, then split back into per-sheet files (folder) or archive entries (zip). |
| [`query/`](query) | Typed reads: cells, ranges, whole sheets, dimensions, merged areas, named ranges, and cell comments. |
| [`transfer/`](transfer) | Export ranges to JSON and workbooks to XML; import CSV, JSON, and XML data into a sheet. |
| [`validation-cf/`](validation-cf) | Data validation (number ranges, lists, formulas) and all seven conditional-formatting rule families. |

## More

- [`run_all.sh`](run_all.sh) / [`run_all.ps1`](run_all.ps1) — build, vet, gofmt,
  run the full test suite, then run every CI-verified example.
- [`../tools/verify_examples`](../tools/verify_examples) — run the CI-verified
  examples in a sandbox and diff semantic snapshots against golden files.
- [Blog posts](../blogs/README.md) — longer narrative walkthroughs of the same
  capabilities.
