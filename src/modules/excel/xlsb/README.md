# XLSB implementation

This directory implements Excel Binary Workbook (`.xlsb`) IO for the same
in-memory workbook model used by the XLSX serializer. XLSB is still an OOXML ZIP
package; its workbook, worksheet, shared-string, and style parts use BIFF12
records instead of XML.

## Architecture

- `binary.ts` owns the bounds-checked BIFF12 record framing and primitive
  readers/writers. Record payload parsers do not decode headers independently.
- `workbook-part.ts`, `worksheet-part.ts`, `shared-strings.ts`, `styles.ts`,
  `table-part.ts`, and `comments.ts` translate individual binary parts to and
  from the Excel core model. `auto-filter.ts` bridges the existing retained
  XLSX criteria XML to typed BIFF12 filter records.
- `package.ts` resolves OOXML relationships, assembles/extracts ZIP entries,
  lazily extracts only required parts, releases consumed data, applies document
  properties, and commits a parsed model atomically.
- `value-reader.ts` and `worksheet-part.ts#iterateWorksheetValueRows` provide a
  cached-value projection that avoids Workbook, Worksheet, Row, Cell, and
  cell-model allocations. `Stream.readRows` uses the same projection.
- `core/xlsb-io*` and `surface/xlsb*` provide the cross-platform `Xlsb`
  namespace. Only the Node surface exposes file-path methods.

The implementation uses the repository's Archive, Stream, XML, and utility
modules and adds no runtime dependency.

## Performance design

The parser separates **bytes**, **projected values**, **mutable model**, and
**passthrough snapshot** instead of treating “read XLSB” as one fixed amount of
work. This keeps the compatibility path intact while allowing read-only callers
to stop at a cheaper representation.

### Hot-path allocation rules

- One `XlsbBinaryReader` owns one cached `DataView`; primitive reads do not
  allocate a new view.
- Short cell records are normalized with a payload offset over the original
  bytes. They are not copied into synthetic long-record buffers.
- Blank records are classified before a reader, cell, row, or style copy is
  created.
- Style presence is precomputed, and formula groups use indexed lookup instead
  of repeated linear scans.
- The BIFF12 writer appends headers and payloads into one geometrically growing
  `Uint8Array`; it does not retain one allocation per record and concatenate the
  complete stream afterwards.
- ZIP entries are decompressed on demand and released after their phase. The
  central directory and compressed source remain available for later entries.

These are internal implementation choices, not public shortcuts: every bounds
check and typed parse error remains at the record/part boundary.

### Representation and lifetime

| Read path                           | Long-lived state                                                  | Best for                                        | Deliberate cost or loss                                                                    |
| ----------------------------------- | ----------------------------------------------------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------------ |
| Default `Workbook.read`             | Mutable model, original bytes, model snapshot                     | Editing and byte-exact unchanged passthrough    | Highest allocation and retained memory                                                     |
| `blankCells: "skip"`                | Mutable value-cell model plus passthrough state                   | Editing data with large formatted blank regions | Blank-cell styles absent from the model; edited strict writes report the count             |
| Add `sourceRetention: "discard"`    | Mutable model and fidelity counters                               | Read-only model inspection                      | No original bytes/snapshot and therefore no unchanged byte passthrough                     |
| `Xlsb.readRows` / `Stream.readRows` | Compressed input, shared metadata, current worksheet, yielded row | ETL, validation, analytics, CSV conversion      | Cached values only; no formula expressions, styles, document features, editing, or writing |

The value projection does not copy every shared value into an independent model
object. It resolves shared-string/style indexes only as required for the current
cell and stores values in a sparse zero-based row array. Dates still require the
style table because number formats carry their type semantics.

The compressed package cannot be released while its generator is active: ZIP
entry lookup is random access through the central directory. This is not true
constant-memory streaming over the original byte source. It is a bounded
**decompressed working set** with no retained workbook graph. Likewise, a caller
that pushes every yielded row into an array becomes the owner of that retained
memory.

Formula projections return the cached result stored in the file. They do not run
the formula engine, and the cache may be stale when the workbook producer saved
without recalculation. Use the full model plus `documonster/excel/formula` when
fresh calculation or formula expressions are required.

## Fidelity policy

Writing is strict by default. A workbook containing a feature that the BIFF12
writer cannot represent throws `ExcelNotSupportedError`; it is never silently
dropped. `unsupported: "ignore"` is the explicit lossy-output opt-in.

The reader preserves supported BIFF12 formula token arrays by default. Use
`formulas: "cached"` to request only the last calculated values; that lossy
choice is recorded so a later strict write fails instead of replacing formulas
with constants. `formulas: "error"` rejects formula cells during reading.

The reader keeps value-less styled cells by default. `blankCells: "skip"`
avoids materializing `BrtCellBlank` and `BrtShortBlank` records and suppresses
otherwise-default row headers left behind by those cells. The skipped count is
recorded: unchanged workbooks still use byte-for-byte passthrough, while edited
strict writes fail unless `unsupported: "ignore"` explicitly permits the lost
blank-cell formatting.

`sourceRetention: "discard"` omits the original package and model snapshot after
loading. This is useful for read-only full-model work: fidelity counters remain,
but byte-exact unchanged passthrough is intentionally unavailable. A strict
write still reports anything skipped during the read.

For data pipelines that need values rather than an editable document,
`Xlsb.readRows`, `Xlsb.readRowsFile`, and the format-neutral `Stream.readRows`
yield sparse cached-value arrays one non-empty row at a time. They retain the
compressed input bytes, shared metadata, and current decompressed worksheet, but
not a mutable cell graph or model snapshot. Formula expressions and styles are
deliberately not part of this projection; dates still use the workbook epoch
and cell number format.

An unchanged loaded XLSB is returned byte-for-byte, preserving macros and
opaque package parts. Once the model is edited, strict writing rejects any
unmodeled part instead of silently deleting it.

| Feature                        | Read                                                   | Write                |
| ------------------------------ | ------------------------------------------------------ | -------------------- |
| Numbers, strings, booleans     | Yes                                                    | Yes                  |
| Excel errors                   | Yes                                                    | BIFF12 `BErr` values |
| Dates / 1904 date system       | Yes                                                    | Yes                  |
| Shared and direct strings      | Yes                                                    | Shared strings       |
| Custom number formats          | Yes                                                    | Yes                  |
| Rows / columns / visibility    | Yes                                                    | Yes                  |
| Sheet visibility               | Yes                                                    | Yes                  |
| Merged ranges                  | Yes                                                    | Yes                  |
| Formula expressions            | Literals, operators, references and classic functions  | Same supported set   |
| Shared / legacy array formulas | Yes                                                    | Yes                  |
| Font/fill/border/alignment     | Yes                                                    | Yes                  |
| Cell protection                | Yes                                                    | Yes                  |
| Workbook/sheet views and panes | Yes                                                    | Yes                  |
| Defined names                  | References and supported formulas                      | Same supported set   |
| Hyperlinks                     | External and internal                                  | Yes                  |
| Page setup / headers / breaks  | Yes                                                    | Yes                  |
| Sheet protection               | ISO password hashes and permissions                    | Yes                  |
| Data validation                | Core rule types except `time`                          | Same supported set   |
| Auto-filter range and criteria | Values, date groups, custom, dynamic, top, color, icon | Same except color¹   |
| Rich text / notes              | Yes                                                    | Yes                  |
| Tables                         | Styles, formulas, structured references and filters    | Same supported set   |
| Drawings / charts / pivots     | Not yet                                                | Strict fail          |

¹ A color filter can be read and byte-preserved, but an edited write fails
strictly because its referenced differential style (DXF) is not modelled yet.

## Interoperability

Tests cover malformed framing, internal round-trips, Node file and stream IO,
browser execution, and an optional LibreOffice open/convert oracle. The oracle
runs when `DOCUMONSTER_XLSB_LIBREOFFICE_VALIDATION=1` is set and is enabled in
the repository's LibreOffice CI job. Development also checks valid files from
Apache POI, Calamine, and the Apache-licensed `jsxlsb` reference fixture, whose
shared strings, Unicode text, cell coordinates, and merged range are
intentionally different from the generated corpus.

Record IDs and payload layouts come from Microsoft's `[MS-XLSB]` specification.
The `jsxlsb` project was used as an interoperability reference, not as an
authority: several of its record IDs, direct-string/RK readers, and a row-header
writer differ from the current protocol specification, so those paths are not
copied verbatim.

### Reproducible corpus

`pnpm verify:xlsb-corpus` downloads a pinned, SHA-256-verified set of XLSB
fixtures from Calamine, Apache POI, and `jsxlsb`, reads each through the public
`Workbook` API, verifies byte-for-byte passthrough of unchanged files, and runs
the semantic expectations stored beside each selected fixture in the manifest.
Those probes cover worksheet names, the 1900/1904 date epochs, scalar and date
cells, formula text and cached results, comments, hyperlinks, Unicode, and
merged ranges. The `jsxlsb` fixture also receives a new cell, is serialized with
the explicit `unsupported: "ignore"` opt-in required by its opaque records, and
is read again; every original semantic probe and the mutation must survive. The
files are cached under the gitignored `tmp/xlsb-corpus/` directory and are not
distributed with documonster.

```bash
pnpm verify:xlsb-corpus              # populate or reuse the cache
pnpm verify:xlsb-corpus -- --offline # require a complete valid cache
pnpm verify:xlsb-corpus -- --refresh # redownload every pinned fixture
```

Set `DOCUMONSTER_XLSB_CORPUS_DIR` to include an additional private/local XLSB
tree. `DOCUMONSTER_XLSB_CORPUS_CACHE` overrides the cache path. The pinned
sources, revisions, licenses, and hashes live in
`scripts/xlsb-corpus-manifest.json`. The password-protected Calamine fixture is
kept as an expected rejection because encrypted OLE-wrapped XLSB packages are
outside the current ZIP-based reader.

### XLSX/XLSB benchmark

`pnpm benchmark:excel` (`pnpm benchmark:xlsb` remains an alias) builds one
representative workbook for each format and reports latency, CPU time and
utilization, throughput, sampled peak RSS/heap/external/ArrayBuffer memory,
retained memory, and p50/p95 distributions. Both formats receive the same
compression level, fixed ZIP timestamp, data, table, formulas, styles, note,
views, and metadata.

```bash
pnpm benchmark:excel
EXCEL_BENCHMARK_ROWS=50000 EXCEL_BENCHMARK_RUNS=7 pnpm benchmark:excel
EXCEL_BENCHMARK_TRAILING_BLANK_ROWS=16000 pnpm benchmark:excel
pnpm benchmark:compare before.json after.json
```

When trailing blank rows are requested, the result compares the default model,
`blankCells: "skip"`, XLSB `sourceRetention: "discard"`, and cross-format
value-row projection. The generated cells carry styles but no values, matching
the formatted tails produced by Excel.

The benchmark is diagnostic rather than a CI performance budget: machine load,
runtime version, and garbage collection materially affect timings. Its JSON
output records the Node version, complete configuration, and individual samples.
Sequential scenarios report peak-memory deltas because earlier scenarios affect
the same process; compare absolute RSS in isolated subprocesses. Use at least 20
measured runs when p95 matters — with eight nearest-rank samples, p95 is the
maximum. CI runs the command to prevent benchmark drift but does not enforce
timing thresholds.
