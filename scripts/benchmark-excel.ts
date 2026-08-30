import { readFile, writeFile } from "node:fs/promises";
import path from "node:path";

import {
  Cell,
  Column,
  Row,
  Stream,
  Table,
  Workbook,
  Worksheet
} from "../dist/esm/modules/excel/index.js";
import type {
  CellValueInput,
  WorkbookFormat,
  WorkbookReadOptions
} from "../dist/esm/modules/excel/index.js";
import {
  createBenchmarkReport,
  roundBenchmarkReport,
  runPerformanceBenchmark,
  type PerformanceBenchmarkResult
} from "./lib/performance-benchmark.ts";

const DEFAULT_ROWS = 10_000;
const DEFAULT_RUNS = 8;
const DEFAULT_WARMUPS = 2;
const DEFAULT_SAMPLE_INTERVAL_MS = 2;
const FIXED_MOD_TIME = new Date("2026-01-01T00:00:00.000Z");

const rows = positiveInteger("EXCEL_BENCHMARK_ROWS", "XLSB_BENCHMARK_ROWS", DEFAULT_ROWS);
const runs = positiveInteger("EXCEL_BENCHMARK_RUNS", "XLSB_BENCHMARK_RUNS", DEFAULT_RUNS);
const warmups = nonNegativeInteger("EXCEL_BENCHMARK_WARMUPS", DEFAULT_WARMUPS);
const sampleIntervalMs = positiveInteger(
  "EXCEL_BENCHMARK_SAMPLE_MS",
  undefined,
  DEFAULT_SAMPLE_INTERVAL_MS
);
const trailingBlankRows = nonNegativeInteger(
  "EXCEL_BENCHMARK_TRAILING_BLANK_ROWS",
  nonNegativeInteger("XLSB_BENCHMARK_TRAILING_BLANK_ROWS", 0)
);
const fixturePaths = process.argv.slice(2);
const results: PerformanceBenchmarkResult[] = [];
const syntheticBytes = new Map<WorkbookFormat, Uint8Array>();

for (const format of ["xlsx", "xlsb"] as const) {
  const workbook = buildWorkbook(rows, trailingBlankRows);
  const initialBytes = await Workbook.toBuffer(workbook, {
    format,
    zip: { level: 6, modTime: FIXED_MOD_TIME }
  });
  syntheticBytes.set(format, initialBytes);

  results.push(
    await measure(`synthetic/${format}/write`, initialBytes.byteLength, async () => {
      const bytes = await Workbook.toBuffer(workbook, {
        format,
        zip: { level: 6, modTime: FIXED_MOD_TIME }
      });
      if (bytes.byteLength !== initialBytes.byteLength) {
        throw new Error(`${format} benchmark write changed byte length`);
      }
      return bytes;
    })
  );

  results.push(
    await measure(`synthetic/${format}/read`, initialBytes.byteLength, async () => {
      const loaded = Workbook.create();
      await Workbook.read(loaded, initialBytes);
      assertLoadedWorkbook(loaded, rows, trailingBlankRows, "keep");
      return loaded;
    })
  );

  if (trailingBlankRows > 0) {
    results.push(
      await measure(`synthetic/${format}/read-skip-blank`, initialBytes.byteLength, async () => {
        const loaded = Workbook.create();
        await Workbook.read(loaded, initialBytes, { blankCells: "skip" });
        assertLoadedWorkbook(loaded, rows, trailingBlankRows, "skip");
        return loaded;
      })
    );
    if (format === "xlsb") {
      results.push(
        await measure(
          `synthetic/${format}/read-skip-blank-discard-source`,
          initialBytes.byteLength,
          async () => {
            const loaded = Workbook.create();
            await Workbook.read(loaded, initialBytes, {
              blankCells: "skip",
              sourceRetention: "discard"
            });
            assertLoadedWorkbook(loaded, rows, trailingBlankRows, "skip");
            return loaded;
          }
        )
      );
    }
  }
  results.push(
    await measure(`synthetic/${format}/read-value-rows`, initialBytes.byteLength, async () => {
      const summary = await consumeValueRows(initialBytes);
      if (summary.rowCount !== rows + 3 || summary.firstValue !== "Id") {
        throw new Error(
          `${format.toUpperCase()} value-row benchmark changed synthetic contents: ${JSON.stringify(summary)}`
        );
      }
      return summary;
    })
  );
}

for (const fixturePath of fixturePaths) {
  const fileBuffer = await readFile(fixturePath);
  const bytes = new Uint8Array(fileBuffer.buffer, fileBuffer.byteOffset, fileBuffer.byteLength);
  const fixture = path.basename(fixturePath);
  for (const blankCells of ["keep", "skip"] as const) {
    const expected = await inspectFixture(bytes, blankCells);
    results.push(
      await measure(`fixture/${fixture}/read-${blankCells}-blank`, bytes.byteLength, async () => {
        const loaded = Workbook.create();
        await Workbook.read(loaded, bytes, { blankCells });
        assertFixture(loaded, expected);
        return loaded;
      })
    );
  }
  const expected = await inspectFixture(bytes, "skip");
  results.push(
    await measure(
      `fixture/${fixture}/read-skip-blank-discard-source`,
      bytes.byteLength,
      async () => {
        const loaded = Workbook.create();
        await Workbook.read(loaded, bytes, {
          blankCells: "skip",
          sourceRetention: "discard"
        });
        assertFixture(loaded, expected);
        return loaded;
      }
    )
  );
  results.push(
    await measure(`fixture/${fixture}/read-value-rows`, bytes.byteLength, async () => {
      const summary = await consumeValueRows(bytes);
      if (
        summary.rowCount !== expected.actualRowCount ||
        JSON.stringify(summary.firstRow) !== JSON.stringify(expected.header)
      ) {
        throw new Error("XLSB value-row benchmark changed fixture contents");
      }
      return summary;
    })
  );
}

const report = roundBenchmarkReport(
  createBenchmarkReport(
    "excel-io",
    {
      rows,
      columns: 8,
      measuredCells: rows * 8,
      trailingBlankRows,
      runs,
      warmups,
      sampleIntervalMs,
      fixtureCount: fixturePaths.length,
      xlsxBytes: syntheticBytes.get("xlsx")!.byteLength,
      xlsbBytes: syntheticBytes.get("xlsb")!.byteLength
    },
    results
  )
);

printReport(report.results);
const json = `${JSON.stringify(report, null, 2)}\n`;
const outputPath = process.env.DOCUMONSTER_BENCHMARK_OUTPUT;
if (outputPath) {
  await writeFile(outputPath, json, "utf8");
  console.log(`\nJSON report: ${outputPath}`);
}
if (process.env.DOCUMONSTER_BENCHMARK_JSON === "1") {
  console.log(json);
}

async function measure<T>(
  name: string,
  bytesPerIteration: number,
  operation: () => T | Promise<T>
): Promise<PerformanceBenchmarkResult> {
  console.log(`Measuring ${name}...`);
  return runPerformanceBenchmark({
    name,
    iterations: runs,
    warmupIterations: warmups,
    sampleIntervalMs,
    bytesPerIteration,
    operation
  });
}

function buildWorkbook(rowCount: number, trailingBlankRowCount: number): Workbook.Handle {
  const workbook = Workbook.create();
  workbook.creator = "documonster Excel benchmark";
  workbook.company = "documonster";
  workbook.calcProperties = { fullCalcOnLoad: false };
  const sheet = Workbook.addWorksheet(workbook, "Transactions", {
    views: [{ state: "frozen", ySplit: 1, topLeftCell: "A2", activeCell: "A2" }]
  });
  const data: CellValueInput[][] = [];
  for (let index = 1; index <= rowCount; index++) {
    const worksheetRow = index + 1;
    const amount = (index * 37.17) % 10_000;
    data.push([
      index,
      `Region ${index % 12}`,
      `Customer ${index % 500}`,
      new Date(Date.UTC(2020 + (index % 6), index % 12, (index % 28) + 1)),
      amount,
      index % 3 === 0,
      `Order ${index.toString().padStart(6, "0")}`,
      { formula: `E${worksheetRow}*1.2`, result: amount * 1.2 }
    ]);
  }
  Table.add(sheet, {
    name: "TransactionsTable",
    ref: "A1",
    headerRow: true,
    totalsRow: false,
    style: { theme: "TableStyleMedium2", showRowStripes: true },
    columns: [
      { name: "Id" },
      { name: "Region" },
      { name: "Customer" },
      { name: "Date" },
      { name: "Amount" },
      { name: "Approved" },
      { name: "Description" },
      { name: "Gross" }
    ],
    rows: data
  });
  Column.setWidth(sheet, "B", 14);
  Column.setWidth(sheet, "C", 16);
  Column.setWidth(sheet, "D", 13);
  Column.setWidth(sheet, "G", 18);
  Column.setStyle(sheet, "D", { numFmt: "yyyy-mm-dd" });
  Column.setStyle(sheet, "E", { numFmt: "#,##0.00" });
  Column.setStyle(sheet, "H", { numFmt: "#,##0.00" });
  Cell.setComment(sheet, "A1", {
    author: "documonster",
    note: "Representative XLSX/XLSB IO benchmark"
  });
  for (let index = 0; index < trailingBlankRowCount; index++) {
    Cell.setStyle(sheet, `A${rowCount + 2 + index}`, { numFmt: "0.00" });
  }

  const summary = Workbook.addWorksheet(workbook, "Summary");
  Cell.setValue(summary, "A1", "Rows");
  Cell.setValue(summary, "B1", rowCount);
  Cell.setValue(summary, "A2", "Gross total");
  Cell.setValue(summary, "B2", {
    formula: `SUM(Transactions!H2:H${rowCount + 1})`,
    result: data.reduce((sum, row) => sum + (row[4] as number) * 1.2, 0)
  });
  return workbook;
}

function assertLoadedWorkbook(
  workbook: Workbook.Handle,
  rowCount: number,
  trailingBlankRowCount: number,
  blankCells: "keep" | "skip"
): void {
  const sheet = Workbook.getWorksheet(workbook, "Transactions");
  if (!sheet || Cell.getValue(sheet, `A${rowCount + 1}`) !== rowCount) {
    throw new Error("benchmark round-trip did not preserve the last transaction row");
  }
  const formula = Cell.getFormula(sheet, `H${rowCount + 1}`);
  if (formula !== `E${rowCount + 1}*1.2`) {
    throw new Error(`benchmark round-trip changed the last formula: ${formula}`);
  }
  if (trailingBlankRowCount > 0) {
    const address = `A${rowCount + trailingBlankRowCount + 1}`;
    const retained = Cell.find(sheet, address) !== undefined;
    if (retained !== (blankCells === "keep")) {
      throw new Error(`benchmark ${blankCells} read produced an unexpected cell at ${address}`);
    }
  }
}

interface FixtureExpectation {
  rowCount: number;
  actualRowCount: number;
  columnCount: number;
  actualColumnCount: number;
  dimensions: unknown;
  header: unknown[];
}

async function inspectFixture(
  bytes: Uint8Array,
  blankCells: "keep" | "skip"
): Promise<FixtureExpectation> {
  const workbook = Workbook.create();
  await Workbook.read(workbook, bytes, { blankCells } as WorkbookReadOptions);
  const sheet = Workbook.getWorksheets(workbook)[0];
  if (!sheet) {
    throw new Error("fixture contains no worksheet");
  }
  return {
    rowCount: Worksheet.rowCount(sheet),
    actualRowCount: Worksheet.actualRowCount(sheet),
    columnCount: Worksheet.columnCount(sheet),
    actualColumnCount: Worksheet.actualColumnCount(sheet),
    dimensions: Worksheet.dimensions(sheet),
    header: Row.getValues(sheet, 1)
  };
}

function assertFixture(workbook: Workbook.Handle, expected: FixtureExpectation): void {
  const sheet = Workbook.getWorksheets(workbook)[0];
  if (!sheet) {
    throw new Error("fixture benchmark read produced no worksheet");
  }
  const actual = {
    rowCount: Worksheet.rowCount(sheet),
    actualRowCount: Worksheet.actualRowCount(sheet),
    columnCount: Worksheet.columnCount(sheet),
    actualColumnCount: Worksheet.actualColumnCount(sheet),
    dimensions: Worksheet.dimensions(sheet),
    header: Row.getValues(sheet, 1)
  };
  if (JSON.stringify(actual) !== JSON.stringify(expected)) {
    throw new Error("fixture benchmark read changed worksheet contents");
  }
}

async function consumeValueRows(bytes: Uint8Array): Promise<{
  rowCount: number;
  firstValue: unknown;
  firstRow: unknown[];
  lastRowNumber: number;
}> {
  let rowCount = 0;
  let firstRow: unknown[] = [];
  let lastRowNumber = 0;
  for await (const row of Stream.readRows(bytes)) {
    rowCount++;
    if (rowCount === 1) {
      firstRow = row.values;
    }
    lastRowNumber = row.rowNumber;
  }
  return { rowCount, firstValue: firstRow[0], firstRow, lastRowNumber };
}

function printReport(items: readonly PerformanceBenchmarkResult[]): void {
  const headers = [
    "scenario",
    "latency p50/p95 ms",
    "CPU p50/p95 ms",
    "CPU p95 %",
    "MiB/s",
    "peak ΔRSS p95 MiB",
    "peak Δheap p95 MiB",
    "peak Δext p95 MiB",
    "peak ΔAB p95 MiB",
    "retained heap p50 MiB"
  ];
  const rows = items.map(item => [
    item.name,
    `${fixed(item.latencyMs.p50)} / ${fixed(item.latencyMs.p95)}`,
    `${fixed(item.cpuTotalMs.p50)} / ${fixed(item.cpuTotalMs.p95)}`,
    fixed(item.cpuPercent.p95),
    fixed(item.throughputMiBs),
    fixed(item.peakMemoryDeltaMiB.rss.p95),
    fixed(item.peakMemoryDeltaMiB.heapUsed.p95),
    fixed(item.peakMemoryDeltaMiB.external.p95),
    fixed(item.peakMemoryDeltaMiB.arrayBuffers.p95),
    fixed(item.retainedMemoryDeltaMiB.heapUsed.p50)
  ]);
  const widths = headers.map((header, index) =>
    Math.max(header.length, ...rows.map(row => row[index]!.length))
  );
  const line = `+-${widths.map(width => "-".repeat(width)).join("-+-")}-+`;
  console.log(`\n${line}`);
  console.log(formatRow(headers, widths));
  console.log(line);
  for (const row of rows) {
    console.log(formatRow(row, widths));
  }
  console.log(line);
}

function formatRow(values: readonly string[], widths: readonly number[]): string {
  return `| ${values.map((value, index) => value.padEnd(widths[index]!)).join(" | ")} |`;
}

function fixed(value: number): string {
  return value.toFixed(2);
}

function positiveInteger(
  primary: string,
  fallbackName: string | undefined,
  fallback: number
): number {
  const raw = process.env[primary] ?? (fallbackName ? process.env[fallbackName] : undefined);
  const value = Number(raw ?? fallback);
  if (!Number.isSafeInteger(value) || value <= 0) {
    throw new Error(`${primary} must be a positive integer`);
  }
  return value;
}

function nonNegativeInteger(primary: string, fallback: number): number {
  const value = Number(process.env[primary] ?? fallback);
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new Error(`${primary} must be a non-negative integer`);
  }
  return value;
}
