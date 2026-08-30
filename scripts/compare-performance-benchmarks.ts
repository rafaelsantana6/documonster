import { readFile } from "node:fs/promises";

import type { BenchmarkReport } from "./lib/performance-benchmark.ts";

const [beforePath, afterPath] = process.argv.slice(2);
if (!beforePath || !afterPath) {
  throw new Error("usage: pnpm benchmark:compare <before.json> <after.json>");
}

const before = await readReport(beforePath);
const after = await readReport(afterPath);
const beforeByName = new Map(before.results.map(result => [result.name, result]));

console.log("| scenario | metric | before | after | change |");
console.log("| --- | --- | ---: | ---: | ---: |");
for (const result of after.results) {
  const previous = beforeByName.get(result.name);
  if (!previous) {
    console.log(`| ${result.name} | added | — | — | — |`);
    continue;
  }
  printMetric(result.name, "latency p50 (ms)", previous.latencyMs.p50, result.latencyMs.p50);
  printMetric(result.name, "latency p95 (ms)", previous.latencyMs.p95, result.latencyMs.p95);
  printMetric(result.name, "CPU p95 (ms)", previous.cpuTotalMs.p95, result.cpuTotalMs.p95);
  printMetric(
    result.name,
    "peak heap delta p95 (MiB)",
    previous.peakMemoryDeltaMiB.heapUsed.p95,
    result.peakMemoryDeltaMiB.heapUsed.p95
  );
  printMetric(
    result.name,
    "peak external delta p95 (MiB)",
    previous.peakMemoryDeltaMiB.external.p95,
    result.peakMemoryDeltaMiB.external.p95
  );
  printMetric(
    result.name,
    "retained heap p50 (MiB)",
    previous.retainedMemoryDeltaMiB.heapUsed.p50,
    result.retainedMemoryDeltaMiB.heapUsed.p50
  );
}

async function readReport(path: string): Promise<BenchmarkReport> {
  const value = JSON.parse(await readFile(path, "utf8")) as Partial<BenchmarkReport>;
  if (!Array.isArray(value.results)) {
    throw new Error(`${path} is not a benchmark report`);
  }
  return value as BenchmarkReport;
}

function printMetric(name: string, metric: string, before: number, after: number): void {
  const change =
    before === 0 ? (after === 0 ? 0 : Number.POSITIVE_INFINITY) : ((after - before) / before) * 100;
  console.log(
    `| ${name} | ${metric} | ${format(before)} | ${format(after)} | ${formatChange(change)} |`
  );
}

function format(value: number): string {
  return value.toFixed(2);
}

function formatChange(value: number): string {
  if (!Number.isFinite(value)) {
    return "n/a";
  }
  const sign = value > 0 ? "+" : "";
  return `${sign}${value.toFixed(1)}%`;
}
