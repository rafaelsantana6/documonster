/**
 * Runtime-neutral performance benchmark primitives.
 *
 * This module deliberately knows nothing about document formats. Benchmark
 * scenarios provide one operation and an optional release callback; the
 * collector owns warmup, GC boundaries, latency/CPU sampling, peak memory,
 * retained memory, percentiles, throughput, and JSON-compatible output.
 */

import { performance } from "node:perf_hooks";

const BYTES_PER_MEBIBYTE = 1_048_576;

// A module-level root prevents V8's liveness analysis from collecting an
// operation result before retained-memory sampling. A local that is never read
// again is not sufficient: optimized code may treat it as dead before GC runs.
const retainedBenchmarkRoots = new Set<unknown>();

export interface MemorySnapshot {
  rss: number;
  heapUsed: number;
  external: number;
  arrayBuffers: number;
}

export interface Distribution {
  mean: number;
  min: number;
  p50: number;
  p95: number;
  max: number;
}

export interface BenchmarkSample {
  durationMs: number;
  cpuUserMs: number;
  cpuSystemMs: number;
  cpuTotalMs: number;
  cpuPercent: number;
  peakMemoryBytes: MemorySnapshot;
  peakMemoryDeltaBytes: MemorySnapshot;
  retainedMemoryDeltaBytes: MemorySnapshot;
}

export interface PerformanceBenchmarkResult {
  name: string;
  iterations: number;
  warmupIterations: number;
  sampleIntervalMs: number;
  bytesPerIteration: number;
  throughputMiBs: number;
  latencyMs: Distribution;
  cpuUserMs: Distribution;
  cpuSystemMs: Distribution;
  cpuTotalMs: Distribution;
  cpuPercent: Distribution;
  peakMemoryMiB: MemoryDistribution;
  peakMemoryDeltaMiB: MemoryDistribution;
  retainedMemoryDeltaMiB: MemoryDistribution;
  samples: BenchmarkSample[];
}

export interface MemoryDistribution {
  rss: Distribution;
  heapUsed: Distribution;
  external: Distribution;
  arrayBuffers: Distribution;
}

export interface PerformanceBenchmarkOptions<T> {
  name: string;
  iterations: number;
  warmupIterations?: number;
  sampleIntervalMs?: number;
  bytesPerIteration?: number;
  operation: () => T | Promise<T>;
  /** Release the operation result after retained-memory sampling. */
  release?: (value: T) => void | Promise<void>;
}

export interface BenchmarkReport {
  suite: string;
  generatedAt: string;
  runtime: {
    node: string;
    platform: NodeJS.Platform;
    arch: string;
    gcExposed: boolean;
  };
  configuration: Record<string, string | number | boolean | null>;
  results: PerformanceBenchmarkResult[];
}

export function percentile(values: readonly number[], fraction: number): number {
  if (values.length === 0) {
    throw new RangeError("cannot calculate a percentile of an empty sample");
  }
  if (!Number.isFinite(fraction) || fraction < 0 || fraction > 1) {
    throw new RangeError(`percentile fraction must be between 0 and 1: ${fraction}`);
  }
  const sorted = [...values].sort((left, right) => left - right);
  if (fraction === 0) {
    return sorted[0]!;
  }
  return sorted[Math.ceil(sorted.length * fraction) - 1]!;
}

export function summarizeDistribution(values: readonly number[]): Distribution {
  if (values.length === 0) {
    throw new RangeError("cannot summarize an empty sample");
  }
  const total = values.reduce((sum, value) => sum + value, 0);
  return {
    mean: total / values.length,
    min: Math.min(...values),
    p50: percentile(values, 0.5),
    p95: percentile(values, 0.95),
    max: Math.max(...values)
  };
}

export async function runPerformanceBenchmark<T>(
  options: PerformanceBenchmarkOptions<T>
): Promise<PerformanceBenchmarkResult> {
  assertPositiveInteger(options.iterations, "iterations");
  const warmupIterations = options.warmupIterations ?? 1;
  const sampleIntervalMs = options.sampleIntervalMs ?? 2;
  assertNonNegativeInteger(warmupIterations, "warmupIterations");
  assertPositiveInteger(sampleIntervalMs, "sampleIntervalMs");
  const bytesPerIteration = options.bytesPerIteration ?? 0;
  if (!Number.isFinite(bytesPerIteration) || bytesPerIteration < 0) {
    throw new RangeError(`bytesPerIteration must be a non-negative number: ${bytesPerIteration}`);
  }

  let warmupValue: T | undefined;
  for (let index = 0; index < warmupIterations; index++) {
    warmupValue = await options.operation();
    await options.release?.(warmupValue);
    warmupValue = undefined;
  }

  const samples: BenchmarkSample[] = [];
  for (let index = 0; index < options.iterations; index++) {
    await settleGarbageCollector();
    const before = readMemorySnapshot();
    let peak = before;
    const timer = setInterval(() => {
      peak = mergeMemoryPeak(peak, readMemorySnapshot());
    }, sampleIntervalMs);
    timer.unref?.();

    const cpuStart = process.cpuUsage();
    const timeStart = performance.now();
    let value: T | undefined;
    try {
      value = await options.operation();
    } finally {
      clearInterval(timer);
    }
    retainedBenchmarkRoots.add(value!);
    const durationMs = performance.now() - timeStart;
    const cpu = process.cpuUsage(cpuStart);
    peak = mergeMemoryPeak(peak, readMemorySnapshot());

    await settleGarbageCollector();
    const retained = readMemorySnapshot();
    if (!retainedBenchmarkRoots.has(value!)) {
      throw new Error("benchmark result was released before retained-memory sampling");
    }
    const cpuUserMs = cpu.user / 1_000;
    const cpuSystemMs = cpu.system / 1_000;
    const cpuTotalMs = cpuUserMs + cpuSystemMs;
    samples.push({
      durationMs,
      cpuUserMs,
      cpuSystemMs,
      cpuTotalMs,
      cpuPercent: durationMs > 0 ? (cpuTotalMs / durationMs) * 100 : 0,
      peakMemoryBytes: peak,
      peakMemoryDeltaBytes: subtractMemory(peak, before, true),
      retainedMemoryDeltaBytes: subtractMemory(retained, before, false)
    });

    await options.release?.(value!);
    retainedBenchmarkRoots.delete(value!);
    value = undefined;
  }

  const latencyMs = summarizeDistribution(samples.map(sample => sample.durationMs));
  return {
    name: options.name,
    iterations: options.iterations,
    warmupIterations,
    sampleIntervalMs,
    bytesPerIteration,
    throughputMiBs:
      bytesPerIteration > 0 && latencyMs.mean > 0
        ? bytesPerIteration / BYTES_PER_MEBIBYTE / (latencyMs.mean / 1_000)
        : 0,
    latencyMs,
    cpuUserMs: summarizeDistribution(samples.map(sample => sample.cpuUserMs)),
    cpuSystemMs: summarizeDistribution(samples.map(sample => sample.cpuSystemMs)),
    cpuTotalMs: summarizeDistribution(samples.map(sample => sample.cpuTotalMs)),
    cpuPercent: summarizeDistribution(samples.map(sample => sample.cpuPercent)),
    peakMemoryMiB: summarizeMemory(samples, "peakMemoryBytes"),
    peakMemoryDeltaMiB: summarizeMemory(samples, "peakMemoryDeltaBytes"),
    retainedMemoryDeltaMiB: summarizeMemory(samples, "retainedMemoryDeltaBytes"),
    samples
  };
}

export function createBenchmarkReport(
  suite: string,
  configuration: BenchmarkReport["configuration"],
  results: PerformanceBenchmarkResult[]
): BenchmarkReport {
  return {
    suite,
    generatedAt: new Date().toISOString(),
    runtime: {
      node: process.version,
      platform: process.platform,
      arch: process.arch,
      gcExposed: typeof globalThis.gc === "function"
    },
    configuration,
    results
  };
}

export function roundBenchmarkReport(report: BenchmarkReport, digits = 3): BenchmarkReport {
  return mapNumbers(report, value => round(value, digits)) as BenchmarkReport;
}

function summarizeMemory(
  samples: readonly BenchmarkSample[],
  field: "peakMemoryBytes" | "peakMemoryDeltaBytes" | "retainedMemoryDeltaBytes"
): MemoryDistribution {
  return {
    rss: summarizeDistribution(samples.map(sample => toMiB(sample[field].rss))),
    heapUsed: summarizeDistribution(samples.map(sample => toMiB(sample[field].heapUsed))),
    external: summarizeDistribution(samples.map(sample => toMiB(sample[field].external))),
    arrayBuffers: summarizeDistribution(samples.map(sample => toMiB(sample[field].arrayBuffers)))
  };
}

function readMemorySnapshot(): MemorySnapshot {
  const memory = process.memoryUsage();
  return {
    rss: memory.rss,
    heapUsed: memory.heapUsed,
    external: memory.external,
    arrayBuffers: memory.arrayBuffers
  };
}

function mergeMemoryPeak(left: MemorySnapshot, right: MemorySnapshot): MemorySnapshot {
  return {
    rss: Math.max(left.rss, right.rss),
    heapUsed: Math.max(left.heapUsed, right.heapUsed),
    external: Math.max(left.external, right.external),
    arrayBuffers: Math.max(left.arrayBuffers, right.arrayBuffers)
  };
}

function subtractMemory(
  value: MemorySnapshot,
  baseline: MemorySnapshot,
  clampAtZero: boolean
): MemorySnapshot {
  const delta = (current: number, before: number) => {
    const result = current - before;
    return clampAtZero ? Math.max(0, result) : result;
  };
  return {
    rss: delta(value.rss, baseline.rss),
    heapUsed: delta(value.heapUsed, baseline.heapUsed),
    external: delta(value.external, baseline.external),
    arrayBuffers: delta(value.arrayBuffers, baseline.arrayBuffers)
  };
}

async function settleGarbageCollector(): Promise<void> {
  const gc = (globalThis as typeof globalThis & { gc?: () => void }).gc;
  // WeakMap values are ephemerons. A workbook can own a large load-state value
  // through a WeakMap, and V8 may need more than one collection to discover
  // that the released key and then its value are unreachable. Multiple turns
  // keep the next sample's baseline from including the previous workbook.
  for (let pass = 0; pass < 3; pass++) {
    gc?.();
    await eventLoopTurn();
  }
}

function eventLoopTurn(): Promise<void> {
  return new Promise(resolve => setImmediate(resolve));
}

function toMiB(bytes: number): number {
  return bytes / BYTES_PER_MEBIBYTE;
}

function assertPositiveInteger(value: number, label: string): void {
  if (!Number.isSafeInteger(value) || value <= 0) {
    throw new RangeError(`${label} must be a positive safe integer: ${value}`);
  }
}

function assertNonNegativeInteger(value: number, label: string): void {
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new RangeError(`${label} must be a non-negative safe integer: ${value}`);
  }
}

function round(value: number, digits: number): number {
  const scale = 10 ** digits;
  return Math.round(value * scale) / scale;
}

function mapNumbers(value: unknown, transform: (value: number) => number): unknown {
  if (typeof value === "number") {
    return transform(value);
  }
  if (Array.isArray(value)) {
    return value.map(item => mapNumbers(item, transform));
  }
  if (value && typeof value === "object") {
    return Object.fromEntries(
      Object.entries(value).map(([key, item]) => [key, mapNumbers(item, transform)])
    );
  }
  return value;
}
