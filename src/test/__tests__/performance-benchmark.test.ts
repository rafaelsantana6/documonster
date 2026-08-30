import {
  percentile,
  runPerformanceBenchmark,
  summarizeDistribution
} from "../../../scripts/lib/performance-benchmark";

describe("performance benchmark helpers", () => {
  it("uses the nearest-rank percentile definition", () => {
    const values = [9, 1, 7, 3, 5];
    expect(percentile(values, 0)).toBe(1);
    expect(percentile(values, 0.5)).toBe(5);
    expect(percentile(values, 0.95)).toBe(9);
    expect(percentile(values, 1)).toBe(9);
  });

  it("summarizes a distribution without mutating the source", () => {
    const values = [4, 1, 3, 2];
    expect(summarizeDistribution(values)).toEqual({
      mean: 2.5,
      min: 1,
      p50: 2,
      p95: 4,
      max: 4
    });
    expect(values).toEqual([4, 1, 3, 2]);
  });

  it("captures latency, CPU, peak memory, and retained memory", async () => {
    const result = await runPerformanceBenchmark({
      name: "allocation",
      iterations: 2,
      warmupIterations: 0,
      operation: () => new Uint8Array(1_024),
      release: () => undefined
    });

    expect(result.name).toBe("allocation");
    expect(result.samples).toHaveLength(2);
    expect(result.latencyMs.min).toBeGreaterThanOrEqual(0);
    expect(result.cpuTotalMs.min).toBeGreaterThanOrEqual(0);
    expect(result.peakMemoryDeltaMiB.rss.min).toBeGreaterThanOrEqual(0);
    expect(result.peakMemoryDeltaMiB.arrayBuffers.min).toBeGreaterThanOrEqual(0);
    expect(result.peakMemoryMiB.rss.min).toBeGreaterThan(0);
    expect(result.peakMemoryMiB.heapUsed.min).toBeGreaterThan(0);
  });
});
