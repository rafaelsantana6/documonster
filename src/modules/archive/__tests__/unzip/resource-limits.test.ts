import { EntrySizeMismatchError, ZipResourceLimitError } from "@archive/core/errors";
import { ZipResourceTracker } from "@archive/unzip/resource-limits";
import type { ZipEntry } from "@archive/unzip/stream";
import { Parse } from "@archive/unzip/stream";
import { ZipParser } from "@archive/unzip/zip-parser";
import { createZipSync } from "@archive/zip/zip-bytes";
import { describe, expect, it } from "vitest";

import { createDataDescriptorZip } from "./test-helpers";

const encode = (value: string): Uint8Array => new TextEncoder().encode(value);

describe("ZIP resource limits (CVE-2026-78206 resource-exhaustion class)", () => {
  it("rejects an oversized central-directory entry count before extraction", () => {
    const bytes = createZipSync([
      { name: "one.txt", data: encode("1") },
      { name: "two.txt", data: encode("2") }
    ]);

    expect(() => new ZipParser(bytes, { resourceLimits: { maxEntries: 1 } })).toThrowError(
      ZipResourceLimitError
    );
  });

  it("rejects a declared compression ratio over the configured limit", async () => {
    const bytes = createZipSync([
      { name: "repeated.txt", data: encode("A".repeat(20_000)), level: 9 }
    ]);
    const parser = new ZipParser(bytes, { resourceLimits: { maxCompressionRatio: 2 } });

    await expect(parser.extractAll()).rejects.toMatchObject({
      name: "ZipResourceLimitError",
      kind: "compression-ratio",
      path: "repeated.txt"
    });
  });

  it("enforces the combined decompressed-size budget across entries", async () => {
    const bytes = createZipSync([
      { name: "one.txt", data: encode("123456") },
      { name: "two.txt", data: encode("abcdef") }
    ]);
    const parser = new ZipParser(bytes, {
      resourceLimits: { maxTotalUncompressedSize: 10 }
    });

    await expect(parser.extractAll()).rejects.toMatchObject({
      name: "ZipResourceLimitError",
      kind: "total-size",
      path: "two.txt"
    });
  });

  it("aborts when actual output exceeds metadata instead of trusting it", () => {
    const tracker = new ZipResourceTracker({
      maxEntryUncompressedSize: 1024,
      maxTotalUncompressedSize: 2048
    });
    const budget = tracker.beginEntry({
      path: "lying.bin",
      compressedSize: 10,
      uncompressedSize: 4
    });

    expect(() => budget.charge(5)).toThrowError(EntrySizeMismatchError);
  });

  it("returns a null-prototype record from synchronous bulk extraction", () => {
    const bytes = createZipSync([{ name: "__proto__", data: encode("safe") }]);
    const files = new ZipParser(bytes).extractAllSync();

    expect(Object.getPrototypeOf(files)).toBeNull();
    expect(new TextDecoder().decode(Reflect.get(files, "__proto__"))).toBe("safe");
    expect(({} as { polluted?: unknown }).polluted).toBeUndefined();
  });

  it("rejects oversized streamed input", async () => {
    const bytes = createZipSync([{ name: "safe.txt", data: encode("safe") }]);
    const parser = new Parse({ resourceLimits: { maxInputSize: bytes.length - 1 } });

    parser.on("entry", (entry: ZipEntry) => entry.autodrain());
    parser.end(bytes);

    await expect(parser.promise()).rejects.toMatchObject({
      name: "ZipResourceLimitError",
      kind: "input-size"
    });
  });

  it("aborts streamed decompression when actual output exceeds the entry budget", async () => {
    const bytes = createZipSync([
      { name: "repeated.txt", data: encode("A".repeat(20_000)), level: 9 }
    ]);
    const parser = new Parse({
      resourceLimits: {
        maxCompressionRatio: Number.POSITIVE_INFINITY,
        maxEntryUncompressedSize: 1024
      }
    });

    parser.on("entry", (entry: ZipEntry) => {
      void entry.buffer().catch(() => undefined);
    });
    parser.end(bytes);

    await expect(parser.promise()).rejects.toMatchObject({
      name: "ZipResourceLimitError",
      kind: "entry-size",
      path: "repeated.txt"
    });
  });

  it("enforces the compression ratio when a data descriptor hides local sizes", async () => {
    const bytes = await createDataDescriptorZip([
      { name: "repeated.txt", data: encode("A".repeat(20_000)) }
    ]);
    const parser = new Parse({ resourceLimits: { maxCompressionRatio: 2 } });

    parser.on("entry", (entry: ZipEntry) => {
      void entry.buffer().catch(() => undefined);
    });
    parser.end(bytes);

    await expect(parser.promise()).rejects.toMatchObject({
      name: "ZipResourceLimitError",
      kind: "compression-ratio",
      path: "repeated.txt"
    });
  });
});
