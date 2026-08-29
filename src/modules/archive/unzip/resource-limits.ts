import { EntrySizeMismatchError, ZipResourceLimitError } from "@archive/core/errors";

/** Resource limits applied while extracting a ZIP archive. */
export interface ZipResourceLimits {
  /** Maximum number of compressed input bytes accepted from the caller. */
  maxInputSize?: number;
  /** Maximum number of entries, including directory entries. */
  maxEntries?: number;
  /** Maximum decompressed size of one file entry. */
  maxEntryUncompressedSize?: number;
  /** Maximum combined decompressed size of all consumed file entries. */
  maxTotalUncompressedSize?: number;
  /** Maximum declared decompressed-to-compressed size ratio for one entry. */
  maxCompressionRatio?: number;
}

interface ResolvedZipResourceLimits {
  maxInputSize: number;
  maxEntries: number;
  maxEntryUncompressedSize: number;
  maxTotalUncompressedSize: number;
  maxCompressionRatio: number;
}

export interface ZipEntryResourceDescriptor {
  path: string;
  compressedSize?: number;
  uncompressedSize?: number;
  directory?: boolean;
}

function resolveCountLimit(value: number | undefined, name: string): number {
  if (value === undefined || value === Number.POSITIVE_INFINITY) {
    return Number.POSITIVE_INFINITY;
  }
  if (!Number.isSafeInteger(value) || value <= 0) {
    throw new RangeError(`${name} must be a positive safe integer or Infinity`);
  }
  return value;
}

function resolveRatioLimit(value: number | undefined): number {
  if (value === undefined || value === Number.POSITIVE_INFINITY) {
    return Number.POSITIVE_INFINITY;
  }
  if (!Number.isFinite(value) || value <= 0) {
    throw new RangeError("maxCompressionRatio must be a positive number or Infinity");
  }
  return value;
}

function validateSize(value: number | undefined, label: string): void {
  if (value === undefined) {
    return;
  }
  if (!Number.isSafeInteger(value) || value < 0) {
    throw new ZipResourceLimitError("invalid-size", label, Number.MAX_SAFE_INTEGER, value);
  }
}

/**
 * Tracks one archive-wide extraction budget.
 *
 * Declared sizes are checked before decompression, while actual output is
 * charged chunk by chunk. Keeping both checks is essential: the former avoids
 * predictable large allocations and the latter stops archives whose metadata
 * deliberately understates the inflated size.
 */
export class ZipResourceTracker {
  private readonly limits: ResolvedZipResourceLimits;
  private entries = 0;
  private totalUncompressedSize = 0;

  constructor(limits: ZipResourceLimits) {
    this.limits = {
      maxInputSize: resolveCountLimit(limits.maxInputSize, "maxInputSize"),
      maxEntries: resolveCountLimit(limits.maxEntries, "maxEntries"),
      maxEntryUncompressedSize: resolveCountLimit(
        limits.maxEntryUncompressedSize,
        "maxEntryUncompressedSize"
      ),
      maxTotalUncompressedSize: resolveCountLimit(
        limits.maxTotalUncompressedSize,
        "maxTotalUncompressedSize"
      ),
      maxCompressionRatio: resolveRatioLimit(limits.maxCompressionRatio)
    };
  }

  assertInputSize(bytes: number): void {
    if (bytes > this.limits.maxInputSize) {
      throw new ZipResourceLimitError(
        "input-size",
        "archive input",
        this.limits.maxInputSize,
        bytes
      );
    }
  }

  beginEntry(descriptor: ZipEntryResourceDescriptor): ZipEntryResourceBudget {
    validateSize(descriptor.compressedSize, `${descriptor.path} compressed size`);
    validateSize(descriptor.uncompressedSize, `${descriptor.path} uncompressed size`);

    this.entries += 1;
    if (this.entries > this.limits.maxEntries) {
      throw new ZipResourceLimitError(
        "entries",
        descriptor.path,
        this.limits.maxEntries,
        this.entries
      );
    }

    if (!descriptor.directory && descriptor.uncompressedSize !== undefined) {
      if (descriptor.uncompressedSize > this.limits.maxEntryUncompressedSize) {
        throw new ZipResourceLimitError(
          "entry-size",
          descriptor.path,
          this.limits.maxEntryUncompressedSize,
          descriptor.uncompressedSize
        );
      }
      if (
        this.totalUncompressedSize + descriptor.uncompressedSize >
        this.limits.maxTotalUncompressedSize
      ) {
        throw new ZipResourceLimitError(
          "total-size",
          descriptor.path,
          this.limits.maxTotalUncompressedSize,
          this.totalUncompressedSize + descriptor.uncompressedSize
        );
      }

      const compressedSize = descriptor.compressedSize;
      if (compressedSize !== undefined) {
        const ratio =
          compressedSize === 0
            ? descriptor.uncompressedSize === 0
              ? 1
              : Number.POSITIVE_INFINITY
            : descriptor.uncompressedSize / compressedSize;
        if (ratio > this.limits.maxCompressionRatio) {
          throw new ZipResourceLimitError(
            "compression-ratio",
            descriptor.path,
            this.limits.maxCompressionRatio,
            ratio
          );
        }
      }
    }

    return new ZipEntryResourceBudget(this, descriptor);
  }

  charge(path: string, bytes: number): void {
    this.totalUncompressedSize += bytes;
    if (this.totalUncompressedSize > this.limits.maxTotalUncompressedSize) {
      throw new ZipResourceLimitError(
        "total-size",
        path,
        this.limits.maxTotalUncompressedSize,
        this.totalUncompressedSize
      );
    }
  }

  entryLimit(): number {
    return this.limits.maxEntryUncompressedSize;
  }

  compressionRatioLimit(): number {
    return this.limits.maxCompressionRatio;
  }
}

/** Per-entry view of an archive-wide {@link ZipResourceTracker}. */
export class ZipEntryResourceBudget {
  private actualSize = 0;
  private actualCompressedSize = 0;

  constructor(
    private readonly tracker: ZipResourceTracker,
    private readonly descriptor: ZipEntryResourceDescriptor
  ) {}

  chargeCompressed(bytes: number): void {
    if (!Number.isSafeInteger(bytes) || bytes < 0) {
      throw new RangeError("ZIP compressed-byte charges must be non-negative safe integers");
    }
    this.actualCompressedSize += bytes;
  }

  charge(bytes: number): void {
    if (!Number.isSafeInteger(bytes) || bytes < 0) {
      throw new RangeError("ZIP resource charges must be non-negative safe integers");
    }
    if (bytes === 0 || this.descriptor.directory) {
      return;
    }

    this.actualSize += bytes;
    if (this.actualSize > this.tracker.entryLimit()) {
      throw new ZipResourceLimitError(
        "entry-size",
        this.descriptor.path,
        this.tracker.entryLimit(),
        this.actualSize
      );
    }
    if (
      this.descriptor.uncompressedSize !== undefined &&
      this.actualSize > this.descriptor.uncompressedSize
    ) {
      throw new EntrySizeMismatchError(
        this.descriptor.path,
        this.descriptor.uncompressedSize,
        this.actualSize,
        "too-many-bytes"
      );
    }
    if (
      this.descriptor.compressedSize === undefined &&
      this.actualCompressedSize > 0 &&
      this.actualSize / this.actualCompressedSize > this.tracker.compressionRatioLimit()
    ) {
      throw new ZipResourceLimitError(
        "compression-ratio",
        this.descriptor.path,
        this.tracker.compressionRatioLimit(),
        this.actualSize / this.actualCompressedSize
      );
    }
    this.tracker.charge(this.descriptor.path, bytes);
  }

  finish(
    expectedSize = this.descriptor.uncompressedSize,
    compressedSize = this.descriptor.compressedSize
  ): void {
    if (expectedSize !== undefined && this.actualSize < expectedSize) {
      throw new EntrySizeMismatchError(
        this.descriptor.path,
        expectedSize,
        this.actualSize,
        "too-few-bytes"
      );
    }
    if (compressedSize !== undefined) {
      const ratio =
        compressedSize === 0
          ? this.actualSize === 0
            ? 1
            : Number.POSITIVE_INFINITY
          : this.actualSize / compressedSize;
      if (ratio > this.tracker.compressionRatioLimit()) {
        throw new ZipResourceLimitError(
          "compression-ratio",
          this.descriptor.path,
          this.tracker.compressionRatioLimit(),
          ratio
        );
      }
    }
  }
}
