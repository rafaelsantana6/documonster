import type { ZipResourceLimits } from "@archive/unzip/resource-limits";
import { MaxItemsExceededError } from "@excel/errors";

/** Resource limits shared by XLSX and XLSB readers. */
export interface ExcelReadResourceLimits extends ZipResourceLimits {
  /** Maximum number of cells materialized across all worksheets. */
  maxCells?: number;
  /** Maximum number of entries materialized from the shared-string table. */
  maxSharedStrings?: number;
}

/** Secure defaults for untrusted workbook packages. */
export const DEFAULT_EXCEL_READ_RESOURCE_LIMITS: Readonly<Required<ExcelReadResourceLimits>> =
  Object.freeze({
    maxInputSize: 256 * 1024 * 1024,
    maxEntries: 10_000,
    maxEntryUncompressedSize: 256 * 1024 * 1024,
    maxTotalUncompressedSize: 512 * 1024 * 1024,
    maxCompressionRatio: 1_000,
    maxCells: 1_000_000,
    maxSharedStrings: 1_000_000
  });

/** Merge caller overrides onto the secure workbook defaults. */
export function resolveExcelReadResourceLimits(
  overrides?: ExcelReadResourceLimits
): Required<ExcelReadResourceLimits> {
  const limits = {
    ...DEFAULT_EXCEL_READ_RESOURCE_LIMITS,
    ...overrides
  };
  for (const [name, value] of [
    ["maxCells", limits.maxCells],
    ["maxSharedStrings", limits.maxSharedStrings]
  ] as const) {
    if (value !== Number.POSITIVE_INFINITY && (!Number.isSafeInteger(value) || value <= 0)) {
      throw new RangeError(`${name} must be a positive safe integer or Infinity`);
    }
  }
  return limits;
}

/** Archive-wide cell allocation budget shared by all parsed worksheets. */
export class ExcelCellBudget {
  private count = 0;

  constructor(private readonly maxCells: number) {
    if (
      maxCells !== Number.POSITIVE_INFINITY &&
      (!Number.isSafeInteger(maxCells) || maxCells <= 0)
    ) {
      throw new RangeError("maxCells must be a positive safe integer or Infinity");
    }
  }

  consume(): void {
    this.count += 1;
    if (this.count > this.maxCells) {
      throw new MaxItemsExceededError("cell", this.maxCells);
    }
  }
}
