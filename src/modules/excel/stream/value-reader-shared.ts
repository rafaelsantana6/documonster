import type { RowData } from "@excel/core/row";
import { rowGetValues } from "@excel/core/row";
import type { WorkbookReaderOptions } from "@excel/stream/workbook-reader.browser";
import type { CellValue, WorksheetState } from "@excel/types";

/** Options for the format-neutral, allocation-light row projection. */
export interface WorkbookValueReadOptions extends Omit<WorkbookReaderOptions, "blankCells"> {
  /** Explicit package format. Byte inputs are detected automatically; stream inputs default to XLSX. */
  format?: "xlsx" | "xlsb";
  /** Maximum one-based row number to emit from each worksheet. */
  maxRows?: number;
  /** Maximum number of values to expose from each row. */
  maxCols?: number;
}

/** A non-empty workbook row projected to cached values. */
export interface WorkbookValueRow {
  sheetId: number | string;
  sheetName: string;
  sheetState: WorksheetState;
  rowNumber: number;
  /** Zero-based sparse values. Formula cells contain their cached result. */
  values: CellValue[];
}

interface StreamingWorksheet extends AsyncIterable<RowData> {
  id?: number | string;
  name?: string;
  state?: WorksheetState;
}

type StreamingWorkbookReader = AsyncIterable<StreamingWorksheet>;

/** Project an XLSX WorkbookReader to the common cached-value row shape. */
export async function* projectXlsxValueRows(
  reader: StreamingWorkbookReader,
  options: WorkbookValueReadOptions
): AsyncGenerator<WorkbookValueRow> {
  for await (const worksheet of reader) {
    for await (const row of worksheet) {
      if (options.maxRows !== undefined && row.number > options.maxRows) {
        break;
      }
      const sourceValues = rowGetValues(row);
      const limit =
        options.maxCols === undefined
          ? sourceValues.length
          : Math.min(sourceValues.length, options.maxCols);
      const values: CellValue[] = [];
      let hasValues = false;
      for (let index = 0; index < limit; index++) {
        if (!(index in sourceValues)) {
          continue;
        }
        values[index] = cachedValue(sourceValues[index]);
        hasValues = true;
      }
      if (!hasValues) {
        continue;
      }
      yield {
        sheetId: worksheet.id ?? worksheet.name ?? "",
        sheetName: worksheet.name ?? String(worksheet.id ?? ""),
        sheetState: worksheet.state ?? "visible",
        rowNumber: row.number,
        values
      };
    }
  }
}

function cachedValue(value: CellValue | undefined): CellValue {
  if (value && typeof value === "object" && !Array.isArray(value)) {
    const formula = value as { formula?: unknown; sharedFormula?: unknown; result?: CellValue };
    if (formula.formula !== undefined || formula.sharedFormula !== undefined) {
      return formula.result ?? null;
    }
  }
  return value ?? null;
}
