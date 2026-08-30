import { ZipParser } from "@archive/unzip/zip-parser";
import {
  projectXlsxValueRows,
  type WorkbookValueReadOptions,
  type WorkbookValueRow
} from "@excel/stream/value-reader-shared";
import type { WorkbookReaderInput } from "@excel/stream/workbook-reader.browser";
import { WorkbookReader } from "@excel/stream/workbook-reader.browser";
import { readXlsbValueRows } from "@excel/xlsb/value-reader";
import { concatUint8Arrays } from "@utils/binary";

/**
 * Iterate non-empty XLSX or XLSB rows as cached values without creating a mutable workbook.
 * Byte inputs are format-detected; stream inputs default to XLSX unless `format` is specified.
 */
export async function* readRows(
  input: WorkbookReaderInput,
  options: WorkbookValueReadOptions = {}
): AsyncGenerator<WorkbookValueRow> {
  const format = options.format ?? detectByteFormat(input) ?? "xlsx";
  if (format === "xlsb") {
    const bytes = await collectInput(input);
    yield* readXlsbValueRows(bytes, options);
    return;
  }
  const { format: _format, maxRows: _maxRows, maxCols: _maxCols, ...readerOptions } = options;
  yield* projectXlsxValueRows(
    new WorkbookReader(input, {
      ...readerOptions,
      styles: readerOptions.styles ?? "cache",
      blankCells: "skip"
    }),
    options
  );
}

function detectByteFormat(input: WorkbookReaderInput): "xlsx" | "xlsb" | undefined {
  const bytes = input instanceof ArrayBuffer ? new Uint8Array(input) : input;
  if (!(bytes instanceof Uint8Array)) {
    return undefined;
  }
  try {
    return new ZipParser(bytes).hasEntry("xl/workbook.bin") ? "xlsb" : "xlsx";
  } catch {
    return undefined;
  }
}

async function collectInput(input: WorkbookReaderInput): Promise<Uint8Array> {
  if (input instanceof Uint8Array) {
    return input;
  }
  if (input instanceof ArrayBuffer) {
    return new Uint8Array(input);
  }
  if (typeof (input as ReadableStream<Uint8Array>).getReader === "function") {
    const reader = (input as ReadableStream<Uint8Array>).getReader();
    const chunks: Uint8Array[] = [];
    let length = 0;
    while (true) {
      const result = await reader.read();
      if (result.done) {
        break;
      }
      chunks.push(result.value);
      length += result.value.length;
    }
    return concatUint8Arrays(chunks, length);
  }
  const chunks: Uint8Array[] = [];
  let length = 0;
  for await (const chunk of input as AsyncIterable<Uint8Array>) {
    chunks.push(chunk);
    length += chunk.length;
  }
  return concatUint8Arrays(chunks, length);
}

export type { WorkbookValueReadOptions, WorkbookValueRow } from "@excel/stream/value-reader-shared";
