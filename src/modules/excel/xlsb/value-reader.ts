import { XlsbParseError } from "@excel/errors";
import type { CellValue, WorksheetState } from "@excel/types";
import {
  findPart,
  normalizeInput,
  openPackageParts,
  parseRelationships,
  releasePart,
  resolveRelationshipTarget
} from "@excel/xlsb/package";
import { parseSharedStrings } from "@excel/xlsb/shared-strings";
import { parseStyles } from "@excel/xlsb/styles";
import { parseWorkbookPart } from "@excel/xlsb/workbook-part";
import { iterateWorksheetValueRows } from "@excel/xlsb/worksheet-part";

/** Options for the allocation-light XLSB value-row reader. */
export interface XlsbValueReadOptions {
  /** Interpret string input as base64-encoded XLSB bytes. */
  base64?: boolean;
  /** Maximum worksheet rows to inspect. Defaults to no limit. */
  maxRows?: number;
  /** Maximum worksheet columns to inspect. Defaults to no limit. */
  maxCols?: number;
}

/** One non-empty XLSB row projected directly to values. */
export interface XlsbValueRow {
  /** Workbook sheet id. */
  sheetId: number;
  /** Worksheet name. */
  sheetName: string;
  /** Worksheet visibility state. */
  sheetState: WorksheetState;
  /** One-based row number. */
  rowNumber: number;
  /** Zero-based sparse values, matching `Row.getValues`. Formula cells contain cached results. */
  values: CellValue[];
}

/**
 * Read XLSB rows without constructing a mutable workbook object graph.
 *
 * The ZIP container and each worksheet part are processed independently; only shared strings,
 * styles, package metadata, and the current worksheet bytes remain live. This is intended for
 * transforms, imports, validation, and CSV export. Use `Workbook.read` when cells must be edited.
 */
export async function* readXlsbValueRows(
  input: Uint8Array | ArrayBuffer | ArrayBufferView | string,
  options: XlsbValueReadOptions = {}
): AsyncGenerator<XlsbValueRow> {
  const bytes = normalizeInput(input, options);
  let parts;
  try {
    parts = openPackageParts(bytes);
  } catch (cause) {
    throw new XlsbParseError("XLSB package", "the input is not a valid ZIP package", { cause });
  }

  const workbookPart = await findPart(parts, "xl/workbook.bin");
  if (!workbookPart) {
    throw new XlsbParseError("XLSB package", "missing required part xl/workbook.bin");
  }
  const relationships = parseRelationships(
    (await findPart(parts, "xl/_rels/workbook.bin.rels"))?.data
  );
  const relationshipById = new Map(relationships.map(relation => [relation.id, relation]));
  const workbook = parseWorkbookPart(workbookPart.data);
  const stylesRelation = relationships.find(relation => relation.type.endsWith("/styles"));
  const sharedStringsRelation = relationships.find(relation =>
    relation.type.endsWith("/sharedStrings")
  );
  const stylesPath = stylesRelation
    ? resolveRelationshipTarget("xl/workbook.bin", stylesRelation.target)
    : "xl/styles.bin";
  const sharedStringsPath = sharedStringsRelation
    ? resolveRelationshipTarget("xl/workbook.bin", sharedStringsRelation.target)
    : "xl/sharedStrings.bin";
  const stylesPart = await findPart(parts, stylesPath);
  const styles = parseStyles(stylesPart?.data);
  const sharedStringsPart = await findPart(parts, sharedStringsPath);
  const sharedStrings = sharedStringsPart
    ? parseSharedStrings(sharedStringsPart.data, styles.fonts).values
    : [];

  releasePart(parts, workbookPart.path);
  releasePart(parts, "xl/_rels/workbook.bin.rels");
  releasePart(parts, stylesPart?.path ?? stylesPath);
  releasePart(parts, sharedStringsPart?.path ?? sharedStringsPath);

  for (const descriptor of workbook.sheets) {
    const relationship = relationshipById.get(descriptor.relationId);
    if (!relationship?.type.endsWith("/worksheet")) {
      continue;
    }
    const path = resolveRelationshipTarget("xl/workbook.bin", relationship.target);
    const worksheetPart = await findPart(parts, path);
    if (!worksheetPart) {
      throw new XlsbParseError("XLSB package", `missing worksheet part ${path}`);
    }
    for (const row of iterateWorksheetValueRows(
      worksheetPart.data,
      sharedStrings,
      styles,
      workbook.date1904,
      options
    )) {
      yield {
        sheetId: descriptor.sheetId,
        sheetName: descriptor.name,
        sheetState: descriptor.state as WorksheetState,
        rowNumber: row.number,
        values: row.values
      };
    }
    releasePart(parts, worksheetPart.path);
  }
}
