import { ExcelCellBudget, resolveExcelReadResourceLimits } from "@excel/utils/read-resource-limits";
import { describe, expect, it } from "vitest";

describe("Excel read resource limits", () => {
  it("rejects item limits that could disable enforcement accidentally", () => {
    expect(() => resolveExcelReadResourceLimits({ maxCells: 0 })).toThrow(RangeError);
    expect(() => resolveExcelReadResourceLimits({ maxSharedStrings: Number.NaN })).toThrow(
      RangeError
    );
  });

  it("accepts an explicit infinite cell budget", () => {
    const budget = new ExcelCellBudget(Number.POSITIVE_INFINITY);
    expect(() => budget.consume()).not.toThrow();
  });
});
