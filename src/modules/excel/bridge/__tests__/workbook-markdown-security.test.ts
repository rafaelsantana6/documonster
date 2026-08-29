import { writeMarkdown } from "@excel/bridge/markdown-bridge";
import { Cell, Workbook } from "@excel/index";
import { describe, expect, it } from "vitest";

describe("Excel Markdown export security", () => {
  it("neutralizes HTML from workbook cells by default", () => {
    const workbook = Workbook.create();
    const worksheet = Workbook.addWorksheet(workbook, "Untrusted");
    Cell.setValue(worksheet, "A1", "Header");
    Cell.setValue(worksheet, "A2", '<img src=x onerror="alert(1)">&');

    const markdown = writeMarkdown(workbook);

    expect(markdown).toContain('&lt;img src=x onerror="alert(1)"&gt;&amp;');
    expect(markdown).not.toContain("<img");
  });

  it("supports an explicit raw-HTML compatibility opt-out", () => {
    const workbook = Workbook.create();
    const worksheet = Workbook.addWorksheet(workbook, "Trusted");
    Cell.setValue(worksheet, "A1", "Header");
    Cell.setValue(worksheet, "A2", "<strong>trusted</strong>");

    expect(writeMarkdown(workbook, { escapeHtml: false })).toContain("<strong>trusted</strong>");
  });
});
