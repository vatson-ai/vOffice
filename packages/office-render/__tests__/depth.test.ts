import { describe, expect, it } from "vitest";

import { exportPdf, parsePages, PdfExportUnavailableError, pageRangeFilter, pdfConvertArg, previewFile } from "../src";
import { formatNumber } from "../src/preview/numfmt";
import { buildXlsx, toBytes } from "./fixtures";

describe("formatNumber (level 1.5 sheet values)", () => {
  it.each([
    [1234.5, "General", "1234.5"],
    [42000, '"$"#,##0.00', "$42,000.00"],
    [-6000, '"$"#,##0.00;("$"#,##0.00)', "($6,000.00)"],
    [-6000, "#,##0", "-6,000"],
    [0.314, "0.0%", "31.4%"],
    [45500, '#,##0.0,"k"', "45.5k"],
    [2_500_000, '#,##0.0,,"M"', "2.5M"],
    [1234, '[$€-x-euro2] #,##0', "€ 1,234"],
    [12, '#,##0_);[Red](#,##0)', "12"],
    [46000, "yyyy-mm-dd", "2025-12-09"],
    [0, '#,##0;-#,##0;"-"', "-"],
  ])("%s in %s is %s", (value, fmt, out) => {
    expect(formatNumber(value, fmt)).toBe(out);
  });
});

describe("PDF export options", () => {
  it("limits the work of selecting pages to the actual range", () => {
    expect(parsePages("1-99999999999999999999", 9, 6)).toEqual([1, 2, 3, 4, 5, 6]);
    expect(parsePages("100000-99999999999999999999,9", 9, 6)).toEqual([9]);
  });

  it("turns a page list into LibreOffice's PageRange", () => {
    expect(pageRangeFilter("1-3, 5")).toBe("1-3;5");
    expect(pageRangeFilter("4-2")).toBe("2-4");
    expect(pageRangeFilter("x, 0")).toBeNull();
    expect(pageRangeFilter(undefined)).toBeNull();
  });

  it("writes PDF/A and the page range as JSON filter options", () => {
    expect(pdfConvertArg("docx", {})).toBe("pdf:writer_pdf_Export");
    const arg = pdfConvertArg("pptx", { pdfA: true, pages: "2-3" });
    expect(arg.startsWith("pdf:impress_pdf_Export:")).toBe(true);
    expect(JSON.parse(arg.slice("pdf:impress_pdf_Export:".length))).toEqual({ SelectPdfVersion: { type: "long", value: "2" }, PageRange: { type: "string", value: "2-3" } });
  });

  it("says a workbook needs LibreOffice when none may be used", async () => {
    const bytes = await toBytes(await buildXlsx([{ name: "A", cells: [{ ref: "A1", value: 1 }] }]));
    await expect(exportPdf(bytes, { host: false })).rejects.toBeInstanceOf(PdfExportUnavailableError);
    await expect(exportPdf(bytes, { host: false })).rejects.toThrow(/An Excel workbook needs LibreOffice/);
  });
});

describe("level 1.5 sheet images", () => {
  it("draws each sheet without LibreOffice and reports the time per page", async () => {
    const bytes = await toBytes(
      await buildXlsx([
        { name: "Plan", cells: [{ ref: "A1", value: "Rent" }, { ref: "B1", value: 250000, style: 1 }] },
        { name: "Notes", cells: [{ ref: "A1", value: "Draft" }] },
      ]),
    );
    const p = await previewFile(bytes, { images: true });
    expect(p.level).toBe(1.5);
    expect(p.images.map((i) => i.page)).toEqual([1, 2]);
    expect(p.images[0]!.png.subarray(1, 4)).toEqual(new TextEncoder().encode("PNG"));
    expect(p.timings.drawPerPage).toBeGreaterThanOrEqual(0);
    expect(p.levelNote).toMatch(/sheets drawn from the file's cells/);
    expect((await previewFile(bytes, { images: true, draw: false })).level).toBe(1);
  });
});
