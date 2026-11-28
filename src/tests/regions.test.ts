/**
 * src/tests/regions.test.ts
 *
 * Stage 3 — Style Fingerprinting & Visual-Region Detection test suite.
 * Verifies all 4 workbook fixtures against their manifests plus synthetic
 * edge cases: 4-direction adjacency (no diagonal merge), equivalent styles with
 * different styleIds, isolated cells, blank styled cells, and CF separation.
 */

import fs from "node:fs";
import path from "node:path";
import { describe, it, expect } from "vitest";
import ExcelJS from "exceljs";
import { loadWorkbookFromArrayBuffer } from "../workbook/loadWorkbook";
import { detectWorkbookRegions } from "../analysis/detectRegions";
import { fingerprintCellStyle } from "../analysis/styleFingerprint";
import type { CellStyleInfo } from "../workbook/workbookTypes";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");

function readWorkbookBuffer(fileName: string): ArrayBuffer {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, fileName));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

describe("Stage 3 — Style Fingerprinting & Visual-Region Detection", () => {
  it("detects expected regions in status-board.xlsx and keeps legend cells spatially separate", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const analysis = detectWorkbookRegions(wb);

    const eng = analysis.worksheets.find((w) => w.worksheet === "Engineering Tasks")!;
    const d4 = eng.staticRegions.find((r) => r.range === "D4:D63");
    const d64 = eng.staticRegions.find((r) => r.range === "D64:D143");
    const d144 = eng.staticRegions.find((r) => r.range === "D144:D223");
    const f40 = eng.staticRegions.find((r) => r.range === "F40:F42");
    const h2 = eng.staticRegions.find((r) => r.range === "H2");

    expect(d4).toMatchObject({ cellCount: 60, fillColor: "#FCA5A5", fontBold: true, conditionalFormatting: false });
    expect(d64).toMatchObject({ cellCount: 80, fillColor: "#FDE047", fontBold: true });
    expect(d144).toMatchObject({ cellCount: 80, fillColor: "#86EFAC", fontBold: true });
    expect(f40).toMatchObject({ cellCount: 3, fillColor: "#FED7AA", isIsolated: true });

    // H2 legend cell has same styleFingerprint as D4:D63, but is a separate spatial region!
    expect(h2).toBeDefined();
    expect(h2!.regionId).not.toBe(d4!.regionId);
    expect(h2!.styleFingerprint).toBe(d4!.styleFingerprint);

    const ops = analysis.worksheets.find((w) => w.worksheet === "Operations & QA")!;
    expect(ops.staticRegions.find((r) => r.range === "D4:D28")).toMatchObject({
      cellCount: 25,
      fillColor: "#FCA5A5",
    });
    expect(ops.staticRegions.find((r) => r.range === "D29:D103")).toMatchObject({
      cellCount: 75,
      fillColor: "#86EFAC",
    });

    console.log("[Stage3 Output — status-board.xlsx]", {
      totalStyleGroups: analysis.totalStyleGroups,
      totalStaticRegions: analysis.totalStaticRegions,
      engRegions: eng.allRegions.map((r) => `${r.regionId}:${r.range}(${r.cellCount})`),
      opsRegions: ops.allRegions.map((r) => `${r.regionId}:${r.range}(${r.cellCount})`),
      durationMs: analysis.analysisDurationMs,
    });
  });

  it("separates conditional-formatting regions from static styles in financial-heatmap.xlsx", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const analysis = detectWorkbookRegions(wb);
    const qv = analysis.worksheets.find((w) => w.worksheet === "Quarterly Variance")!;

    const cellIsRed = qv.conditionalRegions.find(
      (r) => r.sourceType === "conditional_cellIs" && r.range === "D4:D13"
    );
    const cellIsGreen = qv.conditionalRegions.find(
      (r) => r.sourceType === "conditional_cellIs" && r.range === "D24:D33"
    );
    const colorScale = qv.conditionalRegions.find(
      (r) => r.sourceType === "conditional_colorScale" && r.range === "E4:E33"
    );
    const unsupported = qv.conditionalRegions.find(
      (r) => r.sourceType === "conditional_unsupported" && r.range === "F4:F33"
    );

    expect(cellIsRed).toMatchObject({ cellCount: 10, fillColor: "#FCA5A5", conditionalFormatting: true, support: "SUPPORTED" });
    expect(cellIsGreen).toMatchObject({ cellCount: 10, fillColor: "#86EFAC", conditionalFormatting: true, support: "SUPPORTED" });
    expect(colorScale).toMatchObject({ cellCount: 30, conditionalFormatting: true, support: "SUPPORTED" });
    expect(unsupported).toMatchObject({ conditionalFormatting: true, support: "UNSUPPORTED" });

    // Color scale is 1 conditional region, NOT 30 separate static regions
    expect(qv.conditionalRegions).toHaveLength(4);

    console.log("[Stage3 Output — financial-heatmap.xlsx]", {
      staticRegions: qv.staticRegions.map((r) => `${r.regionId}:${r.range}(${r.cellCount})`),
      conditionalRegions: qv.conditionalRegions.map((r) => `${r.regionId}:${r.sourceType}:${r.range}(${r.cellCount})[${r.support}]`),
      durationMs: analysis.analysisDurationMs,
    });
  });

  it("detects visual groups and isolated cells in ambiguous-formatting.xlsx with zero semantic labels", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("ambiguous-formatting.xlsx"),
      "ambiguous-formatting.xlsx"
    );
    const analysis = detectWorkbookRegions(wb);
    const sheet = analysis.worksheets[0];

    expect(sheet.staticRegions.find((r) => r.range === "C4:C7")).toMatchObject({ cellCount: 4, fillColor: "#FCA5A5" });
    expect(sheet.staticRegions.find((r) => r.range === "C8:C11")).toMatchObject({ cellCount: 4, fillColor: "#FDE047" });
    expect(sheet.staticRegions.find((r) => r.range === "C12:C15")).toMatchObject({ cellCount: 4, fillColor: "#86EFAC" });
    expect(sheet.staticRegions.find((r) => r.range === "B4:B9")).toMatchObject({ cellCount: 6, fontColor: "#1D4ED8", fontBold: true });

    const d12 = sheet.staticRegions.find((r) => r.range === "D12");
    const e16 = sheet.staticRegions.find((r) => r.range === "E16");
    expect(d12).toMatchObject({ cellCount: 1, fillColor: "#E9D5FF", isIsolated: true });
    expect(e16).toMatchObject({ cellCount: 1, fillColor: "#E9D5FF", isIsolated: true });
    expect(d12!.styleFingerprint).toBe(e16!.styleFingerprint);

    console.log("[Stage3 Output — ambiguous-formatting.xlsx]", {
      regions: sheet.allRegions.map((r) => `${r.regionId}:${r.range}(${r.cellCount}, fill=${r.fillColor}, font=${r.fontColor})`),
      durationMs: analysis.analysisDurationMs,
    });
  });

  it("groups resolved theme colors in theme-colors.xlsx and keeps unresolved colors explicit", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("theme-colors.xlsx"),
      "theme-colors.xlsx"
    );
    const analysis = detectWorkbookRegions(wb);
    const sheet = analysis.worksheets[0];

    expect(sheet.staticRegions.find((r) => r.range === "B2")?.fillColor).toBe("#4F81BD");
    expect(sheet.staticRegions.find((r) => r.range === "B3")?.fillColor).toBe("#95B3D7");
    expect(sheet.staticRegions.find((r) => r.range === "B7")?.fillColor).toBe("#DC2626");

    // Unresolved color test via fingerprintCellStyle
    const unresolvedStyle: CellStyleInfo = {
      styleId: 99,
      styleKey: "",
      fillColor: { hex: null, source: "unsupported", themeIndex: 99, resolved: false, reason: "Unknown theme" },
      fontColor: null,
      bold: false,
      italic: false,
      underline: false,
      border: null,
      alignment: null,
      numberFormat: "General",
    };
    const fp = fingerprintCellStyle(unresolvedStyle);
    expect(fp.hasUnresolvedColor).toBe(true);
    expect(fp.isDefaultVisualStyle).toBe(false);

    console.log("[Stage3 Output — theme-colors.xlsx]", {
      regions: sheet.allRegions.map((r) => `${r.regionId}:${r.range}(${r.fillColor})`),
      durationMs: analysis.analysisDurationMs,
    });
  });

  it("assigns identical fingerprintId to different Excel styleIds with equivalent formatting", () => {
    const s1: CellStyleInfo = {
      styleId: 5,
      styleKey: "",
      fillColor: { hex: "#FCA5A5", source: "rgb", resolved: true },
      fillPattern: "solid",
      fontColor: null,
      bold: true,
      italic: false,
      underline: false,
      border: null,
      alignment: null,
      numberFormat: "General",
    };
    const s2: CellStyleInfo = { ...s1, styleId: 42 };
    expect(fingerprintCellStyle(s1).fingerprintId).toBe(
      fingerprintCellStyle(s2).fingerprintId
    );
  });

  it("does not merge diagonal-only cells and handles horizontal, vertical, rectangular, and blank styled cells", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Adjacency");

    // Diagonal-only red cells: A1 and B2 -> MUST be 2 separate 1-cell regions!
    ws.getCell("A1").value = "Diag1";
    ws.getCell("A1").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    ws.getCell("B2").value = "Diag2";
    ws.getCell("B2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };

    // Horizontal yellow range: D2:F2
    for (const addr of ["D2", "E2", "F2"]) {
      ws.getCell(addr).value = addr;
      ws.getCell(addr).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFDE047" } };
    }

    // Rectangular green range: B5:C6
    for (const addr of ["B5", "C5", "B6", "C6"]) {
      ws.getCell(addr).value = addr;
      ws.getCell(addr).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF86EFAC" } };
    }

    // Intentionally styled blank cell: H8 (no value, explicit blue fill)
    ws.getCell("H8").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF93C5FD" } };

    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const parsed = await loadWorkbookFromArrayBuffer(buf, "adjacency.xlsx");
    const analysis = detectWorkbookRegions(parsed);
    const sheet = analysis.worksheets[0];

    // A1 and B2 kept separate despite identical fill
    const a1 = sheet.staticRegions.find((r) => r.range === "A1");
    const b2 = sheet.staticRegions.find((r) => r.range === "B2");
    expect(a1).toMatchObject({ cellCount: 1, isIsolated: true, orientation: "single" });
    expect(b2).toMatchObject({ cellCount: 1, isIsolated: true, orientation: "single" });
    expect(a1!.styleFingerprint).toBe(b2!.styleFingerprint);

    // Horizontal & rectangular
    expect(sheet.staticRegions.find((r) => r.range === "D2:F2")).toMatchObject({
      cellCount: 3,
      orientation: "horizontal",
      isRectangular: true,
    });
    expect(sheet.staticRegions.find((r) => r.range === "B5:C6")).toMatchObject({
      cellCount: 4,
      orientation: "rectangular",
      isRectangular: true,
    });

    // Blank styled cell retained
    expect(sheet.staticRegions.find((r) => r.range === "H8")).toMatchObject({
      cellCount: 1,
      fillColor: "#93C5FD",
      isIsolated: true,
    });
  });
});
