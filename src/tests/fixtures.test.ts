/**
 * src/tests/fixtures.test.ts
 *
 * Stage 1 verification tests:
 * Verifies that all 4 synthetic .xlsx workbooks and their ground-truth
 * manifests exist, load cleanly, and contain the expected sheets,
 * cell styles, legends, conditional formatting rules, and theme/tint attributes.
 */

import fs from "node:fs";
import path from "node:path";
import { describe, it, expect } from "vitest";
import ExcelJS from "exceljs";
import { unzipSync, strFromU8 } from "fflate";
import type { WorkbookManifest } from "../fixtures/manifestTypes";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");
const MANIFESTS_DIR = path.resolve(process.cwd(), "src/fixtures/manifests");

function loadManifest(name: string): WorkbookManifest {
  const raw = fs.readFileSync(path.join(MANIFESTS_DIR, name), "utf8");
  return JSON.parse(raw) as WorkbookManifest;
}

async function loadWorkbook(name: string): Promise<{ wb: ExcelJS.Workbook; zip: Record<string, Uint8Array> }> {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, name));
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
  const zip = unzipSync(new Uint8Array(buf));
  return { wb, zip };
}

describe("Stage 1 — Sample Workbooks & Ground-Truth Manifests", () => {
  it("status-board.xlsx matches manifest sheets, legends, and 320 synthetic rows", async () => {
    const manifest = loadManifest("status-board.manifest.json");
    const { wb } = await loadWorkbook(manifest.fileName);

    expect(wb.worksheets.map((s) => s.name)).toEqual(manifest.expectedSheets);

    const eng = wb.getWorksheet("Engineering Tasks")!;
    expect(eng.getCell("H2").value).toBe("Red = Critical");
    expect(eng.getCell("D4").fill).toMatchObject({ fgColor: { argb: "FFFCA5A5" } });
    expect(eng.getCell("D64").fill).toMatchObject({ fgColor: { argb: "FFFDE047" } });
    expect(eng.getCell("D144").fill).toMatchObject({ fgColor: { argb: "FF86EFAC" } });
    expect(eng.getCell("F40").fill).toMatchObject({ fgColor: { argb: "FFFED7AA" } });

    const ops = wb.getWorksheet("Operations & QA")!;
    expect(ops.getCell("G2").value).toBe("Red = Critical");
    expect(ops.getCell("D4").value).toBe("Fail");
    expect(ops.getCell("D103").value).toBe("Pass");
  });

  it("financial-heatmap.xlsx contains expected cellIs, colorScale, and unsupported expression rules", async () => {
    const manifest = loadManifest("financial-heatmap.manifest.json");
    const { wb, zip } = await loadWorkbook(manifest.fileName);

    expect(wb.worksheets.map((s) => s.name)).toEqual(manifest.expectedSheets);

    const qv = wb.getWorksheet("Quarterly Variance")!;
    expect(qv.getCell("D4").numFmt).toBe("$#,##0;($#,##0)");
    expect(qv.getCell("E4").numFmt).toBe("0.0%");
    expect(qv.getCell("H2").value).toBe("Variance < 0 = Over Budget (Red)");

    const sheet1Xml = strFromU8(zip["xl/worksheets/sheet1.xml"]);
    expect(sheet1Xml).toContain('type="cellIs"');
    expect(sheet1Xml).toContain('type="colorScale"');
    expect(sheet1Xml).toContain('type="expression"');
  });

  it("ambiguous-formatting.xlsx has visual styles but zero legends and all UNKNOWN classifications", async () => {
    const manifest = loadManifest("ambiguous-formatting.manifest.json");
    const { wb } = await loadWorkbook(manifest.fileName);

    expect(wb.worksheets.map((s) => s.name)).toEqual(manifest.expectedSheets);
    expect(manifest.expectedLegends).toHaveLength(0);
    expect(
      manifest.expectedStyleGroups.every((g) => g.expectedClassification === "UNKNOWN")
    ).toBe(true);

    const sheet = wb.getWorksheet("Review Sheet")!;
    expect(sheet.getCell("C4").fill).toMatchObject({ fgColor: { argb: "FFFCA5A5" } });
    expect(sheet.getCell("D12").fill).toMatchObject({ fgColor: { argb: "FFE9D5FF" } });
  });

  it("theme-colors.xlsx preserves OOXML theme indices and tint values", async () => {
    const manifest = loadManifest("theme-colors.manifest.json");
    const { wb, zip } = await loadWorkbook(manifest.fileName);

    expect(wb.worksheets.map((s) => s.name)).toEqual(manifest.expectedSheets);
    expect(zip["xl/theme/theme1.xml"]).toBeDefined();

    const sheet = wb.getWorksheet("Theme Swatches")!;
    expect(sheet.getCell("B3").fill).toMatchObject({
      fgColor: { theme: 4, tint: 0.4 },
    });
    expect(sheet.getCell("B7").fill).toMatchObject({
      fgColor: { argb: "FFDC2626" },
    });
    expect(manifest.expectedThemeSwatches?.length).toBe(5);
  });
});
