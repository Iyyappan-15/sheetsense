/**
 * src/tests/parser.test.ts
 *
 * Stage 2 — Hybrid XLSX Parser test suite.
 * Tests all 4 real XLSX fixtures against their manifests, plus independent unit
 * tests for relationship resolution, theme/tint math, indexed/RGB/unsupported
 * colors, formula metadata, conditional formatting, style normalization, and
 * malformed/oversized workbook safety.
 */

import fs from "node:fs";
import path from "node:path";
import { describe, it, expect } from "vitest";
import ExcelJS from "exceljs";
import { unzipSync, zipSync, strToU8, strFromU8 } from "fflate";
import { loadWorkbookFromArrayBuffer } from "../workbook/loadWorkbook";
import { WorkbookParseError } from "../workbook/workbookTypes";
import { applyOoxmlTint, resolveOoxmlColor } from "../workbook/resolveThemeColors";
import { computeNormalizedStyleKey } from "../workbook/extractStyles";
import type { WorkbookManifest } from "../fixtures/manifestTypes";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");
const MANIFESTS_DIR = path.resolve(process.cwd(), "src/fixtures/manifests");

function readWorkbookBuffer(fileName: string): ArrayBuffer {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, fileName));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function loadManifest(fileName: string): WorkbookManifest {
  return JSON.parse(fs.readFileSync(path.join(MANIFESTS_DIR, fileName), "utf8")) as WorkbookManifest;
}

describe("Stage 2 — Hybrid XLSX Parser", () => {
  it("parses status-board.xlsx: multi-sheet relationships, shared strings, RGB fills, legends, and isolated highlights", async () => {
    const manifest = loadManifest("status-board.manifest.json");
    const parsed = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer(manifest.fileName),
      manifest.fileName
    );

    expect(parsed.metadata.worksheetCount).toBe(3);
    expect(parsed.worksheets.map((w) => w.name)).toEqual(manifest.expectedSheets);
    expect(parsed.unsupportedFeatures).toHaveLength(0);

    const eng = parsed.worksheets.find((w) => w.name === "Engineering Tasks")!;
    expect(eng.xmlPath).toBe("xl/worksheets/sheet2.xml");
    expect(eng.cellMap["H2"].displayText).toBe("Red = Critical");
    expect(eng.cellMap["H2"].style.fillColor?.hex).toBe("#FCA5A5");

    // Verify D4:D63 (60 cells), D64:D143 (80 cells), D144:D223 (80 cells), F40:F42 (3 cells)
    for (let r = 4; r <= 63; r++) {
      expect(eng.cellMap[`D${r}`].style.fillColor?.hex).toBe("#FCA5A5");
      expect(eng.cellMap[`D${r}`].style.bold).toBe(true);
    }
    for (let r = 64; r <= 143; r++) {
      expect(eng.cellMap[`D${r}`].style.fillColor?.hex).toBe("#FDE047");
    }
    for (let r = 144; r <= 223; r++) {
      expect(eng.cellMap[`D${r}`].style.fillColor?.hex).toBe("#86EFAC");
    }
    for (const r of [40, 41, 42]) {
      expect(eng.cellMap[`F${r}`].style.fillColor?.hex).toBe("#FED7AA");
    }

    const ops = parsed.worksheets.find((w) => w.name === "Operations & QA")!;
    expect(ops.xmlPath).toBe("xl/worksheets/sheet3.xml");
    expect(ops.cellMap["D4"].style.fillColor?.hex).toBe("#FCA5A5");
    expect(ops.cellMap["D103"].style.fillColor?.hex).toBe("#86EFAC");

    console.log("[Stage2 Sample — status-board.xlsx]", {
      sheets: parsed.worksheets.map((w) => `${w.name} (${w.xmlPath}, ${w.populatedCellCount} cells)`),
      parseDurationMs: parsed.metadata.parseDurationMs,
    });
  });

  it("parses financial-heatmap.xlsx: number formats, supported cellIs & colorScale, and flags expression as UNSUPPORTED", async () => {
    const manifest = loadManifest("financial-heatmap.manifest.json");
    const parsed = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer(manifest.fileName),
      manifest.fileName
    );

    expect(parsed.worksheets.map((w) => w.name)).toEqual(manifest.expectedSheets);
    const qv = parsed.worksheets.find((w) => w.name === "Quarterly Variance")!;

    // Number formats
    expect(qv.cellMap["D4"].style.numberFormat).toBe("$#,##0;($#,##0)");
    expect(qv.cellMap["E4"].style.numberFormat).toBe("0.0%");

    // Conditional rules extracted
    const cellIsRules = qv.conditionalRules.filter((r) => r.type === "cellIs");
    const colorScaleRules = qv.conditionalRules.filter((r) => r.type === "colorScale");
    const exprRules = qv.conditionalRules.filter((r) => r.type === "expression");

    expect(cellIsRules).toHaveLength(2);
    expect(cellIsRules.every((r) => r.support === "SUPPORTED")).toBe(true);
    expect(colorScaleRules).toHaveLength(1);
    expect(colorScaleRules[0].support).toBe("SUPPORTED");
    expect(exprRules).toHaveLength(1);
    expect(exprRules[0].support).toBe("UNSUPPORTED");
    expect(parsed.unsupportedFeatures.length).toBeGreaterThanOrEqual(1);

    // Verify evaluated cellIs matches on D4..D13 (<0 -> #FCA5A5) and D24..D33 (>=10000 -> #86EFAC)
    expect(qv.cellMap["D4"].conditionalMatches.some((m) => m.effectiveFillHex === "#FCA5A5")).toBe(true);
    expect(qv.cellMap["D14"].conditionalMatches.filter((m) => m.ruleType === "cellIs")).toHaveLength(0);
    expect(qv.cellMap["D24"].conditionalMatches.some((m) => m.effectiveFillHex === "#86EFAC")).toBe(true);

    // Verify colorScale evaluated on E4..E33
    expect(qv.cellMap["E4"].conditionalMatches.some((m) => m.ruleType === "colorScale" && m.effectiveFillHex !== null)).toBe(true);

    console.log("[Stage2 Sample — financial-heatmap.xlsx]", {
      rules: qv.conditionalRules.map((r) => `${r.type}:${r.support}:${r.sqref}`),
      unsupported: parsed.unsupportedFeatures.map((u) => u.reason),
      parseDurationMs: parsed.metadata.parseDurationMs,
    });
  });

  it("parses ambiguous-formatting.xlsx: extracts all visual styles accurately with zero conditional rules", async () => {
    const manifest = loadManifest("ambiguous-formatting.manifest.json");
    const parsed = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer(manifest.fileName),
      manifest.fileName
    );

    expect(parsed.worksheets.map((w) => w.name)).toEqual(manifest.expectedSheets);
    const sheet = parsed.worksheets[0];
    expect(sheet.cellMap["C4"].style.fillColor?.hex).toBe("#FCA5A5");
    expect(sheet.cellMap["C8"].style.fillColor?.hex).toBe("#FDE047");
    expect(sheet.cellMap["C12"].style.fillColor?.hex).toBe("#86EFAC");
    expect(sheet.cellMap["B4"].style.bold).toBe(true);
    expect(sheet.cellMap["B4"].style.fontColor?.hex).toBe("#1D4ED8");
    expect(sheet.cellMap["D12"].style.fillColor?.hex).toBe("#E9D5FF");
    expect(sheet.cellMap["E16"].style.fillColor?.hex).toBe("#E9D5FF");
    expect(sheet.conditionalRules).toHaveLength(0);

    console.log("[Stage2 Sample — ambiguous-formatting.xlsx]", {
      populatedCells: sheet.populatedCellCount,
      c4Fill: sheet.cellMap["C4"].style.fillColor?.hex,
      b4Font: sheet.cellMap["B4"].style.fontColor?.hex,
      parseDurationMs: parsed.metadata.parseDurationMs,
    });
  });

  it("parses theme-colors.xlsx: resolves OOXML theme indices and positive/negative tints accurately", async () => {
    const manifest = loadManifest("theme-colors.manifest.json");
    const parsed = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer(manifest.fileName),
      manifest.fileName
    );

    const sheet = parsed.worksheets[0];
    for (const swatch of manifest.expectedThemeSwatches ?? []) {
      const cell = sheet.cellMap[swatch.cell];
      expect(cell).toBeDefined();
      expect(cell.style.fillColor?.source).toBe("theme");
      expect(cell.style.fillColor?.hex).toBe(swatch.expectedResolvedHex);
    }
    expect(sheet.cellMap["B7"].style.fillColor?.source).toBe("rgb");
    expect(sheet.cellMap["B7"].style.fillColor?.hex).toBe("#DC2626");

    console.log("[Stage2 Sample — theme-colors.xlsx]", {
      swatches: (manifest.expectedThemeSwatches ?? []).map((s) => ({
        cell: s.cell,
        resolved: sheet.cellMap[s.cell].style.fillColor?.hex,
        expected: s.expectedResolvedHex,
      })),
      parseDurationMs: parsed.metadata.parseDurationMs,
    });
  });

  it("resolves non-sheet1.xml worksheet relationships via workbook.xml and workbook.xml.rels", async () => {
    // Take status-board.xlsx and rename xl/worksheets/sheet1.xml -> xl/worksheets/custom_tab_99.xml
    const origBuf = new Uint8Array(readWorkbookBuffer("status-board.xlsx"));
    const zip = unzipSync(origBuf);
    zip["xl/worksheets/custom_tab_99.xml"] = zip["xl/worksheets/sheet1.xml"];
    delete zip["xl/worksheets/sheet1.xml"];

    const relsXml = strFromU8(zip["xl/_rels/workbook.xml.rels"]).replace(
      "worksheets/sheet1.xml",
      "worksheets/custom_tab_99.xml"
    );
    zip["xl/_rels/workbook.xml.rels"] = strToU8(relsXml);

    const modifiedZip = zipSync(zip);
    const parsed = await loadWorkbookFromArrayBuffer(
      modifiedZip.buffer.slice(modifiedZip.byteOffset, modifiedZip.byteOffset + modifiedZip.byteLength),
      "custom-rels.xlsx"
    );

    expect(parsed.worksheets[0].name).toBe("Overview");
    expect(parsed.worksheets[0].xmlPath).toBe("xl/worksheets/custom_tab_99.xml");
    expect(parsed.worksheets[0].cellMap["A1"].displayText).toContain("Q4 Operations");
  });

  it("independently verifies OOXML tint math, indexed colors, and unsupported colors", () => {
    const palette = { 4: "#4472C4" };
    // Known Excel Office values
    expect(applyOoxmlTint("#4472C4", 0.4)).toBe("#8FAADC");
    expect(applyOoxmlTint("#4472C4", -0.25)).toBe("#2F5597");

    // Indexed color (index 2 = #FF0000)
    const indexed = resolveOoxmlColor({ indexed: 2 }, palette);
    expect(indexed?.resolved).toBe(true);
    expect(indexed?.hex).toBe("#FF0000");

    // Unsupported system/unknown indexed color (64 = system foreground)
    const unsupportedIdx = resolveOoxmlColor({ indexed: 64 }, palette);
    expect(unsupportedIdx?.resolved).toBe(false);
    expect(unsupportedIdx?.source).toBe("unsupported");

    // Unsupported theme index
    const unsupportedTheme = resolveOoxmlColor({ theme: 99, tint: 0.2 }, palette);
    expect(unsupportedTheme?.resolved).toBe(false);
    expect(unsupportedTheme?.source).toBe("unsupported");
  });

  it("normalizes equivalent formatting into identical styleKeys regardless of styleId", () => {
    const base = {
      fillColor: { hex: "#FCA5A5", source: "rgb" as const, resolved: true },
      fillPattern: "solid",
      fontColor: null,
      bold: true,
      italic: false,
      underline: false,
      border: null,
      alignment: null,
      numberFormat: "General",
    };
    const key1 = computeNormalizedStyleKey(base);
    const key2 = computeNormalizedStyleKey({ ...base });
    const keyDiff = computeNormalizedStyleKey({ ...base, bold: false });

    expect(key1).toBe(key2);
    expect(key1).not.toBe(keyDiff);
  });

  it("preserves formula metadata and warns on missing cached values without executing eval()", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Formulas");
    ws.getCell("A1").value = 10;
    ws.getCell("A2").value = 20;
    ws.getCell("A3").value = { formula: "SUM(A1:A2)", result: 30 };
    ws.getCell("A4").value = { formula: "A1*A2" }; // Missing cached result

    const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    const parsed = await loadWorkbookFromArrayBuffer(buf, "formulas.xlsx");
    const sheet = parsed.worksheets[0];

    expect(sheet.cellMap["A3"].formula).toBe("SUM(A1:A2)");
    expect(sheet.cellMap["A3"].cachedValue).toBe(30);
    expect(sheet.cellMap["A3"].hasMissingCachedValue).toBe(false);

    expect(sheet.cellMap["A4"].formula).toBe("A1*A2");
    expect(sheet.cellMap["A4"].hasMissingCachedValue).toBe(true);
    expect(
      parsed.warnings.some(
        (w) => w.code === "MISSING_CACHED_FORMULA_VALUE" && w.cellAddress === "A4"
      )
    ).toBe(true);
  });

  it("rejects malformed ZIP archives, missing workbook.xml, and oversized files cleanly", async () => {
    // 1. Malformed ZIP
    const badBytes = new TextEncoder().encode("not a zip archive").buffer;
    await expect(
      loadWorkbookFromArrayBuffer(badBytes, "broken.xlsx")
    ).rejects.toMatchObject({ code: "MALFORMED_ZIP" } satisfies Partial<WorkbookParseError>);

    // 2. Valid ZIP missing xl/workbook.xml
    const emptyZip = zipSync({ "hello.txt": strToU8("world") });
    await expect(
      loadWorkbookFromArrayBuffer(
        emptyZip.buffer.slice(emptyZip.byteOffset, emptyZip.byteOffset + emptyZip.byteLength),
        "no-wb.xlsx"
      )
    ).rejects.toMatchObject({ code: "MISSING_WORKBOOK_XML" } satisfies Partial<WorkbookParseError>);

    // 3. File size limit
    const smallBuf = new ArrayBuffer(1024);
    await expect(
      loadWorkbookFromArrayBuffer(smallBuf, "huge.xlsx", { maxFileSizeBytes: 512 })
    ).rejects.toMatchObject({ code: "FILE_TOO_LARGE" } satisfies Partial<WorkbookParseError>);
  });
});
