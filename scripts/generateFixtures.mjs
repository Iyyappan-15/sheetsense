/**
 * scripts/generateFixtures.mjs
 *
 * Deterministically generates SheetSense's synthetic .xlsx test workbooks
 * into public/demo-workbooks/ and their ground-truth expected-results
 * manifests into src/fixtures/manifests/.
 *
 * No real personal, financial, or confidential data is used.
 */

import fs from "node:fs";
import path from "node:path";
import ExcelJS from "exceljs";

const ROOT = process.cwd();
const WORKBOOKS_DIR = path.join(ROOT, "public", "demo-workbooks");
const MANIFESTS_DIR = path.join(ROOT, "src", "fixtures", "manifests");

fs.mkdirSync(WORKBOOKS_DIR, { recursive: true });
fs.mkdirSync(MANIFESTS_DIR, { recursive: true });

// Standard Office 2013+ theme1.xml palette (used for expected hex calculation)
// Verified against OOXML HLS luminance tint algorithm:
//   tint > 0: L' = L * (1 - tint) + tint
//   tint < 0: L' = L * (1 + tint)
function rgbToHls(r, g, b) {
  r /= 255; g /= 255; b /= 255;
  const max = Math.max(r, g, b), min = Math.min(r, g, b);
  let h = 0, s = 0;
  const l = (max + min) / 2;
  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case r: h = (g - b) / d + (g < b ? 6 : 0); break;
      case g: h = (b - r) / d + 2; break;
      case b: h = (r - g) / d + 4; break;
    }
    h /= 6;
  }
  return [h, l, s];
}

function hueToRgb(p, q, t) {
  if (t < 0) t += 1;
  if (t > 1) t -= 1;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 1 / 2) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

function hlsToRgb(h, l, s) {
  let r, g, b;
  if (s === 0) {
    r = g = b = l;
  } else {
    const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
    const p = 2 * l - q;
    r = hueToRgb(p, q, h + 1 / 3);
    g = hueToRgb(p, q, h);
    b = hueToRgb(p, q, h - 1 / 3);
  }
  return [Math.round(r * 255), Math.round(g * 255), Math.round(b * 255)];
}

function applyOoxmlTint(hex, tint) {
  const clean = hex.replace("#", "");
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);
  const [h, l, s] = rgbToHls(r, g, b);
  const newL = tint > 0 ? l * (1 - tint) + tint : l * (1 + tint);
  const clampedL = Math.max(0, Math.min(1, newL));
  const [nr, ng, nb] = hlsToRgb(h, clampedL, s);
  return (
    "#" +
    [nr, ng, nb]
      .map((v) => v.toString(16).padStart(2, "0").toUpperCase())
      .join("")
  );
}

// ---------------------------------------------------------------------------
// 1. WORKBOOK A: Status Board (status-board.xlsx)
// ---------------------------------------------------------------------------
async function buildStatusBoard() {
  const wb = new ExcelJS.Workbook();
  wb.creator = "SheetSense Fixture Generator";

  // Sheet 1: Overview
  const overview = wb.addWorksheet("Overview");
  overview.getCell("A1").value = "Q4 Operations & Engineering Status Summary";
  overview.getCell("A1").font = { bold: true, size: 14 };
  overview.getCell("A3").value = "Worksheet";
  overview.getCell("B3").value = "Records";
  overview.getCell("C3").value = "Purpose";
  ["A3", "B3", "C3"].forEach((ref) => {
    overview.getCell(ref).font = { bold: true, color: { argb: "FFFFFFFF" } };
    overview.getCell(ref).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };
  });
  overview.addRow(["Engineering Tasks", 220, "Sprint deliverables with status highlights"]);
  overview.addRow(["Operations & QA", 100, "Release readiness checks"]);

  // Sheet 2: Engineering Tasks (220 synthetic records: rows 4..223)
  const eng = wb.addWorksheet("Engineering Tasks");
  eng.getCell("A1").value = "Engineering Delivery Board (Synthetic)";
  eng.getCell("A1").font = { bold: true, size: 13 };

  const headers = ["Task ID", "Workstream", "Owner", "Status", "Priority", "Notes"];
  headers.forEach((h, idx) => {
    const cell = eng.getCell(3, idx + 1);
    cell.value = h;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F172A" } };
  });

  // Explicit Legend in H2:I5
  eng.getCell("H1").value = "Status Legend";
  eng.getCell("H1").font = { bold: true };
  eng.getCell("H2").value = "Red = Critical";
  eng.getCell("H2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
  eng.getCell("H2").font = { bold: true, color: { argb: "FF7F1D1D" } };

  eng.getCell("H3").value = "Yellow = Pending";
  eng.getCell("H3").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFDE047" } };
  eng.getCell("H3").font = { bold: true, color: { argb: "FF713F12" } };

  eng.getCell("H4").value = "Green = Completed";
  eng.getCell("H4").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF86EFAC" } };
  eng.getCell("H4").font = { bold: true, color: { argb: "FF14532D" } };

  // Contiguous blocks for deterministic ground truth:
  // Rows 4..63   (60 rows): Critical (Red #FCA5A5)
  // Rows 64..143 (80 rows): Pending (Yellow #FDE047)
  // Rows 144..223 (80 rows): Completed (Green #86EFAC)
  // Plus isolated unlegended orange highlight at F40:F42 (#FED7AA)
  const owners = ["A. Patel", "B. Chen", "C. Gomez", "D. Kim", "E. Novak"];
  const streams = ["Parser", "Accessibility", "Inference", "Storage", "QA"];

  for (let i = 0; i < 220; i++) {
    const rowNum = 4 + i;
    const isCritical = i < 60;
    const isPending = i >= 60 && i < 140;
    const statusText = isCritical ? "Blocked" : isPending ? "In Review" : "Done";
    const fillArgb = isCritical ? "FFFCA5A5" : isPending ? "FFFDE047" : "FF86EFAC";
    const fontArgb = isCritical ? "FF7F1D1D" : isPending ? "FF713F12" : "FF14532D";

    eng.getCell(rowNum, 1).value = `ENG-${1001 + i}`;
    eng.getCell(rowNum, 2).value = streams[i % streams.length];
    eng.getCell(rowNum, 3).value = owners[i % owners.length];

    const statusCell = eng.getCell(rowNum, 4);
    statusCell.value = statusText;
    statusCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillArgb } };
    statusCell.font = { bold: true, color: { argb: fontArgb } };

    eng.getCell(rowNum, 5).value = isCritical ? "P0" : isPending ? "P1" : "P2";
    eng.getCell(rowNum, 6).value = `Synthetic task item ${i + 1}`;
  }

  // Isolated unlegended highlights in F40:F42
  for (const r of [40, 41, 42]) {
    const c = eng.getCell(`F${r}`);
    c.value = "Flagged for follow-up";
    c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFED7AA" } };
  }

  // Sheet 3: Operations & QA (100 synthetic records: rows 4..103)
  const ops = wb.addWorksheet("Operations & QA");
  ops.getCell("A1").value = "Operations & QA Checklist (Synthetic)";
  ops.getCell("A1").font = { bold: true, size: 13 };
  ["Check ID", "Area", "Owner", "Status"].forEach((h, idx) => {
    const cell = ops.getCell(3, idx + 1);
    cell.value = h;
    cell.font = { bold: true, color: { argb: "FFFFFFFF" } };
    cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF0F172A" } };
  });
  ops.getCell("G2").value = "Red = Critical";
  ops.getCell("G2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
  ops.getCell("G3").value = "Green = Completed";
  ops.getCell("G3").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF86EFAC" } };

  for (let i = 0; i < 100; i++) {
    const rowNum = 4 + i;
    const isCritical = i < 25;
    ops.getCell(rowNum, 1).value = `QA-${201 + i}`;
    ops.getCell(rowNum, 2).value = i % 2 === 0 ? "Screen Reader" : "Security";
    ops.getCell(rowNum, 3).value = owners[i % owners.length];
    const c = ops.getCell(rowNum, 4);
    c.value = isCritical ? "Fail" : "Pass";
    c.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: isCritical ? "FFFCA5A5" : "FF86EFAC" },
    };
  }

  await wb.xlsx.writeFile(path.join(WORKBOOKS_DIR, "status-board.xlsx"));

  const manifest = {
    fixtureId: "status-board",
    fileName: "status-board.xlsx",
    description: "Multi-sheet status-coded business board with 320 synthetic records, explicit legends, and an isolated unlegended range.",
    expectedSheets: ["Overview", "Engineering Tasks", "Operations & QA"],
    totalPopulatedRows: 320,
    expectedLegends: [
      { sheet: "Engineering Tasks", labelCell: "H2", labelText: "Red = Critical", swatchHex: "#FCA5A5", targetMeaning: "Critical" },
      { sheet: "Engineering Tasks", labelCell: "H3", labelText: "Yellow = Pending", swatchHex: "#FDE047", targetMeaning: "Pending" },
      { sheet: "Engineering Tasks", labelCell: "H4", labelText: "Green = Completed", swatchHex: "#86EFAC", targetMeaning: "Completed" },
      { sheet: "Operations & QA", labelCell: "G2", labelText: "Red = Critical", swatchHex: "#FCA5A5", targetMeaning: "Critical" },
      { sheet: "Operations & QA", labelCell: "G3", labelText: "Green = Completed", swatchHex: "#86EFAC", targetMeaning: "Completed" },
    ],
    expectedStyleGroups: [
      {
        id: "eng-critical",
        sheet: "Engineering Tasks",
        description: "Red status cells matching H2 legend",
        expectedFillHex: "#FCA5A5",
        expectedFontHex: "#7F1D1D",
        bold: true,
        cellRanges: ["D4:D63"],
        expectedCellCount: 60,
        expectedClassification: "EXPLICIT",
        expectedLegendRef: "H2",
        expectedMeaning: "Critical",
      },
      {
        id: "eng-pending",
        sheet: "Engineering Tasks",
        description: "Yellow status cells matching H3 legend",
        expectedFillHex: "#FDE047",
        expectedFontHex: "#713F12",
        bold: true,
        cellRanges: ["D64:D143"],
        expectedCellCount: 80,
        expectedClassification: "EXPLICIT",
        expectedLegendRef: "H3",
        expectedMeaning: "Pending",
      },
      {
        id: "eng-completed",
        sheet: "Engineering Tasks",
        description: "Green status cells matching H4 legend",
        expectedFillHex: "#86EFAC",
        expectedFontHex: "#14532D",
        bold: true,
        cellRanges: ["D144:D223"],
        expectedCellCount: 80,
        expectedClassification: "EXPLICIT",
        expectedLegendRef: "H4",
        expectedMeaning: "Completed",
      },
      {
        id: "eng-isolated-orange",
        sheet: "Engineering Tasks",
        description: "Isolated orange highlight without legend",
        expectedFillHex: "#FED7AA",
        cellRanges: ["F40:F42"],
        expectedCellCount: 3,
        isIsolated: true,
        expectedClassification: "UNKNOWN",
      },
      {
        id: "ops-critical",
        sheet: "Operations & QA",
        description: "Red QA cells matching G2 legend",
        expectedFillHex: "#FCA5A5",
        cellRanges: ["D4:D28"],
        expectedCellCount: 25,
        expectedClassification: "EXPLICIT",
        expectedLegendRef: "G2",
        expectedMeaning: "Critical",
      },
      {
        id: "ops-completed",
        sheet: "Operations & QA",
        description: "Green QA cells matching G3 legend",
        expectedFillHex: "#86EFAC",
        cellRanges: ["D29:D103"],
        expectedCellCount: 75,
        expectedClassification: "EXPLICIT",
        expectedLegendRef: "G3",
        expectedMeaning: "Completed",
      },
    ],
    unsupportedPatterns: [],
    ambiguousPatterns: ["Engineering Tasks!F40:F42 (orange fill, no legend)"],
  };

  fs.writeFileSync(
    path.join(MANIFESTS_DIR, "status-board.manifest.json"),
    JSON.stringify(manifest, null, 2)
  );
}

// ---------------------------------------------------------------------------
// 2. WORKBOOK B: Financial Heatmap (financial-heatmap.xlsx)
// ---------------------------------------------------------------------------
async function buildFinancialHeatmap() {
  const wb = new ExcelJS.Workbook();
  wb.creator = "SheetSense Fixture Generator";

  const qv = wb.addWorksheet("Quarterly Variance");
  qv.getCell("A1").value = "Quarterly Department Variance (Synthetic)";
  qv.getCell("A1").font = { bold: true, size: 13 };

  ["Cost Center", "Budget ($)", "Actual ($)", "Variance ($)", "Variance (%)", "Audit Flag"].forEach(
    (h, idx) => {
      const c = qv.getCell(3, idx + 1);
      c.value = h;
      c.font = { bold: true, color: { argb: "FFFFFFFF" } };
      c.fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FF1E293B" } };
    }
  );

  // Explicit threshold legend in H2:H4
  qv.getCell("H1").value = "Threshold Key";
  qv.getCell("H1").font = { bold: true };
  qv.getCell("H2").value = "Variance < 0 = Over Budget (Red)";
  qv.getCell("H3").value = "Variance >= 10000 = Favorable (Green)";
  qv.getCell("H4").value = "Variance % = 3-Color Heatmap Scale";

  for (let i = 0; i < 30; i++) {
    const r = 4 + i;
    const budget = 50000 + i * 2500;
    const delta = i < 10 ? -4500 - i * 500 : i < 20 ? 3500 : 12000 + i * 300;
    const actual = budget - delta;
    const pct = delta / budget;

    qv.getCell(r, 1).value = `CC-${100 + i}`;
    const bCell = qv.getCell(r, 2);
    bCell.value = budget;
    bCell.numFmt = "$#,##0;($#,##0)";

    const aCell = qv.getCell(r, 3);
    aCell.value = actual;
    aCell.numFmt = "$#,##0;($#,##0)";

    const dCell = qv.getCell(r, 4);
    dCell.value = delta;
    dCell.numFmt = "$#,##0;($#,##0)";

    const pCell = qv.getCell(r, 5);
    pCell.value = pct;
    pCell.numFmt = "0.0%";

    qv.getCell(r, 6).value = delta < 0 && pct < -0.15 ? "Review" : "Normal";
  }

  // Supported cellIs rules on D4:D33
  qv.addConditionalFormatting({
    ref: "D4:D33",
    rules: [
      {
        type: "cellIs",
        operator: "lessThan",
        formulae: [0],
        priority: 1,
        style: {
          fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFCA5A5" } },
          font: { color: { argb: "FF991B1B" }, bold: true },
        },
      },
      {
        type: "cellIs",
        operator: "greaterThanOrEqual",
        formulae: [10000],
        priority: 2,
        style: {
          fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FF86EFAC" } },
          font: { color: { argb: "FF166534" }, bold: true },
        },
      },
    ],
  });

  // Supported 3-color scale on E4:E33
  qv.addConditionalFormatting({
    ref: "E4:E33",
    rules: [
      {
        type: "colorScale",
        priority: 3,
        cfvo: [{ type: "min" }, { type: "percentile", value: 50 }, { type: "max" }],
        color: [{ argb: "FFF87171" }, { argb: "FFFDE047" }, { argb: "FF4ADE80" }],
      },
    ],
  });

  // Unsupported custom formula rule on F4:F33
  qv.addConditionalFormatting({
    ref: "F4:F33",
    rules: [
      {
        type: "expression",
        formulae: ["AND($D4<0,$E4<-0.15)"],
        priority: 4,
        style: {
          fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FFFED7AA" } },
        },
      },
    ],
  });

  // Sheet 2: Department Summary
  const summary = wb.addWorksheet("Department Summary");
  summary.getCell("A1").value = "Department Rollup (Synthetic)";
  summary.getCell("A1").font = { bold: true, size: 13 };
  summary.getCell("A3").value = "Department";
  summary.getCell("B3").value = "Total Budget";
  summary.getCell("C3").value = "Variance %";
  summary.addRow(["Engineering", 950000, 0.045]);
  summary.getCell("B4").numFmt = "$#,##0;($#,##0)";
  summary.getCell("C4").numFmt = "0.0%";

  await wb.xlsx.writeFile(path.join(WORKBOOKS_DIR, "financial-heatmap.xlsx"));

  const manifest = {
    fixtureId: "financial-heatmap",
    fileName: "financial-heatmap.xlsx",
    description: "Numeric financial heatmap with cellIs rules, 3-color scale, currency/percent formats, explicit threshold key, and one unsupported formula rule.",
    expectedSheets: ["Quarterly Variance", "Department Summary"],
    totalPopulatedRows: 31,
    expectedLegends: [
      { sheet: "Quarterly Variance", labelCell: "H2", labelText: "Variance < 0 = Over Budget (Red)", targetMeaning: "Over Budget" },
      { sheet: "Quarterly Variance", labelCell: "H3", labelText: "Variance >= 10000 = Favorable (Green)", targetMeaning: "Favorable" },
      { sheet: "Quarterly Variance", labelCell: "H4", labelText: "Variance % = 3-Color Heatmap Scale", targetMeaning: "Variance % Heatmap" },
    ],
    expectedStyleGroups: [
      {
        id: "cf-variance-negative",
        sheet: "Quarterly Variance",
        description: "Conditional rule: cellIs < 0 (Over Budget)",
        expectedFillHex: "#FCA5A5",
        numberFormat: "$#,##0;($#,##0)",
        cellRanges: ["D4:D13"],
        expectedCellCount: 10,
        expectedClassification: "RULE_DERIVED",
        conditionalRuleType: "cellIs",
        expectedMeaning: "cellIs lessThan 0",
      },
      {
        id: "cf-variance-favorable",
        sheet: "Quarterly Variance",
        description: "Conditional rule: cellIs >= 10000 (Favorable)",
        expectedFillHex: "#86EFAC",
        numberFormat: "$#,##0;($#,##0)",
        cellRanges: ["D24:D33"],
        expectedCellCount: 10,
        expectedClassification: "RULE_DERIVED",
        conditionalRuleType: "cellIs",
        expectedMeaning: "cellIs greaterThanOrEqual 10000",
      },
      {
        id: "cf-variance-colorscale",
        sheet: "Quarterly Variance",
        description: "3-color scale heatmap on Variance %",
        numberFormat: "0.0%",
        cellRanges: ["E4:E33"],
        expectedCellCount: 30,
        expectedClassification: "RULE_DERIVED",
        conditionalRuleType: "colorScale",
      },
      {
        id: "cf-audit-unsupported",
        sheet: "Quarterly Variance",
        description: "Custom expression conditional rule (must be marked UNSUPPORTED)",
        cellRanges: ["F4:F33"],
        expectedCellCount: 30,
        expectedClassification: "UNSUPPORTED",
        conditionalRuleType: "expression",
      },
    ],
    unsupportedPatterns: ["Quarterly Variance!F4:F33 (expression rule AND($D4<0,$E4<-0.15))"],
    ambiguousPatterns: [],
  };

  fs.writeFileSync(
    path.join(MANIFESTS_DIR, "financial-heatmap.manifest.json"),
    JSON.stringify(manifest, null, 2)
  );
}

// ---------------------------------------------------------------------------
// 3. WORKBOOK C: Ambiguous Formatting (ambiguous-formatting.xlsx)
// ---------------------------------------------------------------------------
async function buildAmbiguousFormatting() {
  const wb = new ExcelJS.Workbook();
  wb.creator = "SheetSense Fixture Generator";

  const sheet = wb.addWorksheet("Review Sheet");
  sheet.getCell("A1").value = "Quarterly Review Notes";
  sheet.getCell("A1").font = { bold: true, size: 13 };

  ["Item", "Owner", "Value", "Reviewer Note", "Extra"].forEach((h, idx) => {
    const c = sheet.getCell(3, idx + 1);
    c.value = h;
    c.font = { bold: true };
  });

  for (let i = 0; i < 12; i++) {
    const r = 4 + i;
    sheet.getCell(r, 1).value = `Item-${i + 1}`;
    const ownerCell = sheet.getCell(r, 2);
    ownerCell.value = `Team-${(i % 3) + 1}`;
    if (i < 6) {
      ownerCell.font = { bold: true, color: { argb: "FF1D4ED8" } };
    }

    const valCell = sheet.getCell(r, 3);
    valCell.value = 100 + i * 25;
    const fillArgb = i < 4 ? "FFFCA5A5" : i < 8 ? "FFFDE047" : "FF86EFAC";
    valCell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillArgb } };

    sheet.getCell(r, 4).value = "See meeting notes";
  }

  // Isolated purple highlights with no legend
  sheet.getCell("D12").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE9D5FF" } };
  sheet.getCell("E16").value = "Check";
  sheet.getCell("E16").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFE9D5FF" } };

  await wb.xlsx.writeFile(path.join(WORKBOOKS_DIR, "ambiguous-formatting.xlsx"));

  const manifest = {
    fixtureId: "ambiguous-formatting",
    fileName: "ambiguous-formatting.xlsx",
    description: "Small ambiguous workbook with red/yellow/green fills, bold blue font, and isolated purple highlights — zero legends and zero conditional rules.",
    expectedSheets: ["Review Sheet"],
    totalPopulatedRows: 13,
    expectedLegends: [],
    expectedStyleGroups: [
      {
        id: "ambig-red",
        sheet: "Review Sheet",
        description: "Red fill with no legend",
        expectedFillHex: "#FCA5A5",
        cellRanges: ["C4:C7"],
        expectedCellCount: 4,
        expectedClassification: "UNKNOWN",
      },
      {
        id: "ambig-yellow",
        sheet: "Review Sheet",
        description: "Yellow fill with no legend",
        expectedFillHex: "#FDE047",
        cellRanges: ["C8:C11"],
        expectedCellCount: 4,
        expectedClassification: "UNKNOWN",
      },
      {
        id: "ambig-green",
        sheet: "Review Sheet",
        description: "Green fill with no legend",
        expectedFillHex: "#86EFAC",
        cellRanges: ["C12:C15"],
        expectedCellCount: 4,
        expectedClassification: "UNKNOWN",
      },
      {
        id: "ambig-bold-blue",
        sheet: "Review Sheet",
        description: "Bold blue font with no legend",
        expectedFontHex: "#1D4ED8",
        bold: true,
        cellRanges: ["B4:B9"],
        expectedCellCount: 6,
        expectedClassification: "UNKNOWN",
      },
      {
        id: "ambig-isolated-purple",
        sheet: "Review Sheet",
        description: "Isolated purple highlights",
        expectedFillHex: "#E9D5FF",
        cellRanges: ["D12", "E16"],
        expectedCellCount: 2,
        isIsolated: true,
        expectedClassification: "UNKNOWN",
      },
    ],
    unsupportedPatterns: [],
    ambiguousPatterns: ["C4:C7", "C8:C11", "C12:C15", "B4:B9", "D12", "E16"],
  };

  fs.writeFileSync(
    path.join(MANIFESTS_DIR, "ambiguous-formatting.manifest.json"),
    JSON.stringify(manifest, null, 2)
  );
}

// ---------------------------------------------------------------------------
// 4. FIXTURE D: Theme Color & Tint Reference (theme-colors.xlsx)
// ---------------------------------------------------------------------------
async function buildThemeColors() {
  const wb = new ExcelJS.Workbook();
  wb.creator = "SheetSense Fixture Generator";
  const sheet = wb.addWorksheet("Theme Swatches");

  sheet.getCell("A1").value = "Theme Color & Tint Reference";
  sheet.getCell("A1").font = { bold: true };

  // Office theme1.xml colors embedded by ExcelJS (Office 2007-2010 palette):
  // 4: accent1 (#4F81BD), 5: accent2 (#C0504D), 9: accent6 (#F79646)
  const swatches = [
    { cell: "B2", theme: 4, tint: 0, baseHex: "#4F81BD", note: "accent1 base" },
    { cell: "B3", theme: 4, tint: 0.4, baseHex: "#4F81BD", note: "accent1 +40% lighter" },
    { cell: "B4", theme: 4, tint: -0.25, baseHex: "#4F81BD", note: "accent1 -25% darker" },
    { cell: "B5", theme: 5, tint: 0.6, baseHex: "#C0504D", note: "accent2 +60% lighter" },
    { cell: "B6", theme: 9, tint: -0.5, baseHex: "#F79646", note: "accent6 -50% darker" },
  ];

  const expectedThemeSwatches = swatches.map((s) => {
    sheet.getCell(`A${s.cell.slice(1)}`).value = s.note;
    const c = sheet.getCell(s.cell);
    c.value = `${s.baseHex} (tint ${s.tint})`;
    c.fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { theme: s.theme, tint: s.tint },
    };
    return {
      cell: s.cell,
      sheet: "Theme Swatches",
      themeIndex: s.theme,
      tint: s.tint,
      baseHex: s.baseHex,
      expectedResolvedHex: s.tint === 0 ? s.baseHex : applyOoxmlTint(s.baseHex, s.tint),
      note: s.note,
    };
  });

  // Explicit RGB control cell
  sheet.getCell("A7").value = "Explicit RGB Red Control";
  sheet.getCell("B7").value = "#DC2626";
  sheet.getCell("B7").fill = {
    type: "pattern",
    pattern: "solid",
    fgColor: { argb: "FFDC2626" },
  };

  await wb.xlsx.writeFile(path.join(WORKBOOKS_DIR, "theme-colors.xlsx"));

  const manifest = {
    fixtureId: "theme-colors",
    fileName: "theme-colors.xlsx",
    description: "Reference fixture for OOXML theme color mapping and HLS luminance tint resolution.",
    expectedSheets: ["Theme Swatches"],
    totalPopulatedRows: 7,
    expectedLegends: [],
    expectedStyleGroups: [],
    expectedThemeSwatches,
    unsupportedPatterns: [],
    ambiguousPatterns: [],
  };

  fs.writeFileSync(
    path.join(MANIFESTS_DIR, "theme-colors.manifest.json"),
    JSON.stringify(manifest, null, 2)
  );
}

await buildStatusBoard();
await buildFinancialHeatmap();
await buildAmbiguousFormatting();
await buildThemeColors();
console.log("✅ Generated 4 synthetic workbooks and 4 ground-truth manifests.");
