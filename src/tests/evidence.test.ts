/**
 * src/tests/evidence.test.ts
 *
 * Stage 4 — Legend & Evidence Engine test suite.
 *
 * Tests the full pipeline: Stage 3 region detection → Stage 4 legend discovery
 * → evidence matching → validation, against all 4 workbook fixtures.
 *
 * Key invariants:
 * - status-board.xlsx: 3 EXPLICIT regions per sheet + 1 UNKNOWN isolated range
 * - financial-heatmap.xlsx: 2 RULE_DERIVED (cellIs) + 1 RULE_DERIVED (colorScale) + 1 UNSUPPORTED
 * - ambiguous-formatting.xlsx: ALL regions → UNKNOWN
 * - theme-colors.xlsx: ALL static regions → UNKNOWN
 * - UNSUPPORTED is preserved even when cellCount === 0
 * - Contradicted hex → SUGGESTED (never EXPLICIT)
 * - Wrong-color legend does not match unrelated region
 */

import fs from "node:fs";
import path from "node:path";
import { describe, it, expect } from "vitest";
import ExcelJS from "exceljs";
import { loadWorkbookFromArrayBuffer } from "../workbook/loadWorkbook";
import { detectWorkbookRegions } from "../analysis/detectRegions";
import { buildEvidenceReport } from "../analysis/buildEvidenceReport";
import { validateEvidence } from "../analysis/validateEvidence";
import type { EvidenceRecord } from "../analysis/evidenceTypes";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");

function readWorkbookBuffer(fileName: string): ArrayBuffer {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, fileName));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

// ─── Helper: find a record by range + worksheet ──────────────────────────────
function findRecord(
  records: EvidenceRecord[],
  range: string,
  worksheet?: string
): EvidenceRecord | undefined {
  return records.find(
    (r) => r.range === range && (!worksheet || r.worksheet === worksheet)
  );
}

// ─────────────────────────────────────────────────────────────────────────────
// 1. Status Board
// ─────────────────────────────────────────────────────────────────────────────
describe("Stage 4 — Evidence Engine: status-board.xlsx", () => {
  it("produces EXPLICIT evidence for Engineering Tasks legend-matched regions", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const regionAnalysis = detectWorkbookRegions(wb);
    const report = buildEvidenceReport(wb, { regionAnalysis });

    console.log(
      "[Stage4 Output — status-board.xlsx Engineering Tasks]",
      JSON.stringify(
        report.evidenceRecords
          .filter((r) => r.worksheet === "Engineering Tasks")
          .map((r) => ({
            range: r.range,
            classification: r.classification,
            label: r.semanticLabel,
            legendCell: r.legendCellRef,
          })),
        null,
        2
      )
    );

    expect(report.validationPassed, report.validationErrors.join("; ")).toBe(true);

    // D4:D63 → EXPLICIT, "Critical", legendCell H2
    const critical = findRecord(report.evidenceRecords, "D4:D63", "Engineering Tasks");
    expect(critical).toBeDefined();
    expect(critical!.classification).toBe("EXPLICIT");
    expect(critical!.semanticLabel).toBe("Critical");
    expect(critical!.legendCellRef).toBe("H2");
    expect(critical!.legendText).toMatch(/Red\s*=\s*Critical/i);
    expect(critical!.isContradicted).toBe(false);

    // D64:D143 → EXPLICIT, "Pending", legendCell H3
    const pending = findRecord(report.evidenceRecords, "D64:D143", "Engineering Tasks");
    expect(pending).toBeDefined();
    expect(pending!.classification).toBe("EXPLICIT");
    expect(pending!.semanticLabel).toBe("Pending");
    expect(pending!.legendCellRef).toBe("H3");

    // D144:D223 → EXPLICIT, "Completed", legendCell H4
    const completed = findRecord(report.evidenceRecords, "D144:D223", "Engineering Tasks");
    expect(completed).toBeDefined();
    expect(completed!.classification).toBe("EXPLICIT");
    expect(completed!.semanticLabel).toBe("Completed");
    expect(completed!.legendCellRef).toBe("H4");
  });

  it("produces UNKNOWN for the isolated orange range F40:F42 (no legend)", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const report = buildEvidenceReport(wb);

    const isolated = findRecord(report.evidenceRecords, "F40:F42", "Engineering Tasks");
    expect(isolated).toBeDefined();
    expect(isolated!.classification).toBe("UNKNOWN");
    expect(isolated!.semanticLabel).toBeNull();
    expect(isolated!.legendCellRef).toBeUndefined();
  });

  it("produces EXPLICIT evidence for Operations & QA legend-matched regions", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const report = buildEvidenceReport(wb);

    // D4:D28 → EXPLICIT, "Critical", legendCell G2
    const opsRed = findRecord(report.evidenceRecords, "D4:D28", "Operations & QA");
    expect(opsRed).toBeDefined();
    expect(opsRed!.classification).toBe("EXPLICIT");
    expect(opsRed!.semanticLabel).toBe("Critical");
    expect(opsRed!.legendCellRef).toBe("G2");

    // D29:D103 → EXPLICIT, "Completed", legendCell G3
    const opsGreen = findRecord(report.evidenceRecords, "D29:D103", "Operations & QA");
    expect(opsGreen).toBeDefined();
    expect(opsGreen!.classification).toBe("EXPLICIT");
    expect(opsGreen!.semanticLabel).toBe("Completed");
    expect(opsGreen!.legendCellRef).toBe("G3");
  });

  it("legend cells themselves are not classified as data regions", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const regionAnalysis = detectWorkbookRegions(wb);
    const report = buildEvidenceReport(wb, { regionAnalysis });

    // H2 is a legend cell — it has a styleRegion but its evidence record must NOT
    // carry classification EXPLICIT based on itself being matched as a data region.
    // The legend cell IS a region (single cell), so it will appear as UNKNOWN
    // (no other legend references H2 as a data target).
    const h2Record = findRecord(report.evidenceRecords, "H2", "Engineering Tasks");
    // H2 region exists; it should NOT carry a data classification pointing to itself
    if (h2Record) {
      // Its own legendCellRef, if present, must not equal "H2" (self-match)
      expect(h2Record.legendCellRef).not.toBe("H2");
    }
  });

  it("validation passes for status-board.xlsx", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const report = buildEvidenceReport(wb);
    expect(report.validationPassed, report.validationErrors.join("; ")).toBe(true);
    expect(report.validationErrors).toHaveLength(0);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// 2. Financial Heatmap
// ─────────────────────────────────────────────────────────────────────────────
describe("Stage 4 — Evidence Engine: financial-heatmap.xlsx", () => {
  it("classifies cellIs regions as RULE_DERIVED", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);

    console.log(
      "[Stage4 Output — financial-heatmap.xlsx]",
      JSON.stringify(
        report.evidenceRecords.map((r) => ({
          range: r.range,
          classification: r.classification,
          ruleId: r.conditionalRuleId,
          method: r.detectionMethod,
          warnings: r.warnings,
        })),
        null,
        2
      )
    );

    // D4:D13 → RULE_DERIVED (cellIs < 0)
    const neg = findRecord(report.evidenceRecords, "D4:D13", "Quarterly Variance");
    expect(neg).toBeDefined();
    expect(neg!.classification).toBe("RULE_DERIVED");
    expect(neg!.detectionMethod).toBe("cf_cellIs");
    expect(neg!.conditionalRuleId).toBeTruthy();

    // D24:D33 → RULE_DERIVED (cellIs >= 10000)
    const fav = findRecord(report.evidenceRecords, "D24:D33", "Quarterly Variance");
    expect(fav).toBeDefined();
    expect(fav!.classification).toBe("RULE_DERIVED");
    expect(fav!.detectionMethod).toBe("cf_cellIs");
  });

  it("classifies colorScale region as RULE_DERIVED", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);

    // E4:E33 → RULE_DERIVED (colorScale) — there may also be a static region for the same range
    const cs = report.evidenceRecords.find(
      (r) => r.range === "E4:E33" &&
             r.worksheet === "Quarterly Variance" &&
             r.detectionMethod === "cf_colorScale"
    );
    expect(cs).toBeDefined();
    expect(cs!.classification).toBe("RULE_DERIVED");
    expect(cs!.detectionMethod).toBe("cf_colorScale");
    expect(cs!.conditionalRuleId).toBeTruthy();
  });

  it("preserves UNSUPPORTED for F4:F33 even with 0 evaluated cells", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);

    // F4:F33 → UNSUPPORTED (expression rule)
    const unsup = findRecord(report.evidenceRecords, "F4:F33", "Quarterly Variance");
    expect(unsup).toBeDefined();
    expect(unsup!.classification).toBe("UNSUPPORTED");
    expect(unsup!.detectionMethod).toBe("none");
    expect(unsup!.semanticLabel).toBeNull();
    expect(unsup!.conditionalRuleId).toBeTruthy();
    // UNSUPPORTED must carry warning explaining the preservation
    expect(unsup!.warnings.length).toBeGreaterThan(0);
    expect(unsup!.warnings[0]).toMatch(/unsupported/i);
  });

  it("validation passes for financial-heatmap.xlsx", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);
    expect(report.validationPassed, report.validationErrors.join("; ")).toBe(true);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// 3. Ambiguous Formatting — all UNKNOWN
// ─────────────────────────────────────────────────────────────────────────────
describe("Stage 4 — Evidence Engine: ambiguous-formatting.xlsx", () => {
  it("classifies all regions as UNKNOWN (no legend present)", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("ambiguous-formatting.xlsx"),
      "ambiguous-formatting.xlsx"
    );
    const report = buildEvidenceReport(wb);

    console.log(
      "[Stage4 Output — ambiguous-formatting.xlsx]",
      JSON.stringify(
        report.evidenceRecords.map((r) => ({
          range: r.range,
          classification: r.classification,
          label: r.semanticLabel,
        })),
        null,
        2
      )
    );

    expect(report.evidenceRecords.length).toBeGreaterThan(0);

    // Every record must be UNKNOWN — no semantic labels
    for (const rec of report.evidenceRecords) {
      expect(rec.classification).toBe("UNKNOWN");
      expect(rec.semanticLabel).toBeNull();
      expect(rec.legendCellRef).toBeUndefined();
    }

    // No legend candidates should be found
    expect(report.legendCandidates).toHaveLength(0);

    expect(report.validationPassed, report.validationErrors.join("; ")).toBe(true);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// 4. Theme Colors — all UNKNOWN
// ─────────────────────────────────────────────────────────────────────────────
describe("Stage 4 — Evidence Engine: theme-colors.xlsx", () => {
  it("classifies all static regions as UNKNOWN (no legend text in workbook)", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("theme-colors.xlsx"),
      "theme-colors.xlsx"
    );
    const report = buildEvidenceReport(wb);

    console.log(
      "[Stage4 Output — theme-colors.xlsx]",
      JSON.stringify(
        report.evidenceRecords.map((r) => ({
          range: r.range,
          classification: r.classification,
          fill: r.matchedFillHex,
        })),
        null,
        2
      )
    );

    // All static regions → UNKNOWN
    for (const rec of report.evidenceRecords) {
      expect(rec.classification).toBe("UNKNOWN");
      expect(rec.semanticLabel).toBeNull();
    }

    expect(report.validationPassed, report.validationErrors.join("; ")).toBe(true);
  });
});

// ─────────────────────────────────────────────────────────────────────────────
// 5. Edge cases
// ─────────────────────────────────────────────────────────────────────────────
describe("Stage 4 — Evidence Engine: edge cases", () => {
  it("UNSUPPORTED classification cannot be reclassified as RULE_DERIVED", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);

    const unsupRecords = report.evidenceRecords.filter(
      (r) => r.classification === "UNSUPPORTED"
    );
    expect(unsupRecords.length).toBeGreaterThan(0);

    for (const r of unsupRecords) {
      expect(r.classification).not.toBe("RULE_DERIVED");
    }
  });

  it("every EXPLICIT record has a legendCellRef", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("status-board.xlsx"),
      "status-board.xlsx"
    );
    const report = buildEvidenceReport(wb);

    const explicit = report.evidenceRecords.filter(
      (r) => r.classification === "EXPLICIT"
    );
    expect(explicit.length).toBeGreaterThan(0);
    for (const r of explicit) {
      expect(r.legendCellRef).toBeTruthy();
      expect(r.isContradicted).toBe(false);
    }
  });

  it("every RULE_DERIVED record has a conditionalRuleId", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const report = buildEvidenceReport(wb);

    const ruleDerived = report.evidenceRecords.filter(
      (r) => r.classification === "RULE_DERIVED"
    );
    expect(ruleDerived.length).toBeGreaterThan(0);
    for (const r of ruleDerived) {
      expect(r.conditionalRuleId).toBeTruthy();
    }
  });

  it("UNKNOWN records have null semanticLabel and no legendCellRef", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("ambiguous-formatting.xlsx"),
      "ambiguous-formatting.xlsx"
    );
    const report = buildEvidenceReport(wb);

    const unknown = report.evidenceRecords.filter(
      (r) => r.classification === "UNKNOWN"
    );
    expect(unknown.length).toBeGreaterThan(0);
    for (const r of unknown) {
      expect(r.semanticLabel).toBeNull();
      expect(r.legendCellRef).toBeUndefined();
    }
  });

  it("evidence IDs are unique across all records", async () => {
    for (const fileName of [
      "status-board.xlsx",
      "financial-heatmap.xlsx",
      "ambiguous-formatting.xlsx",
      "theme-colors.xlsx",
    ]) {
      const wb = await loadWorkbookFromArrayBuffer(
        readWorkbookBuffer(fileName),
        fileName
      );
      const report = buildEvidenceReport(wb);
      const ids = report.evidenceRecords.map((r) => r.evidenceId);
      const unique = new Set(ids);
      expect(unique.size).toBe(ids.length);
    }
  });

  it("all 4 workbooks pass validation", async () => {
    const fileNames = [
      "status-board.xlsx",
      "financial-heatmap.xlsx",
      "ambiguous-formatting.xlsx",
      "theme-colors.xlsx",
    ];
    for (const fileName of fileNames) {
      const wb = await loadWorkbookFromArrayBuffer(
        readWorkbookBuffer(fileName),
        fileName
      );
      const report = buildEvidenceReport(wb);
      expect(
        report.validationPassed,
        `${fileName}: ${report.validationErrors.join("; ")}`
      ).toBe(true);
    }
  });

  it("rejects wrong-color legends (e.g. 'Blue = Critical' on a red region)", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Sheet1");
    ws.getCell("H2").value = "Blue = Critical";
    ws.getCell("H2").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFCA5A5" },
    };
    for (let r = 4; r <= 8; r++) {
      ws.getCell(`D${r}`).value = "Blocked";
      ws.getCell(`D${r}`).fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFCA5A5" },
      };
    }

    const buf = await wb.xlsx.writeBuffer();
    const parsed = await loadWorkbookFromArrayBuffer(
      buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer,
      "wrong-color.xlsx"
    );
    const report = buildEvidenceReport(parsed);

    const dataRec = findRecord(report.evidenceRecords, "D4:D8", "Sheet1");
    expect(dataRec).toBeDefined();
    expect(dataRec!.classification).toBe("UNKNOWN");
    expect(dataRec!.semanticLabel).toBeNull();
  });

  it("flags contradictory legends on the same hex as SUGGESTED (never EXPLICIT)", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Sheet1");
    ws.getCell("H2").value = "Red = Critical";
    ws.getCell("H2").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFCA5A5" },
    };
    ws.getCell("H3").value = "Red = Blocked";
    ws.getCell("H3").fill = {
      type: "pattern",
      pattern: "solid",
      fgColor: { argb: "FFFCA5A5" },
    };
    for (let r = 4; r <= 8; r++) {
      ws.getCell(`D${r}`).value = "Alert";
      ws.getCell(`D${r}`).fill = {
        type: "pattern",
        pattern: "solid",
        fgColor: { argb: "FFFCA5A5" },
      };
    }

    const buf = await wb.xlsx.writeBuffer();
    const parsed = await loadWorkbookFromArrayBuffer(
      buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer,
      "contradiction.xlsx"
    );
    const report = buildEvidenceReport(parsed);

    const dataRec = findRecord(report.evidenceRecords, "D4:D8", "Sheet1");
    expect(dataRec).toBeDefined();
    expect(dataRec!.classification).toBe("SUGGESTED");
    expect(dataRec!.isContradicted).toBe(true);
    expect(dataRec!.semanticLabel).toBeNull();
    expect(report.validationPassed).toBe(true);
  });

  it("validator rejects invalid legendCellRef and promoted UNSUPPORTED records", async () => {
    const wb = await loadWorkbookFromArrayBuffer(
      readWorkbookBuffer("financial-heatmap.xlsx"),
      "financial-heatmap.xlsx"
    );
    const regionAnalysis = detectWorkbookRegions(wb);
    const allRegions = regionAnalysis.worksheets.flatMap((w) => w.allRegions);
    const report = buildEvidenceReport(wb, { regionAnalysis });

    // Tamper 1: invalid cell ref
    const badCellRecord: EvidenceRecord = {
      ...report.evidenceRecords[0],
      classification: "EXPLICIT",
      legendCellRef: "ZZ9999",
      isContradicted: false,
    };
    const res1 = validateEvidence([badCellRecord], allRegions, wb);
    expect(res1.validationPassed).toBe(false);
    expect(res1.validationErrors.some((e) => e.includes("ZZ9999"))).toBe(true);

    // Tamper 2: promote UNSUPPORTED to RULE_DERIVED
    const unsupRec = report.evidenceRecords.find(
      (r) => r.classification === "UNSUPPORTED"
    )!;
    const promoted: EvidenceRecord = {
      ...unsupRec,
      classification: "RULE_DERIVED",
    };
    const res2 = validateEvidence([promoted], allRegions, wb);
    expect(res2.validationPassed).toBe(false);
    expect(res2.validationErrors.some((e) => e.includes("UNSUPPORTED"))).toBe(true);
  });
});
