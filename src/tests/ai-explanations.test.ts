/**
 * src/tests/ai-explanations.test.ts
 *
 * Stage 5 — AI Explanation & Grounded Evidence Packet Builder test suite.
 *
 * Uses mocked model responses for deterministic unit testing of:
 * - Grounded packet generation across all 4 workbooks
 * - emphasis_only and isLegendCell refinement
 * - Missing/invalid evidence & oversized/empty packets
 * - Prompt generation for EXPLICIT, RULE_DERIVED, SUGGESTED, UNKNOWN + UNSUPPORTED refusal
 * - Structured response parsing & deterministic explanation validation
 * - Invalid AI evidence references & attempted status promotions
 * - Cache correctness & Private vs Cloud mode separation
 */

import fs from "node:fs";
import path from "node:path";
import { beforeEach, describe, expect, it, vi } from "vitest";
import ExcelJS from "exceljs";
import { InferenceSource } from "firebase/ai";
import { loadWorkbookFromArrayBuffer } from "../workbook/loadWorkbook";
import { detectWorkbookRegions } from "../analysis/detectRegions";
import { buildEvidenceReport } from "../analysis/buildEvidenceReport";
import {
  buildAllEvidencePackets,
  buildEvidencePacket,
  type GroundedEvidencePacket,
} from "../ai/buildEvidencePacket";
import { buildExplanationPrompt } from "../ai/prompts";
import {
  parseRawExplanationJson,
  validateExplanation,
} from "../ai/validateExplanation";
import {
  clearExplanationCache,
  explainEvidencePacket,
  getExplanationCacheSize,
  invalidateWorkbookCache,
  type ExplanationModelTransport,
} from "../ai/explainEvidence";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");

function readWorkbookBuffer(fileName: string): ArrayBuffer {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, fileName));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

async function loadAnalyzedWorkbook(fileName: string) {
  const wb = await loadWorkbookFromArrayBuffer(readWorkbookBuffer(fileName), fileName);
  const regionAnalysis = detectWorkbookRegions(wb);
  const report = buildEvidenceReport(wb, { regionAnalysis });
  return { wb, regionAnalysis, report };
}

describe("Stage 5 — Grounded Evidence Packet Builder", () => {
  it("builds compact grounded packets across all 4 workbooks and prints samples", async () => {
    const sb = await loadAnalyzedWorkbook("status-board.xlsx");
    const fh = await loadAnalyzedWorkbook("financial-heatmap.xlsx");
    const af = await loadAnalyzedWorkbook("ambiguous-formatting.xlsx");
    const tc = await loadAnalyzedWorkbook("theme-colors.xlsx");

    const sbPackets = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb);
    const fhPackets = buildAllEvidencePackets(fh.report, fh.regionAnalysis, fh.wb);
    const afPackets = buildAllEvidencePackets(af.report, af.regionAnalysis, af.wb);
    const tcPackets = buildAllEvidencePackets(tc.report, tc.regionAnalysis, tc.wb);

    expect(sbPackets.length).toBeGreaterThan(0);
    expect(fhPackets.length).toBeGreaterThan(0);
    expect(afPackets.length).toBeGreaterThan(0);
    expect(tcPackets.length).toBeGreaterThan(0);

    const sbSample = sbPackets.find((p) => p.range === "D4:D63" && p.worksheet === "Engineering Tasks")!;
    const fhSample = fhPackets.find((p) => p.range === "D4:D13" && p.classification === "RULE_DERIVED")!;
    const fhUnsup = fhPackets.find((p) => p.range === "F4:F33" && p.classification === "UNSUPPORTED")!;
    const afSample = afPackets.find((p) => p.range === "C4:C7")!;
    const tcSample = tcPackets.find((p) => p.range === "B2")!;

    expect(sbSample).toMatchObject({
      classification: "EXPLICIT",
      cellCount: 60,
      legendCellRef: "H2",
      aiExplanationAllowed: true,
    });
    expect(fhSample.conditionalRule?.type).toBe("cellIs");
    expect(fhUnsup.aiExplanationAllowed).toBe(false);
    expect(afSample.classification).toBe("UNKNOWN");
    expect(afSample.semanticLabel).toBeNull();
    expect(tcSample.classification).toBe("UNKNOWN");

    console.log(
      "[Stage5 Grounded Packets Sample]",
      JSON.stringify(
        {
          statusBoard: sbSample,
          financialHeatmapRule: fhSample,
          financialHeatmapUnsupported: fhUnsup,
          ambiguousFormatting: afSample,
          themeColors: tcSample,
        },
        null,
        2
      )
    );
  });

  it("refines emphasis_only (theme-colors A1) and isLegendCell (status-board H2) out of default navigation packets", async () => {
    const tc = await loadAnalyzedWorkbook("theme-colors.xlsx");
    const a1Rec = tc.report.evidenceRecords.find((r) => r.range === "A1")!;
    expect(a1Rec.isEmphasisOnly).toBe(true);

    const tcDefaultPackets = buildAllEvidencePackets(tc.report, tc.regionAnalysis, tc.wb);
    expect(tcDefaultPackets.some((p) => p.range === "A1")).toBe(false);
    const tcAllPackets = buildAllEvidencePackets(tc.report, tc.regionAnalysis, tc.wb, {
      includeEmphasisOnly: true,
    });
    expect(tcAllPackets.some((p) => p.range === "A1")).toBe(true);

    const sb = await loadAnalyzedWorkbook("status-board.xlsx");
    const h2Rec = sb.report.evidenceRecords.find(
      (r) => r.range === "H2" && r.worksheet === "Engineering Tasks"
    )!;
    expect(h2Rec.isLegendCell).toBe(true);

    const sbDefaultPackets = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb);
    expect(
      sbDefaultPackets.some((p) => p.range === "H2" && p.worksheet === "Engineering Tasks")
    ).toBe(false);
  });

  it("rejects unvalidated reports, missing regions, empty reports, and oversized packets", async () => {
    const sb = await loadAnalyzedWorkbook("status-board.xlsx");

    // Unvalidated report
    const invalidReport = {
      ...sb.report,
      validationPassed: false,
      validationErrors: ["Simulated validation failure"],
    };
    expect(() =>
      buildEvidencePacket(invalidReport, sb.regionAnalysis, sb.report.evidenceRecords[0].regionId)
    ).toThrow(/unvalidated report/i);

    // Missing region
    expect(() =>
      buildEvidencePacket(sb.report, sb.regionAnalysis, "region_does_not_exist")
    ).toThrow(/not found/i);

    // Empty report
    const emptyPackets = buildAllEvidencePackets(
      { fileName: "empty.xlsx", evidenceRecords: [], legendCandidates: [], validationPassed: true, validationErrors: [] },
      sb.regionAnalysis
    );
    expect(emptyPackets).toEqual([]);

    // Oversized packet guard
    const validId = sb.report.evidenceRecords.find((r) => r.range === "D4:D63")!.regionId;
    expect(() =>
      buildEvidencePacket(sb.report, sb.regionAnalysis, validId, sb.wb, 100)
    ).toThrow(/exceeds max size/i);
  });
});

describe("Stage 5 — Prompts & Deterministic Explanation Validator", () => {
  beforeEach(() => {
    clearExplanationCache();
  });

  it("builds distinct prompts for EXPLICIT, RULE_DERIVED, SUGGESTED, UNKNOWN and refuses UNSUPPORTED", async () => {
    const sb = await loadAnalyzedWorkbook("status-board.xlsx");
    const fh = await loadAnalyzedWorkbook("financial-heatmap.xlsx");

    const explicitPkt = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb).find(
      (p) => p.classification === "EXPLICIT"
    )!;
    const rulePkt = buildAllEvidencePackets(fh.report, fh.regionAnalysis, fh.wb).find(
      (p) => p.classification === "RULE_DERIVED"
    )!;
    const unknownPkt = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb).find(
      (p) => p.classification === "UNKNOWN"
    )!;
    const unsupPkt = buildAllEvidencePackets(fh.report, fh.regionAnalysis, fh.wb).find(
      (p) => p.classification === "UNSUPPORTED"
    )!;

    const suggestedPkt: GroundedEvidencePacket = {
      ...unknownPkt,
      classification: "SUGGESTED",
      isContradicted: true,
      contradictionDetail: "Red matched Critical vs Blocked",
    };

    expect(buildExplanationPrompt(explicitPkt)).toContain("CLASSIFICATION: EXPLICIT");
    expect(buildExplanationPrompt(rulePkt)).toContain("CLASSIFICATION: RULE_DERIVED");
    expect(buildExplanationPrompt(suggestedPkt)).toContain("CLASSIFICATION: SUGGESTED");
    expect(buildExplanationPrompt(unknownPkt)).toContain("CLASSIFICATION: UNKNOWN");
    expect(buildExplanationPrompt(explicitPkt)).toContain("<untrusted_workbook_data>");

    expect(() => buildExplanationPrompt(unsupPkt)).toThrow(/UNSUPPORTED/i);
  });

  it("parses fenced JSON and rejects invalid evidence references or status promotions", async () => {
    const sb = await loadAnalyzedWorkbook("status-board.xlsx");
    const fh = await loadAnalyzedWorkbook("financial-heatmap.xlsx");

    const unknownPkt = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb).find(
      (p) => p.classification === "UNKNOWN"
    )!;

    // Fenced JSON parsing
    const fenced = parseRawExplanationJson(
      '```json\n{"regionId":"' +
        unknownPkt.regionId +
        '","evidenceStatus":"UNKNOWN","shortDescription":"Orange fill","detailedDescription":"3 cells orange.","spokenDescription":"3 orange cells.","supportingEvidenceIds":["' +
        unknownPkt.evidenceIds[0] +
        '"],"uncertaintyNote":"No legend"}\n```'
    );
    const validRes = validateExplanation(fenced, unknownPkt, sb.report);
    expect(validRes.valid).toBe(true);
    expect(validRes.verificationStatus).toBe("STRUCTURALLY_VALIDATED");

    // Attempted status promotion: UNKNOWN -> EXPLICIT
    const promotedRes = validateExplanation(
      { ...fenced, evidenceStatus: "EXPLICIT" },
      unknownPkt,
      sb.report
    );
    expect(promotedRes.valid).toBe(false);
    expect(promotedRes.verificationStatus).toBe("UNVERIFIED_FALLBACK");
    expect(promotedRes.classification).toBe("UNKNOWN");
    expect(promotedRes.validationErrors.some((e) => /promotion rejected/i.test(e))).toBe(true);

    // Invalid evidenceId reference
    const badRefRes = validateExplanation(
      { ...fenced, supportingEvidenceIds: ["ev_fake_999"] },
      unknownPkt,
      sb.report
    );
    expect(badRefRes.valid).toBe(false);
    expect(badRefRes.verificationStatus).toBe("UNVERIFIED_FALLBACK");
    expect(badRefRes.validationErrors.some((e) => /ev_fake_999/.test(e))).toBe(true);

    // Attempted UNSUPPORTED reinterpretation
    const unsupPkt = buildAllEvidencePackets(fh.report, fh.regionAnalysis, fh.wb).find(
      (p) => p.classification === "UNSUPPORTED"
    )!;
    const unsupRes = validateExplanation(
      {
        regionId: unsupPkt.regionId,
        evidenceStatus: "RULE_DERIVED",
        shortDescription: "Audit flag",
        detailedDescription: "Invented meaning",
        spokenDescription: "Audit flag",
        supportingEvidenceIds: unsupPkt.evidenceIds,
        uncertaintyNote: null,
      },
      unsupPkt,
      fh.report
    );
    expect(unsupRes.verificationStatus).toBe("DETERMINISTIC_UNSUPPORTED");
    expect(unsupRes.classification).toBe("UNSUPPORTED");
    expect(unsupRes.validationErrors.some((e) => /UNSUPPORTED/i.test(e))).toBe(true);
  });

  it("validates SUGGESTED contradicted workbook and blocks promotion to EXPLICIT", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Sheet1");
    ws.getCell("H2").value = "Red = Critical";
    ws.getCell("H2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    ws.getCell("H3").value = "Red = Blocked";
    ws.getCell("H3").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    for (let r = 4; r <= 8; r++) {
      ws.getCell(`D${r}`).value = "Alert";
      ws.getCell(`D${r}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    }
    const buf = await wb.xlsx.writeBuffer();
    const parsed = await loadWorkbookFromArrayBuffer(
      buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer,
      "contradiction.xlsx"
    );
    const regionAnalysis = detectWorkbookRegions(parsed);
    const report = buildEvidenceReport(parsed, { regionAnalysis });
    const pkt = buildAllEvidencePackets(report, regionAnalysis, parsed).find(
      (p) => p.range === "D4:D8"
    )!;
    expect(pkt.classification).toBe("SUGGESTED");

    const promotionAttempt = validateExplanation(
      {
        regionId: pkt.regionId,
        evidenceStatus: "EXPLICIT",
        shortDescription: "Critical",
        detailedDescription: "Critical cells",
        spokenDescription: "Critical cells",
        supportingEvidenceIds: pkt.evidenceIds,
        uncertaintyNote: null,
      },
      pkt,
      report
    );
    expect(promotionAttempt.valid).toBe(false);
    expect(promotionAttempt.classification).toBe("SUGGESTED");
    expect(promotionAttempt.validationErrors.some((e) => /promotion rejected/i.test(e))).toBe(true);
  });
});

describe("Stage 5 — explainEvidencePacket Caching & Mode Separation", () => {
  beforeEach(() => {
    clearExplanationCache();
  });

  it("caches verified explanations per region and mode, and enforces private/cloud separation", async () => {
    const sb = await loadAnalyzedWorkbook("status-board.xlsx");
    const fh = await loadAnalyzedWorkbook("financial-heatmap.xlsx");
    const pkt = buildAllEvidencePackets(sb.report, sb.regionAnalysis, sb.wb).find(
      (p) => p.range === "D4:D63" && p.worksheet === "Engineering Tasks"
    )!;

    const generateSpy = vi.fn(async (_prompt: string, mode: "private" | "cloud") => ({
      rawText: JSON.stringify({
        regionId: pkt.regionId,
        evidenceStatus: "EXPLICIT",
        shortDescription: "60 Critical cells in Engineering Tasks!D4:D63",
        detailedDescription:
          "Engineering Tasks!D4:D63 has 60 red cells matching legend H2 (Red = Critical).",
        spokenDescription:
          "60 cells in Engineering Tasks D4 to D63 are marked Critical per legend H2.",
        supportingEvidenceIds: pkt.evidenceIds,
        uncertaintyNote: null,
      }),
      inferenceSource:
        mode === "private" ? InferenceSource.ON_DEVICE : InferenceSource.IN_CLOUD,
      initializationSeconds: mode === "private" ? 0.02 : 0,
      inferenceSeconds: mode === "private" ? 1.5 : 0.4,
    }));

    const mockTransport: ExplanationModelTransport = { generate: generateSpy };

    // 1. Private mode call (cache miss)
    const r1 = await explainEvidencePacket(pkt, sb.report, {
      mode: "private",
      transport: mockTransport,
    });
    expect(r1.fromCache).toBe(false);
    expect(r1.inferenceSource).toBe(InferenceSource.ON_DEVICE);
    expect(r1.explanation.verificationStatus).toBe("STRUCTURALLY_VALIDATED");
    expect(getExplanationCacheSize()).toBe(1);

    // 2. Private mode repeat (cache hit — transport not called again)
    const r2 = await explainEvidencePacket(pkt, sb.report, {
      mode: "private",
      transport: mockTransport,
    });
    expect(r2.fromCache).toBe(true);
    expect(generateSpy).toHaveBeenCalledTimes(1);

    // 3. Cloud mode without consent must throw
    await expect(
      explainEvidencePacket(pkt, sb.report, {
        mode: "cloud",
        cloudConsent: false,
        transport: mockTransport,
      })
    ).rejects.toThrow(/explicit user consent/i);

    // 4. Cloud mode with explicit consent succeeds separately and caches separately
    const r3 = await explainEvidencePacket(pkt, sb.report, {
      mode: "cloud",
      cloudConsent: true,
      transport: mockTransport,
    });
    expect(r3.fromCache).toBe(false);
    expect(r3.inferenceSource).toBe(InferenceSource.IN_CLOUD);
    expect(generateSpy).toHaveBeenCalledTimes(2);
    expect(getExplanationCacheSize()).toBe(2);

    // 5. Private mode rejects cloud inferenceSource (no silent fallback)
    const badTransport: ExplanationModelTransport = {
      generate: async () => ({
        rawText: "{}",
        inferenceSource: InferenceSource.IN_CLOUD,
        initializationSeconds: 0,
        inferenceSeconds: 0.2,
      }),
    };
    await expect(
      explainEvidencePacket(pkt, sb.report, {
        mode: "private",
        bypassCache: true,
        transport: badTransport,
      })
    ).rejects.toThrow(/Private mode violation/i);

    // 6. UNSUPPORTED never calls transport
    const unsupPkt = buildAllEvidencePackets(fh.report, fh.regionAnalysis, fh.wb).find(
      (p) => p.classification === "UNSUPPORTED"
    )!;
    const unsupRes = await explainEvidencePacket(unsupPkt, fh.report, {
      mode: "private",
      transport: mockTransport,
    });
    expect(unsupRes.inferenceSource).toBe("deterministic");
    expect(unsupRes.explanation.verificationStatus).toBe("DETERMINISTIC_UNSUPPORTED");
    expect(generateSpy).toHaveBeenCalledTimes(2);
  });

  it("prevents cache collisions between two different workbooks with the same filename and supports invalidation", async () => {
    const makeWb = async (fillArgb: string, legend: string) => {
      const wb = new ExcelJS.Workbook();
      const ws = wb.addWorksheet("Sheet1");
      ws.getCell("H2").value = legend;
      ws.getCell("H2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillArgb } };
      for (let r = 4; r <= 8; r++) {
        ws.getCell(`D${r}`).value = "Item";
        ws.getCell(`D${r}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: fillArgb } };
      }
      const buf = await wb.xlsx.writeBuffer();
      const parsed = await loadWorkbookFromArrayBuffer(
        buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer,
        "shared-name.xlsx"
      );
      const regionAnalysis = detectWorkbookRegions(parsed);
      const report = buildEvidenceReport(parsed, { regionAnalysis });
      const pkt = buildAllEvidencePackets(report, regionAnalysis, parsed).find(
        (p) => p.range === "D4:D8"
      )!;
      return { report, pkt };
    };

    const wbA = await makeWb("FFFCA5A5", "Red = Critical");
    const wbB = await makeWb("FF86EFAC", "Green = Completed");

    expect(wbA.pkt.workbookId).toBe("shared-name.xlsx");
    expect(wbB.pkt.workbookId).toBe("shared-name.xlsx");
    expect(wbA.pkt.workbookContentHash).not.toBe(wbB.pkt.workbookContentHash);

    const spy = vi.fn(async (prompt: string) => {
      const isRed = prompt.includes("Critical");
      const targetPkt = isRed ? wbA.pkt : wbB.pkt;
      return {
        rawText: JSON.stringify({
          regionId: targetPkt.regionId,
          evidenceStatus: "EXPLICIT",
          shortDescription: isRed ? "Critical red cells" : "Completed green cells",
          detailedDescription: isRed ? "Red cells = Critical" : "Green cells = Completed",
          spokenDescription: isRed ? "Critical" : "Completed",
          supportingEvidenceIds: targetPkt.evidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource: InferenceSource.ON_DEVICE,
        initializationSeconds: 0.01,
        inferenceSeconds: 0.2,
      };
    });

    const resA = await explainEvidencePacket(wbA.pkt, wbA.report, {
      mode: "private",
      transport: { generate: spy },
    });
    const resB = await explainEvidencePacket(wbB.pkt, wbB.report, {
      mode: "private",
      transport: { generate: spy },
    });

    expect(resA.fromCache).toBe(false);
    expect(resB.fromCache).toBe(false);
    expect(resA.explanation.shortDescription).toBe("Critical red cells");
    expect(resB.explanation.shortDescription).toBe("Completed green cells");
    expect(spy).toHaveBeenCalledTimes(2);
    expect(getExplanationCacheSize()).toBe(2);

    // Invalidating wbA removes only wbA's cached entry
    const removed = invalidateWorkbookCache(wbA.pkt.workbookContentHash);
    expect(removed).toBe(1);
    expect(getExplanationCacheSize()).toBe(1);
  });
});
