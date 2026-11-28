/**
 * src/ai/buildEvidencePacket.ts
 *
 * Stage 5 (Module 1) — Grounded Evidence Packet Builder.
 *
 * Converts a single validated EvidenceRecord + VisualRegion into a compact,
 * deterministic JSON packet for Gemini Nano or optional Cloud Gemini.
 *
 * Privacy & Grounding Rules:
 * - Accepts ONLY validated WorkbookEvidenceReport (validationPassed === true).
 * - Never includes raw workbook cell values or unrelated/confidential data.
 * - For UNKNOWN regions, provides formatting facts without inventing meaning.
 * - For UNSUPPORTED rules, sets aiExplanationAllowed = false (no AI call).
 * - Enforces a compact max byte size so oversized packets are rejected.
 */

import type { VisualRegion, WorkbookRegionAnalysis } from "../analysis/detectRegions";
import type {
  EvidenceClassification,
  EvidenceRecord,
  WorkbookEvidenceReport,
} from "../analysis/evidenceTypes";
import type { ConditionalFormattingRule, ParsedWorkbook } from "../workbook/workbookTypes";

export const MAX_EVIDENCE_PACKET_BYTES = 4096;

export interface ConditionalRuleSummary {
  ruleId: string;
  type: ConditionalFormattingRule["type"];
  operator?: string;
  formulae?: string[];
  colorScaleStops?: ConditionalFormattingRule["colorScaleStops"];
  unsupportedReason?: string;
}

export interface GroundedEvidencePacket {
  workbookId: string;
  /** Deterministic content hash of the workbook's evidence so two files with the same name never collide in cache. */
  workbookContentHash: string;
  worksheet: string;
  regionId: string;
  range: string;
  cellCount: number;
  formatting: {
    fillColor: string | null;
    fontColor: string | null;
    fontBold: boolean;
    hasUnresolvedColor: boolean;
    numberFormat: string | null;
  };
  classification: EvidenceClassification;
  semanticLabel: string | null;
  legendCellRef: string | null;
  legendText: string | null;
  conditionalRule: ConditionalRuleSummary | null;
  evidenceIds: string[];
  isContradicted: boolean;
  contradictionDetail: string | null;
  isEmphasisOnly: boolean;
  isLegendCell: boolean;
  aiExplanationAllowed: boolean;
  packetByteSize: number;
}

export interface BuildAllPacketsOptions {
  includeEmphasisOnly?: boolean;
  includeLegendCells?: boolean;
  maxPacketBytes?: number;
}

function fnv1aHex(input: string): string {
  let hash = 0x811c9dc5;
  for (let i = 0; i < input.length; i++) {
    hash ^= input.charCodeAt(i);
    hash = Math.imul(hash, 0x01000193);
  }
  return (hash >>> 0).toString(16).padStart(8, "0");
}

/**
 * Computes a deterministic content signature from the workbook's evidence records
 * so different workbooks with identical filenames produce distinct cache keys.
 */
export function computeWorkbookContentHash(report: WorkbookEvidenceReport): string {
  const signature = [
    report.fileName,
    ...report.evidenceRecords.map(
      (r) =>
        `${r.worksheet}|${r.regionId}|${r.range}|${r.styleFingerprint}|${r.classification}|${r.legendCellRef ?? ""}|${r.legendText ?? ""}|${r.conditionalRuleId ?? ""}`
    ),
  ].join("\n");
  return `wb_${fnv1aHex(signature)}`;
}

function findRegion(
  regionAnalysis: WorkbookRegionAnalysis,
  regionId: string
): VisualRegion | undefined {
  for (const ws of regionAnalysis.worksheets) {
    const found = ws.allRegions.find((r) => r.regionId === regionId);
    if (found) return found;
  }
  return undefined;
}

function findConditionalRule(
  workbook: ParsedWorkbook | undefined,
  worksheetName: string,
  ruleId: string | undefined
): ConditionalFormattingRule | undefined {
  if (!workbook || !ruleId) return undefined;
  const ws = workbook.worksheets.find((w) => w.name === worksheetName);
  return ws?.conditionalRules.find((r) => r.id === ruleId);
}

/**
 * Builds a compact, deterministic GroundedEvidencePacket for a single region.
 * Throws if the WorkbookEvidenceReport failed validation, if the region is missing,
 * or if the serialized packet exceeds maxPacketBytes.
 */
export function buildEvidencePacket(
  report: WorkbookEvidenceReport,
  regionAnalysis: WorkbookRegionAnalysis,
  regionId: string,
  workbook?: ParsedWorkbook,
  maxPacketBytes: number = MAX_EVIDENCE_PACKET_BYTES
): GroundedEvidencePacket {
  if (!report.validationPassed) {
    throw new Error(
      `Cannot build grounded evidence packet from an unvalidated report: ${report.validationErrors.join("; ")}`
    );
  }

  const record: EvidenceRecord | undefined = report.evidenceRecords.find(
    (r) => r.regionId === regionId
  );
  if (!record) {
    throw new Error(`EvidenceRecord not found for regionId "${regionId}".`);
  }

  const region = findRegion(regionAnalysis, regionId);
  if (!region) {
    throw new Error(`VisualRegion not found for regionId "${regionId}".`);
  }

  const cfRule = findConditionalRule(
    workbook,
    record.worksheet,
    record.conditionalRuleId
  );

  const conditionalRule: ConditionalRuleSummary | null = record.conditionalRuleId
    ? {
        ruleId: record.conditionalRuleId,
        type:
          cfRule?.type ??
          (region.sourceType === "conditional_colorScale"
            ? "colorScale"
            : region.sourceType === "conditional_unsupported"
              ? "expression"
              : "cellIs"),
        ...(cfRule?.operator ? { operator: cfRule.operator } : {}),
        ...(cfRule?.formulae && cfRule.formulae.length > 0
          ? { formulae: cfRule.formulae }
          : {}),
        ...(region.colorScaleStops
          ? { colorScaleStops: region.colorScaleStops }
          : {}),
        ...(region.unsupportedReason
          ? { unsupportedReason: region.unsupportedReason }
          : {}),
      }
    : null;

  const basePacket = {
    workbookId: report.fileName,
    workbookContentHash: computeWorkbookContentHash(report),
    worksheet: record.worksheet,
    regionId: record.regionId,
    range: record.range,
    cellCount: region.cellCount,
    formatting: {
      fillColor: region.fillColor,
      fontColor: region.fontColor,
      fontBold: region.fontBold,
      hasUnresolvedColor: region.hasUnresolvedColor,
      numberFormat: region.properties?.numberFormat ?? null,
    },
    classification: record.classification,
    semanticLabel: record.semanticLabel,
    legendCellRef: record.legendCellRef ?? null,
    legendText: record.legendText ?? null,
    conditionalRule,
    evidenceIds: [record.evidenceId],
    isContradicted: record.isContradicted,
    contradictionDetail: record.contradictionDetail ?? null,
    isEmphasisOnly: Boolean(record.isEmphasisOnly),
    isLegendCell: Boolean(record.isLegendCell),
    aiExplanationAllowed: record.classification !== "UNSUPPORTED",
  };

  const serialized = JSON.stringify(basePacket);
  const packetByteSize = new TextEncoder().encode(serialized).length;

  if (packetByteSize > maxPacketBytes) {
    throw new Error(
      `GroundedEvidencePacket for "${regionId}" exceeds max size (${packetByteSize} > ${maxPacketBytes} bytes).`
    );
  }

  return {
    ...basePacket,
    packetByteSize,
  };
}

/**
 * Builds grounded packets for all relevant regions in a validated report.
 * By default skips emphasis-only titles (e.g. bold A1) and legend source cells (e.g. H2)
 * so they do not appear as duplicate findings in main navigation.
 */
export function buildAllEvidencePackets(
  report: WorkbookEvidenceReport,
  regionAnalysis: WorkbookRegionAnalysis,
  workbook?: ParsedWorkbook,
  options?: BuildAllPacketsOptions
): GroundedEvidencePacket[] {
  if (!report.validationPassed) {
    throw new Error(
      `Cannot build grounded evidence packets from an unvalidated report: ${report.validationErrors.join("; ")}`
    );
  }

  if (report.evidenceRecords.length === 0) {
    return [];
  }

  const includeEmphasisOnly = options?.includeEmphasisOnly ?? false;
  const includeLegendCells = options?.includeLegendCells ?? false;
  const maxBytes = options?.maxPacketBytes ?? MAX_EVIDENCE_PACKET_BYTES;

  const packets: GroundedEvidencePacket[] = [];
  for (const rec of report.evidenceRecords) {
    if (!includeEmphasisOnly && rec.isEmphasisOnly) continue;
    if (!includeLegendCells && rec.isLegendCell) continue;
    packets.push(
      buildEvidencePacket(report, regionAnalysis, rec.regionId, workbook, maxBytes)
    );
  }
  return packets;
}
