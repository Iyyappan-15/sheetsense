/**
 * src/analysis/matchEvidence.ts
 *
 * Stage 4 — Evidence matching.
 *
 * Maps each VisualRegion to an EvidenceRecord using LegendCandidates and
 * CF rule metadata. Purely deterministic — no AI calls.
 *
 * Classification rules:
 * - conditional_cellIs / conditional_colorScale + SUPPORTED → RULE_DERIVED
 * - conditional_unsupported → UNSUPPORTED (preserved even if 0 cells)
 * - static_style with exactly one matching non-contradicted legend → EXPLICIT
 * - static_style with a matching legend on a contradicted hex → SUGGESTED
 * - static_style with no legend match → UNKNOWN
 */

import type { VisualRegion } from "./detectRegions";
import type {
  EvidenceClassification,
  EvidenceRecord,
  LegendCandidate,
  LegendDiscoveryResult,
} from "./evidenceTypes";

function buildEvidenceId(regionId: string): string {
  return `ev_${regionId}`;
}

/**
 * Matches a single static_style VisualRegion against available legend candidates.
 */
function matchStaticRegion(
  region: VisualRegion,
  candidates: LegendCandidate[],
  contradictedHexSet: Set<string>
): EvidenceRecord {
  const fillHex = region.fillColor?.toUpperCase() ?? null;

  // Find candidates whose matchedFillHex equals this region's fill color,
  // excluding self-matches where the candidate's legendCellRef is part of this region.
  const matchingCandidates = fillHex
    ? candidates.filter(
        (c) =>
          c.worksheet === region.worksheet &&
          c.matchedFillHex?.toUpperCase() === fillHex &&
          !region.cellAddresses.includes(c.legendCellRef)
      )
    : [];

  const warnings: string[] = [];

  if (region.hasUnresolvedColor) {
    warnings.push(
      `Region ${region.regionId} has an unresolved color; legend matching may be inaccurate.`
    );
  }

  if (matchingCandidates.length === 0) {
    return {
      evidenceId: buildEvidenceId(region.regionId),
      regionId: region.regionId,
      worksheet: region.worksheet,
      sheetId: region.sheetId,
      range: region.range,
      classification: "UNKNOWN",
      semanticLabel: null,
      styleFingerprint: region.styleFingerprint,
      detectionMethod: "none",
      matchedFillHex: fillHex,
      isContradicted: false,
      warnings,
    };
  }

  // Check for contradictions on this hex
  const isContradicted = fillHex ? contradictedHexSet.has(fillHex) : false;

  if (isContradicted) {
    const labels = matchingCandidates.map((c) => c.semanticLabel).join(" vs ");
    return {
      evidenceId: buildEvidenceId(region.regionId),
      regionId: region.regionId,
      worksheet: region.worksheet,
      sheetId: region.sheetId,
      range: region.range,
      classification: "SUGGESTED",
      semanticLabel: null,
      legendCellRef: matchingCandidates[0].legendCellRef,
      legendText: matchingCandidates[0].legendText,
      styleFingerprint: region.styleFingerprint,
      detectionMethod: matchingCandidates[0].detectionMethod,
      matchedFillHex: fillHex,
      isContradicted: true,
      contradictionDetail: `Same fill hex (${fillHex}) matched to multiple labels: ${labels}`,
      warnings,
    };
  }

  // Single unambiguous match → EXPLICIT
  const best = matchingCandidates[0];
  return {
    evidenceId: buildEvidenceId(region.regionId),
    regionId: region.regionId,
    worksheet: region.worksheet,
    sheetId: region.sheetId,
    range: region.range,
    classification: "EXPLICIT",
    semanticLabel: best.semanticLabel,
    legendCellRef: best.legendCellRef,
    legendText: best.legendText,
    styleFingerprint: region.styleFingerprint,
    detectionMethod: best.detectionMethod,
    matchedFillHex: fillHex,
    isContradicted: false,
    warnings,
  };
}

/**
 * Builds an EvidenceRecord for a conditional-formatting region.
 */
function matchConditionalRegion(region: VisualRegion): EvidenceRecord {
  const warnings: string[] = [];

  if (region.sourceType === "conditional_unsupported") {
    // MUST be preserved even when cellCount === 0
    if (region.cellCount === 0) {
      warnings.push(
        `Unsupported CF rule ${region.sourceRuleId ?? "?"} covers range ${region.range} ` +
        `but no cells could be evaluated. Rule is preserved as UNSUPPORTED.`
      );
    }
    return {
      evidenceId: buildEvidenceId(region.regionId),
      regionId: region.regionId,
      worksheet: region.worksheet,
      sheetId: region.sheetId,
      range: region.range,
      classification: "UNSUPPORTED",
      semanticLabel: null,
      conditionalRuleId: region.sourceRuleId,
      styleFingerprint: region.styleFingerprint,
      detectionMethod: "none",
      matchedFillHex: null,
      isContradicted: false,
      warnings,
    };
  }

  // conditional_cellIs or conditional_colorScale with SUPPORTED
  const detectionMethod =
    region.sourceType === "conditional_colorScale" ? "cf_colorScale" : "cf_cellIs";

  // Build a semantic label from rule metadata when available
  let semanticLabel: string | null = null;
  if (region.sourceType === "conditional_cellIs" && region.dxfStyle) {
    // e.g. "cellIs lessThan 0" — preserved from rule metadata without inventing meaning
    semanticLabel = null; // only the RULE type is known, not the business meaning
  }

  const classification: EvidenceClassification = "RULE_DERIVED";

  return {
    evidenceId: buildEvidenceId(region.regionId),
    regionId: region.regionId,
    worksheet: region.worksheet,
    sheetId: region.sheetId,
    range: region.range,
    classification,
    semanticLabel,
    conditionalRuleId: region.sourceRuleId,
    styleFingerprint: region.styleFingerprint,
    detectionMethod,
    matchedFillHex: region.fillColor,
    isContradicted: false,
    warnings,
  };
}

/**
 * Matches all VisualRegions in a workbook to EvidenceRecords using the
 * discovered LegendCandidates.
 */
export function matchWorkbookEvidence(
  regions: VisualRegion[],
  legendResults: LegendDiscoveryResult[]
): EvidenceRecord[] {
  // Build per-worksheet lookup structures
  const sheetCandidates = new Map<string, LegendCandidate[]>();
  const sheetContradictions = new Map<string, Set<string>>();
  const legendCellSet = new Set<string>();

  for (const lr of legendResults) {
    sheetCandidates.set(lr.worksheet, lr.candidates);
    sheetContradictions.set(lr.worksheet, new Set(lr.contradictedHexValues.map((h) => h.toUpperCase())));
    for (const c of lr.candidates) {
      legendCellSet.add(`${lr.worksheet}::${c.legendCellRef}`);
    }
  }

  const records: EvidenceRecord[] = [];

  for (const region of regions) {
    const isEmphasisOnly = region.regionRole === "emphasis_only";
    const isLegendCell =
      region.cellAddresses.length > 0 &&
      region.cellAddresses.every((addr) =>
        legendCellSet.has(`${region.worksheet}::${addr}`)
      );

    let rec: EvidenceRecord;
    if (region.conditionalFormatting) {
      rec = matchConditionalRegion(region);
    } else {
      const candidates = sheetCandidates.get(region.worksheet) ?? [];
      const contradictions = sheetContradictions.get(region.worksheet) ?? new Set();
      rec = matchStaticRegion(region, candidates, contradictions);
    }
    rec.isEmphasisOnly = isEmphasisOnly;
    rec.isLegendCell = isLegendCell;
    records.push(rec);
  }

  return records;
}
