/**
 * src/analysis/validateEvidence.ts
 *
 * Stage 4 — Deterministic evidence validation gate.
 *
 * Checks structural integrity of EvidenceRecords against the parsed workbook
 * and detected regions. Returns validationPassed + list of validationErrors.
 *
 * Rules enforced:
 * - Every legendCellRef must exist in the worksheet's cellMap.
 * - Every regionId must exist in the detected regions.
 * - Every styleFingerprint must match the region's actual fingerprint.
 * - Every conditionalRuleId must exist in the worksheet's CF rules.
 * - UNSUPPORTED records must not be reclassified as RULE_DERIVED.
 * - EXPLICIT records must not be marked isContradicted.
 * - SUGGESTED records must have isContradicted === true.
 */

import type { ParsedWorkbook } from "../workbook/workbookTypes";
import type { VisualRegion } from "./detectRegions";
import type { EvidenceRecord } from "./evidenceTypes";

export interface ValidationResult {
  validationPassed: boolean;
  validationErrors: string[];
}

export function validateEvidence(
  records: EvidenceRecord[],
  regions: VisualRegion[],
  workbook: ParsedWorkbook
): ValidationResult {
  const errors: string[] = [];

  // Build lookup maps
  const regionById = new Map<string, VisualRegion>();
  for (const r of regions) regionById.set(r.regionId, r);

  // worksheet name → cellMap
  const wsMap = new Map<string, ParsedWorkbook["worksheets"][number]>();
  for (const ws of workbook.worksheets) wsMap.set(ws.name, ws);

  // worksheet name → CF rule id set
  const wsCFRuleIds = new Map<string, Set<string>>();
  for (const ws of workbook.worksheets) {
    wsCFRuleIds.set(ws.name, new Set(ws.conditionalRules.map((r) => r.id)));
  }

  for (const rec of records) {
    // 1. Region must exist
    const region = regionById.get(rec.regionId);
    if (!region) {
      errors.push(`[${rec.evidenceId}] regionId "${rec.regionId}" not found in detected regions.`);
      continue;
    }

    // 2. styleFingerprint must match region
    if (rec.styleFingerprint !== region.styleFingerprint) {
      errors.push(
        `[${rec.evidenceId}] styleFingerprint mismatch: record has "${rec.styleFingerprint}", ` +
        `region has "${region.styleFingerprint}".`
      );
    }

    // 3. legendCellRef must exist in worksheet cellMap
    if (rec.legendCellRef) {
      const ws = wsMap.get(rec.worksheet);
      if (!ws) {
        errors.push(`[${rec.evidenceId}] worksheet "${rec.worksheet}" not found in workbook.`);
      } else if (!ws.cellMap[rec.legendCellRef]) {
        errors.push(
          `[${rec.evidenceId}] legendCellRef "${rec.legendCellRef}" not found in ` +
          `worksheet "${rec.worksheet}" cellMap.`
        );
      }
    }

    // 4. conditionalRuleId must exist in worksheet CF rules
    if (rec.conditionalRuleId) {
      const ruleIds = wsCFRuleIds.get(rec.worksheet);
      if (!ruleIds || !ruleIds.has(rec.conditionalRuleId)) {
        errors.push(
          `[${rec.evidenceId}] conditionalRuleId "${rec.conditionalRuleId}" not found ` +
          `in CF rules of worksheet "${rec.worksheet}".`
        );
      }
    }

    // 5. UNSUPPORTED must not be promoted to RULE_DERIVED
    if (region.sourceType === "conditional_unsupported" && rec.classification === "RULE_DERIVED") {
      errors.push(
        `[${rec.evidenceId}] UNSUPPORTED region "${rec.regionId}" was incorrectly ` +
        `classified as RULE_DERIVED. UNSUPPORTED must not be promoted.`
      );
    }

    // 6. EXPLICIT must not be contradicted
    if (rec.classification === "EXPLICIT" && rec.isContradicted) {
      errors.push(
        `[${rec.evidenceId}] EXPLICIT classification on "${rec.regionId}" but ` +
        `isContradicted === true. Contradicted evidence cannot be EXPLICIT.`
      );
    }

    // 7. SUGGESTED must be contradicted
    if (rec.classification === "SUGGESTED" && !rec.isContradicted) {
      errors.push(
        `[${rec.evidenceId}] SUGGESTED classification on "${rec.regionId}" but ` +
        `isContradicted === false. SUGGESTED requires contradiction.`
      );
    }

    // 8. EXPLICIT and RULE_DERIVED must have semanticLabel or conditionalRuleId respectively
    if (rec.classification === "EXPLICIT" && !rec.legendCellRef) {
      errors.push(
        `[${rec.evidenceId}] EXPLICIT region "${rec.regionId}" is missing legendCellRef.`
      );
    }
    if (rec.classification === "RULE_DERIVED" && !rec.conditionalRuleId) {
      errors.push(
        `[${rec.evidenceId}] RULE_DERIVED region "${rec.regionId}" is missing conditionalRuleId.`
      );
    }
  }

  return {
    validationPassed: errors.length === 0,
    validationErrors: errors,
  };
}
