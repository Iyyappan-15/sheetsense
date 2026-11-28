/**
 * src/analysis/buildEvidenceReport.ts
 *
 * Stage 4 — Top-level orchestrator.
 *
 * Runs Stage 3 region detection → Stage 4 legend discovery → evidence matching
 * → evidence validation and returns a WorkbookEvidenceReport.
 *
 * No AI calls. Purely deterministic.
 */

import type { ParsedWorkbook } from "../workbook/workbookTypes";
import { detectWorkbookRegions, type WorkbookRegionAnalysis } from "./detectRegions";
import type { LegendCandidate, WorkbookEvidenceReport } from "./evidenceTypes";
import { findWorkbookLegends } from "./findLegends";
import { matchWorkbookEvidence } from "./matchEvidence";
import { validateEvidence } from "./validateEvidence";

export interface EvidenceReportOptions {
  /** If provided, re-use an already-computed region analysis instead of re-running Stage 3. */
  regionAnalysis?: WorkbookRegionAnalysis;
}

/**
 * Produces a full WorkbookEvidenceReport for a parsed workbook.
 *
 * Steps:
 * 1. Detect visual regions (Stage 3) — or reuse provided analysis.
 * 2. Find legend candidates (Stage 4A) — deterministic text/swatch scan.
 * 3. Match regions to evidence (Stage 4B) — classify each region.
 * 4. Validate evidence records (Stage 4C) — structural integrity check.
 */
export function buildEvidenceReport(
  workbook: ParsedWorkbook,
  options?: EvidenceReportOptions
): WorkbookEvidenceReport {
  // Step 1 — Region detection
  const regionAnalysis =
    options?.regionAnalysis ?? detectWorkbookRegions(workbook);

  const allRegions = regionAnalysis.worksheets.flatMap((ws) => ws.allRegions);

  // Step 2 — Legend discovery
  const legendResults = findWorkbookLegends(workbook, allRegions);
  const allLegendCandidates: LegendCandidate[] = legendResults.flatMap(
    (lr) => lr.candidates
  );

  // Step 3 — Evidence matching
  const evidenceRecords = matchWorkbookEvidence(allRegions, legendResults);

  // Step 4 — Validation
  const { validationPassed, validationErrors } = validateEvidence(
    evidenceRecords,
    allRegions,
    workbook
  );

  return {
    fileName: workbook.metadata.fileName,
    evidenceRecords,
    legendCandidates: allLegendCandidates,
    validationPassed,
    validationErrors,
  };
}
