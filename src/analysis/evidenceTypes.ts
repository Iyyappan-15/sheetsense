/**
 * src/analysis/evidenceTypes.ts
 *
 * Stage 4 — Legend & Evidence Engine: strongly-typed evidence model.
 *
 * Rules:
 * - No arbitrary confidence scores (confidence field is explicitly absent).
 * - SUGGESTED is never presented as verified.
 * - UNSUPPORTED regions are preserved even with 0 evaluated cells.
 * - semanticLabel is null unless EXPLICIT or RULE_DERIVED with identifiable meaning.
 */

export type EvidenceClassification =
  | "EXPLICIT"      // Legend cell found and fill hex matches region fill hex unambiguously
  | "RULE_DERIVED"  // Conditional-formatting rule (cellIs or colorScale) defines the visual
  | "SUGGESTED"     // Possible legend match found but it is ambiguous (same hex → 2+ labels or swatch-only)
  | "UNKNOWN"       // No matching legend or rule found — no meaning is assigned
  | "UNSUPPORTED";  // CF rule present but cannot be evaluated (expression/iconSet/dataBar)

export type DetectionMethod =
  | "text_pattern"       // "{Color} = {Label}" or "{Color}: {Label}" text in legend cell
  | "swatch_match"       // Legend cell fill hex == region fill hex; adjacent text is label
  | "vertical_table"     // Column of swatches beside a column of labels
  | "horizontal_table"   // Row of swatches above/below a row of labels
  | "cf_cellIs"          // Conditional cellIs rule (RULE_DERIVED)
  | "cf_colorScale"      // Conditional colorScale rule (RULE_DERIVED)
  | "none";              // No detection method (UNKNOWN / UNSUPPORTED)

export interface LegendCandidate {
  /** The cell reference where the legend text was found (e.g. "H2"). */
  legendCellRef: string;
  /** Raw text content of the legend cell (e.g. "Red = Critical"). */
  legendText: string;
  /**
   * The fill hex of the legend swatch cell (hex matched to a data region).
   * null if the legend was detected by text pattern only (no swatch fill on the same cell).
   */
  matchedFillHex: string | null;
  /** The semantic label extracted from the legend text (e.g. "Critical"). */
  semanticLabel: string;
  /** How this candidate was detected. */
  detectionMethod: DetectionMethod;
  /** True when matchedFillHex is null and label was inferred from color-word only. */
  isTextPatternOnly: boolean;
  /** The worksheet where this candidate was found. */
  worksheet: string;
  sheetId: number;
}

export interface EvidenceRecord {
  /** Stable unique ID: "ev_{regionId}". */
  evidenceId: string;
  /** Matches VisualRegion.regionId. */
  regionId: string;
  worksheet: string;
  sheetId: number;
  /** Range from VisualRegion.range (e.g. "D4:D63"). */
  range: string;
  classification: EvidenceClassification;
  /**
   * Semantic label: only set for EXPLICIT (legend text) or RULE_DERIVED (rule description).
   * null for SUGGESTED, UNKNOWN, UNSUPPORTED.
   */
  semanticLabel: string | null;
  // NOTE: no "confidence" field — no arbitrary scores
  legendCellRef?: string;
  legendText?: string;
  /** The sourceRuleId of the backing ConditionalFormattingRule (RULE_DERIVED / UNSUPPORTED). */
  conditionalRuleId?: string;
  /** The normalized fill hex of the region that was matched. */
  matchedFillHex?: string | null;
  /** The styleFingerprint of the matched VisualRegion. */
  styleFingerprint: string;
  detectionMethod: DetectionMethod;
  /** True when the same fill hex is claimed by two or more contradicting legend labels. */
  isContradicted: boolean;
  contradictionDetail?: string;
  /** True when the region has only text emphasis (e.g. bold title) with no fill/font color signal. */
  isEmphasisOnly?: boolean;
  /** True when this region's cells are detected legend source cells (e.g. H2, G2). */
  isLegendCell?: boolean;
  warnings: string[];
}

export interface LegendDiscoveryResult {
  worksheet: string;
  sheetId: number;
  candidates: LegendCandidate[];
  /** Hex values that have more than one candidate (potential contradictions). */
  contradictedHexValues: string[];
}

export interface WorkbookEvidenceReport {
  fileName: string;
  evidenceRecords: EvidenceRecord[];
  /** All legend candidates discovered across all worksheets. */
  legendCandidates: LegendCandidate[];
  validationPassed: boolean;
  validationErrors: string[];
}
