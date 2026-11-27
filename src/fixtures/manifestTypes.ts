/**
 * src/fixtures/manifestTypes.ts
 *
 * Ground-truth manifest schema for SheetSense test workbooks.
 * Used by automated tests to verify parser accuracy, style grouping,
 * legend matching, conditional-formatting support, and classification.
 */

export type EvidenceClassification =
  | "EXPLICIT"
  | "RULE_DERIVED"
  | "SUGGESTED"
  | "UNKNOWN"
  | "UNSUPPORTED";

export interface ExpectedStyleGroup {
  id: string;
  sheet: string;
  description: string;
  expectedFillHex?: string;
  expectedFontHex?: string;
  bold?: boolean;
  numberFormat?: string;
  cellRanges: string[];
  expectedCellCount: number;
  isIsolated?: boolean;
  expectedClassification: EvidenceClassification;
  expectedLegendRef?: string;
  expectedMeaning?: string;
  conditionalRuleType?: "cellIs" | "colorScale" | "expression";
}

export interface ExpectedLegend {
  sheet: string;
  labelCell: string;
  labelText: string;
  swatchHex?: string;
  targetMeaning: string;
}

export interface ExpectedThemeSwatch {
  cell: string;
  sheet: string;
  themeIndex: number;
  tint: number;
  baseHex: string;
  expectedResolvedHex: string;
  note: string;
}

export interface WorkbookManifest {
  fixtureId: string;
  fileName: string;
  description: string;
  expectedSheets: string[];
  totalPopulatedRows: number;
  expectedStyleGroups: ExpectedStyleGroup[];
  expectedLegends: ExpectedLegend[];
  expectedThemeSwatches?: ExpectedThemeSwatch[];
  unsupportedPatterns: string[];
  ambiguousPatterns: string[];
}
