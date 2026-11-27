/**
 * src/workbook/workbookTypes.ts
 *
 * Strongly typed representation of a parsed Excel (.xlsx) workbook.
 * Preserves source evidence, worksheet relationships, style normalization,
 * formula metadata, and conditional-formatting support status.
 */

export type ColorSourceKind =
  | "rgb"
  | "theme"
  | "indexed"
  | "auto"
  | "unsupported";

export interface ResolvedColor {
  /** Normalized #RRGGBB uppercase hex when resolved, or null if unresolved/unsupported. */
  hex: string | null;
  source: ColorSourceKind;
  rawArgb?: string;
  themeIndex?: number;
  tint?: number;
  indexed?: number;
  resolved: boolean;
  reason?: string;
}

export interface CellBorderInfo {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
}

export interface CellAlignmentInfo {
  horizontal?: string;
  vertical?: string;
  wrapText?: boolean;
}

export interface CellStyleInfo {
  /** Excel cellXf style ID (if available from XML). */
  styleId?: number;
  /** Normalized deterministic style key based on formatting properties, not styleId. */
  styleKey: string;
  fillColor: ResolvedColor | null;
  fillPattern?: string;
  fontColor: ResolvedColor | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontName?: string;
  fontSize?: number;
  border: CellBorderInfo | null;
  alignment: CellAlignmentInfo | null;
  numberFormat: string | null;
}

export type CellValueType =
  | "string"
  | "number"
  | "boolean"
  | "date"
  | "formula"
  | "error"
  | "empty";

export interface ConditionalFormattingMatch {
  ruleId: string;
  ruleType: "cellIs" | "colorScale";
  priority: number;
  matched: boolean;
  /** Resulting fill hex from differential style (dxf) or interpolated colorScale. */
  effectiveFillHex: string | null;
  effectiveFontHex: string | null;
  effectiveBold?: boolean;
  description: string;
}

export interface WorkbookCell {
  address: string;
  row: number;
  column: number;
  value: string | number | boolean | Date | null;
  displayText: string;
  valueType: CellValueType;
  /** Formula string without leading '=', if cell is a formula. Never evaluated via eval(). */
  formula?: string;
  /** Cached formula value stored in the workbook, if present. */
  cachedValue?: string | number | boolean | Date | null;
  hasMissingCachedValue?: boolean;
  isInlineString?: boolean;
  mergedRange?: string;
  style: CellStyleInfo;
  conditionalMatches: ConditionalFormattingMatch[];
}

export type ConditionalRuleType =
  | "cellIs"
  | "colorScale"
  | "expression"
  | "iconSet"
  | "dataBar"
  | "top10"
  | "aboveAverage"
  | "containsText"
  | "other";

export type ConditionalRuleSupport = "SUPPORTED" | "UNSUPPORTED" | "UNRESOLVED";

export interface ConditionalFormattingRule {
  id: string;
  sheetName: string;
  sqref: string;
  type: ConditionalRuleType;
  support: ConditionalRuleSupport;
  priority: number;
  operator?: string;
  formulae: string[];
  dxfId?: number;
  dxfStyle?: Partial<CellStyleInfo>;
  colorScaleStops?: Array<{
    type: string;
    value?: number;
    colorHex: string | null;
  }>;
  unsupportedReason?: string;
}

export interface ParseWarning {
  code: string;
  sheetName?: string;
  cellAddress?: string;
  message: string;
}

export interface UnsupportedFeature {
  feature: string;
  sheetName?: string;
  sqref?: string;
  reason: string;
}

export interface ParsedWorksheet {
  sheetId: number;
  name: string;
  relationshipId: string;
  xmlPath: string;
  rowCount: number;
  columnCount: number;
  populatedCellCount: number;
  mergedRanges: string[];
  cells: WorkbookCell[];
  /** Fast lookup by cell address (e.g. "D4"). */
  cellMap: Record<string, WorkbookCell>;
  conditionalRules: ConditionalFormattingRule[];
}

export interface WorkbookMetadata {
  fileName: string;
  fileSizeBytes: number;
  worksheetCount: number;
  totalPopulatedCells: number;
  sharedStringCount: number;
  hasThemeXml: boolean;
  parseDurationMs: number;
}

export interface ParsedWorkbook {
  metadata: WorkbookMetadata;
  worksheets: ParsedWorksheet[];
  themePalette: Record<number, string>;
  warnings: ParseWarning[];
  unsupportedFeatures: UnsupportedFeature[];
}

export interface WorkbookParseOptions {
  /** Maximum file size in bytes (default: 25 MB). */
  maxFileSizeBytes?: number;
  /** Maximum total populated cells across workbook (default: 150,000). */
  maxCellCount?: number;
}

export class WorkbookParseError extends Error {
  readonly code:
    | "INVALID_FILE_TYPE"
    | "FILE_TOO_LARGE"
    | "MALFORMED_ZIP"
    | "MISSING_WORKBOOK_XML"
    | "CELL_LIMIT_EXCEEDED"
    | "PARSE_FAILED";

  constructor(
    code: WorkbookParseError["code"],
    message: string
  ) {
    super(message);
    this.name = "WorkbookParseError";
    this.code = code;
  }
}
