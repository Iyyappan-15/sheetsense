/**
 * src/analysis/detectRegions.ts
 *
 * Stage 3 — Visual-region detection.
 *
 * Groups spatially connected cells (4-direction adjacency: up/down/left/right;
 * diagonal-only cells are NOT merged) within each normalized StyleGroup, and
 * separately represents conditional-formatting regions (cellIs, colorScale, and
 * unsupported rules) without merging them into static base styles.
 *
 * Assigns NO semantic meanings (Critical/Pending/Completed/EXPLICIT/UNKNOWN).
 * Semantic interpretation belongs strictly to Stage 4.
 */

import type {
  CellStyleInfo,
  ConditionalFormattingRule,
  ConditionalRuleSupport,
  ParsedWorkbook,
  ParsedWorksheet,
  ParseWarning,
  WorkbookCell,
} from "../workbook/workbookTypes";
import {
  clusterWorksheetStyles,
  type ClusterStylesOptions,
  type StyleGroup,
} from "./clusterStyles";
import type { NormalizedStyleProperties } from "./styleFingerprint";

export type RegionSourceType =
  | "static_style"
  | "conditional_cellIs"
  | "conditional_colorScale"
  | "conditional_unsupported";

export type RegionOrientation =
  | "single"
  | "horizontal"
  | "vertical"
  | "rectangular"
  | "irregular";

export type RegionRole =
  | "color_signal"
  | "emphasis_only"
  | "conditional_signal";

export interface VisualRegion {
  regionId: string;
  sheetId: number;
  worksheet: string;
  /** Bounding range in A1 notation (e.g. "D4:D63" or "D12"). */
  range: string;
  cellCount: number;
  cellAddresses: string[];
  orientation: RegionOrientation;
  isRectangular: boolean;
  isIsolated: boolean;
  /** Distinguishes colour-coded visual signals from text-emphasis-only regions (e.g. bold titles with no fill/font color). */
  regionRole: RegionRole;
  /** Shared normalized fingerprint ID for static regions, or rule-based ID for CF regions. */
  styleFingerprint: string;
  styleGroupId?: string;
  properties?: NormalizedStyleProperties;
  fillColor: string | null;
  fontColor: string | null;
  fontBold: boolean;
  hasUnresolvedColor: boolean;
  conditionalFormatting: boolean;
  sourceType: RegionSourceType;
  support?: ConditionalRuleSupport;
  sourceRuleId?: string;
  rulePriority?: number;
  dxfStyle?: Partial<CellStyleInfo>;
  colorScaleStops?: ConditionalFormattingRule["colorScaleStops"];
  unsupportedReason?: string;
  mergedRanges: string[];
  warnings: ParseWarning[];
}

export interface WorksheetRegionSummary {
  sheetId: number;
  worksheet: string;
  styleGroups: StyleGroup[];
  staticRegions: VisualRegion[];
  conditionalRegions: VisualRegion[];
  allRegions: VisualRegion[];
  isolatedRegionCount: number;
}

export interface WorkbookRegionAnalysis {
  fileName: string;
  worksheets: WorksheetRegionSummary[];
  totalStyleGroups: number;
  totalStaticRegions: number;
  totalConditionalRegions: number;
  totalRegions: number;
  analysisDurationMs: number;
}

function colNumberToLetters(col: number): string {
  let n = col;
  let letters = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    letters = String.fromCharCode(65 + rem) + letters;
    n = Math.floor((n - 1) / 26);
  }
  return letters;
}

function formatBoundingRange(cells: WorkbookCell[]): {
  range: string;
  orientation: RegionOrientation;
  isRectangular: boolean;
} {
  if (cells.length === 0) {
    return { range: "", orientation: "single", isRectangular: true };
  }
  if (cells.length === 1) {
    return {
      range: cells[0].address,
      orientation: "single",
      isRectangular: true,
    };
  }

  let minRow = Infinity;
  let maxRow = -Infinity;
  let minCol = Infinity;
  let maxCol = -Infinity;
  for (const c of cells) {
    minRow = Math.min(minRow, c.row);
    maxRow = Math.max(maxRow, c.row);
    minCol = Math.min(minCol, c.column);
    maxCol = Math.max(maxCol, c.column);
  }

  const start = `${colNumberToLetters(minCol)}${minRow}`;
  const end = `${colNumberToLetters(maxCol)}${maxRow}`;
  const range = start === end ? start : `${start}:${end}`;

  const height = maxRow - minRow + 1;
  const width = maxCol - minCol + 1;
  const isRectangular = cells.length === height * width;

  let orientation: RegionOrientation;
  if (height === 1 && width > 1) {
    orientation = isRectangular ? "horizontal" : "irregular";
  } else if (width === 1 && height > 1) {
    orientation = isRectangular ? "vertical" : "irregular";
  } else if (isRectangular) {
    orientation = "rectangular";
  } else {
    orientation = "irregular";
  }

  return { range, orientation, isRectangular };
}

/**
 * Splits a list of cells into 4-directionally connected spatial components.
 * Diagonal-only neighbors (|dr|=1, |dc|=1) are NOT merged.
 */
function findFourConnectedComponents(cells: WorkbookCell[]): WorkbookCell[][] {
  if (cells.length <= 1) return cells.length === 1 ? [cells] : [];

  const coordMap = new Map<string, WorkbookCell>();
  for (const c of cells) {
    coordMap.set(`${c.row}:${c.column}`, c);
  }

  const visited = new Set<string>();
  const components: WorkbookCell[][] = [];
  const dirs: Array<[number, number]> = [
    [-1, 0],
    [1, 0],
    [0, -1],
    [0, 1],
  ];

  for (const startCell of cells) {
    const startKey = `${startCell.row}:${startCell.column}`;
    if (visited.has(startKey)) continue;

    const component: WorkbookCell[] = [];
    const queue: WorkbookCell[] = [startCell];
    visited.add(startKey);

    while (queue.length > 0) {
      const curr = queue.shift()!;
      component.push(curr);

      for (const [dr, dc] of dirs) {
        const nk = `${curr.row + dr}:${curr.column + dc}`;
        if (visited.has(nk)) continue;
        const neighbor = coordMap.get(nk);
        if (neighbor) {
          visited.add(nk);
          queue.push(neighbor);
        }
      }
    }

    component.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));
    components.push(component);
  }

  // Sort components deterministically by top-left cell
  components.sort((a, b) =>
    a[0].row !== b[0].row ? a[0].row - b[0].row : a[0].column - b[0].column
  );
  return components;
}

function collectRegionWarnings(
  cells: WorkbookCell[],
  allWarnings: ParseWarning[],
  sheetName: string
): ParseWarning[] {
  const addrSet = new Set(cells.map((c) => c.address));
  return allWarnings.filter(
    (w) => w.sheetName === sheetName && w.cellAddress && addrSet.has(w.cellAddress)
  );
}

function collectMergedRanges(cells: WorkbookCell[]): string[] {
  const set = new Set<string>();
  for (const c of cells) {
    if (c.mergedRange) set.add(c.mergedRange);
  }
  return Array.from(set);
}

/**
 * Detects static visual regions and conditional-formatting regions for a single worksheet.
 */
export function detectWorksheetRegions(
  worksheet: ParsedWorksheet,
  workbookWarnings: ParseWarning[],
  options?: ClusterStylesOptions & { regionIdStart?: number }
): { summary: WorksheetRegionSummary; nextRegionIndex: number } {
  let regionSeq = options?.regionIdStart ?? 1;
  const nextId = () => `region_${String(regionSeq++).padStart(3, "0")}`;

  // 1. Static style clustering & 4-connected spatial components
  const styleGroups = clusterWorksheetStyles(worksheet, options);
  const staticRegions: VisualRegion[] = [];

  for (const group of styleGroups) {
    const components = findFourConnectedComponents(group.cells);
    for (const comp of components) {
      const { range, orientation, isRectangular } = formatBoundingRange(comp);
      const props = group.fingerprint.properties;
      const hasColor =
        props.fillHex !== null ||
        props.fontHex !== null ||
        group.fingerprint.hasUnresolvedColor;
      staticRegions.push({
        regionId: nextId(),
        sheetId: worksheet.sheetId,
        worksheet: worksheet.name,
        range,
        cellCount: comp.length,
        cellAddresses: comp.map((c) => c.address),
        orientation,
        isRectangular,
        isIsolated: comp.length <= 3,
        regionRole: hasColor ? "color_signal" : "emphasis_only",
        styleFingerprint: group.fingerprint.fingerprintId,
        styleGroupId: group.groupId,
        properties: props,
        fillColor: props.fillHex,
        fontColor: props.fontHex,
        fontBold: props.bold,
        hasUnresolvedColor: group.fingerprint.hasUnresolvedColor,
        conditionalFormatting: false,
        sourceType: "static_style",
        mergedRanges: collectMergedRanges(comp),
        warnings: collectRegionWarnings(comp, workbookWarnings, worksheet.name),
      });
    }
  }

  staticRegions.sort((a, b) => {
    const aCell = worksheet.cellMap[a.cellAddresses[0]];
    const bCell = worksheet.cellMap[b.cellAddresses[0]];
    if (!aCell || !bCell) return 0;
    return aCell.row !== bCell.row ? aCell.row - bCell.row : aCell.column - bCell.column;
  });

  // 2. Conditional-formatting regions (kept strictly separate from static styles)
  const conditionalRegions: VisualRegion[] = [];

  for (const rule of worksheet.conditionalRules) {
    if (rule.support === "UNSUPPORTED" || rule.support === "UNRESOLVED") {
      conditionalRegions.push({
        regionId: nextId(),
        sheetId: worksheet.sheetId,
        worksheet: worksheet.name,
        range: rule.sqref,
        cellCount: 0,
        cellAddresses: [],
        orientation: "rectangular",
        isRectangular: true,
        isIsolated: false,
        regionRole: "conditional_signal",
        styleFingerprint: `cf_unsupported_${rule.id}`,
        fillColor: null,
        fontColor: null,
        fontBold: false,
        hasUnresolvedColor: false,
        conditionalFormatting: true,
        sourceType: "conditional_unsupported",
        support: rule.support,
        sourceRuleId: rule.id,
        rulePriority: rule.priority,
        unsupportedReason: rule.unsupportedReason,
        mergedRanges: [],
        warnings: [],
      });
      continue;
    }

    if (rule.type === "colorScale") {
      // Keep entire colorScale as ONE rule-based region, not N separate style fingerprints
      const matchedCells = worksheet.cells.filter((c) =>
        c.conditionalMatches.some((m) => m.ruleId === rule.id)
      );
      conditionalRegions.push({
        regionId: nextId(),
        sheetId: worksheet.sheetId,
        worksheet: worksheet.name,
        range: rule.sqref,
        cellCount: matchedCells.length,
        cellAddresses: matchedCells.map((c) => c.address),
        orientation: "vertical",
        isRectangular: true,
        isIsolated: false,
        regionRole: "conditional_signal",
        styleFingerprint: `cf_colorScale_${rule.id}`,
        fillColor: null,
        fontColor: null,
        fontBold: false,
        hasUnresolvedColor: false,
        conditionalFormatting: true,
        sourceType: "conditional_colorScale",
        support: "SUPPORTED",
        sourceRuleId: rule.id,
        rulePriority: rule.priority,
        colorScaleStops: rule.colorScaleStops,
        mergedRanges: collectMergedRanges(matchedCells),
        warnings: collectRegionWarnings(matchedCells, workbookWarnings, worksheet.name),
      });
      continue;
    }

    if (rule.type === "cellIs") {
      const matchedCells = worksheet.cells.filter((c) =>
        c.conditionalMatches.some((m) => m.ruleId === rule.id)
      );
      const fillHex = rule.dxfStyle?.fillColor?.hex ?? null;
      const fontHex = rule.dxfStyle?.fontColor?.hex ?? null;
      const bold = Boolean(rule.dxfStyle?.bold);

      if (matchedCells.length === 0) {
        conditionalRegions.push({
          regionId: nextId(),
          sheetId: worksheet.sheetId,
          worksheet: worksheet.name,
          range: rule.sqref,
          cellCount: 0,
          cellAddresses: [],
          orientation: "rectangular",
          isRectangular: true,
          isIsolated: false,
          regionRole: "conditional_signal",
          styleFingerprint: `cf_cellIs_${rule.id}`,
          fillColor: fillHex,
          fontColor: fontHex,
          fontBold: bold,
          hasUnresolvedColor: false,
          conditionalFormatting: true,
          sourceType: "conditional_cellIs",
          support: "SUPPORTED",
          sourceRuleId: rule.id,
          rulePriority: rule.priority,
          dxfStyle: rule.dxfStyle,
          mergedRanges: [],
          warnings: [],
        });
      } else {
        const components = findFourConnectedComponents(matchedCells);
        for (const comp of components) {
          const { range, orientation, isRectangular } = formatBoundingRange(comp);
          conditionalRegions.push({
            regionId: nextId(),
            sheetId: worksheet.sheetId,
            worksheet: worksheet.name,
            range,
            cellCount: comp.length,
            cellAddresses: comp.map((c) => c.address),
            orientation,
            isRectangular,
            isIsolated: comp.length <= 3,
            regionRole: "conditional_signal",
            styleFingerprint: `cf_cellIs_${rule.id}`,
            fillColor: fillHex,
            fontColor: fontHex,
            fontBold: bold,
            hasUnresolvedColor: false,
            conditionalFormatting: true,
            sourceType: "conditional_cellIs",
            support: "SUPPORTED",
            sourceRuleId: rule.id,
            rulePriority: rule.priority,
            dxfStyle: rule.dxfStyle,
            mergedRanges: collectMergedRanges(comp),
            warnings: collectRegionWarnings(comp, workbookWarnings, worksheet.name),
          });
        }
      }
    }
  }

  const allRegions = [...staticRegions, ...conditionalRegions];
  const isolatedRegionCount = allRegions.filter((r) => r.isIsolated).length;

  return {
    summary: {
      sheetId: worksheet.sheetId,
      worksheet: worksheet.name,
      styleGroups,
      staticRegions,
      conditionalRegions,
      allRegions,
      isolatedRegionCount,
    },
    nextRegionIndex: regionSeq,
  };
}

/**
 * Runs Stage 3 style fingerprinting and visual-region detection across all worksheets.
 */
export function detectWorkbookRegions(
  workbook: ParsedWorkbook,
  options?: ClusterStylesOptions
): WorkbookRegionAnalysis {
  const start = performance.now();
  let nextRegionIndex = 1;
  const worksheets: WorksheetRegionSummary[] = [];

  for (const ws of workbook.worksheets) {
    const res = detectWorksheetRegions(ws, workbook.warnings, {
      ...options,
      regionIdStart: nextRegionIndex,
    });
    worksheets.push(res.summary);
    nextRegionIndex = res.nextRegionIndex;
  }

  const totalStyleGroups = worksheets.reduce((s, w) => s + w.styleGroups.length, 0);
  const totalStaticRegions = worksheets.reduce((s, w) => s + w.staticRegions.length, 0);
  const totalConditionalRegions = worksheets.reduce(
    (s, w) => s + w.conditionalRegions.length,
    0
  );

  return {
    fileName: workbook.metadata.fileName,
    worksheets,
    totalStyleGroups,
    totalStaticRegions,
    totalConditionalRegions,
    totalRegions: totalStaticRegions + totalConditionalRegions,
    analysisDurationMs: Math.round(performance.now() - start),
  };
}
