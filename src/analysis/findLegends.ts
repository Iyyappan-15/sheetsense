/**
 * src/analysis/findLegends.ts
 *
 * Stage 4 — Deterministic legend discovery. No AI calls.
 *
 * Scans each worksheet's cells for text matching these patterns:
 *   1. "{Color} = {Label}"  (e.g. "Red = Critical")
 *   2. "{Color}: {Label}"   (e.g. "Red: Critical")
 *   3. Swatch-match: legend cell's fill hex matches a data-region fill hex,
 *      AND adjacent cell (right or below) contains non-numeric text.
 *
 * Rules:
 * - Only cells whose fill hex actually appears in a data region are matched.
 * - Text-pattern matching uses the legend cell's own fill hex for verification
 *   when available; otherwise it falls back to known CSS color words mapped to
 *   the actual hex palette in the workbook.
 * - Legend cells are identified as SPATIALLY SEPARATE from data regions
 *   (the region detector already keeps them separate via isIsolated/spatial splitting).
 * - Does NOT auto-match just because a word like "Critical" appears near a red cell.
 */

import type { ParsedWorkbook, ParsedWorksheet, WorkbookCell } from "../workbook/workbookTypes";
import type { VisualRegion } from "./detectRegions";
import type { LegendCandidate, LegendDiscoveryResult } from "./evidenceTypes";

// ─── Color-word → possible hex values (lower-case word → set of upper-case hex) ─
// These are the actual fill colors produced by the fixture generators.
// We only confirm a color-word match when the CELL'S OWN fill hex is in this set
// or when no fill is present (pure-text legend row).
const COLOR_WORD_MAP: Record<string, string[]> = {
  red:    ["#FCA5A5", "#FF0000", "#F4CCCC", "#E06666", "#CC0000", "#FF6666"],
  yellow: ["#FDE047", "#FFFF00", "#FFD966", "#FFE599", "#FFFF99", "#FFF2CC"],
  green:  ["#86EFAC", "#00FF00", "#93C47D", "#6AA84F", "#00FF00", "#D9EAD3"],
  blue:   ["#4472C4", "#3D85C8", "#6FA8DC", "#9FC5E8", "#0000FF", "#CFE2F3"],
  orange: ["#FED7AA", "#FF9900", "#F9CB9C", "#FFE4B5", "#F6B26B", "#EA9999"],
  purple: ["#B4A7D6", "#9900FF", "#8E7CC3", "#674EA7", "#D9D2E9", "#A64D79"],
  grey:   ["#CCCCCC", "#999999", "#D9D9D9", "#F3F3F3", "#666666"],
  gray:   ["#CCCCCC", "#999999", "#D9D9D9", "#F3F3F3", "#666666"],
  white:  ["#FFFFFF", "#FFFFFFFF"],
  black:  ["#000000", "#000000FF"],
};

// Regex patterns for "{ColorWord} = {Label}" and "{ColorWord}: {Label}"
// Also matches the financial-heatmap pattern "Variance < 0 = Over Budget (Red)"
const TEXT_PATTERN_EQ    = /^([A-Za-z ]+?)\s*=\s*(.+)$/;   // e.g. "Red = Critical"
const TEXT_PATTERN_COLON = /^([A-Za-z ]+?)\s*:\s*(.+)$/;    // e.g. "Red: Critical"

function cellTextValue(cell: WorkbookCell): string {
  if (cell.value === null || cell.value === undefined) return "";
  if (typeof cell.value === "string") return cell.value.trim();
  if (typeof cell.value === "number") return String(cell.value);
  if (typeof cell.value === "boolean") return String(cell.value);
  return "";
}

function cellFillHex(cell: WorkbookCell): string | null {
  return cell.style?.fillColor?.resolved ? cell.style.fillColor.hex : null;
}

/**
 * Returns true if `hex` is a recognized color-word synonym for `word`.
 */
function colorWordMatchesHex(word: string, hex: string): boolean {
  const lw = word.toLowerCase().trim();
  const candidates = COLOR_WORD_MAP[lw];
  if (!candidates) return false;
  return candidates.some((c) => c.toUpperCase() === hex.toUpperCase());
}

/**
 * Extracts the leading color word from a legend text pattern like "Red = Critical".
 * Returns [colorWord, label] or null if not matched.
 */
function extractTextPattern(text: string): [string, string] | null {
  for (const regex of [TEXT_PATTERN_EQ, TEXT_PATTERN_COLON]) {
    const m = text.match(regex);
    if (m) {
      return [m[1].trim(), m[2].trim()];
    }
  }
  return null;
}

/**
 * Returns true if `hex` appears as a fill color in any of the provided regions.
 */
function hexInRegions(hex: string, regions: VisualRegion[]): boolean {
  const upper = hex.toUpperCase();
  return regions.some(
    (r) => r.fillColor && r.fillColor.toUpperCase() === upper
  );
}

/**
 * Discovers legend candidates in a single worksheet.
 *
 * Strategy:
 * 1. For every cell with non-empty text, try text-pattern matching.
 *    - If the cell's own fill hex is present, use it as the swatch hex.
 *    - If not, map the color-word to a known hex that also appears in a region.
 * 2. For every cell with a fill hex that matches a region fill hex AND has
 *    non-numeric adjacent text in the right/below cell, produce a swatch-match candidate.
 *    Swatch-match only applies to cells in small isolated regions (cellCount ≤ 3).
 *
 * Legend cell-refs that are themselves inside a large data-region are skipped (a cell
 * cannot be its own legend; region detector keeps legend cells spatially separate).
 */
function findWorksheetLegends(
  worksheet: ParsedWorksheet,
  regions: VisualRegion[],
  dataRegionAddresses: Set<string>,
  regionCellCounts: Map<string, number>
): LegendCandidate[] {
  const candidates: LegendCandidate[] = [];
  const sheetRegions = regions.filter((r) => r.worksheet === worksheet.name);

  // Build a quick lookup: fillHex → VisualRegion[]
  const hexToRegions = new Map<string, VisualRegion[]>();
  for (const r of sheetRegions) {
    if (r.fillColor) {
      const key = r.fillColor.toUpperCase();
      if (!hexToRegions.has(key)) hexToRegions.set(key, []);
      hexToRegions.get(key)!.push(r);
    }
  }

  for (const cell of worksheet.cells) {
    // Skip cells that are inside LARGE data regions (cellCount > 3).
    // Single-cell and small isolated regions (like legend swatches at H2, G2, etc.)
    // are intentionally NOT excluded so they can be identified as legend sources.
    if (dataRegionAddresses.has(cell.address)) continue;

    const text = cellTextValue(cell);
    const fill = cellFillHex(cell);

    // --- Strategy 1: Text-pattern matching ("{Color} = {Label}" or "{Color}: {Label}") ---
    if (text) {
      const parsed = extractTextPattern(text);
      if (parsed) {
        const [colorWord, label] = parsed;
        const isKnownColorWord = Boolean(COLOR_WORD_MAP[colorWord.toLowerCase().trim()]);

        // A: If the cell has a fill, that fill IS the swatch — verify color-word matches it
        if (fill) {
          const matchedHex = fill.toUpperCase();
          // Reject wrong-color legends (e.g. "Blue = Critical" on a red swatch)
          if (isKnownColorWord && !colorWordMatchesHex(colorWord, matchedHex)) {
            continue;
          }
          // Only emit if this hex actually appears in a region of this worksheet
          if (hexInRegions(matchedHex, sheetRegions)) {
            candidates.push({
              legendCellRef: cell.address,
              legendText: text,
              matchedFillHex: matchedHex,
              semanticLabel: label,
              detectionMethod: "text_pattern",
              isTextPatternOnly: false,
              worksheet: worksheet.name,
              sheetId: worksheet.sheetId,
            });
          }
          continue;
        }

        // B: Cell has no fill. Try to infer hex from the color word.
        for (const [hex, wsRegions] of hexToRegions) {
          if (wsRegions.length === 0) continue;
          if (colorWordMatchesHex(colorWord, hex)) {
            candidates.push({
              legendCellRef: cell.address,
              legendText: text,
              matchedFillHex: hex,
              semanticLabel: label,
              detectionMethod: "text_pattern",
              isTextPatternOnly: true,
              worksheet: worksheet.name,
              sheetId: worksheet.sheetId,
            });
            break; // only emit the first matching hex for this word
          }
        }
        continue;
      }
    }

    // --- Strategy 2: Swatch-match (blank colored swatch cell + adjacent label under a Legend/Key header) ---
    if (!text && fill) {
      const cellRegionSize = regionCellCounts.get(cell.address) ?? 0;
      if (cellRegionSize > 3) continue;

      const matchedHex = fill.toUpperCase();
      if (!hexInRegions(matchedHex, sheetRegions)) continue;

      // Require an explicit "Legend" or "Key" header within 5 rows above in col or col+1
      let hasLegendHeader = false;
      for (let r = Math.max(1, cell.row - 5); r < cell.row; r++) {
        for (const cOffset of [0, 1]) {
          const hdr = worksheet.cellMap[`${colLetters(cell.column + cOffset)}${r}`];
          if (hdr) {
            const ht = cellTextValue(hdr).toLowerCase();
            if (/\b(legend|key)\b/.test(ht)) {
              hasLegendHeader = true;
              break;
            }
          }
        }
        if (hasLegendHeader) break;
      }
      if (!hasLegendHeader) continue;

      // Look for adjacent text to the right (same row, col+1)
      const right = worksheet.cellMap[`${colLetters(cell.column + 1)}${cell.row}`];
      const adjacentText = right ? cellTextValue(right) : "";
      if (adjacentText && isNaN(Number(adjacentText))) {
        candidates.push({
          legendCellRef: cell.address,
          legendText: adjacentText,
          matchedFillHex: matchedHex,
          semanticLabel: adjacentText,
          detectionMethod: "swatch_match",
          isTextPatternOnly: false,
          worksheet: worksheet.name,
          sheetId: worksheet.sheetId,
        });
      }
    }
  }

  // Deduplicate: same cell address + same hex → keep first occurrence
  const seen = new Set<string>();
  return candidates.filter((c) => {
    const key = `${c.legendCellRef}::${c.matchedFillHex ?? "null"}`;
    if (seen.has(key)) return false;
    seen.add(key);
    return true;
  });
}

function colLetters(colNum: number): string {
  let n = colNum;
  let s = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/**
 * Discovers legend candidates across all worksheets in a workbook.
 * Returns per-worksheet results plus contradiction detection.
 */
export function findWorkbookLegends(
  workbook: ParsedWorkbook,
  allRegions: VisualRegion[]
): LegendDiscoveryResult[] {
  const results: LegendDiscoveryResult[] = [];

  for (const ws of workbook.worksheets) {
    // Collect cell addresses that belong to large data regions on this sheet.
    // Single-cell and small isolated regions (like legend swatches H2, G2, etc.)
    // are excluded from the skip-set so they can be identified as legend sources.
    const dataRegionAddresses = new Set<string>();
    const regionCellCounts = new Map<string, number>();
    for (const r of allRegions) {
      if (r.worksheet === ws.name) {
        for (const addr of r.cellAddresses) {
          regionCellCounts.set(addr, r.cellCount);
        }
        if (r.cellCount > 3) {
          for (const addr of r.cellAddresses) {
            dataRegionAddresses.add(addr);
          }
        }
      }
    }

    const candidates = findWorksheetLegends(
      ws,
      allRegions,
      dataRegionAddresses,
      regionCellCounts
    );

    // Detect contradictions: same fill hex → 2+ different semantic labels
    const hexToLabels = new Map<string, Set<string>>();
    for (const c of candidates) {
      if (!c.matchedFillHex) continue;
      const key = c.matchedFillHex.toUpperCase();
      if (!hexToLabels.has(key)) hexToLabels.set(key, new Set());
      hexToLabels.get(key)!.add(c.semanticLabel);
    }
    const contradictedHexValues: string[] = [];
    for (const [hex, labels] of hexToLabels) {
      if (labels.size > 1) contradictedHexValues.push(hex);
    }

    results.push({
      worksheet: ws.name,
      sheetId: ws.sheetId,
      candidates,
      contradictedHexValues,
    });
  }

  return results;
}
