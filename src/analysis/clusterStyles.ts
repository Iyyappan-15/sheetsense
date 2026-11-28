/**
 * src/analysis/clusterStyles.ts
 *
 * Stage 3 — Style clustering.
 * Groups visually styled cells per worksheet by their normalized
 * StyleFingerprintRecord. Default unstyled cells are excluded; intentionally
 * formatted blank cells (with fill or border) are preserved.
 *
 * Does NOT merge conditional formatting into base styles and does NOT assign
 * semantic meaning.
 */

import type { ParsedWorksheet, WorkbookCell } from "../workbook/workbookTypes";
import {
  fingerprintCellStyle,
  type StyleFingerprintRecord,
} from "./styleFingerprint";

export interface StyleGroup {
  groupId: string;
  sheetId: number;
  worksheet: string;
  fingerprint: StyleFingerprintRecord;
  cellCount: number;
  cells: WorkbookCell[];
  cellAddresses: string[];
}

export interface ClusterStylesOptions {
  /**
   * Include cells whose only non-default property is a custom number format
   * (e.g. currency/percent without fill or bold). Default: true.
   */
  includeNumberFormatOnly?: boolean;
}

/**
 * Groups meaningfully styled cells in a single worksheet by normalized style fingerprint.
 */
export function clusterWorksheetStyles(
  worksheet: ParsedWorksheet,
  options?: ClusterStylesOptions
): StyleGroup[] {
  const includeNumFmtOnly = options?.includeNumberFormatOnly ?? true;
  const byFingerprint = new Map<
    string,
    { fingerprint: StyleFingerprintRecord; cells: WorkbookCell[] }
  >();

  for (const cell of worksheet.cells) {
    const fp = fingerprintCellStyle(cell.style);
    if (fp.isDefaultVisualStyle) continue;

    if (!includeNumFmtOnly) {
      const p = fp.properties;
      const hasVisualEmphasis =
        p.fillHex !== null ||
        !p.fillResolved ||
        p.fontHex !== null ||
        !p.fontResolved ||
        p.bold ||
        p.italic ||
        p.underline ||
        p.border !== null;
      if (!hasVisualEmphasis) continue;
    }

    let bucket = byFingerprint.get(fp.fingerprintId);
    if (!bucket) {
      bucket = { fingerprint: fp, cells: [] };
      byFingerprint.set(fp.fingerprintId, bucket);
    }
    bucket.cells.push(cell);
  }

  const groups: StyleGroup[] = [];
  let idx = 1;
  for (const { fingerprint, cells } of byFingerprint.values()) {
    cells.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));
    groups.push({
      groupId: `group_s${worksheet.sheetId}_${idx++}`,
      sheetId: worksheet.sheetId,
      worksheet: worksheet.name,
      fingerprint,
      cellCount: cells.length,
      cells,
      cellAddresses: cells.map((c) => c.address),
    });
  }

  return groups;
}
