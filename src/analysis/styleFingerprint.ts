/**
 * src/analysis/styleFingerprint.ts
 *
 * Stage 3 — Style fingerprinting.
 * Reuses computeNormalizedStyleKey() from extractStyles.ts so equivalent
 * formatting produces the exact same fingerprint regardless of Excel styleId.
 *
 * Keeps unresolved colors explicit and never merges conditional-formatting
 * overlays into base styles.
 */

import { computeNormalizedStyleKey } from "../workbook/extractStyles";
import type {
  CellAlignmentInfo,
  CellBorderInfo,
  CellStyleInfo,
} from "../workbook/workbookTypes";

export interface NormalizedStyleProperties {
  fillHex: string | null;
  fillSource: string | null;
  fillResolved: boolean;
  fillPattern: string | null;
  fontHex: string | null;
  fontSource: string | null;
  fontResolved: boolean;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  border: CellBorderInfo | null;
  alignment: CellAlignmentInfo | null;
  numberFormat: string | null;
}

export interface StyleFingerprintRecord {
  /** Stable deterministic ID derived from normalized styleKey (e.g. style_a1b2c3d4). */
  fingerprintId: string;
  /** Exact normalized key from computeNormalizedStyleKey(). */
  styleKey: string;
  /** True when the cell has no fill, no font color, no bold/italic/underline, no border, and General format. */
  isDefaultVisualStyle: boolean;
  /** True when fill or font color could not be resolved (kept explicit). */
  hasUnresolvedColor: boolean;
  properties: NormalizedStyleProperties;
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
 * Produces a normalized StyleFingerprintRecord from a parsed CellStyleInfo.
 * Reuses computeNormalizedStyleKey() so different Excel styleIds with identical
 * visual properties produce the same fingerprintId and styleKey.
 */
export function fingerprintCellStyle(style: CellStyleInfo): StyleFingerprintRecord {
  const styleKey =
    style.styleKey ||
    computeNormalizedStyleKey({
      fillColor: style.fillColor,
      fillPattern: style.fillPattern,
      fontColor: style.fontColor,
      bold: style.bold,
      italic: style.italic,
      underline: style.underline,
      border: style.border,
      alignment: style.alignment,
      numberFormat: style.numberFormat,
    });

  const fillHex = style.fillColor?.resolved ? style.fillColor.hex : null;
  const fontHex = style.fontColor?.resolved ? style.fontColor.hex : null;
  const hasFill = style.fillColor !== null;
  const hasFontColor = style.fontColor !== null;
  const hasUnresolvedColor =
    (style.fillColor !== null && !style.fillColor.resolved) ||
    (style.fontColor !== null && !style.fontColor.resolved);

  const hasCustomNumFmt =
    style.numberFormat !== null && style.numberFormat !== "General";

  const isDefaultVisualStyle =
    !hasFill &&
    !hasFontColor &&
    !style.bold &&
    !style.italic &&
    !style.underline &&
    style.border === null &&
    !hasCustomNumFmt;

  return {
    fingerprintId: `style_${fnv1aHex(styleKey)}`,
    styleKey,
    isDefaultVisualStyle,
    hasUnresolvedColor,
    properties: {
      fillHex,
      fillSource: style.fillColor?.source ?? null,
      fillResolved: style.fillColor ? style.fillColor.resolved : true,
      fillPattern: style.fillPattern ?? null,
      fontHex,
      fontSource: style.fontColor?.source ?? null,
      fontResolved: style.fontColor ? style.fontColor.resolved : true,
      bold: style.bold,
      italic: style.italic,
      underline: style.underline,
      border: style.border,
      alignment: style.alignment,
      numberFormat: style.numberFormat,
    },
  };
}
