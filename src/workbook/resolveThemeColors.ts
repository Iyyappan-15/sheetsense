/**
 * src/workbook/resolveThemeColors.ts
 *
 * OOXML color resolution:
 *   - Explicit ARGB / RGB hex values
 *   - Theme color indices mapped against xl/theme/theme1.xml <a:clrScheme>
 *   - Official OOXML HLS luminance tint math
 *   - Standard legacy indexed color palette (indices 0..63)
 *   - Transparent UNSUPPORTED reporting for unknown/auto/unresolved colors
 *
 * Never silently substitutes a wrong color when resolution fails.
 */

import { XMLParser } from "fast-xml-parser";
import type { ResolvedColor } from "./workbookTypes";

// Office OOXML theme index mapping:
// 0: lt1, 1: dk1, 2: lt2, 3: dk2, 4..9: accent1..accent6, 10: hlink, 11: folHlink
const THEME_INDEX_TO_SLOT: Record<number, string> = {
  0: "lt1",
  1: "dk1",
  2: "lt2",
  3: "dk2",
  4: "accent1",
  5: "accent2",
  6: "accent3",
  7: "accent4",
  8: "accent5",
  9: "accent6",
  10: "hlink",
  11: "folHlink",
};

// Default Office 2013+ fallback palette when theme1.xml is absent
const DEFAULT_THEME_SLOTS: Record<string, string> = {
  lt1: "#FFFFFF",
  dk1: "#000000",
  lt2: "#E7E6E6",
  dk2: "#44546A",
  accent1: "#4472C4",
  accent2: "#ED7D31",
  accent3: "#A5A5A5",
  accent4: "#FFC000",
  accent5: "#5B9BD5",
  accent6: "#70AD47",
  hlink: "#0563C1",
  folHlink: "#954F72",
};

// Standard Excel legacy indexed colors (ECMA-376 section 18.8.27, indices 0..63)
const INDEXED_PALETTE: Record<number, string> = {
  0: "#000000", 1: "#FFFFFF", 2: "#FF0000", 3: "#00FF00",
  4: "#0000FF", 5: "#FFFF00", 6: "#FF00FF", 7: "#00FFFF",
  8: "#000000", 9: "#FFFFFF", 10: "#FF0000", 11: "#00FF00",
  12: "#0000FF", 13: "#FFFF00", 14: "#FF00FF", 15: "#00FFFF",
  16: "#800000", 17: "#008000", 18: "#000080", 19: "#808000",
  20: "#800080", 21: "#008080", 22: "#C0C0C0", 23: "#808080",
  24: "#9999FF", 25: "#993366", 26: "#FFFFCC", 27: "#CCFFFF",
  28: "#660066", 29: "#FF8080", 30: "#0066CC", 31: "#CCCCFF",
  32: "#000080", 33: "#FF00FF", 34: "#FFFF00", 35: "#00FFFF",
  36: "#800080", 37: "#800000", 38: "#008080", 39: "#0000FF",
  40: "#00CCFF", 41: "#CCFFFF", 42: "#CCFFCC", 43: "#FFFF99",
  44: "#99CCFF", 45: "#FF99CC", 46: "#CC99FF", 47: "#FFCC99",
  48: "#3366FF", 49: "#33CCCC", 50: "#99CC00", 51: "#FFCC00",
  52: "#FF9900", 53: "#FF6600", 54: "#666699", 55: "#969696",
  56: "#003366", 57: "#339966", 58: "#003300", 59: "#333300",
  60: "#993300", 61: "#993366", 62: "#333399", 63: "#333333",
};

const xmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
});

function rgbToHls(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255;
  const gn = g / 255;
  const bn = b / 255;
  const max = Math.max(rn, gn, bn);
  const min = Math.min(rn, gn, bn);
  const l = (max + min) / 2;
  let h = 0;
  let s = 0;

  if (max !== min) {
    const d = max - min;
    s = l > 0.5 ? d / (2 - max - min) : d / (max + min);
    switch (max) {
      case rn:
        h = (gn - bn) / d + (gn < bn ? 6 : 0);
        break;
      case gn:
        h = (bn - rn) / d + 2;
        break;
      case bn:
        h = (rn - gn) / d + 4;
        break;
    }
    h /= 6;
  }

  return [h, l, s];
}

function hueToRgb(p: number, q: number, tInput: number): number {
  let t = tInput;
  if (t < 0) t += 1;
  if (t > 1) t -= 1;
  if (t < 1 / 6) return p + (q - p) * 6 * t;
  if (t < 1 / 2) return q;
  if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6;
  return p;
}

function hlsToRgb(h: number, l: number, s: number): [number, number, number] {
  if (s === 0) {
    const v = Math.round(l * 255);
    return [v, v, v];
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s;
  const p = 2 * l - q;
  const r = Math.round(hueToRgb(p, q, h + 1 / 3) * 255);
  const g = Math.round(hueToRgb(p, q, h) * 255);
  const b = Math.round(hueToRgb(p, q, h - 1 / 3) * 255);
  return [r, g, b];
}

/**
 * Applies OOXML luminance tint transformation in HLS space:
 *   tint > 0: L' = L * (1 - tint) + tint
 *   tint < 0: L' = L * (1 + tint)
 */
export function applyOoxmlTint(baseHex: string, tint: number): string {
  const clean = baseHex.replace("#", "").trim();
  if (!/^[0-9A-Fa-f]{6}$/.test(clean)) {
    throw new Error(`Invalid base hex color: ${baseHex}`);
  }
  if (tint === 0 || Number.isNaN(tint)) {
    return `#${clean.toUpperCase()}`;
  }

  const clampedTint = Math.max(-1, Math.min(1, tint));
  const r = parseInt(clean.slice(0, 2), 16);
  const g = parseInt(clean.slice(2, 4), 16);
  const b = parseInt(clean.slice(4, 6), 16);

  const [h, l, s] = rgbToHls(r, g, b);
  const newL =
    clampedTint > 0 ? l * (1 - clampedTint) + clampedTint : l * (1 + clampedTint);
  const clampedL = Math.max(0, Math.min(1, newL));
  const [nr, ng, nb] = hlsToRgb(h, clampedL, s);

  return (
    "#" +
    [nr, ng, nb]
      .map((v) => Math.max(0, Math.min(255, v)).toString(16).padStart(2, "0").toUpperCase())
      .join("")
  );
}

/**
 * Parses xl/theme/theme1.xml into a themeIndex -> #RRGGBB map.
 * Falls back to standard Office palette slots only for missing slots when XML is absent.
 */
export function parseThemePalette(themeXmlText: string | undefined): Record<number, string> {
  const slots: Record<string, string> = { ...DEFAULT_THEME_SLOTS };

  if (themeXmlText) {
    try {
      const doc = xmlParser.parse(themeXmlText) as Record<string, unknown>;
      const theme = (doc["a:theme"] ?? doc["theme"]) as Record<string, unknown> | undefined;
      const elements = (theme?.["a:themeElements"] ?? theme?.["themeElements"]) as Record<string, unknown> | undefined;
      const clrScheme = (elements?.["a:clrScheme"] ?? elements?.["clrScheme"]) as Record<string, unknown> | undefined;

      if (clrScheme) {
        for (const slotName of Object.values(THEME_INDEX_TO_SLOT)) {
          const node = (clrScheme[`a:${slotName}`] ?? clrScheme[slotName]) as Record<string, unknown> | undefined;
          if (!node) continue;
          const srgb = (node["a:srgbClr"] ?? node["srgbClr"]) as Record<string, unknown> | undefined;
          const sys = (node["a:sysClr"] ?? node["sysClr"]) as Record<string, unknown> | undefined;
          const hexVal = (srgb?.["@_val"] ?? sys?.["@_lastClr"]) as string | undefined;
          if (hexVal && /^[0-9A-Fa-f]{6}$/.test(hexVal)) {
            slots[slotName] = `#${hexVal.toUpperCase()}`;
          }
        }
      }
    } catch {
      // Keep default slots if theme XML is malformed; callers can still inspect hasThemeXml
    }
  }

  const palette: Record<number, string> = {};
  for (const [idxStr, slotName] of Object.entries(THEME_INDEX_TO_SLOT)) {
    const idx = Number(idxStr);
    if (slots[slotName]) {
      palette[idx] = slots[slotName];
    }
  }
  return palette;
}

export interface RawOoxmlColor {
  rgb?: string;
  argb?: string;
  theme?: number;
  tint?: number;
  indexed?: number;
  auto?: boolean;
}

/**
 * Normalizes an OOXML color object (rgb/argb, theme+tint, indexed, auto)
 * into a ResolvedColor with explicit provenance and unsupported reporting.
 */
export function resolveOoxmlColor(
  raw: RawOoxmlColor | undefined | null,
  themePalette: Record<number, string>
): ResolvedColor | null {
  if (!raw) return null;

  if (raw.auto) {
    return {
      hex: null,
      source: "auto",
      resolved: false,
      reason: "Automatic system/theme color without explicit value",
    };
  }

  const argbOrRgb = raw.argb ?? raw.rgb;
  if (argbOrRgb && typeof argbOrRgb === "string") {
    const clean = argbOrRgb.replace("#", "").trim().toUpperCase();
    if (/^[0-9A-F]{8}$/.test(clean)) {
      // Alpha 00 means transparent / no color
      if (clean.startsWith("00")) {
        return null;
      }
      return {
        hex: `#${clean.slice(2)}`,
        source: "rgb",
        rawArgb: clean,
        resolved: true,
      };
    }
    if (/^[0-9A-F]{6}$/.test(clean)) {
      return {
        hex: `#${clean}`,
        source: "rgb",
        rawArgb: `FF${clean}`,
        resolved: true,
      };
    }
    return {
      hex: null,
      source: "unsupported",
      rawArgb: argbOrRgb,
      resolved: false,
      reason: `Unsupported RGB/ARGB format: ${argbOrRgb}`,
    };
  }

  if (typeof raw.theme === "number") {
    const baseHex = themePalette[raw.theme];
    if (!baseHex) {
      return {
        hex: null,
        source: "unsupported",
        themeIndex: raw.theme,
        tint: raw.tint,
        resolved: false,
        reason: `Unsupported theme index: ${raw.theme}`,
      };
    }

    const tint = typeof raw.tint === "number" ? raw.tint : 0;
    if (tint < -1 || tint > 1 || Number.isNaN(tint)) {
      return {
        hex: null,
        source: "unsupported",
        themeIndex: raw.theme,
        tint: raw.tint,
        resolved: false,
        reason: `Out-of-range tint value: ${raw.tint}`,
      };
    }

    return {
      hex: applyOoxmlTint(baseHex, tint),
      source: "theme",
      themeIndex: raw.theme,
      tint,
      resolved: true,
    };
  }

  if (typeof raw.indexed === "number") {
    // 64 = System Foreground, 65 = System Background (not concrete hex colors)
    const hex = INDEXED_PALETTE[raw.indexed];
    if (!hex) {
      return {
        hex: null,
        source: "unsupported",
        indexed: raw.indexed,
        resolved: false,
        reason: `Unsupported indexed color: ${raw.indexed}`,
      };
    }
    return {
      hex,
      source: "indexed",
      indexed: raw.indexed,
      resolved: true,
    };
  }

  return {
    hex: null,
    source: "unsupported",
    resolved: false,
    reason: "Unrecognized color representation",
  };
}
