/**
 * src/workbook/extractStyles.ts
 *
 * Extracts cell formatting from xl/styles.xml (fonts, fills, borders,
 * numFmts, cellXfs, dxfs) and ExcelJS style objects, resolves colors via
 * resolveThemeColors.ts, and computes normalized styleKey fingerprints.
 */

import { XMLParser } from "fast-xml-parser";
import type ExcelJS from "exceljs";
import type {
  CellAlignmentInfo,
  CellBorderInfo,
  CellStyleInfo,
  ResolvedColor,
} from "./workbookTypes";
import { resolveOoxmlColor, type RawOoxmlColor } from "./resolveThemeColors";

// Built-in Excel number format IDs (ECMA-376 section 18.8.30)
const BUILTIN_NUM_FMTS: Record<number, string> = {
  0: "General",
  1: "0",
  2: "0.00",
  3: "#,##0",
  4: "#,##0.00",
  9: "0%",
  10: "0.00%",
  11: "0.00E+00",
  12: "# ?/?",
  13: "# ??/??",
  14: "mm-dd-yy",
  15: "d-mmm-yy",
  16: "d-mmm",
  17: "mmm-yy",
  18: "h:mm AM/PM",
  19: "h:mm:ss AM/PM",
  20: "h:mm",
  21: "h:mm:ss",
  22: "m/d/yy h:mm",
  49: "@",
};

const stylesXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  isArray: (name) =>
    ["numFmt", "font", "fill", "border", "xf", "dxf"].includes(name),
});

export interface ParsedStylesTable {
  cellXfs: CellStyleInfo[];
  dxfs: Array<Partial<CellStyleInfo>>;
}

function parseRawXmlColor(node: Record<string, unknown> | undefined): RawOoxmlColor | null {
  if (!node) return null;
  const raw: RawOoxmlColor = {};
  if (typeof node["@_rgb"] === "string") raw.rgb = node["@_rgb"];
  if (node["@_theme"] !== undefined) raw.theme = Number(node["@_theme"]);
  if (node["@_tint"] !== undefined) raw.tint = Number(node["@_tint"]);
  if (node["@_indexed"] !== undefined) raw.indexed = Number(node["@_indexed"]);
  if (node["@_auto"] === "1" || node["@_auto"] === true) raw.auto = true;
  if (
    raw.rgb === undefined &&
    raw.theme === undefined &&
    raw.indexed === undefined &&
    !raw.auto
  ) {
    return null;
  }
  return raw;
}

function normalizeColorKey(color: ResolvedColor | null): string {
  if (!color) return "none";
  if (color.resolved && color.hex) return color.hex;
  return `${color.source}:unresolved`;
}

/**
 * Computes a deterministic styleKey from normalized formatting properties,
 * independent of Excel's internal xf styleId.
 */
export function computeNormalizedStyleKey(
  style: Omit<CellStyleInfo, "styleId" | "styleKey">
): string {
  return JSON.stringify({
    fill: normalizeColorKey(style.fillColor),
    pattern: style.fillPattern ?? "none",
    fontColor: normalizeColorKey(style.fontColor),
    bold: style.bold,
    italic: style.italic,
    underline: style.underline,
    border: style.border
      ? `${style.border.top ?? ""}|${style.border.right ?? ""}|${style.border.bottom ?? ""}|${style.border.left ?? ""}`
      : "none",
    align: style.alignment
      ? `${style.alignment.horizontal ?? ""}|${style.alignment.vertical ?? ""}|${Boolean(style.alignment.wrapText)}`
      : "none",
    numFmt: style.numberFormat ?? "General",
  });
}

function parseBorderNode(borderNode: Record<string, unknown> | undefined): CellBorderInfo | null {
  if (!borderNode) return null;
  const top = (borderNode.top as Record<string, unknown> | undefined)?.["@_style"] as string | undefined;
  const right = (borderNode.right as Record<string, unknown> | undefined)?.["@_style"] as string | undefined;
  const bottom = (borderNode.bottom as Record<string, unknown> | undefined)?.["@_style"] as string | undefined;
  const left = (borderNode.left as Record<string, unknown> | undefined)?.["@_style"] as string | undefined;
  if (!top && !right && !bottom && !left) return null;
  return { top, right, bottom, left };
}

function parseFillNode(
  fillNode: Record<string, unknown> | undefined,
  themePalette: Record<number, string>,
  isDxf = false
): { fillColor: ResolvedColor | null; fillPattern?: string } {
  if (!fillNode) return { fillColor: null };
  const patternFill = fillNode.patternFill as Record<string, unknown> | undefined;
  if (!patternFill) {
    if (fillNode.gradientFill) {
      return {
        fillColor: {
          hex: null,
          source: "unsupported",
          resolved: false,
          reason: "Gradient fill is not supported in MVP",
        },
        fillPattern: "gradient",
      };
    }
    return { fillColor: null };
  }

  const patternType = patternFill["@_patternType"] as string | undefined;
  if (patternType === "none" || patternType === "gray125") {
    return { fillColor: null, fillPattern: patternType };
  }

  // In dxfs, ExcelJS/Excel often writes solid conditional fills in bgColor rather than fgColor
  const fgNode = patternFill.fgColor as Record<string, unknown> | undefined;
  const bgNode = patternFill.bgColor as Record<string, unknown> | undefined;
  const colorNode = isDxf ? (fgNode ?? bgNode) : (fgNode ?? (patternType === "solid" ? bgNode : undefined));
  const rawColor = parseRawXmlColor(colorNode);
  const resolved = resolveOoxmlColor(rawColor, themePalette);

  return {
    fillColor: resolved,
    fillPattern: patternType ?? (resolved ? "solid" : undefined),
  };
}

function parseFontNode(
  fontNode: Record<string, unknown> | undefined,
  themePalette: Record<number, string>
): {
  fontColor: ResolvedColor | null;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  fontName?: string;
  fontSize?: number;
} {
  if (!fontNode) {
    return { fontColor: null, bold: false, italic: false, underline: false };
  }
  const bold = fontNode.b !== undefined && (fontNode.b as Record<string, unknown>)?.["@_val"] !== "0";
  const italic = fontNode.i !== undefined && (fontNode.i as Record<string, unknown>)?.["@_val"] !== "0";
  const underline = fontNode.u !== undefined && (fontNode.u as Record<string, unknown>)?.["@_val"] !== "none";
  const colorNode = fontNode.color as Record<string, unknown> | undefined;
  const fontColor = resolveOoxmlColor(parseRawXmlColor(colorNode), themePalette);
  const nameNode = fontNode.name as Record<string, unknown> | undefined;
  const szNode = fontNode.sz as Record<string, unknown> | undefined;

  return {
    fontColor,
    bold,
    italic,
    underline,
    fontName: nameNode?.["@_val"] as string | undefined,
    fontSize: szNode?.["@_val"] !== undefined ? Number(szNode["@_val"]) : undefined,
  };
}

/**
 * Parses xl/styles.xml once per workbook into resolved cellXfs and dxfs tables.
 */
export function parseStylesXml(
  stylesXmlText: string | undefined,
  themePalette: Record<number, string>
): ParsedStylesTable {
  if (!stylesXmlText) {
    return { cellXfs: [], dxfs: [] };
  }

  const doc = stylesXmlParser.parse(stylesXmlText) as Record<string, unknown>;
  const root = doc.styleSheet as Record<string, unknown> | undefined;
  if (!root) return { cellXfs: [], dxfs: [] };

  const numFmtMap: Record<number, string> = { ...BUILTIN_NUM_FMTS };
  const numFmtsNode = root.numFmts as Record<string, unknown> | undefined;
  const numFmtArr = (numFmtsNode?.numFmt ?? []) as Array<Record<string, unknown>>;
  for (const nf of numFmtArr) {
    const id = Number(nf["@_numFmtId"]);
    const code = nf["@_formatCode"] as string | undefined;
    if (!Number.isNaN(id) && code) {
      numFmtMap[id] = code;
    }
  }

  const fontsArr = ((root.fonts as Record<string, unknown> | undefined)?.font ?? []) as Array<Record<string, unknown>>;
  const fillsArr = ((root.fills as Record<string, unknown> | undefined)?.fill ?? []) as Array<Record<string, unknown>>;
  const bordersArr = ((root.borders as Record<string, unknown> | undefined)?.border ?? []) as Array<Record<string, unknown>>;
  const xfsArr = ((root.cellXfs as Record<string, unknown> | undefined)?.xf ?? []) as Array<Record<string, unknown>>;
  const dxfsArr = ((root.dxfs as Record<string, unknown> | undefined)?.dxf ?? []) as Array<Record<string, unknown>>;

  const cellXfs: CellStyleInfo[] = xfsArr.map((xf, styleId) => {
    const fontId = xf["@_fontId"] !== undefined ? Number(xf["@_fontId"]) : 0;
    const fillId = xf["@_fillId"] !== undefined ? Number(xf["@_fillId"]) : 0;
    const borderId = xf["@_borderId"] !== undefined ? Number(xf["@_borderId"]) : 0;
    const numFmtId = xf["@_numFmtId"] !== undefined ? Number(xf["@_numFmtId"]) : 0;

    const fontInfo = parseFontNode(fontsArr[fontId], themePalette);
    const fillInfo = parseFillNode(fillsArr[fillId], themePalette, false);
    const border = parseBorderNode(bordersArr[borderId]);

    const alignNode = xf.alignment as Record<string, unknown> | undefined;
    const alignment: CellAlignmentInfo | null = alignNode
      ? {
          horizontal: alignNode["@_horizontal"] as string | undefined,
          vertical: alignNode["@_vertical"] as string | undefined,
          wrapText: alignNode["@_wrapText"] === "1" || alignNode["@_wrapText"] === true,
        }
      : null;

    const numberFormat = numFmtMap[numFmtId] ?? null;

    const baseStyle = {
      fillColor: fillInfo.fillColor,
      fillPattern: fillInfo.fillPattern,
      fontColor: fontInfo.fontColor,
      bold: fontInfo.bold,
      italic: fontInfo.italic,
      underline: fontInfo.underline,
      fontName: fontInfo.fontName,
      fontSize: fontInfo.fontSize,
      border,
      alignment,
      numberFormat,
    };

    return {
      styleId,
      styleKey: computeNormalizedStyleKey(baseStyle),
      ...baseStyle,
    };
  });

  const dxfs: Array<Partial<CellStyleInfo>> = dxfsArr.map((dxf) => {
    const rawFont = Array.isArray(dxf.font) ? dxf.font[0] : dxf.font;
    const rawFill = Array.isArray(dxf.fill) ? dxf.fill[0] : dxf.fill;
    const rawBorder = Array.isArray(dxf.border) ? dxf.border[0] : dxf.border;

    const fontInfo = rawFont
      ? parseFontNode(rawFont as Record<string, unknown>, themePalette)
      : undefined;
    const fillInfo = rawFill
      ? parseFillNode(rawFill as Record<string, unknown>, themePalette, true)
      : undefined;
    const border = rawBorder
      ? parseBorderNode(rawBorder as Record<string, unknown>)
      : undefined;

    return {
      fillColor: fillInfo?.fillColor ?? null,
      fillPattern: fillInfo?.fillPattern,
      fontColor: fontInfo?.fontColor ?? null,
      bold: fontInfo?.bold,
      italic: fontInfo?.italic,
      underline: fontInfo?.underline,
      border,
    };
  });

  return { cellXfs, dxfs };
}

/**
 * Fallback/cross-check style extraction directly from an ExcelJS Cell.style object.
 */
export function extractStyleFromExcelJS(
  excelStyle: Partial<ExcelJS.Style> | undefined,
  themePalette: Record<number, string>,
  styleId?: number
): CellStyleInfo {
  const fill = excelStyle?.fill;
  let fillColor: ResolvedColor | null = null;
  let fillPattern: string | undefined;

  if (fill && fill.type === "pattern" && fill.pattern !== "none") {
    fillPattern = fill.pattern;
    const fg = fill.fgColor as RawOoxmlColor | undefined;
    fillColor = resolveOoxmlColor(fg, themePalette);
  } else if (fill && fill.type === "gradient") {
    fillPattern = "gradient";
    fillColor = {
      hex: null,
      source: "unsupported",
      resolved: false,
      reason: "Gradient fill is not supported in MVP",
    };
  }

  const font = excelStyle?.font;
  const fontColor = resolveOoxmlColor(font?.color as RawOoxmlColor | undefined, themePalette);
  const bold = Boolean(font?.bold);
  const italic = Boolean(font?.italic);
  const underline = Boolean(font?.underline);

  const b = excelStyle?.border;
  const border: CellBorderInfo | null =
    b && (b.top?.style || b.right?.style || b.bottom?.style || b.left?.style)
      ? {
          top: b.top?.style,
          right: b.right?.style,
          bottom: b.bottom?.style,
          left: b.left?.style,
        }
      : null;

  const a = excelStyle?.alignment;
  const alignment: CellAlignmentInfo | null =
    a && (a.horizontal || a.vertical || a.wrapText)
      ? {
          horizontal: a.horizontal,
          vertical: a.vertical,
          wrapText: Boolean(a.wrapText),
        }
      : null;

  const numberFormat = excelStyle?.numFmt ?? null;

  const baseStyle = {
    fillColor,
    fillPattern,
    fontColor,
    bold,
    italic,
    underline,
    fontName: font?.name,
    fontSize: font?.size,
    border,
    alignment,
    numberFormat,
  };

  return {
    styleId,
    styleKey: computeNormalizedStyleKey(baseStyle),
    ...baseStyle,
  };
}
