/**
 * src/workbook/extractCells.ts
 *
 * Extracts cell values, addresses, sparse rows, shared/inline strings,
 * formula metadata + cached results (never evaluated), merged cell ranges,
 * and normalized CellStyleInfo for a worksheet.
 */

import type ExcelJS from "exceljs";
import type {
  CellStyleInfo,
  CellValueType,
  ParseWarning,
  WorkbookCell,
} from "./workbookTypes";
import {
  computeNormalizedStyleKey,
  extractStyleFromExcelJS,
  type ParsedStylesTable,
} from "./extractStyles";

function colLettersToNumber(letters: string): number {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num;
}

function parseCellCoords(address: string): { row: number; col: number } {
  const m = address.match(/^([A-Z]+)(\d+)$/i);
  if (!m) return { row: 0, col: 0 };
  return {
    col: colLettersToNumber(m[1].toUpperCase()),
    row: Number(m[2]),
  };
}

function isRangeMatch(row: number, col: number, rangeStr: string): boolean {
  const m = rangeStr.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!m) return false;
  const c1 = colLettersToNumber(m[1].toUpperCase());
  const r1 = Number(m[2]);
  const c2 = colLettersToNumber(m[3].toUpperCase());
  const r2 = Number(m[4]);
  return row >= r1 && row <= r2 && col >= c1 && col <= c2;
}

function extractXmlInlineText(isNode: Record<string, unknown> | undefined): string {
  if (!isNode) return "";
  if (typeof isNode.t === "string") return isNode.t;
  if (isNode.t && typeof (isNode.t as Record<string, unknown>)["#text"] === "string") {
    return String((isNode.t as Record<string, unknown>)["#text"]);
  }
  const runs = isNode.r;
  if (Array.isArray(runs)) {
    return runs
      .map((r) => {
        const t = (r as Record<string, unknown>)?.t;
        if (typeof t === "string") return t;
        if (t && typeof (t as Record<string, unknown>)["#text"] === "string") {
          return String((t as Record<string, unknown>)["#text"]);
        }
        return "";
      })
      .join("");
  }
  return "";
}

function formatExcelJsValue(val: ExcelJS.CellValue): {
  value: WorkbookCell["value"];
  displayText: string;
  valueType: CellValueType;
  formula?: string;
  cachedValue?: WorkbookCell["value"];
  hasMissingCachedValue?: boolean;
} {
  if (val === null || val === undefined) {
    return { value: null, displayText: "", valueType: "empty" };
  }
  if (val instanceof Date) {
    return { value: val, displayText: val.toISOString(), valueType: "date" };
  }
  if (typeof val === "number") {
    return { value: val, displayText: String(val), valueType: "number" };
  }
  if (typeof val === "boolean") {
    return { value: val, displayText: val ? "TRUE" : "FALSE", valueType: "boolean" };
  }
  if (typeof val === "string") {
    return { value: val, displayText: val, valueType: "string" };
  }
  if (typeof val === "object") {
    if ("formula" in val && typeof val.formula === "string") {
      const hasResult = "result" in val && val.result !== undefined && val.result !== null;
      const rawResult = hasResult ? (val.result as unknown) : null;
      let cached: WorkbookCell["value"] = null;
      if (
        typeof rawResult === "string" ||
        typeof rawResult === "number" ||
        typeof rawResult === "boolean" ||
        rawResult instanceof Date
      ) {
        cached = rawResult;
      } else if (rawResult && typeof rawResult === "object" && "error" in rawResult) {
        cached = String((rawResult as { error: string }).error);
      }
      return {
        value: cached,
        displayText: cached !== null ? String(cached) : `=${val.formula}`,
        valueType: "formula",
        formula: val.formula,
        cachedValue: cached,
        hasMissingCachedValue: !hasResult,
      };
    }
    if ("richText" in val && Array.isArray(val.richText)) {
      const text = val.richText.map((rt) => rt.text).join("");
      return { value: text, displayText: text, valueType: "string" };
    }
    if ("text" in val && typeof val.text === "string") {
      return { value: val.text, displayText: val.text, valueType: "string" };
    }
    if ("error" in val) {
      const errStr = String(val.error);
      return { value: errStr, displayText: errStr, valueType: "error" };
    }
  }
  return { value: String(val), displayText: String(val), valueType: "string" };
}

const DEFAULT_EMPTY_STYLE: CellStyleInfo = {
  styleKey: computeNormalizedStyleKey({
    fillColor: null,
    fontColor: null,
    bold: false,
    italic: false,
    underline: false,
    border: null,
    alignment: null,
    numberFormat: "General",
  }),
  fillColor: null,
  fontColor: null,
  bold: false,
  italic: false,
  underline: false,
  border: null,
  alignment: null,
  numberFormat: "General",
};

export function extractWorksheetCells(params: {
  sheetName: string;
  worksheetNode: Record<string, unknown> | undefined;
  excelWorksheet: ExcelJS.Worksheet | undefined;
  sharedStrings: string[];
  stylesTable: ParsedStylesTable;
  themePalette: Record<number, string>;
  warnings: ParseWarning[];
}): {
  cells: WorkbookCell[];
  cellMap: Record<string, WorkbookCell>;
  mergedRanges: string[];
  rowCount: number;
  columnCount: number;
} {
  const {
    sheetName,
    worksheetNode,
    excelWorksheet,
    sharedStrings,
    stylesTable,
    themePalette,
    warnings,
  } = params;

  // Collect merged ranges from XML <mergeCells> and/or ExcelJS
  const mergedRangeSet = new Set<string>();
  const mergeCellsNode = worksheetNode?.mergeCells as Record<string, unknown> | undefined;
  const xmlMerges = (mergeCellsNode?.mergeCell ?? []) as Array<Record<string, unknown>>;
  for (const m of xmlMerges) {
    const ref = m["@_ref"] as string | undefined;
    if (ref) mergedRangeSet.add(ref);
  }
  if (excelWorksheet?.model?.merges) {
    for (const ref of excelWorksheet.model.merges) {
      mergedRangeSet.add(ref);
    }
  }
  const mergedRanges = Array.from(mergedRangeSet);

  // Build fast lookup from XML <sheetData><row><c>
  const xmlCellMap = new Map<string, Record<string, unknown>>();
  const sheetData = worksheetNode?.sheetData as Record<string, unknown> | undefined;
  const rows = (sheetData?.row ?? []) as Array<Record<string, unknown>>;
  for (const rowNode of rows) {
    const cNodes = (rowNode.c ?? []) as Array<Record<string, unknown>>;
    for (const cNode of cNodes) {
      const ref = cNode["@_r"] as string | undefined;
      if (ref) xmlCellMap.set(ref.toUpperCase(), cNode);
    }
  }

  // Gather all known cell addresses from both XML and ExcelJS
  const allAddresses = new Set<string>(xmlCellMap.keys());
  if (excelWorksheet) {
    excelWorksheet.eachRow({ includeEmpty: false }, (row) => {
      row.eachCell({ includeEmpty: false }, (cell) => {
        allAddresses.add(cell.address.toUpperCase());
      });
    });
  }

  const cells: WorkbookCell[] = [];
  const cellMap: Record<string, WorkbookCell> = {};
  let maxRow = 0;
  let maxCol = 0;

  for (const address of allAddresses) {
    const { row, col } = parseCellCoords(address);
    if (row === 0 || col === 0) continue;

    const xmlCell = xmlCellMap.get(address);
    const styleId =
      xmlCell && xmlCell["@_s"] !== undefined ? Number(xmlCell["@_s"]) : undefined;

    const excelCell = excelWorksheet?.getCell(address);
    let style: CellStyleInfo = DEFAULT_EMPTY_STYLE;
    if (styleId !== undefined && stylesTable.cellXfs[styleId]) {
      style = stylesTable.cellXfs[styleId];
    } else if (excelCell?.style) {
      style = extractStyleFromExcelJS(excelCell.style, themePalette, styleId);
    }

    // Determine value + formula metadata
    let parsedVal = excelCell
      ? formatExcelJsValue(excelCell.value)
      : { value: null, displayText: "", valueType: "empty" as CellValueType };

    let isInlineString = false;
    if (xmlCell) {
      const cellType = xmlCell["@_t"] as string | undefined;
      if (cellType === "inlineStr") {
        isInlineString = true;
        if (parsedVal.valueType === "empty") {
          const text = extractXmlInlineText(xmlCell.is as Record<string, unknown> | undefined);
          parsedVal = { value: text, displayText: text, valueType: "string" };
        }
      } else if (cellType === "s" && parsedVal.valueType === "empty") {
        const ssIdx = Number(xmlCell.v);
        const ssVal = sharedStrings[ssIdx] ?? "";
        parsedVal = { value: ssVal, displayText: ssVal, valueType: "string" };
      }

      // Cross-check formula & cached value in XML
      if (xmlCell.f !== undefined) {
        const fText =
          typeof xmlCell.f === "string"
            ? xmlCell.f
            : String((xmlCell.f as Record<string, unknown>)["#text"] ?? "");
        const hasXmlCached = xmlCell.v !== undefined && xmlCell.v !== null && xmlCell.v !== "";
        if (!parsedVal.formula && fText) {
          parsedVal.formula = fText;
          parsedVal.valueType = "formula";
        }
        if (!hasXmlCached && parsedVal.hasMissingCachedValue !== false) {
          parsedVal.hasMissingCachedValue = true;
        }
      }
    }

    if (parsedVal.hasMissingCachedValue && parsedVal.formula) {
      warnings.push({
        code: "MISSING_CACHED_FORMULA_VALUE",
        sheetName,
        cellAddress: address,
        message: `Formula "=${parsedVal.formula}" has no cached result; formula was not recalculated.`,
      });
    }

    // Keep populated cells OR cells that carry meaningful visual styling (fill/border)
    const hasVisualStyle =
      (style.fillColor !== null && style.fillColor.hex !== null) ||
      style.border !== null;
    if (parsedVal.valueType === "empty" && !hasVisualStyle) {
      continue;
    }

    const mergedRange = mergedRanges.find((mr) => isRangeMatch(row, col, mr));

    maxRow = Math.max(maxRow, row);
    maxCol = Math.max(maxCol, col);

    const cellRecord: WorkbookCell = {
      address,
      row,
      column: col,
      value: parsedVal.value,
      displayText: parsedVal.displayText,
      valueType: parsedVal.valueType,
      formula: parsedVal.formula,
      cachedValue: parsedVal.cachedValue,
      hasMissingCachedValue: parsedVal.hasMissingCachedValue,
      isInlineString: isInlineString || undefined,
      mergedRange,
      style,
      conditionalMatches: [],
    };

    cells.push(cellRecord);
    cellMap[address] = cellRecord;
  }

  // Sort deterministically by row then column
  cells.sort((a, b) => (a.row !== b.row ? a.row - b.row : a.column - b.column));

  return {
    cells,
    cellMap,
    mergedRanges,
    rowCount: maxRow,
    columnCount: maxCol,
  };
}
