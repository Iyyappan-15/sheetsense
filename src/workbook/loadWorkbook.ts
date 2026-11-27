/**
 * src/workbook/loadWorkbook.ts
 *
 * Browser-safe hybrid XLSX loader:
 *   - Validates file extension, size, and cell count limits
 *   - Unzips archive with fflate (handles malformed ZIPs cleanly)
 *   - Resolves worksheet paths via xl/workbook.xml + xl/_rels/workbook.xml.rels
 *     (never assumes the first worksheet is sheet1.xml)
 *   - Parses sharedStrings, theme1, styles, and worksheet XML once per part
 *   - Combines with ExcelJS for values, dates, and merged cell metadata
 *   - Never modifies, re-saves, or uploads the original workbook
 */

import ExcelJS from "exceljs";
import { unzipSync, strFromU8 } from "fflate";
import { XMLParser } from "fast-xml-parser";
import {
  WorkbookParseError,
  type ParsedWorkbook,
  type ParsedWorksheet,
  type ParseWarning,
  type UnsupportedFeature,
  type WorkbookParseOptions,
} from "./workbookTypes";
import { parseThemePalette } from "./resolveThemeColors";
import { parseStylesXml } from "./extractStyles";
import {
  extractConditionalRulesFromWorksheetXml,
  evaluateConditionalRulesForSheet,
} from "./extractConditionalRules";
import { extractWorksheetCells } from "./extractCells";

const DEFAULT_MAX_FILE_SIZE_BYTES = 25 * 1024 * 1024; // 25 MB
const DEFAULT_MAX_CELL_COUNT = 150_000;

const workbookXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  isArray: (name) => ["sheet", "Relationship", "si", "r"].includes(name),
});

const worksheetXmlParser = new XMLParser({
  ignoreAttributes: false,
  attributeNamePrefix: "@_",
  isArray: (name) =>
    ["row", "c", "conditionalFormatting", "cfRule", "cfvo", "color", "formula", "mergeCell"].includes(name),
});

function normalizeZipPath(target: string): string {
  const cleaned = target.replace(/\\/g, "/").replace(/^\/+/, "");
  if (cleaned.startsWith("xl/")) return cleaned;
  return `xl/${cleaned}`;
}

function parseSharedStrings(xmlText: string | undefined): string[] {
  if (!xmlText) return [];
  const doc = workbookXmlParser.parse(xmlText) as Record<string, unknown>;
  const sst = doc.sst as Record<string, unknown> | undefined;
  const items = (sst?.si ?? []) as Array<Record<string, unknown>>;
  return items.map((si) => {
    if (typeof si.t === "string") return si.t;
    if (si.t && typeof (si.t as Record<string, unknown>)["#text"] === "string") {
      return String((si.t as Record<string, unknown>)["#text"]);
    }
    const runs = (si.r ?? []) as Array<Record<string, unknown>>;
    return runs
      .map((r) => {
        if (typeof r.t === "string") return r.t;
        if (r.t && typeof (r.t as Record<string, unknown>)["#text"] === "string") {
          return String((r.t as Record<string, unknown>)["#text"]);
        }
        return "";
      })
      .join("");
  });
}

interface SheetRelationshipEntry {
  sheetId: number;
  name: string;
  relationshipId: string;
  xmlPath: string;
}

function resolveWorkbookSheets(
  zip: Record<string, Uint8Array>,
  warnings: ParseWarning[]
): SheetRelationshipEntry[] {
  const workbookBytes = zip["xl/workbook.xml"];
  if (!workbookBytes) {
    throw new WorkbookParseError(
      "MISSING_WORKBOOK_XML",
      "Invalid XLSX archive: xl/workbook.xml is missing."
    );
  }

  const workbookDoc = workbookXmlParser.parse(strFromU8(workbookBytes)) as Record<string, unknown>;
  const wbNode = workbookDoc.workbook as Record<string, unknown> | undefined;
  const sheetsNode = wbNode?.sheets as Record<string, unknown> | undefined;
  const sheetNodes = (sheetsNode?.sheet ?? []) as Array<Record<string, unknown>>;

  const relsMap = new Map<string, string>();
  const relsBytes = zip["xl/_rels/workbook.xml.rels"];
  if (relsBytes) {
    const relsDoc = workbookXmlParser.parse(strFromU8(relsBytes)) as Record<string, unknown>;
    const relsRoot = relsDoc.Relationships as Record<string, unknown> | undefined;
    const rels = (relsRoot?.Relationship ?? []) as Array<Record<string, unknown>>;
    for (const rel of rels) {
      const id = rel["@_Id"] as string | undefined;
      const target = rel["@_Target"] as string | undefined;
      if (id && target) {
        relsMap.set(id, normalizeZipPath(target));
      }
    }
  } else {
    warnings.push({
      code: "MISSING_WORKBOOK_RELS",
      message: "xl/_rels/workbook.xml.rels is missing; worksheet path resolution may be incomplete.",
    });
  }

  const resolved: SheetRelationshipEntry[] = [];
  for (const s of sheetNodes) {
    const name = String(s["@_name"] ?? "");
    const sheetId = Number(s["@_sheetId"] ?? 0);
    const relId = String(s["@_r:id"] ?? "");
    const xmlPath = relsMap.get(relId) ?? "";

    if (!xmlPath || !zip[xmlPath]) {
      warnings.push({
        code: "MISSING_WORKSHEET_XML",
        sheetName: name,
        message: `Could not resolve XML target for worksheet "${name}" (r:id="${relId}").`,
      });
    }

    resolved.push({
      sheetId,
      name,
      relationshipId: relId,
      xmlPath,
    });
  }

  return resolved;
}

export async function loadWorkbookFromFile(
  file: File,
  options?: WorkbookParseOptions
): Promise<ParsedWorkbook> {
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    throw new WorkbookParseError(
      "INVALID_FILE_TYPE",
      `Unsupported file type for "${file.name}". Only .xlsx workbooks are supported.`
    );
  }
  const maxBytes = options?.maxFileSizeBytes ?? DEFAULT_MAX_FILE_SIZE_BYTES;
  if (file.size > maxBytes) {
    throw new WorkbookParseError(
      "FILE_TOO_LARGE",
      `Workbook "${file.name}" (${(file.size / (1024 * 1024)).toFixed(1)} MB) exceeds the ${(maxBytes / (1024 * 1024)).toFixed(0)} MB limit.`
    );
  }
  const buffer = await file.arrayBuffer();
  return loadWorkbookFromArrayBuffer(buffer, file.name, options);
}

export async function loadWorkbookFromArrayBuffer(
  buffer: ArrayBuffer,
  fileName = "workbook.xlsx",
  options?: WorkbookParseOptions
): Promise<ParsedWorkbook> {
  const startTime = performance.now();
  const maxBytes = options?.maxFileSizeBytes ?? DEFAULT_MAX_FILE_SIZE_BYTES;
  const maxCells = options?.maxCellCount ?? DEFAULT_MAX_CELL_COUNT;

  if (buffer.byteLength > maxBytes) {
    throw new WorkbookParseError(
      "FILE_TOO_LARGE",
      `Workbook "${fileName}" exceeds the ${(maxBytes / (1024 * 1024)).toFixed(0)} MB limit.`
    );
  }

  let zip: Record<string, Uint8Array>;
  try {
    zip = unzipSync(new Uint8Array(buffer));
  } catch (err) {
    throw new WorkbookParseError(
      "MALFORMED_ZIP",
      `Failed to decompress "${fileName}": malformed XLSX/ZIP archive (${String(err)}).`
    );
  }

  const warnings: ParseWarning[] = [];
  const unsupportedFeatures: UnsupportedFeature[] = [];

  // 1. Resolve worksheets via workbook.xml + workbook.xml.rels
  const sheetEntries = resolveWorkbookSheets(zip, warnings);

  // 2. Parse theme, styles, and sharedStrings once per workbook
  const themeXmlBytes = zip["xl/theme/theme1.xml"];
  const themePalette = parseThemePalette(themeXmlBytes ? strFromU8(themeXmlBytes) : undefined);

  const stylesBytes = zip["xl/styles.xml"];
  const stylesTable = parseStylesXml(
    stylesBytes ? strFromU8(stylesBytes) : undefined,
    themePalette
  );

  const sharedStringsBytes = zip["xl/sharedStrings.xml"];
  const sharedStrings = parseSharedStrings(
    sharedStringsBytes ? strFromU8(sharedStringsBytes) : undefined
  );

  // 3. Load via ExcelJS for cell values, dates, and merged cell metadata
  const excelWb = new ExcelJS.Workbook();
  try {
    await excelWb.xlsx.load(buffer);
  } catch (err) {
    throw new WorkbookParseError(
      "PARSE_FAILED",
      `ExcelJS failed to load "${fileName}": ${String(err)}`
    );
  }

  // 4. Process each worksheet in workbook.xml order
  const worksheets: ParsedWorksheet[] = [];
  let totalPopulatedCells = 0;

  for (const entry of sheetEntries) {
    const wsBytes = entry.xmlPath ? zip[entry.xmlPath] : undefined;
    const wsDoc = wsBytes
      ? (worksheetXmlParser.parse(strFromU8(wsBytes)) as Record<string, unknown>)
      : undefined;
    const worksheetNode = wsDoc?.worksheet as Record<string, unknown> | undefined;
    const excelWs = excelWb.getWorksheet(entry.name);

    const { cells, cellMap, mergedRanges, rowCount, columnCount } = extractWorksheetCells({
      sheetName: entry.name,
      worksheetNode,
      excelWorksheet: excelWs,
      sharedStrings,
      stylesTable,
      themePalette,
      warnings,
    });

    totalPopulatedCells += cells.length;
    if (totalPopulatedCells > maxCells) {
      throw new WorkbookParseError(
        "CELL_LIMIT_EXCEEDED",
        `Workbook exceeds the ${maxCells.toLocaleString()} populated cell safety limit.`
      );
    }

    const { rules, unsupportedFeatures: cfUnsupported } =
      extractConditionalRulesFromWorksheetXml(
        worksheetNode,
        entry.name,
        stylesTable.dxfs,
        themePalette
      );

    unsupportedFeatures.push(...cfUnsupported);
    evaluateConditionalRulesForSheet(rules, cells);

    worksheets.push({
      sheetId: entry.sheetId,
      name: entry.name,
      relationshipId: entry.relationshipId,
      xmlPath: entry.xmlPath,
      rowCount,
      columnCount,
      populatedCellCount: cells.length,
      mergedRanges,
      cells,
      cellMap,
      conditionalRules: rules,
    });
  }

  const parseDurationMs = Math.round(performance.now() - startTime);

  return {
    metadata: {
      fileName,
      fileSizeBytes: buffer.byteLength,
      worksheetCount: worksheets.length,
      totalPopulatedCells,
      sharedStringCount: sharedStrings.length,
      hasThemeXml: Boolean(themeXmlBytes),
      parseDurationMs,
    },
    worksheets,
    themePalette,
    warnings,
    unsupportedFeatures,
  };
}
