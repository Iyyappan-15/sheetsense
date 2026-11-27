/**
 * src/workbook/extractConditionalRules.ts
 *
 * Parses <conditionalFormatting> definitions from worksheet XML and links
 * differential styles (dxfs) from xl/styles.xml.
 *
 * Supported rules (MVP):
 *   - Simple numeric cellIs rules (lessThan, lessThanOrEqual, greaterThan,
 *     greaterThanOrEqual, equal, notEqual, between, notBetween)
 *   - Simple 2-color / 3-color colorScale rules
 *
 * Unsupported rules (expression formulas, iconSet, dataBar, top10, etc.)
 * are explicitly marked UNSUPPORTED — never evaluated with eval().
 */

import type {
  CellStyleInfo,
  ConditionalFormattingRule,
  ConditionalRuleType,
  UnsupportedFeature,
  WorkbookCell,
} from "./workbookTypes";
import { resolveOoxmlColor, type RawOoxmlColor } from "./resolveThemeColors";

const SUPPORTED_CELL_IS_OPERATORS = new Set([
  "lessThan",
  "lessThanOrEqual",
  "greaterThan",
  "greaterThanOrEqual",
  "equal",
  "notEqual",
  "between",
  "notBetween",
]);

function colLettersToNumber(letters: string): number {
  let num = 0;
  for (let i = 0; i < letters.length; i++) {
    num = num * 26 + (letters.charCodeAt(i) - 64);
  }
  return num;
}

interface ParsedRange {
  startCol: number;
  startRow: number;
  endCol: number;
  endRow: number;
}

function parseSingleRange(rangeStr: string): ParsedRange | null {
  const clean = rangeStr.replace(/\$/g, "").trim();
  const match = clean.match(/^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/i);
  if (!match) return null;
  const c1 = colLettersToNumber(match[1].toUpperCase());
  const r1 = Number(match[2]);
  const c2 = match[3] ? colLettersToNumber(match[3].toUpperCase()) : c1;
  const r2 = match[4] ? Number(match[4]) : r1;
  return {
    startCol: Math.min(c1, c2),
    startRow: Math.min(r1, r2),
    endCol: Math.max(c1, c2),
    endRow: Math.max(r1, r2),
  };
}

export function isCellInSqref(row: number, col: number, sqref: string): boolean {
  const parts = sqref.trim().split(/\s+/);
  for (const part of parts) {
    const range = parseSingleRange(part);
    if (!range) continue;
    if (
      row >= range.startRow &&
      row <= range.endRow &&
      col >= range.startCol &&
      col <= range.endCol
    ) {
      return true;
    }
  }
  return false;
}

function normalizeRuleType(rawType: string | undefined): ConditionalRuleType {
  switch (rawType) {
    case "cellIs":
    case "colorScale":
    case "expression":
    case "iconSet":
    case "dataBar":
    case "top10":
    case "aboveAverage":
    case "containsText":
      return rawType;
    default:
      return "other";
  }
}

function parseNumericFormula(raw: string): number | null {
  const trimmed = raw.trim();
  if (!/^-?\d+(\.\d+)?$/.test(trimmed)) return null;
  const n = Number(trimmed);
  return Number.isFinite(n) ? n : null;
}

function evaluateCellIs(
  value: number,
  operator: string,
  nums: number[]
): boolean {
  const a = nums[0];
  const b = nums[1];
  switch (operator) {
    case "lessThan":
      return value < a;
    case "lessThanOrEqual":
      return value <= a;
    case "greaterThan":
      return value > a;
    case "greaterThanOrEqual":
      return value >= a;
    case "equal":
      return value === a;
    case "notEqual":
      return value !== a;
    case "between":
      return b !== undefined && value >= Math.min(a, b) && value <= Math.max(a, b);
    case "notBetween":
      return b !== undefined && (value < Math.min(a, b) || value > Math.max(a, b));
    default:
      return false;
  }
}

function interpolateHex(hexA: string, hexB: string, t: number): string {
  const clamped = Math.max(0, Math.min(1, t));
  const a = hexA.replace("#", "");
  const b = hexB.replace("#", "");
  const r1 = parseInt(a.slice(0, 2), 16);
  const g1 = parseInt(a.slice(2, 4), 16);
  const b1 = parseInt(a.slice(4, 6), 16);
  const r2 = parseInt(b.slice(0, 2), 16);
  const g2 = parseInt(b.slice(2, 4), 16);
  const b2 = parseInt(b.slice(4, 6), 16);

  const r = Math.round(r1 + (r2 - r1) * clamped);
  const g = Math.round(g1 + (g2 - g1) * clamped);
  const bl = Math.round(b1 + (b2 - b1) * clamped);
  return (
    "#" +
    [r, g, bl].map((v) => v.toString(16).padStart(2, "0").toUpperCase()).join("")
  );
}

/**
 * Extracts ConditionalFormattingRule[] from parsed worksheet XML <conditionalFormatting> nodes.
 */
export function extractConditionalRulesFromWorksheetXml(
  worksheetNode: Record<string, unknown> | undefined,
  sheetName: string,
  dxfs: Array<Partial<CellStyleInfo>>,
  themePalette: Record<number, string>
): {
  rules: ConditionalFormattingRule[];
  unsupportedFeatures: UnsupportedFeature[];
} {
  const rules: ConditionalFormattingRule[] = [];
  const unsupportedFeatures: UnsupportedFeature[] = [];

  if (!worksheetNode) return { rules, unsupportedFeatures };

  const cfBlocks = (worksheetNode.conditionalFormatting ?? []) as Array<Record<string, unknown>>;
  let ruleCounter = 0;

  for (const block of cfBlocks) {
    const sqref = String(block["@_sqref"] ?? "").trim();
    if (!sqref) continue;

    const cfRules = (block.cfRule ?? []) as Array<Record<string, unknown>>;
    for (const cfRule of cfRules) {
      ruleCounter++;
      const ruleId = `${sheetName}::cf-${ruleCounter}`;
      const rawType = cfRule["@_type"] as string | undefined;
      const type = normalizeRuleType(rawType);
      const priority = cfRule["@_priority"] !== undefined ? Number(cfRule["@_priority"]) : ruleCounter;
      const operator = cfRule["@_operator"] as string | undefined;
      const dxfId = cfRule["@_dxfId"] !== undefined ? Number(cfRule["@_dxfId"]) : undefined;
      const dxfStyle = dxfId !== undefined ? dxfs[dxfId] : undefined;

      const rawFormulae = (cfRule.formula ?? []) as Array<string | number>;
      const formulae = rawFormulae.map((f) => String(f));

      if (type === "cellIs") {
        const hasValidOp = operator !== undefined && SUPPORTED_CELL_IS_OPERATORS.has(operator);
        const parsedNums = formulae.map(parseNumericFormula);
        const allNumeric = parsedNums.length > 0 && parsedNums.every((n) => n !== null);

        if (hasValidOp && allNumeric) {
          rules.push({
            id: ruleId,
            sheetName,
            sqref,
            type,
            support: "SUPPORTED",
            priority,
            operator,
            formulae,
            dxfId,
            dxfStyle,
          });
        } else {
          const reason = !hasValidOp
            ? `Unsupported cellIs operator: ${operator ?? "none"}`
            : `Non-numeric or formula-based cellIs threshold (${formulae.join(", ")}) cannot be evaluated without formula execution`;
          rules.push({
            id: ruleId,
            sheetName,
            sqref,
            type,
            support: "UNSUPPORTED",
            priority,
            operator,
            formulae,
            dxfId,
            dxfStyle,
            unsupportedReason: reason,
          });
          unsupportedFeatures.push({
            feature: `Conditional Formatting (cellIs)`,
            sheetName,
            sqref,
            reason,
          });
        }
        continue;
      }

      if (type === "colorScale") {
        const csNode = cfRule.colorScale as Record<string, unknown> | undefined;
        const cfvos = (csNode?.cfvo ?? []) as Array<Record<string, unknown>>;
        const colors = (csNode?.color ?? []) as Array<Record<string, unknown>>;

        const stops = cfvos.map((cfvo, idx) => {
          const cNode = colors[idx];
          const rawColor: RawOoxmlColor = {
            rgb: cNode?.["@_rgb"] as string | undefined,
            theme: cNode?.["@_theme"] !== undefined ? Number(cNode["@_theme"]) : undefined,
            tint: cNode?.["@_tint"] !== undefined ? Number(cNode["@_tint"]) : undefined,
            indexed: cNode?.["@_indexed"] !== undefined ? Number(cNode["@_indexed"]) : undefined,
          };
          const resolved = resolveOoxmlColor(rawColor, themePalette);
          return {
            type: String(cfvo["@_type"] ?? "num"),
            value: cfvo["@_val"] !== undefined ? Number(cfvo["@_val"]) : undefined,
            colorHex: resolved?.hex ?? null,
          };
        });

        const supportedStops =
          (stops.length === 2 || stops.length === 3) &&
          stops.every(
            (s) =>
              s.colorHex !== null &&
              ["min", "max", "num", "percent", "percentile"].includes(s.type)
          );

        if (supportedStops) {
          rules.push({
            id: ruleId,
            sheetName,
            sqref,
            type,
            support: "SUPPORTED",
            priority,
            formulae,
            colorScaleStops: stops,
          });
        } else {
          const reason = "Unsupported colorScale stop configuration (formula or unresolved color)";
          rules.push({
            id: ruleId,
            sheetName,
            sqref,
            type,
            support: "UNSUPPORTED",
            priority,
            formulae,
            colorScaleStops: stops,
            unsupportedReason: reason,
          });
          unsupportedFeatures.push({
            feature: "Conditional Formatting (colorScale)",
            sheetName,
            sqref,
            reason,
          });
        }
        continue;
      }

      // All other types (expression, iconSet, dataBar, top10, etc.) -> UNSUPPORTED
      const reason = `Conditional formatting rule type "${rawType ?? "unknown"}" is not supported (no arbitrary formula execution)`;
      rules.push({
        id: ruleId,
        sheetName,
        sqref,
        type,
        support: "UNSUPPORTED",
        priority,
        operator,
        formulae,
        dxfId,
        dxfStyle,
        unsupportedReason: reason,
      });
      unsupportedFeatures.push({
        feature: `Conditional Formatting (${rawType ?? "unknown"})`,
        sheetName,
        sqref,
        reason,
      });
    }
  }

  rules.sort((a, b) => a.priority - b.priority);
  return { rules, unsupportedFeatures };
}

/**
 * Evaluates SUPPORTED conditional-formatting rules against numeric cell values.
 * Does NOT evaluate UNSUPPORTED rules and never fabricates matches.
 */
export function evaluateConditionalRulesForSheet(
  rules: ConditionalFormattingRule[],
  cells: WorkbookCell[]
): void {
  const supportedRules = rules.filter((r) => r.support === "SUPPORTED");
  if (supportedRules.length === 0) return;

  for (const rule of supportedRules) {
    const targetCells = cells.filter((c) => isCellInSqref(c.row, c.column, rule.sqref));
    if (targetCells.length === 0) continue;

    if (rule.type === "cellIs" && rule.operator) {
      const nums = rule.formulae.map((f) => Number(f));
      for (const cell of targetCells) {
        const numericVal =
          typeof cell.value === "number"
            ? cell.value
            : typeof cell.cachedValue === "number"
            ? cell.cachedValue
            : null;
        if (numericVal === null || Number.isNaN(numericVal)) continue;

        if (evaluateCellIs(numericVal, rule.operator, nums)) {
          cell.conditionalMatches.push({
            ruleId: rule.id,
            ruleType: "cellIs",
            priority: rule.priority,
            matched: true,
            effectiveFillHex: rule.dxfStyle?.fillColor?.hex ?? null,
            effectiveFontHex: rule.dxfStyle?.fontColor?.hex ?? null,
            effectiveBold: rule.dxfStyle?.bold,
            description: `cellIs ${rule.operator} ${rule.formulae.join(", ")}`,
          });
        }
      }
    } else if (rule.type === "colorScale" && rule.colorScaleStops) {
      const numericCells = targetCells
        .map((c) => ({
          cell: c,
          num:
            typeof c.value === "number"
              ? c.value
              : typeof c.cachedValue === "number"
              ? c.cachedValue
              : null,
        }))
        .filter((item): item is { cell: WorkbookCell; num: number } =>
          item.num !== null && !Number.isNaN(item.num)
        );

      if (numericCells.length === 0) continue;
      const values = numericCells.map((n) => n.num);
      const minVal = Math.min(...values);
      const maxVal = Math.max(...values);
      const span = maxVal - minVal;

      const stops = rule.colorScaleStops;
      for (const { cell, num } of numericCells) {
        const t = span === 0 ? 0.5 : (num - minVal) / span;
        let fillHex: string | null = null;
        if (stops.length === 2 && stops[0].colorHex && stops[1].colorHex) {
          fillHex = interpolateHex(stops[0].colorHex, stops[1].colorHex, t);
        } else if (
          stops.length === 3 &&
          stops[0].colorHex &&
          stops[1].colorHex &&
          stops[2].colorHex
        ) {
          fillHex =
            t <= 0.5
              ? interpolateHex(stops[0].colorHex, stops[1].colorHex, t * 2)
              : interpolateHex(stops[1].colorHex, stops[2].colorHex, (t - 0.5) * 2);
        }

        cell.conditionalMatches.push({
          ruleId: rule.id,
          ruleType: "colorScale",
          priority: rule.priority,
          matched: true,
          effectiveFillHex: fillHex,
          effectiveFontHex: null,
          description: `${stops.length}-color scale`,
        });
      }
    }
  }
}
