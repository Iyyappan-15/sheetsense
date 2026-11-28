/**
 * src/components/RegionNavigator.tsx
 *
 * Stage 6 — Accessible Visual-Region Navigator & Classification Filter.
 *
 * Never relies on color alone — always displays explicit text classification badges.
 * Supports keyboard navigation (ArrowUp / ArrowDown / Enter / Space) and
 * filters out emphasis-only titles and legend cells by default.
 */

import { useRef, type KeyboardEvent } from "react";
import type { VisualRegion } from "../analysis/detectRegions";
import type {
  EvidenceClassification,
  EvidenceRecord,
} from "../analysis/evidenceTypes";

export type RegionFilter = "ALL" | EvidenceClassification;

export interface RegionNavigatorProps {
  worksheetName: string;
  regions: VisualRegion[];
  evidenceRecords: EvidenceRecord[];
  selectedRegionId: string | null;
  filter: RegionFilter;
  showSecondaryRegions: boolean;
  onFilterChange: (filter: RegionFilter) => void;
  onToggleShowSecondary: (show: boolean) => void;
  onSelectRegion: (regionId: string) => void;
}

const FILTER_OPTIONS: RegionFilter[] = [
  "ALL",
  "EXPLICIT",
  "RULE_DERIVED",
  "SUGGESTED",
  "UNKNOWN",
  "UNSUPPORTED",
];

function badgeClassForClassification(cls: EvidenceClassification): string {
  switch (cls) {
    case "EXPLICIT":
      return "border-emerald-700 bg-emerald-950/70 text-emerald-200";
    case "RULE_DERIVED":
      return "border-sky-700 bg-sky-950/70 text-sky-200";
    case "SUGGESTED":
      return "border-amber-700 bg-amber-950/70 text-amber-200";
    case "UNSUPPORTED":
      return "border-rose-700 bg-rose-950/70 text-rose-200";
    case "UNKNOWN":
    default:
      return "border-zinc-700 bg-zinc-900 text-zinc-300";
  }
}

export function RegionNavigator({
  worksheetName,
  regions,
  evidenceRecords,
  selectedRegionId,
  filter,
  showSecondaryRegions,
  onFilterChange,
  onToggleShowSecondary,
  onSelectRegion,
}: RegionNavigatorProps) {
  const listRef = useRef<HTMLUListElement>(null);

  const recordByRegionId = new Map<string, EvidenceRecord>();
  for (const rec of evidenceRecords) {
    recordByRegionId.set(rec.regionId, rec);
  }

  const sheetItems = regions
    .filter((r) => r.worksheet === worksheetName)
    .map((region) => ({
      region,
      record: recordByRegionId.get(region.regionId),
    }))
    .filter((item): item is { region: VisualRegion; record: EvidenceRecord } =>
      Boolean(item.record)
    );

  const visibleBase = showSecondaryRegions
    ? sheetItems
    : sheetItems.filter(
        ({ record }) => !record.isEmphasisOnly && !record.isLegendCell
      );

  const counts: Record<RegionFilter, number> = {
    ALL: visibleBase.length,
    EXPLICIT: 0,
    RULE_DERIVED: 0,
    SUGGESTED: 0,
    UNKNOWN: 0,
    UNSUPPORTED: 0,
  };
  for (const { record } of visibleBase) {
    counts[record.classification]++;
  }

  const filteredItems =
    filter === "ALL"
      ? visibleBase
      : visibleBase.filter(({ record }) => record.classification === filter);

  function handleItemKeyDown(e: KeyboardEvent<HTMLButtonElement>, index: number) {
    if (e.key !== "ArrowDown" && e.key !== "ArrowUp") return;
    e.preventDefault();
    const buttons = listRef.current?.querySelectorAll<HTMLButtonElement>(
      "button[data-region-item]"
    );
    if (!buttons || buttons.length === 0) return;
    const nextIdx =
      e.key === "ArrowDown"
        ? Math.min(buttons.length - 1, index + 1)
        : Math.max(0, index - 1);
    buttons[nextIdx]?.focus();
  }

  return (
    <section
      aria-labelledby="navigator-heading"
      className="rounded-xl border border-zinc-800 bg-zinc-900/70 p-5 space-y-4"
    >
      <div className="flex flex-wrap items-center justify-between gap-2">
        <h2 id="navigator-heading" className="text-lg font-semibold text-zinc-100">
          Visual Regions — <span className="text-sky-400">{worksheetName}</span>
        </h2>

        <label className="inline-flex items-center gap-2 text-xs text-zinc-300 cursor-pointer">
          <input
            type="checkbox"
            checked={showSecondaryRegions}
            onChange={(e) => onToggleShowSecondary(e.target.checked)}
            className="rounded border-zinc-600"
          />
          Show emphasis-only &amp; legend cells
        </label>
      </div>

      {/* Classification Filter Bar */}
      <div
        role="group"
        aria-label="Filter visual regions by evidence classification"
        className="flex flex-wrap gap-1.5"
      >
        {FILTER_OPTIONS.map((opt) => {
          const active = filter === opt;
          return (
            <button
              key={opt}
              type="button"
              aria-pressed={active}
              onClick={() => onFilterChange(opt)}
              className={`px-2.5 py-1 rounded-md text-xs font-medium border transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 ${
                active
                  ? "border-sky-500 bg-sky-950/70 text-sky-200"
                  : "border-zinc-800 bg-zinc-950 text-zinc-400 hover:border-zinc-600 hover:text-zinc-200"
              }`}
            >
              {opt} ({counts[opt]})
            </button>
          );
        })}
      </div>

      {/* Region List */}
      {filteredItems.length === 0 ? (
        <p className="text-sm text-zinc-400 py-6 text-center border border-zinc-800 rounded-lg bg-zinc-950/40">
          No visual regions match the selected filter on {worksheetName}.
        </p>
      ) : (
        <ul
          ref={listRef}
          aria-label={`Detected visual regions in ${worksheetName}`}
          className="space-y-2 max-h-[540px] overflow-y-auto pr-1"
        >
          {filteredItems.map(({ region, record }, index) => {
            const isSelected = region.regionId === selectedRegionId;
            const hasMeaning = Boolean(record.semanticLabel);
            const shapeLabel = region.conditionalFormatting
              ? region.sourceType.replace("conditional_", "CF: ")
              : region.isIsolated
                ? `isolated (${region.orientation})`
                : region.orientation;

            return (
              <li key={region.regionId}>
                <button
                  type="button"
                  data-region-item="true"
                  aria-current={isSelected ? "true" : undefined}
                  onKeyDown={(e) => handleItemKeyDown(e, index)}
                  onClick={() => onSelectRegion(region.regionId)}
                  className={`w-full text-left rounded-lg border p-3.5 transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 ${
                    isSelected
                      ? "border-sky-500 bg-sky-950/40"
                      : "border-zinc-800 bg-zinc-950/70 hover:border-zinc-600"
                  }`}
                >
                  <div className="flex flex-wrap items-center justify-between gap-2">
                    <div className="flex items-center gap-2">
                      {region.fillColor && (
                        <span
                          aria-hidden="true"
                          className="inline-block w-3.5 h-3.5 rounded-sm border border-zinc-600 shrink-0"
                          style={{ backgroundColor: region.fillColor }}
                        />
                      )}
                      <span className="font-mono text-sm font-semibold text-zinc-100">
                        {region.range}
                      </span>
                      <span className="text-xs text-zinc-400">
                        · {region.cellCount} {region.cellCount === 1 ? "cell" : "cells"}
                      </span>
                    </div>

                    <span
                      className={`text-xs font-mono font-semibold px-2 py-0.5 rounded border ${badgeClassForClassification(
                        record.classification
                      )}`}
                    >
                      {record.classification}
                    </span>
                  </div>

                  <div className="mt-1.5 flex flex-wrap items-center gap-x-3 gap-y-1 text-xs text-zinc-400">
                    <span>Shape: {shapeLabel}</span>
                    {region.fillColor && <span>Fill: {region.fillColor}</span>}
                    {region.fontColor && <span>Font: {region.fontColor}</span>}
                    {region.fontBold && <span>Bold</span>}
                    <span>
                      {hasMeaning
                        ? `Meaning: ${record.semanticLabel}`
                        : record.classification === "RULE_DERIVED"
                          ? "Rule-based formatting"
                          : record.classification === "UNSUPPORTED"
                            ? "Unsupported rule"
                            : "No verified meaning"}
                    </span>
                  </div>
                </button>
              </li>
            );
          })}
        </ul>
      )}
    </section>
  );
}
