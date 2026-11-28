/**
 * src/components/WorkbookOverview.tsx
 *
 * Stage 6 — Displays parser-derived workbook metadata, evidence classification counts,
 * warnings/unsupported features, and accessible worksheet navigation tabs.
 */

import type { ParsedWorkbook } from "../workbook/workbookTypes";
import type { WorkbookRegionAnalysis } from "../analysis/detectRegions";
import type {
  EvidenceClassification,
  WorkbookEvidenceReport,
} from "../analysis/evidenceTypes";

export interface WorkbookOverviewProps {
  workbook: ParsedWorkbook;
  regionAnalysis: WorkbookRegionAnalysis;
  evidenceReport: WorkbookEvidenceReport;
  selectedWorksheet: string;
  onSelectWorksheet: (sheetName: string) => void;
}

const CLASSIFICATION_ORDER: EvidenceClassification[] = [
  "EXPLICIT",
  "RULE_DERIVED",
  "SUGGESTED",
  "UNKNOWN",
  "UNSUPPORTED",
];

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function WorkbookOverview({
  workbook,
  regionAnalysis,
  evidenceReport,
  selectedWorksheet,
  onSelectWorksheet,
}: WorkbookOverviewProps) {
  // Primary visual findings exclude emphasis-only titles & legend source cells
  const primaryRecords = evidenceReport.evidenceRecords.filter(
    (r) => !r.isEmphasisOnly && !r.isLegendCell
  );
  const suppressedCount =
    evidenceReport.evidenceRecords.length - primaryRecords.length;

  const countsByClass: Record<EvidenceClassification, number> = {
    EXPLICIT: 0,
    RULE_DERIVED: 0,
    SUGGESTED: 0,
    UNKNOWN: 0,
    UNSUPPORTED: 0,
  };
  for (const r of primaryRecords) {
    countsByClass[r.classification]++;
  }

  return (
    <section
      aria-labelledby="overview-heading"
      className="rounded-xl border border-zinc-800 bg-zinc-900/70 p-6 space-y-5"
    >
      <div className="flex flex-wrap items-start justify-between gap-4">
        <div>
          <h2 id="overview-heading" className="text-lg font-semibold text-zinc-100">
            Workbook Overview: <span className="font-mono text-sky-400">{workbook.metadata.fileName}</span>
          </h2>
          <p className="text-sm text-zinc-400 mt-1">
            {formatBytes(workbook.metadata.fileSizeBytes)} ·{" "}
            {workbook.metadata.totalPopulatedCells.toLocaleString()} populated cells ·{" "}
            Parsed in {workbook.metadata.parseDurationMs} ms
          </p>
        </div>

        <div className="text-xs px-2.5 py-1 rounded border border-zinc-700 bg-zinc-950 text-zinc-300">
          Validation:{" "}
          <strong className={evidenceReport.validationPassed ? "text-emerald-400" : "text-red-400"}>
            {evidenceReport.validationPassed ? "Passed" : "Failed"}
          </strong>
        </div>
      </div>

      {/* Summary metrics (strictly parser/evidence-derived) */}
      <dl className="grid grid-cols-2 sm:grid-cols-4 gap-3">
        <div className="rounded-lg border border-zinc-800 bg-zinc-950/70 p-3">
          <dt className="text-xs text-zinc-400">Worksheets</dt>
          <dd className="text-2xl font-bold text-zinc-100 mt-0.5">
            {workbook.worksheets.length}
          </dd>
        </div>
        <div className="rounded-lg border border-zinc-800 bg-zinc-950/70 p-3">
          <dt className="text-xs text-zinc-400">Primary Visual Regions</dt>
          <dd className="text-2xl font-bold text-zinc-100 mt-0.5">
            {primaryRecords.length}
          </dd>
        </div>
        <div className="rounded-lg border border-zinc-800 bg-zinc-950/70 p-3">
          <dt className="text-xs text-zinc-400">Total Detected Regions</dt>
          <dd className="text-2xl font-bold text-zinc-100 mt-0.5">
            {regionAnalysis.totalRegions}
          </dd>
        </div>
        <div className="rounded-lg border border-zinc-800 bg-zinc-950/70 p-3">
          <dt className="text-xs text-zinc-400">Legend / Title Regions</dt>
          <dd className="text-2xl font-bold text-zinc-300 mt-0.5">
            {suppressedCount}
          </dd>
        </div>
      </dl>

      {/* Counts by classification */}
      <div className="space-y-2">
        <h3 className="text-xs font-semibold uppercase tracking-wider text-zinc-400">
          Primary Findings by Evidence Classification
        </h3>
        <div className="flex flex-wrap gap-2">
          {CLASSIFICATION_ORDER.map((cls) => (
            <span
              key={cls}
              className="inline-flex items-center gap-1.5 rounded-md border border-zinc-800 bg-zinc-950 px-2.5 py-1 text-xs text-zinc-200"
            >
              <span className="font-mono font-semibold">{cls}</span>
              <span className="text-zinc-400">({countsByClass[cls]})</span>
            </span>
          ))}
        </div>
      </div>

      {/* Warnings / Unsupported Features */}
      {(workbook.warnings.length > 0 || workbook.unsupportedFeatures.length > 0) && (
        <div
          role="note"
          aria-label="Workbook parsing warnings and unsupported features"
          className="rounded-lg border border-amber-800/70 bg-amber-950/40 p-3 text-xs text-amber-200 space-y-1"
        >
          <p className="font-semibold">
            Parser Notices ({workbook.warnings.length + workbook.unsupportedFeatures.length})
          </p>
          <ul className="list-disc list-inside space-y-0.5 text-amber-300">
            {workbook.unsupportedFeatures.map((u, idx) => (
              <li key={`u-${idx}`}>
                {u.sheetName ? `${u.sheetName}${u.sqref ? `!${u.sqref}` : ""}: ` : ""}
                {u.reason}
              </li>
            ))}
            {workbook.warnings.slice(0, 5).map((w, idx) => (
              <li key={`w-${idx}`}>
                {w.sheetName ? `${w.sheetName}: ` : ""}
                {w.message}
              </li>
            ))}
          </ul>
        </div>
      )}

      {/* Worksheet selector */}
      <div className="space-y-2">
        <h3 id="worksheet-selector-label" className="text-sm font-medium text-zinc-300">
          Worksheets
        </h3>
        <div
          role="tablist"
          aria-labelledby="worksheet-selector-label"
          className="flex flex-wrap gap-2"
        >
          {workbook.worksheets.map((ws) => {
            const isSelected = ws.name === selectedWorksheet;
            const sheetPrimaryCount = primaryRecords.filter(
              (r) => r.worksheet === ws.name
            ).length;
            return (
              <button
                key={ws.sheetId}
                role="tab"
                type="button"
                aria-selected={isSelected}
                onClick={() => onSelectWorksheet(ws.name)}
                className={`px-3.5 py-2 rounded-lg text-sm font-medium border transition-colors focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 ${
                  isSelected
                    ? "border-sky-500 bg-sky-950/60 text-sky-200"
                    : "border-zinc-800 bg-zinc-950 text-zinc-300 hover:border-zinc-600"
                }`}
              >
                {ws.name}{" "}
                <span className="text-xs text-zinc-400">
                  ({sheetPrimaryCount} {sheetPrimaryCount === 1 ? "region" : "regions"})
                </span>
              </button>
            );
          })}
        </div>
      </div>
    </section>
  );
}
