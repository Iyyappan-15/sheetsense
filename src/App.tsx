/**
 * src/App.tsx — SheetSense Accessible Application UI (Stage 6)
 *
 * End-to-end workflow:
 * 1. Upload .xlsx or load one of 4 demo workbooks
 * 2. Parse workbook locally via loadWorkbookFromFile / loadWorkbookFromArrayBuffer
 * 3. Detect visual regions (Stage 3) & build validated evidence report (Stage 4)
 * 4. Navigate worksheets & visual regions with keyboard & screen-reader support
 * 5. Generate grounded AI explanations on demand (Private ONLY_ON_DEVICE or Consent Cloud ONLY_IN_CLOUD)
 * 6. Invalidate previous workbook's explanation cache on workbook replacement
 */

import { useCallback, useRef, useState, lazy, Suspense } from "react";
import type { ParsedWorkbook } from "./workbook/workbookTypes";
import {
  loadWorkbookFromArrayBuffer,
  loadWorkbookFromFile,
} from "./workbook/loadWorkbook";
import {
  detectWorkbookRegions,
  type VisualRegion,
  type WorkbookRegionAnalysis,
} from "./analysis/detectRegions";
import { buildEvidenceReport } from "./analysis/buildEvidenceReport";
import type { WorkbookEvidenceReport } from "./analysis/evidenceTypes";
import {
  buildEvidencePacket,
  computeWorkbookContentHash,
  type GroundedEvidencePacket,
} from "./ai/buildEvidencePacket";
import {
  invalidateWorkbookCache,
  type ExplanationExecutionMode,
  type ExplanationModelTransport,
} from "./ai/explainEvidence";
import { WorkbookUpload } from "./components/WorkbookUpload";
import { WorkbookOverview } from "./components/WorkbookOverview";
import {
  RegionNavigator,
  type RegionFilter,
} from "./components/RegionNavigator";
import { RegionDetailPanel } from "./components/RegionDetailPanel";
import "./App.css";

const DevStage5SmokeTest =
  import.meta.env.DEV &&
  typeof window !== "undefined" &&
  window.location.search.includes("smoke=stage5")
    ? lazy(() =>
        import("./components/Stage5SmokeTest").then((m) => ({
          default: m.Stage5SmokeTest,
        }))
      )
    : null;

interface LoadedWorkbookState {
  workbook: ParsedWorkbook;
  regionAnalysis: WorkbookRegionAnalysis;
  evidenceReport: WorkbookEvidenceReport;
  contentHash: string;
}

export interface AppProps {
  /** Optional transport override for deterministic UI tests. */
  explanationTransport?: ExplanationModelTransport;
}

export default function App({ explanationTransport }: AppProps = {}) {
  const [loaded, setLoaded] = useState<LoadedWorkbookState | null>(null);
  const [isLoading, setIsLoading] = useState(false);
  const [loadingLabel, setLoadingLabel] = useState("");
  const [uploadError, setUploadError] = useState<string | null>(null);

  const [selectedWorksheet, setSelectedWorksheet] = useState<string>("");
  const [selectedRegionId, setSelectedRegionId] = useState<string | null>(null);
  const [filter, setFilter] = useState<RegionFilter>("ALL");
  const [showSecondaryRegions, setShowSecondaryRegions] = useState(false);

  const [mode, setMode] = useState<ExplanationExecutionMode>("private");
  const [cloudConsent, setCloudConsent] = useState(false);
  const [liveAnnouncement, setLiveAnnouncement] = useState("");

  const detailHeadingRef = useRef<HTMLHeadingElement>(null);

  const applyParsedWorkbook = useCallback(
    (parsed: ParsedWorkbook) => {
      // Invalidate cache for previous workbook before replacing state
      setLoaded((prev) => {
        if (prev) {
          invalidateWorkbookCache(prev.contentHash);
        }
        return prev;
      });

      const regionAnalysis = detectWorkbookRegions(parsed);
      const evidenceReport = buildEvidenceReport(parsed, { regionAnalysis });
      const contentHash = computeWorkbookContentHash(evidenceReport);

      const primaryRecords = evidenceReport.evidenceRecords.filter(
        (r) => !r.isEmphasisOnly && !r.isLegendCell
      );
      const firstWithPrimary = parsed.worksheets.find((ws) =>
        primaryRecords.some((r) => r.worksheet === ws.name)
      );
      const initialSheet =
        firstWithPrimary?.name ?? parsed.worksheets[0]?.name ?? "";
      const initialRegion =
        primaryRecords.find((r) => r.worksheet === initialSheet)?.regionId ??
        evidenceReport.evidenceRecords.find((r) => r.worksheet === initialSheet)
          ?.regionId ??
        null;

      setLoaded({
        workbook: parsed,
        regionAnalysis,
        evidenceReport,
        contentHash,
      });
      setSelectedWorksheet(initialSheet);
      setSelectedRegionId(initialRegion);
      setFilter("ALL");
      setCloudConsent(false);
      setUploadError(null);
      setLiveAnnouncement(
        `Loaded ${parsed.metadata.fileName} with ${parsed.worksheets.length} worksheets and ${primaryRecords.length} primary visual regions.`
      );
    },
    []
  );

  const clearLoadedWorkbook = useCallback(() => {
    setLoaded((prev) => {
      if (prev) {
        invalidateWorkbookCache(prev.contentHash);
      }
      return null;
    });
    setSelectedWorksheet("");
    setSelectedRegionId(null);
    setFilter("ALL");
    setCloudConsent(false);
  }, []);

  const handleSelectFile = useCallback(
    async (file: File) => {
      setIsLoading(true);
      setLoadingLabel(`Parsing ${file.name}...`);
      setUploadError(null);
      setLiveAnnouncement(`Parsing ${file.name}...`);
      try {
        const parsed = await loadWorkbookFromFile(file);
        applyParsedWorkbook(parsed);
      } catch (err) {
        clearLoadedWorkbook();
        const msg = err instanceof Error ? err.message : String(err);
        setUploadError(msg);
        setLiveAnnouncement(`Error loading workbook: ${msg}`);
      } finally {
        setIsLoading(false);
        setLoadingLabel("");
      }
    },
    [applyParsedWorkbook, clearLoadedWorkbook]
  );

  const handleSelectDemo = useCallback(
    async (fileName: string) => {
      setIsLoading(true);
      setLoadingLabel(`Loading ${fileName}...`);
      setUploadError(null);
      setLiveAnnouncement(`Loading sample workbook ${fileName}...`);
      try {
        const resp = await fetch(`/demo-workbooks/${fileName}`);
        if (!resp.ok) {
          throw new Error(`Failed to fetch ${fileName} (HTTP ${resp.status}).`);
        }
        const buffer = await resp.arrayBuffer();
        const parsed = await loadWorkbookFromArrayBuffer(buffer, fileName);
        applyParsedWorkbook(parsed);
      } catch (err) {
        clearLoadedWorkbook();
        const msg = err instanceof Error ? err.message : String(err);
        setUploadError(msg);
        setLiveAnnouncement(`Error loading sample workbook: ${msg}`);
      } finally {
        setIsLoading(false);
        setLoadingLabel("");
      }
    },
    [applyParsedWorkbook, clearLoadedWorkbook]
  );

  const handleSelectWorksheet = useCallback(
    (sheetName: string) => {
      setSelectedWorksheet(sheetName);
      if (loaded) {
        const primary = loaded.evidenceReport.evidenceRecords.filter(
          (r) =>
            r.worksheet === sheetName &&
            (showSecondaryRegions || (!r.isEmphasisOnly && !r.isLegendCell))
        );
        setSelectedRegionId(primary[0]?.regionId ?? null);
        setLiveAnnouncement(
          `Selected worksheet ${sheetName}, ${primary.length} visual regions.`
        );
      }
    },
    [loaded, showSecondaryRegions]
  );

  const handleSelectRegion = useCallback(
    (regionId: string) => {
      setSelectedRegionId(regionId);
      const rec = loaded?.evidenceReport.evidenceRecords.find(
        (r) => r.regionId === regionId
      );
      if (rec) {
        setLiveAnnouncement(
          `Selected region ${rec.worksheet} ${rec.range}, classification ${rec.classification}.`
        );
      }
      // Move focus to the detail heading so keyboard & screen-reader users land on the details
      requestAnimationFrame(() => {
        detailHeadingRef.current?.focus();
      });
    },
    [loaded]
  );

  const allRegions: VisualRegion[] = loaded
    ? loaded.regionAnalysis.worksheets.flatMap((w) => w.allRegions)
    : [];

  const selectedRegion =
    allRegions.find((r) => r.regionId === selectedRegionId) ?? null;
  const selectedRecord =
    loaded?.evidenceReport.evidenceRecords.find(
      (r) => r.regionId === selectedRegionId
    ) ?? null;

  let selectedPacket: GroundedEvidencePacket | null = null;
  if (loaded && selectedRegion && selectedRecord && loaded.evidenceReport.validationPassed) {
    try {
      selectedPacket = buildEvidencePacket(
        loaded.evidenceReport,
        loaded.regionAnalysis,
        selectedRegion.regionId,
        loaded.workbook
      );
    } catch {
      selectedPacket = null;
    }
  }

  return (
    <div className="min-h-screen bg-zinc-950 text-zinc-100 flex flex-col">
      <a
        href="#main-content"
        className="sr-only focus:not-sr-only focus:absolute focus:top-4 focus:left-4 focus:z-50 focus:px-4 focus:py-2 focus:bg-white focus:text-black focus:rounded"
      >
        Skip to main content
      </a>

      {/* Global screen-reader live announcer */}
      <div className="sr-only" aria-live="polite" aria-atomic="true">
        {liveAnnouncement}
      </div>

      <header className="border-b border-zinc-800 bg-zinc-950/90 px-6 py-5">
        <div className="max-w-6xl mx-auto flex flex-wrap items-center justify-between gap-4">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-zinc-100">
              SheetSense
            </h1>
            <p className="text-sm text-zinc-400">
              Evidence-grounded visual spreadsheet navigator — built for screen-reader and low-vision accessibility
            </p>
          </div>
          <div className="text-xs text-zinc-400 border border-zinc-800 rounded-lg px-3 py-1.5 bg-zinc-900/60">
            Local-first parsing · Explicit-consent cloud option
          </div>
        </div>
      </header>

      <main
        id="main-content"
        className="flex-1 max-w-6xl w-full mx-auto px-6 py-8 space-y-8"
      >
        <WorkbookUpload
          isLoading={isLoading}
          loadingLabel={loadingLabel}
          error={uploadError}
          onSelectFile={handleSelectFile}
          onSelectDemo={handleSelectDemo}
        />

        {loaded && (
          <>
            <WorkbookOverview
              workbook={loaded.workbook}
              regionAnalysis={loaded.regionAnalysis}
              evidenceReport={loaded.evidenceReport}
              selectedWorksheet={selectedWorksheet}
              onSelectWorksheet={handleSelectWorksheet}
            />

            <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-start">
              <div className="lg:col-span-5">
                <RegionNavigator
                  worksheetName={selectedWorksheet}
                  regions={allRegions}
                  evidenceRecords={loaded.evidenceReport.evidenceRecords}
                  selectedRegionId={selectedRegionId}
                  filter={filter}
                  showSecondaryRegions={showSecondaryRegions}
                  onFilterChange={setFilter}
                  onToggleShowSecondary={setShowSecondaryRegions}
                  onSelectRegion={handleSelectRegion}
                />
              </div>

              <div className="lg:col-span-7">
                <RegionDetailPanel
                  headingRef={detailHeadingRef}
                  region={selectedRegion}
                  record={selectedRecord}
                  packet={selectedPacket}
                  report={loaded.evidenceReport}
                  mode={mode}
                  cloudConsent={cloudConsent}
                  onModeChange={setMode}
                  onCloudConsentChange={setCloudConsent}
                  onStatusAnnounce={setLiveAnnouncement}
                  transport={explanationTransport}
                />
              </div>
            </div>
          </>
        )}

        {DevStage5SmokeTest && (
          <Suspense fallback={null}>
            <DevStage5SmokeTest />
          </Suspense>
        )}
      </main>

      <footer className="border-t border-zinc-800 px-6 py-4 mt-12">
        <div className="max-w-6xl mx-auto text-xs text-zinc-500 flex flex-wrap justify-between gap-2">
          <span>SheetSense — Evidence-Grounded Hybrid AI Spreadsheet Navigator</span>
          <span>Deterministic parser &amp; validator · Raw workbooks stay in your browser</span>
        </div>
      </footer>
    </div>
  );
}
