/**
 * src/components/Stage5SmokeTest.tsx
 *
 * Temporary Stage 5 browser smoke-test panel to verify real Firebase AI Logic
 * (ONLY_ON_DEVICE and ONLY_IN_CLOUD) against grounded workbook packets.
 */

import { useState } from "react";
import { loadWorkbookFromArrayBuffer } from "../workbook/loadWorkbook";
import { detectWorkbookRegions } from "../analysis/detectRegions";
import { buildEvidenceReport } from "../analysis/buildEvidenceReport";
import { buildAllEvidencePackets } from "../ai/buildEvidencePacket";
import {
  clearExplanationCache,
  explainEvidencePacket,
  type ExplainEvidenceResult,
} from "../ai/explainEvidence";

export function Stage5SmokeTest() {
  const [status, setStatus] = useState<string>("Idle");
  const [cloudConsent, setCloudConsent] = useState(false);
  const [localResult, setLocalResult] = useState<ExplainEvidenceResult | null>(null);
  const [localCachedResult, setLocalCachedResult] = useState<ExplainEvidenceResult | null>(null);
  const [cloudResult, setCloudResult] = useState<ExplainEvidenceResult | null>(null);
  const [error, setError] = useState<string | null>(null);

  async function loadSamplePacket() {
    const resp = await fetch("/demo-workbooks/status-board.xlsx");
    if (!resp.ok) throw new Error(`Failed to fetch status-board.xlsx: ${resp.status}`);
    const buf = await resp.arrayBuffer();
    const wb = await loadWorkbookFromArrayBuffer(buf, "status-board.xlsx");
    const regionAnalysis = detectWorkbookRegions(wb);
    const report = buildEvidenceReport(wb, { regionAnalysis });
    const packets = buildAllEvidencePackets(report, regionAnalysis, wb);
    const pkt = packets.find(
      (p) => p.range === "D4:D63" && p.worksheet === "Engineering Tasks"
    );
    if (!pkt) throw new Error("Sample packet D4:D63 not found.");
    return { report, pkt };
  }

  async function handleRunLocal() {
    setError(null);
    setStatus("Running ONLY_ON_DEVICE grounded explanation...");
    try {
      clearExplanationCache();
      const { report, pkt } = await loadSamplePacket();
      const res1 = await explainEvidencePacket(pkt, report, { mode: "private" });
      setLocalResult(res1);
      const res2 = await explainEvidencePacket(pkt, report, { mode: "private" });
      setLocalCachedResult(res2);
      setStatus("ONLY_ON_DEVICE smoke test completed.");
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
      setStatus("ONLY_ON_DEVICE smoke test failed.");
    }
  }

  async function handleRunCloud() {
    setError(null);
    setStatus("Running ONLY_IN_CLOUD grounded explanation...");
    try {
      const { report, pkt } = await loadSamplePacket();
      const res = await explainEvidencePacket(pkt, report, {
        mode: "cloud",
        cloudConsent,
      });
      setCloudResult(res);
      setStatus("ONLY_IN_CLOUD smoke test completed.");
    } catch (err) {
      setError(err instanceof Error ? err.message : String(err));
      setStatus("ONLY_IN_CLOUD smoke test failed.");
    }
  }

  return (
    <section className="rounded-lg border border-zinc-800 bg-zinc-900/70 p-5 space-y-4">
      <div>
        <h2 className="text-lg font-semibold text-zinc-100">
          Stage 5 — Grounded AI Explanation Smoke Test
        </h2>
        <p className="text-sm text-zinc-400">
          Tests real Firebase AI Logic on <code>status-board.xlsx</code> (Engineering Tasks!D4:D63, EXPLICIT).
        </p>
      </div>

      <div className="flex flex-wrap items-center gap-3">
        <button
          type="button"
          onClick={handleRunLocal}
          className="px-4 py-2 rounded bg-emerald-600 hover:bg-emerald-500 text-white text-sm font-medium"
        >
          Run Stage 5 Local Test (ONLY_ON_DEVICE)
        </button>

        <label className="flex items-center gap-2 text-sm text-zinc-300">
          <input
            type="checkbox"
            checked={cloudConsent}
            onChange={(e) => setCloudConsent(e.target.checked)}
          />
          Consent to send minimized packet to Cloud
        </label>

        <button
          type="button"
          onClick={handleRunCloud}
          className="px-4 py-2 rounded bg-sky-600 hover:bg-sky-500 text-white text-sm font-medium"
        >
          Run Stage 5 Cloud Test (ONLY_IN_CLOUD)
        </button>
      </div>

      <p className="text-xs text-zinc-400">Status: {status}</p>
      {error && (
        <div className="p-3 rounded bg-red-950/60 border border-red-800 text-red-200 text-xs">
          {error}
        </div>
      )}

      {localResult && (
        <div className="p-3 rounded bg-zinc-950 border border-zinc-800 text-xs space-y-1">
          <div className="font-semibold text-emerald-400">
            Local Result: source={localResult.inferenceSource}, init={localResult.initializationSeconds.toFixed(2)}s, inf={localResult.inferenceSeconds.toFixed(2)}s, status={localResult.explanation.verificationStatus}
          </div>
          {localCachedResult && (
            <div className="text-zinc-400">
              Repeat call: fromCache={String(localCachedResult.fromCache)}, inf={localCachedResult.inferenceSeconds.toFixed(2)}s
            </div>
          )}
          <pre className="overflow-x-auto text-zinc-200">
            {JSON.stringify(localResult.explanation, null, 2)}
          </pre>
        </div>
      )}

      {cloudResult && (
        <div className="p-3 rounded bg-zinc-950 border border-zinc-800 text-xs space-y-1">
          <div className="font-semibold text-sky-400">
            Cloud Result: source={cloudResult.inferenceSource}, inf={cloudResult.inferenceSeconds.toFixed(2)}s, status={cloudResult.explanation.verificationStatus}
          </div>
          <pre className="overflow-x-auto text-zinc-200">
            {JSON.stringify(cloudResult.explanation, null, 2)}
          </pre>
        </div>
      )}
    </section>
  );
}
