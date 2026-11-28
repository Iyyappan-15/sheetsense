/**
 * src/components/RegionDetailPanel.tsx
 *
 * Stage 6 — Evidence Details & Grounded AI Explanation Panel.
 *
 * Displays deterministic evidence for the selected region across all 5
 * classifications and integrates explainEvidencePacket() with Private
 * (ONLY_ON_DEVICE) and Consent-Based Cloud (ONLY_IN_CLOUD) modes.
 */

import { useEffect, useState, type RefObject } from "react";
import type { VisualRegion } from "../analysis/detectRegions";
import type { EvidenceRecord, WorkbookEvidenceReport } from "../analysis/evidenceTypes";
import type { GroundedEvidencePacket } from "../ai/buildEvidencePacket";
import {
  explainEvidencePacket,
  type ExplainEvidenceResult,
  type ExplanationExecutionMode,
  type ExplanationModelTransport,
} from "../ai/explainEvidence";
import { buildDeterministicFallbackExplanation } from "../ai/validateExplanation";

export interface RegionDetailPanelProps {
  headingRef?: RefObject<HTMLHeadingElement | null>;
  region: VisualRegion | null;
  record: EvidenceRecord | null;
  packet: GroundedEvidencePacket | null;
  report: WorkbookEvidenceReport | null;
  mode: ExplanationExecutionMode;
  cloudConsent: boolean;
  onModeChange: (mode: ExplanationExecutionMode) => void;
  onCloudConsentChange: (consent: boolean) => void;
  onStatusAnnounce?: (message: string) => void;
  /** Optional transport override for deterministic testing. */
  transport?: ExplanationModelTransport;
}

export function RegionDetailPanel({
  headingRef,
  region,
  record,
  packet,
  report,
  mode,
  cloudConsent,
  onModeChange,
  onCloudConsentChange,
  onStatusAnnounce,
  transport,
}: RegionDetailPanelProps) {
  const [isGenerating, setIsGenerating] = useState(false);
  const [initProgress, setInitProgress] = useState<number | null>(null);
  const [result, setResult] = useState<ExplainEvidenceResult | null>(null);
  const [aiError, setAiError] = useState<string | null>(null);
  const [isSpeaking, setIsSpeaking] = useState(false);

  // Clear previous region's explanation display when region or workbook changes
  useEffect(() => {
    setResult(null);
    setAiError(null);
    setInitProgress(null);
    if (typeof window !== "undefined" && "speechSynthesis" in window) {
      window.speechSynthesis.cancel();
      setIsSpeaking(false);
    }
  }, [region?.regionId, packet?.workbookContentHash]);

  if (!region || !record || !packet || !report) {
    return (
      <section
        aria-labelledby="detail-heading"
        className="rounded-xl border border-zinc-800 bg-zinc-900/70 p-6"
      >
        <h2
          id="detail-heading"
          ref={headingRef}
          tabIndex={-1}
          className="text-lg font-semibold text-zinc-100 focus:outline-none"
        >
          Evidence &amp; Explanation
        </h2>
        <p className="mt-3 text-sm text-zinc-400">
          Select a visual region from the list to inspect its formatting evidence and generate an accessible explanation.
        </p>
      </section>
    );
  }

  const isUnsupported = record.classification === "UNSUPPORTED";
  const deterministicUnsupported = isUnsupported
    ? buildDeterministicFallbackExplanation(packet)
    : null;

  async function handleGenerateExplanation() {
    if (!packet || !report || isUnsupported) return;
    setAiError(null);
    setIsGenerating(true);
    setInitProgress(null);
    onStatusAnnounce?.(
      mode === "private"
        ? "Generating private on-device explanation..."
        : "Generating cloud-assisted explanation from minimized evidence packet..."
    );

    try {
      const res = await explainEvidencePacket(packet, report, {
        mode,
        cloudConsent,
        transport,
        onProgress: (fraction) => setInitProgress(Math.round(fraction * 100)),
      });
      setResult(res);
      // Let the explanation output container's aria-live="polite" aria-atomic="true"
      // announce the complete explanation without a competing global live announcement.
      onStatusAnnounce?.("");
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      setAiError(msg);
      // Show deterministic fallback safely on model/transport error
      const fallback = buildDeterministicFallbackExplanation(packet, [msg]);
      setResult({
        explanation: fallback,
        mode,
        inferenceSource: "deterministic_fallback",
        initializationSeconds: 0,
        inferenceSeconds: 0,
        fromCache: false,
      });
      onStatusAnnounce?.(
        "AI explanation failed; displaying deterministic fallback."
      );
    } finally {
      setIsGenerating(false);
      setInitProgress(null);
    }
  }

  function buildFullSpeechText(
    explanation: NonNullable<typeof activeExplanation>,
    inferenceSource?: string
  ): string {
    const parts: string[] = [
      inferenceSource
        ? `${explanation.verificationStatus}, source ${inferenceSource}.`
        : `${explanation.verificationStatus}.`,
    ];
    const seen = new Set<string>();
    for (const candidate of [
      explanation.shortDescription,
      explanation.detailedDescription,
      explanation.spokenDescription,
    ]) {
      const trimmed = candidate.trim();
      if (trimmed && !seen.has(trimmed.toLowerCase())) {
        seen.add(trimmed.toLowerCase());
        parts.push(trimmed);
      }
    }
    if (explanation.uncertaintyNote?.trim()) {
      parts.push(`Uncertainty note: ${explanation.uncertaintyNote.trim()}`);
    }
    return parts.join(" ");
  }

  function handleSpeak(text: string) {
    if (typeof window === "undefined" || !("speechSynthesis" in window)) return;
    if (isSpeaking) {
      window.speechSynthesis.cancel();
      setIsSpeaking(false);
      return;
    }
    window.speechSynthesis.cancel();
    const utter = new SpeechSynthesisUtterance(text);
    utter.onend = () => setIsSpeaking(false);
    utter.onerror = () => setIsSpeaking(false);
    setIsSpeaking(true);
    window.speechSynthesis.speak(utter);
  }

  const speechSupported =
    typeof window !== "undefined" && "speechSynthesis" in window;

  const activeExplanation = isUnsupported
    ? deterministicUnsupported
    : result?.explanation ?? null;

  return (
    <section
      aria-labelledby="detail-heading"
      className="rounded-xl border border-zinc-800 bg-zinc-900/70 p-6 space-y-5"
    >
      {/* Header */}
      <div className="flex flex-wrap items-start justify-between gap-3 border-b border-zinc-800 pb-4">
        <div>
          <h2
            id="detail-heading"
            ref={headingRef}
            tabIndex={-1}
            className="text-lg font-semibold text-zinc-100 focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 rounded"
          >
            {region.worksheet} — <span className="font-mono text-sky-400">{region.range}</span>
          </h2>
          <p className="text-sm text-zinc-400 mt-0.5">
            {region.cellCount} {region.cellCount === 1 ? "cell" : "cells"} ·{" "}
            {region.fillColor ? `Fill ${region.fillColor}` : "No fill"}
            {region.fontColor ? ` · Font ${region.fontColor}` : ""}
            {region.fontBold ? " · Bold" : ""}
          </p>
        </div>

        <span className="text-xs font-mono font-semibold px-2.5 py-1 rounded border border-zinc-700 bg-zinc-950 text-zinc-100">
          {record.classification}
        </span>
      </div>

      {/* Deterministic Evidence Details */}
      <div className="space-y-3" aria-label="Supporting deterministic evidence">
        <h3 className="text-sm font-semibold text-zinc-200">
          Deterministic Evidence
        </h3>

        {record.classification === "EXPLICIT" && (
          <dl className="rounded-lg border border-emerald-800/60 bg-emerald-950/30 p-4 space-y-2 text-sm">
            <div>
              <dt className="text-xs text-emerald-300 uppercase tracking-wide">
                Verified Legend Meaning
              </dt>
              <dd className="font-semibold text-zinc-100">{record.semanticLabel}</dd>
            </div>
            <div>
              <dt className="text-xs text-emerald-300 uppercase tracking-wide">
                Supporting Legend Cell &amp; Text
              </dt>
              <dd className="font-mono text-zinc-200">
                {region.worksheet}!{record.legendCellRef} — &ldquo;{record.legendText}&rdquo;
              </dd>
            </div>
            <div>
              <dt className="text-xs text-emerald-300 uppercase tracking-wide">
                Detection Method &amp; Evidence ID
              </dt>
              <dd className="text-xs text-zinc-300">
                {record.detectionMethod} · <code>{record.evidenceId}</code>
              </dd>
            </div>
          </dl>
        )}

        {record.classification === "RULE_DERIVED" && (
          <dl className="rounded-lg border border-sky-800/60 bg-sky-950/30 p-4 space-y-2 text-sm">
            <div>
              <dt className="text-xs text-sky-300 uppercase tracking-wide">
                Conditional-Formatting Rule Type
              </dt>
              <dd className="font-semibold text-zinc-100">
                {packet.conditionalRule?.type ?? "Conditional Rule"}
                {packet.conditionalRule?.operator ? ` (${packet.conditionalRule.operator})` : ""}
                {packet.conditionalRule?.formulae?.length
                  ? ` — threshold: ${packet.conditionalRule.formulae.join(", ")}`
                  : ""}
              </dd>
            </div>
            <div>
              <dt className="text-xs text-sky-300 uppercase tracking-wide">
                Evaluation Status
              </dt>
              <dd className="text-zinc-200">
                Evaluated deterministically ({region.cellCount} matching{" "}
                {region.cellCount === 1 ? "cell" : "cells"}) · Rule ID:{" "}
                <code>{record.conditionalRuleId}</code>
              </dd>
            </div>
          </dl>
        )}

        {record.classification === "SUGGESTED" && (
          <div className="rounded-lg border border-amber-800/70 bg-amber-950/30 p-4 space-y-2 text-sm text-amber-100">
            <p className="font-semibold">
              Uncertain Meaning — Conflicting Legend Evidence
            </p>
            <p className="text-amber-200">
              {record.contradictionDetail ??
                "Multiple conflicting legend labels matched this formatting."}
            </p>
            <p className="text-xs text-amber-300">
              Suggested evidence is never presented as verified fact.
            </p>
          </div>
        )}

        {record.classification === "UNKNOWN" && (
          <div className="rounded-lg border border-zinc-700 bg-zinc-950/70 p-4 space-y-2 text-sm text-zinc-200">
            <p className="font-semibold">No Supporting Legend or Rule Found</p>
            <p className="text-zinc-400">
              Detected formatting: {region.fillColor ? `fill ${region.fillColor}` : "no fill"}
              {region.fontColor ? `, font ${region.fontColor}` : ""}
              {region.fontBold ? ", bold text" : ""}. The workbook does not provide sufficient
              evidence to determine what this formatting means.
            </p>
          </div>
        )}

        {record.classification === "UNSUPPORTED" && (
          <div className="rounded-lg border border-rose-800/70 bg-rose-950/30 p-4 space-y-2 text-sm text-rose-100">
            <p className="font-semibold">Unsupported Conditional-Formatting Rule</p>
            <p className="text-rose-200">
              {packet.conditionalRule?.unsupportedReason ??
                "Formula/expression-based conditional formatting is not executed for security and accuracy."}
            </p>
            <p className="text-xs text-rose-300">
              AI semantic interpretation is disabled for UNSUPPORTED rules. Deterministic explanation is shown below.
            </p>
          </div>
        )}
      </div>

      {/* AI Explanation Controls (hidden/disabled for UNSUPPORTED) */}
      {!isUnsupported && (
        <div className="rounded-lg border border-zinc-800 bg-zinc-950/60 p-4 space-y-4">
          <fieldset className="space-y-2">
            <legend className="text-sm font-semibold text-zinc-200">
              Inference Mode
            </legend>
            <div className="grid grid-cols-1 sm:grid-cols-2 gap-2">
              <label className="flex items-start gap-2.5 rounded-lg border border-zinc-800 bg-zinc-900/70 p-3 cursor-pointer">
                <input
                  type="radio"
                  name="inference-mode"
                  value="private"
                  checked={mode === "private"}
                  onChange={() => onModeChange("private")}
                  className="mt-0.5"
                />
                <span className="text-xs">
                  <strong className="block text-sm text-emerald-300">
                    Private (On-Device)
                  </strong>
                  Uses <code>ONLY_ON_DEVICE</code> (Gemini Nano). Never falls back to cloud.
                </span>
              </label>

              <label className="flex items-start gap-2.5 rounded-lg border border-zinc-800 bg-zinc-900/70 p-3 cursor-pointer">
                <input
                  type="radio"
                  name="inference-mode"
                  value="cloud"
                  checked={mode === "cloud"}
                  onChange={() => onModeChange("cloud")}
                  className="mt-0.5"
                />
                <span className="text-xs">
                  <strong className="block text-sm text-sky-300">
                    Cloud-Assisted
                  </strong>
                  Uses <code>ONLY_IN_CLOUD</code> with explicit consent and minimized packet only.
                </span>
              </label>
            </div>
          </fieldset>

          {mode === "cloud" && (
            <div className="rounded-lg border border-sky-900/70 bg-sky-950/30 p-3 space-y-2 text-xs text-sky-100">
              <p className="font-semibold">Minimized Evidence Packet Disclosure</p>
              {/* id on the detail paragraph so aria-describedby gives the checkbox
                  an accessible description of exactly what data is transmitted. */}
              <p id="cloud-disclosure-desc" className="text-sky-200">
                The workbook itself and ordinary spreadsheet data are not uploaded. The minimized
                request (<strong>{packet.packetByteSize} bytes</strong> for {packet.worksheet}!
                {packet.range}, {packet.cellCount} cells) may contain formatting metadata for the
                selected region, its evidence classification ({packet.classification}), and
                relevant supporting legend text
                {packet.legendText ? ` ("${packet.legendText}")` : ""} or conditional-formatting
                rule details.
              </p>
              <label htmlFor="cloud-consent-checkbox" className="flex items-center gap-2 font-medium cursor-pointer pt-1">
                <input
                  id="cloud-consent-checkbox"
                  type="checkbox"
                  checked={cloudConsent}
                  aria-describedby="cloud-disclosure-desc"
                  onChange={(e) => onCloudConsentChange(e.target.checked)}
                />
                I consent to sending this minimized evidence packet to Gemini Cloud.
              </label>
            </div>
          )}

          <div className="flex flex-wrap items-center gap-3">
            <button
              type="button"
              disabled={isGenerating || (mode === "cloud" && !cloudConsent)}
              onClick={handleGenerateExplanation}
              className="px-4 py-2 rounded-lg bg-sky-600 hover:bg-sky-500 disabled:opacity-50 disabled:cursor-not-allowed text-white text-sm font-medium focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-300"
            >
              {isGenerating
                ? initProgress !== null
                  ? `Preparing On-Device Model (${initProgress}%)...`
                  : "Generating Explanation..."
                : "Generate Accessible Explanation"}
            </button>
            {mode === "cloud" && !cloudConsent && (
              <span className="text-xs text-amber-300">
                Check the consent box above to enable Cloud-Assisted mode.
              </span>
            )}
          </div>
        </div>
      )}

      {/* Error notice (non-fatal because fallback is rendered) */}
      {aiError && (
        <div
          role="alert"
          className="rounded-lg border border-amber-800 bg-amber-950/50 p-3 text-xs text-amber-200"
        >
          <strong>AI Notice: </strong>
          {aiError} — Showing deterministic fallback explanation.
        </div>
      )}

      {/* Explanation Output */}
      {activeExplanation && (
        <div
          aria-live="polite"
          aria-atomic="true"
          className="rounded-lg border border-zinc-700 bg-zinc-950 p-4 space-y-3"
        >
          <div className="flex flex-wrap items-center justify-between gap-2">
            <div className="flex flex-wrap items-center gap-2 text-xs">
              <span
                className={`font-mono font-semibold px-2 py-0.5 rounded border ${
                  activeExplanation.verificationStatus === "STRUCTURALLY_VALIDATED"
                    ? "border-emerald-700 bg-emerald-950 text-emerald-200"
                    : activeExplanation.verificationStatus === "DETERMINISTIC_UNSUPPORTED"
                      ? "border-rose-700 bg-rose-950 text-rose-200"
                      : "border-amber-700 bg-amber-950 text-amber-200"
                }`}
              >
                {activeExplanation.verificationStatus}
              </span>

              {result && (
                <span className="text-zinc-400">
                  Source: <strong className="text-zinc-200">{result.inferenceSource}</strong>
                  {result.fromCache ? " (cached)" : ""}
                  {result.inferenceSeconds > 0
                    ? ` · ${result.inferenceSeconds.toFixed(2)}s`
                    : ""}
                </span>
              )}
            </div>

            {speechSupported && (
              <>
                {/* aria-pressed conveys toggle state; label stays stable so SR
                    announces "Read Aloud, toggle button, pressed/not pressed".
                    A sr-only live region separately announces playback status. */}
                <button
                  type="button"
                  aria-pressed={isSpeaking}
                  onClick={() =>
                    handleSpeak(
                      buildFullSpeechText(activeExplanation, result?.inferenceSource)
                    )
                  }
                  className="px-2.5 py-1 rounded border border-zinc-700 bg-zinc-900 hover:bg-zinc-800 text-xs text-zinc-200 focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400"
                >
                  Read Aloud
                </button>
                <span aria-live="polite" aria-atomic="true" className="sr-only">
                  {isSpeaking ? "Speaking" : ""}
                </span>
              </>
            )}
          </div>

          <div className="space-y-2 text-sm select-text">
            <p className="font-semibold text-zinc-100">
              {activeExplanation.shortDescription}
            </p>
            <p className="text-zinc-300 leading-relaxed">
              {activeExplanation.detailedDescription}
            </p>
            <p className="text-xs text-zinc-400">
              <strong>Screen-reader summary:</strong> {activeExplanation.spokenDescription}
            </p>
            {activeExplanation.uncertaintyNote && (
              <p className="text-xs text-amber-300 border-t border-zinc-800 pt-2">
                <strong>Uncertainty note:</strong> {activeExplanation.uncertaintyNote}
              </p>
            )}
            {activeExplanation.verificationStatus === "UNVERIFIED_FALLBACK" &&
              activeExplanation.validationErrors.length > 0 &&
              !aiError && (
                <p className="text-xs text-amber-300/90 border-t border-zinc-800 pt-2">
                  <strong>Fallback reason:</strong>{" "}
                  {activeExplanation.validationErrors.join(" ")}
                </p>
              )}
          </div>
        </div>
      )}
    </section>
  );
}
