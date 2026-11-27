/**
 * src/components/FirebaseInferenceTest.tsx
 *
 * Step 2 — Firebase AI Logic inference verification:
 *   - Private Mode (ONLY_ON_DEVICE) — preserved working path
 *   - Local Performance Benchmark (3 repeated compact JSON runs: Cold vs Warm)
 *   - Private-Mode Network Sentinel Test (for DevTools Network tab verification)
 *   - Cloud-assisted Mode (ONLY_IN_CLOUD with gemini-3.5-flash-lite + explicit consent)
 */

import { useState, useCallback, useMemo } from "react";
import {
  testLocalInference,
  benchmarkLocalInference,
  runPrivateSentinelTest,
  type LocalInferenceResult,
  type LocalInferenceError,
  type LocalBenchmarkResult,
  type BenchmarkRun,
  type PrivateSentinelResult,
} from "../ai/testLocalInference";
import { testCloudInference, type CloudInferenceResult } from "../ai/testCloudInference";
import { validateFirebaseConfig } from "../firebase/config";

type TestState = "idle" | "initializing" | "running" | "done" | "error";

interface StepResult {
  inferenceSource: string;
  model?: string;
  response: string;
  initializationSeconds?: number;
  inferenceSeconds: number;
}

interface TestLog {
  timestamp: string;
  level: "info" | "success" | "warn" | "error";
  message: string;
}

interface FirebaseInferenceTestProps {
  onLocalVerified?: (evidence: string) => void;
  onCloudVerified?: (evidence: string) => void;
}

function makeLog(level: TestLog["level"], message: string): TestLog {
  console[level === "success" ? "log" : level](`[FirebaseTest] ${message}`);
  return { timestamp: new Date().toLocaleTimeString(), level, message };
}

export function FirebaseInferenceTest({
  onLocalVerified,
  onCloudVerified,
}: FirebaseInferenceTestProps) {
  const configStatus = useMemo(() => validateFirebaseConfig(), []);

  // On-device (Private Mode)
  const [localState, setLocalState] = useState<TestState>("idle");
  const [localProgress, setLocalProgress] = useState(0);
  const [localResult, setLocalResult] = useState<StepResult | null>(null);
  const [localError, setLocalError] = useState<string | null>(null);

  // Local Benchmark (3 runs: Cold vs Warm)
  const [benchState, setBenchState] = useState<TestState>("idle");
  const [benchRuns, setBenchRuns] = useState<BenchmarkRun[]>([]);
  const [benchResult, setBenchResult] = useState<LocalBenchmarkResult | null>(null);
  const [benchError, setBenchError] = useState<string | null>(null);

  // Private-mode Network Sentinel test
  const [sentinel] = useState(() => `SHEETSENSE_PRIVATE_SENTINEL_${Date.now()}`);
  const [sentinelState, setSentinelState] = useState<TestState>("idle");
  const [sentinelResult, setSentinelResult] = useState<PrivateSentinelResult | null>(null);
  const [sentinelError, setSentinelError] = useState<string | null>(null);

  // Cloud (Cloud-assisted Mode)
  const [cloudState, setCloudState] = useState<TestState>("idle");
  const [cloudResult, setCloudResult] = useState<StepResult | null>(null);
  const [cloudError, setCloudError] = useState<string | null>(null);
  const [cloudConsent, setCloudConsent] = useState(false);

  const [logs, setLogs] = useState<TestLog[]>([]);

  // --- On-device test ---
  const runLocalTest = useCallback(async () => {
    setLocalState("initializing");
    setLocalProgress(0);
    setLocalResult(null);
    setLocalError(null);
    setLogs((prev) => [...prev, makeLog("info", "Starting ONLY_ON_DEVICE test...")]);

    try {
      const result: LocalInferenceResult = await testLocalInference((fraction) => {
        const pct = Math.round(fraction * 100);
        setLocalProgress(pct);
        if (pct === 100) setLocalState("running");
      });

      setLocalResult({
        inferenceSource: result.inferenceSource,
        response: result.response,
        initializationSeconds: result.initializationSeconds,
        inferenceSeconds: result.inferenceSeconds,
      });
      setLocalState("done");
      onLocalVerified?.(
        `source=${result.inferenceSource}, init=${result.initializationSeconds.toFixed(2)}s, inference=${result.inferenceSeconds.toFixed(2)}s`
      );
      setLogs((prev) => [
        ...prev,
        makeLog("success", `✅ ON_DEVICE verified — init: ${result.initializationSeconds.toFixed(2)}s, inference: ${result.inferenceSeconds.toFixed(2)}s`),
      ]);
    } catch (err) {
      const e = err as LocalInferenceError;
      const msg = e?.message ?? String(err);
      setLocalError(msg);
      setLocalState("error");
      setLogs((prev) => [...prev, makeLog("error", `❌ Local test failed [${e?.stage ?? "unknown"}]: ${msg}`)]);
    }
  }, [onLocalVerified]);

  // --- Local 3-run Compact JSON Benchmark ---
  const runBenchmark = useCallback(async () => {
    setBenchState("running");
    setBenchRuns([]);
    setBenchResult(null);
    setBenchError(null);
    setLogs((prev) => [...prev, makeLog("info", "Starting 3-run compact JSON local benchmark (Cold vs Warm)...")]);

    try {
      const res = await benchmarkLocalInference(undefined, (run) => {
        setBenchRuns((prev) => [...prev, run]);
        setLogs((prev) => [
          ...prev,
          makeLog("info", `Benchmark Run #${run.runNumber} (${run.label}): ${run.inferenceSeconds.toFixed(2)}s [${run.inferenceSource}]`),
        ]);
      });
      setBenchResult(res);
      setBenchState("done");
      setLogs((prev) => [
        ...prev,
        makeLog("success", `✅ Benchmark complete — Cold: ${res.coldSeconds.toFixed(2)}s, Warm avg: ${res.warmAverageSeconds.toFixed(2)}s`),
      ]);
    } catch (err) {
      const msg = String(err);
      setBenchError(msg);
      setBenchState("error");
      setLogs((prev) => [...prev, makeLog("error", `❌ Benchmark failed: ${msg}`)]);
    }
  }, []);

  // --- Private-Mode Sentinel Test ---
  const handleSentinelTest = useCallback(async () => {
    setSentinelState("running");
    setSentinelResult(null);
    setSentinelError(null);
    setLogs((prev) => [
      ...prev,
      makeLog("info", `Running Private-Mode sentinel test (ONLY_ON_DEVICE). Filter Network tab for "${sentinel}"...`),
    ]);

    try {
      const res = await runPrivateSentinelTest(sentinel);
      setSentinelResult(res);
      setSentinelState("done");
      setLogs((prev) => [
        ...prev,
        makeLog("success", `✅ Sentinel ran via ${res.inferenceSource} in ${res.inferenceSeconds.toFixed(2)}s. Inspect DevTools Network tab to confirm zero cloud transmission.`),
      ]);
    } catch (err) {
      const msg = String(err);
      setSentinelError(msg);
      setSentinelState("error");
      setLogs((prev) => [...prev, makeLog("error", `❌ Sentinel test failed: ${msg}`)]);
    }
  }, [sentinel]);

  // --- Cloud test (requires explicit consent checkbox) ---
  const runCloudTest = useCallback(async () => {
    if (!cloudConsent) return;
    setCloudState("running");
    setCloudResult(null);
    setCloudError(null);
    setLogs((prev) => [...prev, makeLog("info", "Starting ONLY_IN_CLOUD test (explicit consent given)...")]);

    try {
      const result: CloudInferenceResult = await testCloudInference();
      setCloudResult({
        inferenceSource: result.inferenceSource,
        model: result.model,
        response: result.response,
        inferenceSeconds: result.inferenceSeconds,
      });
      setCloudState("done");
      onCloudVerified?.(`source=${result.inferenceSource}, model=${result.model}, inference=${result.inferenceSeconds.toFixed(2)}s`);
      setLogs((prev) => [
        ...prev,
        makeLog("success", `✅ IN_CLOUD verified (${result.model}) — inference: ${result.inferenceSeconds.toFixed(2)}s`),
      ]);
    } catch (err) {
      const msg = String(err);
      setCloudError(msg);
      setCloudState("error");
      setLogs((prev) => [...prev, makeLog("error", `❌ Cloud test failed: ${msg}`)]);
    }
  }, [cloudConsent, onCloudVerified]);

  return (
    <section aria-labelledby="firebase-test-heading" className="p-6 border border-zinc-700 rounded-lg bg-zinc-900 space-y-6">
      <h2 id="firebase-test-heading" className="text-xl font-semibold text-white">
        Step 2 — Firebase AI Logic Inference Test
      </h2>

      {/* Config status banner (never exposes credential values) */}
      <div
        role="status"
        className={`p-3 rounded-lg border text-xs ${
          configStatus.isValidForCloud
            ? "bg-green-950/60 border-green-800 text-green-300"
            : "bg-amber-950/60 border-amber-800 text-amber-200"
        }`}
      >
        <p className="font-semibold">
          Firebase Web Config: {configStatus.isValidForCloud ? "✅ Populated" : "⚠️ Placeholders detected in .env.local"}
        </p>
        {!configStatus.isValidForCloud && (
          <p className="mt-1 text-amber-300">
            Missing/placeholder keys: <span className="font-mono">{configStatus.missingOrPlaceholderKeys.join(", ")}</span>.
            Fill these in <code className="font-mono">.env.local</code> from Firebase Console → Project Settings → Web app, then restart Vite.
          </p>
        )}
        <p className="mt-1 text-zinc-400">
          App Check debug token: {configStatus.hasAppCheckDebugToken ? "✅ Set" : "⚠️ Not set"} | reCAPTCHA site key:{" "}
          {configStatus.hasRecaptchaSiteKey ? "✅ Set" : "⚠️ Using dev placeholder"}
        </p>
      </div>

      {/* --- PRIVATE MODE (ONLY_ON_DEVICE) --- */}
      <div className="space-y-3 p-4 border border-zinc-600 rounded-lg">
        <h3 className="font-medium text-white">Private Mode — <code className="text-green-400 text-sm">ONLY_ON_DEVICE</code></h3>
        <p className="text-xs text-zinc-400">
          initializeDeviceModel() is called explicitly before generateContent(). Original workbook content stays on device.
        </p>

        <button
          onClick={runLocalTest}
          disabled={localState === "initializing" || localState === "running"}
          className="px-4 py-2 bg-green-700 hover:bg-green-600 disabled:opacity-50 text-white rounded text-sm font-medium"
          aria-label="Initialise and test local AI"
        >
          {localState === "initializing"
            ? `Initialising model... ${localProgress}%`
            : localState === "running"
            ? "Running on-device inference..."
            : "Initialise and Test Local AI"}
        </button>

        {localState === "initializing" && (
          <div
            role="progressbar"
            aria-valuenow={localProgress}
            aria-valuemin={0}
            aria-valuemax={100}
            aria-label="Model initialisation progress"
            className="w-full bg-zinc-700 rounded-full h-2"
          >
            <div className="bg-green-500 h-2 rounded-full transition-all" style={{ width: `${localProgress}%` }} />
          </div>
        )}

        {localResult && (
          <dl className="text-sm space-y-1">
            <div className="flex gap-2">
              <dt className="text-zinc-400 w-40">Inference source:</dt>
              <dd className="text-green-400 font-mono font-bold">{localResult.inferenceSource}</dd>
            </div>
            <div className="flex gap-2">
              <dt className="text-zinc-400 w-40">Init time:</dt>
              <dd className="text-zinc-200 font-mono">{localResult.initializationSeconds?.toFixed(2)}s</dd>
            </div>
            <div className="flex gap-2">
              <dt className="text-zinc-400 w-40">Inference time:</dt>
              <dd className="text-zinc-200 font-mono">{localResult.inferenceSeconds.toFixed(2)}s</dd>
            </div>
            <div className="mt-2">
              <dt className="text-zinc-400 mb-1">Response:</dt>
              <dd className="p-2 bg-zinc-800 rounded text-zinc-200 text-xs border border-zinc-600">{localResult.response}</dd>
            </div>
          </dl>
        )}

        {localError && (
          <div role="alert" className="p-3 bg-red-950 border border-red-700 rounded text-red-300 text-sm">
            {localError}
          </div>
        )}
      </div>

      {/* --- LOCAL PERFORMANCE BENCHMARK (3 RUNS: COLD vs WARM + COMPACT JSON) --- */}
      <div className="space-y-3 p-4 border border-zinc-600 rounded-lg">
        <h3 className="font-medium text-white">Local Performance Benchmark — Compact JSON (3 Runs)</h3>
        <p className="text-xs text-zinc-400">
          Measures cold vs warm <code className="text-green-400">ONLY_ON_DEVICE</code> latency using a compact prompt and{" "}
          <code className="text-zinc-300">responseConstraint</code> JSON schema.
        </p>

        <button
          onClick={runBenchmark}
          disabled={benchState === "running"}
          className="px-4 py-2 bg-emerald-700 hover:bg-emerald-600 disabled:opacity-50 text-white rounded text-sm font-medium"
        >
          {benchState === "running" ? `Running benchmark (${benchRuns.length}/3)...` : "Run 3-Pass Local Benchmark"}
        </button>

        {benchRuns.length > 0 && (
          <div className="space-y-2 text-xs">
            {benchRuns.map((r) => (
              <div key={r.runNumber} className="p-2 bg-zinc-800 rounded border border-zinc-700 font-mono">
                <span className="text-green-400">
                  Run #{r.runNumber} ({r.label}): {r.inferenceSeconds.toFixed(2)}s [{r.inferenceSource}]
                </span>
                <div className="text-zinc-300 mt-1 break-all">{r.response}</div>
              </div>
            ))}
          </div>
        )}

        {benchResult && (
          <div className="p-3 bg-emerald-950/60 border border-emerald-800 rounded text-xs text-emerald-200 font-mono">
            Cold: {benchResult.coldSeconds.toFixed(2)}s | Warm avg: {benchResult.warmAverageSeconds.toFixed(2)}s | Init:{" "}
            {benchResult.initializationSeconds.toFixed(2)}s
          </div>
        )}

        {benchError && (
          <div role="alert" className="p-3 bg-red-950 border border-red-700 rounded text-red-300 text-sm">
            {benchError}
          </div>
        )}
      </div>

      {/* --- PRIVATE-MODE NETWORK SENTINEL TEST --- */}
      <div className="space-y-3 p-4 border border-zinc-600 rounded-lg">
        <h3 className="font-medium text-white">Private-Mode Network Inspection (Sentinel Test)</h3>
        <p className="text-xs text-zinc-400">
          Open Chrome DevTools → <strong>Network</strong> tab, then click below. Filter Network requests for the sentinel string to verify zero cloud upload.
        </p>
        <div className="p-2 bg-zinc-800 rounded border border-zinc-700 text-xs font-mono text-amber-300 select-all">
          {sentinel}
        </div>

        <button
          onClick={handleSentinelTest}
          disabled={sentinelState === "running"}
          className="px-4 py-2 bg-amber-700 hover:bg-amber-600 disabled:opacity-50 text-white rounded text-sm font-medium"
        >
          {sentinelState === "running" ? "Running sentinel test..." : "Run Private Sentinel Test"}
        </button>

        {sentinelResult && (
          <div className="p-3 bg-zinc-800 border border-zinc-600 rounded text-xs space-y-1 font-mono">
            <div className="text-green-400">
              Source: {sentinelResult.inferenceSource} | Time: {sentinelResult.inferenceSeconds.toFixed(2)}s
            </div>
            <div className="text-zinc-300">Response: {sentinelResult.response}</div>
            <div className="text-amber-300">
              Now check DevTools → Network → search for &quot;{sentinelResult.sentinel}&quot; (expected: 0 cloud requests).
            </div>
          </div>
        )}

        {sentinelError && (
          <div role="alert" className="p-3 bg-red-950 border border-red-700 rounded text-red-300 text-sm">
            {sentinelError}
          </div>
        )}
      </div>

      {/* --- CLOUD-ASSISTED MODE (ONLY_IN_CLOUD) --- */}
      <div className="space-y-3 p-4 border border-zinc-600 rounded-lg">
        <h3 className="font-medium text-white">
          Cloud-assisted Mode — <code className="text-blue-400 text-sm">ONLY_IN_CLOUD</code> (gemini-3.5-flash-lite)
        </h3>
        <p className="text-xs text-zinc-400">
          Requires explicit user consent. Only the minimum evidence packet is sent — not the original workbook.
        </p>

        <label className="flex items-center gap-2 text-sm text-zinc-300 cursor-pointer">
          <input
            type="checkbox"
            checked={cloudConsent}
            onChange={(e) => setCloudConsent(e.target.checked)}
            className="w-4 h-4"
            aria-describedby="cloud-consent-desc"
          />
          <span>
            I consent to sending a minimum evidence packet to Gemini cloud for this test. My workbook will not be uploaded.
          </span>
        </label>
        <p id="cloud-consent-desc" className="text-xs text-zinc-500 ml-6">
          This checkbox represents the explicit consent gate required before any cloud inference.
        </p>

        <button
          onClick={runCloudTest}
          disabled={!cloudConsent || cloudState === "running"}
          className="px-4 py-2 bg-blue-700 hover:bg-blue-600 disabled:opacity-50 text-white rounded text-sm font-medium"
          aria-label="Run cloud-assisted inference test"
        >
          {cloudState === "running" ? "Running cloud inference..." : "Run Cloud Inference Test"}
        </button>

        {cloudResult && (
          <dl className="text-sm space-y-1">
            <div className="flex gap-2">
              <dt className="text-zinc-400 w-40">Inference source:</dt>
              <dd className="text-blue-400 font-mono font-bold">{cloudResult.inferenceSource}</dd>
            </div>
            {cloudResult.model && (
              <div className="flex gap-2">
                <dt className="text-zinc-400 w-40">Model:</dt>
                <dd className="text-zinc-200 font-mono">{cloudResult.model}</dd>
              </div>
            )}
            <div className="flex gap-2">
              <dt className="text-zinc-400 w-40">Inference time:</dt>
              <dd className="text-zinc-200 font-mono">{cloudResult.inferenceSeconds.toFixed(2)}s</dd>
            </div>
            <div className="mt-2">
              <dt className="text-zinc-400 mb-1">Response:</dt>
              <dd className="p-2 bg-zinc-800 rounded text-zinc-200 text-xs border border-zinc-600">{cloudResult.response}</dd>
            </div>
          </dl>
        )}

        {cloudError && (
          <div role="alert" className="p-3 bg-red-950 border border-red-700 rounded text-red-300 text-sm">
            {cloudError}
          </div>
        )}
      </div>

      {/* Shared log */}
      {logs.length > 0 && (
        <div
          role="log"
          aria-label="Firebase inference test log"
          aria-live="polite"
          className="p-3 bg-black rounded text-xs font-mono space-y-1 max-h-56 overflow-y-auto"
        >
          {logs.map((entry, i) => (
            <div
              key={i}
              className={
                entry.level === "success"
                  ? "text-green-400"
                  : entry.level === "error"
                  ? "text-red-400"
                  : entry.level === "warn"
                  ? "text-yellow-400"
                  : "text-zinc-400"
              }
            >
              [{entry.timestamp}] {entry.message}
            </div>
          ))}
        </div>
      )}
    </section>
  );
}
