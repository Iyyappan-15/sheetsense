/**
 * src/components/ChromeApiTest.tsx
 *
 * Step 1 — Chrome Prompt API direct test.
 *
 * Corrections applied:
 *   Step 1A: Availability check includes English input/output language config (fixes console warning)
 *   Step 1B: LanguageModel.create() is called inside a real button click handler (not DevTools paste)
 *   Step 1B: Progress uses Math.round(e.loaded * 100) — loaded is a fraction, not a byte count
 *
 * This component tests the browser-level model directly (not via Firebase SDK).
 * The Firebase test (Step 2) is separate — both are required.
 */

import { useState, useCallback } from "react";

type AvailabilityStatus = "not_checked" | "checking" | "downloadable" | "downloading" | "readily" | "unavailable" | "error";
type DownloadStatus = "idle" | "downloading" | "ready" | "error";
type InferenceStatus = "idle" | "running" | "done" | "error";

interface TestLog {
  timestamp: string;
  level: "info" | "success" | "warn" | "error";
  message: string;
}

function log(entries: TestLog[], level: TestLog["level"], message: string): TestLog[] {
  const entry: TestLog = {
    timestamp: new Date().toLocaleTimeString(),
    level,
    message,
  };
  console[level === "success" ? "log" : level](`[ChromeAPITest] ${message}`);
  return [...entries, entry];
}

interface ChromeApiTestProps {
  onAvailabilityVerified?: (status: string) => void;
  onDirectInferenceVerified?: (seconds: string) => void;
}

export function ChromeApiTest({
  onAvailabilityVerified,
  onDirectInferenceVerified,
}: ChromeApiTestProps) {
  const [availabilityStatus, setAvailabilityStatus] = useState<AvailabilityStatus>("not_checked");
  const [downloadStatus, setDownloadStatus] = useState<DownloadStatus>("idle");
  const [downloadProgress, setDownloadProgress] = useState(0);
  const [inferenceStatus, setInferenceStatus] = useState<InferenceStatus>("idle");
  const [inferenceResponse, setInferenceResponse] = useState("");
  const [logs, setLogs] = useState<TestLog[]>([]);

  // Step 1A — Corrected availability check with language config
  const checkAvailability = useCallback(async () => {
    setAvailabilityStatus("checking");
    setLogs((prev) => log(prev, "info", "Checking Chrome Prompt API availability..."));

    try {
      const options = {
        expectedInputs: [{ type: "text", languages: ["en"] }],
        expectedOutputs: [{ type: "text", languages: ["en"] }],
      };

      // @ts-expect-error — LanguageModel is a Chrome-only global, not in TS lib
      const result: string = await LanguageModel.availability(options);

      setAvailabilityStatus(result as AvailabilityStatus);
      const level = result === "readily" || result === "downloadable" ? "success" : "warn";
      setLogs((prev) => log(prev, level, `Chrome availability result: "${result}"`));
      if (result === "readily" || result === "downloadable") {
        onAvailabilityVerified?.(result);
      }
    } catch (err) {
      setAvailabilityStatus("error");
      setLogs((prev) => log(prev, "error", `Availability check failed: ${String(err)}`));
    }
  }, []);

  // Step 1B — Model download + inference, inside a REAL button click handler
  // Correction: LanguageModel.create() must be called directly in this handler (user gesture)
  // Correction: progress uses Math.round(e.loaded * 100) — e.loaded is a fraction 0.0–1.0
  const downloadAndTest = useCallback(async () => {
    setDownloadStatus("downloading");
    setDownloadProgress(0);
    setInferenceStatus("idle");
    setInferenceResponse("");
    setLogs((prev) => log(prev, "info", "Creating LanguageModel session (requires user gesture — ✅ triggered by button click)..."));

    try {
      // @ts-expect-error — Chrome-only global
      const session = await LanguageModel.create({
        expectedInputs: [{ type: "text", languages: ["en"] }],
        expectedOutputs: [{ type: "text", languages: ["en"] }],
        monitor(m: EventTarget) {
          m.addEventListener("downloadprogress", (e: Event) => {
            const progressEvent = e as ProgressEvent;
            // Correction: e.loaded is a fraction (0.0 → 1.0), not bytes
            const percentage = Math.round(progressEvent.loaded * 100);
            setDownloadProgress(percentage);
            console.log(`[ChromeAPITest] Download progress: ${percentage}%`);
          });
        },
      });

      setDownloadStatus("ready");
      setLogs((prev) => log(prev, "success", "LanguageModel session created successfully."));

      // Now run a quick inference to verify
      setInferenceStatus("running");
      setLogs((prev) => log(prev, "info", "Running direct Chrome Prompt API inference..."));

      const inferenceStart = performance.now();
      const response: string = await session.prompt(
        "What is the purpose of a spreadsheet cell legend? Answer in one sentence."
      );
      const inferenceSeconds = ((performance.now() - inferenceStart) / 1000).toFixed(2);

      setInferenceResponse(response);
      setInferenceStatus("done");
      setLogs((prev) => log(prev, "success", `Chrome inference OK (${inferenceSeconds}s): "${response.slice(0, 80)}..."`));
      onDirectInferenceVerified?.(inferenceSeconds);

      session.destroy();
    } catch (err) {
      setDownloadStatus("error");
      setInferenceStatus("error");
      setLogs((prev) => log(prev, "error", `Chrome API test failed: ${String(err)}`));
    }
  }, []);

  const statusColor = {
    not_checked: "text-gray-400",
    checking: "text-yellow-400",
    downloadable: "text-green-400",
    downloading: "text-blue-400",
    readily: "text-green-500 font-bold",
    unavailable: "text-red-500",
    error: "text-red-500",
  };

  return (
    <section aria-labelledby="chrome-test-heading" className="p-6 border border-zinc-700 rounded-lg bg-zinc-900 space-y-4">
      <h2 id="chrome-test-heading" className="text-xl font-semibold text-white">
        Step 1 — Chrome Prompt API Test
      </h2>
      <p className="text-zinc-400 text-sm">
        Tests the browser-level local model directly. Separate from the Firebase SDK test (Step 2). Both are required.
      </p>

      {/* 1A — Availability */}
      <div className="space-y-2">
        <h3 className="text-sm font-medium text-zinc-300">1A — Availability Check (with language config)</h3>
        <button
          onClick={checkAvailability}
          disabled={availabilityStatus === "checking"}
          className="px-4 py-2 bg-blue-600 hover:bg-blue-500 disabled:opacity-50 text-white rounded text-sm font-medium"
          aria-label="Check Chrome Prompt API availability"
        >
          {availabilityStatus === "checking" ? "Checking..." : "Check Availability"}
        </button>
        {availabilityStatus !== "not_checked" && (
          <p className={`text-sm font-mono ${statusColor[availabilityStatus]}`}>
            Result: {availabilityStatus}
          </p>
        )}
      </div>

      {/* 1B — Download + Inference */}
      <div className="space-y-2">
        <h3 className="text-sm font-medium text-zinc-300">
          1B — Download Model &amp; Run Inference
        </h3>
        <p className="text-xs text-zinc-500">
          LanguageModel.create() is called directly inside this button's click handler (required user gesture).
        </p>
        <button
          onClick={downloadAndTest}
          disabled={downloadStatus === "downloading" || inferenceStatus === "running"}
          className="px-4 py-2 bg-green-700 hover:bg-green-600 disabled:opacity-50 text-white rounded text-sm font-medium"
          aria-label="Download Gemini Nano model and run test inference"
        >
          {downloadStatus === "downloading"
            ? `Downloading... ${downloadProgress}%`
            : inferenceStatus === "running"
            ? "Running inference..."
            : "Download & Test Inference"}
        </button>

        {downloadStatus === "downloading" && (
          <div
            role="progressbar"
            aria-valuenow={downloadProgress}
            aria-valuemin={0}
            aria-valuemax={100}
            aria-label="Model download progress"
            className="w-full bg-zinc-700 rounded-full h-2"
          >
            <div
              className="bg-blue-500 h-2 rounded-full transition-all"
              style={{ width: `${downloadProgress}%` }}
            />
          </div>
        )}

        {inferenceResponse && (
          <div className="mt-2 p-3 bg-zinc-800 rounded text-sm text-zinc-200 border border-zinc-600">
            <span className="text-green-400 font-medium">Chrome inference response: </span>
            {inferenceResponse}
          </div>
        )}
      </div>

      {/* Log output */}
      {logs.length > 0 && (
        <div
          role="log"
          aria-label="Chrome API test log"
          aria-live="polite"
          className="mt-4 p-3 bg-black rounded text-xs font-mono space-y-1 max-h-48 overflow-y-auto"
        >
          {logs.map((entry, i) => (
            <div key={i} className={
              entry.level === "success" ? "text-green-400" :
              entry.level === "error" ? "text-red-400" :
              entry.level === "warn" ? "text-yellow-400" :
              "text-zinc-400"
            }>
              [{entry.timestamp}] {entry.message}
            </div>
          ))}
        </div>
      )}
    </section>
  );
}
