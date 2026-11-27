/**
 * src/ai/testLocalInference.ts
 *
 * Step 2 — Firebase AI Logic ONLY_ON_DEVICE inference verification,
 * plus compact structured-JSON benchmark (cold vs warm) and Private-Mode sentinel test.
 *
 * Preserves the verified ONLY_ON_DEVICE flow:
 *   - initializeDeviceModel() called explicitly before generateContent()
 *   - InferenceSource.ON_DEVICE enum check
 *   - Separate initialization and inference timings
 */

import {
  getGenerativeModel,
  InferenceMode,
  InferenceSource,
} from "firebase/ai";
import type { GenerativeModel } from "firebase/ai";
import { initFirebase } from "../firebase/config";

export interface LocalInferenceResult {
  inferenceSource: string;
  response: string;
  initializationSeconds: number;
  inferenceSeconds: number;
}

export interface LocalInferenceError {
  stage: "initialization" | "inference" | "verification";
  message: string;
  raw?: unknown;
}

export interface BenchmarkRun {
  runNumber: number;
  label: "Cold" | "Warm";
  inferenceSeconds: number;
  inferenceSource: string;
  response: string;
}

export interface LocalBenchmarkResult {
  initializationSeconds: number;
  runs: BenchmarkRun[];
  coldSeconds: number;
  warmAverageSeconds: number;
}

export interface PrivateSentinelResult {
  sentinel: string;
  inferenceSource: string;
  inferenceSeconds: number;
  response: string;
}

const COMPACT_JSON_SCHEMA = {
  type: "object",
  properties: {
    meaning: { type: "string" },
    evidenceStatus: { type: "string", enum: ["explicit", "rule_derived", "unknown"] },
  },
  required: ["meaning", "evidenceStatus"],
  additionalProperties: false,
};

// Session-level cache for initialized on-device model & region explanations
let cachedCompactModel: GenerativeModel | null = null;
let cachedCompactModelInitialized = false;
const explanationCache = new Map<string, string>();

async function ensureCompactLocalModel(
  onProgress?: (fraction: number) => void
): Promise<{ model: GenerativeModel; initializationSeconds: number }> {
  const { ai } = initFirebase();

  if (!cachedCompactModel) {
    cachedCompactModel = getGenerativeModel(ai, {
      mode: InferenceMode.ONLY_ON_DEVICE,
      onDeviceParams: {
        createOptions: {
          expectedInputs: [{ type: "text", languages: ["en"] }],
          expectedOutputs: [{ type: "text", languages: ["en"] }],
        },
        promptOptions: {
          responseConstraint: COMPACT_JSON_SCHEMA,
        },
      },
    });
  }

  let initializationSeconds = 0;
  if (!cachedCompactModelInitialized) {
    const initStart = performance.now();
    await cachedCompactModel.initializeDeviceModel((progress: number) => {
      onProgress?.(progress);
    });
    initializationSeconds = (performance.now() - initStart) / 1000;
    cachedCompactModelInitialized = true;
  }

  return { model: cachedCompactModel, initializationSeconds };
}

/**
 * Initialises Gemini Nano via Firebase AI Logic and runs one test prompt.
 * Must be called from a user-initiated event handler (button click).
 */
export async function testLocalInference(
  onProgress: (fraction: number) => void
): Promise<LocalInferenceResult> {
  const { ai } = initFirebase();

  const model = getGenerativeModel(ai, {
    mode: InferenceMode.ONLY_ON_DEVICE,
    onDeviceParams: {
      createOptions: {
        expectedInputs: [{ type: "text", languages: ["en"] }],
        expectedOutputs: [{ type: "text", languages: ["en"] }],
      },
    },
  });

  let initializationSeconds = 0;
  try {
    console.log("[SheetSense] Initialising Gemini Nano on-device model...");
    const initStart = performance.now();

    await model.initializeDeviceModel((progress: number) => {
      const percentage = Math.round(progress * 100);
      console.log(`[SheetSense] Model initialisation: ${percentage}%`);
      onProgress(progress);
    });

    initializationSeconds = (performance.now() - initStart) / 1000;
    console.log(
      `[SheetSense] Initialisation complete in ${initializationSeconds.toFixed(2)}s`
    );
  } catch (err) {
    const error: LocalInferenceError = {
      stage: "initialization",
      message:
        "Gemini Nano initialisation failed. " +
        "Check Chrome version (139+), available storage (22 GB), RAM (≥16 GB), " +
        "and that App Check is configured correctly.",
      raw: err,
    };
    console.error("[SheetSense] Initialisation error:", err);
    throw error;
  }

  let responseText = "";
  let inferenceSeconds = 0;
  try {
    console.log("[SheetSense] Running on-device inference...");
    const inferenceStart = performance.now();

    const result = await model.generateContent(
      "Explain why a spreadsheet might use a legend to describe cell colours."
    );

    inferenceSeconds = (performance.now() - inferenceStart) / 1000;
    responseText = result.response.text();

    console.log("[SheetSense] Inference source:", result.response.inferenceSource);
    console.log("[SheetSense] Response:", responseText);
    console.log(`[SheetSense] Inference time: ${inferenceSeconds.toFixed(2)}s`);

    if (result.response.inferenceSource !== InferenceSource.ON_DEVICE) {
      const error: LocalInferenceError = {
        stage: "verification",
        message:
          `On-device inference was not verified. ` +
          `Expected InferenceSource.ON_DEVICE but received: ${result.response.inferenceSource}. ` +
          `This test is inconclusive — do not proceed as if local inference succeeded.`,
        raw: result.response.inferenceSource,
      };
      throw error;
    }

    console.log("[SheetSense] ✅ ON_DEVICE inference verified.");

    return {
      inferenceSource: result.response.inferenceSource,
      response: responseText,
      initializationSeconds,
      inferenceSeconds,
    };
  } catch (err) {
    if ((err as LocalInferenceError).stage) throw err;
    const error: LocalInferenceError = {
      stage: "inference",
      message: "generateContent() failed during on-device inference.",
      raw: err,
    };
    throw error;
  }
}

/**
 * Runs 3 repeated compact structured-JSON requests via ONLY_ON_DEVICE
 * to measure cold vs warm inference latency without verbose prose.
 */
export async function benchmarkLocalInference(
  onProgress?: (fraction: number) => void,
  onRunComplete?: (run: BenchmarkRun) => void
): Promise<LocalBenchmarkResult> {
  const { model, initializationSeconds } = await ensureCompactLocalModel(onProgress);

  const prompts = [
    'Cells D4:D18 have red fill. Legend H2="Critical". Summarize in <=12 words as JSON.',
    'Cells E4:E18 have yellow fill. Legend H3="Pending". Summarize in <=12 words as JSON.',
    'Cells F4:F18 have green fill. Legend H4="Completed". Summarize in <=12 words as JSON.',
  ];

  const runs: BenchmarkRun[] = [];

  for (let i = 0; i < prompts.length; i++) {
    const start = performance.now();
    const result = await model.generateContent(prompts[i]);
    const elapsed = (performance.now() - start) / 1000;
    const source = result.response.inferenceSource ?? "unknown";

    if (source !== InferenceSource.ON_DEVICE) {
      throw new Error(`Benchmark run ${i + 1} expected ON_DEVICE but got: ${source}`);
    }

    const text = result.response.text();
    explanationCache.set(prompts[i], text);

    const run: BenchmarkRun = {
      runNumber: i + 1,
      label: i === 0 ? "Cold" : "Warm",
      inferenceSeconds: elapsed,
      inferenceSource: source,
      response: text,
    };
    runs.push(run);
    onRunComplete?.(run);
  }

  const coldSeconds = runs[0].inferenceSeconds;
  const warmRuns = runs.slice(1);
  const warmAverageSeconds =
    warmRuns.reduce((sum, r) => sum + r.inferenceSeconds, 0) / warmRuns.length;

  return {
    initializationSeconds,
    runs,
    coldSeconds,
    warmAverageSeconds,
  };
}

/**
 * Runs a Private-Mode (ONLY_ON_DEVICE) request containing a unique synthetic sentinel
 * so DevTools Network tab can confirm zero cloud requests transmit the sentinel.
 */
export async function runPrivateSentinelTest(
  sentinel: string,
  onProgress?: (fraction: number) => void
): Promise<PrivateSentinelResult> {
  const { model } = await ensureCompactLocalModel(onProgress);

  const prompt = `Workbook note ${sentinel}: Cells A1:A5 have blue fill with no legend. Summarize in <=10 words as JSON.`;
  const start = performance.now();
  const result = await model.generateContent(prompt);
  const inferenceSeconds = (performance.now() - start) / 1000;
  const source = result.response.inferenceSource ?? "unknown";

  if (source !== InferenceSource.ON_DEVICE) {
    throw new Error(`Private sentinel test expected ON_DEVICE but got: ${source}`);
  }

  return {
    sentinel,
    inferenceSource: source,
    inferenceSeconds,
    response: result.response.text(),
  };
}
