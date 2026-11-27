/**
 * src/ai/testCloudInference.ts
 *
 * Step 2 (cloud path) — Firebase AI Logic ONLY_IN_CLOUD inference verification.
 * This is the explicit-consent cloud-assisted mode.
 * Only call this after the user has explicitly consented.
 *
 * Uses Firebase AI Logic's Google-managed service-account authorization
 * (via Firebase Web app config + App Check) — no separate Gemini API key needed.
 * Uses gemini-3.5-flash-lite as the cost-effective supported cloud model.
 */

import {
  getGenerativeModel,
  InferenceMode,
  InferenceSource,
} from "firebase/ai";
import { initFirebase, validateFirebaseConfig } from "../firebase/config";

export interface CloudInferenceResult {
  inferenceSource: string;
  model: string;
  response: string;
  inferenceSeconds: number;
}

const CLOUD_MODEL = "gemini-3.5-flash-lite";

export async function testCloudInference(): Promise<CloudInferenceResult> {
  const validation = validateFirebaseConfig();
  if (!validation.isValidForCloud) {
    throw new Error(
      `Firebase configuration is incomplete. Replace placeholder values in .env.local for: ${validation.missingOrPlaceholderKeys.join(", ")}. Then restart the Vite dev server.`
    );
  }

  const { ai } = initFirebase();

  const model = getGenerativeModel(ai, {
    mode: InferenceMode.ONLY_IN_CLOUD,
    inCloudParams: {
      model: CLOUD_MODEL,
    },
  });

  console.log(`[SheetSense] Running cloud inference test (${CLOUD_MODEL})...`);
  const inferenceStart = performance.now();

  const result = await model.generateContent(
    "In one concise sentence, explain why a spreadsheet might use a legend to describe cell colours."
  );

  const inferenceSeconds = (performance.now() - inferenceStart) / 1000;
  const responseText = result.response.text();

  console.log("[SheetSense] Cloud inference source:", result.response.inferenceSource);
  console.log("[SheetSense] Cloud response:", responseText);
  console.log(`[SheetSense] Cloud inference time: ${inferenceSeconds.toFixed(2)}s`);

  if (result.response.inferenceSource !== InferenceSource.IN_CLOUD) {
    throw new Error(
      `Expected InferenceSource.IN_CLOUD but got: ${result.response.inferenceSource}`
    );
  }

  console.log("[SheetSense] ✅ IN_CLOUD inference verified.");

  return {
    inferenceSource: result.response.inferenceSource,
    model: CLOUD_MODEL,
    response: responseText,
    inferenceSeconds,
  };
}
