/**
 * src/ai/explainEvidence.ts
 *
 * Stage 5 (Module 3) — Firebase AI Logic Explanation Integration & Caching.
 *
 * Privacy & Execution Rules:
 * - Private Mode: InferenceMode.ONLY_ON_DEVICE, explicit initializeDeviceModel(),
 *   verifies InferenceSource.ON_DEVICE, NO cloud fallback.
 * - Cloud Mode: InferenceMode.ONLY_IN_CLOUD, requires explicit cloudConsent === true,
 *   sends ONLY the minimized GroundedEvidencePacket, verifies InferenceSource.IN_CLOUD.
 * - Never uses InferenceMode.PREFER_ON_DEVICE.
 * - Never silently switches between private and cloud modes.
 * - UNSUPPORTED packets never invoke AI; deterministic template is returned directly.
 * - Caches verified explanations per (workbookId, regionId, evidenceIds, mode).
 */

import {
  getGenerativeModel,
  InferenceMode,
  InferenceSource,
  Schema,
  type GenerativeModel,
} from "firebase/ai";
import { initFirebase, validateFirebaseConfig } from "../firebase/config";
import type { WorkbookEvidenceReport } from "../analysis/evidenceTypes";
import type { GroundedEvidencePacket } from "./buildEvidencePacket";
import {
  buildExplanationPrompt,
  buildOnDeviceExplanationPrompt,
  ON_DEVICE_RESPONSE_SCHEMA,
} from "./prompts";
import {
  buildDeterministicFallbackExplanation,
  parseRawExplanationJson,
  validateExplanation,
  type ValidatedExplanation,
} from "./validateExplanation";

export type ExplanationExecutionMode = "private" | "cloud";

export interface ExplainEvidenceOptions {
  mode: ExplanationExecutionMode;
  /** Must be explicitly true when mode === "cloud". */
  cloudConsent?: boolean;
  /** Optional progress callback for on-device model initialization (0..1). */
  onProgress?: (fraction: number) => void;
  /** Optional bypass cache flag. */
  bypassCache?: boolean;
  /** Optional injected model transport for deterministic unit testing. */
  transport?: ExplanationModelTransport;
}

export interface ModelGenerationResult {
  rawText: string;
  inferenceSource: string;
  initializationSeconds: number;
  inferenceSeconds: number;
}

export interface ExplanationModelTransport {
  generate(
    prompt: string,
    mode: ExplanationExecutionMode,
    onProgress?: (fraction: number) => void
  ): Promise<ModelGenerationResult>;
}

export interface ExplainEvidenceResult {
  explanation: ValidatedExplanation;
  mode: ExplanationExecutionMode;
  inferenceSource: string;
  initializationSeconds: number;
  inferenceSeconds: number;
  fromCache: boolean;
  rawModelOutput?: string;
}

const CLOUD_MODEL = "gemini-3.5-flash-lite";

// Session-level caches
let cachedOnDeviceModel: GenerativeModel | null = null;
let cachedOnDeviceInitialized = false;
const explanationCache = new Map<string, ExplainEvidenceResult>();

function buildCacheKey(
  packet: GroundedEvidencePacket,
  mode: ExplanationExecutionMode
): string {
  return `${packet.workbookContentHash}::${packet.worksheet}::${packet.regionId}::${packet.evidenceIds.join(",")}::${mode}`;
}

export function clearExplanationCache(): void {
  explanationCache.clear();
}

/**
 * Invalidates all cached explanations belonging to a specific workbook content hash
 * (e.g. when a workbook is replaced or reloaded).
 */
export function invalidateWorkbookCache(workbookContentHash: string): number {
  const prefix = `${workbookContentHash}::`;
  let removed = 0;
  for (const key of explanationCache.keys()) {
    if (key.startsWith(prefix)) {
      explanationCache.delete(key);
      removed++;
    }
  }
  return removed;
}

export function getExplanationCacheSize(): number {
  return explanationCache.size;
}

const CLOUD_EXPLANATION_RESPONSE_SCHEMA = Schema.object({
  properties: {
    regionId: Schema.string(),
    evidenceStatus: Schema.enumString({
      enum: ["EXPLICIT", "RULE_DERIVED", "SUGGESTED", "UNKNOWN"],
    }),
    shortDescription: Schema.string(),
    detailedDescription: Schema.string(),
    spokenDescription: Schema.string(),
    supportingEvidenceIds: Schema.array({ items: Schema.string() }),
    uncertaintyNote: Schema.string({ nullable: true }),
  },
});

/**
 * Default Firebase AI Logic transport reusing initFirebase() and App Check.
 */
export const firebaseExplanationTransport: ExplanationModelTransport = {
  async generate(
    prompt: string,
    mode: ExplanationExecutionMode,
    onProgress?: (fraction: number) => void
  ): Promise<ModelGenerationResult> {
    if (mode === "private") {
      const { ai } = initFirebase();

      if (!cachedOnDeviceModel) {
        cachedOnDeviceModel = getGenerativeModel(ai, {
          mode: InferenceMode.ONLY_ON_DEVICE,
          onDeviceParams: {
            createOptions: {
              expectedInputs: [{ type: "text", languages: ["en"] }],
              expectedOutputs: [{ type: "text", languages: ["en"] }],
            },
            promptOptions: {
              responseConstraint: ON_DEVICE_RESPONSE_SCHEMA,
            },
          },
        });
      }

      let initializationSeconds = 0;
      if (!cachedOnDeviceInitialized) {
        const initStart = performance.now();
        await cachedOnDeviceModel.initializeDeviceModel((progress: number) => {
          onProgress?.(progress);
        });
        initializationSeconds = (performance.now() - initStart) / 1000;
        cachedOnDeviceInitialized = true;
      }

      const infStart = performance.now();
      const result = await cachedOnDeviceModel.generateContent(prompt);
      const inferenceSeconds = (performance.now() - infStart) / 1000;
      const source = result.response.inferenceSource ?? "unknown";

      if (source !== InferenceSource.ON_DEVICE) {
        throw new Error(
          `Private mode expected InferenceSource.ON_DEVICE but received "${source}". Refusing unverified response.`
        );
      }

      return {
        rawText: result.response.text(),
        inferenceSource: source,
        initializationSeconds,
        inferenceSeconds,
      };
    }

    // Cloud-assisted mode: ONLY_IN_CLOUD
    const validation = validateFirebaseConfig();
    if (!validation.isValidForCloud) {
      throw new Error(
        `Firebase cloud configuration is incomplete: ${validation.missingOrPlaceholderKeys.join(", ")}.`
      );
    }

    const { ai } = initFirebase();
    const cloudModel = getGenerativeModel(ai, {
      mode: InferenceMode.ONLY_IN_CLOUD,
      inCloudParams: {
        model: CLOUD_MODEL,
      },
      generationConfig: {
        responseMimeType: "application/json",
        responseSchema: CLOUD_EXPLANATION_RESPONSE_SCHEMA,
      },
    });

    const infStart = performance.now();
    const result = await cloudModel.generateContent(prompt);
    const inferenceSeconds = (performance.now() - infStart) / 1000;
    const source = result.response.inferenceSource ?? "unknown";

    if (source !== InferenceSource.IN_CLOUD) {
      throw new Error(
        `Cloud mode expected InferenceSource.IN_CLOUD but received "${source}".`
      );
    }

    return {
      rawText: result.response.text(),
      inferenceSource: source,
      initializationSeconds: 0,
      inferenceSeconds,
    };
  },
};

/**
 * Generates and deterministically validates an explanation for a single
 * GroundedEvidencePacket on demand.
 */
export async function explainEvidencePacket(
  packet: GroundedEvidencePacket,
  report: WorkbookEvidenceReport,
  options: ExplainEvidenceOptions
): Promise<ExplainEvidenceResult> {
  const { mode, cloudConsent, onProgress, bypassCache, transport } = options;

  // Enforce explicit consent before any cloud operation
  if (mode === "cloud" && cloudConsent !== true) {
    throw new Error(
      "Cloud-assisted explanation requires explicit user consent (cloudConsent: true). " +
        "No data was sent to the cloud."
    );
  }

  // UNSUPPORTED rules never receive AI semantic interpretation
  if (!packet.aiExplanationAllowed || packet.classification === "UNSUPPORTED") {
    return {
      explanation: buildDeterministicFallbackExplanation(packet),
      mode,
      inferenceSource: "deterministic",
      initializationSeconds: 0,
      inferenceSeconds: 0,
      fromCache: false,
    };
  }

  const cacheKey = buildCacheKey(packet, mode);
  if (!bypassCache) {
    const cached = explanationCache.get(cacheKey);
    if (cached) {
      return {
        ...cached,
        fromCache: true,
        initializationSeconds: 0,
        inferenceSeconds: 0,
      };
    }
  }

  const prompt =
    mode === "private" && !transport
      ? buildOnDeviceExplanationPrompt(packet)
      : buildExplanationPrompt(packet);
  const activeTransport = transport ?? firebaseExplanationTransport;

  let generated: ModelGenerationResult;
  try {
    generated = await activeTransport.generate(prompt, mode, onProgress);
  } catch (err) {
    // Re-throw mode/consent/inference-source errors explicitly; never silently switch modes
    throw err;
  }

  // Verify expected inferenceSource matches requested execution mode
  if (mode === "private" && generated.inferenceSource !== InferenceSource.ON_DEVICE) {
    throw new Error(
      `Private mode violation: expected "${InferenceSource.ON_DEVICE}", got "${generated.inferenceSource}".`
    );
  }
  if (mode === "cloud" && generated.inferenceSource !== InferenceSource.IN_CLOUD) {
    throw new Error(
      `Cloud mode violation: expected "${InferenceSource.IN_CLOUD}", got "${generated.inferenceSource}".`
    );
  }

  let validated: ValidatedExplanation;
  try {
    const rawObj = JSON.parse(
      generated.rawText.trim().replace(/^```(?:json)?\s*|\s*```$/gi, "")
    ) as Record<string, unknown>;
    // In private mode using the compact 2-field ON_DEVICE_RESPONSE_SCHEMA,
    // expand `summary` into the explanation fields while keeping regionId and
    // supportingEvidenceIds bound to the packet's authoritative IDs.
    if (mode === "private" && !transport && typeof rawObj.summary === "string") {
      const summary = rawObj.summary.trim();
      const parsed = {
        regionId: packet.regionId,
        evidenceStatus: String(rawObj.evidenceStatus ?? ""),
        shortDescription: summary,
        detailedDescription: summary,
        spokenDescription: summary,
        supportingEvidenceIds: [...packet.evidenceIds],
        uncertaintyNote:
          packet.classification === "EXPLICIT" || packet.classification === "RULE_DERIVED"
            ? null
            : packet.contradictionDetail ?? "Meaning could not be verified from worksheet evidence.",
      };
      validated = validateExplanation(parsed, packet, report);
    } else {
      const parsed = parseRawExplanationJson(generated.rawText);
      validated = validateExplanation(parsed, packet, report);
    }
  } catch (parseErr) {
    const msg = parseErr instanceof Error ? parseErr.message : String(parseErr);
    validated = buildDeterministicFallbackExplanation(packet, [
      `Failed to parse AI JSON response: ${msg}`,
    ]);
  }

  const result: ExplainEvidenceResult = {
    explanation: validated,
    mode,
    inferenceSource: generated.inferenceSource,
    initializationSeconds: generated.initializationSeconds,
    inferenceSeconds: generated.inferenceSeconds,
    fromCache: false,
    rawModelOutput: generated.rawText,
  };

  // Cache only verified explanations
  if (validated.valid) {
    explanationCache.set(cacheKey, result);
  }

  return result;
}
