/**
 * src/ai/validateExplanation.ts
 *
 * Stage 5 (Module 4) — Deterministic Explanation Validator.
 *
 * The deterministic validator is authoritative — AI never validates itself.
 *
 * Checks:
 * 1. Region ID exists in the original validated WorkbookEvidenceReport.
 * 2. Supporting evidence IDs are non-empty and exist in the supplied GroundedEvidencePacket.
 * 3. AI evidenceStatus exactly matches the authoritative classification.
 * 4. AI cannot promote SUGGESTED or UNKNOWN evidence to EXPLICIT or RULE_DERIVED.
 * 5. AI cannot reinterpret UNSUPPORTED evidence.
 * 6. Authoritative cell counts, ranges, colors, and legend text are always
 *    sourced from the deterministic packet/report — never from unchecked AI output.
 * 7. Missing or invalid supporting evidence causes rejection / unverified fallback.
 */

import type {
  EvidenceClassification,
  EvidenceRecord,
  WorkbookEvidenceReport,
} from "../analysis/evidenceTypes";
import type { GroundedEvidencePacket } from "./buildEvidencePacket";

export interface RawAIExplanation {
  regionId: string;
  evidenceStatus: string;
  shortDescription: string;
  detailedDescription: string;
  spokenDescription: string;
  supportingEvidenceIds: string[];
  uncertaintyNote: string | null;
}

export interface ValidatedExplanation {
  valid: boolean;
  verificationStatus:
    | "STRUCTURALLY_VALIDATED"
    | "UNVERIFIED_FALLBACK"
    | "DETERMINISTIC_UNSUPPORTED";
  validationErrors: string[];
  // Authoritative deterministic fields (never overridden by AI)
  regionId: string;
  worksheet: string;
  range: string;
  cellCount: number;
  classification: EvidenceClassification;
  legendCellRef: string | null;
  legendText: string | null;
  fillColor: string | null;
  supportingEvidenceIds: string[];
  // Narrative fields (from AI when valid, or deterministic template on fallback/UNSUPPORTED)
  shortDescription: string;
  detailedDescription: string;
  spokenDescription: string;
  uncertaintyNote: string | null;
}

/**
 * Parses a raw JSON string from Gemini into RawAIExplanation.
 * Strips optional markdown code fences if a model wraps JSON in ```json ... ```.
 */
export function parseRawExplanationJson(rawText: string): RawAIExplanation {
  const trimmed = rawText.trim();
  const fenceMatch = trimmed.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
  const jsonText = fenceMatch ? fenceMatch[1].trim() : trimmed;

  const parsed = JSON.parse(jsonText) as Record<string, unknown>;
  if (!parsed || typeof parsed !== "object") {
    throw new Error("AI response is not a JSON object.");
  }

  return {
    regionId: String(parsed.regionId ?? ""),
    evidenceStatus: String(parsed.evidenceStatus ?? ""),
    shortDescription: String(parsed.shortDescription ?? ""),
    detailedDescription: String(parsed.detailedDescription ?? ""),
    spokenDescription: String(parsed.spokenDescription ?? ""),
    supportingEvidenceIds: Array.isArray(parsed.supportingEvidenceIds)
      ? parsed.supportingEvidenceIds.map((id) => String(id))
      : [],
    uncertaintyNote:
      parsed.uncertaintyNote === null || parsed.uncertaintyNote === undefined
        ? null
        : String(parsed.uncertaintyNote),
  };
}

/**
 * Generates a deterministic, evidence-grounded fallback explanation
 * when AI output fails validation or when a region is UNSUPPORTED.
 */
export function buildDeterministicFallbackExplanation(
  packet: GroundedEvidencePacket,
  validationErrors: string[] = []
): ValidatedExplanation {
  const isUnsupported = packet.classification === "UNSUPPORTED";

  let shortDescription: string;
  let detailedDescription: string;
  let spokenDescription: string;
  let uncertaintyNote: string | null = null;

  switch (packet.classification) {
    case "EXPLICIT":
      shortDescription = `${packet.worksheet}!${packet.range} (${packet.cellCount} cells): ${packet.semanticLabel ?? "Legend matched"}.`;
      detailedDescription = `The ${packet.worksheet} worksheet contains ${packet.cellCount} cells in ${packet.range} formatted with ${packet.formatting.fillColor ?? "no fill"}, matching legend cell ${packet.legendCellRef} ("${packet.legendText}").`;
      spokenDescription = `${packet.cellCount} cells in ${packet.worksheet} ${packet.range} are marked ${packet.semanticLabel ?? "by legend"} per legend ${packet.legendCellRef}.`;
      break;
    case "RULE_DERIVED":
      shortDescription = `${packet.worksheet}!${packet.range} (${packet.cellCount} cells): Conditional formatting (${packet.conditionalRule?.type ?? "rule"}).`;
      detailedDescription = `Formatting in ${packet.worksheet}!${packet.range} (${packet.cellCount} cells) is derived from conditional-formatting rule ${packet.conditionalRule?.ruleId ?? ""}.`;
      spokenDescription = `${packet.cellCount} cells in ${packet.worksheet} ${packet.range} use a ${packet.conditionalRule?.type ?? "conditional"} formatting rule.`;
      break;
    case "SUGGESTED":
      shortDescription = `${packet.worksheet}!${packet.range} (${packet.cellCount} cells): Uncertain — conflicting legend evidence.`;
      detailedDescription = `Formatting in ${packet.worksheet}!${packet.range} (${packet.cellCount} cells, fill ${packet.formatting.fillColor ?? "none"}) has conflicting legend evidence and cannot be verified.`;
      spokenDescription = `${packet.cellCount} cells in ${packet.worksheet} ${packet.range} have uncertain meaning due to conflicting legends.`;
      uncertaintyNote =
        packet.contradictionDetail ?? "Conflicting legend evidence detected.";
      break;
    case "UNSUPPORTED":
      shortDescription = `${packet.worksheet}!${packet.range}: Unsupported conditional-formatting rule (${packet.conditionalRule?.type ?? "expression"}).`;
      detailedDescription = `Range ${packet.worksheet}!${packet.range} uses an unsupported conditional-formatting rule (${packet.conditionalRule?.unsupportedReason ?? "formula/expression execution is disabled"}). No semantic meaning is assigned.`;
      spokenDescription = `Range ${packet.worksheet} ${packet.range} uses an unsupported conditional formatting rule and cannot be interpreted automatically.`;
      uncertaintyNote =
        packet.conditionalRule?.unsupportedReason ??
        "Unsupported conditional-formatting rule.";
      break;
    case "UNKNOWN":
    default:
      shortDescription = `${packet.worksheet}!${packet.range} (${packet.cellCount} cells): Unexplained visual formatting (${packet.formatting.fillColor ?? "no fill"}).`;
      detailedDescription = `The ${packet.worksheet} worksheet contains ${packet.cellCount} cells in ${packet.range} with fill ${packet.formatting.fillColor ?? "none"}. No matching legend or conditional-formatting rule was found.`;
      spokenDescription = `${packet.cellCount} cells in ${packet.worksheet} ${packet.range} have visual formatting with no matching legend or rule; meaning is unknown.`;
      uncertaintyNote = "No matching worksheet legend or conditional-formatting rule was found.";
      break;
  }

  return {
    valid: isUnsupported,
    verificationStatus: isUnsupported
      ? "DETERMINISTIC_UNSUPPORTED"
      : "UNVERIFIED_FALLBACK",
    validationErrors,
    regionId: packet.regionId,
    worksheet: packet.worksheet,
    range: packet.range,
    cellCount: packet.cellCount,
    classification: packet.classification,
    legendCellRef: packet.legendCellRef,
    legendText: packet.legendText,
    fillColor: packet.formatting.fillColor,
    supportingEvidenceIds: [...packet.evidenceIds],
    shortDescription,
    detailedDescription,
    spokenDescription,
    uncertaintyNote,
  };
}

/**
 * Validates an AI-generated explanation against the GroundedEvidencePacket
 * and the authoritative WorkbookEvidenceReport.
 */
export function validateExplanation(
  rawAI: RawAIExplanation,
  packet: GroundedEvidencePacket,
  report: WorkbookEvidenceReport
): ValidatedExplanation {
  const errors: string[] = [];

  if (!report.validationPassed) {
    errors.push("Authoritative WorkbookEvidenceReport has not passed validation.");
  }

  // 1. Region ID must exist in the authoritative report and match packet
  const authRecord: EvidenceRecord | undefined = report.evidenceRecords.find(
    (r) => r.regionId === packet.regionId
  );
  if (!authRecord) {
    errors.push(`Region "${packet.regionId}" does not exist in WorkbookEvidenceReport.`);
  }
  if (rawAI.regionId !== packet.regionId) {
    errors.push(
      `AI regionId "${rawAI.regionId}" does not match packet regionId "${packet.regionId}".`
    );
  }

  // 2. UNSUPPORTED cannot be reinterpreted by AI
  if (packet.classification === "UNSUPPORTED") {
    errors.push(
      `UNSUPPORTED region "${packet.regionId}" must not receive AI semantic interpretation.`
    );
    return buildDeterministicFallbackExplanation(packet, errors);
  }

  // 3. Supporting evidence IDs must be non-empty and exist in the supplied packet
  if (rawAI.supportingEvidenceIds.length === 0) {
    errors.push("AI explanation is missing supportingEvidenceIds.");
  } else {
    const allowedIds = new Set(packet.evidenceIds);
    for (const id of rawAI.supportingEvidenceIds) {
      if (!allowedIds.has(id)) {
        errors.push(
          `AI cited invalid or ungrounded supportingEvidenceId "${id}" (expected: ${packet.evidenceIds.join(", ")}).`
        );
      }
    }
  }

  // 4. AI evidenceStatus must match authoritative classification (no promotion!)
  const normalizedAIStatus = rawAI.evidenceStatus.trim().toUpperCase();
  if (normalizedAIStatus !== packet.classification) {
    if (
      (packet.classification === "SUGGESTED" || packet.classification === "UNKNOWN") &&
      (normalizedAIStatus === "EXPLICIT" || normalizedAIStatus === "RULE_DERIVED")
    ) {
      errors.push(
        `Status promotion rejected: AI attempted to promote ${packet.classification} to ${normalizedAIStatus}.`
      );
    } else {
      errors.push(
        `AI evidenceStatus "${rawAI.evidenceStatus}" does not match authoritative classification "${packet.classification}".`
      );
    }
  }

  // 5. Required prose fields must be non-empty
  if (!rawAI.shortDescription.trim()) {
    errors.push("AI explanation is missing shortDescription.");
  }
  if (!rawAI.detailedDescription.trim()) {
    errors.push("AI explanation is missing detailedDescription.");
  }
  if (!rawAI.spokenDescription.trim()) {
    errors.push("AI explanation is missing spokenDescription.");
  }

  if (errors.length > 0) {
    return buildDeterministicFallbackExplanation(packet, errors);
  }

  // Structurally validated: combine AI prose with strictly authoritative deterministic metadata.
  // Note: STRUCTURALLY_VALIDATED means JSON schema, regionId, evidenceIds, and classification
  // passed deterministic checks; it does not imply full semantic entailment of every prose claim.
  return {
    valid: true,
    verificationStatus: "STRUCTURALLY_VALIDATED",
    validationErrors: [],
    regionId: packet.regionId,
    worksheet: packet.worksheet,
    range: packet.range,
    cellCount: packet.cellCount,
    classification: packet.classification,
    legendCellRef: packet.legendCellRef,
    legendText: packet.legendText,
    fillColor: packet.formatting.fillColor,
    supportingEvidenceIds: [...packet.evidenceIds],
    shortDescription: rawAI.shortDescription.trim(),
    detailedDescription: rawAI.detailedDescription.trim(),
    spokenDescription: rawAI.spokenDescription.trim(),
    uncertaintyNote:
      packet.classification === "EXPLICIT" || packet.classification === "RULE_DERIVED"
        ? null
        : rawAI.uncertaintyNote ??
          packet.contradictionDetail ??
          "Meaning could not be verified from worksheet evidence.",
  };
}
