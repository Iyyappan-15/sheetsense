# SheetSense — Architecture

This document describes the actual implemented architecture of SheetSense. The diagram below is rendered by GitHub's Mermaid support.

---

## System Flow Diagram

```mermaid
flowchart TD
    A["📂 .xlsx Upload\n(browser file picker)"]
    B["File Validation\n(type, size, format check)"]
    C["Local XLSX Parser\n(ExcelJS + fflate + fast-xml-parser)"]
    D["Style Extraction\nFill hex · Font color · Bold\nTheme color resolution"]
    E["Conditional Formatting Extraction\ncellIs · colorScale → SUPPORTED\niconSet · dataBar · expression → UNSUPPORTED"]
    F["Visual Region Detection\nSpatial adjacency grouping\nStyle fingerprinting per worksheet"]
    G["Legend Discovery\nText pattern: 'Red = Critical'\nSwatch-label tables\nVertical / horizontal scans"]
    H{"Evidence Matching\n(deterministic)"}

    I["EXPLICIT\nUnambiguous legend match"]
    J["RULE_DERIVED\ncellIs / colorScale rule"]
    K["SUGGESTED\nAmbiguous / contradicted legend"]
    L["UNKNOWN\nNo matching evidence"]
    M["UNSUPPORTED\niconSet / dataBar / formula CF"]

    N["Deterministic Fallback\nNo AI call"]
    O["Minimized Evidence Packet\n(no raw cell values)"]

    P{"Inference Mode\nSelection"}
    Q["🔒 Private Mode\nGemini Nano\nInferenceMode.ONLY_ON_DEVICE\nNo Gemini Cloud model-generation request\n(App Check config traffic may occur)\nVerifies InferenceSource.ON_DEVICE"]
    R["☁️ Cloud-Assisted Mode\nFirebase AI Logic\nInferenceMode.ONLY_IN_CLOUD\ngemini-3.5-flash-lite\nVerifies InferenceSource.IN_CLOUD"]
    S["Firebase App Check\nreCAPTCHA Enterprise\n(production)"]

    T{"Structural Validation\nSchema · evidenceIds · regionId"}
    U["✅ STRUCTURALLY_VALIDATED\nAccessible Explanation"]
    V["⚠️ Deterministic Fallback\n(validation failed)"]

    W["Screen-Reader Accessible UI\nARIA live regions · keyboard nav\nRead Aloud · aria-describedby"]
    X["Session Cache\nKey: workbookContentHash :: worksheet\n:: regionId :: evidenceIds :: mode\nHash used for cache identity only\n(not sent to model)\nInvalidated on workbook replacement"]

    A --> B
    B --> C
    C --> D
    C --> E
    D --> F
    E --> F
    F --> G
    G --> H

    H --> I
    H --> J
    H --> K
    H --> L
    H --> M

    M --> N
    N --> W

    I --> O
    J --> O
    K --> O
    L --> O

    O --> X
    X -->|"cache miss"| P
    X -->|"cache hit"| U

    P -->|"Private mode\n(no consent required)"| Q
    P -->|"Cloud mode\n(explicit consent required)"| R
    R --> S
    S -->|"App Check token"| R

    Q --> T
    R --> T

    T -->|"valid"| U
    T -->|"invalid"| V

    U --> W
    V --> W
```

---

## UNSUPPORTED Path (Detail)

```mermaid
flowchart LR
    CF["CF Rule Detected\niconSet / dataBar\nexpression-based"]
    US["Classified: UNSUPPORTED"]
    DET["Deterministic Description\n'This region has iconSet conditional formatting.\nSemantic interpretation is not supported.'"]
    NOAI["❌ No AI call\nNo evidence packet built"]
    UI["Accessible UI\nclassification: UNSUPPORTED\nshown in region navigator"]

    CF --> US --> DET
    US --> NOAI
    DET --> UI
```

---

## Layer Descriptions

### Layer 1 — XLSX Parsing (`src/workbook/`)

| Module | Purpose |
|---|---|
| `loadWorkbook.ts` | Loads the `.xlsx` binary using ExcelJS; extracts worksheets, cells, styles and CF rules |
| `extractCells.ts` | Reads cell values, fill hex, font colour, bold flag per cell |
| `extractStyles.ts` | Resolves cell style index → fill/font/border properties |
| `resolveThemeColors.ts` | Converts Office Open XML theme colour references (`theme:4 tint:0.5`) to resolved hex values |
| `extractConditionalRules.ts` | Classifies each CF rule as `cellIs`, `colorScale` (SUPPORTED) or `iconSet`, `dataBar`, expression-based (UNSUPPORTED) |

The workbook is parsed **entirely in the browser**. The raw file is never uploaded to any server.

---

### Layer 2 — Visual Region Detection (`src/analysis/detectRegions.ts`, `clusterStyles.ts`, `styleFingerprint.ts`)

Cells within each worksheet are grouped by **style fingerprint** — a normalized string encoding fill hex, font colour and bold flag. Spatially connected cells (4-direction adjacency; diagonal-only connections are not merged) sharing the same fingerprint form a **VisualRegion**.

Conditional-formatting regions are represented separately and are not merged into static-style regions.

Each region receives a stable `regionId` derived from the worksheet name, range reference and fingerprint.

---

### Layer 3 — Legend Discovery (`src/analysis/findLegends.ts`)

The engine scans all worksheets for cells whose text matches known legend patterns:

- `"Red = Critical"` — text-pattern match, extracts colour word and semantic label
- `"Yellow: Pending"` — colon-separated variant
- Swatch-label tables — column of filled cells beside a column of label text
- Horizontal swatch rows

Each discovered candidate becomes a `LegendCandidate` with the matched fill hex, semantic label, detection method and source cell reference.

---

### Layer 4 — Evidence Matching (`src/analysis/matchEvidence.ts`, `validateEvidence.ts`, `buildEvidenceReport.ts`)

Each VisualRegion is matched against LegendCandidates and CF rules using deterministic rules:

| Region type | Matching rule | Classification |
|---|---|---|
| `conditional_cellIs` or `conditional_colorScale` | Rule is SUPPORTED | `RULE_DERIVED` |
| `conditional_unsupported` | Rule is UNSUPPORTED | `UNSUPPORTED` |
| `static_style` | Exactly one non-contradicted legend match | `EXPLICIT` |
| `static_style` | Match exists but hex is claimed by 2+ labels | `SUGGESTED` |
| `static_style` | No legend match | `UNKNOWN` |

No AI is involved in this layer. The result is a `WorkbookEvidenceReport` containing one `EvidenceRecord` per region.

---

### Layer 5 — Evidence Packet (`src/ai/buildEvidencePacket.ts`)

For AI-eligible regions (EXPLICIT, RULE_DERIVED, SUGGESTED, UNKNOWN), a `GroundedEvidencePacket` is built containing:

- Region ID, worksheet name, range reference, cell count
- Style properties (fill hex, font colour, bold flag, number format, unresolved-colour flag)
- Evidence classification and semantic label
- Supporting legend cell reference and legend text (for EXPLICIT)
- CF rule summary including type, operator, formulae and colour-scale stops where applicable
- `workbookContentHash` — a deterministic FNV-1a hash of the evidence records, used **internally for cache keying only and not sent to the model**

**Ordinary spreadsheet data-cell values are not included in the packet.** The packet is bounded to 4,096 bytes; oversized packets are rejected with an error.

UNSUPPORTED regions have `aiExplanationAllowed: false` — the packet-build step is bypassed and no model call is made.

---

### Layer 6 — Hybrid AI Inference (`src/ai/explainEvidence.ts`)

#### Private (On-Device)
- `InferenceMode.ONLY_ON_DEVICE` via Firebase AI Logic
- Chrome's supported on-device Gemini Nano capability
- `initializeDeviceModel()` called on first request; model cached for the session
- Response `inferenceSource` verified as `InferenceSource.ON_DEVICE`; error thrown if not
- No Gemini Cloud model-generation request is made; Firebase App Check configuration traffic may still occur

#### Cloud-Assisted
- `InferenceMode.ONLY_IN_CLOUD` with model `gemini-3.5-flash-lite`
- `cloudConsent` must be explicitly `true` before any cloud call
- Firebase App Check token (`ReCaptchaEnterpriseProvider`) automatically attached
- Response `inferenceSource` verified as `InferenceSource.IN_CLOUD`

Neither mode uses `InferenceMode.PREFER_ON_DEVICE`. Modes are never switched silently.

---

### Layer 7 — Explanation Validation (`src/ai/validateExplanation.ts`)

Both modes produce JSON. The validator checks:

1. All required fields are present (`regionId`, `evidenceStatus`, `shortDescription`, `detailedDescription`, `spokenDescription`, `supportingEvidenceIds`)
2. `evidenceStatus` matches one of `EXPLICIT`, `RULE_DERIVED`, `SUGGESTED`, `UNKNOWN`
3. `supportingEvidenceIds` reference only IDs that exist in the `WorkbookEvidenceReport`
4. `regionId` matches the requested region

If all checks pass: `valid: true`, `validationStatus: "STRUCTURALLY_VALIDATED"`.
If any check fails: `valid: false`, `validationStatus: "UNVERIFIED_FALLBACK"` → deterministic fallback returned.

> **Important scope:** `STRUCTURALLY_VALIDATED` confirms structural and evidence-reference constraints only. It does not constitute a complete semantic verification of every natural-language claim in the explanation.

---

### Layer 8 — Session Cache

```
Cache key: {workbookContentHash}::{worksheet}::{regionId}::{evidenceIds.join(",")}::{mode}
```

- Only `STRUCTURALLY_VALIDATED` results are cached
- Cache is invalidated when the workbook is replaced (`invalidateWorkbookCache(hash)`)
- Private and Cloud-Assisted explanations are cached separately (mode is part of the key)
- Cache is in-memory only; it does not persist across page reloads

---

### Layer 9 — Accessible UI (`src/components/`)

| Component | Responsibility |
|---|---|
| `WorkbookUpload.tsx` | File picker, drag-and-drop, validation feedback |
| `WorkbookOverview.tsx` | Worksheet summary, classification breakdown |
| `RegionNavigator.tsx` | Keyboard-navigable list of visual regions with ARIA roles |
| `RegionDetailPanel.tsx` | Evidence detail, inference mode selector, explanation display, Read Aloud |

ARIA features: `role="list"` / `role="listitem"` for region navigator; `aria-live="polite"` for explanation updates; `aria-pressed` on toggle buttons; `aria-describedby` linking region summary to explanation detail.

---

## What Does Not Exist

- **No server-side backend** — all parsing and evidence matching runs in the browser
- **No database** — no workbook or explanation data is persisted server-side
- **No authentication** — Firebase Auth is not used
- **No file storage** — the uploaded workbook is processed in memory and never written to Firebase Storage

Firebase is used exclusively for **App Check** (request verification) and **AI Logic** (model access).
