# SheetSense — Final Technical and Testing Report

**Project:** SheetSense — Evidence-Grounded Visual Spreadsheet Navigator
**Version:** Production deployment `31fd55b`
**Date:** 2026-11-28
**Production URL:** https://sheetsense-d27c6.web.app
**Repository:** https://github.com/Iyyappan-15/sheetsense

---

## Executive Summary

SheetSense is a browser-based accessibility tool that interprets the visual formatting of Microsoft Excel `.xlsx` workbooks and generates evidence-grounded, accessible natural-language explanations. It addresses a specific gap in spreadsheet accessibility: screen-reader users receive cell text, but the semantic meaning encoded in fill colours, font colours, bold formatting and conditional-formatting rules is not conveyed by conventional assistive technology.

The system parses XLSX files entirely in the browser, identifies visual regions, discovers workbook-provided legends, classifies each region using a five-tier deterministic evidence model, and generates explanations using a hybrid AI architecture (on-device Gemini Nano or cloud-assisted Firebase AI Logic). AI explanations are available for EXPLICIT, RULE_DERIVED, SUGGESTED and UNKNOWN regions, where the model is supplied with a minimized evidence packet and constrained by the detected formatting facts and uncertainty information. UNSUPPORTED regions bypass AI interpretation entirely. When workbook evidence is insufficient, the system preserves uncertainty rather than fabricating a meaning.

**Key outcomes:**
- 60/60 automated tests passing across 6 test suites
- Production deployment to Firebase Hosting verified
- Five evidence classifications tested across the four packaged demo workbooks (`EXPLICIT`, `RULE_DERIVED`, `UNKNOWN`, `UNSUPPORTED`) plus a synthetic contradiction test fixture (`SUGGESTED`)
- Live hybrid AI inference measured in Chrome: private (Gemini Nano) and cloud-assisted (gemini-3.5-flash-lite)
- Accessibility checks performed: ARIA source-code audit, Windows Narrator manual test, 320 CSS px reflow (no full WCAG conformance audit or certification is claimed)

---

## 1. Problem Definition

Spreadsheets are a primary medium for communicating structured data in professional settings. A widespread convention is to encode meaning in visual formatting:

- **Fill colour** — red cells indicate critical items; green cells indicate completion
- **Font colour and bold text** — emphasis and status signalling
- **Conditional formatting** — programmatic rules that change appearance based on cell values
- **Visual legends** — worksheets or ranges that map colours to labels

Conventional screen readers announce cell text. They do not interpret fill colours, font colours, or conditional-formatting rules as semantic signals. A cell containing "Task 47" with a red fill communicates "Critical status" to a sighted user; the same cell communicates only "Task 47" to a screen-reader user.

Existing accessibility tools generally focus on structural accessibility (table headers, cell navigation) or textual content. The specific problem of communicating colour-encoded visual meaning is underserved.

---

## 2. Motivation

The core design question was: *how do you generate an accessible explanation of a visual region without inventing meaning?*

The answer is: ground every explanation in workbook-provided evidence. Many workbooks that use colour coding also include a legend — a range that maps colours to labels. That evidence already exists in the workbook. The task is to find it, verify it, and use it as the basis for any explanation.

When a workbook does not provide sufficient evidence, the system must say so. This is not a failure mode — it is correct behaviour. An accessible explanation that fabricates a meaning is worse than no explanation.

---

## 3. Product Objectives

1. Parse `.xlsx` visual formatting locally without uploading the workbook.
2. Discover workbook-provided legends deterministically.
3. Assign evidence-based classifications using only workbook content.
4. Generate natural-language accessible explanations grounded in that evidence.
5. Support two inference modes: private (on-device) and cloud-assisted (explicit consent).
6. Preserve uncertainty — UNKNOWN is a valid and correct output.
7. Implement keyboard-accessible navigation, semantic controls, screen-reader announcements and responsive reflow, with selected accessibility checks performed manually and automatically.
8. Deploy to production with Firebase App Check enforced.

---

## 4. System Architecture

See [architecture.md](architecture.md) for the full Mermaid diagram and detailed layer descriptions.

**Pipeline summary:**

```
XLSX Upload
  → File Validation (type, size, format)
  → Local XLSX Parser (ExcelJS + fflate)
  → Style / Theme Color / CF Rule Extraction
  → Visual Region Detection (style fingerprint + spatial adjacency)
  → Legend Discovery (text pattern, swatch-label, table scans)
  → Evidence Matching (deterministic classification)
  → Evidence Packet (no raw cell values)
  → Inference Mode Selection
  → [Private: Gemini Nano] or [Cloud: Firebase AI Logic + App Check]
  → Structural Validation
  → Accessible Explanation or Deterministic Fallback
```

No server-side backend exists. Firebase is used only for App Check and AI Logic. No workbook data is stored server-side.

---

## 5. XLSX Parsing Implementation

**Technology:** ExcelJS 4.4, fflate 0.8, fast-xml-parser 5.12

The parser processes the Office Open XML format (`.xlsx` is a ZIP archive of XML files). Key extraction steps:

**Style extraction (`extractStyles.ts`):**
- Cell style index → fill properties (type, fgColor hex)
- Font properties: colour hex, bold flag
- Theme colour references (not resolved at this stage)

**Theme colour resolution (`resolveThemeColors.ts`):**
- Reads the Office Open XML theme XML embedded in the workbook
- Resolves `theme:N tint:T` references to concrete hex values using the Office Open XML luminance tint formula
- Required for workbooks that define colours through the theme palette rather than direct hex

**Conditional formatting extraction (`extractConditionalRules.ts`):**
- `cellIs` rules: comparator, value, format properties → `SUPPORTED`
- `colorScale` rules: colour stops and value ranges → `SUPPORTED`
- `iconSet` rules → `UNSUPPORTED` (detected, preserved, not semantically interpreted)
- `dataBar` rules → `UNSUPPORTED`
- Expression-based / formula rules → `UNSUPPORTED`

**Key design decision:** The parser does not assign semantic meaning. It extracts formatting properties. All classification is deferred to the evidence layer.

---

## 6. Visual Region Detection

**Module:** `detectRegions.ts`, `clusterStyles.ts`, `styleFingerprint.ts`

A **style fingerprint** is a normalized string encoding:
- Fill hex (resolved, normalized to uppercase)
- Font colour hex
- Bold flag

Cells within each worksheet are grouped by fingerprint. Spatially connected cells (4-direction adjacency: up, down, left, right; diagonal-only adjacency is not merged) sharing the same fingerprint form a **VisualRegion** with a stable `regionId`.

Conditional-formatting regions are represented separately and are not merged into static-style regions, because CF rules may apply to cells that also carry a base style.

---

## 7. Evidence Classification Engine

**Classification rules (deterministic, applied in order):**

| Region type | Condition | Classification |
|---|---|---|
| CF region | Rule is `cellIs` or `colorScale` | `RULE_DERIVED` |
| CF region | Rule is `iconSet`, `dataBar`, or expression-based | `UNSUPPORTED` |
| Static region | Exactly one non-contradicted legend match | `EXPLICIT` |
| Static region | Legend match exists but fill hex is claimed by 2+ labels | `SUGGESTED` |
| Static region | No legend match found | `UNKNOWN` |

**Legend discovery (`findLegends.ts`):**

The engine scans all worksheets for legend patterns:
- **Text pattern:** cell text matching `"{Color} = {Label}"` or `"{Color}: {Label}"` — the most reliable pattern
- **Swatch match:** filled cell adjacent to a text cell — the fill hex of the swatch is matched to the label text
- **Vertical table:** column of swatches beside a column of labels
- **Horizontal table:** row of swatches above a row of labels

Each `LegendCandidate` records: source cell reference, legend text, matched fill hex, semantic label, detection method, worksheet.

**Contradiction detection:** If the same fill hex is claimed by two or more legend candidates with different semantic labels, those candidates are marked `isContradicted: true`. Regions matching a contradicted hex receive `SUGGESTED` rather than `EXPLICIT`.

**No arbitrary confidence scores** — the evidence model deliberately omits a numerical confidence field. Classification is deterministic and reproducible.

---

## 8. Hybrid AI Integration

### Evidence packet (`buildEvidencePacket.ts`)

For AI-eligible regions, a `GroundedEvidencePacket` is assembled containing:
- Region metadata: ID, worksheet, range, cell count, style properties
- Classification and semantic label
- Supporting legend cell reference and legend text (if applicable)
- CF rule details (if applicable)
- `workbookContentHash` — a deterministic FNV-1a hash used internally for cache keying only (not sent to the model)

**Not included:** ordinary spreadsheet data-cell values.

UNSUPPORTED regions have `aiExplanationAllowed: false`. The packet is not built. No model call is made.

### Private (on-device) mode

```typescript
getGenerativeModel(ai, {
  mode: InferenceMode.ONLY_ON_DEVICE,
  onDeviceParams: { ... }
})
```

- `initializeDeviceModel()` called on first request; model cached for the session
- Response `inferenceSource` verified as `InferenceSource.ON_DEVICE`
- Error thrown immediately if source does not match — no silent fallback

**On-device prompt:** A compact prompt using `ON_DEVICE_RESPONSE_SCHEMA` (2-field: `evidenceStatus`, `summary`) to fit within on-device context constraints.

### Cloud-assisted mode

```typescript
getGenerativeModel(ai, {
  mode: InferenceMode.ONLY_IN_CLOUD,
  inCloudParams: { model: "gemini-3.5-flash-lite" },
  generationConfig: {
    responseMimeType: "application/json",
    responseSchema: CLOUD_EXPLANATION_RESPONSE_SCHEMA,
  },
})
```

- Requires `cloudConsent === true` before any call — enforced in code, not just UI
- Firebase App Check token automatically attached by the SDK
- Response `inferenceSource` verified as `InferenceSource.IN_CLOUD`

---

## 9. Prompt and Response Validation

**Cloud response schema** (enforced by Firebase AI Logic `responseSchema`):

```
regionId: string
evidenceStatus: enum [EXPLICIT, RULE_DERIVED, SUGGESTED, UNKNOWN]
shortDescription: string
detailedDescription: string
spokenDescription: string
supportingEvidenceIds: string[]
uncertaintyNote: string | null
```

**Structural validator (`validateExplanation.ts`):**

After receiving the raw JSON response, the validator checks:
1. All required fields present and non-empty
2. `evidenceStatus` is one of the four AI-eligible values
3. `supportingEvidenceIds` reference only evidence IDs that exist in the `WorkbookEvidenceReport`
4. `regionId` matches the requested region

**Outcomes:**
- All checks pass → `validationStatus: "STRUCTURALLY_VALIDATED"`, `valid: true`
- Any check fails → `validationStatus: "UNVERIFIED_FALLBACK"`, `valid: false`

**Important scope clarification:** `STRUCTURALLY_VALIDATED` confirms structural and evidence-reference constraints. It does not guarantee that every natural-language statement in the explanation is semantically correct or complete.

**Deterministic fallback:** When validation fails (or for UNSUPPORTED regions), a template-based explanation is returned describing the formatting without asserting a semantic meaning.

---

## 10. Privacy and App Check

**Browser-local processing:**
- The `.xlsx` file is read using the browser File API and processed entirely in memory
- No workbook upload occurs at any point
- Raw cell text values are not included in cloud evidence packets

**App Check (production):**
- Provider: `ReCaptchaEnterpriseProvider` with a real Enterprise Key ID
- `isTokenAutoRefreshEnabled: true`
- Debug tokens: gated by `import.meta.env.DEV` — not included in production Vite builds
- Firebase AI Logic App Check enforcement enabled since 2026-11-02

**Security fix applied during deployment audit:**
Before the final production build, an audit discovered that both occurrences of `import.meta.env.VITE_FIREBASE_APPCHECK_DEBUG_TOKEN` in `src/firebase/config.ts` were not guarded by `import.meta.env.DEV`. Without the guard, Vite would inline the debug token value into the production JS bundle. The fix wrapped both reads in the DEV guard. The production bundle was verified to contain no debug token values.

---

## 11. Accessibility Implementation

**ARIA structure:**
- Region navigator: `role="list"` with `role="listitem"` per region
- Read Aloud control: stable button label with `aria-pressed` toggle state
- Explanation updates: `aria-live="polite"` with `aria-atomic="true"` on the live region
- Cloud consent control: explicit `id`/`htmlFor` and `aria-describedby` pointing to the transmission disclosure paragraph
- Form controls: `aria-label` on interactive controls

**Three defects fixed (Test 9A):**
1. `aria-atomic="true"` was added to the explanation live region
2. Read Aloud was updated to use a stable label and `aria-pressed` toggle state
3. Cloud consent was updated to use explicit `id`/`htmlFor` and `aria-describedby` pointing to the actual transmission disclosure paragraph

**Manual verification:**
- Windows Narrator (Windows 11): region list announced correctly, explanation read on selection, Read Aloud button announced — user-confirmed working
- Keyboard navigation: Tab/Shift+Tab traverses all interactive controls; Enter/Space activates buttons

**Responsive layout:**
- Tested at 100%, 200% browser zoom and 320 CSS px viewport width
- Zero horizontal overflow observed at all three breakpoints (browser subagent verified)

> No full WCAG conformance audit or certification is claimed.

---

## 12. Testing Methodology

**Test framework:** Vitest 5.1 + @testing-library/react 16.3 + jsdom 31

**Test files and coverage (60/60 tests passing across six test files in 9.53s at final pre-deployment verification):**

| File | Focus |
|---|---|
| `fixtures.test.ts` | Manifest fixture validation — all 4 demo workbooks |
| `parser.test.ts` | XLSX loading, style extraction, theme colour resolution |
| `regions.test.ts` | Visual region detection, adjacency grouping, fingerprinting |
| `evidence.test.ts` | Evidence matching — all 5 classifications, including synthetic `SUGGESTED` contradiction fixture |
| `ai-explanations.test.ts` | AI transport injection, structural validation, cache behaviour, UNSUPPORTED path |
| `app-ui.test.tsx` | Full UI integration: upload, navigate, filter, generate explanation, accessibility |

**AI transport testing:** A `transport` injection parameter on `explainEvidencePacket` allows the AI transport to be replaced with a deterministic mock, enabling full unit testing of the validation and cache layers without real model calls.

---

## 13. Performance Findings

### 13A — Demo Workbook Baselines (Node/Vite SSR)

Measured using a local Node/Vite SSR benchmark script (`scripts/benchmarkWorkbook.mjs`, not currently committed to the repository; not Chrome browser upload).

| Workbook | Total analysis time | Populated cells |
|---|---|---|
| `status-board.xlsx` | 262.35 ms | 1,748 |
| `financial-heatmap.xlsx` | 45.89 ms | 198 |
| `ambiguous-formatting.xlsx` | 21.53 ms | 55 |
| `theme-colors.xlsx` | 16.08 ms | 13 |

Parsing is dominated by ExcelJS XML processing. Region detection and evidence report generation account for a small fraction of total analysis time.

### 13B — Synthetic Scaling (Node/Vite SSR, not Chrome)

Measured using local Node/Vite SSR scripts (`scripts/generateSyntheticWorkbooks.mjs` + `scripts/benchmarkWorkbook.mjs`, not currently committed to the repository).

| Cell count | Total analysis time | Parsing | Region detection | Evidence report | Peak heap |
|---|---|---|---|---|---|
| 9,997 | 769.92 ms | ~720 ms | ~35 ms | ~15 ms | ~45 MB |
| 49,997 | 2,154.36 ms | ~2,050 ms | ~65 ms | ~39 ms | ~72 MB |
| 99,997 | 4,602.14 ms | ~4,400 ms | ~140 ms | ~62 ms | ~89 MB |
| 139,997 | 6,264.65 ms | ~5,890 ms | ~274 ms | ~102 ms | ~105 MB |

**Findings:**
- Parsing dominates total analysis time at all workload sizes (93–94% of total)
- Region detection and evidence report generation scale sub-linearly
- Peak V8 heap at 139,997 cells: 105.41 MB; returned to 32.12 MB after GC

> **Limitation:** These benchmarks were executed in Node.js with Vite SSR, not through the Chrome browser file-upload workflow. Browser upload performance, including browser memory management and UI thread scheduling, may differ. The benchmark host reported 15.33 GB physical RAM; performance on an 8 GB machine has not been independently verified.

### 13C — Live Hybrid AI Performance (Chrome, `status-board.xlsx`)

Measured in Chrome at http://localhost:5173, Engineering Tasks worksheet, manually verified by user.

| Measurement | Mode | Region | Total latency | XHR latency | Source | Validation |
|---|---|---|---|---|---|---|
| First request (fresh session) | Private (Gemini Nano) | D4:D63 | 9.86s | — | `on_device` | `STRUCTURALLY_VALIDATED` |
| Warm | Private (Gemini Nano) | D64:D143 | 7.38s | — | `on_device` | `STRUCTURALLY_VALIDATED` |
| Cache hit | Private | D4:D63 | effectively immediate | — | `on_device (cached)` | — |
| First request (fresh session) | Cloud-Assisted | D4:D63 | 5.55s | 4.70s | `in_cloud` | `STRUCTURALLY_VALIDATED` |
| Warm | Cloud-Assisted | D64:D143 | 2.25s | 2.23s | `in_cloud` | `STRUCTURALLY_VALIDATED` |
| Cache hit | Cloud | D4:D63 | effectively immediate | — | `in_cloud (cached)` | — |

**Observations:**
- The 9.86s private measurement is the first request in a fresh application session; device-model initialization time was not separately reported
- Private mode warm latency (7.38s) reflects a subsequent request within the same session
- Cloud warm latency (2.25s) is significantly faster than private warm latency
- Live Chrome cache hits displayed the `(cached)` indicator with no new model-generation request and were effectively immediate in the UI (sub-millisecond lookup timing was measured separately in the Node benchmark in §13D, not in Chrome)
- Both modes produced `STRUCTURALLY_VALIDATED` results for EXPLICIT regions

> **Limitation:** Gemini Nano availability and performance depend on Chrome version, device hardware capability and on-device model readiness. These latencies were measured on a specific device and may differ on other hardware.

### 13D — Cache and Memory Stability (Node benchmark)

Measured using a local Node/Vite SSR script (`scripts/benchmarkStability.mjs`, not currently committed to the repository) with 8 successive workbook replacement cycles.

- 102 evidence packets built across 8 iterations at 139,997 cells
- Cache-hit latency: 0.008–0.014 ms
- Node process RSS peaked at 592 MB at the 140K workload level
- After workbook replacement and forced GC, heap returned to 32 MB

> **Limitation:** Node.js memory measurement (RSS, heapUsed) is not equivalent to Chrome process memory. Browser memory pressure, garbage collection scheduling and renderer overhead are not represented.

---

## 14. Production Deployment

**Platform:** Firebase Hosting (static single-page application)

**Build:**
```
vite v8.4.0 → dist/
  dist/index.html          0.46 KB
  dist/assets/index.css    30.14 KB (gzip: 6.24 KB)
  dist/assets/index.js     1,373 KB (gzip: 394.72 KB)
  + 4 demo .xlsx workbooks
  Total: 9 files
```

**Security posture at deployment:**
- No `.env.local` in `dist/`
- Debug token not present in production bundle (guarded by `import.meta.env.DEV`)
- No synthetic benchmark workbooks in `dist/`
- No smoke-test controls in `dist/`
- SPA routing: `** → /index.html` rewrite confirmed working

**Verification:**
- `GET https://sheetsense-d27c6.web.app/` → HTTP 200
- `GET https://sheetsense-d27c6.web.app/spa-test-route` → HTTP 200 (SPA rewrite works)

**Git commits:**

| Commit | Description |
|---|---|
| `cba7c48` | fix: improve SheetSense accessibility (Test 9A) |
| `a15b996` | fix: refine accessible control semantics |
| `328dd66` | fix: extend accessibility integration test |
| `bbe0723` | chore: configure Firebase Hosting deployment |
| `31fd55b` | chore: deploy to Firebase Hosting production |

---

## 15. Known Limitations

| Limitation | Impact | Mitigation |
|---|---|---|
| Test 10E skipped — large workbook uploads in Chrome browser | Cannot verify 140K-cell performance through browser file upload | Documented; Node benchmark provides proxy data |
| Test 10G skipped — repeated Chrome UI interaction | Cannot verify long-session stability in browser | Documented; cache and memory tested in Node |
| Synthetic benchmarks run in Node, not Chrome | Browser upload performance unverified | Node results are directional; real Chrome tests recommended |
| Benchmark host: 15.33 GB RAM | Cannot claim 8 GB laptop performance | Documented hardware mismatch |
| Gemini Nano: device-dependent | Private mode may not work on all hardware | Cloud-Assisted mode is the reliable fallback |
| `STRUCTURALLY_VALIDATED` scope | Does not guarantee semantic accuracy of natural language | Deterministic fallback always available |
| Theme colour resolution | Complex nested tint/shade references may not resolve perfectly in all Excel files | Tested with `theme-colors.xlsx` demo workbook |
| Formula-based CF rules | Classified UNSUPPORTED; not semantically interpreted | By design — documented |
| Multi-sheet legend propagation | A legend on Sheet 1 does not currently explain colours on Sheet 2 | Documented; listed as future improvement |

---

## 16. Future Improvements

- Support for `iconSet` and `dataBar` conditional-formatting rules
- Cross-worksheet legend propagation
- Formula-based CF rule evaluation (sandboxed)
- Support for `.xls` and `.ods` formats via additional parsers
- Persistent explanation cache across sessions (IndexedDB)
- Explanation export (PDF, ARIA-annotated HTML)
- Wider Gemini Nano model support as Chrome on-device AI matures
- Internationalization of legend pattern detection (non-English workbooks)

---

## 17. Conclusion

SheetSense demonstrates that spreadsheet visual meaning can be made accessible through a principled, evidence-grounded approach. The system avoids the most significant failure mode of AI-assisted accessibility tools — generating plausible-sounding but fabricated explanations — by supplying the model with a minimized evidence packet, constraining it with detected formatting facts and uncertainty information, and preserving uncertainty when evidence is absent.

The five-tier evidence classification model, the strict separation of deterministic evidence matching from AI explanation generation, and the UNSUPPORTED path that refuses AI interpretation for unsupported features all serve the same goal: ensuring that accessible explanations are honest.

The hybrid AI architecture — private on-device via Gemini Nano, cloud-assisted via Firebase AI Logic with explicit consent — demonstrates that accessibility and privacy can coexist. The structural validation layer checks response structure, region identity, classification constraints and supporting evidence references before accepting an AI explanation (without claiming complete semantic verification of every natural-language statement).

The production deployment at **https://sheetsense-d27c6.web.app** is verified, App Check enforced, and 60/60 tests passing.
