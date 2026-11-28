# SheetSense

**Evidence-Grounded Visual Spreadsheet Navigator**

> *Spreadsheets communicate meaning through colour, bold text and conditional formatting — SheetSense makes that meaning accessible, honestly.*

**[Live Application →](https://sheetsense-d27c6.web.app)** &nbsp;|&nbsp; **[GitHub →](https://github.com/Iyyappan-15/sheetsense)**

---

## The Problem

Spreadsheets routinely communicate important information through visual signals:

- **Fill colours** — red cells mean critical, green cells mean complete
- **Font colours and bold text** — emphasis and status at a glance
- **Conditional formatting** — rules that change cell appearance based on value
- **Visual legends** — worksheets that define what each colour means

Screen-reader users who rely on assistive technology receive the **cell text**, but the **visual meaning** — encoded in fill hex values, style rules and workbook legends — is not conveyed by conventional assistive technology.

Simply extracting text is not enough. A cell containing "Task 47" tells a screen-reader user nothing about whether it is critical, pending, or complete. That meaning lives in the formatting, not the text.

SheetSense addresses this specific gap: it reads and interprets spreadsheet visual formatting to generate evidence-grounded, accessible explanations.

---

## Our Solution

SheetSense accepts `.xlsx` workbooks and processes them **entirely in the browser**:

1. **Parses styles and formatting locally** — ExcelJS reads fill colours, font colours, bold flags, theme colour references and conditional-formatting rules without uploading the workbook.
2. **Detects visual regions** — spatially connected cells sharing the same style fingerprint are grouped into named regions per worksheet.
3. **Discovers workbook legends** — the engine searches for text patterns such as `"Red = Critical"`, `"Yellow = Pending"` and swatch-label tables across all worksheets.
4. **Matches evidence deterministically** — each visual region is classified using only what the workbook itself provides.
5. **Generates accessible explanations** — hybrid AI produces natural-language descriptions grounded in the evidence record.
6. **Preserves uncertainty** — when a meaning cannot be determined from workbook evidence, SheetSense says so rather than inventing an answer.

> **Core principle: an AI explanation must never turn missing evidence into a factual spreadsheet meaning.**

---

## Five Evidence Classifications

SheetSense assigns one of five classifications to every visual region, based solely on what the workbook provides.

| Classification | Meaning | AI explanation? |
|---|---|---|
| **EXPLICIT** | Meaning confirmed by an unambiguous workbook legend (e.g. `H2: "Red = Critical"`) | Yes |
| **RULE_DERIVED** | Meaning or behaviour defined by a supported conditional-formatting rule (`cellIs`, `colorScale`) | Yes |
| **SUGGESTED** | A potential interpretation exists but it is ambiguous or contradicted by another legend entry for the same colour | Yes, with explicit uncertainty note |
| **UNKNOWN** | Formatting exists; the workbook provides insufficient evidence for a semantic meaning | Yes, describes formatting and uncertainty |
| **UNSUPPORTED** | The formatting feature or rule (e.g. expression-based CF) is not currently supported for semantic interpretation | **No** — deterministic description only |

> **UNSUPPORTED regions never invoke AI semantic interpretation.** A deterministic description of the formatting is returned directly.
>
> **AI explanations are available for EXPLICIT, RULE_DERIVED, SUGGESTED and UNKNOWN regions.** For UNKNOWN and SUGGESTED, the model is supplied with the detected formatting facts and uncertainty information. SheetSense provides a minimized evidence packet to the model and validates the response structure, region identity, classification constraints and supporting evidence references. `STRUCTURALLY_VALIDATED` does not guarantee complete semantic correctness of every generated natural-language statement.

### Demo workbook examples

| Workbook | Demonstrated classifications | Notes |
|---|---|---|
| `status-board.xlsx` | EXPLICIT, UNKNOWN | Explicit legend matching (`Red = Critical`, `Yellow = Pending`, `Green = Completed`); isolated range `F40:F42` has no legend → UNKNOWN |
| `financial-heatmap.xlsx` | RULE_DERIVED, UNSUPPORTED | `cellIs` and `colorScale` rules → RULE_DERIVED; expression-based CF rule `AND($D4<0,$E4<-0.15)` on `Quarterly Variance!F4:F33` → UNSUPPORTED |
| `ambiguous-formatting.xlsx` | UNKNOWN | All regions are UNKNOWN — the workbook contains no legends and no conditional rules, demonstrating SheetSense's uncertainty preservation |
| `theme-colors.xlsx` | UNKNOWN (after theme colour resolution) | Office Open XML theme colour references resolved to hex before matching; no legends provided → all regions UNKNOWN |

> **Note on SUGGESTED:** The SUGGESTED classification is verified by the automated test suite using a synthetic contradiction fixture (two legend entries mapping different labels to the same fill hex). None of the four packaged demo workbooks demonstrate SUGGESTED in the application UI; it requires a workbook with conflicting legends.

---

## Features

**Workbook handling**
- `.xlsx` upload with client-side file-type and size validation
- Local workbook parsing — the raw workbook never leaves the browser
- Style and theme colour extraction (Office Open XML theme colour resolution via HLS luminance tint formula)
- Conditional-formatting analysis (`cellIs`, `colorScale` supported; expression-based rules detected as UNSUPPORTED)
- Visual region discovery with spatial adjacency grouping (4-direction; diagonal-only connections not merged)
- Workbook legend search across all worksheets
- Evidence provenance — every explanation references the workbook evidence that supports it

**Hybrid AI explanations**
- Private on-device inference (Gemini Nano, Chrome AI)
- Cloud-assisted inference with explicit consent
- Structural response validation — only validated responses accepted
- Deterministic fallback when AI validation fails
- Evidence-grounded prompts using minimized evidence packets
- Session-level explanation cache (invalidated on workbook replacement)
- Read Aloud for each explanation

**Accessibility**
- Keyboard-navigable region list and detail panel
- Semantic ARIA structure (`role`, `aria-label`, `aria-live`, `aria-describedby`)
- Responsive layout tested at 320 CSS px reflow width
- Read Aloud using the Web Speech API

---

## Hybrid AI Architecture

SheetSense uses [Firebase AI Logic](https://firebase.google.com/docs/ai-logic) with two strictly separated inference modes. The mode is never switched silently.

### Private (On-Device) Mode

```
InferenceMode.ONLY_ON_DEVICE
→ Chrome's supported on-device Gemini Nano capability
→ Verified: InferenceSource.ON_DEVICE
→ Never silently falls back to cloud
→ No Gemini Cloud model-generation request
  (Firebase App Check configuration traffic may still occur)
```

The first request includes device model initialisation. Subsequent requests within the same session reuse the cached model.

### Cloud-Assisted Mode

```
InferenceMode.ONLY_IN_CLOUD (gemini-3.5-flash-lite)
→ Requires explicit user consent checkbox
→ Sends only the minimized GroundedEvidencePacket
→ Verified: InferenceSource.IN_CLOUD
→ Protected by Firebase App Check (reCAPTCHA Enterprise)
```

The minimized evidence packet contains **only** selected-region formatting metadata (fill colour, font colour, bold flag), the evidence classification, relevant supporting legend text and conditional-formatting rule details where applicable. It does not contain ordinary spreadsheet data-cell values. The workbook content hash is used internally for cache keying only and is not sent to the model.

### Explanation validation

Both modes produce a JSON response that is validated against a structural schema before acceptance:

- Required fields are present
- `evidenceStatus` matches one of the four AI-eligible classifications
- `supportingEvidenceIds` reference only evidence IDs that exist in the workbook report
- `regionId` matches the requested region

> `STRUCTURALLY_VALIDATED` confirms structural and evidence-reference constraints. It does not constitute a complete semantic verification of every natural-language claim in the explanation.

When structural validation fails, a deterministic fallback explanation is returned.

---

## Privacy and Security

| Property | Behaviour |
|---|---|
| Workbook parsing | Local, in the browser — the workbook file is never uploaded |
| Ordinary cell values | Not included in cloud evidence packets |
| Cloud transmission | Requires explicit opt-in consent per session |
| Cloud packet contents | Formatting metadata, classification, legend text, CF rule details |
| App Check (production) | reCAPTCHA Enterprise — no debug tokens in production builds |
| Private mode | No Gemini Cloud model-generation request; never falls back to cloud silently |
| UNSUPPORTED regions | Never send data to AI |

> SheetSense does not make absolute promises of privacy or security. The browser environment and your network are outside the application's control.

---

## Architecture

See **[docs/architecture.md](docs/architecture.md)** for the full Mermaid diagram and layer-by-layer description.

**Summary:**

```
XLSX Upload → Local Parser → Style/CF Extraction → Region Detection
→ Legend Discovery → Evidence Matching → Evidence Packet
→ [Private: Gemini Nano] or [Cloud: Firebase AI Logic + App Check]
→ Structural Validation → Accessible Explanation or Deterministic Fallback
```

---

## Technology Stack

Inspected from `package.json` and actual source imports.

**Runtime**

| Library | Version | Purpose |
|---|---|---|
| React | 19.3 | UI framework |
| TypeScript | 7.0 | Type safety |
| Vite | 8.4 | Build tool and dev server |
| Tailwind CSS | 4.3 | Utility-first styling |
| ExcelJS | 4.4 | XLSX parsing and style extraction |
| fast-xml-parser | 5.12 | Supplementary XML parsing |
| fflate | 0.8 | In-browser ZIP decompression |
| Firebase | 12.19 | App Check + AI Logic (`firebase/ai`) |

**Testing & Dev**

| Library | Version | Purpose |
|---|---|---|
| Vitest | 5.1 | Unit and integration test runner |
| @testing-library/react | 16.3 | Component testing |
| jsdom | 31.0 | DOM environment for tests |
| oxlint | 1.94 | Fast linter |

**Firebase services used**

- Firebase App Check (reCAPTCHA Enterprise)
- Firebase AI Logic (`getAI`, `GoogleAIBackend`, `getGenerativeModel`)

---

## Demo Workbooks

All four demo workbooks are included in the repository at `public/demo-workbooks/` and are available directly in the production application.

| File | Worksheet(s) | Scenario |
|---|---|---|
| `status-board.xlsx` | Overview · Engineering Tasks · Operations & QA | Multi-sheet status board with explicit colour legends. Engineering Tasks uses `H2–H4` to map red/yellow/green fills to Critical/Pending/Completed. An isolated orange range `F40:F42` has no legend → UNKNOWN. |
| `financial-heatmap.xlsx` | Quarterly Variance · Department Summary | Financial data with supported `cellIs` rules (D4:D13, D24:D33) and a 3-colour `colorScale` (E4:E33) → RULE_DERIVED. An expression-based CF rule `AND($D4<0,$E4<-0.15)` on F4:F33 → UNSUPPORTED. |
| `ambiguous-formatting.xlsx` | Review Sheet | Intentionally legendless workbook with red, yellow, green and purple fills and bold blue font — all UNKNOWN. Demonstrates SheetSense's refusal to invent meaning when workbook evidence is absent. |
| `theme-colors.xlsx` | Theme Swatches | Office Open XML theme colour reference workbook. SheetSense resolves theme references (e.g. `theme:4 tint:0.4` → `#95B3D7`) to hex before attempting legend matching. No legends → all regions UNKNOWN. |

---

## Getting Started

### Prerequisites

- Node.js 20 or later
- Chrome (required for Private on-device mode; Cloud-Assisted mode works in any modern browser)
- A Firebase project with AI Logic and App Check enabled

### Clone and install

```powershell
git clone https://github.com/Iyyappan-15/sheetsense.git
cd sheetsense
npm install
```

### Configure environment

```powershell
copy .env.example .env.local
```

Edit `.env.local` and fill in your real values (see `.env.example` for all variable names):

```env
VITE_FIREBASE_API_KEY=<from Firebase Console → Project Settings → General → Your apps>
VITE_FIREBASE_AUTH_DOMAIN=your-project.firebaseapp.com
VITE_FIREBASE_PROJECT_ID=your-project-id
VITE_FIREBASE_STORAGE_BUCKET=your-project.firebasestorage.app
VITE_FIREBASE_MESSAGING_SENDER_ID=<from Firebase Console>
VITE_FIREBASE_APP_ID=<from Firebase Console>

# reCAPTCHA Enterprise site key
# Source: Firebase Console → App Check → your app → Edit configuration
# Required by ReCaptchaEnterpriseProvider even in debug/localhost mode
VITE_FIREBASE_RECAPTCHA_SITE_KEY=your-recaptcha-enterprise-site-key

# App Check debug token — localhost development only, never commit
# Generate: npm run dev → Chrome DevTools Console → copy UUID printed by Firebase
# Register: Firebase Console → App Check → Manage debug tokens
VITE_FIREBASE_APPCHECK_DEBUG_TOKEN=your-registered-debug-token
```

> **Never commit `.env.local`.** It is listed in `.gitignore`. See `.env.example` for all variable names.

### Run the development server

```powershell
npm run dev
```

Open **http://localhost:5173** in Chrome.

### Run tests

```powershell
npm test
```

### Production build

```powershell
npm run build
```

---

## Production Deployment

SheetSense is deployed to **[Firebase Hosting](https://firebase.google.com/docs/hosting)** as a static single-page application.

- **Production URL:** https://sheetsense-d27c6.web.app
- **Firebase project:** `sheetsense-d27c6`
- **SPA routing:** `firebase.json` rewrites all routes to `index.html`
- **App Check:** reCAPTCHA Enterprise enforced — debug tokens excluded from production builds via `import.meta.env.DEV` guards

To deploy:

```powershell
npm run build
npx firebase-tools deploy --only hosting --project sheetsense-d27c6
```

---

## Testing and Results

**Automated tests: 60/60 passed** across 6 test files.

| Test file | Focus |
|---|---|
| `fixtures.test.ts` | Manifest fixture validation — all 4 demo workbooks |
| `parser.test.ts` | XLSX loading, style extraction, theme colour resolution |
| `regions.test.ts` | Visual region detection, adjacency, fingerprinting |
| `evidence.test.ts` | Evidence matching — all 5 classifications, contradiction detection |
| `ai-explanations.test.ts` | AI transport, structural validation, cache, UNSUPPORTED path |
| `app-ui.test.tsx` | Full UI integration including accessible controls |

**Additional verification:**

- Production build succeeded (9 files, debug tokens excluded from bundle)
- Upload validation, privacy regression and cache invalidation checks passed
- Keyboard-accessible navigation, semantic controls, screen-reader announcements and responsive reflow implemented and tested:
  - ARIA source-code audit: 3 defects identified and fixed
  - Windows Narrator: manually confirmed by user
  - Responsive layout tested at 100%, 200% zoom and 320 CSS px width — zero horizontal overflow
  - No full WCAG conformance audit or certification is claimed
- Four demo workbooks benchmarked (see [docs/final-technical-report.md](docs/final-technical-report.md))
- Live hybrid AI generation measured in Chrome

### Disclosed limitations

- **Test 10E skipped** — large-workbook upload stress testing in a live Chrome browser was not completed.
- **Test 10G skipped** — repeated live Chrome UI interaction stress testing was not completed.
- **Synthetic scaling benchmarks** (10K–140K cells) were run using Node.js / Vite SSR, not the browser upload workflow.
- **Benchmark host** reported 15.33 GB RAM. Performance on an 8 GB machine has not been independently verified.
- **Gemini Nano** availability depends on Chrome version, hardware capability and on-device model readiness.
- **Expression-based, `iconSet` and `dataBar` CF rules** are classified UNSUPPORTED and receive no AI semantic interpretation by design.
- **Multi-worksheet legend propagation** is not implemented — a legend on one sheet does not currently explain colours on a different sheet.

---

## Related Work

SheetSense builds on and is informed by:

- **Microsoft Accessibility Insights** — structural accessibility testing for web applications, focused on DOM and ARIA conformance rather than spreadsheet visual semantics.
- **NVDA and JAWS spreadsheet modes** — screen readers announce cell content and navigation; they do not interpret fill colours or conditional-formatting rules as semantic signals.
- **WCAG 1.4.1 (Use of Color)** — the guideline that information must not be conveyed by colour alone, motivating the need for tools like SheetSense.
- **Firebase AI Logic documentation** — [firebase.google.com/docs/ai-logic](https://firebase.google.com/docs/ai-logic) — the SDK used for both on-device and cloud inference.
- **Office Open XML specification (ECMA-376)** — the format underlying `.xlsx` files, including the theme colour and conditional-formatting schemas parsed by SheetSense.

SheetSense's specific contribution is the combination of deterministic workbook legend discovery, a five-tier uncertainty-preserving evidence model, and consent-based hybrid AI explanations — particularly the ability to report UNKNOWN rather than fabricating a meaning when evidence is absent.

---

## Roadmap and Possible Future Improvements

These are not implemented — they are directions for future development.

- Support for `iconSet` and `dataBar` conditional-formatting rules
- Expression-based CF rule evaluation (sandboxed formula interpreter)
- Multi-worksheet legend propagation
- Support for `.xls` and `.ods` formats
- Explanation export (PDF, ARIA-annotated HTML)
- Persistent explanation history across sessions (IndexedDB)
- Internationalization of legend pattern detection
- Wider Gemini Nano model support as Chrome on-device AI matures

---

## License

No LICENSE file is currently present in this repository. A license has not yet been selected. **Do not assume an open-source license applies.**

---

## Screenshots

All screenshots below were captured from the live production application at **https://sheetsense-d27c6.web.app**. See **[docs/screenshots.md](docs/screenshots.md)** for the complete screenshot reference and remaining manual capture checklist.

### 1. Upload Interface
![SheetSense upload interface showing drag-and-drop .xlsx uploader and four sample workbooks](docs/images/ss-01-upload-interface.png)

### 2. Workbook Overview (`status-board.xlsx`)
![Workbook overview for status-board.xlsx showing 3 worksheets, 1,748 populated cells, and classification counts](docs/images/ss-02-workbook-overview.png)

### 3. EXPLICIT Evidence with Legend (`Engineering Tasks!D4:D63`)
![Region detail panel for Engineering Tasks D4:D63 showing EXPLICIT classification and supporting legend H2 Red = Critical](docs/images/ss-04-explicit-evidence.png)

### 4. RULE_DERIVED Conditional Formatting (`financial-heatmap.xlsx`)
![Region detail panel for Quarterly Variance D4:D13 showing RULE_DERIVED cellIs rule and parser notice for unsupported expression in F4:F33](docs/images/ss-05-rule-derived-evidence.png)

### 5. UNKNOWN Formatting (`ambiguous-formatting.xlsx`)
![Region detail panel for Review Sheet C4:C7 showing UNKNOWN classification with no supporting legend or rule found](docs/images/ss-07-unknown-evidence.png)

### 6. Cloud-Assisted Consent Disclosure
![Cloud-Assisted inference mode showing Minimized Evidence Packet Disclosure and explicit consent checkbox before sending](docs/images/ss-09-cloud-consent.png)

### 7. Cloud-Assisted Explanation (`STRUCTURALLY_VALIDATED · in_cloud`)
![Engineering Tasks D4:D63 showing STRUCTURALLY_VALIDATED Cloud-Assisted explanation, source in_cloud, 3.61s, with accessible description of red critical formatting](docs/images/ss-10-cloud-explanation.png)
