# SheetSense — Three-Minute Demo Script

**Target audience:** Hackathon judges, developers, accessibility researchers
**Application:** https://sheetsense-d27c6.web.app
**Total runtime:** ~3 minutes

---

## Preparation

Before starting the demo:

1. Open **https://sheetsense-d27c6.web.app** in Chrome (required for Private on-device mode; Cloud-Assisted works in any modern browser)
2. Have `status-board.xlsx` and `financial-heatmap.xlsx` ready (they are available directly from the application's demo workbook buttons, or from `public/demo-workbooks/` in the repository)
3. Open Chrome DevTools Network tab (F12 → Network) — filter to **Fetch/XHR** — to show cloud request evidence
4. Clear the Network log before demonstrating Cloud-Assisted mode

---

## 0:00–0:25 — The Problem

**Narration:**
> "Spreadsheets are one of the most widely used data tools in the world. But they communicate critical information — status, risk, priority — through colour, bold text and conditional formatting. Screen-reader users receive the text. The visual meaning is invisible to them. SheetSense addresses that gap: it reads the formatting, finds the evidence in the workbook itself, and explains what the colours mean — without making things up."

**On screen:** Show the SheetSense homepage with the upload panel visible. No interaction required yet.

---

## 0:25–0:55 — Upload and Workbook Analysis

**Action:** Click the demo workbook button for `status-board.xlsx`, or drag the file into the upload area.

**Narration:**
> "We load a real engineering task tracker — Status Board. SheetSense parses the styles and formatting entirely in your browser. The workbook is never uploaded anywhere."

**Wait for:** The workbook overview to appear, showing the list of worksheets and a summary of detected visual regions.

**Action:** Click on the **Engineering Tasks** worksheet tab.

**Narration:**
> "We can see the worksheet has been analysed. SheetSense found several distinct visual regions — groups of cells sharing the same fill colour and formatting. Notice the region navigator on the left. Each region shows its detected evidence classification."

**On screen:** The region navigator lists regions: D4:D63 (EXPLICIT — Critical), D64:D143 (EXPLICIT — Pending), D144:D223 (EXPLICIT — Completed), and others.

---

## 0:55–1:25 — Explicit Evidence

**Action:** Click on region **D4:D63** in the region navigator.

**On screen:** The detail panel shows:
- Region: `Engineering Tasks — D4:D63`
- Cell count: 60 cells
- Classification: `EXPLICIT`
- Fill: red (`#FCA5A5`)
- Deterministic evidence: Verified legend meaning — **Critical**
- Supporting legend cell: `H2` — text: `"Engineering Tasks!H2 → 'Red = Critical'"`
- Detection method: `text_pattern`
- Evidence ID: `ev_region_006`

**Narration:**
> "Region D4:D63 is classified EXPLICIT. SheetSense found the legend cell H2, which says 'Red = Critical'. That text pattern — a colour word, an equals sign, a semantic label — is exactly what SheetSense searches for. The meaning is not guessed; it is extracted from the workbook's own legend. Every explanation references the evidence that supports it."

---

## 1:25–1:55 — Unknown Evidence

**Action:** Scroll the region navigator to find an **UNKNOWN** region. In `status-board.xlsx` on the Engineering Tasks worksheet, the region `F40:F42` (isolated orange fill) is classified UNKNOWN.

**Action:** Click on region `F40:F42`.

**On screen:** The detail panel shows:
- Classification: `UNKNOWN`
- Fill: orange (`#FED7AA`)
- Deterministic evidence: "No matching legend or conditional-formatting rule was found for this region."

**Action:** Click **Generate Accessible Explanation** in Private mode.

**Wait for:** The explanation to appear.

**Narration:**
> "This region has an orange fill — but the workbook provides no legend that explains what it means. SheetSense does not guess. It describes the formatting honestly: cells have an orange fill, but the workbook provides no evidence of what that colour signals. This is the core design principle: when evidence is missing, SheetSense says so."

**On screen:** The explanation describes the fill colour, cell count, and includes an explicit uncertainty note. Source shows `on_device`.

---

## 1:55–2:20 — Conditional Formatting and Unsupported Cases

**Action:** Load `financial-heatmap.xlsx`. Navigate to a RULE_DERIVED region — for example, `Quarterly Variance!D4:D13`.

**On screen:** Classification shows `RULE_DERIVED`. Deterministic evidence shows the conditional-formatting rule: `cellIs lessThan 0` → Over Budget.

**Narration:**
> "Financial Heatmap uses conditional formatting — a cellIs rule that marks cells red when the variance is negative. SheetSense identifies this as RULE_DERIVED: the meaning comes from the rule itself, not a legend."

**Action:** Navigate to range `Quarterly Variance!F4:F33`.

**On screen:** Classification shows `UNSUPPORTED`. The deterministic evidence shows: `expression-based conditional formatting — AND($D4<0,$E4<-0.15)`. No "Generate Accessible Explanation" button is visible.

**Narration:**
> "Column F uses a formula-based conditional-formatting rule — an expression this workbook's parser detects but cannot semantically evaluate. SheetSense classifies it UNSUPPORTED, describes what it found, and does not invoke AI. The boundary between what is known and what is not is always explicit."

---

## 2:20–2:45 — Hybrid AI and Privacy

**Action:** Return to `status-board.xlsx`, Engineering Tasks worksheet, region D4:D63 (EXPLICIT — Critical).

**Action:** Select **Private (On-Device)** mode and click **Generate Accessible Explanation**.

**Narration:**
> "Private mode uses Gemini Nano, Chrome's on-device AI. No Gemini Cloud model-generation request is made — Firebase App Check configuration traffic may still occur, but the model call itself stays on the device."

**On screen (Network tab):** No new Fetch/XHR requests appear for the model call. The explanation appears with source `on_device` and status `STRUCTURALLY_VALIDATED`.

**Action:** Switch to **Cloud-Assisted** mode. The consent disclosure panel appears.

**Narration:**
> "Cloud-Assisted mode requires explicit consent. The disclosure tells you exactly what will be sent — only formatting metadata for the selected region: its classification, fill colour, font colour, bold flag, the supporting legend text if present, and relevant conditional-formatting rule details. Not the spreadsheet cell content."

**Action:** Tick the consent checkbox and click **Generate Accessible Explanation**.

**On screen (Network tab):** A single Fetch/XHR request appears to the Firebase AI Logic endpoint. The explanation appears with source `in_cloud` and status `STRUCTURALLY_VALIDATED`.

**Narration:**
> "The explanation comes back structurally validated — SheetSense verified that the response references only evidence IDs that actually exist in the workbook report, and that the classification matches what was detected deterministically. This structural validation does not prove every sentence is semantically perfect, but it confirms the response is grounded in the workbook's own evidence records."

---

## 2:45–3:00 — Conclusion

**On screen:** The explanation panel showing `STRUCTURALLY_VALIDATED`, the evidence record, and the Read Aloud button.

**Narration:**
> "SheetSense makes spreadsheet visual meaning accessible — without hallucinating answers when the workbook doesn't provide them. Every explanation is grounded in workbook evidence. The five evidence classifications — EXPLICIT, RULE_DERIVED, SUGGESTED, UNKNOWN, UNSUPPORTED — tell you exactly how much confidence you can place in each result. Private inference for maximum privacy; cloud inference for speed; a deterministic fallback always available. SheetSense: evidence-grounded visual spreadsheet navigation."

**Action (optional):** Click **Read Aloud** to demonstrate screen-reader-compatible spoken output.

---

## Key Demo Facts (for Q&A)

| Fact | Value |
|---|---|
| Cloud model | `gemini-3.5-flash-lite` via Firebase AI Logic |
| Cloud first-request latency | ~5.5s measured in Chrome |
| Cloud warm latency | ~2.3s |
| Private (Gemini Nano) first request | ~9.9s (includes model init) |
| Private warm request | ~7.4s |
| Cache hits | Instant — no model call |
| Automated tests | 60/60 passing |
| UNSUPPORTED regions invoke AI? | Never |
| Workbook uploaded to server? | Never |
| App Check | reCAPTCHA Enterprise (production) |

---

## If Something Goes Wrong

| Issue | Recovery |
|---|---|
| Private mode fails / unavailable | Chrome on-device AI may not be enabled on this device. Switch to Cloud-Assisted mode. |
| Cloud mode returns error | Check DevTools console for App Check 403. Verify reCAPTCHA domain is configured. |
| Explanation takes >15s | Gemini Nano model initialisation on first use. Progress indicator should be visible. |
| Workbook parses but shows no regions | Check the worksheet selector — regions are shown per worksheet. |
