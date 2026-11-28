# SheetSense — Screenshots Reference

This document provides captions, filenames and alt text for all recommended screenshots from the production application at **https://sheetsense-d27c6.web.app**.

---

> [!NOTE]
> **Screenshot status: All 7 core screenshots captured.** Optional screenshots (`ss-03`, `ss-06`, `ss-08`, `ss-11`) are not required for the submission.

---

## Screenshot Status Summary

| ID | Filename | Status |
|---|---|---|
| SS-01 | `docs/images/ss-01-upload-interface.png` | ✅ Captured |
| SS-02 | `docs/images/ss-02-workbook-overview.png` | ✅ Captured |
| SS-03 | `docs/images/ss-03-region-navigator.png` | ⏳ Pending (optional) |
| SS-04 | `docs/images/ss-04-explicit-evidence.png` | ✅ Captured |
| SS-05 | `docs/images/ss-05-rule-derived-evidence.png` | ✅ Captured |
| SS-06 | `docs/images/ss-06-suggested-evidence.png` | ⏳ Pending (optional / custom workbook) |
| SS-07 | `docs/images/ss-07-unknown-evidence.png` | ✅ Captured |
| SS-08 | `docs/images/ss-08-unsupported-deterministic.png` | ⏳ Pending (optional) |
| SS-09 | `docs/images/ss-09-cloud-consent.png` | ✅ Captured |
| SS-10 | `docs/images/ss-10-cloud-explanation.png` | ✅ Captured |
| SS-11 | `docs/images/ss-11-private-explanation.png` | ⏳ Pending (optional) |

---

## Screenshot Checklist

Capture all screenshots from **https://sheetsense-d27c6.web.app** in Chrome, at 1280×800 or higher resolution, with DevTools closed unless noted.

---

### SS-01 — Main Upload Interface

**Filename:** `docs/images/ss-01-upload-interface.png`
**Caption:** SheetSense welcome screen showing the file upload area and demo workbook selector.
**Alt text:** SheetSense application showing a drag-and-drop upload panel with a "Choose .xlsx file" button and four demo workbook buttons below it.

**How to capture:**
1. Open https://sheetsense-d27c6.web.app in Chrome.
2. Do not upload any workbook yet.
3. Screenshot the full page.

---

### SS-02 — Workbook Overview

**Filename:** `docs/images/ss-02-workbook-overview.png`
**Caption:** Workbook overview after loading `status-board.xlsx`, showing worksheet tabs and regional classification summary.
**Alt text:** SheetSense workbook overview panel listing three worksheets — Overview, Engineering Tasks, and Operations & QA — with a count of detected visual regions per worksheet.

**How to capture:**
1. Load `status-board.xlsx` (click the demo button).
2. Screenshot the overview panel before selecting any region.

---

### SS-03 — Region Navigator

**Filename:** `docs/images/ss-03-region-navigator.png`
**Caption:** Region navigator for Engineering Tasks worksheet, listing regions with their evidence classification badges.
**Alt text:** Left panel showing a list of visual regions: D4:D63 (EXPLICIT), D64:D143 (EXPLICIT), D144:D223 (EXPLICIT), and others, each with a coloured classification badge.

**How to capture:**
1. With `status-board.xlsx` loaded, click the **Engineering Tasks** worksheet.
2. Screenshot the region navigator panel.

---

### SS-04 — EXPLICIT Evidence with Legend

**Filename:** `docs/images/ss-04-explicit-evidence.png`
**Caption:** Detail panel for region D4:D63 showing EXPLICIT classification backed by legend cell H2 — "Red = Critical".
**Alt text:** Region detail panel showing: classification EXPLICIT, range D4:D63, fill colour red (#FCA5A5), deterministic evidence section with "Verified legend meaning: Critical" and "Supporting legend cell: H2 — Engineering Tasks!H2 → Red = Critical".

**How to capture:**
1. With `status-board.xlsx` loaded on Engineering Tasks worksheet, click region **D4:D63**.
2. Screenshot the full detail panel showing the deterministic evidence block.

---

### SS-05 — RULE_DERIVED Evidence

**Filename:** `docs/images/ss-05-rule-derived-evidence.png`
**Caption:** Detail panel for a RULE_DERIVED region from `financial-heatmap.xlsx` showing the colorScale conditional-formatting rule.
**Alt text:** Region detail panel showing classification RULE_DERIVED, with the detection method "cf_colorScale" and the rule description: colorScale rule — low values map to red, high values to green.

**How to capture:**
1. Load `financial-heatmap.xlsx`.
2. Navigate to a RULE_DERIVED region.
3. Screenshot the detail panel.

---

### SS-06 — SUGGESTED Conflicting Evidence (Optional / Custom Workbook)

**Filename:** `docs/images/ss-06-suggested-evidence.png`
**Caption:** Detail panel showing a SUGGESTED classification where the same fill hex is claimed by two contradicting legend entries.
**Alt text:** Region detail panel showing classification SUGGESTED with an uncertainty note explaining that the fill colour matches more than one contradicting legend label.

**How to capture:**
> **Note:** None of the four packaged demo workbooks (`status-board.xlsx`, `financial-heatmap.xlsx`, `ambiguous-formatting.xlsx`, `theme-colors.xlsx`) demonstrate `SUGGESTED`. `SUGGESTED` is verified in the automated test suite using a synthetic contradiction fixture (`contradiction.xlsx` in `src/tests/evidence.test.ts`).
1. To capture this screenshot in the UI, upload a custom `.xlsx` workbook containing two contradicting legend entries for the same fill hex (e.g. `"Red = Critical"` and `"Red = Blocked"`).
2. Navigate to the `SUGGESTED` region and screenshot the detail panel showing the contradiction detail.

---

### SS-07 — UNKNOWN Evidence

**Filename:** `docs/images/ss-07-unknown-evidence.png`
**Caption:** Detail panel showing an UNKNOWN region where formatting exists but no workbook legend provides a semantic meaning.
**Alt text:** Region detail panel showing classification UNKNOWN, with the note: "No matching legend or conditional-formatting rule was found for this region. The formatting is preserved but its meaning is not known from workbook evidence."

**How to capture:**
1. Load `ambiguous-formatting.xlsx` or `status-board.xlsx`.
2. Navigate to an UNKNOWN region.
3. Screenshot the detail panel.

---

### SS-08 — UNSUPPORTED Deterministic Output

**Filename:** `docs/images/ss-08-unsupported-deterministic.png`
**Caption:** Detail panel for an UNSUPPORTED expression-based conditional-formatting region (`Quarterly Variance!F4:F33`) showing deterministic output — no AI explanation button is present.
**Alt text:** Region detail panel for Quarterly Variance!F4:F33 showing classification UNSUPPORTED, with a deterministic description of the unsupported expression-based conditional-formatting rule and no "Generate Accessible Explanation" button.

**How to capture:**
1. Load `financial-heatmap.xlsx`.
2. Navigate to **Quarterly Variance!F4:F33** (classification: `UNSUPPORTED`, expression-based rule `AND($D4<0,$E4<-0.15)`).
3. Screenshot the detail panel — confirm the AI explanation button is absent.

---

### SS-09 — Cloud Consent Disclosure

**Filename:** `docs/images/ss-09-cloud-consent.png`
**Caption:** Cloud-Assisted mode consent disclosure panel showing what data will be sent before the user agrees.
**Alt text:** Consent panel reading: "Minimized Evidence Packet Disclosure. The workbook itself and ordinary spreadsheet data are not uploaded. The minimized request may contain formatting metadata for the selected region, its evidence classification, relevant supporting legend text, or conditional-formatting rule details. I consent to sending this minimized evidence packet to Gemini Cloud." A checkbox and Generate button are visible.

**How to capture:**
1. Navigate to an AI-eligible region (e.g. D4:D63 on Engineering Tasks).
2. Select **Cloud-Assisted** mode.
3. Screenshot the consent disclosure panel **before** ticking the checkbox.

---

### SS-10 — STRUCTURALLY_VALIDATED Cloud Explanation

**Filename:** `docs/images/ss-10-cloud-explanation.png`
**Caption:** Completed Cloud-Assisted explanation showing STRUCTURALLY_VALIDATED status, source: in_cloud, and the AI-generated accessible description.
**Alt text:** Explanation panel showing "STRUCTURALLY_VALIDATED", source "in_cloud", latency approximately 5.5 seconds, followed by a paragraph describing the engineering tasks region with critical red formatting, citing the legend evidence.

**How to capture:**
1. With Cloud-Assisted selected and consent ticked, click **Generate Accessible Explanation** for region D4:D63.
2. Wait for the explanation to fully appear.
3. Screenshot the explanation panel showing `STRUCTURALLY_VALIDATED` and `Source: in_cloud`.

---

### SS-11 — Private On-Device Explanation

**Filename:** `docs/images/ss-11-private-explanation.png`
**Caption:** Private (on-device) explanation showing STRUCTURALLY_VALIDATED status, source: on_device, with no Gemini Cloud model-generation request.
**Alt text:** Explanation panel showing "STRUCTURALLY_VALIDATED", source "on_device", latency approximately 9.9 seconds for the first request in a fresh session. Chrome DevTools Network tab visible alongside, showing no Gemini Cloud model-generation requests were made (Firebase App Check configuration traffic may still appear).

**How to capture:**
1. Open Chrome DevTools Network tab (F12 → Network → Fetch/XHR filter).
2. Clear the network log.
3. Select **Private (On-Device)** mode and click **Generate Accessible Explanation** for D4:D63.
4. After the explanation appears, screenshot both the explanation panel and the Network tab showing no Gemini Cloud model-generation requests.

---

## After Capturing Optional Screenshots

All 7 core screenshots are captured and embedded in `README.md`. Optional screenshots (`ss-03`, `ss-06`, `ss-08`, `ss-11`) may be added in future updates.

1. Save any optional screenshots to `docs/images/` using the exact filenames listed above.
2. Add the corresponding Markdown image link in `README.md` under `## Screenshots`.
3. Update the status table above and commit the images together with the documentation.

---

## Screenshot Guidelines

- Use Chrome at 1280×800 or higher resolution.
- Do not include browser address bar contents that expose account credentials or tokens.
- Do not include the Chrome profile picture or account email in any screenshot.
- Do not include DevTools console output showing API keys or debug tokens.
- Crop to the application window where the full browser chrome is not relevant.
- Use PNG format for all screenshots.
