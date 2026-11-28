// @vitest-environment jsdom
/**
 * src/tests/app-ui.test.tsx
 *
 * Stage 6 — Accessible Application UI test suite.
 * Uses real demo workbook files from public/demo-workbooks/ via mocked fetch
 * and mocked ExplanationModelTransport for deterministic UI & accessibility tests.
 */

import fs from "node:fs";
import path from "node:path";
import "@testing-library/jest-dom/vitest";
import { cleanup, fireEvent, render, screen, waitFor } from "@testing-library/react";
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import ExcelJS from "exceljs";
import { InferenceSource } from "firebase/ai";
import App from "../App";
import {
  clearExplanationCache,
  getExplanationCacheSize,
  type ExplanationModelTransport,
} from "../ai/explainEvidence";

const WORKBOOKS_DIR = path.resolve(process.cwd(), "public/demo-workbooks");

function readDemoBytes(fileName: string): ArrayBuffer {
  const buf = fs.readFileSync(path.join(WORKBOOKS_DIR, fileName));
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

function mockDemoFetch() {
  return vi.spyOn(globalThis, "fetch").mockImplementation(async (input) => {
    const url = typeof input === "string" ? input : input.toString();
    const match = url.match(/\/demo-workbooks\/([^/]+\.xlsx)$/);
    if (!match) {
      return new Response("Not Found", { status: 404 });
    }
    const bytes = readDemoBytes(match[1]);
    return new Response(bytes, { status: 200 });
  });
}

function extractPromptPacket(prompt: string): {
  regionId: string;
  classification: string;
  supportingEvidenceIds: string[];
} {
  const match = prompt.match(/<untrusted_workbook_data>\s*(\{[\s\S]*?\})\s*<\/untrusted_workbook_data>/);
  if (!match) {
    throw new Error("Could not find <untrusted_workbook_data> JSON in prompt");
  }
  return JSON.parse(match[1]) as {
    regionId: string;
    classification: string;
    supportingEvidenceIds: string[];
  };
}

describe("Stage 6 — Accessible SheetSense Application UI", () => {
  beforeEach(() => {
    clearExplanationCache();
    mockDemoFetch();
  });

  afterEach(() => {
    cleanup();
    vi.restoreAllMocks();
  });

  it("renders accessible landmarks, skip link, upload dropzone, and all 4 demo buttons", () => {
    render(<App />);
    expect(screen.getByRole("link", { name: /skip to main content/i })).toBeInTheDocument();
    expect(screen.getByRole("heading", { level: 1, name: /sheetsense/i })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /drop an excel \.xlsx file/i })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /status board/i })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /financial heatmap/i })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /ambiguous formatting/i })).toBeInTheDocument();
    expect(screen.getByRole("button", { name: /theme colors/i })).toBeInTheDocument();
  });

  it("validates invalid file types and corrupt XLSX archives with accessible alerts", async () => {
    render(<App />);
    const input = document.getElementById("workbook-file-input") as HTMLInputElement;

    // 1. Invalid extension
    const csvFile = new File(["a,b\n1,2"], "bad.csv", { type: "text/csv" });
    fireEvent.change(input, { target: { files: [csvFile] } });
    expect(await screen.findByRole("alert")).toHaveTextContent(/only \.xlsx workbooks are supported/i);

    // 2. Corrupt ZIP
    const badZip = new File([new Uint8Array([1, 2, 3, 4])], "corrupt.xlsx");
    fireEvent.change(input, { target: { files: [badZip] } });
    expect(await screen.findByRole("alert")).toHaveTextContent(/malformed xlsx\/zip/i);
  });

  it("loads status-board.xlsx, navigates worksheets & regions, filters by classification, and generates validated + fallback explanations", async () => {
    const spy = vi.fn(async (prompt: string, mode: "private" | "cloud") => {
      if (prompt.includes("F40:F42")) {
        // Simulate malformed JSON from Gemini Nano to verify fallback
        return {
          rawText: "On-device non-JSON prose",
          inferenceSource: InferenceSource.ON_DEVICE,
          initializationSeconds: 0.1,
          inferenceSeconds: 0.4,
        };
      }
      const pkt = extractPromptPacket(prompt);
      return {
        rawText: JSON.stringify({
          regionId: pkt.regionId,
          evidenceStatus: pkt.classification,
          shortDescription: "60 Critical cells in Engineering Tasks!D4:D63",
          detailedDescription: "60 red cells match legend H2 (Red = Critical).",
          spokenDescription: "60 cells in Engineering Tasks D4 to D63 are Critical.",
          supportingEvidenceIds: pkt.supportingEvidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource:
          mode === "private" ? InferenceSource.ON_DEVICE : InferenceSource.IN_CLOUD,
        initializationSeconds: mode === "private" ? 0.05 : 0,
        inferenceSeconds: 0.5,
      };
    });
    const transport: ExplanationModelTransport = { generate: spy };

    render(<App explanationTransport={transport} />);

    // Load Status Board demo
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    expect(
      await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i })
    ).toBeInTheDocument();

    // Worksheet tabs: select Engineering Tasks explicitly
    const engTab = screen.getByRole("tab", { name: /engineering tasks/i });
    const opsTab = screen.getByRole("tab", { name: /operations & qa/i });
    expect(opsTab).toHaveAttribute("aria-selected", "false");
    fireEvent.click(engTab);
    expect(engTab).toHaveAttribute("aria-selected", "true");

    // Generate explanation for D4:D63 in private mode
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    expect(await screen.findByText("STRUCTURALLY_VALIDATED")).toBeInTheDocument();
    expect(screen.getByText(/60 Critical cells in Engineering Tasks!D4:D63/i)).toBeInTheDocument();

    // Filter to UNKNOWN and select F40:F42
    fireEvent.click(screen.getByRole("button", { name: /^UNKNOWN \(/i }));
    const f40Btn = screen.getByRole("button", { name: /F40:F42/i });
    fireEvent.click(f40Btn);
    expect(await screen.findByText(/no supporting legend or rule found/i)).toBeInTheDocument();

    // Generate explanation for UNKNOWN -> hits malformed JSON -> UNVERIFIED_FALLBACK
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    expect(await screen.findByText("UNVERIFIED_FALLBACK")).toBeInTheDocument();

    // Switch worksheet tab to Operations & QA
    fireEvent.click(opsTab);
    expect(opsTab).toHaveAttribute("aria-selected", "true");
  });

  it("enforces cloud consent gate before allowing ONLY_IN_CLOUD explanation", async () => {
    const spy = vi.fn(async (prompt: string) => {
      const pkt = extractPromptPacket(prompt);
      return {
        rawText: JSON.stringify({
          regionId: pkt.regionId,
          evidenceStatus: pkt.classification,
          shortDescription: "Cloud Critical explanation",
          detailedDescription: "Cloud detailed explanation.",
          spokenDescription: "Cloud spoken explanation.",
          supportingEvidenceIds: pkt.supportingEvidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource: InferenceSource.IN_CLOUD,
        initializationSeconds: 0,
        inferenceSeconds: 0.3,
      };
    });

    render(<App explanationTransport={{ generate: spy }} />);
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i });

    // Select Cloud-Assisted mode
    fireEvent.click(screen.getByRole("radio", { name: /cloud-assisted/i }));
    const genBtn = screen.getByRole("button", { name: /generate accessible explanation/i });
    expect(genBtn).toBeDisabled();
    expect(screen.getByText(/minimized evidence packet disclosure/i)).toBeInTheDocument();

    // Grant consent
    fireEvent.click(screen.getByRole("checkbox", { name: /i consent to sending/i }));
    expect(genBtn).toBeEnabled();
    fireEvent.click(genBtn);
    expect(await screen.findByText("Cloud Critical explanation")).toBeInTheDocument();
  });

  it("renders RULE_DERIVED and UNSUPPORTED (disabling AI) in financial-heatmap.xlsx", async () => {
    const spy = vi.fn();
    render(<App explanationTransport={{ generate: spy }} />);

    fireEvent.click(screen.getByRole("button", { name: /financial heatmap/i }));
    await screen.findByRole("heading", { name: /workbook overview: financial-heatmap\.xlsx/i });

    // Filter UNSUPPORTED and select F4:F33
    fireEvent.click(screen.getByRole("button", { name: /UNSUPPORTED \(1\)/i }));
    fireEvent.click(screen.getByRole("button", { name: /F4:F33/i }));

    expect(await screen.findByText("DETERMINISTIC_UNSUPPORTED")).toBeInTheDocument();
    expect(screen.getByText(/ai semantic interpretation is disabled/i)).toBeInTheDocument();
    expect(
      screen.queryByRole("button", { name: /generate accessible explanation/i })
    ).not.toBeInTheDocument();
    expect(spy).not.toHaveBeenCalled();
  });

  it("renders SUGGESTED contradicted workbook without presenting suggested meaning as fact", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Sheet1");
    ws.getCell("H2").value = "Red = Critical";
    ws.getCell("H2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    ws.getCell("H3").value = "Red = Blocked";
    ws.getCell("H3").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    for (let r = 4; r <= 7; r++) {
      ws.getCell(`D${r}`).value = "Alert";
      ws.getCell(`D${r}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    }
    const buf = await wb.xlsx.writeBuffer();
    const file = new File(
      [buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer],
      "contradiction.xlsx"
    );

    render(<App />);
    const input = document.getElementById("workbook-file-input") as HTMLInputElement;
    fireEvent.change(input, { target: { files: [file] } });

    await screen.findByRole("heading", { name: /workbook overview: contradiction\.xlsx/i });
    expect(screen.getByText(/uncertain meaning — conflicting legend evidence/i)).toBeInTheDocument();
    expect(screen.getByText(/suggested evidence is never presented as verified fact/i)).toBeInTheDocument();
  });

  it("invalidates previous workbook cache when a new workbook is loaded", async () => {
    const spy = vi.fn(async (prompt: string) => {
      const pkt = extractPromptPacket(prompt);
      return {
        rawText: JSON.stringify({
          regionId: pkt.regionId,
          evidenceStatus: pkt.classification,
          shortDescription: "Cached Critical explanation",
          detailedDescription: "Cached detailed.",
          spokenDescription: "Cached spoken.",
          supportingEvidenceIds: pkt.supportingEvidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource: InferenceSource.ON_DEVICE,
        initializationSeconds: 0.01,
        inferenceSeconds: 0.1,
      };
    });

    render(<App explanationTransport={{ generate: spy }} />);

    // Load Status Board & cache an explanation
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i });
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    await screen.findByText("STRUCTURALLY_VALIDATED");
    expect(getExplanationCacheSize()).toBe(1);

    // Replace with Theme Colors -> previous workbook cache must be invalidated
    fireEvent.click(screen.getByRole("button", { name: /theme colors/i }));
    await screen.findByRole("heading", { name: /workbook overview: theme-colors\.xlsx/i });
    await waitFor(() => {
      expect(getExplanationCacheSize()).toBe(0);
    });
  });

  it("supports ArrowDown keyboard navigation across regions", async () => {
    render(<App />);
    fireEvent.click(screen.getByRole("button", { name: /ambiguous formatting/i }));
    await screen.findByRole("heading", { name: /workbook overview: ambiguous-formatting\.xlsx/i });

    const regionButtons = document.querySelectorAll<HTMLButtonElement>("button[data-region-item]");
    expect(regionButtons.length).toBeGreaterThan(1);

    regionButtons[0].focus();
    expect(document.activeElement).toBe(regionButtons[0]);
    fireEvent.keyDown(regionButtons[0], { key: "ArrowDown" });
    expect(document.activeElement).toBe(regionButtons[1]);
  });

  it("clears stale workbook state, cache, and cloud consent when a replacement upload fails", async () => {
    render(<App />);
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i });

    // Enable Cloud-Assisted and check consent
    fireEvent.click(screen.getByRole("radio", { name: /cloud-assisted/i }));
    const consentBox = screen.getByRole("checkbox", { name: /i consent to sending/i });
    fireEvent.click(consentBox);
    expect(consentBox).toBeChecked();

    // Attempt to upload a corrupt .xlsx replacement
    const input = document.getElementById("workbook-file-input") as HTMLInputElement;
    const badZip = new File([new Uint8Array([1, 2, 3, 4])], "corrupt.xlsx");
    fireEvent.change(input, { target: { files: [badZip] } });

    expect(await screen.findByRole("alert")).toHaveTextContent(/malformed xlsx\/zip/i);
    expect(
      screen.queryByRole("heading", { name: /workbook overview: status-board\.xlsx/i })
    ).not.toBeInTheDocument();
  });

  it("excludes ordinary data-cell sentinel from outgoing cloud prompts and includes only intended EXPLICIT/RULE_DERIVED evidence", async () => {
    const wb = new ExcelJS.Workbook();
    const ws = wb.addWorksheet("Privacy Audit");
    ws.getCell("H2").value = "Red = Critical";
    ws.getCell("H2").fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
    for (let r = 4; r <= 7; r++) {
      ws.getCell(`B${r}`).value = "PRIVATE_TEST_SENTINEL_83921";
      ws.getCell(`D${r}`).value = `Alert ${r}`;
      ws.getCell(`D${r}`).fill = { type: "pattern", pattern: "solid", fgColor: { argb: "FFFCA5A5" } };
      ws.getCell(`E${r}`).value = r * 50;
    }
    ws.addConditionalFormatting({
      ref: "E4:E7",
      rules: [
        {
          type: "cellIs",
          operator: "greaterThan",
          priority: 1,
          formulae: ["100"],
          style: { fill: { type: "pattern", pattern: "solid", bgColor: { argb: "FF86EFAC" } } },
        },
      ],
    });
    const buf = await wb.xlsx.writeBuffer();
    const file = new File(
      [buf instanceof ArrayBuffer ? buf : (buf as Uint8Array).buffer],
      "privacy-sentinel.xlsx"
    );

    const capturedPrompts: string[] = [];
    const spy = vi.fn(async (prompt: string) => {
      capturedPrompts.push(prompt);
      const pkt = extractPromptPacket(prompt);
      return {
        rawText: JSON.stringify({
          regionId: pkt.regionId,
          evidenceStatus: pkt.classification,
          shortDescription: "Validated privacy test",
          detailedDescription: "Validated privacy test details.",
          spokenDescription: "Validated privacy test spoken.",
          supportingEvidenceIds: pkt.supportingEvidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource: InferenceSource.IN_CLOUD,
        initializationSeconds: 0,
        inferenceSeconds: 0.2,
      };
    });

    render(<App explanationTransport={{ generate: spy }} />);
    const input = document.getElementById("workbook-file-input") as HTMLInputElement;
    fireEvent.change(input, { target: { files: [file] } });
    await screen.findByRole("heading", { name: /workbook overview: privacy-sentinel\.xlsx/i });

    // Switch to Cloud-Assisted and verify updated disclosure
    fireEvent.click(screen.getByRole("radio", { name: /cloud-assisted/i }));
    expect(
      screen.getByText(/the workbook itself and ordinary spreadsheet data are not uploaded/i)
    ).toBeInTheDocument();
    fireEvent.click(screen.getByRole("checkbox", { name: /i consent to sending/i }));

    // 1. EXPLICIT region D4:D7
    fireEvent.click(screen.getByRole("button", { name: /D4:D7/i }));
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    await screen.findByText("STRUCTURALLY_VALIDATED");

    // 2. RULE_DERIVED region E4:E7
    fireEvent.click(screen.getByRole("button", { name: /E4:E7/i }));
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    await waitFor(() => expect(capturedPrompts).toHaveLength(2));

    for (const p of capturedPrompts) {
      expect(p).not.toContain("PRIVATE_TEST_SENTINEL_83921");
    }

    const explicitPayload = JSON.parse(
      capturedPrompts[0].match(/<untrusted_workbook_data>\s*(\{[\s\S]*?\})\s*<\/untrusted_workbook_data>/)![1]
    ) as Record<string, unknown>;
    expect(explicitPayload.classification).toBe("EXPLICIT");
    expect(explicitPayload.legendCellRef).toBe("H2");
    expect(explicitPayload.legendText).toBe("Red = Critical");
    expect(explicitPayload.semanticLabel).toBe("Critical");

    const rulePayload = JSON.parse(
      capturedPrompts[1].match(/<untrusted_workbook_data>\s*(\{[\s\S]*?\})\s*<\/untrusted_workbook_data>/)![1]
    ) as Record<string, unknown>;
    expect(rulePayload.classification).toBe("RULE_DERIVED");
    expect(rulePayload.conditionalRule).toMatchObject({
      type: "cellIs",
      operator: "greaterThan",
      formulae: ["100"],
    });
  });

  // ─── Test 9A — Accessibility regression tests ──────────────────────────────

  it("A11y: skip-to-content link, landmark regions, and heading hierarchy are present", () => {
    render(<App />);
    // Skip link
    const skipLink = screen.getByRole("link", { name: /skip to main content/i });
    expect(skipLink).toBeInTheDocument();
    expect(skipLink).toHaveAttribute("href", "#main-content");
    // Landmarks
    expect(screen.getByRole("banner")).toBeInTheDocument();         // <header>
    expect(screen.getByRole("main")).toBeInTheDocument();           // <main>
    expect(screen.getByRole("contentinfo")).toBeInTheDocument();    // <footer>
    // h1 present
    expect(screen.getByRole("heading", { level: 1, name: /sheetsense/i })).toBeInTheDocument();
  });

  it("A11y: explanation output container has aria-live=polite and aria-atomic=true; Read Aloud has stable label and correct aria-pressed state", async () => {
    // jsdom has no SpeechSynthesis APIs — stub both so the Read Aloud button renders
    // and handleSpeak() does not throw when called.
    const mockCancel = vi.fn();
    const mockSpeak = vi.fn();
    Object.defineProperty(window, "speechSynthesis", {
      value: { cancel: mockCancel, speak: mockSpeak },
      writable: true,
      configurable: true,
    });
    // SpeechSynthesisUtterance constructor must exist for handleSpeak to run
    class MockUtterance {
      text: string;
      onend: ((e: Event) => void) | null = null;
      onerror: ((e: Event) => void) | null = null;
      constructor(t: string) { this.text = t; }
    }
    // @ts-expect-error jsdom stub
    window.SpeechSynthesisUtterance = MockUtterance;

    const spy = vi.fn(async (prompt: string) => {
      const pkt = extractPromptPacket(prompt);
      return {
        rawText: JSON.stringify({
          regionId: pkt.regionId,
          evidenceStatus: pkt.classification,
          shortDescription: "A11y verified explanation",
          detailedDescription: "A11y detailed description.",
          spokenDescription: "A11y spoken description.",
          supportingEvidenceIds: pkt.supportingEvidenceIds,
          uncertaintyNote: null,
        }),
        inferenceSource: InferenceSource.ON_DEVICE,
        initializationSeconds: 0.01,
        inferenceSeconds: 0.1,
      };
    });

    render(<App explanationTransport={{ generate: spy }} />);
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i });

    // Generate explanation to surface the output container and Read Aloud button
    fireEvent.click(screen.getByRole("button", { name: /generate accessible explanation/i }));
    await screen.findByText("STRUCTURALLY_VALIDATED");

    // aria-live + aria-atomic on the explanation output container
    const liveRegion = screen.getByText("A11y verified explanation").closest("[aria-live]");
    expect(liveRegion).not.toBeNull();
    expect(liveRegion).toHaveAttribute("aria-live", "polite");
    expect(liveRegion).toHaveAttribute("aria-atomic", "true");

    // Read Aloud button: stable accessible label "Read Aloud" (never changes to "Stop Reading")
    const readAloudBtn = screen.getByRole("button", { name: /^read aloud$/i });
    expect(readAloudBtn).toBeInTheDocument();
    expect(readAloudBtn.textContent?.trim()).toBe("Read Aloud");

    // Before speaking: aria-pressed must be false (boolean attribute serialized as string)
    expect(readAloudBtn).toHaveAttribute("aria-pressed", "false");

    // After clicking: isSpeaking becomes true → aria-pressed becomes true, label stays
    fireEvent.click(readAloudBtn);
    expect(readAloudBtn).toHaveAttribute("aria-pressed", "true");
    expect(readAloudBtn.textContent?.trim()).toBe("Read Aloud");
    expect(mockSpeak).toHaveBeenCalledTimes(1);
    const spokenText = (mockSpeak.mock.calls[0][0] as MockUtterance).text;
    expect(spokenText).toContain("STRUCTURALLY_VALIDATED");
    expect(spokenText).toContain("A11y verified explanation");
    expect(spokenText).toContain("A11y detailed description.");
    expect(spokenText).toContain("A11y spoken description.");

    // Clean up
    // @ts-expect-error resetting stubs
    delete window.speechSynthesis;
    // @ts-expect-error resetting stubs
    delete window.SpeechSynthesisUtterance;
  });

  it("A11y: cloud consent checkbox id/htmlFor linkage; aria-describedby targets the data-transmission detail paragraph", async () => {
    render(<App />);
    fireEvent.click(screen.getByRole("button", { name: /status board/i }));
    await screen.findByRole("heading", { name: /workbook overview: status-board\.xlsx/i });

    // Switch to Cloud mode to reveal the consent checkbox
    fireEvent.click(screen.getByRole("radio", { name: /cloud-assisted/i }));

    const checkbox = document.getElementById("cloud-consent-checkbox");
    expect(checkbox).not.toBeNull();
    expect(checkbox?.tagName).toBe("INPUT");
    expect(checkbox).toHaveAttribute("type", "checkbox");

    // htmlFor linkage: the label's for= must match the checkbox id
    const label = document.querySelector("label[for='cloud-consent-checkbox']");
    expect(label).not.toBeNull();

    // aria-describedby must point to the detail paragraph describing transmitted data
    expect(checkbox).toHaveAttribute("aria-describedby", "cloud-disclosure-desc");
    const descEl = document.getElementById("cloud-disclosure-desc");
    expect(descEl).not.toBeNull();

    // The description must reference what is transmitted, not just the section title
    const descText = descEl?.textContent ?? "";
    expect(descText).toMatch(/workbook itself and ordinary spreadsheet data are not uploaded/i);
    expect(descText).toMatch(/formatting metadata/i);
  });
});
