/**
 * src/components/WorkbookUpload.tsx
 *
 * Stage 6 — Accessible XLSX upload, drag-and-drop, and demo-workbook loader.
 * Delegates all file validation and parsing to loadWorkbookFromFile / loadWorkbookFromArrayBuffer.
 */

import { useRef, useState, type DragEvent, type KeyboardEvent } from "react";

export interface DemoWorkbookOption {
  fileName: string;
  label: string;
  description: string;
}

export const DEMO_WORKBOOKS: DemoWorkbookOption[] = [
  {
    fileName: "status-board.xlsx",
    label: "Status Board",
    description: "Multi-sheet task tracker with explicit legends & isolated unlegended cells",
  },
  {
    fileName: "financial-heatmap.xlsx",
    label: "Financial Heatmap",
    description: "Conditional cellIs, 3-color scale, and an unsupported expression rule",
  },
  {
    fileName: "ambiguous-formatting.xlsx",
    label: "Ambiguous Formatting",
    description: "Styled regions with no legends — must remain UNKNOWN",
  },
  {
    fileName: "theme-colors.xlsx",
    label: "Theme Colors",
    description: "OOXML theme indices and luminance tints with title emphasis",
  },
];

export interface WorkbookUploadProps {
  isLoading: boolean;
  loadingLabel: string;
  error: string | null;
  onSelectFile: (file: File) => void;
  onSelectDemo: (fileName: string) => void;
}

export function WorkbookUpload({
  isLoading,
  loadingLabel,
  error,
  onSelectFile,
  onSelectDemo,
}: WorkbookUploadProps) {
  const inputRef = useRef<HTMLInputElement>(null);
  const [isDragOver, setIsDragOver] = useState(false);

  function handleFileChange(files: FileList | null) {
    if (!files || files.length === 0) return;
    onSelectFile(files[0]);
    if (inputRef.current) {
      inputRef.current.value = "";
    }
  }

  function handleDrop(e: DragEvent<HTMLDivElement>) {
    e.preventDefault();
    e.stopPropagation();
    setIsDragOver(false);
    if (isLoading) return;
    handleFileChange(e.dataTransfer.files);
  }

  function handleDropzoneKeyDown(e: KeyboardEvent<HTMLDivElement>) {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      if (!isLoading) inputRef.current?.click();
    }
  }

  return (
    <section
      aria-labelledby="upload-heading"
      className="rounded-xl border border-zinc-800 bg-zinc-900/70 p-6 space-y-5"
    >
      <div className="space-y-1">
        <h2 id="upload-heading" className="text-lg font-semibold text-zinc-100">
          Upload an Excel Workbook
        </h2>
        <p className="text-sm text-zinc-400">
          Select a local <code>.xlsx</code> file (up to 25 MB) or load one of the four test workbooks.
          Your workbook is parsed locally in your browser.
        </p>
      </div>

      {/* Drag & drop + File input */}
      <div
        role="button"
        tabIndex={0}
        aria-label="Drop an Excel .xlsx file here or press Enter to choose a file"
        aria-busy={isLoading}
        onKeyDown={handleDropzoneKeyDown}
        onClick={() => !isLoading && inputRef.current?.click()}
        onDragOver={(e) => {
          e.preventDefault();
          if (!isLoading) setIsDragOver(true);
        }}
        onDragLeave={() => setIsDragOver(false)}
        onDrop={handleDrop}
        className={`rounded-lg border-2 border-dashed p-6 text-center transition-colors cursor-pointer focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400 ${
          isDragOver
            ? "border-sky-400 bg-sky-950/30"
            : "border-zinc-700 bg-zinc-950/60 hover:border-zinc-500"
        }`}
      >
        <input
          ref={inputRef}
          id="workbook-file-input"
          type="file"
          accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
          disabled={isLoading}
          onChange={(e) => handleFileChange(e.target.files)}
          className="sr-only"
        />
        <p className="text-sm font-medium text-zinc-200">
          {isLoading
            ? loadingLabel || "Parsing workbook..."
            : "Drag and drop an .xlsx workbook here, or click to browse"}
        </p>
        <p className="mt-1 text-xs text-zinc-400">
          Only <code>.xlsx</code> files are supported (max 25 MB, 150,000 populated cells).
        </p>
      </div>

      {error && (
        <div
          role="alert"
          className="rounded-lg border border-red-800 bg-red-950/60 p-3 text-sm text-red-200"
        >
          <strong className="font-semibold">Workbook Error: </strong>
          {error}
        </div>
      )}

      {/* Demo Workbooks */}
      <div className="space-y-2">
        <h3 className="text-sm font-medium text-zinc-300">
          Or load a sample workbook
        </h3>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-2.5">
          {DEMO_WORKBOOKS.map((demo) => (
            <button
              key={demo.fileName}
              type="button"
              disabled={isLoading}
              onClick={() => onSelectDemo(demo.fileName)}
              className="text-left rounded-lg border border-zinc-800 bg-zinc-950/80 p-3 hover:border-sky-500/70 hover:bg-zinc-900 disabled:opacity-50 focus:outline-none focus-visible:ring-2 focus-visible:ring-sky-400"
            >
              <div className="flex items-center justify-between gap-2">
                <span className="text-sm font-semibold text-zinc-100">
                  {demo.label}
                </span>
                <span className="text-xs font-mono text-sky-400">
                  {demo.fileName}
                </span>
              </div>
              <p className="mt-1 text-xs text-zinc-400">{demo.description}</p>
            </button>
          ))}
        </div>
      </div>
    </section>
  );
}
