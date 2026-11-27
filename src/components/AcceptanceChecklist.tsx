/**
 * src/components/AcceptanceChecklist.tsx
 *
 * SheetSense Technical Acceptance Checklist.
 * Accurately reflects verified runtime evidence (3/5 verified from initial run;
 * items 4 and 5 remain unverified until cloud config and network inspection pass).
 */

export interface CheckItem {
  id: string;
  label: string;
  description: string;
  evidence?: string;
  verified: boolean;
}

interface AcceptanceChecklistProps {
  items: CheckItem[];
  onToggle: (id: string) => void;
}

export function AcceptanceChecklist({ items, onToggle }: AcceptanceChecklistProps) {
  const verified = items.filter((i) => i.verified).length;

  return (
    <section
      aria-labelledby="checklist-heading"
      className="p-6 border border-zinc-700 rounded-lg bg-zinc-900"
    >
      <div className="flex items-center justify-between mb-4">
        <h2 id="checklist-heading" className="text-xl font-semibold text-white">
          SheetSense Technical Acceptance Checklist
        </h2>
        <span
          aria-label={`${verified} of ${items.length} verified`}
          className="text-sm font-mono text-zinc-300"
        >
          {verified}/{items.length} verified
        </span>
      </div>

      <ul className="space-y-3" role="list">
        {items.map((item) => (
          <li key={item.id} className="flex items-start gap-3">
            <button
              onClick={() => onToggle(item.id)}
              aria-pressed={item.verified}
              aria-label={`Mark "${item.label}" as ${item.verified ? "unverified" : "verified"}`}
              className={`mt-0.5 w-6 h-6 rounded flex-shrink-0 border-2 flex items-center justify-center transition-colors ${
                item.verified
                  ? "bg-green-600 border-green-600"
                  : "bg-transparent border-zinc-600 hover:border-zinc-400"
              }`}
            >
              {item.verified && (
                <svg className="w-4 h-4 text-white" fill="none" viewBox="0 0 24 24" stroke="currentColor" aria-hidden="true">
                  <path strokeLinecap="round" strokeLinejoin="round" strokeWidth={3} d="M5 13l4 4L19 7" />
                </svg>
              )}
            </button>
            <div>
              <p className={`text-sm font-medium ${item.verified ? "text-green-400" : "text-zinc-200"}`}>
                {item.label}
              </p>
              <p className="text-xs text-zinc-500 mt-0.5">{item.description}</p>
              {item.evidence && (
                <p className="text-xs font-mono text-zinc-400 mt-0.5">
                  Evidence: {item.evidence}
                </p>
              )}
            </div>
          </li>
        ))}
      </ul>

      {verified === items.length ? (
        <div
          role="alert"
          className="mt-4 p-3 bg-green-950 border border-green-700 rounded text-green-300 text-sm font-medium"
        >
          ✅ All 5 acceptance criteria verified. Ready to proceed to XLSX parser and evidence engine.
        </div>
      ) : (
        <p className="mt-4 text-xs text-zinc-500">
          {verified}/5 verified. Complete Firebase cloud inference and Private-mode Network inspection before starting the XLSX parser.
        </p>
      )}
    </section>
  );
}
