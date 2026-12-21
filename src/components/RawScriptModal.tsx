import { Check, Copy, Download, X } from 'lucide-react';
import { useEffect, useState } from 'react';

interface RawScriptModalProps {
  open: boolean;
  onClose: () => void;
  scriptContent: string;
  endpointUrl: string;
  onDownload: () => void;
}

export function RawScriptModal({
  open,
  onClose,
  scriptContent,
  endpointUrl,
  onDownload,
}: RawScriptModalProps) {
  const [copied, setCopied] = useState(false);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(scriptContent);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      // ignore if clipboard blocked
    }
  };

  return (
    <div
      role="dialog"
      aria-modal="true"
      aria-labelledby="raw-script-title"
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-950/70 p-4 backdrop-blur-xs"
      onClick={onClose}
    >
      <div
        className="flex max-h-[85vh] w-full max-w-4xl flex-col overflow-hidden rounded-xl border border-slate-700 bg-slate-950 text-slate-100"
        onClick={(e) => e.stopPropagation()}
      >
        <div className="flex items-center justify-between gap-4 border-b border-slate-800 px-5 py-3.5">
          <div className="min-w-0">
            <h2 id="raw-script-title" className="font-mono text-sm font-semibold text-white">
              office.ps1 — Live Payload Preview
            </h2>
            <p className="mt-0.5 font-mono text-[11px] text-slate-400 truncate">
              GET {endpointUrl}/office.ps1
            </p>
          </div>
          <button
            type="button"
            onClick={onClose}
            aria-label="Close script preview"
            className="rounded-md p-1.5 text-slate-400 hover:bg-slate-800 hover:text-white transition-colors cursor-pointer"
          >
            <X className="h-5 w-5" aria-hidden="true" />
          </button>
        </div>

        <div className="flex-1 overflow-auto p-4 bg-slate-950">
          <pre className="m-0 font-mono text-xs leading-relaxed text-slate-200 whitespace-pre">
            {scriptContent}
          </pre>
        </div>

        <div className="flex items-center justify-end gap-2 border-t border-slate-800 bg-slate-900 px-5 py-3">
          <button
            type="button"
            onClick={handleCopy}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-700 px-3 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800 cursor-pointer"
          >
            {copied ? (
              <>
                <Check className="h-3.5 w-3.5 text-emerald-400" aria-hidden="true" />
                <span>Copied</span>
              </>
            ) : (
              <>
                <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Copy Script</span>
              </>
            )}
          </button>
          <button
            type="button"
            onClick={onDownload}
            className="inline-flex items-center gap-1.5 rounded-md bg-blue-600 px-3.5 py-1.5 text-xs font-semibold text-white hover:bg-blue-700 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Download office.ps1</span>
          </button>
        </div>
      </div>
    </div>
  );
}
