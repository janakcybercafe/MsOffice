import { Check, Copy, Download, FileCode2, FileText } from 'lucide-react';
import { useState } from 'react';
import { RepoFile } from '../utils/officeGenerator';

interface RepoExplorerProps {
  files: RepoFile[];
  activeBaseUrl: string;
  onDownloadTextFile: (filename: string, content: string, mime: string) => void;
  onDownloadBundle: () => void;
}

export function RepoExplorer({
  files,
  activeBaseUrl,
  onDownloadTextFile,
  onDownloadBundle,
}: RepoExplorerProps) {
  const [selectedPath, setSelectedPath] = useState<string>('office.ps1');
  const [copied, setCopied] = useState(false);

  const selectedFile = files.find((f) => f.path === selectedPath) ?? files[0];

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(selectedFile.content);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      // ignore if clipboard blocked
    }
  };

  const handleDownloadSelected = () => {
    const mime =
      selectedFile.language === 'xml'
        ? 'application/xml;charset=utf-8'
        : 'text/plain;charset=utf-8';
    onDownloadTextFile(selectedFile.name, selectedFile.content, mime);
  };

  return (
    <section id="repository" className="border-t border-slate-200 bg-white">
      <div className="mx-auto max-w-6xl px-4 py-14 sm:px-6 lg:px-8">
        <div className="flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between border-b border-slate-200 pb-6">
          <div>
            <h2 className="font-display text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl">
              Recreated Repository
            </h2>
            <p className="mt-1.5 text-sm text-slate-600 max-w-2xl">
              Full <code className="rounded bg-slate-100 px-1.5 py-0.5 text-xs text-slate-800">janakcybercafe/office-setup</code> repository ready to push to GitHub or upload directly to your domain hosting.
            </p>
          </div>

          <div className="flex items-center gap-3">
            <span className="text-xs text-slate-500 tabular-nums">
              main <span aria-hidden="true">·</span> {files.length} files
            </span>
            <button
              type="button"
              onClick={onDownloadBundle}
              className="inline-flex items-center gap-1.5 rounded-lg bg-slate-900 px-4 py-2 text-xs font-semibold text-white hover:bg-slate-800 transition-colors whitespace-nowrap cursor-pointer"
            >
              <Download className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Download ZIP</span>
            </button>
          </div>
        </div>

        <div className="mt-8 grid grid-cols-1 gap-0 rounded-xl border border-slate-200 overflow-hidden lg:grid-cols-[280px_1fr]">
          {/* Left file tree */}
          <nav
            aria-label="Repository files"
            className="border-b border-slate-200 bg-slate-50 lg:border-b-0 lg:border-r"
          >
            <div className="border-b border-slate-200 px-4 py-2.5 text-xs font-semibold text-slate-700">
              janakcybercafe / office-setup
            </div>
            <ul className="divide-y divide-slate-200/70">
              {files.map((file) => {
                const isSelected = file.path === selectedFile.path;
                const Icon =
                  file.language === 'markdown' || file.language === 'text'
                    ? FileText
                    : FileCode2;
                return (
                  <li key={file.path}>
                    <button
                      type="button"
                      onClick={() => setSelectedPath(file.path)}
                      className={`w-full flex items-center gap-2.5 px-4 py-2.5 text-left text-xs cursor-pointer ${
                        isSelected
                          ? 'bg-blue-50 text-blue-900 font-semibold'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <Icon
                        className={`h-3.5 w-3.5 shrink-0 ${
                          isSelected ? 'text-blue-700' : 'text-slate-400'
                        }`}
                        aria-hidden="true"
                      />
                      <span className="truncate font-mono">{file.path}</span>
                    </button>
                  </li>
                );
              })}
            </ul>
          </nav>

          {/* Right code viewer */}
          <div className="flex flex-col min-w-0 bg-slate-950 text-slate-100">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-800 bg-slate-900 px-4 py-3">
              <div className="min-w-0">
                <p className="font-mono text-xs font-semibold text-white truncate">
                  {selectedFile.path}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-400 truncate">
                  {selectedFile.description}
                </p>
              </div>

              <div className="flex items-center gap-2 shrink-0">
                <button
                  type="button"
                  onClick={handleCopy}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-700 px-2.5 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800 transition-colors cursor-pointer"
                >
                  {copied ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-emerald-400" aria-hidden="true" />
                      <span>Copied</span>
                    </>
                  ) : (
                    <>
                      <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                      <span>Copy</span>
                    </>
                  )}
                </button>
                <button
                  type="button"
                  onClick={handleDownloadSelected}
                  className="inline-flex items-center gap-1.5 rounded-md bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-900 hover:bg-slate-200 transition-colors cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Download</span>
                </button>
              </div>
            </div>

            <div className="max-h-[480px] overflow-auto p-4">
              <pre
                data-testid="repo-file-content"
                className="m-0 font-mono text-xs leading-relaxed text-slate-200 whitespace-pre"
              >
                {selectedFile.content}
              </pre>
            </div>

            <div className="border-t border-slate-800 bg-slate-900/70 px-4 py-2.5 text-[11px] font-mono text-slate-400 truncate">
              Raw URL: {activeBaseUrl}/raw/{selectedFile.path}
            </div>
          </div>
        </div>
      </div>
    </section>
  );
}
