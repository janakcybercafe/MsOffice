import { Check, Copy, Download, FileCode2, FileImage, FileText, GitFork } from 'lucide-react';
import { useEffect, useMemo, useState } from 'react';
import {
  DEFAULT_FORK_CONFIG,
  ForkConfig,
  findRemainingUpstreamLinks,
  rewriteForkText,
  sanitizeForkConfig,
} from '../utils/forkRewriter';

type ForkFileKey =
  | 'office.ps1'
  | 'download.ps1'
  | 'README.md'
  | 'files/configuration.xml'
  | 'files/README.md'
  | 'files/images.png'
  | 'files/install_office.png';

interface ForkFileMeta {
  path: ForkFileKey;
  label: string;
  kind: 'script' | 'xml' | 'doc' | 'image';
  description: string;
}

const FORK_FILE_LIST: ForkFileMeta[] = [
  {
    path: 'office.ps1',
    label: 'office.ps1',
    kind: 'script',
    description: 'Exact WPF GUI installer script from installoffice/setup with all links rewritten.',
  },
  {
    path: 'download.ps1',
    label: 'download.ps1',
    kind: 'script',
    description: 'Exact WPF GUI offline downloader script from installoffice/setup with all links rewritten.',
  },
  {
    path: 'README.md',
    label: 'README.md',
    kind: 'doc',
    description: 'Repository README updated with your custom domain and GitHub screenshot URL.',
  },
  {
    path: 'files/configuration.xml',
    label: 'files/configuration.xml',
    kind: 'xml',
    description: 'Exact uninstall configuration XML used by office.ps1.',
  },
  {
    path: 'files/images.png',
    label: 'files/images.png',
    kind: 'image',
    description: 'Window icon loaded by office.ps1 and download.ps1.',
  },
  {
    path: 'files/install_office.png',
    label: 'files/install_office.png',
    kind: 'image',
    description: 'Preview screenshot embedded in README.md.',
  },
  {
    path: 'files/README.md',
    label: 'files/README.md',
    kind: 'doc',
    description: 'Notes for adding verified setup.exe and optional media binaries.',
  },
];

interface UpstreamState {
  office: string;
  download: string;
  readme: string;
  configXml: string;
  filesReadme: string;
}

interface ForkManagerProps {
  onNotify: (msg: string) => void;
}

export function ForkManager({ onNotify }: ForkManagerProps) {
  const [forkInput, setForkInput] = useState<ForkConfig>(DEFAULT_FORK_CONFIG);
  const [selectedPath, setSelectedPath] = useState<ForkFileKey>('office.ps1');
  const [upstream, setUpstream] = useState<UpstreamState | null>(null);
  const [loadError, setLoadError] = useState<string | null>(null);
  const [copied, setCopied] = useState(false);

  const safeCfg = useMemo(() => sanitizeForkConfig(forkInput), [forkInput]);

  useEffect(() => {
    let active = true;
    async function loadUpstream() {
      try {
        const [officeRes, downloadRes, readmeRes, xmlRes, filesReadmeRes] = await Promise.all([
          fetch('/fork-assets/office.upstream.ps1'),
          fetch('/fork-assets/download.upstream.ps1'),
          fetch('/fork-assets/README.upstream.md'),
          fetch('/fork-assets/configuration.xml'),
          fetch('/fork/files/README.md'),
        ]);
        if (!officeRes.ok || !downloadRes.ok || !readmeRes.ok || !xmlRes.ok) {
          throw new Error('Could not load forked template files.');
        }
        const [office, download, readme, configXml, filesReadme] = await Promise.all([
          officeRes.text(),
          downloadRes.text(),
          readmeRes.text(),
          xmlRes.text(),
          filesReadmeRes.ok ? filesReadmeRes.text() : Promise.resolve(''),
        ]);
        if (active) {
          setUpstream({ office, download, readme, configXml, filesReadme });
        }
      } catch (err) {
        if (active) {
          setLoadError(err instanceof Error ? err.message : 'Failed to load repository files.');
        }
      }
    }
    loadUpstream();
    return () => {
      active = false;
    };
  }, []);

  const rewritten = useMemo(() => {
    if (!upstream) return null;
    const office = rewriteForkText(upstream.office, safeCfg);
    const download = rewriteForkText(upstream.download, safeCfg);
    const readme = rewriteForkText(upstream.readme, safeCfg);
    return { office, download, readme };
  }, [upstream, safeCfg]);

  const query = useMemo(() => {
    const p = new URLSearchParams({
      domain: safeCfg.domain,
      ghUser: safeCfg.githubUser,
      ghRepo: safeCfg.githubRepo,
      branch: safeCfg.branch,
    });
    return p.toString();
  }, [safeCfg]);

  const selectedMeta = FORK_FILE_LIST.find((f) => f.path === selectedPath) ?? FORK_FILE_LIST[0];

  const activeTextContent = useMemo(() => {
    if (!upstream || !rewritten) return '';
    switch (selectedPath) {
      case 'office.ps1':
        return rewritten.office.text;
      case 'download.ps1':
        return rewritten.download.text;
      case 'README.md':
        return rewritten.readme.text;
      case 'files/configuration.xml':
        return upstream.configXml;
      case 'files/README.md':
        return upstream.filesReadme;
      default:
        return '';
    }
  }, [selectedPath, upstream, rewritten]);

  const activeReplacements = useMemo(() => {
    if (!rewritten) return [];
    if (selectedPath === 'office.ps1') return rewritten.office.replacements;
    if (selectedPath === 'download.ps1') return rewritten.download.replacements;
    if (selectedPath === 'README.md') return rewritten.readme.replacements;
    return [];
  }, [selectedPath, rewritten]);

  const leftoverCount = useMemo(() => {
    if (!rewritten) return 0;
    return (
      findRemainingUpstreamLinks(rewritten.office.text).length +
      findRemainingUpstreamLinks(rewritten.download.text).length +
      findRemainingUpstreamLinks(rewritten.readme.text).length
    );
  }, [rewritten]);

  const handleCopy = async () => {
    if (!activeTextContent) return;
    try {
      await navigator.clipboard.writeText(activeTextContent);
      setCopied(true);
      onNotify(`Copied ${selectedMeta.label}`);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      // ignore if clipboard blocked
    }
  };

  const handleDownloadSingle = () => {
    if (selectedMeta.kind === 'image') {
      const link = document.createElement('a');
      link.href = `/fork/${selectedMeta.path}`;
      link.download = selectedMeta.label.split('/').pop() ?? 'asset.png';
      document.body.appendChild(link);
      link.click();
      link.remove();
      onNotify(`Downloaded ${selectedMeta.label}`);
      return;
    }
    const blob = new Blob([activeTextContent], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = selectedMeta.label.split('/').pop() ?? 'file.txt';
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    onNotify(`Saved ${selectedMeta.label}`);
  };

  const handleDownloadZip = () => {
    const link = document.createElement('a');
    link.href = `/api/fork/bundle.zip?${query}`;
    link.download = `${safeCfg.githubRepo}-fork.zip`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    onNotify(`Downloading ${safeCfg.githubRepo}-fork.zip`);
  };

  return (
    <section id="fork-repo" className="border-b border-slate-200 bg-slate-50">
      <div className="mx-auto max-w-6xl px-4 py-12 sm:px-6 lg:px-8">
        <div className="flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between border-b border-slate-200 pb-6">
          <div>
            <div className="flex items-center gap-2 text-xs font-medium text-blue-700">
              <GitFork className="h-3.5 w-3.5" aria-hidden="true" />
              <span>Full Forked Repository</span>
            </div>
            <h2 className="mt-1.5 font-display text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl">
              Exact <code className="font-mono text-[0.88em]">installoffice/setup</code> Fork &amp; Link Replacer
            </h2>
            <p className="mt-1.5 text-sm text-slate-600 max-w-2xl">
              Contains the real forked <code className="rounded bg-slate-200/70 px-1 py-0.5 text-xs text-slate-800">office.ps1</code>, <code className="rounded bg-slate-200/70 px-1 py-0.5 text-xs text-slate-800">download.ps1</code>, <code className="rounded bg-slate-200/70 px-1 py-0.5 text-xs text-slate-800">README.md</code>, and <code className="rounded bg-slate-200/70 px-1 py-0.5 text-xs text-slate-800">files/</code> folder with every domain and GitHub link replaced live.
            </p>
          </div>

          <button
            type="button"
            onClick={handleDownloadZip}
            className="inline-flex items-center gap-2 self-start sm:self-auto rounded-lg bg-blue-700 px-4 py-2.5 text-xs font-semibold text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0 cursor-pointer"
          >
            <Download className="h-3.5 w-3.5" aria-hidden="true" />
            <span>Download Forked Repo (.zip)</span>
          </button>
        </div>

        {/* Editable target domain & GitHub repo bar */}
        <div className="mt-6 rounded-xl border border-slate-200 bg-white p-5">
          <div className="grid grid-cols-1 gap-4 sm:grid-cols-2 lg:grid-cols-4">
            <div>
              <label htmlFor="fork-domain" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Your Website Domain
              </label>
              <input
                id="fork-domain"
                type="text"
                value={forkInput.domain}
                onChange={(e) => setForkInput((prev) => ({ ...prev, domain: e.target.value }))}
                placeholder="janakcybercafe.com"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
              />
            </div>

            <div>
              <label htmlFor="fork-gh-user" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Your GitHub Username
              </label>
              <input
                id="fork-gh-user"
                type="text"
                value={forkInput.githubUser}
                onChange={(e) => setForkInput((prev) => ({ ...prev, githubUser: e.target.value }))}
                placeholder="janakcybercafe"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
              />
            </div>

            <div>
              <label htmlFor="fork-gh-repo" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Repository Name
              </label>
              <input
                id="fork-gh-repo"
                type="text"
                value={forkInput.githubRepo}
                onChange={(e) => setForkInput((prev) => ({ ...prev, githubRepo: e.target.value }))}
                placeholder="MsOffice"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
              />
            </div>

            <div>
              <label htmlFor="fork-branch" className="block text-xs font-semibold text-slate-700 mb-1.5">
                Branch
              </label>
              <input
                id="fork-branch"
                type="text"
                value={forkInput.branch}
                onChange={(e) => setForkInput((prev) => ({ ...prev, branch: e.target.value }))}
                placeholder="main"
                className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
              />
            </div>
          </div>

          <div className="mt-4 pt-3.5 border-t border-slate-200 flex flex-wrap items-center justify-between gap-2 text-xs text-slate-600">
            <span className="font-mono text-[11px] text-slate-700 break-all">
              Target repo: https://github.com/{safeCfg.githubUser}/{safeCfg.githubRepo} ({safeCfg.branch})
            </span>
            {rewritten && (
              <span className="tabular-nums text-xs font-medium text-emerald-700 whitespace-nowrap">
                {rewritten.office.totalReplaced + rewritten.download.totalReplaced + rewritten.readme.totalReplaced} links replaced · {leftoverCount} upstream links left
              </span>
            )}
          </div>
        </div>

        {loadError && (
          <div className="mt-4 rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-900">
            {loadError}
          </div>
        )}

        {/* Repo file browser + diff audit */}
        <div className="mt-6 grid grid-cols-1 rounded-xl border border-slate-200 overflow-hidden bg-white lg:grid-cols-[270px_1fr]">
          <nav aria-label="Forked repository files" className="border-b border-slate-200 bg-slate-50 lg:border-b-0 lg:border-r">
            <div className="border-b border-slate-200 px-4 py-2.5 text-xs font-semibold text-slate-700 truncate">
              {safeCfg.githubUser} / {safeCfg.githubRepo}
            </div>
            <ul className="divide-y divide-slate-200/70">
              {FORK_FILE_LIST.map((file) => {
                const selected = file.path === selectedPath;
                const Icon =
                  file.kind === 'image'
                    ? FileImage
                    : file.kind === 'doc'
                      ? FileText
                      : FileCode2;
                const badgeCount =
                  file.path === 'office.ps1'
                    ? rewritten?.office.totalReplaced
                    : file.path === 'download.ps1'
                      ? rewritten?.download.totalReplaced
                      : file.path === 'README.md'
                        ? rewritten?.readme.totalReplaced
                        : undefined;
                return (
                  <li key={file.path}>
                    <button
                      type="button"
                      onClick={() => setSelectedPath(file.path)}
                      className={`w-full flex items-center justify-between gap-2 px-4 py-2.5 text-left text-xs cursor-pointer ${
                        selected
                          ? 'bg-blue-50 text-blue-900 font-semibold'
                          : 'text-slate-700 hover:bg-slate-100'
                      }`}
                    >
                      <span className="flex items-center gap-2 min-w-0">
                        <Icon
                          className={`h-3.5 w-3.5 shrink-0 ${selected ? 'text-blue-700' : 'text-slate-400'}`}
                          aria-hidden="true"
                        />
                        <span className="truncate font-mono">{file.label}</span>
                      </span>
                      {typeof badgeCount === 'number' && badgeCount > 0 && (
                        <span className="text-[11px] text-slate-500 tabular-nums shrink-0">
                          {badgeCount}
                        </span>
                      )}
                    </button>
                  </li>
                );
              })}
            </ul>
          </nav>

          <div className="flex flex-col min-w-0 bg-slate-950 text-slate-100">
            <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-800 bg-slate-900 px-4 py-3">
              <div className="min-w-0">
                <p className="font-mono text-xs font-semibold text-white truncate">
                  {selectedMeta.label}
                </p>
                <p className="mt-0.5 text-[11px] text-slate-400 truncate">
                  {selectedMeta.description}
                </p>
              </div>
              <div className="flex items-center gap-2 shrink-0">
                {selectedMeta.kind !== 'image' && (
                  <button
                    type="button"
                    onClick={handleCopy}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-700 px-2.5 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800 cursor-pointer"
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
                )}
                <button
                  type="button"
                  onClick={handleDownloadSingle}
                  className="inline-flex items-center gap-1.5 rounded-md bg-white px-2.5 py-1.5 text-xs font-semibold text-slate-900 hover:bg-slate-200 cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Download</span>
                </button>
              </div>
            </div>

            {selectedMeta.kind === 'image' ? (
              <div className="flex-1 flex flex-col items-center justify-center p-8 bg-slate-900/50">
                <img
                  src={`/fork/${selectedMeta.path}`}
                  alt={selectedMeta.label}
                  referrerPolicy="no-referrer"
                  className="max-h-72 rounded-lg border border-slate-700 bg-white object-contain"
                />
                <p className="mt-3 font-mono text-[11px] text-slate-400">
                  https://raw.githubusercontent.com/{safeCfg.githubUser}/{safeCfg.githubRepo}/refs/heads/{safeCfg.branch}/{selectedMeta.path}
                </p>
              </div>
            ) : (
              <div className="max-h-[420px] overflow-auto p-4">
                <pre
                  data-testid="fork-file-content"
                  className="m-0 font-mono text-xs leading-relaxed text-slate-200 whitespace-pre"
                >
                  {upstream ? activeTextContent : 'Loading forked repository files...'}
                </pre>
              </div>
            )}

            <div className="border-t border-slate-800 bg-slate-900/80 px-4 py-2.5 text-[11px] font-mono text-slate-400 truncate">
              Raw link after push: https://raw.githubusercontent.com/{safeCfg.githubUser}/{safeCfg.githubRepo}/refs/heads/{safeCfg.branch}/{selectedMeta.path}
            </div>
          </div>
        </div>

        {/* Exact replacements table for current file */}
        {activeReplacements.length > 0 && (
          <div className="mt-6 rounded-xl border border-slate-200 bg-white p-5">
            <h3 className="font-display text-sm font-semibold text-slate-900">
              Links Replaced in <code className="font-mono text-xs">{selectedMeta.label}</code>
            </h3>
            <div className="mt-3 overflow-x-auto">
              <table className="w-full text-left text-xs">
                <thead>
                  <tr className="border-b border-slate-200 text-slate-500">
                    <th className="py-2 pr-4 font-medium">Original URL</th>
                    <th className="py-2 pr-4 font-medium">Replaced With</th>
                    <th className="py-2 text-right font-medium">Count</th>
                  </tr>
                </thead>
                <tbody className="divide-y divide-slate-100 font-mono text-[11px]">
                  {activeReplacements.map((rule) => (
                    <tr key={rule.from}>
                      <td className="py-2 pr-4 text-slate-500 break-all">{rule.from}</td>
                      <td className="py-2 pr-4 text-blue-800 break-all">{rule.to}</td>
                      <td className="py-2 text-right text-slate-700 tabular-nums">{rule.count}</td>
                    </tr>
                  ))}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    </section>
  );
}
