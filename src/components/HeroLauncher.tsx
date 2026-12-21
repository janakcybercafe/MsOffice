import { ArrowRight, Check, Copy, Eye, Terminal } from 'lucide-react';
import { useState } from 'react';
import {
  DEFAULT_CUSTOM_DOMAIN,
  DeploymentConfig,
  OFFICE_LANGUAGES,
  OFFICE_SUITES,
} from '../data/officeCatalog';
import { generateIrmCommand, generateSetupCmd, getSuiteById } from '../utils/officeGenerator';

export type HostTarget = 'custom' | 'current';
type CommandTab = 'interactive' | 'custom' | 'cmd';

interface HeroLauncherProps {
  config: DeploymentConfig;
  hostTarget: HostTarget;
  onChangeHostTarget: (target: HostTarget) => void;
  activeBaseUrl: string;
  currentOrigin: string;
  onInspectRawScript: () => void;
}

export function HeroLauncher({
  config,
  hostTarget,
  onChangeHostTarget,
  activeBaseUrl,
  currentOrigin,
  onInspectRawScript,
}: HeroLauncherProps) {
  const [commandTab, setCommandTab] = useState<CommandTab>('interactive');
  const [copied, setCopied] = useState(false);

  const selectedSuite = getSuiteById(config.edition);
  const interactiveCmd = generateIrmCommand(activeBaseUrl, config, false);
  const customCmd = generateIrmCommand(activeBaseUrl, config, true);
  const offlineCmd = generateSetupCmd(config);

  const displayedCommand =
    commandTab === 'interactive'
      ? interactiveCmd
      : commandTab === 'custom'
        ? customCmd
        : offlineCmd;

  const handleCopy = async () => {
    try {
      await navigator.clipboard.writeText(displayedCommand);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      // Fallback selection handled if clipboard blocked
    }
  };

  return (
    <section id="quick-command" className="border-b border-slate-200 bg-white">
      <div className="mx-auto max-w-6xl px-4 pt-12 pb-10 sm:px-6 lg:px-8 lg:pt-16 lg:pb-12">
        <div className="grid grid-cols-1 gap-10 lg:grid-cols-[1.05fr_0.95fr] lg:items-stretch lg:gap-12">
          {/* Left column: Value proposition */}
          <div className="flex flex-col justify-between">
            <div>
              <div className="flex flex-wrap items-center gap-x-2 gap-y-1 text-xs font-medium text-slate-500">
                <span className="whitespace-nowrap">Janakcybercafe.com</span>
                <span className="whitespace-nowrap">
                  <span aria-hidden="true" className="mr-2 text-slate-300">·</span>Official Microsoft ODT
                </span>
                <span className="whitespace-nowrap">
                  <span aria-hidden="true" className="mr-2 text-slate-300">·</span>PowerShell 5.1 &amp; 7
                </span>
              </div>

              <h1
                className="mt-4 font-display text-4xl font-bold tracking-tight text-slate-900 sm:text-5xl lg:text-[3.1rem] lg:leading-[1.08]"
                style={{ textWrap: 'balance' }}
              >
                Deploy Microsoft Office from one PowerShell command
              </h1>

              <p className="mt-5 max-w-xl text-base leading-relaxed text-slate-600">
                A transparent recreation of the <code className="rounded bg-slate-100 px-1.5 py-0.5 text-[0.9em] text-slate-800">installoffice/setup</code> workflow built for Janak Cyber Cafe. It downloads Microsoft&apos;s official <code className="rounded bg-slate-100 px-1.5 py-0.5 text-[0.9em] text-slate-800">setup.exe</code>, verifies its Microsoft signature, generates valid XML, and installs directly from Microsoft&apos;s CDN — with zero cracks or hidden code.
              </p>

              <div className="mt-7 flex flex-wrap items-center gap-3">
                <a
                  href="#configurator"
                  className="inline-flex items-center gap-2 rounded-lg bg-blue-700 px-5 py-2.5 text-sm font-semibold text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600"
                >
                  <span>Customize Installer</span>
                  <ArrowRight className="h-4 w-4" aria-hidden="true" />
                </a>
                <a
                  href="#repository"
                  className="inline-flex items-center gap-2 rounded-lg border border-slate-300 bg-white px-5 py-2.5 text-sm font-semibold text-slate-800 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-blue-600"
                >
                  <span>Browse Repo Files</span>
                </a>
              </div>
            </div>

            <div className="mt-8 pt-6 border-t border-slate-200 flex flex-wrap items-center gap-x-3 gap-y-1.5 text-xs text-slate-500">
              <span>
                Active preset: <strong className="font-semibold text-slate-800">{selectedSuite?.shortName ?? config.edition}</strong>
              </span>
              <span className="whitespace-nowrap tabular-nums">
                <span aria-hidden="true" className="mr-3 text-slate-300">·</span>{config.arch}-bit
              </span>
              <span className="whitespace-nowrap">
                <span aria-hidden="true" className="mr-3 text-slate-300">·</span>{config.language}
              </span>
              <span className="whitespace-nowrap">
                <span aria-hidden="true" className="mr-3 text-slate-300">·</span>{config.channel}
              </span>
            </div>
          </div>

          {/* Right column: Dark terminal quick command launcher */}
          <div className="flex flex-col rounded-xl bg-slate-950 text-slate-100 border border-slate-800 overflow-hidden">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-800 px-4 py-3">
              <div className="flex items-center gap-2 text-xs font-medium text-slate-300">
                <Terminal className="h-4 w-4 text-blue-400" aria-hidden="true" />
                <span>Windows PowerShell (Admin)</span>
              </div>

              <div
                role="group"
                aria-label="Command host URL"
                className="flex items-center gap-1 rounded-md bg-slate-900 p-0.5 border border-slate-800"
              >
                <button
                  type="button"
                  onClick={() => onChangeHostTarget('custom')}
                  className={`rounded px-2.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap cursor-pointer ${
                    hostTarget === 'custom'
                      ? 'bg-slate-700 text-white'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  janakcybercafe.com
                </button>
                <button
                  type="button"
                  onClick={() => onChangeHostTarget('current')}
                  className={`rounded px-2.5 py-1 text-[11px] font-medium transition-colors whitespace-nowrap cursor-pointer ${
                    hostTarget === 'current'
                      ? 'bg-slate-700 text-white'
                      : 'text-slate-400 hover:text-slate-200'
                  }`}
                >
                  This Server
                </button>
              </div>
            </div>

            <div className="px-4 pt-3.5">
              <div
                role="tablist"
                aria-label="Quick command mode"
                className="flex items-center gap-1 rounded-lg bg-slate-900 p-1"
              >
                {(
                  [
                    { id: 'interactive', label: 'Interactive Menu' },
                    { id: 'custom', label: 'Custom Preset' },
                    { id: 'cmd', label: 'Offline CMD' },
                  ] as const
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    role="tab"
                    aria-selected={commandTab === tab.id}
                    onClick={() => setCommandTab(tab.id)}
                    className={`flex-1 rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                      commandTab === tab.id
                        ? 'bg-blue-600 text-white'
                        : 'text-slate-400 hover:text-slate-200'
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>
            </div>

            <div className="flex-1 flex flex-col gap-4 p-4">
              <div className="rounded-lg bg-slate-900/90 border border-slate-800 p-4 overflow-x-auto">
                <div className="flex items-start gap-2.5 font-mono text-sm leading-relaxed text-slate-100">
                  <span className="select-none text-blue-400 shrink-0">PS&gt;</span>
                  <pre className="whitespace-pre-wrap break-all font-mono text-[13px] text-slate-100 m-0">
                    {displayedCommand}
                  </pre>
                </div>
              </div>

              <p className="text-xs leading-relaxed text-slate-300">
                {commandTab === 'interactive' && (
                  <>
                    Opens a numbered menu in PowerShell to pick Office 365, 2024, 2021, 2019, or 2016, architecture, language, and online or offline mode.
                  </>
                )}
                {commandTab === 'custom' && (
                  <>
                    Pre-fills your exact selections from the Configurator below so PCs install immediately without extra prompts.
                  </>
                )}
                {commandTab === 'cmd' && (
                  <>
                    Run inside the folder containing official Microsoft <code className="text-slate-100">setup.exe</code> and your downloaded XML file.
                  </>
                )}
              </p>

              <div className="rounded-lg border border-slate-800/80 bg-slate-900/50 px-3.5 py-2.5 text-[11px] leading-relaxed text-slate-400">
                <p className="font-medium text-slate-200">Quick run steps</p>
                <p className="mt-1">
                  1. Press <kbd className="rounded bg-slate-800 px-1 py-0.5 font-mono text-[10px] text-slate-200">Win + X</kbd> and open <strong className="font-medium text-slate-300">Terminal (Admin)</strong>.
                </p>
                <p className="mt-0.5">
                  2. Paste the command above and follow the on-screen menu.
                </p>
              </div>

              <div className="mt-auto pt-3 border-t border-slate-800 flex items-center justify-between gap-3">
                <span className="min-w-0 flex-1 truncate text-[11px] font-mono text-slate-400" title={activeBaseUrl}>
                  {hostTarget === 'custom' ? DEFAULT_CUSTOM_DOMAIN : currentOrigin}
                </span>

                <div className="flex items-center gap-2 shrink-0">
                  <button
                    type="button"
                    onClick={onInspectRawScript}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-700 px-3 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800 transition-colors whitespace-nowrap cursor-pointer"
                  >
                    <Eye className="h-3.5 w-3.5" aria-hidden="true" />
                    <span>Inspect Script</span>
                  </button>
                  <button
                    type="button"
                    onClick={handleCopy}
                    className="inline-flex items-center gap-1.5 rounded-md bg-white px-3 py-1.5 text-xs font-semibold text-slate-900 hover:bg-slate-200 transition-colors whitespace-nowrap cursor-pointer"
                  >
                    {copied ? (
                      <>
                        <Check className="h-3.5 w-3.5 text-emerald-700" aria-hidden="true" />
                        <span>Copied</span>
                      </>
                    ) : (
                      <>
                        <Copy className="h-3.5 w-3.5" aria-hidden="true" />
                        <span>Copy Command</span>
                      </>
                    )}
                  </button>
                </div>
              </div>
            </div>
          </div>
        </div>

        {/* Full-width 4-column unboxed summary strip */}
        <div className="mt-12 grid grid-cols-2 gap-6 border-t border-slate-200 pt-8 md:grid-cols-4">
          <div>
            <p className="font-display text-2xl font-bold text-slate-900 tabular-nums">
              {OFFICE_SUITES.length}
            </p>
            <p className="mt-1 text-xs text-slate-500">Official Office &amp; M365 Suites</p>
          </div>
          <div className="md:border-l md:border-slate-200 md:pl-6">
            <p className="font-display text-2xl font-bold text-slate-900 tabular-nums">
              {OFFICE_LANGUAGES.length}
            </p>
            <p className="mt-1 text-xs text-slate-500">Languages Including Hindi &amp; MatchOS</p>
          </div>
          <div className="md:border-l md:border-slate-200 md:pl-6">
            <p className="font-display text-2xl font-bold text-slate-900 tabular-nums">
              64 / 32-bit
            </p>
            <p className="mt-1 text-xs text-slate-500">Click-to-Run Architecture Targets</p>
          </div>
          <div className="md:border-l md:border-slate-200 md:pl-6">
            <p className="font-display text-2xl font-bold text-slate-900 tabular-nums">
              ID 49117
            </p>
            <p className="mt-1 text-xs text-slate-500">Verified Microsoft ODT Source</p>
          </div>
        </div>
      </div>
    </section>
  );
}
