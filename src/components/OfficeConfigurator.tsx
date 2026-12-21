import { AlertTriangle, Check, Copy, Download, RotateCcw, Search, ShieldAlert } from 'lucide-react';
import { useMemo, useState } from 'react';
import {
  ActionMode,
  Architecture,
  DEFAULT_CONFIG,
  DeploymentConfig,
  DisplayLevel,
  OFFICE_ADDONS,
  OFFICE_APPS,
  OFFICE_LANGUAGES,
  OFFICE_SUITES,
  SuiteFamily,
  UPDATE_CHANNELS,
} from '../data/officeCatalog';
import {
  buildQueryString,
  generateConfigurationXml,
  generateIrmCommand,
  generateOfficePs1,
  generateSetupCmd,
  getSuiteById,
  validateConfig,
} from '../utils/officeGenerator';

type InspectorTab = 'xml' | 'ps1' | 'irm' | 'cmd';

interface OfficeConfiguratorProps {
  config: DeploymentConfig;
  onChangeConfig: (next: DeploymentConfig) => void;
  activeBaseUrl: string;
  onDownloadTextFile: (filename: string, content: string, mime: string) => void;
  onDownloadBundle: () => void;
}

const FAMILY_FILTERS: { id: 'all' | SuiteFamily; label: string }[] = [
  { id: 'all', label: 'All' },
  { id: '365', label: 'M365' },
  { id: '2024', label: '2024' },
  { id: '2021', label: '2021' },
  { id: '2019', label: '2019' },
  { id: '2016', label: '2016' },
];

const ACTION_MODES: { id: ActionMode; label: string }[] = [
  { id: 'install', label: 'Online Install' },
  { id: 'download', label: 'Offline Download' },
  { id: 'local', label: 'Local Folder' },
  { id: 'xml', label: 'XML Only' },
  { id: 'uninstall', label: 'Uninstall' },
];

export function OfficeConfigurator({
  config,
  onChangeConfig,
  activeBaseUrl,
  onDownloadTextFile,
  onDownloadBundle,
}: OfficeConfiguratorProps) {
  const [familyFilter, setFamilyFilter] = useState<'all' | SuiteFamily>('all');
  const [searchQuery, setSearchQuery] = useState('');
  const [inspectorTab, setInspectorTab] = useState<InspectorTab>('xml');
  const [copied, setCopied] = useState(false);

  const activeSuite = getSuiteById(config.edition) ?? OFFICE_SUITES[0];
  const issues = useMemo(() => validateConfig(config), [config]);

  const filteredSuites = useMemo(() => {
    const q = searchQuery.trim().toLowerCase();
    return OFFICE_SUITES.filter((suite) => {
      if (familyFilter !== 'all' && suite.family !== familyFilter) return false;
      if (!q) return true;
      return (
        suite.name.toLowerCase().includes(q) ||
        suite.id.toLowerCase().includes(q) ||
        suite.licenseType.toLowerCase().includes(q)
      );
    });
  }, [familyFilter, searchQuery]);

  const xmlOutput = useMemo(() => generateConfigurationXml(config), [config]);
  const ps1Output = useMemo(() => generateOfficePs1(config, activeBaseUrl, false), [config, activeBaseUrl]);
  const irmOutput = useMemo(() => generateIrmCommand(activeBaseUrl, config, true), [activeBaseUrl, config]);
  const cmdOutput = useMemo(() => generateSetupCmd(config), [config]);

  const activeOutput =
    inspectorTab === 'xml'
      ? xmlOutput
      : inspectorTab === 'ps1'
        ? ps1Output
        : inspectorTab === 'irm'
          ? irmOutput
          : cmdOutput;

  const lineCount = activeOutput.split('\n').length;
  const queryString = buildQueryString(config, false);

  const handleSelectSuite = (suiteId: string) => {
    const suite = getSuiteById(suiteId);
    if (!suite) return;
    const nextChannel = suite.allowedChannels.includes(config.channel)
      ? config.channel
      : suite.defaultChannel;
    onChangeConfig({ ...config, edition: suite.id, channel: nextChannel });
  };

  const handleToggleApp = (appId: string) => {
    const isExcluded = config.excludeApps.includes(appId);
    const nextExclude = isExcluded
      ? config.excludeApps.filter((id) => id !== appId)
      : [...config.excludeApps, appId];
    onChangeConfig({ ...config, excludeApps: nextExclude });
  };

  const handleToggleAddon = (addonId: string) => {
    const exists = config.addons.includes(addonId);
    const nextAddons = exists
      ? config.addons.filter((id) => id !== addonId)
      : [...config.addons, addonId];
    onChangeConfig({ ...config, addons: nextAddons });
  };

  const handleCopyOutput = async () => {
    try {
      await navigator.clipboard.writeText(activeOutput);
      setCopied(true);
      window.setTimeout(() => setCopied(false), 2000);
    } catch {
      // ignore if clipboard unavailable
    }
  };

  const handleDownloadActiveFile = () => {
    if (inspectorTab === 'xml') {
      onDownloadTextFile(
        config.mode === 'uninstall' ? 'uninstall.xml' : 'configuration.xml',
        xmlOutput,
        'application/xml;charset=utf-8',
      );
    } else if (inspectorTab === 'ps1') {
      onDownloadTextFile('office.ps1', ps1Output, 'text/plain;charset=utf-8');
    } else if (inspectorTab === 'irm') {
      onDownloadTextFile('run-office-setup.ps1', irmOutput, 'text/plain;charset=utf-8');
    } else {
      onDownloadTextFile('install.cmd', `@echo off\n${cmdOutput}\n`, 'text/plain;charset=utf-8');
    }
  };

  return (
    <section id="configurator" className="mx-auto max-w-6xl px-4 py-14 sm:px-6 lg:px-8">
      <div className="flex flex-col gap-3 sm:flex-row sm:items-end sm:justify-between border-b border-slate-200 pb-6">
        <div>
          <h2 className="font-display text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl">
            Deployment Configurator
          </h2>
          <p className="mt-1.5 text-sm text-slate-600 max-w-2xl">
            Pick your Office edition, architecture, language, and included apps. Both the PowerShell command and XML file update live on every change.
          </p>
        </div>

        <button
          type="button"
          onClick={() => {
            onChangeConfig(DEFAULT_CONFIG);
            setFamilyFilter('all');
            setSearchQuery('');
          }}
          className="inline-flex items-center gap-1.5 self-start sm:self-auto rounded-lg border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap cursor-pointer"
        >
          <RotateCcw className="h-3.5 w-3.5" aria-hidden="true" />
          <span>Reset Defaults</span>
        </button>
      </div>

      <div className="mt-8 grid grid-cols-1 gap-8 lg:grid-cols-[1.08fr_0.92fr] lg:items-start">
        {/* Left column: Configurator controls */}
        <div className="divide-y divide-slate-200 rounded-xl border border-slate-200 bg-white">
          {/* Action mode */}
          <div className="p-5 sm:p-6">
            <label className="block text-sm font-semibold text-slate-900">
              1. Deployment Mode
            </label>
            <div className="mt-3 grid grid-cols-2 gap-1.5 rounded-lg bg-slate-100 p-1 sm:flex sm:flex-wrap">
              {ACTION_MODES.map((m) => (
                <button
                  key={m.id}
                  type="button"
                  onClick={() => onChangeConfig({ ...config, mode: m.id })}
                  className={`flex-1 rounded-md px-3 py-2 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                    config.mode === m.id
                      ? 'bg-white text-slate-900 shadow-xs'
                      : 'text-slate-600 hover:text-slate-900'
                  }`}
                >
                  {m.label}
                </button>
              ))}
            </div>
          </div>

          {config.mode !== 'uninstall' ? (
            <>
              {/* Suite selection */}
              <div className="p-5 sm:p-6">
                <div className="flex flex-col gap-3 sm:flex-row sm:items-center sm:justify-between">
                  <label htmlFor="suite-search" className="text-sm font-semibold text-slate-900">
                    2. Product Suite
                  </label>
                  <div className="relative w-full sm:w-56">
                    <Search
                      className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400"
                      aria-hidden="true"
                    />
                    <input
                      id="suite-search"
                      type="search"
                      value={searchQuery}
                      onChange={(e) => setSearchQuery(e.target.value)}
                      placeholder="Filter editions or ID..."
                      className="w-full rounded-lg border border-slate-300 bg-white pl-8 pr-3 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    />
                  </div>
                </div>

                <div
                  role="tablist"
                  aria-label="Filter Office version family"
                  className="mt-3 flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1"
                >
                  {FAMILY_FILTERS.map((f) => (
                    <button
                      key={f.id}
                      type="button"
                      role="tab"
                      aria-selected={familyFilter === f.id}
                      onClick={() => setFamilyFilter(f.id)}
                      className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap cursor-pointer ${
                        familyFilter === f.id
                          ? 'bg-white text-slate-900 shadow-xs'
                          : 'text-slate-600 hover:text-slate-900'
                      }`}
                    >
                      {f.label}
                    </button>
                  ))}
                </div>

                <div className="mt-3 max-h-72 overflow-y-auto divide-y divide-slate-100 border border-slate-200 rounded-lg">
                  {filteredSuites.length === 0 ? (
                    <div className="p-6 text-center">
                      <p className="text-sm text-slate-600">No Office suites match &ldquo;{searchQuery}&rdquo;.</p>
                      <button
                        type="button"
                        onClick={() => {
                          setFamilyFilter('all');
                          setSearchQuery('');
                        }}
                        className="mt-2 text-xs font-semibold text-blue-700 hover:underline cursor-pointer"
                      >
                        Clear filter
                      </button>
                    </div>
                  ) : (
                    filteredSuites.map((suite) => {
                      const selected = config.edition === suite.id;
                      return (
                        <label
                          key={suite.id}
                          className={`flex items-start gap-3 px-3.5 py-2.5 cursor-pointer transition-colors ${
                            selected ? 'bg-blue-50/70' : 'hover:bg-slate-50'
                          }`}
                        >
                          <input
                            type="radio"
                            name="office-edition"
                            checked={selected}
                            onChange={() => handleSelectSuite(suite.id)}
                            className="mt-1 h-4 w-4 accent-blue-700 shrink-0"
                          />
                          <div className="min-w-0 flex-1">
                            <div className="flex flex-wrap items-baseline justify-between gap-2">
                              <span className="text-sm font-medium text-slate-900">{suite.name}</span>
                              <span className="font-mono text-[11px] text-slate-500">{suite.id}</span>
                            </div>
                            <p className="mt-0.5 text-xs text-slate-500">
                              {suite.licenseType} <span aria-hidden="true">·</span> Channel: {suite.defaultChannel}
                            </p>
                          </div>
                        </label>
                      );
                    })
                  )}
                </div>
              </div>

              {/* Architecture, Language, Channel */}
              <div className="p-5 sm:p-6">
                <p className="text-sm font-semibold text-slate-900">3. Architecture, Language &amp; Channel</p>

                <div className="mt-4 grid grid-cols-1 gap-4 sm:grid-cols-3">
                  <div>
                    <span className="block text-xs font-medium text-slate-700 mb-1.5">Architecture</span>
                    <div className="flex rounded-lg bg-slate-100 p-1">
                      {(['64', '32'] as Architecture[]).map((arch) => (
                        <button
                          key={arch}
                          type="button"
                          onClick={() => onChangeConfig({ ...config, arch })}
                          className={`flex-1 rounded-md px-2 py-1.5 text-xs font-medium transition-colors tabular-nums cursor-pointer ${
                            config.arch === arch
                              ? 'bg-white text-slate-900 shadow-xs'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          {arch}-bit
                        </button>
                      ))}
                    </div>
                  </div>

                  <div>
                    <label htmlFor="office-language" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Language
                    </label>
                    <select
                      id="office-language"
                      value={config.language}
                      onChange={(e) => onChangeConfig({ ...config, language: e.target.value })}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    >
                      {OFFICE_LANGUAGES.map((lang) => (
                        <option key={lang.id} value={lang.id}>
                          {lang.label} ({lang.id})
                        </option>
                      ))}
                    </select>
                  </div>

                  <div>
                    <label htmlFor="office-channel" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Update Channel
                    </label>
                    <select
                      id="office-channel"
                      value={config.channel}
                      disabled={activeSuite.allowedChannels.length === 1}
                      onChange={(e) => onChangeConfig({ ...config, channel: e.target.value })}
                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 disabled:bg-slate-100 disabled:text-slate-600 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    >
                      {UPDATE_CHANNELS.filter((c) => activeSuite.allowedChannels.includes(c.id)).map((ch) => (
                        <option key={ch.id} value={ch.id}>
                          {ch.label}
                        </option>
                      ))}
                    </select>
                  </div>
                </div>
              </div>

              {/* Apps toggle */}
              <div className="p-5 sm:p-6">
                <div className="flex items-center justify-between gap-2">
                  <p className="text-sm font-semibold text-slate-900">4. Applications to Install</p>
                  <span className="text-xs text-slate-500 tabular-nums">
                    {OFFICE_APPS.length - config.excludeApps.length} of {OFFICE_APPS.length} included
                  </span>
                </div>
                <p className="mt-1 text-xs text-slate-500">
                  Unchecked apps are written as <code className="font-mono text-slate-700">&lt;ExcludeApp ID=&quot;...&quot; /&gt;</code> in your XML.
                </p>

                <div className="mt-3.5 grid grid-cols-2 gap-2 sm:grid-cols-3">
                  {OFFICE_APPS.map((app) => {
                    const included = !config.excludeApps.includes(app.id);
                    return (
                      <button
                        key={app.id}
                        type="button"
                        aria-pressed={included}
                        onClick={() => handleToggleApp(app.id)}
                        className={`flex items-center justify-between gap-2 rounded-lg border px-3 py-2 text-left text-xs transition-colors cursor-pointer ${
                          included
                            ? 'border-blue-600 bg-blue-50 text-blue-950 font-medium'
                            : 'border-slate-200 bg-white text-slate-500 hover:border-slate-300 hover:text-slate-800'
                        }`}
                      >
                        <span className="truncate">{app.label}</span>
                        <span
                          aria-hidden="true"
                          className={`flex h-4 w-4 shrink-0 items-center justify-center rounded border ${
                            included
                              ? 'border-blue-600 bg-blue-600 text-white'
                              : 'border-slate-300 bg-white'
                          }`}
                        >
                          {included && <Check className="h-3 w-3" />}
                        </span>
                      </button>
                    );
                  })}
                </div>
              </div>

              {/* Optional Add-ons & Advanced options */}
              <div className="p-5 sm:p-6">
                <p className="text-sm font-semibold text-slate-900">5. Add-ons &amp; Deployment Options</p>

                <div className="mt-3">
                  <span className="block text-xs font-medium text-slate-700 mb-2">Optional Project / Visio</span>
                  <div className="grid grid-cols-1 gap-2 sm:grid-cols-2">
                    {OFFICE_ADDONS.map((addon) => {
                      const active = config.addons.includes(addon.id);
                      return (
                        <label
                          key={addon.id}
                          className="flex items-center gap-2.5 rounded-lg border border-slate-200 px-3 py-2 text-xs text-slate-700 hover:bg-slate-50 cursor-pointer"
                        >
                          <input
                            type="checkbox"
                            checked={active}
                            onChange={() => handleToggleAddon(addon.id)}
                            className="h-3.5 w-3.5 accent-blue-700 shrink-0"
                          />
                          <span className="truncate">{addon.shortName}</span>
                        </label>
                      );
                    })}
                  </div>
                </div>

                <div className="mt-5 grid grid-cols-1 gap-3 sm:grid-cols-2">
                  <label className="flex items-center gap-2.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.removeMsi}
                      onChange={(e) => onChangeConfig({ ...config, removeMsi: e.target.checked })}
                      className="h-4 w-4 accent-blue-700"
                    />
                    <span>Remove older MSI Office automatically</span>
                  </label>
                  <label className="flex items-center gap-2.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.updatesEnabled}
                      onChange={(e) => onChangeConfig({ ...config, updatesEnabled: e.target.checked })}
                      className="h-4 w-4 accent-blue-700"
                    />
                    <span>Enable automatic Microsoft updates</span>
                  </label>
                  <label className="flex items-center gap-2.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.acceptEula}
                      onChange={(e) => onChangeConfig({ ...config, acceptEula: e.target.checked })}
                      className="h-4 w-4 accent-blue-700"
                    />
                    <span>Auto-accept Microsoft EULA</span>
                  </label>
                  <label className="flex items-center gap-2.5 text-xs text-slate-700 cursor-pointer">
                    <input
                      type="checkbox"
                      checked={config.sharedComputerLicensing}
                      onChange={(e) =>
                        onChangeConfig({ ...config, sharedComputerLicensing: e.target.checked })
                      }
                      className="h-4 w-4 accent-blue-700"
                    />
                    <span>Shared computer activation (labs/cafes)</span>
                  </label>
                </div>

                <div className="mt-5 grid grid-cols-1 gap-4 sm:grid-cols-2">
                  <div>
                    <label htmlFor="display-level" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Installer UI Display
                    </label>
                    <select
                      id="display-level"
                      value={config.displayLevel}
                      onChange={(e) =>
                        onChangeConfig({ ...config, displayLevel: e.target.value as DisplayLevel })
                      }
                      className="w-full rounded-lg border border-slate-300 bg-white px-2.5 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    >
                      <option value="Full">Full progress window (Recommended)</option>
                      <option value="None">Silent background install</option>
                    </select>
                  </div>

                  <div>
                    <label htmlFor="brand-name" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Script Banner Name
                    </label>
                    <input
                      id="brand-name"
                      type="text"
                      value={config.brandName}
                      onChange={(e) => onChangeConfig({ ...config, brandName: e.target.value })}
                      placeholder="Janak Cyber Cafe"
                      className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    />
                  </div>

                  <div>
                    <label htmlFor="source-path" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Offline SourcePath (optional)
                    </label>
                    <input
                      id="source-path"
                      type="text"
                      value={config.sourcePath}
                      onChange={(e) => onChangeConfig({ ...config, sourcePath: e.target.value })}
                      placeholder="C:\OfficeOffline"
                      className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    />
                  </div>

                  <div>
                    <label htmlFor="pid-key" className="block text-xs font-medium text-slate-700 mb-1.5">
                      Own Genuine MAK / Retail Key (optional)
                    </label>
                    <input
                      id="pid-key"
                      type="text"
                      value={config.pidKey}
                      onChange={(e) =>
                        onChangeConfig({ ...config, pidKey: e.target.value.toUpperCase() })
                      }
                      placeholder="XXXXX-XXXXX-XXXXX-XXXXX-XXXXX"
                      className="w-full rounded-lg border border-slate-300 bg-white px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-2 focus:ring-blue-600/20"
                    />
                  </div>
                </div>
              </div>
            </>
          ) : (
            <div className="p-5 sm:p-6">
              <p className="text-sm font-medium text-slate-900">Clean Uninstall Mode</p>
              <p className="mt-1.5 text-sm leading-relaxed text-slate-600">
                Generates a safe <code className="rounded bg-slate-100 px-1.5 py-0.5 text-xs text-slate-800">uninstall.xml</code> with <code className="rounded bg-slate-100 px-1.5 py-0.5 text-xs text-slate-800">&lt;Remove All=&quot;TRUE&quot; /&gt;</code> and <code className="rounded bg-slate-100 px-1.5 py-0.5 text-xs text-slate-800">&lt;RemoveMSI /&gt;</code>. Useful before upgrading an older Office installation.
              </p>
            </div>
          )}
        </div>

        {/* Right column: Sticky Live Code Inspector */}
        <div className="lg:sticky lg:top-20 space-y-4">
          {issues.length > 0 && (
            <div className="space-y-2" role="region" aria-label="Configuration validation notices">
              {issues.map((issue, idx) => (
                <div
                  key={`${issue.level}-${idx}`}
                  className={`flex items-start gap-2.5 rounded-lg border px-3.5 py-2.5 text-xs ${
                    issue.level === 'error'
                      ? 'border-red-200 bg-red-50 text-red-900'
                      : 'border-amber-200 bg-amber-50 text-amber-900'
                  }`}
                >
                  {issue.level === 'error' ? (
                    <ShieldAlert className="h-4 w-4 shrink-0 mt-0.5 text-red-600" aria-hidden="true" />
                  ) : (
                    <AlertTriangle className="h-4 w-4 shrink-0 mt-0.5 text-amber-600" aria-hidden="true" />
                  )}
                  <span>
                    <strong className="font-semibold">
                      {issue.level === 'error' ? 'Fix required: ' : 'Note: '}
                    </strong>
                    {issue.message}
                  </span>
                </div>
              ))}
            </div>
          )}

          <div className="rounded-xl border border-slate-800 bg-slate-950 text-slate-100 overflow-hidden">
            <div className="flex flex-wrap items-center justify-between gap-2 border-b border-slate-800 px-3 py-2.5">
              <div role="tablist" aria-label="Generated output format" className="flex flex-wrap items-center gap-1">
                {(
                  [
                    { id: 'xml', label: 'configuration.xml' },
                    { id: 'ps1', label: 'office.ps1' },
                    { id: 'irm', label: 'irm | iex' },
                    { id: 'cmd', label: 'setup.exe' },
                  ] as const
                ).map((tab) => (
                  <button
                    key={tab.id}
                    type="button"
                    role="tab"
                    aria-selected={inspectorTab === tab.id}
                    onClick={() => setInspectorTab(tab.id)}
                    className={`rounded-md px-2.5 py-1.5 text-[11px] font-medium font-mono transition-colors whitespace-nowrap shrink-0 cursor-pointer ${
                      inspectorTab === tab.id
                        ? 'bg-blue-600 text-white'
                        : 'text-slate-400 hover:text-slate-200'
                    }`}
                  >
                    {tab.label}
                  </button>
                ))}
              </div>
              <span className="text-[11px] text-slate-400 tabular-nums pr-1 shrink-0">
                {lineCount} {lineCount === 1 ? 'line' : 'lines'}
              </span>
            </div>

            <div className="max-h-[460px] overflow-auto p-4 bg-slate-950">
              <pre
                data-testid="live-code-output"
                className="m-0 font-mono text-xs leading-relaxed text-slate-200 whitespace-pre"
              >
                {activeOutput}
              </pre>
            </div>

            <div className="flex flex-wrap items-center justify-between gap-2 border-t border-slate-800 bg-slate-900/60 px-4 py-3">
              <div className="flex items-center gap-2">
                <button
                  type="button"
                  onClick={handleCopyOutput}
                  className="inline-flex items-center gap-1.5 rounded-md bg-white px-3 py-1.5 text-xs font-semibold text-slate-900 hover:bg-slate-200 transition-colors cursor-pointer"
                >
                  {copied ? (
                    <>
                      <Check className="h-3.5 w-3.5 text-emerald-700" aria-hidden="true" />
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
                  onClick={handleDownloadActiveFile}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-700 px-3 py-1.5 text-xs font-medium text-slate-200 hover:bg-slate-800 transition-colors cursor-pointer"
                >
                  <Download className="h-3.5 w-3.5" aria-hidden="true" />
                  <span>Save File</span>
                </button>
              </div>

              <button
                type="button"
                onClick={onDownloadBundle}
                className="inline-flex items-center gap-1.5 rounded-md bg-blue-600 px-3 py-1.5 text-xs font-semibold text-white hover:bg-blue-700 transition-colors cursor-pointer"
              >
                <Download className="h-3.5 w-3.5" aria-hidden="true" />
                <span>Full Repo (.zip)</span>
              </button>
            </div>
          </div>

          <div className="rounded-lg border border-slate-200 bg-white px-4 py-3 text-xs text-slate-600">
            <p className="font-medium text-slate-800">Direct Endpoint Preview</p>
            <p className="mt-1 font-mono text-[11px] text-slate-500 break-all">
              {activeBaseUrl}/api/config.xml{queryString ? `?${queryString.replace(/%2C/g, ',')}` : ''}
            </p>
          </div>
        </div>
      </div>
    </section>
  );
}
