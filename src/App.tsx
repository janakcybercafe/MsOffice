/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import { useMemo, useState } from 'react';
import { ForkManager } from './components/ForkManager';
import { GuideSection } from './components/GuideSection';
import { Header } from './components/Header';
import { HeroLauncher, HostTarget } from './components/HeroLauncher';
import { OfficeConfigurator } from './components/OfficeConfigurator';
import { RawScriptModal } from './components/RawScriptModal';
import { RepoExplorer } from './components/RepoExplorer';
import {
  DEFAULT_CONFIG,
  DEFAULT_CUSTOM_DOMAIN,
  DeploymentConfig,
  OFFICIAL_OCT_PAGE,
  OFFICIAL_ODT_PAGE,
} from './data/officeCatalog';
import {
  buildRepositoryFiles,
  generateOfficePs1,
  normalizeBaseUrl,
  parseQueryParams,
  sanitizeConfig,
} from './utils/officeGenerator';
import { buildZipBytes } from './utils/zipBuilder';

function getInitialConfig(): DeploymentConfig {
  if (typeof window === 'undefined') return DEFAULT_CONFIG;
  const search = new URLSearchParams(window.location.search);
  const queryObj = Object.fromEntries(search.entries());
  if (Object.keys(queryObj).length === 0) return DEFAULT_CONFIG;
  return sanitizeConfig({ ...DEFAULT_CONFIG, ...parseQueryParams(queryObj) });
}

function getCurrentOrigin(): string {
  if (typeof window === 'undefined') return DEFAULT_CUSTOM_DOMAIN;
  return normalizeBaseUrl(window.location.origin);
}

export default function App() {
  const [config, setConfig] = useState<DeploymentConfig>(getInitialConfig);
  const [hostTarget, setHostTarget] = useState<HostTarget>('custom');
  const [scriptModalOpen, setScriptModalOpen] = useState(false);
  const [notice, setNotice] = useState<string | null>(null);

  const currentOrigin = useMemo(() => getCurrentOrigin(), []);
  const activeBaseUrl = hostTarget === 'custom' ? DEFAULT_CUSTOM_DOMAIN : currentOrigin;

  const repoFiles = useMemo(
    () => buildRepositoryFiles(config, activeBaseUrl),
    [config, activeBaseUrl],
  );

  const interactiveScriptContent = useMemo(
    () => generateOfficePs1(config, activeBaseUrl, true),
    [config, activeBaseUrl],
  );

  const showNotice = (message: string) => {
    setNotice(message);
    window.setTimeout(() => {
      setNotice((prev) => (prev === message ? null : prev));
    }, 2600);
  };

  const handleDownloadTextFile = (filename: string, content: string, mime: string) => {
    const blob = new Blob([content], { type: mime });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = filename;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    showNotice(`Saved ${filename}`);
  };

  const handleDownloadBundle = () => {
    const zipBytes = buildZipBytes(
      repoFiles.map((file) => ({
        name: `janakcybercafe-office-setup/${file.path}`,
        content: file.content,
      })),
    );
    const blob = new Blob([zipBytes.buffer.slice(zipBytes.byteOffset, zipBytes.byteOffset + zipBytes.byteLength) as ArrayBuffer], {
      type: 'application/zip',
    });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = 'janakcybercafe-office-setup.zip';
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    showNotice('Downloaded janakcybercafe-office-setup.zip');
  };

  return (
    <div id="top" className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      <Header onDownloadBundle={handleDownloadBundle} />

      <main className="flex-1">
        <HeroLauncher
          config={config}
          hostTarget={hostTarget}
          onChangeHostTarget={setHostTarget}
          activeBaseUrl={activeBaseUrl}
          currentOrigin={currentOrigin}
          onInspectRawScript={() => setScriptModalOpen(true)}
        />

        <ForkManager onNotify={showNotice} />

        <OfficeConfigurator
          config={config}
          onChangeConfig={setConfig}
          activeBaseUrl={activeBaseUrl}
          onDownloadTextFile={handleDownloadTextFile}
          onDownloadBundle={handleDownloadBundle}
        />

        <RepoExplorer
          files={repoFiles}
          activeBaseUrl={activeBaseUrl}
          onDownloadTextFile={handleDownloadTextFile}
          onDownloadBundle={handleDownloadBundle}
        />

        <GuideSection />
      </main>

      <footer className="border-t border-slate-200 bg-white">
        <div className="mx-auto flex max-w-6xl flex-col gap-4 px-4 py-8 text-xs text-slate-500 sm:flex-row sm:items-center sm:justify-between sm:px-6 lg:px-8">
          <div className="flex flex-wrap items-center gap-x-3 gap-y-1">
            <span className="font-semibold text-slate-800">Janak Cyber Cafe</span>
            <span aria-hidden="true">·</span>
            <span>janakcybercafe.com</span>
            <span aria-hidden="true">·</span>
            <span>Uses official Microsoft Office Deployment Tool</span>
          </div>

          <div className="flex flex-wrap items-center gap-4">
            <a
              href={OFFICIAL_ODT_PAGE}
              target="_blank"
              rel="noopener noreferrer"
              className="hover:text-slate-900 transition-colors"
            >
              Official ODT Download
            </a>
            <a
              href={OFFICIAL_OCT_PAGE}
              target="_blank"
              rel="noopener noreferrer"
              className="hover:text-slate-900 transition-colors"
            >
              Office Customization Tool
            </a>
          </div>
        </div>
      </footer>

      <RawScriptModal
        open={scriptModalOpen}
        onClose={() => setScriptModalOpen(false)}
        scriptContent={interactiveScriptContent}
        endpointUrl={activeBaseUrl}
        onDownload={() =>
          handleDownloadTextFile('office.ps1', interactiveScriptContent, 'text/plain;charset=utf-8')
        }
      />

      {notice && (
        <div
          role="status"
          aria-live="polite"
          className="fixed bottom-5 right-5 z-50 rounded-lg border border-slate-800 bg-slate-950 px-4 py-2.5 text-xs font-medium text-white shadow-lg"
        >
          {notice}
        </div>
      )}
    </div>
  );
}
