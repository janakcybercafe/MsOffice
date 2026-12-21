import { ExternalLink, ShieldCheck } from 'lucide-react';
import { OFFICIAL_OCT_PAGE, OFFICIAL_ODT_PAGE } from '../data/officeCatalog';

const WORKFLOW_STEPS = [
  {
    number: '01',
    title: 'Elevate & Inspect',
    body: 'Windows runs irm <url>/office.ps1 | iex, which downloads the plain-text script into PowerShell memory and confirms Administrator privileges before installing.',
  },
  {
    number: '02',
    title: 'Fetch Official ODT',
    body: 'The script queries Microsoft Download Center (ID 49117) for the current officedeploymenttool.exe, extracts setup.exe, and verifies its Microsoft Corporation digital signature.',
  },
  {
    number: '03',
    title: 'Build XML Configuration',
    body: 'Instead of editing XML manually, your choices (edition, architecture, language, update channel, excluded apps) generate a strict Click-to-Run configuration.xml file.',
  },
  {
    number: '04',
    title: 'Install or Save Offline',
    body: 'Runs setup.exe /configure configuration.xml to stream directly from Microsoft CDN, or /download to prepare reusable offline folders for cyber cafe PCs.',
  },
];

export function GuideSection() {
  return (
    <section id="how-it-works" className="border-t border-slate-200 bg-slate-50">
      <div className="mx-auto max-w-6xl px-4 py-14 sm:px-6 lg:px-8">
        <div className="max-w-2xl">
          <h2 className="font-display text-2xl font-bold tracking-tight text-slate-900 sm:text-3xl">
            How <span className="font-mono text-[0.9em]">office.ps1</span> works under the hood
          </h2>
          <p className="mt-2 text-sm leading-relaxed text-slate-600">
            Repositories like <code className="rounded bg-slate-200/70 px-1.5 py-0.5 text-xs text-slate-800">installoffice/setup</code> wrap Microsoft&apos;s own command-line Office Deployment Tool so technicians do not have to hunt down XML syntax or stale ISO links.
          </p>
        </div>

        {/* 4 numbered steps */}
        <div className="mt-8 grid grid-cols-1 gap-6 sm:grid-cols-2 lg:grid-cols-4">
          {WORKFLOW_STEPS.map((step) => (
            <div key={step.number} className="border-t border-slate-300 pt-4">
              <p className="font-mono text-xs font-semibold text-blue-700 tabular-nums">{step.number}.</p>
              <h3 className="mt-1.5 font-display text-base font-semibold text-slate-900">
                {step.title}
              </h3>
              <p className="mt-2 text-xs leading-relaxed text-slate-600">{step.body}</p>
            </div>
          ))}
        </div>

        {/* Honest comparison + Hosting guide */}
        <div className="mt-12 grid grid-cols-1 gap-8 lg:grid-cols-2">
          <div className="rounded-xl border border-slate-200 bg-white p-6">
            <h3 className="font-display text-lg font-semibold text-slate-900">
              Hosting on <span className="font-mono text-base">janakcybercafe.com</span>
            </h3>
            <p className="mt-2 text-xs leading-relaxed text-slate-600">
              Click <strong>Download Bundle</strong> in the header to get the complete repository zip. Once uploaded to your domain over HTTPS, any Windows PC can run:
            </p>
            <div className="mt-3 rounded-lg bg-slate-950 px-3.5 py-3 font-mono text-xs text-slate-100 overflow-x-auto">
              irm https://janakcybercafe.com/office.ps1 | iex
            </div>
            <ul className="mt-4 space-y-2 text-xs text-slate-600">
              <li>
                <strong className="text-slate-800">Cloudflare Pages / GitHub Pages:</strong> Push the extracted folder to a repository and attach your custom domain.
              </li>
              <li>
                <strong className="text-slate-800">cPanel / Apache:</strong> Place <code className="font-mono text-slate-800">office.ps1</code> in <code className="font-mono text-slate-800">public_html/</code> and serve <code className="font-mono text-slate-800">.ps1</code> as <code className="font-mono text-slate-800">text/plain</code>.
              </li>
              <li>
                <strong className="text-slate-800">Dynamic query support:</strong> To support <code className="font-mono text-slate-800">?edition=...</code> links on the web, host the included Express server (<code className="font-mono text-slate-800">server.ts</code>).
              </li>
            </ul>
          </div>

          <div className="rounded-xl border border-slate-200 bg-white p-6 flex flex-col justify-between">
            <div>
              <h3 className="font-display text-lg font-semibold text-slate-900">
                Supported Versions &amp; Licensing
              </h3>
              <div className="mt-3 overflow-x-auto">
                <table className="w-full text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 text-slate-500">
                      <th className="py-2 pr-3 font-medium">Version</th>
                      <th className="py-2 pr-3 font-medium">Installer</th>
                      <th className="py-2 font-medium">ODT CDN</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-100 text-slate-700">
                    <tr>
                      <td className="py-2 pr-3 font-medium">Microsoft 365</td>
                      <td className="py-2 pr-3">Click-to-Run</td>
                      <td className="py-2">Supported</td>
                    </tr>
                    <tr>
                      <td className="py-2 pr-3 font-medium">Office 2024 LTSC / Retail</td>
                      <td className="py-2 pr-3">Click-to-Run</td>
                      <td className="py-2">Supported</td>
                    </tr>
                    <tr>
                      <td className="py-2 pr-3 font-medium">Office 2021 &amp; 2019</td>
                      <td className="py-2 pr-3">Click-to-Run</td>
                      <td className="py-2">Supported</td>
                    </tr>
                    <tr>
                      <td className="py-2 pr-3 font-medium">Office 2016 Retail</td>
                      <td className="py-2 pr-3">Click-to-Run</td>
                      <td className="py-2">Legacy (EOL)</td>
                    </tr>
                    <tr>
                      <td className="py-2 pr-3 text-slate-500">Office 2013 / 2010 / 2007</td>
                      <td className="py-2 pr-3 text-slate-500">MSI</td>
                      <td className="py-2 text-slate-500">Not hosted</td>
                    </tr>
                  </tbody>
                </table>
              </div>
            </div>

            <div className="mt-5 rounded-lg border border-slate-200 bg-slate-50 p-3.5 flex items-start gap-2.5">
              <ShieldCheck className="h-4 w-4 shrink-0 mt-0.5 text-emerald-700" aria-hidden="true" />
              <p className="text-xs leading-relaxed text-slate-600">
                Always inspect remote scripts before running with <code className="font-mono text-slate-800">iex</code>. These scripts only fetch official Microsoft binaries and never include activators or license bypass code.
              </p>
            </div>

            <div className="mt-4 flex flex-wrap items-center gap-4 text-xs font-medium">
              <a
                href={OFFICIAL_ODT_PAGE}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 text-blue-700 hover:underline"
              >
                <span>Microsoft ODT (49117)</span>
                <ExternalLink className="h-3 w-3" aria-hidden="true" />
              </a>
              <a
                href={OFFICIAL_OCT_PAGE}
                target="_blank"
                rel="noopener noreferrer"
                className="inline-flex items-center gap-1 text-blue-700 hover:underline"
              >
                <span>Office Customization Tool</span>
                <ExternalLink className="h-3 w-3" aria-hidden="true" />
              </a>
            </div>
          </div>
        </div>
      </div>
    </section>
  );
}
