/**
 * Pure URL rewriter for forking installoffice/setup (office.ps1, download.ps1, README.md)
 * onto a custom domain and user-owned GitHub repository.
 */

export interface ForkConfig {
  domain: string;
  githubUser: string;
  githubRepo: string;
  branch: string;
}

export interface LinkReplacementRule {
  from: string;
  to: string;
  count: number;
}

export const DEFAULT_FORK_CONFIG: ForkConfig = {
  domain: 'janakcybercafe.com',
  githubUser: 'janakcybercafe',
  githubRepo: 'MsOffice',
  branch: 'main',
};

const SAFE_DOMAIN_RE = /^[a-zA-Z0-9.-]+(:\d+)?$/;
const SAFE_SEGMENT_RE = /^[a-zA-Z0-9._-]+$/;

export function sanitizeForkConfig(partial: Partial<ForkConfig>): ForkConfig {
  const rawDomain = (partial.domain ?? '')
    .trim()
    .replace(/^https?:\/\//i, '')
    .replace(/\/+.*$/, '');
  const domain = rawDomain && SAFE_DOMAIN_RE.test(rawDomain) ? rawDomain : DEFAULT_FORK_CONFIG.domain;

  const rawUser = (partial.githubUser ?? '').trim();
  const githubUser = rawUser && SAFE_SEGMENT_RE.test(rawUser) ? rawUser : DEFAULT_FORK_CONFIG.githubUser;

  const rawRepo = (partial.githubRepo ?? '').trim().replace(/\.git$/i, '');
  const githubRepo = rawRepo && SAFE_SEGMENT_RE.test(rawRepo) ? rawRepo : DEFAULT_FORK_CONFIG.githubRepo;

  const rawBranch = (partial.branch ?? '').trim();
  const branch = rawBranch && /^[a-zA-Z0-9._/-]+$/.test(rawBranch) && !rawBranch.includes('..')
    ? rawBranch
    : DEFAULT_FORK_CONFIG.branch;

  return { domain, githubUser, githubRepo, branch };
}

export function getReplacementPairs(rawConfig: Partial<ForkConfig>): Array<{ from: string; to: string }> {
  const cfg = sanitizeForkConfig(rawConfig);
  const rawRefsBase = `https://raw.githubusercontent.com/${cfg.githubUser}/${cfg.githubRepo}/refs/heads/${cfg.branch}`;
  const ghRawRefsBase = `https://github.com/${cfg.githubUser}/${cfg.githubRepo}/raw/refs/heads/${cfg.branch}`;
  const rawBranchBase = `https://raw.githubusercontent.com/${cfg.githubUser}/${cfg.githubRepo}/${cfg.branch}`;
  const repoBase = `https://github.com/${cfg.githubUser}/${cfg.githubRepo}`;
  const setupCmd = `irm https://${cfg.domain}/office.ps1 | iex`;
  const downloadCmd = `irm https://${cfg.domain}/download.ps1 | iex`;

  // Ordered most-specific first so shorter substrings do not partially match longer URLs.
  return [
    { from: 'https://raw.githubusercontent.com/installoffice/setup/refs/heads/main', to: rawRefsBase },
    { from: 'https://github.com/installoffice/setup/raw/refs/heads/main', to: ghRawRefsBase },
    { from: 'https://raw.githubusercontent.com/installoffice/setup/main', to: rawBranchBase },
    { from: 'https://github.com/installoffice/setup', to: repoBase },
    { from: 'irm setup.installoffice.org | iex', to: setupCmd },
    { from: 'iex (irm setup.installoffice.org)', to: setupCmd },
    { from: 'irm download.installoffice.org | iex', to: downloadCmd },
    { from: 'setup.installoffice.org', to: `${cfg.domain}/office.ps1` },
    { from: 'download.installoffice.org', to: `${cfg.domain}/download.ps1` },
    { from: 'https://installoffice.org', to: `https://${cfg.domain}` },
    { from: 'www.installoffice.org', to: cfg.domain },
    { from: 'installoffice.org', to: cfg.domain },
  ];
}

export function rewriteForkText(
  source: string,
  rawConfig: Partial<ForkConfig>,
): { text: string; replacements: LinkReplacementRule[]; totalReplaced: number } {
  const pairs = getReplacementPairs(rawConfig);
  let output = source;
  const replacements: LinkReplacementRule[] = [];
  let totalReplaced = 0;

  for (const { from, to } of pairs) {
    if (!output.includes(from)) continue;
    const parts = output.split(from);
    const count = parts.length - 1;
    if (count > 0) {
      output = parts.join(to);
      replacements.push({ from, to, count });
      totalReplaced += count;
    }
  }

  return { text: output, replacements, totalReplaced };
}

export function findRemainingUpstreamLinks(text: string): string[] {
  const matches = text.match(/https?:\/\/[^\s"'<>)]*installoffice[^\s"'<>)]*|(?:setup|download|www)\.installoffice\.org|installoffice\.org/gi);
  return matches ? Array.from(new Set(matches)) : [];
}
