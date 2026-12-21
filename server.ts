import express, { type Request, type Response } from 'express';
import path from 'path';
import fs from 'fs';
import { fileURLToPath } from 'url';
import { createServer as createViteServer } from 'vite';
import { DEFAULT_CONFIG, DEFAULT_CUSTOM_DOMAIN } from './src/data/officeCatalog';
import {
  buildRepositoryFiles,
  generateConfigurationXml,
  generateOfficePs1,
  normalizeBaseUrl,
  parseQueryParams,
  sanitizeConfig,
  validateConfig,
} from './src/utils/officeGenerator';
import {
  DEFAULT_FORK_CONFIG,
  rewriteForkText,
  sanitizeForkConfig,
} from './src/utils/forkRewriter';
import { buildZipBytes } from './src/utils/zipBuilder';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const FORK_ASSETS_DIR = path.resolve(__dirname, 'public', 'fork-assets');
const REPO_FILES_README = path.resolve(__dirname, 'repo', 'files', 'README.md');
const FORK_STATIC_FILES = new Map<string, { diskName: string; mime: string }>([
  ['configuration.xml', { diskName: 'configuration.xml', mime: 'application/xml; charset=utf-8' }],
  ['images.png', { diskName: 'images.png', mime: 'image/png' }],
  ['install_office.png', { diskName: 'install_office.png', mime: 'image/png' }],
]);

const PORT = Number(process.env.PORT) || 3000;
const IS_PROD = process.env.NODE_ENV === 'production';

function resolveBaseUrl(req: Request): string {
  const configured = process.env.APP_URL?.trim();
  if (configured && /^https?:\/\//i.test(configured)) {
    return normalizeBaseUrl(configured);
  }
  const host = req.get('x-forwarded-host') || req.get('host');
  const proto = req.get('x-forwarded-proto') || req.protocol || 'http';
  if (host && /^[a-zA-Z0-9.-]+(:\d+)?$/.test(host)) {
    const cleanProto = proto === 'https' ? 'https' : 'http';
    return normalizeBaseUrl(`${cleanProto}://${host}`);
  }
  return DEFAULT_CUSTOM_DOMAIN;
}

function sendPlainText(res: Response, body: string, filename?: string, contentType = 'text/plain; charset=utf-8'): void {
  res.setHeader('Content-Type', contentType);
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.setHeader('Cache-Control', 'no-store');
  if (filename) {
    const safeName = filename.replace(/[^a-zA-Z0-9._-]/g, '_');
    res.setHeader('Content-Disposition', `inline; filename="${safeName}"`);
  }
  res.status(200).send(body);
}

async function startServer(): Promise<void> {
  const app = express();
  app.disable('x-powered-by');
  app.use(express.json({ limit: '64kb' }));

  // Primary PowerShell deployment endpoints: irm <domain>/office.ps1 | iex
  const handleOfficeScript = (req: Request, res: Response): void => {
    const hasCustomQuery = Object.keys(req.query).some((k) =>
      ['edition', 'arch', 'lang', 'channel', 'mode', 'exclude', 'addons', 'display', 'removeMsi', 'updates', 'shared', 'source'].includes(k),
    );
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const baseUrl = resolveBaseUrl(req);
    const script = generateOfficePs1(config, baseUrl, !hasCustomQuery);
    sendPlainText(res, script, 'office.ps1');
  };

  app.get('/office.ps1', handleOfficeScript);
  app.get('/install.ps1', handleOfficeScript);

  // Downloadable XML configuration endpoint
  app.get('/api/config.xml', (req: Request, res: Response): void => {
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const xml = generateConfigurationXml(config);
    sendPlainText(res, xml, 'configuration.xml', 'application/xml; charset=utf-8');
  });

  // Validate configuration payload
  app.post('/api/validate', (req: Request, res: Response): void => {
    const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
    const config = sanitizeConfig(body);
    const issues = validateConfig(config);
    res.json({ config, issues, valid: !issues.some((i) => i.level === 'error') });
  });

  // Repository listing API
  app.get('/api/repo', (req: Request, res: Response): void => {
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const baseUrl = resolveBaseUrl(req);
    const files = buildRepositoryFiles(config, baseUrl);
    res.json({
      repository: 'janakcybercafe/office-setup',
      baseUrl,
      files: files.map(({ content: _content, ...meta }) => ({
        ...meta,
        rawUrl: `${baseUrl}/raw/${meta.path}`,
      })),
    });
  });

  // Fetch single repository file metadata + content (strict exact-match lookup)
  app.get('/api/repo/file', (req: Request, res: Response): void => {
    const requestedPath = typeof req.query.name === 'string' ? req.query.name.trim() : '';
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const baseUrl = resolveBaseUrl(req);
    const files = buildRepositoryFiles(config, baseUrl);
    const found = files.find((f) => f.path === requestedPath);
    if (!found) {
      res.status(404).json({ error: 'File not found in repository.' });
      return;
    }
    res.json(found);
  });

  // Raw file mirror endpoints for PowerShell / curl / browser inspection
  app.get(/^\/raw\/(.+)$/, (req: Request, res: Response): void => {
    const requestedPath = String(req.params[0] ?? '').replace(/^\/+/, '');
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const baseUrl = resolveBaseUrl(req);
    const files = buildRepositoryFiles(config, baseUrl);
    const found = files.find((f) => f.path === requestedPath);
    if (!found) {
      res.status(404).type('text/plain').send('404: File not found');
      return;
    }
    const contentType = found.language === 'xml' ? 'application/xml; charset=utf-8' : 'text/plain; charset=utf-8';
    sendPlainText(res, found.content, found.name, contentType);
  });

  // Full recreated repository ZIP bundle download
  app.get('/api/bundle.zip', (req: Request, res: Response): void => {
    const parsed = parseQueryParams(req.query as Record<string, unknown>);
    const config = sanitizeConfig({ ...DEFAULT_CONFIG, ...parsed });
    const customDomain = typeof req.query.host === 'string' ? normalizeBaseUrl(req.query.host) : resolveBaseUrl(req);
    const files = buildRepositoryFiles(config, customDomain);
    const zipBytes = buildZipBytes(
      files.map((file) => ({
        name: `janakcybercafe-office-setup/${file.path}`,
        content: file.content,
      })),
    );
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Content-Disposition', 'attachment; filename="janakcybercafe-office-setup.zip"');
    res.status(200).send(Buffer.from(zipBytes));
  });

  // Exact forked installoffice/setup endpoints with live link rewriting
  const readForkTemplate = (filename: string): string => {
    const safePath = path.resolve(FORK_ASSETS_DIR, filename);
    if (!safePath.startsWith(FORK_ASSETS_DIR + path.sep)) {
      throw new Error('Invalid template path');
    }
    return fs.readFileSync(safePath, 'utf8');
  };

  const getForkConfigFromReq = (req: Request) =>
    sanitizeForkConfig({
      domain: typeof req.query.domain === 'string' ? req.query.domain : DEFAULT_FORK_CONFIG.domain,
      githubUser: typeof req.query.ghUser === 'string' ? req.query.ghUser : DEFAULT_FORK_CONFIG.githubUser,
      githubRepo: typeof req.query.ghRepo === 'string' ? req.query.ghRepo : DEFAULT_FORK_CONFIG.githubRepo,
      branch: typeof req.query.branch === 'string' ? req.query.branch : DEFAULT_FORK_CONFIG.branch,
    });

  app.get('/fork/office.ps1', (req: Request, res: Response): void => {
    const cfg = getForkConfigFromReq(req);
    const { text } = rewriteForkText(readForkTemplate('office.upstream.ps1'), cfg);
    sendPlainText(res, text, 'office.ps1');
  });

  app.get('/fork/download.ps1', (req: Request, res: Response): void => {
    const cfg = getForkConfigFromReq(req);
    const { text } = rewriteForkText(readForkTemplate('download.upstream.ps1'), cfg);
    sendPlainText(res, text, 'download.ps1');
  });

  app.get('/fork/README.md', (req: Request, res: Response): void => {
    const cfg = getForkConfigFromReq(req);
    const { text } = rewriteForkText(readForkTemplate('README.upstream.md'), cfg);
    sendPlainText(res, text, 'README.md');
  });

  app.get('/fork/files/README.md', (_req: Request, res: Response): void => {
    if (!fs.existsSync(REPO_FILES_README)) {
      res.status(404).type('text/plain').send('404: File not found');
      return;
    }
    sendPlainText(res, fs.readFileSync(REPO_FILES_README, 'utf8'), 'README.md');
  });

  app.get('/fork/files/:name', (req: Request, res: Response): void => {
    const name = String(req.params.name ?? '');
    const entry = FORK_STATIC_FILES.get(name);
    if (!entry) {
      res.status(404).type('text/plain').send('404: File not found');
      return;
    }
    const target = path.resolve(FORK_ASSETS_DIR, entry.diskName);
    if (!target.startsWith(FORK_ASSETS_DIR + path.sep) || !fs.existsSync(target)) {
      res.status(404).type('text/plain').send('404: File not found');
      return;
    }
    res.setHeader('Content-Type', entry.mime);
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.status(200).send(fs.readFileSync(target));
  });

  app.get('/api/fork/bundle.zip', (req: Request, res: Response): void => {
    const cfg = getForkConfigFromReq(req);
    const officePs1 = rewriteForkText(readForkTemplate('office.upstream.ps1'), cfg).text;
    const downloadPs1 = rewriteForkText(readForkTemplate('download.upstream.ps1'), cfg).text;
    const readmeMd = rewriteForkText(readForkTemplate('README.upstream.md'), cfg).text;
    const filesReadme = fs.existsSync(REPO_FILES_README) ? fs.readFileSync(REPO_FILES_README, 'utf8') : '';

    const root = `${cfg.githubRepo}`;
    const entries: Array<{ name: string; content: string | Uint8Array }> = [
      { name: `${root}/README.md`, content: readmeMd },
      { name: `${root}/office.ps1`, content: officePs1 },
      { name: `${root}/download.ps1`, content: downloadPs1 },
      { name: `${root}/files/configuration.xml`, content: readForkTemplate('configuration.xml') },
      { name: `${root}/files/README.md`, content: filesReadme },
      {
        name: `${root}/files/images.png`,
        content: new Uint8Array(fs.readFileSync(path.resolve(FORK_ASSETS_DIR, 'images.png'))),
      },
      {
        name: `${root}/files/install_office.png`,
        content: new Uint8Array(fs.readFileSync(path.resolve(FORK_ASSETS_DIR, 'install_office.png'))),
      },
    ];

    const zipBytes = buildZipBytes(entries);
    res.setHeader('Content-Type', 'application/zip');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Content-Disposition', `attachment; filename="${cfg.githubRepo}-fork.zip"`);
    res.status(200).send(Buffer.from(zipBytes));
  });

  if (IS_PROD) {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get(/^(?!\/api\/|\/raw\/|\/fork\/|\/office\.ps1$|\/install\.ps1$).*/, (_req: Request, res: Response) => {
      const indexFile = path.join(distDir, 'index.html');
      if (fs.existsSync(indexFile)) {
        res.sendFile(indexFile);
      } else {
        res.status(404).send('Build output not found. Run npm run build.');
      }
    });
  } else {
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    console.log(`Janak Cyber Cafe Office Setup running on http://0.0.0.0:${PORT}`);
  });
}

startServer().catch((err) => {
  console.error('Failed to start server:', err);
  process.exit(1);
});
