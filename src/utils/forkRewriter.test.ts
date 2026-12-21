import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import {
  DEFAULT_FORK_CONFIG,
  findRemainingUpstreamLinks,
  rewriteForkText,
  sanitizeForkConfig,
} from './forkRewriter';

test('sanitizeForkConfig strips protocols, paths, and unsafe chars', () => {
  const cfg = sanitizeForkConfig({
    domain: 'https://Janakcybercafe.com/some/path',
    githubUser: 'my-user',
    githubRepo: 'my-office.git',
    branch: 'main',
  });
  assert.equal(cfg.domain, 'Janakcybercafe.com');
  assert.equal(cfg.githubUser, 'my-user');
  assert.equal(cfg.githubRepo, 'my-office');
  assert.equal(cfg.branch, 'main');

  const fallback = sanitizeForkConfig({
    domain: 'javascript:alert(1)',
    githubUser: '../evil',
    branch: '../../secret',
  });
  assert.equal(fallback.domain, DEFAULT_FORK_CONFIG.domain);
  assert.equal(fallback.githubUser, DEFAULT_FORK_CONFIG.githubUser);
  assert.equal(fallback.branch, DEFAULT_FORK_CONFIG.branch);
});

test('rewriteForkText replaces every upstream link in actual office.ps1', () => {
  const upstream = fs.readFileSync('public/fork-assets/office.upstream.ps1', 'utf8');
  const { text, totalReplaced } = rewriteForkText(upstream, {
    domain: 'janakcybercafe.com',
    githubUser: 'myuser',
    githubRepo: 'office-fork',
    branch: 'main',
  });
  assert.ok(totalReplaced >= 7, `Expected >= 7 replacements in office.ps1, got ${totalReplaced}`);
  assert.deepEqual(findRemainingUpstreamLinks(text), []);
  assert.match(text, /irm https:\/\/janakcybercafe\.com\/office\.ps1 \| iex/);
  assert.match(text, /https:\/\/github\.com\/myuser\/office-fork\/raw\/refs\/heads\/main\/files\/setup\.exe/);
  assert.match(text, /https:\/\/raw\.githubusercontent\.com\/myuser\/office-fork\/refs\/heads\/main\/files\/configuration\.xml/);
  // Preserves official Microsoft link
  assert.match(text, /https:\/\/aka\.ms\/SaRA_EnterpriseVersionFiles/);
});

test('rewriteForkText replaces every upstream link in actual download.ps1', () => {
  const upstream = fs.readFileSync('public/fork-assets/download.upstream.ps1', 'utf8');
  const { text, totalReplaced } = rewriteForkText(upstream, {
    domain: 'janakcybercafe.com',
    githubUser: 'myuser',
    githubRepo: 'office-fork',
    branch: 'dev',
  });
  assert.ok(totalReplaced >= 8, `Expected >= 8 replacements in download.ps1, got ${totalReplaced}`);
  assert.deepEqual(findRemainingUpstreamLinks(text), []);
  assert.match(text, /irm https:\/\/janakcybercafe\.com\/download\.ps1 \| iex/);
  assert.match(text, /https:\/\/janakcybercafe\.com/);
  assert.match(text, /https:\/\/github\.com\/myuser\/office-fork\/raw\/refs\/heads\/dev\/files\/bin2013\.exe/);
  assert.match(text, /https:\/\/raw\.githubusercontent\.com\/myuser\/office-fork\/refs\/heads\/dev\/files\/images\.png/);
});

test('repo/ committed fork files point to janakcybercafe/MsOffice with zero upstream links', () => {
  for (const p of ['repo/office.ps1', 'repo/download.ps1', 'repo/README.md']) {
    const content = fs.readFileSync(p, 'utf8');
    assert.deepEqual(findRemainingUpstreamLinks(content), [], `Found leftover link in ${p}`);
    assert.match(content, /janakcybercafe\/MsOffice/, `Expected janakcybercafe/MsOffice in ${p}`);
  }
});
