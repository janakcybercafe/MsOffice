import {
  DEFAULT_CONFIG,
  DeploymentConfig,
  OFFICE_ADDONS,
  OFFICE_APPS,
  OFFICE_LANGUAGES,
  OFFICE_SUITES,
  OFFICIAL_ODT_PAGE,
  OfficeSuite,
  UPDATE_CHANNELS,
  ActionMode,
  Architecture,
  DisplayLevel,
} from '../data/officeCatalog';

export interface ConfigValidationIssue {
  level: 'warning' | 'error';
  message: string;
}

export interface RepoFile {
  path: string;
  folder: string;
  name: string;
  language: 'powershell' | 'xml' | 'markdown' | 'text';
  description: string;
  content: string;
}

const SUITE_MAP = new Map<string, OfficeSuite>(
  [...OFFICE_SUITES, ...OFFICE_ADDONS].map((suite) => [suite.id, suite]),
);
const APP_IDS = new Set(OFFICE_APPS.map((a) => a.id));
const LANG_IDS = new Set(OFFICE_LANGUAGES.map((l) => l.id));
const CHANNEL_IDS = new Set(UPDATE_CHANNELS.map((c) => c.id));
const MODES = new Set<ActionMode>(['install', 'download', 'local', 'xml', 'uninstall']);
const ARCHES = new Set<Architecture>(['64', '32']);
const DISPLAY_LEVELS = new Set<DisplayLevel>(['Full', 'None']);
const PIDKEY_REGEX = /^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$/;

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Escapes arbitrary strings for safe embedding inside PowerShell single-quoted literals.
 * Also strips CR/LF and null bytes to prevent multiline breaking.
 */
export function escapePsSingleQuoted(value: string): string {
  return value.replace(/[\r\n\0]/g, ' ').replace(/'/g, "''").trim();
}

export function normalizeBaseUrl(raw: string): string {
  const trimmed = raw.trim().replace(/\/+$/, '');
  if (/^https?:\/\/[a-zA-Z0-9.-]+(:\d+)?(\/[a-zA-Z0-9._~:/?#[\]@!$&'()*+,;=-]*)?$/.test(trimmed)) {
    return trimmed;
  }
  return 'https://janakcybercafe.com';
}

export function getSuiteById(id: string): OfficeSuite | undefined {
  return SUITE_MAP.get(id);
}

export function sanitizeConfig(partial: Partial<DeploymentConfig>): DeploymentConfig {
  const edition = partial.edition && OFFICE_SUITES.some((s) => s.id === partial.edition)
    ? partial.edition
    : DEFAULT_CONFIG.edition;
  const suite = getSuiteById(edition) ?? OFFICE_SUITES[0];

  const arch: Architecture = partial.arch && ARCHES.has(partial.arch) ? partial.arch : DEFAULT_CONFIG.arch;
  const language = partial.language && LANG_IDS.has(partial.language) ? partial.language : DEFAULT_CONFIG.language;
  const channel = partial.channel && CHANNEL_IDS.has(partial.channel) && suite.allowedChannels.includes(partial.channel)
    ? partial.channel
    : suite.defaultChannel;
  const mode: ActionMode = partial.mode && MODES.has(partial.mode) ? partial.mode : DEFAULT_CONFIG.mode;
  const displayLevel: DisplayLevel = partial.displayLevel && DISPLAY_LEVELS.has(partial.displayLevel)
    ? partial.displayLevel
    : DEFAULT_CONFIG.displayLevel;

  const excludeApps = Array.isArray(partial.excludeApps)
    ? Array.from(new Set(partial.excludeApps.filter((id) => APP_IDS.has(id))))
    : [...DEFAULT_CONFIG.excludeApps];

  const addonSet = new Set(OFFICE_ADDONS.map((a) => a.id));
  const addons = Array.isArray(partial.addons)
    ? Array.from(new Set(partial.addons.filter((id) => addonSet.has(id))))
    : [];

  const sourcePath = typeof partial.sourcePath === 'string'
    ? partial.sourcePath.replace(/[\r\n\0"<>|]/g, '').trim().slice(0, 180)
    : '';

  const pidKey = typeof partial.pidKey === 'string'
    ? partial.pidKey.toUpperCase().replace(/[^A-Z0-9-]/g, '').trim().slice(0, 29)
    : '';

  const brandName = typeof partial.brandName === 'string' && partial.brandName.trim()
    ? partial.brandName.replace(/[\r\n\0]/g, ' ').trim().slice(0, 60)
    : DEFAULT_CONFIG.brandName;

  return {
    edition,
    arch,
    language,
    channel,
    mode,
    excludeApps,
    addons,
    displayLevel,
    acceptEula: typeof partial.acceptEula === 'boolean' ? partial.acceptEula : DEFAULT_CONFIG.acceptEula,
    removeMsi: typeof partial.removeMsi === 'boolean' ? partial.removeMsi : DEFAULT_CONFIG.removeMsi,
    updatesEnabled: typeof partial.updatesEnabled === 'boolean' ? partial.updatesEnabled : DEFAULT_CONFIG.updatesEnabled,
    sharedComputerLicensing:
      typeof partial.sharedComputerLicensing === 'boolean' ? partial.sharedComputerLicensing : false,
    sourcePath,
    pidKey,
    brandName,
  };
}

export function validateConfig(config: DeploymentConfig): ConfigValidationIssue[] {
  const issues: ConfigValidationIssue[] = [];
  const suite = getSuiteById(config.edition);

  if (!suite) {
    issues.push({ level: 'error', message: `Unknown product edition: ${config.edition}` });
    return issues;
  }

  if (config.mode !== 'uninstall') {
    if (!suite.allowedChannels.includes(config.channel)) {
      issues.push({
        level: 'error',
        message: `${suite.shortName} requires channel ${suite.defaultChannel} (currently ${config.channel}).`,
      });
    }

    const coreApps = ['Word', 'Excel', 'PowerPoint', 'Outlook', 'OneNote', 'Access', 'Publisher'];
    const remainingCore = coreApps.filter((app) => !config.excludeApps.includes(app));
    if (remainingCore.length === 0) {
      issues.push({
        level: 'error',
        message: 'All core Office applications are excluded. Keep at least one app selected.',
      });
    }

    for (const addonId of config.addons) {
      const addon = getSuiteById(addonId);
      if (addon && !addon.allowedChannels.includes(config.channel)) {
        issues.push({
          level: 'warning',
          message: `Add-on ${addon.shortName} uses ${addon.defaultChannel}, which may conflict with ${config.channel}.`,
        });
      }
    }

    if (config.pidKey && !PIDKEY_REGEX.test(config.pidKey)) {
      issues.push({
        level: 'error',
        message: 'Product key format must match XXXXX-XXXXX-XXXXX-XXXXX-XXXXX (or leave empty).',
      });
    }

    if (config.mode === 'local' && !config.sourcePath) {
      issues.push({
        level: 'warning',
        message: 'No offline SourcePath set; setup.exe will look inside the current working directory.',
      });
    }
  }

  if (suite.family === '2016' && config.mode !== 'uninstall') {
    issues.push({
      level: 'warning',
      message: 'Office 2016 mainstream support has ended; consider Microsoft 365 or Office LTSC 2024.',
    });
  }

  if (config.sharedComputerLicensing && suite.id !== 'O365ProPlusRetail' && suite.id !== 'O365EduCloudRetail') {
    issues.push({
      level: 'warning',
      message: 'Shared Computer Activation is primarily supported on Microsoft 365 Apps for enterprise/education.',
    });
  }

  return issues;
}

export function generateUninstallXml(): string {
  return [
    '<Configuration>',
    '  <Remove All="TRUE" />',
    '  <RemoveMSI />',
    '  <Display Level="Full" AcceptEULA="TRUE" />',
    '  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />',
    '</Configuration>',
  ].join('\n');
}

export function generateConfigurationXml(rawConfig: DeploymentConfig): string {
  const config = sanitizeConfig(rawConfig);

  if (config.mode === 'uninstall') {
    return generateUninstallXml();
  }

  const addAttrs: string[] = [
    `OfficeClientEdition="${escapeXml(config.arch)}"`,
    `Channel="${escapeXml(config.channel)}"`,
  ];

  if (config.sourcePath) {
    addAttrs.push(`SourcePath="${escapeXml(config.sourcePath)}"`);
  }

  const lines: string[] = [
    '<?xml version="1.0" encoding="utf-8"?>',
    `<!-- Generated by ${escapeXml(config.brandName)} Office Deployment Portal -->`,
    '<Configuration>',
    `  <Add ${addAttrs.join(' ')}>`,
  ];

  const pidKeyAttr = config.pidKey && PIDKEY_REGEX.test(config.pidKey)
    ? ` PIDKEY="${escapeXml(config.pidKey)}"`
    : '';

  lines.push(`    <Product ID="${escapeXml(config.edition)}"${pidKeyAttr}>`);
  lines.push(`      <Language ID="${escapeXml(config.language)}" />`);

  for (const appId of config.excludeApps) {
    lines.push(`      <ExcludeApp ID="${escapeXml(appId)}" />`);
  }

  lines.push('    </Product>');

  for (const addonId of config.addons) {
    lines.push(`    <Product ID="${escapeXml(addonId)}">`);
    lines.push(`      <Language ID="${escapeXml(config.language)}" />`);
    lines.push('    </Product>');
  }

  lines.push('  </Add>');

  if (config.removeMsi) {
    lines.push('  <RemoveMSI />');
  }

  lines.push(`  <Updates Enabled="${config.updatesEnabled ? 'TRUE' : 'FALSE'}" />`);
  lines.push(`  <Display Level="${escapeXml(config.displayLevel)}" AcceptEULA="${config.acceptEula ? 'TRUE' : 'FALSE'}" />`);
  lines.push('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />');

  if (config.sharedComputerLicensing) {
    lines.push('  <Property Name="SharedComputerLicensing" Value="1" />');
  }

  lines.push('</Configuration>');
  return lines.join('\n');
}

export function buildQueryString(config: DeploymentConfig, includeDefaults = false): string {
  const params = new URLSearchParams();
  if (includeDefaults || config.edition !== DEFAULT_CONFIG.edition) {
    params.set('edition', config.edition);
  }
  if (includeDefaults || config.arch !== DEFAULT_CONFIG.arch) {
    params.set('arch', config.arch);
  }
  if (includeDefaults || config.language !== DEFAULT_CONFIG.language) {
    params.set('lang', config.language);
  }
  if (includeDefaults || config.channel !== DEFAULT_CONFIG.channel) {
    params.set('channel', config.channel);
  }
  if (includeDefaults || config.mode !== DEFAULT_CONFIG.mode) {
    params.set('mode', config.mode);
  }
  const sortedExclude = [...config.excludeApps].sort().join(',');
  const defaultExclude = [...DEFAULT_CONFIG.excludeApps].sort().join(',');
  if (includeDefaults || sortedExclude !== defaultExclude) {
    params.set('exclude', sortedExclude || 'none');
  }
  if (config.addons.length > 0) {
    params.set('addons', [...config.addons].sort().join(','));
  }
  if (config.displayLevel !== DEFAULT_CONFIG.displayLevel) {
    params.set('display', config.displayLevel);
  }
  if (!config.removeMsi) {
    params.set('removeMsi', '0');
  }
  if (!config.updatesEnabled) {
    params.set('updates', '0');
  }
  if (config.sharedComputerLicensing) {
    params.set('shared', '1');
  }
  if (config.sourcePath) {
    params.set('source', config.sourcePath);
  }
  return params.toString();
}

export function parseQueryParams(query: Record<string, unknown>): Partial<DeploymentConfig> {
  const getStr = (key: string): string | undefined => {
    const val = query[key];
    return typeof val === 'string' ? val : undefined;
  };

  const result: Partial<DeploymentConfig> = {};
  const edition = getStr('edition');
  if (edition) result.edition = edition;

  const arch = getStr('arch');
  if (arch === '64' || arch === '32') result.arch = arch;

  const lang = getStr('lang');
  if (lang) result.language = lang;

  const channel = getStr('channel');
  if (channel) result.channel = channel;

  const mode = getStr('mode');
  if (mode && MODES.has(mode as ActionMode)) result.mode = mode as ActionMode;

  const exclude = getStr('exclude');
  if (exclude !== undefined) {
    result.excludeApps = exclude === 'none' || exclude === ''
      ? []
      : exclude.split(',').map((s) => s.trim()).filter(Boolean);
  }

  const addons = getStr('addons');
  if (addons !== undefined) {
    result.addons = addons ? addons.split(',').map((s) => s.trim()).filter(Boolean) : [];
  }

  const display = getStr('display');
  if (display === 'Full' || display === 'None') result.displayLevel = display;

  if (getStr('removeMsi') === '0') result.removeMsi = false;
  if (getStr('removeMsi') === '1') result.removeMsi = true;
  if (getStr('updates') === '0') result.updatesEnabled = false;
  if (getStr('updates') === '1') result.updatesEnabled = true;
  if (getStr('shared') === '1') result.sharedComputerLicensing = true;

  const source = getStr('source');
  if (source !== undefined) result.sourcePath = source;

  return result;
}

export function generateIrmCommand(baseUrl: string, config?: DeploymentConfig, customized = false): string {
  const cleanBase = normalizeBaseUrl(baseUrl);
  if (!customized || !config) {
    return `irm ${cleanBase}/office.ps1 | iex`;
  }
  const qs = buildQueryString(config, false);
  const url = qs ? `${cleanBase}/office.ps1?${qs}` : `${cleanBase}/office.ps1`;
  return `irm "${url}" | iex`;
}

export function generateSetupCmd(config: DeploymentConfig): string {
  const safePath = config.sourcePath ? `"${config.sourcePath}\\configuration.xml"` : 'configuration.xml';
  switch (config.mode) {
    case 'download':
      return `.\\setup.exe /download ${safePath}`;
    case 'local':
      return `.\\setup.exe /configure ${safePath}`;
    case 'xml':
      return `# Save configuration.xml alongside setup.exe, then run:\n.\\setup.exe /configure configuration.xml`;
    case 'uninstall':
      return `.\\setup.exe /configure uninstall.xml`;
    default:
      return `.\\setup.exe /configure configuration.xml`;
  }
}

export function generateDownloadOdtScript(brandName = 'Janak Cyber Cafe'): string {
  const safeBrand = escapePsSingleQuoted(brandName);
  return `<#
.SYNOPSIS
  Downloads and verifies Microsoft's official Office Deployment Tool (ODT).
.DESCRIPTION
  Part of the ${safeBrand} Office Setup suite. Always downloads setup.exe directly
  from Microsoft's official Download Center (ID 49117) and checks its digital signature.
#>
[CmdletBinding()]
param(
    [string]$OutDir = (Join-Path $env:TEMP 'JanakOfficeODT'),
    [switch]$SkipSignatureCheck
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

if (-not (Test-Path -LiteralPath $OutDir)) {
    New-Item -ItemType Directory -Path $OutDir -Force | Out-Null
}

$odtPage = '${OFFICIAL_ODT_PAGE}'
Write-Host "Querying official Microsoft Download Center for latest ODT..." -ForegroundColor Cyan

$response = Invoke-WebRequest -Uri $odtPage -UseBasicParsing -TimeoutSec 30
$match = [regex]::Match(
    $response.Content,
    'https://download\.microsoft\.com/download/[^"''\s<>]+officedeploymenttool[^"''\s<>]*\.exe',
    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
)

if (-not $match.Success) {
    throw "Could not locate the latest ODT executable link on Microsoft Download Center. Please visit: $odtPage"
}

$odtUrl = $match.Value
$installerPath = Join-Path $OutDir 'officedeploymenttool.exe'
$setupExe = Join-Path $OutDir 'setup.exe'

Write-Host "Downloading ODT from Microsoft CDN:" -ForegroundColor Cyan
Write-Host "  $odtUrl" -ForegroundColor DarkGray
Invoke-WebRequest -Uri $odtUrl -OutFile $installerPath -UseBasicParsing

Write-Host "Extracting setup.exe..." -ForegroundColor Cyan
$extractProc = Start-Process -FilePath $installerPath -ArgumentList "/quiet /extract:\`"$OutDir\`"" -Wait -PassThru
if ($extractProc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $setupExe)) {
    throw "ODT extraction failed with exit code $($extractProc.ExitCode)."
}

if (-not $SkipSignatureCheck) {
    $sig = Get-AuthenticodeSignature -FilePath $setupExe
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') {
        throw "Signature verification failed for setup.exe ($($sig.Status)). Aborting for safety."
    }
    Write-Host "Verified Authenticode signature: Microsoft Corporation" -ForegroundColor Green
}

Write-Host "Ready: $setupExe" -ForegroundColor Green
return $setupExe
`;
}

export function generateUninstallScript(brandName = 'Janak Cyber Cafe'): string {
  const safeBrand = escapePsSingleQuoted(brandName);
  const uninstallXml = generateUninstallXml();
  return `<#
.SYNOPSIS
  Removes installed Microsoft Office (Click-to-Run and MSI) suites cleanly.
.DESCRIPTION
  Part of the ${safeBrand} Office Setup suite. Uses Microsoft's official ODT setup.exe
  with <Remove All="TRUE" /> and <RemoveMSI />. Does not modify licenses or system security.
#>
[CmdletBinding()]
param(
    [string]$WorkDir = (Join-Path $env:TEMP 'JanakOfficeUninstall')
)

$ErrorActionPreference = 'Stop'

# Ensure Administrator privileges
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Warning "Administrator privileges are required to uninstall Microsoft Office. Please run PowerShell as Administrator."
    exit 1
}

if (-not (Test-Path -LiteralPath $WorkDir)) {
    New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
}

$xmlPath = Join-Path $WorkDir 'uninstall.xml'
$xmlContent = @'
${uninstallXml}
'@
Set-Content -LiteralPath $xmlPath -Value $xmlContent -Encoding UTF8

$odtPage = '${OFFICIAL_ODT_PAGE}'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
Write-Host "Fetching official Microsoft ODT setup.exe..." -ForegroundColor Cyan
$response = Invoke-WebRequest -Uri $odtPage -UseBasicParsing -TimeoutSec 30
$match = [regex]::Match(
    $response.Content,
    'https://download\.microsoft\.com/download/[^"''\s<>]+officedeploymenttool[^"''\s<>]*\.exe',
    [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
)
if (-not $match.Success) {
    throw "Unable to locate ODT download URL. Download manually from $odtPage"
}

$installerPath = Join-Path $WorkDir 'officedeploymenttool.exe'
$setupExe = Join-Path $WorkDir 'setup.exe'
Invoke-WebRequest -Uri $match.Value -OutFile $installerPath -UseBasicParsing
Start-Process -FilePath $installerPath -ArgumentList "/quiet /extract:\`"$WorkDir\`"" -Wait

$sig = Get-AuthenticodeSignature -FilePath $setupExe
if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') {
    throw "Signature check failed for setup.exe ($($sig.Status))."
}

Write-Warning "This will close running Office apps and uninstall all Microsoft Office suites on this PC."
$confirm = Read-Host "Type YES to continue"
if ($confirm -ne 'YES') {
    Write-Host "Cancelled by user." -ForegroundColor Yellow
    exit 0
}

Write-Host "Running Office uninstall via setup.exe..." -ForegroundColor Cyan
$proc = Start-Process -FilePath $setupExe -ArgumentList "/configure \`"$xmlPath\`"" -Wait -PassThru
Write-Host "Uninstall finished with exit code: $($proc.ExitCode)" -ForegroundColor Green
`;
}

export function generateOfficePs1(rawConfig?: Partial<DeploymentConfig>, baseUrl = 'https://janakcybercafe.com', interactiveDefault = true): string {
  const config = sanitizeConfig(rawConfig ?? DEFAULT_CONFIG);
  const safeBrand = escapePsSingleQuoted(config.brandName);
  const cleanBase = normalizeBaseUrl(baseUrl);
  const safeExcludeArray = config.excludeApps.map((app) => `'${escapePsSingleQuoted(app)}'`).join(', ');
  const safeAddonsArray = config.addons.map((addon) => `'${escapePsSingleQuoted(addon)}'`).join(', ');
  const safeSource = escapePsSingleQuoted(config.sourcePath);
  const preconfiguredFlag = interactiveDefault ? '$false' : '$true';

  const suiteListLines = OFFICE_SUITES.map(
    (s, i) => `    @{ Index = ${i + 1}; Id = '${s.id}'; Label = '${escapePsSingleQuoted(s.name)}'; Channel = '${s.defaultChannel}'; License = '${s.licenseType}' }`,
  ).join('\n');

  const langListLines = OFFICE_LANGUAGES.map(
    (l, i) => `    @{ Index = ${i + 1}; Id = '${l.id}'; Label = '${escapePsSingleQuoted(l.label)}' }`,
  ).join('\n');

  return `<#
.SYNOPSIS
  ${safeBrand} — Official Microsoft Office Deployment Script (ODT Wrapper)
.DESCRIPTION
  Downloads Microsoft's official Office Deployment Tool (setup.exe) from Microsoft's
  Download Center (ID 49117), verifies its Authenticode digital signature, builds a
  valid configuration.xml file, and downloads/installs/removes Microsoft 365 or Office
  2016-2024 directly from Microsoft's official CDN.

  This script contains NO activators, cracks, or license bypass tools. A valid
  Microsoft 365 subscription, retail key, or volume license (KMS/MAK) is required.

.HOST
  ${cleanBase}/office.ps1

.EXAMPLE
  irm ${cleanBase}/office.ps1 | iex
.EXAMPLE
  & ([scriptblock]::Create((irm ${cleanBase}/office.ps1))) -Edition ProPlus2024Volume -Architecture 64 -Language en-us -Mode install
#>
[CmdletBinding()]
param(
    [ValidateSet('install', 'download', 'local', 'xml', 'uninstall')]
    [string]$Mode = '${config.mode}',

    [string]$Edition = '${config.edition}',

    [ValidateSet('64', '32')]
    [string]$Architecture = '${config.arch}',

    [string]$Language = '${config.language}',

    [string]$Channel = '${config.channel}',

    [string[]]$ExcludeApps = @(${safeExcludeArray}),

    [string[]]$Addons = @(${safeAddonsArray}),

    [ValidateSet('Full', 'None')]
    [string]$DisplayLevel = '${config.displayLevel}',

    [bool]$RemoveMSI = $${config.removeMsi ? 'true' : 'false'},

    [bool]$UpdatesEnabled = $${config.updatesEnabled ? 'true' : 'false'},

    [bool]$SharedComputerLicensing = $${config.sharedComputerLicensing ? 'true' : 'false'},

    [string]$SourcePath = '${safeSource}',

    [string]$WorkDir = (Join-Path $env:TEMP 'JanakOfficeSetup'),

    [switch]$NonInteractive
)

$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

$BrandName = '${safeBrand}'
$OdtDownloadPage = '${OFFICIAL_ODT_PAGE}'
$UsePreset = ${preconfiguredFlag} -or $NonInteractive.IsPresent -or $PSBoundParameters.Count -gt 0

function Show-Banner {
    Clear-Host
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host "   $BrandName - Microsoft Office Setup (ODT)" -ForegroundColor White
    Write-Host "   Official Microsoft CDN | PowerShell Deployment Utility" -ForegroundColor DarkGray
    Write-Host "================================================================" -ForegroundColor Cyan
    Write-Host ""
}

function Test-IsAdministrator {
    $identity = [Security.Principal.WindowsIdentity]::GetCurrent()
    $principal = New-Object Security.Principal.WindowsPrincipal($identity)
    return $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Escape-XmlAttribute {
    param([string]$Value)
    return [System.Security.SecurityElement]::Escape($Value)
}

function Get-OfficialOdt {
    param([string]$TargetDir)

    if (-not (Test-Path -LiteralPath $TargetDir)) {
        New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
    }

    $setupExe = Join-Path $TargetDir 'setup.exe'
    if (Test-Path -LiteralPath $setupExe) {
        $existingSig = Get-AuthenticodeSignature -FilePath $setupExe
        if ($existingSig.Status -eq 'Valid' -and $existingSig.SignerCertificate.Subject -match 'Microsoft Corporation') {
            Write-Host "[OK] Using verified cached setup.exe" -ForegroundColor Green
            return $setupExe
        }
    }

    Write-Host "[1/3] Fetching latest Office Deployment Tool link from Microsoft..." -ForegroundColor Cyan
    $page = Invoke-WebRequest -Uri $OdtDownloadPage -UseBasicParsing -TimeoutSec 30
    $match = [regex]::Match(
        $page.Content,
        'https://download\.microsoft\.com/download/[^"''\s<>]+officedeploymenttool[^"''\s<>]*\.exe',
        [System.Text.RegularExpressions.RegexOptions]::IgnoreCase
    )

    if (-not $match.Success) {
        throw "Could not resolve the official Microsoft ODT link. Download manually from: $OdtDownloadPage"
    }

    $odtExe = Join-Path $TargetDir 'officedeploymenttool.exe'
    Write-Host "[2/3] Downloading official ODT installer..." -ForegroundColor Cyan
    Invoke-WebRequest -Uri $match.Value -OutFile $odtExe -UseBasicParsing

    Write-Host "[3/3] Extracting and verifying Microsoft signature..." -ForegroundColor Cyan
    $proc = Start-Process -FilePath $odtExe -ArgumentList "/quiet /extract:\`"$TargetDir\`"" -Wait -PassThru
    if ($proc.ExitCode -ne 0 -or -not (Test-Path -LiteralPath $setupExe)) {
        throw "Failed to extract setup.exe (exit code $($proc.ExitCode))."
    }

    $sig = Get-AuthenticodeSignature -FilePath $setupExe
    if ($sig.Status -ne 'Valid' -or $sig.SignerCertificate.Subject -notmatch 'Microsoft Corporation') {
        throw "Authenticode signature verification failed ($($sig.Status)). Aborting for your safety."
    }

    Write-Host "[OK] Verified Microsoft Corporation signature on setup.exe" -ForegroundColor Green
    return $setupExe
}

function Build-ConfigurationXml {
    param(
        [string]$SelectedMode,
        [string]$SelectedEdition,
        [string]$SelectedArch,
        [string]$SelectedLang,
        [string]$SelectedChannel,
        [string[]]$Excluded,
        [string[]]$ExtraAddons,
        [string]$Display,
        [bool]$DoRemoveMsi,
        [bool]$EnableUpdates,
        [bool]$EnableShared,
        [string]$OfflineSource,
        [string]$ProductKey
    )

    if ($SelectedMode -eq 'uninstall') {
        return @'
<Configuration>
  <Remove All="TRUE" />
  <RemoveMSI />
  <Display Level="Full" AcceptEULA="TRUE" />
  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />
</Configuration>
'@
    }

    $srcAttr = if ($OfflineSource) { " SourcePath=""$(Escape-XmlAttribute $OfflineSource)""" } else { '' }
    $pidAttr = if ($ProductKey -match '^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$') { " PIDKEY=""$(Escape-XmlAttribute $ProductKey)""" } else { '' }

    $xml = New-Object System.Text.StringBuilder
    [void]$xml.AppendLine('<?xml version="1.0" encoding="utf-8"?>')
    [void]$xml.AppendLine("<!-- Generated by $(Escape-XmlAttribute $BrandName) Office Setup -->")
    [void]$xml.AppendLine('<Configuration>')
    [void]$xml.AppendLine("  <Add OfficeClientEdition=""$(Escape-XmlAttribute $SelectedArch)"" Channel=""$(Escape-XmlAttribute $SelectedChannel)""$srcAttr>")
    [void]$xml.AppendLine("    <Product ID=""$(Escape-XmlAttribute $SelectedEdition)""$pidAttr>")
    [void]$xml.AppendLine("      <Language ID=""$(Escape-XmlAttribute $SelectedLang)"" />")

    foreach ($app in $Excluded) {
        if ($app) {
            [void]$xml.AppendLine("      <ExcludeApp ID=""$(Escape-XmlAttribute $app)"" />")
        }
    }

    [void]$xml.AppendLine('    </Product>')

    foreach ($addon in $ExtraAddons) {
        if ($addon) {
            [void]$xml.AppendLine("    <Product ID=""$(Escape-XmlAttribute $addon)"">")
            [void]$xml.AppendLine("      <Language ID=""$(Escape-XmlAttribute $SelectedLang)"" />")
            [void]$xml.AppendLine('    </Product>')
        }
    }

    [void]$xml.AppendLine('  </Add>')
    if ($DoRemoveMsi) { [void]$xml.AppendLine('  <RemoveMSI />') }
    [void]$xml.AppendLine("  <Updates Enabled=""$(if ($EnableUpdates) { 'TRUE' } else { 'FALSE' })"" />")
    [void]$xml.AppendLine("  <Display Level=""$(Escape-XmlAttribute $Display)"" AcceptEULA=""TRUE"" />")
    [void]$xml.AppendLine('  <Property Name="FORCEAPPSHUTDOWN" Value="TRUE" />')
    if ($EnableShared) { [void]$xml.AppendLine('  <Property Name="SharedComputerLicensing" Value="1" />') }
    [void]$xml.AppendLine('</Configuration>')
    return $xml.ToString()
}

$Suites = @(
${suiteListLines}
)

$Languages = @(
${langListLines}
)

Show-Banner

$UserPidKey = ''

if (-not $UsePreset) {
    Write-Host "Select Action:" -ForegroundColor Cyan
    Write-Host "  1) Download & Install Online (Recommended)"
    Write-Host "  2) Download Offline Installation Files Only"
    Write-Host "  3) Install from Existing Local Offline Folder"
    Write-Host "  4) Save configuration.xml Only"
    Write-Host "  5) Clean Uninstall Existing Office"
    $actionChoice = Read-Host "Enter choice [1-5] (default 1)"
    switch ($actionChoice) {
        '2' { $Mode = 'download' }
        '3' { $Mode = 'local' }
        '4' { $Mode = 'xml' }
        '5' { $Mode = 'uninstall' }
        default { $Mode = 'install' }
    }

    if ($Mode -ne 'uninstall') {
        Write-Host ""
        Write-Host "Select Microsoft Office Edition:" -ForegroundColor Cyan
        foreach ($s in $Suites) {
            Write-Host ("  {0,2}) {1} [{2}]" -f $s.Index, $s.Label, $s.License)
        }
        $suiteChoice = Read-Host "Enter edition number (default 5 - Office 2024 LTSC ProPlus)"
        $selectedSuite = $Suites | Where-Object { "$($_.Index)" -eq $suiteChoice } | Select-Object -First 1
        if (-not $selectedSuite) {
            $selectedSuite = $Suites | Where-Object { $_.Id -eq 'ProPlus2024Volume' } | Select-Object -First 1
        }
        $Edition = $selectedSuite.Id
        $Channel = $selectedSuite.Channel

        Write-Host ""
        $archChoice = Read-Host "Architecture: [1] 64-bit (default)  [2] 32-bit"
        $Architecture = if ($archChoice -eq '2') { '32' } else { '64' }

        Write-Host ""
        Write-Host "Select Language:" -ForegroundColor Cyan
        foreach ($l in $Languages) {
            Write-Host ("  {0,2}) {1} ({2})" -f $l.Index, $l.Label, $l.Id)
        }
        $langChoice = Read-Host "Enter language number (default 1 - en-us)"
        $selectedLang = $Languages | Where-Object { "$($_.Index)" -eq $langChoice } | Select-Object -First 1
        if ($selectedLang) { $Language = $selectedLang.Id } else { $Language = 'en-us' }

        if ($Mode -eq 'local' -or $Mode -eq 'download') {
            $defaultOffline = Join-Path $env:USERPROFILE 'Desktop\\OfficeOffline'
            $inputPath = Read-Host "Folder path for offline files (default $defaultOffline)"
            $SourcePath = if ($inputPath) { $inputPath } else { $defaultOffline }
        }

        $optionalKey = Read-Host "Optional: Enter your own genuine MAK/Retail key (press Enter to skip)"
        if ($optionalKey -and $optionalKey.Trim().ToUpper() -match '^[A-Z0-9]{5}(-[A-Z0-9]{5}){4}$') {
            $UserPidKey = $optionalKey.Trim().ToUpper()
        }
    }
}

if (-not (Test-Path -LiteralPath $WorkDir)) {
    New-Item -ItemType Directory -Path $WorkDir -Force | Out-Null
}

$xmlPath = Join-Path $WorkDir 'configuration.xml'
$xmlText = Build-ConfigurationXml \`
    -SelectedMode $Mode \`
    -SelectedEdition $Edition \`
    -SelectedArch $Architecture \`
    -SelectedLang $Language \`
    -SelectedChannel $Channel \`
    -Excluded $ExcludeApps \`
    -ExtraAddons $Addons \`
    -Display $DisplayLevel \`
    -DoRemoveMsi $RemoveMSI \`
    -EnableUpdates $UpdatesEnabled \`
    -EnableShared $SharedComputerLicensing \`
    -OfflineSource $SourcePath \`
    -ProductKey $UserPidKey

Set-Content -LiteralPath $xmlPath -Value $xmlText -Encoding UTF8
Write-Host ""
Write-Host "Configuration written to: $xmlPath" -ForegroundColor Green

if ($Mode -eq 'xml') {
    Write-Host "XML-only mode complete. Copy setup.exe alongside $xmlPath to deploy." -ForegroundColor Cyan
    exit 0
}

if ($Mode -in @('install', 'local', 'uninstall') -and -not (Test-IsAdministrator)) {
    Write-Warning "Administrator rights are required to install or uninstall Office."
    Write-Host "Please reopen PowerShell as Administrator and re-run the command." -ForegroundColor Yellow
    exit 1
}

$setupExe = Get-OfficialOdt -TargetDir $WorkDir

if ($Mode -eq 'download') {
    if ($SourcePath -and -not (Test-Path -LiteralPath $SourcePath)) {
        New-Item -ItemType Directory -Path $SourcePath -Force | Out-Null
    }
    Write-Host "Downloading Microsoft Office offline files via setup.exe /download..." -ForegroundColor Cyan
    $proc = Start-Process -FilePath $setupExe -ArgumentList "/download \`"$xmlPath\`"" -Wait -PassThru
} else {
    Write-Host "Running Microsoft Office Setup via setup.exe /configure..." -ForegroundColor Cyan
    Write-Host "Note: Do not close this window until the Office installer finishes." -ForegroundColor DarkGray
    $proc = Start-Process -FilePath $setupExe -ArgumentList "/configure \`"$xmlPath\`"" -Wait -PassThru
}

if ($proc.ExitCode -eq 0) {
    Write-Host ""
    Write-Host "Completed successfully (Exit Code 0)." -ForegroundColor Green
    Write-Host "Activate Office using your genuine Microsoft account, retail key, or organization license." -ForegroundColor DarkGray
} else {
    Write-Warning "setup.exe exited with code $($proc.ExitCode). Review logs in %TEMP% if needed."
}
`;
}

export function generateReadme(baseUrl = 'https://janakcybercafe.com', brandName = 'Janak Cyber Cafe'): string {
  const cleanBase = normalizeBaseUrl(baseUrl);
  return `# ${brandName} — Microsoft Office Setup (ODT)

A transparent, open PowerShell wrapper around Microsoft's official **Office Deployment Tool (ODT)** for deploying Microsoft 365 and Office 2016–2024 directly from Microsoft's CDN.

> **Important:** This repository contains no cracks, activators, or license bypass tools. You must supply a valid Microsoft 365 subscription, genuine retail product key, or volume license (KMS/MAK).

## Quick Start (PowerShell)

Open **Windows PowerShell as Administrator** and run:

\`\`\`powershell
irm ${cleanBase}/office.ps1 | iex
\`\`\`

Or deploy a pre-configured suite directly via query parameters (example: Office LTSC 2024 64-bit, English US):

\`\`\`powershell
irm "${cleanBase}/office.ps1?edition=ProPlus2024Volume&arch=64&lang=en-us&channel=PerpetualVL2024" | iex
\`\`\`

## How It Works

1. Downloads the latest official **Office Deployment Tool** (\`officedeploymenttool.exe\`) from Microsoft Download Center ID \`49117\`.
2. Extracts \`setup.exe\` and verifies its **Authenticode digital signature** belongs to **Microsoft Corporation**.
3. Builds a valid \`configuration.xml\` matching your selected edition, architecture, language, channel, and excluded apps.
4. Runs \`setup.exe /configure configuration.xml\` (or \`/download\` for offline USB installs).

## Files in This Repository

| File | Purpose |
| :--- | :--- |
| \`office.ps1\` | Main interactive & parameterized PowerShell deployment script |
| \`Download-ODT.ps1\` | Helper that only fetches and signature-verifies \`setup.exe\` |
| \`Uninstall-Office.ps1\` | Cleanly removes existing Click-to-Run and MSI Office installs |
| \`configs/o365-proplus.xml\` | Microsoft 365 Apps for enterprise template |
| \`configs/office-2024-ltsc.xml\` | Office LTSC Professional Plus 2024 Volume template |
| \`configs/office-2021-ltsc.xml\` | Office LTSC Professional Plus 2021 Volume template |
| \`configs/office-2019-ltsc.xml\` | Office Professional Plus 2019 Volume template |
| \`configs/office-2016-retail.xml\` | Office Professional Plus 2016 Retail template |

## Hosting on \`janakcybercafe.com\`

To serve \`irm janakcybercafe.com/office.ps1 | iex\` on your own domain:

1. Upload \`office.ps1\`, \`Download-ODT.ps1\`, \`Uninstall-Office.ps1\`, and \`configs/\` to your static web root (Cloudflare Pages, GitHub Pages, cPanel \`public_html/\`, or Nginx).
2. Ensure the server serves \`.ps1\` files with \`Content-Type: text/plain; charset=utf-8\` and HTTPS enabled.
3. Test from PowerShell before sharing: \`irm https://janakcybercafe.com/office.ps1\` (without \`| iex\` first) to verify the raw script text returns cleanly.

## Supported Click-to-Run Versions

- Microsoft 365 (Enterprise, Business, Personal/Family, Education)
- Office LTSC 2024 Volume & Office 2024 Retail
- Office LTSC 2021 Volume & Office 2021 Retail
- Office 2019 Volume & Retail
- Office 2016 Retail (note mainstream support has ended)

Legacy MSI editions (Office 2007, 2010, 2013) are not hosted on Microsoft's Click-to-Run CDN and have reached end of support.
`;
}

export function buildRepositoryFiles(activeConfig: DeploymentConfig, baseUrl: string): RepoFile[] {
  const cleanBase = normalizeBaseUrl(baseUrl);
  const brand = activeConfig.brandName || 'Janak Cyber Cafe';

  const makePresetXml = (edition: string, channel: string, exclude: string[]) =>
    generateConfigurationXml({
      ...DEFAULT_CONFIG,
      edition,
      channel,
      excludeApps: exclude,
      brandName: brand,
    });

  return [
    {
      path: 'README.md',
      folder: '',
      name: 'README.md',
      language: 'markdown',
      description: 'Documentation, usage examples, and hosting guide for Janakcybercafe.com.',
      content: generateReadme(cleanBase, brand),
    },
    {
      path: 'office.ps1',
      folder: '',
      name: 'office.ps1',
      language: 'powershell',
      description: 'Main interactive and parameterized PowerShell installer wrapper.',
      content: generateOfficePs1(activeConfig, cleanBase, true),
    },
    {
      path: 'Download-ODT.ps1',
      folder: '',
      name: 'Download-ODT.ps1',
      language: 'powershell',
      description: 'Fetches Microsoft ODT setup.exe and verifies its Microsoft Authenticode signature.',
      content: generateDownloadOdtScript(brand),
    },
    {
      path: 'Uninstall-Office.ps1',
      folder: '',
      name: 'Uninstall-Office.ps1',
      language: 'powershell',
      description: 'Cleanly uninstalls existing Click-to-Run and MSI Office installations.',
      content: generateUninstallScript(brand),
    },
    {
      path: 'configuration.xml',
      folder: '',
      name: 'configuration.xml',
      language: 'xml',
      description: 'Live XML generated from your active Configurator selections.',
      content: generateConfigurationXml(activeConfig),
    },
    {
      path: 'configs/o365-proplus.xml',
      folder: 'configs',
      name: 'o365-proplus.xml',
      language: 'xml',
      description: 'Microsoft 365 Apps for enterprise (64-bit, Current Channel).',
      content: makePresetXml('O365ProPlusRetail', 'Current', ['Teams', 'Lync', 'Groove', 'Bing']),
    },
    {
      path: 'configs/office-2024-ltsc.xml',
      folder: 'configs',
      name: 'office-2024-ltsc.xml',
      language: 'xml',
      description: 'Office LTSC Professional Plus 2024 Volume (PerpetualVL2024).',
      content: makePresetXml('ProPlus2024Volume', 'PerpetualVL2024', ['Access', 'Publisher', 'Teams', 'Lync', 'Groove', 'Bing']),
    },
    {
      path: 'configs/office-2021-ltsc.xml',
      folder: 'configs',
      name: 'office-2021-ltsc.xml',
      language: 'xml',
      description: 'Office LTSC Professional Plus 2021 Volume (PerpetualVL2021).',
      content: makePresetXml('ProPlus2021Volume', 'PerpetualVL2021', ['Access', 'Publisher', 'Teams', 'Lync', 'Groove', 'Bing']),
    },
    {
      path: 'configs/office-2019-ltsc.xml',
      folder: 'configs',
      name: 'office-2019-ltsc.xml',
      language: 'xml',
      description: 'Office Professional Plus 2019 Volume (PerpetualVL2019).',
      content: makePresetXml('ProPlus2019Volume', 'PerpetualVL2019', ['Access', 'Publisher', 'Lync', 'Groove', 'Bing']),
    },
    {
      path: 'configs/office-2016-retail.xml',
      folder: 'configs',
      name: 'office-2016-retail.xml',
      language: 'xml',
      description: 'Office Professional Plus 2016 Retail Click-to-Run template.',
      content: makePresetXml('ProPlusRetail', 'Current', ['Lync', 'Groove', 'Bing']),
    },
    {
      path: 'LICENSE',
      folder: '',
      name: 'LICENSE',
      language: 'text',
      description: 'MIT license for the deployment wrapper scripts.',
      content: `MIT License

Copyright (c) ${new Date().getFullYear()} ${brand}

Permission is hereby granted, free of charge, to any person obtaining a copy
of this software and associated documentation files (the "Software"), to deal
in the Software without restriction, including without limitation the rights
to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
copies of the Software, and to permit persons to whom the Software is
furnished to do so, subject to the following conditions:

The above copyright notice and this permission notice shall be included in all
copies or substantial portions of the Software.

THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN THE
SOFTWARE.
`,
    },
    {
      path: '.gitignore',
      folder: '',
      name: '.gitignore',
      language: 'text',
      description: 'Ignores extracted ODT binaries and offline installer payloads.',
      content: `# Extracted Microsoft ODT & offline data
setup.exe
officedeploymenttool*.exe
Office/
*.log
*.tmp
`,
    },
  ];
}
