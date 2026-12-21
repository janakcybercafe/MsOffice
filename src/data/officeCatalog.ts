export type SuiteFamily = '365' | '2024' | '2021' | '2019' | '2016';
export type LicenseType = 'Subscription' | 'Volume LTSC' | 'Volume' | 'Retail';
export type Architecture = '64' | '32';
export type DisplayLevel = 'Full' | 'None';
export type ActionMode = 'install' | 'download' | 'local' | 'xml' | 'uninstall';

export interface OfficeAppItem {
  id: string;
  label: string;
  description: string;
  defaultExcluded?: boolean;
}

export interface OfficeSuite {
  id: string;
  name: string;
  shortName: string;
  family: SuiteFamily;
  licenseType: LicenseType;
  defaultChannel: string;
  allowedChannels: string[];
  notes: string;
  isAddon?: boolean;
}

export interface OfficeLanguage {
  id: string;
  label: string;
  nativeLabel: string;
}

export interface UpdateChannelOption {
  id: string;
  label: string;
  description: string;
  volumeOnly?: boolean;
}

export interface DeploymentConfig {
  edition: string;
  arch: Architecture;
  language: string;
  channel: string;
  mode: ActionMode;
  excludeApps: string[];
  addons: string[];
  displayLevel: DisplayLevel;
  acceptEula: boolean;
  removeMsi: boolean;
  updatesEnabled: boolean;
  sharedComputerLicensing: boolean;
  sourcePath: string;
  pidKey: string;
  brandName: string;
}

export const OFFICE_APPS: OfficeAppItem[] = [
  { id: 'Word', label: 'Word', description: 'Document authoring' },
  { id: 'Excel', label: 'Excel', description: 'Spreadsheets & data' },
  { id: 'PowerPoint', label: 'PowerPoint', description: 'Presentations' },
  { id: 'Outlook', label: 'Outlook', description: 'Email & calendar' },
  { id: 'OneNote', label: 'OneNote', description: 'Digital notebooks' },
  { id: 'Access', label: 'Access', description: 'Desktop databases', defaultExcluded: true },
  { id: 'Publisher', label: 'Publisher', description: 'Page layout (classic)', defaultExcluded: true },
  { id: 'Teams', label: 'Teams', description: 'Meetings & chat', defaultExcluded: true },
  { id: 'OneDrive', label: 'OneDrive', description: 'Cloud sync client', defaultExcluded: false },
  { id: 'Lync', label: 'Skype for Business', description: 'Legacy Lync client', defaultExcluded: true },
  { id: 'Groove', label: 'OneDrive (Groove)', description: 'Legacy sync tool', defaultExcluded: true },
  { id: 'Bing', label: 'Bing Search Add-in', description: 'Browser search extension', defaultExcluded: true },
];

export const UPDATE_CHANNELS: UpdateChannelOption[] = [
  { id: 'Current', label: 'Current Channel', description: 'Newest Microsoft 365 & Retail features monthly' },
  { id: 'MonthlyEnterprise', label: 'Monthly Enterprise', description: 'Predictable monthly security & feature rollout' },
  { id: 'SemiAnnual', label: 'Semi-Annual Enterprise', description: 'Stability-focused updates every 6 months' },
  { id: 'PerpetualVL2024', label: 'Perpetual VL 2024', description: 'Required for Office LTSC 2024 Volume', volumeOnly: true },
  { id: 'PerpetualVL2021', label: 'Perpetual VL 2021', description: 'Required for Office LTSC 2021 Volume', volumeOnly: true },
  { id: 'PerpetualVL2019', label: 'Perpetual VL 2019', description: 'Required for Office 2019 Volume', volumeOnly: true },
];

export const OFFICE_SUITES: OfficeSuite[] = [
  // Microsoft 365
  {
    id: 'O365ProPlusRetail',
    name: 'Microsoft 365 Apps for enterprise',
    shortName: 'M365 Enterprise',
    family: '365',
    licenseType: 'Subscription',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'MonthlyEnterprise', 'SemiAnnual'],
    notes: 'Full suite with Word, Excel, PowerPoint, Outlook, Access, Publisher, and OneNote.',
  },
  {
    id: 'O365BusinessRetail',
    name: 'Microsoft 365 Apps for business',
    shortName: 'M365 Business',
    family: '365',
    licenseType: 'Subscription',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'MonthlyEnterprise', 'SemiAnnual'],
    notes: 'Recommended for small & medium businesses using Microsoft 365 Business licenses.',
  },
  {
    id: 'O365HomePremRetail',
    name: 'Microsoft 365 Personal / Family',
    shortName: 'M365 Personal / Family',
    family: '365',
    licenseType: 'Subscription',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Home consumer subscription linked to a personal Microsoft account.',
  },
  {
    id: 'O365EduCloudRetail',
    name: 'Microsoft 365 Apps for education',
    shortName: 'M365 Education',
    family: '365',
    licenseType: 'Subscription',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'MonthlyEnterprise', 'SemiAnnual'],
    notes: 'For students and faculty with eligible school or university accounts.',
  },

  // Office 2024
  {
    id: 'ProPlus2024Volume',
    name: 'Office LTSC Professional Plus 2024',
    shortName: 'Office 2024 LTSC ProPlus',
    family: '2024',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2024',
    allowedChannels: ['PerpetualVL2024'],
    notes: 'Perpetual volume edition. Requires KMS or MAK license and PerpetualVL2024 channel.',
  },
  {
    id: 'Standard2024Volume',
    name: 'Office LTSC Standard 2024',
    shortName: 'Office 2024 LTSC Standard',
    family: '2024',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2024',
    allowedChannels: ['PerpetualVL2024'],
    notes: 'Core office apps without Access; licensed via volume KMS/MAK.',
  },
  {
    id: 'ProPlus2024Retail',
    name: 'Office Professional Plus 2024 Retail',
    shortName: 'Office 2024 ProPlus Retail',
    family: '2024',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Retail Click-to-Run image for genuine 2024 retail product keys.',
  },
  {
    id: 'HomeBusiness2024Retail',
    name: 'Office Home & Business 2024',
    shortName: 'Office 2024 Home & Biz',
    family: '2024',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Includes Word, Excel, PowerPoint, Outlook, and OneNote.',
  },
  {
    id: 'Home2024Retail',
    name: 'Office Home 2024',
    shortName: 'Office 2024 Home',
    family: '2024',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Essential classic apps for home PCs (Word, Excel, PowerPoint, OneNote).',
  },

  // Office 2021
  {
    id: 'ProPlus2021Volume',
    name: 'Office LTSC Professional Plus 2021',
    shortName: 'Office 2021 LTSC ProPlus',
    family: '2021',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2021',
    allowedChannels: ['PerpetualVL2021'],
    notes: 'Popular long-term servicing release. Uses PerpetualVL2021 channel.',
  },
  {
    id: 'Standard2021Volume',
    name: 'Office LTSC Standard 2021',
    shortName: 'Office 2021 LTSC Standard',
    family: '2021',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2021',
    allowedChannels: ['PerpetualVL2021'],
    notes: 'Volume standard suite without Access.',
  },
  {
    id: 'ProPlus2021Retail',
    name: 'Office Professional Plus 2021 Retail',
    shortName: 'Office 2021 ProPlus Retail',
    family: '2021',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'One-time retail license for Office Professional Plus 2021.',
  },
  {
    id: 'HomeBusiness2021Retail',
    name: 'Office Home & Business 2021',
    shortName: 'Office 2021 Home & Biz',
    family: '2021',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Includes Outlook alongside Word, Excel, PowerPoint, and OneNote.',
  },
  {
    id: 'HomeStudent2021Retail',
    name: 'Office Home & Student 2021',
    shortName: 'Office 2021 Home & Student',
    family: '2021',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Standard student retail package without Outlook or Access.',
  },

  // Office 2019
  {
    id: 'ProPlus2019Volume',
    name: 'Office Professional Plus 2019 Volume',
    shortName: 'Office 2019 ProPlus VL',
    family: '2019',
    licenseType: 'Volume',
    defaultChannel: 'PerpetualVL2019',
    allowedChannels: ['PerpetualVL2019'],
    notes: 'Volume licensed 2019 suite. Uses PerpetualVL2019 channel.',
  },
  {
    id: 'Standard2019Volume',
    name: 'Office Standard 2019 Volume',
    shortName: 'Office 2019 Standard VL',
    family: '2019',
    licenseType: 'Volume',
    defaultChannel: 'PerpetualVL2019',
    allowedChannels: ['PerpetualVL2019'],
    notes: 'Volume standard 2019 release for enterprise machines.',
  },
  {
    id: 'ProPlus2019Retail',
    name: 'Office Professional Plus 2019 Retail',
    shortName: 'Office 2019 ProPlus Retail',
    family: '2019',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Retail edition activated via Microsoft account or retail key.',
  },
  {
    id: 'HomeBusiness2019Retail',
    name: 'Office Home & Business 2019',
    shortName: 'Office 2019 Home & Biz',
    family: '2019',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Includes Word, Excel, PowerPoint, Outlook, and OneNote.',
  },
  {
    id: 'HomeStudent2019Retail',
    name: 'Office Home & Student 2019',
    shortName: 'Office 2019 Home & Student',
    family: '2019',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Student retail bundle for single PC activation.',
  },

  // Office 2016
  {
    id: 'ProPlusRetail',
    name: 'Office Professional Plus 2016 Retail',
    shortName: 'Office 2016 ProPlus Retail',
    family: '2016',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'SemiAnnual'],
    notes: 'Legacy Click-to-Run 2016 ProPlus suite (note mainstream support ended).',
  },
  {
    id: 'StandardRetail',
    name: 'Office Standard 2016 Retail',
    shortName: 'Office 2016 Standard Retail',
    family: '2016',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'SemiAnnual'],
    notes: 'Standard 2016 Click-to-Run desktop suite.',
  },
  {
    id: 'HomeBusinessRetail',
    name: 'Office Home & Business 2016',
    shortName: 'Office 2016 Home & Biz',
    family: '2016',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Classic 2016 retail edition with Outlook.',
  },
  {
    id: 'HomeStudentRetail',
    name: 'Office Home & Student 2016',
    shortName: 'Office 2016 Home & Student',
    family: '2016',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current'],
    notes: 'Basic 2016 student retail edition.',
  },
];

export const OFFICE_ADDONS: OfficeSuite[] = [
  {
    id: 'ProjectPro2024Volume',
    name: 'Project Professional 2024 (VL)',
    shortName: 'Project Pro 2024 VL',
    family: '2024',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2024',
    allowedChannels: ['PerpetualVL2024'],
    notes: 'Matches PerpetualVL2024 channel.',
    isAddon: true,
  },
  {
    id: 'VisioPro2024Volume',
    name: 'Visio LTSC Professional 2024 (VL)',
    shortName: 'Visio Pro 2024 VL',
    family: '2024',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2024',
    allowedChannels: ['PerpetualVL2024'],
    notes: 'Matches PerpetualVL2024 channel.',
    isAddon: true,
  },
  {
    id: 'ProjectPro2021Volume',
    name: 'Project Professional 2021 (VL)',
    shortName: 'Project Pro 2021 VL',
    family: '2021',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2021',
    allowedChannels: ['PerpetualVL2021'],
    notes: 'Matches PerpetualVL2021 channel.',
    isAddon: true,
  },
  {
    id: 'VisioPro2021Volume',
    name: 'Visio LTSC Professional 2021 (VL)',
    shortName: 'Visio Pro 2021 VL',
    family: '2021',
    licenseType: 'Volume LTSC',
    defaultChannel: 'PerpetualVL2021',
    allowedChannels: ['PerpetualVL2021'],
    notes: 'Matches PerpetualVL2021 channel.',
    isAddon: true,
  },
  {
    id: 'ProjectProRetail',
    name: 'Project Professional (Retail / C2R)',
    shortName: 'Project Pro Retail',
    family: '365',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'MonthlyEnterprise', 'SemiAnnual'],
    notes: 'Pairs with Retail and Microsoft 365 channels.',
    isAddon: true,
  },
  {
    id: 'VisioProRetail',
    name: 'Visio Professional (Retail / C2R)',
    shortName: 'Visio Pro Retail',
    family: '365',
    licenseType: 'Retail',
    defaultChannel: 'Current',
    allowedChannels: ['Current', 'MonthlyEnterprise', 'SemiAnnual'],
    notes: 'Pairs with Retail and Microsoft 365 channels.',
    isAddon: true,
  },
];

export const OFFICE_LANGUAGES: OfficeLanguage[] = [
  { id: 'en-us', label: 'English (United States)', nativeLabel: 'English (US)' },
  { id: 'en-gb', label: 'English (United Kingdom)', nativeLabel: 'English (UK)' },
  { id: 'hi-in', label: 'Hindi (India)', nativeLabel: 'हिन्दी' },
  { id: 'MatchOS', label: 'Match Windows OS Language', nativeLabel: 'Auto-detect' },
  { id: 'es-es', label: 'Spanish (Spain)', nativeLabel: 'Español' },
  { id: 'fr-fr', label: 'French (France)', nativeLabel: 'Français' },
  { id: 'de-de', label: 'German (Germany)', nativeLabel: 'Deutsch' },
  { id: 'pt-br', label: 'Portuguese (Brazil)', nativeLabel: 'Português' },
  { id: 'ja-jp', label: 'Japanese (Japan)', nativeLabel: '日本語' },
  { id: 'zh-cn', label: 'Chinese (Simplified)', nativeLabel: '简体中文' },
  { id: 'ar-sa', label: 'Arabic (Saudi Arabia)', nativeLabel: 'العربية' },
];

export const DEFAULT_CONFIG: DeploymentConfig = {
  edition: 'ProPlus2024Volume',
  arch: '64',
  language: 'en-us',
  channel: 'PerpetualVL2024',
  mode: 'install',
  excludeApps: ['Access', 'Publisher', 'Teams', 'Lync', 'Groove', 'Bing'],
  addons: [],
  displayLevel: 'Full',
  acceptEula: true,
  removeMsi: true,
  updatesEnabled: true,
  sharedComputerLicensing: false,
  sourcePath: '',
  pidKey: '',
  brandName: 'Janak Cyber Cafe',
};

export const OFFICIAL_ODT_PAGE = 'https://www.microsoft.com/en-us/download/details.aspx?id=49117';
export const OFFICIAL_OCT_PAGE = 'https://config.office.com/deploymentsettings';
export const DEFAULT_CUSTOM_DOMAIN = 'https://janakcybercafe.com';
