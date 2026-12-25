import type { AssetProfile } from '../types/app';

export const SUPPORTED_EXTENSIONS = new Set([
  '.jpg',
  '.jpeg',
  '.png',
  '.webp',
  '.heic',
  '.heif',
  '.jfif',
  '.bmp',
]);

export const BROWSER_DECODABLE_EXTENSIONS = new Set([
  '.jpg',
  '.jpeg',
  '.png',
  '.webp',
  '.jfif',
  '.bmp',
]);

export const DEFAULT_PAD_PX = 2;

export const PREFERRED_CAT_ORDER = [
  'foto1550',
  'input',
  'port1',
  'port2',
  'port3',
  'port4',
  'port5',
  'port6',
  'port7',
  'port8',
  'aksesoris',
  'terbuka',
  'tertutup',
  'label',
  'pondasi',
  'full',
  'foto',
];

export const CATEGORY_LABELS: Record<string, string> = {
  foto1550: 'Foto 1550',
  input: 'Input',
  port1: 'Port 1',
  port2: 'Port 2',
  port3: 'Port 3',
  port4: 'Port 4',
  port5: 'Port 5',
  port6: 'Port 6',
  port7: 'Port 7',
  port8: 'Port 8',
  aksesoris: 'Aksesoris',
  terbuka: 'Terbuka',
  tertutup: 'Tertutup',
  label: 'Label',
  pondasi: 'Pondasi',
  full: 'Full / Keseluruhan',
  foto: 'Foto',
};

export const ID_HEADER_KEYS = new Set([
  'idtiang',
  'kodetiang',
  'notiang',
  'nomortiang',
  'idpole',
  'poleid',
  'kodepole',
  'idodc',
  'kodeodc',
  'odcid',
  'namaodc',
  'noodc',
  'idodp',
  'kodeodp',
  'odpid',
  'namaodp',
  'noodp',
  'siteid',
  'idaset',
  'idasset',
  'kodeaset',
  'kodeasset',
  'id',
  'no',
]);

const STRONG_ID_KEYS = new Set([
  'idtiang',
  'kodetiang',
  'notiang',
  'nomortiang',
  'idpole',
  'poleid',
  'kodepole',
  'idodc',
  'kodeodc',
  'odcid',
  'namaodc',
  'noodc',
  'idodp',
  'kodeodp',
  'odpid',
  'namaodp',
  'noodp',
  'siteid',
  'idaset',
  'idasset',
  'kodeaset',
  'kodeasset',
  'id',
]);

const NON_ALNUM_RE = /[^A-Za-z0-9]/g;
const SEP_SPLIT_RE = /[\s,;]+/;
const UNSAFE_TOKEN_RE = /[^A-Za-z0-9_-]/g;

export const DEFAULT_PROFILES: AssetProfile[] = [
  {
    key: 'TIANG 6m',
    label: 'TIANG 6m',
    defaultSheet: 'PHOTO TIANG 6m',
    keywords: {
      aksesoris: ['aksesoris', 'acc', 'asesoris'],
      label: ['label', 'label tiang', 'label_tiang', 'label-tiang'],
      pondasi: ['pondasi', 'fondasi'],
      full: ['full', 'keseluruhan', 'full_keseluruhan', 'full-keseluruhan'],
    },
    defaultCols: {
      aksesoris: 'B',
      label: 'C',
      pondasi: 'D',
      full: 'E',
    },
  },
  {
    key: 'TIANG 7m',
    label: 'TIANG 7m',
    defaultSheet: 'FOTO TIANG 7m',
    keywords: {
      aksesoris: ['aksesoris', 'acc', 'asesoris'],
      label: ['label', 'label tiang', 'label_tiang', 'label-tiang'],
      pondasi: ['pondasi', 'fondasi'],
      full: ['full', 'keseluruhan', 'full_keseluruhan', 'full-keseluruhan'],
    },
    defaultCols: {
      aksesoris: 'B',
      label: 'C',
      pondasi: 'D',
      full: 'E',
    },
  },
  {
    key: 'TIANG 8m',
    label: 'TIANG 8m',
    defaultSheet: 'FOTO TIANG 8m',
    keywords: {
      aksesoris: ['aksesoris', 'acc', 'asesoris'],
      label: ['label', 'label tiang', 'label_tiang', 'label-tiang'],
      pondasi: ['pondasi', 'fondasi'],
      full: ['full', 'keseluruhan', 'full_keseluruhan', 'full-keseluruhan'],
    },
    defaultCols: {
      aksesoris: 'B',
      label: 'C',
      pondasi: 'D',
      full: 'E',
    },
  },
  {
    key: 'TIANG 9m',
    label: 'TIANG 9m',
    defaultSheet: 'FOTO TIANG 9m',
    keywords: {
      aksesoris: ['aksesoris', 'acc', 'asesoris'],
      label: ['label', 'label tiang', 'label_tiang', 'label-tiang'],
      pondasi: ['pondasi', 'fondasi'],
      full: ['full', 'keseluruhan', 'full_keseluruhan', 'full-keseluruhan'],
    },
    defaultCols: {
      aksesoris: 'B',
      label: 'C',
      pondasi: 'D',
      full: 'E',
    },
  },
  {
    key: 'ODC',
    label: 'ODC (OPM ODC)',
    defaultSheet: 'OPM ODC',
    keywords: {
      foto1550: ['1550', 'foto 1550', 'photo 1550', 'input', 'port'],
      input: ['input', 'input odc', 'odc input', 'feeder', 'incoming', 'in'],
      port1: ['port 1', 'port1', 'port_1', 'port-1', 'p1', 'p01', 'prt1'],
      port2: ['port 2', 'port2', 'port_2', 'port-2', 'p2', 'p02', 'prt2'],
      port3: ['port 3', 'port3', 'port_3', 'port-3', 'p3', 'p03', 'prt3'],
      port4: ['port 4', 'port4', 'port_4', 'port-4', 'p4', 'p04', 'prt4'],
      terbuka: [
        'terbuka',
        'buka',
        'open',
        'door open',
        'pintu buka',
        'odc terbuka',
        'dalam',
        'inner',
      ],
      tertutup: [
        'tertutup',
        'tutup',
        'close',
        'closed',
        'door close',
        'pintu tutup',
        'odc tertutup',
        'luar',
        'outer',
      ],
      label: ['label', 'qr', 'barcode', 'id', 'nama'],
      full: [
        'full',
        'luar',
        'keseluruhan',
        'site',
        'lokasi',
        'tertutup',
        'tutup',
        'close',
        'closed',
      ],
    },
    defaultCols: {
      foto1550: 'E',
    },
  },
  {
    key: 'ODP',
    label: 'ODP (OPM ODP)',
    defaultSheet: 'OPM ODP',
    keywords: {
      foto1550: ['1550', 'foto 1550', 'photo 1550', 'input', 'port'],
      input: ['input', 'input odp', 'odp input', 'distribusi', 'incoming', 'in'],
      port1: ['port 1', 'port1', 'port_1', 'port-1', 'p1', 'p01', 'prt1'],
      port2: ['port 2', 'port2', 'port_2', 'port-2', 'p2', 'p02', 'prt2'],
      port3: ['port 3', 'port3', 'port_3', 'port-3', 'p3', 'p03', 'prt3'],
      port4: ['port 4', 'port4', 'port_4', 'port-4', 'p4', 'p04', 'prt4'],
      port5: ['port 5', 'port5', 'port_5', 'port-5', 'p5', 'p05', 'prt5'],
      port6: ['port 6', 'port6', 'port_6', 'port-6', 'p6', 'p06', 'prt6'],
      port7: ['port 7', 'port7', 'port_7', 'port-7', 'p7', 'p07', 'prt7'],
      port8: ['port 8', 'port8', 'port_8', 'port-8', 'p8', 'p08', 'prt8'],
      terbuka: [
        'terbuka',
        'buka',
        'open',
        'door open',
        'pintu buka',
        'odp terbuka',
        'dalam',
        'inner',
      ],
      tertutup: [
        'tertutup',
        'tutup',
        'close',
        'closed',
        'door close',
        'pintu tutup',
        'odp tertutup',
        'luar',
        'outer',
      ],
      label: ['label', 'qr', 'barcode', 'id', 'nama'],
      full: [
        'full',
        'luar',
        'keseluruhan',
        'site',
        'lokasi',
        'tertutup',
        'tutup',
        'close',
        'closed',
      ],
    },
    defaultCols: {
      foto1550: 'E',
    },
  },
];

const STORAGE_KEY_PROFILES = 'gridfoto_asset_profiles_v3';

export function loadSavedProfiles(): AssetProfile[] {
  try {
    const raw = localStorage.getItem(STORAGE_KEY_PROFILES);
    if (!raw) return DEFAULT_PROFILES;
    const parsed = JSON.parse(raw);
    if (Array.isArray(parsed) && parsed.length > 0) {
      return parsed;
    }
  } catch {
    // ignore storage errors
  }
  return DEFAULT_PROFILES;
}

export function saveProfiles(profiles: AssetProfile[]): void {
  try {
    localStorage.setItem(STORAGE_KEY_PROFILES, JSON.stringify(profiles));
  } catch {
    // ignore storage errors
  }
}

export function normId(text: string | null | undefined): string {
  return (text ?? '').replace(NON_ALNUM_RE, '').toLowerCase();
}

export function parseManualIds(raw: string): string[] {
  const result: string[] = [];
  const seen = new Set<string>();
  for (const part of (raw ?? '').trim().split(SEP_SPLIT_RE)) {
    const val = part.trim();
    if (val && !seen.has(val)) {
      seen.add(val);
      result.push(val);
    }
  }
  return result;
}

export function sanitizeToken(raw: string): string {
  return (raw || 'img').replace(UNSAFE_TOKEN_RE, '_');
}

export function isIdColumnHeader(rawValue: string): boolean {
  const n = normId(rawValue);
  if (!n) return false;
  return (
    STRONG_ID_KEYS.has(n) ||
    n.startsWith('idtiang') ||
    n.startsWith('idodc') ||
    n.startsWith('idodp') ||
    n.startsWith('kodeodc') ||
    n.startsWith('kodeodp') ||
    n.startsWith('kodetiang') ||
    n.startsWith('idpole') ||
    n.startsWith('kodeaset') ||
    n.startsWith('idaset') ||
    n === 'kode' ||
    n === 'code'
  );
}

const PORT_HEADER_KEYS = new Set([
  'port',
  'namaport',
  'portname',
  'noport',
  'nomorport',
  'kodeport',
  'ketport',
  'keteranganport',
  'portodc',
  'portodp',
  'portsplitter',
  'splitter',
  'core',
  'nocore',
  'channel',
  'slot',
]);

export function isPortColumnHeader(rawValue: string): boolean {
  const n = normId(rawValue);
  if (!n) return false;
  return (
    PORT_HEADER_KEYS.has(n) ||
    n.startsWith('namaport') ||
    n.startsWith('noport') ||
    n.startsWith('portodc') ||
    n.startsWith('portodp') ||
    n.startsWith('kodeport')
  );
}

export function isTestcomSheetName(sheetName: string): boolean {
  const raw = (sheetName || '').toLowerCase();
  const n = normId(sheetName);
  if (!n) return false;
  return (
    n.includes('testcom') ||
    n.includes('testcomm') ||
    /\btest\s*[-_]?\s*com/i.test(raw) ||
    /\btcom\b/i.test(raw)
  );
}

export function getOpmSheetAssetType(sheetName: string): 'ODC' | 'ODP' | null {
  if (isTestcomSheetName(sheetName)) return null;
  const raw = (sheetName || '').toLowerCase();
  const n = normId(sheetName);
  if (!n) return null;
  if (n.includes('opmodc') || /\bopm\b.*\bodc\b/i.test(raw)) return 'ODC';
  if (n.includes('opmodp') || /\bopm\b.*\bodp\b/i.test(raw)) return 'ODP';
  return null;
}

export function isOpmAssetSheetName(sheetName: string): boolean {
  return getOpmSheetAssetType(sheetName) !== null;
}

export function isFoto1550Header(rawValue: string): boolean {
  const raw = (rawValue || '').toLowerCase();
  const n = normId(rawValue);
  if (!n || !n.includes('1550')) return false;
  // Exclude numeric dBm / measurement / test columns such as "OPM Test 1550" or "OPM 1550 (dBm)"
  if (
    n.includes('dbm') ||
    n.includes('redaman') ||
    n.includes('loss') ||
    n.includes('power') ||
    n.includes('nilai') ||
    n.includes('hasil') ||
    n.includes('ukur') ||
    n.includes('opmtest') ||
    n.includes('test') ||
    /\bdb\b/i.test(raw)
  ) {
    return false;
  }
  return (
    n === 'foto1550' ||
    n === 'photo1550' ||
    n === 'foto1550nm' ||
    n === 'photo1550nm' ||
    n.includes('foto1550') ||
    n.includes('photo1550') ||
    n.includes('foto') ||
    n.includes('photo') ||
    n.includes('gambar') ||
    n.includes('img') ||
    n.includes('eviden') ||
    n.includes('dokumentasi')
  );
}

/**
 * Mengecek apakah sebuah sel adalah LABEL baris ID aset seperti "ODP ID", "ODC ID",
 * "ID ODP", "ID ODC", "KODE ODP", "KODE ODC" (nilai ID berada di sel sebelah kanannya).
 */
export function isAssetIdLabelCell(rawValue: string): boolean {
  const n = normId(rawValue);
  return (
    n === 'odpid' ||
    n === 'idodp' ||
    n === 'kodeodp' ||
    n === 'namaodp' ||
    n === 'odcid' ||
    n === 'idodc' ||
    n === 'kodeodc' ||
    n === 'namaodc'
  );
}

export function isGenericPhotoHeader(rawValue: string): boolean {
  const n = normId(rawValue);
  if (!n) return false;
  if (isFoto1550Header(rawValue)) return true;
  return (
    n === 'foto' ||
    n === 'photo' ||
    n === 'gambar' ||
    n === 'image' ||
    n === 'dokumentasi' ||
    n.startsWith('fotoodc') ||
    n.startsWith('fotoodp') ||
    n.startsWith('fotoport') ||
    n.startsWith('photoodc') ||
    n.startsWith('photoodp') ||
    n.startsWith('photoport') ||
    n.startsWith('fotodokumentasi')
  );
}

export function stripIdLabelPrefix(rawValue: string): string {
  const v = (rawValue || '').trim();
  if (!v) return '';
  return v
    .replace(
      /^(?:(?:id|kode|nama|no\.?)\s*(?:odc|odp|aset|asset)?|(?:odc|odp)\s*(?:id|kode|nama|no\.?))\s*[:=\-–—]\s*/i,
      ''
    )
    .replace(/^(?:id|kode|nama)\s+/i, (match) => {
      const rest = v.slice(match.length).trim();
      return rest && /\d/.test(rest) ? '' : match;
    })
    .trim();
}

/**
 * Mengecek apakah sebuah teks header sel tampak seperti kode aset/port spesifik
 * (contoh: "WI-RBG-CJ.KNM-001", "ODC-01", "ODP-01-L1", "PORT 1", "P01", "S1-P2").
 */
export function looksLikeAssetOrPortCode(rawValue: string): boolean {
  const v = stripIdLabelPrefix(rawValue);
  if (!v || v.length < 2 || v.length > 64) return false;
  if (v.startsWith('=')) return false;
  const lower = v.toLowerCase();
  // Exclude common sheet titles or pure labels
  if (
    lower.includes('dokumentasi foto') ||
    lower.includes('lampiran foto') ||
    lower.includes('testcom') ||
    lower.includes('rekap') ||
    lower.includes('opm odc') ||
    lower.includes('opm odp') ||
    lower === 'no' ||
    lower === 'no.' ||
    lower === 'id' ||
    lower === 'kode' ||
    lower === 'nama' ||
    lower === 'keterangan' ||
    lower === 'catatan' ||
    lower === 'status' ||
    lower === 'tanggal'
  ) {
    return false;
  }
  const hasDigit = /\d/.test(v);
  const hasCodePrefix = /\b(odc|odp|port|otb|hh|tiang|pole|splitter|core)\b/i.test(v);
  return hasDigit && (hasCodePrefix || /[-_./]/.test(v) || /^[a-z]{1,4}\d+$/i.test(v));
}

export function isValidHeaderAssetId(rawValue: string): boolean {
  const v = stripIdLabelPrefix(rawValue);
  if (!v || v.length < 3 || v.length > 64 || v.startsWith('=')) return false;
  const lower = v.toLowerCase();
  const n = normId(v);
  if (!n) return false;
  if (
    isIdColumnHeader(rawValue) ||
    isPortColumnHeader(rawValue) ||
    isFoto1550Header(rawValue) ||
    isGenericPhotoHeader(rawValue) ||
    isTestcomSheetName(rawValue)
  ) {
    return false;
  }
  if (
    lower.includes('opm odc') ||
    lower.includes('opm odp') ||
    lower.includes('total port') ||
    lower.includes('dokumentasi') ||
    lower.includes('lampiran') ||
    lower.includes('redaman') ||
    lower.includes('dbm') ||
    lower.includes('keterangan') ||
    lower.includes('nama port') ||
    lower.includes('rekap')
  ) {
    return false;
  }
  // Reject bare wavelength numbers (1310 / 1490 / 1550 / 1550 nm) or bare port names (INPUT / PORT 1..8)
  if (/^(?:1310|1490|1550)\s*(?:nm)?$/i.test(v)) return false;
  if (/^(?:input|incoming|in|feeder|distribusi)$/i.test(v)) return false;
  if (/^(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3}$/i.test(v)) return false;
  if (/^\d+(?:[.,]\d+)?$/.test(v)) return false;

  const hasDigit = /\d/.test(v);
  const hasOdcOdpPrefix = /(?:^|[^a-z0-9])(?:odc|odp|otb|hh|wi)(?:$|[^a-z0-9])/i.test(v);
  return hasDigit && (hasOdcOdpPrefix || /[-_./]/.test(v));
}

export function isInputToken(rawValue: string): boolean {
  const v = (rawValue || '').trim().toLowerCase();
  if (!v) return false;
  return /(?:^|[^a-z0-9])(?:input|incoming|feeder|distribusi|in)(?:$|[^a-z0-9])/i.test(v);
}

export function extractPortNumber(rawValue: string): string | null {
  const v = (rawValue || '').trim().toLowerCase();
  if (!v) return null;
  const mExplicit = v.match(/(?:^|[^a-z0-9])(?:port|prt|p)\s*[-_:#.]?\s*0*(\d{1,3})(?:$|[^a-z0-9])/i);
  if (mExplicit) return mExplicit[1];
  const mPure = v.match(/^0*(\d{1,3})$/);
  if (mPure) return mPure[1];
  return null;
}

export function categoryForHeader(
  rawValue: string,
  profileKeywords?: Record<string, string[]>
): string | null {
  const value = (rawValue || '').trim().toLowerCase();
  if (!value) return null;
  const tokens = value.split(/[^a-z0-9]+/).filter(Boolean);

  // Detect FOTO 1550 first so OPM templates prioritize this exact photo column
  if (isFoto1550Header(rawValue)) {
    return 'foto1550';
  }
  // Ignore bare "nama port" header from being misread as a photo slot
  if (isPortColumnHeader(rawValue)) {
    return null;
  }

  // Detect exact PORT 1..8 (or P1..P8) before generic keywords
  const mPort = value.match(/(?:^|[^a-z0-9])(?:port|prt|p)\s*[-_:#.]?\s*0*([1-8])(?:$|[^a-z0-9])/i);
  if (mPort) {
    return `port${mPort[1]}`;
  }
  // Detect INPUT / IN / INCOMING
  if (
    tokens.includes('input') ||
    tokens.includes('in') ||
    tokens.includes('incoming') ||
    value.includes('input')
  ) {
    return 'input';
  }

  if (['terbuka', 'pintu buka', 'door open', 'buka', 'open'].some((k) => value.includes(k))) {
    return 'terbuka';
  }
  if (
    ['tertutup', 'pintu tutup', 'door close', 'tutup', 'closed', 'close'].some((k) =>
      value.includes(k)
    )
  ) {
    return 'tertutup';
  }
  if (
    ['aksesoris', 'asesoris', 'accessories', 'splitter', 'panel', 'dalam'].some((k) =>
      value.includes(k)
    ) ||
    tokens.includes('acc')
  ) {
    return 'aksesoris';
  }
  if (
    ['pondasi', 'fondasi', 'foundation', 'pedestal', 'klem', 'mounting'].some((k) =>
      value.includes(k)
    )
  ) {
    return 'pondasi';
  }
  if (['full', 'keseluruhan', 'overall', 'luar', 'lokasi'].some((k) => value.includes(k))) {
    return 'full';
  }
  if (['label', 'qr', 'barcode'].some((k) => value.includes(k))) {
    return 'label';
  }

  // Also check any custom profile categories
  if (profileKeywords) {
    for (const [cat, kws] of Object.entries(profileKeywords)) {
      if (PREFERRED_CAT_ORDER.includes(cat)) continue;
      if (value.includes(cat.toLowerCase()) || kws.some((k) => k && value.includes(k.toLowerCase()))) {
        return cat;
      }
    }
  }

  return null;
}

export function orderedCategoryList(raw: Record<string, string>): string[] {
  const ordered: string[] = [];
  for (const cat of PREFERRED_CAT_ORDER) {
    if (cat in raw) ordered.push(cat);
  }
  for (const cat of Object.keys(raw)) {
    if (!ordered.includes(cat)) ordered.push(cat);
  }
  return ordered;
}

export function orderedCategoryMap(raw: Record<string, string>): Record<string, string> {
  const out: Record<string, string> = {};
  for (const cat of orderedCategoryList(raw)) {
    out[cat] = raw[cat];
  }
  return out;
}

export function scoreSheetNameForProfile(sheetName: string, profileKey: string): number {
  if (isTestcomSheetName(sheetName)) return 0;
  const sNorm = normId(sheetName);
  const pNorm = normId(profileKey);
  if (!sNorm || !pNorm) return 0;
  const opmType = getOpmSheetAssetType(sheetName);
  if (opmType && normId(opmType) === pNorm) {
    if (sNorm === `opm${pNorm}` || sNorm === `fotoopm${pNorm}` || sNorm === `photoopm${pNorm}`) {
      return 130;
    }
    return 125;
  }
  if (sNorm === `opm${pNorm}` || sNorm === `fotoopm${pNorm}` || sNorm === `photoopm${pNorm}`) {
    return 120;
  }
  if (sNorm === `foto${pNorm}` || sNorm === `photo${pNorm}`) return 100;
  if (sNorm === pNorm) return 90;
  if (sNorm.includes(pNorm)) return 75;
  const m = pNorm.match(/(\d+)m/);
  if (m) {
    const digits = m[1];
    const re = new RegExp(`(?:^|[^0-9])${digits}m(?:$|[^a-z0-9])`);
    if (re.test(sheetName.toLowerCase())) return 65;
  }
  return 0;
}

export function detectBestProfileForSheet(
  sheetName: string,
  profiles: AssetProfile[]
): AssetProfile {
  let bestProfile = profiles[0] ?? DEFAULT_PROFILES[0];
  let bestScore = -1;
  for (const p of profiles) {
    const score = Math.max(
      scoreSheetNameForProfile(sheetName, p.key),
      !isTestcomSheetName(sheetName) && normId(sheetName) === normId(p.defaultSheet) ? 110 : 0
    );
    if (score > bestScore) {
      bestScore = score;
      bestProfile = p;
    }
  }
  return bestProfile;
}

export function colIndexToLetter(col1Based: number): string {
  let temp = Math.max(1, col1Based);
  let letter = '';
  while (temp > 0) {
    const mod = (temp - 1) % 26;
    letter = String.fromCharCode(65 + mod) + letter;
    temp = Math.floor((temp - mod) / 26);
  }
  return letter;
}

export function colLetterToIndex(letter: string): number {
  const clean = (letter || 'A').trim().toUpperCase().replace(/[^A-Z]/g, '');
  let idx = 0;
  for (let i = 0; i < clean.length; i++) {
    idx = idx * 26 + (clean.charCodeAt(i) - 64);
  }
  return Math.max(1, idx);
}

export function formatCategoryLabel(cat: string): string {
  return CATEGORY_LABELS[cat] ?? cat.charAt(0).toUpperCase() + cat.slice(1);
}
