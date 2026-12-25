import type { IndexedPhoto } from '../types/app';
import {
  BROWSER_DECODABLE_EXTENSIONS,
  extractPortNumber,
  isInputToken,
  normId,
  SUPPORTED_EXTENSIONS,
} from './defaultProfiles';

const CHILD_SUFFIX_RE = /^l\d+$/i;

function isAlnum(ch: string): boolean {
  return /[a-z0-9]/i.test(ch);
}

/**
 * Pencocokan ID aman-batas:
 * - 'WI-RBG-CJ.KNM-001' cocok dengan 'WI-RBG-CJ.KNM-001', 'WI-RBG-CJ.KNM-001_terbuka.jpg'
 * - MENOLAK 'WI-RBG-CJ.KNM-001-L1' s/d 'L4' saat mencari ODC induk '001'
 * - MENOLAK akhiran huruf/angka yang menempel langsung seperti 'BLA-W1-0700012'
 */
export function matchesIdBoundary(rawText: string, targetNorm: string): boolean {
  if (!rawText || !targetNorm) return false;
  const len = rawText.length;
  const tLen = targetNorm.length;
  let start = 0;

  while (start < len) {
    const ch = rawText[start];
    if (!isAlnum(ch) || ch.toLowerCase() !== targetNorm[0]) {
      start += 1;
      continue;
    }
    if (start > 0 && isAlnum(rawText[start - 1])) {
      start += 1;
      continue;
    }

    let j = start;
    let k = 0;
    while (j < len && k < tLen) {
      const c = rawText[j];
      if (isAlnum(c)) {
        if (c.toLowerCase() !== targetNorm[k]) break;
        k += 1;
        j += 1;
      } else if (k > 0) {
        j += 1;
      } else {
        break;
      }
    }

    if (k === tLen) {
      if (j >= len) return true;
      if (isAlnum(rawText[j])) {
        start += 1;
        continue;
      }
      let p = j;
      while (p < len && !isAlnum(rawText[p])) {
        p += 1;
      }
      if (p >= len) return true;
      let end = p;
      while (end < len && isAlnum(rawText[end])) {
        end += 1;
      }
      const nextToken = rawText.slice(p, end);
      if (CHILD_SUFFIX_RE.test(nextToken)) {
        start += 1;
        continue;
      }
      return true;
    }

    start += 1;
  }

  return false;
}

export function keywordMatchesText(textLower: string, kw: string): boolean {
  if (!kw) return false;
  // Use strict boundary matching for short tokens like "in", "p1", "p2", "p01", "port1"
  if (kw.length <= 4 || /^(?:port|prt|p)\s*[-_]?\s*\d{1,3}$/i.test(kw)) {
    const escaped = kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`(?:^|[^a-z0-9])${escaped}(?:$|[^a-z0-9])`, 'i');
    if (re.test(textLower)) return true;
  } else if (textLower.includes(kw)) {
    return true;
  }
  if (kw.includes(' ') || kw.includes('_') || kw.includes('-')) {
    const kwCompact = kw.replace(/[\s_-]+/g, '');
    const textCompact = textLower.replace(/[\s_-]+/g, '');
    if (kwCompact.length >= 4 && textCompact.includes(kwCompact)) return true;
  }
  return false;
}

export function scoreKeywordMatch(
  stemLower: string,
  parentLower: string,
  keywords: string[]
): number {
  const tokens = stemLower.split(/[^a-z0-9]+/).filter(Boolean);
  const lastToken = tokens[tokens.length - 1] ?? '';
  let best = 0;
  const stemNorm = stemLower.replace(/[_-]+/g, ' ').trim();

  for (const kw of keywords) {
    const kwNorm = kw.replace(/[_-]+/g, ' ').trim();
    const kwCompact = kw.replace(/[\s_-]+/g, '');
    if (stemLower === kw || stemNorm === kwNorm) {
      best = Math.max(best, 5);
    } else if (
      lastToken === kwNorm ||
      lastToken === kwCompact ||
      stemNorm.endsWith(` ${kwNorm}`) ||
      stemLower.endsWith(`_${kw}`) ||
      stemLower.endsWith(`-${kw}`)
    ) {
      // Highest priority when the description is at the END of the filename
      best = Math.max(best, 4);
    } else if (tokens.includes(kwNorm) || tokens.includes(kw)) {
      best = Math.max(best, 3);
    } else if (keywordMatchesText(stemLower, kw)) {
      best = Math.max(best, 2);
    } else if (keywordMatchesText(parentLower, kw)) {
      best = Math.max(best, 1);
    }
  }
  return best;
}

export function indexPhotoFiles(files: FileList | File[]): IndexedPhoto[] {
  const photos: IndexedPhoto[] = [];
  const arr = Array.from(files);

  for (let i = 0; i < arr.length; i++) {
    const file = arr[i];
    const dotIdx = file.name.lastIndexOf('.');
    const ext = dotIdx >= 0 ? file.name.slice(dotIdx).toLowerCase() : '';
    if (!SUPPORTED_EXTENSIONS.has(ext)) continue;

    const relPath =
      (file as File & { webkitRelativePath?: string }).webkitRelativePath || file.name;
    const parts = relPath.split('/').filter(Boolean);
    const parentRel = parts.length > 1 ? parts.slice(0, -1).join('/') : 'root';
    const stem = dotIdx >= 0 ? file.name.slice(0, dotIdx) : file.name;
    const parentSegsLower = parentRel.toLowerCase().split('/');
    const parentSegsNorm = parentRel.split('/').map((s) => normId(s));

    photos.push({
      id: `${file.name}_${file.size}_${file.lastModified}_${i}`,
      file,
      name: file.name,
      stem,
      stemLower: stem.toLowerCase(),
      parentRel,
      parentLower: parentRel.toLowerCase(),
      parentSegsLower,
      parentSegsNorm,
      mtime: file.lastModified || 0,
      sizeBytes: file.size,
      ext,
      objectUrl: BROWSER_DECODABLE_EXTENSIONS.has(ext) ? URL.createObjectURL(file) : '',
      isHeic: ext === '.heic' || ext === '.heif',
    });
  }

  return photos;
}

export function buildSegmentIndex(photoIndex: IndexedPhoto[]): Map<string, IndexedPhoto[]> {
  const bySeg = new Map<string, IndexedPhoto[]>();
  for (const p of photoIndex) {
    const seen = new Set<string>();
    for (const sn of p.parentSegsNorm) {
      if (sn && !seen.has(sn)) {
        seen.add(sn);
        const list = bySeg.get(sn);
        if (list) list.push(p);
        else bySeg.set(sn, [p]);
      }
    }
  }
  return bySeg;
}

export interface BestPhotoResult {
  photo: IndexedPhoto;
  idScore: number;
  kwScore: number;
}

export function chooseBestIndexedPhoto(
  photoIndex: IndexedPhoto[],
  poleId: string,
  keywords: string[],
  excludeIds: Set<string>
): BestPhotoResult | null {
  const target = normId(poleId);
  if (!target) return null;
  const normKws = keywords.map((k) => k.trim().toLowerCase()).filter(Boolean);
  if (!normKws.length) return null;

  const candidates: Array<{
    idScore: number;
    kwScore: number;
    mtime: number;
    photo: IndexedPhoto;
  }> = [];

  for (const photo of photoIndex) {
    if (excludeIds.has(photo.id)) continue;

    const exactSeg = photo.parentSegsNorm.includes(target);
    const parentMatch = matchesIdBoundary(photo.parentRel, target);
    const stemMatch = matchesIdBoundary(photo.stem, target);
    if (!exactSeg && !parentMatch && !stemMatch) continue;

    const matchesKw = normKws.some(
      (kw) =>
        keywordMatchesText(photo.stemLower, kw) ||
        photo.parentSegsLower.some((seg, idx) => {
          const segNorm = photo.parentSegsNorm[idx];
          return seg && segNorm !== target && keywordMatchesText(seg, kw);
        })
    );

    if (matchesKw) {
      const idScore = exactSeg ? 3 : parentMatch ? 2 : 1;
      const kwScore = scoreKeywordMatch(photo.stemLower, photo.parentLower, normKws);
      candidates.push({ idScore, kwScore, mtime: photo.mtime, photo });
    }
  }

  if (!candidates.length) return null;
  candidates.sort((a, b) => {
    if (b.idScore !== a.idScore) return b.idScore - a.idScore;
    if (b.kwScore !== a.kwScore) return b.kwScore - a.kwScore;
    return b.mtime - a.mtime;
  });

  const best = candidates[0];
  return {
    photo: best.photo,
    idScore: best.idScore,
    kwScore: best.kwScore,
  };
}

export function matchesInputToken(rawText: string): boolean {
  if (!rawText) return false;
  return /(?:^|[^a-z0-9])(?:input|incoming|feeder|distribusi|in)(?:$|[^a-z0-9])/i.test(rawText);
}

export function matchesInputSuffix(stem: string): boolean {
  const clean = (stem || '').trim().toLowerCase();
  if (!clean) return false;
  return /(?:^|[\s_\-.])(?:input|incoming|in)(?:[\s_\-.]*(?:odc|odp))?$/i.test(clean);
}

export function matchesPortToken(rawText: string, portNum: string): boolean {
  if (!rawText || !portNum) return false;
  const escaped = portNum.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const rePort = new RegExp(
    `(?:^|[^a-z0-9])(?:port|prt|p)\\s*[-_:#.]?\\s*0*${escaped}(?:$|[^a-z0-9])`,
    'i'
  );
  if (rePort.test(rawText)) return true;
  const reStandalone = new RegExp(`(?:^|[-_\\s/])0*${escaped}(?:$|[-_\\s/.])`, 'i');
  return reStandalone.test(rawText);
}

export function matchesPortSuffix(stem: string, portNum: string): boolean {
  const clean = (stem || '').trim().toLowerCase();
  if (!clean || !portNum) return false;
  const escaped = portNum.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const reSuffix = new RegExp(
    `(?:^|[\\s_\\-.])(?:port|prt|p)?\\s*[-_:#.]?\\s*0*${escaped}$`,
    'i'
  );
  return reSuffix.test(clean);
}

/**
 * Menghapus potongan ID aset (mis. "W1_BLA_CJ.KNM_001_L1") dari teks nama file/folder
 * agar angka di dalam ID (seperti "W1" atau "001") tidak pernah salah dianggap sebagai "Port 1"!
 */
function stripMatchedIdFromText(rawText: string, targetNorm: string): string {
  if (!rawText || !targetNorm) return rawText;
  const len = rawText.length;
  const tLen = targetNorm.length;
  let start = 0;

  while (start < len) {
    const ch = rawText[start];
    if (!isAlnum(ch) || ch.toLowerCase() !== targetNorm[0]) {
      start += 1;
      continue;
    }
    if (start > 0 && isAlnum(rawText[start - 1])) {
      start += 1;
      continue;
    }
    let j = start;
    let k = 0;
    while (j < len && k < tLen) {
      const c = rawText[j];
      if (isAlnum(c)) {
        if (c.toLowerCase() !== targetNorm[k]) break;
        k += 1;
        j += 1;
      } else if (k > 0) {
        j += 1;
      } else {
        break;
      }
    }
    if (k === tLen) {
      if (j < len && isAlnum(rawText[j])) {
        start += 1;
        continue;
      }
      const before = rawText.slice(0, start);
      const after = rawText.slice(j);
      return `${before} ${after}`.trim();
    }
    start += 1;
  }
  return rawText;
}

/**
 * Pencocokan 1 foto sesuai kode header (mendukung ID ODC/ODP + keterangan di belakang nama foto:
 * INPUT, PORT 1-4 untuk ODC, INPUT, PORT 1-8 untuk ODP, maupun angka port polos "1", "2", ...).
 * Tetap menggunakan matchesIdBoundary agar induk ODC tidak salah mengambil child -L1/-L2,
 * dan menghapus ID dari teks sebelum mencocokkan nomor port agar "001" / "W1" tidak salah dibaca Port 1.
 */
export function chooseBestPhotoByHeaderCode(
  photoIndex: IndexedPhoto[],
  headerCode: string,
  portText: string | null,
  excludeIds: Set<string>
): BestPhotoResult | null {
  const cleanCode = (headerCode || '').trim();
  const target = normId(cleanCode);
  if (!target) return null;

  const wantInput = portText ? isInputToken(portText) : isInputToken(cleanCode);
  const portNum = wantInput
    ? null
    : portText
    ? extractPortNumber(portText)
    : extractPortNumber(cleanCode);

  // Also strip trailing INPUT / PORT N tag from code to match base folder/ID cleanly
  const baseWithoutTag = cleanCode
    .replace(
      /(?:[-_\s/]+)(?:(?:input|incoming|in)(?:\s*(?:odc|odp))?|(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3})$/i,
      ''
    )
    .trim();
  const baseNorm = normId(baseWithoutTag);

  const candidates: Array<{
    idScore: number;
    kwScore: number;
    mtime: number;
    photo: IndexedPhoto;
  }> = [];

  for (const photo of photoIndex) {
    if (excludeIds.has(photo.id)) continue;

    const fullPath = `${photo.parentRel}/${photo.stem}`;
    const exactStem = normId(photo.stem) === target;
    const exactSeg = photo.parentSegsNorm.includes(target);
    const parentMatch = matchesIdBoundary(photo.parentRel, target);
    const stemMatch = matchesIdBoundary(photo.stem, target);

    let idMatched = exactStem || exactSeg || parentMatch || stemMatch;
    let idScore = exactStem ? 4 : exactSeg ? 3 : stemMatch ? 2 : 1;
    let matchedNorm = target;

    if (!idMatched && baseNorm && baseNorm !== target) {
      const baseExactSeg = photo.parentSegsNorm.includes(baseNorm);
      const baseParentMatch = matchesIdBoundary(photo.parentRel, baseNorm);
      const baseStemMatch = matchesIdBoundary(photo.stem, baseNorm);
      if (baseExactSeg || baseParentMatch || baseStemMatch) {
        idMatched = true;
        matchedNorm = baseNorm;
        idScore = baseExactSeg ? 3 : baseStemMatch ? 2 : 1;
      }
    }

    if (!idMatched) continue;

    // Strip the matched ODC/ODP ID from stem & fullPath before testing INPUT / PORT N
    const stemTail = stripMatchedIdFromText(photo.stem, matchedNorm).trim();
    const pathTail = stripMatchedIdFromText(fullPath, matchedNorm).trim();

    let tagScore = 1;
    if (wantInput) {
      // Must match INPUT/IN token in the non-ID remainder and must NOT explicitly end with a PORT N number
      const hasPortAtEnd = /(?:^|[\s_\-.])(?:port|prt|p)\s*[-_:#.]?\s*\d{1,3}$/i.test(stemTail);
      if (hasPortAtEnd || !matchesInputToken(pathTail)) continue;
      tagScore = matchesInputSuffix(stemTail) ? 5 : matchesInputToken(stemTail) ? 4 : 2;
    } else if (portNum) {
      // Test port token strictly on the remainder after removing the ODC/ODP ID!
      if (!matchesPortToken(stemTail, portNum) && !matchesPortToken(pathTail, portNum)) {
        continue;
      }
      tagScore = matchesPortSuffix(stemTail, portNum)
        ? 5
        : matchesPortToken(stemTail, portNum)
        ? 4
        : 2;
    } else if (exactStem) {
      tagScore = 4;
    } else if (exactSeg) {
      tagScore = 2;
    }

    candidates.push({ idScore, kwScore: tagScore, mtime: photo.mtime, photo });
  }

  if (!candidates.length) return null;
  candidates.sort((a, b) => {
    if (b.idScore !== a.idScore) return b.idScore - a.idScore;
    if (b.kwScore !== a.kwScore) return b.kwScore - a.kwScore;
    return b.mtime - a.mtime;
  });

  const best = candidates[0];
  return {
    photo: best.photo,
    idScore: best.idScore,
    kwScore: best.kwScore,
  };
}
