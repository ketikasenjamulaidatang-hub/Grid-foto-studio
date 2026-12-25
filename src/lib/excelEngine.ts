import ExcelJS from 'exceljs';
import type {
  AssetProfile,
  CellBoxInfo,
  CellMatchResult,
  ColumnGroup,
  FitMode,
  HeaderCodeSlot,
  IndexedPhoto,
  MergedRangeInfo,
  ProcessSettings,
  RowMatchResult,
  SheetConfig,
  SheetPreviewCell,
} from '../types/app';
import {
  categoryForHeader,
  colIndexToLetter,
  colLetterToIndex,
  detectBestProfileForSheet,
  isAssetIdLabelCell,
  isFoto1550Header,
  isGenericPhotoHeader,
  isIdColumnHeader,
  isOpmAssetSheetName,
  isPortColumnHeader,
  isTestcomSheetName,
  isValidHeaderAssetId,
  looksLikeAssetOrPortCode,
  normId,
  orderedCategoryList,
  orderedCategoryMap,
  parseManualIds,
  stripIdLabelPrefix,
} from './defaultProfiles';
import {
  buildSegmentIndex,
  chooseBestIndexedPhoto,
  chooseBestPhotoByHeaderCode,
} from './matcher';

const PREVIEW_MAX_ROWS = 18;
const PREVIEW_MAX_COLS = 18;

export function isFormulaCell(val: ExcelJS.CellValue): boolean {
  if (!val) return false;
  if (typeof val === 'string') return val.trim().startsWith('=');
  if (typeof val === 'object') {
    return (
      ('formula' in val && Boolean(val.formula)) ||
      ('sharedFormula' in val && Boolean(val.sharedFormula))
    );
  }
  return false;
}

export function cellValueToString(val: ExcelJS.CellValue): string {
  if (val === null || val === undefined) return '';
  if (typeof val === 'string' || typeof val === 'number' || typeof val === 'boolean') {
    return String(val).trim();
  }
  if (val instanceof Date) {
    return val.toISOString().slice(0, 10);
  }
  if (typeof val === 'object') {
    if ('result' in val && val.result !== undefined && val.result !== null) {
      if (typeof val.result === 'object' && 'error' in (val.result as object)) {
        return '';
      }
      return String(val.result).trim();
    }
    if ('text' in val && typeof val.text === 'string') return val.text.trim();
    if ('richText' in val && Array.isArray(val.richText)) {
      return val.richText.map((r) => r.text).join('').trim();
    }
    if ('hyperlink' in val && typeof val.hyperlink === 'string') {
      return ('text' in val && typeof val.text === 'string' ? val.text : val.hyperlink).trim();
    }
  }
  return '';
}

function parseMergeRef(ref: string): MergedRangeInfo | null {
  const m = ref.match(/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/i);
  if (!m) return null;
  const minCol = colLetterToIndex(m[1]);
  const minRow = Number(m[2]);
  const maxCol = colLetterToIndex(m[3]);
  const maxRow = Number(m[4]);
  return {
    minRow: Math.min(minRow, maxRow),
    maxRow: Math.max(minRow, maxRow),
    minCol: Math.min(minCol, maxCol),
    maxCol: Math.max(minCol, maxCol),
    ref: `${colIndexToLetter(Math.min(minCol, maxCol))}${Math.min(minRow, maxRow)}:${colIndexToLetter(
      Math.max(minCol, maxCol)
    )}${Math.max(minRow, maxRow)}`,
  };
}

function countFormulasInWorksheet(ws: ExcelJS.Worksheet): number {
  let count = 0;
  ws.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      if (isFormulaCell(cell.value)) count += 1;
    });
  });
  return count;
}

function detectHeaderRowIndex(
  ws: ExcelJS.Worksheet,
  profileKeywords: Record<string, string[]>
): number {
  let lastHeaderRow = 0;
  const upper = Math.min(ws.rowCount || 1, 20);
  const maxCol = Math.min(ws.columnCount || 1, 40);

  for (let r = 1; r <= upper; r++) {
    const row = ws.getRow(r);
    let hasId = false;
    let hasCat = false;
    let hasGenericPhoto = false;
    for (let c = 1; c <= maxCol; c++) {
      const text = cellValueToString(row.getCell(c).value);
      if (!text) continue;
      if (isIdColumnHeader(text)) hasId = true;
      if (isPortColumnHeader(text)) hasId = true;
      if (categoryForHeader(text, profileKeywords)) hasCat = true;
      if (isGenericPhotoHeader(text)) hasGenericPhoto = true;
    }
    if (hasId || hasCat || hasGenericPhoto) lastHeaderRow = r;
  }
  return lastHeaderRow;
}

/**
 * Mendeteksi slot "1 foto di bawah kode header" untuk template blok/grid Excel
 * (contoh: sel B4 berisi "WI-RBG-CJ.KNM-001" atau "PORT 1", dan sel B5 di bawahnya
 * adalah kotak kosong / merge tempat menaruh foto).
 */
export function detectHeaderCodeSlots(
  ws: ExcelJS.Worksheet,
  merges: MergedRangeInfo[],
  offsetRows: number = 1
): HeaderCodeSlot[] {
  const slots: HeaderCodeSlot[] = [];
  const maxRow = ws.rowCount || 1;
  const maxCol = Math.min(ws.columnCount || 1, 40);
  const seenPhotoAnchors = new Set<string>();
  const defaultRowH = ws.properties?.defaultRowHeight || 15;

  const findMerge = (row: number, col: number): MergedRangeInfo | undefined =>
    merges.find((m) => m.minRow <= row && row <= m.maxRow && m.minCol <= col && col <= m.maxCol);

  for (let r = 1; r <= maxRow; r++) {
    const row = ws.getRow(r);
    for (let c = 1; c <= maxCol; c++) {
      const mHere = findMerge(r, c);
      if (mHere && (mHere.minRow !== r || mHere.minCol !== c)) continue;

      const text = cellValueToString(row.getCell(c).value);
      if (!looksLikeAssetOrPortCode(text)) continue;

      const targetRow = (mHere ? mHere.maxRow : r) + Math.max(1, offsetRows);
      if (targetRow > maxRow) continue;

      const mTarget = findMerge(targetRow, c);
      const anchorR = mTarget ? mTarget.minRow : targetRow;
      const anchorC = mTarget ? mTarget.minCol : c;
      const anchorKey = `${anchorR}:${anchorC}`;
      if (seenPhotoAnchors.has(anchorKey)) continue;

      const targetVal = cellValueToString(ws.getRow(anchorR).getCell(anchorC).value);
      // Do not treat a cell that already holds another code/label as a blank photo slot
      if (targetVal && targetVal !== text) continue;

      // Require target box to be either merged OR reasonably tall (>= 30pt) OR directly under a code header
      let totalHPt = 0;
      const rEnd = mTarget ? mTarget.maxRow : anchorR;
      for (let rr = anchorR; rr <= rEnd; rr++) {
        totalHPt += ws.getRow(rr).height || defaultRowH;
      }
      if (!mTarget && totalHPt < 28) continue;

      seenPhotoAnchors.add(anchorKey);
      slots.push({
        id: `slot_${r}_${c}`,
        headerRow: r,
        headerCol: c,
        headerCellRef: `${colIndexToLetter(c)}${r}`,
        code: text,
        photoRow: anchorR,
        photoCol: anchorC,
        photoColLetter: colIndexToLetter(anchorC),
      });
    }
  }

  return slots;
}

function detectColumnGroups(
  ws: ExcelJS.Worksheet,
  headerRow: number,
  profile: AssetProfile
): ColumnGroup[] {
  const maxRow = Math.min(ws.rowCount || 1, Math.max(20, headerRow + 2));
  const maxCol = Math.min(ws.columnCount || 1, 40);
  const searchRows = new Set<number>([1, 2, 3, 4, 5, 6, 7, 8, 9, 10]);
  if (headerRow > 0) {
    for (let r = Math.max(1, headerRow - 4); r <= Math.min(maxRow, headerRow); r++) {
      searchRows.add(r);
    }
  }

  const collectHeaders = (rows: number[]) => {
    const out: Array<{ r: number; c: number; raw: string; val: string }> = [];
    for (const r of rows) {
      if (r > maxRow) continue;
      const row = ws.getRow(r);
      for (let c = 1; c <= maxCol; c++) {
        const raw = cellValueToString(row.getCell(c).value);
        if (raw) out.push({ r, c, raw, val: raw.toLowerCase() });
      }
    }
    return out;
  };

  let headers = collectHeaders(Array.from(searchRows).sort((a, b) => a - b));
  let idCols = Array.from(
    new Set(headers.filter((h) => isIdColumnHeader(h.val)).map((h) => h.c))
  ).sort((a, b) => a - b);

  const strongIdCols = Array.from(
    new Set(
      headers
        .filter((h) => isIdColumnHeader(h.val) && normId(h.val) !== 'no')
        .map((h) => h.c)
    )
  ).sort((a, b) => a - b);
  if (strongIdCols.length > 0) idCols = strongIdCols;

  if (idCols.length === 0) {
    headers = collectHeaders(Array.from({ length: maxRow }, (_, i) => i + 1));
    idCols = Array.from(
      new Set(headers.filter((h) => isIdColumnHeader(h.val)).map((h) => h.c))
    ).sort((a, b) => a - b);
  }

  if (idCols.length === 0) {
    const cols: Record<string, string> = {};
    for (const h of headers) {
      const cat = categoryForHeader(h.val, profile.keywords);
      if (cat && !(cat in cols)) cols[cat] = colIndexToLetter(h.c);
      else if (isGenericPhotoHeader(h.val) && !('foto' in cols)) {
        cols.foto = colIndexToLetter(h.c);
      }
    }
    return [
      {
        id: 'grp_1',
        idCol: 1,
        columns: orderedCategoryMap(Object.keys(cols).length ? cols : { ...profile.defaultCols }),
      },
    ];
  }

  const groups: ColumnGroup[] = [];
  idCols.forEach((idCol, idx) => {
    const endCol = idx + 1 < idCols.length ? idCols[idx + 1] : maxCol + 1;
    let portCol: number | undefined;
    const bestByCat: Record<string, { r: number; c: number }> = {};
    let foto1550Col: { r: number; c: number } | undefined;
    let genericPhotoCol: { r: number; c: number } | undefined;

    for (const h of headers) {
      if (h.c <= idCol || h.c >= endCol) continue;
      if (isPortColumnHeader(h.val) && !portCol) {
        portCol = h.c;
        continue;
      }
      if (isFoto1550Header(h.val)) {
        if (!foto1550Col || h.r > foto1550Col.r) {
          foto1550Col = { r: h.r, c: h.c };
        }
        continue;
      }
      if (isGenericPhotoHeader(h.val)) {
        if (!genericPhotoCol || h.r > genericPhotoCol.r) {
          genericPhotoCol = { r: h.r, c: h.c };
        }
      }
      const cat = categoryForHeader(h.val, profile.keywords);
      if (!cat) continue;
      const cur = bestByCat[cat];
      if (!cur || h.r > cur.r) bestByCat[cat] = { r: h.r, c: h.c };
    }

    const mapped: Record<string, string> = {};
    if (foto1550Col) {
      // On OPM ODC / OPM ODP sheets, exclusively target the FOTO 1550 column
      mapped.foto1550 = colIndexToLetter(foto1550Col.c);
    } else {
      for (const [cat, info] of Object.entries(bestByCat)) {
        mapped[cat] = colIndexToLetter(info.c);
      }
      if (Object.keys(mapped).length === 0 && genericPhotoCol) {
        mapped.foto = colIndexToLetter(genericPhotoCol.c);
      }
    }

    if (Object.keys(mapped).length > 0 || idCols.length === 1) {
      groups.push({
        id: `grp_${idx + 1}`,
        idCol,
        portCol,
        columns: orderedCategoryMap(
          Object.keys(mapped).length > 0 ? mapped : { ...profile.defaultCols }
        ),
      });
    }
  });

  if (groups.length === 0) {
    return [
      {
        id: 'grp_1',
        idCol: idCols[0],
        columns: orderedCategoryMap({ ...profile.defaultCols }),
      },
    ];
  }
  return groups;
}

function resolveMergedOrFilledId(
  ws: ExcelJS.Worksheet,
  merges: MergedRangeInfo[],
  row: number,
  col: number
): string {
  for (const m of merges) {
    if (m.minRow <= row && row <= m.maxRow && m.minCol <= col && col <= m.maxCol) {
      return cellValueToString(ws.getRow(m.minRow).getCell(m.minCol).value);
    }
  }
  return cellValueToString(ws.getRow(row).getCell(col).value);
}

function findHeaderAssetIdAboveColumn(
  ws: ExcelJS.Worksheet,
  merges: MergedRangeInfo[],
  headerRow: number,
  photoCol: number,
  blockStartCol: number,
  blockEndCol: number
): { id: string; ref: string } | null {
  const minR = Math.max(1, headerRow - 10);
  const findMerge = (row: number, col: number): MergedRangeInfo | undefined =>
    merges.find((m) => m.minRow <= row && row <= m.maxRow && m.minCol <= col && col <= m.maxCol);

  // Pass 0 (Highest priority): Explicit "ODP ID" / "ODC ID" label row inside this block
  // (e.g. A7="ODP ID", B7="W1_BLA_CJ.KNM_001_L1", while C7 is empty above the blue Foto 1550 column)
  for (let r = headerRow - 1; r >= minR; r--) {
    for (let c = blockStartCol; c <= blockEndCol; c++) {
      const label = resolveMergedOrFilledId(ws, merges, r, c);
      if (!label || !isAssetIdLabelCell(label)) continue;
      // Read the value cell to the right of the label within this block (skip lone ':' separator)
      for (let vc = c + 1; vc <= blockEndCol; vc++) {
        const rawVal = resolveMergedOrFilledId(ws, merges, r, vc);
        if (!rawVal || rawVal === ':' || rawVal === '=') continue;
        const cleaned = stripIdLabelPrefix(rawVal.replace(/^[:=\s]+/, '').trim());
        if (cleaned && isValidHeaderAssetId(cleaned)) {
          const m = findMerge(r, vc);
          const srcR = m ? m.minRow : r;
          const srcC = m ? m.minCol : vc;
          return {
            id: cleaned,
            ref: `${colIndexToLetter(srcC)}${srcR}`,
          };
        }
      }
    }
  }

  // Pass 1: check directly above photoCol (handles merged block headers centered over FOTO 1550)
  for (let r = headerRow - 1; r >= minR; r--) {
    const raw = resolveMergedOrFilledId(ws, merges, r, photoCol);
    if (raw && isValidHeaderAssetId(raw)) {
      const m = findMerge(r, photoCol);
      const srcR = m ? m.minRow : r;
      const srcC = m ? m.minCol : photoCol;
      return {
        id: stripIdLabelPrefix(raw),
        ref: `${colIndexToLetter(srcC)}${srcR}`,
      };
    }
  }

  // Pass 2: search horizontally inside the block [blockStartCol..blockEndCol], closest to photoCol first
  for (let r = headerRow - 1; r >= minR; r--) {
    for (let c = blockEndCol; c >= blockStartCol; c--) {
      if (c === photoCol) continue;
      const raw = resolveMergedOrFilledId(ws, merges, r, c);
      if (raw && isValidHeaderAssetId(raw)) {
        const m = findMerge(r, c);
        const srcR = m ? m.minRow : r;
        const srcC = m ? m.minCol : c;
        return {
          id: stripIdLabelPrefix(raw),
          ref: `${colIndexToLetter(srcC)}${srcR}`,
        };
      }
    }
  }

  return null;
}

/**
 * Deteksi multi-blok horizontal maupun vertikal untuk sheet OPM ODC(...) / OPM ODP(...):
 * - Mendukung header 1 baris ("FOTO 1550") MAUPUN header 2 baris bertumpuk (baris 9 "Foto" + baris 10 "1550").
 * - Menolak kolom numerik seperti "OPM Test" / "1550".
 * - Setiap kolom Foto 1550 (kolom biru) dipasangkan dengan ID ODC / ODP dari baris "ODP ID" / "ODC ID"
 *   atau header di atas blok tersebut (mendukung hingga 250 kolom / puluhan blok ke samping).
 */
function detectOpmHeaderGroups(
  ws: ExcelJS.Worksheet,
  merges: MergedRangeInfo[]
): ColumnGroup[] {
  const maxRow = Math.min(ws.rowCount || 1, 1000);
  const maxCol = Math.min(ws.columnCount || 1, 250);

  const sections: Array<{ hdrRow: number; fotoCols: number[]; portCols: number[]; idCols: number[] }> = [];

  for (let r = 1; r <= maxRow; r++) {
    const fotoCols: number[] = [];
    const portCols: number[] = [];
    const idCols: number[] = [];
    for (let c = 1; c <= maxCol; c++) {
      const cur = resolveMergedOrFilledId(ws, merges, r, c);
      if (!cur) continue;
      const prev = r > 1 ? resolveMergedOrFilledId(ws, merges, r - 1, c) : '';
      const combined = prev && prev !== cur ? `${prev} ${cur}` : cur;
      if (isFoto1550Header(cur) || (prev && prev !== cur && isFoto1550Header(combined))) {
        fotoCols.push(c);
      } else if (isPortColumnHeader(cur)) {
        portCols.push(c);
      } else if (isIdColumnHeader(cur) && !isAssetIdLabelCell(cur) && normId(cur) !== 'no') {
        idCols.push(c);
      }
    }
    if (fotoCols.length > 0) {
      sections.push({ hdrRow: r, fotoCols, portCols, idCols });
    }
  }

  if (sections.length === 0) return [];

  const groups: ColumnGroup[] = [];
  for (let sIdx = 0; sIdx < sections.length; sIdx++) {
    const sec = sections[sIdx];
    const nextHdrRow = sIdx + 1 < sections.length ? sections[sIdx + 1].hdrRow : undefined;
    const sectionStartRow = sec.hdrRow + 1;
    // Also inspect 1 row above/below header row for merged "Port" headers (e.g. A9:A10)
    const sectionPortCols = new Set<number>(sec.portCols);
    const sectionIdCols = new Set<number>(sec.idCols);
    for (const adjR of [sec.hdrRow - 1, sec.hdrRow + 1]) {
      if (adjR < 1 || adjR > maxRow) continue;
      for (let c = 1; c <= maxCol; c++) {
        const txt = resolveMergedOrFilledId(ws, merges, adjR, c);
        if (!txt) continue;
        if (isPortColumnHeader(txt)) sectionPortCols.add(c);
        else if (isIdColumnHeader(txt) && !isAssetIdLabelCell(txt) && normId(txt) !== 'no') {
          sectionIdCols.add(c);
        }
      }
    }
    const sortedPortCols = Array.from(sectionPortCols).sort((a, b) => a - b);
    const sortedIdCols = Array.from(sectionIdCols).sort((a, b) => a - b);

    // Stop cleanly before the next vertical header section
    const sectionEndRow = nextHdrRow
      ? Math.max(sectionStartRow, nextHdrRow - 4)
      : ws.rowCount || sectionStartRow;

    sec.fotoCols.forEach((fotoCol, idx) => {
      const prevFotoCol = idx > 0 ? sec.fotoCols[idx - 1] : 0;
      const localPorts = sortedPortCols.filter((c) => c > prevFotoCol && c < fotoCol);
      const localPortCol =
        localPorts.length > 0 ? localPorts[localPorts.length - 1] : sortedPortCols[0];

      const localIds = sortedIdCols.filter((c) => c > prevFotoCol && c < fotoCol);
      const localIdCol = localIds.length > 0 ? localIds[localIds.length - 1] : undefined;

      const blockStartCol =
        localPorts.length > 0 ? localPorts[0] : localIds.length > 0 ? localIds[0] : prevFotoCol + 1;

      const foundHeaderId = findHeaderAssetIdAboveColumn(
        ws,
        merges,
        sec.hdrRow,
        fotoCol,
        blockStartCol,
        fotoCol
      );

      groups.push({
        id: `opm_${sec.hdrRow}_${fotoCol}`,
        idCol: localIdCol ?? localPortCol ?? 1,
        portCol: localPortCol,
        headerAssetId: foundHeaderId?.id,
        headerAssetIdRef: foundHeaderId?.ref,
        startRow: sectionStartRow,
        endRow: sectionEndRow,
        columns: { foto1550: colIndexToLetter(fotoCol) },
      });
    });
  }

  return groups;
}

export function countIdsInSheet(
  ws: ExcelJS.Worksheet,
  groups: ColumnGroup[],
  startRow: number
): number {
  let count = 0;
  const maxRow = ws.rowCount || 1;
  const mergeStrings: string[] = Array.isArray(ws.model?.merges) ? ws.model.merges : [];
  const merges = mergeStrings.map(parseMergeRef).filter((x): x is MergedRangeInfo => x !== null);
  for (const g of groups) {
    const rStart = g.startRow ?? startRow;
    const rEnd = Math.min(maxRow, g.endRow ?? maxRow);
    for (let r = rStart; r <= rEnd; r++) {
      const portTxt = g.portCol ? cellValueToString(ws.getRow(r).getCell(g.portCol).value) : '';
      if (g.headerAssetId) {
        if (g.portCol) {
          if (portTxt && !isPortColumnHeader(portTxt) && !isIdColumnHeader(portTxt)) {
            count += 1;
          }
        } else {
          count += 1;
        }
        continue;
      }
      const txt = resolveMergedOrFilledId(ws, merges, r, g.idCol);
      if ((txt && !isIdColumnHeader(txt)) || (portTxt && !isPortColumnHeader(portTxt))) {
        count += 1;
      }
    }
  }
  return count;
}

export async function parseExcelWorkbook(
  arrayBuffer: ArrayBuffer,
  profiles: AssetProfile[]
): Promise<{ workbook: ExcelJS.Workbook; sheets: SheetConfig[]; totalFormulas: number }> {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  let totalFormulas = 0;
  const hasAnyOpmSheet = workbook.worksheets.some((ws) => isOpmAssetSheetName(ws.name));

  const sheets: SheetConfig[] = workbook.worksheets.map((ws, sheetIdx) => {
    const isTestcom = isTestcomSheetName(ws.name);
    const isOpmSheet = isOpmAssetSheetName(ws.name);
    const profile = detectBestProfileForSheet(ws.name, profiles);
    const headerRow = detectHeaderRowIndex(ws, profile.keywords);
    const defaultStartRow = headerRow > 0 ? headerRow + 1 : 2;
    const formulaCount = countFormulasInWorksheet(ws);
    totalFormulas += formulaCount;

    const mergeStrings: string[] = Array.isArray(ws.model?.merges) ? ws.model.merges : [];
    const merges: MergedRangeInfo[] = mergeStrings
      .map(parseMergeRef)
      .filter((x): x is MergedRangeInfo => x !== null);

    // Prefer precision OPM multi-block / header-ID detection whenever FOTO 1550 headers exist
    const opmGroups = detectOpmHeaderGroups(ws, merges);
    const groups = opmGroups.length > 0 ? opmGroups : detectColumnGroups(ws, headerRow, profile);
    const effectiveHeaderRow =
      opmGroups.length > 0 && opmGroups[0].startRow
        ? Math.max(1, opmGroups[0].startRow - 1)
        : headerRow || 1;
    const effectiveStartRow =
      opmGroups.length > 0 && opmGroups[0].startRow ? opmGroups[0].startRow : defaultStartRow;

    const headerSlots = detectHeaderCodeSlots(ws, merges, 1);

    const mergeStartMap = new Map<string, string>();
    for (const m of merges) {
      mergeStartMap.set(`${m.minRow}:${m.minCol}`, m.ref);
    }

    const previewMaxR = Math.min(Math.max(ws.rowCount || 1, 1), PREVIEW_MAX_ROWS);
    const previewMaxC = Math.min(Math.max(ws.columnCount || 1, 6), PREVIEW_MAX_COLS);
    const previewRows: SheetPreviewCell[][] = [];

    for (let r = 1; r <= previewMaxR; r++) {
      const row = ws.getRow(r);
      const cells: SheetPreviewCell[] = [];
      for (let c = 1; c <= previewMaxC; c++) {
        const rawVal = row.getCell(c).value;
        const val = cellValueToString(rawVal);
        const mergeRef = mergeStartMap.get(`${r}:${c}`);
        cells.push({
          value: val,
          isFormula: isFormulaCell(rawVal),
          isMergedStart: Boolean(mergeRef),
          mergeRef,
        });
      }
      previewRows.push(cells);
    }

    const colWidths: Record<number, number> = {};
    const maxCol = Math.max(ws.columnCount || 1, previewMaxC);
    for (let c = 1; c <= maxCol; c++) {
      const col = ws.getColumn(c);
      if (col.width && col.width > 0) colWidths[c] = col.width;
    }

    const rowHeights: Record<number, number> = {};
    const maxRow = Math.max(ws.rowCount || 1, previewMaxR);
    for (let r = 1; r <= maxRow; r++) {
      const row = ws.getRow(r);
      if (row.height && row.height > 0) rowHeights[r] = row.height;
    }

    const detectedIdCount = countIdsInSheet(ws, groups, effectiveStartRow);

    // Strictly exclude testcom sheets; when OPM ODC(...)/ODP(...) sheets exist, auto-enable only them
    const enabled = isTestcom
      ? false
      : hasAnyOpmSheet
      ? isOpmSheet
      : sheetIdx === 0 || detectedIdCount > 0 || headerSlots.length > 0;

    return {
      name: ws.name,
      enabled,
      isTestcom,
      isOpmSheet,
      profileKey: profile.key,
      headerRow: effectiveHeaderRow,
      startRow: effectiveStartRow,
      maxRow: ws.rowCount || 1,
      maxCol: ws.columnCount || 1,
      groups,
      merges,
      previewRows,
      detectedIdCount,
      formulaCount,
      headerCodeOffsetRows: 1,
      headerSlots,
      colWidths,
      rowHeights,
      defaultColWidth: ws.properties?.defaultColWidth || 8.43,
      defaultRowHeight: ws.properties?.defaultRowHeight || 15,
    };
  });

  return { workbook, sheets, totalFormulas };
}

export function excelColWidthCharsToPx(widthChars: number): number {
  const w = Number(widthChars);
  if (!Number.isFinite(w) || w <= 0) return 0;
  // Official OOXML conversion (Calibri 11pt MDW = 7px) matching Microsoft Excel & WPS
  if (w < 1) return Math.max(1, Math.round(w * 12));
  return Math.max(1, Math.trunc(((256 * w + Math.trunc(128 / 7)) / 256) * 7));
}

export const EMU_PER_PX = 9525; // 914400 EMU/in ÷ 96 px/in (standar OOXML Excel & WPS)

export function pxOffsetToNativeAnchor(
  startIdx1: number,
  endIdx1: number,
  offsetPx: number,
  getSizePx: (idx1: number) => number
): { idx0: number; offEmu: number } {
  let remaining = Math.max(0, offsetPx);
  for (let idx = startIdx1; idx <= endIdx1; idx++) {
    const segPx = Math.max(1, getSizePx(idx));
    if (remaining < segPx) {
      return {
        idx0: idx - 1,
        offEmu: Math.max(0, Math.round(remaining * EMU_PER_PX)),
      };
    }
    remaining -= segPx;
  }
  return { idx0: endIdx1, offEmu: 0 };
}

export function pxOffsetToAnchor(
  startIdx1: number,
  endIdx1: number,
  offsetPx: number,
  getSizePx: (idx1: number) => number
): number {
  let remaining = Math.max(0, offsetPx);
  for (let idx = startIdx1; idx <= endIdx1; idx++) {
    const segPx = Math.max(1, getSizePx(idx));
    if (remaining < segPx) {
      return idx - 1 + remaining / segPx;
    }
    remaining -= segPx;
  }
  return endIdx1;
}

export function getMergedBoxPx(
  sheet: SheetConfig,
  row1Based: number,
  colLetter: string,
  padPx: number,
  dpiScale: number
): CellBoxInfo {
  const colIdx = colLetterToIndex(colLetter);
  let rStart = row1Based;
  let rEnd = row1Based;
  let cStart = colIdx;
  let cEnd = colIdx;
  let mergeRef: string | undefined;

  for (const m of sheet.merges) {
    if (
      m.minRow <= row1Based &&
      row1Based <= m.maxRow &&
      m.minCol <= colIdx &&
      colIdx <= m.maxCol
    ) {
      rStart = m.minRow;
      rEnd = m.maxRow;
      cStart = m.minCol;
      cEnd = m.maxCol;
      mergeRef = m.ref;
      break;
    }
  }

  let totalW = 0;
  for (let c = cStart; c <= cEnd; c++) {
    const wChar = sheet.colWidths[c] ?? sheet.defaultColWidth ?? 8.43;
    totalW += Math.max(1, excelColWidthCharsToPx(wChar));
  }

  let totalH = 0;
  for (let r = rStart; r <= rEnd; r++) {
    const hPt = sheet.rowHeights[r] ?? sheet.defaultRowHeight ?? 15;
    totalH += Math.max(1, hPt * (96 / 72));
  }

  const safePad = Math.max(0, padPx);
  const scale = Math.max(0.5, Math.min(2.0, dpiScale));
  const boxW = Math.max(1, Math.round(Math.max(1, totalW - safePad * 2) * scale));
  const boxH = Math.max(1, Math.round(Math.max(1, totalH - safePad * 2) * scale));

  return {
    anchorRow0: Math.max(0, rStart - 1),
    anchorCol0: Math.max(0, cStart - 1),
    endRow1: rEnd,
    endCol1: cEnd,
    anchorCell: `${colIndexToLetter(cStart)}${rStart}`,
    boxW,
    boxH,
    totalW,
    totalH,
    mergeRef,
  };
}

export function computeCenteredOffsetPx(
  boxTotalPx: number,
  displaySizePx: number,
  padPx: number
): number {
  const centered = Math.round((boxTotalPx - displaySizePx) / 2);
  const maxPad = Math.max(0, Math.round(boxTotalPx - displaySizePx));
  return Math.max(Math.min(Math.max(0, padPx), maxPad), centered);
}

export function buildMatchMatrix(
  workbook: ExcelJS.Workbook,
  sheets: SheetConfig[],
  profiles: AssetProfile[],
  photoIndex: IndexedPhoto[],
  settings: ProcessSettings,
  manualOverrides: Record<string, { photoId: string | null; fitOverride?: FitMode }>
): {
  rows: RowMatchResult[];
  stats: {
    totalIds: number;
    totalCells: number;
    matched: number;
    manual: number;
    missing: number;
    error: number;
    formulas: number;
  };
} {
  const bySeg = buildSegmentIndex(photoIndex);
  const photoById = new Map<string, IndexedPhoto>();
  for (const p of photoIndex) photoById.set(p.id, p);

  const profileMap = new Map<string, AssetProfile>();
  for (const p of profiles) profileMap.set(p.key, p);

  const manualIds = parseManualIds(settings.manualIdsRaw);
  const rows: RowMatchResult[] = [];
  let matched = 0;
  let manual = 0;
  let missing = 0;
  let error = 0;
  let totalCells = 0;
  let formulas = 0;

  for (const sheetCfg of sheets) {
    if (!sheetCfg.enabled) continue;
    formulas += sheetCfg.formulaCount;
    const ws = workbook.getWorksheet(sheetCfg.name);
    if (!ws) continue;

    const hasOpmTableMapping = sheetCfg.groups.some(
      (g) => Boolean(g.portCol) || 'foto1550' in g.columns
    );

    // HEADER_CODE mode: gunakan mode blok hanya jika bukan tabel OPM (yang punya kolom FOTO 1550 / NAMA PORT)
    if (
      settings.matchMode === 'HEADER_CODE' &&
      settings.mode === 'BATCH' &&
      !hasOpmTableMapping &&
      sheetCfg.headerSlots.length > 0
    ) {
      const usedSlotPhotos = new Set<string>();
      for (const slot of sheetCfg.headerSlots) {
        const overrideKey = `${sheetCfg.name}::${slot.photoRow}::foto_${slot.photoColLetter}::${slot.photoColLetter}`;
        const ov = manualOverrides[overrideKey];
        if (ov?.photoId) usedSlotPhotos.add(ov.photoId);
      }

      for (const slot of sheetCfg.headerSlots) {
        const cat = `foto`;
        const overrideKey = `${sheetCfg.name}::${slot.photoRow}::${cat}_${slot.photoColLetter}::${slot.photoColLetter}`;
        const ov = manualOverrides[overrideKey];
        const box = getMergedBoxPx(
          sheetCfg,
          slot.photoRow,
          slot.photoColLetter,
          settings.padPx,
          settings.dpiScale
        );
        totalCells += 1;

        let cellRes: CellMatchResult;
        if (ov) {
          if (ov.photoId === null) {
            missing += 1;
            cellRes = {
              sheetName: sheetCfg.name,
              row: slot.photoRow,
              poleId: slot.code,
              idCol: slot.headerCol,
              category: `${cat}_${slot.photoColLetter}`,
              colLetter: slot.photoColLetter,
              box,
              photo: null,
              source: 'missing',
              reason: 'Dikosongkan manual',
              fitOverride: ov.fitOverride,
            };
          } else {
            const mp = photoById.get(ov.photoId) ?? null;
            if (mp) {
              manual += 1;
              cellRes = {
                sheetName: sheetCfg.name,
                row: slot.photoRow,
                poleId: slot.code,
                idCol: slot.headerCol,
                category: `${cat}_${slot.photoColLetter}`,
                colLetter: slot.photoColLetter,
                box,
                photo: mp,
                source: 'manual',
                reason: 'Dipilih manual',
                fitOverride: ov.fitOverride,
              };
            } else {
              missing += 1;
              cellRes = {
                sheetName: sheetCfg.name,
                row: slot.photoRow,
                poleId: slot.code,
                idCol: slot.headerCol,
                category: `${cat}_${slot.photoColLetter}`,
                colLetter: slot.photoColLetter,
                box,
                photo: null,
                source: 'missing',
                reason: 'File manual tidak ditemukan',
              };
            }
          }
        } else {
          const cand = chooseBestPhotoByHeaderCode(photoIndex, slot.code, null, usedSlotPhotos);
          if (!cand) {
            missing += 1;
            cellRes = {
              sheetName: sheetCfg.name,
              row: slot.photoRow,
              poleId: slot.code,
              idCol: slot.headerCol,
              category: `${cat}_${slot.photoColLetter}`,
              colLetter: slot.photoColLetter,
              box,
              photo: null,
              source: 'missing',
              reason: `Header ${slot.headerCellRef} (${slot.code}) belum punya foto`,
            };
          } else {
            usedSlotPhotos.add(cand.photo.id);
            if (cand.photo.isHeic) {
              error += 1;
              cellRes = {
                sheetName: sheetCfg.name,
                row: slot.photoRow,
                poleId: slot.code,
                idCol: slot.headerCol,
                category: `${cat}_${slot.photoColLetter}`,
                colLetter: slot.photoColLetter,
                box,
                photo: cand.photo,
                source: 'error',
                reason: 'Format HEIC — gunakan Skrip Python v3.0',
              };
            } else {
              matched += 1;
              cellRes = {
                sheetName: sheetCfg.name,
                row: slot.photoRow,
                poleId: slot.code,
                idCol: slot.headerCol,
                category: `${cat}_${slot.photoColLetter}`,
                colLetter: slot.photoColLetter,
                box,
                photo: cand.photo,
                source: 'auto',
                reason: `Header ${slot.headerCellRef} -> cocok kode (skor ${cand.idScore}/${cand.kwScore})`,
                idScore: cand.idScore,
                kwScore: cand.kwScore,
              };
            }
          }
        }

        rows.push({
          key: `${sheetCfg.name}::slot::${slot.headerCellRef}::${slot.code}`,
          sheetName: sheetCfg.name,
          row: slot.photoRow,
          poleId: slot.code,
          idCol: slot.headerCol,
          groupId: slot.headerCellRef,
          cells: { [`${cat}_${slot.photoColLetter}`]: cellRes },
          orderedCategories: [`${cat}_${slot.photoColLetter}`],
        });
      }
      continue;
    }

    const profile = profileMap.get(sheetCfg.profileKey) ?? profiles[0];
    const kwMap = profile?.keywords ?? {};

    interface Target {
      row: number;
      poleId: string;
      headerAssetIdRef?: string;
      portText: string | null;
      idCol: number;
      groupId: string;
      colMap: Record<string, string>;
      isManualRow?: boolean;
    }

    const targets: Target[] = [];
    const byNorm = new Map<string, Target[]>();
    const maxRow = ws.rowCount || 1;

    for (const g of sheetCfg.groups) {
      const rStart = g.startRow ?? sheetCfg.startRow;
      const rEnd = Math.min(maxRow, g.endRow ?? maxRow);
      let lastSeenId = '';

      for (let r = rStart; r <= rEnd; r++) {
        const portText = g.portCol
          ? cellValueToString(ws.getRow(r).getCell(g.portCol).value) || null
          : null;

        // When headerAssetId sits above this FOTO 1550 column, use it for every port row in this block
        if (g.headerAssetId) {
          if (g.portCol && (!portText || isPortColumnHeader(portText))) {
            continue;
          }
          // Skip blank divider rows when no portCol exists
          if (!g.portCol) {
            const firstPhotoCol = Object.values(g.columns)[0];
            if (!firstPhotoCol) continue;
            const hasMerge = sheetCfg.merges.some(
              (m) =>
                m.minRow <= r &&
                r <= m.maxRow &&
                m.minCol <= colLetterToIndex(firstPhotoCol) &&
                colLetterToIndex(firstPhotoCol) <= m.maxCol
            );
            const rowH = ws.getRow(r).height ?? ws.properties?.defaultRowHeight ?? 15;
            if (!hasMerge && rowH < 24) continue;
          }
          const t: Target = {
            row: r,
            poleId: g.headerAssetId,
            headerAssetIdRef: g.headerAssetIdRef,
            portText,
            idCol: g.idCol,
            groupId: g.id,
            colMap: g.columns,
          };
          const norm = normId(g.headerAssetId);
          if (norm) {
            const arr = byNorm.get(norm);
            if (arr) arr.push(t);
            else byNorm.set(norm, [t]);
          }
          targets.push(t);
          continue;
        }

        const directOrMerged = resolveMergedOrFilledId(ws, sheetCfg.merges, r, g.idCol);
        let txt = directOrMerged;
        if (txt && !isIdColumnHeader(txt)) {
          lastSeenId = txt;
        } else if (!txt && portText && !isPortColumnHeader(portText) && lastSeenId) {
          // Inherit previous ID when NAMA PORT is filled across sub-rows (INPUT, PORT 1..8)
          txt = lastSeenId;
        }

        if (!txt || isIdColumnHeader(txt)) continue;
        if (g.portCol && (!portText || isPortColumnHeader(portText))) {
          // On OPM sheets with NAMA PORT column, skip blank divider rows without port name
          continue;
        }
        const norm = normId(txt);
        if (!norm) continue;
        const t: Target = {
          row: r,
          poleId: txt,
          portText,
          idCol: g.idCol,
          groupId: g.id,
          colMap: g.columns,
        };
        const arr = byNorm.get(norm);
        if (arr) arr.push(t);
        else byNorm.set(norm, [t]);
        targets.push(t);
      }
    }

    let activeTargets: Target[] = [];
    if (settings.mode === 'MANUAL') {
      const firstG = sheetCfg.groups[0];
      if (firstG) {
        let nextRow = Math.max(sheetCfg.startRow, maxRow + 1);
        for (const mid of manualIds) {
          const existing = byNorm.get(normId(mid));
          if (existing && existing.length > 0) {
            activeTargets.push(existing[0]);
          } else {
            activeTargets.push({
              row: nextRow,
              poleId: mid,
              portText: null,
              idCol: firstG.idCol,
              groupId: firstG.id,
              colMap: firstG.columns,
              isManualRow: true,
            });
            nextRow += 1;
          }
        }
      }
    } else {
      activeTargets = targets;
    }

    for (const t of activeTargets) {
      const orderedCats = orderedCategoryList(t.colMap);
      const bucket = bySeg.get(normId(t.poleId));
      const usedIds = new Set<string>();
      const cells: Record<string, CellMatchResult> = {};

      for (const cat of orderedCats) {
        const colLetter = t.colMap[cat];
        const overrideKey = `${sheetCfg.name}::${t.row}::${cat}::${colLetter}`;
        const ov = manualOverrides[overrideKey];
        if (ov && ov.photoId) usedIds.add(ov.photoId);
      }

      for (const cat of orderedCats) {
        totalCells += 1;
        const colLetter = t.colMap[cat];
        const box = getMergedBoxPx(sheetCfg, t.row, colLetter, settings.padPx, settings.dpiScale);
        const overrideKey = `${sheetCfg.name}::${t.row}::${cat}::${colLetter}`;
        const ov = manualOverrides[overrideKey];

        if (ov) {
          if (ov.photoId === null) {
            missing += 1;
            cells[cat] = {
              sheetName: sheetCfg.name,
              row: t.row,
              poleId: t.poleId,
              idCol: t.idCol,
              category: cat,
              colLetter,
              box,
              photo: null,
              source: 'missing',
              reason: 'Dikosongkan manual',
              fitOverride: ov.fitOverride,
            };
            continue;
          }
          const manualPhoto = photoById.get(ov.photoId) ?? null;
          if (manualPhoto) {
            manual += 1;
            cells[cat] = {
              sheetName: sheetCfg.name,
              row: t.row,
              poleId: t.poleId,
              idCol: t.idCol,
              category: cat,
              colLetter,
              box,
              photo: manualPhoto,
              source: 'manual',
              reason: 'Dipilih manual',
              fitOverride: ov.fitOverride,
            };
            continue;
          }
        }

        // Choose matching strategy: HEADER_CODE (1 foto sesuai kode & port/INPUT) vs CATEGORY
        let cand: { photo: IndexedPhoto; idScore: number; kwScore: number } | null = null;
        const slotTag =
          t.portText ||
          (cat === 'input'
            ? 'INPUT'
            : /^port([1-8])$/.test(cat)
            ? `PORT ${cat.replace('port', '')}`
            : null);

        if (settings.matchMode === 'HEADER_CODE') {
          cand = chooseBestPhotoByHeaderCode(photoIndex, t.poleId, slotTag, usedIds);
          if (!cand && bucket) {
            cand = chooseBestPhotoByHeaderCode(bucket, t.poleId, slotTag, usedIds);
          }
        } else {
          const kws = kwMap[cat] ?? [cat];
          cand = bucket ? chooseBestIndexedPhoto(bucket, t.poleId, kws, usedIds) : null;
          if (!cand) {
            cand = chooseBestIndexedPhoto(photoIndex, t.poleId, kws, usedIds);
          }
        }

        if (!cand) {
          missing += 1;
          cells[cat] = {
            sheetName: sheetCfg.name,
            row: t.row,
            poleId: slotTag ? `${t.poleId} / ${slotTag}` : t.poleId,
            idCol: t.idCol,
            category: cat,
            colLetter,
            box,
            photo: null,
            source: 'missing',
            reason:
              settings.matchMode === 'HEADER_CODE'
                ? slotTag
                  ? t.headerAssetIdRef
                    ? `Header ${t.headerAssetIdRef} (${t.poleId}) · ${slotTag} belum punya foto`
                    : `Foto ${t.poleId} (${slotTag}) tidak ditemukan`
                  : `Foto untuk kode ${t.poleId} tidak ditemukan`
                : bucket
                ? 'Kata kunci tidak cocok di folder ID'
                : 'Folder / nama file ID tidak ditemukan',
          };
          continue;
        }

        usedIds.add(cand.photo.id);
        if (cand.photo.isHeic) {
          error += 1;
          cells[cat] = {
            sheetName: sheetCfg.name,
            row: t.row,
            poleId: t.poleId,
            idCol: t.idCol,
            category: cat,
            colLetter,
            box,
            photo: cand.photo,
            source: 'error',
            reason: 'HEIC/HEIF tidak didukung langsung di browser — gunakan Skrip Python v3.2',
            idScore: cand.idScore,
            kwScore: cand.kwScore,
            errorMessage: 'Format HEIC butuh Pillow-HEIF di Python desktop.',
          };
        } else {
          matched += 1;
          const idReason =
            settings.matchMode === 'HEADER_CODE'
              ? t.headerAssetIdRef
                ? `Header ${t.headerAssetIdRef} -> ${slotTag ?? 'kode'}`
                : slotTag
                ? `Cocok kode + ${slotTag}`
                : 'Cocok kode header'
              : cand.idScore === 3
              ? 'Folder persis ID'
              : cand.idScore === 2
              ? 'Subfolder cocok ID'
              : 'Nama file cocok ID';
          cells[cat] = {
            sheetName: sheetCfg.name,
            row: t.row,
            poleId: t.poleId,
            idCol: t.idCol,
            category: cat,
            colLetter,
            box,
            photo: cand.photo,
            source: 'auto',
            reason: `${idReason} (skor ${cand.idScore}/${cand.kwScore})`,
            idScore: cand.idScore,
            kwScore: cand.kwScore,
          };
        }
      }

      rows.push({
        key: `${sheetCfg.name}::${t.groupId}::${t.row}::${t.poleId}`,
        sheetName: sheetCfg.name,
        row: t.row,
        poleId: t.portText ? `${t.poleId} · ${t.portText}` : t.poleId,
        idCol: t.idCol,
        groupId: t.groupId,
        cells,
        orderedCategories: orderedCats,
        isManualRow: t.isManualRow,
      });
    }
  }

  return {
    rows,
    stats: {
      totalIds: rows.length,
      totalCells,
      matched,
      manual,
      missing,
      error,
      formulas,
    },
  };
}

async function decodeImageBitmap(
  file: File,
  autoRotateExif: boolean
): Promise<{ source: CanvasImageSource; width: number; height: number; cleanup?: () => void }> {
  if ('createImageBitmap' in window) {
    try {
      const bitmap = await createImageBitmap(file, {
        imageOrientation: autoRotateExif ? 'from-image' : 'none',
      });
      return {
        source: bitmap,
        width: bitmap.width,
        height: bitmap.height,
        cleanup: () => bitmap.close(),
      };
    } catch {
      // Fallback
    }
  }

  return new Promise((resolve, reject) => {
    const url = URL.createObjectURL(file);
    const img = new Image();
    img.onload = () => {
      resolve({
        source: img,
        width: img.naturalWidth,
        height: img.naturalHeight,
        cleanup: () => URL.revokeObjectURL(url),
      });
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error(`Gagal membuka gambar ${file.name}`));
    };
    img.src = url;
  });
}

function canvasToJpegBlob(canvas: HTMLCanvasElement, quality01: number): Promise<Blob> {
  return new Promise((resolve, reject) => {
    canvas.toBlob(
      (blob) => {
        if (blob) resolve(blob);
        else reject(new Error('Gagal mengompres canvas ke JPEG'));
      },
      'image/jpeg',
      quality01
    );
  });
}

export async function compressImageToJpeg(
  file: File,
  boxW: number,
  boxH: number,
  fitMode: FitMode,
  qualityPct: number,
  maxBytes: number,
  autoRotateExif: boolean
): Promise<{ buffer: ArrayBuffer; dispW: number; dispH: number; bytes: number }> {
  const decoded = await decodeImageBitmap(file, autoRotateExif);
  try {
    const srcW = Math.max(1, decoded.width);
    const srcH = Math.max(1, decoded.height);
    const safeW = Math.max(1, boxW);
    const safeH = Math.max(1, boxH);

    let dispW = safeW;
    let dispH = safeH;

    let canvas = document.createElement('canvas');
    let ctx = canvas.getContext('2d');
    if (!ctx) throw new Error('Canvas 2D context tidak tersedia');

    if (fitMode === 'STRETCH') {
      // Exact cell dimensions without cropping so OPM screen readings remain visible edge-to-edge
      canvas.width = safeW;
      canvas.height = safeH;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, safeW, safeH);
      ctx.drawImage(decoded.source, 0, 0, srcW, srcH, 0, 0, safeW, safeH);
      dispW = safeW;
      dispH = safeH;
    } else if (fitMode === 'FILL') {
      canvas.width = safeW;
      canvas.height = safeH;
      const srcRatio = srcW / srcH;
      const dstRatio = safeW / safeH;
      let sx = 0;
      let sy = 0;
      let sw = srcW;
      let sh = srcH;
      if (srcRatio > dstRatio) {
        sw = srcH * dstRatio;
        sx = (srcW - sw) / 2;
      } else {
        sh = srcW / dstRatio;
        sy = (srcH - sh) / 2;
      }
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, safeW, safeH);
      ctx.drawImage(decoded.source, sx, sy, sw, sh, 0, 0, safeW, safeH);
      dispW = safeW;
      dispH = safeH;
    } else {
      // FIT mode: ALWAYS scale up OR down proportionally to touch the full available Excel box edges
      const ratio = Math.min(safeW / srcW, safeH / srcH);
      dispW = Math.max(1, Math.round(srcW * ratio));
      dispH = Math.max(1, Math.round(srcH * ratio));
      canvas.width = dispW;
      canvas.height = dispH;
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, dispW, dispH);
      ctx.drawImage(decoded.source, 0, 0, srcW, srcH, 0, 0, dispW, dispH);
    }

    const startQ = Math.max(40, Math.min(95, qualityPct));
    const minQ = 45;
    const targetMax = Math.max(15000, maxBytes);
    let q = startQ;
    let blob: Blob;

    while (true) {
      blob = await canvasToJpegBlob(canvas, q / 100);
      if (blob.size <= targetMax) break;
      if (q > minQ) {
        q = Math.max(minQ, q - 6);
        continue;
      }
      if (canvas.width <= 12 && canvas.height <= 12) break;
      const scale = Math.min(0.85, Math.sqrt(targetMax / blob.size) * 0.9);
      const nextW = Math.max(12, Math.round(canvas.width * scale));
      const nextH = Math.max(12, Math.round(canvas.height * scale));
      if (nextW === canvas.width && nextH === canvas.height) break;

      const nextCanvas = document.createElement('canvas');
      nextCanvas.width = nextW;
      nextCanvas.height = nextH;
      const nextCtx = nextCanvas.getContext('2d');
      if (!nextCtx) break;
      nextCtx.drawImage(canvas, 0, 0, nextW, nextH);
      canvas = nextCanvas;
      q = startQ;
    }

    return {
      buffer: await blob.arrayBuffer(),
      dispW,
      dispH,
      bytes: blob.size,
    };
  } finally {
    decoded.cleanup?.();
  }
}

/**
 * Ekspor workbook .xlsx dengan PERLINDUNGAN RUMUS KETAT:
 * - Hanya menambahkan gambar (ws.addImage) ke slot foto.
 * - TIDAK PERNAH menghapus, mengubah, atau menimpa sel yang memiliki rumus (=...).
 */
export async function exportWorkbookWithPhotos(
  originalArrayBuffer: ArrayBuffer,
  rows: RowMatchResult[],
  sheets: SheetConfig[],
  settings: ProcessSettings,
  onProgress?: (pct: number, status: string) => void
): Promise<{
  blob: Blob;
  inserted: number;
  skipped: number;
  failed: number;
  preservedFormulas: number;
}> {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(originalArrayBuffer);

  // Count formulas before saving so user gets explicit verification
  let preservedFormulas = 0;
  wb.worksheets.forEach((ws) => {
    preservedFormulas += countFormulasInWorksheet(ws);
  });

  // Only write ID text for newly added MANUAL rows AND NEVER touch formula cells
  for (const r of rows) {
    if (r.isManualRow) {
      const ws = wb.getWorksheet(r.sheetName);
      if (ws) {
        const targetCell = ws.getRow(r.row).getCell(r.idCol);
        if (!isFormulaCell(targetCell.value)) {
          targetCell.value = r.poleId;
        }
        if (!ws.getRow(r.row).height || (ws.getRow(r.row).height ?? 0) < 90) {
          ws.getRow(r.row).height = 120;
        }
      }
    }
  }

  const sheetCfgMap = new Map<string, SheetConfig>();
  for (const s of sheets) sheetCfgMap.set(s.name, s);

  const tasks: CellMatchResult[] = [];
  for (const r of rows) {
    for (const cat of r.orderedCategories) {
      const cell = r.cells[cat];
      if (cell?.photo && !cell.photo.isHeic) tasks.push(cell);
    }
  }

  let inserted = 0;
  let failed = 0;
  const maxBytes = Math.max(15, settings.maxKb) * 1024;
  const total = Math.max(1, tasks.length);

  for (let i = 0; i < tasks.length; i++) {
    const cell = tasks[i];
    const ws = wb.getWorksheet(cell.sheetName);
    if (!ws || !cell.photo) continue;

    if (i === 0 || i === tasks.length - 1 || i % 3 === 0) {
      onProgress?.(
        Math.round(5 + (i / total) * 85),
        `Mengompres & memasukkan ${cell.poleId} (${i + 1}/${tasks.length})`
      );
    }

    try {
      const fit = cell.fitOverride ?? settings.fitMode;
      const result = await compressImageToJpeg(
        cell.photo.file,
        cell.box.boxW,
        cell.box.boxH,
        fit,
        settings.quality,
        maxBytes,
        settings.autoRotateExif
      );

      const imageId = wb.addImage({
        buffer: result.buffer,
        extension: 'jpeg',
      });

      const sheetCfg = sheetCfgMap.get(cell.sheetName);
      const getColPx = (c1: number) => {
        const wsColW = ws.getColumn(c1)?.width;
        const wChars =
          wsColW && wsColW > 0
            ? wsColW
            : sheetCfg?.colWidths[c1] ??
              ws.properties?.defaultColWidth ??
              sheetCfg?.defaultColWidth ??
              8.43;
        return Math.max(1, excelColWidthCharsToPx(wChars));
      };
      const getRowPx = (r1: number) => {
        const wsRowH = ws.getRow(r1)?.height;
        const hPt =
          wsRowH && wsRowH > 0
            ? wsRowH
            : sheetCfg?.rowHeights[r1] ??
              ws.properties?.defaultRowHeight ??
              sheetCfg?.defaultRowHeight ??
              15;
        return Math.max(1, hPt * (96 / 72));
      };

      const scale = Math.max(0.5, Math.min(2.0, settings.dpiScale));
      const pad = Math.max(0, settings.padPx);
      const startCol1 = cell.box.anchorCol0 + 1;
      const startRow1 = cell.box.anchorRow0 + 1;
      const endCol1 = cell.box.endCol1;
      const endRow1 = cell.box.endRow1;

      let actualTotalW = 0;
      for (let c = startCol1; c <= endCol1; c++) actualTotalW += getColPx(c);
      let actualTotalH = 0;
      for (let r = startRow1; r <= endRow1; r++) actualTotalH += getRowPx(r);

      let tlNative: { idx0: number; offEmu: number };
      let tlRowNative: { idx0: number; offEmu: number };
      let brNative: { idx0: number; offEmu: number };
      let brRowNative: { idx0: number; offEmu: number };

      if ((fit === 'STRETCH' || fit === 'FILL') && pad <= 0) {
        // Snap exact 100% edge-to-edge to cell borders (zero dependency on font/DPI/MDW)
        tlNative = { idx0: startCol1 - 1, offEmu: 0 };
        tlRowNative = { idx0: startRow1 - 1, offEmu: 0 };
        brNative = { idx0: endCol1, offEmu: 0 };
        brRowNative = { idx0: endRow1, offEmu: 0 };
      } else {
        let leftPx: number;
        let rightPx: number;
        let topPx: number;
        let bottomPx: number;

        if (fit === 'STRETCH' || fit === 'FILL') {
          leftPx = Math.min(pad, Math.max(0, (actualTotalW - 2) / 2));
          rightPx = Math.max(leftPx + 1, actualTotalW - leftPx);
          topPx = Math.min(pad, Math.max(0, (actualTotalH - 2) / 2));
          bottomPx = Math.max(topPx + 1, actualTotalH - topPx);
        } else {
          // FIT mode: centered inside exact cell borders using true EMU coordinates
          const drawW = Math.min(actualTotalW, Math.round(result.dispW / scale));
          const drawH = Math.min(actualTotalH, Math.round(result.dispH / scale));
          leftPx = computeCenteredOffsetPx(actualTotalW, drawW, pad);
          rightPx = Math.min(actualTotalW, leftPx + drawW);
          topPx = computeCenteredOffsetPx(actualTotalH, drawH, pad);
          bottomPx = Math.min(actualTotalH, topPx + drawH);
        }

        tlNative = pxOffsetToNativeAnchor(startCol1, endCol1, leftPx, getColPx);
        brNative = pxOffsetToNativeAnchor(startCol1, endCol1, rightPx, getColPx);
        tlRowNative = pxOffsetToNativeAnchor(startRow1, endRow1, topPx, getRowPx);
        brRowNative = pxOffsetToNativeAnchor(startRow1, endRow1, bottomPx, getRowPx);
      }

      // Pass nativeCol/nativeColOff/nativeRow/nativeRowOff in TRUE EMU to bypass ExcelJS's
      // broken Anchor.colWidth (width * 10000) & Anchor.rowHeight (height * 10000) getters.
      ws.addImage(imageId, {
        tl: {
          nativeCol: tlNative.idx0,
          nativeColOff: tlNative.offEmu,
          nativeRow: tlRowNative.idx0,
          nativeRowOff: tlRowNative.offEmu,
        },
        br: {
          nativeCol: brNative.idx0,
          nativeColOff: brNative.offEmu,
          nativeRow: brRowNative.idx0,
          nativeRowOff: brRowNative.offEmu,
        },
        editAs: 'twoCell',
      } as unknown as ExcelJS.ImageRange);

      inserted += 1;
    } catch {
      failed += 1;
    }
  }

  onProgress?.(94, `Menyusun Excel (${preservedFormulas} rumus tetap utuh)...`);
  const outBuf = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  onProgress?.(100, `Selesai! ${inserted} foto masuk • ${preservedFormulas} rumus utuh.`);

  const totalSlots = rows.reduce((sum, r) => sum + r.orderedCategories.length, 0);
  return {
    blob,
    inserted,
    skipped: Math.max(0, totalSlots - inserted - failed),
    failed,
    preservedFormulas,
  };
}

export async function generateSampleTemplateWorkbook(): Promise<Blob> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'GridFoto Studio';

  const makeStarliteOpmSheet = (
    name: string,
    idLabel: string,
    assetIds: string[],
    ports: string[]
  ) => {
    const ws = wb.addWorksheet(name);
    ws.properties.defaultRowHeight = 18;

    const colsPerBlock = 3; // Port | OPM Test 1550 | Foto 1550 (biru)
    const gapCols = 1;

    assetIds.forEach((assetId, bIdx) => {
      const startCol = 1 + bIdx * (colsPerBlock + gapCols);
      const portCol = startCol;
      const opmCol = startCol + 1;
      const fotoCol = startCol + 2;

      // Title row
      ws.mergeCells(2, startCol, 2, fotoCol);
      const title = ws.getCell(2, startCol);
      title.value = 'LAMPIRAN PHOTO OPM';
      title.font = { bold: true, size: 11 };
      title.alignment = { vertical: 'middle', horizontal: 'center' };
      ws.getRow(2).height = 24;

      // Metadata rows (mirroring screenshot: Region / Stasiun Name / ODP ID / Length)
      ws.getCell(5, portCol).value = 'Region';
      ws.getCell(5, opmCol).value = 'JAWA TENGAH';
      ws.getCell(6, portCol).value = 'Stasiun Name';
      ws.getCell(6, opmCol).value = 'RANDUBATUNG';

      const idLblCell = ws.getCell(7, portCol);
      idLblCell.value = idLabel;
      idLblCell.font = { bold: true, size: 10 };

      const idValCell = ws.getCell(7, opmCol);
      idValCell.value = assetId;
      idValCell.font = { bold: true, size: 10, color: { argb: 'FF0F4C81' } };

      ws.getCell(8, portCol).value = 'Length of Optical fiber cable to ODC(Km)';

      // 2-row stacked header matching exact Starlite layout:
      // Row 9: Port (merged 9:10) | OPM Test | Foto
      // Row 10: (merged)          | 1550     | 1550
      ws.mergeCells(9, portCol, 10, portCol);
      const pHdr = ws.getCell(9, portCol);
      pHdr.value = 'Port';
      pHdr.font = { bold: true, size: 10 };
      pHdr.alignment = { vertical: 'middle', horizontal: 'center' };

      const oTop = ws.getCell(9, opmCol);
      oTop.value = 'OPM Test';
      oTop.font = { bold: true, size: 10 };
      oTop.alignment = { vertical: 'middle', horizontal: 'center' };

      const oBot = ws.getCell(10, opmCol);
      oBot.value = 1550;
      oBot.font = { bold: true, size: 10 };
      oBot.alignment = { vertical: 'middle', horizontal: 'center' };

      const fTop = ws.getCell(9, fotoCol);
      fTop.value = 'Foto';
      fTop.font = { bold: true, size: 10 };
      fTop.alignment = { vertical: 'middle', horizontal: 'center' };

      const fBot = ws.getCell(10, fotoCol);
      fBot.value = 1550;
      fBot.font = { bold: true, size: 10 };
      fBot.alignment = { vertical: 'middle', horizontal: 'center' };

      for (const rr of [9, 10]) {
        for (let cc = portCol; cc <= fotoCol; cc++) {
          const c = ws.getCell(rr, cc);
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD9E1F2' } };
          c.border = {
            top: { style: 'thin' },
            left: { style: 'thin' },
            bottom: { style: 'thin' },
            right: { style: 'thin' },
          };
        }
      }

      ws.getColumn(portCol).width = 22;
      ws.getColumn(opmCol).width = 22;
      ws.getColumn(fotoCol).width = 26;
      if (bIdx < assetIds.length - 1) {
        ws.getColumn(fotoCol + 1).width = 3;
      }

      const opmLetter = colIndexToLetter(opmCol);
      ports.forEach((port, idx) => {
        const r = 11 + idx;
        ws.getRow(r).height = 115;

        const pCell = ws.getCell(r, portCol);
        pCell.value = /^\d+$/.test(port) ? Number(port) : port;
        pCell.alignment = { vertical: 'middle', horizontal: 'center' };
        pCell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };

        const oCell = ws.getCell(r, opmCol);
        oCell.value =
          idx === 0
            ? -5.93 - bIdx * 0.4
            : {
                formula: `ROUND($${opmLetter}$11-0.87*${idx},2)`,
                result: Number((-5.93 - bIdx * 0.4 - 0.87 * idx).toFixed(2)),
              };
        oCell.alignment = { vertical: 'middle', horizontal: 'center' };
        oCell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };

        // Blue target photo column (matching user screenshot)
        const fCell = ws.getCell(r, fotoCol);
        fCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF4472C4' } };
        fCell.border = {
          top: { style: 'thin' },
          left: { style: 'thin' },
          bottom: { style: 'thin' },
          right: { style: 'thin' },
        };
      });
    });
  };

  // Sample Testcomm sheet (automatically skipped!)
  const tc = wb.addWorksheet('Testcomm ODP (1-12)');
  tc.getCell(1, 1).value = 'SHEET TESTCOMM (OTOMATIS DILEWATI — BUKAN OPM)';
  tc.getCell(2, 1).value = 'ODP ID';
  tc.getCell(2, 2).value = 'STATUS';
  tc.getCell(3, 1).value = 'W1_BLA_CJ.KNM_001_L1';
  tc.getCell(3, 2).value = { formula: 'IF(A3<>"","OK","")', result: 'OK' };
  tc.getColumn(1).width = 28;
  tc.getColumn(2).width = 16;

  makeStarliteOpmSheet(
    'OPM ODP (1-12)',
    'ODP ID',
    ['W1_BLA_CJ.KNM_001_L1', 'W1_BLA_CJ.KNM_001_L2', 'W1_BLA_CJ.KNM_001_L3'],
    ['1', '2', '3', '4', '5', '6', '7', '8']
  );

  makeStarliteOpmSheet(
    'OPM ODC (1-12)',
    'ODC ID',
    ['W1_BLA_CJ.KNM_001', 'W1_BLA_CJ.KNM_002'],
    ['INPUT', '1', '2', '3', '4']
  );

  const buf = await wb.xlsx.writeBuffer();
  return new Blob([buf], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export function triggerDownload(blob: Blob, filename: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  setTimeout(() => URL.revokeObjectURL(url), 5000);
}
