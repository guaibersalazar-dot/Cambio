import * as XLSX from 'xlsx';

export interface CellPatch {
  row: number; // 0-indexed
  col: number; // 0-indexed
  value?: string; // if provided, sets string value
  highlightOrange?: boolean; // if true, shades cell in orange
}

export interface Biff8PatchResult {
  buffer: Uint8Array;
  yellowClearedCount: number;
  orangeHighlightedCount: number;
}

interface BiffRecord {
  type: number;
  data: Uint8Array;
}

const REC_BOF = 0x0809;
const REC_EOF = 0x000a;
const REC_BOUNDSHEET = 0x0085;
const REC_PALETTE = 0x0092;
const REC_XF = 0x00e0;
const REC_DIMENSIONS = 0x0200;
const REC_ROW = 0x0208;
const REC_COLINFO = 0x007d;
const REC_INDEX = 0x020b;
const REC_DBCELL = 0x00d7;
const REC_WINDOW2 = 0x023e;
const REC_MSODRAWING = 0x00ec;
const REC_MSODRAWINGSELECTION = 0x00ed;
const REC_MERGEDCELLS = 0x00e5;

// Cell opcodes
const REC_BLANK = 0x0201;
const REC_NUMBER = 0x0203;
const REC_LABEL = 0x0204;
const REC_BOOLERR = 0x0205;
const REC_FORMULA = 0x0006;
const REC_STRING = 0x0207;
const REC_RSTRING = 0x00d6;
const REC_LABELSST = 0x00fd;
const REC_RK = 0x027e;
const REC_MULRK = 0x00bd;
const REC_MULBLANK = 0x00be;

const CELL_SINGLE_TYPES = new Set([
  REC_BLANK,
  REC_NUMBER,
  REC_LABEL,
  REC_BOOLERR,
  REC_FORMULA,
  REC_RSTRING,
  REC_LABELSST,
  REC_RK,
]);

// Standard BIFF8 color palette (indices 0..63)
const DEFAULT_BIFF8_PALETTE: number[] = [
  0x000000, 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0xffff00, 0xff00ff, 0x00ffff,
  0x000000, 0xffffff, 0xff0000, 0x00ff00, 0x0000ff, 0xffff00, 0xff00ff, 0x00ffff,
  0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xc0c0c0, 0x808080,
  0x9999ff, 0x993366, 0xffffcc, 0xccffff, 0x660066, 0xff8080, 0x0066cc, 0xccccff,
  0x000080, 0xff00ff, 0xffff00, 0x00ffff, 0x800080, 0x800000, 0x008080, 0x0000ff,
  0x00ccff, 0xccffff, 0xccffcc, 0xffff99, 0x99ccff, 0xff99cc, 0xcc99ff, 0xffcc99,
  0x3366ff, 0x33cccc, 0x99cc00, 0xffcc00, 0xff9900, 0xff6600, 0x666699, 0x969696,
  0x003366, 0x339966, 0x003300, 0x333300, 0x993300, 0x993366, 0x333399, 0x333333,
];

function readU16(buf: Uint8Array, pos: number): number {
  return buf[pos] | (buf[pos + 1] << 8);
}

function readU32(buf: Uint8Array, pos: number): number {
  return (
    (buf[pos] |
      (buf[pos + 1] << 8) |
      (buf[pos + 2] << 16) |
      (buf[pos + 3] << 24)) >>>
    0
  );
}

function writeU16(buf: Uint8Array, pos: number, val: number): void {
  buf[pos] = val & 0xff;
  buf[pos + 1] = (val >> 8) & 0xff;
}

function writeU32(buf: Uint8Array, pos: number, val: number): void {
  buf[pos] = val & 0xff;
  buf[pos + 1] = (val >> 8) & 0xff;
  buf[pos + 2] = (val >> 16) & 0xff;
  buf[pos + 3] = (val >> 24) & 0xff;
}

export function isYellowRgb(r: number, g: number, b: number): boolean {
  return r >= 220 && g >= 200 && b <= 210 && Math.abs(r - g) <= 55 && Math.min(r, g) - b >= 35;
}

function isYellowColorIndex(icv: number, palette: number[]): boolean {
  if (icv >= 64) return false;
  const rgb = palette[icv];
  if (rgb == null) return false;
  const r = (rgb >> 16) & 0xff;
  const g = (rgb >> 8) & 0xff;
  const b = rgb & 0xff;
  return isYellowRgb(r, g, b);
}

function findBestOrangeColorIndex(palette: number[]): number {
  // Prefer standard BIFF8 orange index 52 (0xFF9900) if close to orange
  const targetR = 0xff;
  const targetG = 0x99;
  const targetB = 0x00;

  let bestIdx = 52;
  let bestDist = Infinity;

  for (let idx = 8; idx < Math.min(palette.length, 64); idx++) {
    const rgb = palette[idx];
    const r = (rgb >> 16) & 0xff;
    const g = (rgb >> 8) & 0xff;
    const b = rgb & 0xff;
    const dist = (r - targetR) ** 2 + (g - targetG) ** 2 + (b - targetB) ** 2;
    if (dist < bestDist) {
      bestDist = dist;
      bestIdx = idx;
    }
  }
  return bestIdx;
}

function isXfYellowFill(xfData: Uint8Array, palette: number[]): boolean {
  if (xfData.length < 20) return false;
  const flags = readU16(xfData, 4);
  if (((flags >> 2) & 0x01) === 1) return false; // Skip style XFs
  const c = readU32(xfData, 14);
  const fls = (c >>> 26) & 0x3f;
  if (fls === 0) return false; // No fill
  const d = readU16(xfData, 18);
  const icvFore = d & 0x7f;
  const icvBack = (d >> 7) & 0x7f;

  // Solid fill (fls === 1) uses icvFore; patterned fills may show icvFore or icvBack
  if (fls === 1) {
    return isYellowColorIndex(icvFore, palette);
  }
  return isYellowColorIndex(icvFore, palette) || isYellowColorIndex(icvBack, palette);
}

function cloneXfWithClearedFill(xfData: Uint8Array): BiffRecord {
  const copy = new Uint8Array(xfData);
  let a = readU32(copy, 6);
  let c = readU32(copy, 14);
  let d = readU16(copy, 18);

  // Set fAtrPat = 1 (explicitly override parent fill), fls = 0 (no fill), icvFore = 64, icvBack = 65
  a = (a | (1 << 30)) >>> 0;
  c = (c & 0x03ffffff) >>> 0;
  d = (d & 0xc000) | 0x40 | (0x41 << 7);

  writeU32(copy, 6, a);
  writeU32(copy, 14, c);
  writeU16(copy, 18, d);
  return { type: REC_XF, data: copy };
}

function cloneXfWithOrangeFill(xfData: Uint8Array, orangeColorIdx: number): BiffRecord {
  const copy = new Uint8Array(xfData);
  let a = readU32(copy, 6);
  let c = readU32(copy, 14);
  let d = readU16(copy, 18);

  // Set fAtrPat = 1, fls = 1 (solid fill), icvFore = orangeColorIdx, icvBack = 64
  a = (a | (1 << 30)) >>> 0;
  c = ((c & 0x03ffffff) | (1 << 26)) >>> 0;
  d = (d & 0xc000) | (orangeColorIdx & 0x7f) | (0x40 << 7);

  writeU32(copy, 6, a);
  writeU32(copy, 14, c);
  writeU16(copy, 18, d);
  return { type: REC_XF, data: copy };
}

function decodeBiff8ShortString(data: Uint8Array, offset: number): string {
  const cch = data[offset];
  const flags = data[offset + 1];
  const isUnicode = (flags & 0x01) !== 0;
  let out = '';
  if (isUnicode) {
    for (let i = 0; i < cch; i++) {
      const pos = offset + 2 + i * 2;
      if (pos + 1 < data.length) {
        out += String.fromCharCode(readU16(data, pos));
      }
    }
  } else {
    for (let i = 0; i < cch; i++) {
      const pos = offset + 2 + i;
      if (pos < data.length) {
        out += String.fromCharCode(data[pos]);
      }
    }
  }
  return out;
}

function createLabelRecord(row: number, col: number, ixfe: number, text: string): BiffRecord {
  const truncated = text.length > 255 ? text.slice(0, 255) : text;
  let needsUnicode = false;
  for (let i = 0; i < truncated.length; i++) {
    if (truncated.charCodeAt(i) > 0xff) {
      needsUnicode = true;
      break;
    }
  }

  const cch = truncated.length;
  const strByteLen = needsUnicode ? cch * 2 : cch;
  const data = new Uint8Array(9 + strByteLen);
  writeU16(data, 0, row);
  writeU16(data, 2, col);
  writeU16(data, 4, ixfe);
  writeU16(data, 6, cch);
  data[8] = needsUnicode ? 0x01 : 0x00;

  if (needsUnicode) {
    for (let i = 0; i < cch; i++) {
      writeU16(data, 9 + i * 2, truncated.charCodeAt(i));
    }
  } else {
    for (let i = 0; i < cch; i++) {
      data[9 + i] = truncated.charCodeAt(i) & 0xff;
    }
  }

  return { type: REC_LABEL, data };
}

function createBlankRecord(row: number, col: number, ixfe: number): BiffRecord {
  const data = new Uint8Array(6);
  writeU16(data, 0, row);
  writeU16(data, 2, col);
  writeU16(data, 4, ixfe);
  return { type: REC_BLANK, data };
}

function createRkRecord(row: number, col: number, ixfe: number, rkBytes: Uint8Array): BiffRecord {
  const data = new Uint8Array(10);
  writeU16(data, 0, row);
  writeU16(data, 2, col);
  writeU16(data, 4, ixfe);
  data.set(rkBytes, 6);
  return { type: REC_RK, data };
}

function createRowRecord(row: number, colMic: number, colMac: number, ixfe: number): BiffRecord {
  const data = new Uint8Array(16);
  writeU16(data, 0, row);
  writeU16(data, 2, colMic);
  writeU16(data, 4, colMac);
  writeU16(data, 6, 0x00ff);
  writeU16(data, 8, 0);
  writeU16(data, 10, 0);
  writeU16(data, 12, 0x0100);
  writeU16(data, 14, ixfe);
  return { type: REC_ROW, data };
}

function parseBiffRecords(stream: Uint8Array): { records: BiffRecord[]; offsets: number[] } {
  const records: BiffRecord[] = [];
  const offsets: number[] = [];
  let pos = 0;
  while (pos + 4 <= stream.length) {
    const type = readU16(stream, pos);
    const len = readU16(stream, pos + 2);
    if (pos + 4 + len > stream.length) {
      throw new Error('Estructura BIFF8 truncada o inválida.');
    }
    offsets.push(pos);
    records.push({
      type,
      data: stream.slice(pos + 4, pos + 4 + len),
    });
    pos += 4 + len;
  }
  return { records, offsets };
}

function serializeBiffRecords(records: BiffRecord[]): {
  buffer: Uint8Array;
  offsets: number[];
} {
  let totalSize = 0;
  const offsets: number[] = new Array(records.length);
  for (let i = 0; i < records.length; i++) {
    offsets[i] = totalSize;
    totalSize += 4 + records[i].data.length;
  }

  const buffer = new Uint8Array(totalSize);
  let pos = 0;
  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    writeU16(buffer, pos, rec.type);
    writeU16(buffer, pos + 2, rec.data.length);
    buffer.set(rec.data, pos + 4);
    pos += 4 + rec.data.length;
  }

  return { buffer, offsets };
}

function cellKey(row: number, col: number): string {
  return `${row}:${col}`;
}

export function isOle2CfbBuffer(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 8 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0 &&
    bytes[4] === 0xa1 &&
    bytes[5] === 0xb1 &&
    bytes[6] === 0x1a &&
    bytes[7] === 0xe1
  );
}

/**
 * Surgically patches cell values & cell fill colors in a BIFF8 .xls (OLE2 CFB) buffer:
 * - Preserves 100% of images (MSODRAWING/MSODRAWINGGROUP/OBJ), borders, fonts, widths, heights, merged cells.
 * - Clears any yellow-highlighted cell fills in the target sheet while keeping borders/fonts intact.
 * - Shades unmatched CKD cells in orange while keeping borders/fonts intact.
 */
export function patchBiff8XlsBuffer(
  originalBytes: Uint8Array,
  targetSheetName: string,
  patches: CellPatch[],
  clearYellowFills = true
): Biff8PatchResult {
  const cfb = XLSX.CFB.read(originalBytes, { type: 'array' });
  const wbEntry = XLSX.CFB.find(cfb, '/Workbook') ?? XLSX.CFB.find(cfb, '/Book');
  if (!wbEntry || !wbEntry.content) {
    throw new Error('No se encontró el flujo Workbook dentro del archivo .xls.');
  }

  const stream =
    wbEntry.content instanceof Uint8Array
      ? wbEntry.content
      : new Uint8Array(wbEntry.content);

  const { records, offsets } = parseBiffRecords(stream);
  if (records.length === 0 || records[0].type !== REC_BOF) {
    throw new Error('El flujo Workbook no comienza con un registro BOF válido.');
  }

  const offsetToRecordIndex = new Map<number, number>();
  for (let i = 0; i < offsets.length; i++) {
    offsetToRecordIndex.set(offsets[i], i);
  }

  // Parse Globals substream: BOUNDSHEETs, PALETTE, and XF records
  interface BoundSheetInfo {
    recordIndex: number;
    name: string;
    oldOffset: number;
    bofRecordIndex: number;
  }

  const boundSheets: BoundSheetInfo[] = [];
  const palette = [...DEFAULT_BIFF8_PALETTE];
  const xfRecords: BiffRecord[] = [];
  let lastXfRecordIndex = -1;
  let globalsEndIndex = records.length - 1;

  for (let i = 0; i < records.length; i++) {
    const rec = records[i];
    if (rec.type === REC_EOF) {
      globalsEndIndex = i;
      break;
    }
    if (rec.type === REC_BOUNDSHEET && rec.data.length >= 8) {
      const oldOffset = readU32(rec.data, 0);
      const name = decodeBiff8ShortString(rec.data, 6);
      const bofRecordIndex = offsetToRecordIndex.get(oldOffset) ?? -1;
      boundSheets.push({ recordIndex: i, name, oldOffset, bofRecordIndex });
    } else if (rec.type === REC_PALETTE && rec.data.length >= 2) {
      const ccv = readU16(rec.data, 0);
      for (let cIdx = 0; cIdx < ccv && 2 + cIdx * 4 + 3 <= rec.data.length; cIdx++) {
        const base = 2 + cIdx * 4;
        const r = rec.data[base];
        const g = rec.data[base + 1];
        const b = rec.data[base + 2];
        palette[8 + cIdx] = (r << 16) | (g << 8) | b;
      }
    } else if (rec.type === REC_XF) {
      xfRecords.push(rec);
      lastXfRecordIndex = i;
    }
  }

  const targetNorm = targetSheetName.trim().toUpperCase();
  const targetBoundSheet =
    boundSheets.find((b) => b.name === targetSheetName) ??
    boundSheets.find((b) => b.name.trim().toUpperCase() === targetNorm);

  if (!targetBoundSheet || targetBoundSheet.bofRecordIndex === -1) {
    throw new Error(`No se encontró la hoja "${targetSheetName}" en la tabla BOUNDSHEET.`);
  }

  const sheetStartIdx = targetBoundSheet.bofRecordIndex;
  let sheetEndIdx = -1;
  let bofDepth = 0;
  for (let i = sheetStartIdx; i < records.length; i++) {
    if (records[i].type === REC_BOF) {
      bofDepth++;
    } else if (records[i].type === REC_EOF) {
      bofDepth--;
      if (bofDepth === 0) {
        sheetEndIdx = i;
        break;
      }
    }
  }

  if (sheetEndIdx === -1) {
    throw new Error('No se encontró el fin de subflujo (EOF) de la hoja.');
  }

  // Track XF cloning so original borders/fonts/alignments are 100% preserved
  const orangeColorIdx = findBestOrangeColorIndex(palette);
  const appendedXfRecords: BiffRecord[] = [];
  const clearedXfCache = new Map<number, number>();
  const orangeXfCache = new Map<number, number>();

  const getClearedXf = (ixfe: number): { ixfe: number; wasYellow: boolean } => {
    if (!clearYellowFills) return { ixfe, wasYellow: false };
    const src = xfRecords[ixfe];
    if (!src || !isXfYellowFill(src.data, palette)) {
      return { ixfe, wasYellow: false };
    }
    const cached = clearedXfCache.get(ixfe);
    if (cached !== undefined) return { ixfe: cached, wasYellow: true };

    const newIxfe = xfRecords.length + appendedXfRecords.length;
    appendedXfRecords.push(cloneXfWithClearedFill(src.data));
    clearedXfCache.set(ixfe, newIxfe);
    return { ixfe: newIxfe, wasYellow: true };
  };

  const getOrangeXf = (ixfe: number): number => {
    const cached = orangeXfCache.get(ixfe);
    if (cached !== undefined) return cached;
    const src = xfRecords[ixfe] ?? xfRecords[0x0f] ?? xfRecords[0];
    if (!src) return ixfe;

    const newIxfe = xfRecords.length + appendedXfRecords.length;
    appendedXfRecords.push(cloneXfWithOrangeFill(src.data, orangeColorIdx));
    orangeXfCache.set(ixfe, newIxfe);
    return newIxfe;
  };

  const patchMap = new Map<string, CellPatch>();
  for (const p of patches) {
    patchMap.set(cellKey(p.row, p.col), p);
  }

  const colDefaultXf = new Map<number, number>();
  const rowDefaultXf = new Map<number, number>();
  const existingRowIndices = new Set<number>();

  const sheetRecords = records.slice(sheetStartIdx, sheetEndIdx + 1);
  for (const rec of sheetRecords) {
    if (rec.type === REC_COLINFO && rec.data.length >= 8) {
      const colFirst = readU16(rec.data, 0);
      const colLast = readU16(rec.data, 2);
      const ixfe = readU16(rec.data, 6);
      for (let c = colFirst; c <= colLast; c++) {
        colDefaultXf.set(c, ixfe);
      }
    } else if (rec.type === REC_ROW && rec.data.length >= 16) {
      const rw = readU16(rec.data, 0);
      const grbit = readU16(rec.data, 12);
      const ixfe = readU16(rec.data, 14) & 0x0fff;
      existingRowIndices.add(rw);
      if ((grbit & 0x0080) !== 0) {
        rowDefaultXf.set(rw, ixfe);
      }
    }
  }

  const appliedKeys = new Set<string>();
  const rebuiltSheet: BiffRecord[] = [];
  let skipFormulaStringChild = false;
  let yellowClearedCount = 0;
  let orangeHighlightedCount = 0;

  const resolveCellStyle = (origIxfe: number, patch?: CellPatch): number => {
    if (patch?.highlightOrange) {
      orangeHighlightedCount++;
      return getOrangeXf(origIxfe);
    }
    const cleared = getClearedXf(origIxfe);
    if (cleared.wasYellow) {
      yellowClearedCount++;
    }
    return cleared.ixfe;
  };

  for (let i = 0; i < sheetRecords.length; i++) {
    const rec = sheetRecords[i];

    if (skipFormulaStringChild) {
      skipFormulaStringChild = false;
      if (rec.type === REC_STRING) {
        continue;
      }
    }

    if (rec.type === REC_INDEX || rec.type === REC_DBCELL) {
      continue;
    }

    // Handle MULBLANK: unpack if patched OR if any blank cell inside has yellow fill
    if (rec.type === REC_MULBLANK && rec.data.length >= 8) {
      const rw = readU16(rec.data, 0);
      const colFirst = readU16(rec.data, 2);
      const colLast = readU16(rec.data, rec.data.length - 2);
      let touchesMul = false;
      for (let c = colFirst; c <= colLast; c++) {
        const ixfe = readU16(rec.data, 4 + (c - colFirst) * 2);
        const p = patchMap.get(cellKey(rw, c));
        if (p || (clearYellowFills && xfRecords[ixfe] && isXfYellowFill(xfRecords[ixfe].data, palette))) {
          touchesMul = true;
          break;
        }
      }
      if (!touchesMul) {
        rebuiltSheet.push(rec);
      } else {
        for (let c = colFirst; c <= colLast; c++) {
          const origIxfe = readU16(rec.data, 4 + (c - colFirst) * 2);
          const k = cellKey(rw, c);
          const p = patchMap.get(k);
          const nextIxfe = resolveCellStyle(origIxfe, p);
          if (p && p.value !== undefined) {
            rebuiltSheet.push(createLabelRecord(rw, c, nextIxfe, p.value));
            appliedKeys.add(k);
          } else {
            if (p) appliedKeys.add(k);
            rebuiltSheet.push(createBlankRecord(rw, c, nextIxfe));
          }
        }
      }
      continue;
    }

    // Handle MULRK: unpack if patched OR if any RK cell inside has yellow fill
    if (rec.type === REC_MULRK && rec.data.length >= 12) {
      const rw = readU16(rec.data, 0);
      const colFirst = readU16(rec.data, 2);
      const colLast = readU16(rec.data, rec.data.length - 2);
      let touchesMul = false;
      for (let c = colFirst; c <= colLast; c++) {
        const entryOffset = 4 + (c - colFirst) * 6;
        const ixfe = readU16(rec.data, entryOffset);
        const p = patchMap.get(cellKey(rw, c));
        if (p || (clearYellowFills && xfRecords[ixfe] && isXfYellowFill(xfRecords[ixfe].data, palette))) {
          touchesMul = true;
          break;
        }
      }
      if (!touchesMul) {
        rebuiltSheet.push(rec);
      } else {
        for (let c = colFirst; c <= colLast; c++) {
          const entryOffset = 4 + (c - colFirst) * 6;
          const origIxfe = readU16(rec.data, entryOffset);
          const rkBytes = rec.data.slice(entryOffset + 2, entryOffset + 6);
          const k = cellKey(rw, c);
          const p = patchMap.get(k);
          const nextIxfe = resolveCellStyle(origIxfe, p);
          if (p && p.value !== undefined) {
            rebuiltSheet.push(createLabelRecord(rw, c, nextIxfe, p.value));
            appliedKeys.add(k);
          } else {
            if (p) appliedKeys.add(k);
            rebuiltSheet.push(createRkRecord(rw, c, nextIxfe, rkBytes));
          }
        }
      }
      continue;
    }

    // Handle single-cell records
    if (CELL_SINGLE_TYPES.has(rec.type) && rec.data.length >= 6) {
      const rw = readU16(rec.data, 0);
      const col = readU16(rec.data, 2);
      const origIxfe = readU16(rec.data, 4);
      const k = cellKey(rw, col);
      const p = patchMap.get(k);
      const nextIxfe = resolveCellStyle(origIxfe, p);

      if (p && p.value !== undefined) {
        rebuiltSheet.push(createLabelRecord(rw, col, nextIxfe, p.value));
        appliedKeys.add(k);
        if (rec.type === REC_FORMULA) {
          skipFormulaStringChild = true;
        }
        continue;
      }

      if (p) {
        appliedKeys.add(k);
      }

      if (nextIxfe !== origIxfe) {
        const updated = new Uint8Array(rec.data);
        writeU16(updated, 4, nextIxfe);
        rebuiltSheet.push({ type: rec.type, data: updated });
        continue;
      }
    }

    rebuiltSheet.push(rec);
  }

  // Insert any remaining patches that targeted previously non-existent (empty) cells
  const missingPatches = patches
    .filter((p) => !appliedKeys.has(cellKey(p.row, p.col)) && (p.value !== undefined || p.highlightOrange))
    .sort((a, b) => (a.row !== b.row ? a.row - b.row : a.col - b.col));

  if (missingPatches.length > 0) {
    const getCellCoords = (rec: BiffRecord): { row: number; col: number } | null => {
      if (CELL_SINGLE_TYPES.has(rec.type) && rec.data.length >= 4) {
        return { row: readU16(rec.data, 0), col: readU16(rec.data, 2) };
      }
      if ((rec.type === REC_MULBLANK || rec.type === REC_MULRK) && rec.data.length >= 4) {
        return { row: readU16(rec.data, 0), col: readU16(rec.data, 2) };
      }
      return null;
    };

    const findCellTableBounds = (): { start: number; end: number } => {
      let start = rebuiltSheet.length - 1;
      let end = rebuiltSheet.length - 1;
      for (let i = 0; i < rebuiltSheet.length; i++) {
        if (rebuiltSheet[i].type === REC_DIMENSIONS) {
          start = i + 1;
          break;
        }
      }
      for (let i = start; i < rebuiltSheet.length; i++) {
        const t = rebuiltSheet[i].type;
        if (
          t === REC_MSODRAWING ||
          t === REC_MSODRAWINGSELECTION ||
          t === REC_MERGEDCELLS ||
          t === REC_WINDOW2 ||
          t === REC_EOF
        ) {
          end = i;
          break;
        }
      }
      return { start, end };
    };

    const missingRows = Array.from(new Set(missingPatches.map((p) => p.row))).sort((a, b) => a - b);
    for (const rw of missingRows) {
      if (!existingRowIndices.has(rw)) {
        const rowPatches = missingPatches.filter((p) => p.row === rw);
        const minCol = rowPatches[0].col;
        const maxCol = rowPatches[rowPatches.length - 1].col + 1;
        const ixfe = rowDefaultXf.get(rw) ?? 0x000f;
        const newRowRec = createRowRecord(rw, minCol, maxCol, ixfe);

        const { start, end } = findCellTableBounds();
        let insertAt = end;
        let lastRowIdx = -1;
        for (let i = start; i < end; i++) {
          const rec = rebuiltSheet[i];
          if (rec.type === REC_ROW && rec.data.length >= 2) {
            const existingRw = readU16(rec.data, 0);
            if (existingRw < rw) {
              lastRowIdx = i;
            } else if (existingRw > rw) {
              insertAt = i;
              break;
            }
          } else if (CELL_SINGLE_TYPES.has(rec.type) || rec.type === REC_MULBLANK || rec.type === REC_MULRK) {
            insertAt = lastRowIdx !== -1 ? lastRowIdx + 1 : i;
            break;
          }
        }
        if (insertAt === end && lastRowIdx !== -1) {
          insertAt = lastRowIdx + 1;
        }
        rebuiltSheet.splice(insertAt, 0, newRowRec);
        existingRowIndices.add(rw);
      }
    }

    for (const p of missingPatches) {
      const baseIxfe = rowDefaultXf.get(p.row) ?? colDefaultXf.get(p.col) ?? 0x000f;
      const nextIxfe = resolveCellStyle(baseIxfe, p);
      const cellRec =
        p.value !== undefined
          ? createLabelRecord(p.row, p.col, nextIxfe, p.value)
          : createBlankRecord(p.row, p.col, nextIxfe);

      const { start, end } = findCellTableBounds();
      let insertAt = end;
      for (let i = start; i < end; i++) {
        const coords = getCellCoords(rebuiltSheet[i]);
        if (coords && (coords.row > p.row || (coords.row === p.row && coords.col > p.col))) {
          insertAt = i;
          break;
        }
      }
      rebuiltSheet.splice(insertAt, 0, cellRec);
    }
  }

  // Expand ROW colMic/colMac and DIMENSIONS bounds
  if (patches.length > 0) {
    let minPatchRow = Infinity;
    let maxPatchRow = -1;
    let minPatchCol = Infinity;
    let maxPatchCol = -1;
    const rowBoundsPatch = new Map<number, { minCol: number; maxCol: number }>();

    for (const p of patches) {
      if (p.row < minPatchRow) minPatchRow = p.row;
      if (p.row > maxPatchRow) maxPatchRow = p.row;
      if (p.col < minPatchCol) minPatchCol = p.col;
      if (p.col > maxPatchCol) maxPatchCol = p.col;

      const existing = rowBoundsPatch.get(p.row);
      if (!existing) {
        rowBoundsPatch.set(p.row, { minCol: p.col, maxCol: p.col + 1 });
      } else {
        if (p.col < existing.minCol) existing.minCol = p.col;
        if (p.col + 1 > existing.maxCol) existing.maxCol = p.col + 1;
      }
    }

    for (const rec of rebuiltSheet) {
      if (rec.type === REC_ROW && rec.data.length >= 16) {
        const rw = readU16(rec.data, 0);
        const rb = rowBoundsPatch.get(rw);
        if (rb) {
          const curMic = readU16(rec.data, 2);
          const curMac = readU16(rec.data, 4);
          if (rb.minCol < curMic) writeU16(rec.data, 2, rb.minCol);
          if (rb.maxCol > curMac) writeU16(rec.data, 4, rb.maxCol);
        }
      } else if (rec.type === REC_DIMENSIONS && rec.data.length >= 14 && maxPatchRow >= 0) {
        const rwMic = readU32(rec.data, 0);
        const rwMac = readU32(rec.data, 4);
        const colMic = readU16(rec.data, 8);
        const colMac = readU16(rec.data, 10);
        if (minPatchRow < rwMic) writeU32(rec.data, 0, minPatchRow);
        if (maxPatchRow + 1 > rwMac) writeU32(rec.data, 4, maxPatchRow + 1);
        if (minPatchCol < colMic) writeU16(rec.data, 8, minPatchCol);
        if (maxPatchCol + 1 > colMac) writeU16(rec.data, 10, maxPatchCol + 1);
      }
    }
  }

  // Insert newly cloned XF records right after the last XF record in Globals
  const xfInsertPos = lastXfRecordIndex !== -1 ? lastXfRecordIndex + 1 : globalsEndIndex;
  const xfDelta = appendedXfRecords.length;
  const sheetDelta = rebuiltSheet.length - (sheetEndIdx - sheetStartIdx + 1);

  const finalRecords: BiffRecord[] = [
    ...records.slice(0, xfInsertPos),
    ...appendedXfRecords,
    ...records.slice(xfInsertPos, sheetStartIdx),
    ...rebuiltSheet,
    ...records.slice(sheetEndIdx + 1),
  ];

  const { buffer: newStream, offsets: newOffsets } = serializeBiffRecords(finalRecords);

  // Update every BOUNDSHEET lbPlyPos with its exact new byte offset
  for (const bs of boundSheets) {
    let newBofRecIdx = bs.bofRecordIndex;
    if (bs.bofRecordIndex >= xfInsertPos) {
      newBofRecIdx += xfDelta;
    }
    if (bs.bofRecordIndex > sheetEndIdx) {
      newBofRecIdx += sheetDelta;
    }

    const bsRecIdx = bs.recordIndex >= xfInsertPos ? bs.recordIndex + xfDelta : bs.recordIndex;
    const newByteOffset = newOffsets[newBofRecIdx];
    if (newByteOffset != null) {
      const bsStreamOffset = newOffsets[bsRecIdx] + 4;
      writeU32(newStream, bsStreamOffset, newByteOffset);
    }
  }

  wbEntry.content = newStream;
  wbEntry.size = newStream.length;

  const out = XLSX.CFB.write(cfb, { type: 'array' });
  return {
    buffer: out instanceof Uint8Array ? out : new Uint8Array(out),
    yellowClearedCount,
    orangeHighlightedCount,
  };
}

export interface Biff8SheetTask {
  sheetName: string;
  patches: CellPatch[];
  clearYellowFills?: boolean;
}

export function patchBiff8XlsSheets(
  originalBytes: Uint8Array,
  tasks: Biff8SheetTask[]
): Biff8PatchResult {
  let current = originalBytes;
  let totalYellow = 0;
  let totalOrange = 0;

  for (const task of tasks) {
    const res = patchBiff8XlsBuffer(
      current,
      task.sheetName,
      task.patches,
      task.clearYellowFills ?? true
    );
    current = res.buffer;
    totalYellow += res.yellowClearedCount;
    totalOrange += res.orangeHighlightedCount;
  }

  return {
    buffer: current,
    yellowClearedCount: totalYellow,
    orangeHighlightedCount: totalOrange,
  };
}
