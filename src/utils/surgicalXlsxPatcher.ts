import JSZip from 'jszip';
import * as XLSX from 'xlsx';
import { type CellPatch, isYellowRgb } from './surgicalXlsPatcher';

export interface SheetPatchTask {
  sheetName: string;
  patches: CellPatch[];
  clearYellowFills?: boolean;
}

export interface XlsxPatchResult {
  buffer: Uint8Array;
  yellowClearedCount: number;
  orangeHighlightedCount: number;
}

export function isZipBuffer(bytes: Uint8Array): boolean {
  return (
    bytes.length >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  );
}

function colToIndex(colLetters: string): number {
  let col = 0;
  for (let i = 0; i < colLetters.length; i++) {
    col = col * 26 + (colLetters.charCodeAt(i) - 64);
  }
  return col - 1;
}

function parseCellRef(ref: string): { row: number; col: number } | null {
  const m = /^([A-Z]+)(\d+)$/i.exec(ref.trim());
  if (!m) return null;
  return {
    col: colToIndex(m[1].toUpperCase()),
    row: parseInt(m[2], 10) - 1,
  };
}

function resolveZipTarget(baseDir: string, target: string): string {
  if (target.startsWith('/')) {
    return target.slice(1);
  }
  return `${baseDir}${target}`;
}

function parseHexRgb(hex: string): [number, number, number] | null {
  const clean = hex.trim().replace(/^#/, '');
  if (clean.length === 8) {
    const r = parseInt(clean.slice(2, 4), 16);
    const g = parseInt(clean.slice(4, 6), 16);
    const b = parseInt(clean.slice(6, 8), 16);
    return Number.isNaN(r) ? null : [r, g, b];
  }
  if (clean.length === 6) {
    const r = parseInt(clean.slice(0, 2), 16);
    const g = parseInt(clean.slice(2, 4), 16);
    const b = parseInt(clean.slice(4, 6), 16);
    return Number.isNaN(r) ? null : [r, g, b];
  }
  return null;
}

function isFillYellow(fillEl: Element): boolean {
  const patternFill = fillEl.getElementsByTagName('patternFill')[0];
  if (!patternFill) return false;
  const patternType = patternFill.getAttribute('patternType') || '';
  if (!patternType || patternType === 'none') return false;

  const fgColor = patternFill.getElementsByTagName('fgColor')[0];
  if (!fgColor) return false;

  const rgbAttr = fgColor.getAttribute('rgb');
  if (rgbAttr) {
    const parsed = parseHexRgb(rgbAttr);
    if (parsed && isYellowRgb(parsed[0], parsed[1], parsed[2])) {
      return true;
    }
  }

  const indexedAttr = fgColor.getAttribute('indexed');
  if (indexedAttr) {
    const idx = parseInt(indexedAttr, 10);
    if (idx === 5 || idx === 13 || idx === 26 || idx === 34 || idx === 43) {
      return true;
    }
  }

  return false;
}

/**
 * Surgically patches one or multiple worksheets in an .xlsx / .xlsm ZIP archive
 * in a single pass while keeping 100% of xl/media/* images, xl/drawings/*,
 * borders, fonts, column widths, row heights, merged cells, and other sheets intact.
 */
export async function patchXlsxSheets(
  originalBytes: Uint8Array,
  tasks: SheetPatchTask[]
): Promise<XlsxPatchResult> {
  if (tasks.length === 0) {
    return { buffer: originalBytes, yellowClearedCount: 0, orangeHighlightedCount: 0 };
  }

  const zip = await JSZip.loadAsync(originalBytes);
  const workbookFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');

  if (!workbookFile || !relsFile) {
    throw new Error('Estructura OOXML incompleta en el archivo .xlsx.');
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  const wbXml = parser.parseFromString(await workbookFile.async('string'), 'application/xml');
  const relsXml = parser.parseFromString(await relsFile.async('string'), 'application/xml');

  const sheets = Array.from(wbXml.getElementsByTagName('sheet'));
  const rels = Array.from(relsXml.getElementsByTagName('Relationship'));

  const stylesFile = zip.file('xl/styles.xml');
  let stylesDoc: Document | null = null;
  let stylesModified = false;
  const yellowFillIds = new Set<number>();
  const xfList: Element[] = [];
  let fillsEl: Element | null = null;
  let cellXfsEl: Element | null = null;
  let stylesNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  let orangeFillId: number | null = null;
  const clearedXfCache = new Map<string, string>();
  const orangeXfCache = new Map<string, string>();

  if (stylesFile) {
    stylesDoc = parser.parseFromString(await stylesFile.async('string'), 'application/xml');
    stylesNs = stylesDoc.documentElement.namespaceURI || stylesNs;
    fillsEl = stylesDoc.getElementsByTagName('fills')[0] ?? null;
    cellXfsEl = stylesDoc.getElementsByTagName('cellXfs')[0] ?? null;

    if (fillsEl) {
      const fillEls = Array.from(fillsEl.getElementsByTagName('fill'));
      fillEls.forEach((f, idx) => {
        if (isFillYellow(f)) {
          yellowFillIds.add(idx);
        }
      });
    }

    if (cellXfsEl) {
      for (const child of Array.from(cellXfsEl.childNodes)) {
        if (child.nodeType === 1 && (child as Element).localName === 'xf') {
          xfList.push(child as Element);
        }
      }
    }
  }

  const getClearedStyleId = (
    origStyleId: string | null,
    clearYellowFills: boolean
  ): { nextId: string | null; wasYellow: boolean } => {
    if (!clearYellowFills || !stylesDoc || !cellXfsEl) {
      return { nextId: origStyleId, wasYellow: false };
    }
    const idx = origStyleId ? parseInt(origStyleId, 10) : 0;
    const xf = xfList[idx];
    if (!xf) return { nextId: origStyleId, wasYellow: false };

    const fillId = parseInt(xf.getAttribute('fillId') || '0', 10);
    if (!yellowFillIds.has(fillId)) {
      return { nextId: origStyleId, wasYellow: false };
    }

    const key = String(idx);
    const cached = clearedXfCache.get(key);
    if (cached !== undefined) {
      return { nextId: cached, wasYellow: true };
    }

    const clone = xf.cloneNode(true) as Element;
    clone.setAttribute('fillId', '0');
    clone.setAttribute('applyFill', '1');
    cellXfsEl.appendChild(clone);
    const newIdx = xfList.length;
    xfList.push(clone);
    cellXfsEl.setAttribute('count', String(xfList.length));
    stylesModified = true;

    const newId = String(newIdx);
    clearedXfCache.set(key, newId);
    return { nextId: newId, wasYellow: true };
  };

  const ensureOrangeFillId = (): number | null => {
    if (orangeFillId !== null) return orangeFillId;
    if (!stylesDoc || !fillsEl) return null;

    const fillEl = stylesDoc.createElementNS(stylesNs, 'fill');
    const patternFill = stylesDoc.createElementNS(stylesNs, 'patternFill');
    patternFill.setAttribute('patternType', 'solid');
    const fgColor = stylesDoc.createElementNS(stylesNs, 'fgColor');
    fgColor.setAttribute('rgb', 'FFFF9900');
    const bgColor = stylesDoc.createElementNS(stylesNs, 'bgColor');
    bgColor.setAttribute('indexed', '64');
    patternFill.appendChild(fgColor);
    patternFill.appendChild(bgColor);
    fillEl.appendChild(patternFill);
    fillsEl.appendChild(fillEl);

    const totalFills = fillsEl.getElementsByTagName('fill').length;
    fillsEl.setAttribute('count', String(totalFills));
    orangeFillId = totalFills - 1;
    stylesModified = true;
    return orangeFillId;
  };

  const getOrangeStyleId = (origStyleId: string | null): string | null => {
    if (!stylesDoc || !cellXfsEl) return origStyleId;
    const fillId = ensureOrangeFillId();
    if (fillId === null) return origStyleId;

    const idx = origStyleId ? parseInt(origStyleId, 10) : 0;
    const key = String(idx);
    const cached = orangeXfCache.get(key);
    if (cached !== undefined) return cached;

    const baseXf = xfList[idx] ?? xfList[0];
    const clone = baseXf
      ? (baseXf.cloneNode(true) as Element)
      : stylesDoc.createElementNS(stylesNs, 'xf');
    clone.setAttribute('fillId', String(fillId));
    clone.setAttribute('applyFill', '1');
    cellXfsEl.appendChild(clone);

    const newIdx = xfList.length;
    xfList.push(clone);
    cellXfsEl.setAttribute('count', String(xfList.length));
    stylesModified = true;

    const newId = String(newIdx);
    orangeXfCache.set(key, newId);
    return newId;
  };

  let yellowClearedCount = 0;
  let orangeHighlightedCount = 0;

  for (const task of tasks) {
    const clearYellowFills = task.clearYellowFills ?? true;
    const targetNorm = task.sheetName.trim().toUpperCase();
    const matchedSheet =
      sheets.find((s) => s.getAttribute('name') === task.sheetName) ??
      sheets.find((s) => (s.getAttribute('name') || '').trim().toUpperCase() === targetNorm);

    if (!matchedSheet) continue;

    const rId =
      matchedSheet.getAttribute('r:id') ??
      matchedSheet.getAttributeNS(
        'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
        'id'
      );
    if (!rId) continue;

    const rel = rels.find((r) => r.getAttribute('Id') === rId);
    const targetRel = rel?.getAttribute('Target');
    if (!targetRel) continue;

    const sheetPath = resolveZipTarget('xl/', targetRel);
    const sheetFile = zip.file(sheetPath);
    if (!sheetFile) continue;

    const sheetDoc = parser.parseFromString(await sheetFile.async('string'), 'application/xml');
    const ns =
      sheetDoc.documentElement.namespaceURI ||
      'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
    const sheetData = sheetDoc.getElementsByTagName('sheetData')[0];
    if (!sheetData) continue;

    const rowMap = new Map<number, Element>();
    for (const rowEl of Array.from(sheetData.getElementsByTagName('row'))) {
      const rAttr = rowEl.getAttribute('r');
      if (rAttr) {
        rowMap.set(parseInt(rAttr, 10) - 1, rowEl);
      }
    }

    const patchMap = new Map<string, CellPatch>();
    for (const p of task.patches) {
      patchMap.set(`${p.row}:${p.col}`, p);
    }

    const appliedKeys = new Set<string>();

    for (const [rowIdx, rowEl] of rowMap.entries()) {
      const cells = Array.from(rowEl.getElementsByTagName('c'));
      for (const cellEl of cells) {
        const refAttr = cellEl.getAttribute('r');
        const parsed = refAttr ? parseCellRef(refAttr) : null;
        const colIdx = parsed ? parsed.col : -1;
        const key = `${rowIdx}:${colIdx}`;
        const patch = colIdx >= 0 ? patchMap.get(key) : undefined;
        const origStyle = cellEl.getAttribute('s');

        if (patch?.highlightOrange) {
          const nextStyle = getOrangeStyleId(origStyle);
          if (nextStyle !== null) {
            cellEl.setAttribute('s', nextStyle);
          }
          orangeHighlightedCount++;
        } else if (clearYellowFills) {
          const cleared = getClearedStyleId(origStyle, clearYellowFills);
          if (cleared.wasYellow && cleared.nextId !== null) {
            cellEl.setAttribute('s', cleared.nextId);
            yellowClearedCount++;
          }
        }

        if (patch) {
          appliedKeys.add(key);
          if (patch.value !== undefined) {
            for (const child of Array.from(cellEl.childNodes)) {
              if (child.nodeType === 1) {
                const localName = (child as Element).localName;
                if (localName === 'v' || localName === 'f' || localName === 'is') {
                  cellEl.removeChild(child);
                }
              }
            }
            cellEl.setAttribute('t', 'inlineStr');
            const isEl = sheetDoc.createElementNS(ns, 'is');
            const tEl = sheetDoc.createElementNS(ns, 't');
            if (/^\s|\s$/.test(patch.value)) {
              tEl.setAttribute('xml:space', 'preserve');
            }
            tEl.textContent = patch.value;
            isEl.appendChild(tEl);
            cellEl.appendChild(isEl);
          }
        }
      }
    }

    const missingPatches = task.patches.filter(
      (p) => !appliedKeys.has(`${p.row}:${p.col}`) && (p.value !== undefined || p.highlightOrange)
    );

    for (const p of missingPatches) {
      let rowEl = rowMap.get(p.row);
      if (!rowEl) {
        rowEl = sheetDoc.createElementNS(ns, 'row');
        rowEl.setAttribute('r', String(p.row + 1));
        const existingRows = Array.from(sheetData.getElementsByTagName('row'));
        let inserted = false;
        for (const existing of existingRows) {
          const rNum = parseInt(existing.getAttribute('r') || '0', 10) - 1;
          if (rNum > p.row) {
            sheetData.insertBefore(rowEl, existing);
            inserted = true;
            break;
          }
        }
        if (!inserted) {
          sheetData.appendChild(rowEl);
        }
        rowMap.set(p.row, rowEl);
      }

      const targetRef = XLSX.utils.encode_cell({ r: p.row, c: p.col });
      const cellEl = sheetDoc.createElementNS(ns, 'c');
      cellEl.setAttribute('r', targetRef);

      const rowStyle =
        rowEl.getAttribute('customFormat') === '1' ? rowEl.getAttribute('s') : null;
      if (p.highlightOrange) {
        const orangeStyle = getOrangeStyleId(rowStyle);
        if (orangeStyle !== null) cellEl.setAttribute('s', orangeStyle);
        orangeHighlightedCount++;
      } else if (rowStyle) {
        const cleared = getClearedStyleId(rowStyle, clearYellowFills);
        cellEl.setAttribute('s', cleared.nextId ?? rowStyle);
      }

      if (p.value !== undefined) {
        cellEl.setAttribute('t', 'inlineStr');
        const isEl = sheetDoc.createElementNS(ns, 'is');
        const tEl = sheetDoc.createElementNS(ns, 't');
        if (/^\s|\s$/.test(p.value)) {
          tEl.setAttribute('xml:space', 'preserve');
        }
        tEl.textContent = p.value;
        isEl.appendChild(tEl);
        cellEl.appendChild(isEl);
      }

      const cells = Array.from(rowEl.getElementsByTagName('c'));
      let inserted = false;
      for (const existing of cells) {
        const parsed = parseCellRef(existing.getAttribute('r') || '');
        if (parsed && parsed.col > p.col) {
          rowEl.insertBefore(cellEl, existing);
          inserted = true;
          break;
        }
      }
      if (!inserted) {
        rowEl.appendChild(cellEl);
      }
    }

    zip.file(sheetPath, serializer.serializeToString(sheetDoc));
  }

  if (stylesDoc && stylesModified) {
    zip.file('xl/styles.xml', serializer.serializeToString(stylesDoc));
  }

  const out = await zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
  });
  return {
    buffer: out,
    yellowClearedCount,
    orangeHighlightedCount,
  };
}
