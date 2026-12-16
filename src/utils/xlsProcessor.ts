import * as XLSX from 'xlsx';
import type {
  CellChangeItem,
  DbRecord,
  OutputFormat,
  PreservationMode,
  ProcessedCatalogFile,
  ScanScope,
  TitleReplacementItem,
} from '../types/catalog';
import {
  type Biff8SheetTask,
  type CellPatch,
  isOle2CfbBuffer,
  patchBiff8XlsSheets,
} from './surgicalXlsPatcher';
import { isZipBuffer, patchXlsxSheets } from './surgicalXlsxPatcher';

const TARGET_SHEET_NAME = 'TODAS LAS PARTES';
const BODY_SHEET_NAME = 'BODY';
const TORNILLERIA_SHEET_NAME = 'TORNILLERIA';
const DESPACHO_SHEET_NAME = 'DESPACHO';
const CHECKLIST_SHEET_NAME = 'CHECK LIST DE TORNILLERIA';
export const ALL_MODELS_KEY = '__ALL__';

function normalizeSheetName(name: string): string {
  return name
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function normalizeForMatch(text: string): string {
  return text
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/\s+/g, ' ')
    .trim()
    .toUpperCase();
}

function sanitizeFileNamePart(name: string): string {
  return name.replace(/[\\/:*?"<>|]+/g, ' ').replace(/\s+/g, ' ').trim();
}

function getCellText(sheet: XLSX.WorkSheet, r: number, c: number): string {
  const addr = XLSX.utils.encode_cell({ r, c });
  const cell = sheet[addr];
  if (!cell) return '';
  if (cell.v != null) return String(cell.v).trim();
  if (cell.w != null) return String(cell.w).trim();
  return '';
}

function setCellString(sheet: XLSX.WorkSheet, r: number, c: number, value: string): void {
  const addr = XLSX.utils.encode_cell({ r, c });
  const existing = sheet[addr];
  if (existing) {
    existing.t = 's';
    existing.v = value;
    existing.w = value;
    delete existing.f;
  } else {
    sheet[addr] = { t: 's', v: value, w: value };
  }

  const ref = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']) : { s: { r, c }, e: { r, c } };
  if (r < ref.s.r) ref.s.r = r;
  if (c < ref.s.c) ref.s.c = c;
  if (r > ref.e.r) ref.e.r = r;
  if (c > ref.e.c) ref.e.c = c;
  sheet['!ref'] = XLSX.utils.encode_range(ref);
}

interface LookupIndexes {
  modelLookup: Map<string, DbRecord>;
  globalCodeToRecords: Map<string, DbRecord[]>;
}

export function buildLookupIndexes(records: DbRecord[], selectedModel: string): LookupIndexes {
  const modelLookup = new Map<string, DbRecord>();
  const globalCodeToRecords = new Map<string, DbRecord[]>();

  const isGlobal = !selectedModel || selectedModel === ALL_MODELS_KEY;
  const targetModelUpper = selectedModel.trim().toUpperCase();

  for (const rec of records) {
    const codeKey = rec.codComponente.trim().toUpperCase();
    if (!codeKey) continue;

    const existingList = globalCodeToRecords.get(codeKey);
    if (existingList) {
      existingList.push(rec);
    } else {
      globalCodeToRecords.set(codeKey, [rec]);
    }

    if (isGlobal) {
      if (!modelLookup.has(codeKey)) {
        modelLookup.set(codeKey, rec);
      }
    } else if (rec.nuevoNombreLM.trim().toUpperCase() === targetModelUpper) {
      if (!modelLookup.has(codeKey)) {
        modelLookup.set(codeKey, rec);
      }
    }
  }

  return { modelLookup, globalCodeToRecords };
}

function extractCkdCandidate(text: string): string | null {
  const trimmed = text.trim();
  const upper = trimmed.toUpperCase();
  if (!upper.includes('CKD')) return null;

  if (upper.startsWith('CKD')) {
    return upper;
  }

  const match = trimmed.match(/CKD[^\s,;:/()]+/i);
  return match ? match[0].toUpperCase() : upper;
}

function processGridCatalogSheet(
  workbook: XLSX.WorkBook,
  sheetName: string,
  scanScope: ScanScope,
  rowOffsetUp: 1 | 2,
  modelLabel: string,
  modelLookup: Map<string, DbRecord>,
  globalCodeToRecords: Map<string, DbRecord[]>,
  titleReplacements: TitleReplacementItem[],
  changes: CellChangeItem[],
  sheetTasks: Biff8SheetTask[]
): { replaced: number; notFound: number; scannedRows: number[] } {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet || !sheet['!ref']) {
    return { replaced: 0, notFound: 0, scannedRows: [] };
  }

  const range = XLSX.utils.decode_range(sheet['!ref']);
  const patches: CellPatch[] = [];
  const newCatalogTitle = `CATÁLOGO DE EMBALAJE ( ${modelLabel} ) REV.0`;

  // Scan ALL rows and columns for "CATÁLOGO DE EMBALAJE"
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cellText = getCellText(sheet, r, c);
      if (!cellText) continue;
      if (normalizeForMatch(cellText).includes('CATALOGO DE EMBALAJE')) {
        const cellAddress = XLSX.utils.encode_cell({ r, c });
        patches.push({ row: r, col: c, value: newCatalogTitle });
        setCellString(sheet, r, c, newCatalogTitle);
        titleReplacements.push({
          sheetName,
          cellAddress,
          originalValue: cellText,
          newValue: newCatalogTitle,
        });
      }
    }
  }

  // Scan rows 8 & 9 (or all rows) for CKD component codes -> name rowOffsetUp rows ABOVE
  const rowIndices: number[] =
    scanScope === 'rows8_9'
      ? [7, 8]
      : Array.from({ length: Math.max(0, range.e.r + 1 - rowOffsetUp) }, (_, idx) => idx + rowOffsetUp);

  let replaced = 0;
  let notFound = 0;
  const placement = rowOffsetUp === 2 ? 'above_2' : 'above';

  for (const r of rowIndices) {
    if (r < rowOffsetUp) continue;
    const targetRow = r - rowOffsetUp;
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cellText = getCellText(sheet, r, c);
      if (!cellText) continue;

      const candidate = extractCkdCandidate(cellText);
      if (!candidate) continue;

      const colLetter = XLSX.utils.encode_col(c);
      const cellAddress = XLSX.utils.encode_cell({ r, c });
      const targetNameCellAddress = XLSX.utils.encode_cell({ r: targetRow, c });
      const originalTargetNameValue = getCellText(sheet, targetRow, c);

      const exactUpper = cellText.trim().toUpperCase();
      const match = modelLookup.get(exactUpper) ?? modelLookup.get(candidate);

      if (match) {
        const newCode = match.nuevoCodigoComponente || match.codComponente;
        const newName = match.nuevoNombreComponente || match.descComponente;

        patches.push({ row: r, col: c, value: newCode });
        patches.push({ row: targetRow, col: c, value: newName });

        setCellString(sheet, r, c, newCode);
        setCellString(sheet, targetRow, c, newName);

        replaced++;
        changes.push({
          id: `${sheetName}-${cellAddress}-${r}-${c}`,
          sheetName,
          rowNumber: r + 1,
          targetNameCellAddress,
          namePlacement: placement,
          colLetter,
          cellAddress,
          originalCode: cellText,
          originalTargetNameValue,
          newCode,
          newName,
          matchedModel: match.nuevoNombreLM,
          availableInModels: [],
          status: 'replaced',
        });
      } else {
        patches.push({ row: r, col: c, highlightOrange: true });

        const globalMatches =
          globalCodeToRecords.get(exactUpper) ?? globalCodeToRecords.get(candidate) ?? [];
        const availableInModels = Array.from(
          new Set(globalMatches.map((m) => m.nuevoNombreLM).filter(Boolean))
        );

        notFound++;
        changes.push({
          id: `${sheetName}-${cellAddress}-${r}-${c}`,
          sheetName,
          rowNumber: r + 1,
          targetNameCellAddress,
          namePlacement: placement,
          colLetter,
          cellAddress,
          originalCode: cellText,
          originalTargetNameValue,
          newCode: null,
          newName: null,
          matchedModel: null,
          availableInModels,
          status: 'not_found',
        });
      }
    }
  }

  sheetTasks.push({
    sheetName,
    patches,
    clearYellowFills: true,
  });

  return {
    replaced,
    notFound,
    scannedRows: rowIndices.map((idx) => idx + 1),
  };
}

function processListCatalogSheet(
  workbook: XLSX.WorkBook,
  sheetName: string,
  modelLookup: Map<string, DbRecord>,
  globalCodeToRecords: Map<string, DbRecord[]>,
  changes: CellChangeItem[],
  sheetTasks: Biff8SheetTask[]
): { replaced: number; notFound: number } {
  const sheet = workbook.Sheets[sheetName];
  if (!sheet || !sheet['!ref']) {
    return { replaced: 0, notFound: 0 };
  }

  const range = XLSX.utils.decode_range(sheet['!ref']);
  const patches: CellPatch[] = [];
  let replaced = 0;
  let notFound = 0;

  // Scan ALL rows and columns -> replace CKD code & set Nuevo Nombre Componente 1 cell TO THE RIGHT
  for (let r = range.s.r; r <= range.e.r; r++) {
    for (let c = range.s.c; c <= range.e.c; c++) {
      const cellText = getCellText(sheet, r, c);
      if (!cellText) continue;

      const candidate = extractCkdCandidate(cellText);
      if (!candidate) continue;

      const colLetter = XLSX.utils.encode_col(c);
      const cellAddress = XLSX.utils.encode_cell({ r, c });
      const targetNameCellAddress = XLSX.utils.encode_cell({ r, c: c + 1 });
      const originalTargetNameValue = getCellText(sheet, r, c + 1);

      const exactUpper = cellText.trim().toUpperCase();
      const match = modelLookup.get(exactUpper) ?? modelLookup.get(candidate);

      if (match) {
        const newCode = match.nuevoCodigoComponente || match.codComponente;
        const newName = match.nuevoNombreComponente || match.descComponente;

        patches.push({ row: r, col: c, value: newCode });
        patches.push({ row: r, col: c + 1, value: newName });

        setCellString(sheet, r, c, newCode);
        setCellString(sheet, r, c + 1, newName);

        replaced++;
        changes.push({
          id: `${sheetName}-${cellAddress}-${r}-${c}`,
          sheetName,
          rowNumber: r + 1,
          targetNameCellAddress,
          namePlacement: 'right',
          colLetter,
          cellAddress,
          originalCode: cellText,
          originalTargetNameValue,
          newCode,
          newName,
          matchedModel: match.nuevoNombreLM,
          availableInModels: [],
          status: 'replaced',
        });
      } else {
        patches.push({ row: r, col: c, highlightOrange: true });

        const globalMatches =
          globalCodeToRecords.get(exactUpper) ?? globalCodeToRecords.get(candidate) ?? [];
        const availableInModels = Array.from(
          new Set(globalMatches.map((m) => m.nuevoNombreLM).filter(Boolean))
        );

        notFound++;
        changes.push({
          id: `${sheetName}-${cellAddress}-${r}-${c}`,
          sheetName,
          rowNumber: r + 1,
          targetNameCellAddress,
          namePlacement: 'right',
          colLetter,
          cellAddress,
          originalCode: cellText,
          originalTargetNameValue,
          newCode: null,
          newName: null,
          matchedModel: null,
          availableInModels,
          status: 'not_found',
        });
      }
    }
  }

  sheetTasks.push({
    sheetName,
    patches,
    clearYellowFills: true,
  });

  return { replaced, notFound };
}

export async function processCatalogFile(
  file: File,
  records: DbRecord[],
  selectedModel: string,
  scanScope: ScanScope,
  outputFormat: OutputFormat
): Promise<ProcessedCatalogFile> {
  const id = `${file.name}-${file.size}-${Date.now()}-${Math.random().toString(36).slice(2, 7)}`;
  const lowerName = file.name.toLowerCase();
  const originalExtension: 'xls' | 'xlsx' = lowerName.endsWith('.xlsx') ? 'xlsx' : 'xls';
  const targetExtension: 'xls' | 'xlsx' =
    outputFormat === 'match' ? originalExtension : outputFormat;

  const modelLabel =
    selectedModel && selectedModel !== ALL_MODELS_KEY
      ? selectedModel.trim()
      : 'TODOS LOS MODELOS';

  const safeModelForFile = sanitizeFileNamePart(modelLabel);
  const outputFileName = `EMBALAJE ( ${safeModelForFile} ) NUEVA VERSION REV.0.${targetExtension}`;

  try {
    const arrayBuffer = await file.arrayBuffer();
    const rawBytes = new Uint8Array(arrayBuffer);

    const workbook = XLSX.read(rawBytes, {
      type: 'array',
      cellNF: true,
      cellStyles: true,
      cellFormula: true,
    });

    const sheetNames = workbook.SheetNames || [];
    const findSheet = (target: string): string | null =>
      sheetNames.find((s) => s === target) ??
      sheetNames.find((s) => normalizeSheetName(s) === target) ??
      null;

    const targetSheetName = findSheet(TARGET_SHEET_NAME);
    const bodySheetName = findSheet(BODY_SHEET_NAME);
    const tornilleriaSheetName = findSheet(TORNILLERIA_SHEET_NAME);
    const despachoSheetName = findSheet(DESPACHO_SHEET_NAME);
    const checklistSheetName = findSheet(CHECKLIST_SHEET_NAME);

    if (
      !targetSheetName &&
      !bodySheetName &&
      !tornilleriaSheetName &&
      !despachoSheetName &&
      !checklistSheetName
    ) {
      return {
        id,
        fileName: file.name,
        fileSize: file.size,
        originalExtension,
        sheetNames,
        targetSheetName: null,
        sheetFound: false,
        bodySheetName: null,
        bodyFound: false,
        tornilleriaSheetName: null,
        tornilleriaFound: false,
        despachoSheetName: null,
        despachoFound: false,
        checklistSheetName: null,
        checklistFound: false,
        rowsScanned: [],
        ckdFoundCount: 0,
        replacedCount: 0,
        notFoundCount: 0,
        yellowClearedCount: 0,
        orangeHighlightedCount: 0,
        titleReplacements: [],
        changes: [],
        outputBuffer: null,
        outputFileName,
        outputExtension: targetExtension,
        preservationMode: 'rebuilt',
        error: `No se encontró ninguna hoja objetivo ("${TARGET_SHEET_NAME}", "${BODY_SHEET_NAME}", "${TORNILLERIA_SHEET_NAME}", "${DESPACHO_SHEET_NAME}" o "${CHECKLIST_SHEET_NAME}"). Hojas disponibles: ${sheetNames.join(', ') || 'ninguna'}.`,
        processedAt: new Date().toISOString(),
        selectedModelAtRun: selectedModel,
      };
    }

    const { modelLookup, globalCodeToRecords } = buildLookupIndexes(records, selectedModel);
    const titleReplacements: TitleReplacementItem[] = [];
    const changes: CellChangeItem[] = [];
    const sheetTasks: Biff8SheetTask[] = [];

    let replacedCount = 0;
    let notFoundCount = 0;
    let scannedRowsToutes: number[] = [];

    // HOJA 1: TODAS LAS PARTES (nombre 1 fila arriba)
    if (targetSheetName) {
      const res = processGridCatalogSheet(
        workbook,
        targetSheetName,
        scanScope,
        1,
        modelLabel,
        modelLookup,
        globalCodeToRecords,
        titleReplacements,
        changes,
        sheetTasks
      );
      replacedCount += res.replaced;
      notFoundCount += res.notFound;
      scannedRowsToutes = res.scannedRows;
    }

    // HOJA 2: BODY (nombre 1 fila arriba)
    if (bodySheetName) {
      const res = processGridCatalogSheet(
        workbook,
        bodySheetName,
        scanScope,
        1,
        modelLabel,
        modelLookup,
        globalCodeToRecords,
        titleReplacements,
        changes,
        sheetTasks
      );
      replacedCount += res.replaced;
      notFoundCount += res.notFound;
      if (scannedRowsToutes.length === 0) {
        scannedRowsToutes = res.scannedRows;
      }
    }

    // HOJA 3: TORNILLERIA (igual a TODAS LAS PARTES pero nombre 2 filas arriba)
    if (tornilleriaSheetName) {
      const res = processGridCatalogSheet(
        workbook,
        tornilleriaSheetName,
        scanScope,
        2,
        modelLabel,
        modelLookup,
        globalCodeToRecords,
        titleReplacements,
        changes,
        sheetTasks
      );
      replacedCount += res.replaced;
      notFoundCount += res.notFound;
      if (scannedRowsToutes.length === 0) {
        scannedRowsToutes = res.scannedRows;
      }
    }

    // HOJA 4: DESPACHO (todas las filas, nombre 1 celda A LA DERECHA)
    if (despachoSheetName) {
      const res = processListCatalogSheet(
        workbook,
        despachoSheetName,
        modelLookup,
        globalCodeToRecords,
        changes,
        sheetTasks
      );
      replacedCount += res.replaced;
      notFoundCount += res.notFound;
    }

    // HOJA 5: CHECK LIST DE TORNILLERIA (igual a DESPACHO)
    if (checklistSheetName) {
      const res = processListCatalogSheet(
        workbook,
        checklistSheetName,
        modelLookup,
        globalCodeToRecords,
        changes,
        sheetTasks
      );
      replacedCount += res.replaced;
      notFoundCount += res.notFound;
    }

    let outputBuffer: Uint8Array;
    let preservationMode: PreservationMode = 'rebuilt';
    let yellowClearedCount = 0;
    let orangeHighlightedCount = 0;

    const shouldPreserveOriginal =
      outputFormat === 'match' ||
      (outputFormat === 'xls' && isOle2CfbBuffer(rawBytes)) ||
      (outputFormat === 'xlsx' && isZipBuffer(rawBytes));

    if (shouldPreserveOriginal && isOle2CfbBuffer(rawBytes)) {
      const res = patchBiff8XlsSheets(rawBytes, sheetTasks);
      outputBuffer = res.buffer;
      yellowClearedCount = res.yellowClearedCount;
      orangeHighlightedCount = res.orangeHighlightedCount;
      preservationMode = 'lossless_xls';
    } else if (shouldPreserveOriginal && isZipBuffer(rawBytes)) {
      const res = await patchXlsxSheets(rawBytes, sheetTasks);
      outputBuffer = res.buffer;
      yellowClearedCount = res.yellowClearedCount;
      orangeHighlightedCount = res.orangeHighlightedCount;
      preservationMode = 'lossless_xlsx';
    } else {
      const written = XLSX.write(workbook, {
        bookType: targetExtension,
        type: 'array',
      });
      outputBuffer = written instanceof Uint8Array ? written : new Uint8Array(written);
      preservationMode = 'rebuilt';
    }

    return {
      id,
      fileName: file.name,
      fileSize: file.size,
      originalExtension,
      sheetNames,
      targetSheetName,
      sheetFound: targetSheetName !== null,
      bodySheetName,
      bodyFound: bodySheetName !== null,
      tornilleriaSheetName,
      tornilleriaFound: tornilleriaSheetName !== null,
      despachoSheetName,
      despachoFound: despachoSheetName !== null,
      checklistSheetName,
      checklistFound: checklistSheetName !== null,
      rowsScanned: scannedRowsToutes,
      ckdFoundCount: changes.length,
      replacedCount,
      notFoundCount,
      yellowClearedCount,
      orangeHighlightedCount,
      titleReplacements,
      changes,
      outputBuffer,
      outputFileName,
      outputExtension: targetExtension,
      preservationMode,
      error: null,
      processedAt: new Date().toISOString(),
      selectedModelAtRun: selectedModel,
    };
  } catch (err) {
    return {
      id,
      fileName: file.name,
      fileSize: file.size,
      originalExtension,
      sheetNames: [],
      targetSheetName: null,
      sheetFound: false,
      bodySheetName: null,
      bodyFound: false,
      tornilleriaSheetName: null,
      tornilleriaFound: false,
      despachoSheetName: null,
      despachoFound: false,
      checklistSheetName: null,
      checklistFound: false,
      rowsScanned: [],
      ckdFoundCount: 0,
      replacedCount: 0,
      notFoundCount: 0,
      yellowClearedCount: 0,
      orangeHighlightedCount: 0,
      titleReplacements: [],
      changes: [],
      outputBuffer: null,
      outputFileName,
      outputExtension: targetExtension,
      preservationMode: 'rebuilt',
      error: err instanceof Error ? err.message : 'Error al procesar el archivo XLS.',
      processedAt: new Date().toISOString(),
      selectedModelAtRun: selectedModel,
    };
  }
}

export function downloadBufferAsFile(buffer: Uint8Array, fileName: string): void {
  const mime = fileName.toLowerCase().endsWith('.xlsx')
    ? 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    : 'application/vnd.ms-excel';
  const blob = new Blob([buffer as unknown as BlobPart], { type: mime });
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement('a');
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
}

export function generateSampleCatalogXls(records: DbRecord[], model: string): void {
  const activeModel = model && model !== ALL_MODELS_KEY ? model : records[0]?.nuevoNombreLM || '450MT';
  const modelRecords = records
    .filter((r) => r.nuevoNombreLM === activeModel && r.codComponente.toUpperCase().startsWith('CKD'))
    .slice(0, 5);

  const fallbackRecords = modelRecords.length > 0 ? modelRecords : records.slice(0, 5);

  const row7: string[] = ['DESCRIPCIÓN PREVIA'];
  const row8: string[] = ['CÓDIGO CKD'];
  fallbackRecords.forEach((rec, i) => {
    row7.push(`NOMBRE ANTERIOR ${i + 1}`);
    row8.push(rec.codComponente);
  });
  row7.push('NOMBRE SIN COINCIDENCIA');
  row8.push('CKD-NO-EXISTE-999');

  const rows: string[][] = [
    ['CATÁLOGO DE EMBALAJE'],
    [`MODELO REFERENCIA - ${activeModel}`],
    [],
    [],
    [],
    [],
    row7,
    row8,
    ['OBSERVACIONES', ...fallbackRecords.map((r) => r.descComponente), 'SIN REGISTRO'],
  ];

  const wb = XLSX.utils.book_new();
  const ws = XLSX.utils.aoa_to_sheet(rows);
  ws['!cols'] = [{ wch: 22 }, ...fallbackRecords.map(() => ({ wch: 28 })), { wch: 28 }];
  XLSX.utils.book_append_sheet(wb, ws, TARGET_SHEET_NAME);

  const bodyRecords = fallbackRecords.slice(0, 3);
  const bodyRow7: string[] = ['DESCRIPCIÓN BODY'];
  const bodyRow8: string[] = ['CÓDIGO CKD'];
  bodyRecords.forEach((rec, i) => {
    bodyRow7.push(`PARTE BODY ${i + 1}`);
    bodyRow8.push(rec.codComponente);
  });
  const wsBody = XLSX.utils.aoa_to_sheet([
    ['CATÁLOGO DE EMBALAJE'],
    [`BODY - ${activeModel}`],
    [], [], [], [],
    bodyRow7,
    bodyRow8,
  ]);
  wsBody['!cols'] = [{ wch: 22 }, ...bodyRecords.map(() => ({ wch: 28 }))];
  XLSX.utils.book_append_sheet(wb, wsBody, BODY_SHEET_NAME);

  // Add TORNILLERIA sheet example (name goes 2 rows above CKD code -> Row 6 when CKD is in Row 8)
  const tornRow6: string[] = ['NOMBRE (2 ARRIBA)'];
  const tornRow7: string[] = ['ESPACIO / IMAGEN'];
  const tornRow8: string[] = ['CÓDIGO CKD'];
  bodyRecords.forEach((rec, i) => {
    tornRow6.push(`TORNILLO ANTIGUO ${i + 1}`);
    tornRow7.push('');
    tornRow8.push(rec.codComponente);
  });
  const wsTorn = XLSX.utils.aoa_to_sheet([
    ['CATÁLOGO DE EMBALAJE'],
    [`TORNILLERIA - ${activeModel}`],
    [], [], [],
    tornRow6,
    tornRow7,
    tornRow8,
  ]);
  wsTorn['!cols'] = [{ wch: 22 }, ...bodyRecords.map(() => ({ wch: 28 }))];
  XLSX.utils.book_append_sheet(wb, wsTorn, TORNILLERIA_SHEET_NAME);

  const despachoRows: string[][] = [
    ['LISTA DE DESPACHO', activeModel],
    ['CÓDIGO COMPONENTE', 'NOMBRE COMPONENTE', 'CANTIDAD'],
    ...fallbackRecords.slice(0, 4).map((r) => [r.codComponente, 'NOMBRE ANTIGUO', r.nuevaCantidad || '1']),
    ['CKD-SIN-COINCIDENCIA', 'PENDIENTE', '1'],
  ];
  const wsDespacho = XLSX.utils.aoa_to_sheet(despachoRows);
  wsDespacho['!cols'] = [{ wch: 28 }, { wch: 36 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, wsDespacho, DESPACHO_SHEET_NAME);

  const checklistRows: string[][] = [
    ['CHECK LIST DE TORNILLERIA', activeModel],
    ['CÓDIGO TORNILLO', 'DESCRIPCIÓN', 'CANTIDAD'],
    ...fallbackRecords.slice(0, 3).map((r) => [r.codComponente, 'TORNILLO ANTERIOR', r.nuevaCantidad || '2']),
  ];
  const wsChecklist = XLSX.utils.aoa_to_sheet(checklistRows);
  wsChecklist['!cols'] = [{ wch: 28 }, { wch: 36 }, { wch: 14 }];
  XLSX.utils.book_append_sheet(wb, wsChecklist, CHECKLIST_SHEET_NAME);

  const otherWs = XLSX.utils.aoa_to_sheet([['RESUMEN DEL MODELO', activeModel]]);
  XLSX.utils.book_append_sheet(wb, otherWs, 'PORTADA');

  const out = XLSX.write(wb, { bookType: 'xls', type: 'array' });
  const buffer = out instanceof Uint8Array ? out : new Uint8Array(out);
  const safeModel = activeModel.replace(/[^a-z0-9_-]+/gi, '_');
  downloadBufferAsFile(buffer, `Catalogo_Ejemplo_${safeModel}.xls`);
}
