import * as XLSX from 'xlsx';
import type { DatabaseState, DbRecord } from '../types/catalog';
import {
  clearCustomDatabaseFromIdb,
  loadCustomDatabaseFromIdb,
  saveCustomDatabaseToIdb,
} from './idb';

interface DefaultDbJson {
  columns: string[];
  totalOriginalRows: number;
  rows: string[][];
}

function normalizeHeader(value: string): string {
  return value
    .toLowerCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^a-z0-9]+/g, ' ')
    .trim();
}

function buildDatabaseState(
  rawRows: string[][],
  sourceName: string,
  isCustom: boolean,
  totalRawRows: number,
  loadedAt = new Date().toISOString()
): DatabaseState {
  const seen = new Set<string>();
  const records: DbRecord[] = [];
  const modelCounts: Record<string, number> = {};

  for (const row of rawRows) {
    const nuevoCodigo = (row[0] ?? '').trim();
    const nuevoNombreLM = (row[1] ?? '').trim();
    const codComponente = (row[2] ?? '').trim();
    const descComponente = (row[3] ?? '').trim();
    const cantidadSap = (row[4] ?? '').trim();
    const nuevoCodigoComponente = (row[5] ?? '').trim();
    const nuevoNombreComponente = (row[6] ?? '').trim();
    const nuevaCantidad = (row[7] ?? '').trim();
    const aux = (row[8] ?? '').trim();

    if (!codComponente) continue;

    const dedupeKey = `${nuevoNombreLM.toUpperCase()}||${codComponente.toUpperCase()}`;
    if (seen.has(dedupeKey)) continue;
    seen.add(dedupeKey);

    records.push({
      nuevoCodigo,
      nuevoNombreLM,
      codComponente,
      descComponente,
      cantidadSap,
      nuevoCodigoComponente,
      nuevoNombreComponente,
      nuevaCantidad,
      aux,
    });

    if (nuevoNombreLM) {
      modelCounts[nuevoNombreLM] = (modelCounts[nuevoNombreLM] || 0) + 1;
    }
  }

  const models = Object.keys(modelCounts).sort((a, b) => a.localeCompare(b, 'es'));

  return {
    sourceName,
    isCustom,
    totalRawRows,
    records,
    models,
    modelCounts,
    loadedAt,
  };
}

export async function loadInitialDatabase(): Promise<DatabaseState> {
  const cachedCustom = await loadCustomDatabaseFromIdb();
  if (cachedCustom && cachedCustom.rows.length > 0) {
    return buildDatabaseState(
      cachedCustom.rows,
      cachedCustom.sourceName,
      true,
      cachedCustom.totalRawRows,
      cachedCustom.loadedAt
    );
  }

  return loadDefaultDatabase();
}

export async function loadDefaultDatabase(): Promise<DatabaseState> {
  const response = await fetch(`${import.meta.env.BASE_URL}default-bd.json`);
  if (!response.ok) {
    throw new Error('No se pudo cargar la base de datos integrada.');
  }
  const data = (await response.json()) as DefaultDbJson;
  return buildDatabaseState(
    data.rows,
    'Base de datos predeterminada (BD)',
    false,
    data.totalOriginalRows || data.rows.length
  );
}

export async function restoreDefaultDatabase(): Promise<DatabaseState> {
  await clearCustomDatabaseFromIdb();
  return loadDefaultDatabase();
}

interface ColumnIndices {
  nuevoCodigo: number;
  nuevoNombreLM: number;
  codComponente: number;
  descComponente: number;
  cantidadSap: number;
  nuevoCodigoComponente: number;
  nuevoNombreComponente: number;
  nuevaCantidad: number;
  aux: number;
}

function detectHeaderMapping(matrix: unknown[][]): { headerRowIdx: number; cols: ColumnIndices } | null {
  const maxCheck = Math.min(matrix.length, 15);
  for (let r = 0; r < maxCheck; r++) {
    const row = matrix[r];
    if (!Array.isArray(row)) continue;

    const normalized = row.map((cell) => normalizeHeader(cell != null ? String(cell) : ''));

    const findCol = (candidates: string[]): number => {
      for (const c of candidates) {
        const idx = normalized.findIndex((h) => h === c || h.includes(c));
        if (idx !== -1) return idx;
      }
      return -1;
    };

    const codComponente = findCol(['cod componente', 'codigo componente']);
    const nuevoCodigoComponente = findCol(['nuevo codigo componente']);
    const nuevoNombreComponente = findCol(['nuevo nombre componente']);
    const nuevoNombreLM = findCol(['nuevo nombre lm', 'modelo', 'nombre lm']);

    if (codComponente !== -1 && nuevoCodigoComponente !== -1 && nuevoNombreComponente !== -1) {
      return {
        headerRowIdx: r,
        cols: {
          nuevoCodigo: findCol(['nuevo codigo']),
          nuevoNombreLM,
          codComponente,
          descComponente: findCol(['desc componente recurso', 'desc componente', 'descripcion']),
          cantidadSap: findCol(['cantidad sap']),
          nuevoCodigoComponente,
          nuevoNombreComponente,
          nuevaCantidad: findCol(['nueva cantidad']),
          aux: findCol(['aux']),
        },
      };
    }
  }
  return null;
}

export async function parseAndStoreDatabaseFile(file: File): Promise<DatabaseState> {
  const buffer = await file.arrayBuffer();
  const workbook = XLSX.read(buffer, { type: 'array' });

  if (!workbook.SheetNames.length) {
    throw new Error('El archivo seleccionado no contiene hojas válidas.');
  }

  let matchedMatrix: unknown[][] | null = null;
  let mapping: { headerRowIdx: number; cols: ColumnIndices } | null = null;

  for (const sheetName of workbook.SheetNames) {
    const sheet = workbook.Sheets[sheetName];
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, { header: 1, defval: '' });
    const detected = detectHeaderMapping(matrix);
    if (detected) {
      matchedMatrix = matrix;
      mapping = detected;
      break;
    }
  }

  if (!matchedMatrix || !mapping) {
    throw new Error(
      'No se encontraron las columnas requeridas ("Cód. Componente", "Nuevo Codigo Componente", "Nuevo Nombre Componente") en el archivo.'
    );
  }

  const { headerRowIdx, cols } = mapping;
  const extractedRows: string[][] = [];

  for (let r = headerRowIdx + 1; r < matchedMatrix.length; r++) {
    const row = matchedMatrix[r];
    if (!Array.isArray(row)) continue;

    const getVal = (idx: number): string =>
      idx >= 0 && row[idx] != null ? String(row[idx]).trim() : '';

    const codComponente = getVal(cols.codComponente);
    if (!codComponente) continue;

    extractedRows.push([
      getVal(cols.nuevoCodigo),
      getVal(cols.nuevoNombreLM),
      codComponente,
      getVal(cols.descComponente),
      getVal(cols.cantidadSap),
      getVal(cols.nuevoCodigoComponente),
      getVal(cols.nuevoNombreComponente),
      getVal(cols.nuevaCantidad),
      getVal(cols.aux),
    ]);
  }

  if (extractedRows.length === 0) {
    throw new Error('La base de datos cargada no contiene registros con códigos de componente.');
  }

  const loadedAt = new Date().toISOString();
  const state = buildDatabaseState(extractedRows, file.name, true, extractedRows.length, loadedAt);

  // Deduplicated rows stored to keep IndexedDB fast
  const compactRows = state.records.map((rec) => [
    rec.nuevoCodigo,
    rec.nuevoNombreLM,
    rec.codComponente,
    rec.descComponente,
    rec.cantidadSap,
    rec.nuevoCodigoComponente,
    rec.nuevoNombreComponente,
    rec.nuevaCantidad,
    rec.aux,
  ]);

  await saveCustomDatabaseToIdb({
    sourceName: file.name,
    totalRawRows: extractedRows.length,
    loadedAt,
    rows: compactRows,
  });

  return state;
}
