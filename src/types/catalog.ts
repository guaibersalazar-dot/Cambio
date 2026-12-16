export interface DbRecord {
  nuevoCodigo: string;
  nuevoNombreLM: string;
  codComponente: string;
  descComponente: string;
  cantidadSap: string;
  nuevoCodigoComponente: string;
  nuevoNombreComponente: string;
  nuevaCantidad: string;
  aux: string;
}

export interface DatabaseState {
  sourceName: string;
  isCustom: boolean;
  totalRawRows: number;
  records: DbRecord[];
  models: string[];
  modelCounts: Record<string, number>;
  loadedAt: string;
}

export type ScanScope = 'rows8_9' | 'all_rows';
export type OutputFormat = 'match' | 'xls' | 'xlsx';
export type MatchStatus = 'replaced' | 'not_found';
export type NamePlacement = 'above' | 'above_2' | 'right';

export interface CellChangeItem {
  id: string;
  sheetName: string;
  rowNumber: number;
  targetNameCellAddress: string;
  namePlacement: NamePlacement;
  colLetter: string;
  cellAddress: string;
  originalCode: string;
  originalTargetNameValue: string;
  newCode: string | null;
  newName: string | null;
  matchedModel: string | null;
  availableInModels: string[];
  status: MatchStatus;
}

export interface TitleReplacementItem {
  sheetName: string;
  cellAddress: string;
  originalValue: string;
  newValue: string;
}

export type PreservationMode = 'lossless_xls' | 'lossless_xlsx' | 'rebuilt';

export interface ProcessedCatalogFile {
  id: string;
  fileName: string;
  fileSize: number;
  originalExtension: 'xls' | 'xlsx';
  sheetNames: string[];
  targetSheetName: string | null;
  sheetFound: boolean;
  bodySheetName: string | null;
  bodyFound: boolean;
  tornilleriaSheetName: string | null;
  tornilleriaFound: boolean;
  despachoSheetName: string | null;
  despachoFound: boolean;
  checklistSheetName: string | null;
  checklistFound: boolean;
  rowsScanned: number[];
  ckdFoundCount: number;
  replacedCount: number;
  notFoundCount: number;
  yellowClearedCount: number;
  orangeHighlightedCount: number;
  titleReplacements: TitleReplacementItem[];
  changes: CellChangeItem[];
  outputBuffer: Uint8Array | null;
  outputFileName: string;
  outputExtension: 'xls' | 'xlsx';
  preservationMode: PreservationMode;
  error: string | null;
  processedAt: string;
  selectedModelAtRun: string;
}
