import { useMemo, useRef, useState } from 'react';
import {
  AlertTriangle,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  RefreshCw,
  Search,
  Trash2,
  UploadCloud,
  XCircle,
} from 'lucide-react';
import type {
  DatabaseState,
  OutputFormat,
  ProcessedCatalogFile,
  ScanScope,
} from '../types/catalog';
import {
  ALL_MODELS_KEY,
  downloadBufferAsFile,
  generateSampleCatalogXls,
  processCatalogFile,
} from '../utils/xlsProcessor';
import { ModelSelector } from './ModelSelector';

interface CatalogProcessorViewProps {
  dbState: DatabaseState;
  selectedModel: string;
  onSelectModel: (model: string) => void;
  isLoadingDb: boolean;
}

type ChangeFilter = 'all' | 'replaced' | 'not_found';
type SheetFilter = 'all' | 'todas' | 'body' | 'tornilleria' | 'despacho' | 'checklist';

export function CatalogProcessorView({
  dbState,
  selectedModel,
  onSelectModel,
  isLoadingDb,
}: CatalogProcessorViewProps) {
  const fileInputRef = useRef<HTMLInputElement>(null);
  const [scanScope, setScanScope] = useState<ScanScope>('rows8_9');
  const [outputFormat, setOutputFormat] = useState<OutputFormat>('match');
  const [isDragging, setIsDragging] = useState(false);
  const [isProcessing, setIsProcessing] = useState(false);
  const [uploadedFiles, setUploadedFiles] = useState<File[]>([]);
  const [processedResults, setProcessedResults] = useState<ProcessedCatalogFile[]>([]);
  const [activeFileId, setActiveFileId] = useState<string | null>(null);
  const [changeFilter, setChangeFilter] = useState<ChangeFilter>('all');
  const [sheetFilter, setSheetFilter] = useState<SheetFilter>('all');
  const [tableQuery, setTableQuery] = useState('');

  async function runProcessing(
    files: File[],
    model = selectedModel,
    scope = scanScope,
    format = outputFormat
  ) {
    if (!files.length || !dbState.records.length) return;
    setIsProcessing(true);
    try {
      const results = await Promise.all(
        files.map((file) =>
          processCatalogFile(file, dbState.records, model, scope, format)
        )
      );
      setProcessedResults(results);
      setActiveFileId(results[0]?.id ?? null);
      setChangeFilter('all');
      setSheetFilter('all');
      setTableQuery('');
    } finally {
      setIsProcessing(false);
    }
  }

  function handleFilesSelected(fileList: FileList | null) {
    if (!fileList || fileList.length === 0) return;
    const files = Array.from(fileList).filter((f) =>
      /\.(xls|xlsx|xlsm|xlsb)$/i.test(f.name)
    );
    if (files.length === 0) return;
    setUploadedFiles(files);
    void runProcessing(files);
  }

  function handleModelChange(newModel: string) {
    onSelectModel(newModel);
    if (uploadedFiles.length > 0) {
      void runProcessing(uploadedFiles, newModel, scanScope, outputFormat);
    }
  }

  function handleScopeChange(newScope: ScanScope) {
    setScanScope(newScope);
    if (uploadedFiles.length > 0) {
      void runProcessing(uploadedFiles, selectedModel, newScope, outputFormat);
    }
  }

  function handleFormatChange(newFormat: OutputFormat) {
    setOutputFormat(newFormat);
    if (uploadedFiles.length > 0) {
      void runProcessing(uploadedFiles, selectedModel, scanScope, newFormat);
    }
  }

  function handleReset() {
    setUploadedFiles([]);
    setProcessedResults([]);
    setActiveFileId(null);
    setTableQuery('');
    if (fileInputRef.current) {
      fileInputRef.current.value = '';
    }
  }

  function handleDownloadAll() {
    const usedNames = new Map<string, number>();
    processedResults.forEach((item, index) => {
      if (item.outputBuffer) {
        const count = usedNames.get(item.outputFileName) ?? 0;
        usedNames.set(item.outputFileName, count + 1);
        const downloadName =
          count === 0
            ? item.outputFileName
            : item.outputFileName.replace(/\.(xls|xlsx)$/i, ` (${count + 1}).$1`);
        setTimeout(() => {
          downloadBufferAsFile(item.outputBuffer!, downloadName);
        }, index * 180);
      }
    });
  }

  const activeResult = useMemo(() => {
    if (!processedResults.length) return null;
    return processedResults.find((r) => r.id === activeFileId) ?? processedResults[0];
  }, [processedResults, activeFileId]);

  const filteredChanges = useMemo(() => {
    if (!activeResult) return [];
    const q = tableQuery.trim().toLowerCase();
    return activeResult.changes.filter((item) => {
      if (changeFilter !== 'all' && item.status !== changeFilter) return false;
      if (sheetFilter === 'todas' && item.sheetName !== activeResult.targetSheetName) return false;
      if (sheetFilter === 'body' && item.sheetName !== activeResult.bodySheetName) return false;
      if (sheetFilter === 'tornilleria' && item.sheetName !== activeResult.tornilleriaSheetName) return false;
      if (sheetFilter === 'despacho' && item.sheetName !== activeResult.despachoSheetName) return false;
      if (sheetFilter === 'checklist' && item.sheetName !== activeResult.checklistSheetName) return false;
      if (!q) return true;
      return (
        item.sheetName.toLowerCase().includes(q) ||
        item.cellAddress.toLowerCase().includes(q) ||
        item.targetNameCellAddress.toLowerCase().includes(q) ||
        item.originalCode.toLowerCase().includes(q) ||
        (item.newCode && item.newCode.toLowerCase().includes(q)) ||
        (item.newName && item.newName.toLowerCase().includes(q))
      );
    });
  }, [activeResult, changeFilter, sheetFilter, tableQuery]);

  const readyToDownloadCount = processedResults.filter((r) => r.outputBuffer !== null).length;

  return (
    <div className="space-y-6">
      {/* Main Configuration & Upload Grid */}
      <div className="grid grid-cols-1 lg:grid-cols-12 gap-6 items-stretch">
        {/* Left Column: Model Filter & Processing Rules */}
        <section className="lg:col-span-5 bg-white border border-slate-200 rounded-xl p-6 flex flex-col justify-between gap-6">
          <div className="space-y-5">
            <div>
              <h2 className="text-lg font-semibold text-slate-900">
                Configuración de Búsqueda
              </h2>
              <p className="mt-1 text-sm text-slate-600">
                Seleccione el modelo para focalizar los códigos CKD en{' '}
                <span className="font-mono text-xs font-medium text-slate-800">
                  TODAS LAS PARTES
                </span>
                ,{' '}
                <span className="font-mono text-xs font-medium text-slate-800">BODY</span>,{' '}
                <span className="font-mono text-xs font-medium text-slate-800">TORNILLERIA</span>,{' '}
                <span className="font-mono text-xs font-medium text-slate-800">DESPACHO</span> y{' '}
                <span className="font-mono text-xs font-medium text-slate-800">
                  CHECK LIST DE TORNILLERIA
                </span>
                .
              </p>
            </div>

            <ModelSelector
              models={dbState.models}
              modelCounts={dbState.modelCounts}
              selectedModel={selectedModel}
              onChange={handleModelChange}
              totalRecords={dbState.records.length}
            />

            <div className="pt-4 border-t border-slate-200 space-y-4">
              <div>
                <span className="block text-sm font-medium text-slate-800 mb-2">
                  Validación de filas en TODAS LAS PARTES, BODY y TORNILLERIA
                </span>
                <div className="grid grid-cols-2 gap-1 p-1 bg-slate-100 rounded-lg">
                  <button
                    type="button"
                    onClick={() => handleScopeChange('rows8_9')}
                    className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      scanScope === 'rows8_9'
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Filas 8 y 9 (Estándar)
                  </button>
                  <button
                    type="button"
                    onClick={() => handleScopeChange('all_rows')}
                    className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      scanScope === 'all_rows'
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Todas las filas
                  </button>
                </div>
              </div>

              <div>
                <span className="block text-sm font-medium text-slate-800 mb-2">
                  Formato de archivo de salida
                </span>
                <div className="grid grid-cols-3 gap-1 p-1 bg-slate-100 rounded-lg">
                  <button
                    type="button"
                    onClick={() => handleFormatChange('match')}
                    className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      outputFormat === 'match'
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Igual al subido
                  </button>
                  <button
                    type="button"
                    onClick={() => handleFormatChange('xls')}
                    className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      outputFormat === 'xls'
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Excel (.xls)
                  </button>
                  <button
                    type="button"
                    onClick={() => handleFormatChange('xlsx')}
                    className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                      outputFormat === 'xlsx'
                        ? 'bg-white text-slate-900 shadow-sm'
                        : 'text-slate-600 hover:text-slate-900'
                    }`}
                  >
                    Excel (.xlsx)
                  </button>
                </div>
                <p className="mt-1.5 text-xs text-slate-500">
                  {outputFormat === 'match'
                    ? 'Conserva intactos imágenes, bordes de recuadro, estilos, filas y columnas.'
                    : 'Cambiar de formato reconstruye el libro; use "Igual al subido" para conservar imágenes.'}
                </p>
              </div>
            </div>
          </div>

          <div className="pt-4 border-t border-slate-200 flex items-center justify-between gap-4">
            <span className="text-xs text-slate-500">
              ¿Necesita probar el formato?
            </span>
            <button
              type="button"
              onClick={() => generateSampleCatalogXls(dbState.records, selectedModel)}
              disabled={isLoadingDb || dbState.records.length === 0}
              className="text-xs font-medium text-blue-700 hover:text-blue-800 hover:underline whitespace-nowrap shrink-0 disabled:opacity-40"
            >
              Descargar catálogo .xls de ejemplo
            </button>
          </div>
        </section>

        {/* Right Column: Upload Dropzone & Action Center */}
        <section className="lg:col-span-7 bg-white border border-slate-200 rounded-xl p-6 flex flex-col justify-between gap-6">
          <div className="space-y-4">
            <div className="flex items-start justify-between gap-4">
              <div>
                <h2 className="text-lg font-semibold text-slate-900">
                  Cargar Catálogos XLS
                </h2>
                <p className="mt-1 text-sm text-slate-600">
                  Procesa <span className="font-medium text-slate-800">TODAS LAS PARTES</span> y{' '}
                  <span className="font-medium text-slate-800">BODY</span> (nombre 1 fila arriba),{' '}
                  <span className="font-medium text-slate-800">TORNILLERIA</span> (nombre 2 filas
                  arriba), y <span className="font-medium text-slate-800">DESPACHO</span> /{' '}
                  <span className="font-medium text-slate-800">CHECK LIST DE TORNILLERIA</span>{' '}
                  (nombre 1 celda a la derecha).
                </p>
              </div>
              {uploadedFiles.length > 0 && (
                <button
                  type="button"
                  onClick={handleReset}
                  className="inline-flex items-center gap-1.5 px-3 py-1.5 text-xs font-medium text-slate-600 hover:text-red-700 border border-slate-200 rounded-lg hover:border-red-200 transition-colors whitespace-nowrap shrink-0"
                >
                  <Trash2 className="w-3.5 h-3.5" />
                  Limpiar
                </button>
              )}
            </div>

            <input
              ref={fileInputRef}
              type="file"
              accept=".xls,.xlsx,.xlsm,.xlsb"
              multiple
              onChange={(e) => handleFilesSelected(e.target.files)}
              className="hidden"
            />

            <div
              onDragOver={(e) => {
                e.preventDefault();
                setIsDragging(true);
              }}
              onDragLeave={() => setIsDragging(false)}
              onDrop={(e) => {
                e.preventDefault();
                setIsDragging(false);
                handleFilesSelected(e.dataTransfer.files);
              }}
              onClick={() => fileInputRef.current?.click()}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') {
                  e.preventDefault();
                  fileInputRef.current?.click();
                }
              }}
              className={`border-2 border-dashed rounded-xl p-8 text-center cursor-pointer transition-colors ${
                isDragging
                  ? 'border-blue-600 bg-blue-50/70'
                  : 'border-slate-300 bg-slate-50/60 hover:border-slate-400 hover:bg-slate-50'
              }`}
            >
              <UploadCloud className="w-9 h-9 text-blue-700 mx-auto mb-3" />
              <p className="text-sm font-medium text-slate-900">
                {isProcessing
                  ? 'Procesando hojas TODAS LAS PARTES...'
                  : 'Arrastre uno o varios archivos .xls aquí o haga clic para seleccionar'}
              </p>
              <p className="mt-1 text-xs text-slate-500">
                Compatible con libros Excel .xls y .xlsx · Procesamiento directo en el navegador
              </p>
            </div>
          </div>

          {activeResult ? (
            <div className="pt-4 border-t border-slate-200 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
              <div className="space-y-1">
                <div className="flex items-center gap-2 text-sm font-medium text-slate-900">
                  <FileSpreadsheet className="w-4 h-4 text-blue-700 shrink-0" />
                  <span className="truncate max-w-sm" title={activeResult.outputFileName}>
                    Salida: {activeResult.outputFileName}
                  </span>
                </div>
                <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
                  <span>Origen: {activeResult.fileName}</span>
                  <span aria-hidden="true">·</span>
                  <span>
                    Hojas:{' '}
                    {[
                      activeResult.sheetFound ? activeResult.targetSheetName : null,
                      activeResult.bodyFound ? activeResult.bodySheetName : null,
                      activeResult.tornilleriaFound ? activeResult.tornilleriaSheetName : null,
                      activeResult.despachoFound ? activeResult.despachoSheetName : null,
                      activeResult.checklistFound ? activeResult.checklistSheetName : null,
                    ]
                      .filter(Boolean)
                      .join(' · ') || 'No encontradas'}
                  </span>
                  <span aria-hidden="true">·</span>
                  <span>
                    Modelo:{' '}
                    {activeResult.selectedModelAtRun === ALL_MODELS_KEY
                      ? 'Todos'
                      : activeResult.selectedModelAtRun}
                  </span>
                  {activeResult.preservationMode !== 'rebuilt' && (
                    <>
                      <span aria-hidden="true">·</span>
                      <span className="text-emerald-700 font-medium">
                        Imágenes y bordes preservados
                      </span>
                    </>
                  )}
                </div>
              </div>

              <div className="flex flex-wrap items-center gap-2.5 shrink-0">
                <button
                  type="button"
                  onClick={() => void runProcessing(uploadedFiles)}
                  disabled={isProcessing}
                  className="inline-flex items-center gap-1.5 px-3.5 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
                >
                  <RefreshCw className={`w-4 h-4 ${isProcessing ? 'animate-spin' : ''}`} />
                  Reprocesar
                </button>

                {processedResults.length > 1 && readyToDownloadCount > 1 && (
                  <button
                    type="button"
                    onClick={handleDownloadAll}
                    className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-blue-700 bg-blue-50 border border-blue-200 rounded-lg hover:bg-blue-100 transition-colors whitespace-nowrap shrink-0"
                  >
                    <Download className="w-4 h-4" />
                    Descargar todos ({readyToDownloadCount})
                  </button>
                )}

                {activeResult.outputBuffer && (
                  <button
                    type="button"
                    onClick={() =>
                      downloadBufferAsFile(
                        activeResult.outputBuffer!,
                        activeResult.outputFileName
                      )
                    }
                    className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-blue-700 rounded-lg hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
                  >
                    <Download className="w-4 h-4" />
                    Descargar {activeResult.outputExtension.toUpperCase()} Modificado
                  </button>
                )}
              </div>
            </div>
          ) : (
            <div className="pt-4 border-t border-slate-200 grid grid-cols-3 gap-4 text-xs text-slate-600">
              <div>
                <span className="block font-medium text-slate-900 mb-0.5">1. Hojas objetivo</span>
                Valida TODAS LAS PARTES, BODY, TORNILLERIA, DESPACHO y CHECK LIST DE TORNILLERIA.
              </div>
              <div>
                <span className="block font-medium text-slate-900 mb-0.5">2. Colores y Título</span>
                Limpia amarillos, actualiza título y sombrea naranja si no coincide.
              </div>
              <div>
                <span className="block font-medium text-slate-900 mb-0.5">3. Sustitución</span>
                Coloca Nuevo Código y Nombre (1 arriba Partes/Body, 2 arriba Tornilleria, derecha Despacho/Check List).
              </div>
            </div>
          )}
        </section>
      </div>

      {/* Multi-file Selector Tabs when batch uploading */}
      {processedResults.length > 1 && (
        <div className="bg-white border border-slate-200 rounded-xl p-3 flex items-center gap-2 overflow-x-auto">
          <span className="text-xs font-medium text-slate-500 px-2 whitespace-nowrap shrink-0">
            Archivos cargados ({processedResults.length}):
          </span>
          {processedResults.map((res) => {
            const isActive = res.id === activeResult?.id;
            return (
              <button
                key={res.id}
                type="button"
                onClick={() => setActiveFileId(res.id)}
                className={`inline-flex items-center gap-2 px-3 py-1.5 text-xs font-medium rounded-lg transition-colors whitespace-nowrap shrink-0 ${
                  isActive
                    ? 'bg-blue-700 text-white'
                    : 'bg-slate-100 text-slate-700 hover:bg-slate-200'
                }`}
              >
                <span className="truncate max-w-[180px]">{res.fileName}</span>
                <span className={`font-mono tabular-nums ${isActive ? 'text-blue-100' : 'text-slate-500'}`}>
                  {res.replacedCount}/{res.ckdFoundCount}
                </span>
              </button>
            );
          })}
        </div>
      )}

      {/* Results Area */}
      {activeResult && (
        <div className="space-y-6">
          {/* Error Banner if sheet missing or invalid file */}
          {activeResult.error ? (
            <div className="bg-white border border-red-200 rounded-xl p-6 flex items-start gap-4">
              <XCircle className="w-5 h-5 text-red-600 shrink-0 mt-0.5" />
              <div className="space-y-1">
                <h3 className="text-sm font-semibold text-red-900">
                  No se pudo procesar {activeResult.fileName}
                </h3>
                <p className="text-sm text-red-700">{activeResult.error}</p>
              </div>
            </div>
          ) : (
            <>
              {/* Clean KPI Strip (Hairline Dividers, No Card Sandwiches) */}
              <div className="bg-white border border-slate-200 rounded-xl grid grid-cols-2 lg:grid-cols-4 divide-y lg:divide-y-0 lg:divide-x divide-slate-200">
                <div className="p-5">
                  <span className="block text-xs text-slate-500">Reemplazos CKD aplicados</span>
                  <span className="mt-1 flex items-center gap-2 text-2xl font-semibold font-mono tabular-nums text-emerald-700">
                    <CheckCircle2 className="w-5 h-5 shrink-0" />
                    {activeResult.replacedCount}
                    <span className="text-sm font-normal text-slate-400">
                      / {activeResult.ckdFoundCount}
                    </span>
                  </span>
                </div>
                <div className="p-5">
                  <span className="block text-xs text-slate-500">Sin coincidencia (Anaranjado)</span>
                  <span
                    className={`mt-1 flex items-center gap-2 text-2xl font-semibold font-mono tabular-nums ${
                      activeResult.notFoundCount > 0 ? 'text-amber-600' : 'text-slate-400'
                    }`}
                  >
                    {activeResult.notFoundCount > 0 && <AlertTriangle className="w-5 h-5 shrink-0" />}
                    {activeResult.notFoundCount}
                  </span>
                </div>
                <div className="p-5">
                  <span className="block text-xs text-slate-500">Celdas amarillas restablecidas</span>
                  <span className="mt-1 block text-2xl font-semibold font-mono tabular-nums text-slate-900">
                    {activeResult.yellowClearedCount}
                  </span>
                </div>
                <div className="p-5">
                  <span className="block text-xs text-slate-500">Títulos CATÁLOGO DE EMBALAJE</span>
                  <span className="mt-1 block text-2xl font-semibold font-mono tabular-nums text-blue-700">
                    {activeResult.titleReplacements.length}
                  </span>
                </div>
              </div>

              {activeResult.titleReplacements.length > 0 && (
                <div className="bg-white border border-slate-200 rounded-xl px-5 py-3.5 flex flex-wrap items-center gap-x-6 gap-y-2 text-xs text-slate-700">
                  <span className="font-semibold text-slate-900">
                    Títulos actualizados:
                  </span>
                  {activeResult.titleReplacements.map((tr) => (
                    <span key={`${tr.sheetName}-${tr.cellAddress}`} className="inline-flex items-center gap-2 font-mono">
                      <span className="font-semibold text-slate-900">
                        {tr.sheetName}!{tr.cellAddress}:
                      </span>
                      <span className="text-slate-400 line-through">{tr.originalValue}</span>
                      <span aria-hidden="true">→</span>
                      <span className="text-blue-700 font-medium">{tr.newValue}</span>
                    </span>
                  ))}
                </div>
              )}

              {/* Preview Changes Table */}
              <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
                <div className="p-4 border-b border-slate-200 flex flex-col lg:flex-row lg:items-center justify-between gap-4">
                  <div className="flex flex-wrap items-center gap-3">
                    <div className="flex items-center gap-1 p-1 bg-slate-100 rounded-lg">
                      <button
                        type="button"
                        onClick={() => setChangeFilter('all')}
                        className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                          changeFilter === 'all'
                            ? 'bg-white text-slate-900 shadow-sm'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Todos ({activeResult.changes.length})
                      </button>
                      <button
                        type="button"
                        onClick={() => setChangeFilter('replaced')}
                        className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                          changeFilter === 'replaced'
                            ? 'bg-white text-slate-900 shadow-sm'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Reemplazados ({activeResult.replacedCount})
                      </button>
                      <button
                        type="button"
                        onClick={() => setChangeFilter('not_found')}
                        className={`px-3 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                          changeFilter === 'not_found'
                            ? 'bg-white text-slate-900 shadow-sm'
                            : 'text-slate-600 hover:text-slate-900'
                        }`}
                      >
                        Sin coincidencia ({activeResult.notFoundCount})
                      </button>
                    </div>

                    {[
                      activeResult.sheetFound,
                      activeResult.bodyFound,
                      activeResult.tornilleriaFound,
                      activeResult.despachoFound,
                      activeResult.checklistFound,
                    ].filter(Boolean).length > 1 && (
                      <div className="flex flex-wrap items-center gap-1 p-1 bg-slate-100 rounded-lg">
                        <button
                          type="button"
                          onClick={() => setSheetFilter('all')}
                          className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                            sheetFilter === 'all'
                              ? 'bg-white text-slate-900 shadow-sm'
                              : 'text-slate-600 hover:text-slate-900'
                          }`}
                        >
                          Todas las hojas
                        </button>
                        {activeResult.sheetFound && (
                          <button
                            type="button"
                            onClick={() => setSheetFilter('todas')}
                            className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                              sheetFilter === 'todas'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            TODAS LAS PARTES
                          </button>
                        )}
                        {activeResult.bodyFound && (
                          <button
                            type="button"
                            onClick={() => setSheetFilter('body')}
                            className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                              sheetFilter === 'body'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            BODY
                          </button>
                        )}
                        {activeResult.tornilleriaFound && (
                          <button
                            type="button"
                            onClick={() => setSheetFilter('tornilleria')}
                            className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                              sheetFilter === 'tornilleria'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            TORNILLERIA
                          </button>
                        )}
                        {activeResult.despachoFound && (
                          <button
                            type="button"
                            onClick={() => setSheetFilter('despacho')}
                            className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                              sheetFilter === 'despacho'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            DESPACHO
                          </button>
                        )}
                        {activeResult.checklistFound && (
                          <button
                            type="button"
                            onClick={() => setSheetFilter('checklist')}
                            className={`px-2.5 py-1.5 text-xs font-medium rounded-md transition-colors whitespace-nowrap ${
                              sheetFilter === 'checklist'
                                ? 'bg-white text-slate-900 shadow-sm'
                                : 'text-slate-600 hover:text-slate-900'
                            }`}
                          >
                            CHECK LIST DE TORNILLERIA
                          </button>
                        )}
                      </div>
                    )}
                  </div>

                  <div className="relative w-full lg:w-72">
                    <Search className="w-4 h-4 text-slate-400 absolute left-3 top-1/2 -translate-y-1/2" />
                    <input
                      type="text"
                      value={tableQuery}
                      onChange={(e) => setTableQuery(e.target.value)}
                      placeholder="Filtrar hoja, celda, código o nombre..."
                      className="w-full pl-9 pr-3 py-1.5 bg-white border border-slate-300 rounded-lg text-xs text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-blue-600"
                    />
                  </div>
                </div>

                <div className="overflow-x-auto">
                  <table className="w-full text-left border-collapse">
                    <thead>
                      <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                        <th className="py-3 px-4 whitespace-nowrap">Hoja</th>
                        <th className="py-3 px-4 whitespace-nowrap">Celda CKD</th>
                        <th className="py-3 px-4 whitespace-nowrap">Código Original (CKD)</th>
                        <th className="py-3 px-4 whitespace-nowrap">Nuevo Código Componente</th>
                        <th className="py-3 px-4 whitespace-nowrap">Celda Nombre</th>
                        <th className="py-3 px-4 whitespace-nowrap">Nuevo Nombre Componente</th>
                        <th className="py-3 px-4 whitespace-nowrap">Estado</th>
                      </tr>
                    </thead>
                    <tbody className="divide-y divide-slate-100 text-xs">
                      {filteredChanges.length === 0 ? (
                        <tr>
                          <td colSpan={7} className="py-10 text-center text-sm text-slate-500">
                            {activeResult.changes.length === 0
                              ? 'No se detectaron códigos con las letras "CKD" en las hojas inspeccionadas.'
                              : 'Ningún elemento coincide con el filtro actual.'}
                          </td>
                        </tr>
                      ) : (
                        filteredChanges.map((item) => (
                          <tr key={item.id} className="hover:bg-slate-50/80 transition-colors">
                            <td className="py-2.5 px-4 font-medium text-slate-700 whitespace-nowrap">
                              {item.sheetName}
                            </td>
                            <td className="py-2.5 px-4 font-mono font-medium text-slate-900 whitespace-nowrap">
                              {item.cellAddress}
                            </td>
                            <td className="py-2.5 px-4 font-mono text-slate-700 whitespace-nowrap">
                              {item.originalCode}
                            </td>
                            <td className="py-2.5 px-4 font-mono font-medium whitespace-nowrap">
                              {item.newCode ? (
                                <span className="text-blue-700">{item.newCode}</span>
                              ) : (
                                <span className="text-slate-400">—</span>
                              )}
                            </td>
                            <td className="py-2.5 px-4 font-mono text-slate-600 whitespace-nowrap">
                              {item.targetNameCellAddress}
                              <span className="ml-1.5 font-sans text-slate-400">
                                ({item.namePlacement === 'above'
                                  ? '1 arriba'
                                  : item.namePlacement === 'above_2'
                                    ? '2 arriba'
                                    : '1 derecha'})
                              </span>
                            </td>
                            <td className="py-2.5 px-4 font-medium max-w-sm truncate">
                              {item.newName ? (
                                <span className="text-emerald-700" title={item.newName}>
                                  {item.newName}
                                </span>
                              ) : (
                                <span className="text-slate-400">—</span>
                              )}
                            </td>
                            <td className="py-2.5 px-4 whitespace-nowrap">
                              {item.status === 'replaced' ? (
                                <span className="inline-flex items-center gap-1.5 text-emerald-700 font-medium">
                                  <CheckCircle2 className="w-3.5 h-3.5 shrink-0" />
                                  Reemplazado ({item.matchedModel})
                                </span>
                              ) : (
                                <span className="inline-flex items-center gap-1.5 text-amber-700 font-medium">
                                  <AlertTriangle className="w-3.5 h-3.5 shrink-0" />
                                  Sombreado anaranjado
                                  {item.availableInModels.length > 0
                                    ? ` · Existe en: ${item.availableInModels.slice(0, 2).join(', ')}${
                                        item.availableInModels.length > 2
                                          ? ` (+${item.availableInModels.length - 2})`
                                          : ''
                                      }`
                                    : ' · No encontrado en BD'}
                                </span>
                              )}
                            </td>
                          </tr>
                        ))
                      )}
                    </tbody>
                  </table>
                </div>
              </div>
            </>
          )}
        </div>
      )}
    </div>
  );
}
