import { useEffect, useRef, useState } from 'react';
import { AlertCircle, CheckCircle2, Database, Upload, X } from 'lucide-react';
import { CatalogProcessorView } from './components/CatalogProcessorView';
import { DatabaseExplorer } from './components/DatabaseExplorer';
import type { DatabaseState } from './types/catalog';
import {
  loadInitialDatabase,
  parseAndStoreDatabaseFile,
  restoreDefaultDatabase,
} from './utils/databaseLoader';
import { ALL_MODELS_KEY } from './utils/xlsProcessor';

type ActiveTab = 'processor' | 'database';

export default function App() {
  const dbInputRef = useRef<HTMLInputElement>(null);
  const [activeTab, setActiveTab] = useState<ActiveTab>('processor');
  const [dbState, setDbState] = useState<DatabaseState>({
    sourceName: 'Cargando base de datos...',
    isCustom: false,
    totalRawRows: 0,
    records: [],
    models: [],
    modelCounts: {},
    loadedAt: '',
  });
  const [selectedModel, setSelectedModel] = useState<string>(ALL_MODELS_KEY);
  const [isLoadingDb, setIsLoadingDb] = useState<boolean>(true);
  const [feedback, setFeedback] = useState<{ type: 'success' | 'error'; message: string } | null>(
    null
  );

  useEffect(() => {
    let active = true;
    loadInitialDatabase()
      .then((loaded) => {
        if (!active) return;
        setDbState(loaded);
        setSelectedModel((prev) => {
          if (prev !== ALL_MODELS_KEY && loaded.models.includes(prev)) return prev;
          return loaded.models.includes('450MT') ? '450MT' : ALL_MODELS_KEY;
        });
      })
      .catch((err) => {
        if (!active) return;
        setFeedback({
          type: 'error',
          message:
            err instanceof Error ? err.message : 'No se pudo cargar la base de datos inicial.',
        });
      })
      .finally(() => {
        if (active) setIsLoadingDb(false);
      });
    return () => {
      active = false;
    };
  }, []);

  async function handleDatabaseFileChange(file: File | undefined) {
    if (!file) return;
    setIsLoadingDb(true);
    setFeedback(null);
    try {
      const nextState = await parseAndStoreDatabaseFile(file);
      setDbState(nextState);
      setSelectedModel((prev) =>
        prev !== ALL_MODELS_KEY && nextState.models.includes(prev)
          ? prev
          : nextState.models[0] || ALL_MODELS_KEY
      );
      setFeedback({
        type: 'success',
        message: `Base de datos "${nextState.sourceName}" cargada con ${nextState.records.length.toLocaleString('es-ES')} códigos únicos y ${nextState.models.length} modelos.`,
      });
    } catch (err) {
      setFeedback({
        type: 'error',
        message:
          err instanceof Error ? err.message : 'No se pudo leer el archivo de base de datos.',
      });
    } finally {
      setIsLoadingDb(false);
      if (dbInputRef.current) {
        dbInputRef.current.value = '';
      }
    }
  }

  async function handleRestoreDefault() {
    setIsLoadingDb(true);
    setFeedback(null);
    try {
      const nextState = await restoreDefaultDatabase();
      setDbState(nextState);
      setSelectedModel(nextState.models.includes('450MT') ? '450MT' : ALL_MODELS_KEY);
      setFeedback({
        type: 'success',
        message: 'Se restauró la base de datos predeterminada.',
      });
    } catch (err) {
      setFeedback({
        type: 'error',
        message:
          err instanceof Error
            ? err.message
            : 'No se pudo restaurar la base de datos predeterminada.',
      });
    } finally {
      setIsLoadingDb(false);
    }
  }

  function triggerDbUpload() {
    dbInputRef.current?.click();
  }

  return (
    <div className="min-h-screen flex flex-col bg-slate-50 text-slate-900">
      {/* Hidden input for uploading XLS/XLSX/HTML database */}
      <input
        ref={dbInputRef}
        type="file"
        accept=".xls,.xlsx,.xlsm,.xlsb,.csv,.html,.htm"
        onChange={(e) => void handleDatabaseFileChange(e.target.files?.[0])}
        className="hidden"
      />

      {/* Top Bar Contract: 3 zones separated by gap-8 */}
      <header className="bg-white border-b border-slate-200 sticky top-0 z-20">
        <div className="max-w-7xl mx-auto px-4 sm:px-6 lg:px-8 h-16 flex items-center justify-between gap-8">
          {/* Zone 1: Single-element Wordmark */}
          <a
            href="#procesador"
            onClick={(e) => {
              e.preventDefault();
              setActiveTab('processor');
            }}
            className="font-display text-lg font-bold tracking-tight text-slate-900 whitespace-nowrap shrink-0"
          >
            Modificación de Catálogos en Masa
          </a>

          {/* Zone 2: Clean single-line text nav links */}
          <nav className="flex items-center gap-6 text-sm font-medium">
            <button
              type="button"
              onClick={() => setActiveTab('processor')}
              className={`py-5 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'processor'
                  ? 'border-blue-700 text-slate-900'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              Procesador XLS
            </button>
            <button
              type="button"
              onClick={() => setActiveTab('database')}
              className={`py-5 border-b-2 transition-colors whitespace-nowrap shrink-0 ${
                activeTab === 'database'
                  ? 'border-blue-700 text-slate-900'
                  : 'border-transparent text-slate-600 hover:text-slate-900'
              }`}
            >
              Base de Datos
            </button>
          </nav>

          {/* Zone 3: 1 Primary Action */}
          <div className="flex items-center shrink-0">
            <button
              type="button"
              onClick={triggerDbUpload}
              disabled={isLoadingDb}
              className="inline-flex items-center gap-2 px-4 py-2 text-xs sm:text-sm font-medium text-white bg-slate-900 rounded-lg hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              <Upload className="w-4 h-4" />
              Cargar BD (.xls)
            </button>
          </div>
        </div>
      </header>

      <main className="flex-1 max-w-7xl w-full mx-auto px-4 sm:px-6 lg:px-8 py-8 space-y-6">
        {/* Clean Unboxed Workspace Context Strip */}
        <div className="flex flex-col sm:flex-row sm:items-center justify-between gap-3 pb-4 border-b border-slate-200">
          <div>
            <h1 className="text-2xl font-bold tracking-tight text-slate-900">
              {activeTab === 'processor'
                ? 'Actualización Masiva de Códigos CKD'
                : 'Explorador de Base de Datos'}
            </h1>
            <div className="mt-1 flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
              <span className="inline-flex items-center gap-1.5 text-slate-700 font-medium">
                <Database className="w-3.5 h-3.5 text-blue-700" />
                {dbState.sourceName}
              </span>
              <span aria-hidden="true">·</span>
              <span>
                {isLoadingDb
                  ? 'Cargando registros...'
                  : `${dbState.records.length.toLocaleString('es-ES')} códigos únicos`}
              </span>
              <span aria-hidden="true">·</span>
              <span>{dbState.models.length} modelos</span>
              {dbState.isCustom && (
                <>
                  <span aria-hidden="true">·</span>
                  <button
                    type="button"
                    onClick={() => void handleRestoreDefault()}
                    className="text-blue-700 hover:underline font-medium"
                  >
                    Restaurar BD integrada
                  </button>
                </>
              )}
            </div>
          </div>
        </div>

        {/* Dismissible Feedback Alert */}
        {feedback && (
          <div
            role="status"
            className={`flex items-start justify-between gap-4 px-4 py-3 rounded-xl border text-sm ${
              feedback.type === 'success'
                ? 'bg-emerald-50/70 border-emerald-200 text-emerald-900'
                : 'bg-red-50/70 border-red-200 text-red-900'
            }`}
          >
            <div className="flex items-start gap-2.5">
              {feedback.type === 'success' ? (
                <CheckCircle2 className="w-4 h-4 text-emerald-700 shrink-0 mt-0.5" />
              ) : (
                <AlertCircle className="w-4 h-4 text-red-700 shrink-0 mt-0.5" />
              )}
              <span>{feedback.message}</span>
            </div>
            <button
              type="button"
              onClick={() => setFeedback(null)}
              aria-label="Cerrar notificación"
              className="text-slate-500 hover:text-slate-800 shrink-0"
            >
              <X className="w-4 h-4" />
            </button>
          </div>
        )}

        {/* Active View */}
        {activeTab === 'processor' ? (
          <CatalogProcessorView
            dbState={dbState}
            selectedModel={selectedModel}
            onSelectModel={setSelectedModel}
            isLoadingDb={isLoadingDb}
          />
        ) : (
          <DatabaseExplorer
            dbState={dbState}
            selectedModel={selectedModel}
            onSelectModel={setSelectedModel}
            onRequestUploadDb={triggerDbUpload}
            onRestoreDefaultDb={() => void handleRestoreDefault()}
            isLoadingDb={isLoadingDb}
          />
        )}
      </main>
    </div>
  );
}
