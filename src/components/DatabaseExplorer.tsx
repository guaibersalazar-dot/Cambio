import { useMemo, useState } from 'react';
import { ChevronLeft, ChevronRight, RotateCcw, Search, Upload } from 'lucide-react';
import type { DatabaseState } from '../types/catalog';
import { ALL_MODELS_KEY } from '../utils/xlsProcessor';
import { ModelSelector } from './ModelSelector';

interface DatabaseExplorerProps {
  dbState: DatabaseState;
  selectedModel: string;
  onSelectModel: (model: string) => void;
  onRequestUploadDb: () => void;
  onRestoreDefaultDb: () => void;
  isLoadingDb: boolean;
}

const PAGE_SIZE = 50;

export function DatabaseExplorer({
  dbState,
  selectedModel,
  onSelectModel,
  onRequestUploadDb,
  onRestoreDefaultDb,
  isLoadingDb,
}: DatabaseExplorerProps) {
  const [search, setSearch] = useState('');
  const [page, setPage] = useState(1);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    const filterByModel = selectedModel && selectedModel !== ALL_MODELS_KEY;

    return dbState.records.filter((rec) => {
      if (filterByModel && rec.nuevoNombreLM !== selectedModel) {
        return false;
      }
      if (!q) return true;
      return (
        rec.codComponente.toLowerCase().includes(q) ||
        rec.nuevoCodigoComponente.toLowerCase().includes(q) ||
        rec.nuevoNombreComponente.toLowerCase().includes(q) ||
        rec.descComponente.toLowerCase().includes(q) ||
        rec.nuevoNombreLM.toLowerCase().includes(q)
      );
    });
  }, [dbState.records, selectedModel, search]);

  const totalPages = Math.max(1, Math.ceil(filteredRecords.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const visibleRows = filteredRecords.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE);

  return (
    <div className="space-y-6">
      <div className="bg-white border border-slate-200 rounded-xl p-6">
        <div className="flex flex-col lg:flex-row lg:items-end justify-between gap-6">
          <div className="space-y-1">
            <h2 className="text-xl font-semibold text-slate-900">
              Base de Datos de Componentes
            </h2>
            <div className="flex flex-wrap items-center gap-2 text-xs text-slate-500 tabular-nums">
              <span>{dbState.sourceName}</span>
              <span aria-hidden="true">·</span>
              <span>{dbState.records.length.toLocaleString('es-ES')} códigos únicos</span>
              <span aria-hidden="true">·</span>
              <span>{dbState.models.length} modelos</span>
              <span aria-hidden="true">·</span>
              <span>{dbState.totalRawRows.toLocaleString('es-ES')} filas origen</span>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-3">
            {dbState.isCustom && (
              <button
                type="button"
                onClick={onRestoreDefaultDb}
                disabled={isLoadingDb}
                className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-slate-700 bg-white border border-slate-300 rounded-lg hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
              >
                <RotateCcw className="w-4 h-4" />
                Restaurar BD integrada
              </button>
            )}
            <button
              type="button"
              onClick={onRequestUploadDb}
              disabled={isLoadingDb}
              className="inline-flex items-center gap-2 px-4 py-2 text-sm font-medium text-white bg-blue-700 rounded-lg hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0 disabled:opacity-50"
            >
              <Upload className="w-4 h-4" />
              {isLoadingDb ? 'Cargando archivo...' : 'Cargar nueva BD (.xls / .xlsx)'}
            </button>
          </div>
        </div>

        <div className="mt-6 pt-6 border-t border-slate-200 grid grid-cols-1 lg:grid-cols-12 gap-4 items-start">
          <div className="lg:col-span-5">
            <ModelSelector
              models={dbState.models}
              modelCounts={dbState.modelCounts}
              selectedModel={selectedModel}
              onChange={(m) => {
                onSelectModel(m);
                setPage(1);
              }}
              totalRecords={dbState.records.length}
            />
          </div>

          <div className="lg:col-span-7">
            <label
              htmlFor="db-search-input"
              className="block text-sm font-medium text-slate-800 mb-1.5"
            >
              Buscar código o descripción
            </label>
            <div className="relative">
              <Search className="w-4 h-4 text-slate-400 absolute left-3.5 top-1/2 -translate-y-1/2" />
              <input
                id="db-search-input"
                type="text"
                value={search}
                onChange={(e) => {
                  setSearch(e.target.value);
                  setPage(1);
                }}
                placeholder="Filtrar por Cód. Componente, Nuevo Código o Nuevo Nombre..."
                className="w-full pl-10 pr-4 py-2.5 bg-white border border-slate-300 rounded-lg text-sm text-slate-900 placeholder:text-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-blue-600 focus-visible:border-blue-600"
              />
            </div>
            <p className="mt-1.5 text-xs text-slate-500 tabular-nums">
              Mostrando {filteredRecords.length.toLocaleString('es-ES')} resultados coincidentes
            </p>
          </div>
        </div>
      </div>

      <div className="bg-white border border-slate-200 rounded-xl overflow-hidden">
        <div className="overflow-x-auto">
          <table className="w-full text-left border-collapse">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-xs font-semibold text-slate-600">
                <th className="py-3 px-4 whitespace-nowrap">Nuevo Codigo</th>
                <th className="py-3 px-4 whitespace-nowrap">Nuevo Nombre LM</th>
                <th className="py-3 px-4 whitespace-nowrap">Cód. Componente</th>
                <th className="py-3 px-4 whitespace-nowrap">Desc. Componente / Recurso</th>
                <th className="py-3 px-4 text-right whitespace-nowrap">CANTIDAD SAP</th>
                <th className="py-3 px-4 whitespace-nowrap">Nuevo Codigo Componente</th>
                <th className="py-3 px-4 whitespace-nowrap">Nuevo Nombre Componente</th>
                <th className="py-3 px-4 text-right whitespace-nowrap">Nueva Cantidad</th>
                <th className="py-3 px-4 whitespace-nowrap">AUX</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-100 text-xs">
              {visibleRows.length === 0 ? (
                <tr>
                  <td colSpan={9} className="py-12 text-center text-sm text-slate-500">
                    No hay registros en la base de datos que coincidan con el filtro aplicado.
                  </td>
                </tr>
              ) : (
                visibleRows.map((rec, idx) => (
                  <tr
                    key={`${rec.nuevoNombreLM}-${rec.codComponente}-${idx}`}
                    className="hover:bg-slate-50/80 transition-colors"
                  >
                    <td className="py-2.5 px-4 font-mono text-slate-600 whitespace-nowrap">
                      {rec.nuevoCodigo || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-medium text-slate-900 whitespace-nowrap">
                      {rec.nuevoNombreLM || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-slate-800 whitespace-nowrap">
                      {rec.codComponente}
                    </td>
                    <td className="py-2.5 px-4 text-slate-600 max-w-xs truncate" title={rec.descComponente}>
                      {rec.descComponente || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono tabular-nums text-right text-slate-700 whitespace-nowrap">
                      {rec.cantidadSap || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono font-medium text-blue-700 whitespace-nowrap">
                      {rec.nuevoCodigoComponente || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-medium text-emerald-700 max-w-xs truncate" title={rec.nuevoNombreComponente}>
                      {rec.nuevoNombreComponente || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono tabular-nums text-right text-slate-700 whitespace-nowrap">
                      {rec.nuevaCantidad || '—'}
                    </td>
                    <td className="py-2.5 px-4 font-mono text-slate-500 max-w-[180px] truncate" title={rec.aux}>
                      {rec.aux || '—'}
                    </td>
                  </tr>
                ))
              )}
            </tbody>
          </table>
        </div>

        <div className="px-4 py-3 border-t border-slate-200 bg-slate-50 flex flex-col sm:flex-row items-center justify-between gap-3 text-xs text-slate-600">
          <span className="tabular-nums">
            Página {safePage} de {totalPages} · {filteredRecords.length.toLocaleString('es-ES')} registros
          </span>
          <div className="flex items-center gap-2">
            <button
              type="button"
              onClick={() => setPage((p) => Math.max(1, p - 1))}
              disabled={safePage <= 1}
              className="inline-flex items-center gap-1 px-3 py-1.5 bg-white border border-slate-300 rounded-md font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 whitespace-nowrap shrink-0"
            >
              <ChevronLeft className="w-3.5 h-3.5" />
              Anterior
            </button>
            <button
              type="button"
              onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
              disabled={safePage >= totalPages}
              className="inline-flex items-center gap-1 px-3 py-1.5 bg-white border border-slate-300 rounded-md font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40 whitespace-nowrap shrink-0"
            >
              Siguiente
              <ChevronRight className="w-3.5 h-3.5" />
            </button>
          </div>
        </div>
      </div>
    </div>
  );
}
