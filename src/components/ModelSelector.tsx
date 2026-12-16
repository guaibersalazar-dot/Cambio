import { useEffect, useMemo, useRef, useState } from 'react';
import { Check, ChevronDown, Search, X } from 'lucide-react';
import { ALL_MODELS_KEY } from '../utils/xlsProcessor';

interface ModelSelectorProps {
  models: string[];
  modelCounts: Record<string, number>;
  selectedModel: string;
  onChange: (model: string) => void;
  totalRecords: number;
}

export function ModelSelector({
  models,
  modelCounts,
  selectedModel,
  onChange,
  totalRecords,
}: ModelSelectorProps) {
  const [open, setOpen] = useState(false);
  const [query, setQuery] = useState('');
  const containerRef = useRef<HTMLDivElement>(null);
  const searchInputRef = useRef<HTMLInputElement>(null);

  useEffect(() => {
    function handleOutsideClick(e: MouseEvent) {
      if (containerRef.current && !containerRef.current.contains(e.target as Node)) {
        setOpen(false);
      }
    }
    function handleKeyDown(e: KeyboardEvent) {
      if (e.key === 'Escape') {
        setOpen(false);
      }
    }
    document.addEventListener('mousedown', handleOutsideClick);
    document.addEventListener('keydown', handleKeyDown);
    return () => {
      document.removeEventListener('mousedown', handleOutsideClick);
      document.removeEventListener('keydown', handleKeyDown);
    };
  }, []);

  useEffect(() => {
    if (open) {
      setTimeout(() => searchInputRef.current?.focus(), 20);
    } else {
      setQuery('');
    }
  }, [open]);

  const filteredModels = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return models;
    return models.filter((m) => m.toLowerCase().includes(q));
  }, [models, query]);

  const displayLabel =
    selectedModel === ALL_MODELS_KEY || !selectedModel
      ? 'Todos los modelos (Búsqueda global)'
      : selectedModel;

  const activeCount =
    selectedModel === ALL_MODELS_KEY || !selectedModel
      ? totalRecords
      : modelCounts[selectedModel] ?? 0;

  return (
    <div ref={containerRef} className="relative">
      <label className="block text-sm font-medium text-slate-800 mb-1.5">
        Filtro de Modelo (Nuevo Nombre LM)
      </label>

      <button
        type="button"
        onClick={() => setOpen((prev) => !prev)}
        aria-expanded={open}
        aria-haspopup="listbox"
        className="w-full flex items-center justify-between gap-2 px-3.5 py-2.5 bg-white border border-slate-300 rounded-lg text-left text-sm text-slate-900 hover:border-slate-400 focus-visible:outline-none focus-visible:ring-2 focus-visible:ring-blue-600 focus-visible:border-blue-600 transition-colors"
      >
        <span className="truncate font-medium">{displayLabel}</span>
        <span className="flex items-center gap-2 shrink-0">
          <span className="text-xs font-mono tabular-nums text-slate-500">
            {activeCount.toLocaleString('es-ES')}
          </span>
          <ChevronDown
            className={`w-4 h-4 text-slate-500 transition-transform duration-150 ${
              open ? 'rotate-180' : ''
            }`}
          />
        </span>
      </button>

      <p className="mt-1.5 text-xs text-slate-500 tabular-nums">
        {selectedModel === ALL_MODELS_KEY
          ? `Buscando en todos los ${models.length} modelos de la base de datos`
          : `${activeCount.toLocaleString('es-ES')} códigos asociados al modelo ${selectedModel}`}
      </p>

      {open && (
        <div
          role="listbox"
          className="absolute z-30 mt-1.5 w-full bg-white border border-slate-200 rounded-lg shadow-lg overflow-hidden"
        >
          <div className="p-2 border-b border-slate-200 flex items-center gap-2 bg-slate-50">
            <Search className="w-4 h-4 text-slate-400 shrink-0" />
            <input
              ref={searchInputRef}
              type="text"
              value={query}
              onChange={(e) => setQuery(e.target.value)}
              placeholder="Buscar modelo (ej. 450MT, HORSE, ARSEN)..."
              className="w-full bg-transparent text-sm text-slate-900 placeholder:text-slate-400 focus:outline-none"
            />
            {query && (
              <button
                type="button"
                onClick={() => setQuery('')}
                aria-label="Limpiar búsqueda de modelo"
                className="text-slate-400 hover:text-slate-700"
              >
                <X className="w-3.5 h-3.5" />
              </button>
            )}
          </div>

          <div className="max-h-64 overflow-y-auto divide-y divide-slate-100">
            <button
              type="button"
              onClick={() => {
                onChange(ALL_MODELS_KEY);
                setOpen(false);
              }}
              className={`w-full flex items-center justify-between gap-3 px-3.5 py-2.5 text-left text-sm transition-colors ${
                selectedModel === ALL_MODELS_KEY
                  ? 'bg-blue-50 text-blue-800 font-medium'
                  : 'text-slate-700 hover:bg-slate-50'
              }`}
            >
              <span className="truncate">Todos los modelos (Búsqueda global)</span>
              <span className="flex items-center gap-2 shrink-0">
                <span className="text-xs font-mono tabular-nums text-slate-500">
                  {totalRecords.toLocaleString('es-ES')}
                </span>
                {selectedModel === ALL_MODELS_KEY && <Check className="w-4 h-4 text-blue-700" />}
              </span>
            </button>

            {filteredModels.length === 0 ? (
              <div className="px-3.5 py-6 text-center text-xs text-slate-500">
                No se encontraron modelos con "{query}"
              </div>
            ) : (
              filteredModels.map((model) => {
                const isSelected = model === selectedModel;
                const count = modelCounts[model] ?? 0;
                return (
                  <button
                    key={model}
                    type="button"
                    onClick={() => {
                      onChange(model);
                      setOpen(false);
                    }}
                    className={`w-full flex items-center justify-between gap-3 px-3.5 py-2 text-left text-sm transition-colors ${
                      isSelected
                        ? 'bg-blue-50 text-blue-800 font-medium'
                        : 'text-slate-700 hover:bg-slate-50'
                    }`}
                  >
                    <span className="truncate">{model}</span>
                    <span className="flex items-center gap-2 shrink-0">
                      <span className="text-xs font-mono tabular-nums text-slate-500">
                        {count.toLocaleString('es-ES')}
                      </span>
                      {isSelected && <Check className="w-4 h-4 text-blue-700" />}
                    </span>
                  </button>
                );
              })
            )}
          </div>
        </div>
      )}
    </div>
  );
}
