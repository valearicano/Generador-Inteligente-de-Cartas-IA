import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  Check,
  CheckCircle2,
  Copy,
  Eye,
  FileSpreadsheet,
  Pencil,
  Search,
  Trash2,
  X,
  XCircle,
} from 'lucide-react';
import type { LetterRecord, NavSection, TemplateInfo } from '../shared/types';
import { canRecordBeGenerated } from '../shared/validation';
import { STATUS_LABELS } from '../lib/format';

interface ValidationViewProps {
  records: LetterRecord[];
  premiumTemplate: TemplateInfo | null;
  preferenteTemplate: TemplateInfo | null;
  onUpdateRecord: (
    recordId: string,
    patch: Partial<Pick<LetterRecord, 'expediente' | 'cliente' | 'tipoRaw' | 'subtitulo' | 'respuesta'>>
  ) => void;
  onToggleApprove: (recordId: string) => void;
  onApproveAllValid: () => void;
  onClearApprovals: () => void;
  onDeleteRecord: (recordId: string) => void;
  onPreviewRecord: (record: LetterRecord) => void;
  onNavigate: (section: NavSection) => void;
}

type ValidationFilter =
  | 'ALL'
  | 'APPROVED'
  | 'VALID'
  | 'PENDING'
  | 'DUPLICATES'
  | 'PREMIUM'
  | 'PREFERENTE';

const PAGE_SIZE = 50;

export function ValidationView({
  records,
  premiumTemplate,
  preferenteTemplate,
  onUpdateRecord,
  onToggleApprove,
  onApproveAllValid,
  onClearApprovals,
  onDeleteRecord,
  onPreviewRecord,
  onNavigate,
}: ValidationViewProps) {
  const [filter, setFilter] = useState<ValidationFilter>('ALL');
  const [search, setSearch] = useState('');
  const [page, setPage] = useState(1);
  const [editingRecord, setEditingRecord] = useState<LetterRecord | null>(null);
  const [editDraft, setEditDraft] = useState({
    expediente: '',
    cliente: '',
    tipoRaw: '',
    subtitulo: '',
    respuesta: '',
  });

  const availability = useMemo(
    () => ({
      premiumLoaded: Boolean(premiumTemplate),
      premiumReady: Boolean(premiumTemplate?.allMarkersReady),
      preferenteLoaded: Boolean(preferenteTemplate),
      preferenteReady: Boolean(preferenteTemplate?.allMarkersReady),
    }),
    [premiumTemplate, preferenteTemplate]
  );

  const counts = useMemo(() => {
    let validOrApproved = 0;
    let approved = 0;
    let pending = 0;
    let duplicates = 0;
    let premium = 0;
    let preferente = 0;
    let readyToGenerate = 0;

    for (const r of records) {
      if (r.validationErrors.length === 0) validOrApproved++;
      if (r.approved) approved++;
      if (r.status === 'PENDIENTE_VALIDACION') pending++;
      if (r.isDuplicate) duplicates++;
      if (r.tipo === 'PREMIUM') premium++;
      if (r.tipo === 'PREFERENTE') preferente++;
      if (canRecordBeGenerated(r, availability).ok && r.status !== 'GENERADO') {
        readyToGenerate++;
      }
    }

    return {
      total: records.length,
      validOrApproved,
      approved,
      pending,
      duplicates,
      premium,
      preferente,
      readyToGenerate,
    };
  }, [records, availability]);

  const filteredRecords = useMemo(() => {
    const q = search.trim().toLowerCase();
    return records.filter((r) => {
      if (filter === 'APPROVED' && !r.approved) return false;
      if (filter === 'VALID' && r.validationErrors.length > 0) return false;
      if (filter === 'PENDING' && r.status !== 'PENDIENTE_VALIDACION') return false;
      if (filter === 'DUPLICATES' && !r.isDuplicate) return false;
      if (filter === 'PREMIUM' && r.tipo !== 'PREMIUM') return false;
      if (filter === 'PREFERENTE' && r.tipo !== 'PREFERENTE') return false;

      if (!q) return true;
      return (
        r.expediente.toLowerCase().includes(q) ||
        r.cliente.toLowerCase().includes(q) ||
        r.subtitulo.toLowerCase().includes(q)
      );
    });
  }, [records, filter, search]);

  const totalPages = Math.max(1, Math.ceil(filteredRecords.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pageRecords = filteredRecords.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE);

  function openEditor(rec: LetterRecord) {
    setEditingRecord(rec);
    setEditDraft({
      expediente: rec.expediente,
      cliente: rec.cliente,
      tipoRaw: rec.tipoRaw,
      subtitulo: rec.subtitulo,
      respuesta: rec.respuesta,
    });
  }

  function saveEditor() {
    if (!editingRecord) return;
    onUpdateRecord(editingRecord.id, editDraft);
    setEditingRecord(null);
  }

  if (records.length === 0) {
    return (
      <div className="space-y-6">
        <div className="border-b border-slate-200 pb-6">
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900">
            Validación de Registros
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Revise, corrija y apruebe los expedientes antes de emitir las cartas PDF definitivas.
          </p>
        </div>
        <div className="flex flex-col items-center justify-center rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
          <FileSpreadsheet className="h-9 w-9 text-slate-400" />
          <p className="mt-3 text-base font-semibold text-slate-900">
            No hay registros cargados para validar
          </p>
          <p className="mt-1 max-w-md text-xs text-slate-500">
            Primero cargue una base de datos Excel (.xlsx o .xls) para analizar expedientes, detectar
            duplicados y aprobar las cartas a generar.
          </p>
          <button
            type="button"
            onClick={() => onNavigate('excel')}
            className="mt-6 inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors"
          >
            Ir a Cargar base Excel
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Header */}
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Validación Previa de Registros
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Solo los registros sin errores, sin duplicados y marcados como aprobados serán generados.
            Puede previsualizar cada carta real antes de ejecutar el lote.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            onClick={onApproveAllValid}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-800 hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <Check className="h-3.5 w-3.5 text-emerald-700" />
            Aprobar todos los correctos ({counts.validOrApproved})
          </button>
          {counts.approved > 0 && (
            <button
              type="button"
              onClick={onClearApprovals}
              className="rounded-md border border-slate-200 bg-white px-3 py-2 text-xs font-medium text-slate-600 hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              Limpiar selección
            </button>
          )}
          <button
            type="button"
            onClick={() => onNavigate('generar')}
            className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap"
          >
            Generar aprobados ({counts.approved})
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      </div>

      {/* Duplicate or Pending Alert Summary */}
      {(counts.duplicates > 0 || counts.pending > 0) && (
        <div className="flex flex-col justify-between gap-3 rounded-lg border border-amber-200 bg-amber-50/60 px-5 py-3.5 text-xs text-amber-950 sm:flex-row sm:items-center">
          <div className="flex items-start gap-2.5">
            <AlertTriangle className="mt-0.5 h-4 w-4 shrink-0 text-amber-700" />
            <p>
              Se detectaron{' '}
              <strong className="font-semibold tabular-nums">{counts.pending}</strong> registros
              pendientes de validación
              {counts.duplicates > 0 && (
                <>
                  {' '}
                  (incluyendo{' '}
                  <strong className="font-semibold tabular-nums">{counts.duplicates}</strong> filas
                  con número de expediente duplicado)
                </>
              )}
              . Estos registros están bloqueados hasta que sean corregidos.
            </p>
          </div>
          <button
            type="button"
            onClick={() => {
              setFilter(counts.duplicates > 0 ? 'DUPLICATES' : 'PENDING');
              setPage(1);
            }}
            className="font-semibold text-amber-900 underline underline-offset-2 hover:text-amber-700 whitespace-nowrap shrink-0"
          >
            {counts.duplicates > 0 ? 'Ver duplicados' : 'Ver pendientes'}
          </button>
        </div>
      )}

      {/* Filter Bar & Search */}
      <div className="flex flex-col justify-between gap-3 lg:flex-row lg:items-center">
        <div className="flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1">
          {(
            [
              { id: 'ALL', label: `Todos (${counts.total})` },
              { id: 'APPROVED', label: `Aprobados (${counts.approved})` },
              { id: 'PENDING', label: `Pendientes (${counts.pending})` },
              { id: 'DUPLICATES', label: `Duplicados (${counts.duplicates})` },
              { id: 'PREMIUM', label: `Premium (${counts.premium})` },
              { id: 'PREFERENTE', label: `Preferente (${counts.preferente})` },
            ] as Array<{ id: ValidationFilter; label: string }>
          ).map((tab) => (
            <button
              key={tab.id}
              type="button"
              onClick={() => {
                setFilter(tab.id);
                setPage(1);
              }}
              className={`rounded-md px-3 py-1.5 text-xs font-medium transition-colors whitespace-nowrap tabular-nums ${
                filter === tab.id
                  ? 'bg-white text-slate-900 shadow-sm'
                  : 'text-slate-600 hover:text-slate-900'
              }`}
            >
              {tab.label}
            </button>
          ))}
        </div>

        <div className="relative w-full lg:w-72">
          <Search className="pointer-events-none absolute left-3 top-1/2 h-3.5 w-3.5 -translate-y-1/2 text-slate-400" />
          <input
            type="text"
            value={search}
            onChange={(e) => {
              setSearch(e.target.value);
              setPage(1);
            }}
            placeholder="Buscar expediente, cliente o subtítulo..."
            className="w-full rounded-md border border-slate-300 bg-white py-2 pl-9 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
          />
        </div>
      </div>

      {/* High-Density Validation Table */}
      <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="w-10 px-4 py-3 font-semibold">OK</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Expediente</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Cliente</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Tipo</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Subtítulo</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Estado</th>
                <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Acciones</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pageRecords.length === 0 ? (
                <tr>
                  <td colSpan={7} className="px-4 py-10 text-center text-slate-500">
                    No hay registros que coincidan con el filtro aplicado.
                  </td>
                </tr>
              ) : (
                pageRecords.map((rec) => {
                  const hasErrors = rec.validationErrors.length > 0;
                  const canPreview =
                    Boolean(rec.tipo) &&
                    ((rec.tipo === 'PREMIUM' && availability.premiumReady) ||
                      (rec.tipo === 'PREFERENTE' && availability.preferenteReady));

                  return (
                    <tr
                      key={rec.id}
                      className={`align-top transition-colors hover:bg-slate-50/70 ${
                        rec.isDuplicate ? 'bg-amber-50/30' : ''
                      }`}
                    >
                      <td className="px-4 py-3">
                        <input
                          type="checkbox"
                          checked={rec.approved}
                          disabled={hasErrors}
                          onChange={() => onToggleApprove(rec.id)}
                          aria-label={`Aprobar expediente ${rec.expediente || rec.rowIndex}`}
                          className="mt-0.5 h-4 w-4 rounded border-slate-300 text-blue-700 focus:ring-blue-600 disabled:cursor-not-allowed disabled:opacity-40"
                        />
                      </td>
                      <td className="px-4 py-3 font-mono font-medium text-slate-900 whitespace-nowrap tabular-nums">
                        <div className="flex items-center gap-1.5">
                          <span>{rec.expediente || '—'}</span>
                          {rec.isDuplicate && (
                            <span
                              title="Expediente duplicado"
                              className="inline-flex items-center gap-1 font-sans text-[11px] font-semibold text-amber-700"
                            >
                              <Copy className="h-3 w-3" />
                              Duplicado
                            </span>
                          )}
                        </div>
                        <p className="mt-0.5 font-sans text-[11px] font-normal text-slate-400">
                          Fila {rec.rowIndex}
                        </p>
                      </td>
                      <td className="max-w-[230px] px-4 py-3 text-slate-800">
                        <p className="truncate font-medium" title={rec.cliente}>
                          {rec.cliente || <span className="text-amber-700">(Sin nombre)</span>}
                        </p>
                        <p className="mt-0.5 truncate text-[11px] text-slate-500" title={rec.respuesta}>
                          {rec.respuesta
                            ? `${rec.respuesta.slice(0, 68)}${rec.respuesta.length > 68 ? '…' : ''}`
                            : 'Sin respuesta'}
                        </p>
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        {rec.tipo === 'PREMIUM' ? (
                          <span className="font-semibold text-slate-900">PREMIUM</span>
                        ) : rec.tipo === 'PREFERENTE' ? (
                          <span className="font-semibold text-teal-800">PREFERENTE</span>
                        ) : (
                          <span className="font-medium text-amber-700">
                            {rec.tipoRaw ? `Inválido (${rec.tipoRaw})` : 'Vacío'}
                          </span>
                        )}
                      </td>
                      <td className="max-w-[220px] px-4 py-3 text-slate-700">
                        <p className="truncate" title={rec.subtitulo}>
                          {rec.subtitulo || <span className="text-amber-700">(Sin subtítulo)</span>}
                        </p>
                      </td>
                      <td className="max-w-[260px] px-4 py-3">
                        <div className="flex items-center gap-1.5 whitespace-nowrap">
                          {rec.status === 'GENERADO' && (
                            <span className="inline-flex items-center gap-1 font-semibold text-emerald-700">
                              <CheckCircle2 className="h-3.5 w-3.5" />
                              {STATUS_LABELS[rec.status]}
                            </span>
                          )}
                          {rec.status === 'APROBADO' && (
                            <span className="inline-flex items-center gap-1 font-semibold text-blue-700">
                              <CheckCircle2 className="h-3.5 w-3.5" />
                              {STATUS_LABELS[rec.status]}
                            </span>
                          )}
                          {rec.status === 'VALIDO' && (
                            <span className="inline-flex items-center gap-1 font-medium text-slate-700">
                              <Check className="h-3.5 w-3.5 text-slate-500" />
                              {STATUS_LABELS[rec.status]}
                            </span>
                          )}
                          {rec.status === 'PENDIENTE_VALIDACION' && (
                            <span className="inline-flex items-center gap-1 font-semibold text-amber-700">
                              <AlertTriangle className="h-3.5 w-3.5" />
                              {STATUS_LABELS[rec.status]}
                            </span>
                          )}
                          {rec.status === 'ERROR' && (
                            <span className="inline-flex items-center gap-1 font-semibold text-red-700">
                              <XCircle className="h-3.5 w-3.5" />
                              {STATUS_LABELS[rec.status]}
                            </span>
                          )}
                        </div>
                        {rec.validationErrors.length > 0 && (
                          <p className="mt-1 text-[11px] leading-snug text-amber-800">
                            {rec.validationErrors[0]}
                          </p>
                        )}
                        {rec.validationErrors.length === 0 && rec.validationWarnings.length > 0 && (
                          <p className="mt-1 text-[11px] leading-snug text-slate-500">
                            {rec.validationWarnings[0]}
                          </p>
                        )}
                        {rec.generationError && (
                          <p className="mt-1 text-[11px] leading-snug text-red-700">
                            {rec.generationError}
                          </p>
                        )}
                      </td>
                      <td className="px-4 py-3 text-right whitespace-nowrap">
                        <div className="inline-flex items-center gap-1">
                          <button
                            type="button"
                            disabled={!canPreview}
                            onClick={() => onPreviewRecord(rec)}
                            title={
                              canPreview
                                ? 'Previsualizar carta con plantilla real'
                                : 'Cargue y configure la plantilla correspondiente para previsualizar'
                            }
                            className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 transition-colors disabled:cursor-not-allowed disabled:opacity-40"
                          >
                            <Eye className="h-3.5 w-3.5" />
                            Vista previa
                          </button>
                          <button
                            type="button"
                            onClick={() => openEditor(rec)}
                            className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 transition-colors"
                          >
                            <Pencil className="h-3.5 w-3.5" />
                            Editar
                          </button>
                          <button
                            type="button"
                            onClick={() => onDeleteRecord(rec.id)}
                            title="Eliminar fila de la sesión"
                            className="inline-flex h-7 w-7 items-center justify-center rounded-md border border-slate-200 bg-white text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700 transition-colors"
                            aria-label={`Eliminar fila ${rec.rowIndex}`}
                          >
                            <Trash2 className="h-3.5 w-3.5" />
                          </button>
                        </div>
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {/* Pagination */}
        {totalPages > 1 && (
          <div className="flex items-center justify-between border-t border-slate-200 px-4 py-3 text-xs text-slate-600">
            <span className="tabular-nums">
              Mostrando {(safePage - 1) * PAGE_SIZE + 1}–
              {Math.min(safePage * PAGE_SIZE, filteredRecords.length)} de {filteredRecords.length}{' '}
              registros
            </span>
            <div className="flex items-center gap-2">
              <button
                type="button"
                disabled={safePage <= 1}
                onClick={() => setPage((p) => Math.max(1, p - 1))}
                className="rounded-md border border-slate-300 bg-white px-3 py-1 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40"
              >
                Anterior
              </button>
              <span className="font-mono tabular-nums">
                {safePage} / {totalPages}
              </span>
              <button
                type="button"
                disabled={safePage >= totalPages}
                onClick={() => setPage((p) => Math.min(totalPages, p + 1))}
                className="rounded-md border border-slate-300 bg-white px-3 py-1 font-medium text-slate-700 hover:bg-slate-50 disabled:opacity-40"
              >
                Siguiente
              </button>
            </div>
          </div>
        )}
      </section>

      {/* Edit Record Modal */}
      {editingRecord && (
        <div
          className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-[1px]"
          role="dialog"
          aria-modal="true"
          aria-label="Corregir registro"
        >
          <div className="flex max-h-[90vh] w-full max-w-2xl flex-col overflow-hidden rounded-lg border border-slate-200 bg-white shadow-xl">
            <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
              <div>
                <h2 className="text-base font-semibold text-slate-900">
                  Corregir registro · Fila Excel {editingRecord.rowIndex}
                </h2>
                <p className="mt-0.5 text-xs text-slate-500">
                  Los cambios se revalidan automáticamente sin modificar el texto de otros registros.
                </p>
              </div>
              <button
                type="button"
                onClick={() => setEditingRecord(null)}
                className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-500 hover:bg-slate-100 hover:text-slate-900"
                aria-label="Cerrar editor"
              >
                <X className="h-4 w-4" />
              </button>
            </div>

            <div className="flex-1 space-y-4 overflow-y-auto p-6">
              <div className="grid grid-cols-1 gap-4 sm:grid-cols-2">
                <div>
                  <label className="block text-xs font-semibold text-slate-700">
                    Número de expediente
                  </label>
                  <input
                    type="text"
                    value={editDraft.expediente}
                    onChange={(e) =>
                      setEditDraft((d) => ({ ...d, expediente: e.target.value }))
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 font-mono text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                  />
                </div>
                <div>
                  <label className="block text-xs font-semibold text-slate-700">
                    Tipo de cliente
                  </label>
                  <select
                    value={editDraft.tipoRaw.trim().toUpperCase()}
                    onChange={(e) =>
                      setEditDraft((d) => ({ ...d, tipoRaw: e.target.value }))
                    }
                    className="mt-1 w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                  >
                    <option value="">-- Seleccionar --</option>
                    <option value="PREMIUM">PREMIUM</option>
                    <option value="PREFERENTE">PREFERENTE</option>
                  </select>
                </div>
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700">
                  Nombre del cliente
                </label>
                <input
                  type="text"
                  value={editDraft.cliente}
                  onChange={(e) => setEditDraft((d) => ({ ...d, cliente: e.target.value }))}
                  className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700">
                  Subtítulo de la carta
                </label>
                <input
                  type="text"
                  value={editDraft.subtitulo}
                  onChange={(e) => setEditDraft((d) => ({ ...d, subtitulo: e.target.value }))}
                  className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                />
              </div>

              <div>
                <label className="block text-xs font-semibold text-slate-700">
                  Respuesta para el cliente (literal, conserva párrafos y saltos de línea)
                </label>
                <textarea
                  rows={8}
                  value={editDraft.respuesta}
                  onChange={(e) => setEditDraft((d) => ({ ...d, respuesta: e.target.value }))}
                  className="mt-1 w-full rounded-md border border-slate-300 px-3 py-2 text-xs leading-relaxed text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                />
              </div>
            </div>

            <div className="flex items-center justify-end gap-2 border-t border-slate-200 px-6 py-4">
              <button
                type="button"
                onClick={() => setEditingRecord(null)}
                className="rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50"
              >
                Cancelar
              </button>
              <button
                type="button"
                onClick={saveEditor}
                className="rounded-md bg-blue-700 px-4 py-2 text-xs font-medium text-white hover:bg-blue-800"
              >
                Guardar corrección
              </button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}
