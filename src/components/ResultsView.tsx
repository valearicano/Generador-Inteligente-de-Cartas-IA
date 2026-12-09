import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  Eye,
  FileSpreadsheet,
  FileText,
  FolderArchive,
  Loader2,
  Search,
  XCircle,
} from 'lucide-react';
import type { LetterRecord, NavSection } from '../shared/types';
import { formatBytes, formatDateTime, STATUS_LABELS } from '../lib/format';

interface ResultsViewProps {
  records: LetterRecord[];
  onViewPdf: (record: LetterRecord) => void;
  onDownloadPdf: (record: LetterRecord) => Promise<void>;
  onDownloadZip: () => Promise<void>;
  onDownloadReport: () => Promise<void>;
  onNavigate: (section: NavSection) => void;
}

type ResultsFilter = 'ALL' | 'PREMIUM' | 'PREFERENTE' | 'GENERADO' | 'PENDIENTE' | 'ERROR';

const PAGE_SIZE = 50;

export function ResultsView({
  records,
  onViewPdf,
  onDownloadPdf,
  onDownloadZip,
  onDownloadReport,
  onNavigate,
}: ResultsViewProps) {
  const [filter, setFilter] = useState<ResultsFilter>('ALL');
  const [search, setSearch] = useState('');
  const [page, setPage] = useState(1);
  const [downloadingZip, setDownloadingZip] = useState(false);
  const [downloadingReport, setDownloadingReport] = useState(false);
  const [downloadingId, setDownloadingId] = useState<string | null>(null);

  const stats = useMemo(() => {
    return {
      total: records.length,
      premium: records.filter((r) => r.tipo === 'PREMIUM').length,
      preferente: records.filter((r) => r.tipo === 'PREFERENTE').length,
      generated: records.filter((r) => r.status === 'GENERADO').length,
      pending: records.filter(
        (r) =>
          r.status === 'PENDIENTE_VALIDACION' || r.status === 'VALIDO' || r.status === 'APROBADO'
      ).length,
      errors: records.filter((r) => r.status === 'ERROR').length,
    };
  }, [records]);

  const filtered = useMemo(() => {
    const q = search.trim().toLowerCase();
    return records.filter((r) => {
      if (filter === 'PREMIUM' && r.tipo !== 'PREMIUM') return false;
      if (filter === 'PREFERENTE' && r.tipo !== 'PREFERENTE') return false;
      if (filter === 'GENERADO' && r.status !== 'GENERADO') return false;
      if (
        filter === 'PENDIENTE' &&
        r.status !== 'PENDIENTE_VALIDACION' &&
        r.status !== 'VALIDO' &&
        r.status !== 'APROBADO'
      ) {
        return false;
      }
      if (filter === 'ERROR' && r.status !== 'ERROR') return false;

      if (!q) return true;
      return (
        r.expediente.toLowerCase().includes(q) ||
        r.cliente.toLowerCase().includes(q) ||
        (r.pdfFileName ?? '').toLowerCase().includes(q)
      );
    });
  }, [records, filter, search]);

  const totalPages = Math.max(1, Math.ceil(filtered.length / PAGE_SIZE));
  const safePage = Math.min(page, totalPages);
  const pageRows = filtered.slice((safePage - 1) * PAGE_SIZE, safePage * PAGE_SIZE);

  async function handleZipClick() {
    setDownloadingZip(true);
    try {
      await onDownloadZip();
    } finally {
      setDownloadingZip(false);
    }
  }

  async function handleReportClick() {
    setDownloadingReport(true);
    try {
      await onDownloadReport();
    } finally {
      setDownloadingReport(false);
    }
  }

  async function handleSingleDownload(rec: LetterRecord) {
    setDownloadingId(rec.id);
    try {
      await onDownloadPdf(rec);
    } finally {
      setDownloadingId(null);
    }
  }

  if (records.length === 0) {
    return (
      <div className="space-y-6">
        <div className="border-b border-slate-200 pb-6">
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900">
            Cartas Generadas
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Consulte, visualice y descargue cada carta PDF generada o el paquete consolidado ZIP.
          </p>
        </div>
        <div className="flex flex-col items-center justify-center rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
          <FileText className="h-9 w-9 text-slate-400" />
          <p className="mt-3 text-base font-semibold text-slate-900">
            Aún no hay resultados de generación
          </p>
          <p className="mt-1 max-w-md text-xs text-slate-500">
            Cargue las plantillas Word oficiales y la base Excel, apruebe los registros válidos y
            ejecute la generación masiva para ver aquí las cartas PDF emitidas.
          </p>
          <button
            type="button"
            onClick={() => onNavigate('plantillas')}
            className="mt-6 inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors"
          >
            Comenzar carga de documentos
            <ArrowRight className="h-4 w-4" />
          </button>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-6">
      {/* Header & Bulk Downloads */}
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 lg:flex-row lg:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Cartas Generadas
          </h1>
          <p className="mt-1 text-sm text-slate-600 tabular-nums">
            {stats.generated} cartas PDF listas · {stats.pending} pendientes · {stats.errors} con
            errores. Cada PDF conserva el número de expediente exacto como nombre de archivo.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-2.5 shrink-0">
          <button
            type="button"
            disabled={downloadingReport}
            onClick={handleReportClick}
            className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-800 hover:bg-slate-50 transition-colors disabled:opacity-50 whitespace-nowrap"
          >
            {downloadingReport ? (
              <Loader2 className="h-3.5 w-3.5 animate-spin" />
            ) : (
              <FileSpreadsheet className="h-3.5 w-3.5" />
            )}
            Reporte Excel (.xlsx)
          </button>

          <button
            type="button"
            disabled={stats.generated === 0 || downloadingZip}
            onClick={handleZipClick}
            className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800 transition-colors disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap"
          >
            {downloadingZip ? (
              <Loader2 className="h-4 w-4 animate-spin" />
            ) : (
              <FolderArchive className="h-4 w-4" />
            )}
            DESCARGAR TODAS LAS CARTAS PDF ({stats.generated})
          </button>
        </div>
      </div>

      {/* Filters & Search */}
      <div className="flex flex-col justify-between gap-3 lg:flex-row lg:items-center">
        <div className="flex flex-wrap items-center gap-1 rounded-lg bg-slate-100 p-1">
          {(
            [
              { id: 'ALL', label: `Todas (${stats.total})` },
              { id: 'GENERADO', label: `Generadas (${stats.generated})` },
              { id: 'PREMIUM', label: `Premium (${stats.premium})` },
              { id: 'PREFERENTE', label: `Preferente (${stats.preferente})` },
              { id: 'PENDIENTE', label: `Pendientes (${stats.pending})` },
              { id: 'ERROR', label: `Errores (${stats.errors})` },
            ] as Array<{ id: ResultsFilter; label: string }>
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
            placeholder="Filtrar por expediente, cliente o PDF..."
            className="w-full rounded-md border border-slate-300 bg-white py-2 pl-9 pr-3 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
          />
        </div>
      </div>

      {/* Results Table */}
      <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
        <div className="overflow-x-auto">
          <table className="w-full border-collapse text-left text-xs">
            <thead>
              <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Expediente</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Nombre del cliente</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Tipo de carta</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Nombre del PDF</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Fecha de generación</th>
                <th className="px-4 py-3 font-semibold whitespace-nowrap">Estado</th>
                <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Acciones</th>
              </tr>
            </thead>
            <tbody className="divide-y divide-slate-200">
              {pageRows.length === 0 ? (
                <tr>
                  <td colSpan={7} className="px-4 py-10 text-center text-slate-500">
                    No se encontraron registros con el filtro seleccionado.
                  </td>
                </tr>
              ) : (
                pageRows.map((rec) => {
                  const isGenerated = rec.status === 'GENERADO' && Boolean(rec.pdfFileName);
                  return (
                    <tr key={rec.id} className="hover:bg-slate-50/70">
                      <td className="px-4 py-3 font-mono font-medium text-slate-900 whitespace-nowrap tabular-nums">
                        {rec.expediente || '—'}
                      </td>
                      <td className="max-w-[240px] truncate px-4 py-3 text-slate-800" title={rec.cliente}>
                        {rec.cliente || '—'}
                      </td>
                      <td className="px-4 py-3 whitespace-nowrap">
                        {rec.tipo === 'PREMIUM' ? (
                          <span className="font-semibold text-slate-900">PREMIUM</span>
                        ) : rec.tipo === 'PREFERENTE' ? (
                          <span className="font-semibold text-teal-800">PREFERENTE</span>
                        ) : (
                          <span className="text-amber-700">No reconocido</span>
                        )}
                      </td>
                      <td className="px-4 py-3 font-mono text-slate-700 whitespace-nowrap tabular-nums">
                        {rec.pdfFileName ? (
                          <span>
                            {rec.pdfFileName}
                            {rec.pdfSize ? (
                              <span className="ml-1.5 font-sans text-[11px] text-slate-400">
                                ({formatBytes(rec.pdfSize)})
                              </span>
                            ) : null}
                          </span>
                        ) : (
                          <span className="text-slate-400">—</span>
                        )}
                      </td>
                      <td className="px-4 py-3 font-mono text-[11px] text-slate-600 whitespace-nowrap tabular-nums">
                        {formatDateTime(rec.generatedAt)}
                      </td>
                      <td className="max-w-[240px] px-4 py-3">
                        {rec.status === 'GENERADO' && (
                          <span className="inline-flex items-center gap-1 font-semibold text-emerald-700 whitespace-nowrap">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            Generada
                          </span>
                        )}
                        {rec.status === 'ERROR' && (
                          <div>
                            <span className="inline-flex items-center gap-1 font-semibold text-red-700 whitespace-nowrap">
                              <XCircle className="h-3.5 w-3.5" />
                              Error
                            </span>
                            {rec.generationError && (
                              <p className="mt-0.5 text-[11px] text-red-700">
                                {rec.generationError}
                              </p>
                            )}
                          </div>
                        )}
                        {(rec.status === 'PENDIENTE_VALIDACION' ||
                          rec.status === 'VALIDO' ||
                          rec.status === 'APROBADO') && (
                          <span className="inline-flex items-center gap-1 font-medium text-amber-700 whitespace-nowrap">
                            <AlertTriangle className="h-3.5 w-3.5" />
                            {STATUS_LABELS[rec.status]}
                          </span>
                        )}
                      </td>
                      <td className="px-4 py-3 text-right whitespace-nowrap">
                        {isGenerated ? (
                          <div className="inline-flex items-center gap-1.5">
                            <button
                              type="button"
                              onClick={() => onViewPdf(rec)}
                              className="inline-flex items-center gap-1 rounded-md border border-slate-200 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 transition-colors"
                            >
                              <Eye className="h-3.5 w-3.5" />
                              Visualizar
                            </button>
                            <button
                              type="button"
                              disabled={downloadingId === rec.id}
                              onClick={() => handleSingleDownload(rec)}
                              className="inline-flex items-center gap-1 rounded-md border border-slate-300 bg-white px-2.5 py-1.5 text-[11px] font-medium text-slate-800 hover:bg-slate-50 transition-colors disabled:opacity-50"
                            >
                              {downloadingId === rec.id ? (
                                <Loader2 className="h-3.5 w-3.5 animate-spin" />
                              ) : (
                                <Download className="h-3.5 w-3.5" />
                              )}
                              Descargar
                            </button>
                          </div>
                        ) : (
                          <span className="text-[11px] text-slate-400">No emitida</span>
                        )}
                      </td>
                    </tr>
                  );
                })
              )}
            </tbody>
          </table>
        </div>

        {totalPages > 1 && (
          <div className="flex items-center justify-between border-t border-slate-200 px-4 py-3 text-xs text-slate-600">
            <span className="tabular-nums">
              Mostrando {(safePage - 1) * PAGE_SIZE + 1}–
              {Math.min(safePage * PAGE_SIZE, filtered.length)} de {filtered.length}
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
    </div>
  );
}
