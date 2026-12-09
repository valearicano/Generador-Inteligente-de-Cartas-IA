import { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  FileSpreadsheet,
  FolderArchive,
  Loader2,
  Play,
  ShieldCheck,
  XCircle,
} from 'lucide-react';
import type {
  BatchJobProgress,
  ConverterStatus,
  LetterRecord,
  NavSection,
  TemplateInfo,
} from '../shared/types';
import { canRecordBeGenerated } from '../shared/validation';

interface GenerateBatchViewProps {
  records: LetterRecord[];
  premiumTemplate: TemplateInfo | null;
  preferenteTemplate: TemplateInfo | null;
  converterStatus: ConverterStatus | null;
  activeJob: BatchJobProgress | null;
  batchSize: number;
  onBatchSizeChange: (size: number) => void;
  onStartGeneration: () => Promise<void>;
  onDownloadZip: () => void;
  onDownloadReport: () => void;
  onNavigate: (section: NavSection) => void;
}

export function GenerateBatchView({
  records,
  premiumTemplate,
  preferenteTemplate,
  converterStatus,
  activeJob,
  batchSize,
  onBatchSizeChange,
  onStartGeneration,
  onDownloadZip,
  onDownloadReport,
  onNavigate,
}: GenerateBatchViewProps) {
  const [starting, setStarting] = useState(false);
  const [startError, setStartError] = useState<string | null>(null);

  const availability = useMemo(
    () => ({
      premiumLoaded: Boolean(premiumTemplate),
      premiumReady: Boolean(premiumTemplate?.allMarkersReady),
      preferenteLoaded: Boolean(preferenteTemplate),
      preferenteReady: Boolean(preferenteTemplate?.allMarkersReady),
    }),
    [premiumTemplate, preferenteTemplate]
  );

  const summary = useMemo(() => {
    const eligible: LetterRecord[] = [];
    const blocked: Array<{ record: LetterRecord; reason: string }> = [];

    for (const r of records) {
      const gate = canRecordBeGenerated(r, availability);
      if (gate.ok) {
        eligible.push(r);
      } else {
        blocked.push({ record: r, reason: gate.reason ?? 'No elegible' });
      }
    }

    return {
      eligible,
      eligiblePremium: eligible.filter((r) => r.tipo === 'PREMIUM').length,
      eligiblePreferente: eligible.filter((r) => r.tipo === 'PREFERENTE').length,
      blocked,
      generatedTotal: records.filter((r) => r.status === 'GENERADO').length,
    };
  }, [records, availability]);

  const isRunning = activeJob?.status === 'running';
  const progressPct =
    activeJob && activeJob.total > 0
      ? Math.round((activeJob.processed / activeJob.total) * 100)
      : 0;

  async function handleLaunch() {
    setStartError(null);
    setStarting(true);
    try {
      await onStartGeneration();
    } catch (err) {
      setStartError(
        err instanceof Error ? err.message : 'No fue posible iniciar la generación masiva.'
      );
    } finally {
      setStarting(false);
    }
  }

  const canRun =
    !isRunning &&
    !starting &&
    summary.eligible.length > 0 &&
    Boolean(converterStatus?.available);

  return (
    <div className="space-y-8">
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Generación Masiva de Cartas PDF
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Procesamiento por lotes determinístico: reemplaza exclusivamente los 4 campos variables,
            conserva el diseño institucional original y convierte cada carta Word a PDF con el
            nombre exacto del expediente.
          </p>
        </div>
        {summary.generatedTotal > 0 && (
          <button
            type="button"
            onClick={() => onNavigate('resultados')}
            className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-800 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            Ir a Cartas generadas ({summary.generatedTotal})
            <ArrowRight className="h-4 w-4" />
          </button>
        )}
      </div>

      {/* Converter Status Gate */}
      {converterStatus && !converterStatus.available && (
        <div className="flex items-start justify-between gap-4 rounded-lg border border-red-200 bg-red-50/70 p-5">
          <div className="flex items-start gap-3">
            <XCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-700" />
            <div>
              <h2 className="text-sm font-semibold text-red-900">
                Conversión a PDF bloqueada: falta dependencia de conversión real
              </h2>
              <p className="mt-1 text-xs text-red-800">{converterStatus.message}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => onNavigate('configuracion')}
            className="rounded-md border border-red-300 bg-white px-3.5 py-2 text-xs font-medium text-red-800 hover:bg-red-50 whitespace-nowrap shrink-0"
          >
            Revisar configuración
          </button>
        </div>
      )}

      {/* Pre-flight Breakdown */}
      <div className="grid grid-cols-1 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white md:grid-cols-3 md:divide-x md:divide-y-0">
        <div className="p-6">
          <p className="text-xs font-medium text-slate-500">Cartas aprobadas listas para emitir</p>
          <p className="mt-2 font-mono text-3xl font-semibold text-slate-900 tabular-nums">
            {summary.eligible.length.toLocaleString('es-ES')}
          </p>
          <p className="mt-1.5 text-xs text-slate-600 tabular-nums">
            {summary.eligiblePremium} PREMIUM · {summary.eligiblePreferente} PREFERENTE
          </p>
        </div>

        <div className="p-6">
          <p className="text-xs font-medium text-slate-500">Registros excluidos del lote</p>
          <p className="mt-2 font-mono text-3xl font-semibold text-amber-700 tabular-nums">
            {summary.blocked.length.toLocaleString('es-ES')}
          </p>
          <p className="mt-1.5 text-xs text-slate-600">
            No aprobados, incompletos, duplicados o sin plantilla
          </p>
        </div>

        <div className="p-6">
          <p className="text-xs font-medium text-slate-500">Motor de conversión DOCX a PDF</p>
          <div className="mt-2 flex items-center gap-2">
            {converterStatus?.available ? (
              <>
                <ShieldCheck className="h-5 w-5 text-emerald-700 shrink-0" />
                <span className="text-sm font-semibold text-emerald-800">
                  Conversor real operativo
                </span>
              </>
            ) : (
              <>
                <XCircle className="h-5 w-5 text-red-700 shrink-0" />
                <span className="text-sm font-semibold text-red-800">No disponible</span>
              </>
            )}
          </div>
          <p className="mt-1.5 text-xs text-slate-500">
            {converterStatus?.version ?? converterStatus?.message ?? 'Verificando conversor...'}
          </p>
        </div>
      </div>

      {/* Execution Control Card */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-col justify-between gap-6 lg:flex-row lg:items-center">
          <div className="space-y-1">
            <h2 className="text-base font-semibold text-slate-900">
              Ejecución de lote documental
            </h2>
            <p className="text-xs text-slate-600">
              Cada documento se guardará exclusivamente como{' '}
              <code className="font-mono text-slate-800">{'<NUMERO_EXPEDIENTE>.pdf'}</code> (sin
              agregar nombres de clientes) y estará disponible de forma individual y en{' '}
              <code className="font-mono text-slate-800">CARTAS_GENERADAS.zip</code>.
            </p>
          </div>

          <div className="flex flex-wrap items-center gap-3 shrink-0">
            <div className="flex items-center gap-2">
              <label htmlFor="batch-size-select" className="text-xs font-medium text-slate-700">
                Tamaño de lote:
              </label>
              <select
                id="batch-size-select"
                value={batchSize}
                disabled={isRunning}
                onChange={(e) => onBatchSizeChange(Number(e.target.value))}
                className="rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
              >
                <option value={10}>10 cartas / lote</option>
                <option value={25}>25 cartas / lote</option>
                <option value={50}>50 cartas / lote</option>
                <option value={100}>100 cartas / lote</option>
              </select>
            </div>

            <button
              type="button"
              disabled={!canRun}
              onClick={handleLaunch}
              className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-5 py-2.5 text-sm font-medium text-white hover:bg-blue-800 transition-colors disabled:cursor-not-allowed disabled:opacity-50 whitespace-nowrap"
            >
              {isRunning || starting ? (
                <>
                  <Loader2 className="h-4 w-4 animate-spin" />
                  Procesando lote...
                </>
              ) : (
                <>
                  <Play className="h-4 w-4" />
                  Generar {summary.eligible.length} cartas PDF
                </>
              )}
            </button>
          </div>
        </div>

        {summary.eligible.length === 0 && records.length > 0 && (
          <div className="mt-4 flex items-center justify-between gap-4 rounded-md border border-amber-200 bg-amber-50/60 px-4 py-3 text-xs text-amber-950">
            <span className="flex items-center gap-2">
              <AlertTriangle className="h-4 w-4 shrink-0 text-amber-700" />
              No hay registros aprobados y listos. Apruebe los registros válidos en «Validar
              registros» y verifique que las plantillas requeridas estén cargadas.
            </span>
            <button
              type="button"
              onClick={() => onNavigate('validar')}
              className="font-semibold text-amber-900 underline underline-offset-2 whitespace-nowrap"
            >
              Ir a Validar
            </button>
          </div>
        )}

        {startError && (
          <div className="mt-4 rounded-md border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800">
            {startError}
          </div>
        )}

        {/* Active / Last Batch Job Progress */}
        {activeJob && (
          <div className="mt-6 border-t border-slate-200 pt-6">
            <div className="flex items-center justify-between text-xs">
              <span className="font-semibold text-slate-900">
                {activeJob.status === 'running'
                  ? `Procesando expediente ${activeJob.currentExpediente ?? '...'}`
                  : activeJob.status === 'completed'
                  ? 'Proceso por lotes finalizado'
                  : 'El proceso terminó con incidencias'}
              </span>
              <span className="font-mono font-semibold text-slate-900 tabular-nums">
                {activeJob.processed} / {activeJob.total} ({progressPct}%)
              </span>
            </div>

            <div className="mt-2.5 h-3 w-full overflow-hidden rounded-full bg-slate-100">
              <div
                className={`h-full rounded-full transition-all duration-300 ${
                  activeJob.status === 'running'
                    ? 'bg-blue-700'
                    : activeJob.failed > 0 && activeJob.succeeded === 0
                    ? 'bg-red-600'
                    : 'bg-emerald-600'
                }`}
                style={{ width: `${Math.min(100, progressPct)}%` }}
              />
            </div>

            <div className="mt-4 flex flex-wrap items-center justify-between gap-4 text-xs">
              <div className="flex items-center gap-6 tabular-nums">
                <span className="inline-flex items-center gap-1.5 font-medium text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" />
                  Exitosas: {activeJob.succeeded}
                </span>
                <span
                  className={`inline-flex items-center gap-1.5 font-medium ${
                    activeJob.failed > 0 ? 'text-red-700' : 'text-slate-500'
                  }`}
                >
                  <XCircle className="h-4 w-4" />
                  Con error: {activeJob.failed}
                </span>
              </div>

              {activeJob.status === 'completed' && summary.generatedTotal > 0 && (
                <div className="flex flex-wrap items-center gap-2.5">
                  <button
                    type="button"
                    onClick={onDownloadReport}
                    className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 whitespace-nowrap"
                  >
                    <FileSpreadsheet className="h-3.5 w-3.5" />
                    Descargar reporte Excel
                  </button>
                  <button
                    type="button"
                    onClick={onDownloadZip}
                    className="inline-flex items-center gap-1.5 rounded-md bg-emerald-700 px-4 py-2 text-xs font-medium text-white hover:bg-emerald-800 whitespace-nowrap"
                  >
                    <FolderArchive className="h-3.5 w-3.5" />
                    Descargar todas las cartas PDF (ZIP)
                  </button>
                </div>
              )}
            </div>

            {/* Batch Error Details if any occurred */}
            {activeJob.errors.length > 0 && (
              <div className="mt-5 rounded-md border border-red-200 bg-red-50/50 p-4">
                <p className="text-xs font-semibold text-red-900">
                  Detalle de errores en este lote ({activeJob.errors.length})
                </p>
                <ul className="mt-2 space-y-1.5 text-xs text-red-800">
                  {activeJob.errors.slice(0, 20).map((e, i) => (
                    <li key={`${e.recordId}-${i}`} className="font-mono">
                      [{e.expediente}] <span className="font-sans">{e.error}</span>
                    </li>
                  ))}
                </ul>
              </div>
            )}
          </div>
        )}
      </section>
    </div>
  );
}
