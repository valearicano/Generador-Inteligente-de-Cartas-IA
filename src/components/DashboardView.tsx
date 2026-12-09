import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  FileSpreadsheet,
  FileText,
  FolderArchive,
  Play,
  ShieldCheck,
  XCircle,
} from 'lucide-react';
import type {
  BatchJobProgress,
  ConverterStatus,
  ExcelWorkbookInfo,
  LetterRecord,
  NavSection,
  TemplateInfo,
} from '../shared/types';
import { formatBytes } from '../lib/format';

interface DashboardViewProps {
  records: LetterRecord[];
  premiumTemplate: TemplateInfo | null;
  preferenteTemplate: TemplateInfo | null;
  workbook: ExcelWorkbookInfo | null;
  converterStatus: ConverterStatus | null;
  activeJob: BatchJobProgress | null;
  onNavigate: (section: NavSection) => void;
  onDownloadZip: () => void;
  onDownloadReport: () => void;
}

export function DashboardView({
  records,
  premiumTemplate,
  preferenteTemplate,
  workbook,
  converterStatus,
  activeJob,
  onNavigate,
  onDownloadZip,
  onDownloadReport,
}: DashboardViewProps) {
  const totalLoaded = records.length;
  const totalPremium = records.filter((r) => r.tipo === 'PREMIUM').length;
  const totalPreferente = records.filter((r) => r.tipo === 'PREFERENTE').length;
  const generatedCount = records.filter((r) => r.status === 'GENERADO').length;
  const pendingCount = records.filter((r) => r.status === 'PENDIENTE_VALIDACION').length;
  const errorCount = records.filter((r) => r.status === 'ERROR').length;
  const approvedReadyCount = records.filter((r) => r.status === 'APROBADO').length;
  const successRate =
    totalLoaded > 0 ? Math.round((generatedCount / totalLoaded) * 1000) / 10 : 0;

  const isRunning = activeJob?.status === 'running';
  const progressPct =
    activeJob && activeJob.total > 0
      ? Math.round((activeJob.processed / activeJob.total) * 100)
      : totalLoaded > 0
      ? Math.round((generatedCount / totalLoaded) * 100)
      : 0;

  return (
    <div className="space-y-8">
      {/* Header Summary */}
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Panel de Control Documental
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Resumen operativo de plantillas oficiales, base Excel cargada y estado de emisión de cartas PDF.
          </p>
        </div>
        <div className="flex flex-wrap items-center gap-3 shrink-0">
          {generatedCount > 0 && (
            <>
              <button
                type="button"
                onClick={onDownloadReport}
                className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-4 py-2 text-sm font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
              >
                <FileSpreadsheet className="h-4 w-4" />
                Reporte Excel
              </button>
              <button
                type="button"
                onClick={onDownloadZip}
                className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
              >
                <FolderArchive className="h-4 w-4" />
                Descargar todas las cartas PDF ({generatedCount})
              </button>
            </>
          )}
          {generatedCount === 0 && (
            <button
              type="button"
              onClick={() =>
                onNavigate(
                  !premiumTemplate && !preferenteTemplate
                    ? 'plantillas'
                    : !workbook
                    ? 'excel'
                    : approvedReadyCount > 0
                    ? 'generar'
                    : 'validar'
                )
              }
              className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
            >
              {!premiumTemplate && !preferenteTemplate
                ? 'Cargar plantillas Word'
                : !workbook
                ? 'Cargar base Excel'
                : approvedReadyCount > 0
                ? 'Ir a generar cartas'
                : 'Revisar y validar registros'}
              <ArrowRight className="h-4 w-4" />
            </button>
          )}
        </div>
      </div>

      {/* Converter Warning Banner if LibreOffice / Remote Converter Unavailable */}
      {converterStatus && !converterStatus.available && (
        <div className="flex items-start justify-between gap-4 rounded-lg border border-red-200 bg-red-50/70 p-4">
          <div className="flex items-start gap-3">
            <XCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-700" />
            <div>
              <h2 className="text-sm font-semibold text-red-900">
                Servicio de conversión DOCX a PDF no configurado
              </h2>
              <p className="mt-1 text-sm text-red-800">{converterStatus.message}</p>
            </div>
          </div>
          <button
            type="button"
            onClick={() => onNavigate('configuracion')}
            className="rounded-md border border-red-300 bg-white px-3 py-1.5 text-xs font-medium text-red-800 hover:bg-red-50 transition-colors whitespace-nowrap shrink-0"
          >
            Configurar conversor
          </button>
        </div>
      )}

      {/* Primary KPI Strip (Single-Elevation, Clean Dividers, Tabular Numerals) */}
      <section aria-label="Indicadores principales">
        <div className="grid grid-cols-2 divide-y divide-slate-200 rounded-lg border border-slate-200 bg-white sm:grid-cols-4 sm:divide-x sm:divide-y-0">
          <div className="p-5">
            <p className="text-xs font-medium text-slate-500">Total registros cargados</p>
            <p className="mt-2 font-mono text-3xl font-semibold tracking-tight text-slate-900 tabular-nums">
              {totalLoaded.toLocaleString('es-ES')}
            </p>
            <p className="mt-1 text-xs text-slate-500">
              {workbook ? `Hoja: ${workbook.activeSheet}` : 'Sin base Excel cargada'}
            </p>
          </div>

          <div className="p-5">
            <p className="text-xs font-medium text-slate-500">Cartas PREMIUM / PREFERENTE</p>
            <div className="mt-2 flex items-baseline gap-2 font-mono text-3xl font-semibold tracking-tight tabular-nums">
              <span className="text-slate-900">{totalPremium.toLocaleString('es-ES')}</span>
              <span className="text-base font-normal text-slate-400">/</span>
              <span className="text-teal-800">{totalPreferente.toLocaleString('es-ES')}</span>
            </div>
            <p className="mt-1 text-xs text-slate-500">
              Premium · Preferente identificados
            </p>
          </div>

          <div className="p-5">
            <p className="text-xs font-medium text-slate-500">Generadas correctamente</p>
            <p className="mt-2 font-mono text-3xl font-semibold tracking-tight text-emerald-700 tabular-nums">
              {generatedCount.toLocaleString('es-ES')}
            </p>
            <p className="mt-1 text-xs text-slate-500 tabular-nums">
              {successRate.toFixed(1)}% de generación exitosa
            </p>
          </div>

          <div className="p-5">
            <p className="text-xs font-medium text-slate-500">Pendientes y errores</p>
            <div className="mt-2 flex items-baseline gap-2 font-mono text-3xl font-semibold tracking-tight tabular-nums">
              <span className={pendingCount > 0 ? 'text-amber-700' : 'text-slate-900'}>
                {pendingCount.toLocaleString('es-ES')}
              </span>
              <span className="text-base font-normal text-slate-400">/</span>
              <span className={errorCount > 0 ? 'text-red-700' : 'text-slate-900'}>
                {errorCount.toLocaleString('es-ES')}
              </span>
            </div>
            <p className="mt-1 text-xs text-slate-500">
              Pendientes de validación · Con errores
            </p>
          </div>
        </div>
      </section>

      {/* Live Progress Bar & Processing Readiness */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-col justify-between gap-2 sm:flex-row sm:items-center">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              {isRunning
                ? 'Procesamiento masivo en curso'
                : 'Progreso de generación documental'}
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              {isRunning && activeJob
                ? `Procesando expediente ${activeJob.currentExpediente ?? '...'} (${activeJob.processed} de ${activeJob.total})`
                : totalLoaded === 0
                ? 'Cargue sus plantillas Word oficiales y el archivo Excel para iniciar el flujo.'
                : `${generatedCount} de ${totalLoaded} cartas emitidas en PDF · ${approvedReadyCount} aprobadas listas para generar`}
            </p>
          </div>
          <span className="font-mono text-lg font-semibold text-slate-900 tabular-nums">
            {progressPct}%
          </span>
        </div>

        <div className="mt-4 h-2.5 w-full overflow-hidden rounded-full bg-slate-100">
          <div
            className={`h-full rounded-full transition-all duration-300 ${
              errorCount > 0 && generatedCount === 0
                ? 'bg-red-600'
                : isRunning
                ? 'bg-blue-700'
                : generatedCount > 0
                ? 'bg-emerald-600'
                : 'bg-slate-400'
            }`}
            style={{ width: `${Math.min(100, progressPct)}%` }}
          />
        </div>

        {/* Distribution bar */}
        {totalLoaded > 0 && (
          <div className="mt-5 grid grid-cols-2 gap-4 border-t border-slate-100 pt-4 text-xs sm:grid-cols-5">
            <div>
              <span className="text-slate-500">PREMIUM</span>
              <p className="mt-0.5 font-mono text-sm font-semibold text-slate-900 tabular-nums">
                {totalPremium}
              </p>
            </div>
            <div>
              <span className="text-slate-500">PREFERENTE</span>
              <p className="mt-0.5 font-mono text-sm font-semibold text-teal-800 tabular-nums">
                {totalPreferente}
              </p>
            </div>
            <div>
              <span className="text-slate-500">Aprobadas listas</span>
              <p className="mt-0.5 font-mono text-sm font-semibold text-blue-700 tabular-nums">
                {approvedReadyCount}
              </p>
            </div>
            <div>
              <span className="text-slate-500">Pendientes validación</span>
              <p className="mt-0.5 font-mono text-sm font-semibold text-amber-700 tabular-nums">
                {pendingCount}
              </p>
            </div>
            <div>
              <span className="text-slate-500">Con errores</span>
              <p className="mt-0.5 font-mono text-sm font-semibold text-red-700 tabular-nums">
                {errorCount}
              </p>
            </div>
          </div>
        )}
      </section>

      {/* Operational Checklist: Templates, Excel, Validation, Converter */}
      <section className="rounded-lg border border-slate-200 bg-white">
        <div className="border-b border-slate-200 px-6 py-4">
          <h2 className="text-base font-semibold text-slate-900">
            Estado del flujo de automatización
          </h2>
        </div>

        <div className="divide-y divide-slate-200">
          {/* Row 1: Premium Template */}
          <div className="flex flex-col justify-between gap-4 px-6 py-4 sm:flex-row sm:items-center">
            <div className="flex items-start gap-3">
              <FileText className="mt-0.5 h-5 w-5 shrink-0 text-slate-700" />
              <div>
                <p className="text-sm font-semibold text-slate-900">
                  01. Plantilla Word PREMIUM
                </p>
                <p className="mt-0.5 text-xs text-slate-500">
                  {premiumTemplate
                    ? `${premiumTemplate.fileName} · ${formatBytes(premiumTemplate.fileSize)} · ${
                        premiumTemplate.allMarkersReady
                          ? '4 de 4 marcadores verificados'
                          : 'Requiere asignar marcadores faltantes'
                      }`
                    : 'No cargada. Requerida exclusivamente para registros con TIPO_CLIENTE = PREMIUM.'}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-4 shrink-0">
              {premiumTemplate?.allMarkersReady ? (
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" /> Lista
                </span>
              ) : premiumTemplate ? (
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
                  <AlertTriangle className="h-4 w-4" /> Configurar marcadores
                </span>
              ) : (
                <span className="text-xs text-slate-500">Sin cargar</span>
              )}
              <button
                type="button"
                onClick={() => onNavigate('plantillas')}
                className="text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap"
              >
                {premiumTemplate ? 'Gestionar' : 'Cargar'}
              </button>
            </div>
          </div>

          {/* Row 2: Preferente Template */}
          <div className="flex flex-col justify-between gap-4 px-6 py-4 sm:flex-row sm:items-center">
            <div className="flex items-start gap-3">
              <FileText className="mt-0.5 h-5 w-5 shrink-0 text-teal-800" />
              <div>
                <p className="text-sm font-semibold text-slate-900">
                  02. Plantilla Word PREFERENTE
                </p>
                <p className="mt-0.5 text-xs text-slate-500">
                  {preferenteTemplate
                    ? `${preferenteTemplate.fileName} · ${formatBytes(preferenteTemplate.fileSize)} · ${
                        preferenteTemplate.allMarkersReady
                          ? '4 de 4 marcadores verificados'
                          : 'Requiere asignar marcadores faltantes'
                      }`
                    : 'No cargada. Requerida exclusivamente para registros con TIPO_CLIENTE = PREFERENTE.'}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-4 shrink-0">
              {preferenteTemplate?.allMarkersReady ? (
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" /> Lista
                </span>
              ) : preferenteTemplate ? (
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700">
                  <AlertTriangle className="h-4 w-4" /> Configurar marcadores
                </span>
              ) : (
                <span className="text-xs text-slate-500">Sin cargar</span>
              )}
              <button
                type="button"
                onClick={() => onNavigate('plantillas')}
                className="text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap"
              >
                {preferenteTemplate ? 'Gestionar' : 'Cargar'}
              </button>
            </div>
          </div>

          {/* Row 3: Excel Base */}
          <div className="flex flex-col justify-between gap-4 px-6 py-4 sm:flex-row sm:items-center">
            <div className="flex items-start gap-3">
              <FileSpreadsheet className="mt-0.5 h-5 w-5 shrink-0 text-slate-700" />
              <div>
                <p className="text-sm font-semibold text-slate-900">
                  03. Base de datos Excel
                </p>
                <p className="mt-0.5 text-xs text-slate-500">
                  {workbook
                    ? `${workbook.fileName} · Hoja "${workbook.activeSheet}" · ${workbook.totalRows} registros detectados`
                    : 'Cargue un archivo .xlsx o .xls con los expedientes y respuestas de clientes.'}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-4 shrink-0">
              {workbook ? (
                <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700">
                  <CheckCircle2 className="h-4 w-4" /> Cargada
                </span>
              ) : (
                <span className="text-xs text-slate-500">Sin cargar</span>
              )}
              <button
                type="button"
                onClick={() => onNavigate('excel')}
                className="text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap"
              >
                {workbook ? 'Ver columnas' : 'Cargar Excel'}
              </button>
            </div>
          </div>

          {/* Row 4: Validation & Generation */}
          <div className="flex flex-col justify-between gap-4 px-6 py-4 sm:flex-row sm:items-center">
            <div className="flex items-start gap-3">
              <ShieldCheck className="mt-0.5 h-5 w-5 shrink-0 text-slate-700" />
              <div>
                <p className="text-sm font-semibold text-slate-900">
                  04. Validación previa y motor de conversión PDF
                </p>
                <p className="mt-0.5 text-xs text-slate-500">
                  {converterStatus?.available
                    ? `${converterStatus.message} · Aprobados para generar: ${approvedReadyCount}`
                    : 'Conversor PDF no disponible. Revise Configuración.'}
                </p>
              </div>
            </div>
            <div className="flex items-center gap-4 shrink-0">
              <button
                type="button"
                onClick={() => onNavigate('validar')}
                className="text-xs font-medium text-slate-700 hover:text-slate-900 whitespace-nowrap"
              >
                Validar registros
              </button>
              <button
                type="button"
                onClick={() => onNavigate('generar')}
                className="inline-flex items-center gap-1.5 text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap"
              >
                <Play className="h-3.5 w-3.5" />
                Generar cartas
              </button>
            </div>
          </div>
        </div>
      </section>
    </div>
  );
}
