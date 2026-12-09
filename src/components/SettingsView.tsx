import { useState } from 'react';
import {
  CheckCircle2,
  Eye,
  FlaskConical,
  Loader2,
  RefreshCw,
  ShieldCheck,
  Trash2,
  XCircle,
} from 'lucide-react';
import type { ConverterStatus, TestSuiteReport } from '../shared/types';
import {
  fetchConverterStatus,
  runAutomatedTestSuite,
  updateConverterConfig,
} from '../lib/api';
import { formatBytes, formatDateTime, formatDuration } from '../lib/format';

interface SettingsViewProps {
  converterStatus: ConverterStatus | null;
  onConverterStatusChange: (status: ConverterStatus) => void;
  batchSize: number;
  onBatchSizeChange: (size: number) => void;
  onPurgeSession: () => Promise<void>;
  onViewTestPdf: (token: string, fileName: string, testTitle: string) => void;
}

export function SettingsView({
  converterStatus,
  onConverterStatusChange,
  batchSize,
  onBatchSizeChange,
  onPurgeSession,
  onViewTestPdf,
}: SettingsViewProps) {
  const [remoteUrl, setRemoteUrl] = useState('');
  const [savingUrl, setSavingUrl] = useState(false);
  const [checkingConverter, setCheckingConverter] = useState(false);
  const [configMessage, setConfigMessage] = useState<string | null>(null);
  const [configError, setConfigError] = useState<string | null>(null);

  const [runningTests, setRunningTests] = useState(false);
  const [testReport, setTestReport] = useState<TestSuiteReport | null>(null);
  const [testError, setTestError] = useState<string | null>(null);

  const [purging, setPurging] = useState(false);
  const [purgeDone, setPurgeDone] = useState(false);

  async function handleRefreshStatus() {
    setCheckingConverter(true);
    setConfigError(null);
    setConfigMessage(null);
    try {
      const status = await fetchConverterStatus(true);
      onConverterStatusChange(status);
      if (status.graphConfigured && status.graphVerified === false && status.graphVerificationError) {
        setConfigError(status.graphVerificationError);
      } else if (status.graphConfigured && status.graphVerified === true) {
        setConfigMessage(
          `Conexión verificada: motor activo «${status.engineLabel}» · Microsoft Graph autenticado y con acceso al Drive${
            status.graphDriveName ? ` (${status.graphDriveName})` : ''
          }.`
        );
      } else if (status.available) {
        setConfigMessage(`Servicio verificado: motor activo «${status.engineLabel}».`);
      } else {
        setConfigError(status.message);
      }
    } catch (err) {
      setConfigError(
        err instanceof Error ? err.message : 'No se pudo consultar el estado del conversor.'
      );
    } finally {
      setCheckingConverter(false);
    }
  }

  async function handleSaveRemoteUrl() {
    setSavingUrl(true);
    setConfigError(null);
    setConfigMessage(null);
    try {
      const status = await updateConverterConfig(remoteUrl);
      onConverterStatusChange(status);
      setConfigMessage(
        remoteUrl.trim()
          ? 'URL del servicio externo de conversión guardada para la sesión actual.'
          : 'Configuración de servicio externo limpiada.'
      );
    } catch (err) {
      setConfigError(err instanceof Error ? err.message : 'URL inválida.');
    } finally {
      setSavingUrl(false);
    }
  }

  async function handleRunTests() {
    setRunningTests(true);
    setTestError(null);
    try {
      const report = await runAutomatedTestSuite();
      setTestReport(report);
    } catch (err) {
      setTestError(
        err instanceof Error ? err.message : 'Error al ejecutar las pruebas obligatorias.'
      );
    } finally {
      setRunningTests(false);
    }
  }

  async function handlePurge() {
    setPurging(true);
    setPurgeDone(false);
    try {
      await onPurgeSession();
      setPurgeDone(true);
    } finally {
      setPurging(false);
    }
  }

  const activeEngineName =
    converterStatus?.mode === 'libreoffice_local'
      ? 'LibreOffice local'
      : converterStatus?.mode === 'microsoft_graph'
      ? 'Microsoft 365 Graph'
      : converterStatus?.mode === 'remote_http'
      ? 'Servicio externo HTTP'
      : 'Ninguno disponible';

  return (
    <div className="space-y-8">
      <div className="border-b border-slate-200 pb-6">
        <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
          Configuración y Pruebas Obligatorias
        </h1>
        <p className="mt-1 text-sm text-slate-600">
          Gestione el motor real de conversión DOCX a PDF, parámetros de procesamiento por lotes,
          privacidad de sesión y verificación integral de los 8 escenarios obligatorios.
        </p>
      </div>

      {/* Section 1: PDF Conversion Engine */}
      <section className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-col justify-between gap-3 border-b border-slate-200 px-6 py-4 sm:flex-row sm:items-center">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Motor de conversión Word (.docx) a PDF
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Prioridad automática: 1. LibreOffice local · 2. Microsoft 365 Graph · 3. Servicio
              externo HTTP. Conserva fielmente paginación, tablas, encabezados y estilos.
            </p>
          </div>
          <button
            type="button"
            disabled={checkingConverter}
            onClick={handleRefreshStatus}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
          >
            <RefreshCw className={`h-3.5 w-3.5 ${checkingConverter ? 'animate-spin' : ''}`} />
            {checkingConverter ? 'Verificando...' : 'Verificar servicio'}
          </button>
        </div>

        <div className="space-y-5 p-6">
          {/* Active Engine Indicator (Green / Red with explicit label) */}
          <div className="flex items-start gap-3">
            {converterStatus?.available ? (
              <CheckCircle2 className="mt-0.5 h-5 w-5 shrink-0 text-emerald-600" />
            ) : (
              <XCircle className="mt-0.5 h-5 w-5 shrink-0 text-red-600" />
            )}
            <div className="min-w-0 flex-1 text-xs">
              <div className="flex flex-wrap items-center gap-2">
                <span
                  aria-hidden="true"
                  className={`inline-block h-2.5 w-2.5 rounded-full ${
                    converterStatus?.available ? 'bg-emerald-600' : 'bg-red-600'
                  }`}
                />
                <p className="font-semibold text-slate-900">
                  Motor activo: {activeEngineName}
                </p>
                <span className="text-slate-300" aria-hidden="true">
                  ·
                </span>
                <span
                  className={`font-semibold ${
                    converterStatus?.available ? 'text-emerald-700' : 'text-red-700'
                  }`}
                >
                  {converterStatus?.available ? 'Operativo' : 'No disponible'}
                </span>
              </div>

              <p className="mt-1 text-slate-600">{converterStatus?.message ?? 'Consultando...'}</p>

              {converterStatus?.binaryPath && (
                <p className="mt-1 font-mono text-[11px] text-slate-500">
                  Binario LibreOffice: {converterStatus.binaryPath}
                  {converterStatus.version ? ` (${converterStatus.version})` : ''}
                </p>
              )}

              {/* Microsoft 365 Graph Status & Missing Env Vars (Names only, never secrets) */}
              <div className="mt-3 border-t border-slate-100 pt-3">
                <div className="flex flex-wrap items-center gap-2">
                  <span
                    aria-hidden="true"
                    className={`inline-block h-2 w-2 rounded-full ${
                      converterStatus?.graphConfigured
                        ? converterStatus.graphVerified === false
                          ? 'bg-red-600'
                          : 'bg-emerald-600'
                        : 'bg-slate-400'
                    }`}
                  />
                  <span className="font-semibold text-slate-800">Microsoft 365 Graph:</span>
                  {converterStatus?.graphConfigured ? (
                    <span
                      className={
                        converterStatus.graphVerified === false
                          ? 'font-medium text-red-700'
                          : 'font-medium text-emerald-700'
                      }
                    >
                      {converterStatus.graphVerified === true
                        ? `Configurado y verificado (${converterStatus.graphDriveName ?? 'Drive accesible'})`
                        : converterStatus.graphVerified === false
                        ? 'Configurado con error de verificación'
                        : `Configurado (carpeta temporal: ${converterStatus.graphFolder ?? 'temp-cartas-pdf'})`}
                    </span>
                  ) : (
                    <span className="text-slate-600">No configurado en el servidor</span>
                  )}
                </div>

                {converterStatus &&
                  !converterStatus.graphConfigured &&
                  converterStatus.graphMissingEnvVars.length > 0 && (
                    <p className="mt-1.5 text-[11px] text-slate-600">
                      Variables de entorno faltantes para habilitar Microsoft Graph:{' '}
                      <code className="font-mono text-slate-800">
                        {converterStatus.graphMissingEnvVars.join(', ')}
                      </code>
                    </p>
                  )}

                {converterStatus?.graphVerificationError && (
                  <p className="mt-1.5 text-[11px] font-medium text-red-700">
                    Detalle de error Microsoft Graph: {converterStatus.graphVerificationError}
                  </p>
                )}
              </div>
            </div>
          </div>

          <div className="grid grid-cols-1 gap-6 border-t border-slate-200 pt-5 lg:grid-cols-2">
            <div className="space-y-1.5">
              <label htmlFor="remote-converter-url" className="block text-xs font-semibold text-slate-800">
                URL externa de conversión compatible (opcional, ej. Gotenberg HTTPS)
              </label>
              <div className="flex gap-2">
                <input
                  id="remote-converter-url"
                  type="url"
                  value={remoteUrl}
                  onChange={(e) => setRemoteUrl(e.target.value)}
                  placeholder="https://conversor.empresa.com/forms/libreoffice/convert"
                  className="flex-1 rounded-md border border-slate-300 px-3 py-2 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                />
                <button
                  type="button"
                  disabled={savingUrl}
                  onClick={handleSaveRemoteUrl}
                  className="rounded-md bg-slate-900 px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 disabled:opacity-50 whitespace-nowrap"
                >
                  {savingUrl ? 'Guardando...' : 'Aplicar'}
                </button>
              </div>
              <p className="text-[11px] text-slate-500">
                Se usa únicamente si LibreOffice local y Microsoft Graph no están disponibles.
                Bloquea direcciones locales o redes privadas por seguridad.
              </p>
            </div>

            <div className="space-y-1.5">
              <label htmlFor="default-batch-size" className="block text-xs font-semibold text-slate-800">
                Tamaño de lote predeterminado
              </label>
              <select
                id="default-batch-size"
                value={batchSize}
                onChange={(e) => onBatchSizeChange(Number(e.target.value))}
                className="w-full rounded-md border border-slate-300 bg-white px-3 py-2 text-xs text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600 sm:w-56"
              >
                <option value={10}>10 cartas por lote</option>
                <option value={25}>25 cartas por lote</option>
                <option value={50}>50 cartas por lote</option>
                <option value={100}>100 cartas por lote</option>
              </select>
              <p className="text-[11px] text-slate-500">
                Controla el procesamiento escalonado para cientos o miles de expedientes.
              </p>
            </div>
          </div>

          {configMessage && (
            <p className="text-xs font-medium text-emerald-700">{configMessage}</p>
          )}
          {configError && (
            <div className="rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
              {configError}
            </div>
          )}
        </div>
      </section>

      {/* Section 2: Mandatory Automated Test Suite (8 Scenarios) */}
      <section className="rounded-lg border border-slate-200 bg-white">
        <div className="flex flex-col justify-between gap-4 border-b border-slate-200 px-6 py-5 sm:flex-row sm:items-center">
          <div>
            <h2 className="text-base font-semibold text-slate-900">
              Suite de Pruebas Obligatorias (8 validaciones integrales)
            </h2>
            <p className="mt-0.5 text-xs text-slate-500">
              Ejecuta pruebas reales end-to-end para validar carta PREMIUM, carta PREFERENTE, nombre
              extenso, respuesta multi-párrafo, expediente duplicado, registro incompleto, plantilla
              no cargada y falla de conversión a PDF.
            </p>
          </div>
          <button
            type="button"
            disabled={runningTests}
            onClick={handleRunTests}
            className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-xs font-semibold text-white hover:bg-blue-800 transition-colors disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            {runningTests ? (
              <>
                <Loader2 className="h-4 w-4 animate-spin" />
                Ejecutando pruebas...
              </>
            ) : (
              <>
                <FlaskConical className="h-4 w-4" />
                Ejecutar las 8 pruebas obligatorias
              </>
            )}
          </button>
        </div>

        <div className="p-6">
          {testError && (
            <div className="mb-4 rounded-md border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800">
              {testError}
            </div>
          )}

          {!testReport ? (
            <p className="text-xs text-slate-500">
              Pulse «Ejecutar las 8 pruebas obligatorias» para comprobar en tiempo real la fidelidad
              de sustitución determinística y la generación de PDFs institucionales PREMIUM y
              PREFERENTE.
            </p>
          ) : (
            <div className="space-y-4">
              <div className="flex flex-wrap items-center justify-between gap-3 border-b border-slate-200 pb-3 text-xs">
                <span className="font-semibold text-slate-900 tabular-nums">
                  Resultado: {testReport.passedCount} de {testReport.totalCount} pruebas superadas
                </span>
                <span className="font-mono text-[11px] text-slate-500 tabular-nums">
                  Motor usado: {testReport.converterEngineLabel}
                  {testReport.converterVersion ? ` (${testReport.converterVersion})` : ''} ·{' '}
                  {formatDateTime(testReport.executedAt)}
                </span>
              </div>

              <div className="divide-y divide-slate-200">
                {testReport.results.map((tc) => (
                  <div
                    key={tc.id}
                    className="flex flex-col justify-between gap-3 py-3.5 sm:flex-row sm:items-start"
                  >
                    <div className="flex items-start gap-2.5">
                      {tc.passed ? (
                        <CheckCircle2 className="mt-0.5 h-4 w-4 shrink-0 text-emerald-700" />
                      ) : (
                        <XCircle className="mt-0.5 h-4 w-4 shrink-0 text-red-700" />
                      )}
                      <div>
                        <p className="text-xs font-semibold text-slate-900">
                          {tc.name}{' '}
                          <span className="ml-1 font-mono text-[11px] font-normal text-slate-400 tabular-nums">
                            ({formatDuration(tc.durationMs)})
                          </span>
                        </p>
                        <p className="mt-0.5 text-xs text-slate-600">{tc.details}</p>
                      </div>
                    </div>

                    {tc.previewToken && tc.pdfFileName && (
                      <button
                        type="button"
                        onClick={() => onViewTestPdf(tc.previewToken!, tc.pdfFileName!, tc.name)}
                        className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-[11px] font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
                      >
                        <Eye className="h-3.5 w-3.5" />
                        Ver PDF ({tc.pdfSize ? formatBytes(tc.pdfSize) : tc.pdfFileName})
                      </button>
                    )}
                  </div>
                ))}
              </div>
            </div>
          )}
        </div>
      </section>

      {/* Section 3: Privacy & Ephemeral Data Purge */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-col justify-between gap-4 sm:flex-row sm:items-center">
          <div className="flex items-start gap-3">
            <ShieldCheck className="mt-0.5 h-5 w-5 shrink-0 text-slate-700" />
            <div>
              <h2 className="text-sm font-semibold text-slate-900">
                Privacidad y retención efímera de documentos
              </h2>
              <p className="mt-1 max-w-2xl text-xs text-slate-600">
                Las plantillas Word, los registros de clientes y los PDF generados se procesan
                exclusivamente en memoria efímera de su sesión actual y se eliminan automáticamente
                del servidor tras inactividad o al pulsar el botón de purga. Ningún dato personal se
                registra en logs técnicos ni se envía a modelos generativos.
              </p>
            </div>
          </div>

          <button
            type="button"
            disabled={purging}
            onClick={handlePurge}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-4 py-2 text-xs font-medium text-slate-700 hover:border-red-300 hover:bg-red-50 hover:text-red-700 transition-colors disabled:opacity-50 whitespace-nowrap shrink-0"
          >
            <Trash2 className="h-3.5 w-3.5" />
            {purging ? 'Purgando...' : 'Purgar documentos de sesión'}
          </button>
        </div>
        {purgeDone && (
          <p className="mt-3 text-xs font-medium text-emerald-700">
            Todos los documentos, plantillas y PDFs de la sesión fueron eliminados de la memoria del
            servidor.
          </p>
        )}
      </section>
    </div>
  );
}
