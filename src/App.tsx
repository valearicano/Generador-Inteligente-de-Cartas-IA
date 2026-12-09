import { useCallback, useEffect, useMemo, useRef, useState } from 'react';
import {
  CheckSquare,
  Clock,
  FileCheck2,
  FileSpreadsheet,
  FileText,
  FolderArchive,
  LayoutDashboard,
  Menu,
  Play,
  Settings,
  X,
} from 'lucide-react';
import type {
  BatchJobProgress,
  ClientType,
  ConverterStatus,
  ExcelWorkbookInfo,
  LetterRecord,
  NavSection,
  ProcessHistoryEntry,
  TemplateInfo,
} from './shared/types';
import { sanitizeExpedienteFilename, validateRecords } from './shared/validation';
import {
  downloadAllLettersZip,
  downloadProcessingReportExcel,
  fetchConverterStatus,
  fetchGeneratedPdfBlob,
  fetchLetterPreviewBlob,
  fetchTestArtifactPdfBlob,
  pollBatchStatus,
  purgeServerSession,
  startBatchGeneration,
  triggerBrowserDownload,
} from './lib/api';
import { DashboardView } from './components/DashboardView';
import { TemplatesView } from './components/TemplatesView';
import { ExcelUploadView } from './components/ExcelUploadView';
import { ValidationView } from './components/ValidationView';
import { GenerateBatchView } from './components/GenerateBatchView';
import { ResultsView } from './components/ResultsView';
import { HistoryView } from './components/HistoryView';
import { SettingsView } from './components/SettingsView';
import { PdfPreviewModal } from './components/PdfPreviewModal';

const HISTORY_STORAGE_KEY = 'gic_process_history_v1';

const NAV_ITEMS: Array<{
  id: NavSection;
  label: string;
  icon: typeof LayoutDashboard;
}> = [
  { id: 'dashboard', label: 'Dashboard', icon: LayoutDashboard },
  { id: 'plantillas', label: 'Cargar plantillas', icon: FileText },
  { id: 'excel', label: 'Cargar base Excel', icon: FileSpreadsheet },
  { id: 'validar', label: 'Validar registros', icon: CheckSquare },
  { id: 'generar', label: 'Generar cartas', icon: Play },
  { id: 'resultados', label: 'Cartas generadas', icon: FileCheck2 },
  { id: 'historial', label: 'Historial de procesos', icon: Clock },
  { id: 'configuracion', label: 'Configuración', icon: Settings },
];

function loadHistory(): ProcessHistoryEntry[] {
  try {
    const raw = localStorage.getItem(HISTORY_STORAGE_KEY);
    if (!raw) return [];
    const parsed = JSON.parse(raw);
    return Array.isArray(parsed) ? parsed : [];
  } catch {
    return [];
  }
}

export default function App() {
  const [activeSection, setActiveSection] = useState<NavSection>('dashboard');
  const [mobileNavOpen, setMobileNavOpen] = useState(false);

  const [premiumTemplate, setPremiumTemplate] = useState<TemplateInfo | null>(null);
  const [preferenteTemplate, setPreferenteTemplate] = useState<TemplateInfo | null>(null);
  const [workbook, setWorkbook] = useState<ExcelWorkbookInfo | null>(null);
  const [records, setRecords] = useState<LetterRecord[]>([]);
  const [converterStatus, setConverterStatus] = useState<ConverterStatus | null>(null);
  const [batchSize, setBatchSize] = useState<number>(25);
  const [activeJob, setActiveJob] = useState<BatchJobProgress | null>(null);
  const [history, setHistory] = useState<ProcessHistoryEntry[]>(() => loadHistory());

  const [notice, setNotice] = useState<{ kind: 'success' | 'error'; text: string } | null>(null);

  // Preview Modal State
  const [previewState, setPreviewState] = useState<{
    open: boolean;
    title: string;
    subtitle?: string;
    fileName: string;
    blob: Blob | null;
    blobType: 'pdf' | 'docx';
    loading: boolean;
    error: string | null;
  }>({
    open: false,
    title: '',
    fileName: 'vista_previa.pdf',
    blob: null,
    blobType: 'pdf',
    loading: false,
    error: null,
  });

  const pollTimerRef = useRef<number | null>(null);
  const jobStartedMsRef = useRef<number>(0);

  const templateAvailability = useMemo(
    () => ({
      premiumLoaded: Boolean(premiumTemplate),
      premiumReady: Boolean(premiumTemplate?.allMarkersReady),
      preferenteLoaded: Boolean(preferenteTemplate),
      preferenteReady: Boolean(preferenteTemplate?.allMarkersReady),
    }),
    [premiumTemplate, preferenteTemplate]
  );

  // Check converter status on initial load
  useEffect(() => {
    fetchConverterStatus()
      .then(setConverterStatus)
      .catch((err) => {
        setConverterStatus({
          available: false,
          mode: 'unavailable',
          engineLabel: 'No disponible',
          graphConfigured: false,
          graphMissingEnvVars: [],
          remoteUrlConfigured: false,
          message:
            err instanceof Error
              ? err.message
              : 'No se pudo consultar el estado del servicio de conversión PDF.',
        });
      });
  }, []);

  // Re-validate records whenever template availability changes
  useEffect(() => {
    setRecords((prev) => (prev.length > 0 ? validateRecords(prev, templateAvailability) : prev));
  }, [templateAvailability]);

  // Cleanup polling on unmount
  useEffect(() => {
    return () => {
      if (pollTimerRef.current !== null) {
        window.clearInterval(pollTimerRef.current);
      }
    };
  }, []);

  const showNotice = useCallback((kind: 'success' | 'error', text: string) => {
    setNotice({ kind, text });
    window.setTimeout(() => {
      setNotice((curr) => (curr?.text === text ? null : curr));
    }, 6000);
  }, []);

  const persistHistoryEntry = useCallback((entry: ProcessHistoryEntry) => {
    setHistory((prev) => {
      const next = [entry, ...prev].slice(0, 50);
      try {
        localStorage.setItem(HISTORY_STORAGE_KEY, JSON.stringify(next));
      } catch {
        // Ignore storage quota errors
      }
      return next;
    });
  }, []);

  const handleTemplateUpdated = useCallback(
    (type: ClientType, template: TemplateInfo | null) => {
      if (type === 'PREMIUM') {
        setPremiumTemplate(template);
      } else {
        setPreferenteTemplate(template);
      }
      if (template) {
        showNotice(
          'success',
          `Plantilla ${type} cargada (${template.fileName}).`
        );
      }
    },
    [showNotice]
  );

  const handleExcelLoaded = useCallback(
    (wb: ExcelWorkbookInfo, loadedRecords: LetterRecord[]) => {
      setWorkbook(wb);
      setRecords(validateRecords(loadedRecords, templateAvailability));
      setActiveJob(null);
      showNotice(
        'success',
        `Base Excel cargada: ${loadedRecords.length} registros leídos desde "${wb.activeSheet}".`
      );
    },
    [templateAvailability, showNotice]
  );

  const handleUpdateRecord = useCallback(
    (
      recordId: string,
      patch: Partial<
        Pick<LetterRecord, 'expediente' | 'cliente' | 'tipoRaw' | 'subtitulo' | 'respuesta'>
      >
    ) => {
      setRecords((prev) => {
        const updated = prev.map((r) =>
          r.id === recordId
            ? {
                ...r,
                ...patch,
                // Reset generated state when edited so it must be re-approved/regenerated accurately
                status: r.status === 'GENERADO' ? ('VALIDO' as const) : r.status,
                pdfFileName: r.status === 'GENERADO' ? undefined : r.pdfFileName,
                generatedAt: r.status === 'GENERADO' ? undefined : r.generatedAt,
                generationError: undefined,
              }
            : r
        );
        return validateRecords(updated, templateAvailability);
      });
    },
    [templateAvailability]
  );

  const handleToggleApprove = useCallback(
    (recordId: string) => {
      setRecords((prev) => {
        const updated = prev.map((r) =>
          r.id === recordId && r.validationErrors.length === 0
            ? { ...r, approved: !r.approved }
            : r
        );
        return validateRecords(updated, templateAvailability);
      });
    },
    [templateAvailability]
  );

  const handleApproveAllValid = useCallback(() => {
    setRecords((prev) => {
      const updated = prev.map((r) =>
        r.validationErrors.length === 0 ? { ...r, approved: true } : r
      );
      return validateRecords(updated, templateAvailability);
    });
    showNotice('success', 'Todos los registros válidos han sido aprobados para generación.');
  }, [templateAvailability, showNotice]);

  const handleClearApprovals = useCallback(() => {
    setRecords((prev) => {
      const updated = prev.map((r) =>
        r.status === 'GENERADO' ? r : { ...r, approved: false }
      );
      return validateRecords(updated, templateAvailability);
    });
  }, [templateAvailability]);

  const handleDeleteRecord = useCallback(
    (recordId: string) => {
      setRecords((prev) => {
        const filtered = prev.filter((r) => r.id !== recordId);
        return validateRecords(filtered, templateAvailability);
      });
    },
    [templateAvailability]
  );

  const handlePreviewRecord = useCallback(
    async (record: LetterRecord) => {
      const safeName = `${sanitizeExpedienteFilename(record.expediente || 'vista_previa')}.pdf`;
      setPreviewState({
        open: true,
        title: `Vista previa · Expediente ${record.expediente || '(Sin expediente)'}`,
        subtitle: `${record.cliente} · Plantilla ${record.tipo ?? 'N/D'}`,
        fileName: safeName,
        blob: null,
        blobType: 'pdf',
        loading: true,
        error: null,
      });

      try {
        const pdfBlob = await fetchLetterPreviewBlob(record, 'pdf');
        setPreviewState((prev) => ({
          ...prev,
          blob: pdfBlob,
          blobType: 'pdf',
          loading: false,
        }));
      } catch (err) {
        // If LibreOffice PDF converter is unavailable, transparently offer DOCX visual preview
        const code = (err as Error & { code?: string })?.code;
        if (code === 'CONVERTER_UNAVAILABLE') {
          try {
            const docxBlob = await fetchLetterPreviewBlob(record, 'docx');
            setPreviewState((prev) => ({
              ...prev,
              fileName: `${sanitizeExpedienteFilename(record.expediente || 'vista_previa')}.docx`,
              blob: docxBlob,
              blobType: 'docx',
              loading: false,
            }));
            return;
          } catch {
            // Fall through to error message
          }
        }

        setPreviewState((prev) => ({
          ...prev,
          loading: false,
          error:
            err instanceof Error ? err.message : 'No se pudo generar la vista previa de la carta.',
        }));
      }
    },
    []
  );

  const handleStartGeneration = useCallback(async () => {
    if (pollTimerRef.current !== null) {
      window.clearInterval(pollTimerRef.current);
      pollTimerRef.current = null;
    }

    jobStartedMsRef.current = Date.now();
    const { jobId, progress } = await startBatchGeneration(records, batchSize);
    setActiveJob(progress);

    const pollOnce = async () => {
      try {
        const snap = await pollBatchStatus(jobId);
        setActiveJob(snap.progress);

        // Merge individual letter outcomes cleanly into React state
        let latestRecordsSnapshot: LetterRecord[] = [];
        setRecords((prev) => {
          const next = prev.map((rec) => {
            const out = snap.outcomes[rec.id];
            if (!out) return rec;
            return {
              ...rec,
              status: out.status,
              pdfFileName: out.pdfFileName,
              generatedAt: out.generatedAt,
              pdfSize: out.pdfSize,
              generationError: out.generationError,
              errorCode: out.errorCode,
            };
          });
          latestRecordsSnapshot = next;
          return next;
        });

        if (snap.progress.status === 'completed' || snap.progress.status === 'failed') {
          if (pollTimerRef.current !== null) {
            window.clearInterval(pollTimerRef.current);
            pollTimerRef.current = null;
          }

          const totalRecs = latestRecordsSnapshot.length;
          const genCount = latestRecordsSnapshot.filter((r) => r.status === 'GENERADO').length;
          const pendCount = latestRecordsSnapshot.filter(
            (r) => r.status === 'PENDIENTE_VALIDACION'
          ).length;
          const errCount = latestRecordsSnapshot.filter((r) => r.status === 'ERROR').length;

          persistHistoryEntry({
            id: jobId,
            timestamp: new Date().toISOString(),
            excelFileName: workbook?.fileName ?? 'Base sin nombre',
            premiumTemplateName: premiumTemplate?.fileName ?? null,
            preferenteTemplateName: preferenteTemplate?.fileName ?? null,
            totalRecords: totalRecs,
            totalPremium: latestRecordsSnapshot.filter((r) => r.tipo === 'PREMIUM').length,
            totalPreferente: latestRecordsSnapshot.filter((r) => r.tipo === 'PREFERENTE').length,
            generatedCount: genCount,
            pendingCount: pendCount,
            errorCount: errCount,
            successRate: totalRecs > 0 ? Math.round((genCount / totalRecs) * 1000) / 10 : 0,
            durationMs: Math.max(100, Date.now() - jobStartedMsRef.current),
          });

          if (snap.progress.succeeded > 0) {
            showNotice(
              'success',
              `Generación finalizada: ${snap.progress.succeeded} cartas PDF listas para descarga.`
            );
          } else {
            showNotice(
              'error',
              'El lote finalizó sin cartas generadas. Revise el detalle de errores.'
            );
          }
        }
      } catch {
        if (pollTimerRef.current !== null) {
          window.clearInterval(pollTimerRef.current);
          pollTimerRef.current = null;
        }
      }
    };

    pollTimerRef.current = window.setInterval(() => {
      void pollOnce();
    }, 650);
  }, [records, batchSize, workbook, premiumTemplate, preferenteTemplate, persistHistoryEntry, showNotice]);

  const handleViewGeneratedPdf = useCallback(async (record: LetterRecord) => {
    setPreviewState({
      open: true,
      title: `Carta PDF · Expediente ${record.expediente}`,
      subtitle: `${record.cliente} · ${record.tipo ?? ''} · ${record.pdfFileName ?? ''}`,
      fileName: record.pdfFileName ?? `${sanitizeExpedienteFilename(record.expediente)}.pdf`,
      blob: null,
      blobType: 'pdf',
      loading: true,
      error: null,
    });

    try {
      const blob = await fetchGeneratedPdfBlob(record.id);
      setPreviewState((prev) => ({ ...prev, blob, loading: false }));
    } catch (err) {
      setPreviewState((prev) => ({
        ...prev,
        loading: false,
        error: err instanceof Error ? err.message : 'No se pudo abrir el PDF generado.',
      }));
    }
  }, []);

  const handleDownloadSinglePdf = useCallback(
    async (record: LetterRecord) => {
      try {
        const blob = await fetchGeneratedPdfBlob(record.id);
        triggerBrowserDownload(
          blob,
          record.pdfFileName ?? `${sanitizeExpedienteFilename(record.expediente)}.pdf`
        );
      } catch (err) {
        showNotice(
          'error',
          err instanceof Error ? err.message : 'No se pudo descargar el PDF.'
        );
      }
    },
    [showNotice]
  );

  const handleDownloadZip = useCallback(async () => {
    try {
      await downloadAllLettersZip();
    } catch (err) {
      showNotice('error', err instanceof Error ? err.message : 'Error al descargar el ZIP.');
    }
  }, [showNotice]);

  const handleDownloadReport = useCallback(async () => {
    try {
      await downloadProcessingReportExcel(records);
    } catch (err) {
      showNotice(
        'error',
        err instanceof Error ? err.message : 'Error al generar el reporte Excel.'
      );
    }
  }, [records, showNotice]);

  const handleViewTestPdf = useCallback(
    async (token: string, fileName: string, testTitle: string) => {
      setPreviewState({
        open: true,
        title: `Prueba verificada · ${testTitle}`,
        subtitle: fileName,
        fileName,
        blob: null,
        blobType: 'pdf',
        loading: true,
        error: null,
      });

      try {
        const blob = await fetchTestArtifactPdfBlob(token);
        setPreviewState((prev) => ({ ...prev, blob, loading: false }));
      } catch (err) {
        setPreviewState((prev) => ({
          ...prev,
          loading: false,
          error: err instanceof Error ? err.message : 'No se pudo cargar el PDF de prueba.',
        }));
      }
    },
    []
  );

  const handlePurgeSession = useCallback(async () => {
    await purgeServerSession();
    setPremiumTemplate(null);
    setPreferenteTemplate(null);
    setWorkbook(null);
    setRecords([]);
    setActiveJob(null);
    showNotice('success', 'Documentos y sesión purgados correctamente del servidor.');
  }, [showNotice]);

  const handleClearHistory = useCallback(() => {
    setHistory([]);
    try {
      localStorage.removeItem(HISTORY_STORAGE_KEY);
    } catch {
      // ignore
    }
  }, []);

  const generatedCount = records.filter((r) => r.status === 'GENERADO').length;
  const pendingCount = records.filter((r) => r.status === 'PENDIENTE_VALIDACION').length;
  const activeNavMeta = NAV_ITEMS.find((n) => n.id === activeSection) ?? NAV_ITEMS[0];

  return (
    <div className="flex min-h-screen bg-slate-50 text-slate-900">
      {/* Mobile Drawer Backdrop */}
      {mobileNavOpen && (
        <div
          className="fixed inset-0 z-40 bg-slate-900/50 lg:hidden"
          onClick={() => setMobileNavOpen(false)}
          aria-hidden="true"
        />
      )}

      {/* Fixed Institutional Sidebar */}
      <aside
        className={`fixed inset-y-0 left-0 z-40 flex w-[260px] flex-col border-r border-slate-800 bg-slate-900 text-slate-200 transition-transform duration-200 lg:static lg:translate-x-0 ${
          mobileNavOpen ? 'translate-x-0' : '-translate-x-full'
        }`}
      >
        <div className="flex h-16 items-center justify-between border-b border-slate-800 px-5">
          <button
            type="button"
            onClick={() => {
              setActiveSection('dashboard');
              setMobileNavOpen(false);
            }}
            className="text-left"
          >
            <span className="block font-display text-sm font-bold tracking-tight text-white whitespace-nowrap">
              Generador de Cartas – IA
            </span>
          </button>
          <button
            type="button"
            onClick={() => setMobileNavOpen(false)}
            className="inline-flex h-8 w-8 items-center justify-center rounded-md text-slate-400 hover:bg-slate-800 hover:text-white lg:hidden"
            aria-label="Cerrar menú"
          >
            <X className="h-4 w-4" />
          </button>
        </div>

        <nav className="flex-1 space-y-1 overflow-y-auto px-3 py-4" aria-label="Menú principal">
          {NAV_ITEMS.map((item) => {
            const Icon = item.icon;
            const active = activeSection === item.id;
            let countHint: string | null = null;
            if (item.id === 'validar' && pendingCount > 0) countHint = String(pendingCount);
            if (item.id === 'resultados' && generatedCount > 0) countHint = String(generatedCount);

            return (
              <button
                key={item.id}
                type="button"
                onClick={() => {
                  setActiveSection(item.id);
                  setMobileNavOpen(false);
                }}
                className={`flex w-full items-center justify-between rounded-md px-3 py-2.5 text-left text-sm font-medium transition-colors whitespace-nowrap ${
                  active
                    ? 'bg-slate-800 text-white'
                    : 'text-slate-300 hover:bg-slate-800/60 hover:text-white'
                }`}
              >
                <span className="flex items-center gap-3 min-w-0">
                  <Icon
                    className={`h-4 w-4 shrink-0 ${active ? 'text-blue-400' : 'text-slate-400'}`}
                  />
                  <span className="truncate">{item.label}</span>
                </span>
                {countHint && (
                  <span
                    className={`font-mono text-xs tabular-nums ${
                      item.id === 'validar' ? 'text-amber-400' : 'text-emerald-400'
                    }`}
                  >
                    {countHint}
                  </span>
                )}
              </button>
            );
          })}
        </nav>

        <div className="border-t border-slate-800 px-5 py-4 text-[11px] text-slate-400">
          <p className="font-medium text-slate-300">Sustitución determinística</p>
          <p className="mt-0.5 leading-relaxed">
            Plantillas institucionales intactas · Sin retención permanente de documentos.
          </p>
        </div>
      </aside>

      {/* Main Content Shell */}
      <div className="flex min-w-0 flex-1 flex-col">
        {/* Clean 1-row Top Bar (Breadcrumb + 1 Primary Action) */}
        <header className="sticky top-0 z-30 flex h-16 items-center justify-between gap-4 border-b border-slate-200 bg-white px-4 sm:px-8">
          <div className="flex min-w-0 items-center gap-3">
            <button
              type="button"
              onClick={() => setMobileNavOpen(true)}
              className="inline-flex h-9 w-9 items-center justify-center rounded-md border border-slate-200 text-slate-700 hover:bg-slate-50 lg:hidden"
              aria-label="Abrir menú"
            >
              <Menu className="h-4 w-4" />
            </button>

            <div className="flex min-w-0 items-center gap-2 text-sm">
              <span className="hidden text-slate-500 sm:inline whitespace-nowrap">
                Generador Inteligente de Cartas
              </span>
              <span className="hidden text-slate-300 sm:inline" aria-hidden="true">
                /
              </span>
              <span className="truncate font-semibold text-slate-900">
                {activeNavMeta.label}
              </span>
            </div>
          </div>

          <div className="flex items-center gap-3 shrink-0">
            {generatedCount > 0 ? (
              <button
                type="button"
                onClick={handleDownloadZip}
                className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-3.5 py-2 text-xs font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
              >
                <FolderArchive className="h-3.5 w-3.5" />
                Descargar ZIP ({generatedCount})
              </button>
            ) : (
              <button
                type="button"
                onClick={() =>
                  setActiveSection(
                    !premiumTemplate && !preferenteTemplate
                      ? 'plantillas'
                      : !workbook
                      ? 'excel'
                      : 'validar'
                  )
                }
                className="inline-flex items-center gap-2 rounded-md bg-slate-900 px-3.5 py-2 text-xs font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap shrink-0"
              >
                {!premiumTemplate && !preferenteTemplate
                  ? 'Cargar plantillas'
                  : !workbook
                  ? 'Cargar Excel'
                  : 'Validar y aprobar'}
              </button>
            )}
          </div>
        </header>

        {/* Inline Feedback Banner */}
        {notice && (
          <div
            className={`border-b px-4 py-2.5 text-xs font-medium sm:px-8 ${
              notice.kind === 'success'
                ? 'border-emerald-200 bg-emerald-50 text-emerald-900'
                : 'border-red-200 bg-red-50 text-red-900'
            }`}
          >
            <div className="mx-auto flex max-w-7xl items-center justify-between gap-4">
              <span>{notice.text}</span>
              <button
                type="button"
                onClick={() => setNotice(null)}
                className="text-current opacity-70 hover:opacity-100"
                aria-label="Descartar aviso"
              >
                <X className="h-3.5 w-3.5" />
              </button>
            </div>
          </div>
        )}

        {/* Active Module Viewport */}
        <main className="mx-auto w-full max-w-7xl flex-1 px-4 py-6 sm:px-8 sm:py-8">
          {activeSection === 'dashboard' && (
            <DashboardView
              records={records}
              premiumTemplate={premiumTemplate}
              preferenteTemplate={preferenteTemplate}
              workbook={workbook}
              converterStatus={converterStatus}
              activeJob={activeJob}
              onNavigate={setActiveSection}
              onDownloadZip={handleDownloadZip}
              onDownloadReport={handleDownloadReport}
            />
          )}

          {activeSection === 'plantillas' && (
            <TemplatesView
              premiumTemplate={premiumTemplate}
              preferenteTemplate={preferenteTemplate}
              onTemplateUpdated={handleTemplateUpdated}
              onNavigate={setActiveSection}
            />
          )}

          {activeSection === 'excel' && (
            <ExcelUploadView
              workbook={workbook}
              records={records}
              onExcelLoaded={handleExcelLoaded}
              onNavigate={setActiveSection}
            />
          )}

          {activeSection === 'validar' && (
            <ValidationView
              records={records}
              premiumTemplate={premiumTemplate}
              preferenteTemplate={preferenteTemplate}
              onUpdateRecord={handleUpdateRecord}
              onToggleApprove={handleToggleApprove}
              onApproveAllValid={handleApproveAllValid}
              onClearApprovals={handleClearApprovals}
              onDeleteRecord={handleDeleteRecord}
              onPreviewRecord={handlePreviewRecord}
              onNavigate={setActiveSection}
            />
          )}

          {activeSection === 'generar' && (
            <GenerateBatchView
              records={records}
              premiumTemplate={premiumTemplate}
              preferenteTemplate={preferenteTemplate}
              converterStatus={converterStatus}
              activeJob={activeJob}
              batchSize={batchSize}
              onBatchSizeChange={setBatchSize}
              onStartGeneration={handleStartGeneration}
              onDownloadZip={handleDownloadZip}
              onDownloadReport={handleDownloadReport}
              onNavigate={setActiveSection}
            />
          )}

          {activeSection === 'resultados' && (
            <ResultsView
              records={records}
              onViewPdf={handleViewGeneratedPdf}
              onDownloadPdf={handleDownloadSinglePdf}
              onDownloadZip={handleDownloadZip}
              onDownloadReport={handleDownloadReport}
              onNavigate={setActiveSection}
            />
          )}

          {activeSection === 'historial' && (
            <HistoryView history={history} onClearHistory={handleClearHistory} />
          )}

          {activeSection === 'configuracion' && (
            <SettingsView
              converterStatus={converterStatus}
              onConverterStatusChange={setConverterStatus}
              batchSize={batchSize}
              onBatchSizeChange={setBatchSize}
              onPurgeSession={handlePurgeSession}
              onViewTestPdf={handleViewTestPdf}
            />
          )}
        </main>
      </div>

      {/* Unified PDF / DOCX Preview Modal */}
      <PdfPreviewModal
        open={previewState.open}
        title={previewState.title}
        subtitle={previewState.subtitle}
        fileName={previewState.fileName}
        blob={previewState.blob}
        blobType={previewState.blobType}
        loading={previewState.loading}
        error={previewState.error}
        onClose={() => setPreviewState((prev) => ({ ...prev, open: false }))}
      />
    </div>
  );
}
