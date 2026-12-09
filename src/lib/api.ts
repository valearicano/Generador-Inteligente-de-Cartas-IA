import type {
  BatchJobProgress,
  CanonicalField,
  ClientType,
  ColumnMapping,
  ConverterStatus,
  ExcelWorkbookInfo,
  LetterRecord,
  TemplateInfo,
  TestSuiteReport,
} from '../shared/types';

// Generate an ephemeral per-tab session ID held strictly in memory (no PII persisted)
const SESSION_ID: string =
  typeof crypto !== 'undefined' && typeof crypto.randomUUID === 'function'
    ? crypto.randomUUID()
    : '00000000-0000-4000-8000-000000000001';

export function getSessionId(): string {
  return SESSION_ID;
}

function sessionHeaders(extra?: Record<string, string>): Record<string, string> {
  return {
    'X-Session-Id': SESSION_ID,
    ...extra,
  };
}

async function parseJsonOrThrow<T>(res: Response): Promise<T> {
  const rawText = await res.text().catch(() => '');
  let data: Record<string, unknown> = {};
  if (rawText) {
    try {
      data = JSON.parse(rawText) as Record<string, unknown>;
    } catch {
      data = {};
    }
  }
  if (!res.ok) {
    const jsonError = typeof data?.error === 'string' && data.error.trim() ? data.error.trim() : null;
    const plainHint =
      !jsonError && rawText && !rawText.trim().startsWith('<')
        ? rawText.trim().slice(0, 200)
        : null;
    const msg =
      jsonError ??
      plainHint ??
      (res.status === 404
        ? 'Endpoint de API no encontrado (HTTP 404). Verifique que el servidor backend (server.ts) esté en ejecución.'
        : `Error del servidor (HTTP ${res.status}).`);
    const err = new Error(msg) as Error & { code?: string };
    if (typeof data?.code === 'string') err.code = data.code;
    throw err;
  }
  return data as T;
}

export async function fetchConverterStatus(verify = false): Promise<ConverterStatus> {
  const url = verify ? '/api/converter/status?verify=1' : '/api/converter/status';
  const res = await fetch(url, { headers: sessionHeaders() });
  return parseJsonOrThrow<ConverterStatus>(res);
}

export async function updateConverterConfig(remoteConverterUrl: string): Promise<ConverterStatus> {
  const res = await fetch('/api/converter/config', {
    method: 'POST',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({ remoteConverterUrl }),
  });
  return parseJsonOrThrow<ConverterStatus>(res);
}

export async function uploadTemplateDocx(type: ClientType, file: File): Promise<TemplateInfo> {
  const form = new FormData();
  form.append('file', file);
  const res = await fetch(`/api/templates/${type}`, {
    method: 'POST',
    headers: sessionHeaders(),
    body: form,
  });
  const data = await parseJsonOrThrow<{ template: TemplateInfo }>(res);
  return data.template;
}

export async function updateTemplateMapping(
  type: ClientType,
  textMapping: Partial<Record<CanonicalField, string>>
): Promise<TemplateInfo> {
  const res = await fetch(`/api/templates/${type}/mapping`, {
    method: 'PUT',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({ textMapping }),
  });
  const data = await parseJsonOrThrow<{ template: TemplateInfo }>(res);
  return data.template;
}

export async function deleteTemplateDocx(type: ClientType): Promise<void> {
  const res = await fetch(`/api/templates/${type}`, {
    method: 'DELETE',
    headers: sessionHeaders(),
  });
  await parseJsonOrThrow<{ ok: boolean }>(res);
}

export async function uploadExcelFile(
  file: File
): Promise<{ workbook: ExcelWorkbookInfo; records: LetterRecord[] }> {
  const form = new FormData();
  form.append('file', file);
  const res = await fetch('/api/excel/upload', {
    method: 'POST',
    headers: sessionHeaders(),
    body: form,
  });
  return parseJsonOrThrow<{ workbook: ExcelWorkbookInfo; records: LetterRecord[] }>(res);
}

export async function configureExcelSheetOrMapping(params: {
  sheetName?: string;
  columnMapping?: ColumnMapping;
}): Promise<{ workbook: ExcelWorkbookInfo; records: LetterRecord[] }> {
  const res = await fetch('/api/excel/configure', {
    method: 'POST',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify(params),
  });
  return parseJsonOrThrow<{ workbook: ExcelWorkbookInfo; records: LetterRecord[] }>(res);
}

export async function fetchLetterPreviewBlob(
  record: Pick<LetterRecord, 'expediente' | 'cliente' | 'tipo' | 'tipoRaw' | 'subtitulo' | 'respuesta'>,
  format: 'pdf' | 'docx' = 'pdf'
): Promise<Blob> {
  const res = await fetch(`/api/preview?format=${format}`, {
    method: 'POST',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify(record),
  });
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    const err = new Error(
      typeof data?.error === 'string'
        ? data.error
        : `No se pudo generar la vista previa (HTTP ${res.status}).`
    ) as Error & { code?: string };
    if (typeof data?.code === 'string') err.code = data.code;
    throw err;
  }
  return res.blob();
}

export async function startBatchGeneration(
  records: LetterRecord[],
  batchSize: number
): Promise<{ jobId: string; progress: BatchJobProgress }> {
  const res = await fetch('/api/batch/start', {
    method: 'POST',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({ records, batchSize }),
  });
  return parseJsonOrThrow<{ jobId: string; progress: BatchJobProgress }>(res);
}

export async function pollBatchStatus(jobId: string): Promise<{
  progress: BatchJobProgress;
  outcomes: Record<
    string,
    {
      status: 'GENERADO' | 'ERROR';
      pdfFileName?: string;
      generatedAt?: string;
      pdfSize?: number;
      generationError?: string;
      errorCode?: string;
    }
  >;
}> {
  const res = await fetch(`/api/batch/${encodeURIComponent(jobId)}/status`, {
    headers: sessionHeaders(),
  });
  return parseJsonOrThrow(res);
}

export async function fetchGeneratedPdfBlob(recordId: string): Promise<Blob> {
  const res = await fetch(`/api/letters/${encodeURIComponent(recordId)}/pdf`, {
    headers: sessionHeaders(),
  });
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    throw new Error(data?.error ?? 'No se encontró el archivo PDF solicitado.');
  }
  return res.blob();
}

export async function downloadAllLettersZip(): Promise<void> {
  const res = await fetch('/api/letters/zip', { headers: sessionHeaders() });
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    throw new Error(data?.error ?? 'No se pudo descargar el archivo ZIP.');
  }
  const blob = await res.blob();
  triggerBrowserDownload(blob, 'CARTAS_GENERADAS.zip');
}

export async function downloadProcessingReportExcel(records: LetterRecord[]): Promise<void> {
  const res = await fetch('/api/reports/excel', {
    method: 'POST',
    headers: sessionHeaders({ 'Content-Type': 'application/json' }),
    body: JSON.stringify({ records }),
  });
  if (!res.ok) {
    const data = await res.json().catch(() => ({}));
    throw new Error(data?.error ?? 'No se pudo generar el reporte Excel.');
  }
  const blob = await res.blob();
  triggerBrowserDownload(blob, 'REPORTE_PROCESAMIENTO.xlsx');
}

export async function downloadReferenceSample(
  kind: 'premium-docx' | 'preferente-docx' | 'excel',
  fileName: string
): Promise<void> {
  const res = await fetch(`/api/samples/${kind}`);
  if (!res.ok) throw new Error('No se pudo descargar el archivo de referencia.');
  const blob = await res.blob();
  triggerBrowserDownload(blob, fileName);
}

export async function runAutomatedTestSuite(): Promise<TestSuiteReport> {
  const res = await fetch('/api/tests/run', {
    method: 'POST',
    headers: sessionHeaders(),
  });
  return parseJsonOrThrow<TestSuiteReport>(res);
}

export async function fetchTestArtifactPdfBlob(token: string): Promise<Blob> {
  const res = await fetch(`/api/tests/artifact/${encodeURIComponent(token)}`, {
    headers: sessionHeaders(),
  });
  if (!res.ok) {
    throw new Error('No se pudo cargar el PDF de prueba.');
  }
  return res.blob();
}

export async function purgeServerSession(): Promise<void> {
  const res = await fetch('/api/session/purge', {
    method: 'POST',
    headers: sessionHeaders(),
  });
  await parseJsonOrThrow<{ ok: boolean }>(res);
}

export function triggerBrowserDownload(blob: Blob, fileName: string): void {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 10000);
}
