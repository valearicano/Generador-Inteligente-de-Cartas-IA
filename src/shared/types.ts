export type ClientType = 'PREMIUM' | 'PREFERENTE';

export type CanonicalField =
  | 'NUMERO_EXPEDIENTE'
  | 'NOMBRE_CLIENTE'
  | 'SUBTITULO'
  | 'RESPUESTA';

export type ExcelFieldKey =
  | 'NUMERO_EXPEDIENTE'
  | 'NOMBRE_CLIENTE'
  | 'TIPO_CLIENTE'
  | 'SUBTITULO'
  | 'RESPUESTA';

export type RecordStatus =
  | 'VALIDO'
  | 'APROBADO'
  | 'PENDIENTE_VALIDACION'
  | 'GENERADO'
  | 'ERROR';

export interface TemplateFieldDetection {
  field: CanonicalField;
  marker: string;
  found: boolean;
  occurrences: number;
  mappedSourceText?: string;
}

export interface TemplateInfo {
  type: ClientType;
  fileName: string;
  fileSize: number;
  uploadedAt: string;
  markers: TemplateFieldDetection[];
  allMarkersReady: boolean;
  textMapping: Partial<Record<CanonicalField, string>>;
  extractedParagraphs: string[];
  xmlPartsScanned: number;
}

export interface ColumnMapping {
  NUMERO_EXPEDIENTE: string;
  NOMBRE_CLIENTE: string;
  TIPO_CLIENTE: string;
  SUBTITULO: string;
  RESPUESTA: string;
}

export interface ExcelWorkbookInfo {
  fileName: string;
  fileSize: number;
  uploadedAt: string;
  sheetNames: string[];
  activeSheet: string;
  headers: string[];
  totalRows: number;
  columnMapping: ColumnMapping;
  previewRows: Record<string, string>[];
}

export interface LetterRecord {
  id: string;
  rowIndex: number;
  expediente: string;
  cliente: string;
  tipoRaw: string;
  tipo: ClientType | null;
  subtitulo: string;
  respuesta: string;
  status: RecordStatus;
  approved: boolean;
  isDuplicate: boolean;
  validationErrors: string[];
  validationWarnings: string[];
  pdfFileName?: string;
  generatedAt?: string;
  pdfSize?: number;
  generationError?: string;
  errorCode?: string;
}

export type ConverterMode =
  | 'libreoffice_local'
  | 'microsoft_graph'
  | 'remote_http'
  | 'unavailable';

export interface ConverterStatus {
  available: boolean;
  mode: ConverterMode;
  engineLabel: string;
  version?: string;
  binaryPath?: string;
  graphConfigured: boolean;
  graphMissingEnvVars: string[];
  graphFolder?: string;
  graphVerified?: boolean;
  graphDriveName?: string;
  graphVerificationError?: string;
  remoteUrlConfigured: boolean;
  message: string;
}

export interface BatchJobProgress {
  jobId: string;
  status: 'idle' | 'running' | 'completed' | 'failed';
  total: number;
  processed: number;
  succeeded: number;
  failed: number;
  currentExpediente?: string;
  startedAt: string;
  finishedAt?: string;
  batchSize: number;
  errors: Array<{ recordId: string; expediente: string; error: string; code?: string }>;
}

export interface ProcessHistoryEntry {
  id: string;
  timestamp: string;
  excelFileName: string;
  premiumTemplateName: string | null;
  preferenteTemplateName: string | null;
  totalRecords: number;
  totalPremium: number;
  totalPreferente: number;
  generatedCount: number;
  pendingCount: number;
  errorCount: number;
  successRate: number;
  durationMs: number;
}

export interface TestCaseResult {
  id: string;
  name: string;
  description: string;
  passed: boolean;
  details: string;
  durationMs: number;
  previewToken?: string;
  pdfFileName?: string;
  pdfSize?: number;
}

export interface TestSuiteReport {
  executedAt: string;
  converterAvailable: boolean;
  converterMode: ConverterMode;
  converterEngineLabel: string;
  converterVersion?: string;
  passedCount: number;
  totalCount: number;
  results: TestCaseResult[];
}

export type NavSection =
  | 'dashboard'
  | 'plantillas'
  | 'excel'
  | 'validar'
  | 'generar'
  | 'resultados'
  | 'historial'
  | 'configuracion';
