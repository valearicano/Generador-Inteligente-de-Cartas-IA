import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import dotenv from 'dotenv';
import express, { type NextFunction, type Request, type Response } from 'express';
import JSZip from 'jszip';
import multer from 'multer';
import type {
  BatchJobProgress,
  CanonicalField,
  ClientType,
  ColumnMapping,
  LetterRecord,
  TemplateInfo,
} from './src/shared/types.ts';
import {
  canRecordBeGenerated,
  normalizeClientType,
  sanitizeExpedienteFilename,
  validateRecords,
} from './src/shared/validation.ts';
import {
  analyzeDocxTemplate,
  renderPersonalizedDocx,
  validateDocxBuffer,
} from './server/docxEngine.ts';
import {
  buildRecordsFromMapping,
  buildWorkbookInfo,
  generateProcessingReportExcel,
  parseExcelBuffer,
  type ParsedExcelSheet,
} from './server/excelEngine.ts';
import {
  convertDocxToPdf,
  getConverterStatus,
  PdfConversionError,
  validateRemoteConverterUrl,
} from './server/pdfConverter.ts';
import { buildInstitutionalSampleDocx, buildSampleExcelBuffer } from './server/sampleFixtures.ts';
import { runMandatoryTestSuite, type StoredTestArtifact } from './server/testSuite.ts';

dotenv.config();

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const PORT = Number(process.env.PORT ?? 3000);
const SESSION_TTL_MS = 2 * 60 * 60 * 1000; // 2 hours ephemeral retention max
const UUID_REGEX = /^[0-9a-f]{8}-[0-9a-f]{4}-[1-5][0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/i;

interface StoredTemplate {
  buffer: Buffer;
  fileName: string;
  textMapping: Partial<Record<CanonicalField, string>>;
  info: TemplateInfo;
}

interface StoredExcel {
  buffer: Buffer;
  fileName: string;
  fileSize: number;
  activeSheet: string;
  parsed: ParsedExcelSheet;
  columnMapping: ColumnMapping;
}

interface StoredGeneratedLetter {
  recordId: string;
  expediente: string;
  pdfFileName: string;
  pdfBuffer: Buffer;
  generatedAt: string;
}

interface BatchJobState {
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
}

interface SessionStore {
  id: string;
  lastTouched: number;
  templates: Partial<Record<ClientType, StoredTemplate>>;
  excel: StoredExcel | null;
  generatedLetters: Map<string, StoredGeneratedLetter>;
  jobs: Map<string, BatchJobState>;
  testArtifacts: Map<string, StoredTestArtifact>;
  remoteConverterUrl: string;
}

const sessions = new Map<string, SessionStore>();

function getOrCreateSession(sessionId: string): SessionStore {
  let store = sessions.get(sessionId);
  if (!store) {
    store = {
      id: sessionId,
      lastTouched: Date.now(),
      templates: {},
      excel: null,
      generatedLetters: new Map(),
      jobs: new Map(),
      testArtifacts: new Map(),
      remoteConverterUrl: '',
    };
    sessions.set(sessionId, store);
  } else {
    store.lastTouched = Date.now();
  }
  return store;
}

// Periodically purge expired ephemeral sessions so no client data lingers in RAM
const cleanupInterval = setInterval(() => {
  const now = Date.now();
  for (const [id, store] of sessions.entries()) {
    if (now - store.lastTouched > SESSION_TTL_MS) {
      store.generatedLetters.clear();
      store.testArtifacts.clear();
      store.templates = {};
      store.excel = null;
      sessions.delete(id);
    }
  }
}, 10 * 60 * 1000);
cleanupInterval.unref();

const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: 25 * 1024 * 1024, // 25 MB max per upload
    files: 1,
  },
});

function extractSessionId(req: Request): string | null {
  const headerId = req.header('x-session-id');
  const queryId = typeof req.query.sessionId === 'string' ? req.query.sessionId : undefined;
  const candidate = (headerId ?? queryId ?? '').trim();
  if (!candidate || !UUID_REGEX.test(candidate)) {
    return null;
  }
  return candidate;
}

function requireSession(req: Request, res: Response, next: NextFunction): void {
  const sessionId = extractSessionId(req);
  if (!sessionId) {
    res.status(400).json({ error: 'Identificador de sesión inválido o ausente.' });
    return;
  }
  (req as Request & { sessionStore: SessionStore }).sessionStore = getOrCreateSession(sessionId);
  next();
}

function getTemplateAvailability(store: SessionStore) {
  return {
    premiumLoaded: Boolean(store.templates.PREMIUM),
    premiumReady: Boolean(store.templates.PREMIUM?.info.allMarkersReady),
    preferenteLoaded: Boolean(store.templates.PREFERENTE),
    preferenteReady: Boolean(store.templates.PREFERENTE?.info.allMarkersReady),
  };
}

function getSessionStore(req: Request): SessionStore {
  return (req as Request & { sessionStore: SessionStore }).sessionStore;
}

async function createServer() {
  const app = express();
  app.disable('x-powered-by');
  app.use(express.json({ limit: '25mb' }));

  // Health & Converter status
  app.get('/api/health', (_req, res) => {
    res.json({ ok: true });
  });

  app.get('/api/converter/status', async (req, res) => {
    const sessionId = extractSessionId(req);
    const store = sessionId ? getOrCreateSession(sessionId) : null;
    const verifyGraph = req.query.verify === '1' || req.query.verify === 'true';
    try {
      const status = await getConverterStatus(store?.remoteConverterUrl || undefined, {
        verifyGraph,
      });
      res.json(status);
    } catch (err) {
      res.status(500).json({
        error:
          err instanceof Error
            ? err.message
            : 'No se pudo consultar el estado del motor de conversión.',
      });
    }
  });

  app.post('/api/converter/config', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    const remoteUrl = typeof req.body?.remoteConverterUrl === 'string' ? req.body.remoteConverterUrl.trim() : '';
    const check = validateRemoteConverterUrl(remoteUrl);
    if (!check.valid) {
      res.status(400).json({ error: check.error });
      return;
    }
    store.remoteConverterUrl = remoteUrl;
    const status = await getConverterStatus(store.remoteConverterUrl || undefined);
    res.json(status);
  });

  // Upload DOCX template (PREMIUM or PREFERENTE)
  app.post(
    '/api/templates/:type',
    requireSession,
    upload.single('file'),
    (req, res) => {
      const rawType = String(req.params.type ?? '').toUpperCase();
      if (rawType !== 'PREMIUM' && rawType !== 'PREFERENTE') {
        res.status(400).json({ error: 'Tipo de plantilla inválido. Use PREMIUM o PREFERENTE.' });
        return;
      }
      const type = rawType as ClientType;

      if (!req.file) {
        res.status(400).json({ error: 'No se recibió ningún archivo .docx.' });
        return;
      }

      const fileName = req.file.originalname || `PLANTILLA_${type}.docx`;
      if (!fileName.toLowerCase().endsWith('.docx')) {
        res.status(400).json({ error: 'Solo se admiten archivos Word en formato .docx.' });
        return;
      }

      const validation = validateDocxBuffer(req.file.buffer);
      if (!validation.valid) {
        res.status(400).json({ error: validation.error });
        return;
      }

      const store = getSessionStore(req);
      const info = analyzeDocxTemplate(req.file.buffer, type, fileName, {});
      store.templates[type] = {
        buffer: req.file.buffer,
        fileName,
        textMapping: {},
        info,
      };

      res.json({ template: info });
    }
  );

  // Configure custom text-to-marker mapping for templates without {{...}} tags
  app.put('/api/templates/:type/mapping', requireSession, (req, res) => {
    const rawType = String(req.params.type ?? '').toUpperCase();
    if (rawType !== 'PREMIUM' && rawType !== 'PREFERENTE') {
      res.status(400).json({ error: 'Tipo de plantilla inválido.' });
      return;
    }
    const type = rawType as ClientType;
    const store = getSessionStore(req);
    const existing = store.templates[type];
    if (!existing) {
      res.status(404).json({ error: `No hay una plantilla ${type} cargada.` });
      return;
    }

    const incoming = req.body?.textMapping;
    if (!incoming || typeof incoming !== 'object') {
      res.status(400).json({ error: 'Configuración de marcadores inválida.' });
      return;
    }

    const allowedFields: CanonicalField[] = [
      'NUMERO_EXPEDIENTE',
      'NOMBRE_CLIENTE',
      'SUBTITULO',
      'RESPUESTA',
    ];
    const cleanMapping: Partial<Record<CanonicalField, string>> = {};
    for (const f of allowedFields) {
      if (typeof incoming[f] === 'string' && incoming[f].trim().length > 0) {
        cleanMapping[f] = incoming[f].trim();
      }
    }

    const updatedInfo = analyzeDocxTemplate(
      existing.buffer,
      type,
      existing.fileName,
      cleanMapping
    );
    existing.textMapping = cleanMapping;
    existing.info = updatedInfo;

    res.json({ template: updatedInfo });
  });

  // Delete template
  app.delete('/api/templates/:type', requireSession, (req, res) => {
    const rawType = String(req.params.type ?? '').toUpperCase();
    if (rawType !== 'PREMIUM' && rawType !== 'PREFERENTE') {
      res.status(400).json({ error: 'Tipo de plantilla inválido.' });
      return;
    }
    const store = getSessionStore(req);
    delete store.templates[rawType as ClientType];
    res.json({ ok: true });
  });

  // Upload Excel workbook (.xlsx or .xls)
  app.post(
    '/api/excel/upload',
    requireSession,
    upload.single('file'),
    async (req, res) => {
      if (!req.file) {
        res.status(400).json({ error: 'No se recibió ningún archivo Excel.' });
        return;
      }

      const fileName = req.file.originalname || 'base_clientes.xlsx';
      const lower = fileName.toLowerCase();
      if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
        res.status(400).json({ error: 'Solo se admiten archivos Excel en formato .xlsx o .xls.' });
        return;
      }

      try {
        const parsed = await parseExcelBuffer(req.file.buffer, fileName);
        const store = getSessionStore(req);
        store.excel = {
          buffer: req.file.buffer,
          fileName,
          fileSize: req.file.size,
          activeSheet: parsed.activeSheet,
          parsed,
          columnMapping: parsed.suggestedMapping,
        };
        // Clear previous generated letters when a new Excel base is loaded
        store.generatedLetters.clear();

        const rawRecords = buildRecordsFromMapping(parsed.rawRows, parsed.suggestedMapping);
        const validated = validateRecords(rawRecords, getTemplateAvailability(store));
        const workbookInfo = buildWorkbookInfo(
          fileName,
          req.file.size,
          parsed,
          parsed.suggestedMapping
        );

        res.json({
          workbook: workbookInfo,
          records: validated,
        });
      } catch (err) {
        res.status(400).json({
          error:
            err instanceof Error
              ? err.message
              : 'No se pudo procesar el archivo Excel. Verifique que no esté dañado ni protegido con contraseña.',
        });
      }
    }
  );

  // Switch active Excel sheet or update manual column mapping
  app.post('/api/excel/configure', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    if (!store.excel) {
      res.status(404).json({ error: 'No hay una base de datos Excel cargada.' });
      return;
    }

    try {
      const requestedSheet =
        typeof req.body?.sheetName === 'string' ? req.body.sheetName : store.excel.activeSheet;

      let parsed = store.excel.parsed;
      let mapping = store.excel.columnMapping;

      if (requestedSheet !== store.excel.activeSheet) {
        parsed = await parseExcelBuffer(store.excel.buffer, store.excel.fileName, requestedSheet);
        store.excel.activeSheet = parsed.activeSheet;
        store.excel.parsed = parsed;
        mapping = parsed.suggestedMapping;
      }

      if (req.body?.columnMapping && typeof req.body.columnMapping === 'object') {
        const m = req.body.columnMapping;
        mapping = {
          NUMERO_EXPEDIENTE: typeof m.NUMERO_EXPEDIENTE === 'string' ? m.NUMERO_EXPEDIENTE : '',
          NOMBRE_CLIENTE: typeof m.NOMBRE_CLIENTE === 'string' ? m.NOMBRE_CLIENTE : '',
          TIPO_CLIENTE: typeof m.TIPO_CLIENTE === 'string' ? m.TIPO_CLIENTE : '',
          SUBTITULO: typeof m.SUBTITULO === 'string' ? m.SUBTITULO : '',
          RESPUESTA: typeof m.RESPUESTA === 'string' ? m.RESPUESTA : '',
        };
      }

      store.excel.columnMapping = mapping;
      store.generatedLetters.clear();

      const rawRecords = buildRecordsFromMapping(parsed.rawRows, mapping);
      const validated = validateRecords(rawRecords, getTemplateAvailability(store));
      const workbookInfo = buildWorkbookInfo(
        store.excel.fileName,
        store.excel.fileSize,
        parsed,
        mapping
      );

      res.json({
        workbook: workbookInfo,
        records: validated,
      });
    } catch (err) {
      res.status(400).json({
        error: err instanceof Error ? err.message : 'No se pudo actualizar la configuración de Excel.',
      });
    }
  });

  // Live pre-generation letter preview (renders real DOCX -> real PDF or DOCX)
  app.post('/api/preview', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    const body = req.body ?? {};
    const tipo = normalizeClientType(String(body.tipoRaw ?? body.tipo ?? ''));
    if (!tipo) {
      res.status(400).json({ error: 'Tipo de cliente inválido o vacío. Solo PREMIUM o PREFERENTE.' });
      return;
    }

    const template = store.templates[tipo];
    if (!template) {
      res.status(400).json({ error: `La plantilla ${tipo} no ha sido cargada todavía.` });
      return;
    }

    if (!template.info.allMarkersReady) {
      res.status(400).json({
        error: `La plantilla ${tipo} tiene marcadores pendientes por configurar en el módulo Cargar plantillas.`,
      });
      return;
    }

    const format = req.query.format === 'docx' ? 'docx' : 'pdf';

    try {
      const docxBuffer = renderPersonalizedDocx(
        template.buffer,
        {
          NUMERO_EXPEDIENTE: String(body.expediente ?? ''),
          NOMBRE_CLIENTE: String(body.cliente ?? ''),
          SUBTITULO: String(body.subtitulo ?? ''),
          RESPUESTA: String(body.respuesta ?? ''),
        },
        template.textMapping
      );

      if (format === 'docx') {
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        );
        res.setHeader('Cache-Control', 'no-store');
        res.send(docxBuffer);
        return;
      }

      const pdfBuffer = await convertDocxToPdf(docxBuffer, {
        remoteConverterUrl: store.remoteConverterUrl || undefined,
      });

      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', 'inline; filename="vista_previa.pdf"');
      res.setHeader('Cache-Control', 'no-store');
      res.send(pdfBuffer);
    } catch (err) {
      if (err instanceof PdfConversionError) {
        res.status(503).json({ error: err.message, code: err.code });
        return;
      }
      res.status(500).json({
        error: 'Error al generar la vista previa del documento.',
      });
    }
  });

  // Start batch generation job (processes approved & validated records in controlled batches)
  app.post('/api/batch/start', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    const incomingRecords: LetterRecord[] = Array.isArray(req.body?.records) ? req.body.records : [];
    const requestedBatchSize = Number(req.body?.batchSize ?? 25);
    const batchSize = Math.max(1, Math.min(200, Number.isFinite(requestedBatchSize) ? requestedBatchSize : 25));

    if (incomingRecords.length === 0) {
      res.status(400).json({ error: 'No se recibieron registros para procesar.' });
      return;
    }

    // Re-validate deterministically on the server before generating anything
    const availability = getTemplateAvailability(store);
    const revalidated = validateRecords(incomingRecords, availability);

    // Filter strictly to records that are approved, valid, non-duplicate, and have their template ready
    const eligible = revalidated.filter((r) => canRecordBeGenerated(r, availability).ok);
    if (eligible.length === 0) {
      res.status(400).json({
        error:
          'No hay registros aprobados y listos para generar. Verifique validación, duplicados y plantillas cargadas.',
      });
      return;
    }

    // Verify converter availability before launching batch
    const converterStatus = await getConverterStatus(store.remoteConverterUrl || undefined);
    if (!converterStatus.available) {
      res.status(503).json({
        code: 'CONVERTER_UNAVAILABLE',
        error: converterStatus.message,
      });
      return;
    }

    const jobId = crypto.randomUUID();
    const jobState: BatchJobState = {
      progress: {
        jobId,
        status: 'running',
        total: eligible.length,
        processed: 0,
        succeeded: 0,
        failed: 0,
        startedAt: new Date().toISOString(),
        batchSize,
        errors: [],
      },
      outcomes: {},
    };
    store.jobs.set(jobId, jobState);

    // Track filenames in this run to prevent any accidental filename collision
    const seenFilenames = new Set<string>();

    // Execute asynchronously in batches with controlled concurrency
    // (4 workers for Microsoft Graph matching its internal queue, 2 for local LibreOffice)
    void (async () => {
      const CONCURRENCY = converterStatus.mode === 'microsoft_graph' ? 4 : 2;
      try {
        for (let offset = 0; offset < eligible.length; offset += batchSize) {
          const chunk = eligible.slice(offset, offset + batchSize);

          let chunkCursor = 0;
          const worker = async () => {
            while (chunkCursor < chunk.length) {
              const rec = chunk[chunkCursor++];
              jobState.progress.currentExpediente = rec.expediente;

              const safeBase = sanitizeExpedienteFilename(rec.expediente);
              const pdfFileName = `${safeBase}.pdf`;

              if (seenFilenames.has(pdfFileName.toLowerCase())) {
                const msg = `Colisión de nombre de archivo (${pdfFileName}) detectada; bloqueado para evitar sobrescritura.`;
                jobState.outcomes[rec.id] = {
                  status: 'ERROR',
                  generationError: msg,
                  errorCode: 'DUPLICATE_FILENAME',
                };
                jobState.progress.failed++;
                jobState.progress.processed++;
                jobState.progress.errors.push({
                  recordId: rec.id,
                  expediente: rec.expediente,
                  error: msg,
                  code: 'DUPLICATE_FILENAME',
                });
                continue;
              }
              seenFilenames.add(pdfFileName.toLowerCase());

              const tipo = rec.tipo;
              const tpl = tipo ? store.templates[tipo] : undefined;
              if (!tipo || !tpl || !tpl.info.allMarkersReady) {
                const msg = `Plantilla ${tipo ?? 'requerida'} no disponible o sin marcadores configurados.`;
                jobState.outcomes[rec.id] = {
                  status: 'ERROR',
                  generationError: msg,
                  errorCode: 'TEMPLATE_MISSING',
                };
                jobState.progress.failed++;
                jobState.progress.processed++;
                jobState.progress.errors.push({
                  recordId: rec.id,
                  expediente: rec.expediente,
                  error: msg,
                  code: 'TEMPLATE_MISSING',
                });
                continue;
              }

              try {
                const docxBuffer = renderPersonalizedDocx(
                  tpl.buffer,
                  {
                    NUMERO_EXPEDIENTE: rec.expediente.trim(),
                    NOMBRE_CLIENTE: rec.cliente.trim(),
                    SUBTITULO: rec.subtitulo.trim(),
                    RESPUESTA: rec.respuesta, // Literal, untouched
                  },
                  tpl.textMapping
                );

                const pdfBuffer = await convertDocxToPdf(docxBuffer, {
                  remoteConverterUrl: store.remoteConverterUrl || undefined,
                });

                const generatedAt = new Date().toISOString();
                store.generatedLetters.set(rec.id, {
                  recordId: rec.id,
                  expediente: rec.expediente.trim(),
                  pdfFileName,
                  pdfBuffer,
                  generatedAt,
                });

                jobState.outcomes[rec.id] = {
                  status: 'GENERADO',
                  pdfFileName,
                  generatedAt,
                  pdfSize: pdfBuffer.length,
                };
                jobState.progress.succeeded++;
              } catch (err) {
                const isConvErr = err instanceof PdfConversionError;
                const msg =
                  err instanceof Error
                    ? err.message
                    : 'Error al generar o convertir el documento a PDF.';
                const code = isConvErr ? err.code : 'GENERATION_ERROR';
                jobState.outcomes[rec.id] = {
                  status: 'ERROR',
                  generationError: msg,
                  errorCode: code,
                };
                jobState.progress.failed++;
                jobState.progress.errors.push({
                  recordId: rec.id,
                  expediente: rec.expediente,
                  error: msg,
                  code,
                });
              } finally {
                jobState.progress.processed++;
              }
            }
          };

          await Promise.all(
            Array.from({ length: Math.min(CONCURRENCY, chunk.length) }, () => worker())
          );
        }

        jobState.progress.status = 'completed';
        jobState.progress.currentExpediente = undefined;
        jobState.progress.finishedAt = new Date().toISOString();
      } catch {
        jobState.progress.status = 'failed';
        jobState.progress.finishedAt = new Date().toISOString();
      }
    })();

    res.json({ jobId, progress: jobState.progress });
  });

  // Poll batch job status
  app.get('/api/batch/:jobId/status', requireSession, (req, res) => {
    const store = getSessionStore(req);
    const jobId = String(req.params.jobId ?? '');
    const job = store.jobs.get(jobId);
    if (!job) {
      res.status(404).json({ error: 'Proceso de generación no encontrado.' });
      return;
    }
    res.json({
      progress: job.progress,
      outcomes: job.outcomes,
    });
  });

  // View or download an individual generated PDF (<expediente>.pdf)
  app.get('/api/letters/:recordId/pdf', requireSession, (req, res) => {
    const store = getSessionStore(req);
    const recordId = String(req.params.recordId ?? '');
    const letter = store.generatedLetters.get(recordId);
    if (!letter) {
      res.status(404).json({ error: 'PDF no encontrado en la sesión actual.' });
      return;
    }

    const download = req.query.download === '1';
    const disposition = download ? 'attachment' : 'inline';
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `${disposition}; filename="${letter.pdfFileName}"`);
    res.setHeader('Cache-Control', 'no-store');
    res.send(letter.pdfBuffer);
  });

  // Download ALL generated PDFs packaged in CARTAS_GENERADAS.zip using JSZip
  app.get('/api/letters/zip', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    if (store.generatedLetters.size === 0) {
      res.status(404).json({ error: 'No hay cartas PDF generadas para empaquetar.' });
      return;
    }

    try {
      const zip = new JSZip();
      for (const letter of store.generatedLetters.values()) {
        zip.file(letter.pdfFileName, letter.pdfBuffer);
      }

      const zipBuffer = await zip.generateAsync({
        type: 'nodebuffer',
        compression: 'DEFLATE',
        compressionOptions: { level: 6 },
      });

      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', 'attachment; filename="CARTAS_GENERADAS.zip"');
      res.setHeader('Cache-Control', 'no-store');
      res.send(zipBuffer);
    } catch {
      res.status(500).json({ error: 'No se pudo generar el archivo ZIP de cartas.' });
    }
  });

  // Generate Excel processing report
  app.post('/api/reports/excel', requireSession, async (req, res) => {
    const records: LetterRecord[] = Array.isArray(req.body?.records) ? req.body.records : [];
    if (records.length === 0) {
      res.status(400).json({ error: 'No hay registros para exportar al reporte Excel.' });
      return;
    }

    try {
      const buffer = await generateProcessingReportExcel(records);
      res.setHeader(
        'Content-Type',
        'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      );
      res.setHeader('Content-Disposition', 'attachment; filename="REPORTE_PROCESAMIENTO.xlsx"');
      res.setHeader('Cache-Control', 'no-store');
      res.send(buffer);
    } catch {
      res.status(500).json({ error: 'No se pudo generar el reporte Excel.' });
    }
  });

  // Optional reference sample downloads (never auto-loaded into user workspace)
  app.get('/api/samples/:kind', async (req, res) => {
    const kind = String(req.params.kind ?? '');
    try {
      if (kind === 'premium-docx') {
        const buf = buildInstitutionalSampleDocx('PREMIUM');
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        );
        res.setHeader(
          'Content-Disposition',
          'attachment; filename="PLANTILLA_PREMIUM_REFERENCIA.docx"'
        );
        res.send(buf);
        return;
      }
      if (kind === 'preferente-docx') {
        const buf = buildInstitutionalSampleDocx('PREFERENTE');
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
        );
        res.setHeader(
          'Content-Disposition',
          'attachment; filename="PLANTILLA_PREFERENTE_REFERENCIA.docx"'
        );
        res.send(buf);
        return;
      }
      if (kind === 'excel') {
        const buf = await buildSampleExcelBuffer();
        res.setHeader(
          'Content-Type',
          'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        );
        res.setHeader(
          'Content-Disposition',
          'attachment; filename="BASE_CLIENTES_REFERENCIA.xlsx"'
        );
        res.send(buf);
        return;
      }
      res.status(404).json({ error: 'Archivo de referencia no encontrado.' });
    } catch {
      res.status(500).json({ error: 'Error al construir archivo de referencia.' });
    }
  });

  // Run the 8 mandatory automated verification tests
  app.post('/api/tests/run', requireSession, async (req, res) => {
    const store = getSessionStore(req);
    try {
      const { report, artifacts } = await runMandatoryTestSuite(
        store.remoteConverterUrl || undefined
      );
      store.testArtifacts.clear();
      for (const art of artifacts) {
        store.testArtifacts.set(art.token, art);
      }
      res.json(report);
    } catch {
      res.status(500).json({ error: 'Error al ejecutar la suite de pruebas.' });
    }
  });

  // View PDF generated during automated test suite
  app.get('/api/tests/artifact/:token', requireSession, (req, res) => {
    const store = getSessionStore(req);
    const token = String(req.params.token ?? '');
    const art = store.testArtifacts.get(token);
    if (!art) {
      res.status(404).json({ error: 'Documento de prueba no encontrado o expirado.' });
      return;
    }
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${art.fileName}"`);
    res.setHeader('Cache-Control', 'no-store');
    res.send(art.pdfBuffer);
  });

  // Explicitly purge all client documents and templates from server memory
  app.post('/api/session/purge', requireSession, (req, res) => {
    const store = getSessionStore(req);
    store.templates = {};
    store.excel = null;
    store.generatedLetters.clear();
    store.jobs.clear();
    store.testArtifacts.clear();
    res.json({ ok: true });
  });

  // Ensure all unknown /api/* routes always return JSON { error } with HTTP 404 (never HTML)
  app.use('/api', (_req, res) => {
    res.status(404).json({ error: 'Ruta de API no encontrada.' });
  });

  // Multer & Express error handler (no sensitive stack traces exposed)
  app.use((err: unknown, _req: Request, res: Response, _next: NextFunction) => {
    if (err instanceof multer.MulterError) {
      if (err.code === 'LIMIT_FILE_SIZE') {
        res.status(413).json({ error: 'El archivo excede el tamaño máximo permitido de 25 MB.' });
        return;
      }
      res.status(400).json({ error: 'Error al procesar el archivo cargado.' });
      return;
    }
    res.status(500).json({ error: 'Error interno al procesar la solicitud.' });
  });

  // Mount Vite middleware in development or static dist in production
  if (process.env.NODE_ENV === 'production') {
    const distDir = path.resolve(__dirname, 'dist');
    app.use(express.static(distDir));
    app.get('*', (_req, res) => {
      res.sendFile(path.join(distDir, 'index.html'));
    });
  } else {
    const { createServer: createViteServer } = await import('vite');
    const vite = await createViteServer({
      server: { middlewareMode: true },
      appType: 'spa',
    });
    app.use(vite.middlewares);
  }

  app.listen(PORT, '0.0.0.0', () => {
    const mode = process.env.NODE_ENV === 'production' ? 'production' : 'development';
    // Never log PII or secrets
    console.log(`Generador Inteligente de Cartas server listening on port ${PORT} (${mode})`);
  });
}

// Ensure dist check doesn't throw if unused
void fs;

createServer().catch(() => {
  process.exit(1);
});
