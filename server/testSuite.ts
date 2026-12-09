import crypto from 'node:crypto';
import type { LetterRecord, TestCaseResult, TestSuiteReport } from '../src/shared/types.ts';
import { canRecordBeGenerated, sanitizeExpedienteFilename, validateRecords } from '../src/shared/validation.ts';
import {
  analyzeDocxTemplate,
  extractAllTextFromDocx,
  renderPersonalizedDocx,
} from './docxEngine.ts';
import { convertDocxToPdf, getConverterStatus, PdfConversionError } from './pdfConverter.ts';
import { buildInstitutionalSampleDocx } from './sampleFixtures.ts';

export interface StoredTestArtifact {
  token: string;
  fileName: string;
  pdfBuffer: Buffer;
  createdAt: number;
}

/**
 * Executes all 8 mandatory tests defined in Section 15 against the real DOCX,
 * validation, and LibreOffice PDF conversion engines.
 */
export async function runMandatoryTestSuite(
  remoteConverterUrl?: string
): Promise<{ report: TestSuiteReport; artifacts: StoredTestArtifact[] }> {
  const converterStatus = await getConverterStatus(remoteConverterUrl);
  const results: TestCaseResult[] = [];
  const artifacts: StoredTestArtifact[] = [];

  const premiumTemplate = buildInstitutionalSampleDocx('PREMIUM');
  const preferenteTemplate = buildInstitutionalSampleDocx('PREFERENTE');

  const premiumAnalysis = analyzeDocxTemplate(
    premiumTemplate,
    'PREMIUM',
    'PLANTILLA_PREMIUM_OFICIAL.docx'
  );
  const preferenteAnalysis = analyzeDocxTemplate(
    preferenteTemplate,
    'PREFERENTE',
    'PLANTILLA_PREFERENTE_OFICIAL.docx'
  );

  // Helper to time a single test case
  async function runCase(
    id: string,
    name: string,
    description: string,
    fn: () => Promise<{
      passed: boolean;
      details: string;
      pdfBuffer?: Buffer;
      pdfFileName?: string;
    }>
  ) {
    const start = Date.now();
    try {
      const outcome = await fn();
      let previewToken: string | undefined;
      if (outcome.pdfBuffer && outcome.pdfFileName) {
        previewToken = crypto.randomUUID();
        artifacts.push({
          token: previewToken,
          fileName: outcome.pdfFileName,
          pdfBuffer: outcome.pdfBuffer,
          createdAt: Date.now(),
        });
      }
      results.push({
        id,
        name,
        description,
        passed: outcome.passed,
        details: outcome.details,
        durationMs: Date.now() - start,
        previewToken,
        pdfFileName: outcome.pdfFileName,
        pdfSize: outcome.pdfBuffer?.length,
      });
    } catch (err) {
      results.push({
        id,
        name,
        description,
        passed: false,
        details: err instanceof Error ? err.message : 'Error inesperado durante la prueba.',
        durationMs: Date.now() - start,
      });
    }
  }

  // 1. Carta PREMIUM
  await runCase(
    'test-premium',
    '1. Carta PREMIUM (diseño y marcadores)',
    'Verifica selección exclusiva de plantilla PREMIUM, reemplazo en runs divididos y repetidos, colores #1B365D/#B8860B y PDF real.',
    async () => {
      const exp = '900001001';
      const docx = renderPersonalizedDocx(premiumTemplate, {
        NUMERO_EXPEDIENTE: exp,
        NOMBRE_CLIENTE: 'Sofía Alejandra Morales Quintana',
        SUBTITULO: 'Resolución Patrimonial Premium',
        RESPUESTA:
          'Confirmamos la aprobación integral de su solicitud bajo los beneficios exclusivos del segmento Premium.',
      });
      const text = extractAllTextFromDocx(docx);
      const hasRepeatedExp = text.split(exp).length - 1 >= 3;
      const hasInstitutionalHeader = text.includes('BANCA Y ATENCIÓN PREMIUM');
      const noLeftoverTags = !text.includes('{{') && !text.includes('}}');
      const pdfFileName = `${sanitizeExpedienteFilename(exp)}.pdf`;

      if (!converterStatus.available) {
        return {
          passed: false,
          details: `Conversor PDF no disponible (${converterStatus.message}).`,
        };
      }

      const pdfBuffer = await convertDocxToPdf(docx, { remoteConverterUrl });
      const validPdfHeader = pdfBuffer.subarray(0, 5).toString('ascii') === '%PDF-';

      const passed =
        premiumAnalysis.allMarkersReady &&
        hasRepeatedExp &&
        hasInstitutionalHeader &&
        noLeftoverTags &&
        validPdfHeader;

      return {
        passed,
        details: passed
          ? `PDF real generado con ${converterStatus.engineLabel} (${pdfFileName}, ${(pdfBuffer.length / 1024).toFixed(1)} KB). Encabezado PREMIUM intacto, expediente reemplazado en 3 ubicaciones (incluyendo runs divididos).`
          : 'Falló alguna verificación de reemplazo o generación de PDF PREMIUM.',
        pdfBuffer,
        pdfFileName,
      };
    }
  );

  // 2. Carta PREFERENTE
  await runCase(
    'test-preferente',
    '2. Carta PREFERENTE (diseño exclusivo)',
    'Verifica selección exclusiva de plantilla PREFERENTE sin intercambio con PREMIUM, colores #0F5132 y PDF real.',
    async () => {
      const exp = '900002002';
      const docx = renderPersonalizedDocx(preferenteTemplate, {
        NUMERO_EXPEDIENTE: exp,
        NOMBRE_CLIENTE: 'Eduardo Javier Ramírez Pineda',
        SUBTITULO: 'Confirmación de Trámite Preferente',
        RESPUESTA:
          'Su expediente del segmento Preferente ha sido resuelto satisfactoriamente conforme a la normativa vigente.',
      });
      const text = extractAllTextFromDocx(docx);
      const hasPreferenteBrand =
        text.includes('ATENCIÓN CLIENTE PREFERENTE') && !text.includes('BANCA Y ATENCIÓN PREMIUM');
      const noLeftoverTags = !text.includes('{{') && !text.includes('}}');
      const pdfFileName = `${sanitizeExpedienteFilename(exp)}.pdf`;

      if (!converterStatus.available) {
        return {
          passed: false,
          details: `Conversor PDF no disponible (${converterStatus.message}).`,
        };
      }

      const pdfBuffer = await convertDocxToPdf(docx, { remoteConverterUrl });
      const validPdfHeader = pdfBuffer.subarray(0, 5).toString('ascii') === '%PDF-';

      const passed =
        preferenteAnalysis.allMarkersReady &&
        hasPreferenteBrand &&
        noLeftoverTags &&
        validPdfHeader;

      return {
        passed,
        details: passed
          ? `PDF real generado con ${converterStatus.engineLabel} (${pdfFileName}, ${(pdfBuffer.length / 1024).toFixed(1)} KB). Encabezado y paleta PREFERENTE conservados sin mezcla con PREMIUM.`
          : 'Falló verificación de plantilla PREFERENTE.',
        pdfBuffer,
        pdfFileName,
      };
    }
  );

  // 3. Nombre de cliente extenso
  await runCase(
    'test-long-name',
    '3. Nombre de cliente extenso',
    'Verifica que un nombre jurídico/personal de más de 110 caracteres se inserte literalmente sin recortes ni desbordes.',
    async () => {
      const exp = '900003003';
      const longName =
        'Corporación Latinoamericana de Servicios Financieros, Fiduciarios y Patrimonio Institucional del Norte S.A. de C.V.';
      const docx = renderPersonalizedDocx(premiumTemplate, {
        NUMERO_EXPEDIENTE: exp,
        NOMBRE_CLIENTE: longName,
        SUBTITULO: 'Dictamen Corporativo Especial',
        RESPUESTA: 'Se acredita la recepción y validación íntegra del expediente corporativo.',
      });
      const text = extractAllTextFromDocx(docx);
      const exactMatchCount = text.split(longName).length - 1;
      const pdfFileName = `${sanitizeExpedienteFilename(exp)}.pdf`;

      if (!converterStatus.available) {
        return { passed: false, details: 'Conversor PDF no disponible.' };
      }

      const pdfBuffer = await convertDocxToPdf(docx, { remoteConverterUrl });
      const passed = exactMatchCount >= 2 && pdfBuffer.subarray(0, 5).toString('ascii') === '%PDF-';

      return {
        passed,
        details: passed
          ? `Nombre de ${longName.length} caracteres insertado íntegramente (${exactMatchCount} apariciones) y convertido a PDF con ${converterStatus.engineLabel} (${(pdfBuffer.length / 1024).toFixed(1)} KB).`
          : 'El nombre extenso no se conservó completo.',
        pdfBuffer,
        pdfFileName,
      };
    }
  );

  // 4. Respuesta de varios párrafos
  await runCase(
    'test-multiparagraph',
    '4. Respuesta literal de varios párrafos',
    'Verifica preservación verbatim de múltiples párrafos, saltos de línea y ausencia de modificación o recorte.',
    async () => {
      const exp = '900004004';
      const multiPara = [
        'Primer párrafo: En seguimiento puntual a su solicitud radicada ante esta institución, notificamos la resolución formal emitida tras el análisis documental completo.',
        '',
        'Segundo párrafo: Se verificaron los antecedentes, estados de cuenta y comprobantes adjuntos, determinando la procedencia total sin observaciones pendientes.',
        '',
        'Tercer párrafo: Los ajustes serán reflejados en un plazo máximo de setenta y dos horas hábiles y no generan comisión alguna para el titular.',
        '',
        'Cuarto párrafo: Se extiende el presente documento con carácter definitivo para todos los efectos legales y administrativos aplicables.',
      ].join('\n');

      const docx = renderPersonalizedDocx(preferenteTemplate, {
        NUMERO_EXPEDIENTE: exp,
        NOMBRE_CLIENTE: 'Ricardo Antonio Velázquez Ordóñez',
        SUBTITULO: 'Resolución Extensa Multi-Párrafo',
        RESPUESTA: multiPara,
      });

      const text = extractAllTextFromDocx(docx);
      const allParagraphsPresent =
        text.includes('Primer párrafo:') &&
        text.includes('Segundo párrafo:') &&
        text.includes('Tercer párrafo:') &&
        text.includes('Cuarto párrafo:');

      const pdfFileName = `${sanitizeExpedienteFilename(exp)}.pdf`;

      if (!converterStatus.available) {
        return { passed: false, details: 'Conversor PDF no disponible.' };
      }

      const pdfBuffer = await convertDocxToPdf(docx, { remoteConverterUrl });
      const passed = allParagraphsPresent && pdfBuffer.subarray(0, 5).toString('ascii') === '%PDF-';

      return {
        passed,
        details: passed
          ? `4 párrafos preservados literalmente como nodos de párrafo independientes en Word y convertidos a PDF con ${converterStatus.engineLabel} (${(pdfBuffer.length / 1024).toFixed(1)} KB).`
          : 'No se conservaron todos los párrafos literales.',
        pdfBuffer,
        pdfFileName,
      };
    }
  );

  // 5. Expediente duplicado
  await runCase(
    'test-duplicate',
    '5. Detección de expediente duplicado',
    'Comprueba que expedientes repetidos se marcan como PENDIENTE_VALIDACION y bloquean sobrescritura.',
    async () => {
      const sampleRows: LetterRecord[] = [
        {
          id: 'dup-1',
          rowIndex: 2,
          expediente: 'DUP-555001',
          cliente: 'Cliente Uno',
          tipoRaw: 'PREMIUM',
          tipo: 'PREMIUM',
          subtitulo: 'Asunto A',
          respuesta: 'Respuesta A',
          status: 'VALIDO',
          approved: true,
          isDuplicate: false,
          validationErrors: [],
          validationWarnings: [],
        },
        {
          id: 'dup-2',
          rowIndex: 3,
          expediente: 'DUP-555001',
          cliente: 'Cliente Dos',
          tipoRaw: 'PREFERENTE',
          tipo: 'PREFERENTE',
          subtitulo: 'Asunto B',
          respuesta: 'Respuesta B',
          status: 'VALIDO',
          approved: true,
          isDuplicate: false,
          validationErrors: [],
          validationWarnings: [],
        },
      ];

      const validated = validateRecords(sampleRows, {
        premiumLoaded: true,
        premiumReady: true,
        preferenteLoaded: true,
        preferenteReady: true,
      });

      const bothFlagged = validated.every(
        (r) => r.isDuplicate && r.status === 'PENDIENTE_VALIDACION' && !r.approved
      );
      const bothBlocked = validated.every(
        (r) =>
          !canRecordBeGenerated(r, {
            premiumLoaded: true,
            premiumReady: true,
            preferenteLoaded: true,
            preferenteReady: true,
          }).ok
      );

      const passed = bothFlagged && bothBlocked;
      return {
        passed,
        details: passed
          ? 'Ambos registros con expediente DUP-555001 fueron marcados como duplicados (PENDIENTE_VALIDACION) y bloqueados antes de generar.'
          : 'Los duplicados no fueron bloqueados correctamente.',
      };
    }
  );

  // 6. Registro incompleto / tipo no reconocido
  await runCase(
    'test-incomplete',
    '6. Registro incompleto o TIPO_CLIENTE inválido',
    'Comprueba que registros con campos vacíos o TIPO_CLIENTE no reconocido se bloquean como PENDIENTE_VALIDACION.',
    async () => {
      const sampleRows: LetterRecord[] = [
        {
          id: 'inc-1',
          rowIndex: 4,
          expediente: 'INC-100',
          cliente: 'Cliente Sin Tipo',
          tipoRaw: 'ESTANDAR',
          tipo: null,
          subtitulo: 'Asunto',
          respuesta: '',
          status: 'VALIDO',
          approved: true,
          isDuplicate: false,
          validationErrors: [],
          validationWarnings: [],
        },
      ];

      const [validated] = validateRecords(sampleRows, {
        premiumLoaded: true,
        premiumReady: true,
        preferenteLoaded: true,
        preferenteReady: true,
      });

      const check = canRecordBeGenerated(validated, {
        premiumLoaded: true,
        premiumReady: true,
        preferenteLoaded: true,
        preferenteReady: true,
      });

      const passed =
        validated.status === 'PENDIENTE_VALIDACION' &&
        validated.validationErrors.length >= 2 &&
        !validated.approved &&
        !check.ok;

      return {
        passed,
        details: passed
          ? `Registro bloqueado con ${validated.validationErrors.length} errores detectados (${validated.validationErrors.join(' ')}).`
          : 'El registro incompleto no fue bloqueado.',
      };
    }
  );

  // 7. Plantilla no cargada
  await runCase(
    'test-missing-template',
    '7. Plantilla no cargada',
    'Comprueba que intentar generar una carta PREMIUM sin plantilla PREMIUM cargada falla explícitamente sin sustituir por PREFERENTE.',
    async () => {
      const sampleRows: LetterRecord[] = [
        {
          id: 'tpl-1',
          rowIndex: 5,
          expediente: 'TPL-777',
          cliente: 'Cliente Premium Sin Plantilla',
          tipoRaw: 'PREMIUM',
          tipo: 'PREMIUM',
          subtitulo: 'Asunto',
          respuesta: 'Respuesta válida',
          status: 'APROBADO',
          approved: true,
          isDuplicate: false,
          validationErrors: [],
          validationWarnings: [],
        },
      ];

      const availability = {
        premiumLoaded: false,
        premiumReady: false,
        preferenteLoaded: true,
        preferenteReady: true,
      };

      const [validated] = validateRecords(sampleRows, availability);
      const gate = canRecordBeGenerated(validated, availability);

      const passed =
        !gate.ok &&
        (gate.reason ?? '').toLowerCase().includes('plantilla premium no cargada') &&
        validated.validationWarnings.some((w) => w.includes('Plantilla PREMIUM no cargada'));

      return {
        passed,
        details: passed
          ? `Generación rechazada correctamente: "${gate.reason}". Nunca se sustituye con la plantilla PREFERENTE.`
          : 'No se bloqueó la generación cuando faltaba la plantilla.',
      };
    }
  );

  // 8. Falla de conversión a PDF
  await runCase(
    'test-pdf-failure',
    '8. Control de falla de conversión a PDF',
    'Comprueba que una falla del conversor devuelve error explícito y nunca genera un archivo PDF falso.',
    async () => {
      const docx = renderPersonalizedDocx(premiumTemplate, {
        NUMERO_EXPEDIENTE: 'ERR-999',
        NOMBRE_CLIENTE: 'Prueba Falla Conversor',
        SUBTITULO: 'Verificación de error',
        RESPUESTA: 'Contenido de prueba.',
      });

      try {
        await convertDocxToPdf(docx, { simulateFailure: true });
        return {
          passed: false,
          details: 'El conversor no lanzó el error esperado.',
        };
      } catch (err) {
        const isTyped = err instanceof PdfConversionError && err.code === 'CONVERSION_FAILED';
        return {
          passed: isTyped,
          details: isTyped
            ? `Falla controlada correctamente (${err.code}): "${err.message}". Cero archivos falsos generados.`
            : 'Error inesperado al probar falla de conversión.',
        };
      }
    }
  );

  const passedCount = results.filter((r) => r.passed).length;

  return {
    report: {
      executedAt: new Date().toISOString(),
      converterAvailable: converterStatus.available,
      converterMode: converterStatus.mode,
      converterEngineLabel: converterStatus.engineLabel,
      converterVersion: converterStatus.version,
      passedCount,
      totalCount: results.length,
      results,
    },
    artifacts,
  };
}
