import ExcelJS from 'exceljs';
import type { ColumnMapping, ExcelWorkbookInfo, LetterRecord } from '../src/shared/types.ts';
import { normalizeClientType } from '../src/shared/validation.ts';
import { convertLegacyXlsToXlsx } from './pdfConverter.ts';

export interface ParsedExcelSheet {
  sheetNames: string[];
  activeSheet: string;
  headers: string[];
  rawRows: Array<{ rowIndex: number; cells: Record<string, string> }>;
  suggestedMapping: ColumnMapping;
}

function normalizeHeader(h: string): string {
  return h
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[^A-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '');
}

/**
 * Extracts exact literal string value from an ExcelJS cell without altering wording or line breaks.
 */
function cellValueToExactString(value: ExcelJS.CellValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  if (value instanceof Date) {
    return value.toISOString().split('T')[0];
  }
  if (typeof value === 'object') {
    if ('richText' in value && Array.isArray(value.richText)) {
      return value.richText.map((part) => part.text ?? '').join('');
    }
    if ('result' in value) {
      return cellValueToExactString(value.result as ExcelJS.CellValue);
    }
    if ('text' in value && typeof value.text === 'string') {
      return value.text;
    }
    if ('hyperlink' in value && typeof value.text === 'string') {
      return value.text;
    }
  }
  return String(value);
}

/**
 * Auto-detects column mapping based on common Spanish & English institutional headers.
 */
export function autoDetectColumnMapping(headers: string[]): ColumnMapping {
  const normalized = headers.map((h) => ({ raw: h, norm: normalizeHeader(h) }));

  const findMatch = (exactList: string[], partialList: string[]): string => {
    for (const target of exactList) {
      const hit = normalized.find((h) => h.norm === target);
      if (hit) return hit.raw;
    }
    for (const partial of partialList) {
      const hit = normalized.find((h) => h.norm.includes(partial));
      if (hit) return hit.raw;
    }
    return '';
  };

  return {
    NUMERO_EXPEDIENTE: findMatch(
      ['NUMERO_EXPEDIENTE', 'NUMERO_DE_EXPEDIENTE', 'EXPEDIENTE', 'NO_EXPEDIENTE', 'NUM_EXPEDIENTE'],
      ['EXPEDIENTE', 'FOLIO', 'RADICADO', 'CASO']
    ),
    NOMBRE_CLIENTE: findMatch(
      ['NOMBRE_CLIENTE', 'NOMBRE_DEL_CLIENTE', 'CLIENTE', 'NOMBRE', 'TITULAR'],
      ['CLIENTE', 'NOMBRE', 'DESTINATARIO', 'RAZON_SOCIAL']
    ),
    TIPO_CLIENTE: findMatch(
      ['TIPO_CLIENTE', 'TIPO_DE_CLIENTE', 'TIPO', 'SEGMENTO', 'CATEGORIA'],
      ['TIPO', 'SEGMENTO', 'PLANTILLA', 'NIVEL', 'CATEGORIA']
    ),
    SUBTITULO: findMatch(
      ['SUBTITULO', 'SUBTITULO_CARTA', 'SUBTITULO_DE_LA_CARTA', 'ASUNTO', 'REFERENCIA'],
      ['SUBTITULO', 'ASUNTO', 'REFERENCIA', 'TITULO']
    ),
    RESPUESTA: findMatch(
      ['RESPUESTA', 'RESPUESTA_CLIENTE', 'RESPUESTA_PARA_EL_CLIENT', 'RESPUESTA_PARA_EL_CLIENTE', 'CONTENIDO'],
      ['RESPUESTA', 'MENSAJE', 'TEXTO', 'CUERPO', 'RESOLUCION', 'CONTENIDO']
    ),
  };
}

/**
 * Reads an uploaded .xlsx or .xls workbook buffer and parses the requested (or first non-empty) sheet.
 */
export async function parseExcelBuffer(
  buffer: Buffer,
  fileName: string,
  requestedSheet?: string
): Promise<ParsedExcelSheet> {
  let workingBuffer = buffer;
  const lower = fileName.toLowerCase();
  if (lower.endsWith('.xls') && !lower.endsWith('.xlsx')) {
    workingBuffer = await convertLegacyXlsToXlsx(buffer);
  }

  const workbook = new ExcelJS.Workbook();
  // ExcelJS typings expect Buffer<ArrayBufferLike> or ArrayBuffer
  await workbook.xlsx.load(workingBuffer as unknown as ArrayBuffer);

  const sheetNames = workbook.worksheets.map((ws) => ws.name);
  if (sheetNames.length === 0) {
    throw new Error('El archivo Excel no contiene hojas de cálculo.');
  }

  const targetName =
    requestedSheet && sheetNames.includes(requestedSheet) ? requestedSheet : sheetNames[0];
  const worksheet = workbook.getWorksheet(targetName);
  if (!worksheet) {
    throw new Error(`No se encontró la hoja "${targetName}" en el libro Excel.`);
  }

  // Locate header row: first row with at least 2 non-empty cells (or first non-empty row)
  let headerRowNumber = -1;
  let fallbackHeaderRow = -1;
  const maxScan = Math.min(worksheet.rowCount, 20);
  for (let r = 1; r <= maxScan; r++) {
    const row = worksheet.getRow(r);
    let nonEmpty = 0;
    row.eachCell({ includeEmpty: false }, (cell) => {
      if (cellValueToExactString(cell.value).trim().length > 0) nonEmpty++;
    });
    if (nonEmpty >= 1 && fallbackHeaderRow === -1) fallbackHeaderRow = r;
    if (nonEmpty >= 2) {
      headerRowNumber = r;
      break;
    }
  }

  if (headerRowNumber === -1) headerRowNumber = fallbackHeaderRow;
  if (headerRowNumber === -1) {
    return {
      sheetNames,
      activeSheet: targetName,
      headers: [],
      rawRows: [],
      suggestedMapping: {
        NUMERO_EXPEDIENTE: '',
        NOMBRE_CLIENTE: '',
        TIPO_CLIENTE: '',
        SUBTITULO: '',
        RESPUESTA: '',
      },
    };
  }

  const headerRow = worksheet.getRow(headerRowNumber);
  const colIndexToHeader = new Map<number, string>();
  const usedNames = new Map<string, number>();
  const headers: string[] = [];

  headerRow.eachCell({ includeEmpty: false }, (cell, colNumber) => {
    const rawName = cellValueToExactString(cell.value).trim();
    if (!rawName) return;
    const count = usedNames.get(rawName) ?? 0;
    usedNames.set(rawName, count + 1);
    const uniqueName = count === 0 ? rawName : `${rawName} (${count + 1})`;
    colIndexToHeader.set(colNumber, uniqueName);
    headers.push(uniqueName);
  });

  const rawRows: Array<{ rowIndex: number; cells: Record<string, string> }> = [];

  for (let r = headerRowNumber + 1; r <= worksheet.rowCount; r++) {
    const row = worksheet.getRow(r);
    const cells: Record<string, string> = {};
    let hasAnyValue = false;

    for (const [colNum, headerName] of colIndexToHeader.entries()) {
      const cell = row.getCell(colNum);
      const val = cellValueToExactString(cell.value);
      cells[headerName] = val;
      if (val.trim().length > 0) hasAnyValue = true;
    }

    if (hasAnyValue) {
      rawRows.push({ rowIndex: r, cells });
    }
  }

  const suggestedMapping = autoDetectColumnMapping(headers);

  return {
    sheetNames,
    activeSheet: targetName,
    headers,
    rawRows,
    suggestedMapping,
  };
}

/**
 * Maps raw Excel rows into structured LetterRecord objects using the active ColumnMapping.
 * Never invents missing values and never modifies RESPUESTA text.
 */
export function buildRecordsFromMapping(
  rawRows: Array<{ rowIndex: number; cells: Record<string, string> }>,
  mapping: ColumnMapping
): LetterRecord[] {
  return rawRows.map((row) => {
    const expediente = mapping.NUMERO_EXPEDIENTE
      ? (row.cells[mapping.NUMERO_EXPEDIENTE] ?? '').trim()
      : '';
    const cliente = mapping.NOMBRE_CLIENTE
      ? (row.cells[mapping.NOMBRE_CLIENTE] ?? '').trim()
      : '';
    const tipoRaw = mapping.TIPO_CLIENTE ? (row.cells[mapping.TIPO_CLIENTE] ?? '').trim() : '';
    const subtitulo = mapping.SUBTITULO ? (row.cells[mapping.SUBTITULO] ?? '').trim() : '';
    // Keep RESPUESTA verbatim (do NOT trim interior formatting/paragraphs; only preserve literal cell text)
    const respuesta = mapping.RESPUESTA ? row.cells[mapping.RESPUESTA] ?? '' : '';

    return {
      id: `row-${row.rowIndex}`,
      rowIndex: row.rowIndex,
      expediente,
      cliente,
      tipoRaw,
      tipo: normalizeClientType(tipoRaw),
      subtitulo,
      respuesta,
      status: 'PENDIENTE_VALIDACION',
      approved: false,
      isDuplicate: false,
      validationErrors: [],
      validationWarnings: [],
    };
  });
}

export function buildWorkbookInfo(
  fileName: string,
  fileSize: number,
  parsed: ParsedExcelSheet,
  activeMapping: ColumnMapping
): ExcelWorkbookInfo {
  return {
    fileName,
    fileSize,
    uploadedAt: new Date().toISOString(),
    sheetNames: parsed.sheetNames,
    activeSheet: parsed.activeSheet,
    headers: parsed.headers,
    totalRows: parsed.rawRows.length,
    columnMapping: activeMapping,
    previewRows: parsed.rawRows.slice(0, 12).map((r) => r.cells),
  };
}

/**
 * Generates an enterprise-formatted Excel processing report (.xlsx) using ExcelJS.
 */
export async function generateProcessingReportExcel(records: LetterRecord[]): Promise<Buffer> {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Generador Inteligente de Cartas – IA';
  wb.created = new Date();

  const sheet = wb.addWorksheet('Resultado Procesamiento', {
    views: [{ state: 'frozen', ySplit: 1 }],
  });

  sheet.columns = [
    { header: 'Fila Excel', key: 'rowIndex', width: 12 },
    { header: 'Número de Expediente', key: 'expediente', width: 22 },
    { header: 'Nombre del Cliente', key: 'cliente', width: 34 },
    { header: 'Tipo de Carta', key: 'tipo', width: 16 },
    { header: 'Subtítulo', key: 'subtitulo', width: 34 },
    { header: 'Archivo PDF', key: 'pdfFileName', width: 24 },
    { header: 'Estado', key: 'status', width: 24 },
    { header: 'Fecha de Generación', key: 'generatedAt', width: 24 },
    { header: 'Observaciones', key: 'notes', width: 48 },
  ];

  // Style header row
  const headerRow = sheet.getRow(1);
  headerRow.height = 24;
  headerRow.eachCell((cell) => {
    cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
    cell.alignment = { vertical: 'middle', horizontal: 'left' };
  });

  const statusLabels: Record<string, string> = {
    GENERADO: 'Generada correctamente',
    APROBADO: 'Aprobada (pendiente de generar)',
    VALIDO: 'Válida (sin aprobar)',
    PENDIENTE_VALIDACION: 'Pendiente de validación',
    ERROR: 'Error de generación',
  };

  for (const rec of records) {
    const notes =
      rec.generationError ||
      (rec.validationErrors.length > 0 ? rec.validationErrors.join(' | ') : '') ||
      (rec.validationWarnings.length > 0 ? rec.validationWarnings.join(' | ') : 'OK');

    const row = sheet.addRow({
      rowIndex: rec.rowIndex,
      expediente: rec.expediente || '(Vacío)',
      cliente: rec.cliente || '(Vacío)',
      tipo: rec.tipo ?? (rec.tipoRaw ? `No reconocido (${rec.tipoRaw})` : '(Vacío)'),
      subtitulo: rec.subtitulo || '(Vacío)',
      pdfFileName: rec.pdfFileName ?? '—',
      status: statusLabels[rec.status] ?? rec.status,
      generatedAt: rec.generatedAt
        ? new Date(rec.generatedAt).toLocaleString('es-ES')
        : '—',
      notes,
    });

    const statusCell = row.getCell('status');
    if (rec.status === 'GENERADO') {
      statusCell.font = { bold: true, color: { argb: 'FF15803D' } };
    } else if (rec.status === 'ERROR') {
      statusCell.font = { bold: true, color: { argb: 'FFB91C1C' } };
    } else if (rec.status === 'PENDIENTE_VALIDACION') {
      statusCell.font = { bold: true, color: { argb: 'FFB45309' } };
    }
  }

  // Summary worksheet
  const summary = wb.addWorksheet('Resumen Ejecutivo');
  const total = records.length;
  const totalPremium = records.filter((r) => r.tipo === 'PREMIUM').length;
  const totalPreferente = records.filter((r) => r.tipo === 'PREFERENTE').length;
  const generated = records.filter((r) => r.status === 'GENERADO').length;
  const pending = records.filter((r) => r.status === 'PENDIENTE_VALIDACION').length;
  const errors = records.filter((r) => r.status === 'ERROR').length;
  const rate = total > 0 ? Math.round((generated / total) * 1000) / 10 : 0;

  summary.columns = [
    { header: 'Indicador', key: 'metric', width: 34 },
    { header: 'Valor', key: 'value', width: 20 },
  ];
  summary.getRow(1).eachCell((cell) => {
    cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0F172A' } };
  });

  summary.addRows([
    { metric: 'Total de registros cargados', value: total },
    { metric: 'Total cartas PREMIUM', value: totalPremium },
    { metric: 'Total cartas PREFERENTE', value: totalPreferente },
    { metric: 'Cartas generadas correctamente', value: generated },
    { metric: 'Cartas pendientes de validación', value: pending },
    { metric: 'Cartas con errores', value: errors },
    { metric: 'Porcentaje de generación exitosa', value: `${rate}%` },
    { metric: 'Fecha del reporte', value: new Date().toLocaleString('es-ES') },
  ]);

  const out = await wb.xlsx.writeBuffer();
  return Buffer.from(out);
}
