import { execFile } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { promisify } from 'node:util';
import type { ConverterStatus } from '../src/shared/types.ts';

const execFileAsync = promisify(execFile);

export class PdfConversionError extends Error {
  code: 'CONVERTER_UNAVAILABLE' | 'CONVERSION_FAILED' | 'INVALID_CONVERTER_URL';

  constructor(
    code: 'CONVERTER_UNAVAILABLE' | 'CONVERSION_FAILED' | 'INVALID_CONVERTER_URL',
    message: string
  ) {
    super(message);
    this.name = 'PdfConversionError';
    this.code = code;
  }
}

const ALLOWED_LOCAL_BINARIES = [
  'soffice',
  'libreoffice',
  '/usr/bin/soffice',
  '/usr/bin/libreoffice',
  '/usr/local/bin/soffice',
  '/usr/local/bin/libreoffice',
];

let cachedBinaryInfo: { path: string; version: string } | null | undefined = undefined;

/**
 * Validates an optional remote converter URL against SSRF rules.
 * Blocks loopback, private networks, link-local/metadata IPs, and non-HTTP(S) schemes.
 */
export function validateRemoteConverterUrl(rawUrl: string): { valid: boolean; error?: string } {
  const trimmed = rawUrl.trim();
  if (!trimmed) return { valid: true };

  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    return { valid: false, error: 'La URL del servicio de conversión no tiene un formato válido.' };
  }

  if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') {
    return { valid: false, error: 'Solo se permiten esquemas http:// o https://.' };
  }

  const host = parsed.hostname.toLowerCase();
  if (
    host === 'localhost' ||
    host === '::1' ||
    host === '0.0.0.0' ||
    host.endsWith('.local') ||
    host.endsWith('.internal')
  ) {
    return {
      valid: false,
      error: 'Por seguridad, no se permiten direcciones locales o internas (localhost/loopback).',
    };
  }

  if (net.isIP(host)) {
    if (isPrivateOrReservedIp(host)) {
      return {
        valid: false,
        error: 'Por seguridad, no se permiten direcciones IP privadas, loopback o de metadatos.',
      };
    }
  }

  return { valid: true };
}

function isPrivateOrReservedIp(ip: string): boolean {
  if (ip === '::1' || ip.startsWith('fc') || ip.startsWith('fd') || ip.startsWith('fe80')) {
    return true;
  }
  const parts = ip.split('.').map(Number);
  if (parts.length !== 4 || parts.some((n) => Number.isNaN(n))) return false;
  const [a, b] = parts;
  if (a === 10) return true;
  if (a === 127) return true;
  if (a === 0) return true;
  if (a === 169 && b === 254) return true;
  if (a === 172 && b >= 16 && b <= 31) return true;
  if (a === 192 && b === 168) return true;
  return false;
}

async function detectLocalLibreOffice(): Promise<{ path: string; version: string } | null> {
  if (cachedBinaryInfo !== undefined) {
    return cachedBinaryInfo;
  }

  const candidates: string[] = [];
  const envBin = (process.env.LIBREOFFICE_BIN ?? '').trim();
  if (envBin && ALLOWED_LOCAL_BINARIES.includes(envBin)) {
    candidates.push(envBin);
  }
  for (const bin of ALLOWED_LOCAL_BINARIES) {
    if (!candidates.includes(bin)) candidates.push(bin);
  }

  for (const bin of candidates) {
    try {
      const { stdout } = await execFileAsync(bin, ['--version'], {
        timeout: 8000,
        windowsHide: true,
      });
      const version = stdout.trim();
      if (version.toLowerCase().includes('libreoffice')) {
        cachedBinaryInfo = { path: bin, version };
        return cachedBinaryInfo;
      }
    } catch {
      // Try next candidate
    }
  }

  cachedBinaryInfo = null;
  return null;
}

export async function getConverterStatus(remoteUrlOverride?: string): Promise<ConverterStatus> {
  const local = await detectLocalLibreOffice();
  const remoteUrl = (remoteUrlOverride ?? process.env.PDF_CONVERTER_URL ?? '').trim();
  const remoteCheck = validateRemoteConverterUrl(remoteUrl);
  const hasValidRemote = remoteUrl.length > 0 && remoteCheck.valid;

  if (local) {
    return {
      available: true,
      mode: 'libreoffice_local',
      version: local.version,
      binaryPath: local.path,
      remoteUrlConfigured: hasValidRemote,
      message: `Conversor real activo (${local.version} en modo headless).`,
    };
  }

  if (hasValidRemote) {
    return {
      available: true,
      mode: 'remote_http',
      remoteUrlConfigured: true,
      message: 'Servicio externo de conversión DOCX a PDF configurado.',
    };
  }

  return {
    available: false,
    mode: 'unavailable',
    remoteUrlConfigured: false,
    message:
      'No se detectó LibreOffice en modo headless ni un servicio externo de conversión PDF. Instale LibreOffice (soffice) en el servidor o configure un servicio compatible en Configuración. La aplicación nunca simulará PDFs.',
  };
}

/**
 * Converts a DOCX buffer to a genuine PDF buffer using LibreOffice headless (or configured remote Gotenberg service).
 * Uses an isolated temp directory and LibreOffice profile per invocation, and cleans up immediately.
 * Never fakes PDFs: verifies `%PDF-` magic bytes before returning.
 */
export async function convertDocxToPdf(
  docxBuffer: Buffer,
  options: { remoteConverterUrl?: string; simulateFailure?: boolean } = {}
): Promise<Buffer> {
  if (options.simulateFailure) {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      'Falla simulada del servicio de conversión DOCX a PDF (verificación de manejo de errores).'
    );
  }

  const local = await detectLocalLibreOffice();
  if (local) {
    return convertViaLocalLibreOffice(local.path, docxBuffer);
  }

  const remoteUrl = (options.remoteConverterUrl ?? process.env.PDF_CONVERTER_URL ?? '').trim();
  if (remoteUrl) {
    const check = validateRemoteConverterUrl(remoteUrl);
    if (!check.valid) {
      throw new PdfConversionError(
        'INVALID_CONVERTER_URL',
        check.error ?? 'URL de conversor rechazada por seguridad.'
      );
    }
    return convertViaRemoteHttp(remoteUrl, docxBuffer);
  }

  throw new PdfConversionError(
    'CONVERTER_UNAVAILABLE',
    'Servicio de conversión DOCX a PDF no disponible: falta LibreOffice (soffice) en modo headless o un servicio remoto configurado.'
  );
}

async function convertViaLocalLibreOffice(binaryPath: string, docxBuffer: Buffer): Promise<Buffer> {
  const baseTmp = os.tmpdir();
  const jobDir = path.resolve(baseTmp, `carta-pdf-${crypto.randomUUID()}`);
  if (!jobDir.startsWith(path.resolve(baseTmp) + path.sep)) {
    throw new PdfConversionError('CONVERSION_FAILED', 'Directorio temporal fuera de límites.');
  }

  const profileDir = path.join(jobDir, 'lo-profile');
  const outDir = path.join(jobDir, 'out');
  const inputFile = path.join(jobDir, 'document.docx');
  const expectedPdf = path.join(outDir, 'document.pdf');

  try {
    await fs.mkdir(profileDir, { recursive: true });
    await fs.mkdir(outDir, { recursive: true });
    await fs.writeFile(inputFile, docxBuffer);

    await execFileAsync(
      binaryPath,
      [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=file://${profileDir}`,
        '--convert-to',
        'pdf:writer_pdf_Export',
        '--outdir',
        outDir,
        inputFile,
      ],
      {
        timeout: 60000,
        maxBuffer: 10 * 1024 * 1024,
        windowsHide: true,
      }
    );

    const pdfBuffer = await fs.readFile(expectedPdf);
    // Strict PDF header check (%PDF-)
    if (
      pdfBuffer.length < 100 ||
      pdfBuffer[0] !== 0x25 ||
      pdfBuffer[1] !== 0x50 ||
      pdfBuffer[2] !== 0x44 ||
      pdfBuffer[3] !== 0x46 ||
      pdfBuffer[4] !== 0x2d
    ) {
      throw new PdfConversionError(
        'CONVERSION_FAILED',
        'El archivo devuelto por LibreOffice no posee una cabecera PDF válida.'
      );
    }

    return pdfBuffer;
  } catch (err) {
    if (err instanceof PdfConversionError) throw err;
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      'Error al ejecutar LibreOffice headless para convertir el documento Word a PDF.'
    );
  } finally {
    await fs.rm(jobDir, { recursive: true, force: true }).catch(() => undefined);
  }
}

async function convertViaRemoteHttp(remoteUrl: string, docxBuffer: Buffer): Promise<Buffer> {
  try {
    const form = new FormData();
    const blob = new Blob([new Uint8Array(docxBuffer)], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    form.append('files', blob, 'document.docx');

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 60000);
    const response = await fetch(remoteUrl, {
      method: 'POST',
      body: form,
      signal: controller.signal,
    }).finally(() => clearTimeout(timer));

    if (!response.ok) {
      throw new PdfConversionError(
        'CONVERSION_FAILED',
        `El servicio externo de conversión respondió con estado HTTP ${response.status}.`
      );
    }

    const pdfBuffer = Buffer.from(await response.arrayBuffer());
    if (
      pdfBuffer.length < 100 ||
      pdfBuffer.subarray(0, 5).toString('ascii') !== '%PDF-'
    ) {
      throw new PdfConversionError(
        'CONVERSION_FAILED',
        'El servicio externo no devolvió un archivo PDF válido.'
      );
    }

    return pdfBuffer;
  } catch (err) {
    if (err instanceof PdfConversionError) throw err;
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      'No fue posible conectar con el servicio remoto de conversión DOCX a PDF.'
    );
  }
}

/**
 * Converts legacy binary .xls spreadsheets to .xlsx via LibreOffice headless
 * so ExcelJS can read both .xlsx and .xls reliably.
 */
export async function convertLegacyXlsToXlsx(xlsBuffer: Buffer): Promise<Buffer> {
  const local = await detectLocalLibreOffice();
  if (!local) {
    throw new Error(
      'Para leer archivos heredados .xls se requiere LibreOffice en el servidor. Convierta el archivo a .xlsx e inténtelo nuevamente.'
    );
  }

  const baseTmp = os.tmpdir();
  const jobDir = path.resolve(baseTmp, `carta-xls-${crypto.randomUUID()}`);
  if (!jobDir.startsWith(path.resolve(baseTmp) + path.sep)) {
    throw new Error('Directorio temporal inválido.');
  }

  const profileDir = path.join(jobDir, 'lo-profile');
  const outDir = path.join(jobDir, 'out');
  const inputFile = path.join(jobDir, 'input.xls');
  const outputFile = path.join(outDir, 'input.xlsx');

  try {
    await fs.mkdir(profileDir, { recursive: true });
    await fs.mkdir(outDir, { recursive: true });
    await fs.writeFile(inputFile, xlsBuffer);

    await execFileAsync(
      local.path,
      [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=file://${profileDir}`,
        '--convert-to',
        'xlsx',
        '--outdir',
        outDir,
        inputFile,
      ],
      { timeout: 45000, windowsHide: true }
    );

    return await fs.readFile(outputFile);
  } finally {
    await fs.rm(jobDir, { recursive: true, force: true }).catch(() => undefined);
  }
}
