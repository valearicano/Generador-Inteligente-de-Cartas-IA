import { execFile } from 'node:child_process';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import net from 'node:net';
import os from 'node:os';
import path from 'node:path';
import { pathToFileURL } from 'node:url';
import { promisify } from 'node:util';
import type { ConverterMode, ConverterStatus } from '../src/shared/types.ts';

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

export const ENGINE_LABELS: Record<ConverterMode, string> = {
  libreoffice_local: 'LibreOffice local (headless)',
  microsoft_graph: 'Microsoft 365 Graph',
  remote_http: 'Servicio remoto HTTP',
  unavailable: 'No disponible',
};

const STANDARD_LIBREOFFICE_PATHS = [
  'soffice',
  'libreoffice',
  '/usr/bin/soffice',
  '/usr/bin/libreoffice',
  '/usr/local/bin/soffice',
  '/usr/local/bin/libreoffice',
  // macOS
  '/Applications/LibreOffice.app/Contents/MacOS/soffice',
  // Windows
  'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
  'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
];

const GRAPH_REQUIRED_VARS = [
  'MS_TENANT_ID',
  'MS_CLIENT_ID',
  'MS_CLIENT_SECRET',
  'MS_GRAPH_DRIVE_ID',
] as const;

// Cache ONLY positive detections (never cache "not found")
let cachedBinaryInfo: { path: string; version: string; envBinSnapshot: string } | null = null;

// In-memory Microsoft Graph OAuth2 token cache (never logged)
interface CachedGraphToken {
  cacheKey: string;
  accessToken: string;
  expiresAtMs: number;
}
let cachedGraphToken: CachedGraphToken | null = null;

/**
 * Zero-dependency concurrency queue limiting simultaneous Microsoft Graph conversions to 4.
 */
class ConcurrencyQueue {
  private readonly maxConcurrent: number;
  private active = 0;
  private readonly waiters: Array<() => void> = [];

  constructor(maxConcurrent: number) {
    this.maxConcurrent = maxConcurrent;
  }

  async run<T>(task: () => Promise<T>): Promise<T> {
    if (this.active >= this.maxConcurrent) {
      await new Promise<void>((resolve) => {
        this.waiters.push(resolve);
      });
    }
    this.active++;
    try {
      return await task();
    } finally {
      this.active--;
      const next = this.waiters.shift();
      if (next) next();
    }
  }
}

const graphQueue = new ConcurrencyQueue(4);

interface GraphEnvConfig {
  configured: boolean;
  missingVars: string[];
  tenantId: string;
  clientId: string;
  clientSecret: string;
  driveId: string;
  folder: string;
}

export function getGraphEnvConfig(): GraphEnvConfig {
  const tenantId = (process.env.MS_TENANT_ID ?? '').trim();
  const clientId = (process.env.MS_CLIENT_ID ?? '').trim();
  const clientSecret = (process.env.MS_CLIENT_SECRET ?? '').trim();
  const driveId = (process.env.MS_GRAPH_DRIVE_ID ?? '').trim();
  const rawFolder = (process.env.MS_GRAPH_FOLDER ?? 'temp-cartas-pdf').trim();

  const missingVars: string[] = [];
  if (!tenantId) missingVars.push(GRAPH_REQUIRED_VARS[0]);
  if (!clientId) missingVars.push(GRAPH_REQUIRED_VARS[1]);
  if (!clientSecret) missingVars.push(GRAPH_REQUIRED_VARS[2]);
  if (!driveId) missingVars.push(GRAPH_REQUIRED_VARS[3]);

  const sanitizedFolderSegments = rawFolder
    .replace(/\\/g, '/')
    .split('/')
    .map((seg) => seg.trim())
    .filter((seg) => seg.length > 0 && seg !== '.' && seg !== '..');

  const folder =
    sanitizedFolderSegments.length > 0 ? sanitizedFolderSegments.join('/') : 'temp-cartas-pdf';

  return {
    configured: missingVars.length === 0,
    missingVars,
    tenantId,
    clientId,
    clientSecret,
    driveId,
    folder,
  };
}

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

/**
 * Validates that a downloaded buffer is a genuine PDF (starts with %PDF-, minimum size,
 * and not an HTML/JSON error page). Never simulates PDFs.
 */
function assertValidPdfBuffer(pdfBuffer: Buffer, contentType: string | null, sourceLabel: string): void {
  const lowerCt = (contentType ?? '').toLowerCase();
  if (lowerCt.includes('text/html') || lowerCt.includes('application/json') || lowerCt.includes('application/xml')) {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      `${sourceLabel} devolvió una respuesta de error (${lowerCt.split(';')[0]}) en lugar de un archivo PDF válido.`
    );
  }

  if (pdfBuffer.length < 100) {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      `${sourceLabel} devolvió un archivo vacío o demasiado pequeño para ser un PDF válido.`
    );
  }

  const head = pdfBuffer.subarray(0, 5).toString('ascii');
  if (head !== '%PDF-') {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      `${sourceLabel} no devolvió una cabecera PDF válida (%PDF-). Posible página de error del servicio.`
    );
  }
}

/**
 * Detects local LibreOffice binary:
 * - Accepts any explicit path in LIBREOFFICE_BIN (verified via execFile --version)
 * - Checks standard Linux, macOS, and Windows locations
 * - Never caches "not found"
 */
async function detectLocalLibreOffice(): Promise<{ path: string; version: string } | null> {
  const envBin = (process.env.LIBREOFFICE_BIN ?? '').trim();
  if (cachedBinaryInfo && cachedBinaryInfo.envBinSnapshot === envBin) {
    return { path: cachedBinaryInfo.path, version: cachedBinaryInfo.version };
  }

  const candidates: string[] = [];
  if (envBin) {
    candidates.push(envBin);
  }
  for (const bin of STANDARD_LIBREOFFICE_PATHS) {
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
        cachedBinaryInfo = { path: bin, version, envBinSnapshot: envBin };
        return { path: bin, version };
      }
    } catch {
      // Try next candidate; never cache misses
    }
  }

  return null;
}

function sleep(ms: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, ms));
}

function parseRetryAfterMs(headerValue: string | null, attempt: number): number {
  const fallbackMs = Math.min(30000, 1000 * Math.pow(2, attempt) + Math.floor(Math.random() * 250));
  if (!headerValue) return fallbackMs;

  const trimmed = headerValue.trim();
  const seconds = Number(trimmed);
  if (Number.isFinite(seconds) && seconds >= 0) {
    return Math.min(60000, Math.max(500, Math.ceil(seconds * 1000)));
  }

  const dateMs = Date.parse(trimmed);
  if (!Number.isNaN(dateMs)) {
    const delta = dateMs - Date.now();
    if (delta > 0) return Math.min(60000, Math.max(500, delta));
  }

  return fallbackMs;
}

/**
 * Executes an HTTP request with retry handling for HTTP 429 and 503,
 * honoring Retry-After and exponential backoff up to 3 retries.
 */
async function fetchWithGraphRetry(
  url: string,
  init: RequestInit,
  timeoutMs = 60000,
  maxRetries = 3
): Promise<Response> {
  let attempt = 0;

  while (true) {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), timeoutMs);

    try {
      const response = await fetch(url, {
        ...init,
        signal: controller.signal,
      });
      clearTimeout(timer);

      if ((response.status === 429 || response.status === 503) && attempt < maxRetries) {
        const waitMs = parseRetryAfterMs(response.headers.get('retry-after'), attempt);
        // Drain body to allow connection reuse without logging sensitive content
        await response.arrayBuffer().catch(() => undefined);
        attempt++;
        await sleep(waitMs);
        continue;
      }

      return response;
    } catch (err) {
      clearTimeout(timer);
      if (attempt < maxRetries) {
        const waitMs = parseRetryAfterMs(null, attempt);
        attempt++;
        await sleep(waitMs);
        continue;
      }
      throw err;
    }
  }
}

async function extractSafeGraphError(res: Response): Promise<string> {
  try {
    const contentType = res.headers.get('content-type') ?? '';
    if (contentType.includes('application/json')) {
      const data = (await res.json()) as {
        error?: string | { code?: string; message?: string };
        error_description?: string;
      };
      if (typeof data.error_description === 'string' && data.error_description.trim()) {
        // Strip trace/correlation details after first line if lengthy
        return data.error_description.split('\r\n')[0].split('\n')[0].slice(0, 240);
      }
      if (data.error && typeof data.error === 'object') {
        const code = data.error.code ? `[${data.error.code}] ` : '';
        const msg = data.error.message ? data.error.message.slice(0, 220) : 'Error en Microsoft Graph.';
        return `${code}${msg}`;
      }
      if (typeof data.error === 'string') {
        return data.error.slice(0, 220);
      }
    }
  } catch {
    // Ignore parse error
  }
  return `Microsoft Graph respondió con estado HTTP ${res.status}.`;
}

/**
 * Obtains and caches an OAuth2 client-credentials access token for Microsoft Graph.
 * Never logs secrets or tokens.
 */
async function getMicrosoftGraphToken(cfg: GraphEnvConfig, forceRefresh = false): Promise<string> {
  const cacheKey = `${cfg.tenantId}:${cfg.clientId}`;
  const now = Date.now();

  if (
    !forceRefresh &&
    cachedGraphToken &&
    cachedGraphToken.cacheKey === cacheKey &&
    cachedGraphToken.expiresAtMs > now + 60_000
  ) {
    return cachedGraphToken.accessToken;
  }

  const tokenUrl = `https://login.microsoftonline.com/${encodeURIComponent(cfg.tenantId)}/oauth2/v2.0/token`;
  const formBody = new URLSearchParams({
    client_id: cfg.clientId,
    client_secret: cfg.clientSecret,
    grant_type: 'client_credentials',
    scope: 'https://graph.microsoft.com/.default',
  });

  let response: Response;
  try {
    response = await fetchWithGraphRetry(
      tokenUrl,
      {
        method: 'POST',
        headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
        body: formBody.toString(),
      },
      30000
    );
  } catch {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      'No fue posible conectar con Microsoft Entra ID (login.microsoftonline.com) para obtener el token de acceso.'
    );
  }

  if (!response.ok) {
    const detail = await extractSafeGraphError(response);
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      `Error al autenticar con Microsoft Entra ID (HTTP ${response.status}): ${detail}`
    );
  }

  const payload = (await response.json()) as {
    access_token?: string;
    expires_in?: number;
  };

  if (!payload.access_token || typeof payload.access_token !== 'string') {
    throw new PdfConversionError(
      'CONVERSION_FAILED',
      'Microsoft Entra ID no devolvió un token de acceso válido.'
    );
  }

  const expiresInSec =
    typeof payload.expires_in === 'number' && payload.expires_in > 120
      ? payload.expires_in
      : 3500;

  cachedGraphToken = {
    cacheKey,
    accessToken: payload.access_token,
    expiresAtMs: Date.now() + expiresInSec * 1000,
  };

  return payload.access_token;
}

/**
 * Verifies Microsoft Graph credentials by requesting a fresh token and validating access
 * to the configured SharePoint / OneDrive drive.
 */
export async function verifyMicrosoftGraphConnection(): Promise<{
  ok: boolean;
  driveName?: string;
  error?: string;
}> {
  const cfg = getGraphEnvConfig();
  if (!cfg.configured) {
    return {
      ok: false,
      error: `Faltan variables de entorno de Microsoft Graph: ${cfg.missingVars.join(', ')}.`,
    };
  }

  try {
    const token = await getMicrosoftGraphToken(cfg, true);
    const driveUrl = `https://graph.microsoft.com/v1.0/drives/${encodeURIComponent(cfg.driveId)}?$select=id,name,driveType`;
    const res = await fetchWithGraphRetry(
      driveUrl,
      {
        method: 'GET',
        headers: { Authorization: `Bearer ${token}` },
      },
      20000
    );

    if (!res.ok) {
      const detail = await extractSafeGraphError(res);
      return {
        ok: false,
        error: `Token válido, pero falló el acceso al Drive configurado (HTTP ${res.status}): ${detail}`,
      };
    }

    const drive = (await res.json()) as { name?: string; driveType?: string };
    const driveLabel = drive.name
      ? `${drive.name}${drive.driveType ? ` (${drive.driveType})` : ''}`
      : 'Drive verificado';

    return { ok: true, driveName: driveLabel };
  } catch (err) {
    return {
      ok: false,
      error:
        err instanceof Error
          ? err.message
          : 'No se pudo verificar la conexión con Microsoft Graph.',
    };
  }
}

/**
 * Converts a DOCX buffer to PDF via Microsoft Graph:
 * 1. PUT /drives/{drive-id}/root:/{folder}/{uuid}.docx:/content
 * 2. GET /drives/{drive-id}/items/{id}/content?format=pdf
 * 3. DELETE /drives/{drive-id}/items/{id} ALWAYS in finally
 * Limited to 4 simultaneous conversions via concurrency queue.
 */
async function convertViaMicrosoftGraph(docxBuffer: Buffer): Promise<Buffer> {
  const cfg = getGraphEnvConfig();
  if (!cfg.configured) {
    throw new PdfConversionError(
      'CONVERTER_UNAVAILABLE',
      `Microsoft Graph no está configurado completamente. Faltan: ${cfg.missingVars.join(', ')}.`
    );
  }

  return graphQueue.run(async () => {
    const token = await getMicrosoftGraphToken(cfg);
    const encodedDriveId = encodeURIComponent(cfg.driveId);
    const encodedFolder = cfg.folder
      .split('/')
      .map((seg) => encodeURIComponent(seg))
      .join('/');
    const tempFileName = `${crypto.randomUUID()}.docx`;

    let uploadedItemId: string | null = null;

    try {
      // 1. Upload temporary DOCX to SharePoint / OneDrive folder
      const uploadUrl = `https://graph.microsoft.com/v1.0/drives/${encodedDriveId}/root:/${encodedFolder}/${encodeURIComponent(tempFileName)}:/content`;
      const uploadRes = await fetchWithGraphRetry(
        uploadUrl,
        {
          method: 'PUT',
          headers: {
            Authorization: `Bearer ${token}`,
            'Content-Type':
              'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          },
          body: new Uint8Array(docxBuffer),
        },
        60000
      );

      if (!uploadRes.ok) {
        if (uploadRes.status === 401) {
          cachedGraphToken = null;
        }
        const detail = await extractSafeGraphError(uploadRes);
        throw new PdfConversionError(
          'CONVERSION_FAILED',
          `Error al subir el documento temporal a Microsoft 365 (HTTP ${uploadRes.status}): ${detail}`
        );
      }

      const uploadedMeta = (await uploadRes.json()) as { id?: string };
      if (!uploadedMeta.id) {
        throw new PdfConversionError(
          'CONVERSION_FAILED',
          'Microsoft Graph no devolvió el identificador del archivo temporal subido.'
        );
      }
      uploadedItemId = uploadedMeta.id;

      // 2. Download converted PDF via Graph (?format=pdf)
      const convertUrl = `https://graph.microsoft.com/v1.0/drives/${encodedDriveId}/items/${encodeURIComponent(uploadedItemId)}/content?format=pdf`;
      let downloadRes = await fetchWithGraphRetry(
        convertUrl,
        {
          method: 'GET',
          headers: { Authorization: `Bearer ${token}` },
          redirect: 'manual',
        },
        60000
      );

      // Follow Microsoft Graph 302 pre-authenticated download redirect cleanly without leaking Bearer header
      if (downloadRes.status >= 300 && downloadRes.status < 400) {
        const location = downloadRes.headers.get('location');
        await downloadRes.arrayBuffer().catch(() => undefined);
        if (!location) {
          throw new PdfConversionError(
            'CONVERSION_FAILED',
            'Microsoft Graph devolvió una redirección sin URL de descarga PDF.'
          );
        }
        let parsedLoc: URL;
        try {
          parsedLoc = new URL(location);
        } catch {
          throw new PdfConversionError(
            'CONVERSION_FAILED',
            'Microsoft Graph devolvió una URL de redirección inválida.'
          );
        }
        if (parsedLoc.protocol !== 'https:') {
          throw new PdfConversionError(
            'CONVERSION_FAILED',
            'Redirección no segura rechazada durante la descarga del PDF desde Microsoft Graph.'
          );
        }
        downloadRes = await fetchWithGraphRetry(
          parsedLoc.toString(),
          { method: 'GET' },
          60000
        );
      }

      if (!downloadRes.ok) {
        const detail = await extractSafeGraphError(downloadRes);
        throw new PdfConversionError(
          'CONVERSION_FAILED',
          `Error al convertir a PDF en Microsoft Graph (HTTP ${downloadRes.status}): ${detail}`
        );
      }

      const pdfBuffer = Buffer.from(await downloadRes.arrayBuffer());
      assertValidPdfBuffer(pdfBuffer, downloadRes.headers.get('content-type'), 'Microsoft Graph');
      return pdfBuffer;
    } catch (err) {
      if (err instanceof PdfConversionError) throw err;
      throw new PdfConversionError(
        'CONVERSION_FAILED',
        'Error de comunicación con Microsoft Graph durante la conversión de Word a PDF.'
      );
    } finally {
      // 3. Always delete temporary DOCX from OneDrive/SharePoint
      if (uploadedItemId) {
        const deleteUrl = `https://graph.microsoft.com/v1.0/drives/${encodedDriveId}/items/${encodeURIComponent(uploadedItemId)}`;
        await fetchWithGraphRetry(
          deleteUrl,
          {
            method: 'DELETE',
            headers: { Authorization: `Bearer ${token}` },
          },
          20000,
          2
        ).catch(() => undefined);
      }
    }
  });
}

export async function getConverterStatus(
  remoteUrlOverride?: string,
  options: { verifyGraph?: boolean } = {}
): Promise<ConverterStatus> {
  const local = await detectLocalLibreOffice();
  const graphCfg = getGraphEnvConfig();
  const remoteUrl = (remoteUrlOverride ?? process.env.PDF_CONVERTER_URL ?? '').trim();
  const remoteCheck = validateRemoteConverterUrl(remoteUrl);
  const hasValidRemote = remoteUrl.length > 0 && remoteCheck.valid;

  let graphVerified: boolean | undefined;
  let graphDriveName: string | undefined;
  let graphVerificationError: string | undefined;

  if (options.verifyGraph && graphCfg.configured) {
    const check = await verifyMicrosoftGraphConnection();
    graphVerified = check.ok;
    graphDriveName = check.driveName;
    graphVerificationError = check.error;
  }

  // Priority 1: Local LibreOffice
  if (local) {
    return {
      available: true,
      mode: 'libreoffice_local',
      engineLabel: ENGINE_LABELS.libreoffice_local,
      version: local.version,
      binaryPath: local.path,
      graphConfigured: graphCfg.configured,
      graphMissingEnvVars: graphCfg.missingVars,
      graphFolder: graphCfg.folder,
      graphVerified,
      graphDriveName,
      graphVerificationError,
      remoteUrlConfigured: hasValidRemote,
      message: `Conversor activo: LibreOffice local (${local.version} en modo headless).`,
    };
  }

  // Priority 2: Microsoft Graph
  if (graphCfg.configured) {
    const available = graphVerified === false ? false : true;
    return {
      available,
      mode: 'microsoft_graph',
      engineLabel: ENGINE_LABELS.microsoft_graph,
      version: graphDriveName ? `Microsoft 365 · ${graphDriveName}` : 'Microsoft Graph API v1.0',
      graphConfigured: true,
      graphMissingEnvVars: [],
      graphFolder: graphCfg.folder,
      graphVerified,
      graphDriveName,
      graphVerificationError,
      remoteUrlConfigured: hasValidRemote,
      message:
        graphVerified === false && graphVerificationError
          ? graphVerificationError
          : `Conversor activo: Microsoft 365 Graph (carpeta temporal "${graphCfg.folder}").`,
    };
  }

  // Priority 3: Remote HTTP service (e.g. Gotenberg)
  if (hasValidRemote) {
    return {
      available: true,
      mode: 'remote_http',
      engineLabel: ENGINE_LABELS.remote_http,
      graphConfigured: false,
      graphMissingEnvVars: graphCfg.missingVars,
      graphFolder: graphCfg.folder,
      remoteUrlConfigured: true,
      message: 'Conversor activo: servicio externo HTTP de conversión DOCX a PDF.',
    };
  }

  // Unavailable
  return {
    available: false,
    mode: 'unavailable',
    engineLabel: ENGINE_LABELS.unavailable,
    graphConfigured: false,
    graphMissingEnvVars: graphCfg.missingVars,
    graphFolder: graphCfg.folder,
    remoteUrlConfigured: false,
    message:
      'No hay un motor de conversión DOCX a PDF disponible. Instale LibreOffice local, configure las credenciales de Microsoft 365 Graph en el entorno del servidor o indique un servicio remoto HTTP compatible. La aplicación nunca simulará PDFs.',
  };
}

/**
 * Converts a DOCX buffer to a genuine PDF buffer following strict priority:
 * 1. Local LibreOffice headless
 * 2. Microsoft 365 Graph (temporary SharePoint/OneDrive conversion + guaranteed cleanup)
 * 3. Remote HTTP service (Gotenberg-compatible)
 * Never fakes PDFs: always validates `%PDF-` magic header.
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

  // Priority 1: Local LibreOffice
  const local = await detectLocalLibreOffice();
  if (local) {
    return convertViaLocalLibreOffice(local.path, docxBuffer);
  }

  // Priority 2: Microsoft Graph
  const graphCfg = getGraphEnvConfig();
  if (graphCfg.configured) {
    return convertViaMicrosoftGraph(docxBuffer);
  }

  // Priority 3: Remote HTTP converter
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
    'Servicio de conversión DOCX a PDF no disponible: configure LibreOffice local, Microsoft 365 Graph o un servicio remoto HTTP.'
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

    const profileFileUrl = pathToFileURL(profileDir).href;

    await execFileAsync(
      binaryPath,
      [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=${profileFileUrl}`,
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
    assertValidPdfBuffer(pdfBuffer, 'application/pdf', 'LibreOffice');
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
    assertValidPdfBuffer(pdfBuffer, response.headers.get('content-type'), 'El servicio externo');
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

    const profileFileUrl = pathToFileURL(profileDir).href;

    await execFileAsync(
      local.path,
      [
        '--headless',
        '--nologo',
        '--nodefault',
        '--nofirststartwizard',
        `-env:UserInstallation=${profileFileUrl}`,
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
