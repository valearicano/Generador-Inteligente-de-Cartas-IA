import type { ClientType, LetterRecord } from './types.ts';

export interface TemplateAvailability {
  premiumLoaded: boolean;
  premiumReady: boolean;
  preferenteLoaded: boolean;
  preferenteReady: boolean;
}

/**
 * Normalizes raw client type strings strictly to PREMIUM or PREFERENTE.
 * Returns null for empty or unrecognized values.
 */
export function normalizeClientType(raw: string): ClientType | null {
  const cleaned = raw
    .trim()
    .toUpperCase()
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '');

  if (cleaned === 'PREMIUM') return 'PREMIUM';
  if (cleaned === 'PREFERENTE') return 'PREFERENTE';
  return null;
}

/**
 * Sanitizes an expediente code strictly for safe PDF filenames (e.g. 123456789.pdf).
 */
export function sanitizeExpedienteFilename(expediente: string): string {
  const cleaned = expediente
    .trim()
    .replace(/[^A-Za-z0-9._-]/g, '_')
    .replace(/\.{2,}/g, '_')
    .replace(/^[._-]+|[._-]+$/g, '');
  return cleaned || 'EXPEDIENTE';
}

/**
 * Deterministic validation of all records loaded from Excel.
 * Detects:
 * - Missing required fields (expediente, cliente, tipo, subtitulo, respuesta)
 * - Unrecognized or empty TIPO_CLIENTE
 * - Duplicate expediente numbers across rows (prevents silent overwrites)
 * - Missing or unconfigured templates for the record's client type
 */
export function validateRecords(
  records: LetterRecord[],
  templates: TemplateAvailability
): LetterRecord[] {
  // Count occurrences of normalized expediente numbers across active records
  const expedienteCounts = new Map<string, number>();
  for (const rec of records) {
    const key = rec.expediente.trim().toLowerCase();
    if (key.length > 0) {
      expedienteCounts.set(key, (expedienteCounts.get(key) ?? 0) + 1);
    }
  }

  return records.map((rec) => {
    const errors: string[] = [];
    const warnings: string[] = [];

    const expTrimmed = rec.expediente.trim();
    const clienteTrimmed = rec.cliente.trim();
    const subtituloTrimmed = rec.subtitulo.trim();
    const respuestaTrimmed = rec.respuesta.trim();
    const tipoNormalized = normalizeClientType(rec.tipoRaw);

    if (!expTrimmed) {
      errors.push('Falta el número de expediente.');
    }

    const isDuplicate =
      expTrimmed.length > 0 && (expedienteCounts.get(expTrimmed.toLowerCase()) ?? 0) > 1;
    if (isDuplicate) {
      errors.push(
        `Expediente duplicado (${expTrimmed}): corrija o elimine el duplicado para evitar sobrescritura.`
      );
    }

    if (!clienteTrimmed) {
      errors.push('Falta el nombre del cliente.');
    }

    if (!rec.tipoRaw.trim()) {
      errors.push('TIPO_CLIENTE está vacío. Debe ser PREMIUM o PREFERENTE.');
    } else if (!tipoNormalized) {
      errors.push(
        `TIPO_CLIENTE no reconocido ("${rec.tipoRaw.trim()}"). Solo se permite PREMIUM o PREFERENTE.`
      );
    }

    if (!subtituloTrimmed) {
      errors.push('Falta el subtítulo de la carta.');
    }

    if (!respuestaTrimmed) {
      errors.push('Falta la respuesta para el cliente.');
    }

    // Template readiness check
    if (tipoNormalized === 'PREMIUM') {
      if (!templates.premiumLoaded) {
        warnings.push('Plantilla PREMIUM no cargada.');
      } else if (!templates.premiumReady) {
        warnings.push('La plantilla PREMIUM tiene marcadores sin configurar.');
      }
    } else if (tipoNormalized === 'PREFERENTE') {
      if (!templates.preferenteLoaded) {
        warnings.push('Plantilla PREFERENTE no cargada.');
      } else if (!templates.preferenteReady) {
        warnings.push('La plantilla PREFERENTE tiene marcadores sin configurar.');
      }
    }

    const hasBlockingErrors = errors.length > 0;

    // Preserve GENERADO / ERROR states only if still valid and not edited to invalid
    let nextStatus = rec.status;
    let nextApproved = rec.approved;

    if (hasBlockingErrors) {
      nextStatus = 'PENDIENTE_VALIDACION';
      nextApproved = false;
    } else if (rec.status === 'GENERADO') {
      nextStatus = 'GENERADO';
      nextApproved = true;
    } else if (rec.status === 'ERROR') {
      nextStatus = 'ERROR';
    } else if (rec.approved) {
      nextStatus = 'APROBADO';
    } else {
      nextStatus = 'VALIDO';
    }

    return {
      ...rec,
      tipo: tipoNormalized,
      isDuplicate,
      validationErrors: errors,
      validationWarnings: warnings,
      status: nextStatus,
      approved: nextApproved,
    };
  });
}

export function canRecordBeGenerated(
  rec: LetterRecord,
  templates: TemplateAvailability
): { ok: boolean; reason?: string } {
  if (rec.validationErrors.length > 0 || rec.isDuplicate) {
    return { ok: false, reason: rec.validationErrors[0] ?? 'Registro pendiente de validación.' };
  }
  if (!rec.approved) {
    return { ok: false, reason: 'El registro no ha sido aprobado para generación.' };
  }
  if (!rec.tipo) {
    return { ok: false, reason: 'Tipo de cliente no reconocido.' };
  }
  if (rec.tipo === 'PREMIUM') {
    if (!templates.premiumLoaded) return { ok: false, reason: 'Plantilla PREMIUM no cargada.' };
    if (!templates.premiumReady) return { ok: false, reason: 'Plantilla PREMIUM requiere configurar marcadores.' };
  }
  if (rec.tipo === 'PREFERENTE') {
    if (!templates.preferenteLoaded) return { ok: false, reason: 'Plantilla PREFERENTE no cargada.' };
    if (!templates.preferenteReady) return { ok: false, reason: 'Plantilla PREFERENTE requiere configurar marcadores.' };
  }
  return { ok: true };
}
