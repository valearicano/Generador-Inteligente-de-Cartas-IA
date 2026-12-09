import { useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  FileText,
  Loader2,
  RefreshCw,
  SlidersHorizontal,
  Trash2,
  Upload,
} from 'lucide-react';
import type { CanonicalField, ClientType, NavSection, TemplateInfo } from '../shared/types';
import {
  deleteTemplateDocx,
  downloadReferenceSample,
  updateTemplateMapping,
  uploadTemplateDocx,
} from '../lib/api';
import { formatBytes, formatDateTime } from '../lib/format';

interface TemplatesViewProps {
  premiumTemplate: TemplateInfo | null;
  preferenteTemplate: TemplateInfo | null;
  onTemplateUpdated: (type: ClientType, template: TemplateInfo | null) => void;
  onNavigate: (section: NavSection) => void;
}

const FIELD_META: Array<{ key: CanonicalField; label: string; marker: string }> = [
  { key: 'NUMERO_EXPEDIENTE', label: 'Número de expediente', marker: '{{NUMERO_EXPEDIENTE}}' },
  { key: 'NOMBRE_CLIENTE', label: 'Nombre del cliente', marker: '{{NOMBRE_CLIENTE}}' },
  { key: 'SUBTITULO', label: 'Subtítulo de la carta', marker: '{{SUBTITULO}}' },
  { key: 'RESPUESTA', label: 'Respuesta para el cliente', marker: '{{RESPUESTA}}' },
];

interface TemplatePanelProps {
  type: ClientType;
  title: string;
  description: string;
  accentLabelClass: string;
  template: TemplateInfo | null;
  onUpdated: (tpl: TemplateInfo | null) => void;
}

function TemplateUploadPanel({
  type,
  title,
  description,
  accentLabelClass,
  template,
  onUpdated,
}: TemplatePanelProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [uploading, setUploading] = useState(false);
  const [savingMap, setSavingMap] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [dragOver, setDragOver] = useState(false);
  const [showMapper, setShowMapper] = useState(false);
  const [draftMap, setDraftMap] = useState<Partial<Record<CanonicalField, string>>>({});

  async function handleFile(file: File | null | undefined) {
    if (!file) return;
    setError(null);
    if (!file.name.toLowerCase().endsWith('.docx')) {
      setError('Seleccione un archivo Word en formato .docx.');
      return;
    }
    setUploading(true);
    try {
      const info = await uploadTemplateDocx(type, file);
      onUpdated(info);
      setDraftMap(info.textMapping ?? {});
      if (!info.allMarkersReady) {
        setShowMapper(true);
      } else {
        setShowMapper(false);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'No se pudo cargar la plantilla.');
    } finally {
      setUploading(false);
      if (inputRef.current) inputRef.current.value = '';
    }
  }

  async function handleRemove() {
    setError(null);
    try {
      await deleteTemplateDocx(type);
      onUpdated(null);
      setDraftMap({});
      setShowMapper(false);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'No se pudo eliminar la plantilla.');
    }
  }

  async function handleSaveMapping() {
    setError(null);
    setSavingMap(true);
    try {
      const updated = await updateTemplateMapping(type, draftMap);
      onUpdated(updated);
      if (updated.allMarkersReady) {
        setShowMapper(false);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Error al guardar el mapeo de textos.');
    } finally {
      setSavingMap(false);
    }
  }

  const openMapper = () => {
    setDraftMap(template?.textMapping ?? {});
    setShowMapper((prev) => !prev);
  };

  return (
    <div className="flex flex-col rounded-lg border border-slate-200 bg-white">
      <div className="flex items-start justify-between gap-4 border-b border-slate-200 px-6 py-5">
        <div>
          <p className={`text-xs font-semibold tracking-wide ${accentLabelClass}`}>
            {type === 'PREMIUM' ? 'Plantilla exclusiva PREMIUM' : 'Plantilla exclusiva PREFERENTE'}
          </p>
          <h2 className="mt-1 text-lg font-semibold text-slate-900">{title}</h2>
          <p className="mt-1 text-xs text-slate-500">{description}</p>
        </div>
        {template && (
          <div className="flex items-center gap-1.5 shrink-0">
            <button
              type="button"
              onClick={() => inputRef.current?.click()}
              disabled={uploading}
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <RefreshCw className="h-3.5 w-3.5" />
              Reemplazar
            </button>
            <button
              type="button"
              onClick={handleRemove}
              className="inline-flex h-8 w-8 items-center justify-center rounded-md border border-slate-200 text-slate-500 hover:border-red-200 hover:bg-red-50 hover:text-red-700 transition-colors"
              aria-label={`Quitar plantilla ${type}`}
            >
              <Trash2 className="h-3.5 w-3.5" />
            </button>
          </div>
        )}
      </div>

      <input
        ref={inputRef}
        type="file"
        accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        className="hidden"
        onChange={(e) => handleFile(e.target.files?.[0])}
      />

      <div className="flex-1 p-6">
        {!template ? (
          <div
            onDragOver={(e) => {
              e.preventDefault();
              setDragOver(true);
            }}
            onDragLeave={() => setDragOver(false)}
            onDrop={(e) => {
              e.preventDefault();
              setDragOver(false);
              handleFile(e.dataTransfer.files?.[0]);
            }}
            className={`flex flex-col items-center justify-center rounded-lg border-2 border-dashed px-6 py-10 text-center transition-colors ${
              dragOver
                ? 'border-blue-600 bg-blue-50/40'
                : 'border-slate-300 bg-slate-50/50 hover:border-slate-400'
            }`}
          >
            {uploading ? (
              <Loader2 className="h-8 w-8 animate-spin text-blue-700" />
            ) : (
              <Upload className="h-8 w-8 text-slate-400" />
            )}
            <p className="mt-3 text-sm font-medium text-slate-900">
              {uploading
                ? 'Analizando estructura Word (.docx)...'
                : `Arrastre aquí su plantilla ${type} (.docx)`}
            </p>
            <p className="mt-1 text-xs text-slate-500">
              Se conservarán íntegramente colores, logotipos, encabezados, tablas, márgenes y firmas.
            </p>
            <button
              type="button"
              disabled={uploading}
              onClick={() => inputRef.current?.click()}
              className="mt-5 inline-flex items-center gap-2 rounded-md bg-slate-900 px-4 py-2 text-xs font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap"
            >
              <FileText className="h-3.5 w-3.5" />
              Seleccionar archivo .docx
            </button>
          </div>
        ) : (
          <div className="space-y-5">
            {/* Loaded File Metadata */}
            <div className="flex items-start justify-between gap-4 border-b border-slate-200 pb-4">
              <div className="min-w-0">
                <p className="truncate text-sm font-semibold text-slate-900">
                  {template.fileName}
                </p>
                <p className="mt-1 text-xs text-slate-500 tabular-nums">
                  {formatBytes(template.fileSize)} · {template.xmlPartsScanned}{' '}
                  {template.xmlPartsScanned === 1 ? 'sección XML' : 'secciones XML'} analizadas ·{' '}
                  {formatDateTime(template.uploadedAt)}
                </p>
              </div>
              <div className="shrink-0">
                {template.allMarkersReady ? (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-emerald-700">
                    <CheckCircle2 className="h-4 w-4" />
                    Diseño y marcadores listos
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1.5 text-xs font-semibold text-amber-700">
                    <AlertTriangle className="h-4 w-4" />
                    Faltan marcadores
                  </span>
                )}
              </div>
            </div>

            {/* 4 Canonical Field Detection List */}
            <div>
              <div className="flex items-center justify-between">
                <h3 className="text-xs font-semibold text-slate-700">
                  Verificación de campos sustituibles (4 exclusivos)
                </h3>
                <button
                  type="button"
                  onClick={openMapper}
                  className="inline-flex items-center gap-1.5 text-xs font-medium text-blue-700 hover:text-blue-800 whitespace-nowrap"
                >
                  <SlidersHorizontal className="h-3.5 w-3.5" />
                  {showMapper ? 'Ocultar mapeo manual' : 'Mapear textos originales'}
                </button>
              </div>

              <div className="mt-3 divide-y divide-slate-100 border-t border-b border-slate-200">
                {template.markers.map((mk) => {
                  const meta = FIELD_META.find((f) => f.key === mk.field);
                  return (
                    <div
                      key={mk.field}
                      className="flex items-center justify-between gap-3 py-2.5 text-xs"
                    >
                      <div className="min-w-0">
                        <span className="font-medium text-slate-900">{meta?.label}</span>
                        <span className="mx-1.5 text-slate-300">·</span>
                        <code className="font-mono text-[11px] text-slate-600">{mk.marker}</code>
                        {mk.mappedSourceText && (
                          <p className="mt-0.5 truncate text-[11px] text-slate-500">
                            Asociado a texto original: "{mk.mappedSourceText}"
                          </p>
                        )}
                      </div>
                      <div className="shrink-0 tabular-nums">
                        {mk.found ? (
                          <span className="inline-flex items-center gap-1 font-medium text-emerald-700">
                            <CheckCircle2 className="h-3.5 w-3.5" />
                            {mk.occurrences}{' '}
                            {mk.occurrences === 1 ? 'ubicación' : 'ubicaciones'}
                          </span>
                        ) : (
                          <span className="inline-flex items-center gap-1 font-medium text-amber-700">
                            <AlertTriangle className="h-3.5 w-3.5" />
                            No detectado
                          </span>
                        )}
                      </div>
                    </div>
                  );
                })}
              </div>
            </div>

            {/* Stage 6: Manual Text-to-Field Mapper if original template lacks {{...}} tags */}
            {showMapper && (
              <div className="space-y-4 rounded-md border border-slate-200 bg-slate-50 p-4">
                <div>
                  <h4 className="text-xs font-semibold text-slate-900">
                    Asociación de textos originales (plantillas sin marcadores {'{{...}}'})
                  </h4>
                  <p className="mt-1 text-xs text-slate-600">
                    Indique el texto exacto que aparece en su Word original para cada campo faltante.
                    El motor lo localizará incluso si Word dividió el texto entre varios fragmentos
                    internos, conservando intactos tipografía y estilos.
                  </p>
                </div>

                <div className="space-y-3">
                  {FIELD_META.map((field) => {
                    const detection = template.markers.find((m) => m.field === field.key);
                    const value = draftMap[field.key] ?? '';
                    return (
                      <div key={field.key} className="space-y-1">
                        <label className="flex items-center justify-between text-xs font-medium text-slate-700">
                          <span>
                            {field.label}{' '}
                            <code className="font-mono text-[11px] text-slate-500">
                              {field.marker}
                            </code>
                          </span>
                          {detection?.found && !value && (
                            <span className="text-[11px] text-emerald-700">
                              Marcador nativo detectado
                            </span>
                          )}
                        </label>
                        <input
                          type="text"
                          value={value}
                          onChange={(e) =>
                            setDraftMap((prev) => ({
                              ...prev,
                              [field.key]: e.target.value,
                            }))
                          }
                          list={`paragraphs-${type}-${field.key}`}
                          placeholder={`Texto exacto en el Word a reemplazar por ${field.marker}`}
                          className="w-full rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs text-slate-900 placeholder:text-slate-400 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                        />
                        <datalist id={`paragraphs-${type}-${field.key}`}>
                          {template.extractedParagraphs.slice(0, 35).map((p, idx) => (
                            <option key={idx} value={p} />
                          ))}
                        </datalist>
                      </div>
                    );
                  })}
                </div>

                <div className="flex items-center justify-end gap-2 pt-1">
                  <button
                    type="button"
                    onClick={() => setShowMapper(false)}
                    className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors"
                  >
                    Cancelar
                  </button>
                  <button
                    type="button"
                    disabled={savingMap}
                    onClick={handleSaveMapping}
                    className="inline-flex items-center gap-1.5 rounded-md bg-blue-700 px-3.5 py-1.5 text-xs font-medium text-white hover:bg-blue-800 transition-colors disabled:opacity-50"
                  >
                    {savingMap && <Loader2 className="h-3.5 w-3.5 animate-spin" />}
                    Guardar y verificar marcadores
                  </button>
                </div>
              </div>
            )}
          </div>
        )}

        {error && (
          <div className="mt-4 rounded-md border border-red-200 bg-red-50 px-3.5 py-2.5 text-xs text-red-800">
            {error}
          </div>
        )}
      </div>
    </div>
  );
}

export function TemplatesView({
  premiumTemplate,
  preferenteTemplate,
  onTemplateUpdated,
  onNavigate,
}: TemplatesViewProps) {
  const [downloadingSample, setDownloadingSample] = useState<string | null>(null);

  async function handleDownloadSample(kind: 'premium-docx' | 'preferente-docx', fileName: string) {
    setDownloadingSample(kind);
    try {
      await downloadReferenceSample(kind, fileName);
    } finally {
      setDownloadingSample(null);
    }
  }

  return (
    <div className="space-y-8">
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Carga de Documentos · Plantillas Oficiales Word
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Cargue las plantillas institucionales <code className="font-mono text-xs">.docx</code>{' '}
            para clientes PREMIUM y PREFERENTE. El motor modifica únicamente los 4 campos autorizados
            sin alterar diseño, logotipos, encabezados, tablas ni firmas.
          </p>
        </div>
        <button
          type="button"
          onClick={() => onNavigate('excel')}
          className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap shrink-0"
        >
          Siguiente: Cargar base Excel
          <ArrowRight className="h-4 w-4" />
        </button>
      </div>

      {/* Two Independent Institutional Template Slots */}
      <div className="grid grid-cols-1 items-stretch gap-6 lg:grid-cols-2">
        <TemplateUploadPanel
          type="PREMIUM"
          title="A. Plantilla PREMIUM"
          description="Se aplica exclusivamente a los registros identificados como PREMIUM. Conserva encabezados, colores y estilos institucionales PREMIUM."
          accentLabelClass="text-slate-800"
          template={premiumTemplate}
          onUpdated={(tpl) => onTemplateUpdated('PREMIUM', tpl)}
        />

        <TemplateUploadPanel
          type="PREFERENTE"
          title="B. Plantilla PREFERENTE"
          description="Se aplica exclusivamente a los registros identificados como PREFERENTE. Nunca se intercambia con la plantilla PREMIUM."
          accentLabelClass="text-teal-800"
          template={preferenteTemplate}
          onUpdated={(tpl) => onTemplateUpdated('PREFERENTE', tpl)}
        />
      </div>

      {/* Reference Specification & Optional Downloadable Examples */}
      <section className="rounded-lg border border-slate-200 bg-white p-6">
        <div className="flex flex-col justify-between gap-4 lg:flex-row lg:items-center">
          <div>
            <h3 className="text-sm font-semibold text-slate-900">
              Marcadores estándar recomendados en sus plantillas Word
            </h3>
            <p className="mt-1 text-xs text-slate-600">
              Puede colocar estos marcadores en cualquier párrafo, tabla, encabezado o pie de página
              (incluso repetidos):{' '}
              <code className="font-mono text-slate-800">{'{{NUMERO_EXPEDIENTE}}'}</code>,{' '}
              <code className="font-mono text-slate-800">{'{{NOMBRE_CLIENTE}}'}</code>,{' '}
              <code className="font-mono text-slate-800">{'{{SUBTITULO}}'}</code> y{' '}
              <code className="font-mono text-slate-800">{'{{RESPUESTA}}'}</code>. Si su plantilla
              original aún no contiene estos marcadores, use «Mapear textos originales» después de
              cargarla.
            </p>
          </div>
          <div className="flex flex-wrap items-center gap-2 shrink-0">
            <button
              type="button"
              disabled={downloadingSample !== null}
              onClick={() =>
                handleDownloadSample('premium-docx', 'PLANTILLA_PREMIUM_REFERENCIA.docx')
              }
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Plantilla Premium ejemplo
            </button>
            <button
              type="button"
              disabled={downloadingSample !== null}
              onClick={() =>
                handleDownloadSample('preferente-docx', 'PLANTILLA_PREFERENTE_REFERENCIA.docx')
              }
              className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
            >
              <Download className="h-3.5 w-3.5" />
              Plantilla Preferente ejemplo
            </button>
          </div>
        </div>
      </section>
    </div>
  );
}
