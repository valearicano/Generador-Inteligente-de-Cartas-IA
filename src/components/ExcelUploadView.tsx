import { useRef, useState } from 'react';
import {
  AlertTriangle,
  ArrowRight,
  CheckCircle2,
  Download,
  FileSpreadsheet,
  Loader2,
  RefreshCw,
  Upload,
} from 'lucide-react';
import type {
  ColumnMapping,
  ExcelFieldKey,
  ExcelWorkbookInfo,
  LetterRecord,
  NavSection,
} from '../shared/types';
import {
  configureExcelSheetOrMapping,
  downloadReferenceSample,
  uploadExcelFile,
} from '../lib/api';
import { formatBytes, formatDateTime } from '../lib/format';

interface ExcelUploadViewProps {
  workbook: ExcelWorkbookInfo | null;
  records: LetterRecord[];
  onExcelLoaded: (workbook: ExcelWorkbookInfo, records: LetterRecord[]) => void;
  onNavigate: (section: NavSection) => void;
}

const COLUMN_FIELDS: Array<{ key: ExcelFieldKey; label: string; hint: string }> = [
  {
    key: 'NUMERO_EXPEDIENTE',
    label: 'Número de expediente',
    hint: 'Se utiliza como nombre exacto del PDF (ej. 123456789.pdf)',
  },
  {
    key: 'NOMBRE_CLIENTE',
    label: 'Nombre del cliente',
    hint: 'Destinatario completo en la carta',
  },
  {
    key: 'TIPO_CLIENTE',
    label: 'Tipo de cliente',
    hint: 'Valores válidos: PREMIUM o PREFERENTE',
  },
  {
    key: 'SUBTITULO',
    label: 'Subtítulo de la carta',
    hint: 'Asunto o referencia de la carta',
  },
  {
    key: 'RESPUESTA',
    label: 'Respuesta para el cliente',
    hint: 'Texto literal y párrafos (no se resume ni altera)',
  },
];

export function ExcelUploadView({
  workbook,
  records,
  onExcelLoaded,
  onNavigate,
}: ExcelUploadViewProps) {
  const inputRef = useRef<HTMLInputElement | null>(null);
  const [uploading, setUploading] = useState(false);
  const [updatingConfig, setUpdatingConfig] = useState(false);
  const [dragOver, setDragOver] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function handleFile(file: File | null | undefined) {
    if (!file) return;
    setError(null);
    const lower = file.name.toLowerCase();
    if (!lower.endsWith('.xlsx') && !lower.endsWith('.xls')) {
      setError('Seleccione un archivo Excel válido en formato .xlsx o .xls.');
      return;
    }

    setUploading(true);
    try {
      const result = await uploadExcelFile(file);
      onExcelLoaded(result.workbook, result.records);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'No se pudo leer el archivo Excel.');
    } finally {
      setUploading(false);
      if (inputRef.current) inputRef.current.value = '';
    }
  }

  async function handleSheetChange(sheetName: string) {
    setError(null);
    setUpdatingConfig(true);
    try {
      const result = await configureExcelSheetOrMapping({ sheetName });
      onExcelLoaded(result.workbook, result.records);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'No se pudo cambiar la hoja de Excel.');
    } finally {
      setUpdatingConfig(false);
    }
  }

  async function handleMappingChange(field: ExcelFieldKey, headerValue: string) {
    if (!workbook) return;
    setError(null);
    const nextMapping: ColumnMapping = {
      ...workbook.columnMapping,
      [field]: headerValue,
    };
    setUpdatingConfig(true);
    try {
      const result = await configureExcelSheetOrMapping({
        sheetName: workbook.activeSheet,
        columnMapping: nextMapping,
      });
      onExcelLoaded(result.workbook, result.records);
    } catch (err) {
      setError(err instanceof Error ? err.message : 'No se pudo actualizar la relación de columnas.');
    } finally {
      setUpdatingConfig(false);
    }
  }

  const unmappedCount = workbook
    ? COLUMN_FIELDS.filter((f) => !workbook.columnMapping[f.key]).length
    : 0;

  return (
    <div className="space-y-8">
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Carga de Documentos · Base de Datos Excel
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Cargue el archivo <code className="font-mono text-xs">.xlsx</code> o{' '}
            <code className="font-mono text-xs">.xls</code> con la información de clientes.
            Seleccione la hoja y verifique la relación de columnas antes de pasar a validación.
          </p>
        </div>
        <div className="flex items-center gap-3 shrink-0">
          <button
            type="button"
            onClick={() => downloadReferenceSample('excel', 'BASE_CLIENTES_REFERENCIA.xlsx')}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
          >
            <Download className="h-3.5 w-3.5" />
            Excel ejemplo
          </button>
          {workbook && (
            <button
              type="button"
              onClick={() => onNavigate('validar')}
              className="inline-flex items-center gap-2 rounded-md bg-blue-700 px-4 py-2 text-sm font-medium text-white hover:bg-blue-800 transition-colors whitespace-nowrap"
            >
              Siguiente: Validar registros ({records.length})
              <ArrowRight className="h-4 w-4" />
            </button>
          )}
        </div>
      </div>

      <input
        ref={inputRef}
        type="file"
        accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel"
        className="hidden"
        onChange={(e) => handleFile(e.target.files?.[0])}
      />

      {/* Upload Dropzone or Loaded File Bar */}
      {!workbook ? (
        <section className="rounded-lg border border-slate-200 bg-white p-8">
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
            className={`flex flex-col items-center justify-center rounded-lg border-2 border-dashed px-6 py-14 text-center transition-colors ${
              dragOver
                ? 'border-blue-600 bg-blue-50/40'
                : 'border-slate-300 bg-slate-50/50 hover:border-slate-400'
            }`}
          >
            {uploading ? (
              <Loader2 className="h-9 w-9 animate-spin text-blue-700" />
            ) : (
              <Upload className="h-9 w-9 text-slate-400" />
            )}
            <p className="mt-4 text-base font-semibold text-slate-900">
              {uploading
                ? 'Leyendo hojas, encabezados y registros del archivo Excel...'
                : 'C. Base de datos Excel (.xlsx / .xls)'}
            </p>
            <p className="mt-1 max-w-lg text-xs text-slate-500">
              Soporta desde un único expediente hasta miles de registros con respuestas extensas de
              múltiples párrafos. La lectura es determinística y literal.
            </p>
            <button
              type="button"
              disabled={uploading}
              onClick={() => inputRef.current?.click()}
              className="mt-6 inline-flex items-center gap-2 rounded-md bg-slate-900 px-4 py-2.5 text-xs font-medium text-white hover:bg-slate-800 transition-colors whitespace-nowrap"
            >
              <FileSpreadsheet className="h-4 w-4" />
              Seleccionar archivo Excel
            </button>
          </div>
        </section>
      ) : (
        <>
          {/* File Summary & Sheet Picker */}
          <section className="rounded-lg border border-slate-200 bg-white p-6">
            <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-5 sm:flex-row sm:items-center">
              <div className="min-w-0">
                <p className="text-xs font-medium text-slate-500">Archivo cargado</p>
                <h2 className="mt-0.5 truncate text-base font-semibold text-slate-900">
                  {workbook.fileName}
                </h2>
                <p className="mt-1 text-xs text-slate-500 tabular-nums">
                  {formatBytes(workbook.fileSize)} · {workbook.totalRows} filas con datos ·{' '}
                  {workbook.headers.length} columnas detectadas · {formatDateTime(workbook.uploadedAt)}
                </p>
              </div>
              <div className="flex flex-wrap items-center gap-3 shrink-0">
                <div className="flex items-center gap-2">
                  <label htmlFor="excel-sheet-select" className="text-xs font-medium text-slate-700">
                    Hoja de Excel:
                  </label>
                  <select
                    id="excel-sheet-select"
                    value={workbook.activeSheet}
                    disabled={updatingConfig}
                    onChange={(e) => handleSheetChange(e.target.value)}
                    className="rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-900 focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600"
                  >
                    {workbook.sheetNames.map((name) => (
                      <option key={name} value={name}>
                        {name}
                      </option>
                    ))}
                  </select>
                </div>

                <button
                  type="button"
                  disabled={uploading}
                  onClick={() => inputRef.current?.click()}
                  className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3 py-1.5 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap"
                >
                  <RefreshCw className="h-3.5 w-3.5" />
                  Cargar otro Excel
                </button>
              </div>
            </div>

            {/* Column Mapping Grid */}
            <div className="mt-5">
              <div className="flex items-center justify-between gap-2">
                <div>
                  <h3 className="text-sm font-semibold text-slate-900">
                    Relación de columnas Excel con campos del sistema
                  </h3>
                  <p className="mt-0.5 text-xs text-slate-500">
                    Los encabezados fueron detectados automáticamente. Ajuste manualmente cualquier
                    columna si los nombres de su archivo difieren.
                  </p>
                </div>
                {unmappedCount === 0 ? (
                  <span className="inline-flex items-center gap-1.5 text-xs font-medium text-emerald-700 shrink-0">
                    <CheckCircle2 className="h-4 w-4" />5 de 5 columnas asignadas
                  </span>
                ) : (
                  <span className="inline-flex items-center gap-1.5 text-xs font-medium text-amber-700 shrink-0">
                    <AlertTriangle className="h-4 w-4" />
                    {unmappedCount} {unmappedCount === 1 ? 'columna sin asignar' : 'columnas sin asignar'}
                  </span>
                )}
              </div>

              <div className="mt-4 grid grid-cols-1 gap-4 md:grid-cols-2 xl:grid-cols-5">
                {COLUMN_FIELDS.map((field) => {
                  const currentVal = workbook.columnMapping[field.key];
                  return (
                    <div key={field.key} className="space-y-1.5">
                      <label
                        htmlFor={`col-map-${field.key}`}
                        className="block text-xs font-semibold text-slate-800"
                      >
                        {field.label}
                      </label>
                      <select
                        id={`col-map-${field.key}`}
                        value={currentVal}
                        disabled={updatingConfig}
                        onChange={(e) => handleMappingChange(field.key, e.target.value)}
                        className={`w-full rounded-md border px-2.5 py-2 text-xs focus:border-blue-600 focus:outline-none focus:ring-1 focus:ring-blue-600 ${
                          currentVal
                            ? 'border-slate-300 bg-white text-slate-900'
                            : 'border-amber-400 bg-amber-50/40 text-amber-900'
                        }`}
                      >
                        <option value="">-- Sin asignar --</option>
                        {workbook.headers.map((header) => (
                          <option key={header} value={header}>
                            {header}
                          </option>
                        ))}
                      </select>
                      <p className="text-[11px] leading-snug text-slate-500">{field.hint}</p>
                    </div>
                  );
                })}
              </div>
            </div>
          </section>

          {/* Data Preview Table */}
          <section className="rounded-lg border border-slate-200 bg-white">
            <div className="flex items-center justify-between border-b border-slate-200 px-6 py-4">
              <div>
                <h3 className="text-sm font-semibold text-slate-900">
                  Vista previa de registros detectados
                </h3>
                <p className="mt-0.5 text-xs text-slate-500 tabular-nums">
                  Mostrando primeros {Math.min(12, records.length)} de {records.length} registros
                  cargados desde «{workbook.activeSheet}»
                </p>
              </div>
              {updatingConfig && (
                <span className="inline-flex items-center gap-1.5 text-xs text-slate-500">
                  <Loader2 className="h-3.5 w-3.5 animate-spin" />
                  Actualizando lectura...
                </span>
              )}
            </div>

            {records.length === 0 ? (
              <div className="p-10 text-center text-sm text-slate-500">
                La hoja seleccionada no contiene filas con información debajo del encabezado.
              </div>
            ) : (
              <div className="overflow-x-auto">
                <table className="w-full border-collapse text-left text-xs">
                  <thead>
                    <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                      <th className="px-4 py-3 font-semibold whitespace-nowrap">Fila</th>
                      <th className="px-4 py-3 font-semibold whitespace-nowrap">Expediente</th>
                      <th className="px-4 py-3 font-semibold whitespace-nowrap">Cliente</th>
                      <th className="px-4 py-3 font-semibold whitespace-nowrap">Tipo</th>
                      <th className="px-4 py-3 font-semibold whitespace-nowrap">Subtítulo</th>
                      <th className="px-4 py-3 font-semibold">Respuesta (extracto literal)</th>
                    </tr>
                  </thead>
                  <tbody className="divide-y divide-slate-200">
                    {records.slice(0, 12).map((rec) => (
                      <tr key={rec.id} className="hover:bg-slate-50/70">
                        <td className="px-4 py-3 font-mono text-slate-500 tabular-nums">
                          {rec.rowIndex}
                        </td>
                        <td className="px-4 py-3 font-mono font-medium text-slate-900 whitespace-nowrap tabular-nums">
                          {rec.expediente || <span className="text-amber-700">(Vacío)</span>}
                        </td>
                        <td className="max-w-[220px] truncate px-4 py-3 text-slate-800">
                          {rec.cliente || <span className="text-amber-700">(Vacío)</span>}
                        </td>
                        <td className="px-4 py-3 whitespace-nowrap">
                          {rec.tipo === 'PREMIUM' ? (
                            <span className="font-semibold text-slate-900">PREMIUM</span>
                          ) : rec.tipo === 'PREFERENTE' ? (
                            <span className="font-semibold text-teal-800">PREFERENTE</span>
                          ) : (
                            <span className="font-medium text-amber-700">
                              {rec.tipoRaw ? `No válido (${rec.tipoRaw})` : '(Vacío)'}
                            </span>
                          )}
                        </td>
                        <td className="max-w-[220px] truncate px-4 py-3 text-slate-700">
                          {rec.subtitulo || <span className="text-amber-700">(Vacío)</span>}
                        </td>
                        <td className="max-w-[300px] truncate px-4 py-3 text-slate-600">
                          {rec.respuesta ? (
                            rec.respuesta.replace(/\n+/g, ' ↵ ')
                          ) : (
                            <span className="text-amber-700">(Vacío)</span>
                          )}
                        </td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </section>
        </>
      )}

      {error && (
        <div className="rounded-lg border border-red-200 bg-red-50 px-4 py-3 text-xs text-red-800">
          {error}
        </div>
      )}
    </div>
  );
}
