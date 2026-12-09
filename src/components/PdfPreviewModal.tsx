import { useEffect, useRef, useState } from 'react';
import { renderAsync } from 'docx-preview';
import { AlertCircle, Download, FileText, Loader2, X } from 'lucide-react';
import { triggerBrowserDownload } from '../lib/api';

interface PdfPreviewModalProps {
  open: boolean;
  title: string;
  subtitle?: string;
  fileName: string;
  blob: Blob | null;
  blobType: 'pdf' | 'docx';
  loading?: boolean;
  error?: string | null;
  onClose: () => void;
}

export function PdfPreviewModal({
  open,
  title,
  subtitle,
  fileName,
  blob,
  blobType,
  loading = false,
  error = null,
  onClose,
}: PdfPreviewModalProps) {
  const [objectUrl, setObjectUrl] = useState<string | null>(null);
  const docxContainerRef = useRef<HTMLDivElement | null>(null);
  const [docxRenderError, setDocxRenderError] = useState<string | null>(null);

  useEffect(() => {
    if (!open || !blob || blobType !== 'pdf') {
      setObjectUrl(null);
      return;
    }
    const url = URL.createObjectURL(blob);
    setObjectUrl(url);
    return () => {
      URL.revokeObjectURL(url);
    };
  }, [open, blob, blobType]);

  useEffect(() => {
    if (!open || !blob || blobType !== 'docx' || !docxContainerRef.current) return;
    let cancelled = false;
    setDocxRenderError(null);
    const container = docxContainerRef.current;
    container.innerHTML = '';

    renderAsync(blob, container, undefined, {
      className: 'docx-preview-sheet',
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      renderHeaders: true,
      renderFooters: true,
    }).catch(() => {
      if (!cancelled) {
        setDocxRenderError('No se pudo renderizar la vista previa DOCX en el navegador.');
      }
    });

    return () => {
      cancelled = true;
    };
  }, [open, blob, blobType]);

  useEffect(() => {
    if (!open) return;
    const onKeyDown = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose();
    };
    window.addEventListener('keydown', onKeyDown);
    return () => window.removeEventListener('keydown', onKeyDown);
  }, [open, onClose]);

  if (!open) return null;

  return (
    <div
      className="fixed inset-0 z-50 flex items-center justify-center bg-slate-900/60 p-4 backdrop-blur-[1px]"
      role="dialog"
      aria-modal="true"
      aria-label={title}
    >
      <div className="flex h-[90vh] w-full max-w-5xl flex-col overflow-hidden rounded-lg border border-slate-200 bg-white shadow-xl">
        <div className="flex items-center justify-between gap-4 border-b border-slate-200 px-6 py-4">
          <div className="min-w-0">
            <h2 className="truncate text-base font-semibold text-slate-900">{title}</h2>
            {subtitle && (
              <p className="mt-0.5 truncate text-xs text-slate-500">{subtitle}</p>
            )}
          </div>
          <div className="flex items-center gap-2 shrink-0">
            {blob && (
              <button
                type="button"
                onClick={() => triggerBrowserDownload(blob, fileName)}
                className="inline-flex items-center gap-2 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:bg-slate-50 transition-colors whitespace-nowrap shrink-0"
              >
                <Download className="h-3.5 w-3.5" />
                Descargar {blobType === 'pdf' ? 'PDF' : 'DOCX'}
              </button>
            )}
            <button
              type="button"
              onClick={onClose}
              className="inline-flex h-9 w-9 items-center justify-center rounded-md text-slate-500 hover:bg-slate-100 hover:text-slate-900 transition-colors"
              aria-label="Cerrar vista previa"
            >
              <X className="h-4 w-4" />
            </button>
          </div>
        </div>

        <div className="relative flex-1 overflow-auto bg-slate-100">
          {loading ? (
            <div className="flex h-full flex-col items-center justify-center gap-3 p-8 text-slate-600">
              <Loader2 className="h-7 w-7 animate-spin text-blue-700" />
              <p className="text-sm font-medium">
                Generando documento real a partir de la plantilla oficial...
              </p>
              <p className="text-xs text-slate-500">
                Reemplazando marcadores y conservando diseño institucional
              </p>
            </div>
          ) : error || docxRenderError ? (
            <div className="flex h-full flex-col items-center justify-center p-8 text-center">
              <AlertCircle className="h-8 w-8 text-red-600" />
              <p className="mt-3 max-w-md text-sm font-medium text-slate-900">
                No fue posible mostrar la vista previa
              </p>
              <p className="mt-1 max-w-lg text-xs text-slate-600">
                {error || docxRenderError}
              </p>
            </div>
          ) : blobType === 'pdf' && objectUrl ? (
            <iframe
              src={objectUrl}
              title={title}
              className="h-full w-full border-0 bg-slate-200"
            />
          ) : blobType === 'docx' && blob ? (
            <div className="min-h-full p-6">
              <div className="mx-auto mb-3 max-w-3xl text-center text-xs text-slate-600">
                Vista previa generada desde el archivo Word (.docx) procesado.
              </div>
              <div ref={docxContainerRef} className="mx-auto" />
            </div>
          ) : (
            <div className="flex h-full flex-col items-center justify-center p-8 text-slate-500">
              <FileText className="h-8 w-8 text-slate-400" />
              <p className="mt-2 text-sm">Sin documento para visualizar.</p>
            </div>
          )}
        </div>
      </div>
    </div>
  );
}
