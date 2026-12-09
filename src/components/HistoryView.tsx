import { Clock, Trash2 } from 'lucide-react';
import type { ProcessHistoryEntry } from '../shared/types';
import { formatDateTime, formatDuration } from '../lib/format';

interface HistoryViewProps {
  history: ProcessHistoryEntry[];
  onClearHistory: () => void;
}

export function HistoryView({ history, onClearHistory }: HistoryViewProps) {
  return (
    <div className="space-y-6">
      <div className="flex flex-col justify-between gap-4 border-b border-slate-200 pb-6 sm:flex-row sm:items-end">
        <div>
          <h1 className="text-2xl font-semibold tracking-tight text-slate-900 text-balance">
            Historial de Procesos
          </h1>
          <p className="mt-1 text-sm text-slate-600">
            Registro resumido de lotes ejecutados en este navegador. Por privacidad empresarial,
            este historial conserva únicamente métricas agregadas y nunca almacena datos personales
            ni documentos PDF de clientes.
          </p>
        </div>
        {history.length > 0 && (
          <button
            type="button"
            onClick={onClearHistory}
            className="inline-flex items-center gap-1.5 rounded-md border border-slate-300 bg-white px-3.5 py-2 text-xs font-medium text-slate-700 hover:border-red-200 hover:bg-red-50 hover:text-red-700 transition-colors whitespace-nowrap shrink-0"
          >
            <Trash2 className="h-3.5 w-3.5" />
            Limpiar historial
          </button>
        )}
      </div>

      {history.length === 0 ? (
        <div className="flex flex-col items-center justify-center rounded-lg border border-slate-200 bg-white px-6 py-16 text-center">
          <Clock className="h-9 w-9 text-slate-400" />
          <p className="mt-3 text-base font-semibold text-slate-900">
            Sin procesos registrados todavía
          </p>
          <p className="mt-1 max-w-md text-xs text-slate-500">
            Cada vez que complete una generación por lotes de cartas PDF, se registrará aquí un
            resumen auditable con totales, tasa de éxito y duración.
          </p>
        </div>
      ) : (
        <section className="overflow-hidden rounded-lg border border-slate-200 bg-white">
          <div className="overflow-x-auto">
            <table className="w-full border-collapse text-left text-xs">
              <thead>
                <tr className="border-b border-slate-200 bg-slate-50 text-slate-600">
                  <th className="px-4 py-3 font-semibold whitespace-nowrap">Fecha</th>
                  <th className="px-4 py-3 font-semibold whitespace-nowrap">Base Excel</th>
                  <th className="px-4 py-3 font-semibold whitespace-nowrap">Plantillas</th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Total</th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">
                    Prem. / Pref.
                  </th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Generadas</th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Errores</th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Éxito</th>
                  <th className="px-4 py-3 text-right font-semibold whitespace-nowrap">Duración</th>
                </tr>
              </thead>
              <tbody className="divide-y divide-slate-200">
                {history.map((entry) => (
                  <tr key={entry.id} className="hover:bg-slate-50/70">
                    <td className="px-4 py-3 font-mono text-[11px] text-slate-600 whitespace-nowrap tabular-nums">
                      {formatDateTime(entry.timestamp)}
                    </td>
                    <td className="max-w-[200px] truncate px-4 py-3 font-medium text-slate-900">
                      {entry.excelFileName}
                    </td>
                    <td className="max-w-[220px] truncate px-4 py-3 text-slate-600">
                      {[
                        entry.premiumTemplateName ? `P: ${entry.premiumTemplateName}` : null,
                        entry.preferenteTemplateName ? `PF: ${entry.preferenteTemplateName}` : null,
                      ]
                        .filter(Boolean)
                        .join(' · ') || '—'}
                    </td>
                    <td className="px-4 py-3 text-right font-mono text-slate-900 tabular-nums">
                      {entry.totalRecords}
                    </td>
                    <td className="px-4 py-3 text-right font-mono text-slate-700 whitespace-nowrap tabular-nums">
                      {entry.totalPremium} / {entry.totalPreferente}
                    </td>
                    <td className="px-4 py-3 text-right font-mono font-semibold text-emerald-700 tabular-nums">
                      {entry.generatedCount}
                    </td>
                    <td
                      className={`px-4 py-3 text-right font-mono tabular-nums ${
                        entry.errorCount > 0 ? 'font-semibold text-red-700' : 'text-slate-500'
                      }`}
                    >
                      {entry.errorCount}
                    </td>
                    <td className="px-4 py-3 text-right font-mono font-semibold text-slate-900 tabular-nums">
                      {entry.successRate.toFixed(1)}%
                    </td>
                    <td className="px-4 py-3 text-right font-mono text-slate-600 whitespace-nowrap tabular-nums">
                      {formatDuration(entry.durationMs)}
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        </section>
      )}
    </div>
  );
}
