import type { SealState } from "../types";
import type { AuditFilter, SealKpis } from "../services/reportsService";

export interface KpiCard {
  key: string;
  label: string;
  value: number;
}

export interface ReportsDashboardViewModel {
  kpis: KpiCard[];
  allowedFilters: Array<keyof AuditFilter>;
  states: SealState[];
  exportFormats: string[];
}

export function buildReportsDashboard(kpis: SealKpis): ReportsDashboardViewModel {
  return {
    kpis: [
      { key: "totalStock", label: "Stock Total", value: kpis.totalStock },
      { key: "returnRate", label: "Tasa Devolucion", value: kpis.returnRate },
      { key: "rejectionRate", label: "Tasa Rechazo", value: kpis.rejectionRate }
    ],
    allowedFilters: ["from", "to", "locationId", "exporterId", "state"],
    states: ["disponible", "asignado", "usado", "devuelto", "rechazado", "reutilizable", "perdido"],
    exportFormats: ["csv", "xlsx", "pdf"]
  };
}
