export function buildReportsDashboard(kpis) {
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
