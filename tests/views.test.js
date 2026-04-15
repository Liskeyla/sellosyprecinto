import { describe, expect, it } from "vitest";
import { buildDispatchViewModel, buildReceptionViewModel } from "../src/views/operationalViews";
import { buildReportsDashboard } from "../src/views/reportsDashboard";
describe("views", () => {
    it("construye recepcion con campos obligatorios", () => {
        const vm = buildReceptionViewModel();
        expect(vm.requiredFields).toContain("serial");
    });
    it("despacho mantiene flujo wizard", () => {
        const vm = buildDispatchViewModel();
        expect(vm.steps.length).toBe(4);
    });
    it("dashboard mapea KPI base", () => {
        const vm = buildReportsDashboard({
            totalStock: 100,
            byState: { disponible: 80, asignado: 20 },
            returnRate: 2,
            rejectionRate: 1
        });
        expect(vm.kpis.map((k) => k.key)).toContain("totalStock");
    });
});
