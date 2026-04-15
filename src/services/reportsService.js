export class ReportsService {
    api;
    constructor(api) {
        this.api = api;
    }
    async getKpis() {
        return this.api.get("/reports/kpis");
    }
    async getAuditReport(filter) {
        return this.api.post("/reports/audit", filter);
    }
}
