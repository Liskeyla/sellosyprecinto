export class SealsService {
    api;
    constructor(api) {
        this.api = api;
    }
    async register(input) {
        return this.api.post("/seals", input);
    }
    async list(query) {
        const search = query.search ? `&search=${encodeURIComponent(query.search)}` : "";
        return this.api.get(`/seals?page=${query.page}&pageSize=${query.pageSize}${search}`);
    }
    async transition(serial, action, reason) {
        return this.api.patch(`/seals/${serial}/state`, { action, reason });
    }
}
