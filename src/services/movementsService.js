export class MovementsService {
    api;
    constructor(api) {
        this.api = api;
    }
    async listBySerial(serial) {
        return this.api.get(`/movements?serial=${encodeURIComponent(serial)}`);
    }
}
