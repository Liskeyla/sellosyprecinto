export class InventoryService {
    api;
    constructor(api) {
        this.api = api;
    }
    async getByLocation() {
        return this.api.get("/inventory/locations");
    }
    async transfer(serials, fromLocationId, toLocationId) {
        await this.api.post("/inventory/transfers", {
            serials,
            fromLocationId,
            toLocationId
        });
    }
}
