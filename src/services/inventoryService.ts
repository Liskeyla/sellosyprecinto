import type { SealState } from "../types";
import { ApiClient } from "./apiClient";

export interface InventoryByLocation {
  locationId: string;
  locationName: string;
  state: SealState;
  total: number;
}

export class InventoryService {
  constructor(private readonly api: ApiClient) {}

  async getByLocation(): Promise<InventoryByLocation[]> {
    return this.api.get<InventoryByLocation[]>("/inventory/locations");
  }

  async transfer(
    serials: string[],
    fromLocationId: string,
    toLocationId: string
  ): Promise<void> {
    await this.api.post<void>("/inventory/transfers", {
      serials,
      fromLocationId,
      toLocationId
    });
  }
}
