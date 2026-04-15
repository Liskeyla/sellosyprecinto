import type { SealMovement } from "../types";
import { ApiClient } from "./apiClient";

export class MovementsService {
  constructor(private readonly api: ApiClient) {}

  async listBySerial(serial: string): Promise<SealMovement[]> {
    return this.api.get<SealMovement[]>(`/movements?serial=${encodeURIComponent(serial)}`);
  }
}
