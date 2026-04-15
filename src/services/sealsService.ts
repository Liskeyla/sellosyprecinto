import type { PaginationQuery, Seal } from "../types";
import { ApiClient } from "./apiClient";

export interface RegisterSealInput {
  serial: string;
  locationId: string;
}

export interface PaginatedResult<T> {
  data: T[];
  total: number;
}

export class SealsService {
  constructor(private readonly api: ApiClient) {}

  async register(input: RegisterSealInput): Promise<Seal> {
    return this.api.post<Seal>("/seals", input);
  }

  async list(query: PaginationQuery): Promise<PaginatedResult<Seal>> {
    const search = query.search ? `&search=${encodeURIComponent(query.search)}` : "";
    return this.api.get<PaginatedResult<Seal>>(
      `/seals?page=${query.page}&pageSize=${query.pageSize}${search}`
    );
  }

  async transition(serial: string, action: string, reason?: string): Promise<Seal> {
    return this.api.patch<Seal>(`/seals/${serial}/state`, { action, reason });
  }
}
