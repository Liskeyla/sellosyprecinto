import { ApiClient } from "./apiClient";

export interface SealKpis {
  totalStock: number;
  byState: Record<string, number>;
  returnRate: number;
  rejectionRate: number;
}

export interface AuditFilter {
  from: string;
  to: string;
  locationId?: string;
  exporterId?: string;
  state?: string;
}

export class ReportsService {
  constructor(private readonly api: ApiClient) {}

  async getKpis(): Promise<SealKpis> {
    return this.api.get<SealKpis>("/reports/kpis");
  }

  async getAuditReport(filter: AuditFilter): Promise<unknown[]> {
    return this.api.post<unknown[]>("/reports/audit", filter);
  }
}
