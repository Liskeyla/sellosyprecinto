export type SealState =
  | "disponible"
  | "asignado"
  | "usado"
  | "devuelto"
  | "rechazado"
  | "reutilizable"
  | "perdido";

export type LocationType = "bodega" | "garita" | "operador" | "exportador";

export type Role = "bodega" | "garita" | "operador" | "auditor" | "admin";

export interface Seal {
  serial: string;
  state: SealState;
  locationType: LocationType;
  locationId: string;
  isReusable: boolean;
  updatedAt: string;
}

export interface SealMovement {
  sealSerial: string;
  fromState: SealState | null;
  toState: SealState;
  fromLocationId?: string;
  toLocationId?: string;
  actorUserId: string;
  action: string;
  reason?: string;
  timestamp: string;
}

export interface OperationAssignment {
  operationId: string;
  exporterId: string;
  sealSerial: string;
}

export interface PaginationQuery {
  page: number;
  pageSize: number;
  search?: string;
}
