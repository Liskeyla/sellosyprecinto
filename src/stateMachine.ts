import type { SealState } from "./types";

export type SealAction =
  | "registrar"
  | "despachar"
  | "asignar"
  | "marcar_usado"
  | "devolver"
  | "aprobar_reutilizacion"
  | "rechazar"
  | "reportar_perdida"
  | "reasignar";

export const transitionMap: Record<SealState, Partial<Record<SealAction, SealState>>> = {
  disponible: {
    despachar: "disponible",
    asignar: "asignado",
    reportar_perdida: "perdido",
    rechazar: "rechazado"
  },
  asignado: {
    marcar_usado: "usado",
    devolver: "devuelto",
    reportar_perdida: "perdido",
    rechazar: "rechazado"
  },
  usado: {},
  devuelto: {
    aprobar_reutilizacion: "reutilizable",
    rechazar: "rechazado"
  },
  reutilizable: {
    reasignar: "asignado",
    rechazar: "rechazado"
  },
  rechazado: {},
  perdido: {}
};

export function canTransition(from: SealState, action: SealAction): boolean {
  return Boolean(transitionMap[from][action]);
}

export function nextState(from: SealState, action: SealAction): SealState {
  const to = transitionMap[from][action];
  if (!to) {
    throw new Error("INVALID_PREVIOUS_STATE");
  }
  return to;
}
