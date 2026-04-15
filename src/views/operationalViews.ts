import type { OperationAssignment, Seal, SealMovement } from "../types";
import type { InventoryByLocation } from "../services/inventoryService";

export interface ReceptionViewModel {
  title: string;
  requiredFields: string[];
  supportsBatchRange: boolean;
}

export interface InventoryViewModel {
  title: string;
  filterableByState: boolean;
  groupedByLocation: InventoryByLocation[];
}

export interface DispatchViewModel {
  steps: string[];
  supportsBulkSelection: boolean;
}

export interface AssignmentViewModel {
  pendingAssignments: OperationAssignment[];
  availableSeals: Seal[];
}

export interface ReturnsViewModel {
  mandatoryReasonForExceptions: boolean;
  currentSeal?: Seal;
}

export interface TraceabilityViewModel {
  serial: string;
  timeline: SealMovement[];
}

export function buildReceptionViewModel(): ReceptionViewModel {
  return {
    title: "Recepcion de Sellos",
    requiredFields: ["serial", "ubicacionInicial"],
    supportsBatchRange: true
  };
}

export function buildInventoryViewModel(
  groupedByLocation: InventoryByLocation[]
): InventoryViewModel {
  return {
    title: "Inventario en Tiempo Real",
    filterableByState: true,
    groupedByLocation
  };
}

export function buildDispatchViewModel(): DispatchViewModel {
  return {
    steps: ["Seleccionar origen", "Seleccionar destino", "Seleccionar sellos", "Confirmar"],
    supportsBulkSelection: true
  };
}

export function buildAssignmentViewModel(
  pendingAssignments: OperationAssignment[],
  availableSeals: Seal[]
): AssignmentViewModel {
  return {
    pendingAssignments,
    availableSeals
  };
}

export function buildReturnsViewModel(currentSeal?: Seal): ReturnsViewModel {
  return {
    mandatoryReasonForExceptions: true,
    currentSeal
  };
}

export function buildTraceabilityViewModel(
  serial: string,
  timeline: SealMovement[]
): TraceabilityViewModel {
  return {
    serial,
    timeline
  };
}
