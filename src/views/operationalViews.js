export function buildReceptionViewModel() {
    return {
        title: "Recepcion de Sellos",
        requiredFields: ["serial", "ubicacionInicial"],
        supportsBatchRange: true
    };
}
export function buildInventoryViewModel(groupedByLocation) {
    return {
        title: "Inventario en Tiempo Real",
        filterableByState: true,
        groupedByLocation
    };
}
export function buildDispatchViewModel() {
    return {
        steps: ["Seleccionar origen", "Seleccionar destino", "Seleccionar sellos", "Confirmar"],
        supportsBulkSelection: true
    };
}
export function buildAssignmentViewModel(pendingAssignments, availableSeals) {
    return {
        pendingAssignments,
        availableSeals
    };
}
export function buildReturnsViewModel(currentSeal) {
    return {
        mandatoryReasonForExceptions: true,
        currentSeal
    };
}
export function buildTraceabilityViewModel(serial, timeline) {
    return {
        serial,
        timeline
    };
}
