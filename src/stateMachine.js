export const transitionMap = {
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
export function canTransition(from, action) {
    return Boolean(transitionMap[from][action]);
}
export function nextState(from, action) {
    const to = transitionMap[from][action];
    if (!to) {
        throw new Error("INVALID_PREVIOUS_STATE");
    }
    return to;
}
