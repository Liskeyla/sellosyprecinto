import { canTransition } from "./stateMachine";
export function validateSerial(serial) {
    if (!/^[A-Z0-9-]{6,40}$/i.test(serial.trim())) {
        throw new Error("INVALID_SERIAL_FORMAT");
    }
}
export function ensureUniqueSerial(serial, existingSerials) {
    if (existingSerials.has(serial)) {
        throw new Error("DUPLICATE_SERIAL");
    }
}
export function validateActionAllowed(seal, action) {
    if (!canTransition(seal.state, action)) {
        throw new Error("INVALID_PREVIOUS_STATE");
    }
    if (seal.state === "usado") {
        throw new Error("SEAL_ALREADY_USED");
    }
}
export function validateTransfer(fromLocationId, toLocationId) {
    if (!fromLocationId || !toLocationId || fromLocationId === toLocationId) {
        throw new Error("INVALID_TRANSFER");
    }
}
export function validateExceptionReason(reason) {
    if (!reason || reason.trim().length < 5) {
        throw new Error("REASON_REQUIRED");
    }
}
export function appendMovement(history, movement) {
    if (!movement.actorUserId) {
        throw new Error("ACTOR_REQUIRED");
    }
    return [...history, movement];
}
