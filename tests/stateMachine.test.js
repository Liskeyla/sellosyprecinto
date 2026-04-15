import { describe, expect, it } from "vitest";
import { canTransition, nextState } from "../src/stateMachine";
describe("stateMachine", () => {
    it("permite asignar desde disponible", () => {
        expect(canTransition("disponible", "asignar")).toBe(true);
        expect(nextState("disponible", "asignar")).toBe("asignado");
    });
    it("bloquea transicion invalida desde usado", () => {
        expect(canTransition("usado", "devolver")).toBe(false);
        expect(() => nextState("usado", "devolver")).toThrowError("INVALID_PREVIOUS_STATE");
    });
});
