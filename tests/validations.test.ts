import { describe, expect, it } from "vitest";
import { validateActionAllowed, validateExceptionReason, validateTransfer } from "../src/validations";
import type { Seal } from "../src/types";

const seal: Seal = {
  serial: "ABC-12345",
  state: "asignado",
  locationType: "operador",
  locationId: "OP-1",
  isReusable: false,
  updatedAt: new Date().toISOString()
};

describe("validations", () => {
  it("falla transferencia con origen y destino iguales", () => {
    expect(() => validateTransfer("A", "A")).toThrowError("INVALID_TRANSFER");
  });

  it("requiere motivo en excepciones", () => {
    expect(() => validateExceptionReason("bad")).toThrowError("REASON_REQUIRED");
  });

  it("permite marcar usado desde asignado", () => {
    expect(() => validateActionAllowed(seal, "marcar_usado")).not.toThrow();
  });
});
