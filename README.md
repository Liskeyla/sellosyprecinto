# Modulo Frontend DMS Sellos y Precintos

Implementacion frontend agnostica para gestionar el ciclo de vida completo de sellos/precintos:

- Registro unico por serial.
- Inventario en tiempo real por ubicacion.
- Validaciones de transicion por estado.
- Trazabilidad de movimientos.
- Manejo de excepciones (rechazo, perdida, inconsistencias).
- Dashboard y reportes de auditoria.

## Estructura

- `src/routes.ts`: navegacion y permisos por rol.
- `src/stateMachine.ts`: matriz de transiciones y reglas de estado.
- `src/validations.ts`: validaciones funcionales de negocio.
- `src/services/*`: capa de consumo REST desacoplada.
- `src/views/*`: view-models de pantallas operativas y dashboard.
- `tests/*`: pruebas unitarias/integracion ligera.

## Integracion sugerida

Conectar estos view-models y servicios a los componentes UI de tu framework actual (React/Vue/Angular) y mapear endpoints reales del backend DMS.

## Scripts

- `npm run build`: compila TypeScript.
- `npm test`: ejecuta pruebas con Vitest.
