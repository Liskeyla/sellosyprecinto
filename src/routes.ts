import type { Role } from "./types";

export interface ModuleRoute {
  key: string;
  path: string;
  title: string;
  roles: Role[];
  description: string;
}

export const sealModuleRoutes: ModuleRoute[] = [
  {
    key: "recepcion",
    path: "/sellos/recepcion",
    title: "Recepcion de Sellos",
    roles: ["bodega", "admin"],
    description: "Ingreso unico por serial y carga por lotes."
  },
  {
    key: "inventario",
    path: "/sellos/inventario",
    title: "Inventario en Tiempo Real",
    roles: ["bodega", "garita", "admin", "auditor"],
    description: "Stock por ubicacion y estado."
  },
  {
    key: "despacho",
    path: "/sellos/despacho",
    title: "Despacho y Transferencias",
    roles: ["bodega", "garita", "admin"],
    description: "Transferencias entre ubicaciones con confirmacion."
  },
  {
    key: "asignacion",
    path: "/sellos/asignacion",
    title: "Asignacion Operativa",
    roles: ["operador", "garita", "admin"],
    description: "Asigna sellos disponibles a operaciones y exportadores."
  },
  {
    key: "devoluciones",
    path: "/sellos/devoluciones",
    title: "Devoluciones y Excepciones",
    roles: ["bodega", "operador", "admin"],
    description: "Gestion de devolucion, rechazo, perdida e inconsistencias."
  },
  {
    key: "trazabilidad",
    path: "/sellos/trazabilidad",
    title: "Trazabilidad por Serial",
    roles: ["auditor", "admin", "bodega", "garita"],
    description: "Timeline completo de movimientos y responsables."
  },
  {
    key: "reportes",
    path: "/sellos/reportes",
    title: "Reportes y KPI",
    roles: ["auditor", "admin", "bodega"],
    description: "KPIs operativos y reportes de auditoria exportables."
  }
];

export function getRoutesForRole(role: Role): ModuleRoute[] {
  return sealModuleRoutes.filter((route) => route.roles.includes(role));
}
