import "./styles.css";
import * as XLSX from "xlsx";

const app = document.querySelector<HTMLDivElement>("#app");

if (!app) {
  throw new Error("APP_ROOT_NOT_FOUND");
}
const root = app;

type LotState = "DISPONIBLE" | "DESPACHADO";
type ScreenKey =
  | "carga"
  | "reporte"
  | "exportacionIngreso"
  | "exportacionSalida"
  | "naviera"
  | "reporteDevolucion"
  | "catalogosSellos";
type SealActivity = "LIBRE" | "USADO" | "ROTO" | "DEVUELTO" | "REPOSICION";
/** Estatus de gestión (Fase 2) visible en reporte de stock. */
type SealEstatus =
  | "HABILITADO"
  | "INHABILITADO"
  | "ASISTENCIA"
  | "REPOSICION_SELLO"
  | "EXPORTACION";
/** Origen del USADO: DP (asistencia), CL (reposición sello), EXP (exportación). */
type UsadoOrigen = "" | "DP" | "CL" | "EXP";

interface LotRow {
  id: string;
  fechaRegistro: string;
  estado: LotState;
  codigoLote: string;
  naviera: string;
  patio: string;
  tipoSello: string;
  lote: string;
  secuenciaInicial: string;
  secuenciaFinal: string;
  textoPosterior: string;
  caja: number;
  bodega: string;
  /** Si estado DESPACHADO: datos del despacho (persona, solicitante, garita/depósito). */
  despachoPersona?: string;
  despachoSolicitadoPor?: string;
  despachoGaritaDeposito?: string;
}

interface SealStockRow {
  id: string;
  naviera: string;
  tipoSello: string;
  codigoSello: string;
  caja: number;
  actividad: SealActivity;
  fechaDespachoCaja: string;
  usuarioDespachoCaja: string;
  solicitadoPor: string;
  despachadoA: string;
  depositoDestino: string;
  contenedor: string;
  booking: string;
  fechaDespachoContenedor: string;
  danado: "SI" | "NO";
  inhabilitado: boolean;
  observacionInhabilitacion: string;
  usuarioInhabilitacion: string;
  patio: string;
  comentarios: string;
  /** Lote del cual proviene el codigo (despacho); vacio si alta manual. */
  sourceCodigoLote: string;
  /** Estado del contenedor respecto al patio (Fase 2). Cuando SALIO_PATIO se bloquea la edición. */
  estadoPatio?: "DENTRO_PATIO" | "SALIO_PATIO" | "";
  /** Estatus de gestión (Fase 2). Si no está definido se deriva de actividad/danado. */
  estatus?: SealEstatus;
  /** Origen del USADO: DP (asistencia), CL (reposición sello), EXP (exportación). */
  usadoOrigen?: UsadoOrigen;
  /** Texto descriptivo: "Sello devuelto" / "Sello no devuelto" / "". */
  selloDevueltoTxt?: string;
  /** Cliente registrado (auto desde ingreso exportación). */
  clienteFinal?: string;
  /** Texto adicional cuando el cliente se lo llevó. */
  clienteNotaSeLoLlevo?: string;
}

/** Mapea fila de stock a estatus visible (Fase 2). */
function deriveSealEstatus(row: SealStockRow): SealEstatus {
  if (row.estatus) return row.estatus;
  if (row.inhabilitado || row.danado === "SI" || row.actividad === "ROTO") {
    return "INHABILITADO";
  }
  if (row.actividad === "USADO") {
    if (row.usadoOrigen === "DP") return "ASISTENCIA";
    if (row.usadoOrigen === "CL") return "REPOSICION_SELLO";
    return "EXPORTACION";
  }
  return "HABILITADO";
}

const SEAL_ESTATUS_OPTIONS: { value: SealEstatus; label: string; color: string }[] = [
  { value: "HABILITADO", label: "Habilitado", color: "blue" },
  { value: "INHABILITADO", label: "Inhabilitado", color: "red" },
  { value: "ASISTENCIA", label: "Asistencia", color: "yellow" },
  { value: "REPOSICION_SELLO", label: "Reposición sello", color: "orange" },
  { value: "EXPORTACION", label: "Exportación", color: "green" }
];

function sealEstatusBadgeClass(e: SealEstatus): string {
  switch (e) {
    case "HABILITADO":
      return "info";
    case "INHABILITADO":
      return "warn";
    case "ASISTENCIA":
      return "yellow";
    case "REPOSICION_SELLO":
      return "orange";
    case "EXPORTACION":
      return "ok";
  }
}

/** Etiqueta de Actividad para tabla de stock (Libre, Dañado, Usado DP, Usado CL, Usado Expo). */
type SealActividadUI = "LIBRE" | "DANADO" | "USADO_DP" | "USADO_CL" | "USADO_EXP";

const SEAL_ACTIVIDAD_UI_OPTIONS: { value: SealActividadUI; label: string }[] = [
  { value: "LIBRE", label: "Libre" },
  { value: "DANADO", label: "Dañado" },
  { value: "USADO_DP", label: "Usado DP" },
  { value: "USADO_CL", label: "Usado CL" },
  { value: "USADO_EXP", label: "Usado Expo" }
];

function deriveSealActividadUI(row: SealStockRow): SealActividadUI {
  if (row.actividad === "ROTO" || row.danado === "SI" || row.inhabilitado) return "DANADO";
  if (row.actividad === "USADO") {
    if (row.usadoOrigen === "DP") return "USADO_DP";
    if (row.usadoOrigen === "CL") return "USADO_CL";
    return "USADO_EXP";
  }
  return "LIBRE";
}

function applySealActividadUI(row: SealStockRow, ui: SealActividadUI): void {
  switch (ui) {
    case "LIBRE":
      row.actividad = "LIBRE";
      row.danado = "NO";
      row.inhabilitado = false;
      row.usadoOrigen = "";
      row.estatus = "HABILITADO";
      break;
    case "DANADO":
      row.actividad = "ROTO";
      row.danado = "SI";
      row.inhabilitado = true;
      row.estatus = "INHABILITADO";
      break;
    case "USADO_DP":
      row.actividad = "USADO";
      row.danado = "NO";
      row.inhabilitado = false;
      row.usadoOrigen = "DP";
      row.estatus = "ASISTENCIA";
      break;
    case "USADO_CL":
      row.actividad = "USADO";
      row.danado = "NO";
      row.inhabilitado = false;
      row.usadoOrigen = "CL";
      row.estatus = "REPOSICION_SELLO";
      break;
    case "USADO_EXP":
      row.actividad = "USADO";
      row.danado = "NO";
      row.inhabilitado = false;
      row.usadoOrigen = "EXP";
      row.estatus = "EXPORTACION";
      break;
  }
}

type DevolucionTipoMov = "RECHAZO" | "DEVOLUCION" | "REP_INTERNA";
type DevolucionEscenario =
  | "RETORNO_PATIO"
  | "INSPECTOR_DESPACHO"
  | "SELLO_CONTENEDOR_ERRONEO"
  | "OTRO";

type DevolucionEstadoSinEntrega = "" | "MISSING" | "COBRO_AL_CLIENTE";
type DevolucionEstatusFisico = "" | "OPERATIVO" | "DAÑADO";

interface DevolucionRechazoReportRow {
  id: string;
  fechaRegistro: string;
  tipoMovimiento: DevolucionTipoMov;
  escenario: DevolucionEscenario;
  contenedor: string;
  naviera: string;
  deposito: string;
  booking: string;
  turno: string;
  tipoContenedor: string;
  fechaIngreso: string;
  fechaSalida: string;
  tipoSello: string;
  selloDevuelto: string;
  selloNuevo: string;
  cajaSelloDevuelto: string;
  cajaSelloNuevo: string;
  usuarioIngreso: string;
  motivo: string;
  inspector: string;
  comentario: string;
  regresaSelloFisico: boolean;
  /** Si regresa fisico: OPERATIVO o DAÑADO. */
  estatusSelloFisico: DevolucionEstatusFisico;
  /** Si no regresa fisico: MISSING o COBRO_AL_CLIENTE. */
  estadoSinEntregaFisica: DevolucionEstadoSinEntrega;
  reposicion: boolean;
  selloDanado: boolean;
  evidenciaDevuelto: string;
  evidenciaEnviado: string;
  evidenciaDevueltoDataUrl?: string;
  evidenciaEnviadoDataUrl?: string;
  /** SI / NO — regresa sello físico */
  regresaSelloTxt?: string;
  /** SI / NO APLICA — missing cuando no regresa */
  missingTxt?: string;
  turnoReposicion?: string;
  inspectorInternoSi?: boolean;
  inspectorInternoNombre?: string;
  repInternaEstado?: "CERRADO" | "ABIERTO" | "MANUAL" | "AUTO" | "";
  requiereReposicionRechazo?: boolean;
  /** Fecha en que el inspector registró el movimiento (reemplaza Fecha Salida en el reporte). */
  fechaInspeccion?: string;
  /** Mapa tipoSello -> código asignado en el evento (Ventolera / Plástico / Kit / Cable / Metal, etc.). */
  sellosPorTipo?: Record<string, string>;
  /** Sub-tipo cuando tipoMovimiento = REP_INTERNA: INTERNO o ASISTENCIA. */
  repInternaSubtipo?: "INTERNO" | "ASISTENCIA" | "";
  /** Rol de quien reporta el sello dañado: Inspector Interno, Inspector Externo, Chofer. */
  rolReporteDanado?: "INSPECTOR_INTERNO" | "INSPECTOR_EXTERNO" | "CHOFER" | "";
  /** Nombre escrito del usuario que reporta el sello dañado. */
  nombreReporteDanado?: string;
}

interface ExportTurnData {
  turno: string;
  /** Numero de contenedor asociado al turno (reporte naviero / stock). */
  codigoContenedor: string;
  estadoTurno: string;
  empresaTransporte: string;
  cedulaChofer: string;
  nombreChofer: string;
  placaVehiculo: string;
  lugarDestino: string;
  booking: string;
  cantidadContenedores: string;
  tipoContenedor: string;
  deposito: string;
  lineaNaviera: string;
  exportador: string;
  itinerario: string;
  motivo: string;
  codigoNave: string;
  producto: string;
  comodity: string;
  observacionesIngreso: string;
}

interface ExportIngresoRegistroRow {
  id: string;
  origen: "TURNO" | "MANUAL";
  turno: string;
  cliente: string;
  nombreChofer: string;
  placaVehiculo: string;
  patio: string;
  empresaTransporte: string;
  naviera: string;
  booking: string;
  codigoRfs: string;
  fechaIngreso: string;
  contenedor: string;
}

interface ExportSalidaRow {
  id: string;
  eir: string;
  cliente: string;
  patio: string;
  usuarioIngreso: string;
  nombreChofer: string;
  cedulaChofer: string;
  placaVehiculo: string;
  booking: string;
  contenedor: string;
  codigoRfs: string;
  naviera: string;
  eirInspeccion: string;
  fechaIngreso: string;
  fechaIngresoPortero: string;
}

type ExportSealTipo = "VENTOLERA" | "KIT DE SEGURIDAD" | "CABLE" | "PLASTICO" | "";

interface ExportSealFormRow {
  id: string;
  naviera: string;
  tipoSello: ExportSealTipo;
  sello: string;
  caja: string;
  /** Tipos aleatorios (todo excepto VENTOLERA): clics en Regenerar (max 3). */
  randomRegenerateCount: number;
}

interface NavieroReportRow {
  id: string;
  turno: string;
  fechaHoraTurno: string;
  patio: string;
  contenedor: string;
  naviera: string;
  codigoRfs: string;
  fechaRegistroDms: string;
  fechaIngreso: string;
  diasEstadia: string;
  fechaSalida: string;
  booking: string;
  cliente: string;
  inspector: string;
  operacion: string;
  nombreChofer: string;
  placaVehiculo: string;
  fechaDespacho: string;
  despachador: string;
  buqueNave: string;
  viaje: string;
  ediEnviado: string;
  fechaEnvioEdi: string;
  motivoInOut: string;
  sellos: string;
  eirReferencial: string;
  fechaIngresoPorteria: string;
  tipoContenedor: string;
  selloVentolera: string;
  selloVentolera1: string;
  selloVentolera2: string;
  selloVentolera3: string;
  selloPlastico: string;
  selloKitSeguridad: string;
  selloCable: string;
  selloMetal: string;
  numCajaSellos: string;
  selloNuevo: string;
  selloDevuelto: string;
  observaciones?: string;
}

const menuOptionsFlat = [
  "Carga de Caja de Lotes de Sellos",
  "Reporte de Stock Sellos y Precintos",
  "Catalogos para sellos",
  "Registrar Rechazo o Devolucion de Sellos/Precinto",
  "Registrar Sello/Precinto individual",
  "Reporte de rechazo o devolucion de Sellos/Precinto",
  "Reporte de sellos Navieros"
] as const;

const lots: LotRow[] = [];

interface CargaFilterState {
  desde: string;
  hasta: string;
  naviera: string;
  tipoPatio: string;
  tipoSello: string;
  estado: LotState | "";
  codigoLote: string;
}

let cargaFilterState: CargaFilterState = {
  desde: "",
  hasta: "",
  naviera: "",
  tipoPatio: "",
  tipoSello: "",
  estado: "",
  codigoLote: ""
};

let filteredLots: LotRow[] = [];
let selectedLotIds = new Set<string>();
let previewRows: LotRow[] = [];
let previewSourceFileName = "";
let editingLotId: string | null = null;
let currentScreen: ScreenKey = "carga";
let isMenuCollapsed = false;
const sealStockRows: SealStockRow[] = [];
let filteredSealRows: SealStockRow[] = [];
let reportPage = 1;
const reportPageSize = 20;
let cargaPage = 1;
const cargaPageSize = 20;

function clampCargaPage(): void {
  const totalPages = Math.max(1, Math.ceil(filteredLots.length / cargaPageSize));
  if (cargaPage > totalPages) cargaPage = totalPages;
  if (cargaPage < 1) cargaPage = 1;
}

/** Paginacion compacta: 1–4, …, ultima; si la pagina actual esta en el medio, se muestra entre … . */
function buildCompactPageButtonsHtml(
  totalPages: number,
  currentPage: number,
  dataAttr: "data-carga-page" | "data-report-page"
): string {
  const pageBtn = (p: number) =>
    `<button type="button" class="btn small ${p === currentPage ? "secondary" : ""}" ${dataAttr}="${p}">${p}</button>`;
  const ell = '<span class="pagination-ellipsis" aria-hidden="true">…</span>';

  if (totalPages <= 5) {
    return Array.from({ length: totalPages }, (_, i) => pageBtn(i + 1)).join("");
  }

  const head = (): string[] => {
    const h: string[] = [];
    for (let p = 1; p <= 4; p += 1) h.push(pageBtn(p));
    return h;
  };

  if (currentPage <= 4 || currentPage >= totalPages) {
    return [...head(), ell, pageBtn(totalPages)].join("");
  }

  return [...head(), ell, pageBtn(currentPage), ell, pageBtn(totalPages)].join("");
}

const navierasManual = ["ONE", "SEABOARD"];
const patiosManual = ["RFS 1", "RFS 3"];
const patioTransferOptions = ["RFS 1", "RFS 3"];
const navieroSelloTipoOpciones = [
  "VENTOLERA",
  "VENTOLERA 1",
  "VENTOLERA 2",
  "VENTOLERA 3",
  "PLASTICO",
  "KIT DE SEGURIDAD",
  "CABLE",
  "METAL"
] as const;

const sealTypes = Array.from(
  new Set<string>(["KIT DE SEGURIDAD", "VENTOLERA", "CABLE", "PLASTICO", ...navieroSelloTipoOpciones])
);

const devolucionMotivoOpciones = [
  "Cancelacion de booking",
  "Cliente cancela",
  "Contenedor no conforme",
  "Dañado en fabrica",
  "Dañado en operacion",
  "Error de asignacion",
  "Devuelto sin uso",
  "Otro"
];

const inspectorClienteOpciones = [
  "PATITO S.A.",
  "JUAN",
  "PEREZ",
  "MACIAS",
  "INSPECTOR EXTERNO",
  "ENTREGA TRANSPORTISTA"
];

const usuarioRegistroOpciones = ["JUAN", "PEREZ", "MACIAS"];

type CatalogTipo = "MOTIVO" | "INSPECTOR_INTERNO" | "USUARIO_REGISTRA";

interface CatalogItem {
  id: string;
  tipo: CatalogTipo;
  nombre: string;
}

const catalogItems: CatalogItem[] = [];

const catalogInspectorInternoSeed = ["JUAN", "PEREZ", "MACIAS", "ROBERTO SILVA"];

function seedCatalogIfEmpty(): void {
  if (catalogItems.length > 0) return;
  devolucionMotivoOpciones.forEach((nombre) => {
    catalogItems.push({ id: crypto.randomUUID(), tipo: "MOTIVO", nombre });
  });
  catalogInspectorInternoSeed.forEach((nombre) => {
    catalogItems.push({ id: crypto.randomUUID(), tipo: "INSPECTOR_INTERNO", nombre });
  });
  usuarioRegistroOpciones.forEach((nombre) => {
    catalogItems.push({ id: crypto.randomUUID(), tipo: "USUARIO_REGISTRA", nombre });
  });
}

const NAVIERO_SELLO_COLUMN_KEYS = [
  "selloVentolera",
  "selloVentolera1",
  "selloVentolera2",
  "selloVentolera3",
  "selloPlastico",
  "selloKitSeguridad",
  "selloCable",
  "selloMetal"
] as const;

type NavieroSelloColumnKey = (typeof NAVIERO_SELLO_COLUMN_KEYS)[number];

function normalizeSealTipo(t: string): string {
  return t.replace(/\s+/g, " ").trim().toUpperCase();
}

function sameSealTipo(a: string, b: string): boolean {
  return normalizeSealTipo(a) === normalizeSealTipo(b);
}

function navieroColumnKeyForTipo(tipoSello: string): NavieroSelloColumnKey | null {
  const t = normalizeSealTipo(tipoSello);
  const map: Record<string, NavieroSelloColumnKey> = {
    VENTOLERA: "selloVentolera",
    "VENTOLERA 1": "selloVentolera1",
    "VENTOLERA1": "selloVentolera1",
    "VENTOLERA 2": "selloVentolera2",
    "VENTOLERA2": "selloVentolera2",
    "VENTOLERA 3": "selloVentolera3",
    "VENTOLERA3": "selloVentolera3",
    PLASTICO: "selloPlastico",
    "KIT DE SEGURIDAD": "selloKitSeguridad",
    CABLE: "selloCable",
    METAL: "selloMetal"
  };
  return map[t] ?? null;
}

function emptyNavieroSelloColumns(): Pick<
  NavieroReportRow,
  | "selloVentolera"
  | "selloVentolera1"
  | "selloVentolera2"
  | "selloVentolera3"
  | "selloPlastico"
  | "selloKitSeguridad"
  | "selloCable"
  | "selloMetal"
  | "numCajaSellos"
> {
  return {
    selloVentolera: "",
    selloVentolera1: "",
    selloVentolera2: "",
    selloVentolera3: "",
    selloPlastico: "",
    selloKitSeguridad: "",
    selloCable: "",
    selloMetal: "",
    numCajaSellos: ""
  };
}

function assignSealCodeToNavieroColumn(nv: NavieroReportRow, tipoSello: string, codigo: string, cajaNum?: number): void {
  const key = navieroColumnKeyForTipo(tipoSello);
  if (key && codigo) (nv as unknown as Record<string, string>)[key] = codigo;
  if (cajaNum != null && !Number.isNaN(cajaNum)) {
    const s = String(cajaNum);
    nv.numCajaSellos = nv.numCajaSellos ? `${nv.numCajaSellos}, ${s}` : s;
  }
}

function appendNavieroCaja(nv: NavieroReportRow, cajaNum: number | undefined): void {
  if (cajaNum == null || Number.isNaN(cajaNum)) return;
  const s = String(cajaNum);
  nv.numCajaSellos = nv.numCajaSellos ? `${nv.numCajaSellos}, ${s}` : s;
}

/** Varias filas VENTOLERA en exportacion -> columnas Ventolera, Ventolera 1, 2, 3. */
function assignExportSealsToNavieroColumns(nv: NavieroReportRow, rows: ExportSealFormRow[]): void {
  let ventIdx = 0;
  const ventKeys: NavieroSelloColumnKey[] = [
    "selloVentolera",
    "selloVentolera1",
    "selloVentolera2",
    "selloVentolera3"
  ];
  rows.forEach((er) => {
    if (!er.sello) return;
    const st = sealStockRows.find((s) => s.codigoSello === er.sello);
    const rawTipo = st?.tipoSello || er.tipoSello;
    if (normalizeSealTipo(er.tipoSello) === "VENTOLERA") {
      const k = ventKeys[Math.min(ventIdx, ventKeys.length - 1)];
      (nv as unknown as Record<string, string>)[k] = er.sello;
      ventIdx += 1;
      appendNavieroCaja(nv, st?.caja);
    } else {
      assignSealCodeToNavieroColumn(nv, rawTipo, er.sello, st?.caja);
    }
  });
}

function rebuildNavieroSellosList(nv: NavieroReportRow): void {
  const parts = [
    nv.selloVentolera,
    nv.selloVentolera1,
    nv.selloVentolera2,
    nv.selloVentolera3,
    nv.selloPlastico,
    nv.selloKitSeguridad,
    nv.selloCable,
    nv.selloMetal
  ]
    .map((p) => p.trim())
    .filter(Boolean);
  nv.sellos = [...new Set(parts)].join(", ");
}

function swapNavieroSealInRow(nv: NavieroReportRow, tipoSello: string, oldCode: string, newCode: string): void {
  const key = navieroColumnKeyForTipo(tipoSello);
  if (key && nv[key] === oldCode) {
    (nv as unknown as Record<string, string>)[key] = newCode;
  } else {
    for (const k of NAVIERO_SELLO_COLUMN_KEYS) {
      if (nv[k] === oldCode) {
        (nv as unknown as Record<string, string>)[k] = newCode;
        break;
      }
    }
  }
  const parts = (nv.sellos || "")
    .split(",")
    .map((p) => p.trim())
    .filter(Boolean);
  const idx = parts.indexOf(oldCode);
  if (idx >= 0) parts[idx] = newCode;
  else if (!parts.includes(newCode)) parts.push(newCode);
  nv.sellos = parts.join(", ");
}

let devolucionDialogAbort: AbortController | null = null;

function normalizeNavieraDevolucion(nav: string): string {
  return nav.trim().toUpperCase();
}

/** ONE -> Kit seguridad asignado; SEABOARD -> Cable asignado (reporte naviero). */
function devolucionSelloTipoObligatorioNaviera(naviera: string): "KIT DE SEGURIDAD" | "CABLE" | null {
  const n = normalizeNavieraDevolucion(naviera);
  if (n === "ONE") return "KIT DE SEGURIDAD";
  if (n === "SEABOARD") return "CABLE";
  return null;
}

function codigoSelloAsignadoNaviero(nvRow: NavieroReportRow, tipo: "KIT DE SEGURIDAD" | "CABLE"): string {
  const raw = tipo === "KIT DE SEGURIDAD" ? nvRow.selloKitSeguridad : nvRow.selloCable;
  return (raw || "").trim();
}

/** Codigo USADO unico derivado del contenedor y del reporte naviero (export / sellos asignados). */
function resolveDevolucionSelloUsadoCode(
  mov: DevolucionTipoMov | "",
  contenedor: string,
  rechazoVieneContenedor: boolean
): string {
  if (!contenedor || (mov === "RECHAZO" && !rechazoVieneContenedor)) return "";
  const nvRow = navieroReportRows.find((r) => r.contenedor === contenedor);
  const naviera = nvRow?.naviera || "";
  let list = sealStockRows.filter((s) => s.actividad === "USADO");
  if (mov === "DEVOLUCION" || (mov === "RECHAZO" && rechazoVieneContenedor)) {
    list = list.filter((s) => s.contenedor === contenedor);
  }
  const ruleTipo = devolucionSelloTipoObligatorioNaviera(naviera);
  if (ruleTipo && nvRow) {
    const asignado = codigoSelloAsignadoNaviero(nvRow, ruleTipo);
    if (asignado) {
      const exact = list.find((s) => s.codigoSello === asignado);
      if (exact) return asignado;
    }
    list = list.filter((s) => sameSealTipo(s.tipoSello, ruleTipo));
  }
  list.sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
  return list[0]?.codigoSello || "";
}

function applyDevolucionTipoSelloNavieraLock(): void {
  const navInp = document.querySelector<HTMLInputElement>("#devNaviera");
  const tipoSel = document.querySelector<HTMLSelectElement>("#devTipoSello");
  if (!tipoSel) return;
  const reposicion = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
  if (!reposicion) {
    tipoSel.disabled = false;
    return;
  }
  const rule = devolucionSelloTipoObligatorioNaviera(navInp?.value || "");
  if (rule) {
    tipoSel.value = rule;
    tipoSel.disabled = true;
  } else {
    tipoSel.disabled = false;
  }
}

function applyToggleButtonsState(
  selector: string,
  activeValue: string,
  attrName: "data-dev-regresa" | "data-dev-reposicion" | "data-dev-insp-int" | "data-dev-rechazo-repos" | "data-dev-repint"
): void {
  document.querySelectorAll<HTMLButtonElement>(selector).forEach((b) => {
    const on = (b.getAttribute(attrName) || "") === activeValue;
    b.classList.toggle("secondary", on);
  });
}

function applyDevolucionReposicionUi(): void {
  const reposicion = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
  const dep = document.querySelector<HTMLElement>("#devWrapReposicionDependiente");
  const fotoEnvWrap = document.querySelector<HTMLElement>("#devFotoEnviadoWrap");
  const wrapTurn = document.querySelector<HTMLElement>("#devWrapTurnoExport");
  const lblEnv = document.querySelector<HTMLElement>("#devLabelFotoEnviadoText");
  const showReposicionBloques = reposicion;
  if (dep) dep.hidden = !showReposicionBloques;
  if (fotoEnvWrap) fotoEnvWrap.hidden = !showReposicionBloques;
  if (wrapTurn) {
    wrapTurn.hidden = !showReposicionBloques;
    const selTurn = document.querySelector<HTMLSelectElement>("#devTurnoExport");
    if (wrapTurn.hidden) {
      if (selTurn) selTurn.value = "";
    } else {
      refreshDevTurnoExportSelect();
    }
  }
  if (lblEnv) {
    lblEnv.textContent = reposicion
      ? "Foto evidencia del sello nuevo (obligatoria si hay reposicion)"
      : "Foto evidencia sello enviado / nuevo";
  }
  if (!reposicion) {
    const tipo = document.querySelector<HTMLSelectElement>("#devTipoSello");
    const nuevoM = document.querySelector<HTMLInputElement>("#devSelloNuevoManual");
    const nuevoR = document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo");
    const cajaH = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
    if (tipo) {
      tipo.value = "";
      tipo.disabled = false;
    }
    if (nuevoM) nuevoM.value = "";
    if (nuevoR) nuevoR.value = "";
    if (cajaH) cajaH.value = "";
  } else {
    applyDevolucionTipoSelloNavieraLock();
  }
}

function applyDevolucionRegresaUi(): void {
  const reg = document.querySelector<HTMLInputElement>("#devRegresaFisico");
  const wrapEstatus = document.querySelector<HTMLElement>("#devWrapEstatusFisico");
  const wrapRepTog = document.querySelector<HTMLElement>("#devWrapReposicionToggle");
  const wrapMissing = document.querySelector<HTMLElement>("#devWrapMissingSolo");
  const hidEstadoSinEntrega = document.querySelector<HTMLInputElement>("#devEstadoSinEntrega");
  const msg = document.querySelector<HTMLElement>("#devMsgNoDevuelto");
  const lblSpan = document.querySelector<HTMLElement>("#devLabelFotoDevueltoText");
  if (!reg) return;
  if (reg.value === "NO") {
    wrapEstatus?.setAttribute("hidden", "");
    wrapRepTog?.setAttribute("hidden", "");
    wrapMissing?.removeAttribute("hidden");
    if (hidEstadoSinEntrega) hidEstadoSinEntrega.value = "MISSING";
    msg?.removeAttribute("hidden");
    if (lblSpan) lblSpan.textContent = "Foto evidencia (opcional; si no adjunta, se guarda sello no devuelto)";
    const rep = document.querySelector<HTMLInputElement>("#devReposicion");
    if (rep) rep.value = "NO";
    applyToggleButtonsState('button[data-dev-reposicion]', "NO", "data-dev-reposicion");
    applyDevolucionReposicionUi();
  } else {
    wrapEstatus?.removeAttribute("hidden");
    wrapRepTog?.removeAttribute("hidden");
    wrapMissing?.setAttribute("hidden", "");
    if (hidEstadoSinEntrega) hidEstadoSinEntrega.value = "";
    applyDevolucionReposicionUi();
    msg?.setAttribute("hidden", "");
    if (lblSpan) lblSpan.textContent = "Foto evidencia del sello devuelto (obligatoria si regresa el sello)";
    tryApplyDevolucionTurnoAutoFill();
  }
  applyDevolucionInspectorInternoUi();
}

function applyDevolucionInspectorInternoUi(): void {
  const si = (document.querySelector<HTMLInputElement>("#devInspectorInternoSi")?.value || "NO") === "SI";
  document.querySelector<HTMLElement>("#devWrapInspectorInternoNombre")?.toggleAttribute("hidden", !si);
  document.querySelector<HTMLElement>("#devWrapInspectorNombreManual")?.toggleAttribute("hidden", si);
}

function applyDevolucionRechazoReposUi(): void {
  const rep = (document.querySelector<HTMLInputElement>("#devRechazoReposicion")?.value || "NO") === "SI";
  document.querySelector<HTMLElement>("#devRechazoReposDependiente")?.toggleAttribute("hidden", !rep);
}

function applyDevolucionLayoutFromDom(): void {
  const mov = (document.querySelector<HTMLInputElement>("#devTipoMovHidden")?.value || "") as DevolucionTipoMov | "";
  const fieldset = document.querySelector<HTMLFieldSetElement>("#devFormFieldset");
  const bloqueCont = document.querySelector<HTMLElement>("#devBloqueContenedorNaviero");
  const secD = document.querySelector<HTMLElement>("#devSecDevolucion");
  const secR = document.querySelector<HTMLElement>("#devSecRechazo");
  const secRep = document.querySelector<HTMLElement>("#devSecRepInterna");
  const repEstBlock = document.querySelector<HTMLElement>("#devRepIntEstadoBlock");

  if (fieldset) fieldset.disabled = !mov;

  if (!mov) {
    bloqueCont?.setAttribute("hidden", "");
    secD?.setAttribute("hidden", "");
    secR?.setAttribute("hidden", "");
    secRep?.setAttribute("hidden", "");
    repEstBlock?.setAttribute("hidden", "");
    return;
  }

  bloqueCont?.removeAttribute("hidden");
  secD?.toggleAttribute("hidden", mov !== "DEVOLUCION");
  secR?.toggleAttribute("hidden", mov !== "RECHAZO");
  secRep?.setAttribute("hidden", "");
  repEstBlock?.setAttribute("hidden", "");
}

function refreshDevolucionNavieroDerivedFields(): void {
  const selloInp = document.querySelector<HTMLInputElement>("#devSelloUsado");
  const tipoSel = document.querySelector<HTMLSelectElement>("#devTipoSello");
  const clienteInp = document.querySelector<HTMLInputElement>("#devCliente");
  const bookingInp = document.querySelector<HTMLInputElement>("#devBooking");
  const mov = (document.querySelector<HTMLInputElement>("#devTipoMovHidden")?.value || "") as DevolucionTipoMov | "";
  const contenedor = (document.querySelector<HTMLSelectElement>("#devContenedor")?.value || "").trim();
  const rechazoViene = mov !== "RECHAZO" || contenedor.length > 0;

  const nvRow = contenedor ? navieroUltimoPorContenedor(contenedor) : undefined;
  if (clienteInp) clienteInp.value = nvRow?.cliente || "";
  if (bookingInp) bookingInp.value = nvRow?.booking || "";

  if (!selloInp || !tipoSel) return;
  applyDevolucionTipoSelloNavieraLock();
  const code = resolveDevolucionSelloUsadoCode(mov, contenedor, rechazoViene);
  selloInp.value = code;
  const tipo = tipoSel.value.trim();
  const reposicion = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
  if (reposicion && code && tipo) syncDevolucionNuevoSelloUi(tipo, code);
  applyDevolucionReposicionUi();
  tryApplyDevolucionTurnoAutoFill();
}

function bindDevolucionDialogEvents(): void {
  devolucionDialogAbort?.abort();
  devolucionDialogAbort = new AbortController();
  const { signal } = devolucionDialogAbort;
  const dlg = document.querySelector("#devolucionRechazoDialog");
  if (!dlg) return;

  dlg.addEventListener(
    "change",
    (e) => {
      const t = e.target as HTMLElement;
      if (t.id === "devInspectorInternoNombre") applyDevolucionInspectorInternoUi();
      if (t.id === "devTipoSello") {
        if ((document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") !== "SI") return;
        const tipo = (t as HTMLSelectElement).value;
        const cod = document.querySelector<HTMLInputElement>("#devSelloUsado")?.value.trim() || "";
        if (tipo && cod) syncDevolucionNuevoSelloUi(tipo, cod);
        paintDevolucionNuevoSelloSuggest();
      }
      if (t.id === "devTurnoExport") {
        tryApplyDevolucionTurnoAutoFill();
      }
      if (t.id === "devContenedor") {
        refreshDevolucionNavieroDerivedFields();
      }
      if (t.id === "devRechazoBooking") {
        const b = (t as HTMLSelectElement).value.trim();
        const nv = navieroUltimoPorBooking(b);
        const code = primerSelloDesdeNavieroSelloNuevo(nv);
        const disp = document.querySelector<HTMLInputElement>("#devRechazoSelloNuevoDisplay");
        const hid = document.querySelector<HTMLInputElement>("#devRechazoSelloNuevoCodigoHidden");
        if (disp) disp.value = code;
        if (hid) hid.value = code;
      }
    },
    { signal }
  );

  document.querySelectorAll<HTMLButtonElement>('button[data-dev-regresa]').forEach((btn) => {
    btn.addEventListener(
      "click",
      () => {
        const val = (btn.getAttribute("data-dev-regresa") || "NO") as "SI" | "NO";
        const hid = document.querySelector<HTMLInputElement>("#devRegresaFisico");
        if (hid) hid.value = val;
        applyToggleButtonsState('button[data-dev-regresa]', val, "data-dev-regresa");
        applyDevolucionRegresaUi();
      },
      { signal }
    );
  });
  document.querySelectorAll<HTMLButtonElement>('button[data-dev-reposicion]').forEach((btn) => {
    btn.addEventListener(
      "click",
      () => {
        const val = (btn.getAttribute("data-dev-reposicion") || "NO") as "SI" | "NO";
        const hid = document.querySelector<HTMLInputElement>("#devReposicion");
        if (hid) hid.value = val;
        applyToggleButtonsState('button[data-dev-reposicion]', val, "data-dev-reposicion");
        applyDevolucionReposicionUi();
        const codInp = document.querySelector<HTMLInputElement>("#devSelloUsado")?.value.trim() || "";
        const tipoInp = document.querySelector<HTMLSelectElement>("#devTipoSello")?.value.trim() || "";
        if (val === "SI" && codInp && tipoInp) syncDevolucionNuevoSelloUi(tipoInp, codInp);
        paintDevolucionNuevoSelloSuggest();
        tryApplyDevolucionTurnoAutoFill();
      },
      { signal }
    );
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-dev-insp-int]").forEach((btn) => {
    btn.addEventListener(
      "click",
      () => {
        const val = (btn.getAttribute("data-dev-insp-int") || "NO") as "SI" | "NO";
        const hid = document.querySelector<HTMLInputElement>("#devInspectorInternoSi");
        if (hid) hid.value = val;
        applyToggleButtonsState("button[data-dev-insp-int]", val, "data-dev-insp-int");
        applyDevolucionInspectorInternoUi();
      },
      { signal }
    );
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-dev-rechazo-repos]").forEach((btn) => {
    btn.addEventListener(
      "click",
      () => {
        const val = (btn.getAttribute("data-dev-rechazo-repos") || "NO") as "SI" | "NO";
        const hid = document.querySelector<HTMLInputElement>("#devRechazoReposicion");
        if (hid) hid.value = val;
        applyToggleButtonsState("button[data-dev-rechazo-repos]", val, "data-dev-rechazo-repos");
        applyDevolucionRechazoReposUi();
      },
      { signal }
    );
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-dev-repint]").forEach((btn) => {
    btn.addEventListener(
      "click",
      () => {
        const val = (btn.getAttribute("data-dev-repint") || "") as "CERRADO" | "ABIERTO";
        const hid = document.querySelector<HTMLInputElement>("#devRepIntEstado");
        if (hid) hid.value = val;
        applyToggleButtonsState("button[data-dev-repint]", val, "data-dev-repint");
      },
      { signal }
    );
  });

  const nuevoInp = document.querySelector<HTMLInputElement>("#devSelloNuevoManual");
  const nuevoUl = document.querySelector<HTMLUListElement>("#devSelloNuevoManualSuggest");

  const paintDevolucionNuevoSelloSuggest = (): void => {
    if (!nuevoInp || !nuevoUl) return;
    const reposicion = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
    if (!reposicion) {
      nuevoUl.hidden = true;
      return;
    }
    const tipo = document.querySelector<HTMLSelectElement>("#devTipoSello")?.value.trim() || "";
    if (!tipo || !isDevolucionManualTipo(tipo)) {
      nuevoUl.hidden = true;
      return;
    }
    const q = nuevoInp.value.trim().toLowerCase();
    const codUsado = document.querySelector<HTMLInputElement>("#devSelloUsado")?.value.trim() || "";
    const oldSt = sealStockRows.find((s) => s.codigoSello === codUsado);
    const opts = getLibreManualSealsForDevolucionTipo(tipo, oldSt?.naviera || "");
    const filtered = !q
      ? opts.slice(0, 60)
      : opts.filter(
          (s) =>
            s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)
        ).slice(0, 60);
    nuevoUl.innerHTML = filtered
      .map(
        (s) =>
          `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`
      )
      .join("");
    nuevoUl.hidden = filtered.length === 0;
  };

  if (nuevoUl && nuevoInp) {
    nuevoUl.addEventListener(
      "mousedown",
      (e) => {
        const li = (e.target as HTMLElement).closest("li[data-code]");
        if (!li || !nuevoUl.contains(li)) return;
        e.preventDefault();
        nuevoInp.value = li.getAttribute("data-code") || "";
        const ch = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
        if (ch) ch.value = li.getAttribute("data-caja") || "";
        nuevoUl.hidden = true;
      },
      { signal }
    );
    nuevoInp.addEventListener("input", paintDevolucionNuevoSelloSuggest, { signal });
    nuevoInp.addEventListener("focus", paintDevolucionNuevoSelloSuggest, { signal });
    nuevoInp.addEventListener(
      "blur",
      () => {
        window.setTimeout(() => {
          nuevoUl.hidden = true;
        }, 200);
      },
      { signal }
    );
  }

  applyDevolucionLayoutFromDom();
  applyToggleButtonsState('button[data-dev-regresa]', "SI", "data-dev-regresa");
  applyToggleButtonsState('button[data-dev-reposicion]', "NO", "data-dev-reposicion");
  applyToggleButtonsState("button[data-dev-insp-int]", "NO", "data-dev-insp-int");
  applyToggleButtonsState("button[data-dev-rechazo-repos]", "NO", "data-dev-rechazo-repos");
  applyToggleButtonsState("button[data-dev-repint]", "CERRADO", "data-dev-repint");
  const repEst = document.querySelector<HTMLInputElement>("#devRepIntEstado");
  if (repEst && !repEst.value) repEst.value = "CERRADO";
  applyDevolucionRegresaUi();
  applyDevolucionReposicionUi();
  applyDevolucionInspectorInternoUi();
  applyDevolucionRechazoReposUi();
  refreshDevolucionNavieroDerivedFields();
  paintDevolucionNuevoSelloSuggest();
}

function isDevolucionRandomTipo(tipo: string): boolean {
  const t = normalizeSealTipo(tipo);
  return t === "PLASTICO" || t === "CABLE" || t === "METAL";
}

function isDevolucionManualTipo(tipo: string): boolean {
  return !isDevolucionRandomTipo(tipo);
}

function getLibreManualSealsForDevolucionTipo(tipo: string, navieraFilter = ""): SealStockRow[] {
  const navN = normalizeNavieraName(navieraFilter);
  return sealStockRows
    .filter(
      (s) =>
        s.actividad === "LIBRE" &&
        isDevolucionManualTipo(s.tipoSello) &&
        sameSealTipo(s.tipoSello, tipo) &&
        (!navN || normalizeNavieraName(s.naviera) === navN)
    )
    .sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
}

function pickRandomLibreByTipoMatch(tipo: string, excludeCodes: Set<string>): SealStockRow | null {
  const candidates = sealStockRows.filter(
    (s) => s.actividad === "LIBRE" && sameSealTipo(s.tipoSello, tipo) && !excludeCodes.has(s.codigoSello)
  );
  if (candidates.length === 0) return null;
  return candidates[Math.floor(Math.random() * candidates.length)];
}

function pickRandomLibreByTipoMatchNaviera(
  tipo: string,
  excludeCodes: Set<string>,
  navieraNorm: string
): SealStockRow | null {
  const n = normalizeNavieraName(navieraNorm);
  const candidates = sealStockRows.filter(
    (s) =>
      s.actividad === "LIBRE" &&
      sameSealTipo(s.tipoSello, tipo) &&
      !excludeCodes.has(s.codigoSello) &&
      (!n || normalizeNavieraName(s.naviera) === n)
  );
  if (candidates.length === 0) return null;
  return candidates[Math.floor(Math.random() * candidates.length)];
}

function sealCodeAppearsInNavieroRow(nv: NavieroReportRow, code: string): boolean {
  const c = code.trim();
  if (!c) return false;
  for (const k of NAVIERO_SELLO_COLUMN_KEYS) {
    if ((nv[k] || "").trim() === c) return true;
  }
  return (nv.sellos || "")
    .split(",")
    .map((p) => p.trim())
    .filter(Boolean)
    .includes(c);
}

function navieroReportRowsContainingSealCode(code: string): NavieroReportRow[] {
  if (!code.trim()) return [];
  return navieroReportRows.filter((nv) => sealCodeAppearsInNavieroRow(nv, code));
}

function navieroUltimoPorContenedor(contenedor: string): NavieroReportRow | undefined {
  const rows = navieroReportRows.filter((r) => r.contenedor === contenedor);
  return rows.length ? rows[rows.length - 1] : undefined;
}

function navieroUltimoPorBooking(booking: string): NavieroReportRow | undefined {
  const rows = navieroReportRows.filter((r) => r.booking === booking);
  return rows.length ? rows[rows.length - 1] : undefined;
}

function primerSelloDesdeNavieroSelloNuevo(nv: NavieroReportRow | undefined): string {
  if (!nv) return "";
  const sn = (nv.selloNuevo || "").trim();
  if (!sn) return "";
  return sn.split(/[,;]/).map((s) => s.trim()).filter(Boolean)[0] || "";
}

function refreshDevTurnoExportSelect(): void {
  const selTurno = document.querySelector<HTMLSelectElement>("#devTurnoExport");
  if (!selTurno) return;
  const keep = selTurno.value;
  selTurno.innerHTML = '<option value="">Seleccione turno (ingreso exportación)...</option>';
  exportIngresoRows.forEach((ing) => {
    const o = document.createElement("option");
    o.value = ing.id;
    o.textContent = `${ing.turno} — ${ing.booking} / ${ing.contenedor}`;
    selTurno.appendChild(o);
  });
  if (keep && exportIngresoRows.some((x) => x.id === keep)) selTurno.value = keep;
}

function tryApplyDevolucionTurnoAutoFill(): void {
  const regresa = (document.querySelector<HTMLInputElement>("#devRegresaFisico")?.value || "NO") === "SI";
  if (!regresa) return;
  const repos = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
  if (!repos) return;
  const turnIngresoId = document.querySelector<HTMLSelectElement>("#devTurnoExport")?.value.trim() || "";
  if (!turnIngresoId) return;
  const ing = exportIngresoRows.find((r) => r.id === turnIngresoId);
  const nv =
    ing &&
    navieroReportRows
      .filter((r) => r.contenedor === ing.contenedor && r.booking === ing.booking)
      .slice(-1)[0];
  const codUsado = document.querySelector<HTMLInputElement>("#devSelloUsado")?.value.trim() || "";
  const oldSeal = sealStockRows.find((s) => s.codigoSello === codUsado);
  if (!ing || !nv || !oldSeal) return;

  applyDevolucionTipoSelloNavieraLock();
  const tipoSel = document.querySelector<HTMLSelectElement>("#devTipoSello");
  const tipoEfectivo =
    tipoSel && !tipoSel.disabled && tipoSel.value.trim()
      ? tipoSel.value.trim()
      : oldSeal.tipoSello;
  if (tipoSel && !tipoSel.disabled) tipoSel.value = oldSeal.tipoSello;
  applyDevolucionTipoSelloNavieraLock();
  const tipoFinal = (document.querySelector<HTMLSelectElement>("#devTipoSello")?.value || "").trim() || tipoEfectivo;

  const exclude = new Set([codUsado].filter(Boolean));
  const pick = pickRandomLibreByTipoMatchNaviera(tipoFinal, exclude, oldSeal.naviera);
  devolucionNuevoRandomRegens = 0;
  const inputReadonly = document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo");
  const inputManual = document.querySelector<HTMLInputElement>("#devSelloNuevoManual");
  const cajaH = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
  const btnRegen = document.querySelector<HTMLButtonElement>("#devRegenerarNuevo");
  if (!pick) {
    if (inputManual) inputManual.value = "";
    if (inputReadonly) inputReadonly.value = "";
    if (cajaH) cajaH.value = "";
    return;
  }
  if (isDevolucionRandomTipo(tipoFinal)) {
    if (inputReadonly) inputReadonly.value = pick.codigoSello;
    if (inputManual) inputManual.value = "";
    if (cajaH) cajaH.value = String(pick.caja);
    if (btnRegen) btnRegen.disabled = false;
  } else {
    if (inputManual) inputManual.value = pick.codigoSello;
    if (inputReadonly) inputReadonly.value = "";
    if (cajaH) cajaH.value = String(pick.caja);
  }
  syncDevolucionNuevoSelloUi(tipoFinal, codUsado);
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function readFileAsDataUrl(file: File): Promise<string> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(String(reader.result));
    reader.onerror = () => reject(new Error("FILE_READ_ERROR"));
    reader.readAsDataURL(file);
  });
}

function downloadCatalogPlantilla(nombreArchivo: string): void {
  exportAoaToExcel([["nombre"], ["Registro de ejemplo"]], nombreArchivo, "Catalogo");
}

async function importCatalogFromExcelFile(file: File, tipo: CatalogTipo): Promise<void> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws) throw new Error("EMPTY");
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: "" });
  if (rows.length === 0) return;
  const firstRow = rows[0];
  const nombreCol =
    Object.keys(firstRow).find((k) => normalizeHeader(k) === "NOMBRE") || Object.keys(firstRow)[0];
  if (!nombreCol) return;
  rows.forEach((row) => {
    const n = String(row[nombreCol] ?? "").trim();
    if (!n || normalizeHeader(n) === "NOMBRE") return;
    catalogItems.push({ id: crypto.randomUUID(), tipo, nombre: n });
  });
}

function normalizePatioKey(value: string): string {
  return value.replace(/\s+/g, "").toUpperCase();
}

function applyCargaFilters(): void {
  filteredLots = lots.filter((lot) => {
    if (cargaFilterState.desde && lot.fechaRegistro < cargaFilterState.desde) return false;
    if (cargaFilterState.hasta && lot.fechaRegistro > cargaFilterState.hasta) return false;
    if (cargaFilterState.naviera && lot.naviera !== cargaFilterState.naviera) return false;
    if (cargaFilterState.tipoPatio && normalizePatioKey(lot.patio) !== normalizePatioKey(cargaFilterState.tipoPatio)) {
      return false;
    }
    if (cargaFilterState.tipoSello && lot.tipoSello !== cargaFilterState.tipoSello) return false;
    if (cargaFilterState.estado && lot.estado !== cargaFilterState.estado) return false;
    if (
      cargaFilterState.codigoLote &&
      !lot.codigoLote.toLowerCase().includes(cargaFilterState.codigoLote.toLowerCase())
    ) {
      return false;
    }
    return true;
  });
}

function isExportSealRandomTipo(t: ExportSealTipo): boolean {
  return t !== "" && t !== "VENTOLERA";
}

function normalizeNavieraName(v: string): string {
  return v.trim().toUpperCase();
}

function getExportNavieraOptions(current: string = ""): string[] {
  const set = new Set<string>();
  sealStockRows.forEach((s) => {
    if (s.actividad === "LIBRE" && s.naviera.trim()) set.add(s.naviera.trim());
  });
  if (current.trim()) set.add(current.trim());
  return Array.from(set).sort((a, b) => a.localeCompare(b));
}

function isSealAllowedForExportRowNaviera(s: SealStockRow, rowNaviera: string): boolean {
  const nav = normalizeNavieraName(rowNaviera);
  if (!nav) return false;
  return normalizeNavieraName(s.naviera) === nav;
}

function getExportAllowedTiposForRow(row: ExportSealFormRow): ExportSealTipo[] {
  const tipos = new Set<ExportSealTipo>();
  sealStockRows.forEach((s) => {
    if (
      s.actividad === "LIBRE" &&
      isSealAllowedForExportRowNaviera(s, row.naviera) &&
      (s.tipoSello === "VENTOLERA" || s.tipoSello === "KIT DE SEGURIDAD" || s.tipoSello === "CABLE" || s.tipoSello === "PLASTICO")
    ) {
      tipos.add(s.tipoSello as ExportSealTipo);
    }
  });
  if (row.tipoSello) tipos.add(row.tipoSello);
  return (["VENTOLERA", "KIT DE SEGURIDAD", "CABLE", "PLASTICO"] as ExportSealTipo[]).filter((t) => tipos.has(t));
}

function getExportSealExcludeCodes(
  rowId: string,
  excludeCurrentSello: boolean,
  rows: ExportSealFormRow[] = exportSealRows
): Set<string> {
  const ex = new Set<string>();
  rows.forEach((r) => {
    if (!r.sello) return;
    if (r.id === rowId) {
      if (excludeCurrentSello) ex.add(r.sello);
    } else {
      ex.add(r.sello);
    }
  });
  return ex;
}

function assignRandomLibreSeal(
  row: ExportSealFormRow,
  excludeCurrentSello: boolean,
  allRows: ExportSealFormRow[] = exportSealRows
): boolean {
  if (!isExportSealRandomTipo(row.tipoSello)) return false;
  let exclude = getExportSealExcludeCodes(row.id, excludeCurrentSello, allRows);
  let candidates = sealStockRows.filter(
    (s) =>
      s.actividad === "LIBRE" &&
      isSealAllowedForExportRowNaviera(s, row.naviera) &&
      s.tipoSello === row.tipoSello &&
      !exclude.has(s.codigoSello)
  );
  if (candidates.length === 0 && excludeCurrentSello && row.sello) {
    exclude = getExportSealExcludeCodes(row.id, false, allRows);
    candidates = sealStockRows.filter(
      (s) =>
        s.actividad === "LIBRE" &&
        isSealAllowedForExportRowNaviera(s, row.naviera) &&
        s.tipoSello === row.tipoSello &&
        !exclude.has(s.codigoSello)
    );
  }
  if (candidates.length === 0) {
    row.sello = "";
    row.caja = "";
    return false;
  }
  const pick = candidates[Math.floor(Math.random() * candidates.length)];
  row.sello = pick.codigoSello;
  row.caja = String(pick.caja);
  return true;
}

function createExportSealRow(): ExportSealFormRow {
  return { id: crypto.randomUUID(), naviera: "", tipoSello: "", sello: "", caja: "", randomRegenerateCount: 0 };
}

function isStockRandomTipo(tipo: string): boolean {
  return tipo === "CABLE" || tipo === "PLASTICO";
}

function appendStockComment(row: SealStockRow, text: string): void {
  const t = text.trim();
  if (!t) return;
  row.comentarios = row.comentarios ? `${row.comentarios} | ${t}` : t;
}

function getExportAutocompleteOptions(rowId: string, allRows: ExportSealFormRow[] = exportSealRows): SealStockRow[] {
  const row = allRows.find((r) => r.id === rowId);
  if (!row?.tipoSello || isExportSealRandomTipo(row.tipoSello)) return [];
  const selected = new Set(allRows.map((r) => r.sello).filter(Boolean));
  return sealStockRows
    .filter(
      (s) =>
        s.actividad === "LIBRE" &&
        isSealAllowedForExportRowNaviera(s, row.naviera) &&
        s.tipoSello === "VENTOLERA" &&
        s.tipoSello === row.tipoSello &&
        (!selected.has(s.codigoSello) || s.codigoSello === row.sello)
    )
    .sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
}

function syncDevolucionNuevoSelloUi(tipo: string, oldCode: string): void {
  const inputReadonly = document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo");
  const inputManual = document.querySelector<HTMLInputElement>("#devSelloNuevoManual");
  const wrapRandom = document.querySelector<HTMLElement>("#devNuevoRandomWrap");
  const wrapManual = document.querySelector<HTMLElement>("#devNuevoManualWrap");
  const btnRegen = document.querySelector<HTMLButtonElement>("#devRegenerarNuevo");
  if (!inputReadonly || !inputManual || !wrapRandom || !wrapManual) return;
  const exclude = new Set<string>([oldCode].filter(Boolean));
  if (isDevolucionRandomTipo(tipo)) {
    wrapRandom.hidden = false;
    wrapManual.hidden = true;
    inputManual.value = "";
    devolucionNuevoRandomRegens = 0;
    const pick = pickRandomLibreByTipoMatch(tipo, exclude);
    inputReadonly.value = pick ? pick.codigoSello : "";
    const cajaH = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
    if (cajaH) cajaH.value = pick ? String(pick.caja) : "";
    if (btnRegen) {
      btnRegen.disabled = !pick || devolucionNuevoRandomRegens >= 3;
    }
  } else {
    wrapRandom.hidden = true;
    wrapManual.hidden = false;
    inputReadonly.value = "";
    const cajaHm = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
    if (cajaHm) cajaHm.value = "";
    inputManual.value = "";
  }
}
const dispatchedToUsers = [
  "MARIO AVILES",
  "LISKEYLA MACIAS",
  "JUAN PEREZ",
  "ERICK PEREZ",
  "SEBASTIAN OROZO"
];
const requestedByUsers = [
  "SEBASTIAN CAJAS",
  "DONALD SILVA",
  "DANIEL VELASCO",
  "MARIA PALACIO"
];

interface DispatchFormRow {
  id: string;
  tipoSello: string;
  caja: string;
  codigoLote: string;
  naviera: string;
  depositoDestino: string;
  secuenciaInicial: string;
  secuenciaFinal: string;
  despachadoA: string;
  solicitadoPor: string;
}

let dispatchRows: DispatchFormRow[] = [];
let isWarehouseDialogOpen = false;
let isManualDialogOpen = false;
let isExportTurnoDialogOpen = false;
let isExportManualDialogOpen = false;
let isDispatchDialogOpen = false;
let isDevolucionDialogOpen = false;
let devolucionTipoMov: DevolucionTipoMov | "" = "";
const devolucionReportRows: DevolucionRechazoReportRow[] = [];
let devolucionNuevoRandomRegens = 0;
let exportTurnCode = "";
let exportTurnLoaded: ExportTurnData | null = null;
let exportSealRows: ExportSealFormRow[] = [];
let exportNoAplicaSellosTurn = false;
const exportIngresoRows: ExportIngresoRegistroRow[] = [];
const exportSalidaRows: ExportSalidaRow[] = [];

/* ============================================================================
 * Devolución / Rechazo (tablas que extraen sellos del stock) + Rep. Interna
 * ==========================================================================*/

/** Fila de la tabla "Sellos registrados" (devolución/rechazo). */
interface DevSelloRegistradoRow {
  id: string;
  tipoSello: string;
  codigoSello: string;
  caja: string;
  selloDevuelto: "SI" | "NO" | "";
  estatusFisico: "OPERATIVO" | "DAÑADO" | "";
  clienteSeLoLlevo: boolean;
  fotoDataUrl: string;
}

/** Fila de la tabla "Sellos para nueva exportación" (reposición). */
interface DevSelloNuevoRow {
  id: string;
  tipoSello: string;
  codigoNuevo: string;
  codigoAntiguo: string;
  fotoDataUrl: string;
}

/** Fila simplificada de "Sellos registrados" para Rep. Interna. */
interface RepIntSelloRegistradoRow {
  id: string;
  tipoSello: string;
  codigoSello: string;
  caja: string;
  selloDanado: boolean;
  fotoDataUrl: string;
}

/** Fila simplificada de "Sellos nuevos" (stock LIBRE manual) para Rep. Interna. */
interface RepIntSelloNuevoRow {
  id: string;
  tipoSello: string;
  codigoSello: string;
  caja: string;
  fotoDataUrl: string;
}

let devSellosRegistrados: DevSelloRegistradoRow[] = [];
let devSellosNuevos: DevSelloNuevoRow[] = [];
let devDevNoAplicaRepo = false;
let devRechazoNoAplicaRepo = false;

let isRepInternaDialogOpen = false;
let repInternaDialogAbort: AbortController | null = null;
let repIntSellosRegistrados: RepIntSelloRegistradoRow[] = [];
let repIntSellosNuevos: RepIntSelloNuevoRow[] = [];
/** Sub-tipo del modal Registrar Rep. Interna: Interno o Asistencia. */
let repInternaSubtipoSel: "INTERNO" | "ASISTENCIA" | "" = "";
/** Turno seleccionado en Rep. Interna; "MANUAL" si el usuario eligió manual. */
let repIntTurnoSel = "";
/** Cliente manual elegido cuando turno es MANUAL. */
let repIntClienteManualSel = "";

/** Contenedor asociado a un ingreso de exportación. */
function ingresoContenedorSimulado(ing: ExportIngresoRegistroRow): string {
  return (ing.contenedor || "").trim();
}

/** Sellos en stock USADO asociados a un ingreso de exportación (por contenedor/booking). */
function stockSellosUsadosPorIngresoExport(ing: ExportIngresoRegistroRow): SealStockRow[] {
  const cont = (ing.contenedor || "").trim();
  const booking = (ing.booking || "").trim();
  return sealStockRows
    .filter(
      (s) =>
        s.actividad === "USADO" &&
        ((cont && s.contenedor === cont) || (booking && s.booking === booking))
    )
    .sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
}

function createDevSelloRegistradoRow(seed?: Partial<DevSelloRegistradoRow>): DevSelloRegistradoRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: seed?.tipoSello || "",
    codigoSello: seed?.codigoSello || "",
    caja: seed?.caja || "",
    selloDevuelto: seed?.selloDevuelto ?? "",
    estatusFisico: seed?.estatusFisico ?? "",
    clienteSeLoLlevo: seed?.clienteSeLoLlevo ?? false,
    fotoDataUrl: seed?.fotoDataUrl || ""
  };
}

function createDevSelloNuevoRow(seed?: Partial<DevSelloNuevoRow>): DevSelloNuevoRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: seed?.tipoSello || "",
    codigoNuevo: seed?.codigoNuevo || "",
    codigoAntiguo: seed?.codigoAntiguo || "",
    fotoDataUrl: seed?.fotoDataUrl || ""
  };
}

function resetDevSellosRegistradosNuevos(): void {
  devSellosRegistrados = [];
  devSellosNuevos = [];
  devDevNoAplicaRepo = false;
  devRechazoNoAplicaRepo = false;
}

/** Pre-carga "Sellos registrados" desde stock USADO del contenedor. */
function loadDevSellosRegistradosFromContenedor(contenedor: string): void {
  const c = (contenedor || "").trim();
  if (!c) {
    devSellosRegistrados = [];
    return;
  }
  const usados = sealStockRows.filter((s) => s.contenedor === c && s.actividad === "USADO");
  devSellosRegistrados = usados.map((s) =>
    createDevSelloRegistradoRow({
      tipoSello: s.tipoSello,
      codigoSello: s.codigoSello,
      caja: String(s.caja)
    })
  );
}

/**
 * Pre-carga "Sellos para nueva exportación" a partir de los sellos usados en la
 * cola de ingreso de exportación (por booking o turno). Cada sello genera una fila
 * con tipo pre-lleno y código antiguo pre-lleno; el usuario elige el código nuevo.
 */
function loadDevSellosNuevosFromIngreso(opts: { booking?: string; turno?: string }): void {
  const booking = (opts.booking || "").trim();
  const turno = (opts.turno || "").trim();
  if (!booking && !turno) {
    devSellosNuevos = [];
    return;
  }
  const ing = exportIngresoRows.find(
    (x) => (booking && x.booking === booking) || (turno && x.turno === turno)
  );
  if (!ing) {
    devSellosNuevos = [];
    return;
  }
  const usados = stockSellosUsadosPorIngresoExport(ing);
  devSellosNuevos = usados.map((s) =>
    createDevSelloNuevoRow({
      tipoSello: s.tipoSello,
      codigoAntiguo: s.codigoSello,
      codigoNuevo: ""
    })
  );
}

/** Filas HTML para la tabla "Sellos registrados" (devolución/rechazo). */
function htmlDevSellosRegistradosRows(): string {
  if (devSellosRegistrados.length === 0) {
    return `<tr><td colspan="7" class="devolucion-hint">Sin sellos registrados. Use "+ Agregar más sellos registrados".</td></tr>`;
  }
  return devSellosRegistrados
    .map((row) => {
      const codigosUsados = sealStockRows
        .filter((s) => s.actividad === "USADO" && (!row.tipoSello || s.tipoSello === row.tipoSello))
        .map((s) => s.codigoSello);
      const codigoDatalist = `<datalist id="devReg_${row.id}_codigos">${codigosUsados
        .map((c) => `<option value="${escapeHtml(c)}"></option>`)
        .join("")}</datalist>`;
      const tipoSelectHtml = `<select data-dev-reg="${row.id}" data-field="tipoSello"><option value="">Tipo...</option>${sealTypes
        .map(
          (t) =>
            `<option value="${escapeHtml(t)}" ${row.tipoSello === t ? "selected" : ""}>${escapeHtml(t)}</option>`
        )
        .join("")}</select>`;
      return `
        <tr>
          <td>${tipoSelectHtml}</td>
          <td>
            <input type="text" data-dev-reg="${row.id}" data-field="codigoSello" list="devReg_${row.id}_codigos" value="${escapeHtml(row.codigoSello)}" placeholder="Código (stock USADO)" />
            ${codigoDatalist}
          </td>
          <td>
            <select data-dev-reg="${row.id}" data-field="selloDevuelto">
              <option value="" ${row.selloDevuelto === "" ? "selected" : ""}>—</option>
              <option value="SI" ${row.selloDevuelto === "SI" ? "selected" : ""}>SI</option>
              <option value="NO" ${row.selloDevuelto === "NO" ? "selected" : ""}>NO</option>
            </select>
          </td>
          <td>
            <select data-dev-reg="${row.id}" data-field="estatusFisico" ${row.selloDevuelto === "NO" ? "disabled" : ""}>
              <option value="" ${row.estatusFisico === "" ? "selected" : ""}>—</option>
              <option value="OPERATIVO" ${row.estatusFisico === "OPERATIVO" ? "selected" : ""}>Operativo</option>
              <option value="DAÑADO" ${row.estatusFisico === "DAÑADO" ? "selected" : ""}>Dañado</option>
            </select>
            ${row.selloDevuelto === "NO" ? '<span class="devolucion-hint">Missing</span>' : ""}
          </td>
          <td>
            <label class="inline">
              <input type="checkbox" data-dev-reg="${row.id}" data-field="clienteSeLoLlevo" ${row.clienteSeLoLlevo ? "checked" : ""} ${row.selloDevuelto !== "SI" || row.estatusFisico !== "OPERATIVO" ? "disabled" : ""} /> Sí
            </label>
          </td>
          <td><input type="file" data-dev-reg-foto="${row.id}" accept="image/*" /></td>
          <td><button type="button" class="btn small danger" data-dev-reg-del="${row.id}">Eliminar</button></td>
        </tr>`;
    })
    .join("");
}

/** Filas HTML para la tabla "Sellos para nueva exportación" (reposición, solo LIBRE). */
function htmlDevSellosNuevosRows(): string {
  if (devSellosNuevos.length === 0) {
    return `<tr><td colspan="4" class="devolucion-hint">Sin sellos nuevos. Use "+ Agregar sello".</td></tr>`;
  }
  return devSellosNuevos
    .map((row) => {
      const codigosNuevos = sealStockRows
        .filter((s) => s.actividad === "LIBRE" && (!row.tipoSello || s.tipoSello === row.tipoSello))
        .map((s) => s.codigoSello);
      const dlNuevo = `<datalist id="devNuevo_${row.id}_n">${codigosNuevos
        .map((c) => `<option value="${escapeHtml(c)}"></option>`)
        .join("")}</datalist>`;
      return `
        <tr>
          <td>
            <select data-dev-nuevo="${row.id}" data-field="tipoSello">
              <option value="">Tipo...</option>
              ${sealTypes
                .map(
                  (t) =>
                    `<option value="${escapeHtml(t)}" ${row.tipoSello === t ? "selected" : ""}>${escapeHtml(t)}</option>`
                )
                .join("")}
            </select>
          </td>
          <td>
            <input type="text" data-dev-nuevo="${row.id}" data-field="codigoNuevo" list="devNuevo_${row.id}_n" value="${escapeHtml(row.codigoNuevo)}" placeholder="Código nuevo (LIBRE)" />
            ${dlNuevo}
          </td>
          <td><input type="file" data-dev-nuevo-foto="${row.id}" accept="image/*" /></td>
          <td><button type="button" class="btn small danger" data-dev-nuevo-del="${row.id}">Eliminar</button></td>
        </tr>`;
    })
    .join("");
}

function createRepIntSelloRegistradoRow(seed?: Partial<RepIntSelloRegistradoRow>): RepIntSelloRegistradoRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: seed?.tipoSello || "",
    codigoSello: seed?.codigoSello || "",
    caja: seed?.caja || "",
    selloDanado: seed?.selloDanado ?? false,
    fotoDataUrl: seed?.fotoDataUrl || ""
  };
}

function createRepIntSelloNuevoRow(seed?: Partial<RepIntSelloNuevoRow>): RepIntSelloNuevoRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: seed?.tipoSello || "",
    codigoSello: seed?.codigoSello || "",
    caja: seed?.caja || "",
    fotoDataUrl: seed?.fotoDataUrl || ""
  };
}

function resetRepInternaFormState(): void {
  repIntSellosRegistrados = [];
  repIntSellosNuevos = [];
  repIntTurnoSel = "";
  repIntClienteManualSel = "";
  repInternaSubtipoSel = "";
}

/** Carga los sellos registrados desde la cola de ingreso exportación a partir de un turno. */
function loadRepIntSellosRegistradosFromTurno(turno: string): void {
  const t = (turno || "").trim();
  if (!t || t === "MANUAL") {
    repIntSellosRegistrados = [];
    return;
  }
  const ing = exportIngresoRows.find((r) => r.turno.trim() === t);
  if (!ing) {
    repIntSellosRegistrados = [];
    return;
  }
  const usados = stockSellosUsadosPorIngresoExport(ing);
  repIntSellosRegistrados = usados.map((s) =>
    createRepIntSelloRegistradoRow({
      tipoSello: s.tipoSello,
      codigoSello: s.codigoSello,
      caja: String(s.caja),
      selloDanado: false
    })
  );
}

function htmlRepIntSellosRegistradosRows(): string {
  if (repIntSellosRegistrados.length === 0) {
    return `<tr><td colspan="5" class="devolucion-hint">Sin sellos registrados. Use "+ Agregar más sellos".</td></tr>`;
  }
  return repIntSellosRegistrados
    .map((row) => {
      const codigosUsados = sealStockRows
        .filter((s) => s.actividad === "USADO" && (!row.tipoSello || s.tipoSello === row.tipoSello))
        .map((s) => s.codigoSello);
      const codigoDatalist = `<datalist id="repIntReg_${row.id}_codigos">${codigosUsados
        .map((c) => `<option value="${escapeHtml(c)}"></option>`)
        .join("")}</datalist>`;
      return `
        <tr>
          <td>
            <select data-rep-int-reg="${row.id}" data-field="tipoSello">
              <option value="">Tipo...</option>
              ${sealTypes
                .map(
                  (t) =>
                    `<option value="${escapeHtml(t)}" ${row.tipoSello === t ? "selected" : ""}>${escapeHtml(t)}</option>`
                )
                .join("")}
            </select>
          </td>
          <td>
            <input type="text" data-rep-int-reg="${row.id}" data-field="codigoSello" list="repIntReg_${row.id}_codigos" value="${escapeHtml(row.codigoSello)}" placeholder="Código (stock USADO)" />
            ${codigoDatalist}
          </td>
          <td>
            <label class="inline">
              <input type="checkbox" data-rep-int-reg="${row.id}" data-field="selloDanado" ${row.selloDanado ? "checked" : ""} /> Sí
            </label>
          </td>
          <td><input type="file" data-rep-int-reg-foto="${row.id}" accept="image/*" /></td>
          <td><button type="button" class="btn small danger" data-rep-int-reg-del="${row.id}">Eliminar</button></td>
        </tr>`;
    })
    .join("");
}

function htmlRepIntSellosNuevosRows(): string {
  if (repIntSellosNuevos.length === 0) {
    return `<tr><td colspan="4" class="devolucion-hint">Sin sellos nuevos. Use "+ Agregar más sellos".</td></tr>`;
  }
  return repIntSellosNuevos
    .map((row) => {
      const codigosLibresManual = sealStockRows
        .filter(
          (s) =>
            s.actividad === "LIBRE" &&
            (!s.sourceCodigoLote || s.sourceCodigoLote === "") &&
            (!row.tipoSello || s.tipoSello === row.tipoSello)
        )
        .map((s) => s.codigoSello);
      const codigoDatalist = `<datalist id="repIntNuevo_${row.id}_codigos">${codigosLibresManual
        .map((c) => `<option value="${escapeHtml(c)}"></option>`)
        .join("")}</datalist>`;
      return `
        <tr>
          <td>
            <select data-rep-int-nuevo="${row.id}" data-field="tipoSello">
              <option value="">Tipo...</option>
              ${sealTypes
                .map(
                  (t) =>
                    `<option value="${escapeHtml(t)}" ${row.tipoSello === t ? "selected" : ""}>${escapeHtml(t)}</option>`
                )
                .join("")}
            </select>
          </td>
          <td>
            <input type="text" data-rep-int-nuevo="${row.id}" data-field="codigoSello" list="repIntNuevo_${row.id}_codigos" value="${escapeHtml(row.codigoSello)}" placeholder="Código (LIBRE manual)" />
            ${codigoDatalist}
          </td>
          <td><input type="file" data-rep-int-nuevo-foto="${row.id}" accept="image/*" /></td>
          <td><button type="button" class="btn small danger" data-rep-int-nuevo-del="${row.id}">Eliminar</button></td>
        </tr>`;
    })
    .join("");
}

/** Delegación de eventos para las tablas del asistente de devolución / rechazo. */
function bindDevolucionTableEvents(): void {
  const dlg = document.querySelector<HTMLDialogElement>("#devolucionRechazoDialog");
  if (!dlg) return;

  dlg.addEventListener("change", (e) => {
    const t = e.target as HTMLElement;

    if (t.id === "devContenedor") {
      const cont = (t as HTMLInputElement).value.trim();
      loadDevSellosRegistradosFromContenedor(cont);
      const nv = cont ? navieroUltimoPorContenedor(cont) : undefined;
      const setV = (id: string, v: string) => {
        const el = document.querySelector<HTMLInputElement>(id);
        if (el) el.value = v;
      };
      setV("#devNaviera", nv?.naviera || "");
      setV("#devCliente", nv?.cliente || "");
      setV("#devBooking", nv?.booking || "");
      render();
      return;
    }
    if (t.id === "devDevNoAplicaRepo" && t instanceof HTMLInputElement) {
      devDevNoAplicaRepo = t.checked;
      if (devDevNoAplicaRepo) devSellosNuevos = [];
      render();
      return;
    }
    if (t.id === "devRechazoNoAplicaRepo" && t instanceof HTMLInputElement) {
      devRechazoNoAplicaRepo = t.checked;
      if (devRechazoNoAplicaRepo) devSellosNuevos = [];
      render();
      return;
    }
    if (t.id === "devDevTurnoRepos") {
      const turno = (t as HTMLSelectElement).value.trim();
      if (turno) loadDevSellosNuevosFromIngreso({ turno });
      else devSellosNuevos = [];
      render();
      return;
    }
    if (t.id === "devRechazoBookingRepos") {
      const booking = (t as HTMLSelectElement).value.trim();
      if (booking) loadDevSellosNuevosFromIngreso({ booking });
      else devSellosNuevos = [];
      render();
      return;
    }

    if (t.hasAttribute("data-dev-reg") && t.hasAttribute("data-field")) {
      const id = t.getAttribute("data-dev-reg") || "";
      const field = t.getAttribute("data-field") || "";
      const row = devSellosRegistrados.find((r) => r.id === id);
      if (!row) return;
      if (field === "clienteSeLoLlevo" && t instanceof HTMLInputElement) {
        row.clienteSeLoLlevo = t.checked;
        render();
        return;
      }
      const val = t instanceof HTMLSelectElement ? t.value : t instanceof HTMLInputElement ? t.value : "";
      if (field === "tipoSello") {
        row.tipoSello = val;
        row.codigoSello = "";
        row.caja = "";
        render();
      } else if (field === "codigoSello") {
        row.codigoSello = val.trim();
        const stock = sealStockRows.find((s) => s.codigoSello === row.codigoSello && s.actividad === "USADO");
        if (stock) {
          row.tipoSello = stock.tipoSello;
          row.caja = String(stock.caja);
        }
        render();
      } else if (field === "selloDevuelto") {
        row.selloDevuelto = val as "SI" | "NO" | "";
        if (row.selloDevuelto === "NO") {
          row.estatusFisico = "";
          row.clienteSeLoLlevo = false;
        }
        render();
      } else if (field === "estatusFisico") {
        row.estatusFisico = val as "OPERATIVO" | "DAÑADO" | "";
        if (row.estatusFisico !== "OPERATIVO") row.clienteSeLoLlevo = false;
        render();
      }
      return;
    }

    if (t.hasAttribute("data-dev-nuevo") && t.hasAttribute("data-field")) {
      const id = t.getAttribute("data-dev-nuevo") || "";
      const field = t.getAttribute("data-field") || "";
      const row = devSellosNuevos.find((r) => r.id === id);
      if (!row) return;
      const val = t instanceof HTMLSelectElement ? t.value : t instanceof HTMLInputElement ? t.value : "";
      if (field === "tipoSello") {
        row.tipoSello = val;
        row.codigoNuevo = "";
        render();
      } else if (field === "codigoNuevo") {
        row.codigoNuevo = val.trim();
      }
      return;
    }

    if (t instanceof HTMLInputElement && t.type === "file" && t.hasAttribute("data-dev-reg-foto")) {
      const id = t.getAttribute("data-dev-reg-foto") || "";
      const file = t.files?.[0];
      if (!file) return;
      void readFileAsDataUrl(file).then((url) => {
        const row = devSellosRegistrados.find((r) => r.id === id);
        if (row) row.fotoDataUrl = url;
      });
      return;
    }
    if (t instanceof HTMLInputElement && t.type === "file" && t.hasAttribute("data-dev-nuevo-foto")) {
      const id = t.getAttribute("data-dev-nuevo-foto") || "";
      const file = t.files?.[0];
      if (!file) return;
      void readFileAsDataUrl(file).then((url) => {
        const row = devSellosNuevos.find((r) => r.id === id);
        if (row) row.fotoDataUrl = url;
      });
      return;
    }
  });

  dlg.addEventListener("click", (e) => {
    const btn = (e.target as HTMLElement).closest("button");
    if (!btn) return;
    if (btn.id === "devAddSelloRegistrado") {
      devSellosRegistrados.push(createDevSelloRegistradoRow());
      render();
      return;
    }
    if (btn.id === "devAddSelloNuevo" || btn.id === "devAddSelloNuevoRechazo") {
      devSellosNuevos.push(createDevSelloNuevoRow());
      render();
      return;
    }
    const delReg = (e.target as HTMLElement).closest("button[data-dev-reg-del]");
    if (delReg) {
      const id = delReg.getAttribute("data-dev-reg-del") || "";
      devSellosRegistrados = devSellosRegistrados.filter((r) => r.id !== id);
      render();
      return;
    }
    const delNuevo = (e.target as HTMLElement).closest("button[data-dev-nuevo-del]");
    if (delNuevo) {
      const id = delNuevo.getAttribute("data-dev-nuevo-del") || "";
      devSellosNuevos = devSellosNuevos.filter((r) => r.id !== id);
      render();
      return;
    }
  });
}

function readDevolucionFormInputs(): {
  tipoMov: DevolucionTipoMov | "";
  contenedor: string;
  naviera: string;
  usuario: string;
  motivo: string;
  observaciones: string;
} {
  const tipoMov = (document.querySelector<HTMLInputElement>("#devTipoMovHidden")?.value || "") as
    | DevolucionTipoMov
    | "";
  const contenedor = (document.querySelector<HTMLInputElement>("#devContenedor")?.value || "").trim();
  const naviera = (document.querySelector<HTMLInputElement>("#devNaviera")?.value || "").trim();
  const usuario =
    tipoMov === "RECHAZO"
      ? (document.querySelector<HTMLSelectElement>("#devUsuarioRechazo")?.value || "").trim()
      : (document.querySelector<HTMLSelectElement>("#devUsuarioDevolucion")?.value || "").trim();
  const motivo =
    tipoMov === "RECHAZO"
      ? (document.querySelector<HTMLSelectElement>("#devMotivoRechazo")?.value || "").trim()
      : (document.querySelector<HTMLSelectElement>("#devMotivoDevolucion")?.value || "").trim();
  const observaciones =
    tipoMov === "RECHAZO"
      ? (document.querySelector<HTMLTextAreaElement>("#devObservacionesRechazo")?.value || "").trim()
      : (document.querySelector<HTMLTextAreaElement>("#devObservacionesDevolucion")?.value || "").trim();
  return { tipoMov, contenedor, naviera, usuario, motivo, observaciones };
}

/** Valida el formulario antes de abrir el diálogo de confirmación de impacto. */
function validateDevolucionBeforeSave(): boolean {
  const { tipoMov, usuario, motivo } = readDevolucionFormInputs();
  if (tipoMov !== "RECHAZO" && tipoMov !== "DEVOLUCION") {
    alert("Seleccione el tipo de movimiento.");
    return false;
  }
  if (devSellosRegistrados.length === 0) {
    alert("Agregue al menos un sello a la tabla de Sellos registrados.");
    return false;
  }
  if (!usuario) {
    alert("Seleccione el usuario que registra.");
    return false;
  }
  if (!motivo) {
    alert("Seleccione el motivo.");
    return false;
  }
  for (const reg of devSellosRegistrados) {
    if (!reg.codigoSello.trim()) {
      alert("Todos los sellos registrados deben tener código.");
      return false;
    }
    if (reg.selloDevuelto === "") {
      alert("Indique si cada sello fue devuelto (SI/NO).");
      return false;
    }
    if (reg.selloDevuelto === "SI" && reg.estatusFisico === "") {
      alert("Indique el estatus físico (Operativo/Dañado) de los sellos devueltos.");
      return false;
    }
  }
  return true;
}

/** Aplica la operación de devolución / rechazo al inventario y registra el reporte. */
function performDevolucionSave(): void {
  const { tipoMov, contenedor, naviera, usuario, motivo, observaciones } = readDevolucionFormInputs();
  if (tipoMov !== "RECHAZO" && tipoMov !== "DEVOLUCION") return;
  const today = new Date().toISOString().slice(0, 10);
  const nvMatch = contenedor ? navieroUltimoPorContenedor(contenedor) : undefined;

  const seenIds = new Set<string>();
  for (const reg of devSellosRegistrados) {
    const stock = sealStockRows.find((s) => s.codigoSello === reg.codigoSello.trim());
    if (!stock) {
      alert(`Sello no encontrado en stock: ${reg.codigoSello}`);
      return;
    }
    if (seenIds.has(stock.id)) {
      alert(`Sello duplicado: ${stock.codigoSello}`);
      return;
    }
    seenIds.add(stock.id);

    const cli = (nvMatch?.cliente || "").trim() || "el cliente";
    appendStockComment(stock, `${tipoMov} ${motivo}.`);
    if (observaciones) appendStockComment(stock, observaciones);

    if (reg.selloDevuelto === "NO") {
      stock.actividad = "ROTO";
      stock.danado = "SI";
      stock.inhabilitado = true;
      stock.estatus = "INHABILITADO";
      stock.observacionInhabilitacion = `${tipoMov} (no devuelto): ${motivo}`;
      stock.usuarioInhabilitacion = usuario;
      appendStockComment(stock, "Sello no devuelto — Missing");
    } else if (reg.estatusFisico === "DAÑADO") {
      stock.actividad = "ROTO";
      stock.danado = "SI";
      stock.inhabilitado = true;
      stock.estatus = "INHABILITADO";
      stock.observacionInhabilitacion = `${tipoMov} (sello dañado): ${motivo}`;
      stock.usuarioInhabilitacion = usuario;
      appendStockComment(stock, `Sello dañado por ${cli}`);
    } else if (reg.clienteSeLoLlevo) {
      stock.actividad = "USADO";
      stock.usadoOrigen = "EXP";
      stock.estatus = "EXPORTACION";
      appendStockComment(stock, `Cliente ${cli} se lo llevó — sello usado en exportación`);
    } else {
      stock.actividad = "LIBRE";
      stock.danado = "NO";
      stock.inhabilitado = false;
      stock.estatus = "HABILITADO";
      stock.observacionInhabilitacion = "";
      stock.usuarioInhabilitacion = "";
      stock.contenedor = "";
      stock.booking = "";
      stock.fechaDespachoContenedor = "";
      stock.usadoOrigen = "";
      appendStockComment(stock, "Devolución operativo → LIBRE");
    }
  }

  for (const nuevo of devSellosNuevos) {
    const newCode = nuevo.codigoNuevo.trim();
    if (!newCode) continue;
    const newStock = sealStockRows.find((s) => s.codigoSello === newCode && s.actividad === "LIBRE");
    if (!newStock) {
      alert(`Sello LIBRE no encontrado para reposición: ${newCode}`);
      return;
    }
    newStock.actividad = "USADO";
    newStock.usadoOrigen = "EXP";
    newStock.estatus = "EXPORTACION";
    newStock.booking = nvMatch?.booking || newStock.booking;
    newStock.contenedor = contenedor || newStock.contenedor;
    newStock.fechaDespachoContenedor = today;
    appendStockComment(newStock, `Reposición: reemplaza a ${nuevo.codigoAntiguo || "-"}`);
  }

  const devCodes = devSellosRegistrados.map((r) => r.codigoSello.trim()).filter(Boolean).join(", ") || "-";
  const newCodes = devSellosNuevos.map((r) => r.codigoNuevo.trim()).filter(Boolean).join(", ") || "-";
  const algunDanado = devSellosRegistrados.some((r) => r.selloDevuelto === "NO" || r.estatusFisico === "DAÑADO");
  const algunNoDevuelto = devSellosRegistrados.some((r) => r.selloDevuelto === "NO");
  const todosDevueltos = devSellosRegistrados.every((r) => r.selloDevuelto === "SI");
  const tipoSelloRep = devSellosRegistrados[0]?.tipoSello || "";

  const sellosPorTipoDev: Record<string, string> = {};
  for (const reg of devSellosRegistrados) {
    const t = (reg.tipoSello || "").trim().toUpperCase();
    const c = (reg.codigoSello || "").trim();
    if (t && c && !sellosPorTipoDev[t]) sellosPorTipoDev[t] = c;
  }
  for (const nuevo of devSellosNuevos) {
    const t = (nuevo.tipoSello || "").trim().toUpperCase();
    const c = (nuevo.codigoNuevo || "").trim();
    if (t && c && !sellosPorTipoDev[t]) sellosPorTipoDev[t] = c;
  }

  const rolReporteDanadoInput =
    tipoMov === "RECHAZO"
      ? (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoRech")?.value || "").trim()
      : (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoDev")?.value || "").trim();
  const nombreReporteDanadoInput =
    tipoMov === "RECHAZO"
      ? (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoRech")?.value || "").trim()
      : (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoDev")?.value || "").trim();

  devolucionReportRows.push({
    id: crypto.randomUUID(),
    fechaRegistro: today,
    tipoMovimiento: tipoMov,
    escenario: "OTRO",
    contenedor: contenedor || nvMatch?.contenedor || "",
    naviera: naviera || nvMatch?.naviera || "",
    deposito: nvMatch?.patio ?? "",
    booking: nvMatch?.booking ?? "",
    turno: nvMatch?.turno ?? "",
    tipoContenedor: nvMatch?.tipoContenedor ?? "",
    fechaIngreso: nvMatch?.fechaIngreso ?? today,
    fechaSalida: nvMatch?.fechaSalida ?? "",
    fechaInspeccion: today,
    tipoSello: tipoSelloRep,
    selloDevuelto: devCodes,
    selloNuevo: newCodes,
    cajaSelloDevuelto: "",
    cajaSelloNuevo: "",
    usuarioIngreso: usuario,
    motivo,
    inspector: tipoMov === "RECHAZO" ? "Rechazo" : "-",
    comentario: observaciones,
    regresaSelloFisico: todosDevueltos,
    estatusSelloFisico: algunDanado ? "DAÑADO" : todosDevueltos ? "OPERATIVO" : "",
    estadoSinEntregaFisica: algunNoDevuelto ? "MISSING" : "",
    reposicion: devSellosNuevos.length > 0,
    selloDanado: algunDanado,
    evidenciaDevuelto: "",
    evidenciaEnviado: "",
    regresaSelloTxt: todosDevueltos ? "SI" : algunNoDevuelto ? "NO" : "PARCIAL",
    missingTxt: algunNoDevuelto ? "SI" : "NO APLICA",
    sellosPorTipo: sellosPorTipoDev,
    rolReporteDanado: (rolReporteDanadoInput as DevolucionRechazoReportRow["rolReporteDanado"]) || "",
    nombreReporteDanado: nombreReporteDanadoInput
  });

  filteredSealRows = [...sealStockRows];
  isDevolucionDialogOpen = false;
  devolucionTipoMov = "";
  devolucionNuevoRandomRegens = 0;
  resetDevSellosRegistradosNuevos();
  document.querySelector<HTMLDialogElement>("#devolucionRechazoDialog")?.close();
  document.querySelector<HTMLDialogElement>("#devolucionImpactConfirmDialog")?.close();
  alert(tipoMov === "RECHAZO" ? "RECHAZO_REGISTRADO" : "DEVOLUCION_RECHAZO_REGISTRADO");
  render();
}

/** Cierra el diálogo de Rep. Interna y limpia su estado. */
function closeRepInternaDialog(): void {
  isRepInternaDialogOpen = false;
  resetRepInternaFormState();
  document.querySelector<HTMLDialogElement>("#repInternaDialog")?.close();
}

/** Delegación de eventos para el diálogo de Rep. Interna. */
function bindRepInternaDialogEvents(): void {
  const dlg = document.querySelector<HTMLDialogElement>("#repInternaDialog");
  if (!dlg) return;

  dlg.addEventListener("change", (e) => {
    const t = e.target as HTMLElement;
    if (t.id === "repIntTurnoSel") {
      repIntTurnoSel = (t as HTMLInputElement).value.trim();
      if (repIntTurnoSel && repIntTurnoSel !== "MANUAL") {
        loadRepIntSellosRegistradosFromTurno(repIntTurnoSel);
      } else {
        repIntSellosRegistrados = [];
      }
      render();
      return;
    }
    if (t.id === "repIntClienteManualSel") {
      repIntClienteManualSel = (t as HTMLSelectElement).value.trim();
      return;
    }
    if (t.hasAttribute("data-rep-int-reg") && t.hasAttribute("data-field")) {
      const id = t.getAttribute("data-rep-int-reg") || "";
      const field = t.getAttribute("data-field") || "";
      const row = repIntSellosRegistrados.find((r) => r.id === id);
      if (!row) return;
      if (field === "selloDanado" && t instanceof HTMLInputElement) {
        row.selloDanado = t.checked;
        return;
      }
      const val = t instanceof HTMLSelectElement ? t.value : t instanceof HTMLInputElement ? t.value : "";
      if (field === "tipoSello") {
        row.tipoSello = val;
        row.codigoSello = "";
        row.caja = "";
        render();
      } else if (field === "codigoSello") {
        row.codigoSello = val.trim();
        const stock = sealStockRows.find((s) => s.codigoSello === row.codigoSello && s.actividad === "USADO");
        if (stock) {
          row.tipoSello = stock.tipoSello;
          row.caja = String(stock.caja);
        }
        render();
      }
      return;
    }
    if (t.hasAttribute("data-rep-int-nuevo") && t.hasAttribute("data-field")) {
      const id = t.getAttribute("data-rep-int-nuevo") || "";
      const field = t.getAttribute("data-field") || "";
      const row = repIntSellosNuevos.find((r) => r.id === id);
      if (!row) return;
      const val = t instanceof HTMLSelectElement ? t.value : t instanceof HTMLInputElement ? t.value : "";
      if (field === "tipoSello") {
        row.tipoSello = val;
        row.codigoSello = "";
        render();
      } else if (field === "codigoSello") {
        row.codigoSello = val.trim();
      }
      return;
    }
    if (t instanceof HTMLInputElement && t.type === "file" && t.hasAttribute("data-rep-int-reg-foto")) {
      const id = t.getAttribute("data-rep-int-reg-foto") || "";
      const file = t.files?.[0];
      if (!file) return;
      void readFileAsDataUrl(file).then((url) => {
        const row = repIntSellosRegistrados.find((r) => r.id === id);
        if (row) row.fotoDataUrl = url;
      });
      return;
    }
    if (t instanceof HTMLInputElement && t.type === "file" && t.hasAttribute("data-rep-int-nuevo-foto")) {
      const id = t.getAttribute("data-rep-int-nuevo-foto") || "";
      const file = t.files?.[0];
      if (!file) return;
      void readFileAsDataUrl(file).then((url) => {
        const row = repIntSellosNuevos.find((r) => r.id === id);
        if (row) row.fotoDataUrl = url;
      });
      return;
    }
  });

  dlg.addEventListener("click", (e) => {
    const btn = (e.target as HTMLElement).closest("button");
    if (!btn) return;
    if (btn.id === "repIntPickInterno") {
      repInternaSubtipoSel = "INTERNO";
      render();
      return;
    }
    if (btn.id === "repIntPickAsistencia") {
      repInternaSubtipoSel = "ASISTENCIA";
      render();
      return;
    }
    if (btn.id === "repIntAddSelloRegistrado") {
      repIntSellosRegistrados.push(createRepIntSelloRegistradoRow());
      render();
      return;
    }
    if (btn.id === "repIntAddSelloNuevo") {
      repIntSellosNuevos.push(createRepIntSelloNuevoRow());
      render();
      return;
    }
    const delReg = (e.target as HTMLElement).closest("button[data-rep-int-reg-del]");
    if (delReg) {
      const id = delReg.getAttribute("data-rep-int-reg-del") || "";
      repIntSellosRegistrados = repIntSellosRegistrados.filter((r) => r.id !== id);
      render();
      return;
    }
    const delNuevo = (e.target as HTMLElement).closest("button[data-rep-int-nuevo-del]");
    if (delNuevo) {
      const id = delNuevo.getAttribute("data-rep-int-nuevo-del") || "";
      repIntSellosNuevos = repIntSellosNuevos.filter((r) => r.id !== id);
      render();
      return;
    }
  });
}

/** Aplica la operación de Rep. Interna al inventario y registra el reporte. */
function performRepInternaSave(): void {
  if (!repInternaSubtipoSel) {
    alert("Seleccione el sub-tipo (Interno / Asistencia).");
    return;
  }
  const obs = (document.querySelector<HTMLTextAreaElement>("#repIntObs")?.value ?? "").trim();
  const usuario = (document.querySelector<HTMLSelectElement>("#repIntUsuario")?.value ?? "").trim();
  const turnoSel = repIntTurnoSel.trim();
  if (!turnoSel) {
    alert("Indique el turno o seleccione MANUAL.");
    return;
  }
  if (turnoSel === "MANUAL" && !repIntClienteManualSel.trim()) {
    alert("Seleccione el cliente manualmente.");
    return;
  }
  if (!usuario) {
    alert("Seleccione usuario que registra.");
    return;
  }
  const ing = turnoSel === "MANUAL" ? undefined : exportIngresoRows.find((x) => x.turno === turnoSel);
  if (turnoSel !== "MANUAL" && !ing) {
    alert("Turno no encontrado en la cola de ingreso de exportación.");
    return;
  }
  const cliente = turnoSel === "MANUAL" ? repIntClienteManualSel.trim() : ing?.cliente || "";
  const naviera = ing?.naviera || "";
  const booking = ing?.booking || "";
  const cont = ing ? ingresoContenedorSimulado(ing) : "";
  const today = new Date().toISOString().slice(0, 10);

  for (const reg of repIntSellosRegistrados) {
    if (!reg.codigoSello.trim()) {
      alert("Todos los sellos registrados deben tener código.");
      return;
    }
  }
  for (const nuevo of repIntSellosNuevos) {
    if (!nuevo.codigoSello.trim()) continue;
    const s = sealStockRows.find(
      (ss) =>
        ss.codigoSello === nuevo.codigoSello.trim() &&
        ss.actividad === "LIBRE" &&
        (!ss.sourceCodigoLote || ss.sourceCodigoLote === "")
    );
    if (!s) {
      alert(`Sello LIBRE manual no encontrado: ${nuevo.codigoSello}`);
      return;
    }
  }

  for (const reg of repIntSellosRegistrados) {
    const code = reg.codigoSello.trim();
    const s = sealStockRows.find((ss) => ss.codigoSello === code && ss.actividad === "USADO");
    if (!s) {
      alert(`Sello USADO no encontrado: ${code}`);
      return;
    }
    if (cliente) s.clienteFinal = cliente;
    if (reg.selloDanado) {
      s.actividad = "ROTO";
      s.danado = "SI";
      s.inhabilitado = true;
      s.estatus = "INHABILITADO";
      s.observacionInhabilitacion = "Rep. interna — sello dañado";
      s.usuarioInhabilitacion = usuario;
      appendStockComment(s, "Dañado internamente en patio");
      if (obs) appendStockComment(s, obs);
    }
  }

  for (const nuevo of repIntSellosNuevos) {
    const code = nuevo.codigoSello.trim();
    if (!code) continue;
    const s = sealStockRows.find(
      (ss) =>
        ss.codigoSello === code &&
        ss.actividad === "LIBRE" &&
        (!ss.sourceCodigoLote || ss.sourceCodigoLote === "")
    );
    if (!s) continue;
    s.actividad = "USADO";
    s.usadoOrigen = "EXP";
    s.estatus = "EXPORTACION";
    s.booking = booking;
    s.contenedor = cont;
    s.fechaDespachoContenedor = today;
    if (cliente) s.clienteFinal = cliente;
    appendStockComment(s, `Rep. interna — sello nuevo asignado${cont ? ` a contenedor ${cont}` : ""}.`);
    if (obs) appendStockComment(s, obs);
  }

  const danList = repIntSellosRegistrados.filter((r) => r.selloDanado).map((r) => r.codigoSello).filter(Boolean);
  const nueList = repIntSellosNuevos.map((n) => n.codigoSello).filter(Boolean);

  const sellosPorTipoRep: Record<string, string> = {};
  for (const reg of repIntSellosRegistrados) {
    const t = (reg.tipoSello || "").trim().toUpperCase();
    const c = (reg.codigoSello || "").trim();
    if (t && c && !sellosPorTipoRep[t]) sellosPorTipoRep[t] = c;
  }
  for (const nuevo of repIntSellosNuevos) {
    const t = (nuevo.tipoSello || "").trim().toUpperCase();
    const c = (nuevo.codigoSello || "").trim();
    if (t && c && !sellosPorTipoRep[t]) sellosPorTipoRep[t] = c;
  }

  devolucionReportRows.push({
    id: crypto.randomUUID(),
    fechaRegistro: today,
    tipoMovimiento: "REP_INTERNA",
    escenario: "OTRO",
    contenedor: cont,
    naviera,
    deposito: ing?.patio || "",
    booking,
    turno: turnoSel,
    tipoContenedor: "",
    fechaIngreso: today,
    fechaSalida: "",
    fechaInspeccion: today,
    tipoSello: repIntSellosRegistrados[0]?.tipoSello || "",
    selloDevuelto: danList.join(", ") || "-",
    selloNuevo: nueList.join(", ") || "-",
    cajaSelloDevuelto: "",
    cajaSelloNuevo: "",
    usuarioIngreso: usuario,
    motivo:
      turnoSel === "MANUAL"
        ? `Rep. interna (${repInternaSubtipoSel === "ASISTENCIA" ? "Asistencia" : "Interno"}) — manual`
        : `Rep. interna (${repInternaSubtipoSel === "ASISTENCIA" ? "Asistencia" : "Interno"})`,
    inspector: "-",
    comentario: obs,
    regresaSelloFisico: true,
    estatusSelloFisico: "OPERATIVO",
    estadoSinEntregaFisica: "",
    reposicion: nueList.length > 0,
    selloDanado: danList.length > 0,
    evidenciaDevuelto: "",
    evidenciaEnviado: "",
    regresaSelloTxt: "SI",
    missingTxt: "NO APLICA",
    repInternaEstado: turnoSel === "MANUAL" ? "MANUAL" : "AUTO",
    sellosPorTipo: sellosPorTipoRep,
    repInternaSubtipo: repInternaSubtipoSel
  });

  filteredSealRows = [...sealStockRows];
  closeRepInternaDialog();
  alert("REP_INTERNA_REGISTRADA");
  render();
}

/** Edición de sellos desde Ingreso / Salida de exportación. */
type ExportEditSellosSource = "ingreso" | "salida";
type ExportEditSellosSubtipo = "INTERNO" | "ASISTENCIA";
let exportEditSellosContext: { source: ExportEditSellosSource; rowId: string } | null = null;
let isExportEditSellosPanelOpen = false;
let exportEditSellosSubtipo: ExportEditSellosSubtipo | "" = "";

function closeExportEditSellosPanel(): void {
  isExportEditSellosPanelOpen = false;
  exportEditSellosContext = null;
  exportEditSellosSubtipo = "";
}

function stockSellosUsadosPorBookingContenedor(booking: string, contenedor: string): SealStockRow[] {
  const b = booking.trim();
  const c = contenedor.trim();
  return sealStockRows
    .filter(
      (s) =>
        s.actividad === "USADO" &&
        ((c && s.contenedor === c) || (b && s.booking === b))
    )
    .sort((a, b2) => a.codigoSello.localeCompare(b2.codigoSello));
}

/** Interno ≈ exportación; Asistencia ≈ comentarios/DP o tipo kit seguridad (demo). */
function sealMatchesExportEditSubtipo(s: SealStockRow, subtipo: ExportEditSellosSubtipo): boolean {
  const comments = (s.comentarios || "").toUpperCase();
  const isAsist =
    comments.includes("ASISTENCIA") ||
    comments.includes(" DP ") ||
    comments.startsWith("DP") ||
    normalizeSealTipo(s.tipoSello) === "KIT DE SEGURIDAD";
  return subtipo === "ASISTENCIA" ? isAsist : !isAsist;
}

function openExportEditSellosPanel(
  subtipo: ExportEditSellosSubtipo,
  source: ExportEditSellosSource,
  rowId: string
): void {
  if (currentScreen !== "exportacionIngreso" && currentScreen !== "exportacionSalida") return;
  if (source === "ingreso") {
    const ing = exportIngresoRows.find((r) => r.id === rowId);
    if (!ing) {
      alert("Registro de ingreso no encontrado.");
      return;
    }
  } else {
    const sal = exportSalidaRows.find((r) => r.id === rowId);
    if (!sal) {
      alert("Registro de salida no encontrado.");
      return;
    }
  }
  exportEditSellosContext = { source, rowId };
  exportEditSellosSubtipo = subtipo;
  isExportEditSellosPanelOpen = true;
  render();
}

function buildExportEditInscreenPanel(expectedSource: ExportEditSellosSource): string {
  if (
    !isExportEditSellosPanelOpen ||
    !exportEditSellosContext ||
    exportEditSellosContext.source !== expectedSource ||
    !exportEditSellosSubtipo
  ) {
    return "";
  }
  const title =
    exportEditSellosSubtipo === "ASISTENCIA" ? "Editar Sello Asistencia" : "Editar Sellos Interno";
  const subLabel = exportEditSellosSubtipo === "ASISTENCIA" ? "Asistencia" : "Interno";
  let metaLine = "";
  let sellos: SealStockRow[] = [];
  if (expectedSource === "ingreso") {
    const ing = exportIngresoRows.find((r) => r.id === exportEditSellosContext!.rowId);
    if (ing) {
      metaLine = `Turno ${ing.turno} · ${ing.cliente} · Booking ${ing.booking} · ${ing.naviera}`;
      sellos = stockSellosUsadosPorBookingContenedor(ing.booking, ing.contenedor).filter((s) =>
        sealMatchesExportEditSubtipo(s, exportEditSellosSubtipo as ExportEditSellosSubtipo)
      );
    }
  } else {
    const sal = exportSalidaRows.find((r) => r.id === exportEditSellosContext!.rowId);
    if (sal) {
      metaLine = `Contenedor ${sal.contenedor} · Booking ${sal.booking} · ${sal.naviera}`;
      sellos = stockSellosUsadosPorBookingContenedor(sal.booking, sal.contenedor).filter((s) =>
        sealMatchesExportEditSubtipo(s, exportEditSellosSubtipo as ExportEditSellosSubtipo)
      );
    }
  }
  const rowsHtml =
    sellos
      .map(
        (s) => `<tr>
        <td>${escapeHtml(s.tipoSello)}</td>
        <td>${escapeHtml(s.codigoSello)}</td>
        <td>${escapeHtml(String(s.caja))}</td>
        <td>${escapeHtml(s.actividad)}</td>
        <td>${escapeHtml(s.danado)}</td>
      </tr>`
      )
      .join("") || `<tr><td colspan="5">Sin sellos ${subLabel.toLowerCase()} asociados a este registro.</td></tr>`;

  const usuarioOpts = usuarioRegistroOpciones.map((u) => `<option value="${u}">${u}</option>`).join("");

  return `
    <div class="export-edit-inscreen-backdrop" data-export-edit-backdrop="1">
      <div class="export-edit-inscreen-panel" role="dialog" aria-modal="true" aria-labelledby="exportEditPanelTitle">
        <h2 id="exportEditPanelTitle">${title}</h2>
        <p class="devolucion-hint">Edición de sellos — ${subLabel}.</p>
        ${metaLine ? `<p class="export-edit-meta">${escapeHtml(metaLine)}</p>` : ""}
        <section class="card" style="margin-top:10px;padding:10px">
          <h4 style="margin:0 0 8px;font-size:14px">Sellos registrados (${subLabel})</h4>
          <div class="table-wrap">
            <table>
              <thead><tr><th>Tipo</th><th>Código</th><th>Caja</th><th>Actividad</th><th>Dañado</th></tr></thead>
              <tbody>${rowsHtml}</tbody>
            </table>
          </div>
        </section>
        <section class="card" style="margin-top:10px;padding:10px">
          <label class="devolucion-field-full">Observaciones
            <textarea id="exportEditObs" rows="2" placeholder="Observaciones"></textarea>
          </label>
          <label>Usuario que registra
            <select id="exportEditUsuario">
              <option value="">Seleccione...</option>
              ${usuarioOpts}
            </select>
          </label>
        </section>
        <div class="modal-actions">
          <button type="button" class="btn secondary" id="cancelExportEditSellos">Cancelar</button>
          <button type="button" class="btn" id="confirmExportEditSellos">Guardar cambios</button>
        </div>
      </div>
    </div>`;
}

let manualExportSealRows: ExportSealFormRow[] = [];
interface ManualExportServiceRow {
  id: string;
  nombreServicio: string;
}
let manualExportServiceRows: ManualExportServiceRow[] = [];
let exportNoAplicaSellosManual = false;
let exportNoAplicaServiciosManual = true;

interface ManualExportFormDraft {
  deposito: string;
  naviera: string;
  exportador: string;
  empresaTransporte: string;
  placa: string;
  cedula: string;
  nombreChofer: string;
  booking: string;
  cantCont: string;
  tipoCont: string;
  itinerario: string;
  codigoNave: string;
  motivo: string;
  navieraTransf: string;
  contenedor: string;
  producto: string;
}

function emptyManualExportDraft(): ManualExportFormDraft {
  return {
    deposito: "RFS 1",
    naviera: "",
    exportador: "",
    empresaTransporte: "",
    placa: "",
    cedula: "",
    nombreChofer: "",
    booking: "",
    cantCont: "1",
    tipoCont: "",
    itinerario: "",
    codigoNave: "",
    motivo: "",
    navieraTransf: "",
    contenedor: "",
    producto: ""
  };
}

let manualExportDraft: ManualExportFormDraft = emptyManualExportDraft();

function captureManualExportDraftFromDom(): void {
  if (!document.querySelector("#exportManualDialog")) return;
  const sel = <T extends HTMLElement>(id: string) => document.querySelector<T>(`#${id}`);
  manualExportDraft.deposito = sel<HTMLSelectElement>("mexpDeposito")?.value ?? manualExportDraft.deposito;
  manualExportDraft.naviera = sel<HTMLSelectElement>("mexpNaviera")?.value ?? "";
  manualExportDraft.exportador = sel<HTMLInputElement>("mexpExportador")?.value ?? "";
  manualExportDraft.empresaTransporte = sel<HTMLInputElement>("mexpEmpresaTransporte")?.value ?? "";
  manualExportDraft.placa = sel<HTMLInputElement>("mexpPlaca")?.value ?? "";
  manualExportDraft.cedula = sel<HTMLInputElement>("mexpCedula")?.value ?? "";
  manualExportDraft.nombreChofer = sel<HTMLInputElement>("mexpNombreChofer")?.value ?? "";
  manualExportDraft.booking = sel<HTMLInputElement>("mexpBooking")?.value ?? "";
  manualExportDraft.cantCont = sel<HTMLInputElement>("mexpCantCont")?.value ?? "1";
  manualExportDraft.tipoCont = sel<HTMLSelectElement>("mexpTipoCont")?.value ?? "";
  manualExportDraft.itinerario = sel<HTMLSelectElement>("mexpItinerario")?.value ?? "";
  manualExportDraft.codigoNave = sel<HTMLInputElement>("mexpCodigoNave")?.value ?? "";
  manualExportDraft.motivo = sel<HTMLSelectElement>("mexpMotivo")?.value ?? "";
  manualExportDraft.navieraTransf = sel<HTMLSelectElement>("mexpNavieraTransf")?.value ?? "";
  manualExportDraft.contenedor = sel<HTMLInputElement>("mexpContenedor")?.value ?? "";
  manualExportDraft.producto = sel<HTMLInputElement>("mexpProducto")?.value ?? "";
}
const navieroReportRows: NavieroReportRow[] = [];

const fixedTurnData: ExportTurnData = {
  turno: "TEX-1234567",
  codigoContenedor: "TEMU1234567",
  estadoTurno: "ABIERTO",
  empresaTransporte: "ATCOTRANS",
  cedulaChofer: "0953662566",
  nombreChofer: "Liskeyla Macias Ramos",
  placaVehiculo: "QAZ-1234",
  lugarDestino: "JAPON",
  booking: "GYE12345678",
  cantidadContenedores: "1",
  tipoContenedor: "40 HD",
  deposito: "RFS 1",
  lineaNaviera: "SEABOARD",
  exportador: "ATCOTRANS",
  itinerario: "VACIO",
  motivo: "VACIO",
  codigoNave: "12345",
  producto: "",
  comodity: "",
  observacionesIngreso: ""
};

const requiredExcelHeaders = [
  "NAVIERA",
  "DEPOSITO",
  "TIPO DE SELLO",
  "LOTE",
  "SERIE DESDE",
  "SERIE HASTA",
  "TEXTO POSTERIOR SECUENCIA",
  "# CAJA"
];

function normalizeHeader(value: string): string {
  return value.replace(/\s+/g, " ").trim().toUpperCase();
}

function buildSealCode(secuencia: string, textoPosterior: string): string {
  const posterior = textoPosterior.trim();
  return posterior ? `${secuencia}${posterior}` : `${secuencia}`;
}

/** Serie desde/hasta tal como se muestra en Carga: secuencia + texto posterior concatenado. */
function serieDesdeConPosterior(lot: Pick<LotRow, "secuenciaInicial" | "textoPosterior">): string {
  return buildSealCode(lot.secuenciaInicial, lot.textoPosterior);
}

function serieHastaConPosterior(lot: Pick<LotRow, "secuenciaFinal" | "textoPosterior">): string {
  return buildSealCode(lot.secuenciaFinal, lot.textoPosterior);
}

/** Columna que indica si el lote sigue en bodega o ya fue despachado (persona, solicitante, garita/depósito). */
function formatLotUbicacionDespacho(lot: LotRow): string {
  if (lot.estado === "DISPONIBLE") {
    return `En bodega — ${lot.bodega || "-"}`;
  }
  const persona = lot.despachoPersona?.trim();
  const solicitado = lot.despachoSolicitadoPor?.trim();
  const deposito = lot.despachoGaritaDeposito?.trim();
  if (persona || solicitado || deposito) {
    const parts: string[] = ["Despachado"];
    if (persona) parts.push(`a ${persona}`);
    if (solicitado) parts.push(`solicitado por ${solicitado}`);
    if (deposito) parts.push(`garita / depósito ${deposito}`);
    return parts.join(" · ");
  }
  return lot.bodega?.trim() ? lot.bodega : "Despachado";
}

function buildCodigoLote(secuenciaInicial: string, secuenciaFinal: string, textoPosterior: string): string {
  const posterior = textoPosterior.trim();
  return posterior ? `${secuenciaInicial}-${secuenciaFinal}${posterior}` : `${secuenciaInicial}-${secuenciaFinal}`;
}

function parseSerie(serie: string): { prefix: string; num: number; width: number } | null {
  const match = serie.trim().match(/^(.*?)(\d+)$/);
  if (!match) return null;
  const [, prefix, digits] = match;
  return { prefix, num: Number(digits), width: digits.length };
}

function isSerieRangeValid(desde: string, hasta: string): boolean {
  const d = parseSerie(desde);
  const h = parseSerie(hasta);
  if (!d || !h) return true;
  if (d.prefix !== h.prefix) return true;
  return h.num >= d.num;
}

function expandSerieRange(desde: string, hasta: string): string[] {
  const d = parseSerie(desde);
  const h = parseSerie(hasta);
  if (!d || !h || d.prefix !== h.prefix || h.num < d.num) {
    return [desde];
  }
  const list: string[] = [];
  for (let n = d.num; n <= h.num; n += 1) {
    list.push(`${d.prefix}${String(n).padStart(d.width, "0")}`);
  }
  return list;
}

function downloadTemplateExcel(): void {
  const sample = [
    requiredExcelHeaders,
    ["ONE", "RFS1", "KIT DE SEGURIDAD", "A040", 4218, 4318, "", 193]
  ];
  const ws = XLSX.utils.aoa_to_sheet(sample);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Plantilla");
  XLSX.writeFile(wb, "plantilla_sellos_precintos.xlsx");
}

function exportTableByIdToExcel(tableId: string, fileName: string, sheetName: string): void {
  const table = document.querySelector<HTMLTableElement>(`#${tableId}`);
  if (!table) return;
  const ws = XLSX.utils.table_to_sheet(table, { raw: true });
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, fileName);
}

function exportAoaToExcel(aoa: Array<Array<string | number | boolean>>, fileName: string, sheetName: string): void {
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, sheetName);
  XLSX.writeFile(wb, fileName);
}

function mapExcelRowsToLots(rows: Record<string, unknown>[]): LotRow[] {
  const getValue = (row: Record<string, unknown>, header: string): unknown => {
    const normalizedTarget = normalizeHeader(header);
    const key = Object.keys(row).find((k) => normalizeHeader(k) === normalizedTarget);
    return key ? row[key] : "";
  };

  return rows.map((row) => {
    const naviera = String(getValue(row, "NAVIERA") ?? "").trim();
    const deposito = String(getValue(row, "DEPOSITO") ?? "").trim();
    const tipoSello = String(getValue(row, "TIPO DE SELLO") ?? "").trim();
    const lote = String(getValue(row, "LOTE") ?? "").trim();
    const secuenciaInicial = String(getValue(row, "SERIE DESDE") ?? "").trim();
    const secuenciaFinal = String(getValue(row, "SERIE HASTA") ?? "").trim();
    const textoPosterior = String(getValue(row, "TEXTO POSTERIOR SECUENCIA") ?? "").trim();
    const caja = Number(getValue(row, "# CAJA") ?? 0);
    const codigoLote = buildCodigoLote(secuenciaInicial, secuenciaFinal, textoPosterior);
    return {
      id: crypto.randomUUID(),
      fechaRegistro: new Date().toISOString().slice(0, 10),
      estado: "DISPONIBLE",
      codigoLote,
      naviera,
      patio: deposito,
      tipoSello,
      lote,
      secuenciaInicial,
      secuenciaFinal,
      textoPosterior,
      caja,
      bodega: "Bodega Central"
    };
  });
}

async function readExcelFile(file: File): Promise<LotRow[]> {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array" });
  const ws = wb.Sheets[wb.SheetNames[0]];
  if (!ws) {
    throw new Error("EMPTY_EXCEL");
  }
  const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(ws, { defval: "" });
  if (rows.length === 0) {
    throw new Error("EMPTY_EXCEL");
  }
  const headers = Object.keys(rows[0]).map((h) => normalizeHeader(h));
  const missing = requiredExcelHeaders.filter((h) => !headers.includes(h));
  if (missing.length > 0) {
    throw new Error(`MISSING_REQUIRED_COLUMNS: ${missing.join(", ")}`);
  }
  const parsed = mapExcelRowsToLots(rows);
  const invalidRange = parsed.find((r) => !r.secuenciaInicial || !r.secuenciaFinal || !isSerieRangeValid(r.secuenciaInicial, r.secuenciaFinal));
  if (invalidRange) {
    throw new Error("INVALID_SEQUENCE_RANGE");
  }
  return parsed;
}

function simularDespachoIngresosAExportSalida(): void {
  if (exportIngresoRows.length === 0) {
    alert("No hay ingresos de exportacion pendientes para despachar.");
    return;
  }
  const portero = new Date().toISOString().slice(0, 19).replace("T", " ");
  exportIngresoRows.forEach((ing) => {
    exportSalidaRows.push({
      id: crypto.randomUUID(),
      eir: `EIR-${ing.id.replace(/-/g, "").slice(0, 12)}`,
      cliente: ing.cliente,
      patio: ing.patio,
      usuarioIngreso: "DESPACHO_SIMULADO",
      nombreChofer: ing.nombreChofer,
      cedulaChofer: "-",
      placaVehiculo: ing.placaVehiculo,
      booking: ing.booking,
      contenedor: ing.contenedor || "-",
      codigoRfs: ing.codigoRfs,
      naviera: ing.naviera,
      eirInspeccion: "-",
      fechaIngreso: ing.fechaIngreso,
      fechaIngresoPortero: portero
    });
  });
  exportIngresoRows.length = 0;
}

function render(): void {
  seedCatalogIfEmpty();
  const exportMenuOpen = currentScreen === "exportacionIngreso" || currentScreen === "exportacionSalida";
  const flatMenuLis = menuOptionsFlat
    .map((item) => {
      const key =
        item === "Carga de Caja de Lotes de Sellos"
          ? "carga"
          : item === "Reporte de Stock Sellos y Precintos"
            ? "reporte"
            : item === "Catalogos para sellos"
              ? "catalogosSellos"
              : item === "Reporte de sellos Navieros"
                ? "naviera"
                : item === "Reporte de rechazo o devolucion de Sellos/Precinto"
                  ? "reporteDevolucion"
                  : "";
      const active =
        (key === "carga" && currentScreen === "carga") ||
        (key === "reporte" && currentScreen === "reporte") ||
        (key === "naviera" && currentScreen === "naviera") ||
        (key === "reporteDevolucion" && currentScreen === "reporteDevolucion") ||
        (key === "catalogosSellos" && currentScreen === "catalogosSellos");
      return `<li class="menu-item ${active ? "active" : ""}" data-menu="${item}" data-screen="${key}">${item}</li>`;
    })
    .join("");

  const menuItems = `
    ${flatMenuLis}
    <li class="menu-group">
      <details class="menu-details" ${exportMenuOpen ? "open" : ""}>
        <summary class="menu-summary" data-menu="Exportacion">Exportación</summary>
        <ul class="menu-submenu">
          <li class="menu-item submenu-item ${currentScreen === "exportacionIngreso" ? "active" : ""}" data-menu="Ingreso de exportacion" data-screen="exportacionIngreso">Ingreso de exportación</li>
          <li class="menu-item submenu-item ${currentScreen === "exportacionSalida" ? "active" : ""}" data-menu="Salida de exportacion" data-screen="exportacionSalida">Salida de exportación</li>
        </ul>
      </details>
    </li>
  `;

  const cargaTotalPages = Math.max(1, Math.ceil(filteredLots.length / cargaPageSize));
  const safeCargaPage = Math.min(cargaPage, cargaTotalPages);
  const paginatedCargaLots = filteredLots.slice(
    (safeCargaPage - 1) * cargaPageSize,
    safeCargaPage * cargaPageSize
  );

  const cargaPageButtons = buildCompactPageButtonsHtml(cargaTotalPages, safeCargaPage, "data-carga-page");

  const tableRows = paginatedCargaLots
    .map(
      (row) => `
      <tr>
        <td><input type="checkbox" name="selectedLot" value="${row.id}" ${selectedLotIds.has(row.id) ? "checked" : ""} /></td>
        <td>${row.fechaRegistro}</td>
        <td><span class="badge ${row.estado === "DISPONIBLE" ? "ok" : "warn"}">${row.estado}</span></td>
        <td>${row.codigoLote}</td>
        <td>${row.naviera}</td>
        <td>${row.patio}</td>
        <td>${row.tipoSello}</td>
        <td>${row.lote}</td>
        <td>${serieDesdeConPosterior(row)}</td>
        <td>${serieHastaConPosterior(row)}</td>
        <td>${expandSerieRange(row.secuenciaInicial, row.secuenciaFinal).length}</td>
        <td>${row.caja}</td>
        <td>${formatLotUbicacionDespacho(row)}</td>
        <td>
          <button class="btn small ${row.estado === "DESPACHADO" ? "disabled" : ""}" data-edit="${row.id}" ${
            row.estado === "DESPACHADO" ? "disabled" : ""
          }>Editar</button>
          <button class="btn small danger" data-delete="${row.id}">Eliminar</button>
        </td>
      </tr>`
    )
    .join("");

  const navieraOptions = Array.from(new Set([...navierasManual, ...lots.map((l) => l.naviera)])).sort();
  const patioOptions = Array.from(new Set([...patiosManual, ...lots.map((l) => l.patio)])).sort();
  const tipoSelloFilterOptions = Array.from(new Set([...sealTypes, ...lots.map((l) => l.tipoSello)])).sort();
  const allFilteredSelected =
    filteredLots.length > 0 && filteredLots.every((r) => selectedLotIds.has(r.id));

  const warehousePreviewRows = lots.filter((r) => selectedLotIds.has(r.id));
  const warehouseTableHtml = warehousePreviewRows
    .map(
      (row) => `
    <tr>
      <td>${row.naviera}</td>
      <td>${row.tipoSello}</td>
      <td>${row.codigoLote}</td>
      <td>${row.patio}</td>
      <td>${row.estado}</td>
    </tr>`
    )
    .join("");

  const previewTable = previewRows
    .map(
      (row, i) => `
      <tr>
        <td>${row.naviera}</td>
        <td>${row.patio}</td>
        <td>${row.tipoSello}</td>
        <td>${row.lote}</td>
        <td><input data-pi="${i}" data-field="secuenciaInicial" value="${row.secuenciaInicial}" /></td>
        <td><input data-pi="${i}" data-field="secuenciaFinal" value="${row.secuenciaFinal}" /></td>
        <td><input data-pi="${i}" data-field="textoPosterior" value="${row.textoPosterior}" /></td>
        <td>${expandSerieRange(row.secuenciaInicial, row.secuenciaFinal).length}</td>
        <td>${row.caja}</td>
        <td><button class="btn small danger" data-remove-preview="${i}">Eliminar</button></td>
      </tr>`
    )
    .join("");

  const dispatchRowsHtml = dispatchRows
    .map((row, i) => {
      const availableLots = lots.filter(
        (l) =>
          l.estado === "DISPONIBLE" &&
          (!row.tipoSello || l.tipoSello === row.tipoSello) &&
          (!row.caja || String(l.caja) === row.caja)
      );
      const cajaOptions = Array.from(
        new Set(
          lots
            .filter((l) => l.estado === "DISPONIBLE" && (!row.tipoSello || l.tipoSello === row.tipoSello))
            .map((l) => String(l.caja))
        )
      );
      return `
      <div class="dispatch-block">
        <div class="dispatch-grid">
          <label>Tipo de Sello
            <select data-dispatch-index="${i}" data-field="tipoSello">
              <option value="">Seleccione un tipo...</option>
              ${sealTypes
                .map((t) => `<option value="${t}" ${row.tipoSello === t ? "selected" : ""}>${t}</option>`)
                .join("")}
            </select>
          </label>
          <label># Caja
            <select data-dispatch-index="${i}" data-field="caja">
              <option value="">Seleccione una caja...</option>
              ${cajaOptions
                .map((c) => `<option value="${c}" ${row.caja === c ? "selected" : ""}>${c}</option>`)
                .join("")}
            </select>
          </label>
          <label>Codigo de Lote
            <select data-dispatch-index="${i}" data-field="codigoLote">
              <option value="">Seleccione un Codigo...</option>
              ${availableLots
                .map(
                  (l) =>
                    `<option value="${l.codigoLote}" ${row.codigoLote === l.codigoLote ? "selected" : ""}>${l.codigoLote}</option>`
                )
                .join("")}
            </select>
          </label>
          <div class="inline-btns">
            <button class="btn danger small" data-remove-dispatch="${i}">Eliminar</button>
          </div>
          <label>Naviera
            <input value="${row.naviera}" readonly />
          </label>
          <label>Deposito Destino
            <input value="${row.depositoDestino}" readonly />
          </label>
          <label>Despachado a
            <select data-dispatch-index="${i}" data-field="despachadoA">
              <option value="">Seleccione su nombre...</option>
              ${dispatchedToUsers
                .map((u) => `<option value="${u}" ${row.despachadoA === u ? "selected" : ""}>${u}</option>`)
                .join("")}
            </select>
          </label>
          <label>Solicitado por
            <select data-dispatch-index="${i}" data-field="solicitadoPor">
              <option value="">Seleccione una persona...</option>
              ${requestedByUsers
                .map((u) => `<option value="${u}" ${row.solicitadoPor === u ? "selected" : ""}>${u}</option>`)
                .join("")}
            </select>
          </label>
          <label>Serie Desde
            <input value="${row.secuenciaInicial}" readonly />
          </label>
          <label>Serie Hasta
            <input value="${row.secuenciaFinal}" readonly />
          </label>
        </div>
      </div>`;
    })
    .join("");

  const canDispatch =
    dispatchRows.length > 0 &&
    dispatchRows.every(
      (r) =>
        r.tipoSello &&
        r.caja &&
        r.codigoLote &&
        r.despachadoA &&
        r.solicitadoPor &&
        r.naviera &&
        r.depositoDestino &&
        r.secuenciaInicial &&
        r.secuenciaFinal
    );

  const reportNavieraOptions = Array.from(new Set(sealStockRows.map((r) => r.naviera))).sort();
  const reportTipoSelloOptions = Array.from(new Set(sealStockRows.map((r) => r.tipoSello))).sort();
  const reportPatioOptions = Array.from(new Set(sealStockRows.map((r) => r.patio))).sort();
  const reportActividadOptions: SealActivity[] = ["LIBRE", "USADO", "ROTO", "DEVUELTO", "REPOSICION"];
  const reportTotalPages = Math.max(1, Math.ceil(filteredSealRows.length / reportPageSize));
  const safeReportPage = Math.min(reportPage, reportTotalPages);
  const paginatedSealRows = filteredSealRows.slice(
    (safeReportPage - 1) * reportPageSize,
    safeReportPage * reportPageSize
  );

  const stockRowsHtml = paginatedSealRows
    .map(
      (row) => {
        const estatus = deriveSealEstatus(row);
        const actividadUI = deriveSealActividadUI(row);
        const observacionFull = [row.observacionInhabilitacion, row.comentarios].filter(Boolean).join(" | ");
        const observacionShort = observacionFull.length > 60 ? `${observacionFull.slice(0, 60)}…` : observacionFull;
        const selloDevTxt = row.selloDevueltoTxt || "-";
        const clienteCol = (row.clienteNotaSeLoLlevo && row.clienteNotaSeLoLlevo.trim())
          ? row.clienteNotaSeLoLlevo
          : (row.clienteFinal || "-");
        const salioPatio = row.estadoPatio === "SALIO_PATIO";
        const estatusCellHtml = salioPatio
          ? `<span class="badge ${sealEstatusBadgeClass(estatus)} estatus-readonly" title="Bloqueado: contenedor salió del patio">${SEAL_ESTATUS_OPTIONS.find((o) => o.value === estatus)?.label ?? estatus}</span>`
          : `<select data-estatus="${row.id}" class="estatus-select estatus-${estatus.toLowerCase()}">
              ${SEAL_ESTATUS_OPTIONS.map(
                (op) =>
                  `<option value="${op.value}" ${estatus === op.value ? "selected" : ""}>${op.label}</option>`
              ).join("")}
            </select>`;
        const actividadCellHtml = salioPatio
          ? `<span class="badge actividad-readonly actividad-${actividadUI.toLowerCase()}" title="Bloqueado: contenedor salió del patio">${SEAL_ACTIVIDAD_UI_OPTIONS.find((o) => o.value === actividadUI)?.label ?? actividadUI}</span>`
          : `<select data-actividad-ui="${row.id}" class="actividad-select actividad-${actividadUI.toLowerCase()}">
              ${SEAL_ACTIVIDAD_UI_OPTIONS.map(
                (op) =>
                  `<option value="${op.value}" ${actividadUI === op.value ? "selected" : ""}>${op.label}</option>`
              ).join("")}
            </select>`;
        return `
    <tr>
      <td>${row.naviera}</td>
      <td>${row.tipoSello}</td>
      <td>${row.codigoSello}</td>
      <td>${row.caja}</td>
      <td>${actividadCellHtml}</td>
      <td>${row.fechaDespachoCaja}</td>
      <td>${row.usuarioDespachoCaja}</td>
      <td>${row.solicitadoPor}</td>
      <td>${row.despachadoA}</td>
      <td>${row.depositoDestino}</td>
      <td>${row.contenedor || "-"}</td>
      <td>${row.booking || "-"}</td>
      <td>${row.fechaDespachoContenedor || "-"}</td>
      <td>${row.estadoPatio || "-"}</td>
      <td>${row.usuarioInhabilitacion || "-"}</td>
      <td title="${observacionFull.replace(/"/g, "'")}">${observacionShort || "-"}</td>
      <td>${estatusCellHtml}</td>
      <td>${escapeHtml(clienteCol)}</td>
      <td>${escapeHtml(selloDevTxt)}</td>
    </tr>`;
      }
    )
    .join("");

  const libreByTipoNav = (nav: "ONE" | "SEABOARD") =>
    sealStockRows
      .filter((r) => r.actividad === "LIBRE" && normalizeNavieraName(r.naviera) === nav)
      .reduce<Record<string, number>>((acc, row) => {
        acc[row.tipoSello] = (acc[row.tipoSello] ?? 0) + 1;
        return acc;
      }, {});
  const libreOneByTipo = libreByTipoNav("ONE");
  const libreSeaboardByTipo = libreByTipoNav("SEABOARD");
  const libreTipoCardsHtml = (rec: Record<string, number>, variant: "one" | "seaboard") =>
    Object.entries(rec)
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(
        ([tipo, total]) => `
      <article class="count-card count-card--indicator count-card--indicator-${variant}">
        <h4 class="count-card__label">${escapeHtml(tipo)}</h4>
        <p class="count-card__value"><span class="count-card__number">${total}</span></p>
      </article>`
      )
      .join("") ||
    `<span class="count-empty count-empty--indicators">Sin sellos <strong>LIBRE</strong> para esta naviera.</span>`;
  const libreOneCardsHtml = libreTipoCardsHtml(libreOneByTipo, "one");
  const libreSeaboardCardsHtml = libreTipoCardsHtml(libreSeaboardByTipo, "seaboard");

  const pageButtons = buildCompactPageButtonsHtml(reportTotalPages, safeReportPage, "data-report-page");

  const editingLot = editingLotId ? lots.find((l) => l.id === editingLotId) ?? null : null;

  const cargaScreen = `
    <header><h1>Carga de Caja de Lotes de Sellos</h1></header>
    <input id="excelUpload" type="file" accept=".xlsx" hidden />
    <div class="rfs-report-layout">
      <aside class="rfs-report-sidebar">
        <div class="rfs-filtros-card">
          <h3>FILTROS</h3>
          <div class="rfs-filtros-body">
            <label>Desde<input id="fDesde" type="date" value="${cargaFilterState.desde}" /></label>
            <label>Hasta<input id="fHasta" type="date" value="${cargaFilterState.hasta}" /></label>
            <label>Naviera
              <select id="fNaviera">
                <option value="">Todas las Navieras</option>
                ${navieraOptions
                  .map((n) => `<option value="${n}" ${cargaFilterState.naviera === n ? "selected" : ""}>${n}</option>`)
                  .join("")}
              </select>
            </label>
            <label>Tipo de Patio
              <select id="fTipoPatio">
                <option value="">Todos</option>
                ${patioOptions
                  .map((p) => `<option value="${p}" ${cargaFilterState.tipoPatio === p ? "selected" : ""}>${p}</option>`)
                  .join("")}
              </select>
            </label>
            <label>Tipo de Sello
              <select id="fTipoSello">
                <option value="">Todos</option>
                ${tipoSelloFilterOptions
                  .map((t) => `<option value="${t}" ${cargaFilterState.tipoSello === t ? "selected" : ""}>${t}</option>`)
                  .join("")}
              </select>
            </label>
            <label>Estado
              <select id="fEstado">
                <option value="">Todos</option>
                <option value="DISPONIBLE" ${cargaFilterState.estado === "DISPONIBLE" ? "selected" : ""}>DISPONIBLE</option>
                <option value="DESPACHADO" ${cargaFilterState.estado === "DESPACHADO" ? "selected" : ""}>DESPACHADO</option>
              </select>
            </label>
            <label>Código de lote
              <input
                id="fCodigoLote"
                type="search"
                placeholder="Buscar codigo de lote"
                list="fCodigoLoteList"
                value="${escapeHtml(cargaFilterState.codigoLote)}"
              />
            </label>
            <datalist id="fCodigoLoteList">
              ${Array.from(new Set(lots.map((l) => l.codigoLote).filter(Boolean)))
                .sort()
                .map((c) => `<option value="${escapeHtml(c)}"></option>`)
                .join("")}
            </datalist>
            <button class="btn" id="applyFilter">Filtrar</button>
          </div>
        </div>
      </aside>

      <div class="rfs-report-main">
        <div class="rfs-report-toolbar rfs-toolbar-carga">
          <button class="btn rfs-btn-importar" id="openImport">Importar Sellos de forma masiva</button>
          <button class="btn rfs-btn-plantilla" id="downloadTemplate">Descargar Plantilla de Excel</button>
          <button class="btn rfs-btn-bodega" id="changeWarehouse">Cambio de Bodega</button>
          <button class="btn rfs-btn-despachar" id="dispatchLot">Despachar Caja</button>
          <div class="rfs-toolbar-break"></div>
          <button class="btn excel" id="exportCargaExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyCargaClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="cargaShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchCarga" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaCargaLotes">
            <thead>
              <tr>
                <th><input type="checkbox" id="selectAllLots" title="Seleccionar todo" ${allFilteredSelected ? "checked" : ""} /></th><th>Fecha</th><th>Estado</th><th>Codigo de Lote</th><th>Naviera</th><th>Patio</th>
                <th>Tipo Sello</th><th>Lote</th><th>Serie Desde</th><th>Serie Hasta</th>
                <th>Cantidad de Sellos</th><th>#Caja</th><th>Ubicación (bodega o despacho)</th><th>Acciones</th>
              </tr>
            </thead>
            <tbody>${tableRows || "<tr><td colspan='14'>Sin resultados</td></tr>"}</tbody>
          </table>
        </div>
        <div class="pagination">
          <span>Mostrando ${filteredLots.length === 0 ? 0 : (safeCargaPage - 1) * cargaPageSize + 1} - ${Math.min(
            safeCargaPage * cargaPageSize,
            filteredLots.length
          )} de ${filteredLots.length}</span>
          <div class="pagination-controls">
            <button class="btn small" id="prevCargaPage" ${safeCargaPage <= 1 ? "disabled" : ""}>Anterior</button>
            ${cargaPageButtons}
            <button class="btn small" id="nextCargaPage" ${safeCargaPage >= cargaTotalPages ? "disabled" : ""}>Siguiente</button>
          </div>
        </div>
      </div>
    </div>
  `;

  const reporteScreen = `
    <header><h1>Reporte de Stock Sellos y Precintos</h1></header>
    <div class="rfs-report-layout">
      <aside class="rfs-report-sidebar">
        <div class="rfs-filtros-card">
          <h3>FILTROS</h3>
          <div class="rfs-filtros-body">
            <label>Desde<input id="rfDesde" type="date" /></label>
            <label>Hasta<input id="rfHasta" type="date" /></label>
            <label>Naviera
              <select id="rfNaviera">
                <option value="">Todas las Navieras</option>
                ${reportNavieraOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
              </select>
            </label>
            <label>Tipo de Sello
              <select id="rfTipoSello">
                <option value="">Todos</option>
                ${reportTipoSelloOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
              </select>
            </label>
            <label>Patio
              <select id="rfPatio">
                <option value="">Todos los Patios</option>
                ${reportPatioOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
              </select>
            </label>
            <label>Código de Sello<input id="rfCodigo" type="search" placeholder="Buscar..." /></label>
            <label>Código de Lote
              <input id="rfCodigoLote" type="search" placeholder="Buscar..." list="rfCodigoLoteList" />
              <datalist id="rfCodigoLoteList">
                ${Array.from(new Set(sealStockRows.map((r) => r.sourceCodigoLote).filter(Boolean)))
                  .sort()
                  .map((c) => `<option value="${c}"></option>`)
                  .join("")}
              </datalist>
            </label>
            <label>Estatus
              <select id="rfEstatus">
                <option value="">Todos</option>
                <option value="HABILITADO">Habilitado</option>
                <option value="INHABILITADO">Inhabilitado</option>
                <option value="ASISTENCIA">Asistencia</option>
                <option value="REPOSICION_SELLO">Reposición sello</option>
                <option value="EXPORTACION">Exportación</option>
              </select>
            </label>
            <button class="btn" id="applyReportFilter">Filtrar</button>
          </div>
        </div>
      </aside>

      <div class="rfs-report-main">
        <div class="rfs-stock-header">
          <div class="rfs-stock-actions">
            <button class="btn secondary rfs-btn-stock-manual" id="openManualRegister">Registrar Precinto Manual</button>
            <button class="btn rfs-btn-stock-devrech" id="openDevolucionRechazo">Registrar Devolucion o Rechazo</button>
            <button class="btn warn rfs-btn-stock-repint" id="openRepInterna">Registrar Rep. Interna</button>
          </div>
          <div class="rfs-stock-indicators">
            <section class="count-box count-box--nav-one stock-indicator-panel" aria-label="Sellos ONE">
              <header class="count-box__header">
                <h3 class="count-box__title">Sellos ONE</h3>
                <p class="count-box__subtitle">LIBRE por tipo de sello</p>
              </header>
              <div class="count-grid count-grid--nav-libre">${libreOneCardsHtml}</div>
            </section>
            <section class="count-box count-box--nav-seaboard stock-indicator-panel" aria-label="Sellos Seaboard Marine">
              <header class="count-box__header">
                <h3 class="count-box__title">Sellos Seaboard Marine</h3>
                <p class="count-box__subtitle">LIBRE por tipo de sello</p>
              </header>
              <div class="count-grid count-grid--nav-libre">${libreSeaboardCardsHtml}</div>
            </section>
          </div>
        </div>

        <div class="rfs-report-toolbar">
          <button class="btn primary" id="simularDespachoExportaciones">Despacho (simulación a Salidas)</button>
          <span class="rfs-toolbar-spacer"></span>
          <button class="btn excel" id="exportStockExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyStockClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="stockShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchStock" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaReporteStock">
            <thead>
              <tr>
                <th>Naviera</th><th>Tipo Sello</th><th>Codigo Sello</th><th>#Caja</th><th>Actividad</th>
                <th>Fecha Despacho Caja</th><th>Usuario Despacho Caja</th><th>Solicitado por</th><th>Despachado a</th>
                <th>Deposito Destino</th><th>Contenedor</th><th>Booking</th><th>Fecha Despacho Contenedor</th><th>Estado patio</th>
                <th>Usuario Inhabilitacion</th><th>Observación/Comentarios</th><th>Estatus</th><th>Cliente</th><th>Sello devuelto</th>
              </tr>
            </thead>
            <tbody>${stockRowsHtml || "<tr><td colspan='19'>Sin codigos despachados</td></tr>"}</tbody>
          </table>
        </div>
        <div class="pagination">
          <span>Mostrando ${filteredSealRows.length === 0 ? 0 : (safeReportPage - 1) * reportPageSize + 1} - ${Math.min(
            safeReportPage * reportPageSize,
            filteredSealRows.length
          )} de ${filteredSealRows.length}</span>
          <div class="pagination-controls">
            <button class="btn small" id="prevReportPage" ${safeReportPage <= 1 ? "disabled" : ""}>Anterior</button>
            ${pageButtons}
            <button class="btn small" id="nextReportPage" ${safeReportPage >= reportTotalPages ? "disabled" : ""}>Siguiente</button>
          </div>
        </div>
      </div>
    </div>
  `;

  const exportSealRowsHtml = exportSealRows
    .map((row) => {
      const navieraOptions = getExportNavieraOptions(row.naviera);
      const navieraOptionsHtml = navieraOptions
        .map((n) => `<option value="${n}" ${row.naviera === n ? "selected" : ""}>${n}</option>`)
        .join("");
      const allowedTipos = getExportAllowedTiposForRow(row);
      const tipoOptionsHtml = allowedTipos
        .map((t) => `<option value="${t}" ${row.tipoSello === t ? "selected" : ""}>${t}</option>`)
        .join("");
      const isRandomTipo = isExportSealRandomTipo(row.tipoSello);
      const selloCell = isRandomTipo
        ? `<input data-exp-row="${row.id}" data-field="sello" value="${row.sello}" readonly title="Asignado automaticamente" />`
        : `<div class="export-sello-wrap">
          <input type="text" data-exp-row="${row.id}" data-field="sello" data-export-sello-autocomplete="1" autocomplete="off" value="${row.sello}" placeholder="Escriba para filtrar codigos..." />
          <ul class="export-sello-suggest" data-suggest-for="${row.id}" hidden></ul>
        </div>`;
      const regenCount = row.randomRegenerateCount ?? 0;
      const regenDisabled = !exportTurnLoaded || regenCount >= 3 || !row.tipoSello;
      const regenBtn =
        isRandomTipo
          ? `<button type="button" class="btn small" data-regenerate-exp-row="${row.id}" ${regenDisabled ? "disabled" : ""} title="Hasta 3 veces">Regenerar</button>`
          : "";
      return `
      <tr>
        <td>
          <select data-exp-row="${row.id}" data-field="naviera">
            <option value="">Seleccione naviera...</option>
            ${navieraOptionsHtml}
          </select>
        </td>
        <td>
          <select data-exp-row="${row.id}" data-field="tipoSello">
            <option value="">Seleccione...</option>
            ${tipoOptionsHtml}
          </select>
        </td>
        <td>${selloCell}</td>
        <td><input value="${row.caja}" readonly /></td>
        <td>
          ${regenBtn}
          <button class="btn small danger" data-remove-exp-row="${row.id}" ${!exportTurnLoaded ? "disabled" : ""}>Eliminar</button>
        </td>
      </tr>`;
    })
    .join("");

  const exportManualSealRowsHtml = manualExportSealRows
    .map((row) => {
      const navieraOptions = getExportNavieraOptions(row.naviera);
      const navieraOptionsHtml = navieraOptions
        .map((n) => `<option value="${n}" ${row.naviera === n ? "selected" : ""}>${n}</option>`)
        .join("");
      const allowedTipos = getExportAllowedTiposForRow(row);
      const tipoOptionsHtml = allowedTipos
        .map((t) => `<option value="${t}" ${row.tipoSello === t ? "selected" : ""}>${t}</option>`)
        .join("");
      const isRandomTipo = isExportSealRandomTipo(row.tipoSello);
      const selloCell = isRandomTipo
        ? `<input data-mexp-row="${row.id}" data-mfield="sello" value="${row.sello}" readonly title="Asignado automaticamente" />`
        : `<div class="export-sello-wrap">
          <input type="text" data-mexp-row="${row.id}" data-mfield="sello" data-mexport-sello-autocomplete="1" autocomplete="off" value="${row.sello}" placeholder="Escriba para filtrar codigos..." />
          <ul class="export-sello-suggest" data-mexp-suggest-for="${row.id}" hidden></ul>
        </div>`;
      const regenCount = row.randomRegenerateCount ?? 0;
      const regenDisabled = regenCount >= 3 || !row.tipoSello;
      const regenBtn =
        isRandomTipo
          ? `<button type="button" class="btn small" data-mexp-regenerate-row="${row.id}" ${regenDisabled ? "disabled" : ""} title="Hasta 3 veces">Regenerar</button>`
          : "";
      return `
      <tr>
        <td>
          <select data-mexp-row="${row.id}" data-mfield="naviera">
            <option value="">Seleccione naviera...</option>
            ${navieraOptionsHtml}
          </select>
        </td>
        <td>
          <select data-mexp-row="${row.id}" data-mfield="tipoSello">
            <option value="">Seleccione...</option>
            ${tipoOptionsHtml}
          </select>
        </td>
        <td>${selloCell}</td>
        <td>
          ${regenBtn}
          <button class="btn small danger" data-remove-mexp-seal-row="${row.id}">Eliminar</button>
        </td>
      </tr>`;
    })
    .join("");

  const exportManualServiceRowsHtml = manualExportServiceRows
    .map(
      (row) => `
      <tr>
        <td><input type="text" data-mexp-svc-row="${row.id}" data-mfield="nombre" value="${escapeHtml(row.nombreServicio)}" placeholder="Nombre del servicio" /></td>
        <td><button type="button" class="btn small danger" data-remove-mexp-svc-row="${row.id}">Eliminar</button></td>
      </tr>`
    )
    .join("");

  const manualNavieraOptionsHtml = getExportNavieraOptions("")
    .map((n) => `<option value="${escapeHtml(n)}" ${manualExportDraft.naviera === n ? "selected" : ""}>${escapeHtml(n)}</option>`)
    .join("");
  const manualNavieraTransfOptionsHtml = getExportNavieraOptions("")
    .map((n) => `<option value="${escapeHtml(n)}" ${manualExportDraft.navieraTransf === n ? "selected" : ""}>${escapeHtml(n)}</option>`)
    .join("");
  const manualTipoContHtml = ["20 STD", "40 HD", "40 HC", "45 HC"]
    .map((t) => `<option value="${t}" ${manualExportDraft.tipoCont === t ? "selected" : ""}>${t}</option>`)
    .join("");
  const manualItinHtml = ["ITIN Semana 12", "ITIN Semana 13", "VACIO"]
    .map((t) => `<option value="${t}" ${manualExportDraft.itinerario === t ? "selected" : ""}>${t}</option>`)
    .join("");
  const manualMotivoHtml = ["VACIO", "TRANSITO", "EXPORTACION", "OTRO"]
    .map((t) => `<option value="${t}" ${manualExportDraft.motivo === t ? "selected" : ""}>${t}</option>`)
    .join("");

  const exportIngresoRowsHtml = exportIngresoRows
    .map(
      (r) => `<tr>
        <td>${escapeHtml(r.turno)}</td>
        <td>${escapeHtml(r.cliente)}</td>
        <td>${escapeHtml(r.nombreChofer)}</td>
        <td>${escapeHtml(r.placaVehiculo)}</td>
        <td>${escapeHtml(r.patio)}</td>
        <td>${escapeHtml(r.empresaTransporte)}</td>
        <td>${escapeHtml(r.naviera)}</td>
        <td>${escapeHtml(r.booking)}</td>
        <td>${escapeHtml(r.codigoRfs)}</td>
        <td>${escapeHtml(r.fechaIngreso)}</td>
        <td class="export-acciones">
          <button type="button" class="btn small" data-export-edit-interno="${r.id}" data-export-edit-source="ingreso">Editar Sellos Interno</button>
          <button type="button" class="btn small" data-export-edit-asistencia="${r.id}" data-export-edit-source="ingreso">Editar Sello Asistencia</button>
          <button type="button" class="btn small danger" data-delete-export-ingreso="${r.id}">Eliminar</button>
        </td>
      </tr>`
    )
    .join("");

  const exportSalidaRowsHtml = exportSalidaRows
    .map(
      (r) => `<tr>
        <td>${escapeHtml(r.eir)}</td>
        <td>${escapeHtml(r.cliente)}</td>
        <td>${escapeHtml(r.patio)}</td>
        <td>${escapeHtml(r.usuarioIngreso)}</td>
        <td>${escapeHtml(r.nombreChofer)}</td>
        <td>${escapeHtml(r.cedulaChofer)}</td>
        <td>${escapeHtml(r.placaVehiculo)}</td>
        <td>${escapeHtml(r.booking)}</td>
        <td>${escapeHtml(r.contenedor)}</td>
        <td>${escapeHtml(r.codigoRfs)}</td>
        <td>${escapeHtml(r.naviera)}</td>
        <td>${escapeHtml(r.eirInspeccion)}</td>
        <td>${escapeHtml(r.fechaIngreso)}</td>
        <td>${escapeHtml(r.fechaIngresoPortero)}</td>
        <td class="export-salida-acciones">
          <button type="button" class="btn small" data-export-edit-interno="${r.id}" data-export-edit-source="salida">Editar Sellos Interno</button>
          <button type="button" class="btn small" data-export-edit-asistencia="${r.id}" data-export-edit-source="salida">Editar Sello Asistencia</button>
          <button type="button" class="btn small danger" data-delete-export-salida="${r.id}">Eliminar</button>
        </td>
      </tr>`
    )
    .join("");

  const exportHubScreen = `
    <header><h1>Ingresos de Exportación</h1></header>
    <div class="export-screen-root">
    <div class="rfs-report-layout rfs-report-layout--full">
      <div class="rfs-report-main">
        <div class="rfs-report-toolbar">
          <button type="button" class="btn primary" id="openExportTurnoDialog">+ Ingreso de Exportación por Turno</button>
          <button type="button" class="btn primary" id="openExportManualDialog">+ Ingreso de Exportación</button>
          <span class="rfs-toolbar-spacer"></span>
          <button class="btn excel" id="exportExpIngExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyExpIngClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="expIngShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchExpIng" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaExportIngresos">
            <thead>
              <tr>
                <th>Turno</th><th>Cliente</th><th>Nombre del chofer</th><th>Placa del vehículo</th><th>Patio</th>
                <th>Empresa de transporte</th><th>Naviera</th><th>Booking</th><th>Código RFS</th><th>Fecha de ingreso</th><th>Acciones</th>
              </tr>
            </thead>
            <tbody>${exportIngresoRowsHtml || "<tr><td colspan='11'>Sin ingresos registrados.</td></tr>"}</tbody>
          </table>
        </div>
      </div>
    </div>
    ${buildExportEditInscreenPanel("ingreso")}
    </div>
  `;

  const exportSalidaScreenFull = `
    <header><h1>Salidas de Exportación</h1></header>
    <div class="export-screen-root">
    <div class="rfs-report-layout rfs-report-layout--full">
      <div class="rfs-report-main">
        <div class="rfs-report-toolbar">
          <button class="btn primary" id="generarDescargaExpSal">Generar Descarga Reporte Salidas</button>
          <span class="rfs-toolbar-spacer"></span>
          <button class="btn excel" id="exportExpSalExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyExpSalClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="expSalShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchExpSal" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaExportSalidas">
            <thead>
              <tr>
                <th>EIR</th><th>Cliente</th><th>Patio</th><th>Usuario ingreso</th><th>Nombre del chofer</th><th>Cédula del chofer</th>
                <th>Placa del vehículo</th><th>Booking</th><th>Contenedor</th><th>Código RFS</th><th>Naviera</th><th>EIR de inspección</th>
                <th>Fecha de ingreso</th><th>Fecha ingreso portero</th><th>Acciones</th>
              </tr>
            </thead>
            <tbody>${exportSalidaRowsHtml || "<tr><td colspan='15'>Sin salidas registradas. Use Despacho en el reporte de stock para simular el traslado desde ingresos.</td></tr>"}</tbody>
          </table>
        </div>
      </div>
    </div>
    ${buildExportEditInscreenPanel("salida")}
    </div>
  `;

  const exportTurnoDialogBody = `
      <h2>Ingreso de Exportación por Turno</h2>
      <section class="card" style="margin-top:8px">
        <h3>Código del Turno</h3>
        <div class="filters">
          <input id="turnoCodeInput" placeholder="Codigo del Turno" value="${exportTurnCode}" />
          <button type="button" class="btn" id="loadTurnData">Cargar Turno</button>
        </div>
        <p class="devolucion-hint">Ingrese el codigo del turno y presione Cargar Turno para continuar.</p>
      </section>
      <section class="card">
        <h3>Información del Turno</h3>
        <div class="dispatch-grid">
          <label>Codigo de Contenedor<input value="${exportTurnLoaded?.codigoContenedor ?? ""}" readonly placeholder="Se llena al cargar turno" /></label>
          <label>Estado del Turno<input value="${exportTurnLoaded?.estadoTurno ?? ""}" readonly /></label>
        </div>
      </section>
      <section class="card">
        <h3>Sección Información de Portería</h3>
        <div class="dispatch-grid">
          <label>Empresa de Transporte<input value="${exportTurnLoaded?.empresaTransporte ?? ""}" readonly /></label>
          <label>Cédula del Chofer<input value="${exportTurnLoaded?.cedulaChofer ?? ""}" readonly /></label>
          <label>Nombre del Chofer<input value="${exportTurnLoaded?.nombreChofer ?? ""}" readonly /></label>
          <label>Placa del Vehiculo<input value="${exportTurnLoaded?.placaVehiculo ?? ""}" readonly /></label>
          <label>Lugar de Destino<input value="${exportTurnLoaded?.lugarDestino ?? ""}" readonly /></label>
        </div>
      </section>
      <section class="card">
        <h3>Sección Información de Operación</h3>
        <div class="dispatch-grid">
          <label>Booking<input value="${exportTurnLoaded?.booking ?? ""}" readonly /></label>
          <label>Cantidad de Contenedores<input value="${exportTurnLoaded?.cantidadContenedores ?? ""}" readonly /></label>
          <label>Tipo de Contenedor<input value="${exportTurnLoaded?.tipoContenedor ?? ""}" readonly /></label>
          <label>Depósito<input value="${exportTurnLoaded?.deposito ?? ""}" readonly /></label>
          <label>Linea / Naviera<input value="${exportTurnLoaded?.lineaNaviera ?? ""}" readonly /></label>
          <label>Exportador<input value="${exportTurnLoaded?.exportador ?? ""}" readonly /></label>
          <label>Itinerario<input value="${exportTurnLoaded?.itinerario ?? ""}" readonly /></label>
          <label>Motivo<input value="${exportTurnLoaded?.motivo ?? ""}" readonly /></label>
          <label>Codigo de la Nave<input value="${exportTurnLoaded?.codigoNave ?? ""}" readonly /></label>
        </div>
      </section>
      <section class="card">
        <h3>Observaciones de Ingreso y producto</h3>
        <div class="dispatch-grid">
          <label class="devolucion-field-full">Observaciones de Ingreso
            <textarea id="exportTurnObservaciones" rows="2" placeholder="Opcional">${escapeHtml(
              exportTurnLoaded?.observacionesIngreso ?? ""
            )}</textarea>
          </label>
          <label>Producto
            <input id="exportTurnProducto" value="${escapeHtml(exportTurnLoaded?.producto ?? "")}" placeholder="Productos" />
          </label>
          <label>Comodity
            <input id="exportTurnComodity" value="${escapeHtml(exportTurnLoaded?.comodity ?? "")}" />
          </label>
        </div>
      </section>
      <section class="card export-sellos-section ${exportTurnLoaded && !exportNoAplicaSellosTurn ? "" : "export-sellos-locked"}">
        <h3>Sellos</h3>
        <label class="inline" style="margin-bottom:8px;display:block">
          <input type="checkbox" id="exportNoAplicaSellosTurn" ${exportNoAplicaSellosTurn ? "checked" : ""} /> No Aplica Sellos
        </label>
        <p class="devolucion-hint">Cargue un turno valido y desmarque No Aplica Sellos para habilitar el ingreso de sellos.</p>
        <div class="actions">
          <button type="button" class="btn" id="addExportSealRow" ${!exportTurnLoaded || exportNoAplicaSellosTurn ? "disabled" : ""}>+ Agregar Sello</button>
        </div>
        <div class="table-wrap">
          <table id="tablaIngresoExportacionSellos">
            <thead><tr><th>Naviera</th><th>Tipo Sello</th><th>Codigo de Sello</th><th>Caja</th><th>Acciones</th></tr></thead>
            <tbody>${exportSealRowsHtml || "<tr><td colspan='5'>Sin sellos agregados.</td></tr>"}</tbody>
          </table>
        </div>
      </section>
      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeExportTurnoDialog">Cerrar</button>
        <button type="button" class="btn success" id="registerExportBtn">Registrar Exportación</button>
      </div>
  `;

  const exportManualDialogBody = `
      <h2>Registro de Exportación de Contenedores (manual)</h2>
      <section class="card" style="margin-top:8px">
        <p class="devolucion-hint"><strong>Itinerarios:</strong> Los itinerarios deben crearse para cada semana antes de registrar exportaciones; si no existen para la semana actual, créelos desde la opción correspondiente en su sistema.</p>
      </section>
      <section class="card">
        <h3>Datos del contenedor</h3>
        <div class="dispatch-grid">
          <label>Depósito
            <select id="mexpDeposito">
              <option value="RFS 1" ${manualExportDraft.deposito === "RFS 1" ? "selected" : ""}>RFS 1</option>
              <option value="RFS 3" ${manualExportDraft.deposito === "RFS 3" ? "selected" : ""}>RFS 3</option>
            </select>
          </label>
          <label>Linea / Naviera
            <select id="mexpNaviera"><option value="">Seleccione una Naviera</option>${manualNavieraOptionsHtml}</select>
          </label>
          <label>Exportador<input id="mexpExportador" placeholder="Digitar Exportador" value="${escapeHtml(manualExportDraft.exportador)}" /></label>
          <label>Empresa de Transporte<input id="mexpEmpresaTransporte" placeholder="Empresa de Transporte" value="${escapeHtml(manualExportDraft.empresaTransporte)}" /></label>
          <label>Placa del Vehiculo<input id="mexpPlaca" value="${escapeHtml(manualExportDraft.placa)}" /></label>
          <label>Cédula del Chofer<input id="mexpCedula" value="${escapeHtml(manualExportDraft.cedula)}" /></label>
          <label>Nombre del Chofer<input id="mexpNombreChofer" value="${escapeHtml(manualExportDraft.nombreChofer)}" /></label>
          <label>Booking<input id="mexpBooking" value="${escapeHtml(manualExportDraft.booking)}" /></label>
          <label>Cantidad de Contenedores<input id="mexpCantCont" type="number" min="1" value="${escapeHtml(manualExportDraft.cantCont)}" /></label>
          <label>Tipo de Contenedor
            <select id="mexpTipoCont"><option value="">Seleccione un Tipo de Contenedor</option>${manualTipoContHtml}</select>
          </label>
          <label>Itinerario
            <select id="mexpItinerario"><option value="">Seleccione un Itinerario</option>${manualItinHtml}</select>
          </label>
          <label>Codigo de la Nave<input id="mexpCodigoNave" value="${escapeHtml(manualExportDraft.codigoNave)}" /></label>
          <label>Motivo
            <select id="mexpMotivo"><option value="">Seleccione un Motivo</option>${manualMotivoHtml}</select>
          </label>
          <label>Linea / Naviera Transferencia
            <select id="mexpNavieraTransf"><option value="">Seleccione una Naviera</option>${manualNavieraTransfOptionsHtml}</select>
          </label>
          <label class="devolucion-field-full">Contenedor (numero)<input id="mexpContenedor" placeholder="Ej. TEMU1234567" value="${escapeHtml(manualExportDraft.contenedor)}" /></label>
        </div>
      </section>
      <section class="card">
        <h3>Producto</h3>
        <label class="devolucion-field-full">Producto
          <input id="mexpProducto" placeholder="Seleccione o describa productos" value="${escapeHtml(manualExportDraft.producto)}" />
        </label>
      </section>
      <section class="card export-sellos-section ${exportNoAplicaSellosManual ? "export-sellos-locked" : ""}">
        <h3>Sellos</h3>
        <label class="inline" style="margin-bottom:8px;display:block">
          <input type="checkbox" id="exportNoAplicaSellosManual" ${exportNoAplicaSellosManual ? "checked" : ""} /> No Aplica Sellos
        </label>
        <div class="actions">
          <button type="button" class="btn" id="addMexpSealRow" ${exportNoAplicaSellosManual ? "disabled" : ""}>+ Agregar Sello</button>
        </div>
        <div class="table-wrap">
          <table id="tablaManualExportSellos">
            <thead><tr><th>Naviera</th><th>Tipo Sello</th><th>Sello</th><th>Acciones</th></tr></thead>
            <tbody>${exportManualSealRowsHtml || "<tr><td colspan='4'>Sin sellos.</td></tr>"}</tbody>
          </table>
        </div>
      </section>
      <section class="card ${exportNoAplicaServiciosManual ? "export-sellos-locked" : ""}">
        <h3>Servicios</h3>
        <label class="inline" style="margin-bottom:8px;display:block">
          <input type="checkbox" id="exportNoAplicaServiciosManual" ${exportNoAplicaServiciosManual ? "checked" : ""} /> No Aplica Servicios
        </label>
        <div class="actions">
          <button type="button" class="btn" id="addMexpSvcRow" ${exportNoAplicaServiciosManual ? "disabled" : ""}>+ Agregar Servicio</button>
        </div>
        <div class="table-wrap">
          <table>
            <thead><tr><th>Nombre servicio</th><th>Acciones</th></tr></thead>
            <tbody>${exportManualServiceRowsHtml || "<tr><td colspan='2'>Sin servicios.</td></tr>"}</tbody>
          </table>
        </div>
      </section>
      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeExportManualDialog">Cerrar</button>
        <button type="button" class="btn success" id="registerManualExportBtn">Registrar Exportación</button>
      </div>
  `;

  const navieroRowsHtml = navieroReportRows
    .map(
      (r) => `<tr>
        <td>${r.turno}</td><td>${r.fechaHoraTurno}</td><td>${r.patio}</td><td>${r.contenedor}</td><td>${r.naviera}</td>
        <td>${r.codigoRfs}</td><td>${r.fechaRegistroDms}</td><td>${r.fechaIngreso}</td><td>${r.diasEstadia}</td><td>${r.fechaSalida}</td>
        <td>${r.booking}</td><td>${r.cliente}</td><td>${r.inspector}</td><td>${r.operacion}</td><td>${r.nombreChofer}</td>
        <td>${r.placaVehiculo}</td><td>${r.fechaDespacho}</td><td>${r.despachador}</td><td>${r.buqueNave}</td><td>${r.viaje}</td>
        <td>${r.ediEnviado}</td><td>${r.fechaEnvioEdi}</td><td>${r.motivoInOut}</td><td>${r.sellos}</td><td>${r.eirReferencial}</td>
        <td>${r.fechaIngresoPorteria}</td>
        <td>${r.selloVentolera || "-"}</td><td>${r.selloVentolera1 || "-"}</td><td>${r.selloVentolera2 || "-"}</td><td>${r.selloVentolera3 || "-"}</td>
        <td>${r.selloPlastico || "-"}</td><td>${r.selloKitSeguridad || "-"}</td><td>${r.selloCable || "-"}</td><td>${r.selloMetal || "-"}</td>
        <td>${r.numCajaSellos || "-"}</td><td>${r.selloNuevo || "-"}</td><td>${r.selloDevuelto || "-"}</td>
      </tr>`
    )
    .join("");

  const contenedoresNavieroOptions = Array.from(new Set(navieroReportRows.map((r) => r.contenedor).filter(Boolean))).sort();
  const contenedorNavieroSelectOptionsHtml = contenedoresNavieroOptions
    .map((c) => {
      const esc = escapeHtml(c);
      return `<option value="${esc}">${esc}</option>`;
    })
    .join("");

  const tipoSelloDevolucionOptionsHtml = navieroSelloTipoOpciones.map(
    (t) => `<option value="${t}">${t}</option>`
  ).join("");

  const catalogMotivoOptionsHtml = catalogItems
    .filter((c) => c.tipo === "MOTIVO")
    .map((c) => `<option value="${escapeHtml(c.nombre)}">${escapeHtml(c.nombre)}</option>`)
    .join("");
  const catalogInspectorInternoHtml = catalogItems
    .filter((c) => c.tipo === "INSPECTOR_INTERNO")
    .map((c) => `<option value="${escapeHtml(c.nombre)}">${escapeHtml(c.nombre)}</option>`)
    .join("");
  const catalogUsuarioRegistraHtml = catalogItems
    .filter((c) => c.tipo === "USUARIO_REGISTRA")
    .map((c) => `<option value="${escapeHtml(c.nombre)}">${escapeHtml(c.nombre)}</option>`)
    .join("");

  const rechazoBookingOptionsHtml = Array.from(new Set(exportIngresoRows.map((r) => r.booking).filter(Boolean)))
    .sort()
    .map((b) => `<option value="${escapeHtml(b)}">${escapeHtml(b)}</option>`)
    .join("");

  const repIntIsManual = repIntTurnoSel.trim() === "MANUAL";
  const repIntIngRow =
    !repIntIsManual && repIntTurnoSel.trim()
      ? exportIngresoRows.find((r) => r.turno === repIntTurnoSel.trim())
      : undefined;

  const catalogMotivoRowsHtml = catalogItems
    .filter((c) => c.tipo === "MOTIVO")
    .map(
      (c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`
    )
    .join("");
  const catalogInspectorRowsHtml = catalogItems
    .filter((c) => c.tipo === "INSPECTOR_INTERNO")
    .map(
      (c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`
    )
    .join("");
  const catalogUsuarioRowsHtml = catalogItems
    .filter((c) => c.tipo === "USUARIO_REGISTRA")
    .map(
      (c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`
    )
    .join("");

  const catalogosSellosScreen = `
    <header><h1>Catálogos para sellos</h1></header>
    <p class="devolucion-hint">Motivos, inspectores internos y usuarios que registran se usan en el formulario de devolución / rechazo. Use registro manual o carga masiva (Excel con columna <strong>nombre</strong>).</p>
    <section class="card table-wrap" style="margin-bottom:12px">
      <h3>Motivos</h3>
      <div class="actions" style="flex-wrap:wrap;gap:8px;margin-bottom:8px">
        <input type="text" id="catNewMotivo" placeholder="Nombre del motivo" />
        <button type="button" class="btn" id="catAddMotivo">Registro manual</button>
        <button type="button" class="btn secondary" id="catTplMotivo">Descargar plantilla Excel</button>
        <input type="file" id="catFileMotivo" accept=".xlsx,.xls" />
        <button type="button" class="btn" id="catImportMotivo">Carga masiva</button>
      </div>
      <table><thead><tr><th>Nombre</th><th>Acciones</th></tr></thead>
      <tbody>${catalogMotivoRowsHtml || "<tr><td colspan='2'>Sin motivos.</td></tr>"}</tbody></table>
    </section>
    <section class="card table-wrap" style="margin-bottom:12px">
      <h3>Inspector interno</h3>
      <div class="actions" style="flex-wrap:wrap;gap:8px;margin-bottom:8px">
        <input type="text" id="catNewInspector" placeholder="Nombre inspector" />
        <button type="button" class="btn" id="catAddInspector">Registro manual</button>
        <button type="button" class="btn secondary" id="catTplInspector">Descargar plantilla Excel</button>
        <input type="file" id="catFileInspector" accept=".xlsx,.xls" />
        <button type="button" class="btn" id="catImportInspector">Carga masiva</button>
      </div>
      <table><thead><tr><th>Nombre</th><th>Acciones</th></tr></thead>
      <tbody>${catalogInspectorRowsHtml || "<tr><td colspan='2'>Sin inspectores.</td></tr>"}</tbody></table>
    </section>
    <section class="card table-wrap">
      <h3>Usuario registra</h3>
      <div class="actions" style="flex-wrap:wrap;gap:8px;margin-bottom:8px">
        <input type="text" id="catNewUsuario" placeholder="Nombre usuario" />
        <button type="button" class="btn" id="catAddUsuario">Registro manual</button>
        <button type="button" class="btn secondary" id="catTplUsuario">Descargar plantilla Excel</button>
        <input type="file" id="catFileUsuario" accept=".xlsx,.xls" />
        <button type="button" class="btn" id="catImportUsuario">Carga masiva</button>
      </div>
      <table><thead><tr><th>Nombre</th><th>Acciones</th></tr></thead>
      <tbody>${catalogUsuarioRowsHtml || "<tr><td colspan='2'>Sin usuarios.</td></tr>"}</tbody></table>
    </section>
  `;

  const devLabelEstadoSinEntrega = (v: string) =>
    v === "MISSING" ? "Missing" : v === "COBRO_AL_CLIENTE" ? "Cobro al cliente" : "-";
  const devLabelEstatusFisico = (v: string) =>
    v === "OPERATIVO" ? "Operativo" : v === "DAÑADO" ? "Dañado" : "-";

  const devTipoBadgeClass = (r: DevolucionRechazoReportRow): string => {
    if (r.tipoMovimiento === "RECHAZO") return "dev-badge dev-badge--rechazo";
    if (r.tipoMovimiento === "DEVOLUCION") return "dev-badge dev-badge--dev";
    if (r.tipoMovimiento === "REP_INTERNA") {
      return r.repInternaSubtipo === "ASISTENCIA"
        ? "dev-badge dev-badge--asistencia"
        : "dev-badge dev-badge--interno";
    }
    return "dev-badge";
  };
  const devTipoBadgeLabel = (r: DevolucionRechazoReportRow): string => {
    if (r.tipoMovimiento === "RECHAZO") return "Rechazo";
    if (r.tipoMovimiento === "DEVOLUCION") return "Devolución";
    if (r.tipoMovimiento === "REP_INTERNA") {
      return r.repInternaSubtipo === "ASISTENCIA" ? "Asistencia" : "Interno";
    }
    return "-";
  };

  const devSelloTipoColumnas: { key: string; label: string }[] = [
    { key: "VENTOLERA", label: "Ventolera" },
    { key: "VENTOLERA 1", label: "Ventolera 1" },
    { key: "VENTOLERA 2", label: "Ventolera 2" },
    { key: "VENTOLERA 3", label: "Ventolera 3" },
    { key: "PLASTICO", label: "Plástico" },
    { key: "KIT DE SEGURIDAD", label: "Kit de seguridad" },
    { key: "CABLE", label: "Cable" },
    { key: "METAL", label: "Metal" }
  ];

  const renderSelloTipoCell = (r: DevolucionRechazoReportRow, key: string): string => {
    const code = r.sellosPorTipo?.[key];
    if (code && code.trim()) return `${escapeHtml(code)} – SI`;
    return "no aplica";
  };

  const rolReporteDanadoLabel = (rol: DevolucionRechazoReportRow["rolReporteDanado"]): string => {
    switch (rol) {
      case "INSPECTOR_INTERNO":
        return "Inspector Interno";
      case "INSPECTOR_EXTERNO":
        return "Inspector Externo";
      case "CHOFER":
        return "Chofer";
      default:
        return "";
    }
  };

  const renderUsuarioReporteDanado = (r: DevolucionRechazoReportRow): string => {
    const rol = rolReporteDanadoLabel(r.rolReporteDanado);
    const nombre = (r.nombreReporteDanado || "").trim();
    if (rol && nombre) return `${escapeHtml(rol)} — ${escapeHtml(nombre)}`;
    if (nombre) return escapeHtml(nombre);
    if (rol) return escapeHtml(rol);
    return "-";
  };

  const devolucionReportHtml = devolucionReportRows
    .map((r) => {
      const tipoCols = devSelloTipoColumnas
        .map((c) => `<td>${renderSelloTipoCell(r, c.key)}</td>`)
        .join("");
      return `<tr>
        <td>${r.contenedor || "-"}</td>
        <td>${r.fechaIngreso || "-"}</td>
        <td>${escapeHtml(r.fechaInspeccion || r.fechaRegistro || "-")}</td>
        <td>${r.naviera || "-"}</td>
        <td>${r.deposito || "-"}</td>
        <td>${r.booking || "-"}</td>
        <td>${r.turno || "-"}</td>
        <td>${r.tipoContenedor || "-"}</td>
        <td>${r.tipoSello}</td>
        <td>${r.selloDevuelto || "-"}</td>
        <td>${r.cajaSelloDevuelto || "-"}</td>
        <td>${escapeHtml(r.turnoReposicion || "-")}</td>
        <td>${r.selloNuevo}</td>
        <td>${r.cajaSelloNuevo}</td>
        ${tipoCols}
        <td>${r.usuarioIngreso}</td>
        <td><span class="${devTipoBadgeClass(r)}">${devTipoBadgeLabel(r)}</span></td>
        <td>${r.regresaSelloFisico ? "SI" : "NO"}</td>
        <td>${devLabelEstatusFisico(r.estatusSelloFisico || "")}</td>
        <td>${r.missingTxt || devLabelEstadoSinEntrega(r.estadoSinEntregaFisica || "")}</td>
        <td>${r.motivo}</td>
        <td>${renderUsuarioReporteDanado(r)}</td>
        <td><button type="button" class="btn small" data-devolucion-detalle="${r.id}">Ver</button></td>
      </tr>`;
    })
    .join("");

  const devSelloTipoHeaders = devSelloTipoColumnas.map((c) => `<th>${escapeHtml(c.label)}</th>`).join("");
  const devReporteColCount = 23 + devSelloTipoColumnas.length;
  const devNavieras = Array.from(new Set(devolucionReportRows.map((r) => r.naviera).filter(Boolean))).sort();
  const devTiposSello = Array.from(new Set(devolucionReportRows.map((r) => r.tipoSello).filter(Boolean))).sort();

  const reporteDevolucionScreen = `
    <header><h1>Reporte de Devolucion y Rechazo de Sellos/Precintos</h1></header>
    <div class="rfs-report-layout">
      <aside class="rfs-report-sidebar">
        <div class="rfs-filtros-card">
          <h3>FILTROS</h3>
          <div class="rfs-filtros-body">
            <label>Desde<input id="devFiltDesde" type="date" /></label>
            <label>Hasta<input id="devFiltHasta" type="date" /></label>
            <label>Naviera
              <select id="devFiltNaviera">
                <option value="">Todas las Navieras</option>
                ${devNavieras.map((n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("")}
              </select>
            </label>
            <label>Tipo de Sello
              <select id="devFiltTipoSello">
                <option value="">Todos</option>
                ${devTiposSello.map((t) => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`).join("")}
              </select>
            </label>
            <label>Tipo Movimiento
              <select id="devFiltTipo">
                <option value="">Todos</option>
                <option value="Rechazo">Rechazo</option>
                <option value="Devolución">Devolución</option>
                <option value="Asistencia">Asistencia</option>
                <option value="Interno">Interno</option>
              </select>
            </label>
            <label>Estatus devuelto
              <select id="devFiltEstatus">
                <option value="">Todos</option>
                <option value="Operativo">Operativo</option>
                <option value="Dañado">Dañado</option>
              </select>
            </label>
            <label>Missing
              <select id="devFiltMissing">
                <option value="">Todos</option>
                <option value="Missing">Missing</option>
                <option value="Cobro al cliente">Cobro al cliente</option>
              </select>
            </label>
            <button class="btn" id="applyDevolucionFilter">Filtrar</button>
          </div>
        </div>
        <div class="rfs-filtros-card">
          <h3>BUSCADORES</h3>
          <div class="rfs-filtros-body">
            <label>Término<input id="devBuscadorTermino" type="search" placeholder="Buscar..." /></label>
            <label class="rfs-buscador-label">Buscar Por</label>
            <div class="rfs-buscador-radios">
              <label><input type="radio" name="devBuscadorPor" value="0" checked /> Contenedor</label>
              <label><input type="radio" name="devBuscadorPor" value="5" /> Booking</label>
              <label><input type="radio" name="devBuscadorPor" value="6" /> Turno</label>
              <label><input type="radio" name="devBuscadorPor" value="9" /> Sello Devuelto</label>
              <label><input type="radio" name="devBuscadorPor" value="12" /> Sello Nuevo</label>
              <label><input type="radio" name="devBuscadorPor" value="10|13" /> # Caja</label>
              <label><input type="radio" name="devBuscadorPor" value="22" /> Usuario Ingreso</label>
              <label><input type="radio" name="devBuscadorPor" value="27" /> Motivo</label>
            </div>
            <button class="btn" id="devBuscadorBtn">Buscar</button>
          </div>
        </div>
      </aside>
      <div class="rfs-report-main">
        <div class="rfs-report-toolbar">
          <button class="btn primary" id="generarDescargaDevolucion">Generar Descarga Reporte Devolución</button>
          <span class="rfs-toolbar-spacer"></span>
          <button class="btn excel" id="exportDevolucionExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyDevolucionClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="devShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchDevolucion" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaReporteDevolucion">
            <thead>
              <tr>
                <th>Contenedor devuelto</th><th>Fecha Ingreso</th><th>Fecha de inspección</th><th>Naviera</th><th>Deposito</th><th>Booking</th><th>Turno contenedor</th>
                <th>Tipo Contenedor</th><th>Tipo Sello</th><th>Sello Devuelto</th><th>Caja sello devuelto</th><th>Turno reposición</th><th>Sello Nuevo</th><th>Caja sello nuevo</th>
                ${devSelloTipoHeaders}
                <th>Usuario Ingreso</th><th>Tipo</th><th>Regresa sello</th><th>Estatus devuelto</th><th>Missing</th><th>Motivo</th><th>Usuario que reporta sello dañado</th><th>Acciones</th>
              </tr>
            </thead>
            <tbody>${devolucionReportHtml || `<tr><td colspan='${devReporteColCount}'>Sin registros de devolucion o rechazo.</td></tr>`}</tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  const navieraNavieras = Array.from(new Set(navieroReportRows.map((r) => r.naviera).filter(Boolean))).sort();
  const navieraPatios = Array.from(new Set(navieroReportRows.map((r) => r.patio).filter(Boolean))).sort();
  const navieraOperaciones = Array.from(new Set(navieroReportRows.map((r) => r.operacion).filter(Boolean))).sort();
  const navieraScreen = `
    <header><h1>Reporte de Sellos/Precinto Naviera</h1></header>
    <div class="rfs-report-layout">
      <aside class="rfs-report-sidebar">
        <div class="rfs-filtros-card">
          <h3>FILTROS</h3>
          <div class="rfs-filtros-body">
            <label>Desde<input id="navFiltDesde" type="date" /></label>
            <label>Hasta<input id="navFiltHasta" type="date" /></label>
            <label>Patio
              <select id="navFiltPatio">
                <option value="">Todos los Patios</option>
                ${navieraPatios.map((p) => `<option value="${escapeHtml(p)}">${escapeHtml(p)}</option>`).join("")}
              </select>
            </label>
            <label>Naviera
              <select id="navFiltNaviera">
                <option value="">Todas las Navieras</option>
                ${navieraNavieras.map((n) => `<option value="${escapeHtml(n)}">${escapeHtml(n)}</option>`).join("")}
              </select>
            </label>
            <label>Operación
              <select id="navFiltOperacion">
                <option value="">Todas</option>
                ${navieraOperaciones.map((o) => `<option value="${escapeHtml(o)}">${escapeHtml(o)}</option>`).join("")}
              </select>
            </label>
            <label>EDI Enviado
              <select id="navFiltEdi">
                <option value="">Todos</option>
                <option value="SI">SI</option>
                <option value="NO">NO</option>
              </select>
            </label>
            <button class="btn" id="applyNavieraFilter">Filtrar</button>
          </div>
        </div>
        <div class="rfs-filtros-card">
          <h3>BUSCADORES</h3>
          <div class="rfs-filtros-body">
            <label>Término<input id="navBuscadorTermino" type="search" placeholder="Buscar..." /></label>
            <label class="rfs-buscador-label">Buscar Por</label>
            <div class="rfs-buscador-radios">
              <label><input type="radio" name="navBuscadorPor" value="3" checked /> Contenedor</label>
              <label><input type="radio" name="navBuscadorPor" value="10" /> Booking</label>
              <label><input type="radio" name="navBuscadorPor" value="0" /> Turno</label>
              <label><input type="radio" name="navBuscadorPor" value="5" /> Código RFS</label>
              <label><input type="radio" name="navBuscadorPor" value="11" /> Cliente</label>
              <label><input type="radio" name="navBuscadorPor" value="14" /> Chofer</label>
              <label><input type="radio" name="navBuscadorPor" value="18" /> Buque / Nave</label>
            </div>
            <button class="btn" id="navBuscadorBtn">Buscar</button>
          </div>
        </div>
      </aside>
      <div class="rfs-report-main">
        <div class="rfs-report-toolbar">
          <button class="btn primary" id="generarDescargaNaviero">Generar Descarga Reporte Naviero</button>
          <span class="rfs-toolbar-spacer"></span>
          <button class="btn excel" id="exportNavieroExcel">Descargar a Excel</button>
          <button class="btn cyan" id="copyNavieroClipboard">Copiar al portapapeles</button>
        </div>
        <div class="rfs-table-controls">
          <span class="rfs-show-entries">
            Show
            <select id="navShowEntries">
              <option value="20" selected>20</option>
              <option value="50">50</option>
              <option value="100">100</option>
              <option value="0">All</option>
            </select>
            entries
          </span>
          <span class="rfs-search-right">
            Search:
            <input id="searchNaviera" type="search" placeholder="" />
          </span>
        </div>
        <div class="rfs-table-scroll">
          <table id="tablaReporteNaviero">
            <thead>
              <tr>
                <th>Turno</th><th>Fecha y Hora del turno</th><th>Patio</th><th>Contenedor</th><th>Naviera</th><th>Codigo RFS</th>
                <th>Fecha de Registro DMS</th><th>Fecha de Ingreso</th><th>Dias de Estadia</th><th>Fecha de Salida</th><th>Booking</th>
                <th>Cliente</th><th>Inspector</th><th>Operacion</th><th>Nombre del Chofer</th><th>Placa del Vehiculo</th>
                <th>Fecha Despacho</th><th>Despachador</th><th>Buque / Nave</th><th>Viaje</th><th>EDI Enviado</th>
                <th>Fecha Envio EDI</th><th>Motivo In / Out</th><th>Sellos</th><th>EIR Referencial</th>
                <th>Fecha Ingreso Porteria</th>
                <th>Ventolera</th><th>Ventolera 1</th><th>Ventolera 2</th><th>Ventolera 3</th>
                <th>Plastico</th><th>Kit de seguridad</th><th>Cable</th><th>Metal</th>
                <th># Caja</th><th>Sello Nuevo</th><th>Sello Devuelto</th>
              </tr>
            </thead>
            <tbody>${navieroRowsHtml || "<tr><td colspan='37'>Sin registros navieros.</td></tr>"}</tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  const screenContent =
    currentScreen === "carga"
      ? cargaScreen
      : currentScreen === "reporte"
        ? reporteScreen
        : currentScreen === "exportacionIngreso"
          ? exportHubScreen
          : currentScreen === "exportacionSalida"
            ? exportSalidaScreenFull
            : currentScreen === "reporteDevolucion"
              ? reporteDevolucionScreen
              : currentScreen === "catalogosSellos"
                ? catalogosSellosScreen
                : navieraScreen;

  const prevExportTurnoDlg = document.querySelector<HTMLDialogElement>("#exportTurnoDialog");
  const prevExportManualDlg = document.querySelector<HTMLDialogElement>("#exportManualDialog");
  const savedExportTurnoScroll: number | null =
    isExportTurnoDialogOpen && prevExportTurnoDlg?.isConnected && prevExportTurnoDlg.open
      ? prevExportTurnoDlg.scrollTop
      : null;
  const savedExportManualScroll: number | null =
    isExportManualDialogOpen && prevExportManualDlg?.isConnected && prevExportManualDlg.open
      ? prevExportManualDlg.scrollTop
      : null;

  const prevDispatchDlg = document.querySelector<HTMLDialogElement>("#dispatchDialog");
  const savedDispatchScroll: number | null =
    isDispatchDialogOpen && prevDispatchDlg?.isConnected && prevDispatchDlg.open
      ? prevDispatchDlg.scrollTop
      : null;

  root.innerHTML = `
    <div class="layout ${isMenuCollapsed ? "menu-collapsed" : ""}">
      <header class="rfs-topbar" role="banner">
        <span class="rfs-topbar-brand">
          <span class="rfs-topbar-flag" aria-hidden="true"></span>
          <span class="rfs-topbar-title">EC RFS - DMS Ecuador</span>
        </span>
        <button class="rfs-topbar-tab" id="toggleMenu" type="button" aria-haspopup="menu" aria-expanded="${!isMenuCollapsed}">
          <span class="rfs-topbar-tab-icon" aria-hidden="true">☰</span>
          <span>Menú</span>
        </button>
        <span class="rfs-topbar-tab rfs-topbar-tab-static">
          <span class="rfs-topbar-tab-icon" aria-hidden="true">⚡</span>
          <span>Ambiente: Producción</span>
        </span>
        <span class="rfs-topbar-spacer" aria-hidden="true"></span>
        <button class="rfs-topbar-link" type="button">
          <span class="rfs-topbar-link-icon" aria-hidden="true">📺</span>
          <span>Monitor Servicios</span>
        </button>
        <button class="rfs-topbar-user" type="button" aria-haspopup="menu">
          <span class="rfs-topbar-user-avatar" aria-hidden="true">👤</span>
          <span class="rfs-topbar-user-text">Bienvenido, <strong>apptelink</strong></span>
          <span class="rfs-topbar-user-caret" aria-hidden="true">▾</span>
        </button>
      </header>
      <aside class="sidebar ${isMenuCollapsed ? "hidden" : ""}">
        <input id="menuSearch" placeholder="Buscar por ID o nombre..." />
        <h3>Sellos / Precintos</h3>
        <ul id="menuList">${menuItems}</ul>
      </aside>
      <main class="content">
        ${screenContent}
      </main>
    </div>

    <dialog id="exportTurnoDialog" class="dispatch-dialog export-ingreso-dialog">
      ${exportTurnoDialogBody}
    </dialog>
    <dialog id="exportManualDialog" class="dispatch-dialog export-ingreso-dialog">
      ${exportManualDialogBody}
    </dialog>

    <dialog id="importDialog">
      <h2>Previsualizacion de Lotes de Sellos</h2>
      <p>
        Archivo: <strong>${previewSourceFileName || "sin archivo"}</strong> |
        Registros cargados: <strong>${previewRows.length}</strong>
      </p>
      <p>Edite serie desde/hasta y texto posterior antes de confirmar.</p>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>NAVIERA</th><th>DEPOSITO</th><th>TIPO DE SELLO</th><th>LOTE</th>
              <th>SERIE DESDE</th><th>SERIE HASTA</th><th>TEXTO POSTERIOR SECUENCIA</th><th>CANTIDAD DE SELLOS</th><th># CAJA</th><th>Accion</th>
            </tr>
          </thead>
          <tbody>${previewTable || "<tr><td colspan='10'>No hay datos en el Excel.</td></tr>"}</tbody>
        </table>
      </div>
      <div class="modal-actions">
        <button class="btn ghost" id="closeImport">Cancelar</button>
        <button class="btn success" id="confirmImport">Confirmar Importacion</button>
      </div>
    </dialog>

    <dialog id="dispatchDialog" class="dispatch-dialog dispatch-scroll-dialog">
      <h2>Registrar Despacho de Cajas de Sellos</h2>
      <div class="dispatch-top-actions">
        <button class="btn" id="addDispatchRow">+ Anadir mas despachos</button>
        <button class="btn success ${canDispatch ? "" : "disabled"}" id="confirmDispatch" ${canDispatch ? "" : "disabled"}>Despachar</button>
      </div>
      ${dispatchRowsHtml || "<p>Agrega un despacho para iniciar.</p>"}
      <div class="modal-actions">
        <button class="btn ghost" id="closeDispatch">Cerrar</button>
      </div>
    </dialog>

    <dialog id="editDialog">
      <h2>Editar Lote de Sellos</h2>
      <p>Solo disponible para lotes en estado DISPONIBLE.</p>
      <div class="dispatch-grid">
        <label>Lote
          <input id="editLote" value="${editingLot?.lote ?? ""}" />
        </label>
        <label>Serie Desde
          <input id="editSecuenciaInicial" value="${editingLot?.secuenciaInicial ?? ""}" />
        </label>
        <label>Serie Hasta
          <input id="editSecuenciaFinal" value="${editingLot?.secuenciaFinal ?? ""}" />
        </label>
      </div>
      <div class="modal-actions">
        <button class="btn ghost" id="cancelEdit">Cancelar</button>
        <button class="btn success" id="saveEdit">Guardar Cambios</button>
      </div>
    </dialog>

    <dialog id="warehouseDialog" class="dispatch-dialog">
      <h2>Cambio de Bodega / Patio</h2>
      <p>
        Lotes seleccionados: <strong>${warehousePreviewRows.length}</strong>. Elija el patio destino
        <strong>RFS 1</strong> o <strong>RFS 3</strong>.
      </p>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Naviera</th><th>Tipo Sello</th><th>Codigo Lote</th><th>Patio actual</th><th>Estado</th>
            </tr>
          </thead>
          <tbody>
            ${warehouseTableHtml || "<tr><td colspan='5'>Sin lotes seleccionados</td></tr>"}
          </tbody>
        </table>
      </div>
      <div class="dispatch-grid">
        <label>Patio destino
          <select id="warehousePatioDestino">
            <option value="">Seleccione patio...</option>
            ${patioTransferOptions.map((p) => `<option value="${p}">${p}</option>`).join("")}
          </select>
        </label>
        <label>Enviado por
          <select id="warehouseEnviadoPor">
            <option value="">Seleccione...</option>
            ${dispatchedToUsers.map((u) => `<option value="${u}">${u}</option>`).join("")}
          </select>
        </label>
        <label>Solicitado por
          <select id="warehouseSolicitadoPor">
            <option value="">Seleccione...</option>
            ${requestedByUsers.map((u) => `<option value="${u}">${u}</option>`).join("")}
          </select>
        </label>
      </div>
      <div class="modal-actions">
        <button class="btn ghost" id="closeWarehouse">Cancelar</button>
        <button class="btn success" id="confirmWarehouse">Confirmar cambio</button>
      </div>
    </dialog>

    <dialog id="manualRegisterDialog">
      <h2>Registrar Sello/Precinto Individual</h2>
      <div class="manual-filter-row">
        <input id="manualFiltroCodigo" placeholder="Buscar sello existente por codigo" />
        <select id="manualFiltroNaviera">
          <option value="">Naviera (filtro)</option>
          ${navierasManual.map((n) => `<option value="${n}">${n}</option>`).join("")}
        </select>
        <select id="manualFiltroTipoSello">
          <option value="">Tipo de Sello (filtro)</option>
          ${sealTypes.map((t) => `<option value="${t}">${t}</option>`).join("")}
        </select>
      </div>
      <div class="dispatch-grid">
        <label>Naviera
          <select id="manualNaviera">
            <option value="">Seleccione naviera...</option>
            ${navierasManual.map((n) => `<option value="${n}">${n}</option>`).join("")}
          </select>
        </label>
        <label>Patio
          <select id="manualPatio">
            <option value="">Seleccione patio...</option>
            ${patiosManual.map((p) => `<option value="${p}">${p}</option>`).join("")}
          </select>
        </label>
        <label>Tipo de Sello
          <select id="manualTipoSello">
            <option value="">Seleccione tipo de sello...</option>
            ${sealTypes.map((t) => `<option value="${t}">${t}</option>`).join("")}
          </select>
        </label>
        <label>Codigo Precinto
          <input id="manualCodigo" />
        </label>
        <label># Caja
          <input id="manualCaja" type="number" />
        </label>
      </div>
      <div class="modal-actions">
        <button class="btn ghost" id="closeManualRegister">Regresar</button>
        <button class="btn success" id="saveManualRegister">Registrar</button>
      </div>
    </dialog>

    <dialog id="devolucionRechazoDialog" class="dispatch-dialog devolucion-wizard-dialog">
      <h2>Registrar devolución o rechazo</h2>
      <div class="devolucion-tipo-btns">
        <button type="button" class="btn ${devolucionTipoMov === "RECHAZO" ? "secondary" : ""}" id="devPickRechazo">Rechazo</button>
        <button type="button" class="btn ${devolucionTipoMov === "DEVOLUCION" ? "secondary" : ""}" id="devPickDevolucion">Devolución</button>
      </div>
      <p class="devolucion-hint">${devolucionTipoMov ? "" : "Seleccione el tipo de movimiento para habilitar el formulario."}</p>
      <input type="hidden" id="devTipoMovHidden" value="${devolucionTipoMov}" />
      <input type="hidden" id="devSelloNuevoCajaHidden" value="" />
      <input type="hidden" id="devEstadoSinEntrega" value="" />
      <input type="hidden" id="devRepIntEstado" value="" />
      <input type="hidden" id="devInspectorInternoSi" value="NO" />
      <input type="hidden" id="devRechazoReposicion" value="NO" />
      <input type="hidden" id="devRechazoSelloNuevoCodigoHidden" value="" />

      <fieldset id="devFormFieldset" class="devolucion-fieldset" ${devolucionTipoMov ? "" : "disabled"}>
        <div id="devBloqueContenedorNaviero" class="devolucion-reporte-stock-row" hidden>
          <div class="dispatch-grid" style="margin-top:10px">
            <label class="devolucion-field-full">Contenedor (búsqueda — reporte naviero / stock)
              <input id="devContenedor" class="devolucion-select-wide" list="devContenedorList" autocomplete="off" placeholder="Escriba o seleccione un contenedor..." />
              <datalist id="devContenedorList">${contenedorNavieroSelectOptionsHtml}</datalist>
            </label>
            <div class="devolucion-naviera-cliente">
              <label>Naviera (auto)<input id="devNaviera" class="devolucion-field-auto" readonly /></label>
              <label>Cliente (auto)<input id="devCliente" class="devolucion-field-auto" readonly /></label>
              <label>Booking (auto)<input id="devBooking" class="devolucion-field-auto" readonly /></label>
            </div>
          </div>
          <input type="hidden" id="devSelloUsado" value="" />
          <section class="card" style="margin-top:10px;padding:10px">
            <h4 style="margin:0 0 8px;font-size:14px">Sellos registrados (desde stock por contenedor)</h4>
            <div class="table-wrap">
              <table class="rep-int-table dev-sellos-table">
                <thead>
                  <tr>
                    <th>Tipo de sello</th>
                    <th>Código de sello</th>
                    <th>Sello devuelto</th>
                    <th>Estatus de sello</th>
                    <th>Cliente se lo llevó</th>
                    <th>Foto evidencia</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>${htmlDevSellosRegistradosRows()}</tbody>
              </table>
            </div>
            <button type="button" class="btn secondary small" id="devAddSelloRegistrado">+ Agregar más sellos registrados</button>
          </section>
        </div>

        <div id="devSecDevolucion" hidden>
          <div class="dev-panel dev-panel--operacion">
            <h3 class="dev-panel-title">Devolución</h3>
            <p class="devolucion-hint">ONE: kit de seguridad; SEABOARD: cable según reporte naviero.</p>
            <div class="dispatch-grid" style="margin-top:10px">
              <label>Motivo
                <select id="devMotivoDevolucion"><option value="">Seleccione...</option>${catalogMotivoOptionsHtml}</select>
              </label>
              <label>Usuario que registra
                <select id="devUsuarioDevolucion"><option value="">Seleccione...</option>${catalogUsuarioRegistraHtml}</select>
              </label>
            </div>
            <label class="devolucion-field-full" style="display:block;margin-top:10px">Observaciones
              <textarea id="devObservacionesDevolucion" rows="2" placeholder="Observaciones"></textarea>
            </label>
            <div class="dispatch-grid" style="margin-top:10px">
              <label>Usuario que reporta sello dañado
                <select id="devRolReporteDanadoDev">
                  <option value="">Seleccione...</option>
                  <option value="INSPECTOR_INTERNO">Inspector Interno</option>
                  <option value="INSPECTOR_EXTERNO">Inspector Externo</option>
                  <option value="CHOFER">Chofer</option>
                </select>
              </label>
              <label>Nombre del usuario
                <input id="devNombreReporteDanadoDev" type="text" placeholder="Escriba el nombre" />
              </label>
            </div>
          </div>
          <section class="card dev-panel dev-panel--reposicion" style="margin-top:10px;padding:10px">
            <h4 class="dev-subsection-title">Reposición (nuevo ciclo de exportación)</h4>
            <p class="devolucion-hint dev-panel-hint">Los sellos devueltos se registran arriba en el contenedor. Aquí solo precintos LIBRE para la nueva salida.</p>
            <label class="inline" style="display:block;margin-bottom:8px">
              <input type="checkbox" id="devDevNoAplicaRepo" ${devDevNoAplicaRepo ? "checked" : ""} /> No aplica reposición
            </label>
            <div class="dispatch-grid dev-repos-grid">
              <label>Turno (tabla ingreso)
                <select id="devDevTurnoRepos" ${devDevNoAplicaRepo ? "disabled" : ""}>
                  <option value="">Seleccione turno...</option>
                  ${Array.from(new Set(exportIngresoRows.map((r) => r.turno).filter(Boolean)))
                    .map((t) => `<option value="${escapeHtml(t)}">${escapeHtml(t)}</option>`)
                    .join("")}
                </select>
              </label>
            </div>
            <h4 class="dev-subsection-title dev-subsection-title--table">Sellos para nueva exportación</h4>
            <p class="devolucion-hint" style="margin-top:0">Solo códigos en stock LIBRE. No reutilice códigos de la tabla de sellos devueltos.</p>
            <div class="table-wrap">
              <table class="rep-int-table dev-sellos-table">
                <thead><tr><th>Tipo de sello</th><th>Código de sello (nuevo)</th><th>Foto (opcional)</th><th></th></tr></thead>
                <tbody>${htmlDevSellosNuevosRows()}</tbody>
              </table>
            </div>
            <button type="button" class="btn secondary small" id="devAddSelloNuevo" ${devDevNoAplicaRepo ? "disabled" : ""}>+ Agregar sello</button>
          </section>
          <p id="devMsgNoDevuelto" class="devolucion-hint" hidden>Si no regresa el sello: Missing y stock ROTO hasta regularización.</p>
        </div>

        <div id="devSecRechazo" hidden>
          <div class="dev-panel dev-panel--operacion">
            <h3 class="dev-panel-title">Rechazo</h3>
            <div class="dispatch-grid" style="margin-top:10px">
              <label>Motivo
                <select id="devMotivoRechazo"><option value="">Seleccione...</option>${catalogMotivoOptionsHtml}</select>
              </label>
              <label>Usuario que registra
                <select id="devUsuarioRechazo"><option value="">Seleccione...</option>${catalogUsuarioRegistraHtml}</select>
              </label>
            </div>
            <label class="devolucion-field-full" style="display:block;margin-top:10px">Observaciones
              <textarea id="devObservacionesRechazo" rows="2" placeholder="Observaciones"></textarea>
            </label>
            <div class="dispatch-grid" style="margin-top:10px">
              <label>Usuario que reporta sello dañado
                <select id="devRolReporteDanadoRech">
                  <option value="">Seleccione...</option>
                  <option value="INSPECTOR_INTERNO">Inspector Interno</option>
                  <option value="INSPECTOR_EXTERNO">Inspector Externo</option>
                  <option value="CHOFER">Chofer</option>
                </select>
              </label>
              <label>Nombre del usuario
                <input id="devNombreReporteDanadoRech" type="text" placeholder="Escriba el nombre" />
              </label>
            </div>
          </div>
          <section class="card dev-panel dev-panel--reposicion" style="margin-top:10px;padding:10px">
            <h4 class="dev-subsection-title">Reposición (nuevo ciclo de exportación)</h4>
            <p class="devolucion-hint dev-panel-hint">Los sellos del contenedor se gestionan arriba. Aquí solo precintos LIBRE para la nueva salida.</p>
            <label class="inline" style="display:block;margin-bottom:8px">
              <input type="checkbox" id="devRechazoNoAplicaRepo" ${devRechazoNoAplicaRepo ? "checked" : ""} /> No aplica reposición
            </label>
            <div class="dispatch-grid dev-repos-grid">
              <label>Booking (tabla ingreso)
                <select id="devRechazoBookingRepos" ${devRechazoNoAplicaRepo ? "disabled" : ""}>
                  <option value="">Seleccione booking...</option>
                  ${rechazoBookingOptionsHtml}
                </select>
              </label>
            </div>
            <h4 class="dev-subsection-title dev-subsection-title--table">Sellos para nueva exportación</h4>
            <p class="devolucion-hint" style="margin-top:0">Solo códigos en stock LIBRE. No reutilice códigos de la tabla de sellos del contenedor.</p>
            <div class="table-wrap">
              <table class="rep-int-table dev-sellos-table">
                <thead><tr><th>Tipo de sello</th><th>Código de sello (nuevo)</th><th>Foto (opcional)</th><th></th></tr></thead>
                <tbody>${htmlDevSellosNuevosRows()}</tbody>
              </table>
            </div>
            <button type="button" class="btn secondary small" id="devAddSelloNuevoRechazo" ${devRechazoNoAplicaRepo ? "disabled" : ""}>+ Agregar sello</button>
          </section>
        </div>
      </fieldset>

      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeDevolucionDialog">Cerrar</button>
        <button type="button" class="btn ghost" id="cancelDevolucionForm">Cancelar</button>
        <button type="button" class="btn success" id="confirmDevolucionRechazo">Guardar</button>
      </div>
    </dialog>

    <dialog id="devolucionImpactConfirmDialog" class="dispatch-dialog devolucion-confirm-dialog">
      <h3 class="dev-confirm-title">Confirmar registro</h3>
      <p class="devolucion-confirm-msg">¿Desea registrar esta operación? Esto impactará el inventario de sellos.</p>
      <div class="modal-actions">
        <button type="button" class="btn muted" id="devolucionImpactConfirmNo">Cancelar</button>
        <button type="button" class="btn success" id="devolucionImpactConfirmYes">Sí, continuar</button>
      </div>
    </dialog>

    <dialog id="repInternaDialog" class="dispatch-dialog devolucion-wizard-dialog">
      <h2>Registrar Rep. Interna</h2>
      <div class="devolucion-tipo-btns">
        <button type="button" class="btn ${repInternaSubtipoSel === "INTERNO" ? "secondary" : ""}" id="repIntPickInterno">Interno</button>
        <button type="button" class="btn ${repInternaSubtipoSel === "ASISTENCIA" ? "secondary" : ""}" id="repIntPickAsistencia">Asistencia</button>
      </div>
      <p class="devolucion-hint">${repInternaSubtipoSel ? `Sub-tipo: ${repInternaSubtipoSel === "ASISTENCIA" ? "Asistencia" : "Interno"}.` : "Seleccione el sub-tipo (Interno / Asistencia) para habilitar el formulario."}</p>
      <fieldset class="devolucion-fieldset" ${repInternaSubtipoSel ? "" : "disabled"}>
        <div id="repIntSecRepInterna">
          <section class="card rep-int-section">
            <p class="devolucion-hint">Seleccione el turno desde la cola de ingreso de exportación; los sellos registrados se cargan automáticamente. Use "MANUAL" para registrar un cliente sin turno.</p>
            <div class="dispatch-grid rep-int-ingreso-grid" style="margin-top:10px">
              <label>Turno (ingreso exportación)
                <input id="repIntTurnoSel" list="repIntTurnoList" autocomplete="off" placeholder="Escriba turno o MANUAL" value="${escapeHtml(repIntTurnoSel)}" />
                <datalist id="repIntTurnoList">
                  <option value="MANUAL"></option>
                  ${Array.from(new Set(exportIngresoRows.map((r) => r.turno).filter(Boolean)))
                    .map((t) => `<option value="${escapeHtml(t)}"></option>`)
                    .join("")}
                </datalist>
              </label>
              <label ${repIntIsManual ? "" : "hidden"} id="repIntClienteManualWrap">Cliente (manual)
                <select id="repIntClienteManualSel">
                  <option value="">Seleccione cliente...</option>
                  ${[...new Set(exportIngresoRows.map((r) => r.cliente).filter(Boolean))]
                    .map((c) => `<option value="${escapeHtml(c)}" ${repIntClienteManualSel === c ? "selected" : ""}>${escapeHtml(c)}</option>`)
                    .join("")}
                </select>
              </label>
              <label ${repIntIsManual ? "hidden" : ""} id="repIntClienteAutoWrap">Cliente (auto)
                <input readonly value="${escapeHtml(repIntIngRow?.cliente ?? "")}" />
              </label>
              <label>Naviera (auto)<input readonly value="${escapeHtml(repIntIngRow?.naviera ?? "")}" /></label>
              <label>Booking (auto)<input readonly value="${escapeHtml(repIntIngRow?.booking ?? "")}" /></label>
            </div>
          </section>
          <section class="card" style="margin-top:10px;padding:10px">
            <h4 style="margin:0 0 8px;font-size:14px">Sellos registrados</h4>
            <div class="table-wrap">
              <table class="rep-int-table dev-sellos-table">
                <thead>
                  <tr>
                    <th>Tipo de sello</th>
                    <th>Código de sello</th>
                    <th>Sello dañado</th>
                    <th>Foto</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>${htmlRepIntSellosRegistradosRows()}</tbody>
              </table>
            </div>
            <button type="button" class="btn secondary small" id="repIntAddSelloRegistrado">+ Agregar más sellos</button>
          </section>
          <section class="card" style="margin-top:10px;padding:10px">
            <h4 style="margin:0 0 8px;font-size:14px">Sellos nuevos</h4>
            <div class="table-wrap">
              <table class="rep-int-table dev-sellos-table">
                <thead>
                  <tr>
                    <th>Tipo de sello</th>
                    <th>Código de sello (LIBRE manual)</th>
                    <th>Foto de sello nuevo</th>
                    <th></th>
                  </tr>
                </thead>
                <tbody>${htmlRepIntSellosNuevosRows()}</tbody>
              </table>
            </div>
            <button type="button" class="btn secondary small" id="repIntAddSelloNuevo">+ Agregar más sellos</button>
          </section>
          <div class="dispatch-grid rep-int-footer-grid" style="margin-top:12px">
            <label class="devolucion-field-full">Observación
              <textarea id="repIntObs" rows="2" placeholder="Observaciones"></textarea>
            </label>
            <label class="devolucion-field-full">Usuario que registra
              <select id="repIntUsuario">
                <option value="">Seleccione...</option>
                ${catalogUsuarioRegistraHtml}
              </select>
            </label>
          </div>
        </div>
      </fieldset>
      <div class="modal-actions">
        <button type="button" class="btn ghost" id="cancelRepInternaForm">Cancelar</button>
        <button type="button" class="btn success" id="confirmRepInterna">Guardar</button>
      </div>
    </dialog>

    <dialog id="devolucionDetalleDialog" class="dispatch-dialog devolucion-detalle-dialog">
      <h2>Detalle del registro</h2>
      <div id="devolucionDetalleBody" class="devolucion-detalle-body"></div>
      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeDevolucionDetalle">Cerrar</button>
      </div>
    </dialog>

    <dialog id="navieroEditDialog" class="dispatch-dialog">
      <h2>Editar sellos del contenedor</h2>
      <p class="devolucion-hint">Contenedor: <strong id="neContenedorLabel"></strong></p>
      <input type="hidden" id="neRowId" />
      <div class="dispatch-grid">
        <label>Ventolera<input id="neVentolera" /></label>
        <label>Ventolera 1<input id="neVentolera1" /></label>
        <label>Ventolera 2<input id="neVentolera2" /></label>
        <label>Ventolera 3<input id="neVentolera3" /></label>
        <label>Plastico<input id="nePlastico" /></label>
        <label>Kit seguridad<input id="neKit" /></label>
        <label>Cable<input id="neCable" /></label>
        <label>Metal<input id="neMetal" /></label>
        <label># Caja sellos<input id="neNumCaja" /></label>
        <label>Sello nuevo<input id="neSelloNuevo" /></label>
        <label>Sello devuelto<input id="neSelloDevuelto" /></label>
      </div>
      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeNavieroEdit">Cancelar</button>
        <button type="button" class="btn success" id="saveNavieroEdit">Guardar</button>
      </div>
    </dialog>
  `;

  bindEvents();

  if (isExportTurnoDialogOpen) {
    const d = document.querySelector<HTMLDialogElement>("#exportTurnoDialog");
    d?.showModal();
    if (d != null && savedExportTurnoScroll != null) {
      requestAnimationFrame(() => {
        d.scrollTop = savedExportTurnoScroll;
      });
    }
  }
  if (isExportManualDialogOpen) {
    const d = document.querySelector<HTMLDialogElement>("#exportManualDialog");
    d?.showModal();
    if (d != null && savedExportManualScroll != null) {
      requestAnimationFrame(() => {
        d.scrollTop = savedExportManualScroll;
      });
    }
  }
  if (isDispatchDialogOpen) {
    const d = document.querySelector<HTMLDialogElement>("#dispatchDialog");
    d?.showModal();
    if (d != null && savedDispatchScroll != null) {
      requestAnimationFrame(() => {
        d.scrollTop = savedDispatchScroll;
      });
    }
  }
}

function createDispatchRow(): DispatchFormRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: "",
    caja: "",
    codigoLote: "",
    naviera: "",
    depositoDestino: "",
    secuenciaInicial: "",
    secuenciaFinal: "",
    despachadoA: "",
    solicitadoPor: ""
  };
}

function createDispatchRowFromLot(lot: LotRow): DispatchFormRow {
  return {
    id: crypto.randomUUID(),
    tipoSello: lot.tipoSello,
    caja: String(lot.caja),
    codigoLote: lot.codigoLote,
    naviera: lot.naviera,
    depositoDestino: lot.patio,
    secuenciaInicial: String(lot.secuenciaInicial),
    secuenciaFinal: String(lot.secuenciaFinal),
    despachadoA: "",
    solicitadoPor: ""
  };
}

function syncDispatchRowWithLot(row: DispatchFormRow): void {
  const lot = lots.find((l) => l.codigoLote === row.codigoLote && l.estado === "DISPONIBLE");
  if (!lot) {
    row.naviera = "";
    row.depositoDestino = "";
    row.secuenciaInicial = "";
    row.secuenciaFinal = "";
    return;
  }
  row.naviera = lot.naviera;
  row.depositoDestino = lot.patio;
  row.secuenciaInicial = String(lot.secuenciaInicial);
  row.secuenciaFinal = String(lot.secuenciaFinal);
}

function rfsRefreshShowEntries(tableId: string, selectId: string): void {
  const sel = document.querySelector<HTMLSelectElement>(`#${selectId}`);
  const n = parseInt(sel?.value || "0", 10) || 0;
  const table = document.querySelector<HTMLTableElement>(`#${tableId}`);
  if (!table) return;
  let shown = 0;
  table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
    delete row.dataset.rfsEntriesHidden;
    if (row.dataset.rfsFilterHidden === "1" || row.dataset.rfsBuscadorHidden === "1") {
      row.style.display = "none";
      return;
    }
    if (n === 0 || shown < n) {
      row.style.display = "";
      shown += 1;
    } else {
      row.style.display = "none";
      row.dataset.rfsEntriesHidden = "1";
    }
  });
}

/** Conecta el selector "Show N entries" con una tabla. */
function rfsWireShowEntries(selectId: string, tableId: string): void {
  const sel = document.querySelector<HTMLSelectElement>(`#${selectId}`);
  const apply = (): void => rfsRefreshShowEntries(tableId, selectId);
  sel?.addEventListener("change", apply);
  apply();
}

/**
 * Conecta el panel BUSCADORES (input + radios + botón) con una tabla.
 * El value del radio puede ser un índice de columna ("3") o varios separados por "|" ("10|13").
 */
function rfsWireBuscador(
  termInputId: string,
  radioName: string,
  buttonId: string,
  tableId: string,
  showEntriesSelectId?: string
): void {
  const input = document.querySelector<HTMLInputElement>(`#${termInputId}`);
  const apply = (): void => {
    const term = (input?.value || "").trim().toLowerCase();
    const checked = document.querySelector<HTMLInputElement>(`input[name="${radioName}"]:checked`);
    const colSpec = checked?.value || "";
    const cols = colSpec
      .split("|")
      .map((s) => parseInt(s, 10))
      .filter((n) => !Number.isNaN(n));
    const table = document.querySelector<HTMLTableElement>(`#${tableId}`);
    if (!table) return;
    table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
      if (!term) {
        delete row.dataset.rfsBuscadorHidden;
      } else {
        const ok = cols.some((c) => {
          const cellText = (row.cells[c]?.textContent || "").trim().toLowerCase();
          return cellText.includes(term);
        });
        if (ok) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      }
    });
    if (showEntriesSelectId) rfsRefreshShowEntries(tableId, showEntriesSelectId);
    else {
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        const hidden =
          row.dataset.rfsFilterHidden === "1" || row.dataset.rfsBuscadorHidden === "1";
        row.style.display = hidden ? "none" : "";
      });
    }
  };
  document.querySelector(`#${buttonId}`)?.addEventListener("click", apply);
  input?.addEventListener("keydown", (ev) => {
    if ((ev as KeyboardEvent).key === "Enter") {
      ev.preventDefault();
      apply();
    }
  });
  input?.addEventListener("input", () => {
    if (!input.value.trim()) apply();
  });
}

function bindEvents(): void {
  document.querySelector("#toggleMenu")?.addEventListener("click", () => {
    isMenuCollapsed = !isMenuCollapsed;
    render();
  });

  const menuSearch = document.querySelector<HTMLInputElement>("#menuSearch");
  menuSearch?.addEventListener("input", () => {
    const term = menuSearch.value.toLowerCase();
    document.querySelectorAll<HTMLElement>(".menu-item").forEach((item) => {
      item.style.display = item.dataset.menu?.toLowerCase().includes(term) ? "block" : "none";
    });
  });

  document.querySelectorAll<HTMLElement>(".menu-item[data-screen]").forEach((item) => {
    item.addEventListener("click", () => {
      const target = item.dataset.screen;
      if (
        target === "carga" ||
        target === "reporte" ||
        target === "exportacionIngreso" ||
        target === "exportacionSalida" ||
        target === "naviera" ||
        target === "reporteDevolucion" ||
        target === "catalogosSellos"
      ) {
        if (target !== "carga") {
          isDispatchDialogOpen = false;
        }
        if (target !== "exportacionIngreso" && target !== "exportacionSalida") {
          closeExportEditSellosPanel();
        } else if (
          (target === "exportacionIngreso" && exportEditSellosContext?.source !== "ingreso") ||
          (target === "exportacionSalida" && exportEditSellosContext?.source !== "salida")
        ) {
          closeExportEditSellosPanel();
        }
        currentScreen = target as ScreenKey;
        filteredSealRows = [...sealStockRows];
        reportPage = 1;
        applyCargaFilters();
        render();
      }
    });
  });

  document.querySelector("#exportCargaExcel")?.addEventListener("click", () => {
    const aoa: Array<Array<string | number | boolean>> = [
      [
        "Fecha",
        "Estado",
        "Codigo de Lote",
        "Naviera",
        "Patio",
        "Tipo Sello",
        "Lote",
        "Serie Desde",
        "Serie Hasta",
        "Cantidad de Sellos",
        "#Caja",
        "Ubicacion (bodega o despacho)"
      ],
      ...filteredLots.map((r) => [
        r.fechaRegistro,
        r.estado,
        r.codigoLote,
        r.naviera,
        r.patio,
        r.tipoSello,
        r.lote,
        serieDesdeConPosterior(r),
        serieHastaConPosterior(r),
        expandSerieRange(r.secuenciaInicial, r.secuenciaFinal).length,
        r.caja,
        formatLotUbicacionDespacho(r)
      ])
    ];
    exportAoaToExcel(aoa, "reporte_carga_lotes.xlsx", "CargaLotes");
  });

  if (currentScreen === "carga") {
    rfsWireShowEntries("cargaShowEntries", "tablaCargaLotes");

    document.querySelector<HTMLInputElement>("#searchCarga")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaCargaLotes");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaCargaLotes", "cargaShowEntries");
    });

    document.querySelector("#copyCargaClipboard")?.addEventListener("click", async () => {
      const table = document.querySelector<HTMLTableElement>("#tablaCargaLotes");
      if (!table) return;
      const lines: string[] = [];
      const header = Array.from(table.querySelectorAll("thead th"))
        .map((th) => (th.textContent || "").trim())
        .join("\t");
      lines.push(header);
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    });
  }
  document.querySelector("#exportStockExcel")?.addEventListener("click", () => {
    const aoa: Array<Array<string | number | boolean>> = [
      [
        "Naviera",
        "Tipo Sello",
        "Codigo Sello",
        "#Caja",
        "Actividad",
        "Fecha Despacho Caja",
        "Usuario Despacho Caja",
        "Solicitado por",
        "Despachado a",
        "Deposito Destino",
        "Contenedor",
        "Booking",
        "Fecha Despacho Contenedor",
        "Usuario Inhabilitacion",
        "Observación/Comentarios",
        "Estatus"
      ],
      ...filteredSealRows.map((r) => [
        r.naviera,
        r.tipoSello,
        r.codigoSello,
        r.caja,
        r.actividad,
        r.fechaDespachoCaja,
        r.usuarioDespachoCaja,
        r.solicitadoPor,
        r.despachadoA,
        r.depositoDestino,
        r.contenedor || "",
        r.booking || "",
        r.fechaDespachoContenedor || "",
        r.usuarioInhabilitacion || "",
        [r.observacionInhabilitacion, r.comentarios].filter(Boolean).join(" | "),
        deriveSealEstatus(r)
      ])
    ];
    exportAoaToExcel(aoa, "reporte_stock_sellos.xlsx", "StockSellos");
  });
  document.querySelector("#simularDespachoExportaciones")?.addEventListener("click", () => {
    simularDespachoIngresosAExportSalida();
    render();
  });
  document.querySelector("#exportDevolucionExcel")?.addEventListener("click", () => {
    exportTableByIdToExcel("tablaReporteDevolucion", "reporte_devolucion_rechazo.xlsx", "DevolucionRechazo");
  });
  document.querySelector("#exportNavieroExcel")?.addEventListener("click", () => {
    exportTableByIdToExcel("tablaReporteNaviero", "reporte_naviero_sellos.xlsx", "Naviero");
  });
  if (currentScreen === "reporteDevolucion") {
    const applyDevolucionSidebarFilters = (): void => {
      const desde = (document.querySelector<HTMLInputElement>("#devFiltDesde")?.value || "").trim();
      const hasta = (document.querySelector<HTMLInputElement>("#devFiltHasta")?.value || "").trim();
      const naviera = (document.querySelector<HTMLSelectElement>("#devFiltNaviera")?.value || "").trim().toLowerCase();
      const tipoSello = (document.querySelector<HTMLSelectElement>("#devFiltTipoSello")?.value || "").trim().toLowerCase();
      const tipoMov = (document.querySelector<HTMLSelectElement>("#devFiltTipo")?.value || "").trim().toLowerCase();
      const estatus = (document.querySelector<HTMLSelectElement>("#devFiltEstatus")?.value || "").trim().toLowerCase();
      const missing = (document.querySelector<HTMLSelectElement>("#devFiltMissing")?.value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaReporteDevolucion");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        const fechaIns = (row.cells[2]?.textContent || "").trim();
        const navieraCell = (row.cells[3]?.textContent || "").trim().toLowerCase();
        const tipoSelloCell = (row.cells[8]?.textContent || "").trim().toLowerCase();
        const tipoMovCell = (row.cells[23]?.textContent || "").trim().toLowerCase();
        const estatusCell = (row.cells[25]?.textContent || "").trim().toLowerCase();
        const missingCell = (row.cells[26]?.textContent || "").trim().toLowerCase();
        let ok = true;
        if (desde && fechaIns && fechaIns !== "-" && fechaIns.slice(0, 10) < desde) ok = false;
        if (hasta && fechaIns && fechaIns !== "-" && fechaIns.slice(0, 10) > hasta) ok = false;
        if (naviera && !navieraCell.includes(naviera)) ok = false;
        if (tipoSello && !tipoSelloCell.includes(tipoSello)) ok = false;
        if (tipoMov && !tipoMovCell.includes(tipoMov)) ok = false;
        if (estatus && estatusCell !== estatus) ok = false;
        if (missing) {
          const isMissingLike =
            missingCell.includes("missing") || missingCell === "si";
          const isCobro = missingCell.includes("cobro");
          if (missing === "missing" && !isMissingLike) ok = false;
          else if (missing.includes("cobro") && !isCobro) ok = false;
        }
        if (ok) delete row.dataset.rfsFilterHidden;
        else row.dataset.rfsFilterHidden = "1";
      });
      rfsRefreshShowEntries("tablaReporteDevolucion", "devShowEntries");
    };

    document.querySelector("#applyDevolucionFilter")?.addEventListener("click", () => {
      applyDevolucionSidebarFilters();
    });

    rfsWireBuscador("devBuscadorTermino", "devBuscadorPor", "devBuscadorBtn", "tablaReporteDevolucion", "devShowEntries");
    rfsWireShowEntries("devShowEntries", "tablaReporteDevolucion");

    document.querySelector<HTMLInputElement>("#searchDevolucion")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaReporteDevolucion");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaReporteDevolucion", "devShowEntries");
    });

    document.querySelector("#copyDevolucionClipboard")?.addEventListener("click", async () => {
      const table = document.querySelector<HTMLTableElement>("#tablaReporteDevolucion");
      if (!table) return;
      const lines: string[] = [];
      const header = Array.from(table.querySelectorAll("thead th"))
        .map((th) => (th.textContent || "").trim())
        .join("\t");
      lines.push(header);
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    });

    document.querySelector("#generarDescargaDevolucion")?.addEventListener("click", () => {
      exportTableByIdToExcel("tablaReporteDevolucion", "reporte_devolucion_rechazo.xlsx", "DevolucionRechazo");
    });

    const paintDevolucionDetalle = (id: string): void => {
      const r = devolucionReportRows.find((x) => x.id === id);
      if (!r) return;
      const body = document.querySelector("#devolucionDetalleBody");
      if (!body) return;
      const esc = escapeHtml;
      const imgDev = r.evidenciaDevueltoDataUrl
        ? `<figure class="devolucion-detalle-img"><figcaption>Sello devuelto (${esc(r.evidenciaDevuelto)})</figcaption><img src="${r.evidenciaDevueltoDataUrl}" alt="Evidencia devuelto" /></figure>`
        : `<p><em>Sin imagen de sello devuelto</em></p>`;
      const imgEnv = r.evidenciaEnviadoDataUrl
        ? `<figure class="devolucion-detalle-img"><figcaption>Sello nuevo (${esc(r.evidenciaEnviado)})</figcaption><img src="${r.evidenciaEnviadoDataUrl}" alt="Evidencia nuevo" /></figure>`
        : `<p><em>Sin imagen de sello nuevo</em></p>`;
      body.innerHTML = `
        <div class="devolucion-detalle-text">
          <p><strong>Fecha registro:</strong> ${esc(r.fechaRegistro)}</p>
          <p><strong>Fecha inspección:</strong> ${esc(r.fechaInspeccion || r.fechaRegistro || "-")}</p>
          <p><strong>Contenedor:</strong> ${esc(r.contenedor)}</p>
          <p><strong>Fecha ingreso / salida:</strong> ${esc(r.fechaIngreso || "-")} / ${esc(r.fechaSalida || "-")}</p>
          <p><strong>Naviera:</strong> ${esc(r.naviera)} | <strong>Deposito:</strong> ${esc(r.deposito)}</p>
          <p><strong>Booking:</strong> ${esc(r.booking)} | <strong>Turno:</strong> ${esc(r.turno)} | <strong>Tipo contenedor:</strong> ${esc(r.tipoContenedor)}</p>
          <p><strong>Tipo sello:</strong> ${esc(r.tipoSello)} | <strong>Tipo mov.:</strong> ${esc(
            r.tipoMovimiento === "RECHAZO"
              ? "Rechazo"
              : r.tipoMovimiento === "DEVOLUCION"
                ? "Devolución"
                : r.tipoMovimiento === "REP_INTERNA"
                  ? r.repInternaSubtipo === "ASISTENCIA"
                    ? "Asistencia"
                    : "Interno"
                  : r.tipoMovimiento
          )} | <strong>Escenario:</strong> ${esc(r.escenario)}</p>
          <p><strong>Sello devuelto / nuevo:</strong> ${esc(r.selloDevuelto || "-")} / ${esc(r.selloNuevo)}</p>
          <p><strong>Caja devuelto / nuevo:</strong> ${esc(r.cajaSelloDevuelto || "-")} / ${esc(r.cajaSelloNuevo)}</p>
          <p><strong>Usuario:</strong> ${esc(r.usuarioIngreso)} | <strong>Inspector:</strong> ${esc(r.inspector)}</p>
          <p><strong>Usuario reporta dañado:</strong> ${esc(
            (() => {
              const rol =
                r.rolReporteDanado === "INSPECTOR_INTERNO"
                  ? "Inspector Interno"
                  : r.rolReporteDanado === "INSPECTOR_EXTERNO"
                    ? "Inspector Externo"
                    : r.rolReporteDanado === "CHOFER"
                      ? "Chofer"
                      : "";
              const nombre = (r.nombreReporteDanado || "").trim();
              if (rol && nombre) return `${rol} — ${nombre}`;
              if (nombre) return nombre;
              if (rol) return rol;
              return "-";
            })()
          )}</p>
          <p><strong>Regresa fisico:</strong> ${r.regresaSelloFisico ? "SI" : "NO"} | <strong>Sin entrega:</strong> ${esc(
            r.estadoSinEntregaFisica === "MISSING"
              ? "Missing"
              : r.estadoSinEntregaFisica === "COBRO_AL_CLIENTE"
                ? "Cobro al cliente"
                : "-"
          )} | <strong>Estatus devuelto:</strong> ${esc(
            r.estatusSelloFisico === "OPERATIVO" ? "Operativo" : r.estatusSelloFisico === "DAÑADO" ? "Dañado" : "-"
          )} | <strong>Reposicion:</strong> ${r.regresaSelloFisico ? (r.reposicion ? "SI" : "NO") : "-"} | <strong>Dañado (log):</strong> ${r.selloDanado ? "SI" : "NO"}</p>
          <p><strong>Motivo:</strong> ${esc(r.motivo)}</p>
          <p><strong>Comentario:</strong> ${esc(r.comentario || "-")}</p>
        </div>
        <div class="devolucion-detalle-fotos">${imgDev}${imgEnv}</div>
      `;
      document.querySelector<HTMLDialogElement>("#devolucionDetalleDialog")?.showModal();
    };
    document.querySelectorAll<HTMLButtonElement>("button[data-devolucion-detalle]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.devolucionDetalle;
        if (id) paintDevolucionDetalle(id);
      });
    });
    document.querySelector("#closeDevolucionDetalle")?.addEventListener("click", () => {
      document.querySelector<HTMLDialogElement>("#devolucionDetalleDialog")?.close();
    });
    return;
  }

  if (currentScreen === "catalogosSellos") {
    const addOne = (inputId: string, tipo: CatalogTipo): void => {
      const v = (document.querySelector<HTMLInputElement>(`#${inputId}`)?.value || "").trim();
      if (!v) {
        alert("Escriba un nombre.");
        return;
      }
      catalogItems.push({ id: crypto.randomUUID(), tipo, nombre: v });
      const inp = document.querySelector<HTMLInputElement>(`#${inputId}`);
      if (inp) inp.value = "";
      render();
    };
    document.querySelector("#catAddMotivo")?.addEventListener("click", () => addOne("catNewMotivo", "MOTIVO"));
    document.querySelector("#catAddInspector")?.addEventListener("click", () => addOne("catNewInspector", "INSPECTOR_INTERNO"));
    document.querySelector("#catAddUsuario")?.addEventListener("click", () => addOne("catNewUsuario", "USUARIO_REGISTRA"));
    document.querySelector("#catTplMotivo")?.addEventListener("click", () => {
      downloadCatalogPlantilla("plantilla_catalogo_motivos.xlsx");
    });
    document.querySelector("#catTplInspector")?.addEventListener("click", () => {
      downloadCatalogPlantilla("plantilla_catalogo_inspector_interno.xlsx");
    });
    document.querySelector("#catTplUsuario")?.addEventListener("click", () => {
      downloadCatalogPlantilla("plantilla_catalogo_usuario_registra.xlsx");
    });
    document.querySelector("#catImportMotivo")?.addEventListener("click", async () => {
      const f = document.querySelector<HTMLInputElement>("#catFileMotivo")?.files?.[0];
      if (!f) {
        alert("Seleccione un archivo Excel.");
        return;
      }
      try {
        await importCatalogFromExcelFile(f, "MOTIVO");
        render();
      } catch {
        alert("No se pudo importar el Excel.");
      }
    });
    document.querySelector("#catImportInspector")?.addEventListener("click", async () => {
      const f = document.querySelector<HTMLInputElement>("#catFileInspector")?.files?.[0];
      if (!f) {
        alert("Seleccione un archivo Excel.");
        return;
      }
      try {
        await importCatalogFromExcelFile(f, "INSPECTOR_INTERNO");
        render();
      } catch {
        alert("No se pudo importar el Excel.");
      }
    });
    document.querySelector("#catImportUsuario")?.addEventListener("click", async () => {
      const f = document.querySelector<HTMLInputElement>("#catFileUsuario")?.files?.[0];
      if (!f) {
        alert("Seleccione un archivo Excel.");
        return;
      }
      try {
        await importCatalogFromExcelFile(f, "USUARIO_REGISTRA");
        render();
      } catch {
        alert("No se pudo importar el Excel.");
      }
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-cat-edit]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.catEdit;
        const row = catalogItems.find((c) => c.id === id);
        if (!row) return;
        const nv = window.prompt("Nuevo nombre", row.nombre);
        if (nv == null) return;
        const t = nv.trim();
        if (!t) return;
        row.nombre = t;
        render();
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-cat-del]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.catDel;
        const ix = catalogItems.findIndex((c) => c.id === id);
        if (ix >= 0) catalogItems.splice(ix, 1);
        render();
      });
    });
    return;
  }

  if (currentScreen === "naviera") {
    const applyNavieraSidebarFilters = (): void => {
      const desde = (document.querySelector<HTMLInputElement>("#navFiltDesde")?.value || "").trim();
      const hasta = (document.querySelector<HTMLInputElement>("#navFiltHasta")?.value || "").trim();
      const patio = (document.querySelector<HTMLSelectElement>("#navFiltPatio")?.value || "").trim().toLowerCase();
      const naviera = (document.querySelector<HTMLSelectElement>("#navFiltNaviera")?.value || "").trim().toLowerCase();
      const operacion = (document.querySelector<HTMLSelectElement>("#navFiltOperacion")?.value || "").trim().toLowerCase();
      const edi = (document.querySelector<HTMLSelectElement>("#navFiltEdi")?.value || "").trim().toUpperCase();
      const table = document.querySelector<HTMLTableElement>("#tablaReporteNaviero");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        const fechaIngreso = (row.cells[7]?.textContent || "").trim(); // Fecha de Ingreso
        const patioCell = (row.cells[2]?.textContent || "").trim().toLowerCase();
        const navieraCell = (row.cells[4]?.textContent || "").trim().toLowerCase();
        const operacionCell = (row.cells[13]?.textContent || "").trim().toLowerCase();
        const ediCell = (row.cells[20]?.textContent || "").trim().toUpperCase();
        let ok = true;
        if (desde && fechaIngreso && fechaIngreso < desde) ok = false;
        if (hasta && fechaIngreso && fechaIngreso > hasta) ok = false;
        if (patio && !patioCell.includes(patio)) ok = false;
        if (naviera && !navieraCell.includes(naviera)) ok = false;
        if (operacion && !operacionCell.includes(operacion)) ok = false;
        if (edi && ediCell !== edi) ok = false;
        if (ok) delete row.dataset.rfsFilterHidden;
        else row.dataset.rfsFilterHidden = "1";
      });
      rfsRefreshShowEntries("tablaReporteNaviero", "navShowEntries");
    };

    document.querySelector("#applyNavieraFilter")?.addEventListener("click", () => {
      applyNavieraSidebarFilters();
    });

    rfsWireBuscador("navBuscadorTermino", "navBuscadorPor", "navBuscadorBtn", "tablaReporteNaviero", "navShowEntries");
    rfsWireShowEntries("navShowEntries", "tablaReporteNaviero");

    document.querySelector<HTMLInputElement>("#searchNaviera")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaReporteNaviero");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaReporteNaviero", "navShowEntries");
    });

    document.querySelector("#copyNavieroClipboard")?.addEventListener("click", async () => {
      const table = document.querySelector<HTMLTableElement>("#tablaReporteNaviero");
      if (!table) return;
      const lines: string[] = [];
      const header = Array.from(table.querySelectorAll("thead th"))
        .map((th) => (th.textContent || "").trim())
        .join("\t");
      lines.push(header);
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    });

    document.querySelector("#generarDescargaNaviero")?.addEventListener("click", () => {
      exportTableByIdToExcel("tablaReporteNaviero", "reporte_naviero_sellos.xlsx", "Naviero");
    });

    const openNavieroEdit = (id: string): void => {
      const row = navieroReportRows.find((x) => x.id === id);
      if (!row) return;
      const set = (sel: string, v: string) => {
        const el = document.querySelector<HTMLInputElement>(sel);
        if (el) el.value = v;
      };
      set("#neRowId", row.id);
      const lbl = document.querySelector("#neContenedorLabel");
      if (lbl) lbl.textContent = row.contenedor;
      set("#neVentolera", row.selloVentolera || "");
      set("#neVentolera1", row.selloVentolera1 || "");
      set("#neVentolera2", row.selloVentolera2 || "");
      set("#neVentolera3", row.selloVentolera3 || "");
      set("#nePlastico", row.selloPlastico || "");
      set("#neKit", row.selloKitSeguridad || "");
      set("#neCable", row.selloCable || "");
      set("#neMetal", row.selloMetal || "");
      set("#neNumCaja", row.numCajaSellos || "");
      set("#neSelloNuevo", row.selloNuevo || "");
      set("#neSelloDevuelto", row.selloDevuelto || "");
      document.querySelector<HTMLDialogElement>("#navieroEditDialog")?.showModal();
    };
    document.querySelectorAll<HTMLButtonElement>("button[data-edit-naviero]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.editNaviero;
        if (id) openNavieroEdit(id);
      });
    });
    document.querySelector("#closeNavieroEdit")?.addEventListener("click", () => {
      document.querySelector<HTMLDialogElement>("#navieroEditDialog")?.close();
    });
    document.querySelector("#saveNavieroEdit")?.addEventListener("click", () => {
      const rowId = (document.querySelector<HTMLInputElement>("#neRowId")?.value || "").trim();
      const nv = navieroReportRows.find((x) => x.id === rowId);
      if (!nv) return;
      const g = (sel: string) => (document.querySelector<HTMLInputElement>(sel)?.value || "").trim();
      nv.selloVentolera = g("#neVentolera");
      nv.selloVentolera1 = g("#neVentolera1");
      nv.selloVentolera2 = g("#neVentolera2");
      nv.selloVentolera3 = g("#neVentolera3");
      nv.selloPlastico = g("#nePlastico");
      nv.selloKitSeguridad = g("#neKit");
      nv.selloCable = g("#neCable");
      nv.selloMetal = g("#neMetal");
      nv.numCajaSellos = g("#neNumCaja");
      nv.selloNuevo = g("#neSelloNuevo");
      nv.selloDevuelto = g("#neSelloDevuelto");
      rebuildNavieroSellosList(nv);
      document.querySelector<HTMLDialogElement>("#navieroEditDialog")?.close();
      render();
    });
    return;
  }

  if (currentScreen === "exportacionIngreso") {
    rfsWireShowEntries("expIngShowEntries", "tablaExportIngresos");

    document.querySelector<HTMLInputElement>("#searchExpIng")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaExportIngresos");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaExportIngresos", "expIngShowEntries");
    });

    const copyExpIngTable = async (): Promise<void> => {
      const table = document.querySelector<HTMLTableElement>("#tablaExportIngresos");
      if (!table) return;
      const lines: string[] = [];
      lines.push(
        Array.from(table.querySelectorAll("thead th"))
          .map((th) => (th.textContent || "").trim())
          .join("\t")
      );
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    };

    document.querySelector("#copyExpIngClipboard")?.addEventListener("click", () => {
      void copyExpIngTable();
    });
    document.querySelector("#exportExpIngExcel")?.addEventListener("click", () => {
      exportTableByIdToExcel("tablaExportIngresos", "ingresos_exportacion.xlsx", "IngresosExportacion");
    });

    document.querySelector("#openExportTurnoDialog")?.addEventListener("click", () => {
      isExportTurnoDialogOpen = true;
      render();
    });
    document.querySelector("#openExportManualDialog")?.addEventListener("click", () => {
      if (manualExportSealRows.length === 0) manualExportSealRows = [createExportSealRow()];
      isExportManualDialogOpen = true;
      render();
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-delete-export-ingreso]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.deleteExportIngreso;
        const ix = exportIngresoRows.findIndex((r) => r.id === id);
        if (ix >= 0) exportIngresoRows.splice(ix, 1);
        render();
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-export-edit-interno]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rowId = btn.dataset.exportEditInterno;
        const source = btn.dataset.exportEditSource as ExportEditSellosSource | undefined;
        if (!rowId || source !== "ingreso") return;
        openExportEditSellosPanel("INTERNO", source, rowId);
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-export-edit-asistencia]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rowId = btn.dataset.exportEditAsistencia;
        const source = btn.dataset.exportEditSource as ExportEditSellosSource | undefined;
        if (!rowId || source !== "ingreso") return;
        openExportEditSellosPanel("ASISTENCIA", source, rowId);
      });
    });
    document.querySelector("#cancelExportEditSellos")?.addEventListener("click", () => {
      closeExportEditSellosPanel();
      render();
    });
    document.querySelector("#confirmExportEditSellos")?.addEventListener("click", () => {
      const usuario = (document.querySelector<HTMLSelectElement>("#exportEditUsuario")?.value || "").trim();
      const obs = (document.querySelector<HTMLTextAreaElement>("#exportEditObs")?.value || "").trim();
      if (!usuario) {
        alert("Seleccione usuario que registra.");
        return;
      }
      if (exportEditSellosContext) {
        const ing = exportIngresoRows.find((r) => r.id === exportEditSellosContext!.rowId);
        if (ing) {
          stockSellosUsadosPorBookingContenedor(ing.booking, ing.contenedor)
            .filter((s) => sealMatchesExportEditSubtipo(s, exportEditSellosSubtipo as ExportEditSellosSubtipo))
            .forEach((s) => {
              appendStockComment(
                s,
                `Edición exportación (${exportEditSellosSubtipo === "ASISTENCIA" ? "Asistencia" : "Interno"}) por ${usuario}.`
              );
              if (obs) appendStockComment(s, obs);
            });
        }
      }
      closeExportEditSellosPanel();
      alert("SELLOS_ACTUALIZADOS");
      render();
    });
    document.querySelectorAll<HTMLElement>("[data-export-edit-backdrop]").forEach((backdrop) => {
      backdrop.addEventListener("click", (e) => {
        if (e.target === backdrop) {
          closeExportEditSellosPanel();
          render();
        }
      });
    });
  }

  if (currentScreen === "exportacionSalida") {
    rfsWireShowEntries("expSalShowEntries", "tablaExportSalidas");

    document.querySelector<HTMLInputElement>("#searchExpSal")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaExportSalidas");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaExportSalidas", "expSalShowEntries");
    });

    const copyExpSalTable = async (): Promise<void> => {
      const table = document.querySelector<HTMLTableElement>("#tablaExportSalidas");
      if (!table) return;
      const lines: string[] = [];
      lines.push(
        Array.from(table.querySelectorAll("thead th"))
          .map((th) => (th.textContent || "").trim())
          .join("\t")
      );
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    };

    document.querySelector("#copyExpSalClipboard")?.addEventListener("click", () => {
      void copyExpSalTable();
    });
    document.querySelector("#exportExpSalExcel")?.addEventListener("click", () => {
      exportTableByIdToExcel("tablaExportSalidas", "salidas_exportacion.xlsx", "SalidasExportacion");
    });
    document.querySelector("#generarDescargaExpSal")?.addEventListener("click", () => {
      exportTableByIdToExcel("tablaExportSalidas", "salidas_exportacion.xlsx", "SalidasExportacion");
    });

    document.querySelectorAll<HTMLButtonElement>("button[data-delete-export-salida]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.deleteExportSalida;
        const ix = exportSalidaRows.findIndex((r) => r.id === id);
        if (ix >= 0) exportSalidaRows.splice(ix, 1);
        render();
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-export-edit-interno]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rowId = btn.dataset.exportEditInterno;
        const source = btn.dataset.exportEditSource as ExportEditSellosSource | undefined;
        if (!rowId || source !== "salida") return;
        openExportEditSellosPanel("INTERNO", source, rowId);
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-export-edit-asistencia]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rowId = btn.dataset.exportEditAsistencia;
        const source = btn.dataset.exportEditSource as ExportEditSellosSource | undefined;
        if (!rowId || source !== "salida") return;
        openExportEditSellosPanel("ASISTENCIA", source, rowId);
      });
    });
    document.querySelector("#cancelExportEditSellos")?.addEventListener("click", () => {
      closeExportEditSellosPanel();
      render();
    });
    document.querySelector("#confirmExportEditSellos")?.addEventListener("click", () => {
      const usuario = (document.querySelector<HTMLSelectElement>("#exportEditUsuario")?.value || "").trim();
      const obs = (document.querySelector<HTMLTextAreaElement>("#exportEditObs")?.value || "").trim();
      if (!usuario) {
        alert("Seleccione usuario que registra.");
        return;
      }
      if (exportEditSellosContext) {
        const sal = exportSalidaRows.find((r) => r.id === exportEditSellosContext!.rowId);
        if (sal) {
          stockSellosUsadosPorBookingContenedor(sal.booking, sal.contenedor)
            .filter((s) => sealMatchesExportEditSubtipo(s, exportEditSellosSubtipo as ExportEditSellosSubtipo))
            .forEach((s) => {
              appendStockComment(
                s,
                `Edición exportación (${exportEditSellosSubtipo === "ASISTENCIA" ? "Asistencia" : "Interno"}) por ${usuario}.`
              );
              if (obs) appendStockComment(s, obs);
            });
        }
      }
      closeExportEditSellosPanel();
      alert("SELLOS_ACTUALIZADOS");
      render();
    });
    document.querySelectorAll<HTMLElement>("[data-export-edit-backdrop]").forEach((backdrop) => {
      backdrop.addEventListener("click", (e) => {
        if (e.target === backdrop) {
          closeExportEditSellosPanel();
          render();
        }
      });
    });
  }

  if (currentScreen === "exportacionIngreso" || isExportTurnoDialogOpen || isExportManualDialogOpen) {
    document.querySelector("#closeExportTurnoDialog")?.addEventListener("click", () => {
      isExportTurnoDialogOpen = false;
      render();
    });
    document.querySelector("#closeExportManualDialog")?.addEventListener("click", () => {
      isExportManualDialogOpen = false;
      render();
    });
    document.querySelector("#exportNoAplicaSellosTurn")?.addEventListener("change", (e) => {
      exportNoAplicaSellosTurn = (e.target as HTMLInputElement).checked;
      render();
    });
    document.querySelector("#exportNoAplicaSellosManual")?.addEventListener("change", (e) => {
      exportNoAplicaSellosManual = (e.target as HTMLInputElement).checked;
      render();
    });
    document.querySelector("#exportNoAplicaServiciosManual")?.addEventListener("change", (e) => {
      exportNoAplicaServiciosManual = (e.target as HTMLInputElement).checked;
      render();
    });
    document.querySelector("#loadTurnData")?.addEventListener("click", () => {
      const code = (document.querySelector<HTMLInputElement>("#turnoCodeInput")?.value || "").trim();
      exportTurnCode = code;
      const codeNorm = code.trim().toUpperCase();
      const fixedNorm = fixedTurnData.turno.toUpperCase();
      const aliasTex = "TEX-12345667";
      if (codeNorm === fixedNorm || codeNorm === aliasTex) {
        exportTurnLoaded = fixedTurnData;
        if (exportSealRows.length === 0) {
          exportSealRows = [createExportSealRow()];
        }
      } else {
        exportTurnLoaded = null;
        alert("TURNO_NOT_FOUND. Use TEX-1234567 o TEX-12345667");
      }
      render();
    });

    document.querySelector("#addExportSealRow")?.addEventListener("click", () => {
      exportSealRows.push(createExportSealRow());
      render();
    });

    document.querySelectorAll<HTMLButtonElement>("button[data-remove-exp-row]").forEach((btn) => {
      btn.addEventListener("click", () => {
        exportSealRows = exportSealRows.filter((r) => r.id !== btn.dataset.removeExpRow);
        render();
      });
    });

    document.querySelectorAll<HTMLButtonElement>("button[data-regenerate-exp-row]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const rowId = btn.dataset.regenerateExpRow;
        const row = exportSealRows.find((r) => r.id === rowId);
        if (!row || !isExportSealRandomTipo(row.tipoSello)) return;
        const used = row.randomRegenerateCount ?? 0;
        if (used >= 3) return;
        row.randomRegenerateCount = used + 1;
        const ok = assignRandomLibreSeal(row, true);
        if (!ok) {
          row.randomRegenerateCount = used;
          alert("No hay otro sello LIBRE de ese tipo disponible.");
        }
        render();
      });
    });

    document.querySelectorAll<HTMLInputElement | HTMLSelectElement>("[data-exp-row]").forEach((el) => {
      el.addEventListener("change", () => {
        const rowId = el.getAttribute("data-exp-row");
        const field = el.getAttribute("data-field");
        const row = exportSealRows.find((r) => r.id === rowId);
        if (!row || !field) return;
        const value = (el as HTMLInputElement).value.trim();
        if (field === "naviera") {
          row.naviera = value;
          row.tipoSello = "";
          row.sello = "";
          row.caja = "";
          row.randomRegenerateCount = 0;
        } else if (field === "tipoSello") {
          const allowed = getExportAllowedTiposForRow(row);
          if (value && !allowed.includes(value as ExportSealTipo)) {
            row.tipoSello = "";
            row.sello = "";
            row.caja = "";
            alert("El tipo de sello no corresponde a la naviera seleccionada o no tiene stock LIBRE.");
            render();
            return;
          }
          row.tipoSello = value as ExportSealTipo;
          row.randomRegenerateCount = 0;
          if (isExportSealRandomTipo(row.tipoSello)) {
            const ok = assignRandomLibreSeal(row, false);
            if (!ok) alert("No hay sellos LIBRE de ese tipo en stock.");
          } else {
            row.sello = "";
            row.caja = "";
          }
        } else if (field === "sello") {
          if (isExportSealRandomTipo(row.tipoSello)) return;
          row.sello = value;
          const stock = sealStockRows.find(
            (s) =>
              s.codigoSello === value &&
              s.actividad === "LIBRE" &&
              isSealAllowedForExportRowNaviera(s, row.naviera)
          );
          row.caja = stock ? String(stock.caja) : "";
        }
        render();
      });
    });

    document.querySelectorAll<HTMLInputElement>("[data-export-sello-autocomplete]").forEach((inp) => {
      const rowId = inp.getAttribute("data-exp-row");
      if (!rowId) return;
      const ul = document.querySelector<HTMLUListElement>(`ul[data-suggest-for="${rowId}"]`);
      if (!ul) return;

      const renderSuggestions = (): void => {
        const row = exportSealRows.find((r) => r.id === rowId);
        if (!row || isExportSealRandomTipo(row.tipoSello)) {
          ul.hidden = true;
          return;
        }
        const q = inp.value.trim().toLowerCase();
        const opts = getExportAutocompleteOptions(rowId);
        const filtered = !q
          ? opts.slice(0, 50)
          : opts.filter(
              (s) =>
                s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)
            ).slice(0, 50);
        ul.innerHTML = filtered
          .map(
            (s) =>
              `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`
          )
          .join("");
        ul.hidden = filtered.length === 0;
      };

      ul.addEventListener("mousedown", (e) => {
        const li = (e.target as HTMLElement).closest("li[data-code]");
        if (!li || !ul.contains(li)) return;
        e.preventDefault();
        const code = li.getAttribute("data-code") || "";
        const caja = li.getAttribute("data-caja") || "";
        const row = exportSealRows.find((r) => r.id === rowId);
        if (row) {
          row.sello = code;
          row.caja = caja;
        }
        ul.hidden = true;
        render();
      });

      inp.addEventListener("input", renderSuggestions);
      inp.addEventListener("focus", renderSuggestions);
      inp.addEventListener("blur", () => {
        window.setTimeout(() => {
          ul.hidden = true;
        }, 200);
      });
    });

    document.querySelector("#registerExportBtn")?.addEventListener("click", () => {
      if (!exportTurnLoaded) {
        alert("Cargue un turno valido.");
        return;
      }
      const obs = (document.querySelector<HTMLTextAreaElement>("#exportTurnObservaciones")?.value ?? "").trim();
      const prod = (document.querySelector<HTMLInputElement>("#exportTurnProducto")?.value ?? "").trim();
      const comod = (document.querySelector<HTMLInputElement>("#exportTurnComodity")?.value ?? "").trim();
      exportTurnLoaded.observacionesIngreso = obs;
      exportTurnLoaded.producto = prod;
      exportTurnLoaded.comodity = comod;

      const turnoData = exportTurnLoaded;
      let exportRowsCompletas: ExportSealFormRow[] = [];
      if (!exportNoAplicaSellosTurn) {
        exportRowsCompletas = exportSealRows.filter((r) => r.naviera && r.tipoSello && r.sello && r.caja);
        if (exportRowsCompletas.length === 0) {
          alert("Complete naviera, tipo y sello en al menos una fila, o marque No Aplica Sellos.");
          return;
        }
      }

      const now = new Date().toISOString().slice(0, 10);
      const chosenSeals = exportRowsCompletas.map((r) => r.sello);
      if (chosenSeals.length > 0) {
        chosenSeals.forEach((code) => {
          const stock = sealStockRows.find((s) => s.codigoSello === code);
          if (stock) {
            stock.actividad = "USADO";
            stock.booking = turnoData.booking;
            stock.contenedor = turnoData.codigoContenedor || turnoData.turno;
            stock.fechaDespachoContenedor = now;
          }
        });

        const contenedorExport = turnoData.codigoContenedor.trim() || turnoData.turno;

        const nvRow: NavieroReportRow = {
          id: crypto.randomUUID(),
          turno: turnoData.turno,
          fechaHoraTurno: `${now} 08:00`,
          patio: turnoData.deposito,
          contenedor: contenedorExport,
          naviera: turnoData.lineaNaviera,
          codigoRfs: turnoData.turno,
          fechaRegistroDms: now,
          fechaIngreso: now,
          diasEstadia: "0",
          fechaSalida: now,
          booking: turnoData.booking,
          cliente: turnoData.exportador,
          inspector: "N/A",
          operacion: "EXPORTACION",
          nombreChofer: turnoData.nombreChofer,
          placaVehiculo: turnoData.placaVehiculo,
          fechaDespacho: now,
          despachador: "BODEGA",
          buqueNave: turnoData.codigoNave,
          viaje: "N/A",
          ediEnviado: "NO",
          fechaEnvioEdi: "",
          motivoInOut: turnoData.motivo,
          sellos: chosenSeals.join(", "),
          eirReferencial: "N/A",
          fechaIngresoPorteria: now,
          tipoContenedor: turnoData.tipoContenedor,
          ...emptyNavieroSelloColumns(),
          selloNuevo: chosenSeals.join(", "),
          selloDevuelto: "",
          observaciones: ""
        };
        assignExportSealsToNavieroColumns(nvRow, exportRowsCompletas);
        rebuildNavieroSellosList(nvRow);
        navieroReportRows.push(nvRow);
        filteredSealRows = [...sealStockRows];
      }

      const fechaIngreso = new Date().toISOString().slice(0, 19).replace("T", " ");
      const codigoRfsShort = (turnoData.tipoContenedor || "").replace(/\s+/g, "") || turnoData.turno;
      exportIngresoRows.push({
        id: crypto.randomUUID(),
        origen: "TURNO",
        turno: turnoData.turno,
        cliente: turnoData.exportador,
        nombreChofer: turnoData.nombreChofer,
        placaVehiculo: turnoData.placaVehiculo,
        patio: turnoData.deposito,
        empresaTransporte: turnoData.empresaTransporte,
        naviera: turnoData.lineaNaviera,
        booking: turnoData.booking,
        codigoRfs: codigoRfsShort,
        fechaIngreso,
        contenedor: turnoData.codigoContenedor.trim() || turnoData.turno
      });

      exportSealRows = [createExportSealRow()];
      exportTurnCode = "";
      exportTurnLoaded = null;
      isExportTurnoDialogOpen = false;
      alert("EXPORT_REGISTERED");
      render();
    });

    document.querySelector("#addMexpSealRow")?.addEventListener("click", () => {
      captureManualExportDraftFromDom();
      manualExportSealRows.push(createExportSealRow());
      render();
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-remove-mexp-seal-row]").forEach((btn) => {
      btn.addEventListener("click", () => {
        captureManualExportDraftFromDom();
        const id = btn.dataset.removeMexpSealRow;
        manualExportSealRows = manualExportSealRows.filter((r) => r.id !== id);
        if (manualExportSealRows.length === 0) manualExportSealRows = [createExportSealRow()];
        render();
      });
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-mexp-regenerate-row]").forEach((btn) => {
      btn.addEventListener("click", () => {
        captureManualExportDraftFromDom();
        const rowId = btn.dataset.mexpRegenerateRow;
        const row = manualExportSealRows.find((r) => r.id === rowId);
        if (!row || !isExportSealRandomTipo(row.tipoSello)) return;
        const used = row.randomRegenerateCount ?? 0;
        if (used >= 3) return;
        row.randomRegenerateCount = used + 1;
        const ok = assignRandomLibreSeal(row, true, manualExportSealRows);
        if (!ok) {
          row.randomRegenerateCount = used;
          alert("No hay otro sello LIBRE de ese tipo disponible.");
        }
        render();
      });
    });
    document.querySelectorAll<HTMLInputElement | HTMLSelectElement>("[data-mexp-row]").forEach((el) => {
      el.addEventListener("change", () => {
        captureManualExportDraftFromDom();
        const rowId = el.getAttribute("data-mexp-row");
        const field = el.getAttribute("data-mfield");
        const row = manualExportSealRows.find((r) => r.id === rowId);
        if (!row || !field) return;
        const value = (el as HTMLInputElement).value.trim();
        if (field === "naviera") {
          row.naviera = value;
          row.tipoSello = "";
          row.sello = "";
          row.caja = "";
          row.randomRegenerateCount = 0;
        } else if (field === "tipoSello") {
          const allowed = getExportAllowedTiposForRow(row);
          if (value && !allowed.includes(value as ExportSealTipo)) {
            row.tipoSello = "";
            row.sello = "";
            row.caja = "";
            alert("El tipo de sello no corresponde a la naviera seleccionada o no tiene stock LIBRE.");
            render();
            return;
          }
          row.tipoSello = value as ExportSealTipo;
          row.randomRegenerateCount = 0;
          if (isExportSealRandomTipo(row.tipoSello)) {
            const ok = assignRandomLibreSeal(row, false, manualExportSealRows);
            if (!ok) alert("No hay sellos LIBRE de ese tipo en stock.");
          } else {
            row.sello = "";
            row.caja = "";
          }
        } else if (field === "sello") {
          if (isExportSealRandomTipo(row.tipoSello)) return;
          row.sello = value;
          const stock = sealStockRows.find(
            (s) =>
              s.codigoSello === value &&
              s.actividad === "LIBRE" &&
              isSealAllowedForExportRowNaviera(s, row.naviera)
          );
          row.caja = stock ? String(stock.caja) : "";
        }
        render();
      });
    });
    document.querySelectorAll<HTMLInputElement>("[data-mexport-sello-autocomplete]").forEach((inp) => {
      const rowId = inp.getAttribute("data-mexp-row");
      if (!rowId) return;
      const ul = document.querySelector<HTMLUListElement>(`ul[data-mexp-suggest-for="${rowId}"]`);
      if (!ul) return;

      const renderSuggestions = (): void => {
        const row = manualExportSealRows.find((r) => r.id === rowId);
        if (!row || isExportSealRandomTipo(row.tipoSello)) {
          ul.hidden = true;
          return;
        }
        const q = inp.value.trim().toLowerCase();
        const opts = getExportAutocompleteOptions(rowId, manualExportSealRows);
        const filtered = !q
          ? opts.slice(0, 50)
          : opts.filter(
              (s) =>
                s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)
            ).slice(0, 50);
        ul.innerHTML = filtered
          .map(
            (s) =>
              `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`
          )
          .join("");
        ul.hidden = filtered.length === 0;
      };

      ul.addEventListener("mousedown", (e) => {
        const li = (e.target as HTMLElement).closest("li[data-code]");
        if (!li || !ul.contains(li)) return;
        e.preventDefault();
        const code = li.getAttribute("data-code") || "";
        const caja = li.getAttribute("data-caja") || "";
        const row = manualExportSealRows.find((r) => r.id === rowId);
        if (row) {
          row.sello = code;
          row.caja = caja;
        }
        ul.hidden = true;
        render();
      });

      inp.addEventListener("input", renderSuggestions);
      inp.addEventListener("focus", renderSuggestions);
      inp.addEventListener("blur", () => {
        window.setTimeout(() => {
          ul.hidden = true;
        }, 200);
      });
    });

    document.querySelector("#addMexpSvcRow")?.addEventListener("click", () => {
      manualExportServiceRows.push({ id: crypto.randomUUID(), nombreServicio: "" });
      render();
    });
    document.querySelectorAll<HTMLButtonElement>("button[data-remove-mexp-svc-row]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const id = btn.dataset.removeMexpSvcRow;
        manualExportServiceRows = manualExportServiceRows.filter((r) => r.id !== id);
        render();
      });
    });
    document.querySelectorAll<HTMLInputElement>("[data-mexp-svc-row]").forEach((inp) => {
      inp.addEventListener("change", () => {
        const id = inp.getAttribute("data-mexp-svc-row");
        const field = inp.getAttribute("data-mfield");
        const row = manualExportServiceRows.find((r) => r.id === id);
        if (!row || field !== "nombre") return;
        row.nombreServicio = inp.value.trim();
        render();
      });
    });

    document.querySelector("#exportManualDialog")?.addEventListener("input", () => {
      captureManualExportDraftFromDom();
    });
    document.querySelector("#exportManualDialog")?.addEventListener("change", (e) => {
      const t = (e.target as HTMLElement).id || "";
      if (t.startsWith("mexp")) captureManualExportDraftFromDom();
    });

    document.querySelector("#registerManualExportBtn")?.addEventListener("click", () => {
      captureManualExportDraftFromDom();
      const deposito = manualExportDraft.deposito.trim();
      const naviera = manualExportDraft.naviera.trim();
      const exportador = manualExportDraft.exportador.trim();
      const empresaTransporte = manualExportDraft.empresaTransporte.trim();
      const placa = manualExportDraft.placa.trim();
      const cedula = manualExportDraft.cedula.trim();
      const nombreChofer = manualExportDraft.nombreChofer.trim();
      const booking = manualExportDraft.booking.trim();
      const tipoCont = manualExportDraft.tipoCont.trim();
      const itinerario = manualExportDraft.itinerario.trim();
      const codigoNave = manualExportDraft.codigoNave.trim();
      const motivo = manualExportDraft.motivo.trim();
      const contenedor = manualExportDraft.contenedor.trim();

      if (!naviera || !exportador || !empresaTransporte || !placa || !cedula || !nombreChofer || !booking) {
        alert("Complete naviera, exportador, empresa de transporte, placa, cedula, nombre del chofer y booking.");
        return;
      }
      if (!tipoCont || !itinerario || !codigoNave || !motivo || !contenedor) {
        alert("Complete tipo de contenedor, itinerario, codigo de la nave, motivo y numero de contenedor.");
        return;
      }

      let manualSealOk: ExportSealFormRow[] = [];
      if (!exportNoAplicaSellosManual) {
        manualSealOk = manualExportSealRows.filter((r) => r.naviera && r.tipoSello && r.sello && r.caja);
        if (manualSealOk.length === 0) {
          alert("Complete sellos en al menos una fila o marque No Aplica Sellos.");
          return;
        }
      }

      if (!exportNoAplicaServiciosManual) {
        const svcs = manualExportServiceRows.filter((r) => r.nombreServicio.trim());
        if (svcs.length === 0) {
          alert("Agregue al menos un servicio o marque No Aplica Servicios.");
          return;
        }
      }

      const now = new Date().toISOString().slice(0, 10);
      const chosenSeals = manualSealOk.map((r) => r.sello);
      if (chosenSeals.length > 0) {
        chosenSeals.forEach((code) => {
          const stock = sealStockRows.find((s) => s.codigoSello === code);
          if (stock) {
            stock.actividad = "USADO";
            stock.booking = booking;
            stock.contenedor = contenedor;
            stock.fechaDespachoContenedor = now;
          }
        });
        const nvRow: NavieroReportRow = {
          id: crypto.randomUUID(),
          turno: "MANUAL",
          fechaHoraTurno: `${now} 08:00`,
          patio: deposito,
          contenedor,
          naviera,
          codigoRfs: contenedor,
          fechaRegistroDms: now,
          fechaIngreso: now,
          diasEstadia: "0",
          fechaSalida: now,
          booking,
          cliente: exportador,
          inspector: "N/A",
          operacion: "EXPORTACION",
          nombreChofer,
          placaVehiculo: placa,
          fechaDespacho: now,
          despachador: "BODEGA",
          buqueNave: codigoNave,
          viaje: itinerario,
          ediEnviado: "NO",
          fechaEnvioEdi: "",
          motivoInOut: motivo,
          sellos: chosenSeals.join(", "),
          eirReferencial: "N/A",
          fechaIngresoPorteria: now,
          tipoContenedor: tipoCont,
          ...emptyNavieroSelloColumns(),
          selloNuevo: chosenSeals.join(", "),
          selloDevuelto: "",
          observaciones: ""
        };
        assignExportSealsToNavieroColumns(nvRow, manualSealOk);
        rebuildNavieroSellosList(nvRow);
        navieroReportRows.push(nvRow);
        filteredSealRows = [...sealStockRows];
      }

      const fechaIngreso = new Date().toISOString().slice(0, 19).replace("T", " ");
      const codigoRfsShort = tipoCont.replace(/\s+/g, "") || contenedor;
      exportIngresoRows.push({
        id: crypto.randomUUID(),
        origen: "MANUAL",
        turno: "MANUAL",
        cliente: exportador,
        nombreChofer,
        placaVehiculo: placa,
        patio: deposito,
        empresaTransporte,
        naviera,
        booking,
        codigoRfs: codigoRfsShort,
        fechaIngreso,
        contenedor
      });

      manualExportSealRows = [createExportSealRow()];
      manualExportServiceRows = [];
      manualExportDraft = emptyManualExportDraft();
      isExportManualDialogOpen = false;
      alert("EXPORT_MANUAL_REGISTERED");
      render();
    });

    return;
  }

  if (currentScreen === "reporte") {
    rfsWireShowEntries("stockShowEntries", "tablaReporteStock");

    document.querySelector<HTMLInputElement>("#searchStock")?.addEventListener("input", (ev) => {
      const term = ((ev.target as HTMLInputElement).value || "").trim().toLowerCase();
      const table = document.querySelector<HTMLTableElement>("#tablaReporteStock");
      if (!table) return;
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (!term) {
          delete row.dataset.rfsBuscadorHidden;
          return;
        }
        const text = (row.textContent || "").toLowerCase();
        if (text.includes(term)) delete row.dataset.rfsBuscadorHidden;
        else row.dataset.rfsBuscadorHidden = "1";
      });
      rfsRefreshShowEntries("tablaReporteStock", "stockShowEntries");
    });

    document.querySelector("#copyStockClipboard")?.addEventListener("click", async () => {
      const table = document.querySelector<HTMLTableElement>("#tablaReporteStock");
      if (!table) return;
      const lines: string[] = [];
      lines.push(
        Array.from(table.querySelectorAll("thead th"))
          .map((th) => (th.textContent || "").trim())
          .join("\t")
      );
      table.querySelectorAll<HTMLTableRowElement>("tbody > tr").forEach((row) => {
        if (row.style.display === "none") return;
        lines.push(
          Array.from(row.cells)
            .map((td) => (td.textContent || "").trim())
            .join("\t")
        );
      });
      try {
        await navigator.clipboard.writeText(lines.join("\n"));
        alert("Tabla copiada al portapapeles.");
      } catch {
        alert("No se pudo copiar al portapapeles.");
      }
    });

    if (isManualDialogOpen) {
      document.querySelector<HTMLDialogElement>("#manualRegisterDialog")?.showModal();
    }
    if (isDevolucionDialogOpen) {
      document.querySelector<HTMLDialogElement>("#devolucionRechazoDialog")?.showModal();
      bindDevolucionDialogEvents();
      bindDevolucionTableEvents();
    }
    if (isRepInternaDialogOpen) {
      document.querySelector<HTMLDialogElement>("#repInternaDialog")?.showModal();
      bindRepInternaDialogEvents();
    }

    const closeDevolucionWizard = (): void => {
      devolucionDialogAbort?.abort();
      devolucionDialogAbort = null;
      isDevolucionDialogOpen = false;
      devolucionTipoMov = "";
      devolucionNuevoRandomRegens = 0;
      resetDevSellosRegistradosNuevos();
      document.querySelector<HTMLDialogElement>("#devolucionRechazoDialog")?.close();
      document.querySelector<HTMLDialogElement>("#devolucionImpactConfirmDialog")?.close();
    };

    document.querySelector("#openDevolucionRechazo")?.addEventListener("click", () => {
      isDevolucionDialogOpen = true;
      devolucionTipoMov = "";
      devolucionNuevoRandomRegens = 0;
      resetDevSellosRegistradosNuevos();
      render();
    });

    document.querySelector("#openRepInterna")?.addEventListener("click", () => {
      resetRepInternaFormState();
      isRepInternaDialogOpen = true;
      render();
    });

    document.querySelector("#devPickRechazo")?.addEventListener("click", () => {
      resetDevSellosRegistradosNuevos();
      devolucionTipoMov = "RECHAZO";
      render();
    });
    document.querySelector("#devPickDevolucion")?.addEventListener("click", () => {
      resetDevSellosRegistradosNuevos();
      devolucionTipoMov = "DEVOLUCION";
      render();
    });
    document.querySelector("#closeDevolucionDialog")?.addEventListener("click", () => {
      closeDevolucionWizard();
      render();
    });
    document.querySelector("#cancelDevolucionForm")?.addEventListener("click", () => {
      closeDevolucionWizard();
      render();
    });

    document.querySelector("#devRegenerarNuevo")?.addEventListener("click", () => {
      const tipo = (document.querySelector<HTMLSelectElement>("#devTipoSello")?.value || "").trim();
      const oldCode = (document.querySelector<HTMLInputElement>("#devSelloUsado")?.value || "").trim();
      const oldSealRow = sealStockRows.find((s) => s.codigoSello === oldCode);
      if (!isDevolucionRandomTipo(tipo)) return;
      if (devolucionNuevoRandomRegens >= 3) return;
      devolucionNuevoRandomRegens += 1;
      const currentNew = (document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo")?.value || "").trim();
      const exclude = new Set([oldCode, currentNew].filter(Boolean));
      let pick = pickRandomLibreByTipoMatchNaviera(tipo, exclude, oldSealRow?.naviera || "");
      if (!pick) pick = pickRandomLibreByTipoMatchNaviera(tipo, new Set(oldCode ? [oldCode] : []), oldSealRow?.naviera || "");
      const inputReadonly = document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo");
      const cajaH = document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden");
      const btnRegen = document.querySelector<HTMLButtonElement>("#devRegenerarNuevo");
      if (!pick) {
        devolucionNuevoRandomRegens -= 1;
        alert("No hay otro sello LIBRE de ese tipo.");
        return;
      }
      if (inputReadonly) inputReadonly.value = pick.codigoSello;
      if (cajaH) cajaH.value = String(pick.caja);
      if (btnRegen) btnRegen.disabled = devolucionNuevoRandomRegens >= 3;
    });

    document.querySelector("#confirmDevolucionRechazoLEGACY_DISABLED")?.addEventListener("click", async () => {
      const tipoMov = (document.querySelector<HTMLInputElement>("#devTipoMovHidden")?.value || "") as DevolucionTipoMov;
      const contenedor = (document.querySelector<HTMLSelectElement>("#devContenedor")?.value || "").trim();
      const naviera = (document.querySelector<HTMLInputElement>("#devNaviera")?.value || "").trim();
      const codigoUsado = (document.querySelector<HTMLInputElement>("#devSelloUsado")?.value || "").trim();

      if (!tipoMov || !["RECHAZO", "DEVOLUCION", "REP_INTERNA"].includes(tipoMov)) {
        alert("Seleccione el tipo de movimiento.");
        return;
      }

      if (tipoMov === "REP_INTERNA") {
        const estado = (document.querySelector<HTMLInputElement>("#devRepIntEstado")?.value || "").trim() as
          | "CERRADO"
          | "ABIERTO"
          | "";
        const motivo = (document.querySelector<HTMLSelectElement>("#devMotivoRepInterna")?.value || "").trim();
        const usuario = (document.querySelector<HTMLSelectElement>("#devUsuarioRepInterna")?.value || "").trim();
        const obs = (document.querySelector<HTMLTextAreaElement>("#devObsRepInterna")?.value || "").trim();
        const fileRep = document.querySelector<HTMLInputElement>("#devFotoRepInterna")?.files?.[0];
        if (!estado || !contenedor || !motivo || !usuario || !codigoUsado) {
          alert("Complete estado (cerrado/abierto), contenedor, sello, motivo y usuario.");
          return;
        }
        const oldSeal = sealStockRows.find((s) => s.codigoSello === codigoUsado);
        if (!oldSeal || oldSeal.actividad !== "USADO") {
          alert("El sello debe existir en stock en actividad USADO.");
          return;
        }
        let repDataUrl: string | undefined;
        if (fileRep) {
          try {
            repDataUrl = await readFileAsDataUrl(fileRep);
          } catch {
            alert("No se pudo leer la evidencia.");
            return;
          }
        }
        const nvM = navieroUltimoPorContenedor(contenedor);
        const today = new Date().toISOString().slice(0, 10);
        appendStockComment(oldSeal, `Rep. interna (${estado}): ${motivo}`);
        if (obs) appendStockComment(oldSeal, obs);
        oldSeal.actividad = "LIBRE";
        oldSeal.danado = "NO";
        oldSeal.inhabilitado = false;
        oldSeal.observacionInhabilitacion = "";
        oldSeal.usuarioInhabilitacion = "";
        if (obs) oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${obs}` : obs;
        devolucionReportRows.push({
          id: crypto.randomUUID(),
          fechaRegistro: today,
          tipoMovimiento: "REP_INTERNA",
          escenario: "OTRO",
          contenedor,
          naviera: naviera || oldSeal.naviera,
          deposito: nvM?.patio ?? oldSeal.patio,
          booking: nvM?.booking ?? oldSeal.booking,
          turno: nvM?.turno ?? "-",
          tipoContenedor: nvM?.tipoContenedor ?? "",
          fechaIngreso: nvM?.fechaIngreso ?? today,
          fechaSalida: nvM?.fechaSalida ?? "",
          fechaInspeccion: today,
          tipoSello: oldSeal.tipoSello,
          selloDevuelto: codigoUsado,
          selloNuevo: "-",
          cajaSelloDevuelto: String(oldSeal.caja),
          cajaSelloNuevo: "",
          usuarioIngreso: usuario,
          motivo,
          inspector: `Rep. interna — ${estado}`,
          comentario: obs,
          regresaSelloFisico: true,
          estatusSelloFisico: "OPERATIVO",
          estadoSinEntregaFisica: "",
          reposicion: false,
          selloDanado: false,
          evidenciaDevuelto: fileRep?.name ?? "",
          evidenciaEnviado: "",
          evidenciaDevueltoDataUrl: repDataUrl,
          regresaSelloTxt: "SI",
          missingTxt: "NO APLICA",
          repInternaEstado: estado,
          sellosPorTipo: oldSeal.tipoSello ? { [oldSeal.tipoSello.toUpperCase()]: codigoUsado } : {},
          repInternaSubtipo: "INTERNO"
        });
        filteredSealRows = [...sealStockRows];
        closeDevolucionWizard();
        alert("REP_INTERNA_REGISTRADA");
        render();
        return;
      }

      if (tipoMov === "RECHAZO") {
        const motivo = (document.querySelector<HTMLSelectElement>("#devMotivoRechazo")?.value || "").trim();
        const usuario = (document.querySelector<HTMLSelectElement>("#devUsuarioRechazo")?.value || "").trim();
        const reqRep = (document.querySelector<HTMLInputElement>("#devRechazoReposicion")?.value || "NO") === "SI";
        const bookingPick = (document.querySelector<HTMLSelectElement>("#devRechazoBooking")?.value || "").trim();
        const nuevoCod = (document.querySelector<HTMLInputElement>("#devRechazoSelloNuevoCodigoHidden")?.value || "").trim();
        const fileNuevo = document.querySelector<HTMLInputElement>("#devFotoRechazoNuevo")?.files?.[0];
        if (!contenedor || !codigoUsado || !motivo || !usuario) {
          alert("Complete contenedor, sello, motivo y usuario.");
          return;
        }
        const oldSeal = sealStockRows.find((s) => s.codigoSello === codigoUsado && s.actividad === "USADO");
        if (!oldSeal) {
          alert("Sello USADO no encontrado en stock.");
          return;
        }
        let evidenciaNuevo: string | undefined;
        let fotoEnv = "";
        let nuevoCaja = "";
        let newSeal: SealStockRow | undefined;
        if (reqRep) {
          if (!bookingPick || !nuevoCod) {
            alert("Seleccione booking y verifique el sello nuevo automático.");
            return;
          }
          if (!fileNuevo) {
            alert("Adjunte evidencia del sello nuevo.");
            return;
          }
          newSeal = sealStockRows.find((s) => s.codigoSello === nuevoCod && s.actividad === "LIBRE");
          if (!newSeal) {
            alert("El sello nuevo debe existir en stock LIBRE.");
            return;
          }
          try {
            evidenciaNuevo = await readFileAsDataUrl(fileNuevo);
          } catch {
            alert("Error leyendo imagen del sello nuevo.");
            return;
          }
          nuevoCaja = String(newSeal.caja);
          fotoEnv = fileNuevo.name;
        }
        const nvM = navieroUltimoPorContenedor(contenedor);
        const today = new Date().toISOString().slice(0, 10);
        appendStockComment(oldSeal, `Rechazo: ${motivo}`);
        oldSeal.actividad = "ROTO";
        oldSeal.danado = "SI";
        oldSeal.observacionInhabilitacion = `Rechazo: ${motivo}`;
        oldSeal.usuarioInhabilitacion = usuario;
        if (newSeal) {
          newSeal.actividad = "USADO";
          newSeal.booking = bookingPick;
          newSeal.contenedor = contenedor;
          newSeal.fechaDespachoContenedor = today;
          appendStockComment(newSeal, `Reposición por rechazo: ${motivo}`);
        }
        const rolRech =
          (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoRech")?.value || "").trim() ||
          (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoDev")?.value || "").trim();
        const nombreRech =
          (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoRech")?.value || "").trim() ||
          (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoDev")?.value || "").trim();
        devolucionReportRows.push({
          id: crypto.randomUUID(),
          fechaRegistro: today,
          tipoMovimiento: "RECHAZO",
          escenario: "OTRO",
          contenedor,
          naviera: naviera || oldSeal.naviera,
          deposito: nvM?.patio ?? oldSeal.patio,
          booking: nvM?.booking ?? oldSeal.booking,
          turno: nvM?.turno ?? "-",
          tipoContenedor: nvM?.tipoContenedor ?? "",
          fechaIngreso: nvM?.fechaIngreso ?? today,
          fechaSalida: nvM?.fechaSalida ?? "",
          fechaInspeccion: today,
          tipoSello: oldSeal.tipoSello,
          selloDevuelto: codigoUsado,
          selloNuevo: nuevoCod || "-",
          cajaSelloDevuelto: String(oldSeal.caja),
          cajaSelloNuevo: nuevoCaja,
          usuarioIngreso: usuario,
          motivo,
          inspector: "Rechazo",
          comentario: "",
          regresaSelloFisico: false,
          estatusSelloFisico: "",
          estadoSinEntregaFisica: "MISSING",
          reposicion: reqRep,
          selloDanado: true,
          evidenciaDevuelto: "",
          evidenciaEnviado: fotoEnv,
          evidenciaEnviadoDataUrl: evidenciaNuevo,
          regresaSelloTxt: "NO",
          missingTxt: "SI",
          requiereReposicionRechazo: reqRep,
          sellosPorTipo: (() => {
            const m: Record<string, string> = {};
            if (oldSeal.tipoSello) m[oldSeal.tipoSello.toUpperCase()] = codigoUsado;
            if (nuevoCod && (newSeal?.tipoSello || oldSeal.tipoSello)) {
              m[(newSeal?.tipoSello || oldSeal.tipoSello).toUpperCase()] = nuevoCod;
            }
            return m;
          })(),
          rolReporteDanado: (rolRech as DevolucionRechazoReportRow["rolReporteDanado"]) || "",
          nombreReporteDanado: nombreRech
        });
        filteredSealRows = [...sealStockRows];
        closeDevolucionWizard();
        alert("RECHAZO_REGISTRADO");
        render();
        return;
      }

      const regresaFisico = (document.querySelector<HTMLInputElement>("#devRegresaFisico")?.value || "NO") === "SI";
      const estatusFisico = (document.querySelector<HTMLSelectElement>("#devEstatus")?.value || "").trim() as
        | DevolucionEstatusFisico
        | "";
      const estadoSinEntrega: DevolucionEstadoSinEntrega = regresaFisico
        ? ""
        : ((document.querySelector<HTMLInputElement>("#devEstadoSinEntrega")?.value || "MISSING").trim() as DevolucionEstadoSinEntrega);
      const reposicion = (document.querySelector<HTMLInputElement>("#devReposicion")?.value || "NO") === "SI";
      const tipoSello = (document.querySelector<HTMLSelectElement>("#devTipoSello")?.value || "").trim();
      const motivo = (document.querySelector<HTMLSelectElement>("#devMotivoDevolucion")?.value || "").trim();
      const usuario = (document.querySelector<HTMLSelectElement>("#devUsuarioDevolucion")?.value || "").trim();
      const observaciones = (document.querySelector<HTMLTextAreaElement>("#devObservacionesDevolucion")?.value || "").trim();
      const inspSi = (document.querySelector<HTMLInputElement>("#devInspectorInternoSi")?.value || "NO") === "SI";
      const inspNombre = (document.querySelector<HTMLSelectElement>("#devInspectorInternoNombre")?.value || "").trim();
      const inspManual = (document.querySelector<HTMLTextAreaElement>("#devInspectorNombreManual")?.value || "").trim();
      const inspector =
        inspSi && inspNombre
          ? `Inspector interno: ${inspNombre}`
          : !inspSi && inspManual
            ? `Inspector: ${inspManual}`
            : "";
      const fileDev = document.querySelector<HTMLInputElement>("#devFotoDevuelto")?.files?.[0];
      const fileEnv = document.querySelector<HTMLInputElement>("#devFotoEnviado")?.files?.[0];
      let fotoDev = fileDev?.name ?? "";
      let fotoEnv = fileEnv?.name ?? "";

      if (!codigoUsado || !motivo || !usuario) {
        alert("Complete sello, motivo y usuario que registra.");
        return;
      }
      if (inspSi && !inspNombre) {
        alert("Seleccione el inspector interno del catálogo.");
        return;
      }
      if (!inspSi && !inspManual) {
        alert("Indique el nombre del inspector en el campo de texto, o marque SI y elija del catálogo.");
        return;
      }
      if (!contenedor) {
        alert("Seleccione contenedor.");
        return;
      }
      if (!navieroReportRows.some((r) => r.contenedor === contenedor)) {
        alert("El contenedor no figura en el reporte naviero.");
        return;
      }

      const oldSeal = sealStockRows.find((s) => s.codigoSello === codigoUsado);
      if (!oldSeal || oldSeal.actividad !== "USADO") {
        alert("El codigo seleccionado no corresponde a un sello USADO en stock.");
        return;
      }
      if (reposicion && regresaFisico && !tipoSello) {
        alert("Seleccione el tipo de sello del nuevo sello.");
        return;
      }
      if (reposicion && regresaFisico && !sameSealTipo(oldSeal.tipoSello, tipoSello)) {
        alert("El tipo de sello elegido no coincide con el sello USADO seleccionado.");
        return;
      }

      if (regresaFisico) {
        if (!estatusFisico || (estatusFisico !== "OPERATIVO" && estatusFisico !== "DAÑADO")) {
          alert("Seleccione el estatus del sello devuelto (Operativo o Dañado).");
          return;
        }
      }

      const turnIdSel = (document.querySelector<HTMLSelectElement>("#devTurnoExport")?.value || "").trim();
      if (regresaFisico) {
        if (!fileDev) {
          alert("Adjunte la foto de evidencia del sello devuelto.");
          return;
        }
        if (reposicion && exportIngresoRows.length > 0 && !turnIdSel) {
          alert("Seleccione el turno de ingreso de exportación.");
          return;
        }
      }

      const danadoEfectivo = regresaFisico ? estatusFisico === "DAÑADO" : true;

      let nuevoCodigo = "";
      let nuevoCaja = "";
      let newSeal: SealStockRow | undefined;
      if (reposicion && regresaFisico) {
        if (isDevolucionRandomTipo(tipoSello)) {
          nuevoCodigo = (document.querySelector<HTMLInputElement>("#devSelloNuevoCodigo")?.value || "").trim();
          nuevoCaja = (document.querySelector<HTMLInputElement>("#devSelloNuevoCajaHidden")?.value || "").trim();
        } else {
          nuevoCodigo = (document.querySelector<HTMLInputElement>("#devSelloNuevoManual")?.value || "").trim();
          const neu = sealStockRows.find((s) => s.codigoSello === nuevoCodigo && s.actividad === "LIBRE");
          nuevoCaja = neu ? String(neu.caja) : "";
        }
        if (!nuevoCodigo) {
          alert("Defina el sello nuevo (manual o aleatorio segun tipo).");
          return;
        }
        newSeal = sealStockRows.find((s) => s.codigoSello === nuevoCodigo && s.actividad === "LIBRE");
        if (!newSeal) {
          alert("El sello nuevo debe existir en stock en actividad LIBRE.");
          return;
        }
        if (!fileEnv) {
          alert("Adjunte la foto evidencia del sello enviado/nuevo cuando es reposicion.");
          return;
        }
      }

      if (!regresaFisico && !fileDev) {
        fotoDev = "sello_no_devuelto";
      }

      let evidenciaDevueltoDataUrl: string | undefined;
      let evidenciaEnviadoDataUrl: string | undefined;
      try {
        if (fileDev) evidenciaDevueltoDataUrl = await readFileAsDataUrl(fileDev);
        if (fileEnv) evidenciaEnviadoDataUrl = await readFileAsDataUrl(fileEnv);
      } catch {
        alert("No se pudieron leer las imagenes de evidencia.");
        return;
      }

      const today = new Date().toISOString().slice(0, 10);
      const comentarioFull = observaciones;
      const logLine = `${tipoMov} ${motivo}. ${inspector}.`;

      appendStockComment(oldSeal, logLine);
      if (comentarioFull) appendStockComment(oldSeal, comentarioFull);
      if (!regresaFisico && estadoSinEntrega) {
        appendStockComment(
          oldSeal,
          estadoSinEntrega === "MISSING" ? "Estado sin entrega: MISSING" : "Estado sin entrega: Cobro al cliente"
        );
      }

      if (!regresaFisico) {
        oldSeal.actividad = "ROTO";
        oldSeal.danado = "SI";
        oldSeal.inhabilitado = true;
        oldSeal.observacionInhabilitacion = `Devolución (no regresa): ${motivo}`;
        oldSeal.usuarioInhabilitacion = usuario;
        if (comentarioFull) oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${comentarioFull}` : comentarioFull;
      } else if (reposicion) {
        oldSeal.actividad = "REPOSICION";
        oldSeal.danado = estatusFisico === "DAÑADO" ? "SI" : "NO";
        if (estatusFisico === "DAÑADO") {
          oldSeal.inhabilitado = true;
          oldSeal.observacionInhabilitacion = "Devuelto pero Roto";
          oldSeal.usuarioInhabilitacion = usuario;
        } else {
          oldSeal.inhabilitado = false;
          oldSeal.observacionInhabilitacion = "";
          oldSeal.usuarioInhabilitacion = "";
        }
      } else if (estatusFisico === "DAÑADO") {
        oldSeal.actividad = "ROTO";
        oldSeal.danado = "SI";
        oldSeal.inhabilitado = true;
        oldSeal.observacionInhabilitacion = `Devolución: ${motivo}`;
        oldSeal.usuarioInhabilitacion = usuario;
        oldSeal.contenedor = "";
        oldSeal.booking = "";
        oldSeal.fechaDespachoContenedor = "";
        if (comentarioFull) oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${comentarioFull}` : comentarioFull;
      } else {
        oldSeal.actividad = "LIBRE";
        oldSeal.danado = "NO";
        oldSeal.inhabilitado = false;
        oldSeal.observacionInhabilitacion = "";
        oldSeal.usuarioInhabilitacion = "";
        oldSeal.contenedor = "";
        oldSeal.booking = "";
        oldSeal.fechaDespachoContenedor = "";
        appendStockComment(oldSeal, "Devolución operativo → LIBRE");
        if (comentarioFull) appendStockComment(oldSeal, comentarioFull);
      }

      const ingFromTurn = turnIdSel ? exportIngresoRows.find((r) => r.id === turnIdSel) : undefined;
      const nvFromTurn =
        ingFromTurn &&
        navieroReportRows
          .filter((r) => r.booking === ingFromTurn.booking && r.contenedor === ingFromTurn.contenedor)
          .slice(-1)[0];
      const nvMatch = nvFromTurn ?? (contenedor ? navieroUltimoPorContenedor(contenedor) : undefined);
      const bookingNuevo = nvMatch?.booking ?? oldSeal.booking ?? "";
      const contenedorNuevo = (nvMatch?.contenedor || contenedor || oldSeal.contenedor || "").trim();
      const depositoRep = nvMatch?.patio ?? oldSeal.depositoDestino ?? oldSeal.patio ?? "";
      const tipoContRep = nvMatch?.tipoContenedor ?? "";

      if (newSeal) {
        newSeal.actividad = "USADO";
        newSeal.contenedor = contenedorNuevo;
        newSeal.booking = bookingNuevo;
        newSeal.fechaDespachoContenedor = today;
        appendStockComment(newSeal, `Reasignacion por ${tipoMov}: ${motivo}`);
        if (comentarioFull) appendStockComment(newSeal, comentarioFull);
        if (regresaFisico && reposicion) appendStockComment(newSeal, "Reposicion: SI");
      }

      const rolDev =
        (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoDev")?.value || "").trim() ||
        (document.querySelector<HTMLSelectElement>("#devRolReporteDanadoRech")?.value || "").trim();
      const nombreDev =
        (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoDev")?.value || "").trim() ||
        (document.querySelector<HTMLInputElement>("#devNombreReporteDanadoRech")?.value || "").trim();

      devolucionReportRows.push({
        id: crypto.randomUUID(),
        fechaRegistro: today,
        tipoMovimiento: tipoMov,
        escenario: "OTRO",
        contenedor: contenedorNuevo,
        naviera: naviera || oldSeal.naviera,
        deposito: depositoRep,
        booking: bookingNuevo,
        turno: nvMatch?.turno ?? "",
        tipoContenedor: tipoContRep,
        fechaIngreso: nvMatch?.fechaIngreso ?? today,
        fechaSalida: nvMatch?.fechaSalida ?? "",
        fechaInspeccion: today,
        tipoSello: tipoSello || oldSeal.tipoSello,
        selloDevuelto: codigoUsado,
        selloNuevo: nuevoCodigo || "-",
        cajaSelloDevuelto: regresaFisico ? String(oldSeal.caja) : "",
        cajaSelloNuevo: nuevoCaja,
        usuarioIngreso: usuario,
        motivo,
        inspector,
        comentario: comentarioFull,
        regresaSelloFisico: regresaFisico,
        estatusSelloFisico: regresaFisico ? estatusFisico : "",
        estadoSinEntregaFisica: regresaFisico ? "" : estadoSinEntrega,
        reposicion: regresaFisico ? reposicion : false,
        selloDanado: danadoEfectivo,
        evidenciaDevuelto: fotoDev,
        evidenciaEnviado: fotoEnv,
        evidenciaDevueltoDataUrl: evidenciaDevueltoDataUrl,
        evidenciaEnviadoDataUrl: evidenciaEnviadoDataUrl,
        regresaSelloTxt: regresaFisico ? "SI" : "NO",
        missingTxt: regresaFisico ? "NO APLICA" : "SI",
        turnoReposicion: reposicion && ingFromTurn ? ingFromTurn.turno : "",
        inspectorInternoSi: inspSi,
        inspectorInternoNombre: inspNombre,
        sellosPorTipo: (() => {
          const m: Record<string, string> = {};
          const tOld = (tipoSello || oldSeal.tipoSello || "").toUpperCase();
          if (tOld && codigoUsado) m[tOld] = codigoUsado;
          if (nuevoCodigo && tOld) m[tOld] = nuevoCodigo;
          return m;
        })(),
        rolReporteDanado: (rolDev as DevolucionRechazoReportRow["rolReporteDanado"]) || "",
        nombreReporteDanado: nombreDev
      });

      if (nvMatch) {
        nvMatch.selloDevuelto = nvMatch.selloDevuelto ? `${nvMatch.selloDevuelto}; ${codigoUsado}` : codigoUsado;
        nvMatch.selloNuevo = nuevoCodigo || nvMatch.selloNuevo;
        if (nuevoCodigo && tipoSello) swapNavieroSealInRow(nvMatch, tipoSello, codigoUsado, nuevoCodigo);
        const obs = `${tipoMov}: ${motivo}`;
        nvMatch.observaciones = nvMatch.observaciones ? `${nvMatch.observaciones} | ${obs}` : obs;
      }

      filteredSealRows = [...sealStockRows];
      closeDevolucionWizard();
      alert("DEVOLUCION_RECHAZO_REGISTRADO");
      render();
    });

    document.querySelector("#confirmDevolucionRechazo")?.addEventListener("click", () => {
      if (!validateDevolucionBeforeSave()) return;
      document.querySelector<HTMLDialogElement>("#devolucionImpactConfirmDialog")?.showModal();
    });
    document.querySelector("#devolucionImpactConfirmNo")?.addEventListener("click", () => {
      document.querySelector<HTMLDialogElement>("#devolucionImpactConfirmDialog")?.close();
    });
    document.querySelector("#devolucionImpactConfirmYes")?.addEventListener("click", () => {
      document.querySelector<HTMLDialogElement>("#devolucionImpactConfirmDialog")?.close();
      performDevolucionSave();
    });

    document.querySelector("#cancelRepInternaForm")?.addEventListener("click", () => {
      closeRepInternaDialog();
      render();
    });
    document.querySelector("#confirmRepInterna")?.addEventListener("click", () => {
      performRepInternaSave();
    });

    document.querySelector("#openManualRegister")?.addEventListener("click", () => {
      isManualDialogOpen = true;
      document.querySelector<HTMLDialogElement>("#manualRegisterDialog")?.showModal();
    });

    document.querySelector("#closeManualRegister")?.addEventListener("click", () => {
      isManualDialogOpen = false;
      document.querySelector<HTMLDialogElement>("#manualRegisterDialog")?.close();
    });

    const applyManualFilter = (): void => {
      const codigoFiltro = (document.querySelector<HTMLInputElement>("#manualFiltroCodigo")?.value || "")
        .trim()
        .toLowerCase();
      const navieraFiltro = (document.querySelector<HTMLSelectElement>("#manualFiltroNaviera")?.value || "").trim();
      const tipoFiltro = (document.querySelector<HTMLSelectElement>("#manualFiltroTipoSello")?.value || "").trim();
      const matches = sealStockRows.filter((s) => {
        const okCod = codigoFiltro ? s.codigoSello.toLowerCase().includes(codigoFiltro) : true;
        const okNav = navieraFiltro ? s.naviera === navieraFiltro : true;
        const okTipo = tipoFiltro ? s.tipoSello === tipoFiltro : true;
        return okCod && okNav && okTipo;
      });
      if (matches.length === 1) {
        const m = matches[0];
        const setSel = (id: string, val: string): void => {
          const sel = document.querySelector<HTMLSelectElement>(`#${id}`);
          if (sel && Array.from(sel.options).some((o) => o.value === val)) sel.value = val;
        };
        setSel("manualNaviera", m.naviera);
        setSel("manualPatio", m.patio);
        setSel("manualTipoSello", m.tipoSello);
        const cod = document.querySelector<HTMLInputElement>("#manualCodigo");
        if (cod) cod.value = m.codigoSello;
        const caja = document.querySelector<HTMLInputElement>("#manualCaja");
        if (caja) caja.value = String(m.caja);
      }
    };
    document.querySelector("#manualFiltroCodigo")?.addEventListener("input", applyManualFilter);
    document.querySelector("#manualFiltroNaviera")?.addEventListener("change", applyManualFilter);
    document.querySelector("#manualFiltroTipoSello")?.addEventListener("change", applyManualFilter);

    document.querySelector("#saveManualRegister")?.addEventListener("click", () => {
      const naviera = (document.querySelector<HTMLSelectElement>("#manualNaviera")?.value || "").trim();
      const patio = (document.querySelector<HTMLSelectElement>("#manualPatio")?.value || "").trim();
      const tipoSello = (document.querySelector<HTMLSelectElement>("#manualTipoSello")?.value || "").trim();
      const codigo = (document.querySelector<HTMLInputElement>("#manualCodigo")?.value || "").trim();
      const caja = Number((document.querySelector<HTMLInputElement>("#manualCaja")?.value || "0").trim());
      if (!naviera || !patio || !tipoSello || !codigo || !caja) {
        alert("MANUAL_REQUIRED_FIELDS");
        return;
      }
      sealStockRows.push({
        id: crypto.randomUUID(),
        naviera,
        tipoSello,
        codigoSello: codigo,
        caja,
        actividad: "LIBRE",
        fechaDespachoCaja: new Date().toISOString().slice(0, 10),
        usuarioDespachoCaja: "BODEGA",
        solicitadoPor: "",
        despachadoA: "",
        depositoDestino: patio,
        contenedor: "",
        booking: "",
        fechaDespachoContenedor: "",
        danado: "NO",
        inhabilitado: false,
        observacionInhabilitacion: "",
        usuarioInhabilitacion: "",
        patio,
        comentarios: "",
        sourceCodigoLote: ""
      });
      filteredSealRows = [...sealStockRows];
      reportPage = Math.max(1, Math.ceil(filteredSealRows.length / reportPageSize));
      isManualDialogOpen = false;
      document.querySelector<HTMLDialogElement>("#manualRegisterDialog")?.close();
      render();
    });

    document.querySelector("#applyReportFilter")?.addEventListener("click", () => {
      const desde = (document.querySelector<HTMLInputElement>("#rfDesde")?.value || "").trim();
      const hasta = (document.querySelector<HTMLInputElement>("#rfHasta")?.value || "").trim();
      const naviera = (document.querySelector<HTMLSelectElement>("#rfNaviera")?.value || "").trim().toLowerCase();
      const tipoSello = (document.querySelector<HTMLSelectElement>("#rfTipoSello")?.value || "").trim().toLowerCase();
      const patio = (document.querySelector<HTMLSelectElement>("#rfPatio")?.value || "").trim().toLowerCase();
      const codigo = (document.querySelector<HTMLInputElement>("#rfCodigo")?.value || "").trim().toLowerCase();
      const codigoLote = (document.querySelector<HTMLInputElement>("#rfCodigoLote")?.value || "").trim().toLowerCase();
      const estatus = (document.querySelector<HTMLSelectElement>("#rfEstatus")?.value || "").trim() as SealEstatus | "";

      filteredSealRows = sealStockRows.filter((row) => {
        const fecha = (row.fechaDespachoCaja || "").slice(0, 10);
        const desdeOk = desde && fecha ? fecha >= desde : true;
        const hastaOk = hasta && fecha ? fecha <= hasta : true;
        const navieraOk = naviera ? row.naviera.toLowerCase().includes(naviera) : true;
        const tipoOk = tipoSello ? row.tipoSello.toLowerCase().includes(tipoSello) : true;
        const patioOk = patio ? row.patio.toLowerCase().includes(patio) : true;
        const codigoOk = codigo ? row.codigoSello.toLowerCase().includes(codigo) : true;
        const codigoLoteOk = codigoLote ? (row.sourceCodigoLote || "").toLowerCase().includes(codigoLote) : true;
        const estatusOk = estatus ? deriveSealEstatus(row) === estatus : true;
        return desdeOk && hastaOk && navieraOk && tipoOk && patioOk && codigoOk && codigoLoteOk && estatusOk;
      });
      reportPage = 1;
      render();
    });

    document.querySelectorAll<HTMLSelectElement>("select[data-estatus]").forEach((sel) => {
      sel.addEventListener("change", () => {
        const row = sealStockRows.find((r) => r.id === sel.dataset.estatus);
        if (!row) return;
        const newEstatus = sel.value as SealEstatus;
        if (newEstatus === "INHABILITADO") {
          const obs = prompt("Observación / motivo de inhabilitación (obligatorio):");
          if (!obs || !obs.trim()) {
            alert("La observación es obligatoria para inhabilitar.");
            sel.value = deriveSealEstatus(row);
            return;
          }
          const user = prompt("Usuario que inhabilita:") || "";
          row.estatus = "INHABILITADO";
          row.actividad = "ROTO";
          row.danado = "SI";
          row.inhabilitado = true;
          row.observacionInhabilitacion = obs.trim();
          row.usuarioInhabilitacion = user.trim();
          appendStockComment(row, `Inhabilitado manualmente: ${obs.trim()}`);
        } else if (newEstatus === "HABILITADO") {
          row.estatus = "HABILITADO";
          row.actividad = "LIBRE";
          row.danado = "NO";
          row.inhabilitado = false;
          row.observacionInhabilitacion = "";
          row.usuarioInhabilitacion = "";
          row.usadoOrigen = "";
        } else if (newEstatus === "ASISTENCIA") {
          row.estatus = "ASISTENCIA";
          row.actividad = "USADO";
          row.usadoOrigen = "DP";
        } else if (newEstatus === "REPOSICION_SELLO") {
          row.estatus = "REPOSICION_SELLO";
          row.actividad = "USADO";
          row.usadoOrigen = "CL";
        } else if (newEstatus === "EXPORTACION") {
          row.estatus = "EXPORTACION";
          row.actividad = "USADO";
          row.usadoOrigen = "EXP";
        }
        filteredSealRows = [...sealStockRows];
        render();
      });
    });

    document.querySelectorAll<HTMLSelectElement>("select[data-actividad-ui]").forEach((sel) => {
      sel.addEventListener("change", () => {
        const row = sealStockRows.find((r) => r.id === sel.dataset.actividadUi);
        if (!row) return;
        const newUI = sel.value as SealActividadUI;
        if (newUI === "DANADO") {
          const obs = prompt("Observación / motivo (obligatorio para Dañado):");
          if (!obs || !obs.trim()) {
            alert("La observación es obligatoria para marcar Dañado.");
            sel.value = deriveSealActividadUI(row);
            return;
          }
          const user = prompt("Usuario que registra:") || "";
          applySealActividadUI(row, "DANADO");
          row.observacionInhabilitacion = obs.trim();
          row.usuarioInhabilitacion = user.trim();
          appendStockComment(row, `Marcado Dañado: ${obs.trim()}`);
        } else {
          applySealActividadUI(row, newUI);
          if (newUI === "LIBRE") {
            row.observacionInhabilitacion = "";
            row.usuarioInhabilitacion = "";
          }
        }
        filteredSealRows = [...sealStockRows];
        render();
      });
    });

    document.querySelector("#prevReportPage")?.addEventListener("click", () => {
      if (reportPage > 1) {
        reportPage -= 1;
        render();
      }
    });

    document.querySelectorAll<HTMLButtonElement>("button[data-report-page]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const target = Number(btn.dataset.reportPage);
        if (!Number.isNaN(target)) {
          reportPage = target;
          render();
        }
      });
    });

    document.querySelector("#nextReportPage")?.addEventListener("click", () => {
      const totalPages = Math.max(1, Math.ceil(filteredSealRows.length / reportPageSize));
      if (reportPage < totalPages) {
        reportPage += 1;
        render();
      }
    });
    return;
  }

  if (isWarehouseDialogOpen) {
    document.querySelector<HTMLDialogElement>("#warehouseDialog")?.showModal();
  }

  document.querySelector("#downloadTemplate")?.addEventListener("click", () => {
    downloadTemplateExcel();
  });

  document.querySelector("#applyFilter")?.addEventListener("click", () => {
    cargaFilterState = {
      desde: (document.querySelector<HTMLInputElement>("#fDesde")?.value || "").trim(),
      hasta: (document.querySelector<HTMLInputElement>("#fHasta")?.value || "").trim(),
      naviera: (document.querySelector<HTMLSelectElement>("#fNaviera")?.value || "").trim(),
      tipoPatio: (document.querySelector<HTMLSelectElement>("#fTipoPatio")?.value || "").trim(),
      tipoSello: (document.querySelector<HTMLSelectElement>("#fTipoSello")?.value || "").trim(),
      estado: (document.querySelector<HTMLSelectElement>("#fEstado")?.value || "").trim() as LotState | "",
      codigoLote: (document.querySelector<HTMLInputElement>("#fCodigoLote")?.value || "").trim()
    };
    applyCargaFilters();
    cargaPage = 1;
    render();
  });

  document.querySelector("#prevCargaPage")?.addEventListener("click", () => {
    if (cargaPage > 1) {
      cargaPage -= 1;
      render();
    }
  });

  document.querySelector("#nextCargaPage")?.addEventListener("click", () => {
    const totalPages = Math.max(1, Math.ceil(filteredLots.length / cargaPageSize));
    if (cargaPage < totalPages) {
      cargaPage += 1;
      render();
    }
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-carga-page]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const target = Number(btn.dataset.cargaPage);
      if (!Number.isNaN(target)) {
        cargaPage = target;
        render();
      }
    });
  });

  document.querySelector("#selectAllLots")?.addEventListener("change", (ev) => {
    const checked = (ev.target as HTMLInputElement).checked;
    if (checked) {
      filteredLots.forEach((r) => selectedLotIds.add(r.id));
    } else {
      filteredLots.forEach((r) => selectedLotIds.delete(r.id));
    }
    render();
  });

  document.querySelectorAll<HTMLInputElement>("input[name='selectedLot']").forEach((check) => {
    check.addEventListener("change", () => {
      if (check.checked) {
        selectedLotIds.add(check.value);
      } else {
        selectedLotIds.delete(check.value);
      }
      render();
    });
  });

  const dialog = document.querySelector<HTMLDialogElement>("#importDialog");
  document.querySelector("#openImport")?.addEventListener("click", () => {
    const input = document.querySelector<HTMLInputElement>("#excelUpload");
    input?.click();
  });

  document.querySelector<HTMLInputElement>("#excelUpload")?.addEventListener("change", async (ev) => {
    const file = (ev.target as HTMLInputElement).files?.[0];
    if (!file) return;
    try {
      previewRows = await readExcelFile(file);
      previewSourceFileName = file.name;
      render();
      document.querySelector<HTMLDialogElement>("#importDialog")?.showModal();
    } catch (error) {
      const message = error instanceof Error ? error.message : "IMPORT_ERROR";
      alert(message);
    } finally {
      (ev.target as HTMLInputElement).value = "";
    }
  });
  document.querySelector("#closeImport")?.addEventListener("click", () => dialog?.close());

  document.querySelectorAll<HTMLInputElement>("input[data-pi]").forEach((input) => {
    input.addEventListener("change", () => {
      const i = Number(input.dataset.pi);
      const field = input.dataset.field as "secuenciaInicial" | "secuenciaFinal" | "textoPosterior";
      previewRows[i][field] = input.value;
    });
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-remove-preview]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idx = Number(btn.dataset.removePreview);
      previewRows.splice(idx, 1);
      render();
      document.querySelector<HTMLDialogElement>("#importDialog")?.showModal();
    });
  });

  document.querySelector("#confirmImport")?.addEventListener("click", () => {
    const invalid = previewRows.some(
      (r) => !r.naviera || !r.patio || !r.tipoSello || !r.lote || !r.secuenciaInicial || !r.secuenciaFinal || !isSerieRangeValid(r.secuenciaInicial, r.secuenciaFinal)
    );
    if (invalid) {
      alert("INVALID_SEQUENCE_RANGE: valide Serie Desde/Hasta y campos obligatorios.");
      return;
    }
    previewRows.forEach((r) => lots.push({ ...r, id: crypto.randomUUID() }));
    applyCargaFilters();
    cargaPage = 1;
    previewRows = [];
    previewSourceFileName = "";
    dialog?.close();
    alert("IMPORT_SUCCESS: lotes cargados al reporte.");
    render();
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-edit]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const row = lots.find((r) => r.id === btn.dataset.edit);
      if (!row) return;
      if (row.estado === "DESPACHADO") return;
      editingLotId = row.id;
      render();
      document.querySelector<HTMLDialogElement>("#editDialog")?.showModal();
    });
  });

  document.querySelector("#cancelEdit")?.addEventListener("click", () => {
    editingLotId = null;
    document.querySelector<HTMLDialogElement>("#editDialog")?.close();
    render();
  });

  document.querySelector("#saveEdit")?.addEventListener("click", () => {
    if (!editingLotId) return;
    const row = lots.find((r) => r.id === editingLotId);
    if (!row) return;
    const lote = (document.querySelector<HTMLInputElement>("#editLote")?.value || "").trim();
    const nextIni = (document.querySelector<HTMLInputElement>("#editSecuenciaInicial")?.value || "").trim();
    const nextFin = (document.querySelector<HTMLInputElement>("#editSecuenciaFinal")?.value || "").trim();

    if (!lote) {
      alert("LOTE_REQUIRED");
      return;
    }
    if (!nextIni || !nextFin || !isSerieRangeValid(nextIni, nextFin)) {
      alert("INVALID_SEQUENCE_RANGE");
      return;
    }
    row.lote = lote;
    row.secuenciaInicial = nextIni;
    row.secuenciaFinal = nextFin;
    row.codigoLote = buildCodigoLote(row.secuenciaInicial, row.secuenciaFinal, row.textoPosterior);
    editingLotId = null;
    applyCargaFilters();
    clampCargaPage();
    document.querySelector<HTMLDialogElement>("#editDialog")?.close();
    render();
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-delete]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const row = lots.find((r) => r.id === btn.dataset.delete);
      if (!row) return;
      if (row.estado === "DESPACHADO") {
        const toRemove = sealStockRows.filter((s) => s.sourceCodigoLote === row.codigoLote);
        if (
          toRemove.length > 0 &&
          !confirm(
            `Eliminar lote DESPACHADO y ${toRemove.length} registro(s) de sellos asociados en el reporte de stock?`
          )
        ) {
          return;
        }
        for (let i = sealStockRows.length - 1; i >= 0; i -= 1) {
          if (sealStockRows[i].sourceCodigoLote === row.codigoLote) {
            sealStockRows.splice(i, 1);
          }
        }
        filteredSealRows = filteredSealRows.filter((s) => s.sourceCodigoLote !== row.codigoLote);
      }
      const idx = lots.findIndex((r) => r.id === row.id);
      lots.splice(idx, 1);
      applyCargaFilters();
      clampCargaPage();
      render();
    });
  });

  document.querySelector("#changeWarehouse")?.addEventListener("click", () => {
    if (selectedLotIds.size === 0) {
      alert("Seleccione al menos una fila para cambio de bodega.");
      return;
    }
    isWarehouseDialogOpen = true;
    render();
    document.querySelector<HTMLDialogElement>("#warehouseDialog")?.showModal();
  });

  document.querySelector("#closeWarehouse")?.addEventListener("click", () => {
    isWarehouseDialogOpen = false;
    document.querySelector<HTMLDialogElement>("#warehouseDialog")?.close();
    render();
  });

  document.querySelector("#confirmWarehouse")?.addEventListener("click", () => {
    const selectedRows = lots.filter((r) => selectedLotIds.has(r.id));
    const destino = (document.querySelector<HTMLSelectElement>("#warehousePatioDestino")?.value || "").trim();
    const enviadoPor = (document.querySelector<HTMLSelectElement>("#warehouseEnviadoPor")?.value || "").trim();
    const solicitadoPor = (document.querySelector<HTMLSelectElement>("#warehouseSolicitadoPor")?.value || "").trim();
    if (!destino || selectedRows.some((row) => normalizePatioKey(row.patio) === normalizePatioKey(destino))) {
      alert("INVALID_TRANSFER");
      return;
    }
    if (!enviadoPor || !solicitadoPor) {
      alert("Seleccione 'Enviado por' y 'Solicitado por'.");
      return;
    }
    selectedRows.forEach((row) => {
      row.patio = destino;
      row.bodega = destino;
    });
    applyCargaFilters();
    clampCargaPage();
    isWarehouseDialogOpen = false;
    alert(`TRANSFER_SUCCESS — Enviado por: ${enviadoPor} | Solicitado por: ${solicitadoPor}`);
    render();
  });

  document.querySelector("#dispatchLot")?.addEventListener("click", () => {
    const selectedRows = lots.filter((r) => selectedLotIds.has(r.id) && r.estado === "DISPONIBLE");
    if (selectedRows.length > 0) {
      dispatchRows = selectedRows.map((lot) => createDispatchRowFromLot(lot));
    } else if (dispatchRows.length === 0) {
      dispatchRows = [createDispatchRow()];
    }
    isDispatchDialogOpen = true;
    render();
  });

  document.querySelector("#closeDispatch")?.addEventListener("click", () => {
    isDispatchDialogOpen = false;
    document.querySelector<HTMLDialogElement>("#dispatchDialog")?.close();
    render();
  });

  document.querySelector("#addDispatchRow")?.addEventListener("click", () => {
    dispatchRows.push(createDispatchRow());
    isDispatchDialogOpen = true;
    render();
  });

  document.querySelectorAll<HTMLButtonElement>("button[data-remove-dispatch]").forEach((btn) => {
    btn.addEventListener("click", () => {
      const idx = Number(btn.dataset.removeDispatch);
      dispatchRows.splice(idx, 1);
      isDispatchDialogOpen = true;
      render();
    });
  });

  document.querySelectorAll<HTMLSelectElement>("select[data-dispatch-index]").forEach((select) => {
    select.addEventListener("change", () => {
      const idx = Number(select.dataset.dispatchIndex);
      const field = select.dataset.field as keyof DispatchFormRow;
      const row = dispatchRows[idx];
      (row[field] as string) = select.value;

      if (field === "tipoSello") {
        row.caja = "";
        row.codigoLote = "";
        syncDispatchRowWithLot(row);
      }
      if (field === "caja") {
        row.codigoLote = "";
        syncDispatchRowWithLot(row);
      }
      if (field === "codigoLote") {
        syncDispatchRowWithLot(row);
      }
      isDispatchDialogOpen = true;
      render();
    });
  });

  document.querySelector("#confirmDispatch")?.addEventListener("click", () => {
    if (
      dispatchRows.some(
        (r) =>
          !r.tipoSello ||
          !r.caja ||
          !r.codigoLote ||
          !r.despachadoA ||
          !r.solicitadoPor ||
          !r.naviera ||
          !r.depositoDestino ||
          !r.secuenciaInicial ||
          !r.secuenciaFinal
      )
    ) {
      return;
    }
    dispatchRows.forEach((row) => {
      const lot = lots.find((l) => l.codigoLote === row.codigoLote && l.estado === "DISPONIBLE");
      if (lot) {
        lot.estado = "DESPACHADO";
        lot.despachoPersona = row.despachadoA;
        lot.despachoSolicitadoPor = row.solicitadoPor;
        lot.despachoGaritaDeposito = row.depositoDestino;
        const series = expandSerieRange(lot.secuenciaInicial, lot.secuenciaFinal);
        for (const seq of series) {
          sealStockRows.push({
            id: crypto.randomUUID(),
            naviera: lot.naviera,
            tipoSello: lot.tipoSello,
            codigoSello: buildSealCode(seq, lot.textoPosterior),
            caja: lot.caja,
            actividad: "LIBRE",
            fechaDespachoCaja: new Date().toISOString().slice(0, 10),
            usuarioDespachoCaja: "BODEGA",
            solicitadoPor: row.solicitadoPor,
            despachadoA: row.despachadoA,
            depositoDestino: lot.patio,
            contenedor: "",
            booking: "",
            fechaDespachoContenedor: "",
            danado: "NO",
            inhabilitado: false,
            observacionInhabilitacion: "",
            usuarioInhabilitacion: "",
            patio: lot.patio,
            comentarios: "",
            sourceCodigoLote: lot.codigoLote
          });
        }
      }
    });
    applyCargaFilters();
    clampCargaPage();
    filteredSealRows = [...sealStockRows];
    selectedLotIds.clear();
    dispatchRows = [];
    isDispatchDialogOpen = false;
    document.querySelector<HTMLDialogElement>("#dispatchDialog")?.close();
    alert("DISPATCH_SUCCESS: codigos de sellos generados automaticamente y disponibles en reporte.");
    render();
  });
}

render();
