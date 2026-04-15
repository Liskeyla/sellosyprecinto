import "./styles.css";
import * as XLSX from "xlsx";
const app = document.querySelector("#app");
if (!app) {
    throw new Error("APP_ROOT_NOT_FOUND");
}
const root = app;
const menuOptionsFlat = [
    "Carga de Caja de Lotes de Sellos",
    "Reporte de Stock Sellos y Precintos",
    "Catalogos para sellos",
    "Registrar Rechazo o Devolucion de Sellos/Precinto",
    "Registrar Sello/Precinto individual",
    "Reporte de rechazo o devolucion de Sellos/Precinto",
    "Reporte de sellos Navieros"
];
const lots = [];
let cargaFilterState = {
    desde: "",
    hasta: "",
    naviera: "",
    tipoPatio: "",
    tipoSello: "",
    estado: ""
};
let filteredLots = [];
let selectedLotIds = new Set();
let previewRows = [];
let previewSourceFileName = "";
let editingLotId = null;
let currentScreen = "carga";
let isMenuCollapsed = false;
const sealStockRows = [];
let filteredSealRows = [];
let reportPage = 1;
const reportPageSize = 20;
let cargaPage = 1;
const cargaPageSize = 20;
function clampCargaPage() {
    const totalPages = Math.max(1, Math.ceil(filteredLots.length / cargaPageSize));
    if (cargaPage > totalPages)
        cargaPage = totalPages;
    if (cargaPage < 1)
        cargaPage = 1;
}
/** Paginacion compacta: 1–4, …, ultima; si la pagina actual esta en el medio, se muestra entre … . */
function buildCompactPageButtonsHtml(totalPages, currentPage, dataAttr) {
    const pageBtn = (p) => `<button type="button" class="btn small ${p === currentPage ? "secondary" : ""}" ${dataAttr}="${p}">${p}</button>`;
    const ell = '<span class="pagination-ellipsis" aria-hidden="true">…</span>';
    if (totalPages <= 5) {
        return Array.from({ length: totalPages }, (_, i) => pageBtn(i + 1)).join("");
    }
    const head = () => {
        const h = [];
        for (let p = 1; p <= 4; p += 1)
            h.push(pageBtn(p));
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
];
const sealTypes = Array.from(new Set(["KIT DE SEGURIDAD", "VENTOLERA", "CABLE", "PLASTICO", ...navieroSelloTipoOpciones]));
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
const catalogItems = [];
const catalogInspectorInternoSeed = ["JUAN", "PEREZ", "MACIAS", "ROBERTO SILVA"];
function seedCatalogIfEmpty() {
    if (catalogItems.length > 0)
        return;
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
];
function normalizeSealTipo(t) {
    return t.replace(/\s+/g, " ").trim().toUpperCase();
}
function sameSealTipo(a, b) {
    return normalizeSealTipo(a) === normalizeSealTipo(b);
}
function navieroColumnKeyForTipo(tipoSello) {
    const t = normalizeSealTipo(tipoSello);
    const map = {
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
function emptyNavieroSelloColumns() {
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
function assignSealCodeToNavieroColumn(nv, tipoSello, codigo, cajaNum) {
    const key = navieroColumnKeyForTipo(tipoSello);
    if (key && codigo)
        nv[key] = codigo;
    if (cajaNum != null && !Number.isNaN(cajaNum)) {
        const s = String(cajaNum);
        nv.numCajaSellos = nv.numCajaSellos ? `${nv.numCajaSellos}, ${s}` : s;
    }
}
function appendNavieroCaja(nv, cajaNum) {
    if (cajaNum == null || Number.isNaN(cajaNum))
        return;
    const s = String(cajaNum);
    nv.numCajaSellos = nv.numCajaSellos ? `${nv.numCajaSellos}, ${s}` : s;
}
/** Varias filas VENTOLERA en exportacion -> columnas Ventolera, Ventolera 1, 2, 3. */
function assignExportSealsToNavieroColumns(nv, rows) {
    let ventIdx = 0;
    const ventKeys = [
        "selloVentolera",
        "selloVentolera1",
        "selloVentolera2",
        "selloVentolera3"
    ];
    rows.forEach((er) => {
        if (!er.sello)
            return;
        const st = sealStockRows.find((s) => s.codigoSello === er.sello);
        const rawTipo = st?.tipoSello || er.tipoSello;
        if (normalizeSealTipo(er.tipoSello) === "VENTOLERA") {
            const k = ventKeys[Math.min(ventIdx, ventKeys.length - 1)];
            nv[k] = er.sello;
            ventIdx += 1;
            appendNavieroCaja(nv, st?.caja);
        }
        else {
            assignSealCodeToNavieroColumn(nv, rawTipo, er.sello, st?.caja);
        }
    });
}
function rebuildNavieroSellosList(nv) {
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
function swapNavieroSealInRow(nv, tipoSello, oldCode, newCode) {
    const key = navieroColumnKeyForTipo(tipoSello);
    if (key && nv[key] === oldCode) {
        nv[key] = newCode;
    }
    else {
        for (const k of NAVIERO_SELLO_COLUMN_KEYS) {
            if (nv[k] === oldCode) {
                nv[k] = newCode;
                break;
            }
        }
    }
    const parts = (nv.sellos || "")
        .split(",")
        .map((p) => p.trim())
        .filter(Boolean);
    const idx = parts.indexOf(oldCode);
    if (idx >= 0)
        parts[idx] = newCode;
    else if (!parts.includes(newCode))
        parts.push(newCode);
    nv.sellos = parts.join(", ");
}
let devolucionDialogAbort = null;
function normalizeNavieraDevolucion(nav) {
    return nav.trim().toUpperCase();
}
/** ONE -> Kit seguridad asignado; SEABOARD -> Cable asignado (reporte naviero). */
function devolucionSelloTipoObligatorioNaviera(naviera) {
    const n = normalizeNavieraDevolucion(naviera);
    if (n === "ONE")
        return "KIT DE SEGURIDAD";
    if (n === "SEABOARD")
        return "CABLE";
    return null;
}
function codigoSelloAsignadoNaviero(nvRow, tipo) {
    const raw = tipo === "KIT DE SEGURIDAD" ? nvRow.selloKitSeguridad : nvRow.selloCable;
    return (raw || "").trim();
}
/** Codigo USADO unico derivado del contenedor y del reporte naviero (export / sellos asignados). */
function resolveDevolucionSelloUsadoCode(mov, contenedor, rechazoVieneContenedor) {
    if (!contenedor || (mov === "RECHAZO" && !rechazoVieneContenedor))
        return "";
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
            if (exact)
                return asignado;
        }
        list = list.filter((s) => sameSealTipo(s.tipoSello, ruleTipo));
    }
    list.sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
    return list[0]?.codigoSello || "";
}
function applyDevolucionTipoSelloNavieraLock() {
    const navInp = document.querySelector("#devNaviera");
    const tipoSel = document.querySelector("#devTipoSello");
    if (!tipoSel)
        return;
    const reposicion = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
    if (!reposicion) {
        tipoSel.disabled = false;
        return;
    }
    const rule = devolucionSelloTipoObligatorioNaviera(navInp?.value || "");
    if (rule) {
        tipoSel.value = rule;
        tipoSel.disabled = true;
    }
    else {
        tipoSel.disabled = false;
    }
}
function applyToggleButtonsState(selector, activeValue, attrName) {
    document.querySelectorAll(selector).forEach((b) => {
        const on = (b.getAttribute(attrName) || "") === activeValue;
        b.classList.toggle("secondary", on);
    });
}
function applyDevolucionReposicionUi() {
    const reposicion = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
    const dep = document.querySelector("#devWrapReposicionDependiente");
    const fotoEnvWrap = document.querySelector("#devFotoEnviadoWrap");
    const wrapTurn = document.querySelector("#devWrapTurnoExport");
    const lblEnv = document.querySelector("#devLabelFotoEnviadoText");
    const showReposicionBloques = reposicion;
    if (dep)
        dep.hidden = !showReposicionBloques;
    if (fotoEnvWrap)
        fotoEnvWrap.hidden = !showReposicionBloques;
    if (wrapTurn) {
        wrapTurn.hidden = !showReposicionBloques;
        const selTurn = document.querySelector("#devTurnoExport");
        if (wrapTurn.hidden) {
            if (selTurn)
                selTurn.value = "";
        }
        else {
            refreshDevTurnoExportSelect();
        }
    }
    if (lblEnv) {
        lblEnv.textContent = reposicion
            ? "Foto evidencia del sello nuevo (obligatoria si hay reposicion)"
            : "Foto evidencia sello enviado / nuevo";
    }
    if (!reposicion) {
        const tipo = document.querySelector("#devTipoSello");
        const nuevoM = document.querySelector("#devSelloNuevoManual");
        const nuevoR = document.querySelector("#devSelloNuevoCodigo");
        const cajaH = document.querySelector("#devSelloNuevoCajaHidden");
        if (tipo) {
            tipo.value = "";
            tipo.disabled = false;
        }
        if (nuevoM)
            nuevoM.value = "";
        if (nuevoR)
            nuevoR.value = "";
        if (cajaH)
            cajaH.value = "";
    }
    else {
        applyDevolucionTipoSelloNavieraLock();
    }
}
function applyDevolucionRegresaUi() {
    const reg = document.querySelector("#devRegresaFisico");
    const wrapEstatus = document.querySelector("#devWrapEstatusFisico");
    const wrapRepTog = document.querySelector("#devWrapReposicionToggle");
    const wrapMissing = document.querySelector("#devWrapMissingSolo");
    const hidEstadoSinEntrega = document.querySelector("#devEstadoSinEntrega");
    const msg = document.querySelector("#devMsgNoDevuelto");
    const lblSpan = document.querySelector("#devLabelFotoDevueltoText");
    if (!reg)
        return;
    if (reg.value === "NO") {
        wrapEstatus?.setAttribute("hidden", "");
        wrapRepTog?.setAttribute("hidden", "");
        wrapMissing?.removeAttribute("hidden");
        if (hidEstadoSinEntrega)
            hidEstadoSinEntrega.value = "MISSING";
        msg?.removeAttribute("hidden");
        if (lblSpan)
            lblSpan.textContent = "Foto evidencia (opcional; si no adjunta, se guarda sello no devuelto)";
        const rep = document.querySelector("#devReposicion");
        if (rep)
            rep.value = "NO";
        applyToggleButtonsState('button[data-dev-reposicion]', "NO", "data-dev-reposicion");
        applyDevolucionReposicionUi();
    }
    else {
        wrapEstatus?.removeAttribute("hidden");
        wrapRepTog?.removeAttribute("hidden");
        wrapMissing?.setAttribute("hidden", "");
        if (hidEstadoSinEntrega)
            hidEstadoSinEntrega.value = "";
        applyDevolucionReposicionUi();
        msg?.setAttribute("hidden", "");
        if (lblSpan)
            lblSpan.textContent = "Foto evidencia del sello devuelto (obligatoria si regresa el sello)";
        tryApplyDevolucionTurnoAutoFill();
    }
    applyDevolucionInspectorInternoUi();
}
function applyDevolucionInspectorInternoUi() {
    const si = (document.querySelector("#devInspectorInternoSi")?.value || "NO") === "SI";
    document.querySelector("#devWrapInspectorInternoNombre")?.toggleAttribute("hidden", !si);
    document.querySelector("#devWrapInspectorNombreManual")?.toggleAttribute("hidden", si);
}
function applyDevolucionRechazoReposUi() {
    const rep = (document.querySelector("#devRechazoReposicion")?.value || "NO") === "SI";
    document.querySelector("#devRechazoReposDependiente")?.toggleAttribute("hidden", !rep);
}
function applyDevolucionLayoutFromDom() {
    const mov = (document.querySelector("#devTipoMovHidden")?.value || "");
    const fieldset = document.querySelector("#devFormFieldset");
    const bloqueCont = document.querySelector("#devBloqueContenedorNaviero");
    const secD = document.querySelector("#devSecDevolucion");
    const secR = document.querySelector("#devSecRechazo");
    const secRep = document.querySelector("#devSecRepInterna");
    const repEstBlock = document.querySelector("#devRepIntEstadoBlock");
    if (fieldset)
        fieldset.disabled = !mov;
    if (!mov) {
        bloqueCont?.setAttribute("hidden", "");
        secD?.setAttribute("hidden", "");
        secR?.setAttribute("hidden", "");
        secRep?.setAttribute("hidden", "");
        repEstBlock?.setAttribute("hidden", "");
        return;
    }
    bloqueCont?.removeAttribute("hidden");
    repEstBlock?.toggleAttribute("hidden", mov !== "REP_INTERNA");
    secD?.toggleAttribute("hidden", mov !== "DEVOLUCION");
    secR?.toggleAttribute("hidden", mov !== "RECHAZO");
    secRep?.toggleAttribute("hidden", mov !== "REP_INTERNA");
}
function refreshDevolucionNavieroDerivedFields() {
    const selloInp = document.querySelector("#devSelloUsado");
    const tipoSel = document.querySelector("#devTipoSello");
    const clienteInp = document.querySelector("#devCliente");
    const bookingInp = document.querySelector("#devBooking");
    const mov = (document.querySelector("#devTipoMovHidden")?.value || "");
    const contenedor = (document.querySelector("#devContenedor")?.value || "").trim();
    const rechazoViene = mov !== "RECHAZO" || contenedor.length > 0;
    const nvRow = contenedor ? navieroUltimoPorContenedor(contenedor) : undefined;
    if (clienteInp)
        clienteInp.value = nvRow?.cliente || "";
    if (bookingInp)
        bookingInp.value = nvRow?.booking || "";
    if (!selloInp || !tipoSel)
        return;
    applyDevolucionTipoSelloNavieraLock();
    const code = resolveDevolucionSelloUsadoCode(mov, contenedor, rechazoViene);
    selloInp.value = code;
    const tipo = tipoSel.value.trim();
    const reposicion = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
    if (reposicion && code && tipo)
        syncDevolucionNuevoSelloUi(tipo, code);
    applyDevolucionReposicionUi();
    tryApplyDevolucionTurnoAutoFill();
}
function bindDevolucionDialogEvents() {
    devolucionDialogAbort?.abort();
    devolucionDialogAbort = new AbortController();
    const { signal } = devolucionDialogAbort;
    const dlg = document.querySelector("#devolucionRechazoDialog");
    if (!dlg)
        return;
    dlg.addEventListener("change", (e) => {
        const t = e.target;
        if (t.id === "devInspectorInternoNombre")
            applyDevolucionInspectorInternoUi();
        if (t.id === "devTipoSello") {
            if ((document.querySelector("#devReposicion")?.value || "NO") !== "SI")
                return;
            const tipo = t.value;
            const cod = document.querySelector("#devSelloUsado")?.value.trim() || "";
            if (tipo && cod)
                syncDevolucionNuevoSelloUi(tipo, cod);
            paintDevolucionNuevoSelloSuggest();
        }
        if (t.id === "devTurnoExport") {
            tryApplyDevolucionTurnoAutoFill();
        }
        if (t.id === "devContenedor") {
            refreshDevolucionNavieroDerivedFields();
        }
        if (t.id === "devRechazoBooking") {
            const b = t.value.trim();
            const nv = navieroUltimoPorBooking(b);
            const code = primerSelloDesdeNavieroSelloNuevo(nv);
            const disp = document.querySelector("#devRechazoSelloNuevoDisplay");
            const hid = document.querySelector("#devRechazoSelloNuevoCodigoHidden");
            if (disp)
                disp.value = code;
            if (hid)
                hid.value = code;
        }
    }, { signal });
    document.querySelectorAll('button[data-dev-regresa]').forEach((btn) => {
        btn.addEventListener("click", () => {
            const val = (btn.getAttribute("data-dev-regresa") || "NO");
            const hid = document.querySelector("#devRegresaFisico");
            if (hid)
                hid.value = val;
            applyToggleButtonsState('button[data-dev-regresa]', val, "data-dev-regresa");
            applyDevolucionRegresaUi();
        }, { signal });
    });
    document.querySelectorAll('button[data-dev-reposicion]').forEach((btn) => {
        btn.addEventListener("click", () => {
            const val = (btn.getAttribute("data-dev-reposicion") || "NO");
            const hid = document.querySelector("#devReposicion");
            if (hid)
                hid.value = val;
            applyToggleButtonsState('button[data-dev-reposicion]', val, "data-dev-reposicion");
            applyDevolucionReposicionUi();
            const codInp = document.querySelector("#devSelloUsado")?.value.trim() || "";
            const tipoInp = document.querySelector("#devTipoSello")?.value.trim() || "";
            if (val === "SI" && codInp && tipoInp)
                syncDevolucionNuevoSelloUi(tipoInp, codInp);
            paintDevolucionNuevoSelloSuggest();
            tryApplyDevolucionTurnoAutoFill();
        }, { signal });
    });
    document.querySelectorAll("button[data-dev-insp-int]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const val = (btn.getAttribute("data-dev-insp-int") || "NO");
            const hid = document.querySelector("#devInspectorInternoSi");
            if (hid)
                hid.value = val;
            applyToggleButtonsState("button[data-dev-insp-int]", val, "data-dev-insp-int");
            applyDevolucionInspectorInternoUi();
        }, { signal });
    });
    document.querySelectorAll("button[data-dev-rechazo-repos]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const val = (btn.getAttribute("data-dev-rechazo-repos") || "NO");
            const hid = document.querySelector("#devRechazoReposicion");
            if (hid)
                hid.value = val;
            applyToggleButtonsState("button[data-dev-rechazo-repos]", val, "data-dev-rechazo-repos");
            applyDevolucionRechazoReposUi();
        }, { signal });
    });
    document.querySelectorAll("button[data-dev-repint]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const val = (btn.getAttribute("data-dev-repint") || "");
            const hid = document.querySelector("#devRepIntEstado");
            if (hid)
                hid.value = val;
            applyToggleButtonsState("button[data-dev-repint]", val, "data-dev-repint");
        }, { signal });
    });
    const nuevoInp = document.querySelector("#devSelloNuevoManual");
    const nuevoUl = document.querySelector("#devSelloNuevoManualSuggest");
    const paintDevolucionNuevoSelloSuggest = () => {
        if (!nuevoInp || !nuevoUl)
            return;
        const reposicion = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
        if (!reposicion) {
            nuevoUl.hidden = true;
            return;
        }
        const tipo = document.querySelector("#devTipoSello")?.value.trim() || "";
        if (!tipo || !isDevolucionManualTipo(tipo)) {
            nuevoUl.hidden = true;
            return;
        }
        const q = nuevoInp.value.trim().toLowerCase();
        const codUsado = document.querySelector("#devSelloUsado")?.value.trim() || "";
        const oldSt = sealStockRows.find((s) => s.codigoSello === codUsado);
        const opts = getLibreManualSealsForDevolucionTipo(tipo, oldSt?.naviera || "");
        const filtered = !q
            ? opts.slice(0, 60)
            : opts.filter((s) => s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)).slice(0, 60);
        nuevoUl.innerHTML = filtered
            .map((s) => `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`)
            .join("");
        nuevoUl.hidden = filtered.length === 0;
    };
    if (nuevoUl && nuevoInp) {
        nuevoUl.addEventListener("mousedown", (e) => {
            const li = e.target.closest("li[data-code]");
            if (!li || !nuevoUl.contains(li))
                return;
            e.preventDefault();
            nuevoInp.value = li.getAttribute("data-code") || "";
            const ch = document.querySelector("#devSelloNuevoCajaHidden");
            if (ch)
                ch.value = li.getAttribute("data-caja") || "";
            nuevoUl.hidden = true;
        }, { signal });
        nuevoInp.addEventListener("input", paintDevolucionNuevoSelloSuggest, { signal });
        nuevoInp.addEventListener("focus", paintDevolucionNuevoSelloSuggest, { signal });
        nuevoInp.addEventListener("blur", () => {
            window.setTimeout(() => {
                nuevoUl.hidden = true;
            }, 200);
        }, { signal });
    }
    applyDevolucionLayoutFromDom();
    applyToggleButtonsState('button[data-dev-regresa]', "SI", "data-dev-regresa");
    applyToggleButtonsState('button[data-dev-reposicion]', "NO", "data-dev-reposicion");
    applyToggleButtonsState("button[data-dev-insp-int]", "NO", "data-dev-insp-int");
    applyToggleButtonsState("button[data-dev-rechazo-repos]", "NO", "data-dev-rechazo-repos");
    applyToggleButtonsState("button[data-dev-repint]", "CERRADO", "data-dev-repint");
    const repEst = document.querySelector("#devRepIntEstado");
    if (repEst && !repEst.value)
        repEst.value = "CERRADO";
    applyDevolucionRegresaUi();
    applyDevolucionReposicionUi();
    applyDevolucionInspectorInternoUi();
    applyDevolucionRechazoReposUi();
    refreshDevolucionNavieroDerivedFields();
    paintDevolucionNuevoSelloSuggest();
}
function isDevolucionRandomTipo(tipo) {
    const t = normalizeSealTipo(tipo);
    return t === "PLASTICO" || t === "CABLE" || t === "METAL";
}
function isDevolucionManualTipo(tipo) {
    return !isDevolucionRandomTipo(tipo);
}
function getLibreManualSealsForDevolucionTipo(tipo, navieraFilter = "") {
    const navN = normalizeNavieraName(navieraFilter);
    return sealStockRows
        .filter((s) => s.actividad === "LIBRE" &&
        isDevolucionManualTipo(s.tipoSello) &&
        sameSealTipo(s.tipoSello, tipo) &&
        (!navN || normalizeNavieraName(s.naviera) === navN))
        .sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
}
function pickRandomLibreByTipoMatch(tipo, excludeCodes) {
    const candidates = sealStockRows.filter((s) => s.actividad === "LIBRE" && sameSealTipo(s.tipoSello, tipo) && !excludeCodes.has(s.codigoSello));
    if (candidates.length === 0)
        return null;
    return candidates[Math.floor(Math.random() * candidates.length)];
}
function pickRandomLibreByTipoMatchNaviera(tipo, excludeCodes, navieraNorm) {
    const n = normalizeNavieraName(navieraNorm);
    const candidates = sealStockRows.filter((s) => s.actividad === "LIBRE" &&
        sameSealTipo(s.tipoSello, tipo) &&
        !excludeCodes.has(s.codigoSello) &&
        (!n || normalizeNavieraName(s.naviera) === n));
    if (candidates.length === 0)
        return null;
    return candidates[Math.floor(Math.random() * candidates.length)];
}
function sealCodeAppearsInNavieroRow(nv, code) {
    const c = code.trim();
    if (!c)
        return false;
    for (const k of NAVIERO_SELLO_COLUMN_KEYS) {
        if ((nv[k] || "").trim() === c)
            return true;
    }
    return (nv.sellos || "")
        .split(",")
        .map((p) => p.trim())
        .filter(Boolean)
        .includes(c);
}
function navieroReportRowsContainingSealCode(code) {
    if (!code.trim())
        return [];
    return navieroReportRows.filter((nv) => sealCodeAppearsInNavieroRow(nv, code));
}
function navieroUltimoPorContenedor(contenedor) {
    const rows = navieroReportRows.filter((r) => r.contenedor === contenedor);
    return rows.length ? rows[rows.length - 1] : undefined;
}
function navieroUltimoPorBooking(booking) {
    const rows = navieroReportRows.filter((r) => r.booking === booking);
    return rows.length ? rows[rows.length - 1] : undefined;
}
function primerSelloDesdeNavieroSelloNuevo(nv) {
    if (!nv)
        return "";
    const sn = (nv.selloNuevo || "").trim();
    if (!sn)
        return "";
    return sn.split(/[,;]/).map((s) => s.trim()).filter(Boolean)[0] || "";
}
function refreshDevTurnoExportSelect() {
    const selTurno = document.querySelector("#devTurnoExport");
    if (!selTurno)
        return;
    const keep = selTurno.value;
    selTurno.innerHTML = '<option value="">Seleccione turno (ingreso exportación)...</option>';
    exportIngresoRows.forEach((ing) => {
        const o = document.createElement("option");
        o.value = ing.id;
        o.textContent = `${ing.turno} — ${ing.booking} / ${ing.contenedor}`;
        selTurno.appendChild(o);
    });
    if (keep && exportIngresoRows.some((x) => x.id === keep))
        selTurno.value = keep;
}
function tryApplyDevolucionTurnoAutoFill() {
    const regresa = (document.querySelector("#devRegresaFisico")?.value || "NO") === "SI";
    if (!regresa)
        return;
    const repos = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
    if (!repos)
        return;
    const turnIngresoId = document.querySelector("#devTurnoExport")?.value.trim() || "";
    if (!turnIngresoId)
        return;
    const ing = exportIngresoRows.find((r) => r.id === turnIngresoId);
    const nv = ing &&
        navieroReportRows
            .filter((r) => r.contenedor === ing.contenedor && r.booking === ing.booking)
            .slice(-1)[0];
    const codUsado = document.querySelector("#devSelloUsado")?.value.trim() || "";
    const oldSeal = sealStockRows.find((s) => s.codigoSello === codUsado);
    if (!ing || !nv || !oldSeal)
        return;
    applyDevolucionTipoSelloNavieraLock();
    const tipoSel = document.querySelector("#devTipoSello");
    const tipoEfectivo = tipoSel && !tipoSel.disabled && tipoSel.value.trim()
        ? tipoSel.value.trim()
        : oldSeal.tipoSello;
    if (tipoSel && !tipoSel.disabled)
        tipoSel.value = oldSeal.tipoSello;
    applyDevolucionTipoSelloNavieraLock();
    const tipoFinal = (document.querySelector("#devTipoSello")?.value || "").trim() || tipoEfectivo;
    const exclude = new Set([codUsado].filter(Boolean));
    const pick = pickRandomLibreByTipoMatchNaviera(tipoFinal, exclude, oldSeal.naviera);
    devolucionNuevoRandomRegens = 0;
    const inputReadonly = document.querySelector("#devSelloNuevoCodigo");
    const inputManual = document.querySelector("#devSelloNuevoManual");
    const cajaH = document.querySelector("#devSelloNuevoCajaHidden");
    const btnRegen = document.querySelector("#devRegenerarNuevo");
    if (!pick) {
        if (inputManual)
            inputManual.value = "";
        if (inputReadonly)
            inputReadonly.value = "";
        if (cajaH)
            cajaH.value = "";
        return;
    }
    if (isDevolucionRandomTipo(tipoFinal)) {
        if (inputReadonly)
            inputReadonly.value = pick.codigoSello;
        if (inputManual)
            inputManual.value = "";
        if (cajaH)
            cajaH.value = String(pick.caja);
        if (btnRegen)
            btnRegen.disabled = false;
    }
    else {
        if (inputManual)
            inputManual.value = pick.codigoSello;
        if (inputReadonly)
            inputReadonly.value = "";
        if (cajaH)
            cajaH.value = String(pick.caja);
    }
    syncDevolucionNuevoSelloUi(tipoFinal, codUsado);
}
function escapeHtml(s) {
    return s
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;");
}
function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
        const reader = new FileReader();
        reader.onload = () => resolve(String(reader.result));
        reader.onerror = () => reject(new Error("FILE_READ_ERROR"));
        reader.readAsDataURL(file);
    });
}
function downloadCatalogPlantilla(nombreArchivo) {
    exportAoaToExcel([["nombre"], ["Registro de ejemplo"]], nombreArchivo, "Catalogo");
}
async function importCatalogFromExcelFile(file, tipo) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (!ws)
        throw new Error("EMPTY");
    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
    if (rows.length === 0)
        return;
    const firstRow = rows[0];
    const nombreCol = Object.keys(firstRow).find((k) => normalizeHeader(k) === "NOMBRE") || Object.keys(firstRow)[0];
    if (!nombreCol)
        return;
    rows.forEach((row) => {
        const n = String(row[nombreCol] ?? "").trim();
        if (!n || normalizeHeader(n) === "NOMBRE")
            return;
        catalogItems.push({ id: crypto.randomUUID(), tipo, nombre: n });
    });
}
function normalizePatioKey(value) {
    return value.replace(/\s+/g, "").toUpperCase();
}
function applyCargaFilters() {
    filteredLots = lots.filter((lot) => {
        if (cargaFilterState.desde && lot.fechaRegistro < cargaFilterState.desde)
            return false;
        if (cargaFilterState.hasta && lot.fechaRegistro > cargaFilterState.hasta)
            return false;
        if (cargaFilterState.naviera && lot.naviera !== cargaFilterState.naviera)
            return false;
        if (cargaFilterState.tipoPatio && normalizePatioKey(lot.patio) !== normalizePatioKey(cargaFilterState.tipoPatio)) {
            return false;
        }
        if (cargaFilterState.tipoSello && lot.tipoSello !== cargaFilterState.tipoSello)
            return false;
        if (cargaFilterState.estado && lot.estado !== cargaFilterState.estado)
            return false;
        return true;
    });
}
function isExportSealRandomTipo(t) {
    return t !== "" && t !== "VENTOLERA";
}
function normalizeNavieraName(v) {
    return v.trim().toUpperCase();
}
function getExportNavieraOptions(current = "") {
    const set = new Set();
    sealStockRows.forEach((s) => {
        if (s.actividad === "LIBRE" && s.naviera.trim())
            set.add(s.naviera.trim());
    });
    if (current.trim())
        set.add(current.trim());
    return Array.from(set).sort((a, b) => a.localeCompare(b));
}
function isSealAllowedForExportRowNaviera(s, rowNaviera) {
    const nav = normalizeNavieraName(rowNaviera);
    if (!nav)
        return false;
    return normalizeNavieraName(s.naviera) === nav;
}
function getExportAllowedTiposForRow(row) {
    const tipos = new Set();
    sealStockRows.forEach((s) => {
        if (s.actividad === "LIBRE" &&
            isSealAllowedForExportRowNaviera(s, row.naviera) &&
            (s.tipoSello === "VENTOLERA" || s.tipoSello === "KIT DE SEGURIDAD" || s.tipoSello === "CABLE" || s.tipoSello === "PLASTICO")) {
            tipos.add(s.tipoSello);
        }
    });
    if (row.tipoSello)
        tipos.add(row.tipoSello);
    return ["VENTOLERA", "KIT DE SEGURIDAD", "CABLE", "PLASTICO"].filter((t) => tipos.has(t));
}
function getExportSealExcludeCodes(rowId, excludeCurrentSello, rows = exportSealRows) {
    const ex = new Set();
    rows.forEach((r) => {
        if (!r.sello)
            return;
        if (r.id === rowId) {
            if (excludeCurrentSello)
                ex.add(r.sello);
        }
        else {
            ex.add(r.sello);
        }
    });
    return ex;
}
function assignRandomLibreSeal(row, excludeCurrentSello, allRows = exportSealRows) {
    if (!isExportSealRandomTipo(row.tipoSello))
        return false;
    let exclude = getExportSealExcludeCodes(row.id, excludeCurrentSello, allRows);
    let candidates = sealStockRows.filter((s) => s.actividad === "LIBRE" &&
        isSealAllowedForExportRowNaviera(s, row.naviera) &&
        s.tipoSello === row.tipoSello &&
        !exclude.has(s.codigoSello));
    if (candidates.length === 0 && excludeCurrentSello && row.sello) {
        exclude = getExportSealExcludeCodes(row.id, false, allRows);
        candidates = sealStockRows.filter((s) => s.actividad === "LIBRE" &&
            isSealAllowedForExportRowNaviera(s, row.naviera) &&
            s.tipoSello === row.tipoSello &&
            !exclude.has(s.codigoSello));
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
function createExportSealRow() {
    return { id: crypto.randomUUID(), naviera: "", tipoSello: "", sello: "", caja: "", randomRegenerateCount: 0 };
}
function isStockRandomTipo(tipo) {
    return tipo === "CABLE" || tipo === "PLASTICO";
}
function appendStockComment(row, text) {
    const t = text.trim();
    if (!t)
        return;
    row.comentarios = row.comentarios ? `${row.comentarios} | ${t}` : t;
}
function getExportAutocompleteOptions(rowId, allRows = exportSealRows) {
    const row = allRows.find((r) => r.id === rowId);
    if (!row?.tipoSello || isExportSealRandomTipo(row.tipoSello))
        return [];
    const selected = new Set(allRows.map((r) => r.sello).filter(Boolean));
    return sealStockRows
        .filter((s) => s.actividad === "LIBRE" &&
        isSealAllowedForExportRowNaviera(s, row.naviera) &&
        s.tipoSello === "VENTOLERA" &&
        s.tipoSello === row.tipoSello &&
        (!selected.has(s.codigoSello) || s.codigoSello === row.sello))
        .sort((a, b) => a.codigoSello.localeCompare(b.codigoSello));
}
function syncDevolucionNuevoSelloUi(tipo, oldCode) {
    const inputReadonly = document.querySelector("#devSelloNuevoCodigo");
    const inputManual = document.querySelector("#devSelloNuevoManual");
    const wrapRandom = document.querySelector("#devNuevoRandomWrap");
    const wrapManual = document.querySelector("#devNuevoManualWrap");
    const btnRegen = document.querySelector("#devRegenerarNuevo");
    if (!inputReadonly || !inputManual || !wrapRandom || !wrapManual)
        return;
    const exclude = new Set([oldCode].filter(Boolean));
    if (isDevolucionRandomTipo(tipo)) {
        wrapRandom.hidden = false;
        wrapManual.hidden = true;
        inputManual.value = "";
        devolucionNuevoRandomRegens = 0;
        const pick = pickRandomLibreByTipoMatch(tipo, exclude);
        inputReadonly.value = pick ? pick.codigoSello : "";
        const cajaH = document.querySelector("#devSelloNuevoCajaHidden");
        if (cajaH)
            cajaH.value = pick ? String(pick.caja) : "";
        if (btnRegen) {
            btnRegen.disabled = !pick || devolucionNuevoRandomRegens >= 3;
        }
    }
    else {
        wrapRandom.hidden = true;
        wrapManual.hidden = false;
        inputReadonly.value = "";
        const cajaHm = document.querySelector("#devSelloNuevoCajaHidden");
        if (cajaHm)
            cajaHm.value = "";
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
let dispatchRows = [];
let isWarehouseDialogOpen = false;
let isManualDialogOpen = false;
let isExportTurnoDialogOpen = false;
let isExportManualDialogOpen = false;
let isDispatchDialogOpen = false;
let isDevolucionDialogOpen = false;
let devolucionTipoMov = "";
const devolucionReportRows = [];
let devolucionNuevoRandomRegens = 0;
let exportTurnCode = "";
let exportTurnLoaded = null;
let exportSealRows = [];
let exportNoAplicaSellosTurn = false;
const exportIngresoRows = [];
const exportSalidaRows = [];
let manualExportSealRows = [];
let manualExportServiceRows = [];
let exportNoAplicaSellosManual = false;
let exportNoAplicaServiciosManual = true;
function emptyManualExportDraft() {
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
let manualExportDraft = emptyManualExportDraft();
function captureManualExportDraftFromDom() {
    if (!document.querySelector("#exportManualDialog"))
        return;
    const sel = (id) => document.querySelector(`#${id}`);
    manualExportDraft.deposito = sel("mexpDeposito")?.value ?? manualExportDraft.deposito;
    manualExportDraft.naviera = sel("mexpNaviera")?.value ?? "";
    manualExportDraft.exportador = sel("mexpExportador")?.value ?? "";
    manualExportDraft.empresaTransporte = sel("mexpEmpresaTransporte")?.value ?? "";
    manualExportDraft.placa = sel("mexpPlaca")?.value ?? "";
    manualExportDraft.cedula = sel("mexpCedula")?.value ?? "";
    manualExportDraft.nombreChofer = sel("mexpNombreChofer")?.value ?? "";
    manualExportDraft.booking = sel("mexpBooking")?.value ?? "";
    manualExportDraft.cantCont = sel("mexpCantCont")?.value ?? "1";
    manualExportDraft.tipoCont = sel("mexpTipoCont")?.value ?? "";
    manualExportDraft.itinerario = sel("mexpItinerario")?.value ?? "";
    manualExportDraft.codigoNave = sel("mexpCodigoNave")?.value ?? "";
    manualExportDraft.motivo = sel("mexpMotivo")?.value ?? "";
    manualExportDraft.navieraTransf = sel("mexpNavieraTransf")?.value ?? "";
    manualExportDraft.contenedor = sel("mexpContenedor")?.value ?? "";
    manualExportDraft.producto = sel("mexpProducto")?.value ?? "";
}
const navieroReportRows = [];
const fixedTurnData = {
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
function normalizeHeader(value) {
    return value.replace(/\s+/g, " ").trim().toUpperCase();
}
function buildSealCode(secuencia, textoPosterior) {
    const posterior = textoPosterior.trim();
    return posterior ? `${secuencia}${posterior}` : `${secuencia}`;
}
function buildCodigoLote(secuenciaInicial, secuenciaFinal, textoPosterior) {
    const posterior = textoPosterior.trim();
    return posterior ? `${secuenciaInicial}-${secuenciaFinal}${posterior}` : `${secuenciaInicial}-${secuenciaFinal}`;
}
function parseSerie(serie) {
    const match = serie.trim().match(/^(.*?)(\d+)$/);
    if (!match)
        return null;
    const [, prefix, digits] = match;
    return { prefix, num: Number(digits), width: digits.length };
}
function isSerieRangeValid(desde, hasta) {
    const d = parseSerie(desde);
    const h = parseSerie(hasta);
    if (!d || !h)
        return true;
    if (d.prefix !== h.prefix)
        return true;
    return h.num >= d.num;
}
function expandSerieRange(desde, hasta) {
    const d = parseSerie(desde);
    const h = parseSerie(hasta);
    if (!d || !h || d.prefix !== h.prefix || h.num < d.num) {
        return [desde];
    }
    const list = [];
    for (let n = d.num; n <= h.num; n += 1) {
        list.push(`${d.prefix}${String(n).padStart(d.width, "0")}`);
    }
    return list;
}
function downloadTemplateExcel() {
    const sample = [
        requiredExcelHeaders,
        ["ONE", "RFS1", "KIT DE SEGURIDAD", "A040", 4218, 4318, "", 193]
    ];
    const ws = XLSX.utils.aoa_to_sheet(sample);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Plantilla");
    XLSX.writeFile(wb, "plantilla_sellos_precintos.xlsx");
}
function exportTableByIdToExcel(tableId, fileName, sheetName) {
    const table = document.querySelector(`#${tableId}`);
    if (!table)
        return;
    const ws = XLSX.utils.table_to_sheet(table, { raw: true });
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, fileName);
}
function exportAoaToExcel(aoa, fileName, sheetName) {
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
    XLSX.writeFile(wb, fileName);
}
function mapExcelRowsToLots(rows) {
    const getValue = (row, header) => {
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
async function readExcelFile(file) {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    if (!ws) {
        throw new Error("EMPTY_EXCEL");
    }
    const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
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
function simularDespachoIngresosAExportSalida() {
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
function render() {
    seedCatalogIfEmpty();
    const exportMenuOpen = currentScreen === "exportacionIngreso" || currentScreen === "exportacionSalida";
    const flatMenuLis = menuOptionsFlat
        .map((item) => {
        const key = item === "Carga de Caja de Lotes de Sellos"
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
        const active = (key === "carga" && currentScreen === "carga") ||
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
    const paginatedCargaLots = filteredLots.slice((safeCargaPage - 1) * cargaPageSize, safeCargaPage * cargaPageSize);
    const cargaPageButtons = buildCompactPageButtonsHtml(cargaTotalPages, safeCargaPage, "data-carga-page");
    const tableRows = paginatedCargaLots
        .map((row) => `
      <tr>
        <td><input type="checkbox" name="selectedLot" value="${row.id}" ${selectedLotIds.has(row.id) ? "checked" : ""} /></td>
        <td>${row.fechaRegistro}</td>
        <td><span class="badge ${row.estado === "DISPONIBLE" ? "ok" : "warn"}">${row.estado}</span></td>
        <td>${row.codigoLote}</td>
        <td>${row.naviera}</td>
        <td>${row.patio}</td>
        <td>${row.tipoSello}</td>
        <td>${row.lote}</td>
        <td>${row.secuenciaInicial}</td>
        <td>${row.secuenciaFinal}</td>
        <td>${row.textoPosterior || "-"}</td>
        <td>${row.caja}</td>
        <td>${row.bodega}</td>
        <td>
          <button class="btn small ${row.estado === "DESPACHADO" ? "disabled" : ""}" data-edit="${row.id}" ${row.estado === "DESPACHADO" ? "disabled" : ""}>Editar</button>
          <button class="btn small danger" data-delete="${row.id}">Eliminar</button>
        </td>
      </tr>`)
        .join("");
    const navieraOptions = Array.from(new Set([...navierasManual, ...lots.map((l) => l.naviera)])).sort();
    const patioOptions = Array.from(new Set([...patiosManual, ...lots.map((l) => l.patio)])).sort();
    const tipoSelloFilterOptions = Array.from(new Set([...sealTypes, ...lots.map((l) => l.tipoSello)])).sort();
    const allFilteredSelected = filteredLots.length > 0 && filteredLots.every((r) => selectedLotIds.has(r.id));
    const warehousePreviewRows = lots.filter((r) => selectedLotIds.has(r.id));
    const warehouseTableHtml = warehousePreviewRows
        .map((row) => `
    <tr>
      <td>${row.naviera}</td>
      <td>${row.tipoSello}</td>
      <td>${row.codigoLote}</td>
      <td>${row.patio}</td>
      <td>${row.estado}</td>
    </tr>`)
        .join("");
    const previewTable = previewRows
        .map((row, i) => `
      <tr>
        <td>${row.naviera}</td>
        <td>${row.patio}</td>
        <td>${row.tipoSello}</td>
        <td>${row.lote}</td>
        <td><input data-pi="${i}" data-field="secuenciaInicial" value="${row.secuenciaInicial}" /></td>
        <td><input data-pi="${i}" data-field="secuenciaFinal" value="${row.secuenciaFinal}" /></td>
        <td><input data-pi="${i}" data-field="textoPosterior" value="${row.textoPosterior}" /></td>
        <td>${row.caja}</td>
        <td><button class="btn small danger" data-remove-preview="${i}">Eliminar</button></td>
      </tr>`)
        .join("");
    const dispatchRowsHtml = dispatchRows
        .map((row, i) => {
        const availableLots = lots.filter((l) => l.estado === "DISPONIBLE" &&
            (!row.tipoSello || l.tipoSello === row.tipoSello) &&
            (!row.caja || String(l.caja) === row.caja));
        const cajaOptions = Array.from(new Set(lots
            .filter((l) => l.estado === "DISPONIBLE" && (!row.tipoSello || l.tipoSello === row.tipoSello))
            .map((l) => String(l.caja))));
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
            .map((l) => `<option value="${l.codigoLote}" ${row.codigoLote === l.codigoLote ? "selected" : ""}>${l.codigoLote}</option>`)
            .join("")}
            </select>
          </label>
          <div class="inline-btns">
            <button class="btn secondary small" data-unique="${i}">Codigo de Sello Unico</button>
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
    const canDispatch = dispatchRows.length > 0 &&
        dispatchRows.every((r) => r.tipoSello &&
            r.caja &&
            r.codigoLote &&
            r.despachadoA &&
            r.solicitadoPor &&
            r.naviera &&
            r.depositoDestino &&
            r.secuenciaInicial &&
            r.secuenciaFinal);
    const reportNavieraOptions = Array.from(new Set(sealStockRows.map((r) => r.naviera))).sort();
    const reportTipoSelloOptions = Array.from(new Set(sealStockRows.map((r) => r.tipoSello))).sort();
    const reportPatioOptions = Array.from(new Set(sealStockRows.map((r) => r.patio))).sort();
    const reportActividadOptions = ["LIBRE", "USADO", "ROTO", "DEVUELTO", "REPOSICION"];
    const reportTotalPages = Math.max(1, Math.ceil(filteredSealRows.length / reportPageSize));
    const safeReportPage = Math.min(reportPage, reportTotalPages);
    const paginatedSealRows = filteredSealRows.slice((safeReportPage - 1) * reportPageSize, safeReportPage * reportPageSize);
    const stockRowsHtml = paginatedSealRows
        .map((row) => `
    <tr>
      <td>${row.naviera}</td>
      <td>${row.tipoSello}</td>
      <td>${row.codigoSello}</td>
      <td>${row.caja}</td>
      <td><span class="badge ${row.actividad === "USADO"
        ? "ok"
        : row.actividad === "LIBRE"
            ? "info"
            : row.actividad === "ROTO"
                ? "warn"
                : row.actividad === "DEVUELTO"
                    ? "neutral"
                    : "blue"}">${row.actividad}</span></td>
      <td>${row.fechaDespachoCaja}</td>
      <td>${row.usuarioDespachoCaja}</td>
      <td>${row.solicitadoPor}</td>
      <td>${row.despachadoA}</td>
      <td>${row.depositoDestino}</td>
      <td>${row.contenedor || "-"}</td>
      <td>${row.booking || "-"}</td>
      <td>${row.fechaDespachoContenedor || "-"}</td>
      <td>
        <select data-danado="${row.id}">
          <option value="NO" ${row.danado === "NO" ? "selected" : ""}>NO</option>
          <option value="SI" ${row.danado === "SI" ? "selected" : ""}>SI</option>
        </select>
      </td>
      <td>${row.observacionInhabilitacion || "-"}</td>
      <td>${row.usuarioInhabilitacion || "-"}</td>
      <td title="${(row.comentarios || "").replace(/"/g, "'")}">${row.comentarios ? (row.comentarios.length > 40 ? `${row.comentarios.slice(0, 40)}…` : row.comentarios) : "-"}</td>
      <td>
        <button class="btn small danger" data-inhabilitar="${row.id}" ${row.danado !== "SI" || row.inhabilitado ? "disabled" : ""}>
          ${row.inhabilitado ? "Inhabilitado" : "Inhabilitar"}
        </button>
      </td>
    </tr>`)
        .join("");
    const libreByTipo = sealStockRows
        .filter((r) => r.actividad === "LIBRE")
        .reduce((acc, row) => {
        acc[row.tipoSello] = (acc[row.tipoSello] ?? 0) + 1;
        return acc;
    }, {});
    const libreCards = Object.entries(libreByTipo)
        .sort((a, b) => a[0].localeCompare(b[0]))
        .map(([tipo, total]) => `
      <article class="count-card">
        <h4>${tipo}</h4>
        <p>${total}</p>
      </article>`)
        .join("");
    const pageButtons = buildCompactPageButtonsHtml(reportTotalPages, safeReportPage, "data-report-page");
    const editingLot = editingLotId ? lots.find((l) => l.id === editingLotId) ?? null : null;
    const cargaScreen = `
    <header>
      <h1>Carga de Caja de Lotes de Sellos</h1>
      <div class="actions">
        <button class="btn ghost" id="downloadTemplate">Descargar Plantilla de Excel</button>
        <button class="btn" id="openImport">Importar Sellos de forma masiva</button>
        <button class="btn secondary" id="changeWarehouse">Cambio de Bodega</button>
        <button class="btn success" id="dispatchLot">Despachar Caja</button>
        <input id="excelUpload" type="file" accept=".xlsx" hidden />
      </div>
    </header>

    <section class="card">
      <h2>Filtros</h2>
      <div class="filters">
        <input id="fDesde" type="date" value="${cargaFilterState.desde}" />
        <input id="fHasta" type="date" value="${cargaFilterState.hasta}" />
        <select id="fNaviera">
          <option value="">Naviera</option>
          ${navieraOptions
        .map((n) => `<option value="${n}" ${cargaFilterState.naviera === n ? "selected" : ""}>${n}</option>`)
        .join("")}
        </select>
        <select id="fTipoPatio">
          <option value="">Tipo de Patio</option>
          ${patioOptions
        .map((p) => `<option value="${p}" ${cargaFilterState.tipoPatio === p ? "selected" : ""}>${p}</option>`)
        .join("")}
        </select>
        <select id="fTipoSello">
          <option value="">Tipo de Sello</option>
          ${tipoSelloFilterOptions
        .map((t) => `<option value="${t}" ${cargaFilterState.tipoSello === t ? "selected" : ""}>${t}</option>`)
        .join("")}
        </select>
        <select id="fEstado">
          <option value="">Estado</option>
          <option value="DISPONIBLE" ${cargaFilterState.estado === "DISPONIBLE" ? "selected" : ""}>DISPONIBLE</option>
          <option value="DESPACHADO" ${cargaFilterState.estado === "DESPACHADO" ? "selected" : ""}>DESPACHADO</option>
        </select>
        <button class="btn" id="applyFilter">Filtrar</button>
      </div>
    </section>

    <section class="card table-wrap">
      <div class="actions" style="margin-bottom:8px">
        <button class="btn secondary" id="exportCargaExcel">Exportar Excel</button>
      </div>
      <table id="tablaCargaLotes">
        <thead>
          <tr>
            <th><input type="checkbox" id="selectAllLots" title="Seleccionar todo" ${allFilteredSelected ? "checked" : ""} /></th><th>Fecha</th><th>Estado</th><th>Codigo de Lote</th><th>Naviera</th><th>Patio</th>
            <th>Tipo Sello</th><th>Lote</th><th>Serie Desde</th><th>Serie Hasta</th>
            <th>Texto posterior</th><th>#Caja</th><th>Bodega</th><th>Acciones</th>
          </tr>
        </thead>
        <tbody>${tableRows || "<tr><td colspan='14'>Sin resultados</td></tr>"}</tbody>
      </table>
      <div class="pagination">
        <span>Mostrando ${filteredLots.length === 0 ? 0 : (safeCargaPage - 1) * cargaPageSize + 1} - ${Math.min(safeCargaPage * cargaPageSize, filteredLots.length)} de ${filteredLots.length}</span>
        <div class="pagination-controls">
          <button class="btn small" id="prevCargaPage" ${safeCargaPage <= 1 ? "disabled" : ""}>Anterior</button>
          ${cargaPageButtons}
          <button class="btn small" id="nextCargaPage" ${safeCargaPage >= cargaTotalPages ? "disabled" : ""}>Siguiente</button>
        </div>
      </div>
    </section>
  `;
    const reporteScreen = `
    <header>
      <h1>Reporte de Stock Sellos y Precintos</h1>
      <div class="report-header-row">
        <div class="actions">
          <button class="btn secondary" id="openManualRegister">Registrar Precinto Manual</button>
          <button class="btn" id="openDevolucionRechazo">Registrar Devolucion o Rechazo</button>
        </div>
        <section class="count-box">
          <h3>Sellos LIBRE por tipo</h3>
          <div class="count-grid">
            ${libreCards || "<span class='count-empty'>Sin sellos en actividad LIBRE</span>"}
          </div>
        </section>
      </div>
    </header>

    <section class="report-layout">
      <aside class="report-filters card">
        <h3>Filtros</h3>
        <input id="rfDesde" type="date" />
        <input id="rfHasta" type="date" />
        <select id="rfNaviera">
          <option value="">Naviera</option>
          ${reportNavieraOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
        </select>
        <select id="rfTipoSello">
          <option value="">Tipo de Sello</option>
          ${reportTipoSelloOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
        </select>
        <select id="rfPatio">
          <option value="">Patio</option>
          ${reportPatioOptions.map((v) => `<option value="${v}">${v}</option>`).join("")}
        </select>
        <input id="rfCodigo" placeholder="Buscar codigo de sello" />
        <label class="inline">
          Actividad
          <select id="rfActividad">
            <option value="">Todas</option>
            ${reportActividadOptions.map((a) => `<option value="${a}">${a}</option>`).join("")}
          </select>
        </label>
        <label class="inline">
          Dañado
          <select id="rfDanado">
            <option value="">Todos</option>
            <option value="SI">SI</option>
            <option value="NO">NO</option>
          </select>
        </label>
        <button class="btn" id="applyReportFilter">Filtrar</button>
      </aside>

      <section class="card table-wrap">
        <div class="actions" style="margin-bottom:8px">
          <button class="btn" id="simularDespachoExportaciones">Despacho (simulación a Salidas)</button>
          <button class="btn secondary" id="exportStockExcel">Exportar Excel</button>
        </div>
        <table id="tablaReporteStock">
          <thead>
            <tr>
              <th>Naviera</th><th>Tipo Sello</th><th>Codigo Sello</th><th>#Caja</th><th>Actividad</th>
              <th>Fecha Despacho Caja</th><th>Usuario Despacho Caja</th><th>Solicitado por</th><th>Despachado a</th>
              <th>Deposito Destino</th><th>Contenedor</th><th>Booking</th><th>Fecha Despacho Contenedor</th>
              <th>Dañado</th><th>Observacion Inhabilitacion</th><th>Usuario Inhabilitacion</th><th>Comentarios</th><th>Acciones</th>
            </tr>
          </thead>
          <tbody>${stockRowsHtml || "<tr><td colspan='18'>Sin codigos despachados</td></tr>"}</tbody>
        </table>
        <div class="pagination">
          <span>Mostrando ${filteredSealRows.length === 0 ? 0 : (safeReportPage - 1) * reportPageSize + 1} - ${Math.min(safeReportPage * reportPageSize, filteredSealRows.length)} de ${filteredSealRows.length}</span>
          <div class="pagination-controls">
            <button class="btn small" id="prevReportPage" ${safeReportPage <= 1 ? "disabled" : ""}>Anterior</button>
            ${pageButtons}
            <button class="btn small" id="nextReportPage" ${safeReportPage >= reportTotalPages ? "disabled" : ""}>Siguiente</button>
          </div>
        </div>
      </section>
    </section>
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
        const regenBtn = isRandomTipo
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
        const regenBtn = isRandomTipo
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
        .map((row) => `
      <tr>
        <td><input type="text" data-mexp-svc-row="${row.id}" data-mfield="nombre" value="${escapeHtml(row.nombreServicio)}" placeholder="Nombre del servicio" /></td>
        <td><button type="button" class="btn small danger" data-remove-mexp-svc-row="${row.id}">Eliminar</button></td>
      </tr>`)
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
        .map((r) => `<tr>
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
        <td><button type="button" class="btn small danger" data-delete-export-ingreso="${r.id}">Eliminar</button></td>
      </tr>`)
        .join("");
    const exportSalidaRowsHtml = exportSalidaRows
        .map((r) => `<tr>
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
        <td><button type="button" class="btn small danger" data-delete-export-salida="${r.id}">Eliminar</button></td>
      </tr>`)
        .join("");
    const exportHubScreen = `
    <header><h1>Ingresos de Exportación</h1></header>
    <section class="card">
      <div class="actions" style="gap:10px;flex-wrap:wrap">
        <button type="button" class="btn" id="openExportTurnoDialog">+ Ingreso de Exportación por Turno</button>
        <button type="button" class="btn secondary" id="openExportManualDialog">+ Ingreso de Exportación</button>
      </div>
    </section>
    <section class="card table-wrap">
      <h3>Registros de ingreso</h3>
      <table id="tablaExportIngresos">
        <thead>
          <tr>
            <th>Turno</th><th>Cliente</th><th>Nombre del chofer</th><th>Placa del vehículo</th><th>Patio</th>
            <th>Empresa de transporte</th><th>Naviera</th><th>Booking</th><th>Código RFS</th><th>Fecha de ingreso</th><th>Acciones</th>
          </tr>
        </thead>
        <tbody>${exportIngresoRowsHtml || "<tr><td colspan='11'>Sin ingresos registrados.</td></tr>"}</tbody>
      </table>
    </section>
  `;
    const exportSalidaScreenFull = `
    <header><h1>Salidas de Exportación</h1></header>
    <section class="card table-wrap">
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
    </section>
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
            <textarea id="exportTurnObservaciones" rows="2" placeholder="Opcional">${escapeHtml(exportTurnLoaded?.observacionesIngreso ?? "")}</textarea>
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
        .map((r) => `<tr>
        <td>${r.turno}</td><td>${r.fechaHoraTurno}</td><td>${r.patio}</td><td>${r.contenedor}</td><td>${r.naviera}</td>
        <td>${r.codigoRfs}</td><td>${r.fechaRegistroDms}</td><td>${r.fechaIngreso}</td><td>${r.diasEstadia}</td><td>${r.fechaSalida}</td>
        <td>${r.booking}</td><td>${r.cliente}</td><td>${r.inspector}</td><td>${r.operacion}</td><td>${r.nombreChofer}</td>
        <td>${r.placaVehiculo}</td><td>${r.fechaDespacho}</td><td>${r.despachador}</td><td>${r.buqueNave}</td><td>${r.viaje}</td>
        <td>${r.ediEnviado}</td><td>${r.fechaEnvioEdi}</td><td>${r.motivoInOut}</td><td>${r.sellos}</td><td>${r.eirReferencial}</td>
        <td>${r.fechaIngresoPorteria}</td>
        <td>${r.selloVentolera || "-"}</td><td>${r.selloVentolera1 || "-"}</td><td>${r.selloVentolera2 || "-"}</td><td>${r.selloVentolera3 || "-"}</td>
        <td>${r.selloPlastico || "-"}</td><td>${r.selloKitSeguridad || "-"}</td><td>${r.selloCable || "-"}</td><td>${r.selloMetal || "-"}</td>
        <td>${r.numCajaSellos || "-"}</td><td>${r.selloNuevo || "-"}</td><td>${r.selloDevuelto || "-"}</td>
      </tr>`)
        .join("");
    const contenedoresNavieroOptions = Array.from(new Set(navieroReportRows.map((r) => r.contenedor).filter(Boolean))).sort();
    const contenedorNavieroSelectOptionsHtml = contenedoresNavieroOptions
        .map((c) => {
        const esc = escapeHtml(c);
        return `<option value="${esc}">${esc}</option>`;
    })
        .join("");
    const tipoSelloDevolucionOptionsHtml = navieroSelloTipoOpciones.map((t) => `<option value="${t}">${t}</option>`).join("");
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
    const catalogMotivoRowsHtml = catalogItems
        .filter((c) => c.tipo === "MOTIVO")
        .map((c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`)
        .join("");
    const catalogInspectorRowsHtml = catalogItems
        .filter((c) => c.tipo === "INSPECTOR_INTERNO")
        .map((c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`)
        .join("");
    const catalogUsuarioRowsHtml = catalogItems
        .filter((c) => c.tipo === "USUARIO_REGISTRA")
        .map((c) => `<tr>
      <td>${escapeHtml(c.nombre)}</td>
      <td><button type="button" class="btn small" data-cat-edit="${c.id}">Editar</button>
      <button type="button" class="btn small danger" data-cat-del="${c.id}">Eliminar</button></td>
    </tr>`)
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
    const devLabelEstadoSinEntrega = (v) => v === "MISSING" ? "Missing" : v === "COBRO_AL_CLIENTE" ? "Cobro al cliente" : "-";
    const devLabelEstatusFisico = (v) => v === "OPERATIVO" ? "Operativo" : v === "DAÑADO" ? "Dañado" : "-";
    const devTipoBadgeClass = (tm) => tm === "DEVOLUCION" ? "dev-badge dev-badge--dev" : tm === "RECHAZO" ? "dev-badge dev-badge--rechazo" : "dev-badge dev-badge--repint";
    const devTipoBadgeLabel = (tm) => tm === "DEVOLUCION" ? "Devolución" : tm === "RECHAZO" ? "Rechazo" : "Rep. interna";
    const devolucionReportHtml = devolucionReportRows
        .map((r) => `<tr>
        <td>${r.contenedor || "-"}</td>
        <td>${r.fechaIngreso || "-"}</td>
        <td>${r.fechaSalida || "-"}</td>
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
        <td>${r.usuarioIngreso}</td>
        <td><span class="${devTipoBadgeClass(r.tipoMovimiento)}">${devTipoBadgeLabel(r.tipoMovimiento)}</span></td>
        <td>${r.regresaSelloFisico ? "SI" : "NO"}</td>
        <td>${devLabelEstatusFisico(r.estatusSelloFisico || "")}</td>
        <td>${r.missingTxt || devLabelEstadoSinEntrega(r.estadoSinEntregaFisica || "")}</td>
        <td>${r.motivo}</td>
        <td><button type="button" class="btn small" data-devolucion-detalle="${r.id}">Ver</button></td>
      </tr>`)
        .join("");
    const reporteDevolucionScreen = `
    <header><h1>Reporte de Devolucion y Rechazo de Sellos/Precintos</h1></header>
    <section class="card table-wrap">
      <div class="actions" style="margin-bottom:8px">
        <button class="btn secondary" id="exportDevolucionExcel">Exportar Excel</button>
      </div>
      <table id="tablaReporteDevolucion">
        <thead>
          <tr>
            <th>Contenedor devuelto</th><th>Fecha Ingreso</th><th>Fecha Salida</th><th>Naviera</th><th>Deposito</th><th>Booking</th><th>Turno contenedor</th>
            <th>Tipo Contenedor</th><th>Tipo Sello</th><th>Sello Devuelto</th><th>Caja sello devuelto</th><th>Turno reposición</th><th>Sello Nuevo</th><th>Caja sello nuevo</th>
            <th>Usuario Ingreso</th><th>Tipo</th><th>Regresa sello</th><th>Estatus devuelto</th><th>Missing</th><th>Motivo</th><th>Acciones</th>
          </tr>
        </thead>
        <tbody>${devolucionReportHtml || "<tr><td colspan='22'>Sin registros de devolucion o rechazo.</td></tr>"}</tbody>
      </table>
    </section>
  `;
    const navieraScreen = `
    <header><h1>Reporte de Sellos/Precinto Naviera</h1></header>
    <section class="card table-wrap">
      <div class="actions" style="margin-bottom:8px">
        <button class="btn secondary" id="exportNavieroExcel">Exportar Excel</button>
      </div>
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
    </section>
  `;
    const screenContent = currentScreen === "carga"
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
    const prevExportTurnoDlg = document.querySelector("#exportTurnoDialog");
    const prevExportManualDlg = document.querySelector("#exportManualDialog");
    const savedExportTurnoScroll = isExportTurnoDialogOpen && prevExportTurnoDlg?.isConnected && prevExportTurnoDlg.open
        ? prevExportTurnoDlg.scrollTop
        : null;
    const savedExportManualScroll = isExportManualDialogOpen && prevExportManualDlg?.isConnected && prevExportManualDlg.open
        ? prevExportManualDlg.scrollTop
        : null;
    const prevDispatchDlg = document.querySelector("#dispatchDialog");
    const savedDispatchScroll = isDispatchDialogOpen && prevDispatchDlg?.isConnected && prevDispatchDlg.open
        ? prevDispatchDlg.scrollTop
        : null;
    root.innerHTML = `
    <div class="layout ${isMenuCollapsed ? "menu-collapsed" : ""}">
      <aside class="sidebar ${isMenuCollapsed ? "hidden" : ""}">
        <input id="menuSearch" placeholder="Buscar por ID o nombre..." />
        <h3>Sellos / Precintos</h3>
        <ul id="menuList">${menuItems}</ul>
      </aside>
      <main class="content">
        <div class="content-topbar">
          <button class="btn secondary" id="toggleMenu">${isMenuCollapsed ? "Mostrar Menú" : "Ocultar Menú"}</button>
        </div>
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
              <th>SERIE DESDE</th><th>SERIE HASTA</th><th>TEXTO POSTERIOR SECUENCIA</th><th># CAJA</th><th>Accion</th>
            </tr>
          </thead>
          <tbody>${previewTable || "<tr><td colspan='9'>No hay datos en el Excel.</td></tr>"}</tbody>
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
      </div>
      <div class="modal-actions">
        <button class="btn ghost" id="closeWarehouse">Cancelar</button>
        <button class="btn success" id="confirmWarehouse">Confirmar cambio</button>
      </div>
    </dialog>

    <dialog id="manualRegisterDialog">
      <h2>Registrar Sello/Precinto Individual</h2>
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
      <h2>Registrar devolución, rechazo o rep. interna</h2>
      <div class="devolucion-tipo-btns">
        <button type="button" class="btn ${devolucionTipoMov === "RECHAZO" ? "secondary" : ""}" id="devPickRechazo">Rechazo</button>
        <button type="button" class="btn ${devolucionTipoMov === "DEVOLUCION" ? "secondary" : ""}" id="devPickDevolucion">Devolución</button>
        <button type="button" class="btn ${devolucionTipoMov === "REP_INTERNA" ? "secondary" : ""}" id="devPickRepInterna">Rep. interna</button>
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
        <div id="devRepIntEstadoBlock" hidden>
          <div class="devolucion-regresa-inline devolucion-regresa-inline--block" style="margin-bottom:10px">
            <span class="devolucion-inline-label">Estado</span>
            <div class="devolucion-tipo-btns devolucion-tipo-btns--inline">
              <button type="button" class="btn secondary" data-dev-repint="CERRADO">Cerrado</button>
              <button type="button" class="btn" data-dev-repint="ABIERTO">Abierto</button>
            </div>
          </div>
        </div>
        <div id="devBloqueContenedorNaviero" class="dispatch-grid" style="margin-top:10px" hidden>
          <label class="devolucion-field-full">Contenedor (reporte naviero / stock)
            <select id="devContenedor" class="devolucion-select-wide">
              <option value="">Seleccione contenedor...</option>
              ${contenedorNavieroSelectOptionsHtml}
            </select>
          </label>
          <div class="devolucion-naviera-cliente">
            <label>Naviera (auto)<input id="devNaviera" readonly /></label>
            <label>Cliente (auto)<input id="devCliente" readonly /></label>
            <label>Booking (auto)<input id="devBooking" readonly /></label>
          </div>
          <label class="devolucion-field-full">Sello (auto — último registro naviero)
            <input id="devSelloUsado" type="text" readonly placeholder="Seleccione contenedor" />
          </label>
        </div>

        <div id="devSecDevolucion" hidden>
          <p class="devolucion-hint">ONE: kit de seguridad; SEABOARD: cable según reporte naviero.</p>
          <div class="devolucion-regresa-inline devolucion-regresa-inline--block">
            <span class="devolucion-inline-label">Regresa el sello</span>
            <div class="devolucion-tipo-btns devolucion-tipo-btns--inline">
              <button type="button" class="btn secondary" data-dev-regresa="SI">SI</button>
              <button type="button" class="btn" data-dev-regresa="NO">NO</button>
            </div>
            <input type="hidden" id="devRegresaFisico" value="SI" />
          </div>
          <div id="devWrapEstatusFisico" class="dispatch-grid">
            <label class="devolucion-field-full">Estatus del sello devuelto
              <select id="devEstatus">
                <option value="">Seleccione...</option>
                <option value="OPERATIVO">Operativo</option>
                <option value="DAÑADO">Dañado</option>
              </select>
            </label>
          </div>
          <div id="devWrapMissingSolo" class="devolucion-missing-row" hidden>
            <label class="devolucion-field-full">Missing (sin entrega física)
              <input type="text" class="dev-missing-readonly" value="Missing" disabled readonly />
            </label>
          </div>
          <div class="dispatch-grid" style="margin-top:10px">
            <label class="devolucion-field-full">Motivo
              <select id="devMotivoDevolucion">
                <option value="">Seleccione...</option>
                ${catalogMotivoOptionsHtml}
              </select>
            </label>
          </div>
          <div class="dev-usuario-inspector-row">
            <label>Usuario que registra
              <select id="devUsuarioDevolucion">
                <option value="">Seleccione...</option>
                ${catalogUsuarioRegistraHtml}
              </select>
            </label>
            <div class="dev-insp-side">
              <span class="devolucion-inline-label">Inspector interno</span>
              <div class="devolucion-tipo-btns devolucion-tipo-btns--inline">
                <button type="button" class="btn" data-dev-insp-int="SI">SI</button>
                <button type="button" class="btn secondary" data-dev-insp-int="NO">NO</button>
              </div>
              <div id="devWrapInspectorInternoNombre" hidden>
                <label class="devolucion-field-full" style="margin-top:6px">Inspector (catálogo)
                  <select id="devInspectorInternoNombre">
                    <option value="">Seleccione...</option>
                    ${catalogInspectorInternoHtml}
                  </select>
                </label>
              </div>
              <div id="devWrapInspectorNombreManual">
                <label class="devolucion-field-full" style="margin-top:6px">Nombre del inspector
                  <textarea id="devInspectorNombreManual" rows="2" placeholder="Escriba el nombre o contacto del inspector"></textarea>
                </label>
              </div>
            </div>
          </div>
          <div class="dispatch-grid">
            <label id="devLabelFotoDevuelto">
              <span id="devLabelFotoDevueltoText">Evidencia — sello devuelto</span>
              <input id="devFotoDevuelto" type="file" accept="image/*" />
            </label>
          </div>
          <label class="devolucion-field-full">Observaciones
            <textarea id="devObservacionesDevolucion" rows="2" placeholder="Observaciones"></textarea>
          </label>
          <div id="devWrapReposicionToggle" class="dispatch-grid" hidden>
            <div class="devolucion-regresa-inline devolucion-regresa-inline--block">
              <span class="devolucion-inline-label">Reposición</span>
              <div class="devolucion-tipo-btns devolucion-tipo-btns--inline">
                <button type="button" class="btn" data-dev-reposicion="SI">SI</button>
                <button type="button" class="btn secondary" data-dev-reposicion="NO">NO</button>
              </div>
              <input type="hidden" id="devReposicion" value="NO" />
            </div>
          </div>
          <div id="devWrapTurnoExport" class="dispatch-grid" hidden>
            <label class="devolucion-field-full">Turno (ingreso de exportación)
              <select id="devTurnoExport"><option value="">Seleccione turno...</option></select>
            </label>
          </div>
          <div id="devWrapReposicionDependiente" hidden>
            <p class="devolucion-hint" style="margin-top:10px">Sello nuevo (reemplazo)</p>
            <div class="dispatch-grid">
              <label>Tipo sello (nuevo)
                <select id="devTipoSello">
                  <option value="">Seleccione tipo...</option>
                  ${tipoSelloDevolucionOptionsHtml}
                </select>
              </label>
            </div>
            <div class="dispatch-grid">
              <div id="devNuevoManualWrap">
                <label>Sello nuevo (stock LIBRE)
                  <div class="export-sello-wrap">
                    <input id="devSelloNuevoManual" type="text" autocomplete="off" placeholder="Buscar código..." />
                    <ul id="devSelloNuevoManualSuggest" class="export-sello-suggest" hidden></ul>
                  </div>
                </label>
              </div>
              <div id="devNuevoRandomWrap" hidden>
                <label>Sello nuevo (aleatorio)<input id="devSelloNuevoCodigo" readonly /></label>
                <label class="inline-btns"><span>&nbsp;</span>
                  <button type="button" class="btn small" id="devRegenerarNuevo" title="Hasta 3 veces">Reasignar</button>
                </label>
              </div>
            </div>
          </div>
          <div class="dispatch-grid">
            <label id="devFotoEnviadoWrap"><span id="devLabelFotoEnviadoText">Evidencia — sello nuevo</span>
              <input id="devFotoEnviado" type="file" accept="image/*" />
            </label>
          </div>
          <p id="devMsgNoDevuelto" class="devolucion-hint" hidden>Si no regresa el sello: Missing y stock ROTO hasta regularización.</p>
        </div>

        <div id="devSecRechazo" hidden>
          <div class="dispatch-grid" style="margin-top:10px">
            <label>Motivo
              <select id="devMotivoRechazo">
                <option value="">Seleccione...</option>
                ${catalogMotivoOptionsHtml}
              </select>
            </label>
            <label>Usuario que registra
              <select id="devUsuarioRechazo">
                <option value="">Seleccione...</option>
                ${catalogUsuarioRegistraHtml}
              </select>
            </label>
          </div>
          <div class="devolucion-regresa-inline devolucion-regresa-inline--block" style="margin-top:10px">
            <span class="devolucion-inline-label">¿Requiere reposición?</span>
            <div class="devolucion-tipo-btns devolucion-tipo-btns--inline">
              <button type="button" class="btn" data-dev-rechazo-repos="SI">SI</button>
              <button type="button" class="btn secondary" data-dev-rechazo-repos="NO">NO</button>
            </div>
          </div>
          <div id="devRechazoReposDependiente" class="dispatch-grid" hidden>
            <label class="devolucion-field-full">Booking (exportación)
              <select id="devRechazoBooking" class="devolucion-select-wide">
                <option value="">Seleccione booking...</option>
                ${rechazoBookingOptionsHtml}
              </select>
            </label>
            <label>Sello nuevo (automático)
              <input id="devRechazoSelloNuevoDisplay" type="text" readonly placeholder="Elija booking" />
            </label>
            <label>Evidencia sello nuevo
              <input id="devFotoRechazoNuevo" type="file" accept="image/*" />
            </label>
          </div>
        </div>

        <div id="devSecRepInterna" hidden>
          <div class="dispatch-grid">
            <label>Motivo
              <select id="devMotivoRepInterna">
                <option value="">Seleccione...</option>
                ${catalogMotivoOptionsHtml}
              </select>
            </label>
            <label>Usuario que registra
              <select id="devUsuarioRepInterna">
                <option value="">Seleccione...</option>
                ${catalogUsuarioRegistraHtml}
              </select>
            </label>
          </div>
          <label class="devolucion-field-full">Observaciones
            <textarea id="devObsRepInterna" rows="2" placeholder="Observaciones"></textarea>
          </label>
          <label>Evidencia
            <input id="devFotoRepInterna" type="file" accept="image/*" />
          </label>
        </div>
      </fieldset>

      <div class="modal-actions">
        <button type="button" class="btn ghost" id="closeDevolucionDialog">Cerrar</button>
        <button type="button" class="btn ghost" id="cancelDevolucionForm">Cancelar</button>
        <button type="button" class="btn success" id="confirmDevolucionRechazo">Guardar</button>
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
        const d = document.querySelector("#exportTurnoDialog");
        d?.showModal();
        if (d != null && savedExportTurnoScroll != null) {
            requestAnimationFrame(() => {
                d.scrollTop = savedExportTurnoScroll;
            });
        }
    }
    if (isExportManualDialogOpen) {
        const d = document.querySelector("#exportManualDialog");
        d?.showModal();
        if (d != null && savedExportManualScroll != null) {
            requestAnimationFrame(() => {
                d.scrollTop = savedExportManualScroll;
            });
        }
    }
    if (isDispatchDialogOpen) {
        const d = document.querySelector("#dispatchDialog");
        d?.showModal();
        if (d != null && savedDispatchScroll != null) {
            requestAnimationFrame(() => {
                d.scrollTop = savedDispatchScroll;
            });
        }
    }
}
function createDispatchRow() {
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
function createDispatchRowFromLot(lot) {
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
function syncDispatchRowWithLot(row) {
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
function bindEvents() {
    document.querySelector("#toggleMenu")?.addEventListener("click", () => {
        isMenuCollapsed = !isMenuCollapsed;
        render();
    });
    const menuSearch = document.querySelector("#menuSearch");
    menuSearch?.addEventListener("input", () => {
        const term = menuSearch.value.toLowerCase();
        document.querySelectorAll(".menu-item").forEach((item) => {
            item.style.display = item.dataset.menu?.toLowerCase().includes(term) ? "block" : "none";
        });
    });
    document.querySelectorAll(".menu-item[data-screen]").forEach((item) => {
        item.addEventListener("click", () => {
            const target = item.dataset.screen;
            if (target === "carga" ||
                target === "reporte" ||
                target === "exportacionIngreso" ||
                target === "exportacionSalida" ||
                target === "naviera" ||
                target === "reporteDevolucion" ||
                target === "catalogosSellos") {
                if (target !== "carga") {
                    isDispatchDialogOpen = false;
                }
                currentScreen = target;
                filteredSealRows = [...sealStockRows];
                reportPage = 1;
                applyCargaFilters();
                render();
            }
        });
    });
    document.querySelector("#exportCargaExcel")?.addEventListener("click", () => {
        const aoa = [
            ["Fecha", "Estado", "Codigo de Lote", "Naviera", "Patio", "Tipo Sello", "Lote", "Serie Desde", "Serie Hasta", "Texto posterior", "#Caja", "Bodega"],
            ...filteredLots.map((r) => [
                r.fechaRegistro,
                r.estado,
                r.codigoLote,
                r.naviera,
                r.patio,
                r.tipoSello,
                r.lote,
                r.secuenciaInicial,
                r.secuenciaFinal,
                r.textoPosterior || "",
                r.caja,
                r.bodega
            ])
        ];
        exportAoaToExcel(aoa, "reporte_carga_lotes.xlsx", "CargaLotes");
    });
    document.querySelector("#exportStockExcel")?.addEventListener("click", () => {
        const aoa = [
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
                "Dañado",
                "Observacion Inhabilitacion",
                "Usuario Inhabilitacion",
                "Comentarios"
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
                r.danado,
                r.observacionInhabilitacion || "",
                r.usuarioInhabilitacion || "",
                r.comentarios || ""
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
        const paintDevolucionDetalle = (id) => {
            const r = devolucionReportRows.find((x) => x.id === id);
            if (!r)
                return;
            const body = document.querySelector("#devolucionDetalleBody");
            if (!body)
                return;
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
          <p><strong>Contenedor:</strong> ${esc(r.contenedor)}</p>
          <p><strong>Fecha ingreso / salida:</strong> ${esc(r.fechaIngreso || "-")} / ${esc(r.fechaSalida || "-")}</p>
          <p><strong>Naviera:</strong> ${esc(r.naviera)} | <strong>Deposito:</strong> ${esc(r.deposito)}</p>
          <p><strong>Booking:</strong> ${esc(r.booking)} | <strong>Turno:</strong> ${esc(r.turno)} | <strong>Tipo contenedor:</strong> ${esc(r.tipoContenedor)}</p>
          <p><strong>Tipo sello:</strong> ${esc(r.tipoSello)} | <strong>Tipo mov.:</strong> ${esc(r.tipoMovimiento)} | <strong>Escenario:</strong> ${esc(r.escenario)}</p>
          <p><strong>Sello devuelto / nuevo:</strong> ${esc(r.selloDevuelto || "-")} / ${esc(r.selloNuevo)}</p>
          <p><strong>Caja devuelto / nuevo:</strong> ${esc(r.cajaSelloDevuelto || "-")} / ${esc(r.cajaSelloNuevo)}</p>
          <p><strong>Usuario:</strong> ${esc(r.usuarioIngreso)} | <strong>Inspector:</strong> ${esc(r.inspector)}</p>
          <p><strong>Regresa fisico:</strong> ${r.regresaSelloFisico ? "SI" : "NO"} | <strong>Sin entrega:</strong> ${esc(r.estadoSinEntregaFisica === "MISSING"
                ? "Missing"
                : r.estadoSinEntregaFisica === "COBRO_AL_CLIENTE"
                    ? "Cobro al cliente"
                    : "-")} | <strong>Estatus devuelto:</strong> ${esc(r.estatusSelloFisico === "OPERATIVO" ? "Operativo" : r.estatusSelloFisico === "DAÑADO" ? "Dañado" : "-")} | <strong>Reposicion:</strong> ${r.regresaSelloFisico ? (r.reposicion ? "SI" : "NO") : "-"} | <strong>Dañado (log):</strong> ${r.selloDanado ? "SI" : "NO"}</p>
          <p><strong>Motivo:</strong> ${esc(r.motivo)}</p>
          <p><strong>Comentario:</strong> ${esc(r.comentario || "-")}</p>
        </div>
        <div class="devolucion-detalle-fotos">${imgDev}${imgEnv}</div>
      `;
            document.querySelector("#devolucionDetalleDialog")?.showModal();
        };
        document.querySelectorAll("button[data-devolucion-detalle]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.devolucionDetalle;
                if (id)
                    paintDevolucionDetalle(id);
            });
        });
        document.querySelector("#closeDevolucionDetalle")?.addEventListener("click", () => {
            document.querySelector("#devolucionDetalleDialog")?.close();
        });
        return;
    }
    if (currentScreen === "catalogosSellos") {
        const addOne = (inputId, tipo) => {
            const v = (document.querySelector(`#${inputId}`)?.value || "").trim();
            if (!v) {
                alert("Escriba un nombre.");
                return;
            }
            catalogItems.push({ id: crypto.randomUUID(), tipo, nombre: v });
            const inp = document.querySelector(`#${inputId}`);
            if (inp)
                inp.value = "";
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
            const f = document.querySelector("#catFileMotivo")?.files?.[0];
            if (!f) {
                alert("Seleccione un archivo Excel.");
                return;
            }
            try {
                await importCatalogFromExcelFile(f, "MOTIVO");
                render();
            }
            catch {
                alert("No se pudo importar el Excel.");
            }
        });
        document.querySelector("#catImportInspector")?.addEventListener("click", async () => {
            const f = document.querySelector("#catFileInspector")?.files?.[0];
            if (!f) {
                alert("Seleccione un archivo Excel.");
                return;
            }
            try {
                await importCatalogFromExcelFile(f, "INSPECTOR_INTERNO");
                render();
            }
            catch {
                alert("No se pudo importar el Excel.");
            }
        });
        document.querySelector("#catImportUsuario")?.addEventListener("click", async () => {
            const f = document.querySelector("#catFileUsuario")?.files?.[0];
            if (!f) {
                alert("Seleccione un archivo Excel.");
                return;
            }
            try {
                await importCatalogFromExcelFile(f, "USUARIO_REGISTRA");
                render();
            }
            catch {
                alert("No se pudo importar el Excel.");
            }
        });
        document.querySelectorAll("button[data-cat-edit]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.catEdit;
                const row = catalogItems.find((c) => c.id === id);
                if (!row)
                    return;
                const nv = window.prompt("Nuevo nombre", row.nombre);
                if (nv == null)
                    return;
                const t = nv.trim();
                if (!t)
                    return;
                row.nombre = t;
                render();
            });
        });
        document.querySelectorAll("button[data-cat-del]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.catDel;
                const ix = catalogItems.findIndex((c) => c.id === id);
                if (ix >= 0)
                    catalogItems.splice(ix, 1);
                render();
            });
        });
        return;
    }
    if (currentScreen === "naviera") {
        const openNavieroEdit = (id) => {
            const row = navieroReportRows.find((x) => x.id === id);
            if (!row)
                return;
            const set = (sel, v) => {
                const el = document.querySelector(sel);
                if (el)
                    el.value = v;
            };
            set("#neRowId", row.id);
            const lbl = document.querySelector("#neContenedorLabel");
            if (lbl)
                lbl.textContent = row.contenedor;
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
            document.querySelector("#navieroEditDialog")?.showModal();
        };
        document.querySelectorAll("button[data-edit-naviero]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.editNaviero;
                if (id)
                    openNavieroEdit(id);
            });
        });
        document.querySelector("#closeNavieroEdit")?.addEventListener("click", () => {
            document.querySelector("#navieroEditDialog")?.close();
        });
        document.querySelector("#saveNavieroEdit")?.addEventListener("click", () => {
            const rowId = (document.querySelector("#neRowId")?.value || "").trim();
            const nv = navieroReportRows.find((x) => x.id === rowId);
            if (!nv)
                return;
            const g = (sel) => (document.querySelector(sel)?.value || "").trim();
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
            document.querySelector("#navieroEditDialog")?.close();
            render();
        });
        return;
    }
    if (currentScreen === "exportacionIngreso") {
        document.querySelector("#openExportTurnoDialog")?.addEventListener("click", () => {
            isExportTurnoDialogOpen = true;
            render();
        });
        document.querySelector("#openExportManualDialog")?.addEventListener("click", () => {
            if (manualExportSealRows.length === 0)
                manualExportSealRows = [createExportSealRow()];
            isExportManualDialogOpen = true;
            render();
        });
        document.querySelectorAll("button[data-delete-export-ingreso]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.deleteExportIngreso;
                const ix = exportIngresoRows.findIndex((r) => r.id === id);
                if (ix >= 0)
                    exportIngresoRows.splice(ix, 1);
                render();
            });
        });
    }
    if (currentScreen === "exportacionSalida") {
        document.querySelectorAll("button[data-delete-export-salida]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.deleteExportSalida;
                const ix = exportSalidaRows.findIndex((r) => r.id === id);
                if (ix >= 0)
                    exportSalidaRows.splice(ix, 1);
                render();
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
            exportNoAplicaSellosTurn = e.target.checked;
            render();
        });
        document.querySelector("#exportNoAplicaSellosManual")?.addEventListener("change", (e) => {
            exportNoAplicaSellosManual = e.target.checked;
            render();
        });
        document.querySelector("#exportNoAplicaServiciosManual")?.addEventListener("change", (e) => {
            exportNoAplicaServiciosManual = e.target.checked;
            render();
        });
        document.querySelector("#loadTurnData")?.addEventListener("click", () => {
            const code = (document.querySelector("#turnoCodeInput")?.value || "").trim();
            exportTurnCode = code;
            const codeNorm = code.trim().toUpperCase();
            const fixedNorm = fixedTurnData.turno.toUpperCase();
            const aliasTex = "TEX-12345667";
            if (codeNorm === fixedNorm || codeNorm === aliasTex) {
                exportTurnLoaded = fixedTurnData;
                if (exportSealRows.length === 0) {
                    exportSealRows = [createExportSealRow()];
                }
            }
            else {
                exportTurnLoaded = null;
                alert("TURNO_NOT_FOUND. Use TEX-1234567 o TEX-12345667");
            }
            render();
        });
        document.querySelector("#addExportSealRow")?.addEventListener("click", () => {
            exportSealRows.push(createExportSealRow());
            render();
        });
        document.querySelectorAll("button[data-remove-exp-row]").forEach((btn) => {
            btn.addEventListener("click", () => {
                exportSealRows = exportSealRows.filter((r) => r.id !== btn.dataset.removeExpRow);
                render();
            });
        });
        document.querySelectorAll("button[data-regenerate-exp-row]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const rowId = btn.dataset.regenerateExpRow;
                const row = exportSealRows.find((r) => r.id === rowId);
                if (!row || !isExportSealRandomTipo(row.tipoSello))
                    return;
                const used = row.randomRegenerateCount ?? 0;
                if (used >= 3)
                    return;
                row.randomRegenerateCount = used + 1;
                const ok = assignRandomLibreSeal(row, true);
                if (!ok) {
                    row.randomRegenerateCount = used;
                    alert("No hay otro sello LIBRE de ese tipo disponible.");
                }
                render();
            });
        });
        document.querySelectorAll("[data-exp-row]").forEach((el) => {
            el.addEventListener("change", () => {
                const rowId = el.getAttribute("data-exp-row");
                const field = el.getAttribute("data-field");
                const row = exportSealRows.find((r) => r.id === rowId);
                if (!row || !field)
                    return;
                const value = el.value.trim();
                if (field === "naviera") {
                    row.naviera = value;
                    row.tipoSello = "";
                    row.sello = "";
                    row.caja = "";
                    row.randomRegenerateCount = 0;
                }
                else if (field === "tipoSello") {
                    const allowed = getExportAllowedTiposForRow(row);
                    if (value && !allowed.includes(value)) {
                        row.tipoSello = "";
                        row.sello = "";
                        row.caja = "";
                        alert("El tipo de sello no corresponde a la naviera seleccionada o no tiene stock LIBRE.");
                        render();
                        return;
                    }
                    row.tipoSello = value;
                    row.randomRegenerateCount = 0;
                    if (isExportSealRandomTipo(row.tipoSello)) {
                        const ok = assignRandomLibreSeal(row, false);
                        if (!ok)
                            alert("No hay sellos LIBRE de ese tipo en stock.");
                    }
                    else {
                        row.sello = "";
                        row.caja = "";
                    }
                }
                else if (field === "sello") {
                    if (isExportSealRandomTipo(row.tipoSello))
                        return;
                    row.sello = value;
                    const stock = sealStockRows.find((s) => s.codigoSello === value &&
                        s.actividad === "LIBRE" &&
                        isSealAllowedForExportRowNaviera(s, row.naviera));
                    row.caja = stock ? String(stock.caja) : "";
                }
                render();
            });
        });
        document.querySelectorAll("[data-export-sello-autocomplete]").forEach((inp) => {
            const rowId = inp.getAttribute("data-exp-row");
            if (!rowId)
                return;
            const ul = document.querySelector(`ul[data-suggest-for="${rowId}"]`);
            if (!ul)
                return;
            const renderSuggestions = () => {
                const row = exportSealRows.find((r) => r.id === rowId);
                if (!row || isExportSealRandomTipo(row.tipoSello)) {
                    ul.hidden = true;
                    return;
                }
                const q = inp.value.trim().toLowerCase();
                const opts = getExportAutocompleteOptions(rowId);
                const filtered = !q
                    ? opts.slice(0, 50)
                    : opts.filter((s) => s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)).slice(0, 50);
                ul.innerHTML = filtered
                    .map((s) => `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`)
                    .join("");
                ul.hidden = filtered.length === 0;
            };
            ul.addEventListener("mousedown", (e) => {
                const li = e.target.closest("li[data-code]");
                if (!li || !ul.contains(li))
                    return;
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
            const obs = (document.querySelector("#exportTurnObservaciones")?.value ?? "").trim();
            const prod = (document.querySelector("#exportTurnProducto")?.value ?? "").trim();
            const comod = (document.querySelector("#exportTurnComodity")?.value ?? "").trim();
            exportTurnLoaded.observacionesIngreso = obs;
            exportTurnLoaded.producto = prod;
            exportTurnLoaded.comodity = comod;
            const turnoData = exportTurnLoaded;
            let exportRowsCompletas = [];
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
                const nvRow = {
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
        document.querySelectorAll("button[data-remove-mexp-seal-row]").forEach((btn) => {
            btn.addEventListener("click", () => {
                captureManualExportDraftFromDom();
                const id = btn.dataset.removeMexpSealRow;
                manualExportSealRows = manualExportSealRows.filter((r) => r.id !== id);
                if (manualExportSealRows.length === 0)
                    manualExportSealRows = [createExportSealRow()];
                render();
            });
        });
        document.querySelectorAll("button[data-mexp-regenerate-row]").forEach((btn) => {
            btn.addEventListener("click", () => {
                captureManualExportDraftFromDom();
                const rowId = btn.dataset.mexpRegenerateRow;
                const row = manualExportSealRows.find((r) => r.id === rowId);
                if (!row || !isExportSealRandomTipo(row.tipoSello))
                    return;
                const used = row.randomRegenerateCount ?? 0;
                if (used >= 3)
                    return;
                row.randomRegenerateCount = used + 1;
                const ok = assignRandomLibreSeal(row, true, manualExportSealRows);
                if (!ok) {
                    row.randomRegenerateCount = used;
                    alert("No hay otro sello LIBRE de ese tipo disponible.");
                }
                render();
            });
        });
        document.querySelectorAll("[data-mexp-row]").forEach((el) => {
            el.addEventListener("change", () => {
                captureManualExportDraftFromDom();
                const rowId = el.getAttribute("data-mexp-row");
                const field = el.getAttribute("data-mfield");
                const row = manualExportSealRows.find((r) => r.id === rowId);
                if (!row || !field)
                    return;
                const value = el.value.trim();
                if (field === "naviera") {
                    row.naviera = value;
                    row.tipoSello = "";
                    row.sello = "";
                    row.caja = "";
                    row.randomRegenerateCount = 0;
                }
                else if (field === "tipoSello") {
                    const allowed = getExportAllowedTiposForRow(row);
                    if (value && !allowed.includes(value)) {
                        row.tipoSello = "";
                        row.sello = "";
                        row.caja = "";
                        alert("El tipo de sello no corresponde a la naviera seleccionada o no tiene stock LIBRE.");
                        render();
                        return;
                    }
                    row.tipoSello = value;
                    row.randomRegenerateCount = 0;
                    if (isExportSealRandomTipo(row.tipoSello)) {
                        const ok = assignRandomLibreSeal(row, false, manualExportSealRows);
                        if (!ok)
                            alert("No hay sellos LIBRE de ese tipo en stock.");
                    }
                    else {
                        row.sello = "";
                        row.caja = "";
                    }
                }
                else if (field === "sello") {
                    if (isExportSealRandomTipo(row.tipoSello))
                        return;
                    row.sello = value;
                    const stock = sealStockRows.find((s) => s.codigoSello === value &&
                        s.actividad === "LIBRE" &&
                        isSealAllowedForExportRowNaviera(s, row.naviera));
                    row.caja = stock ? String(stock.caja) : "";
                }
                render();
            });
        });
        document.querySelectorAll("[data-mexport-sello-autocomplete]").forEach((inp) => {
            const rowId = inp.getAttribute("data-mexp-row");
            if (!rowId)
                return;
            const ul = document.querySelector(`ul[data-mexp-suggest-for="${rowId}"]`);
            if (!ul)
                return;
            const renderSuggestions = () => {
                const row = manualExportSealRows.find((r) => r.id === rowId);
                if (!row || isExportSealRandomTipo(row.tipoSello)) {
                    ul.hidden = true;
                    return;
                }
                const q = inp.value.trim().toLowerCase();
                const opts = getExportAutocompleteOptions(rowId, manualExportSealRows);
                const filtered = !q
                    ? opts.slice(0, 50)
                    : opts.filter((s) => s.codigoSello.toLowerCase().includes(q) || String(s.caja).toLowerCase().includes(q)).slice(0, 50);
                ul.innerHTML = filtered
                    .map((s) => `<li data-code="${s.codigoSello}" data-caja="${s.caja}">${s.codigoSello} <span class="suggest-meta">(caja ${s.caja})</span></li>`)
                    .join("");
                ul.hidden = filtered.length === 0;
            };
            ul.addEventListener("mousedown", (e) => {
                const li = e.target.closest("li[data-code]");
                if (!li || !ul.contains(li))
                    return;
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
        document.querySelectorAll("button[data-remove-mexp-svc-row]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const id = btn.dataset.removeMexpSvcRow;
                manualExportServiceRows = manualExportServiceRows.filter((r) => r.id !== id);
                render();
            });
        });
        document.querySelectorAll("[data-mexp-svc-row]").forEach((inp) => {
            inp.addEventListener("change", () => {
                const id = inp.getAttribute("data-mexp-svc-row");
                const field = inp.getAttribute("data-mfield");
                const row = manualExportServiceRows.find((r) => r.id === id);
                if (!row || field !== "nombre")
                    return;
                row.nombreServicio = inp.value.trim();
                render();
            });
        });
        document.querySelector("#exportManualDialog")?.addEventListener("input", () => {
            captureManualExportDraftFromDom();
        });
        document.querySelector("#exportManualDialog")?.addEventListener("change", (e) => {
            const t = e.target.id || "";
            if (t.startsWith("mexp"))
                captureManualExportDraftFromDom();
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
            let manualSealOk = [];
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
                const nvRow = {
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
        if (isManualDialogOpen) {
            document.querySelector("#manualRegisterDialog")?.showModal();
        }
        if (isDevolucionDialogOpen) {
            document.querySelector("#devolucionRechazoDialog")?.showModal();
            bindDevolucionDialogEvents();
        }
        const closeDevolucionWizard = () => {
            devolucionDialogAbort?.abort();
            devolucionDialogAbort = null;
            isDevolucionDialogOpen = false;
            devolucionTipoMov = "";
            devolucionNuevoRandomRegens = 0;
            document.querySelector("#devolucionRechazoDialog")?.close();
        };
        document.querySelector("#openDevolucionRechazo")?.addEventListener("click", () => {
            isDevolucionDialogOpen = true;
            devolucionTipoMov = "";
            devolucionNuevoRandomRegens = 0;
            render();
        });
        document.querySelector("#devPickRechazo")?.addEventListener("click", () => {
            devolucionTipoMov = "RECHAZO";
            render();
        });
        document.querySelector("#devPickDevolucion")?.addEventListener("click", () => {
            devolucionTipoMov = "DEVOLUCION";
            render();
        });
        document.querySelector("#devPickRepInterna")?.addEventListener("click", () => {
            devolucionTipoMov = "REP_INTERNA";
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
            const tipo = (document.querySelector("#devTipoSello")?.value || "").trim();
            const oldCode = (document.querySelector("#devSelloUsado")?.value || "").trim();
            const oldSealRow = sealStockRows.find((s) => s.codigoSello === oldCode);
            if (!isDevolucionRandomTipo(tipo))
                return;
            if (devolucionNuevoRandomRegens >= 3)
                return;
            devolucionNuevoRandomRegens += 1;
            const currentNew = (document.querySelector("#devSelloNuevoCodigo")?.value || "").trim();
            const exclude = new Set([oldCode, currentNew].filter(Boolean));
            let pick = pickRandomLibreByTipoMatchNaviera(tipo, exclude, oldSealRow?.naviera || "");
            if (!pick)
                pick = pickRandomLibreByTipoMatchNaviera(tipo, new Set(oldCode ? [oldCode] : []), oldSealRow?.naviera || "");
            const inputReadonly = document.querySelector("#devSelloNuevoCodigo");
            const cajaH = document.querySelector("#devSelloNuevoCajaHidden");
            const btnRegen = document.querySelector("#devRegenerarNuevo");
            if (!pick) {
                devolucionNuevoRandomRegens -= 1;
                alert("No hay otro sello LIBRE de ese tipo.");
                return;
            }
            if (inputReadonly)
                inputReadonly.value = pick.codigoSello;
            if (cajaH)
                cajaH.value = String(pick.caja);
            if (btnRegen)
                btnRegen.disabled = devolucionNuevoRandomRegens >= 3;
        });
        document.querySelector("#confirmDevolucionRechazo")?.addEventListener("click", async () => {
            const tipoMov = (document.querySelector("#devTipoMovHidden")?.value || "");
            const contenedor = (document.querySelector("#devContenedor")?.value || "").trim();
            const naviera = (document.querySelector("#devNaviera")?.value || "").trim();
            const codigoUsado = (document.querySelector("#devSelloUsado")?.value || "").trim();
            if (!tipoMov || !["RECHAZO", "DEVOLUCION", "REP_INTERNA"].includes(tipoMov)) {
                alert("Seleccione el tipo de movimiento.");
                return;
            }
            if (tipoMov === "REP_INTERNA") {
                const estado = (document.querySelector("#devRepIntEstado")?.value || "").trim();
                const motivo = (document.querySelector("#devMotivoRepInterna")?.value || "").trim();
                const usuario = (document.querySelector("#devUsuarioRepInterna")?.value || "").trim();
                const obs = (document.querySelector("#devObsRepInterna")?.value || "").trim();
                const fileRep = document.querySelector("#devFotoRepInterna")?.files?.[0];
                if (!estado || !contenedor || !motivo || !usuario || !codigoUsado) {
                    alert("Complete estado (cerrado/abierto), contenedor, sello, motivo y usuario.");
                    return;
                }
                const oldSeal = sealStockRows.find((s) => s.codigoSello === codigoUsado);
                if (!oldSeal || oldSeal.actividad !== "USADO") {
                    alert("El sello debe existir en stock en actividad USADO.");
                    return;
                }
                let repDataUrl;
                if (fileRep) {
                    try {
                        repDataUrl = await readFileAsDataUrl(fileRep);
                    }
                    catch {
                        alert("No se pudo leer la evidencia.");
                        return;
                    }
                }
                const nvM = navieroUltimoPorContenedor(contenedor);
                const today = new Date().toISOString().slice(0, 10);
                appendStockComment(oldSeal, `Rep. interna (${estado}): ${motivo}`);
                if (obs)
                    appendStockComment(oldSeal, obs);
                oldSeal.actividad = "LIBRE";
                oldSeal.danado = "NO";
                oldSeal.inhabilitado = false;
                oldSeal.observacionInhabilitacion = "";
                oldSeal.usuarioInhabilitacion = "";
                if (obs)
                    oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${obs}` : obs;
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
                    repInternaEstado: estado
                });
                filteredSealRows = [...sealStockRows];
                closeDevolucionWizard();
                alert("REP_INTERNA_REGISTRADA");
                render();
                return;
            }
            if (tipoMov === "RECHAZO") {
                const motivo = (document.querySelector("#devMotivoRechazo")?.value || "").trim();
                const usuario = (document.querySelector("#devUsuarioRechazo")?.value || "").trim();
                const reqRep = (document.querySelector("#devRechazoReposicion")?.value || "NO") === "SI";
                const bookingPick = (document.querySelector("#devRechazoBooking")?.value || "").trim();
                const nuevoCod = (document.querySelector("#devRechazoSelloNuevoCodigoHidden")?.value || "").trim();
                const fileNuevo = document.querySelector("#devFotoRechazoNuevo")?.files?.[0];
                if (!contenedor || !codigoUsado || !motivo || !usuario) {
                    alert("Complete contenedor, sello, motivo y usuario.");
                    return;
                }
                const oldSeal = sealStockRows.find((s) => s.codigoSello === codigoUsado && s.actividad === "USADO");
                if (!oldSeal) {
                    alert("Sello USADO no encontrado en stock.");
                    return;
                }
                let evidenciaNuevo;
                let fotoEnv = "";
                let nuevoCaja = "";
                let newSeal;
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
                    }
                    catch {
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
                    requiereReposicionRechazo: reqRep
                });
                filteredSealRows = [...sealStockRows];
                closeDevolucionWizard();
                alert("RECHAZO_REGISTRADO");
                render();
                return;
            }
            const regresaFisico = (document.querySelector("#devRegresaFisico")?.value || "NO") === "SI";
            const estatusFisico = (document.querySelector("#devEstatus")?.value || "").trim();
            const estadoSinEntrega = regresaFisico
                ? ""
                : (document.querySelector("#devEstadoSinEntrega")?.value || "MISSING").trim();
            const reposicion = (document.querySelector("#devReposicion")?.value || "NO") === "SI";
            const tipoSello = (document.querySelector("#devTipoSello")?.value || "").trim();
            const motivo = (document.querySelector("#devMotivoDevolucion")?.value || "").trim();
            const usuario = (document.querySelector("#devUsuarioDevolucion")?.value || "").trim();
            const observaciones = (document.querySelector("#devObservacionesDevolucion")?.value || "").trim();
            const inspSi = (document.querySelector("#devInspectorInternoSi")?.value || "NO") === "SI";
            const inspNombre = (document.querySelector("#devInspectorInternoNombre")?.value || "").trim();
            const inspManual = (document.querySelector("#devInspectorNombreManual")?.value || "").trim();
            const inspector = inspSi && inspNombre
                ? `Inspector interno: ${inspNombre}`
                : !inspSi && inspManual
                    ? `Inspector: ${inspManual}`
                    : "";
            const fileDev = document.querySelector("#devFotoDevuelto")?.files?.[0];
            const fileEnv = document.querySelector("#devFotoEnviado")?.files?.[0];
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
            const turnIdSel = (document.querySelector("#devTurnoExport")?.value || "").trim();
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
            let newSeal;
            if (reposicion && regresaFisico) {
                if (isDevolucionRandomTipo(tipoSello)) {
                    nuevoCodigo = (document.querySelector("#devSelloNuevoCodigo")?.value || "").trim();
                    nuevoCaja = (document.querySelector("#devSelloNuevoCajaHidden")?.value || "").trim();
                }
                else {
                    nuevoCodigo = (document.querySelector("#devSelloNuevoManual")?.value || "").trim();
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
            let evidenciaDevueltoDataUrl;
            let evidenciaEnviadoDataUrl;
            try {
                if (fileDev)
                    evidenciaDevueltoDataUrl = await readFileAsDataUrl(fileDev);
                if (fileEnv)
                    evidenciaEnviadoDataUrl = await readFileAsDataUrl(fileEnv);
            }
            catch {
                alert("No se pudieron leer las imagenes de evidencia.");
                return;
            }
            const today = new Date().toISOString().slice(0, 10);
            const comentarioFull = observaciones;
            const logLine = `${tipoMov} ${motivo}. ${inspector}.`;
            appendStockComment(oldSeal, logLine);
            if (comentarioFull)
                appendStockComment(oldSeal, comentarioFull);
            if (!regresaFisico && estadoSinEntrega) {
                appendStockComment(oldSeal, estadoSinEntrega === "MISSING" ? "Estado sin entrega: MISSING" : "Estado sin entrega: Cobro al cliente");
            }
            if (!regresaFisico) {
                oldSeal.actividad = "ROTO";
                oldSeal.danado = "SI";
                oldSeal.inhabilitado = true;
                oldSeal.observacionInhabilitacion = `Devolución (no regresa): ${motivo}`;
                oldSeal.usuarioInhabilitacion = usuario;
                if (comentarioFull)
                    oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${comentarioFull}` : comentarioFull;
            }
            else if (reposicion) {
                oldSeal.actividad = "REPOSICION";
                oldSeal.danado = estatusFisico === "DAÑADO" ? "SI" : "NO";
                if (estatusFisico === "DAÑADO") {
                    oldSeal.inhabilitado = true;
                    oldSeal.observacionInhabilitacion = "Devuelto pero Roto";
                    oldSeal.usuarioInhabilitacion = usuario;
                }
                else {
                    oldSeal.inhabilitado = false;
                    oldSeal.observacionInhabilitacion = "";
                    oldSeal.usuarioInhabilitacion = "";
                }
            }
            else if (estatusFisico === "DAÑADO") {
                oldSeal.actividad = "ROTO";
                oldSeal.danado = "SI";
                oldSeal.inhabilitado = true;
                oldSeal.observacionInhabilitacion = `Devolución: ${motivo}`;
                oldSeal.usuarioInhabilitacion = usuario;
                oldSeal.contenedor = "";
                oldSeal.booking = "";
                oldSeal.fechaDespachoContenedor = "";
                if (comentarioFull)
                    oldSeal.comentarios = oldSeal.comentarios ? `${oldSeal.comentarios} | ${comentarioFull}` : comentarioFull;
            }
            else {
                oldSeal.actividad = "LIBRE";
                oldSeal.danado = "NO";
                oldSeal.inhabilitado = false;
                oldSeal.observacionInhabilitacion = "";
                oldSeal.usuarioInhabilitacion = "";
                oldSeal.contenedor = "";
                oldSeal.booking = "";
                oldSeal.fechaDespachoContenedor = "";
                appendStockComment(oldSeal, "Devolución operativo → LIBRE");
                if (comentarioFull)
                    appendStockComment(oldSeal, comentarioFull);
            }
            const ingFromTurn = turnIdSel ? exportIngresoRows.find((r) => r.id === turnIdSel) : undefined;
            const nvFromTurn = ingFromTurn &&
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
                if (comentarioFull)
                    appendStockComment(newSeal, comentarioFull);
                if (regresaFisico && reposicion)
                    appendStockComment(newSeal, "Reposicion: SI");
            }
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
                inspectorInternoNombre: inspNombre
            });
            if (nvMatch) {
                nvMatch.selloDevuelto = nvMatch.selloDevuelto ? `${nvMatch.selloDevuelto}; ${codigoUsado}` : codigoUsado;
                nvMatch.selloNuevo = nuevoCodigo || nvMatch.selloNuevo;
                if (nuevoCodigo && tipoSello)
                    swapNavieroSealInRow(nvMatch, tipoSello, codigoUsado, nuevoCodigo);
                const obs = `${tipoMov}: ${motivo}`;
                nvMatch.observaciones = nvMatch.observaciones ? `${nvMatch.observaciones} | ${obs}` : obs;
            }
            filteredSealRows = [...sealStockRows];
            closeDevolucionWizard();
            alert("DEVOLUCION_RECHAZO_REGISTRADO");
            render();
        });
        document.querySelector("#openManualRegister")?.addEventListener("click", () => {
            isManualDialogOpen = true;
            document.querySelector("#manualRegisterDialog")?.showModal();
        });
        document.querySelector("#closeManualRegister")?.addEventListener("click", () => {
            isManualDialogOpen = false;
            document.querySelector("#manualRegisterDialog")?.close();
        });
        document.querySelector("#saveManualRegister")?.addEventListener("click", () => {
            const naviera = (document.querySelector("#manualNaviera")?.value || "").trim();
            const patio = (document.querySelector("#manualPatio")?.value || "").trim();
            const tipoSello = (document.querySelector("#manualTipoSello")?.value || "").trim();
            const codigo = (document.querySelector("#manualCodigo")?.value || "").trim();
            const caja = Number((document.querySelector("#manualCaja")?.value || "0").trim());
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
            document.querySelector("#manualRegisterDialog")?.close();
            render();
        });
        document.querySelector("#applyReportFilter")?.addEventListener("click", () => {
            const naviera = (document.querySelector("#rfNaviera")?.value || "").trim().toLowerCase();
            const tipoSello = (document.querySelector("#rfTipoSello")?.value || "").trim().toLowerCase();
            const patio = (document.querySelector("#rfPatio")?.value || "").trim().toLowerCase();
            const codigo = (document.querySelector("#rfCodigo")?.value || "").trim().toLowerCase();
            const actividad = (document.querySelector("#rfActividad")?.value || "").trim();
            const danado = (document.querySelector("#rfDanado")?.value || "").trim();
            filteredSealRows = sealStockRows.filter((row) => {
                const navieraOk = naviera ? row.naviera.toLowerCase().includes(naviera) : true;
                const tipoOk = tipoSello ? row.tipoSello.toLowerCase().includes(tipoSello) : true;
                const patioOk = patio ? row.patio.toLowerCase().includes(patio) : true;
                const codigoOk = codigo ? row.codigoSello.toLowerCase().includes(codigo) : true;
                const actividadOk = actividad ? row.actividad === actividad : true;
                const danadoOk = danado ? row.danado === danado : true;
                return navieraOk && tipoOk && patioOk && codigoOk && actividadOk && danadoOk;
            });
            reportPage = 1;
            render();
        });
        document.querySelectorAll("button[data-inhabilitar]").forEach((btn) => {
            btn.addEventListener("click", () => {
                const row = sealStockRows.find((r) => r.id === btn.dataset.inhabilitar);
                if (!row || row.danado !== "SI" || row.inhabilitado)
                    return;
                const obs = prompt("Observacion de inhabilitacion:");
                const user = prompt("Usuario que inhabilita:");
                if (!obs || !user) {
                    alert("OBSERVACION_Y_USUARIO_REQUERIDOS");
                    return;
                }
                row.inhabilitado = true;
                row.observacionInhabilitacion = obs;
                row.usuarioInhabilitacion = user;
                filteredSealRows = [...sealStockRows];
                render();
            });
        });
        document.querySelectorAll("select[data-danado]").forEach((sel) => {
            sel.addEventListener("change", () => {
                const row = sealStockRows.find((r) => r.id === sel.dataset.danado);
                if (!row)
                    return;
                row.danado = sel.value === "SI" ? "SI" : "NO";
                if (row.danado === "SI") {
                    row.actividad = "ROTO";
                }
                if (row.danado === "NO") {
                    row.actividad = row.actividad === "ROTO" ? "LIBRE" : row.actividad;
                    row.inhabilitado = false;
                    row.observacionInhabilitacion = "";
                    row.usuarioInhabilitacion = "";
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
        document.querySelectorAll("button[data-report-page]").forEach((btn) => {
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
        document.querySelector("#warehouseDialog")?.showModal();
    }
    document.querySelector("#downloadTemplate")?.addEventListener("click", () => {
        downloadTemplateExcel();
    });
    document.querySelector("#applyFilter")?.addEventListener("click", () => {
        cargaFilterState = {
            desde: (document.querySelector("#fDesde")?.value || "").trim(),
            hasta: (document.querySelector("#fHasta")?.value || "").trim(),
            naviera: (document.querySelector("#fNaviera")?.value || "").trim(),
            tipoPatio: (document.querySelector("#fTipoPatio")?.value || "").trim(),
            tipoSello: (document.querySelector("#fTipoSello")?.value || "").trim(),
            estado: (document.querySelector("#fEstado")?.value || "").trim()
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
    document.querySelectorAll("button[data-carga-page]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const target = Number(btn.dataset.cargaPage);
            if (!Number.isNaN(target)) {
                cargaPage = target;
                render();
            }
        });
    });
    document.querySelector("#selectAllLots")?.addEventListener("change", (ev) => {
        const checked = ev.target.checked;
        if (checked) {
            filteredLots.forEach((r) => selectedLotIds.add(r.id));
        }
        else {
            filteredLots.forEach((r) => selectedLotIds.delete(r.id));
        }
        render();
    });
    document.querySelectorAll("input[name='selectedLot']").forEach((check) => {
        check.addEventListener("change", () => {
            if (check.checked) {
                selectedLotIds.add(check.value);
            }
            else {
                selectedLotIds.delete(check.value);
            }
            render();
        });
    });
    const dialog = document.querySelector("#importDialog");
    document.querySelector("#openImport")?.addEventListener("click", () => {
        const input = document.querySelector("#excelUpload");
        input?.click();
    });
    document.querySelector("#excelUpload")?.addEventListener("change", async (ev) => {
        const file = ev.target.files?.[0];
        if (!file)
            return;
        try {
            previewRows = await readExcelFile(file);
            previewSourceFileName = file.name;
            render();
            document.querySelector("#importDialog")?.showModal();
        }
        catch (error) {
            const message = error instanceof Error ? error.message : "IMPORT_ERROR";
            alert(message);
        }
        finally {
            ev.target.value = "";
        }
    });
    document.querySelector("#closeImport")?.addEventListener("click", () => dialog?.close());
    document.querySelectorAll("input[data-pi]").forEach((input) => {
        input.addEventListener("change", () => {
            const i = Number(input.dataset.pi);
            const field = input.dataset.field;
            previewRows[i][field] = input.value;
        });
    });
    document.querySelectorAll("button[data-remove-preview]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const idx = Number(btn.dataset.removePreview);
            previewRows.splice(idx, 1);
            render();
            document.querySelector("#importDialog")?.showModal();
        });
    });
    document.querySelector("#confirmImport")?.addEventListener("click", () => {
        const invalid = previewRows.some((r) => !r.naviera || !r.patio || !r.tipoSello || !r.lote || !r.secuenciaInicial || !r.secuenciaFinal || !isSerieRangeValid(r.secuenciaInicial, r.secuenciaFinal));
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
    document.querySelectorAll("button[data-edit]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const row = lots.find((r) => r.id === btn.dataset.edit);
            if (!row)
                return;
            if (row.estado === "DESPACHADO")
                return;
            editingLotId = row.id;
            render();
            document.querySelector("#editDialog")?.showModal();
        });
    });
    document.querySelector("#cancelEdit")?.addEventListener("click", () => {
        editingLotId = null;
        document.querySelector("#editDialog")?.close();
        render();
    });
    document.querySelector("#saveEdit")?.addEventListener("click", () => {
        if (!editingLotId)
            return;
        const row = lots.find((r) => r.id === editingLotId);
        if (!row)
            return;
        const lote = (document.querySelector("#editLote")?.value || "").trim();
        const nextIni = (document.querySelector("#editSecuenciaInicial")?.value || "").trim();
        const nextFin = (document.querySelector("#editSecuenciaFinal")?.value || "").trim();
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
        document.querySelector("#editDialog")?.close();
        render();
    });
    document.querySelectorAll("button[data-delete]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const row = lots.find((r) => r.id === btn.dataset.delete);
            if (!row)
                return;
            if (row.estado === "DESPACHADO") {
                const toRemove = sealStockRows.filter((s) => s.sourceCodigoLote === row.codigoLote);
                if (toRemove.length > 0 &&
                    !confirm(`Eliminar lote DESPACHADO y ${toRemove.length} registro(s) de sellos asociados en el reporte de stock?`)) {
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
        document.querySelector("#warehouseDialog")?.showModal();
    });
    document.querySelector("#closeWarehouse")?.addEventListener("click", () => {
        isWarehouseDialogOpen = false;
        document.querySelector("#warehouseDialog")?.close();
        render();
    });
    document.querySelector("#confirmWarehouse")?.addEventListener("click", () => {
        const selectedRows = lots.filter((r) => selectedLotIds.has(r.id));
        const destino = (document.querySelector("#warehousePatioDestino")?.value || "").trim();
        if (!destino || selectedRows.some((row) => normalizePatioKey(row.patio) === normalizePatioKey(destino))) {
            alert("INVALID_TRANSFER");
            return;
        }
        selectedRows.forEach((row) => {
            row.patio = destino;
            row.bodega = destino;
        });
        applyCargaFilters();
        clampCargaPage();
        isWarehouseDialogOpen = false;
        alert("TRANSFER_SUCCESS");
        render();
    });
    document.querySelector("#dispatchLot")?.addEventListener("click", () => {
        const selectedRows = lots.filter((r) => selectedLotIds.has(r.id) && r.estado === "DISPONIBLE");
        if (selectedRows.length > 0) {
            dispatchRows = selectedRows.map((lot) => createDispatchRowFromLot(lot));
        }
        else if (dispatchRows.length === 0) {
            dispatchRows = [createDispatchRow()];
        }
        isDispatchDialogOpen = true;
        render();
    });
    document.querySelector("#closeDispatch")?.addEventListener("click", () => {
        isDispatchDialogOpen = false;
        document.querySelector("#dispatchDialog")?.close();
        render();
    });
    document.querySelector("#addDispatchRow")?.addEventListener("click", () => {
        dispatchRows.push(createDispatchRow());
        isDispatchDialogOpen = true;
        render();
    });
    document.querySelectorAll("button[data-remove-dispatch]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const idx = Number(btn.dataset.removeDispatch);
            dispatchRows.splice(idx, 1);
            isDispatchDialogOpen = true;
            render();
        });
    });
    document.querySelectorAll("button[data-unique]").forEach((btn) => {
        btn.addEventListener("click", () => {
            const idx = Number(btn.dataset.unique);
            const row = dispatchRows[idx];
            if (!row.codigoLote) {
                alert("Seleccione el codigo de lote primero.");
                return;
            }
            alert(`Codigos unicos habilitados para lote ${row.codigoLote}.`);
        });
    });
    document.querySelectorAll("select[data-dispatch-index]").forEach((select) => {
        select.addEventListener("change", () => {
            const idx = Number(select.dataset.dispatchIndex);
            const field = select.dataset.field;
            const row = dispatchRows[idx];
            row[field] = select.value;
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
        if (dispatchRows.some((r) => !r.tipoSello ||
            !r.caja ||
            !r.codigoLote ||
            !r.despachadoA ||
            !r.solicitadoPor ||
            !r.naviera ||
            !r.depositoDestino ||
            !r.secuenciaInicial ||
            !r.secuenciaFinal)) {
            return;
        }
        dispatchRows.forEach((row) => {
            const lot = lots.find((l) => l.codigoLote === row.codigoLote && l.estado === "DISPONIBLE");
            if (lot) {
                lot.estado = "DESPACHADO";
                lot.bodega = `Despachado a ${row.despachadoA}`;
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
        document.querySelector("#dispatchDialog")?.close();
        alert("DISPATCH_SUCCESS: codigos de sellos generados automaticamente y disponibles en reporte.");
        render();
    });
}
render();
