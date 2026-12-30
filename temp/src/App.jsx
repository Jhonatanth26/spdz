import React, { useState, useMemo, useEffect, useRef } from "react";
import Papa from "papaparse";
import * as XLSX from "xlsx";
import { useAuth } from "./hooks/useAuth";
import { useSupabaseTable } from "./hooks/useSupabaseTable";
import { useSolicitudes } from "./hooks/useSolicitudes";
import { useNotificaciones } from "./hooks/useNotificaciones";
import { subirArchivo, obtenerUrlFirmada, archivoDentroDelLimite, TAMANO_MAXIMO_MB, subirArchivoPublico, subirBytes } from "./lib/storage";
import { obtenerTasaCambioCOP } from "./lib/tasaCambio";
import { firmarPDF } from "./lib/firmarPdf";
import { generarOrdenServicioPDF } from "./lib/generarOrdenServicio";
import { generarEvaluacionPDF } from "./lib/generarEvaluacionPDF";
import { unificarArchivosPDF, generarResumenSolicitudPDF } from "./lib/unificarArchivos";
import { COLUMNAS_EMPLEADOS, validarEmpleados, importarEmpleadosEnLotes } from "./lib/importarEmpleados";
import { PALETAS, TEMA_ORIGINAL, aplicarTema, sanitizarTema, soportaTema, leerOriginal, estiloDocumento, generarEscala, parametrosDe } from "./lib/tema";
import { filasExportarAreas, filasDirectoresValidos, filasInstruccionesAreas, validarAreas, registrosParaGuardarAreas } from "./lib/areasExcel";
import { enviarCorreo as enviarCorreoBase } from "./lib/correo";
// correos de solicitudes con prioridad ALTA: asunto y encabezado con alerta especial (se reconoce la solicitud por su folio SOL-####)
let FOLIOS_PRIORIDAD_ALTA = new Set();
const registrarPrioridadAlta = (lista) => { FOLIOS_PRIORIDAD_ALTA = new Set((lista || []).filter((x) => x.prioridad === "Alto").map((x) => x.folio)); };
const marcarPrioridadAlta = (folio, alta) => { if (!folio) return; if (alta) FOLIOS_PRIORIDAD_ALTA.add(folio); else FOLIOS_PRIORIDAD_ALTA.delete(folio); };
const enviarCorreo = (para, asunto, html, ...resto) => {
  const folio = (String(asunto || "").match(/SOL-\d+/) || (typeof html === "string" ? html.match(/SOL-\d+/) : null) || [])[0];
  if (folio && FOLIOS_PRIORIDAD_ALTA.has(folio) && typeof html === "string") {
    const banner = '<div style="background:#dc2626;color:#ffffff;padding:12px 16px;font:bold 15px Arial,sans-serif;text-align:center;letter-spacing:.5px">🔴 PRIORIDAD ALTA — ATENCIÓN URGENTE</div>';
    const conBanner = /<body[^>]*>/i.test(html) ? html.replace(/(<body[^>]*>)/i, "$1" + banner) : banner + html;
    return enviarCorreoBase(para, `🔴 URGENTE · PRIORIDAD ALTA — ${asunto}`, conBanner, ...resto);
  }
  return enviarCorreoBase(para, asunto, html, ...resto);
};
import { MANUALES, MANUALES_ACTUALIZADOS } from "./lib/manualesData";
import LoginReal from "./LoginReal";
import { LOGO_FULL } from "./lib/logo"; // (ya no se usa en el menú; se deja por si otras pantallas lo necesitan)

// colores claros del menú: los mismos de las bolitas del logo
const TONOS_MENU = {
  compras: { activo: "bg-[#F1EEC4] text-[#5A5300] shadow-[inset_3px_0_0_#6F6700]", chip: "bg-[#F1EEC4] text-[#5A5300]", barra: "bg-[#6F6700]", punto: "#6F6700" },
  autoridades: { activo: "bg-[#D9F0E3] text-[#1F6B43] shadow-[inset_3px_0_0_#2E8B57]", chip: "bg-[#D9F0E3] text-[#1F6B43]", barra: "bg-[#2E8B57]", punto: "#2E8B57" },
  ayuda: { activo: "bg-[#E3ECF7] text-[#1F4E86] shadow-[inset_3px_0_0_#2F6FDE]", chip: "bg-[#E3ECF7] text-[#1F4E86]", barra: "bg-[#2F6FDE]", punto: "#2F6FDE" },
  contratos: { activo: "bg-[#EDE4F7] text-[#5B2A8C] shadow-[inset_3px_0_0_#7B3FBF]", chip: "bg-[#EDE4F7] text-[#5B2A8C]", barra: "bg-[#7B3FBF]", punto: "#7B3FBF" },
  proyectos: { activo: "bg-[#FBEEC3] text-[#7A5600] shadow-[inset_3px_0_0_#E0A100]", chip: "bg-[#FBEEC3] text-[#7A5600]", barra: "bg-[#E0A100]", punto: "#E0A100" },
};

// Ícono de Seguimiento: lupa con una línea de avance dentro
const IconoSeguimiento = ({ size = 16, className, strokeWidth = 2 }) => (
  <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth={strokeWidth} strokeLinecap="round" strokeLinejoin="round" className={className} aria-hidden="true">
    <circle cx="10.5" cy="10.5" r="7" />
    <path d="M15.6 15.6 21 21" strokeWidth={strokeWidth + 0.6} />
    <path d="M7 12.6 9.4 10l1.9 1.6L14 8.3" />
    <path d="M12 8.3h2v2" />
  </svg>
);

// Logo Gestión CAP (Compras · Autoridades · Proyectos)
const LogoCAP = ({ className }) => (
  <svg role="img" aria-label="Gestión CAP" viewBox="0 0 340 96" className={className} fontFamily="Inter, Arial, sans-serif">
    <g style={{ mixBlendMode: "multiply" }}>
      <circle cx="46" cy="32" r="24" fill="#6F6700" opacity=".88" /><circle cx="30" cy="62" r="24" fill="#2E8B57" opacity=".88" /><circle cx="62" cy="62" r="24" fill="#E0A100" opacity=".88" />
    </g>
    <text x="46" y="37.5" textAnchor="middle" fontSize="15" fontWeight="800" fill="#fff">C</text>
    <text x="24" y="68" textAnchor="middle" fontSize="15" fontWeight="800" fill="#fff">A</text>
    <text x="68" y="68" textAnchor="middle" fontSize="15" fontWeight="800" fill="#fff">P</text>
    <text x="100" y="48" fontSize="30" fontWeight="700" fill="#2F3A1F">Gestión CAP</text>
    <text x="101" y="70" fontSize="12.5" fill="#6B7280" letterSpacing=".3">Compras · Autoridades · Proyectos</text>
  </svg>
);
import { supabase } from "./lib/supabaseClient";
import {
  ShoppingCart, Wrench, Building2, CheckCircle2, XCircle, Clock,
  FileText, TrendingUp, ChevronRight, ChevronDown, Search, Home, Plus, Trash2, Pencil,
  Calendar, Award, ArrowLeft, LayoutDashboard, ListChecks, BarChart3,
  DollarSign, PackageCheck, CalendarClock, Boxes, Users, Truck,
  Settings, Target, ClipboardList, Lock, LogOut, History, PenTool, ShieldCheck,
  Paperclip, Mail, Camera, Timer, AlertTriangle, Info, Palette, Layers, MessageSquare, UserCircle, Send, CheckSquare, PanelLeftClose, PanelLeftOpen, Upload as UploadIcon, Bell, Archive, Copy, RefreshCw, MessageCircle, BookOpen, HelpCircle,
} from "lucide-react";
import {
  BarChart, Bar, PieChart, Pie, Cell, XAxis, YAxis, Tooltip,
  ResponsiveContainer, CartesianGrid, Legend,
} from "recharts";

/* ---------------------------------------------------------
   CONFIG / DATOS BASE
--------------------------------------------------------- */
const EMPRESAS_INIT = [
  { id: "emp1", nombre: "Empresa 1", nit: "900111222-1", logoUrl: null },
  { id: "emp2", nombre: "Empresa 2", nit: "900333444-2", logoUrl: null },
];

const AREAS_INIT = [
  { id: "compras", nombre: "Compras", presupuesto: 40000000 },
  { id: "produccion", nombre: "Producción", presupuesto: 60000000 },
  { id: "logistica", nombre: "Logística", presupuesto: 25000000 },
  { id: "mercadeo", nombre: "Mercadeo", presupuesto: 15000000 },
  { id: "sistemas", nombre: "Sistemas", presupuesto: 20000000 },
];

const CENTROS_COSTO_INIT = [
  { id: "cc1", nombre: "CC-100 Administración" },
  { id: "cc2", nombre: "CC-200 Planta de producción" },
  { id: "cc3", nombre: "CC-300 Logística y distribución" },
  { id: "cc4", nombre: "CC-400 Tecnología" },
];

const CONCEPTOS_GASTO_INIT = [
  { id: "cg1", nombre: "Materia prima" },
  { id: "cg2", nombre: "Mantenimiento" },
  { id: "cg3", nombre: "Servicios generales" },
  { id: "cg4", nombre: "Tecnología / software" },
  { id: "cg5", nombre: "Papelería y oficina" },
];

// clave de demo para todos: "1234"
const USUARIOS_INIT = [
  { id: "u1", nombre: "Jhonatan Thomas", usuario: "jthomas", clave: "1234", email: "jhonatan.thomas@modaoxford.com", cargo: "Coordinador de Procesos y Planeación", areaId: "produccion", rol: "Solicitante", firmaFotoUrl: null },
  { id: "u2", nombre: "Laura Restrepo", usuario: "lrestrepo", clave: "1234", email: "laura.restrepo@modaoxford.com", cargo: "Jefe de Producción", areaId: "produccion", rol: "Jefe de Área", firmaFotoUrl: null },
  { id: "u3", nombre: "Carlos Vélez", usuario: "cvelez", clave: "1234", email: "carlos.velez@modaoxford.com", cargo: "Jefe de Sistemas", areaId: "sistemas", rol: "Jefe de Área", firmaFotoUrl: null },
  { id: "u4", nombre: "María Fernanda Ríos", usuario: "mrios", clave: "1234", email: "maria.rios@modaoxford.com", cargo: "Directora Financiera", areaId: "compras", rol: "Dirección Financiera", firmaFotoUrl: null },
  { id: "u5", nombre: "Andrés Gómez", usuario: "agomez", clave: "1234", email: "andres.gomez@modaoxford.com", cargo: "Gerente General", areaId: "compras", rol: "Gerencia", firmaFotoUrl: null },
  { id: "u6", nombre: "Paula Zapata", usuario: "pzapata", clave: "1234", email: "paula.zapata@modaoxford.com", cargo: "Analista de Compras", areaId: "compras", rol: "Compras", firmaFotoUrl: null },
];

const PROVEEDORES_INIT = [
  { id: "p1", nombre: "Distribuidora del Norte", nit: "800123456-1", contacto: "3001234567", email: "ventas@distribuidoranorte.com" },
  { id: "p2", nombre: "Suministros Andinos", nit: "800654321-2", contacto: "3019876543", email: "contacto@suministrosandinos.com" },
  { id: "p3", nombre: "InsuQuímicos SAS", nit: "800789456-3", contacto: "3025551234", email: "pedidos@insuquimicos.com" },
];

const ITEMS_CATALOGO_INIT = [
  { id: "i1", nombre: "Sal industrial", unidadDefault: "libra", categoria: "Insumos" },
  { id: "i2", nombre: "Mantenimiento anual servidores", unidadDefault: "servicio", categoria: "Tecnología" },
  { id: "i3", nombre: "Resma de papel carta", unidadDefault: "paquete", categoria: "Papelería" },
];

// histórico de compras ya existentes en el sistema (solo visible para Compras)
const HISTORICO_INIT = [
  { id: "h1", itemNombre: "Sal industrial", fecha: "2026-04-12", proveedor: "Suministros Andinos", precioUnitario: 1850, cantidad: 40, unidad: "libra" },
  { id: "h2", itemNombre: "Sal industrial", fecha: "2026-01-08", proveedor: "Distribuidora del Norte", precioUnitario: 4100, cantidad: 20, unidad: "kilo" },
];

// los umbrales se editan en Catálogo → Parámetros (tabla "parametros"); estos son los valores por defecto si la tabla aún no existe
let UMBRAL_DIRECCION = 500000;
let UMBRAL_GERENCIA = 100000000;
const UNIDADES = ["unidad", "libra", "kilo", "gramo", "litro", "mililitro", "metro", "metro cuadrado", "metro cúbico", "caja", "paquete", "hora", "servicio"];
// Lista de unidades disponible en toda la app: las del Catálogo → Unidades de medida (las crea Compras); si ese catálogo aún está vacío, las base
const UnidadesContext = React.createContext({ lista: UNIDADES, agregar: () => {} });
function SelectUnidad({ value, onChange, className }) {
  const { lista } = React.useContext(UnidadesContext);
  const opciones = value && !lista.includes(value) ? [...lista, value] : lista; // una unidad ya usada en la solicitud siempre se muestra, aunque ya no esté en el catálogo
  return (
    <select value={value} onChange={(e) => onChange(e.target.value)} className={className}>
      {opciones.map((u) => <option key={u} value={u}>{u}</option>)}
    </select>
  );
}
const IVA_OPCIONES = [0, 5, 19];
const MONEDAS = ["COP", "USD", "EUR", "MXN"];
// el primero es el color de acento: sigue la paleta de cada usuario (el resto son colores de estado y no cambian)
const COLORS = ["var(--color-indigo-600)", "#f59e0b", "#10b981", "#ef4444", "#0ea5e9", "#a855f7"];
const ROLES = ["Solicitante", "Jefe de Área", "Director de Área", "Jefe de Área y Director", "Dirección Financiera", "Contabilidad", "Gerencia", "Compras", "Consulta de órdenes", "Administrador"];

const PASOS = [
  { key: "solicitud", label: "Solicitud creada" },
  { key: "aprobacion_jefe", label: "Aprobación jefe de área (flujo anterior)", oculto: true }, // ya no existe en el flujo; solo sirve para leer historiales viejos
  { key: "aprobacion_director", label: "Aprobación director de área" },
  { key: "aprobacion_gerente", label: "Aprobación gerente general (paso retirado)", oculto: true }, // ya no existe en el flujo; solo sirve para leer historiales
  { key: "cotizando", label: "Revisión y cotizaciones (compras)" },
  { key: "comparativo", label: "Cuadro comparativo" },
  { key: "aprobacion_financiera", label: "Dirección financiera" },
  { key: "aprobacion_gerencia", label: "Gerencia" },
  { key: "orden", label: "Orden generada" },
  { key: "oc_enviada", label: "Enviada al proveedor" },
  { key: "recepcion", label: "Recepción / Ejecución" },
  { key: "completada", label: "Completada" },
];

// pasos que realmente existen hoy (sin el paso del jefe de área, que ya no aprueba nadie)
const PASOS_ACTIVOS = PASOS.filter((p) => !p.oculto);
// una solicitud que quedó esperando al jefe de área (flujo anterior) pasa a esperar al director
// Estados que ya no existen o quedaron mal, llevados al paso que realmente les corresponde:
//  - esperando al jefe de área (flujo anterior): pasa a esperar al director, que es quien aprueba;
//  - esperando al director, pero con la firma del director ya puesta: ya fue aprobada (p. ej. una solicitud que Compras devolvió y
//    que cayó de nuevo en la primera aprobación) — sigue con Compras, no se le pide al director que la apruebe otra vez;
//  - en el paso retirado del gerente general: ya tenía la aprobación del director, así que sigue a Compras.
const normalizarEstadoLegado = (s) => {
  if (s.status === "aprobacion_gerente") return { ...s, status: "cotizando" };
  if (s.status === "aprobacion_jefe" || s.status === "aprobacion_director") {
    if (s.firmas?.director?.aprobado === true) return { ...s, status: "cotizando" };
    if (s.status === "aprobacion_jefe") return { ...s, status: "aprobacion_director" };
  }
  return s;
};
// etapas en las que la solicitud todavía NO compromete el presupuesto del área (falta la aprobación del director)
const ESTADOS_SIN_COMPROMISO = ["solicitud", "aprobacion_jefe", "aprobacion_director", "rechazada"];

// valores en pesos: con centavos solo cuando los tienen ($ 1.267.290,50); sin centavos se ven enteros ($ 1.267.290)
const r2 = (x) => Math.round((Number(x) || 0) * 100) / 100;
// FORMATO ÚNICO de valores en todo el software: miles con punto y SIEMPRE 2 decimales con coma ($ 1.120.000,87)
const fmt = (n) => r2(n).toLocaleString("es-CO", { style: "currency", currency: "COP", minimumFractionDigits: 2, maximumFractionDigits: 2 });
const fmtNum = (n) => r2(n).toLocaleString("es-CO", { minimumFractionDigits: 2, maximumFractionDigits: 2 });
// etiqueta de un concepto de gasto: Grupo – Código – Cuenta – Centro de costo (el centro de costo va anexado al concepto)
// colores para distinguir cada ítem (mismos en la tabla de ítems, cotizaciones, comparativo, AIU y plan de pagos)
const TINTES_ITEM = [
  { fondo: "bg-slate-50", borde: "border-slate-300", punto: "bg-slate-500" },
  { fondo: "bg-indigo-50/60", borde: "border-indigo-200", punto: "bg-indigo-500" },
  { fondo: "bg-amber-50/60", borde: "border-amber-200", punto: "bg-amber-500" },
  { fondo: "bg-emerald-50/60", borde: "border-emerald-200", punto: "bg-emerald-500" },
  { fondo: "bg-rose-50/50", borde: "border-rose-200", punto: "bg-rose-500" },
  { fondo: "bg-sky-50/60", borde: "border-sky-200", punto: "bg-sky-500" },
];
const tinteItem = (idx) => TINTES_ITEM[(idx || 0) % TINTES_ITEM.length];
// El AIU (costos indirectos) lo define Compras al cotizar. No se pide ni se muestra en lo que llena el solicitante.
// En el detalle de la solicitud se ve (en solo lectura para quien no es Compras) cuando ya está definido: desde la
// etapa de cotización, o antes si Compras ya lo cargó (ej. una solicitud devuelta que vuelve al jefe o al director).
// fases (secciones) del detalle de la solicitud que se pueden expandir o contraer
const FASES_DETALLE = ["presupuesto", "items", "adjuntar", "sugerido", "revision", "cotizaciones", "comparativo", "aiu", "pagos", "orden", "copia", "reenviar", "estadoOrden", "recepcion", "evaluacion", "firmas"].map((id) => ({ id }));
const ETAPAS_SIN_AIU = ["solicitud", "aprobacion_jefe", "aprobacion_director"];
const tieneAiuDefinido = (s) => tieneAiuValores(s.aiu) || (s.items || []).some((it) => tieneAiuValores(it.aiu) || (it.cotizaciones || []).some((c) => tieneAiuValores(c.aiu)));
const aiuVisible = (s) => s.tipo === "servicio" && (s.items || []).some((it) => (it.cotizaciones || []).length > 0) && (!ETAPAS_SIN_AIU.includes(s.status) || tieneAiuDefinido(s));
// Avisos (toasts) globales: el mismo aviso verde de arriba a la derecha para toda la app — crear una solicitud,
// cada cambio del flujo y las notificaciones que llegan. tipo: "ok" (verde), "alerta" (rojo: rechazos y errores),
// "info" (índigo: notificaciones). Se cierran solos, o al hacer clic (y si traen onClick, lo ejecutan).
const ToastContext = React.createContext({ mostrar: () => {} });
const useToast = () => React.useContext(ToastContext);
function ToastHost({ toasts, onCerrar }) {
  const colores = { ok: "bg-emerald-600", alerta: "bg-rose-600", info: "bg-indigo-600" };
  return (
    <div className="fixed top-16 right-4 z-50 flex flex-col gap-2 items-end pointer-events-none">
      {toasts.map((t) => {
        const Icono = t.tipo === "info" ? Bell : t.tipo === "alerta" ? XCircle : CheckCircle2;
        return (
          <div key={t.id} role="status" onClick={() => { t.onClick?.(); onCerrar(t.id); }} className={`pointer-events-auto cursor-pointer ${colores[t.tipo] || colores.ok} text-white text-sm font-medium px-4 py-2.5 rounded-lg shadow-lg flex items-center gap-2 max-w-sm`}>
            <Icono size={16} className="shrink-0" /> <span>{t.mensaje}</span>
          </div>
        );
      })}
    </div>
  );
}

// Ítems plegables: con varios ítems las pantallas se vuelven larguísimas. Cada ítem tiene una flecha para expandir o
// contraer y, contraído, deja una línea de resumen. El contenido SIGUE montado (solo se oculta), así que nada de lo
// que se haya escrito se pierde al contraer.
function useAbiertosItems(items, abiertoInicial) {
  const inicial = abiertoInicial ?? (items || []).length <= 2; // con 1 o 2 ítems arrancan abiertos; con más, contraídos
  const [mapa, setMapa] = useState({});
  return {
    abierto: (id) => mapa[id] ?? inicial,
    alternar: (id) => setMapa((m) => ({ ...m, [id]: !(m[id] ?? inicial) })),
    abrir: (id) => setMapa((m) => ({ ...m, [id]: true })),
    todos: (v) => setMapa(Object.fromEntries((items || []).map((it) => [it.id, v]))),
  };
}
// motivo escrito cuando un ítem tiene UNA sola cotización (se muestra aunque el ítem esté contraído)
const notaProveedorUnico = (it) => ((it.cotizaciones || []).length === 1 ? (it.cotizaciones[0].justificacionUnico || "").trim() : "");
// Si varios ítems tienen EXACTAMENTE el mismo motivo (cotización general de un solo proveedor), se muestra una sola vez arriba, en el
// encabezado de la sección; los ítems con un motivo distinto lo conservan en su propia fila.
function notaComunProveedorUnico(items) {
  const notas = (items || []).map(notaProveedorUnico).filter(Boolean);
  return notas.length >= 2 && new Set(notas).size === 1 ? notas[0] : "";
}
const notaDeItemSinComun = (it, comun) => { const n = notaProveedorUnico(it); return comun && n === comun ? "" : n; };
function BannerMotivoComun({ texto }) {
  if (!texto) return null;
  return <div className="mb-3 text-xs text-amber-800 bg-amber-50 border border-amber-200 rounded-md px-3 py-2 whitespace-pre-wrap"><span className="font-medium">Un solo proveedor para todos los ítems — motivo: </span>{texto}</div>;
}
function ItemColapsable({ abierto, onToggle, numero, titulo, resumen, insignia, tinte, nota, children }) {
  const t = tinte || TINTES_ITEM[0];
  return (
    <div className={`border ${t.borde} ${t.fondo} rounded-lg`}>
      <button type="button" onClick={onToggle} aria-expanded={abierto} className="w-full flex items-center gap-2 px-3 py-2 text-left">
        <ChevronRight size={16} className={`shrink-0 text-slate-400 transition-transform ${abierto ? "rotate-90" : ""}`} />
        <span className={`inline-block w-2 h-2 rounded-full shrink-0 ${t.punto}`} />
        <span className="text-sm font-medium text-slate-700 truncate">{numero}. {titulo || "Ítem sin nombre"}</span>
        <span className="ml-auto flex items-center gap-2 text-xs text-slate-500 shrink-0">{resumen}{insignia}</span>
      </button>
      {nota && <div className="mx-3 mb-2 -mt-0.5 text-[11px] text-amber-800 bg-amber-50 border border-amber-200 rounded-md px-2 py-1 whitespace-pre-wrap"><span className="font-medium">Un solo proveedor — motivo: </span>{nota}</div>}
      <div className={abierto ? "px-2 pb-2" : "hidden"}>{children}</div>
    </div>
  );
}
// Una FASE (sección) de la solicitud: tarjeta con flecha para expandir o contraer. Contraída conserva el título y la
// descripción (si la tiene) y un resumen corto; el contenido SIGUE montado y solo se oculta, así que nada se pierde.
// Se puede controlar desde afuera (abierto / onToggle) o dejar que maneje su propio estado.
function SeccionColapsable({ titulo, icono: Icono, descripcion, resumen, insignia, acciones, abierto, onToggle, defaultAbierto = true, claseCaja = "bg-white rounded-xl border border-slate-200", children }) {
  const [interno, setInterno] = useState(defaultAbierto);
  const controlado = abierto !== undefined;
  const esAbierto = controlado ? abierto : interno;
  const alternar = controlado && onToggle ? onToggle : () => setInterno((v) => !v);
  return (
    <div className={claseCaja}>
      <div className="flex items-start gap-3 px-5 py-3.5">
        <button type="button" data-fase="true" onClick={alternar} aria-expanded={esAbierto} className="flex-1 min-w-0 flex items-start gap-2 text-left">
          <ChevronRight size={16} className={`mt-0.5 shrink-0 text-slate-400 transition-transform ${esAbierto ? "rotate-90" : ""}`} />
          <span className="min-w-0 flex-1">
            <span className="font-medium text-slate-700 flex items-center gap-2 flex-wrap">{Icono && <Icono size={16} className="shrink-0" />}{titulo}{insignia}</span>
            {descripcion && <span className="block text-xs text-slate-400 mt-0.5 font-normal">{descripcion}</span>}
          </span>
        </button>
        {(resumen || acciones) && <div className="flex items-center gap-2 shrink-0 text-xs text-slate-500">{resumen}{acciones}</div>}
      </div>
      <div className={esAbierto ? "px-5 pb-5 space-y-3" : "hidden"}>{children}</div>
    </div>
  );
}
function ControlExpandirTodo({ n, onTodos, etiquetas = { abrir: "Expandir todo", cerrar: "Contraer todo" } }) {
  if (n <= 2) return null;
  return (
    <div className="flex items-center gap-2 text-[11px] text-slate-500">
      <button type="button" onClick={() => onTodos(true)} className="hover:text-indigo-600 underline">{etiquetas.abrir}</button>
      <span>·</span>
      <button type="button" onClick={() => onTodos(false)} className="hover:text-indigo-600 underline">{etiquetas.cerrar}</button>
    </div>
  );
}
const labelConcepto = (c) => [c.grupo, c.codigo, c.nombre, c.centroCosto].filter(Boolean).join(" – ");

// convierte un número a su forma escrita en español, para el "Son: ..." de las órdenes (ej. 7591300 -> "SIETE MILLONES QUINIENTOS NOVENTA Y UN MIL TRESCIENTOS")
function numeroALetras(n) {
  const UNIDADES = ["", "UN", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE"];
  const DIEZ_A_DIECINUEVE = ["DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE"];
  const DECENAS = ["", "", "VEINTE", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"];
  const CENTENAS = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS"];
  const VEINTI = ["", "VEINTIÚN", "VEINTIDÓS", "VEINTITRÉS", "VEINTICUATRO", "VEINTICINCO", "VEINTISÉIS", "VEINTISIETE", "VEINTIOCHO", "VEINTINUEVE"];

  function trescientos(num) {
    if (num === 0) return "";
    if (num === 100) return "CIEN";
    let s = "";
    const c = Math.floor(num / 100), resto = num % 100;
    if (c > 0) s += CENTENAS[c] + " ";
    if (resto >= 10 && resto <= 19) { s += DIEZ_A_DIECINUEVE[resto - 10]; }
    else {
      const d = Math.floor(resto / 10), u = resto % 10;
      if (d === 2 && u > 0) s += VEINTI[u];
      else { if (d > 0) s += DECENAS[d]; if (d > 0 && u > 0) s += " Y "; if (u > 0) s += UNIDADES[u]; }
    }
    return s.trim();
  }

  let entero = Math.round(Math.abs(n || 0));
  if (entero === 0) return "CERO PESOS M/CTE";
  const millones = Math.floor(entero / 1000000);
  const miles = Math.floor((entero % 1000000) / 1000);
  const resto = entero % 1000;
  let partes = [];
  if (millones > 0) partes.push((millones === 1 ? "UN MILLÓN" : trescientos(millones) + " MILLONES"));
  if (miles > 0) partes.push((miles === 1 ? "MIL" : trescientos(miles) + " MIL"));
  if (resto > 0) partes.push(trescientos(resto));
  return (partes.join(" ").trim() || "CERO") + " PESOS M/CTE";
}
// hace crecer un <textarea> automáticamente según el contenido que se escribe
const autoResize = (e) => { e.target.style.height = "auto"; e.target.style.height = e.target.scrollHeight + "px"; };
const hoy = () => new Date().toISOString().slice(0, 10);
const ahoraISO = () => new Date().toISOString();
// días transcurridos desde que se creó la solicitud: si ya terminó (completada o rechazada), hasta esa fecha;
// si sigue en curso, hasta ahora. Sirve para mostrar cuánto lleva cada solicitud y para ordenar por las más demoradas.
function diasTranscurridos(s) {
  const inicio = s.historialEstados?.[0]?.fecha || s.fechaCreacion;
  if (!inicio) return 0;
  const FIN_ETAPAS = ["completada", "rechazada"];
  const fin = FIN_ETAPAS.includes(s.status)
    ? [...(s.historialEstados || [])].reverse().find((h) => h.status === s.status)?.fecha || ahoraISO()
    : ahoraISO();
  const ms = new Date(fin) - new Date(inicio);
  return Math.max(0, Math.round(ms / 86400000));
}
// color según cuánto lleva: solo se marca como demorada una solicitud todavía en curso (una ya cerrada no "se demora" más)
function toneDemora(s) {
  if (["completada", "rechazada"].includes(s.status)) return "slate";
  const d = diasTranscurridos(s);
  if (d >= 15) return "red";
  if (d >= 7) return "amber";
  return "slate";
}
let idCounter = 4000;
const nextId = () => (idCounter++).toString();

/* ---------------------------------------------------------
   LÓGICA DE NEGOCIO — dinero
--------------------------------------------------------- */
// precio final efectivo de la cotización (en su moneda original), aplicando el descuento si existe;
// si no hay descuento, usa el precio final negociado manualmente, o el precio inicial si no hay ninguno
function precioFinalEfectivo(cot) {
  const inicial = parseFloat(cot.precioUnitario) || 0;
  const base = parseFloat(cot.precioFinal) || inicial; // parte del precio final negociado si existe, si no del inicial
  const descuento = parseFloat(cot.descuentoValor);
  if (descuento > 0) {
    const descontado = cot.descuentoTipo === "porcentaje" ? base * (1 - descuento / 100) : base - descuento;
    return Math.max(0, descontado);
  }
  return base;
}
// convierte el precio final efectivo a COP, según la moneda y tasa de cambio registradas
function precioEnCOP(cot) {
  const efectivo = precioFinalEfectivo(cot);
  const tasa = cot.moneda && cot.moneda !== "COP" ? (parseFloat(cot.tasaCambio) || 1) : 1;
  return efectivo * tasa;
}
// precio equivalente por unidad solicitada, ya en COP
function precioEquivalente(cot) {
  const factor = parseFloat(cot.factorConversion) || 1;
  return precioEnCOP(cot) / factor;
}
// proveedorSinIva: Compras desmarcó «El proveedor tiene IVA» en esa cotización → no se le suma IVA (ni en compras ni en servicios)
function desgloseCotizacion(cot, cantidadSolicitada) {
  const subtotal = precioEquivalente(cot) * (parseFloat(cantidadSolicitada) || 0);
  const ivaPct = cot.proveedorSinIva ? 0 : (parseFloat(cot.ivaPct ?? 19) || 0);
  const iva = subtotal * (ivaPct / 100);
  return { subtotal, iva, total: subtotal + iva };
}
// un ítem con UNA sola cotización necesita el comentario de por qué solo se cotizó con un proveedor
// una cotización GENERAL que sea la única de un ítem también necesita el comentario
function esCotizacionGeneral(c) { return !!c?.general || /cotizaciones-generales/.test(c?.archivoNombre || ""); }
// ítems de transporte/flete: un proveedor puede cotizarlos en $0 («no factura transporte»), con motivo obligatorio
function esItemTransporte(item) { return /transporte|flete|acarreo/i.test(item?.nombre || ""); }
function cotizacionUnicaSinJustificar(item) {
  return (item.cotizaciones || []).length === 1 && !((item.cotizaciones[0].justificacionUnico || "").trim());
}
// Reglas de precio de una cotización (dos topes):
//  1) el precio inicial cotizado no puede superar el precio estimado que puso el solicitante;
//  2) el precio final negociado no puede superar el precio inicial cotizado por el proveedor.
// (1) se compara en la misma base: COP por unidad del ítem; (2) va en la misma moneda y unidad de la cotización.
function erroresPrecioCotizacion(item, cot) {
  const errores = [];
  const inicial = parseFloat(cot.precioUnitario) || 0;
  const finalNeg = parseFloat(cot.precioFinal) || 0;
  const factor = parseFloat(cot.factorConversion) || 1;
  const tasaCot = cot.moneda && cot.moneda !== "COP" ? (parseFloat(cot.tasaCambio) || 1) : 1;
  const tasaEst = item.moneda && item.moneda !== "COP" ? (parseFloat(item.tasaCambio) || 1) : 1;
  const estimadoCOP = (parseFloat(item.precioEstimado) || 0) * tasaEst;
  const inicialCOP = (inicial * tasaCot) / factor;
  if (finalNeg > 0 && inicial > 0 && finalNeg - inicial > 0.0001) errores.push({ tipo: "final", texto: "El precio final negociado no puede ser mayor que el precio inicial cotizado por el proveedor." });
  // el descuento nunca puede igualar o superar el valor inicial: dejaría el precio final en $0 y los totales en blanco
  const desc = parseFloat(cot.descuentoValor) || 0;
  if (inicial > 0 && desc > 0) {
    if (cot.descuentoTipo === "valor" ? desc >= inicial : desc >= 100) {
      errores.push({ tipo: "descuento", texto: cot.descuentoTipo === "valor"
        ? "El descuento no puede ser igual o superior al valor inicial (el precio final quedaría en $0)."
        : "El descuento no puede ser igual o superior al valor inicial: en «Desc. %» escribe un porcentaje menor a 100. Si es un valor en pesos, cambia el tipo a «Desc. $»." });
    }
  }
  if (desc < 0) errores.push({ tipo: "descuento", texto: "El descuento no puede ser negativo." });
  return errores;
}
function itemConPrecioInvalido(item) { return (item.cotizaciones || []).some((c) => erroresPrecioCotizacion(item, c).length > 0); }
function primerErrorPrecio(item) {
  for (const c of item.cotizaciones || []) { const e = erroresPrecioCotizacion(item, c); if (e.length) return e[0].texto; }
  return null;
}
// Cotización general: si el ítem YA tiene una cotización de ese mismo proveedor, la nueva la reemplaza (conserva su lugar, su id y los
// días de entrega) en vez de duplicarla. Devuelve null si el ítem ya tiene 3 cotizaciones de otros proveedores.
function clavesCotProveedor(c, proveedores) {
  const nombre = (c.proveedorId ? (proveedores || []).find((p) => p.id === c.proveedorId)?.nombre : "") || c.proveedorNombre || "";
  return [c.proveedorId || "", nombre.trim().toLowerCase()].filter(Boolean);
}
function agregarOReemplazarCot(cots, nueva, proveedores) {
  const kn = clavesCotProveedor(nueva, proveedores);
  const idx = kn.length ? cots.findIndex((c) => clavesCotProveedor(c, proveedores).some((k) => kn.includes(k))) : -1;
  if (idx >= 0) {
    const previa = cots[idx]; const copia = [...cots];
    copia[idx] = { ...nueva, id: previa.id || nueva.id, diasEntrega: previa.diasEntrega || nueva.diasEntrega, condicionesScore: previa.condicionesScore ?? nueva.condicionesScore };
    return copia;
  }
  return cots.length >= 3 ? null : [...cots, nueva];
}
const idCotizacion = () => "c" + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
// los tres porcentajes (Admón., Utilidad, Imprevistos) están digitados (0 vale, vacío no)
const aiuCompleto = (aiu) => !!aiu && CAMPOS_AIU.every((k) => aiu[k] !== "" && aiu[k] !== null && aiu[k] !== undefined);
function tieneAiuValores(aiu) { return !!aiu && !!(parseFloat(aiu.administracionPct) || parseFloat(aiu.utilidadPct) || parseFloat(aiu.imprevistosPct)); }
// total real de una cotización de servicio: usa el AIU propio de esa cotización si lo tiene, si no
// el del ítem como respaldo — es el mismo criterio que usa el cálculo real de la solicitud
// OT/OS: AIU e IVA de una cotización. Con AIU (algún % > 0) el IVA del 19% va solo sobre la Utilidad; si el AIU está
// digitado pero en 0 (la cotización NO toma AIU) el IVA del 19% va sobre todo el Costo Directo.
function aiuYIvaServicio(subtotal, cotizacion, itemAiu) {
  const aiuCot = cotizacion?.aiu;
  // orden marcada «sin IVA ni AIU» al crearla (persona natural, alquiler…): el total es el costo directo. Si luego se digita un AIU real, ese manda.
  if (itemAiu?.sinIva && !tieneAiuValores(aiuCot) && !tieneAiuValores(itemAiu)) return { aiu: {}, sinAiu: true, sinIva: true, adm: 0, util: 0, imprev: 0, iva: 0, total: subtotal };
  // «sin AIU» (IVA 19% sobre todo el Costo Directo): la cotización lo marca con AIU en 0, o NI la cotización NI el ítem traen porcentajes de AIU
  // (lo normal en la mayoría de los trabajos; si luego se carga un AIU real, ese lo reemplaza)
  const sinAiu = !tieneAiuValores(aiuCot) && (aiuCompleto(aiuCot) || !tieneAiuValores(itemAiu));
  const aiu = tieneAiuValores(aiuCot) ? aiuCot : sinAiu ? {} : (itemAiu || {});
  const adm = subtotal * (parseFloat(aiu.administracionPct) || 0) / 100;
  const util = subtotal * (parseFloat(aiu.utilidadPct) || 0) / 100;
  const imprev = subtotal * (parseFloat(aiu.imprevistosPct) || 0) / 100;
  // ivaQuitado: Compras quitó el IVA de un ítem que aún NO tiene cotización (vive en el AIU del ítem; con cotizaciones manda proveedorSinIva)
  const ivaQuitado = !!(cotizacion ? aiuCot : itemAiu)?.ivaQuitado;
  const iva = cotizacion?.proveedorSinIva || ivaQuitado ? 0 : sinAiu ? subtotal * 0.19 : util * 0.19;
  return { aiu, sinAiu, adm, util, imprev, iva, total: subtotal + adm + util + imprev + iva };
}
function totalConAiuCotizacion(desglose, cotizacion, itemAiu) {
  return aiuYIvaServicio(desglose.subtotal, cotizacion, itemAiu).total;
}
// Check «El proveedor tiene IVA» (lo usa Compras al cargar cotizaciones). `bloqueado`: la orden de servicio ya se marcó sin IVA ni AIU al crearla.
function CheckIvaProveedor({ tieneIva, onChange, bloqueado }) {
  const marcado = tieneIva && !bloqueado;
  return (
    <label className={`inline-flex items-center gap-2 text-[11px] border rounded-md px-2 py-1 ${marcado ? "bg-emerald-50 border-emerald-200 text-emerald-700" : "bg-amber-50 border-amber-200 text-amber-800"} ${bloqueado ? "" : "cursor-pointer"}`}>
      <input type="checkbox" checked={marcado} disabled={!!bloqueado} onChange={(e) => onChange(e.target.checked)} />
      <span>El proveedor tiene IVA: <b>{marcado ? "Sí" : "No"}</b>{bloqueado ? " (la orden se marcó sin IVA al crearla)" : marcado ? "" : " (no se suma IVA al total)"}</span>
    </label>
  );
}
const EtiquetaSinIva = () => <span title="Compras marcó que este proveedor no tiene IVA" className="ml-1 px-1.5 py-0.5 rounded-full bg-amber-100 text-amber-800 text-[9px] font-medium whitespace-nowrap">Sin IVA</span>;
// sinIva/itemAiu: cuando se pasan (órdenes de servicio), la calificación por precio usa el total
// CON AIU de cada proveedor, no solo el Costo Directo — si no, se recomendaría mal cuando dos
// proveedores tienen Costo Directo parecido pero AIU muy distinto
function calcularScores(cotizaciones, cantidadSolicitada, sinIva, itemAiu) {
  if (!cotizaciones.length) return [];
  const desgloses = cotizaciones.map((c) => desgloseCotizacion(c, cantidadSolicitada));
  const totales = desgloses.map((d, i) => (sinIva ? totalConAiuCotizacion(d, cotizaciones[i], itemAiu) : d.total));
  const entregas = cotizaciones.map((c) => parseFloat(c.diasEntrega) || 0);
  const condiciones = cotizaciones.map((c) => parseFloat(c.condicionesScore) || 0);
  const minTotal = Math.min(...totales), maxTotal = Math.max(...totales);
  const minEnt = Math.min(...entregas), maxEnt = Math.max(...entregas);
  const minCond = Math.min(...condiciones), maxCond = Math.max(...condiciones);
  return cotizaciones.map((c, i) => {
    const precioScore = maxTotal === minTotal ? 1 : (maxTotal - totales[i]) / (maxTotal - minTotal);
    const entregaScore = maxEnt === minEnt ? 1 : (maxEnt - entregas[i]) / (maxEnt - minEnt);
    const condScore = maxCond === minCond ? 1 : (condiciones[i] - minCond) / (maxCond - minCond);
    return { ...c, ...desgloses[i], totalConAiu: sinIva ? totales[i] : undefined, score: precioScore * 0.6 + entregaScore * 0.25 + condScore * 0.15 };
  });
}
function mejorCotizacionIdx(cotizaciones, cantidadSolicitada, sinIva, itemAiu) {
  const scored = calcularScores(cotizaciones, cantidadSolicitada, sinIva, itemAiu);
  if (!scored.length) return -1;
  let best = 0;
  scored.forEach((s, i) => { if (s.score > scored[best].score) best = i; });
  return best;
}
// Si Compras eligió (o quedó fijada) una cotización y luego se agregan/quitan cotizaciones, la elección se conserva SOLO si fue
// una decisión deliberada (con justificación). Si solo seguía a la recomendada, vuelve a seguir a la nueva recomendada
// (p. ej. se agregó LAMCE, que ahora es la recomendada, y los costos indirectos seguían mostrando al proveedor anterior).
// Justificación que pone el sistema cuando se elige la recomendada del cuadro GENERAL y en algún ítem suelto la recomendada es otra
const JUSTIFICACION_RECOMENDADA_GENERAL = "Es el proveedor recomendado en el cuadro comparativo general (mejor puntaje para toda la solicitud)";
// lo que de una cotización influye en elegir proveedor: si nada de esto cambió, guardar el formulario no debe borrar la elección
const huellaSeleccion = (cots) => JSON.stringify((cots || []).map((c) => [c.proveedorId || (c.proveedorNombre || "").trim().toLowerCase(), precioFinalEfectivo(c) || 0, c.moneda || "COP", parseFloat(c.tasaCambio) || 1, c.unidadCotizada || "", parseFloat(c.factorConversion) || 1, parseFloat(c.diasEntrega) || 0, parseFloat(c.condicionesScore) || 0, parseFloat(c.ivaPct ?? 19) || 0, !!c.proveedorSinIva]));
function reconciliarSeleccion(itemPrevio, nuevasCots, sinIva) {
  const sel = itemPrevio.cotizacionSeleccionada;
  if (sel === null || sel === undefined) return { cotizacionSeleccionada: null };
  if (huellaSeleccion(itemPrevio.cotizaciones) === huellaSeleccion(nuevasCots)) return {};
  const cotSel = itemPrevio.cotizaciones?.[sel];
  const obsPrevia = String(itemPrevio.observacionSeleccion || "").trim();
  const deliberada = obsPrevia !== "" && obsPrevia !== JUSTIFICACION_RECOMENDADA_GENERAL;
  if (!deliberada || !cotSel) return { cotizacionSeleccionada: null, observacionSeleccion: "" };
  const nuevoIdx = nuevasCots.findIndex((c) => (cotSel.id && c.id === cotSel.id) || (!cotSel.id && c.proveedorId === cotSel.proveedorId && c.precioUnitario === cotSel.precioUnitario));
  return nuevoIdx >= 0 ? { cotizacionSeleccionada: nuevoIdx } : { cotizacionSeleccionada: null, observacionSeleccion: "" };
}
// Cotización que se usa para dar valor a un ítem: la que Compras eligió y, mientras no haya elegido, la RECOMENDADA
// por el cuadro comparativo (misma cuenta que se ve en pantalla: en servicios incluye el AIU de cada proveedor).
// Es la ÚNICA regla: resumen, aprobaciones, pagos, órdenes y reportes la leen de aquí, para que la misma solicitud
// nunca tenga dos cifras distintas.
function idxCotizacionActiva(item, sinIva) {
  if (!item.cotizaciones?.length) return -1;
  return item.cotizacionSeleccionada ?? mejorCotizacionIdx(item.cotizaciones, item.cantidad, sinIva, item.aiu);
}
function desgloseItem(item, sinIva) {
  if (!item.cotizaciones.length) {
    // el descuento se negocia en la COTIZACIÓN: el precio que estima el solicitante no lleva descuento
    const precioConDescuento = parseFloat(item.precioEstimado) || 0;
    const tasa = item.moneda && item.moneda !== "COP" ? (parseFloat(item.tasaCambio) || 1) : 1;
    const precioEnCop = precioConDescuento * tasa;
    const subtotal = precioEnCop * (parseFloat(item.cantidad) || 0);
    const ivaPct = parseFloat(item.ivaEstimado ?? 19) || 0;
    const iva = subtotal * (ivaPct / 100);
    return { subtotal, iva, total: subtotal + iva };
  }
  const idx = idxCotizacionActiva(item, sinIva);
  const cot = item.cotizaciones[idx];
  return cot ? desgloseCotizacion(cot, item.cantidad) : { subtotal: 0, iva: 0, total: 0 };
}
function desgloseSolicitud(solicitud) {
  if (solicitud.tipo === "servicio") return desgloseSolicitudServicio(solicitud);
  return solicitud.items.reduce((acc, item) => {
    const d = desgloseItem(item);
    return { subtotal: acc.subtotal + d.subtotal, iva: acc.iva + d.iva, total: acc.total + d.total };
  }, { subtotal: 0, iva: 0, total: 0 });
}
// órdenes de servicio/trabajo: Costo Directo + AIU (Administración, Imprevistos, Utilidad) + IVA solo sobre la Utilidad —
// no llevan IVA por ítem, ese campo queda deshabilitado para este tipo de solicitud.
// El AIU es por ítem (independiente del proveedor que finalmente se adjudique) — el solicitante lo estima
// al crear la solicitud; una vez hay cotización seleccionada, el AIU propio de esa cotización lo reemplaza.
function desgloseSolicitudServicio(solicitud) {
  let costoDirecto = 0, administracion = 0, utilidad = 0, imprevistos = 0, iva = 0;
  solicitud.items.forEach((item) => {
    const dItem = desgloseItem(item, true);
    costoDirecto += dItem.subtotal;
    const cot = item.cotizaciones?.length ? item.cotizaciones[idxCotizacionActiva(item, true)] : null;
    const r = aiuYIvaServicio(dItem.subtotal, cot || { aiu: item.aiu || solicitud.aiu || {} }, item.aiu || solicitud.aiu || {});
    administracion += r.adm; utilidad += r.util; imprevistos += r.imprev; iva += r.iva;
  });
  const total = costoDirecto + administracion + utilidad + imprevistos + iva;
  // ivaUtilidad = IVA total de la orden (19% sobre la Utilidad, o sobre el Costo Directo si la cotización no toma AIU)
  return { costoDirecto, administracion, utilidad, imprevistos, ivaUtilidad: iva, total, subtotal: costoDirecto, iva };
}
function totalSolicitud(s) { return desgloseSolicitud(s).total; }
function requiereDireccion(m) { return m >= UMBRAL_DIRECCION; }
function requiereGerencia(m) { return m >= UMBRAL_GERENCIA; }
function totalPagado(pagos) {
  if (pagos?.tipoPago === "contado") return parseFloat(pagos?.pagoUnico?.valor) || 0;
  return r2((parseFloat(pagos?.anticipo?.valor) || 0) + (pagos?.intermedio?.activo ? (parseFloat(pagos.intermedio.valor) || 0) : 0) + (parseFloat(pagos?.final?.valor) || 0));
}
// arma la lista de tramos de pago (uno solo si es "de contado", o hasta 3 si es plan por etapas)
function tramosDePago(pagos) {
  if (pagos?.tipoPago === "contado") return [{ tipo: pagos.anticipado ? "Pago anticipado" : "Pago único", ...pagos.pagoUnico }];
  return [
    { tipo: "Anticipo", ...pagos.anticipo },
    ...(pagos.intermedio?.activo ? [{ tipo: "Intermedio", ...pagos.intermedio }] : []),
    { tipo: "Final", ...pagos.final },
  ];
}
// ---- Plan de pagos POR ÍTEM (compras y servicios) ----
// Cada ítem tiene su plan sugerido por el solicitante (item.pagosSugeridos), su plan oficial (item.pagos)
// y su confirmación (item.pagosConfirmados). Las solicitudes antiguas guardaban un solo plan general en la
// solicitud (s.pagos): mientras tengan un único ítem se sigue leyendo de ahí, para no perder nada.
// ¿falta alguna fecha? solo cuentan los pagos que tienen valor (un plan con solo "pago final" no necesita fecha de anticipo)
function planFaltaFechaPlan(p) {
  if (p?.tipoPago === "contado") return !p.pagoUnico?.fecha;
  const con = (x) => parseFloat(x?.valor) > 0;
  return (con(p?.anticipo) && !p.anticipo.fecha) || (con(p?.final) && !p.final.fecha) || (!!p?.intermedio?.activo && !p.intermedio.fecha);
}
// si solo se llenó el "pago final" y cubre todo el valor, en realidad es un pago único: se cambia solo (con su fecha)
// al cambiar anticipo o intermedio, el pago final se recalcula solo (total − lo demás) para que el plan siempre cuadre
function autoFinalPlanPago(p, total, campo) {
  if (!p || p.tipoPago === "contado" || campo === "final" || !(total > 0)) return p;
  const v = (x) => parseFloat(x?.valor) || 0;
  const resto = Math.round((total - v(p.anticipo) - (p.intermedio?.activo ? v(p.intermedio) : 0)) * 100) / 100;
  if (!(v(p.anticipo) > 0 || (p.intermedio?.activo && v(p.intermedio) > 0))) return p;
  return { ...p, final: { ...p.final, valor: resto > 0 ? resto : "" } };
}
function normalizarPlanPago(p, total) {
  if (!p || p.tipoPago === "contado") return p;
  const v = (x) => parseFloat(x?.valor) || 0;
  if (v(p.anticipo) > 0 || (p.intermedio?.activo && v(p.intermedio) > 0)) return p;
  if (!(v(p.final) > 0) || !(total > 0) || Math.abs(v(p.final) - total) > 0.5) return p;
  return { ...p, tipoPago: "contado", anticipado: false, pagoUnico: { valor: total, fecha: p.final.fecha || "" }, anticipo: { valor: "", fecha: "" }, intermedio: { ...(p.intermedio || {}), activo: false, valor: "", fecha: "" }, final: { valor: "", fecha: "" } };
}
function planTieneValores(p) {
  return !!p && (parseFloat(p.pagoUnico?.valor) > 0 || parseFloat(p.anticipo?.valor) > 0 || parseFloat(p.intermedio?.valor) > 0 || parseFloat(p.final?.valor) > 0);
}
function planOficialItem(s, it) {
  if (planTieneValores(it.pagos)) return { ...planPagosVacio(), ...it.pagos };
  if (s.items.length === 1 && planTieneValores(s.pagos)) return { ...planPagosVacio(), ...s.pagos };
  return planPagosVacio();
}
function planSugeridoItem(s, it) {
  if (planTieneValores(it.pagosSugeridos)) return { ...planPagosVacio(), ...it.pagosSugeridos };
  if (s.items.length === 1 && planTieneValores(s.pagosSugeridos)) return { ...planPagosVacio(), ...s.pagosSugeridos };
  return planPagosVacio();
}
function planConfirmadoItem(s, it) { return it.pagosConfirmados ?? (s.items.length === 1 ? !!s.pagosConfirmados : false); }
function planesTodosConfirmados(s) { return s.items.every((it) => planConfirmadoItem(s, it)); }

// ¿el proveedor del ítem exige pago anticipado? (el elegido; si todavía no hay elegido, cualquiera de los cotizados)
function exigeAnticipoPago(it) {
  const cots = it.cotizaciones || [];
  if (!cots.length) return false;
  // la que aplica: la elegida; si todavía no hay elegida, la que el sistema recomienda (así una segunda cotización SIN anticipo
  // más barata o mejor puntuada no queda amarrada al pago anticipado de otra que no va a ganar)
  const idx = it.cotizacionSeleccionada ?? (cots.length > 1 ? mejorCotizacionIdx(cots, it.cantidad, false, it.aiu) : 0);
  return !!cots[idx]?.anticipoObligatorio;
}
// PAGO ANTICIPADO OBLIGATORIO: el proveedor no despacha hasta recibir el pago. El sistema arma solo el plan de pagos: un único pago
// por el VALOR FINAL NEGOCIADO completo (el total del ítem), antes de despachar. No hay valores que digitar; solo falta la fecha, que
// se toma de un plan que ya existiera (el que sugirió el solicitante, por ejemplo).
function planPagoAnticipado(base, total) {
  const fecha = base?.pagoUnico?.fecha || base?.anticipo?.fecha || "";
  return { ...planPagosVacio(), tipoPago: "contado", anticipado: true, pagoUnico: { valor: total, fecha } };
}
// ¿cuadra el plan de pagos con el total del ítem? Estado y números listos para mostrar
//   sin_plan: nada programado · cuadra · falta: se programó menos del total · sobra: se programó más del total
function estadoCuadre(pagos, total) {
  const hayPlan = planTieneValores(pagos);
  const programado = hayPlan ? totalPagado(pagos) : 0;
  const diferencia = Math.round((total - programado) * 100) / 100;
  const tramos = hayPlan ? tramosDePago(pagos) : [];
  let estado = "sin_plan";
  if (hayPlan) estado = Math.abs(diferencia) <= 0.5 ? "cuadra" : diferencia > 0 ? "falta" : "sobra";
  return { estado, hayPlan, programado, diferencia, total, porcentaje: total > 0 ? Math.round((programado / total) * 100) : 0, tramos, sinFecha: tramos.filter((t) => !t.fecha && (parseFloat(t.valor) > 0 || t.tipo === "Pago único" || t.tipo === "Pago anticipado")).map((t) => t.tipo) };
}
// qué sigue cuando ya están confirmados los planes de pago de todos los ítems, según el paso en que está la solicitud
function siguientePasoPlanes(solicitud, currentUser) {
  const total = totalSolicitud(solicitud);
  switch (solicitud.status) {
    case "aprobacion_director": return { accion: accionLabel(solicitud, total), rol: null, responsable: "el director del área", yo: puedeAprobarDirector(currentUser, solicitud) && !solicitud.esperandoReenvio };
    case "cotizando": case "comparativo": case "orden": return { accion: accionLabel(solicitud, total), rol: "Compras", responsable: "Compras", yo: puedeGestionarCotizaciones(currentUser) };
    case "aprobacion_financiera": return { accion: accionLabel(solicitud, total), rol: "Dirección Financiera", responsable: "Dirección Financiera", yo: puedeAprobarFinanciera(currentUser) };
    case "aprobacion_gerencia": return { accion: accionLabel(solicitud, total), rol: "Gerencia", responsable: "Gerencia", yo: puedeAprobarGerencia(currentUser) };
    default: return { accion: null, rol: null, responsable: null, yo: false }; // enviada, recepción, completada: no hay un paso que dependa de esto
  }
}
// tramos de pago de los ítems con plan confirmado (marcando de qué ítem viene cada uno cuando hay varios)
// OT/OS con un plan único (los ítems confirmados tienen la misma forma de pago): se muestra UN solo valor por tramo, sin repetirlo por ítem
function unirPlanesPago(planes) {
  const v = (x) => parseFloat(x?.valor) || 0;
  const p0 = planes[0];
  const todos = (k) => planes.every((p) => !!p[k]?.pagado);
  if (p0.tipoPago === "contado") return { ...p0, pagoUnico: { ...p0.pagoUnico, valor: planes.reduce((a, p) => a + v(p.pagoUnico), 0), pagado: todos("pagoUnico") } };
  const suma = (k) => planes.reduce((a, p) => a + v(p[k]), 0);
  return { ...p0, anticipo: { ...p0.anticipo, valor: suma("anticipo") || "", pagado: todos("anticipo") }, intermedio: { ...p0.intermedio, valor: p0.intermedio?.activo ? suma("intermedio") : p0.intermedio?.valor, pagado: todos("intermedio") }, final: { ...p0.final, valor: suma("final") || "", pagado: todos("final") } };
}
function tramosDePagoSolicitud(s) {
  const confirmados = s.items.filter((it) => planConfirmadoItem(s, it));
  if (s.tipo === "servicio" && confirmados.length > 1 && confirmados.length === s.items.length && planesEquivalentes(confirmados.map((it) => ({ plan: planOficialItem(s, it) })))) {
    return tramosDePago(unirPlanesPago(confirmados.map((it) => planOficialItem(s, it))));
  }
  return s.items.flatMap((it) => (planConfirmadoItem(s, it) ? tramosDePago(planOficialItem(s, it)).map((t) => ({ ...t, itemNombre: s.items.length > 1 ? it.nombre : undefined })) : []));
}
// filas para el calendario y el dashboard: un pago por cada tramo de los planes confirmados; lo que no tiene
// plan confirmado usa la fecha estimada de entrega con su valor (un solo renglón para esos ítems)
function filasPagosSolicitud(s, prov) {
  const filas = [];
  const dias = (fecha) => Math.round((new Date(fecha + "T00:00:00") - new Date(hoy() + "T00:00:00")) / 86400000);
  const sinIva = s.tipo === "servicio";
  tramosDePagoSolicitud(s).forEach((t, i) => {
    if (!(parseFloat(t.valor) > 0) || !t.fecha) return;
    filas.push({ id: `${s.id}-${t.itemNombre || ""}-${t.tipo}-${i}`, solicitudId: s.id, folio: s.folio, proveedor: prov, tipo: t.itemNombre ? `${t.tipo} (${t.itemNombre})` : t.tipo, valor: parseFloat(t.valor), fecha: t.fecha, dias: dias(t.fecha), pagado: !!t.pagado });
  });
  const sinPlan = s.items.filter((it) => !planConfirmadoItem(s, it));
  const totalSinPlan = sinPlan.reduce((acc, it) => acc + totalItemConAiu(it, sinIva), 0);
  if (sinPlan.length && totalSinPlan > 0 && s.fechaEstimada) {
    filas.push({ id: `${s.id}-estimado`, solicitudId: s.id, folio: s.folio, proveedor: prov, tipo: "Sin plan de pagos (fecha de entrega est.)", valor: totalSinPlan, fecha: s.fechaEstimada, dias: dias(s.fechaEstimada), pagado: false });
  }
  return filas;
}
// cuando cambia el total (ej. se ajustó el AIU), reescala proporcionalmente los valores ya puestos
// en el plan para que la suma siga cuadrando exacto con el nuevo total, sin perder las proporciones
function reescalarPlanPago(pagos, totalNuevo) {
  if (pagos.tipoPago === "contado") return { ...pagos, pagoUnico: { ...pagos.pagoUnico, valor: totalNuevo } };
  const programado = totalPagado(pagos);
  if (!(programado > 0)) return pagos;
  const factor = totalNuevo / programado;
  if (!isFinite(factor) || factor <= 0) return pagos;
  return {
    ...pagos,
    anticipo: { ...pagos.anticipo, valor: pagos.anticipo.valor ? r2(parseFloat(pagos.anticipo.valor) * factor) : pagos.anticipo.valor },
    intermedio: { ...pagos.intermedio, valor: pagos.intermedio.valor ? r2(parseFloat(pagos.intermedio.valor) * factor) : pagos.intermedio.valor },
    final: { ...pagos.final, valor: pagos.final.valor ? r2(parseFloat(pagos.final.valor) * factor) : pagos.final.valor },
  };
}
// Cuando cambia el total de un ítem (AIU, precio o descuento negociado, otro proveedor ganador, cotización general…), su plan de pagos se
// reajusta solo —mismas proporciones y fechas— para que siga cuadrando con el nuevo total, sin depender de que alguien abra el panel de pagos.
// Si el plan ya estaba confirmado, queda ajustado pero «por confirmar» otra vez (el valor cambió). No toca planes con pagos ya hechos ni
// solicitudes cuya orden ya se envió (ahí aplica el flujo de cambio de orden).
function ajustarPlanesPorCambioDeTotal(solicitudPrev, itemsNuevos) {
  const sinIva = solicitudPrev.tipo === "servicio";
  if (["oc_enviada", "recepcion", "completada", "rechazada"].includes(solicitudPrev.status)) return { items: itemsNuevos, ajustados: [], reconfirmar: [] };
  const ajustados = [], reconfirmar = [];
  const items = itemsNuevos.map((it) => {
    const prev = (solicitudPrev.items || []).find((x) => x.id === it.id);
    const plan = it.pagos;
    if (!prev || !planTieneValores(plan) || ["pagoUnico", "anticipo", "intermedio", "final"].some((k) => plan[k]?.pagado)) return it;
    const totalAntes = totalItemConAiu(prev, sinIva), totalAhora = totalItemConAiu(it, sinIva);
    if (!(totalAhora > 0) || Math.abs(totalAhora - totalAntes) < 0.5 || Math.abs(totalAhora - totalPagado(plan)) < 0.5) return it;
    const nuevo = { ...it, pagos: reescalarPlanPago({ ...planPagosVacio(), ...plan }, totalAhora) };
    ajustados.push(it.nombre);
    if (it.pagosConfirmados) { nuevo.pagosConfirmados = false; delete nuevo.pagosConfirmadosPor; reconfirmar.push(it.nombre); }
    return nuevo;
  });
  return { items, ajustados, reconfirmar };
}
// total real de UN ítem (Costo Directo + su propio AIU, con el mismo respaldo cotización→ítem que
// usa el cálculo general) — es la base contra la que debe cuadrar el plan de pagos de ese ítem
function totalItemConAiu(item, sinIva) {
  const d = desgloseItem(item, sinIva);
  if (!sinIva) return d.total;
  const cot = item.cotizaciones?.length ? item.cotizaciones[idxCotizacionActiva(item, true)] : null;
  return aiuYIvaServicio(d.subtotal, cot, item.aiu).total;
}
// valida que las fechas del plan de pagos queden en orden creciente: anticipo ≤ intermedio (si aplica) ≤ final
// devuelve un mensaje de error, o null si está bien
function validarOrdenFechas(pagos, campo, nuevaFecha) {
  const anticipo = campo === "anticipo" ? nuevaFecha : pagos.anticipo.fecha;
  const intermedio = campo === "intermedio" ? nuevaFecha : pagos.intermedio.fecha;
  const final = campo === "final" ? nuevaFecha : pagos.final.fecha;
  const hayIntermedio = pagos.intermedio.activo || campo === "intermedio";
  if (anticipo && final && anticipo > final) return "La fecha del anticipo no puede ser posterior a la del pago final.";
  if (hayIntermedio && anticipo && intermedio && anticipo > intermedio) return "La fecha del anticipo no puede ser posterior a la del pago intermedio.";
  if (hayIntermedio && intermedio && final && intermedio > final) return "La fecha del pago intermedio no puede ser posterior a la del pago final.";
  return null;
}
// evita porcentajes negativos o absurdamente altos (ej. AIU) — deja vacío o cualquier número entre 0 y 100
function pctValido(val) {
  if (val === "") return "";
  const n = parseFloat(val);
  if (isNaN(n)) return "";
  if (n < 0) return 0;
  if (n > 100) return 100;
  return val;
}
// duración legible entre dos timestamps ISO
function duracion(iniISO, finISO) {
  if (!iniISO || !finISO) return "—";
  const ms = new Date(finISO) - new Date(iniISO);
  if (ms < 0) return "—";
  const mins = Math.floor(ms / 60000);
  if (mins < 60) return `${mins} min`;
  const horas = Math.floor(mins / 60);
  if (horas < 24) return `${horas} h ${mins % 60} min`;
  const dias = Math.floor(horas / 24);
  return `${dias} d ${horas % 24} h`;
}

/* ---------------------------------------------------------
   PERMISOS — configurables desde la app (Catálogo → Permisos),
   ya no están fijos en el código. Administrador siempre tiene
   todo, sin excepción, para que nunca se pueda quedar sin acceso.
--------------------------------------------------------- */
const PERMISOS_DISPONIBLES = [
  { key: "aprobar_director", label: "Aprobar como director de área" },
  { key: "aprobar_financiera", label: "Aprobar como Dirección Financiera" },
  { key: "aprobar_gerencia", label: "Aprobar como Gerencia" },
  { key: "gestionar_cotizaciones", label: "Gestionar cotizaciones y cuadro comparativo" },
  { key: "editar_pagos", label: "Editar y confirmar el plan de pagos (por ítem, en compras y servicios)" },
  { key: "ver_catalogos", label: "Ver el Catálogo" },
  { key: "ver_todas_solicitudes", label: "Ver todas las solicitudes (no solo las propias)" },
  { key: "reabrir_solicitudes", label: "Reabrir solicitudes rechazadas" },
  { key: "ver_historico", label: "Ver histórico de compras" },
  { key: "ver_mis_pendientes", label: "Ver la pantalla \"Mis pendientes\"" },
  { key: "ver_calendario_pagos", label: "Ver el Calendario de pagos" },
  { key: "ver_ordenes_enviadas", label: "Ver el reporte de Órdenes enviadas a proveedores" },
  { key: "ver_plan_inversion", label: "Ver el Cronograma de pagos" },
  { key: "crear_plan_inversion", label: "Crear nuevos cronogramas de pago (botón \"Nuevo plan\")" },
  { key: "editar_plan_inversion", label: "Editar el Cronograma de pagos (fechas y montos)" },
  { key: "editar_pagos_finales", label: "Modificar fechas y montos finales de pago después de emitida la orden (Dirección Financiera / Contabilidad)" },
  { key: "ver_reportabilidad", label: "Ver todos los reportes a autoridades (Reportabilidad). Quien sea responsable o revisor de un reporte siempre ve el suyo" },
  { key: "asignar_reportabilidad", label: "Asignar o cambiar el responsable y los revisores de un reporte a autoridades (jefes / directores). Incluye ver todos los reportes" },
  { key: "ver_proyectos", label: "Ver todos los proyectos y actividades (Seguimiento). Quien sea responsable o director de un proyecto, o tenga actividades asignadas, siempre ve lo suyo" },
  { key: "configurar_resumen_proyectos", label: "Cambiar el día y la hora del resumen semanal por correo de Seguimiento (el Administrador siempre puede)" },
  { key: "gestionar_proyectos", label: "Crear proyectos y gestionar todas sus actividades: crear, editar, aprobar o reabrir (Compras y Administrador ya lo tienen)" },
  { key: "gestionar_reportabilidad", label: "Crear, editar, importar y eliminar reportes a autoridades (Reportabilidad)" },
  { key: "ver_evaluaciones_proveedores", label: "Ver el reporte de Evaluación de proveedores" },
];

// mapa en memoria { [rol]: { [permiso]: true } } — se sincroniza cada vez que se
// cargan/actualizan los permisos desde Supabase (ver App()). Así todas las
// funciones de abajo consultan el permiso sin que el resto del código cambie.
let __permisosPorRol = {};
function construirMapaPermisos(lista) {
  const mapa = {};
  (lista || []).forEach((p) => {
    if (!mapa[p.rol]) mapa[p.rol] = {};
    mapa[p.rol][p.permiso] = !!p.activo;
  });
  return mapa;
}
function tienePermiso(rol, permiso) {
  if (rol === "Administrador") return true;
  return !!__permisosPorRol[rol]?.[permiso];
}

const tieneAreaACargo = (u, areaId) => u.areaId === areaId || (u.areasAdicionales || []).includes(areaId);
// Director responsable de cada área (se asigna en Catálogo → Áreas). Se guarda en memoria como los permisos, para que
// todas las funciones que deciden "quién aprueba" lo consulten sin tener que pasar la lista de áreas a todas partes.
let __directorPorArea = {};
const construirMapaDirectores = (areas) => Object.fromEntries((areas || []).filter((a) => a.directorId).map((a) => [a.id, a.directorId]));
const ROLES_DIRECTOR = ["Director de Área", "Jefe de Área y Director"];
// quiénes pueden ser el director responsable de un área: además de los directores de área, la cabeza de una dirección puede tener
// otro rol (el gerente general tiene rol Gerencia; quien lleva la Dirección Financiera, rol Dirección Financiera)
const ROLES_ASIGNABLES_DIRECTOR = ["Director de Área", "Jefe de Área y Director", "Dirección Financiera", "Gerencia"];
// se muestra en la pantalla para poder confirmar qué versión de la app está publicada
const MODO_DEMO = import.meta.env.VITE_MODO_DEMO === 'true'; // solo se activa en el proyecto de demostración
const VERSION_APP = "novedades v172";
// ¿esta persona es el director de esa área? Con director asignado en el área: solo esa persona. Sin asignar (áreas que
// todavía no lo tienen): el criterio de antes — alguien con rol de director que tenga esa área a cargo.
const esDirectorDeArea = (u, areaId) => (__directorPorArea[areaId] ? __directorPorArea[areaId] === u.id : ROLES_DIRECTOR.includes(u.rol) && tieneAreaACargo(u, areaId));
const directorDelArea = (areaId, usuarios) => (__directorPorArea[areaId] ? usuarios.find((u) => u.id === __directorPorArea[areaId]) || null : usuarios.find((u) => esDirectorDeArea(u, areaId)) || null);
const puedeAprobarDirector = (u, s) => u.rol === "Administrador" || (tienePermiso(u.rol, "aprobar_director") && esDirectorDeArea(u, s.areaId));
// mapeo de la tabla "areas": director_id solo viaja si hay director o si la columna ya existe (así no falla antes de correr el SQL)
// las tres direcciones de la empresa: cada área del Catálogo se asigna a una
const DIRECCIONES = ["Dirección Operativa", "Dirección Administrativa y Financiera", "Dirección de Asuntos Legales"];
const areaDesdeDb = (r) => ({ id: r.id, nombre: r.nombre, presupuesto: r.presupuesto_mensual, directorId: r.director_id || "", direccion: r.direccion || "", _hayColDirector: r.director_id !== undefined, _hayColDireccion: r.direccion !== undefined });
const areaHaciaDb = (r) => ({ id: r.id, nombre: r.nombre, presupuesto_mensual: Number(r.presupuesto) || 0, ...((r.directorId || r._hayColDirector) ? { director_id: r.directorId || null } : {}), ...((r.direccion || r._hayColDireccion) ? { direccion: r.direccion || null } : {}) });
const puedeGestionarCotizaciones = (u) => tienePermiso(u.rol, "gestionar_cotizaciones");
const puedeAprobarFinanciera = (u) => tienePermiso(u.rol, "aprobar_financiera");
const puedeAprobarGerencia = (u) => tienePermiso(u.rol, "aprobar_gerencia");
// ¿el rechazo lo hizo Dirección Financiera o Gerencia? Esos rechazos los ve y los reabre solo Compras
function rechazoDeFinanzas(solicitud) {
  if (solicitud.firmas?.gerencia?.aprobado === false || solicitud.firmas?.financiera?.aprobado === false) return true;
  const origen = solicitud.ultimoRechazo?.pasoOrigen;
  if (origen) return ["aprobacion_financiera", "aprobacion_gerencia"].includes(origen);
  const h = (solicitud.historialEstados || []).map((x) => x.status); const i = h.lastIndexOf("rechazada");
  return i > 0 && ["aprobacion_financiera", "aprobacion_gerencia"].includes(h[i - 1]);
}
const puedeReabrir = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "reabrir_solicitudes");
// determina en qué paso quedó marcada como rechazada, para poder reabrirla justo ahí
function pasoDelRechazo(solicitud) {
  // paso donde se rechazó: lo guarda el propio rechazo (pasoOrigen); en rechazos anteriores se deduce del historial (el estado
  // inmediatamente anterior a la última "rechazada")
  const hist = solicitud.historialEstados || [];
  let origen = solicitud.ultimoRechazo?.pasoOrigen || null;
  if (!origen) { const i = hist.map((h) => h.status).lastIndexOf("rechazada"); if (i > 0) origen = hist[i - 1].status; }
  if (origen === "aprobacion_jefe") origen = "aprobacion_director"; // el paso del jefe de área ya no existe
  // una firma marcada "no aprobado" dice quién rechazó: ese paso se reabre y esa firma se reinicia
  // rechazo de Dirección Financiera o Gerencia: lo corrige Compras, así que la solicitud vuelve a «Revisión y cotizaciones»
  // (ahí puede agregar ítems, cargar cotizaciones —también la general— y volver a generar el cuadro comparativo)
  if (solicitud.firmas?.gerencia?.aprobado === false) return { status: "cotizando", campo: "gerencia" };
  if (solicitud.firmas?.financiera?.aprobado === false) return { status: "cotizando", campo: "financiera" };
  if (solicitud.firmas?.director?.aprobado === false) return { status: "aprobacion_director", campo: "director" };
  if (solicitud.firmas?.jefe?.aprobado === false) return { status: "aprobacion_director", campo: "jefe" }; // rechazo hecho en el flujo anterior
  // rechazó Compras (en su revisión, o en cotización / comparativo): vuelve a Compras. Las aprobaciones que ya tenía NO se repiten.
  if (solicitud.revisionCompras?.estado === "rechazada" || origen === "cotizando" || origen === "comparativo") return { status: "aprobacion_director", campo: null, revision: true, reiniciaDirector: true };
  // rechazada en otro paso conocido (orden, enviada, recepción...): se reabre en ese mismo paso
  if (origen && PASOS.some((p) => p.key === origen) && !["solicitud", "rechazada", "completada"].includes(origen)) return { status: origen, campo: null };
  // sin datos de dónde se rechazó: si ya había pasado la aprobación del director, vuelve a Compras; si no, al director
  if (solicitud.firmas?.director?.aprobado === true || solicitud.revisionCompras?.estado === "aprobada") return { status: "aprobacion_director", campo: null, revision: true, reiniciaDirector: true };
  return { status: "aprobacion_director", campo: null };
}
const puedeVerCatalogos = (u) => tienePermiso(u.rol, "ver_catalogos");
const puedeVerTodasSolicitudes = (u) => u.rol === "Consulta de órdenes" || tienePermiso(u.rol, "ver_todas_solicitudes");
const puedeEditarPagos = (u) => tienePermiso(u.rol, "editar_pagos");
const puedeVerMisPendientes = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_mis_pendientes");
const puedeVerCalendarioPagos = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_calendario_pagos");
const ROL_SOLO_ORDENES = "Consulta de órdenes"; // rol de solo lectura: únicamente ve «Gestión integral de OC/OS/OT»
const puedeVerContratos = (u) => u?.rol === "Administrador" || u?.verContratos === "si"; // Administradores y quienes tengan la casilla «Puede ver contratos» (Catálogo → Usuarios)
const puedeVerOrdenesEnviadas = (u) => u.rol === "Administrador" || u.rol === ROL_SOLO_ORDENES || tienePermiso(u.rol, "ver_ordenes_enviadas");
const puedeVerPlanInversion = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_plan_inversion");
const puedeVerTodosReportes = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_reportabilidad") || tienePermiso(u.rol, "gestionar_reportabilidad") || tienePermiso(u.rol, "asignar_reportabilidad");
const puedeAsignarReportes = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "asignar_reportabilidad") || tienePermiso(u.rol, "gestionar_reportabilidad");
const puedeGestionarProyectos = (u) => u.rol === "Administrador" || u.rol === "Compras" || tienePermiso(u.rol, "gestionar_proyectos");
// como las solicitudes: cualquier usuario puede crear proyectos y actividades; solo ve y maneja los suyos
const puedeCrearProyectos = (u) => !!u;
const puedeConfigurarResumenProyectos = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "configurar_resumen_proyectos");
const puedeVerTodosProyectos = (u) => puedeGestionarProyectos(u) || tienePermiso(u.rol, "ver_proyectos");
const puedeGestionarReportes = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "gestionar_reportabilidad");
const puedeCrearPlanInversion = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "crear_plan_inversion");
const puedeEditarPlanInversion = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "editar_plan_inversion");
const puedeEditarPagosFinales = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "editar_pagos_finales");
const puedeVerEvaluaciones = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_evaluaciones_proveedores");

/* ---------------------------------------------------------
   EVALUACIÓN DE PROVEEDORES — formato oficial (Registro Selección y Evaluación de Proveedores)
--------------------------------------------------------- */
const CRITERIOS_EVALUACION = [
  { key: "estandaresCalidad", componente: "Calidad", subcomponente: "Estándares", texto: "Cumplimiento con estándares de calidad establecidos por la empresa (certificados de conformidad)", peso: 0.06 },
  { key: "condicionesTecnicas", componente: "Calidad", subcomponente: "Estándares", texto: "Cumplimiento con las condiciones técnicas requeridas", peso: 0.06 },
  { key: "atencion", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Atención", peso: 0.06 },
  { key: "tiempoEntrega", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Tiempo de entrega (una vez recibida la solicitud, entrega rápidamente el producto o servicio)", peso: 0.08 },
  { key: "servicioPostventa", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Servicio postventa", peso: 0.06 },
  { key: "stockDisponible", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Mantiene producto en stock o disponible para el servicio", peso: 0.04 },
  { key: "sgc", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Posee sistema de Gestión de la Calidad (certificado, en proceso o no tiene)", peso: 0.04 },
  { key: "atencionQuejas", componente: "Calidad", subcomponente: "Servicio al cliente", texto: "Atiende oportunamente las quejas y solicitudes", peso: 0.08 },
  { key: "sgSst", componente: "HSE", subcomponente: "Seguridad y salud en el trabajo", texto: "Cuenta con Sistema de Gestión en Seguridad y Salud en el Trabajo (SG-SST) implementado y funcionando", peso: 0.10 },
  { key: "envioSgSst", componente: "HSE", subcomponente: "Seguridad y salud en el trabajo", texto: "Envía oportunamente los requerimientos de SG-SST (procedimientos, certificados, fichas MSDS, etc.)", peso: 0.09 },
  { key: "politicasHseq", componente: "HSE", subcomponente: "Seguridad y salud en el trabajo", texto: "Cumple oportunamente las políticas de HSEQ (utilización EPP, inducción, procedimientos)", peso: 0.07 },
  { key: "licenciaAmbiental", componente: "HSE", subcomponente: "Gestión ambiental", texto: "Dispone de una Licencia Ambiental (si aplica)", peso: 0.09 },
  { key: "programaPostconsumo", componente: "HSE", subcomponente: "Gestión ambiental", texto: "Cuenta y brinda un programa de postconsumo (tóners, cartuchos, baterías, aceite usado, llantas, pilas, residuos electrónicos, residuos de iluminación)", peso: 0.08 },
  { key: "programaResiduos", componente: "HSE", subcomponente: "Gestión ambiental", texto: "Dispone de un programa de disposición de residuos (si aplica)", peso: 0.09 },
];

function evaluacionProveedorVacia() {
  return {
    proveedorId: null, proveedorNombre: "", tipoProveedor: "",
    fechaSeleccion: "", fechaEvaluacion: "",
    nit: "", cc: "", representanteLegal: "", telefono: "", fax: "", email: "",
    ciudad: "", direccion: "", serviciosPresta: "", descripcion: "", marca: "",
    documentos: {},
    criterios: {},
    observaciones: "",
    aprobadoPorCargo: "",
    firmaRealizada: { nombre: null, cargo: null, empresa: null, fecha: null, fotoUrl: null },
    completada: false, fechaCompletado: "",
  };
}

// ---- Criterios de reevaluación (documento «Criterios de evaluación SST · SGC · SGA»): 7 criterios, cada uno Cumple (100%) / Parcial (50%) / No cumple (0%) ----
const CRITERIOS_EVAL_V2 = [
  { key: "C1", sistema: "Calidad", texto: "Conformidad con lo pedido", peso: 0.15,
    cumple: "Cantidad, especificaciones y calidad coinciden con la orden de compra. Sin devoluciones ni reprocesos.",
    parcial: "Diferencia menor (cantidad, referencia o acabado) que el proveedor corrigió sin afectar la operación.",
    noCumple: "No corresponde a lo pedido: hubo rechazo, devolución o el servicio tuvo que repetirse." },
  { key: "C2", sistema: "Calidad", texto: "Oportunidad de la entrega o ejecución", peso: 0.15,
    cumple: "Entregado o ejecutado en la fecha acordada o antes.",
    parcial: "Retraso de hasta 2 días hábiles que no afectó la operación.",
    noCumple: "Retraso mayor a 2 días hábiles o que afectó la operación." },
  { key: "C3", sistema: "Calidad", texto: "Documentación y respuesta ante novedades", peso: 0.10,
    cumple: "Documentos completos y correctos (remisión, factura, certificados o fichas que apliquen) y respuesta oportuna a cualquier novedad.",
    parcial: "Faltó o falló un documento, o la respuesta fue tardía, pero se subsanó.",
    noCumple: "Documentos faltantes sin subsanar o sin respuesta a la novedad." },
  { key: "S1", sistema: "SST", texto: "Cumplimiento de requisitos documentales de SST", peso: 0.15,
    cumple: "Entrega completos y vigentes los documentos de SST exigidos (planilla de seguridad social, aptitud médica, certificados de competencia y permisos o análisis de riesgos cuando aplican).",
    parcial: "Falta o está vencido un documento de SST que se completó antes de iniciar la entrega o ejecución.",
    noCumple: "No presentó los documentos de SST exigidos o están vencidos, y aun así ingresó o ejecutó la labor." },
  { key: "S2", sistema: "SST", texto: "Cumplimiento de requisitos legales en SST", peso: 0.15,
    cumple: "Cumple la normatividad de SST aplicable a la actividad (por ejemplo, Decreto 1072 de 2015 y Resolución 0312 de 2019): personal afiliado a EPS, ARL y pensión, y requisitos de seguridad legalmente exigidos.",
    parcial: "Incumplimiento legal menor que se corrigió en el momento y sin consecuencias.",
    noCumple: "Incumple un requisito legal de SST: personal sin afiliación vigente, sin requisitos exigidos para la labor, o accidente o incidente no reportado." },
  { key: "A1", sistema: "Ambiental", texto: "Cumplimiento de requisitos ambientales", peso: 0.15,
    cumple: "Permisos, fichas técnicas o de datos de seguridad entregados, y residuos y empaques gestionados según los lineamientos de la empresa.",
    parcial: "Un requisito ambiental incompleto o tardío que se corrigió.",
    noCumple: "No entregó permisos o fichas exigidos, o dejó residuos o empaques sin gestionar." },
  { key: "A2", sistema: "Ambiental", texto: "Prevención de impactos ambientales", peso: 0.15,
    cumple: "Sin derrames, fugas, vertimientos ni ruido excesivo; deja el área limpia y ordenada.",
    parcial: "Impacto menor (por ejemplo, un derrame pequeño) controlado de inmediato.",
    noCumple: "Impacto ambiental no controlado o residuos abandonados." },
];
const PESO_SISTEMA_EVAL = { Calidad: 0.40, SST: 0.30, Ambiental: 0.30 };
const FACTOR_CALIFICACION_V2 = { cumple: 1, parcial: 0.5, no_cumple: 0 };
const ETIQUETA_CALIFICACION_V2 = { cumple: "Cumple (100%)", parcial: "Parcial (50%)", no_cumple: "No cumple (0%)" };
// una evaluación es del formato nuevo si tiene calificaciones de los criterios nuevos; las anteriores (14 criterios, 1-10) se siguen leyendo igual
const esEvaluacionV2 = (criterios) => !criterios || !Object.keys(criterios).some((k) => CRITERIOS_EVALUACION.some((c) => c.key === k));

// puntaje 0-1: formato nuevo = suma de (100% / 50% / 0%) × peso de cada criterio; formato anterior = suma de calificación/10 × peso
function puntajeEvaluacion(criterios) {
  let total = 0;
  if (esEvaluacionV2(criterios)) {
    CRITERIOS_EVAL_V2.forEach((c) => { total += (FACTOR_CALIFICACION_V2[criterios?.[c.key]] ?? 0) * c.peso; });
    return total;
  }
  CRITERIOS_EVALUACION.forEach((c) => { const v = parseFloat(criterios?.[c.key]); if (v > 0) total += (v / 10) * c.peso; });
  return total;
}
const ESCALA_CONFIABILIDAD = {
  "Confiable": { rango: "≥ 80%", accion: "Mantener como proveedor aprobado.", seguimiento: "Reevaluar después de la próxima compra. Si algún criterio quedó en «No cumple», informarlo al proveedor y registrar la novedad." },
  "Medio Confiable": { rango: "51% a 79%", accion: "Mantener con seguimiento: comunicar al proveedor los criterios deficientes y pedir un compromiso de mejora.", seguimiento: "Verificar la mejora en la próxima compra. Si repite «Medio confiable» en dos compras seguidas, abrir acción en el formato FR-PR-GS-06-02." },
  "Poco Confiable": { rango: "≤ 50%", accion: "Suspender nuevas compras hasta que el proveedor presente un plan de corrección. Abrir acción correctiva (FR-PR-GS-06-02) e informar a Compras y al líder del proceso.", seguimiento: "Reaprobar solo con evidencia de la corrección y una nueva evaluación en «Medio confiable» o «Confiable». Si es proveedor crítico, informar a la Gerencia." },
};
function clasificacionConfianza(pct) {
  if (pct >= 80) return { texto: "Confiable", tone: "green" };
  if (pct > 50) return { texto: "Medio Confiable", tone: "amber" };
  return { texto: "Poco Confiable", tone: "red" };
}
// true si se calificaron todos los criterios (obligatorio para poder completar la solicitud)
function evaluacionProveedorCompleta(ev) {
  if (!ev) return false;
  if (esEvaluacionV2(ev.criterios)) return CRITERIOS_EVAL_V2.every((c) => FACTOR_CALIFICACION_V2[ev.criterios?.[c.key]] !== undefined);
  return CRITERIOS_EVALUACION.every((c) => parseFloat(ev.criterios?.[c.key]) > 0);
}

const puedeVerHistorico = (u) => tienePermiso(u.rol, "ver_historico");

/* ---------------------------------------------------------
   DATOS SEMILLA
--------------------------------------------------------- */
function planPagosVacio() { return { tipoPago: "plan", pagoUnico: { valor: "", fecha: "" }, anticipo: { valor: "", fecha: "" }, intermedio: { activo: false, valor: "", fecha: "" }, final: { valor: "", fecha: "" } }; }

function datosSemilla() {
  const s1 = {
    id: nextId(), folio: "SOL-1001", tipo: "compra", empresaId: "emp1", areaId: "produccion",
    solicitanteId: "u1", fechaCreacion: "2026-07-20", fechaEstimada: "2026-08-05",
    objetivo: "Garantizar el abastecimiento de sal industrial para el proceso de tinturado.",
    justificacion: "El inventario actual cubre solo 5 días de producción; se requiere reposición para no detener la línea.",
    conceptoGastoId: "cg1",
    status: "comparativo",
    revisionCompras: { estado: "aprobada", observacion: "Cantidades correctas.", usuario: "Paula Zapata", fecha: "2026-07-21" },
    items: [{
      id: nextId(), itemCatalogoId: "i1", nombre: "Sal industrial", cantidad: 50, unidad: "libra",
      precioEstimado: 2000, ivaEstimado: 19,
      cotizaciones: [
        { proveedorId: "p1", unidadCotizada: "kilo", factorConversion: 2.2, precioUnitario: 4200, precioFinal: 4100, diasEntrega: 3, condicionesScore: 7, ivaPct: 19, archivoNombre: "cot_norte.pdf" },
        { proveedorId: "p2", unidadCotizada: "libra", factorConversion: 1, precioUnitario: 1900, precioFinal: "", diasEntrega: 5, condicionesScore: 8, ivaPct: 19, archivoNombre: "cot_andinos.pdf" },
        { proveedorId: "p3", unidadCotizada: "kilo", factorConversion: 2.2, precioUnitario: 4400, precioFinal: "", diasEntrega: 2, condicionesScore: 6, ivaPct: 19, archivoNombre: "" },
      ],
      cotizacionSeleccionada: null, observacionSeleccion: "",
    }],
    firmas: {
      solicitante: { nombre: "Jhonatan Thomas", fecha: "2026-07-20", fotoUrl: null },
      jefe: { aprobado: true, nombre: "Laura Restrepo", fecha: "2026-07-21", observacion: "De acuerdo, es insumo crítico.", fotoUrl: null },
      financiera: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      gerencia: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
    },
    pagosSugeridos: { anticipo: { valor: 40000, fecha: "2026-08-01" }, intermedio: { activo: false, valor: "", fecha: "" }, final: { valor: 60000, fecha: "2026-08-10" } },
    pagos: planPagosVacio(),
    pagosConfirmados: false,
    ocEnviada: { ordenesProveedor: [] },
    prioridad: null,
    evaluacionProveedor: evaluacionProveedorVacia(),
    recepcion: { archivos: [], comentario: "", recibidoSatisfaccion: false, usuario: "", fecha: "" },
    historialEstados: [
      { status: "solicitud", fecha: "2026-07-20T09:00:00.000Z" },
      { status: "aprobacion_director", fecha: "2026-07-20T09:05:00.000Z" },
      { status: "cotizando", fecha: "2026-07-21T14:00:00.000Z" },
      { status: "comparativo", fecha: ahoraISO() },
    ],
    notificaciones: [],
  };
  const s2 = {
    id: nextId(), folio: "SOL-1002", tipo: "servicio", empresaId: "emp2", areaId: "sistemas",
    solicitanteId: "u1", fechaCreacion: "2026-07-22", fechaEstimada: "2026-09-15",
    objetivo: "Mantener la disponibilidad y seguridad de la infraestructura de servidores.",
    justificacion: "El contrato de mantenimiento anterior venció; sin este servicio se pierde soporte y garantía del proveedor.",
    conceptoGastoId: "cg4",
    status: "aprobacion_director",
    revisionCompras: { estado: "no_aplica", observacion: "", usuario: "", fecha: "" },
    items: [{
      id: nextId(), itemCatalogoId: "i2", nombre: "Mantenimiento anual servidores", cantidad: 1, unidad: "servicio",
      precioEstimado: 9500000, ivaEstimado: 19, cotizaciones: [], cotizacionSeleccionada: null, observacionSeleccion: "",
    }],
    firmas: {
      solicitante: { nombre: "Jhonatan Thomas", fecha: "2026-07-22", fotoUrl: null },
      jefe: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      financiera: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      gerencia: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
    },
    pagosSugeridos: planPagosVacio(),
    pagos: planPagosVacio(),
    pagosConfirmados: false,
    ocEnviada: { ordenesProveedor: [] },
    prioridad: null,
    evaluacionProveedor: evaluacionProveedorVacia(),
    recepcion: { archivos: [], comentario: "", recibidoSatisfaccion: false, usuario: "", fecha: "" },
    historialEstados: [
      { status: "solicitud", fecha: "2026-07-22T10:00:00.000Z" },
      { status: "aprobacion_director", fecha: "2026-07-22T10:02:00.000Z" },
    ],
    notificaciones: [{ fecha: "2026-07-22T10:02:00.000Z", mensaje: "Correo simulado a Laura Restrepo: tienes una nueva solicitud SOL-1002 pendiente de aprobación." }],
  };
  return [s1, s2];
}

/* ---------------------------------------------------------
   UI GENÉRICOS
--------------------------------------------------------- */
function Badge({ children, tone = "slate", title }) {
  const tones = {
    slate: "bg-slate-100 text-slate-700 border-slate-200", green: "bg-emerald-50 text-emerald-700 border-emerald-200",
    amber: "bg-amber-50 text-amber-700 border-amber-200", red: "bg-rose-50 text-rose-700 border-rose-200", blue: "bg-blue-50 text-blue-700 border-blue-200",
  };
  return <span title={title} className={`inline-flex items-center gap-1 px-2 py-0.5 rounded-full text-xs font-medium border cursor-default ${tones[tone]}`}>{children}</span>;
}

function Stepper({ status }) {
  const idx = PASOS_ACTIVOS.findIndex((p) => p.key === status);
  return (
    <div className="flex flex-wrap gap-2">
      {PASOS_ACTIVOS.map((p, i) => {
        const done = i < idx, current = i === idx;
        return (
          <div key={p.key} className={`flex items-center gap-1.5 px-2.5 py-1 rounded-md text-xs font-medium border
            ${current ? "bg-indigo-600 text-white border-indigo-600" : done ? "bg-indigo-50 text-indigo-700 border-indigo-200" : "bg-slate-50 text-slate-400 border-slate-200"}`}>
            {done ? <CheckCircle2 size={13} /> : current ? <Clock size={13} /> : null}{p.label}
          </div>
        );
      })}
    </div>
  );
}

function FirmaBlock({ rol, firma }) {
  if (!firma?.nombre) return (
    <div className="border border-dashed border-slate-200 rounded-lg p-3 text-center text-xs text-slate-400">
      <PenTool size={14} className="mx-auto mb-1" /> Firma {rol} pendiente
    </div>
  );
  return (
    <div className="border border-slate-200 rounded-lg p-3">
      <div className="text-[11px] text-slate-400 mb-1">Firma {rol}</div>
      {firma.fotoUrl ? (
        <ImagenPrivada path={firma.fotoUrl} alt={`firma ${rol}`} className="h-10 object-contain mb-1" />
      ) : (
        <div className="font-serif italic text-slate-700 text-base border-b border-slate-300 pb-1 mb-1">{firma.nombre}</div>
      )}
      <div className="text-[11px] text-slate-400">{firma.nombre}{firma.cargo && ` · ${firma.cargo}`}{firma.empresa && ` · ${firma.empresa}`} · {firma.fecha}{firma.aprobado === false ? " · Rechazado" : firma.aprobado ? " · Aprobado" : ""}</div>
      {firma.observacion && <div className="text-xs text-slate-500 mt-1 italic">"{firma.observacion}"</div>}
    </div>
  );
}

// input de archivo: sube de verdad a Supabase Storage y guarda la URL pública resultante
// muestra una imagen guardada en el bucket privado, resolviendo su URL temporal al montar
function ImagenPrivada({ path, alt, className }) {
  const [url, setUrl] = useState(null);
  useEffect(() => {
    let vivo = true;
    if (path) obtenerUrlFirmada(path).then((u) => { if (vivo) setUrl(u); });
    else setUrl(null);
    return () => { vivo = false; };
  }, [path]);
  if (!path) return null;
  return url ? <img src={url} alt={alt || ""} className={className} /> : <div className={`${className} bg-slate-100 animate-pulse rounded`} />;
}

// enlace que resuelve la URL temporal justo al hacer clic (no queda expuesta en el HTML)
// las actas de recibo antiguas eran solo la ruta (texto); las nuevas son {id, url, itemId} para poder asociarlas a un ítem
const urlActa = (a) => (typeof a === "string" ? a : a?.url || "");
const itemIdActa = (a) => (typeof a === "string" ? null : a?.itemId || null);
function EnlacePrivado({ path, children, className, title }) {
  const [cargando, setCargando] = useState(false);
  const abrir = async () => {
    if (!path) return;
    setCargando(true);
    const url = await obtenerUrlFirmada(path);
    setCargando(false);
    if (url) window.open(url, "_blank", "noopener,noreferrer");
    else alert("No se pudo abrir el archivo.");
  };
  return <button type="button" onClick={abrir} disabled={cargando} title={title} className={className}>{cargando ? "..." : children}</button>;
}

// descarga el archivo privado a la computadora (en vez de abrirlo en otra pestaña); si el navegador no deja, lo abre
function DescargarPrivado({ path, className, children = "descargar" }) {
  const [cargando, setCargando] = useState(false);
  const bajar = async () => {
    if (!path) return;
    setCargando(true);
    try {
      const url = await obtenerUrlFirmada(path);
      if (!url) { alert("No se pudo descargar el archivo."); return; }
      const nombre = decodeURIComponent(String(path).split("/").pop().split("?")[0].replace(/^\d+_/, "")) || "archivo";
      try {
        const resp = await fetch(url);
        if (!resp.ok) throw new Error("http " + resp.status);
        const blob = await resp.blob();
        const enlace = document.createElement("a");
        enlace.href = URL.createObjectURL(blob); enlace.download = nombre; document.body.appendChild(enlace); enlace.click(); enlace.remove();
        setTimeout(() => URL.revokeObjectURL(enlace.href), 1000);
      } catch { window.open(url, "_blank", "noopener,noreferrer"); }
    } finally { setCargando(false); }
  };
  return <button type="button" onClick={bajar} disabled={cargando} className={className}>{cargando ? "..." : children}</button>;
}

function AdjuntarArchivo({ nombre, onSeleccionar, label, small, carpeta, soloPdf, descargable, acepta }) {
  const [subiendo, setSubiendo] = useState(false);
  const manejar = async (file) => {
    if (soloPdf && file.type !== "application/pdf" && !file.name.toLowerCase().endsWith(".pdf")) { alert("Este archivo debe ser un PDF."); return; }
    if (!archivoDentroDelLimite(file)) { alert(`El archivo pesa más de ${TAMANO_MAXIMO_MB} MB. Sube uno más liviano.`); return; }
    setSubiendo(true);
    const ruta = await subirArchivo(file, carpeta || "adjuntos");
    setSubiendo(false);
    if (ruta) onSeleccionar(ruta);
  };
  // "nombre" ahora es la ruta guardada en Storage; mostramos solo el nombre del archivo (sin el prefijo de fecha)
  const mostrar = nombre ? decodeURIComponent(nombre.split("/").pop().replace(/^\d+_/, "")) : null;
  return (
    <span className="inline-flex items-center gap-1.5">
      <label className={`inline-flex items-center gap-1.5 border border-dashed border-slate-300 rounded-md px-2 py-1 cursor-pointer text-slate-500 hover:border-indigo-400 hover:text-indigo-600 ${small ? "text-[11px]" : "text-xs"}`}>
        <Paperclip size={small ? 11 : 13} />
        {subiendo ? <span>Subiendo...</span> : mostrar ? <span className="truncate max-w-[120px]">{mostrar}</span> : <span>{label || "Adjuntar archivo"}</span>}
        <input type="file" accept={acepta || (soloPdf ? ".pdf" : ".pdf,image/*")} className="hidden" disabled={subiendo} onChange={(e) => e.target.files[0] && manejar(e.target.files[0])} />
      </label>
      {nombre && !subiendo && <EnlacePrivado path={nombre} className={`text-indigo-600 underline ${small ? "text-[11px]" : "text-xs"}`}>ver</EnlacePrivado>}
      {nombre && !subiendo && descargable && <DescargarPrivado path={nombre} className={`text-indigo-600 underline ${small ? "text-[11px]" : "text-xs"}`} />}
    </span>
  );
}

// visor de fotos a pantalla completa: zoom con la rueda o los botones, arrastrar para moverse, doble clic para acercar, flechas para cambiar de foto
function VisorFotos({ paths, inicio = 0, onCerrar }) {
  const [i, setI] = useState(inicio);
  const [url, setUrl] = useState(null);
  const [zoom, setZoom] = useState(1);
  const [pos, setPos] = useState({ x: 0, y: 0 });
  const arrastre = useRef(null);
  const reset = () => { setZoom(1); setPos({ x: 0, y: 0 }); };
  const cambiarZoom = (z) => { const n = Math.min(6, Math.max(1, z)); setZoom(n); if (n === 1) setPos({ x: 0, y: 0 }); };
  useEffect(() => { let vivo = true; setUrl(null); reset(); obtenerUrlFirmada(paths[i]).then((u) => { if (vivo) setUrl(u); }); return () => { vivo = false; }; }, [paths[i]]); // por ruta, no por lista: al recargar la solicitud la foto no parpadea ni pierde el zoom
  const ir = (d) => setI((x) => (x + d + paths.length) % paths.length);
  useEffect(() => {
    const tecla = (e) => {
      if (e.key === "Escape") onCerrar();
      else if (e.key === "ArrowRight" && paths.length > 1) ir(1);
      else if (e.key === "ArrowLeft" && paths.length > 1) ir(-1);
      else if (e.key === "+" || e.key === "=") setZoom((z) => Math.min(6, z + 0.5));
      else if (e.key === "-") { setZoom((z) => { const n = Math.max(1, z - 0.5); if (n === 1) setPos({ x: 0, y: 0 }); return n; }); }
    };
    window.addEventListener("keydown", tecla);
    return () => window.removeEventListener("keydown", tecla);
  }, [paths.length]);
  const btn = "w-9 h-9 rounded-full bg-white/15 hover:bg-white/30 text-white text-lg leading-none flex items-center justify-center";
  return (
    <div className="fixed inset-0 z-[200] bg-black/85 flex flex-col" onClick={(e) => { e.stopPropagation(); onCerrar(); }} role="dialog" aria-label="Vista previa de la foto">
      <div className="flex items-center justify-between gap-3 px-4 py-3 text-white" onClick={(e) => e.stopPropagation()}>
        <span className="text-xs text-white/70">{paths.length > 1 ? `Foto ${i + 1} de ${paths.length}` : "Foto"} · {Math.round(zoom * 100)}%</span>
        <div className="flex items-center gap-2">
          <button type="button" className={btn} title="Alejar" onClick={() => cambiarZoom(zoom - 0.5)}>−</button>
          <button type="button" className={btn} title="Acercar" onClick={() => cambiarZoom(zoom + 0.5)}>+</button>
          <button type="button" className="h-9 px-3 rounded-full bg-white/15 hover:bg-white/30 text-xs" onClick={reset}>Tamaño original</button>
          {url && <a href={url} target="_blank" rel="noopener noreferrer" className="h-9 px-3 rounded-full bg-white/15 hover:bg-white/30 text-xs flex items-center">Abrir aparte</a>}
          <button type="button" className={btn} title="Cerrar (Esc)" onClick={onCerrar}>×</button>
        </div>
      </div>
      <div
        className="flex-1 min-h-0 relative flex items-center justify-center overflow-hidden select-none"
        style={{ touchAction: "none", cursor: zoom > 1 ? (arrastre.current ? "grabbing" : "grab") : "zoom-in" }}
        onWheel={(e) => { e.stopPropagation(); cambiarZoom(zoom + (e.deltaY < 0 ? 0.25 : -0.25)); }}
        onMouseDown={(e) => { if (zoom > 1) arrastre.current = { x: e.clientX - pos.x, y: e.clientY - pos.y }; }}
        onMouseMove={(e) => { if (arrastre.current) setPos({ x: e.clientX - arrastre.current.x, y: e.clientY - arrastre.current.y }); }}
        onMouseUp={() => { arrastre.current = null; }}
        onMouseLeave={() => { arrastre.current = null; }}
        onClick={(e) => { e.stopPropagation(); if (e.target === e.currentTarget) onCerrar(); }}
      >
        {url ? (
          <img
            src={url} alt="Foto del ítem" draggable={false}
            onClick={(e) => e.stopPropagation()}
            onDoubleClick={() => (zoom > 1 ? reset() : cambiarZoom(2.5))}
            style={{ transform: `translate(${pos.x}px, ${pos.y}px) scale(${zoom})`, transition: arrastre.current ? "none" : "transform 0.12s" }}
            className="max-h-full max-w-full object-contain"
          />
        ) : <span className="text-white/60 text-sm">Cargando foto...</span>}
        {paths.length > 1 && (
          <>
            <button type="button" className={`${btn} absolute left-3 top-1/2 -translate-y-1/2`} title="Anterior" onClick={(e) => { e.stopPropagation(); ir(-1); }}>‹</button>
            <button type="button" className={`${btn} absolute right-3 top-1/2 -translate-y-1/2`} title="Siguiente" onClick={(e) => { e.stopPropagation(); ir(1); }}>›</button>
          </>
        )}
      </div>
      <div className="text-center text-[11px] text-white/50 py-2">Rueda del mouse para acercar · arrastra para moverte · doble clic para ampliar</div>
    </div>
  );
}
// foto guardada en Storage privado: pide su enlace firmado y la muestra pequeña; al hacer clic se abre el visor con zoom
function MiniaturaPrivada({ path, onQuitar, onAbrir }) {
  const [url, setUrl] = useState(null);
  useEffect(() => { let vivo = true; obtenerUrlFirmada(path).then((u) => { if (vivo) setUrl(u); }); return () => { vivo = false; }; }, [path]);
  return (
    <div className="relative">
      <button type="button" onClick={() => url && onAbrir && onAbrir()} title="Ampliar foto" className="block h-14 w-14 rounded-md border border-slate-200 bg-slate-50 overflow-hidden flex items-center justify-center cursor-zoom-in">
        {url ? <img src={url} alt="Foto del ítem" className="h-full w-full object-cover" /> : <Camera size={16} className="text-slate-300" />}
      </button>
      {onQuitar && <button type="button" onClick={onQuitar} title="Quitar foto" className="absolute -top-1.5 -right-1.5 bg-white border border-slate-200 rounded-full w-4 h-4 text-[10px] leading-none text-slate-500 hover:text-rose-600">×</button>}
    </div>
  );
}
// fotos de apoyo de un ítem (para que Compras identifique bien lo que se necesita)
function FotosItem({ fotos = [], onChange, editable }) {
  const [subiendo, setSubiendo] = useState(false);
  const [visor, setVisor] = useState(null);
  const agregar = async (lista) => {
    setSubiendo(true);
    const nuevas = [];
    for (const file of Array.from(lista)) {
      if (!file.type.startsWith("image/")) { alert(`«${file.name}» no es una foto.`); continue; }
      if (!archivoDentroDelLimite(file)) { alert(`«${file.name}» pesa más de ${TAMANO_MAXIMO_MB} MB. Sube una más liviana.`); continue; }
      const ruta = await subirArchivo(file, "fotos-items");
      if (ruta) nuevas.push(ruta);
    }
    setSubiendo(false);
    if (nuevas.length) onChange([...fotos, ...nuevas]);
  };
  if (!editable && !fotos.length) return null;
  return (
    <div className="flex items-center gap-2 flex-wrap">
      {fotos.map((f, n) => <MiniaturaPrivada key={f} path={f} onAbrir={() => setVisor(n)} onQuitar={editable ? () => onChange(fotos.filter((x) => x !== f)) : null} />)}
      {visor !== null && <VisorFotos paths={fotos} inicio={Math.min(visor, fotos.length - 1)} onCerrar={() => setVisor(null)} />}
      {editable && (
        <label className="inline-flex items-center gap-1.5 border border-dashed border-slate-300 rounded-md px-2 py-1 cursor-pointer text-[11px] text-slate-500 hover:border-indigo-400 hover:text-indigo-600">
          <Camera size={12} /> {subiendo ? "Subiendo..." : fotos.length ? "Agregar otra foto" : "Agregar fotos del ítem (opcional)"}
          <input type="file" accept="image/*" multiple className="hidden" disabled={subiendo} onChange={(e) => { if (e.target.files?.length) agregar(e.target.files); e.target.value = ""; }} />
        </label>
      )}
    </div>
  );
}

function CrudTable({ titulo, icon: Icon, columnas, datos, onGuardar, onEliminar, plantilla, currentUser, onImportarVarios }) {
  const [editId, setEditId] = useState(null);
  const [form, setForm] = useState(plantilla);
  const [creando, setCreando] = useState(false);
  const [mensajeImport, setMensajeImport] = useState("");
  const [seleccionados, setSeleccionados] = useState([]);
  const [busq, setBusq] = useState("");
  const [soloPend, setSoloPend] = useState(false);
  const iraForm = () => setTimeout(() => document.getElementById("crud-form")?.scrollIntoView({ behavior: "smooth", block: "center" }), 60);
  const iniciarEdicion = (fila) => { setEditId(fila.id); setForm(fila); setCreando(false); setIntento(false); setErrorGuardar(""); iraForm(); };
  const iniciarCreacion = () => { setEditId(null); setForm(plantilla); setCreando(true); setIntento(false); setErrorGuardar(""); iraForm(); };
  // «Guardar» siempre se puede pulsar: si falta un dato obligatorio, dice cuál es, lo marca en rojo y lleva hasta él (antes el botón
  // solo quedaba apagado, sin explicar por qué)
  const [intento, setIntento] = useState(false);
  const [guardando, setGuardando] = useState(false);
  const [errorGuardar, setErrorGuardar] = useState("");
  const esObligatorio = (c) => !!c.requerido || c.key === columnas[0]?.key;
  const faltantes = columnas.filter((c) => esObligatorio(c) && !String(form[c.key] ?? "").trim());
  const nombreCampo = (c) => c.label.replace(/\s*\([^)]*\)\s*$/, "");
  const limpiarForm = () => { setEditId(null); setCreando(false); setForm(plantilla); setIntento(false); setErrorGuardar(""); };
  const guardar = async () => {
    if (guardando) return;
    setErrorGuardar("");
    if (faltantes.length) {
      setIntento(true);
      document.querySelector(`#crud-form [data-campo="${faltantes[0].key}"]`)?.querySelector("input, select")?.focus();
      return;
    }
    setGuardando(true);
    let error = null;
    try {
      const r = await onGuardar(editId ? { ...form, id: editId } : { ...form, id: nextId() });
      error = r instanceof Error ? r : (r?.error || (r?.message && !r.id ? r : null));
    } catch (e) { error = e || new Error("error desconocido"); }
    setGuardando(false);
    // si la base de datos lo rechazó, el formulario queda abierto para no perder lo escrito
    if (error) { setErrorGuardar(`No se pudo guardar: ${error.message || "error desconocido"}. Lo que escribiste sigue aquí; inténtalo de nuevo.`); return; }
    limpiarForm();
  };
  const cancelar = limpiarForm;
  const Campo = (c) => {
    const borde = intento && faltantes.includes(c) ? "border-rose-400 ring-1 ring-rose-300" : "border-slate-200";
    const bloqueado = c.soloAdmin && currentUser?.rol !== "Administrador";
    if (bloqueado) {
      const valorMostrado = c.type === "select" ? (c.options.find((o) => o.value === form[c.key])?.label || "—") : (form[c.key] || "—");
      return <div title="Solo un Administrador puede cambiar este campo" className="border border-slate-100 bg-slate-50 rounded-lg px-3 py-2 text-sm w-full text-slate-400">{valorMostrado}</div>;
    }
    if (c.type === "multiselect") {
      const valores = form[c.key] || [];
      const toggle = (v) => setForm({ ...form, [c.key]: valores.includes(v) ? valores.filter((x) => x !== v) : [...valores, v] });
      return (
        <div className="border border-slate-200 rounded-lg px-3 py-2 max-h-28 overflow-y-auto space-y-1 bg-white">
          {c.options.map((o) => (
            <label key={o.value} className="flex items-center gap-1.5 text-xs">
              <input type="checkbox" checked={valores.includes(o.value)} onChange={() => toggle(o.value)} /> {o.label}
            </label>
          ))}
        </div>
      );
    }
    return c.type === "select" ? (
      <select value={form[c.key] || ""} onChange={(e) => { const v = e.target.value; setForm((f) => ({ ...f, [c.key]: v })); }} className={`border ${borde} rounded-lg px-3 py-2 text-sm w-full bg-white`}>
        <option value="">—</option>{c.options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
    ) : (
      <input type={c.type || "text"} value={form[c.key] || ""} onChange={(e) => { const v = e.target.value; setForm((f) => ({ ...f, [c.key]: v })); }} className={`border ${borde} rounded-lg px-3 py-2 text-sm w-full bg-white`} />
    );
  };

  // búsqueda en cualquier columna (sin tildes ni mayúsculas) y, si la tabla lo tiene, filtro de «datos por completar»
  const normBusq = (t) => String(t ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const tienePendientes = columnas.some((c) => c.key === "datosPendientes");
  const datosVis = datos.filter((f) => {
    if (soloPend && f.datosPendientes !== "si") return false;
    const q = normBusq(busq).trim(); if (!q) return true;
    const texto = columnas.map((c) => (c.type === "select" ? (c.options.find((o) => o.value === f[c.key])?.label || "") : c.type === "multiselect" ? (f[c.key] || []).join(" ") : (f[c.key] || ""))).join(" ");
    return q.split(/\s+/).every((w) => normBusq(texto).includes(w));
  });
  const todosSeleccionados = datosVis.length > 0 && datosVis.every((f) => seleccionados.includes(f.id));
  const alternarTodos = () => setSeleccionados(todosSeleccionados ? [] : datosVis.map((f) => f.id));
  const alternarUno = (id) => setSeleccionados((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  const eliminarSeleccionados = () => {
    if (!seleccionados.length) return;
    if (!window.confirm(`¿Eliminar ${seleccionados.length} registro(s) seleccionado(s)? Esta acción no se puede deshacer.`)) return;
    seleccionados.forEach((id) => onEliminar(id));
    setSeleccionados([]);
  };

  const descargarPlantilla = () => {
    const encabezado = columnas.map((c) => c.label).join(",");
    // fila de ejemplo: para columnas de selección, muestra el nombre esperado (ej. una empresa real)
    // en vez de dejarlo en blanco, para que quede claro que se escribe el nombre, no el ID
    const ejemplo = columnas.map((c) => (c.type === "select" && c.options?.length ? c.options[0].label : "")).join(",");
    const csv = "\uFEFF" + encabezado + "\n" + ejemplo + "\n";
    const blob = new Blob([csv], { type: "text/csv;charset=utf-8;" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = `plantilla_${titulo.toLowerCase().replace(/\s+/g, "_")}.csv`; a.click();
    URL.revokeObjectURL(url);
  };

  // texto sin tildes ni mayúsculas para comparar encabezados ("CORRREO ELECTRONICO" ≈ "correo electrónico")
  const normEnc = (t) => String(t ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().replace(/\s+/g, " ").trim();
  // el encabezado puede ser el nombre técnico (empresaId), el título visible (Empresa) o un sinónimo de la columna
  const valorDeFila = (fila, c) => {
    const claves = [c.key, c.label, ...(c.alias || [])].map(normEnc);
    for (const k of Object.keys(fila)) { if (claves.includes(normEnc(k))) return String(fila[k] ?? "").trim(); }
    return "";
  };
  const procesarFilas = async (filasCrudas) => {
          let importados = 0, duplicados = 0;
          const lote = [];
          const sinCoincidir = [];
          // un registro idéntico a uno que ya existe (o repetido en el mismo archivo) no se vuelve a cargar
          const firma = (o) => columnas.map((c) => String(o[c.key] ?? "").trim().toLowerCase()).join("|");
          const existentes = new Set(datos.map(firma));
          const nitsExistentes = new Set(datos.map((d) => String(d.nit ?? "").replace(/\D/g, "")).filter((n) => n.length > 4));
          filasCrudas.forEach((fila) => {
            const nueva = { id: nextId() };
            columnas.forEach((c) => {
              // el encabezado puede ser el nombre técnico (empresaId) o el título visible (Empresa)
              const valorCrudo = valorDeFila(fila, c);
              if (c.type === "select" && valorCrudo) {
                // en un CSV es más práctico escribir el nombre (ej. "SP Dique") que el ID interno
                const porNombre = c.options.find((o) => o.label.trim().toLowerCase() === valorCrudo.toLowerCase());
                if (porNombre) nueva[c.key] = porNombre.value;
                else if (c.options.some((o) => o.value === valorCrudo)) nueva[c.key] = valorCrudo;
                else { nueva[c.key] = ""; sinCoincidir.push(`"${valorCrudo}" (${c.label})`); }
              } else {
                nueva[c.key] = valorCrudo;
              }
            });
            if (!Object.values(nueva).some((v) => v && v !== nueva.id)) return;
            const f = firma(nueva);
            const nitNuevo = String(nueva.nit ?? "").replace(/\D/g, "");
            if (existentes.has(f) || (nitNuevo.length > 4 && nitsExistentes.has(nitNuevo))) { duplicados++; return; }
            if (nitNuevo.length > 4) nitsExistentes.add(nitNuevo);
            existentes.add(f);
            if (onImportarVarios) lote.push(nueva); else onGuardar(nueva);
            importados++;
          });
          if (lote.length) await onImportarVarios(lote);
          const avisoSinCoincidir = sinCoincidir.length ? ` ${sinCoincidir.length} valor(es) no coincidieron con ninguna opción y quedaron vacíos: ${[...new Set(sinCoincidir)].slice(0, 5).join(", ")}${sinCoincidir.length > 5 ? "..." : ""}.` : "";
          const avisoDuplicados = duplicados ? ` ${duplicados} registro(s) repetido(s) se omitieron.` : "";
          setMensajeImport(`${importados} registro(s) importado(s) correctamente.${avisoDuplicados}${avisoSinCoincidir}`);
          setTimeout(() => setMensajeImport(""), 9000);
  };

  // Excel (.xlsx): la tabla puede empezar más abajo (título, logo…): se busca la fila de encabezados
  const importarExcel = async (file) => {
    try {
      const libro = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const hoja = libro.Sheets[libro.SheetNames[0]];
      const matriz = XLSX.utils.sheet_to_json(hoja, { header: 1, defval: "", raw: false });
      const claves = columnas.flatMap((c) => [c.key, c.label, ...(c.alias || [])]).map(normEnc);
      const idx = matriz.findIndex((f) => f.filter((v) => claves.includes(normEnc(v))).length >= 2);
      if (idx < 0) { setMensajeImport("No encontré la fila de encabezados (PROVEEDOR, NIT, TELEFONO…)."); setTimeout(() => setMensajeImport(""), 6000); return; }
      const enc = matriz[idx].map((h) => String(h ?? "").trim());
      const filas = matriz.slice(idx + 1).map((f) => Object.fromEntries(enc.map((h, i) => [h || `col${i}`, f[i]]))).filter((o) => Object.values(o).some((v) => String(v ?? "").trim() !== ""));
      await procesarFilas(filas);
    } catch (e) { console.error(e); setMensajeImport("No se pudo leer el archivo Excel."); setTimeout(() => setMensajeImport(""), 4000); }
  };
  const importarArchivo = (file) => (/\.xlsx?$/i.test(file.name) ? importarExcel(file) : importarCSV(file));

  const importarCSV = (file) => {
    // el archivo se lee como bytes para decidir la codificación: los CSV guardados desde Excel en Windows
    // suelen venir en ANSI (Windows-1252) y, leídos como UTF-8, dañan las tildes y las Ñ ("NAVIDEÑOS" → "NAVIDE�OS")
    const lector = new FileReader();
    lector.onerror = () => { setMensajeImport("No se pudo leer el archivo CSV."); setTimeout(() => setMensajeImport(""), 4000); };
    lector.onload = () => {
      const bytes = new Uint8Array(lector.result);
      let texto;
      try { texto = new TextDecoder("utf-8", { fatal: true }).decode(bytes); }
      catch { texto = new TextDecoder("windows-1252").decode(bytes); }
      texto = texto.replace(/^\uFEFF/, "");
      Papa.parse(texto, {
        header: true, skipEmptyLines: true, transformHeader: (h) => h.trim(),
        complete: (res) => procesarFilas(res.data),
        error: () => { setMensajeImport("No se pudo leer el archivo CSV."); setTimeout(() => setMensajeImport(""), 4000); },
      });
    };
    lector.readAsArrayBuffer(file);
  };

  return (
    <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
      <div className="px-5 py-3 border-b border-slate-100 flex items-center justify-between flex-wrap gap-2">
        <div className="flex items-center gap-2 font-medium text-slate-700"><Icon size={16} /> {titulo}</div>
        <div className="flex items-center gap-2">
          {seleccionados.length > 0 && (
            <button onClick={eliminarSeleccionados} className="text-xs text-rose-600 font-medium flex items-center gap-1 bg-rose-50 border border-rose-200 rounded-md px-2 py-1"><Trash2 size={12} /> Eliminar {seleccionados.length} seleccionado{seleccionados.length > 1 ? "s" : ""}</button>
          )}
          <button onClick={descargarPlantilla} className="text-xs text-slate-500 font-medium flex items-center gap-1"><FileText size={12} /> Plantilla CSV</button>
          <label className="text-xs text-indigo-600 font-medium flex items-center gap-1 cursor-pointer"><UploadIcon size={12} /> Importar Excel / CSV
            <input type="file" accept=".csv,.xlsx,.xls" className="hidden" onChange={(e) => { if (e.target.files[0]) importarArchivo(e.target.files[0]); e.target.value = ""; }} />
          </label>
          {!creando && <button onClick={iniciarCreacion} className="text-xs text-indigo-600 font-medium flex items-center gap-1"><Plus size={13} /> Agregar</button>}
        </div>
      </div>
      {mensajeImport && <div className="px-5 py-1.5 text-[11px] text-emerald-600 bg-emerald-50 border-b border-emerald-100">{mensajeImport}</div>}
      {(creando || editId) && (
        <div id="crud-form" className="px-5 py-4 border-b border-slate-200 bg-indigo-50/40">
          <div className="font-medium text-slate-700 text-sm mb-3">{editId ? `Editar ${titulo.toLowerCase().replace(/s$/, "")}` : `Nuevo registro en ${titulo.toLowerCase()}`}</div>
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-3 gap-x-4 gap-y-3">
            {columnas.map((c) => (
              <div key={c.key} data-campo={c.key}><label className="text-xs font-medium text-slate-500 block mb-1">{c.label}{esObligatorio(c) ? " *" : ""}</label>{Campo(c)}{intento && faltantes.includes(c) && <div className="text-[11px] text-rose-600 mt-1">Este dato es obligatorio</div>}</div>
            ))}
          </div>
          <div className="flex flex-wrap items-center justify-end gap-2 mt-4">
            {errorGuardar ? <span role="alert" className="text-xs text-rose-600">{errorGuardar}</span>
              : faltantes.length > 0 && <span role={intento ? "alert" : undefined} className={`text-xs ${intento ? "text-rose-600 font-medium" : "text-slate-500"}`}>Para guardar falta: {faltantes.map(nombreCampo).join(", ")}</span>}
            <button onClick={cancelar} disabled={guardando} className="text-sm text-slate-500 px-4 py-2 disabled:opacity-40">Cancelar</button>
            <button onClick={guardar} disabled={guardando} className="text-sm bg-indigo-600 text-white rounded-lg px-4 py-2 font-medium disabled:opacity-40 disabled:cursor-not-allowed">{guardando ? "Guardando..." : "Guardar"}</button>
          </div>
        </div>
      )}
      <div className="px-5 py-2 border-b border-slate-100 flex flex-wrap items-center gap-3">
        <div className="relative flex-1 min-w-[220px] max-w-md"><Search size={13} className="absolute left-2.5 top-2.5 text-slate-400" /><input value={busq} onChange={(e) => setBusq(e.target.value)} placeholder={`Buscar en ${titulo.toLowerCase()} (nombre, NIT, correo…)`} className="w-full border border-slate-200 rounded-lg pl-8 pr-7 py-1.5 text-sm bg-white" />{busq && <button title="Limpiar" onClick={() => setBusq("")} className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-600 text-sm leading-none">×</button>}</div>
        {tienePendientes && <label className="flex items-center gap-1.5 text-xs text-slate-600"><input type="checkbox" checked={soloPend} onChange={(e) => setSoloPend(e.target.checked)} /> Solo con datos por completar ({datos.filter((f) => f.datosPendientes === "si").length})</label>}
        <span className="text-xs text-slate-400">{datosVis.length === datos.length ? `${datos.length} registro(s)` : `${datosVis.length} de ${datos.length}`}</span>
      </div>
      <div className="overflow-x-auto">
      <table className="w-full text-sm">
        <thead className="bg-slate-50 text-slate-500 text-xs"><tr>
          <th className="px-4 py-2 w-8"><input type="checkbox" checked={todosSeleccionados} onChange={alternarTodos} /></th>
          {columnas.map((c) => <th key={c.key} className="text-left px-4 py-2 font-medium">{c.label}</th>)}<th className="sticky right-0 bg-slate-50"></th></tr></thead>
        <tbody>
          {datosVis.length === 0 && !creando && <tr><td colSpan={columnas.length + 2} className="px-5 py-6 text-center text-sm text-slate-400">Nada coincide con la búsqueda.</td></tr>}
          {datosVis.map((fila) => (
            <tr key={fila.id} className={`border-t border-slate-100 ${editId === fila.id ? "bg-indigo-50" : seleccionados.includes(fila.id) ? "bg-indigo-50/30" : ""}`}>
              <td className="px-4 py-2"><input type="checkbox" checked={seleccionados.includes(fila.id)} onChange={() => alternarUno(fila.id)} /></td>
              {columnas.map((c) => <td key={c.key} className="px-4 py-2 text-slate-600">{c.type === "select" ? (c.options.find((o) => o.value === fila[c.key])?.label || "—") : c.type === "multiselect" ? ((fila[c.key] || []).map((v) => c.options.find((o) => o.value === v)?.label).filter(Boolean).join(", ") || "—") : (fila[c.key] || "—")}</td>)}
              <td className="px-4 py-2 text-right whitespace-nowrap sticky right-0 bg-white shadow-[-6px_0_6px_-6px_rgba(0,0,0,0.15)]"><button title="Editar" onClick={() => iniciarEdicion(fila)} className="text-slate-400 hover:text-indigo-600 p-1"><Pencil size={13} /></button><button onClick={() => onEliminar(fila.id)} className="text-slate-400 hover:text-rose-500 p-1"><Trash2 size={13} /></button></td>
            </tr>
          ))}
        </tbody>
      </table>
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   LOGIN: ahora se usa LoginReal.jsx (Supabase Auth) — ver App()
--------------------------------------------------------- */

/* ---------------------------------------------------------
   PALETA DE COLORES (por usuario)
   Cambia el color de acento de TODA la interfaz para quien la elige. No toca los colores de estado (verde / ámbar / rojo) ni los
   documentos que genera la app (PDF, orden impresa, correos): esos conservan siempre el estilo original.
--------------------------------------------------------- */
function SelectorPaleta({ tema, onElegir, compacto }) {
  const actual = sanitizarTema(tema) || TEMA_ORIGINAL;
  const conFondoTinte = actual.fondo !== "neutro";
  // al cambiar de paleta se conserva la preferencia de fondo y bordes (con tinte / neutros)
  const elegir = (t) => onElegir(conFondoTinte ? t : { ...t, fondo: "neutro" });
  const [soportado, setSoportado] = useState(true);
  useEffect(() => { setSoportado(soportaTema()); }, []);
  const [colorLibre, setColorLibre] = useState(actual.paleta === "personalizado" ? actual.color : "#0f766e");
  // color del botón (paso 600) de cada paleta, para dibujar su muestra
  const muestra = (p) => (p.original ? (leerOriginal()["--color-indigo-600"] || "#4f46e5") : generarEscala({ h: p.h, s: p.s })[600].oklch);
  const muestraLibre = () => generarEscala(parametrosDe({ paleta: "personalizado", color: colorLibre }))[600].oklch;
  return (
    <div className="space-y-3">
      <div className={`grid gap-2 ${compacto ? "grid-cols-3" : "grid-cols-3 sm:grid-cols-5"}`}>
        {PALETAS.map((p) => {
          const sel = actual.paleta === p.id;
          return (
            <button key={p.id} type="button" onClick={() => elegir({ paleta: p.id })} aria-pressed={sel} title={p.nombre}
              className={`flex flex-col items-center gap-1 rounded-lg border p-2 text-[11px] ${sel ? "border-slate-700 bg-slate-50 font-semibold text-slate-800" : "border-slate-200 text-slate-600 hover:border-slate-400"}`}>
              <span className="relative w-8 h-8 rounded-full border border-black/10 flex items-center justify-center" style={{ background: muestra(p) }}>{sel && <CheckCircle2 size={16} className="text-white" />}</span>
              <span className="leading-tight text-center">{p.nombre}</span>
            </button>
          );
        })}
      </div>
      <div className={`flex items-center gap-2 rounded-lg border p-2 ${actual.paleta === "personalizado" ? "border-slate-700 bg-slate-50" : "border-slate-200"}`}>
        <label className="flex items-center gap-2 text-[11px] text-slate-600 cursor-pointer">
          <input type="color" value={colorLibre} onChange={(e) => { setColorLibre(e.target.value); elegir({ paleta: "personalizado", color: e.target.value }); }} className="w-8 h-8 rounded border border-slate-200 bg-white p-0.5 cursor-pointer" />
          <span><b>Personalizado</b>{!compacto && <span className="text-slate-400"> — elige cualquier color; el sistema arma el resto de la paleta</span>}</span>
        </label>
        {actual.paleta === "personalizado" && <span className="ml-auto inline-block w-5 h-5 rounded-full border border-black/10 shrink-0" style={{ background: muestraLibre() }} title="Color del botón principal con este color" />}
      </div>
      <label className="flex items-start gap-2 text-[11px] text-slate-600 cursor-pointer">
        <input type="checkbox" checked={conFondoTinte} onChange={(e) => onElegir(e.target.checked ? { ...actual, fondo: undefined } : { ...actual, fondo: "neutro" })} className="mt-0.5" />
        <span><b>Fondo y bordes con el color de la paleta</b>{!compacto && <span className="text-slate-400"> — el fondo de la página y los bordes toman un tinte suave de tu paleta (si lo quitas, quedan grises)</span>}</span>
      </label>
      {!soportado && <div className="text-[11px] text-amber-700 bg-amber-50 border border-amber-200 rounded-md px-2 py-1.5">Esta instalación no permite cambiar la paleta (los estilos no usan variables de color). Avísale al administrador.</div>}
      {!compacto && (
        <>
          <div className="rounded-lg border border-slate-200 bg-slate-50 p-3 space-y-2">
            <div className="text-[10px] uppercase tracking-wide text-slate-400">Así se verá</div>
            <div className="flex flex-wrap items-center gap-2">
              <button type="button" className="bg-indigo-600 text-white rounded-lg px-3 py-1.5 text-xs font-medium">Botón principal</button>
              <button type="button" className="border border-indigo-200 text-indigo-700 bg-indigo-50 rounded-lg px-3 py-1.5 text-xs">Secundario</button>
              <span className="text-xs text-indigo-600 underline">Enlace</span>
              <span className="text-[10px] rounded-full px-2 py-0.5 bg-indigo-100 text-indigo-700">Etiqueta</span>
            </div>
            <div className="h-2 rounded-full bg-indigo-100"><div className="h-2 w-2/3 rounded-full bg-indigo-500" /></div>
            <div className="rounded-md border border-slate-200 bg-white px-2 py-1.5 text-[11px] text-slate-500">Una tarjeta con su borde, sobre el fondo de la página</div>
          </div>
          <div className="text-[11px] text-slate-400 leading-relaxed">La paleta cambia solo <b>tu</b> pantalla y se guarda en tu cuenta. Los colores de estado (verde, ámbar, rojo) no cambian, y los <b>documentos</b> que genera la app (PDF de órdenes y expedientes, orden impresa, correos) conservan siempre el mismo estilo.</div>
        </>
      )}
      {actual.paleta !== "indigo" && <button type="button" onClick={() => elegir({ paleta: "indigo" })} className="text-[11px] text-slate-500 underline">Volver a la paleta original</button>}
    </div>
  );
}

// botón de acceso rápido, junto a la campana de notificaciones
// ---- DIRECCIÓN (URL) SEGÚN LA PANTALLA ----
// La app es de una sola página: para que la dirección del navegador cambie según la vista (y funcionen F5, el botón «atrás» y los
// enlaces directos) se usa la parte final de la dirección (#/...). Ej.: #/cronograma-de-pagos, #/solicitud/SOL-1005, #/nueva.
const RUTAS_PANTALLA = { inicio: "inicio", solicitudes: "solicitudes", misPendientes: "pendientes", porFirmar: "ordenes-por-firmar", dashboard: "presupuesto", estadisticas: "estadisticas", evalProveedores: "evaluacion-proveedores", ordenesEnviadas: "gestion-integral", planInversion: "cronograma-de-pagos", contratos: "contratos", reportabilidad: "reportabilidad-autoridades", proyectos: "proyectos", catalogos: "catalogo" };
function hashDesdeEstado({ tab, folio, creando, perfil }) {
  if (creando) return "#/nueva";
  if (perfil) return "#/perfil";
  if (folio) return `#/solicitud/${encodeURIComponent(folio)}`;
  return `#/${RUTAS_PANTALLA[tab] || "inicio"}`;
}
function estadoDesdeHash(hash) {
  const partes = String(hash || "").replace(/^#\/?/, "").split("/").filter(Boolean);
  if (!partes.length) return null;
  if (partes[0] === "nueva") return { nueva: true };
  if (partes[0] === "perfil") return { perfil: true };
  if (partes[0] === "solicitud" && partes[1]) { try { return { folio: decodeURIComponent(partes[1]) }; } catch { return null; } }
  const tab = Object.keys(RUTAS_PANTALLA).find((k) => RUTAS_PANTALLA[k] === partes[0]);
  return tab ? { tab } : null;
}
// la misma regla que usa el menú: una pantalla a la que la persona no tiene acceso no se abre ni escribiendo la dirección a mano
function pantallaPermitida(tab, u) {
  switch (tab) {
    case "misPendientes": return puedeVerMisPendientes(u);
    case "porFirmar": return puedeAprobarFinanciera(u);
    case "evalProveedores": return puedeVerEvaluaciones(u);
    case "ordenesEnviadas": return puedeVerOrdenesEnviadas(u);
    case "planInversion": return puedeVerPlanInversion(u);
    case "catalogos": return puedeVerCatalogos(u);
    case "contratos": return puedeVerContratos(u);
    default: return true;
  }
}
function BotonPaleta({ tema, onElegir }) {
  const [abierto, setAbierto] = useState(false);
  const ref = useRef(null);
  useEffect(() => {
    if (!abierto) return;
    const fuera = (e) => { if (ref.current && !ref.current.contains(e.target)) setAbierto(false); };
    document.addEventListener("mousedown", fuera);
    return () => document.removeEventListener("mousedown", fuera);
  }, [abierto]);
  return (
    <div ref={ref} className="relative z-40">
      <button type="button" title="Paleta de colores" aria-label="Paleta de colores" onClick={() => setAbierto((v) => !v)} className="bg-white border border-slate-200 rounded-full p-2.5 shadow-sm hover:bg-slate-50"><Palette size={18} className="text-slate-600" /></button>
      {abierto && (
        <div className="absolute right-0 mt-2 w-72 bg-white border border-slate-200 rounded-xl shadow-lg p-3 space-y-2">
          <div className="text-xs font-semibold text-slate-700 flex items-center gap-1.5"><Palette size={13} /> Paleta de colores</div>
          <SelectorPaleta tema={tema} onElegir={onElegir} compacto />
        </div>
      )}
    </div>
  );
}


/* ---------------------------------------------------------
   MI PERFIL (firma tipo foto)
--------------------------------------------------------- */
function PerfilUsuario({ currentUser, onGuardar, onCambiarContrasena, tema, onElegirTema }) {
  const [preview, setPreview] = useState(currentUser.firmaFotoUrl);
  const [subiendo, setSubiendo] = useState(false);
  const [clave, setClave] = useState("");
  const [clave2, setClave2] = useState("");
  const [cambiandoClave, setCambiandoClave] = useState(false);
  const [msgClave, setMsgClave] = useState(null); // { ok, texto }
  const cambiarClave = async () => {
    if (clave.length < 6) { setMsgClave({ ok: false, texto: "La contraseña debe tener al menos 6 caracteres." }); return; }
    if (clave !== clave2) { setMsgClave({ ok: false, texto: "Las dos contraseñas no coinciden." }); return; }
    setCambiandoClave(true);
    const error = await onCambiarContrasena(clave);
    setCambiandoClave(false);
    if (error) setMsgClave({ ok: false, texto: `No se pudo cambiar la contraseña: ${error.message}` });
    else { setClave(""); setClave2(""); setMsgClave({ ok: true, texto: "Contraseña actualizada. Úsala la próxima vez que inicies sesión." }); }
  };
  const cargarFoto = async (file) => {
    if (!archivoDentroDelLimite(file)) { alert(`El archivo pesa más de ${TAMANO_MAXIMO_MB} MB. Sube uno más liviano.`); return; }
    setSubiendo(true);
    const ruta = await subirArchivo(file, "firmas");
    setSubiendo(false);
    if (ruta) setPreview(ruta);
  };
  return (
    <div className="bg-white rounded-xl border border-slate-200 p-6 max-w-lg">
      <div className="flex items-center gap-2 mb-4"><UserCircle size={18} className="text-indigo-600" /><h2 className="text-lg font-semibold text-slate-800">Mi perfil</h2></div>
      <div className="text-sm text-slate-600 mb-1"><b>{currentUser.nombre}</b></div>
      <div className="text-xs text-slate-400 mb-4">{currentUser.cargo} · {currentUser.rol}</div>
      <label className="text-xs font-medium text-slate-500">Firma (foto)</label>
      <div className="border border-dashed border-slate-300 rounded-lg p-4 mt-1 text-center">
        {preview ? <ImagenPrivada path={preview} alt="firma" className="h-20 mx-auto object-contain mb-2" /> : <div className="text-xs text-slate-400 mb-2">Sin firma cargada. Sube una foto de tu firma en papel.</div>}
        <label className="inline-flex items-center gap-1.5 text-xs text-indigo-600 font-medium cursor-pointer"><Camera size={13} /> {subiendo ? "Subiendo..." : preview ? "Cambiar foto" : "Subir foto"}
          <input type="file" accept="image/*" className="hidden" disabled={subiendo} onChange={(e) => e.target.files[0] && cargarFoto(e.target.files[0])} />
        </label>
      </div>
      <button onClick={() => onGuardar({ ...currentUser, firmaFotoUrl: preview })} className="mt-4 bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium">Guardar perfil</button>
      {onElegirTema && (
        <div className="mt-6 pt-5 border-t border-slate-100 space-y-2">
          <div className="flex items-center gap-1.5 text-sm font-medium text-slate-700"><Palette size={14} /> Paleta de colores</div>
          <SelectorPaleta tema={tema} onElegir={onElegirTema} />
        </div>
      )}
      {onCambiarContrasena && (
        <div className="mt-6 pt-5 border-t border-slate-100 space-y-2">
          <div className="flex items-center gap-1.5 text-sm font-medium text-slate-700"><Lock size={14} /> Cambiar contraseña</div>
          <div className="text-[11px] text-slate-400">Si tu contraseña inicial es tu documento, te recomendamos cambiarla por una que solo tú conozcas.</div>
          <input type="password" autoComplete="new-password" value={clave} onChange={(e) => setClave(e.target.value)} placeholder="Nueva contraseña (mín. 6 caracteres)" className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
          <input type="password" autoComplete="new-password" value={clave2} onChange={(e) => setClave2(e.target.value)} placeholder="Repite la nueva contraseña" className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm" />
          {msgClave && <div className={`text-xs ${msgClave.ok ? "text-emerald-600" : "text-rose-600"}`}>{msgClave.texto}</div>}
          <button onClick={cambiarClave} disabled={cambiandoClave || !clave} className="bg-slate-700 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">{cambiandoClave ? "Guardando..." : "Cambiar contraseña"}</button>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   DASHBOARD
--------------------------------------------------------- */
function Dashboard({ areas, solicitudes, proveedores, currentUser, onAbrir, onVerCalendario }) {
  const gastoPorArea = useMemo(() => {
    const map = {}; areas.forEach((a) => (map[a.id] = 0));
    solicitudes.forEach((s) => { if (!ESTADOS_SIN_COMPROMISO.includes(s.status)) map[s.areaId] = (map[s.areaId] || 0) + totalSolicitud(s); });
    return map;
  }, [areas, solicitudes]);

  // mismo cálculo que "Calendario de pagos", pero solo los 5 más próximos sin pagar
  const proximosPagos = useMemo(() => {
    if (!puedeVerCalendarioPagos(currentUser)) return [];
    const filas = [];
    solicitudes.forEach((s) => {
      if (["completada", "rechazada"].includes(s.status)) return;
      const prov = proveedoresAdjudicados(s, proveedores);
      filas.push(...filasPagosSolicitud(s, prov).filter((f) => !f.pagado));
    });
    filas.sort((a, b) => a.fecha.localeCompare(b.fecha));
    return filas.slice(0, 5);
  }, [solicitudes, proveedores, currentUser]);

  return (
    <div className="space-y-6">
      <div className="grid grid-cols-1 md:grid-cols-3 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="flex items-center gap-2 text-slate-500 text-sm mb-1"><FileText size={16} /> Solicitudes activas</div><div className="text-2xl font-semibold text-slate-800">{solicitudes.filter((s) => s.status !== "completada" && s.status !== "rechazada").length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="flex items-center gap-2 text-slate-500 text-sm mb-1"><Clock size={16} /> Pendientes de aprobación</div><div className="text-2xl font-semibold text-slate-800">{solicitudes.filter((s) => ["aprobacion_jefe", "aprobacion_financiera", "aprobacion_gerencia"].includes(s.status)).length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="flex items-center gap-2 text-slate-500 text-sm mb-1"><DollarSign size={16} /> Comprometido este mes (con IVA)</div><div className="text-2xl font-semibold text-slate-800">{fmt(Object.values(gastoPorArea).reduce((a, b) => a + b, 0))}</div></div>
      </div>

      {puedeVerCalendarioPagos(currentUser) && (
        <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
          <div className="px-5 py-4 border-b border-slate-100 flex items-center justify-between">
            <div className="font-medium text-slate-700 flex items-center gap-2"><CalendarClock size={16} /> Próximos pagos</div>
            {onVerCalendario && <button onClick={onVerCalendario} className="text-xs text-indigo-600 font-medium">Ver cronograma completo →</button>}
          </div>
          {proximosPagos.length === 0 ? (
            <div className="px-5 py-6 text-sm text-slate-400 text-center">No hay pagos programados por vencer.</div>
          ) : (
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-slate-500 text-xs"><tr><th className="text-left px-5 py-2 font-medium">Fecha</th><th className="text-left px-5 py-2 font-medium">Días</th><th className="text-left px-5 py-2 font-medium">Consecutivo</th><th className="text-left px-5 py-2 font-medium">Proveedor</th><th className="text-left px-5 py-2 font-medium">Tipo</th><th className="text-right px-5 py-2 font-medium">Valor</th></tr></thead>
              <tbody>{proximosPagos.map((f) => (
                <tr key={f.id} onClick={() => onAbrir?.(f.solicitudId)} className="border-t border-slate-100 hover:bg-slate-50 cursor-pointer">
                  <td className="px-5 py-2.5 whitespace-nowrap">{f.fecha}</td>
                  <td className={`px-5 py-2.5 whitespace-nowrap font-medium ${f.dias < 0 ? "text-rose-600" : f.dias <= 3 ? "text-amber-600" : "text-slate-500"}`}>{f.dias < 0 ? `Vencido ${Math.abs(f.dias)}d` : f.dias === 0 ? "Hoy" : `${f.dias}d`}</td>
                  <td className="px-5 py-2.5 font-medium text-slate-700">{f.folio}</td>
                  <td className="px-5 py-2.5 text-slate-600 max-w-[200px] truncate" title={f.proveedor}>{f.proveedor}</td>
                  <td className="px-5 py-2.5 text-slate-600">{f.tipo}</td>
                  <td className="px-5 py-2.5 text-right font-medium">{fmt(f.valor)}</td>
                </tr>
              ))}</tbody>
            </table>
          )}
        </div>
      )}

      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-4 border-b border-slate-100 font-medium text-slate-700">Presupuesto mensual por área</div>
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500"><tr><th className="text-left px-5 py-2 font-medium">Área</th><th className="text-right px-5 py-2 font-medium">Presupuesto</th><th className="text-right px-5 py-2 font-medium">Comprometido</th><th className="text-right px-5 py-2 font-medium">Disponible</th><th className="px-5 py-2 font-medium">% Uso</th></tr></thead>
          <tbody>{areas.map((a) => { const gastado = gastoPorArea[a.id] || 0, disponible = a.presupuesto - gastado, pct = Math.min(100, (gastado / a.presupuesto) * 100);
            return (<tr key={a.id} className="border-t border-slate-100"><td className="px-5 py-3 text-slate-700 font-medium">{a.nombre}</td><td className="px-5 py-3 text-right text-slate-600">{fmt(a.presupuesto)}</td><td className="px-5 py-3 text-right text-slate-600">{fmt(gastado)}</td><td className={`px-5 py-3 text-right font-medium ${disponible < 0 ? "text-rose-600" : "text-emerald-600"}`}>{fmt(disponible)}</td><td className="px-5 py-3"><div className="w-full bg-slate-100 rounded-full h-2 overflow-hidden"><div className={`h-2 rounded-full ${pct > 90 ? "bg-rose-500" : pct > 70 ? "bg-amber-500" : "bg-emerald-500"}`} style={{ width: `${pct}%` }} /></div></td></tr>); })}</tbody>
        </table>
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   ESTADÍSTICAS (con filtro por empresa)
--------------------------------------------------------- */
/* ---------------------------------------------------------
   REPORTE: promedio de evaluaciones de un proveedor en un rango de fechas
   (para auditorías ISO 9001)
--------------------------------------------------------- */
/* ---------------------------------------------------------
   CALENDARIO DE PAGOS — solo Dirección Financiera y Compras
--------------------------------------------------------- */
function ReporteEvaluacionesProveedores({ solicitudes, proveedores, onAbrir }) {
  const [vista, setVista] = useState("individual");
  const [filtro, setFiltro] = useState("");
  const [desde, setDesde] = useState("");
  const [hasta, setHasta] = useState("");
  // rango de fechas propio del ranking general (independiente del filtro de la vista por proveedor)
  const [rDesde, setRDesde] = useState("");
  const [rHasta, setRHasta] = useState("");

  const claveProveedor = (ev) => ev.proveedorId ? `id:${ev.proveedorId}` : `nombre:${(ev.proveedorNombre || "").trim().toLowerCase()}`;

  const todasCompletadas = solicitudes.filter((s) => s.evaluacionProveedor?.completada);

  // ranking general: agrupa TODAS las evaluaciones por proveedor (sin filtro de fecha/proveedor),
  // calcula su promedio, y una tendencia comparando la mitad más reciente contra la más antigua
  const rankingProveedores = useMemo(() => {
    const grupos = {};
    todasCompletadas.forEach((s) => {
      const ev = s.evaluacionProveedor;
      if (!ev.proveedorId && !ev.proveedorNombre) return;
      if (rDesde && (ev.fechaCompletado || "") < rDesde) return;
      if (rHasta && (ev.fechaCompletado || "") > rHasta) return;
      const key = claveProveedor(ev);
      if (!grupos[key]) grupos[key] = { key, nombre: ev.proveedorNombre || proveedores.find((p) => p.id === ev.proveedorId)?.nombre || "Sin nombre", evaluaciones: [] };
      grupos[key].evaluaciones.push({ pct: puntajeEvaluacion(ev.criterios) * 100, fecha: ev.fechaCompletado || "" });
    });
    return Object.values(grupos).map((g) => {
      const ordenadas = [...g.evaluaciones].sort((a, b) => a.fecha.localeCompare(b.fecha));
      const promedio = ordenadas.reduce((a, e) => a + e.pct, 0) / ordenadas.length;
      let tendencia = null;
      if (ordenadas.length >= 2) {
        const mitad = Math.floor(ordenadas.length / 2);
        const promAntiguo = ordenadas.slice(0, mitad).reduce((a, e) => a + e.pct, 0) / mitad;
        const promReciente = ordenadas.slice(mitad).reduce((a, e) => a + e.pct, 0) / (ordenadas.length - mitad);
        const dif = promReciente - promAntiguo;
        tendencia = Math.abs(dif) < 3 ? "estable" : dif > 0 ? "subiendo" : "bajando";
      }
      return { ...g, cantidad: ordenadas.length, promedio, ultima: ordenadas[ordenadas.length - 1]?.fecha || "", tendencia };
    }).sort((a, b) => b.promedio - a.promedio);
  }, [todasCompletadas, proveedores, rDesde, rHasta]);
  // opciones del selector: se arman a partir de las evaluaciones mismas (por ID si lo tienen, si no por nombre)
  // así no se pierden proveedores cuyo registro no quedó vinculado por ID (datos de antes de esa mejora)
  const opciones = [];
  const vistos = new Set();
  todasCompletadas.forEach((s) => {
    const ev = s.evaluacionProveedor;
    if (!ev.proveedorId && !ev.proveedorNombre) return;
    const key = claveProveedor(ev);
    if (!vistos.has(key)) { vistos.add(key); opciones.push({ key, label: ev.proveedorNombre || proveedores.find((p) => p.id === ev.proveedorId)?.nombre || "Sin nombre" }); }
  });
  opciones.sort((a, b) => a.label.localeCompare(b.label));

  const evaluaciones = todasCompletadas.filter((s) => {
    const ev = s.evaluacionProveedor;
    if (filtro && claveProveedor(ev) !== filtro) return false;
    if (desde && ev.fechaCompletado < desde) return false;
    if (hasta && ev.fechaCompletado > hasta) return false;
    return true;
  });

  const pendientes = solicitudes.filter((s) => s.status === "recepcion" && !evaluacionProveedorCompleta(s.evaluacionProveedor));

  const promedioPct = evaluaciones.length
    ? evaluaciones.reduce((acc, s) => acc + puntajeEvaluacion(s.evaluacionProveedor.criterios), 0) / evaluaciones.length * 100
    : null;
  const clas = promedioPct !== null ? clasificacionConfianza(promedioPct) : null;

  // promedio por criterio: con el formato nuevo (Cumple/Parcial/No cumple) se promedia el % de cumplimiento (0-100); las evaluaciones del formato anterior (1-10) se promedian aparte
  const evaluacionesV2 = evaluaciones.filter((s) => esEvaluacionV2(s.evaluacionProveedor.criterios));
  const usaV2 = evaluacionesV2.length > 0;
  const promediosPorCriterio = usaV2
    ? CRITERIOS_EVAL_V2.map((c) => {
        const valores = evaluacionesV2.map((s) => FACTOR_CALIFICACION_V2[s.evaluacionProveedor.criterios?.[c.key]]).filter((v) => v !== undefined).map((v) => v * 100);
        return { ...c, texto: `${c.key} · ${c.texto}`, promedio: valores.length ? valores.reduce((a, b) => a + b, 0) / valores.length : null };
      })
    : CRITERIOS_EVALUACION.map((c) => {
        const valores = evaluaciones.map((s) => parseFloat(s.evaluacionProveedor.criterios?.[c.key])).filter((v) => v > 0);
        return { ...c, promedio: valores.length ? valores.reduce((a, b) => a + b, 0) / valores.length : null };
      });

  const descargarReporte = () => {
    const filas = [];
    filas.push(["REPORTE PROMEDIO DE EVALUACIÓN DE PROVEEDOR — ISO 9001"]);
    filas.push([]);
    filas.push(["Proveedor:", filtro ? opciones.find((o) => o.key === filtro)?.label : "Todos"]);
    filas.push(["Rango de fechas:", desde || "sin límite", "a", hasta || "sin límite"]);
    filas.push(["Número de evaluaciones incluidas:", evaluaciones.length]);
    filas.push(["Resultado promedio (%):", promedioPct !== null ? promedioPct.toFixed(1) : "—"]);
    filas.push(["Clasificación:", clas ? clas.texto : "—"]);
    filas.push([]);
    filas.push(["CRITERIO", usaV2 ? "CUMPLIMIENTO PROMEDIO (%)" : "PROMEDIO (1-10)"]);
    promediosPorCriterio.forEach((c) => filas.push([c.texto, c.promedio !== null ? c.promedio.toFixed(1) : "—"]));
    filas.push([]);
    filas.push(["DETALLE POR SOLICITUD"]);
    filas.push(["Consecutivo", "Fecha evaluación", "Resultado (%)", "Clasificación"]);
    evaluaciones.forEach((s) => {
      const pct = puntajeEvaluacion(s.evaluacionProveedor.criterios) * 100;
      filas.push([s.folio, s.evaluacionProveedor.fechaCompletado, pct.toFixed(1), clasificacionConfianza(pct).texto]);
    });
    const hoja = XLSX.utils.aoa_to_sheet(filas);
    hoja["!cols"] = [{ wch: 45 }, { wch: 18 }, { wch: 16 }, { wch: 18 }];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Reporte");
    XLSX.writeFile(libro, `Reporte_Evaluacion_Proveedor_${hoy()}.xlsx`);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <h2 className="text-lg font-semibold text-slate-800">Evaluación de proveedores</h2>
          <p className="text-xs text-slate-400 mt-1">{vista === "individual" ? "Promedio de resultados de un proveedor en un rango de fechas — útil para auditorías ISO 9001." : "Comparativo de desempeño entre todos los proveedores evaluados."}</p>
        </div>
        <div className="flex border border-slate-200 rounded-md overflow-hidden shrink-0">
          <button onClick={() => setVista("individual")} className={`text-xs px-3 py-1.5 font-medium ${vista === "individual" ? "bg-indigo-600 text-white" : "bg-white text-slate-600"}`}>Por proveedor</button>
          <button onClick={() => setVista("ranking")} className={`text-xs px-3 py-1.5 font-medium ${vista === "ranking" ? "bg-indigo-600 text-white" : "bg-white text-slate-600"}`}>Ranking general</button>
        </div>
      </div>

      {/* PENDIENTES DE EVALUACIÓN — se ve en ambas vistas */}
      {pendientes.length > 0 && (
        <div className="bg-white rounded-xl border border-slate-200 p-5">
          <div className="font-medium text-slate-700 mb-3 flex items-center gap-2"><Clock size={15} /> Pendientes de evaluación ({pendientes.length})</div>
          <table className="w-full text-sm">
            <thead className="text-slate-400 text-xs border-b border-slate-100"><tr><th className="text-left py-1">Consecutivo</th><th className="text-left py-1">Objetivo</th><th className="text-left py-1">Proveedor adjudicado</th></tr></thead>
            <tbody>{pendientes.map((s) => (
              <tr key={s.id} onClick={() => onAbrir?.(s.id)} className="border-t border-slate-50 hover:bg-slate-50 cursor-pointer">
                <td className="py-1.5 font-medium text-slate-700">{s.folio}</td>
                <td className="py-1.5 text-slate-600 max-w-[300px] truncate" title={s.objetivo}>{s.objetivo}</td>
                <td className="py-1.5 text-slate-600">{s.evaluacionProveedor?.proveedorNombre || "—"}</td>
              </tr>
            ))}</tbody>
          </table>
        </div>
      )}

      {vista === "ranking" ? (
        <>
        <div className="bg-white rounded-xl border border-slate-200 p-4 flex flex-wrap gap-3 items-end">
          <div><label className="text-[11px] font-medium text-slate-500">Desde</label><input type="date" value={rDesde} onChange={(e) => setRDesde(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" /></div>
          <div><label className="text-[11px] font-medium text-slate-500">Hasta</label><input type="date" value={rHasta} onChange={(e) => setRHasta(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" /></div>
          {(rDesde || rHasta) && <button onClick={() => { setRDesde(""); setRHasta(""); }} className="text-xs text-slate-500 underline pb-2">Quitar filtro</button>}
          <div className="text-[11px] text-slate-400 pb-2">El ranking, los promedios y la tendencia se calculan solo con las evaluaciones de este periodo.</div>
        </div>
        {rankingProveedores.length === 0 ? (
          <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">{rDesde || rHasta ? "No hay evaluaciones completas en ese rango de fechas." : "Todavía no hay evaluaciones completas para comparar."}</div>
        ) : (
          <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
            <table className="w-full text-sm">
              <thead className="bg-slate-50 text-slate-500 text-xs"><tr>
                <th className="text-left px-4 py-2">#</th>
                <th className="text-left px-4 py-2">Proveedor</th>
                <th className="text-right px-4 py-2">Evaluaciones</th>
                <th className="text-right px-4 py-2">Promedio</th>
                <th className="text-center px-4 py-2">Clasificación</th>
                <th className="text-center px-4 py-2">Tendencia</th>
                <th className="text-right px-4 py-2">Última evaluación</th>
                <th className="text-center px-4 py-2">Preferido</th>
              </tr></thead>
              <tbody>{rankingProveedores.map((g, i) => { const c = clasificacionConfianza(g.promedio);
                return (
                  <tr key={g.key} onClick={() => { setFiltro(g.key); setVista("individual"); }} className="border-t border-slate-100 hover:bg-slate-50 cursor-pointer">
                    <td className="px-4 py-2.5 text-slate-400">{i + 1}</td>
                    <td className="px-4 py-2.5 font-medium text-slate-700">{g.nombre}</td>
                    <td className="px-4 py-2.5 text-right text-slate-600">{g.cantidad}</td>
                    <td className="px-4 py-2.5 text-right font-medium text-slate-700">{g.promedio.toFixed(1)}%</td>
                    <td className="px-4 py-2.5 text-center"><Badge tone={c.tone}>{c.texto}</Badge></td>
                    <td className="px-4 py-2.5 text-center">
                      {g.tendencia === "subiendo" && <span className="text-emerald-600 text-xs font-medium">↑ Mejorando</span>}
                      {g.tendencia === "bajando" && <span className="text-rose-600 text-xs font-medium">↓ Empeorando</span>}
                      {g.tendencia === "estable" && <span className="text-slate-400 text-xs">→ Estable</span>}
                      {g.tendencia === null && <span className="text-slate-300 text-xs">—</span>}
                    </td>
                    <td className="px-4 py-2.5 text-right text-slate-500">{g.ultima || "—"}</td>
                    <td className="px-4 py-2.5 text-center">{g.promedio >= 80 && g.cantidad >= 2 && <span title="Buen desempeño consistente" className="text-amber-500">★</span>}</td>
                  </tr>
                ); })}
              </tbody>
            </table>
          </div>
        )}
        </>
      ) : (
      <>
      {/* 1. FILTRO POR PERIODO */}
      <div className="bg-white rounded-xl border border-slate-200 p-4 flex flex-wrap gap-3 items-end">
        <div>
          <label className="text-[11px] font-medium text-slate-500">Proveedor</label>
          <select value={filtro} onChange={(e) => setFiltro(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm min-w-[200px]">
            <option value="">Todos los evaluados</option>
            {opciones.map((o) => <option key={o.key} value={o.key}>{o.label}</option>)}
          </select>
        </div>
        <div><label className="text-[11px] font-medium text-slate-500">Desde</label><input type="date" value={desde} onChange={(e) => setDesde(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" /></div>
        <div><label className="text-[11px] font-medium text-slate-500">Hasta</label><input type="date" value={hasta} onChange={(e) => setHasta(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" /></div>
        <button onClick={descargarReporte} disabled={!evaluaciones.length} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40 flex items-center gap-1"><FileText size={13} /> Descargar Excel (resumen)</button>
      </div>

      {evaluaciones.length === 0 ? (
        <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">No hay evaluaciones completas que coincidan con estos filtros.</div>
      ) : (
        <>
          {/* 3. PROMEDIO GENERAL + GRÁFICO POR CRITERIO */}
          <div className="bg-white rounded-xl border border-slate-200 p-5 flex items-center justify-between flex-wrap gap-3">
            <div>
              <div className="text-xs text-slate-400">Resultado promedio ({evaluaciones.length} evaluación{evaluaciones.length > 1 ? "es" : ""})</div>
              <div className="text-2xl font-semibold text-slate-800">{promedioPct.toFixed(1)}%</div>
            </div>
            <Badge tone={clas.tone}>{clas.texto}</Badge>
          </div>

          <div className="bg-white rounded-xl border border-slate-200 p-5">
            <div className="font-medium text-slate-700 mb-3">Promedio por criterio{usaV2 ? " (% de cumplimiento)" : ""}</div>
            <ResponsiveContainer width="100%" height={420}>
              <BarChart data={promediosPorCriterio.map((c) => ({ nombre: c.texto.length > 42 ? c.texto.slice(0, 40) + "…" : c.texto, textoCompleto: c.texto, valor: c.promedio || 0 }))} layout="vertical" margin={{ left: 10, right: 20 }}>
                <CartesianGrid strokeDasharray="3 3" horizontal={false} />
                <XAxis type="number" domain={usaV2 ? [0, 100] : [0, 10]} />
                <YAxis type="category" dataKey="nombre" width={260} tick={{ fontSize: 10 }} />
                <Tooltip formatter={(v) => v.toFixed(1)} labelFormatter={(_, p) => p?.[0]?.payload?.textoCompleto || ""} />
                <Bar dataKey="valor" fill="var(--color-indigo-600)" radius={[0, 4, 4, 0]} />
              </BarChart>
            </ResponsiveContainer>
          </div>

          {/* 4. EVALUACIONES YA REALIZADAS */}
          <div className="bg-white rounded-xl border border-slate-200 p-5">
            <div className="font-medium text-slate-700 mb-3">Evaluaciones ya realizadas — clic en una fila para ver el detalle completo</div>
            <table className="w-full text-sm">
              <thead className="text-slate-400 text-xs border-b border-slate-100"><tr><th className="text-left py-1">Consecutivo</th><th className="text-left py-1">Proveedor</th><th className="text-left py-1">Fecha evaluación</th><th className="text-right py-1">Resultado</th><th className="text-right py-1">Clasificación</th><th></th></tr></thead>
              <tbody>{evaluaciones.map((s) => { const pct = puntajeEvaluacion(s.evaluacionProveedor.criterios) * 100; const c = clasificacionConfianza(pct); return (
                <tr key={s.id} onClick={() => onAbrir?.(s.id)} className="border-t border-slate-50 hover:bg-slate-50 cursor-pointer">
                  <td className="py-1.5 font-medium text-slate-700">{s.folio}</td>
                  <td className="py-1.5 text-slate-600">{s.evaluacionProveedor.proveedorNombre}</td>
                  <td className="py-1.5">{s.evaluacionProveedor.fechaCompletado}</td>
                  <td className="py-1.5 text-right">{pct.toFixed(1)}%</td>
                  <td className="py-1.5 text-right"><Badge tone={c.tone}>{c.texto}</Badge></td>
                  <td className="py-1.5 text-right"><button onClick={(e) => { e.stopPropagation(); descargarExcelEvaluacion(s.evaluacionProveedor, s); }} title="Descargar esta evaluación" className="text-slate-400 hover:text-indigo-600 p-1"><FileText size={14} /></button></td>
                </tr>
              ); })}</tbody>
            </table>
          </div>
        </>
      )}
      </>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   ÓRDENES ENVIADAS A PROVEEDORES — consolidado para contabilidad
--------------------------------------------------------- */
// ---- DUPLICAR SOLICITUD ----
// el solicitante duplica las suyas; Compras y el Administrador pueden duplicar cualquiera
function puedeDuplicarSolicitud(s, user) {
  if (!s || !user) return false;
  return ["Administrador", "Compras"].includes(user.rol) || s.solicitanteId === user.id;
}
// copia real de un archivo guardado (así la copia no depende de la solicitud original, aunque ésta se borre).
// Si por alguna razón no se puede copiar, se conserva la ruta original: es mejor tener la foto que perderla.
async function copiarArchivoPrivado(path, carpeta) {
  try {
    const url = await obtenerUrlFirmada(path);
    if (!url) return path;
    const resp = await fetch(url);
    if (!resp.ok) return path;
    const blob = await resp.blob();
    const nombre = decodeURIComponent(String(path).split("/").pop().replace(/^\d+_/, "")) || "foto.jpg";
    return (await subirArchivo(new File([blob], nombre, { type: blob.type || "image/jpeg" }), carpeta)) || path;
  } catch { return path; }
}
// arma el borrador de la nueva solicitud a partir de una existente. Siempre: ítems con sus cantidades y fotos (copiadas);
// sin fecha, firmas, órdenes, recepción, facturas ni fechas de pago. Con mantenerPrecios, también los proveedores y precios
// (marcados como "copiados"); sin ellos, los ítems quedan sin precio ni cotizaciones.
async function construirBorrador(s, mantenerPrecios) {
  const origen = `${s.folio}, ${s.fechaCreacion}`;
  const items = [];
  for (const it of s.items || []) {
    const { cotizacionSeleccionada, observacionSeleccion, pagos, pagosSugeridos, pagosConfirmados, pagosConfirmadosPor, fotos, cotizaciones, ...resto } = it;
    const nuevo = { ...resto, id: nextId(), cotizacionSeleccionada: null, observacionSeleccion: "", fotos: [], cotizaciones: [] };
    if (nuevo.aiu?.ivaQuitado) { const { ivaQuitado: _q, ...aiuLimpio } = nuevo.aiu; nuevo.aiu = aiuLimpio; } // la copia arranca con el IVA normal
    if (mantenerPrecios) {
      nuevo.cotizaciones = (cotizaciones || []).map((c) => { const { pagos: _p, ...cr } = c; return { ...cr, id: idCotizacion(), copiadaDe: origen }; });
    } else {
      nuevo.precioEstimado = "";
      nuevo.descuentoValor = "";
    }
    if (fotos?.length) nuevo.fotos = await Promise.all(fotos.map((f) => copiarArchivoPrivado(f, "fotos-items")));
    items.push(nuevo);
  }
  return {
    clave: nextId(), origen, origenId: s.id, origenFolio: s.folio, mantenerPrecios,
    tipo: s.tipo, empresaId: s.empresaId, areaId: s.areaId, departamentoId: s.departamentoId || "", conceptoGastoId: s.conceptoGastoId || "",
    objetivo: s.objetivo || "", justificacion: s.justificacion || "", aiu: s.aiu || { administracionPct: "", utilidadPct: "", imprevistosPct: "" }, items,
  };
}
function DuplicarModal({ solicitud, onCancelar, onConfirmar }) {
  const [mantener, setMantener] = useState(true);
  const [copiando, setCopiando] = useState(false);
  const hayFotos = (solicitud.items || []).some((it) => it.fotos?.length);
  const confirmar = async () => { setCopiando(true); await onConfirmar(solicitud, mantener); setCopiando(false); };
  return (
    <div className="fixed inset-0 z-50 bg-slate-900/40 flex items-center justify-center p-4 no-print" role="dialog" aria-label="Duplicar solicitud">
      <div className="bg-white rounded-xl border border-slate-200 shadow-xl w-full max-w-md p-5 space-y-4">
        <div>
          <h3 className="text-base font-semibold text-slate-800">Duplicar {solicitud.folio}</h3>
          <p className="text-xs text-slate-500 mt-0.5 truncate" title={solicitud.objetivo}>{solicitud.objetivo}</p>
        </div>
        <div className="text-sm font-medium text-slate-700">¿Los proveedores mantienen los precios?</div>
        <label className={`flex items-start gap-2 border rounded-lg p-3 cursor-pointer ${mantener ? "border-indigo-400 bg-indigo-50/50" : "border-slate-200"}`}>
          <input type="radio" name="dup-precios" checked={mantener} onChange={() => setMantener(true)} className="mt-1" />
          <span className="text-sm"><b>Sí</b>, copiar proveedores y precios<span className="block text-xs text-slate-500">Quedan marcados como «copiado de {solicitud.folio}» para que Compras los confirme. Puedes agregar un proveedor nuevo.</span></span>
        </label>
        <label className={`flex items-start gap-2 border rounded-lg p-3 cursor-pointer ${!mantener ? "border-indigo-400 bg-indigo-50/50" : "border-slate-200"}`}>
          <input type="radio" name="dup-precios" checked={!mantener} onChange={() => setMantener(false)} className="mt-1" />
          <span className="text-sm"><b>No</b>, solo copiar los ítems<span className="block text-xs text-slate-500">Los precios y cotizaciones hay que ponerlos de nuevo.</span></span>
        </label>
        <p className="text-[11px] text-slate-400">Se copian los ítems con sus cantidades{hayFotos ? " y fotos" : ""}. No se copian la fecha estimada, las firmas, las órdenes ni los pagos: la copia pasa de nuevo por la aprobación del Director de Área.</p>
        <div className="flex justify-end gap-2">
          <button onClick={onCancelar} disabled={copiando} className="text-sm px-3 py-1.5 rounded-md border border-slate-200 text-slate-600 disabled:opacity-50">Cancelar</button>
          <button onClick={confirmar} disabled={copiando} className="text-sm px-3 py-1.5 rounded-md bg-indigo-600 text-white font-medium disabled:opacity-60">{copiando ? (hayFotos ? "Copiando fotos..." : "Creando...") : "Crear borrador"}</button>
        </div>
      </div>
    </div>
  );
}
// quién puede borrar una solicitud: el Administrador y los usuarios con la casilla «Puede borrar solicitudes» en cualquier estado;
// el solicitante, solo la suya y mientras el Director de Área no la haya aprobado NI rechazado
function puedeBorrarSolicitud(s, user) {
  if (!s || !user) return false;
  if (user.rol === "Administrador" || user.puedeBorrarSolicitudes) return true;
  const ap = s.firmas?.director?.aprobado;
  return s.solicitanteId === user.id && ["solicitud", "aprobacion_jefe", "aprobacion_director"].includes(s.status) && ap !== true && ap !== false;
}
function ReporteOrdenesEnviadas({ solicitudes, proveedores, empresas, onAbrir, currentUser, onActualizar }) {
  const { mostrar: mostrarToast } = useToast();
  const ESTADO_ETIQUETA = { cancelada: "Cancelada", cambiada: "Cambiada" };
  const [fEmpresa, setFEmpresa] = useState("");
  const [fTipo, setFTipo] = useState("");
  const [fDesde, setFDesde] = useState("");
  const [fHasta, setFHasta] = useState("");
  const [fTexto, setFTexto] = useState("");
  const filasTodas = [];
  solicitudes.forEach((s) => {
    if (!["oc_enviada", "recepcion", "completada"].includes(s.status)) return;
    // facturas / cuentas de cobro y comprobante de recepción (remisión, acta o correo) viven en la recepción de
    // la SOLICITUD (no por proveedor) — con varios proveedores adjudicados, esto aplica al conjunto de la solicitud
    const facturasTodas = s.recepcion?.facturas || (s.recepcion?.facturaUrl ? [{ url: s.recepcion.facturaUrl }] : []);
    const ordenesFirmadas = (s.ocEnviada?.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl);
    (s.ocEnviada?.ordenesProveedor || []).forEach((o) => {
      if (!o.archivoFirmadoUrl) return;
      const prov = buscarProveedorDeOrden(o, proveedores);
      // ítems que se le adjudicaron a ESTE proveedor: sus facturas, actas y notas son las de esta orden
      const itemsDeOrden = s.items.filter((it) => { const cot = it.cotizaciones?.[idxCotizacionActiva(it, s.tipo === "servicio")]; return cot && mismoProveedor({ proveedorId: cot.proveedorId, proveedorNombre: cot.proveedorNombre }, o); });
      const idsOrden = itemsDeOrden.map((it) => it.id);
      const facturas = facturasTodas.filter((f) => !f.itemId || idsOrden.includes(f.itemId));
      const actasFila = (s.recepcion?.actas || []).filter((a) => !itemIdActa(a) || idsOrden.includes(itemIdActa(a)));
      const tieneComprobanteRecepcion = (s.recepcion?.archivos?.length > 0) || actasFila.length > 0;
      const notas = itemsDeOrden.map((it) => (s.recepcion?.itemsRecibidos?.[it.id]?.nota || "").trim()).filter(Boolean);
      const etiquetaFac = prov?.personaNatural === "si" ? "Cuenta de cobro" : "Factura";
      const comFacturas = facturas.map((f, i) => ({ t: (f.comentario || "").trim(), i })).filter((x) => x.t).map((x) => (facturas.length > 1 ? `${etiquetaFac} ${x.i + 1}: ${x.t}` : x.t));
      // las variaciones son de toda la solicitud: solo se muestran en la fila cuando hay una única orden (si no, se repetirían)
      const variaciones = ordenesFirmadas.length === 1 ? comentariosDeOrden(s) : "";
      const listaComentarios = [...notas, ...comFacturas, variaciones].filter(Boolean);
      const comentarios = listaComentarios.join(" · ");
      const cotsAnticipo = s.items.flatMap((it) => (it.cotizaciones || []).filter((c) => c.anticipoObligatorio && mismoProveedor({ proveedorId: c.proveedorId, proveedorNombre: c.proveedorNombre }, o)));
      const itemsDelProveedor = cotsAnticipo;
      filasTodas.push({
        id: `${s.id}-${o.proveedorId || o.proveedorNombre}`,
        solicitudId: s.id,
        folio: s.folio,
        tipo: s.tipo === "compra" ? "Orden de compra (OC)" : "Orden de servicio/trabajo (OS/OT)",
        tipoClave: s.tipo,
        empresaId: s.empresaId,
        empresa: empresas.find((e) => e.id === s.empresaId)?.nombre || "",
        proveedor: o.proveedorNombre,
        objetivo: String(s.objetivo || "").replace(/\s+/g, " ").trim(),
        fecha: o.fecha,
        total: totalSolicitud(s),
        archivo: o.archivoFirmadoUrl,
        estadoOrden: o.estadoOrden && o.estadoOrden !== "enviada" ? o.estadoOrden : "enviada",
        notaEstadoOrden: o.notaEstadoOrden || "",
        tieneFactura: facturas.length > 0,
        urlsFactura: facturas.map((f) => f.url).filter(Boolean),
        facturasInfo: facturas.filter((f) => f.url).map((f) => ({ url: f.url, vencimiento: f.vencimiento || "", fecha: f.fecha || "" })),
        listaComentarios,
        provKey: o.proveedorId || o.proveedorNombre,
        solicitanteId: s.solicitanteId,
        archivoAceptado: o.archivoAceptadoUrl || "",
        aceptadaPor: o.aceptadaPor || "", aceptadaFecha: o.aceptadaFecha || "",
        actas: actasFila.map(urlActa).filter(Boolean),
        comentarios,
        etiquetaFactura: prov?.personaNatural === "si" ? "Cuenta de cobro" : "Factura",
        tieneComprobanteRecepcion,
        anticipoObligatorio: itemsDelProveedor.length > 0,
      });
    });
  });
  filasTodas.sort((a, b) => (b.fecha || "").localeCompare(a.fecha || "")); // más reciente primero
  const sinTild = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase();
  const filas = filasTodas.filter((f) => (!fEmpresa || f.empresaId === fEmpresa) && (!fTipo || f.tipoClave === fTipo) && (!fDesde || (f.fecha || "") >= fDesde) && (!fHasta || (f.fecha || "") <= fHasta)
    && (!fTexto.trim() || sinTild(`${f.folio} ${f.proveedor} ${f.objetivo}`).includes(sinTild(fTexto.trim().replace(/\s+/g, " ")))));
  const hayFiltro = fEmpresa || fTipo || fDesde || fHasta || fTexto.trim();

  const descargar = () => {
    const encabezado = ["Fecha envío", "Consecutivo", "Tipo", "Empresa", "Proveedor", "Objetivo", "Total solicitud", "Estado de la orden", "Factura / cuenta de cobro", "Fecha de factura", "Vencimiento factura", "Acta de Recibo", "Pago anticipado obligatorio", "Comentarios"];
    const siNo = (b) => (b ? "Sí" : "Falta");
    const cuerpo = filas.map((f) => [f.fecha, f.folio, f.tipo, f.empresa, f.proveedor, f.objetivo, f.total, ESTADO_ETIQUETA[f.estadoOrden] || "Enviada", siNo(f.tieneFactura), f.facturasInfo.map((x, k) => (x.fecha ? `${f.facturasInfo.length > 1 ? `${k + 1}: ` : ""}${x.fecha}` : "")).filter(Boolean).join(" · "), f.facturasInfo.map((x, k) => (x.vencimiento ? `${f.facturasInfo.length > 1 ? `${k + 1}: ` : ""}${x.vencimiento}` : "")).filter(Boolean).join(" · "), siNo(f.tieneComprobanteRecepcion), f.anticipoObligatorio ? "Sí" : "", f.comentarios]);
    const hoja = XLSX.utils.aoa_to_sheet([encabezado, ...cuerpo]);
    hoja["!cols"] = [{ wch: 14 }, { wch: 14 }, { wch: 22 }, { wch: 18 }, { wch: 30 }, { wch: 50 }, { wch: 16 }, { wch: 16 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 18 }, { wch: 60 }];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Órdenes enviadas");
    XLSX.writeFile(libro, `Ordenes_enviadas_${hoy()}.xlsx`);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-end flex-wrap gap-2">
        <button onClick={descargar} disabled={!filas.length} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40 flex items-center gap-1"><FileText size={13} /> Descargar Excel</button>
      </div>

      <FiltrosPlegables activos={hayFiltro} className="bg-white rounded-xl border border-slate-200 p-3 flex flex-wrap gap-3 items-end no-print">
        <div><label className="text-[11px] font-medium text-slate-500">Empresa</label>
          <select value={fEmpresa} onChange={(e) => setFEmpresa(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white"><option value="">Todas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
        <div><label className="text-[11px] font-medium text-slate-500">Tipo</label>
          <select value={fTipo} onChange={(e) => setFTipo(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white"><option value="">Todos</option><option value="compra">OC (orden de compra)</option><option value="servicio">OS/OT (servicio / trabajo)</option></select></div>
        <div><label className="text-[11px] font-medium text-slate-500">Desde</label><input type="date" value={fDesde} onChange={(e) => setFDesde(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
        <div><label className="text-[11px] font-medium text-slate-500">Hasta</label><input type="date" value={fHasta} onChange={(e) => setFHasta(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
        <div><label className="text-[11px] font-medium text-slate-500">Consecutivo, proveedor u objetivo</label><input value={fTexto} onChange={(e) => setFTexto(e.target.value)} placeholder="Buscar..." className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white w-56" /></div>
        {hayFiltro && <button onClick={() => { setFEmpresa(""); setFTipo(""); setFDesde(""); setFHasta(""); setFTexto(""); }} className="text-xs text-slate-500 underline pb-2">Quitar filtros</button>}
        <div className="text-[11px] text-slate-400 pb-2 ml-auto">{filas.length} de {filasTodas.length} órdenes · {new Set(filas.map((f) => f.solicitudId)).size} solicitudes</div>
      </FiltrosPlegables>

      {filas.length === 0 ? (
        <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">{filasTodas.length ? "Ninguna orden coincide con los filtros." : "Todavía no hay órdenes enviadas al proveedor."}</div>
      ) : (
        <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
          <table className="w-full text-sm">
            <thead className="bg-slate-50 text-slate-500 text-xs"><tr>
              <th className="text-left px-4 py-2 font-medium">Fecha envío</th>
              <th className="text-left px-4 py-2 font-medium">Consecutivo</th>
              <th className="text-left px-4 py-2 font-medium">Tipo</th>
              <th className="text-left px-4 py-2 font-medium">Empresa</th>
              <th className="text-left px-4 py-2 font-medium">Proveedor</th>
              <th className="text-left px-4 py-2 font-medium">Objetivo</th>
              <th className="text-right px-4 py-2 font-medium">Total solicitud</th>
              <th className="text-left px-4 py-2 font-medium">Estado de la orden</th>
              <th className="text-center px-4 py-2 font-medium">Factura</th>
              <th className="text-center px-4 py-2 font-medium">Fecha de factura</th>
              <th className="text-left px-4 py-2 font-medium">Comentarios</th>
              <th className="text-center px-4 py-2 font-medium">Acta de Recibo</th>
              <th className="text-center px-4 py-2 font-medium">OC/OS/OT</th>
            </tr></thead>
            <tbody>{filas.map((f) => (
              <tr key={f.id} className="border-t border-slate-100">
                <td className="px-4 py-2 whitespace-nowrap">{f.fecha}</td>
                <td className="px-4 py-2 font-medium text-slate-700 cursor-pointer hover:text-indigo-600" onClick={() => onAbrir?.(f.solicitudId)}>{f.folio}</td>
                <td className="px-4 py-2 text-slate-600">{f.tipo}</td>
                <td className="px-4 py-2 text-slate-600">{f.empresa}</td>
                <td className="px-4 py-2 text-slate-600">{f.proveedor} {f.anticipoObligatorio && <span title="Pago anticipado obligatorio: se paga el valor final negociado antes de despachar" className="text-amber-600 inline-block align-middle"><Timer size={12} /></span>}</td>
                <td className="px-4 py-2 text-slate-600 min-w-[220px] max-w-[300px]" title={f.objetivo}>{f.objetivo ? <div className="line-clamp-3 break-words text-xs leading-tight">{f.objetivo}</div> : <span className="text-slate-300 text-xs">—</span>}</td>
                <td className="px-4 py-2 text-right font-medium">{fmt(f.total)}</td>
                <td className="px-4 py-2">{f.estadoOrden === "enviada" ? <Badge tone="green">Enviada</Badge> : <span title={f.notaEstadoOrden}><Badge tone={f.estadoOrden === "cancelada" ? "red" : "amber"}>{ESTADO_ETIQUETA[f.estadoOrden]}</Badge></span>}</td>
                <td className="px-4 py-2 text-center">{f.tieneFactura ? <div className="flex flex-col items-center gap-0.5">{f.facturasInfo.map((x, k) => <div key={k} className="leading-tight"><span className="inline-flex items-center gap-1.5"><EnlacePrivado path={x.url} className="text-indigo-600 underline text-xs">{f.etiquetaFactura}{f.facturasInfo.length > 1 ? ` ${k + 1}` : ""}</EnlacePrivado><DescargarPrivado path={x.url} className="text-indigo-600 underline text-xs" /></span>{x.vencimiento && <div className="text-[10px] text-slate-500" title="Fecha de vencimiento de la factura">vence {x.vencimiento}</div>}</div>)}</div> : <Badge tone="red">Falta</Badge>}</td>
                <td className="px-4 py-2 text-center text-xs text-slate-600">{f.facturasInfo.some((x) => x.fecha) ? <div className="flex flex-col items-center gap-0.5">{f.facturasInfo.map((x, k) => <div key={k}>{x.fecha ? `${f.facturasInfo.length > 1 ? `${k + 1}: ` : ""}${x.fecha}` : <span className="text-slate-300">—</span>}</div>)}</div> : <span className="text-slate-300">—</span>}</td>
                <td className="px-4 py-2 text-slate-600 min-w-[200px] max-w-[300px]">{f.listaComentarios.length ? <div className="space-y-1">{f.listaComentarios.map((c, k) => <div key={k} className="text-xs whitespace-normal break-words">{c}</div>)}</div> : <span className="text-slate-300 text-xs">—</span>}</td>
                <td className="px-4 py-2 text-center">{f.tieneComprobanteRecepcion ? (f.actas.length ? <div className="flex flex-col items-center gap-0.5">{f.actas.map((u, k) => <EnlacePrivado key={k} path={u} className="text-indigo-600 underline text-xs whitespace-nowrap">Acta de recibo{f.actas.length > 1 ? ` ${k + 1}` : ""}</EnlacePrivado>)}</div> : <Badge tone="green">Sí</Badge>) : <Badge tone="red">Falta</Badge>}</td>
                <td className="px-4 py-2 text-center"><EnlacePrivado path={f.archivo} className="text-indigo-600 underline text-xs">Descargar</EnlacePrivado></td>
              </tr>
            ))}</tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   CRONOGRAMA DE PAGOS — cronograma editable por proyecto, con
   distribución por periodos (mes/semana), exportable a Excel y PDF.
--------------------------------------------------------- */
const NOMBRES_MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
// reconoce el mes de un texto libre como "Abril" o "abril 2026" (sin acentos, sin importar mayúsculas)
function indiceMesDesdeTexto(texto) {
  const limpio = (texto || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "").trim();
  return NOMBRES_MESES.findIndex((m) => limpio.startsWith(m.slice(0, 3))); // reconoce "Abril" y también "Abr"
}
// muestra el mes con tres letras ("Abril" → "Abr", "Abril 2026" → "Abr 2026"); si no es un mes reconocible, lo deja igual
function abrevMes(texto) {
  const m = String(texto || "").match(/^(\s*)([A-Za-zÁÉÍÓÚáéíóúñÑ]+)(.*)$/);
  if (!m || indiceMesDesdeTexto(m[2]) < 0) return texto || "";
  return m[2].charAt(0).toUpperCase() + m[2].slice(1, 3).toLowerCase() + m[3];
}
// año de un periodo: el que trae escrito el mes ("Abr 2026", "Abr/26") o, si no, el del cronograma
function anioDePeriodo(periodo, anioPlan) {
  const m = String(periodo?.mes || "").match(/(\d{4}|\d{2})\s*$/);
  if (m) return m[1].length === 4 ? parseInt(m[1]) : 2000 + parseInt(m[1]);
  return anioPlan ? parseInt(anioPlan) : null;
}
// el mes como se ve en el cronograma: tres letras y año de dos cifras → "Sep/26", "Oct/26"
function etiquetaMes(texto, anioPlan) {
  const base = abrevMes(texto);
  const m = String(base).match(/^\s*([A-Za-zÁÉÍÓÚáéíóúñÑ]+)\s*[\/\-\s]*(\d{4}|\d{2})?\s*$/);
  if (!m || indiceMesDesdeTexto(m[1]) < 0) return base;
  const y = m[2] ? m[2].slice(-2) : (anioPlan ? String(anioPlan).slice(-2) : "");
  return y ? `${m[1]}/${y}` : m[1];
}
// interpreta un rango de días como "14-18" → {desde: 14, hasta: 18}; si no tiene guion, usa todo el mes
function parsearRangoDias(rango) {
  const m = (rango || "").match(/(\d{1,2})\s*-\s*(\d{1,2})/);
  if (m) return { desde: parseInt(m[1]), hasta: parseInt(m[2]) };
  return { desde: 1, hasta: 31 };
}
// reparte los pagos del plan de una solicitud entre los periodos del cronograma de pagos, según la
// fecha de cada pago (anticipo/intermedio/final, o pago único). Si no existe un periodo para el
// mes de un pago, lo crea automáticamente. Devuelve los periodos (con los nuevos agregados) y los
// valores a poner en la fila de ese proyecto.
function distribuirPagosEnPeriodos(solicitud, periodosExistentes, anioPlan) {
  // pagos de cada ítem: su plan confirmado, o el que sugirió el solicitante si aún no se confirma; un ítem
  // sin ningún plan usa la fecha estimada de entrega y su valor total como un solo pago
  const sinIvaPlan = solicitud.tipo === "servicio";
  const tramos = [];
  solicitud.items.forEach((it) => {
    const plan = planConfirmadoItem(solicitud, it) ? planOficialItem(solicitud, it) : planSugeridoItem(solicitud, it);
    const tr = tramosDePago(plan).filter((t) => parseFloat(t.valor) > 0 && t.fecha);
    if (tr.length) tramos.push(...tr);
    else { const totalIt = totalItemConAiu(it, sinIvaPlan); if (totalIt > 0 && solicitud.fechaEstimada) tramos.push({ valor: totalIt, fecha: solicitud.fechaEstimada }); }
  });
  let periodos = [...periodosExistentes];
  const valores = {};
  tramos.forEach((t) => {
    const [anio, mes, dia] = t.fecha.split("-").map(Number);
    const diaNum = dia;
    let periodo = periodos.find((pe) => {
      const idxMes = indiceMesDesdeTexto(pe.mes);
      if (idxMes !== mes - 1) return false;
      if (anioPlan && anioDePeriodo(pe, anioPlan) !== anio) return false; // otro año: no es el mismo periodo
      const { desde, hasta } = parsearRangoDias(pe.rango);
      return diaNum >= desde && diaNum <= hasta;
    });
    if (!periodo) {
      // no hay ningún periodo para ese mes/rango todavía — se crea uno nuevo automáticamente
      const nombreMes = NOMBRES_MESES[mes - 1];
      periodo = { id: nextId(), mes: abrevMes(nombreMes) + (anioPlan && anio !== parseInt(anioPlan) ? ` ${anio}` : ""), etiqueta: "Semana", rango: `${dia}` };
      periodos.push(periodo);
    }
    valores[periodo.id] = r2((parseFloat(valores[periodo.id]) || 0) + parseFloat(t.valor));
  });
  return { periodos, valores };
}

// arma una fecha aproximada (el primer día del rango) para un periodo, usada para poder ordenar
// los pagos cronológicamente al reconstruir el plan de pagos de la solicitud
function fechaAproximadaPeriodo(periodo, anio) {
  const idxMes = indiceMesDesdeTexto(periodo.mes);
  if (idxMes < 0) return null;
  const { desde } = parsearRangoDias(periodo.rango);
  const mesStr = String(idxMes + 1).padStart(2, "0");
  const diaStr = String(Math.min(Math.max(desde, 1), 28)).padStart(2, "0"); // 28 para no salirse de ningún mes
  return `${anioDePeriodo(periodo, anio)}-${mesStr}-${diaStr}`;
}

// operación inversa a distribuirPagosEnPeriodos: toma los valores que quedaron en la fila del plan
// de inversión (después de ajustes manuales) y arma un plan de pagos válido para la solicitud —
// hasta 3 pagos caben como anticipo/intermedio/final; con 1 solo, queda como pago único
function reconstruirPlanDesdePeriodos(proyecto, periodos, anio) {
  const conValor = periodos
    .map((pe) => ({ periodo: pe, valor: parseFloat(proyecto.valores?.[pe.id]) || 0, fecha: fechaAproximadaPeriodo(pe, anio) }))
    .filter((x) => x.valor > 0)
    .sort((a, b) => (a.fecha || "").localeCompare(b.fecha || ""));
  if (!conValor.length) return { error: "No hay ningún valor puesto en las columnas de esta fila." };
  if (conValor.length > 3) return { error: "Esta fila tiene valores en más de 3 periodos — el plan de pagos de una solicitud admite máximo 3 (anticipo, intermedio y final). Consolida los valores en 3 periodos o menos antes de actualizar." };
  if (conValor.some((x) => !x.fecha)) return { error: "Alguno de los periodos con valor no tiene un mes reconocible — revisa el nombre del mes en el encabezado de esa columna." };

  let pagos = planPagosVacio();
  if (conValor.length === 1) {
    pagos = { ...pagos, tipoPago: "contado", pagoUnico: { valor: conValor[0].valor, fecha: conValor[0].fecha } };
  } else if (conValor.length === 2) {
    pagos = { ...pagos, tipoPago: "plan", anticipo: { valor: conValor[0].valor, fecha: conValor[0].fecha }, final: { valor: conValor[1].valor, fecha: conValor[1].fecha } };
  } else {
    pagos = { ...pagos, tipoPago: "plan", anticipo: { valor: conValor[0].valor, fecha: conValor[0].fecha }, intermedio: { activo: true, valor: conValor[1].valor, fecha: conValor[1].fecha }, final: { valor: conValor[2].valor, fecha: conValor[2].fecha } };
  }
  return { pagos };
}

// los cronogramas guardados antes con el nombre "Plan de inversión" se muestran como "Cronograma de Pagos"
// el título del cronograma es fijo: nadie lo cambia desde la pantalla
function tituloCronograma() { return "Cronograma de Pagos"; }
function periodoVacio() { return { id: nextId(), mes: "", etiqueta: "Semana", rango: "" }; }
function proyectoVacio(item) { return { id: nextId(), item, nombre: "", valores: {}, destacado: false, solicitudId: null }; }

function inversionProyecto(proyecto) {
  return Object.values(proyecto.valores || {}).reduce((acc, v) => acc + (parseFloat(v) || 0), 0);
}
function totalPorPeriodo(proyectos, periodoId) {
  return proyectos.reduce((acc, p) => acc + (parseFloat(p.valores?.[periodoId]) || 0), 0);
}
function totalGeneralPlan(proyectos) {
  return proyectos.reduce((acc, p) => acc + inversionProyecto(p), 0);
}

// quita las columnas de periodo (mes/semana) en las que ninguna fila tiene valor: quedan de órdenes que ya no están. Si el plan no tiene
// ningún valor todavía (recién creado), no toca nada para no borrar las columnas que se acaban de agregar a mano.
function quitarPeriodosVacios(p) {
  const usados = new Set();
  (p.proyectos || []).forEach((pr) => Object.entries(pr.valores || {}).forEach(([id, v]) => { if ((parseFloat(v) || 0) !== 0) usados.add(id); }));
  if (!usados.size) return p;
  return { ...p, periodos: p.periodos.filter((pe) => usados.has(pe.id)) };
}
function PlanInversion({ empresas, currentUser, solicitudes, onAbrir, onActualizarSolicitud }) {
  const { datos: planes, cargando, guardar: guardarPlanDB, eliminar: eliminarPlanDB } = useSupabaseTable('planes_inversion', {
    desdeDb: (r) => ({ id: r.id, titulo: r.titulo, empresaId: r.empresa_id, anio: r.anio, periodos: r.datos?.periodos || [], proyectos: r.datos?.proyectos || [] }),
    haciaDb: (r) => ({ id: r.id, titulo: r.titulo, empresa_id: r.empresaId, anio: r.anio, datos: { periodos: r.periodos || [], proyectos: r.proyectos || [] } }),
    orderBy: 'anio',
  });
  const [planActivoId, setPlanActivoId] = useState(null);
  const [fEmpresaPlan, setFEmpresaPlan] = useState("");
  const [fDesde, setFDesde] = useState("");
  const [fHasta, setFHasta] = useState("");
  const [exportandoPDF, setExportandoPDF] = useState(false);
  const [seleccionados, setSeleccionados] = useState([]);
  // buffer local: la pantalla se actualiza al instante con cada tecla; el guardado en Supabase
  // ocurre en segundo plano con un pequeño retraso, para no esperar el viaje de ida y vuelta
  const [planLocal, setPlanLocal] = useState(null);
  const guardarTimer = useRef(null);

  const planesVisibles = fEmpresaPlan ? planes.filter((p) => p.empresaId === fEmpresaPlan) : planes;
  useEffect(() => {
    if (planesVisibles.length && !planesVisibles.some((p) => p.id === planActivoId)) setPlanActivoId(planesVisibles[0].id);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [planes, planActivoId, fEmpresaPlan]);

  // sincroniza el buffer local cuando cambia de plan, o cuando llega la primera carga desde la BD
  useEffect(() => {
    const planDB = planes.find((p) => p.id === planActivoId);
    if (planDB && (!planLocal || planLocal.id !== planDB.id)) { setPlanLocal(planDB); setSeleccionados([]); }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [planActivoId, planes]);

  useEffect(() => {
    if (!exportandoPDF) return;
    const t = setTimeout(() => window.print(), 150);
    const limpiar = () => setExportandoPDF(false);
    window.addEventListener("afterprint", limpiar);
    return () => { clearTimeout(t); window.removeEventListener("afterprint", limpiar); };
  }, [exportandoPDF]);

  const plan = planLocal && planesVisibles.some((p) => p.id === planLocal.id) ? planLocal : null;
  const puedeEditar = puedeEditarPlanInversion(currentUser);
  const puedeCrear = puedeCrearPlanInversion(currentUser);

  // filtro por fechas (desde / hasta): deja visibles solo los periodos (columnas) que caen dentro del rango, y las
  // órdenes que tienen valor en esos periodos. Los totales se calculan solo con lo visible. No modifica lo guardado.
  const hayFiltroFecha = !!(fDesde || fHasta);
  const periodoEnRango = (pe) => {
    const ini = fechaAproximadaPeriodo(pe, plan.anio);
    if (!ini) return true; // sin mes reconocible (ej. columna recién agregada): no se puede clasificar, se deja a la vista
    const { hasta } = parsearRangoDias(pe.rango);
    const [a, m] = ini.split("-");
    const ultimo = new Date(parseInt(a), parseInt(m), 0).getDate();
    const fin = `${a}-${m}-${String(Math.min(hasta, ultimo)).padStart(2, "0")}`;
    return (!fHasta || ini <= fHasta) && (!fDesde || fin >= fDesde);
  };
  const periodosVista = plan ? (hayFiltroFecha ? plan.periodos.filter(periodoEnRango) : plan.periodos) : [];
  const sumaVista = (p) => periodosVista.reduce((acc, pe) => acc + (parseFloat(p.valores?.[pe.id]) || 0), 0);
  const proyectosVista = plan ? (hayFiltroFecha ? plan.proyectos.filter((p) => sumaVista(p) > 0) : plan.proyectos).filter((p) => !(p.solicitudId && solicitudes.length > 0 && !solicitudes.some((x) => x.id === p.solicitudId))) : []; // las filas de solicitudes eliminadas no se muestran
  const totalVistaPeriodo = (id) => totalPorPeriodo(proyectosVista, id);

  // actualiza la pantalla al instante, y guarda en Supabase con un pequeño retraso (no en cada
  // tecla) para no saturar la base de datos en una tabla con tantos campos
  const actualizarPlan = (cambios) => {
    const actualizado = { ...plan, ...cambios };
    setPlanLocal(actualizado);
    if (guardarTimer.current) clearTimeout(guardarTimer.current);
    guardarTimer.current = setTimeout(() => guardarPlanDB(actualizado), 600);
  };

  const crearPlan = async () => {
    const nuevo = { id: nextId(), titulo: "Cronograma de Pagos", empresaId: fEmpresaPlan || empresas[0]?.id || null, anio: new Date().getFullYear(), periodos: [], proyectos: [] };
    const creado = await guardarPlanDB(nuevo);
    if (creado?.id) { setPlanActivoId(creado.id); setPlanLocal(creado); }
  };

  const agregarPeriodo = () => actualizarPlan({ periodos: [...(plan.periodos || []), periodoVacio()] });
  const quitarPeriodo = (id) => {
    const nuevosProyectos = plan.proyectos.map((p) => { const v = { ...p.valores }; delete v[id]; return { ...p, valores: v }; });
    actualizarPlan({ periodos: plan.periodos.filter((pe) => pe.id !== id), proyectos: nuevosProyectos });
  };
  const editarPeriodo = (id, campo, val) => actualizarPlan({ periodos: plan.periodos.map((pe) => (pe.id === id ? { ...pe, [campo]: val } : pe)) });

  const agregarProyecto = () => actualizarPlan({ proyectos: [...(plan.proyectos || []), proyectoVacio((plan.proyectos?.length || 0) + 1)] });
  const quitarProyecto = (id) => actualizarPlan({ proyectos: plan.proyectos.filter((p) => p.id !== id) });
  const alternarSeleccion = (id) => setSeleccionados((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  const todosSeleccionados = plan?.proyectos.length > 0 && seleccionados.length === plan.proyectos.length;
  const alternarTodos = () => setSeleccionados(todosSeleccionados ? [] : plan.proyectos.map((p) => p.id));
  const borrarSeleccionados = () => {
    if (!seleccionados.length) return;
    if (!confirm(`¿Borrar ${seleccionados.length} orden(es) del cronograma? Esto no se puede deshacer.`)) return;
    actualizarPlan({ proyectos: plan.proyectos.filter((p) => !seleccionados.includes(p.id)) });
    setSeleccionados([]);
  };
  const editarProyecto = (id, campo, val) => actualizarPlan({ proyectos: plan.proyectos.map((p) => (p.id === id ? { ...p, [campo]: val } : p)) });
  const editarValor = (proyectoId, periodoId, val) => actualizarPlan({ proyectos: plan.proyectos.map((p) => (p.id === proyectoId ? { ...p, valores: { ...p.valores, [periodoId]: val } } : p)) });

  // vincula la fila con una solicitud real: trae el objetivo, y reparte cada pago de su plan de
  // pagos en el periodo (mes) que le corresponda según la fecha — creando periodos nuevos si hace falta
  const vincularSolicitud = (proyectoId, solicitudId) => {
    if (!solicitudId) { actualizarPlan({ proyectos: plan.proyectos.map((p) => (p.id === proyectoId ? { ...p, solicitudId: null } : p)) }); return; }
    const solicitud = solicitudes.find((s) => s.id === solicitudId);
    if (!solicitud) return;
    const { periodos: periodosActualizados, valores } = distribuirPagosEnPeriodos(solicitud, plan.periodos, plan.anio);
    actualizarPlan({
      periodos: periodosActualizados,
      proyectos: plan.proyectos.map((p) => (p.id === proyectoId ? { ...p, solicitudId, nombre: `${solicitud.folio} — ${solicitud.objetivo}`, valores } : p)),
    });
  };

  // arma automáticamente una fila por cada solicitud real de la empresa/año del plan que todavía
  // no esté vinculada — no duplica las que ya existen, y no toca las filas manuales que haya
  // solicitudes que se pueden sumar a un cronograma: de su empresa, con pagos en su año y que no estén ya en él
  const ESTADOS_OC = ["oc_enviada", "recepcion", "completada"];
  const candidatasDe = (p, soloConOrdenEnviada) => {
    const yaVinculadas = new Set(p.proyectos.map((x) => x.solicitudId).filter(Boolean));
    const anioTieneAlgunPago = (s) => {
      const fechas = s.items.flatMap((it) => tramosDePago(planConfirmadoItem(s, it) ? planOficialItem(s, it) : planSugeridoItem(s, it)).filter((t) => parseFloat(t.valor) > 0 && t.fecha).map((t) => t.fecha));
      if (fechas.length) return fechas.some((f) => f.startsWith(String(p.anio)));
      return (s.fechaEstimada || s.fechaCreacion || "").startsWith(String(p.anio));
    };
    return solicitudes.filter((s) =>
      s.status !== "rechazada" &&
      (!soloConOrdenEnviada || ESTADOS_OC.includes(s.status)) &&
      (!p.empresaId || s.empresaId === p.empresaId) &&
      anioTieneAlgunPago(s) &&
      !yaVinculadas.has(s.id)
    );
  };
  const planConNuevas = (p, candidatas) => {
    let periodos = [...p.periodos];
    let siguienteItem = (p.proyectos.reduce((max, x) => Math.max(max, parseFloat(x.item) || 0), 0)) + 1;
    const nuevosProyectos = candidatas.map((s) => {
      const r = distribuirPagosEnPeriodos(s, periodos, p.anio);
      periodos = r.periodos;
      return { id: nextId(), item: siguienteItem++, nombre: `${s.folio} — ${s.objetivo}`, valores: r.valores, destacado: false, solicitudId: s.id };
    });
    return { ...p, periodos, proyectos: [...p.proyectos, ...nuevosProyectos] };
  };
  const generarDesdeSolicitudes = () => {
    const candidatas = candidatasDe(plan, false);
    if (!candidatas.length) {
      const limpio = quitarPeriodosVacios(plan);
      if (limpio.periodos.length !== plan.periodos.length) { actualizarPlan({ periodos: limpio.periodos }); return; }
      alert("No hay solicitudes nuevas por agregar a este cronograma. Solo se agregan las de la misma empresa y con pagos en el año del cronograma (si la orden es de otra empresa o de otro año, está en el cronograma de esa empresa/año).");
      return;
    }
    const nuevo = quitarPeriodosVacios(planConNuevas(plan, candidatas));
    actualizarPlan({ periodos: nuevo.periodos, proyectos: nuevo.proyectos });
  };

  // CHEQUEO CRUZADO con el reporte «Gestión integral de OC/OS/OT»: compara las órdenes enviadas de la empresa del cronograma
  // contra las filas del cronograma, para detectar a tiempo faltantes, sobrantes y diferencias de valor
  const chequeoCruzado = () => {
    if (!plan) return null;
    const conOrden = solicitudes.filter((s) => (!plan.empresaId || s.empresaId === plan.empresaId) && ESTADOS_OC.includes(s.status) && (s.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoFirmadoUrl));
    const nOrdenes = conOrden.reduce((a, s) => a + (s.ocEnviada.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl).length, 0);
    const vinculadas = plan.proyectos.filter((p) => p.solicitudId && !esHuerfana(p));
    const idsPlan = new Set(vinculadas.map((p) => p.solicitudId));
    const idsReporte = new Set(conOrden.map((s) => s.id));
    const idsCandidatas = new Set(candidatasDe(plan, true).map((s) => s.id));
    const faltan = conOrden.filter((s) => !idsPlan.has(s.id)).map((s) => ({ folio: s.folio, motivo: idsCandidatas.has(s.id) ? "falta agregarla (pulsa «Actualizar cronograma»)" : `sus pagos no caen en ${plan.anio}` }));
    const sobran = vinculadas.filter((p) => !idsReporte.has(p.solicitudId)).map((p) => { const sol = solicitudes.find((x) => x.id === p.solicitudId); return { folio: sol?.folio || "?", motivo: `en el reporte no aparece (estado: ${PASOS.find((x) => x.key === sol?.status)?.label || sol?.status})` }; });
    const valores = vinculadas.filter((p) => idsReporte.has(p.solicitudId)).map((p) => { const sol = solicitudes.find((x) => x.id === p.solicitudId); return { folio: sol.folio, cron: inversionProyecto(p), real: totalSolicitud(sol) }; }).filter((d) => Math.abs(d.cron - d.real) > 1);
    return { nOrdenes, nSol: conOrden.length, nFilas: vinculadas.length, manuales: plan.proyectos.filter((p) => !p.solicitudId).length, faltan, sobran, valores };
  };

  const esHuerfana = (pr) => !!pr.solicitudId && solicitudes.length > 0 && !solicitudes.some((x) => x.id === pr.solicitudId);
  const actualizarCronograma = () => {
    if (!plan) return;
    const huerfanas = plan.proyectos.filter(esHuerfana);
    const candidatas = candidatasDe(plan, true);
    const base = { ...plan, proyectos: plan.proyectos.filter((pr) => !esHuerfana(pr)) };
    const nVacios = plan.periodos.length - quitarPeriodosVacios(base).periodos.length;
    if (!huerfanas.length && !candidatas.length && !nVacios) { alert("El cronograma ya está al día: no hay solicitudes eliminadas, órdenes nuevas por agregar ni periodos vacíos."); return; }
    const partes = [];
    if (huerfanas.length) partes.push(`quitar ${huerfanas.length} fila(s) de solicitudes que ya fueron eliminadas`);
    if (candidatas.length) partes.push(`agregar ${candidatas.length} orden(es) nueva(s)`);
    if (nVacios) partes.push(`quitar ${nVacios} columna(s) de periodos sin valores`);
    if (!confirm(`Se va a ${partes.join(" y ")}. ¿Continuar?`)) return;
    const nuevo = quitarPeriodosVacios(candidatas.length ? planConNuevas(base, candidatas) : base);
    actualizarPlan({ periodos: nuevo.periodos, proyectos: nuevo.proyectos });
  };

  // automático: cada orden ya enviada al proveedor entra sola al cronograma de su empresa (y año), sin pulsar nada.
  // Si la empresa aún no tiene cronograma, se crea (solo quien tiene permiso para crearlos).
  const intentadasAuto = useRef(new Set());
  useEffect(() => {
    if (cargando || !puedeEditar || !solicitudes?.length) return;
    planes.forEach((p) => {
      if (planLocal?.id === p.id && guardarTimer.current) return; // hay cambios a mano sin guardar: no se pisan
      const nuevas = candidatasDe(p, true).filter((sol) => !intentadasAuto.current.has(`${p.id}:${sol.id}`));
      if (!nuevas.length) return;
      nuevas.forEach((sol) => intentadasAuto.current.add(`${p.id}:${sol.id}`));
      const nuevo = planConNuevas(p, nuevas);
      guardarPlanDB(nuevo);
      if (planLocal?.id === p.id) setPlanLocal(nuevo);
    });
    if (puedeCrear) {
      empresas.forEach((e) => {
        if (planes.some((p) => p.empresaId === e.id) || intentadasAuto.current.has(`empresa:${e.id}`)) return;
        const base = { id: nextId(), titulo: "Cronograma de Pagos", empresaId: e.id, anio: new Date().getFullYear(), periodos: [], proyectos: [] };
        const nuevas = candidatasDe(base, true);
        if (!nuevas.length) return;
        intentadasAuto.current.add(`empresa:${e.id}`);
        guardarPlanDB(planConNuevas(base, nuevas));
      });
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [solicitudes, planes, cargando, puedeEditar, puedeCrear]);

  // empuja los valores (ya ajustados a mano) de una fila vinculada de vuelta al plan de pagos
  // real de la solicitud — deja el plan como "confirmado" ya que viene de un ajuste deliberado
  const [actualizando, setActualizando] = useState(null);
  const actualizarPlanDePagos = async (proyecto) => {
    const solicitud = solicitudes.find((s) => s.id === proyecto.solicitudId);
    if (!solicitud) return;
    if (solicitud.items.length > 1) { alert("Esta solicitud tiene varios ítems y cada uno maneja su propio plan de pagos. Ajusta el plan de cada ítem dentro de la solicitud (enlace «Ver solicitud vinculada»)."); return; }
    const { pagos, error } = reconstruirPlanDesdePeriodos(proyecto, plan.periodos, plan.anio);
    if (error) { alert(error); return; }
    if (!confirm(`Esto va a reemplazar el plan de pagos de la solicitud ${solicitud.folio} con los valores puestos en esta fila. ¿Confirmas?`)) return;
    setActualizando(proyecto.id);
    // el plan de pagos ahora vive en cada ítem: aquí solo se puede empujar de vuelta cuando la solicitud tiene un único ítem
    await onActualizarSolicitud({ ...solicitud, items: solicitud.items.map((it) => ({ ...it, pagos, pagosConfirmados: true, pagosConfirmadosPor: { nombre: currentUser.nombre, rol: currentUser.rol } })) });
    setActualizando(null);
    alert(`Plan de pagos de ${solicitud.folio} actualizado.`);
  };

  const descargarExcel = () => {
    if (!plan) return;
    const filas = [];
    filas.push([tituloCronograma(plan.titulo).toUpperCase()]);
    filas.push([]);
    filas.push(["ITEM", "ORDEN", "VALOR TOTAL", ...periodosVista.map((pe) => etiquetaMes(pe.mes, plan.anio))]);
    filas.push(["", "", "", ...periodosVista.map((pe) => pe.etiqueta)]);
    filas.push(["", "", "", ...periodosVista.map((pe) => pe.rango)]);
    proyectosVista.forEach((p) => {
      filas.push([p.item, p.nombre, sumaVista(p), ...periodosVista.map((pe) => parseFloat(p.valores?.[pe.id]) || "")]);
    });
    filas.push(["", "VALOR TOTAL", proyectosVista.reduce((acc, p) => acc + sumaVista(p), 0), ...periodosVista.map((pe) => totalVistaPeriodo(pe.id))]);
    const hoja = XLSX.utils.aoa_to_sheet(filas);
    hoja["!cols"] = [{ wch: 6 }, { wch: 45 }, { wch: 16 }, ...periodosVista.map(() => ({ wch: 14 }))];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Cronograma de pagos");
    XLSX.writeFile(libro, `${tituloCronograma(plan.titulo).replace(/[^a-zA-Z0-9]/g, "_")}_${plan.anio}.xlsx`);
  };

  if (cargando) return <div className="text-sm text-slate-400">Cargando...</div>;

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <p className="text-xs text-slate-400">Cronograma editable por orden, con distribución en el tiempo — exportable a Excel y PDF.</p>
        </div>
        <div className="flex items-center gap-2 no-print">
          {planes.length > 0 && (
            <select value={fEmpresaPlan} onChange={(e) => setFEmpresaPlan(e.target.value)} title="Filtrar por empresa" className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white">
              <option value="">Todas las empresas</option>
              {empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}
            </select>
          )}
          {planesVisibles.length > 1 && (
            <select value={planActivoId || ""} onChange={(e) => setPlanActivoId(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm">
              {planesVisibles.map((p) => <option key={p.id} value={p.id}>{tituloCronograma(p.titulo)} — {empresas.find((e) => e.id === p.empresaId)?.nombre || "Sin empresa"} ({p.anio})</option>)}
            </select>
          )}
          {puedeCrear && <button onClick={crearPlan} className="text-xs bg-white border border-slate-200 text-slate-600 px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Plus size={13} /> Nuevo plan</button>}
          {plan && puedeEditar && <button onClick={actualizarCronograma} className="text-xs bg-amber-500 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><RefreshCw size={13} /> Actualizar cronograma</button>}
          {plan && puedeEditar && <button onClick={generarDesdeSolicitudes} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><TrendingUp size={13} /> Generar desde solicitudes</button>}
          {plan && puedeEditar && seleccionados.length > 0 && <button onClick={borrarSeleccionados} className="text-xs bg-rose-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Trash2 size={13} /> Borrar seleccionadas ({seleccionados.length})</button>}
          {plan && <button onClick={descargarExcel} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><FileText size={13} /> Excel</button>}
          {plan && <button onClick={() => setExportandoPDF(true)} className="text-xs bg-slate-800 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><FileText size={13} /> PDF</button>}
        </div>
      </div>

      {!plan ? (
        <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">
          {fEmpresaPlan && planes.length > 0 ? (puedeCrear ? <>Esta empresa no tiene cronograma de pagos todavía. <button onClick={crearPlan} className="text-indigo-600 underline">Crear uno</button></> : "Esta empresa no tiene cronograma de pagos todavía.")
            : puedeCrear ? <>No hay ningún cronograma de pagos todavía. <button onClick={crearPlan} className="text-indigo-600 underline">Crear el primero</button></> : "No hay ningún cronograma de pagos todavía."}
        </div>
      ) : (
        <>
          <div className="bg-white rounded-xl border border-slate-200 p-3 flex flex-wrap gap-3 items-end no-print">
            <div><label className="text-[11px] font-medium text-slate-500">Desde</label><input type="date" value={fDesde} onChange={(e) => setFDesde(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
            <div><label className="text-[11px] font-medium text-slate-500">Hasta</label><input type="date" value={fHasta} onChange={(e) => setFHasta(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
            {hayFiltroFecha && <button onClick={() => { setFDesde(""); setFHasta(""); }} className="text-xs text-slate-500 underline pb-2">Quitar filtro</button>}
            {hayFiltroFecha && <div className="text-[11px] text-slate-400 pb-2 ml-auto">{periodosVista.length} de {plan.periodos.length} periodos · {proyectosVista.length} de {plan.proyectos.length} órdenes</div>}
          </div>
          {puedeEditar && (
            <div className="bg-white rounded-xl border border-slate-200 p-4 grid grid-cols-1 md:grid-cols-3 gap-3 no-print">
              <div><label className="text-[11px] font-medium text-slate-500">Título</label><div className="w-full mt-1 border border-slate-100 bg-slate-50 text-slate-500 rounded-lg px-2 py-1.5 text-sm">{tituloCronograma(plan.titulo)}</div></div>
              <div><label className="text-[11px] font-medium text-slate-500">Empresa</label><select value={plan.empresaId || ""} onChange={(e) => actualizarPlan({ empresaId: e.target.value })} className="w-full mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="">—</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
              <div><label className="text-[11px] font-medium text-slate-500">Año</label><input type="number" value={plan.anio} onChange={(e) => actualizarPlan({ anio: e.target.value })} className="w-full mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm" /></div>
            </div>
          )}

          {(() => {
            const c = chequeoCruzado();
            if (!c) return null;
            const ok = !c.faltan.length && !c.sobran.length && !c.valores.length;
            return (
              <div className={`rounded-xl border p-3 text-xs no-print ${ok ? "bg-emerald-50 border-emerald-200 text-emerald-800" : "bg-amber-50 border-amber-300 text-amber-900"}`}>
                <div className="font-medium">Chequeo cruzado con «Gestión integral de OC/OS/OT» {ok ? "— todo coincide ✓" : "— hay diferencias"}</div>
                <div className="mt-0.5">Reporte: <b>{c.nOrdenes}</b> órdenes de proveedor en <b>{c.nSol}</b> solicitudes · Cronograma: <b>{c.nFilas}</b> filas de solicitudes{c.manuales ? ` (más ${c.manuales} fila(s) manual(es))` : ""}.{c.nOrdenes > c.nSol ? " Una solicitud con varios proveedores cuenta como varias órdenes en el reporte y como una sola fila aquí." : ""}</div>
                {c.faltan.length > 0 && <div className="mt-1"><b>En el reporte y no en el cronograma:</b> {c.faltan.map((x) => `${x.folio} (${x.motivo})`).join("; ")}.</div>}
                {c.sobran.length > 0 && <div className="mt-1"><b>En el cronograma y no en el reporte:</b> {c.sobran.map((x) => `${x.folio} (${x.motivo})`).join("; ")}.</div>}
                {c.valores.length > 0 && <div className="mt-1"><b>Valor distinto al de la solicitud:</b> {c.valores.slice(0, 10).map((x) => `${x.folio} (cronograma ${fmt(x.cron)} · solicitud ${fmt(x.real)})`).join("; ")}{c.valores.length > 10 ? ` y ${c.valores.length - 10} más` : ""}.</div>}
              </div>
            );
          })()}

          <style>{`
            @media print {
              .print-wrapper-oculto { display: block !important; }
              body * { visibility: hidden; }
              #plan-imprimible, #plan-imprimible * { visibility: visible; }
              #plan-imprimible { position: absolute; left: 0; top: 0; width: 100%; border: none !important; }
              #plan-imprimible .no-print { display: none !important; }
              @page { size: landscape; margin: 10mm; }
            }
          `}</style>
          <div id="plan-imprimible" className="bg-white rounded-xl border border-slate-200 p-4 overflow-x-auto">
            <div className="text-center font-semibold text-slate-800 mb-3 text-sm">{tituloCronograma(plan.titulo)}</div>
            <table className="w-full text-xs border-collapse min-w-[900px]">
              <thead>
                <tr className="bg-slate-50">
                  {puedeEditar && <th rowSpan={3} className="no-print border border-slate-200 px-1 py-1.5 w-6"><input type="checkbox" checked={todosSeleccionados} onChange={alternarTodos} /></th>}
                  <th rowSpan={3} className="border border-slate-200 px-2 py-1.5 w-10">ITEM</th>
                  <th rowSpan={3} className="border border-slate-200 px-2 py-1.5 min-w-[340px]">ORDEN</th>
                  <th rowSpan={3} className="border border-slate-200 px-2 py-1.5 w-28">VALOR TOTAL</th>
                  {periodosVista.map((pe) => (
                    <th key={pe.id} className="border border-slate-200 px-1 py-1 min-w-[72px] max-w-[80px] relative group">
                      {puedeEditar ? <input key={`${pe.id}-${etiquetaMes(pe.mes, plan.anio)}`} defaultValue={etiquetaMes(pe.mes, plan.anio)} onBlur={(e) => { if (e.target.value !== etiquetaMes(pe.mes, plan.anio)) editarPeriodo(pe.id, "mes", e.target.value); }} placeholder="Mes" className="w-full text-center text-xs font-semibold border-0 bg-transparent focus:bg-white" /> : etiquetaMes(pe.mes, plan.anio)}
                      {puedeEditar && <button onClick={() => quitarPeriodo(pe.id)} className="no-print absolute -top-1 -right-1 text-rose-400 hover:text-rose-600 bg-white rounded-full opacity-0 group-hover:opacity-100"><Trash2 size={11} /></button>}
                    </th>
                  ))}
                  {puedeEditar && <th rowSpan={3} className="no-print border border-slate-200 px-2 py-1.5 w-10"><button onClick={agregarPeriodo} title="Agregar periodo" className="text-indigo-600"><Plus size={14} /></button></th>}
                </tr>
                <tr className="bg-slate-50">
                  {periodosVista.map((pe) => (
                    <th key={pe.id} className="border border-slate-200 px-1 py-1">
                      {puedeEditar ? <input value={pe.etiqueta} onChange={(e) => editarPeriodo(pe.id, "etiqueta", e.target.value)} className="w-full text-center text-[11px] border-0 bg-transparent focus:bg-white" /> : pe.etiqueta}
                    </th>
                  ))}
                </tr>
                <tr className="bg-slate-50">
                  {periodosVista.map((pe) => (
                    <th key={pe.id} className="border border-slate-200 px-1 py-1">
                      {puedeEditar ? <input value={pe.rango} onChange={(e) => editarPeriodo(pe.id, "rango", e.target.value)} placeholder="Rango" className="w-full text-center text-[11px] font-normal border-0 bg-transparent focus:bg-white" /> : pe.rango}
                    </th>
                  ))}
                </tr>
              </thead>
              <tbody>
                {proyectosVista.map((p) => (
                  <tr key={p.id} className={`${p.destacado ? "bg-emerald-100/70" : ""} ${seleccionados.includes(p.id) ? "outline outline-2 outline-indigo-300" : ""}`}>
                    {puedeEditar && <td className="no-print border border-slate-200 px-1 py-1.5 text-center align-top"><input type="checkbox" checked={seleccionados.includes(p.id)} onChange={() => alternarSeleccion(p.id)} /></td>}
                    <td className="border border-slate-200 px-2 py-1.5 text-center align-top">
                      <div className="flex items-center gap-1 justify-center">
                        {p.item}
                        {puedeEditar && <button onClick={() => quitarProyecto(p.id)} className="no-print text-slate-300 hover:text-rose-500"><Trash2 size={11} /></button>}
                      </div>
                      {puedeEditar && <label className="no-print flex items-center justify-center gap-1 mt-1 text-[9px] text-slate-400"><input type="checkbox" checked={!!p.destacado} onChange={(e) => editarProyecto(p.id, "destacado", e.target.checked)} /> resaltar</label>}
                    </td>
                    <td className="border border-slate-200 px-2 py-1.5 align-top">
                      {esHuerfana(p) && <div className="no-print text-[10px] text-rose-600 font-medium mb-1">Solicitud eliminada — usa «Actualizar cronograma» para quitar esta fila.</div>}
                      {p.solicitudId && !esHuerfana(p) && onAbrir && <button onClick={() => onAbrir(p.solicitudId)} className="no-print text-[10px] text-indigo-600 underline mb-1 block">Ver solicitud vinculada →</button>}
                      {p.solicitudId && !esHuerfana(p) && <div className="no-print text-[9px] text-slate-400 mb-1">Los valores por periodo se trajeron del plan de pagos de esa solicitud — puedes ajustarlos aquí y luego actualizarla.</div>}
                      {p.solicitudId && puedeEditar && solicitudes.find((x) => x.id === p.solicitudId)?.items.length === 1 && !(solicitudes.find((x) => x.id === p.solicitudId)?.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoFirmadoUrl) && (
                        <button onClick={() => actualizarPlanDePagos(p)} disabled={actualizando === p.id} className="no-print text-[10px] bg-amber-500 text-white px-2 py-1 rounded font-medium mb-1 flex items-center gap-1 disabled:opacity-50">
                          <CalendarClock size={11} /> {actualizando === p.id ? "Actualizando..." : "Actualizar plan de pagos"}
                        </button>
                      )}
                      {puedeEditar ? <textarea value={p.nombre} onChange={(e) => editarProyecto(p.id, "nombre", e.target.value)} rows={p.nombre?.length > 80 ? 4 : 1} className="w-full text-xs border-0 bg-transparent resize-y focus:bg-white" /> : <span className="whitespace-pre-wrap">{p.nombre}</span>}
                    </td>
                    <td className="border border-slate-200 px-2 py-1.5 text-right align-top font-medium">{fmt(sumaVista(p))}</td>
                    {periodosVista.map((pe) => (
                      <td key={pe.id} className="border border-slate-200 px-1 py-1.5 text-right align-top">
                        {puedeEditar ? <InputMiles value={p.valores?.[pe.id] || ""} onChange={(v) => editarValor(p.id, pe.id, v)} className="w-full text-right text-xs border-0 bg-transparent focus:bg-white px-1" /> : (parseFloat(p.valores?.[pe.id]) > 0 ? fmt(p.valores[pe.id]) : "")}
                      </td>
                    ))}
                    {puedeEditar && <td className="no-print border border-slate-200"></td>}
                  </tr>
                ))}
                <tr className="bg-slate-100 font-semibold">
                  {puedeEditar && <td className="no-print border border-slate-200"></td>}
                  <td className="border border-slate-200 px-2 py-1.5 text-center">{proyectosVista.length}</td>
                  <td className="border border-slate-200 px-2 py-1.5">VALOR TOTAL</td>
                  <td className="border border-slate-200 px-2 py-1.5 text-right">{fmt(proyectosVista.reduce((acc, p) => acc + sumaVista(p), 0))}</td>
                  {periodosVista.map((pe) => (
                    <td key={pe.id} className="border border-slate-200 px-2 py-1.5 text-right">{fmt(totalVistaPeriodo(pe.id))}</td>
                  ))}
                  {puedeEditar && <td className="no-print border border-slate-200"></td>}
                </tr>
              </tbody>
            </table>
            {puedeEditar && <button onClick={agregarProyecto} className="no-print mt-3 text-xs text-indigo-600 font-medium flex items-center gap-1"><Plus size={13} /> Agregar orden</button>}
          </div>
        </>
      )}
    </div>
  );
}


function Estadisticas({ solicitudes, areas, empresas, proveedores }) {
  const [filtroEmpresa, setFiltroEmpresa] = useState("todas");
  const [fDesde, setFDesde] = useState("");
  const [fHasta, setFHasta] = useState("");
  const base = solicitudes.filter((s) =>
    (filtroEmpresa === "todas" || s.empresaId === filtroEmpresa) &&
    (!fDesde || s.fechaCreacion >= fDesde) &&
    (!fHasta || s.fechaCreacion <= fHasta)
  );

  const porArea = areas.map((a) => { const sols = base.filter((s) => s.areaId === a.id && !ESTADOS_SIN_COMPROMISO.includes(s.status)); return { nombre: a.nombre, monto: sols.reduce((acc, s) => acc + totalSolicitud(s), 0), n: sols.length }; });
  const porAreaVisible = porArea.filter((a) => a.monto > 0).sort((a, b) => b.monto - a.monto); // solo áreas con monto, con TODAS sus etiquetas visibles
  const porTipo = [{ nombre: "Compra", value: base.filter((s) => s.tipo === "compra").length }, { nombre: "Servicio", value: base.filter((s) => s.tipo === "servicio").length }];
  const porEstado = [
    ...PASOS_ACTIVOS.filter((p) => p.key !== "recepcion").map((p) => ({ nombre: p.label, value: base.filter((s) => s.status === p.key).length })),
    { nombre: "Recepción / Ejecución (pendiente)", value: base.filter((s) => s.status === "recepcion" && !s.recepcion?.recibidoSatisfaccion).length },
    { nombre: "Recibida (falta evaluación)", value: base.filter((s) => s.status === "recepcion" && s.recepcion?.recibidoSatisfaccion).length },
  ].filter((e) => e.value > 0);
  const porEmpresaComparativo = empresas.map((e) => ({ nombre: e.nombre, monto: solicitudes.filter((s) => s.empresaId === e.id && s.status !== "rechazada" && s.firmas?.financiera?.aprobado === true).reduce((acc, s) => acc + totalSolicitud(s), 0) })).filter((e) => e.monto > 0); // solo órdenes ya aprobadas por Dirección Financiera
  // monto adjudicado por proveedor: cuenta UNA orden por solicitud y proveedor, y reparte el monto por mes de creación de la solicitud
  const proveedorDatos = {};
  const mesesSet = new Set();
  const porMesResumen = {}; // mes -> { monto, ordenes (solicitud+proveedor), solicitudes }
  const ESTADOS_ADJUDICADA = ["orden", "oc_enviada", "recepcion", "completada"]; // solo lo ya aprobado (Dirección Financiera / Gerencia) con orden generada en adelante
  base.forEach((s) => {
    if (!ESTADOS_ADJUDICADA.includes(s.status)) return;
    const mes = (s.fechaCreacion || "").slice(0, 7);
    s.items.forEach((it) => {
      if (!it.cotizaciones.length) return;
      const idx = idxCotizacionActiva(it, s.tipo === "servicio");
      const cot = it.cotizaciones[idx]; if (!cot) return;
      const prov = proveedores.find((p) => p.id === cot.proveedorId)?.nombre || cot.proveedorNombre || "—";
      const d = (proveedorDatos[prov] = proveedorDatos[prov] || { monto: 0, ordenes: new Set(), porMes: {} });
      const total = desgloseCotizacion(cot, it.cantidad).total;
      d.monto += total;
      d.ordenes.add(s.id);
      if (mes) { const r = (porMesResumen[mes] = porMesResumen[mes] || { monto: 0, ordenes: new Set(), solicitudes: new Set() }); r.monto += total; r.ordenes.add(`${s.id}|${prov}`); r.solicitudes.add(s.id); }
      if (mes) { const pm = (d.porMes[mes] = d.porMes[mes] || { monto: 0, ordenes: new Set() }); pm.monto += total; pm.ordenes.add(s.id); mesesSet.add(mes); }
    });
  });
  const mesesProv = [...mesesSet].sort();
  const tonoMes = (i) => (i % 2 === 0 ? "bg-sky-50" : "bg-slate-100"); // meses alternados en dos colores
  const etiquetaMesProv = (m) => { const [a, mm] = m.split("-"); return `${NOMBRES_MESES[parseInt(mm) - 1]?.slice(0, 3) || mm}/${a.slice(2)}`; };
  const porProveedor = Object.entries(proveedorDatos).map(([nombre, d]) => ({ nombre, monto: d.monto, nOrdenes: d.ordenes.size, porMes: Object.fromEntries(Object.entries(d.porMes).map(([m, v]) => [m, { monto: v.monto, n: v.ordenes.size }])) })).sort((a, b) => b.monto - a.monto);
  // LEAD TIME (días): desde que se crea la solicitud hasta que se envía la orden al proveedor y hasta que se completa; separado por compras y servicios
  const dif = (a, b) => Math.max(0, (new Date(b) - new Date(a)) / 86400000);
  const entradaEstado = (s, key) => (s.historialEstados || []).find((h) => h.status === key)?.fecha;
  const inicioSol = (s) => s.historialEstados?.[0]?.fecha || s.fechaCreacion;
  const ETAPAS_LEAD = ["aprobacion_director", "cotizando", "comparativo", "aprobacion_financiera", "aprobacion_gerencia", "orden", "oc_enviada", "recepcion"];
  const prom = (arr) => (arr.length ? arr.reduce((a, x) => a + x, 0) / arr.length : null);
  const leadTime = (tipo) => {
    const lista = base.filter((s) => s.tipo === tipo && inicioSol(s));
    const totales = lista.filter((s) => s.status === "completada" && entradaEstado(s, "completada")).map((s) => dif(inicioSol(s), entradaEstado(s, "completada")));
    const aEnvio = lista.filter((s) => entradaEstado(s, "oc_enviada")).map((s) => dif(inicioSol(s), entradaEstado(s, "oc_enviada")));
    const porEtapa = {};
    lista.forEach((s) => {
      const h = s.historialEstados || [];
      h.forEach((e, i) => { if (!h[i + 1] || !ETAPAS_LEAD.includes(e.status)) return; (porEtapa[e.status] = porEtapa[e.status] || {}); porEtapa[e.status][s.id] = (porEtapa[e.status][s.id] || 0) + dif(e.fecha, h[i + 1].fecha); });
    });
    const etapas = Object.fromEntries(ETAPAS_LEAD.map((k) => [k, prom(Object.values(porEtapa[k] || {}))]));
    const nEtapas = Object.fromEntries(ETAPAS_LEAD.map((k) => [k, Object.keys(porEtapa[k] || {}).length]));
    return { total: prom(totales), nTotal: totales.length, envio: prom(aEnvio), nEnvio: aEnvio.length, etapas, nEtapas };
  };
  const leadCompra = leadTime("compra"), leadServicio = leadTime("servicio");
  const fd = (v) => (v === null || v === undefined ? "—" : `${Math.round(v * 1440).toLocaleString("es-CO")} min`);
  const totalGeneral = base.reduce((acc, s) => acc + totalSolicitud(s), 0);
  const ivaGeneral = base.reduce((acc, s) => acc + desgloseSolicitud(s).iva, 0);

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <FiltrosPlegables activos={!!(fDesde || fHasta || filtroEmpresa !== "todas")} className="flex items-end gap-3 flex-wrap">
          <div>
            <div className="text-[11px] font-medium text-slate-500 mb-1">Filtrar por empresa</div>
            <select value={filtroEmpresa} onChange={(e) => setFiltroEmpresa(e.target.value)} className="border border-slate-200 rounded-lg px-3 py-1.5 text-sm">
              <option value="todas">Todas las empresas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}
            </select>
          </div>
          <div>
            <div className="text-[11px] font-medium text-slate-500 mb-1">Desde</div>
            <input type="date" value={fDesde} onChange={(e) => setFDesde(e.target.value)} className="border border-slate-200 rounded-lg px-3 py-1.5 text-sm" />
          </div>
          <div>
            <div className="text-[11px] font-medium text-slate-500 mb-1">Hasta</div>
            <input type="date" value={fHasta} onChange={(e) => setFHasta(e.target.value)} className="border border-slate-200 rounded-lg px-3 py-1.5 text-sm" />
          </div>
          {(fDesde || fHasta) && <button onClick={() => { setFDesde(""); setFHasta(""); }} className="text-xs text-slate-500 underline mb-1.5">Limpiar fechas</button>}
        </FiltrosPlegables>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Total solicitudes</div><div className="text-2xl font-semibold text-slate-800">{base.length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Completadas</div><div className="text-2xl font-semibold text-emerald-600">{base.filter((s) => s.status === "completada").length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Valor total gestionado</div><div className="text-xl font-semibold text-slate-800">{fmt(totalGeneral)}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">IVA total</div><div className="text-xl font-semibold text-slate-800">{fmt(ivaGeneral)}</div></div>
      </div>
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Monto comprometido por área</div>
          {porAreaVisible.length ? (
            <ResponsiveContainer width="100%" height={Math.max(240, porAreaVisible.length * 34 + 50)}><BarChart data={porAreaVisible} layout="vertical" margin={{ left: 10, right: 20 }}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" /><XAxis type="number" tick={{ fontSize: 10 }} tickFormatter={(v) => `${(v / 1e6).toFixed(0)}M`} /><YAxis dataKey="nombre" type="category" tick={{ fontSize: 11 }} width={150} interval={0} /><Tooltip formatter={(v, _n, p) => [`${fmt(v)} · ${p?.payload?.n || 0} solicitud(es)`, "Comprometido"]} /><Bar dataKey="monto" fill="#4f46e5" radius={[0, 4, 4, 0]} /></BarChart></ResponsiveContainer>
          ) : <div className="text-xs text-slate-400 text-center py-10">Todavía no hay montos comprometidos.</div>}
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Solicitudes por tipo</div>
          <ResponsiveContainer width="100%" height={240}><PieChart><Pie data={porTipo} dataKey="value" nameKey="nombre" cx="50%" cy="50%" outerRadius={80} label>{porTipo.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}</Pie><Tooltip /><Legend /></PieChart></ResponsiveContainer>
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Solicitudes por estado del flujo</div>
          <ResponsiveContainer width="100%" height={240}><BarChart data={porEstado} layout="vertical" margin={{ left: 40 }}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" /><XAxis type="number" tick={{ fontSize: 10 }} allowDecimals={false} /><YAxis dataKey="nombre" type="category" tick={{ fontSize: 10 }} width={140} /><Tooltip /><Bar dataKey="value" fill="#0ea5e9" radius={[0, 4, 4, 0]} /></BarChart></ResponsiveContainer>
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Comparativo de órdenes aprobadas por Dirección Financiera en $ COP</div>
          <ResponsiveContainer width="100%" height={240}><PieChart><Pie data={porEmpresaComparativo} dataKey="monto" nameKey="nombre" cx="50%" cy="50%" outerRadius={80} label={(e) => e.nombre}>{porEmpresaComparativo.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}</Pie><Tooltip formatter={(v) => fmt(v)} /></PieChart></ResponsiveContainer>
        </div>
      </div>
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-100">
          <div className="font-medium text-slate-700 text-sm">Minutos promedio en cada etapa</div>
          <div className="text-[11px] text-slate-400">Desde que se crea la solicitud. «Hasta enviar al proveedor» cuenta las solicitudes cuya orden ya se envió; «Hasta completar», solo las completadas.</div>
        </div>
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs"><tr><th className="text-left px-5 py-2">Indicador</th><th className="text-right px-5 py-2">Compras</th><th className="text-right px-5 py-2">Servicios</th></tr></thead>
          <tbody>
            <tr className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700 font-medium">Lead time hasta enviar al proveedor</td><td className="px-5 py-2 text-right">{fd(leadCompra.envio)} <span className="text-[10px] text-slate-400">({leadCompra.nEnvio})</span></td><td className="px-5 py-2 text-right">{fd(leadServicio.envio)} <span className="text-[10px] text-slate-400">({leadServicio.nEnvio})</span></td></tr>
            <tr className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700 font-medium">Lead time total, hasta completar</td><td className="px-5 py-2 text-right">{fd(leadCompra.total)} <span className="text-[10px] text-slate-400">({leadCompra.nTotal})</span></td><td className="px-5 py-2 text-right">{fd(leadServicio.total)} <span className="text-[10px] text-slate-400">({leadServicio.nTotal})</span></td></tr>
            <tr className="border-t border-slate-200 bg-slate-50"><td colSpan={3} className="px-5 py-1.5 text-[11px] text-slate-500 font-medium">Minutos promedio en cada etapa</td></tr>
            {ETAPAS_LEAD.map((k) => (
              <tr key={k} className="border-t border-slate-100"><td className="px-5 py-1.5 text-slate-600">{PASOS.find((p) => p.key === k)?.label}</td><td className="px-5 py-1.5 text-right text-slate-600">{fd(leadCompra.etapas[k])} <span className="text-[10px] text-slate-400">({leadCompra.nEtapas[k]})</span></td><td className="px-5 py-1.5 text-right text-slate-600">{fd(leadServicio.etapas[k])} <span className="text-[10px] text-slate-400">({leadServicio.nEtapas[k]})</span></td></tr>
            ))}
          </tbody>
        </table>
        <div className="px-5 py-1.5 text-[10px] text-slate-400 border-t border-slate-100">Entre paréntesis, cuántas órdenes (solicitudes) entran en cada promedio. El filtro de empresa y fechas de arriba también aplica aquí.</div>
      </div>
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-100">
          <div className="font-medium text-slate-700 text-sm">Órdenes y valor por mes</div>
          <div className="text-[11px] text-slate-400">Solo solicitudes aprobadas, de «Orden generada» en adelante. El mes es el de creación de la solicitud. Una orden por solicitud y proveedor.</div>
        </div>
        <div className="overflow-x-auto">
        <table className="w-full text-sm"><thead className="bg-slate-50 text-slate-500 text-xs"><tr><th className="text-left px-5 py-2">Mes</th><th className="text-right px-3 py-2">Órdenes</th><th className="text-right px-3 py-2">Solicitudes</th><th className="text-right px-3 py-2">Promedio por orden</th><th className="text-right px-5 py-2">Valor</th></tr></thead>
          <tbody>{mesesProv.length ? mesesProv.map((m) => { const r = porMesResumen[m]; return (<tr key={m} className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700">{etiquetaMesProv(m)}</td><td className="px-3 py-2 text-right text-slate-600">{r.ordenes.size}</td><td className="px-3 py-2 text-right text-slate-600">{r.solicitudes.size}</td><td className="px-3 py-2 text-right text-slate-600 whitespace-nowrap">{fmt(r.monto / (r.ordenes.size || 1))}</td><td className="px-5 py-2 text-right text-slate-700 font-medium whitespace-nowrap">{fmt(r.monto)}</td></tr>); }) : <tr><td colSpan={5} className="px-5 py-4 text-slate-400 text-center text-xs">Aún no hay órdenes aprobadas</td></tr>}
            {mesesProv.length > 0 && <tr className="border-t-2 border-slate-200 bg-slate-50 font-medium text-slate-700"><td className="px-5 py-2">Total</td><td className="px-3 py-2 text-right">{mesesProv.reduce((a, m) => a + porMesResumen[m].ordenes.size, 0)}</td><td className="px-3 py-2 text-right">{mesesProv.reduce((a, m) => a + porMesResumen[m].solicitudes.size, 0)}</td><td className="px-3 py-2"></td><td className="px-5 py-2 text-right whitespace-nowrap">{fmt(mesesProv.reduce((a, m) => a + porMesResumen[m].monto, 0))}</td></tr>}
          </tbody>
        </table>
        </div>
      </div>
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-100">
          <div className="font-medium text-slate-700 text-sm">Monto adjudicado por proveedor</div>
          <div className="text-[11px] text-slate-400">Solo solicitudes aprobadas, de «Orden generada» en adelante. Una orden por solicitud y proveedor. Los meses corresponden a la fecha de creación de la solicitud.</div>
        </div>
        <div className="overflow-x-auto">
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs">
            <tr><th rowSpan={2} className="text-left px-5 py-2 align-bottom">Proveedor</th>{mesesProv.map((m, i) => <th key={m} colSpan={3} className={`text-center px-3 py-1.5 whitespace-nowrap ${tonoMes(i)}`}>{etiquetaMesProv(m)}</th>)}<th colSpan={3} className="text-center px-3 py-1.5 border-l-2 border-slate-300 whitespace-nowrap">Total</th></tr>
            <tr>{[...mesesProv, "total"].map((m, i) => { const t = m === "total"; const c = t ? "" : tonoMes(i); return (<React.Fragment key={m}><th className={`text-right px-3 py-1 font-normal ${c} ${t ? "border-l-2 border-slate-300" : ""}`}>Cant</th><th className={`text-right px-3 py-1 font-normal ${c}`}>$ Total</th><th className={`text-right px-3 py-1 font-normal ${c}`}>Promedio $</th></React.Fragment>); })}</tr>
          </thead>
          <tbody>{porProveedor.length ? porProveedor.map((p) => (<tr key={p.nombre} className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700">{p.nombre}</td>
            {mesesProv.map((m, i) => { const v = p.porMes[m]; const c = tonoMes(i); return (<React.Fragment key={m}><td className={`px-3 py-2 text-right text-slate-600 ${c}`}>{v ? v.n : <span className="text-slate-300">—</span>}</td><td className={`px-3 py-2 text-right text-slate-600 whitespace-nowrap ${c}`}>{v ? fmt(v.monto) : <span className="text-slate-300">—</span>}</td><td className={`px-3 py-2 text-right text-slate-600 whitespace-nowrap ${c}`}>{v ? fmt(v.monto / (v.n || 1)) : <span className="text-slate-300">—</span>}</td></React.Fragment>); })}
            <td className="px-3 py-2 text-right text-slate-700 font-medium border-l-2 border-slate-300">{p.nOrdenes}</td><td className="px-3 py-2 text-right text-slate-700 font-medium whitespace-nowrap">{fmt(p.monto)}</td><td className="px-3 py-2 text-right text-slate-700 font-medium whitespace-nowrap">{fmt(p.monto / (p.nOrdenes || 1))}</td></tr>)) : <tr><td colSpan={4 + mesesProv.length * 3} className="px-5 py-4 text-slate-400 text-center text-xs">Aún no hay cotizaciones seleccionadas</td></tr>}
            {porProveedor.length > 0 && (() => {
              const totM = (m) => { const n = porProveedor.reduce((a, p) => a + (p.porMes[m]?.n || 0), 0); const t = porProveedor.reduce((a, p) => a + (p.porMes[m]?.monto || 0), 0); return { n, t }; };
              const nAll = porProveedor.reduce((a, p) => a + p.nOrdenes, 0), tAll = porProveedor.reduce((a, p) => a + p.monto, 0);
              return (<tr className="border-t-2 border-slate-200 bg-slate-50 font-medium text-slate-700"><td className="px-5 py-2">Total</td>
                {mesesProv.map((m, i) => { const x = totM(m); const c = tonoMes(i); return (<React.Fragment key={m}><td className={`px-3 py-2 text-right ${c}`}>{x.n}</td><td className={`px-3 py-2 text-right whitespace-nowrap ${c}`}>{fmt(x.t)}</td><td className={`px-3 py-2 text-right whitespace-nowrap ${c}`}>{fmt(x.t / (x.n || 1))}</td></React.Fragment>); })}
                <td className="px-3 py-2 text-right border-l-2 border-slate-300">{nAll}</td><td className="px-3 py-2 text-right whitespace-nowrap">{fmt(tAll)}</td><td className="px-3 py-2 text-right whitespace-nowrap">{fmt(tAll / (nAll || 1))}</td></tr>);
            })()}
          </tbody>
        </table>
        </div>
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   HISTÓRICO DE COMPRAS (solo visible para el rol Compras)
--------------------------------------------------------- */
function HistoricoCompras({ nombreItem, historico, setHistorico }) {
  const [mostrarForm, setMostrarForm] = useState(false);
  const [form, setForm] = useState({ fecha: "", proveedor: "", precioUnitario: "", cantidad: "", unidad: "unidad" });
  const registros = historico.filter((h) => h.itemNombre.toLowerCase() === (nombreItem || "").toLowerCase());
  const agregar = () => {
    if (!form.fecha || !form.proveedor || !form.precioUnitario) return;
    setHistorico([...historico, { id: nextId(), itemNombre: nombreItem, ...form }]);
    setForm({ fecha: "", proveedor: "", precioUnitario: "", cantidad: "", unidad: "unidad" }); setMostrarForm(false);
  };
  if (!nombreItem) return null;
  return (
    <div className="bg-slate-50 rounded-lg p-2.5 border border-slate-200 mt-1.5">
      <div className="flex items-center justify-between mb-1">
        <div className="text-[11px] font-medium text-slate-500 flex items-center gap-1"><History size={12} /> Histórico de compras — {nombreItem}</div>
        {!mostrarForm && <button onClick={() => setMostrarForm(true)} className="text-[11px] text-indigo-600 font-medium flex items-center gap-1"><Plus size={11} /> Agregar registro</button>}
      </div>
      {registros.length > 0 ? (
        <table className="w-full text-[11px]">
          <thead className="text-slate-400"><tr><th className="text-left py-0.5">Fecha</th><th className="text-left py-0.5">Proveedor</th><th className="text-right py-0.5">Precio unit.</th><th className="text-right py-0.5">Cant.</th></tr></thead>
          <tbody>{registros.map((h) => (<tr key={h.id} className="border-t border-slate-200"><td className="py-1">{h.fecha}</td><td className="py-1">{h.proveedor}</td><td className="py-1 text-right">{fmt(h.precioUnitario)}</td><td className="py-1 text-right">{h.cantidad} {h.unidad}</td></tr>))}</tbody>
        </table>
      ) : !mostrarForm && <div className="text-[11px] text-slate-400">Sin histórico registrado en el sistema para este ítem.</div>}
      {mostrarForm && (
        <div className="grid grid-cols-5 gap-1 mt-1.5">
          <input type="date" value={form.fecha} onChange={(e) => setForm({ ...form, fecha: e.target.value })} className="border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />
          <input placeholder="Proveedor" value={form.proveedor} onChange={(e) => setForm({ ...form, proveedor: e.target.value })} className="border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />
          <input type="number" placeholder="Precio unit." value={form.precioUnitario} onChange={(e) => setForm({ ...form, precioUnitario: e.target.value })} className="border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />
          <input type="number" step="any" placeholder="Cant." value={form.cantidad} onChange={(e) => setForm({ ...form, cantidad: e.target.value })} className="border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />
          <div className="flex gap-1"><button onClick={agregar} className="bg-indigo-600 text-white text-[11px] px-2 rounded-md flex-1">Guardar</button><button onClick={() => setMostrarForm(false)} className="text-slate-400 text-[11px]">×</button></div>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   NUEVA SOLICITUD
--------------------------------------------------------- */
// campo de búsqueda con autocompletado para elegir un ítem del catálogo (o dejarlo libre si no coincide con nada)
function AutocompletarItem({ itemsCatalogo, valorTexto, catalogoId, onElegir, onEscribir }) {
  const [abierto, setAbierto] = useState(false);
  const [indiceActivo, setIndiceActivo] = useState(0);
  const contenedorRef = useRef(null);
  const listaRef = useRef(null);

  useEffect(() => {
    const cerrarSiClicFuera = (e) => { if (contenedorRef.current && !contenedorRef.current.contains(e.target)) setAbierto(false); };
    document.addEventListener("mousedown", cerrarSiClicFuera);
    return () => document.removeEventListener("mousedown", cerrarSiClicFuera);
  }, []);

  const coincidencias = valorTexto.trim()
    ? itemsCatalogo.filter((c) => c.nombre.toLowerCase().includes(valorTexto.trim().toLowerCase())).slice(0, 30)
    : itemsCatalogo.slice(0, 30);

  useEffect(() => { setIndiceActivo(0); }, [valorTexto, abierto]);
  useEffect(() => {
    if (abierto && listaRef.current) {
      const activo = listaRef.current.children[indiceActivo];
      if (activo) activo.scrollIntoView({ block: "nearest" });
    }
  }, [indiceActivo, abierto]);

  const manejarTeclas = (e) => {
    if (!abierto || !coincidencias.length) return;
    if (e.key === "ArrowDown") { e.preventDefault(); setIndiceActivo((i) => Math.min(i + 1, coincidencias.length - 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setIndiceActivo((i) => Math.max(i - 1, 0)); }
    else if (e.key === "Enter") { e.preventDefault(); const elegido = coincidencias[indiceActivo]; if (elegido) { onElegir(elegido); setAbierto(false); } }
    else if (e.key === "Escape") setAbierto(false);
  };

  return (
    <div className="relative" ref={contenedorRef}>
      <input
        value={valorTexto}
        onChange={(e) => { onEscribir(e.target.value); setAbierto(true); }}
        onFocus={() => setAbierto(true)}
        onKeyDown={manejarTeclas}
        placeholder="Descripción del ítem — escribe para buscar en el catálogo"
        className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-sm"
      />
      {abierto && coincidencias.length > 0 && (
        <div ref={listaRef} className="absolute z-20 mt-1 w-full max-h-56 overflow-y-auto bg-white border border-slate-200 rounded-md shadow-lg">
          {coincidencias.map((c, idx) => (
            <button
              key={c.id}
              type="button"
              onMouseEnter={() => setIndiceActivo(idx)}
              onClick={() => { onElegir(c); setAbierto(false); }}
              className={`w-full text-left px-3 py-1.5 text-xs ${idx === indiceActivo ? "bg-indigo-50 text-indigo-700" : catalogoId === c.id ? "bg-indigo-50 text-indigo-700 font-medium" : "text-slate-700"}`}
            >
              {c.nombre} <span className="text-slate-400">({c.unidadDefault})</span>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

// campo de búsqueda con autocompletado para elegir un proveedor del catálogo (o dejarlo libre si no coincide con nada)
// input numérico que muestra separador de miles mientras se escribe (ej. 150.000),
// pero por dentro sigue guardando solo el número plano para los cálculos.
// campo de fecha que no permite elegir (ni escribir) una fecha anterior a hoy
function InputFecha({ value, onChange, disabled, className }) {
  const manejarCambio = (e) => {
    const val = e.target.value;
    if (val && val < hoy()) { alert("No se puede seleccionar una fecha anterior a hoy."); return; }
    onChange(val);
  };
  return <input type="date" min={hoy()} disabled={disabled} value={value} onChange={manejarCambio} className={className} />;
}

// Campo de valores con separador de miles y DECIMALES: se escribe 253458,20 (la coma separa los decimales, máx. 2) y se ve 253.458,20.
// Hacia afuera entrega el valor como texto con punto decimal ("253458.20"), o vacío.
function InputMiles({ value, onChange, className, placeholder, disabled }) {
  const aTexto = (v) => {
    if (v === undefined || v === null || v === "") return "";
    const n = Number(v);
    if (!Number.isFinite(n)) return "";
    const [ent, dec] = (Math.round(n * 100) / 100).toFixed(2).split(".");
    const miles = Number(ent).toLocaleString("es-CO");
    return dec !== "00" ? `${miles},${dec}` : miles; // máx. 2 decimales (737.990,47), sin ceros de relleno mientras se edita
  };
  const aValor = (t) => {
    const limpio = t.replace(/[^\d,]/g, "");
    const [ent = "", ...resto] = limpio.split(",");
    const dec = resto.join("").slice(0, 2);
    const entLimpio = ent.replace(/^0+(?=\d)/, "");
    if (!entLimpio && !dec && !limpio.includes(",")) return { valor: "", texto: "" };
    const miles = Number(entLimpio || 0).toLocaleString("es-CO");
    const texto = limpio.includes(",") ? `${miles},${dec}` : miles;
    return { valor: dec ? `${entLimpio || "0"}.${dec}` : (entLimpio || "0"), texto };
  };
  const [texto, setTexto] = useState(aTexto(value));
  // solo se reescribe el texto si el valor de afuera cambió de verdad (así no se pierde un "0" o una coma mientras se escribe)
  useEffect(() => {
    const actual = aValor(texto).valor;
    const igual = (actual === "" && (value === "" || value === undefined || value === null)) || (actual !== "" && value !== "" && value !== undefined && value !== null && Number(actual) === Number(value));
    if (!igual) setTexto(aTexto(value));
  }, [value]); // eslint-disable-line

  const manejarCambio = (e) => {
    const r = aValor(e.target.value);
    setTexto(r.texto);
    onChange(r.valor);
  };

  return <input type="text" inputMode="decimal" value={texto} onChange={manejarCambio} placeholder={placeholder} className={className} disabled={disabled} />;
}

// Lista desplegable con búsqueda: se escribe y la lista se va filtrando (sin importar tildes ni mayúsculas;
// cada palabra escrita debe aparecer en la opción, en cualquier orden). Pensada para catálogos largos,
// como el plan de cuentas (Grupo – Código – Cuenta – Centro de costo).
const normalizarBusqueda = (t) => (t || "").toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");
function SelectorBuscable({ opciones, value, onChange, placeholder, maxVisibles = 80, disabled, onCrear, etiquetaCrear = "Agregar" }) {
  const [abierto, setAbierto] = useState(false);
  const [texto, setTexto] = useState("");
  const [activo, setActivo] = useState(0);
  const contRef = useRef(null);
  const listaRef = useRef(null);
  const seleccionada = opciones.find((o) => o.value === value);

  const filtradas = useMemo(() => {
    const palabras = normalizarBusqueda(texto).split(/\s+/).filter(Boolean);
    if (!palabras.length) return opciones;
    return opciones.filter((o) => { const n = normalizarBusqueda(o.label); return palabras.every((p) => n.includes(p)); });
  }, [opciones, texto]);
  const visibles = filtradas.slice(0, maxVisibles);

  useEffect(() => {
    const cerrarSiFuera = (e) => { if (contRef.current && !contRef.current.contains(e.target)) { setAbierto(false); setTexto(""); } };
    document.addEventListener("mousedown", cerrarSiFuera);
    return () => document.removeEventListener("mousedown", cerrarSiFuera);
  }, []);
  useEffect(() => { setActivo(0); }, [texto]);
  useEffect(() => { if (abierto) listaRef.current?.children[activo]?.scrollIntoView?.({ block: "nearest" }); }, [activo, abierto]);

  const elegir = (o) => { onChange(o ? o.value : ""); setAbierto(false); setTexto(""); };
  // si lo que se escribió no existe, se ofrece agregarlo ahí mismo (onCrear lo guarda y lo deja seleccionado)
  const textoNuevo = texto.trim();
  const puedeCrear = !!onCrear && textoNuevo.length > 1 && !opciones.some((o) => normalizarBusqueda(o.label) === normalizarBusqueda(textoNuevo));
  const [creando, setCreando] = useState(false);
  const crear = async () => { setCreando(true); await onCrear(textoNuevo); setCreando(false); setAbierto(false); setTexto(""); };
  const teclado = (e) => {
    if (e.key === "ArrowDown") { e.preventDefault(); setAbierto(true); setActivo((i) => Math.min(visibles.length - 1, i + 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setActivo((i) => Math.max(0, i - 1)); }
    else if (e.key === "Enter") { if (abierto && visibles[activo]) { e.preventDefault(); elegir(visibles[activo]); } }
    else if (e.key === "Escape") { setAbierto(false); setTexto(""); }
  };

  return (
    <div ref={contRef} className="relative mt-1">
      <input
        type="text"
        disabled={disabled}
        value={abierto ? texto : (seleccionada?.label || "")}
        onChange={(e) => { setTexto(e.target.value); setAbierto(true); }}
        onFocus={() => { setAbierto(true); setTexto(""); }}
        onClick={() => setAbierto(true)}
        onKeyDown={teclado}
        placeholder={seleccionada ? seleccionada.label : placeholder}
        autoComplete="off"
        className="w-full border border-slate-200 rounded-lg px-3 py-2 pr-8 text-sm placeholder:text-slate-400"
      />
      {value && !disabled && (
        <button type="button" title="Quitar selección" onMouseDown={(e) => { e.preventDefault(); elegir(null); }} className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600"><XCircle size={15} /></button>
      )}
      {abierto && (
        <div className="absolute z-30 left-0 right-0 mt-1 bg-white border border-slate-200 rounded-lg shadow-lg">
          <div ref={listaRef} className="max-h-64 overflow-y-auto">
            {visibles.length === 0 ? (
              <div className="px-3 py-3 text-xs text-slate-400">Sin resultados para "{texto}". Prueba con menos palabras.</div>
            ) : visibles.map((o, i) => (
              <div key={o.value} onMouseDown={(e) => { e.preventDefault(); elegir(o); }} onMouseEnter={() => setActivo(i)} className={`px-3 py-2 text-sm cursor-pointer ${i === activo ? "bg-indigo-50 text-indigo-700" : "text-slate-700"} ${o.value === value ? "font-medium" : ""}`}>{o.label}</div>
            ))}
          </div>
          {puedeCrear && (
            <div onMouseDown={(e) => { e.preventDefault(); if (!creando) crear(); }} className="px-3 py-2 text-sm cursor-pointer border-t border-slate-100 text-indigo-700 bg-indigo-50/60 hover:bg-indigo-100 rounded-b-lg font-medium">
              {creando ? "Guardando…" : <>➕ {etiquetaCrear} «{textoNuevo}»</>}
            </div>
          )}
          {filtradas.length > visibles.length && <div className="px-3 py-1.5 text-[11px] text-slate-400 border-t border-slate-100 bg-slate-50 rounded-b-lg">Mostrando {visibles.length} de {filtradas.length} — sigue escribiendo para filtrar.</div>}
        </div>
      )}
    </div>
  );
}

function AutocompletarProveedor({ proveedores, valorTexto, proveedorId, onElegir, onEscribir, className }) {
  const [abierto, setAbierto] = useState(false);
  const [indiceActivo, setIndiceActivo] = useState(0);
  const contenedorRef = useRef(null);
  const listaRef = useRef(null);

  useEffect(() => {
    const cerrarSiClicFuera = (e) => { if (contenedorRef.current && !contenedorRef.current.contains(e.target)) setAbierto(false); };
    document.addEventListener("mousedown", cerrarSiClicFuera);
    return () => document.removeEventListener("mousedown", cerrarSiClicFuera);
  }, []);

  const coincidencias = valorTexto.trim()
    ? proveedores.filter((p) => { const sinTilde = (t) => String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase(); const q = sinTilde(valorTexto.trim()); return [p.nombre, p.suministra, p.categoria, p.nit].some((v) => sinTilde(v).includes(q)); }).slice(0, 20)
    : proveedores.slice(0, 20);

  useEffect(() => { setIndiceActivo(0); }, [valorTexto, abierto]);
  useEffect(() => {
    if (abierto && listaRef.current) {
      const activo = listaRef.current.children[indiceActivo];
      if (activo) activo.scrollIntoView({ block: "nearest" });
    }
  }, [indiceActivo, abierto]);

  const manejarTeclas = (e) => {
    if (!abierto || !coincidencias.length) return;
    if (e.key === "ArrowDown") { e.preventDefault(); setIndiceActivo((i) => Math.min(i + 1, coincidencias.length - 1)); }
    else if (e.key === "ArrowUp") { e.preventDefault(); setIndiceActivo((i) => Math.max(i - 1, 0)); }
    else if (e.key === "Enter") { e.preventDefault(); const elegido = coincidencias[indiceActivo]; if (elegido) { onElegir(elegido); setAbierto(false); } }
    else if (e.key === "Escape") setAbierto(false);
  };

  return (
    <div className={`relative ${className || ""}`} ref={contenedorRef}>
      <input
        value={valorTexto}
        onChange={(e) => { onEscribir(e.target.value); setAbierto(true); }}
        onFocus={() => setAbierto(true)}
        onKeyDown={manejarTeclas}
        placeholder="Proveedor — busca por nombre, servicio/producto o categoría, o crea uno nuevo"
        className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs"
      />
      {abierto && coincidencias.length > 0 && (
        <div ref={listaRef} className="absolute z-20 mt-1 w-full max-h-48 overflow-y-auto bg-white border border-slate-200 rounded-md shadow-lg">
          {coincidencias.map((p, idx) => (
            <button
              key={p.id}
              type="button"
              onMouseEnter={() => setIndiceActivo(idx)}
              onClick={() => { onElegir(p); setAbierto(false); }}
              className={`w-full text-left px-3 py-1.5 text-xs ${idx === indiceActivo ? "bg-indigo-50 text-indigo-700" : proveedorId === p.id ? "bg-indigo-50 text-indigo-700 font-medium" : "text-slate-700"}`}
            >
              <div>{p.nombre}{p.datosPendientes === "si" && <span className="ml-1.5 text-[10px] text-amber-600">(por confirmar por Compras)</span>}</div>
              {(p.categoria || p.suministra) && <div className="text-[10px] text-slate-400 truncate">{[p.categoria, p.suministra].filter(Boolean).join(" · ")}</div>}
            </button>
          ))}
        </div>
      )}
      {abierto && valorTexto.trim() && !coincidencias.some((p) => p.nombre.toLowerCase() === valorTexto.trim().toLowerCase()) && (
        <div className="absolute z-20 mt-1 w-full bg-white border border-slate-200 rounded-md shadow-lg px-3 py-1.5 text-[11px] text-emerald-600">
          + Se creará "{valorTexto.trim()}" como proveedor nuevo al guardar
        </div>
      )}
    </div>
  );
}


// una sola cotización (mismo proveedor, mismo archivo) que cubre varios ítems a la vez —
// cada ítem seleccionado puede tener su propio precio dentro del mismo documento.
// Útil cuando un proveedor cotiza varios ítems juntos en un solo PDF.
function CotizacionGeneralForm({ items, proveedores, guardarProveedor, onAplicar, onCerrar, servicio, preguntarIva }) {
  const [seleccionados, setSeleccionados] = useState(items.map((i) => i.id)); // por defecto: todos (modo "cotización general")
  const [proveedorId, setProveedorId] = useState("");
  const [proveedorNombre, setProveedorNombre] = useState("");
  const [proveedorEmailNuevo, setProveedorEmailNuevo] = useState("");
  const [proveedorNitNuevo, setProveedorNitNuevo] = useState("");
  const [archivoNombre, setArchivoNombre] = useState(null);
  const [moneda, setMoneda] = useState("COP");
  const [tasaCambio, setTasaCambio] = useState(1);
  // por defecto cada ítem trae su cantidad y el valor unitario que estimó el solicitante (se corrige según el documento)
  // solo se guardan los valores que el usuario escribe AQUÍ; los demás se leen en vivo del ítem (así, si el precio del ítem se escribe o cambia
  // después de abrir este formulario, se refleja de inmediato en vez de quedar vacío)
  const [preciosEd, setPrecios] = useState({});
  const precios = Object.fromEntries(items.map((i) => [i.id, preciosEd[i.id] !== undefined ? preciosEd[i.id] : (parseFloat(i.precioEstimado) > 0 ? String(i.precioEstimado) : "")]));
  const [aiuGen, setAiuGen] = useState({ administracionPct: "", utilidadPct: "", imprevistosPct: "" }); // OT/OS: un solo AIU para toda la cotización
  const [tieneIva, setTieneIva] = useState(true); // check «El proveedor tiene IVA» (solo se muestra en la etapa de Compras)
  const ordenSinIva = !!servicio && items.length > 0 && items.every((i) => i.aiu?.sinIva) && !tieneAiuValores(aiuGen);
  const [comentario, setComentario] = useState("");
  const [descuentos, setDescuentos] = useState({}); // descuento propio de cada ítem: { [idItem]: { tipo: "porcentaje" | "valor", valor } }; en $ es por unidad
  const [pagosGen, setPagosGen] = useState(null); // plan de pagos general de esta cotización (se reparte entre los ítems)
  const [guardando, setGuardando] = useState(false);

  const toggleItem = (id) => setSeleccionados((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  const todosSeleccionados = seleccionados.length === items.length;
  const alternarTodos = () => setSeleccionados(todosSeleccionados ? [] : items.map((i) => i.id));

  // una cotización con datos lleva SIEMPRE su documento (PDF o foto)
  // si algún ítem seleccionado queda con esta como única cotización, hay que explicar por qué (igual que en la cotización por ítem)
  // descuento por producto: cada ítem lleva el suyo (en %, o en $ por unidad) y puede no tener
  const subtotalSinDesc = (it) => (parseFloat(precios[it.id]) || 0) * (parseFloat(it.cantidad) || 0);
  const descuentoDeItem = (it) => {
    const d = descuentos[it.id];
    return { descuentoTipo: d?.tipo || "porcentaje", descuentoValor: parseFloat(d?.valor) ? String(d.valor) : "" };
  };
  const cambiarDescuento = (id, cambios) => setDescuentos((prev) => ({ ...prev, [id]: { tipo: "porcentaje", valor: "", ...prev[id], ...cambios } }));
  // no puede ser negativo ni dejar el producto en $0 o menos (misma regla de la cotización por ítem)
  const descuentoInvalidoEn = (it) => {
    const { descuentoTipo, descuentoValor } = descuentoDeItem(it);
    const desc = parseFloat(descuentoValor) || 0;
    const precio = parseFloat(precios[it.id]) || 0;
    return desc < 0 || (descuentoTipo === "valor" ? precio > 0 && desc >= precio : desc >= 100);
  };
  const conDescuentoInvalido = items.filter((it) => seleccionados.includes(it.id) && descuentoInvalidoEn(it));
  const descuentoInvalido = conDescuentoInvalido.length > 0;
  const descuentoTotal = items.filter((it) => seleccionados.includes(it.id)).reduce((a, it) => a + subtotalSinDesc(it) - (parseFloat(it.cantidad) || 0) * precioFinalEfectivo({ precioUnitario: precios[it.id], ...descuentoDeItem(it) }), 0);
  const serianUnica = seleccionados.some((id) => ((items.find((i) => i.id === id)?.cotizaciones) || []).length === 0);
  const faltaComentario = serianUnica && !comentario.trim();
  const listo = !faltaComentario && seleccionados.length > 0 && (proveedorId || proveedorNombre.trim()) && seleccionados.every((id) => parseFloat(precios[id]) > 0) && !!archivoNombre && !descuentoInvalido;

  // total de cada ítem con esta cotización (costo directo + IVA, o + AIU en OT/OS) y total de todos los seleccionados
  // en el formulario, un AIU vacío significa «esta cotización no toma AIU» (se guarda como 0 y el IVA va sobre todo el Costo Directo)
  const aiuGenCompleto = Object.fromEntries(Object.entries(aiuGen).map(([k, v]) => [k, v === "" ? "0" : v]));
  // cada ítem conserva el IVA que se le eligió en la solicitud (0, 5 o 19 %): antes la cotización general ponía 19 % a todos
  const ivaDeCotizacion = (it) => (servicio || !tieneIva ? 0 : parseFloat(it.ivaEstimado ?? 19) || 0);
  const totalDeItem = (it) => {
    const c = { precioUnitario: parseFloat(precios[it.id]) || 0, moneda, tasaCambio, ...descuentoDeItem(it), ivaPct: ivaDeCotizacion(it), proveedorSinIva: !tieneIva, unidadCotizada: it.unidad, factorConversion: 1 };
    const d = desgloseCotizacion(c, it.cantidad);
    if (!servicio) return d.total;
    return aiuYIvaServicio(d.subtotal, { aiu: aiuGenCompleto, proveedorSinIva: !tieneIva }, it.aiu?.sinIva ? { sinIva: true } : {}).total;
  };
  const itemsSel = items.filter((it) => seleccionados.includes(it.id));
  const totalGeneralCot = itemsSel.reduce((a, it) => a + totalDeItem(it), 0);

  const aplicar = async () => {
    if (!listo || guardando) return; // evita que un doble clic aplique la cotización dos veces
    setGuardando(true);
    let idFinal = proveedorId;
    if (!idFinal && proveedorNombre.trim() && guardarProveedor) {
      const existente = proveedores.find((p) => p.nombre.trim().toLowerCase() === proveedorNombre.trim().toLowerCase());
      if (existente) idFinal = existente.id;
      else {
        const creado = await guardarProveedor({ nombre: proveedorNombre.trim(), nit: proveedorNitNuevo.trim(), actividadEconomica: "", contacto: "", email: proveedorEmailNuevo.trim(), datosPendientes: (proveedorNitNuevo.trim() && proveedorEmailNuevo.trim()) ? "no" : "si" });
        if (creado?.id) idFinal = creado.id;
      }
    }
    const base = {
      proveedorId: idFinal || "",
      proveedorNombre: idFinal ? "" : proveedorNombre.trim(),
      precioFinal: "",
      moneda, tasaCambio,
      descuentoTipo: "porcentaje", descuentoValor: "",
      diasEntrega: "", condicionesScore: 5,
      ...(tieneIva ? {} : { proveedorSinIva: true }),
      archivoNombre,
      general: true,
      aiu: servicio ? { ...aiuGenCompleto } : { administracionPct: "", utilidadPct: "", imprevistosPct: "" },
      ...(comentario.trim() ? { justificacionUnico: comentario.trim() } : {}),
    };
    const preciosLimpios = {};
    seleccionados.forEach((id) => { preciosLimpios[id] = precios[id]; });
    // plan de pagos general: cada ítem recibe su parte proporcional (misma forma y fechas), cuadrada con su propio total
    let pagosPorItem = null;
    if (planTieneValores(pagosGen) && totalGeneralCot > 0) {
      pagosPorItem = {};
      itemsSel.forEach((it) => { pagosPorItem[it.id] = repartirPlanEnItem(pagosGen, totalDeItem(it), totalGeneralCot); });
    }
    setGuardando(false);
    const propiosPorItem = {}; // lo que cambia de un ítem a otro dentro de la misma cotización: descuento e IVA
    itemsSel.forEach((it) => { propiosPorItem[it.id] = { ...descuentoDeItem(it), ivaPct: ivaDeCotizacion(it) }; });
    onAplicar(preciosLimpios, base, pagosPorItem, propiosPorItem);
  };

  return (
    <div className="border border-indigo-200 bg-indigo-50/40 rounded-lg p-3 mb-3 space-y-3">
      <div className="flex items-center justify-between">
        <div className="text-sm font-medium text-slate-700">Cotización general — un mismo proveedor/archivo para varios ítems</div>
        <button onClick={onCerrar} className="text-slate-400 hover:text-slate-600 text-xs">✕ Cerrar</button>
      </div>

      <div>
        <label className="text-[11px] text-slate-500 block mb-1">Ítems que cubre esta cotización</label>
        <label className="flex items-center gap-1.5 text-xs mb-1"><input type="checkbox" checked={todosSeleccionados} onChange={alternarTodos} /> Todos (cotización general para toda la solicitud)</label>
        <div className="grid grid-cols-1 sm:grid-cols-2 gap-1">
          {items.map((it, idx) => (
            <label key={it.id} className="flex items-center gap-1.5 text-xs bg-white border border-slate-200 rounded-md px-2 py-1">
              <input type="checkbox" checked={seleccionados.includes(it.id)} onChange={() => toggleItem(it.id)} />
              {idx + 1}. {it.nombre || "(sin nombre)"}
            </label>
          ))}
        </div>
      </div>

      <div className="grid grid-cols-2 gap-2">
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">Proveedor</label>
          <AutocompletarProveedor
            proveedores={proveedores}
            valorTexto={proveedorId ? (proveedores.find((p) => p.id === proveedorId)?.nombre || "") : proveedorNombre}
            proveedorId={proveedorId}
            onElegir={(p) => { setProveedorId(p.id); setProveedorNombre(""); }}
            onEscribir={(texto) => { setProveedorNombre(texto); setProveedorId(""); }}
          />
        </div>
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">Moneda</label>
          <select value={moneda} onChange={(e) => setMoneda(e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs">{MONEDAS.map((m) => <option key={m} value={m}>{m}</option>)}</select>
        </div>
      </div>
      {!proveedorId && proveedorNombre.trim() && (
        <div className="flex gap-2 max-w-xs">
          <input type="text" placeholder="NIT / RUT (opcional)" value={proveedorNitNuevo} onChange={(e) => setProveedorNitNuevo(e.target.value)} className="w-1/2 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
          <input type="email" placeholder="Correo del proveedor (opcional)" value={proveedorEmailNuevo} onChange={(e) => setProveedorEmailNuevo(e.target.value)} className="w-1/2 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
        </div>
      )}
      {moneda !== "COP" && (
        <input type="number" placeholder={`Tasa ${moneda}→COP`} value={tasaCambio} onChange={(e) => setTasaCambio(e.target.value)} className="w-40 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
      )}

      {preguntarIva && <div><CheckIvaProveedor tieneIva={tieneIva} onChange={setTieneIva} bloqueado={ordenSinIva} /></div>}

      <AdjuntarArchivo nombre={archivoNombre} label="Adjuntar el documento de cotización (PDF/foto)" onSeleccionar={setArchivoNombre} carpeta="cotizaciones-generales" />

      {seleccionados.length > 0 && (
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">Cantidad, valor unitario, descuento y valor total por ítem (vienen del pedido; corrígelos según lo que dice el documento). El descuento es opcional y cada producto lleva el suyo; en $ es por unidad.</label>
          <div className="overflow-x-auto"><div className="space-y-1 min-w-[620px]">
            <div className="flex items-center gap-2 text-[10px] text-slate-400"><span className="flex-1">Ítem</span><span className="w-20 text-right">Cantidad</span><span className="w-32 text-right">Valor unitario</span><span className="w-40 text-right">Descuento</span><span className="w-32 text-right">Valor total{descuentoTotal > 0 ? " (con desc.)" : ""}</span></div>
            {items.filter((it) => seleccionados.includes(it.id)).map((it, idx) => (
              <div key={it.id} className="flex items-center gap-2">
                <span className="text-xs text-slate-600 flex-1 truncate">{items.findIndex((x) => x.id === it.id) + 1}. {it.nombre || "(sin nombre)"}</span>
                <span className="w-20 text-right text-xs text-slate-600 whitespace-nowrap">{it.cantidad} {it.unidad}</span>
                <InputMiles placeholder="Valor unitario" value={precios[it.id] || ""} onChange={(v) => setPrecios((prev) => ({ ...prev, [it.id]: v }))} className="w-32 border border-slate-200 rounded-md px-2 py-1 text-xs" />
                <div className="w-40 flex items-center gap-1">
                  <select aria-label={`Tipo de descuento de ${it.nombre || "este ítem"}`} value={descuentos[it.id]?.tipo || "porcentaje"} onChange={(e) => cambiarDescuento(it.id, { tipo: e.target.value, valor: "" })} className="border border-slate-200 rounded-md px-1 py-1 text-xs bg-white">
                    <option value="porcentaje">%</option>
                    <option value="valor">$</option>
                  </select>
                  {descuentos[it.id]?.tipo === "valor"
                    ? <InputMiles placeholder="Por unidad" value={descuentos[it.id]?.valor || ""} onChange={(v) => cambiarDescuento(it.id, { valor: v })} className={`flex-1 min-w-0 border rounded-md px-2 py-1 text-xs ${descuentoInvalidoEn(it) ? "border-rose-400" : "border-slate-200"}`} />
                    : <input type="number" min="0" max="99.99" step="any" placeholder="0" aria-label={`Descuento en % de ${it.nombre || "este ítem"}`} value={descuentos[it.id]?.valor || ""} onChange={(e) => cambiarDescuento(it.id, { valor: e.target.value })} className={`flex-1 min-w-0 border rounded-md px-2 py-1 text-xs ${descuentoInvalidoEn(it) ? "border-rose-400" : "border-slate-200"}`} />}
                </div>
                <span className="w-32 text-right text-xs font-medium text-slate-700 whitespace-nowrap">{parseFloat(precios[it.id]) > 0 ? fmt((parseFloat(it.cantidad) || 0) * precioFinalEfectivo({ precioUnitario: precios[it.id], ...descuentoDeItem(it) })) : "—"}</span>
              </div>
            ))}
          </div></div>
          {descuentoTotal > 0 && !descuentoInvalido && <div className="text-[11px] text-slate-500 text-right mt-1">Descuento total: <b>{fmt(descuentoTotal)}</b></div>}
          {descuentoInvalido && <div className="text-[11px] text-rose-600 mt-1">Revisa el descuento de {conDescuentoInvalido.map((it) => `«${it.nombre || "(sin nombre)"}»`).join(", ")}: no puede ser negativo ni igual o superior al valor del producto.</div>}
        </div>
      )}

      {servicio && (
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">AIU general — un solo porcentaje para todos los ítems de esta cotización</label>
          <div className="grid grid-cols-3 gap-2 max-w-md">
            {[["administracionPct", "Admón. %"], ["utilidadPct", "Utilidad %"], ["imprevistosPct", "Imprevistos %"]].map(([k, et]) => (
              <div key={k} className="flex flex-col gap-0.5">
                <span className="text-[10px] text-slate-400">{et}</span>
                <input type="number" min="0" max="100" step="0.1" value={aiuGen[k]} onChange={(e) => setAiuGen({ ...aiuGen, [k]: pctValido(e.target.value) })} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
              </div>
            ))}
          </div>
        </div>
      )}

      {totalGeneralCot > 0 && (
        <PlanPagoCotizacion servicio={servicio} sinPagoUnico={false} pagos={pagosGen} total={r2(totalGeneralCot)} onChange={setPagosGen} etiqueta={`+ Definir el plan de pagos general de esta cotización (todos los ítems: ${fmt(totalGeneralCot)})`} titulo="Plan de pagos general — se reparte entre los ítems" />
      )}

      <div>
        <label className="text-[11px] font-medium block text-slate-500">Comentario de la cotización {serianUnica ? "(obligatorio — es la única cotización: explica por qué solo se cotizó con este proveedor)" : "(opcional)"}</label>
        <textarea value={comentario} onChange={(e) => setComentario(e.target.value)} rows={2} placeholder="Ej. proveedor único en la zona, marca exclusiva, urgencia..." className="w-full mt-1 border border-slate-200 rounded-md px-2 py-1.5 text-xs resize-none bg-white" />
      </div>

      <button onClick={aplicar} disabled={!listo || guardando} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40">{guardando ? "Aplicando..." : `Aplicar a ${seleccionados.length} ítem(s)`}</button>
      {!listo && !guardando && (
        <div className="text-[11px] text-amber-600">
          Falta:{" "}
          {[
            !seleccionados.length && "seleccionar al menos un ítem",
            !(proveedorId || proveedorNombre.trim()) && "el proveedor",
            seleccionados.some((id) => !(parseFloat(precios[id]) > 0)) && "el precio de uno o más ítems seleccionados",
            !archivoNombre && "el archivo de la cotización (PDF o foto) — es obligatorio",
            faltaComentario && "el comentario (es la única cotización)",
            descuentoInvalido && "corregir el descuento marcado en rojo",
          ].filter(Boolean).join(", ")}.
        </div>
      )}
    </div>
  );
}

// ===================== Plantilla de correos =====================
const URL_APP = "https://gestionspzf-jhonatanth26s-projects.vercel.app/";
const escaparHtml = (t) => String(t ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
// Correo con el aspecto de la aplicación: logos de las empresas arriba, datos en tabla, botón que abre la app y pie automático.
function plantillaCorreo({ empresas = [], titulo, saludo, parrafos = [], datos = [], items = [], boton, pie }) {
  const logos = empresas.filter((e) => e.logoUrl).map((e) => `<img src="${escaparHtml(e.logoUrl)}" alt="${escaparHtml(e.nombre)}" height="40" style="height:40px;max-width:150px;width:auto;margin-right:16px;vertical-align:middle;border:0">`).join("");
  const celdaDato = ([k, v]) => `<td width="50%" valign="top" style="padding:5px 12px 5px 0"><div style="font-size:11px;color:#64748b">${escaparHtml(k)}</div><div style="font-size:13px;color:#1e293b;font-weight:bold">${escaparHtml(v)}</div></td>`;
  const todos = datos.filter(([, v]) => v);
  const cortos = todos.filter(([, v]) => String(v).length <= 38);
  const largos = todos.filter(([, v]) => String(v).length > 38);
  let filasDatos = "";
  for (let i = 0; i < cortos.length; i += 2) filasDatos += `<tr>${celdaDato(cortos[i])}${cortos[i + 1] ? celdaDato(cortos[i + 1]) : "<td></td>"}</tr>`;
  filasDatos += largos.map(([k, v]) => `<tr><td colspan="2" style="padding:5px 0"><div style="font-size:11px;color:#64748b">${escaparHtml(k)}</div><div style="font-size:13px;color:#1e293b;font-weight:bold">${escaparHtml(v)}</div></td></tr>`).join("");
  const mostrados = items.slice(0, 12);
  const celdaItem = (it) => `<td width="50%" valign="top" style="padding:5px 8px;border-top:1px solid #e2e8f0;font-size:12px;color:#1e293b">${escaparHtml(it.nombre)} <span style="color:#64748b">· ${escaparHtml(it.cantidad)} ${escaparHtml(it.unidad || "")}</span></td>`;
  let filasItems = "";
  for (let i = 0; i < mostrados.length; i += 2) filasItems += `<tr>${celdaItem(mostrados[i])}${mostrados[i + 1] ? celdaItem(mostrados[i + 1]) : '<td style="border-top:1px solid #e2e8f0"></td>'}</tr>`;
  const masItems = items.length > 12 ? `<tr><td colspan="2" style="padding:5px 8px;border-top:1px solid #e2e8f0;font-size:12px;color:#64748b">… y ${items.length - 12} ítem(s) más</td></tr>` : "";
  return `<!doctype html><html><body style="margin:0;padding:0;background:#f1f5f9">
<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="background:#f1f5f9;padding:24px 12px"><tr><td align="center">
<table role="presentation" width="680" cellpadding="0" cellspacing="0" style="width:100%;max-width:680px;background:#ffffff;border-radius:12px;overflow:hidden;font-family:Arial,Helvetica,sans-serif">
<tr><td style="padding:12px 24px;border-bottom:4px solid #c8102e">${logos || '<span style="font-size:16px;font-weight:bold;color:#1e293b">CompraSPD&amp;ZF</span>'}</td></tr>
<tr><td style="padding:16px 24px">
<div style="font-size:17px;font-weight:bold;color:#1e293b;margin-bottom:8px">${escaparHtml(titulo)}</div>
<p style="margin:0 0 8px;font-size:14px;color:#334155;line-height:1.4">${escaparHtml(saludo)}</p>
${parrafos.map((p) => `<p style="margin:0 0 8px;font-size:14px;color:#334155;line-height:1.4">${p}</p>`).join("")}
${filasDatos ? `<table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin:4px 0 10px;background:#f8fafc;border-radius:8px"><tr><td style="padding:6px 14px"><table role="presentation" width="100%" cellpadding="0" cellspacing="0">${filasDatos}</table></td></tr></table>` : ""}
${filasItems ? `<div style="font-size:11px;font-weight:bold;color:#64748b;margin:2px 0 4px">ÍTEMS SOLICITADOS</div><table role="presentation" width="100%" cellpadding="0" cellspacing="0" style="margin-bottom:12px;background:#f8fafc;border-radius:8px">${filasItems}${masItems}</table>` : ""}
${boton ? `<table role="presentation" cellpadding="0" cellspacing="0" style="margin:4px 0 8px"><tr><td style="background:#c8102e;border-radius:8px"><a href="${escaparHtml(boton.url)}" style="display:inline-block;padding:10px 20px;color:#ffffff;font-size:14px;font-weight:bold;text-decoration:none">${escaparHtml(boton.texto)}</a></td></tr></table><div style="font-size:11px;color:#64748b">Si el botón no abre, copia este enlace:<br><a href="${escaparHtml(boton.url)}" style="color:#475569">${escaparHtml(boton.url)}</a></div>` : ""}
</td></tr>
<tr><td style="padding:10px 24px;background:#f8fafc;font-size:11px;color:#94a3b8;line-height:1.5">${escaparHtml(pie || "Este correo es automático, generado por la aplicación de compras. Por favor no respondas a este mensaje.")}</td></tr>
</table></td></tr></table></body></html>`;
}

function NuevaSolicitud({ areas, departamentos, empresas, itemsCatalogo, guardarItemCatalogo, proveedores, guardarProveedor, conceptosGasto, guardarConceptoGasto, usuarios, currentUser, solicitudes, onCrear, onCancel, borrador }) {
  const [tipo, setTipo] = useState(borrador?.tipo || "compra");
  const [empresaId, setEmpresaId] = useState(borrador?.empresaId || empresas[0]?.id || "");
  const [areaId, setAreaId] = useState(borrador?.areaId || currentUser.areaId || areas[0].id);
  const [departamentoId, setDepartamentoId] = useState(borrador?.departamentoId || "");
  const [conceptoGastoId, setConceptoGastoId] = useState(borrador?.conceptoGastoId || "");
  const opcionesConcepto = useMemo(() => conceptosGasto
    .filter((c) => !c.empresaId || c.empresaId === empresaId)
    .sort((a, b) => ((a.grupo || a.codigo) ? 0 : 1) - ((b.grupo || b.codigo) ? 0 : 1) || (a.grupo || "").localeCompare(b.grupo || "") || (a.codigo || "").localeCompare(b.codigo || ""))
    .map((c) => ({ value: c.id, label: labelConcepto(c) })), [conceptosGasto, empresaId]);
  // concepto de gasto nuevo: se escribe en el mismo buscador y, si no existe, aparece la opción de agregarlo (queda guardado en el catálogo)
  const crearConceptoRapido = async (nombre) => {
    const res = await guardarConceptoGasto({ id: "nuevo", empresaId: empresaId || "", grupo: "", codigo: "", nombre, centroCosto: "" });
    if (res instanceof Error || res?.message) { alert(`No se pudo guardar el concepto: ${res.message}`); return; }
    if (res?.id) setConceptoGastoId(res.id);
  };
  const [fechaEstimada, setFechaEstimada] = useState("");
  const [objetivo, setObjetivo] = useState(borrador?.objetivo || "");
  const [justificacion, setJustificacion] = useState(borrador?.justificacion || "");
  const [items, setItems] = useState(borrador?.items ? () => borrador.items : [{ id: nextId(), itemCatalogoId: "", nombre: "", cantidad: 1, unidad: "unidad", precioEstimado: "", moneda: "COP", tasaCambio: 1, descuentoTipo: "porcentaje", descuentoValor: "", ivaEstimado: 19, aiu: { administracionPct: "", utilidadPct: "", imprevistosPct: "" }, cotizaciones: [] }]);
  const [aiu, setAiu] = useState(borrador?.aiu || { administracionPct: "", utilidadPct: "", imprevistosPct: "" });

  // BORRADOR TEMPORAL: para solicitudes largas que se arman en varias sesiones. Se guarda en la base de datos (tabla borradores_solicitud,
  // un borrador por usuario) y por eso se retoma desde cualquier equipo. Si la tabla aún no existe, queda en este navegador como respaldo.
  // Se borra solo al enviar la solicitud.
  const { mostrar: mostrarToastBorr } = useToast();
  const claveBorr = `cap_borrador_solicitud_${currentUser.id}`;
  const leerLocal = () => { try { return JSON.parse(localStorage.getItem(claveBorr) || "null"); } catch { return null; } };
  const [borrGuardado, setBorrGuardado] = useState(() => (borrador ? null : leerLocal()));
  const [guardandoBorr, setGuardandoBorr] = useState(false);
  useEffect(() => {
    if (borrador) return;
    let vivo = true;
    supabase.from("borradores_solicitud").select("datos, actualizado").eq("usuario_id", currentUser.id).maybeSingle().then(({ data, error }) => {
      if (!vivo || error || !data?.datos) return;
      const remoto = { ...data.datos, fecha: data.actualizado || data.datos.fecha };
      setBorrGuardado((previo) => (!previo || String(remoto.fecha) >= String(previo.fecha || "") ? remoto : previo));
    }, () => {});
    return () => { vivo = false; };
  }, []); // eslint-disable-line
  const guardarBorradorTemporal = async () => {
    if (guardandoBorr) return;
    const datos = { fecha: new Date().toISOString(), tipo, empresaId, areaId, departamentoId, conceptoGastoId, fechaEstimada, objetivo, justificacion, items, aiu };
    setGuardandoBorr(true);
    try {
      const { error } = await supabase.from("borradores_solicitud").upsert({ usuario_id: currentUser.id, datos, actualizado: datos.fecha });
      if (error) throw error;
      try { localStorage.removeItem(claveBorr); } catch {}
      setBorrGuardado(null);
      mostrarToastBorr("Borrador guardado. Puedes continuarlo desde cualquier equipo, en «Nueva solicitud».");
    } catch {
      // la tabla aún no existe o no hay conexión: se guarda solo en este navegador
      try { localStorage.setItem(claveBorr, JSON.stringify(datos)); setBorrGuardado(null); mostrarToastBorr("Borrador guardado solo en este equipo (falta activar el guardado en la nube).", "alerta"); }
      catch { mostrarToastBorr("No se pudo guardar el borrador.", "alerta"); }
    }
    setGuardandoBorr(false);
  };
  const continuarBorrador = () => {
    const b = borrGuardado; if (!b) return;
    setTipo(b.tipo || "compra"); setEmpresaId(b.empresaId || empresaId); setAreaId(b.areaId || areaId); setDepartamentoId(b.departamentoId || "");
    setConceptoGastoId(b.conceptoGastoId || ""); setFechaEstimada(b.fechaEstimada || ""); setObjetivo(b.objetivo || ""); setJustificacion(b.justificacion || "");
    if (b.aiu) setAiu(b.aiu);
    if (Array.isArray(b.items) && b.items.length) {
      idCounter = Math.max(idCounter, ...b.items.map((i) => parseInt(i.id, 10) || 0)) + 1; // que los ítems nuevos no repitan el id de los restaurados
      setItems(b.items);
    }
    setBorrGuardado(null);
  };
  const borrarBorradorGuardado = () => { try { localStorage.removeItem(claveBorr); } catch {} supabase.from("borradores_solicitud").delete().eq("usuario_id", currentUser.id).then(() => {}, () => {}); };
  const descartarBorrador = () => { borrarBorradorGuardado(); setBorrGuardado(null); };

  const resumenItemForm = (it) => {
    const d = desgloseItem(it, tipo === "servicio");
    return <span>{it.cantidad} {it.unidad}{parseFloat(it.precioEstimado) > 0 ? ` · ${fmt(tipo === "servicio" ? d.subtotal : d.total)}` : " · sin precio"}</span>;
  };
  const insigniaItemForm = (it) => (
    <>
      {!(it.nombre || "").trim() && <Badge tone="amber">Sin nombre</Badge>}
      {itemConPrecioInvalido(it) && <Badge tone="red">Revisar precio</Badge>}
      {cotizacionUnicaSinJustificar(it) && <Badge tone="amber">Falta comentario</Badge>}
      {(it.cotizaciones || []).length > 0 && <span className="flex items-center gap-0.5 text-slate-500" title="Cotizaciones adjuntas"><Paperclip size={11} />{it.cotizaciones.length}</span>}
      {planTieneValores(it.pagosSugeridos) && <span className="text-indigo-600" title="Tiene plan de pagos sugerido"><CalendarClock size={12} /></span>}
    </>
  );
  const abItems = useAbiertosItems(items, true);
  // barra de acciones: queda al final del formulario, pero si ese lugar está más abajo del borde visible de la pantalla se muestra
  // pegada abajo (así, con varios ítems, no hay que bajar hasta el final para enviar). Se mide con JS porque el "sticky" de CSS no
  // funciona dentro del contenedor principal de la app (tiene overflow-auto).
  const refBarra = useRef(null);
  const [barra, setBarra] = useState({ flotante: false, left: 0, width: 0 });
  useEffect(() => {
    const medir = () => {
      const el = refBarra.current;
      if (!el) return;
      const r = el.getBoundingClientRect();
      const flotante = r.bottom > window.innerHeight + 1;
      setBarra((b) => (b.flotante === flotante && Math.abs(b.left - r.left) < 0.01 && Math.abs(b.width - r.width) < 0.01 ? b : { flotante, left: r.left, width: r.width }));
    };
    medir();
    window.addEventListener("scroll", medir, true);
    window.addEventListener("resize", medir);
    const observador = typeof ResizeObserver !== "undefined" ? new ResizeObserver(medir) : null;
    if (observador) { observador.observe(document.body); if (refBarra.current) observador.observe(refBarra.current); }
    return () => { window.removeEventListener("scroll", medir, true); window.removeEventListener("resize", medir); observador?.disconnect(); };
  }, []); // en el formulario todo arranca abierto; al agregar un ítem, los anteriores se contraen
  // «esta orden no lleva IVA ni AIU» (persona natural, alquiler…): se marca en la solicitud y en cada ítem, y todos los totales lo respetan
  const alternarSinIva = (v) => { setAiu((a) => ({ ...a, sinIva: v })); setItems((prev) => prev.map((i) => ({ ...i, aiu: { ...(i.aiu || {}), sinIva: v } }))); };
  const addItem = () => { abItems.todos(false); setItems([...items, { id: nextId(), itemCatalogoId: "", nombre: "", cantidad: 1, unidad: "unidad", precioEstimado: "", moneda: "COP", tasaCambio: 1, descuentoTipo: "porcentaje", descuentoValor: "", ivaEstimado: 19, aiu: { administracionPct: "", utilidadPct: "", imprevistosPct: "", ...(aiu.sinIva ? { sinIva: true } : {}) }, cotizaciones: [] }]); };
  const removeItem = (id) => setItems(items.filter((i) => i.id !== id));
  const updateItem = (id, field, val) => setItems((prev) => prev.map((i) => (i.id === id ? { ...i, [field]: val } : i)));
  // el IVA elegido en el ítem pasa también a sus cotizaciones ya adjuntas: el total sale de la cotización y, si no, seguiría con el IVA anterior
  const cambiarIvaItemForm = (id, val) => setItems((prev) => prev.map((i) => (i.id === id ? { ...i, ivaEstimado: val, cotizaciones: (i.cotizaciones || []).map((c) => (c.proveedorSinIva ? c : { ...c, ivaPct: parseFloat(val) || 0 })) } : i)));
  const [cargandoTasaItem, setCargandoTasaItem] = useState(null);
  const actualizarTasaItem = async (id, moneda) => {
    if (!moneda || moneda === "COP") return;
    setCargandoTasaItem(id);
    const tasa = await obtenerTasaCambioCOP(moneda);
    setCargandoTasaItem(null);
    if (tasa) updateItem(id, "tasaCambio", tasa.toFixed(2));
    else alert("No se pudo obtener la tasa de cambio automática. Ingrésala manualmente.");
  };
  const cambiarMonedaItem = (id, moneda) => { updateItem(id, "moneda", moneda); if (moneda !== "COP") actualizarTasaItem(id, moneda); };
  const cotIncompletas = useRef({}); // ítem → filas de cotización a medias (no se guardarían)
  const setCotizacionesItem = (itemId, cots) => setItems(items.map((i) => (i.id === itemId ? { ...i, cotizaciones: cots } : i)));

  const [mostrarCotGeneral, setMostrarCotGeneral] = useState(false);
  const totalGeneral = tipo === "servicio" ? desgloseSolicitud({ tipo, items, aiu }) : items.reduce((acc, it) => { const d = desgloseItem(it); return { subtotal: acc.subtotal + d.subtotal, iva: acc.iva + d.iva, total: acc.total + d.total }; }, { subtotal: 0, iva: 0, total: 0 });
  // presupuesto disponible del área elegida — mismo cálculo que usa el Dashboard: solicitudes que
  // ya están comprometiendo presupuesto (no descartadas ni todavía sin aprobar el primer paso)
  const areaSel = areas.find((a) => a.id === areaId);
  const comprometidoArea = useMemo(() => {
    return solicitudes.filter((s) => s.areaId === areaId && !ESTADOS_SIN_COMPROMISO.includes(s.status)).reduce((acc, s) => acc + totalSolicitud(s), 0);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [solicitudes, areaId]);
  const disponibleArea = (areaSel?.presupuesto || 0) - comprometidoArea;
  const seSalDelPresupuesto = areaSel?.presupuesto > 0 && totalGeneral.total > disponibleArea;
  // aplica una misma cotización (proveedor + archivo) a varios ítems seleccionados de una sola vez,
  // cada uno con su propio precio dentro del mismo documento
  const aplicarCotizacionGeneral = (precios, cotizacionBase, pagosPorItem, propiosPorItem) => {
    setItems((prev) => prev.map((i) => {
      if (!(i.id in precios)) return i;
      const nuevas = agregarOReemplazarCot(i.cotizaciones, { ...cotizacionBase, ...(propiosPorItem?.[i.id] || {}), id: idCotizacion(), pagos: pagosPorItem?.[i.id] || null, precioUnitario: precios[i.id], unidadCotizada: i.unidad, factorConversion: 1 }, proveedores);
      return nuevas ? { ...i, cotizaciones: nuevas } : i;
    }));
    setMostrarCotGeneral(false);
  };

  const enviandoRef = useRef(false); // evita que un doble clic cree la solicitud (y mande los correos) varias veces
  const [enviandoSol, setEnviandoSol] = useState(false);
  const submit = async () => {
    if (enviandoRef.current) return;
    const sinNombre = items.findIndex((i) => !i.nombre.trim());
    if (sinNombre >= 0) { abItems.abrir(items[sinNombre].id); alert(`Falta el nombre del ítem ${sinNombre + 1}.`); return; }
    if (!items.length || !objetivo.trim() || !justificacion.trim()) return;
    if (!conceptoGastoId) { alert("Falta elegir el concepto de gasto."); return; }
    // las cotizaciones se guardan solas apenas tienen proveedor y precio; aquí se revisa que todas lleven su archivo
    const idxIncompleta = items.findIndex((i) => (cotIncompletas.current[i.id] || 0) > 0);
    if (idxIncompleta >= 0) { abItems.abrir(items[idxIncompleta].id); alert(`Ítem ${idxIncompleta + 1}: hay una cotización incompleta (le falta el proveedor o el precio, aunque tenga archivo). Así no se guardaría. Complétala o elimínala antes de enviar.`); return; }
    const idxSinArchivo = items.findIndex((i) => (i.cotizaciones || []).some((c) => !c.archivoNombre));
    if (idxSinArchivo >= 0) {
      const cSin = items[idxSinArchivo].cotizaciones.find((c) => !c.archivoNombre);
      const nombreProv = cSin.proveedorId ? (proveedores.find((p) => p.id === cSin.proveedorId)?.nombre || "el proveedor") : (cSin.proveedorNombre || "el proveedor");
      abItems.abrir(items[idxSinArchivo].id);
      alert(`Ítem ${idxSinArchivo + 1}: falta adjuntar el archivo de la cotización de «${nombreProv}». Para enviar la solicitud con una cotización hay que subir su documento (PDF o foto). Si no tienes cotización, quita esa fila: se pueden crear solicitudes sin cotizaciones.`);
      return;
    }
    const idxUnica = items.findIndex((i) => cotizacionUnicaSinJustificar(i));
    if (idxUnica >= 0) { abItems.abrir(items[idxUnica].id); alert(`Ítem ${idxUnica + 1}: adjuntaste una sola cotización, escribe el comentario de por qué solo se cotizó con un proveedor.`); return; }
    const idxPrecio = items.findIndex((i) => itemConPrecioInvalido(i));
    if (idxPrecio >= 0) { abItems.abrir(items[idxPrecio].id); alert(`Ítem ${idxPrecio + 1}: ${primerErrorPrecio(items[idxPrecio])}`); return; }
    // si el solicitante empezó a llenar el plan de pagos sugerido de un ítem, debe cuadrar exacto con el total
    // de ESE ítem — si lo dejó vacío no pasa nada, es opcional
    for (let k = 0; k < items.length; k++) {
      const ps = items[k].pagosSugeridos;
      if (exigeAnticipoPago(items[k]) || !planTieneValores(ps)) continue; // con pago anticipado el plan lo arma el sistema
      const totalIt = totalItemConAiu(items[k], tipo === "servicio");
      const restanteIt = totalIt - totalPagado(ps);
      if (Math.abs(restanteIt) > 0.5) {
        abItems.abrir(items[k].id);
        alert(`Ítem ${k + 1}: el plan de pagos sugerido ${restanteIt > 0 ? `no cubre el total (faltan ${fmt(restanteIt)})` : `supera el total en ${fmt(-restanteIt)}`} — el plan suma ${fmt(totalPagado(ps))} y el ítem vale ${fmt(totalPagado(ps) + restanteIt)}. ${restanteIt > 0 ? `Súmale ${fmt(restanteIt)} al pago final` : `Réstale ${fmt(-restanteIt)} a alguno de los pagos`} (o usa el botón del aviso del ítem), o déjalo vacío si no quieres sugerir uno.`);
        return;
      }
    }
    for (let k = 0; k < items.length; k++) {
      const ps = items[k].pagosSugeridos;
      if (exigeAnticipoPago(items[k]) || !planTieneValores(ps)) continue;
      if (planFaltaFechaPlan(ps)) { abItems.abrir(items[k].id); alert(`Ítem ${k + 1}: falta poner la fecha del plan de pagos sugerido.`); return; }
    }
    // los ítems escritos a mano (sin elegir del catálogo) también quedan guardados ahí, para no perder esa información
    items.forEach((it) => {
      if (!it.itemCatalogoId && it.nombre.trim()) {
        const yaExiste = itemsCatalogo.some((c) => c.nombre.trim().toLowerCase() === it.nombre.trim().toLowerCase());
        if (!yaExiste) guardarItemCatalogo({ nombre: it.nombre.trim(), unidadDefault: it.unidad, categoria: "" });
      }
    });
    const director = directorDelArea(areaId, usuarios);
    // consecutivo: sigue al número más alto que exista (antes era un número al azar y podía repetirse)
    const ultimoFolio = (solicitudes || []).reduce((mx, x) => Math.max(mx, parseInt(String(x.folio || "").replace(/\D/g, ""), 10) || 0), 1000);
    const folio = "SOL-" + (ultimoFolio + 1);
    // solo el director de área aprueba. Si quien crea la solicitud es el propio director de esa área, queda
    // auto-aprobada (no tiene sentido que se apruebe a sí mismo con un clic aparte) y pasa directo a Compras.
    const esDirectorDeSuArea = esDirectorDeArea(currentUser, areaId);
    const statusInicial = esDirectorDeSuArea ? "cotizando" : "aprobacion_director";
    enviandoRef.current = true; setEnviandoSol(true);
    let creada = null;
    try { creada = await onCrear({
      id: nextId(), folio,
      tipo, empresaId, areaId, departamentoId: departamentoId || null, centroCosto: conceptosGasto.find((c) => c.id === conceptoGastoId)?.centroCosto || "", conceptoGastoId, solicitanteId: currentUser.id,
      fechaCreacion: hoy(), fechaEstimada, objetivo, justificacion,
      copiaDe: borrador?.origenFolio ? { folio: borrador.origenFolio, id: borrador.origenId } : null,
      status: statusInicial,
      presupuestoAlEnviar: { presupuesto: areaSel?.presupuesto || 0, comprometido: comprometidoArea, disponible: disponibleArea, total: totalGeneral.total },
      aiu: tipo === "servicio" ? aiu : { administracionPct: "", utilidadPct: "", imprevistosPct: "" },
      revisionCompras: tipo === "compra" ? { estado: "pendiente", observacion: "", usuario: "", fecha: "" } : { estado: "no_aplica", observacion: "", usuario: "", fecha: "" },
      items: items.map((i) => ({ ...i, ivaEstimado: tipo === "servicio" ? 0 : i.ivaEstimado, ...(tipo === "servicio" && aiu.sinIva ? { aiu: { ...(i.aiu || {}), sinIva: true } } : {}), cotizacionSeleccionada: null, observacionSeleccion: "" })),
      firmas: {
        solicitante: { nombre: currentUser.nombre, cargo: currentUser.cargo || "", empresa: empresas.find((e) => e.id === empresaId)?.nombre || "", fecha: hoy(), fotoUrl: currentUser.firmaFotoUrl || null },
        jefe: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null }, // el paso del jefe ya no existe; la clave se conserva por compatibilidad con solicitudes anteriores
        director: esDirectorDeSuArea
          ? { aprobado: true, nombre: currentUser.nombre, cargo: currentUser.cargo || "", empresa: empresas.find((e) => e.id === empresaId)?.nombre || "", fecha: hoy(), observacion: "Creada y aprobada por el mismo director de área.", fotoUrl: currentUser.firmaFotoUrl || null }
          : { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
        financiera: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
        gerencia: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      },
      pagosSugeridos: planPagosVacio(), pagos: planPagosVacio(), pagosConfirmados: false,
      ocEnviada: { ordenesProveedor: [] },
    prioridad: null,
    evaluacionProveedor: evaluacionProveedorVacia(),
      recepcion: { archivos: [], comentario: "", recibidoSatisfaccion: false, usuario: "", fecha: "" },
      historialEstados: [{ status: "solicitud", fecha: ahoraISO() }, { status: statusInicial, fecha: ahoraISO() }],
      notificaciones: esDirectorDeSuArea
        ? [{ fecha: ahoraISO(), mensaje: `Solicitud creada y auto-aprobada por ${currentUser.nombre} (director de área) — lista para cotizar.` }]
        : [{ fecha: ahoraISO(), mensaje: director?.email ? `Correo enviado a ${director.nombre} (${director.email})` : "Solicitud creada. No hay un director de área con correo configurado para notificar." }],
    }); } finally { enviandoRef.current = false; setEnviandoSol(false); }
    // los correos salen SOLO si la solicitud quedó guardada de verdad (antes salían aunque fallara el guardado)
    if (!creada) return;
    borrarBorradorGuardado(); // ya se envió: el borrador guardado deja de servir
    const folioPantalla = folio;
    { const folio = creada.folio || folioPantalla;
    if (!esDirectorDeSuArea && director?.email) {
      enviarCorreo(
        director.email,
        `Nueva solicitud pendiente: ${folio}`,
        plantillaCorreo({
          empresas,
          titulo: `Nueva solicitud pendiente de tu aprobación: ${folio}`,
          saludo: `Hola ${director.nombre},`,
          parrafos: [`<b>${escaparHtml(currentUser.nombre)}</b> creó una ${tipo === "compra" ? "solicitud de compra" : "orden de servicio/trabajo"} que requiere tu aprobación como director de área.`],
          datos: [["Solicitud", folio], ["Empresa", empresas.find((e) => e.id === empresaId)?.nombre], ["Área", areas.find((a) => a.id === areaId)?.nombre], ["Fecha estimada", fechaEstimada], ["Valor estimado", totalGeneral?.total ? fmt(totalGeneral.total) : ""], ["Objetivo", objetivo], ["Justificación", justificacion]],
          items,
          boton: { texto: "Revisar y aprobar la solicitud", url: `${URL_APP}#/pendientes` },
        })
      );
    }
    if (!esDirectorDeSuArea && currentUser.email) {
      enviarCorreo(
        currentUser.email,
        `Recibimos tu solicitud ${folio}`,
        plantillaCorreo({
          empresas,
          titulo: `Recibimos tu solicitud ${folio}`,
          saludo: `Hola ${currentUser.nombre},`,
          parrafos: [director?.nombre ? `Tu ${tipo === "compra" ? "solicitud de compra" : "orden de servicio/trabajo"} quedó registrada y está pendiente de aprobación de <b>${escaparHtml(director.nombre)}</b>, director de tu área. Te avisaremos cuando avance.` : `Tu ${tipo === "compra" ? "solicitud de compra" : "orden de servicio/trabajo"} quedó registrada. Aún no hay un director de área con correo configurado para aprobarla; avisa a Compras.`],
          datos: [["Solicitud", folio], ["Empresa", empresas.find((e) => e.id === empresaId)?.nombre], ["Área", areas.find((a) => a.id === areaId)?.nombre], ["Fecha estimada", fechaEstimada], ["Valor estimado", totalGeneral?.total ? fmt(totalGeneral.total) : ""], ["Objetivo", objetivo]],
          items,
          boton: { texto: "Ver mi solicitud", url: `${URL_APP}#/solicitudes` },
        })
      );
    }
    }
  };

  return (
    <div className="flex gap-5 items-start w-full">
    <div className="bg-white rounded-xl border border-slate-200 p-6 flex-1 min-w-0">
      <h2 className="text-lg font-semibold text-slate-800 mb-5">{borrador ? `Nueva solicitud — copia de ${borrador.origen.split(",")[0]}` : "Nueva solicitud"}</h2>
      {borrGuardado && (
        <div className="mb-4 text-xs bg-indigo-50 border border-indigo-200 text-indigo-800 rounded-lg px-3 py-2 flex items-center justify-between gap-3 flex-wrap">
          <span>Tienes un <b>borrador guardado</b> del {fechaCortaRep(String(borrGuardado.fecha || "").slice(0, 10))} ({(borrGuardado.items || []).length} ítem(s)). ¿Quieres continuar con él?</span>
          <span className="flex gap-2"><button type="button" onClick={continuarBorrador} className="bg-indigo-600 text-white px-3 py-1 rounded-md font-medium">Continuar el borrador</button><button type="button" onClick={descartarBorrador} className="border border-indigo-200 text-indigo-700 px-3 py-1 rounded-md">Descartar</button></span>
        </div>
      )}
      {borrador && (
        <div className="mb-4 text-xs bg-amber-50 border border-amber-200 text-amber-800 rounded-lg px-3 py-2">
          Es una copia de <b>{borrador.origen}</b>. Revisa los ítems y las cantidades, y pon la <b>fecha estimada</b>.{borrador.mantenerPrecios ? " Los precios copiados los confirma Compras; puedes agregar un proveedor nuevo en cada ítem (máx. 3)." : " Los ítems vienen sin precio: ponlos de nuevo."}
        </div>
      )}
      {/* en pantallas anchas los campos se reparten en 12 columnas (4 filas en vez de 9); en pantallas medianas, 2 columnas; en celular, 1 */}
      <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-12 gap-4 mb-5">
        <div className="xl:col-span-8">
          <label className="text-xs font-medium text-slate-500">Tipo de solicitud</label>
          <div className="flex gap-2 mt-1">
            <button onClick={() => setTipo("compra")} className={`flex-1 flex items-center justify-center gap-2 px-3 py-2 rounded-lg border text-sm font-medium ${tipo === "compra" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}><ShoppingCart size={15} /> Solicitud de compra</button>
            <button onClick={() => setTipo("servicio")} className={`flex-1 flex items-center justify-center gap-2 px-3 py-2 rounded-lg border text-sm font-medium ${tipo === "servicio" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}><Wrench size={15} /> Orden de servicio/trabajo</button>
          </div>
        </div>
        <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Solicitante <span className="text-slate-400 font-normal">(firma automática)</span></label><div title={currentUser.nombre} className="w-full mt-1 border border-slate-100 bg-slate-50 rounded-lg px-3 py-2 text-sm text-slate-600 truncate">{currentUser.nombre}</div></div>
        <div className="md:col-span-2 xl:col-span-12 text-[11px] leading-snug bg-amber-50 border border-amber-200 text-amber-900 rounded-lg px-3 py-1.5">
          <div className="grid grid-cols-1 md:grid-cols-3 gap-x-4 gap-y-0.5">
            <div><b>Orden de Compra (OC):</b> adquirir bienes tangibles o insumos.</div>
            <div><b>Orden de Servicio (OS):</b> contratar la ejecución de un servicio intangible.</div>
            <div><b>Orden de Trabajo (OT):</b> ejecutar una labor técnica, operativa o de reparación.</div>
          </div>
          <div className="mt-0.5 text-amber-800"><b>Tenga en cuenta que en el sistema la OC va como «Solicitud de Compra»; la OS y la OT van como «Orden de Servicio/Trabajo».</b></div>
        </div>
        {tipo === "servicio" && (
          <label className="md:col-span-2 xl:col-span-12 flex items-start gap-2 text-sm text-slate-700 bg-white border border-slate-200 rounded-lg px-3 py-2 cursor-pointer">
            <input type="checkbox" checked={!!aiu.sinIva} onChange={(e) => alternarSinIva(e.target.checked)} className="mt-0.5" />
            <span><b>Esta orden no lleva IVA ni AIU</b> <span className="text-slate-500">(por ejemplo, persona natural o alquiler). Si no la marcas, se calcula el IVA del 19% sobre el subtotal.</span></span>
          </label>
        )}
        <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Empresa</label><select value={empresaId} onChange={(e) => { setEmpresaId(e.target.value); setConceptoGastoId(""); }} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm">{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
        <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Área solicitante</label><select value={areaId} onChange={(e) => setAreaId(e.target.value)} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm">{areas.map((a) => <option key={a.id} value={a.id}>{a.nombre}</option>)}</select></div>
        <div className="md:col-span-2 xl:col-span-4"><label className="text-xs font-medium text-slate-500">Dirección a cargo</label><select value={departamentoId} onChange={(e) => setDepartamentoId(e.target.value)} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm"><option value="">— Sin especificar —</option>{departamentos.map((d) => <option key={d.id} value={d.id}>{d.nombre}</option>)}</select></div>
        <div className="md:col-span-2 xl:col-span-8"><label className="text-xs font-medium text-slate-500">Concepto de gasto <span className="text-slate-400 font-normal">(Grupo – Código – Cuenta – Centro de costo)</span></label><SelectorBuscable opciones={opcionesConcepto} value={conceptoGastoId} onChange={setConceptoGastoId} placeholder="Buscar o escribir el concepto de gasto…" onCrear={guardarConceptoGasto ? crearConceptoRapido : undefined} etiquetaCrear="Agregar concepto nuevo:" />
        </div>
        <div className="md:col-span-2 xl:col-span-4"><label className="text-xs font-medium text-slate-500">{tipo === "compra" ? "Fecha estimada de entrega" : "Fecha estimada de terminación"}</label><InputFecha value={fechaEstimada} onChange={setFechaEstimada} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm" /></div>
        <div className="md:col-span-2 xl:col-span-6"><label className="text-xs font-medium text-slate-500 flex items-center gap-1"><Target size={12} /> Objetivo</label><textarea ref={(el) => { if (el) autoResize({ target: el }); }} value={objetivo} onChange={(e) => { setObjetivo(e.target.value); autoResize(e); }} rows={2} placeholder="¿Qué se busca lograr con esta solicitud?" className="w-full mt-1 border border-slate-300 rounded-lg px-3 py-2 text-sm resize-none overflow-hidden" /></div>
        <div className="md:col-span-2 xl:col-span-6"><label className="text-xs font-medium text-slate-500 flex items-center gap-1"><ClipboardList size={12} /> Justificación</label><textarea ref={(el) => { if (el) autoResize({ target: el }); }} value={justificacion} onChange={(e) => { setJustificacion(e.target.value); autoResize(e); }} rows={2} placeholder="¿Por qué es necesaria?" className="w-full mt-1 border border-slate-300 rounded-lg px-3 py-2 text-sm resize-none overflow-hidden" /></div>
      </div>

      <div className="mb-2 flex items-center justify-between flex-wrap gap-2">
        <label className="text-xs font-medium text-slate-500">Ítems solicitados</label>
        <div className="flex items-center gap-3">
          <button onClick={() => setMostrarCotGeneral(true)} className="text-xs text-slate-600 font-medium flex items-center gap-1 border border-slate-200 rounded-md px-2 py-1"><FileText size={13} /> Cotización general</button>
          <button onClick={addItem} className="text-xs text-indigo-600 font-medium flex items-center gap-1"><Plus size={13} /> Agregar ítem</button>
        </div>
      </div>

      {mostrarCotGeneral && (
        <CotizacionGeneralForm servicio={tipo === "servicio"} items={items} proveedores={proveedores} guardarProveedor={guardarProveedor} onAplicar={aplicarCotizacionGeneral} onCerrar={() => setMostrarCotGeneral(false)} />
      )}

      <div className="space-y-2 mb-5">
        <ControlExpandirTodo n={items.length} onTodos={abItems.todos} />
        {items.map((it, idx) => (
          <ItemColapsable key={it.id} abierto={abItems.abierto(it.id)} onToggle={() => abItems.alternar(it.id)} numero={idx + 1} titulo={it.nombre} tinte={tinteItem(idx)} resumen={resumenItemForm(it)} insignia={insigniaItemForm(it)}>
          <div className="space-y-1.5">
            <div className="flex items-center gap-2">
              <span className="text-xs font-semibold text-slate-400 shrink-0 w-5 text-right">{idx + 1}.</span>
              <div className="flex-1">
                <AutocompletarItem
                  itemsCatalogo={itemsCatalogo}
                  valorTexto={it.nombre}
                  catalogoId={it.itemCatalogoId}
                  onElegir={(cat) => setItems((prev) => prev.map((i) => (i.id === it.id ? { ...i, itemCatalogoId: cat.id, nombre: cat.nombre, unidad: cat.unidadDefault } : i)))}
                  onEscribir={(texto) => setItems((prev) => prev.map((i) => (i.id === it.id ? { ...i, itemCatalogoId: "", nombre: texto } : i)))}
                />
              </div>
            </div>
            <div className="flex gap-2 items-start flex-wrap">
              <input type="number" min="0" step="any" placeholder="Cant." value={it.cantidad} onChange={(e) => updateItem(it.id, "cantidad", e.target.value)} className="w-16 border border-slate-200 rounded-md px-2 py-1.5 text-sm" />
              <SelectUnidad value={it.unidad} onChange={(v) => updateItem(it.id, "unidad", v)} className="w-24 border border-slate-200 rounded-md px-2 py-1.5 text-sm" />
              <InputMiles placeholder="Precio est." value={it.precioEstimado} onChange={(v) => updateItem(it.id, "precioEstimado", v)} className="w-28 border border-slate-200 rounded-md px-2 py-1.5 text-sm" />
              <select value={it.moneda} onChange={(e) => cambiarMonedaItem(it.id, e.target.value)} className="w-20 border border-slate-200 rounded-md px-2 py-1.5 text-sm">{MONEDAS.map((m) => <option key={m} value={m}>{m}</option>)}</select>
              {it.moneda !== "COP" && (
                <div className="flex items-center gap-1">
                  <input type="number" min="0" step="0.01" placeholder={`Tasa ${it.moneda}→COP`} title={`¿Cuántos COP equivalen a 1 ${it.moneda}?`} value={it.tasaCambio} onChange={(e) => updateItem(it.id, "tasaCambio", e.target.value)} className="w-24 border border-slate-200 rounded-md px-2 py-1.5 text-sm" />
                  <button type="button" onClick={() => actualizarTasaItem(it.id, it.moneda)} disabled={cargandoTasaItem === it.id} title="Actualizar tasa del día" className="text-slate-400 hover:text-indigo-600 disabled:opacity-50 shrink-0">{cargandoTasaItem === it.id ? "..." : "↻"}</button>
                </div>
              )}
              {tipo !== "servicio" && <select value={it.ivaEstimado} onChange={(e) => cambiarIvaItemForm(it.id, e.target.value)} className="w-20 border border-slate-200 rounded-md px-2 py-1.5 text-sm">{IVA_OPCIONES.map((v) => <option key={v} value={v}>IVA {v}%</option>)}</select>}
              {items.length > 1 && <button onClick={() => removeItem(it.id)} className="text-slate-400 hover:text-rose-500 p-1.5"><Trash2 size={15} /></button>}
            </div>
            <div className="pl-7">
              <label className="text-[11px] text-slate-500 block mb-0.5">Detalles adicionales de la solicitud <span className="text-slate-400">(calidad requerida, marcas recomendadas, experiencias previas…)</span></label>
              <textarea rows={2} value={it.detalles || ""} onChange={(e) => updateItem(it.id, "detalles", e.target.value)} placeholder="Ej. Acero inoxidable 304; marcas recomendadas: X o Y; ya se compró antes a Z con buen resultado" className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs resize-none" />
            </div>
            <div className="pl-7"><FotosItem editable fotos={it.fotos || []} onChange={(f) => updateItem(it.id, "fotos", f)} /></div>
            {parseFloat(it.precioEstimado) > 0 && (() => {
              const d = desgloseItem(it, tipo === "servicio");
              return (
                <div className="text-[11px] text-slate-500 pl-1 space-y-0.5">
                  {tipo === "servicio" ? <div>Subtotal (Costo Directo de este ítem): <b>{fmt(d.subtotal)}</b></div> : <div>Subtotal: {fmt(d.subtotal)} · IVA ({ivaDeItem(it, false).valor}%): {fmt(d.iva)} · <b>Total: {fmt(d.total)}</b></div>}
                </div>
              );
            })()}
            {/* el solicitante puede adjuntar hasta 3 cotizaciones desde ya, opcional */}
            <CotizacionForm item={it} proveedores={proveedores} guardarProveedor={guardarProveedor} onGuardar={(_, cots, inc) => { cotIncompletas.current[it.id] = inc || 0; setCotizacionesItem(it.id, cots); }} compacto opcionalTitulo="Adjuntar cotizaciones (opcional, máx. 3)" sinIva={tipo === "servicio"} />
            <div className="border-t border-slate-200/70 pt-1.5">
              {(it.cotizaciones || []).some((c) => c.precioUnitario)
                ? <div className="text-[11px] text-slate-400">El plan de pagos se define dentro de cada cotización (por ítem y por proveedor).</div>
                : exigeAnticipoPago(it)
                ? <PlanPagoCotizacion sinPagoUnico servicio={tipo === "servicio"} pagos={null} total={0} onChange={() => {}} />
                : totalItemConAiu(it, tipo === "servicio") > 0
                ? <PlanPagoCotizacion servicio={tipo === "servicio"} sinPagoUnico={false} pagos={it.pagosSugeridos} total={totalItemConAiu(it, tipo === "servicio")} onChange={(pg) => updateItem(it.id, "pagosSugeridos", pg)} etiqueta="+ Sugerir plan de pagos para este ítem (opcional — pasa como valor inicial a Compras y Dirección Financiera)" titulo="Plan de pagos sugerido de este ítem" />
                : <div className="text-[11px] text-amber-600">Pon un precio estimado para poder sugerir un plan de pagos.</div>}
            </div>
          </div>
          </ItemColapsable>
        ))}
      </div>

      {/* resumen del total antes de enviar a aprobación */}
      {items.length > 0 && totalGeneral.total > 0 && (
        <div className="mt-3 border border-slate-200 bg-slate-50 rounded-xl p-4 text-sm">
          <div className="text-xs font-medium text-slate-500 mb-2">Resumen de {tipo === "servicio" ? "la orden" : "la solicitud"} ({items.length} ítem{items.length === 1 ? "" : "s"})</div>
          <div className="space-y-1 max-w-md ml-auto">
            {tipo === "servicio" ? (
              <>
                <div className="flex justify-between text-slate-600"><span>Costo directo (suma de ítems)</span><span>{fmt(totalGeneral.costoDirecto)}</span></div>
                {aiu.sinIva && <div className="flex justify-between text-slate-500 text-xs"><span>IVA y AIU</span><span>No aplican (marcado al crear)</span></div>}
                {totalGeneral.administracion > 0 && <div className="flex justify-between text-slate-600"><span>Administración</span><span>{fmt(totalGeneral.administracion)}</span></div>}
                {totalGeneral.imprevistos > 0 && <div className="flex justify-between text-slate-600"><span>Imprevistos</span><span>{fmt(totalGeneral.imprevistos)}</span></div>}
                {totalGeneral.utilidad > 0 && <div className="flex justify-between text-slate-600"><span>Utilidad</span><span>{fmt(totalGeneral.utilidad)}</span></div>}
                {totalGeneral.ivaUtilidad > 0 && <div className="flex justify-between text-slate-600"><span>{(totalGeneral.administracion + totalGeneral.utilidad + totalGeneral.imprevistos) > 0 ? "IVA" : "IVA (19% del subtotal)"}</span><span>{fmt(totalGeneral.ivaUtilidad)}</span></div>}
              </>
            ) : (
              <>
                <div className="flex justify-between text-slate-600"><span>Subtotal</span><span>{fmt(totalGeneral.subtotal)}</span></div>
                <div className="flex justify-between text-slate-600"><span>IVA</span><span>{fmt(totalGeneral.iva)}</span></div>
              </>
            )}
            <div className="flex justify-between font-semibold text-slate-800 border-t border-slate-300 pt-1.5 mt-1"><span>Total {tipo === "servicio" ? "de la orden" : "estimado"}</span><span>{fmt(totalGeneral.total)}</span></div>
          </div>
        </div>
      )}

      {/* barra de acciones (ver la explicación de "refBarra" arriba): ocupa siempre su lugar al final del formulario y, si ese lugar queda
          fuera de la pantalla, se dibuja pegada al borde inferior con el mismo ancho que el formulario */}
      <div ref={refBarra} className="-mx-6 -mb-6 h-16">
        <div
          style={barra.flotante ? { left: barra.left, width: barra.width } : undefined}
          className={`h-16 px-6 bg-white border-t border-slate-200 flex gap-2 items-center justify-between ${barra.flotante ? "fixed bottom-0 z-30 shadow-[0_-8px_14px_-10px_rgba(15,23,42,0.35)]" : "rounded-b-xl"}`}
        >
          <span className="text-[11px] text-slate-400 hidden sm:block">{items.length} ítem(s) · Total {fmt(totalGeneral.total)}</span>
          <div className="flex gap-2 ml-auto">
            <button onClick={onCancel} className="px-4 py-2 rounded-lg text-sm text-slate-500 border border-slate-200">Cancelar</button>
            <button type="button" onClick={guardarBorradorTemporal} disabled={guardandoBorr} title="Guarda lo que llevas para seguir después, desde cualquier equipo" className="px-4 py-2 rounded-lg text-sm text-indigo-700 border border-indigo-200 bg-indigo-50 disabled:opacity-50">{guardandoBorr ? "Guardando…" : "Guardar borrador"}</button>
            <button onClick={submit} disabled={enviandoSol} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium disabled:opacity-50">{enviandoSol ? "Enviando…" : "Enviar solicitud"}</button>
          </div>
        </div>
      </div>
    </div>

    {/* Resumen a la derecha — aprovecha el espacio en blanco */}
    <div className="w-80 shrink-0 sticky top-4 hidden lg:block">
      <div className="bg-white rounded-xl border border-slate-200 p-5 space-y-3">
        <div className="font-medium text-slate-700 text-sm">Resumen</div>
        <div className="text-xs text-slate-500 space-y-1">
          <div className="flex justify-between"><span>Ítems</span><span className="font-medium text-slate-700">{items.length}</span></div>
          <div className="flex justify-between"><span>Empresa</span><span className="font-medium text-slate-700 text-right">{empresas.find((e) => e.id === empresaId)?.nombre || "—"}</span></div>
          <div className="flex justify-between"><span>Área</span><span className="font-medium text-slate-700 text-right">{areas.find((a) => a.id === areaId)?.nombre || "—"}</span></div>
        </div>
        <div className="border-t border-slate-100 pt-3 space-y-1 text-xs">
          {items.map((it, idx) => {
            const d = desgloseItem(it, tipo === "servicio");
            if (!(d.subtotal > 0)) return null;
            return <div key={it.id} className="flex justify-between text-slate-500"><span className="truncate pr-2">{idx + 1}. {it.nombre || "(sin nombre)"}</span><span className="shrink-0 text-slate-700">{fmt(tipo === "servicio" ? d.subtotal : d.total)}</span></div>;
          })}
        </div>
        {tipo === "servicio" ? (
          <div className="border-t border-slate-200 pt-3 space-y-1">
            <div className="flex justify-between text-xs text-slate-500"><span>Costo Directo</span><span>{fmt(totalGeneral.costoDirecto)}</span></div>
            <div className="text-[10px] text-slate-400">Los costos indirectos (AIU) los define Compras al cotizar.</div>
            <div className="flex justify-between text-sm font-semibold text-slate-800 pt-1"><span>Total</span><span>{fmt(totalGeneral.total)}</span></div>
          </div>
        ) : (
          <div className="border-t border-slate-200 pt-3 space-y-1">
            <div className="flex justify-between text-xs text-slate-500"><span>Subtotal</span><span>{fmt(totalGeneral.subtotal)}</span></div>
            <div className="flex justify-between text-xs text-slate-500"><span>IVA</span><span>{fmt(totalGeneral.iva)}</span></div>
            <div className="flex justify-between text-sm font-semibold text-slate-800 pt-1"><span>Total</span><span>{fmt(totalGeneral.total)}</span></div>
          </div>
        )}
        {requiereGerencia(totalGeneral.total) && <div className="text-[11px] text-amber-600 bg-amber-50 border border-amber-200 rounded-md px-2 py-1.5">Este monto requerirá aprobación de Gerencia.</div>}
        {!requiereGerencia(totalGeneral.total) && requiereDireccion(totalGeneral.total) && <div className="text-[11px] text-amber-600 bg-amber-50 border border-amber-200 rounded-md px-2 py-1.5">Este monto requerirá aprobación de Dirección Financiera.</div>}

        {areaSel && (
          <div className="border-t border-slate-200 pt-3 space-y-1.5">
            <div className="text-xs font-medium text-slate-500 flex items-center gap-1"><DollarSign size={12} /> Presupuesto de {areaSel.nombre}</div>
            {areaSel.presupuesto > 0 ? (
              <>
                <div className="flex justify-between text-xs text-slate-500"><span>Presupuesto</span><span>{fmt(areaSel.presupuesto)}</span></div>
                <div className="flex justify-between text-xs text-slate-500"><span>Ya comprometido</span><span>{fmt(comprometidoArea)}</span></div>
                <div className="flex justify-between text-xs text-slate-500"><span>Disponible</span><span className={disponibleArea < 0 ? "text-rose-600 font-medium" : "text-emerald-600 font-medium"}>{fmt(disponibleArea)}</span></div>
                <div className="w-full bg-slate-100 rounded-full h-1.5 overflow-hidden"><div className={`h-1.5 rounded-full ${seSalDelPresupuesto ? "bg-rose-500" : "bg-emerald-500"}`} style={{ width: `${Math.min(100, (comprometidoArea / areaSel.presupuesto) * 100)}%` }} /></div>
                {totalGeneral.total > 0 && (
                  seSalDelPresupuesto
                    ? <div className="text-[11px] text-rose-600 bg-rose-50 border border-rose-200 rounded-md px-2 py-1.5">⚠ Esta solicitud supera el presupuesto disponible del área por {fmt(totalGeneral.total - disponibleArea)}.</div>
                    : <div className="text-[11px] text-emerald-600">✓ Esta solicitud cabe dentro del presupuesto disponible.</div>
                )}
              </>
            ) : (
              <div className="text-[11px] text-slate-400">Esta área no tiene un presupuesto mensual configurado.</div>
            )}
          </div>
        )}
      </div>
    </div>
    </div>
  );
}

/* ---------------------------------------------------------
   PANEL DE CUADRE DEL PLAN DE PAGOS
   Dice, sin tener que hacer cuentas, si lo programado cuadra con lo que vale el ítem: un titular de color (verde / ámbar / rojo),
   una frase en lenguaje claro con la cifra exacta, una barra de avance, el desglose pago por pago y qué hacer para arreglarlo.
--------------------------------------------------------- */
const TONO_CUADRE = {
  cuadra: { caja: "border-emerald-200 bg-emerald-50", titulo: "text-emerald-700", barra: "bg-emerald-500" },
  falta: { caja: "border-amber-300 bg-amber-50", titulo: "text-amber-700", barra: "bg-amber-500" },
  sobra: { caja: "border-rose-300 bg-rose-50", titulo: "text-rose-700", barra: "bg-rose-500" },
  sin_plan: { caja: "border-slate-200 bg-slate-50", titulo: "text-slate-600", barra: "bg-slate-300" },
};
function PanelCuadre({ pagos, total, editable, confirmado, onAjustar, compacto }) {
  const c = estadoCuadre(pagos, total);
  const t = TONO_CUADRE[c.estado];
  const dif = Math.abs(c.diferencia);
  const Icono = c.estado === "cuadra" ? CheckCircle2 : c.estado === "sin_plan" ? Info : c.estado === "sobra" ? XCircle : AlertTriangle;
  const titulo = c.estado === "cuadra" ? "✓ Cuadra con el total"
    : c.estado === "falta" ? `${confirmado ? "El plan confirmado ya no cuadra" : "No cuadra"}: faltan ${fmt(dif)} por programar`
    : c.estado === "sobra" ? `${confirmado ? "El plan confirmado ya no cuadra" : "No cuadra"}: te pasaste por ${fmt(dif)}`
    : "Todavía no hay plan de pagos";
  const explicacion = c.estado === "cuadra" ? `Lo programado suma exactamente ${fmt(total)}, que es lo que vale el ítem.`
    : c.estado === "falta" ? `El plan suma ${fmt(c.programado)} y el ítem vale ${fmt(total)}. Agrega ${fmt(dif)} al pago final (o repártelos entre los pagos) para completarlo.`
    : c.estado === "sobra" ? `El plan suma ${fmt(c.programado)} pero el ítem solo vale ${fmt(total)}. Réstale ${fmt(dif)} a alguno de los pagos.`
    : "Define cuánto y cuándo se paga este ítem.";
  // arreglo en un clic: la diferencia se suma (o resta) al pago final
  const finalNuevo = (parseFloat(pagos?.final?.valor) || 0) + c.diferencia;
  const puedeAjustar = editable && pagos?.tipoPago !== "contado" && (c.estado === "falta" || c.estado === "sobra") && finalNuevo >= 0;
  return (
    <div className={`rounded-lg border p-2.5 space-y-2 ${t.caja}`}>
      <div className="flex items-start gap-2">
        <Icono size={16} className={`shrink-0 mt-0.5 ${t.titulo}`} />
        <div className="min-w-0">
          <div className={`text-xs font-semibold ${t.titulo}`}>{titulo}</div>
          <div className="text-[11px] text-slate-600">{explicacion}</div>
          {confirmado && c.estado !== "cuadra" && c.estado !== "sin_plan" && <div className="text-[11px] text-rose-700 mt-0.5">El total del ítem cambió después de confirmar (por ejemplo, al ajustar el AIU o el precio). Pulsa «Editar de nuevo», corrige y vuelve a confirmar.</div>}
        </div>
      </div>
      {c.hayPlan && (
        <>
          <div>
            <div className="h-2 rounded-full bg-white/80 border border-slate-200 overflow-hidden"><div className={`h-full ${t.barra}`} style={{ width: `${Math.min(100, c.porcentaje)}%` }} /></div>
            <div className="flex justify-between text-[10px] text-slate-500 mt-0.5"><span>Programado {fmt(c.programado)} ({c.porcentaje}%)</span><span>Valor del ítem {fmt(total)}</span></div>
          </div>
          {!compacto && (
            <table className="w-full text-[11px]">
              <tbody>
                {c.tramos.filter((tr) => parseFloat(tr.valor) > 0 || !tr.fecha).map((tr, i) => (
                  <tr key={i} className="border-t border-slate-200/70">
                    <td className="py-0.5 text-slate-600">{tr.tipo}</td>
                    <td className="py-0.5 text-right font-medium text-slate-700">{fmt(parseFloat(tr.valor) || 0)}</td>
                    <td className={`py-0.5 pl-3 text-right ${tr.fecha ? "text-slate-500" : "text-rose-600 font-medium"}`}>{tr.fecha || "sin fecha"}</td>
                  </tr>
                ))}
                <tr className="border-t border-slate-300"><td className="py-0.5 text-slate-600">Suma programada</td><td className="py-0.5 text-right font-semibold text-slate-700">{fmt(c.programado)}</td><td /></tr>
                <tr><td className="py-0.5 text-slate-600">Valor del ítem</td><td className="py-0.5 text-right font-semibold text-slate-700">{fmt(total)}</td><td /></tr>
                <tr><td className={`py-0.5 font-semibold ${t.titulo}`}>{c.estado === "cuadra" ? "Diferencia" : c.estado === "falta" ? "Falta" : "Sobra"}</td><td className={`py-0.5 text-right font-bold ${t.titulo}`}>{fmt(dif)}</td><td /></tr>
              </tbody>
            </table>
          )}
          {c.sinFecha.length > 0 && <div className="text-[11px] text-rose-700 flex items-center gap-1"><AlertTriangle size={12} /> Falta la fecha de: <b>{c.sinFecha.join(", ")}</b>.{editable ? " No se puede confirmar sin fechas." : ""}</div>}
        </>
      )}
      {puedeAjustar && <button type="button" onClick={() => onAjustar({ ...pagos, final: { ...pagos.final, valor: finalNuevo } })} className="text-[11px] bg-white border border-slate-300 hover:border-indigo-400 text-slate-700 px-2 py-1 rounded-md font-medium">{c.estado === "falta" ? "Sumar lo que falta" : "Restar lo que sobra"} al pago final → quedaría en {fmt(finalNuevo)}</button>}
      {editable && !puedeAjustar && c.estado === "sobra" && pagos?.tipoPago !== "contado" && finalNuevo < 0 && <div className="text-[11px] text-rose-700">El pago final no alcanza para absorber el exceso: reduce el anticipo o el pago intermedio.</div>}
    </div>
  );
}

/* ---------------------------------------------------------
   COTIZACIONES Y COMPARATIVO
--------------------------------------------------------- */
// plan de pagos opcional propio de una cotización/proveedor específico — cubre tanto "por cotización"
// como "por ítem" (ya que cada cotización pertenece a un ítem). Si no se activa, no aplica nada
// especial: se sigue usando el plan general de la solicitud como siempre.
// Anticipo en $ o en %: con "%" se escribe el porcentaje (ej. 60) y el sistema calcula el valor sobre el total
function CampoAnticipo({ anticipo, total, disabled, onChange, pequeno }) {
  const a = anticipo || {};
  const modo = a.modo === "pct" ? "pct" : "valor";
  const base = `border border-slate-200 rounded-md ${pequeno ? "px-1.5 py-1 text-[11px]" : "px-2 py-1 text-xs"} disabled:bg-slate-50`;
  const cambiarModo = (m) => {
    if (m === "pct") {
      const pct = total > 0 && parseFloat(a.valor) > 0 ? String(r2((parseFloat(a.valor) / total) * 100)) : "";
      onChange({ modo: "pct", pct });
    } else onChange({ modo: "valor", pct: "" });
  };
  const cambiarPct = (v) => {
    const n = Math.min(100, parseFloat(v) || 0);
    onChange({ modo: "pct", pct: n >= 100 ? "100" : v, valor: total > 0 && n > 0 ? r2((total * n) / 100) : "" });
  };
  return (
    <div className="mb-1">
      <div className="flex gap-1">
        <select aria-label="Anticipo en pesos o porcentaje" value={modo} disabled={disabled} onChange={(e) => cambiarModo(e.target.value)} className={`${base} w-12 shrink-0 px-0.5`}>
          <option value="valor">$</option>
          <option value="pct">%</option>
        </select>
        {modo === "pct"
          ? <InputMiles disabled={disabled} placeholder="% del total" value={a.pct ?? ""} onChange={cambiarPct} className={`${base} w-full min-w-0`} />
          : <InputMiles disabled={disabled} placeholder="Valor" value={a.valor} onChange={(v) => onChange({ valor: v })} className={`${base} w-full min-w-0`} />}
      </div>
      {modo === "pct" && parseFloat(a.valor) > 0 && <div className="text-[10px] text-slate-500 mt-0.5">= {fmt(a.valor)} ({a.pct}% de {fmt(total)})</div>}
    </div>
  );
}

function PlanPagoCotizacion({ pagos, total, onChange, etiqueta, titulo, sinPagoUnico: sinUnico, sinFechas, servicio }) {
  const [abierto, setAbierto] = useState(!!pagos);
  const p = { ...planPagosVacio(), ...pagos };
  const restante = total - totalPagado(p);
  const faltaFecha = planFaltaFechaPlan(p);

  const set = (campo, sub, val) => {
    if (sub === "fecha" && val) { const error = validarOrdenFechas(p, campo, val); if (error) { alert(error); return; } }
    onChange(normalizarPlanPago(autoFinalPlanPago({ ...p, [campo]: { ...p[campo], [sub]: val } }, total, campo), total));
  };
  const setAnticipo = (parcial) => onChange(normalizarPlanPago(autoFinalPlanPago({ ...p, anticipo: { ...p.anticipo, ...parcial } }, total, "anticipo"), total));
  const setTipoPago = (tipo) => onChange({ ...p, tipoPago: tipo, pagoUnico: tipo === "contado" ? { ...p.pagoUnico, valor: total } : p.pagoUnico });

  // si cambia el total (Compras digita un descuento, cambia el precio o la cantidad), el plan se ajusta solo:
  // el pago único siempre vale el total; un plan por etapas que ya cuadraba se reescala en proporción.
  const totalAnterior = useRef(total);
  useEffect(() => {
    const antes = totalAnterior.current;
    totalAnterior.current = total;
    if (!pagos || sinUnico || !(total > 0) || !planTieneValores(p)) return;
    if (p.tipoPago === "contado") {
      if (Math.abs((parseFloat(p.pagoUnico?.valor) || 0) - total) > 0.5) onChange(reescalarPlanPago(p, total));
    } else if (antes !== total && Math.abs(totalPagado(p) - antes) <= 0.5) {
      onChange(reescalarPlanPago(p, total));
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [total]);

  // pago anticipado obligatorio: no hay plan que armar ni valores que digitar — el sistema toma el valor final negociado
  if (sinUnico) {
    return (
      <div className="border border-amber-200 bg-amber-50/60 rounded-lg p-2 text-[11px] text-amber-800 flex items-start gap-1.5">
        <Timer size={13} className="shrink-0 mt-0.5" />
        <div><b>Pago anticipado obligatorio.</b> {servicio ? "El proveedor no inicia hasta recibir el pago" : "El proveedor no despacha hasta recibir el pago"}: se paga el <b>valor final negociado</b> completo, antes de {servicio ? "iniciar" : "despachar"}. El sistema arma ese plan solo; no hay valores que escribir.</div>
      </div>
    );
  }
  if (!abierto) {
    return <button type="button" onClick={() => setAbierto(true)} className="text-sm font-medium text-indigo-600 underline">{etiqueta || "+ Definir plan de pagos propio de este proveedor (opcional)"}</button>;
  }

  return (
    <div className="border border-indigo-100 bg-indigo-50/30 rounded-lg p-2 space-y-1.5">
      <div className="flex items-center justify-between">
        <span className="text-[11px] font-medium text-slate-600">{titulo || "Plan de pagos de este proveedor"}</span>
        <button type="button" onClick={() => { onChange(null); setAbierto(false); }} className="text-[10px] text-slate-400 hover:text-rose-500">Quitar</button>
      </div>
      {(
          <div className="flex gap-1.5">
            <button type="button" onClick={() => setTipoPago("plan")} className={`px-2 py-0.5 rounded text-[10px] font-medium border ${p.tipoPago !== "contado" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Por etapas</button>
            <button type="button" onClick={() => setTipoPago("contado")} className={`px-2 py-0.5 rounded text-[10px] font-medium border ${p.tipoPago === "contado" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Pago único</button>
          </div>
        )}
      {p.tipoPago === "contado" ? (
        <div className="flex gap-2 items-center">
          <span className="text-[10px] text-slate-500">Valor (= total): {fmt(total)}</span>
          {!sinFechas && <InputFecha value={p.pagoUnico.fecha} onChange={(v) => set("pagoUnico", "fecha", v)} className="border border-slate-200 rounded-md px-2 py-1 text-xs" />}
        </div>
      ) : (
        <div className="grid grid-cols-3 gap-1.5">
          <div><CampoAnticipo pequeno anticipo={p.anticipo} total={total} onChange={setAnticipo} />{!sinFechas && <InputFecha value={p.anticipo.fecha} onChange={(v) => set("anticipo", "fecha", v)} className="w-full border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />}</div>
          <div><label className="text-[10px] flex items-center gap-1"><input type="checkbox" checked={p.intermedio.activo} onChange={(e) => set("intermedio", "activo", e.target.checked)} /> Interm.</label><InputMiles placeholder="Valor" disabled={!p.intermedio.activo} value={p.intermedio.valor} onChange={(v) => set("intermedio", "valor", v)} className="w-full border border-slate-200 rounded-md px-1.5 py-1 text-[11px] mb-1 disabled:bg-slate-100" />{!sinFechas && <InputFecha disabled={!p.intermedio.activo} value={p.intermedio.fecha} onChange={(v) => set("intermedio", "fecha", v)} className="w-full border border-slate-200 rounded-md px-1.5 py-1 text-[11px] disabled:bg-slate-100" />}</div>
          <div><InputMiles placeholder="Final" value={p.final.valor} onChange={(v) => set("final", "valor", v)} className="w-full border border-slate-200 rounded-md px-1.5 py-1 text-[11px] mb-1" />{!sinFechas && <InputFecha value={p.final.fecha} onChange={(v) => set("final", "fecha", v)} className="w-full border border-slate-200 rounded-md px-1.5 py-1 text-[11px]" />}</div>
        </div>
      )}
      {totalPagado(p) > 0 && <PanelCuadre pagos={p} total={total} editable compacto onAjustar={onChange} />}
    </div>
  );
}

// ¿el valor unitario que se ve en la tabla ES el precio de la cotización? Con descuento, otra moneda, equivalencia o $0 es un cálculo: se cambia en la cotización
function precioEditableEnTabla(c, unidad) { return !c.sinCosto && cotizadaEnUnidad(c, unidad) && (!c.moneda || c.moneda === "COP") && !(parseFloat(c.descuentoValor) > 0) && !(parseFloat(c.precioFinal) > 0); }
// IVA vigente de un ítem: qué porcentaje aplica («0» = sin IVA), cuánto vale y de qué cotización sale. `bloqueado`: la orden de servicio se creó sin IVA ni AIU
function ivaDeItem(it, servicio) {
  const cot = it.cotizaciones?.length ? it.cotizaciones[idxCotizacionActiva(it, servicio)] || null : null;
  const d = desgloseItem(it, servicio);
  if (!servicio) return { cot, bloqueado: false, monto: d.iva, valor: String(cot ? (cot.proveedorSinIva ? 0 : parseFloat(cot.ivaPct ?? 19) || 0) : parseFloat(it.ivaEstimado ?? 19) || 0) };
  const r = aiuYIvaServicio(d.subtotal, cot, it.aiu);
  return { cot, bloqueado: !!r.sinIva, monto: r.iva, valor: r.sinIva || (cot ? cot.proveedorSinIva : it.aiu?.ivaQuitado) ? "0" : "19", sobre: r.sinAiu ? "el costo directo" : "la utilidad" };
}
// valor unitario editable en la tabla de ítems: se aplica al salir del campo o con Enter (no en cada tecla)
function ValorUnitarioEditable({ valor, nota, etiqueta, onCambiar }) {
  const [txt, setTxt] = useState(valor);
  const tocado = useRef(false);
  useEffect(() => { tocado.current = false; setTxt(valor); }, [valor]);
  const aplicar = () => {
    if (!tocado.current) return;
    tocado.current = false;
    if (onCambiar(txt) === false) setTxt(valor);
  };
  return (
    <div role="group" aria-label={etiqueta} onBlur={aplicar} onKeyDown={(e) => { if (e.key === "Enter") e.target.blur(); }}>
      <InputMiles value={txt} onChange={(v) => { tocado.current = true; setTxt(v); }} placeholder="Sin precio" className="w-28 border border-indigo-300 rounded-md px-2 py-1 text-xs text-right bg-white" />
      <div className="text-[10px] text-slate-400 mt-0.5 whitespace-normal max-w-[130px] ml-auto">{nota}</div>
    </div>
  );
}
// ¿la cotización está en la misma unidad del ítem, sin equivalencia de por medio?
function cotizadaEnUnidad(c, unidad) { return (c.unidadCotizada || unidad) === unidad && (parseFloat(c.factorConversion) || 1) === 1; }
function CotizacionForm({ item, proveedores, guardarProveedor, onGuardar, compacto, opcionalTitulo, sinIva, tinte, registro }) {
  // en una solicitud duplicada, las cotizaciones copiadas se muestran abiertas para que se vean (y se pueda agregar un proveedor nuevo)
  const [abierto, setAbierto] = useState(!compacto || (item.cotizaciones || []).some((c) => c.copiadaDe));
  // el "precio final negociado" ya no se digita (se confundía con el descuento): si una cotización antigua lo traía, se convierte en descuento en $
  const migrarPrecioFinal = (c) => {
    const ini = parseFloat(c.precioUnitario) || 0, fin = parseFloat(c.precioFinal) || 0;
    if (!(fin > 0)) return c.precioFinal ? { ...c, precioFinal: "" } : c;
    if (parseFloat(c.descuentoValor) > 0 || fin >= ini) return { ...c, precioFinal: "" };
    return { ...c, precioFinal: "", descuentoTipo: "valor", descuentoValor: String(Math.round((ini - fin) * 100) / 100) };
  };
  const [cots, setCots] = useState(() => (item.cotizaciones || []).map((c) => migrarPrecioFinal(c.id ? c : { ...c, id: idCotizacion() })));
  const [guardadoMsg, setGuardadoMsg] = useState(false);
  const update = (i, field, val) => setCots((prev) => prev.map((c, idx) => (idx === i ? { ...c, [field]: val } : c)));
  const updateAiu = (i, campo, val) => setCots((prev) => prev.map((c, idx) => (idx === i ? { ...c, aiu: { ...(c.aiu || {}), [campo]: pctValido(val) } } : c)));
  // check «El proveedor tiene IVA»: al quitarlo el IVA queda en 0; al volver a marcarlo se recupera el IVA del ítem (19% si no tenía)
  const marcarIva = (i, tiene) => setCots((prev) => prev.map((c, idx) => (idx === i ? { ...c, proveedorSinIva: !tiene, ivaPct: sinIva || !tiene ? 0 : (parseFloat(item.ivaEstimado) || 19) } : c)));
  const [cargandoTasa, setCargandoTasa] = useState(null);
  const actualizarTasaAutomatica = async (i, moneda) => {
    if (!moneda || moneda === "COP") return;
    setCargandoTasa(i);
    const tasa = await obtenerTasaCambioCOP(moneda);
    setCargandoTasa(null);
    if (tasa) update(i, "tasaCambio", tasa.toFixed(2));
    else alert("No se pudo obtener la tasa de cambio automática. Ingrésala manualmente.");
  };
  const cambiarMoneda = (i, moneda) => { update(i, "moneda", moneda); if (moneda !== "COP") actualizarTasaAutomatica(i, moneda); };
  const addCot = () => cots.length < 3 && setCots([...cots, { id: idCotizacion(), proveedorId: "", proveedorNombre: "", unidadCotizada: item.unidad, factorConversion: 1, precioUnitario: item.precioEstimado || "", precioFinal: "", moneda: item.moneda || "COP", tasaCambio: item.tasaCambio || 1, descuentoTipo: "porcentaje", descuentoValor: "", diasEntrega: "", condicionesScore: 5, ivaPct: sinIva ? 0 : (item.ivaEstimado ?? 19), ...(sinIva && item.aiu?.ivaQuitado ? { proveedorSinIva: true } : {}), aiu: { administracionPct: "", utilidadPct: "", imprevistosPct: "" }, pagos: null, archivoNombre: "" }]);
  const removeCot = (i) => {
    const c = cots[i];
    const nombre = c.proveedorId ? "" : (c.proveedorNombre || "");
    if (c.precioUnitario && !window.confirm(`¿Eliminar esta cotización${nombre ? ` de ${nombre}` : ""}?`)) return;
    setCots(cots.filter((_, idx) => idx !== i));
  };
  // si desde afuera se agregó una cotización a este ítem (p. ej. con «Cotización general») mientras el formulario estaba abierto,
  // se suma aquí; si no, el formulario quedaría con una copia vieja y podría borrar la nueva al guardar
  const idsExternos = (item.cotizaciones || []).map((c) => c.id).filter(Boolean).join("|");
  useEffect(() => {
    const idsLocales = new Set(cots.map((c) => c.id));
    const faltan = (item.cotizaciones || []).filter((c) => c.id && !idsLocales.has(c.id));
    if (faltan.length) setCots((prev) => [...prev, ...faltan.map(migrarPrecioFinal)].slice(0, 3));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [idsExternos]);
  // si Compras cambia la unidad del ítem con este formulario abierto, las filas en la unidad anterior pasan a la nueva
  // (si no, el siguiente guardado automático devolvería la unidad vieja a la cotización)
  const unidadPrevia = useRef(item.unidad);
  useEffect(() => {
    const antes = unidadPrevia.current;
    if (antes === item.unidad) return;
    unidadPrevia.current = item.unidad;
    setCots((prev) => prev.map((c) => (cotizadaEnUnidad(c, antes) ? { ...c, unidadCotizada: item.unidad } : c)));
  }, [item.unidad]);
  // si cambia el IVA del ítem, las filas que aún están a medias (sin guardar en el ítem) también lo toman; las guardadas llegan por el efecto de abajo
  const ivaPrevio = useRef(item.ivaEstimado);
  useEffect(() => {
    if (String(ivaPrevio.current) === String(item.ivaEstimado)) return;
    ivaPrevio.current = item.ivaEstimado;
    if (sinIva) return;
    const guardadas = new Set((item.cotizaciones || []).map((c) => c.id));
    setCots((prev) => prev.map((c) => (c.proveedorSinIva || guardadas.has(c.id) ? c : { ...c, ivaPct: parseFloat(item.ivaEstimado ?? 19) || 0 })));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [item.ivaEstimado]);
  // el guardado automático usa siempre la versión más reciente de la solicitud: si no, un guardado pendiente podría deshacer
  // un cambio de unidad o características hecho mientras tanto
  const onGuardarActual = useRef(onGuardar);
  onGuardarActual.current = onGuardar;
  // si Compras cambia el precio o el IVA desde la tabla de ítems con este formulario abierto, se refleja aquí (si no, el siguiente guardado
  // automático devolvería el valor viejo). Lo que envió este mismo formulario se ignora, para no pisar lo que se está escribiendo.
  const huella = (c) => ({ precioUnitario: parseFloat(c.precioUnitario) || 0, proveedorSinIva: !!c.proveedorSinIva, ivaPct: parseFloat(c.ivaPct ?? 19) || 0 });
  const enviados = useRef({});
  const vistos = useRef(null);
  const claveTabla = JSON.stringify((item.cotizaciones || []).map((c) => [c.id, huella(c)]));
  useEffect(() => {
    const conId = (item.cotizaciones || []).filter((c) => c.id);
    const antes = vistos.current;
    vistos.current = Object.fromEntries(conId.map((c) => [c.id, huella(c)]));
    if (!antes) return;
    const cambios = {};
    conId.forEach((c) => {
      const h = huella(c), v = antes[c.id], e = enviados.current[c.id];
      if (!v || JSON.stringify(h) === JSON.stringify(e)) return;
      const campos = Object.keys(h).filter((k) => h[k] !== v[k]);
      if (campos.length) { cambios[c.id] = Object.fromEntries(campos.map((k) => [k, c[k]])); enviados.current[c.id] = h; }
    });
    if (Object.keys(cambios).length) setCots((prev) => prev.map((c) => (cambios[c.id] ? { ...c, ...cambios[c.id] } : c)));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [claveTabla]);
  // AIU vigente de una cotización: el que está guardado en la solicitud (se edita en el panel de AIU), no la copia local
  const aiuDe = (c) => {
    const previas = item.cotizaciones || [];
    const ext = (c.id && previas.find((x) => x.id === c.id)) || previas.find((x) => !x.id && x.proveedorId === c.proveedorId && x.precioUnitario === c.precioUnitario);
    return (ext && ext.aiu) || c.aiu || {};
  };

  // guarda automáticamente lo que ya se alcanzó a escribir (incluido el archivo adjunto), sin depender
  // de que se le dé clic al botón — así nada se pierde si alguien solo adjunta el archivo y no le da "Guardar"
  const omitirAuto = useRef(false);
  const recienAbierto = useRef(true);
  const pendienteAuto = useRef(null);
  const temporizadorAuto = useRef(null);
  // ids de cotizaciones que este formulario ya conoce (las que tiene o tuvo). Una cotización que aparece en la solicitud y NO está aquí
  // (la agregó «Cotización general» mientras este formulario estaba abierto) no se puede perder al guardar lo que escribió el usuario
  const conocidas = useRef(new Set((item.cotizaciones || []).map((c) => c.id).filter(Boolean)));
  const conExternas = (lista) => {
    const externas = (item.cotizaciones || []).filter((c) => c.id && !conocidas.current.has(c.id) && !lista.some((x) => x.id === c.id));
    return externas.length ? [...lista, ...externas].slice(0, 3) : lista;
  };
  // una cotización ya guardada NO se pierde porque se le borre el precio (o el proveedor) mientras se reescribe: si la fila queda a medias,
  // se conserva la última versión guardada completa. Para quitar una cotización se usa el botón de eliminar la fila.
  const esCotValida = (c) => !!((c.proveedorId || c.proveedorNombre) && c.precioUnitario);
  const conservarGuardadas = (lista) => lista.map((c) => (esCotValida(c) ? c : ((c.id && (item.cotizaciones || []).find((x) => x.id === c.id && esCotValida(x))) || null))).filter(Boolean);
  useEffect(() => {
    cots.forEach((c) => { if (c.id) conocidas.current.add(c.id); });
    // al abrir la pantalla no hay nada que guardar: ese guardado salía con la solicitud de ese momento y podía deshacer un cambio recién hecho
    if (recienAbierto.current) { recienAbierto.current = false; if (JSON.stringify(cots) === JSON.stringify(item.cotizaciones || [])) return; }
    if (omitirAuto.current) { omitirAuto.current = false; return; }
    const validas = conExternas(conservarGuardadas(cots));
    // filas a medias (con archivo, proveedor o precio pero sin las dos cosas) que NO se guardarían: se avisa al formulario padre
    const incompletas = cots.filter((c) => !((c.proveedorId || c.proveedorNombre) && c.precioUnitario) && (c.archivoNombre || c.proveedorId || (c.proveedorNombre || "").trim() || c.precioUnitario)).length;
    // el guardado automático espera a que se deje de escribir (0,6 s): antes guardaba en CADA tecla y la pantalla parpadeaba mientras se
    // corregía un precio. Si se cierra la pantalla antes de ese tiempo, se guarda de inmediato al salir.
    pendienteAuto.current = () => { validas.forEach((c) => { if (c.id) enviados.current[c.id] = huella(c); }); onGuardarActual.current(item.id, validas, incompletas); };
    clearTimeout(temporizadorAuto.current);
    temporizadorAuto.current = setTimeout(() => { const f = pendienteAuto.current; pendienteAuto.current = null; if (f) f(); }, 600);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [cots]);
  useEffect(() => () => { clearTimeout(temporizadorAuto.current); const f = pendienteAuto.current; pendienteAuto.current = null; if (f) f(); }, []);

  // con "registro", un único botón de la sección guarda todos los ítems de una vez: cada formulario valida lo suyo y devuelve
  // sus cotizaciones (sin guardarlas por separado, para que un ítem no pise lo del otro)
  const guardar = async (opciones) => {
    const retornar = !!opciones?.retornar;
    if (cots.some((c) => c.precioUnitario && !(c.proveedorId || (c.proveedorNombre || "").trim()))) { alert(`${item.nombre}: toda cotización debe tener el nombre del proveedor. Escríbelo o elimina esa fila.`); return retornar ? null : undefined; }
    if (cots.some((c) => c.sinCosto && !(c.motivoSinCosto || "").trim())) { alert(`${item.nombre}: una cotización en $0 necesita el motivo (por ejemplo, «el proveedor no factura transporte»).`); return retornar ? null : undefined; }
    const conPrecioInvalido = cots.find((c) => c.precioUnitario && erroresPrecioCotizacion(item, c).length > 0);
    if (conPrecioInvalido) { alert(`${item.nombre}: ${erroresPrecioCotizacion(item, conPrecioInvalido)[0].texto} Corrígelo antes de guardar.`); return retornar ? null : undefined; }
    // una cotización con datos (proveedor y precio) debe llevar su documento; sin datos no hace falta (se puede crear una solicitud sin cotizaciones)
    const sinArchivo = cots.find((c) => (c.proveedorId || (c.proveedorNombre || "").trim()) && c.precioUnitario && !c.archivoNombre);
    if (sinArchivo) {
      const nombreProv = sinArchivo.proveedorId ? (proveedores.find((p) => p.id === sinArchivo.proveedorId)?.nombre || "el proveedor") : sinArchivo.proveedorNombre.trim();
      alert(`${item.nombre}: falta adjuntar el archivo de la cotización de «${nombreProv}». Para guardar una cotización hay que subir su documento (PDF o foto). Si todavía no la tienes, deja esa fila vacía o elimínala.`);
      return retornar ? null : undefined;
    }
    const validasPrevias = conExternas(cots.filter((c) => (c.proveedorId || c.proveedorNombre) && c.precioUnitario));
    if (validasPrevias.length === 1 && !(validasPrevias[0].justificacionUnico || "").trim()) { alert(`${item.nombre}: solo hay una cotización para este ítem. Escribe el comentario de por qué solo se cotizó con un proveedor.`); return retornar ? null : undefined; }
    let listaCots = [...cots];
    // los proveedores escritos a mano (sin elegirlos del catálogo) también quedan guardados ahí,
    // y la cotización queda vinculada a su ID real (no solo al nombre) para que el envío de correo no falle
    if (guardarProveedor) {
      for (let idx = 0; idx < listaCots.length; idx++) {
        const c = listaCots[idx];
        const esValida = (c.proveedorId || c.proveedorNombre) && c.precioUnitario;
        if (!esValida || c.proveedorId || !c.proveedorNombre?.trim()) continue;
        const nombreLimpio = c.proveedorNombre.trim();
        const emailNuevo = (c.proveedorEmailNuevo || "").trim();
        const nitNuevo = (c.proveedorNitNuevo || "").trim();
        const existente = proveedores.find((p) => p.nombre.trim().toLowerCase() === nombreLimpio.toLowerCase());
        if (!existente) {
          const creado = await guardarProveedor({ nombre: nombreLimpio, nit: nitNuevo, actividadEconomica: "", contacto: "", email: emailNuevo, datosPendientes: (nitNuevo && emailNuevo) ? "no" : "si" });
          if (creado?.id) listaCots[idx] = { ...c, proveedorId: creado.id, proveedorNombre: "" };
        } else {
          if (emailNuevo && !existente.email) await guardarProveedor({ ...existente, email: emailNuevo });
          listaCots[idx] = { ...c, proveedorId: existente.id, proveedorNombre: "" };
        }
      }
    }
    if (retornar) omitirAuto.current = true;
    setCots(listaCots);
    const validas = conExternas(conservarGuardadas(listaCots));
    if (retornar) return validas;
    onGuardar(item.id, validas);
    setGuardadoMsg(true); setTimeout(() => setGuardadoMsg(false), 2500);
  };
  const guardarRef = useRef(guardar);
  guardarRef.current = guardar;
  useEffect(() => {
    if (!registro) return undefined;
    registro.current[item.id] = (o) => guardarRef.current(o);
    return () => { delete registro.current[item.id]; };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [registro, item.id]);

  if (compacto && !abierto) return <button onClick={() => setAbierto(true)} className="text-[11px] text-indigo-600 font-medium flex items-center gap-1"><Paperclip size={11} /> {opcionalTitulo || "Adjuntar cotizaciones"}</button>;

  return (
    <div className={`${tinte?.fondo || "bg-slate-50"} rounded-lg p-3 border ${tinte?.borde || "border-slate-200"}`}>
      <div className="flex items-center justify-between mb-2">
        <div className="text-sm font-medium text-slate-700">
          {item.nombre} <span className="text-slate-400 font-normal">({item.cantidad} {item.unidad})</span>
          {parseFloat(item.precioEstimado) > 0 && (
            <span className="text-[11px] text-slate-400 font-normal ml-2">— precio solicitado: {item.moneda && item.moneda !== "COP" ? `${item.moneda} ${fmtNum(item.precioEstimado)}` : fmt(item.precioEstimado)}</span>
          )}
        </div>
        {cots.length < 3 && <button onClick={addCot} className="text-xs text-indigo-600 flex items-center gap-1"><Plus size={12} /> Cotización</button>}
      </div>
      <div className="space-y-3">
        {cots.map((c, i) => { const d = desgloseCotizacion(c, item.cantidad); return (
          <div key={i} className="space-y-2 border-b border-slate-200 pb-3 last:border-0 last:pb-0">
            <div className="grid grid-cols-8 gap-1.5 items-end">
              <div className="col-span-2 flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400 flex items-center gap-1.5">Proveedor
                  {c.copiadaDe && <span title={`Precio copiado de ${c.copiadaDe}`} className="px-1.5 rounded bg-slate-100 text-slate-500 text-[9px] font-medium">copiado de {String(c.copiadaDe).split(",")[0]}</span>}
                  {!c.copiadaDe && cots.some((x) => x.copiadaDe) && <span className="px-1.5 rounded bg-emerald-100 text-emerald-700 text-[9px] font-medium">nuevo</span>}
                </label>
                <AutocompletarProveedor
                  proveedores={proveedores}
                  valorTexto={c.proveedorId ? (proveedores.find((p) => p.id === c.proveedorId)?.nombre || "") : (c.proveedorNombre || "")}
                  proveedorId={c.proveedorId}
                  onElegir={(p) => { update(i, "proveedorId", p.id); update(i, "proveedorNombre", ""); }}
                  onEscribir={(texto) => { update(i, "proveedorNombre", texto); update(i, "proveedorId", ""); }}
                />
              </div>
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Unidad cotizada</label>
                <SelectUnidad value={c.unidadCotizada} onChange={(v) => update(i, "unidadCotizada", v)} className="border border-slate-200 rounded-md px-1 py-1.5 text-xs" />
              </div>
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Unidad equivalente: 1 {c.unidadCotizada} equivale a</label>
                <div className="flex items-center gap-1">
                  <input type="number" value={c.factorConversion} onChange={(e) => update(i, "factorConversion", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                  <span className="text-[10px] text-slate-400 whitespace-nowrap">{item.unidad}</span>
                </div>
                <details className="text-[10px] text-slate-500">
                  <summary className="cursor-pointer text-indigo-600">¿Qué es la unidad equivalente?</summary>
                  <div className="mt-0.5 bg-indigo-50 border border-indigo-100 rounded-md px-2 py-1.5 leading-snug">Sirve cuando el proveedor cotiza en una unidad distinta a la que se pidió. Escribe cuántas <b>{item.unidad}</b> trae <b>1 {c.unidadCotizada}</b>, para comparar precios en la misma unidad. Ejemplo: se pidió en libras y el proveedor cotiza en kilos → 1 kilo equivale a 2,2 libras. Si cotiza en la misma unidad, deja 1.</div>
                </details>
              </div>
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Moneda</label>
                <select value={c.moneda || "COP"} onChange={(e) => cambiarMoneda(i, e.target.value)} className="border border-slate-200 rounded-md px-1 py-1.5 text-xs">{MONEDAS.map((m) => <option key={m} value={m}>{m}</option>)}</select>
              </div>
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Valor unitario (precio inicial)</label>
                <InputMiles value={c.precioUnitario} onChange={(v) => update(i, "precioUnitario", v)} disabled={!!c.sinCosto} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                {esItemTransporte(item) && (
                  <label className="flex items-center gap-1 text-[10px] text-slate-500 cursor-pointer">
                    <input type="checkbox" checked={!!c.sinCosto} onChange={(e) => { update(i, "sinCosto", e.target.checked); update(i, "precioUnitario", e.target.checked ? "0" : ""); if (!e.target.checked) update(i, "motivoSinCosto", ""); }} />
                    No factura este concepto ($0)
                  </label>
                )}
                {c.sinCosto && <input type="text" placeholder="Motivo (obligatorio), ej.: no factura transporte" value={c.motivoSinCosto || ""} onChange={(e) => update(i, "motivoSinCosto", e.target.value)} className="border border-amber-300 bg-amber-50 rounded-md px-2 py-1 text-[11px] w-56" />}
              </div>
              {!sinIva && (
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">IVA</label>
                <select value={c.proveedorSinIva ? 0 : c.ivaPct} disabled={!!c.proveedorSinIva} onChange={(e) => update(i, "ivaPct", e.target.value)} className="border border-slate-200 rounded-md px-1 py-1.5 text-xs disabled:bg-slate-100 disabled:text-slate-400">{IVA_OPCIONES.map((v) => <option key={v} value={v}>IVA {v}%</option>)}</select>
              </div>
              )}
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Días entrega</label>
                <div className="flex gap-1"><input type="number" value={c.diasEntrega} onChange={(e) => update(i, "diasEntrega", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs" /><button type="button" onClick={() => removeCot(i)} title="Eliminar esta cotización" className="text-slate-400 hover:text-rose-500 shrink-0"><Trash2 size={13} /></button></div>
              </div>
            </div>

            {(!compacto || c.proveedorSinIva) && (
              <div><CheckIvaProveedor tieneIva={!c.proveedorSinIva} onChange={(v) => marcarIva(i, v)} bloqueado={!!sinIva && !!item.aiu?.sinIva && !tieneAiuValores(compacto ? c.aiu : aiuDe(c)) && !tieneAiuValores(item.aiu)} /></div>
            )}

            <div className="flex flex-wrap items-center gap-2">
              <label className="flex items-center gap-2 text-[11px] text-slate-600 cursor-pointer">
                <input type="checkbox" checked={!!c.anticipoObligatorio} onChange={(e) => update(i, "anticipoObligatorio", e.target.checked)} />
                ⚠ {sinIva ? "El proveedor exige el pago antes de iniciar (pago anticipado obligatorio)" : "Este proveedor exige el pago antes de despachar (pago anticipado obligatorio)"}
              </label>
              {c.anticipoObligatorio && <span className="text-[10px] text-amber-700">Se paga el <b>valor final negociado</b> completo antes de {sinIva ? "iniciar" : "despachar"} — el sistema lo toma como plan de pagos. La fecha de pago es la que sugirió el solicitante en su plan de pagos; si no puso ninguna, Compras o Dirección Financiera deben digitarla (no se inventa una).</span>}
            </div>

            {erroresPrecioCotizacion(item, c).map((e, k) => (
              <div key={k} className="text-[11px] text-rose-600 bg-rose-50 border border-rose-200 rounded-md px-2 py-1.5">
                ⚠ {e.texto}{e.tipo === "estimado" && !compacto ? " Si el precio real es mayor, devuelve la solicitud (Rechazar) con el motivo para que el solicitante actualice el precio estimado." : ""}
              </div>
            ))}
            {!c.proveedorId && c.proveedorNombre?.trim() && (
              <div className="flex gap-2 max-w-xs">
                <div className="flex flex-col gap-0.5 w-1/2">
                  <label className="text-[10px] text-slate-400">NIT / RUT (opcional)</label>
                  <input type="text" value={c.proveedorNitNuevo || ""} onChange={(e) => update(i, "proveedorNitNuevo", e.target.value)} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                </div>
                <div className="flex flex-col gap-0.5 w-1/2">
                  <label className="text-[10px] text-slate-400">Correo del proveedor (opcional)</label>
                  <input type="email" value={c.proveedorEmailNuevo || ""} onChange={(e) => update(i, "proveedorEmailNuevo", e.target.value)} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                </div>
              </div>
            )}

            <div className="grid grid-cols-8 gap-1.5 items-end">
              {c.moneda && c.moneda !== "COP" && (
                <div className="col-span-2 flex flex-col gap-0.5">
                  <label className="text-[10px] text-slate-400" title={`¿Cuántos COP equivalen a 1 ${c.moneda}?`}>Tasa {c.moneda}→COP</label>
                  <div className="flex items-center gap-1">
                    <input type="number" value={c.tasaCambio} onChange={(e) => update(i, "tasaCambio", e.target.value)} className="flex-1 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                    <button type="button" onClick={() => actualizarTasaAutomatica(i, c.moneda)} disabled={cargandoTasa === i} title="Actualizar tasa del día" className="text-slate-400 hover:text-indigo-600 disabled:opacity-50 shrink-0">{cargandoTasa === i ? "..." : "↻"}</button>
                  </div>
                </div>
              )}
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Tipo descuento</label>
                <select value={c.descuentoTipo || "porcentaje"} onChange={(e) => update(i, "descuentoTipo", e.target.value)} className="border border-slate-200 rounded-md px-1 py-1.5 text-xs">
                  <option value="porcentaje">Desc. %</option>
                  <option value="valor">Desc. $</option>
                </select>
              </div>
              <div className="col-span-2 flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">{c.descuentoTipo === "valor" ? "Descuento en $" : "Descuento en %"}</label>
                {c.descuentoTipo === "valor" ? (
                  <InputMiles value={c.descuentoValor} onChange={(v) => update(i, "descuentoValor", v)} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                ) : (
                  <input type="number" value={c.descuentoValor} onChange={(e) => update(i, "descuentoValor", e.target.value)} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                )}
              </div>
              <div className="flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Cantidad</label>
                <div className="border border-slate-200 bg-slate-50 rounded-md px-2 py-1.5 text-xs text-slate-700 font-medium whitespace-nowrap">{item.cantidad} {item.unidad}</div>
              </div>
              <div className="col-span-2 flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Valor después de descuento</label>
                <div data-testid={`valor-desc-${i}`} className="border border-slate-200 bg-slate-50 rounded-md px-2 py-1.5 text-xs text-slate-700 font-medium">{(parseFloat(c.precioUnitario) || 0) > 0 ? `${c.moneda && c.moneda !== "COP" ? c.moneda + " " : "$ "}${fmtNum(precioFinalEfectivo(c))}` : "—"}</div>
              </div>
              <div className="col-span-2 flex flex-col gap-0.5">
                <label className="text-[10px] text-slate-400">Total ítem ({item.cantidad} × valor)</label>
                <div data-testid={`total-item-${i}`} className="border border-slate-200 bg-slate-50 rounded-md px-2 py-1.5 text-xs text-slate-700 font-medium">{(parseFloat(c.precioUnitario) || 0) > 0 || c.sinCosto ? fmt(sinIva ? d.subtotal : d.total) : "—"}</div>
              </div>
            </div>

            {sinIva && !compacto && <div className="text-[11px] text-slate-400">El AIU de este proveedor se digita en el panel «Costos indirectos (AIU) por ítem y por proveedor», más abajo.</div>}

            {sinIva && compacto && (
              <div className="grid grid-cols-3 gap-2">
                <div className="flex flex-col gap-0.5">
                  <label className="text-[10px] text-slate-400">Admón. % (este proveedor)</label>
                  <input type="number" min="0" max="100" step="0.1" value={c.aiu?.administracionPct ?? ""} onChange={(e) => update(i, "aiu", { ...(c.aiu || {}), administracionPct: pctValido(e.target.value) })} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                </div>
                <div className="flex flex-col gap-0.5">
                  <label className="text-[10px] text-slate-400">Utilidad %</label>
                  <input type="number" min="0" max="100" step="0.1" value={c.aiu?.utilidadPct ?? ""} onChange={(e) => update(i, "aiu", { ...(c.aiu || {}), utilidadPct: pctValido(e.target.value) })} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                </div>
                <div className="flex flex-col gap-0.5">
                  <label className="text-[10px] text-slate-400">Imprevistos %</label>
                  <input type="number" min="0" max="100" step="0.1" value={c.aiu?.imprevistosPct ?? ""} onChange={(e) => update(i, "aiu", { ...(c.aiu || {}), imprevistosPct: pctValido(e.target.value) })} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
                </div>
              </div>
            )}

            {(c.proveedorId || (c.proveedorNombre || "").trim()) && c.precioUnitario && (() => {
              const aiuC = compacto ? (c.aiu || {}) : aiuDe(c);
              const totalCotizacion = sinIva ? aiuYIvaServicio(d.subtotal, { aiu: aiuC, proveedorSinIva: c.proveedorSinIva }, item.aiu?.sinIva ? { sinIva: true } : {}).total : d.total;
              return <PlanPagoCotizacion servicio={sinIva} etiqueta="+ Definir plan de pagos de este ítem con este proveedor" titulo="Plan de pagos — este ítem con este proveedor" sinPagoUnico={!!c.anticipoObligatorio} pagos={c.pagos} total={totalCotizacion} onChange={(pagos) => update(i, "pagos", pagos)} />;
            })()}

            <div className="flex items-start justify-between gap-3 flex-wrap">
              <div className="space-y-0.5">
                <AdjuntarArchivo small nombre={c.archivoNombre} label="Adjuntar cotización (PDF/foto)" onSeleccionar={(n) => update(i, "archivoNombre", n)} />
                {(c.proveedorId || (c.proveedorNombre || "").trim()) && c.precioUnitario && !c.archivoNombre && <div className="text-[10px] text-rose-600 font-medium">Falta el archivo de la cotización — es obligatorio para guardarla</div>}
              </div>
              {(c.proveedorId || c.proveedorNombre) && c.precioUnitario && (() => {
                const factor = parseFloat(c.factorConversion) || 1;
                const precioPorUnidad = precioEquivalente(c);
                const aiuC = compacto ? (c.aiu || {}) : aiuDe(c);
                const rAiu = aiuYIvaServicio(d.subtotal, { aiu: aiuC, proveedorSinIva: c.proveedorSinIva }, item.aiu?.sinIva ? { sinIva: true } : {});
                const admC = rAiu.adm, utilC = rAiu.util, imprevC = rAiu.imprev, ivaUtilC = rAiu.iva;
                const totalConAiu = rAiu.total;
                return (
                  <div className="bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2 text-xs text-slate-600 space-y-0.5">
                    {factor !== 1 && <div>1 {c.unidadCotizada} = {factor} {item.unidad} → {fmt(precioFinalEfectivo(c) * (c.moneda && c.moneda !== "COP" ? (parseFloat(c.tasaCambio) || 1) : 1))} ÷ {factor} = <b>{fmt(precioPorUnidad)}</b> por {item.unidad}</div>}
                    <div>{item.cantidad} {item.unidad} × {fmt(precioPorUnidad)} = Costo Directo <b>{fmt(d.subtotal)}</b></div>
                    {!sinIva && !c.proveedorSinIva && <div>+ IVA {c.ivaPct}%: <b>{fmt(d.iva)}</b></div>}
                    {c.proveedorSinIva && <div>IVA: <b>no aplica</b> (el proveedor no tiene IVA)</div>}
                    {sinIva && (admC > 0 || utilC > 0 || imprevC > 0 || ivaUtilC > 0) && <div>+ {rAiu.sinAiu ? "IVA 19% (sin AIU)" : "AIU"}: <b>{fmt(admC + utilC + imprevC + ivaUtilC)}</b></div>}
                    <div className="text-emerald-700 font-semibold text-sm pt-0.5 border-t border-emerald-200 mt-1">= Total: {fmt(sinIva ? totalConAiu : d.total)}</div>
                  </div>
                );
              })()}
            </div>
          </div>
        );})}
        {!cots.length && <div className="text-[11px] text-slate-400">Sin cotizaciones aún. Usa "+ Cotización" para agregar hasta 3.</div>}
      </div>
      {cots.some((c) => c.precioUnitario && !(c.proveedorId || (c.proveedorNombre || "").trim())) && (
        <div className="text-[11px] text-rose-600 mt-2">⚠ Toda cotización debe tener el nombre del proveedor — las filas sin proveedor no se guardan.</div>
      )}
      {(() => {
        const validas = cots.filter((c) => (c.proveedorId || c.proveedorNombre) && c.precioUnitario);
        if (validas.length !== 1 || esCotizacionGeneral(validas[0])) return null;
        return (
          <div className="mt-2 bg-amber-50 border border-amber-200 rounded-lg p-2.5">
            <label className="text-[11px] font-medium text-amber-700">Solo hay una cotización para este ítem — explica por qué (obligatorio)</label>
            <textarea value={validas[0].justificacionUnico || ""} onChange={(e) => update(cots.indexOf(validas[0]), "justificacionUnico", e.target.value)} rows={2} className="w-full mt-1 border border-amber-200 rounded-md px-2 py-1.5 text-xs resize-none bg-white" placeholder="Ej. proveedor único en la zona, marca exclusiva, urgencia..." />
          </div>
        );
      })()}
      <div className="text-[11px] text-slate-400 mt-1">Factor = a cuántas {item.unidad} equivale 1 unidad cotizada por el proveedor. El total se calcula con el valor después de descuento.</div>
      {!registro ? (
        <div className="flex items-center gap-2 mt-2">
          <button onClick={() => guardar()} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium">Guardar cotizaciones</button>
          {guardadoMsg && <span className="text-[11px] text-emerald-600 flex items-center gap-1"><CheckCircle2 size={12} /> Cotizaciones guardadas correctamente</span>}
        </div>
      ) : <div className="text-[11px] text-slate-400 mt-2">Lo que escribes se va guardando solo. El botón «Guardar cotizaciones» de abajo revisa que todo esté completo.</div>}
    </div>
  );
}

function BotonGuardarCotizaciones({ onClick, ocupado }) {
  return (
    <div className="flex items-center gap-3 pt-1">
      <button onClick={onClick} disabled={ocupado} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-50">{ocupado ? "Guardando..." : "Guardar cotizaciones"}</button>
      <span className="text-[11px] text-slate-400">Guarda y revisa todos los ítems a la vez.</span>
    </div>
  );
}

// ¿hay algún proveedor que cotizó TODOS los ítems? (entonces tiene sentido el cuadro comparativo general)
function claveProveedorCot(c) { return c.proveedorId || (c.proveedorNombre || "").trim().toLowerCase(); }
function hayProveedorQueCubreTodos(items) {
  if (!items.length || items.some((i) => !(i.cotizaciones || []).length)) return false;
  const conjuntos = items.map((i) => new Set((i.cotizaciones || []).map(claveProveedorCot).filter(Boolean)));
  return [...conjuntos[0]].some((k) => conjuntos.every((cj) => cj.has(k)));
}
// ¿la elección de TODOS los ítems es la recomendada del cuadro general? (misma cuenta que ComparativoGeneral) En ese caso no hay nada que
// justificar, aunque en algún ítem suelto el mejor puntaje sea de otro proveedor
function eligioRecomendadaGeneral(items, sinIva) {
  if (items.length < 2 || !hayProveedorQueCubreTodos(items)) return false;
  const grupos = {};
  items.forEach((it) => {
    const scores = calcularScores(it.cotizaciones, it.cantidad, sinIva, it.aiu);
    it.cotizaciones.forEach((c, ci) => {
      const k = claveProveedorCot(c); if (!k) return;
      const g = grupos[k] || (grupos[k] = { filas: {}, suma: 0 });
      if (!(it.id in g.filas)) { g.filas[it.id] = ci; g.suma += scores[ci].score; }
    });
  });
  const mejor = Object.values(grupos).filter((g) => Object.keys(g.filas).length === items.length).reduce((b, g) => (!b || g.suma > b.suma ? g : b), null);
  return !!mejor && items.every((it) => it.cotizacionSeleccionada === mejor.filas[it.id]);
}
// CUADRO COMPARATIVO GENERAL: una fila por proveedor con el total de TODOS los ítems que cotizó; al elegirlo se selecciona en todos a la vez
function ComparativoGeneral({ items, proveedores, sinIva, ocultarAiu, soloLectura, onSeleccionarGeneral }) {
  const conCot = items.filter((i) => (i.cotizaciones || []).length > 0);
  const [pendiente, setPendiente] = useState(null);
  const [obs, setObs] = useState("");
  const nombreProv = (c) => proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "—";
  const scoredPor = Object.fromEntries(conCot.map((it) => [it.id, calcularScores(it.cotizaciones, it.cantidad, sinIva, it.aiu)]));
  const grupos = {};
  conCot.forEach((it) => it.cotizaciones.forEach((c, ci) => {
    const k = claveProveedorCot(c); if (!k) return;
    const g = grupos[k] || (grupos[k] = { k, nombre: nombreProv(c), filas: [] });
    if (!g.filas.some((f) => f.it.id === it.id)) g.filas.push({ it, ci, row: scoredPor[it.id][ci] });
  }));
  const valorFila = (f) => (sinIva ? (ocultarAiu ? f.row.subtotal : (f.row.totalConAiu ?? f.row.subtotal)) : f.row.total);
  const lista = Object.values(grupos).map((g) => ({
    ...g,
    directo: g.filas.reduce((a, f) => a + (f.row.subtotal || 0), 0),
    total: g.filas.reduce((a, f) => a + valorFila(f), 0),
    score: g.filas.reduce((a, f) => a + f.row.score, 0) / g.filas.length,
    cubreTodos: g.filas.length === items.length,
    sinCotizar: items.filter((i) => !g.filas.some((f) => f.it.id === i.id)),
    entrega: Math.max(...g.filas.map((f) => parseFloat(f.row.diasEntrega) || 0)),
  }));
  const candidatas = lista.filter((g) => g.cubreTodos);
  const recomendada = (candidatas.length ? candidatas : lista).reduce((b, g) => (!b || g.score > b.score ? g : b), null);
  const elegida = (g) => g.filas.length > 0 && g.filas.every((f) => f.it.cotizacionSeleccionada === f.ci);
  const algunaElegida = lista.some(elegida);
  const asignar = (g, texto) => onSeleccionarGeneral(g.filas.map((f) => ({ itemId: f.it.id, idx: f.ci })), texto);
  const clickElegir = (g) => { if (soloLectura) return; if (recomendada && g.k === recomendada.k) { asignar(g, JUSTIFICACION_RECOMENDADA_GENERAL); setPendiente(null); return; } setPendiente(g.k); setObs(""); };
  const gPend = pendiente ? lista.find((g) => g.k === pendiente) : null;
  return (
    <div className="border border-slate-200 rounded-lg overflow-hidden">
      <div className="px-3 py-2 bg-slate-50 text-sm font-medium text-slate-700">Cuadro comparativo general — todos los ítems ({items.length})</div>
      <table className="w-full text-xs">
        <thead className="bg-white text-slate-500 border-b border-slate-100"><tr><th className="text-left px-3 py-2">Proveedor</th><th className="text-right px-3 py-2">Ítems que cotizó</th><th className="text-right px-3 py-2">{sinIva ? "Costo Directo" : "Subtotal"}</th><th className="text-right px-3 py-2">{sinIva && !ocultarAiu ? "Total c/AIU" : "Total"}</th><th className="text-right px-3 py-2">Entrega</th><th className="text-right px-3 py-2">Score</th><th className="px-3 py-2"></th></tr></thead>
        <tbody>
          {lista.map((g) => {
            const sel = algunaElegida ? elegida(g) : (recomendada && g.k === recomendada.k);
            return (
              <tr key={g.k} className={`border-t border-slate-100 ${sel ? "bg-emerald-50/60" : ""}`}>
                <td className="px-3 py-2 font-medium text-slate-700">{g.nombre}{recomendada && g.k === recomendada.k && <span className="ml-1.5 text-[10px] text-emerald-700">★ recomendada</span>}{g.filas.every((f) => f.row.proveedorSinIva) && <EtiquetaSinIva />}</td>
                <td className="px-3 py-2 text-right">{g.filas.length} de {items.length}{g.sinCotizar.length > 0 && <div className="text-[10px] text-amber-600">sin cotizar: {g.sinCotizar.map((i) => items.findIndex((x) => x.id === i.id) + 1).join(", ")}</div>}</td>
                <td className="px-3 py-2 text-right">{fmt(g.directo)}</td>
                <td className="px-3 py-2 text-right font-medium">{fmt(g.total)}</td>
                <td className="px-3 py-2 text-right">{g.entrega ? `${g.entrega} días` : "días"}</td>
                <td className="px-3 py-2 text-right">{(g.score * 100).toFixed(0)}%</td>
                <td className="px-3 py-2 text-right">{soloLectura ? (elegida(g) && <Badge tone="green">Seleccionada</Badge>) : (elegida(g) ? <Badge tone="green">Seleccionada</Badge> : <button type="button" onClick={() => clickElegir(g)} className="text-[11px] border border-slate-200 rounded-md px-2 py-1 hover:bg-slate-50">Elegir para todos</button>)}</td>
              </tr>
            );
          })}
        </tbody>
      </table>
      {gPend && (
        <div className="px-3 py-2 border-t border-amber-200 bg-amber-50">
          <div className="text-[11px] font-medium text-amber-700 mb-1">Elegiste a {gPend.nombre}, que no es la recomendada: explica por qué (una sola vez, vale para todos sus ítems)</div>
          <textarea value={obs} onChange={(e) => setObs(e.target.value)} rows={2} className="w-full border border-amber-200 rounded-md px-2 py-1.5 text-xs resize-none bg-white" />
          <div className="flex gap-2 mt-1.5">
            <button type="button" disabled={!obs.trim()} onClick={() => { asignar(gPend, obs.trim()); setPendiente(null); }} className="text-xs bg-indigo-600 text-white px-3 py-1 rounded-md font-medium disabled:opacity-40">Confirmar selección</button>
            <button type="button" onClick={() => setPendiente(null)} className="text-xs text-slate-500">Cancelar</button>
          </div>
        </div>
      )}
      {(() => {
        const elegidoG = lista.find(elegida);
        if (!elegidoG || !recomendada || elegidoG.k === recomendada.k || gPend) return null;
        const obsG = elegidoG.filas.map((f) => f.it.observacionSeleccion).find((o) => String(o || "").trim());
        return (
          <div className="px-3 py-2 border-t border-amber-200 bg-amber-50 text-[11px] text-amber-700 flex items-center justify-between gap-2 flex-wrap">
            <span>⚠ Se eligió a <b>{elegidoG.nombre}</b>, que <b>no es la recomendada por el sistema</b>. {obsG ? <>Justificación: <i>"{obsG}"</i></> : "No tiene justificación registrada."}</span>
            {!soloLectura && !obsG && <button type="button" onClick={() => { setPendiente(elegidoG.k); setObs(""); }} className="text-indigo-600 font-medium underline">Escribir la justificación</button>}
          </div>
        );
      })()}
      {lista.length > 0 && (() => {
        // valor unitario FINAL (con descuento) que cada proveedor ofreció por cada ítem; en verde el más bajo (solo entre cotizaciones en COP)
        const unitario = (g, it) => { const f = g.filas.find((x) => x.it.id === it.id); return f ? it.cotizaciones[f.ci] : null; };
        const textoUnit = (c) => (c.moneda && c.moneda !== "COP" ? `${c.moneda} ${fmtNum(precioFinalEfectivo(c))}` : fmt(precioFinalEfectivo(c)));
        return (
          <div className="border-t border-slate-100">
            <div className="px-3 py-1.5 text-[11px] font-medium text-slate-600 bg-slate-50">Valor unitario por ítem (precio final por unidad)</div>
            <div className="overflow-x-auto">
              <table className="w-full text-xs">
                <thead className="text-slate-500 border-b border-slate-100"><tr><th className="text-left px-3 py-2">Ítem</th><th className="text-right px-3 py-2">Cant.</th>{lista.map((g) => <th key={g.k} className="text-right px-3 py-2">{g.nombre}</th>)}</tr></thead>
                <tbody>{items.map((it, n) => {
                  const celdas = lista.map((g) => unitario(g, it));
                  const cop = celdas.filter((c) => c && (!c.moneda || c.moneda === "COP")).map(precioFinalEfectivo);
                  const minimo = cop.length > 1 ? Math.min(...cop) : null;
                  return (
                    <tr key={it.id} className="border-t border-slate-100">
                      <td className="px-3 py-2 text-slate-700">{n + 1}. {it.nombre}</td>
                      <td className="px-3 py-2 text-right text-slate-500 whitespace-nowrap">{it.cantidad} {it.unidad}</td>
                      {celdas.map((c, i) => <td key={i} className={`px-3 py-2 text-right whitespace-nowrap ${c && minimo !== null && (!c.moneda || c.moneda === "COP") && precioFinalEfectivo(c) === minimo ? "text-emerald-700 font-semibold" : "text-slate-700"}`}>{c ? textoUnit(c) : <span className="text-slate-300">—</span>}</td>)}
                    </tr>
                  );
                })}</tbody>
              </table>
            </div>
          </div>
        );
      })()}
      <div className="px-3 py-1.5 text-[10px] text-slate-400 border-t border-slate-100">El puntaje general es el promedio del puntaje de cada ítem. Para elegir proveedores distintos por ítem usa «Cuadro comparativo por ítems».</div>
    </div>
  );
}

function ComparativoTabla({ item, numero, proveedores, onSeleccionar, seleccionada, soloLectura, sinIva, tinte, ocultarAiu, abierto = true, onToggle, motivoComun = "" }) {
  const scored = calcularScores(item.cotizaciones, item.cantidad, sinIva, item.aiu);
  const bestIdx = mejorCotizacionIdx(item.cotizaciones, item.cantidad, sinIva, item.aiu);
  const elegidaIdx = seleccionada ?? bestIdx;
  const elegida = scored[elegidaIdx];
  const [pendienteIdx, setPendienteIdx] = useState(null);
  const [obsTemp, setObsTemp] = useState("");
  const nombreProv = (c) => proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "—";
  const tieneAiu = (aiu) => !!aiu && (parseFloat(aiu.administracionPct) || parseFloat(aiu.utilidadPct) || parseFloat(aiu.imprevistosPct));
  // de dónde sale el AIU que se está aplicando: de esta cotización puntual, o del ítem en general (respaldo)
  const origenAiu = (c) => (tieneAiu(c.aiu) ? "cotizacion" : tieneAiu(item.aiu) ? "item" : null);
  const aiuAplicado = (c) => (tieneAiu(c.aiu) ? c.aiu : item.aiu || {});
  const detalleAiu = (c) => { const a = aiuAplicado(c); return `Admón. ${a.administracionPct || 0}% · Utilidad ${a.utilidadPct || 0}% · Imprevistos ${a.imprevistosPct || 0}%`; };
  // total incluyendo el AIU propio de esa cotización (cada proveedor puede tener % distintos); si la
  // cotización no tiene AIU puesto, usa el del ítem como respaldo — igual que en el cálculo real
  const totalConAiu = (c) => {
    return aiuYIvaServicio(c.subtotal, c, item.aiu).total;
  };

  const clickElegir = (i) => {
    if (soloLectura) return;
    if (i === bestIdx) { onSeleccionar(item.id, i, ""); setPendienteIdx(null); return; }
    setPendienteIdx(i); setObsTemp(item.observacionSeleccion || "");
  };
  const confirmarNoSugerido = () => { if (!obsTemp.trim()) return; onSeleccionar(item.id, pendienteIdx, obsTemp.trim()); setPendienteIdx(null); };

  return (
    <div className={`border ${tinte?.borde || "border-slate-200"} rounded-lg overflow-hidden`}>
      <div className={`px-3 py-2 ${tinte?.fondo || "bg-slate-50"} text-sm font-medium text-slate-700 flex items-center justify-between gap-2`}>
        <button type="button" onClick={onToggle} aria-expanded={abierto} className="flex items-center gap-2 text-left min-w-0">
          {onToggle && <ChevronRight size={16} className={`shrink-0 text-slate-400 transition-transform ${abierto ? "rotate-90" : ""}`} />}
          <span className="truncate">{numero ? `${numero}. ` : ""}{item.nombre} — {item.cantidad} {item.unidad}</span>
        </button>
        <span className="flex items-center gap-2 shrink-0 text-xs font-normal text-slate-500">
          {!abierto && elegida && <span>{nombreProv(elegida)} · {fmt(sinIva ? (ocultarAiu ? elegida.subtotal : totalConAiu(elegida)) : elegida.total)}</span>}
          {soloLectura && <span className="text-[11px] text-slate-400 flex items-center gap-1"><Lock size={11} /> Bloqueado (orden ya generada)</span>}
        </span>
      </div>
      <div className={abierto ? "" : "hidden"}>
      <table className="w-full text-xs">
        <thead className="bg-white text-slate-500 border-b border-slate-100"><tr><th className="text-left px-3 py-2">Proveedor</th><th className="text-right px-3 py-2">Precio inicial</th><th className="text-right px-3 py-2">Descuento</th><th className="text-right px-3 py-2">Precio final</th><th className="text-right px-3 py-2">Cant.</th><th className="text-right px-3 py-2">{sinIva ? "Costo Directo" : "Total (COP)"}</th>{sinIva && !ocultarAiu && <th className="text-right px-3 py-2">Total c/AIU</th>}<th className="text-right px-3 py-2">Entrega</th><th className="text-right px-3 py-2">Score</th><th className="px-3 py-2"></th></tr></thead>
        <tbody>{scored.map((c, i) => (
          <tr key={i} className={`border-t border-slate-100 ${i === bestIdx ? "bg-emerald-50/60" : ""}`}>
            <td className="px-3 py-2 font-medium text-slate-700 flex items-center gap-1">{i === bestIdx && <Award size={13} className="text-emerald-600" />} {nombreProv(c)} {c.proveedorSinIva && <EtiquetaSinIva />} {c.anticipoObligatorio && <span title="Este proveedor exige el pago antes de despachar: se paga el valor final negociado completo" className="text-amber-600"><Timer size={13} /></span>} {c.archivoNombre && <EnlacePrivado path={c.archivoNombre} className="text-slate-400 hover:text-indigo-600" title="Ver cotización adjunta"><Paperclip size={11} /></EnlacePrivado>}</td>
            <td className="px-3 py-2 text-right">{c.precioUnitario ? `${c.moneda && c.moneda !== "COP" ? c.moneda + " " : ""}${fmtNum(c.precioUnitario)}` : "—"}</td>
            <td className="px-3 py-2 text-right">{c.descuentoValor ? (c.descuentoTipo === "valor" ? `-${fmtNum(c.descuentoValor)}` : `-${c.descuentoValor}%`) : "—"}</td>
            <td className="px-3 py-2 text-right">{c.moneda && c.moneda !== "COP" ? `${c.moneda} ${fmtNum(precioFinalEfectivo(c))}` : fmt(precioFinalEfectivo(c))}</td>
            <td className="px-3 py-2 text-right text-slate-400">× {item.cantidad}</td>
            <td className="px-3 py-2 text-right font-medium">{fmt(sinIva ? c.subtotal : c.total)}</td>
            {sinIva && !ocultarAiu && (
              <td className="px-3 py-2 text-right">
                <div className="font-semibold text-slate-700">{fmt(totalConAiu(c))}</div>
                {origenAiu(c) && (
                  <div title={detalleAiu(c)} className={`inline-block mt-0.5 text-[9px] px-1.5 py-0.5 rounded-full font-medium cursor-help ${origenAiu(c) === "cotizacion" ? "bg-indigo-100 text-indigo-700" : "bg-slate-100 text-slate-500"}`}>
                    AIU de {origenAiu(c) === "cotizacion" ? "esta cotización" : "el ítem"}
                  </div>
                )}
              </td>
            )}
            <td className="px-3 py-2 text-right">{c.diasEntrega} días</td>
            <td className="px-3 py-2 text-right font-medium">{(c.score * 100).toFixed(0)}%</td>
            <td className="px-3 py-2 text-right"><button disabled={soloLectura} onClick={() => clickElegir(i)} className={`text-[11px] px-2 py-1 rounded-md border font-medium disabled:opacity-40 ${elegidaIdx === i ? "bg-indigo-600 text-white border-indigo-600" : "border-slate-200 text-slate-600"}`}>{elegidaIdx === i ? "Seleccionada" : "Elegir"}</button></td>
          </tr>
        ))}</tbody>
      </table>
      {pendienteIdx !== null && (
        <div className="px-3 py-2 bg-amber-50 border-t border-amber-200">
          <div className="text-[11px] text-amber-700 mb-1 flex items-center gap-1"><ShieldCheck size={12} /> Estás eligiendo un proveedor distinto al sugerido por el sistema. Justifica esta decisión (obligatorio):</div>
          <textarea value={obsTemp} onChange={(e) => setObsTemp(e.target.value)} rows={2} className="w-full border border-amber-300 rounded-md px-2 py-1.5 text-xs resize-none" placeholder="Ej. mejor plazo de pago, relación histórica con el proveedor, disponibilidad inmediata..." />
          <div className="flex gap-2 justify-end mt-1">
            <button onClick={() => setPendienteIdx(null)} className="text-[11px] text-slate-500">Cancelar</button>
            <button onClick={confirmarNoSugerido} disabled={!obsTemp.trim()} className="text-[11px] bg-amber-600 text-white px-2 py-1 rounded-md disabled:opacity-40">Confirmar selección</button>
          </div>
        </div>
      )}
      {elegida && (
        <div className="px-3 py-2 bg-slate-50 border-t border-slate-100 text-xs text-slate-600 flex justify-end gap-4">
          {sinIva && ocultarAiu ? <span>Costo Directo: <b>{fmt(elegida.subtotal)}</b></span> : sinIva ? <><span>Costo Directo: <b>{fmt(elegida.subtotal)}</b></span><span>Total con AIU: <b>{fmt(totalConAiu(elegida))}</b> {origenAiu(elegida) && <span className="text-[10px] text-slate-400">({detalleAiu(elegida)} — de {origenAiu(elegida) === "cotizacion" ? "esta cotización" : "el ítem"})</span>}</span></> : (<><span>Subtotal: <b>{fmt(elegida.subtotal)}</b></span><span>IVA: <b>{fmt(elegida.iva)}</b></span><span>Total: <b>{fmt(elegida.total)}</b></span></>)}
        </div>
      )}
      {elegida?.pagos && !elegida.anticipoObligatorio && (
        <div className="px-3 py-2 border-t border-slate-100 text-[11px] text-slate-600 bg-indigo-50/30">
          <span className="font-medium">Plan de pagos propio de {nombreProv(elegida)}: </span>
          {elegida.pagos.tipoPago === "contado"
            ? `Pago único ${fmt(elegida.pagos.pagoUnico?.valor)} — ${elegida.pagos.pagoUnico?.fecha || "sin fecha"}`
            : `Anticipo ${fmt(elegida.pagos.anticipo?.valor)} (${elegida.pagos.anticipo?.fecha || "sin fecha"})${elegida.pagos.intermedio?.activo ? `, Intermedio ${fmt(elegida.pagos.intermedio.valor)} (${elegida.pagos.intermedio.fecha || "sin fecha"})` : ""}, Final ${fmt(elegida.pagos.final?.valor)} (${elegida.pagos.final?.fecha || "sin fecha"})`}
        </div>
      )}
      {item.cotizaciones.length === 1 && item.cotizaciones[0].justificacionUnico && (item.cotizaciones[0].justificacionUnico || "").trim() !== motivoComun && <div className="px-3 py-2 border-t border-slate-100 text-[11px] text-slate-600 bg-slate-50">Cotización única — motivo: "{item.cotizaciones[0].justificacionUnico}"</div>}
      {item.observacionSeleccion && <div className="px-3 py-2 border-t border-slate-100 text-[11px] text-amber-700 italic bg-amber-50/50">Justificación de selección no sugerida: "{item.observacionSeleccion}"</div>}
      {seleccionada !== null && seleccionada !== undefined && seleccionada !== bestIdx && !item.observacionSeleccion && pendienteIdx === null && (
        <div className="px-3 py-2 border-t border-amber-200 bg-amber-50 text-[11px] text-amber-700 flex items-center justify-between gap-2 flex-wrap">
          <span>⚠ Se eligió un proveedor que <b>no es el recomendado por el sistema</b> y no tiene justificación.</span>
          {!soloLectura && <button type="button" onClick={() => { setPendienteIdx(seleccionada); setObsTemp(""); }} className="text-indigo-600 font-medium underline">Escribir la justificación</button>}
        </div>
      )}
      </div>
    </div>
  );
}

// Una fila de la tabla de AIU: los tres porcentajes de UN proveedor para UN ítem. Lo que se escribe queda en una copia
// local (para que el campo no "se coma" lo digitado mientras la solicitud se guarda) y se guarda solo, medio segundo
// después de dejar de escribir, al salir del campo o al cerrar la pantalla. El total de la fila se recalcula al escribir.
const CAMPOS_AIU = ["administracionPct", "utilidadPct", "imprevistosPct"];
// subtotalSinIva: la parte del costo directo cotizada con el proveedor marcado «sin IVA» (en un AIU general puede ser solo de algunos ítems)
function AiuFilaProveedor({ nombre, subtotal, subtotalSinIva = 0, aiuGuardado, aiuItem, usaDelItem, aplicada, eligio, editable, onCommit, onReplicar }) {
  const g = aiuGuardado || {};
  const desdeGuardado = () => ({ administracionPct: g.administracionPct ?? "", utilidadPct: g.utilidadPct ?? "", imprevistosPct: g.imprevistosPct ?? "" });
  const [loc, setLoc] = useState(desdeGuardado);
  const locRef = useRef(loc); locRef.current = loc;
  const sucio = useRef(false);
  const timer = useRef(null);
  const onCommitRef = useRef(onCommit); onCommitRef.current = onCommit;
  const claveGuardado = CAMPOS_AIU.map((k) => g[k] ?? "").join("|");
  // se sincroniza con lo guardado, salvo mientras se está escribiendo
  useEffect(() => {
    const coincide = CAMPOS_AIU.every((k) => String(locRef.current[k] ?? "") === String(g[k] ?? ""));
    if (coincide) sucio.current = false;
    else if (!sucio.current) setLoc(desdeGuardado());
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [claveGuardado]);
  const guardar = () => { clearTimeout(timer.current); if (sucio.current) onCommitRef.current(locRef.current); };
  const cambiar = (campo, v) => {
    const nuevo = { ...locRef.current, [campo]: pctValido(v) };
    locRef.current = nuevo; setLoc(nuevo); sucio.current = true;
    clearTimeout(timer.current); timer.current = setTimeout(guardar, 600);
  };
  // si se sale de la pantalla con algo por guardar, se guarda
  useEffect(() => () => { clearTimeout(timer.current); if (sucio.current) onCommitRef.current(locRef.current); }, []);

  const mostrado = editable ? loc : (tieneAiuValores(g) ? g : (aiuItem || {}));
  const ivaUtil = aiuYIvaServicio(subtotal - subtotalSinIva, { aiu: loc }, aiuItem).iva;
  const total = totalConAiuCotizacion({ subtotal }, { aiu: loc, proveedorSinIva: true }, aiuItem) + ivaUtil;
  const celda = (campo) => (
    <td className="py-1.5 px-2 text-right">
      {editable
        ? <input type="number" min="0" max="100" step="0.1" inputMode="decimal" aria-label={`${campo} de ${nombre}`} value={loc[campo]} placeholder={usaDelItem && aiuItem?.[campo] ? String(aiuItem[campo]) : "obligatorio"} onChange={(e) => cambiar(campo, e.target.value)} onBlur={guardar} className="w-16 border border-slate-200 rounded-md px-1.5 py-1 text-xs text-right" />
        : (mostrado[campo] || 0)}
    </td>
  );
  return (
    <tr className={`border-t border-slate-100 ${aplicada ? "bg-emerald-50/60" : ""}`}>
      <td className="py-1.5 px-2 font-medium text-slate-700">{nombre}{usaDelItem && <span className="ml-1 text-[10px] text-slate-400 font-normal">(AIU general del ítem)</span>}{subtotal > 0 && subtotalSinIva >= subtotal && <EtiquetaSinIva />}</td>
      <td className="py-1.5 px-2 text-right">{fmt(subtotal)}</td>
      {celda("administracionPct")}{celda("utilidadPct")}{celda("imprevistosPct")}
      <td className="py-1.5 px-2 text-right">{fmt(ivaUtil)}</td>
      <td className="py-1.5 px-2 text-right font-medium">{fmt(total)}</td>
      <td className="py-1.5 px-2 text-right">
        {aplicada && <Badge tone="green">{eligio ? "Seleccionada" : "Recomendada"}</Badge>}
        {editable && onReplicar && aiuCompleto(loc) && <button type="button" onClick={() => { guardar(); onReplicar(loc); }} className="ml-1 text-[11px] text-indigo-600 hover:underline whitespace-nowrap">Usar en todos los ítems</button>}
      </td>
    </tr>
  );
}

// Panel de los costos indirectos (AIU). El AIU es POR ÍTEM Y POR PROVEEDOR: cada cotización lleva sus propios
// porcentajes (Administración, Utilidad e Imprevistos) y aquí es donde Compras los digita, ítem por ítem. Para el valor
// de la solicitud se usa el de la cotización seleccionada de cada ítem — o, mientras Compras no haya elegido, el de la
// recomendada. Los demás roles lo ven en solo lectura. Solo aplica a órdenes de servicio/trabajo.
function AiuEditor({ solicitud, onGuardarItems, editable, proveedores = [], abierto, onToggle }) {
  const ab = useAbiertosItems(solicitud.items);
  const d = desgloseSolicitud(solicitud);
  const itemsRef = useRef(solicitud.items); itemsRef.current = solicitud.items;
  const guardarRef = useRef(onGuardarItems); guardarRef.current = onGuardarItems;
  const nombreProv = (c) => proveedores.find((pv) => pv.id === c.proveedorId)?.nombre || c.proveedorNombre || "Proveedor";
  // guarda el AIU de UNA cotización de UN ítem, partiendo de lo último que hay guardado
  // un proveedor que cotiza varios ítems (con una cotización general o ítem por ítem) → su AIU se define una sola vez para todos sus ítems
  const claveGeneral = (c) => (c.proveedorId || (c.proveedorNombre || "").trim().toLowerCase() || null);
  const gruposGenerales = (() => {
    const m = {};
    solicitud.items.forEach((it) => (it.cotizaciones || []).forEach((c, ci) => { const k = claveGeneral(c); if (!k) return; (m[k] = m[k] || []).push({ it, c, ci }); }));
    return Object.entries(m).filter(([, l]) => new Set(l.map((x) => x.it.id)).size > 1).map(([k, l]) => ({ k, miembros: l }));
  })();
  // copia el AIU de un proveedor a sus cotizaciones en todos los demás ítems (cuando cada ítem se cotizó por separado)
  const replicarAiuProveedor = (cRef, aiu) => guardarRef.current?.(itemsRef.current.map((it) => ({ ...it, cotizaciones: (it.cotizaciones || []).map((c) => (mismoProveedor(c, cRef) && !esGeneral(c) ? { ...c, aiu } : c)) })));
  const esGeneral = (c) => gruposGenerales.some((g) => g.k === claveGeneral(c));
  const guardarAiuGeneral = (k, aiu) => guardarRef.current?.(itemsRef.current.map((it) => ({ ...it, cotizaciones: (it.cotizaciones || []).map((c) => (claveGeneral(c) === k ? { ...c, aiu } : c)) })));
  const guardarAiu = (itemId, cotIdx, aiu) => guardarRef.current?.(itemsRef.current.map((it) => (it.id === itemId ? { ...it, cotizaciones: it.cotizaciones.map((c, i) => (i === cotIdx ? { ...c, aiu } : c)) } : it)));

  return (
    <SeccionColapsable icono={DollarSign} titulo="Costos indirectos (AIU) por ítem y por proveedor" insignia={!editable && <span className="text-[11px] text-slate-400 font-normal">(solo lectura)</span>} descripcion={<>
        El AIU se define por ítem <b>y por proveedor</b>: cada cotización tiene sus propios porcentajes. Para el valor de la solicitud se usa el de la cotización seleccionada de cada ítem — o el de la recomendada mientras Compras no haya elegido. El IVA (19%) se calcula solo sobre la Utilidad.
        {editable ? " Escribe los porcentajes de cada proveedor directamente en la tabla: se guardan solos." : ""}
      </>} resumen={<span>Total {fmt(d.total)}</span>} abierto={abierto} onToggle={onToggle}>
      <div className="space-y-3">
        {gruposGenerales.map((g) => {
          const subtotalGrupo = g.miembros.reduce((a, { it, ci }) => a + (calcularScores(it.cotizaciones, it.cantidad, true, it.aiu)[ci]?.subtotal || 0), 0);
          const subtotalGrupoSinIva = g.miembros.reduce((a, { it, c, ci }) => a + (c.proveedorSinIva ? (calcularScores(it.cotizaciones, it.cantidad, true, it.aiu)[ci]?.subtotal || 0) : 0), 0);
          const primera = g.miembros[0].c;
          const itemsDelGrupo = [...new Set(g.miembros.map((x) => solicitud.items.findIndex((i) => i.id === x.it.id) + 1))].sort((a, b) => a - b);
          return (
            <div key={g.k} className="border border-indigo-200 bg-indigo-50/40 rounded-lg p-3">
              <div className="text-xs font-medium text-indigo-700 mb-1">AIU general — {nombreProv(primera)}, cotiza los ítems {itemsDelGrupo.join(", ")}</div>
              <div className="text-[11px] text-slate-500 mb-2">Es un solo AIU para todos esos ítems: lo que escribas aquí se aplica a cada uno.</div>
              <div className="overflow-x-auto">
                <table className="w-full text-xs">
                  <thead className="text-slate-400 border-b border-slate-200"><tr><th className="text-left py-1 px-2">Proveedor</th><th className="text-right py-1 px-2">Costo directo</th><th className="text-right py-1 px-2">Admón. %</th><th className="text-right py-1 px-2">Utilidad %</th><th className="text-right py-1 px-2">Imprevistos %</th><th className="text-right py-1 px-2">IVA 19%</th><th className="text-right py-1 px-2">Total con AIU + IVA</th><th className="py-1 px-2"></th></tr></thead>
                  <tbody>
                    <AiuFilaProveedor key={g.k} nombre={nombreProv(primera)} subtotal={subtotalGrupo} subtotalSinIva={subtotalGrupoSinIva} aiuGuardado={primera.aiu} aiuItem={null} usaDelItem={false} aplicada={false} eligio={false} editable={editable} onCommit={(aiu) => guardarAiuGeneral(g.k, aiu)} />
                  </tbody>
                </table>
              </div>
            </div>
          );
        })}
        <ControlExpandirTodo n={solicitud.items.length} onTodos={ab.todos} />
        {solicitud.items.map((it, idx) => {
          const cots = it.cotizaciones || [];
          const idxActiva = idxCotizacionActiva(it, true);
          const scored = cots.length ? calcularScores(cots, it.cantidad, true, it.aiu) : [];
          const aiuActivo = idxActiva >= 0 ? (tieneAiuValores(cots[idxActiva]?.aiu) ? cots[idxActiva].aiu : (it.aiu || {})) : {};
          const eligio = it.cotizacionSeleccionada !== null && it.cotizacionSeleccionada !== undefined;
          return (
            <ItemColapsable key={it.id} abierto={ab.abierto(it.id)} onToggle={() => ab.alternar(it.id)} numero={idx + 1} titulo={it.nombre} tinte={tinteItem(idx)}
              resumen={cots.length ? <span>AIU aplicado {aiuActivo.administracionPct || 0} / {aiuActivo.utilidadPct || 0} / {aiuActivo.imprevistosPct || 0} %</span> : <span>Sin cotizaciones</span>}>
              {cots.length === 0 ? (
                <div className="text-[11px] text-slate-400 px-1 py-2">Este ítem todavía no tiene cotizaciones: el AIU se digita por cada proveedor cuando Compras las cargue.</div>
              ) : (
                <div className="overflow-x-auto">
                  <table className="w-full text-xs">
                    <thead className="text-slate-400 border-b border-slate-200">
                      <tr>
                        <th className="text-left py-1 px-2">Proveedor</th>
                        <th className="text-right py-1 px-2">Costo directo</th>
                        <th className="text-right py-1 px-2">Admón. %</th>
                        <th className="text-right py-1 px-2">Utilidad %</th>
                        <th className="text-right py-1 px-2">Imprevistos %</th>
                        <th className="text-right py-1 px-2">IVA 19%</th>
                        <th className="text-right py-1 px-2">Total con AIU + IVA</th>
                        <th className="py-1 px-2"></th>
                      </tr>
                    </thead>
                    <tbody>
                      {cots.map((c, i) => (
                        <AiuFilaProveedor
                          key={c.id || i}
                          nombre={nombreProv(c) + (esGeneral(c) ? " · AIU general" : "")}
                          subtotal={scored[i].subtotal}
                          subtotalSinIva={c.proveedorSinIva ? scored[i].subtotal : 0}
                          aiuGuardado={c.aiu}
                          aiuItem={it.aiu}
                          usaDelItem={!tieneAiuValores(c.aiu) && tieneAiuValores(it.aiu)}
                          aplicada={i === idxActiva}
                          eligio={eligio}
                          editable={editable && !esGeneral(c)}
                          onCommit={(aiu) => guardarAiu(it.id, i, aiu)}
                          onReplicar={solicitud.items.filter((x) => x.id !== it.id && (x.cotizaciones || []).some((o) => mismoProveedor(o, c))).length ? (aiu) => replicarAiuProveedor(c, aiu) : null}
                        />
                      ))}
                    </tbody>
                  </table>
                </div>
              )}
            </ItemColapsable>
          );
        })}
      </div>
      <div className="space-y-0.5 text-xs text-slate-500 max-w-xs">
        <div className="text-[11px] text-slate-400 mb-1">Total de la solicitud (con el AIU aplicado en cada ítem)</div>
        <div className="flex justify-between"><span>Costo Directo</span><span>{fmt(d.costoDirecto)}</span></div>
        <div className="flex justify-between"><span>Administración</span><span>{fmt(d.administracion)}</span></div>
        <div className="flex justify-between"><span>Utilidad</span><span>{fmt(d.utilidad)}</span></div>
        <div className="flex justify-between"><span>Imprevistos</span><span>{fmt(d.imprevistos)}</span></div>
        <div className="flex justify-between"><span>IVA (19%)</span><span>{fmt(d.ivaUtilidad)}</span></div>
        <div className="flex justify-between font-medium text-slate-700 border-t border-slate-100 pt-1 mt-1"><span>Total</span><span>{fmt(d.total)}</span></div>
      </div>
    </SeccionColapsable>
  );
}

function ResumenTotales({ solicitud, abierto, onToggle }) {
  const d = desgloseSolicitud(solicitud);
  // los costos indirectos (AIU) aparecen solo cuando ya hay cotizaciones cargadas
  if (solicitud.tipo === "servicio" && !aiuVisible(solicitud)) {
    return (
      <SeccionColapsable titulo="Totales de la solicitud" resumen={<span>Total {fmt(d.total)}</span>} abierto={abierto} onToggle={onToggle}>
        <div className="flex flex-col items-end gap-1 text-sm max-w-xs ml-auto">
          <div className="flex justify-between w-full"><span className="text-slate-500">Costo Directo</span><span className="text-slate-700">{fmt(d.costoDirecto)}</span></div>
          <div className="text-[11px] text-slate-400 w-full text-right">Los costos indirectos (AIU) se calculan cuando Compras ingrese las cotizaciones.</div>
        </div>
      </SeccionColapsable>
    );
  }
  if (solicitud.tipo === "servicio") {
    return (
      <SeccionColapsable titulo="Totales de la solicitud (Costo Directo + AIU)" resumen={<span>Total {fmt(d.total)}</span>} abierto={abierto} onToggle={onToggle}>
        <div className="flex flex-col items-end gap-1 text-sm max-w-xs ml-auto">
          <div className="flex justify-between w-full"><span className="text-slate-500">Costo Directo</span><span className="text-slate-700">{fmt(d.costoDirecto)}</span></div>
          <div className="flex justify-between w-full"><span className="text-slate-500">Administración ({solicitud.aiu?.administracionPct || 0}%)</span><span className="text-slate-700">{fmt(d.administracion)}</span></div>
          <div className="flex justify-between w-full"><span className="text-slate-500">Utilidad ({solicitud.aiu?.utilidadPct || 0}%)</span><span className="text-slate-700">{fmt(d.utilidad)}</span></div>
          <div className="flex justify-between w-full"><span className="text-slate-500">Imprevistos ({solicitud.aiu?.imprevistosPct || 0}%)</span><span className="text-slate-700">{fmt(d.imprevistos)}</span></div>
          <div className="flex justify-between w-full"><span className="text-slate-500">IVA (19%)</span><span className="text-slate-700">{fmt(d.ivaUtilidad)}</span></div>
          <div className="flex justify-between w-full border-t border-slate-200 pt-1 mt-1"><span className="font-medium text-slate-800">Total solicitud</span><span className="font-semibold text-slate-900">{fmt(d.total)}</span></div>
        </div>
      </SeccionColapsable>
    );
  }
  return (
    <SeccionColapsable titulo="Totales de la solicitud" resumen={<span>Total {fmt(d.total)}</span>} abierto={abierto} onToggle={onToggle}>
      <div className="flex flex-col items-end gap-1 text-sm max-w-xs ml-auto">
        <div className="flex justify-between w-full"><span className="text-slate-500">Subtotal</span><span className="text-slate-700">{fmt(d.subtotal)}</span></div>
        <div className="flex justify-between w-full"><span className="text-slate-500">Total IVA</span><span className="text-slate-700">{fmt(d.iva)}</span></div>
        <div className="flex justify-between w-full border-t border-slate-200 pt-1 mt-1"><span className="font-medium text-slate-800">Total solicitud</span><span className="font-semibold text-slate-900">{fmt(d.total)}</span></div>
      </div>
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   REVISIÓN DE COMPRAS (solo compra) — histórico + aprobar/rechazar/modificar
--------------------------------------------------------- */
function RevisionCompras({ solicitud, historico, setHistorico, currentUser, onCambiarCantidad, onDecision, abierto, onToggle }) {
  const [observacion, setObservacion] = useState("");
  const esCompras = currentUser.rol === "Compras" || currentUser.rol === "Administrador";
  if (solicitud.tipo !== "compra" || solicitud.revisionCompras.estado === "no_aplica") return null;

  if (solicitud.revisionCompras.estado !== "pendiente") {
    return (
      <SeccionColapsable icono={CheckSquare} titulo="Revisión de Compras" abierto={abierto} onToggle={onToggle}>
        <Badge tone={solicitud.revisionCompras.estado === "aprobada" ? "green" : "red"}>{solicitud.revisionCompras.estado === "aprobada" ? "Aprobada" : "Rechazada"} por {solicitud.revisionCompras.usuario} · {solicitud.revisionCompras.fecha}</Badge>
        {solicitud.revisionCompras.observacion && <div className="text-xs text-slate-500 italic mt-2">"{solicitud.revisionCompras.observacion}"</div>}
      </SeccionColapsable>
    );
  }

  if (!esCompras) return (
    <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">Pendiente de revisión por el área de Compras (validación de cantidades e histórico) antes de solicitar cotizaciones.</div>
  );

  return (
    <SeccionColapsable icono={CheckSquare} titulo="Revisión de Compras" descripcion="Solo visible para Compras: histórico de precios y opción de ajustar cantidades antes de continuar." abierto={abierto} onToggle={onToggle}>
      {solicitud.items.map((it, idx) => (
        <div key={it.id} className="border border-slate-200 rounded-lg p-2.5">
          <div className="flex items-center gap-2 mb-1">
            <span className="text-sm font-medium text-slate-700">{it.nombre}</span>
            <input key={it.cantidad} type="number" min="0" step="any" defaultValue={it.cantidad} onBlur={(e) => { if (onCambiarCantidad(it, idx, e.target.value) === false) e.target.value = it.cantidad; }} onKeyDown={(e) => { if (e.key === "Enter") e.currentTarget.blur(); }} aria-label={`Cantidad del ítem ${idx + 1} (revisión)`} className="w-20 border border-slate-200 rounded-md px-2 py-1 text-xs" />
            <span className="text-xs text-slate-400">{it.unidad}</span>
          </div>
          <HistoricoCompras nombreItem={it.nombre} historico={historico} setHistorico={setHistorico} />
        </div>
      ))}
      <div><label className="text-xs font-medium text-slate-500">Observación (obligatoria si rechaza)</label><textarea value={observacion} onChange={(e) => setObservacion(e.target.value)} rows={2} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm resize-none" /></div>
      <div className="flex gap-2 justify-end">
        <button onClick={() => observacion.trim() && onDecision("rechazada", observacion)} className="px-3 py-1.5 rounded-lg text-xs text-rose-600 border border-rose-200">Rechazar</button>
        <button onClick={() => onDecision("aprobada", observacion)} className="px-3 py-1.5 rounded-lg text-xs bg-indigo-600 text-white font-medium">Aprobar y continuar a cotización</button>
      </div>
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   PAGOS: sugeridos por solicitante + confirmados por Dirección Financiera
--------------------------------------------------------- */
/* ---------------------------------------------------------
   PLAN DE PAGOS POR ÍTEM — compras y servicios. Cada ítem tiene su propio
   plan y su propia confirmación (o se confirman todos a la vez). Quién puede
   editar y confirmar lo define el permiso "editar_pagos" (Catálogo → Permisos).
   Si el solicitante sugirió un plan para el ítem, entra como valor inicial.
--------------------------------------------------------- */
function planFaltaFecha(p) {
  return planFaltaFechaPlan(p);
}
// plan con el que arranca un ítem: el oficial si ya existe; si no, lo que sugirió el solicitante (reescalado al
// total actual del ítem, por si cambió con el AIU); si tampoco hay sugerencia, vacío
function planInicialItem(s, it, totalItem) {
  const hayOficial = planTieneValores(it.pagos) || (s.items.length === 1 && planTieneValores(s.pagos));
  // proveedor con pago anticipado obligatorio: el plan lo arma el sistema (en un plan ya confirmado no se toca nada)
  if (exigeAnticipoPago(it) && !planConfirmadoItem(s, it)) return planPagoAnticipado(hayOficial ? planOficialItem(s, it) : planSugeridoItem(s, it), totalItem);
  if (hayOficial) {
    const of = planOficialItem(s, it);
    // el plan quedó armado como anticipo obligatorio pero el proveedor que aplica ya no lo exige (se agregó o eligió otra cotización): el plan vuelve a ser editable
    return of.anticipado && !planConfirmadoItem(s, it) ? { ...of, anticipado: false } : of;
  }
  // plan propio del proveedor que aplica a este ítem (se define en su cotización)
  const cotAct = (it.cotizaciones || [])[idxCotizacionActiva(it, s.tipo === "servicio")];
  if (cotAct && planTieneValores(cotAct.pagos)) return reescalarPlanPago({ ...planPagosVacio(), ...cotAct.pagos }, totalItem);
  const sug = planSugeridoItem(s, it);
  if (planTieneValores(sug)) return reescalarPlanPago(sug, totalItem);
  return planPagosVacio();
}

function ItemPlanPago({ servicio, item, numero, totalItem, planInicial, esSugerido, confirmado, opcional, editable, puedeReabrirPlan, onGuardar, onConfirmar, onEditarDeNuevo, abierto = true, onToggle }) {
  const [pagos, setPagos] = useState(planInicial);
  const editadoLocal = useRef(false);
  const claveInicial = JSON.stringify(planInicial);
  // si el solicitante cambia su sugerencia mientras nadie ha tocado el plan oficial, se refresca el valor inicial
  useEffect(() => { if (!editadoLocal.current) setPagos(planInicial); // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [item.id, esSugerido ? claveInicial : "oficial"]);
  const guardar = (copy0) => { const copy = normalizarPlanPago(copy0, totalItem); editadoLocal.current = true; setPagos(copy); onGuardar(copy); };
  const pagado = totalPagado(pagos);
  const restante = totalItem - pagado;
  const hayPlan = planTieneValores(pagos);
  const descuadrado = confirmado && Math.abs(restante) > 0.5;
  const faltaFecha = planFaltaFecha(pagos);
  // ¿el proveedor exige el pago antes de despachar? (el elegido; si todavía no hay elegido, cualquiera de los cotizados)
  const cotAnticipo = exigeAnticipoPago(item);
  const cuadre = estadoCuadre(pagos, totalItem);

  const set = (campo, sub, val) => {
    if (sub === "fecha" && val) { const error = validarOrdenFechas(pagos, campo, val); if (error) { alert(error); return; } }
    guardar(autoFinalPlanPago({ ...pagos, [campo]: { ...pagos[campo], [sub]: val } }, totalItem, campo));
  };
  const setAnticipo = (parcial) => guardar(autoFinalPlanPago({ ...pagos, anticipo: { ...pagos.anticipo, ...parcial } }, totalItem, "anticipo"));
  const setTipoPago = (tipo) => guardar({ ...pagos, tipoPago: tipo, pagoUnico: tipo === "contado" ? { ...pagos.pagoUnico, valor: totalItem } : pagos.pagoUnico });

  // si cambia el total del ítem (ej. se ajustó el AIU) el plan se reescala solo para seguir cuadrando —
  // solo lo hace quien puede editar: mirar un plan nunca debe modificar nada
  useEffect(() => {
    if (!editable || !hayPlan) return;
    if (Math.abs(totalItem - totalPagado(pagos)) < 0.5) return;
    // aquí NO se guarda: patch() ya ajusta y guarda los planes junto con el cambio que movió el total. Guardar también desde aquí
    // enviaba la solicitud completa por cada cambio de total y, con dos guardados en camino, se pisaban sin parar (la pantalla «palpitaba»)
    setPagos(Math.abs(totalItem - totalPagado(planInicial)) < 0.5 ? planInicial : reescalarPlanPago(pagos, totalItem));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [totalItem]);

  const confirmar = () => {
    if (!hayPlan) { alert("Este ítem todavía no tiene plan de pagos."); return; }
    if (Math.abs(restante) > 0.5) { alert(restante > 0 ? `No se puede confirmar «${item.nombre}»: faltan ${fmt(restante)} por programar (el plan suma ${fmt(pagado)} y el ítem vale ${fmt(totalItem)}). Súmalos al pago final con el botón «Sumar lo que falta» o repártelos entre los pagos.` : `No se puede confirmar «${item.nombre}»: el plan se pasa por ${fmt(-restante)} (suma ${fmt(pagado)} y el ítem solo vale ${fmt(totalItem)}). Réstalos de alguno de los pagos.`); return; }
    if (faltaFecha) { alert(`No se puede confirmar «${item.nombre}»: falta la fecha de ${cuadre.sinFecha.join(", ") || "uno o más pagos"}.`); return; }
    onConfirmar(pagos);
  };

  return (
    <div className={`border ${tinteItem(numero - 1).borde} ${tinteItem(numero - 1).fondo} rounded-lg p-3`}>
      <div className="flex items-center justify-between gap-2 flex-wrap">
        <button type="button" onClick={onToggle} aria-expanded={abierto} className="flex items-center gap-2 text-sm font-medium text-slate-700 text-left min-w-0">
          <ChevronRight size={16} className={`shrink-0 text-slate-400 transition-transform ${abierto ? "rotate-90" : ""}`} />
          <span className={`inline-block w-2 h-2 rounded-full shrink-0 ${tinteItem(numero - 1).punto}`} />
          <span className="truncate">{numero}. {item.nombre}</span>
        </button>
        <div className="flex items-center gap-2 shrink-0">
          {cotAnticipo && (
            <span title={servicio ? "El proveedor exige el pago antes de iniciar: se paga el valor final negociado completo" : "Este proveedor exige el pago antes de despachar: se paga el valor final negociado completo"} className="text-amber-600 flex items-center gap-0.5">
              <Timer size={13} /><span className="text-[10px] font-medium hidden sm:inline">Pago anticipado</span>
            </span>
          )}
          {cuadre.hayPlan && (cuadre.estado === "falta" || cuadre.estado === "sobra") && <Badge tone={cuadre.estado === "sobra" ? "red" : "amber"}>No cuadra · {cuadre.estado === "sobra" ? "sobran" : "faltan"} {fmt(Math.abs(cuadre.diferencia))}</Badge>}
          <span className="text-xs text-slate-500">{fmt(totalItem)}</span>
          {confirmado
            ? <Badge tone={descuadrado ? "red" : "green"}>Confirmado{descuadrado ? " — ya no cuadra" : ""}{item.pagosConfirmadosPor ? ` por ${item.pagosConfirmadosPor.nombre}` : ""}</Badge>
            : <Badge tone={opcional ? "slate" : "amber"}>{opcional ? "Sin confirmar (opcional)" : "Pendiente"}</Badge>}
        </div>
      </div>
      <div className={abierto ? "mt-2" : "hidden"}>
      {confirmado && puedeReabrirPlan && <button onClick={onEditarDeNuevo} className="text-[11px] text-indigo-600 underline mb-2 block">Editar de nuevo</button>}
      {esSugerido && !confirmado && hayPlan && !cotAnticipo && <div className="text-[11px] text-indigo-600 mb-2">Valores iniciales tomados del plan que sugirió el solicitante.</div>}
      {!hayPlan && !editable ? (
        <div className="text-[11px] text-slate-400">Sin plan de pagos definido para este ítem.</div>
      ) : (
        <>
          {/* tipo de pago: si el proveedor exige PAGO ANTICIPADO es lo único que se muestra (no aplica "pago único");
              quien edita elige entre las dos formas, y quien solo mira ve un único rótulo, no dos botones */}
          {!cotAnticipo && (editable
            ? (
          <div className="flex gap-1.5 mb-2">
            <button type="button" onClick={() => setTipoPago("plan")} className={`px-2 py-1 rounded text-[11px] font-medium border ${pagos.tipoPago !== "contado" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Por etapas</button>
            <button type="button" onClick={() => setTipoPago("contado")} className={`px-2 py-1 rounded text-[11px] font-medium border ${pagos.tipoPago === "contado" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Pago único</button>
          </div>

            )
            : <div className="mb-2"><Badge tone="slate">{pagos.tipoPago === "contado" ? (pagos.anticipado ? "Pago anticipado" : "Pago único") : "Pago por etapas"}</Badge></div>)}
          {pagos.tipoPago === "contado" ? (
            <div className="max-w-xs">
              {cotAnticipo && <div className="text-[11px] text-amber-700 bg-amber-50 border border-amber-200 rounded-md px-2 py-1.5 mb-2">Pago anticipado obligatorio: el proveedor no {servicio ? "inicia" : "despacha"} hasta recibir el pago. El sistema toma el <b>valor final negociado</b> como único pago{faltaFecha ? "; solo falta la fecha." : "."}</div>}
              <div className="text-[11px] text-slate-400 mb-1">{cotAnticipo ? `Valor a pagar antes de ${servicio ? "iniciar" : "despachar"} (= valor final negociado)` : "Valor (= total del ítem)"}</div>
              <div className="w-full border border-slate-200 bg-slate-50 rounded-md px-2 py-1.5 text-sm mb-1 text-slate-600">{fmt(totalItem)}</div>
              <InputFecha disabled={!editable} value={pagos.pagoUnico.fecha} onChange={(v) => set("pagoUnico", "fecha", v)} className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-sm disabled:bg-slate-50" />
            </div>
          ) : (
            <div className="grid grid-cols-1 md:grid-cols-3 gap-2">
              <div><label className="text-[10px] text-slate-400 block mb-0.5">Anticipo</label><CampoAnticipo anticipo={pagos.anticipo} total={totalItem} disabled={!editable || cotAnticipo} onChange={setAnticipo} /><InputFecha disabled={!editable} value={pagos.anticipo.fecha} onChange={(v) => set("anticipo", "fecha", v)} className="w-full border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" /></div>
              <div><label className="text-[10px] text-slate-400 flex items-center gap-1 mb-0.5"><input disabled={!editable} type="checkbox" checked={pagos.intermedio.activo} onChange={(e) => set("intermedio", "activo", e.target.checked)} /> Intermedio</label><InputMiles disabled={!editable || !pagos.intermedio.activo} placeholder="Valor" value={pagos.intermedio.valor} onChange={(v) => set("intermedio", "valor", v)} className="w-full mb-1 border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" /><InputFecha disabled={!editable || !pagos.intermedio.activo} value={pagos.intermedio.fecha} onChange={(v) => set("intermedio", "fecha", v)} className="w-full border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" /></div>
              <div><label className="text-[10px] text-slate-400 block mb-0.5">Pago final</label><InputMiles disabled={!editable || cotAnticipo} placeholder="Valor" value={pagos.final.valor} onChange={(v) => set("final", "valor", v)} className="w-full mb-1 border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" /><InputFecha disabled={!editable} value={pagos.final.fecha} onChange={(v) => set("final", "fecha", v)} className="w-full border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" /></div>
            </div>
          )}
          <div className="mt-2 space-y-2">
            {cotAnticipo && pagos.tipoPago === "contado" && cuadre.estado === "cuadra"
              ? (faltaFecha
                ? <div className="text-[11px] text-rose-700 flex items-center gap-1"><AlertTriangle size={12} /> Falta la fecha del pago anticipado.{editable ? " No se puede confirmar sin ella." : ""}</div>
                : <div className="text-[11px] text-emerald-700 flex items-center gap-1"><CheckCircle2 size={12} /> Pago anticipado programado: {fmt(totalItem)} el {pagos.pagoUnico.fecha}.</div>)
              : <PanelCuadre pagos={pagos} total={totalItem} editable={editable} confirmado={confirmado} onAjustar={(np) => guardar(np)} />}
            {editable && !confirmado && <div className="flex justify-end"><button onClick={confirmar} className="text-[11px] bg-emerald-600 text-white px-2 py-1 rounded-md font-medium">Confirmar este ítem</button></div>}
          </div>
        </>
      )}
      </div>
    </div>
  );
}

// reparte un plan único entre los ítems: cada ítem recibe su parte proporcional (misma forma y mismas fechas),
// ajustando el último centavo para que cada ítem cuadre exacto con su propio valor
function repartirPlanEnItem(plan, totalItem, totalGeneral) {
  if (!plan) return plan;
  if (plan.tipoPago === "contado") return { ...plan, pagoUnico: { ...plan.pagoUnico, valor: totalItem } };
  const factor = totalGeneral > 0 ? totalItem / totalGeneral : 1;
  const esc = (x) => (x && parseFloat(x.valor) > 0 ? { ...x, valor: r2(parseFloat(x.valor) * factor) } : x);
  const r = { ...plan, anticipo: esc(plan.anticipo), intermedio: plan.intermedio?.activo ? esc(plan.intermedio) : plan.intermedio, final: esc(plan.final) };
  const dif = r2(totalItem - totalPagado(r));
  if (dif !== 0) {
    if (parseFloat(r.final?.valor) > 0) r.final = { ...r.final, valor: r2(parseFloat(r.final.valor) + dif) };
    else if (parseFloat(r.anticipo?.valor) > 0) r.anticipo = { ...r.anticipo, valor: r2(parseFloat(r.anticipo.valor) + dif) };
  }
  return r;
}
// ¿los planes de estos ítems tienen la misma forma (tipo, fechas y proporciones)? Sirve para saber si ya se manejan como un plan único
function planesEquivalentes(lista) {
  const conPlan = lista.filter((f) => planTieneValores(f.plan));
  if (conPlan.length !== lista.length || !lista.length) return false;
  const firma = (f) => {
    const p = f.plan; const t = totalPagado(p) || 1;
    if (p.tipoPago === "contado") return `c|${p.pagoUnico?.fecha || ""}`;
    const part = (x) => (parseFloat(x?.valor) > 0 ? `${Math.round((parseFloat(x.valor) / t) * 100)}@${x.fecha || ""}` : "-");
    return `e|${part(p.anticipo)}|${p.intermedio?.activo ? part(p.intermedio) : "-"}|${part(p.final)}`;
  };
  const f0 = firma(conPlan[0]);
  return conPlan.every((f) => firma(f) === f0);
}

function PagosPorItem({ solicitud, currentUser, onGuardarItems, onTodosConfirmados, onIrAccion, abierto, onToggle }) {
  const { mostrar: mostrarToast } = useToast();
  const ab = useAbiertosItems(solicitud.items);
  const sinIva = solicitud.tipo === "servicio";
  const opcional = solicitud.tipo === "compra"; // en solicitudes de compra el plan no bloquea la aprobación
  const [modoPlan, setModoPlan] = useState(null); // null = según el caso; "unico" = un solo plan para todos los ítems; "items" = uno por ítem
  const ocYaEnviada = ["orden", "oc_enviada", "recepcion", "completada"].includes(solicitud.status);
  const sinPrecio = !(totalSolicitud(solicitud) > 0);
  // en órdenes de servicio el director de área solo consulta el plan de pagos (no lo edita)
  const soloLecturaDirector = solicitud.tipo === "servicio" && ["Director de Área", "Jefe de Área y Director"].includes(currentUser.rol);
  const tienePermiso = puedeEditarPagos(currentUser) && !soloLecturaDirector;
  const puedeEditarRol = tienePermiso && !sinPrecio;

  const filas = solicitud.items.map((it) => {
    const totalItem = totalItemConAiu(it, sinIva);
    const conf = planConfirmadoItem(solicitud, it);
    const inicial = planInicialItem(solicitud, it, totalItem);
    const hayOficial = planTieneValores(it.pagos) || (solicitud.items.length === 1 && planTieneValores(solicitud.pagos));
    return { it, totalItem, conf, inicial, esSugerido: !hayOficial && planTieneValores(inicial), descuadrado: conf && Math.abs(totalItem - totalPagado(planOficialItem(solicitud, it))) > 0.5 };
  });
  // una vez generada la orden el plan queda fijo, salvo un plan confirmado que no cuadra (válvula de corrección)
  const puedeAjustarPostOrden = puedeEditarPagosFinales(currentUser);
  const puedeTocar = (f) => puedeEditarRol && (!ocYaEnviada || f.descuadrado || puedeAjustarPostOrden);
  const conPlan = filas.filter((f) => f.conf || planTieneValores(f.inicial));
  const todosConfirmados = opcional ? (conPlan.length > 0 && conPlan.every((f) => f.conf)) : filas.every((f) => f.conf);
  const hayAlgoPorConfirmar = filas.some((f) => !f.conf && (!opcional || planTieneValores(f.inicial)));
  // PLAN ÚNICO: un solo plan de pagos para toda la solicitud, repartido en proporción entre los ítems. En OT/OS es lo normal;
  // en compras es opcional. Por defecto se usa si es OT/OS (y los ítems no tienen planes distintos) o si los planes ya son iguales.
  const varios = solicitud.items.length > 1;
  const hayPlanDistinto = filas.some((f) => planTieneValores(f.inicial)) && !planesEquivalentes(filas.map((f) => ({ plan: f.inicial })));
  const modoPorDefecto = varios && ((solicitud.tipo === "servicio" && !hayPlanDistinto) || (planesEquivalentes(filas.map((f) => ({ plan: f.inicial }))) && filas.some((f) => f.conf)) ) ? "unico" : "items";
  const modo = varios ? (modoPlan || modoPorDefecto) : "items";
  const totalGeneralPlan = filas.reduce((a, f) => a + f.totalItem, 0);
  const todosConf = filas.every((f) => f.conf);
  const planUnicoInicial = (() => {
    const base = filas.find((f) => planTieneValores(f.inicial));
    return base ? (totalGeneralPlan > 0 && base.totalItem > 0 ? repartirPlanEnItem(base.inicial, totalGeneralPlan, base.totalItem) : base.inicial) : planPagosVacio();
  })();
  const itemSintetico = { id: "__todos__", nombre: `Todos los ítems (${solicitud.items.length})`, cotizaciones: filas.some((f) => exigeAnticipoPago(f.it)) ? [{ anticipoObligatorio: true }] : [], cotizacionSeleccionada: 0 };
  const guardarUnico = (plan) => onGuardarItems(solicitud.items.map((it) => ({ ...it, pagos: repartirPlanEnItem(plan, totalItemConAiu(it, sinIva), totalGeneralPlan) })));
  const confirmarUnico = (plan) => guardarYAvisar(solicitud.items.map((it) => ({ ...it, pagos: repartirPlanEnItem(plan, totalItemConAiu(it, sinIva), totalGeneralPlan), pagosConfirmados: true, pagosConfirmadosPor: { nombre: currentUser.nombre, rol: currentUser.rol } })), "Plan de pagos confirmado para todos los ítems");
  const reabrirUnico = () => { onGuardarItems(solicitud.items.map((it) => ({ ...it, pagosConfirmados: false }))); mostrarToast("Plan de pagos reabierto para editarlo"); };
  const puedeTocarUnico = puedeEditarRol && (!ocYaEnviada || filas.some((f) => f.descuadrado) || puedeAjustarPostOrden);
  // en plan único todos los ítems comparten las mismas fechas: si alguno quedó con el valor pero sin la fecha
  // (p. ej. el plan se definió antes de poner la fecha), se completa con la de los demás para que ninguno quede sin fecha
  const huboCompletarFechas = useRef("");
  useEffect(() => {
    if (modo !== "unico" || todosConf || !puedeTocarUnico) return;
    const conValores = filas.filter((f) => planTieneValores(f.inicial));
    const sinFecha = conValores.filter((f) => planFaltaFechaPlan(f.inicial));
    const conFecha = conValores.find((f) => !planFaltaFechaPlan(f.inicial));
    if (!sinFecha.length || !conFecha || conValores.length !== filas.length) return;
    const clave = JSON.stringify(filas.map((f) => [f.it.id, f.inicial?.pagoUnico?.fecha, f.inicial?.anticipo?.fecha, f.inicial?.final?.fecha]));
    if (huboCompletarFechas.current === clave) return;
    huboCompletarFechas.current = clave;
    const plan = repartirPlanEnItem(conFecha.inicial, totalGeneralPlan, conFecha.totalItem);
    onGuardarItems(solicitud.items.map((it) => ({ ...it, pagos: repartirPlanEnItem(plan, totalItemConAiu(it, sinIva), totalGeneralPlan) })));
    // eslint-disable-next-line react-hooks/exhaustive-deps
  });

  const guardarItem = (itemId, pagos) => onGuardarItems(solicitud.items.map((it) => (it.id === itemId ? { ...it, pagos } : it)));
  // ¿con estos ítems quedarían confirmados todos los planes? (misma regla que el aviso "Todos los ítems confirmados")
  const todosConfirmadosCon = (items) => {
    const sol = { ...solicitud, items };
    const fs = items.map((it) => ({ conf: planConfirmadoItem(sol, it), tiene: planTieneValores(planInicialItem(sol, it, totalItemConAiu(it, sinIva))) }));
    const conP = fs.filter((f) => f.conf || f.tiene);
    return opcional ? (conP.length > 0 && conP.every((f) => f.conf)) : fs.every((f) => f.conf);
  };
  // guarda; si con eso ya están confirmados todos los planes, avisa el siguiente paso (la solicitud lo hace en un solo guardado)
  const guardarYAvisar = (items, mensajeSiNoSonTodos) => {
    if (!todosConfirmados && onTodosConfirmados && todosConfirmadosCon(items)) { onTodosConfirmados(items); return; }
    onGuardarItems(items); mostrarToast(mensajeSiNoSonTodos);
  };
  const confirmarItem = (itemId, pagos) => guardarYAvisar(solicitud.items.map((it) => (it.id === itemId ? { ...it, pagos, pagosConfirmados: true, pagosConfirmadosPor: { nombre: currentUser.nombre, rol: currentUser.rol } } : it)), "Plan de pagos del ítem confirmado");
  const editarDeNuevoItem = (itemId) => { onGuardarItems(solicitud.items.map((it) => (it.id === itemId ? { ...it, pagosConfirmados: false } : it))); mostrarToast("Plan de pagos reabierto para editarlo"); };

  const confirmarTodos = () => {
    const porConfirmar = filas.filter((f) => !f.conf && (!opcional || planTieneValores(f.inicial)));
    const problema = porConfirmar.find((f) => !planTieneValores(f.inicial) || Math.abs(f.totalItem - totalPagado(f.inicial)) > 0.5 || planFaltaFecha(f.inicial));
    if (problema) { alert(`El ítem "${problema.it.nombre}" todavía no está listo para confirmar (revisa el valor y las fechas).`); return; }
    if (!porConfirmar.length) return;
    guardarYAvisar(solicitud.items.map((it) => {
      const f = porConfirmar.find((x) => x.it.id === it.id);
      return f ? { ...it, pagos: f.inicial, pagosConfirmados: true, pagosConfirmadosPor: { nombre: currentUser.nombre, rol: currentUser.rol } } : it;
    }), porConfirmar.length === 1 ? "Plan de pagos confirmado" : `Planes de pago confirmados (${porConfirmar.length} ítems)`);
  };

  return (
    <SeccionColapsable icono={CalendarClock} titulo="Plan de pagos" descripcion={opcional ? "En las solicitudes de compra el plan de pagos es opcional: no bloquea la aprobación." : undefined} acciones={todosConfirmados ? <Badge tone="green">Todos los ítems confirmados</Badge> : (puedeEditarRol && !ocYaEnviada && hayAlgoPorConfirmar && modo !== "unico" && <button onClick={confirmarTodos} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium">Confirmar todos los ítems</button>)} abierto={abierto} onToggle={onToggle}>
      {ocYaEnviada && (puedeAjustarPostOrden
        ? <div className="text-[11px] text-indigo-600 bg-indigo-50 border border-indigo-200 rounded-md px-3 py-2">La orden ya fue generada, pero tienes permiso para ajustar las fechas y los montos finales de pago (factura parcial, cambio de fecha, etc.).</div>
        : <div className="text-[11px] text-slate-400 bg-slate-50 border border-slate-200 rounded-md px-3 py-2">🔒 La orden ya fue generada — las condiciones de pago quedaron fijas. Dirección Financiera o Contabilidad pueden ajustarlas si es necesario.</div>)}
      {sinPrecio && !ocYaEnviada && <div className="text-[11px] text-amber-600 bg-amber-50 border border-amber-200 rounded-md px-3 py-2">⚠ Todavía no hay precios cargados — se habilita en cuanto Compras cotice.</div>}
      {soloLecturaDirector && <div className="text-[11px] text-slate-500 bg-slate-50 border border-slate-200 rounded-md px-3 py-2">👁 Plan de pagos en modo lectura: puedes consultarlo, pero lo edita y confirma Compras / Dirección Financiera.</div>}
      {!tienePermiso && !soloLecturaDirector && !ocYaEnviada && !sinPrecio && <div className="text-[11px] text-slate-400">Tu rol no tiene el permiso para editar y confirmar el plan de pagos. El administrador puede activarlo en Catálogo → Permisos.</div>}
      {/* qué ítems necesitan atención antes de confirmar: cada uno con su problema en una frase y un botón para ir a él */}
      {(() => {
        const problemas = filas.map((f, idx) => {
          const c = estadoCuadre(f.inicial, f.totalItem);
          const lista = [];
          if (c.hayPlan && c.estado === "falta") lista.push(`${f.conf ? "el plan confirmado ya no cuadra: " : ""}faltan ${fmt(c.diferencia)} por programar`);
          if (c.hayPlan && c.estado === "sobra") lista.push(`${f.conf ? "el plan confirmado ya no cuadra: " : ""}se pasa por ${fmt(-c.diferencia)}`);
          if (c.hayPlan && c.sinFecha.length && !f.conf) lista.push(`falta la fecha de ${c.sinFecha.join(", ")}`);
          if (!opcional && !c.hayPlan && !f.conf) lista.push("todavía no tiene plan de pagos");
          return { f, idx, lista };
        }).filter((x) => x.lista.length);
        if (!problemas.length || !puedeEditarRol || modo === "unico") return null; // en plan único el aviso lo da el propio plan; quien solo mira (p. ej. el director) no necesita este aviso
        return (
          <div className="rounded-lg border border-amber-300 bg-amber-50 p-3 space-y-1.5">
            <div className="text-xs font-semibold text-amber-800 flex items-center gap-1.5"><AlertTriangle size={14} /> {problemas.length === 1 ? "1 ítem necesita atención" : `${problemas.length} ítems necesitan atención`} antes de confirmar</div>
            {problemas.map(({ f, idx, lista }) => (
              <div key={f.it.id} className="flex items-center justify-between gap-2 text-[11px] text-slate-700">
                <span><b>Ítem {idx + 1} · {f.it.nombre || "sin nombre"}:</b> {lista.join(" · ")}</span>
                <button type="button" onClick={() => ab.abrir(f.it.id)} className="shrink-0 text-indigo-600 underline">Ver ítem</button>
              </div>
            ))}
          </div>
        );
      })()}
      {/* todos confirmados: se dice qué sigue y a quién le toca */}
      {todosConfirmados && (() => {
        const sig = siguientePasoPlanes(solicitud, currentUser);
        return (
          <div className="rounded-lg border border-emerald-300 bg-emerald-50 p-3 text-[11px] text-emerald-800 flex items-start gap-2">
            <CheckCircle2 size={15} className="shrink-0 mt-0.5" />
            <div>
              <div className="font-semibold text-xs">Todos los ítems tienen su plan de pagos confirmado</div>
              {sig.accion
                ? (
                  <div>
                    Siguiente paso: <b>«{sig.accion}»</b> — {sig.yo ? "ese botón está al final de esta pantalla." : `le corresponde a ${sig.responsable}.`}
                    {sig.yo && onIrAccion && <button type="button" onClick={onIrAccion} className="ml-2 inline-flex items-center gap-1 bg-emerald-600 text-white px-2 py-0.5 rounded-md font-medium">Ir al botón ↓</button>}
                  </div>
                )
                : <div>Las fechas y los montos confirmados ya aparecen en el Cronograma de pagos.</div>}
            </div>
          </div>
        );
      })()}
      {varios && (
        <div className="flex items-center gap-1.5 flex-wrap">
          <span className="text-[11px] text-slate-500 mr-1">Forma de programar los pagos:</span>
          <button type="button" disabled={!puedeTocarUnico && modo !== "unico"} onClick={() => { if (modo !== "unico" && hayPlanDistinto && !window.confirm("Los ítems tienen planes de pago distintos. Al editar el plan único se reemplazarán por uno solo para todos. ¿Continuar?")) return; setModoPlan("unico"); }} className={`px-2 py-1 rounded text-[11px] font-medium border ${modo === "unico" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Un solo plan para todos los ítems</button>
          <button type="button" onClick={() => setModoPlan("items")} className={`px-2 py-1 rounded text-[11px] font-medium border ${modo === "items" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Un plan por ítem</button>
        </div>
      )}
      {modo === "unico" && (
        <>
          <div className="text-[11px] text-slate-500">El plan se arma una sola vez sobre el total de la solicitud ({fmt(totalGeneralPlan)}) y el sistema lo reparte en proporción entre los {solicitud.items.length} ítems.</div>
          <ItemPlanPago
            servicio={sinIva}
            key={`unico-${todosConf}`}
            abierto
            onToggle={() => {}}
            item={itemSintetico}
            numero={1}
            totalItem={totalGeneralPlan}
            planInicial={planUnicoInicial}
            esSugerido={false}
            confirmado={todosConf}
            opcional={opcional}
            editable={puedeTocarUnico && !todosConf}
            puedeReabrirPlan={puedeTocarUnico}
            onGuardar={guardarUnico}
            onConfirmar={confirmarUnico}
            onEditarDeNuevo={reabrirUnico}
          />
        </>
      )}
      {modo !== "unico" && <ControlExpandirTodo n={solicitud.items.length} onTodos={ab.todos} />}
      <div className="space-y-3">
        {modo !== "unico" && filas.map((f, idx) => (
          <ItemPlanPago
            servicio={sinIva}
            key={f.it.id}
            abierto={ab.abierto(f.it.id)}
            onToggle={() => ab.alternar(f.it.id)}
            item={f.it}
            numero={idx + 1}
            totalItem={f.totalItem}
            planInicial={f.inicial}
            esSugerido={f.esSugerido}
            confirmado={f.conf}
            opcional={opcional}
            editable={puedeTocar(f) && !f.conf}
            puedeReabrirPlan={puedeTocar(f)}
            onGuardar={(pagos) => guardarItem(f.it.id, pagos)}
            onConfirmar={(pagos) => confirmarItem(f.it.id, pagos)}
            onEditarDeNuevo={() => editarDeNuevoItem(f.it.id)}
          />
        ))}
      </div>
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   ORDEN ENVIADA AL PROVEEDOR
--------------------------------------------------------- */
// Avisa un cambio de estado: aviso verde para quien lo ejecuta + campana para él y para el siguiente responsable.
// Las notificaciones propias empiezan con "✓ " para que no vuelvan a salir como aviso emergente.
function anunciarCambio({ mostrar, crearNotificacion, currentUser, solicitud, texto, tipo = "ok", opciones, para = [], mensajePara }) {
  mostrar?.(texto, tipo, opciones);
  const limpio = String(texto).replace(/^✓\s*/, "");
  if (currentUser?.id) crearNotificacion?.(currentUser.id, `✓ ${limpio}`, solicitud?.id);
  const vistos = new Set([currentUser?.id]);
  (para || []).forEach((u) => { if (u && !vistos.has(u.id)) { vistos.add(u.id); crearNotificacion?.(u.id, mensajePara || `${currentUser?.nombre || "Alguien"}: ${limpio}`, solicitud?.id); } });
}

// Historial de cambios de la orden: quién la marcó como cambiada y por qué, y cada ajuste de cantidad o precio posterior.
// Se queda visible durante el resto del proceso (como el registro del rechazo inicial).
function HistorialCambiosOrden({ solicitud }) {
  const log = solicitud.ocEnviada?.cambiosLog || [];
  // solicitudes marcadas como cambiadas antes de existir este registro: se reconstruyen desde las órdenes archivadas
  const sinRegistro = (solicitud.ocEnviada?.historialOrdenes || []).filter((o) => o.estadoOrden === "cambiada" && !log.some((l) => l.tipo === "orden" && l.proveedor === o.proveedorNombre));
  const entradas = [
    ...sinRegistro.map((o) => ({ id: `h-${o.proveedorNombre}-${o.estadoOrdenFecha}`, tipo: "orden", fecha: o.estadoOrdenFecha || "", usuario: o.estadoOrdenPor || "—", texto: `Orden de ${o.proveedorNombre} marcada como cambiada${o.notaEstadoOrden ? `: "${o.notaEstadoOrden}"` : ""}` })),
    ...log,
  ];
  if (!entradas.length) return null;
  const cuando = (f) => (f && f.length > 10 ? new Date(f).toLocaleString("es-CO", { dateStyle: "short", timeStyle: "short", timeZone: "America/Bogota" }) : f || "");
  const ETIQ = { orden: "Orden cambiada", cantidad: "Cantidad", precio: "Precio", unidad: "Unidad", detalles: "Características", agregado: "Ítem agregado", iva: "IVA", quitado: "Ítem quitado", objetivo: "Objetivo" };
  // Compras corrige unidad, cantidad, valor unitario, IVA y características, y agrega ítems, aunque nunca haya existido una orden: en ese caso el título no habla de la orden
  const soloItems = entradas.every((e) => ["unidad", "detalles", "agregado", "cantidad", "precio", "iva", "quitado", "objetivo"].includes(e.tipo));
  const TONO_ = { orden: "amber", cantidad: "blue", precio: "blue", unidad: "blue", detalles: "blue", agregado: "green", iva: "blue", quitado: "red", objetivo: "blue" };
  return (
    <div className="bg-amber-50 border border-amber-200 rounded-xl p-4" data-testid="historial-cambios-orden">
      <div className="text-sm font-medium text-amber-800 mb-2 flex items-center gap-2"><History size={15} /> {soloItems ? "Cambios de Compras a la solicitud" : "Historial de cambios de la orden"}</div>
      <ul className="space-y-1.5">
        {entradas.map((e) => (
          <li key={e.id} className="text-xs text-amber-900 flex items-start gap-2">
            <Badge tone={TONO_[e.tipo] || "amber"}>{ETIQ[e.tipo] || "Cambio"}</Badge>
            <span className="flex-1 whitespace-pre-wrap">{e.texto}<span className="text-amber-700"> — {e.usuario}{cuando(e.fecha) ? `, ${cuando(e.fecha)}` : ""}</span></span>
          </li>
        ))}
      </ul>
    </div>
  );
}

function OcEnviadaPanel({ solicitud, proveedores, empresa, currentUser, onGuardar, area, solicitante, usuarios, crearNotificacion, abierto, onToggle }) {
  const [firmandoIdx, setFirmandoIdx] = useState(null);
  const [generandoIdx, setGenerandoIdx] = useState(null);
  const { mostrar: mostrarToast } = useToast();
  if (solicitud.status !== "orden") return null;
  // gestionar/generar la orden es tarea de Compras; firmarla es tarea de Dirección Financiera —
  // ambos roles necesitan ver este panel (cada quien solo puede tocar lo que le corresponde)
  if (!puedeGestionarCotizaciones(currentUser) && !puedeAprobarFinanciera(currentUser)) return null;
  const puedeGenerar = puedeGestionarCotizaciones(currentUser);

  const necesarios = proveedoresAdjudicadosDetalle(solicitud, proveedores);
  const ordenes = necesarios.map((n) => {
    const existente = (solicitud.ocEnviada.ordenesProveedor || []).find((o) => mismoProveedor(o, n));
    return existente || { ...n, archivoOriginalUrl: "", archivoFirmadoUrl: "", fecha: "", usuario: "" };
  });

  const avisarOrdenCargada = (proveedorNombre) => {
    anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud,
      texto: `Orden de ${proveedorNombre} cargada para ${solicitud.folio} — enviada a Dirección Financiera para su firma`,
      opciones: { duracion: 6000 },
      para: (usuarios || []).filter((u) => puedeAprobarFinanciera(u)),
      mensajePara: `Se cargó la orden de ${solicitud.folio} para ${proveedorNombre} — queda pendiente de tu firma.` });
  };
  const actualizarOrden = (idx, cambios) => {
    const copia = ordenes.map((o, i) => (i === idx ? { ...o, ...cambios } : o));
    onGuardar({ ordenesProveedor: copia });
  };

  // el sistema contable (Zeus) no genera órdenes de servicio/trabajo, así que para ese tipo
  // el propio sistema arma el PDF a partir de los ítems adjudicados a este proveedor.
  const generarOrdenAutomatica = async (idx) => {
    const orden = ordenes[idx];
    if (orden.archivoFirmadoUrl) return; // ya firmada — no se puede regenerar (invalidaría la firma)
    const sinConfirmarGen = proveedoresSinConfirmar(solicitud, proveedores);
    if (sinConfirmarGen.length) mostrarToast(textoProveedoresSinConfirmar(sinConfirmarGen), "alerta", { duracion: 9000 }); // solo avisa: no bloquea
    setGenerandoIdx(idx);
    try {
      const itemsDelProveedor = solicitud.items.filter((it) => {
        if (!it.cotizaciones.length) return false;
        const sel = idxCotizacionActiva(it, true);
        const cot = it.cotizaciones[sel];
        return cot && mismoProveedor({ proveedorId: cot.proveedorId, proveedorNombre: cot.proveedorNombre }, orden);
      });
      const baseItems = itemsDelProveedor.length ? itemsDelProveedor : solicitud.items;
      const pct = (v) => parseFloat(v) || 0;
      // cada ítem con su propio AIU: el de la cotización seleccionada (o recomendada) de ESTE proveedor
      const itemsParaPdf = baseItems.map((it) => {
        const d = desgloseItem(it, true);
        const cant = parseFloat(it.cantidad) || 0;
        const cotSel = it.cotizaciones?.[idxCotizacionActiva(it, true)];
        const rAiu = aiuYIvaServicio(d.subtotal, cotSel || { aiu: it.aiu || solicitud.aiu || {} }, it.aiu || solicitud.aiu || {});
        const aiu = rAiu.aiu;
        const admin = rAiu.adm, util = rAiu.util, imprev = rAiu.imprev, ivaUtil = rAiu.iva;
        return { numero: solicitud.items.findIndex((x) => x.id === it.id) + 1, nombre: it.nombre, cantidad: it.cantidad, unidad: it.unidad, valorUnitario: cant > 0 ? d.subtotal / cant : 0, total: d.subtotal, aiuPct: { a: pct(aiu.administracionPct), u: pct(aiu.utilidadPct), i: pct(aiu.imprevistosPct) }, admin, util, imprev, ivaUtil, totalItem: d.subtotal + admin + util + imprev + ivaUtil };
      });
      const suma = (k) => itemsParaPdf.reduce((acc, x) => acc + x[k], 0);
      const totales = { costoDirecto: suma("total"), administracion: suma("admin"), utilidad: suma("util"), imprevistos: suma("imprev"), ivaUtilidad: suma("ivaUtil"), total: suma("totalItem") };
      const planesPago = baseItems.map((it) => ({ numero: solicitud.items.findIndex((x) => x.id === it.id) + 1, nombre: it.nombre, pagos: planEfectivoItem(solicitud, it, it.cotizaciones?.[idxCotizacionActiva(it, true)]) })).filter((pl) => planTieneValores(pl.pagos));
      // OT/OS con plan único: en la orden sale un solo valor por tramo, no uno por ítem
      const planesPagoFinal = planesPago.length > 1 && planesEquivalentes(planesPago.map((pl) => ({ plan: pl.pagos }))) ? [{ numero: 0, nombre: "", pagos: unirPlanesPago(planesPago.map((pl) => pl.pagos)) }] : planesPago;
      // logo de la empresa (público en Storage): si no se puede descargar, la orden se genera igual, sin logo
      let logoBytes = null;
      if (empresa?.logoUrl) { try { const rl = await fetch(empresa.logoUrl); if (rl.ok) logoBytes = new Uint8Array(await rl.arrayBuffer()); } catch { /* sin logo */ } }
      const bytes = await generarOrdenServicioPDF({ logoBytes, solicitud, empresa, proveedor: buscarProveedorDeOrden(orden, proveedores), proveedorNombre: orden.proveedorNombre, area: area?.nombre, solicitanteNombre: solicitante?.nombre, items: itemsParaPdf, planesPago: planesPagoFinal, ...totales });
      const ruta = await subirBytes(bytes, `Orden_Servicio_${solicitud.folio}_${orden.proveedorNombre.replace(/[^a-zA-Z0-9]/g, "_")}.pdf`, "ordenes-originales");
      if (ruta) { actualizarOrden(idx, { archivoOriginalUrl: ruta, archivoFirmadoUrl: "", fecha: "", usuario: "", cargadaPor: currentUser.nombre, cargadaEn: ahoraISO() }); avisarOrdenCargada(orden.proveedorNombre); }
      else alert("No se pudo generar el documento. Intenta de nuevo.");
    } catch (e) {
      console.error("Error generando la orden de servicio:", e);
      alert("No se pudo generar el documento.");
    }
    setGenerandoIdx(null);
  };

  const firmarOrden = async (idx) => {
    const orden = ordenes[idx];
    if (!orden.archivoOriginalUrl) return;
    setFirmandoIdx(idx);
    try {
      const urlOriginalFirmada = await obtenerUrlFirmada(orden.archivoOriginalUrl);
      const urlFirmaFotoFirmada = currentUser.firmaFotoUrl ? await obtenerUrlFirmada(currentUser.firmaFotoUrl) : null;
      if (!urlOriginalFirmada) throw new Error("No se pudo acceder al documento original.");
      const blob = await firmarPDF(urlOriginalFirmada, urlFirmaFotoFirmada, currentUser.nombre, currentUser.cargo, empresa?.nombre);
      const archivo = new File([blob], `OC_${solicitud.folio}_${orden.proveedorNombre.replace(/[^a-zA-Z0-9]/g, "_")}.pdf`, { type: "application/pdf" });
      const ruta = await subirArchivo(archivo, "ordenes-firmadas");
      if (ruta) {
        actualizarOrden(idx, { archivoFirmadoUrl: ruta, fecha: hoy(), usuario: currentUser.nombre });
        anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud, texto: `Orden de ${orden.proveedorNombre} firmada — Compras ya puede enviarla al proveedor`,
          para: (usuarios || []).filter((u) => ["Compras", "Administrador"].includes(u.rol)), mensajePara: `La orden de ${solicitud.folio} para ${orden.proveedorNombre} fue firmada por ${currentUser.nombre}: ya puedes enviarla al proveedor.` });
      }
      else alert("No se pudo guardar el documento firmado. Intenta de nuevo.");
    } catch (e) {
      console.error("Error firmando el PDF:", e);
      alert("No se pudo firmar el documento. Verifica que el archivo cargado sea un PDF válido (no una imagen).");
    }
    setFirmandoIdx(null);
  };

  if (!necesarios.length) return (
    <div className="bg-white rounded-xl border border-slate-200 p-5 text-xs text-amber-600">No se detectó ningún proveedor adjudicado todavía — revisa el cuadro comparativo antes de continuar.</div>
  );

  return (
    <SeccionColapsable icono={Send} titulo="Firma y envío de la orden al proveedor" descripcion={<>Se detectaron <b>{ordenes.length}</b> proveedor(es) adjudicado(s) en esta solicitud. {solicitud.tipo === "servicio" ? <>Como el sistema contable no genera órdenes de servicio/trabajo, el propio sistema arma el documento por ti.</> : <>Sube aquí la orden generada en el sistema contable de cada uno.</>} El documento se envía a <b>Dirección Financiera</b> para su firma digital. Al marcar como "Enviada al proveedor", el documento ya firmado se envía automáticamente por correo a cada proveedor <b>que tenga correo registrado en el Catálogo</b> — si alguno no lo tiene, tendrás que enviársela tú manualmente.</>} abierto={abierto} onToggle={onToggle}>

      {ordenes.map((o, i) => (
        <div key={i} className="border border-slate-200 rounded-lg p-3 space-y-2">
          <div className="text-sm font-medium text-slate-700 flex items-center gap-2 flex-wrap"><Truck size={13} /> {o.proveedorNombre} {!o.archivoOriginalUrl ? <Badge tone="slate">Sin orden cargada</Badge> : !o.archivoFirmadoUrl ? <Badge tone="amber">Pendiente de firma Dirección Financiera</Badge> : <Badge tone="green">Firmada</Badge>}</div>
          {solicitud.tipo === "servicio" ? (
            <div className="flex items-center gap-2 flex-wrap">
              {o.archivoFirmadoUrl ? (
                <span className="text-[11px] text-slate-400 flex items-center gap-1"><Lock size={12} /> Ya firmada — no se puede volver a generar.</span>
              ) : puedeGenerar ? (
                <>
                  <button onClick={() => generarOrdenAutomatica(i)} disabled={generandoIdx === i} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-50 flex items-center gap-1"><FileText size={12} /> {generandoIdx === i ? "Generando..." : o.archivoOriginalUrl ? "Volver a generar la orden" : "Generar orden de servicio (automático)"}</button>
                </>
              ) : (
                <span className="text-[11px] text-amber-600">Pendiente de que Compras genere el documento.</span>
              )}
            </div>
          ) : puedeGenerar ? (
            <AdjuntarArchivo nombre={o.archivoOriginalUrl} label={`Adjuntar orden de compra de Zeus para ${o.proveedorNombre} (solo PDF)`} onSeleccionar={(url) => { actualizarOrden(i, { archivoOriginalUrl: url, archivoFirmadoUrl: "", fecha: "", usuario: "", cargadaPor: currentUser.nombre, cargadaEn: ahoraISO() }); avisarOrdenCargada(o.proveedorNombre); }} carpeta="ordenes-originales" soloPdf />
          ) : (
            !o.archivoOriginalUrl && <span className="text-[11px] text-amber-600">Pendiente de que Compras adjunte la orden de compra de Zeus.</span>
          )}
          <PlanPagoAnexoProveedor solicitud={solicitud} orden={o} />
          {o.archivoOriginalUrl && !o.archivoFirmadoUrl && (
            <div className="bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2 text-xs text-emerald-700 flex items-start gap-2">
              <CheckCircle2 size={15} className="mt-0.5 shrink-0" />
              <div>
                <div className="font-medium">Transacción registrada: {solicitud.tipo === "servicio" ? "orden de servicio generada" : "orden de compra de Zeus cargada"} correctamente{o.cargadaPor ? ` por ${o.cargadaPor}` : ""}{o.cargadaEn ? ` el ${new Date(o.cargadaEn).toLocaleString("es-CO", { dateStyle: "short", timeStyle: "short" })}` : ""}.</div>
                <div className="text-emerald-600">Queda pendiente de la firma de Dirección Financiera. <EnlacePrivado path={o.archivoOriginalUrl} className="underline">Ver documento</EnlacePrivado></div>
              </div>
            </div>
          )}
          {o.archivoOriginalUrl && (
            o.archivoFirmadoUrl ? (
              <div className="text-xs text-emerald-700 flex items-center gap-2"><CheckCircle2 size={13} /> Firmada por {o.usuario} el {o.fecha}. <EnlacePrivado path={o.archivoFirmadoUrl} className="underline">Ver PDF firmado</EnlacePrivado></div>
            ) : puedeAprobarFinanciera(currentUser) ? (
              <div>
                <div className="text-[11px] text-slate-500 mb-1">{currentUser.firmaFotoUrl ? "Se estampará tu firma guardada en \"Mi perfil\" en cada hoja del documento, junto a tu nombre, cargo y empresa." : "Sin foto de firma guardada — se firmará cada hoja solo con nombre, cargo y empresa."}</div>
                <button onClick={() => firmarOrden(i)} disabled={firmandoIdx === i} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-50 flex items-center gap-1"><PenTool size={12} /> {firmandoIdx === i ? "Firmando..." : "Firmar como Dirección Financiera"}</button>
              </div>
            ) : (
              <div className="text-xs text-amber-600">Pendiente de firma de Dirección Financiera.</div>
            )
          )}
        </div>
      ))}
    </SeccionColapsable>
  );
}

// permite a Compras reenviar por correo una orden ya firmada (ej. si el proveedor la perdió o no llegó)
function ReenviarOrdenesPanel({ solicitud, proveedores, guardarProveedor, empresa, currentUser, abierto, onToggle }) {
  const [seleccionadas, setSeleccionadas] = useState([]);
  const [correosManual, setCorreosManual] = useState({}); // { idx: { c1: "", c2: "" } }
  const [enviando, setEnviando] = useState(false);
  const [mensaje, setMensaje] = useState("");
  if (!puedeGestionarCotizaciones(currentUser)) return null;
  if (!["oc_enviada", "recepcion", "completada"].includes(solicitud.status)) return null;

  const ordenesFirmadas = (solicitud.ocEnviada.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl);
  if (!ordenesFirmadas.length) return null;

  const alternar = (idx) => setSeleccionadas((prev) => prev.includes(idx) ? prev.filter((x) => x !== idx) : [...prev, idx]);
  const setManual = (idx, campo, val) => setCorreosManual((prev) => ({ ...prev, [idx]: { ...prev[idx], [campo]: val } }));

  const reenviar = async () => {
    setEnviando(true);
    let enviados = 0, sinCorreo = 0;
    for (const idx of seleccionadas) {
      const orden = ordenesFirmadas[idx];
      const prov = buscarProveedorDeOrden(orden, proveedores);
      const manual1 = (correosManual[idx]?.c1 || "").trim();
      const manual2 = (correosManual[idx]?.c2 || "").trim();
      const correos = correosDe(prov).length ? correosDe(prov) : [manual1, manual2].filter(Boolean);
      if (!correos.length) { sinCorreo++; continue; }
      const url = await obtenerUrlFirmada(orden.archivoFirmadoUrl, 604800);
      if (url) {
        await enviarCorreo(
          correos,
          `Reenvío — Solicitud de compra / orden de servicio ${solicitud.folio}`,
          `<p>Hola ${prov?.nombre || orden.proveedorNombre},</p><p>Te reenviamos el enlace de la solicitud de compra / orden de servicio <b>${solicitud.folio}</b> a nombre de ${empresa?.nombre || ""}.</p><p><a href="${url}">Ver / descargar la orden firmada</a></p><p>Este enlace estará disponible por 7 días.</p>`
        );
        enviados++;
        // si los correos se escribieron a mano y el proveedor existe sin correo, los guardamos para la próxima vez
        if (!correosDe(prov).length && guardarProveedor && prov) {
          await guardarProveedor({ ...prov, email: manual1, email2: manual2 });
        }
      }
    }
    setEnviando(false);
    setSeleccionadas([]);
    setMensaje(`${enviados} correo(s) reenviado(s)${sinCorreo ? `. ${sinCorreo} sin correo (escríbelo abajo para poder enviarlo).` : "."}`);
    setTimeout(() => setMensaje(""), 5000);
  };

  return (
    <SeccionColapsable icono={Send} titulo="Reenviar orden(es) firmada(s) al proveedor" descripcion="Solo visible para Compras. Útil si el proveedor no recibió el correo o lo perdió." abierto={abierto} onToggle={onToggle}>
      {ordenesFirmadas.map((o, idx) => {
        const prov = buscarProveedorDeOrden(o, proveedores);
        return (
          <div key={idx} className="flex items-center gap-2 text-sm text-slate-700 border border-slate-200 rounded-md px-3 py-2">
            <input type="checkbox" checked={seleccionadas.includes(idx)} onChange={() => alternar(idx)} />
            <span>{o.proveedorNombre}</span>
            {correosDe(prov).length ? (
              <span className="text-[11px] text-slate-400 ml-auto">{correosDe(prov).join(" · ")}</span>
            ) : (
              <div className="ml-auto flex gap-1.5">
                <input
                  type="email"
                  placeholder="Correo del proveedor"
                  value={correosManual[idx]?.c1 || ""}
                  onChange={(e) => setManual(idx, "c1", e.target.value)}
                  onClick={(e) => e.stopPropagation()}
                  className="border border-slate-200 rounded-md px-2 py-1 text-xs w-48"
                />
                <input
                  type="email"
                  placeholder="Correo adicional (opcional)"
                  value={correosManual[idx]?.c2 || ""}
                  onChange={(e) => setManual(idx, "c2", e.target.value)}
                  onClick={(e) => e.stopPropagation()}
                  className="border border-slate-200 rounded-md px-2 py-1 text-xs w-48"
                />
              </div>
            )}
          </div>
        );
      })}
      <button onClick={reenviar} disabled={!seleccionadas.length || enviando} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40">{enviando ? "Enviando..." : `Reenviar (${seleccionadas.length})`}</button>
      {mensaje && <div className="text-[11px] text-emerald-600">{mensaje}</div>}
    </SeccionColapsable>
  );
}


// permite registrar que una orden ya enviada se CANCELÓ o se CAMBIÓ (precio, cantidades, alcance...) — para que quede
// visible tanto en la solicitud como en el reporte de "Órdenes enviadas" y no se pierda de vista en la contabilidad
// solo en "Orden generada" (aún sin enviar al proveedor): permite a Compras / Administrador devolverla a cotización para corregir un valor
function DevolverOrdenPanel({ solicitud, currentUser, onDevolver }) {
  const [abierto, setAbierto] = useState(false);
  const [motivo, setMotivo] = useState("");
  if (solicitud.status !== "orden") return null;
  if (!(puedeGestionarCotizaciones(currentUser) || currentUser.rol === "Administrador")) return null;
  const confirmar = () => {
    if (!motivo.trim()) { alert("Escribe brevemente qué hay que corregir (motivo)."); return; }
    if (!confirm(`Esto devuelve ${solicitud.folio} a "Revisión y cotizaciones": la orden generada se archiva, Compras corrige la cotización y Dirección Financiera / Gerencia deberán aprobar de nuevo antes de generar la orden. ¿Continuar?`)) return;
    onDevolver(motivo.trim()); setAbierto(false); setMotivo("");
  };
  return (
    <div className="border border-amber-300 bg-amber-50 rounded-lg px-3 py-2 text-sm space-y-2">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <span className="text-amber-900">¿Hay que corregir un valor de la cotización? Mientras la orden no se envíe al proveedor puedes devolverla.</span>
        {!abierto && <button onClick={() => setAbierto(true)} className="text-xs bg-amber-600 text-white px-3 py-1 rounded-md font-medium">Devolver a cotización</button>}
      </div>
      {abierto && (
        <div className="space-y-1.5">
          <textarea value={motivo} onChange={(e) => setMotivo(e.target.value)} rows={2} placeholder="¿Qué hay que corregir? (ej. valor de Prosegur mal digitado)" className="w-full border border-amber-200 rounded-md px-2 py-1.5 text-xs bg-white" />
          <div className="flex gap-2">
            <button onClick={confirmar} className="text-xs bg-amber-600 text-white px-2.5 py-1 rounded-md font-medium">Devolver y reabrir cotización</button>
            <button onClick={() => { setAbierto(false); setMotivo(""); }} className="text-xs text-slate-500 px-2.5 py-1">Cancelar</button>
          </div>
        </div>
      )}
    </div>
  );
}

function EstadoOrdenPanel({ solicitud, proveedores, currentUser, onGuardar, onReabrirPorCambio, abierto, onToggle }) {
  const [editando, setEditando] = useState(null); // idx de la orden que se está editando, o null
  const [motivo, setMotivo] = useState("");
  if (!puedeGestionarCotizaciones(currentUser) && !puedeAprobarFinanciera(currentUser)) return null;
  if (!["oc_enviada", "recepcion"].includes(solicitud.status)) return null;

  const ordenesFirmadas = (solicitud.ocEnviada.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl);
  if (!ordenesFirmadas.length) return null;

  // "Cancelada" solo deja una marca informativa (la orden con este proveedor no sigue, sin más trámite).
  // "Cambiada" sí es consecuente: implica que el precio, la cantidad o el alcance cambiaron, así que la solicitud
  // se REABRE a Revisión y cotizaciones — Compras vuelve a cotizar y hay que volver a aprobar y generar la orden.
  const marcarCancelada = (idx) => {
    if (!motivo.trim()) { alert("Escribe brevemente qué pasó (motivo de la cancelación)."); return; }
    const copia = solicitud.ocEnviada.ordenesProveedor.map((o) => (o === ordenesFirmadas[idx] ? { ...o, estadoOrden: "cancelada", notaEstadoOrden: motivo.trim(), estadoOrdenPor: currentUser.nombre, estadoOrdenFecha: hoy() } : o));
    onGuardar({ ordenesProveedor: copia });
    setEditando(null); setMotivo("");
  };
  const volverAEnviada = (idx) => {
    const copia = solicitud.ocEnviada.ordenesProveedor.map((o) => (o === ordenesFirmadas[idx] ? { ...o, estadoOrden: "enviada", notaEstadoOrden: "" } : o));
    onGuardar({ ordenesProveedor: copia });
  };
  const marcarCambiada = (idx) => {
    if (!motivo.trim()) { alert("Escribe brevemente qué cambió (motivo)."); return; }
    if (!confirm(`Esto REABRE la solicitud ${solicitud.folio}: vuelve a "Revisión y cotizaciones" y Dirección Financiera / Gerencia deberán volver a aprobar antes de generar una nueva orden. ¿Continuar?`)) return;
    onReabrirPorCambio(ordenesFirmadas[idx], motivo.trim());
    setEditando(null); setMotivo("");
  };

  const ETIQUETA = { cancelada: "Cancelada", cambiada: "Cambiada" };
  const TONO = { cancelada: "red", cambiada: "amber" };

  return (
    <SeccionColapsable icono={XCircle} titulo="Estado de la orden" descripcion="Si una orden ya enviada se cancela, se registra aquí (nota informativa). Si cambia (precio, cantidades, alcance...), la solicitud se reabre para rehacer cotización, aprobaciones y orden." abierto={abierto} onToggle={onToggle}>
      {ordenesFirmadas.map((o, idx) => (
        <div key={idx} className="border border-slate-200 rounded-lg p-3 space-y-2">
          <div className="flex items-center justify-between flex-wrap gap-2">
            <span className="text-sm font-medium text-slate-700 flex items-center gap-2"><Truck size={13} /> {o.proveedorNombre}</span>
            {o.estadoOrden && o.estadoOrden !== "enviada" ? (
              <Badge tone={TONO[o.estadoOrden]}>{ETIQUETA[o.estadoOrden]}</Badge>
            ) : (
              <Badge tone="green">Enviada</Badge>
            )}
          </div>
          {o.estadoOrden && o.estadoOrden !== "enviada" && (
            <div className="text-[11px] text-slate-500">{o.notaEstadoOrden}{o.estadoOrdenPor ? ` — ${o.estadoOrdenPor}, ${o.estadoOrdenFecha}` : ""}</div>
          )}
          {editando === idx ? (
            <div className="space-y-1.5">
              <textarea value={motivo} onChange={(e) => setMotivo(e.target.value)} rows={2} placeholder="¿Qué pasó? (ej. el proveedor no tenía stock, cambió el precio acordado...)" className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
              <div className="flex gap-2 flex-wrap">
                <button onClick={() => marcarCancelada(idx)} className="text-xs bg-rose-600 text-white px-2.5 py-1 rounded-md font-medium">Marcar como cancelada</button>
                <button onClick={() => marcarCambiada(idx)} className="text-xs bg-amber-600 text-white px-2.5 py-1 rounded-md font-medium">Marcar como cambiada (reabre la solicitud)</button>
                <button onClick={() => { setEditando(null); setMotivo(""); }} className="text-xs text-slate-500 px-2.5 py-1">Cancelar</button>
              </div>
            </div>
          ) : (
            <div className="flex gap-2">
              <button onClick={() => { setEditando(idx); setMotivo(o.notaEstadoOrden || ""); }} className="text-xs text-slate-500 underline">{o.estadoOrden === "cancelada" ? "Editar" : "Registrar cancelación o cambio"}</button>
              {o.estadoOrden === "cancelada" && <button onClick={() => volverAEnviada(idx)} className="text-xs text-slate-500 underline">Volver a “Enviada”</button>}
            </div>
          )}
        </div>
      ))}
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   RECEPCIÓN
--------------------------------------------------------- */
/* ---------------------------------------------------------
   EVALUACIÓN POSTERIOR A LA RECEPCIÓN (obligatoria para completar)
--------------------------------------------------------- */
function CalificacionSelect({ value, onChange, disabled }) {
  const val = value || 1;
  const pct = ((val - 1) / 9) * 100;
  return (
    <div className="flex items-center gap-2 w-full max-w-[190px] shrink-0">
      <input
        type="range"
        min="1"
        max="10"
        step="1"
        value={val}
        disabled={disabled}
        onChange={(e) => onChange(Number(e.target.value))}
        title={value ? `Calificación: ${value}` : "Desliza para calificar"}
        className="flex-1 h-1.5 rounded-full appearance-none cursor-pointer disabled:cursor-not-allowed accent-indigo-600"
        style={{ background: `linear-gradient(to right, var(--color-indigo-600) ${value ? pct : 0}%, #e2e8f0 ${value ? pct : 0}%)` }}
      />
      <span className={`text-xs font-semibold w-4 text-center shrink-0 ${value ? "text-indigo-600" : "text-slate-300"}`}>{value || "—"}</span>
    </div>
  );
}


// filas de la matriz de resultados de una evaluación (formato nuevo o anterior), para el PDF y el correo
function filasMatrizEvaluacion(ev) {
  if (esEvaluacionV2(ev.criterios)) {
    return CRITERIOS_EVAL_V2.map((c) => {
      const v = ev.criterios?.[c.key];
      return { grupo: c.sistema, criterio: `${c.key} - ${c.texto}`, calificacion: ETIQUETA_CALIFICACION_V2[v] || "", peso: `${Math.round(c.peso * 100)}%`, aporte: `${((FACTOR_CALIFICACION_V2[v] ?? 0) * c.peso * 100).toFixed(1)}%` };
    });
  }
  return CRITERIOS_EVALUACION.map((c) => {
    const cal = parseFloat(ev.criterios?.[c.key]) || 0;
    return { grupo: c.componente, criterio: c.texto, calificacion: cal ? `${cal} / 10` : "", peso: `${Math.round(c.peso * 100)}%`, aporte: `${cal ? ((cal / 10) * c.peso * 100).toFixed(1) : "0.0"}%` };
  });
}
const escHtml = (t) => String(t ?? "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function htmlResultadoEvaluacion({ ev, solicitud, empresa, evaluador, pct, clas, urlPdf }) {
  const filas = filasMatrizEvaluacion(ev);
  const colorRes = clas.tone === "green" ? "#0f7a3d" : clas.tone === "amber" ? "#b7740a" : "#bf2626";
  const celda = "border:1px solid #d4d4d8;padding:6px 8px;font-size:13px;";
  const tabla = `<table style="border-collapse:collapse;width:100%;margin:12px 0"><tr style="background:#f4f4f5"><th style="${celda}text-align:left">Grupo</th><th style="${celda}text-align:left">Criterio</th><th style="${celda}text-align:left">Calificación</th><th style="${celda}">Peso</th><th style="${celda}">Aporte</th></tr>${filas.map((f) => `<tr><td style="${celda}">${escHtml(f.grupo)}</td><td style="${celda}">${escHtml(f.criterio)}</td><td style="${celda}">${escHtml(f.calificacion)}</td><td style="${celda}text-align:center">${f.peso}</td><td style="${celda}text-align:center">${f.aporte}</td></tr>`).join("")}</table>`;
  return `<p>Cordial saludo,</p><p>Se completó la evaluación de <b>${escHtml(ev.proveedorNombre)}</b> correspondiente a la solicitud <b>${escHtml(solicitud.folio)}</b> de ${escHtml(empresa?.nombre || "")}.</p>`
    + `<p style="font-size:16px"><b>Resultado final: <span style="color:${colorRes}">${pct.toFixed(1)}% — ${escHtml(clas.texto)}</span></b></p>`
    + tabla
    + (ESCALA_CONFIABILIDAD[clas.texto] ? `<p><b>Acción:</b> ${escHtml(ESCALA_CONFIABILIDAD[clas.texto].accion)}</p>` : "")
    + (ev.observaciones ? `<p><b>Observaciones:</b> ${escHtml(ev.observaciones)}</p>` : "")
    + (urlPdf ? `<p><a href="${urlPdf}">Descargar el resultado en PDF</a> (el enlace estará disponible por 7 días)</p>` : "")
    + `<p>Evaluación realizada por ${escHtml(evaluador)}.</p>`;
}

// genera y descarga el Excel del "Registro Selección y Evaluación de Proveedores" con los datos ya diligenciados
function descargarExcelEvaluacion(ev, solicitud) {
  const filas = [];
  filas.push(["REGISTRO SELECCIÓN Y EVALUACIÓN DE PROVEEDORES"]);
  filas.push([]);
  filas.push(["PROVEEDOR (Razón Social):", ev.proveedorNombre]);
  filas.push(["TIPO DE PROVEEDOR:", ev.tipoProveedor === "compra" ? "Compra" : ev.tipoProveedor === "servicio" ? "Servicio" : "Trabajo"]);
  filas.push(["FECHA DE SELECCIÓN:", ev.fechaSeleccion, "NIT:", ev.nit, "CC:", ev.cc]);
  filas.push(["FECHA DE EVALUACIÓN:", ev.fechaEvaluacion]);
  filas.push(["CIUDAD:", ev.ciudad, "DIRECCIÓN:", ev.direccion]);
  filas.push(["REPRESENTANTE LEGAL:", ev.representanteLegal, "TELÉFONO:", ev.telefono]);
  filas.push(["FAX:", ev.fax, "EMAIL:", ev.email]);
  filas.push([]);
  filas.push(["SERVICIOS QUE PRESTA", ev.serviciosPresta]);
  filas.push(["DESCRIPCIÓN", ev.descripcion]);
  filas.push(["MARCA", ev.marca]);
  filas.push([]);
  filas.push([]);
  if (esEvaluacionV2(ev.criterios)) {
    filas.push(["N.º", "SISTEMA", "CRITERIO", "CALIFICACIÓN", "PESO", "%"]);
    CRITERIOS_EVAL_V2.forEach((c) => {
      const v = ev.criterios?.[c.key];
      filas.push([c.key, c.sistema, c.texto, ETIQUETA_CALIFICACION_V2[v] || "", c.peso, (FACTOR_CALIFICACION_V2[v] ?? 0) * c.peso]);
    });
    filas.push(["", "Peso del sistema: Calidad 40% · SST 30% · Ambiental 30%"]);
  } else {
  filas.push(["COMPONENTE", "SUBCOMPONENTE", "CRITERIO", "CALIFICACIÓN (1-10)", "PONDERACIÓN", "%"]);
  CRITERIOS_EVALUACION.forEach((c) => {
    const cal = parseFloat(ev.criterios?.[c.key]) || 0;
    filas.push([c.componente, c.subcomponente, c.texto, cal, c.peso, cal ? ((cal / 10) * c.peso) : 0]);
  });
  }
  const pct = puntajeEvaluacion(ev.criterios) * 100;
  const clas = clasificacionConfianza(pct);
  filas.push([]);
  filas.push(["RESULTADO (%)", pct.toFixed(1)]);
  filas.push(["CLASIFICACIÓN", clas.texto]);
  filas.push(["Rangos:", "Poco Confiable ≤ 50%", "Medio Confiable 51%-79%", "Confiable ≥ 80%"]);
  if (esEvaluacionV2(ev.criterios)) {
    filas.push(["Acción:", ESCALA_CONFIABILIDAD[clas.texto].accion]);
    filas.push(["Seguimiento:", ESCALA_CONFIABILIDAD[clas.texto].seguimiento]);
  }
  filas.push([]);
  filas.push(["OBSERVACIONES:", ev.observaciones || ""]);
  filas.push([]);
  filas.push(["Aprobado por (cargo):", ev.aprobadoPorCargo || ""]);
  filas.push(["Realizado por:", ev.firmaRealizada?.nombre || ""]);
  filas.push(["Cargo:", ev.firmaRealizada?.cargo || ""]);
  filas.push(["Empresa:", ev.firmaRealizada?.empresa || ""]);
  filas.push(["Fecha firma:", ev.firmaRealizada?.fecha || ""]);
  filas.push(["Solicitud:", solicitud.folio]);

  const hoja = XLSX.utils.aoa_to_sheet(filas);
  hoja["!cols"] = [{ wch: 32 }, { wch: 30 }, { wch: 45 }, { wch: 16 }, { wch: 12 }, { wch: 10 }];
  const libro = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(libro, hoja, "Evaluación");
  XLSX.writeFile(libro, `Evaluacion_Proveedor_${(ev.proveedorNombre || "").replace(/[^a-zA-Z0-9]/g, "_")}_${solicitud.folio}.xlsx`);
}

// permite corregir/agregar el plan de pagos sugerido después de reabrir una solicitud rechazada
// (el mismo Sí/No y campos que existen al crearla, pero editable desde el detalle)
function EvaluacionPanel({ solicitud, empresa, proveedores, usuarios = [], currentUser, onGuardar, abierto, onToggle }) {
  const { mostrar: mostrarToast } = useToast();
  const [reevaluando, setReevaluando] = useState(false);
  const [ev, setEv] = useState({ ...evaluacionProveedorVacia(), ...solicitud.evaluacionProveedor });
  // si la solicitud cambia por fuera (ej. otra persona la actualizó), se resincroniza el estado local
  useEffect(() => { setEv({ ...evaluacionProveedorVacia(), ...solicitud.evaluacionProveedor }); }, [solicitud.id, solicitud.evaluacionProveedor?.completada, solicitud.evaluacionProveedor?.fechaCompletado]);

  const esCompras = currentUser.rol === "Compras" || currentUser.rol === "Administrador";
  const yaFinalizada = solicitud.status !== "recepcion";

  // primera vez que se abre: se pre-llena automáticamente con los datos del proveedor adjudicado y de la solicitud
  const proveedorSugerido = proveedores.find((p) => p.id === ev.proveedorId) || proveedores.find((p) => proveedoresAdjudicadosDetalle(solicitud, proveedores).some((n) => mismoProveedor({ proveedorId: p.id }, n)));
  // escribe local al instante (fluido) y guarda en segundo plano, sin bloquear la escritura
  const set = (campo, val) => { const copy = { ...ev, [campo]: val }; setEv(copy); onGuardar(copy); };
  const setCriterio = (key, val) => { const copy = { ...ev, criterios: { ...ev.criterios, [key]: val } }; setEv(copy); onGuardar(copy); };

  // rellena todos los campos con los datos de un proveedor del catálogo — se usa tanto en la
  // detección automática como cuando Compras lo elige manualmente (respaldo si la detección falla)
  const aplicarProveedor = (proveedor) => {
    const fechaComparativo = solicitud.historialEstados?.find((h) => h.status === "comparativo")?.fecha;
    const copy = {
      ...ev,
      proveedorId: proveedor.id,
      proveedorNombre: proveedor.nombre,
      tipoProveedor: proveedor.tipoProveedor || solicitud.tipo,
      nit: proveedor.nit || "",
      ciudad: proveedor.ciudad || "",
      direccion: proveedor.direccion || "",
      telefono: proveedor.telefono || "",
      representanteLegal: proveedor.representanteLegal || "",
      email: proveedor.email || "",
      fechaSeleccion: ev.fechaSeleccion || (fechaComparativo ? fechaComparativo.slice(0, 10) : solicitud.fechaCreacion) || "",
      fechaEvaluacion: ev.fechaEvaluacion || hoy(),
      serviciosPresta: ev.serviciosPresta || proveedor.actividadEconomica || "",
      descripcion: ev.descripcion || solicitud.items.map((it) => it.nombre).join(", "),
    };
    setEv(copy);
    onGuardar(copy);
  };

  useEffect(() => {
    if (esCompras && !ev.completada && !ev.proveedorId && proveedorSugerido) aplicarProveedor(proveedorSugerido);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [proveedorSugerido?.id, esCompras]);

  // la evaluación es responsabilidad exclusiva de Compras — nadie más la ve, ni en solo lectura
  if (!esCompras) return null;

  const pct = puntajeEvaluacion(ev.criterios) * 100;
  const clas = clasificacionConfianza(pct);
  // ya completada (solicitud finalizada) y sin haber pedido reevaluar → solo lectura
  const disabled = !esCompras || (yaFinalizada && !reevaluando);
  const esRegistroViejoVacio = yaFinalizada && !ev.completada; // solicitudes completadas antes de este formato, sin diligenciar

  const guardarEvaluacion = async () => {
    const firma = { nombre: currentUser.nombre, cargo: currentUser.cargo || "", empresa: empresa?.nombre || "", fecha: hoy(), fotoUrl: currentUser.firmaFotoUrl || null };
    const evFinal = { ...ev, completada: true, fechaCompletado: hoy(), fechaEvaluacion: ev.fechaEvaluacion || hoy(), firmaRealizada: firma };
    const pctF = puntajeEvaluacion(evFinal.criterios) * 100;
    const clasF = clasificacionConfianza(pctF);
    // PDF con la matriz de resultados y el resultado final: se guarda en la solicitud y se envía por correo
    let rutaPdf = "";
    try {
      let logoBytes = null;
      if (empresa?.logoUrl) { try { const rl = await fetch(empresa.logoUrl); if (rl.ok) logoBytes = new Uint8Array(await rl.arrayBuffer()); } catch { /* sin logo */ } }
      const bytes = await generarEvaluacionPDF({
        empresa: empresa?.nombre, proveedor: evFinal.proveedorNombre, nit: evFinal.nit, folio: solicitud.folio,
        tipo: evFinal.tipoProveedor === "compra" ? "Compra" : evFinal.tipoProveedor === "servicio" ? "Servicio" : "Trabajo",
        fechaEvaluacion: evFinal.fechaEvaluacion, evaluador: currentUser.nombre, cargoEvaluador: currentUser.cargo || "",
        filas: filasMatrizEvaluacion(evFinal), resultado: `${pctF.toFixed(1)}%`, clasificacion: clasF.texto,
        accion: ESCALA_CONFIABILIDAD[clasF.texto]?.accion || "", seguimiento: ESCALA_CONFIABILIDAD[clasF.texto]?.seguimiento || "", observaciones: evFinal.observaciones, logoBytes,
      });
      rutaPdf = (await subirBytes(bytes, `Evaluacion_${(evFinal.proveedorNombre || "Proveedor").replace(/[^a-zA-Z0-9]/g, "_")}_${solicitud.folio}.pdf`, "evaluaciones")) || "";
    } catch (e) { console.error("Error generando el PDF de la evaluación:", e); }
    onGuardar(rutaPdf ? { ...evFinal, pdfResultadoUrl: rutaPdf } : evFinal);
    setReevaluando(false);
    // correo automático con la matriz y el resultado final (PDF por enlace): al proveedor, con copia al solicitante y a quien evaluó
    const prov = proveedores.find((p) => p.id === evFinal.proveedorId);
    const correosProv = correosDe(prov).length ? correosDe(prov) : [(evFinal.email || "").trim()].filter(Boolean);
    const copias = [usuarios.find((u) => u.id === solicitud.solicitanteId)?.email, currentUser.email].map((e) => (e || "").trim()).filter(Boolean);
    const destinatarios = [...new Set([...correosProv, ...copias])];
    if (destinatarios.length) {
      const urlPdf = rutaPdf ? await obtenerUrlFirmada(rutaPdf, 604800) : null;
      enviarCorreo(destinatarios, `Resultado de la evaluación de proveedor — ${evFinal.proveedorNombre} (${solicitud.folio})`, htmlResultadoEvaluacion({ ev: evFinal, solicitud, empresa, evaluador: currentUser.nombre, pct: pctF, clas: clasF, urlPdf }));
    }
    mostrarToast(correosProv.length ? `Evaluación guardada y resultado enviado por correo a ${correosProv.join(", ")}` : "Evaluación guardada. El proveedor no tiene correo registrado: el resultado solo se envió al solicitante y a ti.", correosProv.length ? "ok" : "alerta", correosProv.length ? undefined : { duracion: 9000 });
  };

  const grupos = [];
  CRITERIOS_EVALUACION.forEach((c) => {
    let g = grupos.find((x) => x.componente === c.componente && x.subcomponente === c.subcomponente);
    if (!g) { g = { componente: c.componente, subcomponente: c.subcomponente, items: [] }; grupos.push(g); }
    g.items.push(c);
  });

  return (
    <SeccionColapsable icono={Award} titulo="Evaluación de proveedor" descripcion={!yaFinalizada ? <span className="text-amber-600">Obligatoria para completar — la hace Compras.</span> : undefined} insignia={yaFinalizada && ev.completada && !reevaluando ? <Badge tone="green">Diligenciada</Badge> : null} acciones={<div className="flex items-center gap-2">
          {ev.completada && <button onClick={() => descargarExcelEvaluacion(ev, solicitud)} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><FileText size={13} /> Descargar Excel</button>}
          {yaFinalizada && esCompras && !reevaluando && <button onClick={() => setReevaluando(true)} className="text-xs text-indigo-600 underline">{ev.completada ? "Reevaluar" : "Diligenciar ahora"}</button>}
        </div>} abierto={abierto} onToggle={onToggle}>

      {esRegistroViejoVacio && !reevaluando && (
        <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">
          Esta solicitud se completó antes de este formato de evaluación, así que quedó sin diligenciar. Usa "Diligenciar ahora" para llenarla con la información disponible.
        </div>
      )}

      {!disabled && (
        <div>
          <label className="text-xs text-slate-500 block mb-1">Proveedor a evaluar (elígelo si no se detectó solo)</label>
          <select disabled={disabled} value={ev.proveedorId || ""} onChange={(e) => { const p = proveedores.find((x) => x.id === e.target.value); if (p) aplicarProveedor(p); }} className="w-full max-w-sm border border-slate-200 rounded-md px-2 py-1.5 text-sm">
            <option value="">— Elegir del catálogo —</option>
            {proveedores.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
          </select>
        </div>
      )}

      {/* DATOS DEL PROVEEDOR */}
      <div className="border border-slate-200 rounded-lg p-3 space-y-2">
        <div className="text-sm font-medium text-slate-700">Datos del proveedor</div>
        <div className="grid grid-cols-2 md:grid-cols-3 gap-2 text-xs">
          <div><label className="text-slate-500 block mb-0.5">Razón social</label><input disabled={disabled} value={ev.proveedorNombre} onChange={(e) => set("proveedorNombre", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Tipo de proveedor</label><select disabled={disabled} value={ev.tipoProveedor} onChange={(e) => set("tipoProveedor", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50"><option value="">—</option><option value="compra">Compra</option><option value="servicio">Servicio</option><option value="trabajo">Trabajo</option></select></div>
          <div><label className="text-slate-500 block mb-0.5">NIT</label><input disabled={disabled} value={ev.nit} onChange={(e) => set("nit", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Fecha de selección</label><InputFecha disabled={disabled} value={ev.fechaSeleccion} onChange={(v) => set("fechaSeleccion", v)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Fecha de evaluación</label><InputFecha disabled={disabled} value={ev.fechaEvaluacion} onChange={(v) => set("fechaEvaluacion", v)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Ciudad</label><input disabled={disabled} value={ev.ciudad} onChange={(e) => set("ciudad", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div className="col-span-2"><label className="text-slate-500 block mb-0.5">Dirección</label><input disabled={disabled} value={ev.direccion} onChange={(e) => set("direccion", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Representante legal</label><input disabled={disabled} value={ev.representanteLegal} onChange={(e) => set("representanteLegal", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Teléfono</label><input disabled={disabled} value={ev.telefono} onChange={(e) => set("telefono", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div><label className="text-slate-500 block mb-0.5">Email</label><input disabled={disabled} value={ev.email} onChange={(e) => set("email", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
          <div className="col-span-2 md:col-span-3"><label className="text-slate-500 block mb-0.5">Servicios que presta / descripción</label><input disabled={disabled} value={ev.serviciosPresta} onChange={(e) => set("serviciosPresta", e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 disabled:bg-slate-50" /></div>
        </div>
      </div>

      {/* CRITERIOS PONDERADOS */}
      {esEvaluacionV2(ev.criterios) ? (
      <div className="border border-slate-200 rounded-lg p-3 space-y-3">
        <div>
          <div className="text-sm font-medium text-slate-700">Criterios de reevaluación (Calidad · SST · Ambiental)</div>
          <div className="text-[11px] text-slate-400">Elige para cada criterio si el proveedor Cumple (100%), cumple Parcialmente (50%) o No cumple (0%). Cada opción dice qué significa.</div>
        </div>
        {["Calidad", "SST", "Ambiental"].map((sis) => (
          <div key={sis} className="space-y-2">
            <div className="text-[11px] font-semibold text-slate-600 uppercase tracking-wide">{sis} <span className="font-normal text-slate-400 normal-case">— peso del sistema {(PESO_SISTEMA_EVAL[sis] * 100).toFixed(0)}%</span></div>
            {CRITERIOS_EVAL_V2.filter((c) => c.sistema === sis).map((c) => (
              <div key={c.key} className="border border-slate-200 rounded-md p-2.5 bg-white">
                <div className="text-xs font-medium text-slate-700 mb-1.5"><span className="text-slate-400 mr-1">{c.key}</span>{c.texto} <span className="text-slate-400 font-normal">(peso {(c.peso * 100).toFixed(0)}%)</span></div>
                <div className="grid grid-cols-1 md:grid-cols-3 gap-1.5">
                  {[["cumple", c.cumple, "emerald"], ["parcial", c.parcial, "amber"], ["no_cumple", c.noCumple, "rose"]].map(([val, desc, tono]) => {
                    const sel = ev.criterios?.[c.key] === val;
                    const clasesSel = { emerald: "border-emerald-400 bg-emerald-50", amber: "border-amber-400 bg-amber-50", rose: "border-rose-400 bg-rose-50" }[tono];
                    return (
                      <button key={val} type="button" disabled={disabled} onClick={() => setCriterio(c.key, val)} className={`text-left rounded-md border px-2 py-1.5 text-[11px] leading-snug disabled:cursor-default ${sel ? clasesSel : "border-slate-200 hover:bg-slate-50"}`}>
                        <div className={`font-semibold mb-0.5 ${sel ? "text-slate-800" : "text-slate-500"}`}>{sel ? "● " : "○ "}{ETIQUETA_CALIFICACION_V2[val]}</div>
                        <div className="text-slate-500">{desc}</div>
                      </button>
                    );
                  })}
                </div>
              </div>
            ))}
          </div>
        ))}
        <div className="border-t border-slate-200 pt-2 flex items-center justify-between">
          <div className="text-sm text-slate-600">Resultado: <b className="text-slate-800">{pct.toFixed(1)}%</b></div>
          <Badge tone={clas.tone}>{clas.texto}</Badge>
        </div>
        {evaluacionProveedorCompleta(ev) && (
          <div className="text-[11px] bg-slate-50 border border-slate-200 rounded-md p-2 space-y-0.5">
            <div><b>Acción:</b> {ESCALA_CONFIABILIDAD[clas.texto].accion}</div>
            <div><b>Seguimiento:</b> {ESCALA_CONFIABILIDAD[clas.texto].seguimiento}</div>
            {CRITERIOS_EVAL_V2.some((c) => ev.criterios?.[c.key] === "no_cumple") && <div className="text-rose-600">Hay criterios en «No cumple»: infórmalo al proveedor y registra la novedad en las observaciones.</div>}
          </div>
        )}
        <div className="text-[10px] text-slate-400">Poco Confiable ≤ 50% · Medio Confiable 51%-79% · Confiable ≥ 80%</div>
      </div>
      ) : (
      <div className="border border-slate-200 rounded-lg p-3 space-y-3">
        <div className="text-sm font-medium text-slate-700">Criterios de selección y evaluación (1-10) <span className="text-[11px] text-slate-400 font-normal">— evaluación en el formato anterior</span></div>
        {grupos.map((g, gi) => (
          <div key={gi}>
            <div className="text-[11px] font-medium text-slate-500 mb-1">{g.componente} — {g.subcomponente}</div>
            <div className="space-y-1">
              {g.items.map((c) => (
                <div key={c.key} className="flex items-center justify-between gap-2 text-xs">
                  <span className="text-slate-600 flex-1">{c.texto} <span className="text-slate-400">(peso {(c.peso * 100).toFixed(0)}%)</span></span>
                  <CalificacionSelect value={ev.criterios?.[c.key]} onChange={(v) => setCriterio(c.key, v)} disabled={disabled} />
                </div>
              ))}
            </div>
          </div>
        ))}
        <div className="border-t border-slate-200 pt-2 flex items-center justify-between">
          <div className="text-sm text-slate-600">Resultado: <b className="text-slate-800">{pct.toFixed(1)}%</b></div>
          <Badge tone={clas.tone}>{clas.texto}</Badge>
        </div>
        <div className="text-[10px] text-slate-400">Poco Confiable ≤ 50% · Medio Confiable 51%-79% · Confiable ≥ 80%</div>
      </div>
      )}

      <div>
        <label className="text-xs text-slate-500 block mb-1">Observaciones (opcional)</label>
        <textarea value={ev.observaciones} onChange={(e) => set("observaciones", e.target.value)} disabled={disabled} rows={2} className="w-full border border-slate-200 rounded-lg px-3 py-2 text-sm resize-none disabled:bg-slate-50" />
      </div>

      <div>
        <label className="text-xs text-slate-500 block mb-0.5">Aprobado por (cargo)</label>
        <input disabled={disabled} value={ev.aprobadoPorCargo} onChange={(e) => set("aprobadoPorCargo", e.target.value)} className="w-full max-w-xs border border-slate-200 rounded-md px-2 py-1 text-xs disabled:bg-slate-50" />
      </div>

      <div>
        <div className="text-xs text-slate-500 mb-1">Firma de quien realiza la evaluación</div>
        <FirmaBlock rol="evaluación" firma={ev.firmaRealizada} />
        {!disabled && <div className="text-[10px] text-slate-400 mt-1">Se registra automáticamente con tu nombre, cargo y firma guardada en "Mi perfil" al guardar.</div>}
      </div>

      {!disabled && !evaluacionProveedorCompleta(ev) && <div className="text-[11px] text-amber-600">Falta calificar todos los criterios para poder {yaFinalizada ? "guardar" : "completar la solicitud"}.</div>}
      {!disabled && evaluacionProveedorCompleta(ev) && (
        <div className="flex items-center gap-2">
          <button onClick={guardarEvaluacion} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium">Guardar evaluación</button>
          {reevaluando && <button onClick={() => setReevaluando(false)} className="text-xs text-slate-500">Cancelar</button>}
        </div>
      )}
    </SeccionColapsable>
  );
}


function RecepcionPanel({ solicitud, currentUser, usuarios, proveedores = [], onGuardar, crearNotificacion, abierto, onToggle }) {
  const { mostrar: mostrarToast } = useToast();
  const [r, setR] = useState({
    ...solicitud.recepcion,
    archivos: solicitud.recepcion.archivos || (solicitud.recepcion.archivoNombre ? [solicitud.recepcion.archivoNombre] : []),
    // las solicitudes de antes de este cambio traían una sola factura (facturaUrl) — se migra a la lista automáticamente
    facturas: solicitud.recepcion.facturas || (solicitud.recepcion.facturaUrl ? [{ id: nextId(), numero: "", url: solicitud.recepcion.facturaUrl }] : []),
    actas: solicitud.recepcion.actas || [],
  });
  const set = (fields) => { const copy = { ...r, ...fields, usuario: currentUser.nombre, fecha: hoy() }; setR(copy); onGuardar(copy); };
  const agregarArchivo = (url) => set({ archivos: [...r.archivos, url] });
  const quitarArchivo = (i) => set({ archivos: r.archivos.filter((_, idx) => idx !== i) });
  const agregarActa = (url, itemId) => {
    set({ actas: [...r.actas, { id: nextId(), url, ...(itemId ? { itemId } : {}) }] });
    anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud, texto: `Acta de recibo guardada en ${solicitud.folio}`,
      para: usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol)), mensajePara: `${currentUser.nombre} registró un acta de recibo en ${solicitud.folio}.` });
  };
  const quitarActa = (a) => set({ actas: r.actas.filter((x) => x !== a) });
  // facturas parciales: a medida que el proveedor va despachando, puede llegar más de una (2, 3...).
  // si el proveedor adjudicado es persona natural, lo que entrega es una cuenta de cobro, no una factura.
  const adjudicados = proveedoresAdjudicadosDetalle(solicitud, proveedores).map((n) => buscarProveedorDeOrden(n, proveedores));
  const esPersonaNatural = adjudicados.length > 0 && adjudicados.every((p) => p?.personaNatural === "si");
  const etiquetaDoc = esPersonaNatural ? "cuenta de cobro" : "factura";
  const agregarFactura = (url, itemId) => set({ facturas: [...r.facturas, { id: nextId(), numero: "", url, ...(itemId ? { itemId } : {}) }] });
  const quitarFactura = (id) => set({ facturas: r.facturas.filter((f) => f.id !== id) });
  const editarNumeroFactura = (id, numero) => set({ facturas: r.facturas.map((f) => (f.id === id ? { ...f, numero } : f)) });
  const editarComentarioFactura = (id, comentario) => set({ facturas: r.facturas.map((f) => (f.id === id ? { ...f, comentario } : f)) });
  // fecha de vencimiento de la factura: Contabilidad la usa para programar el pago
  const editarVencimientoFactura = (id, vencimiento) => set({ facturas: r.facturas.map((f) => (f.id === id ? { ...f, vencimiento } : f)) });
  // fecha de la factura (la que trae impresa el documento)
  const editarFechaFactura = (id, fecha) => set({ facturas: r.facturas.map((f) => (f.id === id ? { ...f, fecha } : f)) });
  const filaFactura = (f) => (
    <div key={f.id} className="flex items-center gap-1.5">
      <input value={f.numero} onChange={(e) => editarNumeroFactura(f.id, e.target.value)} placeholder="N.° (opcional)" className="w-24 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
      <AdjuntarArchivo nombre={f.url} onSeleccionar={() => {}} />
      <span className="flex items-center gap-1 text-[11px] text-slate-500 shrink-0" title="Fecha de emisión de la factura">Fecha <InputFecha value={f.fecha || ""} onChange={(v) => editarFechaFactura(f.id, v)} className="w-32 border border-slate-200 rounded-md px-2 py-1.5 text-xs" /></span>
      <span className="flex items-center gap-1 text-[11px] text-slate-500 shrink-0" title="Fecha de vencimiento: Contabilidad la tiene en cuenta para programar el pago">Vence <InputFecha value={f.vencimiento || ""} onChange={(v) => editarVencimientoFactura(f.id, v)} className="w-32 border border-slate-200 rounded-md px-2 py-1.5 text-xs" /></span>
      <input defaultValue={f.comentario || ""} onBlur={(e) => { if (e.target.value !== (f.comentario || "")) editarComentarioFactura(f.id, e.target.value); }} placeholder="Comentario de la factura" className="flex-1 min-w-[120px] border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
      <button onClick={() => quitarFactura(f.id)} className="text-slate-400 hover:text-rose-500"><Trash2 size={13} /></button>
    </div>
  );
  const variosItems = (solicitud.items || []).length > 1;
  // OT/OS: se puede recibir con UNA sola factura y/o UNA sola acta para todos los ítems; si se marca, lo que va por ítem se oculta
  const esServ = solicitud.tipo === "servicio";
  const facturaUnica = esServ && variosItems && !!r.facturaUnica;
  const actaUnica = esServ && variosItems && !!r.actaUnica;
  const ocultasFact = facturaUnica ? r.facturas.filter((f) => f.itemId).length : 0;
  const ocultasActa = actaUnica ? r.actas.filter((a) => itemIdActa(a)).length : 0;
  const facturasGenerales = variosItems ? r.facturas.filter((f) => !f.itemId) : r.facturas;
  const actasGenerales = variosItems ? r.actas.filter((a) => !itemIdActa(a)) : r.actas;
  // estadoRecepcion: null (pendiente) | "satisfaccion" | "observaciones" — cualquiera de las dos últimas cuenta
  // como "recibido" para el resto del flujo (avanzar, evaluación); solo cambia si quedó con observaciones o no.
  const estado = r.recibidoSatisfaccion ? (r.tipoRecepcion || "satisfaccion") : null;
  const elegir = (tipo) => {
    // si cambia la forma de recepción, el envío anterior a Compras ya no aplica y se puede volver a enviar
    set({ recibidoSatisfaccion: true, tipoRecepcion: tipo, ...(tipo !== estado ? { enviadoACompras: null } : {}) });
    anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud, texto: tipo === "observaciones" ? `Recepción de ${solicitud.folio} registrada con observaciones` : `Recepción de ${solicitud.folio} registrada a satisfacción`,
      para: usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol)), mensajePara: `${currentUser.nombre} registró la recepción de ${solicitud.folio} ${tipo === "observaciones" ? "con observaciones" : "a satisfacción"}: ya puedes evaluar al proveedor y completar la solicitud.` });
  };

  const enviarACompras = () => {
    const textoTipo = estado === "observaciones" ? "con observaciones" : "a satisfacción";
    const coment = (r.comentario || "").trim();
    const equipoCompras = usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol) && u.email);
    if (equipoCompras.length) {
      enviarCorreo(
        equipoCompras.map((u) => u.email),
        `Recepción ${textoTipo}: ${solicitud.folio}`,
        `<p>Hola,</p><p>${currentUser.nombre} registró la recepción de la solicitud <b>${solicitud.folio}</b> ${textoTipo}${coment ? ":</p><p><i>\"" + coment + "\"</i></p>" : ".</p>"}<p>${estado === "observaciones" ? "Queda pendiente de revisión." : "Ya puedes evaluar al proveedor y completar la solicitud."}</p>`
      );
    }
    usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol)).forEach((u) => crearNotificacion?.(u.id, `${currentUser.nombre} registró la recepción de ${solicitud.folio} ${textoTipo}${coment ? `: "${coment}"` : ""}`, solicitud.id));
    // queda guardado en la solicitud: cualquier usuario que entre después ve que ya se envió, y no el botón
    set({ enviadoACompras: { por: currentUser.nombre, fecha: hoy(), tipo: estado } });
    mostrarToast("Enviado a Compras");
  };

  return (
    <SeccionColapsable icono={PackageCheck} titulo="Recepción" insignia={<>{estado === "satisfaccion" && <Badge tone="green">Recibida a satisfacción</Badge>}{estado === "observaciones" && <Badge tone="amber">Recibida con observaciones</Badge>}{!estado && <Badge tone="amber">Pendiente de recepción</Badge>}</>} abierto={abierto} onToggle={onToggle}>
      <div>
        <label className="text-xs font-medium text-slate-500 mb-1 block">Soportes de recepción (puedes adjuntar varios)</label>
        <div className="space-y-1.5">
          {r.archivos.map((url, i) => (
            <div key={i} className="flex items-center gap-2">
              <AdjuntarArchivo nombre={url} onSeleccionar={() => {}} />
              <button onClick={() => quitarArchivo(i)} className="text-slate-400 hover:text-rose-500"><Trash2 size={13} /></button>
            </div>
          ))}
          <AdjuntarArchivo nombre={null} label={r.archivos.length ? "Adjuntar otro archivo (PDF/foto)" : "Adjuntar soporte de recepción (PDF/foto)"} onSeleccionar={agregarArchivo} />
        </div>
      </div>
      {(solicitud.items || []).length > 1 && (() => {
        const rec = r.itemsRecibidos || {};
        const n = solicitud.items.filter((it) => rec[it.id]?.recibido).length;
        const marcar = (it, v) => set({ itemsRecibidos: { ...rec, [it.id]: v ? { recibido: true, fecha: hoy(), por: currentUser.nombre, nota: rec[it.id]?.nota || "" } : { recibido: false, nota: rec[it.id]?.nota || "" } } });
        const nota = (it, t) => set({ itemsRecibidos: { ...rec, [it.id]: { ...(rec[it.id] || {}), nota: t } } });
        return (
          <div>
            <label className="text-xs font-medium text-slate-500 mb-1 flex items-center gap-2">Recepción por ítem <span className="text-slate-400 font-normal">({n} de {solicitud.items.length} recibidos)</span></label>
            <div className="border border-slate-200 rounded-lg divide-y divide-slate-100">
              {solicitud.items.map((it, i) => (
                <div key={it.id} className="px-3 py-1.5 text-xs space-y-1.5">
                  <div className="flex items-center gap-2 flex-wrap">
                    <label className="flex items-center gap-2 text-slate-700 min-w-[200px]"><input type="checkbox" checked={!!rec[it.id]?.recibido} onChange={(e) => marcar(it, e.target.checked)} /> {i + 1}. {it.nombre} <span className="text-slate-400">({it.cantidad} {it.unidad})</span></label>
                    {rec[it.id]?.recibido && <span className="text-emerald-600">✓ {rec[it.id].fecha}</span>}
                    <input defaultValue={rec[it.id]?.nota || ""} onBlur={(e) => { if (e.target.value !== (rec[it.id]?.nota || "")) nota(it, e.target.value); }} placeholder="Nota (opcional)" className="flex-1 min-w-[140px] border border-slate-200 rounded-md px-2 py-1 text-xs" />
                    {!facturaUnica && <AdjuntarArchivo small nombre={null} label={`+ ${esPersonaNatural ? "Cuenta de cobro" : "Factura"}`} carpeta="facturas" onSeleccionar={(url) => agregarFactura(url, it.id)} />}
                    {!actaUnica && <AdjuntarArchivo small nombre={null} label="+ Acta de recibo" carpeta="actas-trabajo" onSeleccionar={(url) => agregarActa(url, it.id)} />}
                  </div>
                  {((!facturaUnica && r.facturas.some((f) => f.itemId === it.id)) || (!actaUnica && r.actas.some((a) => itemIdActa(a) === it.id))) && (
                    <div className="pl-6 space-y-1.5">
                      {!facturaUnica && r.facturas.filter((f) => f.itemId === it.id).map(filaFactura)}
                      {!actaUnica && r.actas.filter((a) => itemIdActa(a) === it.id).map((a) => (
                        <div key={a.id} className="flex items-center gap-2"><span className="text-[11px] text-slate-500 w-24">Acta de recibo</span><AdjuntarArchivo nombre={urlActa(a)} onSeleccionar={() => {}} descargable /><button onClick={() => quitarActa(a)} className="text-slate-400 hover:text-rose-500"><Trash2 size={13} /></button></div>
                      ))}
                    </div>
                  )}
                </div>
              ))}
            </div>
          </div>
        );
      })()}
      <div className="grid sm:grid-cols-2 gap-3">
        <div>
          {esServ && variosItems && (
            <label className="flex items-center gap-2 text-xs text-slate-700 mb-1.5 cursor-pointer"><input type="checkbox" checked={facturaUnica} onChange={(e) => set({ facturaUnica: e.target.checked })} /> {esPersonaNatural ? "Una sola cuenta de cobro para todos los ítems" : "Una sola factura para todos los ítems"}</label>
          )}
          <label className="text-xs font-medium text-slate-500 mb-1 block">{esPersonaNatural ? "Cuenta(s) de cobro del proveedor" : "Factura(s) del proveedor"} <span className="text-slate-400 font-normal">{facturaUnica ? "(única, para todos los ítems)" : variosItems ? "(generales; las de cada ítem se adjuntan arriba, junto a su nota)" : "(pueden ser varias, a medida que despache)"}</span></label>
          <div className="space-y-1.5">
            {facturasGenerales.map(filaFactura)}
            <AdjuntarArchivo nombre={null} label={facturasGenerales.length ? `Adjuntar otra ${etiquetaDoc} (parcial)` : variosItems ? `Adjuntar ${etiquetaDoc} general (varios ítems)` : `Adjuntar ${etiquetaDoc} del proveedor (PDF)`} carpeta="facturas" onSeleccionar={agregarFactura} />
          </div>
        </div>
        <div>
          {esServ && variosItems && (
            <label className="flex items-center gap-2 text-xs text-slate-700 mb-1.5 cursor-pointer"><input type="checkbox" checked={actaUnica} onChange={(e) => set({ actaUnica: e.target.checked })} /> Una sola acta para todos los ítems</label>
          )}
          {ocultasFact > 0 && <div className="text-[10px] text-amber-600 mb-1">Hay {ocultasFact} {etiquetaDoc}(s) cargadas por ítem que no se muestran mientras esté marcada «una sola {etiquetaDoc}».</div>}
          {ocultasActa > 0 && <div className="text-[10px] text-amber-600 mb-1">Hay {ocultasActa} acta(s) cargadas por ítem que no se muestran mientras esté marcada «una sola acta».</div>}
          <label className="text-xs font-medium text-slate-500 mb-1 block">{actaUnica ? "Acta de recibo única (para todos los ítems)" : "Acta de recibo (opcional, puedes adjuntar varias)"}</label>
          <div className="space-y-1.5">
            {actasGenerales.map((a, i) => (
              <div key={a.id || i} className="flex items-center gap-2">
                <AdjuntarArchivo nombre={urlActa(a)} onSeleccionar={() => {}} descargable />
                <button onClick={() => quitarActa(a)} className="text-slate-400 hover:text-rose-500"><Trash2 size={13} /></button>
              </div>
            ))}
            <AdjuntarArchivo nombre={null} label={actasGenerales.length ? "Adjuntar otra acta" : variosItems ? "Adjuntar acta general (varios ítems)" : "Adjuntar acta de recibo (PDF/foto)"} carpeta="actas-trabajo" onSeleccionar={agregarActa} />
          </div>
          <label htmlFor={`variaciones-${solicitud.id}`} className="text-xs font-medium text-slate-500 mt-3 mb-1 block">{`En caso de variaciones en la ${solicitud.tipo === "servicio" ? "OT/OS" : "OC"} inicial, favor registrar aquí los detalles:`}</label>
          <textarea id={`variaciones-${solicitud.id}`} value={r.variacionesOT || ""} onChange={(e) => setR({ ...r, variacionesOT: e.target.value })} onBlur={() => { if ((r.variacionesOT || "") !== (solicitud.recepcion?.variacionesOT || "")) { set({ variacionesOT: r.variacionesOT || "" }); anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud, texto: `Variaciones de la OT/OS de ${solicitud.folio} registradas`, para: usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol)), mensajePara: `${currentUser.nombre} registró variaciones en la OT/OS de ${solicitud.folio}: "${(r.variacionesOT || "").slice(0, 160)}"` }); } }} rows={3} placeholder="Detalla qué varió frente a la orden inicial (cantidades, alcance, fechas, valores...)" className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs bg-white" />
        </div>
      </div>
      <div className="flex gap-4">
        <label className="flex items-center gap-2 text-sm text-slate-700"><input type="radio" name={`recepcion-${solicitud.id}`} checked={estado === "satisfaccion"} onChange={() => elegir("satisfaccion")} /> Recibido a satisfacción</label>
        <label className="flex items-center gap-2 text-sm text-slate-700"><input type="radio" name={`recepcion-${solicitud.id}`} checked={estado === "observaciones"} onChange={() => elegir("observaciones")} /> Recibido con observaciones</label>
      </div>
      <div><label className="text-xs font-medium text-slate-500 flex items-center gap-1"><MessageSquare size={12} /> Observaciones {estado === "observaciones" ? "(describe las observaciones)" : "(opcional)"}</label><textarea value={r.comentario} onChange={(e) => set({ comentario: e.target.value })} rows={2} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm resize-none" /></div>
      {estado === "observaciones" && !r.comentario.trim() && <div className="text-[11px] text-amber-600">Describe en las observaciones qué fue lo que pasó.</div>}
      {estado && (estado !== "observaciones" || r.comentario.trim()) && (
        r.enviadoACompras
          ? <div className="text-[11px] text-emerald-600 flex items-center gap-1"><CheckCircle2 size={12} /> Enviado a Compras por {r.enviadoACompras.por} · {r.enviadoACompras.fecha}</div>
          : <div className="flex items-center gap-2">
              <button onClick={enviarACompras} className={`text-xs text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1 ${estado === "observaciones" ? "bg-amber-600" : "bg-emerald-600"}`}><Send size={13} /> Enviar a Compras</button>
            </div>
      )}
      {!estado && <div className="text-[11px] text-amber-600">Marca cómo se recibió para que Compras pueda hacer la evaluación y finalizar la solicitud.</div>}
      {estado === "satisfaccion" && <div className="text-[11px] text-emerald-600">✓ Recibida a satisfacción — falta que Compras complete la evaluación del proveedor para finalizar.</div>}
      {estado === "observaciones" && <div className="text-[11px] text-amber-600">✓ Recibida con observaciones — falta que Compras complete la evaluación del proveedor para finalizar.</div>}
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   ORDEN DE COMPRA / TRABAJO — documento consolidado
--------------------------------------------------------- */
function OrdenDocumento({ solicitud, empresa, area, departamento, solicitante, proveedores, conceptosGasto }) {
  const d = desgloseSolicitud(solicitud);
  const exportarPDF = () => window.print();
  const conceptoGasto = conceptosGasto.find((c) => c.id === solicitud.conceptoGastoId);
  const nombreProv = (c) => proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "—";
  const pagoActivo = solicitud.tipo === "servicio";
  const mostrarAiu = aiuVisible(solicitud);
  // proveedor principal para el encabezado tipo "orden de trabajo" — si hay más de uno adjudicado,
  // se usa el primero y se listan los demás dentro de la tabla de ítems más abajo
  const proveedoresPrincipales = proveedoresAdjudicadosDetalle(solicitud, proveedores);
  const proveedorPrincipalCat = proveedoresPrincipales[0] ? proveedores.find((p) => p.id === proveedoresPrincipales[0].proveedorId) : null;
  const nombreProveedorPrincipal = proveedoresPrincipales.length > 1 ? proveedoresPrincipales.map((p) => p.proveedorNombre).join(" / ") : (proveedoresPrincipales[0]?.proveedorNombre || "—");
  const nitProveedorPrincipal = proveedorPrincipalCat?.nit || "—";
  const direccionProveedorPrincipal = proveedorPrincipalCat?.direccion || "—";
  const telefonoProveedorPrincipal = proveedorPrincipalCat?.telefono || "—";

  return (
    <div>
      <style>{`
        @media print {
          .print-wrapper-oculto { display: block !important; }
          body * { visibility: hidden; }
          #orden-imprimible, #orden-imprimible * { visibility: visible; }
          #orden-imprimible { position: absolute; left: 0; top: 0; width: 100%; border: none !important; }
          #orden-imprimible .no-print { display: none !important; }
          #orden-imprimible .salto-pagina { page-break-before: always; }
        }
      `}</style>
    <div id="orden-imprimible" style={estiloDocumento()} className="bg-white border-2 border-slate-800 p-6 space-y-4 text-sm">
      {/* ENCABEZADO ESTILO CARTA MEMBRETADA */}
      <div className="flex justify-between items-start gap-4 pb-2">
        <div className="flex items-start gap-3">
          {empresa?.logoUrl && <img src={empresa.logoUrl} alt={empresa.nombre} className="h-14 max-w-[120px] object-contain" />}
          <div>
            <div className="text-lg font-bold text-slate-800 uppercase">{empresa?.nombre}</div>
            <div className="text-xs text-slate-600">Nit: {empresa?.nit || "—"}</div>
          </div>
        </div>
        <div className="border-2 border-slate-800 text-center shrink-0">
          <div className="px-3 py-1 border-b-2 border-slate-800 text-xs font-semibold uppercase">{solicitud.tipo === "compra" ? "Solicitud de Compra" : "Orden de Trabajo"}</div>
          <div className="px-3 py-1 text-sm font-bold">No {solicitud.folio}</div>
        </div>
      </div>

      {/* DATOS EN RECUADRO, ESTILO FORMULARIO */}
      <table className="w-full text-xs border-collapse border border-slate-400">
        <tbody>
          <tr>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50 w-32">FECHA:</td>
            <td className="border border-slate-400 px-2 py-1" colSpan={3}>{solicitud.fechaCreacion}</td>
          </tr>
          <tr>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50">Proveedor:</td>
            <td className="border border-slate-400 px-2 py-1">{nombreProveedorPrincipal}</td>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50 w-24">NIT:</td>
            <td className="border border-slate-400 px-2 py-1">{nitProveedorPrincipal}</td>
          </tr>
          <tr>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50">Dirección:</td>
            <td className="border border-slate-400 px-2 py-1">{direccionProveedorPrincipal}</td>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50">Teléfono:</td>
            <td className="border border-slate-400 px-2 py-1">{telefonoProveedorPrincipal}</td>
          </tr>
          <tr>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50">Oficina Solicitante:</td>
            <td className="border border-slate-400 px-2 py-1">{area?.nombre}{departamento && ` — ${departamento.nombre}`}</td>
            <td className="border border-slate-400 px-2 py-1 font-semibold bg-slate-50">Responsable:</td>
            <td className="border border-slate-400 px-2 py-1">{solicitante?.nombre}</td>
          </tr>
        </tbody>
      </table>

      <div className="border border-slate-400 p-2">
        <div className="text-xs font-semibold mb-1">DETALLE {solicitud.tipo === "compra" ? "DE LA COMPRA AUTORIZADA" : "DEL TRABAJO AUTORIZADO"}:</div>
        <div className="text-xs text-slate-700">{solicitud.objetivo}</div>
      </div>

      <div className="grid grid-cols-2 gap-2 text-xs text-slate-600">
        <div><b>Centro de costo:</b> {solicitud.centroCosto || conceptoGasto?.centroCosto || "—"}</div><div><b>Concepto de gasto:</b> {conceptoGasto ? labelConcepto(conceptoGasto) : "—"}</div>
      </div>

      {/* ÍTEMS Y PROVEEDOR ADJUDICADO */}
      <div>
        <div className="text-xs font-medium text-slate-500 mb-1">Ítems adjudicados</div>
        <table className="w-full text-xs">
          <thead className="text-slate-400 border-b border-slate-200">
            <tr>
              <th className="text-left py-1 px-2 w-8">#</th>
              <th className="text-left py-1 px-2">Ítem</th>
              <th className="text-right py-1 px-2">Cant.</th>
              <th className="text-left py-1 px-2">Proveedor</th>
              {mostrarAiu ? (
                <>
                  <th className="text-right py-1 px-2">Costo Directo</th>
                  <th className="text-right py-1 px-2">AIU</th>
                  <th className="text-right py-1 px-2">Total</th>
                </>
              ) : (
                <th className="text-right py-1 px-2">Total</th>
              )}
            </tr>
          </thead>
          <tbody>{solicitud.items.map((it) => { const idx = idxCotizacionActiva(it, pagoActivo); const cot = it.cotizaciones[idx]; const dd = desgloseItem(it, pagoActivo);
            const aiuUsado = tieneAiuValores(cot?.aiu) ? cot.aiu : (it.aiu || {});
            const aiuTexto = `A${aiuUsado.administracionPct || 0} U${aiuUsado.utilidadPct || 0} I${aiuUsado.imprevistosPct || 0}`;
            return (
              <tr key={it.id} className="border-t border-slate-100">
                <td className="py-1.5 px-2 text-slate-500">{solicitud.items.findIndex((x) => x.id === it.id) + 1}</td>
                <td className="py-1.5 px-2">{it.nombre}</td>
                <td className="py-1.5 px-2 text-right whitespace-nowrap">{it.cantidad} {it.unidad}</td>
                <td className="py-1.5 px-2">{cot ? nombreProv(cot) : "—"}</td>
                {mostrarAiu ? (
                  <>
                    <td className="py-1.5 px-2 text-right">{fmt(dd.subtotal)}</td>
                    <td className="py-1.5 px-2 text-right whitespace-nowrap">{aiuTexto}%</td>
                    <td className="py-1.5 px-2 text-right">{fmt(totalConAiuCotizacion(dd, cot, it.aiu))}</td>
                  </>
                ) : (
                  <td className="py-1.5 px-2 text-right">{fmt(dd.total)}</td>
                )}
              </tr>
            );
          })}</tbody>
        </table>
      </div>

      {/* HISTÓRICO DE COTIZACIONES POR ÍTEM — en compra se ven las hasta 3 recibidas; en servicio
          solo el proveedor adjudicado (sin precio inicial ni score, que no aportan al documento final) */}
      {solicitud.items.some((it) => it.cotizaciones.length > 0) && (
        <div>
          <div className="text-xs font-medium text-slate-500 mb-1">{pagoActivo ? "Proveedor adjudicado por ítem" : "Histórico de cotizaciones recibidas"}</div>
          {solicitud.items.filter((it) => it.cotizaciones.length > 0).map((it) => {
            const scored = calcularScores(it.cotizaciones, it.cantidad, pagoActivo, it.aiu);
            const bestIdx = mejorCotizacionIdx(it.cotizaciones, it.cantidad, pagoActivo, it.aiu);
            const elegidaIdx = it.cotizacionSeleccionada ?? bestIdx;
            const filas = pagoActivo ? [scored[elegidaIdx]].filter(Boolean) : scored;
            return (
              <div key={it.id} className="mb-2">
                <div className="text-[11px] font-medium text-slate-600">{it.nombre} ({it.cantidad} {it.unidad})</div>
                <table className="w-full text-[11px] mb-1">
                  <thead className="text-slate-400 border-b border-slate-100">
                    <tr>
                      <th className="text-left py-0.5 px-1.5">Proveedor</th>
                      {!pagoActivo && <th className="text-right py-0.5 px-1.5">Precio inicial</th>}
                      <th className="text-right py-0.5 px-1.5">Valor después de descuento</th>
                      <th className="text-right py-0.5 px-1.5">Total</th>
                      <th className="text-right py-0.5 px-1.5">Entrega</th>
                      {!pagoActivo && <th className="text-right py-0.5 px-1.5">Score</th>}
                      {!pagoActivo && <th className="text-center py-0.5 px-1.5">Elegida</th>}
                    </tr>
                  </thead>
                  <tbody>{filas.map((c, i) => (
                    <tr key={i} className="border-t border-slate-50">
                      <td className="py-0.5 px-1.5">{nombreProv(c)}</td>
                      {!pagoActivo && <td className="py-0.5 px-1.5 text-right">{fmt(c.precioUnitario)}</td>}
                      <td className="py-0.5 px-1.5 text-right">{parseFloat(c.precioUnitario) > 0 || c.sinCosto ? fmt(precioFinalEfectivo(c)) : "—"}</td>
                      <td className="py-0.5 px-1.5 text-right">{fmt(pagoActivo ? totalConAiuCotizacion(c, c, it.aiu) : c.total)}</td>
                      <td className="py-0.5 px-1.5 text-right">{c.diasEntrega} días</td>
                      {!pagoActivo && <td className="py-0.5 px-1.5 text-right">{(c.score * 100).toFixed(0)}%</td>}
                      {!pagoActivo && <td className="py-0.5 px-1.5 text-center">{i === elegidaIdx ? "✓" : ""}</td>}
                    </tr>
                  ))}</tbody>
                </table>
                {!pagoActivo && it.observacionSeleccion && <div className="text-[11px] text-amber-700 italic">Justificación de selección no sugerida: "{it.observacionSeleccion}"</div>}
              </div>
            );
          })}
        </div>
      )}

      {/* TOTALES */}
      {mostrarAiu ? (
        <div className="flex justify-end text-sm border-t border-slate-200 pt-2">
          <div className="text-right space-y-0.5">
            <div className="text-xs text-slate-500">Costo Directo: {fmt(d.costoDirecto)}</div>
            <div className="text-xs text-slate-500">Administración ({solicitud.aiu?.administracionPct || 0}%): {fmt(d.administracion)} · Utilidad ({solicitud.aiu?.utilidadPct || 0}%): {fmt(d.utilidad)}</div>
            <div className="text-xs text-slate-500">Imprevistos ({solicitud.aiu?.imprevistosPct || 0}%): {fmt(d.imprevistos)} · IVA (19%): {fmt(d.ivaUtilidad)}</div>
            <div><span className="text-slate-500">Total: </span><b className="text-slate-800">{fmt(d.total)}</b></div>
          </div>
        </div>
      ) : solicitud.tipo === "servicio" ? (
        <div className="flex justify-end text-sm border-t border-slate-200 pt-2">
          <div className="text-right">
            <div className="text-xs text-slate-500">Costo Directo: {fmt(d.costoDirecto)}</div>
            {d.ivaUtilidad > 0 && (d.administracion + d.utilidad + d.imprevistos) === 0 && <div className="text-xs text-slate-500">IVA (19% sobre el subtotal): {fmt(d.ivaUtilidad)}</div>}
            <div><span className="text-slate-500">Total: </span><b className="text-slate-800">{fmt(d.total)}</b></div>
          </div>
        </div>
      ) : (
        <div className="flex justify-end text-sm border-t border-slate-200 pt-2">
          <div className="text-right">
            <div className="text-xs text-slate-500">Subtotal: {fmt(d.subtotal)} · IVA: {fmt(d.iva)}</div>
            <div><span className="text-slate-500">Total: </span><b className="text-slate-800">{fmt(d.total)}</b></div>
          </div>
        </div>
      )}

      {/* SON: (monto en letras) */}
      <div className="text-xs font-semibold border-t border-b border-slate-300 py-1.5">SON: {numeroALetras(d.total)}</div>

      {/* FORMA DE PAGO Y PLAZO DE ENTREGA */}
      <table className="w-full text-xs border-collapse border border-slate-400">
        <tbody>
          <tr>
            <td className="border border-slate-400 px-2 py-2 align-top w-1/2">
              <div className="font-semibold mb-1">FORMA / FECHA ESTIMADA DE PAGO:</div>
              <div className="text-slate-600">{(() => { const tr = tramosDePagoSolicitud(solicitud).filter((t) => parseFloat(t.valor) > 0); return tr.length ? tr.map((t) => `${t.tipo}${t.itemNombre ? ` (${t.itemNombre})` : ""}: ${fmt(t.valor)} — ${t.fecha || "sin fecha"}`).join(" · ") : "Sin definir"; })()}</div>
            </td>
            <td className="border border-slate-400 px-2 py-2 align-top w-1/2">
              <div className="font-semibold mb-1">PLAZO ENTREGA {solicitud.tipo === "compra" ? "MATERIALES" : "TRABAJOS"}:</div>
              <div className="text-slate-600">{solicitud.folio}{solicitud.fechaEstimada && ` — ${solicitud.fechaEstimada}`}</div>
            </td>
          </tr>
        </tbody>
      </table>

      {/* AUTORIZA / ACEPTADO */}
      <table className="w-full text-xs border-collapse border border-slate-400 mt-6">
        <tbody>
          <tr>
            <td className="border border-slate-400 px-2 pt-8 pb-2 text-center w-1/2">
              <div className="border-t border-slate-800 pt-1 mx-4">AUTORIZA</div>
            </td>
            <td className="border border-slate-400 px-2 pt-8 pb-2 text-center w-1/2">
              <div className="border-t border-slate-800 pt-1 mx-4">ACEPTADO</div>
            </td>
          </tr>
        </tbody>
      </table>

      <div className="border border-slate-400 p-2">
        <div className="text-xs font-semibold mb-1">OBSERVACIONES:</div>
        <div className="text-xs text-slate-600 min-h-[24px]">{solicitud.recepcion?.comentario || ""}</div>
      </div>

      {/* REVISIÓN DE COMPRAS */}
      {solicitud.tipo === "compra" && solicitud.revisionCompras.estado !== "no_aplica" && (
        <div className="text-xs"><b className="text-slate-500">Revisión de Compras:</b> {solicitud.revisionCompras.estado} — {solicitud.revisionCompras.usuario || "—"} ({solicitud.revisionCompras.fecha || "—"}){solicitud.revisionCompras.observacion && ` · "${solicitud.revisionCompras.observacion}"`}</div>
      )}

      {/* FIRMAS */}
      <div className="salto-pagina">
        <div className="text-xs font-medium text-slate-500 mb-2">Historial de firmas y aprobaciones (registro digital interno)</div>
        <div className="grid grid-cols-2 gap-3 text-xs">
          {[["Solicitante", solicitud.firmas.solicitante], ...(solicitud.firmas.jefe?.nombre ? [["Jefe de área (flujo anterior)", solicitud.firmas.jefe]] : []), ["Director de área", solicitud.firmas.director], ["Dirección financiera", solicitud.firmas.financiera], ["Gerencia", solicitud.firmas.gerencia]].map(([rol, f]) => (
            <div key={rol} className="border border-slate-200 rounded-md p-2">
              <div className="text-[11px] text-slate-400">{rol}</div>
              {f?.nombre ? (
                <>
                  {f.fotoUrl && <ImagenPrivada path={f.fotoUrl} className="h-8 object-contain my-1" alt="" />}
                  <div className="font-medium text-slate-700">{f.nombre}</div>
                  <div className="text-[11px] text-slate-400">{f.fecha}{f.aprobado === false ? " · Rechazado" : f.aprobado ? " · Aprobado" : ""}</div>
                  {f.observacion && <div className="text-[11px] text-slate-500 italic mt-0.5">"{f.observacion}"</div>}
                </>
              ) : <div className="text-slate-400">Pendiente</div>}
            </div>
          ))}
        </div>
      </div>

      {/* PLAN DE PAGOS (por ítem) */}
      {(() => {
        const filas = solicitud.items.map((it, idx) => {
          const conf = planConfirmadoItem(solicitud, it);
          // el plan vigente de cada ítem — igual que en "Plan de pagos por ítem": si el proveedor exige pago anticipado, nunca se lista
          // como "Pago único" (se reparte en anticipo y saldo)
          const plan = conf ? planOficialItem(solicitud, it) : planInicialItem(solicitud, it, totalItemConAiu(it, solicitud.tipo === "servicio"));
          return { it, idx, conf, tramos: tramosDePago(plan).filter((t) => parseFloat(t.valor) > 0) };
        }).filter((f) => f.tramos.length);
        if (!filas.length) return null;
        return (
          <div>
            <div className="text-xs font-medium text-slate-500 mb-1">Plan de pagos por ítem</div>
            {filas.map((f) => (
              <div key={f.it.id} className="mb-1.5">
                <div className="text-[11px] font-medium text-slate-600">{f.idx + 1}. {f.it.nombre} {f.conf ? "(confirmado)" : "(sugerido por el solicitante — sin confirmar)"}</div>
                <table className="w-full text-[11px]">
                  <tbody>{f.tramos.map((t, i) => (
                    <tr key={i} className="border-t border-slate-50"><td className="py-0.5 px-1.5">{t.tipo}</td><td className="py-0.5 px-1.5 text-right">{fmt(t.valor)}</td><td className="py-0.5 px-1.5 text-right">{t.fecha || "—"}</td><td className="py-0.5 px-1.5 text-center">{t.pagado ? "✓" : ""}</td></tr>
                  ))}</tbody>
                </table>
              </div>
            ))}
          </div>
        );
      })()}

      {/* OC ENVIADA Y RECEPCIÓN */}
      {((solicitud.ocEnviada.ordenesProveedor && solicitud.ocEnviada.ordenesProveedor.length) || (solicitud.recepcion.archivos && solicitud.recepcion.archivos.length) || solicitud.recepcion.comentario) && (
        <div className="grid grid-cols-2 gap-3 text-xs">
          <div><div className="font-medium text-slate-500 mb-0.5">Órdenes enviadas al proveedor</div>
            {(solicitud.ocEnviada.ordenesProveedor || []).length ? (solicitud.ocEnviada.ordenesProveedor || []).map((o, i) => (
              <div key={i} className="text-slate-600">{o.proveedorNombre}: {o.archivoFirmadoUrl ? `firmada por ${o.usuario} · ${o.fecha}` : "sin firmar"}</div>
            )) : <div className="text-slate-600">—</div>}
          </div>
          <div><div className="font-medium text-slate-500 mb-0.5">Recepción</div><div className="text-slate-600">{solicitud.recepcion.recibidoSatisfaccion ? (solicitud.recepcion.tipoRecepcion === "observaciones" ? "Recibido con observaciones" : "Recibido a satisfacción") : "Pendiente"}{solicitud.recepcion.archivos?.length > 0 && ` · ${solicitud.recepcion.archivos.length} archivo(s) adjunto(s)`}{solicitud.recepcion.comentario && <div className="italic">"{solicitud.recepcion.comentario}"</div>}</div></div>
        </div>
      )}

      {/* EVALUACIÓN */}
      {solicitud.evaluacionProveedor && Object.keys(solicitud.evaluacionProveedor.criterios || {}).length > 0 && (
        <div>
          <div className="text-xs font-medium text-slate-500 mb-1">Evaluación de proveedor{solicitud.evaluacionProveedor.proveedorNombre ? ` — ${solicitud.evaluacionProveedor.proveedorNombre}` : ""}</div>
          <div className="text-xs text-slate-600">
            Resultado: <b>{(puntajeEvaluacion(solicitud.evaluacionProveedor.criterios) * 100).toFixed(1)}%</b> — {clasificacionConfianza(puntajeEvaluacion(solicitud.evaluacionProveedor.criterios) * 100).texto}
            {solicitud.evaluacionProveedor.observaciones && <div className="italic mt-0.5">"{solicitud.evaluacionProveedor.observaciones}"</div>}
          </div>
        </div>
      )}

      {/* HISTORIAL DE ESTADOS / LEAD TIME */}
      <div>
        <div className="text-xs font-medium text-slate-500 mb-1">Historial del proceso (lead time)</div>
        <table className="w-full text-[11px]">
          <thead className="text-slate-400 border-b border-slate-100"><tr><th className="text-left py-0.5">Etapa</th><th className="text-left py-0.5">Fecha/hora</th><th className="text-right py-0.5">Duración</th></tr></thead>
          <tbody>{solicitud.historialEstados.map((h, i) => (
            <tr key={i} className="border-t border-slate-50"><td className="py-0.5">{PASOS.find((p) => p.key === h.status)?.label || h.status}</td><td className="py-0.5">{new Date(h.fecha).toLocaleString("es-CO")}</td><td className="py-0.5 text-right">{i === 0 ? "—" : duracion(solicitud.historialEstados[i - 1].fecha, h.fecha)}</td></tr>
          ))}</tbody>
        </table>
      </div>

      {/* NOTIFICACIONES */}
      {solicitud.notificaciones.length > 0 && (
        <div>
          <div className="text-xs font-medium text-slate-500 mb-1">Notificaciones enviadas</div>
          {solicitud.notificaciones.map((n, i) => <div key={i} className="text-[11px] text-slate-500 border-t border-slate-50 pt-0.5">{new Date(n.fecha).toLocaleString("es-CO")} — {n.mensaje}</div>)}
        </div>
      )}

      <div className="text-[11px] text-slate-400 border-t border-slate-200 pt-2">Documento generado automáticamente por el sistema de Gestión de Compras, incluye el histórico completo de cotizaciones, aprobaciones y transacciones de la solicitud.</div>
    </div>
    </div>
  );
}

/* ---------------------------------------------------------
   TIEMPO DEL PROCESO (lead time)
--------------------------------------------------------- */
function TiempoProceso({ historial }) {
  if (!historial?.length) return null;
  const inicio = historial[0].fecha, ultimo = historial[historial.length - 1].fecha;
  return (
    <div className="bg-white rounded-xl border border-slate-200 p-5">
      <div className="font-medium text-slate-700 mb-2 flex items-center gap-2"><Timer size={16} /> Lead Time</div>
      <table className="w-full text-xs mb-2">
        <thead className="text-slate-400"><tr><th className="text-left py-1">Etapa</th><th className="text-left py-1">Fecha/hora</th><th className="text-right py-1">Duración desde etapa anterior</th></tr></thead>
        <tbody>{historial.map((h, i) => (
          <tr key={i} className="border-t border-slate-100"><td className="py-1">{PASOS.find((p) => p.key === h.status)?.label || h.status}</td><td className="py-1">{new Date(h.fecha).toLocaleString("es-CO")}</td><td className="py-1 text-right">{i === 0 ? "—" : duracion(historial[i - 1].fecha, h.fecha)}</td></tr>
        ))}</tbody>
      </table>
      <div className="text-xs text-slate-500">Tiempo total transcurrido: <b className="text-slate-700">{duracion(inicio, ultimo)}</b></div>
    </div>
  );
}

/* ---------------------------------------------------------
   NOTIFICACIONES (simuladas — requieren backend real en producción)
--------------------------------------------------------- */
function NotificacionesPanel({ notificaciones }) {
  const [abierto, setAbierto] = useState(false);
  return (
    <div className="bg-white rounded-xl border border-slate-200 p-4">
      <button onClick={() => setAbierto(!abierto)} className="w-full flex items-center justify-between text-sm font-medium text-slate-700">
        <span className="flex items-center gap-2"><Mail size={15} /> Notificaciones por correo ({notificaciones.length})</span>
        <ChevronRight size={15} className={`transition-transform ${abierto ? "rotate-90" : ""}`} />
      </button>
      {abierto && (
        <div className="mt-2 space-y-1.5">
          <div className="text-[11px] text-slate-400">Simulación dentro del prototipo — en producción esto se envía con un servicio real (ej. Supabase Edge Function + Resend/SendGrid).</div>
          {notificaciones.map((n, i) => <div key={i} className="text-xs text-slate-600 border-t border-slate-100 pt-1.5">{new Date(n.fecha).toLocaleString("es-CO")} — {n.mensaje}</div>)}
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   DETALLE DE SOLICITUD
--------------------------------------------------------- */
function accionLabel(solicitud, total) {
  switch (solicitud.status) {
    case "aprobacion_director": return "Aprobar como director de área";
    case "cotizando": return "Generar cuadro comparativo";
    case "comparativo": return requiereDireccion(total) ? "Enviar a Dirección Financiera" : requiereGerencia(total) ? "Enviar a Gerencia" : "Generar orden";
    case "aprobacion_financiera": return "Aprobar como Dirección Financiera";
    case "aprobacion_gerencia": return "Aprobar como Gerencia";
    case "orden": return "Marcar como enviada al proveedor";
    case "oc_enviada": return "Confirmar recepción / iniciar ejecución";
    case "recepcion": return "Marcar como completada";
    default: return "Avanzar";
  }
}

// formulario corto para agregar un ítem que faltaba a una solicitud ya creada (al corregirla o mientras está en aprobación)
function AgregarItemForm({ tipo, itemsCatalogo, onAgregar }) {
  const vacio = { itemCatalogoId: "", nombre: "", cantidad: 1, unidad: "unidad", precioEstimado: "", ivaEstimado: tipo === "servicio" ? 0 : 19, detalles: "" };
  const [abierto, setAbierto] = useState(false);
  const [f, setF] = useState(vacio);
  const guardar = () => {
    if (!f.nombre.trim()) { alert("Escribe o elige el nombre del ítem."); return; }
    if (!(parseFloat(f.cantidad) > 0)) { alert("La cantidad debe ser mayor que cero."); return; }
    const agregado = onAgregar({ id: nextId(), itemCatalogoId: f.itemCatalogoId, nombre: f.nombre.trim(), detalles: f.detalles.trim(), cantidad: parseFloat(f.cantidad), unidad: f.unidad, precioEstimado: f.precioEstimado, moneda: "COP", tasaCambio: 1, descuentoTipo: "porcentaje", descuentoValor: "", ivaEstimado: f.ivaEstimado, aiu: { administracionPct: "", utilidadPct: "", imprevistosPct: "" }, cotizaciones: [], cotizacionSeleccionada: null, observacionSeleccion: "" });
    if (agregado === false) return; // no se confirmó: se conserva lo escrito
    setF(vacio); setAbierto(false);
  };
  if (!abierto) return <button type="button" onClick={() => setAbierto(true)} className="text-xs text-indigo-600 font-medium flex items-center gap-1 border border-dashed border-indigo-300 rounded-md px-3 py-1.5 hover:bg-indigo-50"><Plus size={13} /> Agregar un ítem que faltaba</button>;
  return (
    <div className="border border-indigo-200 bg-indigo-50/40 rounded-lg p-3 space-y-2">
      <div className="text-xs font-medium text-indigo-700">Nuevo ítem</div>
      <AutocompletarItem itemsCatalogo={itemsCatalogo} valorTexto={f.nombre} catalogoId={f.itemCatalogoId}
        onElegir={(cat) => setF((x) => ({ ...x, itemCatalogoId: cat.id, nombre: cat.nombre, unidad: cat.unidadDefault || x.unidad }))}
        onEscribir={(texto) => setF((x) => ({ ...x, itemCatalogoId: "", nombre: texto }))} />
      <div className="flex gap-2 items-center flex-wrap">
        <input type="number" min="0" step="any" placeholder="Cant." value={f.cantidad} onChange={(e) => setF({ ...f, cantidad: e.target.value })} className="w-16 border border-slate-200 rounded-md px-2 py-1.5 text-sm bg-white" />
        <SelectUnidad value={f.unidad} onChange={(v) => setF({ ...f, unidad: v })} className="w-24 border border-slate-200 rounded-md px-2 py-1.5 text-sm bg-white" />
        <InputMiles placeholder="Precio est." value={f.precioEstimado} onChange={(v) => setF({ ...f, precioEstimado: v })} className="w-28 border border-slate-200 rounded-md px-2 py-1.5 text-sm bg-white" />
        {tipo !== "servicio" && <select value={f.ivaEstimado} onChange={(e) => setF({ ...f, ivaEstimado: e.target.value })} className="w-20 border border-slate-200 rounded-md px-2 py-1.5 text-sm bg-white">{IVA_OPCIONES.map((v) => <option key={v} value={v}>IVA {v}%</option>)}</select>}
      </div>
      <textarea rows={2} value={f.detalles} onChange={(e) => setF({ ...f, detalles: e.target.value })} placeholder="Detalles adicionales (calidad requerida, marcas recomendadas, experiencias previas…)" className="w-full border border-slate-200 rounded-md px-2 py-1.5 text-xs resize-none bg-white" />
      <div className="flex gap-2">
        <button type="button" onClick={guardar} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium">Agregar ítem</button>
        <button type="button" onClick={() => { setF(vacio); setAbierto(false); }} className="text-xs text-slate-500 px-2">Cancelar</button>
      </div>
    </div>
  );
}

// objetivo / justificación: de solo lectura, salvo para el solicitante mientras la solicitud espera la aprobación del director (p. ej. al corregir un rechazo).
// Se guarda al salir del campo.
function CampoTextoEditable({ valor, onGuardar, editable, ayuda }) {
  const [txt, setTxt] = useState(valor || "");
  const [foco, setFoco] = useState(false);
  useEffect(() => { if (!foco) setTxt(valor || ""); }, [valor, foco]);
  if (!editable) return <div className="text-sm text-slate-700 border border-slate-300 rounded-lg px-3 py-2 bg-white whitespace-pre-wrap">{valor}</div>;
  return (
    <textarea
      value={txt} rows={3}
      onFocus={() => setFoco(true)}
      onChange={(e) => setTxt(e.target.value)}
      onBlur={() => { setFoco(false); const t = txt.trim(); if (t && t !== (valor || "").trim()) onGuardar(t); else setTxt(valor || ""); }}
      title={ayuda || "Puedes corregir este texto mientras el director no apruebe la solicitud"}
      className="w-full text-sm text-slate-700 border border-indigo-300 rounded-lg px-3 py-2 bg-white whitespace-pre-wrap"
    />
  );
}

function SolicitudDetalle({ solicitud, areas, departamentos, empresas, usuarios, proveedores, guardarProveedor, itemsCatalogo, conceptosGasto, historico, setHistorico, currentUser, onUpdate, onEliminar, onVolver, crearNotificacion: crearNotificacionBase, guardarItemCatalogo, solicitudes, onDuplicar }) {
  const [observacion, setObservacion] = useState("");
  const [prioridadSel, setPrioridadSel] = useState(solicitud.prioridad || ""); // el director debe elegirla (obligatoria)
  // Compras corrige el nombre que escribió el solicitante y queda guardado en el catálogo de ítems
  const puedeCorregirItems = puedeGestionarCotizaciones(currentUser) && ["cotizando", "comparativo"].includes(solicitud.status);
  // la orden cambió después de enviada: mientras se vuelve a cotizar se muestra un aviso para ajustar cantidades y precios
  const enCambioDeOrden = ["cotizando", "comparativo"].includes(solicitud.status) && (solicitud.ocEnviada?.historialOrdenes || []).some((o) => o.estadoOrden === "cambiada");
  const puedeAjustarCantidades = puedeCorregirItems; // Compras ajusta cantidad y valor unitario siempre que esté cotizando o en el cuadro comparativo
  // el solicitante (o quien puede reabrir) puede agregar o quitar ítems mientras la solicitud está en aprobación / corrección
  // en ese paso solo el solicitante de ESA solicitud agrega o quita ítems. Compras puede agregar y quitar después, mientras cotiza: ver agregarItemCompras y quitarItemCompras
  const puedeAgregarItems = currentUser.id === solicitud.solicitanteId && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status);
  const agregarItemSol = (nuevo) => { patch({ items: [...solicitud.items, nuevo] }); mostrarToast(`Ítem agregado: ${nuevo.nombre}`); };
  // Compras agrega un ítem mientras cotiza o en el cuadro comparativo: queda en el historial qué ítem fue y quién lo agregó
  const agregarItemCompras = (nuevo) => {
    // proveedores que conservan una orden vigente (la solicitud se reabrió por el cambio en la orden de otro proveedor): esa orden no se rehace
    const conOrden = (solicitud.ocEnviada?.ordenesProveedor || []).filter((o) => o.archivoOriginalUrl || o.archivoFirmadoUrl).map((o) => o.proveedorNombre).filter(Boolean);
    if (conOrden.length && !window.confirm(`Ya hay una orden vigente de: ${conOrden.join(", ")}. Esa orden no se vuelve a generar, así que NO incluiría el ítem nuevo.\n\nCotiza «${nuevo.nombre}» con otro proveedor. ¿Agregar el ítem?`)) return false;
    let id = nuevo.id;
    while (solicitud.items.some((x) => String(x.id) === String(id))) id = nextId();
    const est = parseFloat(nuevo.precioEstimado) > 0 ? `, precio estimado ${fmt(parseFloat(nuevo.precioEstimado))}` : "";
    const director = directorDelArea(solicitud.areaId, usuarios);
    const avisar = director && director.id !== currentUser.id ? director : null;
    const guardado = patch({
      items: [...solicitud.items, { ...nuevo, id }],
      ocEnviada: registrarCambio(`Ítem ${solicitud.items.length + 1} «${nuevo.nombre}» agregado: ${nuevo.cantidad} ${nuevo.unidad}${est}`, "agregado", id),
    });
    // el director ya aprobó la solicitud: se le avisa (campana y correo), pero no tiene que aprobar de nuevo
    const detalle = `«${nuevo.nombre}» (${nuevo.cantidad} ${nuevo.unidad}${est})`;
    anunciar(`Ítem agregado a ${solicitud.folio}: ${nuevo.nombre}. Falta cargarle su cotización.${avisar ? ` Se avisó a ${avisar.nombre}.` : director ? "" : " El área no tiene director asignado: no se avisó a nadie."}`, avisar ? [avisar] : [], `${currentUser.nombre} (${currentUser.rol}) agregó un ítem a la solicitud ${solicitud.folio}: ${detalle}. Es solo informativo.`);
    if (avisar?.email) guardado.then((err) => {
      if (err) return; // si la base no guardó el ítem, no se envía el correo
      enviarCorreo(
        avisar.email,
        `Compras agregó un ítem a la solicitud ${solicitud.folio}`,
        plantillaCorreo({
          empresas: empresa ? [empresa] : [],
          titulo: `Se agregó un ítem a la solicitud ${solicitud.folio}`,
          saludo: `Hola ${avisar.nombre},`,
          parrafos: [`<b>${escaparHtml(currentUser.nombre)}</b> (${escaparHtml(currentUser.rol)}) agregó un ítem a una solicitud de tu área que ya estaba aprobada. Este aviso es informativo: no tienes que aprobarla de nuevo.`],
          datos: [["Solicitud", solicitud.folio], ["Ítem agregado", nuevo.nombre], ["Cantidad", `${nuevo.cantidad} ${nuevo.unidad}`], ["Precio estimado", parseFloat(nuevo.precioEstimado) > 0 ? fmt(parseFloat(nuevo.precioEstimado)) : ""], ["Características", nuevo.detalles], ["Empresa", empresa?.nombre], ["Área", area?.nombre], ["Objetivo", solicitud.objetivo]].filter((d) => d[1]),
          boton: { texto: "Ver la solicitud", url: `${URL_APP}#/solicitud/${encodeURIComponent(solicitud.folio)}` },
        })
      );
    });
  };
  const quitarItemSol = (it) => {
    if (solicitud.items.length <= 1) { alert("La solicitud necesita al menos un ítem."); return; }
    if (!window.confirm(`¿Quitar el ítem «${it.nombre}» de la solicitud?`)) return;
    patch({ items: solicitud.items.filter((x) => x.id !== it.id) });
    mostrarToast("Ítem quitado");
  };
  // Compras quita un ítem que ya no aplica (p. ej. la orden cambió). Queda en el historial con su valor, proveedor y quién lo quitó.
  const itemsQuitados = useRef(new Set());
  const quitarItemCompras = (it, idx) => {
    const servicio = solicitud.tipo === "servicio";
    const restantes = solicitud.items.filter((x) => x.id !== it.id);
    if (!restantes.length) { alert("La solicitud necesita al menos un ítem."); return; }
    if (["pagoUnico", "anticipo", "intermedio", "final"].some((k) => it.pagos?.[k]?.pagado)) { alert(`No se puede quitar «${it.nombre}»: ya tiene un pago registrado como hecho.`); return; }
    const cot = it.cotizaciones?.length ? it.cotizaciones[idxCotizacionActiva(it, servicio)] : null;
    const nombreProv = cot ? proveedores.find((p) => p.id === cot.proveedorId)?.nombre || cot.proveedorNombre || "" : "";
    // la orden vigente de ese proveedor no se rehace: seguiría incluyendo el ítem
    const conOrden = cot && (solicitud.ocEnviada?.ordenesProveedor || []).some((o) => (o.archivoOriginalUrl || o.archivoFirmadoUrl) && mismoProveedor(o, { proveedorId: cot.proveedorId, proveedorNombre: nombreProv }));
    if (conOrden) { alert(`No se puede quitar «${it.nombre}»: ${nombreProv} todavía tiene una orden vigente en esta solicitud que lo incluye.`); return; }
    const valor = desgloseItem(it, servicio).subtotal;
    const cambios = { items: restantes };
    // solicitudes antiguas: con un único ítem se vuelve a leer el plan general de la solicitud, que era para todos los ítems
    if (restantes.length === 1 && planTieneValores(solicitud.pagos)) Object.assign(cambios, { pagos: planPagosVacio(), pagosConfirmados: false });
    if (!window.confirm(`¿Quitar el ítem ${idx + 1} «${it.nombre}» de la solicitud?\n\nSe quitan también sus cotizaciones y su plan de pagos. El total pasa de ${fmt(total)} a ${fmt(totalSolicitud({ ...solicitud, ...cambios }))}. No se puede deshacer, pero queda en el historial.`)) return;
    itemsQuitados.current.add(it.id);
    const guardado = patch({ ...cambios, ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}» quitado: ${it.cantidad} ${it.unidad}${valor > 0 ? `, ${fmt(valor)} antes de IVA` : ""}${nombreProv ? ` (${nombreProv})` : ""}`, "quitado", it.id) });
    guardado.then((err) => { if (err) itemsQuitados.current.delete(it.id); });
    mostrarToast(`Ítem quitado: ${it.nombre}`);
  };
  const cambiarObjetivo = (nuevo) => {
    // el solicitante lo corrige antes de la aprobación (sin registro, como siempre); Compras, mientras cotiza, y queda en el historial
    patch({ objetivo: nuevo, ...(puedeAgregarItems ? {} : { ocEnviada: registrarCambio(`«${solicitud.objetivo || ""}» → «${nuevo}»`, "objetivo") }) });
    mostrarToast("Objetivo actualizado");
  };
  const registrarCambio = (texto, tipo, itemId) => ({ ...solicitud.ocEnviada, cambiosLog: [...(solicitud.ocEnviada?.cambiosLog || []), { id: nextId(), tipo, fecha: ahoraISO(), usuario: currentUser.nombre, texto, ...(itemId ? { itemId } : {}) }] });
  const cambiarCantidadItem = (it, idx, valor) => {
    const nueva = parseFloat(String(valor).replace(",", "."));
    if (!(nueva > 0)) { mostrarToast("La cantidad debe ser mayor que cero.", "alerta"); return false; }
    if (nueva === parseFloat(it.cantidad)) return;
    patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, cantidad: nueva } : x)), ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}»: cantidad ${it.cantidad} → ${nueva}`, "cantidad") });
    mostrarToast(`Cantidad del ítem ${idx + 1} actualizada (${it.cantidad} → ${nueva})`);
  };
  // Compras cambia el valor unitario (antes de IVA). Sin cotizaciones es el precio ESTIMADO del ítem; con cotizaciones es el precio
  // de la cotización que da valor al ítem (la elegida o, si no han elegido, la recomendada): así la orden, los pagos y los topes usan la misma cifra.
  const cambiarValorUnitario = (it, idx, valor) => {
    const nuevo = parseFloat(valor);
    if (!(nuevo > 0)) { mostrarToast("El valor unitario debe ser mayor que cero.", "alerta"); return false; }
    const servicio = solicitud.tipo === "servicio";
    if (!it.cotizaciones?.length) {
      const antes = parseFloat(it.precioEstimado) || 0;
      if (nuevo === antes) return;
      const f = (v) => (it.moneda && it.moneda !== "COP" ? `${it.moneda} ${fmtNum(v)}` : fmt(v));
      patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, precioEstimado: String(nuevo) } : x)), ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}»: precio estimado ${antes > 0 ? f(antes) : "(sin precio)"} → ${f(nuevo)}`, "precio", it.id) });
      mostrarToast(`Precio estimado del ítem ${idx + 1} actualizado`);
      return;
    }
    const iAct = idxCotizacionActiva(it, servicio);
    const cot = it.cotizaciones[iAct];
    if (!cot || !precioEditableEnTabla(cot, it.unidad)) return false;
    const antes = parseFloat(cot.precioUnitario) || 0;
    if (nuevo === antes) return;
    const nombreDe = (c) => proveedores.find((p) => p.id === c?.proveedorId)?.nombre || c?.proveedorNombre || "proveedor";
    if (!window.confirm(`Vas a cambiar el precio de la cotización de ${nombreDe(cot)} para «${it.nombre}»: ${fmt(antes)} → ${fmt(nuevo)} (antes de IVA).\n\nEl documento adjunto de esa cotización no cambia. ¿Continuar?`)) return false;
    const cots = it.cotizaciones.map((c, i) => (i === iAct ? { ...c, precioUnitario: String(nuevo) } : c));
    const itemNuevo = { ...it, cotizaciones: cots };
    Object.assign(itemNuevo, reconciliarSeleccion({ ...it, cotizaciones: cots }, cots, servicio));
    patch({ items: solicitud.items.map((x) => (x.id === it.id ? itemNuevo : x)), ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}», cotización de ${nombreDe(cot)}: valor unitario ${fmt(antes)} → ${fmt(nuevo)}`, "precio", it.id) });
    mostrarToast(`Valor unitario del ítem ${idx + 1} actualizado (${fmt(antes)} → ${fmt(nuevo)})`);
    const iNueva = idxCotizacionActiva(itemNuevo, servicio);
    if (iNueva !== iAct) mostrarToast(`Con ese precio, la cotización recomendada del ítem ${idx + 1} pasó a ser la de ${nombreDe(cots[iNueva])}: la tabla muestra ahora ese valor.`, "alerta", { duracion: 9000 });
  };
  // Compras quita o pone el IVA de un ítem. Con cotizaciones es el MISMO dato del check «El proveedor tiene IVA» de la cotización que da
  // valor al ítem; sin cotizaciones es el IVA estimado del ítem (en servicios, el IVA que se calcula sobre la Utilidad o el Costo Directo).
  const cambiarIvaItem = (it, idx, valor) => {
    const servicio = solicitud.tipo === "servicio";
    const antes = ivaDeItem(it, servicio);
    if (valor === antes.valor) return;
    const pct = parseFloat(valor) || 0;
    const texto = (v) => (v === "0" ? "sin IVA" : servicio ? "con IVA" : `IVA ${v}%`);
    let nuevo, detalle;
    if (antes.cot) {
      const nombreDe = (c) => proveedores.find((p) => p.id === c?.proveedorId)?.nombre || c?.proveedorNombre || "proveedor";
      if (!window.confirm(`Vas a dejar ${texto(valor)} la cotización de ${nombreDe(antes.cot)} para «${it.nombre}». El total de la solicitud se recalcula.${it.cotizaciones.length > 1 ? "\n\nLas cotizaciones de los otros proveedores no cambian." : ""} ¿Continuar?`)) return;
      const cots = it.cotizaciones.map((c) => (c === antes.cot ? { ...c, proveedorSinIva: pct === 0, ivaPct: servicio ? 0 : pct } : c));
      nuevo = { ...it, cotizaciones: cots };
      Object.assign(nuevo, reconciliarSeleccion(nuevo, cots, servicio));
      detalle = `, cotización de ${nombreDe(antes.cot)}`;
      const iAct = it.cotizaciones.indexOf(antes.cot), iNueva = idxCotizacionActiva(nuevo, servicio);
      if (iNueva !== iAct) mostrarToast(`Con ese cambio, la cotización recomendada del ítem ${idx + 1} pasó a ser la de ${nombreDe(cots[iNueva])}: la tabla muestra ahora ese valor.`, "alerta", { duracion: 9000 });
    } else {
      nuevo = servicio ? { ...it, aiu: { ...(it.aiu || solicitud.aiu || {}), ivaQuitado: pct === 0 } } : { ...it, ivaEstimado: pct };
      detalle = "";
    }
    patch({ items: solicitud.items.map((x) => (x.id === it.id ? nuevo : x)), ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}»${detalle}: ${texto(antes.valor)} → ${texto(valor)}`, "iva", it.id) });
    mostrarToast(`Ítem ${idx + 1}: ${texto(valor)}`);
  };
  // Compras corrige la unidad de medida. La cantidad NO cambia. Las cotizaciones hechas en la misma unidad pasan a la nueva (el total no se
  // mueve); si alguna tiene una equivalencia (p. ej. 1 kilo = 2,2 libras) no se deja cambiar, porque esa cuenta quedaría mal.
  const cambiarUnidadItem = (it, idx, nueva) => {
    if (!nueva || nueva === it.unidad) return;
    const cots = it.cotizaciones || [];
    const conEquivalencia = cots.filter((c) => !cotizadaEnUnidad(c, it.unidad));
    if (conEquivalencia.length) {
      const nombres = conEquivalencia.map((c) => proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "Proveedor").join(", ");
      alert(`No se puede cambiar la unidad de «${it.nombre}» todavía: la cotización de ${nombres} usa una equivalencia con «${it.unidad}» y el total quedaría mal.\n\nPrimero deja esa cotización en «${it.unidad}» con equivalencia 1 y con su precio por ${it.unidad}; luego cambia la unidad.`);
      return;
    }
    if (cots.length && !window.confirm(`¿Cambiar la unidad de «${it.nombre}» de «${it.unidad}» a «${nueva}»?\n\nLa cantidad sigue siendo ${it.cantidad} y los precios ya cotizados se tomarán por ${nueva}. El total no cambia.`)) return;
    patch({
      items: solicitud.items.map((x) => (x.id === it.id ? { ...x, unidad: nueva, cotizaciones: cots.map((c) => ({ ...c, unidadCotizada: nueva })) } : x)),
      ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}»: unidad ${it.unidad} → ${nueva}`, "unidad", it.id),
    });
    mostrarToast(`Unidad del ítem ${idx + 1} actualizada (${it.unidad} → ${nueva}). La cantidad sigue en ${it.cantidad}.`);
  };
  const cambiarDetallesItem = (it, idx, valor) => {
    const nuevo = (valor || "").trim(), antes = (it.detalles || "").trim();
    if (nuevo === antes) return;
    patch({
      items: solicitud.items.map((x) => (x.id === it.id ? { ...x, detalles: nuevo } : x)),
      ocEnviada: registrarCambio(`Ítem ${idx + 1} «${it.nombre}»: ${antes ? `«${antes}»` : "(sin características)"} → ${nuevo ? `«${nuevo}»` : "(sin características)"}`, "detalles", it.id),
    });
    mostrarToast(`Características del ítem ${idx + 1} actualizadas`);
  };
  const corregirNombreItem = async (it, nuevoNombre) => {
    const nombre = (nuevoNombre || "").trim();
    if (!nombre || nombre === it.nombre) return;
    const existente = itemsCatalogo.find((c) => c.nombre.trim().toLowerCase() === nombre.toLowerCase());
    const actual = it.itemCatalogoId ? itemsCatalogo.find((c) => c.id === it.itemCatalogoId) : null;
    let catId = it.itemCatalogoId || null;
    if (existente) catId = existente.id; // ya existe con el nombre correcto en el catálogo: se vincula
    else if (actual) await guardarItemCatalogo?.({ ...actual, nombre }); // se corrige la entrada del catálogo que había creado el nombre mal escrito
    else { const creado = await guardarItemCatalogo?.({ nombre, unidadDefault: it.unidad, categoria: "" }); if (creado?.id) catId = creado.id; }
    patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, nombre, itemCatalogoId: catId || x.itemCatalogoId } : x)) });
    mostrarToast("Ítem corregido y guardado en el catálogo");
  };
  const fases = useAbiertosItems(FASES_DETALLE, true); // cada fase (sección) se puede expandir o contraer
  const abCot = useAbiertosItems(solicitud.items);   // cotizaciones de Compras
  const abComp = useAbiertosItems(solicitud.items);  // cuadro comparativo
  const abAdj = useAbiertosItems(solicitud.items);   // cotizaciones que adjunta el solicitante al corregir
  const abSug = useAbiertosItems(solicitud.items);   // plan de pagos sugerido al corregir
  const [rechazando, setRechazando] = useState(false);
  const [motivoRechazo, setMotivoRechazo] = useState("");
  const [motivoSel, setMotivoSel] = useState("");
  const [motivoNuevo, setMotivoNuevo] = useState("");
  const { datos: motivosRechazo, guardar: guardarMotivoRechazo } = useSupabaseTable('motivos_rechazo', { orderBy: 'nombre' });
  const motivoBase = motivoSel === "__nuevo__" ? motivoNuevo.trim() : motivoSel;
  const motivoCompleto = motivoBase ? (motivoRechazo.trim() ? `${motivoBase}: ${motivoRechazo.trim()}` : motivoBase) : motivoRechazo.trim();
  const { mostrar: mostrarToastBase } = useToast();
  // Los avisos de una acción ("Solicitud aprobada...", "Solicitud rechazada...") se muestran DESPUÉS de saber que el cambio quedó
  // guardado: si la base lo rechaza no sale ese aviso (sale el rojo de App: "El cambio NO se guardó"), y mientras se guarda el botón
  // principal queda bloqueado para no aprobar dos veces.
  const guardadoPendiente = useRef(null);
  const [guardandoSol, setGuardandoSol] = useState(false);
  const esError = (r) => r instanceof Error || (!!r && typeof r === "object" && "message" in r);
  // igual que los avisos: la campana de los demás solo se llena cuando el cambio quedó guardado de verdad
  const crearNotificacion = (...args) => {
    const pendiente = guardadoPendiente.current;
    if (!pendiente) return crearNotificacionBase?.(...args);
    pendiente.then((resultado) => { if (!esError(resultado)) crearNotificacionBase?.(...args); });
  };
  const mostrarToast = (mensaje, tipo = "ok", opciones) => {
    const pendiente = guardadoPendiente.current;
    if (!pendiente) return mostrarToastBase(mensaje, tipo, opciones); // sin guardado en curso: se muestra ya (p. ej. un error al generar un PDF)
    pendiente.then((resultado) => { if (!esError(resultado)) mostrarToastBase(mensaje, tipo, opciones); });
  };
  const [unificando, setUnificando] = useState(false);
  // recopila TODO lo adjuntado a la solicitud (cotizaciones, órdenes, soportes de recepción, factura, actas) y arma
  // un único PDF descargable, con índice — pensado para tener el expediente completo listo en una auditoría.
  // arma la línea de tiempo completa: cada cambio de estado (historialEstados) y, con quién y cuándo, cada
  // aprobación, rechazo, revisión de Compras, recepción y evaluación de proveedor que ya haya quedado registrada
  // fecha completa (con hora, como ya se usa en el historial del proceso en pantalla) o, si solo hay día
  // (ej. las de las firmas, que se guardan sin hora), la fecha en letras — sin pasar por Date() para esas,
  // que corre el día hacia atrás para Colombia (UTC-5) al convertir una fecha-sin-hora a huso horario local.
  const MESES_LARGO = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  const fmtFechaEvento = (fecha) => {
    if (!fecha) return "";
    if (String(fecha).includes("T")) return new Date(fecha).toLocaleString("es-CO");
    const [y, m, d] = String(fecha).split("-");
    return m && d ? `${parseInt(d, 10)} de ${MESES_LARGO[parseInt(m, 10) - 1]} de ${y}` : String(fecha);
  };
  const lineaTiempoSolicitud = () => {
    const eventos = [];
    (solicitud.historialEstados || []).forEach((h) => {
      const label = h.status === "rechazada" ? "Rechazada" : PASOS.find((p) => p.key === h.status)?.label || h.status;
      eventos.push({ fecha: h.fecha, texto: `Pasa a: ${label}` });
    });
    const ROL_LABEL = { jefe: "Jefe de Área (flujo anterior)", director: "Director de Área", financiera: "Dirección Financiera", gerencia: "Gerencia" };
    Object.entries(ROL_LABEL).forEach(([campo, rolLabel]) => {
      const f = solicitud.firmas?.[campo];
      if (!f?.fecha) return;
      eventos.push({ fecha: f.fecha, texto: f.aprobado ? `Aprobada por ${f.nombre} (${rolLabel})` : `Rechazada por ${f.nombre} (${rolLabel})${f.observacion ? `: "${f.observacion}"` : ""}` });
    });
    if (solicitud.revisionCompras?.fecha && solicitud.revisionCompras.estado !== "pendiente") {
      eventos.push({ fecha: solicitud.revisionCompras.fecha, texto: solicitud.revisionCompras.estado === "aprobada" ? `Revisión de Compras aprobada por ${solicitud.revisionCompras.usuario}` : `Revisión de Compras rechazada por ${solicitud.revisionCompras.usuario}${solicitud.revisionCompras.observacion ? `: "${solicitud.revisionCompras.observacion}"` : ""}` });
    }
    if (solicitud.ultimoRechazo?.fecha) {
      eventos.push({ fecha: solicitud.ultimoRechazo.fecha, texto: `Rechazada por ${solicitud.ultimoRechazo.nombre} (${solicitud.ultimoRechazo.rol})${solicitud.ultimoRechazo.observacion ? `: "${solicitud.ultimoRechazo.observacion}"` : ""}` });
    }
    if (solicitud.recepcion?.fecha && solicitud.recepcion.recibidoSatisfaccion) {
      eventos.push({ fecha: solicitud.recepcion.fecha, texto: `Recepción registrada ${solicitud.recepcion.tipoRecepcion === "observaciones" ? "con observaciones" : "a satisfacción"} por ${solicitud.recepcion.usuario}` });
    }
    if (solicitud.evaluacionProveedor?.completada && solicitud.evaluacionProveedor.fechaCompletado) {
      eventos.push({ fecha: solicitud.evaluacionProveedor.fechaCompletado, texto: "Evaluación del proveedor completada" });
    }
    // para ordenar: una fecha sin hora (las de firmas/revisión/recepción) se trata como el final de ese día, para
    // que un evento del mismo día con hora exacta (un cambio de estado) quede antes — si no, un "Aprobada por..."
    // sin hora podía terminar apareciendo ANTES de "Pasa a: Aprobación..." del mismo día, lo cual no puede ser.
    const claveOrden = (f) => (String(f).includes("T") ? String(f) : `${f}T23:59:59`);
    return eventos.sort((a, b) => claveOrden(a.fecha).localeCompare(claveOrden(b.fecha))).map((ev) => ({ ...ev, fecha: fmtFechaEvento(ev.fecha) }));
  };
  const unificarArchivosAuditoria = async () => {
    const items = [];
    try {
      const resumenBytes = await generarResumenSolicitudPDF({
        folio: solicitud.folio, tipo: solicitud.tipo === "compra" ? "Solicitud de compra" : "Orden de servicio/trabajo",
        area: area?.nombre, empresa: empresa?.nombre, solicitante: solicitante?.nombre,
        fechaCreacion: solicitud.fechaCreacion, fechaEstimada: solicitud.fechaEstimada || "—",
        objetivo: solicitud.objetivo, justificacion: solicitud.justificacion,
        estadoActual: estadoMostrado(solicitud), total: fmt(totalSolicitud(solicitud)),
        timeline: lineaTiempoSolicitud(),
      });
      items.push({ titulo: "Resumen y línea de tiempo de la solicitud", tipo: "pdf", bytes: resumenBytes });
    } catch (e) {
      console.error("Error generando el resumen de la solicitud:", e);
    }
    solicitud.items.forEach((it, i) => (it.cotizaciones || []).forEach((c) => {
      if (c.archivoNombre) items.push({ titulo: `Ítem ${i + 1} (${it.nombre}) — cotización de ${c.proveedorNombre || proveedores.find((p) => p.id === c.proveedorId)?.nombre || "proveedor"}`, path: c.archivoNombre });
    }));
    [...(solicitud.ocEnviada?.ordenesProveedor || []), ...(solicitud.ocEnviada?.historialOrdenes || [])].forEach((o) => {
      // una orden archivada (reemplazada por un cambio) se marca para que quede claro en el expediente que ya no es la vigente
      const estado = o.estadoOrden && o.estadoOrden !== "enviada" ? ` — ${o.estadoOrden === "cambiada" ? "reemplazada por cambio" : "cancelada"}` : "";
      if (o.archivoOriginalUrl) items.push({ titulo: `Orden — ${o.proveedorNombre} (documento generado)${estado}`, path: o.archivoOriginalUrl });
      if (o.archivoFirmadoUrl) items.push({ titulo: `Orden — ${o.proveedorNombre} (firmada)${estado}`, path: o.archivoFirmadoUrl });
      if (o.archivoAceptadoUrl) items.push({ titulo: `Orden — ${o.proveedorNombre} (aceptada por el proveedor)${estado}`, path: o.archivoAceptadoUrl });
    });
    (solicitud.recepcion?.archivos || []).forEach((path, i) => items.push({ titulo: `Recepción — soporte ${i + 1}`, path }));
    (solicitud.recepcion?.facturas || (solicitud.recepcion?.facturaUrl ? [{ numero: "", url: solicitud.recepcion.facturaUrl }] : [])).forEach((f, i) => items.push({ titulo: `Factura del proveedor${f.numero ? ` N.° ${f.numero}` : ` ${i + 1}`}`, path: f.url }));
    (solicitud.recepcion?.actas || []).forEach((a, i) => items.push({ titulo: `Acta de recibo ${i + 1}`, path: urlActa(a) }));
    if (!items.length) { mostrarToast("Esta solicitud no tiene archivos adjuntos para unificar.", "alerta"); return; }
    setUnificando(true);
    try {
      // los que ya vienen listos (el resumen, generado por la propia app) pasan tal cual — solo los que tienen una
      // ruta en Storage necesitan resolverse a una URL firmada primero
      const conBytes = items.filter((it) => it.bytes);
      const conRuta = items.filter((it) => !it.bytes);
      const conUrl = await Promise.all(conRuta.map(async (it) => ({ ...it, url: await obtenerUrlFirmada(it.path) })));
      const listos = [
        ...conBytes.map((it) => ({ titulo: it.titulo, bytes: it.bytes, tipo: it.tipo || "pdf" })),
        ...conUrl.filter((it) => it.url).map((it) => ({ titulo: it.titulo, url: it.url, tipo: /\.pdf(\?|$)/i.test(it.path) ? "pdf" : "imagen" })),
      ];
      const sinUrl = conUrl.length - conUrl.filter((it) => it.url).length;
      if (!listos.length) { mostrarToast("No se pudo acceder a ninguno de los archivos adjuntos.", "alerta"); return; }
      const { bytes, resultados } = await unificarArchivosPDF({ folio: solicitud.folio, titulo: `Expediente de auditoría — ${solicitud.folio}`, items: listos });
      const blob = new Blob([bytes], { type: "application/pdf" });
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url; a.download = `Auditoria_${solicitud.folio}.pdf`; document.body.appendChild(a); a.click(); a.remove();
      URL.revokeObjectURL(url);
      const incluidos = resultados.filter((r) => r.ok).length;
      const fallidos = resultados.length - incluidos + sinUrl;
      mostrarToast(fallidos > 0 ? `Expediente descargado: ${incluidos} de ${resultados.length + sinUrl} archivo(s) incluido(s) — ${fallidos} no se pudieron incluir.` : `Expediente descargado con los ${incluidos} archivo(s) de la solicitud.`, fallidos > 0 ? "alerta" : "ok", { duracion: 7000 });
    } catch (e) {
      console.error("Error unificando archivos:", e);
      mostrarToast("No se pudo generar el expediente unificado. Inténtalo de nuevo.", "alerta");
    }
    setUnificando(false);
  };
  const area = areas.find((a) => a.id === solicitud.areaId);
  const departamento = departamentos.find((d) => d.id === solicitud.departamentoId);
  const empresa = empresas.find((e) => e.id === solicitud.empresaId);
  const solicitante = usuarios.find((u) => u.id === solicitud.solicitanteId);
  const total = totalSolicitud(solicitud);
  const areaPresup = areas.find((a) => a.id === solicitud.areaId);
  const comprometidoAreaDet = (solicitudes || []).filter((x) => x.areaId === solicitud.areaId && x.id !== solicitud.id && !ESTADOS_SIN_COMPROMISO.includes(x.status)).reduce((acc, x) => acc + totalSolicitud(x), 0);
  // en servicios cada cotización debe traer sus tres % de AIU: sin ellos el total (y el IVA sobre la Utilidad) quedaría mal
  // una selección que no es la recomendada por el sistema necesita justificación (Compras la escribe al elegir)
  const seleccionSinJustificar = !eligioRecomendadaGeneral(solicitud.items, solicitud.tipo === "servicio") && solicitud.items.some((i) => (i.cotizaciones || []).length > 1 && i.cotizacionSeleccionada !== null && i.cotizacionSeleccionada !== undefined && i.cotizacionSeleccionada !== mejorCotizacionIdx(i.cotizaciones, i.cantidad, solicitud.tipo === "servicio", i.aiu) && !String(i.observacionSeleccion || "").trim());
  const aiuFaltante = solicitud.tipo === "servicio" && solicitud.items.some((i) => (i.cotizaciones || []).some((c) => !aiuCompleto(c.aiu) && !aiuCompleto(i.aiu)));
  const todasCotizadas = !aiuFaltante && solicitud.items.every((i) => i.cotizaciones.length > 0 && i.cotizaciones.every((c) => c.proveedorId || (c.proveedorNombre || "").trim()) && !cotizacionUnicaSinJustificar(i) && !itemConPrecioInvalido(i));
  // Compras agregó un ítem estando ya en el cuadro comparativo: no se envía a aprobación hasta que todo quede cotizado (si no, saldría de la orden)
  const faltaCotizarAgregado = solicitud.status === "comparativo" && !todasCotizadas && (solicitud.ocEnviada?.cambiosLog || []).some((l) => l.tipo === "agregado");
  const revisaCotizaciones = solicitud.status === "cotizando" || faltaCotizarAgregado;
  const comparativoBloqueado = ["orden", "oc_enviada", "recepcion", "completada"].includes(solicitud.status);
  const patch = (fields) => {
    if (fields.items) {
      const r = ajustarPlanesPorCambioDeTotal(solicitud, fields.items);
      if (r.ajustados.length) {
        fields = { ...fields, items: r.items };
        mostrarToast(r.reconfirmar.length ? `El total cambió: el plan de pagos de ${r.reconfirmar.join(", ")} se ajustó solo (mismas proporciones y fechas) y debe confirmarse de nuevo.` : `El total cambió: el plan de pagos de ${r.ajustados.join(", ")} se ajustó solo para seguir cuadrando.`, "alerta", { duracion: 8000 });
      }
    }
    const guardado = Promise.resolve(onUpdate({ ...solicitud, ...fields }));
    guardadoPendiente.current = guardado;
    setGuardandoSol(true);
    guardado.finally(() => { if (guardadoPendiente.current === guardado) { guardadoPendiente.current = null; setGuardandoSol(false); } });
    return guardado;
  };

  const reabrirSolicitud = () => {
    const { status: destino, campo, revision, reiniciaDirector } = pasoDelRechazo(solicitud);
    const cambios = {
      status: destino,
      historialEstados: empujarHistorial(destino),
      notificaciones: notificar(`Solicitud reabierta por ${currentUser.nombre} (${currentUser.rol}) para corregir y volver a enviar.`),
    };
    // guarda el motivo del rechazo aparte ANTES de reiniciar la firma — si no, se pierde y nadie
    // puede ver después por qué se devolvió (la firma queda limpia para la próxima aprobación)
    if (campo && solicitud.firmas?.[campo]) {
      cambios.ultimoRechazo = { nombre: solicitud.firmas[campo].nombre, observacion: solicitud.firmas[campo].observacion, fecha: solicitud.firmas[campo].fecha };
    }
    if (campo) cambios.firmas = { ...solicitud.firmas, [campo]: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null } };
    // rechazo de Compras: lo corrige el solicitante (agrega ítems, ajusta datos) y el director vuelve a aprobar
    if (reiniciaDirector) cambios.firmas = { ...(cambios.firmas || solicitud.firmas), director: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null } };
    if (revision) cambios.revisionCompras = { estado: "pendiente", observacion: "", usuario: "", fecha: "" };
    // mientras se corrige, el director NO puede aprobarla: solo cuando el solicitante pulse «Reenviar solicitud»
    if (destino === "aprobacion_director") cambios.esperandoReenvio = true;
    patch(cambios);
    mostrarToast("Solicitud reabierta para corregir");
  };

  // la orden de un proveedor cambió (precio, cantidades, alcance...) después de enviada: la solicitud se reabre a
  // "Revisión y cotizaciones" para que Compras vuelva a cotizar; las aprobaciones que dependen del precio
  // (Dirección Financiera y Gerencia) se reinician — jefe y director NO, porque la necesidad en sí no cambió.
  // La orden que quedó marcada como "cambiada" se archiva en ocEnviada.historialOrdenes, sin perderla, para que
  // siga apareciendo en el expediente de auditoría aunque ya no sea la vigente.
  const reabrirPorCambioDeOrden = (ordenCambiada, motivo) => {
    const ordenesActuales = (solicitud.ocEnviada.ordenesProveedor || []).map((o) => (o === ordenCambiada ? { ...o, estadoOrden: "cambiada", notaEstadoOrden: motivo, estadoOrdenPor: currentUser.nombre, estadoOrdenFecha: hoy() } : o));
    const historialOrdenes = [...(solicitud.ocEnviada.historialOrdenes || []), ...ordenesActuales.filter((o) => o === ordenCambiada || mismoProveedor(o, ordenCambiada))];
    // la recepción anterior (a satisfacción / con observaciones) ya no vale: la orden cambió. Se archiva y la recepción queda en
    // blanco para que el solicitante la marque de nuevo cuando la orden nueva llegue a ese paso.
    const hayRecepcionPrevia = !!(solicitud.recepcion?.recibidoSatisfaccion || solicitud.recepcion?.archivos?.length || solicitud.recepcion?.facturas?.length || solicitud.recepcion?.actas?.length || solicitud.recepcion?.comentario);
    const historialRecepciones = [...(solicitud.ocEnviada.historialRecepciones || []), ...(hayRecepcionPrevia ? [{ ...solicitud.recepcion, archivadaEn: ahoraISO(), archivadaPor: currentUser.nombre, motivo: `Cambio en la orden de ${ordenCambiada.proveedorNombre}` }] : [])];
    const cambiosLog = [...(solicitud.ocEnviada.cambiosLog || []), { id: nextId(), tipo: "orden", fecha: ahoraISO(), usuario: currentUser.nombre, proveedor: ordenCambiada.proveedorNombre, texto: `Orden de ${ordenCambiada.proveedorNombre} marcada como cambiada: "${motivo}"` }];
    patch({
      recepcion: { archivos: [], facturas: [], actas: [], comentario: "", variacionesOT: "", recibidoSatisfaccion: false, tipoRecepcion: null, usuario: "", fecha: "" },
      status: "cotizando",
      historialEstados: empujarHistorial("cotizando"),
      revisionCompras: { estado: "pendiente", observacion: "", usuario: "", fecha: "" },
      firmas: {
        ...solicitud.firmas,
        financiera: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
        gerencia: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      },
      ocEnviada: { ...solicitud.ocEnviada, ordenesProveedor: ordenesActuales.filter((o) => !mismoProveedor(o, ordenCambiada)), historialOrdenes, historialRecepciones, cambiosLog },
      notificaciones: notificar(`La orden de ${solicitud.folio} para ${ordenCambiada.proveedorNombre} cambió: "${motivo}". La solicitud vuelve a Revisión y cotizaciones y deberá aprobarse de nuevo.`),
    });
    anunciar(`Solicitud ${solicitud.folio} reabierta a Revisión y cotizaciones por cambio en la orden de ${ordenCambiada.proveedorNombre}`, [solicitante, ...usuariosDeRol("Compras")], `La orden de ${solicitud.folio} para ${ordenCambiada.proveedorNombre} cambió ("${motivo}"). La solicitud volvió a Revisión y cotizaciones; la recepción se hará de nuevo.`, "alerta", { duracion: 7000 });
  };

  // Corrección de una orden YA generada pero aún NO enviada al proveedor (estado "Orden generada"): vuelve a "Revisión y cotizaciones"
  // para corregir la cotización. Las órdenes generadas se archivan en el historial (no se pierden) y Financiera/Gerencia aprueban de nuevo.
  const devolverOrdenACotizacion = (motivo) => {
    const ordenes = solicitud.ocEnviada?.ordenesProveedor || [];
    const archivadas = ordenes.map((o) => ({ ...o, estadoOrden: "cambiada", notaEstadoOrden: motivo, estadoOrdenPor: currentUser.nombre, estadoOrdenFecha: hoy() }));
    const cambiosLog = [...(solicitud.ocEnviada?.cambiosLog || []), { id: nextId(), tipo: "orden", fecha: ahoraISO(), usuario: currentUser.nombre, proveedor: "", texto: `Orden generada devuelta a Revisión y cotizaciones: ${motivo}` }];
    patch({
      status: "cotizando",
      historialEstados: empujarHistorial("cotizando"),
      revisionCompras: { estado: "pendiente", observacion: "", usuario: "", fecha: "" },
      firmas: {
        ...solicitud.firmas,
        financiera: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
        gerencia: { aprobado: null, nombre: null, fecha: null, observacion: "", fotoUrl: null },
      },
      ocEnviada: { ...solicitud.ocEnviada, ordenesProveedor: [], historialOrdenes: [...(solicitud.ocEnviada?.historialOrdenes || []), ...archivadas], cambiosLog },
      notificaciones: notificar(`La orden de ${solicitud.folio} se devolvió a Revisión y cotizaciones: "${motivo}". Deberá aprobarse de nuevo.`),
    });
    anunciar(`Solicitud ${solicitud.folio} devuelta a Revisión y cotizaciones`, [solicitante, ...usuariosDeRol("Compras")], `La orden de ${solicitud.folio} se devolvió a Revisión y cotizaciones ("${motivo}"). Compras corrige la cotización y se aprueba de nuevo.`, "alerta", { duracion: 7000 });
  };

  // El botón de la acción principal ("Aprobar como...", "Enviar a...") está al FINAL de la solicitud, debajo de las firmas y del historial.
  // Esto lleva hasta ahí con un desplazamiento suave y lo resalta unos segundos, para que "el siguiente paso" no haya que buscarlo.
  const [resaltarAccion, setResaltarAccion] = useState(false);
  const irAlBotonPrincipal = () => {
    const destino = typeof document !== "undefined" ? (document.getElementById("boton-accion-principal") || document.getElementById("zona-accion-principal")) : null;
    if (!destino) return;
    destino.scrollIntoView?.({ behavior: "smooth", block: "center" });
    setResaltarAccion(true);
    setTimeout(() => setResaltarAccion(false), 4500);
  };
  // ya están confirmados los planes de pago de TODOS los ítems: se guarda, se avisa en pantalla cuál es el siguiente paso y, si le toca a
  // otra persona, se le notifica a quien debe hacerlo
  const alConfirmarTodosLosPlanes = (items) => {
    const sol2 = { ...solicitud, items };
    const sig = siguientePasoPlanes(sol2, currentUser);
    const texto = sig.accion
      ? `Todos los planes de pago de ${solicitud.folio} quedaron confirmados por ${currentUser.nombre}. Siguiente paso: «${sig.accion}» — le corresponde a ${sig.responsable}.`
      : `Todos los planes de pago de ${solicitud.folio} quedaron confirmados por ${currentUser.nombre}.`;
    patch({ items, notificaciones: notificar(texto) });
    mostrarToast(
      sig.accion ? `✓ Todos los ítems confirmados · Siguiente paso: «${sig.accion}»${sig.yo ? " — pulsa aquí para ir al botón (está al final de la solicitud)" : ` — le corresponde a ${sig.responsable}`}` : "✓ Todos los ítems confirmados",
      "ok",
      { duracion: 12000, onClick: sig.accion && sig.yo ? irAlBotonPrincipal : undefined }
    );
    if (sig.accion && !sig.yo && sig.rol) usuarios.filter((u) => u.rol === sig.rol).forEach((u) => crearNotificacion?.(u.id, `Los planes de pago de ${solicitud.folio} quedaron confirmados: ya puedes «${sig.accion}».`, solicitud.id));
  };

  // correo inmediato a Dirección Financiera (aprobación pendiente o firma de la orden pendiente)
  const avisarPorCorreoFinanciera = (asunto, texto, textoBoton) => {
    usuariosDeRol("Dirección Financiera").filter((u) => u.email && u.id !== currentUser?.id).forEach((u) => {
      enviarCorreo(
        u.email,
        asunto,
        plantillaCorreo({
          empresas: empresa ? [empresa] : [],
          titulo: asunto,
          saludo: `Hola ${u.nombre},`,
          parrafos: [texto],
          datos: [["Solicitud", solicitud.folio], ["Empresa", empresa?.nombre], ["Área", area?.nombre], ["Objetivo", solicitud.objetivo], ["Valor", fmt(total)]].filter((d) => d[1]),
          boton: { texto: textoBoton, url: `${URL_APP}#/pendientes` },
        })
      );
    });
  };
  // el solicitante confirma que ya corrigió y avisa por correo a quien le toca aprobar ahora
  const reenviarParaAprobacion = () => {
    const responsable = directorDelArea(solicitud.areaId, usuarios);
    if (responsable?.email) {
      enviarCorreo(
        responsable.email,
        `Solicitud corregida y lista para tu aprobación: ${solicitud.folio}`,
        `<p>Hola ${responsable.nombre},</p><p>${currentUser.nombre} corrigió la solicitud <b>${solicitud.folio}</b> y quedó lista de nuevo para tu aprobación.</p><p><b>Objetivo:</b> ${solicitud.objetivo}</p>`
      );
    }
    patch({ esperandoReenvio: false, notificaciones: notificar(responsable?.email ? `${currentUser.nombre} reenvió la solicitud corregida. Correo enviado a ${responsable.nombre} (${responsable.email}).` : `${currentUser.nombre} reenvió la solicitud corregida. No hay un responsable con correo configurado para notificar.`) });
    if (responsable?.email) anunciar(`Corrección de ${solicitud.folio} reenviada — se avisó a ${responsable.nombre}`, [responsable], `${currentUser.nombre} corrigió la solicitud ${solicitud.folio} y quedó lista de nuevo para tu aprobación.`);
    else { anunciar(`Corrección de ${solicitud.folio} reenviada`, [responsable].filter(Boolean), `${currentUser.nombre} corrigió la solicitud ${solicitud.folio} y quedó lista de nuevo para tu aprobación.`); mostrarToast("No hay un responsable con correo configurado: el aviso por correo no se envió.", "alerta", { duracion: 7000 }); }
  };
  const empujarHistorial = (status) => [...solicitud.historialEstados, { status, fecha: ahoraISO() }];
  const notificar = (mensaje) => [...solicitud.notificaciones, { fecha: ahoraISO(), mensaje }];
  // aviso verde para quien ejecuta + campana para él y para el siguiente responsable
  // los avisos y correos solo salen si el guardado que los acompaña quedó hecho (antes salían aunque la base no guardara el cambio)
  const anunciar = (texto, para = [], mensajePara, tipo = "ok", opciones) => {
    const enviar = () => anunciarCambio({ mostrar: mostrarToast, crearNotificacion, currentUser, solicitud, texto, tipo, opciones, para, mensajePara });
    const guardando = guardadoPendiente.current;
    if (guardando) guardando.then((err) => { if (!err) enviar(); }); else enviar();
  };
  const usuariosDeRol = (...roles) => usuarios.filter((u) => roles.includes(u.rol));

  const registroCots = useRef({});
  const [guardandoCots, setGuardandoCots] = useState(false);
  // botón único de la sección: cada ítem valida y devuelve sus cotizaciones; todo se guarda en un solo cambio
  const guardarTodasLasCotizaciones = async (aplicar) => {
    setGuardandoCots(true);
    try {
      const mapa = {};
      for (const [itemId, fn] of Object.entries(registroCots.current)) {
        const r = await fn({ retornar: true });
        if (r === null) return;
        if (r) mapa[itemId] = r;
      }
      aplicar(mapa);
      mostrarToast("Cotizaciones guardadas correctamente", "ok");
    } finally { setGuardandoCots(false); }
  };
  const guardarCotizaciones = (itemId, cots) => guardarCotizacionesLote({ [itemId]: cots });
  const guardarCotizacionesLote = (mapaTodo) => {
    // al quitar un ítem, su formulario se cierra y podría mandar un último guardado automático con la solicitud de antes: se ignora (si no, el ítem volvería)
    const mapa = Object.fromEntries(Object.entries(mapaTodo).filter(([id]) => !itemsQuitados.current.has(id) && solicitud.items.some((i) => String(i.id) === id)));
    if (!Object.keys(mapa).length) return;
    // el AIU se edita en el panel de costos indirectos: el formulario de cotización guarda todo lo demás pero conserva
    // el AIU que ya esté guardado (si no, cualquier cambio en el formulario borraría lo que se puso en el panel)
    const cambios = [];
    const fusionadasPorItem = {};
    Object.entries(mapa).forEach(([itemId, cots]) => {
      const previas = solicitud.items.find((i) => i.id === itemId)?.cotizaciones || [];
      const fusionadas = cots.map((c) => {
        const previa = (c.id && previas.find((x) => x.id === c.id)) || previas.find((x) => !x.id && x.proveedorId === c.proveedorId && x.precioUnitario === c.precioUnitario);
        return previa && previa.aiu ? { ...c, aiu: previa.aiu } : c;
      });
      // el formulario se guarda solo al abrirse: si no trae nada distinto (y no hay otro guardado en camino) no se vuelve a guardar la solicitud
      if (!guardadoPendiente.current && JSON.stringify(fusionadas) === JSON.stringify(previas)) return;
      fusionadasPorItem[itemId] = fusionadas;
      if (enCambioDeOrden) {
        const numItem = solicitud.items.findIndex((i) => i.id === itemId) + 1;
        const nombreItem = solicitud.items.find((i) => i.id === itemId)?.nombre || "";
        fusionadas.forEach((c) => {
          const previa = (c.id && previas.find((x) => x.id === c.id)) || previas.find((x) => x.proveedorId === c.proveedorId);
          const antes = previa ? precioFinalEfectivo(previa) : 0; const despues = precioFinalEfectivo(c);
          if (previa && Math.round(antes) !== Math.round(despues)) cambios.push(`Ítem ${numItem} «${nombreItem}», cotización de ${c.proveedorNombre || "proveedor"}: precio ${fmt(antes)} → ${fmt(despues)}`);
          if (previa && !!previa.proveedorSinIva !== !!c.proveedorSinIva) cambios.push(`Ítem ${numItem} «${nombreItem}», cotización de ${proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "proveedor"}: se marcó que el proveedor ${c.proveedorSinIva ? "NO tiene" : "SÍ tiene"} IVA`);
          if (!previa) cambios.push(`Ítem ${numItem} «${nombreItem}»: nueva cotización de ${c.proveedorNombre || "proveedor"} por ${fmt(despues)}`);
        });
      }
    });
    if (!Object.keys(fusionadasPorItem).length) return;
    const extra = cambios.length ? { ocEnviada: { ...solicitud.ocEnviada, cambiosLog: [...(solicitud.ocEnviada?.cambiosLog || []), ...cambios.map((texto) => ({ id: nextId(), tipo: "precio", fecha: ahoraISO(), usuario: currentUser.nombre, texto }))] } } : {};
    patch({ items: solicitud.items.map((i) => (i.id in fusionadasPorItem ? { ...i, cotizaciones: fusionadasPorItem[i.id], ...reconciliarSeleccion(i, fusionadasPorItem[i.id], solicitud.tipo === "servicio") } : i)), ...extra });
  };
  const [mostrarCotGeneralCompras, setMostrarCotGeneralCompras] = useState(false);
  // aplica una misma cotización (proveedor + archivo) a varios ítems a la vez, cada uno con su propio precio
  const aplicarCotizacionGeneralCompras = (precios, cotizacionBase, pagosPorItem, propiosPorItem) => {
    patch({
      items: solicitud.items.map((i) => {
        if (!(i.id in precios)) return i;
        const nuevas = agregarOReemplazarCot(i.cotizaciones, { ...cotizacionBase, ...(propiosPorItem?.[i.id] || {}), id: idCotizacion(), pagos: pagosPorItem?.[i.id] || null, precioUnitario: precios[i.id], unidadCotizada: i.unidad, factorConversion: 1 }, proveedores);
        if (!nuevas) return i;
        return { ...i, cotizaciones: nuevas, ...reconciliarSeleccion(i, nuevas, solicitud.tipo === "servicio") };
      }),
    });
    setMostrarCotGeneralCompras(false);
  };
  // al cambiar el proveedor de un ítem, su plan de pagos pasa a ser el que ese proveedor cotizó (pago único / por etapas / anticipo),
  // ajustado al nuevo total. Si el plan ya estaba confirmado, queda por confirmar de nuevo, porque era el de otro proveedor.
  const seleccionarCotizaciones = (asignaciones, obs) => {
    // elegir el proveedor del cuadro comparativo es solo de Compras, y solo mientras la orden no se haya generado
    if (!puedeGestionarCotizaciones(currentUser) || comparativoBloqueado) { mostrarToast("Solo Compras puede elegir el proveedor del cuadro comparativo.", "alerta"); return; }
    const sinIvaSel = solicitud.tipo === "servicio";
    let planCambiado = false;
    const items = solicitud.items.map((i) => {
      const a = asignaciones.find((x) => x.itemId === i.id);
      if (!a) return i;
      const idx = a.idx;
      const nuevo = { ...i, cotizacionSeleccionada: idx, observacionSeleccion: obs === JUSTIFICACION_RECOMENDADA_GENERAL && idx === mejorCotizacionIdx(i.cotizaciones, i.cantidad, sinIvaSel, i.aiu) ? "" : obs };
      const cambioProveedor = idxCotizacionActiva(i, sinIvaSel) !== idx;
      const cot = i.cotizaciones?.[idx];
      if (cambioProveedor && cot && planTieneValores(cot.pagos)) {
        const total = totalItemConAiu(nuevo, sinIvaSel);
        const plan = total > 0 ? reescalarPlanPago({ ...planPagosVacio(), ...cot.pagos }, total) : { ...planPagosVacio(), ...cot.pagos };
        nuevo.pagos = exigeAnticipoPago(nuevo) ? planPagoAnticipado(i.pagos?.pagoUnico?.fecha ? i.pagos : plan, total) : plan;
        if (nuevo.pagosConfirmados) { nuevo.pagosConfirmados = false; delete nuevo.pagosConfirmadosPor; }
        planCambiado = true;
      }
      return nuevo;
    });
    patch({ items });
    if (planCambiado) mostrarToast("Cambió el proveedor: el plan de pagos se actualizó al de ese proveedor. Revísalo y confírmalo.");
  };
  const seleccionarCotizacion = (itemId, idx, obs) => seleccionarCotizaciones([{ itemId, idx }], obs);
  const [modoComp, setModoComp] = useState(null); // null = según el caso; "general" | "items"
  const decidirRevisionCompras = (estado, obs) => {
    if (estado === "rechazada") { anunciar("Revisión rechazada — se devolvió al solicitante", [solicitante], `Tu solicitud ${solicitud.folio} fue rechazada por Compras.${obs ? ` Motivo: "${obs}"` : ""}`, "alerta"); patch({ status: "rechazada", ultimoRechazo: { nombre: currentUser.nombre, rol: currentUser.rol, observacion: obs, fecha: hoy(), pasoOrigen: solicitud.status }, revisionCompras: { estado, observacion: obs, usuario: currentUser.nombre, fecha: hoy() }, notificaciones: notificar(`Correo simulado a ${solicitante?.nombre}: tu solicitud ${solicitud.folio} fue rechazada por Compras.`) }); return; }
    patch({ revisionCompras: { estado, observacion: obs, usuario: currentUser.nombre, fecha: hoy() } });
    anunciar(`Revisión de Compras de ${solicitud.folio} aprobada — ya se puede cotizar`, [solicitante], `Compras aprobó la revisión de ${solicitud.folio}.`);
  };

  const puedeActuar = () => {
    switch (solicitud.status) {
      case "aprobacion_director": return puedeAprobarDirector(currentUser, solicitud) && (!solicitud.esperandoReenvio || currentUser.rol === "Administrador");
      case "cotizando": return puedeGestionarCotizaciones(currentUser) && (solicitud.tipo !== "compra" || solicitud.revisionCompras.estado === "aprobada");
      case "comparativo": return puedeGestionarCotizaciones(currentUser);
      case "aprobacion_financiera": return puedeAprobarFinanciera(currentUser);
      case "aprobacion_gerencia": return puedeAprobarGerencia(currentUser);
      case "orden": return puedeGestionarCotizaciones(currentUser); // enviar la orden al proveedor lo hace solo Compras
      case "oc_enviada": return puedeGestionarCotizaciones(currentUser) || currentUser.rol === "Solicitante" || currentUser.rol === "Consulta de órdenes"; // Recepción confirma que llegó lo pedido
      case "recepcion": return puedeGestionarCotizaciones(currentUser); // el cierre final (marcar completada) lo hace Compras
      default: return true;
    }
  };

  const firmar = () => ({ aprobado: true, nombre: currentUser.nombre, cargo: currentUser.cargo || "", empresa: empresa?.nombre || "", fecha: hoy(), observacion, fotoUrl: currentUser.firmaFotoUrl || null });
  const avanzar = () => {
    const s = solicitud.status;
    // notifica a TODOS los usuarios de un rol (para Dirección Financiera/Gerencia, que suelen ser varios)
    if (s === "aprobacion_director" && !prioridadSel) { mostrarToast("Elige la prioridad (Alto, Medio o Bajo) antes de aprobar.", "alerta"); return; }
    if (s === "aprobacion_director") { marcarPrioridadAlta(solicitud.folio, prioridadSel === "Alto"); patch({ status: "cotizando", prioridad: prioridadSel, firmas: { ...solicitud.firmas, director: firmar() }, historialEstados: empujarHistorial("cotizando"), notificaciones: notificar(`Correo simulado a Compras: solicitud ${solicitud.folio} aprobada, lista para cotizar.`) }); anunciar(`✓ Solicitud ${solicitud.folio} aprobada como director de área — enviada a Compras para cotizar`, [...usuariosDeRol("Compras"), solicitante], `La solicitud ${solicitud.folio} ya está aprobada por ${currentUser.nombre} y lista para cotizar.`); }
    else if (s === "cotizando" && todasCotizadas) { patch({ status: "comparativo", historialEstados: empujarHistorial("comparativo") }); anunciar(`Cuadro comparativo de ${solicitud.folio} generado. Falta un último paso: revísalo y pulsa el botón del final para enviarla a aprobación.`, [], "", "alerta", { duracion: 9000, onClick: () => setTimeout(irAlBotonPrincipal, 50) }); setTimeout(irAlBotonPrincipal, 400); }
    else if (s === "comparativo") {
      if (faltaCotizarAgregado) { mostrarToast("Falta completar la cotización del ítem que se agregó.", "alerta"); return; }
      const sinConfirmar = proveedoresSinConfirmar(solicitud, proveedores);
      if (sinConfirmar.length) mostrarToast(textoProveedoresSinConfirmar(sinConfirmar), "alerta", { duracion: 9000 }); // solo avisa: no bloquea
      if (seleccionSinJustificar) { mostrarToast("Falta la justificación de elegir un proveedor que no es el recomendado por el sistema (en el cuadro comparativo).", "alerta", { duracion: 7000 }); return; }
      const next = requiereDireccion(total) ? "aprobacion_financiera" : requiereGerencia(total) ? "aprobacion_gerencia" : "orden";
      patch({ status: next, historialEstados: empujarHistorial(next), notificaciones: notificar(`Correo simulado: solicitud ${solicitud.folio} avanza a ${PASOS.find((p) => p.key === next)?.label}.`) });
      if (next === "aprobacion_financiera") { anunciar(`Solicitud ${solicitud.folio} enviada a Dirección Financiera para su aprobación`, usuariosDeRol("Dirección Financiera"), `La solicitud ${solicitud.folio} está pendiente de tu aprobación.`); avisarPorCorreoFinanciera(`Solicitud pendiente de tu aprobación: ${solicitud.folio}`, `La solicitud <b>${solicitud.folio}</b> terminó el cuadro comparativo y está pendiente de tu aprobación.`, "Revisar y aprobar la solicitud"); }
      else if (next === "aprobacion_gerencia") anunciar(`Solicitud ${solicitud.folio} enviada a Gerencia para su aprobación`, usuariosDeRol("Gerencia"), `La solicitud ${solicitud.folio} está pendiente de tu aprobación.`);
      else { anunciar(`Orden de ${solicitud.folio} generada — pendiente de firma de Dirección Financiera`, usuariosDeRol("Dirección Financiera"), `La orden de ${solicitud.folio} fue generada y queda pendiente de tu firma.`); avisarPorCorreoFinanciera(`Orden pendiente de tu firma: ${solicitud.folio}`, `La orden de <b>${solicitud.folio}</b> fue generada y queda pendiente de tu firma.`, "Revisar y firmar la orden"); }
    }
    else if (s === "aprobacion_financiera") {
      const pagosOk = planesTodosConfirmados(solicitud);
      if (solicitud.tipo === "servicio" && !pagosOk) { alert("Falta confirmar el plan de pagos (de cada ítem) antes de aprobar y continuar."); return; }
      const next = requiereGerencia(total) ? "aprobacion_gerencia" : "orden";
      patch({ status: next, firmas: { ...solicitud.firmas, financiera: firmar() }, historialEstados: empujarHistorial(next) });
      if (next === "aprobacion_gerencia") anunciar(`✓ ${solicitud.folio} aprobada por Dirección Financiera — enviada a Gerencia`, [...usuariosDeRol("Gerencia"), solicitante], `La solicitud ${solicitud.folio} está pendiente de tu aprobación.`);
      else anunciar(`✓ ${solicitud.folio} aprobada por Dirección Financiera — pasa a generación de la orden`, [...usuariosDeRol("Compras"), solicitante], `La solicitud ${solicitud.folio} fue aprobada por ${currentUser.nombre}: ya tiene orden por generar.`);
    }
    else if (s === "aprobacion_gerencia") { patch({ status: "orden", firmas: { ...solicitud.firmas, gerencia: firmar() }, historialEstados: empujarHistorial("orden") }); anunciar(`✓ ${solicitud.folio} aprobada por Gerencia — pasa a generación de la orden`, [...usuariosDeRol("Compras"), solicitante], `La solicitud ${solicitud.folio} fue aprobada por Gerencia: ya puedes generar la orden.`); }
    else if (s === "orden") {
      const sinConfirmarOrd = proveedoresSinConfirmar(solicitud, proveedores);
      if (sinConfirmarOrd.length) mostrarToast(textoProveedoresSinConfirmar(sinConfirmarOrd), "alerta", { duracion: 9000 }); // solo avisa: no bloquea
      if (!todasOrdenesFirmadas(solicitud, proveedores)) return;
      const ordenesConCorreo = [];
      const ordenesSinCorreo = [];
      (solicitud.ocEnviada.ordenesProveedor || []).forEach((orden) => {
        if (!orden.archivoFirmadoUrl) return;
        const prov = buscarProveedorDeOrden(orden, proveedores);
        if (correosDe(prov).length) ordenesConCorreo.push({ orden, prov });
        else ordenesSinCorreo.push(orden);
      });
      const detalleProveedores = ordenesConCorreo.length ? ` Se envió a: ${ordenesConCorreo.map((o) => `${o.prov.nombre} (${correosDe(o.prov).join(", ")})`).join(", ")}.` : "";
      const avisoSinCorreo = ordenesSinCorreo.length ? ` ⚠ Sin correo registrado, NO se envió a: ${ordenesSinCorreo.map((o) => o.proveedorNombre).join(", ")} — usa "Reenviar orden(es) firmada(s)" para escribirlo y enviarlo.` : "";
      patch({ status: "oc_enviada", historialEstados: empujarHistorial("oc_enviada"), notificaciones: notificar(`Correo enviado a ${solicitante?.nombre} (${solicitante?.email || "sin correo"}) con copia de la orden.${detalleProveedores}${avisoSinCorreo}`) });
      anunciar(`Orden de ${solicitud.folio} enviada al proveedor — la solicitud pasa a recepción`, [solicitante, ...usuariosDeRol("Compras")], `La orden de ${solicitud.folio} fue enviada al proveedor: queda pendiente la recepción.`);
      if (ordenesSinCorreo.length) mostrarToast(`Sin correo registrado, NO se envió a: ${ordenesSinCorreo.map((o) => o.proveedorNombre).join(", ")} — usa "Reenviar orden(es) firmada(s)"`, "alerta", { duracion: 9000 });
      if (solicitante?.email) {
        // arma los enlaces firmados de cada orden ya firmada, para que el solicitante también reciba su copia
        Promise.all(
          (solicitud.ocEnviada.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl).map(async (o) => ({ nombre: o.proveedorNombre, url: await obtenerUrlFirmada(o.archivoFirmadoUrl, 604800) }))
        ).then((enlaces) => {
          const listaEnlaces = enlaces.filter((e) => e.url).map((e) => `<li><a href="${e.url}">${e.nombre} — ver / descargar orden firmada</a></li>`).join("");
          enviarCorreo(
            solicitante.email,
            `Tu orden ${solicitud.folio} fue enviada al proveedor`,
            `<p>Hola ${solicitante.nombre},</p><p>La orden <b>${solicitud.folio}</b> ya fue enviada al proveedor y quedó lista para recepción. Adjuntamos tu copia:</p><ul>${listaEnlaces}</ul><p>Estos enlaces estarán disponibles por 7 días.</p>`
          );
        });
      }
      // envía la orden firmada por correo a cada proveedor que sí tenga correo registrado (hasta 2 correos por proveedor)
      ordenesConCorreo.forEach(({ orden, prov }) => {
        obtenerUrlFirmada(orden.archivoFirmadoUrl, 604800).then((url) => {
          if (!url) return;
          enviarCorreo(
            correosDe(prov),
            `Solicitud de compra / orden de servicio ${solicitud.folio}`,
            `<p>Hola ${prov.nombre},</p><p>Adjuntamos el enlace de la solicitud de compra / orden de servicio <b>${solicitud.folio}</b> a nombre de ${empresa?.nombre || ""}.</p><p><a href="${url}">Ver / descargar la orden firmada</a></p>${planesDePagoHtml(planesDePagoDeProveedor(solicitud, orden))}<p>Este enlace estará disponible por 7 días.</p>`
          );
        });
      });
    }
    else if (s === "oc_enviada") { patch({ status: "recepcion", historialEstados: empujarHistorial("recepcion") }); anunciar(`${solicitud.folio} pasó a recepción`, [solicitante], `${solicitud.folio} está en recepción: confirma cómo se recibió.`); }
    else if (s === "recepcion") {
      if (!solicitud.recepcion.recibidoSatisfaccion) return;
      if (!evaluacionCompleta(solicitud)) return;
      if (solicitud.tipo === "servicio") {
        const pagado = solicitud.items.reduce((acc, it) => acc + totalPagado(planOficialItem(solicitud, it)), 0);
        if (pagado < total - 0.5) return;
      }
      patch({ status: "completada", historialEstados: empujarHistorial("completada"), notificaciones: notificar(`Correo enviado a ${solicitante?.nombre} (${solicitante?.email || "sin correo"}): tu solicitud ${solicitud.folio} fue completada.`) });
      anunciar(`Solicitud ${solicitud.folio} completada`, [solicitante], `Tu solicitud ${solicitud.folio} fue completada.`);
      if (solicitante?.email) {
        enviarCorreo(
          solicitante.email,
          `Tu solicitud ${solicitud.folio} fue completada`,
          `<p>Hola ${solicitante.nombre},</p><p>Tu solicitud <b>${solicitud.folio}</b> quedó completada. Puedes ver el detalle completo y exportarla a PDF desde la aplicación.</p>`
        );
      }
    }
    setObservacion("");
  };
  // guarda un motivo nuevo en el catálogo y avisa si NO se pudo (antes fallaba sin avisar)
  const guardarMotivoNuevo = async () => {
    const nombre = motivoNuevo.trim();
    if (!nombre) return;
    const ya = (motivosRechazo || []).find((m) => m.nombre.toLowerCase() === nombre.toLowerCase());
    if (ya) { setMotivoSel(ya.nombre); setMotivoNuevo(""); return; }
    const res = await guardarMotivoRechazo({ id: "mot_" + Date.now(), nombre });
    if (esError(res)) { mostrarToast(`⚠ El motivo NO se guardó en la lista: ${res.message || "error desconocido"}`, "alerta", { duracion: 12000 }); return; }
    setMotivoSel(nombre); setMotivoNuevo("");
    mostrarToast("Motivo agregado a la lista");
  };
  const rechazar = () => {
    if (!motivoCompleto) { alert(["aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status) ? "Elige el motivo del rechazo — es lo que verá Compras para poder corregir la solicitud." : "Elige el motivo del rechazo — es lo que verá el solicitante para poder corregir la solicitud."); return; }
    if (motivoSel === "__nuevo__" && motivoNuevo.trim()) guardarMotivoNuevo();
    const campo = solicitud.status === "aprobacion_jefe" ? "jefe" : solicitud.status === "aprobacion_director" ? "director" : solicitud.status === "aprobacion_financiera" ? "financiera" : solicitud.status === "aprobacion_gerencia" ? "gerencia" : null;
    patch({ status: "rechazada", ultimoRechazo: { nombre: currentUser.nombre, rol: currentUser.rol, observacion: motivoCompleto, fecha: hoy(), pasoOrigen: solicitud.status }, firmas: campo ? { ...solicitud.firmas, [campo]: { aprobado: false, nombre: currentUser.nombre, cargo: currentUser.cargo || "", empresa: empresa?.nombre || "", fecha: hoy(), observacion: motivoCompleto, fotoUrl: currentUser.firmaFotoUrl || null } } : solicitud.firmas, historialEstados: empujarHistorial("rechazada"), notificaciones: notificar(`Correo enviado a ${solicitante?.nombre} (${solicitante?.email || "sin correo"}): tu solicitud ${solicitud.folio} fue rechazada.`) });
    const rechazaFinanzas = ["aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status);
    if (rechazaFinanzas) {
      // rechazo de Dirección Financiera / Gerencia: lo corrige Compras, no el solicitante
      const compras = usuariosDeRol("Compras");
      compras.filter((u) => u.email).forEach((u) => enviarCorreo(
        u.email,
        `La solicitud ${solicitud.folio} fue rechazada`,
        `<p>Hola ${u.nombre},</p><p>La solicitud <b>${solicitud.folio}</b> fue rechazada por ${currentUser.nombre} (${currentUser.rol}). Compras debe reabrirla y corregirla.</p>${motivoCompleto ? `<p><b>Motivo:</b> ${motivoCompleto}</p>` : ""}`
      ));
      anunciar(`Solicitud ${solicitud.folio} rechazada — Compras verá el motivo para corregirla`, compras, `La solicitud ${solicitud.folio} fue rechazada por ${currentUser.nombre}.${motivoCompleto ? ` Motivo: "${motivoCompleto}"` : ""} Reábrela para corregirla.`, "alerta");
    } else {
      if (solicitante?.email) {
        enviarCorreo(
          solicitante.email,
          `Tu solicitud ${solicitud.folio} fue rechazada`,
          `<p>Hola ${solicitante.nombre},</p><p>Tu solicitud <b>${solicitud.folio}</b> fue rechazada por ${currentUser.nombre} (${currentUser.rol}).</p>${motivoCompleto ? `<p><b>Motivo:</b> ${motivoCompleto}</p>` : ""}`
        );
      }
      anunciar(`Solicitud ${solicitud.folio} rechazada — el solicitante verá el motivo para corregirla`, [solicitante], `Tu solicitud ${solicitud.folio} fue rechazada por ${currentUser.nombre}.${motivoCompleto ? ` Motivo: "${motivoCompleto}"` : ""}`, "alerta");
    }
    setMotivoRechazo(""); setRechazando(false);
  };

  const mostrarObservacion = ["aprobacion_jefe", "aprobacion_director", "aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status);
  const autorizado = puedeActuar();
  // solo se avisa "tu rol no tiene permiso" a quien de verdad podría tener algo que ver con este paso
  // (ej. un jefe de área de otra área) — no a roles que estructuralmente nunca actúan en este paso
  const ROLES_RELEVANTES_POR_PASO = {
    aprobacion_director: ["Director de Área", "Jefe de Área y Director"],
    aprobacion_financiera: ["Dirección Financiera"],
    aprobacion_gerencia: ["Gerencia"],
  };
  const pasoLeConcierne = (ROLES_RELEVANTES_POR_PASO[solicitud.status] || []).includes(currentUser.rol) || (solicitud.status === "aprobacion_director" && directorDelArea(solicitud.areaId, usuarios)?.id === currentUser.id);

  // en los pasos de aprobación el bloque de prioridad / observación / aprobar-rechazar va ARRIBA; en los demás pasos se queda al final
  const accionArriba = ["aprobacion_director", "aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status);
  const bloqueAccion = (
    <>
      {solicitud.status === "aprobacion_director" && solicitud.esperandoReenvio && currentUser.id !== solicitud.solicitanteId && (
        <div className="text-xs text-amber-700 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 flex items-center gap-2"><ShieldCheck size={14} /> Esta solicitud se está corrigiendo. Podrá aprobarse cuando {usuarios.find((u) => u.id === solicitud.solicitanteId)?.nombre || "el solicitante"} pulse «Reenviar solicitud».</div>
      )}
      {!autorizado && pasoLeConcierne && !(solicitud.status === "aprobacion_director" && solicitud.esperandoReenvio) && solicitud.status !== "completada" && solicitud.status !== "rechazada" && (
        <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 flex items-center gap-2"><ShieldCheck size={14} />
          {solicitud.status === "aprobacion_director" && directorDelArea(solicitud.areaId, usuarios)
            ? (directorDelArea(solicitud.areaId, usuarios).id === currentUser.id
              ? <>Eres el director asignado del área {area?.nombre}, pero tu rol ({currentUser.rol}) no tiene el permiso «Aprobar como director de área». Pídele al Administrador que lo active en Catálogo → Permisos.</>
              : <>Esta solicitud la aprueba <b>{directorDelArea(solicitud.areaId, usuarios).nombre}</b>, director asignado del área {area?.nombre}.</>)
            : <>Tu rol ({currentUser.rol}) no tiene permiso para actuar sobre este paso del flujo.</>}
        </div>
      )}

      {solicitud.status !== "completada" && solicitud.status !== "rechazada" && autorizado && (
        <div id="zona-accion-principal" className={`space-y-2 rounded-xl p-2 -m-2 transition-shadow ${resaltarAccion ? "ring-4 ring-indigo-300 bg-indigo-50/60" : ""}`}>
          {solicitud.status === "comparativo" && <div className="text-xs text-amber-800 bg-amber-50 border border-amber-300 rounded-lg px-3 py-2">Último paso: revisa el cuadro comparativo y pulsa <b>«{accionLabel(solicitud, total)}»</b> para enviarla a quien debe aprobarla. Mientras no lo hagas, la solicitud sigue aquí y a nadie más le aparece para aprobar.</div>}
          {solicitud.status === "aprobacion_financiera" && planesTodosConfirmados(solicitud) && <div className="text-xs text-emerald-700 bg-emerald-50 border border-emerald-200 rounded-lg px-3 py-2 flex items-center gap-1.5"><CheckCircle2 size={14} /> Los planes de pago de todos los ítems están confirmados: ya puedes continuar.</div>}
          {solicitud.status === "aprobacion_director" && (
            <div>
              <label className="text-xs font-medium text-slate-500">Prioridad <span className="text-rose-500">(obligatoria para aprobar)</span></label>
              <div className="flex gap-2 mt-1">
                {["Alto", "Medio", "Bajo"].map((p) => (
                  <button key={p} type="button" onClick={() => setPrioridadSel(p)} className={`px-3 py-1.5 rounded-lg text-xs font-medium border ${prioridadSel === p ? (p === "Alto" ? "bg-rose-600 text-white border-rose-600" : p === "Medio" ? "bg-amber-500 text-white border-amber-500" : "bg-slate-500 text-white border-slate-500") : "bg-white text-slate-600 border-slate-200"}`}>{p}</button>
                ))}
              </div>
            </div>
          )}
          {mostrarObservacion && (<div><label className="text-xs font-medium text-slate-500">Observación de aprobación (opcional)</label><textarea value={observacion} onChange={(e) => setObservacion(e.target.value)} rows={2} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm resize-none" placeholder="Comentarios sobre esta aprobación..." /></div>)}
          {(() => {
            const motivos = [];
            if (revisaCotizaciones && !solicitud.items.every((i) => i.cotizaciones.length > 0)) motivos.push("Falta cargar al menos una cotización para cada ítem.");
            if (revisaCotizaciones) solicitud.items.forEach((i, idx) => { if (i.cotizaciones.length > 0 && cotizacionUnicaSinJustificar(i)) motivos.push(`Ítem ${idx + 1}: falta el comentario de por qué solo se cotizó con un proveedor.`); });
            if (revisaCotizaciones) solicitud.items.forEach((i, idx) => { (i.cotizaciones || []).forEach((c) => erroresPrecioCotizacion(i, c).forEach((e) => motivos.push(`Ítem ${idx + 1}: ${e.texto}`))); });
            if (solicitud.status === "comparativo" && seleccionSinJustificar) motivos.push("Falta la justificación de elegir un proveedor que no es el recomendado: escríbela en el cuadro comparativo (vista «Por ítems»).");
            if (solicitud.status === "aprobacion_financiera" && solicitud.tipo === "servicio" && !planesTodosConfirmados(solicitud)) motivos.push("Falta confirmar el plan de pagos de cada ítem.");
            if (solicitud.status === "orden" && !todasOrdenesFirmadas(solicitud, proveedores)) motivos.push("Falta que Dirección Financiera firme la orden de uno o más proveedores.");
            if (solicitud.status === "recepcion") {
              if (!solicitud.recepcion.recibidoSatisfaccion) motivos.push("Falta marcar cómo se recibió (a satisfacción o con observaciones) en el panel de Recepción.");
              if (!evaluacionCompleta(solicitud)) motivos.push("Falta completar la evaluación del proveedor (todos los criterios).");
            }
            return motivos.length > 0 && (
              <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2 space-y-0.5">
                <div className="font-medium">Falta esto para poder continuar:</div>
                {motivos.map((m, i) => <div key={i}>• {m}</div>)}
              </div>
            );
          })()}
          {rechazando && (
            <div className="bg-rose-50 border border-rose-200 rounded-lg p-3 space-y-2">
              <label className="text-xs font-medium text-rose-700">Motivo del rechazo (obligatorio)</label>
              <div className="text-[11px] text-rose-600">La solicitud se devuelve como <b>rechazada</b>. {["aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status) ? "Compras verá este motivo para poder corregirla y volver a enviarla." : "El solicitante verá este motivo para poder corregirla y volver a enviarla."}</div>
              <select value={motivoSel} onChange={(e) => setMotivoSel(e.target.value)} className="w-full border border-rose-200 rounded-lg px-3 py-2 text-sm bg-white">
                <option value="">Selecciona un motivo...</option>
                {(motivosRechazo || []).map((m) => <option key={m.id} value={m.nombre}>{m.nombre}</option>)}
                <option value="__nuevo__">➕ Agregar otro motivo...</option>
              </select>
              {motivoSel === "__nuevo__" && (
                <div className="flex gap-2">
                  <input value={motivoNuevo} onChange={(e) => setMotivoNuevo(e.target.value)} className="flex-1 border border-rose-200 rounded-lg px-3 py-2 text-sm bg-white" placeholder="Escribe el nuevo motivo (quedará en el catálogo)" />
                  <button type="button" onClick={guardarMotivoNuevo} disabled={!motivoNuevo.trim()} className="text-xs bg-white border border-rose-300 text-rose-700 px-3 rounded-lg font-medium disabled:opacity-40 shrink-0">Guardar en la lista</button>
                </div>
              )}
              <textarea value={motivoRechazo} onChange={(e) => setMotivoRechazo(e.target.value)} rows={2} className="w-full border border-rose-200 rounded-lg px-3 py-2 text-sm resize-none bg-white" placeholder="Detalle de lo que debe corregir (opcional)..." />
              <div className="flex gap-2 justify-end">
                <button onClick={() => { setRechazando(false); setMotivoRechazo(""); setMotivoSel(""); setMotivoNuevo(""); }} className="text-xs text-slate-500 px-3 py-1.5">Cancelar</button>
                <button onClick={rechazar} disabled={!motivoCompleto} className="text-xs bg-rose-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40">Confirmar rechazo</button>
              </div>
            </div>
          )}
          <div className="flex gap-2 justify-end">
            {currentUser.rol !== "Consulta de órdenes" && <button onClick={() => setRechazando((v) => !v)} className="px-4 py-2 rounded-lg text-sm text-rose-600 border border-rose-200 flex items-center gap-1"><XCircle size={15} /> Rechazar</button>}
            {revisaCotizaciones && aiuFaltante && <span className="text-[11px] text-amber-700 mr-2">Faltan los % de AIU (Admón., Utilidad, Imprevistos) de alguna cotización — digítalos en «Costos indirectos (AIU)». Si es 0, escribe 0.</span>}
            <button id="boton-accion-principal" onClick={avanzar} disabled={guardandoSol || (solicitud.status === "aprobacion_director" && !prioridadSel) || (solicitud.status === "cotizando" && !todasCotizadas) || (solicitud.status === "comparativo" && seleccionSinJustificar) || faltaCotizarAgregado || (solicitud.status === "aprobacion_financiera" && solicitud.tipo === "servicio" && !planesTodosConfirmados(solicitud)) || (solicitud.status === "orden" && !todasOrdenesFirmadas(solicitud, proveedores)) || (solicitud.status === "recepcion" && (!solicitud.recepcion.recibidoSatisfaccion || !evaluacionCompleta(solicitud)))} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium disabled:opacity-40 flex items-center gap-1">{accionLabel(solicitud, total)} <ChevronRight size={15} /></button>
          </div>
        </div>
      )}
    </>
  );

  return (
    <div className="space-y-5">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <button onClick={onVolver} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a solicitudes</button>
        {puedeVerHistorico(currentUser) && (
          <button onClick={unificarArchivosAuditoria} disabled={unificando} title="Une en un solo PDF todos los archivos adjuntos de esta solicitud (cotizaciones, órdenes, recepción, factura, actas)" className="flex items-center gap-1.5 text-xs border border-slate-200 rounded-md px-2.5 py-1.5 text-slate-600 hover:border-indigo-400 hover:text-indigo-600 disabled:opacity-60">
            <Archive size={13} /> {unificando ? "Unificando..." : "Unificar archivos para auditoría"}
          </button>
        )}
      </div>

      <div className="bg-white rounded-xl border border-slate-200 p-5">
        <div className="flex items-start justify-between flex-wrap gap-3">
          {empresa?.logoUrl && <img src={empresa.logoUrl} alt={empresa.nombre} className="h-10 max-w-[100px] object-contain order-first" />}
          <div>
            <div className="flex items-center gap-2 flex-wrap"><h2 className="text-lg font-semibold text-slate-800">{solicitud.folio}</h2><Badge tone={solicitud.tipo === "compra" ? "blue" : "amber"}>{solicitud.tipo === "compra" ? <ShoppingCart size={12} /> : <Wrench size={12} />} {solicitud.tipo === "compra" ? "Solicitud de compra" : "Orden de servicio/trabajo"}</Badge>{solicitud.prioridad && <Badge tone={solicitud.prioridad === "Alto" ? "red" : solicitud.prioridad === "Medio" ? "amber" : "slate"}>Prioridad {solicitud.prioridad}</Badge>}{["recepcion", "completada"].includes(solicitud.status) && solicitud.recepcion?.recibidoSatisfaccion && <Badge tone={solicitud.recepcion.tipoRecepcion === "observaciones" ? "amber" : "green"}>{solicitud.recepcion.tipoRecepcion === "observaciones" ? "Recibida con observaciones" : "Recibida"}</Badge>}{solicitud.status === "rechazada" && <Badge tone="red">Rechazada</Badge>}<button onClick={() => window.print()} className="text-xs bg-slate-800 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1 no-print"><FileText size={13} /> Exportar solicitud completa a PDF</button>{onDuplicar && puedeDuplicarSolicitud(solicitud, currentUser) && <button onClick={() => onDuplicar(solicitud)} className="text-xs bg-white text-indigo-600 border border-indigo-200 px-3 py-1.5 rounded-md font-medium flex items-center gap-1 no-print"><Copy size={13} /> Duplicar</button>}{puedeBorrarSolicitud(solicitud, currentUser) && <button onClick={() => onEliminar(solicitud.id, solicitud.folio)} className="text-xs bg-rose-50 text-rose-600 border border-rose-200 px-3 py-1.5 rounded-md font-medium flex items-center gap-1 no-print"><Trash2 size={13} /> {solicitud.tipo === "compra" ? "Borrar solicitud" : "Borrar orden"}</button>}</div>
            <div className="text-sm text-slate-500 mt-1 flex items-center gap-3 flex-wrap"><span className="flex items-center gap-1"><Building2 size={13} /> {empresa?.nombre}</span><span>Área: {area?.nombre}{departamento && ` · Depto: ${departamento.nombre}`}</span><span>Solicitante: {solicitante?.nombre}</span><span className="flex items-center gap-1"><Calendar size={13} /> Est.: {solicitud.fechaEstimada || "—"}</span><span className="flex items-center gap-1"><Clock size={13} /> {diasTranscurridos(solicitud)} día{diasTranscurridos(solicitud) === 1 ? "" : "s"} {["completada", "rechazada"].includes(solicitud.status) ? "en total" : "en curso"}</span></div>
          </div>
          <div className="text-right">
            <div className="text-xs text-slate-400">{solicitud.tipo === "servicio" ? (() => { const dd = desgloseSolicitud(solicitud); return dd.ivaUtilidad > 0 ? ((dd.administracion + dd.utilidad + dd.imprevistos) > 0 ? "Total solicitud (con AIU e IVA)" : "Total solicitud (con IVA 19%)") : "Total solicitud (sin IVA)"; })() : desgloseSolicitud(solicitud).iva > 0 ? "Total solicitud (con IVA)" : "Total solicitud (sin IVA)"}</div>
            <div className="text-xl font-semibold text-slate-800">{fmt(total)}</div>
            {requiereDireccion(total) && <Badge tone="amber">Requiere Dirección Financiera</Badge>}
            {requiereGerencia(total) && <div className="mt-1"><Badge tone="red">Requiere Gerencia</Badge></div>}
          </div>
        </div>
        {(solicitud.copiaDe || (solicitud.duplicadaPor || []).length > 0) && (
          <div className="mt-3 text-xs text-indigo-700 bg-indigo-50 border border-indigo-100 rounded-lg px-3 py-2 space-y-0.5">
            {solicitud.copiaDe && <div>Creada como copia de <b>{solicitud.copiaDe.folio}</b></div>}
            {(solicitud.duplicadaPor || []).map((d, i) => <div key={i}>Duplicada por <b>{d.por}</b> — {new Date(d.fecha).toLocaleString("es-CO", { dateStyle: "short", timeStyle: "short", timeZone: "America/Bogota" })}</div>)}
          </div>
        )}
        <div className="mt-4 pt-4 border-t border-slate-100 grid grid-cols-1 md:grid-cols-2 gap-4">
          <div><div className="text-xs font-medium text-slate-400 flex items-center gap-1 mb-1"><Target size={12} /> Objetivo</div><CampoTextoEditable valor={solicitud.objetivo} editable={puedeAgregarItems || puedeCorregirItems} ayuda={puedeAgregarItems ? undefined : "Compras puede corregir el objetivo: el cambio queda en el historial"} onGuardar={cambiarObjetivo} /></div>
          <div><div className="text-xs font-medium text-slate-400 flex items-center gap-1 mb-1"><ClipboardList size={12} /> Justificación</div><CampoTextoEditable valor={solicitud.justificacion} editable={puedeAgregarItems} onGuardar={(t) => { patch({ justificacion: t }); mostrarToast("Justificación actualizada"); }} /></div>
        </div>
        <div className="mt-4 pt-4 border-t border-slate-100"><Stepper status={solicitud.status} /></div>
      </div>

      <div className="flex justify-end"><ControlExpandirTodo n={3} onTodos={fases.todos} etiquetas={{ abrir: "Expandir todas las fases", cerrar: "Contraer todas las fases" }} /></div>

      {areaPresup?.presupuesto > 0 && solicitud.status !== "rechazada" && (() => {
        const restante = areaPresup.presupuesto - comprometidoAreaDet - total;
        return (
          <SeccionColapsable icono={DollarSign} titulo={`Presupuesto de ${areaPresup.nombre}`} claseCaja={`rounded-xl border ${restante < 0 ? "bg-rose-50 border-rose-200" : "bg-white border-slate-200"}`} resumen={<span className={restante < 0 ? "text-rose-600 font-medium" : ""}>Disponible {fmt(restante)}</span>} abierto={fases.abierto("presupuesto")} onToggle={() => fases.alternar("presupuesto")}>
            <div className="grid grid-cols-2 md:grid-cols-4 gap-3 text-xs">
              <div><div className="text-slate-400">Presupuesto</div><div className="font-medium text-slate-700">{fmt(areaPresup.presupuesto)}</div></div>
              <div><div className="text-slate-400">Comprometido (otras solicitudes)</div><div className="font-medium text-slate-700">{fmt(comprometidoAreaDet)}</div></div>
              <div><div className="text-slate-400">Esta solicitud</div><div className="font-medium text-slate-700">{fmt(total)}</div></div>
              <div><div className="text-slate-400">Disponible después</div><div className={`font-semibold ${restante < 0 ? "text-rose-600" : "text-emerald-600"}`}>{fmt(restante)}</div></div>
            </div>
            {restante < 0 && <div className="text-[11px] text-rose-600 mt-2">⚠ Esta solicitud supera el presupuesto disponible del área por {fmt(-restante)}.</div>}
            {solicitud.presupuestoAlEnviar && <div className="text-[11px] text-slate-400 mt-2">Al momento de enviarse, el área tenía {fmt(solicitud.presupuestoAlEnviar.disponible)} disponibles.</div>}
          </SeccionColapsable>
        );
      })()}

      {(() => {
        // busca la firma que quedó marcada como rechazada (jefe/director/financiera/gerencia) para
        // mostrar el motivo — funciona tanto mientras el estado sigue en "Rechazada" como después
        // de reabrirla, mientras se está corrigiendo (para que no se pierda el motivo original)
        const campoRechazo = ["gerencia", "financiera", "director", "jefe"].find((c) => solicitud.firmas?.[c]?.aprobado === false);
        const firmaRechazo = campoRechazo ? solicitud.firmas[campoRechazo] : (solicitud.ultimoRechazo || null);
        const enCorreccion = solicitud.status !== "rechazada" && solicitud.historialEstados?.some((h) => h.status === "rechazada");
        const deFinanzas = rechazoDeFinanzas(solicitud);
        const puedeReabrirEste = deFinanzas ? (puedeGestionarCotizaciones(currentUser) || currentUser.rol === "Administrador") : (puedeReabrir(currentUser) || currentUser.id === solicitud.solicitanteId);
        if (solicitud.status === "rechazada" && !puedeReabrirEste) {
          // los rechazos de Dirección Financiera/Gerencia no se muestran al solicitante; los demás usuarios con acceso (directores, Administrador…) sí ven el motivo
          if (deFinanzas && currentUser.id === solicitud.solicitanteId) return null;
          return (
            <div className="bg-rose-50 border border-rose-200 rounded-xl p-4 text-sm text-rose-700">
              Esta solicitud fue rechazada por {firmaRechazo?.nombre || "—"}{firmaRechazo?.rol ? ` (${firmaRechazo.rol})` : ""}.
              {firmaRechazo?.observacion && <div className="mt-1 italic">"{firmaRechazo.observacion}"</div>}
            </div>
          );
        }
        if (solicitud.status === "rechazada" && puedeReabrirEste) {
          return (
            <div className="bg-rose-50 border border-rose-200 rounded-xl p-4 flex items-center justify-between gap-3 flex-wrap">
              <div className="text-sm text-rose-700">
                Esta solicitud fue rechazada por {firmaRechazo?.nombre || "—"}.
                {firmaRechazo?.observacion && <div className="mt-1 italic">"{firmaRechazo.observacion}"</div>}
                {" "}{deFinanzas ? "Compras puede reabrirla para corregirla: volverá a «Revisión y cotizaciones» para ajustar las cotizaciones. Si falta algún ítem, Compras la rechaza y el solicitante lo agrega." : "Si el motivo fue un error que ya se corrigió (ej. en los precios estimados o en el plan de pagos), puedes reabrirla — volverá al paso donde fue rechazada."}
              </div>
              <button onClick={reabrirSolicitud} className="text-xs bg-rose-600 text-white px-3 py-1.5 rounded-md font-medium shrink-0">Reabrir solicitud</button>
            </div>
          );
        }
        if (enCorreccion && deFinanzas && currentUser.id === solicitud.solicitanteId && !puedeGestionarCotizaciones(currentUser)) return null;
        if (enCorreccion && (firmaRechazo || solicitud.ultimoRechazo)) {
          const motivo = firmaRechazo || solicitud.ultimoRechazo;
          return (
            <div className="bg-amber-50 border border-amber-200 rounded-xl p-4">
              <div className="text-sm text-amber-700">Esta solicitud fue devuelta por {motivo.nombre} para corregirla:</div>
              <div className="text-sm text-amber-800 italic mt-1">"{motivo.observacion}"</div>
            </div>
          );
        }
        return null;
      })()}

      {enCambioDeOrden && (
        <div className="bg-indigo-50 border border-indigo-200 rounded-xl p-4 text-sm text-indigo-800">
          <b>La orden cambió y la solicitud se está cotizando de nuevo.</b>
          {puedeAjustarCantidades
            ? <> Ajusta las <b>cantidades</b> aquí abajo, en «Ítems solicitados» (columna Cantidad), y los <b>precios</b> en «Cargar hasta 3 cotizaciones por ítem». Cada cambio queda registrado en el historial de cambios.</>
            : <> Compras ajustará las cantidades y los precios; cada cambio quedará en el historial de cambios.</>}
        </div>
      )}
      {puedeGestionarCotizaciones(currentUser) && ["comparativo", "aprobacion_financiera", "aprobacion_gerencia", "orden", "oc_enviada"].includes(solicitud.status) && (() => {
        const sinConf = proveedoresSinConfirmar(solicitud, proveedores);
        return sinConf.length > 0 && (
          <div className="bg-amber-50 border border-amber-300 rounded-xl p-3 text-xs text-amber-800">
            <b>Proveedor por confirmar:</b> {sinConf.join(", ")}. Lo creó un solicitante y sus datos (NIT, correo…) aún no están confirmados por Compras. Confírmalos en «Proveedores nuevos por completar» (Pendientes) o en Catálogo → Proveedores; al confirmarlos se actualizan en esta y en todas las solicitudes.
          </div>
        );
      })()}
      <HistorialCambiosOrden solicitud={solicitud} />

      {accionArriba && bloqueAccion}

      <SeccionColapsable titulo="Ítems solicitados" resumen={<span>{solicitud.items.length} ítem(s) · {fmt(total)}</span>} abierto={fases.abierto("items")} onToggle={() => fases.alternar("items")}>
        {(currentUser.id === solicitud.solicitanteId || puedeReabrir(currentUser)) && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) && solicitud.items.every((it) => !(it.cotizaciones?.length > 0)) && (
          <div className="text-xs text-indigo-600 bg-indigo-50 border border-indigo-200 rounded-md px-3 py-2 mb-3">Puedes corregir el precio estimado de cada ítem mientras la solicitud esté en este paso.</div>
        )}
        <BannerMotivoComun texto={notaComunProveedorUnico(solicitud.items)} />
        <div className="overflow-x-auto">
        <table className="w-full text-sm mb-2 min-w-[980px]">
          <thead className="text-slate-400 text-xs">
            <tr>
              <th className="text-left py-1.5 pr-2 w-8">#</th>
              <th className="text-left py-1.5 pr-3">Ítem</th>
              <th className="text-right py-1.5 px-2 whitespace-nowrap w-20">Cantidad</th>
              <th className="text-right py-1.5 px-2 whitespace-nowrap w-20">Unidad</th>
              <th className="text-right py-1.5 px-2 whitespace-nowrap w-28">Valor unitario</th>
              <th className="text-right py-1.5 px-2 whitespace-nowrap w-28">Total ítem<div className="font-normal text-[10px]">antes de IVA</div></th>
              <th className="text-right py-1.5 px-2 whitespace-nowrap w-28">IVA</th>
              <th className="text-left py-1.5 px-2 whitespace-nowrap w-40">Cotizaciones</th>
              <th className="w-10"></th>
            </tr>
          </thead>
          <tbody>{solicitud.items.map((it, idx) => {
          const cat = it.itemCatalogoId ? itemsCatalogo.find((c) => c.id === it.itemCatalogoId) : null;
          // si Compras ajustó la unidad en esta solicitud, no se ofrece volver a la del catálogo
          const unidadAjustada = (solicitud.ocEnviada?.cambiosLog || []).some((l) => l.tipo === "unidad" && l.itemId === it.id);
          const unidadCat = cat && !unidadAjustada ? cat.unidadDefault : it.unidad;
          const desactualizado = cat && (cat.nombre !== it.nombre || unidadCat !== it.unidad) && !["completada", "rechazada"].includes(solicitud.status);
          const d = desgloseItem(it, solicitud.tipo === "servicio");
          const unitario = parseFloat(it.cantidad) > 0 ? d.subtotal / parseFloat(it.cantidad) : 0;
          const cotActiva = it.cotizaciones?.length ? it.cotizaciones[idxCotizacionActiva(it, solicitud.tipo === "servicio")] : null;
          const ivaIt = ivaDeItem(it, solicitud.tipo === "servicio");
          const cotConArchivo = (it.cotizaciones || []).filter((c) => c.archivoNombre);
          const puedeEditarFotos = currentUser.id === solicitud.solicitanteId && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status);
          const puedeAjustarEstimado = (currentUser.id === solicitud.solicitanteId || puedeReabrir(currentUser)) && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) && (it.cotizaciones?.length > 0);
          const puedeEditarPrecio = (currentUser.id === solicitud.solicitanteId || puedeReabrir(currentUser)) && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) && !(it.cotizaciones?.length > 0);
          return (
            <tr key={it.id} className={`border-t border-slate-100 align-top ${tinteItem(idx).fondo}`}>
              <td className="py-2 pr-2 px-2 text-slate-500 whitespace-nowrap"><span className={`inline-block w-2 h-2 rounded-full mr-1.5 ${tinteItem(idx).punto}`} />{idx + 1}</td>
              <td className="py-2 pr-3">
                {puedeCorregirItems ? (
                  <>
                    <input key={it.nombre} defaultValue={it.nombre} onBlur={(e) => corregirNombreItem(it, e.target.value)} className="w-full border border-slate-200 rounded-md px-2 py-1 text-sm bg-white" />
                    <div className="text-[10px] text-slate-400 mt-0.5">Compras: corrige el nombre si hace falta — se guarda en el catálogo.</div>
                  </>
                ) : it.nombre}
                {puedeEditarFotos ? (
                  <div className="mt-1.5">
                    <div className="text-[10px] text-slate-400">Detalles adicionales (calidad requerida, marcas recomendadas, experiencias previas)</div>
                    <textarea key={it.detalles || ""} defaultValue={it.detalles || ""} rows={2} onBlur={(e) => { if ((e.target.value || "") !== (it.detalles || "")) patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, detalles: e.target.value } : x)) }); }} className="w-full border border-slate-200 rounded-md px-2 py-1 text-xs resize-none bg-white" />
                  </div>
                ) : puedeCorregirItems ? (
                  <div className="mt-1.5">
                    <div className="text-[10px] text-slate-400">Compras: características (calidad, marca, referencia, medidas). El cambio queda registrado.</div>
                    <textarea key={it.detalles || ""} defaultValue={it.detalles || ""} rows={2} onBlur={(e) => cambiarDetallesItem(it, idx, e.target.value)} aria-label={`Características del ítem ${idx + 1}`} className="w-full border border-slate-200 rounded-md px-2 py-1 text-xs resize-y bg-white" />
                  </div>
                ) : it.detalles ? (
                  <div className="mt-1.5 text-[11px] text-slate-600 bg-white/70 border border-slate-200 rounded-md px-2 py-1 whitespace-pre-wrap"><span className="font-medium text-slate-500">Detalles adicionales: </span>{it.detalles}</div>
                ) : null}
                {notaDeItemSinComun(it, notaComunProveedorUnico(solicitud.items)) && (
                  <div className="mt-1.5 text-[11px] text-amber-800 bg-amber-50 border border-amber-200 rounded-md px-2 py-1 whitespace-pre-wrap"><span className="font-medium">Un solo proveedor — motivo: </span>{it.cotizaciones[0].justificacionUnico}</div>
                )}
                {(it.fotos?.length > 0 || puedeEditarFotos) && <div className="mt-1.5"><FotosItem editable={puedeEditarFotos} fotos={it.fotos || []} onChange={(f) => patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, fotos: f } : x)) })} /></div>}
              </td>
              <td className="py-2 px-2 text-right whitespace-nowrap">
                {puedeAjustarCantidades
                  ? <input key={it.cantidad} type="number" min="0" step="any" defaultValue={it.cantidad} onBlur={(e) => { if (e.currentTarget.dataset.hecho === e.target.value) return; if (cambiarCantidadItem(it, idx, e.target.value) === false) { e.target.value = it.cantidad; return; } e.currentTarget.dataset.hecho = e.target.value; }} onKeyDown={(e) => { if (e.key === "Enter") e.currentTarget.blur(); }} aria-label={`Cantidad del ítem ${idx + 1}`} className="w-20 border border-indigo-300 rounded-md px-2 py-1 text-xs text-right bg-white" />
                  : it.cantidad}
              </td>
              <td className="py-2 px-2 text-right whitespace-nowrap">
                {puedeCorregirItems
                  ? <SelectUnidad value={it.unidad} onChange={(v) => cambiarUnidadItem(it, idx, v)} className="w-24 border border-slate-200 rounded-md px-1 py-1 text-xs bg-white" />
                  : it.unidad}
              </td>
              <td className="py-2 px-2 text-right whitespace-nowrap">
                {puedeEditarPrecio ? (
                  <InputMiles value={it.precioEstimado} onChange={(v) => patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, precioEstimado: v } : x)) })} className="w-24 border border-slate-200 rounded-md px-2 py-1 text-xs text-right" />
                ) : puedeCorregirItems && (!cotActiva || precioEditableEnTabla(cotActiva, it.unidad)) ? (
                  <ValorUnitarioEditable valor={cotActiva ? cotActiva.precioUnitario : it.precioEstimado} etiqueta={`Valor unitario del ítem ${idx + 1}`} onCambiar={(v) => cambiarValorUnitario(it, idx, v)}
                    nota={cotActiva ? `Cotización de ${proveedores.find((p) => p.id === cotActiva.proveedorId)?.nombre || cotActiva.proveedorNombre || "proveedor"}` : `Precio estimado${it.moneda && it.moneda !== "COP" ? ` en ${it.moneda}` : ""} (sin cotización)`} />
                ) : (
                  <>
                    {unitario > 0 ? fmt(unitario) : "—"}
                    {puedeCorregirItems && <div className="text-[10px] text-slate-400 mt-0.5 whitespace-normal max-w-[130px] ml-auto">Tiene descuento, otra moneda, equivalencia o costo $0: cámbialo en la cotización.</div>}
                    {puedeAjustarEstimado && (
                      <div className="mt-1">
                        <div className="text-[10px] text-slate-400">Precio estimado</div>
                        <InputMiles value={it.precioEstimado} onChange={(v) => patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, precioEstimado: v } : x)) })} className="w-24 border border-slate-200 rounded-md px-2 py-1 text-xs text-right" />
                      </div>
                    )}
                  </>
                )}
              </td>
              <td className="py-2 px-2 text-right font-medium whitespace-nowrap">{d.subtotal > 0 ? fmt(d.subtotal) : "—"}</td>
              <td className="py-2 px-2 text-right whitespace-nowrap text-xs">
                {puedeCorregirItems && !ivaIt.bloqueado ? (
                  <select value={ivaIt.valor} onChange={(e) => cambiarIvaItem(it, idx, e.target.value)} aria-label={`IVA del ítem ${idx + 1}`} className="w-24 border border-indigo-300 rounded-md px-1 py-1 text-xs bg-white">
                    <option value="0">Sin IVA</option>
                    {solicitud.tipo === "servicio" ? <option value="19">Con IVA</option> : [...new Set([5, 19, parseFloat(ivaIt.valor)])].filter((v) => v > 0).map((v) => <option key={v} value={String(v)}>IVA {v}%</option>)}
                  </select>
                ) : ivaIt.valor === "0" ? "Sin IVA" : `IVA ${ivaIt.valor}%`}
                {ivaIt.monto > 0 && <div className="text-[10px] text-slate-500 mt-0.5">{fmt(ivaIt.monto)}</div>}
                {puedeCorregirItems && ivaIt.bloqueado && <div className="text-[10px] text-slate-400 mt-0.5 whitespace-normal">Se marcó al crear la orden</div>}
                {puedeCorregirItems && solicitud.tipo === "servicio" && ivaIt.valor !== "0" && <div className="text-[10px] text-slate-400 whitespace-normal">19% sobre {ivaIt.sobre}</div>}
              </td>
              <td className="py-2 px-2">
                {cotConArchivo.length ? (
                  <div className="flex flex-col gap-1">
                    {cotConArchivo.map((c, ci) => (
                      <EnlacePrivado key={ci} path={c.archivoNombre} className="text-indigo-600 hover:text-indigo-800 flex items-center gap-1 text-xs whitespace-nowrap">
                        <FileText size={12} /> {proveedores.find((p) => p.id === c.proveedorId)?.nombre || c.proveedorNombre || "Proveedor"}
                      </EnlacePrivado>
                    ))}
                  </div>
                ) : <span className="text-slate-300 text-xs">Sin archivo</span>}
              </td>
              <td className="py-2 pl-2 text-right">
                {puedeAgregarItems && solicitud.items.length > 1 && <button type="button" onClick={() => quitarItemSol(it)} title="Quitar este ítem" className="text-slate-300 hover:text-rose-500 p-1"><Trash2 size={14} /></button>}
                {puedeCorregirItems && solicitud.items.length > 1 && <button type="button" onClick={() => quitarItemCompras(it, idx)} title="Quitar este ítem" aria-label={`Quitar el ítem ${idx + 1}`} className="text-xs text-rose-600 border border-rose-200 rounded-md px-2 py-1 bg-white hover:bg-rose-50 inline-flex items-center gap-1 whitespace-nowrap"><Trash2 size={13} /> Quitar</button>}
                {desactualizado && (
                  <button
                    onClick={() => patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, nombre: cat.nombre, unidad: unidadCat } : x)) })}
                    title={`El catálogo tiene: "${cat.nombre}" (${cat.unidadDefault})`}
                    className="text-[11px] text-amber-600 underline whitespace-nowrap"
                  >
                    ⚠ Actualizar
                  </button>
                )}
              </td>
            </tr>
          );
          })}</tbody>
        </table>
        </div>
        {puedeAgregarItems && <div className="mt-2"><AgregarItemForm tipo={solicitud.tipo} itemsCatalogo={itemsCatalogo} onAgregar={agregarItemSol} /></div>}
        {puedeCorregirItems && (
          <div className="mt-2">
            <AgregarItemForm tipo={solicitud.tipo} itemsCatalogo={itemsCatalogo} onAgregar={agregarItemCompras} />
            <div className="text-[10px] text-slate-400 mt-0.5">Compras: el ítem y tu nombre quedan en el historial y se le avisa al director del área. Después cárgale su cotización.</div>
          </div>
        )}
      </SeccionColapsable>

      {(currentUser.id === solicitud.solicitanteId || puedeReabrir(currentUser) || puedeGestionarCotizaciones(currentUser)) && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) && (
        <SeccionColapsable titulo="Adjuntar cotizaciones (opcional)" descripcion={<>Si ya tienes una cotización de algún proveedor para un ítem, puedes adjuntarla aquí — le ahorra trabajo a Compras más adelante.</>} acciones={<button onClick={() => setMostrarCotGeneralCompras(true)} className="text-xs text-slate-600 font-medium flex items-center gap-1 border border-slate-200 rounded-md px-2 py-1"><FileText size={13} /> Cotización general</button>} abierto={fases.abierto("adjuntar")} onToggle={() => fases.alternar("adjuntar")}>
          {mostrarCotGeneralCompras && (
            <CotizacionGeneralForm servicio={solicitud.tipo === "servicio"} items={solicitud.items} proveedores={proveedores} guardarProveedor={guardarProveedor} onAplicar={aplicarCotizacionGeneralCompras} onCerrar={() => setMostrarCotGeneralCompras(false)} />
          )}
          <BannerMotivoComun texto={notaComunProveedorUnico(solicitud.items)} />
          <ControlExpandirTodo n={solicitud.items.length} onTodos={abAdj.todos} />
          {solicitud.items.map((it, idx) => (
            <ItemColapsable key={it.id} abierto={abAdj.abierto(it.id)} onToggle={() => abAdj.alternar(it.id)} numero={idx + 1} titulo={it.nombre} tinte={tinteItem(idx)} nota={notaDeItemSinComun(it, notaComunProveedorUnico(solicitud.items))} resumen={<span>{(it.cotizaciones || []).length} cotización(es)</span>}>
              <CotizacionForm item={it} proveedores={proveedores} guardarProveedor={guardarProveedor} onGuardar={(_, cots) => patch({ items: solicitud.items.map((x) => (x.id === it.id ? { ...x, cotizaciones: cots } : x)) })} compacto sinIva={solicitud.tipo === "servicio"} registro={registroCots} />
            </ItemColapsable>
          ))}
          <BotonGuardarCotizaciones ocupado={guardandoCots} onClick={() => guardarTodasLasCotizaciones((mapa) => patch({ items: solicitud.items.map((x) => (x.id in mapa ? { ...x, cotizaciones: mapa[x.id] } : x)) }))} />
        </SeccionColapsable>
      )}

      {(currentUser.id === solicitud.solicitanteId || puedeReabrir(currentUser)) && directorDelArea(solicitud.areaId, usuarios)?.id !== currentUser.id && ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) && (solicitud.status === "aprobacion_director" || solicitud.esperandoReenvio || solicitud.historialEstados.some((h) => h.status === "rechazada")) && (
        <div className="bg-indigo-50 border border-indigo-200 rounded-xl p-4 flex items-center justify-between gap-3 flex-wrap">
          <div className="text-sm text-indigo-700">{solicitud.historialEstados.some((h) => h.status === "rechazada") ? "Cuando termines de corregir, avísale a quien debe aprobarla — le llega un correo directo." : "Si hiciste cambios o correcciones, avísale al director del área — le llega un correo directo."}</div>
          <button onClick={reenviarParaAprobacion} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium shrink-0 flex items-center gap-1"><Send size={13} /> {solicitud.historialEstados.some((h) => h.status === "rechazada") ? "Reenviar solicitud" : "Avisar al director"}</button>
        </div>
      )}

      {solicitud.status === "cotizando" && puedeVerHistorico(currentUser) && (
        <RevisionCompras abierto={fases.abierto("revision")} onToggle={() => fases.alternar("revision")} solicitud={solicitud} historico={historico} setHistorico={setHistorico} currentUser={currentUser} onCambiarCantidad={cambiarCantidadItem} onDecision={decidirRevisionCompras} />
      )}
      {solicitud.status === "cotizando" && !puedeVerHistorico(currentUser) && solicitud.tipo === "compra" && solicitud.revisionCompras.estado === "pendiente" && (
        <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">Pendiente de revisión por el área de Compras antes de continuar con las cotizaciones.</div>
      )}

      {!comparativoBloqueado && ["cotizando", "comparativo", "aprobacion_financiera", "aprobacion_gerencia"].includes(solicitud.status) && (solicitud.tipo !== "compra" || solicitud.revisionCompras.estado === "aprobada") && puedeGestionarCotizaciones(currentUser) && (
        <SeccionColapsable titulo="Cargar hasta 3 cotizaciones por ítem (Compras)" descripcion={<>Si por error solo guardaste 1 o 2, puedes seguir agregando hasta 3 aquí mismo, incluso después de generar el cuadro comparativo — hasta que se cree la orden.</>} acciones={<button onClick={() => setMostrarCotGeneralCompras(true)} className="text-xs text-slate-600 font-medium flex items-center gap-1 border border-slate-200 rounded-md px-2 py-1"><FileText size={13} /> Cotización general</button>} abierto={fases.abierto("cotizaciones")} onToggle={() => fases.alternar("cotizaciones")}>
          {mostrarCotGeneralCompras && (
            <CotizacionGeneralForm preguntarIva servicio={solicitud.tipo === "servicio"} items={solicitud.items} proveedores={proveedores} guardarProveedor={guardarProveedor} onAplicar={aplicarCotizacionGeneralCompras} onCerrar={() => setMostrarCotGeneralCompras(false)} />
          )}
          <BannerMotivoComun texto={notaComunProveedorUnico(solicitud.items)} />
          <ControlExpandirTodo n={solicitud.items.length} onTodos={abCot.todos} />
          {solicitud.items.map((it, idxIt) => (
            <ItemColapsable key={it.id} abierto={abCot.abierto(it.id)} onToggle={() => abCot.alternar(it.id)} numero={idxIt + 1} titulo={it.nombre} tinte={tinteItem(idxIt)}
              nota={notaDeItemSinComun(it, notaComunProveedorUnico(solicitud.items))}
              resumen={<span>{(it.cotizaciones || []).length} cotización(es)</span>}
              insignia={itemConPrecioInvalido(it) ? <Badge tone="red">Revisar precio</Badge> : cotizacionUnicaSinJustificar(it) ? <Badge tone="amber">Falta comentario</Badge> : null}>
              <CotizacionForm item={it} proveedores={proveedores} guardarProveedor={guardarProveedor} onGuardar={guardarCotizaciones} sinIva={solicitud.tipo === "servicio"} registro={registroCots} />
            </ItemColapsable>
          ))}
          <BotonGuardarCotizaciones ocupado={guardandoCots} onClick={() => guardarTodasLasCotizaciones(guardarCotizacionesLote)} />
        </SeccionColapsable>
      )}

      {["aprobacion_jefe", "aprobacion_director", "comparativo", "aprobacion_financiera", "aprobacion_gerencia", "orden", "oc_enviada", "recepcion", "completada"].includes(solicitud.status) && solicitud.items.some((i) => i.cotizaciones.length > 0) && (
        <SeccionColapsable icono={TrendingUp} titulo="Cuadro comparativo (sugerencia automática)" descripcion={["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status) ? <>Cotizaciones que el solicitante adjuntó al crear la solicitud — Compras podrá completar y ajustar esto más adelante.</> : undefined} abierto={fases.abierto("comparativo")} onToggle={() => fases.alternar("comparativo")}>
          {(() => {
            const puedeGeneral = solicitud.items.length > 1 && hayProveedorQueCubreTodos(solicitud.items);
            const modo = puedeGeneral ? (modoComp || (solicitud.tipo === "servicio" ? "general" : "items")) : "items";
            return (
              <>
                {puedeGeneral && (
                  <div className="flex items-center gap-1.5 flex-wrap mb-2">
                    <span className="text-[11px] text-slate-500 mr-1">Ver el cuadro comparativo:</span>
                    <button type="button" onClick={() => setModoComp("general")} className={`px-2 py-1 rounded text-[11px] font-medium border ${modo === "general" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>General (todos los ítems)</button>
                    <button type="button" onClick={() => setModoComp("items")} className={`px-2 py-1 rounded text-[11px] font-medium border ${modo === "items" ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>Por ítems</button>
                  </div>
                )}
                {modo === "general" && <ComparativoGeneral items={solicitud.items} proveedores={proveedores} sinIva={solicitud.tipo === "servicio"} ocultarAiu={solicitud.tipo === "servicio" && !aiuVisible(solicitud)} soloLectura={comparativoBloqueado || !puedeGestionarCotizaciones(currentUser) || ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status)} onSeleccionarGeneral={seleccionarCotizaciones} />}
                {modo !== "general" && <BannerMotivoComun texto={notaComunProveedorUnico(solicitud.items)} />}
                {modo !== "general" && <ControlExpandirTodo n={solicitud.items.filter((i) => i.cotizaciones.length > 0).length} onTodos={abComp.todos} />}
                {modo !== "general" && solicitud.items.filter((i) => i.cotizaciones.length > 0).map((it) => <ComparativoTabla key={it.id} motivoComun={notaComunProveedorUnico(solicitud.items)} abierto={abComp.abierto(it.id)} onToggle={() => abComp.alternar(it.id)} item={it} tinte={tinteItem(solicitud.items.findIndex((x) => x.id === it.id))} numero={solicitud.items.findIndex((x) => x.id === it.id) + 1} proveedores={proveedores} onSeleccionar={seleccionarCotizacion} seleccionada={it.cotizacionSeleccionada} soloLectura={comparativoBloqueado || !puedeGestionarCotizaciones(currentUser) || ["aprobacion_jefe", "aprobacion_director"].includes(solicitud.status)} sinIva={solicitud.tipo === "servicio"} ocultarAiu={solicitud.tipo === "servicio" && !aiuVisible(solicitud)} />)}
              </>
            );
          })()}
        </SeccionColapsable>
      )}

      {["aprobacion_jefe", "aprobacion_director", "cotizando", "comparativo", "aprobacion_financiera", "aprobacion_gerencia", "orden", "oc_enviada", "recepcion", "completada"].includes(solicitud.status) && (
        aiuVisible(solicitud)
          ? <AiuEditor abierto={fases.abierto("aiu")} onToggle={() => fases.alternar("aiu")} proveedores={proveedores} solicitud={solicitud} onGuardarItems={(items) => patch({ items })} editable={puedeGestionarCotizaciones(currentUser) && !["oc_enviada", "recepcion", "completada"].includes(solicitud.status)} />
          : <ResumenTotales abierto={fases.abierto("aiu")} onToggle={() => fases.alternar("aiu")} solicitud={solicitud} />
      )}

      {["aprobacion_jefe", "aprobacion_director", "cotizando", "comparativo", "aprobacion_financiera", "aprobacion_gerencia", "orden", "oc_enviada", "recepcion", "completada"].includes(solicitud.status) && (
        <PagosPorItem abierto={fases.abierto("pagos")} onToggle={() => fases.alternar("pagos")} solicitud={solicitud} currentUser={currentUser} onGuardarItems={(items) => patch({ items })} onTodosConfirmados={alConfirmarTodosLosPlanes} onIrAccion={irAlBotonPrincipal} />
      )}

      <OcEnviadaPanel abierto={fases.abierto("orden")} onToggle={() => fases.alternar("orden")} solicitud={solicitud} proveedores={proveedores} empresa={empresa} currentUser={currentUser} area={area} solicitante={solicitante} usuarios={usuarios} crearNotificacion={crearNotificacion} onGuardar={(oc) => patch({ ocEnviada: { ...solicitud.ocEnviada, ...oc } })} />

      {(solicitud.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoFirmadoUrl) && (
        <SeccionColapsable icono={FileText} titulo="Copia de la orden enviada al proveedor" abierto={fases.abierto("copia")} onToggle={() => fases.alternar("copia")}>
          {(solicitud.ocEnviada.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl).map((o, i) => (
            <div key={i} className="text-sm text-slate-600 space-y-1.5">
              <div className="flex items-center gap-2 flex-wrap">
                <Truck size={13} className="text-slate-400" /> {o.proveedorNombre} — <EnlacePrivado path={o.archivoFirmadoUrl} className="text-indigo-600 underline">Ver / descargar PDF firmado</EnlacePrivado>
              </div>
            </div>
          ))}
        </SeccionColapsable>
      )}

      <ReenviarOrdenesPanel abierto={fases.abierto("reenviar")} onToggle={() => fases.alternar("reenviar")} solicitud={solicitud} proveedores={proveedores} guardarProveedor={guardarProveedor} empresa={empresa} currentUser={currentUser} />
      <DevolverOrdenPanel solicitud={solicitud} currentUser={currentUser} onDevolver={devolverOrdenACotizacion} />
      <EstadoOrdenPanel abierto={fases.abierto("estadoOrden")} onToggle={() => fases.alternar("estadoOrden")} solicitud={solicitud} proveedores={proveedores} currentUser={currentUser} onGuardar={(oc) => patch({ ocEnviada: { ...solicitud.ocEnviada, ...oc } })} onReabrirPorCambio={reabrirPorCambioDeOrden} />

      {["recepcion", "completada"].includes(solicitud.status) && <RecepcionPanel abierto={fases.abierto("recepcion")} onToggle={() => fases.alternar("recepcion")} solicitud={solicitud} currentUser={currentUser} usuarios={usuarios} proveedores={proveedores} onGuardar={(r) => patch({ recepcion: r })} crearNotificacion={crearNotificacion} />}

      {["recepcion", "completada"].includes(solicitud.status) && (
        <EvaluacionPanel
          abierto={fases.abierto("evaluacion")}
          onToggle={() => fases.alternar("evaluacion")}
          solicitud={solicitud}
          empresa={empresa}
          proveedores={proveedores}
          usuarios={usuarios}
          currentUser={currentUser}
          onGuardar={(ev) => patch({ evaluacionProveedor: ev })}
        />
      )}

      <div className="print-wrapper-oculto" style={{ display: "none" }}>
        <OrdenDocumento solicitud={solicitud} empresa={empresa} area={area} departamento={departamento} solicitante={solicitante} proveedores={proveedores} conceptosGasto={conceptosGasto} />
      </div>

      <SeccionColapsable icono={PenTool} titulo="Firmas" abierto={fases.abierto("firmas")} onToggle={() => fases.alternar("firmas")}>
        <div className="grid grid-cols-1 md:grid-cols-4 lg:grid-cols-5 gap-3">
          <FirmaBlock rol="solicitante" firma={solicitud.firmas.solicitante} />
          {solicitud.firmas.jefe?.nombre && <FirmaBlock rol="jefe de área (flujo anterior)" firma={solicitud.firmas.jefe} />}
          <FirmaBlock rol="director de área" firma={solicitud.firmas.director} />
          <FirmaBlock rol="dirección financiera" firma={solicitud.firmas.financiera} />
          <FirmaBlock rol="gerencia" firma={solicitud.firmas.gerencia} />
        </div>
      </SeccionColapsable>

      <TiempoProceso historial={solicitud.historialEstados} />
      <NotificacionesPanel notificaciones={solicitud.notificaciones} />

      {!accionArriba && bloqueAccion}
    </div>
  );
}

// ───────────────────────── CONTRATOS ─────────────────────────
// Solo lo ven y gestionan los Administradores y quienes tengan la casilla «Puede ver contratos» (Catálogo → Usuarios).
// La restricción también está en la base de datos (ver contratos.sql).
const DIAS_AVISO_CONTRATO = 5;
const fechaHoyBogota = () => new Date().toLocaleDateString("en-CA", { timeZone: "America/Bogota" });
const diasHasta = (fecha) => {
  if (!fecha) return null;
  const [y, m, d] = String(fecha).slice(0, 10).split("-").map(Number);
  const [hy, hm, hd] = fechaHoyBogota().split("-").map(Number);
  return Math.round((Date.UTC(y, m - 1, d) - Date.UTC(hy, hm - 1, hd)) / 86400000);
};
const fmtFechaContrato = (f) => (f ? `${String(f).slice(8, 10)}/${String(f).slice(5, 7)}/${String(f).slice(0, 4)}` : "—");
const estadoContrato = (c) => {
  if (c.estado === "terminado") return { clave: "terminado", orden: 3, texto: "Terminado", tono: "slate" };
  const d = diasHasta(c.fecha_fin);
  if (d === null) return { clave: "vigente", orden: 2, texto: "Vigente (sin fecha de fin)", tono: "green" };
  if (d < 0) return { clave: "vencido", orden: 0, texto: `Vencido hace ${-d} día(s)`, tono: "red" };
  if (d <= DIAS_AVISO_CONTRATO) return { clave: "porVencer", orden: 1, texto: d === 0 ? "Vence hoy" : `Vence en ${d} día(s)`, tono: "amber" };
  return { clave: "vigente", orden: 2, texto: `Vigente · faltan ${d} día(s)`, tono: "green" };
};

// Revisa los contratos activos próximos a vencer (5 días) o ya vencidos y avisa UNA vez por cada situación (notificación en la app + correo)
// a los administradores y a quienes tengan permiso. Se ejecuta cuando una de esas personas abre la aplicación.
async function revisarAvisosContratos({ usuarios, empresas, crearNotificacion }) {
  const limite = new Date(Date.now() + (DIAS_AVISO_CONTRATO + 2) * 86400000).toISOString().slice(0, 10);
  const { data, error } = await supabase.from("contratos").select("id, nombre, contraparte, fecha_fin, aviso_previo, aviso_vencido").eq("estado", "activo").not("fecha_fin", "is", null).lte("fecha_fin", limite);
  if (error || !data) return { enAlerta: 0 };
  const hoyB = fechaHoyBogota();
  const destinatarios = (usuarios || []).filter((u) => u.rol === "Administrador" || u.verContratos === "si");
  const correos = [...new Set(destinatarios.map((u) => u.email).filter(Boolean))];
  let enAlerta = 0;
  for (const c of data) {
    const d = diasHasta(c.fecha_fin);
    if (d === null) continue;
    let tipo = null;
    if (d < 0) { enAlerta++; if (!c.aviso_vencido) tipo = "vencido"; }
    else if (d <= DIAS_AVISO_CONTRATO) { enAlerta++; if (!c.aviso_previo) tipo = "previo"; }
    if (!tipo) continue;
    const campo = tipo === "vencido" ? "aviso_vencido" : "aviso_previo";
    // se «reclama» el aviso marcándolo: solo quien lo logre marcar lo envía (así no se repite si dos personas abren la app a la vez)
    const { data: marcado } = await supabase.from("contratos").update({ [campo]: hoyB }).eq("id", c.id).is(campo, null).select("id");
    if (!marcado?.length) continue;
    const quien = c.contraparte ? `${c.nombre} (${c.contraparte})` : c.nombre;
    const texto = tipo === "vencido" ? `El contrato ${quien} está vencido desde el ${fmtFechaContrato(c.fecha_fin)}.` : d === 0 ? `El contrato ${quien} vence hoy.` : `El contrato ${quien} vence en ${d} día(s), el ${fmtFechaContrato(c.fecha_fin)}.`;
    destinatarios.forEach((u) => crearNotificacion?.(u.id, `📄 ${texto}`, null));
    if (correos.length) {
      enviarCorreo(correos, tipo === "vencido" ? `Contrato vencido: ${c.nombre}` : `Contrato próximo a vencer: ${c.nombre}`, plantillaCorreo({
        empresas,
        titulo: tipo === "vencido" ? "Contrato vencido" : "Contrato próximo a vencer",
        saludo: "Hola,",
        parrafos: [escaparHtml(texto), tipo === "vencido" ? "Revísalo: puedes renovarlo cambiando la fecha de fin, o marcarlo como terminado." : "Revisa si debe renovarse o darse por terminado."],
        datos: [["Contrato", c.nombre], ["Contraparte", c.contraparte], ["Fecha de fin", fmtFechaContrato(c.fecha_fin)]],
        boton: { texto: "Abrir contratos", url: `${URL_APP}#/contratos` },
      }));
    }
  }
  return { enAlerta };
}

const CONTRATO_VACIO = { nombre: "", contraparte: "", proveedor_id: "", empresa_id: "", objeto: "", valor: "", fecha_inicio: "", fecha_fin: "", renovable: false, renovacion_nota: "", estado: "activo", solicitud_id: "", solicitud_folio: "", documentos: [] };

function ModuloContratos({ currentUser, proveedores, empresas, solicitudes, onAbrir, onCambio }) {
  const toast = useToast();
  const [lista, setLista] = useState([]);
  const [cargando, setCargando] = useState(true);
  const [errorCarga, setErrorCarga] = useState("");
  const [filtro, setFiltro] = useState("todos");
  const [buscar, setBuscar] = useState("");
  const [edit, setEdit] = useState(null);
  const [guardando, setGuardando] = useState(false);
  const [vista, setVista] = useState("lista"); // "lista" | "plantillas"

  const cargar = async () => {
    const { data, error } = await supabase.from("contratos").select("*").order("fecha_fin", { ascending: true, nullsFirst: false });
    if (error) setErrorCarga(/relation|does not exist|schema cache/i.test(error.message) ? "Todavía no está creada la tabla de contratos: falta correr el SQL «contratos.sql» en Supabase." : error.message);
    else { setErrorCarga(""); setLista(data || []); }
    setCargando(false);
  };
  useEffect(() => { cargar(); }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const conEstado = useMemo(() => lista.map((c) => ({ ...c, _e: estadoContrato(c) })), [lista]);
  const cuenta = (k) => conEstado.filter((c) => c._e.clave === k).length;
  const visibles = useMemo(() => {
    const q = buscar.trim().toLowerCase();
    return conEstado
      .filter((c) => filtro === "todos" || c._e.clave === filtro)
      .filter((c) => !q || [c.nombre, c.contraparte, c.objeto, c.solicitud_folio].some((t) => String(t || "").toLowerCase().includes(q)))
      .sort((a, b) => a._e.orden - b._e.orden || String(a.fecha_fin || "9999").localeCompare(String(b.fecha_fin || "9999")));
  }, [conEstado, filtro, buscar]);

  const nuevoContrato = () => setEdit({ ...CONTRATO_VACIO });
  const editar = (c) => setEdit({ ...CONTRATO_VACIO, ...c, valor: c.valor ?? "", documentos: c.documentos || [] });
  const set = (k, v) => setEdit((e) => ({ ...e, [k]: v }));

  const guardar = async () => {
    if (!edit.nombre.trim()) { alert("Escribe el nombre del contrato."); return; }
    if (edit.fecha_inicio && edit.fecha_fin && edit.fecha_fin < edit.fecha_inicio) { alert("La fecha de fin no puede ser anterior a la de inicio."); return; }
    setGuardando(true);
    const previo = edit.id ? lista.find((c) => c.id === edit.id) : null;
    const prov = proveedores.find((p) => p.id === edit.proveedor_id);
    const valorNum = edit.valor === "" || edit.valor == null ? null : Number(String(edit.valor).replace(/[^\d.-]/g, ""));
    const fila = {
      nombre: edit.nombre.trim(), contraparte: (prov?.nombre || edit.contraparte || "").trim() || null, proveedor_id: edit.proveedor_id || null, empresa_id: edit.empresa_id || null,
      objeto: edit.objeto || null, valor: Number.isFinite(valorNum) ? valorNum : null, fecha_inicio: edit.fecha_inicio || null, fecha_fin: edit.fecha_fin || null,
      renovable: !!edit.renovable, renovacion_nota: edit.renovacion_nota || null, estado: edit.estado || "activo",
      solicitud_id: edit.solicitud_id || null, solicitud_folio: edit.solicitud_folio || null, documentos: edit.documentos || [], updated_at: new Date().toISOString(),
    };
    // si cambia la fecha de fin o el estado (renovación), los avisos vuelven a quedar disponibles
    if (!previo || previo.fecha_fin !== fila.fecha_fin || previo.estado !== fila.estado) { fila.aviso_previo = null; fila.aviso_vencido = null; }
    const { error } = edit.id ? await supabase.from("contratos").update(fila).eq("id", edit.id) : await supabase.from("contratos").insert({ ...fila, creado_por: currentUser.nombre });
    setGuardando(false);
    if (error) { alert(`No se pudo guardar el contrato: ${error.message}`); return; }
    toast?.mostrar?.(edit.id ? "Contrato actualizado." : "Contrato creado.");
    setEdit(null);
    await cargar();
    onCambio?.();
  };

  const eliminar = async () => {
    if (!edit?.id) return;
    if (!confirm(`¿Eliminar el contrato «${edit.nombre}»? Esta acción no se puede deshacer.`)) return;
    const { error } = await supabase.from("contratos").delete().eq("id", edit.id);
    if (error) { alert(`No se pudo eliminar: ${error.message}`); return; }
    toast?.mostrar?.("Contrato eliminado.");
    setEdit(null);
    await cargar();
    onCambio?.();
  };

  const agregarDocumento = (ruta) => {
    const nombre = decodeURIComponent(String(ruta).split("/").pop().replace(/^\d+_/, ""));
    setEdit((e) => ({ ...e, documentos: [...(e.documentos || []), { path: ruta, nombre, fecha: fechaHoyBogota(), por: currentUser.nombre }] }));
  };
  const quitarDocumento = (i) => setEdit((e) => ({ ...e, documentos: e.documentos.filter((_, k) => k !== i) }));

  const campo = "w-full border border-slate-200 rounded-lg px-3 py-2 text-sm bg-white";
  const etiqueta = "text-xs font-medium text-slate-500 mb-1 block";
  const solicitudesOrdenadas = useMemo(() => [...(solicitudes || [])].sort((a, b) => String(b.folio).localeCompare(String(a.folio))), [solicitudes]);

  if (vista === "plantillas" && !edit) return <PlantillasContratos currentUser={currentUser} proveedores={proveedores} empresas={empresas} solicitudes={solicitudes} onVolver={() => setVista("lista")} />;
  if (edit) {
    return (
      <div className="space-y-4 max-w-4xl">
        <button onClick={() => setEdit(null)} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a contratos</button>
        <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
          <h2 className="text-lg font-semibold text-slate-800">{edit.id ? "Editar contrato" : "Nuevo contrato"}</h2>
          <div className="grid md:grid-cols-2 gap-4">
            <div className="md:col-span-2"><label className={etiqueta}>Nombre del contrato *</label><input value={edit.nombre} onChange={(e) => set("nombre", e.target.value)} className={campo} placeholder="Ej.: Contrato de arrendamiento oficina" /></div>
            <div><label className={etiqueta}>Proveedor del catálogo (opcional)</label>
              <select value={edit.proveedor_id || ""} onChange={(e) => set("proveedor_id", e.target.value)} className={campo}>
                <option value="">— Ninguno —</option>
                {[...proveedores].sort((a, b) => String(a.nombre).localeCompare(String(b.nombre))).map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}
              </select></div>
            <div><label className={etiqueta}>Contraparte (si no está en el catálogo)</label><input value={edit.proveedor_id ? (proveedores.find((p) => p.id === edit.proveedor_id)?.nombre || "") : edit.contraparte || ""} onChange={(e) => set("contraparte", e.target.value)} disabled={!!edit.proveedor_id} className={`${campo} disabled:bg-slate-50`} /></div>
            <div><label className={etiqueta}>Empresa</label>
              <select value={edit.empresa_id || ""} onChange={(e) => set("empresa_id", e.target.value)} className={campo}>
                <option value="">— Sin definir —</option>
                {empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}
              </select></div>
            <div><label className={etiqueta}>Valor del contrato (opcional)</label><input value={edit.valor} onChange={(e) => set("valor", e.target.value)} inputMode="decimal" className={campo} placeholder="Ej.: 12000000" /></div>
            <div className="md:col-span-2"><label className={etiqueta}>Objeto / descripción</label><textarea value={edit.objeto || ""} onChange={(e) => set("objeto", e.target.value)} rows={2} className={campo} /></div>
            <div><label className={etiqueta}>Fecha de inicio</label><input type="date" value={edit.fecha_inicio || ""} onChange={(e) => set("fecha_inicio", e.target.value)} className={campo} /></div>
            <div><label className={etiqueta}>Fecha de fin (de ella dependen los avisos)</label><input type="date" value={edit.fecha_fin || ""} onChange={(e) => set("fecha_fin", e.target.value)} className={campo} /></div>
            <div><label className="flex items-center gap-2 text-sm text-slate-700 mt-1"><input type="checkbox" checked={!!edit.renovable} onChange={(e) => set("renovable", e.target.checked)} /> Se puede renovar</label></div>
            <div><label className={etiqueta}>Estado</label>
              <select value={edit.estado} onChange={(e) => set("estado", e.target.value)} className={campo}>
                <option value="activo">Activo (con avisos de vencimiento)</option>
                <option value="terminado">Terminado (sin avisos)</option>
              </select></div>
            {edit.renovable && <div className="md:col-span-2"><label className={etiqueta}>Condiciones de renovación</label><textarea value={edit.renovacion_nota || ""} onChange={(e) => set("renovacion_nota", e.target.value)} rows={2} className={campo} placeholder="Ej.: se renueva por 12 meses si no se avisa con 30 días de anticipación" /></div>}
            <div className="md:col-span-2"><label className={etiqueta}>Vincular con una solicitud / orden (opcional)</label>
              <select value={edit.solicitud_id || ""} onChange={(e) => { const s = solicitudes.find((x) => x.id === e.target.value); setEdit((v) => ({ ...v, solicitud_id: s?.id || "", solicitud_folio: s?.folio || "" })); }} className={campo}>
                <option value="">— Sin vínculo —</option>
                {solicitudesOrdenadas.map((s) => <option key={s.id} value={s.id}>{s.folio} — {String(s.objetivo || "").slice(0, 70)}</option>)}
              </select></div>
          </div>
          <div>
            <label className={etiqueta}>Documentos de la contratación (lista libre)</label>
            <div className="space-y-1.5">
              {(edit.documentos || []).length === 0 && <div className="text-xs text-slate-400">Aún no hay documentos adjuntos.</div>}
              {(edit.documentos || []).map((d, i) => (
                <div key={i} className="flex items-center gap-3 text-sm border border-slate-100 rounded-lg px-3 py-1.5">
                  <Paperclip size={13} className="text-slate-400 shrink-0" />
                  <span className="flex-1 truncate" title={d.nombre}>{d.nombre}</span>
                  <span className="text-[11px] text-slate-400">{fmtFechaContrato(d.fecha)}</span>
                  <EnlacePrivado path={d.path} className="text-indigo-600 underline text-xs">ver</EnlacePrivado>
                  <DescargarPrivado path={d.path} className="text-indigo-600 underline text-xs" />
                  <button onClick={() => quitarDocumento(i)} className="text-slate-400 hover:text-rose-500" title="Quitar"><Trash2 size={13} /></button>
                </div>
              ))}
              <AdjuntarArchivo nombre={null} label="+ Adjuntar documento (contrato firmado, otrosí, soportes…)" carpeta="contratos" acepta=".pdf,.doc,.docx,.xls,.xlsx,image/*" onSeleccionar={agregarDocumento} />
              <div className="text-[11px] text-slate-400">Los documentos adjuntos quedan guardados al pulsar «Guardar».</div>
            </div>
          </div>
          <div className="flex items-center gap-2 pt-2">
            {edit.id && <button onClick={eliminar} className="text-xs text-rose-600 border border-rose-200 px-3 py-2 rounded-lg">Eliminar contrato</button>}
            <div className="flex-1" />
            <button onClick={() => setEdit(null)} className="px-4 py-2 rounded-lg text-sm text-slate-600 border border-slate-200">Cancelar</button>
            <button onClick={guardar} disabled={guardando} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium disabled:opacity-50">{guardando ? "Guardando..." : "Guardar"}</button>
          </div>
        </div>
      </div>
    );
  }

  const chip = (k, texto, n, tono) => (
    <button key={k} onClick={() => setFiltro(k)} className={`px-3 py-1.5 rounded-lg text-xs font-medium border ${filtro === k ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>
      {texto}{n !== null ? <span className={`ml-1.5 ${filtro === k ? "" : tono}`}>{n}</span> : null}
    </button>
  );

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between flex-wrap gap-2">
        <div>
          <h1 className="text-xl font-semibold text-slate-800">Contratos</h1>
          <div className="text-xs text-slate-500">Vencimientos, renovaciones y documentos. Avisos por correo y en la app {DIAS_AVISO_CONTRATO} días antes de vencer y cuando ya estén vencidos.</div>
        </div>
        <div className="flex items-center gap-2">
          <button onClick={() => setVista("plantillas")} className="px-4 py-2 rounded-lg text-sm border border-slate-200 text-slate-700 font-medium flex items-center gap-1 bg-white"><FileText size={15} /> Plantillas</button>
        <button onClick={nuevoContrato} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium flex items-center gap-1"><Plus size={15} /> Nuevo contrato</button>
        </div>
      </div>
      {errorCarga && <div className="text-sm text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-2">{errorCarga}</div>}
      <div className="flex flex-wrap gap-2 items-center">
        {chip("todos", "Todos", conEstado.length, "text-slate-400")}
        {chip("vencido", "Vencidos", cuenta("vencido"), "text-rose-600")}
        {chip("porVencer", `Por vencer (≤ ${DIAS_AVISO_CONTRATO} días)`, cuenta("porVencer"), "text-amber-600")}
        {chip("vigente", "Vigentes", cuenta("vigente"), "text-emerald-600")}
        {chip("terminado", "Terminados", cuenta("terminado"), "text-slate-400")}
        <input value={buscar} onChange={(e) => setBuscar(e.target.value)} placeholder="Buscar contrato, contraparte, solicitud…" className="ml-auto border border-slate-200 rounded-lg px-3 py-1.5 text-sm bg-white w-72" />
      </div>
      <div className="bg-white border border-slate-200 rounded-xl overflow-x-auto">
        <table className="w-full text-sm">
          <thead><tr className="text-left text-xs text-slate-500 border-b border-slate-100">
            <th className="px-4 py-2 font-medium">Contrato</th><th className="px-4 py-2 font-medium">Contraparte</th><th className="px-4 py-2 font-medium">Vigencia</th>
            <th className="px-4 py-2 font-medium">Estado</th><th className="px-4 py-2 font-medium">Vínculo</th><th className="px-4 py-2 font-medium text-center">Docs</th><th className="px-4 py-2" />
          </tr></thead>
          <tbody>
            {cargando && <tr><td colSpan={7} className="px-4 py-6 text-center text-slate-400">Cargando contratos...</td></tr>}
            {!cargando && !visibles.length && !errorCarga && <tr><td colSpan={7} className="px-4 py-6 text-center text-slate-400">{lista.length ? "Ningún contrato coincide con el filtro." : "Aún no hay contratos. Crea el primero con «Nuevo contrato»."}</td></tr>}
            {visibles.map((c) => (
              <tr key={c.id} onClick={() => editar(c)} className="border-b border-slate-50 hover:bg-slate-50 cursor-pointer">
                <td className="px-4 py-2"><div className="font-medium text-slate-800">{c.nombre}</div>{c.renovable && <div className="text-[11px] text-slate-400">Renovable</div>}</td>
                <td className="px-4 py-2 text-slate-600">{c.contraparte || "—"}</td>
                <td className="px-4 py-2 text-slate-600 whitespace-nowrap">{fmtFechaContrato(c.fecha_inicio)} → {fmtFechaContrato(c.fecha_fin)}</td>
                <td className="px-4 py-2"><Badge tone={c._e.tono}>{c._e.texto}</Badge></td>
                <td className="px-4 py-2">{c.solicitud_id && onAbrir ? <button onClick={(e) => { e.stopPropagation(); onAbrir(c.solicitud_id); }} className="text-indigo-600 underline text-xs">{c.solicitud_folio || "Ver solicitud"} →</button> : <span className="text-slate-300">—</span>}</td>
                <td className="px-4 py-2 text-center text-slate-500">{(c.documentos || []).length || "—"}</td>
                <td className="px-4 py-2 text-right text-slate-300"><Pencil size={13} /></td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}


// ───────────────────────── PLANTILLAS DE CONTRATO (Word) ─────────────────────────
// Las plantillas son archivos Word (.docx) con etiquetas {{así}}. La app detecta las etiquetas, las llena con los datos del proveedor, de la empresa
// y de la solicitud (lo que no conozca se pide en un formulario) y descarga el Word listo. Cada plantilla puede ser de una empresa o de ambas.
const MESES_LARGO = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
const fechaLargaContrato = (iso) => { const m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(iso || "")); return m ? `${parseInt(m[3], 10)} de ${MESES_LARGO[parseInt(m[2], 10) - 1]} de ${m[1]}` : String(iso || ""); };
const esEtiquetaFecha = (t) => /^fecha/i.test(t);
function numeroALetrasPesos(valor) {
  let n = Math.round(Math.abs(Number(valor) || 0));
  if (n === 0) return "CERO PESOS M/CTE";
  const U = ["", "uno", "dos", "tres", "cuatro", "cinco", "seis", "siete", "ocho", "nueve", "diez", "once", "doce", "trece", "catorce", "quince", "dieciséis", "diecisiete", "dieciocho", "diecinueve", "veinte", "veintiuno", "veintidós", "veintitrés", "veinticuatro", "veinticinco", "veintiséis", "veintisiete", "veintiocho", "veintinueve"];
  const D = ["", "", "", "treinta", "cuarenta", "cincuenta", "sesenta", "setenta", "ochenta", "noventa"];
  const C = ["", "ciento", "doscientos", "trescientos", "cuatrocientos", "quinientos", "seiscientos", "setecientos", "ochocientos", "novecientos"];
  const apocopa = (t) => t.replace(/veintiuno$/, "veintiún").replace(/uno$/, "un");
  const centenas = (x) => {
    if (x === 100) return "cien";
    const c = Math.floor(x / 100), r = x % 100;
    let t = c ? C[c] : "";
    if (r) { t += (t ? " " : "") + (r < 30 ? U[r] : D[Math.floor(r / 10)] + (r % 10 ? " y " + U[r % 10] : "")); }
    return t;
  };
  const hastaMillon = (x) => { // 1..999999
    const miles = Math.floor(x / 1000), r = x % 1000;
    let t = miles ? (miles === 1 ? "mil" : apocopa(centenas(miles)) + " mil") : "";
    if (r) t += (t ? " " : "") + centenas(r);
    return t;
  };
  const millones = Math.floor(n / 1e6), resto = n % 1e6;
  let t = "";
  if (millones) t = millones === 1 ? "un millón" : apocopa(hastaMillon(millones)) + " millones";
  if (resto) t += (t ? " " : "") + hastaMillon(resto);
  else if (millones) t += " de";
  if (n === 1) return "UN PESO M/CTE";
  t = apocopa(t); // «ciento un pesos», «veintiún pesos»
  return `${t} pesos M/CTE`.toUpperCase();
}
const bytesABase64 = (bytes) => { let s = ""; for (let i = 0; i < bytes.length; i += 0x8000) s += String.fromCharCode.apply(null, bytes.subarray(i, i + 0x8000)); return btoa(s); };
const base64ABytes = (b64) => { const s = atob(b64); const out = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) out[i] = s.charCodeAt(i); return out; };
async function abrirDocx(bytes) {
  const [{ default: PizZip }, { default: Docxtemplater }] = await Promise.all([import("pizzip"), import("docxtemplater")]);
  const zip = new PizZip(bytes);
  const doc = new Docxtemplater(zip, { delimiters: { start: "{{", end: "}}" }, paragraphLoop: true, linebreaks: true, nullGetter: () => "" });
  return { zip, doc };
}
// etiquetas {{así}} que contiene un Word (cuerpo, encabezados y pies de página)
async function etiquetasDeDocx(bytes) {
  const { zip, doc } = await abrirDocx(bytes);
  const partes = Object.keys(zip.files).filter((n) => /^word\/(document|header\d*|footer\d*)\.xml$/.test(n));
  const set = new Set();
  partes.forEach((n) => { for (const m of doc.getFullText(n).matchAll(/\{\{\s*([^{}]+?)\s*\}\}/g)) { const t = m[1].trim(); if (t) set.add(t); } });
  return [...set];
}
// llena la plantilla con los valores y devuelve el Word (Blob)
async function llenarDocx(bytes, valores) {
  const { doc } = await abrirDocx(bytes);
  doc.render(valores);
  return doc.getZip().generate({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", compression: "DEFLATE" });
}
const textoEtiqueta = (t) => { const x = String(t).replace(/_/g, " "); return x.charAt(0).toUpperCase() + x.slice(1); };
const limpiarNbsp = (t) => String(t == null ? "" : t).replace(/\u00a0/g, " ");

// ───────── Plantilla base (Word) para descargar: con el logo de la empresa en el encabezado y las etiquetas más comunes ─────────
const escXml = (t) => String(t).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
function tipoImagenLogo(b) { if (b && b.length > 8 && b[0] === 0x89 && b[1] === 0x50 && b[2] === 0x4e && b[3] === 0x47) return "png"; if (b && b.length > 3 && b[0] === 0xff && b[1] === 0xd8) return "jpeg"; return null; }
async function construirPlantillaBaseDocx({ logoBytes, logoAncho, logoAlto }) {
  const { default: PizZip } = await import("pizzip");
  const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
  const run = (t, o = {}) => `<w:r><w:rPr>${o.b ? "<w:b/>" : ""}${o.color ? `<w:color w:val="${o.color}"/>` : ""}${o.sz ? `<w:sz w:val="${o.sz}"/>` : ""}</w:rPr><w:t xml:space="preserve">${escXml(t)}</w:t></w:r>`;
  const par = (runs, o = {}) => `<w:p><w:pPr><w:jc w:val="${o.al || "both"}"/>${o.after !== undefined ? `<w:spacing w:after="${o.after}"/>` : ""}</w:pPr>${runs}</w:p>`;
  const cl = (titulo, texto) => par(run(titulo + " ", { b: true }) + run(texto));
  const tipo = tipoImagenLogo(logoBytes);
  const conLogo = !!(tipo && logoAncho > 0 && logoAlto > 0);
  let cx = 0, cy = 0;
  if (conLogo) { cy = 576000; cx = Math.round(cy * logoAncho / logoAlto); if (cx > 2160000) { cx = 2160000; cy = Math.round(cx * logoAlto / logoAncho); } }
  const dibujo = conLogo ? `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="Logo"/><wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="logo"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>` : "";
  const cabecera = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:hdr ${W}>${par(conLogo ? dibujo : run("{{empresa}}", { b: true, sz: 28 }), { al: "left", after: 0 })}</w:hdr>`;
  const pie = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr ${W}>${par(run("{{empresa}} · NIT {{empresa_nit}}", { sz: 16, color: "808080" }), { al: "center", after: 0 })}</w:ftr>`;
  const cuerpo = [
    par(run("CONTRATO DE PRESTACIÓN DE SERVICIOS", { b: true, sz: 28 }), { al: "center", after: 240 }),
    par(run("En {{ciudad}}, a {{fecha_firma}}, entre quienes suscriben este documento:")),
    cl("CONTRATANTE:", "{{empresa}}, identificada con NIT {{empresa_nit}}, representada legalmente por {{empresa_representante}}."),
    cl("CONTRATISTA:", "{{proveedor}}, identificado con NIT {{nit}}, representado legalmente por {{representante_legal}}, con cédula de ciudadanía {{cedula_representante}}, domicilio en {{direccion}}, teléfono {{telefono}} y correo electrónico {{correo}}."),
    cl("PRIMERA. OBJETO.", "El CONTRATISTA se obliga a prestar al CONTRATANTE el siguiente servicio: {{objeto}}."),
    cl("SEGUNDA. VALOR.", "El valor del contrato es de {{valor}} ({{valor_letras}}), más el IVA cuando haya lugar."),
    cl("TERCERA. PLAZO.", "El contrato inicia el {{fecha_inicio}} y termina el {{fecha_fin}}."),
    cl("CUARTA. FORMA DE PAGO.", "{{forma_pago}}"),
    cl("QUINTA. REFERENCIA.", "Este contrato se origina en la solicitud {{solicitud_folio}}."),
    par(run("Para constancia se firma en dos ejemplares del mismo tenor.")),
    par("", { after: 600 }),
    par(run("______________________________          ______________________________"), { al: "left", after: 0 }),
    par(run("{{empresa_representante}}                                        {{representante_legal}}"), { al: "left", after: 0 }),
    par(run("CONTRATANTE                                                                 CONTRATISTA", { b: true }), { al: "left", after: 0 }),
  ].join("");
  const documento = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document ${W}><w:body>${cuerpo}<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:footerReference w:type="default" r:id="rId3"/><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1701" w:right="1418" w:bottom="1418" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const estilos = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="22"/><w:lang w:val="es-CO"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults></w:styles>`;
  const tipos = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${conLogo ? `<Default Extension="${tipo === "png" ? "png" : "jpeg"}" ContentType="image/${tipo}"/>` : ""}<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`;
  const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const zip = new PizZip();
  zip.file("[Content_Types].xml", tipos);
  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`);
  zip.file("word/document.xml", documento);
  zip.file("word/styles.xml", estilos);
  zip.file("word/header1.xml", cabecera);
  zip.file("word/footer1.xml", pie);
  zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId2" Type="${REL}/header" Target="header1.xml"/><Relationship Id="rId3" Type="${REL}/footer" Target="footer1.xml"/></Relationships>`);
  if (conLogo) {
    zip.file("word/_rels/header1.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/image" Target="media/logo.${tipo === "png" ? "png" : "jpeg"}"/></Relationships>`);
    zip.file(`word/media/logo.${tipo === "png" ? "png" : "jpeg"}`, logoBytes);
  }
  return zip.generate({ type: "blob", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", compression: "DEFLATE" });
}

const mensajeErrorDocx = (e) => {
  const lista = e?.properties?.errors;
  const det = Array.isArray(lista) ? lista.map((x) => x?.properties?.explanation).filter(Boolean).slice(0, 3).join(" | ") : "";
  return det || e?.message || "error desconocido";
};
const CLAVE_RECORDADOS_CONTRATO = "cap_contrato_recordados";
const leerRecordadosContrato = () => { try { return JSON.parse(localStorage.getItem(CLAVE_RECORDADOS_CONTRATO) || "{}") || {}; } catch { return {}; } };

// Pantalla para generar un contrato a partir de una plantilla: empresa, proveedor y (opcional) solicitud llenan lo que se conoce; el resto se escribe aquí.
function GenerarContratoPlantilla({ plantilla, proveedores, empresas, solicitudes, onCerrar }) {
  const toast = useToast();
  const [empresaId, setEmpresaId] = useState(plantilla.empresa_id || (empresas.length === 1 ? empresas[0].id : ""));
  const [proveedorId, setProveedorId] = useState("");
  const [solicitudId, setSolicitudId] = useState("");
  const [editados, setEditados] = useState({});
  const [generando, setGenerando] = useState(false);
  const recordados = useMemo(() => leerRecordadosContrato(), []);
  const campo = "w-full border border-slate-200 rounded-lg px-3 py-2 text-sm bg-white";
  const etiqueta = "text-xs font-medium text-slate-500 mb-1 block";
  const empresasPosibles = plantilla.empresa_id ? empresas.filter((e) => e.id === plantilla.empresa_id) : empresas;
  const empresa = empresas.find((e) => e.id === empresaId);
  const proveedor = proveedores.find((p) => p.id === proveedorId);
  const solicitud = (solicitudes || []).find((s) => s.id === solicitudId);
  const proveedoresOrdenados = useMemo(() => [...proveedores].sort((a, b) => String(a.nombre).localeCompare(String(b.nombre))), [proveedores]);
  const solicitudesElegibles = useMemo(() => (solicitudes || []).filter((s) => ["orden", "oc_enviada", "recepcion", "completada"].includes(s.status)).sort((a, b) => String(b.folio).localeCompare(String(a.folio))), [solicitudes]);

  const elegirSolicitud = (id) => {
    setSolicitudId(id);
    const s = (solicitudes || []).find((x) => x.id === id);
    if (s && !proveedorId) { const det = proveedoresAdjudicadosDetalle(s, proveedores); if (det.length === 1 && det[0].proveedorId) setProveedorId(det[0].proveedorId); }
  };
  const auto = useMemo(() => {
    const a = {};
    if (empresa) { a.empresa = empresa.nombre; a.empresa_nit = empresa.nit; }
    if (proveedor) { a.proveedor = proveedor.nombre; a.nit = proveedor.nit; a.representante_legal = proveedor.representanteLegal; a.direccion = proveedor.direccion; a.telefono = proveedor.telefono; a.correo = proveedor.email; a.contacto = proveedor.contacto; a.actividad_economica = proveedor.actividadEconomica; a.ciudad_proveedor = proveedor.ciudad; }
    if (solicitud) { const t = totalSolicitud(solicitud); a.solicitud_folio = solicitud.folio; a.objeto = solicitud.objetivo; a.valor = limpiarNbsp(fmt(t)); a.valor_letras = numeroALetrasPesos(t); }
    return Object.fromEntries(Object.entries(a).filter(([, v]) => v !== undefined && v !== null && String(v).trim() !== ""));
  }, [empresa, proveedor, solicitud]);
  const PORDEFECTO = { fecha_firma: fechaHoyBogota(), ciudad: "Cartagena" };
  const claveRec = (t) => `${/^empresa/.test(t) ? `${empresaId}|` : ""}${t}`;
  const valorDe = (t) => (editados[t] !== undefined ? editados[t] : auto[t] !== undefined ? auto[t] : recordados[claveRec(t)] !== undefined && !esEtiquetaFecha(t) ? recordados[claveRec(t)] : PORDEFECTO[t] !== undefined ? PORDEFECTO[t] : "");

  const generar = async () => {
    if (!empresaId) { alert("Elige la empresa contratante."); return; }
    if (!proveedorId) { alert("Elige el proveedor."); return; }
    const vacios = (plantilla.etiquetas || []).filter((t) => !String(valorDe(t)).trim());
    if (vacios.length && !confirm(`Faltan ${vacios.length} dato(s) sin llenar (${vacios.slice(0, 5).map(textoEtiqueta).join(", ")}${vacios.length > 5 ? "…" : ""}). Quedarán en blanco en el contrato. ¿Generar de todos modos?`)) return;
    setGenerando(true);
    try {
      const { data, error } = await supabase.from("plantillas_contrato").select("archivo_base64").eq("id", plantilla.id).single();
      if (error) throw error;
      const valores = {};
      (plantilla.etiquetas || []).forEach((t) => { const v = valorDe(t); valores[t] = esEtiquetaFecha(t) ? fechaLargaContrato(v) : limpiarNbsp(v); });
      const blob = await llenarDocx(base64ABytes(data.archivo_base64), valores);
      const nombreArchivo = `Contrato - ${proveedor?.nombre || "proveedor"} - ${fechaHoyBogota()}.docx`.replace(/[\\/:*?"<>|]/g, "");
      const url = URL.createObjectURL(blob);
      const enlace = document.createElement("a"); enlace.href = url; enlace.download = nombreArchivo; document.body.appendChild(enlace); enlace.click(); enlace.remove();
      setTimeout(() => URL.revokeObjectURL(url), 4000);
      // se recuerda lo que se escribió a mano (menos fechas) para no repetirlo la próxima vez
      try {
        const nuevos = { ...leerRecordadosContrato() };
        (plantilla.etiquetas || []).forEach((t) => { if (!esEtiquetaFecha(t) && auto[t] === undefined && String(valorDe(t)).trim()) nuevos[claveRec(t)] = valorDe(t); });
        localStorage.setItem(CLAVE_RECORDADOS_CONTRATO, JSON.stringify(nuevos));
      } catch { /* no es grave */ }
      toast?.mostrar?.("Contrato generado: revisa la descarga.");
    } catch (e) { alert(`No se pudo generar el contrato: ${mensajeErrorDocx(e)}`); }
    setGenerando(false);
  };

  return (
    <div className="space-y-4 max-w-4xl">
      <button onClick={onCerrar} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a las plantillas</button>
      <div className="bg-white border border-slate-200 rounded-xl p-5 space-y-4">
        <h2 className="text-lg font-semibold text-slate-800">Generar contrato — {plantilla.nombre}</h2>
        <div className="grid md:grid-cols-3 gap-3">
          <div><label className={etiqueta}>Empresa contratante *</label>
            <select value={empresaId} onChange={(e) => setEmpresaId(e.target.value)} className={campo}><option value="">Elegir…</option>{empresasPosibles.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
          <div><label className={etiqueta}>Proveedor *</label>
            <select value={proveedorId} onChange={(e) => setProveedorId(e.target.value)} className={campo}><option value="">Elegir…</option>{proveedoresOrdenados.map((p) => <option key={p.id} value={p.id}>{p.nombre}</option>)}</select></div>
          <div><label className={etiqueta}>Solicitud / orden (opcional)</label>
            <select value={solicitudId} onChange={(e) => elegirSolicitud(e.target.value)} className={campo}><option value="">Sin solicitud</option>{solicitudesElegibles.map((s) => <option key={s.id} value={s.id}>{s.folio} — {String(s.objetivo || "").slice(0, 45)}</option>)}</select></div>
        </div>
        <div className="text-[11px] text-slate-400">Lo que ya conoce la app se llena solo (verde). Revisa y completa el resto. Si eliges una solicitud, el valor es el <b>total de la solicitud</b>: edítalo si el contrato es solo por una parte.</div>
        <div className="grid md:grid-cols-2 gap-3">
          {(plantilla.etiquetas || []).map((t) => {
            const v = valorDe(t);
            const largo = ["objeto", "forma_pago"].includes(t) || String(v).length > 80;
            return (
              <div key={t} className={largo ? "md:col-span-2" : ""}>
                <label className={etiqueta}>{textoEtiqueta(t)} <span className="font-normal text-slate-300">{`{{${t}}}`}</span>{auto[t] !== undefined && editados[t] === undefined && <span className="ml-1 text-emerald-600 font-normal">· automático</span>}</label>
                {esEtiquetaFecha(t)
                  ? <input type="date" value={v} onChange={(e) => setEditados((x) => ({ ...x, [t]: e.target.value }))} className={campo} />
                  : largo
                    ? <textarea rows={3} value={v} onChange={(e) => setEditados((x) => ({ ...x, [t]: e.target.value }))} className={campo} />
                    : <input value={v} onChange={(e) => setEditados((x) => ({ ...x, [t]: e.target.value }))} className={campo} />}
              </div>
            );
          })}
        </div>
        <div className="flex justify-end gap-2">
          <button onClick={onCerrar} className="px-4 py-2 rounded-lg text-sm border border-slate-200 text-slate-600">Cancelar</button>
          <button onClick={generar} disabled={generando} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium disabled:opacity-60">{generando ? "Generando…" : "Generar y descargar Word"}</button>
        </div>
      </div>
    </div>
  );
}

// Lista de plantillas de contrato (Word): subir, eliminar y generar contratos
function PlantillasContratos({ currentUser, proveedores, empresas, solicitudes, onVolver }) {
  const toast = useToast();
  const [plantillas, setPlantillas] = useState([]);
  const [cargando, setCargando] = useState(true);
  const [errorCarga, setErrorCarga] = useState("");
  const [subiendo, setSubiendo] = useState(false);
  const [nuevo, setNuevo] = useState({ nombre: "", empresaId: "" });
  const [archivo, setArchivo] = useState(null);
  const [claveInput, setClaveInput] = useState(0);
  const [usar, setUsar] = useState(null);
  const [generandoBase, setGenerandoBase] = useState("");
  const campo = "w-full border border-slate-200 rounded-lg px-3 py-2 text-sm bg-white";
  const etiqueta = "text-xs font-medium text-slate-500 mb-1 block";

  // Word de partida para una empresa: su logo en el encabezado y las etiquetas más comunes, para adaptarlo en Word y subirlo como plantilla
  const descargarBase = async (emp) => {
    setGenerandoBase(emp.id);
    try {
      let logoBytes = null, ancho = 0, alto = 0;
      if (emp.logoUrl) {
        try {
          const r = await fetch(emp.logoUrl);
          if (r.ok) {
            logoBytes = new Uint8Array(await r.arrayBuffer());
            const t = tipoImagenLogo(logoBytes);
            if (t) {
              const urlImg = URL.createObjectURL(new Blob([logoBytes], { type: `image/${t}` }));
              const dim = await new Promise((res) => { const im = new Image(); im.onload = () => res({ w: im.naturalWidth, h: im.naturalHeight }); im.onerror = () => res(null); im.src = urlImg; });
              URL.revokeObjectURL(urlImg);
              if (dim) { ancho = dim.w; alto = dim.h; }
            }
          }
        } catch { /* sin logo */ }
      }
      if (!(tipoImagenLogo(logoBytes) && ancho > 0)) alert(`No pude poner el logo de ${emp.nombre} (no está cargado en el Catálogo, o no es PNG/JPG). La plantilla sale sin logo: pégalo tú en el encabezado de Word.`);
      const blob = await construirPlantillaBaseDocx({ logoBytes, logoAncho: ancho, logoAlto: alto });
      const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = `Plantilla base - ${emp.nombre}.docx`.replace(/[\\/:*?"<>|]/g, ""); document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 4000);
    } catch (e) { alert(`No se pudo generar la plantilla base: ${e?.message || e}`); }
    setGenerandoBase("");
  };

  const cargar = async () => {
    const { data, error } = await supabase.from("plantillas_contrato").select("id, nombre, empresa_id, archivo_nombre, etiquetas, created_at").order("created_at", { ascending: false });
    if (error) setErrorCarga(/relation|does not exist|schema cache/i.test(error.message) ? "Todavía no está creada la tabla de plantillas: falta correr el SQL «plantillas_contrato.sql» en Supabase." : error.message);
    else { setErrorCarga(""); setPlantillas(data || []); }
    setCargando(false);
  };
  useEffect(() => { cargar(); }, []); // eslint-disable-line react-hooks/exhaustive-deps

  const subir = async () => {
    if (!nuevo.nombre.trim()) { alert("Escribe el nombre de la plantilla."); return; }
    if (!archivo) { alert("Elige el archivo de Word (.docx)."); return; }
    if (!/\.docx$/i.test(archivo.name)) { alert("El archivo debe ser de Word (.docx). Si es .doc, ábrelo en Word y guárdalo como .docx."); return; }
    if (archivo.size > 4 * 1024 * 1024) { alert("El archivo pesa más de 4 MB. Reduce el tamaño de las imágenes (logos) y vuelve a intentar."); return; }
    setSubiendo(true);
    try {
      const bytes = new Uint8Array(await archivo.arrayBuffer());
      let etiquetas;
      try { etiquetas = await etiquetasDeDocx(bytes); }
      catch (e) { alert(`No pude leer las etiquetas del Word. Revisa que cada {{etiqueta}} abra y cierre con llaves dobles y que no tenga espacios raros.\n\nDetalle: ${mensajeErrorDocx(e)}`); setSubiendo(false); return; }
      if (!etiquetas.length && !confirm("Este Word no tiene ninguna etiqueta {{así}}, así que el contrato saldría igual a la plantilla. ¿Subirla de todos modos?")) { setSubiendo(false); return; }
      const { error } = await supabase.from("plantillas_contrato").insert({ nombre: nuevo.nombre.trim(), empresa_id: nuevo.empresaId || null, archivo_nombre: archivo.name, archivo_base64: bytesABase64(bytes), etiquetas, creado_por: currentUser.nombre });
      if (error) throw error;
      toast?.mostrar?.(`Plantilla guardada con ${etiquetas.length} etiqueta(s).`);
      setNuevo({ nombre: "", empresaId: "" }); setArchivo(null); setClaveInput((k) => k + 1);
      await cargar();
    } catch (e) { alert(`No se pudo guardar la plantilla: ${e?.message || e}`); }
    setSubiendo(false);
  };
  const eliminar = async (p) => {
    if (!confirm(`¿Eliminar la plantilla «${p.nombre}»? Los contratos ya generados no se afectan.`)) return;
    const { error } = await supabase.from("plantillas_contrato").delete().eq("id", p.id);
    if (error) { alert(`No se pudo eliminar: ${error.message}`); return; }
    toast?.mostrar?.("Plantilla eliminada.");
    cargar();
  };
  const descargarOriginal = async (p) => {
    const { data, error } = await supabase.from("plantillas_contrato").select("archivo_base64, archivo_nombre").eq("id", p.id).single();
    if (error) { alert(`No se pudo descargar: ${error.message}`); return; }
    const blob = new Blob([base64ABytes(data.archivo_base64)], { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" });
    const url = URL.createObjectURL(blob); const a = document.createElement("a"); a.href = url; a.download = data.archivo_nombre || `${p.nombre}.docx`; document.body.appendChild(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 4000);
  };
  const nombreEmpresa = (id) => (id ? empresas.find((e) => e.id === id)?.nombre || "—" : "Ambas empresas");

  if (usar) return <GenerarContratoPlantilla plantilla={usar} proveedores={proveedores} empresas={empresas} solicitudes={solicitudes} onCerrar={() => setUsar(null)} />;
  return (
    <div className="space-y-4">
      <button onClick={onVolver} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a contratos</button>
      <div>
        <h1 className="text-xl font-semibold text-slate-800">Plantillas de contrato</h1>
        <div className="text-xs text-slate-500">Sube tus contratos en Word con etiquetas como <code>{"{{proveedor}}"}</code>, <code>{"{{nit}}"}</code> o <code>{"{{objeto}}"}</code>. El logo va en el encabezado del Word. Una plantilla por empresa, o una para ambas.</div>
      </div>
      {errorCarga && <div className="text-sm text-rose-700 bg-rose-50 border border-rose-200 rounded-lg px-3 py-2">{errorCarga}</div>}
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-2">
        <div className="text-sm font-medium text-slate-700">¿No tienes una plantilla? Descarga una base</div>
        <div className="text-xs text-slate-500">Es un Word con el logo de la empresa en el encabezado y las etiquetas más comunes. Adáptalo (texto, cláusulas) en Word, guárdalo y súbelo aquí abajo.</div>
        <div className="flex flex-wrap gap-2">
          {empresas.map((e) => <button key={e.id} onClick={() => descargarBase(e)} disabled={!!generandoBase} className="text-xs border border-slate-200 text-slate-700 px-3 py-1.5 rounded-md font-medium bg-white disabled:opacity-60">{generandoBase === e.id ? "Generando…" : `Descargar base — ${e.nombre}`}</button>)}
        </div>
      </div>
      <div className="bg-white border border-slate-200 rounded-xl p-4 space-y-3">
        <div className="text-sm font-medium text-slate-700">Subir una plantilla</div>
        <div className="grid md:grid-cols-3 gap-3">
          <div><label className={etiqueta}>Nombre *</label><input value={nuevo.nombre} onChange={(e) => setNuevo({ ...nuevo, nombre: e.target.value })} placeholder="Ej. Contrato de servicios — Zofranca" className={campo} /></div>
          <div><label className={etiqueta}>Empresa</label>
            <select value={nuevo.empresaId} onChange={(e) => setNuevo({ ...nuevo, empresaId: e.target.value })} className={campo}><option value="">Ambas empresas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
          <div><label className={etiqueta}>Archivo Word (.docx) *</label><input key={claveInput} type="file" accept=".docx" onChange={(e) => setArchivo(e.target.files?.[0] || null)} className="w-full text-xs" /></div>
        </div>
        <div className="flex justify-end"><button onClick={subir} disabled={subiendo || !!errorCarga} className="px-4 py-2 rounded-lg text-sm bg-indigo-600 text-white font-medium disabled:opacity-60">{subiendo ? "Guardando…" : "Guardar plantilla"}</button></div>
      </div>
      <div className="bg-white border border-slate-200 rounded-xl overflow-x-auto">
        <table className="w-full text-sm">
          <thead><tr className="text-left text-xs text-slate-500 border-b border-slate-100"><th className="px-4 py-2 font-medium">Plantilla</th><th className="px-4 py-2 font-medium">Empresa</th><th className="px-4 py-2 font-medium">Datos que pide</th><th className="px-4 py-2 font-medium text-right">Acciones</th></tr></thead>
          <tbody>
            {cargando && <tr><td colSpan={4} className="px-4 py-6 text-center text-slate-400">Cargando plantillas...</td></tr>}
            {!cargando && !plantillas.length && !errorCarga && <tr><td colSpan={4} className="px-4 py-6 text-center text-slate-400">Todavía no hay plantillas. Sube la primera arriba.</td></tr>}
            {plantillas.map((p) => (
              <tr key={p.id} className="border-b border-slate-50 align-top">
                <td className="px-4 py-2 font-medium text-slate-700">{p.nombre}<div className="text-[11px] text-slate-400 font-normal">{p.archivo_nombre}</div></td>
                <td className="px-4 py-2 text-slate-600 whitespace-nowrap">{nombreEmpresa(p.empresa_id)}</td>
                <td className="px-4 py-2 text-[11px] text-slate-500 max-w-md">{(p.etiquetas || []).length ? (p.etiquetas || []).map(textoEtiqueta).join(", ") : "—"}</td>
                <td className="px-4 py-2 whitespace-nowrap text-right space-x-2">
                  <button onClick={() => setUsar(p)} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium">Generar contrato</button>
                  <button onClick={() => descargarOriginal(p)} className="text-xs text-slate-600 border border-slate-200 px-2.5 py-1.5 rounded-md">Descargar plantilla</button>
                  <button onClick={() => eliminar(p)} className="text-xs text-rose-600 border border-rose-200 px-2.5 py-1.5 rounded-md">Eliminar</button>
                </td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </div>
  );
}

// nombre(s) del/los proveedor(es) adjudicado(s) en una solicitud (según la cotización seleccionada por ítem)
function proveedoresAdjudicados(s, proveedores) {
  const nombres = [...new Set(s.items.map((it) => {
    if (!it.cotizaciones.length) return null;
    const idx = idxCotizacionActiva(it, s.tipo === "servicio");
    const cot = it.cotizaciones[idx];
    if (!cot) return null;
    return proveedores.find((p) => p.id === cot.proveedorId)?.nombre || cot.proveedorNombre || null;
  }).filter(Boolean))];
  return nombres.length ? nombres.join(", ") : "—";
}

// lista de proveedores distintos adjudicados en una solicitud, con id (si es del catálogo) y nombre
function proveedoresAdjudicadosDetalle(s, proveedores) {
  const vistos = new Set();
  const lista = [];
  s.items.forEach((it) => {
    if (!it.cotizaciones.length) return;
    const idx = idxCotizacionActiva(it, s.tipo === "servicio");
    const cot = it.cotizaciones[idx];
    if (!cot) return;
    // si el enlace de la cotización no aparece en el catálogo (dato viejo o solo nombre escrito), se busca por nombre: un mismo proveedor = una sola orden
    const prov = proveedores.find((p) => p.id === cot.proveedorId) || proveedores.find((p) => normNombreProv(p.nombre) === normNombreProv(cot.proveedorNombre));
    const clave = prov?.id || normNombreProv(cot.proveedorNombre) || "sin-proveedor";
    if (vistos.has(clave)) return;
    vistos.add(clave);
    lista.push({ proveedorId: prov?.id || null, proveedorNombre: prov?.nombre || cot.proveedorNombre || "Proveedor sin definir" });
  });
  return lista;
}

// Proveedores adjudicados que Compras aún NO confirmó: los que un solicitante escribió y siguen «por completar», o los que ni siquiera
// están en el catálogo (solo un nombre escrito). Mientras existan, la solicitud no puede avanzar a aprobación ni a orden.
function proveedoresSinConfirmar(solicitud, proveedores) {
  return proveedoresAdjudicadosDetalle(solicitud, proveedores)
    .filter((n) => { const prov = buscarProveedorDeOrden(n, proveedores); return !prov || prov.datosPendientes === "si"; })
    .map((n) => n.proveedorNombre);
}
const textoProveedoresSinConfirmar = (nombres) => `Aviso: los datos del proveedor ${nombres.join(", ")} aún no están confirmados por Compras. Puedes continuar, pero confírmalos en «Proveedores nuevos por completar» (Pendientes) o en Catálogo → Proveedores antes de enviar la orden.`;
// compara si dos referencias de proveedor (id o nombre libre) son la misma
// ítems adjudicados a un proveedor y su plan de pagos (cronograma), para anexarlo a la orden de ese proveedor.
// Toma el plan confirmado; si no, el plan que corresponde hoy (pago anticipado, el propio del proveedor o el sugerido).
function planEfectivoItem(solicitud, it, cot) {
  const sinIva = solicitud.tipo === "servicio";
  let plan = planInicialItem(solicitud, it, totalItemConAiu(it, sinIva));
  if (!planTieneValores(plan) && cot && planTieneValores(cot.pagos)) plan = { ...planPagosVacio(), ...cot.pagos };
  return plan;
}
function planesDePagoDeProveedor(solicitud, orden) {
  const sinIva = solicitud.tipo === "servicio";
  const filas = [];
  solicitud.items.forEach((it, i) => {
    if (!(it.cotizaciones || []).length) return;
    const cot = it.cotizaciones[idxCotizacionActiva(it, sinIva)];
    if (!cot || !mismoProveedor({ proveedorId: cot.proveedorId, proveedorNombre: cot.proveedorNombre }, orden)) return;
    const plan = planEfectivoItem(solicitud, it, cot);
    const tramos = tramosDePago(plan).filter((t) => parseFloat(t.valor) > 0);
    filas.push({ numero: i + 1, nombre: it.nombre, tramos, plan });
  });
  return filas;
}
function planesDePagoHtml(filas) {
  filas = filas.filter((f) => f.tramos.length);
  if (!filas.length) return "";
  return `<p><b>Plan de pagos:</b></p><ul>${filas.map((f) => `<li>${f.numero}. ${f.nombre}: ${f.tramos.map((t) => `${t.tipo} ${fmt(parseFloat(t.valor) || 0)}${t.fecha ? ` (${t.fecha})` : ""}`).join(" · ")}</li>`).join("")}</ul>`;
}
function PlanPagoAnexoProveedor({ solicitud, orden }) {
  const filas = planesDePagoDeProveedor(solicitud, orden);
  if (!filas.length) return null;
  const sinPlan = filas.filter((f) => !f.tramos.length);
  return (
    <div className={`text-[11px] rounded-md px-3 py-2 border ${sinPlan.length ? "text-amber-700 bg-amber-50 border-amber-200" : "text-slate-600 bg-slate-50 border-slate-200"}`}>
      <div className="font-medium mb-0.5">Plan de pagos anexo a este proveedor</div>
      {filas.map((f) => <div key={f.numero}>{f.numero}. {f.nombre}: {f.tramos.length ? f.tramos.map((t) => `${t.tipo} ${fmt(parseFloat(t.valor) || 0)}${t.fecha ? ` (${t.fecha})` : " (sin fecha)"}`).join(" · ") : "⚠ todavía sin plan de pagos — defínelo en «Plan de pagos por ítem»"}</div>)}
    </div>
  );
}
function normNombreProv(t) { return String(t || "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/\s+/g, " ").trim().toLowerCase(); }
function mismoProveedor(a, b) {
  if (a.proveedorId && b.proveedorId && a.proveedorId === b.proveedorId) return true;
  // mismo nombre = mismo proveedor, aunque el enlace al catálogo difiera o falte en una de las dos referencias
  const na = normNombreProv(a.proveedorNombre), nb = normNombreProv(b.proveedorNombre);
  if (na && nb) return na === nb;
  if (a.proveedorId || b.proveedorId) return a.proveedorId === b.proveedorId;
  return a.proveedorNombre === b.proveedorNombre;
}

// busca el proveedor real de una orden: primero por ID, y si no hay o no aparece, por nombre
// (sin distinguir mayúsculas/espacios) — cubre datos guardados antes de vincular por ID.
function buscarProveedorDeOrden(orden, proveedores) {
  if (orden.proveedorId) {
    const porId = proveedores.find((p) => p.id === orden.proveedorId);
    if (porId) return porId;
  }
  if (orden.proveedorNombre) {
    const nombreNorm = orden.proveedorNombre.trim().toLowerCase();
    return proveedores.find((p) => p.nombre.trim().toLowerCase() === nombreNorm);
  }
  return null;
}

// junta los hasta 2 correos registrados de un proveedor (email principal + adicional)
function correosDe(prov) {
  return [prov?.email, prov?.email2].map((e) => (e || "").trim()).filter(Boolean);
}

// true si ya existe una orden firmada para cada proveedor adjudicado de la solicitud
// etiqueta de estado a mostrar en listados: distingue "Recibida" dentro del paso de Recepción/Ejecución
function estadoMostrado(s) {
  if (s.status === "rechazada") return "Rechazada";
  if (s.status === "recepcion" && s.recepcion?.recibidoSatisfaccion) return "Recibida";
  return PASOS.find((p) => p.key === s.status)?.label || s.status;
}

// hay al menos una orden ya generada que espera la firma de Dirección Financiera (si todo lo generado ya está firmado y solo falta que
// Compras genere otras órdenes, no hay nada que firmar todavía)
function hayOrdenPendienteDeFirma(solicitud) {
  return (solicitud.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoOriginalUrl && !o.archivoFirmadoUrl);
}
function todasOrdenesFirmadas(solicitud, proveedores) {
  const necesarios = proveedoresAdjudicadosDetalle(solicitud, proveedores);
  const ordenes = solicitud.ocEnviada.ordenesProveedor || [];
  return necesarios.length > 0 && necesarios.every((n) => ordenes.some((o) => mismoProveedor(o, n) && o.archivoFirmadoUrl));
}

// true si la evaluación del proveedor (formato oficial, 14 criterios) ya está completa
function evaluacionCompleta(solicitud) {
  return evaluacionProveedorCompleta(solicitud.evaluacionProveedor);
}

// true si esta solicitud está esperando una acción del usuario actual, según su rol y el paso en que está
function requiereMiAccion(currentUser, s, proveedores) {
  if (["completada", "rechazada"].includes(s.status)) return false;
  switch (s.status) {
    case "aprobacion_director": return puedeAprobarDirector(currentUser, s) && !s.esperandoReenvio;
    case "cotizando": return puedeGestionarCotizaciones(currentUser) && (s.tipo !== "compra" || ["aprobada", "pendiente"].includes(s.revisionCompras?.estado));
    case "comparativo": return puedeGestionarCotizaciones(currentUser);
    case "aprobacion_financiera": return puedeAprobarFinanciera(currentUser);
    case "aprobacion_gerencia": return puedeAprobarGerencia(currentUser);
    case "orden": return puedeAprobarFinanciera(currentUser) && !todasOrdenesFirmadas(s, proveedores) && hayOrdenPendienteDeFirma(s);
    case "recepcion": return puedeGestionarCotizaciones(currentUser) && (!s.recepcion.recibidoSatisfaccion || !evaluacionCompleta(s));
    default: return false;
  }
}

// Filtros plegables: en el celular se ve solo un botón «Filtros» que despliega los campos; en computador se ven siempre, igual que antes.
function FiltrosPlegables({ activos, className = "", children }) {
  const [abierto, setAbierto] = useState(false);
  return (
    <>
      <button type="button" onClick={() => setAbierto((v) => !v)} className="md:hidden w-full flex items-center justify-between text-xs font-medium text-slate-600 bg-white border border-slate-200 rounded-lg px-3 py-2 no-print">
        <span>Filtros{activos ? " (activos)" : ""}</span><ChevronDown size={14} className={abierto ? "rotate-180" : ""} />
      </button>
      <div className={`${className} ${abierto ? "" : "max-md:hidden"}`}>{children}</div>
    </>
  );
}

// muestra primero «Cargando…» y, un instante después, la pantalla pesada: el aviso alcanza a verse mientras el navegador arma la lista
function CargaDiferida({ texto, children }) {
  const [listo, setListo] = useState(false);
  useEffect(() => { const t = setTimeout(() => setListo(true), 50); return () => clearTimeout(t); }, []);
  if (listo) return children;
  return (
    <div className="flex flex-col items-center justify-center gap-3 py-24 text-slate-500">
      <div className="h-7 w-7 rounded-full border-2 border-slate-300 border-t-indigo-500 animate-spin" />
      <div className="text-sm">{texto}</div>
    </div>
  );
}

// Muestra en la lista de Solicitudes el borrador guardado del usuario (hay uno por usuario; se arma en «Nueva solicitud»)
function BorradorEnLista({ currentUser, onContinuar }) {
  const [b, setB] = useState(null);
  const [confirmando, setConfirmando] = useState(false);
  const clave = `cap_borrador_solicitud_${currentUser.id}`;
  useEffect(() => {
    let vivo = true;
    let local = null; try { local = JSON.parse(localStorage.getItem(clave) || "null"); } catch {}
    if (local) setB(local);
    supabase.from("borradores_solicitud").select("datos, actualizado").eq("usuario_id", currentUser.id).maybeSingle().then(({ data, error }) => {
      if (!vivo || error || !data?.datos) return;
      setB({ ...data.datos, fecha: data.actualizado || data.datos.fecha });
    }, () => {});
    return () => { vivo = false; };
  }, []); // eslint-disable-line
  if (!b) return null;
  const items = Array.isArray(b.items) ? b.items.filter((i) => i.nombre || i.cantidad) : [];
  const descartar = () => {
    try { localStorage.removeItem(clave); } catch {}
    supabase.from("borradores_solicitud").delete().eq("usuario_id", currentUser.id).then(() => {}, () => {});
    setB(null);
  };
  return (
    <div className="border border-amber-300 bg-amber-50 rounded-lg px-3 py-2 text-sm flex flex-wrap items-center justify-between gap-2">
      <span className="text-amber-900">
        <b>Borrador sin enviar</b> · {b.tipo === "servicio" ? "Orden de servicio/trabajo" : "Solicitud de compra"} · {items.length} ítem(s)
        {b.objetivo ? <> · <i>{String(b.objetivo).slice(0, 60)}</i></> : null} · guardado el {fechaCortaRep(String(b.fecha || "").slice(0, 10))}
      </span>
      <span className="flex gap-2">
        <button onClick={onContinuar} className="bg-indigo-600 text-white px-3 py-1 rounded-md font-medium text-xs">Continuar borrador</button>
        {confirmando
          ? <button onClick={descartar} className="bg-rose-600 text-white px-3 py-1 rounded-md font-medium text-xs">Confirmar: descartar</button>
          : <button onClick={() => setConfirmando(true)} className="border border-amber-400 text-amber-900 px-3 py-1 rounded-md text-xs">Descartar</button>}
      </span>
    </div>
  );
}

function VistaSolicitudes({ solicitudes, areas, empresas, usuarios, proveedores, currentUser, onAbrir, onExportar, onEliminarSeleccionadas, onDuplicar, onNuevaSolicitud, titulo }) {
  const [fArea, setFArea] = useState("todas");
  const [fEmpresa, setFEmpresa] = useState("todas");
  const [fEstado, setFEstado] = useState("todos");
  const [fTipo, setFTipo] = useState("todos");
  const [fPrioridad, setFPrioridad] = useState("todas");
  const [fCreadoPor, setFCreadoPor] = useState("todos");
  const [fDesde, setFDesde] = useState("");
  const [fHasta, setFHasta] = useState("");
  const [busqueda, setBusqueda] = useState("");
  const [fOrden, setFOrden] = useState("normal");
  const [filtrosAbiertos, setFiltrosAbiertos] = useState(false); // celular: los filtros se muestran u ocultan con un botón

  const creadores = usuarios.filter((u) => solicitudes.some((s) => s.solicitanteId === u.id));
  const texto = busqueda.trim().toLowerCase();
  const filtradas = solicitudes.filter((s) =>
    (fArea === "todas" || s.areaId === fArea) &&
    (fEmpresa === "todas" || s.empresaId === fEmpresa) &&
    (fEstado === "todos" || s.status === fEstado) &&
    (fTipo === "todos" || s.tipo === fTipo) &&
    (fPrioridad === "todas" || (fPrioridad === "sin" ? !s.prioridad : s.prioridad === fPrioridad)) &&
    (fCreadoPor === "todos" || s.solicitanteId === fCreadoPor) &&
    (!fDesde || s.fechaCreacion >= fDesde) &&
    (!fHasta || s.fechaCreacion <= fHasta) &&
    (!texto ||
      s.folio.toLowerCase().includes(texto) ||
      (s.objetivo || "").toLowerCase().includes(texto) ||
      s.items.some((it) => it.nombre.toLowerCase().includes(texto)) ||
      proveedoresAdjudicados(s, proveedores).toLowerCase().includes(texto))
  );
  const ordenadas = fOrden === "demoradas" ? [...filtradas].sort((a, b) => diasTranscurridos(b) - diasTranscurridos(a)) : filtradas;
  const hayFiltros = fArea !== "todas" || fEmpresa !== "todas" || fEstado !== "todos" || fTipo !== "todos" || fCreadoPor !== "todos" || fDesde || fHasta || busqueda || fOrden !== "normal";
  const limpiarFiltros = () => { setFArea("todas"); setFEmpresa("todas"); setFEstado("todos"); setFTipo("todos"); setFCreadoPor("todos"); setFDesde(""); setFHasta(""); setBusqueda(""); setFOrden("normal"); };

  const exportarExcel = () => {
    const filas = ordenadas.map((s) => {
      const area = areas.find((a) => a.id === s.areaId);
      const empresa = empresas.find((e) => e.id === s.empresaId);
      const solicitante = usuarios.find((u) => u.id === s.solicitanteId);
      const paso = PASOS.find((p) => p.key === s.status);
      return {
        "Consecutivo": s.folio,
        "Tipo": s.tipo === "compra" ? "Solicitud de compra" : "Orden de servicio/trabajo",
        "Área": area?.nombre || "",
        "Empresa": empresa?.nombre || "",
        "Solicitante": solicitante?.nombre || "",
        "Fecha de registro": s.fechaCreacion,
        "Fecha estimada": s.fechaEstimada || "",
        "Objetivo": s.objetivo,
        "Justificación": s.justificacion,
        "Proveedor adjudicado": proveedoresAdjudicados(s, proveedores),
        "Total (IVA incl.)": totalSolicitud(s),
        "Orden enviada al proveedor": ordenEnviadaAlProveedor(s) ? "Sí" : "No",
        "Comentarios": comentariosDeOrden(s),
        "Estado": s.status === "rechazada" ? "Rechazada" : (paso?.label || s.status),
      };
    });
    const hoja = XLSX.utils.json_to_sheet(filas);
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Solicitudes");
    XLSX.writeFile(libro, `solicitudes_${hoy()}.xlsx`);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-between">
        <h2 className="text-lg font-semibold text-slate-800">{titulo}</h2>
        <button onClick={exportarExcel} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><FileText size={13} /> Descargar Excel</button>
      </div>
      {onNuevaSolicitud && <BorradorEnLista currentUser={currentUser} onContinuar={onNuevaSolicitud} />}
      <div className="bg-white rounded-xl border border-slate-200 px-4 py-3 flex flex-col gap-2">
        <div className="flex flex-wrap gap-3 items-end">
        <div className="flex-1 min-w-[220px]">
          <label className="text-[11px] font-medium text-slate-500">Buscar</label>
          <div className="relative mt-1">
            <input value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Consecutivo, objetivo, ítem o proveedor..." className="w-full border border-slate-200 rounded-lg pl-3 pr-8 py-1.5 text-sm" />
            {busqueda && <button onClick={() => setBusqueda("")} className="absolute right-2 top-1/2 -translate-y-1/2 text-slate-400 hover:text-slate-600 text-xs">✕</button>}
          </div>
        </div>
        <button type="button" onClick={() => setFiltrosAbiertos((v) => !v)} className="md:hidden w-full flex items-center justify-between text-xs font-medium text-slate-600 border border-slate-200 rounded-lg px-3 py-2">
          <span>Filtros{hayFiltros ? " (activos)" : ""}</span><ChevronDown size={14} className={filtrosAbiertos ? "rotate-180" : ""} />
        </button>
        <div className={filtrosAbiertos ? "contents" : "max-md:hidden md:contents"}>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Creado por</label>
          <select value={fCreadoPor} onChange={(e) => setFCreadoPor(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todos">Todos</option>{creadores.map((u) => <option key={u.id} value={u.id}>{u.nombre}</option>)}</select>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Área</label>
          <select value={fArea} onChange={(e) => setFArea(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todas">Todas</option>{areas.map((a) => <option key={a.id} value={a.id}>{a.nombre}</option>)}</select>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Empresa</label>
          <select value={fEmpresa} onChange={(e) => setFEmpresa(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todas">Todas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Estado</label>
          <select value={fEstado} onChange={(e) => setFEstado(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todos">Todos</option>{PASOS_ACTIVOS.map((p) => <option key={p.key} value={p.key}>{p.label}</option>)}<option value="rechazada">Rechazada</option></select>
        </div>
        </div>
        <div className="flex flex-wrap gap-3 items-end">
        <div>
          <label className="text-[11px] font-medium text-slate-500">Tipo</label>
          <select value={fTipo} onChange={(e) => setFTipo(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todos">Todos</option><option value="compra">Solicitud de compra</option><option value="servicio">Orden de servicio/trabajo</option></select>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Prioridad</label>
          <select value={fPrioridad} onChange={(e) => setFPrioridad(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="todas">Todas</option><option value="Alto">Alto</option><option value="Medio">Medio</option><option value="Bajo">Bajo</option><option value="sin">Sin prioridad</option></select>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Fecha de registro</label>
          <div className="flex items-center gap-1.5 mt-1 flex-nowrap">
            <span className="text-[11px] text-slate-400">desde</span>
            <input type="date" value={fDesde} onChange={(e) => setFDesde(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
            <span className="text-[11px] text-slate-400">hasta</span>
            <input type="date" value={fHasta} onChange={(e) => setFHasta(e.target.value)} className="border border-slate-200 rounded-lg px-2 py-1.5 text-sm" />
          </div>
        </div>
        <div>
          <label className="text-[11px] font-medium text-slate-500">Ordenar por</label>
          <select value={fOrden} onChange={(e) => setFOrden(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm"><option value="normal">Más recientes primero</option><option value="demoradas">Más demoradas primero</option></select>
        </div>
        {hayFiltros && <button onClick={limpiarFiltros} className="text-xs text-slate-500 underline mb-1.5">Limpiar filtros</button>}
        </div>
        <div className="text-xs text-slate-400 ml-auto mb-1.5">{filtradas.length} de {solicitudes.length} solicitudes</div>
        </div>
      </div>
      <ListaSolicitudes solicitudes={ordenadas} areas={areas} empresas={empresas} proveedores={proveedores} currentUser={currentUser} onAbrir={onAbrir} onExportar={onExportar} onEliminarSeleccionadas={onEliminarSeleccionadas} onDuplicar={onDuplicar} />
    </div>
  );
}

// la orden ya salió hacia el proveedor cuando la solicitud llegó (o pasó) por el paso "enviada al proveedor"
const ordenEnviadaAlProveedor = (s) => ["oc_enviada", "recepcion", "completada"].includes(s.status) || (s.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoFirmadoUrl && o.enviadaEn);
// comentario de la orden = lo que se registra en "En caso de variaciones en la OC/OT/OS inicial" (Recepción)
const comentariosDeOrden = (s) => (s.recepcion?.variacionesOT || "").trim();
function ListaSolicitudes({ solicitudes, areas, empresas, proveedores, currentUser, onAbrir, onExportar, onEliminarSeleccionadas, onDuplicar }) {
  const [enviandoId, setEnviandoId] = useState(null);
  const [seleccionadas, setSeleccionadas] = useState([]);
  const [porPagina, setPorPagina] = useState(25);
  const [paginaActual, setPaginaActual] = useState(1);
  const esAdmin = currentUser?.rol === "Administrador" || !!currentUser?.puedeBorrarSolicitudes;
  const hayCasillas = esAdmin || !!onDuplicar; // casillas para elegir una solicitud (Administrador: borrar; todos: duplicar)

  // paginaSegura ya se encarga de que nunca quede "atascado" en una página que dejó de existir
  // (ej. si el filtro reduce la lista) — no hace falta un efecto aparte que reinicie el estado.

  const totalPaginas = Math.max(1, Math.ceil(solicitudes.length / porPagina));
  const paginaSegura = Math.min(paginaActual, totalPaginas);
  const desde = (paginaSegura - 1) * porPagina;
  const solicitudesPagina = solicitudes.slice(desde, desde + porPagina);

  const alternar = (id) => setSeleccionadas((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  const todasSeleccionadas = solicitudes.length > 0 && seleccionadas.length === solicitudes.length;
  const alternarTodas = () => setSeleccionadas(todasSeleccionadas ? [] : solicitudes.map((s) => s.id));

  const eliminarSeleccion = () => {
    if (!seleccionadas.length) return;
    if (!window.confirm(`¿Eliminar ${seleccionadas.length} solicitud(es) por completo? Esta acción no se puede deshacer.`)) return;
    onEliminarSeleccionadas(seleccionadas);
    setSeleccionadas([]);
  };

  const reenviarTodas = async (e, s, empresa) => {
    e.stopPropagation();
    const ordenesFirmadas = (s.ocEnviada?.ordenesProveedor || []).filter((o) => o.archivoFirmadoUrl);
    if (!ordenesFirmadas.length) return;
    setEnviandoId(s.id);
    let enviados = 0, sinCorreo = 0;
    for (const orden of ordenesFirmadas) {
      const prov = buscarProveedorDeOrden(orden, proveedores);
      if (!correosDe(prov).length) { sinCorreo++; continue; }
      const url = await obtenerUrlFirmada(orden.archivoFirmadoUrl, 604800);
      if (url) {
        await enviarCorreo(
          correosDe(prov),
          `Reenvío — Solicitud de compra / orden de servicio ${s.folio}`,
          `<p>Hola ${prov.nombre},</p><p>Te reenviamos el enlace de la solicitud de compra / orden de servicio <b>${s.folio}</b> a nombre de ${empresa?.nombre || ""}.</p><p><a href="${url}">Ver / descargar la orden firmada</a></p><p>Este enlace estará disponible por 7 días.</p>`
        );
        enviados++;
      }
    }
    setEnviandoId(null);
    alert(`${enviados} correo(s) reenviado(s) al proveedor.${sinCorreo ? ` ${sinCorreo} proveedor(es) sin correo registrado — entra a la solicitud para revisarlo.` : ""}`);
  };

  return (
    <div className="space-y-2">
      {hayCasillas && seleccionadas.length > 0 && (() => {
        const unica = seleccionadas.length === 1 ? solicitudes.find((x) => x.id === seleccionadas[0]) : null;
        const puedeDup = !!onDuplicar && unica && puedeDuplicarSolicitud(unica, currentUser);
        return (
          <div className="flex items-center justify-between gap-3 flex-wrap bg-indigo-50 border border-indigo-200 rounded-lg px-4 py-2">
            <span className="text-sm text-indigo-800">{seleccionadas.length} solicitud(es) seleccionada(s){onDuplicar && seleccionadas.length > 1 ? " — para duplicar, elige solo una" : ""}</span>
            <div className="flex items-center gap-2">
              {puedeDup && <button onClick={() => onDuplicar(unica)} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Copy size={13} /> Duplicar esta solicitud</button>}
              {esAdmin && <button onClick={eliminarSeleccion} className="text-xs bg-rose-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Trash2 size={13} /> Eliminar seleccionadas</button>}
            </div>
          </div>
        );
      })()}
    <div className="bg-white rounded-xl border border-slate-200 overflow-auto max-h-[70vh]">
      <table className="w-full text-sm">
        <thead className="bg-slate-50 text-slate-500 sticky top-0 z-10"><tr>
          {hayCasillas && <th className="px-4 py-2 w-8">{esAdmin && <input type="checkbox" checked={todasSeleccionadas} onChange={alternarTodas} />}</th>}
          <th className="text-left px-4 py-2 font-medium">Consecutivo</th><th className="text-left px-4 py-2 font-medium">Tipo</th><th className="text-left px-4 py-2 font-medium">Estado</th><th className="text-left px-4 py-2 font-medium">Prioridad</th><th className="text-left px-4 py-2 font-medium">Objetivo</th><th className="text-left px-4 py-2 font-medium">Área</th><th className="text-left px-4 py-2 font-medium">Lead Time</th><th className="text-left px-4 py-2 font-medium">Empresa</th><th className="text-left px-4 py-2 font-medium">Fecha de registro</th><th className="text-left px-4 py-2 font-medium">Proveedor adjudicado</th><th className="text-right px-4 py-2 font-medium">Total (IVA incl.)</th><th className="text-center px-4 py-2 font-medium">Orden enviada al proveedor</th><th className="text-left px-4 py-2 font-medium">Comentarios</th><th colSpan={3 + (onDuplicar ? 1 : 0)} className="text-center px-4 py-2 font-medium">Acciones</th></tr></thead>
        <tbody>{solicitudesPagina.map((s) => { const area = areas.find((a) => a.id === s.areaId), empresa = empresas.find((e) => e.id === s.empresaId), paso = PASOS.find((p) => p.key === s.status);
          const puedeReenviar = currentUser && puedeGestionarCotizaciones(currentUser) && (s.ocEnviada?.ordenesProveedor || []).some((o) => o.archivoFirmadoUrl);
          return (<tr key={s.id} className={`border-t border-slate-100 hover:bg-slate-50 cursor-pointer ${seleccionadas.includes(s.id) ? "bg-rose-50/40" : ""}`} onClick={() => onAbrir(s.id)}>
            {hayCasillas && <td className="px-4 py-2.5" onClick={(e) => e.stopPropagation()}>{(esAdmin || puedeDuplicarSolicitud(s, currentUser)) && <input type="checkbox" checked={seleccionadas.includes(s.id)} onChange={() => alternar(s.id)} />}</td>}
            <td className="px-4 py-2.5 font-medium text-slate-700">{s.folio}</td>
            <td className="px-4 py-2.5"><Badge tone={s.tipo === "compra" ? "blue" : "amber"}>{s.tipo === "compra" ? "Compra" : "Servicio"}</Badge></td>
            <td className="px-4 py-2.5"><Badge tone={s.status === "completada" ? "green" : s.status === "rechazada" ? "red" : (s.status === "recepcion" && s.recepcion?.recibidoSatisfaccion) ? "blue" : "slate"}>{estadoMostrado(s)}</Badge></td>
            <td className="px-4 py-2.5">{s.prioridad ? <Badge tone={s.prioridad === "Alto" ? "red" : s.prioridad === "Medio" ? "amber" : "slate"}>{s.prioridad}</Badge> : <span className="text-slate-300 text-xs">—</span>}</td>
            <td className="px-4 py-2.5 text-slate-600 min-w-[300px] max-w-[380px]" title={s.objetivo}><div className="line-clamp-3 break-words text-[11px] leading-tight">{s.objetivo}</div></td>
            <td className="px-4 py-2.5 text-slate-600 max-w-[150px] truncate" title={area?.nombre}>{area?.nombre}</td>
            <td className="px-4 py-2.5"><Badge tone={toneDemora(s)}>{diasTranscurridos(s)} día{diasTranscurridos(s) === 1 ? "" : "s"}</Badge></td>
            <td className="px-4 py-2.5 text-slate-600 max-w-[130px] truncate" title={empresa?.nombre}>{empresa?.nombre}</td>
            <td className="px-4 py-2.5 text-slate-600 whitespace-nowrap">{s.fechaCreacion}</td>
            <td className="px-4 py-2.5 text-slate-600 max-w-[160px] truncate" title={proveedoresAdjudicados(s, proveedores)}>{proveedoresAdjudicados(s, proveedores)}</td>
            <td className="px-4 py-2.5 text-right text-slate-600">{fmt(totalSolicitud(s))}</td>
            <td className="px-4 py-2.5 text-center">{ordenEnviadaAlProveedor(s) ? <Badge tone="green">Sí</Badge> : <Badge tone="slate">No</Badge>}</td>
            <td className="px-4 py-2.5 text-slate-600 max-w-[220px] truncate" title={comentariosDeOrden(s)}>{comentariosDeOrden(s) || <span className="text-slate-300 text-xs">—</span>}</td>
            <td className="px-4 py-2.5 text-right">{puedeReenviar && <button title="Reenviar orden firmada al proveedor" disabled={enviandoId === s.id} onClick={(e) => reenviarTodas(e, s, empresa)} className="text-slate-400 hover:text-indigo-600 p-1 disabled:opacity-40"><Send size={15} /></button>}</td>
            {onDuplicar && <td className="px-4 py-2.5 text-right">{puedeDuplicarSolicitud(s, currentUser) && <button title="Duplicar esta solicitud" onClick={(e) => { e.stopPropagation(); onDuplicar(s); }} className="text-slate-400 hover:text-indigo-600 p-1"><Copy size={15} /></button>}</td>}
            <td className="px-4 py-2.5 text-right"><button title="Exportar a PDF" onClick={(e) => { e.stopPropagation(); onExportar(s); }} className="text-slate-400 hover:text-indigo-600 p-1"><FileText size={15} /></button></td>
            <td className="px-4 py-2.5 text-right"><ChevronRight size={15} className="text-slate-300" /></td></tr>); })}</tbody>
      </table>
    </div>
    {solicitudes.length > 0 && (
      <div className="flex items-center justify-end gap-4 text-xs text-slate-500 px-1">
        <div className="flex items-center gap-1.5">
          <span>Filas por página:</span>
          <select value={porPagina} onChange={(e) => { setPorPagina(Number(e.target.value)); setPaginaActual(1); }} className="border border-slate-200 rounded-md px-1.5 py-1 text-xs">
            {[10, 25, 50, 100].map((n) => <option key={n} value={n}>{n}</option>)}
          </select>
        </div>
        <span>{desde + 1}–{Math.min(desde + porPagina, solicitudes.length)} de {solicitudes.length}</span>
        <div className="flex items-center gap-1">
          <button onClick={() => setPaginaActual((p) => Math.max(1, p - 1))} disabled={paginaSegura <= 1} className="p-1 rounded disabled:opacity-30 text-slate-500 hover:bg-slate-100"><ChevronRight size={15} className="rotate-180" /></button>
          <button onClick={() => setPaginaActual((p) => Math.min(totalPaginas, p + 1))} disabled={paginaSegura >= totalPaginas} className="p-1 rounded disabled:opacity-30 text-slate-500 hover:bg-slate-100"><ChevronRight size={15} /></button>
        </div>
      </div>
    )}
    </div>
  );
}

/* ---------------------------------------------------------
   LOGOS DE EMPRESAS
--------------------------------------------------------- */
function EmpresasLogos({ empresas, onGuardar }) {
  const cargarLogo = async (empresa, file) => {
    if (!archivoDentroDelLimite(file)) { alert(`El archivo pesa más de ${TAMANO_MAXIMO_MB} MB. Sube uno más liviano.`); return; }
    const url = await subirArchivoPublico(file, "logos");
    if (url) onGuardar({ ...empresa, logoUrl: url });
  };
  return (
    <div className="bg-white rounded-xl border border-slate-200 p-5">
      <div className="font-medium text-slate-700 mb-3 flex items-center gap-2"><Building2 size={16} /> Logos por empresa</div>
      <div className="text-xs text-slate-400 mb-3">El logo se toma automáticamente según la empresa seleccionada en cada solicitud (se usa en el documento de la orden y en el encabezado).</div>
      <div className="grid grid-cols-1 md:grid-cols-2 gap-3">
        {empresas.map((e) => (
          <div key={e.id} className="border border-slate-200 rounded-lg p-3 flex items-center gap-3">
            <div className="w-16 h-16 border border-dashed border-slate-300 rounded-lg flex items-center justify-center overflow-hidden bg-slate-50 shrink-0">
              {e.logoUrl ? <img src={e.logoUrl} alt={e.nombre} className="max-w-full max-h-full object-contain" /> : <Building2 size={20} className="text-slate-300" />}
            </div>
            <div className="flex-1">
              <div className="text-sm font-medium text-slate-700">{e.nombre}</div>
              <label className="text-[11px] text-indigo-600 font-medium cursor-pointer inline-flex items-center gap-1 mt-1"><Camera size={11} /> {e.logoUrl ? "Cambiar logo" : "Subir logo"}
                <input type="file" accept="image/*" className="hidden" onChange={(ev) => ev.target.files[0] && cargarLogo(e, ev.target.files[0])} />
              </label>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

/* ---------------------------------------------------------
   AYUDA PARA ASIGNAR DIRECTORES (Catálogo → Áreas)
   Responde a "¿por qué no veo a esta persona en la lista de directores?": muestra cuántas personas hay con cada rol que
   puede dirigir un área y deja buscar a cualquiera para ver su rol y si puede ser director.
--------------------------------------------------------- */
function AyudaDirectores({ usuarios }) {
  const [q, setQ] = useState("");
  const sinTildes = (t) => String(t ?? "").normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
  const GRUPOS = [
    { titulo: "Directores de área", roles: ["Director de Área", "Jefe de Área y Director"], crear: "Director de Área" },
    { titulo: "Dirección Financiera", roles: ["Dirección Financiera"], crear: "Dirección Financiera" },
    { titulo: "Gerencia (gerente general)", roles: ["Gerencia"], crear: "Gerencia" },
  ];
  const resumen = GRUPOS.map((g) => ({ ...g, personas: usuarios.filter((u) => g.roles.includes(u.rol)) }));
  const buscado = sinTildes(q);
  const encontrados = buscado.length >= 2 ? usuarios.filter((u) => sinTildes(u.nombre).includes(buscado) || sinTildes(u.email).includes(buscado)).slice(0, 6) : [];
  return (
    <div className="mt-2 pt-2 border-t border-slate-200 space-y-1.5">
      <div className="text-slate-500">Personas que se pueden asignar como director responsable:</div>
      <div className="flex flex-wrap gap-x-4 gap-y-0.5">
        {resumen.map((g) => (
          <span key={g.titulo} className={g.personas.length ? "text-slate-600" : "text-amber-600"}>
            <b>{g.titulo}:</b> {g.personas.length ? g.personas.map((u) => u.nombre).join(", ") : "ninguna"}
          </span>
        ))}
      </div>
      {resumen.filter((g) => !g.personas.length).map((g) => (
        <div key={g.titulo} className="text-amber-600">
          No hay ningún usuario con rol «{g.crear}», por eso nadie de {g.titulo.toLowerCase()} aparece en la lista. Entra a <b>Usuarios y roles</b>, edita a esa persona y cámbiale el rol a «{g.crear}».
        </div>
      ))}
      <div className="flex items-center gap-2">
        <span className="text-slate-500 shrink-0">¿No ves a alguien? Búscalo:</span>
        <input value={q} onChange={(e) => setQ(e.target.value)} placeholder="nombre o correo" className="border border-slate-200 rounded-md px-2 py-1 text-xs w-48 bg-white" />
      </div>
      {buscado.length >= 2 && !encontrados.length && (
        <div className="text-amber-600">No hay ningún usuario con ese nombre o correo. Primero tiene que existir en <b>Usuarios y roles</b> (créalo ahí o impórtalo desde Excel).</div>
      )}
      {encontrados.map((u) => {
        const puede = ROLES_ASIGNABLES_DIRECTOR.includes(u.rol);
        return (
          <div key={u.id} className="flex flex-wrap items-center gap-2">
            <b className="text-slate-700">{u.nombre}</b><span className="text-slate-400">{u.email}</span>
            <Badge tone={puede ? "green" : "amber"}>Rol: {u.rol}</Badge>
            {puede
              ? <span className="text-emerald-600">Sí puede ser director: ya aparece en la lista.</span>
              : <span className="text-amber-600">No aparece porque su rol no puede dirigir un área. En <b>Usuarios y roles</b> cámbiale el rol a Director de Área, Dirección Financiera o Gerencia.</span>}
          </div>
        );
      })}
    </div>
  );
}

/* ---------------------------------------------------------
   ACTUALIZAR ÁREAS DESDE EXCEL (solo Administrador)
   Exporta las áreas con su director y presupuesto actuales; se editan en Excel y se vuelve a subir el archivo: antes de
   guardar nada se ve qué cambiaría en cada fila, y al confirmar se actualiza todo de una vez (una sola recarga).
--------------------------------------------------------- */
function ActualizarAreas({ areas, usuarios, guardarAreasLote }) {
  const { mostrar: mostrarToast } = useToast();
  const [filas, setFilas] = useState(null);
  const [archivo, setArchivo] = useState("");
  const [error, setError] = useState("");
  const [leyendo, setLeyendo] = useState(false);
  const [aplicando, setAplicando] = useState(false);
  const [resultado, setResultado] = useState(null); // { ok, fallos: [{ nombre, mensaje }] }

  const exportar = () => {
    const libro = XLSX.utils.book_new();
    const hojaAreas = XLSX.utils.aoa_to_sheet(filasExportarAreas(areas, usuarios));
    hojaAreas["!cols"] = [{ wch: 34 }, { wch: 20 }, { wch: 30 }];
    // el presupuesto como número con separador de miles (se ve 100,000,000 pero sigue siendo un número)
    areas.forEach((_, i) => { const celda = hojaAreas[XLSX.utils.encode_cell({ r: i + 1, c: 1 })]; if (celda) celda.z = "#,##0"; });
    const hojaDir = XLSX.utils.aoa_to_sheet(filasDirectoresValidos(areas, usuarios, ROLES_ASIGNABLES_DIRECTOR));
    hojaDir["!cols"] = [{ wch: 30 }, { wch: 34 }, { wch: 24 }, { wch: 40 }];
    const hojaAyuda = XLSX.utils.aoa_to_sheet(filasInstruccionesAreas);
    hojaAyuda["!cols"] = [{ wch: 130 }];
    XLSX.utils.book_append_sheet(libro, hojaAreas, "Áreas");
    XLSX.utils.book_append_sheet(libro, hojaDir, "Directores válidos");
    XLSX.utils.book_append_sheet(libro, hojaAyuda, "Cómo actualizar");
    XLSX.writeFile(libro, `Areas_${hoy()}.xlsx`);
  };

  const leerArchivo = async (file) => {
    setLeyendo(true); setError(""); setFilas(null); setResultado(null); setArchivo(file.name);
    try {
      const buffer = await file.arrayBuffer();
      let crudas;
      if (/\.csv$/i.test(file.name)) {
        const bytes = new Uint8Array(buffer);
        let texto;
        try { texto = new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch { texto = new TextDecoder("windows-1252").decode(bytes); }
        crudas = Papa.parse(texto.replace(/^\uFEFF/, ""), { header: true, skipEmptyLines: true }).data;
      } else {
        const libro = XLSX.read(buffer, { type: "array" });
        // si es el archivo exportado, la hoja se llama "Áreas"; si no, se toma la primera
        const nombreHoja = libro.SheetNames.find((n) => n.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase() === "areas") || libro.SheetNames[0];
        crudas = XLSX.utils.sheet_to_json(libro.Sheets[nombreHoja], { defval: "", raw: false });
      }
      crudas = crudas.filter((f) => Object.values(f).some((v) => String(v ?? "").trim() !== ""));
      if (!crudas.length) { setError("El archivo no trae filas con datos."); setLeyendo(false); return; }
      setFilas(validarAreas(crudas, { areas, usuarios, roles: ROLES_ASIGNABLES_DIRECTOR }));
    } catch (e) {
      console.error("Error leyendo el archivo de áreas:", e);
      setError("No se pudo leer el archivo. Usa el Excel que exportaste aquí (o un CSV con las mismas columnas).");
    }
    setLeyendo(false);
  };

  const aplicables = (filas || []).filter((f) => f.estado === "actualiza");
  const conError = (filas || []).filter((f) => f.estado === "error").length;
  const sinCambios = (filas || []).filter((f) => f.estado === "sin_cambios").length;

  const aplicar = async () => {
    if (!aplicables.length || aplicando) return;
    if (!confirm(`Se van a actualizar ${aplicables.length} área(s). ¿Continuar?`)) return;
    setAplicando(true);
    const res = await guardarAreasLote(registrosParaGuardarAreas(filas));
    setAplicando(false); setFilas(null);
    const fallos = res.filter((r) => r.error).map((r) => ({ nombre: r.registro.nombre, mensaje: r.error.message }));
    setResultado({ ok: res.length - fallos.length, fallos });
    mostrarToast(fallos.length ? `${res.length - fallos.length} de ${res.length} áreas actualizadas — revisa las que fallaron` : `${res.length} área(s) actualizada(s)`, fallos.length ? "alerta" : "ok", { duracion: 7000 });
  };

  return (
    <SeccionColapsable icono={UploadIcon} titulo="Actualizar directores y presupuestos desde Excel" defaultAbierto={false}
      descripcion="Exporta las áreas tal como están, cambia en Excel lo que necesites y vuelve a subir el archivo: se actualiza todo de una vez.">
      <div className="text-xs text-slate-500 space-y-1">
        <div><b>1.</b> Exporta: baja el Excel con cada área, su director y su presupuesto actuales (más una hoja con los directores que puedes asignar).</div>
        <div><b>2.</b> Edita en Excel solo la columna <b>Director responsable</b> (y el presupuesto si lo necesitas). Celda vacía = no cambia; escribe <b>QUITAR</b> para dejar un área sin director.</div>
        <div><b>3.</b> Súbelo: verás qué cambiaría en cada área <b>antes de guardar nada</b>.</div>
      </div>
      <div className="flex flex-wrap items-center gap-2">
        <button onClick={exportar} className="flex items-center gap-1.5 text-xs border border-slate-200 rounded-md px-2.5 py-1.5 text-slate-600 hover:border-indigo-400 hover:text-indigo-600"><FileText size={13} /> Exportar áreas a Excel</button>
        <label className={`flex items-center gap-1.5 text-xs rounded-md px-2.5 py-1.5 font-medium cursor-pointer ${aplicando ? "bg-slate-200 text-slate-400" : "bg-indigo-600 text-white"}`}>
          <UploadIcon size={13} /> {leyendo ? "Leyendo..." : "Subir archivo modificado"}
          <input type="file" accept=".xlsx,.xls,.csv" className="hidden" disabled={leyendo || aplicando} onChange={(e) => { const f = e.target.files[0]; e.target.value = ""; if (f) leerArchivo(f); }} />
        </label>
        {archivo && <span className="text-[11px] text-slate-400">{archivo}</span>}
      </div>
      {error && <div className="text-xs text-rose-600">{error}</div>}

      {filas && (
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <Badge tone="green">{aplicables.length} con cambios</Badge>
            <Badge tone="slate">{sinCambios} sin cambios</Badge>
            <Badge tone={conError ? "red" : "slate"}>{conError} con error</Badge>
            {conError > 0 && <span className="text-slate-400">Las filas con error no se guardan: corrígelas en el archivo y vuelve a subirlo.</span>}
          </div>
          <div className="overflow-auto max-h-80 border border-slate-200 rounded-lg">
            <table className="w-full text-[11px]">
              <thead className="bg-slate-50 text-slate-500 sticky top-0"><tr>
                {["Fila", "Estado", "Área", "Qué cambia / observaciones"].map((h) => <th key={h} className="text-left px-2 py-1.5 font-medium whitespace-nowrap">{h}</th>)}
              </tr></thead>
              <tbody>{filas.map((f) => (
                <tr key={f.fila} className={`border-t border-slate-100 ${f.estado === "error" ? "bg-rose-50/60" : ""}`}>
                  <td className="px-2 py-1 text-slate-400">{f.fila}</td>
                  <td className="px-2 py-1">{f.estado === "error" ? <Badge tone="red">Error</Badge> : f.estado === "actualiza" ? <Badge tone="green">Cambia</Badge> : <Badge tone="slate">Sin cambios</Badge>}</td>
                  <td className="px-2 py-1 text-slate-700 whitespace-nowrap">{f.area?.nombre || f.nombre || "—"}</td>
                  <td className="px-2 py-1">{f.errores.length ? <span className="text-rose-600">{f.errores.join(" · ")}</span> : f.cambios.length ? <span className="text-slate-600">{f.cambios.join(" · ")}</span> : <span className="text-slate-300">—</span>}</td>
                </tr>
              ))}</tbody>
            </table>
          </div>
          <button onClick={aplicar} disabled={!aplicables.length || aplicando} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">
            {aplicando ? "Guardando..." : `Aplicar ${aplicables.length} cambio(s)`}
          </button>
        </div>
      )}

      {resultado && (
        <div className="space-y-1.5">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <Badge tone="green">{resultado.ok} actualizada(s)</Badge>
            <Badge tone={resultado.fallos.length ? "red" : "slate"}>{resultado.fallos.length} fallaron</Badge>
          </div>
          {resultado.fallos.length > 0 && (
            <div className="border border-rose-200 bg-rose-50/50 rounded-lg p-2 space-y-0.5 max-h-40 overflow-auto">
              {resultado.fallos.map((r) => <div key={r.nombre} className="text-[11px] text-rose-700"><b>{r.nombre}</b> — {r.mensaje}</div>)}
            </div>
          )}
        </div>
      )}
    </SeccionColapsable>
  );
}

/* ---------------------------------------------------------
   IMPORTAR EMPLEADOS (solo Administrador)
   A partir de un Excel o CSV crea, de una sola vez, el acceso de cada persona (con su DOCUMENTO como contraseña
   inicial) y su perfil, ya vinculados. Antes de crear nada se muestra una vista previa con lo que está bien y lo
   que no. Lo que toca Supabase Authentication lo hace la Edge Function "importar-empleados".
--------------------------------------------------------- */
function ImportarEmpleados({ areas, usuarios, onTerminar }) {
  const { mostrar: mostrarToast } = useToast();
  const [filas, setFilas] = useState(null);       // filas ya validadas, a la espera de confirmar
  const [archivo, setArchivo] = useState("");
  const [error, setError] = useState("");
  const [leyendo, setLeyendo] = useState(false);
  const [progreso, setProgreso] = useState(null); // { hechos, total } mientras se importa
  const [resultados, setResultados] = useState(null);

  const descargarPlantilla = () => {
    const ejemploArea = areas[0]?.nombre || "Producción";
    const hoja = XLSX.utils.aoa_to_sheet([
      COLUMNAS_EMPLEADOS,
      ["Ana María Pérez Gómez", "1017234567", "ana.perez@empresa.com", "Analista de compras", ejemploArea, "Solicitante", ""],
      ["Carlos Ruiz Londoño", "71234567", "carlos.ruiz@empresa.com", "Director de operaciones", ejemploArea, "Director de Área", areas[1]?.nombre || ""],
    ]);
    hoja["!cols"] = [{ wch: 28 }, { wch: 14 }, { wch: 30 }, { wch: 26 }, { wch: 22 }, { wch: 22 }, { wch: 30 }];
    const ayuda = XLSX.utils.aoa_to_sheet([
      ["Cómo llenarla"],
      ["• Una fila por persona. Nombre, Documento y Correo son obligatorios."],
      ["• El Documento (sin puntos ni espacios) será la contraseña inicial: mínimo 6 caracteres."],
      ["• Área y Rol: copia el nombre tal cual aparece abajo. Si el Rol va vacío, la persona queda como Solicitante."],
      ["• Directores: ponles Rol = Director de Área. Después, en Catálogo → Áreas, asigna a cada área su director responsable (es quien aprueba)."],
      ["• Áreas adicionales: solo se usa para áreas que aún no tienen un director asignado en Catálogo → Áreas."],
      ["• Si el correo ya está en el sistema, se actualizan sus datos (no se cambia su contraseña ni su rol si dejas el Rol vacío)."],
      [],
      ["Áreas válidas"], ...areas.map((a) => [a.nombre]),
      [],
      ["Roles válidos"], ...ROLES.map((r) => [r]),
    ]);
    ayuda["!cols"] = [{ wch: 110 }];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Empleados");
    XLSX.utils.book_append_sheet(libro, ayuda, "Cómo llenarla");
    XLSX.writeFile(libro, "Plantilla_empleados.xlsx");
  };

  const leerArchivo = async (file) => {
    setLeyendo(true); setError(""); setFilas(null); setResultados(null); setArchivo(file.name);
    try {
      const buffer = await file.arrayBuffer();
      let crudas;
      if (/\.csv$/i.test(file.name)) {
        // un CSV exportado de Excel en español suele venir en Windows-1252 y con ";" — se detecta el formato solo
        const bytes = new Uint8Array(buffer);
        let texto;
        try { texto = new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch { texto = new TextDecoder("windows-1252").decode(bytes); }
        crudas = Papa.parse(texto.replace(/^\uFEFF/, ""), { header: true, skipEmptyLines: true }).data;
      } else {
        const libro = XLSX.read(buffer, { type: "array" });
        crudas = XLSX.utils.sheet_to_json(libro.Sheets[libro.SheetNames[0]], { defval: "", raw: false });
      }
      crudas = crudas.filter((f) => Object.values(f).some((v) => String(v ?? "").trim() !== ""));
      if (!crudas.length) { setError("El archivo no trae filas con datos."); setLeyendo(false); return; }
      const correosExistentes = new Set(usuarios.map((u) => (u.email || "").toLowerCase()).filter(Boolean));
      setFilas(validarEmpleados(crudas, { areas, roles: ROLES, correosExistentes }));
    } catch (e) {
      console.error("Error leyendo el archivo de empleados:", e);
      setError("No se pudo leer el archivo. Usa un Excel (.xlsx) o un CSV con los encabezados de la plantilla.");
    }
    setLeyendo(false);
  };

  const validas = (filas || []).filter((f) => f.estado !== "error");
  const nuevas = validas.filter((f) => f.estado === "nuevo").length;
  const conError = (filas || []).length - validas.length;

  const importar = async () => {
    if (!validas.length || progreso) return;
    if (!confirm(`Se van a crear o actualizar ${validas.length} empleado(s).\n\nA las personas nuevas se les crea el acceso con su DOCUMENTO como contraseña inicial. ¿Continuar?`)) return;
    setProgreso({ hechos: 0, total: validas.length });
    const res = await importarEmpleadosEnLotes(validas, { onProgreso: (hechos, total) => setProgreso({ hechos, total }) });
    setProgreso(null); setFilas(null); setResultados(res);
    const ok = res.filter((r) => r.ok).length;
    mostrarToast(ok === res.length ? `${ok} empleado(s) importado(s)` : `${ok} de ${res.length} importados — revisa los que fallaron`, ok === res.length ? "ok" : "alerta", { duracion: 7000 });
    onTerminar?.();
  };

  const descargarResultado = () => {
    const hoja = XLSX.utils.aoa_to_sheet([["Correo", "Resultado", "Detalle"], ...resultados.map((r) => [r.correo, r.ok ? "OK" : "Falló", r.mensaje])]);
    hoja["!cols"] = [{ wch: 34 }, { wch: 10 }, { wch: 80 }];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Resultado");
    XLSX.writeFile(libro, `Resultado_importacion_empleados_${hoy()}.xlsx`);
  };

  return (
    <SeccionColapsable icono={UploadIcon} titulo="Importar empleados desde Excel o CSV" defaultAbierto={false}
      descripcion="Crea de una vez el acceso y el perfil de cada persona. Su documento queda como contraseña inicial." >
      <div className="text-xs text-slate-500 space-y-1">
        <div><b>1.</b> Descarga la plantilla y pega ahí tu base de empleados (una fila por persona). Obligatorios: <b>Nombre, Documento y Correo</b>. Opcionales: Cargo, Área, Rol, Áreas adicionales.</div>
        <div><b>2.</b> Súbela: verás una vista previa de lo que está bien y lo que no, <b>antes de crear nada</b>.</div>
        <div><b>3.</b> Confirma. Cada persona entra con su <b>correo</b> y su <b>documento</b> (sin puntos ni espacios) como contraseña, y puede cambiarla en «Mi perfil».</div>
      </div>
      <div className="flex flex-wrap items-center gap-2">
        <button onClick={descargarPlantilla} className="flex items-center gap-1.5 text-xs border border-slate-200 rounded-md px-2.5 py-1.5 text-slate-600 hover:border-indigo-400 hover:text-indigo-600"><FileText size={13} /> Descargar plantilla (Excel)</button>
        <label className={`flex items-center gap-1.5 text-xs rounded-md px-2.5 py-1.5 font-medium cursor-pointer ${progreso ? "bg-slate-200 text-slate-400" : "bg-indigo-600 text-white"}`}>
          <UploadIcon size={13} /> {leyendo ? "Leyendo..." : "Subir archivo (.xlsx / .csv)"}
          <input type="file" accept=".xlsx,.xls,.csv" className="hidden" disabled={leyendo || !!progreso} onChange={(e) => { const f = e.target.files[0]; e.target.value = ""; if (f) leerArchivo(f); }} />
        </label>
        {archivo && <span className="text-[11px] text-slate-400">{archivo}</span>}
      </div>
      {error && <div className="text-xs text-rose-600">{error}</div>}

      {filas && (
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <Badge tone="green">{nuevas} nuevo(s)</Badge>
            <Badge tone="blue">{validas.length - nuevas} ya existen (se actualizan)</Badge>
            <Badge tone={conError ? "red" : "slate"}>{conError} con error</Badge>
            {conError > 0 && <span className="text-slate-400">Las filas con error no se importan: corrígelas en el archivo y vuelve a subirlo.</span>}
          </div>
          {nuevas > 0 && !filas.some((f) => f.estado === "nuevo" && f.rol) && (
            <div className="text-xs text-amber-600 bg-amber-50 border border-amber-200 rounded-lg px-3 py-2">Ninguna persona nueva trae <b>Rol</b> en el archivo: todas quedarán como <b>Solicitante</b>. Si hay directores, gerente general o Dirección Financiera, ponles su rol en la columna Rol (Director de Área, Gerencia, Dirección Financiera) antes de importar; si no, no podrán aprobar ni aparecerán como directores de un área.</div>
          )}
          <div className="overflow-auto max-h-80 border border-slate-200 rounded-lg">
            <table className="w-full text-[11px]">
              <thead className="bg-slate-50 text-slate-500 sticky top-0"><tr>
                {["Fila", "Estado", "Nombre", "Correo", "Área", "Rol", "Contraseña inicial", "Observaciones"].map((h) => <th key={h} className="text-left px-2 py-1.5 font-medium whitespace-nowrap">{h}</th>)}
              </tr></thead>
              <tbody>{filas.slice(0, 300).map((f) => (
                <tr key={f.fila} className={`border-t border-slate-100 ${f.estado === "error" ? "bg-rose-50/60" : ""}`}>
                  <td className="px-2 py-1 text-slate-400">{f.fila}</td>
                  <td className="px-2 py-1">{f.estado === "error" ? <Badge tone="red">Error</Badge> : f.estado === "actualiza" ? <Badge tone="blue">Actualiza</Badge> : <Badge tone="green">Nuevo</Badge>}</td>
                  <td className="px-2 py-1 text-slate-700">{f.nombre || "—"}</td>
                  <td className="px-2 py-1 text-slate-600">{f.correo || "—"}</td>
                  <td className="px-2 py-1 text-slate-600">{f.areaTxt || "—"}</td>
                  <td className="px-2 py-1 text-slate-600">{f.rol || f.rolTxt || (f.existe ? "(no cambia)" : "Solicitante")}</td>
                  <td className="px-2 py-1 font-mono text-slate-500">{f.documento || "—"}</td>
                  <td className="px-2 py-1 text-rose-600">{f.errores.join(" · ")}{f.estado === "actualiza" && <span className="text-slate-400">Ya está en el sistema: se actualizan sus datos (si no tenía acceso, se le crea).</span>}</td>
                </tr>
              ))}</tbody>
            </table>
          </div>
          {filas.length > 300 && <div className="text-[11px] text-slate-400">Se muestran las primeras 300 filas; se importarán todas las válidas.</div>}
          <div className="flex items-center gap-3">
            <button onClick={importar} disabled={!validas.length || !!progreso} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">
              {progreso ? `Importando ${progreso.hechos} de ${progreso.total}...` : `Importar ${validas.length} empleado(s)`}
            </button>
            {progreso && <div className="flex-1 max-w-xs h-1.5 bg-slate-100 rounded-full overflow-hidden"><div className="h-full bg-indigo-500 transition-all" style={{ width: `${Math.round((progreso.hechos / progreso.total) * 100)}%` }} /></div>}
          </div>
        </div>
      )}

      {resultados && (
        <div className="space-y-2">
          <div className="flex flex-wrap items-center gap-2 text-xs">
            <Badge tone="green">{resultados.filter((r) => r.ok).length} importado(s)</Badge>
            <Badge tone={resultados.some((r) => !r.ok) ? "red" : "slate"}>{resultados.filter((r) => !r.ok).length} fallaron</Badge>
            <button onClick={descargarResultado} className="text-indigo-600 underline">Descargar resultado (Excel)</button>
          </div>
          {resultados.some((r) => !r.ok) && (
            <div className="border border-rose-200 bg-rose-50/50 rounded-lg p-2 space-y-0.5 max-h-48 overflow-auto">
              {resultados.filter((r) => !r.ok).map((r) => <div key={r.correo} className="text-[11px] text-rose-700"><b>{r.correo}</b> — {r.mensaje}</div>)}
            </div>
          )}
        </div>
      )}
    </SeccionColapsable>
  );
}


/* ---------------------------------------------------------
   CATÁLOGOS
--------------------------------------------------------- */
// Parámetros del proceso que antes estaban fijos en el código: a partir de qué valor se exige cada aprobación.
function ParametrosPanel({ parametros, guardarParametro }) {
  const { mostrar: mostrarToast } = useToast();
  const DEFS = [
    { clave: "umbral_direccion", label: "Umbral de Dirección Financiera", ayuda: "Desde este valor total la solicitud necesita la aprobación de Dirección Financiera.", defecto: 500000 },
    { clave: "umbral_gerencia", label: "Umbral de Gerencia", ayuda: "Desde este valor total la solicitud también necesita la aprobación de Gerencia.", defecto: 100000000 },
  ];
  const vigente = (clave, defecto) => parametros.find((x) => x.clave === clave)?.valor ?? defecto;
  const [vals, setVals] = useState(() => Object.fromEntries(DEFS.map((d) => [d.clave, vigente(d.clave, d.defecto)])));
  const [guardando, setGuardando] = useState(false);
  const cambiado = DEFS.some((d) => Number(vals[d.clave]) !== vigente(d.clave, d.defecto));
  const invalido = DEFS.some((d) => !(Number(vals[d.clave]) >= 0) || vals[d.clave] === "") || Number(vals.umbral_gerencia) < Number(vals.umbral_direccion);
  const guardar = async () => {
    setGuardando(true);
    let error = null;
    for (const d of DEFS) {
      const actual = parametros.find((x) => x.clave === d.clave);
      if (actual && actual.valor === Number(vals[d.clave])) continue;
      const r = await guardarParametro({ ...(actual || { clave: d.clave }), valor: Number(vals[d.clave]) });
      if (r instanceof Error || (r && r.message && !r.clave)) { error = r; break; }
    }
    setGuardando(false);
    if (error) mostrarToast(`⚠ No se pudo guardar: ${error.message || "error desconocido"}. ¿Ya ejecutaste el SQL de parámetros?`, "alerta", { duracion: 9000 });
    else mostrarToast("Parámetros guardados — ya aplican en toda la app");
  };
  return (
    <div className="bg-white rounded-xl border border-slate-200">
      <div className="px-5 py-3 border-b border-slate-100">
        <div className="flex items-center gap-2 font-medium text-slate-700"><Settings size={16} /> Parámetros del proceso de aprobación</div>
        <div className="text-xs text-slate-400 mt-1">Cambia los valores y guarda: aplica de inmediato a todos, sin tocar código. Solo afecta a las solicitudes que aún no han pasado por esa aprobación.</div>
      </div>
      <div className="p-5 grid sm:grid-cols-2 gap-4 max-w-3xl">
        {DEFS.map((d) => (
          <div key={d.clave}>
            <label className="text-xs font-medium text-slate-500 mb-1 block" htmlFor={`param-${d.clave}`}>{d.label} (COP)</label>
            <InputMiles value={vals[d.clave]} onChange={(v) => setVals({ ...vals, [d.clave]: v })} className="w-full border border-slate-200 rounded-md px-3 py-2 text-sm" />
            <div className="text-[11px] text-slate-400 mt-1">{d.ayuda}</div>
          </div>
        ))}
      </div>
      {invalido && <div className="px-5 pb-2 text-[11px] text-rose-600">El umbral de Gerencia no puede ser menor que el de Dirección Financiera, y ambos deben tener un valor.</div>}
      <div className="px-5 pb-5"><button onClick={guardar} disabled={!cambiado || invalido || guardando} className="text-sm bg-indigo-600 text-white px-4 py-2 rounded-md font-medium disabled:opacity-40">{guardando ? "Guardando..." : "Guardar parámetros"}</button></div>
    </div>
  );
}

function Catalogos({
  currentUser,
  solicitudes,
  empresas, guardarEmpresa, eliminarEmpresa,
  areas, guardarArea, eliminarArea, guardarAreasLote,
  departamentos, guardarDepartamento, eliminarDepartamento,
  proveedores, guardarProveedor, eliminarProveedor,
  usuarios, guardarUsuario, eliminarUsuario, recargarUsuarios, importarProveedores,
  itemsCatalogo, guardarItemCatalogo, eliminarItemCatalogo, unidadesCat = [], guardarUnidad, eliminarUnidad,
  conceptosGasto, guardarConceptoGasto, eliminarConceptoGasto,
  permisos, togglePermiso, parametros = [], guardarParametro, subInicial,
}) {
  const [sub, setSub] = useState(subInicial || "empresas");
  const { lista: unidadesLista } = React.useContext(UnidadesContext);
  const { datos: motivosRechazoCat, guardar: guardarMotivoCatBase, eliminar: eliminarMotivoCat } = useSupabaseTable('motivos_rechazo', { orderBy: 'nombre' });
  const guardarMotivoCat = (m) => guardarMotivoCatBase((motivosRechazoCat || []).some((x) => x.id === m.id) ? m : { ...m, id: "mot_" + Date.now() });
  const tabs = [
    { key: "empresas", label: "Empresas", icon: Building2 }, { key: "areas", label: "Áreas", icon: Layers }, { key: "departamentos", label: "Departamentos", icon: Layers }, { key: "proveedores", label: "Proveedores", icon: Truck },
    { key: "usuarios", label: "Usuarios y roles", icon: Users }, { key: "items", label: "Ítems", icon: Boxes },
    ...(["Compras", "Administrador"].includes(currentUser?.rol) ? [{ key: "unidades", label: "Unidades de medida", icon: Boxes }] : []),
    { key: "conceptos", label: "Conceptos de gasto", icon: ClipboardList },
    { key: "motivos", label: "Motivos de rechazo", icon: XCircle },
    ...(currentUser?.rol === "Administrador" ? [{ key: "permisos", label: "Permisos", icon: Lock }, { key: "parametros", label: "Parámetros", icon: Settings }] : []),
  ];

  // no se puede borrar un proveedor o un ítem que ya está referenciado en alguna solicitud existente
  const proveedorEnUso = (id) => solicitudes.some((s) => s.items.some((it) => it.cotizaciones.some((c) => c.proveedorId === id)));
  const eliminarProveedorSeguro = (id) => {
    if (proveedorEnUso(id)) { alert("Este proveedor tiene cotizaciones registradas en solicitudes existentes y no se puede eliminar (para no romper ese historial). Puedes editarlo, pero no borrarlo."); return; }
    eliminarProveedor(id);
  };
  const itemEnUso = (id) => solicitudes.some((s) => s.items.some((it) => it.itemCatalogoId === id));
  const eliminarUnidadSegura = (id) => {
    const u = unidadesCat.find((x) => x.id === id)?.nombre;
    const enUso = u && (itemsCatalogo.some((i) => i.unidadDefault === u) || solicitudes.some((s) => s.items.some((it) => it.unidad === u || (it.cotizaciones || []).some((c) => c.unidadCotizada === u))));
    if (enUso) { alert(`La unidad «${u}» está en uso en el catálogo de ítems o en solicitudes y no se puede eliminar.`); return; }
    eliminarUnidad(id);
  };
  const eliminarItemCatalogoSeguro = (id) => {
    if (itemEnUso(id)) { alert("Este ítem está siendo usado en solicitudes existentes y no se puede eliminar."); return; }
    eliminarItemCatalogo(id);
  };

  return (
    <div className="space-y-4">
      <div className="flex gap-2 flex-wrap">{tabs.map((t) => (<button key={t.key} onClick={() => setSub(t.key)} className={`flex items-center gap-1.5 px-3 py-1.5 rounded-lg text-sm font-medium border ${sub === t.key ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}><t.icon size={14} /> {t.label}</button>))}</div>
      {sub === "empresas" && (
        <>
          <EmpresasLogos empresas={empresas} onGuardar={guardarEmpresa} />
          <CrudTable titulo="Empresas parametrizadas" icon={Building2} columnas={[{ key: "nombre", label: "Nombre" }, { key: "nit", label: "NIT" }]} datos={empresas} onGuardar={guardarEmpresa} onEliminar={eliminarEmpresa} plantilla={{ nombre: "", nit: "" }} />
        </>
      )}
      {sub === "areas" && (
        <>
          <div className="text-xs text-slate-400 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2">
            El <b>director responsable</b> de cada área es quien aprueba sus solicitudes. Solo un Administrador puede asignarlo o cambiarlo. Puede ser un Director de Área, la Dirección Financiera o la Gerencia (por ejemplo, el gerente general en el área «Gerencia General»). Si una misma dirección cubre varias áreas, asigna a esa persona en cada una.
            <div className="mt-0.5 text-[10px] text-slate-300">Versión de la app: {VERSION_APP}</div>
            {(() => {
              const sinPermiso = areas.filter((a) => a.directorId).map((a) => ({ area: a, u: usuarios.find((x) => x.id === a.directorId) })).filter(({ u }) => u && !tienePermiso(u.rol, "aprobar_director"));
              return sinPermiso.length > 0 && <div className="mt-1 text-amber-600">Ojo: no podrán aprobar porque su rol no tiene el permiso «Aprobar como director de área»: <b>{sinPermiso.map(({ area, u }) => `${u.nombre} (${u.rol}) en ${area.nombre}`).join("; ")}</b>. Actívalo para ese rol en Catálogo → Permisos.</div>;
            })()}
            {currentUser?.rol === "Administrador" && <AyudaDirectores usuarios={usuarios} />}
            {areas.some((a) => !a.directorId) && <div className="mt-1 text-amber-600">Sin director asignado: <b>{areas.filter((a) => !a.directorId).map((a) => a.nombre).join(", ")}</b>. Mientras tanto aprueba quien tenga el rol Director de Área con esa área a su cargo.</div>}
          </div>
          {currentUser?.rol === "Administrador" && <ActualizarAreas areas={areas} usuarios={usuarios} guardarAreasLote={guardarAreasLote} />}
          <CrudTable titulo="Áreas" icon={Layers} currentUser={currentUser}
            columnas={[
              { key: "nombre", label: "Nombre" },
              { key: "presupuesto", label: "Presupuesto mensual", type: "number" },
              { key: "directorId", label: "Director responsable", type: "select", options: usuarios.filter((u) => ROLES_ASIGNABLES_DIRECTOR.includes(u.rol)).map((u) => ({ value: u.id, label: u.nombre })), soloAdmin: true },
              { key: "direccion", label: "Dirección", type: "select", options: DIRECCIONES.map((d) => ({ value: d, label: d })) },
            ]}
            datos={areas} onGuardar={guardarArea} onEliminar={eliminarArea} plantilla={{ nombre: "", presupuesto: 0, directorId: "", direccion: "" }} />
        </>
      )}
      {sub === "departamentos" && (
        <CrudTable titulo="Departamentos" icon={Layers}
          columnas={[{ key: "nombre", label: "Nombre" }]}
          datos={departamentos} onGuardar={guardarDepartamento} onEliminar={eliminarDepartamento} plantilla={{ nombre: "" }} />
      )}
      {sub === "proveedores" && <CrudTable titulo="Proveedores" icon={Truck}
        columnas={[
          { key: "nombre", label: "Razón social", alias: ["proveedor", "nombre proveedor", "razon social proveedor"] },
          { key: "tipoProveedor", label: "Tipo de proveedor", type: "select", options: [{ value: "compra", label: "Compra" }, { value: "servicio", label: "Servicio" }, { value: "trabajo", label: "Trabajo" }] },
          { key: "suministra", label: "Servicio o producto que suministra", alias: ["servicio o producto", "producto o servicio", "suministra", "servicio/producto"] },
          { key: "categoria", label: "Categoría", alias: ["categoria proveedor"] },
          { key: "nit", label: "NIT" },
          { key: "ciudad", label: "Ciudad" },
          { key: "direccion", label: "Dirección" },
          { key: "telefono", label: "Teléfono", alias: ["telefono", "celular"] },
          { key: "contacto", label: "Nombre de contacto", alias: ["contacto"] },
          { key: "representanteLegal", label: "Representante legal" },
          { key: "email", label: "Correo (obligatorio)", requerido: true, alias: ["correo electronico", "corrreo electronico", "correo", "e-mail", "email"] },
          { key: "email2", label: "Correo adicional (opcional)" },
          { key: "datosPendientes", label: "¿Datos por completar? (lo pone el sistema si el solicitante solo escribió el nombre)", type: "select", options: [{ value: "no", label: "No — completo" }, { value: "si", label: "Sí — Compras debe completarlo" }] },
          { key: "personaNatural", label: "Persona natural (recibe cuenta de cobro, no factura)", type: "select", options: [{ value: "no", label: "No — factura" }, { value: "si", label: "Sí — cuenta de cobro" }] },
        ]}
        datos={proveedores} onGuardar={guardarProveedor} onEliminar={eliminarProveedorSeguro} onImportarVarios={importarProveedores}
        plantilla={{ nombre: "", tipoProveedor: "", suministra: "", categoria: "", nit: "", ciudad: "", direccion: "", telefono: "", contacto: "", representanteLegal: "", email: "", email2: "", personaNatural: "no", datosPendientes: "no" }} />}
      {sub === "usuarios" && (
        <>
          <div className="text-xs text-slate-400 bg-slate-50 border border-slate-200 rounded-lg px-3 py-2">
            El rol determina qué puede aprobar cada usuario: <b>Director de Área</b> aprueba las solicitudes de su área — el director de cada área se asigna en <b>Catálogo → Áreas</b> (el jefe de área ya no interviene en la aprobación), <b>Dirección Financiera</b> y <b>Gerencia</b> aprueban según el monto, <b>Compras</b> gestiona cotizaciones, histórico y pagos.
            <br /><b>Importante:</b> editar o agregar una fila aquí solo cambia sus datos de perfil (nombre, cargo, área, rol). Para que una persona pueda <i>iniciar sesión</i> hay dos caminos: <b>importar la base de empleados</b> (más abajo, crea el acceso con el documento como contraseña) o crearla a mano en Supabase → Authentication → Users con el mismo correo.
          </div>
          {currentUser?.rol === "Administrador" && <ImportarEmpleados areas={areas} usuarios={usuarios} onTerminar={recargarUsuarios} />}
          <CrudTable titulo="Usuarios y roles" icon={Users} currentUser={currentUser}
            columnas={[
              { key: "nombre", label: "Nombre" },
              { key: "email", label: "Correo electrónico" },
              { key: "cargo", label: "Cargo" },
              { key: "areaId", label: "Área principal", type: "select", options: areas.map((a) => ({ value: a.id, label: a.nombre })) },
              { key: "areasAdicionales", label: "Áreas adicionales a cargo (Director)", type: "multiselect", options: areas.map((a) => ({ value: a.id, label: a.nombre })) },
              { key: "rol", label: "Rol", type: "select", options: ROLES.map((r) => ({ value: r, label: r })), soloAdmin: true },
              { key: "sinAutoridades", label: "Ocultar Gestión de autoridades", type: "select", options: [{ value: "no", label: "No (lo ve)" }, { value: "si", label: "Sí (se le oculta)" }], soloAdmin: true },
              { key: "borrarProyectos", label: "Puede borrar proyectos y tareas", type: "select", options: [{ value: "no", label: "No" }, { value: "si", label: "Sí" }], soloAdmin: true },
              { key: "borrarSolicitudes", label: "Puede borrar solicitudes", type: "select", options: [{ value: "no", label: "No" }, { value: "si", label: "Sí" }], soloAdmin: true },
              { key: "verContratos", label: "Puede ver contratos", type: "select", options: [{ value: "no", label: "No" }, { value: "si", label: "Sí" }], soloAdmin: true },
            ]}
            datos={usuarios} onGuardar={guardarUsuario} onEliminar={eliminarUsuario} plantilla={{ nombre: "", email: "", cargo: "", areaId: "", areasAdicionales: [], rol: "Solicitante" }} />
        </>
      )}
      {sub === "items" && <CrudTable titulo="Catálogo de ítems" icon={Boxes} columnas={[{ key: "nombre", label: "Nombre" }, { key: "unidadDefault", label: "Unidad", type: "select", options: unidadesLista.map((u) => ({ value: u, label: u })) }, { key: "categoria", label: "Categoría" }]} datos={itemsCatalogo} onGuardar={guardarItemCatalogo} onEliminar={eliminarItemCatalogoSeguro} plantilla={{ nombre: "", unidadDefault: "unidad", categoria: "" }} />}
      {sub === "unidades" && <CrudTable titulo="Unidades de medida" icon={Boxes} columnas={[{ key: "nombre", label: "Unidad (ej. metro cuadrado, galón, rollo)" }]} datos={unidadesCat} onGuardar={guardarUnidad} onEliminar={eliminarUnidadSegura} plantilla={{ nombre: "" }} />}
      {sub === "motivos" && <CrudTable titulo="Motivos de rechazo" icon={XCircle} columnas={[{ key: "nombre", label: "Motivo" }]} datos={motivosRechazoCat} onGuardar={guardarMotivoCat} onEliminar={eliminarMotivoCat} plantilla={{ nombre: "" }} />}
      {sub === "conceptos" && <CrudTable titulo="Conceptos de gasto (plan de cuentas)" icon={ClipboardList} columnas={[{ key: "empresaId", label: "Empresa", type: "select", options: empresas.map((e) => ({ value: e.id, label: e.nombre })), requerido: true }, { key: "grupo", label: "Grupo" }, { key: "codigo", label: "Código" }, { key: "nombre", label: "Cuenta" }, { key: "centroCosto", label: "Centro de costo" }]} datos={conceptosGasto} onGuardar={guardarConceptoGasto} onEliminar={eliminarConceptoGasto} plantilla={{ empresaId: "", grupo: "", codigo: "", nombre: "", centroCosto: "" }} />}
      {sub === "parametros" && currentUser?.rol === "Administrador" && <ParametrosPanel parametros={parametros} guardarParametro={guardarParametro} />}
      {sub === "permisos" && currentUser?.rol === "Administrador" && (
        <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
          <div className="px-5 py-3 border-b border-slate-100">
            <div className="flex items-center gap-2 font-medium text-slate-700"><Lock size={16} /> Permisos por rol</div>
            <div className="text-xs text-slate-400 mt-1">Marca o desmarca lo que puede hacer cada rol — el cambio aplica de inmediato a todos, sin necesidad de tocar código. Administrador siempre tiene todo, por seguridad no aparece en esta lista.</div>
          </div>
          <table className="w-full text-sm">
            <thead className="bg-slate-50 text-slate-500 text-xs"><tr>
              <th className="text-left px-4 py-2 font-medium sticky left-0 bg-slate-50">Permiso</th>
              {ROLES.filter((r) => r !== "Administrador" && r !== "Solicitante").map((r) => <th key={r} className="text-center px-3 py-2 font-medium whitespace-nowrap">{r}</th>)}
            </tr></thead>
            <tbody>
              {PERMISOS_DISPONIBLES.map((p) => (
                <tr key={p.key} className="border-t border-slate-100">
                  <td className="px-4 py-2 text-slate-600 sticky left-0 bg-white">{p.label}</td>
                  {ROLES.filter((r) => r !== "Administrador" && r !== "Solicitante").map((r) => {
                    const activo = !!permisos.find((x) => x.rol === r && x.permiso === p.key)?.activo;
                    return (
                      <td key={r} className="text-center px-3 py-2">
                        <input type="checkbox" checked={activo} onChange={() => togglePermiso(r, p.key)} />
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      )}
    </div>
  );
}

/* ---------------------------------------------------------
   APP PRINCIPAL
--------------------------------------------------------- */
// Campanita de notificaciones dentro de la app — se refresca sola, con contador de no leídas,
// desplegable con las últimas, clic para ir directo a la solicitud y marcarla leída de una vez.
// ===================== Reportabilidad a autoridades =====================
// Cada reporte tiene un próximo vencimiento; el semáforo se calcula solo: rojo ≤ 7 días (incluye vencidos), amarillo 8–20, verde > 20.
const PERIODICIDADES = [
  { value: "semanal", label: "Semanal", dias: 7 },
  { value: "mensual", label: "Mensual", meses: 1 },
  { value: "bimestral", label: "Bimestral", meses: 2 },
  { value: "trimestral", label: "Trimestral", meses: 3 },
  { value: "cuatrimestral", label: "Cuatrimestral", meses: 4 },
  { value: "semestral", label: "Semestral", meses: 6 },
  { value: "anual", label: "Anual", meses: 12 },
  { value: "eventual", label: "Cuando haya lugar (sin fecha fija)" },
];
const DIAS_REPORTE_ROJO = 7;
const DIAS_REPORTE_AMARILLO = 20;
const MESES_REP = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"];
const isoDeFechaLocal = (d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
const hoyLocalISO = () => isoDeFechaLocal(new Date());
const fechaDeISOLocal = (iso) => { const [a, m, d] = String(iso).slice(0, 10).split("-").map(Number); return new Date(a, m - 1, d); };
const diasHastaISO = (iso) => Math.round((fechaDeISOLocal(iso) - fechaDeISOLocal(hoyLocalISO())) / 86400000);
const fechaCortaRep = (iso) => { if (!iso) return "—"; const d = fechaDeISOLocal(iso); return `${d.getDate()}-${MESES_REP[d.getMonth()]}-${String(d.getFullYear()).slice(2)}`; };
const sumarPeriodoRep = (iso, per) => {
  const d = fechaDeISOLocal(iso);
  if (per.dias) d.setDate(d.getDate() + per.dias);
  else {
    const dia = d.getDate();
    d.setDate(1); d.setMonth(d.getMonth() + per.meses);
    d.setDate(Math.min(dia, new Date(d.getFullYear(), d.getMonth() + 1, 0).getDate()));
  }
  return isoDeFechaLocal(d);
};
// próximo vencimiento al registrar un envío: mantiene el ritmo del reporte (ej. mensual el día 2), sin quedar nunca en el pasado
const calcularProximoReporte = (r, fechaEnvio) => {
  const per = PERIODICIDADES.find((p) => p.value === r.periodicidad);
  if (!per || per.value === "eventual") return "";
  let prox = sumarPeriodoRep(r.proximoEnvio || fechaEnvio, per);
  let guardia = 0;
  while (prox <= fechaEnvio && guardia++ < 60) prox = sumarPeriodoRep(prox, per);
  return prox;
};
const semaforoReporte = (r) => {
  if (!r.proximoEnvio) return { clave: "nada", dias: null, texto: "Sin fecha" };
  const dias = diasHastaISO(r.proximoEnvio);
  const clave = dias <= DIAS_REPORTE_ROJO ? "rojo" : dias <= DIAS_REPORTE_AMARILLO ? "amarillo" : "verde";
  const texto = dias < 0 ? `Vencido hace ${-dias} d` : dias === 0 ? "Vence hoy" : `Vence en ${dias} d`;
  return { clave, dias, texto };
};
const ESTILO_SEMAFORO = {
  rojo: { chip: "bg-rose-50 text-rose-700 border-rose-200", dot: "bg-rose-600", nombre: "Rojo · inmediato", ayuda: "7 días o menos, o vencidos" },
  amarillo: { chip: "bg-amber-50 text-amber-700 border-amber-200", dot: "bg-amber-500", nombre: "Amarillo · segunda prioridad", ayuda: "de 8 a 20 días" },
  verde: { chip: "bg-emerald-50 text-emerald-700 border-emerald-200", dot: "bg-emerald-500", nombre: "Verde · mediano plazo", ayuda: "más de 20 días" },
  nada: { chip: "bg-slate-50 text-slate-500 border-slate-200", dot: "bg-slate-400", nombre: "Sin fecha", ayuda: "«cuando haya lugar»" },
};
const ORDEN_SEMAFORO = { rojo: 0, amarillo: 1, verde: 2, nada: 3 };
// enlace de WhatsApp: toma el primer número del texto; si tiene 10 dígitos (celular colombiano) le antepone 57
const urlWhatsApp = (celular, mensaje) => {
  const primero = String(celular || "").split(/[;,/]| y /)[0];
  let n = primero.replace(/\D/g, "");
  if (n.length === 10 && n.startsWith("3")) n = "57" + n;
  if (n.length < 11 || n.length > 15) return "";
  return `https://wa.me/${n}${mensaje ? `?text=${encodeURIComponent(mensaje)}` : ""}`;
};
const esReporteDe = (r, u) => !!u && (r.responsableId === u.id || (r.revisoresIds || []).includes(u.id));
const textoSinTildes = (t) => String(t ?? "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().trim();

// avisos de la campanita: reportes propios (como responsable o revisor) en rojo o amarillo
function alertasDeReportes(reportes, u) {
  if (!u) return [];
  return reportes.filter((r) => esReporteDe(r, u)).map((r) => ({ r, s: semaforoReporte(r) })).filter(({ s }) => s.clave === "rojo" || s.clave === "amarillo")
    .sort((a, b) => a.s.dias - b.s.dias)
    .map(({ r, s }) => ({
      id: `rep:${r.id}`, reporteId: r.id, leida: false, creadoEn: new Date().toISOString(),
      mensaje: `${s.dias < 0 ? `Reporte VENCIDO hace ${-s.dias} día(s)` : s.dias === 0 ? "Reporte que vence HOY" : `Reporte por vencer en ${s.dias} día(s)`}: ${r.autoridad} — ${r.descripcion}`,
      clave: s.clave,
    }));
}

// =====================================================================
// PROYECTOS Y ACTIVIDADES (v43) — seguimiento de proyectos con tareas programadas, aprobación y eficiencia de ejecución
// =====================================================================
const DESAFIOS_ACT = [{ value: "alto", label: "Alto" }, { value: "medio", label: "Medio" }, { value: "bajo", label: "Bajo" }];
const ESTADOS_ACT = { por_iniciar: { label: "Por iniciar", tone: "red" }, en_proceso: { label: "En proceso", tone: "amber" }, en_revision: { label: "Por aprobar", tone: "blue" }, finalizada: { label: "Finalizada", tone: "green" } };
const FRECUENCIAS_ACT = [
  { value: "diaria", label: "Diaria", dias: 1 }, { value: "semanal", label: "Semanal", dias: 7 }, { value: "quincenal", label: "Quincenal", dias: 15 },
  { value: "mensual", label: "Mensual", meses: 1 }, { value: "bimestral", label: "Bimestral", meses: 2 }, { value: "trimestral", label: "Trimestral", meses: 3 },
  { value: "semestral", label: "Semestral", meses: 6 }, { value: "anual", label: "Anual", meses: 12 },
];
const NOMBRES_MES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"];
const DIAS_SEMANA = ["Domingo", "Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado"];
const DIAS_AVISO_ACT = 7;
const FILTROS_VACIOS = { proyecto: "", responsable: "", empresa: "", desde: "", hasta: "", estado: "", anio: "", tarea: "", direccion: "" };
const ESTADOS_PROY = [["Por iniciar", "Por iniciar"], ["En proceso", "En proceso"], ["Finalizado", "Finalizado"]];
const ESTADOS_ACT_OPC = Object.entries(ESTADOS_ACT).map(([k, v]) => [k, v.label]);
const DIAS_REVISION_ATRASADA = 3;
// cada fecha se calcula desde la primera (no de la anterior), para que un «día 31» no se vaya corriendo
const fechaSerieAct = (baseISO, frec, i) => (i === 0 ? baseISO : sumarPeriodoRep(baseISO, frec.dias ? { dias: frec.dias * i } : { meses: frec.meses * i }));
const sumaDiasISO = (iso, n) => { const d = fechaDeISOLocal(iso); d.setDate(d.getDate() + n); return isoDeFechaLocal(d); };
const diasEntreISO = (a, b) => Math.round((fechaDeISOLocal(b) - fechaDeISOLocal(a)) / 86400000);
const tonoCumplimiento = (n) => (n == null ? "nada" : n >= 90 ? "verde" : n >= 70 ? "amarillo" : "rojo");
const actPendiente = (a) => a.estado === "por_iniciar" || a.estado === "en_proceso";
const actEntregada = (a) => a.estado === "en_revision" || a.estado === "finalizada";
const actVencida = (a) => actPendiente(a) && !!a.fechaEstimada && diasHastaISO(a.fechaEstimada) < 0;
const actPorVencer = (a) => actPendiente(a) && !!a.fechaEstimada && diasHastaISO(a.fechaEstimada) >= 0 && diasHastaISO(a.fechaEstimada) <= DIAS_AVISO_ACT;
const actATiempo = (a) => actEntregada(a) && (!a.fechaEstimada || !a.fechaReal || a.fechaReal <= a.fechaEstimada);
const ultimoEventoAct = (a) => (a.historial || [])[(a.historial || []).length - 1];
const fechaCompletadaAct = (a) => [...(a.historial || [])].reverse().find((h) => h.tipo === "completada")?.fecha || "";

// Cumplimiento = entregadas a tiempo ÷ (entregadas + vencidas sin entregar). Avance = promedio del % de cada actividad.
function metricasAct(acts) {
  const entregadas = acts.filter(actEntregada);
  const vencidas = acts.filter(actVencida);
  const base = entregadas.length + vencidas.length;
  const tarde = entregadas.filter((a) => !actATiempo(a));
  const aTiempo = entregadas.length - tarde.length;
  return {
    total: acts.length, entregadas: entregadas.length, aTiempo, tarde: tarde.length, vencidas: vencidas.length,
    porVencer: acts.filter(actPorVencer).length, enRevision: acts.filter((a) => a.estado === "en_revision").length,
    cumplimiento: base ? Math.round((100 * aTiempo) / base) : null,
    avance: acts.length ? Math.round(acts.reduce((s, a) => s + (actEntregada(a) ? 100 : Number(a.avance) || 0), 0) / acts.length) : 0,
    reabiertas: acts.reduce((s, a) => s + (a.reaperturas || 0), 0),
    retrasoProm: tarde.length ? Math.round((tarde.reduce((s, a) => s + Math.max(0, diasEntreISO(a.fechaEstimada, a.fechaReal)), 0) / tarde.length) * 10) / 10 : 0,
  };
}
const estadoProyecto = (acts) => (!acts.length || acts.every((a) => a.estado === "por_iniciar") ? "Por iniciar" : acts.every((a) => a.estado === "finalizada") ? "Finalizado" : "En proceso");

// avisos de la campanita: lo propio (vencidas, por vencer, reabiertas) y, para el director del proyecto, lo que espera su aprobación
// el director que aprueba o rechaza una tarea: el de la propia tarea o, si no tiene, el del proyecto
const directorDe = (a, p) => a?.directorId || p?.directorId || "";

function alertasDeActividades(actividades, proyectos, u) {
  if (!u) return [];
  const out = [];
  actividades.forEach((a) => {
    const p = proyectos.find((x) => x.id === a.proyectoId); if (!p) return;
    const nombre = `${a.descripcion} (${p.nombre})`;
    const base = { proyectoId: p.id, creadoEn: new Date().toISOString() };
    if (a.responsableId === u.id) {
      if (actVencida(a)) out.push({ ...base, id: `act:v:${a.id}`, leida: false, clave: "rojo", orden: diasHastaISO(a.fechaEstimada), mensaje: `Tarea VENCIDA hace ${-diasHastaISO(a.fechaEstimada)} día(s): ${nombre}` });
      else if (actPorVencer(a)) out.push({ ...base, id: `act:p:${a.id}`, leida: false, clave: "amarillo", orden: diasHastaISO(a.fechaEstimada), mensaje: `${diasHastaISO(a.fechaEstimada) === 0 ? "Tarea que vence HOY" : `Tarea por vencer en ${diasHastaISO(a.fechaEstimada)} día(s)`}: ${nombre}` });
      const ult = ultimoEventoAct(a);
      if (a.estado === "en_proceso" && ult?.tipo === "reabierta") out.push({ ...base, id: `act:r:${a.id}`, leida: false, clave: "rojo", orden: -1, mensaje: `Tarea RECHAZADA por ${ult.por}: ${nombre}${ult.nota ? ` — «${ult.nota}»` : ""}` });
      if (a.estado === "finalizada" && ult?.tipo === "aprobada" && ult.fecha && Date.now() - new Date(ult.fecha).getTime() < 3 * 86400000) out.push({ ...base, id: `act:a:${a.id}`, leida: true, clave: "verde", orden: 99, mensaje: `✓ Tarea aprobada por ${ult.por}: ${nombre}` });
    }
    if (directorDe(a, p) === u.id && a.estado === "en_revision" && a.responsableId !== u.id) {
      const dias = fechaCompletadaAct(a) ? Math.floor((Date.now() - new Date(fechaCompletadaAct(a)).getTime()) / 86400000) : 0;
      out.push({ ...base, id: `act:d:${a.id}`, leida: false, clave: dias >= DIAS_REVISION_ATRASADA ? "rojo" : "amarillo", orden: -dias, mensaje: `Tarea por aprobar${dias >= DIAS_REVISION_ATRASADA ? ` (hace ${dias} días)` : ""}: ${nombre}` });
    }
  });
  return out.sort((x, y) => x.orden - y.orden);
}

// ===================== Estadísticas de Seguimiento =====================
const COLOR_ESTADO_ACT = { por_iniciar: "#C8102E", en_proceso: "#E0A100", en_revision: "#2F6FDE", finalizada: "#2E8B57" };
const avanceDe = (a) => (a.estado === "finalizada" ? 100 : Math.max(0, Math.min(100, Number(a.avance) || 0)));
const Caja = ({ titulo, children, ayuda }) => (<div className="bg-white border border-slate-200 rounded-xl p-4"><div className="text-sm font-semibold text-slate-800">{titulo}</div>{ayuda && <div className="text-[11px] text-slate-400 mb-2">{ayuda}</div>}{children}</div>);
const Kpi = ({ t, v, sub, c }) => (<div className="bg-white border border-slate-200 rounded-xl p-3"><div className="text-[11px] text-slate-500">{t}</div><div className="text-2xl font-semibold" style={{ color: c || "#1e293b" }}>{v}</div>{sub && <div className="text-[10px] text-slate-400">{sub}</div>}</div>);
const Gauge = ({ valor }) => (
  <div className="relative" style={{ height: 130 }}>
    <ResponsiveContainer width="100%" height="100%"><PieChart><Pie data={[{ v: valor }, { v: 100 - valor }]} dataKey="v" startAngle={180} endAngle={0} cx="50%" cy="85%" innerRadius={70} outerRadius={95} stroke="none"><Cell fill="#2E8B57" /><Cell fill="#e5e7eb" /></Pie></PieChart></ResponsiveContainer>
    <div className="absolute inset-x-0 bottom-1 text-center text-2xl font-semibold text-slate-800">{valor} %</div>
  </div>
);

function EstadisticasSeguimiento({ filas, empresas, usuarios, areas = [] }) {
  const [sub, setSub] = useState("empresa");
  const [selEmp, setSelEmp] = useState(null); // empleado cuyo detalle de tareas se está viendo (clic en el ranking)
  const [f, setF] = useState({ desde: "", hasta: "", empresa: "", responsable: "", direccion: "" });
  const nomUsr = (id) => usuarios.find((u) => u.id === id)?.nombre || "Sin asignar";
  const nomEmp = (id) => empresas.find((e) => e.id === id)?.nombre || "Sin empresa";
  const dirDe = (id) => areas.find((x) => x.id === usuarios.find((u) => u.id === id)?.areaId)?.direccion || "";
  const nomDir = (d) => d || "Sin dirección asignada";
  const nomArea = (id) => { const u = usuarios.find((x) => x.id === id); return areas.find((x) => x.id === u?.areaId)?.nombre || "Sin área"; };
  const set = (k, v) => setF((p) => ({ ...p, [k]: v }));
  const rapido = (tipo) => {
    const h = new Date(); const y = h.getFullYear(); const m = h.getMonth();
    if (tipo === "mes") setF((p) => ({ ...p, desde: isoDeFechaLocal(new Date(y, m, 1)), hasta: isoDeFechaLocal(new Date(y, m + 1, 0)) }));
    else if (tipo === "6m") setF((p) => ({ ...p, desde: isoDeFechaLocal(new Date(y, m - 5, 1)), hasta: isoDeFechaLocal(new Date(y, m + 1, 0)) }));
    else if (tipo === "anio") setF((p) => ({ ...p, desde: `${y}-01-01`, hasta: `${y}-12-31` }));
    else setF((p) => ({ ...p, desde: "", hasta: "" }));
  };
  const datos = filas.map(({ a, p }) => ({ a, p, emp: a.empresaId || p?.empresaId || "", fecha: a.fechaEstimada || a.fechaInicio || "", dir: dirDe(a.responsableId) }))
    .filter((d) => (!f.desde || (d.fecha && d.fecha >= f.desde)) && (!f.hasta || (d.fecha && d.fecha <= f.hasta)) && (!f.empresa || d.emp === f.empresa) && (!f.responsable || d.a.responsableId === f.responsable) && (!f.direccion || d.dir === f.direccion));
  const acts = datos.map((d) => d.a);
  const gen = metricasAct(acts);
  const prom = (arr) => (arr.length ? Math.round(arr.reduce((t, a) => t + avanceDe(a), 0) / arr.length) : 0);
  const pct = (n, t) => (t ? Math.round((n * 1000) / t) / 10 : 0);
  const porEstado = Object.entries(ESTADOS_ACT).map(([k, v]) => { const g = acts.filter((a) => a.estado === k); return { clave: k, nombre: v.label, valor: g.length, avance: prom(g) }; });
  const agrupa = (clave) => { const m = new Map(); datos.forEach((d) => { const k = clave(d); m.set(k, [...(m.get(k) || []), d.a]); }); return [...m.entries()].map(([k, g]) => ({ k, g })); };
  const porEmpresa = agrupa((d) => d.emp).map(({ k, g }) => ({ nombre: nomEmp(k), tareas: g.length, avance: prom(g), fin: g.filter((a) => a.estado === "finalizada").length })).sort((x, y) => y.tareas - x.tareas);
  const porArea = agrupa((d) => nomArea(d.a.responsableId)).map(({ k, g }) => ({ name: k, value: g.length })).sort((x, y) => y.value - x.value);
  const PALETA = ["#2E8B57", "#E0A100", "#6F6700", "#2F6FDE", "#C8102E", "#6B7280", "#8B5CF6", "#0891B2"];
  const meses = [...new Set(datos.map((d) => d.fecha.slice(0, 7)).filter(Boolean))].sort().map((m) => { const g = datos.filter((d) => d.fecha.startsWith(m)).map((d) => d.a); return { mes: `${MESES_REP[Number(m.slice(5, 7)) - 1]}-${m.slice(2, 4)}`, Programadas: g.length, Finalizadas: g.filter((a) => a.estado === "finalizada").length }; });
  const empleados = agrupa((d) => d.a.responsableId || "").map(({ k, g }) => {
    const n = g.length; const c = (e) => g.filter((a) => a.estado === e).length;
    const fin = c("finalizada"); const proc = c("en_proceso") + c("en_revision");
    return { id: k, nombre: nomUsr(k), n, fin, proc, ini: c("por_iniciar"), venc: g.filter(actVencida).length, avance: prom(g), puntos: Math.round((80 * fin / n + 20 * proc / n) * 10) / 10 };
  }).sort((x, y) => y.puntos - x.puntos || y.n - x.n);
  const porDireccion = agrupa((d) => d.dir).map(({ k, g }) => { const c = (e) => g.filter((a) => a.estado === e).length; const m = metricasAct(g); return { id: k, nombre: nomDir(k), n: g.length, fin: c("finalizada"), rev: c("en_revision"), proc: c("en_proceso"), ini: c("por_iniciar"), venc: g.filter(actVencida).length, avance: prom(g), cumpl: m.cumplimiento }; }).sort((x, y) => y.n - x.n);
  const porProyecto = (() => { const m = new Map(); datos.forEach((d) => { const k = d.p?.id || ""; m.set(k, { p: d.p, g: [...(m.get(k)?.g || []), d.a] }); }); return [...m.values()].filter((x) => x.p).map(({ p, g }) => ({ id: p.id, nombre: p.nombre, emp: nomEmp(p.empresaId), resp: nomUsr(p.responsableId), n: g.length, fin: g.filter((a) => a.estado === "finalizada").length, venc: g.filter(actVencida).length, avance: prom(g), estado: estadoProyecto(g) })).sort((x, y) => y.n - x.n); })();
  const estProy = ["Por iniciar", "En proceso", "Finalizado"].map((e) => ({ nombre: e, valor: porProyecto.filter((x) => x.estado === e).length }));
  const COL_PROY = { "Por iniciar": "#C8102E", "En proceso": "#E0A100", "Finalizado": "#2E8B57" };
  const respOpc = [...new Set(filas.map(({ a }) => a.responsableId).filter(Boolean))].sort((x, y) => nomUsr(x).localeCompare(nomUsr(y), "es"));
  const inp = "border border-slate-200 rounded-lg px-2 py-1.5 text-xs bg-white";
  const sinDatos = <div className="text-xs text-slate-400 py-8 text-center">No hay tareas con estos filtros.</div>;
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end gap-3 bg-white border border-slate-200 rounded-xl p-3">
        <div><div className="text-[11px] text-slate-500 mb-1">Fecha estimada desde</div><input type="date" value={f.desde} onChange={(e) => set("desde", e.target.value)} className={inp} /></div>
        <div><div className="text-[11px] text-slate-500 mb-1">hasta</div><input type="date" value={f.hasta} min={f.desde || undefined} onChange={(e) => set("hasta", e.target.value)} className={inp} /></div>
        <div className="flex gap-1">{[["mes", "Este mes"], ["6m", "6 meses"], ["anio", "Este año"], ["todo", "Todo"]].map(([k, l]) => <button key={k} onClick={() => rapido(k)} className="text-[11px] border border-slate-200 text-slate-600 rounded-md px-2 py-1.5 hover:bg-slate-50">{l}</button>)}</div>
        <div><div className="text-[11px] text-slate-500 mb-1">Empresa</div><select value={f.empresa} onChange={(e) => set("empresa", e.target.value)} className={inp}><option value="">Todas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
        <div><div className="text-[11px] text-slate-500 mb-1">Dirección</div><select value={f.direccion} onChange={(e) => set("direccion", e.target.value)} className={inp}><option value="">Todas</option>{DIRECCIONES.map((x) => <option key={x} value={x}>{x}</option>)}</select></div>
        <div><div className="text-[11px] text-slate-500 mb-1">Responsable</div><select value={f.responsable} onChange={(e) => set("responsable", e.target.value)} className={inp}><option value="">Todos</option>{respOpc.map((id) => <option key={id} value={id}>{nomUsr(id)}</option>)}</select></div>
      </div>
      <div className="flex gap-2 border-b border-slate-200">
        {[["empresa", "Avance por empresa"], ["direccion", "Por dirección"], ["proyectos", "Por proyecto"], ["ranking", "Ranking por empleado"], ["empleado", "Avance de tareas por empleado"]].map(([k, l]) => <button key={k} onClick={() => setSub(k)} className={`px-3 py-2 text-sm font-medium border-b-2 -mb-px ${sub === k ? "border-indigo-600 text-indigo-700" : "border-transparent text-slate-500"}`}>{l}</button>)}
      </div>
      {!acts.length ? sinDatos : sub === "empresa" ? (
        <div className="space-y-4">
          <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
            <Kpi t="Tareas programadas" v={acts.length} />
            <Kpi t="Avance promedio" v={`${prom(acts)}%`} />
            <Kpi t="Finalizadas" v={`${pct(porEstado[3].valor, acts.length)}%`} sub={`${porEstado[3].valor} de ${acts.length}`} c="#2E8B57" />
            <Kpi t="Vencidas sin entregar" v={gen.vencidas} c={gen.vencidas ? "#C8102E" : undefined} />
            <Kpi t="Cumplimiento" v={gen.cumplimiento == null ? "—" : `${gen.cumplimiento}%`} sub="Entregadas a tiempo" />
          </div>
          <div className="grid lg:grid-cols-2 gap-4">
            <Caja titulo="Tareas programadas por empresa">
              <table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Empresa</th><th className="px-2 py-1.5">Tareas</th><th className="px-2 py-1.5 w-1/3"></th><th className="px-2 py-1.5 text-right">% avance</th></tr></thead>
                <tbody>{porEmpresa.map((x) => <tr key={x.nombre} className="border-t border-slate-100"><td className="px-2 py-1.5 font-medium text-slate-700">{x.nombre}</td><td className="px-2 py-1.5">{x.tareas}</td><td className="px-2 py-1.5"><div className="h-2 bg-slate-100 rounded"><div className="h-2 rounded bg-indigo-500" style={{ width: `${(x.tareas / porEmpresa[0].tareas) * 100}%` }} /></div></td><td className="px-2 py-1.5 text-right">{x.avance}%</td></tr>)}</tbody></table>
            </Caja>
            <Caja titulo="Estado de cumplimiento">
              <div style={{ height: 220 }}><ResponsiveContainer width="100%" height="100%"><PieChart><Pie data={porEstado.filter((e) => e.valor)} dataKey="valor" nameKey="nombre" cy="45%" outerRadius={70} label={({ percent }) => `${Math.round(percent * 100)}%`}>{porEstado.filter((e) => e.valor).map((e) => <Cell key={e.clave} fill={COLOR_ESTADO_ACT[e.clave]} />)}</Pie><Tooltip /><Legend wrapperStyle={{ fontSize: 12 }} /></PieChart></ResponsiveContainer></div>
            </Caja>
            <Caja titulo="Tareas programadas por área" ayuda="Según el área de la persona responsable">
              <div style={{ height: Math.max(220, porArea.length * 36 + 30) }}><ResponsiveContainer width="100%" height="100%"><BarChart data={porArea} layout="vertical" margin={{ left: 0, right: 28, top: 4, bottom: 4 }}><CartesianGrid strokeDasharray="3 3" horizontal={false} /><XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} /><YAxis type="category" dataKey="name" width={150} tick={{ fontSize: 11 }} tickFormatter={(t) => (String(t).length > 24 ? String(t).slice(0, 23) + "…" : t)} /><Tooltip formatter={(v) => [v, "Tareas"]} /><Bar dataKey="value" name="Tareas" label={{ position: "right", fontSize: 11 }}>{porArea.map((x, i) => <Cell key={x.name} fill={PALETA[i % PALETA.length]} />)}</Bar></BarChart></ResponsiveContainer></div>
            </Caja>
            <Caja titulo="Tareas por mes" ayuda="Según la fecha estimada de entrega">
              <div style={{ height: 220 }}><ResponsiveContainer width="100%" height="100%"><BarChart data={meses}><CartesianGrid strokeDasharray="3 3" vertical={false} /><XAxis dataKey="mes" tick={{ fontSize: 11 }} /><YAxis allowDecimals={false} tick={{ fontSize: 11 }} /><Tooltip /><Legend /><Bar dataKey="Programadas" fill="#6F6700" /><Bar dataKey="Finalizadas" fill="#2E8B57" /></BarChart></ResponsiveContainer></div>
            </Caja>
          </div>
        </div>
      ) : sub === "direccion" ? (
        <div className="space-y-4">
          <Caja titulo="Tareas por dirección y estado" ayuda="Dirección según el área de la persona responsable de la tarea">
            <div style={{ height: Math.max(180, porDireccion.length * 44 + 60) }}><ResponsiveContainer width="100%" height="100%"><BarChart data={porDireccion} layout="vertical" margin={{ left: 20, right: 30 }}><CartesianGrid strokeDasharray="3 3" horizontal={false} /><XAxis type="number" allowDecimals={false} tick={{ fontSize: 11 }} /><YAxis type="category" dataKey="nombre" width={150} tick={{ fontSize: 11 }} /><Tooltip /><Legend />
              <Bar dataKey="fin" name="Finalizadas" stackId="a" fill={COLOR_ESTADO_ACT.finalizada} /><Bar dataKey="rev" name="Por aprobar" stackId="a" fill={COLOR_ESTADO_ACT.en_revision} /><Bar dataKey="proc" name="En proceso" stackId="a" fill={COLOR_ESTADO_ACT.en_proceso} /><Bar dataKey="ini" name="Por iniciar" stackId="a" fill={COLOR_ESTADO_ACT.por_iniciar} /></BarChart></ResponsiveContainer></div>
          </Caja>
          <Caja titulo="Detalle por dirección">
            <div className="overflow-x-auto"><table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Dirección</th><th className="px-2 py-1.5">Tareas</th><th className="px-2 py-1.5">Finalizadas</th><th className="px-2 py-1.5">Por aprobar</th><th className="px-2 py-1.5">En proceso</th><th className="px-2 py-1.5">Por iniciar</th><th className="px-2 py-1.5">Vencidas</th><th className="px-2 py-1.5">% avance</th><th className="px-2 py-1.5">Cumplimiento</th></tr></thead>
              <tbody>{porDireccion.map((x) => <tr key={x.id || "s"} className="border-t border-slate-100"><td className="px-2 py-1.5 font-medium text-slate-700">{x.nombre}</td><td className="px-2 py-1.5">{x.n}</td><td className="px-2 py-1.5">{x.fin}</td><td className="px-2 py-1.5">{x.rev}</td><td className="px-2 py-1.5">{x.proc}</td><td className="px-2 py-1.5">{x.ini}</td><td className="px-2 py-1.5" style={{ color: x.venc ? "#C8102E" : undefined }}>{x.venc}</td><td className="px-2 py-1.5">{x.avance}%</td><td className="px-2 py-1.5">{x.cumpl == null ? "—" : `${x.cumpl}%`}</td></tr>)}</tbody></table></div>
          </Caja>
        </div>
      ) : sub === "proyectos" ? (
        <div className="space-y-4">
          <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
            <Kpi t="Proyectos" v={porProyecto.length} />
            <Kpi t="Por iniciar" v={estProy[0].valor} c={COL_PROY["Por iniciar"]} />
            <Kpi t="En proceso" v={estProy[1].valor} c={COL_PROY["En proceso"]} />
            <Kpi t="Finalizados" v={estProy[2].valor} c={COL_PROY["Finalizado"]} />
          </div>
          <div className="grid lg:grid-cols-3 gap-4">
            <Caja titulo="Estado de los proyectos">
              <div style={{ height: 220 }}><ResponsiveContainer width="100%" height="100%"><PieChart><Pie data={estProy.filter((e) => e.valor)} dataKey="valor" nameKey="nombre" cy="45%" outerRadius={70} label={({ percent }) => `${Math.round(percent * 100)}%`}>{estProy.filter((e) => e.valor).map((e) => <Cell key={e.nombre} fill={COL_PROY[e.nombre]} />)}</Pie><Tooltip /><Legend wrapperStyle={{ fontSize: 12 }} /></PieChart></ResponsiveContainer></div>
            </Caja>
            <div className="lg:col-span-2"><Caja titulo="% de avance por proyecto" ayuda="Promedio del avance de sus tareas">
              <div style={{ height: Math.max(220, porProyecto.length * 30 + 40) }}><ResponsiveContainer width="100%" height="100%"><BarChart data={porProyecto} layout="vertical" margin={{ left: 20, right: 30 }}><CartesianGrid strokeDasharray="3 3" horizontal={false} /><XAxis type="number" domain={[0, 100]} tick={{ fontSize: 11 }} /><YAxis type="category" dataKey="nombre" width={160} tick={{ fontSize: 11 }} /><Tooltip formatter={(v) => `${v}%`} /><Bar dataKey="avance" name="% avance" fill="#2F6FDE" /></BarChart></ResponsiveContainer></div>
            </Caja></div>
          </div>
          <Caja titulo="Detalle por proyecto">
            <div className="overflow-x-auto"><table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Proyecto</th><th className="px-2 py-1.5">Empresa</th><th className="px-2 py-1.5">Responsable</th><th className="px-2 py-1.5">Estado</th><th className="px-2 py-1.5">Tareas</th><th className="px-2 py-1.5">Finalizadas</th><th className="px-2 py-1.5">Vencidas</th><th className="px-2 py-1.5">% avance</th></tr></thead>
              <tbody>{porProyecto.map((x) => <tr key={x.id} className="border-t border-slate-100"><td className="px-2 py-1.5 font-medium text-slate-700">{x.nombre}</td><td className="px-2 py-1.5">{x.emp}</td><td className="px-2 py-1.5">{x.resp}</td><td className="px-2 py-1.5"><span className="inline-block w-2 h-2 rounded-full mr-1.5" style={{ background: COL_PROY[x.estado] }} />{x.estado}</td><td className="px-2 py-1.5">{x.n}</td><td className="px-2 py-1.5">{x.fin}</td><td className="px-2 py-1.5" style={{ color: x.venc ? "#C8102E" : undefined }}>{x.venc}</td><td className="px-2 py-1.5">{x.avance}%</td></tr>)}</tbody></table></div>
          </Caja>
        </div>
      ) : sub === "ranking" ? (
        <div className="space-y-4">
          <Caja titulo="Ranking (80% finalizadas, 20% en proceso)" ayuda="Puntuación de 0 a 100 = 80 × (tareas finalizadas ÷ total) + 20 × (tareas en proceso o por aprobar ÷ total)">
            <div style={{ height: Math.max(180, empleados.length * 38 + 40) }}><ResponsiveContainer width="100%" height="100%"><BarChart data={empleados} layout="vertical" margin={{ left: 20, right: 30 }}><CartesianGrid strokeDasharray="3 3" horizontal={false} /><XAxis type="number" domain={[0, 100]} tick={{ fontSize: 11 }} /><YAxis type="category" dataKey="nombre" width={170} tick={{ fontSize: 11 }} /><Tooltip formatter={(v) => [v, "Puntuación"]} /><Bar dataKey="puntos" name="Puntuación" fill="#2E8B57" /></BarChart></ResponsiveContainer></div>
          </Caja>
          <Caja titulo="Detalle por empleado">
            <div className="overflow-x-auto"><table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">#</th><th className="px-2 py-1.5">Empleado</th><th className="px-2 py-1.5">Tareas</th><th className="px-2 py-1.5">Finalizadas</th><th className="px-2 py-1.5">En proceso / por aprobar</th><th className="px-2 py-1.5">Por iniciar</th><th className="px-2 py-1.5">Vencidas</th><th className="px-2 py-1.5">Avance</th><th className="px-2 py-1.5 text-right">Puntuación</th></tr></thead>
              <tbody>{empleados.map((x, i) => <tr key={x.id} onClick={() => setSelEmp(selEmp === x.id ? null : x.id)} title="Clic para ver sus tareas" className={`border-t border-slate-100 cursor-pointer hover:bg-slate-50 ${selEmp === x.id ? "bg-indigo-50" : ""}`}><td className="px-2 py-1.5 text-slate-400">{i + 1}</td><td className="px-2 py-1.5 font-medium text-slate-700">{x.nombre}</td><td className="px-2 py-1.5">{x.n}</td><td className="px-2 py-1.5">{x.fin}</td><td className="px-2 py-1.5">{x.proc}</td><td className="px-2 py-1.5">{x.ini}</td><td className={`px-2 py-1.5 ${x.venc ? "text-rose-700 font-medium" : ""}`}>{x.venc}</td><td className="px-2 py-1.5">{x.avance}%</td><td className="px-2 py-1.5 text-right font-semibold">{x.puntos}</td></tr>)}</tbody></table></div>
            <div className="text-[11px] text-slate-400 mt-2">Haz clic en un empleado para ver sus tareas y proyectos.</div>
          </Caja>
          {selEmp !== null && (() => {
            const mias = datos.filter((d) => (d.a.responsableId || "") === selEmp).sort((x, y) => (actVencida(y.a) ? 1 : 0) - (actVencida(x.a) ? 1 : 0) || String(x.fecha).localeCompare(String(y.fecha)));
            const proyectosDe = new Set(mias.map((d) => d.p?.id).filter(Boolean)).size;
            return (
              <Caja titulo={`Tareas de ${nomUsr(selEmp)}`} ayuda={`${mias.length} tarea${mias.length === 1 ? "" : "s"} en ${proyectosDe} proyecto${proyectosDe === 1 ? "" : "s"} (con los filtros actuales)`}>
                <div className="flex justify-end -mt-1"><button onClick={() => setSelEmp(null)} className="text-xs text-slate-500 hover:text-slate-700">Cerrar ✕</button></div>
                <div className="overflow-x-auto"><table className="w-full text-xs mt-1"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Tarea</th><th className="px-2 py-1.5">Proyecto</th><th className="px-2 py-1.5">Empresa</th><th className="px-2 py-1.5">Estado</th><th className="px-2 py-1.5">Avance</th><th className="px-2 py-1.5">Fecha estimada</th></tr></thead>
                  <tbody>{mias.map((d) => <tr key={d.a.id} className="border-t border-slate-100"><td className="px-2 py-1.5 font-medium text-slate-700">{d.a.descripcion}</td><td className="px-2 py-1.5">{d.p?.nombre || "—"}</td><td className="px-2 py-1.5">{nomEmp(d.emp)}</td><td className="px-2 py-1.5 whitespace-nowrap"><span className="inline-block w-2 h-2 rounded-full mr-1.5" style={{ background: COLOR_ESTADO_ACT[d.a.estado] }} />{ESTADOS_ACT[d.a.estado]?.label || d.a.estado}{actVencida(d.a) && <span className="ml-1.5 text-rose-700 font-semibold">· Vencida</span>}</td><td className="px-2 py-1.5">{Math.round(Number(d.a.avance) || 0)}%</td><td className="px-2 py-1.5 whitespace-nowrap">{d.fecha ? fechaCortaRep(d.fecha) : "—"}</td></tr>)}</tbody></table></div>
              </Caja>
            );
          })()}
        </div>
      ) : (
        <div className="space-y-4">
          <div className="grid lg:grid-cols-3 gap-4">
            <Caja titulo="% Avance de tareas" ayuda="Promedio del % de avance de cada tarea"><Gauge valor={prom(acts)} /></Caja>
            <div className="lg:col-span-2"><Caja titulo="Avance por estado">
              <table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Estado</th><th className="px-2 py-1.5">Tareas</th><th className="px-2 py-1.5 text-right">% avance</th></tr></thead>
                <tbody>{porEstado.map((e) => <tr key={e.clave} className="border-t border-slate-100"><td className="px-2 py-1.5"><span className="inline-block w-2 h-2 rounded-full mr-2" style={{ background: COLOR_ESTADO_ACT[e.clave] }} />{e.nombre}</td><td className="px-2 py-1.5">{e.valor}</td><td className="px-2 py-1.5 text-right">{e.valor ? `${e.avance}%` : "—"}</td></tr>)}
                  <tr className="border-t border-slate-300 font-semibold"><td className="px-2 py-1.5">Total</td><td className="px-2 py-1.5">{acts.length}</td><td className="px-2 py-1.5 text-right">{prom(acts)}%</td></tr></tbody></table>
            </Caja></div>
          </div>
          <Caja titulo="Total de tareas por empleado" ayuda="El % de avance de cada tarea aparece en la columna de su estado">
            <div className="overflow-x-auto"><table className="w-full text-xs mt-2"><thead><tr className="text-left text-slate-500 bg-slate-100"><th className="px-2 py-1.5">Responsable</th><th className="px-2 py-1.5">Tarea</th>{porEstado.slice().reverse().map((e) => <th key={e.clave} className="px-2 py-1.5 text-center">{e.nombre}</th>)}<th className="px-2 py-1.5 text-center">Total</th></tr></thead>
              <tbody>{empleados.flatMap((emp) => datos.filter((d) => (d.a.responsableId || "") === emp.id).sort((x, y) => (x.a.fechaEstimada || "").localeCompare(y.a.fechaEstimada || "")).map((d, i) => (
                <tr key={d.a.id} className={`border-t ${i === 0 ? "border-slate-300" : "border-slate-100"}`}><td className="px-2 py-1.5 font-medium text-slate-700 align-top">{i === 0 ? emp.nombre : ""}</td><td className="px-2 py-1.5">{d.a.descripcion}</td>{["finalizada", "en_revision", "en_proceso", "por_iniciar"].map((k) => <td key={k} className="px-2 py-1.5 text-center text-slate-600">{d.a.estado === k ? `${avanceDe(d.a)} %` : "—"}</td>)}<td className="px-2 py-1.5 text-center font-semibold">{avanceDe(d.a)} %</td></tr>)))}</tbody></table></div>
          </Caja>
        </div>
      )}
    </div>
  );
}

function PantallaEstadisticasSeguimiento({ proyectos, actividades, empresas, usuarios, areas, currentUser, puedeGestionar, puedeVerTodos }) {
  const yo = currentUser.id;
  const esMio = (p) => p.creadoPor === yo || p.responsableId === yo;
  const visibles = puedeVerTodos ? proyectos : proyectos.filter((p) => esMio(p) || p.directorId === yo || actividades.some((a) => a.proyectoId === p.id && (a.responsableId === yo || a.directorId === yo)));
  const filas = visibles.flatMap((p) => { const acts = actividades.filter((a) => a.proyectoId === p.id); return ((puedeGestionar || puedeVerTodos || p.directorId === yo || esMio(p)) ? acts : acts.filter((a) => a.responsableId === yo || a.directorId === yo)).map((a) => ({ a, p })); });
  return (
    <div>
      <div className="flex items-center gap-2 mb-1"><BarChart3 size={20} className="text-indigo-600" /><h2 className="text-lg font-semibold text-slate-800">Estadísticas de seguimiento</h2></div>
      <p className="text-sm text-slate-500 mb-4">Avance, ranking y cumplimiento de las tareas{puedeVerTodos ? "" : " en las que participas"}.</p>
      <EstadisticasSeguimiento filas={filas} empresas={empresas} usuarios={usuarios} areas={areas} />
    </div>
  );
}

function ProyectosActividades({ proyectos, actividades, empresas, usuarios, areas = [], currentUser, puedeGestionar, puedeCrear, puedeVerTodos, puedeConfigurarResumen, parametros = [], guardarParametro, onGuardarProyecto, onEliminarProyecto, onGuardarActividad, onGuardarActividades, onEliminarActividad, proyectoInicial }) {
  const { mostrar: mostrarToast } = useToast();
  const yo = currentUser.id;
  const [abiertoId, setAbiertoId] = useState(proyectoInicial || null);
  useEffect(() => { if (proyectoInicial) setAbiertoId(proyectoInicial); }, [proyectoInicial]);
  const [vista, setVista] = useState("proyectos"); // proyectos | tareas
  const [fl, setFl] = useState(FILTROS_VACIOS);       // filtros de la lista de proyectos y de tareas
  const [flDet, setFlDet] = useState(FILTROS_VACIOS); // filtros de las tareas dentro de un proyecto
  const [desplegados, setDesplegados] = useState({});
  const [alcanceActs, setAlcanceActs] = useState(puedeGestionar || puedeVerTodos ? "todas" : "mias");
  const cambiarVista = (k) => { setVista(k); setFl({ ...fl, estado: "" }); };
  const [editandoProy, setEditandoProy] = useState(null);
  const [editandoAct, setEditandoAct] = useState(null);
  const [completando, setCompletando] = useState(null);
  const [reabriendo, setReabriendo] = useState(null);
  const [guardando, setGuardando] = useState(false);
  const [diaResumen, setDiaResumen] = useState(null);
  const [horaResumen, setHoraResumen] = useState(null);
  const clsC = "w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm";
  const usuariosOrd = [...usuarios].sort((a, b) => a.nombre.localeCompare(b.nombre));
  const opcionesUsuarios = usuariosOrd.map((u) => ({ value: u.id, label: u.nombre }));
  const nombreUsuario = (id) => usuarios.find((u) => u.id === id)?.nombre || "Sin asignar";
  const nombreEmpresa = (id) => empresas.find((e) => e.id === id)?.nombre || "—";
  const esAdminOCompras = currentUser.rol === "Administrador" || currentUser.rol === "Compras" || usuarios.find((u) => u.id === currentUser.id)?.borrarProyectos === "si"; // también quien tenga la casilla «Puede borrar proyectos y tareas» en Catálogo → Usuarios

  const visibles = puedeVerTodos ? proyectos : proyectos.filter((p) => p.creadoPor === yo || p.responsableId === yo || p.directorId === yo || actividades.some((a) => a.proyectoId === p.id && (a.responsableId === yo || a.directorId === yo)));
  const actsDe = (pid) => actividades.filter((a) => a.proyectoId === pid);
  const proyecto = abiertoId ? proyectos.find((p) => p.id === abiertoId) : null;
  const formTareaSuelta = (proyectoId) => setEditandoAct({ proyectoId, empresaId: proyectos.find((x) => x.id === proyectoId)?.empresaId || "", fechaInicio: hoyLocalISO(), directorId: proyectos.find((x) => x.id === proyectoId)?.directorId || __directorPorArea[currentUser.areaId] || "", anioEjecucion: proyectos.find((x) => x.id === proyectoId)?.anioEjecucion || new Date().getFullYear(), descripcion: "", responsableId: yo, desafio: "medio", fechaEstimada: "", avance: 0, observaciones: "", adjuntos: [], repetir: false, frecuencia: "mensual", veces: 12 });
  const nombreTareasSueltas = `Tareas sueltas — ${currentUser.nombre}`;
  const proyectoSuelto = proyectos.find((x) => x.creadoPor === yo && x.nombre === nombreTareasSueltas);
  // al crear el proyecto la base le asigna su propio id; por eso se espera a que aparezca en la lista y se usa ese id real
  const [esperandoSuelto, setEsperandoSuelto] = useState(false);
  useEffect(() => {
    if (!esperandoSuelto) return;
    if (proyectoSuelto) { setEsperandoSuelto(false); formTareaSuelta(proyectoSuelto.id); return; }
    const t = setTimeout(() => { setEsperandoSuelto(false); mostrarToast("No se pudo preparar el espacio de tareas sueltas. Inténtalo de nuevo.", "alerta"); }, 8000);
    return () => clearTimeout(t);
  }, [esperandoSuelto, proyectoSuelto?.id]); // eslint-disable-line react-hooks/exhaustive-deps

  // ---------- filtros (proyecto, responsable, empresa, estado y rango de fechas) ----------
  const coincide = (texto, q) => !String(q || "").trim() || textoSinTildes(texto || "").includes(textoSinTildes(q));
  const areaDeUsr = (id) => areas.find((a) => a.id === usuarios.find((u) => u.id === id)?.areaId)?.direccion || "";
  const filtraProyecto = (p, acts, v) => coincide(p.nombre, v.proyecto) && (!String(v.tarea).trim() || acts.some((a) => coincide(a.descripcion, v.tarea))) && (!v.empresa || p.empresaId === v.empresa || acts.some((a) => a.empresaId === v.empresa)) && (!v.anio || String(p.anioEjecucion) === String(v.anio) || acts.some((a) => String(a.anioEjecucion) === String(v.anio)))
    && (!v.responsable || [p.responsableId, ...acts.map((a) => a.responsableId)].includes(v.responsable))
    && (!v.direccion || [p.responsableId, ...acts.map((a) => a.responsableId)].some((id) => areaDeUsr(id) === v.direccion))
    && (!v.desde || !p.fechaFin || p.fechaFin >= v.desde) && (!v.hasta || !p.fechaInicio || p.fechaInicio <= v.hasta);
  const filtraActividad = (a, p, v) => coincide(p?.nombre, v.proyecto) && coincide(a.descripcion, v.tarea) && (!v.empresa || (a.empresaId || p?.empresaId) === v.empresa) && (!v.anio || String(a.anioEjecucion || p?.anioEjecucion) === String(v.anio)) && (!v.responsable || a.responsableId === v.responsable) && (!v.direccion || areaDeUsr(a.responsableId) === v.direccion)
    && (!v.desde || (a.fechaEstimada || "") >= v.desde) && (!v.hasta || (a.fechaEstimada || "") <= v.hasta) && (!v.estado || a.estado === v.estado);
  // función (no componente) para que los campos no pierdan el cursor al escribir
  const responsablesDe = (ids) => [...new Set(ids.filter(Boolean))].sort((x, y) => nombreUsuario(x).localeCompare(nombreUsuario(y), "es"));
  const aniosProy = (extra) => [...new Set([...proyectos.map((x) => x.anioEjecucion).filter(Boolean), ...actividades.map((x) => x.anioEjecucion).filter(Boolean), new Date().getFullYear(), new Date().getFullYear() + 1, extra].filter(Boolean).map(Number))].sort();
  const renderFiltros = (v, setV, { proyecto: conProyecto = true, empresa: conEmpresa = true, estados = [], fechas = "Fecha", responsables = [] } = {}) => {
    const set = (k, x) => setV({ ...v, [k]: x });
    const hay = Object.values(v).some(Boolean);
    const cls = "w-full border border-slate-200 rounded-lg px-2.5 py-1.5 text-sm bg-white";
    return (
      <FiltrosPlegables activos={hay} className="bg-white rounded-xl border border-slate-200 p-3 flex flex-wrap items-end gap-3">
        {conProyecto && <div className="flex-1 min-w-[150px]"><label className="text-[11px] text-slate-500">Proyecto</label><input value={v.proyecto} onChange={(e) => set("proyecto", e.target.value)} placeholder="Buscar proyecto…" className={cls} /></div>}
        <div className="flex-1 min-w-[150px]"><label className="text-[11px] text-slate-500">Tarea</label><input value={v.tarea} onChange={(e) => set("tarea", e.target.value)} placeholder="Buscar tarea…" className={cls} /></div>
        <div className="flex-1 min-w-[150px]"><label className="text-[11px] text-slate-500">Responsable</label><select value={v.responsable} onChange={(e) => set("responsable", e.target.value)} className={cls}><option value="">Todos</option>{responsables.map((id) => <option key={id} value={id}>{nombreUsuario(id)}</option>)}</select></div>
        <div className="min-w-[150px]"><label className="text-[11px] text-slate-500">Dirección</label><select value={v.direccion || ""} onChange={(e) => set("direccion", e.target.value)} className={cls}><option value="">Todas</option>{DIRECCIONES.map((d) => <option key={d} value={d}>{d}</option>)}</select></div>
        {conEmpresa && <div className="min-w-[130px]"><label className="text-[11px] text-slate-500">Empresa</label><select value={v.empresa} onChange={(e) => set("empresa", e.target.value)} className={cls}><option value="">Todas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>}
        {conEmpresa && <div className="min-w-[110px]"><label className="text-[11px] text-slate-500">Año de ejecución</label><select value={v.anio} onChange={(e) => set("anio", e.target.value)} className={cls}><option value="">Todos</option>{aniosProy().map((y) => <option key={y} value={y}>{y}</option>)}</select></div>}
        <div className="min-w-[130px]"><label className="text-[11px] text-slate-500">Estado</label><select value={v.estado} onChange={(e) => set("estado", e.target.value)} className={cls}><option value="">Todos</option>{estados.map(([k, l]) => <option key={k} value={k}>{l}</option>)}</select></div>
        <div className="min-w-[270px]"><label className="text-[11px] text-slate-500">{fechas}</label>
          <div className="flex items-center gap-1.5"><input type="date" title="Desde" value={v.desde} onChange={(e) => set("desde", e.target.value)} className={`${cls} flex-1 min-w-0`} /><span className="text-xs text-slate-400">a</span><input type="date" title="Hasta" min={v.desde || undefined} value={v.hasta} onChange={(e) => set("hasta", e.target.value)} className={`${cls} flex-1 min-w-0`} /></div></div>
        {hay && <button onClick={() => setV(FILTROS_VACIOS)} className="text-xs text-indigo-600 underline pb-2">Limpiar filtros</button>}
      </FiltrosPlegables>
    );
  };

  const esMio = (p) => p.creadoPor === yo || p.responsableId === yo;
  const puedeCrearActs = () => true; // cualquier usuario puede crear y asignar tareas; por defecto el responsable es quien está en la app
  const puedeEditarTodo = (p) => puedeGestionar || p.directorId === yo || esMio(p);
  const puedeAprobar = (p, a) => a.estado === "en_revision" && (currentUser.rol === "Administrador" || directorDe(a, p) === yo) && (a.responsableId !== yo || currentUser.rol === "Administrador");
  const puedeCompletar = (p, a) => actPendiente(a) && (a.responsableId === yo || puedeEditarTodo(p));

  const correo = (usuario, p, asunto, titulo, parrafos, datos) => {
    if (!usuario?.email || usuario.id === yo) return;
    const emp = empresas.find((e) => e.id === p?.empresaId);
    Promise.resolve(enviarCorreo(usuario.email, asunto, plantillaCorreo({ empresas: emp ? [emp] : [], titulo, saludo: `Hola ${usuario.nombre},`, parrafos, datos, boton: { texto: "Abrir en la aplicación", url: `${URL_APP}#/proyectos` } }))).catch(() => {});
  };
  const evento = (tipo, nota) => ({ id: nextId(), fecha: ahoraISO(), tipo, por: currentUser.nombre, nota: nota || "" });
  const guardarAct = (a) => onGuardarActividad(a);

  // ---------- acciones sobre una tarea ----------
  const confirmarCompletada = async () => {
    const { a, fecha, nota } = completando; const p = proyectos.find((x) => x.id === a.proyectoId);
    if (!fecha) { mostrarToast("Indica la fecha real de entrega.", "alerta"); return; }
    setGuardando(true);
    const director = usuarios.find((u) => u.id === directorDe(a, p));
    const sinRevision = !director;
    await guardarAct({ ...a, estado: sinRevision ? "finalizada" : "en_revision", avance: 100, fechaReal: fecha, observaciones: nota || a.observaciones || "", historial: [...(a.historial || []), evento("completada", nota), ...(sinRevision ? [evento("aprobada", "Proyecto sin director asignado: se aprobó automáticamente")] : [])] });
    if (director) correo(director, { ...p, empresaId: a.empresaId || p?.empresaId }, `Tarea por aprobar: ${a.descripcion}`, "Una tarea espera tu aprobación", [`<b>${escaparHtml(nombreUsuario(a.responsableId))}</b> marcó como completada una tarea del proyecto «${escaparHtml(p.nombre)}». Revísala y apruébala, o reábrela con un motivo.`], [["Tarea", a.descripcion], ["Fecha estimada", fechaCortaRep(a.fechaEstimada)], ["Entregada", fechaCortaRep(fecha)], ["Comentario", nota]]);
    setGuardando(false); setCompletando(null);
    mostrarToast(sinRevision ? "Tarea finalizada (no tiene director asignado, no requiere aprobación)" : `Tarea enviada a aprobación de ${director.nombre}`);
  };
  const aprobar = async (a) => {
    setGuardando(true);
    await guardarAct({ ...a, estado: "finalizada", avance: 100, historial: [...(a.historial || []), evento("aprobada")] });
    setGuardando(false); mostrarToast("Tarea aprobada");
  };
  const confirmarReapertura = async () => {
    const { a, motivo, nueva } = reabriendo; const p = proyectos.find((x) => x.id === a.proyectoId);
    if (!motivo.trim()) { mostrarToast("Escribe el motivo del rechazo.", "alerta"); return; }
    setGuardando(true);
    await guardarAct({ ...a, estado: "en_proceso", avance: Math.min(Number(a.avance) || 0, 90), fechaReal: "", fechaEstimada: nueva || a.fechaEstimada, reaperturas: (a.reaperturas || 0) + 1, historial: [...(a.historial || []), evento("reabierta", motivo.trim())] });
    correo(usuarios.find((u) => u.id === a.responsableId), { ...p, empresaId: a.empresaId || p?.empresaId }, `Tarea rechazada: ${a.descripcion}`, "Tu tarea fue rechazada", [`<b>${escaparHtml(currentUser.nombre)}</b> rechazó una tarea del proyecto «${escaparHtml(p?.nombre)}».`], [["Tarea", a.descripcion], ["Motivo", motivo.trim()], ["Nueva fecha estimada", nueva ? fechaCortaRep(nueva) : ""]]);
    setGuardando(false); setReabriendo(null); mostrarToast("Tarea rechazada — se le avisó al responsable");
  };

  // ---------- guardar proyecto ----------
  const guardarProyecto = async () => {
    const f = editandoProy;
    if (!f.nombre.trim() || !f.empresaId) { mostrarToast("Falta el nombre o la empresa del proyecto.", "alerta"); return; }
    if (f.fechaInicio && f.fechaFin && f.fechaFin < f.fechaInicio) { mostrarToast("La fecha de fin no puede ser anterior a la fecha de inicio.", "alerta"); return; }
    if (!f.id && ((f.fechaInicio && f.fechaInicio < hoyLocalISO()) || (f.fechaFin && f.fechaFin < hoyLocalISO()))) { mostrarToast("Las fechas de un proyecto nuevo no pueden ser anteriores a hoy.", "alerta"); return; }
    setGuardando(true);
    const { id, ...resto } = f;
    const r = await onGuardarProyecto(f.id ? f : { ...resto, id: nextId(), creadoPor: yo });
    const err = r?.error || (r && !("id" in r) && r.message ? r : null);
    if (err) { setGuardando(false); mostrarToast(`No se pudo guardar el proyecto: ${err.message || "error desconocido"}`, "alerta"); return; }
    setGuardando(false); setEditandoProy(null);
    mostrarToast(f.id ? "Proyecto actualizado" : "Proyecto creado — ahora agrega sus tareas");
  };
  const eliminarProyecto = async (p) => {
    if (!window.confirm(`¿Eliminar el proyecto «${p.nombre}» y todas sus tareas? No se puede deshacer.`)) return;
    for (const a of actsDe(p.id)) await onEliminarActividad(a.id);
    await onEliminarProyecto(p.id); setAbiertoId(null); mostrarToast("Proyecto eliminado");
  };

  // ---------- guardar tarea (una o varias repetidas) ----------
  const frecDe = (v) => FRECUENCIAS_ACT.find((f) => f.value === v) || FRECUENCIAS_ACT[3];
  const fechasPrevia = (f) => {
    if (!f?.repetir || !f.fechaEstimada) return f?.fechaEstimada ? [f.fechaEstimada] : [];
    const n = Math.max(1, Math.min(60, parseInt(f.veces, 10) || 1)); const fr = frecDe(f.frecuencia);
    return Array.from({ length: n }, (_, i) => fechaSerieAct(f.fechaEstimada, fr, i));
  };
  const nombreRepetida = (f, fecha, i, n) => (n === 1 ? f.descripcion.trim() : frecDe(f.frecuencia).value === "mensual" ? `${f.descripcion.trim()} — ${NOMBRES_MES[fechaDeISOLocal(fecha).getMonth()]} ${fechaDeISOLocal(fecha).getFullYear()}` : `${f.descripcion.trim()} — ${i + 1} de ${n}`);
  const guardarActividad = async () => {
    const f = editandoAct; const p = proyectos.find((x) => x.id === f.proyectoId);
    if (!f.descripcion.trim() || !f.responsableId || !f.fechaEstimada) { mostrarToast("Faltan la descripción, el responsable o la fecha estimada.", "alerta"); return; }
    if (!f.id && !f.fechaInicio) { mostrarToast("Falta la fecha de inicio de la tarea.", "alerta"); return; }
    if (!f.id && (f.fechaInicio < hoyLocalISO() || f.fechaEstimada < hoyLocalISO())) { mostrarToast("Las fechas de una tarea nueva no pueden ser anteriores a hoy.", "alerta"); return; }
    if (f.fechaInicio && f.fechaEstimada < f.fechaInicio) { mostrarToast("La fecha de entrega no puede ser anterior a la fecha de inicio.", "alerta"); return; }
    setGuardando(true);
    if (f.id) {
      const { repetir, frecuencia, veces, ...resto } = f;
      await guardarAct({ ...resto, avance: actEntregada(resto) ? 100 : resto.avance, estado: resto.estado === "por_iniciar" && Number(resto.avance) > 0 ? "en_proceso" : resto.estado, historial: [...(resto.historial || []), evento("editada")] });
      mostrarToast("Tarea actualizada");
    } else {
      const fechas = fechasPrevia(f); const serieId = fechas.length > 1 ? nextId() : null;
      const lote = fechas.map((fecha, i) => ({ id: nextId(), proyectoId: f.proyectoId, empresaId: f.empresaId || p?.empresaId || "", anioEjecucion: f.anioEjecucion || p?.anioEjecucion || new Date().getFullYear(), directorId: f.directorId || "", descripcion: nombreRepetida(f, fecha, i, fechas.length), desafio: f.desafio, responsableId: f.responsableId, fechaInicio: f.fechaInicio ? sumaDiasISO(fecha, -Math.max(0, diasEntreISO(f.fechaInicio, f.fechaEstimada))) : "", fechaEstimada: fecha, fechaReal: "", avance: 0, estado: "por_iniciar", observaciones: f.observaciones || "", adjuntos: f.adjuntos || [], serieId, nroSerie: serieId ? i + 1 : null, reaperturas: 0, historial: [evento("creada")] }));
      if (lote.length === 1) await guardarAct(lote[0]); else await onGuardarActividades(lote);
      const resp = usuarios.find((u) => u.id === f.responsableId);
      correo(resp, { ...p, empresaId: f.empresaId || p?.empresaId }, lote.length === 1 ? `Nueva tarea asignada: ${lote[0].descripcion}` : `Se te asignaron ${lote.length} tareas: ${f.descripcion.trim()}`, lote.length === 1 ? "Se te asignó una tarea" : `Se te asignaron ${lote.length} tareas`, [`<b>${escaparHtml(currentUser.nombre)}</b> te asignó ${lote.length === 1 ? "una tarea" : `${lote.length} tareas`} en el proyecto «${escaparHtml(p?.nombre)}».`], [["Tarea", f.descripcion.trim()], ["Primera fecha", fechaCortaRep(lote[0].fechaEstimada)], ["Última fecha", lote.length > 1 ? fechaCortaRep(lote[lote.length - 1].fechaEstimada) : ""], ["Veces", lote.length > 1 ? String(lote.length) : ""]]);
      mostrarToast(lote.length === 1 ? "Tarea creada" : `${lote.length} tareas creadas`);
    }
    setGuardando(false); setEditandoAct(null);
  };
  const eliminarActividad = async (a) => { if (!window.confirm(`¿Eliminar la tarea «${a.descripcion}»?`)) return; await onEliminarActividad(a.id); mostrarToast("Tarea eliminada"); };

  // ---------- resumen semanal (día y hora) ----------
  const valParam = (clave, defecto) => parametros.find((x) => x.clave === clave)?.valor ?? defecto;
  const guardarResumen = async () => {
    const pares = [["proyectos_resumen_dia", diaResumen ?? valParam("proyectos_resumen_dia", 1)], ["proyectos_resumen_hora", horaResumen ?? valParam("proyectos_resumen_hora", 7)]];
    for (const [clave, valor] of pares) {
      const actual = parametros.find((x) => x.clave === clave);
      if (actual && actual.valor === Number(valor)) continue;
      const r = await guardarParametro({ ...(actual || { clave }), valor: Number(valor) });
      if (r instanceof Error) { mostrarToast(`No se pudo guardar: ${r.message}`, "alerta"); return; }
    }
    mostrarToast("Día y hora del resumen semanal guardados");
  };

  // =================== PANTALLAS ===================
  const Tarjeta = ({ titulo, valor, sub, tono }) => (
    <div className="bg-white rounded-xl border border-slate-200 p-4">
      <div className="text-xs text-slate-500">{titulo}</div>
      <div className={`text-2xl font-bold mt-1 ${tono === "rojo" ? "text-rose-700" : tono === "amarillo" ? "text-amber-700" : tono === "verde" ? "text-emerald-700" : "text-slate-800"}`}>{valor}</div>
      {sub && <div className="text-[11px] text-slate-400 mt-0.5">{sub}</div>}
    </div>
  );
  const ChipCumpl = ({ n }) => { const t = tonoCumplimiento(n); const e = ESTILO_SEMAFORO[t]; return <span className={`inline-flex items-center gap-1.5 text-xs font-medium border rounded-full px-2 py-0.5 ${e.chip}`}><span className={`w-2 h-2 rounded-full ${e.dot}`} />{n == null ? "Sin entregas aún" : `Cumplimiento ${n}%`}</span>; };
  const Barra = ({ n }) => <div className="flex items-center gap-2"><div className="flex-1 h-2 bg-slate-100 rounded-full overflow-hidden"><div className="h-full bg-indigo-600" style={{ width: `${Math.max(0, Math.min(100, n))}%` }} /></div><span className="text-xs font-medium text-slate-600 w-9 text-right">{n}%</span></div>;

  // ---- formulario de proyecto ----
  if (editandoProy) {
    const f = editandoProy; const set = (k, v) => setEditandoProy({ ...f, [k]: v });
    return (
      <div className="space-y-4">
        <button onClick={() => setEditandoProy(null)} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver</button>
        <div className="bg-white rounded-xl border border-slate-200 p-6">
          <h2 className="text-lg font-semibold text-slate-800 mb-5">{f.id ? "Editar proyecto" : "Nuevo proyecto"}</h2>
          <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
            <div className="md:col-span-2"><label className="text-xs font-medium text-slate-500">Nombre del proyecto *</label><input value={f.nombre} onChange={(e) => set("nombre", e.target.value)} placeholder="Ej. Servicios públicos 2027" className={clsC} /></div>
            <div><label className="text-xs font-medium text-slate-500">Empresa *</label><select value={f.empresaId} onChange={(e) => set("empresaId", e.target.value)} className={clsC}><option value="">Elegir…</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
            <div><label className="text-xs font-medium text-slate-500">Descripción</label><input value={f.descripcion} onChange={(e) => set("descripcion", e.target.value)} className={clsC} /></div>
            <div><label className="text-xs font-medium text-slate-500">Responsable del proyecto</label><div className="mt-1"><SelectorBuscable opciones={opcionesUsuarios} value={f.responsableId} onChange={(v) => set("responsableId", v)} placeholder="Buscar persona…" /></div><div className="text-[11px] text-slate-400 mt-1">Por defecto eres tú; puedes asignar a otra persona.</div></div>
            {puedeGestionar ? (
              <>
                <div><label className="text-xs font-medium text-slate-500">Director (aprueba o rechaza las tareas)</label><div className="mt-1"><SelectorBuscable opciones={opcionesUsuarios} value={f.directorId} onChange={(v) => set("directorId", v)} placeholder="Buscar persona…" /></div><div className="text-[11px] text-slate-400 mt-1">Sin director, las tareas se finalizan solas al completarlas.</div></div>
              </>
            ) : (
              <>
                <div><label className="text-xs font-medium text-slate-500">Director (aprueba o rechaza las tareas)</label><div className={`${clsC} bg-slate-50 text-slate-700`}>{f.directorId ? nombreUsuario(f.directorId) : "Sin director asignado"}</div><div className="text-[11px] text-slate-400 mt-1">{f.directorId ? "Es el director asignado a tu área." : "Tu área no tiene director asignado (Catálogo → Áreas): las tareas se finalizan solas al completarlas."}</div></div>
              </>
            )}
            <div><label className="text-xs font-medium text-slate-500">Año de ejecución</label><select value={f.anioEjecucion || ""} onChange={(e) => set("anioEjecucion", e.target.value ? Number(e.target.value) : "")} className={clsC}><option value="">Sin definir</option>{aniosProy(f.anioEjecucion).concat(new Date().getFullYear() + 2).filter((y, i, arr) => arr.indexOf(y) === i).sort().map((y) => <option key={y} value={y}>{y}</option>)}</select><div className="text-[11px] text-slate-400 mt-1">Año al que corresponde el trabajo (ej. cierres 2027), aunque se empiece antes.</div></div>
            <div><label className="text-xs font-medium text-slate-500">Fecha de inicio</label><input type="date" min={f.id ? undefined : hoyLocalISO()} value={f.fechaInicio} onChange={(e) => set("fechaInicio", e.target.value)} className={clsC} /></div>
            <div><label className="text-xs font-medium text-slate-500">Fecha de fin</label><input type="date" min={f.fechaInicio || (f.id ? undefined : hoyLocalISO())} value={f.fechaFin} onChange={(e) => set("fechaFin", e.target.value)} className={clsC} /></div>
          </div>
          <div className="flex justify-end gap-2 mt-6">
            <button onClick={() => setEditandoProy(null)} className="text-sm text-slate-500 px-3 py-2">Cancelar</button>
            <button disabled={guardando} onClick={guardarProyecto} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">{guardando ? "Guardando..." : "Guardar proyecto"}</button>
          </div>
        </div>
      </div>
    );
  }

  // ---- formulario de tarea ----
  if (editandoAct) {
    const f = editandoAct; const set = (k, v) => setEditandoAct({ ...f, [k]: v }); const p = proyectos.find((x) => x.id === f.proyectoId);
    const fechas = fechasPrevia(f); const total = fechas.length;
    const soloAvance = !!f.id && !puedeEditarTodo(p);
    return (
      <div className="space-y-4">
        <button onClick={() => setEditandoAct(null)} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a Seguimiento</button>
        <div className="grid grid-cols-1 xl:grid-cols-3 gap-4">
          <div className="xl:col-span-2 min-w-0 bg-white rounded-xl border border-slate-200 p-6">
            <h2 className="text-lg font-semibold text-slate-800 mb-5">{f.id ? "Editar tarea" : "Nueva tarea"}</h2>
            <div className="grid grid-cols-1 md:grid-cols-2 gap-4">
              <div className="md:col-span-2"><label className="text-xs font-medium text-slate-500">Descripción *</label><input disabled={soloAvance} value={f.descripcion} onChange={(e) => set("descripcion", e.target.value)} placeholder="Ej. Pago de servicios públicos (energía, agua, gas)" className={clsC} /></div>
              <div><label className="text-xs font-medium text-slate-500">Responsable *</label><div className="mt-1"><SelectorBuscable disabled={soloAvance} opciones={opcionesUsuarios} value={f.responsableId} onChange={(v) => set("responsableId", v)} placeholder="Buscar persona…" /></div></div>
              <div><label className="text-xs font-medium text-slate-500">Nivel de desafío</label><div className="flex gap-2 mt-1">{DESAFIOS_ACT.map((d) => <button key={d.value} type="button" disabled={soloAvance} onClick={() => set("desafio", d.value)} className={`flex-1 text-sm border rounded-lg py-2 ${f.desafio === d.value ? "border-indigo-600 bg-indigo-50 text-indigo-700 font-medium" : "border-slate-200 text-slate-600"}`}>{d.label}</button>)}</div></div>
              <div><label className="text-xs font-medium text-slate-500">Empresa</label><select value={f.empresaId || p?.empresaId || ""} onChange={(e) => set("empresaId", e.target.value)} className={clsC}>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
              <div><label className="text-xs font-medium text-slate-500">Año de ejecución</label><select value={f.anioEjecucion || ""} onChange={(e) => set("anioEjecucion", e.target.value ? Number(e.target.value) : "")} className={clsC}>{aniosProy(f.anioEjecucion).concat(new Date().getFullYear() + 2).filter((y, i, arr) => arr.indexOf(y) === i).sort().map((y) => <option key={y} value={y}>{y}</option>)}</select></div>
              <div><label className="text-xs font-medium text-slate-500">Director (aprueba o rechaza la tarea)</label><div className={`${clsC} bg-slate-50 text-slate-700`}>{f.directorId ? nombreUsuario(f.directorId) : "Sin director asignado"}</div><div className="text-[11px] text-slate-400 mt-1">{f.directorId ? "Es el director del proyecto y no se puede cambiar aquí." : "El proyecto no tiene director: la tarea se finaliza sola al completarla."}</div></div>
              <div><label className="text-xs font-medium text-slate-500">{f.id || !f.repetir ? "Fecha de inicio *" : "Fecha de inicio de la primera *"}</label><input type="date" disabled={soloAvance} min={f.id ? undefined : hoyLocalISO()} value={f.fechaInicio || ""} onChange={(e) => { const v = e.target.value; setEditandoAct({ ...f, fechaInicio: v, fechaEstimada: f.fechaEstimada && v && f.fechaEstimada < v ? v : f.fechaEstimada }); }} className={clsC} /></div>
              <div><label className="text-xs font-medium text-slate-500">{f.id || !f.repetir ? "Fecha estimada de entrega *" : "Primera fecha estimada *"}</label><input type="date" disabled={soloAvance} min={f.fechaInicio || (f.id ? undefined : hoyLocalISO())} value={f.fechaEstimada} onChange={(e) => set("fechaEstimada", e.target.value)} className={clsC} /></div>
              {f.id && <div><label className="text-xs font-medium text-slate-500">% de avance</label><input type="number" min="0" max="100" value={actEntregada(f) ? 100 : f.avance} disabled={actEntregada(f)} title={actEntregada(f) ? "Una tarea entregada o finalizada está al 100 %" : undefined} onChange={(e) => set("avance", Math.max(0, Math.min(100, Number(e.target.value) || 0)))} className={clsC} /></div>}
            </div>
            {!f.id && (
              <div className="mt-4 border border-slate-200 bg-slate-50 rounded-lg p-4">
                <label className="flex items-center gap-2 text-sm font-medium text-slate-700"><input type="checkbox" checked={!!f.repetir} onChange={(e) => set("repetir", e.target.checked)} /> Repetir esta tarea</label>
                {f.repetir && (
                  <div className="grid grid-cols-2 gap-3 mt-3 max-w-md">
                    <div><label className="text-xs text-slate-500">Frecuencia</label><select value={f.frecuencia} onChange={(e) => set("frecuencia", e.target.value)} className={clsC}>{FRECUENCIAS_ACT.map((x) => <option key={x.value} value={x.value}>{x.label}</option>)}</select></div>
                    <div><label className="text-xs text-slate-500">¿Cuántas veces? (2 a 60)</label><input type="number" min="2" max="60" value={f.veces} onChange={(e) => set("veces", e.target.value)} className={clsC} /></div>
                  </div>
                )}
              </div>
            )}
            <div className="mt-4"><label className="text-xs font-medium text-slate-500">Observaciones</label><textarea rows={2} value={f.observaciones} onChange={(e) => set("observaciones", e.target.value)} className={`${clsC} resize-none`} /></div>
            <div className="mt-4"><label className="text-xs font-medium text-slate-500 block mb-1">Documentos adjuntos (opcional)</label>
              <div className="flex flex-wrap items-center gap-3">
                {(f.adjuntos || []).map((r, i) => <span key={r + i} className="inline-flex items-center gap-1 text-xs"><EnlacePrivado path={r} className="text-indigo-600 underline">{decodeURIComponent(r.split("/").pop().replace(/^\d+_/, ""))}</EnlacePrivado><button type="button" onClick={() => set("adjuntos", f.adjuntos.filter((_, j) => j !== i))} className="text-slate-400 hover:text-rose-600">×</button></span>)}
                <AdjuntarArchivo carpeta="proyectos" label="Adjuntar archivo" onSeleccionar={(ruta) => set("adjuntos", [...(f.adjuntos || []), ruta])} />
              </div>
            </div>
            <div className="flex justify-end gap-2 mt-6">
              <button onClick={() => setEditandoAct(null)} className="text-sm text-slate-500 px-3 py-2">Cancelar</button>
              <button disabled={guardando} onClick={guardarActividad} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">{guardando ? "Guardando..." : f.id ? "Guardar cambios" : total > 1 ? `Crear ${total} tareas` : "Crear tarea"}</button>
            </div>
          </div>
          {!f.id && (
            <div className="bg-white rounded-xl border border-slate-200 p-5 h-fit">
              <div className="font-medium text-slate-700 text-sm mb-2">Vista previa: se {total === 1 ? "creará 1 tarea" : `crearán ${total} tareas`}</div>
              {!fechas.length ? <div className="text-xs text-slate-400">Elige la fecha estimada para ver las fechas.</div> : (
                <div className="text-xs divide-y divide-slate-100 max-h-80 overflow-y-auto">
                  {fechas.map((fe, i) => <div key={i} className="flex justify-between gap-2 py-1.5"><span className="text-slate-700 truncate">{f.descripcion.trim() ? nombreRepetida(f, fe, i, total) : "(sin descripción)"}</span><span className="text-slate-500 shrink-0">{fechaCortaRep(fe)}</span></div>)}
                </div>
              )}
              <div className="text-[11px] text-slate-400 mt-3">Cada una nace «Por iniciar», con 0% de avance, y se cierra por separado. Si una fecha cae en festivo, la puedes mover después.</div>
            </div>
          )}
        </div>
      </div>
    );
  }

  // ---- detalle de un proyecto ----
  if (proyecto) {
    const acts = actsDe(proyecto.id).slice().sort((a, b) => (a.fechaEstimada || "").localeCompare(b.fechaEstimada || ""));
    const verActsBase = (puedeGestionar || puedeVerTodos || proyecto.directorId === yo || esMio(proyecto)) ? acts : acts.filter((a) => a.responsableId === yo || a.directorId === yo);
    const verActs = verActsBase.filter((a) => filtraActividad(a, proyecto, flDet));
    const m = metricasAct(acts);
    const est = estadoProyecto(acts);
    const nuevaAct = () => setEditandoAct({ proyectoId: proyecto.id, empresaId: proyecto.empresaId || "", fechaInicio: hoyLocalISO(), directorId: proyecto.directorId || "", anioEjecucion: proyecto.anioEjecucion || new Date().getFullYear(), descripcion: "", responsableId: yo, desafio: "medio", fechaEstimada: "", avance: 0, observaciones: "", adjuntos: [], repetir: false, frecuencia: "mensual", veces: 12 });
    return (
      <div className="space-y-4">
        <button onClick={() => setAbiertoId(null)} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a Seguimiento</button>
        <div className="flex flex-wrap items-start justify-between gap-3">
          <div>
            <h2 className="text-xl font-semibold text-slate-800">{proyecto.nombre}</h2>
            <div className="text-xs text-slate-500 mt-1">{nombreEmpresa(proyecto.empresaId)}{proyecto.anioEjecucion ? ` · Año ${proyecto.anioEjecucion}` : ""} · {est} · Responsable: {nombreUsuario(proyecto.responsableId)} · Director: {proyecto.directorId ? nombreUsuario(proyecto.directorId) : "sin director"}{proyecto.fechaInicio ? ` · ${fechaCortaRep(proyecto.fechaInicio)} a ${fechaCortaRep(proyecto.fechaFin)}` : ""}</div>
            {proyecto.descripcion && <div className="text-sm text-slate-600 mt-1">{proyecto.descripcion}</div>}
          </div>
          <div className="flex gap-2 flex-wrap">
            {puedeEditarTodo(proyecto) && <button onClick={() => setEditandoProy({ ...proyecto })} className="text-sm border border-slate-200 rounded-lg px-3 py-2 text-slate-600 hover:bg-slate-50 flex items-center gap-1"><Pencil size={13} /> Editar proyecto</button>}
            {esAdminOCompras && <button onClick={() => eliminarProyecto(proyecto)} className="text-sm border border-slate-200 rounded-lg px-3 py-2 text-slate-500 hover:text-rose-600 flex items-center gap-1"><Trash2 size={13} /> Eliminar</button>}
            {puedeCrearActs(proyecto) && <button onClick={nuevaAct} className="text-sm bg-indigo-600 text-white rounded-lg px-4 py-2 font-medium flex items-center gap-1"><Plus size={14} /> Agregar tarea</button>}
          </div>
        </div>
        <div className="grid grid-cols-2 lg:grid-cols-5 gap-3">
          <Tarjeta titulo="Cumplimiento" valor={m.cumplimiento == null ? "—" : `${m.cumplimiento}%`} tono={tonoCumplimiento(m.cumplimiento) === "nada" ? undefined : tonoCumplimiento(m.cumplimiento)} sub={`${m.aTiempo} a tiempo de ${m.entregadas + m.vencidas}`} />
          <div className="bg-white rounded-xl border border-slate-200 p-4"><div className="text-xs text-slate-500">Avance del proyecto</div><div className="text-2xl font-bold text-slate-800 mt-1">{m.avance}%</div><div className="mt-1"><Barra n={m.avance} /></div></div>
          <Tarjeta titulo="Por estado" valor={`${acts.filter((a) => a.estado === "finalizada").length} / ${m.total}`} sub={`${m.enRevision} por aprobar · ${acts.filter((a) => a.estado === "por_iniciar").length} por iniciar`} />
          <Tarjeta titulo="Vencidas / por vencer" valor={`${m.vencidas} / ${m.porVencer}`} tono={m.vencidas ? "rojo" : undefined} sub="Por vencer = próximos 7 días" />
          <Tarjeta titulo="Rechazadas" valor={m.reabiertas} sub={`Retraso promedio ${String(m.retrasoProm).replace(".", ",")} d (solo tardías)`} />
        </div>
        {renderFiltros(flDet, setFlDet, { proyecto: false, empresa: false, estados: ESTADOS_ACT_OPC, fechas: "Fecha estimada", responsables: responsablesDe(verActsBase.map((a) => a.responsableId)) })}
        <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
          <div className="px-4 py-3 border-b border-slate-100 font-medium text-slate-700 text-sm">Tareas ({verActs.length}{verActsBase.length !== verActs.length ? ` de ${verActsBase.length}` : ""})</div>
          {verActs.length === 0 ? <div className="p-8 text-center text-sm text-slate-400">{verActsBase.length ? "Ninguna tarea coincide con los filtros." : acts.length ? "No tienes tareas asignadas en este proyecto." : "Este proyecto aún no tiene actividades."}</div> : (
            <table className="w-full text-xs min-w-[900px]">
              <thead className="text-slate-500 bg-slate-50"><tr><th className="text-left px-3 py-2">Estado</th><th className="text-left px-3 py-2">Tarea</th><th className="text-left px-3 py-2">Desafío</th><th className="text-left px-3 py-2">Año</th><th className="text-left px-3 py-2">Responsable</th><th className="text-left px-3 py-2">Inicio</th><th className="text-left px-3 py-2">Fecha estimada</th><th className="text-left px-3 py-2">Entrega</th><th className="text-left px-3 py-2">Avance</th><th className="px-3 py-2"></th></tr></thead>
              <tbody>
                {verActs.map((a) => {
                  const e = ESTADOS_ACT[a.estado] || ESTADOS_ACT.por_iniciar; const venc = actVencida(a); const tarde = actEntregada(a) && !actATiempo(a);
                  return (
                    <tr key={a.id} className="border-t border-slate-100 align-top">
                      <td className="px-3 py-2"><Badge tone={e.tone}>{e.label}</Badge></td>
                      <td className="px-3 py-2 font-medium text-slate-700">{a.descripcion}{a.reaperturas > 0 && <span className="ml-1.5 text-[10px] text-amber-700">· rechazada {a.reaperturas} vez(ces)</span>}{(a.historial || []).some((h) => h.tipo === "reabierta") && ultimoEventoAct(a)?.tipo === "reabierta" && <div className="text-[11px] text-amber-700 font-normal">Motivo: «{ultimoEventoAct(a).nota}»</div>}{(a.historial || []).length > 0 && <details className="mt-1 font-normal"><summary className="text-[11px] text-indigo-600 cursor-pointer">Historial ({(a.historial || []).length})</summary><div className="mt-1 space-y-0.5 text-[11px] text-slate-500">{(a.historial || []).map((h) => <div key={h.id}>{new Date(h.fecha).toLocaleDateString("es-CO")} · <b>{{ creada: "Creada", editada: "Editada", completada: "Completada", aprobada: "Aprobada", reabierta: "Rechazada" }[h.tipo] || h.tipo}</b> por {h.por}{h.nota ? ` — «${h.nota}»` : ""}</div>)}</div></details>}</td>
                      <td className="px-3 py-2 text-slate-600">{DESAFIOS_ACT.find((d) => d.value === a.desafio)?.label || "—"}</td>
                      <td className="px-3 py-2 text-slate-600">{a.anioEjecucion || proyecto.anioEjecucion || "—"}</td>
                      <td className="px-3 py-2 text-slate-600">{nombreUsuario(a.responsableId)}</td>
                      <td className="px-3 py-2 text-slate-600">{a.fechaInicio ? fechaCortaRep(a.fechaInicio) : "—"}</td>
                      <td className={`px-3 py-2 ${venc ? "text-rose-700 font-medium" : "text-slate-600"}`}>{fechaCortaRep(a.fechaEstimada)}{venc && <div className="text-[10px]">vencida hace {-diasHastaISO(a.fechaEstimada)} d</div>}</td>
                      <td className="px-3 py-2 text-slate-600">{a.fechaReal ? fechaCortaRep(a.fechaReal) : "—"}{actEntregada(a) && <div className={`text-[10px] ${tarde ? "text-rose-700" : "text-emerald-700"}`}>{tarde ? `tarde ${Math.max(1, diasEntreISO(a.fechaEstimada, a.fechaReal))} d` : "a tiempo"}</div>}</td>
                      <td className="px-3 py-2 w-28"><Barra n={actEntregada(a) ? 100 : Number(a.avance) || 0} /></td>
                      <td className="px-3 py-2 whitespace-nowrap text-right">
                        {puedeAprobar(proyecto, a) && <><button disabled={guardando} onClick={() => aprobar(a)} className="text-[11px] bg-emerald-600 text-white rounded-md px-2 py-1 font-medium mr-1">Aprobar</button><button onClick={() => setReabriendo({ a, motivo: "", nueva: "" })} className="text-[11px] border border-rose-300 text-rose-700 rounded-md px-2 py-1 font-medium mr-1">Rechazar</button></>}
                        {puedeCompletar(proyecto, a) && <button onClick={() => setCompletando({ a, fecha: hoyLocalISO(), nota: "" })} className="text-[11px] border border-slate-200 text-slate-600 rounded-md px-2 py-1 mr-1 hover:bg-slate-50">Marcar completada</button>}
                        {(puedeEditarTodo(proyecto) || (a.responsableId === yo && actPendiente(a))) && <button title="Editar" onClick={() => setEditandoAct({ ...a, adjuntos: a.adjuntos || [], observaciones: a.observaciones || "", repetir: false, frecuencia: "mensual", veces: 12 })} className="text-slate-400 hover:text-indigo-600 p-1"><Pencil size={13} /></button>}
                        {esAdminOCompras && <button title="Eliminar" onClick={() => eliminarActividad(a)} className="text-slate-400 hover:text-rose-600 p-1"><Trash2 size={13} /></button>}
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          )}
        </div>
        {completando && (
          <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl p-6 w-full max-w-md space-y-3">
              <h3 className="font-semibold text-slate-800">Marcar como completada</h3>
              <div className="text-xs text-slate-500">{completando.a.descripcion}</div>
              <div><label className="text-xs font-medium text-slate-500">Fecha real de entrega *</label><input type="date" value={completando.fecha} onChange={(e) => setCompletando({ ...completando, fecha: e.target.value })} className={clsC} /></div>
              <div><label className="text-xs font-medium text-slate-500">Comentario (opcional)</label><textarea rows={2} value={completando.nota} onChange={(e) => setCompletando({ ...completando, nota: e.target.value })} className={`${clsC} resize-none`} /></div>
              <div><label className="text-xs font-medium text-slate-500 block mb-1">Evidencia (opcional)</label><AdjuntarArchivo carpeta="proyectos" label="Adjuntar evidencia" onSeleccionar={(ruta) => setCompletando({ ...completando, a: { ...completando.a, adjuntos: [...(completando.a.adjuntos || []), ruta] } })} /></div>
              <div className="text-[11px] text-slate-400">{directorDe(completando.a, proyecto) ? `Pasará a revisión de ${nombreUsuario(directorDe(completando.a, proyecto))}, que la aprueba o la rechaza.` : "Esta tarea no tiene director: se finalizará directamente."}</div>
              <div className="flex justify-end gap-2"><button onClick={() => setCompletando(null)} className="text-sm text-slate-500 px-3 py-2">Cancelar</button><button disabled={guardando} onClick={confirmarCompletada} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">Confirmar</button></div>
            </div>
          </div>
        )}
        {reabriendo && (
          <div className="fixed inset-0 bg-black/40 z-50 flex items-center justify-center p-4">
            <div className="bg-white rounded-xl p-6 w-full max-w-md space-y-3">
              <h3 className="font-semibold text-slate-800">Rechazar tarea</h3>
              <div className="text-xs text-slate-500">{reabriendo.a.descripcion} · Responsable: {nombreUsuario(reabriendo.a.responsableId)}</div>
              <div><label className="text-xs font-medium text-slate-500">Motivo del rechazo *</label><textarea rows={3} value={reabriendo.motivo} onChange={(e) => setReabriendo({ ...reabriendo, motivo: e.target.value })} className={`${clsC} resize-none`} /></div>
              <div><label className="text-xs font-medium text-slate-500">Nueva fecha estimada (opcional)</label><input type="date" value={reabriendo.nueva} onChange={(e) => setReabriendo({ ...reabriendo, nueva: e.target.value })} className={clsC} /></div>
              <div className="text-[11px] text-slate-400">Vuelve a «En proceso», se le avisa al responsable (campanita y correo) y queda en el historial.</div>
              <div className="flex justify-end gap-2"><button onClick={() => setReabriendo(null)} className="text-sm text-slate-500 px-3 py-2">Cancelar</button><button disabled={guardando || !reabriendo.motivo.trim()} onClick={confirmarReapertura} className="bg-rose-600 text-white rounded-lg px-4 py-2 text-sm font-medium disabled:opacity-50">Rechazar tarea</button></div>
            </div>
          </div>
        )}
      </div>
    );
  }

  // ---- lista de proyectos / tareas ----
  const visActsDe = (p) => ((puedeGestionar || puedeVerTodos || p.directorId === yo || esMio(p)) ? actsDe(p.id) : actsDe(p.id).filter((a) => a.responsableId === yo || a.directorId === yo));
  const filas = visibles.map((p) => { const acts = actsDe(p.id); return { p, acts, m: metricasAct(acts), est: estadoProyecto(acts) }; })
    .filter((x) => filtraProyecto(x.p, x.acts, fl) && (vista !== "proyectos" || !fl.estado || x.est === fl.estado));
  const actsVisibles = filas.flatMap(({ p }) => visActsDe(p));
  const gen = metricasAct(actsVisibles);
  const porPersona = Object.values(actsVisibles.reduce((acc, a) => { const k = a.responsableId || "-"; (acc[k] || (acc[k] = { id: k, acts: [] })).acts.push(a); return acc; }, {})).map((x) => ({ ...x, m: metricasAct(x.acts) })).filter((x) => x.m.entregadas + x.m.vencidas > 0).sort((a, b) => (a.m.cumplimiento ?? 101) - (b.m.cumplimiento ?? 101));
  const filasActs = visibles.flatMap((p) => visActsDe(p).map((a) => ({ a, p })))
    .filter(({ a, p }) => (alcanceActs === "todas" || a.responsableId === yo) && filtraActividad(a, p, vista === "tareas" ? fl : { ...fl, estado: "" }))
    .sort((x, y) => (x.a.fechaEstimada || "").localeCompare(y.a.fechaEstimada || ""));
  // el responsable es quien lo crea y el director es el que tiene asignado su área (Catálogo → Áreas)
  // tarea sin proyecto: se guarda en un proyecto personal «Tareas sueltas — Nombre» que se crea solo la primera vez
  const nuevaTareaSuelta = async () => {
    if (proyectoSuelto) { formTareaSuelta(proyectoSuelto.id); return; }
    setEsperandoSuelto(true);
    const r = await onGuardarProyecto({ id: nextId(), nombre: nombreTareasSueltas, empresaId: empresas[0]?.id || "", descripcion: "Tareas que no pertenecen a ningún proyecto", responsableId: yo, directorId: __directorPorArea[currentUser.areaId] || "", fechaInicio: "", fechaFin: "", anioEjecucion: new Date().getFullYear(), creadoPor: yo });
    const err = r?.error || (r && !("id" in r) && r.message ? r : null);
    if (err) { setEsperandoSuelto(false); mostrarToast(`No se pudo crear el espacio de tareas sueltas: ${err.message || "error desconocido"}`, "alerta"); }
  };
  const nuevoProyecto = () => setEditandoProy({ nombre: "", empresaId: empresas[0]?.id || "", descripcion: "", responsableId: yo, directorId: __directorPorArea[currentUser.areaId] || "", fechaInicio: "", fechaFin: "", anioEjecucion: new Date().getFullYear() });
  return (
    <div className="space-y-4">
      <div className="flex flex-wrap items-end justify-between gap-3">
        <div><h2 className="text-xl font-semibold text-slate-800">Aumento de productividad empresarial</h2><div className="text-xs text-slate-500 mt-1">Efectividad de ejecución por cumplimiento de fechas y avance</div></div>
        <div className="flex gap-2">
        {<button onClick={nuevaTareaSuelta} title="Una tarea que no pertenece a ningún proyecto" className="border border-indigo-200 text-indigo-700 bg-white rounded-lg px-4 py-2 text-sm font-medium flex items-center gap-1"><Plus size={14} /> Nueva tarea</button>}
        {puedeCrear && <button onClick={nuevoProyecto} className="bg-indigo-600 text-white rounded-lg px-4 py-2 text-sm font-medium flex items-center gap-1"><Plus size={14} /> Nuevo proyecto</button>}
        </div>
      </div>
      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        <Tarjeta titulo="Cumplimiento general" valor={gen.cumplimiento == null ? "—" : `${gen.cumplimiento}%`} tono={tonoCumplimiento(gen.cumplimiento) === "nada" ? undefined : tonoCumplimiento(gen.cumplimiento)} sub="Entregadas a tiempo ÷ ya vencidas o entregadas" />
        <Tarjeta titulo="Avance promedio" valor={`${gen.avance}%`} sub="Promedio del % de cada tarea" />
        <Tarjeta titulo="Tareas vencidas" valor={gen.vencidas} tono={gen.vencidas ? "rojo" : undefined} sub="Sin entregar y con fecha pasada" />
        <Tarjeta titulo="Vencen en 7 días" valor={gen.porVencer} tono={gen.porVencer ? "amarillo" : undefined} sub="También salen en la campanita" />
      </div>
      <div className="flex gap-2 border-b border-slate-200">
        {[["proyectos", `Proyectos (${filas.length})`], ["tareas", `Tareas (${filasActs.length})`] ].map(([k, l]) => <button key={k} onClick={() => cambiarVista(k)} className={`px-3 py-2 text-sm font-medium border-b-2 -mb-px ${vista === k ? "border-indigo-600 text-indigo-700" : "border-transparent text-slate-500"}`}>{l}</button>)}
      </div>
      {renderFiltros(fl, setFl, { responsables: responsablesDe(visibles.flatMap((p) => [p.responsableId, ...visActsDe(p).map((a) => a.responsableId)])), estados: vista === "proyectos" ? ESTADOS_PROY : ESTADOS_ACT_OPC, fechas: vista === "proyectos" ? "Periodo del proyecto" : "Fecha estimada" })}
      {vista === "tareas" ? (
        <div className="space-y-2">
          <div className="flex items-center gap-2 text-sm text-slate-600"><span>Mostrar:</span>
            {[["mias", "Mis tareas"], ["todas", "Todas las que puedo ver"]].map(([k, l]) => <button key={k} onClick={() => setAlcanceActs(k)} className={`text-xs rounded-full px-3 py-1 border ${alcanceActs === k ? "bg-indigo-600 text-white border-indigo-600" : "bg-white text-slate-600 border-slate-200"}`}>{l}</button>)}
          </div>
          <div className="bg-white rounded-xl border border-slate-200 overflow-x-auto">
            {filasActs.length === 0 ? <div className="p-8 text-center text-sm text-slate-400">No hay tareas con esos filtros.</div> : (
              <table className="w-full text-xs min-w-[820px]">
                <thead className="text-slate-500 bg-slate-50"><tr><th className="text-left px-3 py-2">Estado</th><th className="text-left px-3 py-2">Tarea</th><th className="text-left px-3 py-2">Proyecto</th><th className="text-left px-3 py-2">Empresa</th><th className="text-left px-3 py-2">Año</th><th className="text-left px-3 py-2">Responsable</th><th className="text-left px-3 py-2">Inicio</th><th className="text-left px-3 py-2">Fecha estimada</th><th className="px-3 py-2"></th></tr></thead>
                <tbody>{filasActs.map(({ a, p }) => { const e = ESTADOS_ACT[a.estado] || ESTADOS_ACT.por_iniciar; const venc = actVencida(a);
                  return <tr key={a.id} className="border-t border-slate-100"><td className="px-3 py-2"><Badge tone={e.tone}>{e.label}</Badge></td><td className="px-3 py-2 font-medium text-slate-700">{a.descripcion}</td><td className="px-3 py-2 text-slate-600">{p.nombre}</td><td className="px-3 py-2 text-slate-600">{nombreEmpresa(a.empresaId || p.empresaId)}</td><td className="px-3 py-2 text-slate-600">{a.anioEjecucion || p.anioEjecucion || "—"}</td><td className="px-3 py-2 text-slate-600">{nombreUsuario(a.responsableId)}</td><td className="px-3 py-2 text-slate-600">{a.fechaInicio ? fechaCortaRep(a.fechaInicio) : "—"}</td><td className={`px-3 py-2 ${venc ? "text-rose-700 font-medium" : "text-slate-600"}`}>{fechaCortaRep(a.fechaEstimada)}{venc ? ` · vencida hace ${-diasHastaISO(a.fechaEstimada)} d` : ""}</td><td className="px-3 py-2 text-right whitespace-nowrap">{actPendiente(a) && a.responsableId === yo && <button onClick={() => { setAbiertoId(a.proyectoId); setCompletando({ a, fecha: hoyLocalISO(), nota: "" }); }} className="text-[11px] border border-slate-200 text-slate-600 rounded-md px-2 py-1 mr-1 hover:bg-slate-50">Marcar completada</button>}<button onClick={() => setAbiertoId(a.proyectoId)} className="text-[11px] text-indigo-600 underline">Abrir proyecto</button></td></tr>; })}</tbody>
              </table>
            )}
          </div>
        </div>
      ) : (
        <div className="grid grid-cols-1 xl:grid-cols-3 gap-4 items-start">
          <div className="xl:col-span-2 min-w-0 space-y-3">
            {filas.length === 0 ? <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">{proyectos.length === 0 ? (puedeCrear ? "Aún no hay proyectos. Crea el primero con «Nuevo proyecto»." : "Aún no hay proyectos.") : "No hay proyectos con esos filtros."}</div> :
              filas.map(({ p, m, est }) => {
                const abierto = !!desplegados[p.id];
                const lista = visActsDe(p).filter((a) => filtraActividad(a, p, { ...fl, estado: "", desde: "", hasta: "" })).sort((x, y) => (Number(x.avance) || 0) - (Number(y.avance) || 0) || (x.fechaEstimada || "").localeCompare(y.fechaEstimada || ""));
                const color = (a) => a.estado === "finalizada" ? "bg-emerald-50 border-emerald-300 text-emerald-800" : a.estado === "por_iniciar" ? "bg-rose-50 border-rose-300 text-rose-800" : "bg-amber-50 border-amber-300 text-amber-800";
                const punto = (a) => a.estado === "finalizada" ? "bg-emerald-500" : a.estado === "por_iniciar" ? "bg-rose-500" : "bg-amber-500";
                return (
                <div key={p.id} className="bg-white rounded-xl border border-slate-200 hover:border-indigo-300">
                  <button onClick={() => setAbiertoId(p.id)} className="w-full text-left p-4 space-y-2">
                    <div className="flex flex-wrap items-center justify-between gap-2"><ChipCumpl n={m.cumplimiento} /><span className="text-xs text-slate-500">{nombreEmpresa(p.empresaId)}{p.anioEjecucion ? ` · Año ${p.anioEjecucion}` : ""} · {est}</span></div>
                    <div className="font-semibold text-slate-800">{p.nombre}</div>
                    <Barra n={m.avance} />
                    <div className="text-xs text-slate-500">Responsable: {nombreUsuario(p.responsableId)} · {m.entregadas} de {m.total} entregadas{m.vencidas ? ` · ${m.vencidas} vencida(s)` : ""}{m.enRevision && p.directorId === yo ? ` · ${m.enRevision} por aprobar` : ""}</div>
                  </button>
                  <div className="border-t border-slate-100 px-4 py-2">
                    <button onClick={() => setDesplegados({ ...desplegados, [p.id]: !abierto })} className="text-xs text-indigo-600 font-medium">{abierto ? "▲ Ocultar tareas" : `▼ Ver tareas (${lista.length})`}</button>
                    {abierto && (lista.length === 0 ? <div className="text-xs text-slate-400 py-2">Sin tareas para mostrar.</div> : (
                      <div className="mt-2 space-y-1.5">
                        <div className="text-[11px] text-slate-400">Ordenadas de menor a mayor avance · <span className="text-rose-600">rojo: por iniciar</span> · <span className="text-amber-600">amarillo: en proceso</span> · <span className="text-emerald-600">verde: terminada</span></div>
                        {lista.map((a) => <div key={a.id} className={`flex flex-wrap items-center gap-x-3 gap-y-1 border rounded-lg px-3 py-1.5 text-xs ${color(a)}`}><span className={`w-2 h-2 rounded-full ${punto(a)}`} /><span className="font-medium flex-1 min-w-[160px]">{a.descripcion}</span><span>{nombreUsuario(a.responsableId)}</span><span>{fechaCortaRep(a.fechaEstimada)}</span><span className="font-semibold w-10 text-right">{Number(a.avance) || 0}%</span></div>)}
                      </div>
                    ))}
                  </div>
                </div>
                );
              })}
          </div>
          <div className="min-w-0 space-y-3">
            <div className="bg-white rounded-xl border border-slate-200 p-4">
              <div className="font-medium text-slate-700 text-sm mb-3">Eficiencia por responsable</div>
              {porPersona.length === 0 ? <div className="text-xs text-slate-400">Aparece cuando haya tareas entregadas o vencidas.</div> : <div className="space-y-3">{porPersona.map((x) => { const t = tonoCumplimiento(x.m.cumplimiento); return <div key={x.id}><div className="flex justify-between text-sm"><span className="font-medium text-slate-700">{nombreUsuario(x.id)}</span><span className={`font-bold ${t === "rojo" ? "text-rose-700" : t === "amarillo" ? "text-amber-700" : "text-emerald-700"}`}>{x.m.cumplimiento}%</span></div><div className="text-[11px] text-slate-400">{x.m.total} tareas · {x.m.tarde} tarde · {x.m.vencidas} vencida(s)</div></div>; })}</div>}
            </div>
            <div className="bg-white rounded-xl border border-slate-200 p-4 text-xs text-slate-600 leading-relaxed">
              <div className="font-medium text-slate-700 text-sm mb-1">Cómo se calcula</div>
              <b>Cumplimiento</b> = entregadas a tiempo ÷ (entregadas + vencidas sin entregar). La fecha que cuenta es cuando el responsable la marcó completada.<br /><b>Semáforo:</b> verde sobre 90%, amarillo de 70% a 90%, rojo bajo 70%.
            </div>
            {puedeConfigurarResumen && (
              <div className="bg-white rounded-xl border border-slate-200 p-4 space-y-2">
                <div className="font-medium text-slate-700 text-sm">Resumen semanal por correo</div>
                <div className="text-[11px] text-slate-400">Un correo por persona con sus tareas vencidas y por vencer (el director recibe además las que esperan su aprobación). Hora de Colombia.</div>
                <div className="grid grid-cols-2 gap-2">
                  <div><label className="text-[11px] text-slate-500">Día</label><select value={diaResumen ?? valParam("proyectos_resumen_dia", 1)} onChange={(e) => setDiaResumen(Number(e.target.value))} className={clsC}>{DIAS_SEMANA.map((d, i) => <option key={i} value={i}>{d}</option>)}</select></div>
                  <div><label className="text-[11px] text-slate-500">Hora</label><select value={horaResumen ?? valParam("proyectos_resumen_hora", 7)} onChange={(e) => setHoraResumen(Number(e.target.value))} className={clsC}>{Array.from({ length: 24 }, (_, h) => <option key={h} value={h}>{`${h % 12 || 12}:00 ${h < 12 ? "a. m." : "p. m."}`}</option>)}</select></div>
                </div>
                <button onClick={guardarResumen} disabled={diaResumen === null && horaResumen === null} className="text-xs bg-indigo-600 text-white rounded-md px-3 py-1.5 font-medium disabled:opacity-40">Guardar día y hora</button>
              </div>
            )}
          </div>
        </div>
      )}
    </div>
  );
}

function CampoRep({ label, children, className }) { return <div className={className}><label className="text-[11px] text-slate-500 block mb-0.5">{label}</label>{children}</div>; }

// ===================== Ayuda: manuales dentro de la aplicación =====================
const manualDeRol = (rol) => (MANUALES.find((m) => m.roles.includes(rol)) || MANUALES[0]).id;
const CSS_MANUAL = `.manual-html{font-size:14px;line-height:1.6;color:#334155}.manual-html p{margin:0 0 .7em}.manual-html ul{list-style:disc;padding-left:1.4em;margin:0 0 .8em}.manual-html ol{list-style:decimal;padding-left:1.4em;margin:0 0 .8em}.manual-html li{margin:.25em 0}.manual-html li>p{margin:0}.manual-html strong{color:#1e293b}.manual-html table{border-collapse:collapse;width:100%;margin:.5em 0 1em;font-size:13px}.manual-html th,.manual-html td{border:1px solid #e2e8f0;padding:6px 10px;text-align:left;vertical-align:top}.manual-html th{background:#f1f5f9;color:#334155}.manual-html img{max-width:100%;height:auto;border:1px solid #e2e8f0;border-radius:8px;margin:.4em 0}.manual-html em{color:#475569}.manual-html h3{font-size:15px;font-weight:700;color:#1e293b;margin:1.2em 0 .4em}`;
function AyudaManuales({ rol, inicial }) {
  const [busca, setBusca] = useState("");
  const [abierto, setAbierto] = useState(null); // { manualId, seccionId }
  const miManual = manualDeRol(rol);
  useEffect(() => { if (inicial?.manualId) { setBusca(""); setAbierto({ manualId: inicial.manualId, seccionId: null }); } }, [inicial?.n]);
  useEffect(() => {
    if (!abierto) return;
    const el = abierto.seccionId ? document.getElementById(`man-${abierto.manualId}-${abierto.seccionId}`) : null;
    if (el) el.scrollIntoView({ behavior: "smooth", block: "start" }); else window.scrollTo({ top: 0 });
  }, [abierto]);
  const terminos = textoSinTildes(busca).split(/\s+/).filter((t) => t.length > 1);
  const resultados = useMemo(() => {
    if (!terminos.length) return [];
    const res = [];
    MANUALES.forEach((m) => m.secciones.forEach((sec) => {
      const t = textoSinTildes(`${sec.titulo} ${sec.texto}`);
      if (!terminos.every((x) => t.includes(x))) return;
      const tt = textoSinTildes(sec.titulo);
      const puntos = terminos.reduce((a, x) => a + (tt.includes(x) ? 3 : 1), 0);
      const base = textoSinTildes(sec.texto); const pos = Math.max(0, base.indexOf(terminos[0]));
      res.push({ m, sec, puntos, snippet: (pos > 60 ? "…" : "") + sec.texto.slice(Math.max(0, pos - 60), pos + 160) + "…" });
    }));
    return res.sort((a, b) => b.puntos - a.puntos).slice(0, 25);
  }, [busca]); // eslint-disable-line react-hooks/exhaustive-deps
  const manual = abierto ? MANUALES.find((m) => m.id === abierto.manualId) : null;
  const ordenados = [...MANUALES].sort((a, b) => (b.id === miManual) - (a.id === miManual));
  return (
    <div className="max-w-5xl">
      <style>{CSS_MANUAL}</style>
      <div className="flex items-center gap-2 mb-1"><BookOpen size={20} className="text-indigo-600" /><h2 className="text-lg font-semibold text-slate-800">Manuales y ayuda</h2></div>
      <p className="text-sm text-slate-500 mb-4">Busca tu duda o abre el manual que necesitas. Actualizados al {fechaCortaRep(MANUALES_ACTUALIZADOS)}.</p>
      <div className="relative mb-5">
        <Search size={15} className="absolute left-3 top-3 text-slate-400" />
        <input value={busca} onChange={(e) => setBusca(e.target.value)} placeholder="Ej. registrar un envío, rechazar una tarea, cotización general…" className="w-full border border-slate-200 rounded-xl pl-9 pr-8 py-2.5 text-sm bg-white" />
        {busca && <button title="Limpiar" onClick={() => setBusca("")} className="absolute right-3 top-2 text-slate-400 hover:text-slate-600 text-lg leading-none">×</button>}
      </div>
      {terminos.length > 0 ? (
        <div className="space-y-2">
          <div className="text-xs text-slate-500">{resultados.length ? `${resultados.length} resultado(s)` : "No encontré nada con esas palabras. Prueba con otra palabra más corta."}</div>
          {resultados.map((r) => (
            <button key={r.m.id + r.sec.id} onClick={() => { setBusca(""); setAbierto({ manualId: r.m.id, seccionId: r.sec.id }); }} className="w-full text-left bg-white border border-slate-200 rounded-xl p-3 hover:border-indigo-300">
              <div className="text-[11px] text-slate-400">{r.m.titulo}</div>
              <div className="text-sm font-semibold text-slate-800">{r.sec.titulo}</div>
              <div className="text-xs text-slate-500 mt-1">{r.snippet}</div>
            </button>
          ))}
        </div>
      ) : manual ? (
        <div>
          <button onClick={() => setAbierto(null)} className="text-xs text-indigo-600 flex items-center gap-1 mb-3"><ArrowLeft size={13} /> Todos los manuales</button>
          <div className="flex gap-6 items-start">
            <nav className="hidden md:block w-56 shrink-0 sticky top-4 bg-white border border-slate-200 rounded-xl p-3">
              <div className="text-xs font-semibold text-slate-700 mb-2">{manual.titulo}</div>
              {manual.secciones.map((sec) => (
                <button key={sec.id} onClick={() => setAbierto({ manualId: manual.id, seccionId: sec.id })} className={`block w-full text-left text-xs py-1 px-2 rounded-md hover:bg-slate-100 ${abierto.seccionId === sec.id ? "text-indigo-600 font-medium" : "text-slate-600"}`}>{sec.titulo}</button>
              ))}
            </nav>
            <div className="flex-1 min-w-0 bg-white border border-slate-200 rounded-xl p-5">
              <h1 className="text-xl font-semibold text-slate-800 mb-4">{manual.titulo}</h1>
              {manual.secciones.map((sec) => (
                <section key={sec.id} id={`man-${manual.id}-${sec.id}`} className="mb-6 scroll-mt-4">
                  <h3 className="text-base font-semibold text-slate-800 mb-2">{sec.titulo}</h3>
                  <div className="manual-html" dangerouslySetInnerHTML={{ __html: sec.html }} />
                </section>
              ))}
            </div>
          </div>
        </div>
      ) : (
        <div className="grid sm:grid-cols-2 gap-3">
          {ordenados.map((m) => (
            <button key={m.id} onClick={() => setAbierto({ manualId: m.id, seccionId: null })} className="text-left bg-white border border-slate-200 rounded-xl p-4 hover:border-indigo-300">
              <div className="flex items-start justify-between gap-2">
                <div className="text-sm font-semibold text-slate-800">{m.titulo}</div>
                {m.id === miManual && <span className="text-[10px] bg-indigo-50 text-indigo-600 rounded-full px-2 py-0.5 shrink-0">Para tu rol</span>}
              </div>
              <div className="text-xs text-slate-500 mt-1">{m.descripcion}</div>
              <div className="text-[11px] text-slate-400 mt-2">{m.secciones.length} secciones</div>
            </button>
          ))}
        </div>
      )}
    </div>
  );
}

function ReportabilidadAutoridades({ reportes, empresas, usuarios, currentUser, puedeGestionar, puedeAsignar, puedeVerTodos, onGuardar, onEliminar, onGuardarVarios }) {
  const [fEmpresa, setFEmpresa] = useState("");
  const [fResp, setFResp] = useState("");
  const [fSem, setFSem] = useState("");
  const [busqueda, setBusqueda] = useState("");
  const [editando, setEditando] = useState(null);
  const [registrando, setRegistrando] = useState(null);
  const [asignando, setAsignando] = useState(null);
  const [abierto, setAbierto] = useState(null);
  const [mensaje, setMensaje] = useState("");
  const [verAvisos, setVerAvisos] = useState(false);

  const nombreResp = (r) => usuarios.find((u) => u.id === r.responsableId)?.nombre || r.responsableTexto || "Sin responsable";
  const nombresRevisores = (r) => [...(r.revisoresIds || []).map((id) => usuarios.find((u) => u.id === id)?.nombre).filter(Boolean), ...(r.revisoresTexto ? [r.revisoresTexto] : [])].join(", ") || "—";
  const nombreEmpresa = (id) => empresas.find((e) => e.id === id)?.nombre || "—";

  const visibles = (puedeVerTodos ? reportes : reportes.filter((r) => esReporteDe(r, currentUser))).map((r) => ({ ...r, sem: semaforoReporte(r) }));
  const q = textoSinTildes(busqueda);
  const base = visibles.filter((r) =>
    (!fEmpresa || r.empresaId === fEmpresa) &&
    (!fResp || nombreResp(r) === fResp) &&
    (!q || textoSinTildes(`${r.autoridad} ${r.descripcion} ${r.categoria}`).includes(q)));
  const filas = base.filter((r) => !fSem || r.sem.clave === fSem).sort((a, b) => ORDEN_SEMAFORO[a.sem.clave] - ORDEN_SEMAFORO[b.sem.clave] || (a.sem.dias ?? 1e9) - (b.sem.dias ?? 1e9));
  const conteo = (c) => base.filter((r) => r.sem.clave === c).length;
  const carga = Object.values(visibles.reduce((acc, r) => {
    const n = nombreResp(r); const x = acc[n] || (acc[n] = { nombre: n, rojos: 0, total: 0 });
    x.total++; if (r.sem.clave === "rojo") x.rojos++; return acc;
  }, {})).sort((a, b) => b.rojos - a.rojos || b.total - a.total);

  const puedeRegistrar = (r) => puedeGestionar || r.responsableId === currentUser?.id;
  const nuevoVacio = { id: "", empresaId: empresas[0]?.id || "", autoridad: "", contactoNombre: "", contactoEmail: "", contactoCelular: "", descripcion: "", categoria: "", medioEnvio: "", responsableId: currentUser?.id || "", responsableTexto: "", revisoresIds: [], revisoresTexto: "", periodicidad: "mensual", ultimoEnvio: "", proximoEnvio: "", observaciones: "", historial: [] };

  const guardarForm = () => {
    if (!editando.autoridad.trim() || !editando.descripcion.trim() || !editando.empresaId) { alert("Falta la empresa, la autoridad o la descripción del reporte."); return; }
    onGuardar({ ...editando, id: editando.id || nextId(), ...(!puedeAsignar && !editando.id ? { responsableId: currentUser.id, responsableTexto: "" } : {}) });
    setEditando(null);
  };

  const exportarExcel = () => {
    const filasXls = [["Empresa", "Autoridad", "Contacto", "Email", "Celular", "Descripción del reporte", "Categoría", "Medio de envío", "Responsable", "Revisor", "Periodicidad", "Último envío", "Próximo vencimiento", "Observaciones", "Semáforo"],
      ...filas.map((r) => [nombreEmpresa(r.empresaId), r.autoridad, r.contactoNombre, r.contactoEmail, r.contactoCelular, r.descripcion, r.categoria, r.medioEnvio, nombreResp(r), nombresRevisores(r), PERIODICIDADES.find((p) => p.value === r.periodicidad)?.label || "", r.ultimoEnvio || "", r.proximoEnvio || "", r.observaciones || "", r.sem.texto])];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, XLSX.utils.aoa_to_sheet(filasXls), "Reportabilidad");
    XLSX.writeFile(libro, `reportabilidad_autoridades_${hoyLocalISO()}.xlsx`);
  };

  // ---- importar desde el Excel de reportabilidad (encabezado en dos filas: Contacto → Nombre / Email / Celular) ----
  const parseFechaTexto = (t) => {
    const s = String(t ?? "").trim().toLowerCase();
    if (!s || ["nd", "na", "n/a", "-", "—"].includes(s)) return "";
    let m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) return `${m[1]}-${m[2].padStart(2, "0")}-${m[3].padStart(2, "0")}`;
    m = s.match(/^(\d{1,2})[-\s/]([a-záéíóú]{3,})\.?[-\s/](\d{2,4})$/);
    if (m) { const m3 = textoSinTildes(m[2]).slice(0, 3); const mi = MESES_REP.indexOf({ jan: "ene", apr: "abr", aug: "ago", dec: "dic" }[m3] || m3); if (mi >= 0) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${String(mi + 1).padStart(2, "0")}-${m[1].padStart(2, "0")}`; }
    m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
    if (m) return `${m[3].length === 2 ? "20" + m[3] : m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
    return "";
  };
  const periodicidadDeTexto = (t) => {
    const s = textoSinTildes(t);
    if (!s) return "";
    if (s.includes("semanal")) return "semanal";
    if (s.includes("bimestr")) return "bimestral";
    if (s.includes("trimestr")) return "trimestral";
    if (s.includes("cuatrimestr")) return "cuatrimestral";
    if (s.includes("semestr")) return "semestral";
    if (s.includes("mensual")) return "mensual";
    if (s.includes("anual")) return "anual";
    return "eventual";
  };
  const usuarioDeTexto = (t) => {
    const palabras = textoSinTildes(t).split(/\s+/).filter((p) => p.length > 1);
    if (!palabras.length) return null;
    const exactos = usuarios.filter((u) => textoSinTildes(u.nombre) === textoSinTildes(t));
    if (exactos.length === 1) return exactos[0];
    const coinciden = usuarios.filter((u) => palabras.every((p) => textoSinTildes(u.nombre).split(/\s+/).includes(p)));
    return coinciden.length === 1 ? coinciden[0] : null;
  };
  const importarExcel = async (file) => {
    try {
      const libro = XLSX.read(await file.arrayBuffer(), { type: "array" });
      const matriz = XLSX.utils.sheet_to_json(libro.Sheets[libro.SheetNames[0]], { header: 1, defval: "", raw: false });
      const idx = matriz.findIndex((f) => f.some((v) => textoSinTildes(v) === "autoridad") && f.some((v) => textoSinTildes(v).startsWith("perio")));
      if (idx < 0) { setMensaje("No encontré la fila de encabezados (Empresa, Autoridad, Periodicidad…)."); setTimeout(() => setMensaje(""), 7000); return; }
      const sub = matriz[idx + 1] || [];
      const tieneSub = sub.some((v) => textoSinTildes(v) === "email" || textoSinTildes(v) === "nombre");
      const enc = matriz[idx].map((h, i) => textoSinTildes(tieneSub && String(sub[i] ?? "").trim() ? sub[i] : h));
      const col = (...claves) => enc.findIndex((h) => claves.some((c) => h.includes(c)));
      const c = { empresa: col("empresa"), autoridad: enc.indexOf("autoridad"), cNombre: col("nombre"), cEmail: col("email", "correo"), cCel: col("celular", "telefono"), desc: col("descripcion"), cat: col("categoria"), medio: col("medio"), resp: col("responsable"), rev: col("revisor"), per: col("periodicidad", "periocidad"), ult: col("ultimo"), prox: col("proximo", "proxima"), obs: col("observacion") };
      const val = (f, i) => (i >= 0 ? String(f[i] ?? "").trim() : "");
      const sinND = (t) => (["nd", "na", "n/a", "-"].includes(textoSinTildes(t)) ? "" : t);
      const existentes = new Set(reportes.map((r) => textoSinTildes(`${r.empresaId}|${r.autoridad}|${r.descripcion}`)));
      const lote = []; let omitidos = 0; const sinUsuario = new Set(); let sinEmpresa = 0;
      matriz.slice(idx + (tieneSub ? 2 : 1)).forEach((f) => {
        const autoridad = val(f, c.autoridad); const descripcion = val(f, c.desc);
        if (!autoridad || !descripcion) return;
        const txtEmp = textoSinTildes(val(f, c.empresa)).replace(/\s+/g, "");
        const emp = empresas.find((e) => textoSinTildes(e.nombre).replace(/\s+/g, "") === txtEmp) || empresas.find((e) => txtEmp && (textoSinTildes(e.nombre).replace(/\s+/g, "").includes(txtEmp) || txtEmp.includes(textoSinTildes(e.nombre).replace(/\s+/g, ""))));
        if (!emp) { sinEmpresa++; return; }
        if (existentes.has(textoSinTildes(`${emp.id}|${autoridad}|${descripcion}`))) { omitidos++; return; }
        const textoResp = val(f, c.resp); const resp = usuarioDeTexto(textoResp);
        if (textoResp && !resp) sinUsuario.add(textoResp);
        const revisoresIds = []; const revisoresSinMatch = [];
        val(f, c.rev).split(/,|\sy\s|\//).map((x) => x.trim()).filter((x) => x && textoSinTildes(x) !== "na").forEach((n) => { const u = usuarioDeTexto(n); if (u) revisoresIds.push(u.id); else revisoresSinMatch.push(n); });
        const periodicidad = periodicidadDeTexto(val(f, c.per)) || "eventual";
        const ultimoEnvio = parseFechaTexto(val(f, c.ult));
        let proximoEnvio = parseFechaTexto(val(f, c.prox));
        const per = PERIODICIDADES.find((p) => p.value === periodicidad);
        if (!proximoEnvio && ultimoEnvio && per && per.value !== "eventual") proximoEnvio = sumarPeriodoRep(ultimoEnvio, per);
        lote.push({ id: nextId(), empresaId: emp.id, autoridad, contactoNombre: sinND(val(f, c.cNombre)), contactoEmail: sinND(val(f, c.cEmail)), contactoCelular: sinND(val(f, c.cCel)), descripcion, categoria: val(f, c.cat), medioEnvio: val(f, c.medio), responsableId: resp?.id || "", responsableTexto: resp ? "" : textoResp, revisoresIds, revisoresTexto: revisoresSinMatch.join(", "), periodicidad, ultimoEnvio, proximoEnvio, observaciones: val(f, c.obs), historial: [] });
        existentes.add(textoSinTildes(`${emp.id}|${autoridad}|${descripcion}`));
      });
      if (lote.length) await onGuardarVarios(lote);
      setMensaje(`${lote.length} reporte(s) importado(s).${omitidos ? ` ${omitidos} ya existían.` : ""}${sinEmpresa ? ` ${sinEmpresa} fila(s) omitidas porque la empresa no coincide con el catálogo.` : ""}${sinUsuario.size ? ` Responsables que no encontré entre los usuarios (asígnalos editando el reporte): ${[...sinUsuario].slice(0, 6).join(", ")}.` : ""}`);
      setTimeout(() => setMensaje(""), 15000);
    } catch (e) { console.error(e); setMensaje("No se pudo leer el archivo Excel."); setTimeout(() => setMensaje(""), 5000); }
  };

  const inp = "border border-slate-200 rounded-md px-2 py-1.5 text-xs w-full";
  const clsPag = "w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm";
  const set = (k, v) => setEditando({ ...editando, [k]: v });

  if (editando) {
    const usuariosOrdenados = [...usuarios].sort((a, b) => a.nombre.localeCompare(b.nombre));
    return (
      <div className="space-y-4">
        <button onClick={() => setEditando(null)} className="flex items-center gap-1 text-sm text-slate-500 hover:text-slate-700"><ArrowLeft size={15} /> Volver a reportabilidad</button>
        <div className="bg-white rounded-xl border border-slate-200 p-6">
          <h2 className="text-lg font-semibold text-slate-800 mb-5">{editando.id ? "Editar reporte" : "Nuevo reporte a autoridad"}</h2>
          <div className="grid grid-cols-1 md:grid-cols-2 xl:grid-cols-12 gap-4 mb-5">
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Empresa</label><select value={editando.empresaId} onChange={(e) => set("empresaId", e.target.value)} className={clsPag}>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Autoridad</label><input value={editando.autoridad} onChange={(e) => set("autoridad", e.target.value)} placeholder="Ej. UIAF, Supertransporte, DANE" className={clsPag} /></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Categoría</label><input value={editando.categoria} onChange={(e) => set("categoria", e.target.value)} placeholder="Ej. Medio ambiente, SST, Sarlaft" className={clsPag} /></div>
            <div className="md:col-span-2 xl:col-span-8"><label className="text-xs font-medium text-slate-500 flex items-center gap-1"><ClipboardList size={12} /> Descripción del reporte</label><input value={editando.descripcion} onChange={(e) => set("descripcion", e.target.value)} className={clsPag} /></div>
            <div className="md:col-span-2 xl:col-span-4"><label className="text-xs font-medium text-slate-500">Medio de envío</label><input value={editando.medioEnvio} onChange={(e) => set("medioEnvio", e.target.value)} placeholder="Ej. A través de la web, correo" className={clsPag} /></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Contacto en la autoridad <span className="text-slate-400 font-normal">(opcional)</span></label><input value={editando.contactoNombre} onChange={(e) => set("contactoNombre", e.target.value)} className={clsPag} /></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Correo del contacto</label><input value={editando.contactoEmail} onChange={(e) => set("contactoEmail", e.target.value)} className={clsPag} /></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Celular del contacto</label><input value={editando.contactoCelular} onChange={(e) => set("contactoCelular", e.target.value)} className={clsPag} /></div>
            <div className="md:col-span-2 xl:col-span-6">
              <label className="text-xs font-medium text-slate-500">Responsable{editando.responsableTexto && !editando.responsableId ? <span className="text-amber-600 font-normal"> — el Excel decía «{editando.responsableTexto}»: elige al usuario</span> : ""}</label>
              {puedeAsignar ? <div className="mt-1"><SelectorBuscable opciones={usuariosOrdenados.map((u) => ({ value: u.id, label: u.nombre }))} value={editando.responsableId} onChange={(v) => setEditando({ ...editando, responsableId: v, responsableTexto: "" })} placeholder="Buscar al responsable…" /></div> : <div className="mt-1 text-sm text-slate-700 border border-slate-200 bg-slate-50 rounded-lg px-3 py-2">{usuarios.find((u) => u.id === (editando.responsableId || currentUser.id))?.nombre || currentUser.nombre}</div>}
            </div>
            <div className="md:col-span-2 xl:col-span-6">
              <label className="text-xs font-medium text-slate-500">Revisor(es){editando.revisoresTexto ? <span className="text-amber-600 font-normal"> — el Excel decía «{editando.revisoresTexto}»</span> : ""}</label>
              <div className="mt-1"><SelectorBuscable opciones={usuariosOrdenados.filter((u) => !(editando.revisoresIds || []).includes(u.id)).map((u) => ({ value: u.id, label: u.nombre }))} value="" onChange={(v) => v && setEditando({ ...editando, revisoresIds: [...(editando.revisoresIds || []), v] })} placeholder="Buscar y agregar un revisor…" /></div>
              {(editando.revisoresIds || []).length > 0 && (
                <div className="flex flex-wrap gap-1.5 mt-2">
                  {editando.revisoresIds.map((id) => <span key={id} className="inline-flex items-center gap-1 bg-slate-100 text-slate-700 text-xs rounded-full pl-2.5 pr-1.5 py-0.5">{usuarios.find((u) => u.id === id)?.nombre || id}<button type="button" title="Quitar" onClick={() => setEditando({ ...editando, revisoresIds: editando.revisoresIds.filter((x) => x !== id) })} className="text-slate-400 hover:text-rose-600 leading-none">×</button></span>)}
                </div>
              )}
            </div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Periodicidad</label><select value={editando.periodicidad} onChange={(e) => set("periodicidad", e.target.value)} className={clsPag}>{PERIODICIDADES.map((p) => <option key={p.value} value={p.value}>{p.label}</option>)}</select></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Último envío</label><input type="date" value={editando.ultimoEnvio || ""} onChange={(e) => set("ultimoEnvio", e.target.value)} className={clsPag} /></div>
            <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Próximo vencimiento <span className="text-slate-400 font-normal">(de aquí sale el semáforo)</span></label><input type="date" value={editando.proximoEnvio || ""} onChange={(e) => set("proximoEnvio", e.target.value)} className={clsPag} /></div>
            <div className="md:col-span-2 xl:col-span-12"><label className="text-xs font-medium text-slate-500">Observaciones</label><textarea rows={2} value={editando.observaciones || ""} onChange={(e) => set("observaciones", e.target.value)} placeholder="Notas del seguimiento (ej. pendiente confirmar la fecha con la autoridad)" className={clsPag} /></div>
          </div>
          <div className="flex justify-end gap-2">
            <button onClick={() => setEditando(null)} className="text-sm border border-slate-200 text-slate-600 px-4 py-2 rounded-lg font-medium">Cancelar</button>
            <button onClick={guardarForm} className="text-sm bg-indigo-600 text-white px-5 py-2 rounded-lg font-medium">Guardar reporte</button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div className="space-y-4">
      <div className="flex items-start justify-between gap-3 flex-wrap">
        <div>
          <h2 className="text-lg font-semibold text-slate-800">{puedeVerTodos ? "Reportabilidad a autoridades" : "Mis reportes a autoridades"}</h2>
          <p className="text-xs text-slate-400 mt-1">{puedeVerTodos ? "Reportes periódicos que la Dirección de Operaciones de Zofranca y SPD debe enviar a las autoridades." : "Solo ves los reportes donde eres responsable o revisor."} Hoy: {fechaCortaRep(hoyLocalISO())}.</p>
        </div>
        <div className="flex items-center gap-2 flex-wrap">
          <button onClick={() => setVerAvisos((v) => !v)} className="text-xs bg-white border border-slate-200 text-slate-600 px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Info size={13} /> ¿Cómo funcionan los avisos?</button>
          <button onClick={exportarExcel} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><FileText size={13} /> Excel</button>
          {puedeGestionar && (
            <label className="text-xs bg-white border border-slate-200 text-slate-600 px-3 py-1.5 rounded-md font-medium flex items-center gap-1 cursor-pointer"><UploadIcon size={13} /> Importar Excel
              <input type="file" accept=".xlsx,.xls" className="hidden" onChange={(e) => { if (e.target.files[0]) importarExcel(e.target.files[0]); e.target.value = ""; }} />
            </label>
          )}
          <button onClick={() => setEditando({ ...nuevoVacio })} className="text-xs bg-indigo-600 text-white px-3 py-1.5 rounded-md font-medium flex items-center gap-1"><Plus size={13} /> Nuevo reporte</button>
        </div>
      </div>

      {mensaje && <div className="text-xs bg-indigo-50 border border-indigo-100 text-indigo-700 rounded-lg px-3 py-2">{mensaje}</div>}

      {verAvisos && (
        <div className="bg-white rounded-xl border border-slate-200 p-4 text-xs text-slate-600 space-y-1.5">
          <div className="font-semibold text-slate-700">Semáforo y avisos</div>
          <div>El color se calcula solo con la fecha del próximo vencimiento: <b className="text-rose-700">rojo</b> 7 días o menos (incluye vencidos), <b className="text-amber-700">amarillo</b> de 8 a 20 días y <b className="text-emerald-700">verde</b> más de 20 días.</div>
          <div>Cuando un reporte tuyo (como responsable o revisor) está en rojo o amarillo, aparece en la <b>campanita</b> y en el menú. El aviso se quita solo cuando registras el envío.</div>
          <div>Al registrar un envío (con su evidencia) el reporte queda en el historial y el próximo vencimiento se calcula según su periodicidad.</div>
        </div>
      )}

      <div className="grid grid-cols-2 lg:grid-cols-4 gap-3">
        {["rojo", "amarillo", "verde", "nada"].map((c) => (
          <button key={c} onClick={() => setFSem(fSem === c ? "" : c)} className={`text-left bg-white rounded-xl border p-3 ${fSem === c ? "border-indigo-500 ring-1 ring-indigo-500" : "border-slate-200"}`}>
            <div className="flex items-center gap-2 text-xs font-medium text-slate-700"><span className={`w-2.5 h-2.5 rounded-full ${ESTILO_SEMAFORO[c].dot}`} />{ESTILO_SEMAFORO[c].nombre}</div>
            <div className="text-2xl font-semibold text-slate-800 mt-1">{conteo(c)}</div>
            <div className="text-[11px] text-slate-400">{ESTILO_SEMAFORO[c].ayuda}</div>
          </button>
        ))}
      </div>

      {puedeVerTodos && carga.length > 1 && (
        <div className="bg-white rounded-xl border border-slate-200 p-3">
          <div className="text-xs font-medium text-slate-700 mb-2">Carga por responsable <span className="font-normal text-slate-400">· clic para filtrar</span></div>
          <div className="flex flex-wrap gap-2">
            {carga.map((x) => (
              <button key={x.nombre} onClick={() => setFResp(fResp === x.nombre ? "" : x.nombre)} className={`flex items-center gap-1.5 border rounded-full px-3 py-1 text-xs ${fResp === x.nombre ? "border-indigo-500 bg-indigo-50 text-indigo-700" : "border-slate-200 bg-slate-50 text-slate-700"}`}>
                <span className="font-medium">{x.nombre}</span>
                {x.rojos > 0 && <span className="bg-rose-100 text-rose-700 rounded-full px-1.5 font-semibold">{x.rojos}</span>}
                <span className="text-slate-400">de {x.total}</span>
              </button>
            ))}
          </div>
        </div>
      )}

      <FiltrosPlegables activos={!!(fEmpresa || fResp || fSem || busqueda)} className="flex items-center gap-2 flex-wrap">
        <select value={fEmpresa} onChange={(e) => setFEmpresa(e.target.value)} className="border border-slate-200 rounded-md px-2 py-1.5 text-xs bg-white">
          <option value="">Todas las empresas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}
        </select>
        <input value={busqueda} onChange={(e) => setBusqueda(e.target.value)} placeholder="Buscar autoridad o reporte…" className="border border-slate-200 rounded-md px-2 py-1.5 text-xs bg-white min-w-[220px]" />
        {(fEmpresa || fResp || fSem || busqueda) && <button onClick={() => { setFEmpresa(""); setFResp(""); setFSem(""); setBusqueda(""); }} className="text-xs text-indigo-600 font-medium">Quitar filtros</button>}
        <span className="text-[11px] text-slate-400 ml-auto">{filas.length} reporte(s)</span>
      </FiltrosPlegables>

      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        {filas.length === 0 ? (
          <div className="p-8 text-center text-sm text-slate-400">{reportes.length === 0 ? (puedeGestionar ? "Aún no hay reportes. Importa el Excel de reportabilidad o crea uno con «Nuevo reporte»." : "Aún no tienes reportes. Crea uno con «Nuevo reporte».") : "No hay reportes con esos filtros."}</div>
        ) : (
          <table className="w-full table-fixed text-xs">
            <colgroup><col style={{ width: "14%" }} /><col style={{ width: "28%" }} /><col style={{ width: "15%" }} /><col style={{ width: "12%" }} /><col style={{ width: "9%" }} /><col style={{ width: "13%" }} /><col style={{ width: "9%" }} /></colgroup>
            <thead className="bg-slate-50 text-slate-500 text-left">
              <tr>
                <th className="px-3 py-2 font-medium">Semáforo</th><th className="px-3 py-2 font-medium">Reporte</th><th className="px-3 py-2 font-medium">Responsable</th>
                <th className="px-3 py-2 font-medium">Periodicidad</th><th className="px-3 py-2 font-medium">Próximo</th><th className="px-3 py-2 font-medium">Observaciones</th><th className="px-3 py-2"></th>
              </tr>
            </thead>
            <tbody>
              {filas.map((r) => (
                <React.Fragment key={r.id}>
                  <tr onClick={() => setAbierto(abierto === r.id ? null : r.id)} className="border-t border-slate-100 hover:bg-slate-50 cursor-pointer align-top">
                    <td className="px-3 py-2.5 whitespace-nowrap"><span className={`inline-flex items-center gap-1.5 border rounded-full px-2.5 py-0.5 font-medium ${ESTILO_SEMAFORO[r.sem.clave].chip}`}><span className={`w-2 h-2 rounded-full shrink-0 ${ESTILO_SEMAFORO[r.sem.clave].dot}`} />{r.sem.texto.replace("hace ", "")}</span></td>
                    <td className="px-3 py-2.5 break-words"><div className="font-semibold text-slate-700">{r.autoridad}</div><div className="text-slate-600">{r.descripcion}</div><div className="text-[10px] text-slate-400">{nombreEmpresa(r.empresaId)}{r.categoria ? ` · ${r.categoria}` : ""}</div></td>
                    <td className="px-3 py-2.5 break-words">{nombreResp(r)}</td>
                    <td className="px-3 py-2.5"><div>{PERIODICIDADES.find((p) => p.value === r.periodicidad)?.label.replace(" (sin fecha fija)", "") || "—"}</div><div className="text-[10px] text-slate-400 whitespace-nowrap">Último: {fechaCortaRep(r.ultimoEnvio)}</div></td>
                    <td className="px-3 py-2.5 whitespace-nowrap font-medium text-slate-700">{fechaCortaRep(r.proximoEnvio)}</td>
                    <td className="px-3 py-2.5 text-slate-500 break-words" title={r.observaciones || ""}><div className="line-clamp-3">{r.observaciones || "—"}</div></td>
                    <td className="px-3 py-2.5 text-right" onClick={(e) => e.stopPropagation()}>
                      {puedeRegistrar(r) && <button onClick={() => setRegistrando({ r, fecha: hoyLocalISO(), proximo: calcularProximoReporte(r, hoyLocalISO()), evidencia: "", nota: "" })} className="text-[11px] leading-tight border border-indigo-600 text-indigo-600 px-1.5 py-1 rounded-md font-medium">Registrar envío</button>}
                    </td>
                  </tr>
                  {abierto === r.id && (
                    <tr className="bg-slate-50/70">
                      <td colSpan={7} className="px-4 py-3">
                        <div className="grid md:grid-cols-3 gap-4 text-xs text-slate-600">
                          <div className="space-y-0.5">
                            <div className="font-medium text-slate-700">Contacto en la autoridad</div>
                            <div>{r.contactoNombre || "—"}</div>
                            <div>{r.contactoEmail ? <a href={`mailto:${r.contactoEmail.split(/[;,\s]+/)[0]}`} onClick={(e) => e.stopPropagation()} className="text-indigo-600 underline">{r.contactoEmail}</a> : "—"}</div>
                            <div className="flex items-center gap-2 flex-wrap">{r.contactoCelular || "—"}
                              {urlWhatsApp(r.contactoCelular, `Hola${r.contactoNombre ? " " + r.contactoNombre.split(/\s+/)[0] : ""}, le escribo de ${nombreEmpresa(r.empresaId)} sobre el reporte «${r.descripcion}».`) && (
                                <a href={urlWhatsApp(r.contactoCelular, `Hola${r.contactoNombre ? " " + r.contactoNombre.split(/\s+/)[0] : ""}, le escribo de ${nombreEmpresa(r.empresaId)} sobre el reporte «${r.descripcion}».`)} target="_blank" rel="noopener noreferrer" onClick={(e) => e.stopPropagation()} title="Abrir chat de WhatsApp con el contacto" className="inline-flex items-center gap-1 bg-emerald-600 text-white rounded-md px-2 py-0.5 text-[11px] font-medium"><MessageCircle size={12} /> WhatsApp</a>
                              )}
                            </div>
                          </div>
                          <div className="space-y-0.5">
                            <div className="font-medium text-slate-700">Cómo se envía</div>
                            <div>{r.medioEnvio || "—"}</div>
                            <div className="pt-1"><span className="text-slate-400">Responsable:</span> <span className="font-medium text-slate-700">{nombreResp(r)}</span></div>
                            <div><span className="text-slate-400">Revisor(es):</span> {nombresRevisores(r)}</div>
                            <div className="pt-2 font-medium text-slate-700">Observaciones</div>
                            <div className="whitespace-pre-wrap break-words">{r.observaciones ? r.observaciones : <span className="text-slate-400">Sin observaciones.</span>}</div>
                          </div>
                          <div className="space-y-1">
                            <div className="font-medium text-slate-700">Historial de envíos</div>
                            {(r.historial || []).length === 0 ? <div className="text-slate-400">Todavía no hay envíos registrados en la aplicación.</div> : (r.historial || []).slice(0, 8).map((h) => (
                              <div key={h.id} className="flex items-center gap-2 flex-wrap">
                                <span className="font-medium">{fechaCortaRep(h.fecha)}</span><span className="text-slate-400">por {h.porNombre}</span>
                                {h.evidencia && <EnlacePrivado path={h.evidencia} className="text-indigo-600 underline">evidencia</EnlacePrivado>}
                                {h.nota && <span className="text-slate-500">· {h.nota}</span>}
                              </div>
                            ))}
                          </div>
                        </div>
                        {puedeAsignar && (
                          <div className="flex gap-3 mt-3">
                            <button onClick={() => setAsignando({ id: r.id, responsableId: r.responsableId || "", revisoresIds: [...(r.revisoresIds || [])], r })} className="text-xs text-indigo-600 font-medium flex items-center gap-1"><Users size={12} /> Asignar responsable</button>
                          </div>
                        )}
                        {(puedeGestionar || r.responsableId === currentUser?.id) && (
                          <div className="flex gap-3 mt-3">
                            <button onClick={() => setEditando({ ...nuevoVacio, ...r, sem: undefined })} className="text-xs text-indigo-600 font-medium flex items-center gap-1"><Pencil size={12} /> Editar</button>
                            {puedeGestionar && <button onClick={() => { if (window.confirm(`¿Eliminar el reporte «${r.descripcion}» de ${r.autoridad}? Se pierde también su historial.`)) onEliminar(r.id); }} className="text-xs text-rose-600 font-medium flex items-center gap-1"><Trash2 size={12} /> Eliminar</button>}
                          </div>
                        )}
                      </td>
                    </tr>
                  )}
                </React.Fragment>
              ))}
            </tbody>
          </table>
        )}
      </div>

      {asignando && (() => {
        const ordenados = [...usuarios].sort((a, b) => a.nombre.localeCompare(b.nombre));
        return (
          <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4" onClick={() => setAsignando(null)}>
            <div className="bg-white rounded-xl w-full max-w-lg p-5 space-y-3" onClick={(e) => e.stopPropagation()}>
              <h3 className="text-sm font-semibold text-slate-800">Asignar responsable</h3>
              <div className="text-xs text-slate-500">{asignando.r.autoridad} — {asignando.r.descripcion} ({nombreEmpresa(asignando.r.empresaId)})</div>
              <div><label className="text-xs font-medium text-slate-500">Responsable</label>
                <div className="mt-1"><SelectorBuscable opciones={ordenados.map((u) => ({ value: u.id, label: u.nombre }))} value={asignando.responsableId} onChange={(v) => setAsignando({ ...asignando, responsableId: v })} placeholder="Buscar al responsable…" /></div>
              </div>
              <div><label className="text-xs font-medium text-slate-500">Revisor(es)</label>
                <div className="mt-1"><SelectorBuscable opciones={ordenados.filter((u) => !asignando.revisoresIds.includes(u.id)).map((u) => ({ value: u.id, label: u.nombre }))} value="" onChange={(v) => v && setAsignando({ ...asignando, revisoresIds: [...asignando.revisoresIds, v] })} placeholder="Buscar y agregar un revisor…" /></div>
                {asignando.revisoresIds.length > 0 && <div className="flex flex-wrap gap-1.5 mt-2">{asignando.revisoresIds.map((id) => <span key={id} className="inline-flex items-center gap-1 bg-slate-100 text-slate-700 text-xs rounded-full pl-2.5 pr-1.5 py-0.5">{usuarios.find((u) => u.id === id)?.nombre || id}<button type="button" title="Quitar" onClick={() => setAsignando({ ...asignando, revisoresIds: asignando.revisoresIds.filter((x) => x !== id) })} className="text-slate-400 hover:text-rose-600 leading-none">×</button></span>)}</div>}
              </div>
              <div className="text-[11px] text-slate-400">La persona asignada verá este reporte en «Mis reportes» y recibirá los avisos en la campanita.</div>
              <div className="flex justify-end gap-2">
                <button onClick={() => setAsignando(null)} className="text-xs border border-slate-200 text-slate-600 px-3 py-1.5 rounded-md font-medium">Cancelar</button>
                <button onClick={() => { if (!asignando.responsableId) { alert("Elige al responsable."); return; } const { sem, ...limpio } = asignando.r; onGuardar({ ...limpio, responsableId: asignando.responsableId, responsableTexto: "", revisoresIds: asignando.revisoresIds, revisoresTexto: "" }); setAsignando(null); }} className="text-xs bg-indigo-600 text-white px-4 py-1.5 rounded-md font-medium">Guardar</button>
              </div>
            </div>
          </div>
        );
      })()}

      {registrando && (
        <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4" onClick={() => setRegistrando(null)}>
          <div className="bg-white rounded-xl w-full max-w-lg p-5 space-y-3" onClick={(e) => e.stopPropagation()}>
            <h3 className="text-sm font-semibold text-slate-800">Registrar envío</h3>
            <div className="text-xs text-slate-500">{registrando.r.autoridad} — {registrando.r.descripcion} ({nombreEmpresa(registrando.r.empresaId)})</div>
            <div className="grid sm:grid-cols-2 gap-3">
              <CampoRep label="Fecha en que se envió"><input type="date" value={registrando.fecha} max={hoyLocalISO()} onChange={(e) => setRegistrando({ ...registrando, fecha: e.target.value, proximo: calcularProximoReporte(registrando.r, e.target.value) })} className={inp} /></CampoRep>
              <CampoRep label={registrando.r.periodicidad === "eventual" ? "Próximo vencimiento (no aplica)" : "Próximo vencimiento (automático, ajustable)"}><input type="date" disabled={registrando.r.periodicidad === "eventual"} value={registrando.proximo} onChange={(e) => setRegistrando({ ...registrando, proximo: e.target.value })} className={inp} /></CampoRep>
            </div>
            <CampoRep label="Evidencia del envío (PDF o imagen, opcional)"><AdjuntarArchivo nombre={registrando.evidencia} carpeta="reportes-autoridades" label="Adjuntar evidencia" onSeleccionar={(ruta) => setRegistrando({ ...registrando, evidencia: ruta })} /></CampoRep>
            <CampoRep label="Nota (opcional)"><input value={registrando.nota} onChange={(e) => setRegistrando({ ...registrando, nota: e.target.value })} placeholder="Ej. radicado 12345" className={inp} /></CampoRep>
            <div className="text-[11px] text-slate-400">Al guardar, el reporte pasa a su siguiente fecha y queda este envío en el historial.</div>
            <div className="flex justify-end gap-2">
              <button onClick={() => setRegistrando(null)} className="text-xs border border-slate-200 text-slate-600 px-3 py-1.5 rounded-md font-medium">Cancelar</button>
              <button onClick={() => {
                if (!registrando.fecha) { alert("Escribe la fecha del envío."); return; }
                const r = registrando.r;
                const { sem, ...limpio } = r;
                onGuardar({ ...limpio, ultimoEnvio: registrando.fecha, proximoEnvio: registrando.proximo || "", historial: [{ id: nextId(), fecha: registrando.fecha, evidencia: registrando.evidencia, nota: registrando.nota.trim(), vencia: r.proximoEnvio || "", porId: currentUser.id, porNombre: currentUser.nombre }, ...(r.historial || [])] });
                setRegistrando(null);
              }} className="text-xs bg-indigo-600 text-white px-4 py-1.5 rounded-md font-medium">Guardar envío</button>
            </div>
          </div>
        </div>
      )}
    </div>
  );
}

function NotificacionesBell({ notificaciones, onMarcarLeida, onMarcarTodasLeidas, onAbrir, onBorrar, onBorrarTodas, onAbrirReporte, onAbrirProyecto }) {
  const [abierto, setAbierto] = useState(false);
  const ref = useRef(null);
  const sinLeer = notificaciones.filter((n) => !n.leida).length;

  useEffect(() => {
    const cerrarSiFuera = (e) => { if (ref.current && !ref.current.contains(e.target)) setAbierto(false); };
    document.addEventListener("mousedown", cerrarSiFuera);
    return () => document.removeEventListener("mousedown", cerrarSiFuera);
  }, []);

  const clickNotificacion = (n) => {
    if (n.proyectoId) { if (onAbrirProyecto) onAbrirProyecto(n.proyectoId); setAbierto(false); return; }
    if (n.reporteId) { if (onAbrirReporte) onAbrirReporte(n.reporteId); setAbierto(false); return; }
    if (!n.leida) onMarcarLeida(n.id);
    if (n.solicitudId) onAbrir(n.solicitudId);
    setAbierto(false);
  };

  const hace = (fechaISO) => {
    const dif = Date.now() - new Date(fechaISO).getTime();
    const min = Math.floor(dif / 60000);
    if (min < 1) return "Ahora";
    if (min < 60) return `Hace ${min} min`;
    const horas = Math.floor(min / 60);
    if (horas < 24) return `Hace ${horas} h`;
    return `Hace ${Math.floor(horas / 24)} d`;
  };

  return (
    <div ref={ref} className="relative z-40">
      <button onClick={() => setAbierto((v) => !v)} className="relative bg-white border border-slate-200 rounded-full p-2.5 shadow-sm hover:bg-slate-50">
        <Bell size={18} className="text-slate-600" />
        {sinLeer > 0 && <span className="absolute -top-1 -right-1 bg-rose-600 text-white text-[10px] font-semibold rounded-full min-w-[16px] h-4 px-1 flex items-center justify-center">{sinLeer > 9 ? "9+" : sinLeer}</span>}
      </button>
      {abierto && (
        <div className="absolute right-0 mt-2 w-80 bg-white border border-slate-200 rounded-xl shadow-lg overflow-hidden">
          <div className="px-4 py-3 border-b border-slate-100 flex items-center justify-between">
            <span className="text-sm font-medium text-slate-700">Notificaciones</span>
            <div className="flex items-center gap-3">
              {sinLeer > 0 && <button onClick={onMarcarTodasLeidas} className="text-[11px] text-indigo-600 font-medium">Marcar todas leídas</button>}
              {onBorrarTodas && notificaciones.length > 0 && <button onClick={() => { if (window.confirm("¿Borrar todas tus notificaciones?")) onBorrarTodas(); }} className="text-[11px] text-slate-500 hover:text-rose-600 font-medium">Borrar todas</button>}
            </div>
          </div>
          <div className="max-h-96 overflow-y-auto">
            {notificaciones.length === 0 ? (
              <div className="px-4 py-8 text-center text-xs text-slate-400">No tienes notificaciones todavía.</div>
            ) : (
              notificaciones.map((n) => (
                <div key={n.id} onClick={() => clickNotificacion(n)} className={`px-4 py-2.5 border-b border-slate-50 cursor-pointer hover:bg-slate-50 ${!n.leida ? "bg-indigo-50/40" : ""}`}>
                  <div className="flex items-start gap-2">
                    {!n.leida && <span className={`w-1.5 h-1.5 rounded-full mt-1.5 shrink-0 ${n.reporteId ? (n.clave === "rojo" ? "bg-rose-600" : "bg-amber-500") : "bg-indigo-600"}`} />}
                    <div className="min-w-0 flex-1">
                      <div className={`text-xs ${!n.leida ? "text-slate-700 font-medium" : "text-slate-500"}`}>{n.mensaje}</div>
                      <div className="text-[10px] text-slate-400 mt-0.5">{n.reporteId ? "Reportabilidad a autoridades" : hace(n.creadoEn)}</div>
                    </div>
                    {onBorrar && !n.reporteId && <button title="Borrar esta notificación" onClick={(e) => { e.stopPropagation(); onBorrar(n.id); }} className="text-slate-300 hover:text-rose-500 text-sm leading-none shrink-0">×</button>}
                  </div>
                </div>
              ))
            )}
          </div>
        </div>
      )}
    </div>
  );
}

export default function App() {
  // --- Catálogos leídos/guardados en Supabase (áreas, departamentos, empresas, proveedores, ítems, centros de costo, conceptos de gasto, usuarios) ---
  const { datos: areas, cargando: cargandoAreas, guardar: guardarArea, eliminar: eliminarArea, guardarLote: guardarAreasLote } = useSupabaseTable('areas', {
    desdeDb: areaDesdeDb,
    haciaDb: areaHaciaDb,
    orderBy: 'nombre',
  });
  // se actualiza durante el render (no en un efecto) para que ningún componente hijo lea un mapa viejo
  useMemo(() => { __directorPorArea = construirMapaDirectores(areas); }, [areas]);
  const { datos: departamentos, cargando: cargandoDepartamentos, guardar: guardarDepartamento, eliminar: eliminarDepartamento } = useSupabaseTable('departamentos', {
    desdeDb: (r) => ({ id: r.id, nombre: r.nombre, areaId: r.area_id }),
    haciaDb: (r) => ({ id: r.id, nombre: r.nombre, area_id: r.areaId }),
    orderBy: 'nombre',
  });
  const { datos: empresas, cargando: cargandoEmpresas, guardar: guardarEmpresa, eliminar: eliminarEmpresa } = useSupabaseTable('empresas', {
    desdeDb: (r) => ({ id: r.id, nombre: r.nombre, nit: r.nit, logoUrl: r.logo_url }),
    haciaDb: (r) => ({ id: r.id, nombre: r.nombre, nit: r.nit, logo_url: r.logoUrl }),
    orderBy: 'nombre',
  });
  const { datos: proveedores, cargando: cargandoProveedores, guardar: guardarProveedorBase, eliminar: eliminarProveedor, guardarVarios: importarProveedores, recargar: recargarProveedores } = useSupabaseTable('proveedores', {
    desdeDb: (r) => ({ id: r.id, nombre: r.nombre, tipoProveedor: r.tipo_proveedor, nit: r.nit, ciudad: r.ciudad, direccion: r.direccion, telefono: r.telefono, representanteLegal: r.representante_legal, actividadEconomica: r.actividad_economica, suministra: r.servicio_producto || "", categoria: r.categoria || "", datosPendientes: r.datos_pendientes || "no", contacto: r.contacto, email: r.email, email2: r.email2, personaNatural: r.persona_natural || "no", _hayColPersNat: r.persona_natural !== undefined }),
    // persona_natural solo se envía si la columna ya existe en la tabla (o si se marcó «Sí»): sin ella, lo demás se sigue guardando igual
    haciaDb: (r) => ({ id: r.id, nombre: r.nombre, tipo_proveedor: r.tipoProveedor, nit: r.nit, ciudad: r.ciudad, direccion: r.direccion, telefono: r.telefono, representante_legal: r.representanteLegal, actividad_economica: r.actividadEconomica, servicio_producto: r.suministra || null, categoria: r.categoria || null, datos_pendientes: r.datosPendientes || "no", contacto: r.contacto, email: r.email, email2: r.email2, ...((r.personaNatural === "si" || r._hayColPersNat) ? { persona_natural: r.personaNatural === "si" ? "si" : "no" } : {}) }),
    orderBy: 'nombre',
  });
  const { datos: reportes, guardar: guardarReporte, eliminar: eliminarReporte, guardarVarios: importarReportes } = useSupabaseTable('reportes_autoridades', {
    desdeDb: (r) => ({ id: r.id, empresaId: r.empresa_id, autoridad: r.autoridad || "", contactoNombre: r.contacto_nombre || "", contactoEmail: r.contacto_email || "", contactoCelular: r.contacto_celular || "", descripcion: r.descripcion || "", categoria: r.categoria || "", medioEnvio: r.medio_envio || "", responsableId: r.responsable_id || "", responsableTexto: r.responsable_texto || "", revisoresIds: r.revisores_ids || [], revisoresTexto: r.revisores_texto || "", periodicidad: r.periodicidad || "mensual", ultimoEnvio: r.ultimo_envio || "", proximoEnvio: r.proximo_envio || "", observaciones: r.observaciones || "", historial: r.historial || [] }),
    haciaDb: (r) => ({ id: r.id, empresa_id: r.empresaId, autoridad: r.autoridad, contacto_nombre: r.contactoNombre || null, contacto_email: r.contactoEmail || null, contacto_celular: r.contactoCelular || null, descripcion: r.descripcion, categoria: r.categoria || null, medio_envio: r.medioEnvio || null, responsable_id: r.responsableId || null, responsable_texto: r.responsableTexto || null, revisores_ids: r.revisoresIds || [], revisores_texto: r.revisoresTexto || null, periodicidad: r.periodicidad || "mensual", ultimo_envio: r.ultimoEnvio || null, proximo_envio: r.proximoEnvio || null, observaciones: r.observaciones || null, historial: r.historial || [] }),
    orderBy: 'autoridad',
  });
  const { datos: proyectos, guardar: guardarProyecto, eliminar: eliminarProyecto } = useSupabaseTable('proyectos', {
    desdeDb: (r) => ({ id: r.id, empresaId: r.empresa_id || "", nombre: r.nombre || "", descripcion: r.descripcion || "", responsableId: r.responsable_id || "", directorId: r.director_id || "", fechaInicio: r.fecha_inicio || "", fechaFin: r.fecha_fin || "", creadoPor: r.creado_por || "", anioEjecucion: r.anio_ejecucion || "" }),
    haciaDb: (r) => ({ id: r.id, empresa_id: r.empresaId || null, nombre: r.nombre, descripcion: r.descripcion || null, responsable_id: r.responsableId || null, director_id: r.directorId || null, fecha_inicio: r.fechaInicio || null, fecha_fin: r.fechaFin || null, creado_por: r.creadoPor || null, anio_ejecucion: r.anioEjecucion || null }),
    orderBy: 'nombre',
  });
  const { datos: actividadesProy, guardar: guardarActividadProy, eliminar: eliminarActividadProy, guardarVarios: guardarActividadesProy } = useSupabaseTable('actividades_proyecto', {
    desdeDb: (r) => ({ id: r.id, proyectoId: r.proyecto_id, anioEjecucion: r.anio_ejecucion || "", empresaId: r.empresa_id || "", directorId: r.director_id || "", fechaInicio: r.fecha_inicio || "", descripcion: r.descripcion || "", desafio: r.desafio || "medio", responsableId: r.responsable_id || "", fechaEstimada: r.fecha_estimada || "", fechaReal: r.fecha_real || "", avance: r.avance || 0, estado: r.estado || "por_iniciar", observaciones: r.observaciones || "", adjuntos: r.adjuntos || [], serieId: r.serie_id || null, nroSerie: r.nro_serie || null, reaperturas: r.reaperturas || 0, historial: r.historial || [] }),
    haciaDb: (r) => ({ id: r.id, proyecto_id: r.proyectoId, anio_ejecucion: r.anioEjecucion || null, empresa_id: r.empresaId || null, director_id: r.directorId || null, fecha_inicio: r.fechaInicio || null, descripcion: r.descripcion, desafio: r.desafio || "medio", responsable_id: r.responsableId || null, fecha_estimada: r.fechaEstimada || null, fecha_real: r.fechaReal || null, avance: Number(r.avance) || 0, estado: r.estado || "por_iniciar", observaciones: r.observaciones || null, adjuntos: r.adjuntos || [], serie_id: r.serieId || null, nro_serie: r.nroSerie || null, reaperturas: r.reaperturas || 0, historial: r.historial || [] }),
    orderBy: 'fecha_estimada',
  });
  const { datos: usuarios, cargando: cargandoUsuarios, guardar: guardarUsuario, eliminar: eliminarUsuario, guardarVarios: importarUsuarios, recargar: recargarUsuarios } = useSupabaseTable('usuarios', {
    desdeDb: (r) => ({ id: r.id, nombre: r.nombre, email: r.email, cargo: r.cargo, areaId: r.area_id, areasAdicionales: r.areas_adicionales || [], rol: r.rol, firmaFotoUrl: r.firma_foto_url, sinAutoridades: r.sin_autoridades ? "si" : "no", _hayColSinAut: r.sin_autoridades !== undefined, borrarProyectos: r.puede_borrar_proyectos ? "si" : "no", _hayColBorrar: r.puede_borrar_proyectos !== undefined, borrarSolicitudes: r.puede_borrar_solicitudes ? "si" : "no", _hayColBorrarSol: r.puede_borrar_solicitudes !== undefined, verContratos: r.puede_ver_contratos ? "si" : "no", _hayColContr: r.puede_ver_contratos !== undefined }),
    haciaDb: (r) => ({ id: r.id, nombre: r.nombre, email: r.email, cargo: r.cargo, area_id: r.areaId, areas_adicionales: r.areasAdicionales || [], rol: r.rol, ...((r.sinAutoridades === "si" || r._hayColSinAut) ? { sin_autoridades: r.sinAutoridades === "si" } : {}), ...((r.borrarProyectos === "si" || r._hayColBorrar) ? { puede_borrar_proyectos: r.borrarProyectos === "si" } : {}), ...((r.borrarSolicitudes === "si" || r._hayColBorrarSol) ? { puede_borrar_solicitudes: r.borrarSolicitudes === "si" } : {}), ...((r.verContratos === "si" || r._hayColContr) ? { puede_ver_contratos: r.verContratos === "si" } : {}) }),
    orderBy: 'nombre',
  });
  const { datos: parametros, guardar: guardarParametro } = useSupabaseTable('parametros', {
    desdeDb: (r) => ({ id: r.id, clave: r.clave, valor: Number(r.valor) }),
    haciaDb: (r) => ({ id: r.id, clave: r.clave, valor: r.valor }),
  });
  // los umbrales vigentes: se toman de la tabla en cada pintado, así el cambio aplica a toda la app de inmediato
  { const d = parametros.find((x) => x.clave === "umbral_direccion"), g = parametros.find((x) => x.clave === "umbral_gerencia");
    if (d && d.valor >= 0) UMBRAL_DIRECCION = d.valor; if (g && g.valor >= 0) UMBRAL_GERENCIA = g.valor; }
  const { datos: permisos, cargando: cargandoPermisos, guardar: guardarPermiso } = useSupabaseTable('permisos', {
    desdeDb: (r) => ({ id: r.id, rol: r.rol, permiso: r.permiso, activo: r.activo }),
    haciaDb: (r) => ({ id: r.id, rol: r.rol, permiso: r.permiso, activo: r.activo }),
    orderBy: 'rol',
  });
  // sincroniza el mapa en memoria que usan todas las funciones "puedeXxx" cada vez que
  // cambian los permisos — así se reflejan de inmediato en toda la app, sin recargar.
  useEffect(() => { __permisosPorRol = construirMapaPermisos(permisos); }, [permisos]);
  // con el fondo de color, los campos donde se digita deben verse en blanco para distinguirlos del resto de la pantalla.
  // Va en la capa "base" de Tailwind: cualquier clase propia (bg-slate-50 en un campo bloqueado, por ejemplo) sigue mandando.
  useEffect(() => {
    if (document.getElementById("campos-blancos")) return;
    const st = document.createElement("style");
    st.id = "campos-blancos";
    st.textContent = "@layer base { input:not([type=checkbox]):not([type=radio]):not([type=range]):not([type=color]):not([type=file]), select, textarea { background-color: #fff; } }";
    document.head.appendChild(st);
  }, []);
  const togglePermiso = (rol, permisoKey) => {
    const actual = permisos.find((p) => p.rol === rol && p.permiso === permisoKey);
    if (actual) guardarPermiso({ ...actual, activo: !actual.activo });
    else guardarPermiso({ id: nextId(), rol, permiso: permisoKey, activo: true });
  };
  const { datos: itemsCatalogo, cargando: cargandoItems, guardar: guardarItemCatalogo, eliminar: eliminarItemCatalogo, guardarVarios: importarItems } = useSupabaseTable('items_catalogo', {
    desdeDb: (r) => ({ id: r.id, nombre: r.nombre, unidadDefault: r.unidad_default, categoria: r.categoria }),
    haciaDb: (r) => ({ id: r.id, nombre: r.nombre, unidad_default: r.unidadDefault, categoria: r.categoria }),
    orderBy: 'nombre',
  });
  const { datos: conceptosGasto, cargando: cargandoConceptos, guardar: guardarConceptoGasto, eliminar: eliminarConceptoGasto, guardarVarios: importarConceptos } = useSupabaseTable('conceptos_gasto', {
    orderBy: 'nombre',
    desdeDb: (r) => ({ id: r.id, empresaId: r.empresa_id, grupo: r.grupo || "", codigo: r.codigo || "", nombre: r.nombre, centroCosto: r.centro_costo || "" }),
    haciaDb: (r) => ({ id: r.id, empresa_id: r.empresaId || null, grupo: r.grupo || "", codigo: r.codigo || "", nombre: r.nombre, centro_costo: r.centroCosto || "" }),
  });
  const cargandoCatalogos = cargandoAreas || cargandoDepartamentos || cargandoEmpresas || cargandoProveedores || cargandoUsuarios || cargandoItems || cargandoConceptos;

  const [historico, setHistorico] = useState(HISTORICO_INIT);
  const { solicitudes: solicitudesDB, cargando: cargandoSolicitudes, crear: crearSolicitudDB, actualizar: actualizarSolicitudDB, eliminar: eliminarSolicitudDB, recargar: recargarSolicitudes, recargarUna: recargarUnaSolicitud } = useSolicitudes();
  const solicitudes = useMemo(() => solicitudesDB.map(normalizarEstadoLegado), [solicitudesDB]);
  // unidades de medida: las crea Compras en Catálogo → Unidades de medida. Mientras ese catálogo esté vacío (o la tabla aún no exista) se usan las base.
  const { datos: unidadesCat, guardar: guardarUnidad, eliminar: eliminarUnidad } = useSupabaseTable('unidades_medida', { orderBy: 'nombre' });
  const unidadesLista = useMemo(() => (unidadesCat.length ? unidadesCat.map((u) => u.nombre) : UNIDADES), [unidadesCat]);
  const valorUnidades = useMemo(() => ({ lista: unidadesLista }), [unidadesLista]);
  const [tab, setTab] = useState("inicio");
  const [abierta, setAbierta] = useState(null);
  const [catSubInicial, setCatSubInicial] = useState(null);
  const [proyectoInicial, setProyectoInicial] = useState(null);
  // los proveedores los crean y editan varios usuarios: se vuelven a leer al abrir una solicitud, al volver a la pestaña y cada 30 s,
  // para que lo que guardó otro usuario (nombre, NIT…) aparezca sin tener que recargar la página
  // el traductor automático de Chrome reescribe el contenido de la página y rompe React (pantalla en blanco al cambiar de vista): se avisa que la app ya está en español
  useEffect(() => {
    document.documentElement.lang = "es"; document.documentElement.setAttribute("translate", "no");
    // ícono y título de la pestaña del navegador: logo Gestión CAP
    try {
      const svg = '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 92 92" font-family="Arial,sans-serif" font-weight="800" font-size="18" text-anchor="middle" fill="#fff"><circle cx="46" cy="28" r="26" fill="#6F6700"/><circle cx="27" cy="62" r="26" fill="#2E8B57" fill-opacity=".9"/><circle cx="65" cy="62" r="26" fill="#E0A100" fill-opacity=".9"/><text x="46" y="34">C</text><text x="21" y="68">A</text><text x="71" y="68">P</text></svg>';
      document.querySelectorAll('link[rel~="icon"], link[rel="apple-touch-icon"]').forEach((l) => l.remove());
      const l = document.createElement("link"); l.rel = "icon"; l.type = "image/svg+xml"; l.href = "data:image/svg+xml," + encodeURIComponent(svg); document.head.appendChild(l);
      document.title = "Gestión CAP";
    } catch { /* el ícono es solo decorativo */ }
    if (!document.querySelector('meta[name="google"]')) { const m = document.createElement("meta"); m.name = "google"; m.content = "notranslate"; document.head.appendChild(m); }
  }, []);
  // al abrir una solicitud se trae solo ESA (antes se descargaban todas cada vez que se abría o cerraba una)
  useEffect(() => { recargarProveedores(); if (abierta) { if (typeof recargarUnaSolicitud === "function") recargarUnaSolicitud(abierta); else recargarSolicitudes(); } }, [abierta, recargarProveedores, recargarUnaSolicitud, recargarSolicitudes]); // si el archivo del hook es el anterior (sin recargarUna), recarga todo en vez de fallar
  useEffect(() => {
    // lo mismo con las solicitudes: cada usuario veía el paso en que estaba la solicitud al cargar la página, no el que le dejó otro usuario
    const alVolver = () => { if (document.visibilityState === "visible") { recargarProveedores(); recargarSolicitudes(); } };
    document.addEventListener("visibilitychange", alVolver);
    window.addEventListener("focus", alVolver);
    const t = setInterval(alVolver, 60000);
    return () => { document.removeEventListener("visibilitychange", alVolver); window.removeEventListener("focus", alVolver); clearInterval(t); };
  }, [recargarProveedores, recargarSolicitudes]);
  const [creando, setCreando] = useState(false);
  const [duplicando, setDuplicando] = useState(null); // solicitud que se está duplicando (muestra la pregunta de precios)
  const [borrador, setBorrador] = useState(null); // datos de la copia que se está armando en «Nueva solicitud»
  const [perfil, setPerfil] = useState(false);
  const [ayudaInicial, setAyudaInicial] = useState(null);
  const [menuExpandido, setMenuExpandido] = useState(() => typeof window === "undefined" || window.innerWidth >= 768); // en el celular el menú arranca recogido (solo íconos)
  const [gruposAbiertos, setGruposAbiertos] = useState({}); // vacío = todos plegados; se abre solo el grupo de la pantalla actual
  const [busquedaMenu, setBusquedaMenu] = useState("");
  const toggleGrupo = (g) => setGruposAbiertos((prev) => ({ ...prev, [g]: !prev[g] }));
  const [exportando, setExportando] = useState(null);

  useEffect(() => {
    if (!exportando) return;
    const t = setTimeout(() => window.print(), 150);
    const limpiar = () => setExportando(null);
    window.addEventListener("afterprint", limpiar);
    return () => { clearTimeout(t); window.removeEventListener("afterprint", limpiar); };
  }, [exportando]);

  // --- Sesión real con Supabase Auth ---
  const { session, perfil: perfilSesion, cargando: cargandoSesion, iniciarSesion, cerrarSesion, actualizarPerfil, cambiarContrasena, guardarTema } = useAuth();
  // Las recargas en segundo plano (cada minuto, al volver a la ventana o al renovarse la sesión) NO deben quitar la pantalla: antes, si
  // los datos volvían a marcarse «cargando», toda la app se reemplazaba por «Cargando…», la pantalla saltaba y se perdía lo escrito.
  // «Cargando…» sale solo la primera vez que entra cada usuario.
  const ultimoPerfil = useRef(null); // { uid, perfil }
  const uidSesion = session?.user?.id || null;
  if (perfilSesion) ultimoPerfil.current = { uid: uidSesion, perfil: perfilSesion };
  else if (!cargandoSesion) ultimoPerfil.current = null;
  // mientras se renueva la MISMA sesión se sigue usando el perfil que ya se tenía; si cambia la persona o cierra sesión, no
  const perfilAuth = perfilSesion || (cargandoSesion && uidSesion && ultimoPerfil.current?.uid === uidSesion ? ultimoPerfil.current.perfil : null);
  const usuarioConDatos = useRef(null); // usuario para el que ya se cargó todo al menos una vez
  if (perfilAuth && !cargandoSesion && !cargandoCatalogos && !cargandoSolicitudes) usuarioConDatos.current = perfilAuth.id;
  else if (!perfilAuth && !cargandoSesion) usuarioConDatos.current = null;
  const datosListos = !!perfilAuth && usuarioConDatos.current === perfilAuth.id;
  // ---- paleta de colores de ESTA persona: viene de su cuenta (y de una copia en este navegador); se aplica a toda la interfaz ----
  const idUsuarioSesion = session?.user?.id || null;
  const temaDeLaCuenta = sanitizarTema(session?.user?.user_metadata?.tema);
  const leerTemaLocal = (id) => { try { return sanitizarTema(JSON.parse(localStorage.getItem(`tema:${id}`) || "null")); } catch { return null; } };
  const [temaElegido, setTemaElegido] = useState(null); // lo que la persona eligió en esta sesión (se muestra al instante)
  const temaActual = temaElegido || temaDeLaCuenta || (idUsuarioSesion ? leerTemaLocal(idUsuarioSesion) : null) || TEMA_ORIGINAL;
  const claveTema = JSON.stringify(temaActual) + "|" + (idUsuarioSesion || "");
  useEffect(() => { aplicarTema(idUsuarioSesion ? temaActual : TEMA_ORIGINAL); }, [claveTema]); // eslint-disable-line react-hooks/exhaustive-deps
  const temporizadorTema = useRef(null);
  useEffect(() => { setTemaElegido(null); clearTimeout(temporizadorTema.current); }, [idUsuarioSesion]); // otra persona: se parte de SU paleta
  const elegirTema = (t) => {
    const nuevo = sanitizarTema(t);
    if (!nuevo) return;
    setTemaElegido(nuevo); // se ve al instante
    if (idUsuarioSesion) { try { localStorage.setItem(`tema:${idUsuarioSesion}`, JSON.stringify(nuevo)); } catch { /* sin almacenamiento local */ } }
    clearTimeout(temporizadorTema.current); // al escoger un color con el selector salen muchos cambios seguidos: se guarda el último
    temporizadorTema.current = setTimeout(async () => {
      const error = guardarTema ? await guardarTema(nuevo) : new Error("sin guardarTema");
      if (error) mostrarToast("Tu paleta se aplicó, pero no se pudo guardar en tu cuenta: solo se recordará en este navegador.", "alerta", { duracion: 7000 });
      else mostrarToast("Paleta guardada en tu cuenta", "ok");
    }, 700);
  };
  const { notificaciones: notisCrudas, cargando: cargandoNotis, crear: crearNotiUsuario, marcarLeida: marcarNotiLeida, marcarTodasLeidas: marcarTodasNotisLeidas, eliminar: eliminarNoti, recargar: recargarNotis } = useNotificaciones(perfilAuth?.id);
  // una notificación de una solicitud que ya no existe (se borró) no se muestra: quedaría un aviso que no lleva a ningún lado
  const notisUsuario = useMemo(() => (cargandoSolicitudes ? notisCrudas : notisCrudas.filter((n) => !n.solicitudId || solicitudes.some((s) => s.id === n.solicitudId))), [notisCrudas, solicitudes, cargandoSolicitudes]);
  const borrarTodasNotis = async () => {
    if (!perfilAuth?.id) return;
    const { error } = await supabase.from("notificaciones_usuario").delete().eq("usuario_id", perfilAuth.id);
    if (error) mostrarToast(`No se pudieron borrar las notificaciones: ${error.message}`, "alerta");
    recargarNotis();
  };

  // ---- avisos globales ----
  const [toasts, setToasts] = useState([]);
  const idToast = useRef(0);
  const cerrarToast = (id) => setToasts((prev) => prev.filter((t) => t.id !== id));
  const mostrarToast = (mensaje, tipo = "ok", opciones = {}) => {
    const id = ++idToast.current;
    const texto = String(mensaje).replace(/^✓\s*/, "");
    // un mismo mensaje no se apila dos veces (ej. varios errores seguidos)
    setToasts((prev) => (prev.some((t) => t.mensaje === texto) ? prev : [...prev.slice(-3), { id, mensaje: texto, tipo, onClick: opciones.onClick }]));
    setTimeout(() => cerrarToast(id), opciones.duracion || (tipo === "info" ? 7000 : tipo === "alerta" ? 6000 : 3500));
  };
  // ---- las notificaciones que llegan también salen como aviso ----
  const notisVistas = useRef({ uid: null, ids: new Set() });
  useEffect(() => {
    if (!perfilAuth?.id || cargandoNotis) return;
    const vistas = notisVistas.current;
    if (vistas.uid !== perfilAuth.id) { // primera carga (o cambió el usuario): no se avisa cada una, solo cuántas hay sin leer
      notisVistas.current = { uid: perfilAuth.id, ids: new Set(notisUsuario.map((n) => n.id)) };
      const sinLeer = notisUsuario.filter((n) => !n.leida).length;
      // al ingresar no sale ningún aviso emergente: el contador de la campana ya dice cuántas hay sin leer
      return;
    }
    const nuevas = notisUsuario.filter((n) => !vistas.ids.has(n.id) && !String(n.mensaje).startsWith("✓ "));
    notisUsuario.forEach((n) => vistas.ids.add(n.id));
    const sinLeerNuevas = nuevas.filter((n) => !n.leida);
    // con varias nuevas a la vez sale un solo aviso resumido (nunca una pila de avisos)
    if (sinLeerNuevas.length === 1) { const n = sinLeerNuevas[0]; mostrarToast(n.mensaje, "info", { duracion: 6000, onClick: () => { marcarNotiLeida(n.id); if (n.solicitudId) { setAbierta(n.solicitudId); setCreando(false); setPerfil(false); } } }); }
    else if (sinLeerNuevas.length > 1) mostrarToast(`Tienes ${sinLeerNuevas.length} notificaciones nuevas (campana)`, "info", { duracion: 5000 });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [notisUsuario, cargandoNotis, perfilAuth?.id]);

  // ---- la dirección del navegador sigue a la pantalla (y al revés: atrás / adelante / enlaces directos) ----
  const [rutaLista, setRutaLista] = useState(false);
  const primeraEscrituraRuta = useRef(true);
  const listoRuta = datosListos;
  const aplicarRuta = (inicial = false) => {
    let r = estadoDesdeHash(window.location.hash);
    // al iniciar sesión (primera carga) siempre se entra por «Inicio»; solo se respetan los enlaces a una solicitud concreta
    if (inicial === true && !r?.folio) r = null;
    const limpiar = () => { setAbierta(null); setCreando(false); setPerfil(false); };
    if (r?.nueva) { setBorrador(null); setAbierta(null); setPerfil(false); setCreando(true); }
    else if (r?.perfil) { setAbierta(null); setCreando(false); setPerfil(true); }
    else if (r?.folio) {
      const sol = solicitudes.find((x) => x.folio === r.folio);
      if (sol) { setCreando(false); setPerfil(false); setAbierta(sol.id); } else { limpiar(); setTab("inicio"); }
    } else if (r?.tab && pantallaPermitida(r.tab, { rol: perfilAuth?.rol })) { limpiar(); setTab(r.tab); }
    else { limpiar(); setTab("inicio"); }
  };
  useEffect(() => { if (!listoRuta) return; aplicarRuta(true); setRutaLista(true); }, [listoRuta]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!rutaLista) return;
    const alCambiarHash = () => aplicarRuta();
    window.addEventListener("hashchange", alCambiarHash);
    return () => window.removeEventListener("hashchange", alCambiarHash);
  }, [rutaLista, solicitudes]); // eslint-disable-line react-hooks/exhaustive-deps
  useEffect(() => {
    if (!rutaLista) return;
    const folio = abierta ? solicitudes.find((x) => x.id === abierta)?.folio : null;
    const nuevo = hashDesdeEstado({ tab, folio, creando, perfil });
    if (window.location.hash === nuevo) return;
    if (primeraEscrituraRuta.current) window.history.replaceState(null, "", nuevo); else window.history.pushState(null, "", nuevo);
    primeraEscrituraRuta.current = false;
  }, [rutaLista, tab, abierta, creando, perfil]); // eslint-disable-line react-hooks/exhaustive-deps

  // Contratos: ¿esta persona puede verlos? (administradores o con la casilla) y aviso de contratos por vencer / vencidos al abrir la app
  const verContratosPerfil = !!perfilAuth && (perfilAuth.rol === "Administrador" || usuarios.some((u) => (u.id === perfilAuth.id || (u.email && perfilAuth.email && String(u.email).toLowerCase() === String(perfilAuth.email).toLowerCase())) && u.verContratos === "si"));
  const [contratosEnAlerta, setContratosEnAlerta] = useState(0);
  const usuariosCargados = usuarios.length > 0;
  const revisarContratos = () => revisarAvisosContratos({ usuarios, empresas, crearNotificacion: crearNotiUsuario }).then((r) => setContratosEnAlerta(r.enAlerta || 0)).catch(() => {});
  useEffect(() => {
    if (!verContratosPerfil || !usuariosCargados) return;
    revisarContratos();
  }, [verContratosPerfil, usuariosCargados]); // eslint-disable-line react-hooks/exhaustive-deps

  if (cargandoSesion && !datosListos) {
    return <div className="min-h-screen flex items-center justify-center text-slate-400 text-sm">Cargando...</div>;
  }
  if (!perfilAuth) return <LoginReal onIniciarSesion={iniciarSesion} />;
  if (!datosListos) {
    return <div className="min-h-screen flex items-center justify-center text-slate-400 text-sm">Cargando catálogos y solicitudes...</div>;
  }

  // Adapta el perfil que viene de Supabase (snake_case) a la forma que usa el resto de la app (camelCase).
  const currentUser = {
    id: perfilAuth.id,
    nombre: perfilAuth.nombre,
    email: perfilAuth.email,
    cargo: perfilAuth.cargo,
    rol: perfilAuth.rol,
    firmaFotoUrl: perfilAuth.firma_foto_url,
    areaId: perfilAuth.area_id,
    areasAdicionales: perfilAuth.areas_adicionales || [],
    puedeBorrarSolicitudes: usuarios.find((u) => u.id === perfilAuth.id)?.borrarSolicitudes === "si", // casilla «Puede borrar solicitudes» (Catálogo → Usuarios)
    verContratos: verContratosPerfil ? "si" : "no", // casilla «Puede ver contratos» (Catálogo → Usuarios); los administradores siempre
  };

  const crearSolicitud = async (nueva) => {
    const resultadoCrear = await crearSolicitudDB(nueva);
    if (resultadoCrear?.folio) nueva = { ...nueva, folio: resultadoCrear.folio }; // el consecutivo real lo asigna la base de datos
    // el hook nuevo devuelve { error } o { id }; el anterior devolvía el error directamente (o nada si todo salió bien)
    const error = resultadoCrear?.error || (resultadoCrear && !("id" in resultadoCrear) && resultadoCrear.message ? resultadoCrear : null);
    const idReal = resultadoCrear?.id;
    // si no se pudo guardar, el formulario se queda abierto para no perder lo escrito
    if (error) { mostrarToast(`No se pudo crear la solicitud: ${error.message || "error desconocido"}. Inténtalo de nuevo.`, "alerta"); return null; }
    setCreando(false); setBorrador(null); setTab("solicitudes");
    const destinos = { aprobacion_director: "aprobación del director de área", cotizando: "Compras para cotizar" };
    const textoToast = `Solicitud ${nueva.folio} creada y enviada a ${destinos[nueva.status] || PASOS.find((p) => p.key === nueva.status)?.label || "aprobación"}`;
    const siguientes = nueva.status === "aprobacion_director"
      ? [directorDelArea(nueva.areaId, usuarios)].filter(Boolean)
      : usuarios.filter((u) => ["Compras", "Administrador"].includes(u.rol));
    anunciarCambio({ mostrar: mostrarToast, crearNotificacion: crearNotiUsuario, currentUser, solicitud: { ...nueva, id: idReal || null }, texto: textoToast, para: siguientes,
      mensajePara: nueva.status === "aprobacion_director" ? `${currentUser.nombre} envió la solicitud ${nueva.folio}: está pendiente de tu aprobación como director de área.` : `La solicitud ${nueva.folio} está lista para cotizar.` });
    return { id: idReal, folio: nueva.folio };
  };
  // devuelve el error (si lo hubo) para que quien llama sepa si el cambio quedó guardado de verdad
  registrarPrioridadAlta(solicitudes);
  const actualizarSolicitud = async (upd) => {
    const error = await actualizarSolicitudDB(upd);
    if (error) mostrarToast(`⚠ El cambio NO se guardó: ${error.message || "error desconocido"}`, "alerta", { duracion: 12000 });
    return error;
  };

  // Proveedores: lo que crea un solicitante queda SIEMPRE «por completar» hasta que Compras lo confirme. Cuando Compras lo confirma
  // (pasa de «por completar» a completo), las cotizaciones y órdenes de cualquier solicitud que solo tenían el nombre escrito se vinculan
  // al proveedor del catálogo, y así toda solicitud muestra sus datos reales y actualizados.
  const vincularSolicitudesAProveedor = async (nombre, provId) => {
    const norm = (t) => String(t || "").trim().toLowerCase();
    let n = 0;
    for (const sol of solicitudes) {
      let cambio = false;
      const items = (sol.items || []).map((it) => ({ ...it, cotizaciones: (it.cotizaciones || []).map((c) => { if (!c.proveedorId && norm(c.proveedorNombre) === norm(nombre)) { cambio = true; return { ...c, proveedorId: provId, proveedorNombre: "" }; } return c; }) }));
      const ords = sol.ocEnviada?.ordenesProveedor;
      const ordenes = ords ? ords.map((o) => { if (!o.proveedorId && norm(o.proveedorNombre) === norm(nombre)) { cambio = true; return { ...o, proveedorId: provId }; } return o; }) : null;
      if (!cambio) continue;
      const error = await actualizarSolicitud({ ...sol, items, ...(ordenes ? { ocEnviada: { ...sol.ocEnviada, ordenesProveedor: ordenes } } : {}) });
      if (!error) n++;
    }
    if (n) mostrarToast(`Proveedor confirmado: se actualizó en ${n} solicitud(es).`);
  };
  const guardarProveedor = async (p) => {
    const previo = p?.id && p.id !== "nuevo" ? proveedores.find((x) => x.id === p.id) : null;
    let dato = p;
    if (!previo && !puedeGestionarCotizaciones(currentUser) && currentUser.rol !== "Administrador") dato = { ...p, datosPendientes: "si" };
    const res = await guardarProveedorBase(dato);
    if (previo && previo.datosPendientes === "si" && dato.datosPendientes === "no") vincularSolicitudesAProveedor(previo.nombre, previo.id);
    return res;
  };

  const confirmarDuplicado = async (solicitud, mantenerPrecios) => {
    try {
      const b = await construirBorrador(solicitud, mantenerPrecios);
      // deja constancia en la solicitud original (silencioso: si no hay permiso de escribirla, la copia sigue su curso)
      try { actualizarSolicitudDB({ ...solicitud, duplicadaPor: [...(solicitud.duplicadaPor || []), { por: currentUser.nombre, fecha: ahoraISO() }] }); } catch { /* sin constancia */ }
      setBorrador(b); setDuplicando(null); setCreando(true); setAbierta(null); setPerfil(false);
    } catch (e) {
      mostrarToast(`No se pudo duplicar la solicitud: ${e.message || "error desconocido"}`, "alerta");
    }
  };
  const eliminarSolicitud = async (id, folio) => {
    if (!puedeBorrarSolicitud(solicitudes.find((x) => x.id === id), currentUser)) return;
    if (!window.confirm(`¿Eliminar por completo la solicitud ${folio}? Esta acción no se puede deshacer — se borra todo su historial, cotizaciones, firmas y evaluación.`)) return;
    const error = await eliminarSolicitudDB(id);
    if (error) { mostrarToast(`No se pudo eliminar la solicitud: ${error.message || "error desconocido"}`, "alerta"); return; }
    supabase.from("notificaciones_usuario").delete().eq("solicitud_id", id).then(() => recargarNotis(), () => {});
    setAbierta(null);
    mostrarToast(`Solicitud ${folio} eliminada`);
  };
  const eliminarSolicitudesSeleccionadas = async (ids) => {
    if (currentUser.rol !== "Administrador" && !currentUser.puedeBorrarSolicitudes) return;
    let eliminadas = 0;
    for (const id of ids) { const error = await eliminarSolicitudDB(id); if (!error) { eliminadas++; supabase.from("notificaciones_usuario").delete().eq("solicitud_id", id).then(() => {}, () => {}); } }
    recargarNotis();
    mostrarToast(eliminadas === ids.length ? `${eliminadas} solicitud(es) eliminada(s)` : `Se eliminaron ${eliminadas} de ${ids.length} solicitudes — revisa las que no se pudieron borrar`, eliminadas === ids.length ? "ok" : "alerta");
  };
  // La foto de firma del perfil, por ahora, solo se guarda en memoria durante la sesión.
  // Falta conectar esto a un "update" real sobre la tabla usuarios (próximo módulo a migrar).
  const guardarPerfil = async (u) => { await actualizarPerfil({ firma_foto_url: u.firmaFotoUrl }); setPerfil(false); };
  const solicitudAbierta = solicitudes.find((s) => s.id === abierta);
  const solicitudesVisibles = puedeVerTodasSolicitudes(currentUser) ? solicitudes : solicitudes.filter((s) => s.solicitanteId === currentUser.id);
  const solicitudesPorFirmar = solicitudes.filter((s) => s.status === "orden" && !todasOrdenesFirmadas(s, proveedores) && hayOrdenPendienteDeFirma(s));
  const solicitudesMisPendientes = solicitudes.filter((s) => requiereMiAccion(currentUser, s, proveedores));
  const alertasReportesUsuario = alertasDeReportes(reportes, currentUser);
  const verTodosReportes = puedeVerTodosReportes(currentUser);
  const accesoReportes = usuarios.find((u) => u.id === currentUser.id)?.sinAutoridades !== "si"; // todos pueden crear sus reportes a autoridades, salvo a quien se le oculte el módulo en Catálogo → Usuarios
  const reportesRojos = (verTodosReportes ? reportes : reportes.filter((r) => esReporteDe(r, currentUser))).filter((r) => semaforoReporte(r).clave === "rojo").length;
  const alertasProyectosUsuario = alertasDeActividades(actividadesProy, proyectos, currentUser);
  const verTodosProyectos = puedeVerTodosProyectos(currentUser);
  const accesoProyectos = verTodosProyectos || puedeCrearProyectos(currentUser) || proyectos.some((p) => p.creadoPor === currentUser.id || p.responsableId === currentUser.id || p.directorId === currentUser.id) || actividadesProy.some((x) => x.responsableId === currentUser.id || x.directorId === currentUser.id);
  const proyectosRojos = alertasProyectosUsuario.filter((x) => x.clave === "rojo").length;

  const soloOrdenes = currentUser.rol === ROL_SOLO_ORDENES;
  const abrirNuevaSolicitud = () => { setBorrador(null); setCreando(true); setAbierta(null); setPerfil(false); };
  const misActividadesPend = actividadesProy.filter((a) => a.responsableId === currentUser.id && a.estado !== "finalizada").length;
  const gruposMenu = [
    { key: "compras", titulo: "Gestión de compras", tono: "compras", items: [
      !soloOrdenes && { key: "nueva", icon: Plus, label: "Nueva solicitud", desc: "Crear una solicitud de compra", accion: abrirNuevaSolicitud },
      { id: "solicitudes", icon: ListChecks, label: puedeVerTodasSolicitudes(currentUser) ? "Solicitudes" : "Mis solicitudes", desc: "Consulta y seguimiento de las solicitudes", resumen: `${solicitudesVisibles.length} en total` },
      puedeVerMisPendientes(currentUser) && { id: "misPendientes", icon: Clock, label: "Pendientes", desc: "Solicitudes que esperan tu acción", badge: solicitudesMisPendientes.length, resumen: `${solicitudesMisPendientes.length} por atender` },
      puedeAprobarFinanciera(currentUser) && { id: "porFirmar", icon: PenTool, label: "Órdenes por firmar", desc: "Órdenes que debes firmar", badge: solicitudesPorFirmar.length, resumen: `${solicitudesPorFirmar.length} por firmar` },
      !soloOrdenes && { id: "dashboard", icon: LayoutDashboard, label: "Gestión de Presupuesto", desc: "Presupuesto ejecutado y disponible" },
      !soloOrdenes && { id: "estadisticas", icon: BarChart3, label: "Estadísticas", desc: "Indicadores de las compras" },
      puedeVerEvaluaciones(currentUser) && { id: "evalProveedores", icon: Award, label: "Evaluación proveedores", desc: "Calificación del desempeño de proveedores" },
      puedeVerOrdenesEnviadas(currentUser) && { id: "ordenesEnviadas", icon: FileText, label: "Gestión integral de OC/OS/OT", desc: "Órdenes de compra, servicio y trabajo" },
      puedeVerPlanInversion(currentUser) && { id: "planInversion", icon: DollarSign, label: "Cronograma de pagos", desc: "Calendario de pagos programados" },
      puedeVerCatalogos(currentUser) && { id: "catalogos", icon: Settings, label: "Catálogo", desc: "Proveedores, ítems y parámetros" },
    ] },
    { key: "autoridades", titulo: "Gestión de autoridades", tono: "autoridades", items: [
      accesoReportes && !soloOrdenes && { id: "reportabilidad", icon: ShieldCheck, label: "Reportabilidad a autoridades", desc: "Reportes a entidades y sus vencimientos", badge: reportesRojos, resumen: reportesRojos ? `${reportesRojos} en rojo` : "Al día" },
    ] },
    { key: "proyectos", titulo: "Gestión de proyectos", tono: "proyectos", items: [
      accesoProyectos && !soloOrdenes && { id: "proyectos", icon: IconoSeguimiento, label: "Seguimiento", desc: "Proyectos, tareas y efectividad de ejecución", badge: proyectosRojos, resumen: `${misActividadesPend} tarea(s) mía(s) pendiente(s)` },
      accesoProyectos && !soloOrdenes && { id: "estadisticasSeg", icon: BarChart3, label: "Estadísticas", desc: "Estadísticas de seguimiento: avance, ranking y cumplimiento de tareas" },
    ] },
    { key: "contratos", titulo: "Gestión de contratos", tono: "contratos", items: [
      puedeVerContratos(currentUser) && { id: "contratos", icon: ClipboardList, label: "Contratos", desc: "Contratos, vencimientos y documentos", badge: contratosEnAlerta, resumen: contratosEnAlerta ? `${contratosEnAlerta} por vencer o vencido(s)` : "Al día" },
    ] },
    { key: "ayuda", titulo: "Ayuda", tono: "ayuda", items: [
      { id: "ayuda", icon: BookOpen, label: "Manuales y ayuda", desc: "Consulta cómo funciona cada módulo" },
    ] },
  ].map((g) => ({ ...g, items: g.items.filter(Boolean).map((it) => ({ ...it, tono: g.tono, grupo: g.titulo })) })).filter((g) => g.items.length);

  const cerrarMenuMovil = () => { if (typeof window !== "undefined" && window.innerWidth < 768) setMenuExpandido(false); };
  // se usa como función (no como <NavBtn/>): definido aquí adentro, React volvía a crear todos los botones del menú en cada actualización
  const navBtn = ({ id, icon: Icon, label, badge, tono }) => (
    <button key={id} title={label} onClick={() => { cerrarMenuMovil(); setTab(id); setAbierta(null); setCreando(false); setPerfil(false); }} className={`flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium w-full text-left ${!menuExpandido ? "justify-center px-2" : ""} ${tab === id && !abierta && !creando && !perfil ? (TONOS_MENU[tono]?.activo || "bg-indigo-600 text-white") : "text-slate-600 hover:bg-slate-100"}`}>
      <Icon size={16} className="shrink-0" /> {menuExpandido && <span className="flex-1">{label}</span>}
      {!!badge && <span className={`text-[10px] font-bold rounded-full px-1.5 py-0.5 ${tab === id ? "bg-white text-indigo-600" : "bg-rose-500 text-white"}`}>{badge}</span>}
    </button>
  );

  return (
    <ToastContext.Provider value={{ mostrar: mostrarToast }}>
    <UnidadesContext.Provider value={valorUnidades}>
    <div className="min-h-screen bg-slate-50 flex text-slate-800" style={{ fontFamily: "Inter, system-ui, sans-serif" }}>
      {/* celular: letra y espacios más compactos (todo el diseño usa rem, así que baja de tamaño completo) */}
      <style>{"@media (max-width: 767px) { html { font-size: 12px; } }"}</style>
      {/* celular: el menú abierto se superpone al contenido (no lo aplasta) y se cierra al tocar fuera o al elegir una opción */}
      {menuExpandido && <div className="md:hidden w-16 shrink-0" />}
      {menuExpandido && <div className="md:hidden fixed inset-0 z-30 bg-black/30" onClick={() => setMenuExpandido(false)} />}
      <aside className={`${menuExpandido ? "w-60 max-md:fixed max-md:inset-y-0 max-md:left-0 max-md:z-40 max-md:shadow-2xl max-md:overflow-y-auto" : "w-16"} bg-white border-r border-slate-200 p-3 flex flex-col gap-1 shrink-0 transition-all duration-200 md:sticky md:top-0 md:h-screen md:self-start md:overflow-y-auto`}>
        <div className={`flex items-center gap-2 mb-4 ${menuExpandido ? "px-1 justify-between" : "justify-center"}`}>
          {menuExpandido && (
            <div className="flex items-center gap-2 min-w-0">
              <button title="Ir al inicio" onClick={() => { cerrarMenuMovil(); setTab("inicio"); setAbierta(null); setCreando(false); setPerfil(false); setGruposAbiertos({}); setBusquedaMenu(""); }} className="shrink-0"><LogoCAP className="h-11 w-auto" /></button>
            </div>
          )}
          <button title={menuExpandido ? "Contraer menú" : "Expandir menú"} onClick={() => setMenuExpandido(!menuExpandido)} className="text-slate-400 hover:text-indigo-600 hover:bg-slate-100 rounded-lg p-1.5 shrink-0">
            {menuExpandido ? <PanelLeftClose size={16} /> : <PanelLeftOpen size={16} />}
          </button>
        </div>

        {menuExpandido && (
          <div className="relative mb-2">
            <Search size={13} className="absolute left-2.5 top-2.5 text-slate-400" />
            <input value={busquedaMenu} onChange={(e) => setBusquedaMenu(e.target.value)} placeholder="Buscar en el menú…" className="w-full border border-slate-200 rounded-lg pl-8 pr-6 py-1.5 text-xs bg-slate-50 focus:bg-white" />
            {busquedaMenu && <button title="Limpiar" onClick={() => setBusquedaMenu("")} className="absolute right-2 top-1.5 text-slate-400 hover:text-slate-600 text-sm leading-none">×</button>}
          </div>
        )}
        <button title="Inicio" onClick={() => { cerrarMenuMovil(); setTab("inicio"); setAbierta(null); setCreando(false); setPerfil(false); setGruposAbiertos({}); setBusquedaMenu(""); }} className={`flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium w-full text-left mb-1 ${!menuExpandido ? "justify-center px-2" : ""} ${tab === "inicio" && !abierta && !creando && !perfil ? "bg-slate-200 text-slate-800" : "text-slate-600 hover:bg-slate-100"}`}>
          <Home size={16} className="shrink-0" /> {menuExpandido && <span className="flex-1">Inicio</span>}
        </button>
        {(() => {
          const q = textoSinTildes(busquedaMenu);
          const pintar = (it) => it.accion ? (
            <button key={it.key} title={it.label} onClick={() => { cerrarMenuMovil(); it.accion(); }} className={`flex items-center gap-2 px-3 py-2 rounded-lg text-sm font-medium w-full text-left mb-1 ${!menuExpandido ? "justify-center px-2" : ""} ${TONOS_MENU[it.tono]?.chip || "bg-indigo-50 text-indigo-700"} hover:brightness-95`}>
              <it.icon size={16} className="shrink-0" /> {menuExpandido && it.label}
            </button>
          ) : navBtn(it);
          if (menuExpandido && q) {
            const res = gruposMenu.flatMap((g) => g.items.filter((it) => textoSinTildes(`${it.label} ${g.titulo}`).includes(q)));
            return res.length ? res.map(pintar) : <div className="text-xs text-slate-400 px-2 py-3">Nada coincide con «{busquedaMenu}».</div>;
          }
          return gruposMenu.map((g, i) => {
            const abiertoG = g.key in gruposAbiertos ? gruposAbiertos[g.key] : (g.items.some((it) => it.id && it.id === tab) || (creando && g.key === "compras"));
            return (
            <div key={g.key}>
              {menuExpandido ? (
                <button onClick={() => setGruposAbiertos((prev) => ({ ...prev, [g.key]: !abiertoG }))} className={`flex items-center justify-between gap-1 px-3 py-2 ${i ? "mt-1" : ""} mb-0.5 w-full text-left text-[13px] font-semibold text-slate-700 rounded-lg hover:bg-slate-100`}>
                  <span className="flex items-center gap-2 min-w-0"><span className="w-2.5 h-2.5 rounded-full shrink-0" style={{ background: TONOS_MENU[g.tono].punto }} /><span className="whitespace-nowrap">{g.titulo}</span></span><ChevronRight size={14} className={`shrink-0 text-slate-400 transition-transform ${abiertoG ? "rotate-90" : ""}`} />
                </button>
              ) : <div className={i ? "mt-3 border-t border-slate-100 pt-2" : "mt-1"} />}
              {(abiertoG || !menuExpandido) && g.items.map(pintar)}
            </div>
            );
          });
        })()}

        <div className="mt-auto pt-4 border-t border-slate-100 sticky bottom-0 bg-white z-10 pb-1">
          <button title="Mi perfil" onClick={() => { setPerfil(true); setAbierta(null); setCreando(false); }} className={`flex items-center gap-2 px-2 py-1.5 rounded-lg text-xs text-slate-500 hover:bg-slate-100 w-full mb-1 ${!menuExpandido ? "justify-center" : ""}`}><UserCircle size={13} className="shrink-0" /> {menuExpandido && "Mi perfil"}</button>
          {menuExpandido && (
            <div className="px-2 mb-2">
              <div className="text-sm font-medium text-slate-700 truncate">{currentUser.nombre}</div>
              <div className="text-[11px] text-slate-400 truncate" title={[areas.find((a) => a.id === currentUser.areaId)?.nombre, ...(currentUser.areasAdicionales || []).map((id) => areas.find((a) => a.id === id)?.nombre)].filter(Boolean).join(", ")}>
                {currentUser.rol} · {[areas.find((a) => a.id === currentUser.areaId)?.nombre, ...(currentUser.areasAdicionales || []).map((id) => areas.find((a) => a.id === id)?.nombre)].filter(Boolean).join(", ")}
              </div>
            </div>
          )}
          <button title="Cerrar sesión" onClick={() => { cerrarSesion(); setAbierta(null); setCreando(false); }} className={`flex items-center gap-2 px-2 py-1.5 rounded-lg text-xs text-slate-500 hover:bg-slate-100 w-full ${!menuExpandido ? "justify-center" : ""}`}><LogOut size={13} className="shrink-0" /> {menuExpandido && "Cerrar sesión"}</button>
          {menuExpandido && <div className="text-[11px] text-slate-400 px-2 leading-relaxed mt-2">Umbral Dir. Financiera: {fmt(UMBRAL_DIRECCION)}<br />Umbral Gerencia: {fmt(UMBRAL_GERENCIA)}<br /><span className="text-slate-300">Versión: {VERSION_APP}</span></div>}
        </div>
      </aside>

      <div className="flex-1 min-w-0 flex flex-col overflow-hidden">
        <div className="flex justify-end items-center gap-2 px-4 pt-3 shrink-0">
          {tab !== "ayuda" && <button type="button" title="Ayuda: abrir el manual de esta pantalla" aria-label="Ayuda" onClick={() => { setAyudaInicial({ manualId: tab === "reportabilidad" ? "reportes" : tab === "proyectos" ? "seguimiento" : manualDeRol(currentUser.rol), n: Date.now() }); setTab("ayuda"); setAbierta(null); setCreando(false); setPerfil(false); }} className="bg-white border border-slate-200 rounded-full p-2.5 shadow-sm hover:bg-slate-50 print:hidden"><HelpCircle size={18} className="text-slate-600" /></button>}
          <BotonPaleta tema={temaActual} onElegir={elegirTema} />
          <NotificacionesBell notificaciones={[...alertasProyectosUsuario, ...alertasReportesUsuario, ...notisUsuario]} onAbrirProyecto={(id) => { setProyectoInicial(id); setTab("proyectos"); setAbierta(null); setCreando(false); setPerfil(false); }} onAbrirReporte={() => { setTab("reportabilidad"); setAbierta(null); setCreando(false); setPerfil(false); }} onMarcarLeida={marcarNotiLeida} onMarcarTodasLeidas={marcarTodasNotisLeidas} onBorrar={eliminarNoti} onBorrarTodas={borrarTodasNotis} onAbrir={(id) => { setAbierta(id); setCreando(false); setPerfil(false); }} />
        </div>

      <main className="flex-1 min-w-0 p-3 pt-2 md:p-6 md:pt-2 overflow-auto">
        {MODO_DEMO && (
          <div className="no-print flex items-center gap-3 flex-wrap bg-amber-50 border border-amber-200 text-amber-800 text-xs rounded-lg px-3 py-2 mb-3">
            <b>Versión de prueba</b>
            <span>Datos de ejemplo — no ingreses información real.</span>
            <label className="flex items-center gap-1.5 ml-auto">Ver como:
              <select value={currentUser.rol} onChange={async (e) => { await actualizarPerfil({ rol: e.target.value }); setTab("inicio"); setAbierta(null); setCreando(false); setPerfil(false); }} className="border border-amber-300 rounded-md px-1.5 py-1 bg-white text-slate-700">
                {ROLES.map((r) => <option key={r} value={r}>{r}</option>)}
              </select>
            </label>
            <button onClick={async () => { if (!window.confirm("¿Borrar todas las solicitudes de prueba y empezar de cero?")) return; const { error } = await supabase.rpc("demo_restablecer"); if (error) alert("No se pudo restablecer: " + error.message); else window.location.reload(); }} className="bg-white border border-amber-300 text-amber-800 px-2 py-1 rounded-md font-medium">Restablecer demo</button>
          </div>
        )}
        {empresas.some((e) => e.logoUrl) && (
          <div className="no-print flex items-center justify-end gap-6 pb-2 mb-3 border-b border-slate-200">
            {empresas.filter((e) => e.logoUrl).map((e) => <img key={e.id} src={e.logoUrl} alt={e.nombre} title={e.nombre} className="h-10 max-w-[140px] object-contain" />)}
          </div>
        )}
        {creando ? (
          <NuevaSolicitud areas={areas} departamentos={departamentos} empresas={empresas} itemsCatalogo={itemsCatalogo} guardarItemCatalogo={guardarItemCatalogo} proveedores={proveedores} guardarProveedor={guardarProveedor} conceptosGasto={conceptosGasto} guardarConceptoGasto={guardarConceptoGasto} usuarios={usuarios} currentUser={currentUser} solicitudes={solicitudes} onCrear={crearSolicitud} onCancel={() => { setCreando(false); setBorrador(null); }} borrador={borrador} key={borrador?.clave || "nueva"} />
        ) : perfil ? (
          <PerfilUsuario currentUser={currentUser} onGuardar={guardarPerfil} onCambiarContrasena={cambiarContrasena} tema={temaActual} onElegirTema={elegirTema} />
        ) : solicitudAbierta ? (
          <SolicitudDetalle solicitudes={solicitudes} guardarItemCatalogo={guardarItemCatalogo} solicitud={solicitudAbierta} areas={areas} departamentos={departamentos} empresas={empresas} usuarios={usuarios} proveedores={proveedores} guardarProveedor={guardarProveedor} itemsCatalogo={itemsCatalogo} conceptosGasto={conceptosGasto} historico={historico} setHistorico={setHistorico} currentUser={currentUser} onUpdate={actualizarSolicitud} onEliminar={eliminarSolicitud} onDuplicar={setDuplicando} onVolver={() => setAbierta(null)} crearNotificacion={crearNotiUsuario} />
        ) : tab === "inicio" ? (
          <div className="space-y-6">
            <div>
              <h2 className="text-xl font-semibold text-slate-800">Hola, {String(currentUser.nombre || "").split(" ")[0]}</h2>
              <div className="text-sm text-slate-500">Estos son los módulos a los que tienes acceso. Entra a cualquiera desde aquí.</div>
            </div>
            {gruposMenu.map((g) => (
              <div key={g.key} className="space-y-2">
                <div className="flex items-center gap-2 text-sm font-semibold text-slate-700"><span className="w-3 h-3 rounded-full" style={{ background: TONOS_MENU[g.tono].punto }} />{g.titulo}</div>
                <div className="grid grid-cols-1 sm:grid-cols-2 xl:grid-cols-3 gap-3">
                  {g.items.map((it) => (
                    <button key={it.id || it.key} onClick={() => it.accion ? it.accion() : (setTab(it.id), setAbierta(null), setCreando(false), setPerfil(false))} className="relative text-left bg-white rounded-xl border border-slate-200 p-4 hover:shadow-sm hover:border-slate-300 overflow-hidden">
                      <span className={`absolute left-0 top-0 bottom-0 w-1 ${TONOS_MENU[g.tono].barra}`} />
                      <div className="flex items-start gap-3">
                        <span className={`rounded-lg p-2 ${TONOS_MENU[g.tono].chip}`}><it.icon size={18} /></span>
                        <div className="min-w-0 flex-1">
                          <div className="font-medium text-slate-800 text-sm">{it.label}</div>
                          <div className="text-xs text-slate-500 mt-0.5">{it.desc}</div>
                          {it.resumen && <div className={`text-xs mt-2 font-medium ${it.badge ? "text-rose-600" : "text-slate-600"}`}>{it.resumen}</div>}
                        </div>
                        {!!it.badge && <span className="text-[10px] font-bold rounded-full px-1.5 py-0.5 bg-rose-500 text-white">{it.badge}</span>}
                      </div>
                    </button>
                  ))}
                </div>
              </div>
            ))}
          </div>
        ) : tab === "dashboard" ? (
          <Dashboard areas={areas} solicitudes={solicitudesVisibles} proveedores={proveedores} currentUser={currentUser} onAbrir={setAbierta} onVerCalendario={puedeVerPlanInversion(currentUser) ? () => setTab("planInversion") : undefined} />
        ) : tab === "misPendientes" && puedeVerMisPendientes(currentUser) ? (
          <div className="space-y-4">
            <div>
              <h2 className="text-lg font-semibold text-slate-800">Mis pendientes</h2>
              <p className="text-xs text-slate-400 mt-1">Solicitudes que están esperando una acción tuya en este momento, según tu rol.</p>
            </div>
            {puedeGestionarCotizaciones(currentUser) && proveedores.some((pv) => pv.datosPendientes === "si") && (
              <div className="bg-amber-50 border border-amber-200 rounded-xl p-4 space-y-2">
                <div className="text-sm font-semibold text-amber-800">Proveedores nuevos por completar ({proveedores.filter((pv) => pv.datosPendientes === "si").length})</div>
                <div className="text-xs text-amber-700">Un solicitante creó estos proveedores. Se pueden usar, pero <b>confírmalos antes de enviar la orden</b>: completa y revisa su información en el catálogo y pulsa «Confirmar datos»; desde ese momento se actualizan en todas las solicitudes.</div>
                <ul className="text-xs text-slate-700 space-y-1">
                  {proveedores.filter((pv) => pv.datosPendientes === "si").map((pv) => (
                    <li key={pv.id} className="flex items-center gap-2 flex-wrap">
                      <span>{pv.nombre}{!pv.nit ? " — falta NIT" : ""}{!pv.email ? " — falta correo" : ""}</span>
                      <button disabled={!pv.nit || !pv.email} title={!pv.nit || !pv.email ? "Completa primero el NIT y el correo en el catálogo" : "Los datos están correctos"} onClick={() => guardarProveedor({ ...pv, datosPendientes: "no" })} className="text-[11px] bg-emerald-600 text-white px-2 py-0.5 rounded-md font-medium disabled:opacity-40">Confirmar datos</button>
                    </li>
                  ))}
                </ul>
                {puedeVerCatalogos(currentUser) && <button onClick={() => { setCatSubInicial("proveedores"); setTab("catalogos"); setAbierta(null); setCreando(false); setPerfil(false); }} className="text-xs bg-amber-600 text-white px-3 py-1.5 rounded-md font-medium">Completar en el catálogo →</button>}
              </div>
            )}
            {solicitudesMisPendientes.length ? (
              <ListaSolicitudes solicitudes={solicitudesMisPendientes} areas={areas} empresas={empresas} proveedores={proveedores} currentUser={currentUser} onAbrir={setAbierta} onExportar={setExportando} onEliminarSeleccionadas={eliminarSolicitudesSeleccionadas} onDuplicar={setDuplicando} />
            ) : (
              <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">No tienes solicitudes pendientes de tu acción en este momento.</div>
            )}
          </div>
        ) : tab === "porFirmar" && puedeAprobarFinanciera(currentUser) ? (
          <div className="space-y-4">
            <div>
              <h2 className="text-lg font-semibold text-slate-800">Órdenes por firmar</h2>
              <p className="text-xs text-slate-400 mt-1">Solicitudes en el paso "Orden generada" que tienen al menos una orden de proveedor pendiente de tu firma.</p>
            </div>
            {solicitudesPorFirmar.length ? (
              <ListaSolicitudes solicitudes={solicitudesPorFirmar} areas={areas} empresas={empresas} proveedores={proveedores} currentUser={currentUser} onAbrir={setAbierta} onExportar={setExportando} onEliminarSeleccionadas={eliminarSolicitudesSeleccionadas} onDuplicar={setDuplicando} />
            ) : (
              <div className="bg-white rounded-xl border border-slate-200 p-8 text-center text-sm text-slate-400">No hay órdenes pendientes de firma en este momento.</div>
            )}
          </div>
        ) : tab === "estadisticas" ? (
          <Estadisticas solicitudes={solicitudesVisibles} areas={areas} empresas={empresas} proveedores={proveedores} />
        ) : tab === "evalProveedores" && puedeVerEvaluaciones(currentUser) ? (
          <ReporteEvaluacionesProveedores solicitudes={solicitudes} proveedores={proveedores} onAbrir={setAbierta} />
        ) : tab === "ordenesEnviadas" && puedeVerOrdenesEnviadas(currentUser) ? (
          <ReporteOrdenesEnviadas solicitudes={solicitudes} proveedores={proveedores} empresas={empresas} onAbrir={setAbierta} currentUser={currentUser} onActualizar={actualizarSolicitud} />
        ) : tab === "contratos" && puedeVerContratos(currentUser) ? (
          <ModuloContratos currentUser={currentUser} proveedores={proveedores} empresas={empresas} solicitudes={solicitudes} onAbrir={setAbierta} onCambio={revisarContratos} />
        ) : tab === "ayuda" ? (
          <AyudaManuales rol={currentUser.rol} inicial={ayudaInicial} />
        ) : tab === "reportabilidad" && accesoReportes ? (
          <ReportabilidadAutoridades reportes={reportes} empresas={empresas} usuarios={usuarios} currentUser={currentUser} puedeGestionar={puedeGestionarReportes(currentUser)} puedeAsignar={puedeAsignarReportes(currentUser)} puedeVerTodos={verTodosReportes} onGuardar={guardarReporte} onEliminar={eliminarReporte} onGuardarVarios={importarReportes} />
        ) : tab === "estadisticasSeg" && accesoProyectos ? (
          <PantallaEstadisticasSeguimiento proyectos={proyectos} actividades={actividadesProy} empresas={empresas} usuarios={usuarios} areas={areas} currentUser={currentUser} puedeGestionar={puedeGestionarProyectos(currentUser)} puedeVerTodos={verTodosProyectos} />
        ) : tab === "proyectos" && accesoProyectos ? (
          <ProyectosActividades proyectos={proyectos} actividades={actividadesProy} empresas={empresas} usuarios={usuarios} areas={areas} currentUser={currentUser} puedeGestionar={puedeGestionarProyectos(currentUser)} puedeCrear={puedeCrearProyectos(currentUser)} puedeVerTodos={verTodosProyectos} puedeConfigurarResumen={puedeConfigurarResumenProyectos(currentUser)} parametros={parametros} guardarParametro={guardarParametro} onGuardarProyecto={guardarProyecto} onEliminarProyecto={eliminarProyecto} onGuardarActividad={guardarActividadProy} onGuardarActividades={guardarActividadesProy} onEliminarActividad={eliminarActividadProy} proyectoInicial={proyectoInicial} />
        ) : tab === "planInversion" && puedeVerPlanInversion(currentUser) ? (
          <PlanInversion empresas={empresas} currentUser={currentUser} solicitudes={solicitudes} proveedores={proveedores} onAbrir={setAbierta} onActualizarSolicitud={actualizarSolicitudDB} />
        ) : tab === "catalogos" && puedeVerCatalogos(currentUser) ? (
          <Catalogos
            subInicial={catSubInicial}
            currentUser={currentUser}
            solicitudes={solicitudes}
            empresas={empresas} guardarEmpresa={guardarEmpresa} eliminarEmpresa={eliminarEmpresa}
            areas={areas} guardarArea={guardarArea} eliminarArea={eliminarArea} guardarAreasLote={guardarAreasLote}
            departamentos={departamentos} guardarDepartamento={guardarDepartamento} eliminarDepartamento={eliminarDepartamento}
            proveedores={proveedores} guardarProveedor={guardarProveedor} eliminarProveedor={eliminarProveedor}
            usuarios={usuarios} guardarUsuario={guardarUsuario} eliminarUsuario={eliminarUsuario} recargarUsuarios={recargarUsuarios} importarProveedores={importarProveedores} unidadesCat={unidadesCat} guardarUnidad={guardarUnidad} eliminarUnidad={eliminarUnidad}
            itemsCatalogo={itemsCatalogo} guardarItemCatalogo={guardarItemCatalogo} eliminarItemCatalogo={eliminarItemCatalogo}
            conceptosGasto={conceptosGasto} guardarConceptoGasto={guardarConceptoGasto} eliminarConceptoGasto={eliminarConceptoGasto}
            permisos={permisos} togglePermiso={togglePermiso} parametros={parametros} guardarParametro={guardarParametro}
          />
        ) : (
          <CargaDiferida texto="Cargando solicitudes…">
            <VistaSolicitudes solicitudes={solicitudesVisibles} areas={areas} empresas={empresas} usuarios={usuarios} proveedores={proveedores} currentUser={currentUser} onAbrir={setAbierta} onExportar={setExportando} onEliminarSeleccionadas={eliminarSolicitudesSeleccionadas} onDuplicar={setDuplicando} onNuevaSolicitud={abrirNuevaSolicitud} titulo={puedeVerTodasSolicitudes(currentUser) ? "Solicitudes" : "Mis solicitudes"} />
          </CargaDiferida>
        )}
      </main>
      </div>

      {exportando && !solicitudAbierta && (
        <div className="print-wrapper-oculto" style={{ display: "none" }}>
          <OrdenDocumento
            solicitud={exportando}
            empresa={empresas.find((e) => e.id === exportando.empresaId)}
            area={areas.find((a) => a.id === exportando.areaId)}
            departamento={departamentos.find((d) => d.id === exportando.departamentoId)}
            solicitante={usuarios.find((u) => u.id === exportando.solicitanteId)}
            proveedores={proveedores}
            conceptosGasto={conceptosGasto}
          />
        </div>
      )}
    </div>
    {duplicando && <DuplicarModal solicitud={duplicando} onCancelar={() => setDuplicando(null)} onConfirmar={confirmarDuplicado} />}
    <ToastHost toasts={toasts} onCerrar={cerrarToast} />
    </UnidadesContext.Provider>
    </ToastContext.Provider>
  );
}