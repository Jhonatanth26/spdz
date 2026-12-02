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
import { enviarCorreo } from "./lib/correo";
import LoginReal from "./LoginReal";
import { LOGO_FULL } from "./lib/logo"; // (ya no se usa en el menú; se deja por si otras pantallas lo necesitan)

// colores claros del menú: los mismos de las bolitas del logo
const TONOS_MENU = {
  compras: { activo: "bg-[#F1EEC4] text-[#5A5300] shadow-[inset_3px_0_0_#6F6700]", chip: "bg-[#F1EEC4] text-[#5A5300]", barra: "bg-[#6F6700]", punto: "#6F6700" },
  autoridades: { activo: "bg-[#D9F0E3] text-[#1F6B43] shadow-[inset_3px_0_0_#2E8B57]", chip: "bg-[#D9F0E3] text-[#1F6B43]", barra: "bg-[#2E8B57]", punto: "#2E8B57" },
  proyectos: { activo: "bg-[#FBEEC3] text-[#7A5600] shadow-[inset_3px_0_0_#E0A100]", chip: "bg-[#FBEEC3] text-[#7A5600]", barra: "bg-[#E0A100]", punto: "#E0A100" },
};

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
  FileText, TrendingUp, ChevronRight, Search, Home, Plus, Trash2, Pencil,
  Calendar, Award, ArrowLeft, LayoutDashboard, ListChecks, BarChart3,
  DollarSign, PackageCheck, CalendarClock, Boxes, Users, Truck,
  Settings, Target, ClipboardList, Lock, LogOut, History, PenTool, ShieldCheck,
  Paperclip, Mail, Camera, Timer, AlertTriangle, Info, Palette, Layers, MessageSquare, UserCircle, Send, CheckSquare, PanelLeftClose, PanelLeftOpen, Upload as UploadIcon, Bell, Archive, Copy, RefreshCw, MessageCircle,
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
const ROLES = ["Solicitante", "Jefe de Área", "Director de Área", "Jefe de Área y Director", "Dirección Financiera", "Contabilidad", "Gerencia", "Compras", "Administrador"];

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
const fmt = (n) => { const v = r2(n); const dec = Math.abs(v - Math.round(v)) > 0.001 ? 2 : 0; return v.toLocaleString("es-CO", { style: "currency", currency: "COP", minimumFractionDigits: dec, maximumFractionDigits: dec }); };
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
function ItemColapsable({ abierto, onToggle, numero, titulo, resumen, insignia, tinte, children }) {
  const t = tinte || TINTES_ITEM[0];
  return (
    <div className={`border ${t.borde} ${t.fondo} rounded-lg`}>
      <button type="button" onClick={onToggle} aria-expanded={abierto} className="w-full flex items-center gap-2 px-3 py-2 text-left">
        <ChevronRight size={16} className={`shrink-0 text-slate-400 transition-transform ${abierto ? "rotate-90" : ""}`} />
        <span className={`inline-block w-2 h-2 rounded-full shrink-0 ${t.punto}`} />
        <span className="text-sm font-medium text-slate-700 truncate">{numero}. {titulo || "Ítem sin nombre"}</span>
        <span className="ml-auto flex items-center gap-2 text-xs text-slate-500 shrink-0">{resumen}{insignia}</span>
      </button>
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
function desgloseCotizacion(cot, cantidadSolicitada) {
  const subtotal = precioEquivalente(cot) * (parseFloat(cantidadSolicitada) || 0);
  const ivaPct = parseFloat(cot.ivaPct ?? 19) || 0;
  const iva = subtotal * (ivaPct / 100);
  return { subtotal, iva, total: subtotal + iva };
}
// un ítem con UNA sola cotización necesita el comentario de por qué solo se cotizó con un proveedor
// una cotización GENERAL que sea la única de un ítem también necesita el comentario
function esCotizacionGeneral(c) { return !!c?.general || /cotizaciones-generales/.test(c?.archivoNombre || ""); }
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
  const sinAiu = !tieneAiuValores(aiuCot) && aiuCompleto(aiuCot);
  const aiu = tieneAiuValores(aiuCot) ? aiuCot : sinAiu ? {} : (itemAiu || {});
  const adm = subtotal * (parseFloat(aiu.administracionPct) || 0) / 100;
  const util = subtotal * (parseFloat(aiu.utilidadPct) || 0) / 100;
  const imprev = subtotal * (parseFloat(aiu.imprevistosPct) || 0) / 100;
  const iva = sinAiu ? subtotal * 0.19 : util * 0.19;
  return { aiu, sinAiu, adm, util, imprev, iva, total: subtotal + adm + util + imprev + iva };
}
function totalConAiuCotizacion(desglose, cotizacion, itemAiu) {
  return aiuYIvaServicio(desglose.subtotal, cotizacion, itemAiu).total;
}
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
function reconciliarSeleccion(itemPrevio, nuevasCots, sinIva) {
  const sel = itemPrevio.cotizacionSeleccionada;
  if (sel === null || sel === undefined) return { cotizacionSeleccionada: null };
  const cotSel = itemPrevio.cotizaciones?.[sel];
  const deliberada = String(itemPrevio.observacionSeleccion || "").trim() !== "";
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
    case "aprobacion_director": return { accion: accionLabel(solicitud, total), rol: null, responsable: "el director del área", yo: puedeAprobarDirector(currentUser, solicitud) };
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
  { key: "ver_proyectos", label: "Ver todos los proyectos y actividades (Gestión de tareas). Quien sea responsable o director de un proyecto, o tenga actividades asignadas, siempre ve lo suyo" },
  { key: "configurar_resumen_proyectos", label: "Cambiar el día y la hora del resumen semanal por correo de Gestión de tareas (el Administrador siempre puede)" },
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
const VERSION_APP = "novedades v61";
// ¿esta persona es el director de esa área? Con director asignado en el área: solo esa persona. Sin asignar (áreas que
// todavía no lo tienen): el criterio de antes — alguien con rol de director que tenga esa área a cargo.
const esDirectorDeArea = (u, areaId) => (__directorPorArea[areaId] ? __directorPorArea[areaId] === u.id : ROLES_DIRECTOR.includes(u.rol) && tieneAreaACargo(u, areaId));
const directorDelArea = (areaId, usuarios) => (__directorPorArea[areaId] ? usuarios.find((u) => u.id === __directorPorArea[areaId]) || null : usuarios.find((u) => esDirectorDeArea(u, areaId)) || null);
const puedeAprobarDirector = (u, s) => u.rol === "Administrador" || (tienePermiso(u.rol, "aprobar_director") && esDirectorDeArea(u, s.areaId));
// mapeo de la tabla "areas": director_id solo viaja si hay director o si la columna ya existe (así no falla antes de correr el SQL)
const areaDesdeDb = (r) => ({ id: r.id, nombre: r.nombre, presupuesto: r.presupuesto_mensual, directorId: r.director_id || "", _hayColDirector: r.director_id !== undefined });
const areaHaciaDb = (r) => ({ id: r.id, nombre: r.nombre, presupuesto_mensual: Number(r.presupuesto) || 0, ...((r.directorId || r._hayColDirector) ? { director_id: r.directorId || null } : {}) });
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
const puedeVerTodasSolicitudes = (u) => tienePermiso(u.rol, "ver_todas_solicitudes");
const puedeEditarPagos = (u) => tienePermiso(u.rol, "editar_pagos");
const puedeVerMisPendientes = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_mis_pendientes");
const puedeVerCalendarioPagos = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_calendario_pagos");
const puedeVerOrdenesEnviadas = (u) => u.rol === "Administrador" || tienePermiso(u.rol, "ver_ordenes_enviadas");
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

function AdjuntarArchivo({ nombre, onSeleccionar, label, small, carpeta, soloPdf }) {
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
        <input type="file" accept={soloPdf ? ".pdf" : ".pdf,image/*"} className="hidden" disabled={subiendo} onChange={(e) => e.target.files[0] && manejar(e.target.files[0])} />
      </label>
      {nombre && !subiendo && <EnlacePrivado path={nombre} className={`text-indigo-600 underline ${small ? "text-[11px]" : "text-xs"}`}>ver</EnlacePrivado>}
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
  useEffect(() => { let vivo = true; setUrl(null); reset(); obtenerUrlFirmada(paths[i]).then((u) => { if (vivo) setUrl(u); }); return () => { vivo = false; }; }, [i, paths]);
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
  const iniciarEdicion = (fila) => { setEditId(fila.id); setForm(fila); setCreando(false); };
  const iniciarCreacion = () => { setEditId(null); setForm(plantilla); setCreando(true); };
  const primerCampoVacio = !String(form[columnas[0]?.key] || "").trim() || columnas.some((c) => c.requerido && !String(form[c.key] || "").trim());
  const guardar = () => { if (primerCampoVacio) return; onGuardar(editId ? { ...form, id: editId } : { ...form, id: nextId() }); setEditId(null); setCreando(false); setForm(plantilla); };
  const cancelar = () => { setEditId(null); setCreando(false); setForm(plantilla); };
  const Campo = (c) => {
    const bloqueado = c.soloAdmin && currentUser?.rol !== "Administrador";
    if (bloqueado) {
      const valorMostrado = c.type === "select" ? (c.options.find((o) => o.value === form[c.key])?.label || "—") : (form[c.key] || "—");
      return <div title="Solo un Administrador puede cambiar este campo" className="border border-slate-100 bg-slate-50 rounded-md px-2 py-1 text-xs w-full text-slate-400">{valorMostrado}</div>;
    }
    if (c.type === "multiselect") {
      const valores = form[c.key] || [];
      const toggle = (v) => setForm({ ...form, [c.key]: valores.includes(v) ? valores.filter((x) => x !== v) : [...valores, v] });
      return (
        <div className="border border-slate-200 rounded-md px-2 py-1 max-h-24 overflow-y-auto space-y-0.5">
          {c.options.map((o) => (
            <label key={o.value} className="flex items-center gap-1.5 text-xs">
              <input type="checkbox" checked={valores.includes(o.value)} onChange={() => toggle(o.value)} /> {o.label}
            </label>
          ))}
        </div>
      );
    }
    return c.type === "select" ? (
      <select value={form[c.key] || ""} onChange={(e) => setForm({ ...form, [c.key]: e.target.value })} className="border border-slate-200 rounded-md px-2 py-1 text-xs w-full">
        <option value="">—</option>{c.options.map((o) => <option key={o.value} value={o.value}>{o.label}</option>)}
      </select>
    ) : (
      <input type={c.type || "text"} value={form[c.key] || ""} onChange={(e) => setForm({ ...form, [c.key]: e.target.value })} className="border border-slate-200 rounded-md px-2 py-1 text-xs w-full" />
    );
  };

  const todosSeleccionados = datos.length > 0 && seleccionados.length === datos.length;
  const alternarTodos = () => setSeleccionados(todosSeleccionados ? [] : datos.map((f) => f.id));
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
      <table className="w-full text-sm">
        <thead className="bg-slate-50 text-slate-500 text-xs"><tr>
          <th className="px-4 py-2 w-8"><input type="checkbox" checked={todosSeleccionados} onChange={alternarTodos} /></th>
          {columnas.map((c) => <th key={c.key} className="text-left px-4 py-2 font-medium">{c.label}</th>)}<th></th></tr></thead>
        <tbody>
          {creando && (
            <tr className="border-t border-slate-100 bg-indigo-50/40">
              <td className="px-4 py-1.5"></td>
              {columnas.map((c) => <td key={c.key} className="px-4 py-1.5">{Campo(c)}</td>)}
              <td className="px-4 py-1.5 text-right whitespace-nowrap"><button onClick={guardar} disabled={primerCampoVacio} className="text-emerald-600 text-xs font-medium mr-2 disabled:opacity-40 disabled:cursor-not-allowed">Guardar</button><button onClick={cancelar} className="text-slate-400 text-xs">Cancelar</button></td>
            </tr>
          )}
          {datos.map((fila) => editId === fila.id ? (
            <tr key={fila.id} className="border-t border-slate-100 bg-indigo-50/40">
              <td className="px-4 py-1.5"></td>
              {columnas.map((c) => <td key={c.key} className="px-4 py-1.5">{Campo(c)}</td>)}
              <td className="px-4 py-1.5 text-right whitespace-nowrap"><button onClick={guardar} disabled={primerCampoVacio} className="text-emerald-600 text-xs font-medium mr-2 disabled:opacity-40 disabled:cursor-not-allowed">Guardar</button><button onClick={cancelar} className="text-slate-400 text-xs">Cancelar</button></td>
            </tr>
          ) : (
            <tr key={fila.id} className={`border-t border-slate-100 ${seleccionados.includes(fila.id) ? "bg-indigo-50/30" : ""}`}>
              <td className="px-4 py-2"><input type="checkbox" checked={seleccionados.includes(fila.id)} onChange={() => alternarUno(fila.id)} /></td>
              {columnas.map((c) => <td key={c.key} className="px-4 py-2 text-slate-600">{c.type === "select" ? (c.options.find((o) => o.value === fila[c.key])?.label || "—") : c.type === "multiselect" ? ((fila[c.key] || []).map((v) => c.options.find((o) => o.value === v)?.label).filter(Boolean).join(", ") || "—") : (fila[c.key] || "—")}</td>)}
              <td className="px-4 py-2 text-right whitespace-nowrap"><button onClick={() => iniciarEdicion(fila)} className="text-slate-400 hover:text-indigo-600 p-1"><Pencil size={13} /></button><button onClick={() => onEliminar(fila.id)} className="text-slate-400 hover:text-rose-500 p-1"><Trash2 size={13} /></button></td>
            </tr>
          ))}
        </tbody>
      </table>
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
const RUTAS_PANTALLA = { inicio: "inicio", solicitudes: "solicitudes", misPendientes: "pendientes", porFirmar: "ordenes-por-firmar", dashboard: "presupuesto", estadisticas: "estadisticas", evalProveedores: "evaluacion-proveedores", ordenesEnviadas: "gestion-integral", planInversion: "cronograma-de-pagos", reportabilidad: "reportabilidad-autoridades", proyectos: "proyectos", catalogos: "catalogo" };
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
    clave: nextId(), origen, mantenerPrecios,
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
// quién puede borrar una solicitud: el Administrador siempre; el solicitante solo la suya y mientras el Director de Área no la haya aprobado
function puedeBorrarSolicitud(s, user) {
  if (!s || !user) return false;
  if (user.rol === "Administrador") return true;
  return s.solicitanteId === user.id && s.firmas?.director?.aprobado !== true;
}
function ReporteOrdenesEnviadas({ solicitudes, proveedores, empresas, onAbrir, currentUser, onActualizar }) {
  const { mostrar: mostrarToast } = useToast();
  // la OC/OS/OT firmada por el proveedor (aceptada) la suben Compras y el solicitante de esa solicitud
  const puedeSubirAceptada = (f) => !!currentUser && (puedeGestionarCotizaciones(currentUser) || currentUser.rol === "Administrador" || currentUser.id === f.solicitanteId);
  const guardarAceptada = async (f, url) => {
    const sol = solicitudes.find((x) => x.id === f.solicitudId);
    if (!sol || !onActualizar) return;
    const nuevas = (sol.ocEnviada?.ordenesProveedor || []).map((o) => ((o.proveedorId || o.proveedorNombre) === f.provKey ? { ...o, archivoAceptadoUrl: url, aceptadaPor: currentUser.nombre, aceptadaFecha: hoy() } : o));
    const error = await onActualizar({ ...sol, ocEnviada: { ...sol.ocEnviada, ordenesProveedor: nuevas } });
    if (!error) mostrarToast(`Documento firmado por el proveedor guardado en ${f.folio}`);
  };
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
        fecha: o.fecha,
        total: totalSolicitud(s),
        archivo: o.archivoFirmadoUrl,
        estadoOrden: o.estadoOrden && o.estadoOrden !== "enviada" ? o.estadoOrden : "enviada",
        notaEstadoOrden: o.notaEstadoOrden || "",
        tieneFactura: facturas.length > 0,
        urlsFactura: facturas.map((f) => f.url).filter(Boolean),
        facturasInfo: facturas.filter((f) => f.url).map((f) => ({ url: f.url, vencimiento: f.vencimiento || "" })),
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
    && (!fTexto.trim() || sinTild(`${f.folio} ${f.proveedor}`).includes(sinTild(fTexto.trim()))));
  const hayFiltro = fEmpresa || fTipo || fDesde || fHasta || fTexto.trim();

  const descargar = () => {
    const encabezado = ["Fecha envío", "Consecutivo", "Tipo", "Empresa", "Proveedor", "Total solicitud", "Estado de la orden", "Factura / cuenta de cobro", "Vencimiento factura", "Acta de Recibo", "Pago anticipado obligatorio", "Comentarios", "OC/OS/OT Aceptada Proveedor"];
    const siNo = (b) => (b ? "Sí" : "Falta");
    const cuerpo = filas.map((f) => [f.fecha, f.folio, f.tipo, f.empresa, f.proveedor, f.total, ESTADO_ETIQUETA[f.estadoOrden] || "Enviada", siNo(f.tieneFactura), f.facturasInfo.map((x, k) => (x.vencimiento ? `${f.facturasInfo.length > 1 ? `${k + 1}: ` : ""}${x.vencimiento}` : "")).filter(Boolean).join(" · "), siNo(f.tieneComprobanteRecepcion), f.anticipoObligatorio ? "Sí" : "", f.comentarios, f.archivoAceptado ? "Sí" : "Pendiente"]);
    const hoja = XLSX.utils.aoa_to_sheet([encabezado, ...cuerpo]);
    hoja["!cols"] = [{ wch: 14 }, { wch: 14 }, { wch: 22 }, { wch: 18 }, { wch: 30 }, { wch: 16 }, { wch: 16 }, { wch: 20 }, { wch: 20 }, { wch: 20 }, { wch: 18 }, { wch: 60 }, { wch: 24 }];
    const libro = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(libro, hoja, "Órdenes enviadas");
    XLSX.writeFile(libro, `Ordenes_enviadas_${hoy()}.xlsx`);
  };

  return (
    <div className="space-y-4">
      <div className="flex items-center justify-end flex-wrap gap-2">
        <button onClick={descargar} disabled={!filas.length} className="text-xs bg-emerald-600 text-white px-3 py-1.5 rounded-md font-medium disabled:opacity-40 flex items-center gap-1"><FileText size={13} /> Descargar Excel</button>
      </div>

      <div className="bg-white rounded-xl border border-slate-200 p-3 flex flex-wrap gap-3 items-end no-print">
        <div><label className="text-[11px] font-medium text-slate-500">Empresa</label>
          <select value={fEmpresa} onChange={(e) => setFEmpresa(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white"><option value="">Todas</option>{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
        <div><label className="text-[11px] font-medium text-slate-500">Tipo</label>
          <select value={fTipo} onChange={(e) => setFTipo(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white"><option value="">Todos</option><option value="compra">OC (orden de compra)</option><option value="servicio">OS/OT (servicio / trabajo)</option></select></div>
        <div><label className="text-[11px] font-medium text-slate-500">Desde</label><input type="date" value={fDesde} onChange={(e) => setFDesde(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
        <div><label className="text-[11px] font-medium text-slate-500">Hasta</label><input type="date" value={fHasta} onChange={(e) => setFHasta(e.target.value)} className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white" /></div>
        <div><label className="text-[11px] font-medium text-slate-500">Consecutivo o proveedor</label><input value={fTexto} onChange={(e) => setFTexto(e.target.value)} placeholder="Buscar..." className="block mt-1 border border-slate-200 rounded-lg px-2 py-1.5 text-sm bg-white w-44" /></div>
        {hayFiltro && <button onClick={() => { setFEmpresa(""); setFTipo(""); setFDesde(""); setFHasta(""); setFTexto(""); }} className="text-xs text-slate-500 underline pb-2">Quitar filtros</button>}
        <div className="text-[11px] text-slate-400 pb-2 ml-auto">{filas.length} de {filasTodas.length} órdenes</div>
      </div>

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
              <th className="text-right px-4 py-2 font-medium">Total solicitud</th>
              <th className="text-left px-4 py-2 font-medium">Estado de la orden</th>
              <th className="text-center px-4 py-2 font-medium">Factura</th>
              <th className="text-left px-4 py-2 font-medium">Comentarios</th>
              <th className="text-center px-4 py-2 font-medium">Acta de Recibo</th>
              <th className="text-center px-4 py-2 font-medium">OC/OS/OT</th>
              <th className="text-center px-4 py-2 font-medium leading-tight">OC/OS/OT<br />Aceptada<br />Proveedor</th>
            </tr></thead>
            <tbody>{filas.map((f) => (
              <tr key={f.id} className="border-t border-slate-100">
                <td className="px-4 py-2 whitespace-nowrap">{f.fecha}</td>
                <td className="px-4 py-2 font-medium text-slate-700 cursor-pointer hover:text-indigo-600" onClick={() => onAbrir?.(f.solicitudId)}>{f.folio}</td>
                <td className="px-4 py-2 text-slate-600">{f.tipo}</td>
                <td className="px-4 py-2 text-slate-600">{f.empresa}</td>
                <td className="px-4 py-2 text-slate-600">{f.proveedor} {f.anticipoObligatorio && <span title="Pago anticipado obligatorio: se paga el valor final negociado antes de despachar" className="text-amber-600 inline-block align-middle"><Timer size={12} /></span>}</td>
                <td className="px-4 py-2 text-right font-medium">{fmt(f.total)}</td>
                <td className="px-4 py-2">{f.estadoOrden === "enviada" ? <Badge tone="green">Enviada</Badge> : <span title={f.notaEstadoOrden}><Badge tone={f.estadoOrden === "cancelada" ? "red" : "amber"}>{ESTADO_ETIQUETA[f.estadoOrden]}</Badge></span>}</td>
                <td className="px-4 py-2 text-center">{f.tieneFactura ? <div className="flex flex-col items-center gap-0.5">{f.facturasInfo.map((x, k) => <div key={k} className="leading-tight"><EnlacePrivado path={x.url} className="text-indigo-600 underline text-xs">{f.etiquetaFactura}{f.facturasInfo.length > 1 ? ` ${k + 1}` : ""}</EnlacePrivado>{x.vencimiento && <div className="text-[10px] text-slate-500" title="Fecha de vencimiento de la factura">vence {x.vencimiento}</div>}</div>)}</div> : <Badge tone="red">Falta</Badge>}</td>
                <td className="px-4 py-2 text-slate-600 min-w-[200px] max-w-[300px]">{f.listaComentarios.length ? <div className="space-y-1">{f.listaComentarios.map((c, k) => <div key={k} className="text-xs whitespace-normal break-words">{c}</div>)}</div> : <span className="text-slate-300 text-xs">—</span>}</td>
                <td className="px-4 py-2 text-center">{f.tieneComprobanteRecepcion ? (f.actas.length ? <div className="flex flex-col items-center gap-0.5">{f.actas.map((u, k) => <EnlacePrivado key={k} path={u} className="text-indigo-600 underline text-xs">Acta de recibo{f.actas.length > 1 ? ` ${k + 1}` : ""}</EnlacePrivado>)}</div> : <Badge tone="green">Sí</Badge>) : <Badge tone="red">Falta</Badge>}</td>
                <td className="px-4 py-2 text-center"><EnlacePrivado path={f.archivo} className="text-indigo-600 underline text-xs">Descargar</EnlacePrivado></td>
                <td className="px-4 py-2 text-center">{f.archivoAceptado ? <div className="flex flex-col items-center gap-0.5"><EnlacePrivado path={f.archivoAceptado} className="text-emerald-700 underline text-xs">Ver aceptada</EnlacePrivado>{f.aceptadaFecha && <div className="text-[10px] text-slate-500">{f.aceptadaFecha}</div>}</div> : puedeSubirAceptada(f) ? <AdjuntarArchivo small nombre={null} label="Subir" carpeta="ordenes-aceptadas" onSeleccionar={(url) => guardarAceptada(f, url)} /> : <Badge tone="amber">Pendiente</Badge>}</td>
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
    valores[periodo.id] = (parseFloat(valores[periodo.id]) || 0) + parseFloat(t.valor);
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
  const proyectosVista = plan ? (hayFiltroFecha ? plan.proyectos.filter((p) => sumaVista(p) > 0) : plan.proyectos) : [];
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
    if (!candidatas.length) { alert("No hay solicitudes nuevas por agregar a este cronograma. Solo se agregan las de la misma empresa y con pagos en el año del cronograma (si la orden es de otra empresa o de otro año, está en el cronograma de esa empresa/año)."); return; }
    const nuevo = planConNuevas(plan, candidatas);
    actualizarPlan({ periodos: nuevo.periodos, proyectos: nuevo.proyectos });
  };

  const esHuerfana = (pr) => !!pr.solicitudId && solicitudes.length > 0 && !solicitudes.some((x) => x.id === pr.solicitudId);
  const actualizarCronograma = () => {
    if (!plan) return;
    const huerfanas = plan.proyectos.filter(esHuerfana);
    const candidatas = candidatasDe(plan, true);
    if (!huerfanas.length && !candidatas.length) { alert("El cronograma ya está al día: no hay solicitudes eliminadas ni órdenes nuevas por agregar."); return; }
    const partes = [];
    if (huerfanas.length) partes.push(`quitar ${huerfanas.length} fila(s) de solicitudes que ya fueron eliminadas`);
    if (candidatas.length) partes.push(`agregar ${candidatas.length} orden(es) nueva(s)`);
    if (!confirm(`Se va a ${partes.join(" y ")}. ¿Continuar?`)) return;
    const base = { ...plan, proyectos: plan.proyectos.filter((pr) => !esHuerfana(pr)) };
    const nuevo = candidatas.length ? planConNuevas(base, candidatas) : base;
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
                      {p.solicitudId && puedeEditar && solicitudes.find((x) => x.id === p.solicitudId)?.items.length === 1 && (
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

  const porArea = areas.map((a) => ({ nombre: a.nombre, monto: base.filter((s) => s.areaId === a.id && !ESTADOS_SIN_COMPROMISO.includes(s.status)).reduce((acc, s) => acc + totalSolicitud(s), 0) }));
  const porTipo = [{ nombre: "Compra", value: base.filter((s) => s.tipo === "compra").length }, { nombre: "Servicio", value: base.filter((s) => s.tipo === "servicio").length }];
  const porEstado = [
    ...PASOS_ACTIVOS.filter((p) => p.key !== "recepcion").map((p) => ({ nombre: p.label, value: base.filter((s) => s.status === p.key).length })),
    { nombre: "Recepción / Ejecución (pendiente)", value: base.filter((s) => s.status === "recepcion" && !s.recepcion?.recibidoSatisfaccion).length },
    { nombre: "Recibida (falta evaluación)", value: base.filter((s) => s.status === "recepcion" && s.recepcion?.recibidoSatisfaccion).length },
  ].filter((e) => e.value > 0);
  const porEmpresaComparativo = empresas.map((e) => ({ nombre: e.nombre, monto: solicitudes.filter((s) => s.empresaId === e.id && !ESTADOS_SIN_COMPROMISO.includes(s.status)).reduce((acc, s) => acc + totalSolicitud(s), 0) }));
  const proveedorMonto = {};
  base.forEach((s) => s.items.forEach((it) => {
    if (!it.cotizaciones.length) return;
    const idx = idxCotizacionActiva(it, s.tipo === "servicio");
    const cot = it.cotizaciones[idx]; if (!cot) return;
    const prov = proveedores.find((p) => p.id === cot.proveedorId)?.nombre || cot.proveedorNombre || "—";
    proveedorMonto[prov] = (proveedorMonto[prov] || 0) + desgloseCotizacion(cot, it.cantidad).total;
  }));
  const porProveedor = Object.entries(proveedorMonto).map(([nombre, monto]) => ({ nombre, monto })).sort((a, b) => b.monto - a.monto);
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
    return { total: prom(totales), nTotal: totales.length, envio: prom(aEnvio), nEnvio: aEnvio.length, etapas };
  };
  const leadCompra = leadTime("compra"), leadServicio = leadTime("servicio");
  const fd = (v) => (v === null || v === undefined ? "—" : `${(Math.round(v * 10) / 10).toLocaleString("es-CO")} días`);
  const totalGeneral = base.reduce((acc, s) => acc + totalSolicitud(s), 0);
  const ivaGeneral = base.reduce((acc, s) => acc + desgloseSolicitud(s).iva, 0);

  return (
    <div className="space-y-6">
      <div className="flex items-center justify-between flex-wrap gap-3">
        <div className="flex items-end gap-3">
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
        </div>
      </div>

      <div className="grid grid-cols-1 md:grid-cols-4 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Total solicitudes</div><div className="text-2xl font-semibold text-slate-800">{base.length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Completadas</div><div className="text-2xl font-semibold text-emerald-600">{base.filter((s) => s.status === "completada").length}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">Valor total gestionado</div><div className="text-xl font-semibold text-slate-800">{fmt(totalGeneral)}</div></div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="text-xs text-slate-500 mb-1">IVA total</div><div className="text-xl font-semibold text-slate-800">{fmt(ivaGeneral)}</div></div>
      </div>
      <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Monto comprometido por área</div>
          <ResponsiveContainer width="100%" height={240}><BarChart data={porArea}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" /><XAxis dataKey="nombre" tick={{ fontSize: 11 }} /><YAxis tick={{ fontSize: 10 }} tickFormatter={(v) => `${(v / 1e6).toFixed(0)}M`} /><Tooltip formatter={(v) => fmt(v)} /><Bar dataKey="monto" fill="#4f46e5" radius={[4, 4, 0, 0]} /></BarChart></ResponsiveContainer>
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Solicitudes por tipo</div>
          <ResponsiveContainer width="100%" height={240}><PieChart><Pie data={porTipo} dataKey="value" nameKey="nombre" cx="50%" cy="50%" outerRadius={80} label>{porTipo.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}</Pie><Tooltip /><Legend /></PieChart></ResponsiveContainer>
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Solicitudes por estado del flujo</div>
          <ResponsiveContainer width="100%" height={240}><BarChart data={porEstado} layout="vertical" margin={{ left: 40 }}><CartesianGrid strokeDasharray="3 3" stroke="#f1f5f9" /><XAxis type="number" tick={{ fontSize: 10 }} allowDecimals={false} /><YAxis dataKey="nombre" type="category" tick={{ fontSize: 10 }} width={140} /><Tooltip /><Bar dataKey="value" fill="#0ea5e9" radius={[0, 4, 4, 0]} /></BarChart></ResponsiveContainer>
        </div>
        <div className="bg-white rounded-xl border border-slate-200 p-5"><div className="font-medium text-slate-700 mb-3 text-sm">Comparativo entre empresas (siempre totales)</div>
          <ResponsiveContainer width="100%" height={240}><PieChart><Pie data={porEmpresaComparativo} dataKey="monto" nameKey="nombre" cx="50%" cy="50%" outerRadius={80} label={(e) => e.nombre}>{porEmpresaComparativo.map((_, i) => <Cell key={i} fill={COLORS[i % COLORS.length]} />)}</Pie><Tooltip formatter={(v) => fmt(v)} /></PieChart></ResponsiveContainer>
        </div>
      </div>
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-100">
          <div className="font-medium text-slate-700 text-sm">Lead time (días promedio)</div>
          <div className="text-[11px] text-slate-400">Desde que se crea la solicitud. «Hasta enviar al proveedor» cuenta las solicitudes cuya orden ya se envió; «Hasta completar», solo las completadas.</div>
        </div>
        <table className="w-full text-sm">
          <thead className="bg-slate-50 text-slate-500 text-xs"><tr><th className="text-left px-5 py-2">Indicador</th><th className="text-right px-5 py-2">Compras</th><th className="text-right px-5 py-2">Servicios</th></tr></thead>
          <tbody>
            <tr className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700 font-medium">Lead time hasta enviar al proveedor</td><td className="px-5 py-2 text-right">{fd(leadCompra.envio)} <span className="text-[10px] text-slate-400">({leadCompra.nEnvio})</span></td><td className="px-5 py-2 text-right">{fd(leadServicio.envio)} <span className="text-[10px] text-slate-400">({leadServicio.nEnvio})</span></td></tr>
            <tr className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700 font-medium">Lead time total, hasta completar</td><td className="px-5 py-2 text-right">{fd(leadCompra.total)} <span className="text-[10px] text-slate-400">({leadCompra.nTotal})</span></td><td className="px-5 py-2 text-right">{fd(leadServicio.total)} <span className="text-[10px] text-slate-400">({leadServicio.nTotal})</span></td></tr>
            <tr className="border-t border-slate-200 bg-slate-50"><td colSpan={3} className="px-5 py-1.5 text-[11px] text-slate-500 font-medium">Días promedio en cada etapa</td></tr>
            {ETAPAS_LEAD.map((k) => (
              <tr key={k} className="border-t border-slate-100"><td className="px-5 py-1.5 text-slate-600">{PASOS.find((p) => p.key === k)?.label}</td><td className="px-5 py-1.5 text-right text-slate-600">{fd(leadCompra.etapas[k])}</td><td className="px-5 py-1.5 text-right text-slate-600">{fd(leadServicio.etapas[k])}</td></tr>
            ))}
          </tbody>
        </table>
        <div className="px-5 py-1.5 text-[10px] text-slate-400 border-t border-slate-100">Entre paréntesis, cuántas solicitudes entran en el promedio. El filtro de empresa y fechas de arriba también aplica aquí.</div>
      </div>
      <div className="bg-white rounded-xl border border-slate-200 overflow-hidden">
        <div className="px-5 py-3 border-b border-slate-100 font-medium text-slate-700 text-sm">Monto adjudicado por proveedor</div>
        <table className="w-full text-sm"><thead className="bg-slate-50 text-slate-500 text-xs"><tr><th className="text-left px-5 py-2">Proveedor</th><th className="text-right px-5 py-2">Monto adjudicado</th></tr></thead>
          <tbody>{porProveedor.length ? porProveedor.map((p) => (<tr key={p.nombre} className="border-t border-slate-100"><td className="px-5 py-2 text-slate-700">{p.nombre}</td><td className="px-5 py-2 text-right text-slate-600">{fmt(p.monto)}</td></tr>)) : <tr><td colSpan={2} className="px-5 py-4 text-slate-400 text-center text-xs">Aún no hay cotizaciones seleccionadas</td></tr>}</tbody>
        </table>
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
    const [ent, dec] = String(v).split(".");
    const miles = Number(ent || 0).toLocaleString("es-CO");
    return dec !== undefined && dec !== "" ? `${miles},${dec}` : miles;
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
    ? proveedores.filter((p) => { const q = valorTexto.trim().toLowerCase(); return [p.nombre, p.suministra, p.categoria, p.nit].some((v) => (v || "").toLowerCase().includes(q)); }).slice(0, 20)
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
              <div>{p.nombre}</div>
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
function CotizacionGeneralForm({ items, proveedores, guardarProveedor, onAplicar, onCerrar, servicio }) {
  const [seleccionados, setSeleccionados] = useState(items.map((i) => i.id)); // por defecto: todos (modo "cotización general")
  const [proveedorId, setProveedorId] = useState("");
  const [proveedorNombre, setProveedorNombre] = useState("");
  const [proveedorEmailNuevo, setProveedorEmailNuevo] = useState("");
  const [proveedorNitNuevo, setProveedorNitNuevo] = useState("");
  const [archivoNombre, setArchivoNombre] = useState(null);
  const [moneda, setMoneda] = useState("COP");
  const [tasaCambio, setTasaCambio] = useState(1);
  // por defecto cada ítem trae su cantidad y el valor unitario que estimó el solicitante (se corrige según el documento)
  const [precios, setPrecios] = useState(() => Object.fromEntries(items.map((i) => [i.id, parseFloat(i.precioEstimado) > 0 ? String(i.precioEstimado) : ""])));
  const [aiuGen, setAiuGen] = useState({ administracionPct: "", utilidadPct: "", imprevistosPct: "" }); // OT/OS: un solo AIU para toda la cotización
  const [comentario, setComentario] = useState("");
  const [descTipo, setDescTipo] = useState("porcentaje"); // descuento general de la cotización: en % o en $ (se reparte entre los ítems)
  const [descValor, setDescValor] = useState("");
  const [pagosGen, setPagosGen] = useState(null); // plan de pagos general de esta cotización (se reparte entre los ítems)
  const [guardando, setGuardando] = useState(false);

  const toggleItem = (id) => setSeleccionados((prev) => prev.includes(id) ? prev.filter((x) => x !== id) : [...prev, id]);
  const todosSeleccionados = seleccionados.length === items.length;
  const alternarTodos = () => setSeleccionados(todosSeleccionados ? [] : items.map((i) => i.id));

  // una cotización con datos lleva SIEMPRE su documento (PDF o foto)
  // si algún ítem seleccionado queda con esta como única cotización, hay que explicar por qué (igual que en la cotización por ítem)
  // descuento general: en % es el mismo para todos los ítems; en $ se reparte proporcional al valor de cada ítem
  const subtotalSinDesc = (it) => (parseFloat(precios[it.id]) || 0) * (parseFloat(it.cantidad) || 0);
  const sumaSubtotales = items.filter((it) => seleccionados.includes(it.id)).reduce((a, it) => a + subtotalSinDesc(it), 0);
  const descNum = parseFloat(descValor) || 0;
  const descuentoDeItem = (it) => {
    if (descNum <= 0) return { descuentoTipo: "porcentaje", descuentoValor: "" };
    if (descTipo === "porcentaje") return { descuentoTipo: "porcentaje", descuentoValor: String(descNum) };
    const cant = parseFloat(it.cantidad) || 0;
    const parte = sumaSubtotales > 0 ? descNum * subtotalSinDesc(it) / sumaSubtotales : 0;
    return { descuentoTipo: "valor", descuentoValor: cant > 0 ? String(Math.round((parte / cant) * 10000) / 10000) : "" };
  };
  const descuentoInvalido = descNum < 0 || (descTipo === "porcentaje" ? descNum >= 100 : descNum >= sumaSubtotales && sumaSubtotales > 0);
  const serianUnica = seleccionados.some((id) => ((items.find((i) => i.id === id)?.cotizaciones) || []).length === 0);
  const faltaComentario = serianUnica && !comentario.trim();
  const listo = !faltaComentario && seleccionados.length > 0 && (proveedorId || proveedorNombre.trim()) && seleccionados.every((id) => parseFloat(precios[id]) > 0) && !!archivoNombre && !descuentoInvalido;

  // total de cada ítem con esta cotización (costo directo + IVA, o + AIU en OT/OS) y total de todos los seleccionados
  // en el formulario, un AIU vacío significa «esta cotización no toma AIU» (se guarda como 0 y el IVA va sobre todo el Costo Directo)
  const aiuGenCompleto = Object.fromEntries(Object.entries(aiuGen).map(([k, v]) => [k, v === "" ? "0" : v]));
  const totalDeItem = (it) => {
    const c = { precioUnitario: parseFloat(precios[it.id]) || 0, moneda, tasaCambio, ...descuentoDeItem(it), ivaPct: servicio ? 0 : 19, unidadCotizada: it.unidad, factorConversion: 1 };
    const d = desgloseCotizacion(c, it.cantidad);
    if (!servicio) return d.total;
    return aiuYIvaServicio(d.subtotal, { aiu: aiuGenCompleto }, {}).total;
  };
  const itemsSel = items.filter((it) => seleccionados.includes(it.id));
  const totalGeneralCot = itemsSel.reduce((a, it) => a + totalDeItem(it), 0);

  const aplicar = async () => {
    if (!listo) return;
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
      ivaPct: servicio ? 0 : 19,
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
    const descuentosPorItem = {};
    itemsSel.forEach((it) => { descuentosPorItem[it.id] = descuentoDeItem(it); });
    onAplicar(preciosLimpios, base, pagosPorItem, descuentosPorItem);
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

      <AdjuntarArchivo nombre={archivoNombre} label="Adjuntar el documento de cotización (PDF/foto)" onSeleccionar={setArchivoNombre} carpeta="cotizaciones-generales" />

      {seleccionados.length > 0 && (
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">Cantidad, valor unitario y valor total por ítem (vienen del pedido; corrígelos según lo que dice el documento)</label>
          <div className="space-y-1">
            <div className="flex items-center gap-2 text-[10px] text-slate-400"><span className="flex-1">Ítem</span><span className="w-20 text-right">Cantidad</span><span className="w-32 text-right">Valor unitario</span><span className="w-32 text-right">Valor total{descNum > 0 ? " (con desc.)" : ""}</span></div>
            {items.filter((it) => seleccionados.includes(it.id)).map((it, idx) => (
              <div key={it.id} className="flex items-center gap-2">
                <span className="text-xs text-slate-600 flex-1 truncate">{items.findIndex((x) => x.id === it.id) + 1}. {it.nombre || "(sin nombre)"}</span>
                <span className="w-20 text-right text-xs text-slate-600 whitespace-nowrap">{it.cantidad} {it.unidad}</span>
                <InputMiles placeholder="Valor unitario" value={precios[it.id] || ""} onChange={(v) => setPrecios((prev) => ({ ...prev, [it.id]: v }))} className="w-32 border border-slate-200 rounded-md px-2 py-1 text-xs" />
                <span className="w-32 text-right text-xs font-medium text-slate-700 whitespace-nowrap">{parseFloat(precios[it.id]) > 0 ? fmt((parseFloat(it.cantidad) || 0) * precioFinalEfectivo({ precioUnitario: precios[it.id], ...descuentoDeItem(it) })) : "—"}</span>
              </div>
            ))}
          </div>
        </div>
      )}

      {seleccionados.length > 0 && (
        <div>
          <label className="text-[11px] text-slate-500 block mb-1">Descuento general (opcional) — en % o en $; si es en $ se reparte entre los ítems según su valor</label>
          <div className="flex items-center gap-2 flex-wrap">
            <select value={descTipo} onChange={(e) => { setDescTipo(e.target.value); setDescValor(""); }} className="border border-slate-200 rounded-md px-1 py-1.5 text-xs">
              <option value="porcentaje">Desc. %</option>
              <option value="valor">Desc. $</option>
            </select>
            {descTipo === "valor"
              ? <InputMiles placeholder="Descuento en $" value={descValor} onChange={setDescValor} className="w-36 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />
              : <input type="number" min="0" max="99.99" step="any" placeholder="Descuento en %" value={descValor} onChange={(e) => setDescValor(e.target.value)} className="w-36 border border-slate-200 rounded-md px-2 py-1.5 text-xs" />}
            {descNum > 0 && !descuentoInvalido && sumaSubtotales > 0 && <span className="text-[11px] text-slate-500">Descuento total: <b>{fmt(descTipo === "porcentaje" ? sumaSubtotales * descNum / 100 : descNum)}</b></span>}
            {descuentoInvalido && <span className="text-[11px] text-rose-600">El descuento no puede ser negativo ni igual o superior al valor de la cotización.</span>}
          </div>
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
  const addItem = () => { abItems.todos(false); setItems([...items, { id: nextId(), itemCatalogoId: "", nombre: "", cantidad: 1, unidad: "unidad", precioEstimado: "", moneda: "COP", tasaCambio: 1, descuentoTipo: "porcentaje", descuentoValor: "", ivaEstimado: 19, aiu: { administracionPct: "", utilidadPct: "", imprevistosPct: "" }, cotizaciones: [] }]); };
  const removeItem = (id) => setItems(items.filter((i) => i.id !== id));
  const updateItem = (id, field, val) => setItems((prev) => prev.map((i) => (i.id === id ? { ...i, [field]: val } : i)));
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
  const aplicarCotizacionGeneral = (precios, cotizacionBase, pagosPorItem, descuentosPorItem) => {
    setItems((prev) => prev.map((i) => {
      if (!(i.id in precios)) return i;
      if (i.cotizaciones.length >= 3) return i;
      return { ...i, cotizaciones: [...i.cotizaciones, { ...cotizacionBase, ...(descuentosPorItem?.[i.id] || {}), id: idCotizacion(), pagos: pagosPorItem?.[i.id] || null, precioUnitario: precios[i.id], unidadCotizada: i.unidad, factorConversion: 1 }] };
    }));
    setMostrarCotGeneral(false);
  };

  const submit = () => {
    const sinNombre = items.findIndex((i) => !i.nombre.trim());
    if (sinNombre >= 0) { abItems.abrir(items[sinNombre].id); alert(`Falta el nombre del ítem ${sinNombre + 1}.`); return; }
    if (!items.length || !objetivo.trim() || !justificacion.trim()) return;
    if (!conceptoGastoId) { alert("Falta elegir el concepto de gasto."); return; }
    // las cotizaciones se guardan solas apenas tienen proveedor y precio; aquí se revisa que todas lleven su archivo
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
    onCrear({
      id: nextId(), folio,
      tipo, empresaId, areaId, departamentoId: departamentoId || null, centroCosto: conceptosGasto.find((c) => c.id === conceptoGastoId)?.centroCosto || "", conceptoGastoId, solicitanteId: currentUser.id,
      fechaCreacion: hoy(), fechaEstimada, objetivo, justificacion,
      status: statusInicial,
      presupuestoAlEnviar: { presupuesto: areaSel?.presupuesto || 0, comprometido: comprometidoArea, disponible: disponibleArea, total: totalGeneral.total },
      aiu: tipo === "servicio" ? aiu : { administracionPct: "", utilidadPct: "", imprevistosPct: "" },
      revisionCompras: tipo === "compra" ? { estado: "pendiente", observacion: "", usuario: "", fecha: "" } : { estado: "no_aplica", observacion: "", usuario: "", fecha: "" },
      items: items.map((i) => ({ ...i, ivaEstimado: tipo === "servicio" ? 0 : i.ivaEstimado, cotizacionSeleccionada: null, observacionSeleccion: "" })),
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
    });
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
  };

  return (
    <div className="flex gap-5 items-start w-full">
    <div className="bg-white rounded-xl border border-slate-200 p-6 flex-1 min-w-0">
      <h2 className="text-lg font-semibold text-slate-800 mb-5">{borrador ? `Nueva solicitud — copia de ${borrador.origen.split(",")[0]}` : "Nueva solicitud"}</h2>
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
        <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Empresa</label><select value={empresaId} onChange={(e) => { setEmpresaId(e.target.value); setConceptoGastoId(""); }} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm">{empresas.map((e) => <option key={e.id} value={e.id}>{e.nombre}</option>)}</select></div>
        <div className="xl:col-span-4"><label className="text-xs font-medium text-slate-500">Área solicitante</label><select value={areaId} onChange={(e) => setAreaId(e.target.value)} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm">{areas.map((a) => <option key={a.id} value={a.id}>{a.nombre}</option>)}</select></div>
        <div className="md:col-span-2 xl:col-span-4"><label className="text-xs font-medium text-slate-500">Dirección a cargo</label><select value={departamentoId} onChange={(e) => setDepartamentoId(e.target.value)} className="w-full mt-1 border border-slate-200 rounded-lg px-3 py-2 text-sm"><option value="">— Sin especificar —</option>{departamentos.map((d) => <option key={d.id} value={d.id}>{d.nom