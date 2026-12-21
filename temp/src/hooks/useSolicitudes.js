import { useState, useEffect, useCallback, useRef } from 'react'
import { supabase } from '../lib/supabaseClient'

// Convierte una fila de Supabase (columnas sueltas + detalle jsonb)
// al objeto "solicitud" completo que usa el resto de la app.
const desdeFila = (fila) => ({
  id: fila.id,
  folio: fila.folio,
  tipo: fila.tipo,
  empresaId: fila.empresa_id,
  areaId: fila.area_id,
  departamentoId: fila.departamento_id,
  conceptoGastoId: fila.concepto_gasto_id,
  solicitanteId: fila.solicitante_id,
  fechaCreacion: fila.fecha_creacion,
  fechaEstimada: fila.fecha_estimada,
  objetivo: fila.objetivo,
  justificacion: fila.justificacion,
  status: fila.status,
  ...(fila.detalle || {}), // items, firmas, revisionCompras, pagosSugeridos, pagos,
  // pagosConfirmados, ocEnviada, recepcion, historialEstados, notificaciones
})

// Hace lo inverso: separa el objeto de la app en columnas + el bloque "detalle".
const haciaFila = (s) => ({
  folio: s.folio,
  tipo: s.tipo,
  empresa_id: s.empresaId,
  area_id: s.areaId,
  departamento_id: s.departamentoId || null,
  concepto_gasto_id: s.conceptoGastoId || null,
  solicitante_id: s.solicitanteId,
  fecha_creacion: s.fechaCreacion,
  fecha_estimada: s.fechaEstimada || null,
  objetivo: s.objetivo,
  justificacion: s.justificacion,
  status: s.status,
  detalle: {
    items: s.items,
    firmas: s.firmas,
    revisionCompras: s.revisionCompras,
    pagosSugeridos: s.pagosSugeridos,
    pagos: s.pagos,
    pagosConfirmados: s.pagosConfirmados,
    ocEnviada: s.ocEnviada,
    recepcion: s.recepcion,
    historialEstados: s.historialEstados,
    notificaciones: s.notificaciones,
    prioridad: s.prioridad,
    evaluacionProveedor: s.evaluacionProveedor,
    aiu: s.aiu,
    centroCosto: s.centroCosto,
    ultimoRechazo: s.ultimoRechazo,
    pagosConfirmadosPor: s.pagosConfirmadosPor,
    presupuestoAlEnviar: s.presupuestoAlEnviar,
    esperandoReenvio: s.esperandoReenvio,
    copiaDe: s.copiaDe,
    duplicadaPor: s.duplicadaPor,
  },
})

export function useSolicitudes() {
  const [solicitudes, setSolicitudes] = useState([])
  const [cargando, setCargando] = useState(true)
  // copia de lo que hay en pantalla (siempre al día) y cola para que los guardados de una misma persona se hagan de uno en uno
  const solicitudesRef = useRef([])
  solicitudesRef.current = solicitudes
  const cola = useRef(Promise.resolve())

  // Si ya hay una carga en curso, quien pide otra recibe esa misma (en vez de descargar todo dos veces: al entrar, al volver a la
  // pestaña y al enfocar la ventana se pedían juntas). Con forzar=true se hace una carga nueva (después de crear o borrar).
  const enVuelo = useRef(null)
  const recargar = useCallback((forzar = false) => {
    if (enVuelo.current && !forzar) return enVuelo.current
    const p = (async () => {
      const { data, error } = await supabase
        .from('solicitudes')
        .select('*')
        .order('created_at', { ascending: false })
      if (error) console.error('Error cargando solicitudes:', error.message)
      else setSolicitudes((data || []).map(desdeFila))
      setCargando(false)
    })().finally(() => { if (enVuelo.current === p) enVuelo.current = null })
    enVuelo.current = p
    return p
  }, [])

  // Trae solo UNA solicitud (al abrirla), en vez de descargar todas.
  const recargarUna = useCallback(async (id) => {
    if (!id) return
    const { data, error } = await supabase.from('solicitudes').select('*').eq('id', id).maybeSingle()
    if (error || !data) return
    const nueva = desdeFila(data)
    setSolicitudes((prev) => (prev.some((x) => x.id === id) ? prev.map((x) => (x.id === id ? nueva : x)) : [nueva, ...prev]))
  }, [])

  useEffect(() => { recargar() }, [recargar])

  const crear = async (nueva) => {
    // se pide de vuelta el id real (lo genera la base de datos): lo necesitan las notificaciones, que apuntan a la solicitud
    // El consecutivo lo da la base de datos (función siguiente_folio): quien solo ve sus propias solicitudes
    // no puede calcularlo bien en pantalla y repetiría números ya usados. Si algo falla se usa el de pantalla.
    let fila = haciaFila(nueva)
    for (let intento = 0; intento < 4; intento++) {
      const { data: folioNuevo, error: errFolio } = await supabase.rpc('siguiente_folio')
      if (!errFolio && folioNuevo) fila = { ...fila, folio: folioNuevo }
      const { data, error } = await supabase.from('solicitudes').insert(fila).select('id').single()
      if (!error) { await recargar(true); return { id: data?.id, folio: fila.folio } }
      // 23505 = número repetido (otra persona tomó el mismo consecutivo a la vez): se pide otro y se reintenta
      if (error.code !== '23505' || intento === 3) { console.error('Error creando solicitud:', error.message); return { error } }
    }
  }

  const MENSAJE_DESACTUALIZADA = 'esta solicitud cambió mientras la tenías abierta (otra persona la actualizó). Ya cargué la versión más reciente: revísala y repite tu cambio.'

  const guardar = async (sol) => {
    // COMPROBACIÓN CONTRA COPIAS VIEJAS: la app guarda la solicitud completa desde la copia que tiene esta pantalla. Si la pantalla
    // llevaba un rato abierta y otra persona ya había cambiado el estado (aprobó, rechazó, reenvió), guardar encima deshacía ese avance
    // (por ejemplo, una solicitud corregida volvía a «rechazada»). Antes de escribir se compara el estado y el historial de la base
    // con los de la copia local; si no coinciden, no se guarda y se recarga.
    const base = solicitudesRef.current.find((x) => x.id === sol.id)
    let estadoBase = null
    if (base) {
      const { data: actual, error: errLeer } = await supabase.from('solicitudes').select('status, detalle').eq('id', sol.id).maybeSingle()
      if (!errLeer && actual) {
        const historialBase = (base.historialEstados || []).length
        const historialBd = (actual.detalle?.historialEstados || []).length
        if (actual.status !== base.status || historialBd > historialBase) {
          console.warn('Guardado bloqueado: la solicitud', sol.id, 'cambió en la base (estado', actual.status, 'vs', base.status, ')')
          await recargarUna(sol.id)
          return new Error(MENSAJE_DESACTUALIZADA)
        }
        estadoBase = actual.status
      }
    }
    // ".select('id')" devuelve las filas que REALMENTE se modificaron. Cuando las reglas de seguridad de la base rechazan una
    // actualización no hay ningún error: la fila simplemente no se toca. Sin esta comprobación la app mostraba "aprobado" y al
    // recargar volvía el estado anterior, sin que nadie supiera por qué.
    // Si ya se conoce el estado de la base, el guardado solo se aplica si sigue igual (cierra el hueco entre leer y escribir).
    let consulta = supabase.from('solicitudes').update(haciaFila(sol)).eq('id', sol.id)
    if (estadoBase) consulta = consulta.eq('status', estadoBase)
    const { data, error } = await consulta.select('id')
    if (error) { console.error('Error actualizando solicitud:', error.message); return error }
    if (!data || data.length === 0) {
      console.error('Actualización rechazada (0 filas modificadas) en la solicitud', sol.id)
      if (estadoBase) {
        // ¿fue porque el estado cambió justo en ese instante, o por permisos?
        const { data: ahora } = await supabase.from('solicitudes').select('status').eq('id', sol.id).maybeSingle()
        if (ahora && ahora.status !== estadoBase) { await recargarUna(sol.id); return new Error(MENSAJE_DESACTUALIZADA) }
      }
      const sinPermiso = new Error('la base de datos no guardó el cambio: tu usuario no tiene permiso para modificar esta solicitud (regla de seguridad). Avísale al administrador.')
      await recargar(true) // la pantalla vuelve a lo que de verdad hay guardado
      return sinPermiso
    }
    // se actualiza solo esa solicitud en pantalla (con lo que de verdad se guardó); antes se descargaban TODAS las solicitudes de nuevo
    const guardada = desdeFila({ id: sol.id, ...haciaFila(sol) })
    solicitudesRef.current = solicitudesRef.current.map((x) => (x.id === sol.id ? guardada : x)) // para que el siguiente guardado compare con lo recién guardado
    setSolicitudes((prev) => prev.map((x) => (x.id === sol.id ? guardada : x)))
  }

  const actualizar = (sol) => {
    const p = cola.current.then(() => guardar(sol))
    cola.current = p.catch(() => {})
    return p
  }

  const eliminar = async (id) => {
    const { data, error } = await supabase.from('solicitudes').delete().eq('id', id).select('id')
    if (error) { console.error('Error eliminando solicitud:', error.message); return error }
    if (!data || data.length === 0) { await recargar(true); return new Error('la base de datos no eliminó la solicitud: tu usuario no tiene permiso (regla de seguridad).') }
    setSolicitudes((prev) => prev.filter((x) => x.id !== id))
  }

  return { solicitudes, cargando, crear, actualizar, eliminar, recargar, recargarUna }
}