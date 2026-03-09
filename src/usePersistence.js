import { supabase } from './supabase'

export function usePersistence() {

  // ── CONCILIACIÓN ──────────────────────────────────────
  const saveConc = async (fechaCorte, nombre, ejecutadoPor, results, classified, totalFacturaStarlink) => {
    const { error } = await supabase.from('historico_conciliaciones').insert({
      fecha_corte: fechaCorte,
      nombre: nombre,
      ejecutado_por: ejecutadoPor,
      total_union: results.totalUnion,
      total_sitios: results.totalSitios,
      total_margen_recarga: results.totalMargenRecarga,
      totales_por_entidad: classified.totals,
      detalle_sitios: classified.classified,
      total_factura_starlink: totalFacturaStarlink,
    })
    if (error) console.error('Error guardando conciliación:', error)
    return !error
  }

  const loadHistorialConc = async () => {
    const { data, error } = await supabase
      .from('historico_conciliaciones')
      .select('id, fecha_corte, nombre, ejecutado_por, total_union, total_sitios, total_margen_recarga, totales_por_entidad, created_at')
      .order('fecha_corte', { ascending: false })
    if (error) console.error('Error cargando historial:', error)
    return data || []
  }

  const loadConcDetalle = async (id) => {
    const { data, error } = await supabase
      .from('historico_conciliaciones')
      .select('*')
      .eq('id', id)
      .single()
    if (error) console.error('Error cargando detalle:', error)
    return data
  }

  const deleteConc = async (id) => {
    const { error } = await supabase
      .from('historico_conciliaciones')
      .delete()
      .eq('id', id)
    if (error) console.error('Error eliminando:', error)
    return !error
  }

  // ── REPORTERÍA ────────────────────────────────────────
  const saveReporte = async (fechaReporte, nombre, ejecutadoPor, tipoCambio, metrics, comparison, editedData) => {
    const { error } = await supabase.from('historico_reporteria').insert({
      fecha_reporte: fechaReporte,
      nombre: nombre,
      ejecutado_por: ejecutadoPor,
      tipo_cambio: tipoCambio !== '' && tipoCambio !== null ? Number(tipoCambio) : null,
      mrr_total: metrics.currentMRR.total,
      mrr_usd: metrics.currentMRR.mrrUSD,
      mrr_mxn: metrics.currentMRR.mrrMXN,
      mrr_anterior: metrics.previousMRR.total,
      mrr_anterior_usd: metrics.previousMRR.mrrUSD,
      mrr_anterior_mxn: metrics.previousMRR.mrrMXN,
      total_sitios: metrics.kpis.totalClients,
      kpis: metrics.kpis,
      detalle: {
        newClients: comparison.newClients,
        cancellations: comparison.cancellations,
        changes: comparison.changes.map(c => ({ id: c.id, changedFields: c.changedFields, newRow: c.newRow })),
        unchanged: comparison.unchanged,
        editedData,
      }
    })
    if (error) console.error('Error guardando reporte:', error)
    return !error
  }

  const loadHistorialReportes = async () => {
    const { data, error } = await supabase
      .from('historico_reporteria')
      .select('id, fecha_reporte, nombre, ejecutado_por, mrr_total, total_sitios, tipo_cambio, created_at')
      .order('fecha_reporte', { ascending: false })
    if (error) console.error('Error cargando historial reportes:', error)
    return data || []
  }

  const loadReporteDetalle = async (id) => {
    const { data, error } = await supabase
      .from('historico_reporteria')
      .select('*')
      .eq('id', id)
      .single()
    if (error) console.error('Error cargando detalle reporte:', error)
    return data
  }

  const deleteReporte = async (id) => {
    const { error } = await supabase
      .from('historico_reporteria')
      .delete()
      .eq('id', id)
    if (error) console.error('Error eliminando reporte:', error)
    return !error
  }

  // ── CONFIGURACIÓN ─────────────────────────────────────
  const loadConfig = async () => {
    const { data: planes } = await supabase.from('config_planes').select('*').eq('activo', true)
    const { data: clientes } = await supabase.from('config_clientes').select('*').eq('activo', true)
    const { data: recargas } = await supabase.from('config_recargas').select('*')
    return { planes, clientes, recargas }
  }

  const savePlanes = async (planes) => {
    await supabase.from('config_planes').delete().neq('plan', '')
    for (const p of planes) {
      await supabase.from('config_planes').upsert({
        plan: p.plan,
        precio_reseller: p.precioReseller,
        pct: p.pct,
        bloques: p.bloques,
        margen_dia: p.margenDia,
        activo: true,
        updated_at: new Date().toISOString(),
      }, { onConflict: 'plan' })
    }
  }

  const saveClientes = async (clientes) => {
    await supabase.from('config_clientes').delete().neq('code', '')
    for (const c of clientes) {
      await supabase.from('config_clientes').upsert({
        code: c.code,
        name: c.name,
        billing: c.billing,
        activo: true,
        updated_at: new Date().toISOString(),
      }, { onConflict: 'code' })
    }
  }

  const saveRecargas = async (margins) => {
    await supabase.from('config_recargas').upsert({ tipo: 'basico', margen: margins.basico, updated_at: new Date().toISOString() }, { onConflict: 'tipo' })
    await supabase.from('config_recargas').upsert({ tipo: 'global', margen: margins.global, updated_at: new Date().toISOString() }, { onConflict: 'tipo' })
  }

  // ── DOCUMENTOS CONCILIACIÓN ───────────────────────────
  const uploadDocConc = async (concId, file) => {
    const ext = file.name.split('.').pop().toLowerCase()
    if (!['xlsx', 'xls', 'csv'].includes(ext)) {
      alert('Solo se permiten archivos Excel (.xlsx, .xls) o CSV (.csv)')
      return null
    }
    const path = `${concId}/${Date.now()}_${file.name}`
    const { error } = await supabase.storage
      .from('conciliaciones-docs')
      .upload(path, file)
    if (error) { console.error('Error subiendo archivo:', error); return null }
    return path
  }

  const getDocsConc = async (concId) => {
    const { data, error } = await supabase.storage
      .from('conciliaciones-docs')
      .list(`${concId}/`)
    if (error) { console.error('Error listando docs:', error); return [] }
    return (data || []).map(f => ({
      name: f.name,
      path: `${concId}/${f.name}`,
      size: f.metadata?.size || 0,
      created_at: f.created_at,
    }))
  }

  const downloadDocConc = async (path, fileName) => {
    const { data, error } = await supabase.storage
      .from('conciliaciones-docs')
      .download(path)
    if (error) { console.error('Error descargando:', error); return }
    const url = URL.createObjectURL(data)
    const a = document.createElement('a')
    a.href = url
    a.download = fileName
    a.click()
    URL.revokeObjectURL(url)
  }

  const deleteDocConc = async (path) => {
    const { error } = await supabase.storage
      .from('conciliaciones-docs')
      .remove([path])
    if (error) { console.error('Error eliminando doc:', error); return false }
    return true
  }

  return {
    saveConc, loadHistorialConc, loadConcDetalle, deleteConc,
    saveReporte, loadHistorialReportes, loadReporteDetalle, deleteReporte,
    loadConfig, savePlanes, saveClientes, saveRecargas,
    uploadDocConc, getDocsConc, downloadDocConc, deleteDocConc,
  }
}