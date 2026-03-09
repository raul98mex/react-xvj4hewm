import React from 'react';
import { useState, useMemo, useCallback } from 'react';
import * as XLSX from 'xlsx';
import Papa from 'papaparse';
import { usePersistence } from './usePersistence';

// =============================================
// CONCILIATION CONSTANTS & DEFAULTS
// =============================================

const DEFAULT_PLANES = [
  { plan: 'Empresarial Básico 50', precioReseller: 618.318965517241, pct: 0.20, margenUbix: 123.663793103448, flujoUbix: 741.982758620689, precioDia: 20.610632183908, margenDia: 4.122126436782, flujoDia: 24.732758620690, bloques: 1 },
  { plan: 'Empresarial Global 50', precioReseller: 4913.793103448280, pct: 0.15, margenUbix: 737.068965517242, flujoUbix: 5650.862068965522, precioDia: 163.793103448276, margenDia: 24.568965517241, flujoDia: 188.362068965517, bloques: 1 },
  { plan: 'Prioridad Móvil - 50 GB', precioReseller: 4913.793103448280, pct: 0.15, margenUbix: 737.068965517242, flujoUbix: 5650.862068965522, precioDia: 163.793103448276, margenDia: 24.568965517241, flujoDia: 188.362068965517, bloques: 1 },
  { plan: 'Empresarial Básico 100', precioReseller: 855.818965517241, pct: 0.20, margenUbix: 171.163793103448, flujoUbix: 1026.982758620689, precioDia: 28.527298850575, margenDia: 5.705459770115, flujoDia: 34.232758620690, bloques: 2 },
  { plan: 'Empresarial Básico 200', precioReseller: 1330.818965517240, pct: 0.20, margenUbix: 266.163793103448, flujoUbix: 1596.982758620688, precioDia: 44.360632183908, margenDia: 8.872126436782, flujoDia: 53.232758620690, bloques: 4 },
  { plan: 'Empresarial Básico 500', precioReseller: 1568.318965517240, pct: 0.15, margenUbix: 235.247844827586, flujoUbix: 1803.566810344826, precioDia: 52.277298850575, margenDia: 7.841594827586, flujoDia: 60.118893678161, bloques: 1 },
  { plan: 'Empresarial Alta Velocidad 1 TB', precioReseller: 2755.818965517240, pct: 0.15, margenUbix: 413.372844827586, flujoUbix: 3169.191810344826, precioDia: 91.860632183908, margenDia: 13.779094827586, flujoDia: 105.639726436782, bloques: 2 },
  { plan: 'Empresarial Alta Velocidad 2 TB', precioReseller: 5130.818965517240, pct: 0.15, margenUbix: 769.622844827586, flujoUbix: 5900.441810344826, precioDia: 171.027298850575, margenDia: 25.654094827586, flujoDia: 196.681393678161, bloques: 4 },
  { plan: 'Plan Impacto', precioReseller: 1740, pct: 0.15, margenUbix: 261, flujoUbix: 2001, precioDia: 58, margenDia: 8.7, flujoDia: 66.7, bloques: 1 },
];

const DEFAULT_CLIENTES = [
  { code: 'BAJ', name: 'BANCO DEL BAJIO', billing: 'julieta' },
  { code: 'BNT', name: 'BANORTE', billing: 'ubix' },
  { code: 'CAF', name: 'CAFFENIO', billing: 'ubix' },
  { code: 'CMT', name: 'COMNET', billing: 'ubix' },
  { code: 'CF2', name: 'CONTINGENCIA CFE', billing: 'julieta' },
  { code: 'COS', name: 'COSMOCOLOR', billing: 'ubix' },
  { code: 'DEM', name: 'DEMO', billing: 'sin_facturar' },
  { code: 'JAL', name: 'JALISCO', billing: 'sin_facturar' },
  { code: 'LUS', name: 'LUSA', billing: 'ubix' },
  { code: 'TEK', name: 'MECANICA TEK', billing: 'ubix' },
  { code: 'NOC', name: 'NOC', billing: 'julieta' },
  { code: 'OXX', name: 'OXXO', billing: 'ubix' },
  { code: 'OXG', name: 'OXXO GAS', billing: 'ubix' },
  { code: 'PEN', name: 'PEÑOLES', billing: 'julieta' },
  { code: 'NET', name: 'TIENDAS NETO', billing: 'ubix' },
  { code: 'CPF', name: 'TOTAL PLAY CAPUFE', billing: 'ubix' },
  { code: 'SEG', name: 'TOTAL PLAY SEGALMEX', billing: 'julieta' },
  { code: 'INT', name: 'TREN MAYA', billing: 'ubix' },
  { code: 'TVA', name: 'TV AZTECA', billing: 'ubix' },
  { code: 'OAA', name: 'OP. AUTOPISTAS ALTIPLANO', billing: 'ubix' },
  { code: 'BDB', name: 'BANCO DEL BIENESTAR', billing: 'julieta' },
  { code: 'MIG', name: 'MINIGAS', billing: 'ubix' },
  { code: 'PC5', name: 'CINTEGRA C5 PUEBLA', billing: 'ubix' },
  { code: 'BAR', name: 'TIENDAS BARA', billing: 'julieta' },
  { code: 'SUM', name: 'SUMITOMO', billing: 'ubix' },
  { code: 'ARC', name: 'ARCO', billing: 'ubix' },
];

const MONTH_MAP = { Jan:0, Feb:1, Mar:2, Apr:3, May:4, Jun:5, Jul:6, Aug:7, Sep:8, Oct:9, Nov:10, Dec:11 };

// =============================================
// CONCILIATION HELPERS
// =============================================

function parseStarlinkDate(str) {
  if (!str || typeof str !== 'string') return null;
  const clean = str.replace(/\u00A0/g, ' ').trim();
  
  // Formato 1: "15 Jan 2024" (con espacios)
  if (clean.includes(' ')) {
    const parts = clean.split(' ');
    if (parts.length !== 3) return null;
    const day = parseInt(parts[0]), monthIdx = MONTH_MAP[parts[1]], year = parseInt(parts[2]);
    if (isNaN(day) || monthIdx === undefined || isNaN(year)) return null;
    return new Date(year, monthIdx, day);
  }
  
  // Formato 2: "1-Feb-26" (con guiones)
  if (clean.includes('-')) {
    const parts = clean.split('-');
    if (parts.length !== 3) return null;
    const day = parseInt(parts[0]);
    const monthIdx = MONTH_MAP[parts[1]];
    let year = parseInt(parts[2]);
    
    // Convertir año de 2 dígitos a 4 dígitos (26 → 2026)
    if (!isNaN(year) && year < 100) {
      year = year < 50 ? 2000 + year : 1900 + year;
    }
    
    if (isNaN(day) || monthIdx === undefined || isNaN(year)) return null;
    return new Date(year, monthIdx, day);
  }
  
  // Formato 3: "01/03/2026" (dd/mm/yyyy)
  if (clean.includes('/')) {
    const parts = clean.split('/');
    if (parts.length !== 3) return null;
    const day = parseInt(parts[0]);
    const month = parseInt(parts[1]);
    const year = parseInt(parts[2]);
    if (isNaN(day) || isNaN(month) || isNaN(year)) return null;
    return new Date(year, month - 1, day);
  }

  return null;
}
function extractKIT(serviceName) {
  if (!serviceName) return null;
  const idx = serviceName.indexOf('KIT');
  if (idx === -1) return null;
  return serviceName.substring(idx + 3).trim();
}

function normalizeKIT(kit) {
  if (kit === null || kit === undefined) return '';
  return String(kit).replace(/\s+/g, '').toUpperCase();
}

function normalizeContrato(contrato) {
  if (contrato === null || contrato === undefined) return '';
  // Eliminar espacios, comillas simples, comillas dobles y convertir a mayúsculas
  return String(contrato).replace(/\s+/g, '').replace(/['"']/g, '').toUpperCase();
}

function getClientCode(id) {
  if (!id) return '';
  const parts = String(id).split('-');
  return parts.length >= 3 ? parts[2].toUpperCase() : '';
}

function getProductBloques(productDesc, qty) {
  const desc = (productDesc || '').toLowerCase();
  if (desc.includes('fee') || desc.includes('subscription') || desc.includes('iva') || desc === 'total tax') return -1;
  const q = Number(qty) || 0;
  if (desc.includes('2 tb')) return q * 4;
  if (desc.includes('1 tb')) return q * 2;
  if (desc.includes('200')) return q * 4;
  if (desc.includes('100')) return q * 2;
  if (desc.includes('50')) return q * 1;
  return q;
}

function isSkipRow(productDesc) {
  const d = (productDesc || '').toLowerCase().trim();
  return d === 'iva' || d === 'total tax';
}

// =============================================
// CONCILIATION CORE LOGIC
// =============================================

function runConciliation(facturaRows, bdOperativa, planesConfig, fechaCorte, recargaMargins) {
  // Parsear fecha correctamente evitando problemas de zona horaria
  const [year, month, day] = fechaCorte.split('-').map(Number);
  const fcDate = new Date(year, month - 1, day);
  const fechaMesAnterior = new Date(fcDate.getFullYear(), fcDate.getMonth() - 1, 1);
  const ultimoDiaMesAnterior = new Date(fcDate.getFullYear(), fcDate.getMonth(), 0);

  // Index factura by normalized KIT
  const facturaByKIT = {};
  facturaRows.forEach(row => {
    if (isSkipRow(row['Product Description'])) return;
    const kit = normalizeKIT(row._extractedKIT);
    if (!kit) return;
    if (!facturaByKIT[kit]) facturaByKIT[kit] = [];
    facturaByKIT[kit].push(row);
  });

  // Index planes
  const planesLookup = {};
  planesConfig.forEach(p => { planesLookup[p.plan.replace(/\u00A0/g, ' ').trim()] = p; });

  const results = [];
  let totalUnion = 0, totalMargenRecarga = 0;

  bdOperativa.forEach(site => {
    const kit = normalizeKIT(site.KIT);
    const plan = (site['Service Plan'] || '').replace(/\u00A0/g, ' ').trim();
    const fechaInst = site._fechaInst; // Ya viene validada como null o Date válido
    const fechaInstJulieta = site._fechaInstJulieta; // Ya viene validada como null o Date válido
    const planInfo = planesLookup[plan];
    const bloquesPlan = planInfo ? planInfo.bloques : 0;

    let bloquesNecesarios = bloquesPlan;
    if (fechaInst && fechaInst >= fechaMesAnterior && fechaInst <= ultimoDiaMesAnterior) {
      bloquesNecesarios += bloquesPlan;
    }

    const invoiceLines = facturaByKIT[kit] || [];
    let bloquesFacturados = 0, unionMesAnterior = 0, unionMesCorriente = 0;

    invoiceLines.forEach(line => {
      const startDate = line._parsedStartDate;
      const subTotal = Number(line['Sub Total']) || 0;
      const bloques = getProductBloques(line['Product Description'], line['Quantity']);

      // Contar TODOS los bloques de la factura (sin filtro de fecha)
      if (bloques >= 0) {
        bloquesFacturados += bloques;
      }

      // Union: TODOS los montos, clasificados por Service Period Start Date
      if (startDate) {
        // Si tiene fecha, clasificar por periodo
        if (startDate >= fechaMesAnterior && startDate <= ultimoDiaMesAnterior) {
          unionMesAnterior += subTotal;
        } else if (startDate > ultimoDiaMesAnterior && startDate <= fcDate) {
          unionMesCorriente += subTotal;
        } else if (startDate < fechaMesAnterior) {
          unionMesCorriente += subTotal;
        }
      } else {
        // Si NO tiene fecha, asignar al mes corriente por defecto
        unionMesCorriente += subTotal;
      }
    });

    const recargas = Math.max(0, bloquesFacturados - bloquesNecesarios);
    const margenRecargaUnit = (plan.includes('Básico') || plan.includes('Alta')) ? recargaMargins.basico : recargaMargins.global;
    const margenRecarga = recargas * margenRecargaUnit;

    const pct = planInfo ? planInfo.pct : 0;
    const margenDia = planInfo ? planInfo.margenDia : 0;
    
    // Calcular margen según fecha de instalación Julieta
    let margenMesAnterior = 0, margenMesCorriente = 0;
    
    if (fechaInstJulieta) { // Ya viene validada como null o Date válido
      // MARGEN MES ANTERIOR
      if (fechaInstJulieta >= fechaMesAnterior && fechaInstJulieta <= ultimoDiaMesAnterior) {
        // Instalación en mes anterior: días desde instalación hasta fin de mes
        const diasMesAnt = Math.round((ultimoDiaMesAnterior - fechaInstJulieta) / (1000 * 60 * 60 * 24)) + 1;
        margenMesAnterior = diasMesAnt * margenDia;
      } else if (fechaInstJulieta < fechaMesAnterior) {
        // Instalación antes del mes anterior: margen = 0 (ya se cobró)
        margenMesAnterior = 0;
      }
      // Si instalación es después del mes anterior: margen = 0 (ya cubierto por else default)
      
      // MARGEN MES CORRIENTE
      if (fechaInstJulieta <= ultimoDiaMesAnterior) {
        // Ya pasó la instalación: 30 días fijos
        margenMesCorriente = 30 * margenDia;
      } else if (fechaInstJulieta > ultimoDiaMesAnterior && fechaInstJulieta <= fcDate) {
        // Instalación en mes corriente: días desde instalación hasta corte
        const diasMesCorr = Math.round((fcDate - fechaInstJulieta) / (1000 * 60 * 60 * 24)) + 1;
        margenMesCorriente = diasMesCorr * margenDia;
      }
      // Si instalación es después del corte: margen = 0 (ya cubierto por else default)
    }
    // Si NO hay fecha instalación Julieta: margen = 0 (ya cubierto por inicialización)

    const r = {
      id: site.ID, kit: site.KIT, proyecto: site.Proyecto || '', plan,
      fechaInstalacion: fechaInst, fechaInstalacionJulieta: fechaInstJulieta,
      bloquesNecesarios, bloquesFacturados,
      recargas, margenRecarga, unionMesAnterior, unionMesCorriente,
      margenMesAnterior: margenMesAnterior,
      margenMesCorriente: margenMesCorriente,
      totalUnion: unionMesAnterior + unionMesCorriente,
      clientCode: getClientCode(site.ID), razonSocial: site['Razon Social'] || '',
      pct: pct,
    };
    totalUnion += r.totalUnion;
    totalMargenRecarga += margenRecarga;
    results.push(r);
  });

  return { results, totalUnion, totalSitios: results.length, totalMargenRecarga };
}

function classifyBilling(concResults, clientesConfig, sitiosFacturados, fechaCorte) {
  const clientesLookup = {};
  clientesConfig.forEach(c => { clientesLookup[c.code] = c; });

  const sfLookup = {};
  (sitiosFacturados || []).forEach(sf => {
    const contrato = normalizeContrato(sf['Contrato SAC'] || sf.contrato || '');
    if (contrato) {
      if (!sfLookup[contrato]) sfLookup[contrato] = [];
      sfLookup[contrato].push(sf);
    }
  });

  // Parsear fecha correctamente evitando problemas de zona horaria
  const [year, month, day] = fechaCorte.split('-').map(Number);
  const fcDate = new Date(year, month - 1, day);
  const fechaMesAnterior = new Date(fcDate.getFullYear(), fcDate.getMonth() - 1, 1);
  const ultimoDiaMesAnterior = new Date(fcDate.getFullYear(), fcDate.getMonth(), 0);

  const classified = concResults.map(r => {
    const clientInfo = clientesLookup[r.clientCode];
    const billing = clientInfo ? clientInfo.billing : 'sin_facturar';
    let uUA = 0, uUC = 0, uJA = 0, uJC = 0, uSA = 0, uSC = 0;
    let mUA = 0, mUC = 0, mJA = 0, mJC = 0, mSA = 0, mSC = 0;

    if (billing === 'julieta') {
      uJA = r.unionMesAnterior; uJC = r.unionMesCorriente;
      mJA = r.margenMesAnterior; mJC = r.margenMesCorriente;
    } else if (billing === 'sin_facturar') {
      uSA = r.unionMesAnterior; uSC = r.unionMesCorriente;
      mSA = r.margenMesAnterior; mSC = r.margenMesCorriente;
    } else {
      const proyectoNormalizado = normalizeContrato(r.proyecto);
      const sfEntries = sfLookup[proyectoNormalizado] || [];
      let billedAnt = false, billedCorr = false;
      sfEntries.forEach(sf => {
        const s = sf._fechaInicio, e = sf._fechaFin;
        if (s && e) {
          if (s <= ultimoDiaMesAnterior && e >= fechaMesAnterior) billedAnt = true;
          if (s <= fcDate && e > ultimoDiaMesAnterior) billedCorr = true;
        }
      });
      uUA = billedAnt ? r.unionMesAnterior : 0;
      uSA = billedAnt ? 0 : r.unionMesAnterior;
      mUA = billedAnt ? r.margenMesAnterior : 0;
      mSA = billedAnt ? 0 : r.margenMesAnterior;
      
      uUC = billedCorr ? r.unionMesCorriente : 0;
      uSC = billedCorr ? 0 : r.unionMesCorriente;
      mUC = billedCorr ? r.margenMesCorriente : 0;
      mSC = billedCorr ? 0 : r.margenMesCorriente;
    }

    return {
      ...r, billing, clientName: clientInfo ? clientInfo.name : 'DESCONOCIDO',
      unionUbixAnt: uUA, unionUbixCorr: uUC,
      unionJulietaAnt: uJA, unionJulietaCorr: uJC,
      unionSinFacturarAnt: uSA, unionSinFacturarCorr: uSC,
      margenUbixAnt: mUA, margenUbixCorr: mUC,
      margenJulietaAnt: mJA, margenJulietaCorr: mJC,
      margenSinFacturarAnt: mSA, margenSinFacturarCorr: mSC,
    };
  });

  // Compute totals
  const totals = classified.reduce((acc, r) => ({
    unionUbixAnt: acc.unionUbixAnt + r.unionUbixAnt,
    unionUbixCorr: acc.unionUbixCorr + r.unionUbixCorr,
    unionJulietaAnt: acc.unionJulietaAnt + r.unionJulietaAnt,
    unionJulietaCorr: acc.unionJulietaCorr + r.unionJulietaCorr,
    unionSinFacturarAnt: acc.unionSinFacturarAnt + r.unionSinFacturarAnt,
    unionSinFacturarCorr: acc.unionSinFacturarCorr + r.unionSinFacturarCorr,
    margenUbixAnt: acc.margenUbixAnt + r.margenUbixAnt,
    margenUbixCorr: acc.margenUbixCorr + r.margenUbixCorr,
    margenJulietaAnt: acc.margenJulietaAnt + r.margenJulietaAnt,
    margenJulietaCorr: acc.margenJulietaCorr + r.margenJulietaCorr,
    margenSinFacturarAnt: acc.margenSinFacturarAnt + r.margenSinFacturarAnt,
    margenSinFacturarCorr: acc.margenSinFacturarCorr + r.margenSinFacturarCorr,
    totalUnion: acc.totalUnion + r.totalUnion,
    totalMargenRecarga: acc.totalMargenRecarga + r.margenRecarga,
  }), {
    unionUbixAnt:0, unionUbixCorr:0, unionJulietaAnt:0, unionJulietaCorr:0,
    unionSinFacturarAnt:0, unionSinFacturarCorr:0, margenUbixAnt:0, margenUbixCorr:0,
    margenJulietaAnt:0, margenJulietaCorr:0, margenSinFacturarAnt:0, margenSinFacturarCorr:0,
    totalUnion:0, totalMargenRecarga:0,
  });

  return { classified, totals };
}

// =============================================
// CONCILIATION UI COMPONENTS
// =============================================

const cStyles = {
  card: { backgroundColor: '#1e293b', borderRadius: '12px', overflow: 'hidden' },
  header: { padding: '20px', borderBottom: '1px solid #334155' },
  title: { color: 'white', fontSize: '20px', fontWeight: '600', marginBottom: '8px' },
  subtitle: { color: '#94a3b8', fontSize: '14px' },
  content: { padding: '20px' },
  uploadCard: { border: '2px dashed #334155', borderRadius: '12px', padding: '40px 20px', textAlign: 'center', cursor: 'pointer', position: 'relative', backgroundColor: '#1e293b', transition: 'all 0.2s' },
  uploadSuccess: { borderColor: '#22d3ee', backgroundColor: 'rgba(34,211,238,0.1)' },
  btn: { padding: '10px 20px', border: 'none', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px', transition: 'transform 0.2s' },
  btnPrimary: { background: 'linear-gradient(135deg, #06b6d4, #3b82f6)', color: 'white' },
  btnSuccess: { background: 'linear-gradient(135deg, #10b981, #059669)', color: 'white' },
  btnDanger: { background: 'linear-gradient(135deg, #ef4444, #dc2626)', color: 'white' },
  table: { width: '100%', borderCollapse: 'collapse', fontSize: '12px' },
  th: { textAlign: 'left', padding: '10px 6px', color: '#94a3b8', fontWeight: '500', borderBottom: '2px solid #334155', whiteSpace: 'nowrap', position: 'sticky', top: 0, backgroundColor: '#0f172a', zIndex: 10 },
  td: { padding: '8px 6px', borderBottom: '1px solid #1e293b', color: '#e2e8f0' },
  input: { padding: '6px 8px', borderRadius: '4px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '13px', outline: 'none', width: '50%' },
  select: { padding: '6px 8px', borderRadius: '4px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '13px', outline: 'none', width: '40%', cursor: 'pointer' },
  metricCard: { backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px', border: '1px solid #334155' },
  metricLabel: { fontSize: '12px', color: '#94a3b8', marginBottom: '8px' },
  metricValue: { fontSize: '24px', fontWeight: 'bold', color: 'white' },
  fileInput: { position: 'absolute', inset: 0, opacity: 0, cursor: 'pointer' },
};

const fmtMXN = (v) => {
  if (v === null || v === undefined) return '-';
  return `$${Number(v).toLocaleString('es-MX', { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
};

// Upload Tab
const INFO_DOCS = {
  facturaCSV: {
    title: 'Factura Starlink (CSV)', icon: '📄',
    desc: 'Archivo CSV descargado directamente del portal de Starlink Business.',
    fields: [
      { name: 'Service Name', note: 'Contiene el número de KIT (ej. KIT-XXXXX)' },
      { name: 'Service Period Start Date', note: 'Fecha inicio del período facturado' },
      { name: 'Product Description', note: 'Tipo de cargo (plan, recarga, fee, etc.)' },
      { name: 'Sub Total', note: 'Monto en MXN sin IVA' },
      { name: 'Invoice Date', note: 'Fecha de la factura — se usa como Fecha de Corte' },
    ],
    formats: ['Formatos de fecha soportados: "15 Jan 2024", "1-Feb-26", "01/03/2026"'],
  },
  bdOperativa: {
    title: 'BD Operativa (Excel)', icon: '📊',
    desc: 'Base de datos operativa con todos los sitios activos.',
    fields: [
      { name: 'ID', note: 'Identificador único del sitio (ej. BNT-001-BNT-0001)' },
      { name: 'KIT', note: 'Número de KIT de Starlink — debe coincidir con la factura' },
      { name: 'Service Plan', note: 'Nombre exacto del plan — debe coincidir con Configuración > Planes' },
      { name: 'Proyecto', note: 'Contrato SAC — se cruza con Sitios Facturados' },
      { name: 'Fecha Instalación', note: 'Usada para calcular bloques del mes anterior' },
      { name: 'Fecha de instalación Julieta', note: 'Usada para calcular margen proporcional' },
    ],
    formats: ['Hoja preferida: "BD Operativa"'],
  },
  sitiosFacturados: {
    title: 'Sitios Facturados (Excel)', icon: '📋',
    desc: 'Reporte de sitios facturados por Ubix con fechas de período de cobro.',
    fields: [
      { name: 'Contrato SAC', note: 'Debe coincidir exactamente con columna "Proyecto" de BD Operativa' },
      { name: 'Cliente', note: 'Nombre del cliente' },
      { name: 'Fecha Inicio de Cobro', note: 'Inicio del período facturado (col D como fallback)' },
      { name: 'Fecha Final de Cobro', note: 'Fin del período facturado (col E como fallback)' },
    ],
    formats: ['Hoja preferida: "Sitios facturados"'],
  },
  mesAnterior: {
    title: 'Archivo del Mes Anterior', icon: '📊',
    desc: 'Export del mes previo — base de comparación para detectar altas, bajas y cambios.',
    fields: [
      { name: 'ID', note: 'Identificador único del sitio' },
      { name: 'Razon Social', note: 'Nombre del cliente' },
      { name: 'Grupo', note: 'Agrupación del cliente' },
      { name: 'Precio', note: 'MRR del sitio (< 1000 = USD, ≥ 1000 = MXN)' },
      { name: 'Meses contratados', note: 'Duración del contrato' },
      { name: 'Inicio de vigencia', note: 'Fecha inicio del contrato' },
    ],
    formats: ['Hoja preferida: "ORIGINAL" o "Servicios Ubix"', 'Este archivo es el export del mes anterior de esta misma app'],
  },
  mesNuevo: {
    title: 'Corte del Mes Nuevo', icon: '📈',
    desc: 'Copia actualizada de la BD Operativa Servicios Ubix con los datos del mes actual.',
    fields: [
      { name: 'ID', note: 'Identificador único del sitio' },
      { name: 'Razon Social', note: 'Nombre del cliente' },
      { name: 'Grupo', note: 'Agrupación del cliente' },
      { name: 'Precio', note: 'MRR del sitio (< 1000 = USD, ≥ 1000 = MXN)' },
      { name: 'Meses contratados', note: 'Duración del contrato' },
      { name: 'Inicio de vigencia', note: 'Fecha inicio del contrato' },
    ],
    formats: ['Hoja preferida: "ORIGINAL" o "Servicios Ubix"', 'Columna 90 (CL) usada como fallback para Precio'],
  },
};

function InfoModal({ docKey, onClose }) {
  const info = INFO_DOCS[docKey];
  if (!info) return null;
  return (
    <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.75)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000 }} onClick={onClose}>
      <div style={{ backgroundColor: '#1e293b', borderRadius: '14px', padding: '28px', width: '460px', maxWidth: '90%', border: '1px solid #334155', boxShadow: '0 20px 60px rgba(0,0,0,0.5)' }} onClick={e => e.stopPropagation()}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }}>
          <div style={{ display: 'flex', alignItems: 'center', gap: '10px' }}>
            <span style={{ fontSize: '24px' }}>{info.icon}</span>
            <span style={{ color: 'white', fontSize: '16px', fontWeight: '600' }}>{info.title}</span>
          </div>
          <button onClick={onClose} style={{ backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '6px', padding: '4px 10px', cursor: 'pointer', fontSize: '13px' }}>✕</button>
        </div>
        <p style={{ color: '#94a3b8', fontSize: '13px', marginBottom: '16px', lineHeight: '1.5' }}>{info.desc}</p>
        <div style={{ backgroundColor: '#0f172a', borderRadius: '8px', padding: '14px', marginBottom: '14px' }}>
          <div style={{ color: '#64748b', fontSize: '11px', fontWeight: '600', marginBottom: '10px', textTransform: 'uppercase', letterSpacing: '0.5px' }}>Columnas requeridas</div>
          {info.fields.map((f, i) => (
            <div key={i} style={{ display: 'flex', gap: '10px', marginBottom: '8px', alignItems: 'flex-start' }}>
              <span style={{ color: '#22d3ee', fontFamily: 'monospace', fontSize: '12px', minWidth: '200px', paddingTop: '1px' }}>{f.name}</span>
              <span style={{ color: '#64748b', fontSize: '12px', lineHeight: '1.4' }}>{f.note}</span>
            </div>
          ))}
        </div>
        {info.formats.map((f, i) => (
          <div key={i} style={{ display: 'flex', alignItems: 'center', gap: '8px', marginBottom: '4px' }}>
            <span style={{ color: '#f59e0b', fontSize: '12px' }}>ℹ</span>
            <span style={{ color: '#64748b', fontSize: '12px' }}>{f}</span>
          </div>
        ))}
      </div>
    </div>
  );
}

function ConcUploadTab({concFactura, concBD, concSF, setConcFactura, setConcBD, setConcSF, concFechaCorte, setConcFechaCorte, onRunConciliation, concBDSheets, setConcBDSheets, concBDSelectedSheet, setConcBDSelectedSheet, concBDFile, setConcBDFile, concSFSheets, setConcSFSheets, concSFSelectedSheet, setConcSFSelectedSheet, concSFFile, setConcSFFile }) {

  const [infoModal, setInfoModal] = React.useState(null);
  const iBtn = (key, floating = false) => (
    <button onClick={e => { e.stopPropagation(); e.preventDefault(); setInfoModal(key); }}
      style={floating
        ? { position: 'absolute', top: '10px', right: '10px', zIndex: 10, width: '22px', height: '22px', borderRadius: '50%', backgroundColor: '#334155', color: '#94a3b8', border: '1px solid #475569', cursor: 'pointer', fontSize: '12px', fontWeight: 'bold', display: 'flex', alignItems: 'center', justifyContent: 'center' }
        : { width: '18px', height: '18px', borderRadius: '50%', backgroundColor: '#334155', color: '#94a3b8', border: 'none', cursor: 'pointer', fontSize: '11px', fontWeight: 'bold', display: 'inline-flex', alignItems: 'center', justifyContent: 'center', flexShrink: 0, marginLeft: '6px', verticalAlign: 'middle' }
      }>i</button>
  );

  const handleCSV = (file) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const result = Papa.parse(e.target.result, { header: true, skipEmptyLines: true });
      const rows = result.data.filter(r => !isSkipRow(r['Product Description'])).map(r => ({
        ...r,
        _extractedKIT: extractKIT(r['Service Name'] || ''),
        _parsedStartDate: parseStarlinkDate(r['Service Period Start Date']),
      }));
      // Auto-detect fecha de corte from Invoice Date
      if (rows.length > 0 && rows[0]['Invoice Date']) {
        const d = parseStarlinkDate(rows[0]['Invoice Date']);
        if (d) setConcFechaCorte(`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`);
      }
      setConcFactura({ rows, fileName: file.name, total: rows.length });
    };
    reader.readAsText(file);
  };

  const handleExcel = (file, type) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: 'array', cellDates: true });
      const sheets = wb.SheetNames;

      if (type === 'bd') {
        setConcBDFile(file);
        setConcBDSheets(sheets);
        let auto = sheets[0];
        if (sheets.includes('BD Operativa')) auto = 'BD Operativa';
        setConcBDSelectedSheet(auto);
        loadBDSheet(wb, auto);
      } else {
        setConcSFFile(file);
        setConcSFSheets(sheets);
        let auto = sheets[0];
        if (sheets.includes('Sitios facturados')) auto = 'Sitios facturados';
        setConcSFSelectedSheet(auto);
        loadSFSheet(wb, auto);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const loadBDSheet = (wb, sheetName) => {
    const ws = wb.Sheets[sheetName];
    const raw = XLSX.utils.sheet_to_json(ws, { defval: null, cellDates: true });
    const rows = raw.filter(r => r.ID).map(r => {
      const fechaInstRaw = r['Fecha  Instalación'] || r['Fecha Instalación'];
      const fechaInstJulietaRaw = r['Fecha de instalación Julieta'] || r['Fecha de instalacion Julieta'];
      
      // Validar y convertir fecha de instalación
      let fechaInst = null;
      if (fechaInstRaw && fechaInstRaw !== '' && String(fechaInstRaw).trim() !== '') {
        const tempDate = fechaInstRaw instanceof Date ? fechaInstRaw : new Date(fechaInstRaw);
        if (!isNaN(tempDate.getTime())) fechaInst = new Date(tempDate.getFullYear(), tempDate.getMonth(), tempDate.getDate());
      }
      
      // Validar y convertir fecha de instalación Julieta
      let fechaInstJulieta = null;
      if (fechaInstJulietaRaw && fechaInstJulietaRaw !== '' && String(fechaInstJulietaRaw).trim() !== '') {
        const tempDate = fechaInstJulietaRaw instanceof Date ? fechaInstJulietaRaw : new Date(fechaInstJulietaRaw);
        if (!isNaN(tempDate.getTime())) fechaInstJulieta = new Date(tempDate.getFullYear(), tempDate.getMonth(), tempDate.getDate());
      }
      
      return {
        ...r,
        KIT: String(r.KIT || r['KIT'] || '').trim(),
        _fechaInst: fechaInst,
        _fechaInstJulieta: fechaInstJulieta,
        Proyecto: r.Proyecto || r['Proyecto'] || '',
        'Service Plan': (r['Service Plan'] || '').replace(/\u00A0/g, ' '),
        'Razon Social': r['Razon Social'] || r['Nombre Sitio Profezac'] || '',
      };
    });
    setConcBD({ rows, sheetName, fileName: wb.fileName || '', total: rows.length });
  };

  const loadSFSheet = (wb, sheetName) => {
    const ws = wb.Sheets[sheetName];
    
    // Leer como array para obtener columnas por índice
    const rawArray = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, cellDates: true });
    const rawObjects = XLSX.utils.sheet_to_json(ws, { defval: null, cellDates: true });
    
    const rows = rawObjects.filter(r => r['Contrato SAC'] || r['contrato']).map((r, idx) => {
      // Intentar obtener fechas por nombre de columna primero
      let fechaInicioRaw = r['Fecha Inicio\nde Cobro'] || r['Fecha Inicio de Cobro'] || r['Fecha Inicio'];
      let fechaFinRaw = r['Facha Final\nde Cobro'] || r['Fecha Final de Cobro'] || r['Facha Final de Cobro'] || r['Fecha Final'];
      
      // Si no las encuentra por nombre, usar columnas D (índice 3) y E (índice 4)
      const arrayRow = rawArray[idx + 1]; // +1 porque la primera fila es header
      if (arrayRow && !fechaInicioRaw && arrayRow[3]) fechaInicioRaw = arrayRow[3];
      if (arrayRow && !fechaFinRaw && arrayRow[4]) fechaFinRaw = arrayRow[4];
      
      // Validar y convertir fecha de inicio (CORREGIDO para timezone)
      let fechaInicio = null;
      if (fechaInicioRaw && fechaInicioRaw !== '' && String(fechaInicioRaw).trim() !== '') {
        if (fechaInicioRaw instanceof Date && !isNaN(fechaInicioRaw.getTime())) {
          // Normalizar a medianoche hora local para evitar problemas de timezone
          fechaInicio = new Date(fechaInicioRaw.getFullYear(), fechaInicioRaw.getMonth(), fechaInicioRaw.getDate());
        } else {
          const tempDate = new Date(fechaInicioRaw);
          if (!isNaN(tempDate.getTime())) {
            // Normalizar a medianoche hora local
            fechaInicio = new Date(tempDate.getFullYear(), tempDate.getMonth(), tempDate.getDate());
          }
        }
      }
      
      // Validar y convertir fecha fin (CORREGIDO para timezone)
      let fechaFin = null;
      if (fechaFinRaw && fechaFinRaw !== '' && String(fechaFinRaw).trim() !== '') {
        if (fechaFinRaw instanceof Date && !isNaN(fechaFinRaw.getTime())) {
          // Normalizar a medianoche hora local para evitar problemas de timezone
          fechaFin = new Date(fechaFinRaw.getFullYear(), fechaFinRaw.getMonth(), fechaFinRaw.getDate());
        } else {
          const tempDate = new Date(fechaFinRaw);
          if (!isNaN(tempDate.getTime())) {
            // Normalizar a medianoche hora local
            fechaFin = new Date(tempDate.getFullYear(), tempDate.getMonth(), tempDate.getDate());
          }
        }
      }
      
      return {
        ...r,
        'Contrato SAC': String(r['Contrato SAC'] || r['contrato'] || '').trim(),
        _fechaInicio: fechaInicio,
        _fechaFin: fechaFin,
        Cliente: r.Cliente || '',
      };
    });
    setConcSF({ rows, sheetName, fileName: wb.fileName || '', total: rows.length });
  };

  const changeBDSheet = (sheetName) => {
    if (!concBDFile) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
      setConcBDSelectedSheet(sheetName);
      loadBDSheet(wb, sheetName);
    };
    reader.readAsArrayBuffer(concBDFile);
  };

  const changeSFSheet = (sheetName) => {
    if (!concSFFile) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      const wb = XLSX.read(new Uint8Array(e.target.result), { type: 'array', cellDates: true });
      setConcSFSelectedSheet(sheetName);
      loadSFSheet(wb, sheetName);
    };
    reader.readAsArrayBuffer(concSFFile);
  };

  const canRun = concFactura && concBD && concFechaCorte;

  return (
    <div style={cStyles.card}>
      <div style={cStyles.header}>
        <h2 style={cStyles.title}>📂 Cargar Datos de Conciliación</h2>
        <p style={cStyles.subtitle}>Sube la factura de Starlink, la BD Operativa y los Sitios Facturados</p>
      </div>
      <div style={cStyles.content}>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(280px, 1fr))', gap: '20px', marginBottom: '30px' }}>
          {/* Factura CSV */}
          <div style={{ position: 'relative' }}>
            {iBtn('facturaCSV', true)}
            <div style={{ ...cStyles.uploadCard, ...(concFactura ? cStyles.uploadSuccess : {}) }}>
              {!concFactura && <input type="file" accept=".csv" onChange={e => e.target.files[0] && handleCSV(e.target.files[0])} style={cStyles.fileInput} />}
              <div style={{ fontSize: '40px', marginBottom: '12px' }}>{concFactura ? '✅' : '📄'}</div>
              <div style={{ fontSize: '16px', fontWeight: '600', color: 'white', marginBottom: '4px' }}>Factura Starlink (CSV)</div>
              <div style={{ fontSize: '12px', color: '#94a3b8' }}>Archivo CSV original de Starlink</div>
              {concFactura && (
                <div style={{ marginTop: '8px' }}>
                  <div style={{ fontSize: '12px', color: '#22d3ee' }}>✓ {concFactura.fileName} • {concFactura.total} líneas</div>
                  <button onClick={() => setConcFactura(null)} style={{ marginTop: '6px', padding: '4px 8px', backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '4px', fontSize: '11px', cursor: 'pointer' }}>Cambiar</button>
                </div>
              )}
            </div>
          </div>

          {/* BD Operativa */}
          <div style={{ position: 'relative' }}>
            {iBtn('bdOperativa', true)}
            <div style={{ ...cStyles.uploadCard, ...(concBD ? cStyles.uploadSuccess : {}) }}>
              {!concBD && <input type="file" accept=".xlsx,.xls,.xlsm" onChange={e => e.target.files[0] && handleExcel(e.target.files[0], 'bd')} style={cStyles.fileInput} />}
              <div style={{ fontSize: '40px', marginBottom: '12px' }}>{concBD ? '✅' : '📊'}</div>
              <div style={{ fontSize: '16px', fontWeight: '600', color: 'white', marginBottom: '4px' }}>BD Operativa (Excel)</div>
              <div style={{ fontSize: '12px', color: '#94a3b8' }}>Sitios activos con KIT y Plan</div>
              {concBD && (
                <div style={{ marginTop: '8px' }}>
                  <div style={{ fontSize: '12px', color: '#22d3ee' }}>✓ {concBD.total} sitios</div>
                  <button onClick={() => { setConcBD(null); setConcBDFile(null); setConcBDSheets([]); }} style={{ marginTop: '6px', padding: '4px 8px', backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '4px', fontSize: '11px', cursor: 'pointer' }}>Cambiar</button>
                </div>
              )}
            </div>
            {concBDSheets.length > 1 && (
              <div style={{ marginTop: '8px', padding: '8px', backgroundColor: '#1e293b', borderRadius: '6px' }}>
                <select value={concBDSelectedSheet} onChange={e => changeBDSheet(e.target.value)} style={{ ...cStyles.select, width: '100%' }}>
                  {concBDSheets.map(s => <option key={s} value={s}>{s}</option>)}
                </select>
              </div>
            )}
          </div>

          {/* Sitios Facturados */}
          <div style={{ position: 'relative' }}>
            {iBtn('sitiosFacturados', true)}
            <div style={{ ...cStyles.uploadCard, ...(concSF ? cStyles.uploadSuccess : {}) }}>
              {!concSF && <input type="file" accept=".xlsx,.xls,.xlsm" onChange={e => e.target.files[0] && handleExcel(e.target.files[0], 'sf')} style={cStyles.fileInput} />}
              <div style={{ fontSize: '40px', marginBottom: '12px' }}>{concSF ? '✅' : '📋'}</div>
              <div style={{ fontSize: '16px', fontWeight: '600', color: 'white', marginBottom: '4px' }}>Sitios Facturados (Excel)</div>
              <div style={{ fontSize: '12px', color: '#94a3b8' }}>Sitios facturados por Ubix con fechas</div>
              {concSF && (
                <div style={{ marginTop: '8px' }}>
                  <div style={{ fontSize: '12px', color: '#22d3ee' }}>✓ {concSF.total} sitios</div>
                  <button onClick={() => { setConcSF(null); setConcSFFile(null); setConcSFSheets([]); }} style={{ marginTop: '6px', padding: '4px 8px', backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '4px', fontSize: '11px', cursor: 'pointer' }}>Cambiar</button>
                </div>
              )}
            </div>
            {concSFSheets.length > 1 && (
              <div style={{ marginTop: '8px', padding: '8px', backgroundColor: '#1e293b', borderRadius: '6px' }}>
                <select value={concSFSelectedSheet} onChange={e => changeSFSheet(e.target.value)} style={{ ...cStyles.select, width: '100%' }}>
                  {concSFSheets.map(s => <option key={s} value={s}>{s}</option>)}
                </select>
              </div>
            )}
          </div>
        </div>

        {/* Unmatched KITs warning */}
        {concFactura && concBD && (() => {
          const bdKITs = new Set(concBD.rows.map(r => normalizeKIT(r.KIT)));
          const unmatched = concFactura.rows.filter(r => !r._extractedKIT || !bdKITs.has(normalizeKIT(r._extractedKIT)));
          const noKIT = concFactura.rows.filter(r => !r._extractedKIT);
          if (noKIT.length === 0 && unmatched.length === 0) return null;
          return (
            <div style={{ backgroundColor: 'rgba(245,158,11,0.1)', border: '1px solid rgba(245,158,11,0.3)', borderRadius: '8px', padding: '12px', marginBottom: '20px' }}>
              <div style={{ color: '#f59e0b', fontWeight: '600', marginBottom: '4px' }}>⚠️ Líneas sin match</div>
              {noKIT.length > 0 && <div style={{ color: '#94a3b8', fontSize: '12px' }}>{noKIT.length} líneas sin KIT en Service Name</div>}
              {unmatched.length > 0 && <div style={{ color: '#94a3b8', fontSize: '12px' }}>{unmatched.length} líneas de factura sin match en BD Operativa</div>}
            </div>
          );
        })()}

        {canRun && (
          <button onClick={onRunConciliation}
            style={{ ...cStyles.btn, ...cStyles.btnPrimary, margin: '0 auto', padding: '16px 40px', fontSize: '16px' }}
            onMouseOver={e => e.target.style.transform = 'scale(1.05)'}
            onMouseOut={e => e.target.style.transform = 'scale(1)'}>
            🔍 Ejecutar Conciliación
          </button>
        )}
      </div>
      {infoModal && <InfoModal docKey={infoModal} onClose={() => setInfoModal(null)} />}
    </div>
  );
}

// Config Tab
function ConcConfigTab({ planesConfig, setPlanesConfig, clientesConfig, setClientesConfig, recargaMargins, setRecargaMargins, onSaveConfig }) {
  const [activeSection, setActiveSection] = useState('planes');
  const [newClient, setNewClient] = useState({ code: '', name: '', billing: 'ubix' });
  const [newPlan, setNewPlan] = useState({ plan: '', precioReseller: '', pct: 0.15, bloques: 1 });
  const [saved, setSaved] = useState(false);
  const [saving, setSaving] = useState(false);
  const [editing, setEditing] = useState(false);
  const [originalConfig, setOriginalConfig] = useState(null);

  return (
    <div style={cStyles.card}>
      <div style={cStyles.header}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center' }}>
          <h2 style={cStyles.title}>⚙️ Configuración</h2>
          <div style={{ display: 'flex', gap: '8px' }}>
            {!editing ? (
              <button
                onClick={() => {
                  setEditing(true);
                  setOriginalConfig({
                    planes: JSON.parse(JSON.stringify(planesConfig)),
                    clientes: JSON.parse(JSON.stringify(clientesConfig)),
                    recargas: { ...recargaMargins },
                  });
                }}
                style={{ ...cStyles.btn, ...cStyles.btnPrimary, padding: '10px 24px' }}>
                ✏️ Editar
              </button>
            ) : (
              <>
                <button
                  onClick={async () => {
                    setSaving(true);
                    await onSaveConfig();
                    setSaving(false);
                    setSaved(true);
                    setEditing(false);
                    setTimeout(() => setSaved(false), 2000);
                  }}
                  disabled={saving}
                  style={{
                    ...cStyles.btn,
                    ...(saved ? cStyles.btnSuccess : cStyles.btnPrimary),
                    padding: '10px 24px',
                    opacity: saving ? 0.7 : 1,
                    cursor: saving ? 'not-allowed' : 'pointer',
                  }}>
                  {saving ? '⏳ Guardando...' : saved ? '✅ Guardado' : '💾 Guardar'}
                </button>
                <button
                  onClick={() => {
                    setPlanesConfig(originalConfig.planes);
                    setClientesConfig(originalConfig.clientes);
                    setRecargaMargins(originalConfig.recargas);
                    setEditing(false);
                  }}
                  style={{ ...cStyles.btn, ...cStyles.btnDanger, padding: '10px 24px' }}>
                  ✕ Cancelar
                </button>
              </>
            )}
          </div>
        </div>
        <div style={{ display: 'flex', gap: '8px', marginTop: '12px' }}>
          {['planes', 'clientes', 'recargas'].map(s => (
            <button key={s} onClick={() => setActiveSection(s)}
              style={{ padding: '8px 16px', borderRadius: '8px', border: 'none', cursor: 'pointer', fontSize: '13px', fontWeight: '500',
                backgroundColor: activeSection === s ? '#22d3ee' : '#334155', color: activeSection === s ? '#0f172a' : '#94a3b8' }}>
              {s === 'planes' ? '📋 Planes' : s === 'clientes' ? '👥 Clientes' : '🔄 Recargas'}
            </button>
          ))}
        </div>
      </div>
      <div style={cStyles.content}>
        {activeSection === 'planes' && (
          <div style={{ overflowX: 'auto' }}>
            <table style={cStyles.table}>
              <thead>
                <tr>
                  <th style={{ ...cStyles.th, paddingLeft: "90px" }}>Plan</th>
                  <th style={{ ...cStyles.th, textAlign: 'left', paddingLeft: "30px" }}>Precio Reseller</th>
                  <th style={{ ...cStyles.th, textAlign: 'left', paddingLeft: "40px" }}>%</th>
                  <th style={{ ...cStyles.th, textAlign: 'left' }}>Margen</th>
                  <th style={{ ...cStyles.th, textAlign: 'left', paddingLeft: "18px" }}>Bloques</th>
                  <th style={{ ...cStyles.th, textAlign: 'right' }}>Precio/Día</th>
                  <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen/Día</th>
                  <th style={cStyles.th}></th>
                </tr>
              </thead>
              <tbody>
                {planesConfig.map((p, i) => (
                  <tr key={i}>
                    <td style={cStyles.td}>
                      <input type="text" value={p.plan} disabled={!editing}
                        onChange={e => { const v = [...planesConfig]; v[i] = { ...v[i], plan: e.target.value }; setPlanesConfig(v); }}
                        style={{ ...cStyles.input, width: '200px', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
                    </td>
                    <td style={cStyles.td}>
                      <input type="number" value={p.precioReseller} step="0.000000000001" disabled={!editing}
                        onChange={e => { const v = [...planesConfig]; v[i] = { ...v[i], precioReseller: Number(e.target.value) }; setPlanesConfig(v); }}
                        style={{ ...cStyles.input, width: '120px', textAlign: 'right', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
                    </td>
                    <td style={cStyles.td}>
                      <input type="number" value={p.pct} step="0.01" min="0" max="1" disabled={!editing}
                        onChange={e => { const v = [...planesConfig]; v[i] = { ...v[i], pct: Number(e.target.value) }; setPlanesConfig(v); }}
                        style={{ ...cStyles.input, width: '80px', textAlign: 'center', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
                    </td>
                    <td style={{ ...cStyles.td, textAlign: 'left', color: '#10b981' }}>{fmtMXN(p.precioReseller * p.pct)}</td>
                    <td style={cStyles.td}>
                      <input type="number" value={p.bloques} step="1" min="0" disabled={!editing}
                        onChange={e => { const v = [...planesConfig]; v[i] = { ...v[i], bloques: Number(e.target.value) }; setPlanesConfig(v); }}
                        style={{ ...cStyles.input, width: '50px', textAlign: 'center', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
                    </td>
                    <td style={{ ...cStyles.td, textAlign: 'right', color: '#94a3b8' }}>{fmtMXN(p.precioReseller / 30)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', color: '#94a3b8' }}>{fmtMXN((p.precioReseller * p.pct) / 30)}</td>
                    <td style={cStyles.td}>
                      <button onClick={() => setPlanesConfig(planesConfig.filter((_, idx) => idx !== i))} disabled={!editing}
                        style={{ padding: '2px 6px', backgroundColor: editing ? 'rgba(239,68,68,0.2)' : 'rgba(100,116,139,0.1)', color: editing ? '#ef4444' : '#475569', border: 'none', borderRadius: '4px', cursor: editing ? 'pointer' : 'default', fontSize: '11px' }}>✕</button>
                    </td>
                  </tr>
                ))}
                {editing && (
                  <tr style={{ backgroundColor: 'rgba(34,211,238,0.05)' }}>
                    <td style={cStyles.td}>
                      <input value={newPlan.plan} onChange={e => setNewPlan({ ...newPlan, plan: e.target.value })}
                        placeholder="Nombre del plan" style={{ ...cStyles.input, width: '200px' }} />
                    </td>
                    <td style={cStyles.td}>
                      <input type="number" value={newPlan.precioReseller} onChange={e => setNewPlan({ ...newPlan, precioReseller: e.target.value })}
                        placeholder="0.00" step="0.01" style={{ ...cStyles.input, width: '120px', textAlign: 'right' }} />
                    </td>
                    <td style={cStyles.td}>
                      <input type="number" value={newPlan.pct} onChange={e => setNewPlan({ ...newPlan, pct: Number(e.target.value) })}
                        step="0.01" min="0" max="1" style={{ ...cStyles.input, width: '80px', textAlign: 'center' }} />
                    </td>
                    <td style={{ ...cStyles.td, textAlign: 'right', color: '#94a3b8' }}>
                      {newPlan.precioReseller ? fmtMXN(Number(newPlan.precioReseller) * newPlan.pct) : '-'}
                    </td>
                    <td style={cStyles.td}>
                      <input type="number" value={newPlan.bloques} onChange={e => setNewPlan({ ...newPlan, bloques: Number(e.target.value) })}
                        step="1" min="0" style={{ ...cStyles.input, width: '50px', textAlign: 'center' }} />
                    </td>
                    <td style={{ ...cStyles.td, textAlign: 'right', color: '#94a3b8' }}>
                      {newPlan.precioReseller ? fmtMXN(Number(newPlan.precioReseller) / 30) : '-'}
                    </td>
                    <td style={{ ...cStyles.td, textAlign: 'right', color: '#94a3b8' }}>
                      {newPlan.precioReseller ? fmtMXN((Number(newPlan.precioReseller) * newPlan.pct) / 30) : '-'}
                    </td>
                    <td style={cStyles.td}>
                      <button onClick={() => {
                        if (newPlan.plan && newPlan.precioReseller) {
                          setPlanesConfig([...planesConfig, {
                            plan: newPlan.plan,
                            precioReseller: Number(newPlan.precioReseller),
                            pct: newPlan.pct,
                            margenUbix: Number(newPlan.precioReseller) * newPlan.pct,
                            flujoUbix: Number(newPlan.precioReseller) + Number(newPlan.precioReseller) * newPlan.pct,
                            precioDia: Number(newPlan.precioReseller) / 30,
                            margenDia: (Number(newPlan.precioReseller) * newPlan.pct) / 30,
                            flujoDia: (Number(newPlan.precioReseller) + Number(newPlan.precioReseller) * newPlan.pct) / 30,
                            bloques: newPlan.bloques
                          }]);
                          setNewPlan({ plan: '', precioReseller: '', pct: 0.15, bloques: 1 });
                        }
                      }}
                        style={{ padding: '4px 8px', backgroundColor: '#10b981', color: 'white', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>+</button>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        )}

        {activeSection === 'clientes' && (
          <div>
            <table style={cStyles.table}>
              <thead>
                <tr>
                  <th style={cStyles.th}>Código</th>
                  <th style={cStyles.th}>Nombre</th>
                  <th style={cStyles.th}>Facturación</th>
                  <th style={cStyles.th}></th>
                </tr>
              </thead>
              <tbody>
                {clientesConfig.map((c, i) => (
                  <tr key={i}>
                    <td style={{ ...cStyles.td, fontFamily: 'monospace', color: '#22d3ee' }}>{c.code}</td>
                    <td style={cStyles.td}>{c.name}</td>
                    <td style={cStyles.td}>
                      <select value={c.billing} disabled={!editing}
                        onChange={e => { const v = [...clientesConfig]; v[i] = { ...v[i], billing: e.target.value }; setClientesConfig(v); }}
                        style={{ ...cStyles.select, opacity: editing ? 1 : 0.6, cursor: editing ? 'pointer' : 'default' }}>
                        <option value="ubix">Facturado por Ubix</option>
                        <option value="julieta">Facturado por Julieta</option>
                        <option value="sin_facturar">Sin facturar</option>
                      </select>
                    </td>
                    <td style={cStyles.td}>
                      <button onClick={() => setClientesConfig(clientesConfig.filter((_, idx) => idx !== i))} disabled={!editing}
                        style={{ padding: '2px 6px', backgroundColor: editing ? 'rgba(239,68,68,0.2)' : 'rgba(100,116,139,0.1)', color: editing ? '#ef4444' : '#475569', border: 'none', borderRadius: '4px', cursor: editing ? 'pointer' : 'default', fontSize: '11px' }}>✕</button>
                    </td>
                  </tr>
                ))}
                {editing && (
                  <tr>
                    <td style={cStyles.td}><input value={newClient.code} onChange={e => setNewClient({ ...newClient, code: e.target.value.toUpperCase() })} placeholder="COD" style={{ ...cStyles.input, width: '60px' }} /></td>
                    <td style={cStyles.td}><input value={newClient.name} onChange={e => setNewClient({ ...newClient, name: e.target.value })} placeholder="Nombre" style={cStyles.input} /></td>
                    <td style={cStyles.td}>
                      <select value={newClient.billing} onChange={e => setNewClient({ ...newClient, billing: e.target.value })} style={cStyles.select}>
                        <option value="ubix">Ubix</option>
                        <option value="julieta">Julieta</option>
                        <option value="sin_facturar">Sin facturar</option>
                      </select>
                    </td>
                    <td style={cStyles.td}>
                      <button onClick={() => { if (newClient.code && newClient.name) { setClientesConfig([...clientesConfig, { ...newClient }]); setNewClient({ code: '', name: '', billing: 'ubix' }); } }}
                        style={{ padding: '4px 8px', backgroundColor: '#10b981', color: 'white', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>+</button>
                    </td>
                  </tr>
                )}
              </tbody>
            </table>
          </div>
        )}

        {activeSection === 'recargas' && (
          <div style={{ display: 'grid', gridTemplateColumns: '1fr 1fr', gap: '20px', maxWidth: '500px' }}>
            <div style={cStyles.metricCard}>
              <div style={cStyles.metricLabel}>Margen Recarga Básico/Alta (por bloque)</div>
              <input type="number" value={recargaMargins.basico} step="0.000000000001" disabled={!editing}
                onChange={e => setRecargaMargins({ ...recargaMargins, basico: Number(e.target.value) })}
                style={{ ...cStyles.input, fontSize: '18px', fontWeight: 'bold', marginTop: '8px', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
            </div>
            <div style={cStyles.metricCard}>
              <div style={cStyles.metricLabel}>Margen Recarga Móvil/Global (por bloque)</div>
              <input type="number" value={recargaMargins.global} step="0.000000000001" disabled={!editing}
                onChange={e => setRecargaMargins({ ...recargaMargins, global: Number(e.target.value) })}
                style={{ ...cStyles.input, fontSize: '18px', fontWeight: 'bold', marginTop: '8px', opacity: editing ? 1 : 0.6, cursor: editing ? 'text' : 'default' }} />
            </div>
          </div>
        )}
      </div>
    </div>
  );
}
// Results Tab
function ConcResultsTab({ concResults, concFechaCorte, concFactura, onSave }) {
  const [search, setSearch] = useState('');
  const [filterPlan, setFilterPlan] = useState('');

  if (!concResults) return null;
  const { results, totalUnion, totalSitios, totalMargenRecarga } = concResults;

  const plans = [...new Set(results.map(r => r.plan))].sort();
  const isFromHistorial = concFactura && concFactura.fileName?.startsWith('Historial');
  const totalFacturaStarlink = isFromHistorial
    ? (concFactura.totalFacturaStarlink || null)
    : concFactura
      ? concFactura.rows.reduce((sum, row) => {
          if (isSkipRow(row['Product Description'])) return sum;
          return sum + (Number(row['Sub Total']) || 0);
        }, 0)
      : null;
  const unionUbix = totalFacturaStarlink !== null ? totalFacturaStarlink - totalUnion : null;
  const filtered = results.filter(r => {
    if (search && !r.id.toLowerCase().includes(search.toLowerCase()) && !r.razonSocial.toLowerCase().includes(search.toLowerCase())) return false;
    if (filterPlan && r.plan !== filterPlan) return false;
    return true;
  });

  // Parsear fecha correctamente evitando problemas de timezone
  const [year, month, day] = concFechaCorte.split('-').map(Number);
  const fcDate = new Date(year, month - 1, day);
  const capitalize = (str) => str.charAt(0).toUpperCase() + str.slice(1);
  const mesAnterior = capitalize(new Date(fcDate.getFullYear(), fcDate.getMonth() - 1, 1).toLocaleDateString('es-MX', { month: 'long', year: 'numeric' }));
  const mesCorriente = capitalize(fcDate.toLocaleDateString('es-MX', { month: 'long', year: 'numeric' }));

  const totalMargenMesAnterior = results.reduce((sum, r) => sum + (r.margenMesAnterior || 0), 0);
  const totalMargenMesCorriente = results.reduce((sum, r) => sum + (r.margenMesCorriente || 0), 0);

  const exportExcel = () => {
    if (!concFactura) { alert('No disponible al cargar desde historial'); return; }
    const mesAnteriorNombre = mesAnterior.split(' ')[0]; // Extrae solo el mes (ej: "enero" de "enero de 2025")
    const mesCorrienteNombre = mesCorriente.split(' ')[0]; // Extrae solo el mes (ej: "febrero" de "febrero de 2025")
    
    // Preparar datos con totales al inicio
    const totalesData = [
      { 'Métrica': 'Total Union', 'Valor': totalUnion },
      { 'Métrica': 'Número de Sitios', 'Valor': totalSitios },
      { 'Métrica': 'Total Recargas', 'Valor': results.reduce((s, r) => s + r.recargas, 0) },
      { 'Métrica': 'Margen Recargas', 'Valor': totalMargenRecarga },
      { 'Métrica': `Margen ${mesAnteriorNombre}`, 'Valor': totalMargenMesAnterior },
      { 'Métrica': `Margen ${mesCorrienteNombre}`, 'Valor': totalMargenMesCorriente },
      { 'Métrica': 'Union Ubix', 'Valor': unionUbix },
      {}, // Fila vacía
    ];
    
    const data = results.map(r => ({
      'ID': r.id, 
      'KIT': r.kit, 
      'Contrato': r.proyecto, 
      'Plan': r.plan,
      'Fecha Instalación': r.fechaInstalacion, 
      'Fecha Instalación Julieta': r.fechaInstalacionJulieta,
      'Bloques Necesarios': r.bloquesNecesarios,
      'Bloques Facturados': r.bloquesFacturados, 
      'Recargas': r.recargas,
      'Margen Recarga': r.margenRecarga,
      [`Union ${mesAnteriorNombre}`]: r.unionMesAnterior, 
      [`Margen ${mesAnteriorNombre}`]: r.margenMesAnterior,
      [`Union ${mesCorrienteNombre}`]: r.unionMesCorriente,
      [`Margen ${mesCorrienteNombre}`]: r.margenMesCorriente,
    }));
    
    const wb = XLSX.utils.book_new();
    const wsTotales = XLSX.utils.json_to_sheet(totalesData);
    const wsData = XLSX.utils.json_to_sheet(data);
    
    // Combinar totales y datos
    XLSX.utils.sheet_add_json(wsTotales, data, { origin: -1, skipHeader: false });
    wsTotales['!cols'] = [{ wch: 25 }, { wch: 16 }, { wch: 12 }, { wch: 30 }, { wch: 14 }, { wch: 22 }, { wch: 12 }, { wch: 12 }, { wch: 8 }, { wch: 14 }, { wch: 16 }, { wch: 16 }, { wch: 16 }, { wch: 16 }];
    
    // Aplicar formato de moneda a columnas específicas
    const range = XLSX.utils.decode_range(wsTotales['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) {
      // Columna B (Valor) en totales - filas 0-6
      if (R <= 6) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: 1 });
        if (wsTotales[cellAddress] && typeof wsTotales[cellAddress].v === 'number' && R !== 1 && R !== 2) {
          wsTotales[cellAddress].z = '$#,##0.00';
        }
      }
      // Columnas monetarias en datos (después de fila 8)
      if (R > 8) {
        // Margen Recarga (columna 9), Union mes anterior (10), Margen mes anterior (11), Union mes corriente (12), Margen mes corriente (13)
        [9, 10, 11, 12, 13].forEach(col => {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: col });
          if (wsTotales[cellAddress] && typeof wsTotales[cellAddress].v === 'number') {
            wsTotales[cellAddress].z = '$#,##0.00';
          }
        });
      }
    }
    
    XLSX.utils.book_append_sheet(wb, wsTotales, 'Conciliacion');
    XLSX.writeFile(wb, `Conciliacion_${concFechaCorte}.xlsx`);
  };

  return (
    <div style={cStyles.card}>
      <div style={cStyles.header}>
      <div style={{ display: 'flex', alignItems: 'center', marginBottom: '12px' }}>
  <h2 style={cStyles.title}>📊 Resultado de Conciliación</h2>

  <div style={{ marginLeft: 'auto', display: 'flex', gap: '8px' }}>
    <button onClick={exportExcel} style={{ ...cStyles.btn, ...cStyles.btnSuccess }}>
      📥 Exportar Excel
    </button>

    {onSave && (
      <button onClick={onSave} style={{ ...cStyles.btn, ...cStyles.btnPrimary }}>
        💾 Guardar
      </button>
    )}
  </div>
</div>
        <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(180px, 1fr))', gap: '12px', marginBottom: '16px' }}>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Total Union</div><div style={{ ...cStyles.metricValue, color: '#22d3ee' }}>{fmtMXN(totalUnion)}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Número de Sitios</div><div style={cStyles.metricValue}>{totalSitios}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Total Recargas</div><div style={cStyles.metricValue}>{results.reduce((s, r) => s + r.recargas, 0)}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Margen Recargas</div><div style={{ ...cStyles.metricValue, color: '#10b981' }}>{fmtMXN(totalMargenRecarga)}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Margen {mesAnterior.split(' ')[0]}</div><div style={{ ...cStyles.metricValue, color: '#10b981' }}>{fmtMXN(totalMargenMesAnterior)}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Margen {mesCorriente.split(' ')[0]}</div><div style={{ ...cStyles.metricValue, color: '#10b981' }}>{fmtMXN(totalMargenMesCorriente)}</div></div>
          <div style={cStyles.metricCard}><div style={cStyles.metricLabel}>Union Ubix</div><div style={{ ...cStyles.metricValue, color: '#3b82f6' }}>{unionUbix !== null ? fmtMXN(unionUbix) : '-'}</div></div>
        </div>
        <div style={{ display: 'flex', gap: '12px', flexWrap: 'wrap' }}>
          <input type="text" placeholder="🔍 Buscar ID, cliente..." value={search} onChange={e => setSearch(e.target.value)} style={{ ...cStyles.input, width: '200px' }} />
          <select value={filterPlan} onChange={e => setFilterPlan(e.target.value)} style={cStyles.select}>
            <option value="">Todos los planes</option>
            {plans.map(p => <option key={p} value={p}>{p}</option>)}
          </select>
        </div>
      </div>
      <div style={{ overflowX: 'auto', maxHeight: '500px', overflowY: 'auto' }}>
        <table style={cStyles.table}>
          <thead>
            <tr>
              <th style={cStyles.th}>ID</th>
              <th style={cStyles.th}>KIT</th>
              <th style={cStyles.th}>Plan</th>
              <th style={cStyles.th}>Fecha Inst.</th>
              <th style={cStyles.th}>Fecha Inst. Jul.</th>
              <th style={{ ...cStyles.th, textAlign: 'center' }}>Bloq. Nec.</th>
              <th style={{ ...cStyles.th, textAlign: 'center' }}>Bloq. Fact.</th>
              <th style={{ ...cStyles.th, textAlign: 'center' }}>Recargas</th>
              <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen Rec.</th>
              <th style={{ ...cStyles.th, textAlign: 'right' }}>Union Ant.</th>
              <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen Ant.</th>
              <th style={{ ...cStyles.th, textAlign: 'right' }}>Union Corr.</th>
              <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen Corr.</th>
            </tr>
          </thead>
          <tbody>
            {filtered.map((r, i) => (
              <tr key={i} style={{ backgroundColor: i % 2 === 0 ? 'transparent' : 'rgba(15,23,42,0.5)' }}>
                <td style={{ ...cStyles.td, fontFamily: 'monospace', color: '#22d3ee', whiteSpace: 'nowrap' }}>{r.id}</td>
                <td style={{ ...cStyles.td, fontFamily: 'monospace', fontSize: '11px' }}>{r.kit}</td>
                <td style={{ ...cStyles.td, fontSize: '11px', whiteSpace: 'nowrap' }}>{r.plan}</td>
                <td style={{ ...cStyles.td, whiteSpace: 'nowrap' }}>{r.fechaInstalacion ? (r.fechaInstalacion instanceof Date ? r.fechaInstalacion : new Date(r.fechaInstalacion + 'T12:00:00')).toLocaleDateString('es-MX') : '-'}</td>
                <td style={{ ...cStyles.td, whiteSpace: 'nowrap', color: r.fechaInstalacionJulieta ? '#22d3ee' : '#64748b' }}>{r.fechaInstalacionJulieta ? (r.fechaInstalacionJulieta instanceof Date ? r.fechaInstalacionJulieta : new Date(r.fechaInstalacionJulieta + 'T12:00:00')).toLocaleDateString('es-MX') : '-'}</td>
                <td style={{ ...cStyles.td, textAlign: 'center' }}>{r.bloquesNecesarios}</td>
                <td style={{ ...cStyles.td, textAlign: 'center', color: r.bloquesFacturados < r.bloquesNecesarios ? '#ef4444' : '#e2e8f0' }}>{r.bloquesFacturados}</td>
                <td style={{ ...cStyles.td, textAlign: 'center', color: r.recargas > 0 ? '#f59e0b' : '#e2e8f0' }}>{r.recargas}</td>
                <td style={{ ...cStyles.td, textAlign: 'right', color: r.margenRecarga > 0 ? '#10b981' : '#64748b' }}>{fmtMXN(r.margenRecarga)}</td>
                <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(r.unionMesAnterior)}</td>
                <td style={{ ...cStyles.td, textAlign: 'right', color: '#10b981' }}>{fmtMXN(r.margenMesAnterior)}</td>
                <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(r.unionMesCorriente)}</td>
                <td style={{ ...cStyles.td, textAlign: 'right', color: '#10b981' }}>{fmtMXN(r.margenMesCorriente)}</td>
              </tr>
            ))}
          </tbody>
        </table>
      </div>
      <div style={{ padding: '12px 20px', borderTop: '1px solid #334155', color: '#64748b', fontSize: '13px' }}>
        Mostrando {filtered.length} de {results.length} sitios
      </div>
    </div>
  );
}

// Reporte Final Tab
function ConcReporteTab({ classifiedData, concFechaCorte, concResults, planesConfig }) {
  const [viewMode, setViewMode] = useState('summary');
  const [searchDetail, setSearchDetail] = useState('');
  const [filterBilling, setFilterBilling] = useState('');
  const [filterPlan, setFilterPlan] = useState('');

  if (!classifiedData) return null;
  const { classified, totals } = classifiedData;

  // Parsear fecha correctamente evitando problemas de timezone
  const [year, month, day] = concFechaCorte.split('-').map(Number);
  const fcDate = new Date(year, month - 1, day);
  const capitalize = (str) => str.charAt(0).toUpperCase() + str.slice(1);
  const mesAnteriorLabel = capitalize(new Date(fcDate.getFullYear(), fcDate.getMonth() - 1, 1).toLocaleDateString('es-MX', { month: 'long' }));
  const mesCorrienteLabel = capitalize(fcDate.toLocaleDateString('es-MX', { month: 'long' }));

  const totalUnionUbix = totals.unionUbixAnt + totals.unionUbixCorr;
  const totalUnionJulieta = totals.unionJulietaAnt + totals.unionJulietaCorr;
  const totalUnionSF = totals.unionSinFacturarAnt + totals.unionSinFacturarCorr;
  const totalMargenUbix = totals.margenUbixAnt + totals.margenUbixCorr;
  const totalMargenJulieta = totals.margenJulietaAnt + totals.margenJulietaCorr;
  const totalMargenSF = totals.margenSinFacturarAnt + totals.margenSinFacturarCorr;
  const grandTotalUnion = totalUnionUbix + totalUnionJulieta + totalUnionSF;
  const grandTotalMargen = totalMargenUbix + totalMargenJulieta + totalMargenSF;

  const plans = [...new Set(classified.map(r => r.plan))].sort();
  const filteredDetail = classified.filter(r => {
    if (searchDetail && !r.id.toLowerCase().includes(searchDetail.toLowerCase()) && 
        !r.clientName.toLowerCase().includes(searchDetail.toLowerCase()) &&
        !r.proyecto.toLowerCase().includes(searchDetail.toLowerCase())) return false;
    if (filterBilling && r.billing !== filterBilling) return false;
    if (filterPlan && r.plan !== filterPlan) return false;
    return true;
  });

  const exportExcel = () => {
    // Preparar totales al inicio
    const totalesData = [
      { 'Métrica': 'Total Union', 'Valor': grandTotalUnion },
      { 'Métrica': 'Total Margen', 'Valor': grandTotalMargen },
      { 'Métrica': 'Sitios', 'Valor': classified.length },
      { 'Métrica': 'Margen Recargas', 'Valor': totals.totalMargenRecarga },
      {}, // Fila vacía
      { 'Tipo de Facturación': 'Facturado por UBIX', [`Union ${mesAnteriorLabel}`]: totals.unionUbixAnt, [`Union ${mesCorrienteLabel}`]: totals.unionUbixCorr, 'Total Union': totalUnionUbix, [`Margen ${mesAnteriorLabel}`]: totals.margenUbixAnt, [`Margen ${mesCorrienteLabel}`]: totals.margenUbixCorr, 'Total Margen': totalMargenUbix },
      { 'Tipo de Facturación': 'Sin Facturar', [`Union ${mesAnteriorLabel}`]: totals.unionSinFacturarAnt, [`Union ${mesCorrienteLabel}`]: totals.unionSinFacturarCorr, 'Total Union': totalUnionSF, [`Margen ${mesAnteriorLabel}`]: totals.margenSinFacturarAnt, [`Margen ${mesCorrienteLabel}`]: totals.margenSinFacturarCorr, 'Total Margen': totalMargenSF },
      { 'Tipo de Facturación': 'Facturado por Julieta', [`Union ${mesAnteriorLabel}`]: totals.unionJulietaAnt, [`Union ${mesCorrienteLabel}`]: totals.unionJulietaCorr, 'Total Union': totalUnionJulieta, [`Margen ${mesAnteriorLabel}`]: totals.margenJulietaAnt, [`Margen ${mesCorrienteLabel}`]: totals.margenJulietaCorr, 'Total Margen': totalMargenJulieta },
      { 'Tipo de Facturación': 'TOTAL', [`Union ${mesAnteriorLabel}`]: totals.unionUbixAnt + totals.unionSinFacturarAnt + totals.unionJulietaAnt, [`Union ${mesCorrienteLabel}`]: totals.unionUbixCorr + totals.unionSinFacturarCorr + totals.unionJulietaCorr, 'Total Union': grandTotalUnion, [`Margen ${mesAnteriorLabel}`]: totals.margenUbixAnt + totals.margenSinFacturarAnt + totals.margenJulietaAnt, [`Margen ${mesCorrienteLabel}`]: totals.margenUbixCorr + totals.margenSinFacturarCorr + totals.margenJulietaCorr, 'Total Margen': grandTotalMargen },
      {}, // Fila vacía
    ];
    
    const data = classified.map(r => ({
      'ID': r.id, 
      'KIT': r.kit, 
      'Contrato': r.proyecto, 
      'Plan': r.plan,
      'Fecha Instalación': r.fechaInstalacion,
      'Fecha Instalación Julieta': r.fechaInstalacionJulieta,
      'Bloques Necesarios': r.bloquesNecesarios,
      'Bloques Facturados': r.bloquesFacturados, 
      'Recargas': r.recargas,
      'Margen Recarga': r.margenRecarga,
      [`Union ${mesAnteriorLabel}`]: r.unionMesAnterior, 
      [`Union ${mesCorrienteLabel}`]: r.unionMesCorriente,
      'Cliente': r.clientName, 
      'Facturación': r.billing === 'ubix' ? 'Ubix' : r.billing === 'julieta' ? 'Julieta' : 'Sin facturar',
      [`Union F. UBIX (${mesAnteriorLabel})`]: r.unionUbixAnt,
      [`Union Sin Fact. (${mesAnteriorLabel})`]: r.unionSinFacturarAnt,
      [`Union F. Julieta (${mesAnteriorLabel})`]: r.unionJulietaAnt,
      [`Margen F. UBIX (${mesAnteriorLabel})`]: r.margenUbixAnt,
      [`Margen Sin Fact. (${mesAnteriorLabel})`]: r.margenSinFacturarAnt,
      [`Margen F. Julieta (${mesAnteriorLabel})`]: r.margenJulietaAnt,
      [`Union F. UBIX (${mesCorrienteLabel})`]: r.unionUbixCorr,
      [`Union Sin Fact. (${mesCorrienteLabel})`]: r.unionSinFacturarCorr,
      [`Union F. Julieta (${mesCorrienteLabel})`]: r.unionJulietaCorr,
      [`Margen F. UBIX (${mesCorrienteLabel})`]: r.margenUbixCorr,
      [`Margen Sin Fact. (${mesCorrienteLabel})`]: r.margenSinFacturarCorr,
      [`Margen F. Julieta (${mesCorrienteLabel})`]: r.margenJulietaCorr,
    }));
    
    const wb = XLSX.utils.book_new();
    const wsTotales = XLSX.utils.json_to_sheet(totalesData);
    
    // Combinar totales y datos
    XLSX.utils.sheet_add_json(wsTotales, data, { origin: -1, skipHeader: false });
    
    // Aplicar formato de moneda a columnas específicas
    const range = XLSX.utils.decode_range(wsTotales['!ref']);
    for (let R = range.s.r; R <= range.e.r; ++R) {
      // Columna B (Valor) en primeros totales - filas 0-3
      if (R <= 3) {
        const cellAddress = XLSX.utils.encode_cell({ r: R, c: 1 });
        if (wsTotales[cellAddress] && typeof wsTotales[cellAddress].v === 'number' && R !== 2) {
          wsTotales[cellAddress].z = '$#,##0.00';
        }
      }
      // Tabla de desglose por tipo de facturación - filas 5-8
      if (R >= 5 && R <= 8) {
        // Columnas 1-6 (todas son monetarias excepto la 0 que es texto)
        for (let C = 1; C <= 6; C++) {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: C });
          if (wsTotales[cellAddress] && typeof wsTotales[cellAddress].v === 'number') {
            wsTotales[cellAddress].z = '$#,##0.00';
          }
        }
      }
      // Datos detallados (después de fila 10)
      if (R > 10) {
        // Columnas monetarias: 9 (Margen Recarga), 10-11 (Union/Union), 14+ (todas las Union F. y Margen F.)
        const moneyCols = [9, 10, 11, 14, 15, 16, 17, 18, 19, 20, 21, 22, 23, 24, 25];
        moneyCols.forEach(col => {
          const cellAddress = XLSX.utils.encode_cell({ r: R, c: col });
          if (wsTotales[cellAddress] && typeof wsTotales[cellAddress].v === 'number') {
            wsTotales[cellAddress].z = '$#,##0.00';
          }
        });
      }
    }
    
    XLSX.utils.book_append_sheet(wb, wsTotales, `Reporte ${mesCorrienteLabel}`);
    XLSX.writeFile(wb, `Reporte_Final_${concFechaCorte}.xlsx`);
  };

  return (
    <div style={cStyles.card}>
      <div style={cStyles.header}>
        <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '12px' }}>
          <h2 style={cStyles.title}>📈 Reporte Final - Conciliación {mesCorrienteLabel}</h2>
          <button onClick={exportExcel} style={{ ...cStyles.btn, ...cStyles.btnSuccess }}>📥 Exportar Excel</button>
        </div>
        <div style={{ display: 'flex', gap: '8px' }}>
          {['summary', 'detail'].map(m => (
            <button key={m} onClick={() => setViewMode(m)}
              style={{ padding: '8px 16px', borderRadius: '8px', border: 'none', cursor: 'pointer', fontSize: '13px', fontWeight: '500',
                backgroundColor: viewMode === m ? '#22d3ee' : '#334155', color: viewMode === m ? '#0f172a' : '#94a3b8' }}>
              {m === 'summary' ? '📊 Resumen' : '📋 Detalle'}
            </button>
          ))}
        </div>
      </div>

      <div style={cStyles.content}>
        {viewMode === 'summary' && (
          <div>
            {/* Top metrics */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginBottom: '24px' }}>
              <div style={{ ...cStyles.metricCard, border: '2px solid #22d3ee' }}>
                <div style={cStyles.metricLabel}>Total Union</div>
                <div style={{ ...cStyles.metricValue, color: '#22d3ee' }}>{fmtMXN(grandTotalUnion)}</div>
              </div>
              <div style={cStyles.metricCard}>
                <div style={cStyles.metricLabel}>Total Margen</div>
                <div style={{ ...cStyles.metricValue, color: '#10b981' }}>{fmtMXN(grandTotalMargen)}</div>
              </div>
              <div style={cStyles.metricCard}>
                <div style={cStyles.metricLabel}>Sitios</div>
                <div style={cStyles.metricValue}>{classified.length}</div>
              </div>
              <div style={cStyles.metricCard}>
                <div style={cStyles.metricLabel}>Margen Recargas</div>
                <div style={{ ...cStyles.metricValue, color: '#f59e0b' }}>{fmtMXN(totals.totalMargenRecarga)}</div>
              </div>
            </div>

            {/* Breakdown by billing type */}
            <div style={{ backgroundColor: '#0f172a', borderRadius: '8px', padding: '20px', marginBottom: '24px' }}>
              <h3 style={{ color: 'white', fontSize: '16px', marginBottom: '16px' }}>Desglose por Tipo de Facturación</h3>
              <table style={cStyles.table}>
                <thead>
                  <tr>
                    <th style={cStyles.th}>Tipo</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Union {mesAnteriorLabel}</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Union {mesCorrienteLabel}</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Total Union</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen {mesAnteriorLabel}</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Margen {mesCorrienteLabel}</th>
                    <th style={{ ...cStyles.th, textAlign: 'right' }}>Total Margen</th>
                  </tr>
                </thead>
                <tbody>
                  <tr>
                    <td style={{ ...cStyles.td, fontWeight: '600', color: '#3b82f6' }}>Facturado por UBIX</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionUbixAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionUbixCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#3b82f6' }}>{fmtMXN(totalUnionUbix)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenUbixAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenUbixCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#3b82f6' }}>{fmtMXN(totalMargenUbix)}</td>
                  </tr>
                  <tr>
                    <td style={{ ...cStyles.td, fontWeight: '600', color: '#f59e0b' }}>Sin Facturar</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionSinFacturarAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionSinFacturarCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#f59e0b' }}>{fmtMXN(totalUnionSF)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenSinFacturarAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenSinFacturarCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#f59e0b' }}>{fmtMXN(totalMargenSF)}</td>
                  </tr>
                  <tr>
                    <td style={{ ...cStyles.td, fontWeight: '600', color: '#a855f7' }}>Facturado por Julieta</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionJulietaAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.unionJulietaCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#a855f7' }}>{fmtMXN(totalUnionJulieta)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenJulietaAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right' }}>{fmtMXN(totals.margenJulietaCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '600', color: '#a855f7' }}>{fmtMXN(totalMargenJulieta)}</td>
                  </tr>
                  <tr style={{ backgroundColor: 'rgba(34,211,238,0.1)' }}>
                    <td style={{ ...cStyles.td, fontWeight: '700', color: '#22d3ee' }}>TOTAL</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700' }}>{fmtMXN(totals.unionUbixAnt + totals.unionSinFacturarAnt + totals.unionJulietaAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700' }}>{fmtMXN(totals.unionUbixCorr + totals.unionSinFacturarCorr + totals.unionJulietaCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700', color: '#22d3ee', fontSize: '14px' }}>{fmtMXN(grandTotalUnion)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700' }}>{fmtMXN(totals.margenUbixAnt + totals.margenSinFacturarAnt + totals.margenJulietaAnt)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700' }}>{fmtMXN(totals.margenUbixCorr + totals.margenSinFacturarCorr + totals.margenJulietaCorr)}</td>
                    <td style={{ ...cStyles.td, textAlign: 'right', fontWeight: '700', color: '#10b981', fontSize: '14px' }}>{fmtMXN(grandTotalMargen)}</td>
                  </tr>
                </tbody>
              </table>
            </div>

            {/* Union breakdown cards */}
            <div style={{ display: 'grid', gridTemplateColumns: 'repeat(3, 1fr)', gap: '16px' }}>
              <div style={{ ...cStyles.metricCard, borderLeft: '4px solid #3b82f6' }}>
                <div style={{ fontSize: '11px', color: '#94a3b8', marginBottom: '4px' }}>Union Facturada UBIX</div>
                <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#3b82f6' }}>{fmtMXN(totalUnionUbix)}</div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '4px' }}>Subtotal Facturación Ubix</div>
              </div>
              <div style={{ ...cStyles.metricCard, borderLeft: '4px solid #f59e0b' }}>
                <div style={{ fontSize: '11px', color: '#94a3b8', marginBottom: '4px' }}>Union Sin Facturar</div>
                <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#f59e0b' }}>{fmtMXN(totalUnionSF)}</div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '4px' }}>Pendiente de facturar</div>
              </div>
              <div style={{ ...cStyles.metricCard, borderLeft: '4px solid #a855f7' }}>
                <div style={{ fontSize: '11px', color: '#94a3b8', marginBottom: '4px' }}>Union Facturada Julieta</div>
                <div style={{ fontSize: '20px', fontWeight: 'bold', color: '#a855f7' }}>{fmtMXN(totalUnionJulieta)}</div>
                <div style={{ fontSize: '11px', color: '#64748b', marginTop: '4px' }}>Total a pagar por Julieta</div>
              </div>
            </div>
          </div>
        )}

        {viewMode === 'detail' && (
          <div>
            {/* Filtros */}
            <div style={{ display: 'flex', gap: '12px', marginBottom: '20px', flexWrap: 'wrap' }}>
              <input 
                type="text" 
                placeholder="🔍 Buscar ID, cliente, contrato..." 
                value={searchDetail} 
                onChange={e => setSearchDetail(e.target.value)} 
                style={{ padding: '8px 12px', borderRadius: '8px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '14px', width: '250px', outline: 'none' }} 
              />
              <select 
                value={filterBilling} 
                onChange={e => setFilterBilling(e.target.value)} 
                style={{ padding: '8px 12px', borderRadius: '8px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '14px', outline: 'none', cursor: 'pointer' }}>
                <option value="">Todos los tipos</option>
                <option value="ubix">Facturado por Ubix</option>
                <option value="sin_facturar">Sin Facturar</option>
                <option value="julieta">Facturado por Julieta</option>
              </select>
              <select 
                value={filterPlan} 
                onChange={e => setFilterPlan(e.target.value)} 
                style={{ padding: '8px 12px', borderRadius: '8px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '14px', outline: 'none', cursor: 'pointer' }}>
                <option value="">Todos los planes</option>
                {plans.map(p => <option key={p} value={p}>{p}</option>)}
              </select>
              {(searchDetail || filterBilling || filterPlan) && (
                <button 
                  onClick={() => { setSearchDetail(''); setFilterBilling(''); setFilterPlan(''); }}
                  style={{ padding: '8px 16px', backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '8px', cursor: 'pointer', fontSize: '13px' }}>
                  ✕ Limpiar filtros
                </button>
              )}
            </div>
            
            <div style={{ overflowX: 'auto', maxHeight: '600px', overflowY: 'auto' }}>
            <table style={cStyles.table}>
              <thead>
                <tr>
                  <th style={cStyles.th} rowSpan={2}>ID</th>
                  <th style={cStyles.th} rowSpan={2}>Contrato</th>
                  <th style={cStyles.th} rowSpan={2}>Plan</th>
                  <th style={cStyles.th} rowSpan={2}>Cliente</th>
                  <th style={cStyles.th} rowSpan={2}>Facturación</th>
                  <th style={{ ...cStyles.th, textAlign: 'center', backgroundColor: '#1e293b', color: '#22d3ee' }} colSpan={3}>Mes Anterior</th>
                  <th style={{ ...cStyles.th, textAlign: 'center', backgroundColor: '#1e293b', color: '#22d3ee' }} colSpan={3}>Mes Corriente</th>
                  <th style={cStyles.th} rowSpan={2}>Rec.</th>
                  <th style={{ ...cStyles.th, textAlign: 'right' }} rowSpan={2}>Mg. Rec.</th>
                </tr>
                <tr>
                  <th style={{ ...cStyles.th, textAlign: 'right', fontSize: '11px' }}>Union</th>
                  <th style={{ ...cStyles.th, textAlign: 'right', fontSize: '11px' }}>Margen</th>
                  <th style={{ ...cStyles.th, textAlign: 'center', fontSize: '11px' }}>Clasificación</th>
                  <th style={{ ...cStyles.th, textAlign: 'right', fontSize: '11px' }}>Union</th>
                  <th style={{ ...cStyles.th, textAlign: 'right', fontSize: '11px' }}>Margen</th>
                  <th style={{ ...cStyles.th, textAlign: 'center', fontSize: '11px' }}>Clasificación</th>
                </tr>
              </thead>
              <tbody>
                {filteredDetail.map((r, i) => {
                  // Determinar clasificación mes anterior
                  let clasMesAnt = '-';
                  if (r.unionUbixAnt > 0) clasMesAnt = 'Ubix';
                  else if (r.unionJulietaAnt > 0) clasMesAnt = 'Julieta';
                  else if (r.unionSinFacturarAnt > 0) clasMesAnt = 'Sin Fact.';
                  
                  // Determinar clasificación mes corriente
                  let clasMesCorr = '-';
                  if (r.unionUbixCorr > 0) clasMesCorr = 'Ubix';
                  else if (r.unionJulietaCorr > 0) clasMesCorr = 'Julieta';
                  else if (r.unionSinFacturarCorr > 0) clasMesCorr = 'Sin Fact.';
                  
                  return (
                    <tr key={i} style={{ backgroundColor: i % 2 === 0 ? 'transparent' : 'rgba(15,23,42,0.5)' }}>
                      <td style={{ ...cStyles.td, fontFamily: 'monospace', color: '#22d3ee', whiteSpace: 'nowrap', fontSize: '11px' }}>{r.id}</td>
                      <td style={{ ...cStyles.td, fontFamily: 'monospace', fontSize: '11px' }}>{r.proyecto}</td>
                      <td style={{ ...cStyles.td, fontSize: '11px', whiteSpace: 'nowrap' }}>{r.plan}</td>
                      <td style={{ ...cStyles.td, fontSize: '11px' }}>{r.clientName}</td>
                      <td style={cStyles.td}>
                        <span style={{
                          padding: '2px 6px', borderRadius: '4px', fontSize: '10px', fontWeight: '500',
                          backgroundColor: r.billing === 'ubix' ? 'rgba(59,130,246,0.2)' : r.billing === 'julieta' ? 'rgba(168,85,247,0.2)' : 'rgba(245,158,11,0.2)',
                          color: r.billing === 'ubix' ? '#3b82f6' : r.billing === 'julieta' ? '#a855f7' : '#f59e0b',
                        }}>{r.billing === 'ubix' ? 'Ubix' : r.billing === 'julieta' ? 'Julieta' : 'Sin fact.'}</span>
                      </td>
                      <td style={{ ...cStyles.td, textAlign: 'right', fontSize: '11px' }}>{fmtMXN(r.unionMesAnterior)}</td>
                      <td style={{ ...cStyles.td, textAlign: 'right', fontSize: '11px', color: '#10b981' }}>{fmtMXN(r.margenMesAnterior)}</td>
                      <td style={{ ...cStyles.td, textAlign: 'center', fontSize: '10px' }}>
                        <span style={{
                          padding: '2px 6px', borderRadius: '4px', fontWeight: '500',
                          backgroundColor: clasMesAnt === 'Ubix' ? 'rgba(59,130,246,0.2)' : clasMesAnt === 'Julieta' ? 'rgba(168,85,247,0.2)' : clasMesAnt === 'Sin Fact.' ? 'rgba(245,158,11,0.2)' : 'transparent',
                          color: clasMesAnt === 'Ubix' ? '#3b82f6' : clasMesAnt === 'Julieta' ? '#a855f7' : clasMesAnt === 'Sin Fact.' ? '#f59e0b' : '#64748b',
                        }}>{clasMesAnt}</span>
                      </td>
                      <td style={{ ...cStyles.td, textAlign: 'right', fontSize: '11px' }}>{fmtMXN(r.unionMesCorriente)}</td>
                      <td style={{ ...cStyles.td, textAlign: 'right', fontSize: '11px', color: '#10b981' }}>{fmtMXN(r.margenMesCorriente)}</td>
                      <td style={{ ...cStyles.td, textAlign: 'center', fontSize: '10px' }}>
                        <span style={{
                          padding: '2px 6px', borderRadius: '4px', fontWeight: '500',
                          backgroundColor: clasMesCorr === 'Ubix' ? 'rgba(59,130,246,0.2)' : clasMesCorr === 'Julieta' ? 'rgba(168,85,247,0.2)' : clasMesCorr === 'Sin Fact.' ? 'rgba(245,158,11,0.2)' : 'transparent',
                          color: clasMesCorr === 'Ubix' ? '#3b82f6' : clasMesCorr === 'Julieta' ? '#a855f7' : clasMesCorr === 'Sin Fact.' ? '#f59e0b' : '#64748b',
                        }}>{clasMesCorr}</span>
                      </td>
                      <td style={{ ...cStyles.td, textAlign: 'center' }}>{r.recargas}</td>
                      <td style={{ ...cStyles.td, textAlign: 'right', fontSize: '11px', color: r.margenRecarga > 0 ? '#10b981' : '#64748b' }}>{fmtMXN(r.margenRecarga)}</td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
          <div style={{ padding: '12px 20px', borderTop: '1px solid #334155', color: '#64748b', fontSize: '13px' }}>
            Mostrando {filteredDetail.length} de {classified.length} sitios
          </div>
          </div>
        )}
      </div>
    </div>
  );
}

// =============================================
// EXISTING COMPONENTS (UNCHANGED)
// =============================================

// Executive Projection Tab Component
function ExecutiveProjectionTab({ comparison, editedData, reportDate, exchangeRate, formatCurrency }) {
  const allClients = React.useMemo(() => {
    return [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged];
  }, [comparison]);

  const getClientValue = (client, field) => {
    const edited = editedData[client.ID];
    if (edited && edited[field] !== undefined) return edited[field];
    return client[field];
  };

  const normalizeDateToLocal = (dateInput) => {
    if (!dateInput) return null;
    try {
      let d;
      if (dateInput instanceof Date) {
        d = dateInput;
      } else if (typeof dateInput === 'string') {
        if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
          const [year, month, day] = dateInput.split('-').map(Number);
          d = new Date(year, month - 1, day);
        } else {
          d = new Date(dateInput);
        }
      } else {
        return null;
      }
      if (isNaN(d.getTime())) return null;
      return new Date(d.getFullYear(), d.getMonth(), d.getDate());
    } catch {
      return null;
    }
  };

  const calculateFinVigencia = (client) => {
    const inicioVigencia = getClientValue(client, 'Inicio de vigencia');
    const mesesContratados = getClientValue(client, 'Meses contratados');
    if (!inicioVigencia || !mesesContratados || mesesContratados === 0) return null;
    
    const startDate = normalizeDateToLocal(inicioVigencia);
    if (!startDate) return null;
    
    const endDate = new Date(startDate);
    endDate.setMonth(endDate.getMonth() + Number(mesesContratados));
    return endDate;
  };

  const generateProjections = React.useMemo(() => {
    const referenceDate = normalizeDateToLocal(reportDate);
    if (!referenceDate) return [];
    
    const startYear = referenceDate.getFullYear();
    const startMonth = referenceDate.getMonth();
    const projections = [];
    
    for (let yearOffset = 0; yearOffset < 3; yearOffset++) {
      const year = startYear + yearOffset;
      const yearData = { year, months: [] };
      const monthStart = yearOffset === 0 ? startMonth : 0;
      
      for (let month = monthStart; month <= 11; month++) {
        const monthDate = new Date(year, month, 1);
        const monthEndDate = new Date(year, month + 1, 0);
        const monthStats = { 
          month, 
          year, 
          monthName: monthDate.toLocaleDateString('es-MX', { month: 'long', year: 'numeric' }), 
          mxn: { vigentes: 0, vencidos: 0, sitiosVigentes: 0, sitiosVencidos: 0 }, 
          usd: { vigentes: 0, vencidos: 0, sitiosVigentes: 0, sitiosVencidos: 0 } 
        };
        
        allClients.forEach(client => {
          const precio = Number(getClientValue(client, 'Precio')) || 0;
          const currency = precio < 1000 ? 'usd' : 'mxn';
          const finVigencia = calculateFinVigencia(client);
          
          let estatus = 'Sin contrato';
          if (finVigencia) { 
            estatus = finVigencia > monthEndDate ? 'Vigente' : 'Vencido'; 
          }
          
          if (estatus === 'Vigente') { 
            monthStats[currency].vigentes += precio; 
            monthStats[currency].sitiosVigentes += 1; 
          } else if (estatus === 'Vencido') { 
            if (finVigencia >= referenceDate) { 
              monthStats[currency].vencidos += precio; 
              monthStats[currency].sitiosVencidos += 1; 
            } 
          } else { 
            monthStats[currency].vencidos += precio; 
            monthStats[currency].sitiosVencidos += 1; 
          }
        });
        
        yearData.months.push(monthStats);
      }
      projections.push(yearData);
    }
    return projections;
  }, [allClients, reportDate, editedData]);

  const styles = { container: { backgroundColor: '#1e293b', borderRadius: '12px', overflow: 'hidden' }, header: { padding: '20px', borderBottom: '1px solid #334155' }, title: { color: 'white', fontSize: '20px', fontWeight: '600', marginBottom: '8px' }, subtitle: { color: '#94a3b8', fontSize: '14px' }, content: { padding: '20px' }, yearSection: { marginBottom: '32px' }, yearTitle: { fontSize: '18px', fontWeight: '600', color: '#22d3ee', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }, tableContainer: { overflowX: 'auto', backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px' }, table: { width: '100%', borderCollapse: 'collapse', fontSize: '12px' }, th: { textAlign: 'left', padding: '10px 8px', color: '#94a3b8', fontWeight: '500', borderBottom: '2px solid #334155', whiteSpace: 'nowrap', position: 'sticky', top: 0, backgroundColor: '#0f172a' }, thCenter: { textAlign: 'center' }, td: { padding: '10px 8px', borderBottom: '1px solid #1e293b', color: '#e2e8f0' }, tdRight: { textAlign: 'right' }, tdCenter: { textAlign: 'center' }, totalRow: { backgroundColor: 'rgba(34, 211, 238, 0.1)', fontWeight: '600' }, vigente: { color: '#10b981' }, vencido: { color: '#64748b' }, currencyHeader: { backgroundColor: '#1e293b', fontWeight: '600', color: '#22d3ee' } };

  return (
    <div style={styles.container}>
      <div style={styles.header}><h2 style={styles.title}>📈 Proyección Ejecutiva de Ingresos</h2><p style={styles.subtitle}>Proyección mensual de sitios e ingresos por los próximos 3 años basada en contratos vigentes</p></div>
      <div style={styles.content}>
        {generateProjections.map((yearData, yearIdx) => {
          const yearTotals = { mxn: { vigentes: 0, vencidos: 0, sitiosVigentes: 0, sitiosVencidos: 0 }, usd: { vigentes: 0, vencidos: 0, sitiosVigentes: 0, sitiosVencidos: 0 } };
          yearData.months.forEach(month => { yearTotals.mxn.vigentes += month.mxn.vigentes; yearTotals.mxn.vencidos += month.mxn.vencidos; yearTotals.mxn.sitiosVigentes += month.mxn.sitiosVigentes; yearTotals.mxn.sitiosVencidos += month.mxn.sitiosVencidos; yearTotals.usd.vigentes += month.usd.vigentes; yearTotals.usd.vencidos += month.usd.vencidos; yearTotals.usd.sitiosVigentes += month.usd.sitiosVigentes; yearTotals.usd.sitiosVencidos += month.usd.sitiosVencidos; });
          return (
            <div key={yearData.year} style={styles.yearSection}>
              <div style={styles.yearTitle}>📅 Año {yearData.year}</div>
              <div style={styles.tableContainer}>
                <table style={styles.table}>
                  <thead><tr><th style={styles.th} rowSpan={2}>Mes</th><th style={{...styles.th, ...styles.thCenter, ...styles.currencyHeader}} colSpan={4}>MXN</th><th style={{...styles.th, ...styles.thCenter, ...styles.currencyHeader}} colSpan={4}>USD</th><th style={{...styles.th, ...styles.thCenter}} rowSpan={2}>Total Mes (MXN)</th></tr><tr><th style={{...styles.th, ...styles.thCenter}}>Sitios Vig</th><th style={{...styles.th, ...styles.thCenter}}>Ing Vig</th><th style={{...styles.th, ...styles.thCenter}}>Sitios V/S</th><th style={{...styles.th, ...styles.thCenter}}>Ing V/S</th><th style={{...styles.th, ...styles.thCenter}}>Sitios Vig</th><th style={{...styles.th, ...styles.thCenter}}>Ing Vig</th><th style={{...styles.th, ...styles.thCenter}}>Sitios V/S</th><th style={{...styles.th, ...styles.thCenter}}>Ing V/S</th></tr></thead>
                  <tbody>
                    {yearData.months.map((month, idx) => {
                      const totalMes = month.mxn.vigentes + month.mxn.vencidos + (month.usd.vigentes + month.usd.vencidos) * (Number(exchangeRate)||20.50);
                      return (<tr key={idx}><td style={styles.td}>{month.monthName}</td><td style={{...styles.td, ...styles.tdCenter}}>{month.mxn.sitiosVigentes}</td><td style={{...styles.td, ...styles.tdRight, ...styles.vigente}}>{formatCurrency(month.mxn.vigentes, 'MXN')}</td><td style={{...styles.td, ...styles.tdCenter}}>{month.mxn.sitiosVencidos}</td><td style={{...styles.td, ...styles.tdRight, ...styles.vencido}}>{formatCurrency(month.mxn.vencidos, 'MXN')}</td><td style={{...styles.td, ...styles.tdCenter}}>{month.usd.sitiosVigentes}</td><td style={{...styles.td, ...styles.tdRight, ...styles.vigente}}>{formatCurrency(month.usd.vigentes, 'USD')}</td><td style={{...styles.td, ...styles.tdCenter}}>{month.usd.sitiosVencidos}</td><td style={{...styles.td, ...styles.tdRight, ...styles.vencido}}>{formatCurrency(month.usd.vencidos, 'USD')}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', color: '#22d3ee'}}>{formatCurrency(totalMes, 'MXN')}</td></tr>);
                    })}
                    <tr style={styles.totalRow}><td style={{...styles.td, fontWeight: '600'}}>TOTAL {yearData.year}</td><td style={{...styles.td, ...styles.tdCenter, fontWeight: '600'}}>{Math.round(yearTotals.mxn.sitiosVigentes / yearData.months.length)}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', ...styles.vigente}}>{formatCurrency(yearTotals.mxn.vigentes, 'MXN')}</td><td style={{...styles.td, ...styles.tdCenter, fontWeight: '600'}}>{Math.round(yearTotals.mxn.sitiosVencidos / yearData.months.length)}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', ...styles.vencido}}>{formatCurrency(yearTotals.mxn.vencidos, 'MXN')}</td><td style={{...styles.td, ...styles.tdCenter, fontWeight: '600'}}>{Math.round(yearTotals.usd.sitiosVigentes / yearData.months.length)}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', ...styles.vigente}}>{formatCurrency(yearTotals.usd.vigentes, 'USD')}</td><td style={{...styles.td, ...styles.tdCenter, fontWeight: '600'}}>{Math.round(yearTotals.usd.sitiosVencidos / yearData.months.length)}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', ...styles.vencido}}>{formatCurrency(yearTotals.usd.vencidos, 'USD')}</td><td style={{...styles.td, ...styles.tdRight, fontWeight: '600', color: '#22d3ee', fontSize: '14px'}}>{formatCurrency(yearTotals.mxn.vigentes + yearTotals.mxn.vencidos + (yearTotals.usd.vigentes + yearTotals.usd.vencidos) * (Number(exchangeRate)||20.50), 'MXN')}</td></tr>
                  </tbody>
                </table>
              </div>
              <div style={{ marginTop: '12px', padding: '12px', backgroundColor: '#0f172a', borderRadius: '8px', display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '12px' }}>
                <div><div style={{fontSize: '11px', color: '#94a3b8'}}>Ingresos Asegurados</div><div style={{fontSize: '18px', fontWeight: 'bold', color: '#10b981'}}>{formatCurrency(yearTotals.mxn.vigentes + yearTotals.usd.vigentes * (Number(exchangeRate)||20.50), 'MXN')}</div></div>
                <div><div style={{fontSize: '11px', color: '#94a3b8'}}>En Riesgo</div><div style={{fontSize: '18px', fontWeight: 'bold', color: '#64748b'}}>{formatCurrency(yearTotals.mxn.vencidos + yearTotals.usd.vencidos * (Number(exchangeRate)||20.50), 'MXN')}</div></div>
                <div><div style={{fontSize: '11px', color: '#94a3b8'}}>Promedio Mensual</div><div style={{fontSize: '18px', fontWeight: 'bold', color: '#22d3ee'}}>{formatCurrency((yearTotals.mxn.vigentes + yearTotals.mxn.vencidos + (yearTotals.usd.vigentes + yearTotals.usd.vencidos) * (Number(exchangeRate)||20.50)) / yearData.months.length, 'MXN')}</div></div>
              </div>
            </div>
          );
        })}
      </div>
    </div>
  );
}

// Executive Projection Report Component
function ExecutiveProjectionReport({ comparison, editedData, reportDate, exchangeRate, formatCurrency }) {
  const allClients = React.useMemo(() => [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged], [comparison]);
  const getClientValue = (client, field) => { const edited = editedData[client.ID]; if (edited && edited[field] !== undefined) return edited[field]; return client[field]; };
  
  const normalizeDateToLocal = (dateInput) => {
    if (!dateInput) return null;
    try {
      let d;
      if (dateInput instanceof Date) {
        d = dateInput;
      } else if (typeof dateInput === 'string') {
        if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
          const [year, month, day] = dateInput.split('-').map(Number);
          d = new Date(year, month - 1, day);
        } else {
          d = new Date(dateInput);
        }
      } else {
        return null;
      }
      if (isNaN(d.getTime())) return null;
      return new Date(d.getFullYear(), d.getMonth(), d.getDate());
    } catch {
      return null;
    }
  };
  
  const calculateFinVigencia = (client) => { 
    const iv = getClientValue(client, 'Inicio de vigencia'); 
    const mc = getClientValue(client, 'Meses contratados'); 
    if (!iv || !mc || mc === 0) return null; 
    const startDate = normalizeDateToLocal(iv);
    if (!startDate) return null;
    const endDate = new Date(startDate); 
    endDate.setMonth(endDate.getMonth() + Number(mc)); 
    return endDate;
  };
  
  const getInitialEstatus = (client) => { 
    const fv = calculateFinVigencia(client); 
    const rd = normalizeDateToLocal(reportDate); 
    if (!fv || !rd) return 'Sin contrato'; 
    return rd >= fv ? 'Vencido' : 'Vigente'; 
  };

  const projections = React.useMemo(() => {
    const ref = normalizeDateToLocal(reportDate);
    if (!ref) return [];
    const sY = ref.getFullYear(); 
    const sM = ref.getMonth(); 
    const result = [];
    
    for (let yo = 0; yo < 3; yo++) { 
      const year = sY + yo; 
      const yd = { year, months: [] }; 
      const ms = yo === 0 ? sM : 0;
      
      for (let month = ms; month <= 11; month++) { 
        const md = new Date(year, month, 1); 
        const me = new Date(year, month + 1, 0);
        const ms2 = { 
          month, 
          year, 
          monthName: md.toLocaleDateString('es-MX', { month: 'long', year: 'numeric' }), 
          mxn: { sitiosVigentes: 0, ingresosVigentes: 0, sitiosVencidosSin: 0, ingresosVencidosSin: 0 }, 
          usd: { sitiosVigentes: 0, ingresosVigentes: 0, sitiosVencidosSin: 0, ingresosVencidosSin: 0 } 
        };
        
        allClients.forEach(client => { 
          const p = Number(getClientValue(client, 'Precio')) || 0; 
          const isUSD = p < 1000; 
          const cur = isUSD ? 'usd' : 'mxn'; 
          const ie = getInitialEstatus(client); 
          const fv = calculateFinVigencia(client);
          
          if (ie === 'Vencido' || ie === 'Sin contrato') { 
            ms2[cur].sitiosVencidosSin += 1; 
            ms2[cur].ingresosVencidosSin += p; 
          } else if (ie === 'Vigente') { 
            if (fv && fv > me) { 
              ms2[cur].sitiosVigentes += 1; 
              ms2[cur].ingresosVigentes += p; 
            } 
          }
        });
        
        yd.months.push(ms2);
      } 
      result.push(yd);
    } 
    return result;
  }, [allClients, reportDate, editedData, exchangeRate]);

  const styles = { container: { backgroundColor: '#1e293b', borderRadius: '12px', overflow: 'hidden' }, header: { padding: '20px', borderBottom: '1px solid #334155' }, title: { color: 'white', fontSize: '20px', fontWeight: '600', marginBottom: '8px' }, subtitle: { color: '#94a3b8', fontSize: '14px' }, content: { padding: '20px' }, yearSection: { marginBottom: '32px' }, yearTitle: { fontSize: '18px', fontWeight: '600', color: '#22d3ee', marginBottom: '16px', display: 'flex', alignItems: 'center', gap: '8px' }, tableContainer: { overflowX: 'auto', backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px', marginBottom: '24px' }, table: { width: '100%', borderCollapse: 'collapse', fontSize: '12px' }, th: { textAlign: 'left', padding: '10px 8px', color: '#94a3b8', fontWeight: '500', borderBottom: '2px solid #334155', whiteSpace: 'nowrap', position: 'sticky', top: 0, backgroundColor: '#0f172a' }, thCenter: { textAlign: 'center' }, thRight: { textAlign: 'right' }, td: { padding: '10px 8px', borderBottom: '1px solid #1e293b', color: '#e2e8f0' }, tdCenter: { textAlign: 'center' }, tdRight: { textAlign: 'right' }, totalRow: { backgroundColor: 'rgba(34, 211, 238, 0.1)', fontWeight: '600' }, vigente: { color: '#10b981' }, vencido: { color: '#94a3b8' }, currencyHeader: { backgroundColor: '#1e293b', fontWeight: '600', color: '#22d3ee' } };

  return (
    <div style={styles.container}>
      <div style={styles.header}><h2 style={styles.title}>📈 Proyección Ejecutiva de Ingresos</h2><p style={styles.subtitle}>Proyección mensual de sitios e ingresos por los próximos 3 años basada en contratos vigentes</p></div>
      <div style={styles.content}>
        {projections.map((yearData) => (
          <div key={yearData.year} style={styles.yearSection}>
            <div style={styles.yearTitle}>📊 Año {yearData.year}</div>
            <div style={styles.tableContainer}>
              <table style={styles.table}>
                <thead><tr><th style={styles.th} rowSpan={2}>Mes</th><th style={{...styles.th,...styles.thCenter,...styles.currencyHeader}} colSpan={4}>MXN</th><th style={{...styles.th,...styles.thCenter,...styles.currencyHeader}} colSpan={4}>USD</th><th style={{...styles.th,...styles.thCenter}} colSpan={2}>TOTALES</th></tr><tr><th style={{...styles.th,...styles.thCenter}}>Sitios Vig</th><th style={{...styles.th,...styles.thRight}}>Ing Vig</th><th style={{...styles.th,...styles.thCenter}}>Sitios V/S</th><th style={{...styles.th,...styles.thRight}}>Ing V/S</th><th style={{...styles.th,...styles.thCenter}}>Sitios Vig</th><th style={{...styles.th,...styles.thRight}}>Ing Vig</th><th style={{...styles.th,...styles.thCenter}}>Sitios V/S</th><th style={{...styles.th,...styles.thRight}}>Ing V/S</th><th style={{...styles.th,...styles.thCenter}}>Sitios</th><th style={{...styles.th,...styles.thRight}}>Ingresos</th></tr></thead>
                <tbody>
                  {yearData.months.map((month, idx) => {
                    const ts = month.mxn.sitiosVigentes + month.mxn.sitiosVencidosSin + month.usd.sitiosVigentes + month.usd.sitiosVencidosSin;
                    const ti = month.mxn.ingresosVigentes + month.mxn.ingresosVencidosSin + (month.usd.ingresosVigentes + month.usd.ingresosVencidosSin) * exchangeRate;
                    return (<tr key={idx}><td style={styles.td}>{new Date(month.year, month.month).toLocaleDateString('es-MX', { month: 'short' }).toUpperCase()}</td><td style={{...styles.td,...styles.tdCenter}}>{month.mxn.sitiosVigentes}</td><td style={{...styles.td,...styles.tdRight,...styles.vigente}}>{formatCurrency(month.mxn.ingresosVigentes, 'MXN')}</td><td style={{...styles.td,...styles.tdCenter}}>{month.mxn.sitiosVencidosSin}</td><td style={{...styles.td,...styles.tdRight,...styles.vencido}}>{formatCurrency(month.mxn.ingresosVencidosSin, 'MXN')}</td><td style={{...styles.td,...styles.tdCenter}}>{month.usd.sitiosVigentes}</td><td style={{...styles.td,...styles.tdRight,...styles.vigente}}>{formatCurrency(month.usd.ingresosVigentes, 'USD')}</td><td style={{...styles.td,...styles.tdCenter}}>{month.usd.sitiosVencidosSin}</td><td style={{...styles.td,...styles.tdRight,...styles.vencido}}>{formatCurrency(month.usd.ingresosVencidosSin, 'USD')}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600',color:'#22d3ee'}}>{ts}</td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',color:'#22d3ee'}}>{formatCurrency(ti, 'MXN')}</td></tr>);
                  })}
                  <tr style={styles.totalRow}><td style={{...styles.td,fontWeight:'600'}}>TOTAL {yearData.year}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600'}}></td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',...styles.vigente}}>{formatCurrency(yearData.months.reduce((s,m)=>s+m.mxn.ingresosVigentes,0),'MXN')}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600'}}></td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',...styles.vencido}}>{formatCurrency(yearData.months.reduce((s,m)=>s+m.mxn.ingresosVencidosSin,0),'MXN')}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600'}}></td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',...styles.vigente}}>{formatCurrency(yearData.months.reduce((s,m)=>s+m.usd.ingresosVigentes,0),'USD')}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600'}}></td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',...styles.vencido}}>{formatCurrency(yearData.months.reduce((s,m)=>s+m.usd.ingresosVencidosSin,0),'USD')}</td><td style={{...styles.td,...styles.tdCenter,fontWeight:'600',color:'#22d3ee',fontSize:'14px'}}></td><td style={{...styles.td,...styles.tdRight,fontWeight:'600',color:'#22d3ee',fontSize:'14px'}}>{formatCurrency(yearData.months.reduce((s,m)=>s+m.mxn.ingresosVigentes+m.mxn.ingresosVencidosSin+(m.usd.ingresosVigentes+m.usd.ingresosVencidosSin)*(Number(exchangeRate)||20.50),0),'MXN')}</td></tr>
                </tbody>
              </table>
            </div>
          </div>
        ))}
      </div>
    </div>
  );
}

// Reports Tab Component - kept exactly as original but compacted
function ReportsTab({ metrics, formatCurrency, formatDateDisplay, reportDate, comparison, editedData, exchangeRate, onSave }) {
  const [activeReport, setActiveReport] = React.useState('executive');
  if (!metrics) return <div style={{color: '#64748b', padding: '20px'}}>Cargando métricas...</div>;

  const exportCurrentReport = () => {
    const wb = XLSX.utils.book_new();
    
    const normalizeDateToLocal = (dateInput) => {
      if (!dateInput) return null;
      try {
        let d;
        if (dateInput instanceof Date) {
          d = dateInput;
        } else if (typeof dateInput === 'string') {
          if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
            const [year, month, day] = dateInput.split('-').map(Number);
            d = new Date(year, month - 1, day);
          } else {
            d = new Date(dateInput);
          }
        } else {
          return null;
        }
        if (isNaN(d.getTime())) return null;
        return new Date(d.getFullYear(), d.getMonth(), d.getDate());
      } catch {
        return null;
      }
    };
    
    if (activeReport === 'executive') {
      // Exportar reporte ejecutivo
      const executiveData = [
        { 'Métrica': 'IRM Total', 'Valor': metrics.currentMRR.total },
        { 'Métrica': 'IRM USD', 'Valor': metrics.currentMRR.mrrUSD },
        { 'Métrica': 'IRM MXN', 'Valor': metrics.currentMRR.mrrMXN },
        { 'Métrica': 'IRM Mes Anterior', 'Valor': metrics.previousMRR.total },
        { 'Métrica': 'Variación IRM', 'Valor': metrics.currentMRR.total - metrics.previousMRR.total },
        { 'Métrica': 'Tasa de Crecimiento (%)', 'Valor': metrics.kpis.growthRate },
        { 'Métrica': 'Nuevos Clientes', 'Valor': metrics.kpis.newClientsCount },
        { 'Métrica': 'IRM Nuevos Clientes', 'Valor': metrics.newClientsMRR.total },
        { 'Métrica': 'Cancelaciones', 'Valor': metrics.kpis.canceledCount },
        { 'Métrica': 'IRM Cancelaciones', 'Valor': metrics.cancelationsMRR.total },
        { 'Métrica': 'Tasa de Retención (%)', 'Valor': 100 - metrics.kpis.churnRate },
        {},
      ];
      
      const gruposData = Object.entries(metrics.byGrupo).sort((a,b) => b[1].mrr - a[1].mrr).map(([grupo, data]) => ({
        'Grupo': grupo,
        'Clientes': data.count,
        'IRM': data.mrr,
        '% del Total': (data.mrr / metrics.currentMRR.total * 100).toFixed(2)
      }));
      
      const satelitesData = Object.entries(metrics.bySatelite).sort((a,b) => b[1].mrr - a[1].mrr).map(([sat, data]) => ({
        'Satélite': sat,
        'Clientes': data.count,
        'IRM': data.mrr
      }));
      
      const ws1 = XLSX.utils.json_to_sheet(executiveData);
      XLSX.utils.sheet_add_json(ws1, gruposData, { origin: -1, skipHeader: false });
      XLSX.utils.sheet_add_json(ws1, [{}], { origin: -1 });
      XLSX.utils.sheet_add_json(ws1, satelitesData, { origin: -1, skipHeader: false });
      XLSX.utils.book_append_sheet(wb, ws1, 'Reporte Ejecutivo');
      
    } else if (activeReport === 'executive-projection') {
      // Exportar proyección ejecutiva - usar el mismo código que ExecutiveProjectionReport
      const allClients = [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged];
      const getClientValue = (client, field) => { const edited = editedData[client.ID]; if (edited && edited[field] !== undefined) return edited[field]; return client[field]; };
      const calculateFinVigencia = (row) => { 
        const iv = getClientValue(row, 'Inicio de vigencia'); 
        const mc = getClientValue(row, 'Meses contratados'); 
        if (!iv || !mc || mc === 0) return null; 
        const startDate = normalizeDateToLocal(iv);
        if (!startDate) return null;
        const endDate = new Date(startDate); 
        endDate.setMonth(endDate.getMonth() + Number(mc)); 
        return endDate;
      };
      const getInitialEstatus = (client) => { 
        const fv = calculateFinVigencia(client); 
        const rd = normalizeDateToLocal(reportDate); 
        if (!fv || !rd) return 'Sin contrato'; 
        return rd >= fv ? 'Vencido' : 'Vigente'; 
      };
      
      const ref = normalizeDateToLocal(reportDate); 
      if (!ref) return;
      const sY = ref.getFullYear(); 
      const sM = ref.getMonth();
      for (let yo = 0; yo < 3; yo++) { 
        const year = sY + yo; 
        const projectionData = [];
        const ms = yo === 0 ? sM : 0;
        
        for (let month = ms; month <= 11; month++) { 
          const md = new Date(year, month, 1); 
          const me = new Date(year, month + 1, 0);
          const ms2 = { 
            Mes: md.toLocaleDateString('es-MX', { month: 'long', year: 'numeric' }), 
            'Sitios Vigentes MXN': 0, 'Ingresos Vigentes MXN': 0, 
            'Sitios V/S MXN': 0, 'Ingresos V/S MXN': 0,
            'Sitios Vigentes USD': 0, 'Ingresos Vigentes USD': 0,
            'Sitios V/S USD': 0, 'Ingresos V/S USD': 0,
            'Total Sitios': 0, 'Total Ingresos MXN': 0
          };
          
          allClients.forEach(client => { 
            const p = Number(getClientValue(client, 'Precio')) || 0; 
            const isUSD = p < 1000; 
            const cur = isUSD ? 'USD' : 'MXN'; 
            const ie = getInitialEstatus(client); 
            const fv = calculateFinVigencia(client);
            
            if (ie === 'Vencido' || ie === 'Sin contrato') { 
              ms2[`Sitios V/S ${cur}`] += 1; 
              ms2[`Ingresos V/S ${cur}`] += p; 
            } else if (ie === 'Vigente') { 
              if (fv && fv > me) { 
                ms2[`Sitios Vigentes ${cur}`] += 1; 
                ms2[`Ingresos Vigentes ${cur}`] += p; 
              } 
            }
          });
          
          ms2['Total Sitios'] = ms2['Sitios Vigentes MXN'] + ms2['Sitios V/S MXN'] + ms2['Sitios Vigentes USD'] + ms2['Sitios V/S USD'];
          ms2['Total Ingresos MXN'] = ms2['Ingresos Vigentes MXN'] + ms2['Ingresos V/S MXN'] + (ms2['Ingresos Vigentes USD'] + ms2['Ingresos V/S USD']) * (Number(exchangeRate) || 20.50);
          
          projectionData.push(ms2);
        }
        
        const ws = XLSX.utils.json_to_sheet(projectionData);
        XLSX.utils.book_append_sheet(wb, ws, `Proyección ${year}`);
      }
      
    } else if (activeReport === 'renewals') {
      // Exportar renovaciones
      const renewalsData = [
        { 'Métrica': 'Vencen Este Mes', 'Valor': metrics.expiringThisMonth.length },
        { 'Métrica': 'Vencen en 3 Meses', 'Valor': metrics.expiringNext3Months.length },
        { 'Métrica': 'Renovaciones', 'Valor': metrics.renewals.length },
        {},
      ];
      
      const formatDateDisplay = (date) => {
        if (!date) return '-';
        const normalized = normalizeDateToLocal(date);
        if (!normalized) return '-';
        return normalized.toLocaleDateString('es-MX');
      };
      
      const expiringData = metrics.expiringThisMonth.map(c => {
        const fv = calculateFinVigencia(c);
        return {
          'ID': c.ID,
          'Cliente': c['Razon Social'],
          'Grupo': c.Grupo,
          'Fin Vigencia': formatDateDisplay(fv),
          'IRM': Number(c.Precio) || 0
        };
      });
      
      const ws2 = XLSX.utils.json_to_sheet(renewalsData);
      if (expiringData.length > 0) {
        XLSX.utils.sheet_add_json(ws2, expiringData, { origin: -1, skipHeader: false });
      }
      XLSX.utils.book_append_sheet(wb, ws2, 'Renovaciones');
      
    } else if (activeReport === 'operational') {
      // Exportar cambios operacionales
      const upgradesData = metrics.upgrades.map(u => ({
        'Tipo': 'Upgrade',
        'ID': u.ID,
        'Cliente': u['Razon Social'],
        'Precio Anterior': u.oldPrice,
        'Precio Nuevo': u.newPrice,
        'Impacto': u.impact
      }));
      
      const downgradesData = metrics.downgrades.map(d => ({
        'Tipo': 'Downgrade',
        'ID': d.ID,
        'Cliente': d['Razon Social'],
        'Precio Anterior': d.oldPrice,
        'Precio Nuevo': d.newPrice,
        'Impacto': -d.impact
      }));
      
      const allChanges = [...upgradesData, ...downgradesData];
      const ws3 = XLSX.utils.json_to_sheet(allChanges);
      XLSX.utils.book_append_sheet(wb, ws3, 'Cambios Operacionales');
      
    } else if (activeReport === 'kpis') {
      // Exportar KPIs
      const kpisData = [
        { 'KPI': 'Total Clientes', 'Valor': metrics.kpis.totalClients },
        { 'KPI': 'Clientes Mes Anterior', 'Valor': metrics.kpis.previousClients },
        { 'KPI': 'Tasa de cancelación (%)', 'Valor': metrics.kpis.churnRate },
        { 'KPI': 'Tasa de crecimiento (%)', 'Valor': metrics.kpis.growthRate },
        { 'KPI': 'Ingreso mensual promedio por sitio', 'Valor': metrics.kpis.arpu },
        { 'KPI': 'Nuevo IRM Neto', 'Valor': metrics.kpis.netNewMRR },
        { 'KPI': 'Tasa de Retención (%)', 'Valor': 100 - metrics.kpis.churnRate },
      ];
      const ws4 = XLSX.utils.json_to_sheet(kpisData);
      XLSX.utils.book_append_sheet(wb, ws4, 'KPIs');
      
    } else if (activeReport === 'groups') {
      // Exportar grupos
      const gruposData = Object.entries(metrics.byGrupo).sort((a,b) => b[1].mrr - a[1].mrr).map(([grupo, data]) => ({
        'Grupo': grupo,
        'Clientes': data.count,
        'IRM': data.mrr,
        '% del Total': (data.mrr / metrics.currentMRR.total * 100).toFixed(2)
      }));
      
      const satelitesData = Object.entries(metrics.bySatelite).sort((a,b) => b[1].mrr - a[1].mrr).map(([sat, data]) => ({
        'Satélite': sat,
        'Clientes': data.count,
        'IRM': data.mrr
      }));
      
      const ws5 = XLSX.utils.json_to_sheet(gruposData);
      XLSX.utils.sheet_add_json(ws5, [{}], { origin: -1 });
      XLSX.utils.sheet_add_json(ws5, satelitesData, { origin: -1, skipHeader: false });
      XLSX.utils.book_append_sheet(wb, ws5, 'Grupos y Satélites');
    }
    
    const reportName = activeReport === 'executive' ? 'Ejecutivo' : 
                       activeReport === 'executive-projection' ? 'Proyeccion' :
                       activeReport === 'renewals' ? 'Renovaciones' :
                       activeReport === 'operational' ? 'Cambios' :
                       activeReport === 'kpis' ? 'KPIs' : 'Grupos';
    
    XLSX.writeFile(wb, `Reporte_${reportName}_${reportDate}.xlsx`);
  };

  const allClients = React.useMemo(() => [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged], [comparison]);
  
  const normalizeDateToLocal = (dateInput) => {
    if (!dateInput) return null;
    try {
      let d;
      if (dateInput instanceof Date) {
        d = dateInput;
      } else if (typeof dateInput === 'string') {
        if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
          const [year, month, day] = dateInput.split('-').map(Number);
          d = new Date(year, month - 1, day);
        } else {
          d = new Date(dateInput);
        }
      } else {
        return null;
      }
      if (isNaN(d.getTime())) return null;
      return new Date(d.getFullYear(), d.getMonth(), d.getDate());
    } catch {
      return null;
    }
  };
  
  const getClientValue = (client, field) => { const edited = editedData[client.ID]; if (edited && edited[field] !== undefined) return edited[field]; return client[field]; };
  const calculateFinVigencia = (row) => { 
    const iv = getClientValue(row, 'Inicio de vigencia'); 
    const mc = getClientValue(row, 'Meses contratados'); 
    if (!iv || !mc || mc === 0) return null; 
    const startDate = normalizeDateToLocal(iv);
    if (!startDate) return null;
    const endDate = new Date(startDate); 
    endDate.setMonth(endDate.getMonth() + Number(mc)); 
    return endDate; 
  };

  const styles = { container: { backgroundColor: '#1e293b', borderRadius: '12px', overflow: 'hidden' }, header: { padding: '20px', borderBottom: '1px solid #334155' }, headerTop: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }, title: { color: 'white', fontSize: '20px', fontWeight: '600' }, reportTabs: { display: 'flex', gap: '8px', flexWrap: 'wrap' }, reportTab: { padding: '8px 16px', borderRadius: '8px', border: 'none', cursor: 'pointer', fontSize: '13px', fontWeight: '500', transition: 'all 0.2s' }, reportTabActive: { backgroundColor: '#22d3ee', color: '#0f172a' }, reportTabInactive: { backgroundColor: '#334155', color: '#94a3b8' }, content: { padding: '20px' }, metricsGrid: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(200px, 1fr))', gap: '16px', marginBottom: '24px' }, metricCard: { backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px', border: '1px solid #334155' }, metricLabel: { fontSize: '12px', color: '#94a3b8', marginBottom: '8px' }, metricValue: { fontSize: '24px', fontWeight: 'bold', color: 'white' }, metricSubValue: { fontSize: '14px', marginTop: '4px' }, section: { marginBottom: '24px' }, sectionTitle: { fontSize: '16px', fontWeight: '600', color: 'white', marginBottom: '12px', display: 'flex', alignItems: 'center', gap: '8px' }, table: { width: '100%', borderCollapse: 'collapse', fontSize: '13px' }, th: { textAlign: 'left', padding: '12px 8px', color: '#94a3b8', fontWeight: '500', borderBottom: '1px solid #334155' }, td: { padding: '10px 8px', borderBottom: '1px solid #0f172a', color: '#e2e8f0' }, positive: { color: '#10b981' }, negative: { color: '#ef4444' }, neutral: { color: '#94a3b8' } };

  const ExecutiveReport = () => (
    <div>
      <div style={styles.metricsGrid}>
        <div style={styles.metricCard}><div style={styles.metricLabel}>MRR Total</div><div style={styles.metricValue}>{formatCurrency(metrics.currentMRR.total, 'MXN')}</div><div style={{...styles.metricSubValue,...styles.neutral}}>USD: {formatCurrency(metrics.currentMRR.mrrUSD, 'USD')}</div><div style={{...styles.metricSubValue,...styles.neutral}}>MXN: {formatCurrency(metrics.currentMRR.mrrMXN, 'MXN')}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>vs Mes Anterior</div><div style={{...styles.metricValue,...(metrics.currentMRR.total >= metrics.previousMRR.total ? styles.positive : styles.negative)}}>{metrics.currentMRR.total >= metrics.previousMRR.total ? '+' : ''}{formatCurrency(metrics.currentMRR.total - metrics.previousMRR.total, 'MXN')}</div><div style={{...styles.metricSubValue,...(metrics.kpis.growthRate >= 0 ? styles.positive : styles.negative)}}>{metrics.kpis.growthRate >= 0 ? '+' : ''}{metrics.kpis.growthRate.toFixed(2)}%</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Nuevos Clientes</div><div style={{...styles.metricValue,...styles.positive}}>{metrics.kpis.newClientsCount}</div><div style={{...styles.metricSubValue,...styles.positive}}>+{formatCurrency(metrics.newClientsMRR.total, 'MXN')}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Cancelaciones</div><div style={{...styles.metricValue,...styles.negative}}>{metrics.kpis.canceledCount}</div><div style={{...styles.metricSubValue,...styles.negative}}>-{formatCurrency(metrics.cancelationsMRR.total, 'MXN')}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Tasa de Retención</div><div style={styles.metricValue}>{(100 - metrics.kpis.churnRate).toFixed(2)}%</div></div>
      </div>
      <div style={styles.section}><div style={styles.sectionTitle}>💰 Ingresos por Grupo (Top 5)</div><table style={styles.table}><thead><tr><th style={styles.th}>Grupo</th><th style={styles.th}>Clientes</th><th style={styles.th}>MRR</th><th style={styles.th}>% del Total</th></tr></thead><tbody>{Object.entries(metrics.byGrupo).sort((a,b)=>b[1].mrr-a[1].mrr).slice(0,5).map(([grupo,data])=>(<tr key={grupo}><td style={styles.td}>{grupo}</td><td style={styles.td}>{data.count}</td><td style={styles.td}>{formatCurrency(data.mrr, 'MXN')}</td><td style={styles.td}>{((data.mrr/metrics.currentMRR.total)*100).toFixed(2)}%</td></tr>))}</tbody></table></div>
      <div style={styles.section}><div style={styles.sectionTitle}>📡 Ingresos por Satélite</div><table style={styles.table}><thead><tr><th style={styles.th}>Satélite</th><th style={styles.th}>Clientes</th><th style={styles.th}>MRR</th></tr></thead><tbody>{Object.entries(metrics.bySatelite).sort((a,b)=>b[1].mrr-a[1].mrr).map(([sat,data])=>(<tr key={sat}><td style={styles.td}>{sat}</td><td style={styles.td}>{data.count}</td><td style={styles.td}>{formatCurrency(data.mrr, 'MXN')}</td></tr>))}</tbody></table></div>
    </div>
  );

  const RenewalsReport = () => {
    const formatDateDisplay = (date) => {
      if (!date) return '-';
      try {
        let d;
        if (date instanceof Date) {
          d = date;
        } else if (typeof date === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(date)) {
          const [year, month, day] = date.split('-').map(Number);
          d = new Date(year, month - 1, day);
        } else {
          d = new Date(date);
        }
        if (isNaN(d.getTime())) return '-';
        return d.toLocaleDateString('es-MX');
      } catch {
        return '-';
      }
    };

    return (
      <div>
        <div style={styles.metricsGrid}>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Vencen Este Mes</div><div style={{...styles.metricValue,...styles.negative}}>{metrics.expiringThisMonth.length}</div></div>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Vencen en 3 Meses</div><div style={{...styles.metricValue,color:'#f59e0b'}}>{metrics.expiringNext3Months.length}</div></div>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Renovaciones</div><div style={{...styles.metricValue,...styles.positive}}>{metrics.renewals.length}</div></div>
        </div>

        {/* Vencen este mes */}
        {metrics.expiringThisMonth.length > 0 && (
          <div style={{ marginBottom: '24px', backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px' }}>
            <div style={styles.sectionTitle}>⚠️ Vencen Este Mes ({metrics.expiringThisMonth.length})</div>
            <div style={{ overflowX: 'auto', marginTop: '12px' }}>
              <table style={styles.table}>
                <thead>
                  <tr>
                    <th style={styles.th}>ID</th>
                    <th style={styles.th}>Cliente</th>
                    <th style={styles.th}>Grupo</th>
                    <th style={styles.th}>Satélite</th>
                    <th style={{...styles.th, textAlign: 'right'}}>MRR</th>
                    <th style={styles.th}>Inicio Vigencia</th>
                    <th style={styles.th}>Fin Vigencia</th>
                    <th style={styles.th}>Meses</th>
                  </tr>
                </thead>
                <tbody>
                  {metrics.expiringThisMonth.map(c => {
                    const fv = calculateFinVigencia(c);
                    const p = Number(getClientValue(c, 'Precio')) || 0;
                    const iv = getClientValue(c, 'Inicio de vigencia');
                    const mc = getClientValue(c, 'Meses contratados');
                    return (
                      <tr key={c.ID}>
                        <td style={{...styles.td, fontFamily: 'monospace', color: '#22d3ee'}}>{c.ID}</td>
                        <td style={styles.td}>{c['Razon Social'] || '-'}</td>
                        <td style={styles.td}>{c.Grupo || '-'}</td>
                        <td style={styles.td}>{c.Satelite || '-'}</td>
                        <td style={{...styles.td, textAlign: 'right', color: '#10b981'}}>{formatCurrency(p, p < 1000 ? 'USD' : 'MXN')}</td>
                        <td style={styles.td}>{formatDateDisplay(iv)}</td>
                        <td style={{...styles.td, color: '#ef4444', fontWeight: '600'}}>{formatDateDisplay(fv)}</td>
                        <td style={{...styles.td, textAlign: 'center'}}>{mc || '-'}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Vencen en los próximos 3 meses */}
        {metrics.expiringNext3Months.length > 0 && (
          <div style={{ marginBottom: '24px', backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px' }}>
            <div style={styles.sectionTitle}>📅 Vencen en los Próximos 3 Meses ({metrics.expiringNext3Months.length})</div>
            <div style={{ overflowX: 'auto', marginTop: '12px' }}>
              <table style={styles.table}>
                <thead>
                  <tr>
                    <th style={styles.th}>ID</th>
                    <th style={styles.th}>Cliente</th>
                    <th style={styles.th}>Grupo</th>
                    <th style={styles.th}>Satélite</th>
                    <th style={{...styles.th, textAlign: 'right'}}>MRR</th>
                    <th style={styles.th}>Inicio Vigencia</th>
                    <th style={styles.th}>Fin Vigencia</th>
                    <th style={styles.th}>Meses</th>
                  </tr>
                </thead>
                <tbody>
                  {metrics.expiringNext3Months.map(c => {
                    const fv = calculateFinVigencia(c);
                    const p = Number(getClientValue(c, 'Precio')) || 0;
                    const iv = getClientValue(c, 'Inicio de vigencia');
                    const mc = getClientValue(c, 'Meses contratados');
                    return (
                      <tr key={c.ID}>
                        <td style={{...styles.td, fontFamily: 'monospace', color: '#22d3ee'}}>{c.ID}</td>
                        <td style={styles.td}>{c['Razon Social'] || '-'}</td>
                        <td style={styles.td}>{c.Grupo || '-'}</td>
                        <td style={styles.td}>{c.Satelite || '-'}</td>
                        <td style={{...styles.td, textAlign: 'right', color: '#10b981'}}>{formatCurrency(p, p < 1000 ? 'USD' : 'MXN')}</td>
                        <td style={styles.td}>{formatDateDisplay(iv)}</td>
                        <td style={{...styles.td, color: '#f59e0b', fontWeight: '600'}}>{formatDateDisplay(fv)}</td>
                        <td style={{...styles.td, textAlign: 'center'}}>{mc || '-'}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}

        {/* Renovaciones detectadas */}
        {metrics.renewals.length > 0 && (
          <div style={{ marginBottom: '24px', backgroundColor: '#0f172a', borderRadius: '8px', padding: '16px' }}>
            <div style={styles.sectionTitle}>✅ Renovaciones Detectadas ({metrics.renewals.length})</div>
            <div style={{ overflowX: 'auto', marginTop: '12px' }}>
              <table style={styles.table}>
                <thead>
                  <tr>
                    <th style={styles.th}>ID</th>
                    <th style={styles.th}>Cliente</th>
                    <th style={styles.th}>Grupo</th>
                    <th style={styles.th}>Satélite</th>
                    <th style={{...styles.th, textAlign: 'right'}}>MRR</th>
                    <th style={styles.th}>Inicio Vigencia</th>
                    <th style={styles.th}>Fin Vigencia</th>
                    <th style={styles.th}>Meses</th>
                  </tr>
                </thead>
                <tbody>
                  {metrics.renewals.map(c => {
                    const fv = calculateFinVigencia(c);
                    const p = Number(getClientValue(c, 'Precio')) || 0;
                    const iv = getClientValue(c, 'Inicio de vigencia');
                    const mc = getClientValue(c, 'Meses contratados');
                    return (
                      <tr key={c.ID}>
                        <td style={{...styles.td, fontFamily: 'monospace', color: '#22d3ee'}}>{c.ID}</td>
                        <td style={styles.td}>{c['Razon Social'] || '-'}</td>
                        <td style={styles.td}>{c.Grupo || '-'}</td>
                        <td style={styles.td}>{c.Satelite || '-'}</td>
                        <td style={{...styles.td, textAlign: 'right', color: '#10b981'}}>{formatCurrency(p, p < 1000 ? 'USD' : 'MXN')}</td>
                        <td style={styles.td}>{formatDateDisplay(iv)}</td>
                        <td style={{...styles.td, color: '#10b981', fontWeight: '600'}}>{formatDateDisplay(fv)}</td>
                        <td style={{...styles.td, textAlign: 'center'}}>{mc || '-'}</td>
                      </tr>
                    );
                  })}
                </tbody>
              </table>
            </div>
          </div>
        )}
      </div>
    );
  };

  const OperationalReport = () => {
    const tUI = metrics.upgrades.reduce((s,u)=>s+u.impact,0), tDI = metrics.downgrades.reduce((s,d)=>s+d.impact,0);
    return (
      <div>
        <div style={styles.metricsGrid}>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Upgrades</div><div style={{...styles.metricValue,...styles.positive}}>{metrics.upgrades.length}</div><div style={{...styles.metricSubValue,...styles.positive}}>+{formatCurrency(tUI,'MXN')}</div></div>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Downgrades</div><div style={{...styles.metricValue,...styles.negative}}>{metrics.downgrades.length}</div><div style={{...styles.metricSubValue,...styles.negative}}>-{formatCurrency(tDI,'MXN')}</div></div>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Renovaciones</div><div style={styles.metricValue}>{metrics.renewals.length}</div></div>
          <div style={styles.metricCard}><div style={styles.metricLabel}>Impacto Neto</div><div style={{...styles.metricValue,...(tUI-tDI>=0?styles.positive:styles.negative)}}>{tUI-tDI>=0?'+':''}{formatCurrency(tUI-tDI,'MXN')}</div></div>
        </div>
      </div>
    );
  };

  const KPIsReport = () => (
    <div>
      <div style={styles.metricsGrid}>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Total Clientes</div><div style={styles.metricValue}>{metrics.kpis.totalClients}</div><div style={{...styles.metricSubValue,...styles.neutral}}>Anterior: {metrics.kpis.previousClients}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Churn Rate</div><div style={{...styles.metricValue,...styles.negative}}>{metrics.kpis.churnRate.toFixed(2)}%</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Growth Rate</div><div style={{...styles.metricValue,...(metrics.kpis.growthRate>=0?styles.positive:styles.negative)}}>{metrics.kpis.growthRate>=0?'+':''}{metrics.kpis.growthRate.toFixed(2)}%</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>ARPU</div><div style={styles.metricValue}>{formatCurrency(metrics.kpis.arpu,'MXN')}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Net New MRR</div><div style={{...styles.metricValue,...(metrics.kpis.netNewMRR>=0?styles.positive:styles.negative)}}>{metrics.kpis.netNewMRR>=0?'+':''}{formatCurrency(metrics.kpis.netNewMRR,'MXN')}</div></div>
        <div style={styles.metricCard}><div style={styles.metricLabel}>Tasa de Retención</div><div style={{...styles.metricValue,...styles.positive}}>{(100-metrics.kpis.churnRate).toFixed(2)}%</div></div>
      </div>
    </div>
  );

  const GroupReport = () => (
    <div>
      <div style={styles.section}><div style={styles.sectionTitle}>📊 Todos los Grupos</div><table style={styles.table}><thead><tr><th style={styles.th}>Grupo</th><th style={styles.th}>Clientes</th><th style={styles.th}>MRR</th><th style={styles.th}>% del Total</th></tr></thead><tbody>{Object.entries(metrics.byGrupo).sort((a,b)=>b[1].mrr-a[1].mrr).map(([g,d])=>(<tr key={g}><td style={styles.td}>{g}</td><td style={styles.td}>{d.count}</td><td style={styles.td}>{formatCurrency(d.mrr,'MXN')}</td><td style={styles.td}>{((d.mrr/metrics.currentMRR.total)*100).toFixed(2)}%</td></tr>))}</tbody></table></div>
      <div style={styles.section}><div style={styles.sectionTitle}>📡 Por Satélite</div><table style={styles.table}><thead><tr><th style={styles.th}>Satélite</th><th style={styles.th}>Clientes</th><th style={styles.th}>MRR</th></tr></thead><tbody>{Object.entries(metrics.bySatelite).sort((a,b)=>b[1].mrr-a[1].mrr).map(([s,d])=>(<tr key={s}><td style={styles.td}>{s}</td><td style={styles.td}>{d.count}</td><td style={styles.td}>{formatCurrency(d.mrr,'MXN')}</td></tr>))}</tbody></table></div>
    </div>
  );

  return (
    <div style={styles.container}>
      <div style={styles.header}>
        <div style={styles.headerTop}>
          <h2 style={styles.title}>📊 Reportes y Análisis</h2>
          <div style={{ display: 'flex', gap: '8px' }}>
            <button onClick={exportCurrentReport} style={{padding:'10px 20px',background:'linear-gradient(135deg, #10b981, #059669)',color:'white',border:'none',borderRadius:'8px',fontSize:'14px',fontWeight:'600',cursor:'pointer',display:'flex',alignItems:'center',gap:'8px'}}>
              📥 Exportar Excel
            </button>
            {onSave && (
              <button onClick={onSave} style={{padding:'10px 20px',background:'linear-gradient(135deg, #06b6d4, #3b82f6)',color:'white',border:'none',borderRadius:'8px',fontSize:'14px',fontWeight:'600',cursor:'pointer',display:'flex',alignItems:'center',gap:'8px'}}>
                💾 Guardar
              </button>
            )}
          </div>
        </div>
        <div style={styles.reportTabs}>
          {[{id:'executive',label:'💰 Ejecutivo'},{id:'executive-projection',label:'📈 Proyección'},{id:'renewals',label:'⏰ Renovaciones'},{id:'operational',label:'🔄 Cambios'},{id:'kpis',label:'📈 KPIs'},{id:'groups',label:'🏢 Grupos'}].map(tab=>(
            <button key={tab.id} onClick={()=>setActiveReport(tab.id)} style={{...styles.reportTab,...(activeReport===tab.id?styles.reportTabActive:styles.reportTabInactive)}}>{tab.label}</button>
          ))}
        </div>
      </div>
      <div style={styles.content}>
        {activeReport === 'executive' && <ExecutiveReport />}
        {activeReport === 'executive-projection' && <ExecutiveProjectionReport comparison={comparison} editedData={editedData} reportDate={reportDate} exchangeRate={exchangeRate} formatCurrency={formatCurrency} />}
        {activeReport === 'renewals' && <RenewalsReport />}
        {activeReport === 'operational' && <OperationalReport />}
        {activeReport === 'kpis' && <KPIsReport />}
        {activeReport === 'groups' && <GroupReport />}
      </div>
    </div>
  );
}

// Editor Tab Component (simplified but functional)
function EditorTab({ comparison, previousData, editedData, setEditedData, calculateEstatus, calculateFinVigencia, formatValue, reportDate, onExport }) {
  const [activeSubTab, setActiveSubTab] = React.useState('new');
  const [searchTerm, setSearchTerm] = React.useState('');
  const [filterGrupo, setFilterGrupo] = React.useState('');

  const prevDataMap = React.useMemo(() => { if (!previousData?.data) return new Map(); return new Map(previousData.data.map(row => [String(row.ID||'').trim().toLowerCase(), row])); }, [previousData]);

  const allClients = React.useMemo(() => {
    const clients = [];
    comparison.newClients.forEach(row => clients.push({ ...row, _type: 'new' }));
    comparison.changes.forEach(change => clients.push({ ...change.newRow, _type: 'changed', _changes: change.changedFields }));
    comparison.unchanged.forEach(row => clients.push({ ...row, _type: 'unchanged' }));
    return clients;
  }, [comparison]);

  const uniqueGrupos = React.useMemo(() => [...new Set(allClients.map(c => c.Grupo).filter(Boolean))].sort(), [allClients]);

  const filteredClients = React.useMemo(() => {
    let filtered = allClients;
    if (activeSubTab === 'new') filtered = filtered.filter(c => c._type === 'new');
    else if (activeSubTab === 'renewals') filtered = filtered.filter(c => c._type === 'unchanged' || c._type === 'changed');
    else if (activeSubTab === 'edited') filtered = filtered.filter(c => editedData[c.ID] && Object.keys(editedData[c.ID]).length > 0);
    if (searchTerm) { const t = searchTerm.toLowerCase(); filtered = filtered.filter(c => String(c.ID||'').toLowerCase().includes(t) || String(c['Razon Social']||'').toLowerCase().includes(t)); }
    if (filterGrupo) filtered = filtered.filter(c => c.Grupo === filterGrupo);
    return filtered;
  }, [allClients, activeSubTab, searchTerm, filterGrupo, editedData]);

  const handleEdit = (id, field, value) => { setEditedData(prev => ({ ...prev, [id]: { ...prev[id], [field]: value } })); };
  const getValue = (row, field) => { const edited = editedData[row.ID]; if (edited && edited[field] !== undefined) return { value: edited[field], isEdited: true }; return { value: row[field], isEdited: false }; };
  const formatDateForInput = (value) => { 
    if (!value) return ''; 
    try { 
      let d;
      if (value instanceof Date) {
        d = value;
      } else if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
        return value; // Ya está en formato correcto
      } else {
        d = new Date(value);
      }
      if (isNaN(d.getTime())) return ''; 
      return d.toISOString().split('T')[0]; 
    } catch { 
      return ''; 
    } 
  };
  const formatDateDisplay = (value) => { 
    if (!value) return '-'; 
    try { 
      let d;
      if (value instanceof Date) {
        d = value;
      } else if (typeof value === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(value)) {
        const [year, month, day] = value.split('-').map(Number);
        d = new Date(year, month - 1, day);
      } else {
        d = new Date(value);
      }
      if (isNaN(d.getTime())) return '-'; 
      return d.toLocaleDateString('es-MX'); 
    } catch { 
      return '-'; 
    } 
  };

  const st = { container: { backgroundColor: '#1e293b', borderRadius: '12px', overflow: 'hidden' }, header: { padding: '20px', borderBottom: '1px solid #334155' }, titleRow: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '16px' }, title: { color: 'white', fontSize: '18px', fontWeight: '600' }, exportBtn: { padding: '10px 20px', background: 'linear-gradient(135deg, #10b981, #059669)', color: 'white', border: 'none', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer', display: 'flex', alignItems: 'center', gap: '8px' }, subTabs: { display: 'flex', gap: '8px', marginBottom: '16px', flexWrap: 'wrap' }, subTab: { padding: '8px 16px', borderRadius: '8px', border: 'none', cursor: 'pointer', fontSize: '13px', fontWeight: '500' }, subTabActive: { backgroundColor: '#22d3ee', color: '#0f172a' }, subTabInactive: { backgroundColor: '#334155', color: '#94a3b8' }, filters: { display: 'flex', gap: '12px', flexWrap: 'wrap' }, searchInput: { padding: '8px 12px', borderRadius: '8px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '14px', width: '200px', outline: 'none' }, select: { padding: '8px 12px', borderRadius: '8px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '14px', outline: 'none', cursor: 'pointer' }, tableContainer: { overflowX: 'auto', maxHeight: '500px', overflowY: 'auto' }, table: { width: '100%', borderCollapse: 'collapse', fontSize: '13px' }, th: { textAlign: 'left', padding: '12px 8px', color: '#94a3b8', fontWeight: '500', borderBottom: '1px solid #334155', position: 'sticky', top: 0, backgroundColor: '#1e293b', zIndex: 10, whiteSpace: 'nowrap' }, td: { padding: '10px 8px', borderBottom: '1px solid #0f172a', verticalAlign: 'middle' }, input: { padding: '6px 8px', borderRadius: '4px', border: '1px solid #334155', backgroundColor: '#0f172a', color: 'white', fontSize: '13px', width: '100%', outline: 'none' }, inputEdited: { borderColor: '#22d3ee', backgroundColor: 'rgba(34, 211, 238, 0.1)' }, badge: { padding: '4px 8px', borderRadius: '4px', fontSize: '11px', fontWeight: '500' }, badgeNew: { backgroundColor: 'rgba(16,185,129,0.2)', color: '#10b981' }, badgeChanged: { backgroundColor: 'rgba(245,158,11,0.2)', color: '#f59e0b' }, statusVigente: { backgroundColor: 'rgba(16,185,129,0.2)', color: '#10b981' }, statusVencido: { backgroundColor: 'rgba(245,158,11,0.2)', color: '#f59e0b' }, statusSinContrato: { backgroundColor: 'rgba(100,116,139,0.2)', color: '#94a3b8' }, footer: { padding: '12px 20px', borderTop: '1px solid #334155', color: '#64748b', fontSize: '13px' } };

  return (
    <div style={st.container}>
      <div style={st.header}>
        <div style={st.titleRow}><h2 style={st.title}>✏️ Editor de Datos</h2><button onClick={onExport} style={st.exportBtn}>📥 Exportar Excel</button></div>
        <div style={st.subTabs}>
          {[{id:'new',label:`🆕 Nuevos (${comparison.newClients.length})`},{id:'renewals',label:'⏰ Actualizar'},{id:'edited',label:`✏️ Editados (${Object.keys(editedData).length})`}].map(tab=>(
            <button key={tab.id} onClick={()=>setActiveSubTab(tab.id)} style={{...st.subTab,...(activeSubTab===tab.id?st.subTabActive:st.subTabInactive)}}>{tab.label}</button>
          ))}
        </div>
        <div style={st.filters}>
          <input type="text" placeholder="🔍 Buscar..." value={searchTerm} onChange={e=>setSearchTerm(e.target.value)} style={st.searchInput} />
          <select value={filterGrupo} onChange={e=>setFilterGrupo(e.target.value)} style={st.select}><option value="">Todos los Grupos</option>{uniqueGrupos.map(g=><option key={g} value={g}>{g}</option>)}</select>
        </div>
      </div>
      <div style={st.tableContainer}>
        <table style={st.table}>
          <thead><tr><th style={st.th}>Tipo</th><th style={st.th}>ID</th><th style={st.th}>Cliente</th><th style={st.th}>Grupo</th><th style={st.th}>Precio</th><th style={st.th}>Meses</th><th style={st.th}>Inicio Vig.</th><th style={st.th}>Fin Vig.</th><th style={st.th}>Estatus</th></tr></thead>
          <tbody>
            {filteredClients.map((row, idx) => {
              const pV = getValue(row, 'Precio'), mV = getValue(row, 'Meses contratados'), iV = getValue(row, 'Inicio de vigencia');
              const estatus = calculateEstatus(row), fv = calculateFinVigencia(row);
              return (
                <tr key={row.ID||idx} style={{backgroundColor:idx%2===0?'transparent':'rgba(15,23,42,0.5)'}}>
                  <td style={st.td}>{row._type==='new'&&<span style={{...st.badge,...st.badgeNew}}>Nuevo</span>}{row._type==='changed'&&<span style={{...st.badge,...st.badgeChanged}}>Cambio</span>}</td>
                  <td style={{...st.td,fontFamily:'monospace',color:'#22d3ee'}}>{row.ID}</td>
                  <td style={st.td}>{row['Razon Social']||'-'}</td>
                  <td style={st.td}>{row.Grupo||'-'}</td>
                  <td style={st.td}><input type="number" value={pV.value??''} onChange={e=>handleEdit(row.ID,'Precio',e.target.value)} style={{...st.input,width:'90px',...(pV.isEdited?st.inputEdited:{})}} /></td>
                  <td style={st.td}><input type="number" value={mV.value??''} onChange={e=>handleEdit(row.ID,'Meses contratados',e.target.value)} style={{...st.input,width:'70px',...(mV.isEdited?st.inputEdited:{})}} /></td>
                  <td style={st.td}><input type="date" value={formatDateForInput(iV.value)} onChange={e=>handleEdit(row.ID,'Inicio de vigencia',e.target.value)} style={{...st.input,width:'130px',...(iV.isEdited?st.inputEdited:{})}} /></td>
                  <td style={{...st.td,color:'#94a3b8'}}>{formatDateDisplay(fv)}</td>
                  <td style={st.td}><span style={{...st.badge,...(estatus==='Vigente'?st.statusVigente:estatus==='Vencido'?st.statusVencido:st.statusSinContrato)}}>{estatus}</span></td>
                </tr>
              );
            })}
          </tbody>
        </table>
      </div>
      <div style={st.footer}>Mostrando {filteredClients.length} de {allClients.length} clientes</div>
    </div>
  );
}

// Tooltip Component
function Tooltip({ text, children }) {
  const [isVisible, setIsVisible] = React.useState(false);
  return (
    <div style={{ position: 'relative', display: 'inline-block' }} onMouseEnter={() => setIsVisible(true)} onMouseLeave={() => setIsVisible(false)}>
      {children}
      {isVisible && (<div style={{ position: 'absolute', bottom: '100%', left: '50%', transform: 'translateX(-50%)', marginBottom: '8px', padding: '8px 12px', backgroundColor: '#0f172a', color: '#e2e8f0', fontSize: '12px', borderRadius: '6px', maxWidth: '250px', width: 'max-content', textAlign: 'center', whiteSpace: 'normal', zIndex: 1000, border: '1px solid #334155', boxShadow: '0 4px 12px rgba(0, 0, 0, 0.3)', pointerEvents: 'none' }}>{text}<div style={{ position: 'absolute', top: '100%', left: '50%', transform: 'translateX(-50%)', width: 0, height: 0, borderLeft: '6px solid transparent', borderRight: '6px solid transparent', borderTop: '6px solid #0f172a' }} /></div>)}
    </div>
  );
}

function SavingModal() {
  const [progress, setProgress] = React.useState(0);
  React.useEffect(() => {
    const interval = setInterval(() => {
      setProgress(prev => prev >= 95 ? 95 : prev + Math.random() * 12);
    }, 180);
    return () => clearInterval(interval);
  }, []);
  const r = 54, circ = 2 * Math.PI * r;
  const offset = circ - (progress / 100) * circ;
  return (
    <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.8)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 2000 }}>
      <div style={{ backgroundColor: '#1e293b', borderRadius: '16px', padding: '40px 48px', border: '1px solid #334155', textAlign: 'center' }}>
        <div style={{ position: 'relative', width: '120px', height: '120px', margin: '0 auto 20px' }}>
          <svg width="120" height="120" style={{ transform: 'rotate(-90deg)' }}>
            <circle cx="60" cy="60" r={r} fill="none" stroke="#334155" strokeWidth="8" />
            <circle cx="60" cy="60" r={r} fill="none" stroke="#22d3ee" strokeWidth="8"
              strokeDasharray={circ} strokeDashoffset={offset}
              style={{ transition: 'stroke-dashoffset 0.2s ease' }} />
          </svg>
          <div style={{ position: 'absolute', inset: 0, display: 'flex', alignItems: 'center', justifyContent: 'center', fontSize: '20px', fontWeight: 'bold', color: '#22d3ee' }}>
            {Math.round(progress)}%
          </div>
        </div>
        <div style={{ color: 'white', fontSize: '18px', fontWeight: '600', marginBottom: '8px' }}>Guardando...</div>
        <div style={{ color: '#94a3b8', fontSize: '14px' }}>Por favor espera</div>
      </div>
    </div>
  );
}

// =============================================
// MAIN APP COMPONENT
// =============================================

export default function ReconciliationTool() {
  // ---- Persistence ----
  const { saveConc, loadHistorialConc, loadConcDetalle, deleteConc,
    saveReporte, loadHistorialReportes, loadReporteDetalle, deleteReporte,
    loadConfig, savePlanes, saveClientes, saveRecargas,
    uploadDocConc, getDocsConc, downloadDocConc, deleteDocConc } = usePersistence();

  // ---- Auth State ----
  const [isAuthenticated, setIsAuthenticated] = React.useState(false);
  const [pinCode, setPinCode] = React.useState('');
  const [pinError, setPinError] = React.useState(false);

  // Cargar configuración desde Supabase al iniciar
  React.useEffect(() => {
    const initConfig = async () => {
      const config = await loadConfig();
      if (config.planes && config.planes.length > 0) {
        setConcPlanesConfig(config.planes.map(p => ({
          plan: p.plan,
          precioReseller: p.precio_reseller,
          pct: p.pct,
          bloques: p.bloques,
          margenDia: p.margen_dia,
          margenUbix: p.precio_reseller * p.pct,
          flujoUbix: p.precio_reseller + p.precio_reseller * p.pct,
          precioDia: p.precio_reseller / 30,
          flujoDia: (p.precio_reseller + p.precio_reseller * p.pct) / 30,
        })));
      }
      if (config.clientes && config.clientes.length > 0) {
        setConcClientesConfig(config.clientes.map(c => ({
          code: c.code,
          name: c.name,
          billing: c.billing,
        })));
      }
      if (config.recargas && config.recargas.length > 0) {
        const basico = config.recargas.find(r => r.tipo === 'basico');
        const global = config.recargas.find(r => r.tipo === 'global');
        if (basico && global) {
          setConcRecargaMargins({ basico: basico.margen, global: global.margen });
        }
      }
    };
    initConfig();
  }, []);

  // Configurar título y favicon del tab
  React.useEffect(() => {
    document.title = 'SAT-TR³ACK';
    
    // Crear favicon con emoji
    const favicon = document.querySelector("link[rel*='icon']") || document.createElement('link');
    favicon.type = 'image/svg+xml';
    favicon.rel = 'icon';
    favicon.href = "data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='0.9em' font-size='90'>🛰️</text></svg>";
    document.head.appendChild(favicon);
    
    // Eliminar márgenes del body para pantalla completa
    document.body.style.margin = '0';
    document.body.style.padding = '0';
    document.body.style.overflow = 'auto';
  }, []);

  // ---- Reportería State ----
  const [previousData, setPreviousData] = React.useState(null);
  const [newData, setNewData] = React.useState(null);
  const [previousSheets, setPreviousSheets] = React.useState([]);
  const [newSheets, setNewSheets] = React.useState([]);
  const [selectedPrevSheet, setSelectedPrevSheet] = React.useState('');
  const [selectedNewSheet, setSelectedNewSheet] = React.useState('');
  const [comparison, setComparison] = React.useState(null);
  const [comparisonFilter, setComparisonFilter] = React.useState('all');
  const [exchangeRate, setExchangeRate] = React.useState('');
  const [reportDate, setReportDate] = React.useState(() => { 
    const d = new Date(); 
    // Usar fecha local, no UTC
    return `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`; 
  });
  const [activeModule, setActiveModule] = React.useState('reporteria');
  const [activeTab, setActiveTab] = React.useState('upload');
  const [editedData, setEditedData] = React.useState({});
  const [prevFile, setPrevFile] = React.useState(null);
  const [newFile, setNewFile] = React.useState(null);
  const [infoModalRep, setInfoModalRep] = React.useState(null);

  // Agregar estilos CSS para placeholder, scrollbars y number inputs
  React.useEffect(() => {
    const style = document.createElement('style');
    style.textContent = `
      input[type="number"]::placeholder {
        opacity: 0.4;
        color: #94a3b8;
      }

      /* Scrollbar styling */
      ::-webkit-scrollbar {
        width: 12px;
        height: 12px;
      }

      ::-webkit-scrollbar-track {
        background: #0f172a;
        border-radius: 6px;
      }

      ::-webkit-scrollbar-thumb {
        background: #334155;
        border-radius: 6px;
        border: 2px solid #0f172a;
      }

      ::-webkit-scrollbar-thumb:hover {
        background: #22d3ee;
      }

      /* Firefox scrollbar */
      * {
        scrollbar-width: thin;
        scrollbar-color: #334155 #0f172a;
      }

      /* Number input arrows styling - ocultos por defecto */
      input[type="number"]::-webkit-inner-spin-button,
      input[type="number"]::-webkit-outer-spin-button {
        opacity: 0;
        cursor: pointer;
        transition: opacity 0.2s;
      }

      /* Mostrar flechitas al pasar mouse sobre el input */
      input[type="number"]:hover::-webkit-inner-spin-button,
      input[type="number"]:hover::-webkit-outer-spin-button {
        opacity: 1;
        filter: brightness(0.5) sepia(1) hue-rotate(180deg) saturate(2);
      }

      /* Hover sobre las flechitas */
      input[type="number"]::-webkit-inner-spin-button:hover,
      input[type="number"]::-webkit-outer-spin-button:hover {
        opacity: 1;
        filter: brightness(0.7) sepia(1) hue-rotate(175deg) saturate(3);
      }

      /* Active/click sobre las flechitas */
      input[type="number"]::-webkit-inner-spin-button:active,
      input[type="number"]::-webkit-outer-spin-button:active {
        opacity: 1;
        filter: brightness(0.9) sepia(1) hue-rotate(170deg) saturate(4);
      }
    `;
    document.head.appendChild(style);
    return () => document.head.removeChild(style);
  }, []);

    // ---- Persistence State ----
    const [currentUser, setCurrentUser] = React.useState('');
    const [historialConc, setHistorialConc] = React.useState([]);
    const [historialReportes, setHistorialReportes] = React.useState([]);
    const [showSaveModal, setShowSaveModal] = React.useState(false);
    const [showHistorialConc, setShowHistorialConc] = React.useState(false);
    const [showHistorialReportes, setShowHistorialReportes] = React.useState(false);
    const [pendingSave, setPendingSave] = React.useState(null);
    const [saveNombre, setSaveNombre] = React.useState('');
    const [loadingHistorial, setLoadingHistorial] = React.useState(false);
    const [savingModal, setSavingModal] = React.useState(false);
    const [docsConc, setDocsConc] = React.useState({});
    const [uploadingDoc, setUploadingDoc] = React.useState(null);
    const [expandedDocRow, setExpandedDocRow] = React.useState(null);
const [docsReporte, setDocsReporte] = React.useState({});
const [uploadingDocReporte, setUploadingDocReporte] = React.useState(null);
const [expandedDocRowReporte, setExpandedDocRowReporte] = React.useState(null);
  
    // ---- Conciliation State ----
    const [concFactura, setConcFactura] = React.useState(null);
    const [concBD, setConcBD] = React.useState(null);
    const [concSF, setConcSF] = React.useState(null);
    const [concFechaCorte, setConcFechaCorte] = React.useState('');
    const [concPlanesConfig, setConcPlanesConfig] = React.useState(DEFAULT_PLANES);
    const [concClientesConfig, setConcClientesConfig] = React.useState(DEFAULT_CLIENTES);
    const [concRecargaMargins, setConcRecargaMargins] = React.useState({ basico: 35.625, global: 294.828 });
    const [concResults, setConcResults] = React.useState(null);
    const [concClassified, setConcClassified] = React.useState(null);
    const [concBDSheets, setConcBDSheets] = React.useState([]);
    const [concBDSelectedSheet, setConcBDSelectedSheet] = React.useState('');
    const [concBDFile, setConcBDFile] = React.useState(null);
    const [concSFSheets, setConcSFSheets] = React.useState([]);
    const [concSFSelectedSheet, setConcSFSelectedSheet] = React.useState('');
    const [concSFFile, setConcSFFile] = React.useState(null);

  // ---- Reportería Logic ----
  const parseExcelSheets = useCallback((file, callback) => { const reader = new FileReader(); reader.onload = (e) => { const data = new Uint8Array(e.target.result); const wb = XLSX.read(data, { type: 'array', cellDates: true }); callback(wb, file.name); }; reader.readAsArrayBuffer(file); }, []);

  const loadSheet = useCallback((file, sheetName, type) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      const data = new Uint8Array(e.target.result);
      const wb = XLSX.read(data, { type: 'array', cellDates: true });
      const ws = wb.Sheets[sheetName];
      const rawData = XLSX.utils.sheet_to_json(ws, { defval: null, header: 1 });
      if (rawData.length < 2) { if (type === 'previous') setPreviousData({ data: [], sheetName, fileName: file.name }); else setNewData({ data: [], sheetName, fileName: file.name }); return; }
      const headers = rawData[0]; const colCL = 89;
      const jsonData = [];
      for (let i = 1; i < rawData.length; i++) { const row = rawData[i]; const obj = {}; headers.forEach((header, idx) => { if (header) obj[header] = row[idx] !== undefined ? row[idx] : null; }); if ((obj['Precio'] === null || obj['Precio'] === undefined || obj['Precio'] === '') && row[colCL] !== undefined && row[colCL] !== null && row[colCL] !== '') obj['Precio'] = row[colCL]; if (obj['ID'] || obj['id']) jsonData.push(obj); }
      if (type === 'previous') setPreviousData({ data: jsonData, sheetName, fileName: file.name }); else setNewData({ data: jsonData, sheetName, fileName: file.name });
    };
    reader.readAsArrayBuffer(file);
  }, []);

  const handleFileUpload = (file, type) => { parseExcelSheets(file, (wb) => { const sheets = wb.SheetNames; let autoSheet = sheets[0]; if (sheets.includes('ORIGINAL')) autoSheet = 'ORIGINAL'; else if (sheets.includes('Servicios Ubix')) autoSheet = 'Servicios Ubix'; if (type === 'previous') { setPrevFile(file); setPreviousSheets(sheets); setSelectedPrevSheet(autoSheet); loadSheet(file, autoSheet, 'previous'); } else { setNewFile(file); setNewSheets(sheets); setSelectedNewSheet(autoSheet); loadSheet(file, autoSheet, 'new'); } }); };
  const handleSheetChange = (sheetName, type) => { if (type === 'previous' && prevFile) { setSelectedPrevSheet(sheetName); loadSheet(prevFile, sheetName, 'previous'); } else if (type === 'new' && newFile) { setSelectedNewSheet(sheetName); loadSheet(newFile, sheetName, 'new'); } };

  const compareData = useCallback(() => {
    if (!previousData || !newData) return;
    const normalizeId = (id) => String(id ?? '').trim().toLowerCase().replace(/\s+/g, '');
    const prevMap = new Map(); previousData.data.forEach(row => { const nid = normalizeId(row.ID); if (nid && nid !== 'nan' && nid !== 'null' && nid !== 'undefined') prevMap.set(nid, row); });
    const newMap = new Map(); newData.data.forEach(row => { const nid = normalizeId(row.ID); if (nid && nid !== 'nan' && nid !== 'null' && nid !== 'undefined') newMap.set(nid, row); });
    const results = { newClients: [], cancellations: [], changes: [], unchanged: [] };
    const compareFields = ['Service Line', 'Modem Serie', 'Service Plan'];
    newMap.forEach((newRow, id) => { if (!prevMap.has(id)) { results.newClients.push(newRow); } else { const prevRow = prevMap.get(id); const changedFields = []; compareFields.forEach(field => { const pv = prevRow[field], nv = newRow[field]; const normalize = v => String(v||'').trim().toLowerCase().replace(/\s+/g,' '); if (pv instanceof Date && nv instanceof Date) { if (pv.getTime() !== nv.getTime()) changedFields.push({ field, oldValue: pv, newValue: nv }); } else if (normalize(pv) !== normalize(nv)) changedFields.push({ field, oldValue: pv, newValue: nv }); }); const mergedRow = { ...prevRow }; Object.keys(newRow).forEach(key => { if (newRow[key] !== null && newRow[key] !== undefined && newRow[key] !== '') mergedRow[key] = newRow[key]; }); if (changedFields.length > 0) results.changes.push({ id, prevRow, newRow: mergedRow, changedFields }); else results.unchanged.push(mergedRow); } });
    prevMap.forEach((prevRow, id) => { if (!newMap.has(id)) results.cancellations.push(prevRow); });
    setComparison(results);
    setActiveTab('comparison');
    // Preguntar si guardar
    setPendingSave({ type: 'reporte', results });
    setSaveNombre(`Reporte ${reportDate}`);
  }, [previousData, newData]);

  // Helper para normalizar fechas y evitar problemas de timezone
  const normalizeDateToLocal = (dateInput) => {
    if (!dateInput) return null;
    try {
      let d;
      if (dateInput instanceof Date) {
        d = dateInput;
      } else if (typeof dateInput === 'string') {
        // Si es formato YYYY-MM-DD, crear fecha local directamente
        if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
          const [year, month, day] = dateInput.split('-').map(Number);
          d = new Date(year, month - 1, day);
        } else {
          d = new Date(dateInput);
        }
      } else {
        return null;
      }
      
      if (isNaN(d.getTime())) return null;
      
      // Normalizar a medianoche hora local
      return new Date(d.getFullYear(), d.getMonth(), d.getDate());
    } catch {
      return null;
    }
  };

  const calculateFinVigencia = (row) => { 
    const iv = editedData[row.ID]?.['Inicio de vigencia'] || row['Inicio de vigencia']; 
    const mc = editedData[row.ID]?.['Meses contratados'] || row['Meses contratados']; 
    if (!iv || !mc || mc === 0) return null; 
    
    const startDate = normalizeDateToLocal(iv);
    if (!startDate) return null;
    
    const endDate = new Date(startDate);
    endDate.setMonth(endDate.getMonth() + Number(mc)); 
    return endDate; 
  };

  const calculateEstatus = (row) => { 
    const iv = editedData[row.ID]?.['Inicio de vigencia'] || row['Inicio de vigencia']; 
    const mc = editedData[row.ID]?.['Meses contratados'] !== undefined ? editedData[row.ID]?.['Meses contratados'] : row['Meses contratados']; 
    
    if (row['Meses contratados'] && Number(row['Meses contratados']) > 0 && Number(mc) === 0) return 'Vencido'; 
    if (!iv || iv === '' || !mc || Number(mc) === 0) return 'Sin contrato'; 
    
    try { 
      const startDate = normalizeDateToLocal(iv);
      if (!startDate) return 'Sin contrato';
      
      const endDate = new Date(startDate);
      endDate.setMonth(endDate.getMonth() + Number(mc)); 
      
      // Normalizar reportDate también
      const reportDateNormalized = normalizeDateToLocal(reportDate);
      if (!reportDateNormalized) return 'Sin contrato';
      
      return reportDateNormalized >= endDate ? 'Vencido' : 'Vigente'; 
    } catch { 
      return 'Sin contrato'; 
    } 
  };
  const formatValue = (value) => { if (value === null || value === undefined) return '(vacío)'; if (value instanceof Date) { if (isNaN(value.getTime())) return '(vacío)'; return value.toLocaleDateString('es-MX'); } return String(value); };

  const calculateReportMetrics = useCallback(() => {
    if (!comparison || !previousData) return null;
    const allCurrentClients = [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged];
    const gcv = (client, field) => { const ed = editedData[client.ID]; if (ed && ed[field] !== undefined) return ed[field]; return client[field]; };
    const calcMRR = (clients) => { let mrrUSD = 0, mrrMXN = 0; clients.forEach(c => { const p = gcv(c, 'Precio'); if (p && !isNaN(p)) { const n = Number(p); if (n < 1000) mrrUSD += n; else mrrMXN += n; } }); const r = Number(exchangeRate) || 20.50; return { mrrUSD, mrrMXN, total: mrrUSD * r + mrrMXN }; };
    const currentMRR = calcMRR(allCurrentClients), previousMRR = calcMRR(previousData.data);
    const upgrades = [], downgrades = [], renewals = [];
    comparison.changes.forEach(change => { const op = Number(change.prevRow.Precio)||0, np = Number(gcv(change.newRow,'Precio'))||0; if (op !== np && np > 0) { if (np > op) upgrades.push({...change.newRow,oldPrice:op,newPrice:np,impact:np-op}); else downgrades.push({...change.newRow,oldPrice:op,newPrice:np,impact:op-np}); } });
    
    // Normalizar reportDate para comparaciones
    const today = normalizeDateToLocal(reportDate);
    if (!today) return null;
    
    const in3M = new Date(today); 
    in3M.setMonth(in3M.getMonth()+3);
    
    const expiringThisMonth = [], expiringNext3Months = [];
    allCurrentClients.forEach(c => { 
      const fv = calculateFinVigencia(c); 
      if (fv) { 
        const eom = new Date(today.getFullYear(), today.getMonth()+1, 0); 
        if (fv >= today && fv <= eom) expiringThisMonth.push(c); 
        else if (fv > eom && fv <= in3M) expiringNext3Months.push(c); 
      } 
    });
    
    const byGrupo = {}, bySatelite = {};
    allCurrentClients.forEach(c => { const p = Number(gcv(c,'Precio'))||0, g = c.Grupo||'Sin Grupo', s = c.Satelite||'Sin Satélite', r = Number(exchangeRate)||20.50; if (!byGrupo[g]) byGrupo[g]={count:0,mrr:0}; byGrupo[g].count++; byGrupo[g].mrr += p<1000?p*r:p; if (!bySatelite[s]) bySatelite[s]={count:0,mrr:0}; bySatelite[s].count++; bySatelite[s].mrr += p<1000?p*r:p; });
    const tc = allCurrentClients.length, pc = previousData.data.length, nc = comparison.newClients.length, cc = comparison.cancellations.length;
    return { currentMRR, previousMRR, upgrades, downgrades, renewals, expiringThisMonth, expiringNext3Months, byGrupo, bySatelite, kpis: { totalClients: tc, previousClients: pc, newClientsCount: nc, canceledCount: cc, churnRate: pc > 0 ? (cc/pc)*100 : 0, growthRate: pc > 0 ? ((tc-pc)/pc)*100 : 0, arpu: tc > 0 ? currentMRR.total/tc : 0, netNewMRR: currentMRR.total - previousMRR.total }, newClientsMRR: calcMRR(comparison.newClients), cancelationsMRR: calcMRR(comparison.cancellations) };
  }, [comparison, previousData, editedData, exchangeRate, reportDate, calculateFinVigencia]);

  const formatCurrency = (value, currency = 'MXN') => { if (value === null || value === undefined) return '-'; const num = Number(value); if (isNaN(num)) return value; return `${num.toLocaleString('es-MX', { minimumFractionDigits: 2 })} ${currency}`; };

  const handlePinChange = (value) => {
    const cleaned = value.toUpperCase().slice(0, 6);
    setPinCode(cleaned);
    setPinError(false);
    if (cleaned.length === 6) {
      if (cleaned === 'RRR598') {
        setIsAuthenticated(true);
      } else {
        // Código incorrecto - mostrar error y limpiar después de 1 segundo
        setPinError(true);
        setTimeout(() => {
          setPinCode('');
          setPinError(false);
        }, 1000);
      }
    }
  };

  // Si no está autenticado, mostrar pantalla de login
  if (!isAuthenticated) {
    return (
      <div style={{ minHeight: '100vh', backgroundColor: '#0f172a', display: 'flex', alignItems: 'center', justifyContent: 'center', fontFamily: 'system-ui, -apple-system, sans-serif' }}>
        <div style={{ backgroundColor: '#1e293b', borderRadius: '16px', padding: '48px', width: '400px', maxWidth: '90%', boxShadow: '0 20px 60px rgba(0, 0, 0, 0.5)', border: '1px solid #334155' }}>
          <div style={{ textAlign: 'center', marginBottom: '32px' }}>
            <div style={{ width: '64px', height: '64px', borderRadius: '16px', background: 'linear-gradient(135deg, #3b82f6 0%, #06b6d4 50%, #8b5cf6 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: 'white', fontSize: '32px', fontWeight: 'bold', margin: '0 auto 16px', boxShadow: '0 8px 24px rgba(59, 130, 246, 0.4)', position: 'relative', overflow: 'hidden' }}>
              <div style={{ position: 'absolute', inset: 0, background: 'radial-gradient(circle at 30% 30%, rgba(255,255,255,0.3) 0%, transparent 60%)', zIndex: 1 }}></div>
              <div style={{ position: 'relative', zIndex: 2 }}>🛰️</div>
            </div>
            <h1 style={{ fontSize: '28px', fontWeight: 'bold', background: 'linear-gradient(135deg, #3b82f6, #06b6d4, #8b5cf6)', WebkitBackgroundClip: 'text', WebkitTextFillColor: 'transparent', backgroundClip: 'text', margin: '0 0 8px 0' }}>SAT-T<span style={{ background: 'none', WebkitBackgroundClip: 'unset', WebkitTextFillColor: '#ef4444', color: '#ef4444' }}>R³</span>ACK</h1>
            <p style={{ fontSize: '14px', color: '#94a3b8', margin: 0 }}>Sistema de Reportería y Conciliación</p>
          </div>
          
          <div style={{ marginBottom: '24px' }}>
            <label style={{ display: 'block', fontSize: '14px', color: '#94a3b8', marginBottom: '12px', textAlign: 'center' }}>Ingrese código de acceso</label>
            <input
              type="password"
              value={pinCode}
              onChange={(e) => handlePinChange(e.target.value)}
              placeholder="******"
              maxLength={6}
              autoFocus
              style={{
                width: '100%',
                padding: '16px',
                fontSize: '24px',
                textAlign: 'center',
                letterSpacing: '8px',
                backgroundColor: '#0f172a',
                border: `2px solid ${pinError ? '#ef4444' : '#334155'}`,
                borderRadius: '12px',
                color: '#22d3ee',
                outline: 'none',
                fontFamily: 'monospace',
                transition: 'all 0.2s',
                boxSizing: 'border-box',
                textTransform: 'uppercase'
              }}
              onFocus={(e) => !pinError && (e.target.style.borderColor = '#22d3ee')}
              onBlur={(e) => !pinError && (e.target.style.borderColor = '#334155')}
            />
            <div style={{ marginTop: '12px', textAlign: 'center' }}>
              <div style={{ display: 'flex', gap: '8px', justifyContent: 'center' }}>
                {[0, 1, 2, 3, 4, 5].map(i => (
                  <div key={i} style={{ width: '12px', height: '12px', borderRadius: '50%', backgroundColor: i < pinCode.length ? '#22d3ee' : '#334155', transition: 'all 0.2s' }}></div>
                ))}
              </div>
            </div>
          </div>
          
          <div style={{ textAlign: 'center', fontSize: '12px', color: pinError ? '#ef4444' : '#64748b' }}>
            {pinError ? '✗ Código incorrecto' : pinCode.length === 6 ? '✓ Acceso concedido' : `${6 - pinCode.length} caracteres restantes`}
          </div>
        </div>
      </div>
    );
  }

  const exportToExcel = () => {
    if (!comparison) return;
    
    const normalizeDateToLocal = (dateInput) => {
      if (!dateInput) return null;
      try {
        let d;
        if (dateInput instanceof Date) {
          d = dateInput;
        } else if (typeof dateInput === 'string') {
          if (/^\d{4}-\d{2}-\d{2}$/.test(dateInput)) {
            const [year, month, day] = dateInput.split('-').map(Number);
            d = new Date(year, month - 1, day);
          } else {
            d = new Date(dateInput);
          }
        } else {
          return null;
        }
        if (isNaN(d.getTime())) return null;
        return new Date(d.getFullYear(), d.getMonth(), d.getDate());
      } catch {
        return null;
      }
    };
    
    const allClients = [...comparison.newClients, ...comparison.changes.map(c => c.newRow), ...comparison.unchanged];
    const exportData = allClients.map(row => { 
      const ed = editedData[row.ID] || {}; 
      let precio = ed.Precio !== undefined ? ed.Precio : row.Precio; 
      if (precio !== null && precio !== undefined && precio !== '') precio = Math.round(Number(precio)*100)/100; 
      const mc = ed['Meses contratados'] !== undefined ? ed['Meses contratados'] : row['Meses contratados']; 
      const iv = ed['Inicio de vigencia'] !== undefined ? ed['Inicio de vigencia'] : row['Inicio de vigencia']; 
      
      let fv = null; 
      if (iv && mc) { 
        const startDate = normalizeDateToLocal(iv);
        if (startDate) {
          const endDate = new Date(startDate); 
          endDate.setMonth(endDate.getMonth()+Number(mc)); 
          fv = endDate;
        }
      } 
      
      let est = 'Sin contrato'; 
      if (iv && mc && Number(mc)>0) { 
        const startDate = normalizeDateToLocal(iv);
        const reportDateNorm = normalizeDateToLocal(reportDate);
        if (startDate && reportDateNorm) {
          const endDate = new Date(startDate); 
          endDate.setMonth(endDate.getMonth()+Number(mc)); 
          est = reportDateNorm >= endDate ? 'Vencido' : 'Vigente';
        }
      } 
      
      let ivd = normalizeDateToLocal(iv);
      
      return { 
        'ID': row.ID, 
        'Razon Social': row['Razon Social'], 
        'Grupo': row.Grupo, 
        'Satelite': row.Satelite, 
        'Service Line': row['Service Line'], 
        'Precio': precio, 
        'Meses contratados': mc, 
        'Inicio de vigencia': ivd, 
        'Fin de vigencia': fv, 
        'Estatus': est 
      }; 
    });
    
    const wb = XLSX.utils.book_new(); 
    const ws = XLSX.utils.json_to_sheet(exportData); 
    XLSX.utils.book_append_sheet(wb, ws, 'Servicios Ubix');
    const today = new Date(); 
    XLSX.writeFile(wb, `Reconciliacion_${today.getFullYear()}${String(today.getMonth()+1).padStart(2,'0')}${String(today.getDate()).padStart(2,'0')}.xlsx`);
  };

  

  // ---- Persistence Logic ----
  const handleSaveConfirm = async () => {
    if (!pendingSave) return;
    setShowSaveModal(false);
    setSavingModal(true);
    if (pendingSave.type === 'conc') {
      await saveConc(concFechaCorte, saveNombre, currentUser, pendingSave.results, pendingSave.classified, pendingSave.totalFacturaStarlink);
      await savePlanes(concPlanesConfig);
      await saveClientes(concClientesConfig);
      await saveRecargas(concRecargaMargins);
    } else if (pendingSave.type === 'reporte') {
      const metrics = calculateReportMetrics();
      console.log('metrics:', metrics);
      console.log('exchangeRate:', exchangeRate);
      console.log('reportDate:', reportDate);
      console.log('comparison:', pendingSave.results);
      if (metrics) await saveReporte(reportDate, saveNombre, currentUser, exchangeRate, metrics, pendingSave.results, editedData);
      else console.log('❌ metrics es null, no se guardó');
    }
    setSavingModal(false);
    setPendingSave(null);
    setSaveNombre('');
  };

  const handleOpenHistorialConc = async () => {
    setLoadingHistorial(true);
    const data = await loadHistorialConc();
    setHistorialConc(data);
    setLoadingHistorial(false);
    setShowHistorialConc(true);
  };

  const handleOpenHistorialReportes = async () => {
    setLoadingHistorial(true);
    const data = await loadHistorialReportes();
    setHistorialReportes(data);
    setLoadingHistorial(false);
    setShowHistorialReportes(true);
  };

  const handleLoadConcDetalle = async (id) => {
    const data = await loadConcDetalle(id);
    if (!data) return;

    const reviveDate = (val) => {
      if (!val) return null;
      if (val instanceof Date) return val;
      const s = String(val);
      const match = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (!match) return null;
      return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
    };

    const sitios = (data.detalle_sitios || []).map(s => ({
      ...s,
      fechaInstalacion:        reviveDate(s.fechaInstalacion),
      fechaInstalacionJulieta: reviveDate(s.fechaInstalacionJulieta),
      unionMesAnterior:        Number(s.unionMesAnterior)        || 0,
      unionMesCorriente:       Number(s.unionMesCorriente)       || 0,
      margenMesAnterior:       Number(s.margenMesAnterior)       || 0,
      margenMesCorriente:      Number(s.margenMesCorriente)      || 0,
      margenRecarga:           Number(s.margenRecarga)           || 0,
      bloquesNecesarios:       Number(s.bloquesNecesarios)       || 0,
      bloquesFacturados:       Number(s.bloquesFacturados)       || 0,
      recargas:                Number(s.recargas)                || 0,
      totalUnion:              Number(s.totalUnion)              || 0,
      unionUbixAnt:            Number(s.unionUbixAnt)            || 0,
      unionUbixCorr:           Number(s.unionUbixCorr)           || 0,
      unionJulietaAnt:         Number(s.unionJulietaAnt)         || 0,
      unionJulietaCorr:        Number(s.unionJulietaCorr)        || 0,
      unionSinFacturarAnt:     Number(s.unionSinFacturarAnt)     || 0,
      unionSinFacturarCorr:    Number(s.unionSinFacturarCorr)    || 0,
      margenUbixAnt:           Number(s.margenUbixAnt)           || 0,
      margenUbixCorr:          Number(s.margenUbixCorr)          || 0,
      margenJulietaAnt:        Number(s.margenJulietaAnt)        || 0,
      margenJulietaCorr:       Number(s.margenJulietaCorr)       || 0,
      margenSinFacturarAnt:    Number(s.margenSinFacturarAnt)    || 0,
      margenSinFacturarCorr:   Number(s.margenSinFacturarCorr)   || 0,
    }));

    const totals = sitios.reduce((acc, r) => ({
      unionUbixAnt:          acc.unionUbixAnt          + r.unionUbixAnt,
      unionUbixCorr:         acc.unionUbixCorr         + r.unionUbixCorr,
      unionJulietaAnt:       acc.unionJulietaAnt       + r.unionJulietaAnt,
      unionJulietaCorr:      acc.unionJulietaCorr      + r.unionJulietaCorr,
      unionSinFacturarAnt:   acc.unionSinFacturarAnt   + r.unionSinFacturarAnt,
      unionSinFacturarCorr:  acc.unionSinFacturarCorr  + r.unionSinFacturarCorr,
      margenUbixAnt:         acc.margenUbixAnt         + r.margenUbixAnt,
      margenUbixCorr:        acc.margenUbixCorr        + r.margenUbixCorr,
      margenJulietaAnt:      acc.margenJulietaAnt      + r.margenJulietaAnt,
      margenJulietaCorr:     acc.margenJulietaCorr     + r.margenJulietaCorr,
      margenSinFacturarAnt:  acc.margenSinFacturarAnt  + r.margenSinFacturarAnt,
      margenSinFacturarCorr: acc.margenSinFacturarCorr + r.margenSinFacturarCorr,
      totalUnion:            acc.totalUnion            + r.totalUnion,
      totalMargenRecarga:    acc.totalMargenRecarga     + r.margenRecarga,
    }), {
      unionUbixAnt:0, unionUbixCorr:0, unionJulietaAnt:0, unionJulietaCorr:0,
      unionSinFacturarAnt:0, unionSinFacturarCorr:0, margenUbixAnt:0, margenUbixCorr:0,
      margenJulietaAnt:0, margenJulietaCorr:0, margenSinFacturarAnt:0, margenSinFacturarCorr:0,
      totalUnion:0, totalMargenRecarga:0,
    });

    setConcFechaCorte(data.fecha_corte);
    setConcResults({
      results: sitios,
      totalUnion:         Number(data.total_union),
      totalSitios:        Number(data.total_sitios),
      totalMargenRecarga: Number(data.total_margen_recarga),
    });
    setConcClassified({ classified: sitios, totals });
    setConcFactura({
      rows: [],
      fileName: `Historial ${data.fecha_corte}`,
      total: Number(data.total_sitios),
      totalFacturaStarlink: data.total_factura_starlink ? Number(data.total_factura_starlink) : null,
    });
    setShowHistorialConc(false);
    setActiveModule('conciliacion');
    setActiveTab('conc-report');
  };

  const handleDeleteConc = async (id) => {
    if (!window.confirm('¿Eliminar este registro del historial?')) return;
    await deleteConc(id);
    const data = await loadHistorialConc();
    setHistorialConc(data);
  };

  const handleToggleDocsRow = async (concId) => {
    if (expandedDocRow === concId) {
      setExpandedDocRow(null);
      return;
    }
    setExpandedDocRow(concId);
    if (!docsConc[concId]) {
      const docs = await getDocsConc(concId);
      setDocsConc(prev => ({ ...prev, [concId]: docs }));
    }
  };

  const handleUploadDoc = async (concId, file) => {
    if (!file) return;
    setUploadingDoc(concId);
    const path = await uploadDocConc(concId, file);
    if (path) {
      const docs = await getDocsConc(concId);
      setDocsConc(prev => ({ ...prev, [concId]: docs }));
    }
    setUploadingDoc(null);
  };

  const handleDeleteDoc = async (concId, path, fileName) => {
    if (!window.confirm(`¿Eliminar "${fileName}"?`)) return;
    await deleteDocConc(path);
    const docs = await getDocsConc(concId);
    setDocsConc(prev => ({ ...prev, [concId]: docs }));
  };

  const handleToggleDocsRowReporte = async (reporteId) => {
    if (expandedDocRowReporte === reporteId) {
      setExpandedDocRowReporte(null);
      return;
    }
    setExpandedDocRowReporte(reporteId);
    if (!docsReporte[reporteId]) {
      const docs = await getDocsConc(reporteId);
      setDocsReporte(prev => ({ ...prev, [reporteId]: docs }));
    }
  };

  const handleUploadDocReporte = async (reporteId, file) => {
    if (!file) return;
    setUploadingDocReporte(reporteId);
    const path = await uploadDocConc(reporteId, file);
    if (path) {
      const docs = await getDocsConc(reporteId);
      setDocsReporte(prev => ({ ...prev, [reporteId]: docs }));
    }
    setUploadingDocReporte(null);
  };

  const handleDeleteDocReporte = async (reporteId, path, fileName) => {
    if (!window.confirm(`¿Eliminar "${fileName}"?`)) return;
    await deleteDocConc(path);
    const docs = await getDocsConc(reporteId);
    setDocsReporte(prev => ({ ...prev, [reporteId]: docs }));
  };

  const handleLoadReporteDetalle = async (id) => {
    const data = await loadReporteDetalle(id);
    if (!data) return;

    const detalle = data.detalle || {};

    const restoredComparison = {
      newClients: detalle.newClients || [],
      cancellations: detalle.cancellations || [],
      changes: (detalle.changes || []).map(c => ({
        id: c.id,
        changedFields: c.changedFields || [],
        prevRow: c.newRow,
        newRow: c.newRow,
      })),
      unchanged: detalle.unchanged || [],
    };

    setComparison(restoredComparison);
    setEditedData(detalle.editedData || {});
    setExchangeRate(data.tipo_cambio || '');
    setReportDate(data.fecha_reporte || '');
    // previousData mock para que calculateReportMetrics no regrese null
    const allRows = [
      ...(detalle.newClients || []),
      ...(detalle.changes || []).map(c => c.newRow),
      ...(detalle.unchanged || []),
    ];
    setPreviousData({ data: allRows, fileName: `Historial ${data.fecha_reporte}` });
    setNewData({ data: allRows, fileName: `Historial ${data.fecha_reporte}` });
    setShowHistorialReportes(false);
    setActiveModule('reporteria');
    setActiveTab('reports');
  };

  const handleDeleteReporte = async (id) => {
    if (!window.confirm('¿Eliminar este registro del historial?')) return;
    await deleteReporte(id);
    const data = await loadHistorialReportes();
    setHistorialReportes(data);
  };

  // ---- Conciliation Logic ----
  const handleRunConciliation = () => {
    if (!concFactura || !concBD || !concFechaCorte) return;
    const results = runConciliation(concFactura.rows, concBD.rows, concPlanesConfig, concFechaCorte, concRecargaMargins);
    setConcResults(results);
    const classified = classifyBilling(results.results, concClientesConfig, concSF ? concSF.rows : [], concFechaCorte);
    setConcClassified(classified);
    setActiveTab('conc-results');
    // Solo preparar, no mostrar modal automáticamente
    const totalFacturaStarlink = concFactura.rows.reduce((sum, row) => {
      if (isSkipRow(row['Product Description'])) return sum;
      return sum + (Number(row['Sub Total']) || 0);
    }, 0);
    setPendingSave({ type: 'conc', results, classified, totalFacturaStarlink });
    setSaveNombre(`Conciliación ${concFechaCorte}`);
  };

  // ---- Styles ----
  const styles = {
    container: { minHeight: '100vh', backgroundColor: '#0f172a', color: '#e2e8f0', fontFamily: 'system-ui, -apple-system, sans-serif', padding: '20px', display: 'flex', flexDirection: 'column', margin: 0, overflowY: 'auto' },
    header: { borderBottom: '1px solid #334155', paddingBottom: '20px', marginBottom: '20px' },
    headerTitle: { display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '16px' },
    logo: { width: '48px', height: '48px', borderRadius: '12px', background: 'linear-gradient(135deg, #3b82f6 0%, #06b6d4 50%, #8b5cf6 100%)', display: 'flex', alignItems: 'center', justifyContent: 'center', color: 'white', fontSize: '24px', fontWeight: 'bold', boxShadow: '0 4px 12px rgba(59, 130, 246, 0.4)', position: 'relative', overflow: 'hidden' },
    title: { fontSize: '28px', fontWeight: 'bold', background: 'linear-gradient(135deg, #3b82f6, #06b6d4, #8b5cf6)', WebkitBackgroundClip: 'text', WebkitTextFillColor: 'transparent', backgroundClip: 'text', margin: 0 },
    subtitle: { fontSize: '14px', color: '#94a3b8', margin: 0 },
    controls: { display: 'flex', gap: '16px', marginTop: '16px', flexWrap: 'wrap' },
    controlGroup: { display: 'flex', alignItems: 'center', gap: '8px', backgroundColor: '#1e293b', padding: '8px 12px', borderRadius: '8px' },
    label: { fontSize: '12px', color: '#94a3b8' },
    input: { backgroundColor: 'transparent', border: 'none', color: '#22d3ee', fontSize: '14px', width: '120px', outline: 'none' },
    numberInput: { backgroundColor: 'transparent', border: 'none', color: '#22d3ee', fontSize: '14px', width: '80px', outline: 'none' },
    numberInputEmpty: { backgroundColor: 'transparent', border: 'none', color: '#ef4444', fontSize: '14px', width: '80px', outline: 'none' },
    modules: { display: 'flex', gap: '12px', marginTop: '24px', marginBottom: '20px', borderBottom: '2px solid #334155', paddingBottom: '0' },
    module: { padding: '14px 32px', borderRadius: '8px 8px 0 0', border: 'none', cursor: 'pointer', fontSize: '16px', fontWeight: '600', transition: 'all 0.3s', marginBottom: '-2px' },
    moduleActive: { background: 'linear-gradient(135deg, #3b82f6, #06b6d4)', color: 'white', borderBottom: '3px solid #22d3ee' },
    moduleInactive: { backgroundColor: 'transparent', color: '#64748b', borderBottom: '3px solid transparent' },
    tabs: { display: 'flex', gap: '6px', marginTop: '16px', paddingLeft: '20px', flexWrap: 'wrap' },
    tab: { padding: '8px 16px', borderRadius: '6px', border: '1px solid transparent', cursor: 'pointer', fontSize: '13px', fontWeight: '500', transition: 'all 0.2s', backgroundColor: '#1e293b' },
    tabActive: { backgroundColor: '#334155', color: '#22d3ee', borderColor: '#22d3ee' },
    tabInactive: { backgroundColor: '#1e293b', color: '#64748b', borderColor: 'transparent' },
    tabDisabled: { backgroundColor: '#0f172a', color: '#334155', cursor: 'not-allowed', borderColor: 'transparent' },
    uploadGrid: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(300px, 1fr))', gap: '20px', marginTop: '20px' },
    uploadCard: { border: '2px dashed #334155', borderRadius: '12px', padding: '40px 20px', textAlign: 'center', cursor: 'pointer', position: 'relative', backgroundColor: '#1e293b' },
    uploadCardSuccess: { borderColor: '#22d3ee', backgroundColor: 'rgba(34, 211, 238, 0.1)' },
    compareBtn: { display: 'block', margin: '30px auto', padding: '16px 40px', background: 'linear-gradient(135deg, #06b6d4, #3b82f6)', color: 'white', border: 'none', borderRadius: '12px', fontSize: '16px', fontWeight: 'bold', cursor: 'pointer' },
    summaryGrid: { display: 'grid', gridTemplateColumns: 'repeat(auto-fit, minmax(150px, 1fr))', gap: '16px', marginBottom: '24px' },
    summaryCard: { padding: '16px', borderRadius: '12px', border: '1px solid', cursor: 'pointer', transition: 'all 0.2s' },
    section: { backgroundColor: '#1e293b', borderRadius: '12px', marginBottom: '16px', overflow: 'hidden' },
    sectionHeader: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '16px', borderBottom: '1px solid #334155' },
    sectionTitle: { display: 'flex', alignItems: 'center', gap: '8px', fontSize: '16px', fontWeight: '600', color: 'white' },
    sectionContent: { padding: '16px', maxHeight: '400px', overflowY: 'auto' },
    clientRow: { display: 'flex', justifyContent: 'space-between', alignItems: 'center', padding: '12px 0', borderBottom: '1px solid #334155' },
    clientId: { fontFamily: 'monospace', color: '#22d3ee' },
    clientName: { color: '#e2e8f0', marginLeft: '8px' },
    changeRow: { padding: '16px 0', borderBottom: '1px solid #334155' },
    changeDetail: { display: 'flex', alignItems: 'center', gap: '8px', fontSize: '14px', marginTop: '8px', marginLeft: '16px', flexWrap: 'wrap' },
    changeOld: { color: '#ef4444', textDecoration: 'line-through' },
    changeNew: { color: '#10b981' },
    mainContent: { flex: '1' },
    footer: { marginTop: 'auto', paddingTop: '20px', paddingBottom: '20px', borderTop: '1px solid #1e293b', textAlign: 'center' },
    footerText: { fontSize: '11px', color: '#475569', fontWeight: '400', letterSpacing: '0.5px' },
    fileInput: { position: 'absolute', inset: 0, opacity: 0, cursor: 'pointer' },
  };

  return (
    <div style={styles.container}>
      <header style={styles.header}>
        <div style={styles.headerTitle}>
          <div style={styles.logo}><div style={{ position: 'absolute', inset: 0, background: 'radial-gradient(circle at 30% 30%, rgba(255,255,255,0.3) 0%, transparent 60%)', zIndex: 1 }}></div><div style={{ position: 'relative', zIndex: 2 }}>🛰️</div></div>
          <div><h1 style={styles.title}>SAT-T<span style={{ background: 'none', WebkitTextFillColor: '#ef4444', color: '#ef4444' }}>R³</span>ACK</h1><p style={styles.subtitle}>Sistema de Reportería y Conciliación</p></div>
        </div>
        <nav style={{ ...styles.modules, justifyContent: 'space-between', alignItems: 'center' }}>
          <div style={{ display: 'flex', gap: '12px' }}>
            {[{id:'reporteria',label:'Reportería'},{id:'conciliacion',label:'Conciliación'}].map(m=>(
              <button key={m.id} onClick={()=>{setActiveModule(m.id);if(m.id==='reporteria')setActiveTab('upload');else setActiveTab('conc-upload');}} style={{...styles.module,...(activeModule===m.id?styles.moduleActive:styles.moduleInactive)}}>{m.label}</button>
            ))}
          </div>
          <div style={{ display: 'flex', gap: '8px', paddingBottom: '2px' }}>
            <button onClick={handleOpenHistorialReportes} style={{ padding: '8px 14px', backgroundColor: '#1e293b', color: '#94a3b8', border: '1px solid #334155', borderRadius: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: '500', display: 'flex', alignItems: 'center', gap: '6px' }}>
              📊 Historial Reportería
            </button>
            <button onClick={handleOpenHistorialConc} style={{ padding: '8px 14px', backgroundColor: '#1e293b', color: '#94a3b8', border: '1px solid #334155', borderRadius: '8px', cursor: 'pointer', fontSize: '12px', fontWeight: '500', display: 'flex', alignItems: 'center', gap: '6px' }}>
              📋 Historial Conciliación
            </button>
          </div>
        </nav>
        {activeModule === 'reporteria' && (
          <>
            <div style={styles.controls}>
              <div style={styles.controlGroup}><span style={styles.label}>Fecha del Reporte:</span><input type="date" value={reportDate} onChange={e=>setReportDate(e.target.value)} style={styles.input} /></div>
              <div style={styles.controlGroup}><span style={styles.label}>TC USD/MXN:</span><input type="number" value={exchangeRate} onChange={e=>setExchangeRate(e.target.value===''?'':Number(e.target.value))} step="0.01" placeholder="20.50" style={{...styles.numberInput, borderColor: exchangeRate === '' ? '#ef4444' : '#334155', border: '1px solid'}} /></div>
            </div>
            <nav style={styles.tabs}>
              {[{id:'upload',label:'Cargar Archivos',icon:'↑',disabled:false},{id:'comparison',label:'Comparación',icon:'⇄',disabled:!comparison},{id:'editor',label:'Editar Datos',icon:'✎',disabled:!comparison},{id:'reports',label:'Reportes',icon:'◈',disabled:!comparison}].map(tab=>(
                <button key={tab.id} onClick={()=>!tab.disabled&&setActiveTab(tab.id)} disabled={tab.disabled} style={{...styles.tab,...(activeTab===tab.id?styles.tabActive:tab.disabled?styles.tabDisabled:styles.tabInactive)}}><span style={{display:'inline-flex',alignItems:'center',gap:'6px'}}><span style={{fontSize:'16px',opacity:0.8}}>{tab.icon}</span><span>{tab.label}</span></span></button>
              ))}
            </nav>
          </>
        )}
        {activeModule === 'conciliacion' && (
          <>
            <div style={styles.controls}>
              <div style={styles.controlGroup}><span style={styles.label}>Fecha de Corte:</span><input type="date" value={concFechaCorte} onChange={e => setConcFechaCorte(e.target.value)} style={{...styles.input, borderColor: !concFechaCorte ? '#ef4444' : '#334155', border: '1px solid'}} /></div>
            </div>
            <nav style={styles.tabs}>
              {[{id:'conc-upload',label:'Cargar Datos',icon:'↑',disabled:false},{id:'conc-config',label:'Configuración',icon:'⚙',disabled:false},{id:'conc-results',label:'Conciliación',icon:'⇄',disabled:!concResults},{id:'conc-report',label:'Reporte Final',icon:'◈',disabled:!concClassified}].map(tab=>(
                <button key={tab.id} onClick={()=>!tab.disabled&&setActiveTab(tab.id)} disabled={tab.disabled} style={{...styles.tab,...(activeTab===tab.id?styles.tabActive:tab.disabled?styles.tabDisabled:styles.tabInactive)}}><span style={{display:'inline-flex',alignItems:'center',gap:'6px'}}><span style={{fontSize:'16px',opacity:0.8}}>{tab.icon}</span><span>{tab.label}</span></span></button>
              ))}
            </nav>
          </>
        )}
      </header>

      <main style={styles.mainContent}>
        {/* ===== REPORTERÍA MODULE ===== */}
        {activeTab === 'upload' && activeModule === 'reporteria' && (
          <div>
            <div style={styles.uploadGrid}>
            <div style={{position:'relative'}}><button onClick={e=>{e.stopPropagation();e.preventDefault();setInfoModalRep('mesAnterior');}} style={{position:'absolute',top:'10px',right:'10px',zIndex:10,width:'22px',height:'22px',borderRadius:'50%',backgroundColor:'#334155',color:'#94a3b8',border:'1px solid #475569',cursor:'pointer',fontSize:'12px',fontWeight:'bold',display:'flex',alignItems:'center',justifyContent:'center'}}>i</button><div style={{...styles.uploadCard,...(previousData?styles.uploadCardSuccess:{})}}>{!previousData&&<input type="file" accept=".xlsx,.xls" onChange={e=>e.target.files[0]&&handleFileUpload(e.target.files[0],'previous')} style={styles.fileInput}/>}<div style={{fontSize:'40px',marginBottom:'16px'}}>{previousData?'✅':'📊'}</div><div style={{fontSize:'18px',fontWeight:'600',color:'white',marginBottom:'8px'}}>Archivo del Mes Anterior</div><div style={{fontSize:'12px',color:'#94a3b8'}}>Excel con información contractual por sitio</div>{previousData&&<div style={{fontSize:'12px',color:'#22d3ee',marginTop:'8px'}}>✓ {previousData.fileName} • {previousData.data.length} registros<br/><button onClick={()=>{setPreviousData(null);setPrevFile(null);}} style={{marginTop:'8px',padding:'4px 8px',backgroundColor:'#334155',color:'#94a3b8',border:'none',borderRadius:'4px',fontSize:'11px',cursor:'pointer'}}>Cambiar</button></div>}</div>{previousData&&previousSheets.length>0&&<div style={{marginTop:'12px',padding:'12px',backgroundColor:'#1e293b',borderRadius:'8px'}}><select value={selectedPrevSheet} onChange={e=>handleSheetChange(e.target.value,'previous')} style={{backgroundColor:'#0f172a',color:'#22d3ee',border:'1px solid #334155',borderRadius:'6px',padding:'8px 12px',fontSize:'13px',cursor:'pointer',width:'100%'}}>{previousSheets.map(s=><option key={s} value={s}>{s}</option>)}</select></div>}</div>
            <div style={{position:'relative'}}><button onClick={e=>{e.stopPropagation();e.preventDefault();setInfoModalRep('mesNuevo');}} style={{position:'absolute',top:'10px',right:'10px',zIndex:10,width:'22px',height:'22px',borderRadius:'50%',backgroundColor:'#334155',color:'#94a3b8',border:'1px solid #475569',cursor:'pointer',fontSize:'12px',fontWeight:'bold',display:'flex',alignItems:'center',justifyContent:'center'}}>i</button><div style={{...styles.uploadCard,...(newData?styles.uploadCardSuccess:{})}}>{!newData&&<input type="file" accept=".xlsx,.xls" onChange={e=>e.target.files[0]&&handleFileUpload(e.target.files[0],'new')} style={styles.fileInput}/>}<div style={{fontSize:'40px',marginBottom:'16px'}}>{newData?'✅':'📈'}</div><div style={{fontSize:'18px',fontWeight:'600',color:'white',marginBottom:'8px'}}>Corte del Mes Nuevo</div><div style={{fontSize:'12px',color:'#94a3b8'}}>Copia BD Operativa Servicios Ubix</div>{newData&&<div style={{fontSize:'12px',color:'#22d3ee',marginTop:'8px'}}>✓ {newData.fileName} • {newData.data.length} registros<br/><button onClick={()=>{setNewData(null);setNewFile(null);}} style={{marginTop:'8px',padding:'4px 8px',backgroundColor:'#334155',color:'#94a3b8',border:'none',borderRadius:'4px',fontSize:'11px',cursor:'pointer'}}>Cambiar</button></div>}</div>{newData&&newSheets.length>0&&<div style={{marginTop:'12px',padding:'12px',backgroundColor:'#1e293b',borderRadius:'8px'}}><select value={selectedNewSheet} onChange={e=>handleSheetChange(e.target.value,'new')} style={{backgroundColor:'#0f172a',color:'#22d3ee',border:'1px solid #334155',borderRadius:'6px',padding:'8px 12px',fontSize:'13px',cursor:'pointer',width:'100%'}}>{newSheets.map(s=><option key={s} value={s}>{s}</option>)}</select></div>}</div>
            </div>
            {previousData && newData && <button onClick={compareData} style={styles.compareBtn}>🔍 Comparar Archivos</button>}
          {infoModalRep && <InfoModal docKey={infoModalRep} onClose={() => setInfoModalRep(null)} />}
          </div>
        )}

        {activeTab === 'comparison' && comparison && (
          <div>
            <div style={styles.summaryGrid}>
              {[{key:'new',icon:'🆕',count:comparison.newClients.length,label:'Nuevos',color:'#10b981',bg:'rgba(16,185,129,0.1)',bc:'rgba(16,185,129,0.3)'},{key:'cancellations',icon:'❌',count:comparison.cancellations.length,label:'Cancelaciones',color:'#ef4444',bg:'rgba(239,68,68,0.1)',bc:'rgba(239,68,68,0.3)'},{key:'changes',icon:'🔄',count:comparison.changes.length,label:'Cambios',color:'#f59e0b',bg:'rgba(245,158,11,0.1)',bc:'rgba(245,158,11,0.3)'},{key:'unchanged',icon:'✓',count:comparison.unchanged.length,label:'Sin Cambios',color:'#94a3b8',bg:'rgba(100,116,139,0.1)',bc:'rgba(100,116,139,0.3)'}].map(s=>(
                <div key={s.key} onClick={()=>setComparisonFilter(s.key)} style={{...styles.summaryCard,backgroundColor:s.bg,borderColor:comparisonFilter===s.key?s.color:s.bc,transform:comparisonFilter===s.key?'scale(1.02)':'scale(1)'}}><div style={{fontSize:'24px'}}>{s.icon}</div><div style={{fontSize:'32px',fontWeight:'bold',marginTop:'8px',color:s.color}}>{s.count}</div><div style={{fontSize:'14px',color:'#94a3b8',marginTop:'4px'}}>{s.label}</div></div>
              ))}
            </div>
            {comparisonFilter!=='all'&&<div style={{display:'flex',alignItems:'center',justifyContent:'space-between',padding:'12px 16px',backgroundColor:'#1e293b',borderRadius:'8px',marginBottom:'16px'}}><span style={{color:'#94a3b8'}}>Filtrando: <strong style={{color:'#22d3ee'}}>{comparisonFilter==='new'?'Nuevos':comparisonFilter==='cancellations'?'Cancelaciones':comparisonFilter==='changes'?'Cambios':'Sin Cambios'}</strong></span><button onClick={()=>setComparisonFilter('all')} style={{padding:'6px 12px',backgroundColor:'#334155',color:'#94a3b8',border:'none',borderRadius:'6px',cursor:'pointer',fontSize:'13px'}}>✕ Mostrar Todo</button></div>}
            {(comparisonFilter==='all'||comparisonFilter==='new')&&comparison.newClients.length>0&&<div style={styles.section}><div style={styles.sectionHeader}><div style={styles.sectionTitle}><span>🆕</span><span>Nuevos ({comparison.newClients.length})</span></div></div><div style={styles.sectionContent}>{comparison.newClients.map((c,i)=>(<div key={i} style={styles.clientRow}><div><span style={styles.clientId}>{c.ID}</span><span style={styles.clientName}>{c['Razon Social']||'-'}</span></div></div>))}</div></div>}
            {(comparisonFilter==='all'||comparisonFilter==='cancellations')&&comparison.cancellations.length>0&&<div style={styles.section}><div style={styles.sectionHeader}><div style={styles.sectionTitle}><span>❌</span><span>Cancelaciones ({comparison.cancellations.length})</span></div></div><div style={styles.sectionContent}>{comparison.cancellations.map((c,i)=>(<div key={i} style={styles.clientRow}><div><span style={styles.clientId}>{c.ID}</span><span style={styles.clientName}>{c['Razon Social']||'-'}</span></div></div>))}</div></div>}
            {(comparisonFilter==='all'||comparisonFilter==='changes')&&comparison.changes.length>0&&<div style={styles.section}><div style={styles.sectionHeader}><div style={styles.sectionTitle}><span>🔄</span><span>Cambios ({comparison.changes.length})</span></div></div><div style={styles.sectionContent}>{comparison.changes.map((ch,i)=>(<div key={i} style={styles.changeRow}><div><span style={styles.clientId}>{ch.id}</span><span style={styles.clientName}>{ch.newRow['Razon Social']||'-'}</span></div>{ch.changedFields.map((cf,ci)=>(<div key={ci} style={styles.changeDetail}><span style={{color:'#64748b',width:'150px'}}>{cf.field}:</span><span style={styles.changeOld}>{formatValue(cf.oldValue)}</span><span style={{color:'#64748b'}}>→</span><span style={styles.changeNew}>{formatValue(cf.newValue)}</span></div>))}</div>))}</div></div>}
          </div>
        )}

        {activeTab === 'editor' && comparison && <EditorTab comparison={comparison} previousData={previousData} editedData={editedData} setEditedData={setEditedData} calculateEstatus={calculateEstatus} calculateFinVigencia={calculateFinVigencia} formatValue={formatValue} reportDate={reportDate} onExport={exportToExcel} />}
        {activeTab === 'reports' && comparison && <ReportsTab metrics={calculateReportMetrics()} formatCurrency={formatCurrency} formatDateDisplay={d=>{if(!d)return'-';try{const x=new Date(d);if(isNaN(x.getTime()))return'-';return x.toLocaleDateString('es-MX');}catch{return'-';}}} reportDate={reportDate} comparison={comparison} editedData={editedData} exchangeRate={exchangeRate} onSave={() => { setPendingSave({ type: 'reporte', results: comparison }); setSaveNombre(`Reporte ${reportDate}`); setShowSaveModal(true); }} />}

        {/* ===== CONCILIACIÓN MODULE ===== */}
        {activeTab === 'conc-upload' && <ConcUploadTab concFactura={concFactura} concBD={concBD} concSF={concSF} setConcFactura={setConcFactura} setConcBD={setConcBD} setConcSF={setConcSF} concFechaCorte={concFechaCorte} setConcFechaCorte={setConcFechaCorte} onRunConciliation={handleRunConciliation} concBDSheets={concBDSheets} setConcBDSheets={setConcBDSheets} concBDSelectedSheet={concBDSelectedSheet} setConcBDSelectedSheet={setConcBDSelectedSheet} concBDFile={concBDFile} setConcBDFile={setConcBDFile} concSFSheets={concSFSheets} setConcSFSheets={setConcSFSheets} concSFSelectedSheet={concSFSelectedSheet} setConcSFSelectedSheet={setConcSFSelectedSheet} concSFFile={concSFFile} setConcSFFile={setConcSFFile} />}
        {activeTab === 'conc-config' && 
  <ConcConfigTab 
    planesConfig={concPlanesConfig} 
    setPlanesConfig={setConcPlanesConfig} 
    clientesConfig={concClientesConfig} 
    setClientesConfig={setConcClientesConfig} 
    recargaMargins={concRecargaMargins} 
    setRecargaMargins={setConcRecargaMargins}
    onSaveConfig={async () => {
      await savePlanes(concPlanesConfig);
      await saveClientes(concClientesConfig);
      await saveRecargas(concRecargaMargins);
    }}
  />
}
        {activeTab === 'conc-results' && <ConcResultsTab concResults={concResults} concFechaCorte={concFechaCorte} concFactura={concFactura} onSave={() => setShowSaveModal(true)} />}
        {activeTab === 'conc-report' && <ConcReporteTab classifiedData={concClassified} concFechaCorte={concFechaCorte} concResults={concResults} planesConfig={concPlanesConfig} />}
      </main>

      <footer style={styles.footer}><div style={styles.footerText}>Powered by RRR since 2026</div></footer>

      {/* ===== MODAL GUARDAR ===== */}
      {showSaveModal && (
        <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.7)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ backgroundColor: '#1e293b', borderRadius: '16px', padding: '32px', width: '440px', border: '1px solid #334155', boxShadow: '0 20px 60px rgba(0,0,0,0.5)' }}>
            <h3 style={{ color: 'white', fontSize: '18px', fontWeight: '600', marginBottom: '8px' }}>💾 ¿Guardar en historial?</h3>
            <p style={{ color: '#94a3b8', fontSize: '14px', marginBottom: '24px' }}>Guarda este resultado para consultarlo después desde cualquier dispositivo.</p>
            <div style={{ marginBottom: '16px' }}>
              <label style={{ fontSize: '12px', color: '#94a3b8', display: 'block', marginBottom: '6px' }}>Nombre / descripción</label>
              <input
                type="text"
                value={saveNombre}
                onChange={e => setSaveNombre(e.target.value)}
                style={{ width: '100%', padding: '10px 12px', backgroundColor: '#0f172a', border: '1px solid #334155', borderRadius: '8px', color: 'white', fontSize: '14px', outline: 'none', boxSizing: 'border-box' }}
              />
            </div>
            <div style={{ marginBottom: '24px' }}>
              <label style={{ fontSize: '12px', color: '#94a3b8', display: 'block', marginBottom: '6px' }}>Tu nombre (opcional)</label>
              <input
                type="text"
                value={currentUser}
                onChange={e => setCurrentUser(e.target.value)}
                placeholder="ej. Raul"
                style={{ width: '100%', padding: '10px 12px', backgroundColor: '#0f172a', border: '1px solid #334155', borderRadius: '8px', color: 'white', fontSize: '14px', outline: 'none', boxSizing: 'border-box' }}
              />
            </div>
            <div style={{ display: 'flex', gap: '12px' }}>
              <button onClick={handleSaveConfirm} style={{ flex: 1, padding: '12px', background: 'linear-gradient(135deg, #10b981, #059669)', color: 'white', border: 'none', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer' }}>
                💾 Guardar
              </button>
              <button onClick={() => { setShowSaveModal(false); setPendingSave(null); }} style={{ flex: 1, padding: '12px', backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer' }}>
                No guardar
              </button>
            </div>
          </div>
        </div>
      )}

      {/* ===== HISTORIAL CONCILIACIÓN ===== */}
      {showHistorialConc && (
        <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.7)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ backgroundColor: '#1e293b', borderRadius: '16px', padding: '32px', width: '900px', maxWidth: '95%', maxHeight: '80vh', border: '1px solid #334155', boxShadow: '0 20px 60px rgba(0,0,0,0.5)', display: 'flex', flexDirection: 'column' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ color: 'white', fontSize: '18px', fontWeight: '600', margin: 0 }}>📋 Historial de Conciliaciones</h3>
              <button onClick={() => { setShowHistorialConc(false); setExpandedDocRow(null); }} style={{ backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '8px', padding: '8px 16px', cursor: 'pointer', fontSize: '13px' }}>✕ Cerrar</button>
            </div>
            {loadingHistorial ? (
              <div style={{ textAlign: 'center', color: '#94a3b8', padding: '40px' }}>Cargando...</div>
            ) : historialConc.length === 0 ? (
              <div style={{ textAlign: 'center', color: '#94a3b8', padding: '40px' }}>No hay conciliaciones guardadas aún.</div>
            ) : (
              <div style={{ overflowY: 'auto' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                  <thead>
                    <tr>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Nombre</th>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Fecha Corte</th>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Ejecutado por</th>
                      <th style={{ textAlign: 'right', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Sitios</th>
                      <th style={{ textAlign: 'right', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Total Union</th>
                      <th style={{ textAlign: 'center', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Acciones</th>
                    </tr>
                  </thead>
                  <tbody>
                    {historialConc.map((h, i) => (
                      <React.Fragment key={h.id}>
                        <tr style={{ backgroundColor: i % 2 === 0 ? 'transparent' : 'rgba(15,23,42,0.5)' }}>
                          <td style={{ padding: '10px 8px', color: '#e2e8f0' }}>{h.nombre || '-'}</td>
                          <td style={{ padding: '10px 8px', color: '#22d3ee', fontFamily: 'monospace' }}>{h.fecha_corte}</td>
                          <td style={{ padding: '10px 8px', color: '#94a3b8' }}>{h.ejecutado_por || '-'}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'right', color: '#e2e8f0' }}>{h.total_sitios}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'right', color: '#10b981' }}>{fmtMXN(h.total_union)}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'center' }}>
                            <button onClick={() => handleToggleDocsRow(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: expandedDocRow === h.id ? 'rgba(245,158,11,0.3)' : 'rgba(245,158,11,0.15)', color: '#f59e0b', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px', marginRight: '6px' }}>
                              📎 {docsConc[h.id]?.length > 0 ? docsConc[h.id].length : ''}
                            </button>
                            <button onClick={() => handleLoadConcDetalle(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: 'rgba(34,211,238,0.2)', color: '#22d3ee', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px', marginRight: '6px' }}>Ver</button>
                            <button onClick={() => handleDeleteConc(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: 'rgba(239,68,68,0.2)', color: '#ef4444', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px' }}>Eliminar</button>
                          </td>
                        </tr>
                        {expandedDocRow === h.id && (
                          <tr>
                            <td colSpan={6} style={{ padding: '0 8px 12px 32px', backgroundColor: 'rgba(15,23,42,0.8)' }}>
                              <div style={{ borderLeft: '2px solid #f59e0b', paddingLeft: '16px', paddingTop: '12px' }}>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '10px' }}>
                                  <span style={{ color: '#94a3b8', fontSize: '12px' }}>📎 Documentos adjuntos</span>
                                  <label style={{ padding: '4px 10px', backgroundColor: 'rgba(16,185,129,0.2)', color: '#10b981', border: '1px dashed #10b981', borderRadius: '4px', cursor: 'pointer', fontSize: '12px' }}>
                                    {uploadingDoc === h.id ? '⏳ Subiendo...' : '+ Adjuntar Excel/CSV'}
                                    <input type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }}
                                      onChange={e => e.target.files[0] && handleUploadDoc(h.id, e.target.files[0])}
                                      disabled={uploadingDoc === h.id} />
                                  </label>
                                </div>
                                {!docsConc[h.id] || docsConc[h.id].length === 0 ? (
                                  <div style={{ color: '#475569', fontSize: '12px', fontStyle: 'italic' }}>Sin documentos adjuntos</div>
                                ) : (
                                  <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                                    {docsConc[h.id].map(doc => (
                                      <div key={doc.path} style={{ display: 'flex', alignItems: 'center', gap: '10px', backgroundColor: '#1e293b', padding: '6px 10px', borderRadius: '6px' }}>
                                        <span style={{ fontSize: '14px' }}>📄</span>
                                        <span style={{ color: '#e2e8f0', fontSize: '12px', flex: 1 }}>{doc.name.replace(/^\d+_/, '')}</span>
                                        <button onClick={() => downloadDocConc(doc.path, doc.name.replace(/^\d+_/, ''))}
                                          style={{ padding: '3px 8px', backgroundColor: 'rgba(34,211,238,0.2)', color: '#22d3ee', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>⬇ Descargar</button>
                                        <button onClick={() => handleDeleteDoc(h.id, doc.path, doc.name.replace(/^\d+_/, ''))}
                                          style={{ padding: '3px 8px', backgroundColor: 'rgba(239,68,68,0.2)', color: '#ef4444', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>✕</button>
                                      </div>
                                    ))}
                                  </div>
                                )}
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}

      {/* ===== HISTORIAL REPORTERÍA ===== */}
      {showHistorialReportes && (
        <div style={{ position: 'fixed', inset: 0, backgroundColor: 'rgba(0,0,0,0.7)', display: 'flex', alignItems: 'center', justifyContent: 'center', zIndex: 1000 }}>
          <div style={{ backgroundColor: '#1e293b', borderRadius: '16px', padding: '32px', width: '900px', maxWidth: '95%', maxHeight: '80vh', border: '1px solid #334155', boxShadow: '0 20px 60px rgba(0,0,0,0.5)', display: 'flex', flexDirection: 'column' }}>
            <div style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'center', marginBottom: '24px' }}>
              <h3 style={{ color: 'white', fontSize: '18px', fontWeight: '600', margin: 0 }}>📊 Historial de Reportería</h3>
              <button onClick={() => { setShowHistorialReportes(false); setExpandedDocRowReporte(null); }} style={{ backgroundColor: '#334155', color: '#94a3b8', border: 'none', borderRadius: '8px', padding: '8px 16px', cursor: 'pointer', fontSize: '13px' }}>✕ Cerrar</button>
            </div>
            {loadingHistorial ? (
              <div style={{ textAlign: 'center', color: '#94a3b8', padding: '40px' }}>Cargando...</div>
            ) : historialReportes.length === 0 ? (
              <div style={{ textAlign: 'center', color: '#94a3b8', padding: '40px' }}>No hay reportes guardados aún.</div>
            ) : (
              <div style={{ overflowY: 'auto' }}>
                <table style={{ width: '100%', borderCollapse: 'collapse', fontSize: '13px' }}>
                  <thead>
                    <tr>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Nombre</th>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Fecha Reporte</th>
                      <th style={{ textAlign: 'left', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Ejecutado por</th>
                      <th style={{ textAlign: 'right', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Sitios</th>
                      <th style={{ textAlign: 'right', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>MRR Total</th>
                      <th style={{ textAlign: 'center', padding: '10px 8px', color: '#94a3b8', borderBottom: '2px solid #334155' }}>Acciones</th>
                    </tr>
                  </thead>
                  <tbody>
                    {historialReportes.map((h, i) => (
                      <React.Fragment key={h.id}>
                        <tr style={{ backgroundColor: i % 2 === 0 ? 'transparent' : 'rgba(15,23,42,0.5)' }}>
                          <td style={{ padding: '10px 8px', color: '#e2e8f0' }}>{h.nombre || '-'}</td>
                          <td style={{ padding: '10px 8px', color: '#22d3ee', fontFamily: 'monospace' }}>{h.fecha_reporte}</td>
                          <td style={{ padding: '10px 8px', color: '#94a3b8' }}>{h.ejecutado_por || '-'}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'right', color: '#e2e8f0' }}>{h.total_sitios}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'right', color: '#10b981' }}>{fmtMXN(h.mrr_total)}</td>
                          <td style={{ padding: '10px 8px', textAlign: 'center' }}>
                            <button onClick={() => handleToggleDocsRowReporte(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: expandedDocRowReporte === h.id ? 'rgba(245,158,11,0.3)' : 'rgba(245,158,11,0.15)', color: '#f59e0b', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px', marginRight: '6px' }}>
                              📎 {docsReporte[h.id]?.length > 0 ? docsReporte[h.id].length : ''}
                            </button>
                            <button onClick={() => handleLoadReporteDetalle(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: 'rgba(34,211,238,0.2)', color: '#22d3ee', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px', marginRight: '6px' }}>Ver</button>
                            <button onClick={() => handleDeleteReporte(h.id)}
                              style={{ padding: '4px 10px', backgroundColor: 'rgba(239,68,68,0.2)', color: '#ef4444', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '12px' }}>Eliminar</button>
                          </td>
                        </tr>
                        {expandedDocRowReporte === h.id && (
                          <tr>
                            <td colSpan={6} style={{ padding: '0 8px 12px 32px', backgroundColor: 'rgba(15,23,42,0.8)' }}>
                              <div style={{ borderLeft: '2px solid #f59e0b', paddingLeft: '16px', paddingTop: '12px' }}>
                                <div style={{ display: 'flex', alignItems: 'center', gap: '12px', marginBottom: '10px' }}>
                                  <span style={{ color: '#94a3b8', fontSize: '12px' }}>📎 Documentos adjuntos</span>
                                  <label style={{ padding: '4px 10px', backgroundColor: 'rgba(16,185,129,0.2)', color: '#10b981', border: '1px dashed #10b981', borderRadius: '4px', cursor: 'pointer', fontSize: '12px' }}>
                                    {uploadingDocReporte === h.id ? '⏳ Subiendo...' : '+ Adjuntar Excel/CSV'}
                                    <input type="file" accept=".xlsx,.xls,.csv" style={{ display: 'none' }}
                                      onChange={e => e.target.files[0] && handleUploadDocReporte(h.id, e.target.files[0])}
                                      disabled={uploadingDocReporte === h.id} />
                                  </label>
                                </div>
                                {!docsReporte[h.id] || docsReporte[h.id].length === 0 ? (
                                  <div style={{ color: '#475569', fontSize: '12px', fontStyle: 'italic' }}>Sin documentos adjuntos</div>
                                ) : (
                                  <div style={{ display: 'flex', flexDirection: 'column', gap: '6px' }}>
                                    {docsReporte[h.id].map(doc => (
                                      <div key={doc.path} style={{ display: 'flex', alignItems: 'center', gap: '10px', backgroundColor: '#1e293b', padding: '6px 10px', borderRadius: '6px' }}>
                                        <span style={{ fontSize: '14px' }}>📄</span>
                                        <span style={{ color: '#e2e8f0', fontSize: '12px', flex: 1 }}>{doc.name.replace(/^\d+_/, '')}</span>
                                        <button onClick={() => downloadDocConc(doc.path, doc.name.replace(/^\d+_/, ''))}
                                          style={{ padding: '3px 8px', backgroundColor: 'rgba(34,211,238,0.2)', color: '#22d3ee', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>⬇ Descargar</button>
                                        <button onClick={() => handleDeleteDocReporte(h.id, doc.path, doc.name.replace(/^\d+_/, ''))}
                                          style={{ padding: '3px 8px', backgroundColor: 'rgba(239,68,68,0.2)', color: '#ef4444', border: 'none', borderRadius: '4px', cursor: 'pointer', fontSize: '11px' }}>✕</button>
                                      </div>
                                    ))}
                                  </div>
                                )}
                              </div>
                            </td>
                          </tr>
                        )}
                      </React.Fragment>
                    ))}
                  </tbody>
                </table>
              </div>
            )}
          </div>
        </div>
      )}

{savingModal && <SavingModal />}
    </div>
  );
}