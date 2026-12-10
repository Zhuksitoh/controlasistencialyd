/***************************************************************
 * CONTROL ASISTENCIA OPERATIVA (DEMO PORTAFOLIO)
 * Desarrollado por Guillermo Malhue Hernández
 ***************************************************************/
const CFG = {
  MODO_DEMO: true, // Bloquea el envío real de correos en la versión pública
  NOMINA: 'Nomina',
  RANGOS: 'RANGO RUTA',
  QUERY: 'Extracto 1',
  DIAS: 6,
  HUB_TODOS: 'TODOS',
  HUB_NO_DECL: 'NO DECLARADO',
  SIN_PROV: 'SIN PROVEEDOR',
  NO_NOMINA: 'NO EN NÓMINA',
  COL_NOMINA: { rut: 'RUTCOURIER', nombre: 'NOMBRE', hub: 'HUB', clas: 'CLASIFICACION' }
};

/* ---------- PÁGINA WEB ---------- */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Control Asistencia Operativa · Demo Portafolio')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function datosPanel(fecha, hub, tipo) {
  const f = fechaKeyDe(fecha || null);
  const h = String(hub || CFG.HUB_TODOS).trim().toUpperCase();
  const t = String(tipo || 'TODOS').trim().toUpperCase();
  return construirDatos(f, h, t);
}

/* ---------- UTILIDADES ---------- */
const tz = () => Session.getScriptTimeZone();

function fechaKeyDe(v) {
  if (!v) return Utilities.formatDate(new Date(), tz(), 'yyyy-MM-dd');
  if (v instanceof Date) return Utilities.formatDate(v, tz(), 'yyyy-MM-dd');
  const s = String(v).trim();
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}`;
  return s.slice(0, 10);
}

function normRut(v) {
  return String(v || '').replace(/[^0-9kK]/g, '').toUpperCase();
}

function numRuta(v) {
  const m = String(v || '').match(/\d+/);
  return m ? parseInt(m[0], 10) : null;
}

function rutaNorm(v) {
  const n = numRuta(v);
  return n === null ? String(v).trim().toUpperCase() : 'RLYD' + String(n).padStart(3, '0');
}

function leerHoja(nombre) {
  const sh = SpreadsheetApp.getActive().getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  const [h, ...rows] = sh.getDataRange().getValues();
  const keys = h.map(x => String(x || '').trim().toUpperCase());
  return rows.filter(r => r && r.some(c => c !== ''))
    .map(r => Object.fromEntries(keys.map((k, i) => [k, r[i]])));
}

function ventana(fechaFin) {
  const base = new Date(fechaFin + 'T12:00:00');
  const out = [];
  for (let i = CFG.DIAS - 1; i >= 0; i--) {
    const d = new Date(base);
    d.setDate(d.getDate() - i);
    out.push(Utilities.formatDate(d, tz(), 'yyyy-MM-dd'));
  }
  return out;
}

/* ---------- CARGA DE DATOS ---------- */
function cargarRangos() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.RANGOS);
  if (!sh || sh.getLastRow() < 2) return [];
  const [h, ...rows] = sh.getDataRange().getValues();
  const keys = h.map(x => String(x || '').trim().toUpperCase());
 
  const idxHub = keys.findIndex(x => x.includes('HUB'));
  const idxDesde = keys.findIndex(x => x.includes('DESDE'));
  const idxHasta = keys.findIndex(x => x.includes('HASTA'));
  if (idxHub === -1 || idxDesde === -1 || idxHasta === -1) return [];
  return rows.filter(r => r && r.some(c => c !== '')).map(r => ({
    hub: String(r[idxHub] || '').trim().toUpperCase() || CFG.HUB_NO_DECL,
    desde: numRuta(r[idxDesde]),
    hasta: numRuta(r[idxHasta])
  })).filter(x => x && x.hub && x.desde !== null && x.hasta !== null);
}

function hubDeRuta(ruta, rangos) {
  if (!rangos || !rangos.length) return CFG.HUB_NO_DECL;
  const n = numRuta(ruta);
  const r = rangos.find(x => x && n !== null && n >= x.desde && n <= x.hasta);
  return r && r.hub ? r.hub : CFG.HUB_NO_DECL;
}

function normalizarClas(rawClas) {
  const c = String(rawClas || '').trim().toUpperCase();
  if (c.includes('SPOT')) return 'SPOT';
  if (c.includes('BARRIDO')) return 'BARRIDO';
  return 'TITULAR';
}

function normalizarOp(rawOp) {
  const op = String(rawOp || '').trim().toUpperCase();
  if (op.includes('BARRIDO')) return 'BARRIDO';
  return op || 'MOTOS';
}

function cargarNomina() {
  const sh = SpreadsheetApp.getActive().getSheetByName(CFG.NOMINA);
  if (!sh || sh.getLastRow() < 2) return { nomina: [], provNombres: {} };
  const [h, ...rows] = sh.getDataRange().getValues();
  const keys = h.map(x => String(x || '').trim().toUpperCase());
  const idx = name => keys.findIndex(x => x.includes(name.toUpperCase()));
 
  const iRut = idx('RUTCOURIER');
  const iNom = idx('NOMBRE');
  const iHub = idx('HUB');
  const iClas = idx('CLASIFICACION');
  const iOp = keys.findIndex(x => x.includes('OPERACI') || x.includes('OPERACION'));
  
  const provNombres = {};
  const mapa = {};
  
  rows.forEach(r => {
    if (!r) return;
    const provRut = normRut(r[0]);
    const provNom = String(r[1] || '').trim();
    if (provRut && provNom && !provNombres[provRut]) provNombres[provRut] = provNom;
    const rut = iRut !== -1 ? normRut(r[iRut]) : '';
    if (!rut || mapa[rut]) return;
    
    const rawClas = iClas !== -1 ? String(r[iClas] || '') : '';
    const rawOp = iOp !== -1 ? String(r[iOp] || '') : '';

    const clasNormalizada = normalizarClas(rawClas);

    mapa[rut] = {
      rut,
      nombre: iNom !== -1 ? String(r[iNom] || '') : '',
      hub: (iHub !== -1 && String(r[iHub] || '').trim() !== '') ? String(r[iHub]).trim().toUpperCase() : CFG.HUB_NO_DECL,
      clas: clasNormalizada,
      op: normalizarOp(rawOp),
      prov: provRut || CFG.SIN_PROV
    };
  });
  return { nomina: Object.values(mapa), provNombres };
}

function cargarQuery() {
  const mapa = {};
  const filasCrudas = leerHoja(CFG.QUERY);
  
  filasCrudas.forEach(r => {
    if (!r) return;
    const keys = Object.keys(r);
    const getVal = (nombre) => {
      const k = keys.find(x => x.toUpperCase().includes(nombre.toUpperCase()));
      return k ? r[k] : '';
    };
    
    const dia = fechaKeyDe(getVal('DIA'));
    const rut = normRut(getVal('RUT_COURIER') || getVal('RUT'));
    const ruta = rutaNorm(getVal('RUTA'));
    const salida = String(getVal('FIRST_GESTION_OS') || '').trim() !== '';
    const os = Number(getVal('Q_OS')) || 0;

    if (!rut || !ruta) return;

    const k = dia + '|' + ruta;
    const prev = mapa[k];
    if (!prev) {
      mapa[k] = { dia, rut, ruta, salida, os };
    } else {
      if (os > prev.os) prev.os = os;
      if (salida && !prev.salida) prev.salida = true;
    }
  });

  return Object.values(mapa);
}

/* ---------- LÓGICA DE EVALUACIÓN ---------- */
function evaluar(dia, hub, tipoFiltro, ctx) {
  const { nomina, nomMap, query, rangos, provNombres } = ctx;
  
  const okHub = h => hub === CFG.HUB_TODOS || ((h || CFG.HUB_NO_DECL) === hub);
 
  const okTipo = (clas, op) => {
    if (tipoFiltro === 'TODOS') return true;
    if (tipoFiltro === 'BARRIDO') return clas === 'BARRIDO' || op === 'BARRIDO';
    if (tipoFiltro === 'SPOT') return clas === 'SPOT';
    if (tipoFiltro === 'TITULAR') return clas === 'TITULAR' && op !== 'BARRIDO';
    return true;
  };

  const ultimaRutaPorRut = {};
  query.forEach(q => {
    if (q && q.rut && q.ruta) {
      ultimaRutaPorRut[q.rut] = q.ruta;
    }
  });

  const qd = query.filter(q => q && q.dia === dia);
  if (!qd.length) return { dia, operativo: false };
  const salidas = qd.filter(q => q && q.salida);
  const salPorRut = {};
  salidas.forEach(s => {
    if (s && s.rut) (salPorRut[s.rut] = salPorRut[s.rut] || []).push(s);
  });
  
  const nomF = nomina.filter(e => e && e.clas !== 'SPOT' && okHub(e?.hub || CFG.HUB_NO_DECL) && okTipo(e?.clas, e?.op));
  const asistNom = nomF.filter(e => e && salPorRut[e.rut]);
  const ausentes = nomF.filter(e => e && !salPorRut[e.rut]);

  const ausentesTitulares = ausentes.filter(e => e?.clas === 'TITULAR' && e?.op !== 'BARRIDO').length;
  const ausentesBarridos = ausentes.filter(e => e?.clas === 'BARRIDO' || e?.op === 'BARRIDO').length;

  const rutasFuera = salidas
    .filter(s => s && !nomMap[s.rut])
    .map(s => ({ ruta: s.ruta, rut: s.rut, os: s.os, hub: hubDeRuta(s.ruta, rangos) || CFG.HUB_NO_DECL,
                 nombre: '(no está en nómina)' }))
    .filter(s => s && okHub(s?.hub || CFG.HUB_NO_DECL));
  
  const fueraPorRut = {};
  rutasFuera.forEach(s => {
    if (!s) return;
    const hKey = s.hub || CFG.HUB_NO_DECL;
    const g = fueraPorRut[s.rut] || (fueraPorRut[s.rut] = { rut: s.rut, nombre: s.nombre, hub: hKey, rutas: [], os: 0 });
    g.rutas.push(s.ruta);
    g.os += s.os;
  });
  const fueraRuts = Object.keys(fueraPorRut).length;
  
  const rutasNom = salidas
    .filter(s => {
      if (!s || !nomMap[s.rut]) return false;
      const e = nomMap[s.rut];
      return e.clas !== 'SPOT' && okHub(e.hub) && okTipo(e.clas, e.op);
    })
    .map(s => ({ ruta: s.ruta, rut: s.rut, os: s.os, hub: nomMap[s.rut].hub, nombre: nomMap[s.rut].nombre }));
  
  const todasRutasSalidas = [
    ...rutasNom,
    ...(tipoFiltro === 'TODOS' ? rutasFuera : [])
  ];

  const osNomina = rutasNom.reduce((a, r) => a + (r?.os || 0), 0);
  const osFuera = tipoFiltro === 'TODOS' ? rutasFuera.reduce((a, r) => a + (r?.os || 0), 0) : 0;
  
  const osRealTotal = todasRutasSalidas.reduce((sum, r) => sum + (r.os || 0), 0);
  const promRuta = todasRutasSalidas.length ? osRealTotal / todasRutasSalidas.length : 0;
  
  const qNomina = nomF.length;
  const asistNomN = asistNom.length;
  const totalAsist = asistNomN + fueraRuts;
  const trazabilidad = totalAsist ? asistNomN / totalAsist : 0;
  const noTrazable = totalAsist ? fueraRuts / totalAsist : 0;
 
  const provMap = {};
  nomF.forEach(e => {
    if (!e) return;
    const provKey = e.prov;
    if (!provMap[provKey]) {
      provMap[provKey] = {
        nombre: provNombres[provKey] || provKey,
        qTit: 0, asistTit: 0,
        qBar: 0, asistBar: 0,
        qTot: 0, asistTot: 0
      };
    }
    const g = provMap[provKey];
    const asistio = !!salPorRut[e.rut];

    if (e.clas === 'BARRIDO' || e.op === 'BARRIDO') {
      g.qBar++;
      if (asistio) g.asistBar++;
    } else {
      g.qTit++;
      if (asistio) g.asistTit++;
    }

    g.qTot = g.qTit + g.qBar;
    if (asistio) g.asistTot++;
  });

  const proveedores = Object.values(provMap).map(g => ({
    nombre: g.nombre,
    q: g.qTot,
    asistieron: g.asistTot,
    ausentes: g.qTot - g.asistTot,
    pct: g.qTot ? g.asistTot / g.qTot : 0,
    titulares: g.qTit,
    spots: 0,
    barridos: g.qBar
  })).sort((a, b) => b.pct - a.pct);

  return {
    dia, operativo: true,
    kpi: {
      qNomina,
      asistieron: asistNomN,
      ausentes: ausentes.length,
      ausentesTitulares,
      ausentesSpots: 0,
      ausentesBarridos,
      pct: qNomina ? asistNomN / qNomina : 0,
      fuera: fueraRuts,
      totalAsist,
      trazabilidad,
      noTrazable,
      osNomina, osFuera, osTotal: osRealTotal,
      osPorAsistente: asistNomN ? Math.round((osNomina / asistNomN) * 10) / 10 : 0
    },
    proveedores,
    productividad: {
      promedio: Math.round(promRuta * 10) / 10,
      rutas: todasRutasSalidas.map(r => ({ ruta: r?.ruta, hub: r?.hub || CFG.HUB_NO_DECL, rut: r?.rut, nombre: r?.nombre,
                    os: r?.os || 0, vsProm: promRuta ? (r?.os || 0) / promRuta : 0 }))
    },
    fuera: Object.values(fueraPorRut)
      .map(g => ({ rut: g?.rut, nombre: g?.nombre, hub: g?.hub || CFG.HUB_NO_DECL, rutas: g?.rutas?.join(', '), os: g?.os || 0 }))
      .sort((a, b) => (b?.os || 0) - (a?.os || 0)),
    ausentes: ausentes
      .map(e => ({
        rut: e?.rut,
        nombre: e?.nombre,
        hub: e?.hub || CFG.HUB_NO_DECL,
        clas: e?.clas,
        op: e?.op,
        ruta: ultimaRutaPorRut[e?.rut] || '-',
        prov: provNombres[e?.prov] || e?.prov
      }))
      .sort((a, b) => (a?.hub || '').localeCompare(b?.hub || '') || (a?.nombre || '').localeCompare(b?.nombre || ''))
  };
}

/* ---------- CÁLCULO DE REINCIDENCIAS SEMANALES ---------- */
function calcularReincidenciasHistoricas(ctx, hub, tipoFiltro) {
  const { query } = ctx;
  if (!query || !query.length) return {};
  let mapProveedoresSemanas = {};
  query.forEach(q => {
    if (!q || !q.dia) return;
    const fParts = q.dia.split('-');
    if (fParts.length !== 3) return;
    const fechaObj = new Date(Number(fParts[0]), Number(fParts[1]) - 1, Number(fParts[2]));
    const numSemana = Utilities.formatDate(fechaObj, tz(), "YYYY-'W'ww");
    const ev = evaluar(q.dia, hub, tipoFiltro, ctx);
    if (ev && ev.operativo && ev.proveedores) {
      ev.proveedores.forEach(p => {
        if (p && p.nombre !== CFG.NO_NOMINA) {
          if (!mapProveedoresSemanas[p.nombre]) mapProveedoresSemanas[p.nombre] = {};
          if (!mapProveedoresSemanas[p.nombre][numSemana]) {
            mapProveedoresSemanas[p.nombre][numSemana] = { totalQ: 0, totalAsist: 0 };
          }
          mapProveedoresSemanas[p.nombre][numSemana].totalQ += p.q;
          mapProveedoresSemanas[p.nombre][numSemana].totalAsist += p.asistieron;
        }
      });
    }
  });
  let resultadoReincidencias = {};
  for (let prov in mapProveedoresSemanas) {
    let semanasProv = mapProveedoresSemanas[prov];
    let semanasOrdenadas = Object.keys(semanasProv).sort();
    let rachaConsecutiva = 0;
    for (let i = semanasOrdenadas.length - 1; i >= 0; i--) {
      let sem = semanasOrdenadas[i];
      let datosSem = semanasProv[sem];
      let pctSem = datosSem.totalQ ? datosSem.totalAsist / datosSem.totalQ : 1;
      if (pctSem < 0.80) {
        rachaConsecutiva++;
      } else {
        break;
      }
    }
    resultadoReincidencias[prov] = rachaConsecutiva;
  }
  return resultadoReincidencias;
}

/* ---------- CONSTRUCTOR DE RESPUESTA ---------- */
function construirDatos(fecha, hub, tipoFiltro) {
  const rangos = cargarRangos();
  const { nomina, provNombres } = cargarNomina();
  const nomMap = Object.fromEntries(nomina.map(e => [e?.rut, e]));
  const query = cargarQuery();
  const ctx = { nomina, nomMap, query, rangos, provNombres };
  const hubs = [...new Set([...rangos.map(r => r?.hub), ...nomina.map(e => e?.hub), CFG.HUB_NO_DECL])]
    .filter(Boolean).sort();
  const hoy = fechaKeyDe(null);
  const limites = { min: ventana(hoy)[0], max: hoy };
  const dia = evaluar(fecha, hub, tipoFiltro, ctx);
  const porHub = (hub === CFG.HUB_TODOS ? hubs : [hub]).map(h => {
    const e = evaluar(fecha, h, tipoFiltro, ctx);
    return e.operativo
      ? { hub: h, flota: e.kpi.qNomina, asistieron: e.kpi.asistieron, asistentes: e.kpi.totalAsist }
      : { hub: h, flota: 0, asistieron: 0, asistentes: 0 };
  }).filter(x => x.flota || x.asistentes);
  const tendencia = ventana(fecha).map(d => {
    const e = evaluar(d, hub, tipoFiltro, ctx);
    return e.operativo
      ? { dia: d, operativo: true, qNomina: e.kpi.qNomina, asistieron: e.kpi.asistieron,
          ausentes: e.kpi.ausentes, pct: e.kpi.pct, totalAsist: e.kpi.totalAsist,
          fuera: e.kpi.fuera, trazabilidad: e.kpi.trazabilidad }
      : { dia: d, operativo: false };
  });
  const diasVentana = ventana(fecha);
  const conteoFaltasPorCourier = {};
  const incumplimientoProveedoresSemana = {};
  diasVentana.forEach(d => {
    const evD = evaluar(d, hub, tipoFiltro, ctx);
    if (evD && evD.operativo && evD.ausentes) {
      evD.ausentes.forEach(aus => {
        if (!aus) return;
        const esTitularOrBarrido = (aus.clas === 'TITULAR' || aus.clas === 'BARRIDO' || aus.op === 'BARRIDO');
        if (esTitularOrBarrido) {
          const key = aus.rut + '|' + aus.nombre + '|' + aus.prov;
          conteoFaltasPorCourier[key] = (conteoFaltasPorCourier[key] || 0) + 1;
        }
      });
      if (evD.proveedores) {
        evD.proveedores.forEach(p => {
          if (p && p.nombre !== CFG.NO_NOMINA) {
            if (!incumplimientoProveedoresSemana[p.nombre]) {
              incumplimientoProveedoresSemana[p.nombre] = { totalQ: 0, totalAsist: 0 };
            }
            incumplimientoProveedoresSemana[p.nombre].totalQ += p.q;
            incumplimientoProveedoresSemana[p.nombre].totalAsist += p.asistieron;
          }
        });
      }
    }
  });
  const rankingFaltas = Object.entries(conteoFaltasPorCourier).map(([k, faltas]) => {
    const [rut, nombre, prov] = k.split('|');
    return { rut, nombre, prov, faltas };
  }).sort((a, b) => b.faltas - a.faltas).slice(0, 5);
  const reincidenciasHistoricas = calcularReincidenciasHistoricas(ctx, hub, tipoFiltro);
  const alertasProveedores = Object.entries(incumplimientoProveedoresSemana).map(([nombre, datos]) => {
    const pctSemana = datos.totalQ ? datos.totalAsist / datos.totalQ : 1;
    const reincidencias = reincidenciasHistoricas[nombre] || 1;
    const ausentesTotales = datos.totalQ - datos.totalAsist;
    return { 
      nombre, 
      pctSemana, 
      totalQ: datos.totalQ, 
      totalAsist: datos.totalAsist, 
      ausentes: ausentesTotales, 
      reincidencias: reincidencias 
    };
  }).filter(p => p.pctSemana < 0.8 && p.totalQ > 0).sort((a, b) => a.pctSemana - b.pctSemana);
  return {
    fecha, hub, tipoFiltro, hubs, limites, porHub,
    rankingFaltas, alertasProveedores,
    actualizado: Utilities.formatDate(new Date(), tz(), 'dd/MM/yyyy HH:mm'),
    ...dia, tendencia
  };
}

/* ---------- ENVÍO DE REPORTE POR CORREO (BLOQUEADO EN DEMO) ---------- */
function enviarReportePorCorreo(emailDestino, fecha, hub, tipoFiltro) {
  if (CFG.MODO_DEMO) {
    throw new Error("Función deshabilitada en la versión Demo de Portafolio para proteger la cuota de envío.");
  }
  return "OK";
}

/* ---------- ENVÍO DE REPORTE EN PDF ADJUNTO (BLOQUEADO EN DEMO) ---------- */
function enviarReportePdfPorCorreo(emailDestino, fecha, hub, tipoFiltro) {
  if (CFG.MODO_DEMO) {
    throw new Error("Función deshabilitada en la versión Demo de Portafolio para proteger la cuota de envío.");
  }
  return "OK";
}
