/* calculos.js — medidas del panel sobre los JSON de docs/data.
 *
 * Funciones puras (sin DOM): reciben filas ya decodificadas y los filtros, devuelven cifras.
 * El panel NO recalcula lógica de negocio: solo filtra y suma columnas que el Excel ya trae.
 * Se puede cargar en el navegador (window.Calc) o en Node (require) para verificar cifras.
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.Calc = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const MESES = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto',
    'Septiembre', 'Octubre', 'Noviembre', 'Diciembre'];

  // Filas de subtotal que el Excel ya trae calculadas: nunca se suman con las líneas.
  const SUBTOTALES = ['Ingresos Recurrentes', 'Ingresos No Recurrentes', 'Ingresos Totales',
    'Ingresos Totales (GEMCO)', 'Ingresos Totales (TS)'];
  const TOTALES_EMPRESA = ['Ingresos Totales (GEMCO)', 'Ingresos Totales (TS)'];

  const num = (v) => (typeof v === 'number' && isFinite(v) ? v : 0);
  const unicos = (arr) => [...new Set(arr)];
  const todosLosMeses = () => MESES.map((_, i) => i + 1);

  /** JSON del build ({columnas, filas, diccionarios?}) -> arreglo de objetos por nombre de columna. */
  function tabla(json) {
    const cols = json.columnas;
    const dic = json.diccionarios || {};
    const dcols = cols.map((c) => dic[c] || null);
    return json.filas.map((f) => {
      const o = {};
      for (let i = 0; i < cols.length; i++) {
        const v = f[i];
        o[cols[i]] = dcols[i] && v !== null ? dcols[i][v] : v;
      }
      return o;
    });
  }

  /* ---------------------------------------------------------------- Real_PPTO */

  /** Orden fijo de partidas: real y PPTO del año en curso primero, luego hacia atrás. */
  function ordenPartidas(lista, anio) {
    const pref = [];
    for (let a = anio; a >= anio - 5; a--) pref.push(String(a), 'PPTO / ' + a);
    const rango = (p) => { const i = pref.indexOf(p); return i >= 0 ? i : pref.length; };
    return [...lista].sort((a, b) => rango(a) - rango(b) || a.localeCompare(b, 'es'));
  }

  /**
   * Real vs PPTO vs AA (P04). f = {empresa, lineas[], meses[], anio}
   * - porMes[partida] = 12 valores (Σ Valor)
   * - total[partida]  = Σ de los meses seleccionados  (medida "CLP MM")
   * - vs[partida]     = (total año en curso − total partida) / total partida  (medida "Vs % (vs 2026)")
   */
  function realPpto(filas, f) {
    const partidas = ordenPartidas(unicos(filas.map((r) => r.Partida)), f.anio);
    const lineas = f.lineas && f.lineas.length ? f.lineas : null;
    const porMes = {};
    partidas.forEach((p) => { porMes[p] = new Array(12).fill(0); });
    filas.forEach((r) => {
      if (f.empresa && r.Empresa !== f.empresa) return;
      if (lineas && !lineas.includes(r.Catalogo)) return;
      porMes[r.Partida][r.Mes_Numero - 1] += num(r.Valor);
    });
    const meses = f.meses && f.meses.length ? [...f.meses].sort((a, b) => a - b) : todosLosMeses();
    const total = {};
    partidas.forEach((p) => { total[p] = meses.reduce((s, m) => s + porMes[p][m - 1], 0); });
    const ref = total[String(f.anio)];
    const vs = {};
    partidas.forEach((p) => {
      vs[p] = p === String(f.anio) || !total[p] || ref === undefined ? null : (ref - total[p]) / total[p];
    });
    return { partidas, porMes, meses, total, vs };
  }

  const esPptoAnual = (p) => /^PPTO \/ \d{4}$/.test(p);

  /** Detalle del PPTO por línea (P15). f = {empresa, lineas[], partida} */
  function detallePpto(filas, f) {
    const lineas = f.lineas && f.lineas.length ? f.lineas : null;
    const sel = filas.filter((r) => esPptoAnual(r.Partida)
      && (!f.empresa || r.Empresa === f.empresa) && (!lineas || lineas.includes(r.Catalogo)));
    const partidas = unicos(filas.filter((r) => esPptoAnual(r.Partida)).map((r) => r.Partida)).sort();
    const catalogos = unicos(sel.filter((r) => num(r.Valor) !== 0).map((r) => r.Catalogo))
      .sort((a, b) => a.localeCompare(b, 'es'));
    const anual = {};
    const totalPartida = {};
    partidas.forEach((p) => { anual[p] = {}; totalPartida[p] = 0; });
    const porMes = {};
    catalogos.forEach((c) => { porMes[c] = new Array(12).fill(0); });
    const totalMes = new Array(12).fill(0);
    sel.forEach((r) => {
      const v = num(r.Valor);
      anual[r.Partida][r.Catalogo] = (anual[r.Partida][r.Catalogo] || 0) + v;
      totalPartida[r.Partida] += v;
      if (r.Partida === f.partida && porMes[r.Catalogo]) {
        porMes[r.Catalogo][r.Mes_Numero - 1] += v;
        totalMes[r.Mes_Numero - 1] += v;
      }
    });
    return { partidas, catalogos, anual, totalPartida, porMes, totalMes };
  }

  /* ------------------------------------------------- Ingresos_Rec_NoRec_Prv_Pb */

  /** Tabla YTD por línea (P05). f = {anio, empresa, tipo}; tipo = 'General' | 'Público' | 'Privado' */
  function lineasYtd(filas, f) {
    const base = filas.filter((r) => r['Año'] === f.anio && r['Tipo de Clientes'] === f.tipo);
    const visibles = base.filter((r) => !f.empresa || r.Empresa === f.empresa)
      .sort((a, b) => a['#'] - b['#']);
    return {
      filas: visibles,
      // donut por empresa: filas "Ingresos Totales (GEMCO)" y "(TS)"
      porEmpresa: visibles.filter((r) => TOTALES_EMPRESA.includes(r['Linea de Negocio'])),
      // donut por línea: todo lo que no es subtotal
      porLinea: visibles.filter((r) => !SUBTOTALES.includes(r['Linea de Negocio'])),
    };
  }

  /** Resumen del año en curso. f = {anio, empresa} */
  function resumen(filas, f) {
    const y = lineasYtd(filas, { anio: f.anio, empresa: '', tipo: 'General' });
    const nombre = f.empresa ? 'Ingresos Totales (' + f.empresa + ')' : 'Ingresos Totales';
    const total = y.filas.find((r) => r['Linea de Negocio'] === nombre) || null;
    return {
      total,
      porEmpresa: y.porEmpresa,
      porLinea: y.porLinea.filter((r) => !f.empresa || r.Empresa === f.empresa),
    };
  }

  /* -------------------------------------------------------------- PRV_PB_242526 */

  /** Público vs Privado (P06). f = {anio}. % = parte / TOTAL (medidas del PBI). */
  function publicoPrivado(filas, f) {
    const sel = filas.filter((r) => r['Año'] === f.anio).sort((a, b) => a['#'] - b['#'])
      .map((r) => Object.assign({}, r, {
        pctPublico: r.TOTAL ? num(r['Público']) / r.TOTAL : null,
        pctPrivado: r.TOTAL ? num(r['Privado']) / r.TOTAL : null,
      }));
    return {
      filas: sel,
      recurrencia: sel.filter((r) => ['Ingresos Recurrentes', 'Ingresos No Recurrentes'].includes(r['Linea de Negocio'])),
      total: sel.find((r) => r['Linea de Negocio'] === 'Ingresos Totales') || null,
      anios: unicos(filas.map((r) => r['Año'])).sort(),
    };
  }

  /* ------------------------------------------------------- Ingresos_Por_Semana */

  /** Facturación semanal del mes actual (P08). f = {empresa} */
  function semanal(filas, f) {
    const sel = filas.filter((r) => !f.empresa || r.Empresa === f.empresa).sort((a, b) => a['#'] - b['#']);
    return {
      filas: sel,
      lineas: sel.filter((r) => !SUBTOTALES.includes(r['Linea de Negocio'])),
      totales: sel.filter((r) => TOTALES_EMPRESA.includes(r['Linea de Negocio'])),
    };
  }

  /* --------------------------------------------------------- Tabla1 (facturas) */

  const EMPRESA3_INVALIDA = [null, '', '#N/A', '-'];

  /**
   * Facturación por empresa (P03): Σ Total Linea Venta por Empresa 3 × Año × Mes.
   * f = {tipoCliente}  ('' = todos). Solo facturas; sin provisiones.
   */
  function facturacionEmpresa(facturas, f) {
    const celdas = {};      // empresa -> año -> [12] (null = sin facturas ese mes)
    const totalAnio = {};   // empresa -> año -> Σ
    const totalPorAnio = {};
    let excluidas = 0;
    let montoExcluido = 0;
    facturas.forEach((r) => {
      if (f.tipoCliente && r['Tipo Cliente'] !== f.tipoCliente) return;
      const e = r['Empresa 3'];
      const v = num(r['Total Linea Venta']);
      if (EMPRESA3_INVALIDA.includes(e)) { excluidas++; montoExcluido += v; return; }
      const a = r['Año'];
      const m = r.Mes - 1;
      if (!celdas[e]) { celdas[e] = {}; totalAnio[e] = {}; }
      if (!celdas[e][a]) { celdas[e][a] = new Array(12).fill(null); totalAnio[e][a] = 0; }
      celdas[e][a][m] = (celdas[e][a][m] || 0) + v;
      totalAnio[e][a] += v;
      totalPorAnio[a] = (totalPorAnio[a] || 0) + v;
    });
    const empresas = Object.keys(celdas).sort((a, b) => a.localeCompare(b, 'es'));
    const anios = unicos(Object.values(celdas).flatMap((x) => Object.keys(x).map(Number))).sort();
    return { empresas, anios, celdas, totalAnio, totalPorAnio, excluidas, montoExcluido };
  }

  /* ------------------------------------- Explorador de clientes, marcas y productos (P10–P14) */

  /** Acumulador de una celda del explorador. ingC/cosC: solo líneas con costo > 0 (margen % de los medidores del PBI). */
  const nuevoAcc = () => ({ ing: 0, cos: 0, n: 0, ingC: 0, cosC: 0, cant: 0 });
  function sumar(a, r) {
    const v = num(r['Total Linea Venta']), c = num(r['Total Costo Linea']);
    a.ing += v; a.cos += c; a.n += 1; a.cant += num(r.Cantidad);
    if (c > 0) { a.ingC += v; a.cosC += c; }
  }
  /**
   * Medidas sobre un acumulador. El margen % principal es el de las líneas con costo > 0 (como los medidores
   * del PBI); margenPctTotal es margen / ingresos sobre todas las líneas. sinCosto = ingresos de líneas sin
   * costo registrado (costo vacío, 0 o negativo). precio = Σ ingresos / Σ cantidad (el PBI promedia Precio Venta).
   */
  function medidas(a) {
    return Object.assign(a, {
      margen: a.ing - a.cos,
      margenPct: a.ingC ? (a.ingC - a.cosC) / a.ingC : null,
      margenPctTotal: a.ing ? (a.ing - a.cos) / a.ing : null,
      sinCosto: a.ing - a.ingC,
      sinCostoPct: a.ing ? (a.ing - a.ingC) / a.ing : null,
      promLinea: a.n ? a.ing / a.n : null,
      precio: a.cant ? a.ing / a.cant : null,
    });
  }

  /**
   * Exclusiones que aplican los visuales del PBI en P10–P14. El panel no las aplica por defecto (salvo
   * intercompañía en el ranking de clientes); cada una informa cuántas líneas y cuánto monto deja fuera.
   */
  const esIntercompania = (r) => typeof r['Nombre Cliente'] === 'string' && r['Nombre Cliente'].toLocaleLowerCase('es').includes('gemco');
  const EXCLUSIONES = {
    intercompania: { texto: 'Clientes intercompañía (nombre contiene “gemco”)', pbi: 'P10', fila: esIntercompania },
    ningunFabricante: { texto: 'Marca “- Ningún fabricante -”', pbi: 'P12', fila: (r) => r.Marca === '- Ningún fabricante -' },
    gastosGemco: { texto: 'Marcas GASTOS ADICIONALES y GEMCO', pbi: 'donut de P14', fila: (r) => r.Marca === 'GASTOS ADICIONALES' || r.Marca === 'GEMCO' },
    sinNombre: { texto: 'Productos sin nombre', pbi: 'P13', fila: (r) => r['Nombre Producto'] === null || r['Nombre Producto'] === '' },
    costoCero: { texto: 'Producto × año con costo total 0', pbi: 'P13', fila: null },
  };
  /** Aplica las exclusiones ids (en ese orden: una línea se atribuye a la primera que la excluye). */
  function excluir(filas, ids) {
    const activas = ids.filter((id) => EXCLUSIONES[id]);
    let ceroKeys = null;
    if (activas.includes('costoCero')) {
      const cos = new Map();
      filas.forEach((r) => { const k = r['Nombre Producto'] + '\u0000' + r['Año']; cos.set(k, (cos.get(k) || 0) + num(r['Total Costo Linea'])); });
      ceroKeys = new Set([...cos].filter(([, c]) => Math.abs(c) < 0.5).map(([k]) => k));
    }
    const det = Object.fromEntries(activas.map((id) => [id, { id, texto: EXCLUSIONES[id].texto, pbi: EXCLUSIONES[id].pbi, n: 0, ing: 0 }]));
    const quedan = filas.filter((r) => {
      for (const id of activas) {
        const fuera = id === 'costoCero' ? ceroKeys.has(r['Nombre Producto'] + '\u0000' + r['Año']) : EXCLUSIONES[id].fila(r);
        if (fuera) { det[id].n += 1; det[id].ing += num(r['Total Linea Venta']); return false; }
      }
      return true;
    });
    return { filas: quedan, detalle: activas.map((id) => det[id]) };
  }

  /**
   * Filtra las facturas de Tabla1 y totaliza (sin provisiones: no tienen fecha, cliente ni producto).
   * f = {anios: [] (= todos), lineas: [] (= todas), tipoCliente: '' (= todos), marca: '' (= todas)}
   */
  function explorador(facturas, f) {
    const anios = f.anios && f.anios.length ? f.anios : null;
    const lineas = f.lineas && f.lineas.length ? f.lineas : null;
    const filas = facturas.filter((r) => (!anios || anios.includes(r['Año']))
      && (!lineas || lineas.includes(r.Catalogo))
      && (!f.tipoCliente || r['Tipo Cliente'] === f.tipoCliente)
      && (!f.marca || r.Marca === f.marca));
    const total = nuevoAcc();
    const porAnio = {};
    filas.forEach((r) => {
      sumar(total, r);
      const a = r['Año'];
      sumar(porAnio[a] || (porAnio[a] = nuevoAcc()), r);
    });
    Object.values(porAnio).forEach(medidas);
    return { filas, total: medidas(total), porAnio, anios: Object.keys(porAnio).map(Number).sort() };
  }

  /** Agrupa las filas del explorador por una columna (Nombre Cliente, Marca o Nombre Producto), con desglose por año. */
  function agrupar(filas, columna) {
    const g = new Map();
    filas.forEach((r) => {
      const k = r[columna] === undefined ? null : r[columna];
      let x = g.get(k);
      if (!x) { x = Object.assign(nuevoAcc(), { nombre: k, porAnio: {}, marcas: new Set() }); g.set(k, x); }
      sumar(x, r);
      const a = r['Año'];
      sumar(x.porAnio[a] || (x.porAnio[a] = nuevoAcc()), r);
      if (r.Marca !== null && r.Marca !== undefined) x.marcas.add(r.Marca);
    });
    return [...g.values()].map((x) => {
      Object.values(x.porAnio).forEach(medidas);
      x.marcas = [...x.marcas].sort((a, b) => String(a).localeCompare(String(b), 'es'));
      return medidas(x);
    });
  }

  /* ------------------------------------------------------------------ Visitas (P28) */

  const SEMANAS = ['Semana 1', 'Semana 2', 'Semana 3', 'Semana 4', 'Semana 5'];
  const DIAS = 'Dias Efectivos para realizar Visitas';
  /** Color del KPI de visitas por cumplimiento (KPI / Meta), escala del PBI. */
  const ESCALA_KPI = [[0.20, '#D9534F'], [0.35, '#E57373'], [0.50, '#F4A261'], [0.65, '#F7C873'], [0.80, '#FFE08A'],
    [0.90, '#CDE7B0'], [1.00, '#A8D08D'], [1.15, '#7BC67B'], [Infinity, '#4CAF50']];
  const colorKpi = (c) => (c === null || !isFinite(c) ? null : ESCALA_KPI.find(([lim]) => c < lim)[1]);

  /** Visitas por ejecutivo de un año y mes: S1..S5, Total, días efectivos, Meta (mínimo) y KPI = Σ Total / Σ días. */
  function visitas(filas, f) {
    const sel = filas.filter((r) => r['Año'] === f.anio && r.Mes === f.mes);
    const acc = () => ({ s: [0, 0, 0, 0, 0], total: 0, dias: 0, meta: null, filas: 0 });
    const sumarV = (a, r) => {
      SEMANAS.forEach((k, i) => { a.s[i] += num(r[k]); });
      a.total += num(r.Total); a.dias += num(r[DIAS]); a.filas += 1;
      if (typeof r['Meta Visitas'] === 'number') a.meta = a.meta === null ? r['Meta Visitas'] : Math.min(a.meta, r['Meta Visitas']);
    };
    const kpi = (a) => Object.assign(a, { kpi: a.dias ? a.total / a.dias : null, cumplimiento: a.dias && a.meta ? (a.total / a.dias) / a.meta : null });
    const porV = new Map();
    const total = acc();
    sel.forEach((r) => {
      const k = r.Vendedor;
      if (!porV.has(k)) porV.set(k, Object.assign(acc(), { vendedor: k }));
      sumarV(porV.get(k), r); sumarV(total, r);
    });
    const ejecutivos = [...porV.values()].map(kpi).sort((a, b) => String(a.vendedor).localeCompare(String(b.vendedor), 'es'));
    return { ejecutivos, total: kpi(total) };
  }
  /** Meses con datos de un año, en orden de N° Mes: [{mes, n}] */
  function mesesVisitas(filas, anio) {
    const m = new Map();
    filas.filter((r) => r['Año'] === anio).forEach((r) => m.set(r.Mes, r['N° Mes']));
    return [...m].map(([mes, n]) => ({ mes, n })).sort((a, b) => a.n - b.n);
  }
  /** Total de visitas y KPI por mes de un año (para la evolución). */
  function visitasPorMes(filas, anio) {
    return mesesVisitas(filas, anio).map(({ mes, n }) => Object.assign({ mes, n }, visitas(filas, { anio, mes }).total));
  }

  /* -------------------------------------------------------------- TecService (P34–P40) */

  const EXCLUIR_PROPIETARIOS = ['Gestión de Casos', 'Arquitectura Seidor'];
  const CLIENTES_GEMCO_TS = ['Gemco', 'GEMCO S.A.'];   // filtro de página de P35–P36 (intercompañía)
  const ETAPAS = ['Abierto', 'En Diagnóstico', 'Presupuestado', 'Negociación', 'OC Recibida', 'En espera de Repuestos', 'En Reparación/Ejecución', 'Facturación'];
  const ETAPAS_EJECUCION = ['OC Recibida', 'En Reparación/Ejecución', 'Facturación'];
  const ETAPA_SIN_STOCK = 'En espera de Repuestos';
  const prom = (arr) => (arr.length ? arr.reduce((s, x) => s + x, 0) / arr.length : null);
  function contar(filas, clave, valor) {
    const m = new Map();
    filas.forEach((r) => { const k = r[clave] === undefined ? null : r[clave]; m.set(k, (m.get(k) || 0) + (valor ? num(r[valor]) : 1)); });
    return [...m].map(([k, v]) => ({ k, v })).sort((a, b) => b.v - a.v || String(a.k).localeCompare(String(b.k), 'es'));
  }

  /**
   * Casos abiertos (criterio del panel, 24-11-2026): Estado ≠ "Cerrado" y propietario fuera de
   * "Gestión de Casos" / "Arquitectura Seidor". Incluye los casos sin cliente.
   */
  function casosAbiertos(filas) {
    const casos = filas.filter((r) => r.Estado !== 'Cerrado' && !EXCLUIR_PROPIETARIOS.includes(r['Propietario del caso']));
    const porProp = new Map();
    casos.forEach((r) => {
      const k = r['Propietario del caso'];
      if (!porProp.has(k)) porProp.set(k, { propietario: k, n: 0, estados: {}, dias: [], gestion: [] });
      const p = porProp.get(k);
      p.n += 1; p.estados[r.Estado] = (p.estados[r.Estado] || 0) + 1;
      p.dias.push(num(r['Días Abierto'])); p.gestion.push(num(r['Días desde última gestión']));
    });
    const propietarios = [...porProp.values()].map((p) => Object.assign(p, {
      mediaDias: prom(p.dias), mediaGestion: prom(p.gestion), maxGestion: Math.max(...p.gestion), sumaGestion: p.gestion.reduce((s, x) => s + x, 0),
    })).sort((a, b) => b.n - a.n || b.maxGestion - a.maxGestion);
    return {
      casos: [...casos].sort((a, b) => num(b['Días Abierto']) - num(a['Días Abierto'])),
      n: casos.length, mediaDias: prom(casos.map((r) => num(r['Días Abierto']))),
      estados: unicos(casos.map((r) => r.Estado)), propietarios,
      porCliente: contar(casos, 'Nombre del cliente'),
      cerrados: filas.filter((r) => r.Estado === 'Cerrado').length, filas: filas.length,
    };
  }

  /** Año y mes de "Fecha/Hora de apertura" (texto ISO). */
  const anioMes = (iso) => (typeof iso === 'string' && iso.length >= 7 ? [Number(iso.slice(0, 4)), Number(iso.slice(5, 7))] : [null, null]);

  /**
   * Casos históricos (P35–P36). f = {anios: [] (todos), mes: 0 (todos), propietario: '' (todos), incluirGemco}.
   * Sin incluirGemco se excluyen los clientes "Gemco" y "GEMCO S.A." como en el filtro de página del PBI.
   */
  function casosHistoricos(filas, f) {
    const gemco = filas.filter((r) => CLIENTES_GEMCO_TS.includes(r['Nombre del cliente']));
    const base = f.incluirGemco ? filas : filas.filter((r) => !CLIENTES_GEMCO_TS.includes(r['Nombre del cliente']));
    const sel = base.filter((r) => {
      const [a, m] = anioMes(r['Fecha/Hora de apertura']);
      return (!f.anios || !f.anios.length || f.anios.includes(a)) && (!f.mes || m === f.mes)
        && (!f.propietario || r['Propietario del caso'] === f.propietario);
    });
    const dias = sel.map((r) => num(r['DIAS CASO']));
    const porProp = new Map();
    sel.forEach((r) => { const k = r['Propietario del caso']; if (!porProp.has(k)) porProp.set(k, []); porProp.get(k).push(num(r['DIAS CASO'])); });
    const propietarios = [...porProp].map(([k, d]) => ({ propietario: k, n: d.length, media: prom(d) }))
      .sort((a, b) => b.media - a.media || String(a.propietario).localeCompare(String(b.propietario), 'es'));
    // Menor y mayor media; si hay empate, el primero en orden alfabético (como la tarjeta del PBI) y los demás en "empates"
    const extremo = (val) => {
      const iguales = propietarios.filter((p) => Math.abs(p.media - val) < 1e-9).sort((a, b) => String(a.propietario).localeCompare(String(b.propietario), 'es'));
      return iguales.length ? Object.assign({}, iguales[0], { empates: iguales.slice(1).map((p) => p.propietario) }) : null;
    };
    return {
      n: sel.length, media: prom(dias), propietarios,
      menor: propietarios.length ? extremo(propietarios[propietarios.length - 1].media) : null,
      mayor: propietarios.length ? extremo(propietarios[0].media) : null,
      porArea: contar(sel, 'Área o Unidad de Negocio'), porCliente: contar(sel, 'Nombre del cliente'),
      excluidosGemco: f.incluirGemco ? 0 : gemco.filter((r) => {
        const [a, m] = anioMes(r['Fecha/Hora de apertura']);
        return (!f.anios || !f.anios.length || f.anios.includes(a)) && (!f.mes || m === f.mes) && (!f.propietario || r['Propietario del caso'] === f.propietario);
      }).length,
      anios: unicos(base.map((r) => anioMes(r['Fecha/Hora de apertura'])[0]).filter((a) => a !== null)).sort(),
      propietariosTodos: unicos(base.map((r) => r['Propietario del caso']).filter((x) => x !== null)).sort((a, b) => a.localeCompare(b, 'es')),
    };
  }

  /** Pipeline de oportunidades (P37–P38): por etapa, por línea × etapa, en ejecución y brecha sin stock. */
  function oportunidades(filas) {
    const total = filas.reduce((s, r) => s + num(r.Importe), 0);
    const etapasDatos = unicos(filas.map((r) => r.Etapa));
    const etapas = [...ETAPAS.filter((e) => etapasDatos.includes(e)), ...etapasDatos.filter((e) => !ETAPAS.includes(e))];
    const porEtapa = etapas.map((e) => {
      const sel = filas.filter((r) => r.Etapa === e);
      const v = sel.reduce((s, r) => s + num(r.Importe), 0);
      return { etapa: e, n: sel.length, importe: v, pct: total ? v / total : null };
    });
    const lineas = contar(filas, 'Línea de negocio', 'Importe').map((x) => x.k);
    const porLinea = lineas.map((l) => {
      const sel = filas.filter((r) => r['Línea de negocio'] === l);
      return { linea: l, total: sel.reduce((s, r) => s + num(r.Importe), 0), porEtapa: Object.fromEntries(etapas.map((e) => [e, sel.filter((r) => r.Etapa === e).reduce((s, r) => s + num(r.Importe), 0)])) };
    });
    const suma = (lista) => porEtapa.filter((x) => lista.includes(x.etapa)).reduce((s, x) => s + x.importe, 0);
    return { total, n: filas.length, etapas, porEtapa, porLinea, ejecucion: suma(ETAPAS_EJECUCION), sinStock: suma([ETAPA_SIN_STOCK]) };
  }

  /**
   * Brechas por ejecutivo (P39): facturado del mes, facturado a la fecha y por facturar del mes, por propietario.
   * Informa también lo que dejarían fuera los filtros de visual del PBI (hoy no se aplican).
   */
  function brechas(mes, aLaFecha, porFacturar) {
    const M = 'Monto Facturación Neto', A = 'Monto adjudicado (convertido)', P = 'Propietario de oportunidad';
    const props = new Map();
    const fila = (k) => { if (!props.has(k)) props.set(k, { propietario: k, mes: 0, fecha: 0, porFacturar: 0 }); return props.get(k); };
    mes.forEach((r) => { fila(r[P]).mes += num(r[M]); });
    aLaFecha.forEach((r) => { fila(r[P]).fecha += num(r[M]); });
    porFacturar.forEach((r) => { fila(r[P]).porFacturar += num(r[A]); });
    const lc = (s) => String(s || '').toLocaleLowerCase('es');
    const fueraMes = mes.filter((r) => !(typeof r['Factura Número'] === 'number' && r['Factura Número'] > 39486)
      || (lc(r['Nro Orden de Compra']).includes('1234') && lc(r['Nro Orden de Compra']).includes('garantía')));
    const fueraFecha = aLaFecha.filter((r) => !(typeof r['Factura Número'] === 'number' && r['Factura Número'] > 39290));
    const sumar = (a, k) => a.reduce((s, r) => s + num(r[k]), 0);
    return {
      propietarios: [...props.values()].sort((a, b) => b.fecha - a.fecha),
      totalMes: sumar(mes, M), totalFecha: sumar(aLaFecha, M), totalPorFacturar: sumar(porFacturar, A),
      nMes: mes.length, nFecha: aLaFecha.length, nPorFacturar: porFacturar.length,
      pbiFuera: { mes: { n: fueraMes.length, monto: sumar(fueraMes, M) }, fecha: { n: fueraFecha.length, monto: sumar(fueraFecha, M) } },
    };
  }

  /** Contratos (P40): contratos activados por coordinador × vendedor técnico y facturación del mes. */
  function contratos(ejecucion, facturacion) {
    const C = 'Coordinador de la cuenta', V = 'Vendedor Técnico';
    const act = ejecucion.filter((r) => r.Estado === 'Activado');
    const vendedores = unicos([...act, ...facturacion].map((r) => r[V])).sort((a, b) => String(a).localeCompare(String(b), 'es'));
    const tabla = (filas, valor) => {
      const coords = contar(filas, C, valor).map((x) => x.k);
      return coords.map((c) => {
        const sel = filas.filter((r) => r[C] === c);
        return { coordinador: c, total: valor ? sel.reduce((s, r) => s + num(r[valor]), 0) : sel.length,
          porVendedor: Object.fromEntries(vendedores.map((v) => [v, sel.filter((r) => r[V] === v).reduce((s, r) => s + (valor ? num(r[valor]) : 1), 0)])) };
      });
    };
    return {
      nActivados: act.length, nFilas: ejecucion.length, estados: contar(ejecucion, 'Estado'),
      totalFacturar: facturacion.reduce((s, r) => s + num(r['Facturación Neta Mes']), 0),
      vendedores, cantidad: tabla(act, null), monto: tabla(facturacion, 'Facturación Neta Mes'),
    };
  }

  return {
    SEMANAS, DIAS, ESCALA_KPI, colorKpi, visitas, mesesVisitas, visitasPorMes,
    EXCLUIR_PROPIETARIOS, CLIENTES_GEMCO_TS, ETAPAS, ETAPAS_EJECUCION, ETAPA_SIN_STOCK,
    casosAbiertos, casosHistoricos, anioMes, oportunidades, brechas, contratos,
    MESES, SUBTOTALES, TOTALES_EMPRESA, tabla, num, unicos,
    ordenPartidas, realPpto, esPptoAnual, detallePpto, lineasYtd, resumen, publicoPrivado, semanal,
    facturacionEmpresa, explorador, agrupar, EXCLUSIONES, excluir, esIntercompania,
  };
});
