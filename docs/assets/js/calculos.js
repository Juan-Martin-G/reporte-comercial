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
  const nuevoAcc = () => ({ ing: 0, cos: 0, n: 0, ingC: 0, cosC: 0, cant: 0, precio: 0, nPrecio: 0 });
  function sumar(a, r) {
    const v = num(r['Total Linea Venta']), c = num(r['Total Costo Linea']);
    a.ing += v; a.cos += c; a.n += 1; a.cant += num(r.Cantidad);
    if (c > 0) { a.ingC += v; a.cosC += c; }
    if (typeof r['Precio Venta'] === 'number') { a.precio += r['Precio Venta']; a.nPrecio += 1; }
  }
  /** Medidas del PBI sobre un acumulador: Ingresos, Costos, Margen, Margen %, promedios. */
  function medidas(a) {
    return Object.assign(a, {
      margen: a.ing - a.cos,
      margenPct: a.ing ? (a.ing - a.cos) / a.ing : null,
      margenPctConCosto: a.ingC ? (a.ingC - a.cosC) / a.ingC : null,
      promLinea: a.n ? a.ing / a.n : null,
      precioProm: a.nPrecio ? a.precio / a.nPrecio : null,
    });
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

  return {
    MESES, SUBTOTALES, TOTALES_EMPRESA, tabla, num, unicos,
    ordenPartidas, realPpto, esPptoAnual, detallePpto, lineasYtd, resumen, publicoPrivado, semanal,
    facturacionEmpresa, explorador, agrupar,
  };
});
