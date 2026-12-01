/* secciones.js — secciones 1 a 6 del panel (equivalencia con páginas P02–P08 y P15 del Power BI).
 * Cada sección declara qué JSON necesita, sus filtros y cómo se dibuja. Las cifras salen de calculos.js.
 */
(function () {
  'use strict';
  const P = window.Panel, C = window.Calc;
  const { h, F, MES_CORTO } = P;

  const OPC_EMPRESA = [{ v: '', t: 'Todas' }, { v: 'GEMCO', t: 'GEMCO' }, { v: 'TS', t: 'TS (TecService)' }];
  const filtroEmpresa = () => P.filtroSelect({ etiqueta: 'Empresa', clave: 'empresa', opciones: OPC_EMPRESA });
  const notaCalculo = () => {
    const a = P.avisoCorte();
    return a ? P.nota('⚠ Calculado por el Excel al ' + F.fecha(a.corte) + ' (' + a.celda + '); última factura: ' + F.fecha(a.ultima) + '.') : null;
  };
  const claseLinea = (r) => {
    const n = r['Linea de Negocio'];
    return n === 'Ingresos Totales' ? 'total' : C.SUBTOTALES.includes(n) ? 'sub' : 'hoja';
  };
  const mm = (k) => (r) => F.mm(r[k]);
  const dMm = (k) => (r) => P.delta(r[k], F.mm(r[k]), 0.05);
  const dPct = (k) => (r) => P.delta(r[k], F.pct(r[k]), 0.0005);
  const anioValido = (ctx, disponibles) => (disponibles.includes(ctx.estado.anio) ? ctx.estado.anio : disponibles[disponibles.length - 1]);

  /* ============================================================ 1. Resumen */
  P.registrar({
    id: 'resumen', titulo: 'Resumen', nav: 'Resumen', unidad: 'MM$', datos: ['lineas_ytd'],
    bajada: (ctx) => 'Año ' + ctx.manifest.anio_en_curso + ' acumulado a la fecha: total YTD frente al presupuesto acumulado y al año anterior.',
    filtros: () => [filtroEmpresa()],
    render(cont, ctx) {
      const anio = ctx.manifest.anio_en_curso;
      const r = C.resumen(ctx.d.lineas_ytd, { anio, empresa: ctx.estado.empresa });
      const t = r.total;
      if (!t) { cont.append(P.tarjeta('Sin datos', null, P.nota('No hay fila de totales para esta selección.'))); return; }
      const avance = t['PPTO Anual'] ? t['Total YTD'] / t['PPTO Anual'] : null;
      cont.append(h('div', { class: 'kpis' },
        P.kpi({
          heroe: true, etiqueta: 'Total YTD ' + anio + (ctx.estado.empresa ? ' · ' + ctx.estado.empresa : ''), unidad: 'MM$', valor: F.mm(t['Total YTD']),
          extra: h('div', { class: 'desglose' },
            h('span', null, 'Facturación ', h('b', { text: F.mm(t.Ingresos) })),
            h('span', null, 'Descuentos más provisiones ', h('b', { text: F.mm(t['Provisión']) })),
            h('span', null, 'Guías de despacho ', h('b', { text: F.mm(t['Guías de Despacho']) }))),
        }),
        P.kpi({
          etiqueta: 'Total YTD vs PPTO acumulado al mes', valor: P.delta(t['Delta Presupuesto (%)'], F.pct(t['Delta Presupuesto (%)'])),
          detalle: [h('b', { text: F.mm(t['Delta Presupuesto ($)']) }), ' MM$ · PPTO acumulado ', h('b', { text: F.mm(t['Ppto. Acum. Al Mes']) })],
        }),
        P.kpi({
          etiqueta: 'Facturación vs año anterior a la fecha', valor: P.delta(t['Delta Año Anterior (%)'], F.pct(t['Delta Año Anterior (%)'])),
          detalle: [h('b', { text: F.mm(t['Delta Año Anterior ($)']) }), ' MM$ · ' + (anio - 1) + ' a la fecha ', h('b', { text: F.mm(t['Ingresos Año Anterior (AA)']) })],
        }),
        P.kpi({
          etiqueta: 'Avance sobre el PPTO anual', valor: F.pct(avance),
          detalle: ['PPTO anual ', h('b', { text: F.mm(t['PPTO Anual']) }), ' MM$'],
          extra: P.medidor(avance, 'Total YTD sobre PPTO anual'),
        }),
        P.kpi({
          etiqueta: 'Facturación ' + anio, unidad: 'MM$', valor: F.mm(t.Ingresos),
          detalle: 'Solo facturas, sin provisiones ni guías.',
        })));

      const porEmpresa = r.porEmpresa.map((x) => ({ nombre: x.Empresa, valor: x['Total YTD'], tok: P.TOK.empresa[x.Empresa] || '--gris-2' }));
      const porLinea = P.ordenarLineas(r.porLinea, (x) => x['Linea de Negocio'])
        .map((x) => ({ nombre: x['Linea de Negocio'], valor: x['Total YTD'], tok: P.tokLinea(x['Linea de Negocio']) }));
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Total YTD por empresa', 'MM$ · Total YTD = facturación + provisiones + guías', P.dona({ items: porEmpresa, etiqueta: 'Total YTD por empresa' })),
        P.tarjeta('Total YTD por línea de negocio', 'MM$ · Total YTD = facturación + provisiones + guías', P.dona({ items: porLinea, etiqueta: 'Total YTD por línea de negocio' }))));

      // Fuente, fechas y validaciones del build
      const m = ctx.manifest;
      const adv = m.validaciones.advertencias || [];
      const control = (m.totales_control.ingresos || {}).Factura || {};
      cont.append(P.tarjeta('Datos y validaciones', null,
        h('dl', { class: 'fichas' },
          h('dt', { text: 'Fecha de corte' }), h('dd', { text: F.fecha(m.fecha_corte) + ' (' + (m.fecha_corte_celda || 'Real_PPTO!J142') + ')' }),
          h('dt', { text: 'Última factura' }), h('dd', { text: m.fecha_max_facturas ? F.fecha(m.fecha_max_facturas) + ' (máx. Fecha de Tabla1)' : 'no disponible' }),
          m.semana_aa && m.semana_aa.semana ? [h('dt', { text: 'Semana del año' }), h('dd', { text: m.semana_aa.semana + ' (' + m.semana_aa.celda + ')' })] : null,
          h('dt', { text: 'Fuentes' }), h('dd', { text: m.fuentes.facturacion.archivo + ' · ' + m.fuentes.visitas.archivo }),
          h('dt', { text: 'Facturas (CLP)' }), h('dd', { text: Object.entries(control).map(([a, v]) => a + ': ' + F.clp(v)).join(' · ') })),
        h('details', { class: 'datos-info' },
          h('summary', { text: adv.length + ' advertencia' + (adv.length === 1 ? '' : 's') + ' del build' }),
          h('ul', null, adv.map((a) => h('li', { text: a })), (m.notas || []).map((n) => h('li', { text: 'Nota: ' + n })))),
        notaCalculo(ctx)));
    },
  });

  /* ============================================= 2. Real vs PPTO vs AA (P04, P15) */
  P.registrar({
    id: 'real-ppto', titulo: 'Real vs PPTO vs año anterior', nav: 'Real vs PPTO', unidad: 'MM$', datos: ['real_ppto'],
    bajada: 'Facturación real por mes frente al presupuesto y a los años anteriores.',
    filtros(ctx) {
      const filas = ctx.d.real_ppto;
      const anio = ctx.manifest.anio_en_curso;
      const partidas = C.ordenPartidas(C.unicos(filas.map((r) => r.Partida)), anio);
      const lineas = P.ordenarLineas(C.unicos(filas.filter((r) => !ctx.estado.empresa || r.Empresa === ctx.estado.empresa).map((r) => r.Catalogo)), (x) => x);
      return [
        filtroEmpresa(),
        P.filtroChips({ etiqueta: 'Partida', clave: 'partidas', multi: true, minimo: 1, desliza: true,
          opciones: partidas.map((p, i) => ({ v: p, t: p, tok: i < 8 ? '--serie-' + (i + 1) : '--gris-2' })) }),
        P.filtroChips({ etiqueta: 'Meses', clave: 'meses', multi: true, todos: 'Todos', desliza: true,
          opciones: MES_CORTO.map((m, i) => ({ v: i + 1, t: m })) }),
        P.filtroChips({ etiqueta: 'Línea de negocio', clave: 'lineas', multi: true, todos: 'Todas', desliza: true,
          opciones: lineas.map((l) => ({ v: l, t: l })) }),
      ];
    },
    render(cont, ctx) {
      const e = ctx.estado, t = ctx.t;
      const anio = ctx.manifest.anio_en_curso;
      const filas = ctx.d.real_ppto;
      const lineasValidas = C.unicos(filas.filter((r) => !e.empresa || r.Empresa === e.empresa).map((r) => r.Catalogo));
      const lineas = (e.lineas || []).filter((l) => lineasValidas.includes(l));
      const r = C.realPpto(filas, { empresa: e.empresa, lineas, meses: e.meses, anio });
      const tok = Object.fromEntries(r.partidas.map((p, i) => [p, i < 8 ? '--serie-' + (i + 1) : '--gris-2']));
      const sel = r.partidas.filter((p) => (e.partidas || []).includes(p));
      const visibles = sel.length ? sel : r.partidas.slice(0, 3);

      // Gráfico: columnas por mes, una serie por partida
      const g = h('div', { class: 'grafico', role: 'img', 'aria-label': 'Columnas por mes y partida. Los valores están en la tabla por mes.' });
      P.grafico(g, {
        grid: P.ejes.rejilla(),
        tooltip: P.tipEje({ dec: 1, titulo: (ps) => C.MESES[r.meses[ps[0].dataIndex] - 1] }),
        xAxis: P.ejes.cat(r.meses.map((m) => MES_CORTO[m - 1])),
        yAxis: P.ejes.val(),
        series: visibles.map((p) => ({
          name: p, type: 'bar', data: r.meses.map((m) => r.porMes[p][m - 1]), barMaxWidth: 24, barGap: '0%', barCategoryGap: '22%',
          itemStyle: { color: t.css(tok[p]), borderRadius: [3, 3, 0, 0], borderColor: t.superficie, borderWidth: 1 },
          emphasis: { focus: 'series' },
        })),
      });
      cont.append(P.tarjeta('Facturación real vs presupuesto y año anterior', 'MM$ por mes',
        P.leyenda(visibles.map((p) => ({ nombre: p, tok: tok[p] }))), g));

      // Tabla resumen: CLP MM y Vs % (vs año en curso). Como en el PBI, sin las partidas Privado/Público.
      const principales = r.partidas.filter((p) => /^\d{4}$/.test(p) || C.esPptoAnual(p)).sort((a, b) => a.localeCompare(b, 'es'));
      const etqMeses = r.meses.length === 12 ? 'año completo' : r.meses.map((m) => MES_CORTO[m - 1]).join(', ');
      const tResumen = P.tabla({
        titulo: 'Suma de los meses seleccionados (' + etqMeses + ').',
        cols: [
          { t: 'Partida', v: (p) => p },
          { t: 'MM$', v: (p) => F.mm(r.total[p]) },
          { t: 'Vs % (' + anio + ')', v: (p) => (r.vs[p] === null ? '' : P.delta(r.vs[p], F.pct(r.vs[p], 2))) },
        ],
        filas: principales, clase: (p) => (p === String(anio) ? 'sub' : null),
      });
      // Tabla por mes de las partidas elegidas
      const tMeses = P.tabla({
        cols: [{ t: 'Partida', v: (p) => p }, ...r.meses.map((m) => ({ t: C.MESES[m - 1], v: (p) => F.mm(r.porMes[p][m - 1]) })), { t: 'Total', v: (p) => F.mm(r.total[p]) }],
        filas: visibles,
      });
      cont.append(
        P.tarjeta('Total por partida y variación', 'MM$', h('div', { class: 'tabla-corta' }, tResumen),
          P.nota('Vs % (' + anio + ') = (real ' + anio + ' − partida) / partida, sobre los meses seleccionados.')),
        P.tarjeta('Detalle por mes', 'MM$', tMeses));

      // Detalle del PPTO por línea (P15)
      const d0 = C.detallePpto(filas, { empresa: e.empresa, lineas, partida: e.pptoPartida });
      const partida = d0.partidas.includes(e.pptoPartida) ? e.pptoPartida : d0.partidas[d0.partidas.length - 1];
      const d = partida === e.pptoPartida ? d0 : C.detallePpto(filas, { empresa: e.empresa, lineas, partida });
      const cats = P.ordenarLineas(d.catalogos, (x) => x);
      const g2 = h('div', { class: 'grafico', role: 'img', 'aria-label': 'Presupuesto por mes apilado por línea de negocio. Los valores anuales están en la tabla siguiente.' });
      P.grafico(g2, {
        grid: P.ejes.rejilla(),
        tooltip: P.tipEje({ dec: 1, total: true, titulo: (ps) => C.MESES[ps[0].dataIndex] + ' · ' + partida }),
        xAxis: P.ejes.cat(MES_CORTO),
        yAxis: P.ejes.val(),
        series: cats.map((c) => ({
          name: c, type: 'bar', stack: 'ppto', data: d.porMes[c], barMaxWidth: 28,
          itemStyle: { color: t.css(P.tokLinea(c)), borderColor: t.superficie, borderWidth: 1 },
          emphasis: { focus: 'series' },
        })),
      });
      const tPpto = P.tabla({
        cols: [{ t: 'Partida', v: (p) => p }, ...d.catalogos.map((c) => ({ t: c, v: (p) => F.mm(d.anual[p][c]) })), { t: 'Total', v: (p) => F.mm(d.totalPartida[p]) }],
        filas: d.partidas, clase: (p) => (p === partida ? 'sub' : null),
      });
      cont.append(P.tarjeta('Detalle del presupuesto por línea de negocio', 'MM$',
        P.filtroChips({ etiqueta: 'Presupuesto del gráfico', clave: 'pptoPartida', opciones: d.partidas.map((p) => ({ v: p, t: p })) }),
        P.leyenda(cats.map((c) => ({ nombre: c, tok: P.tokLinea(c) }))), g2, tPpto));

      cont.append(P.nota('* Los valores de esta sección solo representan ingresos por factura; no consideran descuentos por provisiones ni montos asociados a guías de despacho abiertas.'));
    },
  });

  /* ================================================ 3. Líneas de negocio YTD (P05) */
  const COLS_YTD = [
    { t: 'Línea de negocio', v: (r) => r['Linea de Negocio'] },
    { t: 'Facturación', v: mm('Ingresos') },
    { t: 'Descuentos más provisiones', v: mm('Provisión') },
    { t: 'Guías de despacho', v: mm('Guías de Despacho') },
    { t: 'Total YTD', v: mm('Total YTD') },
    { t: 'PPTO acum. al mes', v: mm('Ppto. Acum. Al Mes') },
    { t: 'Delta PPTO ($)', v: dMm('Delta Presupuesto ($)') },
    { t: 'Delta PPTO (%)', v: dPct('Delta Presupuesto (%)') },
    { t: 'Ingresos año anterior (AA)', v: mm('Ingresos Año Anterior (AA)') },
    { t: 'Delta AA ($)', v: dMm('Delta Año Anterior ($)') },
    { t: 'Delta AA (%)', v: dPct('Delta Año Anterior (%)') },
    { t: 'PPTO anual', v: mm('PPTO Anual') },
  ];
  P.registrar({
    id: 'lineas', titulo: 'Líneas de negocio YTD', nav: 'Líneas YTD', unidad: 'MM$', datos: ['lineas_ytd'],
    bajada: 'Comparativo por línea de negocio: facturación, provisiones, guías de despacho, presupuesto acumulado y año anterior.',
    filtros(ctx) {
      const anios = C.unicos(ctx.d.lineas_ytd.map((r) => r['Año'])).sort();
      return [
        P.filtroChips({ etiqueta: 'Año', clave: 'anio', opciones: anios.map((a) => ({ v: a, t: String(a) })) }),
        filtroEmpresa(),
        P.filtroChips({ etiqueta: 'Tipo de cliente', clave: 'tipoCliente', todos: 'General', opciones: [{ v: 'Público', t: 'Público' }, { v: 'Privado', t: 'Privado' }] }),
      ];
    },
    render(cont, ctx) {
      const e = ctx.estado;
      const anios = C.unicos(ctx.d.lineas_ytd.map((r) => r['Año'])).sort();
      const anio = anioValido(ctx, anios);
      const tipo = e.tipoCliente || 'General';
      const y = C.lineasYtd(ctx.d.lineas_ytd, { anio, empresa: e.empresa, tipo });
      const sufijo = anio + ' · ' + (tipo === 'General' ? 'todos los clientes' : 'clientes ' + tipo.toLowerCase() + 's') + (e.empresa ? ' · ' + e.empresa : '');
      cont.append(P.tarjeta('Comparativo por línea de negocio', 'MM$ · ' + sufijo,
        P.tabla({ cols: COLS_YTD, filas: y.filas, clase: claseLinea }), notaCalculo(ctx)));

      const porEmpresa = y.porEmpresa.map((x) => ({ nombre: x.Empresa, valor: x.Ingresos, tok: P.TOK.empresa[x.Empresa] || '--gris-2' }));
      const porLinea = P.ordenarLineas(y.porLinea, (x) => x['Linea de Negocio'])
        .map((x) => ({ nombre: x['Linea de Negocio'], valor: x.Ingresos, tok: P.tokLinea(x['Linea de Negocio']) }));
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Ingresos por empresa', 'facturación, MM$', P.dona({ items: porEmpresa, etiqueta: 'Facturación por empresa' })),
        P.tarjeta('Ingresos por línea de negocio', 'facturación, MM$', P.dona({ items: porLinea, etiqueta: 'Facturación por línea de negocio' }))));
      const aa = P.corteAnioAnterior(anio);
      cont.append(h('div', null,
        P.nota('* Los valores solo representan montos hasta la semana actual.'),
        P.nota('* La suma de provisiones más descuentos está actualizada a la fecha de actualización del Excel.'),
        aa ? h('p', { class: 'nota' }, '* Año anterior acumulado hasta la semana ' + aa.semana + ' del año (corte por número de semana, ' + aa.celda + '): del ',
          h('span', { class: 'sin-corte', text: F.fecha(aa.anio + '-01-01') }), ' al ', h('span', { class: 'sin-corte', text: F.fecha(aa.hasta) }), '.') : null));
    },
  });

  /* ==================================================== 4. Público / Privado (P06) */
  P.registrar({
    id: 'publico-privado', titulo: 'Público / Privado', nav: 'Público / Privado', unidad: 'MM$', datos: ['publico_privado'],
    bajada: 'Proporción de la facturación anual por tipo de cliente y por línea de negocio.',
    filtros(ctx) {
      const anios = C.unicos(ctx.d.publico_privado.map((r) => r['Año'])).sort();
      return [P.filtroChips({ etiqueta: 'Año', clave: 'anio', opciones: anios.map((a) => ({ v: a, t: String(a) })) })];
    },
    render(cont, ctx) {
      const anios = C.unicos(ctx.d.publico_privado.map((r) => r['Año'])).sort();
      const anio = anioValido(ctx, anios);
      const p = C.publicoPrivado(ctx.d.publico_privado, { anio });
      cont.append(P.tarjeta('Facturación por tipo de cliente y línea de negocio', 'MM$ · ' + anio, P.tabla({
        cols: [
          { t: 'Línea de negocio', v: (r) => r['Linea de Negocio'] },
          { t: 'Público', v: mm('Público') }, { t: '% Público', v: (r) => F.pct(r.pctPublico) },
          { t: 'Privado', v: mm('Privado') }, { t: '% Privado', v: (r) => F.pct(r.pctPrivado) },
          { t: 'Total', v: mm('TOTAL') },
        ],
        filas: p.filas, clase: claseLinea,
      })));
      const rec = p.recurrencia.map((r) => ({ nombre: r['Linea de Negocio'], valor: r.TOTAL, tok: P.TOK.recurrencia[r['Linea de Negocio']] }));
      const cli = p.total ? ['Público', 'Privado'].map((k) => ({ nombre: k, valor: p.total[k], tok: P.TOK.cliente[k] })) : [];
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Ingresos recurrentes vs no recurrentes', 'MM$ · ' + anio, P.dona({ items: rec, etiqueta: 'Recurrentes y no recurrentes' })),
        P.tarjeta('Ingresos por tipo de cliente', 'MM$ · ' + anio, P.dona({ items: cli, etiqueta: 'Público y privado' }))));
      cont.append(P.nota('En esta tabla el Excel agrupa REAS, Servicio Técnico y Trazabilidad dentro de Ingresos Recurrentes; en “Líneas de negocio YTD” aparecen bajo TS.'));
    },
  });

  /* ================================================ 5. Facturación por empresa (P03) */
  P.registrar({
    id: 'empresas', titulo: 'Facturación por empresa', nav: 'Por empresa', unidad: 'CLP', datos: ['facturacion'],
    bajada: 'Facturación mensual por empresa y año, desde las líneas de factura.',
    filtros(ctx) {
      const anios = C.unicos(ctx.d.facturacion.map((r) => r['Año'])).sort();
      return [
        P.filtroChips({ etiqueta: 'Tipo de cliente', clave: 'tipoCliente', todos: 'Todos', opciones: [{ v: 'Público', t: 'Público' }, { v: 'Privado', t: 'Privado' }] }),
        P.filtroChips({ etiqueta: 'Año del donut', clave: 'anio', opciones: anios.map((a) => ({ v: a, t: String(a) })) }),
      ];
    },
    render(cont, ctx) {
      const e = ctx.estado, t = ctx.t;
      const f = C.facturacionEmpresa(ctx.d.facturacion, { tipoCliente: e.tipoCliente });
      const anio = anioValido(ctx, f.anios);
      const sufijo = e.tipoCliente ? 'clientes ' + e.tipoCliente.toLowerCase() + 's' : 'todos los clientes';

      // Tabla Empresa × Año × Mes
      const filas = [];
      f.empresas.forEach((emp) => {
        filas.push({ grupo: emp });
        f.anios.filter((a) => f.celdas[emp][a]).forEach((a) => filas.push({ anio: a, meses: f.celdas[emp][a], total: f.totalAnio[emp][a] }));
      });
      filas.push({ grupo: 'Total empresas' });
      f.anios.forEach((a) => {
        const meses = C.MESES.map((_, i) => {
          const vals = f.empresas.map((emp) => (f.celdas[emp][a] ? f.celdas[emp][a][i] : null)).filter((v) => v !== null);
          return vals.length ? vals.reduce((s, v) => s + v, 0) : null;
        });
        filas.push({ anio: a, meses, total: f.totalPorAnio[a], esTotal: true });
      });
      cont.append(P.tarjeta('Facturación por empresa, año y mes', 'CLP · ' + sufijo, P.tabla({
        cols: [{ t: 'Empresa / año', v: (r) => String(r.anio) }, ...C.MESES.map((m, i) => ({ t: m, v: (r) => F.clp(r.meses[i]) })), { t: 'Total', v: (r) => F.clp(r.total) }],
        filas, clase: (r) => (r.esTotal ? 'sub' : 'hoja'),
      })));

      // Barras Empresa × Año (MM$) y donut del año elegido
      const orden = [...f.empresas].sort((a, b) => (f.totalAnio[b][anio] || 0) - (f.totalAnio[a][anio] || 0));
      const toks = t.ord(f.anios.length);
      const g = h('div', { class: 'grafico', style: 'height:' + (70 + orden.length * (f.anios.length * 20 + 22)) + 'px', role: 'img', 'aria-label': 'Facturación anual por empresa. Los valores están en la tabla.' });
      P.grafico(g, {
        grid: P.ejes.rejilla({ right: 18 }),
        tooltip: P.tipEje({ dec: 1, titulo: (ps) => ps[0].axisValueLabel }),
        yAxis: P.ejes.cat(orden, { inverse: true, axisLabel: { color: t.texto2, fontSize: 12, width: 92, overflow: 'break' } }),
        xAxis: P.ejes.val(),
        series: f.anios.map((a, i) => ({
          name: String(a), type: 'bar', data: orden.map((emp) => (f.totalAnio[emp][a] || 0) / 1e6), barMaxWidth: 18, barGap: '0%', barCategoryGap: '26%',
          itemStyle: { color: t.css(toks[i]), borderRadius: [0, 3, 3, 0], borderColor: t.superficie, borderWidth: 1 },
          emphasis: { focus: 'series' },
        })),
      });
      const dona = P.dona({
        etiqueta: 'Facturación por empresa ' + anio,
        items: ['Gemco', 'Incardia Biomedical', 'Gemco MMQ'].filter((x) => f.empresas.includes(x)).concat(f.empresas.filter((x) => !P.TOK.empresa3[x]))
          .map((emp) => ({ nombre: emp, valor: (f.totalAnio[emp][anio] || 0) / 1e6, tok: P.TOK.empresa3[emp] || '--gris-2' })),
      });
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Ingresos por empresa y año', 'MM$', P.leyenda(f.anios.map((a, i) => ({ nombre: String(a), tok: toks[i] }))), g),
        P.tarjeta('Ingresos por empresa', 'MM$ · ' + anio, dona)));
      cont.append(h('div', null,
        P.nota('* Los valores solo representan ingresos por factura. No se consideran descuentos por provisiones ni montos asociados a guías de despacho abiertas.'),
        f.excluidas ? P.nota('Fuera de la tabla: ' + F.num(f.excluidas) + ' línea(s) de factura sin empresa asignada (Empresa 3 vacía o #N/A), por ' + F.clp(f.montoExcluido) + '.') : null));
    },
  });

  /* ============================================================ 6. Semanal (P08) */
  const COLS_SEM = [
    { t: 'Línea de negocio', v: (r) => r['Linea de Negocio'] },
    ...['S1', 'S2', 'S3', 'S4', 'S5'].map((s) => ({ t: s, v: mm(s) })),
    { t: 'Acum. mes (mes actual)', v: mm('Acum Mes (Mes Actual)') },
    { t: 'PPTO mes actual', v: mm('Ppto Mes Actual') },
    { t: 'Delta ($) vs PPTO', v: dMm('Delta ($) (vs PPTO)') },
    { t: 'Delta (%) vs PPTO', v: dPct('Delta (%) (vs PPTO)') },
    { t: '$ mes anterior', v: mm('$ (vs Mes Anterior)') },
    { t: 'Delta ($) vs mes anterior', v: dMm('Delta ($) (vs Mes Anterior)') },
    { t: 'Delta (%) vs mes anterior', v: dPct('Delta (%) (vs Mes Anterior)') },
    { t: '$ mismo mes AA', v: mm('$ (vs Mismo Mes AA)') },
    { t: 'Delta ($) vs mismo mes AA', v: dMm('Delta ($) (vs Mismo Mes AA)') },
    { t: 'Delta (%) vs mismo mes AA', v: dPct('Delta (%) (vs Mismo Mes AA)') },
  ];
  function barrasSemana(filas, t, etiqueta, nombre) {
    const sem = ['S1', 'S2', 'S3', 'S4', 'S5'];
    const rotulo = nombre || ((r) => r['Linea de Negocio']);
    const toks = t.ord(5);
    const g = h('div', { class: 'grafico', style: 'height:' + (64 + filas.length * 30) + 'px', role: 'img', 'aria-label': etiqueta + '. Los valores están en la tabla.' });
    P.grafico(g, {
      grid: P.ejes.rejilla({ right: 18 }),
      tooltip: P.tipEje({ dec: 1, total: true, titulo: (ps) => ps[0].axisValueLabel }),
      yAxis: P.ejes.cat(filas.map(rotulo), { inverse: true, axisLabel: { color: t.texto2, fontSize: 12, width: 118, overflow: 'truncate' } }),
      xAxis: P.ejes.val(),
      series: sem.map((s, i) => ({
        name: s, type: 'bar', stack: 'mes', data: filas.map((r) => r[s] || 0), barMaxWidth: 16,
        itemStyle: { color: t.css(toks[i]), borderColor: t.superficie, borderWidth: 1 },
        emphasis: { focus: 'series' },
      })),
    });
    return [P.leyenda(sem.map((s, i) => ({ nombre: s, tok: toks[i] }))), g];
  }
  P.registrar({
    id: 'semanal', titulo: 'Facturación semanal', nav: 'Semanal', unidad: 'MM$', datos: ['semanal'],
    bajada(ctx) {
      const c = ctx.manifest.fecha_corte;
      return 'Mes actual por semana (S1: días 1 a 7 … S5: 29 a 31) y comparación con el presupuesto, el mes anterior y el año anterior.'
        + (c ? ' Mes actual según el Excel: ' + C.MESES[Number(c.slice(5, 7)) - 1].toLowerCase() + ' de ' + c.slice(0, 4) + '.' : '');
    },
    filtros: () => [filtroEmpresa()],
    render(cont, ctx) {
      const s = C.semanal(ctx.d.semanal, { empresa: ctx.estado.empresa });
      cont.append(P.tarjeta('Facturación semanal por línea de negocio', 'MM$',
        P.tabla({ cols: COLS_SEM, filas: s.filas, clase: claseLinea }), notaCalculo(ctx)));
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Mes actual por línea de negocio', 'MM$ por semana', barrasSemana(s.lineas, ctx.t, 'Facturación del mes por semana y línea')),
        s.totales.length ? P.tarjeta('Mes actual por empresa', 'MM$ por semana', barrasSemana(s.totales, ctx.t, 'Facturación del mes por semana y empresa', (r) => r.Empresa)) : null));
    },
  });

  /* ================================== 7. Clientes, marcas y productos (P10–P14) */
  const PESTANAS = [
    // pbi: exclusiones que aplican los visuales del PBI equivalentes (ver C.EXCLUSIONES)
    { v: 'clientes', t: 'Clientes', col: 'Nombre Cliente', sin: '(sin cliente)', top: 15, etq: 'Cliente', pbi: ['intercompania'] },
    { v: 'marcas', t: 'Marcas', col: 'Marca', sin: '(sin marca)', top: 10, etq: 'Marca', pbi: ['ningunFabricante', 'gastosGemco'] },
    { v: 'productos', t: 'Productos', col: 'Nombre Producto', sin: '(sin nombre)', top: 10, etq: 'Producto', pbi: ['sinNombre', 'costoCero'] },
  ];
  const ORDENES = [
    { v: 'ing', t: 'Ingresos', f: (a, b) => b.ing - a.ing },
    { v: 'margen', t: 'Margen', f: (a, b) => b.margen - a.margen },
    { v: 'margenPct', t: 'Margen % (costo > 0)', f: (a, b) => (b.margenPct ?? -Infinity) - (a.margenPct ?? -Infinity) },
    { v: 'nombre', t: 'Nombre (A–Z)', f: null },
  ];
  const LOTE = 50;
  const local7 = { q: '', limite: LOTE, firma: '', pestana: '' };   // búsqueda y paginación: no se guardan entre sesiones

  P.registrar({
    id: 'clientes', titulo: 'Clientes, marcas y productos', nav: 'Clientes', unidad: 'MM$ y CLP', datos: ['facturacion'],
    bajada: 'Ingresos, costos y margen desde las líneas de factura, por cliente, marca y producto.',
    filtros(ctx) {
      const f = ctx.d.facturacion;
      const anios = C.unicos(f.map((r) => r['Año'])).sort();
      const lineas = P.ordenarLineas(C.unicos(f.map((r) => r.Catalogo)).filter((x) => x !== null), (x) => x);
      const marcas = C.unicos(f.map((r) => r.Marca)).filter((x) => x !== null).sort((a, b) => a.localeCompare(b, 'es'));
      return [
        P.filtroChips({ etiqueta: 'Año', clave: 'anios', multi: true, todos: 'Todos', opciones: anios.map((a) => ({ v: a, t: String(a) })) }),
        P.filtroChips({ etiqueta: 'Tipo de cliente', clave: 'tipoCliente', todos: 'Todos', opciones: [{ v: 'Público', t: 'Público' }, { v: 'Privado', t: 'Privado' }] }),
        P.filtroSelect({ etiqueta: 'Marca', clave: 'marca', opciones: [{ v: '', t: 'Todas (' + marcas.length + ')' }, ...marcas.map((m) => ({ v: m, t: m }))] }),
        P.filtroChips({ etiqueta: 'Línea de negocio', clave: 'lineas', multi: true, todos: 'Todas', desliza: true, opciones: lineas.map((l) => ({ v: l, t: l })) }),
      ];
    },
    render(cont, ctx) {
      const e = ctx.estado, t = ctx.t;
      const todas = ctx.d.facturacion;
      const aniosTodos = C.unicos(todas.map((r) => r['Año'])).sort();
      const tokAnio = Object.fromEntries(aniosTodos.map((a, i) => [a, t.ord(aniosTodos.length)[i]]));
      const lineasValidas = C.unicos(todas.map((r) => r.Catalogo));
      const x = C.explorador(todas, {
        anios: (e.anios || []).filter((a) => aniosTodos.includes(a)),
        lineas: (e.lineas || []).filter((l) => lineasValidas.includes(l)),
        tipoCliente: e.tipoCliente, marca: e.marca,
      });
      const T = x.total;
      const sufijo = [
        x.anios.length === aniosTodos.length ? 'todos los años' : x.anios.join(', '),
        e.tipoCliente ? 'clientes ' + e.tipoCliente.toLowerCase() + 's' : null,
        e.marca || null,
      ].filter(Boolean).join(' · ');

      if (!x.filas.length) {
        cont.append(P.tarjeta('Sin datos', null, P.nota('No hay líneas de factura para esta combinación de filtros.')));
        return;
      }

      // Indicadores del período filtrado. Margen % principal: líneas con costo > 0 (como los medidores del PBI).
      const sinCostoTxt = (a) => h('span', null, 'Ingresos sin costo registrado: ', h('b', { text: F.pct(a.sinCostoPct) }), ' (MM$ ' + F.mm(a.sinCosto / 1e6) + ')');
      cont.append(h('div', { class: 'kpis' },
        P.kpi({ etiqueta: 'Ingresos', unidad: 'MM$', valor: F.mm(T.ing / 1e6), detalle: h('span', null, h('b', { text: F.num(T.n) }), ' líneas de factura') }),
        P.kpi({ etiqueta: 'Costos', unidad: 'MM$', valor: F.mm(T.cos / 1e6) }),
        P.kpi({ etiqueta: 'Margen', unidad: 'MM$', valor: F.mm(T.margen / 1e6) }),
        P.kpi({ etiqueta: 'Margen % (líneas con costo)', valor: F.pct(T.margenPct), detalle: sinCostoTxt(T) })));

      // Ingresos, costos y margen por año (P11–P13: donuts por año) y margen % por año (medidores)
      const medida = [['Ingresos', 'ing'], ['Costos', 'cos'], ['Margen', 'margen']];
      const gAnio = h('div', { class: 'grafico', role: 'img', 'aria-label': 'Ingresos, costos y margen por año. Los valores están en la tabla siguiente.' });
      P.grafico(gAnio, {
        grid: P.ejes.rejilla(),
        tooltip: P.tipEje({ dec: 1 }),
        xAxis: P.ejes.cat(medida.map((m) => m[0])),
        yAxis: P.ejes.val(),
        series: x.anios.map((a) => ({
          name: String(a), type: 'bar', data: medida.map((m) => x.porAnio[a][m[1]] / 1e6), barMaxWidth: 34, barGap: '0%', barCategoryGap: '24%',
          itemStyle: { color: t.css(tokAnio[a]), borderRadius: [3, 3, 0, 0], borderColor: t.superficie, borderWidth: 1 },
          emphasis: { focus: 'series' },
        })),
      });
      const tAnio = P.tabla({
        cols: [{ t: 'Año', v: (a) => String(a) },
          ...medida.map((m) => ({ t: m[0] + ' (MM$)', v: (a) => F.mm(x.porAnio[a][m[1]] / 1e6) })),
          { t: 'Margen % (costo > 0)', v: (a) => F.pct(x.porAnio[a].margenPct) },
          { t: 'Ingresos sin costo (%)', v: (a) => F.pct(x.porAnio[a].sinCostoPct) },
          { t: 'Margen % sobre el total (incluye líneas sin costo)', v: (a) => F.pct(x.porAnio[a].margenPctTotal) }],
        filas: x.anios,
      });
      const medidores = h('div', { class: 'kpis ajusta' }, x.anios.map((a) => P.kpi({
        etiqueta: 'Margen ' + a + ' %', valor: F.pct(x.porAnio[a].margenPct), detalle: sinCostoTxt(x.porAnio[a]),
        extra: P.medidor(x.porAnio[a].margenPct, 'Margen ' + a + ' sobre líneas con costo mayor a cero'),
      })));
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Ingresos, costos y margen por año', 'MM$ · ' + sufijo, P.leyenda(x.anios.map((a) => ({ nombre: String(a), tok: tokAnio[a] }))), gAnio, tAnio),
        P.tarjeta('Margen % por año', 'líneas con costo > 0 · ' + sufijo, medidores,
          P.nota('Como en los medidores del PBI, el margen % considera solo las líneas con costo registrado (> 0). Las líneas sin costo (servicios, por ejemplo) se informan aparte como “ingresos sin costo registrado”.'))));

      // Pestañas Clientes / Marcas / Productos
      const pest = PESTANAS.find((p) => p.v === e.pestana7) || PESTANAS[0];
      const orden = ORDENES.find((o) => o.v === e.orden7) || ORDENES[0];
      const porAnio = e.vista7 === 'anio';
      const modoPbi = e.modo7 === 'pbi';

      // Exclusiones: "Vista PBI" aplica las del PBI de esta pestaña; en "Todo", intercompañía queda fuera del
      // ranking de clientes salvo que se pida incluirla. Los indicadores y el gráfico por año no se ven afectados.
      const ids = modoPbi ? pest.pbi : (pest.v === 'clientes' && !e.inter7 ? ['intercompania'] : []);
      const ex = C.excluir(x.filas, ids);
      const nombre = (g) => (g.nombre === null || g.nombre === '' ? pest.sin : String(g.nombre));
      const inter = (g) => pest.v === 'clientes' && C.esIntercompania({ 'Nombre Cliente': g.nombre });
      const grupos = C.agrupar(ex.filas, pest.col);
      grupos.sort(orden.f || ((a, b) => nombre(a).localeCompare(nombre(b), 'es')));

      // Firma de filtros: si cambian, la lista vuelve a mostrar el primer lote
      const firma = JSON.stringify([e.anios, e.lineas, e.tipoCliente, e.marca, pest.v, orden.v, porAnio, ids]);
      if (firma !== local7.firma) { local7.firma = firma; local7.limite = LOTE; }
      if (pest.v !== local7.pestana) { local7.pestana = pest.v; local7.q = ''; }   // la búsqueda es de cada pestaña

      // Gráfico: principales por ingresos (como "Ventas por cliente" de P11 y el Top 10 de productos de P13)
      const top = [...grupos].filter((g) => g.ing > 0).sort((a, b) => b.ing - a.ing).slice(0, pest.top);
      const ejeTop = P.ejeBarrasH(top.map((g) => nombre(g) + (inter(g) ? ' (intercompañía)' : '')), { ancho: 150, fila: 30 });
      const gTop = h('div', { class: 'grafico', style: 'height:' + (28 + ejeTop.top + top.length * ejeTop.fila) + 'px', role: 'img', 'aria-label': pest.t + ' con mayores ingresos. Los valores están en la tabla.' });
      P.grafico(gTop, {
        grid: P.ejes.rejilla({ right: 40, top: ejeTop.top }),
        tooltip: P.tipEje({ dec: 1 }),
        yAxis: ejeTop.yAxis,
        xAxis: P.ejes.val(),
        series: [{
          name: 'Ingresos', type: 'bar', data: top.map((g) => g.ing / 1e6), barMaxWidth: ejeTop.barra,
          itemStyle: { color: t.css('--acento'), borderRadius: [0, 3, 3, 0] },
          label: { show: true, position: 'right', fontSize: 11, color: t.texto2, formatter: (p) => F.num(p.value, 1) },
        }],
      });

      // Columnas de la tabla
      const clp = (k) => (g) => F.clp(g[k]);
      // Margen % negativo en rojo (el signo menos ya lo distingue sin color)
      const pctRojo = (v) => (v === null ? '' : v < 0 ? h('span', { class: 'baja', text: F.pct(v) }) : F.pct(v));
      const celdaNombre = (g) => (inter(g) ? h('span', null, nombre(g), ' ', h('span', { class: 'etiqueta', text: 'Intercompañía' })) : nombre(g));
      const cols = [{ t: pest.etq, v: celdaNombre }];
      if (pest.v === 'productos') cols.push({ t: 'Marca', texto: true, v: (g) => g.marcas.join(' · ') });
      if (porAnio) {
        x.anios.forEach((a) => cols.push(
          { t: 'Ingresos ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].ing) : '') },
          { t: 'Costos ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].cos) : '') },
          { t: 'Margen ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].margen) : '') }));
        cols.push({ t: 'Ingresos total', v: clp('ing') }, { t: 'Margen total', v: clp('margen') });
      } else {
        if (pest.v === 'productos') cols.push({ t: 'Cantidad', v: (g) => F.num(g.cant, Number.isInteger(g.cant) ? 0 : 2) });
        cols.push({ t: 'Ingresos', v: clp('ing') }, { t: 'Costos', v: clp('cos') }, { t: 'Margen', v: clp('margen') },
          { t: 'Margen % (costo > 0)', v: (g) => pctRojo(g.margenPct) },
          { t: 'Ingresos sin costo (%)', v: (g) => F.pct(g.sinCostoPct) },
          { t: 'Margen % sobre el total', v: (g) => pctRojo(g.margenPctTotal) });
        if (pest.v === 'productos') cols.push({ t: 'Precio de venta (ingresos / cantidad)', v: (g) => F.clp(g.precio) });
        else cols.push({ t: 'Venta promedio por línea', v: clp('promLinea') });
        cols.push({ t: 'Líneas', v: (g) => F.num(g.n) });
      }

      // Zona de tabla: búsqueda y "mostrar más" se repintan aquí sin rehacer la sección
      const zona = h('div');
      const pintarTabla = () => {
        const q = local7.q.trim().toLocaleLowerCase('es');
        const vis = q ? grupos.filter((g) => nombre(g).toLocaleLowerCase('es').includes(q) || (pest.v === 'productos' && g.marcas.join(' ').toLocaleLowerCase('es').includes(q))) : grupos;
        const muestra = vis.slice(0, local7.limite);
        const tot = vis.reduce((s, g) => { s.ing += g.ing; s.cos += g.cos; return s; }, { ing: 0, cos: 0 });
        zona.replaceChildren(...[
          h('p', { class: 'ayuda', 'aria-live': 'polite' },
            F.num(vis.length) + ' ' + (vis.length === 1 ? pest.etq.toLowerCase() : pest.t.toLowerCase()) + (q ? ' que contienen “' + local7.q.trim() + '”' : '')
            + ' · Ingresos ' + F.clp(tot.ing) + ' · Margen ' + F.clp(tot.ing - tot.cos)
            + (vis.length > muestra.length ? ' · se muestran ' + F.num(muestra.length) : '')),
          P.tabla({ cols, filas: muestra, titulo: pest.t + ' ordenados por ' + orden.t.toLowerCase() + ' (CLP)' }),
          vis.length > muestra.length
            ? h('button', { type: 'button', class: 'chip mas', onclick: () => { local7.limite += LOTE * 4; pintarTabla(); } }, 'Mostrar ' + F.num(Math.min(LOTE * 4, vis.length - muestra.length)) + ' más')
            : null].filter(Boolean));
      };
      const buscador = h('input', {
        type: 'search', class: 'buscar', value: local7.q, placeholder: 'Buscar ' + pest.etq.toLowerCase() + (pest.v === 'productos' ? ' o marca' : '') + '…',
        'aria-label': 'Buscar ' + pest.etq.toLowerCase(),
        oninput: (ev) => { local7.q = ev.target.value; local7.limite = LOTE; pintarTabla(); },
      });
      pintarTabla();

      // Cuánto deja fuera cada exclusión activa
      const fuera = ex.detalle.length
        ? h('div', { class: 'excluido', role: 'note' },
          h('strong', { text: 'Fuera de este detalle' + (modoPbi ? ' (vista PBI)' : '') + ':' }),
          h('ul', null, ex.detalle.map((d) => h('li', null, d.texto + ' (' + d.pbi + '): ', h('b', { text: F.num(d.n) + ' líneas · ' + F.clp(d.ing) }))))
        )
        : (modoPbi ? h('p', { class: 'ayuda', text: 'La vista PBI no excluye nada en esta selección.' }) : null);

      cont.append(P.tarjeta('Detalle por ' + pest.etq.toLowerCase(), 'CLP · ' + sufijo,
        h('div', { class: 'filtros interno' },
          P.filtroChips({ etiqueta: 'Ver', clave: 'pestana7', opciones: PESTANAS.map((p) => ({ v: p.v, t: p.t })) }),
          P.filtroChips({ etiqueta: 'Datos', clave: 'modo7', opciones: [{ v: '', t: 'Todo' }, { v: 'pbi', t: 'Vista PBI' }] }),
          pest.v === 'clientes' && !modoPbi
            ? P.filtroChips({ etiqueta: 'Intercompañía', clave: 'inter7', opciones: [{ v: false, t: 'Fuera del ranking' }, { v: true, t: 'Incluir' }] })
            : null,
          P.filtroChips({ etiqueta: 'Columnas', clave: 'vista7', opciones: [{ v: '', t: 'Total del período' }, { v: 'anio', t: 'Por año' }] }),
          P.filtroSelect({ etiqueta: 'Ordenar por', clave: 'orden7', opciones: ORDENES.map((o) => ({ v: o.v, t: o.t })) }),
          h('label', { class: 'filtro crece' }, h('span', { class: 'etq', text: 'Buscar' }), buscador)),
        fuera,
        top.length ? h('div', null, h('p', { class: 'sub-titulo', text: pest.t + ' con mayores ingresos · MM$' }), gTop) : null,
        zona));

      cont.append(h('div', null,
        P.nota('* Solo líneas de factura (Tipo = Factura). No incluye provisiones (no tienen fecha, cliente ni producto) ni guías de despacho.'),
        P.nota('“Vista PBI” aplica en el detalle las exclusiones que hacen los visuales del Power BI (P10 a P14). Los indicadores y el gráfico por año siempre consideran todas las líneas.'),
        pest.v === 'productos' ? P.nota('Precio de venta = Σ ingresos / Σ cantidad. El PBI muestra el promedio simple de la columna Precio Venta por línea, que pesa igual una línea de 1 unidad que una de 100.') : null));
    },
  });

  /* ======================================================= utilidades fase 4 */
  /** Barras horizontales. series: [{nombre, datos, tok}]; apilado; dec; unidad; etiqueta(v, i) para el rótulo al final. */
  function barrasH({ categorias, series, apilado, dec = 0, unidad = '', etiqueta, ancho = 150, alto = 30, aria }) {
    const t = P.t;
    const eje = P.ejeBarrasH(categorias, { ancho, fila: alto });
    const g = h('div', { class: 'grafico', style: 'height:' + (44 + eje.top + categorias.length * eje.fila) + 'px', role: 'img', 'aria-label': (aria || 'Gráfico de barras') + '. Los valores están en la tabla.' });
    P.grafico(g, {
      grid: P.ejes.rejilla({ right: etiqueta ? 64 : 16, top: eje.top }),
      tooltip: P.tipEje({ dec, unidad, total: apilado && series.length > 1 }),
      yAxis: eje.yAxis,
      xAxis: P.ejes.val(dec === 0 ? { minInterval: 1 } : undefined),   // conteos: sin marcas fraccionarias repetidas
      series: series.map((s, i) => ({
        name: s.nombre, type: 'bar', stack: apilado ? 'a' : undefined, data: s.datos, barMaxWidth: eje.barra,
        itemStyle: { color: t.css(s.tok), borderColor: t.superficie, borderWidth: apilado ? 1 : 0, borderRadius: apilado ? 0 : [0, 3, 3, 0] },
        label: etiqueta && i === series.length - 1 ? { show: true, position: 'right', fontSize: 11, color: t.texto2, formatter: (p) => etiqueta(p.value, p.dataIndex) } : undefined,
        emphasis: { focus: 'series' },
      })),
    });
    return series.length > 1 ? [P.leyenda(series.map((s) => ({ nombre: s.nombre, tok: s.tok }))), g] : [g];
  }
  const narrativa = (...partes) => h('p', { class: 'narrativa' }, partes);
  const b = (txt) => h('b', { text: txt });
  const listaY = (arr) => (arr.length <= 1 ? arr.join('') : arr.slice(0, -1).join(', ') + ' y ' + arr[arr.length - 1]);
  /* ================================================================ 8. Visitas (P28) */
  P.registrar({
    id: 'visitas', titulo: 'Visitas', nav: 'Visitas', unidad: 'visitas', datos: ['visitas'],
    bajada: 'Visitas por ejecutivo y semana del mes, días efectivos y visitas por día frente a la meta.',
    filtros(ctx) {
      const v = ctx.d.visitas;
      const anios = C.unicos(v.map((r) => r['Año'])).sort();
      const anio = anios.includes(ctx.estado.anio) ? ctx.estado.anio : anios[anios.length - 1];
      const evo = C.visitasPorMes(v, anio);
      const conVis = evo.filter((m) => m.total > 0);
      const sel = evo.find((m) => m.mes === ctx.estado.mesV) || conVis[conVis.length - 1] || evo[evo.length - 1];
      return [
        P.filtroChips({ etiqueta: 'Año', clave: 'anio', opciones: anios.map((a) => ({ v: a, t: String(a) })) }),
        P.filtroChips({ etiqueta: 'Mes', clave: 'mesV', desliza: true, valor: sel ? sel.mes : '',
          opciones: evo.map((m) => ({ v: m.mes, t: m.mes.charAt(0).toUpperCase() + m.mes.slice(1, 3) })) }),
      ];
    },
    render(cont, ctx) {
      const v = ctx.d.visitas, t = ctx.t, e = ctx.estado;
      const anios = C.unicos(v.map((r) => r['Año'])).sort();
      const anio = anios.includes(e.anio) ? e.anio : anios[anios.length - 1];
      const evo = C.visitasPorMes(v, anio);   // todos los meses del archivo, también los que están en 0
      // Mes por defecto: el último con visitas > 0 (no el último bloque del archivo, que puede venir en 0)
      const conVis = evo.filter((m) => m.total > 0);
      const mesSel = evo.find((m) => m.mes === e.mesV) || conVis[conVis.length - 1] || evo[evo.length - 1];
      const vd = ctx.manifest.visitas_datos;
      // Fechas de los datos: Visitas (último día con visitas) y Facturación (corte del encabezado)
      cont.append(h('p', { class: 'fechas-datos' },
        'Datos de visitas al ', b(vd ? F.fecha(vd.fecha) : 's/i'), vd ? ' (último día con visitas registradas)' : ' (no se pudo leer el registro de visitas)',
        h('span', { class: 'sep', 'aria-hidden': 'true', text: ' · ' }), h('br', { class: 'solo-movil' }),
        'Facturación al ', b(F.fecha(ctx.manifest.fecha_corte)), ' (fecha de corte)'));
      if (!mesSel) { cont.append(P.tarjeta('Sin datos', null, P.nota('No hay visitas registradas para ' + anio + '.'))); return; }
      const mes = mesSel.mes;
      const x = C.visitas(v, { anio, mes });
      const T = x.total;
      const nomMes = mes + ' ' + anio;
      const enCurso = vd ? anio === Number(vd.fecha.slice(0, 4)) && mesSel.n === Number(vd.fecha.slice(5, 7)) : false;

      // Evolución mensual (se muestra también cuando el mes elegido no tiene visitas)
      const gEvo = h('div', { class: 'grafico', role: 'img', 'aria-label': 'Visitas por mes del año. Los valores están en la tabla.' });
      P.grafico(gEvo, {
        grid: P.ejes.rejilla(),
        tooltip: P.tip({ trigger: 'axis', axisPointer: { type: 'shadow' }, formatter: (ps) => { const r = evo[ps[0].dataIndex]; return '<b>' + r.mes + ' ' + anio + '</b><br>' + (r.total ? F.num(r.total) + ' visitas · ' + F.num(r.kpi, 2) + ' por día' : 'sin visitas registradas'); } }),
        xAxis: P.ejes.cat(evo.map((r) => r.mes.charAt(0).toUpperCase() + r.mes.slice(1, 3))),
        yAxis: P.ejes.val(),
        series: [{ name: 'Visitas', type: 'bar', barMaxWidth: 28, data: evo.map((r) => ({ value: r.total, itemStyle: { color: t.css(r.mes === mes ? '--acento' : '--gris-3'), borderRadius: [3, 3, 0, 0] } })),
          label: { show: true, position: 'top', fontSize: 10.5, color: t.texto2, formatter: (p) => (evo[p.dataIndex].total ? F.num(evo[p.dataIndex].kpi, 1) : '') } }],
      });
      const tarjetaEvo = P.tarjeta('Visitas por mes', 'visitas · ' + anio, gEvo, P.nota('Sobre cada barra, visitas por día del mes. En azul, el mes elegido.'));

      if (!T.total) {
        cont.append(P.tarjeta('Sin visitas registradas', 'visitas · ' + nomMes,
          P.nota(nomMes.charAt(0).toUpperCase() + nomMes.slice(1) + ' está en el archivo de Visitas (' + F.num(x.ejecutivos.length) + ' ejecutivos, '
            + F.num(T.dias) + ' días efectivos) pero sin visitas registradas.')), tarjetaEvo);
        return;
      }
      const pill = (r) => {
        if (r.kpi === null) return '';
        const col = C.colorKpi(r.cumplimiento);
        return col ? h('span', { class: 'pastilla', style: 'background:' + col + ';color:' + P.tinta(col), text: F.num(r.kpi, 2) }) : F.num(r.kpi, 2);
      };
      const conVisitas = x.ejecutivos.filter((r) => r.total > 0).length;

      cont.append(narrativa('En ', b(nomMes), enCurso ? ' (mes en curso)' : '', ', ', b(F.num(conVisitas)), ' de ', F.num(x.ejecutivos.length), ' ejecutivos registran visitas: ',
        b(F.num(T.total) + ' visitas'), ' en ', F.num(T.dias), ' días efectivos, es decir ', b(F.num(T.kpi, 2) + ' visitas por día'),
        T.meta !== null ? [' frente a una meta mínima de ', F.num(T.meta), ' (cumplimiento ', F.pct(T.cumplimiento, 0), ').'] : '.'));

      cont.append(h('div', { class: 'kpis' },
        P.kpi({ etiqueta: 'Visitas del mes', valor: F.num(T.total) }),
        P.kpi({ etiqueta: 'Días efectivos', valor: F.num(T.dias), detalle: 'suma de los ejecutivos' }),
        P.kpi({ etiqueta: 'Visitas por día', valor: F.num(T.kpi, 2), detalle: h('span', null, 'Meta mínima ', b(F.num(T.meta)), ' · cumplimiento ', b(F.pct(T.cumplimiento, 0))) }),
        P.kpi({ etiqueta: 'Ejecutivos con visitas', valor: F.num(conVisitas) + ' / ' + F.num(x.ejecutivos.length) })));

      const filas = [...x.ejecutivos, Object.assign({ vendedor: 'Total', esTotal: true }, T)];
      cont.append(P.tarjeta('Visitas por ejecutivo', 'visitas · ' + nomMes, P.tabla({
        cols: [{ t: 'Ejecutivo', v: (r) => r.vendedor },
          ...['S1', 'S2', 'S3', 'S4', 'S5'].map((s, i) => ({ t: s, v: (r) => F.num(r.s[i]) })),
          { t: 'Total', v: (r) => F.num(r.total) }, { t: 'Días efectivos', v: (r) => F.num(r.dias) },
          { t: 'Meta (visitas/día)', v: (r) => F.num(r.meta) }, { t: 'Visitas por día', v: pill },
          { t: 'Cumplimiento', v: (r) => F.pct(r.cumplimiento, 0) }],
        filas, clase: (r) => (r.esTotal ? 'total' : null),
      }),
      h('div', { class: 'escala', 'aria-label': 'Escala de color por cumplimiento (visitas por día / meta)' },
        h('span', { class: 'etq', text: 'Cumplimiento:' }),
        C.ESCALA_KPI.map(([lim, col], i) => h('span', { class: 'paso', style: 'background:' + col + ';color:' + P.tinta(col),
          text: (i === 0 ? '< ' : (i === C.ESCALA_KPI.length - 1 ? '≥ ' : '< ')) + F.num((i === C.ESCALA_KPI.length - 1 ? C.ESCALA_KPI[i - 1][0] : lim) * 100) + ' %' }))),
      P.nota('Visitas por día = Σ visitas / Σ días efectivos; en el total, la meta es la menor de los ejecutivos (como el PBI). Cumplimiento = visitas por día / meta.')));

      // Cobertura (P28: torta por ejecutivo) como barras ordenadas con participación
      const cob = x.ejecutivos.filter((r) => r.total > 0).sort((a, b2) => b2.total - a.total);
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Cobertura: participación de cada ejecutivo', 'visitas · ' + nomMes,
          ...barrasH({ categorias: cob.map((r) => r.vendedor), series: [{ nombre: 'Visitas', datos: cob.map((r) => r.total), tok: '--acento' }], unidad: 'visitas',
            etiqueta: (val) => F.num(val) + ' · ' + F.pct(val / T.total, 1), aria: 'Visitas por ejecutivo' })),
        tarjetaEvo));

      cont.append(P.nota('* Los días laborales efectivos corresponden a los días en los cuales los ejecutivos podrían haber realizado visitas. Para todos los meses, excepto el mes en curso, este valor se encuentra ajustado considerando vacaciones, días administrativos, licencias médicas y participación en congresos o ferias. Para el mes en curso se considera provisoriamente el total de días hábiles del mes, hasta contar con el dato final al cierre.'));
    },
  });

  /* ============================================================= 9. TecService (P34–P40) */
  const PEST_TS = [
    { v: 'abiertos', t: 'Casos abiertos' }, { v: 'historicos', t: 'Casos históricos' },
    { v: 'oportunidades', t: 'Oportunidades' }, { v: 'brechas', t: 'Brechas por ejecutivo' }, { v: 'contratos', t: 'Contratos' },
  ];
  const TOK_ESTADO = { 'Abierto': '--serie-1', 'Asignado': '--serie-2', 'En proceso': '--serie-3', 'Escalado': '--serie-8' };
  const TOK_AREA = { 'Esterilización': '--serie-2', 'Dental': '--serie-4', 'Endoscopia': '--serie-3', 'Imagenología': '--serie-7', 'Cardio': '--serie-8', 'Reas': '--gris-1' };
  const tokEtapa = (e) => { const i = C.ETAPAS.indexOf(e); return i >= 0 ? '--serie-' + (i + 1) : '--gris-2'; };
  const mmClp = (v) => F.mm(v / 1e6);

  function tsAbiertos(cont, ctx) {
    const a = C.casosAbiertos(ctx.d.ts_casos_abiertos);
    const pbi = ctx.d.ts_casos_abiertos.filter((r) => r['Nombre del cliente'] !== null).length;
    const porEstado = C.unicos(a.casos.map((r) => r.Estado)).map((s) => F.num(a.casos.filter((r) => r.Estado === s).length) + ' ' + s.toLowerCase());
    cont.append(narrativa('Al corte del ', b(F.fecha(ctx.manifest.fecha_corte)), ' hay ', b(F.num(a.n) + ' casos abiertos'), a.n ? [' (' + listaY(porEstado) + ')'] : '',
      ', con una media de ', b(F.num(a.mediaDias, 2) + ' días'), ' abiertos desde su apertura.'));
    cont.append(h('div', { class: 'kpis' },
      P.kpi({ etiqueta: 'Casos abiertos', valor: F.num(a.n) }),
      P.kpi({ etiqueta: 'Media de días abiertos', valor: F.num(a.mediaDias, 2) }),
      P.kpi({ etiqueta: 'Máx. días sin gestión', valor: a.casos.length ? F.num(Math.max(...a.casos.map((r) => r['Días desde última gestión'] || 0)), 1) : '' }),
      P.kpi({ etiqueta: 'Casos en la tabla del Excel', valor: F.num(a.filas), detalle: F.num(a.cerrados) + ' cerrados' })));
    const estados = Object.keys(TOK_ESTADO).filter((s) => a.estados.includes(s)).concat(a.estados.filter((s) => !TOK_ESTADO[s]));
    const props = a.propietarios;
    cont.append(h('div', { class: 'rejilla dos' },
      P.tarjeta('Casos abiertos por propietario', 'casos por estado',
        ...barrasH({ categorias: props.map((p) => p.propietario), apilado: true, unidad: 'casos', aria: 'Casos abiertos por propietario y estado',
          series: estados.map((s) => ({ nombre: s, tok: TOK_ESTADO[s] || '--gris-2', datos: props.map((p) => p.estados[s] || 0) })) }),
        P.tabla({ cols: [{ t: 'Propietario', v: (p) => p.propietario }, { t: 'Casos', v: (p) => F.num(p.n) }, { t: 'Media días abiertos', v: (p) => F.num(p.mediaDias, 1) },
          { t: 'Días desde última gestión (prom.)', v: (p) => F.num(p.mediaGestion, 1) }, { t: 'Días desde última gestión (máx.)', v: (p) => F.num(p.maxGestion, 1) }], filas: props })),
      P.tarjeta('Casos abiertos por cliente', 'casos', P.tabla({ cols: [{ t: 'Cliente', v: (c) => c.k || '(sin cliente)' }, { t: 'Casos', v: (c) => F.num(c.v) }], filas: a.porCliente }))));
    cont.append(P.tarjeta('Detalle de casos abiertos', 'días', P.tabla({
      cols: [{ t: 'Caso', v: (r) => r['Número del caso'] }, { t: 'Cliente', texto: true, v: (r) => r['Nombre del cliente'] || '(sin cliente)' }, { t: 'Propietario', texto: true, v: (r) => r['Propietario del caso'] },
        { t: 'Estado', texto: true, v: (r) => r.Estado }, { t: 'Días abierto', v: (r) => F.num(r['Días Abierto'], 1) }, { t: 'Días desde última gestión', v: (r) => F.num(r['Días desde última gestión'], 1) }],
      filas: a.casos,
    })));
    cont.append(h('div', null,
      P.nota('Casos abiertos = Estado distinto de “Cerrado”, sin los propietarios “' + C.EXCLUIR_PROPIETARIOS.join('” y “') + '” (como el gráfico de P34). Los casos sin cliente se incluyen como “(sin cliente)”.'),
      P.nota('Diferencia con el PBI: su tarjeta no filtra por Estado y cuenta las ' + F.num(pbi) + ' filas con cliente, incluidas las cerradas.')));
  }

  function tsHistoricos(cont, ctx) {
    const e = ctx.estado;
    const filas = ctx.d.ts_casos_historicos;
    const base = C.casosHistoricos(filas, { incluirGemco: !!e.gemcoTs });
    const anios = (e.aniosTs || []).filter((a) => base.anios.includes(a));
    const prop = base.propietariosTodos.includes(e.propTs) ? e.propTs : '';
    const x = C.casosHistoricos(filas, { anios, mes: e.mesTs || 0, propietario: prop, incluirGemco: !!e.gemcoTs });
    cont.append(h('div', { class: 'filtros interno' },
      P.filtroChips({ etiqueta: 'Año de apertura', clave: 'aniosTs', multi: true, todos: 'Todos', opciones: base.anios.map((a) => ({ v: a, t: String(a) })) }),
      P.filtroSelect({ etiqueta: 'Mes', clave: 'mesTs', opciones: [{ v: 0, t: 'Todos' }, ...C.MESES.map((m, i) => ({ v: i + 1, t: m }))] }),
      P.filtroSelect({ etiqueta: 'Propietario', clave: 'propTs', opciones: [{ v: '', t: 'Todos' }, ...base.propietariosTodos.map((p) => ({ v: p, t: p }))] }),
      P.filtroChips({ etiqueta: 'Clientes GEMCO (intercompañía)', clave: 'gemcoTs', opciones: [{ v: false, t: 'Excluir (como el PBI)' }, { v: true, t: 'Incluir' }] })));
    if (!x.n) { cont.append(P.tarjeta('Sin casos', null, P.nota('No hay casos históricos para esta selección.'))); return; }
    const areas = x.porArea.filter((a) => a.k !== null);
    const topA = areas[0];
    const top3 = x.porCliente.filter((c) => c.k !== null && !C.CLIENTES_GEMCO_TS.includes(c.k)).slice(0, 3);
    cont.append(narrativa('Históricamente se tiene registro de ', b(F.num(x.n) + ' casos'), ', con una media de duración (desde la fecha de apertura a la de cierre) de ', b(F.num(x.media, 2) + ' días'), '. ',
      x.propietarios.length > 1 ? ['En cuanto a la media de días por propietario, quien tiene la menor duración es ', b(x.menor.propietario), ', con ', F.num(x.menor.media, 2), ' días (', F.num(x.menor.n), x.menor.n === 1 ? ' caso' : ' casos',
        x.menor.empates.length ? '; empata con ' + listaY(x.menor.empates) : '', '), mientras que la mayor corresponde a ', b(x.mayor.propietario), ', con ', F.num(x.mayor.media, 2), ' días (', F.num(x.mayor.n), x.mayor.n === 1 ? ' caso' : ' casos',
        x.mayor.empates.length ? '; empata con ' + listaY(x.mayor.empates) : '', '). '] : '',
      topA ? ['A nivel de unidad de negocio, la mayor cantidad de casos proviene de ', b(topA.k), ' (', F.num(topA.v), ', ', F.pct(topA.v / x.n, 1), '). '] : '',
      top3.length ? ['Los clientes con más servicios requeridos son ', listaY(top3.map((c) => c.k + ' (' + F.num(c.v) + ')')), '.'] : ''));
    cont.append(h('div', { class: 'kpis' },
      P.kpi({ etiqueta: 'Casos históricos', valor: F.num(x.n) }),
      P.kpi({ etiqueta: 'Media de días por caso', valor: F.num(x.media, 2) }),
      P.kpi({ etiqueta: 'Propietarios', valor: F.num(x.propietarios.length) }),
      P.kpi({ etiqueta: 'Casos intercompañía fuera', valor: F.num(x.excluidosGemco), detalle: e.gemcoTs ? 'incluidos en las cifras' : 'clientes “Gemco” y “GEMCO S.A.”' })));
    const props = x.propietarios;
    const top10 = x.porCliente.slice(0, 10);
    cont.append(h('div', { class: 'rejilla dos' },
      P.tarjeta('Media de días por propietario', 'días',
        ...barrasH({ categorias: props.map((p) => p.propietario), series: [{ nombre: 'Media de días', datos: props.map((p) => p.media), tok: '--acento' }], dec: 2, unidad: 'días', alto: 24,
          etiqueta: (val, i) => F.num(val, 2) + ' · ' + F.num(props[i].n), aria: 'Media de días por propietario' }),
        P.nota('Al final de cada barra: media de días · cantidad de casos.')),
      h('div', { class: 'rejilla' },
        P.tarjeta('Casos por unidad de negocio', 'casos', P.dona({ unidad: 'casos', dec: 0, etiqueta: 'Casos por unidad de negocio',
          items: x.porArea.map((a) => ({ nombre: a.k === null ? '(sin área)' : a.k, valor: a.v, tok: a.k === null ? '--gris-3' : (TOK_AREA[a.k] || '--gris-2') })) }),
          x.porArea.some((a) => a.k === null) ? P.nota('El PBI deja fuera los casos sin área (' + F.num((x.porArea.find((a) => a.k === null) || {}).v || 0) + ') en esta vista.') : null),
        P.tarjeta('Top 10 clientes con más servicios requeridos', 'casos',
          ...barrasH({ categorias: top10.map((c) => c.k || '(sin cliente)'), series: [{ nombre: 'Casos', datos: top10.map((c) => c.v), tok: '--acento' }], unidad: 'casos',
            etiqueta: (val) => F.num(val), aria: 'Clientes con más casos' })))));
    cont.append(P.nota('Año y mes según la fecha de apertura del caso.'));
  }

  function tsOportunidades(cont, ctx) {
    const o = C.oportunidades(ctx.d.ts_oportunidades);
    const neg = o.porEtapa.find((x) => x.etapa === 'Negociación');
    cont.append(narrativa('A nivel general, se tiene un pipeline levantado para mantenciones correctivas, reparaciones y otros servicios de ', b('$' + F.num(o.total)), ' (', F.num(o.n), ' oportunidades). ',
      'De ese total, ', b('$' + F.num(o.ejecucion)), ' (', F.pct(o.ejecucion / o.total, 1), ') es pipeline en ejecución (OC recibida, en reparación/ejecución y facturación) y ',
      b('$' + F.num(o.sinStock)), ' (', F.pct(o.sinStock / o.total, 1), ') queda descartado por ahora por falta de stock (en espera de repuestos).'));
    cont.append(h('div', { class: 'kpis' },
      P.kpi({ etiqueta: 'Pipeline total', unidad: 'MM$', valor: mmClp(o.total), detalle: F.num(o.n) + ' oportunidades' }),
      P.kpi({ etiqueta: 'Pipeline en ejecución', unidad: 'MM$', valor: mmClp(o.ejecucion), detalle: F.pct(o.ejecucion / o.total, 1) + ' del total' }),
      P.kpi({ etiqueta: 'Brecha por falta de stock', unidad: 'MM$', valor: mmClp(o.sinStock), detalle: F.pct(o.sinStock / o.total, 1) + ' del total' }),
      P.kpi({ etiqueta: 'Presupuestado', unidad: 'MM$', valor: mmClp((o.porEtapa.find((x) => x.etapa === 'Presupuestado') || { importe: 0 }).importe) })));
    const etapas = [...o.porEtapa].sort((a, b2) => b2.importe - a.importe);
    cont.append(h('div', { class: 'rejilla dos' },
      P.tarjeta('Pipeline por etapa', 'MM$',
        ...barrasH({ categorias: etapas.map((x) => x.etapa), series: [{ nombre: 'Importe', datos: etapas.map((x) => x.importe / 1e6), tok: '--acento' }], dec: 1, unidad: 'MM$',
          etiqueta: (val, i) => F.num(val, 1) + ' · ' + F.pct(etapas[i].pct, 1), aria: 'Pipeline por etapa' }),
        P.tabla({ cols: [{ t: 'Etapa', v: (x) => x.etapa }, { t: 'Importe (CLP)', v: (x) => F.clp(x.importe) }, { t: '%', v: (x) => F.pct(x.pct, 2) }, { t: 'Oportunidades', v: (x) => F.num(x.n) },
          { t: 'En ejecución', v: (x) => (C.ETAPAS_EJECUCION.includes(x.etapa) ? 'Sí' : '') }],
        filas: [...etapas, { etapa: 'Total', importe: o.total, pct: 1, n: o.n, total: true }], clase: (x) => (x.total ? 'total' : null) })),
      P.tarjeta('Pipeline por unidad de negocio', 'MM$ por etapa',
        ...barrasH({ categorias: o.porLinea.map((l) => l.linea), apilado: true, dec: 1, unidad: 'MM$', ancho: 170, aria: 'Pipeline por línea de negocio y etapa',
          series: o.etapas.map((et) => ({ nombre: et, tok: tokEtapa(et), datos: o.porLinea.map((l) => l.porEtapa[et] / 1e6) })) }))));
    cont.append(h('div', null,
      P.nota('Pipeline en ejecución = etapas ' + listaY(C.ETAPAS_EJECUCION) + ' (definición del medidor del PBI).' + (neg ? ' La tabla de P38 además suma Negociación ($' + F.num(neg.importe) + '); aquí se muestra aparte.' : '')),
      P.nota('Brecha por falta de stock = etapa “' + C.ETAPA_SIN_STOCK + '”.')));
  }

  function tsBrechas(cont, ctx) {
    const x = C.brechas(ctx.d.ts_oportunidades_mes, ctx.d.ts_oportunidades_a_la_fecha, ctx.d.ts_oportunidades_por_facturar);
    const ps = x.propietarios;
    cont.append(narrativa('Respecto de las oportunidades del mes que se encuentran en etapa de facturación, el monto total por facturar asciende a ', b('$' + F.num(x.totalPorFacturar)),
      ' (', F.num(x.nPorFacturar), ' oportunidades). En el mes se han facturado ', b('$' + F.num(x.totalMes)), ' y, a la fecha, ', b('$' + F.num(x.totalFecha)), '.'));
    cont.append(h('div', { class: 'kpis' },
      P.kpi({ etiqueta: 'Por facturar del mes', unidad: 'MM$', valor: mmClp(x.totalPorFacturar), detalle: F.num(x.nPorFacturar) + ' oportunidades' }),
      P.kpi({ etiqueta: 'Facturado del mes', unidad: 'MM$', valor: mmClp(x.totalMes), detalle: F.num(x.nMes) + ' facturas' }),
      P.kpi({ etiqueta: 'Facturado a la fecha', unidad: 'MM$', valor: mmClp(x.totalFecha), detalle: F.num(x.nFecha) + ' facturas' })));
    const delMes = ps.filter((p) => p.mes || p.porFacturar).sort((a, b2) => (b2.mes + b2.porFacturar) - (a.mes + a.porFacturar));
    const aFecha = ps.filter((p) => p.fecha);
    cont.append(h('div', { class: 'rejilla dos' },
      P.tarjeta('Mes actual por ejecutivo', 'MM$',
        ...barrasH({ categorias: delMes.map((p) => p.propietario), dec: 1, unidad: 'MM$', aria: 'Facturado y por facturar del mes por ejecutivo',
          series: [{ nombre: 'Facturado del mes', tok: '--serie-1', datos: delMes.map((p) => p.mes / 1e6) }, { nombre: 'Por facturar del mes', tok: '--serie-2', datos: delMes.map((p) => p.porFacturar / 1e6) }] })),
      P.tarjeta('Facturado a la fecha por ejecutivo', 'MM$',
        ...barrasH({ categorias: aFecha.map((p) => p.propietario), series: [{ nombre: 'Facturado a la fecha', datos: aFecha.map((p) => p.fecha / 1e6), tok: '--acento' }], dec: 1, unidad: 'MM$',
          etiqueta: (val) => F.num(val, 1) + ' · ' + F.pct(val * 1e6 / x.totalFecha, 1), aria: 'Facturado a la fecha por ejecutivo' }))));
    cont.append(P.tarjeta('Detalle por ejecutivo', 'CLP', P.tabla({
      cols: [{ t: 'Ejecutivo', v: (p) => p.propietario }, { t: 'Facturado del mes', v: (p) => F.clp(p.mes) }, { t: '% del mes', v: (p) => (x.totalMes ? F.pct(p.mes / x.totalMes, 1) : '') },
        { t: 'Por facturar del mes', v: (p) => F.clp(p.porFacturar) }, { t: 'Facturado a la fecha', v: (p) => F.clp(p.fecha) }, { t: '% a la fecha', v: (p) => (x.totalFecha ? F.pct(p.fecha / x.totalFecha, 1) : '') }],
      filas: [...ps, { propietario: 'Total', mes: x.totalMes, porFacturar: x.totalPorFacturar, fecha: x.totalFecha, total: true }], clase: (p) => (p.total ? 'total' : null),
    })));
    const f = x.pbiFuera;
    cont.append(P.nota(f.mes.n || f.fecha.n
      ? 'Los filtros de visual del PBI (N° de factura y órdenes de compra de garantía) dejarían fuera ' + F.num(f.mes.n) + ' línea(s) del mes ($' + F.num(f.mes.monto) + ') y ' + F.num(f.fecha.n) + ' a la fecha ($' + F.num(f.fecha.monto) + '); el panel las incluye.'
      : 'Los filtros de visual del PBI (N° de factura y órdenes de compra de garantía) no dejan nada fuera con los datos actuales.'));
  }

  function tsContratos(cont, ctx) {
    const x = C.contratos(ctx.d.ts_ejecucion_contratos, ctx.d.ts_facturacion_contratos_mes);
    const tokV = Object.fromEntries(x.vendedores.map((v, i) => [v, i < 8 ? '--serie-' + (i + 1) : '--gris-2']));
    cont.append(narrativa('Este mes hay ', b(F.num(x.nActivados) + ' contratos activados'), ' a ejecutar, con un total de ', b('$' + F.num(x.totalFacturar)), ' a facturar por contratos ejecutados.'));
    cont.append(h('div', { class: 'kpis' },
      P.kpi({ etiqueta: 'Contratos a ejecutar', valor: F.num(x.nActivados), detalle: x.nFilas !== x.nActivados ? F.num(x.nFilas) + ' en la tabla' : 'todos activados' }),
      P.kpi({ etiqueta: '$ a facturar por contratos ejecutados', unidad: 'MM$', valor: mmClp(x.totalFacturar) })));
    const serie = (tab, div) => x.vendedores.map((v) => ({ nombre: v, tok: tokV[v], datos: tab.map((c) => c.porVendedor[v] / div) }));
    cont.append(h('div', { class: 'rejilla dos' },
      P.tarjeta('Ejecución de contratos por coordinador', 'contratos por vendedor técnico',
        ...barrasH({ categorias: x.cantidad.map((c) => c.coordinador), apilado: true, unidad: 'contratos', series: serie(x.cantidad, 1), aria: 'Contratos por coordinador y vendedor técnico' }),
        P.tabla({ cols: [{ t: 'Coordinador', v: (c) => c.coordinador }, ...x.vendedores.map((v) => ({ t: v, v: (c) => F.num(c.porVendedor[v]) })), { t: 'Total', v: (c) => F.num(c.total) }], filas: x.cantidad })),
      P.tarjeta('Facturación de contratos del mes por coordinador', 'MM$ por vendedor técnico',
        ...barrasH({ categorias: x.monto.map((c) => c.coordinador), apilado: true, dec: 1, unidad: 'MM$', series: serie(x.monto, 1e6), aria: 'Facturación de contratos por coordinador y vendedor técnico' }),
        P.tabla({ cols: [{ t: 'Coordinador', v: (c) => c.coordinador }, ...x.vendedores.map((v) => ({ t: v + ' (CLP)', v: (c) => F.clp(c.porVendedor[v]) })), { t: 'Total (CLP)', v: (c) => F.clp(c.total) }], filas: x.monto }))));
    cont.append(P.nota('Contratos a ejecutar = filas con Estado “Activado” en la tabla de ejecución de contratos. El $ a facturar suma toda la tabla de facturación de contratos del mes.'));
  }

  P.registrar({
    id: 'tecservice', titulo: 'TecService', nav: 'TecService', unidad: null,
    datos: ['ts_casos_abiertos', 'ts_casos_historicos', 'ts_oportunidades', 'ts_oportunidades_por_facturar', 'ts_oportunidades_mes', 'ts_oportunidades_a_la_fecha', 'ts_ejecucion_contratos', 'ts_facturacion_contratos_mes'],
    bajada: 'Servicio técnico: casos, oportunidades, brechas por ejecutivo y contratos.',
    filtros: () => [P.filtroChips({ etiqueta: 'Ver', clave: 'ts9', desliza: true, opciones: PEST_TS.map((p) => ({ v: p.v, t: p.t })) })],
    render(cont, ctx) {
      const p = PEST_TS.find((x) => x.v === ctx.estado.ts9) || PEST_TS[0];
      ({ abiertos: tsAbiertos, historicos: tsHistoricos, oportunidades: tsOportunidades, brechas: tsBrechas, contratos: tsContratos })[p.v](cont, ctx);
    },
  });

  /* Secciones 10 y 11 (láminas de Pipeline e Inventario): laminas.js */
})();
