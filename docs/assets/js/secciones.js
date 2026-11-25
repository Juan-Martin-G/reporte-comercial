/* secciones.js — secciones 1 a 6 del panel (equivalencia con páginas P02–P08 y P15 del Power BI).
 * Cada sección declara qué JSON necesita, sus filtros y cómo se dibuja. Las cifras salen de calculos.js.
 */
(function () {
  'use strict';
  const P = window.Panel, C = window.Calc;
  const { h, F, MES_CORTO } = P;

  const OPC_EMPRESA = [{ v: '', t: 'Todas' }, { v: 'GEMCO', t: 'GEMCO' }, { v: 'TS', t: 'TS (TecService)' }];
  const filtroEmpresa = () => P.filtroSelect({ etiqueta: 'Empresa', clave: 'empresa', opciones: OPC_EMPRESA });
  const notaCalculo = (ctx) => {
    const fuera = P.calculoFueraDeSemana();
    return fuera ? P.nota('⚠ Calculado por el Excel al ' + F.fecha(fuera.calculo) + ' (corte: ' + F.fecha(ctx.manifest.fecha_corte) + ').') : null;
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
          h('dt', { text: 'Fecha de corte' }), h('dd', { text: F.fecha(m.fecha_corte) + ' (última factura)' }),
          h('dt', { text: 'Fecha de cálculo' }), h('dd', { text: m.fecha_calculo ? F.fecha(m.fecha_calculo) + ' (=TODAY() guardado en el Excel)' : 'no disponible' }),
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
      cont.append(h('div', null,
        P.nota('* Los valores solo representan montos hasta la semana actual.'),
        P.nota('* La suma de provisiones más descuentos está actualizada a la fecha de actualización del Excel.')));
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
      const c = ctx.manifest.fecha_calculo;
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
    { v: 'clientes', t: 'Clientes', col: 'Nombre Cliente', sin: '(sin cliente)', top: 15, etq: 'Cliente' },
    { v: 'marcas', t: 'Marcas', col: 'Marca', sin: '(sin marca)', top: 10, etq: 'Marca' },
    { v: 'productos', t: 'Productos', col: 'Nombre Producto', sin: '(sin nombre de producto)', top: 10, etq: 'Producto' },
  ];
  const ORDENES = [
    { v: 'ing', t: 'Ingresos', f: (a, b) => b.ing - a.ing },
    { v: 'margen', t: 'Margen', f: (a, b) => b.margen - a.margen },
    { v: 'margenPct', t: 'Margen %', f: (a, b) => (b.margenPct ?? -Infinity) - (a.margenPct ?? -Infinity) },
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

      // Indicadores del período filtrado
      cont.append(h('div', { class: 'kpis' },
        P.kpi({ etiqueta: 'Ingresos', unidad: 'MM$', valor: F.mm(T.ing / 1e6), detalle: h('span', null, h('b', { text: F.num(T.n) }), ' líneas de factura') }),
        P.kpi({ etiqueta: 'Costos', unidad: 'MM$', valor: F.mm(T.cos / 1e6) }),
        P.kpi({ etiqueta: 'Margen', unidad: 'MM$', valor: F.mm(T.margen / 1e6) }),
        P.kpi({ etiqueta: 'Margen %', valor: F.pct(T.margenPct), detalle: h('span', null, 'Líneas con costo > 0: ', h('b', { text: F.pct(T.margenPctConCosto) })) })));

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
          { t: 'Margen %', v: (a) => F.pct(x.porAnio[a].margenPct) },
          { t: 'Margen % (costo > 0)', v: (a) => F.pct(x.porAnio[a].margenPctConCosto) }],
        filas: x.anios,
      });
      const medidores = h('div', { class: 'kpis ajusta' }, x.anios.map((a) => P.kpi({
        etiqueta: 'Margen ' + a + ' %', valor: F.pct(x.porAnio[a].margenPctConCosto),
        detalle: h('span', null, 'Sobre todas las líneas: ', h('b', { text: F.pct(x.porAnio[a].margenPct) })),
        extra: P.medidor(x.porAnio[a].margenPctConCosto, 'Margen ' + a + ' sobre líneas con costo mayor a cero'),
      })));
      cont.append(h('div', { class: 'rejilla dos' },
        P.tarjeta('Ingresos, costos y margen por año', 'MM$ · ' + sufijo, P.leyenda(x.anios.map((a) => ({ nombre: String(a), tok: tokAnio[a] }))), gAnio, tAnio),
        P.tarjeta('Margen % por año', sufijo, medidores,
          P.nota('Como en los medidores del PBI, el margen % por año considera solo las líneas con costo > 0. Muchas líneas (servicios, por ejemplo) no traen costo en el Excel y, sobre todas las líneas, el margen sale mayor.'))));

      // Pestañas Clientes / Marcas / Productos
      const pest = PESTANAS.find((p) => p.v === e.pestana7) || PESTANAS[0];
      const orden = ORDENES.find((o) => o.v === e.orden7) || ORDENES[0];
      const porAnio = e.vista7 === 'anio';
      const nombre = (g) => (g.nombre === null || g.nombre === '' ? pest.sin : String(g.nombre));
      const grupos = C.agrupar(x.filas, pest.col);
      grupos.sort(orden.f || ((a, b) => nombre(a).localeCompare(nombre(b), 'es')));

      // Firma de filtros: si cambian, la lista vuelve a mostrar el primer lote
      const firma = JSON.stringify([e.anios, e.lineas, e.tipoCliente, e.marca, pest.v, orden.v, porAnio]);
      if (firma !== local7.firma) { local7.firma = firma; local7.limite = LOTE; }
      if (pest.v !== local7.pestana) { local7.pestana = pest.v; local7.q = ''; }   // la búsqueda es de cada pestaña

      // Gráfico: principales por ingresos (como "Ventas por cliente" de P11 y el Top 10 de productos de P13)
      const top = [...grupos].filter((g) => g.ing > 0).sort((a, b) => b.ing - a.ing).slice(0, pest.top);
      const gTop = h('div', { class: 'grafico', style: 'height:' + (40 + top.length * 30) + 'px', role: 'img', 'aria-label': pest.t + ' con mayores ingresos. Los valores están en la tabla.' });
      P.grafico(gTop, {
        grid: P.ejes.rejilla({ right: 40 }),
        tooltip: P.tipEje({ dec: 1 }),
        yAxis: P.ejes.cat(top.map(nombre), { inverse: true, axisLabel: { color: t.texto2, fontSize: 11.5, width: 150, overflow: 'truncate' } }),
        xAxis: P.ejes.val(),
        series: [{
          name: 'Ingresos', type: 'bar', data: top.map((g) => g.ing / 1e6), barMaxWidth: 18,
          itemStyle: { color: t.css('--acento'), borderRadius: [0, 3, 3, 0] },
          label: { show: true, position: 'right', fontSize: 11, color: t.texto2, formatter: (p) => F.num(p.value, 1) },
        }],
      });

      // Columnas de la tabla
      const clp = (k) => (g) => F.clp(g[k]);
      // Margen % negativo en rojo (el signo menos ya lo distingue sin color)
      const pct = (g) => (g.margenPct === null ? '' : g.margenPct < 0 ? h('span', { class: 'baja', text: F.pct(g.margenPct) }) : F.pct(g.margenPct));
      const cols = [{ t: pest.etq, v: nombre }];
      if (pest.v === 'productos') cols.push({ t: 'Marca', v: (g) => g.marcas.join(' · ') });
      if (porAnio) {
        x.anios.forEach((a) => cols.push(
          { t: 'Ingresos ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].ing) : '') },
          { t: 'Costos ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].cos) : '') },
          { t: 'Margen ' + a, v: (g) => (g.porAnio[a] ? F.clp(g.porAnio[a].margen) : '') }));
        cols.push({ t: 'Ingresos total', v: clp('ing') }, { t: 'Margen total', v: clp('margen') });
      } else {
        if (pest.v === 'productos') cols.push({ t: 'Cantidad', v: (g) => F.num(g.cant, Number.isInteger(g.cant) ? 0 : 2) });
        cols.push({ t: 'Ingresos', v: clp('ing') }, { t: 'Costos', v: clp('cos') }, { t: 'Margen', v: clp('margen') }, { t: 'Margen %', v: pct });
        if (pest.v === 'productos') cols.push({ t: 'Precio venta promedio', v: (g) => F.clp(g.precioProm) });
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

      cont.append(P.tarjeta('Detalle por ' + pest.etq.toLowerCase(), 'CLP · ' + sufijo,
        h('div', { class: 'filtros interno' },
          P.filtroChips({ etiqueta: 'Ver', clave: 'pestana7', opciones: PESTANAS.map((p) => ({ v: p.v, t: p.t })) }),
          P.filtroChips({ etiqueta: 'Columnas', clave: 'vista7', opciones: [{ v: '', t: 'Total del período' }, { v: 'anio', t: 'Por año' }] }),
          P.filtroSelect({ etiqueta: 'Ordenar por', clave: 'orden7', opciones: ORDENES.map((o) => ({ v: o.v, t: o.t })) }),
          h('label', { class: 'filtro crece' }, h('span', { class: 'etq', text: 'Buscar' }), buscador)),
        top.length ? h('div', null, h('p', { class: 'sub-titulo', text: pest.t + ' con mayores ingresos · MM$' }), gTop) : null,
        zona));

      cont.append(h('div', null,
        P.nota('* Solo líneas de factura (Tipo = Factura). No incluye provisiones (no tienen fecha, cliente ni producto) ni guías de despacho.'),
        P.nota('Margen = ingresos − costos; margen % = margen / ingresos. Las líneas sin costo en el Excel cuentan con costo 0.')));
    },
  });

  /* ================================================ 8 a 10: fases siguientes */
  [
    ['visitas', 'Visitas', 'Visitas', 'Fase 4'],
    ['tecservice', 'TecService', 'TecService', 'Fase 4'],
    ['laminas', 'Pipeline e inventario', 'Pipeline', 'Fase 5'],
  ].forEach(([id, titulo, nav, fase]) => P.registrar({ id, titulo, nav, pendiente: fase }));
})();
