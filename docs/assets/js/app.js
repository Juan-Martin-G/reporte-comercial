/* app.js — núcleo del panel: carga de datos, estado de filtros, navegación y piezas de interfaz.
 * Las secciones se registran en secciones.js con Panel.registrar({...}).
 */
(function () {
  'use strict';

  const Panel = (window.Panel = { secciones: [], estado: {}, manifest: null, t: null });
  const $ = (s, r) => (r || document).querySelector(s);

  /* ------------------------------------------------------------------ DOM */
  function h(tag, attrs, ...hijos) {
    const el = document.createElement(tag);
    if (attrs) {
      for (const [k, v] of Object.entries(attrs)) {
        if (v === null || v === undefined || v === false) continue;
        if (k === 'class') el.className = v;
        else if (k === 'text') el.textContent = v;
        else if (k === 'style') el.style.cssText = v;
        else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
        else el.setAttribute(k, v === true ? '' : v);
      }
    }
    for (const c of hijos.flat(Infinity)) {
      if (c === null || c === undefined || c === false) continue;
      el.append(c.nodeType ? c : document.createTextNode(String(c)));
    }
    return el;
  }
  const esc = (s) => String(s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  /* -------------------------------------------------------------- formatos */
  const nf = {};
  const fmtNum = (d) => nf[d] || (nf[d] = new Intl.NumberFormat('es-CL', { minimumFractionDigits: d, maximumFractionDigits: d, useGrouping: 'always' }));
  const vacio = (v) => v === null || v === undefined || (typeof v === 'number' && !isFinite(v));
  const F = {
    num: (v, d = 0) => (vacio(v) ? '' : fmtNum(d).format(Math.abs(v) < 0.5 * Math.pow(10, -d) ? 0 : v)),
    mm: (v, d = 1) => F.num(v, d),                                  // MM$
    clp: (v) => (vacio(v) ? '' : '$' + F.num(Math.round(v), 0)),    // pesos
    pct: (frac, d = 1) => (vacio(frac) ? '' : F.num(frac * 100, d) + ' %'),   // espacio duro: el % no queda solo en otra línea
    fecha: (iso) => (iso ? iso.slice(8, 10) + '-' + iso.slice(5, 7) + '-' + iso.slice(0, 4) : ''),
  };
  const MES_CORTO = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];

  /* ----------------------------------------------------------------- color */
  function luminancia(hex) {
    const m = /^#?([0-9a-f]{6})$/i.exec(hex.trim());
    if (!m) return 0;
    const c = [0, 2, 4].map((i) => parseInt(m[1].slice(i, i + 2), 16) / 255)
      .map((x) => (x <= 0.03928 ? x / 12.92 : Math.pow((x + 0.055) / 1.055, 2.4)));
    return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2];
  }
  /** Tinta para texto dentro de un relleno: blanco, salvo sobre tonos claros (amarillo, celestes). */
  const tinta = (hex) => (luminancia(hex) > 0.40 ? '#0b0b0b' : '#ffffff');

  function leerTema() {
    const cs = getComputedStyle(document.documentElement);
    const css = (n) => cs.getPropertyValue(n).trim();
    return {
      css,
      superficie: css('--superficie'), texto: css('--texto'), texto2: css('--texto-2'), mudo: css('--mudo'),
      grid: css('--grid'), eje: css('--eje'),
      ord: (n) => { const base = n <= 3 ? [1, 2, 3].map((i) => '--ord3-' + i) : [1, 2, 3, 4, 5].map((i) => '--ord5-' + i); return base.slice(-n); },
    };
  }

  // Color por entidad (fijo: un filtro nunca repinta a las que quedan).
  const SLOT_LINEA = { 'Servicio Técnico': 1, 'E. Esterilización': 2, 'E. Endoscopía': 3, 'Dental': 4, 'C. Endoscopía': 5, 'C. Esterilización': 6, 'MMQ': 7, 'Incardia': 8 };
  const GRIS_LINEA = { 'REAS': 1, 'Trazabilidad': 2, 'Otros': 3 };
  Panel.ORDEN_LINEAS = [...Object.keys(SLOT_LINEA), ...Object.keys(GRIS_LINEA)];
  Panel.tokLinea = (n) => (SLOT_LINEA[n] ? '--serie-' + SLOT_LINEA[n] : '--gris-' + (GRIS_LINEA[n] || 3));
  Panel.ordenarLineas = (arr, nombre) => [...arr].sort((a, b) => {
    const ia = Panel.ORDEN_LINEAS.indexOf(nombre(a)), ib = Panel.ORDEN_LINEAS.indexOf(nombre(b));
    return (ia < 0 ? 99 : ia) - (ib < 0 ? 99 : ib);
  });
  Panel.TOK = {
    empresa: { GEMCO: '--serie-1', TS: '--serie-2' },
    empresa3: { 'Gemco': '--serie-1', 'Incardia Biomedical': '--serie-2', 'Gemco MMQ': '--serie-3' },
    cliente: { 'Público': '--serie-1', 'Privado': '--serie-2' },
    recurrencia: { 'Ingresos Recurrentes': '--serie-1', 'Ingresos No Recurrentes': '--serie-2' },
  };

  /* ----------------------------------------------------------------- datos */
  const cache = {};
  function cargar(nombre) {
    if (!cache[nombre]) {
      cache[nombre] = fetch('data/' + nombre + '.json', { cache: 'no-cache' })
        .then((r) => { if (!r.ok) throw new Error('No se pudo leer data/' + nombre + '.json (' + r.status + ')'); return r.json(); })
        .then((j) => (nombre === 'manifest' ? j : window.Calc.tabla(j)));
    }
    return cache[nombre];
  }

  /* ---------------------------------------------------------------- estado */
  const CLAVE = 'reporte-comercial-filtros';
  function guardar() { try { sessionStorage.setItem(CLAVE, JSON.stringify(Panel.estado)); } catch (e) { /* sin almacenamiento */ } }
  function recuperar() { try { return JSON.parse(sessionStorage.getItem(CLAVE)) || {}; } catch (e) { return {}; } }
  /** Cambia un filtro; el valor queda para todas las secciones que lo usan. */
  Panel.fijar = function (clave, valor) {
    Panel.estado[clave] = valor;
    guardar();
    pintar();
  };

  /* -------------------------------------------------------------- gráficos */
  let vivos = [];
  let pendientes = [];
  const sinMovimiento = window.matchMedia('(prefers-reduced-motion: reduce)').matches;

  /** Encola un gráfico ECharts; se crea cuando el contenedor ya está en el documento. */
  Panel.grafico = function (el, opcion) { pendientes.push([el, opcion]); return el; };

  function crearPendientes() {
    const cola = pendientes; pendientes = [];
    if (!window.echarts) { if (cola.length) mostrarError('No se pudo cargar la librería de gráficos (ECharts). Las tablas siguen disponibles.'); return; }
    for (const [el, opcion] of cola) {
      if (!el.isConnected) continue;
      const g = window.echarts.init(el, null, { renderer: 'canvas' });
      g.setOption(Object.assign({
        animation: !sinMovimiento, animationDuration: 250, animationDurationUpdate: 0,
        textStyle: { fontFamily: 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif' },
        aria: { enabled: true },
      }, opcion));
      vivos.push(g);
    }
  }
  function liberarGraficos() { vivos.forEach((g) => g.dispose()); vivos = []; pendientes = []; }

  Panel.ejes = {
    rejilla: (extra) => Object.assign({ left: 4, right: 10, top: 14, bottom: 4, containLabel: true }, extra),
    cat: (datos, extra) => Object.assign({
      type: 'category', data: datos,
      axisLine: { lineStyle: { color: Panel.t.eje } }, axisTick: { show: false },
      axisLabel: { color: Panel.t.mudo, fontSize: 11, interval: 0, hideOverlap: true },
    }, extra),
    val: (extra) => Object.assign({
      type: 'value',
      axisLine: { show: false }, axisTick: { show: false },
      axisLabel: { color: Panel.t.mudo, fontSize: 11, formatter: (v) => F.num(v, 0) },
      splitLine: { lineStyle: { color: Panel.t.grid, type: 'solid', width: 1 } },
      splitNumber: 4,
    }, extra),
  };
  /** Teléfono (< 640 px): en barras horizontales el nombre va sobre la barra, a todo el ancho, en vez de truncarse al costado. */
  const MQ_ESTRECHO = window.matchMedia('(max-width: 639px)');
  Panel.estrecho = () => MQ_ESTRECHO.matches;
  /**
   * Eje de categorías para barras horizontales. Devuelve {yAxis, fila, barra, top}: fila = alto por categoría (px),
   * barra = grosor máximo, top = margen superior de la rejilla. ancho = ancho máximo del rótulo al costado (escritorio).
   */
  Panel.ejeBarrasH = function (categorias, { ancho = 150, fila = 30 } = {}) {
    const t = Panel.t;
    if (!Panel.estrecho()) {
      return { yAxis: Panel.ejes.cat(categorias, { inverse: true, axisLabel: { color: t.texto2, fontSize: 11.5, width: ancho, overflow: 'truncate' } }), fila, barra: 18, top: 14 };
    }
    return {
      yAxis: Panel.ejes.cat(categorias, {
        inverse: true, z: 5, axisLine: { show: false },
        axisLabel: { inside: true, align: 'left', verticalAlign: 'bottom', padding: [0, 0, 10, 1], color: t.texto2, fontSize: 12, width: Math.max(160, window.innerWidth - 90), overflow: 'truncate' },
      }),
      fila: fila + 16, barra: 14, top: 26,
    };
  };

  Panel.tip = function (extra) {
    const t = Panel.t;
    return Object.assign({
      confine: true, backgroundColor: t.superficie, borderColor: t.eje, borderWidth: 1, padding: [8, 10],
      textStyle: { color: t.texto, fontSize: 12.5 },
      extraCssText: 'border-radius:8px;box-shadow:0 6px 20px rgba(0,0,0,.14);max-width:280px;white-space:normal;',
    }, extra);
  };
  const filaTip = (color, nombre, valor) =>
    '<div style="display:flex;align-items:center;gap:10px;justify-content:space-between;margin-top:3px">'
    + '<span style="color:' + Panel.t.texto2 + '"><span style="display:inline-block;width:12px;height:3px;border-radius:2px;background:' + color
    + ';vertical-align:middle;margin-right:6px"></span>' + esc(nombre) + '</span><b style="font-variant-numeric:tabular-nums">' + esc(valor) + '</b></div>';
  /** Tooltip de eje: una fila por serie, con total opcional. */
  Panel.tipEje = function (opts) {
    const o = Object.assign({ dec: 1, unidad: 'MM$', total: false, titulo: (p) => p[0].axisValueLabel }, opts);
    return Panel.tip({
      trigger: 'axis', axisPointer: { type: 'shadow', shadowStyle: { color: 'rgba(127,127,127,0.10)' } },
      formatter: (ps) => {
        const filas = ps.filter((p) => !vacio(p.value) && (ps.length <= 4 || p.value !== 0));
        let s = '<div style="font-weight:650">' + esc(o.titulo(ps)) + ' <span style="font-weight:400;color:' + Panel.t.mudo + '">· ' + esc(o.unidad) + '</span></div>';
        filas.forEach((p) => { s += filaTip(p.color, p.seriesName, F.num(p.value, o.dec)); });
        if (o.total && filas.length > 1) s += '<div style="border-top:1px solid ' + Panel.t.grid + ';margin-top:5px;padding-top:2px">' + filaTip('transparent', 'Total', F.num(filas.reduce((a, p) => a + p.value, 0), o.dec)) + '</div>';
        return s;
      },
    });
  };

  /* ------------------------------------------------------- piezas de interfaz */
  Panel.h = h; Panel.F = F; Panel.MES_CORTO = MES_CORTO; Panel.tinta = tinta;

  Panel.tarjeta = (titulo, unidad, ...hijos) => h('article', { class: 'tarjeta' },
    h('h3', null, titulo, unidad ? h('span', { class: 'unidad', text: ' · ' + unidad }) : null), hijos);
  Panel.nota = (texto) => h('p', { class: 'nota', text: texto });

  Panel.leyenda = (items) => h('div', { class: 'leyenda' },
    items.map((i) => h('span', null, h('i', { style: 'background:var(' + i.tok + ')' }), i.nombre)));

  /** Variación con signo, flecha y color (nunca solo color). bueno = hacia dónde es favorable. */
  Panel.delta = function (v, texto, umbral) {
    if (vacio(v)) return '';
    if (Math.abs(v) < (umbral || 1e-9)) return texto;   // lo que se muestra como cero no lleva flecha
    const sube = v > 0;
    return h('span', { class: sube ? 'sube' : 'baja' }, (sube ? '▲ ' : '▼ ') + texto);
  };

  /** Tabla con primera columna fija. cols: [{t, v(fila) -> texto|nodo}], filas, clase(fila). {grupo:'x'} = fila de grupo. */
  Panel.tabla = function ({ cols, filas, clase, titulo }) {
    const tabla = h('table', { class: 'datos' });
    if (titulo) tabla.append(h('caption', { text: titulo }));
    tabla.append(h('thead', null, h('tr', null, cols.map((c) => h('th', { scope: 'col', class: c.texto ? 'txt' : null, text: c.t })))));
    const cuerpo = h('tbody');
    filas.forEach((f) => {
      if (f && f.grupo !== undefined) { cuerpo.append(h('tr', { class: 'grupo' }, h('th', { scope: 'rowgroup', colspan: cols.length, text: f.grupo }))); return; }
      const tr = h('tr', { class: clase ? clase(f) : null });
      cols.forEach((c, i) => {
        const v = c.v(f);
        const cont = vacio(v) ? '' : v;
        // c.texto: columna de texto (a la izquierda, ancho acotado y texto completo en el title)
        tr.append(i === 0 ? h('th', { scope: 'row' }, cont)
          : h('td', { class: [cont === '' ? 'vacio' : '', c.texto ? 'txt' : ''].join(' ').trim() || null, title: c.texto && typeof cont === 'string' ? cont : null }, cont));
      });
      cuerpo.append(tr);
    });
    tabla.append(cuerpo);
    const scroll = h('div', { class: 'tabla-scroll', tabindex: '0', role: 'region', 'aria-label': titulo || 'Tabla de datos' }, tabla);
    // Degradado en el borde derecho mientras quedan columnas por ver (en teléfono la tabla se desliza)
    const marco = h('div', { class: 'tabla-marco' }, scroll);
    const marcar = () => marco.classList.toggle('mas-der', scroll.scrollLeft + scroll.clientWidth < scroll.scrollWidth - 2);
    scroll.addEventListener('scroll', marcar, { passive: true });
    if (window.ResizeObserver) new ResizeObserver(marcar).observe(scroll);
    return marco;
  };

  /** Indicador: etiqueta, valor y detalle. */
  Panel.kpi = function ({ etiqueta, valor, unidad, detalle, heroe, extra }) {
    return h('div', { class: 'kpi' + (heroe ? ' heroe' : '') },
      h('div', { class: 'etq', text: etiqueta }),
      h('div', { class: 'valor' }, unidad ? h('span', { class: 'unidad', text: unidad }) : null, valor),
      detalle ? h('div', { class: 'det' }, detalle) : null, extra || null);
  };
  Panel.medidor = function (frac, etiqueta) {
    const p = Math.max(0, Math.min(1, frac || 0));
    return h('div', { class: 'medidor', role: 'meter', 'aria-valuemin': '0', 'aria-valuemax': '100', 'aria-valuenow': String(Math.round(p * 100)), 'aria-label': etiqueta },
      h('div', { class: 'pista' }, h('div', { class: 'relleno', style: 'width:' + (p * 100).toFixed(1) + '%' })));
  };

  /**
   * Donut con lista de valores (la lista es su tabla: nombre, valor y %; nunca solo color).
   * items: [{nombre, valor, tok}] en el orden fijo en que se dibujan.
   */
  Panel.dona = function ({ items, unidad = 'MM$', dec = 1, etiqueta }) {
    const t = Panel.t;
    const positivos = items.filter((i) => i.valor > 0);
    const total = positivos.reduce((a, i) => a + i.valor, 0);
    const g = h('div', { class: 'grafico', role: 'img', 'aria-label': (etiqueta || 'Distribución') + '. Los valores están en la lista siguiente.' });
    if (positivos.length) {
      Panel.grafico(g, {
        tooltip: Panel.tip({ trigger: 'item', formatter: (p) => '<div style="font-weight:650">' + esc(p.name) + '</div>' + filaTip(p.color, unidad, F.num(p.value, dec)) + filaTip('transparent', 'Participación', F.num(p.percent, 1) + ' %') }),
        title: { text: F.num(total, dec), subtext: unidad, left: 'center', top: 'middle', itemGap: 3, textStyle: { fontSize: 17, fontWeight: 650, color: t.texto }, subtextStyle: { fontSize: 11, color: t.mudo } },
        series: [{
          type: 'pie', radius: ['57%', '88%'], startAngle: 90, clockwise: true, avoidLabelOverlap: false,
          itemStyle: { borderColor: t.superficie, borderWidth: 2, borderRadius: 3 },
          label: { show: true, position: 'inside', fontSize: 11.5, fontWeight: 600, formatter: (p) => (p.percent >= 8 ? F.num(p.percent, 0) + ' %' : '') },
          labelLine: { show: false }, emphasis: { scaleSize: 4 },
          data: positivos.map((i) => ({ name: i.nombre, value: i.valor, itemStyle: { color: t.css(i.tok) }, label: { color: tinta(t.css(i.tok)) } })),
        }],
      });
    } else {
      g.append(h('p', { class: 'cargando', text: 'Sin valores para esta selección.' }));
    }
    const lista = h('ul', { class: 'lista-valores' });
    [...items].filter((i) => Math.abs(i.valor) > 1e-9).sort((a, b) => b.valor - a.valor).forEach((i) => {
      const p = total ? i.valor / total : null;
      lista.append(h('li', null,
        h('i', { style: 'background:var(' + i.tok + ')' }),
        h('span', { class: 'nom', text: i.nombre }),
        h('span', { class: 'val', text: F.num(i.valor, dec) }),
        h('span', { class: 'pct', text: i.valor > 0 ? F.pct(p, 1) : '' }),
        h('span', { class: 'barra' }, h('b', { style: 'width:' + Math.max(0, (p || 0) * 100).toFixed(1) + '%;background:var(' + i.tok + ')' }))));
    });
    return h('div', { class: 'dona' }, g, lista);
  };

  /* ----------------------------------------------------------------- filtros */
  Panel.filtroSelect = function ({ etiqueta, clave, opciones }) {
    const sel = h('select', { 'data-fid': clave });
    opciones.forEach((o) => sel.append(h('option', { value: String(o.v), text: o.t })));
    const i = opciones.findIndex((o) => o.v === Panel.estado[clave]);
    sel.selectedIndex = i < 0 ? 0 : i;
    sel.addEventListener('change', () => Panel.fijar(clave, opciones[sel.selectedIndex].v));
    return h('label', { class: 'filtro' }, h('span', { class: 'etq', text: etiqueta }), sel);
  };
  /** Chips. multi: lista de valores ([] = todos). Sin multi: un valor. todos: texto del chip que limpia. minimo: no deja menos de n.
   *  valor: valor vigente ya resuelto por la sección (p. ej. un valor por defecto calculado de los datos). */
  Panel.filtroChips = function ({ etiqueta, clave, opciones, multi, todos, desliza, minimo, valor }) {
    const actual = valor !== undefined ? valor : Panel.estado[clave];
    const lista = multi ? (actual || []) : null;
    const chip = (texto, activo, alHacerClic, tok, fid) => h('button', { type: 'button', class: 'chip', 'aria-pressed': String(!!activo), 'data-fid': fid, onclick: alHacerClic },
      tok ? h('span', { class: 'muestra', style: 'background:var(' + tok + ')' }) : null, texto);
    const grupo = h('div', { class: 'chips' + (desliza ? ' desliza' : ''), role: 'group', 'aria-label': etiqueta });
    if (todos) grupo.append(chip(todos, multi ? lista.length === 0 : actual === '' || actual === null || actual === undefined, () => Panel.fijar(clave, multi ? [] : ''), null, clave + ':*'));
    opciones.forEach((o) => {
      const activo = multi ? lista.includes(o.v) : actual === o.v;
      grupo.append(chip(o.t, activo, () => {
        if (!multi) return Panel.fijar(clave, o.v);
        const nueva = activo ? lista.filter((x) => x !== o.v) : [...lista, o.v];
        if (minimo && nueva.length < minimo) return undefined;
        return Panel.fijar(clave, nueva);
      }, o.tok, clave + ':' + o.v));
    });
    return h('div', { class: 'filtro' }, h('span', { class: 'etq', text: etiqueta }), grupo);
  };

  /* -------------------------------------------------------------- navegación */
  Panel.registrar = function (s) { Panel.secciones.push(s); };
  let actual = null;
  let datosActuales = {};

  function pintarNav() {
    const nav = $('#nav');
    nav.replaceChildren(h('div', { class: 'nav-titulo', text: 'Secciones' }));
    Panel.secciones.forEach((s, i) => {
      nav.append(h('a', { href: '#' + s.id, class: s.pendiente ? 'pendiente' : null, 'aria-current': actual && actual.id === s.id ? 'page' : null, title: s.pendiente ? s.titulo + ' (' + s.pendiente + ')' : s.titulo },
        h('span', { class: 'n', text: String(i + 1) }), s.nav || s.titulo));
    });
    const act = $('a[aria-current="page"]', nav);
    if (act && act.scrollIntoView) act.scrollIntoView({ block: 'nearest', inline: 'center' });
  }

  function pintar() {
    if (!actual) return;
    const foco = document.activeElement && document.activeElement.dataset ? document.activeElement.dataset.fid : null;
    liberarGraficos();
    Panel.t = leerTema();
    const ctx = { estado: Panel.estado, manifest: Panel.manifest, d: datosActuales, t: Panel.t };
    const cont = $('#seccion');
    const cab = h('div', { class: 'seccion-cab' },
      h('h2', null, actual.titulo, actual.unidad ? h('span', { class: 'unidad', text: ' · ' + actual.unidad }) : null),
      actual.bajada ? h('p', { text: typeof actual.bajada === 'function' ? actual.bajada(ctx) : actual.bajada }) : null);
    const filtros = actual.filtros ? actual.filtros(ctx).filter(Boolean) : [];
    const cuerpo = h('div', { class: 'rejilla' });
    cont.replaceChildren(cab, filtros.length ? h('div', { class: 'filtros' }, filtros) : '', cuerpo);
    if (actual.pendiente) cuerpo.append(Panel.tarjeta('Sección en construcción', null, h('p', { class: 'nota', text: 'Se incorpora en la ' + actual.pendiente.toLowerCase() + ' de la migración.' })));
    else actual.render(cuerpo, ctx);
    crearPendientes();
    // Filas de chips deslizables (teléfono): mostrar el chip marcado, sin mover la página
    cont.querySelectorAll('.chips.desliza').forEach((g) => {
      const a = g.querySelector('[aria-pressed="true"]');
      if (!a || g.scrollWidth <= g.clientWidth) return;
      const rg = g.getBoundingClientRect(), ra = a.getBoundingClientRect();
      g.scrollLeft += (ra.left + ra.width / 2) - (rg.left + rg.width / 2);
    });
    if (foco) { const el = cont.querySelector('[data-fid="' + (window.CSS && CSS.escape ? CSS.escape(foco) : foco) + '"]'); if (el) el.focus({ preventScroll: true }); }
  }

  async function mostrar() {
    const id = decodeURIComponent(location.hash.replace(/^#/, ''));
    const s = Panel.secciones.find((x) => x.id === id) || Panel.secciones[0];
    const cambia = !actual || actual.id !== s.id;
    actual = s;
    pintarNav();
    if (cambia) { liberarGraficos(); $('#seccion').replaceChildren(h('p', { class: 'cargando', text: 'Cargando ' + s.titulo + '…' })); }
    try {
      const nombres = s.datos || [];
      const filas = await Promise.all(nombres.map(cargar));
      if (actual !== s) return;
      datosActuales = Object.fromEntries(nombres.map((n, i) => [n, filas[i]]));
      pintar();
      if (cambia) window.scrollTo(0, 0);
    } catch (e) { mostrarError(e.message || String(e)); }
  }

  /* ------------------------------------------------------- encabezado y avisos */
  function mostrarError(m) { const e = $('#errores'); if (e && !e.textContent.includes(m)) e.textContent += (e.textContent ? '\n' : '') + m; }
  window.addEventListener('error', (e) => mostrarError('Error: ' + (e.message || e)));
  window.addEventListener('unhandledrejection', (e) => mostrarError('Error: ' + ((e.reason && e.reason.message) || e.reason)));

  const isoFecha = (d) => d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');

  /** Validación 5: ¿la fecha de corte del Excel (Real_PPTO!J142) difiere de la última factura de Tabla1? */
  Panel.avisoCorte = function () {
    const m = Panel.manifest;
    if (!m || !m.fecha_max_facturas || m.fecha_max_facturas === m.fecha_corte) return null;
    const ultima = new Date(m.fecha_max_facturas + 'T00:00:00');
    const lunes = new Date(ultima); lunes.setDate(ultima.getDate() - ((ultima.getDay() + 6) % 7));
    const domingo = new Date(lunes); domingo.setDate(lunes.getDate() + 6);
    const corte = new Date(m.fecha_corte + 'T00:00:00');
    return { corte: m.fecha_corte, ultima: m.fecha_max_facturas, celda: m.fecha_corte_celda || 'Real_PPTO!J142',
      lunes: isoFecha(lunes), domingo: isoFecha(domingo), dentro: corte >= lunes && corte <= domingo };
  };

  /** Fecha hasta la que el Excel acumula el año anterior de `anio`: =MIN(DATE(a;12;31); DATE(a;1;1)+G105*7-1), a = anio-1. */
  Panel.corteAnioAnterior = function (anio) {
    const sem = Panel.manifest && Panel.manifest.semana_aa && Panel.manifest.semana_aa.semana;
    if (!sem) return null;
    const a = anio - 1;
    const d = new Date(a, 0, 1 + sem * 7 - 1);
    return { semana: sem, celda: Panel.manifest.semana_aa.celda, anio: a, hasta: isoFecha(d.getFullYear() > a ? new Date(a, 11, 31) : d) };
  };

  function pintarEncabezado() {
    const m = Panel.manifest;
    $('#semana').textContent = m.semana_corte.texto;
    $('#corte').textContent = 'Corte: ' + F.fecha(m.fecha_corte) + ' · Fuente: ' + m.fuentes.facturacion.archivo;
    $('#pie-fuente').textContent = 'Fuentes: ' + m.fuentes.facturacion.archivo + ' y ' + m.fuentes.visitas.archivo + ' · Datos generados el ' + F.fecha(m.generado.slice(0, 10)) + '.';
    document.title = 'Reporte Comercial | ' + m.semana_corte.texto;
    const a = Panel.avisoCorte();
    const avisos = $('#avisos');
    avisos.replaceChildren();
    if (a) {
      avisos.append(h('div', { class: 'aviso', role: 'note' },
        h('span', { class: 'icono', 'aria-hidden': 'true', text: '⚠' }),
        h('div', null, h('strong', { text: 'Advertencia: la fecha de corte no coincide con la última factura. ' }),
          'El Excel calcula sus tablas al ' + F.fecha(a.corte) + ' (' + a.celda + '), pero la última factura cargada es del ' + F.fecha(a.ultima)
          + (a.dentro ? ' (misma semana).' : ', fuera de esa semana (' + F.fecha(a.lunes) + ' al ' + F.fecha(a.domingo) + ').')
          + ' Revisar si la fecha de corte quedó actualizada o si faltan facturas.')));
    }
  }

  /* ------------------------------------------------------------------ inicio */
  Panel.iniciar = async function () {
    if (Panel.manifest) return;
    try {
      Panel.manifest = await cargar('manifest');
    } catch (e) { mostrarError(e.message + '. Ejecuta el panel desde un servidor (python -m http.server -d docs).'); return; }
    const m = Panel.manifest;
    Panel.estado = Object.assign({
      empresa: '', anio: m.anio_en_curso, tipoCliente: '', lineas: [], meses: [],
      partidas: [String(m.anio_en_curso), 'PPTO / ' + m.anio_en_curso, String(m.anio_en_curso - 1)],
      pptoPartida: 'PPTO / ' + m.anio_en_curso,
      anios: [], marca: '', pestana7: 'clientes', vista7: '', orden7: 'ing', modo7: '', inter7: false,
      mesV: '',   // '' = último mes con visitas > 0 (lo resuelve la sección Visitas)
      ts9: 'abiertos', aniosTs: [], mesTs: 0, propTs: '', gemcoTs: false,
    }, recuperar());
    pintarEncabezado();
    window.addEventListener('hashchange', mostrar);
    let espera = null;
    window.addEventListener('resize', () => { clearTimeout(espera); espera = setTimeout(() => vivos.forEach((g) => g.resize()), 120); });
    window.matchMedia('(prefers-color-scheme: dark)').addEventListener('change', pintar);
    MQ_ESTRECHO.addEventListener('change', pintar);   // los gráficos de barras cambian de disposición entre teléfono y pantalla ancha
    mostrar();
  };

  document.addEventListener('DOMContentLoaded', () => { if (!window.PANEL_ESPERA_ACCESO) Panel.iniciar(); });
})();
