/* laminas.js — secciones 10 y 11: galerías de láminas de Pipeline (P16–P27) e Inventario (P29–P32).
 * Las imágenes las entrega Juan Martín en laminas/<seccion>/NN-titulo.png; build.py las copia a docs/laminas/
 * y las lista en manifest.laminas (orden por prefijo NN, título desde el nombre, versión = hash del archivo).
 * El visor es de pantalla completa: pellizcar o tocar dos veces para acercar, arrastrar para mover,
 * deslizar para cambiar de lámina; en escritorio, rueda del mouse, flechas, + / − / 0 y Esc.
 */
(function () {
  'use strict';
  const P = window.Panel;
  const { h } = P;

  const GALERIAS = [
    { id: 'pipeline', titulo: 'Pipeline', nav: 'Pipeline', paginas: 'P16 a P27', bajada: 'Láminas del pipeline comercial, tal como se preparan para el comité.' },
    { id: 'inventario', titulo: 'Inventario', nav: 'Inventario', paginas: 'P29 a P32', bajada: 'Láminas de inventario, tal como se preparan para el comité.' },
  ];
  const fuente = (l) => l.archivo + (l.version ? '?v=' + l.version : '');
  const etiquetaN = (l, i) => (l.orden !== null && l.orden !== undefined ? String(l.orden).padStart(2, '0') : String(i + 1));

  /* ---------------------------------------------------------------- visor */
  const ESCALA_MAX = 5;
  let visor = null;

  function crearVisor() {
    const img = h('img', { class: 'visor-img', alt: '', draggable: 'false' });
    const lienzo = h('div', { class: 'visor-lienzo' }, img);
    const num = h('span', { class: 'n' });
    const titulo = h('span', { class: 'visor-nombre' });
    const abrir = h('a', { class: 'visor-btn', target: '_blank', rel: 'noopener', title: 'Abrir la imagen sola en otra pestaña', 'aria-label': 'Abrir la imagen sola en otra pestaña', text: '↗' });
    const boton = (txt, etq, fn, clase) => h('button', { type: 'button', class: 'visor-btn' + (clase ? ' ' + clase : ''), 'aria-label': etq, title: etq, onclick: fn, text: txt });
    const dlg = h('dialog', { class: 'visor', 'aria-label': 'Lámina' },
      h('div', { class: 'visor-barra' },
        h('p', { class: 'visor-titulo' }, num, titulo),
        h('div', { class: 'visor-acciones' },
          boton('−', 'Alejar', () => zoomCentro(1 / 1.5)),
          boton('+', 'Acercar', () => zoomCentro(1.5)),
          boton('1:1', 'Ajustar a la pantalla', () => reiniciar(), 'ancho'),
          abrir,
          boton('✕', 'Cerrar', () => dlg.close()))),
      lienzo,
      boton('‹', 'Lámina anterior', () => mover(-1), 'visor-ant'),
      boton('›', 'Lámina siguiente', () => mover(1), 'visor-sig'),
      h('p', { class: 'visor-ayuda', text: 'Pellizca o toca dos veces para acercar · arrastra para mover · desliza para cambiar de lámina' }));
    document.body.append(dlg);

    const v = { dlg, img, lienzo, num, titulo, abrir, lista: [], i: 0, s: 1, tx: 0, ty: 0 };

    function aplicar() { img.style.transform = 'translate(' + v.tx + 'px,' + v.ty + 'px) scale(' + v.s + ')'; lienzo.classList.toggle('acercado', v.s > 1.01); }
    function limitar() {
      const W = lienzo.clientWidth, H = lienzo.clientHeight, w = img.offsetWidth * v.s, hh = img.offsetHeight * v.s;
      const mx = Math.max(0, (w - W) / 2), my = Math.max(0, (hh - H) / 2);
      v.tx = Math.max(-mx, Math.min(mx, v.tx)); v.ty = Math.max(-my, Math.min(my, v.ty));
    }
    /** Escala hacia s2 manteniendo fijo el punto (px, py), relativo al centro del lienzo. */
    function zoomEn(s2, px, py) {
      s2 = Math.max(1, Math.min(ESCALA_MAX, s2));
      const k = s2 / v.s;
      v.tx = px - (px - v.tx) * k; v.ty = py - (py - v.ty) * k; v.s = s2;
      if (v.s <= 1.001) { v.s = 1; v.tx = 0; v.ty = 0; }
      limitar(); aplicar();
    }
    function zoomCentro(f) { zoomEn(v.s * f, 0, 0); }
    function reiniciar() { v.s = 1; v.tx = 0; v.ty = 0; aplicar(); }
    const relativo = (x, y) => { const r = lienzo.getBoundingClientRect(); return [x - r.left - r.width / 2, y - r.top - r.height / 2]; };

    function mostrarActual() {
      const l = v.lista[v.i];
      img.src = fuente(l); img.alt = l.titulo;
      num.textContent = (v.i + 1) + ' / ' + v.lista.length;
      titulo.textContent = l.titulo;
      abrir.href = fuente(l);
      dlg.querySelector('.visor-ant').disabled = v.i === 0;
      dlg.querySelector('.visor-sig').disabled = v.i === v.lista.length - 1;
      reiniciar();
    }
    function mover(d) { const j = v.i + d; if (j < 0 || j >= v.lista.length) return; v.i = j; mostrarActual(); }

    // Gestos: un dedo arrastra (si hay zoom) o desliza para cambiar; dos dedos pellizcan; doble toque alterna el zoom.
    const punteros = new Map();
    let gesto = null, ultimoToque = { t: 0, x: 0, y: 0 };
    lienzo.addEventListener('pointerdown', (e) => {
      if (e.isPrimary) { punteros.clear(); gesto = null; }   // un nuevo primer dedo: descarta punteros que no avisaron al soltarse
      lienzo.setPointerCapture(e.pointerId);
      punteros.set(e.pointerId, [e.clientX, e.clientY]);
      if (punteros.size === 1) gesto = { tipo: 'uno', x0: e.clientX, y0: e.clientY, tx0: v.tx, ty0: v.ty, movio: false };
      else if (punteros.size === 2) {
        const [a, b] = [...punteros.values()];
        gesto = { tipo: 'pellizco', d0: Math.hypot(a[0] - b[0], a[1] - b[1]) || 1, s0: v.s, tx0: v.tx, ty0: v.ty, m0: relativo((a[0] + b[0]) / 2, (a[1] + b[1]) / 2) };
      }
    });
    lienzo.addEventListener('pointermove', (e) => {
      if (!punteros.has(e.pointerId) || !gesto) return;
      punteros.set(e.pointerId, [e.clientX, e.clientY]);
      if (gesto.tipo === 'pellizco' && punteros.size >= 2) {
        const [a, b] = [...punteros.values()];
        const d = Math.hypot(a[0] - b[0], a[1] - b[1]);
        const m = relativo((a[0] + b[0]) / 2, (a[1] + b[1]) / 2);
        v.s = gesto.s0; v.tx = gesto.tx0 + (m[0] - gesto.m0[0]); v.ty = gesto.ty0 + (m[1] - gesto.m0[1]);
        zoomEn(gesto.s0 * d / gesto.d0, m[0], m[1]);
      } else if (gesto.tipo === 'uno') {
        const dx = e.clientX - gesto.x0, dy = e.clientY - gesto.y0;
        if (Math.abs(dx) + Math.abs(dy) > 6) gesto.movio = true;
        if (v.s > 1) { v.tx = gesto.tx0 + dx; v.ty = gesto.ty0 + dy; limitar(); aplicar(); }
        else img.style.transform = 'translateX(' + dx * 0.35 + 'px)';   // insinúa el deslizamiento
      }
    });
    const soltar = (e) => {
      if (!punteros.has(e.pointerId)) return;
      punteros.delete(e.pointerId);
      if (!gesto) return;
      if (gesto.tipo === 'uno' && punteros.size === 0) {
        const dx = e.clientX - gesto.x0, dy = e.clientY - gesto.y0;
        if (v.s <= 1) {
          aplicar();
          if (Math.abs(dx) > 60 && Math.abs(dy) < 90) { mover(dx < 0 ? 1 : -1); gesto = null; return; }
        }
        if (!gesto.movio) {   // toque: ¿doble?
          const ahora = Date.now();
          if (ahora - ultimoToque.t < 320 && Math.hypot(e.clientX - ultimoToque.x, e.clientY - ultimoToque.y) < 30) {
            const [px, py] = relativo(e.clientX, e.clientY);
            if (v.s > 1.01) reiniciar(); else zoomEn(2.5, px, py);
            ultimoToque.t = 0;
          } else ultimoToque = { t: ahora, x: e.clientX, y: e.clientY };
        }
        gesto = null;
      } else if (gesto.tipo === 'pellizco' && punteros.size < 2) {
        const [rest] = [...punteros.entries()];
        gesto = rest ? { tipo: 'uno', x0: rest[1][0], y0: rest[1][1], tx0: v.tx, ty0: v.ty, movio: true } : null;
      }
    };
    lienzo.addEventListener('pointerup', soltar);
    lienzo.addEventListener('pointercancel', soltar);
    lienzo.addEventListener('lostpointercapture', (e) => { if (punteros.has(e.pointerId)) soltar(e); });
    lienzo.addEventListener('wheel', (e) => { e.preventDefault(); const [px, py] = relativo(e.clientX, e.clientY); zoomEn(v.s * Math.exp(-e.deltaY * 0.0015), px, py); }, { passive: false });
    img.addEventListener('load', () => { limitar(); aplicar(); });
    dlg.addEventListener('keydown', (e) => {
      if (e.key === 'ArrowRight') { mover(1); e.preventDefault(); }
      else if (e.key === 'ArrowLeft') { mover(-1); e.preventDefault(); }
      else if (e.key === '+' || e.key === '=') zoomCentro(1.5);
      else if (e.key === '-') zoomCentro(1 / 1.5);
      else if (e.key === '0') reiniciar();
    });
    dlg.addEventListener('close', () => {
      document.documentElement.classList.remove('visor-abierto');
      img.removeAttribute('src');
      if (v.origen && v.origen.isConnected) v.origen.focus({ preventScroll: true });
    });
    window.addEventListener('resize', () => { if (dlg.open) { limitar(); aplicar(); } });

    v.abrirEn = (lista, i, origen) => {
      v.lista = lista; v.i = i; v.origen = origen;
      mostrarActual();
      document.documentElement.classList.add('visor-abierto');
      if (!dlg.open) dlg.showModal();
      dlg.querySelector('.visor-sig').focus({ preventScroll: true });
    };
    v.mover = mover; v.zoomEn = zoomEn; v.estado = () => ({ s: v.s, tx: v.tx, ty: v.ty, i: v.i, abierto: dlg.open });
    return v;
  }
  P.visorLaminas = () => visor || (visor = crearVisor());

  /* ------------------------------------------------------------- secciones */
  GALERIAS.forEach((gal) => P.registrar({
    id: gal.id, titulo: gal.titulo, nav: gal.nav, datos: [],
    bajada: gal.bajada + ' Equivale a las páginas ' + gal.paginas + ' del Power BI.',
    render(cont, ctx) {
      const info = (ctx.manifest.laminas || {})[gal.id] || {};
      const lista = Array.isArray(info) ? info : (info.laminas || []);
      // Fecha de las láminas (del PPT o de las imágenes), separada de la fecha de corte de Facturación
      if (lista.length && info.fecha) {
        const esPpt = /PPT/.test(info.fuente_fecha || '');
        cont.append(h('p', { class: 'fechas-datos' },
          esPpt ? 'Láminas del PPT del ' : 'Láminas actualizadas el ', h('b', { text: P.F.fecha(info.fecha) }),
          esPpt ? '' : ' (última modificación de las imágenes)',
          h('span', { class: 'sep', 'aria-hidden': 'true', text: ' · ' }), h('br', { class: 'solo-movil' }),
          'Facturación al ', h('b', { text: P.F.fecha(ctx.manifest.fecha_corte) }), ' (fecha de corte)'));
      }
      if (!lista.length) {
        cont.append(P.tarjeta('Sin láminas cargadas', null,
          h('p', { class: 'nota', text: 'Esta actualización no trae imágenes en laminas/' + gal.id + '/.' }),
          h('p', { class: 'nota', text: 'Para mostrarlas: dejar los PNG o JPG en laminas/' + gal.id + '/ con nombre NN-titulo (por ejemplo 01-equipos-esterilizacion.png) y volver a correr python scripts/build.py. El número ordena las láminas y el resto del nombre es el título.' })));
        return;
      }
      cont.append(h('p', { class: 'ayuda', text: lista.length + ' lámina' + (lista.length === 1 ? '' : 's') + ' · toca una para verla en pantalla completa y acercarla.' }));
      cont.append(h('div', { class: 'galeria' }, lista.map((l, i) => {
        const btn = h('button', { type: 'button', class: 'lamina-abrir', 'aria-label': 'Ver en pantalla completa: ' + l.titulo },
          h('img', { src: fuente(l), alt: l.titulo, loading: 'lazy', decoding: 'async' }));
        btn.addEventListener('click', () => P.visorLaminas().abrirEn(lista, i, btn));
        return h('figure', { class: 'lamina' }, btn, h('figcaption', null, h('span', { class: 'n', text: etiquetaN(l, i) }), l.titulo));
      })));
    },
  }));
})();
