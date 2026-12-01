/*
 * acceso.js — ingreso por correo + código de 6 dígitos enviado con EmailJS.
 * Adaptado de login.js de "Cumplimiento de proveedores" (mismo servicio y plantilla de EmailJS).
 * Es una barrera básica: todo se valida en el navegador. Evita accesos casuales e indexación, pero NO protege
 * los datos: docs/data/*.json se pueden descargar directamente desde el repositorio público o desde Pages.
 * Decisión de Juan Martín (01-12-2026), anotada en CLAUDE.md y README.
 *
 * El panel no arranca hasta validar el código: <html class="sin-acceso"> oculta cabecera, menú y contenido;
 * al validar se quita la clase y se llama a Panel.iniciar().
 */
'use strict';
window.PANEL_ESPERA_ACCESO = true;   // app.js no arranca solo: lo arranca este script

(function () {
  const ACCESO = {
    emailjs: {
      publicKey: 'WGQ-1DDAFGlYSy2Qv',
      serviceId: 'service_l9u0laa',
      templateId: 'template_buuarj5', // variables: {{to_email}}, {{codigo}} y {{panel}}
    },
    nombrePanel: 'Reporte Comercial GEMCO',
    timeoutEnvioMs: 15000,
    esperaReenvioSeg: 45,
    vigenciaCodigoMs: 15 * 60 * 1000,
    // Correos autorizados (lista definida por Juan Martín, 01-12-2026). Se comparan sin distinguir mayúsculas
    // y sin espacios. Para agregar o quitar personas: editar esta lista, commit y push.
    autorizados: [
      'marcelo.ruminot@gemco.cl',
      'rafael.vergara@gemco.cl',
      'paula.salinas@gemco.cl',
      'juan.vergara@aspencapital.cl',
      'cristian.valenzuela@aspencapital.cl',
      'diego.benavides@gemco.cl',
      'dinamarcamuller@gmail.com',
      'c.munoza@gemco.cl',
      'ignacio.cargioli@aspencapital.cl',
      'karen.morales@gemco.cl',
      'jalarcon@gemco.cl',
      'cristobal.munoz@aspencapital.cl',
      'juanmartin.brante@gemco.cl',
    ],
    // Dominios completos autorizados, p. ej. ['gemco.cl'] (vacío = solo la lista de arriba).
    dominios: [],
  };

  // Claves propias de este sitio (otros paneles comparten el dominio github.io).
  const K = {
    auth: 'rc_auth', authEmail: 'rc_auth_email',
    email: 'rc_pending_email', codigo: 'rc_pending_code', vence: 'rc_pending_exp',
  };

  const $ = (id) => document.getElementById(id);
  const ss = {
    get: (k) => { try { return sessionStorage.getItem(k); } catch (e) { return null; } },
    set: (k, v) => { try { sessionStorage.setItem(k, v); } catch (e) { /* sin almacenamiento */ } },
    del: (...ks) => { try { ks.forEach((k) => sessionStorage.removeItem(k)); } catch (e) { /* sin almacenamiento */ } },
  };

  // Sin distinguir mayúsculas y sin espacios (también los de en medio, p. ej. al copiar y pegar).
  const normEmail = (e) => String(e || '').replace(/\s+/g, '').toLowerCase();
  const AUTORIZADOS = ACCESO.autorizados.map(normEmail);
  const DOMINIOS = ACCESO.dominios.map((d) => normEmail(d).replace(/^@/, ''));
  const esAutorizado = (e) => {
    const m = normEmail(e);
    return AUTORIZADOS.includes(m) || DOMINIOS.some((d) => m.endsWith('@' + d));
  };
  function generarCodigo() {
    const n = new Uint32Array(1);
    crypto.getRandomValues(n);
    return String(100000 + (n[0] % 900000));
  }

  function mensaje(el, texto, tipo) { el.textContent = texto; el.className = 'login-msg ' + tipo; el.hidden = false; }
  const ocultar = (el) => { el.hidden = true; };

  function irAPaso1() {
    $('paso2').hidden = true; $('paso1').hidden = false;
    ocultar($('msg2'));
    $('in-email').focus();
  }
  function irAPaso2(email) {
    $('email-eco').textContent = email;
    $('paso1').hidden = true; $('paso2').hidden = false;
    $('in-codigo').value = '';
    ocultar($('msg1'));
    $('in-codigo').focus();
  }

  // Traduce el error de EmailJS / red a un motivo legible.
  function motivo(err) {
    if (err && typeof err.status === 'number') {
      return err.status === 0 ? 'sin conexión con api.emailjs.com (red o firewall)'
        : 'EmailJS respondió ' + err.status + (err.text ? ' (' + err.text + ')' : '');
    }
    if (err instanceof TypeError) return 'sin conexión con api.emailjs.com (red o firewall)';
    return (err && err.message) || 'error desconocido';
  }

  // emailjs.send con timeout: si api.emailjs.com no responde, la promesa del SDK queda pendiente para siempre.
  async function enviar(email, codigo) {
    if (typeof emailjs === 'undefined') throw new Error('no se cargó la librería de EmailJS (revisa la conexión o un bloqueador)');
    const seg = Math.round(ACCESO.timeoutEnvioMs / 1000);
    let timer;
    const limite = new Promise((_, rechazar) => {
      timer = setTimeout(() => rechazar(new Error('api.emailjs.com no respondió en ' + seg + ' s (posible bloqueo de red o firewall)')), ACCESO.timeoutEnvioMs);
    });
    try {
      return await Promise.race([
        emailjs.send(ACCESO.emailjs.serviceId, ACCESO.emailjs.templateId, { to_email: email, codigo, panel: ACCESO.nombrePanel }),
        limite,
      ]);
    } catch (err) {
      console.error('EmailJS:', err);
      throw new Error(motivo(err));
    } finally {
      clearTimeout(timer);
    }
  }
  function guardarPendiente(email, codigo) {
    ss.set(K.email, email); ss.set(K.codigo, codigo); ss.set(K.vence, String(Date.now() + ACCESO.vigenciaCodigoMs));
  }

  async function enviarCodigo(e) {
    e.preventDefault();
    const msg1 = $('msg1'), btn = $('btn-enviar');
    if (btn.disabled) return;
    const email = normEmail($('in-email').value);
    if (!esAutorizado(email)) { mensaje(msg1, 'Correo no autorizado.', 'err'); return; }
    const codigo = generarCodigo();
    btn.disabled = true; btn.textContent = 'Enviando…';
    ocultar(msg1);
    try {
      await enviar(email, codigo);
      guardarPendiente(email, codigo);
      irAPaso2(email);
      mensaje($('msg2'), 'Código enviado a tu correo, revisa tu bandeja de entrada.', 'ok');
      iniciarEspera();
    } catch (err) {
      mensaje(msg1, 'No se pudo enviar el código: ' + err.message, 'err');
    } finally {
      btn.disabled = false; btn.textContent = 'Enviar código';
    }
  }

  async function reenviarCodigo() {
    const email = ss.get(K.email);
    if (!email) { irAPaso1(); return; }
    const codigo = generarCodigo();
    const btn = $('btn-reenviar');
    btn.disabled = true; btn.textContent = 'Enviando…';
    try {
      await enviar(email, codigo);
      guardarPendiente(email, codigo);
      mensaje($('msg2'), 'Código reenviado a tu correo.', 'ok');
      iniciarEspera();
    } catch (err) {
      mensaje($('msg2'), 'No se pudo reenviar el código: ' + err.message, 'err');
      btn.disabled = false; btn.textContent = 'Reenviar código';
    }
  }

  let temporizador = null;
  function iniciarEspera() {
    const btn = $('btn-reenviar');
    let restante = ACCESO.esperaReenvioSeg;
    btn.disabled = true; btn.textContent = 'Reenviar código (' + restante + 's)';
    clearInterval(temporizador);
    temporizador = setInterval(() => {
      restante -= 1;
      if (restante <= 0) { clearInterval(temporizador); btn.disabled = false; btn.textContent = 'Reenviar código'; }
      else btn.textContent = 'Reenviar código (' + restante + 's)';
    }, 1000);
  }

  function verificarCodigo(e) {
    e.preventDefault();
    const msg2 = $('msg2');
    const ingresado = $('in-codigo').value.trim();
    const codigo = ss.get(K.codigo), email = ss.get(K.email);
    const vence = Number(ss.get(K.vence) || 0);
    if (!codigo || !email) { irAPaso1(); mensaje($('msg1'), 'Solicita un nuevo código.', 'err'); return; }
    if (Date.now() > vence) {
      ss.del(K.email, K.codigo, K.vence);
      irAPaso1();
      mensaje($('msg1'), 'El código expiró. Solicita uno nuevo.', 'err');
      return;
    }
    if (ingresado !== codigo) { mensaje(msg2, 'Código incorrecto.', 'err'); return; }
    ss.set(K.auth, 'true'); ss.set(K.authEmail, email);
    ss.del(K.email, K.codigo, K.vence);
    abrirPanel();
  }

  // Muestra el panel y lo arranca. Botón "Cerrar sesión" en la cabecera.
  function abrirPanel() {
    clearInterval(temporizador);
    document.documentElement.classList.remove('sin-acceso');
    $('acceso').hidden = true;
    const salir = $('btn-salir');
    salir.hidden = false;
    salir.title = 'Sesión: ' + (ss.get(K.authEmail) || '');
    window.Panel.iniciar();
  }

  document.addEventListener('DOMContentLoaded', () => {
    $('btn-salir').addEventListener('click', () => { ss.del(K.auth, K.authEmail); location.reload(); });
    if (ss.get(K.auth) === 'true') { abrirPanel(); return; }
    $('acceso').hidden = false;
    if (typeof emailjs !== 'undefined') emailjs.init({ publicKey: ACCESO.emailjs.publicKey });
    $('paso1').addEventListener('submit', enviarCodigo);
    $('paso2').addEventListener('submit', verificarCodigo);
    $('btn-volver').addEventListener('click', irAPaso1);
    $('btn-reenviar').addEventListener('click', reenviarCodigo);
    if (ss.get(K.email) && ss.get(K.codigo)) irAPaso2(ss.get(K.email));   // recargó con un código pendiente
    else $('in-email').focus();
  });
})();
