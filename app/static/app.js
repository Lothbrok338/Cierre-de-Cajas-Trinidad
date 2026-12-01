/* Resaltar una fila unos segundos (reinicia la animacion CSS) */
function resaltar(el) {
  el.classList.remove('fila-nueva'); el.classList.remove('resalta'); void el.offsetWidth; el.classList.add('resalta');
}
function sinMovimiento() { try { return window.matchMedia('(prefers-reduced-motion: reduce)').matches; } catch (e) { return false; } }
/* Mostrar la pestana que contiene un elemento */
function mostrarPestanaDe(el) {
  var p = el.closest('[role=tabpanel]'); if (!p) return;
  var t = document.querySelector('[role=tab][aria-controls="' + p.id + '"]');
  if (t && t.getAttribute('aria-selected') !== 'true') t.click();
}
function irA(id) {
  var el = document.getElementById(id); if (!el) return false;
  mostrarPestanaDe(el);
  el.scrollIntoView({ behavior: sinMovimiento() ? 'auto' : 'smooth', block: 'center' });
  resaltar(el); try { el.focus({ preventScroll: true }); } catch (e) { el.focus(); }
  return true;
}

document.querySelectorAll('[data-abrir]').forEach(function (b) {
  b.addEventListener('click', function () { var d = document.getElementById(b.dataset.abrir); if (d.showModal) d.showModal(); else d.setAttribute('open', ''); });
});
document.querySelectorAll('[data-cerrar]').forEach(function (b) {
  b.addEventListener('click', function () { b.closest('dialog').close(); });
});
document.querySelectorAll('form').forEach(function (f) {
  f.addEventListener('submit', function () {
    var b = f.querySelector('[data-espera]');
    if (b) setTimeout(function () { b.disabled = true; b.textContent = b.dataset.espera; }, 0);
  });
});

/* Pestanas accesibles (sin JS se ven ambas secciones) */
document.querySelectorAll('.revision').forEach(function (cont) {
  var tabs = Array.prototype.slice.call(cont.querySelectorAll('[role=tab]'));
  function activar(tab, enfocar) {
    tabs.forEach(function (t) {
      var on = t === tab, p = document.getElementById(t.getAttribute('aria-controls'));
      t.setAttribute('aria-selected', on ? 'true' : 'false'); t.tabIndex = on ? 0 : -1; p.hidden = !on;
      if (on && cont.dataset.listo === '1') Array.prototype.forEach.call(p.querySelectorAll('.fila-nueva'), resaltar);
    });
    if (enfocar) tab.focus();
  }
  tabs.forEach(function (t, i) {
    t.addEventListener('click', function () { activar(t, false); });
    t.addEventListener('keydown', function (e) {
      var n = null;
      if (e.key === 'ArrowRight') n = tabs[(i + 1) % tabs.length];
      else if (e.key === 'ArrowLeft') n = tabs[(i - 1 + tabs.length) % tabs.length];
      else if (e.key === 'Home') n = tabs[0]; else if (e.key === 'End') n = tabs[tabs.length - 1];
      if (n) { e.preventDefault(); activar(n, true); }
    });
  });
  var ini = tabs.filter(function (t) { return t.id === 'tab-' + cont.dataset.tabInicial; })[0] || tabs[0];
  activar(ini, false); cont.dataset.listo = '1';
});

/* Copiar filas TSV al portapapeles (con alternativa: cuadro de texto seleccionado) */
document.querySelectorAll('[data-copiar]').forEach(function (b) {
  b.addEventListener('click', function () {
    var texto = JSON.parse(document.getElementById(b.dataset.copiar).textContent);
    var est = document.getElementById(b.dataset.estado), ta = document.getElementById('copia-manual');
    function listo() { ta.hidden = true; est.textContent = 'Copiado. Péguelo en la hoja TRINIDAD del Excel.'; }
    function manual() {
      ta.hidden = false; ta.value = texto; ta.focus(); ta.select();
      var ok = false; try { ok = document.execCommand('copy'); } catch (e) {}
      if (ok) listo(); else est.textContent = 'Seleccione el texto de abajo y cópielo (Ctrl+C).';
    }
    if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(texto).then(listo, manual); else manual();
  });
});

/* Respaldo manual: la fecha del depósito solo aplica a los bancos de comunicación interna (no a QR BANECO) */
document.querySelectorAll('form.form-manual').forEach(function (f) {
  var sel = f.querySelector('select[name=banco]'), cont = f.querySelector('.campo-fecha-deposito');
  if (!sel || !cont) return;
  function ajustar() { cont.hidden = (sel.value === '' || sel.value === 'QR BANECO'); }
  sel.addEventListener('change', ajustar); ajustar();
});


/* Panel «¿Qué falta para cerrar?»: «Resolver» lleva a la factura (pestana, desplazamiento y resaltado); sin JS funciona el enlace ancla */
document.querySelectorAll('a[data-ir]').forEach(function (a) {
  a.addEventListener('click', function (e) { if (irA(a.dataset.ir)) e.preventDefault(); });
});
document.querySelectorAll('a[data-ir-panel]').forEach(function (a) {
  a.addEventListener('click', function (e) { if (irA('que-falta')) e.preventDefault(); });
});
document.querySelectorAll('[data-abrir-tarjeta]').forEach(function (a) {
  a.addEventListener('click', function (e) {
    var d = document.getElementById('corregir-tarjeta'); if (!d) return;
    e.preventDefault(); d.open = true;
    d.scrollIntoView({ behavior: sinMovimiento() ? 'auto' : 'smooth', block: 'center' }); resaltar(d);
    var i = document.getElementById('tarjeta-nueva'); if (i) { try { i.focus({ preventScroll: true }); } catch (x) { i.focus(); } i.select(); }
  });
});
document.querySelectorAll('[data-abrir-reemplazo]').forEach(function (a) {
  a.addEventListener('click', function (e) {
    var d = document.getElementById('reemplazar-archivos'); if (!d) return;
    e.preventDefault(); d.open = true; d.scrollIntoView({ behavior: sinMovimiento() ? 'auto' : 'smooth', block: 'center' }); resaltar(d);
  });
});
if (location.hash.indexOf('#fact-') === 0) irA(location.hash.slice(1));

/* Factura sin pago: tres botones grandes (¿Qué pasó?); cada uno abre su zona. Sin JS las tres zonas se ven abiertas */
document.querySelectorAll('.opciones').forEach(function (grupo) {
  var botones = Array.prototype.slice.call(grupo.querySelectorAll('.opcion-btn'));
  botones.forEach(function (b) { var c = document.getElementById(b.dataset.opcion); if (c) c.hidden = true; });
  botones.forEach(function (b) {
    b.addEventListener('click', function () {
      var abrir = b.getAttribute('aria-expanded') !== 'true';
      botones.forEach(function (o) {
        var on = o === b && abrir, c = document.getElementById(o.dataset.opcion);
        o.setAttribute('aria-expanded', on ? 'true' : 'false'); if (c) c.hidden = !on;
      });
      if (abrir) {
        var c = document.getElementById(b.dataset.opcion), foco = c && c.querySelector('select, input[type=text]');
        if (foco) { try { foco.focus({ preventScroll: true }); } catch (e) { foco.focus(); } }
      }
    });
  });
});

/* Aviso despues de una accion: arriba de la pagina, con foco para lectores de pantalla, descartable */
(function () {
  var f = document.getElementById('aviso'); if (!f) return;
  var x = f.querySelector('[data-cerrar-aviso]');
  if (x) x.addEventListener('click', function () { f.remove(); });
  if (!location.hash) window.scrollTo(0, 0);
  try { f.focus({ preventScroll: true }); } catch (e) {}
})();

/* Guia «¿Como funciona?»: abierta la primera vez; despues se recuerda lo que la cajera prefiera (localStorage puede no existir) */
(function () {
  var g = document.getElementById('guia-como'); if (!g) return;
  var K = 'cierre.guia', v = null;
  try { v = window.localStorage.getItem(K); } catch (e) {}
  if (v === 'cerrada') g.open = false;
  else if (v === null && document.getElementById('que-falta')) { try { window.localStorage.setItem(K, 'cerrada'); } catch (e) {} }   /* se da por vista tras la primera revision */
  var s = g.querySelector('summary');
  if (s) s.addEventListener('click', function () { setTimeout(function () { try { window.localStorage.setItem(K, g.open ? 'abierta' : 'cerrada'); } catch (e) {} }, 0); });
})();
