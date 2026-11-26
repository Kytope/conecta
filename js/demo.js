/* Primer ingreso: crea la base de demo con contraseñas fijas de demostración */
if (__fresh || !leer_('Obras').length) {
  setup();
  guardarClaveAdmin_('melon2026');
  _c = {};
  const demo = leer_('Obras')[0];
  actualizar_('Obras', demo.id, { claveHash: hashClave_('demo2026') });
}
window.google = { script: { run: (function mk(ok, fail) {
  return new Proxy({}, { get(_, p) {
    if (p === 'withSuccessHandler') return f => mk(f, fail);
    if (p === 'withFailureHandler') return f => mk(ok, f);
    return (...a) => setTimeout(() => {
      try { _c = {}; const fn = (0, eval)(p); const r = fn(...JSON.parse(JSON.stringify(a))); ok && ok(r === undefined ? null : JSON.parse(JSON.stringify(r))); }
      catch (e) { fail && fail(e); }
    }, 120);
  } });
})() } };
function reiniciarDemo() { try { localStorage.removeItem(DEMO_KEY); localStorage.removeItem('mc_ses'); localStorage.removeItem('mc_rol'); sessionStorage.clear(); } catch (e) {} location.reload(); }
