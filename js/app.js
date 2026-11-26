/* =================== Utilidades =================== */
const OBRA_URL = document.body.dataset.obra || '';
let SES = '', ROL = '';
const S = { d: null, obraId: null, tab: 'resumen', plan: {} };
const $ = (s, r = document) => r.querySelector(s);
const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const n0 = v => Number(v || 0).toLocaleString('es-CL', { maximumFractionDigits: 0 });
const n1 = v => Number(v || 0).toLocaleString('es-CL', { maximumFractionDigits: 1 });
const num = v => { if (v === '' || v == null) return 0; const n = Number(String(v).replace(',', '.')); return isFinite(n) ? n : NaN; };
const fd = s => { if (!s) return '—'; const p = String(s).slice(0, 10).split('-'); return p.length === 3 ? `${p[2]}-${p[1]}-${p[0]}` + (s.length > 10 ? ' ' + s.slice(11, 16) : '') : esc(s); };
const hoyISO = () => { const d = new Date(); d.setMinutes(d.getMinutes() - d.getTimezoneOffset()); return d.toISOString().slice(0, 10); };

function call(fn, ...args) {
  return new Promise((res, rej) => google.script.run.withSuccessHandler(res).withFailureHandler(err => {
    if (String(err && err.message || err).indexOf('SESION:') >= 0) { salir(true); toast(String(err.message).replace(/^.*SESION:\s*/, ''), 'err'); busy(false); return; }
    rej(err);
  })[fn](...args));
}
function busy(on, msg) { $('#busyMsg').textContent = msg || 'Procesando…'; $('#busy').classList.toggle('hidden', !on); }
function toast(msg, type) {
  const el = document.createElement('div'); el.className = 't ' + (type || ''); el.textContent = msg;
  $('#toast').appendChild(el); setTimeout(() => el.remove(), type === 'err' ? 7000 : 4500);
}
function fail(e) { toast((e && e.message ? e.message : String(e)).replace(/^Error:\s*/, ''), 'err'); }
function copiarTexto(txt, input) {
  const ok = () => toast('Copiado', 'ok');
  try { navigator.clipboard.writeText(txt).then(ok, fallback); } catch (e) { fallback(); }
  function fallback() {
    const i = input || Object.assign(document.createElement('textarea'), { value: txt });
    if (!input) document.body.appendChild(i);
    i.focus(); i.select();
    try { document.execCommand('copy'); ok(); } catch (e) { toast('Selecciona el texto y cópialo manualmente.'); }
    if (!input) i.remove();
  }
}
function modal(html) { $('#modalBox').innerHTML = html; $('#modal').classList.remove('hidden'); }
function closeModal() { $('#modal').classList.add('hidden'); $('#modalBox').innerHTML = ''; }
$('#modal').addEventListener('click', e => { if (e.target.id === 'modal') closeModal(); });

let chartsReady = null;
function loadCharts() {
  if (!chartsReady) chartsReady = new Promise(res => {
    try { google.charts.load('current', { packages: ['corechart'], language: 'es' }); google.charts.setOnLoadCallback(res); }
    catch (e) { res(); }
  });
  return chartsReady;
}

/* =================== Arranque =================== */
/* Sesión guardada en el navegador (solo un identificador temporal; nunca la contraseña) */
const store = {
  get(k) { try { return sessionStorage.getItem(k) || localStorage.getItem(k) || ''; } catch (e) { return ''; } },
  set(k, v, recordar) { try { (recordar ? localStorage : sessionStorage).setItem(k, v); } catch (e) {} },
  del(k) { try { sessionStorage.removeItem(k); localStorage.removeItem(k); } catch (e) {} }
};

window.addEventListener('load', () => {
  SES = store.get('mc_ses'); ROL = store.get('mc_rol');
  if (SES && ROL) entrar(); else loginView();
});

function entrar() {
  $('#topRight').innerHTML = `<span class="badge">${ROL === 'admin' ? 'Administrador Melón' : 'Portal cliente'}</span><button class="salir" id="btnSalir">Salir</button>`;
  $('#btnSalir').onclick = () => salir();
  if (ROL === 'admin') adminHome(); else clientLoad();
}

function salir(silencioso) {
  if (SES && !silencioso) { try { google.script.run.cerrarSesion(SES); } catch (e) {} }
  SES = ''; ROL = ''; store.del('mc_ses'); store.del('mc_rol');
  closeModal(); loginView();
}

function loginView(modo) {
  modo = modo || 'cliente';
  $('#topRight').innerHTML = '';
  let ultimo = ''; try { ultimo = localStorage.getItem('mc_codigo') || ''; } catch (e) {}
  $('#app').innerHTML = `<div class="login"><section class="card">
    <h2>Ingresar</h2><p class="muted" style="margin-top:0">Planificamos juntos. Construimos mejor.</p>
    <div class="seg"><button data-m="cliente" class="${modo === 'cliente' ? 'on' : ''}">Soy cliente</button><button data-m="admin" class="${modo === 'admin' ? 'on' : ''}">Soy de Melón</button></div>
    <form id="fLogin" autocomplete="on">
      ${modo === 'cliente' ? `<label>Código de obra<input class="in" id="lCod" autocomplete="username" autocapitalize="characters" value="${esc(OBRA_URL || ultimo)}" placeholder="Ej.: DEMO01"></label>` : '<input type="hidden" autocomplete="username" value="admin-melon">'}
      <label>Contraseña<input class="in" id="lPass" type="password" autocomplete="current-password"></label>
      <label class="check"><input type="checkbox" id="lRec" checked> Mantener sesión iniciada en este equipo</label>
      <button class="btn" style="width:100%" type="submit">Ingresar</button>
    </form>
    <p class="fine">¿No tienes tu contraseña? Solicítala a tu ejecutivo comercial Melón.</p>
    <details><summary class="link fine">Instalar Melón Conecta en tu computador o celular</summary>
      <p class="fine"><b>Computador (Chrome o Edge):</b> menú ⋮ → "Transmitir, guardar y compartir" → "Crear acceso directo…" → marca "Abrir como ventana". Quedará un ícono en tu escritorio.<br>
      <b>iPhone (Safari):</b> botón Compartir → "Agregar a pantalla de inicio".<br>
      <b>Android (Chrome):</b> menú ⋮ → "Agregar a la pantalla principal".</p></details>
  </section></div>`;
  $$('.login .seg button').forEach(b => b.onclick = () => loginView(b.dataset.m));
  (modo === 'cliente' && !$('#lCod').value ? $('#lCod') : $('#lPass')).focus();
  $('#fLogin').onsubmit = async ev => {
    ev.preventDefault();
    busy(true, 'Ingresando…');
    try {
      const rec = $('#lRec').checked;
      let r;
      if (modo === 'admin') r = await call('loginAdmin', $('#lPass').value);
      else {
        const cod = $('#lCod').value.trim().toUpperCase();
        r = await call('loginCliente', cod, $('#lPass').value);
        try { localStorage.setItem('mc_codigo', cod); } catch (e) {}
      }
      SES = r.sesion; ROL = r.rol;
      store.set('mc_ses', SES, rec); store.set('mc_rol', ROL, rec);
      busy(false); entrar();
    } catch (e) { busy(false); fail(e); }
  };
}

/* =================== Portal cliente =================== */
async function clientLoad() {
  busy(true, 'Cargando tu obra…');
  try { S.d = await call('clienteDatos', SES); renderClient(); }
  catch (e) { fail(e); }
  finally { busy(false); }
}

function renderClient() {
  const d = S.d;
  $('#app').innerHTML = welcomeHTML(d) + heroHTML(d, false) + dashHTML(d, false) + planHTML(d, false) +
    ocHTML(d) + despObsHTML(d) + histHTML(d) + disclaimerHTML();
  bindHero(); drawCharts(d); bindPlan(d, false);
}

function welcomeHTML(d) {
  let visto = false;
  try { visto = localStorage.getItem('mc_bienvenida') === '1'; localStorage.setItem('mc_bienvenida', '1'); } catch (e) {}
  const abierto = !visto || !d.versionActual;
  return `<details class="welcome" ${abierto ? 'open' : ''}><summary>Bienvenido a Melón Conecta</summary>
  <p><b>En Melón queremos construir contigo un mejor servicio.</b></p>
  <p>El suministro de hormigón requiere una coordinación productiva y logística que depende de la planificación de ambas partes.</p>
  <p>Esta herramienta gratuita te permitirá controlar tus órdenes de compra, visualizar tus saldos y compartir anticipadamente las necesidades de tu obra.</p>
  <p>Entendemos que tanto la construcción como nuestra operación están expuestas a contingencias. No buscamos una planificación perfecta, sino una planificación compartida.</p>
  <p><b>Planificar juntos nos permite construir mejor.</b></p>
  <p class="fine">La planificación ingresada es referencial: no reemplaza la programación formal de despachos ni constituye una reserva exclusiva de recursos.</p>
  </details>`;
}

function disclaimerHTML() {
  return `<footer class="disc">La planificación es referencial y no reemplaza la programación formal de despachos ni constituye una reserva exclusiva de recursos. Para programar un despacho, utiliza los canales habituales de Melón.</footer>`;
}

function heroHTML(d, admin) {
  const o = d.obra;
  const pill = !d.versionActual ? ['warn', 'Planificación pendiente'] : d.planAlDia ? ['ok', 'Planificación al día'] : ['warn', 'Revisión de planificación pendiente'];
  return `<section class="hero">
    <div><p class="eyebrow">${esc(o.cliente || '')}</p><h1>${esc(o.nombre)}</h1>
      <p class="muted" style="margin:0">Obra: ${fd(o.fechaInicio)} al ${fd(o.fechaTermino)}</p></div>
    <div class="hero-side">
      <div class="row"><span class="pill ${pill[0]}">${pill[1]}</span>${admin && o.accesoActivo !== 'SI' ? '<span class="pill off">Acceso cliente desactivado</span>' : ''}${admin ? `<span class="pill ok" style="background:#EEF1EF;color:var(--ink)">Código ${esc(o.codigo)}</span>` : ''}</div>
      <div class="dates"><span>Última actualización<br><b>${fd(o.actualizado)}</b></span><span>Próxima actualización<br><b>${fd(o.proximaRevision)}</b></span></div>
      ${admin ? '' : `<div class="row"><button class="btn" data-act="confirmar" ${d.versionActual ? '' : 'disabled'}>✓ Confirmar sin cambios</button>
      <button class="btn ghost" data-act="ir-plan">Modificar planificación</button></div>`}
    </div></section>`;
}

function bindHero() {
  $$('[data-act="confirmar"]').forEach(b => b.onclick = confirmarPlan);
  $$('[data-act="ir-plan"]').forEach(b => b.onclick = () => $('#plan').scrollIntoView({ behavior: 'smooth' }));
}

function dashHTML(d, admin) {
  const t = d.totales;
  const alerts = d.alertas.length ? `<div class="alerts">${d.alertas.map(a => `<div class="alert ${a.nivel}"><b>${esc(a.titulo)}</b><p>${esc(a.texto)}</p></div>`).join('')}</div>` : '';
  return `<div class="kpis">
    <div class="kpi"><span>m³ contratados</span><b>${n0(t.contratado)}</b><span>${d.ocs.length} orden(es) de compra</span></div>
    <div class="kpi"><span>m³ despachados</span><b>${n0(t.despachado)}</b></div>
    <div class="kpi"><span>Saldo disponible</span><b>${n0(t.saldo)} m³</b></div>
    <div class="kpi"><span>Avance del suministro</span><b>${n1(t.avance)}%</b><div class="bar"><i style="width:${Math.min(100, t.avance)}%"></i></div></div>
  </div>
  ${alerts}
  <div class="charts">
    <div class="card"><h3>Curva de consumo acumulada</h3><div class="chart" id="ch2"></div></div>
    <div class="card"><h3>Consumo mensual: proyectado vs. real</h3><div class="chart" id="ch1"></div></div>
    <div class="card"><h3>Desviación real vs. proyectado</h3><div class="chart" id="ch3"></div><p class="fine">Compara solo períodos equivalentes: meses cerrados completos y, en el mes en curso, la proyección proporcional a los días transcurridos.</p></div>
    <div class="card"><h3>Distribución estimada AM / PM</h3><div class="chart" id="ch4"></div></div>
  </div>`;
}

/* =================== Gráficos (Chart.js) =================== */
const CH = {};
function chartIn(id, cfg) {
  const box = $('#' + id); if (!box) return;
  if (CH[id]) { CH[id].destroy(); delete CH[id]; }
  box.innerHTML = '<canvas></canvas>';
  CH[id] = new Chart(box.firstChild, cfg);
}
async function drawCharts(d) {
  if (typeof Chart === 'undefined') { $$('.chart').forEach(c => c.innerHTML = '<p class="muted">No se pudieron cargar los gráficos.</p>'); return; }
  const M = d.meses; if (!M.length) return;
  const L = M.map(m => m.label);
  const C = { real: '#0E4D3A', ini: '#9AA6A1', act: '#F2A33A', con: '#B3261E', am: '#13795B', pm: '#F2A33A', ambos: '#7FB8A3', pd: '#C9D3CE' };
  const opt = (extra) => Object.assign({ responsive: true, maintainAspectRatio: false, animation: { duration: 300 },
    interaction: { mode: 'index', intersect: false },
    plugins: { legend: { position: 'bottom', labels: { boxWidth: 12, font: { size: 11 } } },
      tooltip: { callbacks: { label: c => ' ' + c.dataset.label + ': ' + n0(c.parsed.y) + ' m³' } } },
    scales: { y: { ticks: { callback: v => n0(v) }, grid: { color: '#EEF1EF' } }, x: { grid: { display: false } } } }, extra || {});
  const line = (label, data, color, dash, w) => ({ type: 'line', label, data, borderColor: color, backgroundColor: color, borderDash: dash || [], borderWidth: w || 2, pointRadius: 3, tension: .25 });
  chartIn('ch1', { type: 'bar', data: { labels: L, datasets: [
    { type: 'bar', label: 'Despacho real', data: M.map(m => m.real), backgroundColor: C.real, borderRadius: 4, order: 2 },
    Object.assign(line('Proyección inicial', M.map(m => m.inicial), C.ini, [5, 4]), { order: 1 }),
    Object.assign(line('Proyección actualizada', M.map(m => m.actual), C.act, [], 3), { order: 0 }) ] }, options: opt() });
  let a = 0, b = 0, c = 0;
  const ai = [], ac = [], ar = [];
  M.forEach(m => { a += m.inicial; b += m.actual; c += m.real; ai.push(a); ac.push(b); ar.push(m.comparable || m.real > 0 ? c : null); });
  chartIn('ch2', { type: 'line', data: { labels: L, datasets: [
    line('Proyección inicial', ai, C.ini, [5, 4]), line('Proyección actualizada', ac, C.act, [], 3), line('Despacho real', ar, C.real, [], 3),
    Object.assign(line('Contratado (OC)', M.map(() => d.totales.contratado), C.con, [2, 3], 1), { pointRadius: 0 }) ] }, options: opt() });
  const comp = M.filter(m => m.comparable);
  if (comp.length) chartIn('ch3', { type: 'bar', data: { labels: comp.map(m => m.label), datasets: [
    { label: 'Real vs. proyección actualizada', data: comp.map(m => m.desv), backgroundColor: C.act, borderRadius: 4 },
    { label: 'Real vs. proyección inicial', data: comp.map(m => m.desvIni), backgroundColor: C.ini, borderRadius: 4 } ] }, options: opt() });
  else $('#ch3').innerHTML = '<p class="muted">Aún no hay períodos para comparar.</p>';
  const st = opt(); st.scales.x.stacked = true; st.scales.y.stacked = true;
  chartIn('ch4', { type: 'bar', data: { labels: L, datasets: [
    { label: 'AM', data: M.map(m => m.am), backgroundColor: C.am }, { label: 'PM', data: M.map(m => m.pm), backgroundColor: C.pm },
    { label: 'AM y PM (sin distribuir)', data: M.map(m => m.ambos), backgroundColor: C.ambos }, { label: 'Por definir', data: M.map(m => m.pd), backgroundColor: C.pd } ] }, options: st });
}


/* =================== Planificación colaborativa =================== */
function planHTML(d, ro) {
  const first = !d.versionActual;
  return `<section class="card" id="plan">
    <div class="card-h"><div><h2>Planificación colaborativa</h2>
      <p class="muted" style="margin:0">Ingresa tu curva estimada según tu carta Gantt. Los totales mensuales se calculan desde las quincenas (sin duplicar).</p></div>
      <div class="seg" id="seg"><button data-v="q" class="on">Quincenal</button><button data-v="m">Mensual</button></div></div>
    ${first && !ro ? `<div class="note"><span>Primera vez: puedes partir distribuyendo el saldo de tus OC y luego ajustar cada período.</span><button class="btn ghost sm" id="btnDist">Distribuir saldo</button></div>` : ''}
    ${!first && !ro ? `<p class="fine" style="margin-top:0">Las quincenas ya cerradas no se modifican, para conservar el historial. Versión vigente: ${d.versionActual}.</p>` : ''}
    ${ro && first ? '<p class="muted">El cliente aún no registra su planificación.</p>' : ''}
    <div id="planBody" class="plan view-q"></div>
    <div class="plan-sum" id="planSum"></div>
    ${ro ? '' : `<label>Comentario de esta actualización (opcional)<textarea class="in" id="planCom" rows="2" maxlength="300" placeholder="Ej.: se adelanta hormigonado de losas del piso 6"></textarea></label>
    <div class="sticky-actions"><div class="actions" style="margin:0">
      <button class="btn ghost" data-act="confirmar" ${d.versionActual ? '' : 'disabled'}>✓ Confirmar sin cambios</button>
      <button class="btn" id="btnSave">Modificar y guardar planificación</button></div></div>`}
    <p class="fine">Revisión cada ${d.ciclo} días. La planificación es referencial y no reemplaza la programación formal de despachos ni constituye una reserva exclusiva de recursos.</p>
  </section>`;
}

function bindPlan(d, ro) {
  S.ro = ro;
  S.plan = {};
  d.filas.forEach(f => {
    const p = f.plan || {};
    S.plan[f.periodo] = { m3: p.m3 != null && (p.m3 > 0 || d.versionActual) ? p.m3 : '', horario: p.horario || 'Por definir',
      m3AM: p.m3AM != null ? p.m3AM : '', m3PM: p.m3PM != null ? p.m3PM : '', horaInicio: p.horaInicio || '', observacion: p.observacion || '' };
  });
  renderPlanBody();
  $$('#seg button').forEach(b => b.onclick = () => {
    $$('#seg button').forEach(x => x.classList.toggle('on', x === b));
    $('#planBody').className = 'plan view-' + b.dataset.v;
  });
  const body = $('#planBody');
  body.addEventListener('input', onPlanInput);
  body.addEventListener('change', onPlanInput);
  body.addEventListener('click', e => {
    const b = e.target.closest('.more'); if (!b) return;
    b.closest('.q').querySelector('.det').classList.toggle('hidden');
  });
  if (!ro) {
    $('#btnSave').onclick = guardarPlan;
    $$('[data-act="confirmar"]').forEach(b => b.onclick = confirmarPlan);
    if ($('#btnDist')) $('#btnDist').onclick = distribuirSaldo;
  }
  updateSum();
}

const locked = f => S.ro || (S.d.versionActual > 0 && f.estado === 'cerrado');

function renderPlanBody() {
  const d = S.d, H = d.horarios;
  const meses = {};
  d.filas.forEach(f => (meses[f.mes] = meses[f.mes] || []).push(f));
  const lbl = {}; d.meses.forEach(m => lbl[m.mes] = m.labelLargo);
  $('#planBody').innerHTML = Object.keys(meses).map(mes => {
    const fs = meses[mes];
    const allLocked = fs.every(locked);
    const tot = fs.reduce((s, f) => s + (num(S.plan[f.periodo].m3) || 0), 0);
    return `<div class="mes" data-mes="${mes}"><div class="mes-h"><b>${esc(lbl[mes] || mes)}</b>
      <label>Total mes <input class="in mtot" type="number" min="0" step="1" inputmode="decimal" value="${tot || ''}" placeholder="0" ${allLocked ? 'disabled' : ''}> m³</label></div>
      ${fs.map(f => {
        const p = S.plan[f.periodo], L = locked(f), dis = L ? 'disabled' : '';
        const showDet = !L && (p.horario === 'AM y PM' || p.horaInicio || p.observacion);
        return `<div class="q ${L ? 'locked' : ''}" data-p="${f.periodo}">
          <div class="ql">${esc(f.label)}${f.estado === 'en curso' ? '<span class="tag now">en curso</span>' : ''}${f.estado === 'cerrado' ? '<span class="tag">cerrado</span>' : ''}</div>
          <input class="in m3" type="number" min="0" step="1" inputmode="decimal" placeholder="m³" value="${esc(p.m3)}" ${dis} aria-label="m³ estimados ${esc(f.label)}">
          <select class="in hor" ${dis} aria-label="Horario">${H.map(h => `<option ${h === p.horario ? 'selected' : ''}>${h}</option>`).join('')}</select>
          <button class="more" type="button" title="Más detalles">⋯</button>
          <div class="det ${showDet ? '' : 'hidden'}">
            <label>m³ AM<input class="in am" type="number" min="0" inputmode="decimal" value="${esc(p.m3AM)}" ${L || p.horario !== 'AM y PM' ? 'disabled' : ''}></label>
            <label>m³ PM<input class="in pm" type="number" min="0" inputmode="decimal" value="${esc(p.m3PM)}" ${L || p.horario !== 'AM y PM' ? 'disabled' : ''}></label>
            <label>Hora estimada de inicio<input class="in hora" type="time" value="${esc(p.horaInicio)}" ${dis}></label>
            <label class="wide">Observación (opcional)<input class="in obs" maxlength="300" value="${esc(p.observacion)}" ${dis} placeholder="Ej.: losa piso 4"></label>
          </div></div>`;
      }).join('')}</div>`;
  }).join('');
}

function onPlanInput(e) {
  const t = e.target;
  if (t.classList.contains('mtot')) return distribuirMes(t);
  const q = t.closest('.q'); if (!q) return;
  const per = q.dataset.p, p = S.plan[per];
  if (t.classList.contains('m3')) { p.m3 = t.value; if (p.horario === 'AM y PM' && p.m3AM !== '') { p.m3PM = Math.max(0, num(p.m3) - num(p.m3AM)); $('.pm', q).value = p.m3PM; } refreshMes(q.closest('.mes')); }
  else if (t.classList.contains('hor')) {
    p.horario = t.value;
    const ambos = p.horario === 'AM y PM';
    $('.am', q).disabled = !ambos; $('.pm', q).disabled = !ambos;
    if (!ambos) { p.m3AM = ''; p.m3PM = ''; $('.am', q).value = ''; $('.pm', q).value = ''; }
    else $('.det', q).classList.remove('hidden');
  }
  else if (t.classList.contains('am')) { p.m3AM = t.value; if (t.value !== '') { p.m3PM = Math.max(0, num(p.m3) - num(t.value)); $('.pm', q).value = p.m3PM; } }
  else if (t.classList.contains('pm')) { p.m3PM = t.value; if (t.value !== '') { p.m3AM = Math.max(0, num(p.m3) - num(t.value)); $('.am', q).value = p.m3AM; } }
  else if (t.classList.contains('hora')) p.horaInicio = t.value;
  else if (t.classList.contains('obs')) p.observacion = t.value;
  updateSum();
}

function refreshMes(mesEl) {
  const tot = $$('.q', mesEl).reduce((s, q) => s + (num(S.plan[q.dataset.p].m3) || 0), 0);
  $('.mtot', mesEl).value = tot || '';
}

function distribuirMes(inp) {
  const mesEl = inp.closest('.mes');
  const fs = S.d.filas.filter(f => f.mes === mesEl.dataset.mes);
  const fijos = fs.filter(locked), libres = fs.filter(f => !locked(f));
  if (!libres.length) return;
  const total = Math.max(0, num(inp.value) || 0);
  const resto = Math.max(0, total - fijos.reduce((s, f) => s + (num(S.plan[f.periodo].m3) || 0), 0));
  const act = libres.map(f => num(S.plan[f.periodo].m3) || 0), sAct = act.reduce((a, b) => a + b, 0);
  let usado = 0;
  libres.forEach((f, i) => {
    const v = i === libres.length - 1 ? resto - usado : Math.round(resto * (sAct > 0 ? act[i] / sAct : 1 / libres.length));
    usado += v;
    S.plan[f.periodo].m3 = v;
    const q = $(`.q[data-p="${f.periodo}"]`); $('.m3', q).value = v;
    const p = S.plan[f.periodo];
    if (p.horario === 'AM y PM' && p.m3AM !== '') { p.m3PM = Math.max(0, v - num(p.m3AM)); $('.pm', q).value = p.m3PM; }
  });
  updateSum();
}

function calcPlan() {
  const d = S.d;
  let total = 0, pend = 0;
  d.filas.forEach(f => { const v = num(S.plan[f.periodo].m3) || 0; total += v; pend += v * (1 - f.factor); });
  return { total, pend, saldo: d.totales.saldo, libre: d.totales.saldo - pend };
}

function updateSum() {
  const c = calcPlan();
  let msg;
  if (c.pend > c.saldo + 0.5) msg = `<div class="plan-msg warn">La proyección pendiente supera en ${n0(c.pend - c.saldo)} m³ el saldo de tus OC. Puedes guardarla igual: nos ayuda a gestionar a tiempo una ampliación.</div>`;
  else if (c.libre > 0.5) msg = `<div class="plan-msg ok">Quedan ${n0(c.libre)} m³ de saldo por proyectar.</div>`;
  else msg = `<div class="plan-msg ok">✓ Tu proyección pendiente coincide con el saldo de tus OC.</div>`;
  $('#planSum').innerHTML = `<div><span>Total proyectado obra</span><b>${n0(c.total)} m³</b></div>
    <div><span>Proyección pendiente</span><b>${n0(c.pend)} m³</b></div>
    <div><span>Saldo disponible OC</span><b>${n0(c.saldo)} m³</b></div>${msg}`;
}

function distribuirSaldo() {
  const d = S.d, libres = d.filas.filter(f => f.estado !== 'cerrado');
  const w = libres.map(f => 1 - f.factor), sw = w.reduce((a, b) => a + b, 0);
  if (!sw || d.totales.saldo <= 0) return toast('No hay saldo para distribuir.');
  let usado = 0;
  libres.forEach((f, i) => {
    const v = i === libres.length - 1 ? Math.max(0, Math.round(d.totales.saldo - usado)) : Math.round(d.totales.saldo * w[i] / sw / 10) * 10;
    usado += v; S.plan[f.periodo].m3 = v;
  });
  renderPlanBody(); updateSum();
  toast('Saldo distribuido en forma pareja. Ajusta cada período según tu carta Gantt.');
}

async function guardarPlan() {
  const d = S.d, errs = [];
  $$('#planBody .in.err').forEach(x => x.classList.remove('err'));
  d.filas.forEach(f => {
    if (locked(f)) return;
    const p = S.plan[f.periodo], q = $(`.q[data-p="${f.periodo}"]`), m3 = num(p.m3);
    if (p.m3 !== '' && (isNaN(m3) || m3 < 0)) { errs.push(`${f.label}: volumen no válido`); $('.m3', q).classList.add('err'); }
    if (p.horario === 'AM y PM' && p.m3AM !== '' && p.m3PM !== '' && Math.abs(num(p.m3AM) + num(p.m3PM) - m3) > 0.5) {
      errs.push(`${f.label}: AM + PM debe sumar ${n0(m3)} m³`); $('.am', q).classList.add('err'); $('.pm', q).classList.add('err'); $('.det', q).classList.remove('hidden');
    }
  });
  if (errs.length) return toast('Revisa: ' + errs.slice(0, 3).join(' · '), 'err');
  const c = calcPlan();
  if (c.total <= 0) return toast('Ingresa al menos un período con m³ estimados.', 'err');
  if (c.pend > c.saldo + 0.5 && !confirm(`Tu proyección pendiente (${n0(c.pend)} m³) supera el saldo de tus OC (${n0(c.saldo)} m³). ¿Guardar de todas formas? Te contactaremos para coordinar.`)) return;
  const filas = d.filas.map(f => Object.assign({ periodo: f.periodo }, S.plan[f.periodo]));
  busy(true, 'Guardando planificación…');
  try { const r = await call('clienteGuardarPlan', SES, filas, $('#planCom').value); toast(r.mensaje, 'ok'); S.d = await call('clienteDatos', SES); renderClient(); }
  catch (e) { fail(e); } finally { busy(false); }
}

async function confirmarPlan() {
  busy(true, 'Registrando confirmación…');
  try { const r = await call('clienteConfirmar', SES); toast(r.mensaje, 'ok'); S.d = await call('clienteDatos', SES); renderClient(); }
  catch (e) { fail(e); } finally { busy(false); }
}

/* =================== Secciones informativas =================== */
function ocHTML(d) {
  const admin = d.admin;
  return `<section class="card"><h2>Órdenes de compra y productos</h2>
    ${d.ocs.length ? `<div class="tbl-w"><table class="tbl"><thead><tr><th>OC</th><th>Fecha</th><th>Producto</th><th class="n">m³ contratados</th>${admin ? '<th class="n">Precio unit.</th>' : ''}</tr></thead><tbody>
    ${d.ocs.map(o => o.productos.map((p, i) => `<tr><td>${i ? '' : '<b>' + esc(o.numero) + '</b>'}</td><td>${i ? '' : fd(o.fecha)}</td><td>${esc(p.producto)}</td><td class="n">${n1(p.m3)}</td>${admin ? `<td class="n">${p.precio !== '' ? '$' + n0(p.precio) : '—'}</td>` : ''}</tr>`).join('')).join('')}
    </tbody></table></div>
    <h3 style="margin-top:18px">Resumen por producto</h3>
    <div class="tbl-w"><table class="tbl"><thead><tr><th>Producto</th><th class="n">Contratado</th><th class="n">Despachado*</th><th class="n">Saldo*</th></tr></thead><tbody>
    ${d.productos.map(p => `<tr><td>${esc(p.producto)}</td><td class="n">${n1(p.contratado)}</td><td class="n">${n1(p.despachado)}</td><td class="n">${n1(p.contratado - p.despachado)}</td></tr>`).join('')}
    </tbody></table></div>
    ${d.totales.despachoSinProducto > 0 ? `<p class="fine">* ${n1(d.totales.despachoSinProducto)} m³ despachados no tienen producto asignado; se consideran en el total general.</p>` : ''}`
    : '<p class="muted">Aún no hay órdenes de compra cargadas.</p>'}
  </section>`;
}

function despObsHTML(d) {
  return `<div class="charts" style="grid-template-columns:repeat(auto-fit,minmax(300px,1fr))">
  <section class="card"><h2>Observaciones de Melón</h2>
    ${d.observaciones.length ? d.observaciones.map(o => `<div class="item"><span class="tag ${o.tipo === 'Contingencia operacional' ? 'now' : ''}">${esc(o.tipo)}</span> <span class="fine">${fd(o.fecha)}</span><div>${esc(o.texto)}</div></div>`).join('') : '<p class="muted">Sin observaciones por ahora.</p>'}
  </section>
  <section class="card"><h2>Últimos despachos</h2>
    ${d.despachos.length ? `<div class="tbl-w"><table class="tbl"><thead><tr><th>Fecha</th><th>Producto</th><th class="n">m³</th></tr></thead><tbody>
    ${d.despachos.map(x => `<tr><td>${fd(x.fecha)}</td><td>${esc(x.producto || '—')}</td><td class="n">${n1(x.m3)}</td></tr>`).join('')}</tbody></table></div>` : '<p class="muted">Aún no hay despachos registrados.</p>'}
  </section></div>`;
}

function histHTML(d) {
  return `<section class="card"><h2>Historial de planificación</h2>
    ${d.versiones.length ? `<div class="tbl-w"><table class="tbl"><thead><tr><th>Versión</th><th>Tipo</th><th>Fecha</th><th>Comentario</th></tr></thead><tbody>
    ${d.versiones.map(v => `<tr><td><b>v${v.version}</b></td><td>${esc(v.tipo)}</td><td>${fd(v.fecha)}</td><td>${esc(v.comentario || '—')}</td></tr>`).join('')}</tbody></table></div>` : '<p class="muted">Sin versiones registradas.</p>'}
    <details style="margin-top:12px"><summary class="link">Ver registro de actividad</summary>
    ${d.historial.map(h => `<div class="item"><span class="fine">${fd(h.fecha)} · ${esc(h.actor)}</span><div><b>${esc(h.accion)}</b> ${esc(h.detalle || '')}</div></div>`).join('')}
    </details></section>`;
}

/* =================== Panel administrador =================== */
async function adminHome() {
  busy(true, 'Cargando obras…');
  try {
    const list = await call('adminListarObras', SES);
    $('#app').innerHTML = `<div class="card-h"><div><h1>Obras</h1><p class="muted" style="margin:0">${list.length} obra(s) en el piloto</p></div>
      <button class="btn" id="btnNueva">+ Nueva obra</button></div>
      <div class="obras">${list.map(o => `<div class="card obra" data-id="${o.id}">
        <p class="eyebrow">${esc(o.cliente || '—')}</p><h3 style="margin:2px 0 8px">${esc(o.nombre)}</h3>
        <div class="row" style="margin-bottom:8px">${!o.versionActual ? '<span class="pill warn">Sin planificación</span>' : o.planAlDia ? '<span class="pill ok">Plan al día</span>' : '<span class="pill warn">Revisión pendiente</span>'}
        ${o.alertas ? `<span class="pill warn">${o.alertas} alerta(s)</span>` : ''}${o.accesoActivo !== 'SI' ? '<span class="pill off">Acceso desactivado</span>' : ''}</div>
        <div class="fine">${n0(o.despachado)} de ${n0(o.contratado)} m³ · ${n1(o.avance)}%</div><div class="bar"><i style="width:${Math.min(100, o.avance)}%"></i></div>
      </div>`).join('') || '<p class="muted">Aún no hay obras.</p>'}</div>`;
    $('#btnNueva').onclick = nuevaObra;
    $$('.obra').forEach(c => c.onclick = () => openObra(c.dataset.id));
  } catch (e) { fail(e); } finally { busy(false); }
}

function obraForm(o) {
  return `<div class="grid2">
    <label>Nombre de la obra *<input class="in" id="fNombre" value="${esc(o.nombre || '')}"></label>
    <label>Cliente<input class="in" id="fCliente" value="${esc(o.cliente || '')}"></label>
    <label>Fecha estimada de inicio *<input class="in" type="date" id="fIni" value="${esc(o.fechaInicio || '')}"></label>
    <label>Fecha estimada de término *<input class="in" type="date" id="fFin" value="${esc(o.fechaTermino || '')}"></label></div>`;
}
const obraVals = () => ({ nombre: $('#fNombre').value, cliente: $('#fCliente').value, fechaInicio: $('#fIni').value, fechaTermino: $('#fFin').value });

function nuevaObra() {
  modal(`<h2>Nueva obra</h2><p class="muted">Luego podrás cargar sus órdenes de compra.</p>${obraForm({})}
    <div class="actions"><button class="btn ghost" onclick="closeModal()">Cancelar</button><button class="btn" id="mSave">Crear obra</button></div>`);
  $('#mSave').onclick = async () => {
    busy(true, 'Creando obra…');
    try { const r = await call('adminCrearObra', SES, obraVals()); closeModal(); await openObra(r.id, 'oc'); mostrarCredenciales(S.d.obra, r.clave, true); }
    catch (e) { fail(e); } finally { busy(false); }
  };
}

async function openObra(id, tab) {
  busy(true, 'Cargando obra…');
  try { S.d = await call('adminObra', SES, id); S.obraId = id; S.tab = tab || 'resumen'; renderAdminObra(); window.scrollTo(0, 0); }
  catch (e) { fail(e); } finally { busy(false); }
}
async function refresh() { S.d = await call('adminObra', SES, S.obraId); }

const TABS = [['resumen', 'Resumen'], ['oc', 'Órdenes de compra'], ['desp', 'Despachos'], ['obs', 'Observaciones'], ['acceso', 'Acceso cliente'], ['datos', 'Datos de la obra']];

function renderAdminObra() {
  const d = S.d;
  $('#app').innerHTML = `<button class="link" id="back">← Todas las obras</button>
    <div class="tabs">${TABS.map(t => `<button data-t="${t[0]}" class="${S.tab === t[0] ? 'on' : ''}">${t[1]}</button>`).join('')}</div>
    <div id="tab"></div>`;
  $('#back').onclick = adminHome;
  $$('.tabs button').forEach(b => b.onclick = () => { S.tab = b.dataset.t; renderAdminObra(); });
  ({ resumen: tabResumen, oc: tabOC, desp: tabDesp, obs: tabObs, acceso: tabAcceso, datos: tabDatos })[S.tab]();
}

function tabResumen() {
  const d = S.d;
  $('#tab').innerHTML = heroHTML(d, true) + dashHTML(d, true) + planHTML(d, true) + ocHTML(d) + histHTML(d);
  drawCharts(d); bindPlan(d, true);
}

/* ----- Órdenes de compra ----- */
function tabOC() {
  $('#tab').innerHTML = `<section class="card"><h2>Cargar órdenes de compra</h2>
    <p class="muted">PDF, Excel o CSV (máx. 10 MB). El archivo se guarda en tu Google Drive de forma privada y se intenta leer automáticamente. Siempre podrás revisar y corregir antes de confirmar.</p>
    <div class="drop"><input type="file" id="ocFiles" multiple accept=".pdf,.xlsx,.xls,.csv"><p class="fine">Puedes seleccionar varias OC a la vez.</p></div>
    <div class="actions" style="justify-content:flex-start"><button class="btn ghost" id="ocManual">✎ Ingreso manual</button></div></section>
    <div id="ocReview"></div><div id="ocList"></div>`;
  $('#ocFiles').onchange = e => procesarArchivos(Array.from(e.target.files));
  $('#ocManual').onclick = () => ocForm({ productos: [{ producto: '', m3: '', precio: '' }] });
  renderOCList();
}

function renderOCList() {
  const d = S.d;
  $('#ocList').innerHTML = `<section class="card"><h2>OC de la obra</h2>${d.ocs.length ? d.ocs.map(o => `<div class="item">
    <div class="card-h" style="margin:0"><div><b>${esc(o.numero)}</b> <span class="fine">${fd(o.fecha)} · ${n1(o.m3)} m³</span>
      <div class="fine">${esc(o.cliente || '')}${o.obraNombre ? ' · ' + esc(o.obraNombre) : ''}</div></div>
      <div class="row">${o.archivoUrl ? `<a class="btn ghost sm" target="_blank" href="${esc(o.archivoUrl)}">Ver archivo</a>` : ''}
      <button class="btn ghost sm" data-edit="${o.id}">Editar</button><button class="btn danger sm" data-del="${o.id}">Eliminar</button></div></div>
    <div class="tbl-w"><table class="tbl"><tbody>${o.productos.map(p => `<tr><td>${esc(p.producto)}</td><td class="n">${n1(p.m3)} m³</td><td class="n">${p.precio !== '' ? '$' + n0(p.precio) + '/m³' : ''}</td></tr>`).join('')}</tbody></table></div>
  </div>`).join('') : '<p class="muted">Sin OC cargadas.</p>'}</section>`;
  $$('[data-edit]').forEach(b => b.onclick = () => ocForm(JSON.parse(JSON.stringify(S.d.ocs.find(o => o.id === b.dataset.edit)))));
  $$('[data-del]').forEach(b => b.onclick = async () => {
    const o = S.d.ocs.find(x => x.id === b.dataset.del);
    if (!confirm(`¿Eliminar la OC ${o.numero} y sus productos? El archivo se conserva en Drive.`)) return;
    busy(true); try { await call('adminEliminarOC', SES, S.obraId, o.id); await refresh(); renderOCList(); toast('OC eliminada', 'ok'); } catch (e) { fail(e); } finally { busy(false); }
  });
}

function toB64(file) {
  return new Promise((res, rej) => { const r = new FileReader(); r.onload = () => res(String(r.result).split(',')[1]); r.onerror = rej; r.readAsDataURL(file); });
}
function mimeDe(name, type) {
  if (type) return type;
  if (/\.pdf$/i.test(name)) return 'application/pdf';
  if (/\.xlsx$/i.test(name)) return 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  if (/\.xls$/i.test(name)) return 'application/vnd.ms-excel';
  if (/\.csv$/i.test(name)) return 'text/csv';
  return 'application/octet-stream';
}

async function procesarArchivos(files) {
  for (const f of files) {
    if (f.size > 10 * 1024 * 1024) { toast(`${f.name}: supera 10 MB`, 'err'); continue; }
    busy(true, `Leyendo ${f.name}… (puede tardar unos segundos)`);
    try {
      const r = await call('adminSubirOC', SES, S.obraId, f.name, mimeDe(f.name, f.type), await toB64(f));
      const e = r.extraido || {};
      if (!e.productos || !e.productos.length) e.productos = [{ producto: '', m3: '', precio: '' }];
      ocForm(Object.assign({}, e, { archivoId: r.archivoId, archivoNombre: r.archivoNombre, texto: r.texto, aviso: r.aviso }));
    } catch (err) { fail(err); } finally { busy(false); }
  }
  $('#ocFiles').value = '';
}

function ocForm(o) {
  const el = document.createElement('section');
  el.className = 'card review';
  const prodRow = p => `<tr><td><input class="in pp" value="${esc(p.producto)}" placeholder="Ej.: Hormigón G25 (90) 20 10"></td>
    <td><input class="in pm3" type="number" min="0" step="0.5" inputmode="decimal" value="${esc(p.m3)}" style="min-width:80px"></td>
    <td><input class="in ppr" type="number" min="0" inputmode="decimal" value="${esc(p.precio)}" style="min-width:100px"></td>
    <td><button class="btn danger sm rm" type="button">×</button></td></tr>`;
  el.innerHTML = `<h2>${o.id ? 'Editar' : 'Revisar y confirmar'} orden de compra</h2>
    ${o.archivoNombre ? `<p class="fine">Archivo: ${esc(o.archivoNombre)}</p>` : ''}
    ${o.aviso ? `<div class="alert atencion" style="margin-bottom:12px"><p>${esc(o.aviso)}</p></div>` : (o.archivoId && !o.id ? '<div class="alert" style="margin-bottom:12px"><p>Datos leídos automáticamente. Revísalos y corrige lo necesario antes de confirmar.</p></div>' : '')}
    <div class="grid2">
      <label>N° de OC *<input class="in f-num" value="${esc(o.numero || '')}"></label>
      <label>Fecha OC<input class="in f-fecha" type="date" value="${esc(o.fecha || '')}"></label>
      <label>Cliente (según OC)<input class="in f-cli" value="${esc(o.cliente || S.d.obra.cliente || '')}"></label>
      <label>Obra (según OC)<input class="in f-obra" value="${esc(o.obraNombre || '')}"></label></div>
    <div class="tbl-w" style="margin-top:12px"><table class="tbl"><thead><tr><th>Producto</th><th>m³ contratados</th><th>Precio unit. ($/m³)</th><th></th></tr></thead>
    <tbody class="prods">${o.productos.map(prodRow).join('')}</tbody></table></div>
    <div class="row" style="justify-content:space-between;margin-top:8px"><button class="link add" type="button">+ Agregar producto</button><b class="tot"></b></div>
    ${o.texto ? `<details style="margin-top:12px"><summary class="link">Ver texto leído del documento</summary><pre>${esc(o.texto)}</pre></details>` : ''}
    <div class="actions"><button class="btn ghost cancel" type="button">Descartar</button><button class="btn save" type="button">Confirmar OC</button></div>`;
  $('#ocReview').prepend(el);
  el.scrollIntoView({ behavior: 'smooth' });
  const tot = () => { $('.tot', el).textContent = 'Total: ' + n1($$('.pm3', el).reduce((s, i) => s + (num(i.value) || 0), 0)) + ' m³'; };
  el.addEventListener('input', tot); tot();
  el.addEventListener('click', e => { if (e.target.classList.contains('rm')) { e.target.closest('tr').remove(); tot(); } });
  $('.add', el).onclick = () => { $('.prods', el).insertAdjacentHTML('beforeend', prodRow({ producto: '', m3: '', precio: '' })); };
  $('.cancel', el).onclick = () => el.remove();
  $('.save', el).onclick = async () => {
    const payload = {
      id: o.id || '', numero: $('.f-num', el).value, fecha: $('.f-fecha', el).value, cliente: $('.f-cli', el).value, obraNombre: $('.f-obra', el).value,
      archivoId: o.archivoId || '', archivoNombre: o.archivoNombre || '',
      productos: $$('.prods tr', el).map(tr => ({ producto: $('.pp', tr).value, m3: $('.pm3', tr).value, precio: $('.ppr', tr).value }))
    };
    busy(true, 'Guardando OC…');
    try { await call('adminGuardarOC', SES, S.obraId, payload); await refresh(); el.remove(); renderOCList(); toast('OC ' + payload.numero + ' guardada', 'ok'); }
    catch (e) { fail(e); } finally { busy(false); }
  };
}

/* ----- Despachos ----- */
function tabDesp() {
  const d = S.d;
  $('#tab').innerHTML = `<section class="card"><h2>Registrar m³ despachados</h2>
    <div class="grid2"><label>Fecha *<input class="in" type="date" id="dF" value="${hoyISO()}"></label>
    <label>m³ despachados *<input class="in" type="number" min="0" step="0.5" inputmode="decimal" id="dM"></label>
    <label>Producto<select class="in" id="dP"><option value="">No especificado</option>${d.productos.map(p => `<option>${esc(p.producto)}</option>`).join('')}</select></label>
    <label>Observación<input class="in" id="dO" maxlength="300"></label></div>
    <div class="actions"><button class="btn" id="dSave">Guardar despacho</button></div></section>
    <section class="card"><h2>Despachos registrados <span class="fine">(${n1(d.totales.despachado)} m³)</span></h2>
    ${d.despachos.length ? `<div class="tbl-w"><table class="tbl"><thead><tr><th>Fecha</th><th>Producto</th><th class="n">m³</th><th>Observación</th><th></th></tr></thead><tbody>
    ${d.despachos.map(x => `<tr><td>${fd(x.fecha)}</td><td>${esc(x.producto || '—')}</td><td class="n">${n1(x.m3)}</td><td>${esc(x.observacion || '')}</td><td><button class="btn danger sm" data-del="${x.id}">×</button></td></tr>`).join('')}
    </tbody></table></div>` : '<p class="muted">Sin despachos.</p>'}</section>`;
  $('#dSave').onclick = async () => {
    busy(true, 'Guardando…');
    try { await call('adminRegistrarDespacho', SES, S.obraId, { fecha: $('#dF').value, m3: $('#dM').value, producto: $('#dP').value, observacion: $('#dO').value }); await refresh(); tabDesp(); toast('Despacho registrado', 'ok'); }
    catch (e) { fail(e); } finally { busy(false); }
  };
  $$('[data-del]').forEach(b => b.onclick = async () => {
    if (!confirm('¿Eliminar este despacho?')) return;
    busy(true); try { await call('adminEliminarDespacho', SES, S.obraId, b.dataset.del); await refresh(); tabDesp(); } catch (e) { fail(e); } finally { busy(false); }
  });
}

/* ----- Observaciones ----- */
function tabObs() {
  const d = S.d;
  $('#tab').innerHTML = `<section class="card"><h2>Informar observación o contingencia</h2>
    <p class="muted">El cliente la verá en su portal. Usa un lenguaje colaborativo.</p>
    <div class="grid2"><label>Tipo<select class="in" id="oT">${d.tiposObs.map(t => `<option>${t}</option>`).join('')}</select></label>
    <label>Fecha<input class="in" type="date" id="oF" value="${hoyISO()}"></label></div>
    <label style="margin-top:10px">Texto *<textarea class="in" id="oX" rows="3" maxlength="600" placeholder="Ej.: Mantención programada en planta el jueves; la jornada AM tendrá capacidad reducida."></textarea></label>
    <div class="actions"><button class="btn" id="oSave">Publicar</button></div></section>
    <section class="card"><h2>Publicadas</h2>${d.observaciones.length ? d.observaciones.map(o => `<div class="item row" style="justify-content:space-between">
      <div><span class="tag">${esc(o.tipo)}</span> <span class="fine">${fd(o.fecha)}</span><div>${esc(o.texto)}</div></div>
      <button class="btn danger sm" data-del="${o.id}">×</button></div>`).join('') : '<p class="muted">Sin observaciones.</p>'}</section>`;
  $('#oSave').onclick = async () => {
    busy(true); try { await call('adminAgregarObservacion', SES, S.obraId, { tipo: $('#oT').value, fecha: $('#oF').value, texto: $('#oX').value }); await refresh(); tabObs(); toast('Publicada', 'ok'); }
    catch (e) { fail(e); } finally { busy(false); }
  };
  $$('[data-del]').forEach(b => b.onclick = async () => {
    if (!confirm('¿Eliminar esta observación?')) return;
    busy(true); try { await call('adminEliminarObservacion', SES, S.obraId, b.dataset.del); await refresh(); tabObs(); } catch (e) { fail(e); } finally { busy(false); }
  });
}

/* ----- Acceso del cliente (código + contraseña) ----- */
function urlObra(o) { return S.d.appUrl ? S.d.appUrl + '?obra=' + o.codigo : ''; }
function mensajeAcceso(o, clave) {
  return `Hola, te comparto el acceso a Melón Conecta para la obra ${o.nombre}.\n\n` +
    `Ingresa aquí: ${urlObra(o)}\nCódigo de obra: ${o.codigo}\nContraseña: ${clave}\n\n` +
    `Podrás ver tus OC y saldos, y actualizar tu planificación desde el celular o computador.`;
}

function mostrarCredenciales(o, clave, nueva) {
  const msg = mensajeAcceso(o, clave);
  modal(`<h2>${nueva ? 'Obra creada: accesos del cliente' : 'Nueva contraseña del cliente'}</h2>
    <p class="muted">Copia estos datos ahora: por seguridad, la contraseña <b>no se vuelve a mostrar</b>. Si se pierde, genera una nueva.</p>
    <div class="cred">Dirección: <a href="${esc(urlObra(o))}" target="_blank">${esc(urlObra(o) || '(publica la aplicación primero)')}</a><br>
      Código de obra: <code>${esc(o.codigo)}</code><br>Contraseña: <code>${esc(clave)}</code></div>
    <div class="actions" style="justify-content:flex-start">
      <button class="btn" id="cMsg">Copiar mensaje para el cliente</button>
      <a class="btn ghost" target="_blank" href="https://wa.me/?text=${encodeURIComponent(msg)}">WhatsApp</a>
      <a class="btn ghost" target="_blank" href="mailto:?subject=${encodeURIComponent('Acceso Melón Conecta – ' + o.nombre)}&body=${encodeURIComponent(msg)}">Correo</a></div>
    <div class="actions"><button class="btn ghost" onclick="closeModal()">Listo</button></div>`);
  $('#cMsg').onclick = () => copiarTexto(msg);
}

function tabAcceso() {
  const o = S.d.obra, activo = o.accesoActivo === 'SI';
  $('#tab').innerHTML = `<section class="card"><h2>Acceso del cliente</h2>
    <p>Estado: ${activo ? '<span class="pill ok">Activo</span>' : '<span class="pill off">Desactivado</span>'}</p>
    <p class="muted">El cliente entra desde su celular o computador con la dirección, el código de obra y su contraseña. No instala nada ni crea cuentas, y solo ve esta obra.</p>
    <div class="cred">Dirección: <a href="${esc(urlObra(o))}" target="_blank">${esc(urlObra(o))}</a><br>
      Código de obra: <code>${esc(o.codigo)}</code><br>Contraseña: <span class="muted">guardada cifrada (no visible)</span></div>
    <h3 style="margin-top:18px">Contraseña</h3>
    <div class="row"><button class="btn" id="genPass">Generar nueva contraseña</button></div>
    <div class="row" style="margin-top:10px"><input class="in" id="ownPass" placeholder="O escribe una contraseña (mín. 8 caracteres)" style="flex:1;min-width:220px"><button class="btn ghost" id="setPass">Guardar esta contraseña</button></div>
    <p class="fine">Al cambiar la contraseña, el cliente deberá ingresar con la nueva y se cierran las sesiones abiertas.</p>
    <hr style="border:0;border-top:1px solid var(--line);margin:18px 0">
    <button class="btn ${activo ? 'danger' : ''}" id="tog">${activo ? 'Desactivar acceso' : 'Activar acceso'}</button></section>`;
  $('#genPass').onclick = () => cambiarClave('');
  $('#setPass').onclick = () => cambiarClave($('#ownPass').value);
  $('#tog').onclick = async () => {
    if (activo && !confirm('¿Desactivar el acceso del cliente? No podrá ingresar hasta que lo actives.')) return;
    busy(true); try { await call('adminAcceso', SES, S.obraId, activo ? 'desactivar' : 'activar'); await refresh(); tabAcceso(); toast('Listo', 'ok'); } catch (e) { fail(e); } finally { busy(false); }
  };
}
async function cambiarClave(propia) {
  if (!confirm('¿Cambiar la contraseña del cliente? La anterior dejará de funcionar.')) return;
  busy(true);
  try { const r = await call('adminAcceso', SES, S.obraId, 'clave', propia); await refresh(); tabAcceso(); mostrarCredenciales(S.d.obra, r.clave, false); }
  catch (e) { fail(e); } finally { busy(false); }
}

/* ----- Datos de la obra ----- */
function tabDatos() {
  $('#tab').innerHTML = `<section class="card"><h2>Datos de la obra</h2>${obraForm(S.d.obra)}
    <p class="fine">Al cambiar las fechas se ajustan automáticamente las quincenas de la planificación.</p>
    <div class="actions"><button class="btn" id="oSave">Guardar cambios</button></div></section>`;
  $('#oSave').onclick = async () => {
    busy(true); try { await call('adminActualizarObra', SES, S.obraId, obraVals()); await refresh(); toast('Datos guardados', 'ok'); tabDatos(); } catch (e) { fail(e); } finally { busy(false); }
  };
}

/* ----- Barra de demo ----- */
document.getElementById('btnReiniciarDemo').addEventListener('click', reiniciarDemo);
