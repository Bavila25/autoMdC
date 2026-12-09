/* MdC Studio · Simulador: margen (exacto e instantáneo) y palancas (IPC, tasas, sueldos, FTE, horas…)
 * - Margen, en el navegador: precio_nuevo = precio × (1 − m0 − t) / (1 − m1 − t) por línea de servicio (LS).
 * - Palancas: «Simular» recalcula una copia de los MdC del ámbito con Excel o LibreOffice (el proyecto no cambia);
 *   el margen se sigue simulando al instante encima de ese resultado. «Aplicar al registro» las escribe en los MdC.
 */
'use strict';
const SIM = { ctx: null, margen: null, porLsOn: false, porLs: {}, modalidad: 'T123', anioCode: 'T123', tasaKind: 'hora', indSel: null,
  palancas: [], esc: {}, res: null, resDesc: '', poll: null };
const PCT1 = new Intl.NumberFormat('es-CL', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 2 });
const pctS = v => (v > 0 ? '+' : '') + PCT1.format(v);
const money = v => (v == null || isNaN(v)) ? '—' : (Math.abs(v) >= 1000 ? NF0.format(v) : NF2.format(v));

async function renderSim(reload = true) {
  const box = $('#simView');
  if (reload || !SIM.ctx) {
    box.innerHTML = '<div class="empty" style="padding:20px">Cargando simulador…</div>';
    const [ctx, pal] = await Promise.all([api('/api/sim/contexto'), api('/api/sim/palancas')]);
    SIM.ctx = ctx; SIM.palancas = pal.palancas;
    const ind = SIM.ctx.mdcs.find(m => m.code === 'IND') || SIM.ctx.mdcs.find(m => m.code === 'IND_1') || SIM.ctx.mdcs[0];
    if (SIM.margen == null) SIM.margen = ind.ls[0].margen ?? 0.23;
    if (!SIM.indSel) SIM.indSel = ind.code;
    if (!SIM.ctx.mdcs.find(m => m.code === SIM.anioCode)) SIM.anioCode = SIM.ctx.mdcs[0].code;
    tomarEscenario(pal.escenario);
  }
  box.innerHTML = layoutSim();
  bindSim();
  paintSim();
  if (pal_corriendo()) seguirEscenario();
}
const simM = code => SIM.ctx.mdcs.find(m => m.code === code);
const simBase = m => (SIM.res && SIM.res[m.code]) || m;           // con escenario: los valores recalculados
const pal_corriendo = () => SIM.estadoEsc && SIM.estadoEsc.running;
function margenLS(i) { return (SIM.porLsOn && SIM.porLs[i] != null && SIM.porLs[i] !== '') ? SIM.porLs[i] : SIM.margen; }
function factor(m, i) {
  if (!m.exacto) return 1;
  const l = m.ls[i - 1]; if (!l || l.margen == null) return 1;
  return (1 - l.margen - l.impuesto) / (1 - margenLS(i) - l.impuesto);
}
function lsSim(m) {
  const b = simBase(m);
  return m.ls.map((l, k) => {
    const bl = b.ls[k] || l, f = factor(b, k + 1);
    const s = { hora: bl.hora * f, jornada: bl.jornada * f, mensual: bl.mensual * f, anual: bl.anual * f, total: bl.total * f, mes_fte: bl.mes_fte * f, anios: bl.anios.map(x => x * f) };
    return { ...l, f: l.total ? s.total / l.total : f, s };
  });
}
function totalSim(m, alcance) {
  const ls = lsSim(m), sel = alcance || m.ls.map((_, i) => i + 1);
  return { act: sel.reduce((a, i) => a + (m.ls[i - 1].total || 0), 0), sim: sel.reduce((a, i) => a + (ls[i - 1].s.total || 0), 0) };
}
function rangos(al) {
  if (al.length === 10) return 'todas';
  const out = []; let i = 0;
  while (i < al.length) { let j = i; while (j + 1 < al.length && al[j + 1] === al[j] + 1) j++; out.push(j > i + 1 ? `${al[i]}–${al[j]}` : (j === i + 1 ? `${al[i]},${al[j]}` : `${al[i]}`)); i = j + 1; }
  return 'LS ' + out.join(',');
}
const scenarioCols = () => [...new Set([SIM.indSel, 'T123', 'BLQ', 'B12', 'B13', 'B23'].filter(c => simM(c)))];

/* ---------------------------------------------------------------- palancas */
function valoresTxt(p, k = 0) {
  // valor actual de la palanca en cada MdC: «todos 1.800» o «Indep 1.800 · Bloques 1.760»
  const f = v => v == null ? '—' : p.fmt === 'pct' && typeof v === 'number' ? PCT1.format(v) : fmt(v);
  const grupos = {};
  for (const c of p.mdcs) { const v = (p.valores[c] || [])[k]; const key = f(v); (grupos[key] = grupos[key] || []).push(AL(c)); }
  const ks = Object.keys(grupos);
  return ks.length === 1 ? `todos ${esc(ks[0])}` : ks.map(x => `${esc(grupos[x].join(', '))} <b>${esc(x)}</b>`).join(' · ');
}
function palancaHtml(p) {
  const e = SIM.esc[p.id] || {};
  let control = '';
  if (p.tipo === 'factor') {
    control = `<input class="pin" data-pf="${p.id}" type="text" placeholder="± %" value="${e.pct ?? ''}"> %`;
    if (p.por_ls) {
      const ls = new Set(e.ls || []);
      control += `<div class="lschips" title="Sin marcar = todas las LS">${SIM.ctx.ls_nombres.map((n, i) => `<button class="mini${ls.has(i + 1) ? ' on' : ''}" data-pls="${p.id}" data-n="${i + 1}" title="${esc(n)}">LS${i + 1}</button>`).join('')}</div>`;
    }
  } else if (p.tipo === 'valores') {
    control = '<div class="ipcs">' + p.cells.map((c, k) => `<label title="${esc(p.sheet)}!${c}">A${k}<input class="pin" data-pv="${p.id}" data-k="${k}" type="text" placeholder="${esc(p.fmt === 'pct' ? PCT1.format((p.valores[p.mdcs[0]] || [])[k] || 0) : '')}" value="${(e.valores || [])[k] != null ? NF2.format(e.valores[k] * (p.fmt === 'pct' ? 100 : 1)) : ''}"></label>`).join('') + '</div>';
  } else if (p.tipo === 'opcion') {
    control = `<select class="sel" data-po="${p.id}"><option value="">sin cambio</option>${p.opciones.map(o => `<option ${e.valor === o ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select>`;
  } else {
    control = `<input class="pin" data-pn="${p.id}" type="text" placeholder="nuevo valor" value="${e.valor != null ? esc(String(e.valor).replace('.', ',')) : ''}">`;
  }
  const actual = p.tipo === 'factor' ? '<span class="hint">sobre el valor de cada celda</span>'
    : p.tipo === 'valores' ? p.cells.map((_, k) => `A${k}: ${valoresTxt(p, k)}`).join('<br>') : valoresTxt(p);
  return `<tr><td class="lab"><b>${esc(p.label)}</b><small>${esc(p.nota || '')}</small></td><td class="lab" style="text-align:left">${actual}</td><td style="text-align:left">${control}</td></tr>`;
}
function escenarioActivo() {
  const out = {};
  for (const [k, v] of Object.entries(SIM.esc)) {
    if (v.pct != null && v.pct !== '' && Number(v.pct) !== 0) out[k] = v;
    else if (v.valores && v.valores.some(x => x != null)) out[k] = v;
    else if (v.valor != null && v.valor !== '') out[k] = v;
  }
  return out;
}
function tomarEscenario(e) {
  SIM.estadoEsc = e;
  if (e && e.resultado && !e.running) {
    SIM.res = Object.fromEntries(e.resultado.mdcs.map(m => [m.code, m]));
    SIM.resDesc = e.resultado.descripcion;
    if (!Object.keys(SIM.esc).length) SIM.esc = JSON.parse(JSON.stringify(e.resultado.escenario.palancas || {}));
  }
}
function estadoEscHtml() {
  const e = SIM.estadoEsc;
  if (e && e.running) {
    const it = Object.entries(e.items || {}).map(([c, x]) => `${AL(c)} ${{ espera: '·', calculando: '⟳', leyendo: '⇣', listo: '✓', error: '✗' }[x.estado] || ''}`).join(' · ');
    return `<div class="tarea run">⟳ <b>${esc(e.msg)}</b>${e.pct != null ? ` · ${Math.round(e.pct)}%` : ''}${e.eta ? ` · faltan ≈ ${durTxt(e.eta)}` : ''}<br><span class="hint">${esc(it)}</span></div>`;
  }
  if (e && e.error) return `<div class="tarea err">⚠ ${esc(e.error)}</div>`;
  if (SIM.res) return `<div class="tarea ok">✓ Escenario simulado: <b>${esc(SIM.resDesc || '—')}</b> en ${esc(ALS(Object.keys(SIM.res)))}. Los resultados de abajo lo incluyen. <button class="mini" id="escQuitar">Quitar del resultado</button></div>`;
  return '';
}
function seguirEscenario() {
  clearInterval(SIM.poll);
  SIM.poll = setInterval(async () => {
    let e; try { e = await api('/api/sim/escenario/estado'); } catch (err) { return; }
    SIM.estadoEsc = e;
    if (!e.running) {
      clearInterval(SIM.poll);
      if (e.error) toast('Simulación: ' + e.error, true);
      else { tomarEscenario(e); toast('Escenario simulado: ' + (SIM.resDesc || '')); }
      if (S.view === 'sim') { const b = $('#escEstado'); if (b) { b.innerHTML = estadoEscHtml(); enlazarEstadoEsc(); } paintSim(); botonesEsc(); }
      return;
    }
    const b = $('#escEstado'); if (b) b.innerHTML = estadoEscHtml();
  }, 1500);
}
function enlazarEstadoEsc() {
  const q = $('#escQuitar'); if (q) q.onclick = () => { SIM.res = null; SIM.resDesc = ''; $('#escEstado').innerHTML = ''; paintSim(); };
}
function botonesEsc() {
  const n = Object.keys(escenarioActivo()).length, run = pal_corriendo();
  $('#escSim').disabled = !n || run; $('#escApl').disabled = !n || run;
  $('#escSim').textContent = run ? '⟳ Simulando…' : '▶ Simular';
}

/* ---------------------------------------------------------------- layout */
function layoutSim() {
  const ctx = SIM.ctx;
  const indOpts = ctx.mdcs.filter(m => m.code.startsWith('IND')).map(m => `<option value="${m.code}" ${m.code === SIM.indSel ? 'selected' : ''}>${AL(m.code)} · ${esc(m.name)}</option>`).join('');
  const pend = ctx.mdcs.filter(m => m.pendientes);
  const grupos = [...new Set(SIM.palancas.map(p => p.grupo))];
  return `<div class="pgrid">
  <div class="card span4">
    <h2>Margen <span class="sub">exacto e instantáneo</span></h2>
    <div class="mrg">
      <button class="mini" id="mMinus">−0,5</button>
      <input id="mInput" type="number" step="0.1" min="0" max="80" value="${(SIM.margen * 100).toFixed(2)}"><span class="pc">%</span>
      <button class="mini" id="mPlus">+0,5</button>
      <input id="mRange" type="range" min="0" max="40" step="0.25" value="${SIM.margen * 100}">
    </div>
    <div class="actual">${ctx.mdcs.map(m => `<span class="pill" style="background:${m.color}" title="Margen actual LS1 de ${AL(m.code)}${m.exacto ? '' : ' (modo distinto de MARGEN: no simulable)'}">${AL(m.code)} ${m.ls[0].margen != null ? PCT1.format(m.ls[0].margen) : '?'}${m.exacto ? '' : ' ⚠'}</span>`).join('')}</div>
    <label class="tog" style="margin:8px 0"><input type="checkbox" id="mPorLs" ${SIM.porLsOn ? 'checked' : ''}> Margen distinto por línea de servicio</label>
    <div id="mLsBox" ${SIM.porLsOn ? '' : 'hidden'}>
      <table class="t lsm">${ctx.ls_nombres.map((n, i) => `<tr><td>LS${i + 1} · ${esc(n)}</td><td><input data-ls="${i + 1}" type="number" step="0.1" placeholder="${(SIM.margen * 100).toFixed(1)}" value="${SIM.porLs[i + 1] != null ? (SIM.porLs[i + 1] * 100).toFixed(2) : ''}"> %</td></tr>`).join('')}</table>
      <p class="hint">Vacío = usa el margen global. En el MdC se escribe en DASHBOARD!C9:C18.</p>
    </div>
    <div class="insp-foot">
      <button id="mReset" class="mini">Volver al margen actual</button>
      <button id="mApply" class="primary" title="Registra DASHBOARD!D6 = margen y C9 = =D6 (convención del MdC Mg25) en los MdC marcados en «Editar en»">Aplicar al registro</button>
    </div>
    <p class="hint">Escribe <code>DASHBOARD!D6</code> = margen y <code>C9 = =D6</code>; <code>C10:C18 = =$C$9</code> salvo LS con margen propio. Se aplica a los MdC de «Editar en».</p>
    ${pend.length ? `<p class="warn">⚠ ${esc(ALS(pend.map(m => m.code)))}: cambios del registro sin recalcular. «Actual» son los últimos valores calculados; «Simular» sí los incluye.</p>` : ''}
  </div>
  <div class="card span8">
    <h2>Palancas <span class="sub">IPC, tasas, sueldos, FTE, horas… · «Simular» recalcula una copia de los MdC de «Editar en» (el proyecto no cambia)</span></h2>
    <div class="scroll" style="max-height:420px"><table class="t palancas"><tr><th style="text-align:left">Palanca</th><th style="text-align:left">Hoy</th><th style="text-align:left">Cambio</th></tr>
      ${grupos.map(g => SIM.palancas.filter(p => p.grupo === g).map(palancaHtml).join('')).join('')}</table></div>
    <div class="acc"><span class="hint">Se aplica a: <b id="escAmbito">${esc(ALS([...S.scope]))}</b></span><span style="flex:1"></span>
      <button class="mini" id="escLimpiar">Limpiar</button>
      <button id="escSim" class="primary" title="Recalcula con Excel una copia de cada MdC de «Editar en» con estas palancas (≈ 1-4 min por MdC, dos a la vez)">▶ Simular</button>
      <button id="escApl" title="Escribe estas palancas en los MdC de «Editar en» (queda en el Registro y se puede deshacer)">Aplicar al registro</button></div>
    <div id="escEstado">${estadoEscHtml()}</div>
  </div>
  <div class="card span12">
    <h2>Resultado <span class="sub">precio total del contrato (5 años, PEN, sin IGV) · actual → simulado (margen${SIM.res ? ' + palancas' : ''})</span></h2>
    <div id="kpis" class="kpis"></div>
    <div class="scroll" style="max-height:260px"><table class="t" id="tTotales"></table></div>
  </div>
  <div class="card span12">
    <h2>Resumen integrado por línea de servicio <span class="sub">misma lógica que la hoja «Resumen» del MdC: cada escenario solo cotiza sus LS · Independiente:
      <select id="indSel">${indOpts}</select></span></h2>
    <div class="scroll"><table class="t" id="tResumen"></table></div>
  </div>
  <div class="card span12">
    <h2>Anexo 7 · fee por año y deflactores <span class="sub">fee A1…A5 simulados; el margen no cambia los deflactores, las palancas sí pueden</span></h2>
    <div class="mtabs" id="modTabs">${ctx.modalidades.map(m => `<button data-mod="${m.id}" class="${m.id === SIM.modalidad ? 'on' : ''}">${esc(m.titulo)}</button>`).join('')}</div>
    <div class="scroll" style="max-height:560px"><table class="t" id="tAnexo"></table></div>
  </div>
  <div class="card span7">
    <h2>Precio por año y variación <span class="sub">INCOMES DETAIL · % = cambio vs año anterior ·
      <select id="anioSel">${ctx.mdcs.map(m => `<option value="${m.code}" ${m.code === SIM.anioCode ? 'selected' : ''}>${AL(m.code)}</option>`).join('')}</select></span></h2>
    <div class="scroll"><table class="t" id="tAnios"></table></div>
  </div>
  <div class="card span5">
    <h2>Tasa por línea de servicio <span class="sub">PRICING D16:K25 ·
      <select id="tasaSel"><option value="hora">Precio hora</option><option value="jornada">Precio jornada</option><option value="mes_fte">Precio mes/FTE</option><option value="mensual">Precio mensual</option></select></span></h2>
    <div class="scroll"><table class="t" id="tTasa"></table></div>
  </div>
  </div>`;
}

function bindSim() {
  const setM = v => { SIM.margen = Math.max(0, Math.min(0.8, v)); $('#mInput').value = (SIM.margen * 100).toFixed(2); $('#mRange').value = SIM.margen * 100; paintSim(); };
  $('#mInput').oninput = e => { const v = parseFloat(String(e.target.value).replace(',', '.')); if (!isNaN(v)) { SIM.margen = v / 100; $('#mRange').value = v; paintSim(); } };
  $('#mRange').oninput = e => setM(parseFloat(e.target.value) / 100);
  $('#mMinus').onclick = () => setM(SIM.margen - 0.005);
  $('#mPlus').onclick = () => setM(SIM.margen + 0.005);
  $('#mReset').onclick = () => { const m = simM(SIM.indSel); SIM.porLs = {}; SIM.porLsOn = false; $('#mPorLs').checked = false; $('#mLsBox').hidden = true; setM(m.ls[0].margen); };
  $('#mPorLs').onchange = e => { SIM.porLsOn = e.target.checked; $('#mLsBox').hidden = !SIM.porLsOn; paintSim(); };
  document.querySelectorAll('#mLsBox input[data-ls]').forEach(inp => inp.oninput = () => {
    const v = parseFloat(String(inp.value).replace(',', '.'));
    if (isNaN(v)) delete SIM.porLs[inp.dataset.ls]; else SIM.porLs[inp.dataset.ls] = v / 100;
    paintSim();
  });
  $('#indSel').onchange = e => { SIM.indSel = e.target.value; paintSim(); };
  $('#anioSel').onchange = e => { SIM.anioCode = e.target.value; paintSim(); };
  $('#tasaSel').value = SIM.tasaKind;
  $('#tasaSel').onchange = e => { SIM.tasaKind = e.target.value; paintSim(); };
  document.querySelectorAll('#modTabs button').forEach(b => b.onclick = () => {
    SIM.modalidad = b.dataset.mod; document.querySelectorAll('#modTabs button').forEach(x => x.classList.toggle('on', x === b)); paintSim();
  });
  $('#mApply').onclick = async () => {
    const codes = [...S.scope];
    if (!codes.length) return toast('Marque al menos un MdC en «Editar en».', true);
    const porLs = SIM.porLsOn ? SIM.porLs : null;
    if (!confirm(`Aplicar margen ${PCT1.format(SIM.margen)}${porLs && Object.keys(porLs).length ? ' (con márgenes por LS)' : ''} en ${ALS(codes)}?\nQueda en el Registro (se puede deshacer).`)) return;
    try {
      const r = await api('/api/sim/aplicar-margen', { method: 'POST', body: JSON.stringify({ codes, margen: SIM.margen, por_ls: porLs }) });
      toast(r.entrada ? `Margen aplicado en ${codes.length} MdC (${r.entrada.cells.length} celdas)` : 'Sin cambios: ya tenían ese margen');
      await loadEstado();
    } catch (e) { toast(e.message, true); }
  };
  // palancas
  const esc_ = id => (SIM.esc[id] = SIM.esc[id] || {});
  const num = t => { const n = numPegado(t); return n == null ? null : n; };
  document.querySelectorAll('[data-pf]').forEach(i => i.oninput = () => { const n = num(i.value.replace('%', '')); esc_(i.dataset.pf).pct = n; botonesEsc(); });
  document.querySelectorAll('[data-pls]').forEach(b => b.onclick = () => {
    const e = esc_(b.dataset.pls), n = +b.dataset.n, s = new Set(e.ls || []);
    s.has(n) ? s.delete(n) : s.add(n); e.ls = [...s].sort((a, c) => a - c); b.classList.toggle('on', s.has(n));
  });
  document.querySelectorAll('[data-pv]').forEach(i => i.oninput = () => {
    const p = SIM.palancas.find(x => x.id === i.dataset.pv), e = esc_(p.id);
    e.valores = e.valores || p.cells.map(() => null);
    const n = num(i.value.replace('%', ''));
    e.valores[+i.dataset.k] = n == null ? null : (p.fmt === 'pct' ? n / 100 : n);
    botonesEsc();
  });
  document.querySelectorAll('[data-po]').forEach(s => s.onchange = () => { esc_(s.dataset.po).valor = s.value || null; botonesEsc(); });
  document.querySelectorAll('[data-pn]').forEach(i => i.oninput = () => { esc_(i.dataset.pn).valor = num(i.value); botonesEsc(); });
  $('#escLimpiar').onclick = () => { SIM.esc = {}; renderSim(false); };
  const cuerpo = () => ({ codes: [...S.scope], palancas: escenarioActivo() });
  $('#escSim').onclick = async () => {
    const b = cuerpo();
    if (!b.codes.length) return toast('Marque al menos un MdC en «Editar en».', true);
    try { await api('/api/sim/escenario/simular', { method: 'POST', body: JSON.stringify(b) }); }
    catch (e) { return toast(e.message, true); }
    SIM.estadoEsc = { running: true, msg: 'Preparando…', items: {} };
    $('#escEstado').innerHTML = estadoEscHtml(); botonesEsc(); seguirEscenario();
  };
  $('#escApl').onclick = async () => {
    const b = cuerpo();
    if (!b.codes.length) return toast('Marque al menos un MdC en «Editar en».', true);
    if (!confirm(`Aplicar estas palancas en ${ALS(b.codes)}?\nQuedan en el Registro (se pueden deshacer) y los MdC se recalculan si está activo «Recalcular al editar».`)) return;
    try {
      const r = await api('/api/sim/escenario/aplicar', { method: 'POST', body: JSON.stringify(b) });
      toast(r.entrada ? `Aplicado: ${r.entrada.cells.length} celdas en ${ALS([...new Set(r.entrada.cells.map(c => c.code))])}` : 'Sin cambios');
      await loadEstado(); renderSim();
    } catch (e) { toast(e.message, true); }
  };
  enlazarEstadoEsc(); botonesEsc();
}

function paintSim() {
  const ctx = SIM.ctx;
  // KPIs y totales
  const t123 = simM('T123'), ind = simM(SIM.indSel);
  const kp = [];
  if (t123) { const t = totalSim(t123); kp.push(['Integral', t.act, t.sim, t123.color]); }
  if (ind) { const t = totalSim(ind); kp.push([AL(ind.code), t.act, t.sim, ind.color]); }
  const l0 = ind ? ind.ls[0] : null;
  const anyF = l0 && l0.margen != null ? (1 - l0.margen - l0.impuesto) / (1 - SIM.margen - l0.impuesto) : 1;
  $('#kpis').innerHTML = kp.map(([lab, a, s, c]) => `<div class="kpi" style="border-color:${c}"><div class="kl">${lab}</div>
      <div class="kv2">${money(s)}</div><div class="kd ${s - a >= 0 ? 'up' : 'down'}">${pctS(s / a - 1)} · ${s - a >= 0 ? '+' : ''}${money(s - a)} vs ${money(a)}</div></div>`).join('')
    + `<div class="kpi"><div class="kl">Factor del margen sobre precios (${ind ? AL(ind.code) : ''})</div><div class="kv2">×${anyF.toFixed(5)}</div><div class="kd">(1 − m₀ − t) / (1 − m₁ − t)</div></div>`;
  let h = '<tr><th>Escenario</th><th>Alcance (LS)</th><th>Margen actual</th><th>Actual</th><th>Simulado</th><th>Δ PEN</th><th>Δ %</th></tr>';
  for (const m of ctx.mdcs) {
    const al = ctx.alcance[m.code] || m.ls.map((_, i) => i + 1);
    const t = totalSim(m, al);
    h += `<tr><td><span class="pill" style="background:${m.color}">${AL(m.code)}</span> ${esc(m.name)}${m.exacto ? '' : ' ⚠'}${SIM.res && SIM.res[m.code] ? ' <span class="badge azul">palancas</span>' : ''}</td><td>${rangos(al)}</td>
      <td>${m.ls[0].margen != null ? PCT1.format(m.ls[0].margen) : '—'}</td><td>${money(t.act)}</td><td><b>${money(t.sim)}</b></td>
      <td class="${t.sim - t.act >= 0 ? 'up' : 'down'}">${t.sim - t.act >= 0 ? '+' : ''}${money(t.sim - t.act)}</td><td>${pctS(t.sim / t.act - 1)}</td></tr>`;
  }
  $('#tTotales').innerHTML = h;
  // Resumen integrado
  const cols = scenarioCols();
  h = `<tr><th>Línea de servicio</th>${cols.map(c => `<th><span class="sw" style="background:${simM(c).color}"></span>${AL(c)}</th>`).join('')}</tr>`;
  const sums = cols.map(() => [0, 0]);
  ctx.ls_nombres.forEach((n, i) => {
    h += `<tr><td class="lab">LS${i + 1} · ${esc(n)}</td>`;
    cols.forEach((c, j) => {
      const m = simM(c), al = ctx.alcance[c] || [];
      if (!al.includes(i + 1)) { h += '<td class="na">—</td>'; return; }
      const l = lsSim(m)[i]; sums[j][0] += l.total; sums[j][1] += l.s.total;
      h += `<td>${money(l.s.total)}<small>${pctS(l.f - 1)}</small></td>`;
    });
    h += '</tr>';
  });
  h += `<tr class="tot"><td>SOL · total sin IGV</td>${sums.map(([a, s]) => `<td>${money(s)}<small>${pctS(s / a - 1)} · actual ${money(a)}</small></td>`).join('')}</tr>`;
  h += `<tr class="tot"><td>EUR</td>${sums.map(([, s], j) => `<td>${money(s / (simBase(simM(cols[j])).tc || 3.8))}</td>`).join('')}</tr>`;
  $('#tResumen').innerHTML = h;
  // Anexo por modalidad
  const mod = ctx.modalidades.find(x => x.id === SIM.modalidad) || ctx.modalidades[0];
  const owner = simM(mod.id === 'IND' ? SIM.indSel : mod.owner), ob = simBase(owner);
  const lines = mod.ids.map(id => owner.lineas.find(l => l.id === id)).filter(Boolean);
  h = `<tr><th>ID</th><th style="text-align:left">Perfil / concepto</th><th>LS</th><th>Fee A1 actual</th><th>Fee A1 simulado</th><th>Δ</th>
        <th>Fee A2</th><th>Def. A2</th><th>Fee A3</th><th>Def. A3</th><th>Fee A4</th><th>Def. A4</th><th>Fee A5</th><th>Def. A5</th></tr>`;
  for (const l of lines) {
    const bl = ob.lineas.find(x => x.id === l.id) || l, f = factor(ob, bl.ls), fs = bl.fees.map(x => x == null ? null : x * f);
    const d = l.fees[0] ? fs[0] / l.fees[0] - 1 : 0;
    h += `<tr><td>${esc(l.id)}</td><td class="lab">${esc(l.perfil)}<small>${esc(l.servicio)} · ${esc(l.unidad || '')}</small></td><td>LS${l.ls}</td>
      <td>${money(l.fees[0])}</td><td><b>${money(fs[0])}</b></td><td>${pctS(d)}</td>`;
    for (let k = 1; k < 5; k++) {
      const dv = bl.defl[k - 1], cambio = dv != null && l.defl[k - 1] != null && Math.abs(dv - l.defl[k - 1]) > 1e-9;
      h += `<td>${money(fs[k])}</td><td class="pctc${cambio ? ' dv' : ''}" ${cambio ? `title="antes ${PCT1.format(l.defl[k - 1])}"` : ''}>${dv == null ? '—' : PCT1.format(dv)}</td>`;
    }
    h += '</tr>';
  }
  $('#tAnexo').innerHTML = `<caption>Fuente: ${AL(owner.code)} · ${esc(owner.name)}</caption>` + h;
  // Precio por año
  const ma = simM(SIM.anioCode), ls = lsSim(ma), al = ctx.alcance[ma.code] || ma.ls.map((_, i) => i + 1);
  h = `<tr><th>Línea de servicio</th>${[1, 2, 3, 4, 5].map(y => `<th>Año ${y}</th>`).join('')}<th>Total</th></tr>`;
  const tot = [0, 0, 0, 0, 0];
  ls.forEach((l, i) => {
    if (!al.includes(i + 1)) return;
    h += `<tr><td class="lab">LS${i + 1} · ${esc(ctx.ls_nombres[i])}</td>`;
    l.s.anios.forEach((v, k) => { tot[k] += v || 0; h += `<td>${money(v)}${k ? `<small>${pctS(v / l.s.anios[k - 1] - 1)}</small>` : ''}</td>`; });
    h += `<td>${money(l.s.anios.reduce((a, b) => a + (b || 0), 0))}</td></tr>`;
  });
  h += `<tr class="tot"><td>Total ${AL(ma.code)}</td>${tot.map((v, k) => `<td>${money(v)}${k ? `<small>${pctS(v / tot[k - 1] - 1)}</small>` : ''}</td>`).join('')}<td>${money(tot.reduce((a, b) => a + b, 0))}</td></tr>`;
  $('#tAnios').innerHTML = h;
  // Tasa
  const tk = SIM.tasaKind, all = ctx.mdcs;
  h = `<tr><th>LS</th>${all.map(m => `<th><span class="sw" style="background:${m.color}"></span>${AL(m.code)}</th>`).join('')}</tr>`;
  ctx.ls_nombres.forEach((n, i) => {
    h += `<tr><td class="lab" title="${esc(n)}">LS${i + 1}</td>${all.map(m => { const l = lsSim(m)[i]; return `<td title="actual ${money(l[tk])}">${money(l.s[tk])}</td>`; }).join('')}</tr>`;
  });
  $('#tTasa').innerHTML = h;
}
