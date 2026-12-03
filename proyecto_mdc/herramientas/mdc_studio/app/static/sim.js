/* MdC Studio · Simulador de margen y parámetros
 * El margen se simula de forma exacta en el navegador:
 *   precio_nuevo = precio_actual × (1 − m0 − t) / (1 − m1 − t)   (por línea de servicio)
 * Los deflactores no cambian. Horas/costos/FTE se registran y requieren recalcular.
 */
'use strict';
const SIM = { ctx: null, margen: null, porLsOn: false, porLs: {}, modalidad: 'T123', anioCode: 'T123', tasaKind: 'hora', indSel: null };
const PCT1 = new Intl.NumberFormat('es-CL', { style: 'percent', minimumFractionDigits: 1, maximumFractionDigits: 2 });
const pctS = v => (v > 0 ? '+' : '') + PCT1.format(v);
const money = v => (v == null || isNaN(v)) ? '—' : (Math.abs(v) >= 1000 ? NF0.format(v) : NF2.format(v));

async function renderSim(reload = true) {
  const box = $('#simView');
  if (reload || !SIM.ctx) {
    box.innerHTML = '<div class="empty" style="padding:20px">Cargando simulador…</div>';
    SIM.ctx = await api('/api/sim/contexto');
    const ref = simM((SIM.ctx.mdcs.find(m => m.code === 'IND') || SIM.ctx.mdcs.find(m => m.code === 'IND_1') || SIM.ctx.mdcs[0]).code);
    if (SIM.margen == null) SIM.margen = ref.ls[0].margen ?? 0.23;
    if (!SIM.indSel) SIM.indSel = (SIM.ctx.mdcs.find(m => m.code === 'IND') || SIM.ctx.mdcs.find(m => m.code === 'IND_1') || SIM.ctx.mdcs[0]).code;
    if (!SIM.ctx.mdcs.find(m => m.code === SIM.anioCode)) SIM.anioCode = SIM.ctx.mdcs[0].code;
  }
  box.innerHTML = layoutSim();
  bindSim();
  paintSim();
}
const simM = code => SIM.ctx.mdcs.find(m => m.code === code);
function margenLS(i) { return (SIM.porLsOn && SIM.porLs[i] != null && SIM.porLs[i] !== '') ? SIM.porLs[i] : SIM.margen; }
function factor(m, i) {
  if (!m.exacto) return 1;
  const l = m.ls[i - 1]; if (l.margen == null) return 1;
  return (1 - l.margen - l.impuesto) / (1 - margenLS(i) - l.impuesto);
}
function lsSim(m) {
  return m.ls.map((l, k) => {
    const f = factor(m, k + 1);
    return { ...l, f, s: { hora: l.hora * f, jornada: l.jornada * f, mensual: l.mensual * f, anual: l.anual * f, total: l.total * f, mes_fte: l.mes_fte * f, anios: l.anios.map(x => x * f) } };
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
const scenarioCols = () => {
  const cols = [SIM.indSel, 'T123', 'BLQ', 'B12', 'B13', 'B23'].filter(c => simM(c));
  return [...new Set(cols)];
};

function layoutSim() {
  const ctx = SIM.ctx;
  const indOpts = ctx.mdcs.filter(m => m.code.startsWith('IND')).map(m => `<option value="${m.code}" ${m.code === SIM.indSel ? 'selected' : ''}>${AL(m.code)} · ${esc(m.name)}</option>`).join('');
  const pend = ctx.mdcs.filter(m => m.pendientes);
  return `<div class="pgrid">
  <div class="card span5">
    <h2>Margen <span class="sub">simulación exacta e instantánea · aplica a todos los MdC</span></h2>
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
      <button id="mApply" class="primary" title="Registra DASHBOARD!D6 = margen y C9 = =D6 (convención del MdC Mg25) en los MdC marcados en «Editar en»">Registrar en MdC del ámbito</button>
    </div>
    <p class="hint">Registra: <code>DASHBOARD!D6</code> = margen y <code>C9 = =D6</code> (igual que el MdC Mg25); <code>C10:C18 = =$C$9</code> salvo LS con margen propio. Luego «Guardar versión».</p>
    ${pend.length ? `<p class="warn">⚠ ${pend.map(m => m.code).join(', ')} tienen cambios registrados sin recalcular: la simulación parte de los últimos valores calculados.</p>` : ''}
  </div>
  <div class="card span7">
    <h2>Resultado <span class="sub">precio total del contrato (5 años, PEN, sin IGV) · actual → simulado</span></h2>
    <div id="kpis" class="kpis"></div>
    <div class="scroll" style="max-height:260px"><table class="t" id="tTotales"></table></div>
  </div>
  <div class="card span12">
    <h2>Resumen integrado por línea de servicio <span class="sub">misma lógica que la hoja «Resumen» del MdC: cada escenario solo cotiza sus LS · Independiente:
      <select id="indSel">${indOpts}</select></span></h2>
    <div class="scroll"><table class="t" id="tResumen"></table></div>
  </div>
  <div class="card span12">
    <h2>Anexo 7 · fee por año y deflactores <span class="sub">fee A1…A5 simulados; los deflactores (%) no cambian con el margen</span></h2>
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
  <div class="card span12">
    <h2>Parámetros que cambiaron entre versiones del Independiente <span class="sub">se registran en los MdC del ámbito · requieren «Guardar versión» + «Recalcular»</span></h2>
    <div class="scroll"><table class="t" id="tParams"></table></div>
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
    if (!confirm(`Registrar margen ${PCT1.format(SIM.margen)}${porLs && Object.keys(porLs).length ? ' (con márgenes por LS)' : ''} en ${codes.join(', ')}?\nQuedará en el registro de cambios (se puede deshacer). Luego «Guardar versión».`)) return;
    try {
      const r = await api('/api/sim/aplicar-margen', { method: 'POST', body: JSON.stringify({ codes, margen: SIM.margen, por_ls: porLs }) });
      toast(r.entrada ? `Margen registrado en ${codes.length} MdC (${r.entrada.cells.length} celdas)` : 'Sin cambios: ya tenían ese margen');
      await loadEstado(); renderParams();
    } catch (e) { toast(e.message, true); }
  };
}

function paintSim() {
  const ctx = SIM.ctx;
  // KPIs y totales
  const t123 = simM('T123'), ind = simM(SIM.indSel);
  const kp = [];
  if (t123) { const t = totalSim(t123); kp.push(['Integral (T123)', t.act, t.sim, t123.color]); }
  if (ind) { const t = totalSim(ind); kp.push([`Independiente (${ind.code})`, t.act, t.sim, ind.color]); }
  const l0 = ind ? ind.ls[0] : null;
  const anyF = l0 && l0.margen != null ? (1 - l0.margen - l0.impuesto) / (1 - SIM.margen - l0.impuesto) : 1;
  $('#kpis').innerHTML = kp.map(([lab, a, s, c]) => `<div class="kpi" style="border-color:${c}"><div class="kl">${lab}</div>
      <div class="kv2">${money(s)}</div><div class="kd ${s - a >= 0 ? 'up' : 'down'}">${pctS(s / a - 1)} · ${s - a >= 0 ? '+' : ''}${money(s - a)} vs ${money(a)}</div></div>`).join('')
    + `<div class="kpi"><div class="kl">Factor del margen global sobre precios (${ind ? ind.code : ''})</div><div class="kv2">×${anyF.toFixed(5)}</div><div class="kd">(1 − m₀) / (1 − m₁)</div></div>`;
  let h = '<tr><th>Escenario</th><th>Alcance (LS)</th><th>Margen actual</th><th>Actual</th><th>Simulado</th><th>Δ PEN</th><th>Δ %</th></tr>';
  for (const m of ctx.mdcs) {
    const al = ctx.alcance[m.code] || m.ls.map((_, i) => i + 1);
    const t = totalSim(m, al);
    h += `<tr><td><span class="pill" style="background:${m.color}">${AL(m.code)}</span> ${esc(m.name)}${m.exacto ? '' : ' ⚠'}</td><td>${rangos(al)}</td>
      <td>${m.ls[0].margen != null ? PCT1.format(m.ls[0].margen) : '—'}</td><td>${money(t.act)}</td><td><b>${money(t.sim)}</b></td>
      <td class="${t.sim - t.act >= 0 ? 'up' : 'down'}">${t.sim - t.act >= 0 ? '+' : ''}${money(t.sim - t.act)}</td><td>${pctS(t.sim / t.act - 1)}</td></tr>`;
  }
  $('#tTotales').innerHTML = h;
  // Resumen integrado
  const cols = scenarioCols();
  h = `<tr><th>Línea de servicio</th>${cols.map(c => `<th><span class="sw" style="background:${simM(c).color}"></span>${c}</th>`).join('')}</tr>`;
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
  h += `<tr class="tot"><td>EUR</td>${sums.map(([, s], j) => `<td>${money(s / (simM(cols[j]).tc || 3.8))}</td>`).join('')}</tr>`;
  $('#tResumen').innerHTML = h;
  // Anexo por modalidad
  const mod = ctx.modalidades.find(x => x.id === SIM.modalidad) || ctx.modalidades[0];
  const owner = simM(mod.id === 'IND' ? SIM.indSel : mod.owner);
  const lines = mod.ids.map(id => owner.lineas.find(l => l.id === id)).filter(Boolean);
  h = `<tr><th>ID</th><th style="text-align:left">Perfil / concepto</th><th>LS</th><th>Fee A1 actual</th><th>Fee A1 simulado</th><th>Δ</th>
        <th>Fee A2</th><th>Def. A2</th><th>Fee A3</th><th>Def. A3</th><th>Fee A4</th><th>Def. A4</th><th>Fee A5</th><th>Def. A5</th></tr>`;
  for (const l of lines) {
    const f = factor(owner, l.ls), fs = l.fees.map(x => x == null ? null : x * f);
    h += `<tr><td>${esc(l.id)}</td><td class="lab">${esc(l.perfil)}<small>${esc(l.servicio)} · ${esc(l.unidad || '')}</small></td><td>LS${l.ls}</td>
      <td>${money(l.fees[0])}</td><td><b>${money(fs[0])}</b></td><td>${pctS(f - 1)}</td>`;
    for (let k = 1; k < 5; k++) h += `<td>${money(fs[k])}</td><td class="pctc">${l.defl[k - 1] == null ? '—' : PCT1.format(l.defl[k - 1])}</td>`;
    h += '</tr>';
  }
  $('#tAnexo').innerHTML = `<caption>Fuente: ${owner.code} · ${esc(owner.name)}${mod.id === 'T123' ? ' — <b>sus precios arrastran el desfase de columnas del Integral salvo que se haya realineado y recalculado</b>' : ''}</caption>` + h;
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
  h += `<tr class="tot"><td>Total ${ma.code}</td>${tot.map((v, k) => `<td>${money(v)}${k ? `<small>${pctS(v / tot[k - 1] - 1)}</small>` : ''}</td>`).join('')}<td>${money(tot.reduce((a, b) => a + b, 0))}</td></tr>`;
  $('#tAnios').innerHTML = h;
  // Tasa
  const tk = SIM.tasaKind, all = ctx.mdcs;
  h = `<tr><th>LS</th>${all.map(m => `<th><span class="sw" style="background:${m.color}"></span>${AL(m.code)}</th>`).join('')}</tr>`;
  ctx.ls_nombres.forEach((n, i) => {
    h += `<tr><td class="lab" title="${esc(n)}">LS${i + 1}</td>${all.map(m => { const l = lsSim(m)[i]; return `<td title="actual ${money(l[tk])}">${money(l.s[tk])}</td>`; }).join('')}</tr>`;
  });
  $('#tTasa').innerHTML = h;
  renderParams(false);
}

async function renderParams(reload = true) {
  if (reload) { const c = await api('/api/sim/contexto'); SIM.ctx.parametros = c.parametros; SIM.ctx.mdcs.forEach(m => { const n = c.mdcs.find(x => x.code === m.code); if (n) m.pendientes = n.pendientes; }); }
  const ctx = SIM.ctx;
  let h = `<tr><th style="text-align:left">Parámetro</th>${ctx.mdcs.map(m => `<th><span class="sw" style="background:${m.color}"></span>${AL(m.code)}</th>`).join('')}<th>Nuevo valor</th><th></th></tr>`;
  for (const p of ctx.parametros) {
    const vals = ctx.mdcs.map(m => p.valores[m.code]);
    const cnt = {}; vals.filter(Boolean).forEach(v => { const k = String(v.pendiente ?? v.base); cnt[k] = (cnt[k] || 0) + 1; });
    const moda = Object.entries(cnt).sort((a, b) => b[1] - a[1])[0]?.[0];
    h += `<tr><td class="lab"><b>${esc(p.label)}</b><small>${esc(p.nota || '')}</small></td>`;
    for (const v of vals) {
      if (!v) { h += '<td class="na">—</td>'; continue; }
      const shown = v.pendiente != null ? `✎ ${fmt(v.pendiente)}<small>antes ${fmt(v.base)}</small>` : fmt(v.base);
      h += `<td class="${String(v.pendiente ?? v.base) !== moda ? 'dv' : ''}">${shown}</td>`;
    }
    h += `<td><input class="pin" data-p="${p.id}" type="text" placeholder="valor"></td><td><button class="mini" data-pa="${p.id}">Registrar</button></td></tr>`;
  }
  $('#tParams').innerHTML = h;
  document.querySelectorAll('[data-pa]').forEach(b => b.onclick = async () => {
    const inp = document.querySelector(`input[data-p="${b.dataset.pa}"]`);
    const v = parseFloat(String(inp.value).replace(/\./g, '').replace(',', '.'));
    const raw = String(inp.value).trim();
    const val = /^\d+(\.\d+)?$/.test(raw) ? parseFloat(raw) : v;
    if (isNaN(val)) return toast('Ingrese un número.', true);
    const codes = [...S.scope];
    if (!codes.length) return toast('Marque al menos un MdC en «Editar en».', true);
    if (!confirm(`Registrar ${val} en ${codes.join(', ')}? (requiere Guardar versión + Recalcular para ver el efecto)`)) return;
    try {
      const r = await api('/api/sim/aplicar-parametro', { method: 'POST', body: JSON.stringify({ id: b.dataset.pa, codes, valor: val }) });
      toast(r.entrada ? `Registrado: ${r.entrada.cells.length} celdas en ${[...new Set(r.entrada.cells.map(c => c.code))].join(', ')}` : 'Sin cambios');
      await loadEstado(); renderParams();
    } catch (e) { toast(e.message, true); }
  });
}
