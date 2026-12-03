/* MdC Studio · vista Comparar.
   1) Un MdC contra otra versión (subida «para comparar», retirada o del proyecto): contenido y precios.
   2) El Dimensionado de Mesa (.xlsm) contra las filas de Mesa del Dimensionamiento de un MdC, por año. */
'use strict';
const CP = { fuentes: [], dim: null, filtroTema: '' };

function cpOpts(tipo, sel) {
  const grupos = {};
  for (const f of CP.fuentes.filter(x => x.tipo === tipo)) (grupos[f.grupo] = grupos[f.grupo] || []).push(f);
  return Object.entries(grupos).map(([g, fs]) => `<optgroup label="${esc(g)}">${fs.map(f =>
    `<option value="${esc(f.id)}" ${f.id === sel ? 'selected' : ''}>${f.code ? esc(AL(f.code)) + ' · ' : ''}${esc(lnCortoNombre(f.file))}</option>`).join('')}</optgroup>`).join('');
}
const lnCortoNombre = f => String(f || '').replace(/^MdC_DesarrolloServicios_2026_v4\.0-2_BBVA_(\d+)_(Ver\d\.\d)_/, '$2 $1 · ');
const cpPct = v => v == null ? '—' : (v > 0 ? '+' : '') + PCT.format(v);

async function renderComparar() {
  const box = $('#compararView');
  if (!box.innerHTML) box.innerHTML = '<div class="empty">Cargando…</div>';
  let r;
  try { [CP.fuentes, r] = await Promise.all([api('/api/comparar/fuentes').then(x => x.fuentes), resultado('comparar'), libroEstado()]); }
  catch (e) { box.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const mdcs = CP.fuentes.filter(f => f.tipo === 'mdc'), dims = CP.fuentes.filter(f => f.tipo === 'dimensionado');
  const ind = mdcs.find(f => f.code === 'IND' && f.grupo === 'En el proyecto') || mdcs[0];
  const otra = mdcs.find(f => f.grupo !== 'En el proyecto' && (!ind || f.code === ind.code)) || mdcs.find(f => f !== ind);
  const a0 = (r && r.a_id) || (ind && ind.id), b0 = (r && r.b_id) || (otra && otra.id);
  let h = '<div class="pgrid">';
  h += `<div class="card span12"><h2>Comparar dos versiones de un MdC <span class="sub">p. ej. el Indep actual contra uno anterior. Súbalo en Archivos marcando «solo para comparar»: no reemplaza al actual ni entra al libro.</span></h2>
    <div class="form"><label>A (referencia) <select id="cpA" class="sel">${cpOpts('mdc', a0)}</select></label>
      <label>B (comparado) <select id="cpB" class="sel">${cpOpts('mdc', b0)}</select></label>
      <button id="cpGo" class="primary" ${ocupado() || mdcs.length < 2 ? 'disabled' : ''}>Comparar</button></div>
    ${mdcs.length < 2 ? '<p class="hint">Necesita al menos dos MdC. Suba otra versión en Archivos con «solo para comparar».</p>' : ''}
    <div class="tareaslot">${tareaHtml(['comparar'])}</div>`;
  if (r) h += cpResultado(r);
  h += '</div>';
  h += `<div class="card span12"><h2>Dimensionado de Mesa contra el MdC <span class="sub">FTE por año: la calculadora Service Desk frente a las filas de Mesa de Ayuda y Mesa Móvil del Dimensionamiento</span></h2>`;
  if (!dims.length) h += '<p class="hint">Suba el Dimensionado (.xlsm) en Archivos: se reconoce solo y aparece aquí.</p>';
  else h += `<div class="form"><label>Dimensionado <select id="dmD" class="sel">${cpOpts('dimensionado', CP.dim && CP.dim.dimId)}</select></label>
      <label>MdC <select id="dmM" class="sel">${cpOpts('mdc', (CP.dim && CP.dim.mdcId) || (ind && ind.id))}</select></label>
      <button id="dmGo" class="primary">Comparar</button></div><div id="dmRes">${CP.dim ? cpDim(CP.dim) : ''}</div>`;
  h += '</div></div>';
  box.innerHTML = h;
  const go = $('#cpGo'); if (go) go.onclick = () => {
    if ($('#cpA').value === $('#cpB').value) { toast('Elija dos archivos distintos.', true); return; }
    lanzar('/api/comparar/mdc', { a: $('#cpA').value, b: $('#cpB').value }, 'comparar');
  };
  const ft = $('#cpTema'); if (ft) ft.onchange = () => { CP.filtroTema = ft.value; renderComparar(); };
  const dg = $('#dmGo'); if (dg) dg.onclick = async () => {
    dg.disabled = true; dg.textContent = 'Leyendo…';
    try {
      const d = await api('/api/comparar/dimensionado', { method: 'POST', body: JSON.stringify({ dim: $('#dmD').value, mdc: $('#dmM').value }) });
      CP.dim = { ...d, dimId: $('#dmD').value, mdcId: $('#dmM').value };
      $('#dmRes').innerHTML = cpDim(CP.dim);
    } catch (e) { toast(e.message, true); }
    finally { dg.disabled = false; dg.textContent = 'Comparar'; }
  };
}

function cpResultado(r) {
  let h = `<h3>${esc(lnCortoNombre(r.a))} <span class="sub">frente a</span> ${esc(lnCortoNombre(r.b))} · ${fechaCorta(r.fecha)}</h3>`;
  h += `<div class="kpis"><div class="kpi ${r.n_celdas ? '' : 'ok'}"><b>${NF0.format(r.n_celdas)}</b> celdas con contenido distinto</div>
    <div class="kpi ${r.precios.length ? 'bad' : 'ok'}"><b>${r.precios.length}</b> líneas con Fee A1 distinto</div>
    ${r.solo_en.A.length || r.solo_en.B.length ? `<div class="kpi">Hojas solo en A: <b>${r.solo_en.A.length}</b> · solo en B: <b>${r.solo_en.B.length}</b></div>` : ''}</div>`;
  if (r.solo_en.B.length || r.solo_en.A.length) h += `<p class="hint">${r.solo_en.A.length ? `Solo en A: ${esc(r.solo_en.A.join(', '))}. ` : ''}${r.solo_en.B.length ? `Solo en B: ${esc(r.solo_en.B.join(', '))}.` : ''}</p>`;
  h += '<div class="cp2"><div><h3>Totales (valores guardados)</h3><table class="t"><tr><th>Celda</th><th>A</th><th>B</th><th>Δ</th></tr>';
  for (const [k, a, b] of r.totales) h += `<tr><td>${esc(k === 'PRICING!H27' ? 'Precio total contrato (PRICING!H27)' : k === 'DASHBOARD!D20' ? 'Ingresos (DASHBOARD!D20)' : k)}</td><td>${fmt(a)}</td><td>${fmt(b)}</td><td class="${a !== b ? 'dif' : ''}">${typeof a === 'number' && typeof b === 'number' && a ? cpPct(b / a - 1) : '—'}</td></tr>`;
  h += '</table><h3>Qué cambió, por tema</h3><table class="t"><tr><th>Tema</th><th>Celdas</th></tr>';
  for (const [t, n] of r.temas) h += `<tr><td>${esc(t)}</td><td>${NF0.format(n)}</td></tr>`;
  h += '</table></div><div><h3>Fee A1 por línea del Anexo</h3>';
  if (!r.precios.length) h += '<p class="hint">Mismos Fee A1 en las hojas de servicio.</p>';
  else {
    h += '<div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Fila</th><th>ID</th><th style="text-align:left">Perfil</th><th>A</th><th>B</th><th>Δ</th></tr>';
    for (const p of r.precios) h += `<tr><td>${esc(p[0])}</td><td>${p[1]}</td><td>${esc(p[3])}</td><td class="lab" style="text-align:left;white-space:normal">${esc(p[4] ?? '')}</td><td>${fmt(p[5])}</td><td>${fmt(p[6])}</td><td class="dif">${cpPct(p[7])}</td></tr>`;
    h += '</table></div>';
  }
  h += '</div></div>';
  const temas = r.temas.map(t => t[0]);
  const filas = r.filas.filter(f => !CP.filtroTema || f[2] === CP.filtroTema);
  h += `<details ${CP.filtroTema ? 'open' : ''}><summary>Detalle celda a celda (${NF0.format(r.n_celdas)}${r.filas.length < r.n_celdas ? `; se muestran ${NF0.format(r.filas.length)}` : ''})</summary>
    <div class="acc"><select id="cpTema" class="sel"><option value="">Todos los temas</option>${temas.map(t => `<option ${t === CP.filtroTema ? 'selected' : ''}>${esc(t)}</option>`).join('')}</select></div>
    <div class="scroll tall"><table class="t"><tr><th>Hoja</th><th>Celda</th><th>Tema</th><th style="text-align:left">A</th><th style="text-align:left">B</th></tr>`;
  for (const f of filas.slice(0, 800)) h += `<tr><td>${esc(f[0])}</td><td class="mono">${esc(f[1])}</td><td>${esc(f[2])}</td><td style="text-align:left" class="mono">${esc(typeof f[3] === 'number' ? fmt(f[3]) : f[3] ?? '')}</td><td style="text-align:left" class="mono">${esc(typeof f[4] === 'number' ? fmt(f[4]) : f[4] ?? '')}</td></tr>`;
  if (filas.length > 800) h += `<tr><td colspan="5" class="hint">… ${NF0.format(filas.length - 800)} más</td></tr>`;
  h += `</table></div><p class="hint">La hoja por hoja completa: ${r.por_hoja.map(([hh, n]) => `${esc(hh)} ${NF0.format(n)}`).join(' · ')}</p></details>`;
  return h;
}

function cpDim(d) {
  const anios = [1, 2, 3, 4, 5];
  const series = [['Dimensionado (total)', d.tot_dim, 'var(--acc)'], ...Object.entries(d.tot_grupo).map(([g, v], i) => [`MdC · ${g}`, v, i ? '#9ca3af' : '#16a34a'])];
  const mx = Math.max(1, ...series.flatMap(s => s[1]));
  let h = `<h3>${esc(d.dimensionado)} <span class="sub">frente a</span> ${esc(d.code ? AL(d.code) : '')} · ${esc(lnCortoNombre(d.mdc))}</h3>`;
  if (d.aviso_t123) h += '<p class="warn">Integral tiene el corrimiento de columnas en varias filas de Mesa: la curva mensual se lee corrida en esas filas.</p>';
  h += '<div class="dmbars">' + anios.map((a, k) => `<div class="dmyr"><b>Año ${a}</b>${series.map(([n, v, c]) =>
    `<div class="dmrow"><span>${esc(n)}</span><i style="width:${(100 * v[k] / mx).toFixed(1)}%;background:${c}"></i><em>${NF2.format(v[k])}</em></div>`).join('')}</div>`).join('') + '</div>';
  if (d.tot_dim[4] === 0) h += '<p class="warn">El Dimensionado deja el año 5 en 0 FTE (dimensiona 4 años); el MdC sí tiene año 5. Compare los años 1 a 4.</p>';
  h += '<p class="hint">FTE promedio del año. En el MdC: promedio de los 12 meses de la curva (columnas V a CC de Dimensionamiento). En el Dimensionado: hoja «Calculo BAU».</p>';
  const eq = d.equivalencias[0];
  if (eq && eq.fte_dim) h += `<h3>Equivalencia sugerida: ${esc(eq.dim)} ↔ ${esc(eq.mdc)}</h3><table class="t"><tr><th></th>${anios.map(a => `<th>Año ${a}</th>`).join('')}</tr>
    <tr><td>Dimensionado</td>${eq.fte_dim.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr><tr><td>MdC</td>${eq.fte_mdc.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>
    <tr><td>Diferencia (MdC − Dim.)</td>${eq.fte_mdc.map((v, k) => `<td class="${Math.abs(v - eq.fte_dim[k]) > .05 ? 'dif' : ''}">${NF2.format(v - eq.fte_dim[k])}</td>`).join('')}</tr></table>`;
  h += '<div class="cp2"><div><h3>Dimensionado · FTE por rol</h3><div class="scroll"><table class="t"><tr><th style="text-align:left">Rol</th>' + anios.map(a => `<th>A${a}</th>`).join('') + '</tr>';
  for (const r of d.roles) h += `<tr><td style="text-align:left">${esc(r.rol)}</td>${r.fte.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>`;
  h += `<tr><td style="text-align:left"><b>Total</b></td>${d.tot_dim.map(v => `<td><b>${NF2.format(v)}</b></td>`).join('')}</tr></table></div>`;
  const res = Object.entries(d.resumen).filter(([k]) => /FTE|COSTES/i.test(k));
  if (res.length) h += `<h3>Resumen del Dimensionado</h3><div class="scroll"><table class="t"><tr><th style="text-align:left">Concepto</th>${anios.map(a => `<th>A${a}</th>`).join('')}<th>Total/prom.</th></tr>${res.map(([k, v]) => `<tr><td style="text-align:left">${esc(k)}</td>${v.map(x => `<td>${x == null ? '' : fmt(x)}</td>`).join('')}</tr>`).join('')}</table></div>`;
  h += '</div><div><h3>MdC · filas de Mesa (Dimensionamiento 3-24)</h3><div class="scroll"><table class="t"><tr><th>Fila</th><th style="text-align:left">Servicio</th><th style="text-align:left">Perfil</th><th>Tipo</th>' + anios.map(a => `<th>A${a}</th>`).join('') + '</tr>';
  for (const f of d.filas_mdc) if (f.anios.some(v => v)) h += `<tr><td>${irA(d.code || '', 'Dimensionamiento', 'F' + f.fila)}</td><td style="text-align:left">${esc(f.servicio ?? '')}</td><td style="text-align:left">${esc(f.perfil ?? '')}</td><td>${esc(f.tipo ?? '')}</td>${f.anios.map(v => `<td>${NF2.format(v)}</td>`).join('')}</tr>`;
  for (const [g, v] of Object.entries(d.tot_grupo)) h += `<tr><td></td><td colspan="3" style="text-align:left"><b>Total ${esc(g)}</b></td>${v.map(x => `<td><b>${NF2.format(x)}</b></td>`).join('')}</tr>`;
  h += '</table></div></div></div>';
  setTimeout(() => enlazarIr($('#dmRes') || document), 0);
  return h;
}
