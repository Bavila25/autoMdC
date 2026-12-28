/* MdC Studio · Traer fórmulas de otro MdC.
   - Clic derecho en la grilla, o «Traer las fórmulas de este bloque» en Comparar: origen, rango y destinos, con vista previa.
   - Al pegar valores («S/ 126.841,66») que salen de fórmulas de un MdC, la app lo reconoce y ofrece traer las fórmulas.
   El servidor adapta cada fórmula al destino (referencias, hojas y vínculos); aquí no se cambia nada sin confirmar. */
'use strict';
const TR = { turno: 0, espera: null };

TR.nombre = f => `${f.code ? AL(f.code) + ' · ' : ''}${typeof lnCortoNombre === 'function' ? lnCortoNombre(f.file) : f.file}`;

TR.cerrar = () => { TR.turno++; clearTimeout(TR.espera); $('#traerModal').hidden = true; if (S.view === 'hoja') $('#grid').focus(); };

TR.desdeSeleccion = () => {
  if (S.extra.length) return toast('Para traer fórmulas seleccione una sola zona.', true);
  TR.abrir({ hoja: S.sheet, rango: rangoTexto(), destinos: [...S.scope] });
};

/* o: { origen?, hoja (destino), hojaOrigen?, rango (del origen), celda? (donde empieza en el destino), destinos, aviso?, despues? } */
TR.abrir = async o => {
  let fs;
  try { fs = (await api('/api/traer/fuentes')).fuentes; } catch (e) { return toast(e.message, true); }
  const code = f => f.grupo === 'En el proyecto' ? f.code : null;
  let dest = new Set(o.destinos.filter(c => S.codes.includes(c)));
  // origen sugerido: el Indep; si solo se edita el Indep, el primer otro libro
  const sug = fs.find(f => f.id === o.origen) || fs.find(f => code(f) === 'IND' && !(dest.size === 1 && dest.has('IND')))
    || fs.find(f => !dest.has(code(f))) || fs[0];
  if (!sug) return toast('No hay otro MdC del que traer fórmulas.', true);
  const grupos = {};
  for (const f of fs) (grupos[f.grupo] = grupos[f.grupo] || []).push(f);
  const box = $('#traerBox');
  box.innerHTML = `<h2>Traer fórmulas de otro MdC <span class="sub">a la hoja ${esc(o.hoja)}</span></h2>
    ${o.aviso ? `<p class="hint">${o.aviso}</p>` : ''}
    <div class="tr-form">
      <label>Traer de <select id="trOri" class="sel">${Object.entries(grupos).map(([g, l]) => `<optgroup label="${esc(g)}">${l.map(f =>
        `<option value="${esc(f.id)}"${f === sug ? ' selected' : ''}>${esc(TR.nombre(f))}</option>`).join('')}</optgroup>`).join('')}</select></label>
      <label>Hoja del origen <input type="text" id="trHoja" value="${esc(o.hojaOrigen || o.hoja)}" style="width:190px"></label>
      <label>Rango <input type="text" id="trRango" value="${esc(o.rango)}"></label>
      <label>Desde la celda <input type="text" id="trCelda" value="${esc(o.celda || o.rango.split(':')[0])}" title="Donde empieza en el destino"></label>
    </div>
    <div class="tr-dest"><b>Ponerlas en</b>${S.codes.map(c => `<label class="tog" data-trl="${esc(c)}"><input type="checkbox" data-trd="${esc(c)}"${dest.has(c) ? ' checked' : ''}> ${esc(AL(c))}</label>`).join('')}</div>
    <div class="tr-res" id="trRes"></div>
    <div class="mfoot"><span class="err" id="trErr"></span>${o.pegarValores ? '<button id="trValores">Pegar los valores</button>' : ''}<button id="trNo">Cancelar</button>
      <button class="primary" id="trOk" disabled>Traer fórmulas</button></div>`;
  $('#traerModal').hidden = false;
  $('#trNo').onclick = TR.cerrar;
  $('#traerModal').onclick = e => { if (e.target.id === 'traerModal') TR.cerrar(); };
  $('#traerModal').onkeydown = e => { if (e.key === 'Escape') { e.stopPropagation(); TR.cerrar(); } };
  if (o.pegarValores) $('#trValores').onclick = () => { TR.cerrar(); o.pegarValores(); };
  const pedido = () => ({ origen: $('#trOri').value, hoja: o.hoja, hoja_origen: $('#trHoja').value.trim(), rango: $('#trRango').value.trim(),
    celda: $('#trCelda').value.trim(), destinos: [...box.querySelectorAll('[data-trd]:checked')].map(x => x.dataset.trd) });
  const ver = async () => {
    const t = ++TR.turno, ok = $('#trOk'), ori = fs.find(f => f.id === $('#trOri').value);
    ok.disabled = true; $('#trErr').textContent = '';
    for (const l of box.querySelectorAll('[data-trl]')) l.classList.toggle('off', l.dataset.trl === code(ori));
    $('#trRes').innerHTML = `<p class="hint">Preparando la vista previa…${code(ori) ? '' : ' La primera vez lee todo el libro (≈ 20 s).'}</p>`;
    try {
      const p = await api('/api/traer/previa', { method: 'POST', body: JSON.stringify(pedido()) });
      if (t !== TR.turno) return;
      $('#trRes').innerHTML = TR.tabla(p);
      ok.disabled = !p.cambios;
      ok.textContent = p.cambios ? `Traer ${p.cambios} fórmula${p.cambios > 1 ? 's' : ''}` : 'Nada que traer';
    } catch (e) { if (t === TR.turno) { $('#trRes').innerHTML = ''; $('#trErr').textContent = e.message; } }
  };
  const luego = () => { $('#trOk').disabled = true; clearTimeout(TR.espera); TR.espera = setTimeout(ver, 450); };
  box.querySelectorAll('select,input[type=checkbox]').forEach(x => x.onchange = ver);
  box.querySelectorAll('input[type=text]').forEach(x => x.oninput = luego);
  $('#trOk').onclick = async () => {
    const ok = $('#trOk'); ok.disabled = true; ok.textContent = 'Aplicando…';
    try {
      const r = await api('/api/traer/aplicar', { method: 'POST', body: JSON.stringify(pedido()) });
      TR.cerrar();
      if (!r.entrada) return toast('Sin cambios: ya tenían esas fórmulas.');
      S.deshacer.push(r.entrada); if (S.deshacer.length > 100) S.deshacer.shift();
      S.rehacer = [];
      const n = r.entrada.cells.length;
      toast(`ƒ ${n} fórmula${n > 1 ? 's' : ''} en ${ALS(new Set(r.entrada.cells.map(c => c.code)))}. El valor final sale al recalcular; Ctrl+Z para deshacer.`);
      if (S.view === 'hoja') await afterEdit(); else await loadEstado();
      if (o.despues) o.despues();
    } catch (e) { $('#trErr').textContent = e.message; ok.textContent = 'Traer fórmulas'; ok.disabled = false; }
  };
  ver();
};

TR.tabla = p => {
  const v = (x, est) => x == null ? (est ? '<span title="Lo calcula Excel al recalcular">al recalcular</span>' : '') : esc(typeof x === 'number' ? fmt(x) : x);
  let h = p.constantes ? `<p class="hint">${p.constantes} celda(s) del rango son datos fijos en el origen: no se traen.</p>` : '';
  for (const d of p.destinos) {
    h += `<h3>${esc(AL(d.code))} <span class="sub">${d.error ? esc(d.error) : `${d.cambios} por traer · ${d.iguales} ya iguales${d.omitidas ? ` · ⚠ ${d.omitidas} no se pueden traer` : ''}`}</span></h3>`;
    const filas = d.filas.filter(x => x.estado !== 'igual');
    if (!filas.length) continue;
    h += `<table class="t tr-t"><tr><th>Celda</th><th>Valor hoy</th><th>Valor estimado</th><th style="text-align:left">Hoy</th><th style="text-align:left">Queda</th><th style="text-align:left">Nota</th></tr>`;
    for (const x of filas.slice(0, 150)) {
      const cambia = typeof x.valor_antes === 'number' && typeof x.valor_despues === 'number' && Math.abs(x.valor_antes - x.valor_despues) > 0.005;
      h += `<tr class="${x.estado === 'omitida' ? 'om' : ''}"><td class="mono">${esc(x.celda)}</td><td>${v(x.valor_antes)}</td>
        <td class="${cambia ? 'dif' : ''}">${x.estado === 'omitida' ? '—' : v(x.valor_despues, true)}</td>
        <td class="f">${esc(x.antes ?? '(vacía)')}</td><td class="f">${x.despues ? esc(x.despues) : 'no se trae'}</td><td class="n">${x.notas.map(esc).join(' · ')}</td></tr>`;
    }
    h += '</table>';
    const n = (d.recortada ? d.cambios + d.omitidas : filas.length) - Math.min(filas.length, 150);
    if (n > 0) h += `<p class="hint">… y ${n} más.</p>`;
  }
  return h;
};

/* ---------------------------------------------------------------- pegar valores que en realidad son fórmulas
   -> true si se abrió la vista previa (el pegado queda en manos de ese diálogo). */
TR.alPegar = async (text, op) => {
  const { interno, bloque } = bloqueDe(text);
  const textos = bloque.map(f => f.map(c => String(c.texto ?? '')));
  const planos = textos.flat();
  if (interno || S.extra.length || planos.some(t => t.startsWith('=')) || planos.filter(t => /\d/.test(t)).length < 4) return false;
  const crudo = leerTSV(text), [r0, , c0] = selRange();
  const b = { filas: crudo, hoja: S.sheet, celda: addrOf(r0, c0), destinos: [...S.scope] };
  const pegarValores = () => pegar(text, { ...op, directo: true });
  const ofrecer = (cs, quien) => TR.abrir({ origen: cs[0].id, hoja: b.hoja, hojaOrigen: cs[0].hoja, rango: cs[0].rango, celda: b.celda,
    destinos: b.destinos.filter(c => !(cs[0].proyecto && c === cs[0].code && cs[0].misma_posicion)), pegarValores: quien,
    aviso: `Lo que pegó son <b>valores</b> de ${esc(AL(cs[0].code) || cs[0].file)}, ${esc(cs[0].hoja)}!${esc(cs[0].rango)}, donde son fórmulas. `
      + (quien ? '¿Traer las fórmulas en su lugar?' : 'Ya se pegaron los valores; puede cambiarlos por sus fórmulas.')
      + (cs.length > 1 ? ` También coinciden: ${cs.slice(1, 4).map(c => esc(`${AL(c.code) || c.file} ${c.hoja}!${c.rango}`)).join(', ')}.` : '') });
  try {                                                  // 1) la misma hoja: rápido, antes de pegar
    const { candidatos } = await api('/api/traer/reconocer', { method: 'POST', body: JSON.stringify(b) });
    if (candidatos.length) { ofrecer(candidatos, pegarValores); return true; }
  } catch (e) { return false; }
  // 2) las demás hojas: se pega sin esperar y, si aparece, se ofrece después
  api('/api/traer/reconocer', { method: 'POST', body: JSON.stringify({ ...b, todas: true }) }).then(({ candidatos }) => {
    if (candidatos.length && S.view === 'hoja' && S.sheet === b.hoja && !document.querySelector('.modal:not([hidden])')) ofrecer(candidatos, null);
  }).catch(() => { });
  return false;
};
