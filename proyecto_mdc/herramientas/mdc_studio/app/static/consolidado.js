/* MdC Studio · Un solo libro y edición rápida.
   - «📚 Un solo libro»: los seis MdC en un Excel (cada escenario con sus pestañas), editarlos juntos y traer los cambios,
     con vista previa. Nada entra al registro sin confirmar.
   - «⚡ Edición rápida»: apaga el recálculo al editar; los cambios se acumulan y se recalcula una sola vez al terminar. */
'use strict';
const CO = { e: null, siguiendo: false, rap: null, forzar: new Set() };
const coPost = (r, b) => api('/api/consolidado/' + r, { method: 'POST', body: JSON.stringify(b || {}) });
const coN = (n, uno, varios) => `${NF0.format(n)} ${n === 1 ? uno : varios}`;
const coFecha = t => t ? new Date(t).toLocaleString('es-PE', { day: '2-digit', month: '2-digit', hour: '2-digit', minute: '2-digit' }) : '';

/* ---------------------------------------------------------------- edición rápida */
CO.pintarRapida = r => {
  CO.rap = r;
  const b = $('#btnRapida'), bar = $('#rapBar'), cb = $('#optAuto');
  if (!b || !bar) return;
  b.disabled = !r.puede;
  if (!r.puede) b.title = 'Este equipo no tiene Excel ni LibreOffice: la app nunca recalcula al editar';
  const on = r.puede && r.activa;
  b.classList.toggle('on', on); b.setAttribute('aria-pressed', on);
  if (cb) cb.checked = r.puede && !r.activa;
  bar.hidden = !on;
  if (!on) { bar.dataset.k = ''; return; }
  const k = JSON.stringify([r.celdas, r.mdc, r.recalculando]);
  if (bar.dataset.k === k) return;                      // no redibujar bajo el mouse
  bar.dataset.k = k;
  bar.innerHTML = `<b>⚡ Edición rápida</b>
    <span class="rap-n" title="${esc(r.mdc.join(', '))}">${r.mdc.length ? `${r.celdas ? coN(r.celdas, 'celda', 'celdas') + ' sin recalcular en ' : 'Por recalcular: '}${r.mdc.length === S.codes.length ? `los ${r.mdc.length} MdC` : esc(r.mdc.join(', '))}. Los totales aún no las incluyen.` : 'Edite las celdas que necesite: no se recalcula en cada cambio.'}</span>
    <span class="rap-sp"></span>
    <button class="mini" data-rap="todos" title="Lo que escriba se aplica a la misma celda de todos los MdC">Editar en todos</button>
    <button class="mini" data-rap="ahora" ${r.mdc.length && !r.recalculando ? '' : 'disabled'} title="Un recálculo con todo lo acumulado, sin salir de la edición rápida">${r.recalculando ? 'Recalculando…' : 'Recalcular ahora'}</button>
    <button class="mini" data-rap="bajar" title="Los MdC por separado, o los seis en un solo libro">⬇ Descargar</button>
    <button class="mini fin" data-rap="fin">${r.mdc.length ? 'Terminar y recalcular' : 'Terminar'}</button>`;
};
CO.rapida = async () => { try { CO.pintarRapida(await api('/api/consolidado/rapida')); } catch (e) { /* proyecto cambiando */ } };
CO.ponerRapida = async activa => {
  try {
    const n = CO.rap && CO.rap.mdc.length;
    await api('/api/auto-recalc', { method: 'POST', body: JSON.stringify({ activo: !activa }) });
    await CO.rapida();
    toast(activa ? 'Edición rápida: los cambios se guardan al instante y se recalculan una sola vez, al terminar.'
      : n ? 'Edición rápida terminada: se recalcula una vez con todos los cambios.' : 'Edición rápida terminada.');
    loadEstado();
  } catch (e) { toast(e.message, true); }
};
$('#btnRapida').onclick = () => CO.ponerRapida(!(CO.rap && CO.rap.activa));
$('#rapBar').onclick = async ev => {
  const a = ev.target.closest('[data-rap]'); if (!a) return;
  if (a.dataset.rap === 'todos') { $('#scopeAll').click(); toast('Lo que escriba se aplica a la misma celda de todos los MdC.'); }
  if (a.dataset.rap === 'bajar') $('#btnDescargar').click();
  if (a.dataset.rap === 'fin') CO.ponerRapida(false);
  if (a.dataset.rap === 'ahora') {
    try { const r = await coPost('recalcular'); if (r.nada) toast('No hay nada por recalcular.'); await loadEstado(); } catch (e) { toast(e.message, true); }
  }
};
{ const base = loadEstado; loadEstado = async () => { const e = await base(); if (e && e.ready) CO.rapida(); return e; }; }
CO.rapida();

/* ---------------------------------------------------------------- un solo libro */
CO.cerrar = () => { $('#consModal').hidden = true; };
$('#btnLibroUnico').onclick = () => CO.abrir();
$('#consModal').addEventListener('click', e => { if (e.target.id === 'consModal') CO.cerrar(); });
$('#consModal').addEventListener('keydown', e => { if (e.key === 'Escape') { e.stopPropagation(); CO.cerrar(); } });

CO.abrir = async () => {
  try { CO.e = await api('/api/consolidado'); } catch (e) { return toast(e.message, true); }
  $('#consModal').hidden = false;
  if (CO.e.tarea.running) { CO.inicio(); return CO.seguir(); }
  if (CO.e.previa) return CO.verPrevia();
  CO.inicio();
};
CO.inicio = () => {
  const e = CO.e, box = $('#consBox');
  const fila = l => `<tr><td class="lab"><b>${esc(l.archivo)}</b><small>Exportado ${coFecha(l.fecha)} · ${NF0.format(l.mb)} MB${l.guardado ? ` · <span class="co-si">guardado en Excel ${coFecha(l.guardado_en)}</span>` : ' · sin editar todavía'}${l.importado ? ` · cambios traídos ${coFecha(l.importado)}` : ''}${l.abierto ? ' · abierto en Excel' : ''}</small></td>
    <td class="co-acc">${e.local ? `<button data-co="abrir" data-f="${esc(l.archivo)}">Abrir en Excel</button>` : ''}<button data-co="bajar" data-f="${esc(l.archivo)}">⬇ Descargar</button>
    <button class="${l.guardado ? 'primary' : ''}" data-co="leer" data-f="${esc(l.archivo)}" title="Lee lo último guardado en Excel y muestra qué cambió">Traer los cambios</button></td></tr>`;
  box.innerHTML = `<h2>Los seis MdC en un solo libro <span class="sub">${esc(e.ronda)}</span></h2>
    ${e.falta.length ? `<p class="warn">Para el libro único hacen falta los seis MdC. Falta: ${esc(e.falta.join(', '))}.</p>` : ''}
    <div class="co-pasos">
      <div><b>1. Exporte</b><span>Un Excel con las pestañas de los seis escenarios, con su formato, y un índice con enlaces. Incluye las ediciones de la app.</span></div>
      <div><b>2. Edite en Excel</b><span>Cada cambio se calcula en segundos. Guarde con Ctrl+G. No inserte filas ni columnas, ni elimine pestañas.</span></div>
      <div><b>3. Traiga los cambios</b><span>Vea qué celdas cambiaron en cada MdC y confirme. Luego descargue los seis por separado.</span></div>
    </div>
    <div id="coProg" hidden></div>
    <div class="acc"><button class="primary" id="coExp" ${e.falta.length ? 'disabled' : ''}>${e.local ? 'Exportar y abrir en Excel' : 'Exportar'}</button>
      ${e.local ? `<button id="coSolo" ${e.falta.length ? 'disabled' : ''}>Solo exportar</button>` : ''}
      <button id="coOtro">Importar consolidado editado…</button><input type="file" id="coFile" accept=".xlsx" hidden></div>
    ${e.libros.length ? `<h3>Libros exportados</h3><div class="scroll" style="max-height:260px"><table class="t">${e.libros.map(fila).join('')}</table></div>
      <p class="hint">Están en ${esc(e.carpeta)}</p>` : ''}
    <div class="mfoot"><span class="err" id="coErr" role="alert"></span><button class="ghost" id="coNo">Cerrar</button></div>`;
  $('#coNo').onclick = CO.cerrar;
  $('#coExp').onclick = () => CO.exportar(e.local);
  if ($('#coSolo')) $('#coSolo').onclick = () => CO.exportar(false);
  $('#coOtro').onclick = () => $('#coFile').click();
  $('#coFile').onchange = async ev => {
    const f = ev.target.files[0]; if (!f) return;
    const fd = new FormData(); fd.append('file', f);
    CO.progreso({ pct: 0, msg: `Subiendo ${f.name}`, que: 'importar' });
    try {
      const r = await fetch('/api/consolidado/subir', { method: 'POST', body: fd });
      if (!r.ok) { let m = r.statusText; try { m = (await r.json()).detail || m; } catch (x) { } throw new Error(m); }
      CO.seguir();
    } catch (x) { CO.fallo(x.message); }
  };
  box.onclick = async ev => {
    const b = ev.target.closest('[data-co]'); if (!b) return;
    const archivo = b.dataset.f;
    try {
      if (b.dataset.co === 'abrir') { await coPost('abrir', { archivo }); toast('Abriendo en Excel. Es un libro grande: tarda entre 1 y 2 minutos.'); }
      if (b.dataset.co === 'bajar') CO.bajar(archivo);
      if (b.dataset.co === 'leer') { await coPost('leer', { archivo }); CO.seguir(); }
    } catch (x) { CO.fallo(x.message); }
  };
};
CO.bajar = archivo => { const a = el('a', { href: '/api/consolidado/archivo?archivo=' + encodeURIComponent(archivo), download: archivo }); document.body.appendChild(a); a.click(); a.remove(); };
CO.fallo = m => { const p = $('#coProg'), x = $('#coErr'); if (p) p.hidden = true; if (x && !$('#consModal').hidden) x.textContent = m; else toast(m, true); };
CO.exportar = async (abrir, bajar) => {
  try { await coPost('exportar', { abrir }); } catch (e) { return CO.fallo(e.message); }
  CO.bajarAlTerminar = !!bajar;
  CO.seguir();
};
CO.progreso = t => {
  const p = $('#coProg'); if (!p) return;
  p.hidden = false;
  if (!p.firstChild) {
    p.innerHTML = '<div class="co-bar"><i></i></div><div class="co-est"><span></span><button class="mini" id="coCancel">Cancelar</button></div>';
    $('#coCancel').onclick = () => coPost('cancelar').catch(() => { });
  }
  p.querySelector('i').style.width = Math.max(2, t.pct) + '%';
  p.querySelector('span').textContent = `${t.que === 'exportar' ? 'Armando el libro' : 'Leyendo los cambios'} · ${Math.round(t.pct)} % · ${t.msg}`;
  document.querySelectorAll('#consBox .acc button, #consBox [data-co=leer]').forEach(b => { b.disabled = true; });
  if ($('#coErr')) $('#coErr').textContent = '';
};
/* Sigue la tarea aunque se cierre el cuadro. */
CO.seguir = async () => {
  if (CO.siguiendo) return;
  CO.siguiendo = true;
  try {
    for (;;) {
      const t = await api('/api/consolidado/tarea');
      if (t.running) { CO.progreso(t); await new Promise(r => setTimeout(r, 700)); continue; }
      const abierto = !$('#consModal').hidden;
      if (t.error || t.cancelado) {
        if (abierto) { CO.e = await api('/api/consolidado'); CO.inicio(); }
        CO.fallo(t.error || 'Cancelado: no quedó ningún archivo.');
      } else if (t.que === 'exportar') {
        const r = t.resultado;
        if (CO.bajarAlTerminar) CO.bajar(r.archivo);
        toast(`📚 ${r.archivo} listo${r.abierto ? ': se está abriendo en Excel (1-2 min)' : ''}`);
        if (abierto) { CO.e = await api('/api/consolidado'); CO.inicio(); CO.hecho(r); }
      } else if (abierto) await CO.verPrevia();
      else toast('Los cambios del libro están leídos: abra «📚 Un solo libro» para revisarlos.');
      CO.bajarAlTerminar = false;
      break;
    }
  } catch (e) { CO.fallo(e.message); } finally { CO.siguiendo = false; }
};
CO.hecho = r => {
  const p = $('#coProg'); p.hidden = false;
  const f = r.escenarios.reduce((a, x) => a + x.formulas, 0);
  p.innerHTML = `<div class="co-ok"><b>✓ ${esc(r.archivo)}</b> · ${coN(r.hojas, 'pestaña', 'pestañas')}, ${NF0.format(f)} fórmulas, ${NF0.format(r.bytes / 1048576)} MB, en ${durTxt(Math.round(r.segundos))}.
    ${r.abierto ? 'Se está abriendo en Excel: tarda entre 1 y 2 minutos.' : ''}
    ${r.avisos.length ? `<details><summary>Lo que conviene saber (${r.avisos.length})</summary><ul>${r.avisos.map(a => `<li>${esc(a)}</li>`).join('')}</ul></details>` : ''}</div>`;
};

/* ---------------------------------------------------------------- vista previa de la importación */
CO.val = v => v === null || v === undefined || v === '' ? '<i>vacía</i>' : `<code>${esc(typeof v === 'number' ? String(v).replace('.', ',') : String(v).slice(0, 160))}</code>`;
CO.verPrevia = async () => {
  let p; try { p = await api('/api/consolidado/previa'); } catch (e) { return CO.fallo(e.message); }
  CO.forzar = new Set();
  const box = $('#consBox'), con = p.escenarios.filter(e => e.cambios || e.conflictos), nom = Object.fromEntries(p.escenarios.map(e => [e.code, e.nombre]));
  const fila = c => `<tr><td class="lab">${esc(c.hoja)}</td><td class="lab"><b>${esc(c.addr)}</b></td><td class="lab">${CO.val(c.antes)}</td><td class="lab">${CO.val(c.despues)}${c.pisa ? '<small class="co-ojo">Reemplaza una fórmula por un valor fijo</small>' : ''}</td></tr>`;
  const bloque = e => {
    const cs = p.cambios.filter(c => c.code === e.code);
    return cs.length ? `<details ${p.total <= 60 ? 'open' : ''}><summary><b>${esc(e.nombre)}</b> · ${coN(e.cambios, 'cambio', 'cambios')} <span class="sub">${esc(e.hojas.slice(0, 4).map(h => `${h.hoja} ${h.n}`).join(' · '))}${e.hojas.length > 4 ? '…' : ''}</span></summary>
      <table class="t"><tr><th>Hoja</th><th class="lab">Celda</th><th class="lab">En la app</th><th class="lab">En el libro</th></tr>${cs.map(fila).join('')}</table>
      ${e.cambios > cs.length ? `<p class="hint">Se muestran ${cs.length} de ${NF0.format(e.cambios)}; se aplican todos.</p>` : ''}</details>` : '';
  };
  box.onclick = null;
  box.innerHTML = `<h2>Cambios del libro <span class="sub">${esc(p.archivo)} · exportado ${coFecha(p.exportado)}</span></h2>
    <p class="hint">Se revisaron ${NF0.format(p.revisadas)} celdas. Nada se aplica hasta que confirme, y después se deshace con Ctrl+Z como una sola edición.</p>
    ${p.avisos.map(a => `<p class="co-ojo">${esc(a)}</p>`).join('')}
    ${con.length ? `<table class="t"><tr><th>Escenario</th><th>Valores</th><th>Fórmulas</th><th>Borradas</th><th>Conflictos</th></tr>${p.escenarios.map(e => `<tr class="${e.cambios || e.conflictos ? '' : 'co-nada'}"><td>${esc(e.nombre)}</td><td>${e.valores}</td><td>${e.formulas}</td><td>${e.blancos}</td><td>${e.conflictos ? `<b class="co-ojo">${e.conflictos}</b>` : 0}</td></tr>`).join('')}</table>`
      : '<p><b>El libro no tiene cambios respecto de la app.</b> Si editó en Excel, guarde el libro y vuelva a traerlos.</p>'}
    <div class="co-lista">
      ${p.n_conflictos ? `<details open class="co-conf"><summary><b>${coN(p.n_conflictos, 'conflicto', 'conflictos')}</b> <span class="sub">${p.n_conflictos === 1 ? "no se aplica" : "no se aplican"}</span></summary><table class="t"><tr><th>Escenario</th><th class="lab">Celda</th><th class="lab">Motivo</th><th class="lab">En la app</th><th class="lab">En el libro</th></tr>
        ${p.conflictos.map(c => `<tr><td class="lab">${esc(nom[c.code])}</td><td class="lab">${esc(c.hoja)}${c.addr ? ' <b>' + esc(c.addr) + '</b>' : ''}</td><td class="lab">${esc(c.motivo)}${c.forzable ? `<label class="tog"><input type="checkbox" data-fz="${c.i}"> Usar el de Excel</label>` : ''}</td><td class="lab">${c.addr ? CO.val(c.antes) : ''}</td><td class="lab">${c.addr ? CO.val(c.despues) : ''}</td></tr>`).join('')}</table></details>` : ''}
      ${p.escenarios.map(bloque).join('')}
    </div>
    <div class="mfoot"><button class="ghost" id="coAtras">Descartar</button><span class="err" id="coErr" role="alert"></span><span style="flex:1"></span>
      ${CO.rap && CO.rap.puede ? `<label class="tog" title="Un solo recálculo, solo de los MdC con cambios"><input type="checkbox" id="coRec" ${CO.rap.activa ? '' : 'checked'}> Recalcular al aplicar</label>` : ''}
      <button class="primary" id="coOk"></button></div>`;
  const boton = () => { const n = p.total + CO.forzar.size; $('#coOk').disabled = !n; $('#coOk').textContent = n ? `Aplicar ${coN(n, 'cambio', 'cambios')}` : 'Nada que aplicar'; };
  boton();
  box.querySelectorAll('[data-fz]').forEach(x => x.onchange = () => { CO.forzar[x.checked ? 'add' : 'delete'](+x.dataset.fz); boton(); });
  $('#coAtras').onclick = async () => { await coPost('descartar').catch(() => { }); CO.abrir(); };
  $('#coOk').onclick = async () => {
    $('#coOk').disabled = true;
    let r; try { r = await coPost('aplicar', { id: p.id, forzar: [...CO.forzar], recalcular: !!($('#coRec') && $('#coRec').checked) }); }
    catch (e) { boton(); $('#coErr').textContent = e.message; return; }
    await refreshAll();
    box.innerHTML = `<h2>Cambios aplicados</h2><div class="co-ok"><b>✓ ${coN(r.entrada.n, 'celda', 'celdas')}</b> en ${esc(r.mdc.join(', '))}. ${r.recalculando ? 'Se está recalculando una vez; puede seguir trabajando.' : 'Quedan sin recalcular hasta que lo pida o descargue.'}</div>
      <p class="hint">En el Registro: «${esc(r.entrada.label)}». Los archivos originales no se tocaron.</p>
      <div class="mfoot"><button class="ghost" id="coFin">Cerrar</button><span style="flex:1"></span><button class="primary" id="coSep">⬇ Descargar los MdC</button></div>`;
    $('#coFin').onclick = CO.cerrar;
    $('#coSep').onclick = () => { CO.cerrar(); $('#btnDescargar').click(); };
  };
};
