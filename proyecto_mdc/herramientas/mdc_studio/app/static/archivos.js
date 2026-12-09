/* MdC Studio · vista Archivos: el usuario decide qué xlsx entran al espacio de trabajo.
   Los archivos quedan en workspace/originales (solo en su equipo, fuera de git).
   Reemplazar o retirar no borra: el anterior se mueve a originales/_retirados/<fecha>/.
   «Eliminar» y «Vaciar retirados» sí borran para siempre (con confirmación). */
'use strict';

const KB = n => n >= 1 << 20 ? NF2.format(n / (1 << 20)) + ' MB' : NF0.format(n / 1024) + ' KB';
const TIPO = { mdc: 'MdC', anexo: 'Anexo 7', dimensionado: 'Dimensionado', otro: 'Apoyo', ilegible: 'Ilegible' };

async function renderArchivos() {
  const box = $('#archivosView');
  let d;
  try { d = await api('/api/archivos'); }
  catch (e) { box.innerHTML = `<div class="empty">${esc(e.message)}</div>`; return; }
  const faltan = d.escenarios.filter(e => !e.files.length).map(e => e.code);
  let h = '<div class="pgrid">';

  h += `<div class="card span12"><h2>Subir archivos <span class="sub">MdC (.xlsx), Anexo 7 y libros de apoyo (.xlsm). Quedan solo en este equipo: <code>${esc(d.carpeta)}</code></span></h2>
    <div id="drop" class="drop">Arrastre aquí los xlsx o <button id="pick" class="primary">Elegir archivos…</button>
      <input id="fileIn" type="file" multiple accept=".xlsx,.xlsm" hidden>
      <div class="hint" style="margin-top:8px">El escenario se reconoce por el nombre (Independiente, Bloques, EndUserCanales, EnduserInfra, CanalesInfra, Integra).
      Si ya hay un archivo del mismo escenario o un Anexo, el anterior se mueve a <code>_retirados/</code>; no se borra nada.</div>
      <label class="tog" style="justify-content:center;margin-top:8px" title="Para un Independiente anterior u otra versión: queda en originales/_comparar y se compara en la vista Comparar">
        <input type="checkbox" id="upComparar"> Subir <b>solo para comparar</b> (no reemplaza al actual ni entra al libro)</label>
      <div id="upMsg" class="hint"></div></div></div>`;

  h += `<div class="card span12"><h2>Libro de 6 MdC + Anexo ${d.completo ? '<span class="badge anexo">completo</span>'
    : `<span class="badge" style="background:#fef2f2;color:#b91c1c">faltan: ${esc([...faltan, ...(d.anexos.length ? [] : ['Anexo 7'])].join(', '))}</span>`}</h2><div class="esc">`;
  for (const e of d.escenarios) {
    const ok = e.files.length > 0;
    h += `<div class="it ${ok ? 'ok' : 'falta'}"><b>${esc(AL(e.code))}</b> · ${esc(e.name)}
      ${e.files.length > 1 ? '<span class="badge" style="background:#fff3d1;color:#92400e">varios</span>' : ''}
      <div class="f">${ok ? e.files.map(esc).join('<br>') : 'Falta subir este MdC'}</div></div>`;
  }
  h += `<div class="it ${d.anexos.length ? 'ok' : 'falta'}"><b>Anexo 7</b> · plantilla de cotización
    <div class="f">${d.anexos.length ? d.anexos.map(esc).join('<br>') : 'Falta subir el Anexo'}</div></div>`;
  h += '</div></div>';

  h += `<div class="card span12"><h2>En el espacio de trabajo <span class="sub">${d.archivos.length} archivo(s)</span>
    <button class="mini" id="releer" title="Vuelve a leer los MdC, p. ej. después de editarlos y guardarlos en Excel">⟳ Releer archivos</button></h2>`;
  if (!d.archivos.length) h += '<div class="empty">Aún no hay archivos. Súbalos arriba.</div>';
  else {
    h += '<div class="scroll"><table class="t"><tr><th style="text-align:left">Archivo</th><th>Tipo</th><th>Escenario</th><th>Tamaño</th><th>Modificado</th><th>Registro</th><th></th></tr>';
    for (const a of d.archivos) {
      const esc_ = a.code ? `<span class="dot" style="background:${a.color};display:inline-block;width:9px;height:9px;border-radius:50%"></span> ${esc(AL(a.code))}` : esc(a.motivo || '');
      h += `<tr><td style="text-align:left;word-break:break-all">${esc(a.file)}</td>
        <td><span class="badge ${a.tipo}">${TIPO[a.tipo] || a.tipo}</span></td><td>${esc_}</td>
        <td>${KB(a.bytes)}</td><td>${esc(a.modificado.replace('T', ' '))}</td>
        <td>${a.registro ? `${a.registro} celda(s)` : ''}</td>
        <td style="white-space:nowrap"><button class="mini" data-ret="${esc(a.file)}" data-reg="${a.registro || 0}" title="Lo saca del libro y lo guarda en _retirados (se puede recuperar)">Retirar</button>
          <button class="mini peligro" data-del="${esc(a.file)}" data-donde="" data-reg="${a.registro || 0}" data-fuerte="${a.tipo === 'mdc' || a.tipo === 'anexo' ? 1 : ''}" title="Lo borra para siempre del equipo">Eliminar</button></td></tr>`;
    }
    h += '</table></div>';
  }
  h += '</div>';

  if ((d.comparar || []).length) {
    h += `<div class="card span12"><h2>Para comparar <span class="sub">${d.comparar.length} archivo(s) en originales/_comparar · no entran al libro</span></h2><div class="scroll"><table class="t">
      <tr><th style="text-align:left">Archivo</th><th>Tipo</th><th>Escenario</th><th>Tamaño</th><th>Modificado</th><th></th></tr>`;
    for (const a of d.comparar) h += `<tr><td style="text-align:left;word-break:break-all">${esc(a.file)}</td><td><span class="badge ${a.tipo}">${TIPO[a.tipo] || a.tipo}</span></td>
      <td>${a.escenario ? esc(AL(a.escenario)) : ''}</td><td>${KB(a.bytes)}</td><td>${esc(a.modificado.replace('T', ' '))}</td>
      <td><button class="mini" onclick="setView('comparar')">Comparar</button> <button class="mini" data-retc="${esc(a.file)}">Retirar</button>
      <button class="mini peligro" data-del="${esc(a.file)}" data-donde="comparar" title="Lo borra para siempre del equipo">Eliminar</button></td></tr>`;
    h += '</table></div></div>';
  }
  if (d.retirados.length) {
    const t = d.retirados_total || { archivos: d.retirados.length, bytes: 0, lotes: 0 };
    h += `<div class="card span12"><h2>Retirados <span class="sub">${t.archivos} archivo(s) · ${KB(t.bytes)} en originales/_retirados (respaldos de lo reemplazado, retirado y del Anexo antes de cada escritura; para recuperar uno, descárguelo y vuelva a subirlo)</span>
      <button class="mini peligro" id="vaciarRet" title="Borra para siempre todos los respaldos de _retirados">Vaciar retirados</button></h2><div class="scroll"><table class="t">
      <tr><th>Lote</th><th style="text-align:left">Archivo</th><th>Tamaño</th><th></th></tr>`;
    for (const r of d.retirados) {
      const ref = `${r.lote}/${r.file}`;
      h += `<tr><td>${esc(r.lote)}</td><td style="text-align:left;word-break:break-all">${esc(r.file)}${r.unica ? ' <span class="badge ambar" title="Ese MdC o Anexo ya no está en el proyecto: esta es su última copia">⚠ única copia</span>' : ''}</td><td>${r.bytes != null ? KB(r.bytes) : ''}</td>
        <td style="white-space:nowrap"><a class="mini" href="/api/archivos/descargar?file=x.xlsx&retirado=${encodeURIComponent(ref)}" download>Descargar</a>
        <button class="mini peligro" data-del="${esc(ref)}" data-donde="retirado" data-fuerte="${r.unica ? 1 : ''}" title="Lo borra para siempre del equipo">Eliminar</button></td></tr>`;
    }
    h += '</table></div>';
    if (t.lotes > 20) h += `<div class="hint">Se muestran los 20 lotes más recientes de ${t.lotes}. «Vaciar retirados» borra todos menos las únicas copias.</div>`;
    h += '</div>';
  }
  box.innerHTML = h + '</div>';

  const drop = $('#drop'), inp = $('#fileIn');
  $('#pick').onclick = () => inp.click();
  inp.onchange = () => subirArchivos([...inp.files], d);
  drop.ondragover = ev => { ev.preventDefault(); drop.classList.add('on'); };
  drop.ondragleave = () => drop.classList.remove('on');
  drop.ondrop = ev => { ev.preventDefault(); drop.classList.remove('on'); subirArchivos([...ev.dataTransfer.files], d); };
  box.querySelectorAll('[data-ret]').forEach(b => b.onclick = () => retirarArchivo(b.dataset.ret, +b.dataset.reg));
  if ($('#releer')) $('#releer').onclick = async () => {
    try { await api('/api/archivos/releer', { method: 'POST' }); toast('Releyendo los MdC…'); location.reload(); } catch (e) { toast(e.message, true); }
  };
  box.querySelectorAll('[data-retc]').forEach(b => b.onclick = async () => {
    if (!confirm(`Retirar «${b.dataset.retc}» de los archivos para comparar? Se mueve a _retirados; no se borra.`)) return;
    try { await api('/api/archivos/retirar', { method: 'POST', body: JSON.stringify({ file: b.dataset.retc, comparar: true }) }); renderArchivos(); }
    catch (e) { toast(e.message, true); }
  });
  box.querySelectorAll('[data-del]').forEach(b => b.onclick = () => eliminarArchivo(b.dataset.del, b.dataset.donde, +(b.dataset.reg || 0), !!b.dataset.fuerte));
  if ($('#vaciarRet')) $('#vaciarRet').onclick = async () => {
    const t = d.retirados_total || {};
    const uni = d.retirados.filter(r => r.unica).length;
    if (!confirm(`¿Borrar para siempre los archivo(s) de _retirados (${t.archivos ?? ''} · ${KB(t.bytes || 0)})?\n\nSon los respaldos de archivos reemplazados o retirados y las copias del Anexo antes de cada cambio. No se pueden recuperar.\nLos MdC y el Anexo actuales no se tocan.`
      + (uni ? `\n\nSe conservan ${uni} archivo(s) que son la última copia de un MdC o Anexo que ya no está en el proyecto («⚠ única copia»).` : ''))) return;
    try { const r = await api('/api/archivos/vaciar-retirados', { method: 'POST' }); toast(`Retirados vaciados: ${r.archivos} archivo(s), ${KB(r.bytes)} liberados` + (r.conservados.length ? ` · ${r.conservados.length} única(s) copia(s) conservada(s)` : '')); renderArchivos(); }
    catch (e) { toast(e.message, true); }
  };
}

/* Eliminar para siempre (donde: '' = espacio de trabajo, 'comparar', 'retirado' con file = '<lote>/<archivo>') */
async function eliminarArchivo(file, donde, registro, fuerte) {
  const nombre = donde === 'retirado' ? file.split('/').slice(1).join('/') : file;
  let aviso = `¿Eliminar para siempre «${nombre}»?\nSe borra del equipo y no se puede recuperar.`;
  if (donde === 'retirado' && fuerte) aviso += '\n\n⚠ Es la ÚLTIMA copia de ese MdC o Anexo: el proyecto ya no lo tiene.';
  if (donde === '') {
    aviso += '\n\nSi solo quiere sacarlo del libro y poder recuperarlo, use «Retirar».';
    if (registro) aviso += `\n\nTiene ${registro} celda(s) en el registro de cambios: quedan guardadas, pero no se verán hasta volver a subir ese MdC.`;
  }
  const confirmar = fuerte ? confirmarEscribiendo(aviso) : (confirm(aviso) ? '' : null);   // sin otra copia: escribir ELIMINAR
  if (confirmar === null) return;
  try {
    const r = await api('/api/archivos/eliminar', { method: 'POST', body: JSON.stringify({ file, donde, confirmar }) });
    toast(`«${r.file}» eliminado (${KB(r.bytes)})`);
    if (r.reindexar) location.reload(); else renderArchivos();
  } catch (e) { toast(e.message, true); }
}

async function subirArchivos(files, d) {
  files = files.filter(f => /\.(xlsx|xlsm)$/i.test(f.name));
  if (!files.length) { toast('Solo se aceptan archivos .xlsx o .xlsm', true); return; }
  let comparar = $('#upComparar') && $('#upComparar').checked;
  const lista = files.map(f => '  · ' + f.name).join('\n');
  let choques = [];
  if (!comparar) {                                // ¿pisaría a un MdC del libro? ofrecer «solo para comparar»
    try {
      const r = await api('/api/archivos/previa', { method: 'POST', body: JSON.stringify({ nombres: files.map(f => f.name) }) });
      choques = r.archivos.filter(x => x.reemplaza.length);
    } catch (e) { choques = []; }
  }
  if (choques.length) {
    const pisa = [...new Set(choques.flatMap(x => x.reemplaza))];
    const conReg = pisa.map(f => d.archivos.find(a => a.file === f)).filter(a => a && a.registro);
    let txt = `Se subirán ${files.length} archivo(s):\n${lista}\n\nYa hay en el libro uno del mismo escenario:\n`
      + pisa.map(f => '  · ' + f).join('\n')
      + '\n\n• Solo para comparar: el actual no cambia; el nuevo queda en originales/_comparar y se revisa en la vista Comparar.'
      + '\n• Reemplazar: el nuevo entra al libro y el actual se mueve a _retirados (se puede recuperar).';
    if (conReg.length) txt += '\n\nOjo: ' + conReg.map(a => `${a.code} tiene ${a.registro} celda(s) en el registro`).join('; ')
      + '; si reemplaza, esos cambios se aplicarán sobre el nuevo.';
    const r = await elegir('¿Comparar o reemplazar?', txt, [
      { valor: null, texto: 'Cancelar' },
      { valor: 'reemplazar', texto: 'Reemplazar el actual' },
      { valor: 'comparar', texto: 'Subir solo para comparar', clase: 'primary' }]);
    if (!r) return;
    comparar = r === 'comparar';
  } else {
    const conRegistro = comparar ? [] : d.archivos.filter(a => a.registro).map(a => a.code);
    let aviso = `Se subirán ${files.length} archivo(s):\n` + lista
      + (comparar ? '\n\nSolo para comparar: quedan en originales/_comparar, no reemplazan a ningún MdC ni entran al libro.'
        : '\n\nSi ya hay uno del mismo escenario, el anterior se mueve a _retirados.');
    if (conRegistro.length) aviso += `\n\nOjo: el registro tiene cambios para ${conRegistro.join(', ')}; si reemplaza esos MdC, los cambios se aplicarán sobre el archivo nuevo.`;
    if (!confirm(aviso)) return;
  }
  const fd = new FormData();
  files.forEach(f => fd.append('files', f, f.name));
  if (comparar) fd.append('comparar', '1');
  const xhr = new XMLHttpRequest();
  const msg = $('#upMsg');
  xhr.upload.onprogress = ev => { if (ev.lengthComputable) msg.textContent = `Subiendo… ${Math.round(100 * ev.loaded / ev.total)}%`; };
  xhr.onload = () => {
    let r = {};
    try { r = JSON.parse(xhr.responseText); } catch (e) { }
    if (xhr.status !== 200) { msg.textContent = ''; toast(r.detail || xhr.statusText, true); return; }
    const rep = r.recibidos.flatMap(x => x.reemplaza);
    toast(`Recibidos ${r.recibidos.length} archivo(s)` + (rep.length ? ` · ${rep.length} movido(s) a _retirados` : ''));
    if (r.reindexar) location.reload(); else renderArchivos();
  };
  xhr.onerror = () => { msg.textContent = ''; toast('No se pudo subir (¿se cerró la app?)', true); };
  xhr.open('POST', '/api/archivos/subir');
  xhr.send(fd);
}

async function retirarArchivo(file, registro) {
  let aviso = `Retirar «${file}» del espacio de trabajo?\nSe mueve a originales/_retirados; no se borra.`;
  if (registro) aviso += `\n\nTiene ${registro} celda(s) en el registro de cambios: quedan guardadas, pero no se verán hasta volver a subir ese MdC.`;
  if (!confirm(aviso)) return;
  try {
    const r = await api('/api/archivos/retirar', { method: 'POST', body: JSON.stringify({ file }) });
    toast(`«${file}» movido a _retirados/${r.lote}`);
    if (r.reindexar) location.reload(); else renderArchivos();
  } catch (e) { toast(e.message, true); }
}
