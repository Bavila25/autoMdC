/* MdC Studio · pantalla previa: el proyecto, sus archivos y «✨ Crear MdC nuevo» (copia exacta o desde cero).
   Se abre al iniciar (se puede desactivar) y con el botón «📁 Proyecto».
   Rescatada de otra copia de MdC Studio (RESCATE_VISTA_GESTION_PROYECTOS.md) y adaptada a esta versión:
   «Agregar o quitar MdC» activa aquí mismo el modo gestión (subir, reemplazar, retirar, eliminar, vaciar retirados);
   códigos Ver2.0 (IND = Independiente); recálculo con LibreOffice. */
'use strict';
function openUpload() { $('#launch').hidden = true; clearInterval(LN.poll); LN.poll = null; setView('archivos'); }
function download(url) { const a = document.createElement('a'); a.href = url; a.download = ''; document.body.appendChild(a); a.click(); a.remove(); }
const LN = { d: null, cambio: false, poll: null };

function lnPref(v) {
  try {
    if (v !== undefined) localStorage.setItem('mdc_ln_inicio', v ? '1' : '0');
    return localStorage.getItem('mdc_ln_inicio') !== '0';          // por defecto: se muestra al iniciar
  } catch (e) { return true; }
}
const lnMb = v => v == null ? '' : `${String(v).replace('.', ',')} MB`;
const lnFecha = s => s ? s.replace('T', ' ').slice(0, 16) : '';

async function abrirLaunch() {
  $('#launch').hidden = false;
  $('#lnAlIniciar').checked = lnPref();
  await lnCargar();
}
function cerrarLaunch() {
  $('#launch').hidden = true;
  clearInterval(LN.poll); LN.poll = null;
  if (!S.mdcs.length && LN.d && LN.d.proyecto.mdc) LN.cambio = true;   // la página arrancó sin MdC y ahora hay
  if (LN.cambio) {                                       // cambiaron los MdC del proyecto: recargar la vista
    try { sessionStorage.setItem('mdc_ln_skip', '1'); } catch (e) { }   // sin volver a mostrar esta pantalla al recargar
    location.reload(); return;
  }
  $('#grid') && $('#grid').focus();
}
async function lnCargar() {
  try { const [d, catalogo] = await Promise.all([api('/api/proyecto'), api('/api/proyectos')]); LN.d = d; LN.catalogo = catalogo; }
  catch (e) { $('#lnMain').innerHTML = `<div class="warn">⚠ ${esc(e.message)}</div>`; return; }
  lnPintar();
  const p = LN.d.proyecto;
  clearInterval(LN.poll); LN.poll = null;
  if (p.indexando) LN.poll = setInterval(async () => {                  // mientras se leen los MdC, refrescar
    try { const d = await api('/api/proyecto'); LN.d = d; lnPintar(); if (!d.proyecto.indexando) { clearInterval(LN.poll); LN.poll = null; } }
    catch (e) { }
  }, 2500);
}
function lnPintar() {
  const d = LN.d, p = d.proyecto;
  const estado = p.indexando ? '<span class="ln-st lee">⟳ Leyendo los MdC…</span>'
    : p.pendiente ? '<span class="ln-st pen">● Hay archivos sin releer</span>' : !p.mdc ? '<span class="ln-st">Vacío · agregue MdC</span>' : '<span class="ln-st ok">✓ Listo</span>';
  $('#lnLeft').innerHTML = `
    <h3>Proyectos</h3>
    ${(LN.catalogo?.proyectos || []).map(project => `<div class="ln-pwrap"><button type="button" class="ln-p ln-project${project.activo ? ' on' : ''}" data-project-id="${esc(project.id)}" aria-pressed="${project.activo}">
      <span class="ln-pn">📁 ${esc(project.activo ? p.nombre : project.nombre)}</span>
      <span class="ln-pm">${project.activo ? `${p.mdc} MdC · ${p.cambios} cambios en el registro` : `${project.mdc} MdC`}</span>
      <span class="ln-pm">${project.activo ? estado : 'Abrir proyecto'}</span>
    </button>${project.activo || project.id === 'principal' ? '' : `<button type="button" class="ln-pdel" data-del-project="${esc(project.id)}" data-nombre="${esc(project.nombre)}" title="Eliminar el proyecto «${esc(project.nombre)}»" aria-label="Eliminar el proyecto ${esc(project.nombre)}">🗑</button>`}</div>`).join('')}
    <p class="hint">Cada proyecto es una carpeta de trabajo: sus MdC, su registro de cambios, sus versiones y sus Anexo 7.<br>
      Carpeta: <code>${esc(p.carpeta)}</code></p>`;
  // ---- archivero: un cajón por hoja del Anexo 7, una ficha por MdC, detalle a la derecha
  const kpi = (v, t) => `<span class="ln-k"><b>${v}</b> ${t}</span>`;
  const cajones = lnCajones(d);
  if (!LN.sel || !d.archivos.some(a => a.file === LN.sel)) LN.sel = (d.archivos.find(a => a.code === 'IND') || d.archivos[0] || {}).file || null;
  const ficha = a => {
    const o = a.origen || {};
    const ext = (a.file.split('.').pop() || 'xlsx').toUpperCase();
    const marcas = [
      a.cambios ? `<span class="ar-b ed" title="Celdas con cambios en el registro">✎ ${a.cambios}</span>` : '',
      o.tipo === 'creado' ? `<span class="ar-b nu" title="Creado en la app">✨ ${o.modo === 'cero' ? 'desde cero' : 'copia'}</span>` : '',
      a.estado === 'pendiente de leer' ? `<span class="ar-b pe">${esc(a.estado)}</span>` : '',
      o.tipo === 'creado' && o.modo === 'cero' && !o.recalculado ? '<span class="ar-b pe">⚠ sin recalcular</span>' : '',
    ].join('');
    return `<div class="ar-card${a.file === LN.sel ? ' on' : ''}" data-file="${esc(a.file)}" title="${esc(a.file)}">
      <div class="ar-ico" style="background:${esc(a.color || '#94a3b8')}">${esc(ext)}</div>
      <div class="ar-nm">${esc(lnNombre(a))} ${a.code ? `<span class="ln-code">${esc(a.code)}</span>` : ''}</div>
      <div class="ar-fn">${esc(lnCorto(a.file))}</div>
      <div class="ar-mt">${lnMb(a.mb)} · ${esc(lnFecha(a.fecha))}</div>
      ${marcas ? `<div class="ar-bs">${marcas}</div>` : ''}
      ${LN.gestion ? `<div class="ar-bs ar-gacts">${lnBotonesGestion(a)}</div>` : ''}
    </div>`;
  };
  const cajon = c => `<details class="ar-drawer" ${c.abierto || LN.gestion ? 'open' : ''}>
      <summary class="ar-dh"><span class="ar-tab">${esc(c.tab)}</span><b>${esc(c.titulo)}</b><span class="hint">${esc(c.desc)}</span>
        <span class="ar-n">${c.items.length}</span></summary>
      <div class="ar-files">${c.items.length ? c.items.map(ficha).join('') : `<div class="hint ar-vacio">${esc(c.vacio || 'Vacío')}</div>`}
        ${LN.gestion && c.subir ? `<button class="ar-add" data-gsubir="${c.subir === 'comparar' ? 'comparar' : ''}" title="Subir uno o varios xlsx a este cajón">＋ Subir ${c.subir === 'comparar' ? 'para comparar' : 'aquí'}</button>` : ''}</div>
    </details>`;
  const ret = d.retirados.length ? `<details class="ar-drawer ar-ret" ${LN.gestion ? 'open' : ''}>
      <summary class="ar-dh"><span class="ar-tab">🗃</span><b>Retirados de la revisión</b><span class="hint">no se leen ni se editan; para recuperar uno, descárguelo y vuelva a subirlo</span><span class="ar-n">${d.retirados.length}</span></summary>
      ${LN.gestion ? `<div class="ar-retbar"><span class="hint">${d.retirados.length} archivo(s) · ${lnMb(Math.round(d.retirados.reduce((s, r) => s + (+r.mb || 0), 0) * 10) / 10)} · incluye las copias del Anexo que se guardan antes de cada cambio</span>
        <button class="mini peligro" id="lnVaciar" title="Borra para siempre todos los retirados">🗑 Vaciar retirados</button></div>` : ''}
      <div class="ar-files">${d.retirados.map(r => `<div class="ar-card ret" title="${esc(r.file)}"><div class="ar-ico ref">XLSX</div>
        <div class="ar-nm">${esc(lnCorto(r.file))}</div><div class="ar-mt">${lnMb(r.mb)} · ${esc(lnFecha(r.fecha))}</div>
        <div class="ar-mt">retirado el ${esc(r.lote)}</div>${r.unica ? '<div class="ar-bs"><span class="ar-b pe" title="Ese MdC o Anexo ya no está en el proyecto: esta es su última copia">⚠ única copia</span></div>' : ''}<div class="ar-bs"><button class="mini" data-dlr="${esc(r.ruta)}">⬇ Descargar</button>
        <button class="mini peligro" data-gdel="${esc(r.ruta)}" title="Borrar para siempre">🗑 Eliminar</button></div></div>`).join('')}</div></details>` : '';
  const gestion = LN.gestion ? `<div class="ar-gestion" id="lnDrop">
      <div class="ar-gtop"><b>Agregar o quitar archivos</b>
        <span class="hint">Arrastre aquí los xlsx/xlsm o</span> <button class="primary mini" id="lnElegir">Elegir archivos…</button>
        <label class="tog" title="Para un Independiente anterior u otra versión: no reemplaza al actual ni entra al libro"><input type="checkbox" id="lnComparar"> solo para comparar</label>
        <span class="ln-sp"></span><button class="mini" id="lnGestFin">✓ Listo</button></div>
      <div class="hint">El escenario se reconoce por el nombre (Independiente, Bloques, EndUserCanales, EnduserInfra, CanalesInfra, Integra). Si ya hay uno del mismo
        escenario o un Anexo, el anterior pasa a <b>Retirados</b>. En cada ficha: <b>Reemplazar</b>, <b>Retirar</b> (se puede recuperar) o <b>Eliminar</b> (para siempre).</div>
      <div class="hint" id="lnUpMsg"></div>
      <input type="file" id="lnFile" multiple accept=".xlsx,.xlsm" hidden></div>` : '';
  $('#lnMain').innerHTML = `
    <div class="ln-head">
      <input id="lnNombre" class="ln-title" value="${esc(p.nombre)}" title="Nombre del proyecto (clic para cambiarlo)">
      ${estado}
      <span class="ln-sp"></span>
      <button id="lnArchivos" class="mini${LN.gestion ? ' on' : ''}" title="Subir, reemplazar, retirar o eliminar MdC y el Anexo aquí mismo">${LN.gestion ? '✓ Terminar de gestionar' : '📥 Agregar o quitar MdC'}</button>
      <details class="ln-create-menu" id="lnCrearMenu">
        <summary class="ln-create-trigger">✨ Crear <span aria-hidden="true">▾</span></summary>
        <div class="ln-create-options" aria-label="Opciones para crear">
          <button type="button" id="lnCrear"><b>Nuevo MdC</b><small>Crear un escenario dentro de este proyecto</small></button>
          <button type="button" id="lnNuevoProyecto"><b>Nuevo proyecto</b><small>Crear un proyecto con sus propios archivos y cambios</small></button>
        </div>
      </details>
    </div>
    <div class="ln-kpis">${kpi(p.mdc, 'MdC en revisión')}${kpi(p.cambios, `cambios (${p.celdas} celdas)`)}${kpi(p.versiones, 'versiones guardadas')}${kpi(p.anexos, 'Anexo 7 generados')}${p.retirados ? kpi(p.retirados, 'retirados') : ''}</div>
    <div class="ar-layout">
      <div class="ar-cab">${gestion}${cajones.map(cajon).join('')}${ret}
        ${d.archivos.length ? '' : '<p class="hint">No hay MdC: súbalos con «📥 Agregar o quitar MdC».</p>'}</div>
      <aside class="ar-det" id="arDet"></aside>
    </div>`;
  lnDetalle();
  $('#lnMain').querySelectorAll('.ar-card[data-file]').forEach(c => c.onclick = () => {
    LN.sel = c.dataset.file;
    $('#lnMain').querySelectorAll('.ar-card.on').forEach(x => x.classList.remove('on'));
    c.classList.add('on');
    lnDetalle();
  });
  const nom = $('#lnNombre');
  const guardarNombre = async () => {
    const v = nom.value.trim();
    if (!v || v === LN.d.proyecto.nombre) { nom.value = LN.d.proyecto.nombre; return; }
    try { LN.d = await api('/api/proyecto', { method: 'POST', body: JSON.stringify({ nombre: v }) }); toast('Nombre del proyecto guardado'); lnPintar(); }
    catch (e) { toast(e.message, true); }
  };
  nom.onblur = guardarNombre;
  nom.onkeydown = ev => { ev.stopPropagation(); if (ev.key === 'Enter') nom.blur(); if (ev.key === 'Escape') { nom.value = LN.d.proyecto.nombre; nom.blur(); } };
  $('#lnCrear').onclick = () => { $('#lnCrearMenu').open = false; lnCrear(); };
  $('#lnNuevoProyecto').onclick = () => { $('#lnCrearMenu').open = false; lnCrearProyecto(); };
  $('#lnLeft').querySelectorAll('[data-project-id]').forEach(b => b.onclick = () => { if (!b.classList.contains('on')) lnAbrirProyecto(b.dataset.projectId); });
  $('#lnLeft').querySelectorAll('[data-del-project]').forEach(b => b.onclick = () => lnEliminarProyecto(b.dataset.delProject, b.dataset.nombre, b));
  $('#lnArchivos').onclick = () => { LN.gestion = !LN.gestion; lnPintar(); };
  lnGestionEnlazar($('#lnMain'));
  $('#lnMain').querySelectorAll('[data-dlr]').forEach(b => b.onclick = ev => { ev.stopPropagation(); download('/api/archivos/descargar?file=x.xlsx&retirado=' + encodeURIComponent(b.dataset.dlr)); });
}
function lnNombre(a) {
  if (a.comparar && a.escenario) return `${AL(a.escenario)} (para comparar)`;
  return a.label || a.code || ({ anexo: 'Anexo 7', otro: 'Libro de apoyo', dimensionado: 'Dimensionado de Mesa' }[a.tipo]) || 'Sin leer';
}
function lnCorto(f) { return String(f || '').replace(/^MdC_DesarrolloServicios_2026_v4\.0-2_BBVA_\d+_Ver\d\.\d_/, '…'); }

async function lnAbrirProyecto(id) {
  if (LN.abriendo) return;
  LN.abriendo = true;
  S.cambiandoProyecto = true;
  if (typeof inspTimer !== 'undefined') clearTimeout(inspTimer);
  $('#lnLeft').querySelectorAll('[data-project-id]').forEach(b => b.disabled = true);
  try {
    await api('/api/proyectos/abrir', { method: 'POST', body: JSON.stringify({ id }) });
    try { sessionStorage.setItem('mdc_ln_force', '1'); } catch (e) { }
    location.reload();
  } catch (e) { toast(e.message, true); LN.abriendo = false; S.cambiandoProyecto = false; $('#lnLeft').querySelectorAll('[data-project-id]').forEach(b => b.disabled = false); }
}

/* Eliminar un proyecto que no está abierto: borra su carpeta entera (MdC, registro, versiones, Anexos). Sin papelera. */
async function lnEliminarProyecto(id, nombre, boton) {
  const confirmar = confirmarEscribiendo(`¿Eliminar el proyecto «${nombre}»?\n\nSe borran de este PC sus MdC, su registro de cambios, sus versiones guardadas y sus Anexo 7. No se puede deshacer.`);
  if (!confirmar) return;
  if (boton) boton.disabled = true;
  try {
    const r = await api('/api/proyectos/eliminar', { method: 'POST', body: JSON.stringify({ id, confirmar }) });
    const mb = r.bytes_liberados ? ` · ${(r.bytes_liberados / (1 << 20)).toLocaleString('es', { maximumFractionDigits: 0 })} MB liberados` : '';
    toast(`🗑 Proyecto «${r.nombre}» eliminado${mb}`);
    await lnCargar();
  } catch (e) { toast(e.message, true); if (boton) boton.disabled = false; }
}

function lnCrearProyecto() {
  $('#crearBox').innerHTML = `<h2>Nuevo proyecto</h2>
    <p class="hint">Cada proyecto tiene sus propios MdC, registro de cambios, versiones y Anexos 7. Se creará vacío; después puede agregar sus archivos con «Agregar o quitar MdC».</p>
    <form id="crearProyectoForm">
      <div class="savetop"><label>Nombre del proyecto <input id="cpNombre" type="text" maxlength="80" placeholder="p. ej. Propuesta 2028" required></label></div>
      <div class="savetop"><label>Descripción (opcional) <textarea id="cpNota" maxlength="500" rows="3" placeholder="Objetivo o alcance del proyecto"></textarea></label></div>
      <div class="mfoot"><span id="cpErr" class="err" role="alert"></span><button type="button" id="cpCancel">Cancelar</button><button type="submit" id="cpGo" class="primary">Crear proyecto</button></div>
    </form>`;
  $('#crearModal').hidden = false;
  $('#cpNombre').focus();
  $('#cpCancel').onclick = () => { $('#crearModal').hidden = true; };
  $('#crearBox').onkeydown = e => { e.stopPropagation(); if (e.key === 'Escape' && !LN.creandoProyecto) { $('#crearModal').hidden = true; $('#lnCrearMenu summary')?.focus(); } };
  $('#crearProyectoForm').onsubmit = async e => {
    e.preventDefault();
    const nombre = $('#cpNombre').value.trim();
    if (!nombre) { $('#cpErr').textContent = 'Escriba un nombre para el nuevo proyecto.'; $('#cpNombre').focus(); return; }
    if (LN.creandoProyecto) return;
    LN.creandoProyecto = true;
    const b = $('#cpGo'), cancel = $('#cpCancel'); b.disabled = cancel.disabled = true; b.textContent = 'Creando proyecto…'; $('#cpErr').textContent = '';
    let creado;
    try { creado = await api('/api/proyectos', { method: 'POST', body: JSON.stringify({ nombre, nota: $('#cpNota').value.trim() }) }); }
    catch (err) { $('#cpErr').textContent = err.message; return; }
    finally { LN.creandoProyecto = false; b.disabled = cancel.disabled = false; b.textContent = 'Crear proyecto'; }
    $('#crearModal').hidden = true;
    await lnCargar();
    toast('Proyecto creado. Abriendo…');
    await lnAbrirProyecto(creado.proyecto.id);
  };
}

document.addEventListener('click', e => { const menu = $('#lnCrearMenu'); if (menu?.open && !menu.contains(e.target)) menu.open = false; });
document.addEventListener('keydown', e => {
  const menu = $('#lnCrearMenu');
  if (!menu?.open || !menu.contains(document.activeElement)) return;
  if (e.key === 'Escape') { e.preventDefault(); e.stopPropagation(); menu.open = false; menu.querySelector('summary').focus(); }
  if (['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(e.key)) {
    e.preventDefault(); const buttons = [...menu.querySelectorAll('button')], index = buttons.indexOf(document.activeElement);
    buttons[e.key === 'Home' ? 0 : e.key === 'End' ? buttons.length - 1 : (index + (e.key === 'ArrowUp' ? -1 : 1) + buttons.length) % buttons.length].focus();
  }
}, true);
document.addEventListener('focusin', e => { const menu = $('#lnCrearMenu'); if (menu?.open && !menu.contains(e.target)) menu.open = false; });

/* Cajones del archivero: uno por hoja del Anexo 7 + escenarios nuevos + sin leer */
function lnCajones(d) {
  const by = code => d.archivos.filter(a => a.code === code);
  const orden = (a, b) => (a.code || '').localeCompare(b.code || '');
  const nuevos = d.archivos.filter(a => a.code && /^N_/.test(a.code));
  const conocidos = new Set(['IND_1', 'IND', 'BLQ', 'B12', 'B13', 'B23', 'T123']);
  const otros = d.archivos.filter(a => a.tipo === 'mdc' && !a.comparar && (!a.code || (!conocidos.has(a.code) && !/^N_/.test(a.code))));
  const anexos = d.archivos.filter(a => a.tipo === 'anexo' && !a.comparar);
  const apoyo = d.archivos.filter(a => a.tipo === 'otro' && !a.comparar);
  const comparar = d.archivos.filter(a => a.comparar || a.tipo === 'dimensionado');
  const out = [
    { tab: '02', titulo: 'Servicios', desc: 'Indep (maestro): cotiza cada servicio por separado', items: [...by('IND'), ...by('IND_1')], vacio: 'Falta el MdC Independiente' },
    { tab: '03', titulo: 'Bloques', desc: 'M01 End User · M02 Canales · M03 Infraestructura', items: by('BLQ'), vacio: 'Falta el MdC de Bloques' },
    { tab: '04', titulo: 'Combinaciones', desc: 'EU+Can, EU+Inf y Can+Inf: cada uno cotiza sus filas', items: [...by('B12'), ...by('B13'), ...by('B23')], vacio: 'Faltan las combinaciones' },
    { tab: '05', titulo: 'Integral', desc: 'todos los servicios juntos', items: by('T123'), vacio: 'Falta el MdC Integral' },
    { tab: 'A7', titulo: 'Anexo 7', desc: 'plantilla de cotización (salida)', items: anexos, vacio: 'Falta el Anexo 7 base' },
    { tab: '✨', titulo: 'Escenarios nuevos', desc: 'creados en la app; no cotizan una hoja del Anexo', items: nuevos.sort(orden), vacio: 'Use «✨ Crear MdC nuevo» para armar un escenario desde cero o a partir de otro' },
  ];
  if (otros.length) out.push({ tab: '?', titulo: 'Sin escenario', desc: 'archivos que aún no se leen o no se reconocen', items: otros });
  out.push({ tab: '⇄', titulo: 'Para comparar', desc: 'versiones anteriores (p. ej. el Indep anterior) y el Dimensionado de Mesa: no entran al libro', items: comparar,
    vacio: 'Suba en Archivos con «solo para comparar» un Independiente anterior u otra versión; el Dimensionado (.xlsm) se reconoce solo' });
  if (apoyo.length) out.push({ tab: '📎', titulo: 'Libros de apoyo', desc: 'no son MdC ni Anexo (p. ej. dimensionado de Mesa)', items: apoyo });
  out.forEach(c => {
    c.abierto = c.items.length > 0 || c.tab === '✨';
    c.subir = c.tab === '⇄' ? 'comparar' : ['02', '03', '04', '05', 'A7', '📎'].includes(c.tab) ? 'libro' : '';   // «＋ Subir» en modo gestión
  });
  return out;
}

/* Panel de detalle de la ficha elegida */
function lnDetalle() {
  const box = $('#arDet'); if (!box) return;
  const a = LN.d.archivos.find(x => x.file === LN.sel);
  if (!a) { box.innerHTML = '<p class="hint">Elija una ficha del archivero para ver su detalle.</p>'; return; }
  const o = a.origen || {};
  const fila = (k, v) => v ? `<dt>${k}</dt><dd>${v}</dd>` : '';
  box.innerHTML = `
    <div class="ar-dtop"><div class="ar-ico big" style="background:${esc(a.color || '#94a3b8')}">${esc((a.file.split('.').pop() || 'xlsx').toUpperCase())}</div>
      <div><h3>${esc(lnNombre(a))}</h3>${a.code ? `<span class="ln-code">${esc(a.code)}</span>` : ''}</div></div>
    <dl>
      ${fila('Hoja del Anexo', a.hoja_anexo ? esc(a.hoja_anexo) : (a.code ? 'ninguna (escenario nuevo)' : a.tipo === 'anexo' ? 'es el Anexo 7' : ''))}
      ${fila('Archivo', `<span class="ar-full">${esc(a.file)}</span>`)}
      ${fila('Tamaño', lnMb(a.mb))}
      ${fila('Fecha', esc(lnFecha(a.fecha)))}
      ${fila('Estado', esc(a.estado || '') + (a.otro ? ` · ${esc(a.otro)}` : ''))}
      ${fila('Cambios', a.cambios ? `${a.cambios} celdas en el registro` : 'sin cambios')}
      ${fila('Origen', o.tipo === 'creado'
        ? `✨ creado ${o.modo === 'cero' ? '<b>desde cero</b>' : 'como copia exacta'} a partir de <span class="ar-full">${esc(lnCorto(o.base))}</span> · ${esc(lnFecha(o.fecha))}${o.modo === 'cero' && !o.recalculado ? ' · <b>⚠ sin recalcular</b>' : ''}`
        : o.tipo === 'comparar' ? 'subido solo para comparar (originales/_comparar)' : a.tipo === 'mdc' ? 'MdC original del proyecto' : 'subido al proyecto')}
      ${fila('Nota', o.nota ? esc(o.nota) : '')}
    </dl>
    <div class="ar-acts">
      ${a.code ? '<button class="primary mini" id="arCrear">✨ Crear MdC a partir de este</button>' : ''}
      ${a.comparar || a.tipo === 'dimensionado' || a.code ? '<button class="mini" id="arComp">⇄ Comparar</button>' : ''}
      <button class="mini" id="arDl">⬇ Descargar</button>
    </div>
    <div class="ar-acts ar-gacts" style="margin-top:6px">${lnBotonesGestion(a)}</div>`;
  if ($('#arCrear')) $('#arCrear').onclick = () => lnCrear(a.file);
  $('#arDl').onclick = () => download('/api/archivos/descargar?file=' + encodeURIComponent(a.file) + (a.comparar ? '&comparar=1' : ''));
  if ($('#arComp')) $('#arComp').onclick = () => { $('#launch').hidden = true; clearInterval(LN.poll); LN.poll = null; setView('comparar'); };
  lnGestionEnlazar(box);
}

/* ---------------------------------------------------------------- gestionar archivos aquí mismo (sin ir a la vista Archivos) */
function lnBotonesGestion(a) {
  const f = esc(a.file), c = a.comparar ? '1' : '';
  return `<button class="mini" data-g="reemplazar" data-gf="${f}" data-gc="${c}" title="Subir otra versión; esta pasa a Retirados">⇅ Reemplazar</button>
    <button class="mini" data-g="retirar" data-gf="${f}" data-gc="${c}" data-greg="${a.cambios || 0}" title="Sacarlo del libro; queda en Retirados y se puede recuperar">↩ Retirar</button>
    <button class="mini peligro" data-g="eliminar" data-gf="${f}" data-gc="${c}" data-greg="${a.cambios || 0}" title="Borrarlo para siempre del equipo">🗑 Eliminar</button>`;
}

function lnGestionEnlazar(root) {
  root.querySelectorAll('[data-g]').forEach(b => b.onclick = ev => {
    ev.stopPropagation();
    const { g, gf, gc, greg } = b.dataset;
    if (g === 'reemplazar') lnElegir(files => lnSubir(files, !!gc, gf), false);
    else if (g === 'retirar') lnRetirar(gf, !!gc, +greg);
    else lnEliminar(gf, gc ? 'comparar' : '', +greg);
  });
  root.querySelectorAll('[data-gsubir]').forEach(b => b.onclick = ev => { ev.stopPropagation(); lnElegir(files => lnSubir(files, b.dataset.gsubir === 'comparar')); });
  root.querySelectorAll('[data-gdel]').forEach(b => b.onclick = ev => { ev.stopPropagation(); lnEliminar(b.dataset.gdel, 'retirado', 0); });
  const vac = root.querySelector('#lnVaciar');
  if (vac) vac.onclick = async () => {
    const uni = LN.d.retirados.filter(r => r.unica), n = LN.d.retirados.length - uni.length;
    if (!n) return toast('Solo quedan las últimas copias de MdC o Anexos que ya no están en el proyecto; para borrarlas use «Eliminar» en cada una.', true);
    if (!confirm(`¿Borrar para siempre ${n} archivo(s) de Retirados?\n\nSon los MdC reemplazados o retirados y las copias del Anexo de antes de cada cambio. No se pueden recuperar.\nLos MdC y el Anexo actuales no se tocan.`
      + (uni.length ? `\n\nSe conservan ${uni.length} archivo(s) que son la última copia de un MdC o Anexo que ya no está en el proyecto (marcados «⚠ única copia»).` : ''))) return;
    try { const r = await api('/api/archivos/vaciar-retirados', { method: 'POST' }); toast(`Retirados vaciados: ${r.archivos} archivo(s)` + (r.conservados.length ? ` · ${r.conservados.length} única(s) copia(s) conservada(s)` : '')); await lnCargar(); }
    catch (e) { toast(e.message, true); }
  };
  if (root.id !== 'lnMain') return;
  const drop = root.querySelector('#lnDrop');
  if (!drop) { root.ondragover = root.ondragleave = root.ondrop = null; return; }
  const comp = () => !!($('#lnComparar') && $('#lnComparar').checked);
  root.querySelector('#lnElegir').onclick = () => lnElegir(files => lnSubir(files, comp()));
  root.querySelector('#lnGestFin').onclick = () => { LN.gestion = false; lnPintar(); };
  // en modo gestión toda la pantalla recibe archivos (así el navegador no los abre si caen fuera del recuadro)
  root.ondragover = ev => { ev.preventDefault(); drop.classList.add('on'); };
  root.ondragleave = ev => { if (!root.contains(ev.relatedTarget)) drop.classList.remove('on'); };
  root.ondrop = ev => { ev.preventDefault(); drop.classList.remove('on'); lnSubir([...ev.dataTransfer.files], comp()); };
}

function lnElegir(cb, varios = true) {
  const inp = document.createElement('input');
  inp.type = 'file'; inp.accept = '.xlsx,.xlsm'; inp.multiple = varios;
  inp.onchange = () => { if (inp.files.length) cb([...inp.files]); };
  inp.click();
}

/* Sube a originales/ (o a _comparar). reemplaza: archivo que debe salir (pasa a Retirados) si la subida no lo reemplazó sola. */
async function lnSubir(files, comparar, reemplaza = null) {
  files = files.filter(f => /\.(xlsx|xlsm)$/i.test(f.name));
  if (!files.length) return toast('Solo se aceptan archivos .xlsx o .xlsm', true);
  const lista = files.map(f => '  · ' + f.name).join('\n');
  if (!comparar && !reemplaza) {                  // ¿pisaría a un MdC del libro? ofrecer «solo para comparar»
    const elec = await lnComparOReemplazar(files, lista);
    if (elec === 'cancelar') return;
    if (elec) return lnEnviar(files, elec === 'comparar', null);
  }
  let aviso = `Se subirán ${files.length} archivo(s):\n` + lista;
  aviso += comparar ? '\n\nSolo para comparar: no reemplazan a ningún MdC ni entran al libro.'
    : reemplaza ? `\n\nReemplaza a «${reemplaza}», que pasa a Retirados (se puede recuperar).`
      : '\n\nSi ya hay uno del mismo escenario (o un Anexo), el anterior pasa a Retirados.';
  const sel = LN.d.archivos.find(a => a.file === reemplaza);
  if (sel && sel.cambios) aviso += `\n\nOjo: «${reemplaza}» tiene ${sel.cambios} celda(s) en el registro; si el nuevo es del mismo escenario, esos cambios se aplicarán sobre él.`;
  if (!confirm(aviso)) return;
  return lnEnviar(files, comparar, reemplaza);
}

/* Si algún archivo es del mismo escenario (o mismo nombre) que uno del libro, pregunta qué hacer.
   -> 'comparar' | 'reemplazar' | 'cancelar', o null si no choca con nada (sigue el aviso de siempre). */
async function lnComparOReemplazar(files, lista) {
  let choques = [];
  try {
    const r = await api('/api/archivos/previa', { method: 'POST', body: JSON.stringify({ nombres: files.map(f => f.name) }) });
    choques = r.archivos.filter(x => x.reemplaza.length);
  } catch (e) { return null; }                    // sin la consulta previa, el aviso de siempre
  if (!choques.length) return null;
  const pisa = [...new Set(choques.flatMap(x => x.reemplaza))];
  const conReg = pisa.map(f => LN.d.archivos.find(a => a.file === f && !a.comparar)).filter(a => a && a.cambios);
  let txt = `Se subirán ${files.length} archivo(s):\n${lista}\n\nYa hay en el libro uno del mismo escenario:\n`
    + pisa.map(f => '  · ' + f).join('\n')
    + '\n\n• Solo para comparar: el actual no cambia; el nuevo queda en «Para comparar» y se revisa en la vista Comparar.'
    + '\n• Reemplazar: el nuevo entra al libro y el actual pasa a Retirados (se puede recuperar).';
  if (conReg.length) txt += '\n\nOjo: ' + conReg.map(a => `«${a.file}» tiene ${a.cambios} celda(s) en el registro`).join('; ')
    + '; si reemplaza, esos cambios se aplicarán sobre el nuevo.';
  const r = await elegir('¿Comparar o reemplazar?', txt, [
    { valor: 'cancelar', texto: 'Cancelar' },
    { valor: 'reemplazar', texto: 'Reemplazar el actual' },
    { valor: 'comparar', texto: 'Subir solo para comparar', clase: 'primary' }]);
  return r || 'cancelar';
}

async function lnEnviar(files, comparar, reemplaza) {
  const fd = new FormData();
  files.forEach(f => fd.append('files', f, f.name));
  if (comparar) fd.append('comparar', '1');
  if (reemplaza) fd.append('reemplaza', reemplaza);       // el servidor lo retira en la misma subida
  const msg = $('#lnUpMsg');
  if (msg) msg.textContent = 'Subiendo…'; else toast('Subiendo…');
  try {
    const r = await fetch('/api/archivos/subir', { method: 'POST', body: fd });
    const j = await r.json().catch(() => ({}));
    if (!r.ok) throw new Error(j.detail || r.statusText);
    LN.cambio = true;
    const rep = j.recibidos.flatMap(x => x.reemplaza);
    toast(`Recibidos ${j.recibidos.length} archivo(s)` + (rep.length ? ` · ${rep.length} a Retirados` : ''));
    LN.sel = j.recibidos[0] ? j.recibidos[0].file : LN.sel;
  } catch (e) { toast(e.message, true); }
  if (msg) msg.textContent = '';
  await lnCargar();
}

async function lnRetirar(file, comparar, registro) {
  let aviso = `¿Retirar «${file}»?\nSale del libro y queda en Retirados (se puede recuperar).`;
  if (registro) aviso += `\n\nTiene ${registro} celda(s) en el registro: quedan guardadas, pero no se verán hasta volver a subir ese MdC.`;
  if (!confirm(aviso)) return;
  try { await api('/api/archivos/retirar', { method: 'POST', body: JSON.stringify({ file, comparar }) }); LN.cambio = true; toast(`«${lnCorto(file)}» a Retirados`); }
  catch (e) { toast(e.message, true); }
  await lnCargar();
}

/* Borrar para siempre. donde: '' (en el libro), 'comparar' o 'retirado' (file = '<lote>/<archivo>') */
async function lnEliminar(file, donde, registro) {
  const nombre = donde === 'retirado' ? file.split('/').slice(1).join('/') : file;
  const a = donde === '' ? LN.d.archivos.find(x => x.file === file && !x.comparar) : null;
  const r0 = donde === 'retirado' ? LN.d.retirados.find(x => x.ruta === file) : null;
  const fuerte = (a && (a.tipo === 'mdc' || a.tipo === 'anexo')) || (r0 && r0.unica);   // no queda otra copia
  let aviso = `¿Eliminar para siempre «${nombre}»?\nSe borra del equipo y no se puede recuperar.`;
  if (r0 && r0.unica) aviso += '\n\n⚠ Es la ÚLTIMA copia de ese MdC o Anexo: el proyecto ya no lo tiene.';
  if (donde !== 'retirado') aviso += '\n\nSi solo quiere sacarlo del libro y poder recuperarlo, use «Retirar».';
  if (registro) aviso += `\n\nTiene ${registro} celda(s) en el registro: quedan guardadas, pero no se verán hasta volver a subir ese MdC.`;
  const confirmar = fuerte ? confirmarEscribiendo(aviso) : (confirm(aviso) ? '' : null);
  if (confirmar === null) return;
  try {
    const r = await api('/api/archivos/eliminar', { method: 'POST', body: JSON.stringify({ file, donde, confirmar }) });
    if (donde !== 'retirado') LN.cambio = true;
    toast(`«${lnCorto(r.file)}» eliminado`);
  } catch (e) { toast(e.message, true); }
  await lnCargar();
}

/* ---------------------------------------------------------------- ✨ Crear MdC nuevo */
function lnCrear(baseSel) {
  const d = LN.d;
  const bases = d.archivos.filter(a => a.code);
  if (!bases.length) { toast('Primero agregue al menos un MdC al proyecto.', true); return; }
  const base0 = baseSel || (bases.find(a => a.code === 'IND') || bases[0]).file;
  $('#crearBox').innerHTML = `
    <h2>✨ Crear MdC nuevo <span class="sub">mismo motor y mismas reglas que el MdC base</span></h2>
    <div class="savetop">
      <label>Nombre del MdC nuevo <input id="crNombre" type="text" placeholder="p. ej. Escenario Mesa reducida" maxlength="60"></label>
      <label>A partir de <select id="crBase">${bases.map(a => `<option value="${esc(a.file)}" ${a.file === base0 ? 'selected' : ''}>${esc(a.label || a.code)} · ${esc(lnCorto(a.file))}</option>`).join('')}</select></label>
    </div>
    <div class="cr-modos">
      <label class="cr-modo"><input type="radio" name="crModo" value="cero" checked>
        <div><b>Desde cero</b><div class="hint">Insumos en 0: FTE y curva mensual de Dimensionamiento, y cantidades, transición y costos únicos de Costos Relacionados.
          Se conservan sueldos, precios unitarios, parámetros y <b>todas las fórmulas</b>. Los precios guardados siguen siendo los del base hasta
          recalcular: Excel lo hace al abrirlo, y en la app con «Guardar versión» + «Recalcular». Queda listo para dimensionar un escenario nuevo.</div></div></label>
      <label class="cr-modo"><input type="radio" name="crModo" value="copia">
        <div><b>Copia exacta</b><div class="hint">El mismo archivo con otro nombre: para probar cambios sin tocar el original.</div></div></label>
    </div>
    <div class="savetop">
      <label title="Cada bloque del Anexo 7 sale de un solo MdC. Si el nuevo MdC va a reemplazar a uno en el Anexo, elija su bloque (debe estar libre).">¿Entra al Anexo 7? <select id="crRol"><option value="">No: es un escenario de prueba (no reemplaza a ningún MdC en el Anexo)</option>
        ${d.roles.map(r => `<option value="${esc(r.code)}" ${r.libre ? '' : 'disabled'}>Sí, en lugar de ${esc(r.label)} · ${esc(r.hoja)}${r.libre ? '' : ' (hoy lo cotiza otro MdC)'}</option>`).join('')}</select></label>
      <label>Nota <input id="crNota" type="text" placeholder="opcional: para qué es este MdC" maxlength="200"></label>
    </div>
    <p class="hint">Cada bloque del Anexo 7 (02 Servicios, 03 Bloques, 04 Combinaciones, 05 Integral) se llena desde un solo MdC. Hoy los 6 bloques tienen su MdC,
      por eso aparecen ocupados: lo normal es crear el MdC nuevo <b>como escenario de prueba</b>. Si después debe cotizar en el Anexo, retire el MdC que tiene ese bloque (Archivos → Retirar) y súbalo en su lugar.</p>
    <p class="hint">El archivo se guarda en <code>originales/</code> como <code>MdC_&lt;nombre&gt;.xlsx</code>. Los originales del base no se modifican.</p>
    <div class="mfoot"><span id="crErr" class="err"></span><button id="crCancel">Cancelar</button><button id="crGo" class="primary">Crear</button></div>`;
  $('#crearModal').hidden = false;
  const nom = $('#crNombre');
  nom.focus();
  $('#crCancel').onclick = () => { $('#crearModal').hidden = true; };
  $('#crearBox').onkeydown = ev => { ev.stopPropagation(); if (ev.key === 'Escape') $('#crearModal').hidden = true; if (ev.key === 'Enter' && ev.target.tagName === 'INPUT') $('#crGo').click(); };
  $('#crGo').onclick = async () => {
    const nombre = nom.value.trim();
    if (!nombre) { $('#crErr').textContent = 'Ponga un nombre al MdC nuevo.'; nom.focus(); return; }
    const modo = $('#crearBox').querySelector('input[name=crModo]:checked').value;
    const b = $('#crGo'); b.disabled = true; $('#crCancel').disabled = true; $('#crErr').textContent = '';
    b.textContent = 'Creando…';
    try {
      const r = await api('/api/mdc/crear', { method: 'POST', body: JSON.stringify({ nombre, base: $('#crBase').value, modo, code: $('#crRol').value, nota: $('#crNota').value.trim() }) });
      $('#crearModal').hidden = true;
      LN.cambio = true;
      toast(`✨ ${r.file} creado (${r.code})` + (r.modo === 'cero' ? ` · ${r.celdas_en_cero} celdas en 0 · se recalcula al abrir en Excel o con Guardar versión + Recalcular` : '') + ' · leyendo el proyecto…');
      await lnCargar();
    } catch (e) { $('#crErr').textContent = '⚠ ' + e.message; }
    finally { b.disabled = false; $('#crCancel').disabled = false; b.textContent = 'Crear'; }
  };
}

$('#lnAbrir').onclick = cerrarLaunch;
$('#lnAlIniciar').onchange = e => lnPref(e.target.checked);
$('#btnProyecto').onclick = () => abrirLaunch();
$('#crearModal').addEventListener('click', ev => { if (ev.target.id === 'crearModal' && !LN.creandoProyecto) $('#crearModal').hidden = true; });
$('#launch').addEventListener('keydown', ev => { if (ev.key === 'Escape' && $('#crearModal').hidden && $('#upModal').hidden) cerrarLaunch(); });
let lnForzar = false, lnSaltar = false;
try {
  lnForzar = sessionStorage.getItem('mdc_ln_force') === '1'; sessionStorage.removeItem('mdc_ln_force');
  lnSaltar = sessionStorage.getItem('mdc_ln_skip') === '1'; sessionStorage.removeItem('mdc_ln_skip');   // se pulsó «Abrir el proyecto»
} catch (e) { }
if (lnForzar || (lnPref() && !lnSaltar)) abrirLaunch();
