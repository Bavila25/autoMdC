/* MdC Studio · grilla de un libro aparte (crearVisor), usada dos veces:
   - P2, el panel derecho de la vista MdC («◫ Ver otro al lado»): otro MdC (solo lectura; puede seguir la hoja y el
     desplazamiento de la izquierda), el Anexo 7, el Dimensionado o un archivo «para comparar».
   - AX, la vista Anexo 7: el Anexo del proyecto trabajado como la grilla de los MdC: pestañas de hojas, selección de
     rangos, teclado de Excel, Ctrl+C / Ctrl+V (también desde Excel, formato español), Supr, Ctrl+Z / Ctrl+Y, colores y
     comentarios, y a la derecha el MdC del que sale cada línea.
   Lo editado en el Anexo queda en verde hasta escribirse en el Anexo del proyecto («Guardar en el Anexo», o solo antes
   de actualizar bloques, de pasarle una edición de un MdC o de descargar). Si cambia el Fee A1 o un deflactor
   (H, I, K, M, O) de una línea de precios, se rehacen los fees siguientes: J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O).
   «Abrir en Excel» abre el archivo en el Excel del equipo donde corre la app. */
'use strict';
const VR = 22, VBR = 60, VBC = 26;

function crearVisor(px, opc = {}) {
  const q = id => document.getElementById(px + id);
  const V = { px, anexo: !!opc.anexo, on: !!opc.anexo, libro: null, tipo: null, code: null, sheet: null, hojas: [], libros: [],
    blocks: new Map(), cargando: new Set(), colX: [0], colW: [0], maxR: 1, maxC: 1, sel: null, fin: null,
    sync: true, formulas: false, ancho: false, fmt: { excel: {}, comentarios: {}, notas: {} }, deshacer: [], rehacer: [] };
  const libroActual = () => V.tipo === 'lib' ? V.libros.find(l => 'lib:' + l.id === V.libro) : null;
  const editable = () => { const l = libroActual(); return !!(l && l.editable); };
  const fid = () => V.libro.slice(4);
  V.id = () => V.tipo === 'code' ? 'mdc:' + (S.mdcs.find(m => m.code === V.code) || {}).file : fid();
  V.clave = () => V.tipo === 'code' ? V.code : 'archivo:' + fid().split(':').pop().split('/').pop();
  V.libroActual = libroActual;

  /* ------------------------------------------------------------ abrir libro y hoja */
  V.init = async hoja => {
    try { V.libros = (await api('/api/visor/libros')).libros; } catch (e) { V.libros = []; }
    if (V.anexo) {
      const l = V.libros.find(x => x.tipo === 'anexo');
      if (!l) { V.libro = null; V.head(); q('layer').innerHTML = ''; return false; }
      if (V.libro !== 'lib:' + l.id) V.libro = null;
      V.libro = V.libro || 'lib:' + l.id;
    } else if (!V.libro) {
      const otros = S.codes.filter(c => c !== S.active);
      V.libro = otros.length ? 'code:' + otros[0] : (V.libros[0] ? 'lib:' + V.libros[0].id : null);
    }
    V.head();
    if (V.libro) await V.abrir(V.libro, hoja || V.sheet || (V.sync && V.libro.startsWith('code:') ? S.sheet : null));
    return true;
  };
  V.abrir = async (libro, hoja) => {
    const otro = libro !== V.libro;
    V.libro = libro; V.tipo = libro.split(':')[0]; V.blocks.clear();
    if (otro) { V.deshacer = []; V.rehacer = []; }
    if (V.tipo === 'code') {
      V.code = libro.slice(5);
      V.hojas = S.sheets.filter(s => (s.present || []).includes(V.code)).map(s => ({ sheet: s.sheet }));
      if (!hoja && V.sync) hoja = S.sheet;                                // seguir a la izquierda
    } else {
      V.code = null;
      try { V.hojas = (await api('/api/visor/hojas?id=' + encodeURIComponent(fid()))).hojas; }
      catch (e) { toast(e.message, true); V.hojas = []; }
    }
    const visibles = V.hojas.filter(h => h.state !== 'hidden');
    await V.hoja(hoja && V.hojas.some(h => h.sheet === hoja) ? hoja : (visibles[0] || V.hojas[0] || {}).sheet);
  };
  V.hoja = async (sheet, sel) => {
    if (!sheet) { V.head(); q('layer').innerHTML = ''; return; }
    const misma = sheet === V.sheet;
    V.sheet = sheet; V.blocks.clear(); V.sel = sel || (misma ? V.sel : null); V.fin = null;
    let widths = {};
    if (V.tipo === 'code') {
      const info = await api('/api/hoja?sheet=' + encodeURIComponent(sheet));
      V.maxR = info.max_row; V.maxC = info.max_col; widths = info.widths || {};
    } else {
      const h = V.hojas.find(x => x.sheet === sheet); V.maxR = h.max_row; V.maxC = h.max_col; widths = h.widths || {};
    }
    const n = Math.max(V.maxC + 2, 12);
    V.colW = [0]; V.colX = [0];
    for (let c = 1; c <= n; c++) {
      const w = widths[c] ?? widths[String(c)];
      const px_ = w === undefined ? 84 : (w === 0 ? 0 : Math.max(18, Math.round(w * 7 + 5)));
      V.colW.push(px_); V.colX.push(V.colX[c - 1] + px_);
    }
    Anchos.aplicar(px + ':' + V.clave() + ':' + sheet, V.colW, V.colX);
    q('spacer').style.width = V.colX[n] + 'px';
    q('spacer').style.height = (V.maxR + 3) * VR + 'px';
    const seguir = !V.anexo && V.sync && V.tipo === 'code' && sheet === S.sheet && !S.diffOnly;
    if (!misma || seguir) { q('body').scrollTop = seguir ? $('#body').scrollTop : 0; q('body').scrollLeft = seguir ? $('#body').scrollLeft : 0; }
    V.fmt = { excel: {}, comentarios: {}, notas: {} };
    V.head(); V.tabs(); V.fx(); V.render(); V.formato();
    if (V.sel) V.visible();
    if (sel && opc.alElegir) opc.alElegir(V);
  };
  V.formato = async () => {
    const sheet = V.sheet;
    try {
      const url = V.tipo === 'code' ? `/api/formato?sheet=${encodeURIComponent(sheet)}&code=${encodeURIComponent(V.code)}`
        : `/api/visor/formato?id=${encodeURIComponent(fid())}&sheet=${encodeURIComponent(sheet)}`;
      const f = await api(url);
      if (sheet === V.sheet) { V.fmt = f; V.render(); V.fx(); }
    } catch (e) { }
  };
  V.recargar = async () => {                                // el archivo cambió (actualizar bloques, guardar, «Editar en: Anexo»)
    if (!V.on || !V.libro) return;
    if (V.tipo === 'lib') {
      try { V.libros = (await api('/api/visor/libros')).libros; V.hojas = (await api('/api/visor/hojas?id=' + encodeURIComponent(fid()))).hojas; } catch (e) { }
    }
    V.blocks.clear(); V.head(); V.tabs(); V.render(); V.fx();
  };

  /* ------------------------------------------------------------ cabecera y pestañas */
  V.head = () => {
    const box = q('head'); if (!box) return;
    const lib = libroActual(), ned = lib && lib.ediciones;
    let h = '';
    if (!V.anexo) {
      const opMdc = S.codes.map(c => `<option value="code:${c}" ${V.libro === 'code:' + c ? 'selected' : ''}>${esc(AL(c))}${c === S.active ? ' (el de la izquierda)' : ''}</option>`).join('');
      const opLib = V.libros.map(l => `<option value="lib:${esc(l.id)}" ${V.libro === 'lib:' + l.id ? 'selected' : ''}>${esc({ anexo: 'Anexo 7', dimensionado: 'Dimensionado', mdc: 'Para comparar', otro: 'Apoyo' }[l.tipo] || l.tipo)} · ${esc(l.file)}</option>`).join('');
      h += `<select data-v="libro" class="sel" title="Libro que se ve a la derecha"><optgroup label="MdC del proyecto">${opMdc}</optgroup>${opLib ? `<optgroup label="Otros libros">${opLib}</optgroup>` : ''}</select>
        <select data-v="hoja" class="sel" title="Hoja">${V.hojas.map(x => `<option ${x.sheet === V.sheet ? 'selected' : ''}>${esc(x.sheet)}</option>`).join('')}</select>
        ${V.tipo === 'code' ? `<label class="tog" title="Abre la misma hoja y se desplaza junto con la izquierda"><input type="checkbox" data-v="sync" ${V.sync ? 'checked' : ''}> Seguir a la izquierda</label>` : ''}`;
    }
    h += `<label class="tog"><input type="checkbox" data-v="form" ${V.formulas ? 'checked' : ''}> Fórmulas</label><span class="ln-sp"></span>`;
    if (lib && lib.editable) {
      h += `<span class="hint" title="Escriba sobre una celda (o F2), Enter confirma, Supr borra, Ctrl+V pega (también desde Excel), Ctrl+Z deshace.">${ned ? `✎ <b>${ned}</b> celda(s) editada(s) sin escribir en el Anexo` : '✎ Editable como en Excel'}</span>
        <button class="mini primary" data-v="guardar" ${ned ? '' : 'disabled'} title="Escribe lo editado en el Anexo del proyecto (el anterior queda en _retirados). Esas celdas quedan fijadas a mano: la actualización por bloque no las pisa. También se escribe solo al actualizar bloques o descargar.">Guardar en el Anexo</button>
        <button class="mini" data-v="descartar" ${ned ? '' : 'disabled'}>Descartar</button>`;
    }
    if (!V.anexo) h += `<button class="mini${V.ancho ? ' on' : ''}" data-v="ancho" title="Usa todo el ancho para este libro (oculta la grilla de la izquierda)">${V.ancho ? '⤡ Reducir' : '⤢ Ampliar'}</button>`;
    h += `<button class="mini" data-v="excel" title="Abre el archivo en el Excel de este equipo">Abrir en Excel</button>`;
    box.innerHTML = h;
    const on = (k, ev, f) => { const el = box.querySelector(`[data-v="${k}"]`); if (el) el[ev] = f; };
    on('libro', 'onchange', e => V.abrir(e.target.value, null));
    on('hoja', 'onchange', e => V.hoja(e.target.value));
    on('sync', 'onchange', e => { V.sync = e.target.checked; if (V.sync) p2Seguir(); });
    on('form', 'onchange', e => { V.formulas = e.target.checked; V.render(); });
    on('ancho', 'onclick', () => p2Ancho(!V.ancho));
    on('excel', 'onclick', async () => {
      try { const r = await api('/api/abrir-excel', { method: 'POST', body: JSON.stringify({ id: V.id() }) }); toast(r.mensaje + (V.tipo === 'code' ? '. Al guardar en Excel, use «Releer archivos» en Archivos.' : '')); }
      catch (e) { toast(e.message, true); }
    });
    on('guardar', 'onclick', async () => {
      try {
        const r = await api('/api/visor/guardar', { method: 'POST', body: JSON.stringify({ id: fid() }) });
        toast(`Anexo del proyecto guardado: ${r.celdas} celda(s), fijadas a mano`);
        V.deshacer = []; V.rehacer = [];
        await V.recargar(); if (opc.alGuardar) opc.alGuardar();
      } catch (e) { toast(e.message, true); }
    });
    on('descartar', 'onclick', async () => {
      if (!confirm('¿Descartar todo lo editado en el Anexo que aún no se escribió?')) return;
      await api('/api/visor/descartar', { method: 'POST', body: JSON.stringify({ id: fid() }) });
      V.deshacer = []; V.rehacer = []; await V.recargar();
    });
  };
  V.tabs = () => {
    const box = q('tabs'); if (!box) return;
    box.innerHTML = V.hojas.map(x => `<div class="tab${x.sheet === V.sheet ? ' on' : ''}${x.state === 'hidden' ? ' hidden' : ''}" data-s="${esc(x.sheet)}" title="${esc(x.sheet)}${x.state === 'hidden' ? ' (oculta)' : ''}">${esc(x.sheet)}${x.n_edit ? `<span class="bd e">✎${x.n_edit}</span>` : ''}</div>`).join('');
    box.querySelectorAll('.tab').forEach(t => t.onclick = () => V.hoja(t.dataset.s));
    const on = box.querySelector('.tab.on'); if (on) on.scrollIntoView({ block: 'nearest', inline: 'nearest' });
  };

  /* ------------------------------------------------------------ dibujo (virtual: solo lo visible) */
  V.render = () => {
    if (!V.on || !V.sheet) return;
    const body = q('body'), H = body.clientHeight, W = body.clientWidth, st = body.scrollTop, sl = body.scrollLeft;
    const r0 = Math.max(1, Math.floor(st / VR) + 1), r1 = Math.min(V.maxR + 2, r0 + Math.ceil(H / VR) + 1);
    let c0 = 1; while (c0 < V.colX.length - 1 && V.colX[c0] < sl) c0++;
    c0 = Math.max(1, c0 - 1);
    let c1 = c0; while (c1 < V.colX.length - 1 && V.colX[c1 - 1] < sl + W) c1++;
    const [sr0, sr1, sc0, sc1] = V.rango() || [0, -1, 0, -1];
    let ch = '', rh = '';
    for (let c = c0; c <= c1; c++) ch += `<div class="ch${c >= sc0 && c <= sc1 ? ' sel' : ''}" style="left:${V.colX[c - 1] - sl}px;width:${V.colW[c]}px">${colName(c)}</div>`;
    for (let r = r0; r <= r1; r++) rh += `<div class="rh${r >= sr0 && r <= sr1 ? ' sel' : ''}" style="top:${(r - 1) * VR - st}px">${r}</div>`;
    q('colhdr').innerHTML = ch; q('rowhdr').innerHTML = rh;
    const need = new Set();
    for (let br = Math.floor((r0 - 1) / VBR); br <= Math.floor((r1 - 1) / VBR); br++)
      for (let bc = Math.floor((c0 - 1) / VBC); bc <= Math.floor((c1 - 1) / VBC); bc++) need.add(br + ':' + bc);
    let h = '';
    for (const k of need) {
      const blk = V.blocks.get(k);
      if (!blk) { V.cargar(k); continue; }
      for (const x of blk) {
        const [r, c] = x;
        if (r < r0 || r > r1 || c < c0 || c > c1 || !V.colW[c]) continue;
        let txt, cls = 'c';
        if (V.tipo === 'code') {
          const val = x[2][S.codes.indexOf(V.code)], shown = x[3], fl = x[4];
          txt = V.formulas && fl & 8 ? shown : (val ?? (fl & 8 ? '' : shown));
          if (fl & 1 && !(!V.anexo && typeof ldOn === 'function' && ldOn())) cls += ' d';
          if (fl & 8) cls += ' f';
        } else {
          const shown = x[2], val = x[3], fl = x[4];
          txt = V.formulas && fl & 2 ? shown : (fl & 4 ? '⟳ ' + shown : (val ?? (fl & 2 ? '' : shown)));
          if (fl & 1) cls += ' e';
          if (fl & 8) cls += ' man';
          if (!(fl & 2) && typeof val === 'number') cls += ' k';
        }
        if (typeof txt === 'number') cls += ' n';
        const addr = colName(c) + r;
        if (!V.anexo && typeof ldClase === 'function') cls += ldClase(addr);
        const ex = V.fmt.excel[addr], nt = V.fmt.notas[addr], cm = V.fmt.comentarios[addr];
        let sty = '';
        const bg = (nt && nt.color) || (S.verColores && ex && ex[0] ? '#' + ex[0] : null);
        if (bg) sty += `background:${bg};`;
        if (S.verColores && ex && ex[1]) sty += `color:#${ex[1]};`;
        else if (bg) sty += 'color:#111827;';
        if (S.verColores && ex && ex[2]) sty += 'font-weight:700;';
        if (cm) cls += ' cm';
        if (nt && nt.nota) cls += ' nt';
        const tit = cm || (nt && nt.nota) ? ` title="${esc((cm ? 'Comentario de Excel' + (cm.autor ? ' (' + cm.autor + ')' : '') + ':\n' + cm.texto : '') + (nt && nt.nota ? (cm ? '\n\n' : '') + 'Nota: ' + nt.nota : ''))}"` : '';
        h += `<div class="${cls}" data-a="${addr}"${tit} style="top:${(r - 1) * VR}px;left:${V.colX[c - 1]}px;width:${V.colW[c]}px;${sty}">${esc(fmt(txt))}</div>`;
      }
    }
    if (V.sel) {                                            // selección: rango y celda activa
      const x0 = V.colX[sc0 - 1], x1 = V.colX[sc1] ?? x0;
      if (sr1 > sr0 || sc1 > sc0) h += `<div class="vsel" style="top:${(sr0 - 1) * VR}px;left:${x0}px;width:${x1 - x0}px;height:${(sr1 - sr0 + 1) * VR}px"></div>`;
      const [cc, rr] = splitAddr(V.sel);
      h += `<div class="vcur" style="top:${(rr - 1) * VR}px;left:${V.colX[cc - 1]}px;width:${V.colW[cc]}px;height:${VR}px"></div>`;
    }
    if (V.clip && V.clip.sheet === V.sheet) {
      const [a0, a1, b0, b1] = V.clip.rango, x0 = V.colX[b0 - 1], x1 = V.colX[b1] ?? x0;
      h += `<div class="vclip" style="top:${(a0 - 1) * VR}px;left:${x0}px;width:${x1 - x0}px;height:${(a1 - a0 + 1) * VR}px"></div>`;
    }
    q('layer').innerHTML = h;
  };
  V.cargar = async k => {
    if (V.blocks.has(k) || V.cargando.has(k)) return;
    V.cargando.add(k);
    const [br, bc] = k.split(':').map(Number);
    const r0 = br * VBR + 1, r1 = r0 + VBR - 1, c0 = bc * VBC + 1, c1 = c0 + VBC - 1, sheet = V.sheet;
    try {
      const url = V.tipo === 'code'
        ? `/api/bloque?sheet=${encodeURIComponent(sheet)}&r0=${r0}&r1=${r1}&c0=${c0}&c1=${c1}&activo=${V.code}`
        : `/api/visor/bloque?id=${encodeURIComponent(fid())}&sheet=${encodeURIComponent(sheet)}&r0=${r0}&r1=${r1}&c0=${c0}&c1=${c1}`;
      const d = await api(url);
      if (sheet === V.sheet) { V.blocks.set(k, d.cells); V.render(); if (V.sel) V.fx(); }
    } catch (e) { toast(e.message, true); }
    finally { V.cargando.delete(k); }
  };
  V.celda = addr => {
    const [c, r] = splitAddr(addr);
    const blk = V.blocks.get(Math.floor((r - 1) / VBR) + ':' + Math.floor((c - 1) / VBC));
    return blk ? blk.find(x => x[0] === r && x[1] === c) || null : null;
  };
  V.texto = addr => {                                       // lo que se ve en la celda (para copiar)
    const x = V.celda(addr); if (!x) return '';
    const v = V.tipo === 'code' ? (x[2][S.codes.indexOf(V.code)] ?? x[3]) : (x[3] ?? (x[4] & 2 ? '' : x[2]));
    return v == null ? '' : typeof v === 'number' ? String(v).replace('.', ',') : String(v);
  };

  /* ------------------------------------------------------------ selección */
  V.rango = () => {
    if (!V.sel) return null;
    const [c0, r0] = splitAddr(V.sel), [c1, r1] = splitAddr(V.fin || V.sel);
    return [Math.min(r0, r1), Math.max(r0, r1), Math.min(c0, c1), Math.max(c0, c1)];
  };
  V.elegir = (addr, extender = false) => {
    if (extender && V.sel) V.fin = addr; else { V.sel = addr; V.fin = null; }
    V.fx(); V.render(); V.visible(extender ? V.fin : V.sel);
    if (opc.alElegir) opc.alElegir(V);
  };
  V.visible = (addr = V.sel) => {
    if (!addr) return;
    const b = q('body'), [c, r] = splitAddr(addr), y = (r - 1) * VR, x0 = V.colX[c - 1] || 0, x1 = V.colX[c] || x0;
    if (y < b.scrollTop) b.scrollTop = y; else if (y + VR > b.scrollTop + b.clientHeight) b.scrollTop = y + VR - b.clientHeight;
    if (x0 < b.scrollLeft) b.scrollLeft = x0; else if (x1 > b.scrollLeft + b.clientWidth) b.scrollLeft = x1 - b.clientWidth;
  };
  const celdaEn = ev => {
    const rect = q('layer').getBoundingClientRect(), y = ev.clientY - rect.top, x = ev.clientX - rect.left;
    const r = Math.max(1, Math.floor(y / VR) + 1); let c = 1; while (c < V.colX.length - 1 && V.colX[c] <= x) c++;
    return colName(c) + r;
  };

  /* ------------------------------------------------------------ barra de fórmulas y notas */
  V.fx = () => {
    const x = V.sel ? V.celda(V.sel) : null, ed = editable();
    const content = x ? (V.tipo === 'code' ? x[3] : x[2]) : '';
    const r = V.rango(), n = r ? (r[1] - r[0] + 1) * (r[3] - r[2] + 1) : 0;
    q('addr').textContent = V.sel ? (n > 1 ? `${V.sel}:${V.fin}` : V.sel) : '';
    const nb = q('nota');
    if (nb) {
      const cm = V.sel && V.fmt.comentarios[V.sel], nt = V.sel && V.fmt.notas[V.sel];
      nb.innerHTML = V.sel ? `${cm ? `<span class="p2cm" title="${esc(cm.texto)}">💬 ${esc(cm.texto.slice(0, 90))}${cm.texto.length > 90 ? '…' : ''}</span>` : ''}
        ${nt && nt.nota ? `<span class="p2nt" title="${esc(nt.nota)}">✎ ${esc(nt.nota.slice(0, 60))}</span>` : ''}
        ${PALETA.slice(0, 5).map(c => `<button class="swb" data-col="${c}" style="background:${c}" title="Pintar"></button>`).join('')}
        <button class="mini" data-col="" title="Quitar color">✕</button><button class="mini" data-comentar="1" title="Comentario propio">💬 Comentar</button>` : '';
      nb.querySelectorAll('[data-col]').forEach(b => b.onclick = () => V.anotar({ color: b.dataset.col }));
      const bc = nb.querySelector('[data-comentar]');
      if (bc) bc.onclick = () => { const t = prompt(`Comentario para ${V.sel} (vacío = quitar):`, (nt && nt.nota) || ''); if (t !== null) V.anotar({ nota: t }); };
    }
    const fx = q('fx');
    if (document.activeElement !== fx) fx.value = content ?? '';
    fx.readOnly = !ed;
    fx.placeholder = ed ? 'Elija una celda y escriba; Enter guarda (fórmulas en inglés: =SUM(A1:A3))' : 'Solo lectura';
  };
  V.anotar = async cuerpo => {
    const [r0, r1, c0, c1] = V.rango(), celdas = [];
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) celdas.push(colName(c) + r);
    try {
      await api('/api/notas', { method: 'POST', body: JSON.stringify({ claves: [V.clave()], sheet: V.sheet, celdas, ...cuerpo }) });
      await V.formato();
      if (V.tipo === 'code' && V.code === S.active && V.sheet === S.sheet) loadFmt();
    } catch (e) { toast(e.message, true); }
  };

  /* ------------------------------------------------------------ edición, deshacer, copiar y pegar */
  V.editar = async (cambios, crudo = false) => {
    const r = await api('/api/visor/editar', { method: 'POST', body: JSON.stringify({ id: fid(), sheet: V.sheet, cambios, crudo }) });
    const lib = libroActual(); if (lib) lib.ediciones = r.ediciones;
    const h = V.hojas.find(x => x.sheet === V.sheet); if (h) h.n_edit = undefined;
    V.blocks.clear(); V.head(); V.render();
    try { V.hojas = (await api('/api/visor/hojas?id=' + encodeURIComponent(fid()))).hojas; V.tabs(); } catch (e) { }
    if (r.cadena && r.cadena.length && !crudo) toast(`Fees rehechos con el deflactor: ${r.cadena.join(', ')}`);
    return r;
  };
  const registrar = async (cambios, crudo = false) => {
    if (!editable()) return toast('Este libro es de solo lectura.', true);
    try {
      const r = await V.editar(cambios, crudo);
      if (Object.keys(r.previo || {}).length) { V.deshacer.push({ sheet: V.sheet, previo: r.previo }); V.rehacer = []; if (V.deshacer.length > 100) V.deshacer.shift(); }
      return r;
    } catch (e) { toast(e.message, true); }
  };
  const volver = async (de, a, nombre) => {
    const p = de.pop(); if (!p) return toast(`Nada que ${nombre}.`);
    try {
      if (p.sheet !== V.sheet) await V.hoja(p.sheet);
      const r = await V.editar(Object.entries(p.previo).map(([addr, contenido]) => ({ addr, contenido })), true);
      a.push({ sheet: p.sheet, previo: r.previo });
      toast(nombre === 'deshacer' ? 'Deshecho' : 'Rehecho');
    } catch (e) { de.push(p); toast(e.message, true); }
  };
  V.deshacerUltimo = () => volver(V.deshacer, V.rehacer, 'deshacer');
  V.rehacerUltimo = () => volver(V.rehacer, V.deshacer, 'rehacer');
  V.vaciar = () => {
    const [r0, r1, c0, c1] = V.rango(), cambios = [];
    if ((r1 - r0 + 1) * (c1 - c0 + 1) > 30 && !confirm(`¿Vaciar ${(r1 - r0 + 1) * (c1 - c0 + 1)} celdas?`)) return;
    for (let r = r0; r <= r1; r++) for (let c = c0; c <= c1; c++) cambios.push({ addr: colName(c) + r, texto: '' });
    return registrar(cambios);
  };
  V.copiar = async () => {
    const [r0, r1, c0, c1] = V.rango(), filas = [];
    for (let r = r0; r <= r1; r++) { const f = []; for (let c = c0; c <= c1; c++) f.push(V.texto(colName(c) + r)); filas.push(f.join('\t')); }
    const text = filas.join('\n');
    V.clip = { sheet: V.sheet, rango: [r0, r1, c0, c1], text };
    try { await navigator.clipboard.writeText(text); } catch (e) { }
    V.render(); toast(`Copiado ${(r1 - r0 + 1) * (c1 - c0 + 1)} celda(s) (valores)`);
  };
  V.pegar = text => {
    if (!editable() || !V.sel) return;
    const bloque = leerTSV(text).map(f => f.map(t => limpiarPegado(t)));
    const h = bloque.length, w = Math.max(...bloque.map(f => f.length));
    const [r0, r1, c0, c1] = V.rango();
    const repH = (r1 - r0 + 1) % h === 0 ? (r1 - r0 + 1) / h : 1, repW = (c1 - c0 + 1) % w === 0 ? (c1 - c0 + 1) / w : 1;
    const cambios = [];
    for (let i = 0; i < h * repH; i++) for (let j = 0; j < w * repW; j++) {
      const t = (bloque[i % h] || [])[j % w];
      if (t !== undefined) cambios.push({ addr: colName(c0 + j) + (r0 + i), texto: t });
    }
    if (cambios.length > 500 && !confirm(`¿Pegar ${cambios.length} celdas?`)) return;
    V.clip = null;
    return registrar(cambios).then(() => { V.fin = colName(c0 + w * repW - 1) + (r0 + h * repH - 1); V.render(); V.fx(); });
  };

  /* ------------------------------------------------------------ mouse y teclado */
  const body = q('body'), fx = q('fx');
  body.tabIndex = 0;
  body.addEventListener('scroll', () => V.render());
  let arrastre = false;
  body.addEventListener('mousedown', ev => {
    if (ev.button !== 0 || ev.target === body && (ev.offsetX > body.clientWidth || ev.offsetY > body.clientHeight)) return;   // barras de desplazamiento
    arrastre = true; V.elegir(celdaEn(ev), ev.shiftKey);
    setTimeout(() => body.focus({ preventScroll: true }), 0);
  });
  body.addEventListener('mousemove', ev => { if (arrastre && ev.buttons === 1) { const a = celdaEn(ev); if (a !== (V.fin || V.sel)) { V.fin = a; V.fx(); V.render(); } } });
  window.addEventListener('mouseup', () => { if (arrastre) { arrastre = false; if (opc.alElegir) opc.alElegir(V); } });
  body.addEventListener('dblclick', () => { if (editable()) { fx.focus(); fx.setSelectionRange(fx.value.length, fx.value.length); } });
  body.addEventListener('paste', ev => { const t = (ev.clipboardData || window.clipboardData).getData('text'); if (!t) return; ev.preventDefault(); V.pegar(t); });
  const mover = (dc, dr, extender) => {
    const base = extender ? (V.fin || V.sel) : V.sel; const [c, r] = splitAddr(base);
    V.elegir(colName(Math.max(1, c + dc)) + Math.max(1, r + dr), extender);
  };
  body.addEventListener('keydown', ev => {
    if (!V.sel) return;
    const k = ev.key, ctrl = ev.ctrlKey || ev.metaKey, sh = ev.shiftKey;
    const page = Math.floor(body.clientHeight / VR) - 1;
    const mv = { ArrowUp: [0, -1], ArrowDown: [0, 1], ArrowLeft: [-1, 0], ArrowRight: [1, 0], PageDown: [0, page], PageUp: [0, -page] }[k];
    if (mv && !ctrl) { ev.preventDefault(); ev.stopPropagation(); return mover(mv[0], mv[1], sh); }
    if (k === 'Tab') { ev.preventDefault(); return mover(sh ? -1 : 1, 0); }
    if (k === 'Enter') { ev.preventDefault(); return mover(0, sh ? -1 : 1); }
    if (k === 'F2' && editable()) { ev.preventDefault(); fx.focus(); fx.setSelectionRange(fx.value.length, fx.value.length); return; }
    if ((k === 'Delete' || k === 'Backspace') && editable()) { ev.preventDefault(); return V.vaciar(); }
    if (ctrl && (k === 'c' || k === 'C')) { ev.preventDefault(); return V.copiar(); }
    if (ctrl && (k === 'y' || k === 'Y' || (sh && (k === 'z' || k === 'Z')))) { ev.preventDefault(); return V.rehacerUltimo(); }
    if (ctrl && (k === 'z' || k === 'Z')) { ev.preventDefault(); return V.deshacerUltimo(); }
    if (ctrl && k === '`') { ev.preventDefault(); V.formulas = !V.formulas; V.head(); return V.render(); }
    if (k === 'Escape' && V.clip) { V.clip = null; return V.render(); }
    if (!ctrl && !ev.altKey && k.length === 1 && editable()) { ev.preventDefault(); fx.value = k; fx.focus(); }
  });
  fx.addEventListener('keydown', async ev => {
    ev.stopPropagation();
    if (ev.key === 'Escape') { V.fx(); body.focus(); return; }
    if ((ev.key !== 'Enter' && ev.key !== 'Tab') || fx.readOnly || !V.sel) return;
    ev.preventDefault();
    const r = await registrar([{ addr: V.sel, texto: fx.value }]);
    if (!r) return;
    fx.blur(); body.focus(); mover(ev.key === 'Tab' ? (ev.shiftKey ? -1 : 1) : 0, ev.key === 'Enter' ? (ev.shiftKey ? -1 : 1) : 0);
  });
  window.addEventListener('resize', () => V.render());
  redimensionable(q('colhdr'), {
    grid: () => V.on && V.colW ? { colW: V.colW, colX: V.colX, clave: px + ':' + V.clave() + ':' + V.sheet } : null,
    scroll: () => body.scrollLeft,
    textos: c => { const re = new RegExp('^' + colName(c) + '\\d+$'); return [...q('layer').querySelectorAll('.c[data-a]')].filter(e => re.test(e.dataset.a)).map(e => e.textContent); },
    redibujar: () => { q('spacer').style.width = V.colX[V.colX.length - 1] + 'px'; V.render(); },
    reiniciar: () => V.hoja(V.sheet),
    esquina: q('corner'),
  });
  return V;
}

/* ================================================================ panel derecho de la vista MdC */
const P2 = crearVisor('p2');
function p2Render() { P2.render(); }
function refrescarVisores() { for (const v of [P2, AX]) if (v.on && (v !== AX || S.view === 'anexo')) { if (v.tipo !== 'code') v.recargar(); else v.render(); } }
function p2Toggle(on) {
  P2.on = on ?? !P2.on;
  if (!P2.on && P2.ancho) { P2.ancho = false; $('#grid').hidden = false; }
  $('#pane2').hidden = !P2.on;
  $('#insp').hidden = P2.on;
  $('#btnPane2').classList.toggle('on', P2.on);
  $('#btnPane2').textContent = P2.on ? '◫ Cerrar el panel derecho' : '◫ Ver otro al lado';
  const listo = P2.on ? P2.init() : null;
  if (!P2.on) renderGrid();
  setTimeout(() => { renderGrid(); if (P2.on) P2.render(); }, 30);
  return listo;                                             // se puede esperar a que abra su libro
}
function p2Ancho(on) {
  P2.ancho = on;
  $('#grid').hidden = on;
  P2.head(); setTimeout(() => { if (!on) renderGrid(); P2.render(); }, 30);
}
function p2Seguir() {
  if (!P2.on || !P2.sync || P2.tipo !== 'code') return;
  if (P2.sheet !== S.sheet) P2.hoja(S.sheet);
  else if (!S.diffOnly) { $('#p2body').scrollTop = $('#body').scrollTop; $('#p2body').scrollLeft = $('#body').scrollLeft; }
}
$('#btnPane2').onclick = () => p2Toggle();
$('#body').addEventListener('scroll', () => {                // seguir a la izquierda: mismo desplazamiento
  if (!P2.on || !P2.sync || P2.tipo !== 'code' || P2.sheet !== S.sheet || S.diffOnly) return;
  $('#p2body').scrollTop = $('#body').scrollTop; $('#p2body').scrollLeft = $('#body').scrollLeft;
});
const _openSheetIzq = openSheet;
openSheet = async function (...a) { await _openSheetIzq(...a); p2Seguir(); };   // eslint-disable-line no-global-assign
const _setActiveIzq = setActive;
setActive = function (code) { _setActiveIzq(code); if (P2.on) P2.head(); };       // eslint-disable-line no-global-assign

/* ================================================================ vista Anexo 7 */
const AXE = { av: null, celdaSeq: 0 };
const AX = crearVisor('ax', { anexo: true, alElegir: () => axInspector(), alGuardar: () => axBarra() });
async function renderAnexo() {
  const hay = await AX.init();
  $('#axVacio').hidden = hay; $('#axCuerpo').hidden = !hay;
  if (!hay) return;
  axBarra(); axInspector();
  setTimeout(() => { AX.render(); $('#axbody').focus({ preventScroll: true }); }, 30);
}
async function axBarra() {
  const box = $('#axbar');
  let av;
  try { av = await api('/api/anexo-vivo'); } catch (e) { box.innerHTML = `<span class="warn">${esc(e.message)}</span>`; return; }
  AXE.av = av;
  const porAct = av.bloques.filter(b => b.celdas && !b.error && b.situacion !== 'pendiente');
  const chip = b => {
    const cls = b.error ? 'err' : b.situacion === 'pendiente' ? 'pend' : b.celdas ? 'upd' : 'ok';
    const txt = b.error ? esc(b.error) : b.situacion === 'pendiente' ? `${b.pendientes} sin recalcular` : b.celdas ? `${b.celdas} por actualizar` : 'al día';
    const [h, r0] = [b.hoja, b.filas.split('-')[0]];
    return `<span class="axb ${cls}" data-ir="${esc(h)}|H${r0}" title="${esc(b.hoja)} filas ${esc(b.filas)}${b.lineas.length ? ' · ' + b.lineas.slice(0, 3).map(l => `${l[1]} ${fmt(l[2])} → ${fmt(l[3])}`).join(' · ') : ''}">
      <b>${esc(b.alias)}</b> ${txt}${b.manuales ? ` · ✋${b.manuales}` : ''}${b.celdas && cls === 'upd' ? ` <button class="mini" data-avb="${b.code}">Actualizar</button>` : ''}${b.manuales ? ` <button class="mini" data-avlib="${b.code}" title="Las celdas fijadas a mano de este bloque vuelven a salir de su MdC">Liberar</button>` : ''}</span>`;
  };
  box.innerHTML = `<span class="axt" title="${esc(av.anexo)}">Anexo del proyecto <small>modificado ${esc(String(av.fecha || '').replace('T', ' ').slice(0, 16))}</small></span>
    ${av.bloques.map(chip).join('')}
    <span class="ln-sp"></span>
    <label class="tog" title="Al cambiar un MdC, su bloque se actualiza solo (al instante si es el margen; si no, al terminar el recálculo)"><input type="checkbox" id="avAuto" ${av.auto ? 'checked' : ''}> Mantener al día solo</label>
    <button class="primary mini" id="avAct" ${porAct.length ? '' : 'disabled'}>Actualizar ${porAct.length ? porAct.length + ' bloque(s)' : 'bloques'}</button>`;
  box.querySelectorAll('.axb[data-ir]').forEach(x => x.onclick = ev => {
    if (ev.target.closest('button')) return;
    const [h, a] = x.dataset.ir.split('|'); AX.hoja(h, a);
  });
  const act = async codes => {
    try {
      const r = await api('/api/anexo-vivo/actualizar', { method: 'POST', body: JSON.stringify({ codes }) });
      toast(r.hechos.length ? `Anexo actualizado: ${r.hechos.map(x => `${AL(x.code)} (${x.lineas} líneas)`).join(', ')}` : (r.mensaje || 'Nada que actualizar'));
      AX.deshacer = []; AX.rehacer = [];
      await AX.recargar(); axBarra();
    } catch (e) { toast(e.message, true); }
  };
  $('#avAct').onclick = () => act(null);
  box.querySelectorAll('[data-avb]').forEach(b => b.onclick = () => act([b.dataset.avb]));
  box.querySelectorAll('[data-avlib]').forEach(b => b.onclick = async () => {
    if (!confirm(`Las celdas fijadas a mano del bloque ${AL(b.dataset.avlib)} volverán a salir de su MdC en la próxima actualización. ¿Liberar?`)) return;
    try { const r = await api('/api/anexo-vivo/liberar', { method: 'POST', body: JSON.stringify({ code: b.dataset.avlib }) }); toast(`${r.liberadas} celda(s) liberada(s)`); await AX.recargar(); axBarra(); } catch (e) { toast(e.message, true); }
  });
  $('#avAuto').onchange = async ev => { await api('/api/anexo-vivo/auto', { method: 'POST', body: JSON.stringify({ activo: ev.target.checked }) }); toast(ev.target.checked ? 'El Anexo se mantendrá al día con cada cambio de MdC' : 'Actualización automática del Anexo desactivada'); };
}
/* Inspector: la celda del Anexo y, si es de una línea de precios, el MdC del que sale */
function axBloqueDe(sheet, addr) {
  const [c, r] = splitAddr(addr), col = colName(c);
  for (const [code, [h, r0, r1]] of Object.entries((S.estado && S.estado.hojas_anexo) || {}))
    if (h === sheet && r >= r0 && r <= r1 && 'HIJKLMNOP'.includes(col) && col.length === 1) return code;
  return null;
}
async function axInspector() {
  const box = $('#axinsp'), seq = ++AXE.celdaSeq;
  if (!AX.sel) { box.innerHTML = '<div class="insp-empty">Elija una celda del Anexo.</div>'; return; }
  const x = AX.celda(AX.sel), r = AX.rango(), n = (r[1] - r[0] + 1) * (r[3] - r[2] + 1);
  const content = x ? x[2] : null, val = x ? x[3] : null, fl = x ? x[4] : 0;
  let h = `<div class="ih"><b>${esc(AX.sheet)}!${esc(AX.sel)}</b>${n > 1 ? `<span class="hint">${n} celdas</span>` : ''}</div>`;
  h += `<div class="kvx"><span>Contenido</span><code>${esc(content == null ? '∅' : String(content))}</code></div>`;
  if (fl & 2) h += `<div class="kvx"><span>Valor</span><b>${esc(fmt(val))}</b></div>`;
  h += `<div>${fl & 1 ? '<span class="badge ed">editada · sin escribir</span>' : ''}${fl & 8 ? '<span class="badge" style="background:#ede9fe;color:#6d28d9">✋ fijada a mano</span>' : ''}${fl & 4 ? '<span class="badge st">⟳ fórmula, se calcula al abrir en Excel</span>' : ''}</div>`;
  const code = axBloqueDe(AX.sheet, AX.sel);
  if (code) {
    h += `<div class="notabox"><h4>Sale de <span class="pill" style="background:${color(code)}">${esc(AL(code))}</span> <span class="sub">${esc(AX.sheet)}!${esc(AX.sel)} del MdC</span></h4><div id="axMdc" class="hint">Leyendo…</div>
      <div class="acc"><button class="mini" id="axIr">Ver en el MdC</button></div>
      <p class="hint">Si cambia el Fee A1 (H) o un deflactor (I, K, M, O), la app rehace J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O). Lo que escriba queda fijado a mano: la actualización del bloque no lo pisa.</p></div>`;
  }
  box.innerHTML = h;
  if (!code) return;
  $('#axIr').onclick = () => openAt(AX.sheet, AX.sel, code);
  try {
    const d = await api(`/api/celda?sheet=${encodeURIComponent(AX.sheet)}&addr=${encodeURIComponent(AX.sel)}&activo=${encodeURIComponent(code)}`);
    if (seq !== AXE.celdaSeq) return;
    const p = d.per.find(y => y.code === code);
    const igual = p && typeof p.value === 'number' && typeof val === 'number' ? Math.abs(p.value - val) <= 1e-9 * Math.max(1, Math.abs(val)) : p && p.value === val;
    $('#axMdc').innerHTML = !p || !p.present ? 'Ese MdC no tiene esta hoja.'
      : `En ${esc(AL(code))}: <b>${esc(fmt(p.value))}</b>${p.stale ? ' ⟳ sin recalcular' : ''}${p.edited ? ' · editada en el registro' : ''} ${igual ? '<span class="badge verde">igual al Anexo</span>' : '<span class="badge ambar">distinto al Anexo</span>'}`;
  } catch (e) { const m = $('#axMdc'); if (m) m.textContent = e.message; }
}
