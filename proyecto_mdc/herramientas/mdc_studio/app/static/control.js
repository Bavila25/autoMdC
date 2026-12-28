/* Control de salida (app/control.py): qué revisar antes de entregar, separando lo que dejó la app de lo que ya venía.
   Se muestra en el cuadro «Descargar»: al abrirlo (estado de ahora) y al terminar la descarga (ya recalculado).
   Cada hallazgo trae sus correcciones (las pide el usuario, con confirmación; quedan en el Registro). */
const CTL_NIVEL = { bloqueo: ['⛔', 'Bloqueo', 'ctl-b'], advertencia: ['▲', 'Advertencia', 'ctl-a'], info: ['ℹ', 'Información', 'ctl-i'] };

/* tipo de hallazgo -> [[acción, texto del botón, confirmación (null = sin preguntar)]] */
function ctlAcciones(x) {
  const n = x.n, al = x.alias;
  switch (x.tipo) {
    case 'formula_a_valor':
    case 'formula_borrada':
      return [['reponer', 'Reponer fórmulas', `¿Reponer las ${n} fórmula(s) de ${al} como venían en el original?\n\nQueda en el Registro y se puede deshacer.`],
              ['aceptar', 'Es a propósito', `¿Marcar estas ${n} celda(s) de ${al} como «a propósito»?\n\nNo se cambia nada; dejan de avisar mientras sigan iguales.`]];
    case 'vinculo_nuevo':
      return [['apuntar', 'Apuntar al proyecto', `¿Hacer que estas ${n} fórmula(s) de ${al} lean el MdC de este proyecto?\n\nSolo las que leen un MdC reconocible; un vínculo roto no se puede adivinar. Queda en el Registro.`],
              ['aceptar', 'Es a propósito', `¿Marcar estas ${n} fórmula(s) de ${al} como «a propósito»? Dejan de avisar mientras sigan iguales.`]];
    case 'anexo_distinto':
      return [['anexo', 'Actualizar Anexo', `¿Poner al día el bloque de ${al} en el Anexo con los valores de su MdC?\n\nSe guarda una copia de seguridad del Anexo antes.`]];
    case 'errores':
    case 'total':
      return x.n_causas ? [['deshacer', `Deshacer ${x.n_causas === 1 ? 'esa edición' : `esas ${x.n_causas} ediciones`}`,
        `¿Volver a como venían en el original las ${x.n_causas} celda(s) de ${al} que causan esto?\n\n${(x.causas || []).join(', ')}${x.n_causas > (x.causas || []).length ? ' …' : ''}\n\nQueda en el Registro. Después hay que recalcular (o descargar) para confirmarlo.`]] : [];
    case 'aceptadas':
      return [['olvidar', 'Volver a avisar', null]];
    default:
      return [];
  }
}

function ctlCeldas(x, lista, rotulo) {
  lista = lista || x.celdas;
  if (!lista || !lista.length) return '';
  const enlaza = x.mdc && !String(x.tipo).startsWith('anexo');
  const ls = lista.map(ref => {
    if (!enlaza) return `<span class="mono">${esc(ref)}</span>`;
    const i = ref.lastIndexOf('!'), s = ref.slice(0, i), a = ref.slice(i + 1);
    return `<a href="#" class="go mono" data-ctl="${esc(x.mdc)}|${esc(s)}|${esc(a)}" title="Ver en la grilla">${esc(ref)}</a>`;
  });
  const total = rotulo ? x.n_causas : x.n;
  return `<div class="ctl-cel">${rotulo ? `<b>${rotulo}</b> ` : ''}${ls.join(' · ')}${total > lista.length ? ` · … (${NF0.format(total)} en total)` : ''}</div>`;
}

function ctlItem(x, i) {
  const [ic, , cls] = CTL_NIVEL[x.nivel];
  const acc = ctlAcciones(x);
  const botones = acc.length ? `<div class="ctl-acc">${acc.map(([a, t], k) =>
    `<button class="ghost sm" data-ctl-acc="${i}|${k}">${esc(t)}</button>`).join('')}</div>` : '';
  return `<div class="ctl-it ${cls}"><span class="ctl-ic">${ic}</span><div><b>${esc(x.titulo)}</b>
    ${x.detalle ? `<div class="hint">${esc(x.detalle)}</div>` : ''}${ctlCeldas(x)}${x.n_causas ? ctlCeldas(x, x.causas, 'Lo causó:') : ''}${botones}</div></div>`;
}

function ctlHtml(r, despues) {
  const c = r.cuenta;
  const cab = r.estado === 'validado'
    ? `<span class="ctl-estado ok">✓ Salida validada</span> <span class="hint">sin errores nuevos, totales cuadrados${r.items.some(x => x.tipo === 'sin_anexo') ? '' : ', Anexo igual a sus MdC'}</span>`
    : r.estado === 'bloqueado'
      ? `<span class="ctl-estado bad">⛔ No validada: ${c.bloqueo} bloqueo${c.bloqueo > 1 ? 's' : ''}</span>${c.advertencia ? ` <span class="hint">y ${c.advertencia} advertencia${c.advertencia > 1 ? 's' : ''}</span>` : ''}`
      : `<span class="ctl-estado med">▲ ${c.advertencia} advertencia${c.advertencia > 1 ? 's' : ''} por revisar</span>`;
  const q = new URLSearchParams({ mdcs: (r.mdcs || []).join(',') });
  let h = `<div class="ctl-cab"><b>Control de salida</b> ${cab} <span class="sub">${despues ? 'después del recálculo' : 'estado de ahora'} · ${fechaHora(r.fecha)}</span>
    <span style="flex:1"></span><a class="go" href="/api/control/reporte?${q}" title="Libro aparte con todos los hallazgos y todas sus celdas">⬇ Reporte</a>
    <a href="#" class="go" data-ctl-otra="1" title="Volver a revisar con el estado de ahora">↻</a></div>`;
  if (r.estado !== 'validado')
    h += `<p class="hint">${despues ? 'El archivo ya bajó, con el reporte del control en un libro aparte. ' : ''}Corrija desde aquí o marque lo que sea a propósito; lo que ya venía en la entrada no cuenta.</p>`;
  if (!despues && r.pendientes && r.pendientes.length)
    h += `<p class="hint">Al descargar se recalcula ${esc(r.pendientes.map(AL).join(', '))} y el control se repite con los valores al día.</p>`;
  const graves = [], info = [];
  r.items.forEach((x, i) => (x.nivel === 'info' ? info : graves).push(ctlItem(x, i)));
  h += graves.join('');
  if (info.length) h += `<details class="ctl-info"><summary>${info.length} de información (lo que ya venía en la entrada, sin problema nuevo)</summary>${info.join('')}</details>`;
  return h;
}

function fechaHora(iso) { return iso ? iso.slice(8, 10) + '-' + iso.slice(5, 7) + ' ' + iso.slice(11, 16) : ''; }

function ctlEnlaces(box, r) {
  box.querySelectorAll('[data-ctl]').forEach(a => a.onclick = ev => {
    ev.preventDefault();
    const [c, s, x] = a.dataset.ctl.split('|');
    $('#descModal').hidden = true;
    openAt(s, x, c);
  });
  box.querySelectorAll('[data-ctl-otra]').forEach(a => a.onclick = ev => { ev.preventDefault(); ctlMostrar(box); });
  box.querySelectorAll('[data-ctl-acc]').forEach(b => b.onclick = async () => {
    const [i, k] = b.dataset.ctlAcc.split('|').map(Number);
    const x = r.items[i], [accion, , pregunta] = ctlAcciones(x)[k];
    if (pregunta && !confirm(pregunta)) return;
    box.querySelectorAll('[data-ctl-acc]').forEach(z => z.disabled = true);
    b.textContent = 'Aplicando…';
    try {
      const res = await api('/api/control/corregir', { method: 'POST', body: JSON.stringify({ accion, code: x.mdc, tipo: x.tipo }) });
      toast(res.mensaje);
      if (res.editado && typeof refreshAll === 'function') await refreshAll();
    } catch (e) { toast(e.message, true); }
    ctlMostrar(box);                                  // el control de nuevo, con lo corregido
  });
}

/* Pinta el control en `box` (el de ahora, o r si ya viene de la descarga). */
async function ctlMostrar(box, r, despues) {
  if (!box) return;
  if (!r) {
    box.innerHTML = '<div class="ctl-cab"><b>Control de salida</b> <span class="hint">revisando…</span></div>';
    try { r = await api('/api/control'); }
    catch (e) { box.innerHTML = `<div class="ctl-cab"><b>Control de salida</b> <span class="warn">${esc(e.message)}</span></div>`; return; }
  }
  box.innerHTML = ctlHtml(r, despues);
  ctlEnlaces(box, r);
}
