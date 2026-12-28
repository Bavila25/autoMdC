/* MdC Studio · ⏱ Tiempos de uso (app/metricas.py): cuánto tarda cada acción cuando el equipo trabaja.
   Solo el anfitrión los ve. Se guardan tiempos, nunca contenidos de celdas. */
const TM = { dias: 7 };

function tmSeg(s) {
  if (s == null) return '–';
  if (s < 1) return `${Math.round(s * 1000)} ms`;
  if (s < 60) return `${String(Math.round(s * 10) / 10).replace('.', ',')} s`;
  const m = Math.floor(s / 60), r = Math.round(s - m * 60);
  return m < 60 ? `${m} min${r ? ` ${r} s` : ''}` : `${Math.floor(m / 60)} h ${m % 60} min`;
}
/* Cuánto se espera: verde < 1 s, ámbar hasta 5 s, rojo más (lo que una persona ya siente como «trabado»). */
const tmNivel = s => s == null ? '' : s < 1 ? 'tm-ok' : s < 5 ? 'tm-medio' : 'tm-lento';

async function abrirTiempos(dias = TM.dias) {
  TM.dias = dias;
  const box = $('#timBox');
  let r;
  try { r = await api('/api/metricas?dias=' + dias); } catch (e) { return toast(e.message, true); }
  const opc = [1, 7, 30, 60].map(d => `<option value="${d}" ${d === dias ? 'selected' : ''}>${d === 1 ? 'Hoy' : `Últimos ${d} días`}</option>`).join('');
  let h = `<h2>⏱ Tiempos de uso <span class="sub">${NF0.format(r.eventos)} acciones${r.personas ? ` · ${r.personas} persona${r.personas > 1 ? 's' : ''}` : ''}</span>
    <select id="tmDias" class="sel" style="margin-left:auto">${opc}</select></h2>`;
  if (!r.acciones.length) h += '<div class="empty">Aún no hay acciones medidas en este período. Se anotan solas mientras se usa la app.</div>';
  else {
    h += `<p class="hint">Primero, donde más tiempo se espera en total. <b>90 %</b>: 9 de cada 10 veces tarda eso o menos.
      Las <span class="tm-tag">tarea</span> corren en segundo plano: su tiempo es de punta a punta.</p>
      <div class="scroll tall"><table class="t"><tr><th>Acción</th><th>Veces</th><th>Mediana</th><th>90 %</th><th>Máx.</th><th>Tiempo total</th><th>Errores</th></tr>`;
    for (const a of r.acciones) {
      h += `<tr><td class="lab">${esc(a.accion)}${a.tipo === 'tarea' ? ' <span class="tm-tag">tarea</span>' : ''}</td><td>${NF0.format(a.n)}</td>
        <td class="${tmNivel(a.mediana)}">${tmSeg(a.mediana)}</td><td class="${tmNivel(a.p90)}">${tmSeg(a.p90)}</td>
        <td class="${tmNivel(a.max)}">${tmSeg(a.max)}</td><td><b>${tmSeg(a.total)}</b></td><td>${a.errores ? `<span class="warn">${a.errores}</span>` : ''}</td></tr>`;
    }
    h += '</table></div>';
    h += `<h3 style="margin:14px 0 6px">Las más lentas</h3><div class="scroll"><table class="t"><tr><th>Cuándo</th><th style="text-align:left">Acción</th><th style="text-align:left">Quién</th><th>Duración</th></tr>`;
    for (const e of r.lentas) {
      h += `<tr><td>${esc(e.t.replace('T', ' ').slice(0, 16))}</td><td class="lab" style="text-align:left">${esc(e.a)}${e.ok === false ? ' <span class="warn">error</span>' : ''}</td>
        <td style="text-align:left">${esc(e.u || '—')}</td><td class="${tmNivel(e.s)}"><b>${tmSeg(e.s)}</b></td></tr>`;
    }
    h += '</table></div>';
  }
  h += `<div class="mfoot"><span class="hint" style="flex:1">Solo se guardan tiempos: nunca contenidos de celdas ni nombres de hojas. 60 días, en la carpeta de trabajo (<code>metricas/</code>).</span>
    <button class="ghost" id="tmCerrar">Cerrar</button></div>`;
  box.innerHTML = h;
  $('#timModal').hidden = false;
  $('#tmCerrar').onclick = () => { $('#timModal').hidden = true; };
  $('#tmDias').onchange = e => abrirTiempos(+e.target.value);
}
$('#btnTiempos').onclick = () => abrirTiempos();
