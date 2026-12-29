# Continuar aquí · MdC Studio al 28-12-2026

Punto de partida para seguir el trabajo desde otro equipo, una persona o una IA. Aquí se dice dónde quedó cada cosa,
cómo levantar la app y qué sigue. El código vigente es la rama **`main`**.

---

## 1. Levantar la app en otro equipo

1. **Python 3.10 o superior** (la app se prueba con 3.12). En Windows, marca «Add python.exe to PATH».
2. **Excel o LibreOffice** para recalcular los MdC. En Windows la app usa Excel si no encuentra LibreOffice.
3. Bajar el código:
   ```
   git clone https://github.com/Bavila25/autoMdC.git
   ```
   (o **Code → Download ZIP** en `main`).
4. Abrir `proyecto_mdc/herramientas/mdc_studio/` y hacer doble clic en **`iniciar.bat`** (Windows) o correr
   `./iniciar.sh` (Mac/Linux).
   - La primera vez crea `.venv` e instala `requirements.txt`.
   - Después abre `http://127.0.0.1:8765/`.
   - `iniciar_red.bat` la abre para el equipo (red local o VPN, con usuarios); ver el README de la app.
5. **Los Excel no están en GitHub** (pesan y son confidenciales). En la app, **Archivos → Subir** los 6 MdC y el Anexo 7.
   Para mover un proyecto entero se copia a mano la carpeta del proyecto (`workspace/proyectos/<id>`), nunca por GitHub.
6. Pruebas (desde `mdc_studio/`, con la `.venv`):
   ```
   .venv\Scripts\python -m pytest -q tests
   ```
   Resultado esperado al 28-12: **224 pasan, 3 se saltan**. Las pruebas usan libros sintéticos, sin datos del cliente.

> **Windows y rutas largas:** si la carpeta del espacio de trabajo pasa de 30 caracteres, `iniciar.py` entra por una
> unión corta (`C:\MdC_ws`). Si un archivo no se puede subir por la ruta, mover el clon a una carpeta corta
> (p. ej. `C:\MdC`).

---

## 2. Dónde quedó cada cosa

El trabajo sigue el traspaso de otra IA ([`proyecto_mdc/docs/Traspaso_MdC_Studio.md`](proyecto_mdc/docs/Traspaso_MdC_Studio.md)),
en 5 fases. El detalle de cada una, con evidencia [C] código / [E] ejecutado / [H] hipótesis, está en
[`proyecto_mdc/docs/Diagnostico_MdC_Studio.md`](proyecto_mdc/docs/Diagnostico_MdC_Studio.md).

| Fase | Qué | Estado | Commit |
|---|---|---|---|
| 1 | Diagnóstico del repositorio | hecho | (documento) |
| 2 | Estructura del Integral medida con los datos; se quitó la lista fija `T123_CORRIDAS` | hecho | 38d76c2 |
| 3 | Control de salida en «Descargar»: 3 niveles contra la entrada, reporte en archivo aparte y botones para corregir | hecho | a364805 |
| 4 | Una sola regla de propagación con identidad de fila y columna (`herramientas/propagacion.py`) | hecho | 8a435fb |
| 5 | Navegación: Trabajar / Revisar / Automatizar | **pendiente** | — |

Antes de las fases, en la misma rama:
- trabajo en equipo más ágil;
- «Comparar lado a lado»;
- libro único con vistas por MdC;
- Comparativa de rondas;
- ⏱ Tiempos de uso.

Todo eso está en el README de la app (`proyecto_mdc/herramientas/mdc_studio/README.md`), con una sección por vista.

---

## 3. Qué sigue

### Fase 5 · Navegación (texto del traspaso, §«Fase 5»)
- Unificar la navegación en **Trabajar / Revisar / Automatizar**.
- **Edición rápida** pasa a ser un modo dentro de la vista MdC.
- **Propagar cambios** y **Exportar** como puntos de entrada únicos, conservando los tres resultados de exportar:
  - entrega recalculada;
  - respaldo sin recalcular;
  - libro único de trabajo.
- Mantener la grilla densa, sin frameworks ni Node, con SVG local.
- Verificar con pantallas de 1366 px y zoom de 125 %.

### Otros pendientes
- **Listas que siguen fijas** en el código; habría que medirlas con los datos, como se hizo con el Integral en la Fase 2:
  - rangos de filas del Anexo (`generar_anexo7.MDC`);
  - `LS_INICIO`;
  - `ALCANCE_LS`.
- Palanca FTE para los otros MdC.
- La primera vista previa de «Propagar desde el Indep» tarda unos 20 s tras arrancar, porque calcula las firmas de las hojas. Se podría precalcular al arrancar, como el control de salida.

---

## 4. Reglas que no romper

**Del traspaso:**
- Sin frameworks ni Node.
- Los datos quedan en el equipo.
- Los originales son de solo lectura.
- Se mantienen los vínculos entre MdC.
- El Integral es especial.
- **Si algo es ambiguo, no se escribe.**

**Decisiones del dueño del proyecto:**
- **Objetivo: agilidad.** Todo se hace dentro de la app, sin abrir Excel ni editar libro por libro. Lo descargado ya viene recalculado y con el formato del original. Si algo no se puede automatizar, se dice claro.
- **Salida:** siempre los 6 MdC y el Anexo, cada uno con la misma estructura que su archivo de entrada. Lo que ya venía mal en la entrada no es problema de la salida: solo se alerta lo que dejó la app.
- **Relación entre MdC:**
  - el Indep es el maestro y los demás lo siguen por vínculo;
  - el Integral además sigue a Can+Inf y tiene diferencias propias;
  - no se cortan los vínculos; solo se corrigen los que apuntan a archivos viejos, y lo dudoso se pregunta.
- **Integral:** no volver a poner filas ni columnas fijas; se mide sobre los archivos originales (`estructura_integral.py`).
- **Control de salida:**
  - el reporte va en un **archivo aparte** (`Control_de_salida_*.xlsx`), nunca como hoja dentro de un MdC;
  - cada aviso tiene botón para corregir, con confirmación, y queda en el Registro;
  - las 57 fórmulas del Integral pasadas a valor en las columnas verdes del Dimensionamiento son a propósito (corrección aprobada el 19-12): marcar «Es a propósito», no reponerlas.
- **Propagación (Fase 4):**
  - se escribe solo donde la fila y la columna son las mismas que en el origen (rótulos y forma de las fórmulas);
  - lo demás queda «sin calce» con su motivo;
  - el Registro y la línea base usan la misma regla y deciden lo mismo.
- **Comparativa de rondas:** ✓ = el cambio tiene explicación; ▲ = incongruente (sin fórmula, vacío, número que se aleja mucho). Que un valor suba o baje no es alarma.
- **Libro único:** no cambiar sin volver a probar en Excel real:
  - separador de pestañas = espacio;
  - `calcId` 191029;
  - sin nombres sin uso;
  - vistas personalizadas en vez de macros.
- **GitHub:** nunca se suben MdC, proyectos, datos del cliente ni `usuarios.json` (ver `.gitignore`).

---

## 5. Documentos

| Documento | Para qué |
|---|---|
| [`proyecto_mdc/docs/Traspaso_MdC_Studio.md`](proyecto_mdc/docs/Traspaso_MdC_Studio.md) | El traspaso: fases, criterios y propuesta de navegación |
| [`proyecto_mdc/docs/Diagnostico_MdC_Studio.md`](proyecto_mdc/docs/Diagnostico_MdC_Studio.md) | Diagnóstico y resultado de las Fases 1 a 4, con evidencia y tablas de aceptación |
| [`proyecto_mdc/docs/Brief_MdC_Studio_para_IA.md`](proyecto_mdc/docs/Brief_MdC_Studio_para_IA.md) | Descripción conceptual de la app para otra IA (diseño visual y funciones) |
| `proyecto_mdc/herramientas/mdc_studio/README.md` | Manual de la app, una sección por vista |
| `proyecto_mdc/CLAUDE.md` | Reglas del proyecto y orden de lectura |
| `ESTADO_2026-12-02.md` | Estado de los archivos Ver2.0 (histórico; la ronda vigente es posterior) |
