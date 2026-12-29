# MdC Studio · Diagnóstico (Fase 1) y resultado de las Fases 2 a 4

> Respuesta a la Fase 1 de `Traspaso_MdC_Studio.md`. **No se modificó código.** Fecha: 28-12-2026.
>
> **Actualización, mismo día: la Fase 2 está hecha.** Ver la sección 9 al final.
>
> Cada afirmación lleva su tipo de evidencia:
> - **[B]** dicho en el brief;
> - **[C]** observado en el código;
> - **[E]** comprobado ejecutando algo (pruebas o mediciones sobre los archivos reales del proyecto activo; solo se
>   imprimieron filas, columnas y conteos, nunca contenidos);
> - **[H]** hipótesis o recomendación.

---

**FASE:** 1 — Diagnóstico.

**ARCHIVOS INSPECCIONADOS:**
- `herramientas/mdc_studio/app/`: `paquete.py`, `escenario.py`, `traer.py`, `comparativa.py`, `comparar.py`,
  `lado.py`, `model.py`, `anexo_vivo.py`, `sim.py`, `libro.py`, más el encabezado de los demás módulos;
- `herramientas/`: `revisar_libro.py`, `propagar_cambios.py`, `generar_anexo7.py`;
- `tests/`.

## 1. Mapa del proyecto

```
herramientas/                      CLI originales, importadas por la app (no son paquete: se agregan a sys.path)
  revisar_libro.py                 constantes del modelo: LS_INICIO, T123_CORRIDAS, ALCANCE; revisión de consistencia
  propagar_cambios.py              propagación con línea base (vista Libro)
  generar_anexo7.py                MDC = {código: (patrón, hoja del Anexo, fila inicial, fila final)}
mdc_studio/
  iniciar.py / iniciar.bat         arranque (.venv, unión C:\MdC_ws para rutas cortas)
  app/server.py                    FastAPI: ~100 rutas /api/*, estado global W (Workspace)
  app/model.py                     Workspace: índice de los MdC, Registro (journal.json), edit(), save_version()
  app/xlsx_io.py                   lectura (openpyxl read-only) y escritura por XML (write_package)
  app/paquete.py                   Cambios automáticos: propagacion(), errores_mdc(), ejecución por pasos
  app/escenario.py                 palancas (IPC, tasas, sueldos, FTE…): las usan Simulador y paquetes
  app/traer.py + vinculos.py       Traer fórmulas, traducción de vínculos [n]
  app/comparar.py / lado.py        Comparar A–B (por dirección) y lado a lado
  app/comparativa.py + ediciones.py  Comparativa de rondas (emparejamiento por concepto, reglas ✓/▲)
  app/anexo_vivo.py                Anexo por bloque (rangos de generar_anexo7.MDC)
  app/consolidado*.py              Un solo libro (exportar/importar)
  app/descargas.py, nombres_salida.py  salida recalculada
  app/procesos.py, hilos.py, metricas.py  rendimiento y tiempos de uso
  app/static/*.js|css|html         frontend plano, sin build
  tests/                           20 archivos, unittest/pytest
```

## 2. Flujo de datos relevante [C]

1. **Lectura:** `model.Workspace` indexa `originales/*.xlsx` con caché en `.cache`. Los originales no se escriben nunca.
2. **Edición:** `Workspace.edit(sheet, changes, label)` en `model.py:1066` agrega una entrada a `self.journal`, que se
   guarda en `journal.json`. Todo lo que escribe en los MdC pasa por aquí: grilla, palancas (`escenario.aplicar`),
   paquetes, Traer fórmulas, propagación del Libro e importación del consolidado. Por eso todo es reversible.
3. **Vista:** `contenido_actual(code, hoja, celda)` = original + Registro.
4. **Salida:**
   - `save_version()` (`model.py:1190`) escribe copias con `escribir_editado()`, que usa `xlsx_io.write_package()`
     en procesos aparte;
   - `descargas.py` recalcula con Excel;
   - el recálculo usa LibreOffice o Excel.
5. **Anexo:** `anexo_vivo.AnexoVivo` escribe el Anexo del proyecto por bloque, con copia previa en `_retirados/`.

**Puntos de escritura en los MdC:** solo `Workspace.edit` (en el Registro) y `write_package` (en las copias de salida).
**Punto de escritura en el Anexo:** `AnexoVivo`.

## 3. Lógica de correspondencia del Integral (el riesgo prioritario)

### 3.1 Dónde está [C]

La única fuente es una **lista fija de 47 filas**: `revisar_libro.py:50-51`, `T123_CORRIDAS`. La usan cinco lugares,
**con dos supuestos que se contradicen**:

| Dónde | Qué supone | Qué hace con las filas de la lista |
|---|---|---|
| `escenario.py:162-165` (palanca **FTE**: Simulador y paquetes) | la curva está **4 columnas a la derecha** | multiplica `W:CG` en vez de `S:CC` |
| `paquete.py:208-211` (propagación del paquete) | M en adelante, **corrido a la izquierda** | no propaga columnas ≥ M (las cuenta como «corrida») |
| `propagar_cambios.py:143-163` (propagación del Libro) | igual que el paquete | no propaga columnas ≥ M |
| `traer.py:418-424, 506-507` (Traer fórmulas) | busca la tasa `LSn!G` en M o en Q; si no la encuentra, usa la lista | bloquea la celda si origen y destino no coinciden |
| `revisar_libro.py:221` (¿Está consistente el libro?) | — | **salta la fila entera**: no informa diferencias del Integral en esas 47 filas |
| `paquete.py:504-505` (aviso de la vista previa) | — | avisa «en sus filas corridas se usa la curva W:CG» |

Solo la Comparativa (`comparativa.py:428-431, 641-652`) detecta el corrimiento **con los datos**: mira si la tasa está en
M o en Q.

### 3.2 Qué hay de verdad en los archivos [E]

Medición sobre el proyecto activo (archivos vigentes de la Ronda 3), Dimensionamiento del Integral contra
el Indep, filas 3-80:
- se compara la forma de cada celda (fórmula en R1C1 relativo, número, texto) y se busca el corrimiento k entre −6 y
  +6 que mejor calza, por tramo;
- script: `scratchpad/desfase_t123.py`.

| Tramo | Filas con k = 0 | Filas con otro k | Calce con k = 0 |
|---|---|---|---|
| M:V | 78 / 78 | 0 | 3/3 a 8/9 por fila (la celda que no calza es Q: en el Integral la tasa es un número, no `LSn!G`) |
| W:CC | 78 / 78 | 0 | 50/59 a 59/59 |

**Conclusión [E]:** en esta ronda el Dimensionamiento del Integral **está alineado con el Indep en todas las filas**. La
lista fija marca 47 filas como corridas: las 47 son falsas. El riesgo no es el que decía el brief («M:V alineado y
W:CC corrido»): es **la lista misma, que ya no corresponde a ningún tramo**.

### 3.3 Efecto concreto en este proyecto [E]

| Operación | En las 47 filas de la lista | Gravedad |
|---|---|---|
| **Palanca FTE en el Integral** (Simulador «▶ Simular», «Aplicar al registro», paquetes) | **No multiplica 67 números de S:V** (los primeros meses de la curva) y **multiplica 47 números de CD:CG**, columnas que no son curva | **Alta: escribe mal, en silencio.** El aviso de la vista previa lo presenta como correcto. |
| Propagación (paquete y Libro) | No propaga M en adelante: lo cuenta como «corrida» | Media: no escribe mal, pero deja sin propagar y nadie lo nota |
| Traer fórmulas al Integral desde otro MdC | La tasa en Q del Integral es un número (47/47), así que la detección cae en la lista: bloquea columnas ≥ M | Baja: bloquea de más, con un motivo falso |
| Revisión de consistencia (Libro) | No informa nada del Integral en esas filas | Media: punto ciego en la revisión |

**¿Ya hizo daño? [E]:** no. En ningún proyecto del espacio de trabajo hay ediciones del Registro en CD:CG del Integral
(el Registro del proyecto activo está vacío; el de «Ronda 3 (16-12)» tiene 13 entradas, ninguna en esas columnas).

### 3.4 Pruebas que cubren esto [C]

- Ninguna prueba cubre la palanca FTE en el Integral, la cuenta «corrida» del paquete ni `corrida_t123` del Libro.
- Solo `test_traer_formulas.py:195` prueba la detección por tasa, con un caso sintético.

## 4. Otras listas fijas del modelo [C]

Mismo tipo de riesgo, de menor urgencia.

| Constante | Dónde | Qué fija |
|---|---|---|
| `LS_INICIO` | `revisar_libro.py:46` | primera fila de cada LS en Dimensionamiento (3, 25, 47, 60…) |
| `FILAS_DIM = range(3, 80)` | `escenario.py:55` | filas donde actúan sueldos y FTE |
| `MDC` (rangos del Anexo) | `generar_anexo7.py:47-53` | p. ej. EU+Can 8-17, Integral 8-42 |
| `ALCANCE_LS` | `sim.py:27-31` | LS que cotiza cada escenario (margen por precio objetivo) |
| `HOJAS_CONTROL` | `paquete.py` | 6 hojas que revisa el control de salida |

[H] Si una ronda agrega filas, todas fallan en silencio. Conviene verificarlas contra el archivo al abrir el proyecto,
como el Integral.

## 5. Propagación por dirección [C]

`paquete.propagacion()` (`paquete.py:189-232`) escribe en el destino si:
1. el destino **original** es igual al Indep original en esa dirección;
2. el destino actual sigue igual a su original.

La comparación es `canon()` + `is_formula()`. Las fórmulas se copian como texto, sin ajustar referencias.
`propagar_cambios.py` hace lo mismo con línea base: **son dos implementaciones distintas** [C]. (Resuelto en la Fase 4, §11.)

[H] El caso límite del brief (filas desplazadas con contenido casualmente igual) no está medido. Con el Integral
alineado pierde urgencia, pero sigue valiendo para filas insertadas.

## 6. Pruebas existentes

- **Cómo se corren:** `.venv\Scripts\python.exe -m pytest -q -p no:cacheprovider tests`, desde
  `herramientas\mdc_studio`.
- **Resultado [E]:** 179 pasan y 3 se saltan (las que requieren Excel o LibreOffice). Se corrieron hoy con este mismo
  código, después de los últimos cambios. No se volvieron a correr porque no cambió nada.
- **Cobertura:** la tabla del brief vale. Agrego que **no hay ninguna prueba que use la estructura real del Integral**:
  todas son sintéticas.

## 7. Riesgos ordenados

1. **Palanca FTE en el Integral escribe en columnas equivocadas** (§3.3). Hoy, con los archivos reales. Afecta al
   Simulador y a los paquetes.
2. **La revisión de consistencia no mira 47 filas del Integral** (§3.3).
3. **La propagación salta celdas del Integral** que sí son propagables, y lo informa como «corrida» (§3.3).
4. **Dos motores de propagación** con reglas casi iguales (§5).
5. **Rangos fijos del Anexo y de las LS** (§4).
6. **Comparar por posición**: sin cambios respecto del brief.

**El brief tenía mal el riesgo del Integral.** Lo escribí a partir de una nota del análisis del 16-12 («W:CC sigue
corrido»). Los archivos actuales (posteriores a la corrección de meses del 19-12) ya no lo están.

## 8. CAMBIO MÍNIMO PROPUESTO (para la Fase 2, a la espera de aprobación)

1. **Una sola función de estructura**, `estructura_integral(ws)`:
   - mide por fila y por tramo (M:V, W:CC) el corrimiento del Integral contra el Indep, con el método de §3.2;
   - devuelve `{fila: {tramo: (k, confianza)}}`;
   - se calcula al indexar y se guarda en caché por firma de archivo.
2. **Reemplazar la lista fija** en los 5 usos de §3.1 por esa función:
   - k = 0 con confianza alta → se trata como cualquier otro MdC;
   - k ≠ 0 con confianza alta → se aplica el corrimiento medido, solo en ese tramo;
   - confianza baja o contradictoria → **se bloquea** la escritura en ese tramo y se informa «correspondencia no
     demostrada».
3. **Protección inmediata** (si se prefiere un paso más chico antes del punto 2): bloquear la palanca FTE en el Integral
   cuando la lista fija y la medición no coinciden, que es el caso de hoy. Quitar el aviso de `paquete.py:505`.
4. **Mostrar la estructura medida** en la vista Libro: «Integral: alineado con el Indep (78/78 filas)» o qué tramos
   están corridos.

**ARCHIVOS QUE MODIFICARÍA:**
- nuevo `app/estructura.py`;
- `escenario.py`, `paquete.py`, `traer.py`;
- `propagar_cambios.py` y `revisar_libro.py`: solo para recibir la estructura como parámetro, sin cambiar su interfaz de
  línea de comandos;
- `libro.py`/`static/libro.js` para mostrarla;
- pruebas nuevas.

**PRUEBAS NUEVAS** (sintéticas, sin datos del cliente). En cada caso se prueban por separado la palanca FTE, la
propagación del paquete, la del Libro, Traer fórmulas y la revisión:
- Integral alineado: todo se trata como en los demás MdC (hoy fallaría: reproduce el error de §3.3);
- corrimiento uniforme de 4 columnas en toda la hoja;
- M:V alineado y W:CC corrido (el caso que suponía el brief);
- corrimiento distinto por fila;
- columna insertada a mitad del rango;
- fila ambigua (vacía o repetida): bloquea;
- deshacer lo aplicado deja el Registro como estaba.

**CRITERIOS DE ACEPTACIÓN:**
- con los archivos reales del proyecto activo, la palanca FTE +10 % en el Integral toca exactamente las mismas columnas
  que en el Indep (S:CC, F, H) y ninguna de CD:CG;
- la revisión de consistencia informa también las filas del Integral;
- la propagación ya no cuenta celdas «corrida» en este proyecto;
- ningún caso ambiguo escribe;
- las 179 pruebas actuales siguen pasando.

**¿REQUIERE APROBACIÓN ANTES DE IMPLEMENTAR?:** sí.


---

## 9. Fase 2: hecho (28-12-2026, aprobado por el dueño)

**Qué cambió:**
- **Medición única** `herramientas/estructura_integral.py`, sin dependencias, y su envoltura con caché
  `mdc_studio/app/estructura.py`:
  - compara la forma de cada celda (R1C1 relativo para la misma hoja; las referencias a otra hoja quedan tal cual;
    mismo tipo vale medio punto) y busca k entre −6 y +6 por fila y tramo (M:V, W:CC, CD+);
  - otro k solo si deja como mucho la mitad de los descalces y calza al menos 3 celdas más; si no, queda
    **sin demostrar**;
  - se mide sobre los **archivos originales**: si se midiera con las ediciones, propagar muchas celdas del Indep
    cambiaría su forma (se vio: 4.926 falsos «sin calce»).
- **Los 5 usos de la lista fija ahora usan la medición:** `escenario.py` (FTE), `paquete.py` (propagación y aviso),
  `traer.py`, `propagar_cambios.py` y `revisar_libro.py`. `T123_CORRIDAS` se eliminó.
- **FTE sin correspondencia demostrada:** `ValueError` con las filas. En la vista previa del paquete sale como
  bloqueo, no como error.
- **Vista Libro:** muestra «Estructura del Integral». Comparar (Dimensionado) solo avisa si el Integral no calza en las
  filas de Mesa. La columna del paquete pasó a llamarse «Integral sin calce».
- **Respaldos:** `MdC\_respaldos\*_2026-12-28_estructura.*`.

**Criterios de aceptación con una copia del proyecto real [E]** (ya borrada):

| Criterio | Resultado |
|---|---|
| FTE +10 % en el Integral: columnas fuera de F/H/S:CC | 0 (antes 47 en CD:CG) |
| FTE: S:V en las 47 filas de la lista vieja | 67 celdas multiplicadas (antes 0) |
| Propagación de 5.350 celdas del Indep (M+, filas 3-79) | 5.185 se propagan, 164 conflictos, **1** sin calce (fila 66 desde CD, que de verdad no calza) |
| Revisión del libro: celdas del Integral informadas | 26 (antes 7) |
| Pruebas | 190 pasan, 3 se saltan (antes 179): 11 nuevas en `tests/test_estructura.py`, y `test_traer_formulas` arma el corrimiento en el archivo |
| Vista Libro en Edge sin ventana | se ve el texto, 0 errores de JS |

**Lo que queda «sin demostrar» en los archivos reales:** 15 filas fuera de la zona de trabajo (1-2, 66 desde CD,
82-83, 99-103, 134-137, 169). Ahí no se escribe nada automático en el Integral.

**Pendiente:** Fases 3 a 5 del traspaso. Las otras listas fijas de §4 (rangos del Anexo, LS, alcance) siguen fijas.

## 10. Fase 3: control de salida, hecho (28-12-2026)

**Qué se hizo [C]:**
- `mdc_studio/app/control.py` (nuevo; solo lee) compara la salida con la entrada de cada MdC y da 3 niveles:
  - **Bloqueo:**
    - MdC editado y sin recalcular;
    - error de Excel nuevo (el original no lo tenía en esa celda);
    - total que se cumplía en el original y ya no se cumple.
  - **Advertencia:**
    - fórmula del original que pasó a valor fijo o quedó vacía;
    - fórmula editada que lee un archivo roto o de otra versión;
    - Anexo distinto de su MdC.
  - **Información:** lo que ya venía en la entrada (errores y vínculos previos), celdas manuales del Anexo, proyecto
    sin Anexo.
- **Totales controlados:**
  - `PRICING!H27 = Σ H16:H25`;
  - LS de PRICING = Σ de sus 5 años en INCOMES DETAIL.
  - Se verificó que las dos identidades se cumplen en los 6 MdC reales (diferencia ~1e-16) [E].
- **Dónde aparece:**
  - en el cuadro «Descargar» (`static/control.js`): al abrirlo y, de nuevo, después del recálculo de la descarga;
  - si no sale validado, el archivo igual baja, pero el cuadro queda abierto con lo que hay que revisar;
  - cada celda señalada es un enlace a la grilla.
- **Registro:** cada descarga deja constancia en `controles_salida.json` del proyecto (últimos 30).
- **Ruta:** `GET /api/control`.
- **Respaldos:** `MdC\_respaldos\*_2026-12-28_control.*`.

**Aceptación con una copia de «Ronda 3 (16-12)» [E]** (ya borrada):

| Criterio | Resultado |
|---|---|
| Tiempo del control, 6 MdC + Anexo | 3,5 s; el mismo resultado en cada corrida |
| Advertencia real | Integral: 57 fórmulas reemplazadas por valor (Dimensionamiento, columnas verdes AT, BF, BR, AH…), lo mismo que se corrigió a mano el 19-12 |
| Información | 12 ítems: errores que ya traían los originales (105 a 212 por MdC), vínculos previos a archivos rotos u otra versión, proyecto sin Anexo |
| Bloqueos | 0 con todo recalculado. Con ediciones sin recalcular, ese MdC sale bloqueado (prueba sintética) |
| Cuadro Descargar en Edge sin ventana | «▲ 1 advertencia por revisar», 12 enlaces, el clic lleva al Integral, Dimensionamiento; 0 errores de JS |
| Descarga del Integral | baja el archivo, repite el control después del recálculo, el cuadro queda abierto y queda la constancia |
| Pruebas | 199 pasan, 3 se saltan: 9 nuevas en `tests/test_control.py` |

**Límites [C]:**
- Los totales son solo esas dos identidades: no se controla todo el modelo.
- «Error nuevo» se compara celda por celda con los valores del original. Un error que cambió de celda cuenta como
  nuevo.
- El control no impide la descarga: informa. Se dejó así para no frenar una entrega por algo que ya venía mal; se puede
  cambiar a impedirla si hay bloqueos.

**Pendiente:** Fase 4 (un solo motor de propagación) y Fase 5 (navegación).

### 10.1 Reporte y correcciones desde el control (28-12-2026, pedido del dueño)

**Decisiones del dueño:**
- reporte en un **archivo aparte**, no como hoja dentro de los MdC, que mantienen la estructura de la entrada;
- **botones para corregir** cada tipo de aviso, siempre con confirmación.

**Qué se hizo [C]:**
- **Reporte:** `reporte_xlsx` arma un libro con hojas Resumen, Hallazgos (uno por fila, con «Lo causó») y Celdas (todas, una por fila).
  - Con varios archivos va dentro del .zip; con uno solo, baja aparte (el MdC sigue bajando tal cual).
  - Ruta `GET /api/control/reporte` para bajarlo en cualquier momento.
- **Causa de un error nuevo:** se sigue la cadena de errores nuevos hasta el primero (el que no lee otro error nuevo) y se buscan ediciones en esa celda o en lo que lee.
- **Causa de un total roto:** solo ediciones que tocan una fórmula, porque un dato editado no descuadra una suma.
- **Correcciones** (`POST /api/control/corregir`), todas en el Registro:
  - reponer fórmulas;
  - «es a propósito», guardado en `control_aceptados.json` y válido mientras la celda siga igual;
  - apuntar vínculos al MdC del proyecto, con el adaptador de «Traer fórmulas»;
  - deshacer las ediciones causantes;
  - actualizar el Anexo.

**Aceptación con una copia de «Ronda 3 (16-12)» [E]** (ya borrada):

| Criterio | Resultado |
|---|---|
| «Es a propósito» en las 57 fórmulas del Integral | la advertencia pasa a información, 0 entradas nuevas en el Registro |
| «Reponer fórmulas» | 57 repuestas en 0,1 s, en 1 entrada del Registro |
| Error provocado: un texto en Dimensionamiento!F15 del Integral, recalculado con Excel | 5 celdas con error nuevo; **Lo causó: Dimensionamiento!F15** (exacto) |
| «Deshacer esa edición» desde Edge | F15 vuelve a su valor; el control pasa a «sin recalcular», que es lo correcto hasta el próximo recálculo |
| Reporte de esa descarga (un archivo) | bajó aparte: 1 bloqueo con su causa, 5 celdas; el Integral entregado tiene las mismas 53 hojas que el original |
| Pruebas | 208 pasan, 3 se saltan: 9 nuevas en `test_control.py`; 2 pruebas de descarga ajustadas para aceptar el reporte en el .zip |

**Límites [C]:**
- **La causa es una pista, no una prueba.** Se busca hasta 1 nivel detrás del primer error (2 niveles para los totales), en rangos de hasta 400 celdas. Si no se encuentra, se dice y no hay botón.
- **«Deshacer» vuelve la celda al original:** si la edición tenía una parte buena, también se pierde. Por eso pregunta, y se puede deshacer desde el Registro.

**Velocidad [E]:** en el proyecto activo el control tardaba 11 s cada vez en la app, porque releía todas las hojas de los
originales para contar lo que ya traían. Ahora ese resumen se calcula una vez por archivo (por su hash), al arrancar.
Resultado: 1,2 s el primer control y 0,3 s los siguientes.

## 11. Fase 4: propagación, hecho (28-12-2026)

### 11.1 La regla de antes [C] [E]
Lo descrito en §5. Una celda del Indep se escribía en un destino si el destino tenía en **esa misma dirección** el
valor original del Indep. No se miraba si la fila y la columna eran las mismas.
- **[E] El riesgo era real.** Con una fila insertada en el destino, la fila 15 del Indep es la 16 del destino. Si la 15
  del destino tenía por casualidad el mismo valor, la regla escribía ahí. Está reproducido en
  `test_propagacion.DosCaminos.test_registro`.
- **[E] En la Ronda 3 cerca del 99,7 % de filas y columnas ya calzaban.** Por eso el riesgo es puntual y no masivo.
  Hay unas 420.000 celdas en sincronía por MdC.
- **[C] Había dos implementaciones,** `paquete.propagacion` (Registro) y `propagar_cambios.clasificar_destino` (línea
  base), con dos igualdades distintas. **[E]** Con las mismas 3.343 ediciones no decidían igual:
  - en PRICING!L203, el Indep y los Bloques difieren en 2·10⁻¹⁶: para el Registro era conflicto y para la línea base, propagación;
  - en «Modelo Princing», que solo existe en el Indep, el Registro decía «sin hoja» y la línea base, conflicto.
- **[C] Una segunda edición del mismo valor** daba conflicto en el Registro. El destino tenía el valor intermedio
  ya propagado, no el original.

### 11.2 Qué se hizo [C]
- **`herramientas/propagacion.py` (nuevo), una sola regla:**
  - `firma` y `lineas`: texto normalizado o forma R1C1 de la fórmula por celda; los números no cuentan;
  - `Calce(origen, destino).motivo(r, c)`: None si la fila y la columna son las mismas, si no el porqué;
  - `decidir(antes, ahora, actual, igual, motivo)`: sin calce → ya igual → se propaga → conflicto;
  - `mismo_numero`: la igualdad numérica de los dos caminos.
- **Identidad de una línea** (fila o columna; se prueban corrimientos de ±6):
  - si tiene rótulos, se mide con los rótulos;
  - **corrida** si un único corrimiento ≠ 0 explica la línea mucho mejor que el 0;
  - **calza** si al menos la mitad coincide en su lugar, o si hay coincidencias y ninguna contradicción;
  - si no hay evidencia (solo números), deciden las vecinas hasta 6 líneas: las dos calzan, o es el borde y la única calza;
  - si no, **sin calce**;
  - aparte, `bloque_movido` detecta un tramo de fórmulas que se movió con el rótulo quieto (PARAMETERS 223-227).
- **Registro** (`app/paquete.py::propagacion`):
  - `antes` = el original del origen más los valores intermedios del Registro, lo que arregla la segunda edición;
  - el T123 Dimensionamiento sigue con la estructura por tramos de la Fase 2;
  - nuevo conteo `sin_calce` y lista con motivo en la vista previa y el resultado (`static/paquete.js`).
- **Línea base** (`herramientas/propagar_cambios.py::clasificar_destino`):
  - misma regla, medida contra la línea base;
  - nuevo estado «sin hoja en el destino»;
  - vista Libro con la columna «sin calce» (`static/libro.js`).
- **`app/estructura.py::calce`:** firmas en caché por (hash del archivo, hoja), hasta 400 hojas.
  - Se guardan solo las filas; las columnas se arman al medir y viven lo que dura una propagación.
  - **[E]** Con las 50 hojas × 6 MdC retiene 105 MB; guardando filas y columnas eran 681 MB.
- **`app/model.py::_sheet`:** candado en el LRU de hojas en memoria.
  - **[E]** La vista previa daba «Internal Server Error» (`OrderedDict mutated during iteration`) si coincidía con la precarga del arranque.
  - El error ya existía; la propagación, que ahora lee más hojas, lo hacía más probable.

### 11.3 Aceptación con una copia del proyecto activo (Ronda 3) [E] (ya borrada)
3.343 constantes editadas en el Indep, 1 de cada 4 números en 42 hojas.

| Criterio | Resultado |
|---|---|
| Celdas que escribe la regla nueva vs. la de antes | BLQ 3.230 vs 3.229 · B12 3.236 vs 3.236 · B13 3.233 vs 3.234 · B23 3.233 vs 3.232 · T123 3.224 vs 3.224. Las diferencias: PRICING!L203 en BLQ, B12 y B23 (antes conflicto por 2·10⁻¹⁶) y PRICING!E171 en B12 y B13 (fila corrida, ya no se escribe) |
| Sin calce en esa prueba | 7 celdas: ITO Palancas!C15 en los 5 (el Indep tiene ahí un bloque que los demás no tienen; antes era conflicto) y PRICING!E171 en EU+Can y EU+Inf (fila corrida −1) |
| Registro y línea base con las mismas ediciones | **idénticos** en los 5 destinos: mismas celdas escritas, mismas sin calce |
| Protección: celdas en sincronía que la regla nueva bloquea | BLQ 1 · B12 27 · B13 27 · B23 4 · T123 86 (de ~420.000 cada uno) |
| …dónde | T123 PRICING 193-201 (rótulos distintos: 85), B12/B13 PRICING 171 (fila corrida: 26), B23 Dimensionamiento 77/78/80 (bloque de columnas movido: 3), Catálogo 37 (fila solo con números y vecinas que no calzan: 1) |
| Tiempo de la vista previa | 22 s la primera vez (firmas de 42 hojas × 6 MdC), 3 s las siguientes |
| En la app (Edge sin ventana) | «Propagar desde el Indep» muestra la tabla «Sin calce: no se escriben (7)» con el motivo de cada celda |
| Pruebas | 224 pasan, 3 se saltan; `test_propagacion.py` nuevo (16 pruebas, incluidos los dos caminos sobre el mismo libro) |

### 11.4 Riesgos y límites
- **[H] Corrimientos de más de 6 filas o columnas.** No se ven como «corrida»: quedan sin calce por rótulos distintos. Es seguro (no se escribe), pero hay que revisarlo a mano.
- **[C] Bloques solo de números.** Se deciden por sus vecinas. Un bloque numérico entero insertado entre filas que sí calzan **no se detecta**: no hay nada que medir. Es el mismo límite que tenía Excel a mano.
- **[C] Rótulos repetidos.** Si dos filas tienen el mismo rótulo, solo cuenta como corrida un corrimiento único. Si hay empate, queda sin calce.
- **[E] La primera vista previa tras arrancar tarda unos 20 s** en un proyecto grande, por las firmas. Se podría precalcular al arrancar, como el control de salida, si molesta.
