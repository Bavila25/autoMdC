# Brief para la IA · MdC BBVA Perú: trabajo manual, qué automatizar y qué se edita

> Contexto para un asistente de código (Claude Code / VS Code). Asume que sabes Excel, Python y openpyxl; aquí va lo propio del proyecto. Si algo no está, **léelo de los archivos y verifícalo** antes de suponer. Detalle técnico adicional: `ESTADO_2026-12-02.md` (vigente) y `CONTEXTO_MdC_BBVA_Peru.md` (historia, Ver1.0).

---

## 1. En una página

**El negocio.** Indra/Minsait cotiza servicios gestionados a BBVA Perú (2027–2031). El precio sale de **6 modelos de costos (MdC) en Excel**, uno por escenario de adjudicación. Con ellos se llena el **Anexo 7 Plantilla de cotización**, que es lo que se entrega al cliente.

**Los escenarios.** Los 6 usan la misma plantilla de ~54 hojas:

| Código | Escenario | LS incluidos | Hoja del Anexo | Filas |
|---|---|---|---|---|
| IND | Independiente (**maestro**) | LS1–10 | `02_Servicios` (+ `08_Dotacion` G) | 8–42 |
| BLQ | Bloques | LS1–10 | `03_Bloques` | 8–42 |
| B12 | End User + Canales | LS1–2 | `04_Combinaciones` | 8–17 |
| B13 | End User + Infraestructura | LS1, LS3–10 | `04_Combinaciones` | 18–48 |
| B23 | Canales + Infraestructura | LS2–10 | `04_Combinaciones` | 49–77 |
| T123 | Integración | LS1–10 | `05_Integral` | 8–42 |

Bloques comerciales: M01 = LS1 (Mesa de ayuda y Mesa Móvil), M02 = LS2 (Adquirencia, ATM y Canales), M03 = LS3–10 (Infraestructura).

**Cómo trabaja el usuario (Benjamín), en sus palabras:**
1. Abre el **Independiente** y, desde él, actualiza **MdC por MdC**.
2. Actualiza el **Anexo bloque por bloque**.
3. **"Si se edita un MdC, se deberían ver afectados los otros."**

Lo trabajan como **un solo libro**, con el Independiente como maestro. Hoy todo se hace a mano en Excel, con riesgo de olvidos e inconsistencias.

**Lo que se busca:** automatizar ese flujo sin quitarle control al usuario.
- Que una edición en el maestro se refleje en los demás.
- Que el Anexo se arme solo y quede verificado.
- Que cada precio se pueda trazar hasta su origen.

Todo vive en una app propia, **MdC Studio** (FastAPI + front estático), que ya existe.

---

## 2. Anatomía del MdC (lo que necesitas para no romper nada)

**Flujo de cálculo:** Dimensionamiento → LS1..LS10 → TRANSITION/HNP COSTS → PARAMETERS → COSTS/INCOMES DETAIL → DASHBOARD → PRICING → hojas del Anexo internas del MdC (`01_Cobertura`, `02_Servicios`, `03_Bloques`, `04_Combinaciones`, `05_Integral`, `08_Dotacion`).

**Qué cambia entre escenarios:** solo **Dimensionamiento** y **Costos Relacionados**; el motor es idéntico. En la Ver2.0 hay dos excepciones:
- el Independiente tiene, además, el interruptor de IA (§5);
- en Integración, Dimensionamiento tiene filas con corrimiento de columnas, **fuera de alcance** (§7).

**Dimensionamiento (filas 3–79):**

| Columnas | Contenido |
|---|---|
| C, D, E | servicio, subservicio, perfil |
| F | cantidad (FTE) |
| G | tipo (Junior / Pleno / Senior) |
| I | salario |
| J | prestación alimentaria |
| L | salario revisado |
| M:P | referencia: banda salarial, "OK"/"Ajustar", comentario |
| Q | **Tasa Actual**, solo informativa |
| R | Tasa Nueva |
| S, T, U | Mes −3, −2, −1 |
| V… | Mes 1 en adelante: **V = Mes 1, AH = Mes 13, AT = Mes 25, BF = Mes 37, BR = Mes 49, CC = Mes 60** |

**Filas por LS:** LS1 3–24, LS2 25–46, LS3 47–59, LS4 60, LS5 61–63, LS6 64–65, LS7 66, LS8 67–68, LS9 69–72, LS10 73–79.

**Las LS leen Dimensionamiento por posición** (`LS1!H246 = Dimensionamiento!V3`). Por eso, **mover datos con "Insertar celdas" o cortar y pegar arrastra las referencias**; para moverlos hay que copiar y pegar.

**PRICING:**
- **LS1** tiene un bloque propio. El detalle está en las filas 43–64, que corresponden a `LS1!349–370` y a Dimensionamiento 3–24. El precio se arma en las filas 69–98: Mesa de ayuda = `G93`; perfiles de Mesa Móvil = `G94:G98` = `(G79/5 + G7x)/F7x`.
- **LS2–10:**
  - detalle en las filas 128–181: B = `'LSn'!C…`, D = subservicio, G = costo, K = precio mensual, M = FTE; las filas "Distribuido" se reparten por servicio;
  - resumen en las filas 229–258, con clave = nombre del perfil (col B): F = D + E (directo + distribuido), W = unidades, X..AB = precio por unidad años 1–5, AC..AF = deflactores.
- Las hojas `02_..05_` del MdC hacen `VLOOKUP(E, PRICING!$B$229:$AF$258, 23/27+n)`; para LS1 usan `=PRICING!G93..G98`.

**El margen:**
- el margen real está en `DASHBOARD!C9:C18` (uno por LS);
- en los Mg25: `D6 = 0,25`, `C9 = =D6` y `C10:C18 = =$C$9`;
- la fórmula del precio divide por `(1 − margen − CONFIGURATION!C79 − C86)`, así que cambiar el margen es **exactamente multiplicativo** por LS: f = (1−m0−t)/(1−m1−t).

**Las horas:**
- `CALCULA_TASA3!AE15` y `AP6`, más ~220 constantes en la columna AE (248 en BLQ) que deberían ser `=$AE$15`;
- `COUNTRY DATA!C12` = horas al año del MdC;
- el efecto **no es lineal**: hay que recalcular.

---

## 3. El trabajo manual de hoy, paso a paso

**A. Actualizar los MdC desde el Independiente** (a mano, archivo por archivo)
1. Se edita el Independiente: dotación, sueldos, IPC, interruptor de IA, etc.
2. Se repite el mismo cambio en Bloques, B12, B13, B23 e Integración, **solo donde aplica al escenario**. Por ejemplo, B12 no tiene LS3–10 y B13 no tiene LS2.
3. Se guarda cada archivo en Excel para que recalcule.

**B. Actualizar el Anexo 7 (v2 → v3)**, en este orden:
1. **`08_Dotacion!G` (FTE propuesto):**
   - el valor sale del **Independiente**: `02_Servicios!G` del MdC, que es `PRICING!W230:W258`, emparejado por ID RFP;
   - **nunca** de la hoja `08_Dotacion` del MdC, que está escrita a mano y desactualizada en los 6;
   - solo en filas sin F; F es fijo de BBVA (RFP-35 y 36);
   - la columna H vale F si existe, si no G.
   - Ver2.0: RFP-06 5,2 → 2; RFP-26/27/28 2 → 1.
2. **Por cada bloque**, copiar **H:P como valores** (Fee A1, deflactor A2, fee A2 … deflactor A5, fee A5) desde la hoja homónima del MdC al Anexo. Rangos en §1.
   - Antes de pegar, comprobar que las columnas **A** (alcance) y **D** (ID RFP) calcen en la primera y la última fila.
   - En `04_Combinaciones`, **cada MdC de combinación aporta solo su bloque**, aunque calcule los 3.
3. **La columna G de las hojas de precios no se copia.** Es `=SI('08_Dotacion'!H{f}="";"";'08_Dotacion'!H{f})`, con f = fila de ese RFP en `08_Dotacion`. Si alguien la pisó con un número, se restaura.
4. **HELP-UNIT** (por puesto) y **ATM-UNIT** (por incidencia; el 1.950 del MdC es volumen de incidencias, no FTE) **no llevan G**.
5. **Verificación:**
   - en `01_Cobertura`, columna H, todos los alcances en "Completo";
   - ningún `#`;
   - la columna G coincide con `08_Dotacion!H`;
   - muestra de valores contra el MdC.

**C. Revisiones que se hicieron a mano y encontraron problemas reales:**
- **Interruptor de IA solo en el IND:** los otros 5 siguen con IA, así que el Anexo mezcla criterios.
- **IPC de T123** (`PARAMETERS!L229:M229`) vinculado a un archivo roto (`MdC_Desarro`.xlsx`). El usuario lo re-vinculó al IND.
- **B13!`Dimensionamiento!I85:I86`** leía PARAMETERS y SUMMARY del IND. El usuario lo corrigió a sus propias hojas.
- **B13, fila 75 (RFP-15):** 1 FTE con crecimiento ×1,08/×1,05/×1,03, mientras los demás tienen 2 FTE. Pendiente de decisión.
- **Deflactores negativos:** la columna R del Anexo da OK solo si I, K y M están entre 0 y 1, así que esos alcances quedan en "Pendiente de tarifas".
- **Vínculo externo huérfano en el Anexo:** "Vínculos de libro" aparece en gris porque no se usa; inocuo.
- **`CELL("filename")` en `#VALUE!`** en los títulos (B2) al guardar desde la web: cosmético.

---

## 4. Lo que se busca automatizar (todos los frentes)

| Frente | Qué debe hacer | Prioridad del usuario | Ya existe |
|---|---|---|---|
| **Libro consciente** | Grafo de dependencias entre los 6 MdC. Al editar el IND, mostrar qué cambia en los demás y aplicarlo donde estaban en sincronía, dejando lo propio de cada escenario como conflicto para revisar | **Requerido** | `herramientas/propagar_cambios.py`, `revisar_libro.py`, `auditar_vinculos.py` |
| **Generar Anexo 7** | Botón en la app con el flujo B completo y reporte (cambios, dotación, G, deflactores, verificación) | **Muy bueno** | `herramientas/generar_anexo7.py` (`--solo-revisar`, `--verificar`, `--deflactor-negativo cero`) |
| **Trazabilidad (P9)** | Del precio del Anexo a PRICING (resumen y detalle), LS y Dimensionamiento (FTE, tipo, salario) | **Importante** | `herramientas/trazabilidad.py` (175/175 controles OK) |
| **Guardia de deflactores** | Marcar los negativos y los que bloquean "Completo" antes de exportar | Por revisar | Lo lista `generar_anexo7` |
| **Interruptor de IA global** | Parámetro del Simulador, como margen y horas | Para después | `propagar_cambios` lo replica (probado en BLQ) |
| **Simulador** | Margen, horas, IPC, tipo de cambio, parámetros por LS, viendo el integrado (fee por año y %) | Existente | `mdc_studio/app/sim.py` |
| **MdC único** | Un archivo con selector de escenario y Anexo integrado | Sin prioridad | `scripts_analisis/build_unico.py` (Ver1.0) |

**Lineamiento:** la lógica ya está en las CLI de `herramientas/`. En la app hay que **importarlas y exponerlas** (endpoints en `server.py`, vistas en `static/`), no reescribirlas.

---

## 5. Catálogo de ediciones posibles y su efecto en cadena

"Si se edita un valor del que dependen otros, se mueve el resto." Para cada tipo de edición, esta es la cadena completa.

| # | Edición (dónde) | Común o por escenario | Dentro del MdC | Hacia los otros MdC | Hacia el Anexo |
|---|---|---|---|---|---|
| 1 | **Margen** `DASHBOARD!D6` (o `C9:C18` por LS) | Común (hoy 25% en los 6) | INCOMES → DASHBOARD → PRICING → hojas 02–05; factor exacto por LS | Sin vínculo: replicar en los 6 | Todos los bloques; fees × f; los deflactores no cambian |
| 2 | **Horas** `CALCULA_TASA3!AE15` / `AP6` y `COUNTRY DATA!C12` | Común (1.975,24) | Tasas → LS → todo; no lineal | Replicar; revisar las constantes de AE que no apuntan a `$AE$15` | Todos los bloques |
| 3 | **IPC** `PARAMETERS!L229:Q229` (→ `C229:E229`, aumento salarial anual) | Común | Costos años 2–5 → **deflactores** | **T123 L229:M229 vinculado al IND**; BLQ, B12, B13 y B23 escritos a mano: replicar | Deflactores y fees A2–A5 de todos |
| 4 | **Dotación** `Dimensionamiento!F` y meses `S:CC` | **Por escenario** | LS → PRICING (W = FTE, F = precio) → fee por FTE (el costo fijo se reparte entre menos FTE, por eso **puede subir**) | Replicar solo en los escenarios que incluyen ese LS y donde la fila estaba igual | Precios del perfil + **`08_Dotacion!G`** (desde IND) → columna G de todas las hojas |
| 5 | **Salario** `Dimensionamiento!I` (y J, L) | Normalmente común | Costo del perfil → precio y deflactores | Replicar donde estaba igual | Precios del perfil y de los distribuidos del servicio |
| 6 | **Interruptor IA** `'Costos Relacionados'!D2` + S33:S44, U46:U49; `ITO Palancas` C1, C3:C5; `CANALES Palancas` B4 | Hoy solo IND ("Sin IA") | Costos relacionados → todo (IND −1,35% en ingresos) | **Decisión pendiente**; `propagar_cambios` ya lo replica | Todos los bloques |
| 7 | **Costos Relacionados** (otras celdas) | Por escenario | INCOMES → PRICING | Caso a caso | Bloque del escenario |
| 8 | **Tipo de cambio** `DATA INPUT!D8` | Común | Montos en moneda | Replicar | Todos |
| 9 | **Security año 5** `P170/P171` (horas extra y movilidad) | Hoy IND 0/0, otros 60/10 (diferencia heredada) | LS de Security | Decidir | Bloque Infra |
| 10 | **Deflactor a mano en el Anexo** (I, K, M, O) | — | — | — | **Los fees siguientes NO se recalculan** (son valores): J = H(1−I), L = J(1−K), N = L(1−M), P = N(1−O); la columna R → `01_Cobertura` G/H; repetir en cada hoja donde aparece el perfil |
| 11 | **`08_Dotacion!G`** | — | — | — | Columna H → columna G de 02, 03, 04 y 05 (vía fórmula) |
| 12 | **Nueva versión de archivos** (fecha, sufijos `_1`, `_2`) | — | Cambian los nombres y el índice `[n]` de los vínculos | Re-vincular por **nombre** de archivo, no por índice | Regenerar el Anexo |

**Regla de propagación segura** (la que implementa `propagar_cambios.py`): un cambio del maestro se copia a un destino **solo si la celda del destino era igual a la del maestro antes del cambio**. Si era distinta, es propia del escenario y se informa como conflicto.

---

## 6. Datos de referencia Ver2.0 (para pruebas de aceptación)

**Archivos:** `MdC_DesarrolloServicios_2026_v4.0-2_BBVA_01122026_Ver2.0_<Escenario>_Mg25*.xlsx` y `Anexo_7_Plantilla_de_cotizaci_n_ver3_Mg25.xlsx`.

**Parámetros:** margen 25% y horas 1.975,24 en los 6. IPC: 1,8% / 2,3% / 3% / 2,02% / 3% / 3%.

**Totales:** ingresos del IND 71.217.536 ("Sin IA").

**Fee A1 de Mesa de ayuda por escenario:**

| IND | BLQ | B12 | B13 | T123 |
|---|---|---|---|---|
| 361.086,52 | 368.886,88 | 364.762,42 | 376.540,31 | 363.434,28 |

**Anexo v3 del usuario:**
- las 1.575 celdas de precio = MdC;
- dotación pendiente: 16 celdas (4 en 08_Dotacion y 12 fórmulas G);
- `01_Cobertura`: 17/21 "Completo"; 21/21 si los deflactores negativos se llevan a 0.

**Verificación:** recalcular con **LibreOffice headless**. La receta está en `CONTEXTO` §8 y en `generar_anexo7.recalcular_lo` (`OOXMLRecalcMode=0`). Reproduce Excel con un error menor a 1e-12. Los originales traen ~297 errores de base, que no son tuyos.

---

## 7. Reglas no negociables

1. **No editar valores del modelo sin avisar al usuario.** Proponer, mostrar el impacto y que él decida (memoria del usuario).
2. **Nunca `openpyxl.save()` sobre un MdC.** Se pierden 111 gráficos, comentarios y la caché de vínculos externos. Usar `herramientas/mdc_studio/app/xlsx_io.write_package`, que edita el XML quirúrgicamente, expande fórmulas compartidas, marca `fullCalcOnLoad` y quita `calcChain`.
3. **No tocar los originales.** Escribir siempre en copias o en una carpeta de salida.
4. **Las herramientas leen los valores en caché de Excel.** Después de escribir un MdC, el usuario debe abrirlo en Excel y guardarlo (o tú recalculas con LibreOffice solo para verificar) antes de generar el Anexo.
5. **Integración (T123), corrimiento de 4 columnas en Dimensionamiento** (filas 3–11, 15–16, 19–24, 26–33, 35–42, 45–46, 59–63, 73–79): **fuera de alcance por decisión del equipo**. No proponerlo, no aplicarlo y excluir esas filas de cualquier propagación.
6. **Fórmulas que se le dictan al usuario:** su Excel está en **español** (`SI`, `Y`, separador `;`, decimal `,`). Escrito `1.43`, lo lee como **143**.
7. **Decisiones abiertas que no toma la IA:**
   - IA con o sin, en los 6;
   - qué hacer con los deflactores negativos;
   - RFP-15 en B13;
   - Security año 5.
8. **Vínculos externos:** el `[n]` cambia por archivo; identificar siempre por nombre de destino (`auditar_vinculos.py`).

---

## 8. Mapa del repositorio

```
proyecto_mdc/
  CLAUDE.md                     entrada y reglas
  BRIEF_IA_MdC_BBVA.md          este archivo
  ESTADO_2026-12-02.md          estado vigente, secuencia de comandos, inventario manual → herramienta
  OBJETIVO_App_MdC_BBVA.md      objetivo de la app, procesos P1–P10 (cifras Ver1.0)
  CONTEXTO_MdC_BBVA_Peru.md     referencia técnica (Ver1.0)
  herramientas/
    revisar_libro.py            consistencia entre los 6 + vínculos (diagnóstico)
    propagar_cambios.py         base | revisar | aplicar (maestro → los demás, en copias)
    generar_anexo7.py           P7 (+ --verificar, --deflactor-negativo)
    trazabilidad.py             P9
    auditar_vinculos.py, comparar_versiones.py
    mdc_studio/app/             xlsx_io.py, model.py, sim.py, server.py, static/
    mdc_cli.py, *.bas
  scripts_analisis/             construcción del MdC único y análisis (Ver1.0)
  MdC_originales/               aquí van los 6 MdC Ver2.0 y el Anexo (no versionados)
```

**Secuencia típica:**

```bash
python herramientas/revisar_libro.py --mdc-dir MdC_originales                       # diagnóstico
python herramientas/propagar_cambios.py base    --mdc-dir MdC_originales            # al cerrar versión
python herramientas/propagar_cambios.py revisar --mdc-dir MdC_originales            # tras editar el IND
python herramientas/propagar_cambios.py aplicar --mdc-dir MdC_originales --salida-dir MdC_propagados
python herramientas/generar_anexo7.py --mdc-dir MdC_originales --anexo <Anexo> --salida <nuevo> --verificar
python herramientas/trazabilidad.py   --mdc-dir MdC_originales
```

---

## 9. Primer encargo sugerido

Integrar en MdC Studio el **libro consciente**:
- al cargar, `revisar_libro` (panel de alertas);
- al editar una celda del IND, previsualizar `propagar_cambios revisar` (qué MdC y qué celdas cambian, y conflictos);
- botón "Aplicar a copias";
- después, el botón **"Generar Anexo 7"** y una vista de **trazabilidad** por celda.

**Criterio de aceptación:** reproducir por la app el resultado que ya dan las CLI con los archivos Ver2.0 (§6).
