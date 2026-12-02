# Contexto completo · MdC BBVA Perú 2027-2031

> Documento de traspaso para continuar en **Claude Code** o **VS Code**.
> Reúne lo analizado y construido hasta el 11-11-2026: estructura de los Modelos de Costos (MdC), diferencias entre los 7 escenarios, hallazgos, celdas clave, herramientas desarrolladas, cómo se verificaron y pendientes.
> Si lo usas con Claude Code, puedes guardarlo como `CLAUDE.md` en la raíz del proyecto (o referenciarlo desde ahí).

---

## 0. TL;DR

- Hay **7 MdC** (uno por escenario de cotización) con **la misma plantilla de 53 hojas**. El **99,6%** de sus 426.369 celdas es idéntico.
- Las diferencias reales están en: **Dimensionamiento** (FTE y curvas), **Costos Relacionados** (cantidades año 1-5 y sinergias), **horas** (CALCULA_TASA3 / COUNTRY DATA) y **salarios** (solo el Integral).
- **El margen real es `DASHBOARD!C9:C18`** (una celda por LS). En los originales, "Insert Margin here" (`DASHBOARD!D6`) no mueve nada; el MdC **Mg25** lo conectó (`C9 = =D6`).
- **El margen se simula de forma exacta, sin recalcular:** precio × (1 − m₀ − t)/(1 − m₁ − t) por LS, y los deflactores no cambian. Está verificado contra el Mg25 y con recálculos reales (≤ 1e-12). Es la base del **Simulador** de MdC Studio.
- **Versiones del Independiente:**
  - IND (anterior) → IND_1 (actual): horas, Security año 5 y BR63.
  - IND_1 → IND_MG25: solo el margen (25%), más la tabla Resumen actualizada.
  - Detalle en §4.1.
- **El MdC Integral tiene un error de estructura:** su Dimensionamiento está desplazado 4 columnas, así que sus precios están mal calculados. Corregido, el Fee A1 baja ~1,2% en promedio.
- **`Independiente.xlsx` es una versión anterior** (horas 1.915/2.232). La vigente es `Independiente_1.xlsx` (1.975,24 h); la diferencia es +12,5% en el precio total.
- Herramientas construidas:
  - MdC consolidado con selector de escenario (xlsx).
  - **MdC Studio**: app web local para editar los 7 MdC a la vez.
  - **mdc_cli.py**: CLI para comparar y sincronizar con pandas/openpyxl.
  - Inventario de variaciones (xlsx).
- **Regla de oro técnica:** nunca guardar estos MdC con `openpyxl.save()`, porque borra 111 gráficos, comentarios y otros objetos. Hay que editar el XML de la hoja directamente (ver §8).

---

## 1. La licitación

| Campo | Valor |
|---|---|
| Cliente | BBVA Perú |
| Oferente | Indra / Minsait |
| Contrato | 01/01/2027 – 31/12/2031 (60 meses) + 3 meses de transición |
| Moneda | PEN (S/.); el tipo de cambio EUR/PEN está en `TC_EUR_PEN` |
| IGV | 18% |
| Margen objetivo | 23% (`DASHBOARD!C9`) |
| Formato de cotización | **Anexo 7** (`Anexo_7_Plantilla_de_cotizaci_n_ver1.0.xlsx`) |

### Modelo comercial
- **Unitario** (`02_Servicios`, S01-S14): Mesa de Ayuda, Mesa Móvil, Soporte Canales, Monitoreo ATMs, Adquirencia, FU Producción, FU Entornos Previos, MET, Security, Act. SO y SW Base, Licencias & Automatización, Continuidad, Sop. Esp. Infra, Serv. Ad. Nivel 1.
- **Bloques** (`03_Bloques`):
  - **M01** End User: Mesa de Ayuda + Mesa Móvil.
  - **M02** Canales: Adquirencia + ATMs + Soporte Canales.
  - **M03** Infraestructura: el resto.
- **Combinaciones** (`04_Combinaciones`): **B12** (M01+M02), **B13** (M01+M03), **B23** (M02+M03).
- **Integral** (`05_Integral`): **T123**, todos los servicios.
- Hojas del Anexo dentro de cada MdC:
  - `01_Cobertura`, `08_Dotacion`, `02_Servicios`, `03_Bloques`, `04_Combinaciones`, `05_Integral`.
  - Cada fila tiene Fee unitario A1 + deflactores A2..A5. Los fees A2..A5 se calculan como `fee_anterior × (1 − deflactor)`.
  - Unidades especiales: Mesa de Ayuda = **puesto gestionado/mes** (HELP-UNIT); Monitoreo ATM = **por incidencia** (ATM-UNIT, incluye los perfiles RFP 32-34). El resto se cotiza por FTE/mes (36 perfiles RFP).

---

## 2. Archivos

| Código | Archivo | Escenario | Hoja del Anexo que "vale" |
|---|---|---|---|
| **IND_1** | `MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Independiente_1.xlsx` | Independiente, **versión vigente** | `02_Servicios` |
| **IND** | `..._Ver1.0_Independiente.xlsx` | Independiente, **versión anterior** (horas antiguas) | `02_Servicios` |
| **IND_MG25** | `..._Ver1.0_Independiente_Mg25.xlsx` | IND_1 con **margen 25%** (variante de precio, no es un escenario) | `02_Servicios` |
| **BLQ** | `..._Ver1.0_Bloques.xlsx` | Bloques M01/M02/M03 | `03_Bloques` |
| **B12** | `..._Ver1.0_Combinaci_n_EndUserCanales.xlsx` | End User + Canales | `04_Combinaciones` (filas B12) |
| **B13** | `..._Ver1.0_Combinaci_nEnduserInfra.xlsx` | End User + Infra | `04_Combinaciones` (filas B13) |
| **B23** | `..._Ver1.0_Combinaci_n_CanalesInfra.xlsx` | Canales + Infra | `04_Combinaciones` (filas B23) |
| **T123** | `..._Ver1.0_Integraciom.xlsx` | Integral | `05_Integral` |
| — | `Anexo_7_Plantilla_de_cotizaci_n_ver1.0.xlsx` | Plantilla de cotización (no es un MdC) | — |

- Cada MdC trae **todas** las hojas del Anexo enlazadas a **su propio** `PRICING`. Por eso, de cada archivo solo "vale" la hoja de su escenario.
- Peso: ~10-11 MB cada uno. Contenido: 54 hojas, 111 gráficos, 30 dibujos, 24 vínculos externos, 16 comentarios, 7 comentarios encadenados y tablas dinámicas.

---

## 3. Arquitectura del MdC (plantilla común)

```
CONFIGURATION ─┐
Dimensionamiento (FTE por perfil, salarios, curva mensual 60 meses)
   │   └─ DIM: filas 3-79 = perfiles; F=Cantidad inicial, H=Cantidad, I/K=Salario,
   │          M:P=Bandas TH/P.A./Validación/Comentario, Q/R=Tasa actual/nueva,
   │          S:U=Mes -3..-1 (rampa transición, factores en S1:U1 = 0,15/0,43/0,68),
   │          V:CC=Mes 1..60, CD=AVERAGE(V:CC)
   ▼
LS1 … LS10 (una hoja por línea de servicio; leen Dimensionamiento por dirección fija:
            p.ej. LS1!H246 = Dimensionamiento!V3)
   ▼
TRANSITION · HNP COSTS · PARAMETERS · DATA INPUT · Costos Relacionados
   ▼
COSTS DETAIL / INCOMES DETAIL (precio = coste / (1 − margen − …) usando DASHBOARD!$C$9)
   ▼
SUMMARY · DASHBOARD · CASH FLOW (€) · NIIF15 · FISCAL IMPACT
   ▼
PRICING (precio por LS, por perfil, deflactores)  ──►  02_Servicios / 03 / 04 / 05 (Anexo 7)
```

### Líneas de servicio
| LS | Servicio | Vertical |
|---|---|---|
| LS1 | Mesa de Ayuda y Mesa Móvil | GU |
| LS2 | Adquirencia (OPS), Monitoreo ATMs, Soporte de Canales | GU |
| LS3 | Frente Único Producción, Entornos Previos, MET | DIC |
| LS4 | Continuidad | CIBER |
| LS5 | Serv. Esp. Security | CIBER |
| LS6 | Licencias & Automatización | DS |
| LS7 | Automatización flujo de proceso | DIC |
| LS8 | Act. SO y SW Base | DIC |
| LS9 | Sop. Esp. Infra (No productivo) | DIC |
| LS10 | Serv. Ad. Nivel 1 | DIC |

Localizaciones: Perú (1.975,24 h/año) y Colombia Pereira ISL (2.202 h/año).

### Celdas clave
| Qué | Celda | Nota |
|---|---|---|
| **Margen (input real)** | `DASHBOARD!C9` | `C10:C18` lo heredan (`=$C$9`), una celda por LS |
| Margen ponderado | `DASHBOARD!C20` | |
| "Insert Margin here" | `DASHBOARD!D6` | En los originales **no afecta precios** (solo alimenta `PRICING!C9`). En Mg25 y tras usar el Simulador: `C9 = =D6`, así que pasa a ser el input |
| Modo de precio | `DASHBOARD!C19` (`=SUMMARY!C7`) | "MARGEN" |
| Precio total 5 años | `PRICING!H27` (= `SUM(H16:H25)`) | por LS en H16:H25 (vienen de DASHBOARD!D9…) |
| Precio por año / mes | `PRICING!G27` / `PRICING!F27` | |
| Precio/mes/FTE | `PRICING!H30` | |
| Precio por vertical | `PRICING!H34` DIC · `H35` GU · `H36` CIBER | |
| Fee y deflactores de Mesa | `PRICING!G93:G98`, `H103:N108` | Usados por el Anexo para HELP-UNIT y RFP-01..05 |
| Tabla de precios por perfil | `PRICING!B229:AF258` | Anexo: `VLOOKUP(perfil, B229:AF258, 23)` = Fee A1; `27+k` = deflactor k |
| Horas/año MdC Perú | `COUNTRY DATA!C12` | 1.975,24 (IND: 2.232) |
| Horas para la tasa | `CALCULA_TASA3!AE15` (+ AE48:AE509, AP6) | 1.975,24 (IND: 1.915) |
| FTE inicial total | `Dimensionamiento!F80` | |
| Volúmenes por LS | `DATA INPUT!B39:G48` | **Son fórmulas** (E39 = `'LS1'!H268`), no inputs |

---

## 4. Similitudes y diferencias entre los 7 MdC

### 4.1 Las tres versiones del Independiente (bloques que cambian entre versiones)

| Bloque | IND (anterior) | IND_1 (actual) | IND_MG25 | Celdas |
|---|---|---|---|---|
| Horas para la tasa | 1.915 | 1.975,24 | 1.975,24 | `CALCULA_TASA3!AE15`, `AP6` y 221 celdas de AE con el **valor fijo** (no enlazadas a `$AE$15`) |
| Horas/año MdC | `=186*12` (2.232) | 1.975,24 | 1.975,24 | `COUNTRY DATA!C12` |
| Security año 5 horas extra / movilidad | 60 / 10 | 0 / 0 | 0 / 0 | `Costos Relacionados!P170:P171` |
| Gestor de Proyectos Security, mes 49+ | 0,1 | 0 | 0 | `Dimensionamiento!BR63` |
| Margen | 23% (`C9` constante) | 23% (`C9` constante) | **25%** (`D6 = 0,25`, `C9 = =D6`) | `DASHBOARD!D6`, `C9` |
| Notas de trabajo PRICING | no | sí | sí | `PRICING!R20:Z29` (sin impacto) |
| Hoja Resumen | (Hoja1 vacía) | antes/después del cambio de horas | recalculada a mano al 25% | `Resumen` (valores pegados) |
| **Precio total** | 87.340.037 | 77.644.851 | 79.715.381 (= IND_1 × 0,77/0,75) | `PRICING!H27` |

Verificaciones con recálculo real (LibreOffice):
- **A)** IND_1 + margen 25% registrado da el archivo Mg25 exacto (1e-12).
- **B)** IND + {horas 1.975,24 en tasa y MdC, Security 0/0, BR63 = 0} da IND_1 exacto (7e-13). Esos 5 bloques explican **toda** la diferencia entre las dos versiones.
- **C)** Margen por LS (LS1 20%, LS5 30%, LS10 18%, resto 23%) coincide con la predicción del simulador (4e-15).

Lección aprendida: si LS1 tiene margen propio, `C10:C18` deben apuntar a `$D$6` y no a `$C$9`; si no, heredan el margen de LS1.

### Cifras globales
- Celdas comparadas (unión): **426.369**; idénticas en los 7: **424.728 (99,6%)**.
- Celdas que varían, con T123 realineado: **1.332**. **~300** afectan el precio.
- No se cuenta como diferencia: el nº de vínculo externo (`[22]` vs `[23]`) ni `=1975.24` vs `1975.24`.

### Por tema
| Tema | Celdas | Hoja | ¿Precio? | Quién se aparta |
|---|---:|---|---|---|
| Horas para la tasa | 222 | CALCULA_TASA3 | Sí | Solo IND |
| Horas/año MdC | 1 | COUNTRY DATA!C12 | Sí | Solo IND |
| Curva FTE meses 1-60 | 174 | Dimensionamiento V:CC | Sí | Todos |
| Rampa de transición | 19 | Dimensionamiento S:U | Sí | Combinaciones, T123 |
| Cantidad inicial / cantidad | 16 | Dimensionamiento F/H | Sí | Todos |
| Salarios | 7 | Dimensionamiento I/K | Sí | Solo T123 |
| Costos, cantidades año 1-5 | 31 | Costos Relacionados L:P | Sí | T123 (21), BLQ (8), IND_1 (2) |
| Costos, factores de sinergia | 47 | Costos Relacionados | Sí | Solo BLQ |
| Fórmulas del Anexo | 773 | 04/05 | Solo presentación | BLQ (vacías), T123 (rotas) |
| Horas fijas por fila | 27 | CALCULA_TASA3!AE70:AE96 | Hoy no (riesgo) | Solo BLQ |
| Notas de trabajo | 15 | PRICING R20:Z29 | No | IND_1 |

### Matriz de similitud (celdas con contenido distinto entre cada par, originales sin realinear)
|       | IND_1 | IND | BLQ | B12 | B13 | B23 | T123 |
|-------|------:|----:|----:|----:|----:|----:|-----:|
| IND_1 | — | 408 | 1.173 | 206 | 323 | 295 | 1.489 |
| IND   | 408 | — | 1.212 | 246 | 362 | 334 | 1.528 |
| BLQ   | 1.173 | 1.212 | — | 986 | 938 | 928 | 1.584 |
| B12   | 206 | 246 | 986 | — | 136 | 121 | 1.301 |
| B13   | 323 | 362 | 938 | 136 | — | 69 | 1.281 |
| B23   | 295 | 334 | 928 | 121 | 69 | — | 1.252 |
| T123  | 1.489 | 1.528 | 1.584 | 1.301 | 1.281 | 1.252 | — |

### Indicadores de precio (valores en caché, PEN)
| | IND_1 | IND | BLQ | B12 | B13 | B23 | T123 |
|---|---:|---:|---:|---:|---:|---:|---:|
| Precio total 5 años | 77.644.851 | 87.340.037 | 75.796.135 | 76.743.499 | 75.032.388 | 75.566.907 | 75.014.342* |
| Δ vs IND_1 | — | +12,5% | −2,4% | −1,2% | −3,4% | −2,7% | −3,4%* |
| Precio GU | 35.517.242 | 39.378.723 | 35.067.560 | 34.615.890 | 34.867.221 | 35.402.453 | 34.472.296 |
| Precio DIC | 37.477.136 | 42.685.050 | 36.064.707 | 37.477.136 | 35.838.601 | 35.820.560 | 36.131.165 |
| Precio CIBER | 4.650.473 | 5.276.264 | 4.663.867 | 4.650.473 | 4.326.566 | 4.343.893 | 4.410.882 |
| Precio/mes/FTE | 9.313 | 10.474 | 9.248 | 9.353 | 9.296 | 9.209 | 9.451 |
| FTE inicial | 149,45 | 149,45 | 147,25 | 147,75 | 145,80 | 147,50 | 145,75 |

\* El T123 está calculado con el desfase de columnas (§5.1).

### Qué distingue a cada MdC (contra IND_1)

**IND_1 · Independiente vigente**
- Horas 1.975,24.
- Es el **único** con horas extra/movilidad de Security = 0/0 en el año 5 (`Costos Relacionados!P170:P171`); los otros 6 tienen 60/10.
- Es el único con la hoja `Resumen` y con notas en PRICING.

**IND · Independiente anterior**
- Mismo dimensionamiento que IND_1 (149,45 FTE), pero `COUNTRY DATA!C12 = 186*12 = 2.232` y CALCULA_TASA3 con **1.915 h**.
- `Dimensionamiento!BR63 = 0,1` (Gestor de Proyectos de Security desde el mes 49) y Security año 5 = 60/10.
- Efecto: tarifas entre +6% y +18% y precio total +12,5%.
- **Evidencia de que es la versión anterior:** la hoja `Resumen` de IND_1 tiene una tabla "antes" donde Independiente = 87.340.037 (exactamente IND) y una tabla "después" = 77.644.851 (IND_1). En PRICING de IND_1 quedó la nota "horas para la tasa 1915 / horas para el MdC 2232".

**BLQ · Bloques**
- Mesa:
  - Coordinador Mesa Móvil (`F10`) 0,2 → 0.
  - Coordinador Mesa de Ayuda N1 (`F24`) 3 → 2.
  - Analista N1 fijo en 13 desde el mes 49.
  - SSCC/Audio con bajas extra en los meses 55-60.
- MET: Operador 9 desde el mes 14; Gestores de Incidencias/Problemas 2 desde el mes 39; Jefe de Proyecto 1 → 0,5.
- Serv. Ad. N1: Gestor de Proyectos 1 → 0,5; Endpoint 1,7/1,4/1,0.
- Costos:
  - Sinergias ×0,6/×0,7/×0,8 en FU Producción (`AW148:BU157`, `205-206`).
  - `P15:P20 = O` (laptops del año 5 siguen al año 4).
  - `P25:P26 = 40` (horas extra de Mesa Móvil).
- Estructura: hojas 04/05 vacías; `CALCULA_TASA3!AE70:AE96` = 1.975,24 fijo (debería ser `=$AE$15`).

**B12 · End User + Canales**
- Mesa: ajustes como BLQ, más Gestor de Proyectos de Mesa 0,9 → 0,4 y Audio Jr 6 → 5 en el año 4.
- Canales (Integraciones, Agentes Express, Mesa de Soporte y Servicio Especializado de Adquirencia): **sin la reducción del año 5** (`BR31/32/43/44 = BQ`).

**B13 · End User + Infra**
- Mesa: Coordinador Mesa Móvil 0; SSCC Jr 9 → 8 → 7.
- MET como BLQ.
- Security: **Gestor de Proyectos `F63` 0,45 → 0** (Security −19%).
- Serv. Ad. N1:
  - Curva de FTE `AH/AT/BF/BR = AG×1,08 / ×1,05 / ×1,03 / ×1`.
  - Endpoint 2 → 1.
  - Gestor de Proyectos 0,5.

**B23 · Canales + Infra**
- Service Managers compartidos a la mitad (`F25`, `F34` 0,2 → 0,1; `F41` 0,1 → 0,05; `F78` 0,5 → 0,25).
- Canales sin la reducción del año 5.
- MET y Security como B13.
- Endpoint 1,7/1,4/1,2.

**T123 · Integral**
- Reúne la mayoría de los ajustes de las combinaciones.
- **Salarios propios:**
  - BEX Flujo (`I65`) 10.000 → 5.000.
  - Ansible (`I66`) 8.000 → 9.000.
  - Jefe de Proyecto MET (`I59`) 10.000 → 8.500.
  - Integraciones (`I31`) 2.800 → 2.300.
  - `I9 = I22`, `I11 = I21`, `I21 = I22`.
- **FTE propios:**
  - Técnico N2 DEX 3 → 2.
  - SSCC Jr en 6 (5,4 al final).
  - Operador MET 10/9/7.
  - Virtualización y Windows = 1 desde el mes 41.
  - Endpoint 2/1/0,9/0,8.
- **Costos año 5:**
  - Puestos Adquirencia `P120` 5,2 → 4.
  - Horas extra Adquirencia `P124:P125` → 0 y FU `P158:P159` → 0.
  - Correos FU `P150/P153` 34 → 25.
  - Celulares Serv. Ad. N1 `P207:P210` 6 → 4.
  - Horas extra Serv. Ad. N1 `L214:P215` = 80/60/0/0.

### Patrones generales
- **Security baja** solo en los escenarios con Infra (B13, B23, T123), porque se elimina el Gestor de Proyectos de Security (0,45 FTE).
- **Mesa Móvil sube** en bloques y combinaciones (los perfiles distribuidos se reparten entre menos FTE), mientras que **HELP-UNIT baja**.
- **Canales pierde la reducción del año 5** en B12 y B23.
- **RFP-05 Coordinador Mesa Móvil:** 4.229 PEN (IND_1, B23) vs ~1.080 PEN (BLQ, B12, B13), porque `F10` pasa de 0,2 a 0.

---

## 5. Hallazgos y errores (pendientes de decisión)

### 5.1 T123: Dimensionamiento desplazado 4 columnas  ⚠ ALTO
- En las filas 3-79 faltan las columnas **M:P**: los datos que deberían ir desde M quedaron corridos 4 columnas a la izquierda, mientras los encabezados (fila 2) y el resto del modelo siguen en el layout estándar.
- Consecuencias:
  - `Analisis de Tasas` lee Q/R como tasa, pero ahí hay meses.
  - `LS*` lee V como Mes 1, pero es el **Mes 5**.
  - La rampa de transición apunta a `$O$1:$Q$1`, que están vacías, así que da 0.
  - Las columnas BZ:CC tienen 4 meses extra de cadena.
- **Corrección** (mapeo exacto, verificado):
  - `col ≤ L` → igual.
  - `M..BY` → `+4` columnas, también dentro de las fórmulas (`$O$1` → `$S$1`, `=R3` → `=V3`).
  - Se descartan `BZ:CC`.
  - Las etiquetas M:P se toman de IND_1.
  - Las referencias a otras hojas (`[22]LS1!G246`) pasan a `'LS1'!G246`.
- **Impacto de corregir:** Fee A1 de T123 −1,2% en promedio (de −2,0% a +3,3%). Ejemplos:

  | Perfil | Original | Corregido |
  |---|---:|---:|
  | HELP-UNIT | 381.819 | 380.336 |
  | RFP-01 | 6.369 | 6.250 |
  | RFP-15 Endpoint | 12.897 | 13.324 (+3,3%) |

- Se verificó que la diferencia viene **solo** de la corrección: una copia sin realinear reproduce el Integral original exacto.

### 5.2 Supuesto de horas  ⚠ ALTO
- IND usa 1.915 (tasa) y 2.232 (MdC); los demás usan 1.975,24.
- **Decisión pendiente:** confirmar 1.975,24 como vigente y archivar `Independiente.xlsx`.

### 5.3 Security año 5 en IND_1  ⚠ MEDIO
- `Costos Relacionados!P170:P171` = 0/0 solo en IND_1; los demás tienen 60/10.
- ¿Corrección pendiente de propagar o borrado por error?

### 5.4 Margen  ℹ
- El input real es `DASHBOARD!C9`.
- Se verificó recalculando: con C9 = 20%, el precio total de IND_1 baja de 77,64 M a 74,73 M. Cambiar `DASHBOARD!D6` no mueve nada.

### 5.5 Otros
- **RFP-05 Coordinador Mesa Móvil** = 0 FTE en BLQ, B12 y B13. Validar que sea intencional.
- **T123 `04_Combinaciones`:** VLOOKUP desfasados (H8 busca `$E15`), devuelven #N/A.
- **BLQ:** hojas 04/05 vacías; `CALCULA_TASA3!AE70:AE96` con valor fijo. Si cambian las horas, BLQ no se actualiza.
- **`01_Cobertura`** cuenta líneas desde un archivo **externo** (`[22]02_Servicios` del Anexo) y no desde las hojas del propio MdC.
- **`DATA INPUT!38:48` son fórmulas** (salidas de LS), no inputs: no se deben "sincronizar".
- **La hoja `Resumen` (IND_1) está algo desactualizada para BLQ:** muestra 75,88 M y el archivo actual da 75,80 M.
- Al recalcular en LibreOffice, los MdC originales ya traen **297 errores** propios (HNP COSTS 436-495, DATA INPUT 110-120). No afectan PRICING ni el Anexo.

---

## 6. Herramientas construidas

### 6.1 MdC consolidado (xlsx) · `MdC_DesarrolloServicios_2026_BBVA_CONSOLIDADO.xlsx`
Un solo libro para los 6 escenarios. Se armó antes de recibir `Independiente.xlsx`; la base es IND_1.

- **Hojas nuevas:**
  - `ESCENARIOS`: selector en `C5`, índice en `ESCENARIOS!$D$5`; tabla de escenarios, instrucciones y hallazgos.
  - `DIM_IND / DIM_BLQ / DIM_B12 / DIM_B13 / DIM_B23 / DIM_T123`: el Dimensionamiento de cada MdC. **Aquí se editan los inputs.** DIM_T123 está realineado.
  - `FOTO_ESCENARIOS`: bloque VIVO `E6:I40` (fee y deflactores del escenario activo, desde PRICING) y una FOTO por escenario. El bloque de cada escenario k empieza en la columna `K + 5·(k−1)`.
- **Hojas existentes que cambian:**
  - `Dimensionamiento!F3:CC79` = `CHOOSE(ESCENARIOS!$D$5, DIM_IND!X, …)`.
  - Celdas puntuales (120, en **lila**) en `Costos Relacionados`, `CALCULA_TASA3` y `PRICING` = `CHOOSE(sel, valor_esc1, …)`.
  - `02/03/04/05`: H, I, K, M, O = `INDEX(FOTO_ESCENARIOS!$E$6:$AN$40, MATCH($D, A6:A40, 0), IF(sel=dueño, 1, 5·dueño+2)+offset)`. El escenario activo se ve en vivo y los demás desde su foto.
- **Macro opcional:** `Capturar_Escenarios.bas` (`CapturarActivo`, `CapturarTodos`). Copia `E6:I40` a la foto del escenario. No se probó en Excel.
- **Verificación:**
  - Recalculado en LibreOffice para cada escenario: IND, BLQ, B12, B13 y B23 reproducen sus MdC originales **exacto** (diferencia ≤ 5e-15).
  - T123 difiere solo por el realineamiento; probado con una variante de control sin realinear, que da el original exacto.

### 6.2 MdC Studio (app web local) · `MdC_Studio.zip`
Interfaz tipo Excel para editar los 7 MdC a la vez, conservando cada xlsx por separado.

```
mdc_studio/
├─ iniciar.py / iniciar.bat / iniciar.sh     # python iniciar.py [--workspace RUTA] [--puerto 8765] [--sin-navegador]
├─ requirements.txt                          # fastapi, uvicorn, openpyxl, lxml
├─ README.md · ANALISIS_MdC.md
├─ app/
│  ├─ server.py     # FastAPI: /api/estado, /hoja, /bloque, /celda, /editar, /registro(.csv), /registro/{id}/revertir,
│  │                #          /guardar, /recalcular, /panel, /diferencias, /corregir/realinear
│  ├─ model.py      # Workspace: descubrimiento, indexado con caché por hoja, hoja unificada N-MdC, diff,
│  │                #            registro de cambios superpuesto, versiones, recálculo LibreOffice, panel, hallazgos
│  ├─ xlsx_io.py    # lectura (openpyxl read-only) + escritura quirúrgica XML (write_package)
│  └─ static/       # index.html, app.js (grilla virtual 2D, inspector, panel), styles.css
└─ workspace/
   ├─ originales/   # aquí van los xlsx (nunca se modifican)
   ├─ salida/AAAAMMDD_hhmmss/  # versiones guardadas + registro_cambios.csv (+ _recalculado/)
   ├─ mdcs.json · indicadores.json · journal.json · versiones.json
   └─ .cache/<md5>/ # índice + un pickle por hoja (contenido, valor)
```

**Conceptos:**
- **Ver**: el MdC que se muestra; contra él se calculan las Δ.
- **Editar en**: los MdC que reciben cada edición.
- **Celdas**:
  - Ámbar = distinta entre MdC.
  - Verde = editada.
  - Texto azul = constante; texto negro = fórmula.
  - ⟳ = fórmula editada que aún no se recalcula.
- **Registro de cambios (journal)**: cada entrada es `{id, ts, label, cells:[{code, sheet, addr, before, after}]}`. El overlay es la reproducción en orden de todas las entradas. "Deshacer" elimina una entrada y vuelve a reproducir el resto.
- **Guardar versión**: aplica el overlay sobre copias de los originales.
  - Expande las fórmulas compartidas de las hojas que toca.
  - Fuerza `fullCalcOnLoad`.
  - Elimina `calcChain`.
- **Recalcular**: `soffice --convert-to xlsx` con un perfil temporal (`OOXMLRecalcMode = 0`), luego lee los valores y los usa en la app. Toma ~80 s por MdC.
- **Panel**:
  - Indicadores (configurables en `indicadores.json`).
  - Tarifas Fee A1 por perfil (heatmap).
  - Hallazgos automáticos (incluye botón "Realinear T123", que genera 907 cambios reversibles).
  - Diferencias por hoja y matriz de similitud.
  - Registro y versiones.
- Las fórmulas se escriben en inglés y con coma (`=SUM(A1:A3)`). Los números aceptan `0,15`, `15%` y `1.234,5`.

**Verificado:**
- Indexa los 7 MdC en ~75 s (después usa el caché).
- Editar, pegar, deshacer, guardar y recalcular funcionan.
- Los xlsx guardados cambian solo las celdas editadas.
- La corrección del T123 desde la app da los **mismos precios** (diferencia 0) que la del consolidado.
- Probado en Linux con Chromium. **No probado en Windows.**

#### Simulador (pestaña de MdC Studio) · `app/sim.py` + `static/sim.js`
- **Contexto** (`GET /api/sim/contexto`). Por MdC lee:
  - margen y modo (`DASHBOARD!C9:C19`) e impuestos (`CONFIGURATION!C79`, `C86:C95`);
  - precio por LS (`PRICING!D16:K25`: hora, jornada, mensual, anual, total, mes/FTE);
  - precio por año (`INCOMES DETAIL!C13:H22`);
  - las 35 líneas del Anexo (`02_Servicios` H…P), con su LS (Mesa → LS1; el resto según `PRICING!B128:D181`: Ansible → LS7, BEX → LS6);
  - horas y TC.
  
  Los valores salen de la base: el original o la última versión recalculada, sin el registro pendiente.
- **Cálculo en el navegador:** `f_LS = (1 − m0 − t)/(1 − m1 − t)`. Se muestran:
  - KPIs del Integral y del Independiente;
  - totales por escenario;
  - **Resumen integrado** (alcance: B12 = LS1–2, B13 = LS1, 3–10, B23 = LS2–10; el resto, todas);
  - Anexo por modalidad (Fee A1…A5 y deflactores);
  - precio por año con % de variación;
  - tasa por LS.
- **Registrar margen** (`POST /api/sim/aplicar-margen`): `D6` = m, `C9 = =D6` (o el valor de LS1) y `C10:C18 = =$C$9`, o `=$D$6` si LS1 tiene margen propio. Usa los MdC marcados en «Editar en».
- **Parámetros** (`workspace/parametros.json`, `POST /api/sim/aplicar-parametro`): `horas_tasa` (AE15 + AP6 + re-enlace de las constantes de AE a `=$AE$15`), `horas_mdc` (C12), `sec_he` (P170), `sec_mov` (P171) y `tc` (DATA INPUT!D8). Requieren guardar versión y recalcular.
- El recálculo con LibreOffice ahora corre **3 procesos en paralelo** (~2 min para 3 MdC).

### 6.5 MdC ÚNICO (Mg25) · `MdC_UNICO_Mg25.xlsx`
Implementa el diagrama del equipo: **un solo modelo de costos** que junta los 6 escenarios y alimenta **un solo Anexo 7**.
- **Hallazgo base:** los 6 MdC _Mg25 tienen el **motor idéntico** (LS1-LS10, HNP COSTS, PRICING…). Por escenario solo cambian **Dimensionamiento** y **Costos Relacionados**. Las versiones _Mg25 solo cambiaron el margen respecto de las anteriores (`D6 = 0,25`, `C9 = =D6`; en Bloques `C9 = 0,25` fijo).
- **Estructura** (base: Independiente_Mg25_1):
  - `ESCENARIOS`: selector en `C5`, **margen único** en `C6` (→ `DASHBOARD!D6` → `C9` → `C10:C18`) y **horas únicas** en `C7` (→ `CALCULA_TASA3!AE15`/`AP6`; las 220 celdas de horas re-enlazadas a `$AE$15`).
  - `DIM_<esc>` y `CR_<esc>` por escenario. Son los insumos editables; las hojas del motor toman las del escenario activo vía `CHOOSE`: 5.335 celdas en Dimensionamiento y 10.830 en Costos Relacionados.
  - `FOTO_ESCENARIOS`:
    - VIVO: fees y deflactores `E6:I40`, total por LS `E45:E54` y margen por LS `E58:E67`.
    - FOTO por escenario: bloque k desde la columna `K + 5(k−1)`.
    - **Factor de margen** por LS en las filas 71-80: `(1 − m_foto − t)/(1 − m_actual − t)`.
  - Anexo integrado `02/03/04/05`: el dueño de cada fila se ve en vivo si es el escenario activo; si no, se usa su foto × factor (en los fees) y la foto tal cual (en los deflactores).
  - `RESUMEN_INTEGRADO`: misma tabla que la hoja Resumen del MdC (LS × escenario, respetando el alcance), con totales en SOL, EUR y Δ vs Independiente.
- **Al cambiar el margen en `ESCENARIOS!C6`, los 6 escenarios se ajustan solos**, sin recapturar fotos. Hay que recapturar solo cuando cambian el DIM_ o el CR_ de un escenario. Macro: `Capturar_Escenarios_MdC_UNICO.bas` (CapturarActivo / CapturarTodos), que también guarda el margen de la foto.
- **Verificado con LibreOffice:**
  - Los 6 escenarios reproducen su archivo _Mg25 (≤ 2e-12).
  - El Anexo integrado es idéntico a la plantilla `Anexo_7_..._ver1.01_Mg25` (1.575 celdas). Esa plantilla son valores pegados a mano desde cada MdC.
  - Con margen 20%, todo el Anexo da la plantilla × 0,9375 (≤ 1e-12).
  - No hay errores nuevos (los mismos 297 del original).
- **Variantes:**
  - `MdC_UNICO_Mg25.xlsx` conserva el Integral tal como viene (fiel a `Integraciom_Mg25`).
  - `MdC_UNICO_Mg25_T123_realineado.xlsx` corrige el desfase del Integral: su total baja de 77,01 M a 76,31 M y la foto queda pendiente de capturar.
- Constructor: `scripts_analisis/build_unico.py` (`RAW_T123=1` produce la variante fiel).

### 6.3 CLI · `mdc_cli.py`
- Menú con 3 opciones: 1) comparar, 2) sincronizar, 3) salir.
- Configuración en la cabecera:
  - `ARCHIVOS_MDC`: N archivos.
  - `PERFILES`: `DATA_INPUT` (filas 38-48, llave B, volúmenes C:G) y `DIMENSIONAMIENTO` (filas 3-79, llave E, volúmenes F/H).
  - `PROTEGER_FORMULAS`, `CREAR_RESPALDO`, `TOLERANCIA`.
  - `MOTOR_ESCRITURA = "xml" | "openpyxl"`.
- **Comparar**:
  - `pd.read_excel(header=None)` sobre el rango configurado.
  - Outer join por llave; las llaves repetidas se numeran `[#2]`.
  - Lo que falta en un MdC se rellena con **"VACÍO"**.
  - Muestra solo las filas con diferencias y puede exportar a Excel.
- **Sincronizar**:
  - Maestro con `data_only=True`.
  - Planifica los cambios, muestra el plan y pide confirmación.
  - Escribe solo las celdas distintas; **nunca sobrescribe fórmulas del esclavo**.
  - Crea un respaldo `.bak_fecha.xlsx` y detecta si el archivo está abierto en Excel (`~$`).
- Uso: `python mdc_cli.py [DIMENSIONAMIENTO]`.
- **Verificado:**
  - Perfil DATA_INPUT: 5 de 10 LS distintas; la sincronización protege todo porque son fórmulas.
  - Perfil DIMENSIONAMIENTO con maestro IND_1: cambió exactamente 4 celdas en BLQ, 11 en T123, etc.
  - Los 111 gráficos se conservan.

### 6.4 Inventario · `Variaciones_entre_MdC_BBVA.xlsx`
- **Resumen**: tabla tema × MdC, indicadores y diferencias de estructura.
- **Por MdC**: lo que distingue a cada escenario, en texto.
- **FTE por perfil**: 77 perfiles con cantidad inicial y FTE promedio de 60 meses por MdC.
- **Detalle celdas**: 1.332 filas. Columnas: hoja, celda, perfil, columna, tema, ¿afecta precio?, variantes, quién se aparta y patrón «IND_1·IND·B23 = 0,2 | BLQ·B12·B13 = 0». Valores por MdC; las fórmulas están en columnas agrupadas.

---

## 7. Cómo se verificó (reproducible)

1. **Diff de contenidos:** `openpyxl.load_workbook(read_only=True)` en dos pasadas (fórmulas y `data_only=True`) sobre todas las hojas.
   - Canonizar antes de comparar: quitar `[\d+]` y `'`, `"=1975.24"` → `1975.24`, int → float, `ArrayFormula` → texto.
   - Para el T123, realinear Dimensionamiento antes de comparar (§5.1).
2. **Recálculo:** LibreOffice headless.
   - Opción A: macro de recálculo (`recalc.py` del skill xlsx).
   - Opción B: `soffice -env:UserInstallation=file:///tmp/prof --headless --convert-to xlsx --outdir out archivo.xlsx`, con `registrymodifications.xcu` → `/org.openoffice.Office.Calc/Formula/Load/OOXMLRecalcMode = 0`.
   - LibreOffice reproduce los precios de Excel de estos MdC con error < 1e-14.
3. **Comparar los errores** del archivo editado contra la línea base del original (297 errores propios) para descartar errores introducidos.
4. **Verificar escrituras:** comparar todas las celdas de la hoja editada contra el original; solo deben cambiar las celdas objetivo. Revisar también que se mantengan las partes `xl/charts/chart*.xml` (111).

---

## 8. Reglas técnicas para seguir trabajando

- **No usar `openpyxl.Workbook.save()` sobre los MdC.** Pierde los gráficos (111), dibujos, comentarios encadenados, extensiones de validación y los valores en caché de los vínculos externos.
- **Usar escritura quirúrgica XML** (`app/xlsx_io.write_package` o `escribir_xml` del CLI):
  1. Ubicar el XML de la hoja con `workbook.xml` + `workbook.xml.rels`.
  2. **Expandir las fórmulas compartidas** (`<f t="shared">`) de esa hoja usando las fórmulas que openpyxl ya traduce. Si no, editar una celda "maestra" rompe a sus dependientes.
  3. Reemplazar el contenido del `<c>`: fórmula `<f>` sin `<v>`; número `<v>`; texto `t="inlineStr"`. Quitar `t`, `cm` y `vm`.
  4. Ampliar `<dimension>` si se agregan celdas fuera del rango.
  5. `workbook.xml`: `<calcPr fullCalcOnLoad="1">`. Eliminar `xl/calcChain.xml` (parte + relación + content type).
  6. Al clonar hojas: regenerar todos los `xr:uid` y quitar drawing, legacyDrawing, `r:id` de pageSetup y extLst.
  7. Al insertar hojas: re-mapear `localSheetId` de los `definedNames` (hay 352).
- Leer con `openpyxl` en `read_only=True`. En ese modo las celdas vacías son `EmptyCell`, sin `.coordinate`: usar `values_only=True` con `min_col`/`max_col`.
- Los MdC tienen **fórmulas matriciales** en CALCULA_TASA3 (926) y en CASH FLOW: no editarlas fuera de Excel.
- **Dimensionamiento es la fuente de los volúmenes.** LS1..LS10 lo leen por **dirección fija**, así que nunca insertar ni borrar columnas ahí.

---

## 9. Pendientes / próximos pasos sugeridos

1. **Decidir y corregir:**
   - Horas vigentes (§5.2).
   - Security año 5 en IND_1 (§5.3).
   - Aplicar el realineamiento del T123 (§5.1). Con MdC Studio: Panel → Hallazgos → "Realinear T123" → Guardar → Recalcular.
2. **Validar** RFP-05 Coordinador Mesa Móvil = 0 en BLQ/B12/B13.
3. **Reparar** `CALCULA_TASA3!AE70:AE96` de BLQ (`=$AE$15`) y los VLOOKUP de `04_Combinaciones` en T123 (o simplemente no usar esa hoja de ese MdC).
4. **Armar el Anexo 7 final:** tomar 02 de IND_1, 03 de BLQ, filas B12/B13/B23 de 04 de cada combinación y 05 de T123 (ya automatizado en el consolidado vía FOTO_ESCENARIOS).
5. **Probar MdC Studio en Windows** (Python 3.10+; LibreOffice opcional).
5b. **Definir el margen de cotización** con el Simulador y registrarlo en los 7 MdC; luego Guardar versión. Recalcular es opcional: el resultado es exacto, pero confirma los archivos.
5c. **Unificar las horas para la tasa** con el parámetro `horas_tasa`, para que queden enlazadas a `$AE$15` en todos los MdC; incluye las 27 filas fijas de BLQ.
6. **Ideas para MdC Studio:**
   - Exportar el Anexo 7 consolidado directo desde la app.
   - Comparar versiones guardadas entre sí.
   - Propagar un cambio "por patrón" (p. ej. una fila de perfil completa).
   - Edición de rangos con arrastre.
7. **Motor automatizado de ofertas** (objetivo a largo plazo): ingesta de RFP (PDF/DOCX/XLSX/PPTX) → servicios, roles, SLA y volumetrías → staffing → MdC → pricing → oferta técnica, con trazabilidad RFP → Servicio → Rol → FTE → Coste → Precio. La capa de lectura/escritura de MdC ya está resuelta (`xlsx_io.py`).

---

## 10. Glosario rápido
- **MdC**: Modelo de Costos (plantilla Excel "MdC Desarrollo Servicios 2026 v4.0-2").
- **LS**: Línea de Servicio (LS1..LS10).
- **FTE**: Full Time Equivalent. **HNP**: Horas No Productivas / equipo no facturable.
- **Fee A1** y **deflactor A2..A5**: tarifa unitaria del año 1 y reducción porcentual de cada año respecto del anterior.
- **Foto**: valor de precio congelado de un escenario (en el MdC consolidado).
- **Registro de cambios / journal / overlay**: en MdC Studio, la lista ordenada de ediciones que se superpone a los originales.
- **Verticales**: GU (Mesa y Canales), DIC (Infra y Operación), CIBER (Continuidad y Security), DS (Licencias).
