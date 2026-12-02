# Brief para la IA · App "MdC Único" · Licitación BBVA Perú 2027-2031

> **Para quién es este documento:** el asistente de IA que trabaja en este repositorio (Claude Code, Copilot, etc.).
> **Qué explica:** qué queremos construir, por qué, con qué reglas y cómo sabremos que está bien.
> **Contexto técnico completo:** `CONTEXTO_MdC_BBVA_Peru.md` (o `CLAUDE.md`). Ahí están las celdas exactas, los hallazgos y las verificaciones ya hechas.

---

## 1. El problema en una frase

Hoy la cotización de BBVA se arma con **6 Modelos de Costos (MdC) en Excel**, uno por escenario. El **Anexo 7** (la plantilla que se entrega al cliente) se llena **copiando valores a mano** desde cada MdC. Cualquier cambio (margen, FTE, costos) obliga a tocar 6 archivos y a volver a copiar todo. Además, los vínculos entre libros se rompen ("No se puede actualizar… libro vinculado").

## 2. Lo que buscamos

Una aplicación que funcione como un **MdC único**:

1. **Un solo motor de cálculo** (la lógica del MdC), que se ejecuta para cada escenario.
2. **Insumos por escenario:** lo único que realmente cambia entre escenarios.
3. **Parámetros globales** que se cambian una vez para todos (margen, horas, tipo de cambio).
4. **Un solo Anexo 7 de salida**, que junta los 6 escenarios, cada uno en su hoja.
5. **Observabilidad:** ver al instante cómo cambian el precio, la tasa, el fee por año y los deflactores de cada escenario y del integrado; comparar escenarios; trazar cada precio hasta su origen.

El usuario típico es un **operador comercial**, por ejemplo: "subo el margen a 26% y quiero ver cómo queda el Integral y el Anexo completo".

## 3. Modelo del dominio

### Escenarios (6) y su destino en el Anexo 7

| Código | Nombre | Archivo fuente actual | Líneas de servicio (LS) que cotiza | Hoja del Anexo 7 |
|---|---|---|---|---|
| IND | Independiente | `..._Independiente_Mg25_1.xlsx` | LS1–LS10 | `02_Servicios` |
| BLQ | Bloques (M01, M02, M03) | `..._Bloques_Mg25.xlsx` | LS1–LS10 | `03_Bloques` |
| B12 | Combinación 1 · End User + Canales | `..._Combinaci_n_EndUserCanales_Mg25.xlsx` | LS1, LS2 | `04_Combinaciones` (filas B12) |
| B13 | Combinación 2 · End User + Infra | `..._Combinaci_nEnduserInfra_Mg25.xlsx` | LS1, LS3–LS10 | `04_Combinaciones` (filas B13) |
| B23 | Combinación 3 · Canales + Infra | `..._Combinaci_n_CanalesInfra_Mg25.xlsx` | LS2–LS10 | `04_Combinaciones` (filas B23) |
| T123 | Integración / Integral | `..._Integraciom_Mg25.xlsx` | LS1–LS10 | `05_Integral` |

Bloques comerciales: **M01** End User = LS1 · **M02** Canales = LS2 · **M03** Infraestructura = LS3–LS10.

### Las tres capas (diagrama del equipo)

```
INSUMOS POR ESCENARIO           MOTOR (común, mismas fórmulas)              SALIDA
─────────────────────           ──────────────────────────────              ──────
Dimensionamiento  ─┐            LS1 … LS10  (costes por línea de servicio)
Costos relacionados┘──► ×6 ──►  HNP COSTS, TRANSITION, PARAMETERS     ──►   Anexo 7 único
                                COSTS/INCOMES DETAIL, DASHBOARD, PRICING     02 · 03 · 04 · 05
PARÁMETROS GLOBALES ─────────►  (margen, horas, TC)                          + Resumen integrado
```

### Hechos verificados (no hace falta volver a demostrarlos)

- Los 6 MdC tienen **fórmulas idénticas en todo el motor**. Por escenario solo cambian **Dimensionamiento** (FTE por perfil, curvas mensuales, salarios) y **Costos Relacionados** (cantidades año 1-5, factores de sinergia).
- Las versiones `_Mg25` solo cambiaron el margen (23% → 25%).
- **Margen.** Por LS, el precio es `coste / ((1 − margen − impuestos) × (1 − factor_año))`. Cambiar el margen multiplica **todos** los precios de esa LS por `(1 − m₀ − t)/(1 − m₁ − t)`; los deflactores no cambian. Es **exacto**: se puede simular sin recalcular el libro.
- **Horas, FTE y costos no son lineales:** requieren recalcular el motor.
- La plantilla `Anexo_7_..._ver1.01_Mg25.xlsx` son **valores pegados** desde cada MdC; no tiene fórmulas ni vínculos.

## 4. Procesos que debe cubrir la app

| # | Proceso | Qué hace | Estado |
|---|---|---|---|
| P1 | **Ingesta** | Cargar N MdC (.xlsx), reconocer el escenario por el nombre del archivo, indexar hojas y celdas (contenido y valor). | Hecho en MdC Studio |
| P2 | **Separar motor e insumos** | Comparar celda a celda e identificar qué es común y qué varía por escenario. | Hecho (inventario) |
| P3 | **Editar insumos por escenario** | Dimensionamiento y Costos relacionados de cada escenario, con una grilla tipo Excel; edición en uno, varios o todos. | Hecho en MdC Studio (grilla + ámbito) |
| P4 | **Parámetros globales** | Margen (global o por LS), horas para la tasa, horas/año del MdC, tipo de cambio y Security año 5. Se cambian una vez para todos. | Hecho (Simulador) |
| P5 | **Simulación instantánea de margen** | Recalcular precios con el factor exacto, sin Excel. | Hecho (Simulador) |
| P6 | **Recalcular el motor** | Para cambios no lineales: escribir los insumos en el xlsx y recalcular (LibreOffice headless o Excel). | Hecho (LibreOffice, 3 en paralelo) |
| P7 | **Consolidar Anexo 7** | Llevar cada escenario a su hoja/filas del Anexo 7 y generar la plantilla final llena (valores), lista para entregar. | **Pendiente en la app.** Existe en el xlsx MdC único |
| P8 | **Observabilidad** | Resumen integrado (LS × escenario, SOL/EUR), fee A1…A5 y deflactores por perfil, precio por año y su %, tasa por LS, diferencias entre escenarios, registro de cambios. | Mayormente hecho |
| P9 | **Trazabilidad** | Para cualquier precio del Anexo: escenario → LS → perfil → FTE/costos → margen → celda de origen. | Pendiente |
| P10 | **Versionado** | Guardar versiones de los xlsx (los originales nunca se tocan), con un registro de cambios exportable. | Hecho |

**Prioridad siguiente:** P7 (generar el Anexo 7 final desde la app) y P9 (trazabilidad).

## 5. Contrato de datos (celdas clave)

| Concepto | Dónde |
|---|---|
| Insumos del escenario | `Dimensionamiento!F3:CC79` (perfiles en filas 3-79; F = cantidad inicial, H = cantidad, I/K = salario, S:U = rampa transición, V:CC = meses 1-60) y `Costos Relacionados` (L:P = cantidades año 1-5) |
| Margen | `DASHBOARD!D6` (input) → `C9 = =D6` → `C10:C18` (una celda por LS1..LS10) |
| Impuestos (hoy 0) | `CONFIGURATION!C79` + `C86:C95` |
| Horas para la tasa | `CALCULA_TASA3!AE15` (+ `AP6`; normalizar las ~220 celdas fijas a `=$AE$15`) |
| Horas/año MdC | `COUNTRY DATA!C12` |
| Tipo de cambio EUR/PEN | `DATA INPUT!D8` (nombre `TC_EUR_PEN`) |
| Precio por LS | `PRICING!D16:K25` (hora, jornada, mensual, anual, total 5 años, mes/FTE); total del contrato `PRICING!H27` |
| Precio por año y LS | `INCOMES DETAIL!C13:H22` (transición, año 1..5) |
| Fees por perfil (35 líneas) | `02_Servicios!H,I,K,M,O` filas 8-42 (Fee A1 y deflactores A2..A5; los fees A2..A5 = `fee_anterior × (1 − deflactor)`) |
| Perfil → LS | `PRICING!B128:D181` (`'LSn'!C…` en B, perfil en D). Mesa (HELP-UNIT, RFP-01..05) → LS1 |
| Anexo 7 | `02_Servicios` (35 filas), `03_Bloques` (35), `04_Combinaciones` (B12: 10, B13: 31, B23: 29), `05_Integral` (35); clave de fila = columna D (ID RFP) |

## 6. Reglas técnicas (no negociables)

1. **Nunca guardar los MdC con `openpyxl.save()`.** Elimina 111 gráficos, comentarios y vínculos. Escribir **editando el XML de la hoja** (ya implementado en `app/xlsx_io.py → write_package`):
   - expandir las fórmulas compartidas antes de editar;
   - `fullCalcOnLoad = 1`;
   - eliminar `calcChain`.
2. **Los originales son de solo lectura.** Toda edición va a un registro de cambios reversible y se materializa en `salida/<versión>/`.
3. **No editar valores del modelo sin avisar al usuario.** Las correcciones (p. ej. el Integral) se proponen como cambios reversibles y explícitos.
4. **No insertar ni borrar columnas en Dimensionamiento.** Las hojas LS lo leen por dirección fija.
5. Las fórmulas se escriben en **sintaxis Excel en inglés** (`=SUM(A1:A3)`).
6. Las celdas con fórmulas matriciales (CALCULA_TASA3, CASH FLOW) no se editan fuera de Excel.
7. Toda simulación o cambio debe poder **verificarse contra un recálculo real** (LibreOffice reproduce los precios de Excel con error < 1e-12).

## 7. Criterios de aceptación

- [ ] Con los 6 archivos `_Mg25` y margen 25%, el Anexo 7 generado por la app es **idéntico** (≤ 1e-9) a `Anexo_7_..._ver1.01_Mg25.xlsx` (1.575 celdas de precio).
- [ ] Cambiar el margen a X% actualiza **los 6 escenarios** y el Anexo completo. Los fees deben ser exactamente `valor_25% × 0,75/(1−X)` y los deflactores no deben cambiar.
- [ ] El Resumen integrado reproduce la hoja `Resumen` del MdC: Independiente 79.715.381 · Integral 77.014.725 · Bloques 77.817.365 · B12 35.538.980 · B13 65.821.929 · B23 52.328.979 (PEN, Mg25).
- [ ] Editar el Dimensionamiento de un escenario y recalcular cambia **solo** ese escenario.
- [ ] Los xlsx guardados conservan sus 111 gráficos y cambian solo las celdas editadas.
- [ ] Cada precio del Anexo muestra de qué escenario, LS y perfil viene (trazabilidad).

## 8. Problemas conocidos del material

| # | Problema | Qué hacer |
|---|---|---|
| 1 | **Integral (T123): Dimensionamiento desplazado 4 columnas** (faltan M:P en filas 3-79). El motor lee la curva corrida y la rampa en 0. | Ofrecer la corrección como cambio reversible. Con ella, el total baja de 77,01 M a 76,31 M (Mg25). **Lo decide el usuario.** |
| 2 | Horas escritas como valor fijo en ~220 celdas de `CALCULA_TASA3` (248 en Bloques). | Normalizar a `=$AE$15` (no cambia valores). |
| 3 | `Bloques_Mg25`: `C9 = 0,25` fijo en vez de `=D6`. | Normalizar al margen global. |
| 4 | `Independiente_1`: Security año 5 = 0/0; el resto 60/10. | Pendiente de decisión del negocio. |
| 5 | `01_Cobertura` cuenta líneas desde un libro externo. | Reapuntar a las hojas propias al generar el Anexo. |
| 6 | Integral: `04_Combinaciones` con BUSCARV desfasados. | No usar esa hoja de ese MdC; el Anexo se arma por escenario dueño. |

## 9. Qué existe hoy en el repositorio

- `herramientas/mdc_studio/`: app local (FastAPI + JS sin build). Grilla multi-MdC, inspector por celda, registro de cambios, versiones, recálculo con LibreOffice, Panel de observabilidad y **Simulador** (margen global/por LS, parámetros, Resumen integrado, Anexo por modalidad, precio por año, tasa).
- `entregables/MdC_UNICO_Mg25.xlsx`: el MdC único en Excel. Motor común, `DIM_`/`CR_` por escenario, margen y horas únicos, fotos que se ajustan solas al margen y Anexo integrado. Verificado: reproduce los 6 archivos y el Anexo v1.01. Variante `_T123_realineado` con el Integral corregido.
- `herramientas/mdc_cli.py`: CLI para comparar y sincronizar (pandas + openpyxl).
- `scripts_analisis/`: constructor del MdC único (`build_unico.py`), verificación (`verify_unico.py`, `compare_unico.py`), realineamiento (`remap.py`) e inventario de diferencias.

## 10. Siguientes pasos sugeridos

1. **P7:** endpoint y botón "Generar Anexo 7". Toma la plantilla v1.01, llena 02/03/04/05 con los precios de cada escenario dueño (vivos o simulados al margen actual), reapunta `01_Cobertura` y guarda en `salida/`. Validar contra la plantilla v1.01.
2. **P9:** panel de trazabilidad. Clic en una celda del Anexo → escenario, LS, perfil, FTE (Dimensionamiento), coste, margen y factor aplicado.
3. Llevar al motor de la app el concepto de **"escenario = conjunto de insumos"**, para que se puedan crear escenarios nuevos (p. ej. otra combinación) sin un archivo nuevo.
4. A futuro: ingesta del RFP (PDF/DOCX) → servicios, roles y SLA → dimensionamiento → MdC → precio → oferta técnica y económica, con trazabilidad completa.

## 11. Glosario

**MdC:** modelo de costos (Excel). **LS:** línea de servicio (LS1..LS10). **FTE:** equivalente a jornada completa. **Fee A1…A5:** tarifa unitaria por año. **Deflactor:** % de reducción de un año respecto del anterior. **Foto:** precio guardado de un escenario. **Motor:** las hojas de cálculo comunes. **Insumos:** Dimensionamiento + Costos relacionados de un escenario. **Mg25:** versión con margen 25%.
