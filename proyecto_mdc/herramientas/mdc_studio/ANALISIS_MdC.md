# Análisis comparativo de los 7 MdC · BBVA Perú 2027-2031

Archivos analizados: MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0, versiones *Independiente*, *Independiente_1*, *Bloques*, *Combinación EndUserCanales*, *Combinación EnduserInfra*, *Combinación CanalesInfra* e *Integraciom*.
La plantilla *Anexo 7* no es un MdC: es el formato de cotización que llenan las hojas 01–08 de cada MdC.

## 1. Similitudes

- **Misma plantilla.** Los 7 tienen las mismas 53 hojas, con las mismas fórmulas y el mismo flujo: Dimensionamiento → LS1-LS10 → TRANSITION/HNP → PARAMETERS → INCOMES/COSTS → CASH FLOW → DASHBOARD → PRICING → Anexo (01-08).
  La única hoja distinta es la 54: «Resumen» solo existe en IND_1 y «Hoja1» (vacía) en los demás.
- **99,6% idéntico.** De 426.369 celdas, 424.728 son iguales en los 7 MdC. Las diferencias están en solo 7 hojas.
- **Parámetros comunes:**
  - Margen 23% (DASHBOARD!C9).
  - IGV 18%.
  - Moneda PEN.
  - 60 meses + 3 de transición.
  - Mismas tasas (TASAS, TASAS_PERU, BC/INDRA RATES).
  - Mismo SLA.
  - Mismo assessment.
  - Mismo catálogo de 36 perfiles RFP.

## 2. Dónde difieren (celdas distintas entre al menos 2 MdC)

| Hoja                | Celdas | Qué cambia |
|---------------------|-------:|------------|
| 04_Combinaciones    | 513 | Vacía en BLQ; con BUSCARV desfasados en T123 |
| Dimensionamiento    | 1.058 (216 tras realinear T123) | Cantidades y curvas de FTE por escenario |
| 05_Integral         | 260 | Vacía en BLQ |
| CALCULA_TASA3       | 249 | Horas para la tasa (1.915 en IND) y AE70:AE96 fijas en BLQ |
| Costos Relacionados | 78  | Cantidades año 1-5 y factores de sinergia |
| PRICING             | 15  | Solo notas de trabajo (R20:Z29) |
| COUNTRY DATA        | 1   | Horas/año Perú (C12) |

**Matriz de similitud** (n° de celdas con contenido distinto entre cada par, originales):

|       | IND_1 | IND | BLQ | B12 | B13 | B23 | T123 |
|-------|------:|----:|----:|----:|----:|----:|-----:|
| IND_1 | — | 408 | 1.173 | 206 | 323 | 295 | 1.489 |
| IND   | 408 | — | 1.212 | 246 | 362 | 334 | 1.528 |
| BLQ   | 1.173 | 1.212 | — | 986 | 938 | 928 | 1.584 |
| B12   | 206 | 246 | 986 | — | 136 | 121 | 1.301 |
| B13   | 323 | 362 | 938 | 136 | — | 69 | 1.281 |
| B23   | 295 | 334 | 928 | 121 | 69 | — | 1.252 |
| T123  | 1.489 | 1.528 | 1.584 | 1.301 | 1.281 | 1.252 | — |

Los pares más cercanos son B13–B23 y B12–B23. BLQ y T123 se alejan sobre todo por las hojas 04/05 y por el desalineamiento del Integral.

## 3. Qué distingue a cada MdC (contra IND_1)

- **IND (Independiente.xlsx) – nuevo.** Es idéntico a IND_1 salvo en el **supuesto de horas**:
  - COUNTRY DATA!C12 = 186×12 = 2.232 h/año, en vez de 1.975,24.
  - CALCULA_TASA3 calcula la tasa con 1.915 h, en vez de 1.975,24.
  - Además: Gestor de Proyectos de Security en 0,1 en el año 5, y horas extra/movilidad de Security 60/10 en el año 5 (como las combinaciones).
  - **Efecto: todas las tarifas suben entre 6% y 18%; el precio total sube 12,5% (87,3 M vs 77,6 M PEN).**
  - IND_1 es el único con horas extra y movilidad de Security en 0 en el año 5.
- **BLQ – Bloques.**
  - Coordinador de Mesa Móvil en 0. Coordinador de Mesa de Ayuda N1: 3 → 2.
  - Analista N1 fijo en 13 desde el mes 49. Reducciones extra de SSCC/Audio en los meses 55-60.
  - MET: Operador en 9 desde el mes 14; Gestores en 2 desde el mes 39; Jefe de Proyecto en 0,5.
  - Sinergias ×0,6–0,8 en costos de FU (renta por m² y otros).
  - **Precio total −2,4%.**
- **B12 – End User + Canales.**
  - Mismos ajustes de Mesa que BLQ, más Gestor de Proyectos de Mesa 0,9 → 0,4.
  - Canales sin la reducción del año 5.
  - **Precio total −1,2%.**
- **B13 – End User + Infra.**
  - Mesa: Coordinador de Mesa Móvil en 0; SSCC Jr 9 → 8 → 7.
  - MET como BLQ. Gestor de Proyectos de Security 0,45 → 0 (**Security −19%**).
  - Infra de Servicios Adicionales N1 con curva ×1,08 / ×1,05 / ×1,03; Endpoint 2 → 1.
  - **Precio total −3,4%.**
- **B23 – Canales + Infra.**
  - Service Managers compartidos a la mitad. Canales sin reducción en el año 5.
  - MET y Security como B13. Endpoint 1,7 → 1,4 → 1,2.
  - **Precio total −2,7%.**
- **T123 – Integral.** Reúne la mayoría de los ajustes y además cambia salarios:
  - BEX Flujo: 10.000 → 5.000.
  - Ansible: 8.000 → 9.000.
  - Jefe de Proyecto MET: 10.000 → 8.500.
  - Integraciones: 2.800 → 2.300.

  También cambia cantidades de Costos Relacionados del año 5. **Precio total −3,4%.**

## 4. Hallazgos a resolver

1. **T123: Dimensionamiento desplazado 4 columnas.** Faltan las columnas M:P en las filas 3-79, así que el modelo lee la tasa en el lugar de los meses, el «Mes 1» es en realidad el Mes 5 y la rampa de transición queda en 0. **Fuera de alcance por decisión del equipo:** la app solo lo informa en Hallazgos (se quitó el botón de corregir; la receta sigue en `fix_realign`). Con la corrección, el Fee A1 de T123 baja en promedio ~1,2% (entre −2,0% y +3,3%).
2. **Supuesto de horas inconsistente.** IND usa 1.915/2.232 h y el resto 1.975,24 h. Hay que decidir cuál es el vigente: mueve todas las tarifas entre 6% y 18%.
3. **Margen.** El input real es DASHBOARD!C9. La celda «Insert Margin here» (DASHBOARD!D6) no alimenta los precios.
4. **RFP-05 Coordinador de Mesa Móvil.** Vale 4.229 PEN en IND/IND_1/B23 y ~1.080 PEN en BLQ/B12/B13 (cantidad 0,2 → 0). Validar.
5. **T123: 04_Combinaciones con BUSCARV desfasados** (H8 busca $E15). **BLQ: 04 y 05 vacías.**
6. **01_Cobertura** cuenta las líneas desde un archivo externo ([22]), no desde las hojas del propio MdC.

## 5. Indicadores (valores originales, PEN)

| Indicador | IND_1 | IND | BLQ | B12 | B13 | B23 | T123 |
|---|---:|---:|---:|---:|---:|---:|---:|
| Precio total 5 años | 77.644.851 | 87.340.037 | 75.796.135 | 76.743.499 | 75.032.388 | 75.566.907 | 75.014.342 |
| Precio por año | 15.528.970 | 17.468.007 | 15.159.227 | 15.348.700 | 15.006.478 | 15.113.381 | 15.002.868 |
| Precio/mes/FTE | 9.313 | 10.474 | 9.248 | 9.353 | 9.296 | 9.209 | 9.451 |
| FTE inicial | 149,45 | 149,45 | 147,25 | 147,75 | 145,80 | 147,50 | 145,75 |
