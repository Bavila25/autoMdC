# Proyecto MdC BBVA Perú 2027-2031 (Indra/Minsait)

Modelos de Costos (MdC) en Excel para la licitación BBVA Perú: 6 escenarios que el equipo trabaja como **un solo libro**, con el **Independiente como maestro**, y que alimentan el **Anexo 7 Plantilla de cotización**.

Objetivo de largo plazo: una app que edite los MdC como uno solo, simule parámetros (margen, horas, IPC, IA) y genere el Anexo 7 con trazabilidad RFP → Servicio → Rol → FTE → Costo → Precio → Oferta.

## Lee en este orden
**Primero:** `../CONTINUAR_AQUI.md`: dónde quedó MdC Studio (28-12-2026), qué sigue (Fase 5) y las reglas que no romper. El traspaso, el diagnóstico y el brief de la app están en `docs/`.

0. `BRIEF_IA_MdC_BBVA.md`: resumen para la IA del trabajo manual, objetivos y catálogo de ediciones con su efecto en cadena.
1. `ESTADO_2026-12-02.md`: **estado vigente (Ver2.0)**. Manda sobre los otros dos.
2. `OBJETIVO_App_MdC_BBVA.md`: qué app buscamos, procesos P1–P10 y reglas técnicas. Sus cifras de aceptación son de la Ver1.0.
3. `CONTEXTO_MdC_BBVA_Peru.md`: referencia técnica detallada (arquitectura del MdC, celdas clave, simulador, MdC único). Es de la Ver1.0.

## Reglas no negociables
- **No editar valores del modelo sin avisar antes al usuario.** Proponer y que él decida.
- **Nunca `openpyxl.save()` sobre un MdC.** Editar el XML con `herramientas/mdc_studio/app/xlsx_io.py` (`write_package`).
- **No tocar los originales.** Trabajar siempre sobre copias.
- **Corrimiento de columnas en Dimensionamiento de T123 (Integración):** fuera de alcance por decisión del equipo. No proponerlo.
- **Fórmulas que se le dictan al usuario:** Excel en español (`SI`, separador `;`, decimal `,`).
- **Verificar todo cálculo** recalculando con LibreOffice headless (receta en `CONTEXTO` §8) y comparando con los valores guardados de Excel.

## Flujo del usuario (lo que hay que automatizar)
1. Editar el **Independiente**.
2. Replicar MdC por MdC.
3. Actualizar el **Anexo** bloque por bloque.

"Si se edita un MdC, los otros se deben ver afectados." Herramientas y secuencia en `ESTADO` §7. Prioridades para la app en `ESTADO` §9: libro consciente (requerido), botón Anexo 7 y trazabilidad.

## Estructura
- `herramientas/` (CLI probadas el 02-12, reutilizables desde la app):
  - `revisar_libro.py`: consistencia entre los 6 MdC y vínculos;
  - `propagar_cambios.py`: replica los cambios del maestro en los demás MdC (en copias);
  - `generar_anexo7.py`: P7, arma el Anexo; `--verificar`, `--deflactor-negativo`;
  - `trazabilidad.py`: P9, Anexo → PRICING → LS → Dimensionamiento;
  - `auditar_vinculos.py`, `comparar_versiones.py`;
  - `mdc_studio/`: app web; `xlsx_io.py` es el escritor XML que usan todas;
  - `mdc_cli.py` y macros `.bas`.
- `scripts_analisis/`: scripts de análisis y construcción del MdC único (Ver1.0).
- `entregables/`: salidas anteriores (Ver1.0; obsoletas en cifras).
- `MdC_originales/`: aquí van los 6 MdC Ver2.0 y el Anexo vigente (no vienen en el zip por peso).
