# Traspaso de MdC Studio a Claude

> **Objetivo de este documento:** continuar en Claude el análisis y la evolución de MdC Studio sin perder el contexto del brief original ni las conclusiones de la revisión de producto. Este archivo es una guía de trabajo y un prompt de continuidad; no demuestra que el código actual implemente correctamente lo descrito.
>
> **Fecha del contexto:** diciembre de 2026.  
> **Idioma de trabajo:** español.  
> **Documento fuente que debe adjuntarse también:** `MdC_Studio_brief_para_IA.md`.

---

## 1. Cómo continuar en Claude

1. Abre un proyecto o conversación nueva en Claude.
2. Adjunta estos dos archivos:
   - `MdC_Studio_brief_para_IA.md` — describe el producto, sus funciones, límites, pruebas y problemas conocidos.
   - `Traspaso_MdC_Studio_a_Claude.md` — contiene el resumen de revisión y el plan de trabajo.
3. Si Claude va a revisar o modificar la aplicación, agrega también el repositorio o los archivos del proyecto. El brief por sí solo no contiene el código.
4. Pega el **prompt inicial** de la sección 2.
5. Pídele primero un diagnóstico del código y un plan de cambios. No le pidas una reescritura completa ni que implemente todo de una vez.

**Importante:** si Claude no tiene acceso al repositorio, solo podrá elaborar propuestas y casos de prueba. No debe afirmar que verificó una implementación que no ha podido inspeccionar ni ejecutar.

---

## 2. Prompt inicial para Claude

Copia y pega este bloque en Claude después de adjuntar los archivos:

```text
Actúa como arquitecto de software, revisor de calidad y diseñador de producto senior. Vamos a continuar el trabajo de MdC Studio.

Lee completos los dos documentos adjuntos:
- MdC_Studio_brief_para_IA.md: fuente principal sobre el producto actual, sus restricciones, funciones, pruebas y riesgos conocidos.
- Traspaso_MdC_Studio_a_Claude.md: resumen de conclusiones y plan de continuidad.

REGLAS OBLIGATORIAS
1. El brief original es la fuente de verdad sobre el comportamiento declarado. No inventes funciones, pruebas, resultados ni detalles del código.
2. Distingue siempre entre: (a) comprobado en el brief, (b) observado directamente en el código, (c) probado por ti ejecutando pruebas y (d) hipótesis o recomendación.
3. Antes de modificar archivos, inspecciona la estructura del proyecto, identifica los módulos implicados y explica cómo funciona actualmente el flujo relevante.
4. No hagas una reescritura general. Propón cambios pequeños, reversibles y verificables.
5. No introduzcas React, Vue, Angular, Node, npm, compilación, CDNs, servicios externos, telemetría externa ni dependencias que contradigan el brief.
6. Mantén Python/FastAPI en el servidor y HTML, CSS y JavaScript plano en el frontend, salvo que el dueño del proyecto autorice expresamente otro enfoque.
7. Los MdC y sus datos no pueden salir del PC anfitrión. No envíes libros, fórmulas ni datos a servicios externos.
8. Los archivos originales son de solo lectura. Toda modificación debe quedar en el Registro y ser reversible.
9. No rompas los vínculos externos entre MdC: Indep → demás MdC y Can+Inf → Integral.
10. El Integral tiene estructura propia. No apliques automáticamente al Integral supuestos o arreglos de los demás MdC.
11. La grilla debe seguir siendo tipo Excel, conservar sus atajos y respetar los colores y formatos originales de las celdas.
12. Ante correspondencia estructural ambigua, no escribas. Clasifica como conflicto o requiere revisión humana.

PRIORIDAD DE SEGURIDAD
El riesgo más importante conocido es el Integral parcialmente corrido: en el caso de la Ronda 3, M:V quedó alineado y W:CC continúa corrido. La lista fija de filas/columnas conocida no representa con seguridad ese caso. Antes de tocar propagación, palancas FTE o Traer fórmulas en el Integral, localiza exactamente la lógica actual y determina qué operaciones pueden escribir en posiciones equivocadas. Si no se puede demostrar la correspondencia, recomienda bloquear esas operaciones en el rango afectado.

PLAN DE TRABAJO
Fase 1 — Diagnóstico del repositorio:
- Describe carpetas, módulos, rutas API y flujo de datos relacionado con MdC, Registro, propagación, Integral, Anexo, recálculo y exportación.
- Localiza la lógica de correspondencia y las listas fijas del Integral.
- Localiza los tests actuales y cómo se ejecutan.
- Entrega un mapa de dependencias y riesgos, citando rutas y funciones concretas.
- No edites todavía.

Fase 2 — Protección inmediata:
- Diseña un bloqueo seguro para operaciones del Integral cuando la correspondencia de fila/columna no esté demostrada.
- Añade pruebas de regresión antes de cambiar el comportamiento.
- No supongas que el desplazamiento es uniforme: puede cambiar por tramo, fila o rango.
- Conserva los originales y registra cualquier operación reversible.

Fase 3 — Control de salida:
- Diseña e implementa por etapas controles para errores nuevos de Excel, fórmulas convertidas en valores, vínculos rotos o externos al proyecto, consistencia de totales y correspondencia del Anexo 7 con su MdC.
- Distingue fallos preexistentes en los originales de fallos introducidos por el proceso.
- No declares una entrega validada si existen bloqueos sin resolver.

Fase 4 — Propagación:
- Evalúa la regla actual de igualdad con el Indep original.
- Propón identidad estructural de fila y columna, además de dirección y comparación con línea base.
- Mantén una sola lógica de propagación para cambios del Registro y archivos de línea base.
- No propagues automáticamente filas duplicadas, vacías ambiguas o correspondencias no únicas.

Fase 5 — Producto e interfaz:
- Unifica navegación en Trabajar, Revisar y Automatizar.
- Edición rápida debe ser un modo dentro de MdC, no una vista independiente.
- Unifica Propagar cambios y Exportar como puertas de entrada; conserva los tres resultados de exportación: entrega recalculada, respaldo sin recalcular y libro unificado de trabajo.
- Mantén grilla densa, frontend sin framework y SVG locales.

FORMA DE RESPONDER
Para cada fase entrega:
1. Qué encontraste, con archivos y funciones exactos.
2. Qué está comprobado y qué sigue siendo hipótesis.
3. Riesgos y efectos secundarios posibles.
4. Cambios mínimos recomendados.
5. Pruebas que deben pasar y pruebas nuevas.
6. Criterios de aceptación verificables.

Empieza únicamente por la FASE 1. No modifiques código hasta entregar el diagnóstico y esperar mi aprobación explícita.
```

---

## 3. Resumen ejecutivo del producto

**MdC Studio** es una aplicación web local para trabajar los Modelos de Costos de una oferta de servicios TI para un cliente bancario. Cada ronda contiene seis MdC y un Anexo 7:

| Archivo / modelo | Rol |
|---|---|
| Indep | Maestro; los demás leen de él mediante vínculos externos. |
| Bloques | Escenario por bloques de servicio. |
| EU+Can | Escenario de dos torres. |
| EU+Inf | Escenario de dos torres. |
| Can+Inf | Escenario de dos torres; alimenta también a Integral. |
| Integral | Escenario de tres torres, con estructura de Dimensionamiento diferente. |
| Anexo 7 | Archivo de precios para el cliente; sus bloques proceden de distintos MdC. |

El objetivo es que el equipo de pricing pueda trabajar dentro de la aplicación, sin tener que abrir Excel para completar el proceso. La salida esperada es siempre el juego completo de seis MdC más Anexo, con estructura equivalente a los originales y recalculado cuando corresponda.

### Restricciones que no se deben negociar sin autorización

- Backend Python/FastAPI en el PC anfitrión.
- Frontend HTML, CSS y JavaScript plano, sin framework ni build.
- Sin Node/npm en los equipos corporativos.
- Sin CDNs, servicios externos ni telemetría que saque datos del anfitrión.
- Excel instalado; VBA/macros bloqueadas. LibreOffice es opcional para recálculo.
- Grilla densa tipo Excel; conservar atajos y formato original.
- Originales siempre de solo lectura; cambios en Registro y reversibles.
- Conservar vínculos externos entre MdC.
- Tratar Integral como caso estructural especial.
- Las marcas de la app se deben superponer a los colores originales del Excel; no reemplazarlos.

---

## 4. Conclusiones principales de la revisión

La base funcional muestra avances reales, especialmente en edición, recálculo y Comparativa de rondas. Sin embargo, no conviene ampliar la automatización antes de cerrar los riesgos de correspondencia y validación de salida.

### Riesgos ordenados por prioridad

1. **Integral parcialmente corrido:** en la Ronda 3, M:V está alineado y W:CC sigue corrido. La lista fija actual no representa el caso completo. Propagación, palancas FTE y Traer fórmulas podrían escribir en columnas equivocadas.
2. **Propagación por dirección:** que una celda destino tenga el mismo valor que el Indep original no prueba que represente el mismo concepto. Vacíos, ceros o valores repetidos pueden generar coincidencias engañosas.
3. **Control de salida incompleto:** faltan controles sobre fórmulas convertidas en valores, vínculos a versiones externas, totales, coherencia anual y conciliación MdC–Anexo.
4. **Comparar por posición:** la inserción de una fila puede generar diferencias en cascada. Comparar A contra B tiene solo dos pruebas automáticas declaradas.
5. **Puertas duplicadas:** hay varios caminos para propagar y cuatro formas de exportar, sin que el usuario nuevo entienda fácilmente sus diferencias.
6. **Palancas acumulativas:** repetir una receta porcentual puede volver a incrementar el valor.
7. **Estado de recálculo:** hay que distinguir claramente valores recalculados, estimados y pendientes por MdC.
8. **Comparativa de rondas:** ha encontrado errores reales, pero faltan métricas de falsos positivos.
9. **Carga inicial:** la precarga de dependencias tarda aproximadamente 21 segundos según una muestra pequeña.
10. **Cabecera saturada:** ocho vistas y once controles en una línea hacen difícil encontrar la acción correcta.

### Función por función: veredictos de la revisión

| Función | Veredicto | Condición principal |
|---|---|---|
| Grilla MdC | Confiable con condiciones | Mantener límites de fórmulas matriciales y dependencias no trazables; no confundir edición instantánea con recálculo completo. |
| Comparar A contra B | Riesgosa | Alinear filas y ampliar pruebas; hoy compara principalmente por dirección. |
| Lado a lado | Confiable con condiciones | La sincronización funciona si la estructura coincide; no implica alineación semántica. |
| Comparativa de rondas | Confiable con condiciones | Buena evidencia de utilidad, pero validar cada hallazgo dudoso y medir falsos positivos. |
| Cambios automáticos | Riesgosa | Integral, propagación por dirección, palancas acumulativas y control final incompleto. |
| Libro | Confiable con condiciones | Unificar su propagación con el motor común. |
| Traer fórmulas | Confiable con condiciones | Completar revisión de fórmulas incompletas antes de exportar. |
| Anexo 7 | Confiable con condiciones | Validar estructura y rangos de bloques antes de actualizar. |
| Simulador | Confiable con condiciones | Reutilizar el motor de recetas y separar simulación de aplicación. |
| Edición rápida | Confiable | Bloquear salida de entrega mientras haya recálculo pendiente. |
| Un solo libro | Confiable con condiciones | Comunicar que no devuelve formato ni comentarios y que el Indep no se propaga dentro del libro. |
| Proyecto y Archivos | Confiable con condiciones | Validar identidad de ronda, roles de archivo y sustituciones. |
| Registro | Confiable con condiciones | Probar deshacer en operaciones multilibro y recetas completas. |
| Equipo | Confiable con condiciones | Falta verificar concurrencia y edición simultánea de una misma celda. |
| Tiempos de uso | Confiable con condiciones | La muestra de tiempos es pequeña; no generalizar aún. |

---

## 5. Recomendaciones funcionales prioritarias

### 5.1 Integral: dejar de depender de una lista fija

La dirección de una celda puede seguir siendo una referencia útil, pero no debe ser la única identidad. Se recomienda generar un mapa estructural por hoja, fila y tramo de columnas.

Para identificar la correspondencia, considerar:

- Etiquetas y jerarquía de filas: torre → servicio → perfil → nivel → ítem.
- Identidad semántica de columnas: año, mes, parámetro o concepto, no solo letra.
- Encabezados y periodos.
- Fórmulas normalizadas y patrón de referencias relativas.
- Referencias a otros MdC.
- Tipo de contenido y valor como evidencias complementarias.
- Coherencia con filas vecinas y tramos próximos.

El algoritmo debe poder detectar tramos distintos dentro de una misma fila o hoja. No asumir un único desplazamiento global. Debe generar niveles de confianza:

- **Alta:** correspondencia única y respaldada por varias evidencias; permite automatizar con las demás protecciones activas.
- **Media:** posible correspondencia, pero exige vista previa y confirmación humana.
- **Baja o contradictoria:** bloquear la escritura automática.

La correspondencia detectada debe ser compartida por propagación, palancas FTE y Traer fórmulas. No crear tres algoritmos independientes.

### 5.2 Propagación segura

Crear una sola lógica de propagación con dos orígenes posibles:

1. Cambios del Indep registrados dentro de MdC Studio.
2. Cambios del Indep detectados al compararlo con un archivo de línea base.

Para cada celda destino comprobar:

- Correspondencia única de hoja.
- Identidad estructural de fila.
- Identidad semántica de columna.
- Coincidencia con la línea base cuando corresponda.
- Ausencia de una edición posterior incompatible.

Clasificaciones posibles: **propagable, conflicto, ya estaba igual, excluido, ambiguo**. Las celdas ambiguas nunca se deben escribir automáticamente.

### 5.3 Comparaciones estructurales

Comparar y Lado a lado deberían permitir dos modos:

- **Alineado por concepto:** emparejar filas por etiqueta, jerarquía, claves estables y contexto.
- **Misma posición:** comparar estrictamente Hoja!B12 con Hoja!B12.

Una fila insertada debe mostrarse en su posición lógica, con una celda vacía en el otro lado y su número físico original visible. La navegación sincronizada debe seguir el índice de alineación, no el número físico de fila.

### 5.4 Fórmulas

Se recomienda una normalización conservadora apoyada en un árbol sintáctico (AST), si el parser es compatible con el entorno y puede probarse sin introducir dependencias externas prohibidas.

Normalizar espacios, mayúsculas de funciones, prefijos conocidos y paréntesis redundantes, respetando la precedencia. No asumir equivalencia general entre:

- `$A$1` y `A1`.
- `SUM(A1:A2)` y `A1+A2`.
- `A+B` y `B+A`.

Mantener separados fórmula y resultado guardado. Una coincidencia de resultado no significa que las fórmulas sean equivalentes.

Clasificaciones: **equivalente demostrable, posiblemente equivalente, distinta**.

### 5.5 Control de salida

El control debe comparar originales y resultados, separando defectos preexistentes de problemas introducidos por el proceso.

Prioridad recomendada:

1. Errores nuevos de Excel (`#REF!`, `#VALUE!`, `#NAME?`, etc.).
2. Fórmulas convertidas inesperadamente en valores.
3. Vínculos rotos, fuera del proyecto o a versiones antiguas.
4. Correspondencia estructural del Integral.
5. Conciliación de cada bloque del Anexo 7 con su MdC de origen.
6. Totales por año y total contractual frente a componentes.
7. Coherencia de parámetros comunes entre MdC.
8. Fórmulas incompletas y afectación de fórmulas matriciales.
9. Márgenes, tasas y deflactores fuera de rangos válidos.
10. Integridad de hojas, nombres, filas, columnas y estructura.

Estados de salida:

- **Bloqueo:** no se puede declarar la entrega como validada.
- **Advertencia:** requiere decisión explícita y deja evidencia en el Registro.
- **Información:** situación conocida sin problema nuevo detectado.

### 5.6 Recetas idempotentes

Una receta porcentual debe quedar asociada a una versión base y a un identificador de ejecución. Repetir la misma receta sobre la misma base no debe duplicar el efecto de forma silenciosa.

Separar:

- Variación: por ejemplo, +10 % respecto de una base identificada.
- Valor objetivo: fijar un resultado final concreto.

Registrar parámetros, base, fecha, MdC afectados y resultado. Mantener posibilidad de deshacer.

---

## 6. Nueva organización de la interfaz

Tres áreas principales:

### Trabajar
- MdC.
- Anexo 7.
- Edición rápida como modo de la grilla, no como vista independiente.

### Revisar
- Comparar archivos (antes «Comparar»).
- Lado a lado.
- Comparar rondas (antes «Comparativa»).
- Consistencia del Libro.
- Revisión de fórmulas incompletas.

### Automatizar
- Recetas (antes «Cambios automáticos»).
- Simulador.
- Propagar cambios como operación común reutilizada por otros flujos.

### Acciones globales
- Proyecto y archivos.
- Registro.
- Equipo.
- Exportar.

No se deben eliminar capacidades; se deben unificar las entradas y aclarar los propósitos.

### Puerta única de exportación

Debe conservar tres salidas distintas:

1. **Entrega recalculada:** ZIP con seis MdC y Anexo 7; predeterminada para entregar al cliente.
2. **Respaldo de versión:** estado actual sin recalcular; debe mostrar claramente si contiene valores pendientes.
3. **Libro unificado de trabajo:** seis MdC en un XLSX para continuar editando en Excel. No es sustituto de la entrega completa; el retorno no conserva formato ni comentarios y tiene conflictos estructurales conocidos.

No usar «Descargar» como etiqueta genérica para operaciones con efectos diferentes.

---

## 7. Sistema visual de referencia

Mantener interfaz densa y familiar para usuarios expertos en Excel. Modernizar controles y paneles sin convertir la grilla en un dashboard.

### Tokens CSS iniciales

```css
:root {
  --font-ui: "Segoe UI", Arial, sans-serif;
  --font-mono: Consolas, "Cascadia Mono", monospace;

  --font-xs: 11px;
  --font-sm: 12px;
  --font-md: 13px;
  --font-lg: 15px;

  --row-height: 22px;
  --header-height: 38px;
  --toolbar-height: 34px;

  --space-1: 4px;
  --space-2: 8px;
  --space-3: 12px;
  --space-4: 16px;

  --app-bg: #F3F5F7;
  --panel-bg: #FFFFFF;
  --panel-alt: #F8FAFC;
  --grid-bg: #FFFFFF;

  --text-main: #101828;
  --text-secondary: #475467;
  --text-muted: #667085;
  --text-disabled: #98A2B3;

  --border: #D0D5DD;
  --border-soft: #EAECF0;
  --border-strong: #98A2B3;

  --accent: #175CD3;
  --accent-hover: #1849A9;
  --focus-ring: #84CAFF;

  --radius-sm: 3px;
  --radius-md: 5px;
}
```

### Estados superpuestos

No cambiar el `background-color` original de una celda. Usar bordes, marcas, iconos o patrones superpuestos. Una misma celda puede estar editada y pendiente simultáneamente.

| Estado | Color | Marca complementaria |
|---|---|---|
| Diferencia entre MdC | `#9A6700` | Borde izquierdo punteado / `≠` |
| Editado | `#087E8B` | Subrayado doble / lápiz |
| Pendiente de recálculo | `#667085` | Contorno discontinuo / reloj |
| Diferencia de fórmula o dato | `#B42318` | `×` |
| Mismo texto de fórmula, distinto resultado | `#B54708` | `≠v` |
| Solo izquierda | `#175CD3` | `←` |
| Solo derecha | `#6941C6` | `→` |
| Error nuevo | `#B42318` | Icono de error + etiqueta |
| Fijado manualmente | `#344054` | Candado |

La codificación no puede depender solo del color: debe distinguirse también por forma o símbolo, considerando daltonismo y fondos de Excel.

### Iconos

Usar SVG en línea locales, con `viewBox="0 0 24 24"`, `stroke="currentColor"` y peso consistente. No usar emojis, icon fonts ni CDNs.

### Cabecera propuesta

```text
┌───────────────────────────────────────────────────────────────────────┐
│ ← Proyectos  Proyecto ▼ │ TRABAJAR │ REVISAR │ AUTOMATIZAR │ Exportar│
│                                              5/6 MdC · ⟳  Registro · ⋯│
├───────────────────────────────────────────────────────────────────────┤
│ MdC ▼ │ Editar en: Indep, EU+Can ▼ │ Anexo 7 ☑ │ Edición rápida □   │
├───────────────────────────────────────────────────────────────────────┤
│ Hoja: Dimensionamiento │ Celda G246 │ ƒx fórmula │ Suma │ Promedio    │
└───────────────────────────────────────────────────────────────────────┘
```

Diseñar y verificar con 1366 px de resolución y zoom 125 %, considerando que el ancho CSS efectivo puede reducirse a aproximadamente 1090 px. Proyecto, Registro, Equipo y acciones menos frecuentes pueden ocupar accesos compactos o el menú de desbordamiento.

### Modo oscuro

No es prioritario. Si se incorpora, oscurecer primero paneles, barras y menús; no reinterpretar automáticamente los rellenos de la grilla. El modo claro debe seguir siendo el predeterminado.

---

## 8. Plan de implementación sugerido

| Etapa | Trabajo | Verificación mínima |
|---|---|---|
| 0 | Protección inmediata del Integral | Ronda 3: M:V y W:CC; ninguna escritura sin correspondencia validada. |
| 1 | Controles de salida | Archivos reales con errores introducidos y preexistentes; comprobar que se distinguen. |
| 2 | Un solo motor de propagación | Registro y línea base producen clasificación coherente; deshacer exacto. |
| 3 | Alineación estructural del Integral | Desplazamientos parciales por tramo y por fila; casos ambiguos bloqueados. |
| 4 | Recetas idempotentes | Ejecutar dos veces sobre la misma base no duplica el efecto. |
| 5 | Comparación semántica | Insertar, eliminar, mover y renombrar filas sin diferencias en cascada. |
| 6 | Navegación y exportación unificadas | Usuarios completan las tareas típicas sin confundir las salidas. |
| 7 | Sistema visual | Zoom 125 %, distintas resoluciones, estados simultáneos y colores originales del Excel. |

No saltar directamente a la etapa visual si la etapa de protección del Integral o la validación de salida siguen abiertas.

---

## 9. Pruebas nuevas prioritarias

### Propagación

- Filas desplazadas con celdas vacías iguales.
- Filas distintas con el mismo número o sueldo.
- Filas duplicadas con la misma etiqueta y contenido.
- Destino editado después de la línea base.
- Destino que ya contiene el valor nuevo.
- Fórmulas con referencias relativas.
- Vínculos externos rotos o a versiones antiguas.
- Integral parcialmente alineado.
- Deshacer propagación aplicada a varios MdC.
- Propagación parcial con destinos seguros, ambiguos y conflictivos.

### Integral

- Desfase constante en toda la hoja.
- M:V alineado y W:CC desplazado.
- Desplazamientos diferentes por fila.
- Inserción de columna en mitad del rango.
- Encabezados de meses/años modificados.
- Fórmulas equivalentes con referencias relativas distintas.
- Contenido repetido que dificulta determinar anclas.
- Estructura de una ronda posterior distinta de Ronda 3.
- Correspondencia imposible de resolver.

Cada caso debe probar Propagar, palanca FTE y Traer fórmulas por separado.

### Comparar

- Insertar, eliminar y mover una fila.
- Renombrar una fila sin cambiar contenido.
- Cambiar nombre y contenido simultáneamente.
- Etiquetas repetidas en servicios o torres distintos.
- Fórmula igual y resultado distinto.
- Fórmula distinta y resultado igual.
- Referencias absolutas frente a relativas.
- `SUM` frente a suma con operadores.
- Vínculos externos sin resolver.
- Hojas con nombres diferentes.

### Recetas y simulador

- Ejecutar la misma receta dos veces sobre la misma base.
- Cambiar parámetros de una receta ya ejecutada.
- Deshacer y volver a aplicar.
- Cambiar el Indep entre ejecuciones.
- Sueldos con fórmulas dependientes de otros sueldos.
- Simular sin aplicar y verificar que el Registro no cambia.
- Aplicar simulación y comparar contra recálculo real.
- Escenario neutro sin variaciones.
- Verificar que no se recalculan MdC que no fueron afectados.

### Anexo y exportación

- Agregar, quitar y reordenar servicios.
- Cambiar margen y deflactor en la misma operación.
- Proteger las ediciones manuales fijadas.
- Conciliar cada bloque del Anexo con su MdC.
- Conciliar totales por año y total contractual.
- Detectar fórmulas convertidas en valores.
- Detectar vínculos externos o a versiones retiradas.
- Abrir la salida en Excel y recalcular.
- Confirmar estructura, formato, hojas y contenido de los siete archivos.

---

## 10. Datos de rendimiento del brief: referencia, no SLA

La muestra declarada es pequeña (un día y un usuario). Sirve como orden de magnitud, no como garantía:

| Acción | Tiempo declarado |
|---|---:|
| Editar celdas en servidor, sin recálculo | Mediana 5 ms; máximo 35 ms |
| Abrir una hoja | ~50 ms |
| Desplazar hoja / cargar celdas | ~35 ms |
| Ciclo completo de edición | 0,6–0,8 s |
| Precarga de dependencias al abrir proyecto | ~21 s |
| Recálculo LibreOffice | ~2 min por MdC, varios en paralelo |
| Simulación con palancas | 25 s–4 min por MdC |
| Guardar versión de seis MdC | ~5 s |

No optimizar a ciegas la grilla antes de medir. El cuello de botella más claro del brief es la precarga inicial de dependencias.

---

## 11. Cómo debe trabajar Claude durante el desarrollo

- Mantener una lista de decisiones arquitectónicas y no cambiarlas silenciosamente.
- Antes de tocar lógica crítica, explicar el flujo actual y los puntos exactos de escritura.
- Añadir pruebas antes o junto con cada cambio; no limitarse a modificar código.
- Ejecutar las pruebas existentes y reportar cuáles no pudo ejecutar y por qué.
- No convertir advertencias en aprobaciones automáticas para reducir ruido.
- No borrar ni alterar archivos originales de MdC.
- No cambiar formatos, vínculos o estructura de libros sin pruebas de regresión.
- Mantener separados los resultados de fórmula y los valores almacenados.
- Registrar supuestos y límites conocidos en documentación técnica.
- Entregar cambios pequeños y explicar cómo revertirlos.
- No afirmar «funciona» si solo se revisó el código; indicar si fue inspeccionado, ejecutado o validado con libros reales.

### Formato de reporte que se le debe pedir a Claude

```text
FASE:

ARCHIVOS INSPECCIONADOS:

COMPORTAMIENTO ACTUAL OBSERVADO:

EVIDENCIA EN CÓDIGO (rutas, funciones, líneas):

PRUEBAS EXISTENTES EJECUTADAS:

RESULTADO DE LAS PRUEBAS:

RIESGOS Y CASOS NO CUBIERTOS:

CAMBIO MÍNIMO PROPUESTO:

ARCHIVOS QUE MODIFICARÍA:

PRUEBAS NUEVAS:

CRITERIOS DE ACEPTACIÓN:

¿REQUIERE APROBACIÓN ANTES DE IMPLEMENTAR?:
```

---

## 12. Criterio de éxito

MdC Studio estará en mejor posición cuando un analista pueda completar una ronda sin salir de la aplicación y, al exportar, tenga evidencia verificable de que:

- los seis MdC y el Anexo corresponden a la ronda correcta;
- las operaciones se aplicaron solo donde la identidad estructural estaba demostrada;
- los vínculos entre libros siguen funcionando;
- los recálculos terminaron y su estado está visible por MdC;
- el Anexo coincide con los MdC que alimentan sus bloques;
- no aparecieron errores nuevos ni fórmulas convertidas inesperadamente en valores;
- las advertencias y excepciones quedaron documentadas;
- la salida conserva estructura y formato esperados;
- cada cambio puede rastrearse y revertirse mediante el Registro.

**Principio rector:** automatizar cuando exista evidencia, pedir confirmación cuando exista ambigüedad y bloquear cuando haya riesgo de escribir en el lugar equivocado.

