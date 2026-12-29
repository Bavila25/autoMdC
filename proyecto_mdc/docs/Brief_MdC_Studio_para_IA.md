# MdC Studio: rediseño visual y revisión funcional

> **Para la IA que lee esto.** Eres revisor de producto y diseñador de interfaz. No tienes el código; este documento
> describe la app tal como está hoy (diciembre 2026), con datos medidos y límites conocidos. Te pedimos tres cosas
> (sección 9): una propuesta de diseño visual, una crítica de las funciones (¿hacen bien lo que prometen?) y una
> propuesta para ordenar y optimizar las vistas. Donde algo no esté claro, dilo y propón cómo verificarlo; no lo des
> por bueno.

---

## 1. Qué es y para quién

**MdC Studio** es una app web local para trabajar los **Modelos de Costos (MdC)** de una oferta de servicios de TI a un
cliente bancario. Cada MdC es un Excel grande (decenas de hojas y cientos de miles de celdas). Con él se calcula, a partir
de perfiles, sueldos, dotación (FTE) mes a mes, tarifas, costos relacionados, IPC y margen, el precio de cada línea de
servicio para 5 años.

Una ronda de la oferta tiene **6 MdC + 1 Anexo**:

| MdC (nombre corto) | Papel |
|---|---|
| **Indep** | Maestro. Los demás leen de él por vínculos externos (tarifas, etc.). |
| **Bloques** | Escenario por bloques de servicio. |
| **EU+Can**, **EU+Inf**, **Can+Inf** | Combinaciones de dos torres. |
| **Integral** | Las tres torres. También sigue a Can+Inf y tiene la estructura distinta: parte del Dimensionamiento está corrida 4 columnas. |
| **Anexo 7** | Excel de precios que se entrega al cliente. Cada bloque de filas sale de un MdC. |

**Usuarios.** Un equipo pequeño de analistas de pricing que venía trabajando todo a mano en Excel: abrir dos libros,
copiar de uno a otro, recalcular, pegar en el Anexo y revisar. Saben Excel muy bien; esperan los mismos atajos
(Ctrl+C/V, F2, Ctrl+Z, Ctrl+D) y desconfían de lo que «la app hace sola» si no ven el antes y el después.

**Objetivo del dueño de la app.** Que todo se haga dentro de la app, rápido y en un solo lugar: editar una vez y que llegue a
los MdC que corresponde y al Anexo, sin abrir Excel para «terminar» algo. Lo que se descarga ya viene recalculado y con
el mismo formato del original. Si algo no se puede automatizar, se dice claramente.

**Criterio de salida.** Siempre el juego completo (6 MdC + Anexo), cada archivo con la misma estructura que su entrada.
Lo que ya venía mal en la entrada no es un error de la salida: solo se alerta lo que dejó el proceso.

---

## 2. Restricciones que tu propuesta debe respetar

- **Técnica:**
  - servidor Python (FastAPI) en el PC de una persona (el «anfitrión»); los demás entran por navegador en la red de la
    oficina o la VPN;
  - frontend en **HTML + CSS + JavaScript sin framework ni paso de compilación** (sin Node ni npm en el equipo);
  - una propuesta que exija React, Tailwind con build o librerías de componentes no se puede aplicar tal cual: tradúcela a
    CSS y JS planos, o di qué parte requeriría otra cosa.
- **Equipo:** Windows corporativo con Excel instalado; las macros están bloqueadas por política, así que nada en .xlsm
  con VBA. LibreOffice es opcional y se usa para recalcular.
- **Privacidad:** los MdC nunca salen del PC del anfitrión. Nada de servicios externos, CDNs con datos ni telemetría
  fuera. Las fuentes y los íconos deben poder ir dentro de la app.
- **Densidad:** es una herramienta de trabajo con grillas de miles de filas. Se prefiere mucha información visible antes
  que espacios amplios. La grilla imita a Excel a propósito.
- **Decisiones que no hay que deshacer** (costaron pruebas con archivos reales):
  - Los vínculos entre MdC (Indep → los demás, Can+Inf → Integral) son parte del diseño: no se cortan ni se «aplanan».
  - Los originales siempre son de solo lectura. Toda edición queda en un Registro, reversible.
  - El Integral tiene diferencias propias. No se le aplican sin más los arreglos de los otros MdC.
  - Las marcas de la app (diferencia, editado, comparación) deben verse **encima de los colores propios del Excel**
    (relleno, formato condicional).

---

## 3. Cómo se ve hoy

**Cabecera (una sola fila, de izquierda a derecha):**

`← Volver` · 8 pestañas de vista (**MdC · ⚡ Cambios automáticos · Simulador · Libro · Anexo 7 · Comparar · Comparativa ·
Archivos**) · `📁 Proyecto` · `👥` · `Registro (n)` · `⏱` · **Guardar versión** (botón principal) · `Recalcular` ·
`⚡ Edición rápida` · `📚 Un solo libro` · `⬇ Descargar`

**Debajo, en la vista MdC:**
- barra de MdC: «Ver» (cuál se muestra) y «Editar en» (a cuáles llegan las ediciones, con chip «Anexo 7»);
- barra de fórmula (dirección, ƒx, recuento, suma y promedio de la selección);
- grilla tipo Excel con pestañas de hojas abajo;
- inspector a la derecha (la celda en cada MdC, agrupada por variante, y «Lo ligado»);
- panel opcional «◫ Ver otro al lado».

**Estilo actual:**
- fuente Segoe UI y Consolas para direcciones y fórmulas;
- fondo `#f6f7f9`, paneles blancos, bordes `#e3e6ea`;
- acento azul `#1f6feb`;
- colores de estado: ámbar `#fff3d1` (difiere entre MdC), verde `#e3f6e8` (editado), rojo `#b91c1c` (error);
- filas de 22 px;
- 11 modales;
- los íconos son emojis (⚡ 📁 👥 ⏱ 📚 ⬇ ◫ ⟳ ✎).

**Problemas que ya vemos (confírmalos o discútelos):**
1. **Cabecera saturada:** 8 vistas y 11 botones en una línea. En pantallas de 1366 px o con zoom 125 % se aprieta.
2. **Nombres que se confunden:**
   - «Comparar» (un MdC contra otro archivo) y «Comparativa» (ronda completa contra ronda completa);
   - dos «⚡» con significados distintos: Cambios automáticos y Edición rápida.
3. **Funciones que se pisan:**
   - Propagar desde el Indep existe en «Libro», en «Cambios automáticos» y como aviso «Propagar a …» al editar.
   - Para sacar archivos hay cuatro salidas: Guardar versión (zip sin recalcular), Descargar (recalculado), Un solo libro
     y Descargar todo en Cambios automáticos.
   - El usuario nuevo no sabe cuál usar.
4. **El estado del recálculo** (⟳, «Recalcula en N s», barra por MdC) es clave para confiar en los números, pero
   compite con todo lo demás.
5. **Emojis como íconos:** se ven distintos según el equipo y no tienen el mismo peso visual.
6. **Cuatro colores para las marcas** de «Comparar lado a lado»: rojo = fórmula o dato distinto, naranja = mismo
   contenido y otro valor, azul = solo a la izquierda, morado = solo a la derecha. Se suman al ámbar y al verde de la
   grilla y al formato condicional del Excel. Hay que revisar que se distingan, incluso con daltonismo.

---

## 4. Inventario de vistas y funciones

Para cada función: qué promete, cómo lo hace por dentro (lo necesario para juzgarla), qué está **comprobado** y qué
**límites o riesgos** conocemos.

### 4.1 Vista MdC (grilla multi-MdC)
- **Promete:** ver y editar los 6 MdC como en Excel. Cada celda sabe su valor en todos los MdC, y la edición va a los
  MdC de «Editar en» y, si se marca, al Anexo al instante.
- **Cómo:**
  - Las ediciones se guardan aparte de los originales.
  - Lo que afecta al cálculo se recalcula en segundo plano: unos 2 min por MdC con LibreOffice, varios a la vez.
  - Lo que no afecta ninguna fórmula queda al día al instante.
  - Si el margen cambia, el precio se calcula exacto al instante: precio = coste / (1 − margen − impuestos).
- **Comprobado:**
  - margen en vivo: 1.241 celdas simuladas iguales al recálculo real (diferencia ≤ 4e-15);
  - LibreOffice reproduce los precios de Excel en estos MdC;
  - ciclo de edición de 0,6 a 0,8 s con 6.498 celdas ya editadas (antes, 10 s).
- **Límites:**
  - Las fórmulas matriciales no se editan.
  - «¿Qué depende de esta celda?» no sigue INDIRECT, OFFSET ni vínculos a otros libros.
  - Ctrl+X no redirige las fórmulas que leían lo cortado (avisa).
  - Las fórmulas se escriben en inglés con coma, como las guarda Excel por dentro; el usuario de Excel en español escribe
    `SUMA(…;…)`. Hay que decidir si eso es una fricción real.

### 4.2 Comparar (un MdC contra otra versión o un archivo externo)
- **Promete:** decir qué cambió entre A y B, por tema (sueldos, FTE, curva, costos, parámetros…), con el efecto en el
  Fee del Anexo y el total del contrato. El detalle va por bloques de filas.
- **Cómo:**
  - Compara **celda por celda por dirección** (Hoja!B12 con Hoja!B12).
  - Antes de comparar, normaliza las fórmulas: quita comillas de hoja, los prefijos `_xlfn.` y `_xlws.` y los espacios;
    `5.0` pasa a `5`, `TRUE()` a `TRUE` y todo va en mayúsculas.
  - Los vínculos externos `[n]` se traducen al nombre del archivo al que apuntan.
  - Compara también el valor guardado: separa «misma fórmula, otro resultado» de «otra fórmula, mismo resultado» (estas
    últimas, ocultas por defecto).
- **Comprobado:** 2 pruebas automáticas, pocas; sobre todo se usó con archivos reales.
- **Límites y riesgos:**
  - **Por posición, no por contenido:** si en B se insertó una fila, todo lo que viene debajo sale como distinto.
    No hay alineación de filas; solo la Comparativa de rondas la tiene (4.4).
  - **Fórmulas equivalentes escritas distinto** salen como distintas: `=A1+A2` frente a `=SUM(A1:A2)`, `$A$1` frente a
    `A1`, el orden de los términos.
  - **Archivos con formato distinto:** un .xlsm o un libro guardado por otro programa puede traer fórmulas compartidas o
    escritas de otra forma. La normalización cubre los casos vistos (Excel frente a LibreOffice), no todos.
  - Las fórmulas cuyo vínculo no se pudo resolver se comparan con «?»: dos vínculos rotos distintos pueden parecer iguales.

### 4.3 Comparar lado a lado (dentro de la vista MdC)
- **Promete:** el MdC del proyecto a la izquierda, editable, y otro MdC o archivo a la derecha, con las grillas a la
  par (misma fila, mismo ancho, desplazamiento conjunto). Las celdas distintas se marcan en los dos lados **en vivo**: al
  editar o recalcular se vuelve a comparar (~0,1 s por hoja). Se recorre con ◀ ▶ o F8 y «⇐ Traer» copia lo de la
  derecha.
- **Cómo:**
  - Usa la misma normalización que Comparar.
  - Un vínculo al libro del otro lado cuenta como referencia local: en EU+Can `=[Indep]LS1!G246` es lo mismo que
    `=LS1!G246` en el Indep. Sin esto salían unas 57 falsas «fórmula distinta» en una sola hoja.
  - Un valor que espera recálculo no se compara.
- **Comprobado:** 8 pruebas automáticas; alineación verificada en el navegador con zoom 125 %.
- **Límites:**
  - los mismos de 4.2 (por posición, equivalencias de fórmula);
  - con un archivo externo, la hoja de la derecha sigue a la de la izquierda por nombre: si el archivo tiene la hoja con
    otro nombre, no la encuentra.

### 4.4 Comparativa (ronda contra ronda)
- **Promete:** dos rondas completas (zip o carpeta). Primero, **qué se editó**: servicios, perfiles e ítems de costo, por
  su nombre, con antes y después y en qué MdC. Después, fórmulas y coherencia; al final, plegados, el precio y los
  porcentajes. Cada hallazgo lleva ✓ (el cambio se entiende) o ▲ (por revisar). Sale un informe en Excel para la
  jefatura.
- **Cómo:**
  - Las filas **se emparejan por lo que son** (servicio, perfil, nivel; torre e ítem), no por su número.
  - Reglas que explican el motivo antes de avisar:
    - ✓: número que pasó a fórmula, misma corrección en todos los MdC, FTE repartidos entre perfiles parecidos, precio
      que sigue a FTE, tasa o margen;
    - ▲: fórmula perdida, error nuevo, cambio que falta en un MdC, columna pegada desde otro MdC, cambios de año
      corridos, vínculo a una versión vieja.
  - Que un valor suba o baje no es alarma.
- **Comprobado:** 17 pruebas. Con la Ronda 3 real encontró errores que el equipo no había visto:
  - una columna de mes 1 pegada desde otro MdC, que cambiaba los FTE de todo el contrato;
  - un cargo único repartido de forma incompleta en 4 MdC;
  - una corrección hecha solo en el Indep.
- **Límites:**
  - Las reglas se escribieron sobre los patrones de 2 o 3 rondas: un patrón nuevo cae en «motivo no encontrado» (▲).
  - El emparejamiento por nombre falla si cambian el nombre y el contenido a la vez.
  - ¿Cuántos ▲ son ruido? No está medido. El usuario aclara con una nota y el ▲ pasa a ✓, pero no hay estadística de
    falsos positivos.

### 4.5 ⚡ Cambios automáticos (paquetes)
- **Promete:** reemplazar el ciclo manual completo con una **receta** que la app aplica sola, con vista previa antes de
  ejecutar y deshacer completo:
  1. propagar desde el Indep;
  2. palancas (IPC, tasas por banda, sueldos ± %, FTE ± %, horas, tipo de cambio, IA…);
  3. margen fijo o por precio objetivo;
  4. recalcular solo los MdC tocados;
  5. actualizar el Anexo;
  6. confirmar.

  Al final hay un control de salida contra la entrada, un reporte Excel y la descarga de todo.
- **Cómo funciona la propagación:**
  - Toma **las ediciones del Indep hechas en la app** (el Registro).
  - Para cada celda editada y cada MdC destino: si el destino tenía en el original **lo mismo que el Indep original** en
    esa dirección, y nadie lo tocó después, recibe el valor nuevo. Si no, es **conflicto** y no se toca.
  - Se excluyen:
    - las hojas del Anexo dentro del MdC (02_ a 08_), Hoja1 a Hoja3 y Resumen;
    - las fórmulas con vínculo externo y las fórmulas matriciales;
    - en el Integral, las filas «corridas» del Dimensionamiento desde la columna M. Esa lista de filas está fija en el
      código.
- **Precio objetivo:** el margen se despeja exacto de precio = coste / (1 − margen − impuestos), sobre las líneas que
  cotiza cada escenario (también fijas en el código).
- **Comprobado:**
  - 20 pruebas con libros sintéticos;
  - un ciclo completo con Excel real: sueldos +10 % y el mismo precio → el precio queda igual y el margen baja;
  - escenario neutro = precio actual exacto (razón 1,000000000 en 10 líneas de servicio y 35 líneas del Anexo).
- **Límites y riesgos (importantes para tu revisión):**
  - **Solo propaga lo editado en la app.** Si alguien editó el Indep en Excel y lo subió de nuevo, ese cambio no entra
    aquí: va por la vista Libro, con «línea base». Dos caminos para lo mismo.
  - **Por dirección, no por concepto.** La regla «el destino estaba igual al Indep» protege bien cuando la estructura
    difiere: sale conflicto en vez de escribir mal. Pero si dos filas desplazadas tienen casualmente el mismo contenido
    (por ejemplo, celdas vacías o el mismo número), puede escribir en la fila equivocada. No hay una prueba con ese caso.
  - **Las fórmulas se copian como texto a la misma dirección.** Eso es correcto si la fila es la misma en los dos MdC; no
    se ajustan las referencias.
  - **Integral corrido (corregido el 28-12-2026):** la app usaba una lista fija de 47 filas «corridas». Medido con los
    archivos actuales de la Ronda 3, el Integral calza entero con el Indep y la lista estaba mal: la palanca FTE no
    multiplicaba S:V y sí CD:CG. Hoy la correspondencia se mide fila por fila y por tramo con los datos; donde no se
    puede demostrar, no se escribe. (La versión anterior de este documento decía «M:V alineado y W:CC corrido»: era una
    nota del 16-12 que ya no vale.)
  - **Las palancas en % se acumulan:** ejecutar dos veces la misma receta suma dos veces. Está avisado en la vista previa,
    pero no se impide.
  - **Sueldos con fórmula** quedan `=(fórmula)*1,05`, salvo los que leen otro sueldo (ya suben con él). Si la fórmula
    lee otra columna que también sube, podría quedar subido dos veces (sospecha, no verificada).
  - **El control de salida mira poco:** errores `#…` nuevos en 6 hojas clave más la hoja de servicio, y deflactores
    negativos o fuera de 0..1. No detecta fórmulas que quedaron como valor fijo después del proceso, totales que no
    cuadran ni filas del Anexo que dejaron de corresponder a su MdC.

### 4.6 Libro (revisión y propagación «manual asistida»)
Tiene tres partes:
1. ¿Está consistente el libro? Revisa parámetros comunes, filas donde un MdC se aparta de los otros cinco y vínculos
   rotos o a otra versión.
2. ¿Qué se mueve si edito el Indep?
3. Propagar con línea base: un archivo anterior. Se revisa, se clasifica (se propaga, conflicto, ya estaba igual o fila
   corrida) y se registra.

Mismos límites de dirección y de filas corridas que 4.5. **Se pisa con 4.5.**

### 4.7 Traer fórmulas de otro MdC
- **Promete:** reponer fórmulas que faltan o que alguien tapó con valores, desde el Indep u otro archivo, con vista
  previa celda por celda y Ctrl+Z. Al pegar valores que coinciden con fórmulas de un MdC, la app lo detecta y ofrece
  traer las fórmulas.
- **Cómo:** traduce cada vínculo `[n]` por el archivo al que apunta. Una versión vieja de un MdC pasa a su archivo
  actual; si apunta al propio destino, queda sin vínculo.
- **Comprobado:** 25 pruebas.
- **Límites:**
  - No trae (y dice por qué): vínculo roto, `#REF!`, hoja o nombre que el destino no tiene, fórmulas matriciales y las
    columnas corridas del Integral (con la lista fija).
  - Una fórmula «incompleta» solo avisa, no bloquea. **Falta la fase 3:** una revisión de fórmulas incompletas antes de
    descargar.

### 4.8 Anexo 7 (vivo por bloque)
- **Promete:** el Anexo trabajado como grilla. Cada bloque muestra si está al día o cuántas filas tiene por actualizar, y
  «Actualizar» escribe solo los bloques que cambiaron. La edición a mano queda fijada y la actualización no la pisa.
- **Cómo:** cuando cambia un deflactor, rehace los fees en cadena (J = H·(1−I), L = J·(1−K)…).
- **Comprobado:** casos reales de margen, sueldo y deflactor con diferencias < 1e-6.
- **Límites:** los rangos de filas de cada bloque están fijos (04 ← EU+Can 8-17, EU+Inf 18-48, Can+Inf 49-77). Si el
  Anexo de una ronda nueva agrega líneas, hay que cambiar el código.

### 4.9 Simulador
- **Promete:** «qué pasa si…» sin tocar el proyecto:
  - margen global o por línea, exacto e instantáneo;
  - las palancas de 4.5 con «▶ Simular», que recalcula copias en 25 s a 4 min por MdC;
  - «Aplicar al registro» para pasar el resultado a los MdC.
- **Se pisa en parte con 4.5:** son las mismas palancas.

### 4.10 Edición rápida y Un solo libro
- **Edición rápida:**
  - acumula ediciones sin recalcular y recalcula una sola vez al terminar;
  - una barra amarilla dice cuántas celdas y qué MdC esperan el recálculo.
- **Un solo libro:**
  - **Exportar:** los 6 MdC en un .xlsx (unos 50 MB). Excel tarda unos 2 min en abrirlo; después, 2 a 3 s por
    edición. Trae vistas personalizadas por MdC, sin macros.
  - **Volver:** se trae de vuelta con vista previa celda por celda y una sola entrada en el Registro.
  - **Límites:**
    - vuelven valores y fórmulas, no formato ni comentarios;
    - insertar filas o columnas y las fórmulas que leen otro escenario son conflicto;
    - un cambio en el Indep no se propaga dentro del libro.

### 4.11 Proyecto, Archivos, Registro, Equipo, ⏱ Tiempos de uso
- **Proyecto, Archivos:** carpeta por proyecto. Al subir, se reconoce cada MdC por su nombre. Al reemplazar un archivo,
  el anterior pasa a «Retirados»; nunca se borra nada sin pedir que se escriba ELIMINAR.
- **Registro:** cada cambio con quién, cuándo, celdas y antes/después; reversible; se exporta a CSV.
- **Equipo:** usuarios con contraseña; avisos cuando otro edita.
- **⏱ Tiempos de uso:** cuánto tarda cada acción. Guarda solo tiempos, nunca contenido.

---

## 5. Lo que sabemos con datos reales

**Tiempos (servidor, equipo del anfitrión).** Muestra chica: un día y un usuario. Tómalos como orden de magnitud.

| Acción | Tiempo |
|---|---|
| Editar celdas (servidor, sin recálculo) | mediana 5 ms, máx. 35 ms |
| Abrir una hoja | ~50 ms |
| Desplazar la hoja (cargar celdas) | ~35 ms |
| Ciclo de edición completo en la grilla | 0,6–0,8 s |
| Precarga al abrir un proyecto (grafos de dependencias) | **~21 s** (la app responde más lento en ese rato) |
| Recálculo con LibreOffice | ~2 min por MdC, varios en paralelo |
| Simular con palancas | 25 s – 4 min por MdC |
| Guardar versión (6 MdC) | ~5 s (antes 14 s, y bloqueaba a todos) |
| Mientras alguien guarda, otro desplaza la hoja | 45 ms (antes, hasta 3,6 s) |

**Fallos reales que encontramos y corregimos.** Dicen dónde suelen fallar los procedimientos:
- **Excel recalculaba mal los vínculos relativos.** Los libros guardan la carpeta de quien los guardó la última vez y
  Excel redirigía los vínculos allí: en el Integral quedaban unos 3.000 `#REF!` en cadena hasta los precios. Se quita esa
  marca en la copia que se recalcula. **Lección:** un número puede verse bien en la app y salir roto en Excel.
- **Ruido de vínculos en las comparaciones:** 57 falsas diferencias en una hoja porque el mismo vínculo tiene otro
  número `[n]` en cada libro. Corregido para la comparación lado a lado.
- **Vínculos a versiones viejas:** unas 125 tarifas de un MdC leían un Indep de otra versión y salían hasta un 12 % más
  altas. Se detectó en la revisión del Libro.
- **Errores de copia entre MdC en la Ronda 3** (ver 4.4): los vio la Comparativa, no el equipo.
- **Edición lenta:** 10 s por cambio, por un cálculo repetido por cada celda editada. Corregido a 0,6–0,8 s.

**Lo que no está medido** (y quisiéramos saber cómo medirlo):
- la tasa de falsos ▲ en la Comparativa;
- cuántas propagaciones salen como conflicto en un caso real y cuántas de esas eran propagables;
- si el usuario entiende la diferencia entre las cuatro formas de sacar archivos.

---

## 6. Pruebas automáticas hoy

179 pruebas pasan. La cobertura es despareja:

| Área | Pruebas | Comentario |
|---|---|---|
| Traer fórmulas | 25 | buena |
| Un solo libro | 20 | buena |
| Cambios automáticos | 20 | libros sintéticos; 1 con Excel real |
| Comparativa de rondas | 17 | |
| Archivos | 15 | |
| Lado a lado | 8 | |
| **Comparar (A contra B)** | **2** | **débil** |
| Estructura del Integral (medida) | 11 (28-12) | alineado, corrido por tramo y por fila, sin demostrar |

Los libros sintéticos no reproducen varios fallos reales (el de los vínculos de Excel, por ejemplo). Solo se descubren con
archivos reales.

---

## 7. Preguntas concretas para ti

**Sobre si las funciones hacen bien lo que prometen:**
1. **Propagación por dirección más la regla «estaba igual al Indep».** ¿Te parece segura? ¿Qué casos de error ves? Propón
   una alternativa: emparejar filas por concepto (como la Comparativa) o detectar el corrimiento por filas en vez de
   usar una lista fija.
2. **Integral corrido.** Ya se mide por fila y por tramo (forma de cada celda en R1C1 comparada con el Indep; ver
   4.5). ¿Ves casos en los que esa medición pueda dar un corrimiento falso con confianza alta?
3. **Comparar por posición.** ¿Vale la pena alinear filas (por la etiqueta de la fila) también en Comparar y en Lado a
   lado? ¿Cómo mostrarías una fila insertada en la vista lado a lado sin romper el «fila N junto a fila N»?
4. **Equivalencia de fórmulas.** ¿Qué normalización adicional recomiendas (`$`, orden de términos, SUM frente a +)?
   ¿Dónde está el límite antes de esconder una diferencia real?
5. **Control de salida.** ¿Qué más debería revisar antes de descargar? Por ejemplo: fórmulas que pasaron a valor, Anexo
   contra su MdC, totales por año contra el total, vínculos a archivos fuera del proyecto. Ordénalos por valor y
   esfuerzo.
6. **Palancas acumulativas.** ¿Impedir, avisar más fuerte o cambiar a «valor absoluto respecto de la base»?
7. Con lo descrito, **¿qué procedimiento te parece más propenso a dejar un error silencioso** (que nadie note hasta el
   cliente)?

**Sobre vistas y flujo:**

8. **Agrupar en menos vistas.** Hoy hay 8 vistas y 11 botones. Proponemos tres grupos, pero queremos tu opinión:
   - *Trabajar*: MdC, Anexo, Edición rápida;
   - *Revisar*: Comparar, Lado a lado, Comparativa, Libro;
   - *Automatizar*: Cambios automáticos, Simulador;
   - y salidas unificadas.
9. **Una sola puerta de salida** que reemplace Guardar versión, Descargar, Un solo libro y Descargar todo, sin perder
   casos de uso. Hoy: zip sin recalcular para respaldo, recalculado para entregar, consolidado para editar en Excel.
10. **Una sola puerta de propagación** (Libro, Cambios automáticos y el aviso «Propagar a …»).
11. **Estado de confianza:** cómo mostrar siempre, sin ocupar mucho, si los números que se ven son reales (recalculados),
    estimados (≈) o pendientes (⟳), por MdC.

**Sobre diseño visual:**

12. **Sistema visual** para una herramienta densa tipo Excel: tipografía, escala, espaciado, una paleta de estados que se
    distinga encima de los colores del Excel y con daltonismo (diferencia, editado, pendiente, comparación en 4 tipos,
    error, fijado a mano) e íconos que reemplacen a los emojis (SVG en línea, sin CDN).
13. **Cabecera** que quepa en 1366 px con zoom 125 %.
14. **Modo claro y oscuro:** ¿vale la pena en una herramienta que imita a Excel?

---

## 8. Qué NO proponer

- Migrar a otro framework o a la nube, o procesar los MdC fuera del PC del anfitrión.
- Quitar la grilla tipo Excel ni sus atajos.
- Cortar o «resolver» los vínculos entre MdC.
- Corregir los datos de origen sin que el usuario lo confirme: lo que ya venía mal se informa aparte.
- Macros o VBA.

---

## 9. Formato de respuesta que esperamos

1. **Diagnóstico** (máx. 10 puntos): lo que está mal o es riesgoso, ordenado por impacto.
2. **Revisión funcional:** por cada función de la sección 4, una línea con uno de estos veredictos y el motivo:
   - *confiable*;
   - *confiable con condiciones* (cuáles);
   - *riesgosa* (por qué y cómo probarlo).
3. **Propuesta de vistas:** el nuevo mapa de navegación (qué se une, qué se mueve, qué se quita) y el flujo típico de
   una ronda de principio a fin en ese mapa.
4. **Sistema visual:** variables CSS (colores con hex, tipografía, espaciado, radios), la paleta de estados, la cabecera
   propuesta en un esquema ASCII y la vista MdC en un esquema ASCII.
5. **Plan por etapas:** primero lo que da más con menos riesgo. Cada etapa con su forma de verificar que no se rompió
   nada.
6. **Pruebas que faltan:** casos concretos que agregarías, sobre todo para propagación, Integral corrido y Comparar.
