# MdC Studio · editor multi-MdC (BBVA Perú 2027-2031)

Una sola interfaz tipo Excel para trabajar los 7 MdC a la vez. Cada celda conoce su valor en todos los MdC.
Edita una vez y elige a qué MdC se aplica. Los cambios quedan en un registro y, al guardar, se escriben dentro de cada xlsx.

## 1. Instalar (una vez)

Requisitos: **Python 3.10+**. LibreOffice es opcional; solo se usa para el botón *Recalcular*.

```
cd mdc_studio
python -m pip install -r requirements.txt
```


## Trabajar en equipo (red local o VPN)

Para que otras personas usen MdC Studio desde su PC, notebook o tablet sin instalar nada:

1. En el PC que tiene los MdC (el **anfitrión**) abra **`iniciar_red.bat`** (o `python iniciar.py --red`). La primera
   vez pide crear un usuario. La ventana negra muestra la dirección para los demás, p. ej. `http://192.168.1.20:8765/`.
2. Si Windows pregunta por el firewall, permita **Redes privadas**.
3. Los demás abren esa dirección en el navegador (misma red de la oficina o la VPN) y entran con su usuario.

- El anfitrión entra sin contraseña desde su propio PC. Con **👥** ve quién está conectado y crea o borra usuarios
  (también `python iniciar.py --usuario "Ana"`). Cambiar de proyecto solo lo puede hacer el anfitrión.
- El **Registro** guarda quién hizo cada cambio (columna «Quién», también en el CSV). Cuando otra persona edita, a
  los demás les aparece un aviso y la vista se actualiza sola.
- Los MdC no salen del PC del anfitrión, que debe quedar encendido con la ventana abierta mientras el equipo trabaja.
- Contraseñas con PBKDF2 en `workspace/usuarios.json` (no va a git); la sesión dura 14 días; 5 intentos fallidos
  bloquean esa IP por 5 minutos. La conexión es HTTP sin cifrar: úselo solo en la red de la oficina o por VPN,
  nunca abierto a internet.

## 2. Preparar el espacio de trabajo

Abra la app y vaya a la vista **Archivos** (si el espacio está vacío, la app abre ahí sola). Arrastre o elija los xlsx:
los 6 MdC, el Anexo 7 y, si quiere, libros de apoyo (.xlsm). Usted decide qué sube.

- Los archivos quedan en `workspace/originales/`, **solo en su equipo**: esa carpeta está fuera de git.
- Al subir un MdC de un escenario que ya existe (o un Anexo nuevo), el anterior se mueve a `originales/_retirados/AAAAMMDD_hhmmss/`. **Nunca se borra nada.** Lo mismo con el botón *Retirar*.
- Si cambian los MdC, la app los reindexa sola (los que ya conocía salen del caché al instante).
- La tarjeta «Libro de 6 MdC + Anexo» muestra qué escenario falta.

También puede copiarlos a mano en `workspace/originales/` y reiniciar. La app reconoce cada escenario por el nombre del archivo:

| Archivo contiene     | Código | Escenario                         |
|----------------------|--------|-----------------------------------|
| `Independiente`      | IND    | Independiente (maestro)           |
| `Independiente_1`    | IND_1  | Independiente Ver1.0 (histórico)  |
| `Bloques`            | BLQ    | Bloques M01·M02·M03               |
| `EndUserCanales`     | B12    | End User + Canales                |
| `EnduserInfra`       | B13    | End User + Infra                  |
| `CanalesInfra`       | B23    | Canales + Infra                   |
| `Integra`            | T123   | Integral                          |

Para cambiar códigos, nombres o colores, edite `workspace/mdcs.json` y reinicie la app.
Los archivos que no son MdC (por ejemplo, la plantilla del Anexo 7) se ignoran.

## 3. Abrir

- **Windows:** doble clic en `iniciar.bat`. La primera vez crea su propio entorno (`.venv`) con Python 3.13–3.10 si lo
  encuentra (Python 3.14+ todavía no trae `lxml` listo para instalar) e instala las dependencias.
- **Mac/Linux:** `./iniciar.sh`.
- También con `python iniciar.py`.

Se abre el navegador en http://127.0.0.1:8765. Si ese puerto ya lo usa otra copia de MdC Studio, avisa cuál (su
carpeta de trabajo) y se abre en el siguiente puerto libre; si es la misma carpeta, solo abre el navegador.

La primera vez lee los MdC en paralelo (≈ 35 s con los 6 MdC Ver2.0; antes ≈ 95 s) y después, en segundo plano, arma
los grafos de «¿Qué depende de esta celda?» (≈ 50 s más, sin frenar la app). Las siguientes veces usa el caché
(`workspace/.cache`, también guarda la comparación entre MdC) y queda lista en menos de 1 s. `MDC_WORKERS=N` fija
cuántos procesos usar (`1` = de a uno, para equipos con poca RAM: cada grafo usa ≈ 1 GB).

## 4. Cómo se trabaja

**Barra de MdC**
- **Ver**: elige qué MdC se muestra en la grilla.
- **Editar en**: los MdC que reciben las ediciones de la barra ƒx, del pegado y de Supr. Botones *Todos* y *Solo el que veo*.
- **Editar en · Anexo 7** (si el proyecto tiene Anexo): la misma edición pasa **al instante** al Anexo del proyecto.
  - Aplica en la hoja del bloque de cada MdC marcado: 02_Servicios (Indep), 03_Bloques, 04_Combinaciones (EU+Can, EU+Inf, Can+Inf) y 05_Integral; solo columnas H:P (Fee A1, deflactores y fees A2..A5), misma fila.
  - Un número va tal cual y rehace los fees siguientes de la fila como el Anexo: J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O).
  - Una fórmula no se puede copiar al Anexo: pasa con su valor cuando ese MdC termina de recalcular.
  - No se pisan las celdas que en el Anexo son fórmulas (p. ej. la columna G).
  - Ctrl+Z / Ctrl+Y deshacen o rehacen también el Anexo. Antes de cada escritura queda una copia en `originales/_retirados/<fecha>/`.
  - Si el MdC ya tenía ese valor (se editó antes sin «Anexo»), basta con volver a escribirlo con «Anexo» marcado.

**Grilla**
- Las pestañas son las mismas hojas del MdC. El número ámbar es la cantidad de celdas que difieren entre MdC; ✎ marca las celdas editadas.
- Colores de celda:
  - Ámbar: la celda difiere entre MdC. Al pasar el mouse se ven los valores de cada MdC.
  - Verde: celda editada.
  - Texto azul: constante (input). Texto negro: fórmula.
  - ⟳: fórmula editada que aún no se recalcula.
- *Solo filas con diferencias* filtra la hoja. ◀ ▶ (o F8 / Shift+F8) saltan de una diferencia a la siguiente.
- Teclado como en Excel:
  - Flechas, Enter, Tab, F2 y Supr.
  - Ctrl+C / Ctrl+V como en Excel, en todos los MdC del ámbito «Editar en»:
    - copiado dentro de la app, las fórmulas ajustan sus referencias relativas a la celda destino;
    - desde Excel u otra app, entiende el formato español (`1.234,56`, `25%`, `S/ 2.500`, `(1.000)` = −1.000) y celdas con saltos;
    - si se selecciona un rango mayor, el bloque se repite para llenarlo (una celda copiada → todo el rango).
  - Ctrl+X corta: al pegar, el contenido se mueve (las fórmulas movidas conservan sus referencias) y el origen
    queda vacío, todo en una sola edición. Funciona también entre hojas. Ojo: a diferencia de Excel, las fórmulas
    que leían las celdas cortadas **no** se redirigen al nuevo lugar (el modelo lee por posición); si alguna las lee,
    la app avisa y pide confirmar. Esc quita el marco de copiado/cortado.
  - Pegado especial (Ctrl+Alt+V o clic derecho): *todo* o *solo valores*; operación con el destino
    (sumar, restar, multiplicar, dividir: p. ej. copiar `1,05` y multiplicar sueldos); *saltar blancos*; *transponer*.
    Con operación, una fórmula queda `=(fórmula)*1,05`, el texto no cambia y la celda vacía cuenta como 0.
    Ctrl+Shift+V pega solo valores directo.
  - Clic derecho en la grilla: cortar, copiar, pegar, pegado especial, operar, rellenar, seleccionar todo, vaciar, deshacer.
  - **Muchas celdas a la vez**:
    - Seleccionar: arrastrar o Shift+clic (un rango); **Ctrl+clic** o Ctrl+arrastrar agrega otra zona; clic en la
      letra de una columna o el número de una fila la elige entera (arrastrar = varias; Ctrl y Shift igual);
      **Ctrl+A** o clic en la esquina = toda la hoja; Esc vuelve a una celda.
    - La celda activa es donde empezó la selección (como Excel): la muestran la dirección, ƒx y el inspector.
    - Junto a ƒx se ven las celdas elegidas, el recuento, la suma y el promedio (del MdC que se ve).
    - Escribir y **Enter** (o Ctrl+Enter) pone lo mismo en toda la selección, también en varias zonas; una fórmula
      se ajusta a cada celda desde la activa (escribir `=H8+1` en R8:R10 deja `=H9+1` en R9…).
    - **Ctrl+D / Ctrl+R** rellenan hacia abajo / a la derecha desde la primera fila / columna de cada zona (con una
      sola fila, desde la de arriba). Cada MdC del ámbito se rellena desde **su propia** celda.
    - Clic derecho → **Operar sobre la selección**: subir/bajar %, multiplicar, dividir, sumar, restar o poner un
      valor. Por defecto salta las celdas vacías; en una fórmula queda `=(fórmula)*1,05`; resultado con 15 cifras
      como Excel. Se recuerda la última operación.
    - Supr vacía todas las zonas; copiar y cortar piden una sola zona; pegar una celda copiada llena todas las zonas.
    - Tras editar, la selección se mantiene (se puede encadenar otra operación). Ctrl+Z deshace todo junto.
  - Ctrl+Z deshace la última edición de la sesión (hasta 100); el Registro guarda todas. Ctrl+Y (o Ctrl+Shift+Z)
    la rehace; una edición nueva borra lo que se podía rehacer, como en Excel.
  - Editar algo de lo que no depende ninguna fórmula ni nombre definido (comentarios, etiquetas, notas) no dispara
    el recálculo: queda al día al instante. Lo que sí afecta al cálculo se recalcula en segundo plano (~2 min por MdC
    con LibreOffice); se puede seguir editando y los cambios seguidos se agrupan en un solo recálculo.
  - Barra de recálculo (bajo la cabecera): «Recalcula en N s» mientras espera por si sigue editando; luego el
    porcentaje, MdC listos/total, tiempo restante y el estado de cada MdC (⟳ calculando, ⇣ leyendo valores, ✓ listo).
    El tiempo se estima con lo que tardó cada MdC la última vez (la app lo aprende). «✕ Cancelar» lo detiene: las
    ediciones se mantienen y los valores quedan con ⟳.
  - Optimizaciones: LibreOffice recalcula varios MdC a la vez según los núcleos del PC (hasta 6); con Excel, dos
    instancias y cada libro se calcula una sola vez (antes calculaba al abrir y otra vez con CalculateFull). Si se
    edita algo más mientras un recálculo con LibreOffice va por menos de la mitad, se cancela y se recalcula todo junto.
  - Ctrl+` muestra las fórmulas.
  - Ancho de columnas como en Excel, en la grilla y en el panel derecho (Anexo, otro MdC, Dimensionado): arrastrar el
    borde derecho de la letra de la columna; doble clic en ese borde la ajusta al contenido visible; doble clic en la
    esquina superior izquierda vuelve a los anchos del archivo. Se recuerda por hoja en este navegador; no cambia el xlsx.

**Inspector (derecha)**
- Muestra la celda en cada MdC, agrupada por variante. Por ejemplo: «IND_1, IND, B23 = 0,2 · BLQ, B12 = 0».
- Enter en una fila edita **solo** ese MdC.
- ⇉ copia ese contenido a todos los MdC del ámbito.
- ↺ restaura el original de ese MdC.

**Fórmulas**: se escriben como las guarda Excel internamente, en inglés y con coma: `=SUM(A1:A3)`, `=IF(A1>0,1,0)`.
Los números se pueden escribir `0,15`, `15%` o `1.234,5`.

## 5. Registro de cambios

- El botón **Registro** (arriba) lista cada cambio: fecha, descripción, celdas (con enlace a la grilla), antes → después
  y en qué MdC. Cada cambio se puede deshacer y el registro se exporta a CSV.
- (El antiguo «Panel» —indicadores, hallazgos, mapa de tarifas, matriz de similitud— se retiró: el Simulador muestra
  los precios por MdC y la grilla marca las diferencias.)

## 6. Simulador (margen y palancas)

Pestaña **Simulador**: probar «qué pasa si…» sin tocar el proyecto.

- **Margen** global (campo, ±0,5 o barra) o **por línea de servicio** (LS1..LS10): simulación **exacta e instantánea**.
  El precio de cada LS es `coste / (1 − margen − impuestos)`, así que todo se multiplica por `(1 − m₀ − t)/(1 − m₁ − t)`
  (verificado: desviación ≤ 1e-12). «Aplicar al registro» escribe `DASHBOARD!D6` = margen, `C9 = =D6` y
  `C10:C18 = =$C$9` (o `=$D$6` si LS1 tiene margen propio) en los MdC de «Editar en».
- **Palancas** (cada una muestra su valor de hoy en cada MdC):
  - **IPC** por año: `PARAMETERS!L229:Q229` (vacío = no cambia ese año).
  - **Tasas por banda** ± %: `INDRA RATES`, columna E desde la fila 40 (cada perfil toma la de su banda).
  - **Sueldos** ± %: Dimensionamiento columna I (filas 3-79), todas las LS o solo las marcadas. Los sueldos con
    fórmula quedan `=(fórmula)*1,05`, salvo los que leen otro sueldo (ya suben con él).
  - **FTE** ± %: Dimensionamiento F, H y la curva mensual S:CC. En el Integral, las mismas columnas según su estructura
    medida (ver «Estructura del Integral», sección 8); si en una fila no se puede comprobar, la palanca no se aplica y lo dice.
  - **Horas para la tasa** (`CALCULA_TASA3!AE15`, re-enlaza las horas fijas a `$AE$15`), **horas/año del MdC**,
    **tipo de cambio**, **interruptor de IA**, Security año 5. Se agregan palancas de una celda en
    `workspace/parametros.json` (`[{"id", "label", "sheet", "cells": ["C12"]}]`).
  - **▶ Simular**: recalcula con Excel (o LibreOffice) una copia de cada MdC de «Editar en» con sus ediciones y las
    palancas (≈ 25 s - 4 min por MdC, dos a la vez). El proyecto no cambia. Los resultados de abajo pasan a mostrar
    actual → simulado con las palancas, y el margen se sigue moviendo al instante encima.
    Verificado: un escenario neutro reproduce el precio actual exacto (razón 1,000000000 en las 10 LS y las 35 líneas).
  - **Aplicar al registro**: escribe las palancas en los MdC de «Editar en» (una entrada del Registro, reversible).
- **Qué muestra**: precio total actual → simulado por escenario; resumen por LS (como la hoja «Resumen»), en SOL y EUR;
  Anexo 7 por modalidad (Fee A1…A5 y deflactores; los que cambian con las palancas en ámbar); precio por año; tasa por LS.

## 7. Guardar y recalcular

- **Guardar versión** escribe una copia de **cada** MdC en `workspace/salida/AAAAMMDD_hhmmss/` con los cambios del registro, más `registro_cambios.csv`, y (casilla, marcada por defecto) **la baja por el navegador** en un `.zip` (armado al vuelo, sin ocupar disco; los MdC van sin recalcular: Excel lo hace al abrirlos. Para archivos ya recalculados, «Descargar»).
  - En el cuadro se puede cambiar el **nombre de cada MdC** dentro del zip y el **del zip** (vacío = `MdC_version_AAAAMMDD_hhmmss.zip`).
  - Los originales nunca se modifican.
  - Se edita directamente el XML de la hoja, así que se conservan gráficos, comentarios, vínculos externos, tablas dinámicas y formatos.
  - Al abrir en Excel, el libro se recalcula completo.
- **⬇ Descargar** baja los archivos que elija (cada MdC y el Anexo del proyecto), con las ediciones ya escritas.
  - Cada uno es el mismo libro que se subió, con el mismo nombre y formato (hojas, estilos, gráficos, vínculos, macros): solo cambian las celdas editadas. Excel recalcula al abrirlo.
  - Uno solo se descarga tal cual; varios, juntos en un `.zip`. Muestra cuántas celdas tiene editadas cada uno; por defecto marca todos (la salida es el juego completo: los que no cambiaron salen iguales a su entrada).
  - Se puede cambiar el **nombre de cada archivo** y el **del .zip**.
- **Control de salida** (arriba del cuadro «Descargar»; `app/control.py`, ruta `GET /api/control`). Solo lee, y separa lo que dejó la app de lo que ya venía en la entrada:
  - ⛔ **Bloqueo**: MdC con ediciones y sin recalcular; un error de Excel (`#REF!`, `#VALUE!`…) que el original no tenía; un total que cuadraba en el original y ya no cuadra. Los totales son `PRICING!H27 = Σ H16:H25` y cada LS = la suma de sus 5 años en INCOMES DETAIL (se verificó que en los 6 MdC reales cuadran al céntimo).
  - ▲ **Advertencia**: una fórmula del original que pasó a valor fijo o quedó vacía; una fórmula editada que lee un archivo roto o de otra versión; el Anexo distinto de su MdC (o un bloque que no se pudo leer).
  - ℹ **Información** (plegada): errores y vínculos que ya venían en la entrada, celdas manuales del Anexo, proyecto sin Anexo. No es un problema de salida.
  - Estado: «✓ Salida validada», «▲ N advertencias por revisar» o «⛔ No validada». Cada celda señalada es un enlace a la grilla.
  - Al abrir el cuadro se ve el estado de ahora. Al descargar, el control se repite con los valores ya recalculados y queda en `controles_salida.json` del proyecto (últimos 30). Si no salió validado, el archivo igual baja, pero el cuadro queda abierto con lo que hay que revisar.
  - **Reporte** (libro aparte `Control_de_salida_<fecha>.xlsx`, hojas Resumen, Hallazgos y Celdas): cuando el control no sale validado, va **dentro del .zip** si se descargan varios, o **baja aparte** si es uno solo. Los MdC no ganan ninguna hoja: quedan con la estructura de la entrada. «⬇ Reporte» lo baja en cualquier momento.
  - **Lo causó**: para un error nuevo se sigue la cadena de errores hasta el primero y se buscan las ediciones en lo que ese primero lee; para un total que no cuadra, una edición que cambió una **fórmula** en lo que suma (cambiar datos no descuadra una suma).
  - **Corregir desde el aviso** (cada botón pregunta antes y queda en el Registro, que se puede deshacer):
    - fórmula pasada a valor o borrada: **Reponer fórmulas** (como en el original) o **Es a propósito** (no se cambia nada; deja de avisar mientras la celda siga igual; «Volver a avisar» quita la marca; se guarda en `control_aceptados.json`);
    - vínculo nuevo a otra versión: **Apuntar al proyecto** (lo mismo que hace «Traer fórmulas»: lee el MdC de este proyecto). Un vínculo roto no se puede adivinar y se dice;
    - error nuevo o total que no cuadra: **Deshacer esa edición** (vuelve a como venía en el original la celda que lo causó). Después hay que recalcular o descargar para confirmarlo;
    - Anexo distinto de su MdC: **Actualizar Anexo** (con copia de seguridad).
    - Lo que ya venía en la entrada no se corrige desde aquí: no es un problema de la salida.
- **Nombres de salida** (Guardar versión y Descargar): se recuerdan por archivo en este navegador (↺ vuelve a los del proyecto). Se quitan los caracteres que Windows no acepta y se conserva la extensión. Si se cambia el nombre de un MdC, los **vínculos** de los otros archivos de la misma salida que lo leen (los escenarios al Indep, el Integral a Can+Inf) **apuntan al nombre nuevo**; los originales del proyecto no cambian.
- **Recalcular** (requiere LibreOffice) recalcula la última versión guardada y actualiza los valores de la app. Así se ve el efecto en precios sin salir de la app (≈2 min por MdC, 3 en paralelo, corre en segundo plano). Se verificó que LibreOffice reproduce exactamente los precios de Excel en estos MdC.

## 8. El libro: IND maestro y Anexo 7 (v1)

La vista **Libro** corre las herramientas de `herramientas/` (las mismas CLI, importadas)
en segundo plano. Cada una elige su **fuente**: los *Originales* (lo que subió) o una *versión guardada y recalculada*.
Los reportes xlsx quedan en `workspace/salida/<tarea>_<fecha>/` y se descargan desde la vista.

**Actualizar todo** (arriba en la vista Libro): un botón para el ciclo completo. Guarda el registro como versión,
recalcula los 6 MdC con LibreOffice (cada uno rehace su PRICING y su hoja de servicio) y arma el Anexo 7: 02 ← IND,
03 ← BLQ, 04 ← B12 + B13 + B23, 05 ← T123. Verifica y muestra, por bloque, cuántas líneas cambiaron y la variación del
Fee A1 respecto del Anexo base. Si el registro ya está en la última versión recalculada (y no se subieron archivos
después), la reutiliza. Sin cambios en el registro usa los archivos subidos tal cual (≈ 30 s).

**Libro** (paso 1 del flujo: editar el IND y replicar MdC por MdC)
1. *¿Está consistente el libro?*: parámetros comunes (margen, horas, IPC, IA), filas donde 1 MdC se aparta de los otros 5,
   atípicos del motor y vínculos rotos o a otra versión. Cada celda tiene enlace a la grilla con ese MdC activo.
2. *¿Qué se mueve si edito el IND?*: vínculos externos resueltos por nombre de archivo, con su efecto en precios
   (sí / no / revisar). Dice qué MdC siguen al IND por vínculo y cuáles hay que propagar.
3. *Propagar cambios de un MdC a los otros 5*: el **origen** es el IND (maestro) por defecto, pero se puede elegir
   otro, para cuando el cambio se hizo primero en otro MdC (p. ej. sueldos en T123). Cada origen tiene su línea base.
   - **a. Línea base**: cómo estaba el origen antes de editarlo. Al subir uno nuevo en *Archivos*, el anterior queda en
     *retirados* y se puede elegir como base.
   - **b. Revisar**: cada celda que cambió en el IND se clasifica por destino: *se propaga* (el destino estaba igual al IND),
     *conflicto* (valor propio del escenario), *ya estaba igual*, *sin calce* (no es la misma fila o columna que en
     el origen; ver «Regla de propagación» abajo), *sin hoja en el destino* o *Integral: columna sin calce* (fuera de alcance).
   - **c. Registrar**: las celdas *se propaga* pasan al **Registro** (una entrada por MdC y hoja, reversibles).
     Los conflictos (valor propio del escenario) no se tocan, salvo los que marque: esos toman el valor del origen.
     Luego **Actualizar todo**.
   - T123: se propaga todo lo que calza con el Indep según la estructura medida (abajo); perfil, FTE y sueldos (hasta
     L) siempre. Lo que no calza queda como «Integral: columna sin calce con el Indep (manual)».

**Regla de propagación** (`herramientas/propagacion.py`, la misma para el Registro y la línea base): antes de escribir
una celda en un destino se comprueba que **la fila y la columna sean las mismas** que en el origen, con los textos y la
forma de las fórmulas de los originales (los números no cuentan: cambian entre escenarios).
- Una fila con rótulos se identifica por sus rótulos; si en el destino está corrida (fila insertada, tabla movida
  hasta 6 posiciones) o los rótulos no coinciden, la celda queda **sin calce** y no se escribe.
- Una fila sin textos ni fórmulas (solo números) se decide por sus vecinas: si las de arriba y abajo calzan, calza; si
  no, queda sin calce. También queda sin calce si en el destino esa fila está vacía y en el origen no.
- Un bloque de fórmulas que en el destino se movió de lugar con el rótulo de la fila quieto (PARAMETERS 223-227 en las
  combinaciones) también queda sin calce.
- Recién después se mira el valor: *se propaga* si el destino tenía el valor del origen (el original o uno intermedio
  del Registro), *ya estaba igual*, o *conflicto* si es un valor propio del escenario. Dos números que solo difieren
  en el último decimal de la máquina cuentan como iguales.
- Cada celda sin calce sale con su motivo («la fila está corrida -1 en el destino», …) en la vista previa y en el
  resultado. Medido en la Ronda 3: de unas 420.000 celdas en sincronía por MdC bloquea entre 1 y 86, todas en sitios
  donde la estructura de verdad difiere.

**Estructura del Integral** (`herramientas/estructura_integral.py`, `app/estructura.py`): el Dimensionamiento del
Integral puede venir corrido respecto del Indep (en rondas viejas, M:V corrido 4 columnas a la izquierda y la curva 4 a la
derecha). La app ya no usa una lista fija de filas: mide, fila por fila y por tramo (M:V, W:CC, CD en adelante), con qué
corrimiento calza la forma de cada celda (fórmula en referencias relativas, número, texto) con la del Indep, sobre los
archivos tal como se subieron. Con eso trabajan la palanca FTE, la propagación (Libro y paquetes), Traer fórmulas y la
revisión del libro. Si un tramo no calza con ningún corrimiento, o hay dos posibles, queda **sin demostrar** y ahí no se
escribe. La vista Libro muestra el resultado. Con la Ronda 3 corregida (`_penalidades`) el Integral calza entero con el Indep
en la zona de trabajo; la lista fija anterior marcaba 47 filas como corridas y la palanca FTE escribía en columnas
equivocadas (no multiplicaba S:V y sí CD:CG). Pruebas: `tests/test_estructura.py`.

**Sueldos y precio**: la hoja LS traduce el sueldo de Dimensionamiento (columna I) a una banda de tarifa
(`LSn!F`, p. ej. «R3-Analista I · 82,58»). Un cambio de sueldo mueve el precio solo si cruza de banda.

**Aviso de sincronía**: si edita en la grilla una celda (en el IND o en cualquier MdC) que estaba igual en otros MdC
y no los incluyó en «Editar en», la app ofrece «Propagar a …», incluido el IND si el cambio empezó en otro MdC. No se ofrece en hojas del Anexo, Hoja1..3 ni fórmulas con vínculo externo.

**Anexo 7** (paso 2): ver la sección 13.

**Traer fórmulas de otro MdC** (clic derecho en la grilla → *ƒ Traer fórmulas de otro MdC…*): para cuando faltan fórmulas
o alguien dejó valores encima, sin copiar desde Excel.
- Se elige de dónde (el Indep por defecto; también los archivos «para comparar» y los retirados), el rango y en qué MdC.
  La vista previa muestra cada celda antes y después, con el valor estimado. Nada cambia hasta confirmar; Ctrl+Z lo deshace.
- **Al pegar valores** («S/ 126.841,66»), si todos calzan con fórmulas de un MdC, la app dice de cuál son y ofrece traer
  las fórmulas. Los libros «para comparar» entran en esa búsqueda después de abrirlos una vez.
- En *Comparar*, cada bloque tiene «Traer las fórmulas de este bloque…».
- **Vínculos externos**: `[22]` es un archivo distinto en cada MdC. La app traduce cada uno por el archivo al que apunta:
  una versión vieja de un MdC pasa a su archivo actual del proyecto; si apunta al propio destino queda sin vínculo; si el
  destino no tiene el vínculo, se agrega al guardar. Lo mismo al escribir una fórmula con vínculo en varios MdC a la vez.
  Si la fórmula ya es la misma, no se toca (no se corta el vínculo al Indep).
- No se trae, y se dice por qué: vínculo roto, `#REF!`, hoja o nombre definido que el destino no tiene, fórmulas
  matriciales y las columnas corridas del Dimensionamiento del Integral. Los datos fijos del rango tampoco.

## 9. Proyecto y archivos (pantalla previa) · Comparar

**📁 Proyecto** (se abre al iniciar; se puede desactivar con «Mostrar al iniciar»):
- **Proyectos**: cada proyecto es una carpeta con sus MdC, registro, versiones y Anexos. El actual es la carpeta del
  workspace (`principal`); los nuevos van en `workspace/proyectos/<id>/`. Clic en un proyecto lo abre (no se puede
  cambiar mientras se lee, recalcula o corre una tarea).
- **Archivero**: un cajón por hoja del Anexo (02 Servicios · 03 Bloques · 04 Combinaciones · 05 Integral), el Anexo 7,
  los escenarios nuevos, «⇄ Para comparar» y los retirados. Cada ficha muestra tamaño, fecha, cambios del registro y origen.
- **✨ Crear → Nuevo MdC**: copia exacta o «desde cero» (FTE, curva y cantidades en 0; sueldos, precios y fórmulas
  intactos; los gráficos se conservan). Con rol del Anexo libre o como escenario nuevo `N_…`. «Desde cero» queda con los
  precios del base hasta recalcular (Excel al abrirlo, o Guardar versión + Recalcular).
- **✨ Crear → Nuevo proyecto**: carpeta vacía; se suben sus archivos en *Archivos*.

**Reconocimiento de archivos**: el escenario se reconoce por el nombre sin tildes ni símbolos, así que
`Combinación_EndUser+Canales`, `Combinacio_n_EndUserCanales` o `CombinaciónEnduser+Infra` funcionan igual.
El Anexo 7 se reconoce como Anexo y el Dimensionado de Mesa (.xlsm) como Dimensionado.

**Solo para comparar** (casilla en *Archivos*): para un Independiente anterior u otra versión. Va a
`originales/_comparar/`: no reemplaza al actual ni entra al libro. El Independiente anterior es opcional.
Sin la casilla, si el archivo es (por el nombre) del mismo escenario que uno del libro, la app pregunta antes de subir:
**Subir solo para comparar** (el actual no cambia), **Reemplazar el actual** (pasa a Retirados) o Cancelar.

**Comparar**:
- *Dos versiones de un MdC*: celdas distintas por tema (sueldos, FTE, curva, costos, parámetros…), Fee A1 por línea
  del Anexo y total del contrato. Los vínculos se comparan por nombre de archivo y se ignoran diferencias de escritura
  entre Excel y LibreOffice.
  - Compara también el **valor guardado** de cada celda: aparecen las que dan otro resultado con la misma fórmula, y se
    separan las que solo cambian la fórmula pero dan la misma cifra (ocultas por defecto: «Solo cambios de valor»).
  - El detalle va **por bloques** (filas seguidas de una hoja con diferencias), cada uno con el concepto de la fila y
    el Δ máx; abierto, es una grilla como en Excel con A tachado, B y Δ %. La fórmula de A y B, al pasar el mouse.
    «Ver como lista con fórmulas» muestra la tabla celda a celda con valores y fórmulas.
- *Archivos para comparar* (en la misma tarjeta): «+ Añadir archivo» o arrastrar sobre la tarjeta los sube a
  `originales/_comparar/` y el recién añadido queda elegido como B. Por archivo: «Usar como B», «Quitar» (pasa a
  Retirados) y «Eliminar» (para siempre). Nunca tocan los MdC del libro.
- *Dimensionado de Mesa contra el MdC*: FTE por año del Dimensionado («Calculo BAU», «Resumen») frente a las filas de
  Mesa de Ayuda y Mesa Móvil del Dimensionamiento (promedio de la curva mensual), con la equivalencia L1 Agent ↔
  Analista nivel 1.

**Comparativa** (dos rondas completas, p. ej. Ronda 2 contra Ronda 3):
- Por cada lado se sube el .zip o la carpeta, se elige una ronda guardada o se usan los MdC del proyecto, y se le pone su
  número. La app reconoce cada MdC por su nombre; se puede corregir qué MdC es cada archivo y cuál se usa. Las carpetas
  `OLD` no se usan, y si hay dos archivos del mismo MdC (Mg20 y Mg26) el otro queda de referencia.
- **Qué se editó** va primero: servicios (hojas 02 a 05 y líneas de PRICING), perfiles (Dimensionamiento) e ítems (Costos
  Relacionados), cada uno por su nombre, con antes → después y en qué MdC. Distingue agregado, quitado, cambiado (otro nombre,
  nivel o tipo) y editado (cantidad, meses, transición, salario, tarifa, precio o dotación). Las filas se emparejan por lo que
  son, no por su número. ✓ si quedó igual en los MdC que lo llevan o sigue a otra hoja por fórmula; ▲ si falta en alguno, si
  cambió el nombre o nivel sin cambiar salario ni tarifa, si un dato era fórmula y ahora está escrito a mano, o si unos MdC
  usan la fórmula nueva y otros la anterior. Un motivo repetido en 3 o más filas se junta y se puede aclarar de una vez.
- Después, la tabla de fórmulas y coherencia por hoja, y al final, plegados, el precio y los porcentajes.
- **✓** = el cambio se entiende: número que pasó a fórmula, misma corrección en todos los MdC, FTE repartidos entre
  perfiles parecidos, costo que se movió de hoja, precio que sigue a FTE, tasas, costos o margen, o un comentario del equipo.
- **▲** = por revisar: fórmula perdida, error nuevo, cambio que falta en un MdC, columna pegada desde otro MdC, mes 1 distinto
  de la cantidad, cambios de año corridos, número que se aleja mucho, vínculo a una versión vieja o motivo no encontrado.
  Que un valor suba o baje no es alarma.
- Clic en una fila: el porqué, las celdas antes y después, y una nota; si la nota aclara el cambio, el ▲ pasa a ✓.
- *Descargar informe en Excel*: resumen, qué se editó, tabla de ✓ y ▲, precio por línea, tarifas y comentarios del equipo.
- Las rondas se guardan en `<workspace>/rondas/`, aparte de los proyectos; no tocan los MdC. El motor está en
  `app/comparativa.py` y `app/ediciones.py` («Qué se editó»); las rondas y la API, en `app/rondas.py`; el Excel, en `app/rondas_excel.py`.

Pruebas: `python -m unittest tests.test_projects` (desde `herramientas/mdc_studio/`).

## 10. Vista MdC con un segundo libro al lado

- La vista **MdC** (antes «Hojas») muestra un MdC a la izquierda (el elegido en «Ver», editable).
- **◫ Ver otro al lado** abre un panel a la derecha con:
  - otro MdC del proyecto, en solo lectura. Con «Seguir a la izquierda» abre la misma hoja y se desplaza junto;
  - el **Anexo 7**, que se edita igual que en la vista Anexo 7 (misma grilla: rangos, Ctrl+C/V, Ctrl+Z, «Guardar en el
    Anexo»; ver sección 13). Las fórmulas del Anexo se recalculan al abrirlo en Excel o al descargarlo;
  - el Dimensionado o un archivo «para comparar», en solo lectura.
- **Abrir en Excel** abre el archivo en el Excel del equipo donde corre la app. Si edita un MdC en Excel y lo guarda,
  use **⟳ Releer archivos** en *Archivos* para que la app lo vuelva a leer.

**Comparar lado a lado** (`app/lado.py`, `app/static/lado.js`): con otro MdC del proyecto o un archivo «para comparar» a
la derecha, las celdas distintas de la hoja se marcan **en los dos lados**, celda por celda:
- rojo = fórmula o dato distinto; naranja = mismo contenido y otro valor; azul = solo a la izquierda; morado = solo a la
  derecha. La marca va encima de los colores de Excel. Se activa con «≠ Comparar» (queda recordado).
- **En vivo**: la izquierda cuenta con las ediciones de la app; al editar, deshacer, recalcular, cambiar de hoja o de MdC
  se vuelve a comparar (unos 0,1 s por hoja). Un valor que espera el recálculo (⟳) no se compara hasta tenerlo.
- Mientras compara, las dos grillas quedan **a la par**: mismo alto, la derecha con los anchos de columna de la izquierda
  y desplazamiento conjunto en los dos sentidos (la fila N junto a la fila N). La barra de la comparación va a todo el
  ancho, con la celda elegida del otro lado (contenido y valor); el panel derecho oculta su barra ƒx y sus notas.
- **◀ ▶** de arriba (o F8 / Mayús+F8) recorren estas diferencias y las marcan en los dos lados; un clic en un tipo
  («267 valor») hace que recorran solo ese tipo. **⇐ Traer a …** copia lo seleccionado tal como está a la derecha (abre
  «Traer fórmulas», con vista previa).
- Los vínculos se comparan por el MdC al que apuntan, no por su número [n]; un vínculo al libro del otro lado cuenta como
  referencia local (en EU+Can `=[Indep]LS1!G246` es la misma celda que `=LS1!G246` en el Indep).
- Con un archivo a la derecha, la hoja sigue a la de la izquierda.
- Desde *Comparar*: **◫ Ver lado a lado** junto a «Comparar» (A y B; el que es del proyecto va a la izquierda) y en cada
  bloque del resultado, que abre directo esa zona.

## 11. Colores y comentarios

- La grilla muestra los **colores del Excel** (relleno, color de letra y negrita, incluidos los colores de tema con su
  tinte) y los **comentarios de Excel** (triángulo rojo; también los encadenados, sin el aviso en inglés). Casilla
  «Colores de Excel» para ocultarlos.
- **Formato condicional de Excel** (verde si cuadra, rojo si no, gris si es cero…): la app evalúa las reglas de cada hoja
  con los valores vigentes del MdC que se ve (con ediciones y recálculos) y pinta como Excel (p. ej. verde fuerte `00B050`
  vs verde claro `C6EFCE`). El inspector indica «por formato condicional» cuando el color sale de una regla. Soporta
  comparaciones de celda, fórmulas (con nombres definidos), duplicados, texto y escalas de color; las barras de datos no
  se dibujan. También en el panel derecho (Anexo, Dimensionado), con los valores guardados del archivo.
- **Colores y comentarios propios**: en el inspector, sección «Color y comentario», para la celda o la selección, en el MdC
  que se ve o en todo el ámbito «Editar en». Triángulo azul = comentario propio. En el panel derecho también (incluido el Anexo).
- Se guardan en el proyecto (`notas.json`), no modifican los xlsx, y se exportan con «Exportar notas (CSV)».

## 12. Lo ligado: editar y ver cambiar todo

- **Recalcular al editar** (casilla abajo; requiere LibreOffice): unos segundos después de su último cambio, la app
  guarda una versión y recalcula **solo los MdC con cambios** (≈ 1-2 min por MdC, en segundo plano). Los demás conservan
  sus valores válidos, así el Anexo y «Actualizar todo» reutilizan ese recálculo. Al terminar, la ventana **«Qué cambió al
  recalcular»** muestra las celdas con otro valor por hoja, el precio total y cada línea del Anexo con su Fee A1 antes y
  después.
- **Margen en vivo**: si edita el margen (`DASHBOARD!D6` o `C9:C18`), los precios de ese MdC (PRICING, DASHBOARD,
  INCOMES DETAIL y las líneas del Anexo dentro del MdC) cambian **al instante** con el factor exacto
  (1 − m₀ − t)/(1 − m₁ − t) por línea de servicio; se ven en cursiva con «≈» hasta que el recálculo los confirma.
  Verificado: 1.241 celdas simuladas = recálculo real (diferencia ≤ 4e-15).
- **¿Qué depende de esta celda?** (inspector, sección «Lo ligado»): las celdas que la usan por fórmulas, por hoja, y si
  llega a las líneas del Anexo o al precio total. Al editar, las celdas ligadas de la hoja se marcan con borde violeta ⟳
  hasta que termina el recálculo. Es por fórmulas: puede incluir celdas que no cambian de valor (lo exacto lo da la
  ventana «Qué cambió»). No sigue INDIRECT/OFFSET ni vínculos a otros libros.
- La tasa de un perfil sale de su sueldo (banda de `LSn!F`): un cambio de sueldo o de tasa sigue el mismo camino.
- Para llevar el cambio a los otros MdC: el aviso de sincronía («Propagar a …») o la vista Libro (propagación).

## 13. Anexo del proyecto, vivo por bloque

- La vista **Anexo 7** es el Anexo del proyecto (el que subió en Archivos) trabajado como la grilla de los MdC:
  pestañas de hojas abajo, barra de fórmulas, selección de rangos (clic y arrastrar, Shift+flechas), flechas, Enter,
  Tab, F2, Supr, Ctrl+C / Ctrl+V (también desde Excel, formato español; un bloque se repite para llenar el rango),
  Ctrl+Z / Ctrl+Y, Ctrl+` (fórmulas), colores y comentarios de Excel, colores y comentarios propios.
- A la derecha, el **inspector**: contenido y valor de la celda y, si es de una línea de precios, el MdC del que sale
  (02 ← Indep, 03 ← Bloques, 04 ← EU+Can 8-17, EU+Inf 18-48, Can+Inf 49-77, 05 ← Integral), su valor en el MdC
  (igual o distinto al Anexo) y «Ver en el MdC».
- Arriba, un chip por bloque: *al día*, *N por actualizar* (con **Actualizar**) o *sin recalcular*; clic lleva al bloque.
  **Actualizar** escribe en el mismo archivo **solo los bloques que cambiaron** (H:P; con el Indep, también la dotación y
  las fórmulas de la columna G), con copia del anterior en `originales/_retirados/`.
- **Mantener al día solo**: al cambiar el margen de un MdC, su bloque se actualiza al instante (precio exacto); con otros
  cambios (sueldos, FTE…), al terminar el recálculo de ese MdC.
- Probado: margen de Can+Inf a 24 % → cambian solo las filas 49-77 de 04_Combinaciones; un sueldo de Can+Inf → al
  terminar el recálculo cambian solo sus 4 líneas afectadas.

**Editar el Anexo a mano** (en la misma vista, o en el panel derecho de la vista MdC):
- Lo escrito queda en verde y en `anexo_ediciones.json` hasta escribirse en el Anexo del proyecto con **Guardar en el
  Anexo**, o solo antes de actualizar bloques, de pasarle una edición de un MdC («Editar en: Anexo») o de descargar.
  Antes queda una copia en `_retirados/`.
- Si cambia el Fee A1 o un deflactor (H, I, K, M, O) de una línea de precios, la app rehace los fees siguientes
  (J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O)); en el Anexo son valores y no se recalculan solos.
- Lo escrito queda **fijado a mano** (borde morado): la actualización por bloque no lo pisa y, si fijó un deflactor,
  rehace los fees siguientes con su deflactor sobre el precio nuevo del MdC. **Liberar** (en el chip del bloque) hace que
  vuelvan a salir del MdC.
- Probado: deflactor A3 de RFP-36 (Can+Inf) a 5 % → L/N/P rehechos; margen de Can+Inf a 26 % y actualizar el bloque →
  K50 se mantuvo y L/N/P se rehicieron sobre el nuevo Fee A1 (diferencia < 1e-6); Liberar → el bloque vuelve al MdC.

**Recalcular sin LibreOffice (Windows)**: si hay Microsoft Excel y `pywin32` (se instala con `requirements.txt`), la app
recalcula con Excel en segundo plano (oculto, de a un MdC). LibreOffice sigue siendo la opción preferida si está instalado.

## 14. Notas del modelo

- El **margen** que usan los precios es `DASHBOARD!C9:C18` (una celda por LS: LS1 = C9 … LS10 = C18).
  - En los MdC originales, `DASHBOARD!D6` («Insert Margin here») no alimenta los precios.
  - El MdC Mg25 lo conectó (`C9 = =D6`), y el simulador usa esa misma convención.
- Las celdas con fórmula matricial ({=...}) no se pueden editar desde la app; edítelas en Excel.
- Si cambia un xlsx (vista *Archivos* o a mano en `originales` + reiniciar), se reindexa solo ese archivo.
  El registro de cambios se mantiene y se aplica por dirección de celda, así que revíselo si cambió la estructura del archivo.
- En pantalla cada MdC se muestra con el nombre corto de su servicio: **Indep** (IND, maestro), **Bloques** (BLQ), **EU+Can** (B12), **EU+Inf** (B13), **Can+Inf** (B23) e **Integral** (T123). Los códigos internos no cambian (los usan las herramientas, el registro y los nombres de archivo). Se cambian en `ALIAS` de `static/app.js` y `app/libro.py`.
- **Recálculo con Excel y vínculos externos.** Los MdC guardan la carpeta donde se guardaron por última vez (a veces la de otra persona). Con esa marca, Excel redirigía los vínculos relativos a esa carpeta, perdía sus valores guardados y el recálculo dejaba #REF! en cadena (en el Integral: `PARAMETERS!L229`, unos 3.000 errores hasta PRICING y los bloques del Anexo). Desde el 2026-12-06 la app quita esa marca de la copia que recalcula; los originales no se tocan. Un Integral recalculado antes de esa fecha conviene recalcularlo de nuevo.
- **Deshacer algo ya recalculado** (p. ej. un paquete confirmado): la app deja de usar ese recálculo para ese MdC y vuelve al recálculo anterior que sigue valiendo, o a los valores del original, hasta el próximo recálculo.
- El Independiente se identifica como **IND** (maestro). Los espacios de trabajo que lo tenían como `IND_MG25` se migran solos.

## 15. Cambios automáticos (paquetes)

Vista **⚡ Cambios automáticos**. Reemplaza el ciclo manual de editar el Indep, replicar MdC por MdC, recalcular,
ajustar el margen, actualizar el Anexo y revisar. Se arma una **receta** y la app la aplica sola, de punta a punta.

**La receta** (columna izquierda; cada parte con los MdC a los que aplica):
1. **Propagar desde el Indep**: lo editado en el Indep pasa a los otros MdC **solo donde la celda estaba igual al Indep**.
   - Los valores propios de cada escenario no se tocan: salen como conflicto.
   - No toca las hojas del Anexo dentro del MdC (02-08), fórmulas con vínculo externo ni las celdas del Dimensionamiento del Integral que no calzan con el Indep (estructura medida, sección 8).
   - Tampoco las celdas **sin calce**: fila o columna que en el destino no es la misma que en el Indep (regla de propagación, sección 8). Salen en la vista previa con su motivo.
2. **Palancas**: IPC, tasas por banda, sueldos, FTE, horas para la tasa, horas/año, tipo de cambio, IA y Security año 5 (las mismas del Simulador).
   - Las de % se aplican sobre el valor de cada celda: cada MdC conserva sus diferencias.
   - Ejecutar dos veces la misma receta suma dos veces.
3. **Margen**:
   - *Mantener*.
   - *Fijar*: global o por LS, con la convención D6 → C9 = `=D6` → C10:C18 = `=$C$9`.
   - *Precio objetivo*: «precio de hoy ± x %» (0 = mantener el precio) o un precio total de 5 años por MdC.
     - El margen sale exacto de precio = coste / (1 − margen − impuestos), sobre las LS que cotiza cada escenario (EU+Can LS1-2, EU+Inf LS1 y 3-10, Can+Inf LS2-10).
     - Si hay palancas, se calcula después de recalcular, sobre el coste nuevo.
     - Si un MdC tiene márgenes propios por LS, se mueven todos lo mismo.
4. **Al terminar**: actualizar el Anexo 7 (solo los bloques de los MdC tocados) y confirmar con un recálculo final.
   - Se recomienda confirmar: todo queda con valores reales y la descarga sale al instante.

**Plantillas** para empezar:
- Subir sueldos y mantener el precio.
- Bajar el precio un %.
- Un mismo margen en todos.
- Igualar el supuesto de horas.
- Llevar lo editado en el Indep a los demás.

Las recetas se guardan en el proyecto (`paquetes.json`).

**Vista previa** (derecha, al instante, no cambia nada):
- Los pasos, con el tiempo estimado (aprendido de los recálculos anteriores).
- Celdas por MdC.
- Margen y precio de hoy contra el nuevo.
- Conflictos de la propagación.
- Avisos: fórmulas que quedarían como valor fijo, precios fijados a mano en la hoja de servicio que no siguen el margen, MdC que quedarían con otro supuesto de horas.
- Bloqueos: sin Excel ni LibreOffice para las palancas, objetivo fuera de rango, otro recálculo en curso.

**Ejecutar** (en segundo plano, con barra por MdC y ✕ Cancelar):
1. Propagar.
2. Palancas.
3. Margen fijo.
4. Recalcular solo los MdC tocados (más lo que estaba pendiente).
5. Margen por objetivo.
6. Anexo.
7. Confirmar.

Cada paso queda en el Registro como «Paquete «nombre» · …».

**Resultado**:
- Por MdC: margen y precio antes y después, y el objetivo (✓ exacto).
- Anexo por bloque: líneas que cambiaron, Σ Fee A1 antes y después, rango por línea.
- **Control de salida contra la entrada**: cada MdC recalculado y el Anexo se comparan con su archivo de entrada.
  - Celdas con error (#…) en las hojas clave y deflactores negativos o fuera de 0..1: solo se alerta lo que **dejó el paquete**.
  - Lo que ya venía así en la entrada se informa aparte y no es un problema de la salida (los deflactores no se corrigen: decisión comercial).
- Botones:
  - **⬇ Descargar todo**: los 6 MdC (tocados o no) y el Anexo, recalculados con Excel y en el formato de entrada.
  - **📄 Reporte Excel**: resumen, precios por MdC, Anexo por bloque, celdas cambiadas y conflictos.
  - **↺ Deshacer paquete**: revierte todas sus entradas y devuelve el Anexo a la copia de antes del paquete, si nadie lo tocó después. Los MdC se recalculan solos para volver a sus valores.

El historial guarda cada ejecución (`paquetes_historial.json`).

Código: `app/paquete.py` (lógica y rutas `/api/paquete/*`), `static/paquete.js` y `static/paquete.css`.
Pruebas: `python -m pytest tests/test_paquete.py`. Usan libros sintéticos; una de ellas, si hay Excel, hace todo el ciclo con recálculo real: sueldos +10 % y el mismo precio → el precio real queda igual y el margen baja.

## 16. Edición rápida y un solo libro

**⚡ Edición rápida** (cabecera): mientras está encendida, los cambios se guardan al instante y no se recalcula en cada uno.
La barra amarilla dice cuántas celdas y qué MdC esperan el recálculo. «Editar en todos» aplica lo que escriba a los seis;
«Recalcular ahora» hace un recálculo sin salir; «Terminar y recalcular» recalcula una sola vez con todo lo acumulado.

**📚 Un solo libro**: los seis MdC de la ronda en un único `.xlsx`, para editarlos juntos en Excel.

1. *Exportar*: arma `workspace/…/salida/consolidados/Consolidado_RondaX_fecha.xlsx` (1-3 min, unos 50 MB). Una hoja
   «Índice» lleva a cada escenario; las pestañas son `Indep …`, `Bloques …`, `EU+Can …`, `EU+Inf …`, `Can+Inf …` e
   `Integral …`. Lleva las ediciones que ya tenga la app. Excel tarda unos 2 min en abrirlo; después cada edición, 2-3 s.
   **Un MdC a la vez, sin macros**: cada escenario empieza con una pestaña de color `▶ Indep`, `▶ Bloques`… (enlaces a sus
   hojas), y el libro trae vistas personalizadas `0 Todos los MdC`, `1 Indep` … `6 Integral`. En Excel: *Vista › Vistas
   personalizadas › «3 EU+Can» › Mostrar* deja el Índice, las seis `▶` y solo las hojas de EU+Can (sin cambiar zoom,
   cuadrícula ni paneles). Para un clic: clic derecho en «Vistas personalizadas» › *Agregar a la barra de acceso rápido*.
   Si un MdC usa cálculo iterativo (referencias circulares), el consolidado itera entero y lo avisa.
2. *Editar y guardar* en Excel, como `.xlsx`.
3. *Traer los cambios*: muestra celda por celda lo que cambió en cada MdC. Nada se aplica hasta confirmar; al confirmar queda
   **una** entrada en el Registro (Ctrl+Z la deshace entera) y una versión nueva. Con «Recalcular al aplicar», un recálculo
   de los MdC afectados.
4. *Descargar*: cada MdC por separado, con su formato de siempre, o los seis en un solo libro.

Se conserva: fórmulas, valores, estilos, anchos, combinadas, formatos condicionales, validaciones, comentarios, gráficos,
tabla dinámica, configuración de impresión y vínculos externos. Los originales no se tocan.

Límites:
- Vuelven valores y fórmulas. Los cambios de formato, comentarios o gráficos hechos en el consolidado no vuelven.
- Son conflicto y no se aplican: filas o columnas insertadas o eliminadas, fórmulas matriciales y fórmulas que leen otro
  escenario. Si la app también cambió la celda después de exportar, se elige cuál vale («Usar el de Excel»).
- Un cambio en el Indep no pasa solo a los demás dentro del consolidado: entre MdC siguen los vínculos de siempre.
- Se rechaza un libro sin la hoja oculta `_MDC_MAP`, de otra ronda, con pestañas borradas o cuyo original cambió después.
- No viajan (los MdC sí los conservan): propiedades de SharePoint y del documento, panel de complementos y nombres
  definidos que nadie usa. El Anexo no va en el libro.

Código: `app/consolidado.py` (unión a nivel de paquete, sin Excel ni openpyxl), `app/consolidado_importar.py` (vuelta),
`app/consolidado_api.py` y `static/consolidado.js`. Pruebas: `tests/test_consolidado.py`.

## 17. Rendimiento en equipo (varias personas en la misma app)

La app atiende a todos en un solo proceso de Python. Para que el trabajo pesado de uno no trabe a los demás
(`app/procesos.py`):
- **Guardar versión** toma las ediciones al instante y escribe los MdC sin retener el proyecto, varios a la vez en
  procesos aparte: antes, quien editaba mientras otro guardaba esperaba todo el guardado (~14 s con 6 MdC); ahora no
  espera, y guardar tarda ~5 s. Lo editado durante el guardado queda para la próxima versión. Lo mismo vale para el
  guardado que hace el recálculo antes de empezar.
- **Libros abiertos al lado** (archivos para comparar, Dimensionado, Anexo) se leen en otro proceso y quedan en caché en
  `.cache/visor/` (se renueva sola si el archivo cambia; guarda los últimos 30): la segunda vez, también tras reiniciar
  la app, abren al instante. **Comparar** (A contra B) también lee en otro proceso.
- **Recolector de basura**: menos pasadas y los grafos congelados tras la precarga; con los grafos en memoria, abrir
  una hoja nueva tardaba hasta 0,8 s más (Dimensionamiento: 0,78 → 0,03 s).
- Si el equipo no permite procesos aparte, todo corre como antes, en el mismo proceso.
- **Ningún pedido detiene el servidor** (`app/hilos.py`): los endpoints `async` que editan, guardan o leen libros
  corren en un hilo aparte. Antes, mientras alguien guardaba una versión, nadie podía ni desplazar la hoja (esperaba
  ~3,6 s); ahora la espera es la normal (~45 ms).

**⏱ Tiempos de uso** (botón junto a «Registro», solo para quien tiene la app abierta en su PC; `app/metricas.py`,
`static/metricas.js`): cuánto tarda cada acción cuando el equipo trabaja (editar, abrir hoja, guardar, recalcular,
descargar…), con mediana, 90 %, máximo y tiempo total, y las más lentas con quién y cuándo. Primero va donde más
tiempo se espera en total. Las tareas en segundo plano (recálculo, descargas, libro único, Comparar…) se miden de
punta a punta. Solo se guardan tiempos, nunca contenidos de celdas ni nombres de hojas: una línea por acción en
`<carpeta de trabajo>/metricas/AAAA-MM-DD.jsonl`, 60 días. Las consultas de estado periódicas no se anotan.

Pruebas: `tests/test_procesos.py`, `tests/test_hilos.py`, `tests/test_metricas.py`.
