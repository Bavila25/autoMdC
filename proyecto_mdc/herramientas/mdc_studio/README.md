# MdC Studio · editor multi-MdC (BBVA Perú 2027-2031)

Una sola interfaz tipo Excel para trabajar los 7 MdC a la vez. Cada celda conoce su valor en todos los MdC.
Edita una vez y elige a qué MdC se aplica. Los cambios quedan en un registro y, al guardar, se escriben dentro de cada xlsx.

## 1. Instalar (una vez)

Requisitos: **Python 3.10+**. LibreOffice es opcional; solo se usa para el botón *Recalcular*.

```
cd mdc_studio
python -m pip install -r requirements.txt
```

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

- **Windows:** doble clic en `iniciar.bat`.
- **Mac/Linux:** `./iniciar.sh`.
- También con `python iniciar.py`.

Se abre el navegador en http://127.0.0.1:8765. La primera vez lee todas las hojas de los 7 xlsx (1-2 minutos). Las siguientes veces usa el caché (`workspace/.cache`).

## 4. Cómo se trabaja

**Barra de MdC**
- **Ver**: elige qué MdC se muestra en la grilla. Contra ese MdC se calculan las Δ del panel.
- **Editar en**: los MdC que reciben las ediciones de la barra ƒx, del pegado y de Supr. Botones *Todos* y *Solo el que veo*.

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
  - Clic derecho en la grilla: cortar, copiar, pegar, pegado especial, vaciar, deshacer.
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

## 5. Panel de observabilidad

- **Indicadores clave** por MdC, con Δ% contra el MdC que estás viendo: margen, precio total, por año y mensual, precio/FTE, precios por vertical, FTE y supuestos de horas.
  Se configuran en `workspace/indicadores.json` con hoja, celda, etiqueta y formato.
- **Tarifas Fee A1 por perfil** (hoja 02_Servicios) en un mapa de calor: más caro (rojo) o más barato (verde).
- **Hallazgos** automáticos. Por ejemplo, el desplazamiento de columnas del Integral, que tiene botón para corregirlo, y los supuestos de horas distintos.
- **Dónde difieren** los MdC (por hoja) y **matriz de similitud** entre cada par.
- **Registro de cambios**: quién, qué celda, antes y después, y en qué MdC. Cada cambio se puede deshacer y el registro se exporta a CSV.

## 6. Simulador (margen y parámetros)

Pestaña **Simulador**: el operador cambia el margen y ve al instante cómo queda cada MdC, sin recalcular.

- **Margen global** (campo, ±0,5 o barra) o **por línea de servicio** (LS1..LS10).
  - La simulación es **exacta**: el precio de cada LS es `coste / (1 − margen − impuestos)`, así que todo se multiplica por `(1 − m₀ − t)/(1 − m₁ − t)`.
  - Se verificó contra el MdC *Independiente_Mg25* y con recálculos reales: desviación ≤ 1e-12.
- **Qué muestra:**
  - **Resultado**: precio total actual → simulado por escenario, con el Integral destacado.
  - **Resumen integrado por LS**: la misma tabla que la hoja «Resumen» del MdC (cada escenario cotiza solo sus LS), con totales en SOL y EUR.
  - **Anexo 7 por modalidad**: Integral, Servicios, Bloques, B12, B13 y B23. Muestra Fee A1…A5 simulados y los deflactores de A2…A5, que no cambian con el margen.
  - **Precio por año y variación %** por LS (INCOMES DETAIL).
  - **Tasa por LS** por MdC: precio hora, jornada, mes/FTE y mensual.
- **Registrar en MdC del ámbito**: escribe la convención del MdC Mg25.
  - `DASHBOARD!D6` = margen y `C9 = =D6`.
  - `C10:C18 = =$C$9`, o `=$D$6` si LS1 tiene margen propio.
  - Las LS con margen propio quedan con su valor.
- **Parámetros que cambiaron entre versiones del Independiente**: horas para la tasa, horas del MdC, Security año 5 (horas extra y movilidad) y tipo de cambio.
  - Se registran con un solo valor para todos los MdC del ámbito.
  - Las horas para la tasa re-enlazan a `$AE$15` las ~221 celdas que tenían el valor fijo.
  - Requieren *Guardar versión* + *Recalcular*.
  - Se agregan otros en `workspace/parametros.json`.

## 7. Guardar y recalcular

- **Guardar versión** escribe una copia de **cada** MdC en `workspace/salida/AAAAMMDD_hhmmss/` con los cambios del registro, más `registro_cambios.csv`.
  - Los originales nunca se modifican.
  - Se edita directamente el XML de la hoja, así que se conservan gráficos, comentarios, vínculos externos, tablas dinámicas y formatos.
  - Al abrir en Excel, el libro se recalcula completo.
- **Recalcular** (requiere LibreOffice) recalcula la última versión guardada y actualiza los valores de la app. Así se ve el efecto en precios sin salir de la app (≈2 min por MdC, 3 en paralelo, corre en segundo plano). Se verificó que LibreOffice reproduce exactamente los precios de Excel en estos MdC.

## 8. El libro: IND maestro, Anexo 7 y trazabilidad (v1)

Las vistas **Libro**, **Anexo 7** y **Trazabilidad** corren las herramientas de `herramientas/` (las mismas CLI, importadas)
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
     *conflicto* (valor propio del escenario), *ya estaba igual* o *fila corrida T123* (fuera de alcance).
   - **c. Registrar**: las celdas *se propaga* pasan al **Registro** (una entrada por MdC y hoja, reversibles).
     Los conflictos (valor propio del escenario) no se tocan, salvo los que marque: esos toman el valor del origen.
     Luego **Actualizar todo**.
   - T123: el corrimiento de Dimensionamiento afecta solo las columnas M en adelante de las filas conocidas; perfil,
     FTE y sueldos (hasta L) se propagan hacia y desde T123.

**Sueldos y precio**: la hoja LS traduce el sueldo de Dimensionamiento (columna I) a una banda de tarifa
(`LSn!F`, p. ej. «R3-Analista I · 82,58»). Un cambio de sueldo mueve el precio solo si cruza de banda.

**Aviso de sincronía**: si edita en la grilla una celda (en el IND o en cualquier MdC) que estaba igual en otros MdC
y no los incluyó en «Editar en», la app ofrece «Propagar a …», incluido el IND si el cambio empezó en otro MdC. No se ofrece en hojas del Anexo, Hoja1..3 ni fórmulas con vínculo externo.

**Anexo 7** (paso 2): elige el Anexo base (subido en *Archivos*), la fuente y qué hacer con los deflactores negativos
(*informar* o *llevar a 0%* con la cadena J/L/N/P rehecha: decisión comercial). *Revisar* no escribe; *Generar* escribe una
copia con su registro `_cambios.xlsx`. Muestra chequeos del libro, cambios, la **guardia de deflactores** (filas que bloquean
«Completo» en rojo) y, con LibreOffice, la **verificación**: errores, columna G y alcances «Completo» de `01_Cobertura`.

**Trazabilidad** (paso 3): cada línea del Anexo → fila de PRICING → filas de detalle → LS → fila de Dimensionamiento
(perfil, FTE, tipo, salario), con control Fee A1 = PRICING. Clic en una línea muestra la cadena; los enlaces abren la celda.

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

**Comparar**:
- *Dos versiones de un MdC*: celdas distintas por tema (sueldos, FTE, curva, costos, parámetros…), Fee A1 por línea
  del Anexo y total del contrato. Los vínculos se comparan por nombre de archivo y se ignoran diferencias de escritura
  entre Excel y LibreOffice.
- *Dimensionado de Mesa contra el MdC*: FTE por año del Dimensionado («Calculo BAU», «Resumen») frente a las filas de
  Mesa de Ayuda y Mesa Móvil del Dimensionamiento (promedio de la curva mensual), con la equivalencia L1 Agent ↔
  Analista nivel 1.

Pruebas: `python -m unittest tests.test_projects` (desde `herramientas/mdc_studio/`).

## 10. Vista MdC con un segundo libro al lado

- La vista **MdC** (antes «Hojas») muestra un MdC a la izquierda (el elegido en «Ver», editable).
- **◫ Ver otro al lado** abre un panel a la derecha con:
  - otro MdC del proyecto, en solo lectura. Con «Seguir a la izquierda» abre la misma hoja y se desplaza junto;
  - el **Anexo 7**, que se trabaja ahí mismo: elija la celda, escriba y presione Enter. Las celdas editadas quedan en verde
    y en `anexo_ediciones.json`. **Guardar copia** escribe `salida/anexo_editado_<fecha>/`; **Guardar como Anexo base** reemplaza el Anexo del
    proyecto (el anterior va a `_retirados/`). Las fórmulas del Anexo se recalculan al abrirlo en Excel;
  - el Dimensionado o un archivo «para comparar», en solo lectura.
- **Abrir en Excel** abre el archivo en el Excel del equipo donde corre la app. Si edita un MdC en Excel y lo guarda,
  use **⟳ Releer archivos** en *Archivos* para que la app lo vuelva a leer.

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

- El **Anexo del proyecto** (el que subió en Archivos) es el que se trabaja: vista *Anexo 7*, tarjeta «Anexo del
  proyecto». Cada bloque sale de un MdC: 02 ← Indep, 03 ← Bloques, 04 ← EU+Can (8-17), EU+Inf (18-48), Can+Inf (49-77),
  05 ← Integral. La tabla dice por bloque: *al día*, *N celdas por actualizar* o *cambios sin recalcular*.
- **Actualizar** escribe en el mismo archivo **solo los bloques que cambiaron** (H:P; con el Indep, también la
  dotación y las fórmulas de la columna G). Antes guarda una copia del Anexo anterior en `originales/_retirados/`.
- **Mantener el Anexo al día solo**: al cambiar el margen de un MdC, su bloque se actualiza al instante (precio exacto);
  con otros cambios (sueldos, FTE…), al terminar el recálculo de ese MdC. Si cambian varios MdC, cada uno actualiza su bloque.
- Probado: margen de Can+Inf a 24 % → cambian solo las filas 49-77 de 04_Combinaciones; un sueldo de Can+Inf → al
  terminar el recálculo cambian solo sus 4 líneas afectadas.
- «Generar una copia del Anexo 7» sigue disponible (archivo nuevo en `salida/`, con verificación).

**Editar el Anexo a mano** (botón «✎ Editar el Anexo»): abre el Anexo del proyecto en el panel derecho a todo el ancho
(«⤢ Ampliar / ⤡ Reducir»). Se edita como en Excel: flechas y Tab para moverse, escribir sobre la celda, Enter/F2 para
editar, Supr para borrar.
- Si cambia el Fee A1 o un deflactor (H, I, K, M, O) de una línea de precios, la app rehace los fees siguientes
  (J = H·(1−I), L = J·(1−K), N = L·(1−M), P = N·(1−O)); en el Anexo son valores y no se recalculan solos.
- **Guardar en el Anexo del proyecto** escribe en el mismo archivo (el anterior va a `_retirados/`). Lo que usted escribió
  queda **fijado a mano** (borde morado): la actualización por bloque no lo pisa y, si fijó un deflactor, rehace los fees
  siguientes con su deflactor sobre el precio nuevo del MdC. «Guardar como copia» escribe aparte en `salida/`.
- En la tarjeta «Anexo del proyecto», cada bloque muestra «✋ N fijada(s) a mano» y **Liberar** (vuelven a salir del MdC).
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
- El Independiente se identifica como **IND** (maestro). Los espacios de trabajo que lo tenían como `IND_MG25` se migran solos.
