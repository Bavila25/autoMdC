#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
MdC CLI · Auditoría y sincronización de Modelos de Costos (MdC) en Excel
=========================================================================

Herramienta operativa por consola para N archivos .xlsx con la misma estructura:

  1. Comparar  -> cruza (Outer Join, pandas) los volúmenes de todos los MdC por una
                  columna "llave" y muestra SOLO las filas con diferencias o exclusivos
                  (los exclusivos aparecen como "VACÍO" en los MdC donde no existen).
  2. Sincronizar -> toma un MdC "Maestro" (valores calculados, data_only=True) y copia
                  sus valores a los demás ("Esclavos") únicamente en las celdas que
                  difieren. Las celdas del esclavo que contienen fórmulas NO se tocan.

Para agregar un MdC basta con sumar una línea en ARCHIVOS_MDC.

Requisitos:  pip install pandas openpyxl lxml
             (lxml solo es necesario con MOTOR_ESCRITURA = "xml", el modo recomendado)
"""

import datetime
import os
import re
import shutil
import sys
import zipfile

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

# =============================================================================
# 1. CONFIGURACIÓN (editar aquí)
# =============================================================================

CARPETA_MDC = os.path.join(os.path.dirname(os.path.abspath(__file__)), "MdC")

# "Nombre del escenario": "ruta del archivo". Agregue una línea por cada MdC nuevo.
ARCHIVOS_MDC = {
    "Independiente":   os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Independiente.xlsx"),
    "Independiente_1": os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Independiente_1.xlsx"),
    "Bloques":         os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Bloques.xlsx"),
    "B12 EndUser+Canales": os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Combinaci_n_EndUserCanales.xlsx"),
    "B13 EndUser+Infra":   os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Combinaci_nEnduserInfra.xlsx"),
    "B23 Canales+Infra":   os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Combinaci_n_CanalesInfra.xlsx"),
    "T123 Integral":       os.path.join(CARPETA_MDC, "MdC_DesarrolloServicios_2026_v4.0-2_BBVA_27102026_Ver1.0_Integraciom.xlsx"),
}

# Perfiles de trabajo: qué hoja, qué columna es la llave, qué columnas son volúmenes
# y qué rango de filas se audita/sincroniza. Las columnas se indican por letra de Excel
# (se convierten internamente a índices).
PERFILES = {
    # Volúmenes por Línea de Servicio (FTE, costos one-shot, etc.).
    # OJO: en los MdC actuales estas celdas son FÓRMULAS (E39 = 'LS1'!H268), así que la
    # sincronización las protege y no escribe nada: sirven para AUDITAR.
    "DATA_INPUT": {
        "hoja": "DATA INPUT",
        "columna_llave": "B",                  # nombre de la línea de servicio (=LS_1 ... =LS_10)
        "columnas_volumen": ["C", "D", "E", "F", "G"],
        "columna_volumen_principal": "E",      # FTE por línea de servicio
        "fila_inicio": 38,
        "fila_fin": 48,
    },
    # Inputs reales de volumen: FTE por perfil (cantidad inicial y cantidad).
    "DIMENSIONAMIENTO": {
        "hoja": "Dimensionamiento",
        "columna_llave": "E",                  # perfil
        "columnas_volumen": ["F", "H"],        # Cantidad inicial, Cantidad
        "columna_volumen_principal": "H",
        "fila_inicio": 3,
        "fila_fin": 79,
    },
}
PERFIL_ACTIVO = "DATA_INPUT"

# Variables globales derivadas del perfil activo (pueden sobrescribirse a mano).
HOJA_INPUTS = PERFILES[PERFIL_ACTIVO]["hoja"]
COLUMNA_LLAVE = PERFILES[PERFIL_ACTIVO]["columna_llave"]
COLUMNAS_VOLUMEN = PERFILES[PERFIL_ACTIVO]["columnas_volumen"]
COLUMNA_VOLUMEN_PRINCIPAL = PERFILES[PERFIL_ACTIVO]["columna_volumen_principal"]
FILA_INICIO = PERFILES[PERFIL_ACTIVO]["fila_inicio"]
FILA_FIN = PERFILES[PERFIL_ACTIVO]["fila_fin"]

# Reglas de seguridad de la sincronización
PROTEGER_FORMULAS = True   # nunca sobrescribir una celda del esclavo que tenga fórmula
CREAR_RESPALDO = True      # copia "archivo.bak_AAAAMMDD_hhmmss.xlsx" antes de guardar
TOLERANCIA = 1e-9          # diferencia numérica mínima para considerar dos valores distintos
VALOR_EXCLUSIVO = "VACÍO"  # relleno para servicios que no existen en un MdC

# Motor de escritura:
#   "xml"      -> edita solo las celdas cambiadas dentro del .xlsx (conserva gráficos,
#                 comentarios, vínculos externos, tablas dinámicas y formatos). Recomendado.
#   "openpyxl" -> wb.save() de openpyxl. Conserva fórmulas y formatos, pero ELIMINA
#                 gráficos, imágenes y algunos objetos de los MdC.
MOTOR_ESCRITURA = "xml"


# =============================================================================
# 2. UTILIDADES
# =============================================================================

def col_idx(letra):
    """Letra de columna Excel -> índice 1-based."""
    return column_index_from_string(letra)


def es_formula(valor):
    return isinstance(valor, str) and valor.startswith("=")


def normalizar(valor):
    """Valor comparable: números como float redondeado, textos sin espacios extremos."""
    if valor is None:
        return None
    if isinstance(valor, bool):
        return valor
    if isinstance(valor, (int, float)):
        return round(float(valor), 9)
    if isinstance(valor, str):
        v = valor.strip()
        return v if v else None
    return valor


def son_distintos(a, b):
    a, b = normalizar(a), normalizar(b)
    if isinstance(a, float) and isinstance(b, float):
        return abs(a - b) > TOLERANCIA
    return a != b


def archivo_bloqueado(ruta):
    """Detecta el archivo de bloqueo que crea Excel (~$nombre.xlsx) mientras el libro está abierto."""
    carpeta, nombre = os.path.split(ruta)
    return os.path.exists(os.path.join(carpeta, "~$" + nombre[2:])) or os.path.exists(os.path.join(carpeta, "~$" + nombre))


def verificar_archivos():
    """Devuelve {escenario: ruta} solo con los archivos que existen; informa los faltantes."""
    disponibles = {}
    for escenario, ruta in ARCHIVOS_MDC.items():
        if os.path.isfile(ruta):
            disponibles[escenario] = ruta
        else:
            print(f"  ⚠ No se encontró el archivo de '{escenario}': {ruta}")
    return disponibles


def preguntar_si_no(texto):
    return input(f"{texto} (s/n): ").strip().lower() in ("s", "si", "sí", "y", "yes")


def linea(c="─", n=78):
    print(c * n)


# =============================================================================
# 3. MÓDULO DE COMPARACIÓN (pandas)
# =============================================================================

def leer_volumenes(escenario, ruta):
    """
    Lee la hoja de inputs de un MdC con pandas (sin encabezados: header=None) y devuelve
    una Serie indexada por la llave con el volumen principal. Filtra el rango de filas
    configurado y descarta filas sin llave o sin volumen.
    """
    df = pd.read_excel(ruta, sheet_name=HOJA_INPUTS, header=None, engine="openpyxl")
    # pandas usa índices 0-based; las filas de Excel son 1-based
    df = df.iloc[FILA_INICIO - 1:FILA_FIN]
    i_llave, i_vol = col_idx(COLUMNA_LLAVE) - 1, col_idx(COLUMNA_VOLUMEN_PRINCIPAL) - 1
    if df.shape[1] <= max(i_llave, i_vol):
        raise ValueError(f"La hoja '{HOJA_INPUTS}' de {escenario} no tiene las columnas configuradas.")
    datos = pd.DataFrame({
        "fila_excel": df.index + 1,
        "llave": df.iloc[:, i_llave],
        "volumen": df.iloc[:, i_vol],
    })
    # limpieza: sin llave o sin volumen = fila vacía
    datos["llave"] = datos["llave"].astype("string").str.strip()
    datos = datos[datos["llave"].notna() & (datos["llave"] != "")]
    datos = datos[datos["volumen"].notna()]
    # llaves repetidas (p. ej. el mismo perfil en dos filas): se numeran para no perder datos
    n = datos.groupby("llave").cumcount()
    datos["llave"] = datos["llave"].where(n == 0, datos["llave"] + " [#" + (n + 1).astype(str) + "]")
    return datos.set_index("llave")["volumen"].rename(escenario)


def comparar_archivos():
    linea("═")
    print(f" COMPARACIÓN · hoja '{HOJA_INPUTS}' · llave {COLUMNA_LLAVE} · volumen {COLUMNA_VOLUMEN_PRINCIPAL} "
          f"· filas {FILA_INICIO}-{FILA_FIN}")
    linea("═")
    archivos = verificar_archivos()
    if len(archivos) < 2:
        print("  Se necesitan al menos 2 archivos para comparar.")
        return

    series = []
    for escenario, ruta in archivos.items():
        try:
            print(f"  Leyendo {escenario}…", end="", flush=True)
            s = leer_volumenes(escenario, ruta)
            series.append(s)
            print(f" {len(s)} filas")
        except PermissionError:
            print(f"\n  ✖ {escenario}: sin permiso de lectura (¿está abierto y bloqueado?).")
        except (ValueError, KeyError) as e:
            print(f"\n  ✖ {escenario}: {e}")
        except Exception as e:  # archivo corrupto u otro problema de lectura
            print(f"\n  ✖ {escenario}: no se pudo leer ({type(e).__name__}: {e})")
    if len(series) < 2:
        print("  No hay suficientes archivos legibles para comparar.")
        return

    # Outer Join por la llave: cada escenario es una columna
    consolidado = pd.concat(series, axis=1, join="outer")
    exclusivos = consolidado.isna()

    # Fila con diferencias = algún escenario sin dato (exclusivo) o valores distintos
    def fila_distinta(fila):
        vals = [normalizar(v) for v in fila if not pd.isna(v)]
        if len(vals) < len(fila):
            return True
        return any(son_distintos(vals[0], v) for v in vals[1:])

    mascara = consolidado.apply(fila_distinta, axis=1)
    diferencias = consolidado[mascara].astype(object).where(~exclusivos[mascara], VALOR_EXCLUSIVO)

    total, n_dif = len(consolidado), int(mascara.sum())
    n_excl = int(exclusivos[mascara].any(axis=1).sum())
    print()
    print(f"  Servicios analizados: {total} · con diferencias: {n_dif} · con exclusivos: {n_excl} "
          f"· idénticos (omitidos): {total - n_dif}")
    linea()
    if diferencias.empty:
        print("  ✔ Todos los escenarios tienen los mismos volúmenes.")
        return

    vista = diferencias.copy()
    for c in vista.columns:
        vista[c] = vista[c].map(lambda v: v if isinstance(v, str) else f"{v:,.2f}")
    with pd.option_context("display.max_rows", None, "display.max_columns", None, "display.width", 250,
                           "display.max_colwidth", 45):
        print(vista.to_string())
    linea()

    if preguntar_si_no("¿Exportar el reporte a Excel?"):
        nombre = f"reporte_diferencias_{datetime.datetime.now():%Y%m%d_%H%M%S}.xlsx"
        ruta = os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre)
        try:
            with pd.ExcelWriter(ruta, engine="openpyxl") as xw:
                diferencias.to_excel(xw, sheet_name="Diferencias")
                consolidado.astype(object).where(~exclusivos, VALOR_EXCLUSIVO).to_excel(xw, sheet_name="Consolidado")
            print(f"  ✔ Reporte guardado en {ruta}")
        except PermissionError:
            print("  ✖ No se pudo guardar el reporte: el archivo está abierto en otro programa.")


# =============================================================================
# 4. MÓDULO DE SINCRONIZACIÓN (openpyxl)
# =============================================================================

def elegir_maestro(archivos):
    nombres = list(archivos)
    print("  Escenarios disponibles:")
    for i, n in enumerate(nombres, 1):
        print(f"    {i}. {n}")
    op = input("  ¿Qué escenario actúa como MAESTRO? (número o nombre, Enter = cancelar): ").strip()
    if not op:
        return None
    if op.isdigit() and 1 <= int(op) <= len(nombres):
        return nombres[int(op) - 1]
    for n in nombres:
        if n.lower() == op.lower():
            return n
    print("  ✖ Opción no válida.")
    return None


def leer_valores_maestro(ruta):
    """Valores calculados del Maestro (data_only=True: el valor, no la fórmula)."""
    wb = load_workbook(ruta, data_only=True, read_only=True)
    try:
        todas = leer_rango(wb[HOJA_INPUTS])
        return {coord: v for coord, v in todas.items() if re.match(r"[A-Z]+", coord).group() in COLUMNAS_VOLUMEN}
    finally:
        wb.close()


def leer_rango(ws):
    """{coordenada: valor} del rango de filas configurado y las columnas de volumen."""
    cols = sorted(col_idx(c) for c in COLUMNAS_VOLUMEN)
    c0, c1 = cols[0], cols[-1]
    out = {}
    for r, fila in enumerate(ws.iter_rows(min_row=FILA_INICIO, max_row=FILA_FIN, min_col=c0, max_col=c1,
                                          values_only=True), start=FILA_INICIO):
        for j, valor in enumerate(fila):
            out[f"{get_column_letter(c0 + j)}{r}"] = valor
    for r in range(FILA_INICIO, FILA_FIN + 1):          # filas que no existen en el XML
        for c in range(c0, c1 + 1):
            out.setdefault(f"{get_column_letter(c)}{r}", None)
    return out


def planificar_cambios(ruta_esclavo, valores_maestro):
    """
    Abre el esclavo en modo normal (con fórmulas) y en modo valores, y decide qué celdas
    cambiar. Devuelve (cambios {coord: valor}, protegidas [coord], sin_valor_maestro [coord]).
    """
    wb_f = load_workbook(ruta_esclavo, read_only=True)                  # fórmulas
    wb_v = load_workbook(ruta_esclavo, read_only=True, data_only=True)  # valores
    try:
        if HOJA_INPUTS not in wb_f.sheetnames:
            raise KeyError(f"no tiene la hoja '{HOJA_INPUTS}'")
        f_cells = leer_rango(wb_f[HOJA_INPUTS])
        v_cells = leer_rango(wb_v[HOJA_INPUTS])
    finally:
        wb_f.close(); wb_v.close()

    cambios, protegidas = {}, []
    for coord, v_maestro in valores_maestro.items():
        contenido_esclavo = f_cells.get(coord)
        valor_esclavo = v_cells.get(coord)
        actual = valor_esclavo if es_formula(contenido_esclavo) else contenido_esclavo
        if not son_distintos(v_maestro, actual):
            continue  # mismo valor: no se toca
        if PROTEGER_FORMULAS and es_formula(contenido_esclavo):
            protegidas.append(coord)
            continue
        if es_formula(v_maestro):  # no debería ocurrir con data_only, pero por seguridad
            continue
        cambios[coord] = v_maestro
    return cambios, protegidas


# ---- escritura ---------------------------------------------------------------

def escribir_openpyxl(ruta, cambios):
    """Escritura con openpyxl (atención: elimina gráficos/imágenes del libro)."""
    keep_vba = ruta.lower().endswith(".xlsm")
    wb = load_workbook(ruta, keep_vba=keep_vba)
    ws = wb[HOJA_INPUTS]
    for coord, valor in cambios.items():
        ws[coord] = valor
    wb.save(ruta)
    wb.close()


def escribir_xml(ruta, cambios):
    """
    Escritura quirúrgica: modifica solo las celdas indicadas dentro del XML de la hoja.
    Conserva gráficos, comentarios, vínculos externos y formatos. Fuerza recálculo al abrir.
    """
    from lxml import etree
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    q = lambda t: "{%s}%s" % (NS, t)

    with zipfile.ZipFile(ruta) as z:
        wb_xml = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    nombre_xml = re.escape(HOJA_INPUTS.replace("&", "&amp;"))
    m = re.search(r'<sheet [^>]*name="%s"[^>]*r:id="([^"]+)"' % nombre_xml, wb_xml)
    if not m:
        raise KeyError(f"no tiene la hoja '{HOJA_INPUTS}'")
    destino = re.search(r'<Relationship [^>]*Id="%s"[^>]*Target="([^"]+)"' % m.group(1), rels) or \
        re.search(r'<Relationship [^>]*Target="([^"]+)"[^>]*Id="%s"' % m.group(1), rels)
    parte = destino.group(1).lstrip("/")
    parte = parte if parte.startswith("xl/") else "xl/" + parte

    # fórmulas compartidas: hay que expandirlas antes de editar (si se edita un "maestro"
    # de fórmula compartida, sus dependientes quedarían rotos). openpyxl ya las traduce.
    wb_f = load_workbook(ruta, read_only=True)
    traducidas = {c.coordinate: c.value for fila in wb_f[HOJA_INPUTS].iter_rows() for c in fila
                  if getattr(c, "coordinate", None) and es_formula(c.value)}
    wb_f.close()

    tmp = ruta + ".tmp"
    with zipfile.ZipFile(ruta) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == parte:
                root = etree.fromstring(data, etree.XMLParser(huge_tree=True))
                sd = root.find(q("sheetData"))
                filas = {int(r.get("r")): r for r in sd.findall(q("row"))}
                celdas = {c.get("r"): c for r in filas.values() for c in r.findall(q("c"))}
                for coord, c in celdas.items():
                    f = c.find(q("f"))
                    if f is not None and f.get("t") == "shared" and coord in traducidas:
                        for a in ("t", "ref", "si"):
                            f.attrib.pop(a, None)
                        f.text = traducidas[coord][1:]
                for coord, valor in cambios.items():
                    col, fila = re.match(r"([A-Z]+)(\d+)$", coord).groups()
                    fila = int(fila)
                    c = celdas.get(coord)
                    if c is None:
                        row = filas.get(fila)
                        if row is None:
                            row = etree.Element(q("row")); row.set("r", str(fila))
                            posteriores = sorted(k for k in filas if k > fila)
                            (filas[posteriores[0]].addprevious(row) if posteriores else sd.append(row))
                            filas[fila] = row
                        c = etree.Element(q("c")); c.set("r", coord)
                        siguientes = [x for x in row.findall(q("c"))
                                      if col_idx(re.match(r"[A-Z]+", x.get("r")).group()) > col_idx(col)]
                        (siguientes[0].addprevious(c) if siguientes else row.append(c))
                        row.attrib.pop("spans", None)
                    for hijo in list(c):
                        c.remove(hijo)
                    for a in ("t", "cm", "vm"):
                        c.attrib.pop(a, None)
                    if valor is None:
                        continue
                    if isinstance(valor, bool):
                        c.set("t", "b"); etree.SubElement(c, q("v")).text = "1" if valor else "0"
                    elif isinstance(valor, (int, float)):
                        etree.SubElement(c, q("v")).text = repr(float(valor)) if isinstance(valor, float) else str(valor)
                    else:
                        c.set("t", "inlineStr")
                        t = etree.SubElement(etree.SubElement(c, q("is")), q("t"))
                        t.text = str(valor)
                data = etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)
            elif info.filename == "xl/workbook.xml":
                txt = data.decode("utf-8")
                if "fullCalcOnLoad" not in txt:
                    txt = txt.replace("<calcPr ", '<calcPr fullCalcOnLoad="1" ', 1)
                data = txt.encode("utf-8")
            elif info.filename == "xl/calcChain.xml":
                continue  # Excel la reconstruye
            elif info.filename == "xl/_rels/workbook.xml.rels":
                data = re.sub(r'<Relationship [^>]*calcChain\.xml"[^>]*/>', "", data.decode("utf-8")).encode("utf-8")
            elif info.filename == "[Content_Types].xml":
                data = re.sub(r'<Override [^>]*/xl/calcChain\.xml"[^>]*/>', "", data.decode("utf-8")).encode("utf-8")
            zout.writestr(info, data)
    os.replace(tmp, ruta)


def respaldar(ruta):
    base, ext = os.path.splitext(ruta)
    destino = f"{base}.bak_{datetime.datetime.now():%Y%m%d_%H%M%S}{ext}"
    shutil.copy2(ruta, destino)
    return destino


def sincronizar():
    linea("═")
    print(f" SINCRONIZACIÓN · hoja '{HOJA_INPUTS}' · columnas {', '.join(COLUMNAS_VOLUMEN)} "
          f"· filas {FILA_INICIO}-{FILA_FIN} · motor {MOTOR_ESCRITURA}")
    linea("═")
    archivos = verificar_archivos()
    if len(archivos) < 2:
        print("  Se necesitan al menos 2 archivos.")
        return
    maestro = elegir_maestro(archivos)
    if not maestro:
        return

    try:
        valores_maestro = leer_valores_maestro(archivos[maestro])
    except KeyError:
        print(f"  ✖ El maestro no tiene la hoja '{HOJA_INPUTS}'.")
        return
    except PermissionError:
        print("  ✖ No se pudo leer el maestro: está bloqueado por otro programa.")
        return
    except Exception as e:
        print(f"  ✖ No se pudo leer el maestro ({type(e).__name__}: {e}).")
        return
    sin_calcular = [k for k, v in valores_maestro.items() if es_formula(v)]
    if sin_calcular:
        print(f"  ⚠ {len(sin_calcular)} celdas del maestro no tienen valor calculado (ábralo y guárdelo en Excel).")

    # --- 1) planificar (no escribe nada todavía)
    plan = {}
    print()
    for escenario, ruta in archivos.items():
        if escenario == maestro:
            continue
        try:
            cambios, protegidas = planificar_cambios(ruta, valores_maestro)
            plan[escenario] = (ruta, cambios)
            extra = f" · {len(protegidas)} protegidas por fórmula" if protegidas else ""
            print(f"  {escenario:<24} {len(cambios):>4} celdas a modificar{extra}")
            for coord in list(cambios)[:8]:
                print(f"      {coord}: → {cambios[coord]!r}")
            if len(cambios) > 8:
                print(f"      … y {len(cambios) - 8} más")
        except KeyError as e:
            print(f"  ✖ {escenario}: {e}")
        except PermissionError:
            print(f"  ✖ {escenario}: sin permiso de lectura (¿está bloqueado?).")
        except Exception as e:
            print(f"  ✖ {escenario}: no se pudo leer ({type(e).__name__}: {e})")

    total_plan = sum(len(c) for _, c in plan.values())
    linea()
    if total_plan == 0:
        print("  ✔ No hay celdas que modificar: los esclavos ya coinciden con el maestro "
              "(o las diferencias están en celdas con fórmula, que se protegen).")
        return
    if MOTOR_ESCRITURA == "openpyxl":
        print("  ⚠ Motor 'openpyxl': al guardar se pierden gráficos e imágenes de los MdC.")
    if not preguntar_si_no(f"  ¿Escribir {total_plan} celdas en {sum(1 for _, c in plan.values() if c)} archivo(s)?"):
        print("  Operación cancelada. No se modificó ningún archivo.")
        return

    # --- 2) escribir solo los esclavos con cambios
    modificadas = 0
    for escenario, (ruta, cambios) in plan.items():
        if not cambios:
            continue
        if archivo_bloqueado(ruta):
            print(f"  ✖ {escenario}: el archivo está abierto en Excel. Ciérrelo y vuelva a sincronizar.")
            continue
        try:
            if CREAR_RESPALDO:
                respaldo = respaldar(ruta)
            if MOTOR_ESCRITURA == "openpyxl":
                escribir_openpyxl(ruta, cambios)
            else:
                escribir_xml(ruta, cambios)
            modificadas += len(cambios)
            print(f"  ✔ {escenario}: {len(cambios)} celdas actualizadas"
                  + (f" (respaldo: {os.path.basename(respaldo)})" if CREAR_RESPALDO else ""))
        except PermissionError:
            print(f"  ✖ {escenario}: no se pudo guardar, el archivo está abierto o protegido.")
        except ImportError:
            print("  ✖ Falta lxml para el motor 'xml' (pip install lxml) o use MOTOR_ESCRITURA = 'openpyxl'.")
            return
        except Exception as e:
            print(f"  ✖ {escenario}: error al escribir ({type(e).__name__}: {e}). El archivo original no se reemplazó.")
            if os.path.exists(ruta + ".tmp"):
                os.remove(ruta + ".tmp")
    linea()
    print(f"  Total de celdas modificadas: {modificadas}")


# =============================================================================
# 5. INTERFAZ DE USUARIO (CLI)
# =============================================================================

def menu():
    while True:
        print()
        linea("═")
        print(" MdC CLI · Auditoría y sincronización de Modelos de Costos")
        print(f" Perfil: {PERFIL_ACTIVO} · Hoja: {HOJA_INPUTS} · Filas {FILA_INICIO}-{FILA_FIN} · {len(ARCHIVOS_MDC)} MdC configurados")
        linea("═")
        print("  1. Comparar archivos (detectar diferencias y exclusivos)")
        print("  2. Sincronizar (clonar Maestro a los demás)")
        print("  3. Salir")
        opcion = input("  Opción: ").strip()
        try:
            if opcion == "1":
                comparar_archivos()
            elif opcion == "2":
                sincronizar()
            elif opcion == "3":
                print("  Hasta luego.")
                break
            else:
                print("  Opción no válida.")
        except KeyboardInterrupt:
            print("\n  Operación interrumpida. Volviendo al menú.")
        except FileNotFoundError as e:
            print(f"  ✖ Archivo no encontrado: {e}")
        except PermissionError as e:
            print(f"  ✖ Archivo bloqueado o sin permisos (¿abierto en Excel?): {e}")
        except Exception as e:  # el CLI nunca debe caerse
            print(f"  ✖ Error inesperado: {type(e).__name__}: {e}")


if __name__ == "__main__":
    # Permite elegir perfil al lanzar:  python mdc_cli.py DIMENSIONAMIENTO
    if len(sys.argv) > 1 and sys.argv[1].upper() in PERFILES:
        PERFIL_ACTIVO = sys.argv[1].upper()
        p = PERFILES[PERFIL_ACTIVO]
        HOJA_INPUTS, COLUMNA_LLAVE = p["hoja"], p["columna_llave"]
        COLUMNAS_VOLUMEN, COLUMNA_VOLUMEN_PRINCIPAL = p["columnas_volumen"], p["columna_volumen_principal"]
        FILA_INICIO, FILA_FIN = p["fila_inicio"], p["fila_fin"]
    try:
        menu()
    except (KeyboardInterrupt, EOFError):
        print("\n  Hasta luego.")
