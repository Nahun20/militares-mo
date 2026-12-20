import io
import re
import unicodedata
from xml.etree import ElementTree as ET

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from openpyxl.styles.colors import COLOR_INDEX


def clave_columna(nombre):
    texto = unicodedata.normalize("NFKD", str(nombre))
    texto = "".join(
        caracter
        for caracter in texto
        if not unicodedata.combining(caracter)
    )

    texto = re.sub(r"\s+", "", texto)

    return (
        texto.upper()
        .replace("_", "")
        .replace("-", "")
    )


def normalizar_ean(serie):
    def convertir(valor):
        if pd.isna(valor):
            return pd.NA

        texto = str(valor).strip()
        texto = texto.replace("'", "").replace('"', "")
        texto = "".join(texto.split())

        if not texto:
            return pd.NA

        if "E" in texto.upper():
            try:
                texto = f"{float(texto):.0f}"
            except ValueError:
                pass

        if texto.endswith(".0"):
            texto = texto[:-2]

        return texto

    return serie.map(convertir).astype("string")


def _rgb_hex(valor):
    if valor is None:
        return None

    texto = str(valor).strip().upper()

    if texto.startswith("#"):
        texto = texto[1:]

    if len(texto) == 8:
        texto = texto[2:]

    if len(texto) != 6:
        return None

    try:
        int(texto, 16)
    except ValueError:
        return None

    return texto


def _aplicar_tint(rgb, tint):
    if not tint:
        return rgb

    r, g, b = (int(rgb[i:i + 2], 16) for i in (0, 2, 4))

    def ajustar(color):
        if tint < 0:
            color = color * (1 + tint)
        else:
            color = color + (255 - color) * tint

        return max(0, min(255, int(round(color))))

    return f"{ajustar(r):02X}{ajustar(g):02X}{ajustar(b):02X}"


def _colores_tema(wb):
    if not wb.loaded_theme:
        return {}

    try:
        root = ET.fromstring(wb.loaded_theme)
    except Exception:
        return {}

    ns = {"a": "http://schemas.openxmlformats.org/drawingml/2006/main"}
    esquema = root.find(".//a:clrScheme", ns)

    if esquema is None:
        return {}

    nombres = [
        "lt1", "dk1", "lt2", "dk2",
        "accent1", "accent2", "accent3", "accent4",
        "accent5", "accent6", "hlink", "folHlink",
    ]
    colores = {}

    for indice, nombre in enumerate(nombres):
        nodo = esquema.find(f"a:{nombre}", ns)

        if nodo is None:
            continue

        srgb = nodo.find("a:srgbClr", ns)

        if srgb is not None and srgb.get("val"):
            colores[indice] = srgb.get("val")
            continue

        sys = nodo.find("a:sysClr", ns)

        if sys is not None and sys.get("lastClr"):
            colores[indice] = sys.get("lastClr")

    return colores


def es_amarillo(celda, wb, tema=None):
    relleno = celda.fill

    if relleno is None or relleno.fill_type is None:
        return False

    color = relleno.fgColor

    if color is None:
        return False

    rgb = None

    if color.type == "rgb":
        rgb = _rgb_hex(color.rgb)
    elif color.type == "indexed":
        indice = color.indexed

        if indice is not None and 0 <= indice < len(COLOR_INDEX):
            rgb = _rgb_hex(COLOR_INDEX[indice])
    elif color.type == "theme":
        if tema is None:
            tema = _colores_tema(wb)

        rgb = _rgb_hex(tema.get(color.theme))
    elif color.type == "auto":
        return False

    if rgb is None:
        return False

    if color.tint:
        rgb = _aplicar_tint(rgb, color.tint)

    r, g, b = (int(rgb[i:i + 2], 16) for i in (0, 2, 4))

    amarillo = (
        r >= 230
        and g >= 200
        and b <= 235
        and r >= g >= b
        and (r - b) >= 25
    )

    # Amarillo oscuro / dorado de las paletas de Excel.
    dorado = (
        r >= 230
        and 175 <= g <= 225
        and b <= 140
        and (r - b) >= 100
        and (g - b) >= 50
    )

    return bool(amarillo or dorado)


def _advertir(texto):
    try:
        st.warning(texto)
    except Exception:
        pass


def extraer_camion(texto):
    if texto is None or not str(texto).strip():
        return ""

    normalizado = unicodedata.normalize("NFKD", str(texto))
    normalizado = "".join(
        caracter
        for caracter in normalizado
        if not unicodedata.combining(caracter)
    )

    coincidencia = re.search(
        r"CAMION\s*(.+)",
        normalizado,
        flags=re.IGNORECASE,
    )

    if coincidencia:
        numeros = re.findall(r"\d+", coincidencia.group(1))

        if numeros:
            return ", ".join(f"Camión {numero}" for numero in numeros)

    numeros = re.findall(r"\d+", normalizado)

    if numeros:
        return f"Camión {numeros[0]}"

    return str(texto).strip()


def _nombres_unicos(valores):
    vistos = {}
    salida = []

    for indice, valor in enumerate(valores):
        nombre = str(valor).strip() if valor is not None else ""

        if not nombre:
            nombre = f"Columna {indice + 1}"

        base = nombre
        conteo = vistos.get(base, 0)

        if conteo:
            nombre = f"{base}.{conteo}"

        vistos[base] = conteo + 1
        salida.append(nombre)

    return salida


def _buscar_tabla_packing(wb):
    for hoja in wb.worksheets:
        for numero_fila, fila in enumerate(hoja.iter_rows(), start=1):
            valores = [celda.value for celda in fila]
            claves = [clave_columna(valor) for valor in valores]

            tiene_ean = any(
                clave in ("EAN", "EAN13")
                for clave in claves
            )
            tiene_conteo = any(
                "CONTEOACIEGAS" in clave
                for clave in claves
            )

            if tiene_ean and tiene_conteo:
                return hoja, numero_fila, _nombres_unicos(valores)

    return None, None, None


def leer_packing_excel(archivo):
    contenido = archivo.getvalue()
    wb = load_workbook(
        io.BytesIO(contenido),
        data_only=True,
    )

    hoja, fila_header, headers = _buscar_tabla_packing(wb)

    if hoja is None:
        raise ValueError(
            'No se encontró la tabla con EAN/EAN13 y '
            '"Conteo a ciegas".'
        )

    col_ean = None
    col_conteo = None

    for indice, header in enumerate(headers):
        clave = clave_columna(header)

        if clave == "EAN13":
            col_ean = indice
        elif clave == "EAN" and col_ean is None:
            col_ean = indice

        if "CONTEOACIEGAS" in clave:
            col_conteo = indice

    if col_ean is None:
        raise ValueError(
            "No se encontró la columna EAN/EAN13."
        )

    if col_conteo is None:
        raise ValueError(
            'No se encontró la columna "Conteo a ciegas".'
        )

    tema = _colores_tema(wb)
    filas = []

    for fila in hoja.iter_rows(min_row=fila_header + 1):
        valores = [celda.value for celda in fila]

        if col_ean >= len(valores):
            continue

        ean = valores[col_ean]

        if ean is None or not str(ean).strip():
            continue

        celda_conteo = (
            fila[col_conteo]
            if col_conteo < len(fila)
            else None
        )
        texto = ""

        if celda_conteo is not None:
            texto = str(celda_conteo.value or "").strip()

        amarillo = (
            es_amarillo(celda_conteo, wb, tema)
            if celda_conteo is not None
            else False
        )

        datos = {}

        for indice, header in enumerate(headers):
            datos[header] = (
                valores[indice]
                if indice < len(valores)
                else None
            )

        datos["Conteo a ciegas"] = texto

        if amarillo:
            camion = extraer_camion(texto)
            datos["Camion"] = camion or "Sin camión"
        else:
            datos["Camion"] = ""

        datos["_amarillo"] = amarillo
        filas.append(datos)

    df = pd.DataFrame(filas)

    if df.empty:
        raise ValueError(
            "El Packing List no tiene filas con EAN."
        )

    if not df["_amarillo"].any():
        con_texto = (
            df["Conteo a ciegas"]
            .fillna("")
            .astype(str)
            .str.strip()
            != ""
        )

        if con_texto.any():
            df.loc[con_texto, "Camion"] = (
                df.loc[con_texto, "Conteo a ciegas"]
                .map(extraer_camion)
            )
            _advertir(
                "No se detectó el color amarillo. "
                "Se usaron las filas con texto en "
                "'Conteo a ciegas'."
            )
        else:
            raise ValueError(
                'No se encontraron celdas amarillas en '
                '"Conteo a ciegas". Revisa que el color sea '
                "relleno de celda, no formato condicional."
            )

    return df.drop(columns=["_amarillo"])


def leer_packing_list(archivo, leer_archivo):
    nombre = archivo.name.lower()

    if nombre.endswith((".xlsx", ".xlsm")):
        return leer_packing_excel(archivo)

    df = leer_archivo(archivo)
    col_conteo = None

    for columna in df.columns:
        if "CONTEOACIEGAS" in clave_columna(columna):
            col_conteo = columna
            break

    if col_conteo is None:
        raise ValueError(
            'El Packing List debe tener la columna '
            '"Conteo a ciegas". Para detectar el color, '
            "súbelo en Excel (.xlsx)."
        )

    df[col_conteo] = (
        df[col_conteo]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    df["Camion"] = df[col_conteo].map(extraer_camion)
    df.loc[df[col_conteo] == "", "Camion"] = ""

    _advertir(
        "El CSV no conserva el color amarillo. "
        "Se usaron las filas con texto en "
        "'Conteo a ciegas'."
    )

    return df


def filtrar_amarillos(packing):
    datos = packing.copy()

    if "Camion" not in datos.columns:
        raise ValueError(
            "El Packing List no tiene la columna Camion. "
            "Vuelve a cargarlo desde el Excel original "
            "con la columna 'Conteo a ciegas'."
        )

    datos["Camion"] = (
        datos["Camion"]
        .fillna("")
        .astype(str)
        .str.strip()
    )
    datos = datos[datos["Camion"] != ""].copy()

    if datos.empty:
        raise ValueError(
            "No hay productos marcados en amarillo en "
            "'Conteo a ciegas'."
        )

    return datos