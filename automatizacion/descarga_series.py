"""Descarga series del BCRA y las guarda en automatizacion/datos/ (un CSV por variable) para el sitio.

Fuentes:
  - series.xlsm del BCRA (base monetaria, reservas, depósitos, préstamos y tasas de interés)
  - diar_cer.xls del BCRA (CER)

Lo corre GitHub Actions todos los días (.github/workflows/actualizar_series.yml).
A mano:  python automatizacion/descarga_series.py
Con un series.xlsm ya bajado:  python automatizacion/descarga_series.py --archivo series.xlsm
Necesita:  pip install pandas requests openpyxl xlrd

Cada columna se busca por el texto de su encabezado (fila 9 de cada hoja), así que si el BCRA
agrega o mueve columnas el script la sigue encontrando. Si una no aparece, avisa y sigue.
Para sumar una variable: agregá una línea en SERIES y su línea en automatizacion/series.txt.
"""
import argparse
import re
import unicodedata
from io import BytesIO
from pathlib import Path

import pandas as pd
import requests

CARPETA = Path(__file__).resolve().parent
DATOS = CARPETA / "datos"
BCRA = "https://www.bcra.gob.ar/archivos/Pdfs/PublicacionesEstadisticas/"

# archivo CSV, hoja de series.xlsm, textos que tiene que tener el encabezado de la columna
SERIES = [
    ("A3500",              "RESERVAS",         ["tipo de cambio"]),
    ("RESERVAS",           "RESERVAS",         ["stock de reservas", "total"]),
    ("COMPRA_DIVISAS",     "RESERVAS",         ["variaciones diarias", "compra de divisas"]),
    ("TAMAR",              "TASAS DE MERCADO", ["tamar", "bancos privados", "tna"]),
    ("BADLAR",             "TASAS DE MERCADO", ["badlar", "bancos privados", "tna"]),
    ("TASA_PF_PERSONAS",   "TASAS DE MERCADO", ["plazos fijos", "en pesos", "personas humanas"]),
    ("TASA_CALL",          "TASAS DE MERCADO", ["call en pesos", "total", "tasa"]),
    ("TASA_PASES",         "TASAS DE MERCADO", ["pases", "entre terceros", "1 dia"]),
    ("TASA_PERSONALES",    "TASAS DE MERCADO", ["prestamos personales", "tna"]),
    ("TASA_ADELANTOS",     "TASAS DE MERCADO", ["adelantos", "tna"]),
    ("BASE_MONETARIA",     "BASE MONETARIA",   ["saldos diarios", "base monetaria - total"]),
    ("CIRCULANTE_PUBLICO", "BASE MONETARIA",   ["saldos diarios", "base monetaria - circulacion", "poder del publico"]),
    ("M2_PRIVADO",         "DEPOSITOS",        ["m2 transaccional"]),
    ("DEPOSITOS_TOTALES",  "DEPOSITOS",        ["depositos totales", "totales"]),
    ("DEPOSITOS_PRIVADOS", "DEPOSITOS",        ["depositos totales", "sector privado"]),
    ("PLAZO_FIJO_PRIVADO", "DEPOSITOS",        ["pasivos sector privado en pesos", "plazo fijo no ajustable"]),
    ("DEPOSITOS_USD",      "DEPOSITOS",        ["depositos en dolares (expresados en dolares)", "sector privado"]),
    ("PRESTAMOS_PESOS",    "PRESTAMOS",        ["prestamos al sector privado", "total", "pesos"]),
    ("PRESTAMOS_USD",      "PRESTAMOS",        ["prestamos al sector privado", "total", "dolares"]),
    ("PREST_PERSONALES",   "PRESTAMOS",        ["en pesos", "personales"]),
    ("PREST_TARJETAS",     "PRESTAMOS",        ["en pesos", "tarjetas"]),
    ("PREST_HIPOTECARIOS", "PRESTAMOS",        ["en pesos", "hipotecarios"]),
]
# Columnas que no sirven aunque coincidan los textos (variaciones o montos en vez de saldos/tasas)
EXCLUIR = {
    "TASA_CALL": ["monto"],
    "TASA_PASES": ["monto"],
    "DEPOSITOS_TOTALES": ["sector privado"],
    "PRESTAMOS_PESOS": ["dolares", "millones de pesos"],
    "PRESTAMOS_USD": ["millones de pesos", "en pesos"],
}


def normal(t):
    t = unicodedata.normalize("NFKD", str(t)).encode("ascii", "ignore").decode().lower()
    return re.sub(r"\s+", " ", t).strip()


def bajar(archivo):
    r = requests.get(BCRA + archivo, timeout=120, headers={"User-Agent": "Mozilla/5.0"})
    r.raise_for_status()
    return BytesIO(r.content)


def columna(encabezados, nombre, textos):
    """Primera columna cuyo encabezado contiene todos los textos (y ninguno de los excluidos)."""
    fuera = [t for t in EXCLUIR.get(nombre, []) if not any(t in x for x in textos)]
    for j, h in enumerate(encabezados):
        h = normal(h)
        if all(t in h for t in textos) and not any(t in h for t in fuera):
            return j
    return None


def desde_series_xlsm(fuente):
    hojas = {}
    hechas = 0
    for nombre, hoja, textos in SERIES:
        try:
            if hoja not in hojas:
                hojas[hoja] = pd.read_excel(fuente, sheet_name=hoja, header=None)
            df = hojas[hoja]
            # encabezado de cada columna: las filas 4 a 9 de la hoja unidas
            enc = [" - ".join(str(v) for v in df.iloc[3:9, k].tolist() if pd.notna(v)) for k in range(df.shape[1])]
            j = columna(enc, nombre, textos)
            if j is None:
                print(f"AVISO {nombre}: no encontré la columna en la hoja {hoja}. Queda el dato anterior.")
                continue
            datos = df.iloc[9:]
            tipo = [k for k, h in enumerate(df.iloc[3].tolist()) if "tipo de serie" in normal(h)]
            if tipo:  # solo datos diarios (la hoja también trae promedios y variaciones mensuales)
                datos = datos[datos[tipo[0]].astype(str).str.strip() == "D"]
            serie = pd.DataFrame({"fecha": pd.to_datetime(datos[0], errors="coerce"),
                                  nombre: pd.to_numeric(datos[j], errors="coerce")}).dropna()
            guardar(serie, nombre)
            hechas += 1
        except Exception as e:
            print(f"AVISO {nombre}: {e}. Queda el dato anterior.")
    return hechas


def cer():
    df = pd.read_excel(bajar("diar_cer.xls"), skiprows=26).iloc[:, :2]
    df.columns = ["fecha", "CER"]
    df["fecha"] = pd.to_datetime(df["fecha"], dayfirst=True, errors="coerce")
    df["CER"] = pd.to_numeric(df["CER"], errors="coerce")
    guardar(df.dropna(), "CER")


def guardar(df, nombre):
    df = df.drop_duplicates("fecha").sort_values("fecha")
    df.to_csv(DATOS / f"{nombre}.csv", index=False, date_format="%Y-%m-%d")
    u = df.iloc[-1]
    print(f"{nombre:20} {len(df):6} datos, último {u['fecha']:%d/%m/%Y} = {u.iloc[1]:,.4f}")


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("--archivo", help="series.xlsm ya descargado (si no, se baja del BCRA)")
    ap.add_argument("--sin-cer", action="store_true", help="no descargar el CER")
    a = ap.parse_args()
    DATOS.mkdir(exist_ok=True)
    total = 0
    try:
        total += desde_series_xlsm(a.archivo or bajar("series.xlsm"))
    except Exception as e:
        print(f"AVISO series.xlsm: no se pudo descargar ({e}).")
    if not a.sin_cer:
        try:
            cer()
            total += 1
        except Exception as e:
            print(f"AVISO CER: no se pudo actualizar ({e}). Queda el dato anterior.")
    if total == 0:
        raise SystemExit("No se pudo actualizar ninguna serie.")
