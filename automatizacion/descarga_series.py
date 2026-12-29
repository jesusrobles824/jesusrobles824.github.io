"""Descarga series del BCRA y las guarda en automatizacion/datos/ (un CSV por variable) para el sitio.

Fuentes:
  - series.xlsm del BCRA (base monetaria, reservas, depósitos, préstamos y tasas de interés)
  - diar_cer.xls del BCRA (CER)
  - diar_bas.xls del BCRA (depósitos del Gobierno en el BCRA, en pesos y en dólares)
  - anexo estadístico del mercado de cambios y balance cambiario del BCRA (series mensuales)
  - Serie_Historica_Spread_del_EMBI.xlsx del Banco Central de la República Dominicana (riesgo país, JP Morgan)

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

import numpy as np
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


# ---------------------------------------------------------------------------------------------
# Riesgo país (EMBI de JP Morgan)
# ---------------------------------------------------------------------------------------------
EMBI = ["https://cdn.bancentral.gov.do/documents/entorno-internacional/documents/Serie_Historica_Spread_del_EMBI.xlsx",
        "https://bcrdgdcprod.blob.core.windows.net/documents/entorno-internacional/documents/Serie_Historica_Spread_del_EMBI.xlsx"]
EMBI_COLUMNAS = {"argentina": "RIESGO_PAIS", "latino": "EMBI_LATINO"}


def bajar_url(url):
    r = requests.get(url, timeout=120, headers={"User-Agent": "Mozilla/5.0"})
    r.raise_for_status()
    if r.content[:2] != b"PK" and r.content[:4] != b"\xd0\xcf\x11\xe0":
        raise RuntimeError("la respuesta no es una planilla de Excel")
    return BytesIO(r.content)


def riesgo_pais():
    error = None
    for url in EMBI:
        try:
            df = pd.read_excel(bajar_url(url), sheet_name=0, header=None)
            break
        except Exception as e:
            error = e
    else:
        raise RuntimeError(error)
    fila = next(i for i in range(15) if any(normal(v) == "fecha" for v in df.iloc[i]))
    cab = {normal(v): c for c, v in enumerate(df.iloc[fila]) if pd.notna(v)}
    datos, hechas = df.iloc[fila + 1:], 0
    for titulo, nombre in EMBI_COLUMNAS.items():
        if titulo not in cab:
            print(f"AVISO {nombre}: no encontré la columna {titulo}. Queda el dato anterior.")
            continue
        serie = pd.DataFrame({"fecha": pd.to_datetime(datos[cab["fecha"]], errors="coerce"),
                              nombre: (pd.to_numeric(datos[cab[titulo]], errors="coerce") * 100).round(1)}).dropna()  # % -> pbs
        guardar(serie, nombre)
        hechas += 1
    return hechas


# ---------------------------------------------------------------------------------------------
# Depósitos del Gobierno en el BCRA: hoja Serie_diaria, columnas AF (pesos) y AG (dólares)
# ---------------------------------------------------------------------------------------------
def depositos_gobierno():
    df = pd.read_excel(bajar("diar_bas.xls"), sheet_name="Serie_diaria", header=None)
    fechas = pd.to_datetime(df[0].where(df[0].map(lambda v: hasattr(v, "year") or isinstance(v, str))),
                            dayfirst=True, errors="coerce")
    hechas = 0
    # nombre, columna, divisor para llevarla a millones, rango razonable del último dato (en millones)
    for nombre, col, div, lo, hi in [("DEPOSITOS_GOB_PESOS", 31, 1, 1e5, 5e8), ("DEPOSITOS_GOB_USD", 32, 1000, 1, 2e5)]:
        serie = pd.DataFrame({"fecha": fechas, nombre: (pd.to_numeric(df[col], errors="coerce") / div).round(2)}).dropna()
        serie = serie[serie[nombre].ne(0).cummax()]                    # sin los ceros anteriores al primer dato
        if serie.empty or not lo <= serie[nombre].iloc[-1] <= hi:
            print(f"AVISO {nombre}: la columna no tiene los valores esperados (¿cambió la planilla?). Queda el dato anterior.")
            continue
        guardar(serie, nombre)
        hechas += 1
    return hechas


# ---------------------------------------------------------------------------------------------
# Balance cambiario (mensual, millones de USD)
# Cada serie se reconoce por sus VALORES y no por su lugar en la planilla: se busca en todas las hojas
# la fila o columna que coincide con lo publicado en el informe del BCRA de octubre de 2026.
# Si el BCRA mueve filas u hojas la sigue encontrando, y si ninguna coincide no guarda nada.
# ---------------------------------------------------------------------------------------------
_M13 = pd.period_range("2025-10", "2026-10", freq="M")
_CONTROL = {
    "BC_CUENTA_CORRIENTE": [-2632, -1163, -1565, -981, -115, -103, 1584, 1877, 857, 413, 806, 1521, 2200],
    "BC_BIENES":           [-673, 535, 426, 2014, 1959, 1737, 2946, 4322, 3018, 4077, 3176, 3317, 3704],
    "BC_SERVICIOS":        [-1012, -559, -771, -946, -741, -522, -674, -802, -627, -900, -712, -1061, -884],
    "BC_INGRESO_PRIMARIO": [-949, -1131, -1243, -2069, -1322, -1335, -698, -1642, -1567, -2772, -1651, -722, -609],
    "BC_BILLETES_DIVISAS": [-5434, -1119, -1822, -2730, -2131, -1782, -2363, -1886, -2065, -3143, -2677, -2538, -3070],
    "BC_PRESTAMOS":        [327, 840, 969, 2105, 963, 1800, 1857, 2028, 466, 573, 1176, 930, 1229],
    "BC_IED":              [124, 76, 139, 197, 208, 161, 145, -798, -45, 29, -596, 131, -322],
    "BC_PERSONAS_HUMANAS": [-5068, -1596, -2793, -3146, -2552, -2470, -3199, -2667, -2821, -4124, -3366, -3410, -3505],
}
CONTROL = {k: dict(zip(_M13, v)) for k, v in _CONTROL.items()}
_M3 = [pd.Period(p, "M") for p in ("2026-07", "2026-09", "2026-10")]
CONTROL["BC_EXPORTACIONES"] = dict(zip(_M3, [10074, 9534, 9448]))
CONTROL["BC_IMPORTACIONES"] = dict(zip(_M3, [5997, 6217, 5744]))
_MES = {m: i for i, m in enumerate(["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"], 1)}
_MES["set"] = 9


def _mes(v):
    t = normal(v).strip(" .*")
    return _MES.get(t[:3]) if re.fullmatch(r"[a-z]{3,10}", t) and t[:3] in _MES else None


def _anio(v):
    m = re.fullmatch(r"((?:19|20)\d\d)(?:\.0)?", str(v).strip())
    return int(m[1]) if m else None


def _periodo(v):
    """Mes de una celda: fecha de Excel o texto del tipo oct-26, octubre 2026, 2026-10, 10/2026."""
    if v is None or isinstance(v, (int, float)):
        return None
    if hasattr(v, "year"):
        return None if pd.isna(v) else pd.Period(year=v.year, month=v.month, freq="M")
    t = normal(v)
    m = re.fullmatch(r"([a-z]{3,10})[ .\-/]*(?:de )?[ '\-/]*(\d{4}|\d{2})[ *]*", t)
    if m and m[1][:3] in _MES:
        a = int(m[2])
        return pd.Period(year=a + 2000 if a < 100 else a, month=_MES[m[1][:3]], freq="M")
    m = re.match(r"(20\d\d)[-/](\d{1,2})(?!\d)", t) or re.fullmatch(r"(\d{1,2})[-/](20\d\d)", t)
    if m:
        a, b = sorted((int(m[1]), int(m[2])), reverse=True)
        return pd.Period(year=a, month=b, freq="M") if 1 <= b <= 12 else None
    return None


def _bloques(M):
    """Filas de la matriz con meses: devuelve tramos [(posición, mes), ...] en orden creciente."""
    lineas = []
    anios = [[_anio(v) for v in fila] for fila in M[:, :]] if len(M) <= 400 else []
    for i, fila in enumerate(M):
        per = [_periodo(v) for v in fila]
        if sum(p is not None for p in per) < 12:
            meses = [_mes(v) for v in fila]
            if sum(m is not None for m in meses) < 12:
                continue
            per = [None] * len(fila)
            for k in (i - 1, i - 2, i + 1):                            # el año, en una fila vecina (celdas combinadas)
                if 0 <= k < len(anios) and any(anios[k]):
                    a = None
                    for j, m in enumerate(meses):
                        a = anios[k][j] or a
                        if m and a:
                            per[j] = pd.Period(year=a, month=m, freq="M")
                    break
        tramo = []
        for j, p in enumerate(per):
            if p is None:
                continue
            if tramo and p <= tramo[-1][1]:
                lineas.append(tramo)
                tramo = []
            tramo.append((j, p))
        lineas.append(tramo)
    return [t for t in lineas if len(t) >= 12]


def _numeros(M):
    return pd.DataFrame(M).apply(pd.to_numeric, errors="coerce").to_numpy(dtype=float)


def balance_cambiario(fuente=None):
    hojas = pd.read_excel(fuente or bajar("informes/anexo-estadistico-mercado-cambios-balance-cambiario.xlsx"),
                          sheet_name=None, header=None)
    mejor = {}                                                         # nombre -> (aciertos, largo, hoja, serie)
    for hoja, df in hojas.items():
        A = df.astype(object).where(df.notna(), None).to_numpy()
        for M in (A, A.T):                                             # los meses pueden ir en una fila o en una columna
            if M.shape[1] < 12:
                continue
            tramos = _bloques(M)
            N = _numeros(M) if tramos else None
            for tramo in tramos:
                pos = {p: j for j, p in tramo}
                for nombre, control in CONTROL.items():
                    meses = [p for p in control if p in pos]
                    minimo = 3 if len(control) == 3 else 10
                    if len(meses) < minimo:
                        continue
                    ref = np.array([control[p] for p in meses], float)
                    X = N[:, [pos[p] for p in meses]]
                    tol = np.maximum(np.abs(ref) * .03, 12)            # margen para revisiones del BCRA
                    for esc in (1, -1, 1e-3, -1e-3, 1e-6, -1e-6):
                        ok = (np.abs(X * esc - ref) <= tol).sum(axis=1)
                        i = int(ok.argmax())
                        clave = (int(ok[i]), len(tramo))
                        if ok[i] >= minimo and clave > mejor.get(nombre, ((0, 0),))[0]:
                            v = [N[i, j] * esc for j, _ in tramo]
                            mejor[nombre] = (clave, hoja, pd.DataFrame(
                                {"fecha": [p.to_timestamp() for _, p in tramo], nombre: np.round(v, 2)}).dropna())
    for nombre in CONTROL:
        if nombre in mejor:
            print(f"  (hoja {mejor[nombre][1]})", end=" ")
            guardar(mejor[nombre][2], nombre)
        else:
            print(f"AVISO {nombre}: ninguna fila del anexo coincide con los valores publicados. No se actualiza.")
    if not mejor:
        print("  Hojas del anexo:", ", ".join(f"{h} {d.shape}" for h, d in hojas.items()))
    return len(mejor)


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
    otras = [] if a.sin_cer else [("CER", cer)]
    otras += [("riesgo país", riesgo_pais), ("depósitos del Gobierno", depositos_gobierno), ("balance cambiario", balance_cambiario)]
    for nombre, funcion in otras:                                      # si una fuente falla, las demás siguen
        try:
            total += funcion() or 1
        except Exception as e:
            print(f"AVISO {nombre}: no se pudo actualizar ({e}). Queda el dato anterior.")
    if total == 0:
        raise SystemExit("No se pudo actualizar ninguna serie.")
