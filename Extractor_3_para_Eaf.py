# -*- coding: utf-8 -*-
"""
ELAN (.eaf) -> Excel (.xlsx) con interfaz grafica simple

Funciones:
- Palabras por intervención
- Duración (s) y Palabras/segundo
- Silencios/solapes globales e intra-hablante
- Resúmenes por hablante y de silencios

Salida:
- Hojas 'conteo', 'resumen', 'silencios_global', 'silencios_hablante', 'resumen_silencios'
  (según el modo elegido)

Requisitos (para ejecutar como .py):
    pip install pandas openpyxl
"""

import argparse
import re
import threading
import xml.etree.ElementTree as ET
from pathlib import Path
import pandas as pd


# ==========================
# 1) Utilidades de texto
# ==========================

_WORD_RE = re.compile(r"[A-Za-zÁÉÍÓÚÜÑáéíóúüñÇçÀÈÌÒÙàèìòùïëöäâêîôûýÿ]+", re.UNICODE)
_INLINE_TAG_RE = re.compile(r"<[^>]+>")
_PHENOMENON_RE = re.compile(r"<[^<>]+/>")
_WS_RE = re.compile(r"\s+")

def limpiar_texto(texto: str) -> str:
    if not texto:
        return ""
    texto = _INLINE_TAG_RE.sub(" ", texto)
    texto = _WS_RE.sub(" ", texto).strip()
    return texto

def contar_palabras(texto: str) -> int:
    if not texto:
        return 0
    return len(_WORD_RE.findall(texto))

def limpiar_codigo(texto: str) -> str:
    """
    Limpia espacios pero CONSERVA etiquetas tipo <P_D/> o <I t="i"><T/></I>.
    (No usa _INLINE_TAG_RE a propósito.)
    """
    if not texto:
        return ""
    return _WS_RE.sub(" ", texto).strip()

def extraer_fenomenos(valores) -> list:
    """
    Extrae codigos de fenomenos de una o varias anotaciones An_int.

    Normalmente vienen como etiquetas autocerradas: <P_D/>, <S_H/>, <P_T/>.
    Si una anotacion trae otro codigo no vacio sin ese patron, se conserva como
    codigo completo para no perder informacion.
    """
    fenomenos = []
    for valor in valores or []:
        valor = limpiar_codigo(str(valor))
        if not valor:
            continue
        encontrados = _PHENOMENON_RE.findall(valor)
        if encontrados:
            fenomenos.extend(encontrados)
        else:
            fenomenos.append(valor)
    return list(dict.fromkeys(fenomenos))


# ==========================
# 2) Parseo de ELAN (.eaf)
# ==========================

def parsear_time_slots(root):
    """Devuelve dict {TIME_SLOT_ID: TIME_VALUE (ms o None)}."""
    ts_map = {}
    time_order = root.find("TIME_ORDER")
    if time_order is not None:
        for ts in time_order.findall("TIME_SLOT"):
            ts_id = ts.get("TIME_SLOT_ID")
            val = ts.get("TIME_VALUE")
            ts_map[ts_id] = int(val) if val is not None else None
    return ts_map

def iter_anotaciones_por_inicio(root, ling_types=("Int_turno", "An_int")):
    """
    Recorre tiers cuyos LINGUISTIC_TYPE_REF esté en ling_types y produce dicts con:
    Hablante, LingType, TIER_ID, Inicio (ms), Fin (ms), Valor
    """
    ts_map = parsear_time_slots(root)

    for tier in root.findall("TIER"):
        lt = tier.get("LINGUISTIC_TYPE_REF")
        if lt not in set(ling_types):
            continue

        participant = tier.get("PARTICIPANT")
        tier_id = tier.get("TIER_ID")

        for ann in tier.findall("ANNOTATION"):
            aln = ann.find("ALIGNABLE_ANNOTATION")
            if aln is None:
                continue

            ts1 = aln.get("TIME_SLOT_REF1")
            ts2 = aln.get("TIME_SLOT_REF2")
            t1_ms = ts_map.get(ts1)
            t2_ms = ts_map.get(ts2)

            val_el = aln.find("ANNOTATION_VALUE")
            raw_text = (val_el.text or "") if val_el is not None else ""
            val = limpiar_codigo(raw_text)

            yield {
                "Hablante": participant,
                "LingType": lt,
                "TIER_ID": tier_id,
                "Inicio (ms)": t1_ms,
                "Fin (ms)": t2_ms,
                "Valor": val,
            }


def construir_indice_por_inicio(root) -> dict:
    """
    Devuelve un índice:
      idx[(hablante, inicio_ms)] = {
          "Int_turno": [vals...],
          "An_int": [vals...]
      }
    """
    idx = {}

    for row in iter_anotaciones_por_inicio(root, ling_types=("Int_turno", "An_int")):
        habl = row["Hablante"]
        ini = row["Inicio (ms)"]
        if habl is None or ini is None:
            continue

        key = (habl, ini)
        idx.setdefault(key, {"Int_turno": [], "An_int": []})

        lt = row["LingType"]
        val = row["Valor"]

        if lt == "Int_turno":
            if val:  # guardamos solo si no está vacío
                idx[key]["Int_turno"].append(val)
        elif lt == "An_int":
            if val:
                idx[key]["An_int"].append(val)

    # orden estable para que Análisis_1/2 sea consistente (siempre igual)
    for key in idx:
        idx[key]["Int_turno"] = list(dict.fromkeys(idx[key]["Int_turno"]))  # dedup preservando orden
        idx[key]["An_int"] = list(dict.fromkeys(idx[key]["An_int"]))

    return idx


def iter_intervenciones(root):
    """
    Recorre TIERs con LINGUISTIC_TYPE_REF='phon' y devuelve dicts con:
    Hablante, Intervención, Texto, Tipo_intervención, Análisis_1, Análisis_2, Análisis,
    N.º palabras, Duración (s), Palabras/segundo, TIER_ID, Inicio (ms), Fin (ms), Duración (ms)

    Vincula Tipo/Análisis por coincidencia de:
      - Hablante (PARTICIPANT)
      - Inicio (ms) (TIME_VALUE resuelto desde TIME_SLOT_REF1)
    """
    ts_map = parsear_time_slots(root)
    idx_extra = construir_indice_por_inicio(root)  # (Hablante, Inicio_ms) -> {"Int_turno":[...], "An_int":[...]}

    for tier in root.findall("TIER"):
        if tier.get("LINGUISTIC_TYPE_REF") != "phon":
            continue

        participant = tier.get("PARTICIPANT")
        tier_id = tier.get("TIER_ID")

        for ann in tier.findall("ANNOTATION"):
            aln = ann.find("ALIGNABLE_ANNOTATION")
            if aln is None:
                continue

            ann_id = aln.get("ANNOTATION_ID")
            ts1 = aln.get("TIME_SLOT_REF1")
            ts2 = aln.get("TIME_SLOT_REF2")
            t1_ms = ts_map.get(ts1)
            t2_ms = ts_map.get(ts2)

            val_el = aln.find("ANNOTATION_VALUE")
            raw_text = (val_el.text or "") if val_el is not None else ""
            text = limpiar_texto(raw_text)

            dur_ms = (t2_ms - t1_ms) if (t1_ms is not None and t2_ms is not None) else None
            n_pal = contar_palabras(text)
            inicio_s = round(t1_ms / 1000, 3) if (t1_ms is not None) else None
            fin_s = round(t2_ms / 1000, 3) if (t2_ms is not None) else None
            dur_s = round(dur_ms / 1000, 3) if (dur_ms is not None) else None
            wps = round(n_pal / dur_s, 3) if (dur_s and dur_s > 0) else None

            # --- Vinculación por (Hablante, Inicio (ms))
            extras = idx_extra.get((participant, t1_ms), {"Int_turno": [], "An_int": []})

            tipo_vals = extras.get("Int_turno", []) or []
            an_vals = extras.get("An_int", []) or []
            fenomenos = extraer_fenomenos(an_vals)

            tipo = " | ".join(tipo_vals) if tipo_vals else ""
            analisis_1 = an_vals[0] if len(an_vals) >= 1 else ""
            if len(an_vals) <= 2:
                analisis_2 = an_vals[1] if len(an_vals) == 2 else ""
            else:
                # si hay más de 2, el resto se concatena en la 3ª columna
                analisis_2 = " | ".join(an_vals[1:])

            yield {
                "Hablante": participant,
                "Intervención": ann_id,
                "Texto": text,
                "Tipo_intervención": tipo,
                "Análisis_1": analisis_1,
                "Análisis_2": analisis_2,
                "Análisis": an_vals,
                "Fenómenos": fenomenos,
                "N.º palabras": n_pal,
                "Duración (s)": dur_s,
                "Palabras/segundo": wps,
                "TIER_ID": tier_id,
                "Inicio (ms)": t1_ms,
                "Inicio (s)": inicio_s,
                "Fin (ms)": t2_ms,
                "Fin (s)": fin_s,
                "Duración (ms)": dur_ms,
            }


# ==========================
# 3) Cálculo de silencios
# ==========================

def _add_seconds_columns(df, mapping_ms_to_s):
    """Crea columnas en segundos según mapping {'col_ms': 'col_s'}."""
    for ms_col, s_col in mapping_ms_to_s.items():
        if ms_col in df.columns:
            df[s_col] = (df[ms_col] / 1000).round(3)

def filtrar_columnas_tiempo(df: pd.DataFrame, unidades: str) -> pd.DataFrame:
    """Conserva columnas de tiempo en ms, segundos o ambos."""
    if unidades == "ambos":
        return df
    if unidades == "ms":
        quitar = [col for col in df.columns if "(s)" in col or col.endswith("_s")]
    elif unidades == "segundos":
        quitar = [col for col in df.columns if "(ms)" in col or col.endswith("_ms")]
    else:
        raise ValueError("Unidades no validas. Usa 'ms', 'segundos' o 'ambos'.")
    return df.drop(columns=quitar, errors="ignore")

def columnas_tiempo(nombre: str, unidades: str) -> list:
    """Devuelve columnas para una magnitud con variantes (ms), (s), o ambas."""
    cols = []
    if unidades in {"ms", "ambos"}:
        cols.append(f"{nombre} (ms)")
    if unidades in {"segundos", "ambos"}:
        cols.append(f"{nombre} (s)")
    return cols

def _calcular_eventos_silencios(df: pd.DataFrame, por_hablante: bool) -> pd.DataFrame:
    """Devuelve una fila por silencio o solapamiento entre dos turnos consecutivos."""
    base = df.dropna(subset=["Inicio (ms)", "Fin (ms)"]).copy()
    if base.empty:
        return pd.DataFrame()

    if por_hablante:
        base.sort_values(by=["Hablante", "Inicio (ms)", "Fin (ms)"], inplace=True, kind="stable")
        grupo = base.groupby("Hablante", dropna=False)
        siguiente = grupo[["Hablante", "Intervención", "Inicio (ms)", "Fin (ms)"]].shift(-1)
        ambito = "Mismo hablante"
    else:
        base.sort_values(by=["Inicio (ms)", "Fin (ms)"], inplace=True, kind="stable")
        base.reset_index(drop=True, inplace=True)
        siguiente = base[["Hablante", "Intervención", "Inicio (ms)", "Fin (ms)"]].shift(-1)
        ambito = "Global"

    pares = pd.DataFrame({
        "Ámbito": ambito,
        "Hablante anterior": base["Hablante"],
        "Intervención anterior": base["Intervención"],
        "Fin anterior (ms)": base["Fin (ms)"],
        "Hablante siguiente": siguiente["Hablante"],
        "Intervención siguiente": siguiente["Intervención"],
        "Inicio siguiente (ms)": siguiente["Inicio (ms)"],
    })
    pares.dropna(subset=["Inicio siguiente (ms)"], inplace=True)
    if pares.empty:
        return pd.DataFrame()

    diferencia_ms = pares["Inicio siguiente (ms)"] - pares["Fin anterior (ms)"]
    pares["Tipo evento"] = diferencia_ms.apply(
        lambda valor: "Silencio" if valor > 0 else ("Solapamiento" if valor < 0 else "Sin pausa")
    )
    pares["Duración evento (ms)"] = diferencia_ms.abs()
    pares = pares[pares["Duración evento (ms)"] > 0].copy()
    if pares.empty:
        return pd.DataFrame()

    pares["Inicio evento (ms)"] = pares[["Fin anterior (ms)", "Inicio siguiente (ms)"]].min(axis=1)
    pares["Fin evento (ms)"] = pares[["Fin anterior (ms)", "Inicio siguiente (ms)"]].max(axis=1)
    _add_seconds_columns(pares, {
        "Fin anterior (ms)": "Fin anterior (s)",
        "Inicio siguiente (ms)": "Inicio siguiente (s)",
        "Inicio evento (ms)": "Inicio evento (s)",
        "Fin evento (ms)": "Fin evento (s)",
        "Duración evento (ms)": "Duración evento (s)",
    })

    return pares[[
        "Ámbito",
        "Tipo evento",
        "Duración evento (ms)", "Duración evento (s)",
        "Inicio evento (ms)", "Inicio evento (s)",
        "Fin evento (ms)", "Fin evento (s)",
        "Hablante anterior", "Intervención anterior",
        "Fin anterior (ms)", "Fin anterior (s)",
        "Hablante siguiente", "Intervención siguiente",
        "Inicio siguiente (ms)", "Inicio siguiente (s)",
    ]]

def calcular_silencios_global(df: pd.DataFrame) -> pd.DataFrame:
    """Silencios/solapes globales, una fila por evento real."""
    return _calcular_eventos_silencios(df, por_hablante=False)

def calcular_silencios_intra_hablante(df: pd.DataFrame) -> pd.DataFrame:
    """Silencios/solapes entre turnos consecutivos del mismo hablante, una fila por evento real."""
    return _calcular_eventos_silencios(df, por_hablante=True)

def _agregar_eventos_por_hablante(eventos: pd.DataFrame, hablante_col: str, sufijo: str) -> pd.DataFrame:
    if eventos.empty:
        return pd.DataFrame(columns=["Hablante"])

    partes = []
    for tipo, prefijo in [("Silencio", "silencios"), ("Solapamiento", "solapamientos")]:
        filtrado = eventos[eventos["Tipo evento"] == tipo]
        if filtrado.empty:
            continue
        agg = (
            filtrado.groupby(hablante_col, dropna=False)
            .agg(
                **{
                    f"N {prefijo} {sufijo}": ("Duración evento (s)", "count"),
                    f"Total {prefijo} {sufijo} (s)": ("Duración evento (s)", "sum"),
                    f"Media {prefijo} {sufijo} (s)": ("Duración evento (s)", "mean"),
                    f"Máximo {prefijo} {sufijo} (s)": ("Duración evento (s)", "max"),
                }
            )
            .reset_index()
            .rename(columns={hablante_col: "Hablante"})
        )
        partes.append(agg)

    if not partes:
        return pd.DataFrame(columns=["Hablante"])

    out = partes[0]
    for parte in partes[1:]:
        out = out.merge(parte, on="Hablante", how="outer")
    return out

def resumen_silencios_por_hablante(df_conteo: pd.DataFrame, silencios_global: pd.DataFrame) -> pd.DataFrame:
    """Agrega por hablante los eventos antes y despues de sus intervenciones."""
    resumen = (
        df_conteo.groupby("Hablante", dropna=False)
        .size()
        .rename("n_intervenciones")
        .reset_index()
    )
    antes = _agregar_eventos_por_hablante(silencios_global, "Hablante siguiente", "antes")
    despues = _agregar_eventos_por_hablante(silencios_global, "Hablante anterior", "después")

    for extra in [antes, despues]:
        if not extra.empty:
            resumen = resumen.merge(extra, on="Hablante", how="left")

    resumen = resumen.fillna(0).round(3)
    for col in resumen.columns:
        if col.startswith("N ") or col == "n_intervenciones":
            resumen[col] = resumen[col].astype(int)

    return resumen

def construir_columnas_fenomenos(df: pd.DataFrame) -> tuple[pd.DataFrame, list]:
    """
    Añade una columna 0/1 por cada fenomeno encontrado en las anotaciones An_int.

    Devuelve una copia del DataFrame y la lista de columnas creadas, en orden
    alfabetico para que el Excel sea estable entre ejecuciones.
    """
    out = df.copy()
    fenomenos = sorted({
        fenomeno
        for lista in out.get("Fenómenos", pd.Series(dtype=object))
        for fenomeno in (lista or [])
    })

    for fenomeno in fenomenos:
        out[fenomeno] = out["Fenómenos"].apply(lambda vals, f=fenomeno: int(f in (vals or [])))

    return out, fenomenos

def columnas_conteo(base_cols: list, formato: str, fenomenos: list | None = None) -> list:
    """Inserta columnas de analisis o de fenomenos despues de Tipo_intervención."""
    fenomenos = fenomenos or []
    if formato == "fenomenos":
        extra_cols = fenomenos
    else:
        extra_cols = ["Análisis_1", "Análisis_2"]

    return (
        ["Hablante", "Intervención", "Texto", "Tipo_intervención"]
        + extra_cols
        + base_cols
    )

def ruta_excel_disponible(ruta: Path) -> Path:
    """
    Devuelve la ruta original si se puede sobrescribir.
    Si Windows la tiene bloqueada, busca una variante con sufijo _2, _3, etc.
    """
    if not ruta.exists():
        return ruta

    try:
        with ruta.open("a+b"):
            return ruta
    except PermissionError:
        for i in range(2, 1000):
            candidata = ruta.with_name(f"{ruta.stem}_{i}{ruta.suffix}")
            if not candidata.exists():
                return candidata
            try:
                with candidata.open("a+b"):
                    return candidata
            except PermissionError:
                continue

    raise PermissionError(f"No se encontro una ruta disponible para guardar cerca de {ruta}")

def preparar_resumen_silencios(resumen: pd.DataFrame, unidades: str) -> pd.DataFrame:
    """Adapta las columnas agregadas de resumen_silencios a ms, segundos o ambos."""
    out = resumen.copy()
    cols_s = [col for col in out.columns if col.endswith(" (s)")]

    if unidades in {"ms", "ambos"}:
        for col in cols_s:
            out[col[:-4] + " (ms)"] = (out[col] * 1000).round(0)

    if unidades == "ms":
        out.drop(columns=cols_s, inplace=True)
    elif unidades == "segundos":
        pass
    elif unidades != "ambos":
        raise ValueError("Unidades no validas. Usa 'ms', 'segundos' o 'ambos'.")

    if unidades == "ambos":
        orden = ["Hablante", "n_intervenciones"]
        for col in cols_s:
            orden.extend([col[:-4] + " (ms)", col])
        conteos = [col for col in out.columns if col.startswith("N ")]
        orden = ["Hablante", "n_intervenciones"] + conteos + [
            col for col in orden if col not in {"Hablante", "n_intervenciones"}
        ]
        return out.reindex(columns=orden)

    return out

def contar_intervenciones_por_minuto(df: pd.DataFrame, unidades: str) -> pd.DataFrame:
    """
    Cuenta intervenciones por minuto usando solo el minuto en el que empiezan.

    Una intervencion que empieza en el minuto 1 y termina en el 3 cuenta solo
    en el minuto 1.
    """
    base = df.dropna(subset=["Inicio (ms)"]).copy()
    if base.empty:
        return pd.DataFrame()

    base["Minuto"] = (base["Inicio (ms)"] // 60000).astype(int) + 1
    max_minuto = int(base["Minuto"].max())
    minutos = pd.DataFrame({"Minuto": range(1, max_minuto + 1)})
    minutos["Inicio minuto (ms)"] = (minutos["Minuto"] - 1) * 60000
    minutos["Fin minuto (ms)"] = minutos["Minuto"] * 60000
    minutos["Inicio minuto (s)"] = (minutos["Inicio minuto (ms)"] / 1000).round(3)
    minutos["Fin minuto (s)"] = (minutos["Fin minuto (ms)"] / 1000).round(3)

    total = (
        base.groupby("Minuto", dropna=False)
        .size()
        .rename("Total intervenciones")
        .reset_index()
    )
    out = minutos.merge(total, on="Minuto", how="left")
    out["Total intervenciones"] = out["Total intervenciones"].fillna(0).astype(int)

    por_hablante = (
        base.pivot_table(index="Minuto", columns="Hablante", values="Intervención", aggfunc="count", fill_value=0)
        .reset_index()
    )
    por_hablante.columns = [
        "Minuto" if col == "Minuto" else f"Hablante {col}"
        for col in por_hablante.columns
    ]
    out = out.merge(por_hablante, on="Minuto", how="left").fillna(0)

    hablante_cols = [col for col in out.columns if col.startswith("Hablante ")]
    for col in hablante_cols:
        out[col] = out[col].astype(int)

    cols = ["Minuto"]
    cols += columnas_tiempo("Inicio minuto", unidades)
    cols += columnas_tiempo("Fin minuto", unidades)
    cols += ["Total intervenciones"] + hablante_cols
    return out[cols]

def ajustar_hojas_excel(writer):
    """Mejora la legibilidad básica: filtros, fila superior fija y anchos útiles."""
    from openpyxl.utils import get_column_letter
    from openpyxl.styles import Font, PatternFill

    header_fill = PatternFill("solid", fgColor="D9EAF7")
    for hoja in writer.sheets.values():
        if hoja.max_row < 1 or hoja.max_column < 1:
            continue
        hoja.freeze_panes = "A2"
        hoja.auto_filter.ref = hoja.dimensions

        for celda in hoja[1]:
            celda.font = Font(bold=True)
            celda.fill = header_fill

        for col_idx, columna in enumerate(hoja.iter_cols(), start=1):
            ancho = 0
            for celda in columna:
                if celda.value is None:
                    continue
                ancho = max(ancho, len(str(celda.value)))
            hoja.column_dimensions[get_column_letter(col_idx)].width = min(max(ancho + 2, 12), 55)

# ==========================
# 4) Núcleo de exportación
# ==========================

def procesar_archivo(ruta_eaf: Path, modo: str, formato: str = "analisis", unidades: str = "ambos"):
    """
    modo in {"Palabras", "Duración", "Silencios", "Todo"}
    formato in {"analisis", "fenomenos"}
    unidades in {"ms", "segundos", "ambos"}
    """
    if formato not in {"analisis", "fenomenos"}:
        raise ValueError("Formato no valido. Usa 'analisis' o 'fenomenos'.")
    if unidades not in {"ms", "segundos", "ambos"}:
        raise ValueError("Unidades no validas. Usa 'ms', 'segundos' o 'ambos'.")

    # Parse
    tree = ET.parse(str(ruta_eaf))
    root = tree.getroot()
    filas = list(iter_intervenciones(root))
    if not filas:
        raise ValueError("No se encontraron intervenciones con LINGUISTIC_TYPE_REF='phon'.")

    df = pd.DataFrame(filas)
    # Orden temporal estable
    if df["Inicio (ms)"].notna().any():
        df.sort_values(by=["Inicio (ms)", "Fin (ms)"], inplace=True, kind="stable")
    else:
        df.sort_values(by=["Hablante", "Intervención"], inplace=True, kind="stable")

    fenomenos = []
    if formato == "fenomenos":
        df, fenomenos = construir_columnas_fenomenos(df)

    sufijo = "_datos_fenomenos" if formato == "fenomenos" else "_datos"
    if unidades != "ambos":
        sufijo += f"_{unidades}"
    salida = ruta_excel_disponible(ruta_eaf.with_name(f"{ruta_eaf.stem}{sufijo}.xlsx"))
    with pd.ExcelWriter(salida, engine="openpyxl") as writer:

        if modo in {"Palabras", "Duración", "Todo"}:
            if modo == "Palabras":
                cols_conteo = columnas_conteo(
                    ["N.º palabras", "TIER_ID"] + columnas_tiempo("Inicio", unidades) + columnas_tiempo("Fin", unidades),
                    formato,
                    fenomenos,
                )

                df_conteo = df[cols_conteo].copy()
                resumen = (
                    df_conteo.groupby("Hablante", dropna=False)["N.º palabras"]
                    .agg(
                        n_intervenciones="count",
                        total_palabras="sum",
                        media_palabras="mean",
                        mediana_palabras="median",
                        desvio_std_palabras="std",
                    )
                    .reset_index()
                    .round(3)
                )
            elif modo == "Duración":
                cols_conteo = columnas_conteo(
                    columnas_tiempo("Duración", unidades)
                    + ["TIER_ID"]
                    + columnas_tiempo("Inicio", unidades)
                    + columnas_tiempo("Fin", unidades),
                    formato,
                    fenomenos,
                )

                df_conteo = df[cols_conteo].copy()
                agg_kwargs = {"n_intervenciones": ("Intervención", "count")}
                if unidades in {"ms", "ambos"}:
                    agg_kwargs.update(
                        tiempo_total_ms=("Duración (ms)", "sum"),
                        media_duracion_ms=("Duración (ms)", "mean"),
                        mediana_duracion_ms=("Duración (ms)", "median"),
                        desvio_std_duracion_ms=("Duración (ms)", "std"),
                    )
                if unidades in {"segundos", "ambos"}:
                    agg_kwargs.update(
                        tiempo_total_s=("Duración (s)", "sum"),
                        media_duracion_s=("Duración (s)", "mean"),
                        mediana_duracion_s=("Duración (s)", "median"),
                        desvio_std_duracion_s=("Duración (s)", "std"),
                    )
                resumen = (
                    df.groupby("Hablante", dropna=False)
                    .agg(**agg_kwargs)
                    .reset_index()
                    .round(3)
                )
            else:  # Todo
                cols_conteo = columnas_conteo(
                    ["N.º palabras"]
                    + columnas_tiempo("Duración", unidades)
                    + ["Palabras/segundo", "TIER_ID"]
                    + columnas_tiempo("Inicio", unidades)
                    + columnas_tiempo("Fin", unidades),
                    formato,
                    fenomenos,
                )

                df_conteo = df[cols_conteo].copy()
                agg_kwargs = {
                    "n_intervenciones": ("Intervención", "count"),
                    "total_palabras": ("N.º palabras", "sum"),
                    "media_palabras": ("N.º palabras", "mean"),
                    "mediana_palabras": ("N.º palabras", "median"),
                    "desvio_std_palabras": ("N.º palabras", "std"),
                    "media_wps": ("Palabras/segundo", "mean"),
                    "mediana_wps": ("Palabras/segundo", "median"),
                    "desvio_std_wps": ("Palabras/segundo", "std"),
                }
                if unidades in {"ms", "ambos"}:
                    agg_kwargs["tiempo_total_ms"] = ("Duración (ms)", "sum")
                if unidades in {"segundos", "ambos"}:
                    agg_kwargs["tiempo_total_s"] = ("Duración (s)", "sum")
                resumen = (
                    df.groupby("Hablante", dropna=False)
                    .agg(**agg_kwargs)
                    .reset_index()
                    .round(3)
                )

            df_conteo.to_excel(writer, sheet_name="conteo", index=False)
            resumen.to_excel(writer, sheet_name="resumen", index=False)

        intervenciones_minuto = contar_intervenciones_por_minuto(df, unidades)
        intervenciones_minuto.to_excel(writer, sheet_name="intervenciones_minuto", index=False)

        if modo in {"Silencios", "Todo"}:
            if df["Inicio (ms)"].notna().any() and df["Fin (ms)"].notna().any():
                silencios_global = calcular_silencios_global(df)
                silencios_intra = calcular_silencios_intra_hablante(df)
                resumen_sil = preparar_resumen_silencios(
                    resumen_silencios_por_hablante(df, silencios_global),
                    unidades,
                )
                silencios_global = filtrar_columnas_tiempo(silencios_global, unidades)
                silencios_intra = filtrar_columnas_tiempo(silencios_intra, unidades)
            else:
                silencios_global = pd.DataFrame()
                silencios_intra = pd.DataFrame()
                resumen_sil = pd.DataFrame()

            silencios_global.to_excel(writer, sheet_name="silencios_global", index=False)
            silencios_intra.to_excel(writer, sheet_name="silencios_hablante", index=False)
            resumen_sil.to_excel(writer, sheet_name="resumen_silencios", index=False)

        ajustar_hojas_excel(writer)

    return salida

# ==========================
# 5) GUI simple (tkinter)
# ==========================

def main_gui():
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk

    def seleccionar_archivo():
        ruta = filedialog.askopenfilename(
            title="Selecciona un archivo ELAN",
            filetypes=[("Archivos ELAN", "*.eaf"), ("Todos los archivos", "*.*")],
        )
        if ruta:
            ruta_var.set(ruta)
            estado_var.set("Archivo seleccionado.")

    def set_controles(activos: bool):
        estado = "normal" if activos else "disabled"
        boton_buscar.config(state=estado)
        boton_procesar.config(state=estado)
        modo_combo.config(state="readonly" if activos else "disabled")
        formato_combo.config(state="readonly" if activos else "disabled")
        unidades_combo.config(state="readonly" if activos else "disabled")

    def procesar_en_segundo_plano():
        ruta_str = ruta_var.get().strip('"').strip()
        modo = modo_var.get()
        formato = formato_opciones[formato_var.get()]
        unidades = unidades_opciones[unidades_var.get()]

        if not ruta_str:
            messagebox.showerror("Falta archivo", "Selecciona un archivo .eaf.")
            return

        ruta_eaf = Path(ruta_str)
        if not ruta_eaf.exists():
            messagebox.showerror("Archivo no encontrado", "No se encontro el archivo. Verifica la ruta.")
            return

        set_controles(False)
        estado_var.set("Procesando...")

        def tarea():
            try:
                salida = procesar_archivo(ruta_eaf, modo, formato=formato, unidades=unidades)
            except Exception as exc:
                root.after(0, lambda: finalizar_error(exc))
            else:
                root.after(0, lambda: finalizar_ok(salida))

        threading.Thread(target=tarea, daemon=True).start()

    def finalizar_ok(salida: Path):
        set_controles(True)
        estado_var.set(f"Exportado: {salida.name}")
        messagebox.showinfo("Proceso completado", f"Exportado correctamente:\n{salida}")

    def finalizar_error(exc: Exception):
        set_controles(True)
        estado_var.set("Error.")
        messagebox.showerror("Error", f"Ha ocurrido un error:\n{exc}")

    formato_opciones = {
        "Análisis_1 / Análisis_2": "analisis",
        "Fenómenos 0/1": "fenomenos",
    }
    unidades_opciones = {
        "Milisegundos": "ms",
        "Segundos": "segundos",
        "Ambos": "ambos",
    }

    root = tk.Tk()
    root.title("Extractor ELAN a Excel")
    root.geometry("760x330")
    root.minsize(680, 300)

    ruta_var = tk.StringVar()
    modo_var = tk.StringVar(value="Todo")
    formato_var = tk.StringVar(value="Análisis_1 / Análisis_2")
    unidades_var = tk.StringVar(value="Ambos")
    estado_var = tk.StringVar(value="Listo.")

    contenedor = ttk.Frame(root, padding=18)
    contenedor.grid(row=0, column=0, sticky="nsew")
    root.columnconfigure(0, weight=1)
    root.rowconfigure(0, weight=1)
    contenedor.columnconfigure(1, weight=1)

    ttk.Label(contenedor, text="Archivo ELAN (.eaf)").grid(row=0, column=0, sticky="w", pady=(0, 6))
    ruta_entry = ttk.Entry(contenedor, textvariable=ruta_var)
    ruta_entry.grid(row=1, column=0, columnspan=2, sticky="ew")
    boton_buscar = ttk.Button(contenedor, text="Buscar...", command=seleccionar_archivo)
    boton_buscar.grid(row=1, column=2, padx=(8, 0))

    ttk.Label(contenedor, text="Modo").grid(row=2, column=0, sticky="w", pady=(18, 6))
    modo_combo = ttk.Combobox(
        contenedor,
        textvariable=modo_var,
        values=["Todo", "Palabras", "Duración", "Silencios"],
        state="readonly",
    )
    modo_combo.grid(row=3, column=0, sticky="ew", padx=(0, 12))

    ttk.Label(contenedor, text="Formato de análisis").grid(row=2, column=1, sticky="w", pady=(18, 6))
    formato_combo = ttk.Combobox(
        contenedor,
        textvariable=formato_var,
        values=list(formato_opciones.keys()),
        state="readonly",
    )
    formato_combo.grid(row=3, column=1, columnspan=2, sticky="ew")

    ttk.Label(contenedor, text="Unidades de tiempo").grid(row=4, column=0, sticky="w", pady=(18, 6))
    unidades_combo = ttk.Combobox(
        contenedor,
        textvariable=unidades_var,
        values=list(unidades_opciones.keys()),
        state="readonly",
    )
    unidades_combo.grid(row=5, column=0, sticky="ew", padx=(0, 12))

    boton_procesar = ttk.Button(contenedor, text="Procesar", command=procesar_en_segundo_plano)
    boton_procesar.grid(row=6, column=0, sticky="w", pady=(22, 0))
    ttk.Button(contenedor, text="Salir", command=root.destroy).grid(row=6, column=2, sticky="e", pady=(22, 0))

    ttk.Separator(contenedor).grid(row=7, column=0, columnspan=3, sticky="ew", pady=(18, 10))
    ttk.Label(contenedor, textvariable=estado_var).grid(row=8, column=0, columnspan=3, sticky="w")

    root.mainloop()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(
        description="Extrae datos de un archivo ELAN (.eaf) a Excel (.xlsx)."
    )
    parser.add_argument("archivo", nargs="?", help="Ruta del archivo .eaf de entrada.")
    parser.add_argument(
        "--modo",
        choices=["Todo", "Palabras", "Duración", "Silencios"],
        default="Todo",
        help="Tipo de salida a generar. Por defecto: Todo.",
    )
    parser.add_argument(
        "--formato",
        choices=["analisis", "fenomenos"],
        default="analisis",
        help="Formato de las anotaciones An_int en la hoja conteo. "
             "'analisis' mantiene Análisis_1/Análisis_2; "
             "'fenomenos' crea columnas 0/1 por cada fenomeno.",
    )
    parser.add_argument(
        "--unidades",
        choices=["ms", "segundos", "ambos"],
        default="ambos",
        help="Unidades de las columnas de tiempo. Por defecto: ambos.",
    )
    args = parser.parse_args()

    if args.archivo:
        salida = procesar_archivo(Path(args.archivo), args.modo, formato=args.formato, unidades=args.unidades)
        print(f"Exportado correctamente: {salida}")
    else:
        main_gui()
