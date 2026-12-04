from copy import copy
from datetime import datetime, time
import glob
import io
import json
import os
import re
import subprocess
import unicodedata
from zoneinfo import ZoneInfo
import openpyxl
from openpyxl.drawing.image import Image as XLImage
import pandas as pd
from PIL import Image as PILImage, ImageChops
import streamlit as st

st.set_page_config(
    page_title="Certificados de Calidad - Incauca S.A.",
    page_icon="🌿",
    layout="wide",
)

CONFIG_LINEAS = {
    "Crudo Seco": {
        "icono": "🟤",
        "plantilla": "plantillas/Plantilla_Crudo.xlsm",
        "clave_plantilla": "crudo",
        "tipo_analisis": "crudo",
        "requiere_compuesta": False,
        "codigos": ["1630", "1631", "1632", "313", "3356"],
        "celdas": [
            ("E22", "FaSe1AzCruSe", "0.00", None, 0.30),
            ("E23", "Color Az.C.S", "0", None, None),
            ("E24", "Ceniz.Az.C.S", "0.000", None, 0.700),
            ("E25", "SO2.Az.C.Sec", "0.00", None, 10.00),
            ("E26", "HuAz.CruSeMR", "0.000", None, 1.000),
            ("E27", "Pol. Az.C.S", "0.00", 96.00, None),
        ],
    },
    "Blanco Especial": {
        "icono": "✨",
        "plantilla": "plantillas/Plantilla_Blanco_Especial.xlsm",
        "clave_plantilla": "especial",
        "tipo_analisis": "blanco_esp",
        "requiere_compuesta": False,
        "codigos": ["1648", "1649", "1650", "3355", "3883"],
        "celdas": [
            ("E22", "AR Bco Esp", "0.000", None, 0.100),
            ("E23", "Color Az.B.E", "0", None, 180.0),
            ("E24", "CenCo.Az.Bes", "0.000", None, 0.100),
            ("E25", "Hum.R.Az.B.E", "0.000", None, 0.060),
            ("E26", "Pol. Az. B.E", "0.00", 99.60, 99.99),
            ("E27", "SO2.Az.B.E", "0.00", None, 10.00),
            ("E28", "Turb. Az.B.E", "0", None, 80.0),
        ],
    },
    "Blanco Estándar": {
        "icono": "⚪",
        "plantilla": "plantillas/Plantilla_Blanco.xlsm",
        "clave_plantilla": "blanco_estandar",
        "tipo_analisis": "blanco",
        "requiere_compuesta": True,
        "codigos": [
            "3778",
            "197",
            "3873",
            "315",
            "3578",
            "Q-C3874",
            "1716",
            "315A",
        ],
        "celdas": [
            ("E22", "Color Az.Bco", "0", None, 400.0),
            ("E23", "Ceniz.Az.Bco", "0.000", None, 0.150),
            ("E24", "Hum.R.Az.Bco", "0.000", None, 0.070),
            ("E25", "Pol. Az. Bco", "0.00", 99.40, None),
            ("E26", "SO2.Az.Bco", "0.000", None, 10.000),
            ("E27", "Turb. Az.Bco", "0", None, 250.0),
        ],
    },
    "Blanco Sucroal": {
        "icono": "💎",
        "plantilla": "plantillas/Plantilla_Blanco_Sucroal.xlsm",
        "clave_plantilla": "sucroal",
        "tipo_analisis": "blanco",
        "requiere_compuesta": True,
        "codigos": ["3597", "3537"],
        "celdas": [
            ("E22", "SedAzSucro", "0.00", None, 35.00),
            ("E23", "Color Az.Bco", "0", None, 400.0),
            ("E24", "Ceniz.Az.Bco", "0.000", None, 0.150),
            ("E25", "Hum.R.Az.Bco", "0.000", None, 0.100),
            ("E26", "Pol. Az. Bco", "0.00", 98.70, 100.00),
            ("E27", "SO2.Az.Bco", "0.000", None, 10.000),
            ("E28", "Turb. Az.Bco", "0", None, 180.0),
        ],
    },
}

RUTA_REGISTRO_FIRMAS = "datos/asignacion_firmas.json"


def _num_val(row, col):
  if col not in row.index:
    return None
  val = row[col]
  if pd.isna(val) or str(val).strip() == "":
    return None
  try:
    return float(val)
  except Exception:
    return "NO_NUM"


def _add_err(errores, msg):
  if msg not in errores:
    errores.append(msg)


def auditar_fila_crudo_seco(row):
  errores = list()
  cols_req = [
      "PHAz.CruSeco",
      "BxCol.Az.C.S",
      "Color Az.C.S",
      "Turb. Az.C.S",
      "Gramos AzSO2",
      "SO2.Az.C.Sec",
      "TempCondcsf",
      "Ceniz.Az.C.S",
      "HuAz.CruSeMR",
      "Pol. Az.C.S",
      "Dens.Az.C.Se",
      "AR AzCr Seco",
      "Sed.AzCrSeco",
      "LimallCrSeco",
      "Gra.AcCS.Tot",
  ]
  vals = {c: _num_val(row, c) for c in cols_req}
  if any(v is None for v in vals.values()):
    return "Faltan datos en la fila"
  for c, v in vals.items():
    if v == "NO_NUM":
      _add_err(errores, f"Valor no numérico en {c}")
  if errores:
    return " | ".join(errores)

  if vals["PHAz.CruSeco"] < 6.0 or vals["PHAz.CruSeco"] > 7.5:
    _add_err(errores, "Error pH (Fuera de 6.0 - 7.5)")
  if vals["BxCol.Az.C.S"] != 10:
    _add_err(errores, "Error Brix (Debe ser igual a 10)")
  if vals["Color Az.C.S"] < 1500 or vals["Color Az.C.S"] > 7000:
    _add_err(errores, "Error Color (Fuera de 1500 - 7000)")
  if vals["Turb. Az.C.S"] < 400 or vals["Turb. Az.C.S"] > 2000:
    _add_err(errores, "Error Turbidez (Fuera de 400 - 2000)")
  if vals["Gramos AzSO2"] != 40:
    _add_err(errores, "Error Gramos SO2 (Debe ser igual a 40)")
  if vals["SO2.Az.C.Sec"] < 0.01 or vals["SO2.Az.C.Sec"] > 9.3:
    _add_err(errores, "Error SO2 (Fuera de 0.01 - 9.3)")
  if vals["TempCondcsf"] != 20:
    _add_err(errores, "Error Temp. Conductividad (Debe ser 20)")
  if vals["Ceniz.Az.C.S"] < 0.01 or vals["Ceniz.Az.C.S"] > 0.68:
    _add_err(errores, "Error Cenizas (Fuera de 0.01 - 0.680)")
  if vals["HuAz.CruSeMR"] < 0.007 or vals["HuAz.CruSeMR"] > 0.9:
    _add_err(errores, "Error Humedad (Fuera de 0.007 - 0.9)")
  if vals["Pol. Az.C.S"] < 96.05 or vals["Pol. Az.C.S"] > 99.5:
    _add_err(errores, "Error Polarización (Fuera de 96.05 - 99.50)")
  if vals["Dens.Az.C.Se"] < 0.7 or vals["Dens.Az.C.Se"] > 0.9:
    _add_err(errores, "Error Densidad (Fuera de 0.7 - 0.9)")
  if vals["AR AzCr Seco"] < 0.06 or vals["AR AzCr Seco"] > 0.3:
    _add_err(errores, "Error Azúcar Reductor (Fuera de 0.060 - 0.300)")
  if vals["Sed.AzCrSeco"] < 1 or vals["Sed.AzCrSeco"] > 80:
    _add_err(errores, "Error Sedimento (Fuera de 1 - 80)")
  if vals["LimallCrSeco"] < 1 or vals["LimallCrSeco"] > 10:
    _add_err(errores, "Error Limaduras (Fuera de 1 - 10)")
  if vals["Gra.AcCS.Tot"] != 100:
    _add_err(errores, "Error Granulometría Total (Debe sumar 100%)")
  return "Muestra OK" if not errores else " | ".join(errores)
def auditar_fila_blanco_especial(row):
  errores = list()
  cols_req = [
      "PHAzucar B.E",
      "BxCoAzBcoEsp",
      "Color Az.B.E",
      "Turb. Az.B.E",
      "Pol. Az. B.E",
      "Hum.R.Az.B.E",
      "C.Sln.Az.B.E",
      "C.AguaAz.B.E",
      "TempCondabe",
      "Pe.MtaSABcEs",
      "CenCo.Az.Bes",
      "SO2.Az.B.E",
      "AR Bco Esp",
      "SedAzBcoEsp",
      "LimadAz.BE",
      "Gra.AcBE.Tot",
      "Dens.Az.B.E",
      "WMtraSedAzBE",
      "PeMtraAzLim",
      "C.V. Az.B.E",
  ]
  vals = {c: _num_val(row, c) for c in cols_req}
  if any(v is None for v in vals.values()):
    return "Faltan datos en la fila"
  for c, v in vals.items():
    if v == "NO_NUM":
      _add_err(errores, f"Valor no numérico en {c}")
  if errores:
    return " | ".join(errores)

  if vals["PHAzucar B.E"] < 6.0 or vals["PHAzucar B.E"] > 7.2:
    _add_err(errores, "Error pH (Fuera de 6.0 - 7.2)")
  if vals["BxCoAzBcoEsp"] != 50:
    _add_err(errores, "Error Brix (Debe ser igual a 50)")
  if vals["Color Az.B.E"] < 10 or vals["Color Az.B.E"] > 177:
    _add_err(errores, "Error Color (Fuera de 10 - 177)")
  if vals["Turb. Az.B.E"] < 2 or vals["Turb. Az.B.E"] > 75:
    _add_err(errores, "Error Turbidez (Fuera de 2 - 75)")
  if vals["Pol. Az. B.E"] < 99.75 or vals["Pol. Az. B.E"] > 99.99:
    _add_err(errores, "Error Polarización (Fuera de 99.75 - 99.99)")
  if vals["Hum.R.Az.B.E"] < 0.008 or vals["Hum.R.Az.B.E"] > 0.055:
    _add_err(errores, "Error Humedad (Fuera de 0.008 - 0.055)")
  if vals["C.Sln.Az.B.E"] < 5 or vals["C.Sln.Az.B.E"] > 30:
    _add_err(errores, "Error Cond. Solución (Fuera de 5 - 30)")
  if vals["C.AguaAz.B.E"] < 0.2 or vals["C.AguaAz.B.E"] >= 2:
    _add_err(errores, "Error Cond. Agua (Fuera de 0.20 - <2)")
  if vals["TempCondabe"] != 20:
    _add_err(errores, "Error Temp. Conductividad (Debe ser 20)")
  if vals["Pe.MtaSABcEs"] != 40:
    _add_err(errores, "Error Peso Muestra (Debe ser 40)")
  if vals["CenCo.Az.Bes"] < 0.001 or vals["CenCo.Az.Bes"] > 0.097:
    _add_err(errores, "Error Cenizas (Fuera de 0.001 - 0.097)")
  if vals["SO2.Az.B.E"] < 0.01 or vals["SO2.Az.B.E"] > 9.3:
    _add_err(errores, "Error SO2 (Fuera de 0.01 - 9.30)")
  if vals["AR Bco Esp"] < 0.002 or vals["AR Bco Esp"] > 0.049:
    _add_err(errores, "Error Azúcar Reductor (Fuera de 0.002 - 0.049)")
  if vals["SedAzBcoEsp"] < 1 or vals["SedAzBcoEsp"] > 35:
    _add_err(errores, "Error Sedimento (Fuera de 1 - 35)")
  if vals["LimadAz.BE"] < 0.3 or vals["LimadAz.BE"] > 10:
    _add_err(errores, "Error Limaduras (Fuera de 0.3 - 10)")
  if vals["Gra.AcBE.Tot"] != 100:
    _add_err(errores, "Error Granulometría Total (Debe sumar 100%)")
  if vals["Dens.Az.B.E"] < 0.7 or vals["Dens.Az.B.E"] > 0.9:
    _add_err(errores, "Error Densidad (Fuera de 0.800 - 0.900)")
  if vals["WMtraSedAzBE"] != 300:
    _add_err(errores, "Error Peso Muestra Sedimento (Debe ser 300)")
  if vals["PeMtraAzLim"] != 1000:
    _add_err(errores, "Error Peso Muestra Limaduras (Debe ser 1000)")
  if vals["C.V. Az.B.E"] < 22 or vals["C.V. Az.B.E"] > 48:
    _add_err(errores, "Error C.V. (Fuera de 22 - 48)")
  return "Muestra OK" if not errores else " | ".join(errores)


def auditar_fila_blanco(row):
  errores = list()
  cols_all = [
      "PHAzucar Bco",
      "AnchoCelda",
      "Color Az.Bco",
      "Turb. Az.Bco",
      "Hum.R.Az.Bco",
      "Pol. Az. Bco",
      "TempCondbc",
      "Ceniz.Az.Bco",
      "Gramos AzSO2",
      "SO2.Az.Bco",
      "Dens.Az.Bco",
      "AR Az Bco",
      "PeMtraSedSuc",
      "SedAzSucro",
      "PeMtraAzLim",
      "LimadAz.Bco",
      "C.V. Az.Bco",
      "Gra.AcBcoTot",
  ]
  vals = {c: _num_val(row, c) for c in cols_all}
  for c, v in vals.items():
    if v == "NO_NUM":
      _add_err(errores, f"Valor no numérico en {c}")

  if vals["PHAzucar Bco"] is None:
    _add_err(errores, "Falta PHAzucar Bco")
  if vals["AnchoCelda"] is None:
    _add_err(errores, "Falta AnchoCelda")
  if vals["Color Az.Bco"] is None:
    _add_err(errores, "Falta Color Az.Bco")
  if vals["Turb. Az.Bco"] is None:
    _add_err(errores, "Falta Turb. Az.Bco")
  if vals["Hum.R.Az.Bco"] is None:
    _add_err(errores, "Falta Hum.R.Az.Bco")
  if vals["SedAzSucro"] is None:
    _add_err(errores, "Falta SedAzSucro")

  if vals["Pol. Az. Bco"] is not None:
    req_pol = [
        ("AnchoCelda", "Falta AnchoCelda (Req. por Pol)"),
        ("PHAzucar Bco", "Falta PHAzucar Bco (Req. por Pol)"),
        ("Color Az.Bco", "Falta Color Az.Bco (Req. por Pol)"),
        ("Turb. Az.Bco", "Falta Turb. Az.Bco (Req. por Pol)"),
        ("Hum.R.Az.Bco", "Falta Hum.R.Az.Bco (Req. por Pol)"),
        ("TempCondbc", "Falta TempCondbc (Req. por Pol)"),
        ("Ceniz.Az.Bco", "Falta Ceniz.Az.Bco (Req. por Pol)"),
        ("Gramos AzSO2", "Falta Gramos AzSO2 (Req. por Pol)"),
        ("SO2.Az.Bco", "Falta SO2.Az.Bco (Req. por Pol)"),
        ("Dens.Az.Bco", "Falta Dens.Az.Bco (Req. por Pol)"),
        ("AR Az Bco", "Falta AR Az Bco (Req. por Pol)"),
        ("PeMtraSedSuc", "Falta PeMtraSedSuc (Req. por Pol)"),
        ("SedAzSucro", "Falta SedAzSucro (Req. por Pol)"),
        ("PeMtraAzLim", "Falta PeMtraAzLim (Req. por Pol)"),
        ("LimadAz.Bco", "Falta LimadAz.Bco (Req. Pol)"),
        ("C.V. Az.Bco", "Falta C.V. Az.Bco (Req. por Pol)"),
        ("Gra.AcBcoTot", "Falta Gra.AcBcoTot (Req. por Pol)"),
    ]
    for col_k, msg_k in req_pol:
      if vals[col_k] is None:
        _add_err(errores, msg_k)

  def _chk(col_k, cond, msg):
    v = vals[col_k]
    if isinstance(v, float) and cond(v):
      _add_err(errores, msg)

  _chk("PHAzucar Bco", lambda v: v < 6.0 or v > 7.6, "PH fuera de rango (6.0-7.6)")
  _chk("AnchoCelda", lambda v: v != 1, "AnchoCelda != 1")
  _chk("Color Az.Bco", lambda v: v < 15 or v > 393, "Color fuera de rango (15-393)")
  _chk("Turb. Az.Bco", lambda v: v < 2 or v > 243, "Turbidez fuera de rango (2-243)")
  _chk("Hum.R.Az.Bco", lambda v: v < 0.005 or v > 0.064, "Humedad fuera de rango (0.005-0.064)")
  _chk("Pol. Az. Bco", lambda v: v < 99.46 or v > 99.99, "Pol fuera de rango (99.46-99.99)")
  _chk("TempCondbc", lambda v: v != 20, "TempCondbc != 20")
  _chk("Ceniz.Az.Bco", lambda v: v < 0.003 or v > 0.142, "Cenizas fuera de rango (0.003-0.142)")
  _chk("Gramos AzSO2", lambda v: v != 40, "Gramos AzSO2 != 40")
  _chk("SO2.Az.Bco", lambda v: v < 0.001 or v > 9.3, "SO2 fuera de rango (0.001-9.3)")
  _chk("Dens.Az.Bco", lambda v: v < 0.7 or v > 0.94, "Densidad fuera de rango (0.7-0.94)")
  _chk("AR Az Bco", lambda v: v < 0.002 or v > 0.06, "AR fuera de rango (0.002-0.060)")
  _chk("PeMtraSedSuc", lambda v: v != 300 and v != 500, "PeMtraSedSuc debe ser 300 o 500")
  _chk("SedAzSucro", lambda v: v < 1 or v > 75, "SedAzSucro fuera de rango (1-75)")
  _chk("PeMtraAzLim", lambda v: v != 1000, "PeMtraAzLim != 1000")
  _chk("LimadAz.Bco", lambda v: v < 0.3 or v > 10, "Limad fuera de rango (0.3-10)")
  _chk("C.V. Az.Bco", lambda v: v < 20 or v > 50, "C.V. fuera de rango (20-50)")
  _chk("Gra.AcBcoTot", lambda v: v != 100, "Gra.AcBcoTot != 100")

  return "Muestra OK" if not errores else " | ".join(errores)


def ejecutar_auditoria_dataframe(df_an):
  cols_excluir = {
      "Fecha",
      "Hora",
      "Fecha_Clean",
      "Hora_Clean",
      "Turno",
      "Analista_Firma",
      "Tipo_Analisis",
      "Templa Blanc",
      "Templa BcoEs",
      "Templa Crudo",
  }
  cols_datos = [c for c in df_an.columns if c not in cols_excluir]

  # 1. Ignorar filas completamente vacías en las columnas de laboratorio
  if cols_datos:
    df_filtrado = df_an.dropna(subset=cols_datos, how="all").copy()
    df_filtrado = df_filtrado[
        df_filtrado[cols_datos].apply(
            lambda r: any(str(v).strip() != "" for v in r if pd.notna(v)),
            axis=1,
        )
    ]
  else:
    df_filtrado = df_an.copy()

  if df_filtrado.empty:
    return None, pd.DataFrame()

  # 2. Para Crudo Seco, conservar únicamente las muestras de las medias horas (:30)
  if (
      "Pol. Az.C.S" in df_filtrado.columns
      or "PHAz.CruSeco" in df_filtrado.columns
  ):
    tipo = "Crudo Seco"
    horas_ver = (
        df_filtrado["Hora_Clean"]
        if "Hora_Clean" in df_filtrado.columns
        else df_filtrado["Hora"].apply(limpiar_hora)
    )
    df_filtrado = df_filtrado[horas_ver.str.endswith(":30", na=False)].copy()
    if df_filtrado.empty:
      return None, pd.DataFrame()
    estados = df_filtrado.apply(auditar_fila_crudo_seco, axis=1)

  elif (
      "Pol. Az. B.E" in df_filtrado.columns
      or "PHAzucar B.E" in df_filtrado.columns
  ):
    tipo = "Blanco Especial"
    estados = df_filtrado.apply(auditar_fila_blanco_especial, axis=1)

  elif (
      "Pol. Az. Bco" in df_filtrado.columns
      or "PHAzucar Bco" in df_filtrado.columns
  ):
    tipo = "Blanco"
    estados = df_filtrado.apply(auditar_fila_blanco, axis=1)

  else:
    return None, pd.DataFrame()

  df_res = df_filtrado.copy()
  df_res.insert(0, "Estado_Auditoria", estados)
  return tipo, df_res


  cols_excluir = {
      "Fecha",
      "Hora",
      "Fecha_Clean",
      "Hora_Clean",
      "Turno",
      "Analista_Firma",
      "Tipo_Analisis",
      "Templa Blanc",
      "Templa BcoEs",
      "Templa Crudo",
  }
  cols_datos = [c for c in df_an.columns if c not in cols_excluir]

  # Ignorar filas donde ninguna columna de análisis tiene datos registrados
  if cols_datos:
    df_filtrado = df_an.dropna(subset=cols_datos, how="all").copy()
    df_filtrado = df_filtrado[
        df_filtrado[cols_datos].apply(
            lambda r: any(str(v).strip() != "" for v in r if pd.notna(v)),
            axis=1,
        )
    ]
  else:
    df_filtrado = df_an.copy()

  if df_filtrado.empty:
    return None, pd.DataFrame()

  if (
      "Pol. Az.C.S" in df_filtrado.columns
      or "PHAz.CruSeco" in df_filtrado.columns
  ):
    tipo = "Crudo Seco"
    estados = df_filtrado.apply(auditar_fila_crudo_seco, axis=1)
  elif (
      "Pol. Az. B.E" in df_filtrado.columns
      or "PHAzucar B.E" in df_filtrado.columns
  ):
    tipo = "Blanco Especial"
    estados = df_filtrado.apply(auditar_fila_blanco_especial, axis=1)
  elif (
      "Pol. Az. Bco" in df_filtrado.columns
      or "PHAzucar Bco" in df_filtrado.columns
  ):
    tipo = "Blanco"
    estados = df_filtrado.apply(auditar_fila_blanco, axis=1)
  else:
    return None, pd.DataFrame()

  df_res = df_filtrado.copy()
  df_res.insert(0, "Estado_Auditoria", estados)
  return tipo, df_res
  if "Pol. Az.C.S" in df_an.columns or "PHAz.CruSeco" in df_an.columns:
    tipo = "Crudo Seco"
    estados = df_an.apply(auditar_fila_crudo_seco, axis=1)
  elif "Pol. Az. B.E" in df_an.columns or "PHAzucar B.E" in df_an.columns:
    tipo = "Blanco Especial"
    estados = df_an.apply(auditar_fila_blanco_especial, axis=1)
  elif "Pol. Az. Bco" in df_an.columns or "PHAzucar Bco" in df_an.columns:
    tipo = "Blanco"
    estados = df_an.apply(auditar_fila_blanco, axis=1)
  else:
    return None, pd.DataFrame()

  df_res = df_an.copy()
  df_res.insert(0, "Estado_Auditoria", estados)
  return tipo, df_res
def cargar_asignacion_firmas():
  if os.path.exists(RUTA_REGISTRO_FIRMAS):
    try:
      with open(RUTA_REGISTRO_FIRMAS, "r", encoding="utf-8") as f:
        return json.load(f)
    except Exception:
      return {}
  return {}


def guardar_asignacion_firmas(fechas_lista, ruta_firma):
  if ruta_firma == "AUTO" or not fechas_lista:
    return
  os.makedirs("datos", exist_ok=True)
  registro = cargar_asignacion_firmas()
  for f in set(fechas_lista):
    registro[f] = ruta_firma
  with open(RUTA_REGISTRO_FIRMAS, "w", encoding="utf-8") as out:
    json.dump(registro, out, indent=2)


def extraer_fechas_de_excel(ruta_excel):
  fechas = set()
  try:
    df_raw = pd.read_excel(ruta_excel, header=None)
    for _, row in df_raw.iterrows():
      for val in row.values:
        if pd.isna(val):
          continue
        if isinstance(val, (datetime, pd.Timestamp)):
          fechas.add(val.strftime("%Y-%m-%d"))
        else:
          txt = str(val).strip()
          m_lote = re.search(r"FECHA:\s*(\d{2}/\d{2}/\d{4})", txt)
          if m_lote:
            fechas.add(
                datetime.strptime(m_lote.group(1), "%d/%m/%Y").strftime(
                    "%Y-%m-%d"
                )
            )
          elif re.match(r"^\d{2}/\d{2}/\d{4}$", txt):
            fechas.add(
                datetime.strptime(txt, "%d/%m/%Y").strftime("%Y-%m-%d")
            )
          elif re.match(r"^\d{4}-\d{2}-\d{2}", txt):
            fechas.add(txt[:10])
  except Exception:
    pass
  return list(fechas)


def buscar_plantilla_real(info_linea):
  if os.path.exists(info_linea["plantilla"]):
    return info_linea["plantilla"]

  todos_archivos = glob.glob("**/*.xls*", recursive=True)
  candidatos = [
      f
      for f in todos_archivos
      if not f.startswith("datos/") and not f.startswith("temp_pdf/")
  ]

  clave = info_linea["clave_plantilla"]
  for f in candidatos:
    nombre = os.path.basename(f).lower()
    if clave == "crudo" and "crudo" in nombre:
      return f
    if clave == "especial" and "especial" in nombre:
      return f
    if clave == "sucroal" and "sucroal" in nombre:
      return f
    if (
        clave == "blanco_estandar"
        and "blanco" in nombre
        and "especial" not in nombre
        and "sucroal" not in nombre
    ):
      return f

  raise FileNotFoundError(
      f"No se encontró plantilla para {clave}. Archivos: {candidatos}"
  )


def obtener_catalogo_firmas():
  todas = sorted(glob.glob("firmas/*.*"))
  catalogo = {"Automática (según Excel / Registro)": "AUTO"}
  for ruta in todas:
    nombre_base = os.path.basename(ruta)
    if "reviso" in nombre_base.lower() or "default" in nombre_base.lower():
      continue
    etiqueta = (
        os.path.splitext(nombre_base)[0]
        .replace("_", " ")
        .replace("-", " ")
        .title()
    )
    catalogo[etiqueta] = ruta
  return catalogo


def normalizar_nombre_archivo(texto):
  texto = str(texto).replace("Emitido por:", "").strip().lower()
  texto = (
      unicodedata.normalize("NFKD", texto)
      .encode("ascii", "ignore")
      .decode("utf-8")
  )
  return re.sub(r"[^a-z0-9]+", "_", texto).strip("_")


def extraer_codigo_embalaje(texto_embalaje):
  texto = str(texto_embalaje).strip()
  if " - " in texto:
    primero, _ = texto.split(" - ", 1)
    return primero.strip()
  if "-" in texto:
    primero, resto = texto.split("-", 1)
    if primero.strip() == "Q":
      segunda = resto.split("-", 1)[0] if "-" in resto else resto
      return f"Q-{segunda.strip()}"
    return primero.strip()
  return texto


def clasificar_linea(codigo_emb):
  for linea, info in CONFIG_LINEAS.items():
    if codigo_emb in info["codigos"]:
      return linea
  return None


def limpiar_hora(valor):
  if pd.isna(valor):
    return ""
  if isinstance(valor, (int, float)):
    segundos = round(valor * 86400)
    horas = (segundos // 3600) % 24
    minutos = (segundos % 3600) // 60
    return f"{horas:02d}:{minutos:02d}"
  if isinstance(valor, (datetime, time, pd.Timestamp)):
    return f"{valor.hour:02d}:{valor.minute:02d}"
  match = re.search(r"(\d{1,2}):(\d{2})", str(valor).strip())
  return f"{int(match.group(1)):02d}:{int(match.group(2)):02d}" if match else ""


def obtener_turno(hora_hhmm):
  if not hora_hhmm or ":" not in hora_hhmm:
    return 1
  hora_str, _ = hora_hhmm.split(":", 1)
  h = int(hora_str)
  if 6 <= h < 14:
    return 1
  elif 14 <= h < 22:
    return 2
  else:
    return 3


def preparar_firma(ruta_original, ruta_recortada, ancho_objetivo):
  img = PILImage.open(ruta_original).convert("RGBA")
  fondo = PILImage.new("RGBA", img.size, (255, 255, 255, 255))
  diff = ImageChops.difference(img.convert("RGB"), fondo.convert("RGB"))
  caja = diff.getbbox()
  if caja:
    img = img.crop(caja)
  nuevos_datos = list()
  for r, g, b, a in img.getdata():
    if r > 240 and g > 240 and b > 240:
      nuevos_datos.append((255, 255, 255, 0))
    else:
      nuevos_datos.append((r, g, b, a))
  img.putdata(nuevos_datos)
  ancho_orig, alto_orig = img.size
  alto_objetivo = int(alto_orig * (ancho_objetivo / float(ancho_orig)))
  img = img.resize((ancho_objetivo, alto_objetivo), PILImage.Resampling.LANCZOS)
  img.save(ruta_recortada, "PNG")
  return ruta_recortada


def escribir_celda(hoja, coord, valor, negrilla=None, formato_num=None):
  celda = hoja[coord]
  if isinstance(celda, openpyxl.cell.cell.MergedCell):
    for rango in hoja.merged_cells.ranges:
      if coord in rango:
        celda = hoja.cell(row=rango.min_row, column=rango.min_col)
        break
  celda.value = valor
  if negrilla is not None and celda.font:
    nueva_fuente = copy(celda.font)
    nueva_fuente.bold = negrilla
    celda.font = nueva_fuente
  if formato_num:
    celda.number_format = formato_num


def leer_excel_analisis_limpio(ruta_o_buffer):
  df_top = pd.read_excel(ruta_o_buffer, header=None, nrows=10)
  emitido_por = "default_elaboro"
  fila_enc = 0
  for i, r in df_top.iterrows():
    vals = [str(x).strip() for x in r.values if pd.notna(x)]
    for v in vals:
      if v.startswith("Emitido por:"):
        emitido_por = normalizar_nombre_archivo(v)
    if "Fecha" in vals:
      fila_enc = i
      break
  if hasattr(ruta_o_buffer, "seek"):
    ruta_o_buffer.seek(0)
  df_an = pd.read_excel(ruta_o_buffer, skiprows=fila_enc)
  df_an.columns = [str(c).strip() for c in df_an.columns]
  return df_an, emitido_por
@st.cache_data(ttl=60)
def cargar_y_ponderar_datos():
  archivos_lotes = glob.glob("datos/lotes/**/*.xlsx", recursive=True)
  registros_lotes = list()
  errores_lectura = list()

  for ruta in archivos_lotes:
    try:
      df_raw = pd.read_excel(ruta)
      df_raw.columns = [str(c).strip() for c in df_raw.columns]
      fecha_actual = None
      for _, row in df_raw.iterrows():
        fila_txt = " ".join([str(v) for v in row.values if pd.notna(v)])
        match_f = re.search(r"FECHA:\s*(\d{2}/\d{2}/\d{4})", fila_txt)
        if match_f:
          fecha_actual = datetime.strptime(
              match_f.group(1), "%d/%m/%Y"
          ).strftime("%Y-%m-%d")
        elif pd.notna(row.get("Lote")) and fecha_actual is not None:
          hora_c = limpiar_hora(row.get("Hora", ""))
          emb_txt = str(row.get("Embalaje", "")).strip()
          cod_emb = extraer_codigo_embalaje(emb_txt)
          linea = clasificar_linea(cod_emb)
          if hora_c and linea:
            registros_lotes.append({
                "Fecha_Clean": fecha_actual,
                "Hora_Clean": hora_c,
                "Turno": obtener_turno(hora_c),
                "Linea": linea,
                "Codigo_Emb": cod_emb,
                "Embalaje": emb_txt,
                "Producto": str(row.get("Producto", "")).strip(),
                "Inicial": pd.to_numeric(row.get("Inicial"), errors="coerce"),
                "Final": pd.to_numeric(row.get("Final"), errors="coerce"),
                "Cant_Conv": (
                    pd.to_numeric(row.get("Cant. Conv."), errors="coerce") or 0
                ),
            })
    except Exception as e:
      errores_lectura.append(f"Error leyendo {os.path.basename(ruta)}: {e}")

  archivos_analisis = glob.glob("datos/analisis/**/*.xlsx", recursive=True)
  lista_analisis = list()
  lista_auditorias = list()

  for ruta in archivos_analisis:
    try:
      df_an, emitido_por = leer_excel_analisis_limpio(ruta)
      df_an["Fecha_Clean"] = pd.to_datetime(
          df_an["Fecha"], errors="coerce"
      ).dt.strftime("%Y-%m-%d")
      df_an["Hora_Clean"] = df_an["Hora"].apply(limpiar_hora)
      df_an["Turno"] = df_an["Hora_Clean"].apply(obtener_turno)
      df_an["Analista_Firma"] = emitido_por

      if "Pol. Az.C.S" in df_an.columns:
        df_an["Tipo_Analisis"] = "crudo"
      elif "Pol. Az. B.E" in df_an.columns:
        df_an["Tipo_Analisis"] = "blanco_esp"
      elif "Pol. Az. Bco" in df_an.columns:
        df_an["Tipo_Analisis"] = "blanco"
      else:
        continue

      df_an = df_an.dropna(subset=["Fecha_Clean"])
      lista_analisis.append(df_an)

      tipo_aud, df_aud = ejecutar_auditoria_dataframe(df_an)
      if tipo_aud and not df_aud.empty:
        df_aud.insert(1, "Tipo_Azucar", tipo_aud)
        df_aud.insert(2, "Archivo_Origen", os.path.basename(ruta))
        lista_auditorias.append(df_aud)
    except Exception as e:
      errores_lectura.append(f"Error leyendo {os.path.basename(ruta)}: {e}")

  df_auditoria_global = (
      pd.concat(lista_auditorias, ignore_index=True)
      if lista_auditorias
      else pd.DataFrame()
  )

  if not registros_lotes or not lista_analisis:
    return pd.DataFrame(), df_auditoria_global, errores_lectura

  df_lotes = pd.DataFrame(registros_lotes).drop_duplicates(
      subset=["Fecha_Clean", "Hora_Clean", "Codigo_Emb", "Inicial", "Final"]
  )
  df_analisis_total = pd.concat(lista_analisis, ignore_index=True)

  certificados_diarios = list()
  cols_compuesta_bco = ["Pol. Az. Bco", "Ceniz.Az.Bco", "SO2.Az.Bco"]

  for (fecha, linea, cod_emb), grupo in df_lotes.groupby(
      ["Fecha_Clean", "Linea", "Codigo_Emb"]
  ):
    info_linea = CONFIG_LINEAS[linea]
    tipo_an = info_linea["tipo_analisis"]
    df_an_tipo = df_analisis_total[
        df_analisis_total["Tipo_Analisis"] == tipo_an
    ].copy()

    cruce = pd.merge(
        grupo,
        df_an_tipo,
        on=["Fecha_Clean", "Hora_Clean", "Turno"],
        how="left",
    )

    tiene_compuesta = True
    if info_linea["requiere_compuesta"]:
      for c_req in cols_compuesta_bco:
        if c_req not in cruce.columns:
          cruce[c_req] = pd.NA
        else:
          cruce[c_req] = pd.to_numeric(cruce[c_req], errors="coerce")

      cruce["Es_Compuesta"] = (
          cruce["Pol. Az. Bco"].notna()
          & cruce["Ceniz.Az.Bco"].notna()
          & cruce["SO2.Az.Bco"].notna()
      )

      if not cruce["Es_Compuesta"].any():
        tiene_compuesta = False
      else:
        compuestas_dia = cruce[cruce["Es_Compuesta"]]
        for idx_c, row_c in cruce.iterrows():
          if not row_c["Es_Compuesta"]:
            comp_turno = compuestas_dia[
                compuestas_dia["Turno"] == row_c["Turno"]
            ]
            fuente = (
                comp_turno.iloc[0]
                if not comp_turno.empty
                else compuestas_dia.iloc[0]
            )
            for _, col_excel, _, _, _ in info_linea["celdas"]:
              val_actual = pd.to_numeric(
                  row_c.get(col_excel), errors="coerce"
              )
              if pd.isna(val_actual) and col_excel in fuente:
                cruce.at[idx_c, col_excel] = fuente[col_excel]

    cant_total = cruce["Cant_Conv"].sum()
    lote_min = (
        int(cruce["Inicial"].min()) if pd.notna(cruce["Inicial"].min()) else 0
    )
    lote_max = (
        int(cruce["Final"].max()) if pd.notna(cruce["Final"].max()) else 0
    )

    analistas_validos = cruce["Analista_Firma"].dropna().tolist()
    analista_dia = (
        analistas_validos[0] if analistas_validos else "default_elaboro"
    )

    primer_emb = grupo["Embalaje"].tolist()[0]
    primer_prod = grupo["Producto"].tolist()[0]

    registro_cert = {
        "Mes": fecha[:7],
        "Fecha_Clean": fecha,
        "Linea": linea,
        "Codigo_Emb": cod_emb,
        "Embalaje": primer_emb,
        "Producto": primer_prod,
        "Rango_Lote": f"{lote_min} - {lote_max}",
        "Cant_Total": (
            int(cant_total)
            if cant_total == int(cant_total)
            else round(cant_total, 2)
        ),
        "Turnos_Dia": len(grupo),
        "Analista_Firma": analista_dia,
        "Aprobado": True,
        "Motivo_Rechazo": "",
    }

    if not tiene_compuesta:
      registro_cert["Aprobado"] = False
      registro_cert["Motivo_Rechazo"] = (
          "Sin muestra compuesta asociada en el día"
      )

    fallos_especificacion = list()
    for _, col_excel, fmt_num, req_min, req_max in info_linea["celdas"]:
      valor_pond = None
      if col_excel in cruce.columns:
        vals = pd.to_numeric(cruce[col_excel], errors="coerce")
        pesos = cruce["Cant_Conv"]
        mask = vals.notna() & (pesos > 0)
        if mask.any():
          valor_pond = (vals[mask] * pesos[mask]).sum() / pesos[mask].sum()
        elif vals.notna().any():
          valor_pond = vals.dropna().mean()

      if valor_pond is not None and pd.notna(valor_pond):
        registro_cert[col_excel] = float(valor_pond)
        decimales = 0 if "." not in fmt_num else len(fmt_num.split(".", 1)[1])
        val_redondeado = round(float(valor_pond), decimales)
        if req_min is not None and val_redondeado < req_min:
          fallos_especificacion.append(
              f"{col_excel}: {val_redondeado} < Mín {req_min}"
          )
        if req_max is not None and val_redondeado > req_max:
          fallos_especificacion.append(
              f"{col_excel}: {val_redondeado} > Máx {req_max}"
          )
      else:
        registro_cert[col_excel] = None
        fallos_especificacion.append(f"Falta dato: {col_excel}")

    if registro_cert["Aprobado"] and fallos_especificacion:
      registro_cert["Aprobado"] = False
      registro_cert["Motivo_Rechazo"] = (
          "Fuera de requisito (" + ", ".join(fallos_especificacion) + ")"
      )

    certificados_diarios.append(registro_cert)

  df_res = pd.DataFrame(certificados_diarios)
  if not df_res.empty:
    df_res = df_res.sort_values(
        by=["Fecha_Clean", "Codigo_Emb"], ascending=[True, True]
    ).reset_index(drop=True)
    df_res["Consecutivo_Anual"] = ""
    contadores_anio = {}
    for i, r in df_res.iterrows():
      dt_f = datetime.strptime(r["Fecha_Clean"], "%Y-%m-%d")
      if dt_f >= datetime(2027, 1, 4):
        anio_ciclo = (
            dt_f.year if (dt_f.month > 1 or dt_f.day >= 4) else dt_f.year - 1
        )
        contadores_anio[anio_ciclo] = contadores_anio.get(anio_ciclo, 0) + 1
        df_res.at[i, "Consecutivo_Anual"] = (
            f"{anio_ciclo} - {contadores_anio[anio_ciclo]:03d}"
        )

    df_res = df_res.sort_values(
        by=["Fecha_Clean", "Codigo_Emb"], ascending=[False, True]
    ).reset_index(drop=True)
  return df_res, df_auditoria_global, errores_lectura


def generar_certificado_pdf(datos_cert, ruta_firma_manual="AUTO"):
  linea = datos_cert["Linea"]
  info_linea = CONFIG_LINEAS[linea]
  ruta_plantilla = buscar_plantilla_real(info_linea)

  wb = openpyxl.load_workbook(ruta_plantilla, keep_vba=True)
  hoja = wb.active

  dt_prod = datetime.strptime(datos_cert["Fecha_Clean"], "%Y-%m-%d")
  fecha_prod_str = dt_prod.strftime("%d/%m/%Y")
  fecha_venc_str = dt_prod.replace(year=dt_prod.year + 2).strftime("%d/%m/%Y")
  lote_fecha_espacios = dt_prod.strftime("%d %m %Y")
  hora_colombia = datetime.now(ZoneInfo("America/Bogota")).strftime(
      "%d/%m/%Y %H:%M"
  )

  consecutivo_txt = datos_cert.get("Consecutivo_Anual", "")
  if consecutivo_txt:
    escribir_celda(hoja, "G2", consecutivo_txt, negrilla=True)
    escribir_celda(hoja, "H2", "")
  else:
    escribir_celda(hoja, "H2", "")

  escribir_celda(hoja, "I4", hora_colombia, negrilla=False)
  escribir_celda(hoja, "C9", datos_cert["Producto"], negrilla=False)
  escribir_celda(hoja, "C11", datos_cert["Embalaje"], negrilla=False)

  escribir_celda(
      hoja,
      "A13",
      f"{datos_cert['Rango_Lote']} ({fecha_prod_str} = {fecha_prod_str})",
      negrilla=False,
  )
  escribir_celda(
      hoja, "E13", f"{fecha_venc_str} -> {fecha_venc_str}", negrilla=False
  )
  escribir_celda(hoja, "C14", lote_fecha_espacios, negrilla=False)
  escribir_celda(hoja, "F14", datos_cert["Cant_Total"], negrilla=True)

  for celda_coord, col_excel, fmt_num, _, _ in info_linea["celdas"]:
    val = datos_cert.get(col_excel)
    if val is not None and pd.notna(val) and val != "":
      val_final = round(float(val)) if fmt_num == "0" else float(val)
      escribir_celda(
          hoja, celda_coord, val_final, negrilla=False, formato_num=fmt_num
      )

  os.makedirs("temp_pdf", exist_ok=True)
  todas_firmas = glob.glob("firmas/*.*")
  registro_dias = cargar_asignacion_firmas()
  fecha_cert = datos_cert["Fecha_Clean"]

  ruta_f_elab = None
  if ruta_firma_manual != "AUTO" and os.path.exists(ruta_firma_manual):
    ruta_f_elab = ruta_firma_manual
  elif fecha_cert in registro_dias and os.path.exists(
      registro_dias[fecha_cert]
  ):
    ruta_f_elab = registro_dias[fecha_cert]
  else:
    nombre_firma = datos_cert.get("Analista_Firma", "default_elaboro")
    firmas_analistas = [
        f for f in todas_firmas if "reviso" not in os.path.basename(f).lower()
    ]
    palabras_analista = [p for p in nombre_firma.split("_") if len(p) > 2]
    ruta_f_elab = next(
        (
            f
            for f in firmas_analistas
            if nombre_firma in os.path.basename(f).lower()
        ),
        next(
            (
                f
                for f in firmas_analistas
                if any(
                    p in os.path.basename(f).lower() for p in palabras_analista
                )
            ),
            firmas_analistas[0] if firmas_analistas else None,
        ),
    )

  if ruta_f_elab and os.path.exists(ruta_f_elab):
    f_lista = preparar_firma(
        ruta_f_elab, f"temp_pdf/rec_{os.path.basename(ruta_f_elab)}.png", 170
    )
    hoja.add_image(XLImage(f_lista), "B40")

  ruta_f_rev = next(
      (f for f in todas_firmas if "reviso" in os.path.basename(f).lower()), None
  )
  if ruta_f_rev and os.path.exists(ruta_f_rev):
    f_rev_lista = preparar_firma(ruta_f_rev, "temp_pdf/rec_reviso.png", 175)
    hoja.add_image(XLImage(f_rev_lista), "G40")

  id_archivo = (
      f"{datos_cert['Codigo_Emb']}_{datos_cert['Fecha_Clean']}_{datos_cert['Rango_Lote']}"
  )
  id_limpio = re.sub(r"[^A-Za-z0-9_-]", "_", id_archivo)
  ext_plantilla = os.path.splitext(ruta_plantilla)[1]
  excel_temp = f"temp_pdf/temp_{id_limpio}{ext_plantilla}"
  pdf_final = f"temp_pdf/Certificado_{id_limpio}.pdf"

  wb.save(excel_temp)
  subprocess.run(
      [
          "libreoffice",
          "--headless",
          "--convert-to",
          "pdf",
          "--outdir",
          "temp_pdf",
          excel_temp,
      ],
      check=True,
  )
  os.rename(f"temp_pdf/temp_{id_limpio}.pdf", pdf_final)
  os.remove(excel_temp)
  return pdf_final
st.title("🌿 Portal de Certificados de Calidad - Incauca S.A.")
st.caption("Consulta y descarga de certificados de calidad en formato PDF.")

modo_laboratorio = False
ruta_firma_sel = "AUTO"

with st.sidebar:
  st.header("🔐 Acceso Laboratorio")
  clave = st.text_input("Clave de Laboratorio:", type="password")
  if clave == "incauca2026":
    modo_laboratorio = True
    st.success("Modo Laboratorio activo")

    catalogo_firmas = obtener_catalogo_firmas()
    firma_elegida_label = st.selectbox(
        "✍️ Firma del analista en turno:", list(catalogo_firmas.keys())
    )
    ruta_firma_sel = catalogo_firmas[firma_elegida_label]

    st.divider()
    st.subheader("📤 Cargar Excel del Día")
    mes_destino = st.text_input(
        "Carpeta Mes (AAAA-MM):", value=datetime.now().strftime("%Y-%m")
    )
    archivos_lotes_up = st.file_uploader(
        "Subir Excel de Lotes", type=["xlsx"], accept_multiple_files=True
    )
    archivos_an_up = st.file_uploader(
        "Subir Excel de Análisis", type=["xlsx"], accept_multiple_files=True
    )
    if st.button("Guardar y Actualizar Portal", use_container_width=True):
      os.makedirs(f"datos/lotes/{mes_destino}", exist_ok=True)
      os.makedirs(f"datos/analisis/{mes_destino}", exist_ok=True)
      fechas_actualizadas = list()

      for f in archivos_lotes_up:
        ruta_guardada = f"datos/lotes/{mes_destino}/{f.name}"
        with open(ruta_guardada, "wb") as out:
          out.write(f.getbuffer())
        fechas_actualizadas.extend(extraer_fechas_de_excel(ruta_guardada))

      for f in archivos_an_up:
        ruta_guardada = f"datos/analisis/{mes_destino}/{f.name}"
        with open(ruta_guardada, "wb") as out:
          out.write(f.getbuffer())
        fechas_actualizadas.extend(extraer_fechas_de_excel(ruta_guardada))

      if ruta_firma_sel != "AUTO" and fechas_actualizadas:
        guardar_asignacion_firmas(fechas_actualizadas, ruta_firma_sel)

      st.cache_data.clear()
      st.success(
          f"¡Actualizado! Firma vinculada a {len(set(fechas_actualizadas))} día(s)."
      )
      st.rerun()

    st.divider()
    st.subheader("🖋️ Asignar Firma a un Día")
    fecha_manual = st.date_input("Fecha de producción:")
    if st.button("Fijar firma para esta fecha", use_container_width=True):
      if ruta_firma_sel == "AUTO":
        st.warning("Selecciona primero un analista arriba.")
      else:
        guardar_asignacion_firmas(
            [fecha_manual.strftime("%Y-%m-%d")], ruta_firma_sel
        )
        st.success(
            f"Firma de {firma_elegida_label} fijada para el"
            f" {fecha_manual.strftime('%d/%m/%Y')}."
        )

df_certificados, df_auditoria_global, errores_lectura = cargar_y_ponderar_datos()

if errores_lectura and modo_laboratorio:
  for err in errores_lectura:
    st.warning(err)

if modo_laboratorio:
  tab_certs, tab_aud = st.tabs(
      ["📄 Certificados y Descarga", "🔍 Auditoría de Datos (Rev_data)"]
  )
else:
  tab_certs = st.container()
  tab_aud = None
with tab_certs:
  if df_certificados.empty:
    archivos_l = glob.glob("datos/lotes/**/*.xlsx", recursive=True)
    archivos_a = glob.glob("datos/analisis/**/*.xlsx", recursive=True)
    st.info(
        f"Archivos detectados -> Lotes: {len(archivos_l)} | Análisis:"
        f" {len(archivos_a)}. Sube ambos grupos en el panel izquierdo o GitHub."
    )
  else:
    if not modo_laboratorio:
      df_visible = df_certificados[df_certificados["Aprobado"] == True]
    else:
      ver_bloqueados = st.checkbox(
          "👁️ Mostrar también lotes bloqueados (sin compuesta o fuera de"
          " requisito)",
          value=True,
      )
      df_visible = (
          df_certificados
          if ver_bloqueados
          else df_certificados[df_certificados["Aprobado"] == True]
      )

    col_f1, col_f2 = st.columns([1, 2])
    with col_f1:
      meses_disp = sorted(df_visible["Mes"].unique(), reverse=True)
      if not meses_disp:
        st.warning("No hay certificados aprobados disponibles.")
      else:
        mes_sel = st.selectbox("📅 Seleccionar Mes:", meses_disp)
    with col_f2:
      busqueda_lote = st.text_input(
          "🔍 Buscar por número de lote (opcional):",
          placeholder="Ej. 79171 o 400030",
      ).strip()

    if meses_disp:
      df_mes = df_visible[df_visible["Mes"] == mes_sel]

      if busqueda_lote:
        df_filtrado = df_mes[
            df_mes["Rango_Lote"].str.contains(
                busqueda_lote, case=False, na=False
            )
        ]
        st.subheader(f"Resultados de búsqueda para '{busqueda_lote}':")
      else:
        st.subheader("1️⃣ Selecciona el Tipo de Azúcar:")
        if "linea_sel" not in st.session_state:
          st.session_state["linea_sel"] = "Crudo Seco"

        cols_lineas = st.columns(len(CONFIG_LINEAS))
        for i, (nombre_linea, info) in enumerate(CONFIG_LINEAS.items()):
          conteo = len(
              df_mes[
                  (df_mes["Linea"] == nombre_linea)
                  & (df_mes["Aprobado"] == True)
              ]
          )
          with cols_lineas[i]:
            if st.button(
                f"{info['icono']} {nombre_linea}\n({conteo} disponibles)",
                use_container_width=True,
                type=(
                    "primary"
                    if st.session_state["linea_sel"] == nombre_linea
                    else "secondary"
                ),
            ):
              st.session_state["linea_sel"] = nombre_linea
              st.rerun()

        linea_activa = st.session_state["linea_sel"]
        df_linea = df_mes[df_mes["Linea"] == linea_activa]

        st.subheader(f"2️⃣ Presentaciones disponibles en {linea_activa}:")
        presentaciones = sorted(df_linea["Embalaje"].unique())
        if not presentaciones:
          st.warning(
              f"No hay lotes registrados para {linea_activa} en {mes_sel}."
          )
          df_filtrado = pd.DataFrame()
        else:
          pres_sel = st.selectbox(
              "Elige el código de presentación:", presentaciones
          )
          df_filtrado = df_linea[df_linea["Embalaje"] == pres_sel]

      if not df_filtrado.empty:
        st.subheader("3️⃣ Certificados Disponibles:")
        for idx, row in df_filtrado.iterrows():
          with st.container(border=True):
            c1, c2, c3 = st.columns([2, 4, 2])
            c1.markdown(
                f"**📅 Fecha:** {datetime.strptime(row['Fecha_Clean'], '%Y-%m-%d').strftime('%d/%m/%Y')}\n\n"
                f"**📦 Código:** `{row['Codigo_Emb']}`"
            )
            c2.markdown(
                f"**🔢 Lotes del día:** `{row['Rango_Lote']}`\n\n"
                f"**⚖️ Producción total:** **{row['Cant_Total']} QQ**"
            )

            with c3:
              if not row["Aprobado"]:
                st.error(f"🚫 No generado:\n{row['Motivo_Rechazo']}")
              else:
                key_btn = f"btn_{row['Fecha_Clean']}_{row['Codigo_Emb']}_{idx}"
                if st.button(
                    "📄 Generar PDF", key=key_btn, use_container_width=True
                ):
                  try:
                    with st.spinner("Generando certificado PDF..."):
                      ruta_pdf = generar_certificado_pdf(
                          row.to_dict(), ruta_firma_sel
                      )
                    with open(ruta_pdf, "rb") as f_pdf:
                      st.download_button(
                          label="⬇️ Descargar PDF",
                          data=f_pdf,
                          file_name=os.path.basename(ruta_pdf),
                          mime="application/pdf",
                          key=f"dl_{key_btn}",
                          use_container_width=True,
                      )
                  except Exception as e:
                    st.error(f"Error: {e}")

if modo_laboratorio and tab_aud is not None:
  with tab_aud:
    st.subheader("🔍 Auditoría de Calidad de Datos (Rev_data)")
    st.write(
        "Revisión automática de rangos críticos, campos obligatorios y reglas"
        " de muestra compuesta antes de certificar."
    )

    with st.expander("⚡ Auditar un archivo Excel rápido (sin publicarlo)"):
      archivo_test = st.file_uploader(
          "Selecciona el archivo exportado de Biosalc/SAP:",
          type=["xlsx"],
          key="aud_rapida",
      )
      if archivo_test:
        df_t, _ = leer_excel_analisis_limpio(archivo_test)
        tipo_t, df_res_t = ejecutar_auditoria_dataframe(df_t)
        if tipo_t:
          if "Hora" in df_res_t.columns:
            df_res_t["Hora"] = df_res_t["Hora"].apply(limpiar_hora)
          if "Fecha" in df_res_t.columns:
            df_res_t["Fecha"] = pd.to_datetime(
                df_res_t["Fecha"], errors="coerce"
            ).dt.strftime("%d/%m/%Y")
          err_t = df_res_t[df_res_t["Estado_Auditoria"] != "Muestra OK"]
          st.info(
              f"Archivo detectado como **{tipo_t}** | Total filas:"
              f" {len(df_res_t)} | Con observaciones: **{len(err_t)}**"
          )
          st.dataframe(
              err_t if not err_t.empty else df_res_t, use_container_width=True
          )
        else:
          st.error("No se reconocieron las columnas de análisis en este archivo.")

    st.divider()

    if df_auditoria_global.empty:
      st.info("No hay archivos de análisis cargados para auditar.")
    else:
      col_a1, col_a2, col_a3 = st.columns([1.5, 1.5, 2])
      with col_a1:
        tipos_disp = ["Todos"] + sorted(
            df_auditoria_global["Tipo_Azucar"].unique().tolist()
        )
        tipo_aud_sel = st.selectbox("Filtrar por Tipo de Azúcar:", tipos_disp)
      with col_a2:
        solo_errores = st.checkbox(
            "🚨 Mostrar solo filas con observaciones", value=True
        )
      with col_a3:
        total_filas_aud = len(df_auditoria_global)
        total_err_aud = len(
            df_auditoria_global[
                df_auditoria_global["Estado_Auditoria"] != "Muestra OK"
            ]
        )
        st.metric(
            "Resumen General de Muestras",
            f"{total_filas_aud - total_err_aud} OK / {total_filas_aud} Total",
            delta=(
                f"-{total_err_aud} con observaciones"
                if total_err_aud > 0
                else "0 errores"
            ),
            delta_color="inverse",
        )

      df_ver_aud = df_auditoria_global.copy()
      if tipo_aud_sel != "Todos":
        df_ver_aud = df_ver_aud[df_ver_aud["Tipo_Azucar"] == tipo_aud_sel]
      if solo_errores:
        df_ver_aud = df_ver_aud[
            df_ver_aud["Estado_Auditoria"] != "Muestra OK"
        ]

      df_limpio_aud = df_ver_aud.copy()
      if "Fecha_Clean" in df_limpio_aud.columns:
        df_limpio_aud["Fecha"] = pd.to_datetime(
            df_limpio_aud["Fecha_Clean"]
        ).dt.strftime("%d/%m/%Y")
      if "Hora_Clean" in df_limpio_aud.columns:
        df_limpio_aud["Hora"] = df_limpio_aud["Hora_Clean"]

      def estilo_rev_data(row):
        if row["Estado_Auditoria"] != "Muestra OK":
          return [
              (
                  "background-color: #FFFFCC; color: #CC0000; font-weight: bold"
                  if col == "Estado_Auditoria"
                  else "background-color: #FFFFCC; color: #000000"
              )
              for col in row.index
          ]
        return [
            (
                "color: #008000; font-weight: bold"
                if col == "Estado_Auditoria"
                else ""
            )
            for col in row.index
        ]

      cols_ocultar = [
          "Fecha_Clean",
          "Hora_Clean",
          "Turno",
          "Analista_Firma",
          "Tipo_Analisis",
      ]
      df_mostrar = df_limpio_aud.drop(
          columns=[c for c in cols_ocultar if c in df_limpio_aud.columns]
      )

      st.dataframe(
          df_mostrar.style.apply(estilo_rev_data, axis=1),
          use_container_width=True,
          height=450,
      )

      buffer_excel = io.BytesIO()
      with pd.ExcelWriter(buffer_excel, engine="openpyxl") as writer:
        df_mostrar.to_excel(writer, sheet_name="Rev_data", index=False)
      st.download_button(
          label="📥 Descargar Reporte Rev_data en Excel",
          data=buffer_excel.getvalue(),
          file_name=f"Auditoria_Rev_data_{datetime.now().strftime('%Y%m%d')}.xlsx",
          mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      )
