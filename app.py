from copy import copy
from datetime import datetime, time
import glob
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

# ==============================================================================
# 1. REGLAS DE NEGOCIO, CELDAS Y REQUISITOS OFICIALES (MÍNIMO / MÁXIMO)
# ==============================================================================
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

# ==============================================================================
# 2. FUNCIONES DE REGISTRO DE FIRMAS POR DÍA Y AUXILIARES
# ==============================================================================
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
      f"No se encontró plantilla para {clave}. Archivos disponibles: {candidatos}"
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

# ==============================================================================
# 3. CARGA RECURSIVA, LÓGICA DE COMPUESTAS, PONDERACIÓN Y VALIDACIÓN
# ==============================================================================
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

  for ruta in archivos_analisis:
    try:
      df_top = pd.read_excel(ruta, header=None, nrows=10)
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

      df_an = pd.read_excel(ruta, skiprows=fila_enc)
      df_an.columns = [str(c).strip() for c in df_an.columns]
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
    except Exception as e:
      errores_lectura.append(f"Error leyendo {os.path.basename(ruta)}: {e}")

  if not registros_lotes or not lista_analisis:
    return pd.DataFrame(), errores_lectura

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
  return df_res, errores_lectura

# ==============================================================================
# 4. GENERADOR DE PDF INDIVIDUAL AL HACER CLIC
# ==============================================================================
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

  # --- PRIORIDAD DE FIRMA: 1) Manual actual, 2) Registro del día, 3) Excel ---
  os.makedirs("temp_pdf", exist_ok=True)
  todas_firmas = glob.glob("firmas/*.*")
  registro_dias = cargar_asignacion_firmas()
  fecha_cert = datos_cert["Fecha_Clean"]

  ruta_f_elab = None
  if ruta_firma_manual != "AUTO" and os.path.exists(ruta_firma_manual):
    ruta_f_elab = ruta_firma_manual
  elif fecha_cert in registro_dias and os.path.exists(registro_dias[fecha_cert]):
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

# ==============================================================================
# 5. INTERFAZ VISUAL WEB
# ==============================================================================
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
    mes_destino = st.text_input("Carpeta Mes (AAAA-MM):", value="2026-11")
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

      # Vincular la firma elegida a todos los días contenidos en los archivos subidos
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

df_certificados, errores_lectura = cargar_y_ponderar_datos()

if errores_lectura and modo_laboratorio:
  for err in errores_lectura:
    st.warning(err)

if df_certificados.empty:
  archivos_l = glob.glob("datos/lotes/**/*.xlsx", recursive=True)
  archivos_a = glob.glob("datos/analisis/**/*.xlsx", recursive=True)
  st.info(
      f"Archivos detectados actualmente -> Lotes: {len(archivos_l)} | Análisis:"
      f" {len(archivos_a)}. Sube ambos grupos desde el panel izquierdo o en"
      " GitHub."
  )
  st.stop()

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

# Barra superior limpia para el cliente: Solo Mes y Buscador de Lote
col_f1, col_f2 = st.columns([1, 2])
with col_f1:
  meses_disp = sorted(df_visible["Mes"].unique(), reverse=True)
  if not meses_disp:
    st.warning("No hay certificados aprobados disponibles.")
    st.stop()
  mes_sel = st.selectbox("📅 Seleccionar Mes:", meses_disp)
with col_f2:
  busqueda_lote = st.text_input(
      "🔍 Buscar por número de lote (opcional):",
      placeholder="Ej. 79171 o 400030",
  ).strip()

df_mes = df_visible[df_visible["Mes"] == mes_sel]

if busqueda_lote:
  df_filtrado = df_mes[
      df_mes["Rango_Lote"].str.contains(busqueda_lote, case=False, na=False)
  ]
  st.subheader(f"Resultados de búsqueda para '{busqueda_lote}':")
else:
  st.subheader("1️⃣ Selecciona el Tipo de Azúcar:")
  if "linea_sel" not in st.session_state:
    st.session_state["linea_sel"] = "Crudo Seco"

  cols_lineas = st.columns(len(CONFIG_LINEAS))
  for i, (nombre_linea, info) in enumerate(CONFIG_LINEAS.items()):
    conteo = len(
        df_mes[(df_mes["Linea"] == nombre_linea) & (df_mes["Aprobado"] == True)]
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
    st.warning(f"No hay lotes registrados para {linea_activa} en {mes_sel}.")
    st.stop()

  pres_sel = st.selectbox("Elige el código de presentación:", presentaciones)
  df_filtrado = df_linea[df_linea["Embalaje"] == pres_sel]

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
        if st.button("📄 Generar PDF", key=key_btn, use_container_width=True):
          try:
            with st.spinner("Generando certificado PDF..."):
              ruta_pdf = generar_certificado_pdf(row.to_dict(), ruta_firma_sel)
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
