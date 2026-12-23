import io
import os
import re
import base64
from datetime import datetime
import requests
import pandas as pd
import streamlit as st

st.set_page_config(
    page_title="Portal de Certificados de Calidad - Incauca S.A.",
    page_icon="🧪",
    layout="wide",
)

# ==============================================================================
# CONFIGURACIÓN DE GITHUB Y SECRETS
# ==============================================================================
GITHUB_REPO = st.secrets.get("GITHUB_REPO", "Y1972-r/certificados_incauca")
GITHUB_BRANCH = st.secrets.get("GITHUB_BRANCH", "main")
GITHUB_TOKEN = st.secrets.get("GITHUB_TOKEN", "")
DATA_DIR = "data"
FILE_HISTORICO = f"{DATA_DIR}/historico_auditorias.csv"


def github_get_file(path: str):
    if not GITHUB_TOKEN:
        return None, None
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{path}?ref={GITHUB_BRANCH}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }
    resp = requests.get(url, headers=headers, timeout=15)
    if resp.status_code == 200:
        data = resp.json()
        content = base64.b64decode(data["content"]).decode("utf-8")
        return content, data["sha"]
    return None, None


def github_upsert_file(path: str, content_str: str, message: str):
    if not GITHUB_TOKEN:
        return False, "No se encontró GITHUB_TOKEN en st.secrets."
    _, sha = github_get_file(path)
    url = f"https://api.github.com/repos/{GITHUB_REPO}/contents/{path}"
    headers = {
        "Authorization": f"Bearer {GITHUB_TOKEN}",
        "Accept": "application/vnd.github+json",
    }
    payload = {
        "message": message,
        "content": base64.b64encode(content_str.encode("utf-8")).decode("utf-8"),
        "branch": GITHUB_BRANCH,
    }
    if sha:
        payload["sha"] = sha
    resp = requests.put(url, headers=headers, json=payload, timeout=20)
    if resp.status_code in (200, 201):
        return True, "Sincronizado correctamente con GitHub."
    return False, f"Error GitHub ({resp.status_code}): {resp.text}"


# ==============================================================================
# FUNCIONES AUXILIARES DE VALIDACIÓN Y AUDITORÍA
# ==============================================================================
def _num_val(row, col):
    if col not in row or pd.isna(row[col]):
        return None
    raw = str(row[col]).strip()
    if raw == "" or raw.lower() in ("nan", "none", "null", "-"):
        return None
    raw_clean = raw.replace(",", ".")
    try:
        return float(raw_clean)
    except ValueError:
        return "NO_NUM"


def _add_err(errores, msg):
    if msg not in errores:
        errores.append(msg)


def validar_fila_blanco_especial(row):
    errores = []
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
            ("Ceniz.Az.Bco", "Falta Ceniz.Az.Bco (Req. por Pol)"),
            ("Gramos AzSO2", "Falta Gramos AzSO2 (Req. por Pol)"),
            ("SO2.Az.Bco", "Falta SO2.Az.Bco (Req. por Pol)"),
            ("Dens.Az.Bco", "Falta Dens.Az.Bco (Req. por Pol)"),
            ("AR Az Bco", "Falta AR Az Bco (Req. por Pol)"),
            ("PeMtraSedSuc", "Falta PeMtraSedSuc (Req. por Pol)"),
            ("SedAzSucro", "Falta SedAzSucro (Req. por Pol)"),
            ("PeMtraAzLim", "Falta PeMtraAzLim (Req. por Pol)"),
            ("LimadAz.Bco", "Falta LimadAz.Bco (Req. por Pol)"),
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
    _chk("Dens.Az.Bco", lambda v: v < 0.700 or v > 0.900, "Densidad fuera de rango (0.700-0.900)")
    _chk("AR Az Bco", lambda v: v < 0.002 or v > 0.06, "AR fuera de rango (0.002-0.060)")
    _chk("PeMtraSedSuc", lambda v: v != 300 and v != 500, "PeMtraSedSuc debe ser 300 o 500")
    _chk("SedAzSucro", lambda v: v < 1 or v > 75, "SedAzSucro fuera de rango (1-75)")
    _chk("PeMtraAzLim", lambda v: v != 1000, "PeMtraAzLim != 1000")
    _chk("LimadAz.Bco", lambda v: v < 0.3 or v > 10, "Limad fuera de rango (0.3-10)")
    _chk("C.V. Az.Bco", lambda v: v < 20 or v > 50, "C.V. fuera de rango (20-50)")
    _chk("Gra.AcBcoTot", lambda v: v != 100, "Gra.AcBcoTot != 100")

    return "Muestra OK" if not errores else " | ".join(errores)


def detectar_columnas_blanco(df: pd.DataFrame):
    cols_excluir = {
        "Fecha",
        "Hora",
        "Turno",
        "Lote",
        "Producto",
        "Operador",
        "Resultado_Auditoria",
        "Observaciones",
    }
    return [c for c in df.columns if c not in cols_excluir]


def ejecutar_auditoria_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    df_res = df.copy()
    df_res.columns = [str(c).strip() for c in df_res.columns]
    df_res["Resultado_Auditoria"] = df_res.apply(validar_fila_blanco_especial, axis=1)
    df_res["Estado"] = df_res["Resultado_Auditoria"].apply(
        lambda x: "APROBADO" if x == "Muestra OK" else "CON HALLAZGOS"
    )
    return df_res


def cargar_historico() -> pd.DataFrame:
    contenido, _ = github_get_file(FILE_HISTORICO)
    if contenido:
        try:
            return pd.read_csv(io.StringIO(contenido))
        except Exception:
            pass
    if os.path.exists(FILE_HISTORICO):
        try:
            return pd.read_csv(FILE_HISTORICO)
        except Exception:
            pass
    return pd.DataFrame()


def guardar_historico(df_nuevo: pd.DataFrame):
    os.makedirs(DATA_DIR, exist_ok=True)
    df_hist = cargar_historico()
    df_nuevo = df_nuevo.copy()
    df_nuevo["Fecha_Registro_Portal"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    df_total = pd.concat([df_hist, df_nuevo], ignore_index=True) if not df_hist.empty else df_nuevo
    df_total.to_csv(FILE_HISTORICO, index=False, encoding="utf-8")
    csv_str = df_total.to_csv(index=False)
    ok, msg = github_upsert_file(
        FILE_HISTORICO,
        csv_str,
        f"Actualización automática auditoría ({datetime.now().strftime('%Y-%m-%d %H:%M')})",
    )
    return ok, msg


def generar_excel_descarga(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Auditoria_Calidad")
    return output.getvalue()


# ==============================================================================
# INTERFAZ DE USUARIO (STREAMLIT)
# ==============================================================================
def main():
    st.title("🧪 Portal de Certificados de Calidad - Incauca S.A.")
    st.markdown(
        "Validación automatizada de parámetros fisicoquímicos (**Blanco Especial**) y sincronización con repositorio."
    )

    with st.sidebar:
        st.header("Estado de Conexión")
        if GITHUB_TOKEN:
            st.success(f"Conectado a `{GITHUB_REPO}` ({GITHUB_BRANCH})")
        else:
            st.warning("Modo local: `GITHUB_TOKEN` no configurado en Secrets.")

        st.divider()
        st.subheader("Parámetros Clave Blanco Especial")
        st.caption("• PH: 6.0 - 7.6")
        st.caption("• Color: 15 - 393 UI")
        st.caption("• Turbidez: 2 - 243 UNT")
        st.caption("• Humedad: 0.005 - 0.064 %")
        st.caption("• Pol: 99.46 - 99.99 °Z")
        st.caption("• Densidad: 0.700 - 0.900 g/cm³")

    tab1, tab2 = st.tabs(["📋 Nueva Auditoría", "🗂️ Histórico Sincronizado"])

    with tab1:
        archivo = st.file_uploader(
            "Carga el archivo de laboratorio (.xlsx, .xls o .csv)",
            type=["xlsx", "xls", "csv"],
        )

        if archivo is not None:
            try:
                if archivo.name.lower().endswith(".csv"):
                    df_raw = pd.read_csv(archivo)
                else:
                    df_raw = pd.read_excel(archivo)

                st.subheader("Vista previa de datos cargados")
                st.dataframe(df_raw.head(10), use_container_width=True)

                if st.button("Ejecutar Auditoría de Calidad", type="primary"):
                    df_auditado = ejecutar_auditoria_dataframe(df_raw)
                    st.session_state["ultimo_resultado"] = df_auditado

            except Exception as e:
                st.error(f"No se pudo leer el archivo cargado: {e}")

        if "ultimo_resultado" in st.session_state:
            df_res = st.session_state["ultimo_resultado"]
            total_muestras = len(df_res)
            ok_count = int((df_res["Estado"] == "APROBADO").sum())
            err_count = total_muestras - ok_count

            st.divider()
            col1, col2, col3 = st.columns(3)
            col1.metric("Total Muestras", total_muestras)
            col2.metric("Muestras OK", ok_count)
            col3.metric("Con Hallazgos", err_count)

            filtro = st.radio(
                "Filtrar resultados:",
                ["Todas", "Solo Con Hallazgos", "Solo Aprobadas"],
                horizontal=True,
            )

            df_vista = df_res
            if filtro == "Solo Con Hallazgos":
                df_vista = df_res[df_res["Estado"] == "CON HALLAZGOS"]
            elif filtro == "Solo Aprobadas":
                df_vista = df_res[df_res["Estado"] == "APROBADO"]

            st.dataframe(df_vista, use_container_width=True)

            col_dl, col_sync = st.columns(2)
            with col_dl:
                excel_bytes = generar_excel_descarga(df_res)
                st.download_button(
                    label="📥 Descargar Reporte en Excel",
                    data=excel_bytes,
                    file_name=f"auditoria_incauca_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

            with col_sync:
                if st.button("☁️ Guardar y Sincronizar en GitHub"):
                    with st.spinner("Sincronizando con GitHub..."):
                        ok, msg = guardar_historico(df_res)
                        if ok:
                            st.success(msg)
                        else:
                            st.error(msg)

    with tab2:
        st.subheader("Registro Histórico de Auditorías")
        if st.button("🔄 Recargar Histórico"):
            st.rerun()

        df_hist = cargar_historico()
        if df_hist.empty:
            st.info("Aún no hay registros guardados en el histórico.")
        else:
            st.dataframe(df_hist, use_container_width=True)
            excel_hist = generar_excel_descarga(df_hist)
            st.download_button(
                label="📥 Descargar Histórico Completo (.xlsx)",
                data=excel_hist,
                file_name="historico_auditorias_incauca.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )


if __name__ == "__main__":
    main()
