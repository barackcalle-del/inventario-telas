from datetime import datetime
import os
import pandas as pd
import pytz
import streamlit as st

st.set_page_config(
    page_title="Inventario de Telas - Mamá", page_icon="🧵", layout="wide"
)

TZ_BOLIVIA = pytz.timezone("America/La_Paz")
ARCHIVO_INVENTARIO = "inventario_telas.xlsx"
ARCHIVO_HISTORIAL = "historial_movimientos.xlsx"

COLS_INV = [
    "ID",
    "Tipo de Tela",
    "Color",
    "Rollos",
    "Metros Stock",
    "Precio (Bs)",
]
COLS_HIST = [
    "Fecha",
    "Hora",
    "Tela / Color",
    "Acción",
    "Cantidad (Rollos)",
    "Quién retiró",
]

COLORES_REALES = [
    "Negro",
    "Blanco",
    "Beige",
    "Hueso",
    "Marrón Oscuro",
    "Marrón Claro (Caramelo)",
    "Azul Marino",
    "Gris Oscuro (Plomo)",
    "Gris Claro",
    "Vino / Bordó",
    "Rojo",
    "Verde Militar",
    "Azul Rey",
    "Amarillo",
    "Naranja",
    "Rosa / Rosado",
    "Turquesa",
    "Lila / Morado",
    "Melón",
    "Camel",
]


def obtener_password() -> str:
  try:
    if "APP_PASSWORD" in st.secrets:
      return str(st.secrets["APP_PASSWORD"])
  except Exception:
    pass
  return "telas123"


def tiene_gsheets() -> bool:
  try:
    return bool(
        "gcp_service_account" in st.secrets
        and (
            "gsheets_spreadsheet_id" in st.secrets
            or "gsheets_spreadsheet_url" in st.secrets
        )
    )
  except Exception:
    return False


@st.cache_resource
def abrir_hoja_sheets():
  import gspread
  from google.oauth2.service_account import Credentials

  scopes = [
      "https://www.googleapis.com/auth/spreadsheets",
      "https://www.googleapis.com/auth/drive",
  ]
  creds = Credentials.from_service_account_info(
      dict(st.secrets["gcp_service_account"]), scopes=scopes
  )
  client = gspread.authorize(creds)
  if "gsheets_spreadsheet_id" in st.secrets:
    return client.open_by_key(str(st.secrets["gsheets_spreadsheet_id"]).strip())
  return client.open_by_url(str(st.secrets["gsheets_spreadsheet_url"]).strip())


def _obtener_o_crear_ws(sh, nombre: str, cols: list[str]):
  try:
    ws = sh.worksheet(nombre)
  except Exception:
    ws = sh.add_worksheet(title=nombre, rows=1000, cols=max(12, len(cols) + 2))
  return ws


def _leer_pestana(sh, nombre: str, cols: list[str]) -> pd.DataFrame:
  ws = _obtener_o_crear_ws(sh, nombre, cols)
  valores = ws.get_all_values()
  if not valores:
    return pd.DataFrame(columns=cols)
  encabezados = [str(h).strip() for h in valores[0]]
  filas = valores[1:]
  if not filas:
    return pd.DataFrame(columns=cols)
  ancho_fila = max(len(f) for f in filas)
  cols_leer = (
      encabezados[:ancho_fila]
      if ancho_fila < len(encabezados)
      else encabezados
  )
  filas_ajustadas = [
      f[: len(cols_leer)] + [""] * max(0, len(cols_leer) - len(f))
      for f in filas
  ]
  df = pd.DataFrame(filas_ajustadas, columns=cols_leer)
  for c in cols:
    if c not in df.columns:
      df[c] = ""
  return df[cols].copy()


def _escribir_pestana(sh, nombre: str, df: pd.DataFrame, cols: list[str]) -> None:
  ws = _obtener_o_crear_ws(sh, nombre, cols)
  limpio = df[cols].copy().fillna("")
  payload = [cols] + limpio.astype(str).values.tolist()
  ws.clear()
  try:
    ws.update(values=payload, range_name="A1")
  except TypeError:
    ws.update("A1", payload)


def _normalizar_inv(df: pd.DataFrame) -> pd.DataFrame:
  if df is None or df.empty:
    return pd.DataFrame(columns=COLS_INV)
  df = df.copy()
  for c in COLS_INV:
    if c not in df.columns:
      df[c] = ""
  df["ID"] = pd.to_numeric(df["ID"], errors="coerce").fillna(0).astype(int)
  df["Tipo de Tela"] = (
      df["Tipo de Tela"].fillna("Cuerina").astype(str).str.strip()
  )
  df.loc[df["Tipo de Tela"] == "", "Tipo de Tela"] = "Cuerina"
  df["Color"] = df["Color"].fillna("").astype(str).str.strip()
  df = df[df["Color"] != ""]
  df["Rollos"] = pd.to_numeric(df["Rollos"], errors="coerce").fillna(0.0)
  df["Metros Stock"] = (
      pd.to_numeric(df["Metros Stock"], errors="coerce").fillna(0.0)
  )
  df["Precio (Bs)"] = (
      pd.to_numeric(df["Precio (Bs)"], errors="coerce").fillna(30.0)
  )
  df = df.reset_index(drop=True)
  if (df["ID"] <= 0).any():
    df["ID"] = range(1, len(df) + 1)
  return df[COLS_INV]


PASSWORD_SECRETA = obtener_password()
if "autenticado" not in st.session_state:
  st.session_state.autenticado = False

if not st.session_state.autenticado:
  st.title("🔒 Control de Telas - Acceso Restringido")
  st.write("Introduce la contraseña para ingresar al sistema.")
  with st.form("form_login"):
    input_pass = st.text_input("Contraseña", type="password")
    submit_pass = st.form_submit_button("Ingresar")
    if submit_pass:
      if input_pass == PASSWORD_SECRETA:
        st.session_state.autenticado = True
        st.rerun()
      else:
        st.error("Contraseña incorrecta.")
  st.stop()


def crear_inventario_inicial() -> pd.DataFrame:
  return pd.DataFrame([
      {
          "ID": i,
          "Tipo de Tela": "Cuerina",
          "Color": color,
          "Rollos": 1.0,
          "Metros Stock": 50.0,
          "Precio (Bs)": 30.0,
      }
      for i, color in enumerate(COLORES_REALES, start=1)
  ])


def cargar_inventario() -> tuple[pd.DataFrame, str]:
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      df = _leer_pestana(sh, "stock", COLS_INV)
      norm = _normalizar_inv(df)
      if not norm.empty:
        return norm, "Google
