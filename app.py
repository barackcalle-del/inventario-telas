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
    return client.open_by_key(str(st.secrets["gsheets_spreadsheet_id"]))
  return client.open_by_url(str(st.secrets["gsheets_spreadsheet_url"]))


def _leer_pestana(sh, nombre: str, cols: list[str]) -> pd.DataFrame | None:
  try:
    ws = sh.worksheet(nombre)
  except Exception:
    ws = sh.add_worksheet(title=nombre, rows=1000, cols=12)
  rows = ws.get_all_records()
  if not rows:
    return None
  df = pd.DataFrame(rows)
  for c in cols:
    if c not in df.columns:
      df[c] = ""
  return df[cols]


def _escribir_pestana(sh, nombre: str, df: pd.DataFrame, cols: list[str]) -> None:
  try:
    ws = sh.worksheet(nombre)
  except Exception:
    ws = sh.add_worksheet(title=nombre, rows=1000, cols=12)
  limpio = df[cols].copy().fillna("")
  payload = [cols] + limpio.astype(str).values.tolist()
  ws.clear()
  ws.update("A1", payload)


def _normalizar_inv(df: pd.DataFrame) -> pd.DataFrame:
  df = df.copy()
  df["ID"] = pd.to_numeric(df["ID"], errors="coerce").fillna(0).astype(int)
  df["Tipo de Tela"] = df["Tipo de Tela"].fillna("Cuerina").astype(str)
  df["Color"] = df["Color"].fillna("").astype(str)
  df["Rollos"] = pd.to_numeric(df["Rollos"], errors="coerce").fillna(0.0)
  df["Metros Stock"] = pd.to_numeric(df["Metros Stock"], errors="coerce").fillna(0.0)
  df["Precio (Bs)"] = pd.to_numeric(df["Precio (Bs)"], errors="coerce").fillna(30.0)
  return df.reset_index(drop=True)


# --- Login ---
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
  datos = [
      {
          "ID": i,
          "Tipo de Tela": "Cuerina",
          "Color": color,
          "Rollos": 1.0,
          "Metros Stock": 50.0,
          "Precio (Bs)": 30.0,
      }
      for i, color in enumerate(COLORES_REALES, start=1)
  ]
  return pd.DataFrame(datos)


def cargar_inventario() -> tuple[pd.DataFrame, str]:
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      df = _leer_pestana(sh, "stock", COLS_INV)
      if df is not None and not df.empty:
        return _normalizar_inv(df), "Google Sheets (persistente)"
      inicial = crear_inventario_inicial()
      _escribir_pestana(sh, "stock", inicial, COLS_INV)
      return inicial, "Google Sheets (persistente)"
    except Exception as e:
      st.error(f"Error conectando a Google Sheets (stock): {e}")

  if os.path.exists(ARCHIVO_INVENTARIO):
    try:
      df = pd.read_excel(ARCHIVO_INVENTARIO)
      if all(c in df.columns for c in COLS_INV):
        return _normalizar_inv(df), "Excel local (temporal)"
    except Exception:
      pass

  inicial = crear_inventario_inicial()
  inicial.to_excel(ARCHIVO_INVENTARIO, index=False)
  return inicial, "Excel local (temporal)"


def guardar_inventario(df: pd.DataFrame) -> None:
  limpio = _normalizar_inv(df)
  limpio.to_excel(ARCHIVO_INVENTARIO, index=False)
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      _escribir_pestana(sh, "stock", limpio, COLS_INV)
    except Exception as e:
      st.error(f"No se pudo guardar en Google Sheets (stock): {e}")


def cargar_historial() -> pd.DataFrame:
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      df = _leer_pestana(sh, "movimientos", COLS_HIST)
      if df is not None:
        return df
      return pd.DataFrame(columns=COLS_HIST)
    except Exception as e:
      st.error(f"Error conectando a Google Sheets (movimientos): {e}")

  if os.path.exists(ARCHIVO_HISTORIAL):
    try:
      return pd.read_excel(ARCHIVO_HISTORIAL)
    except Exception:
      pass
  return pd.DataFrame(columns=COLS_HIST)


def registrar_movimiento(tela, accion, cantidad, persona):
  df_h = cargar_historial()
  now_bolivia = datetime.now(TZ_BOLIVIA)
  nuevo = pd.DataFrame([{
      "Fecha": now_bolivia.strftime("%Y-%m-%d"),
      "Hora": now_bolivia.strftime("%H:%M:%S"),
      "Tela / Color": tela,
      "Acción": accion,
      "Cantidad (Rollos)": cantidad,
      "Quién retiró": persona,
  }])
  df_h = pd.concat([df_h, nuevo], ignore_index=True)
  df_h.to_excel(ARCHIVO_HISTORIAL, index=False)
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      _escribir_pestana(sh, "movimientos", df_h, COLS_HIST)
    except Exception as e:
      st.error(f"No se pudo guardar en Google Sheets (movimientos): {e}")


if "inventario" not in st.session_state:
  inv_cargado, modo_guardado = cargar_inventario()
  st.session_state.inventario = inv_cargado
  st.session_state.modo_guardado = modo_guardado
else:
  modo_guardado = st.session_state.get("modo_guardado", "Excel local (temporal)")

st.title("🧵 Control de Inventario de Cuerina")
st.caption(f"Guardado: **{modo_guardado}**")
st.markdown(
    "💡 **Regla clave:** 1 Rollo = 50 metros exactos. Al pulsar los botones"
    " de sumar o restar, los metros se calculan solos al instante."
)
st.markdown("---")

tab1, tab_entrada, tab2, tab3, tab4 = st.tabs([
    "📦 Stock Actual",
    "📥 Entrada de Mercadería",
    "📝 Registrar Salida (Anotar)",
    "📅 Historial y Notas por Fecha",
    "⚙️ Modificar Nombres de Telas",
])

with tab1:
  st.subheader("📋 Lista de Telas y Colores Disponibles")
  total_rollos = st.session_state.inventario["Rollos"].sum()
  total_metros = st.session_state.inventario["Metros Stock"].sum()

  c1, c2 = st.columns(2)
  c1.metric("Total Rollos Almacenados", f"{total_rollos:.1f} rollos")
  c2.metric("Metros Totales en Stock", f"{total_metros:.1f} mts")
  st.markdown("---")

  bajos = st.session_state.inventario[st.session_state.inventario["Rollos"] < 2.0]
  if not bajos.empty:
    colores_bajos = ", ".join(bajos["Color"].tolist())
    st.warning(
        f"⚠️ **Atención:** Los siguientes colores tienen menos de 2 rollos en"
        f" stock: {colores_bajos}"
    )

  for index, row in st.session_state.inventario.iterrows():
    with st.container():
      col_info, col_controls, col_btn = st.columns([3, 3, 1.5])
      with col_info:
        st.markdown(f"### 🏷️ {row['Color']}")
        st.write(
            f"📦 **Rollos:** {row['Rollos']} | 📏 **Metros:**"
            f" {row['Metros Stock']} mts"
        )
        st.write(f"💰 **Precio/m:** {row['Precio (Bs)']} Bs")

      with col_controls:
        st.write("Ajuste Rápido:")
        sub1, sub2 = st.columns(2)
        with sub1:
          if st.button("➕ 1 Rollo", key=f"plus_{index}"):
            st.session_state.inventario.at[index, "Rollos"] += 1.0
            st.session_state.inventario.at[index, "Metros Stock"] = (
                st.session_state.inventario.at[index, "Rollos"] * 50.0
            )
            guardar_inventario(st.session_state.inventario)
            registrar_movimiento(
                f"{row['Tipo de Tela']} - {row['Color']}",
                "Entrada de mercadería (+1 rollo)",
                1.0,
                "Sistema",
            )
            st.rerun()
        with sub2:
          if st.button("➖ 1 Rollo", key=f"minus_{index}"):
            if st.session_state.inventario.at[index, "Rollos"] >= 1.0:
              st.session_state.inventario.at[index, "Rollos"] -= 1.0
              st.session_state.inventario.at[index, "Metros Stock"] = (
                  st.session_state.inventario.at[index, "Rollos"] * 50.0
              )
              guardar_inventario(st.session_state.inventario)
              registrar_movimiento(
                  f"{row['Tipo de Tela']} - {row['Color']}",
                  "Salida Rápida",
                  1.0,
                  "Ajuste Directo",
              )
              st.rerun()
            else:
              st.warning("No hay rollos suficientes.")

      with col_btn:
        st.write("")
        if st.button("🗑️ Borrar", key=f"del_{index}"):
          st.session_state.inventario = (
              st.session_state.inventario.drop(index).reset_index(drop=True)
          )
          guardar_inventario(st.session_state.inventario)
          st.rerun()
      st.divider()

with tab_entrada:
  st.subheader("📥 Registrar Entrada de Mercadería")
  with st.form("form_entrada_mercaderia", clear_on_submit=True):
    col_a, col_b = st.columns([2, 1])
    colores_existentes = [""] + sorted(
        st.session_state.inventario["Color"].unique().tolist()
    )
    color_sel = col_a.selectbox("Color existente", colores_existentes)
    color_nuevo = col_b.text_input("O escribir color nuevo")

    c1, c2, c3 = st.columns(3)
    rollos_ent = c1.number_input("Rollos ingresados", min_value=0.0, step=0.5, value=1.0)
    metros_extra = c2.number_input("Metros extra", min_value=0.0, step=1.0, value=0.0)
    costo_total = c3.number_input(
        "Costo total (sin desglosar IVA)", min_value=0.0, step=10.0, value=0.0
    )

    proveedor = st.text_input("Proveedor / Lote / Guía")
    nota_ent = st.text_input("Nota de entrada (opcional)")
    btn_entrada = st.form_submit_button("Guardar Entrada de Mercadería")

    if btn_entrada:
      color_final = (color_nuevo or color_sel).strip()
      metros_sumar = rollos_ent * 50.0 + metros_extra
      if not color_final:
        st.error("Selecciona o escribe un color.")
      elif metros_sumar <= 0:
        st.error("La cantidad ingresada debe ser mayor a 0.")
      else:
        mask = st.session_state.inventario["Color"].str.lower() == color_final.lower()
        if mask.any():
          idx = st.session_state.inventario[mask].index[0]
          st.session_state.inventario.at[idx, "Metros Stock"] = (
              float(st.session_state.inventario.at[idx, "Metros Stock"]) + metros_sumar
          )
          st.session_state.inventario.at[idx, "Rollos"] = round(
              float(st.session_state.inventario.at[idx, "Metros Stock"]) / 50.0, 2
          )
          tipo_tela = st.session_state.inventario.at[idx, "Tipo de Tela"]
        else:
          nuevo_id = (
              int(st.session_state.inventario["ID"].max() + 1)
              if not st.session_state.inventario.empty
              else 1
          )
          tipo_tela = "Cuerina"
          fila = pd.DataFrame([{
              "ID": nuevo_id,
              "Tipo de Tela": tipo_tela,
              "Color": color_final,
              "Rollos": round(metros_sumar / 50.0, 2),
              "Metros Stock": metros_sumar,
              "Precio (Bs)": 30.0,
          }])
          st.session_state.inventario = pd.concat(
              [st.session_state.inventario, fila], ignore_index=True
          )

        guardar_inventario(st.session_state.inventario)
        detalle = f"Entrada mercadería ({metros_sumar:.1f} m"
        if costo_total > 0:
          detalle += f", costo {costo_total:.2f}"
        if nota_ent.strip():
          detalle += f", {nota_ent.strip()}"
        detalle += ")"
        registrar_movimiento(
            f"{tipo_tela} - {color_final}",
            detalle,
            round(metros_sumar / 50.0, 2),
            proveedor.strip() or "Proveedor",
        )
        st.success(f"Entrada guardada: +{metros_sumar:.1f} m en {color_final}.")
        st.rerun()

with tab2:
  st.subheader("📝 Registrar Salida de Tela (Anotar Quién y Cuándo)")
  with st.form("form_salida"):
    colores_disp = (
        st.session_state.inventario["Tipo de Tela"]
        + " - "
        + st.session_state.inventario["Color"]
    ).tolist()
    tela_elegida = st.selectbox("Selecciona el Color de Tela", colores_disp)
    cant_rollos = st.number_input(
        "¿Cuántos rollos se sacan? (1 rollo = 50 metros)",
        min_value=0.5,
        step=0.5,
        value=1.0,
    )
    persona = st.text_input("¿Quién retiró la tela? (Nombre del cliente/comprador)")
    nota = st.text_input("Nota o Detalle Extra (Opcional)")
    btn_registrar = st.form_submit_button("Confirmar Salida")

    if btn_registrar:
      if persona:
        idx = st.session_state.inventario[
            (
                st.session_state.inventario["Tipo de Tela"]
                + " - "
                + st.session_state.inventario["Color"]
            )
            == tela_elegida
        ].index
