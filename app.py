from datetime import datetime
import os
import pandas as pd
import pytz
import streamlit as st

st.set_page_config(
    page_title="Inventario de Telas - CUERINA NATITEX",
    page_icon="🧵",
    layout="wide",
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

INVENTARIO_INICIAL_DATOS = [
    ("Cuerina", "HDL - 336 Negro Mate II", 5.0, 35.0),
    ("Cuerina", "#28 Negro Matte III", 3.0, 35.0),
    ("Pana", "#1 Negro Mate (HDB - 569)", 389.0, 35.0),
    ("Cuerina", "04 Plomo Claro", 17.0, 35.0),
    ("Cuerina", "#24 Azul Eléctrico", 14.0, 35.0),
    ("Cuerina", "#19 Verde Bandera", 10.0, 35.0),
    ("Cuerina", "#9 Blanco", 10.0, 35.0),
    ("Cuerina", "#20 Lila", 9.0, 35.0),
    ("Cuerina", "#8 Azul Pastel", 9.0, 35.0),
    ("Cuerina", "#22 Amarillo", 8.0, 35.0),
    ("Cuerina", "#13 Beis Oscuro", 7.0, 35.0),
    ("Cuerina", "#11 Rojo", 6.0, 35.0),
    ("Cuerina", "#10 Vino", 5.0, 35.0),
    ("Cuerina", "#7 Naranja (cinta roja, metros variados)", 4.0, 35.0),
    ("Cuerina", "#17 Beis Intermedio", 4.0, 35.0),
    ("Cuerina", "#23 Verde Viva", 3.0, 35.0),
    ("Cuerina", "#21 Rosado", 3.0, 35.0),
    ("Cuerina", "Crespo Plomo", 1.0, 35.0),
    ("Cuerina", "#25 Celeste", 1.0, 35.0),
    ("Cuerina", "#3 Camel", 1.0, 35.0),
    ("Pana", "#2 Rojo", 8.0, 35.0),
    ("Pana", "#3 Vino", 6.0, 35.0),
    ("Pana", "#4 Plomo (HDB)", 2.0, 35.0),
    ("Sparta", "HDB 568 sparta) 1010", 7.0, 40.0),
    ("Sparta", "HDB 568 (sparta) 1014", 4.0, 40.0),
    ("Sparta", "HDB 568 (sparta) 1013", 4.0, 40.0),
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
      pd.to_numeric(df["Precio (Bs)"], errors="coerce").fillna(35.0)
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
          "Tipo de Tela": tipo,
          "Color": color,
          "Rollos": float(rollos),
          "Metros Stock": float(rollos) * 50.0,
          "Precio (Bs)": float(precio),
      }
      for i, (tipo, color, rollos, precio) in enumerate(
          INVENTARIO_INICIAL_DATOS, start=1
      )
  ])


def cargar_inventario() -> tuple[pd.DataFrame, str]:
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      df = _leer_pestana(sh, "stock", COLS_INV)
      norm = _normalizar_inv(df)
      if not norm.empty:
        return norm, "Google Sheets (persistente)"
      inicial = crear_inventario_inicial()
      _escribir_pestana(sh, "stock", inicial, COLS_INV)
      return inicial, "Google Sheets (persistente)"
    except Exception as e:
      st.error(f"Error leyendo Google Sheets (stock): {e}")

  if os.path.exists(ARCHIVO_INVENTARIO):
    try:
      df = pd.read_excel(ARCHIVO_INVENTARIO)
      norm = _normalizar_inv(df)
      if not norm.empty:
        return norm, "Excel local (temporal)"
    except Exception:
      pass

  inicial = crear_inventario_inicial()
  try:
    inicial.to_excel(ARCHIVO_INVENTARIO, index=False)
  except Exception:
    pass
  return inicial, "Excel local (temporal)"


def guardar_inventario(df: pd.DataFrame) -> bool:
  limpio = _normalizar_inv(df)
  try:
    limpio.to_excel(ARCHIVO_INVENTARIO, index=False)
  except Exception:
    pass
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      _escribir_pestana(sh, "stock", limpio, COLS_INV)
      return True
    except Exception as e:
      st.error(f"No se pudo guardar en Google Sheets (stock): {e}")
      return False
  return True


def cargar_historial() -> pd.DataFrame:
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      return _leer_pestana(sh, "movimientos", COLS_HIST)
    except Exception as e:
      st.error(f"Error leyendo Google Sheets (movimientos): {e}")

  if os.path.exists(ARCHIVO_HISTORIAL):
    try:
      df = pd.read_excel(ARCHIVO_HISTORIAL)
      for c in COLS_HIST:
        if c not in df.columns:
          df[c] = ""
      return df[COLS_HIST]
    except Exception:
      pass
  return pd.DataFrame(columns=COLS_HIST)


def registrar_movimiento(tela, accion, cantidad, persona) -> bool:
  df_h = cargar_historial()
  now_bolivia = datetime.now(TZ_BOLIVIA)
  nuevo = pd.DataFrame([{
      "Fecha": now_bolivia.strftime("%Y-%m-%d"),
      "Hora": now_bolivia.strftime("%H:%M:%S"),
      "Tela / Color": str(tela),
      "Acción": str(accion),
      "Cantidad (Rollos)": round(float(cantidad), 2),
      "Quién retiró": str(persona),
  }])
  df_h = pd.concat([df_h, nuevo], ignore_index=True)
  try:
    df_h.to_excel(ARCHIVO_HISTORIAL, index=False)
  except Exception:
    pass
  if tiene_gsheets():
    try:
      sh = abrir_hoja_sheets()
      _escribir_pestana(sh, "movimientos", df_h, COLS_HIST)
      return True
    except Exception as e:
      st.error(f"No se pudo guardar en Google Sheets (movimientos): {e}")
      return False
  return True


if "inventario" not in st.session_state:
  inv_cargado, modo_guardado = cargar_inventario()
  st.session_state.inventario = inv_cargado
  st.session_state.modo_guardado = modo_guardado
else:
  modo_guardado = st.session_state.get("modo_guardado", "Excel local (temporal)")

if "ultimo_aviso" not in st.session_state:
  st.session_state.ultimo_aviso = ""
if "salida_reset_id" not in st.session_state:
  st.session_state.salida_reset_id = 0
if "entrada_reset_id" not in st.session_state:
  st.session_state.entrada_reset_id = 0

if st.sidebar.button("🔄 Recargar desde Google Sheets"):
  abrir_hoja_sheets.clear()
  inv_cargado, modo_guardado = cargar_inventario()
  st.session_state.inventario = inv_cargado
  st.session_state.modo_guardado = modo_guardado
  st.rerun()

st.title("🧵 Control de Inventario de Cuerina")
st.caption(f"Guardado: **{modo_guardado}**")
if st.session_state.ultimo_aviso:
  st.success(st.session_state.ultimo_aviso)
st.markdown(
    "💡 **Regla clave:** 1 Rollo = 50 metros exactos. Precios: **35 Bs** "
    "(Cuerina/Pana) y **40 Bs** (Sparta)."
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
  inv = st.session_state.inventario
  total_rollos = float(inv["Rollos"].sum()) if not inv.empty else 0.0
  total_metros = float(inv["Metros Stock"].sum()) if not inv.empty else 0.0
  valor_total_bs = (
      float((inv["Metros Stock"] * inv["Precio (Bs)"]).sum())
      if not inv.empty
      else 0.0
  )

  c1, c2, c3 = st.columns(3)
  c1.metric("Total Rollos Almacenados", f"{total_rollos:.1f} rollos")
  c2.metric("Metros Totales en Stock", f"{total_metros:.1f} mts")
  c3.metric("Valor Estimado en Stock", f"{valor_total_bs:,.2f} Bs")
  st.markdown("---")

  if not inv.empty:
    bajos = inv[inv["Rollos"] < 2.0]
    if not bajos.empty:
      st.warning(
          "⚠️ **Atención:** Menos de 2 rollos en: "
          + ", ".join(bajos["Color"].tolist())
      )

    col_f1, col_f2 = st.columns([3, 1])
    filtro_color = col_f1.text_input(
        "🔎 Filtrar por color o tipo",
        placeholder="Ej. Negro, Pana, Sparta, HDL...",
    )
    solo_bajos = col_f2.checkbox("Solo stock bajo (< 2 rollos)")

    inv_vista = inv.copy()
    if filtro_color.strip():
      q = filtro_color.strip().lower()
      inv_vista = inv_vista[
          inv_vista["Color"].str.lower().str.contains(q, na=False)
          | inv_vista["Tipo de Tela"].str.lower().str.contains(q, na=False)
      ]
    if solo_bajos:
      inv_vista = inv_vista[inv_vista["Rollos"] < 2.0]

    for index, row in inv_vista.iterrows():
      with st.container():
        col_info, col_controls, col_btn = st.columns([3.3, 3.0, 1.7])
        valor_item = float(row["Metros Stock"]) * float(row["Precio (Bs)"])
        with col_info:
          st.markdown(f"### 🏷️ {row['Tipo de Tela']} — {row['Color']}")
          st.write(
              f"📦 **Rollos:** {row['Rollos']} | 📏 **Metros:**"
              f" {row['Metros Stock']} mts"
          )
          st.write(
              f"💰 **Precio/m:** {row['Precio (Bs)']} Bs | **Subtotal:**"
              f" {valor_item:,.2f} Bs"
          )

        with col_controls:
          st.write("Ajuste Rápido:")
          sub1, sub2, sub3 = st.columns(3)
          with sub1:
            if st.button("➕ 1", key=f"plus_{index}"):
              st.session_state.inventario.at[index, "Rollos"] = round(
                  float(st.session_state.inventario.at[index, "Rollos"]) + 1.0,
                  2,
              )
              st.session_state.inventario.at[index, "Metros Stock"] = (
                  st.session_state.inventario.at[index, "Rollos"] * 50.0
              )
              ok1 = guardar_inventario(st.session_state.inventario)
              ok2 = registrar_movimiento(
                  f"{row['Tipo de Tela']} - {row['Color']}",
                  "Entrada de mercadería (+1 rollo)",
                  1.0,
                  "Sistema",
              )
              if ok1 and ok2:
                st.session_state.ultimo_aviso = (
                    f"+1 rollo agregado a {row['Color']}."
                )
                st.rerun()
          with sub2:
            if st.button("➖ 1", key=f"minus_{index}"):
              if float(st.session_state.inventario.at[index, "Rollos"]) >= 1.0:
                st.session_state.inventario.at[index, "Rollos"] = round(
                    float(st.session_state.inventario.at[index, "Rollos"])
                    - 1.0,
                    2,
                )
                st.session_state.inventario.at[index, "Metros Stock"] = (
                    st.session_state.inventario.at[index, "Rollos"] * 50.0
                )
                ok1 = guardar_inventario(st.session_state.inventario)
                ok2 = registrar_movimiento(
                    f"{row['Tipo de Tela']} - {row['Color']}",
                    "Salida Rápida",
                    1.0,
                    "Ajuste Directo",
                )
                if ok1 and ok2:
                  st.session_state.ultimo_aviso = (
                      f"-1 rollo descontado de {row['Color']}."
                  )
                  st.rerun()
              else:
                st.warning("No hay rollos suficientes.")
          with sub3:
            if st.button("➖ 0.5", key=f"minus_half_{index}"):
              if float(st.session_state.inventario.at[index, "Rollos"]) >= 0.5:
                st.session_state.inventario.at[index, "Rollos"] = round(
                    float(st.session_state.inventario.at[index, "Rollos"])
                    - 0.5,
                    2,
                )
                st.session_state.inventario.at[index, "Metros Stock"] = (
                    st.session_state.inventario.at[index, "Rollos"] * 50.0
                )
                ok1 = guardar_inventario(st.session_state.inventario)
                ok2 = registrar_movimiento(
                    f"{row['Tipo de Tela']} - {row['Color']}",
                    "Salida Rápida (medio rollo)",
                    0.5,
                    "Ajuste Directo",
                )
                if ok1 and ok2:
                  st.session_state.ultimo_aviso = (
                      f"-0.5 rollos descontados de {row['Color']}."
                  )
                  st.rerun()
              else:
                st.warning("Stock insuficiente.")

        with col_btn:
          confirmar_del = st.checkbox("Confirmar", key=f"conf_del_{index}")
          if st.button("🗑️ Borrar", key=f"del_{index}"):
            if confirmar_del:
              st.session_state.inventario = (
                  st.session_state.inventario.drop(index).reset_index(
                      drop=True
                  )
              )
              if guardar_inventario(st.session_state.inventario):
                st.session_state.ultimo_aviso = (
                    f"Se eliminó {row['Color']} del inventario."
                )
                st.rerun()
            else:
              st.warning("Marca Confirmar.")
        st.divider()

with tab_entrada:
  st.subheader("📥 Registrar Entrada de Mercadería")
  eid = st.session_state.entrada_reset_id
  with st.form("form_entrada_mercaderia", clear_on_submit=True):
    col_a, col_b, col_c = st.columns([2, 1.5, 1])
    colores_existentes = [""] + sorted(
        st.session_state.inventario["Color"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )
    color_sel = col_a.selectbox(
        "Color / código existente", colores_existentes, key=f"ent_sel_{eid}"
    )
    color_nuevo = col_b.text_input(
        "O escribir color nuevo", key=f"ent_nuevo_{eid}"
    )
    tipo_nuevo = col_c.selectbox(
        "Tipo si es nuevo", ["Cuerina", "Pana", "Sparta"], key=f"ent_tipo_{eid}"
    )

    c1, c2, c3 = st.columns(3)
    rollos_ent = c1.number_input(
        "Rollos ingresados",
        min_value=0.0,
        step=0.5,
        value=1.0,
        key=f"ent_rollos_{eid}",
    )
    metros_extra = c2.number_input(
        "Metros extra",
        min_value=0.0,
        step=1.0,
        value=0.0,
        key=f"ent_extra_{eid}",
    )
    costo_total = c3.number_input(
        "Costo total (sin desglosar IVA)",
        min_value=0.0,
        step=10.0,
        value=0.0,
        key=f"ent_costo_{eid}",
    )

    proveedor = st.text_input(
        "Proveedor / Lote / Guía", key=f"ent_prov_{eid}"
    )
    nota_ent = st.text_input(
        "Nota de entrada (opcional)", key=f"ent_nota_{eid}"
    )
    btn_entrada = st.form_submit_button("Guardar Entrada de Mercadería")

    if btn_entrada:
      color_final = (color_nuevo or color_sel).strip()
      metros_sumar = rollos_ent * 50.0 + metros_extra
      if not color_final:
        st.error("Selecciona o escribe un color.")
      elif metros_sumar <= 0:
        st.error("La cantidad ingresada debe ser mayor a 0.")
      else:
        mask = (
            st.session_state.inventario["Color"].str.lower()
            == color_final.lower()
        )
        if mask.any():
          idx = st.session_state.inventario[mask].index[0]
          st.session_state.inventario.at[idx, "Metros Stock"] = (
              float(st.session_state.inventario.at[idx, "Metros Stock"])
              + metros_sumar
          )
          st.session_state.inventario.at[idx, "Rollos"] = round(
              float(st.session_state.inventario.at[idx, "Metros Stock"]) / 50.0,
              2,
          )
          tipo_tela = st.session_state.inventario.at[idx, "Tipo de Tela"]
        else:
          nuevo_id = (
              int(st.session_state.inventario["ID"].max() + 1)
              if not st.session_state.inventario.empty
              else 1
          )
          tipo_tela = tipo_nuevo
          precio_def = 40.0 if tipo_tela == "Sparta" else 35.0
          fila = pd.DataFrame([{
              "ID": nuevo_id,
              "Tipo de Tela": tipo_tela,
              "Color": color_final,
              "Rollos": round(metros_sumar / 50.0, 2),
              "Metros Stock": metros_sumar,
              "Precio (Bs)": precio_def,
          }])
          st.session_state.inventario = pd.concat(
              [st.session_state.inventario, fila], ignore_index=True
          )

        ok1 = guardar_inventario(st.session_state.inventario)
        detalle = f"Entrada mercadería ({metros_sumar:.1f} m"
        if costo_total > 0:
          detalle += f", costo {costo_total:.2f}"
        if nota_ent.strip():
          detalle += f", {nota_ent.strip()}"
        detalle += ")"
        ok2 = registrar_movimiento(
            f"{tipo_tela} - {color_final}",
            detalle,
            round(metros_sumar / 50.0, 2),
            proveedor.strip() or "Proveedor",
        )
        if ok1 and ok2:
          st.session_state.entrada_reset_id += 1
          st.session_state.ultimo_aviso = (
              f"Entrada guardada: +{metros_sumar:.1f} m en {color_final}."
          )
          st.rerun()

with tab2:
  st.subheader("📝 Registrar Salida de Tela (Anotar Quién y Cuándo)")
  rid = st.session_state.salida_reset_id

  if st.session_state.inventario.empty:
    st.info("No hay telas en inventario.")
  else:
    with st.form("form_salida", clear_on_submit=True):
      colores_disp = (
          st.session_state.inventario["Tipo de Tela"]
          + " - "
          + st.session_state.inventario["Color"]
      ).tolist()
      tela_elegida = st.selectbox(
          "Selecciona el Color de Tela",
          colores_disp,
          key=f"salida_tela_{rid}",
      )
      cant_rollos = st.number_input(
          "¿Cuántos rollos se sacan? (1 rollo = 50 metros)",
          min_value=0.5,
          step=0.5,
          value=1.0,
          key=f"salida_rollos_{rid}",
      )
      persona = st.text_input(
          "¿Quién retiró la tela? (Nombre del cliente/comprador)",
          key=f"salida_persona_{rid}",
      )
      nota = st.text_input(
          "Nota o Detalle Extra (Opcional)",
          key=f"salida_nota_{rid}",
      )
      btn_registrar = st.form_submit_button("Confirmar Salida")

      if btn_registrar:
        if not persona.strip():
          st.warning(
              "Por favor escribe el nombre de la persona que retiró la tela."
          )
        else:
          idx = st.session_state.inventario[
              (
                  st.session_state.inventario["Tipo de Tela"]
                  + " - "
                  + st.session_state.inventario["Color"]
              )
              == tela_elegida
          ].index
          if not idx.empty:
            i = idx[0]
            disp = float(st.session_state.inventario.at[i, "Rollos"])
            if disp >= cant_rollos:
              st.session_state.inventario.at[i, "Rollos"] = round(
                  disp - cant_rollos, 2
              )
              st.session_state.inventario.at[i, "Metros Stock"] = (
                  st.session_state.inventario.at[i, "Rollos"] * 50.0
              )
              ok1 = guardar_inventario(st.session_state.inventario)
              accion_txt = (
                  f"Salida con nota: {nota.strip()}"
                  if nota.strip()
                  else "Salida de inventario"
              )
              ok2 = registrar_movimiento(
                  tela_elegida, accion_txt, cant_rollos, persona.strip()
              )
              if ok1 and ok2:
                st.session_state.salida_reset_id += 1
                st.session_state.ultimo_aviso = (
                    f"Salida registrada: -{cant_rollos} rollos"
                    f" ({cant_rollos * 50} m) de {tela_elegida} para"
                    f" {persona.strip()}."
                )
                st.rerun()
            else:
              st.error(f"Stock insuficiente ({disp} rollos disponibles).")

with tab3:
  st.subheader("📅 Cuaderno de Notas y Calendario de Movimientos")
  df_historial = cargar_historial()

  if not df_historial.empty:
    cant_serie = pd.to_numeric(
        df_historial["Cantidad (Rollos)"], errors="coerce"
    ).fillna(0.0)
    es_entrada = (
        df_historial["Acción"]
        .astype(str)
        .str.contains("Entrada|Creación", case=False, na=False)
    )
    es_salida = (
        df_historial["Acción"]
        .astype(str)
        .str.contains("Salida|nota", case=False, na=False)
    )

    total_entradas = float(cant_serie[es_entrada].sum())
    total_salidas = float(cant_serie[es_salida].sum())
    ingreso_estimado = total_salidas * 50.0 * 35.0

    k1, k2, k3 = st.columns(3)
    k1.metric("Entradas Registradas", f"{total_entradas:.1f} rollos")
    k2.metric("Salidas Registradas", f"{total_salidas:.1f} rollos")
    k3.metric("Ingreso Estimado (Salidas)", f"{ingreso_estimado:,.2f} Bs")

    f1, f2, f3 = st.columns([2, 1.5, 1.5])
    busqueda = f1.text_input(
        "🔍 Buscar (color, cliente o nota)", key="hist_busqueda"
    )
    tipo_filtro = f2.selectbox(
        "Tipo de movimiento",
        ["Todos", "Entradas", "Salidas"],
        key="hist_tipo",
    )
    fecha_desde = f3.text_input(
        "Desde fecha (YYYY-MM-DD)", placeholder="2027-01-01", key="hist_desde"
    )

    df_mostrar = df_historial.iloc[::-1].copy()
    if tipo_filtro == "Entradas":
      df_mostrar = df_mostrar[
          df_mostrar["Acción"]
          .astype(str)
          .str.contains("Entrada|Creación", case=False, na=False)
      ]
    elif tipo_filtro == "Salidas":
      df_mostrar = df_mostrar[
          df_mostrar["Acción"]
          .astype(str)
          .str.contains("Salida|nota", case=False, na=False)
      ]
    if fecha_desde.strip():
      df_mostrar = df_mostrar[
          df_mostrar["Fecha"].astype(str) >= fecha_desde.strip()
      ]
    if busqueda.strip():
      df_mostrar = df_mostrar[
          df_mostrar.astype(str)
          .apply(lambda x: x.str.contains(busqueda, case=False, na=False))
          .any(axis=1)
      ]

    st.dataframe(df_mostrar, use_container_width=True)
    csv = df_mostrar.to_csv(index=False).encode("utf-8")
    st.download_button(
        "📥 Descargar Historial Filtrado (CSV)",
        csv,
        "historial_movimientos.csv",
        "text/csv",
        key="download-csv",
    )
  else:
    st.info("Aún no hay movimientos registrados.")

with tab4:
  st.subheader("⚙️ Corregir Nombre o Precio de una Tela")
  if st.session_state.inventario.empty:
    st.info("No hay telas cargadas para editar.")
  else:
    with st.form("form_editar"):
      colores_editar = st.session_state.inventario["Color"].tolist()
      color_sel = st.selectbox(
          "Selecciona el color que deseas corregir", colores_editar
      )
      idx_edit = st.session_state.inventario[
          st.session_state.inventario["Color"] == color_sel
      ].index[0]
      col_actual = str(st.session_state.inventario.at[idx_edit, "Color"])
      precio_actual = float(
          st.session_state.inventario.at[idx_edit, "Precio (Bs)"]
      )
      nuevo_nombre_color = st.text_input(
          "Nuevo nombre para el color", value=col_actual
      )
      nuevo_precio = st.number_input(
          "Precio por metro (Bs)", min_value=0.0, value=precio_actual, step=0.5
      )
      btn_actualizar = st.form_submit_button("Guardar Cambios")
      if btn_actualizar:
        if nuevo_nombre_color.strip():
          st.session_state.inventario.at[idx_edit, "Color"] = (
              nuevo_nombre_color.strip()
          )
          st.session_state.inventario.at[idx_edit, "Precio (Bs)"] = nuevo_precio
          if guardar_inventario(st.session_state.inventario):
            st.session_state.ultimo_aviso = (
                f"Actualizado a '{nuevo_nombre_color.strip()}'."
            )
            st.rerun()
        else:
          st.warning("El nombre del color no puede estar vacío.")

st.sidebar.header("✨ Agregar Nueva Tela")
with st.sidebar.form("form_nueva_tela", clear_on_submit=True):
  ntipo = st.selectbox("Tipo de Tela", ["Cuerina", "Pana", "Sparta"])
  ncolor = st.text_input("Nombre del Color / Código")
  nrollos = st.number_input(
      "Rollos Iniciales", min_value=1.0, value=1.0, step=1.0
  )
  nprecio = st.number_input(
      "Precio por Metro (Bs)", min_value=0.0, value=35.0, step=0.5
  )
  if st.form_submit_button("Guardar Tela"):
    if ncolor.strip():
      nuevo_id = (
          int(st.session_state.inventario["ID"].max() + 1)
          if not st.session_state.inventario.empty
          else 1
      )
      fila_nueva = pd.DataFrame([{
          "ID": nuevo_id,
          "Tipo de Tela": ntipo,
          "Color": ncolor.strip(),
          "Rollos": nrollos,
          "Metros Stock": nrollos * 50.0,
          "Precio (Bs)": nprecio,
      }])
      st.session_state.inventario = pd.concat(
          [st.session_state.inventario, fila_nueva], ignore_index=True
      )
      ok1 = guardar_inventario(st.session_state.inventario)
      ok2 = registrar_movimiento(
          f"{ntipo} - {ncolor.strip()}",
          "Creación de tela",
          nrollos,
          "Admin",
      )
      if ok1 and ok2:
        st.session_state.ultimo_aviso = f"¡{ncolor.strip()} agregado!"
        st.sidebar.success(f"¡{ncolor.strip()} agregado!")
        st.rerun()
    else:
      st.sidebar.error("Escribe el nombre del color.")
