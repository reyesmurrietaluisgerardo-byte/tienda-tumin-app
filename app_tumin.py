import os
import re
import io
import glob
import json
import time
import shutil
import socket
import difflib
import base64
import unicodedata
import requests
import pandas as pd
import openpyxl
import pdfplumber
import gspread
import streamlit as st
from PIL import Image
from google import genai
from google.genai import types
from google.oauth2.service_account import Credentials

# ==============================================================================
# 1. CONFIGURACIÓN DE RUTAS Y CONTROLES DE TIENDA TUMIN
# ==============================================================================
# Si existe G:\My Drive (en tu PC) lo usa; si está en la nube usa la carpeta actual
if os.path.exists(r"G:\My Drive\Tienda_Tumin_Inventario"):
    BASE_DIR = r"G:\My Drive\Tienda_Tumin_Inventario"
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CARPETA_ENTRADAS    = os.path.join(BASE_DIR, "1_Entradas_Nuevas")
CARPETA_PROCESADOS  = os.path.join(BASE_DIR, "2_Procesados_Historial")
CARPETA_SALIDA      = os.path.join(BASE_DIR, "3_Listos_Para_Eleventa")
CARPETA_IMPORTADOS  = os.path.join(BASE_DIR, "4_Importados_Eleventa_OK")
ARCHIVO_DICCIONARIO = os.path.join(BASE_DIR, "diccionario_maestro_Tumin_v3.xlsx")
ARCHIVO_API_KEY     = os.path.join(BASE_DIR, "gemini_api_key.txt")
ARCHIVO_HISTORIAL   = os.path.join(BASE_DIR, "historial_entradas_tumin.xlsx")
ARCHIVO_INVENTARIO_ACTUAL = os.path.join(BASE_DIR, "inventario_actual_eleventa.xlsx")

# Controles de seguridad para NO ensuciar el Diccionario Maestro
AUTO_GUARDAR_IA = False             # False = Gemini pre-llena en Pendientes y tú confirmas en 1 clic
AUTO_GUARDAR_BARCODE_NUEVO = False  # False = EAN/UPC que NO existe en Eleventa va a Pendientes

SHEET_ID = "1DQ_Ac-J0Sshgs-y9kzsUGy6Q4JV6DFSMBf_oIF9OMQc"
COLS_DICCIONARIO_AG = [
    "Proveedor",
    "Identificador_Ticket",
    "Referencia_Ticket",
    "Codigo_Eleventa",
    "Producto_Eleventa",
    "Piezas_Por_Paquete",
    "Ignorar",
]

for c in [CARPETA_ENTRADAS, CARPETA_PROCESADOS, CARPETA_SALIDA, CARPETA_IMPORTADOS]:
    os.makedirs(c, exist_ok=True)

st.set_page_config(page_title="Tienda Tumin IA - Inventario", page_icon="🛒", layout="wide")


def obtener_ruta_diccionario():
    if os.path.exists(ARCHIVO_DICCIONARIO):
        return ARCHIVO_DICCIONARIO
    archivos_encontrados = glob.glob(os.path.join(BASE_DIR, "*diccionario*.xlsx")) + glob.glob("*diccionario*.xlsx")
    if archivos_encontrados:
        return archivos_encontrados[0]
    return ARCHIVO_DICCIONARIO


def obtener_ruta_inventario():
    if os.path.exists(ARCHIVO_INVENTARIO_ACTUAL):
        return ARCHIVO_INVENTARIO_ACTUAL
    encontrados = (
        glob.glob(os.path.join(BASE_DIR, "tuminbase*.xlsx"))
        + glob.glob("tuminbase*.xlsx")
        + glob.glob(os.path.join(BASE_DIR, "*inventario*.xlsx"))
        + glob.glob("*inventario*.xlsx")
    )
    return encontrados[0] if encontrados else None


def a_float(val, default=0.0):
    num = pd.to_numeric(val, errors="coerce")
    return default if pd.isna(num) else float(num)


def a_int(val, default=1):
    num = pd.to_numeric(val, errors="coerce")
    return default if pd.isna(num) else int(num)


# ==============================================================================
# 2. DICCIONARIO (GOOGLE SHEETS), CATÁLOGO ELEVENTA E HISTORIAL
# ==============================================================================
@st.cache_resource
def obtener_cliente_gspread():
    info = json.loads(st.secrets["gdrive_service_account"])
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(info, scopes=scopes)
    return gspread.authorize(creds)


def conectar_hoja_diccionario():
    gc = obtener_cliente_gspread()
    return gc.open_by_key(SHEET_ID)


def normalizar_codigo(codigo):
    """Limpia espacios, quita '.0' de Excel y quita ceros a la izquierda en códigos numéricos."""
    c = str(codigo or "").strip().upper()
    c = re.sub(r"\.0$", "", c)
    if c.isdigit():
        return c.lstrip("0") or "0"
    return c


def es_codigo_pendiente(codigo):
    c = str(codigo or "").strip().upper()
    if not c or c in {"N/A", "FALTA"} or re.fullmatch(r"0+|-+", c):
        return True
    return any(p in c for p in ["PENDIENTE", "NO EXISTE", "SIN CODIGO", "SIN CÓDIGO"])


def primera_fila_libre(ws):
    """Encuentra la primera fila realmente libre en columnas A-B (evita saltar a la fila 861)."""
    col_a = ws.col_values(1)
    col_b = ws.col_values(2)
    last_a = max((i for i, v in enumerate(col_a, start=1) if str(v).strip() != ""), default=1)
    last_b = max((i for i, v in enumerate(col_b, start=1) if str(v).strip() != ""), default=1)
    return max(last_a, last_b) + 1


def escribir_filas_diccionario(ws, filas_7cols):
    """Escribe únicamente columnas A-G con RAW (protege ceros a la izquierda y fórmula ARRAYFORMULA en H2)."""
    if not filas_7cols:
        return
    fila_ini = primera_fila_libre(ws)
    fila_fin = fila_ini + len(filas_7cols) - 1
    ws.update(
        range_name=f"A{fila_ini}:G{fila_fin}",
        values=filas_7cols,
        value_input_option="RAW"
    )


@st.cache_data(ttl=60, show_spinner=False)
def cargar_diccionarios():
    sh = conectar_hoja_diccionario()

    # Hoja 1: Diccionario_Maestro
    ws_main = sh.worksheet("Diccionario_Maestro")
    datos_main = ws_main.get_all_values()
    if len(datos_main) > 1:
        encabezados = [str(h).strip() for h in datos_main[0]]
        df_main = pd.DataFrame(datos_main[1:], columns=encabezados)
    else:
        df_main = pd.DataFrame(columns=COLS_DICCIONARIO_AG + ["Estado_Vinculacion"])

    for col in COLS_DICCIONARIO_AG:
        if col not in df_main.columns:
            df_main[col] = "NO" if col == "Ignorar" else ("1" if col == "Piezas_Por_Paquete" else "")

    for col in ["Proveedor", "Identificador_Ticket", "Referencia_Ticket", "Codigo_Eleventa", "Producto_Eleventa"]:
        df_main[col] = df_main[col].fillna("").astype(str).str.strip()

    df_main["Proveedor"] = df_main["Proveedor"].str.upper()
    df_main["Identificador_Ticket"] = df_main["Identificador_Ticket"].str.upper()
    df_main["Piezas_Por_Paquete"] = pd.to_numeric(df_main["Piezas_Por_Paquete"], errors="coerce").fillna(1).astype(int)
    df_main["Ignorar"] = df_main["Ignorar"].fillna("NO").astype(str).str.strip().str.upper()

    # Ignora filas vacías (de la 460 en adelante)
    df_main = df_main[
        (df_main["Proveedor"] != "") | (df_main["Identificador_Ticket"] != "")
    ].reset_index(drop=True)

    # Hoja 2: Reglas_Combos_Mixtos (encabezados en fila 3)
    ws_combos = sh.worksheet("Reglas_Combos_Mixtos")
    datos_combos = ws_combos.get_all_values()
    if len(datos_combos) > 3:
        enc_c = [str(h).strip() for h in datos_combos[2]]
        df_combos = pd.DataFrame(datos_combos[3:], columns=enc_c)
    else:
        enc_c = [str(h).strip() for h in datos_combos[2]] if len(datos_combos) > 2 else []
        df_combos = pd.DataFrame(columns=enc_c)

    if "ID_Combo_Juntos" in df_combos.columns:
        df_combos["ID_Combo_Juntos"] = df_combos["ID_Combo_Juntos"].fillna("").astype(str).str.strip()
        df_combos = df_combos[df_combos["ID_Combo_Juntos"] != ""].reset_index(drop=True)
    if "Piezas_Componente" in df_combos.columns:
        df_combos["Piezas_Componente"] = pd.to_numeric(df_combos["Piezas_Componente"], errors="coerce").fillna(1).astype(int)
    if "Proporcion_Costo" in df_combos.columns:
        df_combos["Proporcion_Costo"] = pd.to_numeric(df_combos["Proporcion_Costo"], errors="coerce").fillna(1.0).astype(float)

    return df_main, df_combos


@st.cache_data(ttl=300, show_spinner=False)
def cargar_catalogo_eleventa():
    """Lee el catálogo completo exportado de eleventa (columna 'Producto' real)."""
    ruta_inv = obtener_ruta_inventario()
    if not ruta_inv:
        return []

    df_inv = pd.read_excel(ruta_inv, dtype=str)
    df_inv.columns = [str(c).strip() for c in df_inv.columns]

    col_cod = next((c for c in ["Código", "Codigo"] if c in df_inv.columns), None)
    col_desc = next((c for c in ["Producto", "Descripción", "Descripcion"] if c in df_inv.columns), None)
    if not col_cod or not col_desc:
        st.warning(f"Columnas no encontradas en catálogo Eleventa: {list(df_inv.columns)}")
        return []

    sub = df_inv[[col_cod, col_desc]].dropna().copy()
    sub[col_cod] = sub[col_cod].astype(str).str.replace(r"\.0$", "", regex=True).str.strip()
    sub[col_desc] = sub[col_desc].astype(str).str.strip()
    sub = sub[~sub[col_desc].str.upper().isin(["NADA", ""])]
    return [
        {"Codigo_Eleventa": r[col_cod], "Producto_Eleventa": r[col_desc]}
        for _, r in sub.iterrows()
    ]


STOPWORDS = {"DE", "DEL", "LA", "EL", "EN", "CON", "PARA", "POR", "PZA", "PZ", "CAJA", "PAQ", "GR", "ML", "LT", "KG"}


def tokens_limpios(texto):
    limpio = re.sub(r"[^A-Z0-9\s]", " ", str(texto or "").upper())
    return {t for t in limpio.split() if len(t) >= 2 and t not in STOPWORDS}


def buscar_candidatos(descripcion_ticket, lista_opciones, campo_nombre="Producto_Eleventa", top_k=12, min_score=0.45):
    toks_q = tokens_limpios(descripcion_ticket)
    desc_up = str(descripcion_ticket or "").upper()
    puntajes = []
    for prod in lista_opciones:
        nombre = str(prod.get(campo_nombre, ""))
        toks_p = tokens_limpios(nombre)
        comunes = len(toks_q & toks_p)
        ratio = difflib.SequenceMatcher(None, desc_up, nombre.upper()).ratio()
        score = (comunes * 2.0) + ratio
        if score >= min_score:
            puntajes.append((score, prod))
    puntajes.sort(key=lambda x: x[0], reverse=True)
    return [p for _, p in puntajes[:top_k]]


def extraer_medida(texto):
    pares = re.findall(r"(\d+(?:\.\d+)?)\s*(ML|LT|L|GR|G|KG)\b", str(texto or "").upper())
    mapa_u = {"LT": "L", "GR": "G"}
    return {(float(num), mapa_u.get(u, u)) for num, u in pares}


def subir_a_google_drive(ruta_local, nombre_archivo):
    """Sube el Excel listo para Eleventa a tu Google Drive usando tu Webhook de Apps Script."""
    try:
        webhook_url = st.secrets["gdrive_webhook_url"]
        with open(ruta_local, "rb") as f:
            b64 = base64.b64encode(f.read()).decode("utf-8")

        resp = requests.post(
            webhook_url,
            json={"filename": nombre_archivo, "content_base64": b64},
            headers={"Content-Type": "application/json"},
            allow_redirects=True,
            timeout=30
        )
        try:
            data = resp.json()
        except Exception:
            return False, f"HTTP {resp.status_code} - Respuesta no JSON: {resp.text[:300]}"

        if data.get("status") == "ok":
            return True, data.get("id")
        return False, data.get("message", resp.text[:300])
    except Exception as e:
        return False, str(e)


def guardar_en_diccionario(proveedor, id_ticket, ref_ticket, codigo_el, prod_el, piezas_paq):
    prov_u = str(proveedor or "").strip().upper()
    id_u = str(id_ticket or "").strip().upper()
    id_norm = normalizar_codigo(id_u)

    df_actual, _ = cargar_diccionarios()
    ids_norm_actual = df_actual["Identificador_Ticket"].apply(normalizar_codigo)
    existe = df_actual[(df_actual["Proveedor"] == prov_u) & (ids_norm_actual == id_norm)]
    if not existe.empty:
        return False

    sh = conectar_hoja_diccionario()
    ws = sh.worksheet("Diccionario_Maestro")
    escribir_filas_diccionario(ws, [[
        prov_u,
        id_u,
        str(ref_ticket or "").strip(),
        str(codigo_el or "").strip(),
        str(prod_el or "").strip(),
        int(piezas_paq),
        "NO"
    ]])
    cargar_diccionarios.clear()
    return True


def registrar_historial_compras(df_agrupado, proveedor_origen, empleado):
    fecha_hoy = time.strftime("%Y-%m-%d %H:%M:%S")
    df_reg = df_agrupado.copy()
    df_reg.insert(0, "Fecha", fecha_hoy)
    df_reg.insert(1, "Proveedor_Origen", proveedor_origen)
    df_reg.insert(2, "Subido_Por", empleado)

    if os.path.exists(ARCHIVO_HISTORIAL):
        df_prev = pd.read_excel(ARCHIVO_HISTORIAL, dtype={"Codigo": str})
        df_total = pd.concat([df_prev, df_reg], ignore_index=True)
    else:
        df_total = df_reg

    df_total.to_excel(ARCHIVO_HISTORIAL, index=False)


# ==============================================================================
# 3. LECTORES (EXCEL, COCA PDF, AURRERA PDF Y VISIÓN GEMINI EN CASCADA)
# ==============================================================================
def obtener_factor_empaque(nombre_upper):
    if "3L" in nombre_upper or "3LT" in nombre_upper:
        return 4
    if "2.5L" in nombre_upper and (" R" in nombre_upper or "RETORNABLE" in nombre_upper or "2.5LR" in nombre_upper):
        return 8
    if ("500ML" in nombre_upper or "VIDRIO" in nombre_upper) and ("VR" in nombre_upper or "VIDRIO" in nombre_upper or "RETORNABLE" in nombre_upper):
        return 24
    if "2L" in nombre_upper or "2LT" in nombre_upper:
        return 4
    if any(k in nombre_upper for k in ["POWERADE", "JUGO", "VALLE", "FRUTSI", "FUZE", "GENEROSA", "1L", "1LT"]):
        return 6
    return 12


def buscar_codigo_en_diccionario(nombre_upper, diccionario_coca):
    if "SABORES" in nombre_upper and "MEZCLADA" not in nombre_upper:
        return "PENDIENTE_ALTA", f"REVISAR SABORES: {nombre_upper}"
    palabras_clave = [w for w in re.findall(r"[A-Z0-9\.]+", nombre_upper) if w not in ["COMPRA", "NR", "PET", "LATA", "VIDRIO", "VR", "R"]]
    for _, row in diccionario_coca.iterrows():
        cod = str(row["Codigo_Eleventa"]).strip()
        if es_codigo_pendiente(cod):
            continue
        ref = str(row["Referencia_Ticket"]).upper()
        if len(palabras_clave) >= 2 and all(tok in ref for tok in palabras_clave[:2]):
            return cod, row["Producto_Eleventa"]
    return "PENDIENTE_ALTA", nombre_upper


def interpretar_combo_dinamico(texto_promo, cant_combos_pedidos, costo_total_linea, diccionario_coca):
    texto_limpio = re.sub(r"^Compra\s+", "", texto_promo.strip(), flags=re.IGNORECASE)
    secciones = texto_limpio.split("=")
    lado_izq = secciones[0].strip()
    lado_der = secciones[1].strip() if len(secciones) > 1 else ""
    partes = [p.strip() for p in lado_izq.split("+") if p.strip()]
    if lado_der and "HASTA" not in lado_der.upper() and "%" not in lado_der:
        partes.append(lado_der)

    componentes = []
    for parte in partes:
        m_cant = re.match(r"^(\d+)\s+(.+)$", parte)
        if m_cant:
            cant_paq = int(m_cant.group(1)) * cant_combos_pedidos
            nombre = m_cant.group(2).strip()
        else:
            cant_paq = 1 * cant_combos_pedidos
            nombre = parte.strip()

        nombre_up = nombre.upper()
        if "MEZCLADA" in nombre_up and "2L" in nombre_up:
            sabores_2l = [
                ("Sidral Mundet 2L", "7501055340002", 2 * cant_paq),
                ("Sprite 2L", "7501055305650", 2 * cant_paq),
                ("Fresca 2L", "7501055303885", 2 * cant_paq),
                ("Fanta Naranja 2L", "7501055303878", 2 * cant_paq),
            ]
            for desc_s, cod_s, pzs_s in sabores_2l:
                componentes.append({"Codigo": cod_s, "Descripcion": desc_s, "Piezas": pzs_s})
            continue

        factor = obtener_factor_empaque(nombre_up)
        piezas = cant_paq * factor
        cod_el, desc_el = buscar_codigo_en_diccionario(nombre_up, diccionario_coca)
        componentes.append({"Codigo": cod_el, "Descripcion": desc_el, "Piezas": piezas})

    total_piezas = sum(c["Piezas"] for c in componentes)
    if total_piezas > 0:
        costo_unit = round(costo_total_linea / total_piezas, 2)
        for c in componentes:
            c["Precio Costo"] = costo_unit
            c["Existencia"] = c["Piezas"]
    return componentes


def parsear_excel_proveedores(ruta_excel):
    items = []
    wb = openpyxl.load_workbook(ruta_excel, data_only=True)
    mapa_hojas = {"Pedido_Jorge": "JORGE", "Pedido_Claudio": "CLAUDIO"}
    for nombre_hoja, proveedor in mapa_hojas.items():
        if nombre_hoja not in wb.sheetnames:
            continue
        ws = wb[nombre_hoja]
        for row in range(3, ws.max_row + 1):
            id_interno = ws.cell(row=row, column=6).value
            precio = ws.cell(row=row, column=2).value
            cantidad = ws.cell(row=row, column=3).value
            if not id_interno or str(id_interno).strip() == "IGNORAR_ENVASE":
                continue
            if isinstance(cantidad, (int, float)) and cantidad > 0:
                items.append({
                    "Proveedor": proveedor,
                    "ID": str(id_interno).strip().upper(),
                    "Texto_Original": str(ws.cell(row=row, column=1).value or ""),
                    "Cantidad": int(cantidad),
                    "Costo_Total_Linea": float(precio) * int(cantidad)
                })
    return items


def parsear_coca(ruta_pdf):
    items = []
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            for tabla in page.extract_tables():
                for fila in tabla:
                    if not fila or len(fila) < 6:
                        continue
                    ids = [x.strip() for x in str(fila[0] or "").split("\n") if x.strip()]
                    prods = [x.strip() for x in str(fila[1] or "").split("\n") if x.strip()]
                    cants = [x.strip() for x in str(fila[3] or "").split("\n") if x.strip()]
                    totales = [x.strip() for x in str(fila[5] or "").split("\n") if x.strip()]
                    if len(ids) == len(cants) == len(totales) and len(ids) > 0:
                        for idx, (id_prod, cant_s, tot_s) in enumerate(zip(ids, cants, totales)):
                            if id_prod.isdigit() and len(id_prod) <= 8:
                                try:
                                    cant = int(cant_s)
                                    clean_tot = tot_s.replace("$", "").replace(",", "").strip()
                                    costo_total = 0.0 if "pts" in clean_tot.lower() else float(clean_tot)
                                    items.append({
                                        "Proveedor": "COCA",
                                        "ID": id_prod,
                                        "Texto_Original": prods[idx] if idx < len(prods) else "",
                                        "Cantidad": cant,
                                        "Costo_Total_Linea": costo_total
                                    })
                                except ValueError:
                                    continue
    return items


def limpiar_texto_sin_acentos(texto):
    texto_norm = unicodedata.normalize("NFKD", str(texto))
    return texto_norm.encode("ASCII", "ignore").decode("ASCII").strip()


def parsear_aurrera(ruta_pdf):
    items = []
    texto_completo = ""
    with pdfplumber.open(ruta_pdf) as pdf:
        for page in pdf.pages:
            texto_completo += (page.extract_text() or "") + "\n"

    lineas = texto_completo.split("\n")
    for i, linea in enumerate(lineas):
        match_upc = re.search(r"\b(0\d{13}|\d{13})\b", linea)
        if not match_upc:
            continue

        upc = match_upc.group(1)
        bloque_lineas = [linea]
        for j in range(i + 1, min(i + 7, len(lineas))):
            if re.search(r"\b(0\d{13}|\d{13})\b", lineas[j]):
                break
            bloque_lineas.append(lineas[j])
        bloque = " ".join(bloque_lineas)

        if "DOMICILI" in bloque.upper():
            continue

        descuentos = re.findall(r"-\s*\$\s*([\d,]+\.\d{2})|\$\s*-\s*([\d,]+\.\d{2})", bloque)
        total_descuento = sum(float((a or b).replace(",", "")) for a, b in descuentos)

        desc_bruta = re.sub(r"^\s*\d{8,14}\s*", "", linea).strip()
        desc_bruta = re.sub(r"\s*\$\s*[\d,]+\.\d{2}.*$", "", desc_bruta).strip()
        if not desc_bruta and i + 1 < len(lineas):
            desc_bruta = lineas[i + 1].strip()
        texto_limpio = limpiar_texto_sin_acentos(desc_bruta)

        match_mult = re.search(r"(\d+)\s*X\s*\$\s*([\d,]+\.\d{2})", bloque)
        if match_mult:
            cantidad = int(match_mult.group(1))
            costo_unit = float(match_mult.group(2).replace(",", ""))
            costo_total = round(max((cantidad * costo_unit) - total_descuento, 0.0), 2)
            items.append({
                "Proveedor": "AURRERA",
                "ID": upc,
                "Texto_Original": texto_limpio,
                "Cantidad": cantidad,
                "Costo_Total_Linea": costo_total
            })
        else:
            match_precio = re.findall(r"\$\s*([\d,]+\.\d{2})", bloque)
            if match_precio:
                costo = round(max(float(match_precio[-1].replace(",", "")) - total_descuento, 0.0), 2)
                if costo > 0.05:
                    items.append({
                        "Proveedor": "AURRERA",
                        "ID": upc,
                        "Texto_Original": texto_limpio,
                        "Cantidad": 1,
                        "Costo_Total_Linea": costo
                    })
    return items


def parsear_foto_con_gemini(ruta_imagen, diccionario_df):
    if "GEMINI_API_KEY" in st.secrets:
        api_key = st.secrets["GEMINI_API_KEY"]
    elif os.path.exists(ARCHIVO_API_KEY):
        with open(ARCHIVO_API_KEY, "r", encoding="utf-8") as f:
            api_key = f.read().strip()
    else:
        st.error("Falta configurar GEMINI_API_KEY en Streamlit Cloud (Settings → Secrets).")
        st.stop()

    client = genai.Client(api_key=api_key)
    ext_archivo = os.path.splitext(ruta_imagen)[1].lower()
    paginas_img = []
    if ext_archivo == ".pdf":
        with pdfplumber.open(ruta_imagen) as pdf:
            for p in pdf.pages:
                paginas_img.append(p.to_image(resolution=250).original)
    else:
        paginas_img.append(Image.open(ruta_imagen))

    catalogo_eleventa = cargar_catalogo_eleventa()
    catalogo_map = {normalizar_codigo(p["Codigo_Eleventa"]): p for p in catalogo_eleventa}

    prompt = """
    Eres el agente inteligente de inventario de Tienda Tumin (abarrotes en México).
    Analiza la foto de este ticket/factura de proveedor y extrae ABSOLUTAMENTE TODOS los productos de la sección VENTA.

    REGLAS DE EXTRACCION:
    1. NO omitas ni resumas ningún renglón de producto bajo "VENTA". Si el ticket tiene 15 renglones, devuelve los 15.
    2. IGNORA la sección "CAMBIO FISICO" (no la sumes al inventario).
    3. IGNORA la columna "Cve. Sat" / "ClaveProdServ". Si el ticket trae Código/SKU propio del proveedor úsalo en "id_ticket"; si NO trae código (como en tickets de Bimbo), deja "id_ticket" igual a la descripción limpia en mayúsculas.
    4. Si el ticket/factura tiene columna "TOTAL" por línea (con IVA e IEPS ya sumados, como en facturas de Abarrotes del Centro), usa SIEMPRE esa columna "TOTAL" en "costo_total_linea" y pon "impuesto_pct": 0.0 para NO duplicar impuestos. Solo pon 8.0 o 16.0 en "impuesto_pct" si la línea NO incluye impuestos (como en tickets de Bimbo).
    5. Resta cualquier descuento/promoción que aparezca debajo del producto al "costo_total_linea".
    6. Ignora líneas de envío, flete, servicio o nota de crédito global.
    7. En "descripcion_ticket" NO uses acentos ni la letra ñ.
    8. Estima "piezas_por_paquete" (entero):
       - Si es un paquete de venta individual en tienda (ej. Roles 6p 365g, Donita 8p, Mantecadas 6p, Bimbuñuelos 6p) -> 1 (NO pongas 6 ni 8 si se vende el paquete cerrado).
       - Si hay anotación a mano indicando piezas sueltas (ej. "7 pzs" en Crossantines) -> usa ese número.
       - Si es caja/charola/tira tipo "12/1LT" -> 12. Si no es claro -> 1.
    9. El "proveedor" es quien EMITE la factura/ticket (ej. ABARROTES DEL CENTRO, GRUPO BIMBO). NUNCA uses el nombre del cliente/comprador (LUIS GERARDO REYES MURRIETA).
    10. Si la página NO contiene renglones de productos (por ejemplo, si solo tiene totales, impuestos, sellos, firmas, dirección o pagaré), responde ÚNICAMENTE con: {"proveedor": "ABARROTES DEL CENTRO", "items": []}
    Responde ÚNICAMENTE con un JSON válido (sin markdown):
    {
      "proveedor": "NOMBRE_PROVEEDOR_EN_MAYUSCULAS",
      "items": [
        {
          "id_ticket": "clave o descripción si no hay clave",
          "descripcion_ticket": "descripción exacta sin acentos",
          "cantidad": 1,
          "costo_total_linea": 0.00,
          "impuesto_pct": 0.0,
          "piezas_por_paquete": 1
        }
      ]
    }
    """

    # Paso 1: Leer UNA página a la vez y ACUMULAR todos los productos
    items_foto = []
    proveedor_detectado = "TICKET_FOTO"
    modelos_lectura = [
        "gemini-4-hydrogen",
        "gemini-3.8-flash",
        "gemini-3.6-flash",
        "gemini-helium",
    ]

    for idx_pag, img_pag in enumerate(paginas_img, start=1):
        resp_foto = None
        errores_lectura = []
        modelo_usado = None
        for mod in modelos_lectura:
            for intento in range(2):
                try:
                    resp_foto = client.models.generate_content(
                        model=mod,
                        contents=[img_pag, prompt],
                        config=types.GenerateContentConfig(
                            temperature=0.0,
                            response_mime_type="application/json"
                        )
                    )
                    modelo_usado = mod
                    break
                except Exception as e:
                    errores_lectura.append(f"{mod} (intento {intento+1}): {e}")
                    time.sleep(2 * (intento + 1))
            if resp_foto is not None:
                break

        if resp_foto is None:
            st.error(f"⚠️ Error leyendo página {idx_pag}:\n\n" + "\n".join(errores_lectura[-3:]))
            st.stop()

        st.caption(f"📄 Página {idx_pag} leída con: `{modelo_usado}`")

        txt_foto = re.sub(r"^```json\s*|\s*```$", "", resp_foto.text.strip(), flags=re.IGNORECASE).strip()
        datos_pag = json.loads(txt_foto)

        prov_pag = str(datos_pag.get("proveedor", "")).strip().upper()
        if "LUIS GERARDO" in prov_pag or "REYES MURRIETA" in prov_pag:
            prov_pag = "ABARROTES DEL CENTRO"
        if prov_pag and prov_pag != "TICKET_FOTO" and proveedor_detectado == "TICKET_FOTO":
            proveedor_detectado = prov_pag

        palabras_basura = ("PLAN DE ARROYOS", "SUBTOTAL", "PAGARE", "PAGARÉ", "IMPORTE EN LETRA", "AFECTO TASA")
        for it in datos_pag.get("items", []):
            txt_it = str(it.get("descripcion_ticket", "")).upper().strip()
            id_it = str(it.get("id_ticket", "")).upper().strip()
            if any(b in txt_it or b in id_it for b in palabras_basura):
                continue
            items_foto.append(it)

    # Suma el IEPS / IVA en Python antes de cruzar
    for it in items_foto:
        imp_pct = a_float(it.get("impuesto_pct", 0), 0.0)
        costo_base = a_float(it.get("costo_total_linea", 0), 0.0)
        if imp_pct > 0:
            it["costo_total_linea"] = round(costo_base * (1 + imp_pct / 100.0), 2)

    # Índices normalizados para resolver Nivel 1 y Nivel 2 SIN gastar Gemini
    dic_map = {}
    for _, r in diccionario_df.iterrows():
        clave_d = (r["Proveedor"], normalizar_codigo(r["Identificador_Ticket"]))
        if clave_d not in dic_map:
            dic_map[clave_d] = r

    dic_mismo_prov = diccionario_df[
        diccionario_df["Proveedor"] == proveedor_detectado
    ].to_dict(orient="records")
    dic_mismo_prov = [r for r in dic_mismo_prov if not es_codigo_pendiente(r.get("Codigo_Eleventa", ""))]

    sin_resolver_payload = []
    mapa_sugerencias_ia = {}

    for idx_it, it in enumerate(items_foto):
        id_tk = str(it.get("id_ticket", "")).strip().upper()
        id_norm = normalizar_codigo(id_tk)
        desc_tk = str(it.get("descripcion_ticket", "")).strip()

        # Nivel 1: exacto normalizado en Diccionario Maestro
        if (proveedor_detectado, id_norm) in dic_map:
            continue
        # Nivel 2: EAN/UPC de 12 dígitos o más presente en catálogo Eleventa
        if id_norm.isdigit() and len(id_norm) >= 12 and id_norm in catalogo_map:
            continue

        # Nivel 3: pre-filtro en Python (top 12 reales de Eleventa + top 5 del mismo proveedor)
        cands_el = buscar_candidatos(desc_tk, catalogo_eleventa, "Producto_Eleventa", top_k=12)
        cands_dic = buscar_candidatos(desc_tk, dic_mismo_prov, "Referencia_Ticket", top_k=5)
        if not cands_el and not cands_dic:
            continue

        sin_resolver_payload.append({
            "idx": idx_it,
            "id_ticket": id_tk,
            "descripcion_ticket": desc_tk,
            "piezas_por_paquete": a_int(it.get("piezas_por_paquete", 1), 1),
            "candidatos_diccionario": [
                {
                    "codigo_eleventa": str(c.get("Codigo_Eleventa", "")),
                    "nombre_eleventa": str(c.get("Producto_Eleventa", "")),
                    "referencia_ticket": str(c.get("Referencia_Ticket", "")),
                    "piezas_por_paquete": a_int(c.get("Piezas_Por_Paquete", 1), 1),
                }
                for c in cands_dic
            ],
            "candidatos_eleventa": [
                {
                    "codigo_eleventa": str(c.get("Codigo_Eleventa", "")),
                    "nombre_eleventa": str(c.get("Producto_Eleventa", "")),
                }
                for c in cands_el
            ],
        })

    # Paso 2: Llamar a Gemini SOLO para los no resueltos y SOLO con sus candidatos reales
    if sin_resolver_payload:
        prompt_cruce = f"""
        Empata cada producto en PRODUCTOS_A_CRUZAR usando EXCLUSIVAMENTE sus listas candidatos_diccionario o candidatos_eleventa.

        REGLAS ESTRICTAS:
        1. Devuelve EXACTAMENTE los mismos "idx" que recibes.
        2. SOLO elige un código si el producto Y el gramaje/presentación/piezas coinciden claramente (NO empates 365g con 180g, ni 6p con 3p, ni sabores distintos).
        3. Si el código viene en candidatos_diccionario, respeta su "piezas_por_paquete".
        4. Si NO hay coincidencia clara y exacta dentro de los candidatos proporcionados, pon "codigo_eleventa_sugerido": "PENDIENTE_ALTA". NUNCA inventes códigos fuera de las listas.

        PRODUCTOS_A_CRUZAR:
        {json.dumps(sin_resolver_payload, ensure_ascii=False)}

        Responde ÚNICAMENTE con un JSON válido (sin markdown):
        {{
          "resultados": [
            {{
              "idx": 0,
              "codigo_eleventa_sugerido": "código exacto o PENDIENTE_ALTA",
              "nombre_eleventa_sugerido": "nombre exacto del candidato o vacío",
              "piezas_por_paquete": 1
            }}
          ]
        }}
        """

        modelos_cruce = ["gemini-3.5-flash-lite", "gemini-3.1-flash-lite"]
        response = None
        errores_cruce = []
        for mod in modelos_cruce:
            for intento in range(3):
                try:
                    response = client.models.generate_content(
                        model=mod,
                        contents=prompt_cruce,
                        config=types.GenerateContentConfig(
                            temperature=0.0,
                            response_mime_type="application/json"
                        )
                    )
                    break
                except Exception as e:
                    errores_cruce.append(f"{mod} (intento {intento+1}): {e}")
                    time.sleep(3 * (intento + 1))
            if response is not None:
                break

        if response is None:
            st.error("⚠️ No se pudo cruzar con Gemini:\n\n" + "\n".join(errores_cruce[-3:]))
            st.stop()

        texto_resp = re.sub(r"^```json\s*|\s*```$", "", response.text.strip(), flags=re.IGNORECASE).strip()
        datos_cruce = json.loads(texto_resp)
        for res in datos_cruce.get("resultados", []):
            if "idx" in res:
                mapa_sugerencias_ia[int(res["idx"])] = res

    # Ensamblar salida final validando cada código sugerido contra el catálogo real
    items = []
    aprendidos = []
    nuevos_para_sheets = []
    claves_existentes = set(dic_map.keys())

    for idx_it, it in enumerate(items_foto):
        cant = a_float(it.get("cantidad", 1), 0.0)
        if cant <= 0:
            continue
        costo_tot = a_float(it.get("costo_total_linea", 0), 0.0)
        id_tk = str(it.get("id_ticket", "")).strip().upper()
        desc_tk = str(it.get("descripcion_ticket", "")).strip()
        pzs_paq = a_int(it.get("piezas_por_paquete", 1), 1)

        sug = mapa_sugerencias_ia.get(idx_it, {})
        cod_sug_raw = str(sug.get("codigo_eleventa_sugerido", "PENDIENTE_ALTA")).strip()
        cod_sug_norm = normalizar_codigo(cod_sug_raw)
        nom_sug = str(sug.get("nombre_eleventa_sugerido", "")).strip()
        if sug.get("piezas_por_paquete"):
            pzs_paq = a_int(sug.get("piezas_por_paquete"), pzs_paq)

        # Validar que el código sugerido exista en Eleventa y coincida en contenido neto
        cod_sug = "PENDIENTE_ALTA"
        if not es_codigo_pendiente(cod_sug_raw) and cod_sug_norm in catalogo_map:
            prod_real = catalogo_map[cod_sug_norm]
            med_tk = extraer_medida(desc_tk)
            med_el = extraer_medida(prod_real["Producto_Eleventa"])
            if not (med_tk and med_el and med_tk != med_el):
                cod_sug = prod_real["Codigo_Eleventa"]
                nom_sug = prod_real["Producto_Eleventa"]

        if AUTO_GUARDAR_IA and not es_codigo_pendiente(cod_sug) and id_tk:
            clave = (proveedor_detectado, normalizar_codigo(id_tk))
            if clave not in claves_existentes:
                claves_existentes.add(clave)
                nuevos_para_sheets.append([
                    proveedor_detectado,
                    id_tk,
                    desc_tk,
                    cod_sug,
                    nom_sug or desc_tk,
                    pzs_paq,
                    "NO"
                ])
                aprendidos.append(f"{proveedor_detectado} (IA): {desc_tk} -> {nom_sug} ({cod_sug})")

        items.append({
            "Proveedor": proveedor_detectado,
            "ID": id_tk,
            "Texto_Original": desc_tk,
            "Cantidad": int(cant) if cant.is_integer() else cant,
            "Costo_Total_Linea": round(costo_tot, 2),
            "Codigo_Sugerido": cod_sug,
            "Producto_Sugerido": nom_sug,
            "Piezas_Por_Paquete": pzs_paq
        })

    if nuevos_para_sheets:
        sh = conectar_hoja_diccionario()
        ws = sh.worksheet("Diccionario_Maestro")
        escribir_filas_diccionario(ws, nuevos_para_sheets)
        cargar_diccionarios.clear()

    return items, proveedor_detectado, aprendidos


def analizar_archivo_subido(ruta_archivo):
    nombre = os.path.basename(ruta_archivo)
    ext = os.path.splitext(nombre)[1].lower()
    diccionario, combos_mixtos = cargar_diccionarios()
    diccionario_coca = diccionario[diccionario["Proveedor"] == "COCA"]
    proveedor_detectado = "VARIOS"
    aprendidos = []

    if ext in [".xlsx", ".xls"]:
        crudos = parsear_excel_proveedores(ruta_archivo)
        proveedor_detectado = "EXCEL_PROVEEDOR"
    elif ext == ".pdf":
        with pdfplumber.open(ruta_archivo) as pdf:
            texto_p1 = pdf.pages[0].extract_text() or ""
        if "Bodega Aurrera" in texto_p1 or "WAL MART" in texto_p1:
            crudos = parsear_aurrera(ruta_archivo)
            proveedor_detectado = "AURRERA"
        elif "Juntos+" in texto_p1 or "Número de pedido" in texto_p1:
            crudos = parsear_coca(ruta_archivo)
            proveedor_detectado = "COCA"
        else:
            crudos, proveedor_detectado, aprendidos = parsear_foto_con_gemini(ruta_archivo, diccionario)
            diccionario, combos_mixtos = cargar_diccionarios()
    elif ext in [".jpg", ".jpeg", ".png", ".webp"]:
        crudos, proveedor_detectado, aprendidos = parsear_foto_con_gemini(ruta_archivo, diccionario)
        diccionario, combos_mixtos = cargar_diccionarios()
    else:
        return [], [], "FORMATO_NO_SOPORTADO", []

    # Precargar índices en memoria (evita llamadas repetidas a Google Sheets/Excel dentro del ciclo)
    catalogo_el = cargar_catalogo_eleventa()
    catalogo_map = {normalizar_codigo(p["Codigo_Eleventa"]): p for p in catalogo_el}

    dic_norm_map = {}
    dic_por_cod_el = {}
    for _, r in diccionario.iterrows():
        k_prov = (r["Proveedor"], normalizar_codigo(r["Identificador_Ticket"]))
        if k_prov not in dic_norm_map:
            dic_norm_map[k_prov] = r
        cod_el_n = normalizar_codigo(r["Codigo_Eleventa"])
        if cod_el_n and not es_codigo_pendiente(r["Codigo_Eleventa"]) and cod_el_n not in dic_por_cod_el:
            dic_por_cod_el[cod_el_n] = r

    combos_ids_norm = set()
    if "ID_Combo_Juntos" in combos_mixtos.columns:
        combos_ids_norm = set(combos_mixtos["ID_Combo_Juntos"].apply(normalizar_codigo))

    filas_eleventa = []
    pendientes = []
    nuevos_auto = []

    for item in crudos:
        id_norm = normalizar_codigo(item["ID"])

        # Combos mixtos de Coca-Cola Juntos+
        if item["Proveedor"] == "COCA" and id_norm in combos_ids_norm:
            sub_items = combos_mixtos[combos_mixtos["ID_Combo_Juntos"].apply(normalizar_codigo) == id_norm]
            for _, comp in sub_items.iterrows():
                cod_comp = str(comp.get("Codigo_Eleventa_Componente", "")).strip()
                if es_codigo_pendiente(cod_comp):
                    pendientes.append(item)
                    continue
                piezas = item["Cantidad"] * comp["Piezas_Componente"]
                costo_comp = item["Costo_Total_Linea"] * comp["Proporcion_Costo"]
                costo_unit = round(costo_comp / piezas, 2) if piezas > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": cod_comp,
                    "Descripcion": comp["Producto_Eleventa"],
                    "Precio Costo": costo_unit,
                    "Existencia": piezas
                })
            continue

        # Nivel 1: Exacto normalizado en Diccionario Maestro
        reg = dic_norm_map.get((item["Proveedor"], id_norm))
        if reg is not None:
            if reg["Ignorar"] == "SI":
                continue
            if not es_codigo_pendiente(reg["Codigo_Eleventa"]):
                pzas_paq = 1 if item["Proveedor"] == "AURRERA" else int(reg["Piezas_Por_Paquete"])
                piezas = item["Cantidad"] * pzas_paq
                costo_unit = round(item["Costo_Total_Linea"] / piezas, 2) if piezas > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": reg["Codigo_Eleventa"],
                    "Descripcion": reg["Producto_Eleventa"],
                    "Precio Costo": costo_unit,
                    "Existencia": piezas
                })
                continue

        # Nivel 2: Código de barras real (12 dígitos o más) contra catálogo Eleventa / otro proveedor
        if reg is None and id_norm.isdigit() and len(id_norm) >= 12:
            if id_norm in catalogo_map:
                prod = catalogo_map[id_norm]
                reg_m = dic_por_cod_el.get(id_norm)
                pzas_auto = 1 if item["Proveedor"] == "AURRERA" else (int(reg_m["Piezas_Por_Paquete"]) if reg_m is not None else 1)
                piezas = item["Cantidad"] * pzas_auto
                costo_unit = round(item["Costo_Total_Linea"] / piezas, 2) if piezas > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": prod["Codigo_Eleventa"],
                    "Descripcion": prod["Producto_Eleventa"],
                    "Precio Costo": costo_unit,
                    "Existencia": piezas
                })
                if AUTO_GUARDAR_BARCODE_NUEVO:
                    nuevos_auto.append([
                        item["Proveedor"], str(item["ID"]).strip().upper(), item["Texto_Original"],
                        prod["Codigo_Eleventa"], prod["Producto_Eleventa"], pzas_auto, "NO"
                    ])
                    aprendidos.append(f"{item['Proveedor']}: {item['Texto_Original']} -> {prod['Producto_Eleventa']} ({prod['Codigo_Eleventa']})")
                continue
            elif id_norm in dic_por_cod_el:
                reg_m = dic_por_cod_el[id_norm]
                pzas_auto = 1 if item["Proveedor"] == "AURRERA" else int(reg_m["Piezas_Por_Paquete"])
                piezas = item["Cantidad"] * pzas_auto
                costo_unit = round(item["Costo_Total_Linea"] / piezas, 2) if piezas > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": reg_m["Codigo_Eleventa"],
                    "Descripcion": reg_m["Producto_Eleventa"],
                    "Precio Costo": costo_unit,
                    "Existencia": piezas
                })
                continue
            elif AUTO_GUARDAR_BARCODE_NUEVO:
                nombre_limpio = item["Texto_Original"].strip()
                nuevos_auto.append([
                    item["Proveedor"], str(item["ID"]).strip().upper(), nombre_limpio,
                    id_norm, nombre_limpio, 1, "NO"
                ])
                aprendidos.append(f"{item['Proveedor']} (NUEVO): {nombre_limpio} -> {id_norm}")
                costo_unit = round(item["Costo_Total_Linea"] / item["Cantidad"], 2) if item["Cantidad"] > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": id_norm,
                    "Descripcion": nombre_limpio,
                    "Precio Costo": costo_unit,
                    "Existencia": item["Cantidad"]
                })
                continue

        # Combos dinámicos de Coca-Cola Juntos+
        if reg is None and item["Proveedor"] == "COCA" and (len(item["ID"]) >= 7 or "=" in item["Texto_Original"]):
            componentes = interpretar_combo_dinamico(
                item["Texto_Original"], item["Cantidad"], item["Costo_Total_Linea"], diccionario_coca
            )
            if not componentes:
                pendientes.append(item)
            else:
                for comp in componentes:
                    if es_codigo_pendiente(comp["Codigo"]):
                        pendientes.append({
                            "Proveedor": "COCA_PROMO",
                            "ID": item["ID"],
                            "Texto_Original": comp["Descripcion"],
                            "Cantidad": comp["Existencia"],
                            "Costo_Total_Linea": round(comp["Precio Costo"] * comp["Existencia"], 2)
                        })
                    else:
                        filas_eleventa.append({
                            "Codigo": comp["Codigo"],
                            "Descripcion": comp["Descripcion"],
                            "Precio Costo": comp["Precio Costo"],
                            "Existencia": comp["Existencia"]
                        })
            continue

        # Nivel 3: Sugerencia de Gemini (si AUTO_GUARDAR_IA=True guarda directo; si False queda pre-llenada en Pendientes)
        cod_sug = normalizar_codigo(item.get("Codigo_Sugerido", ""))
        pzas_sug = a_int(item.get("Piezas_Por_Paquete", 1), 1)
        if AUTO_GUARDAR_IA and reg is None and cod_sug and cod_sug in catalogo_map:
            prod = catalogo_map[cod_sug]
            piezas = item["Cantidad"] * pzas_sug
            costo_unit = round(item["Costo_Total_Linea"] / piezas, 2) if piezas > 0 else 0.0
            filas_eleventa.append({
                "Codigo": prod["Codigo_Eleventa"],
                "Descripcion": prod["Producto_Eleventa"],
                "Precio Costo": costo_unit,
                "Existencia": piezas
            })
            nuevos_auto.append([
                item["Proveedor"], str(item["ID"]).strip().upper(), item["Texto_Original"],
                prod["Codigo_Eleventa"], prod["Producto_Eleventa"], pzas_sug, "NO"
            ])
            aprendidos.append(f"{item['Proveedor']} (IA): {item['Texto_Original']} -> {prod['Producto_Eleventa']} ({prod['Codigo_Eleventa']})")
            continue

        pendientes.append(item)

    if nuevos_auto:
        sh = conectar_hoja_diccionario()
        ws = sh.worksheet("Diccionario_Maestro")
        escribir_filas_diccionario(ws, nuevos_auto)
        cargar_diccionarios.clear()

    return filas_eleventa, pendientes, proveedor_detectado, aprendidos


def obtener_ip_local():
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        ip = s.getsockname()[0]
        s.close()
        return ip
    except Exception:
        return "localhost"


# ==============================================================================
# 4. INTERFAZ VISUAL DE LA APP TIENDA TUMIN IA
# ==============================================================================
st.title("🛒 Tienda Tumin IA — Control de Inventario")
ip_red = obtener_ip_local()
st.caption(f"📲 Red local: **http://{ip_red}:8501** | 🌐 Para datos móviles activa el túnel Cloudflare en el lanzador")

tab1, tab2, tab3, tab4 = st.tabs([
    "📸 1. Subir Ticket / Pedido",
    "📚 2. Diccionario y Altas Rápidas",
    "📈 3. Proyección de Demanda",
    "⚠️ 4. Alertas y Estado"
])

with tab1:
    st.subheader("Cargar mercancía nueva")
    col_u1, col_u2 = st.columns([1, 2])
    with col_u1:
        empleado = st.text_input("¿Quién sube el ticket?", value="Mostrador")
        modo_entrada = st.radio("Método de captura:", ["Subir archivo (Foto / PDF / Excel)", "Tomar foto con cámara"])

    archivo_cargado = None
    if modo_entrada == "Subir archivo (Foto / PDF / Excel)":
        archivo_cargado = st.file_uploader(
            "Selecciona la foto del ticket (Bimbo, Marinela, Sabritas...), PDF o Excel",
            type=["jpg", "jpeg", "png", "webp", "pdf", "xlsx", "xls"]
        )
    else:
        archivo_cargado = st.camera_input("Toma la foto clara del ticket")

    if archivo_cargado is not None:
        if st.button("🔍 Analizar Ticket con IA", type="primary"):
            ruta_temp = os.path.join(CARPETA_ENTRADAS, archivo_cargado.name)
            with open(ruta_temp, "wb") as f:
                f.write(archivo_cargado.getbuffer())

            with st.spinner("Leyendo ticket, empatando con eleventa y verificando Diccionario Maestro..."):
                filas_ok, pendientes, prov, aprendidos = analizar_archivo_subido(ruta_temp)
                st.session_state["filas_ok"] = filas_ok
                st.session_state["pendientes"] = pendientes
                st.session_state["prov"] = prov
                st.session_state["aprendidos"] = aprendidos
                st.session_state["ruta_temp"] = ruta_temp
                st.session_state["nombre_arch"] = archivo_cargado.name
                st.session_state.pop("excel_listo_bytes", None)
                st.session_state.pop("excel_listo_nombre", None)

    if "excel_listo_bytes" in st.session_state:
        st.success("✅ ¡Enviado! El archivo quedó listo para eleventa y guardado en el historial de demanda.")
        if st.session_state.get("drive_ok") is True:
            st.info(f"☁️ **Subido automáticamente a Google Drive** (ID: `{st.session_state.get('drive_msg')}`)")
        elif st.session_state.get("drive_ok") is False:
            st.error(f"❌ **Error al subir a Google Drive:** `{st.session_state.get('drive_msg')}`")
        st.download_button(
            label="📥 Descargar Excel listo para Eleventa",
            data=st.session_state["excel_listo_bytes"],
            file_name=st.session_state["excel_listo_nombre"],
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

    if "filas_ok" in st.session_state:
        st.divider()
        st.success(f"Proveedor detectado: **{st.session_state['prov']}**")

        if st.session_state.get("aprendidos"):
            st.info(
                "🧠 **Auto-aprendizaje:** La IA encontró y guardó automáticamente estos productos nuevos en tu Diccionario Maestro:\n\n"
                + "\n".join(f"- {a}" for a in st.session_state["aprendidos"])
            )

        filas_ok = st.session_state["filas_ok"]
        pendientes = st.session_state["pendientes"]

        if filas_ok:
            st.markdown("### ✅ Productos listos para sumar en eleventa")
            df_preview = pd.DataFrame(filas_ok)
            df_preview["Codigo"] = df_preview["Codigo"].astype(str).str.strip()
            df_preview["Precio Costo"] = pd.to_numeric(df_preview["Precio Costo"], errors="coerce").fillna(0.0)
            df_preview["Existencia"] = pd.to_numeric(df_preview["Existencia"], errors="coerce").fillna(0.0)
            df_preview["Costo_Total_Temp"] = df_preview["Precio Costo"] * df_preview["Existencia"]
            df_agrupado = df_preview.groupby(["Codigo", "Descripcion"], as_index=False).agg({
                "Existencia": "sum",
                "Costo_Total_Temp": "sum"
            })
            df_agrupado["Precio Costo"] = df_agrupado.apply(
                lambda r: round(r["Costo_Total_Temp"] / r["Existencia"], 2) if r["Existencia"] > 0 else 0.0,
                axis=1
            )
            df_agrupado = df_agrupado[["Codigo", "Descripcion", "Precio Costo", "Existencia"]]

            df_editado = st.data_editor(df_agrupado, use_container_width=True, num_rows="dynamic")

            if st.button("🚀 Confirmar y Mandar a Eleventa", type="primary"):
                ts = time.strftime("%Y%m%d_%H%M%S")
                base_n = os.path.splitext(st.session_state["nombre_arch"])[0]
                nombre_out = f"IMPORTAR_ELEVENTA_{ts}_{base_n}.xlsx"
                ruta_out = os.path.join(CARPETA_SALIDA, nombre_out)
                df_export = df_editado.copy()

                # Leer precios actuales de eleventa (si existe inventario_actual_eleventa.xlsx o tuminbase*.xlsx)
                mapa_precios = {}
                ruta_inv_precios = obtener_ruta_inventario()
                if ruta_inv_precios:
                    try:
                        df_inv_tmp = pd.read_excel(ruta_inv_precios, dtype=str)
                        df_inv_tmp.columns = [str(c).strip() for c in df_inv_tmp.columns]
                        col_c = next((c for c in ["Código", "Codigo"] if c in df_inv_tmp.columns), None)
                        col_p = next((c for c in ["P. Venta", "Precio Venta"] if c in df_inv_tmp.columns), None)
                        if col_c and col_p:
                            for _, rv in df_inv_tmp.iterrows():
                                c_limpio = normalizar_codigo(rv[col_c])
                                p_str = str(rv[col_p]).replace("$", "").replace(",", "").strip()
                                try:
                                    mapa_precios[c_limpio] = float(p_str)
                                except ValueError:
                                    pass
                    except Exception:
                        pass

                def calcular_venta(row):
                    cod = normalizar_codigo(row["Codigo"])
                    costo = a_float(row["Precio Costo"], 0.0)
                    margen_obj = 1.25 if costo > 65 else 1.30
                    sugerido = round(costo * margen_obj)
                    actual = mapa_precios.get(cod, 0.0)
                    if actual > 0 and actual >= costo * 1.20:
                        return round(actual) if actual.is_integer() else actual
                    return sugerido

                df_export["Precio Venta"] = df_export.apply(calcular_venta, axis=1)
                df_export["Precio Mayoreo"] = 0
                if "Departamento" not in df_export.columns:
                    df_export["Departamento"] = "Abarrotes"
                df_export["Inv. Minimo"] = 0
                df_export["Inv. Máximo"] = 0
                if "Tipo de Venta" not in df_export.columns:
                    df_export["Tipo de Venta"] = "UNIDAD"
                if "Impuesto 1 (IVA)" not in df_export.columns:
                    df_export["Impuesto 1 (IVA)"] = 0
                if "Impuesto 2 (Otro)" not in df_export.columns:
                    df_export["Impuesto 2 (Otro)"] = 0
                if "Clave Producto / Servicio (CFDI 3.3)" not in df_export.columns:
                    df_export["Clave Producto / Servicio (CFDI 3.3)"] = ""
                if "Unidad de Medida (CFDI 3.3)" not in df_export.columns:
                    df_export["Unidad de Medida (CFDI 3.3)"] = ""

                columnas_eleventa = [
                    "Codigo",
                    "Descripcion",
                    "Precio Costo",
                    "Precio Venta",
                    "Precio Mayoreo",
                    "Departamento",
                    "Existencia",
                    "Inv. Minimo",
                    "Inv. Máximo",
                    "Tipo de Venta",
                    "Impuesto 1 (IVA)",
                    "Impuesto 2 (Otro)",
                    "Clave Producto / Servicio (CFDI 3.3)",
                    "Unidad de Medida (CFDI 3.3)",
                ]
                df_export = df_export[columnas_eleventa]
                df_export.to_excel(ruta_out, index=False, sheet_name="prueba_excel")
                ok_drive, resp_drive = subir_a_google_drive(ruta_out, nombre_out)
                st.session_state["drive_ok"] = ok_drive
                st.session_state["drive_msg"] = resp_drive

                registrar_historial_compras(df_editado, st.session_state["prov"], empleado)

                if os.path.exists(st.session_state["ruta_temp"]):
                    shutil.move(
                        st.session_state["ruta_temp"],
                        os.path.join(CARPETA_PROCESADOS, st.session_state["nombre_arch"])
                    )

                with open(ruta_out, "rb") as f_excel:
                    st.session_state["excel_listo_bytes"] = f_excel.read()
                    st.session_state["excel_listo_nombre"] = nombre_out

                st.balloons()
                del st.session_state["filas_ok"]
                st.rerun()

        if pendientes:
            st.warning(f"⚠️ {len(pendientes)} producto(s) por confirmar o dar de alta (revisa el código sugerido o llena Codigo_Eleventa y dale Guardar):")
            df_pend = pd.DataFrame(pendientes)
            df_pend["Codigo_Eleventa"] = (
                df_pend["Codigo_Sugerido"].fillna("").astype(str).apply(lambda x: "" if es_codigo_pendiente(x) else x)
                if "Codigo_Sugerido" in df_pend.columns
                else ""
            )
            if "Piezas_Por_Paquete" not in df_pend.columns:
                df_pend["Piezas_Por_Paquete"] = 1
            df_pend["Piezas_Por_Paquete"] = pd.to_numeric(df_pend["Piezas_Por_Paquete"], errors="coerce").fillna(1).astype(int)
            df_pend_edit = st.data_editor(df_pend, use_container_width=True)

            if st.button("💾 Guardar Pendientes en Diccionario y Sumar a la Tabla"):
                catalogo_el = cargar_catalogo_eleventa()
                mapa_nombres = {
                    normalizar_codigo(p["Codigo_Eleventa"]): p["Producto_Eleventa"]
                    for p in catalogo_el
                }
                df_actual, _ = cargar_diccionarios()
                claves_existentes = set(
                    zip(
                        df_actual["Proveedor"],
                        df_actual["Identificador_Ticket"].apply(normalizar_codigo)
                    )
                )

                nuevas_filas_sheets = []
                nuevas_filas_ok = []
                pendientes_restantes = []

                for _, row in df_pend_edit.iterrows():
                    cod = str(row.get("Codigo_Eleventa", "")).strip()
                    if cod and not es_codigo_pendiente(cod):
                        prov_r = str(row.get("Proveedor", st.session_state.get("prov", "VARIOS"))).strip().upper()
                        id_r = str(row.get("ID", "")).strip().upper()
                        txt_r = str(row.get("Texto_Original", "")).strip()
                        pzas = a_int(row.get("Piezas_Por_Paquete", 1), 1)
                        cant = a_float(row.get("Cantidad", 1), 1.0)
                        costo_linea = a_float(row.get("Costo_Total_Linea", 0), 0.0)
                        nom_el = mapa_nombres.get(normalizar_codigo(cod), txt_r)

                        clave_r = (prov_r, normalizar_codigo(id_r))
                        if id_r and clave_r not in claves_existentes:
                            claves_existentes.add(clave_r)
                            nuevas_filas_sheets.append([prov_r, id_r, txt_r, cod, nom_el, pzas, "NO"])

                        # Lo suma EN EL MOMENTO a la tabla verde sin volver a llamar a Gemini
                        existencia = cant * pzas
                        costo_unit = round(costo_linea / existencia, 2) if existencia > 0 else 0.0
                        nuevas_filas_ok.append({
                            "Codigo": cod,
                            "Descripcion": nom_el,
                            "Precio Costo": costo_unit,
                            "Existencia": existencia
                        })
                    else:
                        pendientes_restantes.append(row.to_dict())

                if nuevas_filas_sheets:
                    sh = conectar_hoja_diccionario()
                    ws = sh.worksheet("Diccionario_Maestro")
                    escribir_filas_diccionario(ws, nuevas_filas_sheets)
                    cargar_diccionarios.clear()

                if nuevas_filas_ok:
                    st.session_state.setdefault("filas_ok", []).extend(nuevas_filas_ok)
                    st.session_state["pendientes"] = pendientes_restantes
                    st.rerun()
                else:
                    st.warning("Escribe al menos un Código de Barras válido en la columna Codigo_Eleventa.")

with tab2:
    st.subheader("Agregar producto manualmente al Diccionario Maestro")
    with st.form("form_alta_diccionario"):
        c1, c2, c3 = st.columns(3)
        with c1:
            prov_new = st.text_input("Proveedor (ej. BIMBO, MARINELA, SABRITAS, COCA)", value="BIMBO")
            id_new = st.text_input("Clave/ID en el ticket del proveedor")
        with c2:
            ref_new = st.text_input("Descripción en el ticket")
            cod_new = st.text_input("Código de Barras en eleventa")
        with c3:
            prod_new = st.text_input("Nombre del producto en eleventa")
            pzs_new = st.number_input("Piezas individuales por paquete/caja", min_value=1, value=1)

        if st.form_submit_button("💾 Guardar en Diccionario Maestro"):
            if id_new and cod_new and prod_new:
                if guardar_en_diccionario(prov_new, id_new, ref_new, cod_new, prod_new, pzs_new):
                    st.success(f"Guardado: {prod_new} ({pzs_new} pzs/paq).")
                else:
                    st.warning("Ese producto (proveedor + clave) ya existe en el Diccionario Maestro.")
            else:
                st.error("Llena al menos la Clave en ticket, Código en eleventa y Nombre del producto.")

    st.divider()
    df_dic_view, df_combos = cargar_diccionarios()
    filtro = st.text_input("Buscar por producto, código o proveedor:")
    if filtro:
        mask = df_dic_view.apply(lambda r: filtro.lower() in str(r.values).lower(), axis=1)
        df_vista = df_dic_view[mask]
    else:
        df_vista = df_dic_view

    st.caption(f"Mostrando **{len(df_vista)}** de **{len(df_dic_view)}** productos registrados (filas vacías ignoradas; la columna H se calcula sola en Google Sheets).")

    cols_bloqueadas = ["Estado_Vinculacion"] if "Estado_Vinculacion" in df_vista.columns else []
    df_editado_dic = st.data_editor(
        df_vista,
        use_container_width=True,
        num_rows="dynamic",
        disabled=cols_bloqueadas,
        key="editor_diccionario"
    )

    if st.button("💾 Guardar cambios en Diccionario"):
        if filtro:
            df_guardar = df_dic_view.copy()
            idx_existentes = df_editado_dic.index.intersection(df_guardar.index)
            df_guardar.loc[idx_existentes] = df_editado_dic.loc[idx_existentes]
            idx_nuevos = df_editado_dic.index.difference(df_guardar.index)
            if len(idx_nuevos) > 0:
                df_guardar = pd.concat([df_guardar, df_editado_dic.loc[idx_nuevos]], ignore_index=True)
        else:
            df_guardar = df_editado_dic.copy()

        # Garantizar columnas A-G y quitar filas vacías
        for col in COLS_DICCIONARIO_AG:
            if col not in df_guardar.columns:
                df_guardar[col] = "NO" if col == "Ignorar" else ("1" if col == "Piezas_Por_Paquete" else "")

        df_subir = df_guardar[COLS_DICCIONARIO_AG].fillna("").astype(str)
        for col in COLS_DICCIONARIO_AG:
            df_subir[col] = df_subir[col].str.strip()
        df_subir["Proveedor"] = df_subir["Proveedor"].str.upper()
        df_subir["Identificador_Ticket"] = df_subir["Identificador_Ticket"].str.upper()
        df_subir["Ignorar"] = df_subir["Ignorar"].replace("", "NO").str.upper()
        df_subir = df_subir[(df_subir["Proveedor"] != "") | (df_subir["Identificador_Ticket"] != "")].reset_index(drop=True)

        # Guardar Piezas_Por_Paquete como número entero y el resto como texto crudo (RAW)
        filas_finales = [
            [
                r["Proveedor"],
                r["Identificador_Ticket"],
                r["Referencia_Ticket"],
                r["Codigo_Eleventa"],
                r["Producto_Eleventa"],
                a_int(r["Piezas_Por_Paquete"], 1),
                r["Ignorar"],
            ]
            for _, r in df_subir.iterrows()
        ]

        sh = conectar_hoja_diccionario()
        ws = sh.worksheet("Diccionario_Maestro")
        # Limpia SOLO columnas A-G desde fila 2 (NO borra encabezados ni la fórmula ARRAYFORMULA en H2)
        ws.batch_clear(["A2:G"])
        if filas_finales:
            ws.update(
                range_name=f"A2:G{1 + len(filas_finales)}",
                values=filas_finales,
                value_input_option="RAW"
            )
        cargar_diccionarios.clear()
        st.success(f"✅ {len(filas_finales)} filas guardadas en columnas A–G (ceros iniciales y fórmula H2 intactos).")
        st.toast("✅ Cambios guardados en Google Sheets.")

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_dic_view.to_excel(writer, sheet_name="Diccionario_Maestro", index=False)
        df_combos.to_excel(writer, sheet_name="Reglas_Combos_Mixtos", index=False, startrow=2)
    st.download_button(
        label="📥 Descargar respaldo en Excel (desde Google Sheets)",
        data=buffer.getvalue(),
        file_name="diccionario_maestro_Tumin_v3.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with tab3:
    st.subheader("📈 Historial de Compras y Proyección de Demanda")
    if os.path.exists(ARCHIVO_HISTORIAL):
        df_hist = pd.read_excel(ARCHIVO_HISTORIAL, dtype={"Codigo": str})
        df_hist["Fecha_dt"] = pd.to_datetime(df_hist["Fecha"], errors="coerce")
        df_hist["Inversion_$"] = df_hist["Precio Costo"] * df_hist["Existencia"]

        resumen = df_hist.groupby(["Codigo", "Descripcion"], as_index=False).agg(
            Veces_Pedido=("Fecha_dt", "count"),
            Total_Piezas_Compradas=("Existencia", "sum"),
            Promedio_Piezas_Por_Pedido=("Existencia", "mean"),
            Ultimo_Costo=("Precio Costo", "last"),
            Inversion_Total=("Inversion_$", "sum"),
            Ultima_Compra=("Fecha_dt", "max")
        )
        resumen["Promedio_Piezas_Por_Pedido"] = resumen["Promedio_Piezas_Por_Pedido"].round(1)
        resumen["Inversion_Total"] = resumen["Inversion_Total"].round(2)
        resumen = resumen.sort_values(by="Inversion_Total", ascending=False)
        st.dataframe(resumen, use_container_width=True)
    else:
        st.info("Aún no hay entradas registradas. Sube y confirma tu primer ticket para activar la proyección de demanda.")

with tab4:
    st.subheader("⚠️ Alertas de Subida de Costos y Estado del Sistema")
    archivos_salida = os.listdir(CARPETA_SALIDA)
    alertas = [f for f in archivos_salida if f.startswith("ALERTA_SUBIDA_COSTO_")]
    cola = [f for f in archivos_salida if f.startswith("IMPORTAR_ELEVENTA_")]

    df_dic_diag, _ = cargar_diccionarios()
    cat_diag = cargar_catalogo_eleventa()
    ruta_inv_diag = obtener_ruta_inventario()

    m1, m2, m3 = st.columns(3)
    m1.metric("Pedidos en cola esperando Eleventa", len(cola))
    m2.metric("Productos en Diccionario Maestro", len(df_dic_diag))
    m3.metric("Productos en Catálogo Eleventa", len(cat_diag))
    st.caption(
        f"Catálogo leído desde: `{os.path.basename(ruta_inv_diag) if ruta_inv_diag else 'No encontrado'}` | "
        f"Auto-guardar IA: `{'ACTIVADO' if AUTO_GUARDAR_IA else 'DESACTIVADO'}` | "
        f"Auto-guardar EAN nuevos: `{'ACTIVADO' if AUTO_GUARDAR_BARCODE_NUEVO else 'DESACTIVADO'}`"
    )

    if alertas:
        for al in sorted(alertas, reverse=True):
            st.markdown(f"**Reporte:** `{al}`")
            st.dataframe(pd.read_excel(os.path.join(CARPETA_SALIDA, al)), use_container_width=True)
    else:
        st.success("Sin alertas de subida de precios pendientes.")
