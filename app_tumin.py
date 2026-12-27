import os
import re
import json
import time
import shutil
import socket
import pandas as pd
import unicodedata
import openpyxl
import pdfplumber
import streamlit as st
from PIL import Image
from google import genai
from google.genai import types

# ==============================================================================
# 1. CONFIGURACIÓN DE RUTAS DE TIENDA TUMIN
# ==============================================================================
# Si existe G:\My Drive (en tu PC) lo usa; si está en la nube usa la carpeta actual
if os.path.exists(r"G:\My Drive\Tienda_Tumin_Inventario"):
    BASE_DIR = r"G:\My Drive\Tienda_Tumin_Inventario"
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

CARPETA_ENTRADAS   = os.path.join(BASE_DIR, "1_Entradas_Nuevas")
CARPETA_PROCESADOS = os.path.join(BASE_DIR, "2_Procesados_Historial")
CARPETA_SALIDA     = os.path.join(BASE_DIR, "3_Listos_Para_Eleventa")
CARPETA_IMPORTADOS = os.path.join(BASE_DIR, "4_Importados_Eleventa_OK")
ARCHIVO_DICCIONARIO = os.path.join(BASE_DIR, "diccionario_maestro_Tumin_v3.xlsx")
ARCHIVO_INVENTARIO_ACTUAL = r"C:\Tumin_Temp\inventario_actual_eleventa.xlsx"
ARCHIVO_API_KEY     = os.path.join(BASE_DIR, "gemini_api_key.txt")
ARCHIVO_HISTORIAL   = os.path.join(BASE_DIR, "historial_entradas_tumin.xlsx")
ARCHIVO_INVENTARIO_ACTUAL = os.path.join(BASE_DIR, "inventario_actual_eleventa.xlsx")

for c in [CARPETA_ENTRADAS, CARPETA_PROCESADOS, CARPETA_SALIDA, CARPETA_IMPORTADOS]:
    os.makedirs(c, exist_ok=True)

st.set_page_config(page_title="Tienda Tumin IA - Inventario", page_icon="🛒", layout="wide")

def obtener_ruta_diccionario():
    import glob
    if os.path.exists(ARCHIVO_DICCIONARIO):
        return ARCHIVO_DICCIONARIO
    archivos_encontrados = glob.glob(os.path.join(BASE_DIR, "*diccionario*.xlsx")) + glob.glob("*diccionario*.xlsx")
    if archivos_encontrados:
        return archivos_encontrados[0]
    return ARCHIVO_DICCIONARIO
# ==============================================================================
# 2. DICCIONARIO, CATÁLOGO ELEVENTA E HISTORIAL
# ==============================================================================
import json
import gspread
from google.oauth2.service_account import Credentials

SHEET_ID = "1DQ_Ac-J0Sshgs-y9kzsUGy6Q4JV6DFSMBf_oIF9OMQc"

@st.cache_resource
def obtener_cliente_gspread():
    info = json.loads(st.secrets["gdrive_service_account"])
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    creds = Credentials.from_service_account_info(info, scopes=scopes)
    return gspread.authorize(creds)

def conectar_hoja_diccionario():
    gc = obtener_cliente_gspread()
    return gc.open_by_key(SHEET_ID)

@st.cache_data(ttl=60, show_spinner=False)
def cargar_diccionarios():
    sh = conectar_hoja_diccionario()

    # Hoja 1: Diccionario_Maestro
    ws_main = sh.worksheet("Diccionario_Maestro")
    datos_main = ws_main.get_all_values()
    df_main = pd.DataFrame(datos_main[1:], columns=datos_main[0])
    df_main["Piezas_Por_Paquete"] = pd.to_numeric(df_main["Piezas_Por_Paquete"], errors="coerce").fillna(1).astype(int)
    df_main["Identificador_Ticket"] = df_main["Identificador_Ticket"].fillna("").astype(str).str.strip().str.upper()
    df_main["Proveedor"] = df_main["Proveedor"].fillna("").astype(str).str.strip().str.upper()
    df_main["Ignorar"] = df_main["Ignorar"].fillna("NO").astype(str).str.strip().str.upper()

    # Hoja 2: Reglas_Combos_Mixtos (encabezados en fila 3, igual que skiprows=2)
    ws_combos = sh.worksheet("Reglas_Combos_Mixtos")
    datos_combos = ws_combos.get_all_values()
    if len(datos_combos) > 3:
        df_combos = pd.DataFrame(datos_combos[3:], columns=datos_combos[2])
    else:
        df_combos = pd.DataFrame(columns=datos_combos[2] if len(datos_combos) > 2 else [])
    df_combos["ID_Combo_Juntos"] = df_combos["ID_Combo_Juntos"].fillna("").astype(str).str.strip()
    df_combos["Piezas_Componente"] = pd.to_numeric(df_combos["Piezas_Componente"], errors="coerce").fillna(1).astype(int)
    df_combos["Proporcion_Costo"] = pd.to_numeric(df_combos["Proporcion_Costo"], errors="coerce").fillna(1.0).astype(float)

    return df_main, df_combos

def normalizar_codigo(codigo):
    """Quita ceros a la izquierda en cualquier código numérico (ej. '020070102' -> '20070102')."""
    c = str(codigo or "").strip().upper()
    if c.isdigit():
        return c.lstrip("0") or "0"
    return c

def cargar_catalogo_eleventa():
    """Lee el catálogo exportado de eleventa usando los encabezados reales (Código y Producto)."""
    import glob
    ruta_inv = ARCHIVO_INVENTARIO_ACTUAL
    if not os.path.exists(ruta_inv):
        encontrados = glob.glob(os.path.join(BASE_DIR, "*inventario*.xlsx")) + glob.glob("*inventario*.xlsx")
        if encontrados:
            ruta_inv = encontrados[0]
        else:
            return []

    df_inv = pd.read_excel(ruta_inv, dtype=str)
    # Limpia espacios invisibles en los nombres de las columnas
    df_inv.columns = [str(c).strip() for c in df_inv.columns]

    col_cod = next((c for c in ["Código", "Codigo"] if c in df_inv.columns), df_inv.columns[0])
    col_desc = next((c for c in ["Producto", "Descripción", "Descripcion"] if c in df_inv.columns), df_inv.columns[1])

    sub = df_inv[[col_cod, col_desc]].dropna()
    return [
        {
            "Codigo_Eleventa": str(r[col_cod]).replace(".0", "").strip(),
            "Producto_Eleventa": str(r[col_desc]).strip()
        }
        for _, r in sub.iterrows()
    ]

def subir_a_google_drive(ruta_local, nombre_archivo):
    """Sube el Excel listo para Eleventa a tu Google Drive usando tu Webhook de Apps Script."""
    try:
        import base64
        import requests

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
    prov_u = proveedor.strip().upper()
    id_u = id_ticket.strip().upper()
    id_norm = normalizar_codigo(id_u)

    # Usa la copia en caché (evita el error 429 de lecturas por minuto)
    df_actual, _ = cargar_diccionarios()
    existe = df_actual[
        (df_actual["Proveedor"] == prov_u) &
        (df_actual["Identificador_Ticket"].apply(normalizar_codigo) == id_norm)
    ]
    if not existe.empty:
        return False

    sh = conectar_hoja_diccionario()
    ws = sh.worksheet("Diccionario_Maestro")
    ws.append_row([
        prov_u,
        id_u,
        ref_ticket.strip(),
        codigo_el.strip(),
        prod_el.strip(),
        int(piezas_paq),
        "NO"
    ])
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
# 3. LECTORES (EXCEL, COCA PDF, AURRERA PDF Y VISIÓN GEMINI AUTO-APRENDIZAJE)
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
    palabras_clave = [w for w in re.findall(r'[A-Z0-9\.]+', nombre_upper) if w not in ["COMPRA", "NR", "PET", "LATA", "VIDRIO", "VR", "R"]]
    for _, row in diccionario_coca.iterrows():
        cod = str(row["Codigo_Eleventa"]).strip()
        if cod == "PENDIENTE_ALTA":
            continue
        ref = str(row["Referencia_Ticket"]).upper()
        if len(palabras_clave) >= 2 and all(tok in ref for tok in palabras_clave[:2]):
            return cod, row["Producto_Eleventa"]
    return "PENDIENTE_ALTA", nombre_upper


def interpretar_combo_dinamico(texto_promo, cant_combos_pedidos, costo_total_linea, diccionario_coca):
    texto_limpio = re.sub(r'^Compra\s+', '', texto_promo.strip(), flags=re.IGNORECASE)
    secciones = texto_limpio.split("=")
    lado_izq = secciones[0].strip()
    lado_der = secciones[1].strip() if len(secciones) > 1 else ""
    partes = [p.strip() for p in lado_izq.split("+") if p.strip()]
    if lado_der and "HASTA" not in lado_der.upper() and "%" not in lado_der:
        partes.append(lado_der)

    componentes = []
    for parte in partes:
        m_cant = re.match(r'^(\d+)\s+(.+)$', parte)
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
                ("Fanta Naranja 2L", "PENDIENTE_ALTA", 2 * cant_paq),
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
        match_upc = re.search(r'\b(0\d{13}|\d{13})\b', linea)
        if not match_upc:
            continue

        upc = match_upc.group(1)
        # Revisa las líneas siguientes hasta el próximo código de barras
        bloque_lineas = [linea]
        for j in range(i + 1, min(i + 7, len(lineas))):
            if re.search(r'\b(0\d{13}|\d{13})\b', lineas[j]):
                break
            bloque_lineas.append(lineas[j])
        bloque = " ".join(bloque_lineas)

        # Ignora envíos / servicio a domicilio aunque traigan cantidad o precio
        if "DOMICILI" in bloque.upper():
            continue

        # Detecta cualquier descuento negativo en ese producto (ej. "-$35.00" o "$-35.00")
        descuentos = re.findall(r'-\s*\$\s*([\d,]+\.\d{2})|\$\s*-\s*([\d,]+\.\d{2})', bloque)
        total_descuento = sum(float((a or b).replace(",", "")) for a, b in descuentos)

        # Quita el código de barras inicial, cualquier precio al final y limpia acentos/ñ
        desc_bruta = re.sub(r'^\s*\d{8,14}\s*', '', linea).strip()
        desc_bruta = re.sub(r'\s*\$\s*[\d,]+\.\d{2}.*$', '', desc_bruta).strip()
        if not desc_bruta and i + 1 < len(lineas):
            desc_bruta = lineas[i + 1].strip()
        texto_limpio = limpiar_texto_sin_acentos(desc_bruta)

        match_mult = re.search(r'(\d+)\s*X\s*\$\s*([\d,]+\.\d{2})', bloque)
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
            match_precio = re.findall(r'\$\s*([\d,]+\.\d{2})', bloque)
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


    catalogo_dic = diccionario_df[
        ["Proveedor", "Identificador_Ticket", "Referencia_Ticket", "Producto_Eleventa", "Codigo_Eleventa", "Piezas_Por_Paquete"]
    ].to_dict(orient="records")
    catalogo_eleventa = cargar_catalogo_eleventa()
    lista_dic_txt = "\n".join(
        f"{r.get('Proveedor','')}|{r.get('Identificador_Ticket','')}|{r.get('Codigo_Eleventa','')}|{r.get('Producto_Eleventa','')}|{r.get('Piezas_Por_Paquete',1)}"
        for r in catalogo_dic
    )
    lista_el_txt = "\n".join(
        f"{p.get('Codigo_Eleventa','')}|{p.get('Producto_Eleventa','')}"
        for p in catalogo_eleventa
    )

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

    # Paso 1: leer UNA página a la vez y ACUMULAR todos los productos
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

        txt_foto = re.sub(r'^```json\s*|\s*```$', '', resp_foto.text.strip(), flags=re.IGNORECASE).strip()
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
    # Suma el IEPS / IVA en Python antes de cruzar (así nunca se pierde)
    for it in items_foto:
        imp_pct = float(it.get("impuesto_pct", 0) or 0)
        costo_base = float(it.get("costo_total_linea", 0) or 0)
        if imp_pct > 0:
            it["costo_total_linea"] = round(costo_base * (1 + imp_pct / 100.0), 2)

    # Paso 2: cruzar solo texto contra el diccionario + catálogo
    prompt_cruce = f"""
    Cruza CADA producto de PRODUCTOS DEL TICKET contra el DICCIONARIO y el CATÁLOGO DE ELEVENTA.

    REGLAS ESTRICTAS:
    1. DEVUELVE EXACTAMENTE los {len(items_foto)} productos recibidos en PRODUCTOS DEL TICKET. NO omitas, NO fusiones ni agregues ninguno.
    2. NO cambies "cantidad", "costo_total_linea" ni "piezas_por_paquete" que ya vienen en PRODUCTOS DEL TICKET (ya incluyen impuestos).
    3. Primero busca en DICCIONARIO (Proveedor|ID_Ticket|Codigo_Eleventa|Nombre_Eleventa|Piezas).
    4. Si no está, busca en CATÁLOGO (Codigo_Eleventa|Nombre_Eleventa). SOLO empata si el producto Y el gramaje/presentación coinciden claramente (ej. NO empates 365g con 180g, ni 6p con 3p).
    5. Si NO hay coincidencia clara y exacta, deja "codigo_eleventa_sugerido": "PENDIENTE_ALTA".

    DICCIONARIO:
    {lista_dic_txt}

    CATÁLOGO ELEVENTA:
    {lista_el_txt}

    PRODUCTOS DEL TICKET:
    {json.dumps(items_foto, ensure_ascii=False)}

    Responde ÚNICAMENTE con un JSON válido (sin markdown):
    {{
      "proveedor": "{proveedor_detectado}",
      "items": [
        {{
          "id_ticket": "...",
          "descripcion_ticket": "...",
          "cantidad": 1,
          "costo_total_linea": 0.00,
          "codigo_eleventa_sugerido": "código exacto o PENDIENTE_ALTA",
          "nombre_eleventa_sugerido": "nombre en eleventa",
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
        

    texto_resp = re.sub(r'^```json\s*|\s*```$', '', response.text.strip(), flags=re.IGNORECASE).strip()
    datos = json.loads(texto_resp)

    proveedor = str(datos.get("proveedor", "TICKET_FOTO")).strip().upper()

    items = []
    aprendidos = []
    nuevos_para_sheets = []

    claves_existentes = set(
        zip(
            diccionario_df["Proveedor"].fillna("").astype(str).str.strip().str.upper(),
            diccionario_df["Identificador_Ticket"].fillna("").apply(normalizar_codigo)
        )
    )

    def extraer_medida(texto):
        return set(re.findall(r'(\d+(?:\.\d+)?)\s*(ML|LT|L|GR|G|KG)\b', str(texto).upper()))

    for it in datos.get("items", []):
        cant = float(it.get("cantidad", 1))
        costo_tot = float(it.get("costo_total_linea", 0))
        id_tk = str(it.get("id_ticket", "")).strip().upper()
        desc_tk = str(it.get("descripcion_ticket", "")).strip()
        cod_sug = str(it.get("codigo_eleventa_sugerido", "PENDIENTE_ALTA")).strip()
        nom_sug = str(it.get("nombre_eleventa_sugerido", desc_tk)).strip()
        pzs_paq = int(it.get("piezas_por_paquete", 1) or 1)

        # Freno por contenido neto: si el ticket y eleventa traen medidas distintas (ej. 946ML vs 200ML), no lo guarda mal
        if cod_sug and cod_sug != "PENDIENTE_ALTA":
            med_tk = extraer_medida(desc_tk)
            med_el = extraer_medida(nom_sug)
            if med_tk and med_el and med_tk != med_el:
                cod_sug = "PENDIENTE_ALTA"

        if cod_sug and cod_sug != "PENDIENTE_ALTA" and id_tk:
            clave = (proveedor, normalizar_codigo(id_tk))
            if clave not in claves_existentes:
                claves_existentes.add(clave)
                nuevos_para_sheets.append([
                    proveedor,
                    id_tk,
                    desc_tk,
                    cod_sug,
                    nom_sug,
                    pzs_paq,
                    "NO"
                ])
                aprendidos.append(f"{proveedor}: {desc_tk} -> {nom_sug} ({cod_sug})")

        if cant > 0:
            items.append({
                "Proveedor": proveedor,
                "ID": id_tk,
                "Texto_Original": desc_tk,
                "Cantidad": int(cant) if cant.is_integer() else cant,
                "Costo_Total_Linea": round(costo_tot, 2),
                "Codigo_Sugerido": cod_sug,
                "Piezas_Por_Paquete": pzs_paq
            })

    if nuevos_para_sheets:
        sh = conectar_hoja_diccionario()
        ws = sh.worksheet("Diccionario_Maestro")
        ws.append_rows(nuevos_para_sheets)
        cargar_diccionarios.clear()

    return items, proveedor, aprendidos

    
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
        # Recargamos diccionario por si la IA acaba de aprender productos nuevos
        diccionario, combos_mixtos = cargar_diccionarios()
    else:
        return [], [], "FORMATO_NO_SOPORTADO", []

    filas_eleventa = []
    pendientes = []

    for item in crudos:
        if item["Proveedor"] == "COCA" and item["ID"] in combos_mixtos["ID_Combo_Juntos"].values:
            sub_items = combos_mixtos[combos_mixtos["ID_Combo_Juntos"] == item["ID"]]
            for _, comp in sub_items.iterrows():
                if comp["Codigo_Eleventa_Componente"] == "PENDIENTE_ALTA":
                    pendientes.append(item)
                    continue
                piezas = item["Cantidad"] * comp["Piezas_Componente"]
                costo_comp = item["Costo_Total_Linea"] * comp["Proporcion_Costo"]
                costo_unit = round(costo_comp / piezas, 2) if piezas > 0 else 0.0
                filas_eleventa.append({
                    "Codigo": comp["Codigo_Eleventa_Componente"],
                    "Descripcion": comp["Producto_Eleventa"],
                    "Precio Costo": costo_unit,
                    "Existencia": piezas
                })
            continue

        id_norm = normalizar_codigo(item["ID"])
        # 1) Busca coincidencia exacta o sin cero inicial en el Diccionario Maestro
        match = diccionario[
            (diccionario["Proveedor"] == item["Proveedor"]) &
            (diccionario["Identificador_Ticket"].apply(normalizar_codigo) == id_norm)
        ]

        # 2) Si no está en el diccionario, busca el código en el Diccionario de OTRO proveedor
        #    o en el catálogo de eleventa (si está disponible) y LO AUTO-APRENDE
        # Solo los códigos de barras reales (UPC/EAN) tienen entre 12 y 14 dígitos
        if match.empty and id_norm.isdigit() and len(id_norm) >= 12:
            match_otro_prov = diccionario[
                diccionario["Codigo_Eleventa"].apply(normalizar_codigo) == id_norm
            ]
            if not match_otro_prov.empty:
                reg_m = match_otro_prov.iloc[0]
                # En Aurrerá se compra por pieza suelta (factor 1); no copiar paquetes de Coca/Jorge/Claudio
                pzas_auto = 1 if item["Proveedor"] == "AURRERA" else int(reg_m["Piezas_Por_Paquete"])
                guardar_en_diccionario(
                    item["Proveedor"], id_norm, item["Texto_Original"],
                    reg_m["Codigo_Eleventa"], reg_m["Producto_Eleventa"], pzas_auto
                )
                diccionario, combos_mixtos = cargar_diccionarios()
                aprendidos.append(f"{item['Proveedor']}: {item['Texto_Original']} -> {reg_m['Producto_Eleventa']} ({reg_m['Codigo_Eleventa']})")
                match = match_otro_prov.iloc[[0]]
            else:
                catalogo_el = cargar_catalogo_eleventa()
                for prod in catalogo_el:
                    if normalizar_codigo(prod["Codigo_Eleventa"]) == id_norm:
                        guardar_en_diccionario(
                            item["Proveedor"], id_norm, item["Texto_Original"],
                            prod["Codigo_Eleventa"], prod["Producto_Eleventa"], 1
                        )
                        diccionario, combos_mixtos = cargar_diccionarios()
                        aprendidos.append(f"{item['Proveedor']}: {item['Texto_Original']} -> {prod['Producto_Eleventa']} ({prod['Codigo_Eleventa']})")
                        match = diccionario[
                            (diccionario["Proveedor"] == item["Proveedor"]) &
                            (diccionario["Identificador_Ticket"].apply(normalizar_codigo) == id_norm)
                        ]
                        break
                # Si tampoco existe en eleventa, pero SÍ trae código de barras limpio, darlo de alta solo
                if match.empty:
                    nombre_limpio = item["Texto_Original"].strip()
                    guardar_en_diccionario(
                        item["Proveedor"], id_norm, nombre_limpio,
                        id_norm, nombre_limpio, 1
                    )
                    diccionario, combos_mixtos = cargar_diccionarios()
                    aprendidos.append(f"{item['Proveedor']} (NUEVO): {nombre_limpio} -> {id_norm}")
                    match = diccionario[
                        (diccionario["Proveedor"] == item["Proveedor"]) &
                        (diccionario["Identificador_Ticket"].apply(normalizar_codigo) == id_norm)
                    ]

        if match.empty and item["Proveedor"] == "COCA" and (len(item["ID"]) >= 7 or "=" in item["Texto_Original"]):
            componentes = interpretar_combo_dinamico(
                item["Texto_Original"], item["Cantidad"], item["Costo_Total_Linea"], diccionario_coca
            )
            if not componentes:
                pendientes.append(item)
            else:
                for comp in componentes:
                    if comp["Codigo"] == "PENDIENTE_ALTA":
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
            
        # 3) Si no está en Diccionario, usa el cruce automático que ya encontró Gemini en el catálogo de eleventa
        cod_sug = normalizar_codigo(item.get("Codigo_Sugerido", ""))
        pzas_sug = int(item.get("Piezas_Por_Paquete", 1) or 1)
        if match.empty and cod_sug and cod_sug != "PENDIENTE_ALTA":
            catalogo_el = cargar_catalogo_eleventa()
            for prod in catalogo_el:
                if normalizar_codigo(prod["Codigo_Eleventa"]) == cod_sug:
                    guardar_en_diccionario(
                        item["Proveedor"], id_norm, item["Texto_Original"],
                        prod["Codigo_Eleventa"], prod["Producto_Eleventa"], pzas_sug
                    )
                    diccionario, combos_mixtos = cargar_diccionarios()
                    aprendidos.append(f"{item['Proveedor']} (IA): {item['Texto_Original']} -> {prod['Producto_Eleventa']} ({prod['Codigo_Eleventa']})")
                    match = diccionario[
                        (diccionario["Proveedor"] == item["Proveedor"]) &
                        (diccionario["Identificador_Ticket"].apply(normalizar_codigo) == id_norm)
                    ]
                    break
        if match.empty or match.iloc[0]["Codigo_Eleventa"] == "PENDIENTE_ALTA":
            pendientes.append(item)
            continue

        reg = match.iloc[0]
        if reg["Ignorar"] == "SI":
            continue

        pzas_paq = 1 if item["Proveedor"] == "AURRERA" else int(reg["Piezas_Por_Paquete"])
        piezas = item["Cantidad"] * pzas_paq
        costo_unit = round(item["Costo_Total_Linea"] / piezas, 2) if piezas > 0 else 0.0

        filas_eleventa.append({
            "Codigo": reg["Codigo_Eleventa"],
            "Descripcion": reg["Producto_Eleventa"],
            "Precio Costo": costo_unit,
            "Existencia": piezas
        })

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

            with st.spinner("Leyendo ticket, empatando con eleventa y actualizando Diccionario Maestro..."):
                filas_ok, pendientes, prov, aprendidos = analizar_archivo_subido(ruta_temp)
                st.session_state["filas_ok"] = filas_ok
                st.session_state["pendientes"] = pendientes
                st.session_state["prov"] = prov
                st.session_state["aprendidos"] = aprendidos
                st.session_state["ruta_temp"] = ruta_temp
                st.session_state["nombre_arch"] = archivo_cargado.name
                # Limpia cualquier descarga anterior
                st.session_state.pop("excel_listo_bytes", None)
                st.session_state.pop("excel_listo_nombre", None)

    # Si ya se confirmó un ticket, muestra el botón de descarga aunque la página se recargue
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
            df_preview["Costo_Total_Temp"] = df_preview["Precio Costo"] * df_preview["Existencia"]
            df_agrupado = df_preview.groupby(["Codigo", "Descripcion"], as_index=False).agg({
                "Existencia": "sum",
                "Costo_Total_Temp": "sum"
            })
            df_agrupado["Precio Costo"] = (df_agrupado["Costo_Total_Temp"] / df_agrupado["Existencia"]).round(2)
            df_agrupado = df_agrupado[["Codigo", "Descripcion", "Precio Costo", "Existencia"]]

            df_editado = st.data_editor(df_agrupado, use_container_width=True, num_rows="dynamic")

            if st.button("🚀 Confirmar y Mandar a Eleventa", type="primary"):
                ts = time.strftime("%Y%m%d_%H%M%S")
                base_n = os.path.splitext(st.session_state["nombre_arch"])[0]
                nombre_out = f"IMPORTAR_ELEVENTA_{ts}_{base_n}.xlsx"
                ruta_out = os.path.join(CARPETA_SALIDA, nombre_out)
                df_export = df_editado.copy()

                # Leer precios actuales de eleventa (si existe el archivo)
                mapa_precios = {}
                if os.path.exists(ARCHIVO_INVENTARIO_ACTUAL):
                    try:
                        df_inv_tmp = pd.read_excel(ARCHIVO_INVENTARIO_ACTUAL, dtype=str)
                        col_c = "Código" if "Código" in df_inv_tmp.columns else "Codigo"
                        col_p = "P. Venta" if "P. Venta" in df_inv_tmp.columns else ("Precio Venta" if "Precio Venta" in df_inv_tmp.columns else None)
                        if col_p:
                            for _, rv in df_inv_tmp.iterrows():
                                c_limpio = str(rv[col_c]).strip().lstrip("0")
                                p_str = str(rv[col_p]).replace("$", "").replace(",", "").strip()
                                try:
                                    mapa_precios[c_limpio] = float(p_str)
                                except ValueError:
                                    pass
                    except Exception:
                        pass

                def calcular_venta(row):
                    cod = str(row["Codigo"]).strip().lstrip("0")
                    costo = float(row["Precio Costo"])
                    margen_obj = 1.25 if costo > 65 else 1.30
                    sugerido = round(costo * margen_obj)
                    actual = mapa_precios.get(cod, 0.0)
                    # Respeta tu precio actual si deja al menos 20% (ej. Nutri $23 >= $22.80)
                    if actual > 0 and actual >= costo * 1.20:
                        return round(actual) if actual.is_integer() else actual
                    return sugerido

                df_export["Precio Venta"] = df_export.apply(calcular_venta, axis=1)
                # Precio de mayoreo desactivado: siempre 0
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
            st.warning(f"⚠️ {len(pendientes)} producto(s) aún no existen en eleventa (llena su Código de Barras y dale Guardar para aprenderlos):")
            df_pend = pd.DataFrame(pendientes)
            df_pend["Codigo_Eleventa"] = (
                df_pend["Codigo_Sugerido"].fillna("").astype(str).replace("PENDIENTE_ALTA", "")
                if "Codigo_Sugerido" in df_pend.columns
                else ""
            )
            if "Piezas_Por_Paquete" not in df_pend.columns:
                df_pend["Piezas_Por_Paquete"] = df_pend.get("Piezas_Sugeridas", 1)
            df_pend["Piezas_Por_Paquete"] = pd.to_numeric(df_pend["Piezas_Por_Paquete"], errors="coerce").fillna(1).astype(int)
            df_pend_edit = st.data_editor(df_pend, width="stretch")

            if st.button("💾 Guardar Pendientes en Diccionario y Re-procesar"):
                catalogo_el = cargar_catalogo_eleventa()
                mapa_nombres = {
                    normalizar_codigo(p["Codigo_Eleventa"]): p["Producto_Eleventa"]
                    for p in catalogo_el
                }
                guardados = 0
                for _, row in df_pend_edit.iterrows():
                    cod = str(row.get("Codigo_Eleventa", "")).strip()
                    if cod:
                        nom_el = mapa_nombres.get(normalizar_codigo(cod), row.get("Texto_Original", ""))
                        guardar_en_diccionario(
                            row.get("Proveedor", st.session_state.get("prov", "VARIOS")),
                            row.get("ID", ""),
                            row.get("Texto_Original", ""),
                            cod,
                            nom_el,
                            int(row.get("Piezas_Por_Paquete", 1))
                        )
                        guardados += 1             
                    if guardados > 0:
                    st.success(f"✅ {guardados} producto(s) guardados en el Diccionario Maestro. Re-procesando...")
                    filas_ok, pendientes_nuevos, prov, aprendidos = analizar_archivo_subido(st.session_state["ruta_temp"])
                    st.session_state["filas_ok"] = filas_ok
                    st.session_state["pendientes"] = pendientes_nuevos
                    st.session_state["prov"] = prov
                    st.rerun()
                else:
                    st.warning("Escribe al menos un Código de Barras en la columna Codigo_Eleventa.")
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

    df_editado = st.data_editor(
        df_vista,
        width="stretch",
        num_rows="dynamic",
        key="editor_diccionario"
    )

    if st.button("💾 Guardar cambios en Diccionario"):
        if filtro:
            idx_existentes = df_editado.index.intersection(df_dic_view.index)
            df_dic_view.loc[idx_existentes] = df_editado.loc[idx_existentes]
            idx_nuevos = df_editado.index.difference(df_dic_view.index)
            if len(idx_nuevos) > 0:
                df_dic_view = pd.concat([df_dic_view, df_editado.loc[idx_nuevos]], ignore_index=True)
            df_guardar = df_dic_view
        else:
            df_guardar = df_editado

        sh = conectar_hoja_diccionario()
        ws = sh.worksheet("Diccionario_Maestro")
        df_subir = df_guardar.fillna("").astype(str)
        ws.clear()
        ws.update([df_subir.columns.tolist()] + df_subir.values.tolist())
        cargar_diccionarios.clear()
        
        st.success("✅ Cambios guardados en tiempo real en Google Sheets.")
        st.toast("✅ Cambios guardados en Google Sheets.")

    import io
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
    st.subheader("⚠️ Alertas de Subida de Costos y Cola de Eleventa")
    archivos_salida = os.listdir(CARPETA_SALIDA)
    alertas = [f for f in archivos_salida if f.startswith("ALERTA_SUBIDA_COSTO_")]
    cola = [f for f in archivos_salida if f.startswith("IMPORTAR_ELEVENTA_")]

    st.metric("Pedidos en cola esperando inyección a eleventa", len(cola))
    if alertas:
        for al in sorted(alertas, reverse=True):
            st.markdown(f"**Reporte:** `{al}`")
            st.dataframe(pd.read_excel(os.path.join(CARPETA_SALIDA, al)), use_container_width=True)
    else:
        st.success("Sin alertas de subida de precios pendientes.")
    
