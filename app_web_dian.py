import io
import re
import streamlit as st
import pdfplumber
import pandas as pd

st.set_page_config(
    page_title="Extractor Facturas DIAN a Excel",
    page_icon="📊",
    layout="wide"
)


def limpiar_numero_dian(valor_str):
    """Convierte cadenas numéricas formato DIAN (ej. '$ 1.123.200,00' o '19.00') a float/int."""
    if not valor_str:
        return 0.0
    limpio = str(valor_str).replace("$", "").replace("\n", "").strip()
    if not limpio or limpio == "-":
        return 0.0
    if "," in limpio and "." in limpio:
        limpio = limpio.replace(".", "").replace(",", ".")
    elif "," in limpio:
        limpio = limpio.replace(",", ".")
    try:
        num = float(limpio)
        return int(num) if num.is_integer() else round(num, 2)
    except ValueError:
        return 0.0


def limpiar_codigo_producto(cod_raw):
    """Une líneas y limpia espacios en códigos de producto partidos o largos."""
    if not cod_raw:
        return ""
    return re.sub(r"\s+", "", str(cod_raw)).strip()


def extraer_cabecera_dian(texto_p1):
    """Extrae metadatos generales de la factura electrónica DIAN desde la primera página."""
    datos = {
        "Numero_Factura": "",
        "Fecha_Emision": "",
        "Fecha_Vencimiento": "",
        "Emisor_Nombre": "",
        "Emisor_NIT": "",
        "Adquiriente_Nombre": "",
        "Adquiriente_NIT": "",
        "CUFE": ""
    }

    patrones = {
        "Numero_Factura": r"N[úu]mero de Factura:\s*([^\n]+)",
        "Fecha_Emision": r"Fecha de Emisi[óo]n:\s*(\d{2}/\d{2}/\d{4})",
        "Fecha_Vencimiento": r"Fecha de Vencimiento:\s*(\d{2}/\d{2}/\d{4})",
        "Emisor_Nombre": r"Raz[óo]n Social:\s*([^\n]+)",
        "Emisor_NIT": r"Nit del Emisor:\s*([^\n]+)",
        "Adquiriente_Nombre": r"Nombre o Raz[óo]n Social:\s*([^\n]+)",
        "Adquiriente_NIT": r"N[úu]mero Documento:\s*([^\n]+)",
        "CUFE": r"CUFE\s*:\s*\n?([a-fA-F0-9]{60,120})"
    }

    for clave, patron in patrones.items():
        m = re.search(patron, texto_p1)
        if m:
            datos[clave] = m.group(1).strip()

    return datos


def extraer_items_pagina_dian(pagina, cabecera):
    """Extrae filas de 'Detalles de Productos' tolerando códigos largos/partidos y saltos de línea."""
    filas_productos = []
    tablas = pagina.extract_tables() or []

    for tabla in tablas:
        for fila in tabla:
            if not fila or len(fila) < 6:
                continue

            celdas = [str(c).strip() if c is not None else "" for c in fila]
            nro_col = re.sub(r"\s+", "", celdas[0])

            if not re.fullmatch(r"\d{1,4}", nro_col):
                continue

            cod_limpio = limpiar_codigo_producto(celdas[1] if len(celdas) > 1 else "")
            if not re.fullmatch(r"[A-Za-z0-9\-]{4,25}", cod_limpio):
                continue

            desc_raw = celdas[2] if len(celdas) > 2 else ""
            descripcion = re.sub(r"\s+", " ", desc_raw.replace("\n", " ")).strip()

            tokens = [
                re.sub(r"\s+", " ", c).strip()
                for c in celdas[3:]
                if c and c.strip() not in ("$", "")
            ]

            um = tokens[0] if len(tokens) > 0 else ""
            cantidad = limpiar_numero_dian(tokens[1]) if len(tokens) > 1 else 0
            precio_unit = limpiar_numero_dian(tokens[2]) if len(tokens) > 2 else 0
            descuento = limpiar_numero_dian(tokens[3]) if len(tokens) > 3 else 0
            recargo = limpiar_numero_dian(tokens[4]) if len(tokens) > 4 else 0
            subtotal_linea = limpiar_numero_dian(tokens[-1]) if len(tokens) >= 6 else 0

            iva_valor = 0.0
            iva_pct = 0.0
            if len(tokens) >= 7:
                posible_pct = limpiar_numero_dian(tokens[-2])
                if posible_pct in (0, 5, 8, 19):
                    iva_pct = posible_pct
                    iva_valor = limpiar_numero_dian(tokens[-3]) if len(tokens) >= 8 else 0.0
                else:
                    iva_valor = limpiar_numero_dian(tokens[5]) if len(tokens) > 5 else 0.0
                    iva_pct = limpiar_numero_dian(tokens[6]) if len(tokens) > 6 else 0.0

            total_calculado = round((subtotal_linea - descuento) / cantidad, 4) if cantidad > 0 else 0.0

            filas_productos.append({
                "Numero_Factura": cabecera.get("Numero_Factura", ""),
                "Fecha_Emision": cabecera.get("Fecha_Emision", ""),
                "Emisor": cabecera.get("Emisor_Nombre", ""),
                "NIT_Emisor": cabecera.get("Emisor_NIT", ""),
                "Nro": int(nro_col),
                "Codigo_Producto": cod_limpio,
                "Descripcion": descripcion,
                "U_M": um,
                "Cantidad": cantidad,
                "Precio_Unitario": precio_unit,
                "Descuento_Detalle": descuento,
                "Recargo_Detalle": recargo,
                "IVA_Valor": iva_valor,
                "IVA_Porcentaje": iva_pct,
                "Subtotal_Linea": subtotal_linea,
                "Calculado": total_calculado,
            })

    return filas_productos


def procesar_pdf_dian(archivo_bytes):
    filas_productos = []
    cabecera = {}

    with pdfplumber.open(io.BytesIO(archivo_bytes)) as pdf:
        for idx, pagina in enumerate(pdf.pages):
            texto_pag = pagina.extract_text() or ""
            if idx == 0:
                cabecera = extraer_cabecera_dian(texto_pag)

            filas_productos.extend(extraer_items_pagina_dian(pagina, cabecera))

    return pd.DataFrame(filas_productos), cabecera


def generar_excel_bytes(df_items, df_resumen):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df_items.to_excel(writer, index=False, sheet_name="Items_Productos")
        df_resumen.to_excel(writer, index=False, sheet_name="Resumen_Facturas")

        for hoja in ["Items_Productos", "Resumen_Facturas"]:
            ws = writer.sheets[hoja]
            ws.freeze_panes = "A2"
            for col in ws.columns:
                max_len = max(len(str(cell.value or "")) for cell in col) + 3
                ws.column_dimensions[col[0].column_letter].width = min(max_len, 45)

    buffer.seek(0)
    return buffer


# --- ESTADO DE SESIÓN ---
if "df_final" not in st.session_state:
    st.session_state.df_final = None
if "df_resumen" not in st.session_state:
    st.session_state.df_resumen = None
if "sin_resultados" not in st.session_state:
    st.session_state.sin_resultados = False


# --- INTERFAZ WEB ---
st.title("📊 Extractor de Facturas Electrónicas DIAN a Excel")
st.markdown(
    "Sube uno o varios archivos PDF de **Representación Gráfica DIAN** para extraer "
    "automáticamente la tabla de productos y descargar el reporte en formato `.xlsx`."
)

archivos_subidos = st.file_uploader(
    "Arrastra aquí tus facturas PDF o haz clic para seleccionarlas",
    type=["pdf"],
    accept_multiple_files=True
)

if archivos_subidos:
    if st.button("🚀 Iniciar Extracción", type="primary"):
        dfs = []
        resumenes = []

        with st.spinner("Extrayendo tablas de los PDF..."):
            for archivo in archivos_subidos:
                df_pdf, cab = procesar_pdf_dian(archivo.getvalue())
                if not df_pdf.empty:
                    dfs.append(df_pdf)
                    cab["Archivo_PDF"] = archivo.name
                    cab["Total_Items"] = len(df_pdf)
                    cab["Suma_Unidades"] = df_pdf["Cantidad"].sum()
                    cab["Suma_Subtotal"] = df_pdf["Subtotal_Linea"].sum()
                    cab["Suma_Descuentos"] = df_pdf["Descuento_Detalle"].sum()
                    cab["Suma_IVA"] = df_pdf["IVA_Valor"].sum()
                    resumenes.append(cab)

        if dfs:
            st.session_state.df_final = pd.concat(dfs, ignore_index=True)
            st.session_state.df_resumen = pd.DataFrame(resumenes)
            st.session_state.sin_resultados = False
        else:
            st.session_state.df_final = None
            st.session_state.df_resumen = None
            st.session_state.sin_resultados = True
else:
    st.session_state.df_final = None
    st.session_state.df_resumen = None
    st.session_state.sin_resultados = False

if st.session_state.sin_resultados:
    st.warning("No se encontraron tablas con el formato de Representación Gráfica DIAN en los archivos subidos.")

if st.session_state.df_final is not None:
    df_final = st.session_state.df_final
    df_resumen = st.session_state.df_resumen

    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Facturas procesadas", len(df_resumen))
    col2.metric("Ítems extraídos", len(df_final))
    col3.metric("Total Unidades", f"{df_final['Cantidad'].sum():,.0f}")
    col4.metric("Subtotal Bruto", f"${df_final['Subtotal_Linea'].sum():,.0f}")

    excel_data = generar_excel_bytes(df_final, df_resumen)

    st.download_button(
        label="⬇️ Descargar Excel Completo (.xlsx)",
        data=excel_data,
        file_name="Facturas_DIAN_Extraidas.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )

    tab1, tab2 = st.tabs(["📦 Detalle de Productos", "🧾 Resumen de Facturas"])
    with tab1:
        st.dataframe(df_final, use_container_width=True, height=450)
    with tab2:
        st.dataframe(df_resumen, use_container_width=True)
