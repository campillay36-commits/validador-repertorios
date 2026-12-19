import io
import os
import re
import shutil
import time
import zipfile
import pandas as pd
import streamlit as st
import pymupdf
import pytesseract
from PIL import Image
import openpyxl
from openpyxl.styles import PatternFill, Font

if os.name == "nt":
    pytesseract.pytesseract.tesseract_cmd = r"C:\Program Files\Tesseract-OCR\tesseract.exe"
else:
    ruta_tess = shutil.which("tesseract")
    if ruta_tess:
        pytesseract.pytesseract.tesseract_cmd = ruta_tess

def extraer_repertorio_texto(texto):
    """Busca el número de repertorio tolerando errores comunes de escaneo/OCR."""
    patrones = [
        r"REP[E3]RT[O0]R[I1][O0]\s*N[^\d\n]{0,6}(\d{4,6}\s*-\s*\d{2,4})",
        r"PR[O0]T[O0]C[O0]L[I1]ZAD[O0]\s*N[^\d\n]{0,6}(\d{4,6}(?:\s*-\s*\d{2,4})?)",
        r"N[°ºo\*\.\s]{1,4}:\s*(\d{5}\s*-\s*\d{2,4})",
    ]
    for patron in patrones:
        match = re.search(patron, texto, re.IGNORECASE)
        if match:
            return re.sub(r"\s+", "", match.group(1))
    return None

def normalizar_repertorio(rep_str):
    """Separa número y año normalizado a 2 dígitos (ej: '72036 - 2026' -> ('72036', '26'))."""
    if not rep_str or "-" not in rep_str:
        return (rep_str, "")
    partes = rep_str.split("-")
    numero = partes[0].strip()
    anio = partes[1].strip()[-2:]
    return (numero, anio)

def procesar_un_pdf(nombre_archivo, pdf_bytes):
    try:
        doc = pymupdf.open(stream=pdf_bytes, filetype="pdf")

        # 1. Leer Hoja 1 (Texto nativo)
        texto_hoja1 = doc[0].get_text("text")
        match1 = re.search(r"Repertorio\s*Nro:\s*([\d\s-]+)", texto_hoja1, re.IGNORECASE)
        rep_hoja1 = re.sub(r"\s+", "", match1.group(1).strip(" .-")) if match1 else "No encontrado"

        # 2. Leer Hoja 2 (Híbrido: Texto nativo incrustado + OCR mejorado)
        if len(doc) > 1:
            pagina2 = doc[1]

            texto_nativo_p2 = pagina2.get_text("text")
            rep_hoja2 = extraer_repertorio_texto(texto_nativo_p2)

            if not rep_hoja2:
                rect = pagina2.rect
                zona_superior = pymupdf.Rect(0, 0, rect.width, rect.height * 0.40)

                pix = pagina2.get_pixmap(dpi=300, clip=zona_superior, colorspace=pymupdf.csGRAY)
                img = Image.open(io.BytesIO(pix.tobytes("png")))
                img = img.point(lambda p: 255 if p > 165 else 0)

                texto_ocr_p2 = pytesseract.image_to_string(img, lang="eng", config="--psm 6")
                rep_hoja2 = extraer_repertorio_texto(texto_ocr_p2)

            if not rep_hoja2:
                rep_hoja2 = "No encontrado"
        else:
            rep_hoja2 = "Sin página 2"

        doc.close()

        # 3. Validar coincidencias de número y año
        num1, anio1 = normalizar_repertorio(rep_hoja1)
        num2, anio2 = normalizar_repertorio(rep_hoja2)

        if "No encontrado" in (rep_hoja1, rep_hoja2) or "Sin página 2" in rep_hoja2:
            estado = "ERROR: Dato no encontrado"
            es_error = True
        elif num1 != num2:
            estado = "DIFERENCIA: Números distintos"
            es_error = True
        elif anio1 and anio2 and anio1 != anio2:
            estado = f"DIFERENCIA: Año distinto ({anio1} vs {anio2})"
            es_error = True
        else:
            estado = "OK"
            es_error = False

        return (nombre_archivo, rep_hoja1, rep_hoja2, estado, es_error)

    except Exception as e:
        return (nombre_archivo, "Error", str(e), "ERROR DE LECTURA", True)

st.set_page_config(page_title="Validador de Repertorios", page_icon="📑", layout="wide")

st.title("📑 Validador de Repertorios (Hoja 1 vs Hoja 2)")
st.write("Sube los PDFs (sueltos o en un archivo .ZIP) para comparar el Repertorio de la Hoja 1 contra el escaneo de la Hoja 2.")

archivos_subidos = st.file_uploader(
    "Seleccionar PDFs o un archivo .ZIP",
    type=["pdf", "zip"],
    accept_multiple_files=True,
)

if st.button("🔍 VALIDAR REPERTORIOS", type="primary", use_container_width=True):
    if not archivos_subidos:
        st.warning("⚠️ Por favor, sube al menos un archivo PDF o un archivo ZIP.")
        st.stop()

    inicio = time.time()
    lista_pdfs = []

    for item in archivos_subidos:
        if item.name.lower().endswith(".pdf"):
            lista_pdfs.append((item.name, item.read()))
        elif item.name.lower().endswith(".zip"):
            with zipfile.ZipFile(item, "r") as zf:
                for nombre_interno in zf.namelist():
                    if nombre_interno.lower().endswith(".pdf") and not nombre_interno.startswith("__MACOSX"):
                        nombre_base = os.path.basename(nombre_interno)
                        if nombre_base:
                            lista_pdfs.append((nombre_base, zf.read(nombre_interno)))

    if not lista_pdfs:
        st.warning("⚠️ No se encontraron archivos PDF válidos.")
        st.stop()

    resultados = []
    total = len(lista_pdfs)
    barra = st.progress(0, text="Iniciando lectura de PDFs...")

    for idx, (nombre_archivo, pdf_bytes) in enumerate(lista_pdfs):
        barra.progress((idx + 1) / total, text=f"Procesando ({idx + 1}/{total}): {nombre_archivo}")
        resultados.append(procesar_un_pdf(nombre_archivo, pdf_bytes))

    barra.empty()
    tiempo_total = round(time.time() - inicio, 2)

    conteo_ok = sum(1 for r in resultados if not r[4])
    conteo_err = sum(1 for r in resultados if r[4])

    col1, col2, col3 = st.columns(3)
    col1.success(f"✅ OK: **{conteo_ok}**")
    col2.error(f"❌ Con Error/Diferencia: **{conteo_err}**")
    col3.info(f"⏱️ Tiempo: **{tiempo_total} s**")

    # Mostrar tabla en pantalla
    filas_tabla = [(r[0], r[1], r[2], r[3]) for r in resultados]
    df = pd.DataFrame(filas_tabla, columns=["Archivo PDF", "Repertorio Hoja 1", "Repertorio Hoja 2", "Estado"])
    st.dataframe(df, use_container_width=True)

    # Crear archivo Excel (.xlsx)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Repertorios"

    fondo_rojo = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    texto_rojo = Font(color="9C0006", bold=True)
    fondo_verde = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    texto_verde = Font(color="006100")
    fondo_encabezado = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    texto_encabezado = Font(bold=True)

    encabezados = ["Archivo PDF", "Repertorio Hoja 1", "Repertorio Hoja 2", "Estado"]
    ws.append(encabezados)
    for col in range(1, 5):
        celda = ws.cell(row=1, column=col)
        celda.fill = fondo_encabezado
        celda.font = texto_encabezado

    for fila_idx, (archivo, rep1, rep2, estado, es_error) in enumerate(resultados, start=2):
        ws.append([archivo, rep1, rep2, estado])
        for col in range(1, 5):
            celda = ws.cell(row=fila_idx, column=col)
            if es_error:
                celda.fill = fondo_rojo
                celda.font = texto_rojo
            else:
                celda.fill = fondo_verde
                celda.font = texto_verde

    for col in ws.columns:
        max_len = max(len(str(celda.value or "")) for celda in col)
        letra_columna = col[0].column_letter
        ws.column_dimensions[letra_columna].width = max_len + 4

    excel_buffer = io.BytesIO()
    wb.save(excel_buffer)

    st.download_button(
        label="⬇️ DESCARGAR resultados_repertorios.xlsx",
        data=excel_buffer.getvalue(),
        file_name="resultados_repertorios.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )