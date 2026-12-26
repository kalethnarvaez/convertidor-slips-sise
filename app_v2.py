import io
import json
import os
import re
import unicodedata
import fitz  # PyMuPDF
import pandas as pd
import streamlit as st
from PIL import Image
from docx import Document
from docx.shared import Pt
from google import genai
from google.genai import types

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Suite SISE - Slips y Auditoría", layout="wide")

# --- FUNCIONES DE LIMPIEZA Y EXPORTACIÓN ---
def limpiar_texto_sise(texto: str) -> str:
    texto = re.sub(r"[•●▪▫◦‣*∙·]", "-", texto)
    texto = texto.replace("ñ", "n").replace("Ñ", "N")
    nfkd = unicodedata.normalize("NFKD", texto)
    sin_tildes = "".join([c for c in nfkd if not unicodedata.combining(c)])
    texto_limpio = sin_tildes.upper()
    texto_limpio = re.sub(r"[│┃┆┇┊┋┌┐└┘├┤┬┴┼═║╔╗╚╝╠╣╦╩╬]", " ", texto_limpio)
    lineas = [linea.rstrip() for linea in texto_limpio.splitlines()]
    return "\n".join(lineas)

def eliminar_encabezados_repetidos(resultados_lotes: list[str], min_apariciones: int = 3) -> list[str]:
    contador_lineas = {}
    for lote in resultados_lotes:
        lineas_unicas_lote = set()
        for linea in lote.splitlines():
            limpia = re.sub(r"\s+", " ", linea.strip())
            if 3 <= len(limpia) <= 65 and not re.search(r"\d{2,}", limpia):
                lineas_unicas_lote.add(limpia)
        for limpia in lineas_unicas_lote:
            contador_lineas[limpia] = contador_lineas.get(limpia, 0) + 1

    repetidas = {k for k, v in contador_lineas.items() if v >= min_apariciones}
    repetidas.add("SEGUROS DEL ESTADO")

    filtrados = []
    for lote in resultados_lotes:
        nuevas_lineas = []
        for linea in lote.splitlines():
            limpia = re.sub(r"\s+", " ", linea.strip())
            if limpia in repetidas:
                continue
            nuevas_lineas.append(linea)
        filtrados.append("\n".join(nuevas_lineas))
    return filtrados

def generar_docx(texto: str) -> io.BytesIO:
    doc = Document()
    style = doc.styles["Normal"]
    style.font.name = "Courier New"
    style.font.size = Pt(8)
    for linea in texto.splitlines():
        p = doc.add_paragraph(linea)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def pdf_a_imagenes(pdf_bytes: bytes, dpi: int = 150) -> list[Image.Image]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    imagenes = []
    zoom = dpi / 72
    matriz = fitz.Matrix(zoom, zoom)
    for pagina in doc:
        pix = pagina.get_pixmap(matrix=matriz, alpha=False)
        img = Image.open(io.BytesIO(pix.tobytes("png")))
        imagenes.append(img)
    doc.close()
    return imagenes

def procesar_lote_gemini(client, imagenes: list[Image.Image], max_ancho: int) -> str:
    prompt = f"""
Eres un experto en suscripción y emisión de pólizas de seguros en Colombia.
Extrae TODO el contenido visible de estas imágenes (correspondientes a páginas de un slip de cotización) en orden exacto de lectura.

REGLAS ESTRICTAS DE FORMATO:
1. TEXTO: Todo debe estar en MAYÚSCULAS, sin tildes (A, E, I, O, U) y reemplazando la Ñ por N.
2. SIN RESÚMENES: Transcribe absolutamente todo el texto, cláusulas, coberturas, deducibles, sublímites, notas y exclusiones. No omitas nada.
3. TABLAS (MUY IMPORTANTE): Si encuentras tablas (ya sea en texto o en imagen), consérvalas como texto plano alineado con ESPACIOS en fuente monoespaciada.
   - NO uses líneas verticales (|), NO uses guiones para bordes horizontales (---), NO uses formato Markdown.
   - Alinea cada columna con espacios en blanco para que mantenga la forma visual de tabla.
4. ANCHO MÁXIMO: Intenta mantener las líneas y tablas ajustadas a un ancho aproximado de {max_ancho} caracteres por línea para evitar que se desborden al pegarlas en el sistema de emisión.
5. NO agregues comentarios tuyos, saludos, ni explicaciones. Entrega únicamente el texto extraído.
6. OMITE MEMBRETES/LOGOS: No transcribas logos, marcas de agua ni encabezados repetidos como "SEGUROS DEL ESTADO" (ni pies de página repetitivos de numeración de hoja si no aportan al clausulado).
"""
    contenido = [prompt] + imagenes
    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=contenido,
        config=types.GenerateContentConfig(temperature=0.0),
    )
    return response.text or ""

# --- FUNCIONES DE AUDITORÍA ---
def extraer_texto_pdf(archivo_bytes: bytes, max_paginas: int = 40) -> str:
    doc = fitz.open(stream=archivo_bytes, filetype="pdf")
    partes = []
    for i, page in enumerate(doc):
        if i >= max_paginas:
            break
        txt = page.get_text("text").strip()
        if txt:
            partes.append(f"--- PAGINA {i+1} ---\n{txt}")
    doc.close()
    return "\n\n".join(partes)

def auditar_con_gemini(api_key: str, texto_slip: str, polizas_texto: dict[str, str], tolerancia_cop: int = 1000) -> dict:
    client = genai.Client(api_key=api_key)
    bloque_polizas = "\n\n".join(
        f"=== POLIZA: {nombre} ===\n{contenido}" for nombre, contenido in polizas_texto.items()
    )
    prompt = f"""
Eres un analista técnico de suscripción de seguros generales en Colombia (SISE).
Audita y compara el SLIP DE COTIZACION contra la(s) POLIZA(S) emitida(s).

Reglas críticas:
Reglas críticas:
1. Un solo slip puede originar varias pólizas (ej. Copropiedad + D&O, o Pyme + RCE/Manejo).
2. Para primas, SUMA las primas de todas las pólizas emitidas y compáralas con el total del slip.
   - Si la diferencia absoluta es <= {tolerancia_cop} COP -> VERDE.
   - Si la diferencia parece por IVA/redondeo/gastos o requiere revisión manual -> AMARILLO.
   - Si hay faltante real o descuadre claro -> ROJO.
3. NO agrupes ni consolides "Incendio Todo Riesgo", "Adicionales", "Anexos" o "Deducibles" en una sola fila:
   - Desglosa CADA amparo, sublímite y anexo por separado (ej. Edificio, Contenidos, Maquinaria, Equipo Eléctrico/Electrónico, Maquinaria, RCE, Manejo, D&O), indicando su valor asegurado si corresponde slip vs poliza.
   - Crea una fila independiente por CADA deducible de cada amparo del slip vs. póliza(s), el mas importante el de terremoto si esta al valor asegurable o perdida.
4. Valida también: NIT, razón social, tomador, asegurado, beneficiario, dirección del riesgo, primas y aclaraciones/cláusulas del slip en la póliza.
5. Responde ÚNICAMENTE en JSON válido con claves: resumen_ejecutivo, prima_slip_cop, prima_total_polizas_cop, diferencia_prima_cop, hallazgos (lista de dicts con categoria ["Identificación" | "Primas" | "Amparos" | "Valores Asegurados" | "Deducibles" | "Aclaraciones"], campo, estado [VERDE|AMARILLO|ROJO], valor_slip, valor_poliza, observacion).

=== SLIP DE COTIZACION ===
{texto_slip}

{bloque_polizas}
"""

    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.1,
        ),
    )

    return json.loads(response.text)

def generar_excel_auditoria(resultado: dict) -> bytes:
    df = pd.DataFrame(resultado.get("hallazgos", []))
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        resumen = pd.DataFrame([
            {"Métrica": "Resumen ejecutivo", "Valor": resultado.get("resumen_ejecutivo", "")},
            {"Métrica": "Prima Slip (COP)", "Valor": resultado.get("prima_slip_cop", "")},
            {"Métrica": "Prima Total Pólizas (COP)", "Valor": resultado.get("prima_total_polizas_cop", "")},
            {"Métrica": "Diferencia (COP)", "Valor": resultado.get("diferencia_prima_cop", "")},
        ])
        resumen.to_excel(writer, index=False, sheet_name="Resumen")
        df.to_excel(writer, index=False, sheet_name="Auditoria_Semaforo")
    return output.getvalue()

def estilo_semaforo(val):
    if val == "VERDE":
        return "background-color: #d4edda; color: #155724; font-weight: bold;"
    if val == "AMARILLO":
        return "background-color: #fff3cd; color: #856404; font-weight: bold;"
    if val == "ROJO":
        return "background-color: #f8d7da; color: #721c24; font-weight: bold;"
    return ""

# --- BARRA LATERAL ---
with st.sidebar:
    st.header("🧭 Navegación")
    modulo = st.radio(
        "Selecciona el módulo",
        ["Convertidor SISE", "Auditoría Slip vs. Póliza(s)"],
        index=0,
    )

    st.divider()
    st.header("⚙️ Configuración")
    api_key = (st.secrets.get("GEMINI_API_KEY", "") if hasattr(st, "secrets") else "") or os.getenv("GEMINI_API_KEY", "")
    if not api_key:
        st.error("No se encontró GEMINI_API_KEY en .streamlit/secrets.toml ni en el entorno.")
        st.stop()

    if modulo == "Convertidor SISE":
        lote_paginas = st.slider("Páginas por lote", 1, 5, 2)
        max_ancho = st.number_input("Ancho máx. de caracteres por línea", 60, 180, 100, step=5)
        dpi = st.select_slider("Calidad de lectura (DPI)", options=[120, 150, 200], value=150)

# --- MÓDULO 1: CONVERTIDOR SISE ---
if modulo == "Convertidor SISE":
    st.title("📄 Convertidor de Slips de Cotización a Texto Plano")
    st.markdown(
        "Convierte slips en PDF (incluso de 30+ páginas o con tablas en imagen) "
        "a texto en **MAYÚSCULAS, sin tildes, sin Ñ y con tablas alineadas por espacios**."
    )

    archivo_pdf = st.file_uploader("Sube el slip de cotización (PDF)", type=["pdf"])
    if archivo_pdf is not None and st.button("🚀 Procesar Slip", type="primary"):
        client = genai.Client(api_key=api_key)
        pdf_bytes = archivo_pdf.read()
        with st.spinner("Convirtiendo páginas del PDF a imagen..."):
            imagenes = pdf_a_imagenes(pdf_bytes, dpi=dpi)

        total_paginas = len(imagenes)
        st.info(f"Se detectaron **{total_paginas} páginas**. Procesando en lotes de {lote_paginas}...")
        barra = st.progress(0)
        estado = st.empty()
        resultados = []

        for i in range(0, total_paginas, lote_paginas):
            lote = imagenes[i : i + lote_paginas]
            fin = min(i + lote_paginas, total_paginas)
            estado.text(f"Leyendo páginas {i + 1} a {fin} de {total_paginas}...")
            try:
                texto_lote = procesar_lote_gemini(client, lote, max_ancho=max_ancho)
                resultados.append(limpiar_texto_sise(texto_lote))
            except Exception as e:
                resultados.append(f"\n[ERROR EN PAGINAS {i+1}-{fin}: {str(e)}]\n")
            barra.progress(fin / total_paginas)

        estado.text("✅ ¡Procesamiento completado!")
        resultados_filtrados = eliminar_encabezados_repetidos(resultados, min_apariciones=3)
        st.session_state["texto_final"] = "\n\n".join(resultados_filtrados)
        st.session_state["nombre_archivo"] = archivo_pdf.name.rsplit(".", 1)[0]

    if "texto_final" in st.session_state:
        texto_final = st.session_state["texto_final"]
        nombre_base = st.session_state.get("nombre_archivo", "slip_procesado")
        st.divider()
        col1, col2 = st.columns(2)
        with col1:
            st.download_button(
                "📥 Descargar en .TXT (Listo para SISE)",
                data=texto_final.encode("utf-8"),
                file_name=f"{nombre_base}_aclaraciones.txt",
                mime="text/plain",
                use_container_width=True,
            )
        with col2:
            docx_bytes = generar_docx(texto_final)
            st.download_button(
                "📄 Descargar en Word (.DOCX en Courier New)",
                data=docx_bytes,
                file_name=f"{nombre_base}_aclaraciones.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True,
            )
        st.subheader("Vista previa (puedes copiar desde el ícono de la esquina)")
        st.code(texto_final, language=None)

# --- MÓDULO 2: AUDITORÍA SLIP VS. PÓLIZA(S) ---
else:
    st.title("🚦 Auditoría Slip vs. Póliza(s)")
    st.caption("Sube 1 slip y hasta 4 pólizas emitidas (ej. Copropiedad + D&O o Pyme + RCE/Manejo).")

    col1, col2 = st.columns(2)
    with col1:
        slip_file = st.file_uploader("1. Slip de cotización (PDF)", type=["pdf"], accept_multiple_files=False)
    with col2:
        polizas_files = st.file_uploader("2. Póliza(s) emitida(s) (máximo 4 PDFs)", type=["pdf"], accept_multiple_files=True)

    tolerancia = st.number_input("Tolerancia en primas (COP)", min_value=0, value=1000, step=100)

    if polizas_files and len(polizas_files) > 4:
        st.error("Puedes cargar máximo 4 pólizas por auditoría.")
    elif st.button("Ejecutar auditoría", type="primary", disabled=not (slip_file and polizas_files)):
        with st.spinner("Extrayendo texto y comparando documentos con IA..."):
            texto_slip = extraer_texto_pdf(slip_file.read())
            polizas_texto = {f.name: extraer_texto_pdf(f.read()) for f in polizas_files}
            resultado = auditar_con_gemini(api_key, texto_slip, polizas_texto, int(tolerancia))

        st.session_state["auditoria_resultado"] = resultado

    if "auditoria_resultado" in st.session_state:
        resultado = st.session_state["auditoria_resultado"]
        st.subheader("Resumen")
        st.info(resultado.get("resumen_ejecutivo", ""))

        hallazgos = resultado.get("hallazgos", [])
        c1, c2, c3 = st.columns(3)
        c1.metric("🟢 Correctos", sum(1 for h in hallazgos if h.get("estado") == "VERDE"))
        c2.metric("🟡 Revisar", sum(1 for h in hallazgos if h.get("estado") == "AMARILLO"))
        c3.metric("🔴 Errores", sum(1 for h in hallazgos if h.get("estado") == "ROJO"))

        df = pd.DataFrame(hallazgos)
        if not df.empty:
            st.dataframe(df.style.map(estilo_semaforo, subset=["estado"]), use_container_width=True, hide_index=True)

        st.download_button(
            label="📊 Descargar reporte en Excel (.xlsx)",
            data=generar_excel_auditoria(resultado),
            file_name="auditoria_slip_polizas.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
