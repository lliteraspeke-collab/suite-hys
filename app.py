import streamlit as st
from google import genai
from google.genai import types
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from fpdf import FPDF
from PIL import Image
import pandas as pd
import json
import os
import io
import math
import time
from datetime import datetime

# Configuración general de la página
st.set_page_config(page_title="Suite HyS Argentina", page_icon="🦺", layout="wide")

# ==============================================================================
# GESTIÓN DE PERSISTENCIA LOCAL (PERFIL, LOGO E HISTORIAL)
# ==============================================================================
ARCHIVO_PERFIL = "perfil_hys.json"
ARCHIVO_HISTORIAL = "historial_hys.json"
ARCHIVO_LOGO = "logo_guardado.png"

def cargar_perfil():
    if os.path.exists(ARCHIVO_PERFIL):
        with open(ARCHIVO_PERFIL, "r", encoding="utf-8") as f:
            return json.load(f)
    return {
        "nombre": "Téc. Nicolás Lliteras",
        "matricula": "",
        "consultora": "Servicio Externo de Higiene y Seguridad",
        "contacto": "",
        "api_key": ""
    }

def guardar_perfil(datos_perfil):
    with open(ARCHIVO_PERFIL, "w", encoding="utf-8") as f:
        json.dump(datos_perfil, f, ensure_ascii=False, indent=4)

def cargar_historial():
    if os.path.exists(ARCHIVO_HISTORIAL):
        with open(ARCHIVO_HISTORIAL, "r", encoding="utf-8") as f:
            return json.load(f)
    return []

def registrar_trabajo(tipo_doc, empresa_nombre, sector_nombre, cant_desvios=0, riesgos_altos=0):
    historial = cargar_historial()
    nuevo_registro = {
        "fecha_registro": datetime.now().strftime("%Y-%m-%d %H:%M"),
        "tipo": tipo_doc,
        "empresa": empresa_nombre if empresa_nombre else "Sin especificar",
        "sector": sector_nombre if sector_nombre else "General",
        "desvios": cant_desvios,
        "riesgos_altos": riesgos_altos
    }
    historial.insert(0, nuevo_registro)
    with open(ARCHIVO_HISTORIAL, "w", encoding="utf-8") as f:
        json.dump(historial, f, ensure_ascii=False, indent=4)

perfil_actual = cargar_perfil()

# ==============================================================================
# ESTILO VISUAL PARA LA BARRA LATERAL
# ==============================================================================
st.markdown("""
    <style>
    [data-testid="stSidebar"] {
        font-size: 16px;
    }
    [data-testid="stSidebar"] .stButton button {
        display: flex !important;
        justify-content: flex-start !important;
        align-items: center !important;
        text-align: left !important;
        padding: 11px 14px !important;
        border-radius: 8px !important;
        margin-bottom: 4px !important;
    }
    [data-testid="stSidebar"] .stButton button div,
    [data-testid="stSidebar"] .stButton button p {
        text-align: left !important;
        width: 100% !important;
        font-size: 15px !important;
        font-weight: 500 !important;
        margin: 0 !important;
    }
    </style>
""", unsafe_allow_html=True)

MOD_RELEVAMIENTO = "📄 1. Relevamiento + Excel"
MOD_CAPACITACION = "🎓 2. Capacitación y Charlas"
MOD_ATS = "⚠️ 3. Análisis de Trabajo (ATS)"
MOD_CARGA_FUEGO = "🔥 4. Carga de Fuego (Anexo VII)"
MOD_EPP = "🦺 5. Entrega de EPP (Res. 299/11)"
MOD_PERFIL = "👤 Mi Perfil y Registro Histórico"

if "modulo_activo" not in st.session_state:
    st.session_state["modulo_activo"] = MOD_RELEVAMIENTO

# ==============================================================================
# BARRA LATERAL: NAVEGACIÓN Y ESTADO DE CONFIGURACIÓN
# ==============================================================================
with st.sidebar:
    st.title("🦺 Suite HyS")
    st.markdown(f"**👤 {perfil_actual.get('nombre', 'Profesional')}**")
    if perfil_actual.get("matricula"):
        st.caption(f"🪪 {perfil_actual.get('matricula')}")
    
    tipo_perfil = "primary" if st.session_state["modulo_activo"] == MOD_PERFIL else "secondary"
    if st.button(MOD_PERFIL, key="nav_perfil", type=tipo_perfil, use_container_width=True):
        st.session_state["modulo_activo"] = MOD_PERFIL
        st.rerun()
        
    st.divider()
    st.subheader("🧭 Módulos Técnicos")
    
    for mod in [MOD_RELEVAMIENTO, MOD_CAPACITACION, MOD_ATS, MOD_CARGA_FUEGO, MOD_EPP]:
        tipo_boton = "primary" if st.session_state["modulo_activo"] == mod else "secondary"
        if st.button(mod, key=f"nav_{mod}", type=tipo_boton, use_container_width=True):
            st.session_state["modulo_activo"] = mod
            st.rerun()
            
    modulo_activo = st.session_state["modulo_activo"]
    
    st.divider()
    st.subheader("⚙️ Estado del Sistema")
    clave_nube = ""
    try:
        clave_nube = st.secrets.get("GEMINI_API_KEY", "")
    except Exception:
        clave_nube = ""

    api_key_guardada = clave_nube if clave_nube else perfil_actual.get("api_key", "")

    if clave_nube:
        api_key = clave_nube
        st.success("🟢 Motor IA conectado")
    else:
        api_key_input = st.text_input(
            "Gemini API Key:",
            value=api_key_guardada,
            type="password",
            help="Podés guardarla permanentemente desde 'Mi Perfil'."
        )
        api_key = api_key_input if api_key_input else api_key_guardada
    
    if os.path.exists(ARCHIVO_LOGO):
        st.image(ARCHIVO_LOGO, caption="Logo guardado activo", width=130)
    else:
        st.caption("🏢 Sin logo cargado (subilo en Mi Perfil).")

# ==============================================================================
# ENCABEZADO Y DATOS GENERALES DE LA EMPRESA
# ==============================================================================
st.title("🦺 Suite de Gestión Técnica - Higiene y Seguridad")
st.info(
    "⚖️ **Nota de Criterio Profesional:** Esta herramienta funciona exclusivamente como un **copiloto administrativo** para agilizar la redacción, el cálculo y el formato documental. **No reemplaza el criterio técnico, la inspección presencial ni la responsabilidad legal del profesional matriculado**, quien debe revisar, validar y firmar toda documentación antes de su entrega formal."
)

RUBROS_OPCIONES = [
    "Industria / Comercio / Servicios (Decreto 351/79)",
    "Construcción / Obra Civil (Decreto 911/96)",
    "Actividad Agraria / Rural (Decreto 617/97)"
]

if modulo_activo != MOD_PERFIL:
    with st.expander("📋 Datos Generales de la Empresa / Establecimiento (Precargados desde tu Perfil)", expanded=True):
        col_g1, col_g2, col_g3 = st.columns(3)
        with col_g1:
            empresa = st.text_input("Empresa / Razón Social", placeholder="Ej: Metalúrgica Pampeana S.A.")
            cuit = st.text_input("CUIT / Dirección (Opcional)", placeholder="Ej: 30-71548920-6 - Parque Industrial")
        with col_g2:
            sector = st.text_input("Sector / Frente de Obra", placeholder="Ej: Nave de Soldadura, Corte y Mecanizado")
            rubro = st.selectbox("Marco Normativo Aplicable:", RUBROS_OPCIONES)
        with col_g3:
            fecha = st.date_input("Fecha de actuación")
            profesional = st.text_input("Profesional actuante", value=perfil_actual.get("nombre", ""))
            matricula = st.text_input("N° de Matrícula (Opcional)", value=perfil_actual.get("matricula", ""))
    st.divider()

# ==============================================================================
# CONSULTA SEGURA A GEMINI (CON REINTENTO AUTOMÁTICO ANTE ERROR 503)
# ==============================================================================
def consultar_gemini_seguro(client, contenidos, config_json=None):
    modelos = ["gemini-3.5-flash-lite", "gemini-3.5-flash"]
    ultimo_error = None
    for modelo in modelos:
        for _ in range(2):
            try:
                if config_json:
                    return client.models.generate_content(model=modelo, contents=contenidos, config=config_json)
                return client.models.generate_content(model=modelo, contents=contenidos)
            except Exception as e:
                ultimo_error = e
                if "503" in str(e) or "UNAVAILABLE" in str(e) or "429" in str(e):
                    time.sleep(2)
                    continue
                raise e
    raise ultimo_error

# ==============================================================================
# FUNCIONES AUXILIARES DE FORMATO PARA WORD Y PDF
# ==============================================================================
def limpiar_txt_pdf(texto):
    """Convierte caracteres Unicode conflictivos a Latin-1 compatible con FPDF estándar."""
    if not texto:
        return ""
    reemplazos = {
        "“": '"', "”": '"', "‘": "'", "’": "'",
        "–": "-", "—": "-", "•": "-", "…": "...",
        "°": " grados ", "²": "2", "³": "3", "€": "EUR"
    }
    res = str(texto)
    for k, v in reemplazos.items():
        res = res.replace(k, v)
    return res.encode("latin-1", "replace").decode("latin-1")

class ReportePDF(FPDF):
    def __init__(self, subtitulo_doc):
        super().__init__()
        self.subtitulo_doc = limpiar_txt_pdf(subtitulo_doc)
        self.consultora = limpiar_txt_pdf(perfil_actual.get("consultora", "SERVICIO DE HIGIENE Y SEGURIDAD").upper())

    def header(self):
        if os.path.exists(ARCHIVO_LOGO):
            self.image(ARCHIVO_LOGO, x=10, y=8, w=28)
        self.set_font("Helvetica", "B", 8)
        self.set_text_color(110, 110, 110)
        self.cell(0, 6, f"{self.consultora} | {self.subtitulo_doc}", align="R", new_x="LMARGIN", new_y="NEXT")
        self.ln(10)

    def footer(self):
        self.set_y(-15)
        self.set_font("Helvetica", "I", 7.5)
        self.set_text_color(130, 130, 130)
        self.cell(0, 10, limpiar_txt_pdf(f"Documento emitido para validación y firma profesional - Página {self.page_no()}"), align="C")

    def titulo_principal(self, texto):
        self.set_x(10)
        self.set_font("Helvetica", "B", 14)
        self.set_text_color(27, 54, 93)
        self.cell(0, 10, limpiar_txt_pdf(texto), align="C", new_x="LMARGIN", new_y="NEXT")
        self.ln(2)

    def subtitulo_seccion(self, texto):
        self.ln(3)
        self.set_x(10)
        self.set_font("Helvetica", "B", 11)
        self.set_text_color(27, 54, 93)
        self.cell(0, 8, limpiar_txt_pdf(texto), new_x="LMARGIN", new_y="NEXT")
        self.set_draw_color(27, 54, 93)
        self.line(10, self.get_y(), 200, self.get_y())
        self.ln(2)

    def ficha_datos(self, filas):
        self.set_font("Helvetica", "", 9)
        for etiq, val in filas:
            self.set_x(10)
            self.set_fill_color(240, 244, 248)
            self.set_text_color(0, 0, 0)
            self.set_font("Helvetica", "B", 9)
            self.cell(52, 7, limpiar_txt_pdf(etiq), border=1, fill=True)
            self.set_font("Helvetica", "", 9)
            self.cell(138, 7, limpiar_txt_pdf(val), border=1, new_x="LMARGIN", new_y="NEXT")
        self.ln(3)

    def bloque_doble_firma(self, prof, mat, etiq_izq="Firma Responsable Empresa", sub_izq="Constancia de recepción"):
        if self.get_y() > 245:
            self.add_page()
        self.ln(14)
        self.set_x(10)
        self.set_font("Helvetica", "", 9)
        self.set_text_color(0, 0, 0)
        self.cell(95, 5, "____________________________________", align="C")
        self.cell(95, 5, "____________________________________", align="C", new_x="LMARGIN", new_y="NEXT")
        
        self.set_x(10)
        self.set_font("Helvetica", "B", 9)
        self.cell(95, 5, limpiar_txt_pdf(etiq_izq), align="C")
        self.cell(95, 5, limpiar_txt_pdf(prof), align="C", new_x="LMARGIN", new_y="NEXT")
        
        self.set_x(10)
        self.set_font("Helvetica", "", 8)
        mat_str = mat if mat else "Servicio de Higiene y Seguridad"
        self.cell(95, 4, limpiar_txt_pdf(sub_izq), align="C")
        self.cell(95, 4, limpiar_txt_pdf(mat_str), align="C", new_x="LMARGIN", new_y="NEXT")

def colorear_celda(celda, color_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_hex}"/>')
    celda._tc.get_or_add_tcPr().append(shading)

def quitar_bordes_tabla(tabla):
    tblPr = tabla._tbl.tblPr
    borders = parse_xml(f'''
        <w:tblBorders {nsdecls("w")}>
            <w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>
            <w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>
        </w:tblBorders>
    ''')
    tblPr.append(borders)

def agregar_encabezado_con_logo(doc, subtitulo_doc):
    section = doc.sections[0]
    header = section.header
    p_header = header.paragraphs[0]
    nombre_consultora = perfil_actual.get("consultora", "SERVICIO DE HIGIENE Y SEGURIDAD").upper()
    p_header.text = f"{nombre_consultora}  |  {subtitulo_doc}"
    p_header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_header.runs[0].font.size = Pt(8)
    p_header.runs[0].font.color.rgb = RGBColor(110, 110, 110)

    if os.path.exists(ARCHIVO_LOGO):
        p_logo = doc.add_paragraph()
        p_logo.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_logo.add_run().add_picture(ARCHIVO_LOGO, width=Inches(1.4))

def agregar_doble_firma(doc, prof, mat, etiqueta_izq="Firma y Aclaración Responsable Empresa", sub_izq="Constancia de recepción y notificación"):
    doc.add_paragraph("\n")
    tabla_firmas = doc.add_table(rows=1, cols=2)
    quitar_bordes_tabla(tabla_firmas)
    
    celda_izq = tabla_firmas.rows[0].cells[0]
    p_izq = celda_izq.paragraphs[0]
    p_izq.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_izq.add_run("____________________________________\n")
    r_emp = p_izq.add_run(f"{etiqueta_izq}\n")
    r_emp.bold = True
    r_emp.font.size = Pt(9)
    r_rec = p_izq.add_run(sub_izq)
    r_rec.font.size = Pt(8.5)

    celda_der = tabla_firmas.rows[0].cells[1]
    p_der = celda_der.paragraphs[0]
    p_der.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_der.add_run("____________________________________\n")
    r_prof = p_der.add_run(f"{prof}\n")
    r_prof.bold = True
    r_prof.font.size = Pt(9)
    if mat:
        r_mat = p_der.add_run(f"{mat}\n")
        r_mat.font.size = Pt(8.5)
    r_serv = p_der.add_run(perfil_actual.get("consultora", "Servicio de Higiene y Seguridad"))
    r_serv.font.size = Pt(8.5)

    p_nota = doc.add_paragraph("\nDocumento técnico emitido para su validación y firma por profesional habilitado.")
    p_nota.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_nota.runs[0].font.size = Pt(7.5)
    p_nota.runs[0].font.color.rgb = RGBColor(130, 130, 130)

# ==============================================================================
# VISTA 1: INFORME DE RELEVAMIENTO + EXCEL + PDF
# ==============================================================================
if modulo_activo == MOD_RELEVAMIENTO:
    st.subheader("📄 Informe Técnico de Relevamiento + Matriz Excel + PDF")
    
    col_in1, col_in2 = st.columns([2, 1])
    with col_in1:
        observaciones = st.text_area(
            "Notas escritas del relevamiento (desvíos, condiciones inseguras, falta de EPP):",
            height=130,
            placeholder="Ej: Amoladora angular de 7\" sin guarda protectora. Tablero seccional de soldadoras sin tapa contratapa ni disyuntor diferencial."
        )
    with col_in2:
        st.markdown("**🎙️ Dictado por Voz (Opcional):**")
        audio_relevamiento = st.audio_input("Grabá tus observaciones de campo:")
        if audio_relevamiento:
            st.caption("✅ Audio capturado.")

    fotos_subidas = st.file_uploader(
        "📸 Adjuntar fotos del relevamiento (Opcional - La IA también las analizará):",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True
    )

    if fotos_subidas:
        cols_f = st.columns(min(len(fotos_subidas), 4))
        for idx, foto in enumerate(fotos_subidas):
            with cols_f[idx % 4]:
                st.image(foto, caption=f"Foto {idx + 1}", use_container_width=True)

    def generar_word_relevamiento(datos_json, lista_fotos):
        doc = Document()
        agregar_encabezado_con_logo(doc, "INFORME DE RELEVAMIENTO TÉCNICO")
        
        titulo = doc.add_heading('INFORME TÉCNICO DE HIGIENE Y SEGURIDAD', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        
        tabla_info = doc.add_table(rows=4, cols=2)
        tabla_info.style = 'Table Grid'
        mat_txt = f" - {matricula}" if matricula else ""
        cuit_txt = cuit if cuit else "No especificado"
        
        filas_info = [
            ("Empresa / Razón Social:", empresa),
            ("CUIT / Ubicación:", cuit_txt),
            ("Sector / Marco Legal:", f"{sector}  |  {rubro}"),
            ("Fecha y Profesional:", f"{fecha}  |  {profesional}{mat_txt}")
        ]
        for idx, (etiq, val) in enumerate(filas_info):
            celdas = tabla_info.rows[idx].cells
            colorear_celda(celdas[0], "F0F4F8")
            celdas[0].width = Inches(2.0)
            celdas[1].width = Inches(4.5)
            r0 = celdas[0].paragraphs[0].add_run(etiq)
            r0.bold = True
            r0.font.size = Pt(9.5)
            r1 = celdas[1].paragraphs[0].add_run(val)
            r1.font.size = Pt(9.5)

        doc.add_heading('1. OBJETO DE LA VISITA', level=1)
        p_obj = doc.add_paragraph(datos_json.get("objeto_visita", ""))
        p_obj.runs[0].font.size = Pt(10)

        doc.add_heading('2. RELEVAMIENTO DE DESVÍOS Y PLAN DE ACCIÓN', level=1)
        desvios = datos_json.get("desvios", [])
        tabla = doc.add_table(rows=1, cols=5)
        tabla.style = 'Table Grid'
        
        encabezados = ['Desvío Detectado', 'Marco Legal', 'Riesgo', 'Acción Correctiva', 'Plazo']
        anchos = [Inches(1.8), Inches(1.2), Inches(0.7), Inches(2.0), Inches(0.8)]
        celdas_header = tabla.rows[0].cells
        for i, texto in enumerate(encabezados):
            celdas_header[i].width = anchos[i]
            colorear_celda(celdas_header[i], "1B365D")
            p = celdas_header[i].paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(texto)
            run.bold = True
            run.font.size = Pt(9)
            run.font.color.rgb = RGBColor(255, 255, 255)

        for item in desvios:
            row_cells = tabla.add_row().cells
            valores = [
                item.get("desvio", ""),
                item.get("marco_legal", ""),
                item.get("nivel_riesgo", ""),
                item.get("accion_correctiva", ""),
                item.get("plazo", "")
            ]
            for i, val in enumerate(valores):
                row_cells[i].width = anchos[i]
                p = row_cells[i].paragraphs[0]
                if i in (2, 4):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                run = p.add_run(str(val))
                run.font.size = Pt(8.5)
                if i == 2 and "alto" in str(val).lower():
                    run.bold = True
                    run.font.color.rgb = RGBColor(180, 0, 0)

        num_conc = 3
        if lista_fotos:
            doc.add_heading('3. REGISTRO FOTOGRÁFICO DE CAMPO', level=1)
            epigrafes = datos_json.get("epigrafes_fotos", [])
            for idx, archivo_foto in enumerate(lista_fotos):
                archivo_foto.seek(0)
                img_pil = Image.open(archivo_foto)
                if img_pil.mode in ("RGBA", "P"):
                    img_pil = img_pil.convert("RGB")
                img_buffer = io.BytesIO()
                img_pil.save(img_buffer, format="JPEG", quality=85)
                img_buffer.seek(0)
                
                p_img = doc.add_paragraph()
                p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_img.add_run().add_picture(img_buffer, width=Inches(4.2))
                
                texto_ep = epigrafes[idx] if idx < len(epigrafes) else f"Registro N° {idx + 1} - {sector}"
                p_cap = doc.add_paragraph(f"Figura {idx + 1}: {texto_ep}")
                p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
                p_cap.runs[0].italic = True
                p_cap.runs[0].font.size = Pt(9)
            num_conc = 4

        doc.add_heading(f'{num_conc}. CONCLUSIÓN Y CONSTANCIA DE NOTIFICACIÓN', level=1)
        p_conc = doc.add_paragraph(datos_json.get("conclusion", ""))
        p_conc.runs[0].font.size = Pt(10)

        agregar_doble_firma(doc, profesional, matricula)

        buffer = io.BytesIO()
        doc.save(buffer)
        buffer.seek(0)
        return buffer

    def generar_pdf_relevamiento(datos_json, lista_fotos):
        pdf = ReportePDF("INFORME DE RELEVAMIENTO TÉCNICO")
        pdf.add_page()
        pdf.titulo_principal("INFORME TÉCNICO DE HIGIENE Y SEGURIDAD")
        
        mat_txt = f" - {matricula}" if matricula else ""
        cuit_txt = cuit if cuit else "No especificado"
        pdf.ficha_datos([
            ("Empresa / Razón Social:", empresa),
            ("CUIT / Ubicación:", cuit_txt),
            ("Sector / Marco Legal:", f"{sector} | {rubro}"),
            ("Fecha y Profesional:", f"{fecha} | {profesional}{mat_txt}")
        ])

        pdf.subtitulo_seccion("1. OBJETO DE LA VISITA")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.set_text_color(0, 0, 0)
        pdf.multi_cell(0, 5, limpiar_txt_pdf(datos_json.get("objeto_visita", "")), new_x="LMARGIN", new_y="NEXT")

        pdf.subtitulo_seccion("2. RELEVAMIENTO DE DESVÍOS Y PLAN DE ACCIÓN")
        desvios = datos_json.get("desvios", [])
        with pdf.table(
            col_widths=(52, 34, 20, 60, 24),
            text_align=("L", "L", "C", "L", "C"),
            line_height=5
        ) as tabla:
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.set_fill_color(27, 54, 93)
            pdf.set_text_color(255, 255, 255)
            row_h = tabla.row()
            for col_name in ["Desvío Detectado", "Marco Legal", "Riesgo", "Acción Correctiva", "Plazo"]:
                row_h.cell(limpiar_txt_pdf(col_name))

            pdf.set_font("Helvetica", "", 8)
            pdf.set_text_color(0, 0, 0)
            for item in desvios:
                r = tabla.row()
                r.cell(limpiar_txt_pdf(item.get("desvio", "")))
                r.cell(limpiar_txt_pdf(item.get("marco_legal", "")))
                r.cell(limpiar_txt_pdf(item.get("nivel_riesgo", "")))
                r.cell(limpiar_txt_pdf(item.get("accion_correctiva", "")))
                r.cell(limpiar_txt_pdf(item.get("plazo", "")))

        num_conc = 3
        if lista_fotos:
            pdf.subtitulo_seccion("3. REGISTRO FOTOGRÁFICO DE CAMPO")
            epigrafes = datos_json.get("epigrafes_fotos", [])
            for idx, archivo_foto in enumerate(lista_fotos):
                if pdf.get_y() > 195:
                    pdf.add_page()
                archivo_foto.seek(0)
                img_pil = Image.open(archivo_foto)
                if img_pil.mode in ("RGBA", "P"):
                    img_pil = img_pil.convert("RGB")
                img_buf = io.BytesIO()
                img_pil.save(img_buf, format="JPEG", quality=80)
                img_buf.seek(0)
                
                pdf.image(img_buf, x=55, w=100)
                pdf.ln(2)
                texto_ep = epigrafes[idx] if idx < len(epigrafes) else f"Registro N° {idx + 1} - {sector}"
                pdf.set_x(10)
                pdf.set_font("Helvetica", "I", 8.5)
                pdf.cell(0, 5, limpiar_txt_pdf(f"Figura {idx + 1}: {texto_ep}"), align="C", new_x="LMARGIN", new_y="NEXT")
                pdf.ln(4)
            num_conc = 4

        pdf.subtitulo_seccion(f"{num_conc}. CONCLUSIÓN Y CONSTANCIA DE NOTIFICACIÓN")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.multi_cell(0, 5, limpiar_txt_pdf(datos_json.get("conclusion", "")), new_x="LMARGIN", new_y="NEXT")
        pdf.bloque_doble_firma(profesional, matricula)

        return bytes(pdf.output())

    def generar_excel_seguimiento(desvios_lista):
        filas_excel = []
        for idx, d in enumerate(desvios_lista, start=1):
            filas_excel.append({
                "N°": idx,
                "Fecha Relevamiento": str(fecha),
                "Sector": sector,
                "Desvío Detectado": d.get("desvio", ""),
                "Normativa Aplicable": d.get("marco_legal", ""),
                "Nivel de Riesgo": d.get("nivel_riesgo", ""),
                "Acción Correctiva Requerida": d.get("accion_correctiva", ""),
                "Plazo Sugerido": d.get("plazo", ""),
                "Estado Actual": "Pendiente",
                "Responsable Empresa": "",
                "% Avance": "0%",
                "Observaciones de Seguimiento": ""
            })
        df = pd.DataFrame(filas_excel)
        buffer_xl = io.BytesIO()
        with pd.ExcelWriter(buffer_xl, engine='openpyxl') as writer:
            df.to_excel(writer, index=False, sheet_name='Matriz_Seguimiento')
        buffer_xl.seek(0)
        return buffer_xl

    if st.button("🚀 Generar Informe Word + PDF + Matriz Excel", type="primary"):
        if not api_key:
            st.error("⚠️ Ingresá tu API Key en la barra lateral o guardala en Mi Perfil.")
        elif not empresa or (not observaciones and not fotos_subidas and not audio_relevamiento):
            st.warning("⚠️ Completá el nombre de la empresa y cargá notas escritas, audio o fotos.")
        else:
            with st.spinner("Procesando texto, audio, imágenes y normativa argentina..."):
                try:
                    client = genai.Client(api_key=api_key)
                    prompt = f"""
                    Actuá como especialista senior en Higiene y Seguridad en Argentina. Rubro: {rubro}.
                    Citá exclusivamente normativa argentina vigente aplicable al rubro (Ley 19.587, Dec. 351/79, Dec. 911/96, Dec. 617/97, Res. SRT).
                    Analizá todas las fuentes adjuntas: notas escritas, nota de voz/audio grabado (si hay) y fotografías adjuntas (si hay). Integrá todos los desvíos mencionados o visibles en una única tabla consolidada.
                    Empresa: {empresa} | Sector: {sector}
                    Notas escritas: {observaciones if observaciones else "Ver audio y/o fotos adjuntas."}
                    Cantidad de fotos: {len(fotos_subidas) if fotos_subidas else 0}
                    
                    Devolvé ÚNICAMENTE JSON válido con esta estructura:
                    {{
                        "objeto_visita": "Párrafo formal describiendo el objeto de la visita técnica.",
                        "desvios": [
                            {{
                                "desvio": "Descripción técnica del desvío.",
                                "marco_legal": "Artículo exacto de la normativa argentina.",
                                "nivel_riesgo": "Alto / Medio / Bajo",
                                "accion_correctiva": "Medida correctiva concreta.",
                                "plazo": "Inmediato (24 hs) / 7 días / 15 días / 30 días"
                            }}
                        ],
                        "epigrafes_fotos": ["Epígrafe técnico para cada foto en orden."],
                        "conclusion": "Párrafo de cierre y notificación."
                    }}
                    """
                    contenidos = [prompt]
                    if audio_relevamiento:
                        audio_bytes = audio_relevamiento.read()
                        contenidos.append(
                            types.Part.from_bytes(
                                data=audio_bytes,
                                mime_type=audio_relevamiento.type or "audio/wav"
                            )
                        )
                    if fotos_subidas:
                        for f in fotos_subidas:
                            contenidos.append(Image.open(f))
                            
                    res = consultar_gemini_seguro(
                        client,
                        contenidos,
                        types.GenerateContentConfig(response_mime_type="application/json")
                    )
                    datos = json.loads(res.text)
                    
                    desvios_detectados = datos.get("desvios", [])
                    cant_altos = sum(1 for d in desvios_detectados if "alto" in str(d.get("nivel_riesgo", "")).lower())
                    registrar_trabajo("Informe de Relevamiento", empresa, sector, len(desvios_detectados), cant_altos)
                    
                    st.session_state["rel_base"] = f"{empresa.replace(' ', '_')}_{fecha}"
                    st.session_state["rel_word"] = generar_word_relevamiento(datos, fotos_subidas)
                    st.session_state["rel_pdf"] = generar_pdf_relevamiento(datos, fotos_subidas)
                    st.session_state["rel_excel"] = generar_excel_seguimiento(desvios_detectados)
                    st.session_state["ultimo_relevamiento"] = datos
                    
                except Exception as e:
                    st.error(f"Error al generar: {e}")

    if "ultimo_relevamiento" in st.session_state and "rel_word" in st.session_state:
        datos_guardados = st.session_state["ultimo_relevamiento"]
        base_rel = st.session_state.get("rel_base", f"Informe_{fecha}")
        st.success("✅ Documentación lista para descargar y registrada en tu historial")
        st.table(datos_guardados.get("desvios", []))
        
        col_dl1, col_dl2, col_dl3 = st.columns(3)
        with col_dl1:
            st.download_button(
                label="📥 Descargar Word (.docx)",
                data=st.session_state["rel_word"],
                file_name=f"Informe_HyS_{base_rel}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with col_dl2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=st.session_state["rel_pdf"],
                file_name=f"Informe_HyS_{base_rel}.pdf",
                mime="application/pdf",
                use_container_width=True
            )
        with col_dl3:
            st.download_button(
                label="📊 Descargar Excel (.xlsx)",
                data=st.session_state["rel_excel"],
                file_name=f"Seguimiento_HyS_{base_rel}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

# ==============================================================================
# VISTA 2: CHARLA DE 5 MINUTOS Y CAPACITACIÓN
# ==============================================================================
elif modulo_activo == MOD_CAPACITACION:
    st.subheader("🎓 Charla de 5 Minutos y Constancia de Capacitación")
    st.markdown("Generá el guion técnico y la **Constancia de Asistencia** (Dec. 351/79 Arts. 208-210 / Dec. 911/96).")
    
    tema_cap = st.text_input(
        "Tema de la capacitación (o dejalo vacío si ya generaste un informe en el Módulo 1 para armarla sobre esos desvíos):",
        placeholder="Ej: Uso seguro de amoladora angular, protección contra humos de soldadura y riesgo eléctrico"
    )
    duracion_cap = st.selectbox(
        "Duración estimada:",
        ["5 minutos (Charla diaria / pre-turno)", "10 minutos", "15 minutos (Charla operativa)", "30 minutos", "1 hora"]
    )
    filas_asistentes = st.slider("Cantidad de renglones en la planilla de firmas:", 5, 25, 10)

    def generar_word_capacitacion(datos_cap):
        doc = Document()
        agregar_encabezado_con_logo(doc, "CONSTANCIA DE CAPACITACIÓN EN HYS")
        
        titulo = doc.add_heading('CONSTANCIA DE CAPACITACIÓN Y CHARLA PREVENTIVA', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        tabla_info = doc.add_table(rows=4, cols=2)
        tabla_info.style = 'Table Grid'
        filas_info = [
            ("Empresa / Razón Social:", empresa if empresa else "________________________"),
            ("Sector / Área:", sector if sector else "________________________"),
            ("Tema Dictado:", datos_cap.get("titulo_capacitacion", tema_cap)),
            ("Fecha y Duración:", f"{fecha}  |  Duración: {duracion_cap}")
        ]
        for idx, (etiq, val) in enumerate(filas_info):
            celdas = tabla_info.rows[idx].cells
            colorear_celda(celdas[0], "F0F4F8")
            celdas[0].width = Inches(2.0)
            celdas[1].width = Inches(4.5)
            r0 = celdas[0].paragraphs[0].add_run(etiq)
            r0.bold = True
            r0.font.size = Pt(9.5)
            r1 = celdas[1].paragraphs[0].add_run(val)
            r1.font.size = Pt(9.5)

        doc.add_heading('1. CONTENIDO TÉCNICO Y MARCO LEGAL', level=1)
        p_cont = doc.add_paragraph(datos_cap.get("contenido_charla", ""))
        p_cont.runs[0].font.size = Pt(9.5)

        doc.add_heading('2. PUNTOS CLAVE RECORDADOS AL PERSONAL', level=1)
        for punto in datos_cap.get("puntos_clave", []):
            p_b = doc.add_paragraph(f"• {punto}")
            p_b.runs[0].font.size = Pt(9.5)

        doc.add_heading('3. REGISTRO DE ASISTENCIA DEL PERSONAL CAPACITADO', level=1)
        p_decl = doc.add_paragraph("Los abajo firmantes dejan constancia de haber recibido la capacitación técnica detallada precedentemente y comprender las medidas preventivas aplicables a su puesto de trabajo.")
        p_decl.runs[0].font.size = Pt(8.5)
        p_decl.runs[0].italic = True

        tabla_asist = doc.add_table(rows=1, cols=5)
        tabla_asist.style = 'Table Grid'
        enc_asist = ['N°', 'Apellido y Nombre', 'DNI / CUIL', 'Puesto / Sector', 'Firma del Trabajador']
        anchos_asist = [Inches(0.4), Inches(2.1), Inches(1.1), Inches(1.4), Inches(1.5)]
        
        for i, txt in enumerate(enc_asist):
            celda = tabla_asist.rows[0].cells[i]
            celda.width = anchos_asist[i]
            colorear_celda(celda, "1B365D")
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(255, 255, 255)

        for n in range(1, filas_asistentes + 1):
            row = tabla_asist.add_row().cells
            row[0].width = anchos_asist[0]
            p0 = row[0].paragraphs[0]
            p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p0.add_run(str(n)).font.size = Pt(9)
            for c_idx in range(1, 5):
                row[c_idx].width = anchos_asist[c_idx]
                row[c_idx].paragraphs[0].add_run("\n").font.size = Pt(9)

        agregar_doble_firma(doc, profesional, matricula, "Firma Responsable Empresa", "Aval del empleador")

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return buf

    def generar_pdf_capacitacion(datos_cap):
        pdf = ReportePDF("CONSTANCIA DE CAPACITACIÓN EN HYS")
        pdf.add_page()
        pdf.titulo_principal("CONSTANCIA DE CAPACITACIÓN Y CHARLA PREVENTIVA")
        pdf.ficha_datos([
            ("Empresa / Razón Social:", empresa if empresa else "________________________"),
            ("Sector / Área:", sector if sector else "________________________"),
            ("Tema Dictado:", datos_cap.get("titulo_capacitacion", tema_cap)),
            ("Fecha y Duración:", f"{fecha} | Duración: {duracion_cap}")
        ])

        pdf.subtitulo_seccion("1. CONTENIDO TÉCNICO Y MARCO LEGAL")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.multi_cell(0, 5, limpiar_txt_pdf(datos_cap.get("contenido_charla", "")), new_x="LMARGIN", new_y="NEXT")

        pdf.subtitulo_seccion("2. PUNTOS CLAVE RECORDADOS AL PERSONAL")
        pdf.set_font("Helvetica", "", 9.5)
        for punto in datos_cap.get("puntos_clave", []):
            pdf.set_x(10)
            pdf.multi_cell(0, 5, limpiar_txt_pdf(f"- {punto}"), new_x="LMARGIN", new_y="NEXT")

        pdf.subtitulo_seccion("3. REGISTRO DE ASISTENCIA DEL PERSONAL CAPACITADO")
        with pdf.table(col_widths=(12, 60, 32, 42, 44), text_align=("C", "L", "C", "L", "C"), line_height=6) as tabla:
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.set_fill_color(27, 54, 93)
            pdf.set_text_color(255, 255, 255)
            rh = tabla.row()
            for c in ["N°", "Apellido y Nombre", "DNI / CUIL", "Puesto / Sector", "Firma"]:
                rh.cell(limpiar_txt_pdf(c))
            pdf.set_font("Helvetica", "", 8.5)
            pdf.set_text_color(0, 0, 0)
            for n in range(1, filas_asistentes + 1):
                r = tabla.row()
                r.cell(str(n))
                r.cell("")
                r.cell("")
                r.cell("")
                r.cell("")

        pdf.bloque_doble_firma(profesional, matricula, "Firma Responsable Empresa", "Aval del empleador")
        return bytes(pdf.output())

    if st.button("🎓 Generar Constancia de Capacitación", type="primary"):
        desvios_previos = st.session_state.get("ultimo_relevamiento", {}).get("desvios", [])
        if not api_key:
            st.error("⚠️ Ingresá tu API Key en la barra lateral o guardala en Mi Perfil.")
        elif not tema_cap and not desvios_previos:
            st.warning("⚠️ Escribí un tema de capacitación o generá primero un informe en el Módulo 1.")
        else:
            with st.spinner("Redactando charla técnica y planilla de asistencia..."):
                try:
                    client = genai.Client(api_key=api_key)
                    contexto_tema = tema_cap if tema_cap else f"Capacitación correctiva basada en los siguientes desvíos detectados: {json.dumps(desvios_previos)}"
                    prompt_cap = f"""
                    Actuá como especialista en Higiene y Seguridad en Argentina ({rubro}).
                    Redactá el contenido técnico para una capacitación operativa al personal sobre: {contexto_tema}.
                    Citá los artículos de capacitación obligatoria (Dec. 351/79 Arts. 208-210 o Dec. 911/96 Art. 10) y la normativa específica del riesgo.
                    
                    Devolvé ÚNICAMENTE JSON válido:
                    {{
                        "titulo_capacitacion": "Título formal de la charla",
                        "contenido_charla": "Desarrollo técnico claro y directo en 2 párrafos para dejar asentado en el acta.",
                        "puntos_clave": ["Regla preventiva 1", "Regla preventiva 2", "Regla preventiva 3", "Regla preventiva 4"]
                    }}
                    """
                    res_cap = consultar_gemini_seguro(
                        client,
                        prompt_cap,
                        types.GenerateContentConfig(response_mime_type="application/json")
                    )
                    datos_cap = json.loads(res_cap.text)
                    registrar_trabajo("Constancia de Capacitación", empresa, sector, 0, 0)
                    
                    nombre_emp_limpio = empresa.replace(' ', '_') if empresa else "Empresa"
                    st.session_state["cap_base"] = f"{nombre_emp_limpio}_{fecha}"
                    st.session_state["cap_word"] = generar_word_capacitacion(datos_cap)
                    st.session_state["cap_pdf"] = generar_pdf_capacitacion(datos_cap)
                    st.session_state["cap_datos"] = datos_cap
                except Exception as e:
                    st.error(f"Error al generar capacitación: {e}")

    if "cap_datos" in st.session_state and "cap_word" in st.session_state:
        dc = st.session_state["cap_datos"]
        base_cap = st.session_state.get("cap_base", f"Capacitacion_{fecha}")
        st.success("✅ Constancia de capacitación lista y registrada en tu historial")
        st.write(f"**Título:** {dc.get('titulo_capacitacion')}")
        st.write(dc.get("contenido_charla"))
        
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="📥 Descargar Word (.docx)",
                data=st.session_state["cap_word"],
                file_name=f"Capacitacion_HyS_{base_cap}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with c2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=st.session_state["cap_pdf"],
                file_name=f"Capacitacion_HyS_{base_cap}.pdf",
                mime="application/pdf",
                use_container_width=True
            )

# ==============================================================================
# VISTA 3: ANÁLISIS DE TRABAJO SEGURO (ATS)
# ==============================================================================
elif modulo_activo == MOD_ATS:
    st.subheader("⚠️ Generador de Análisis de Trabajo Seguro (ATS)")
    st.markdown("Generá matrices **ATS** paso a paso para tareas críticas o no rutinarias (altura, riesgo eléctrico, soldadura, espacios confinados).")
    
    tarea_ats = st.text_area(
        "Describí la tarea crítica a realizar, herramientas y entorno:",
        height=110,
        placeholder="Ej: Sustitución de rieles de rodadura del puente grúa a 7 metros de altura utilizando plataforma elevadora articulada, oxicorte y amoladora angular de 7 pulgadas."
    )

    def generar_word_ats(datos_ats):
        doc = Document()
        agregar_encabezado_con_logo(doc, "ANÁLISIS DE TRABAJO SEGURO (ATS)")
        
        titulo = doc.add_heading('ANÁLISIS DE TRABAJO SEGURO (ATS)', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        tabla_info = doc.add_table(rows=4, cols=2)
        tabla_info.style = 'Table Grid'
        filas_info = [
            ("Empresa / Obra:", empresa if empresa else "________________________"),
            ("Sector / Ubicación:", sector if sector else "________________________"),
            ("Tarea a Ejecutar:", datos_ats.get("nombre_tarea", "")),
            ("Fecha y Profesional:", f"{fecha}  |  {profesional}")
        ]
        for idx, (etiq, val) in enumerate(filas_info):
            celdas = tabla_info.rows[idx].cells
            colorear_celda(celdas[0], "F0F4F8")
            celdas[0].width = Inches(2.0)
            celdas[1].width = Inches(4.5)
            r0 = celdas[0].paragraphs[0].add_run(etiq)
            r0.bold = True
            r0.font.size = Pt(9.5)
            r1 = celdas[1].paragraphs[0].add_run(val)
            r1.font.size = Pt(9.5)

        doc.add_heading('1. EPP OBLIGATORIOS Y PERMISOS ESPECIALES REQUERIDOS', level=1)
        p_epp = doc.add_paragraph()
        p_epp.add_run("EPP Específicos: ").bold = True
        p_epp.add_run(f"{datos_ats.get('epp_obligatorios', '')}\n")
        p_epp.add_run("Permisos / Bloqueos Previos: ").bold = True
        p_epp.add_run(datos_ats.get('permisos_bloqueos', ''))
        for r in p_epp.runs:
            r.font.size = Pt(9.5)

        doc.add_heading('2. DESGLOSE DE ETAPAS, RIESGOS Y MEDIDAS DE CONTROL', level=1)
        tabla_etapas = doc.add_table(rows=1, cols=3)
        tabla_etapas.style = 'Table Grid'
        enc_ats = ['Etapa / Paso de la Tarea', 'Riesgos Potenciales', 'Medidas Preventivas y de Control']
        anchos_ats = [Inches(1.8), Inches(2.0), Inches(2.7)]
        
        for i, txt in enumerate(enc_ats):
            celda = tabla_etapas.rows[0].cells[i]
            celda.width = anchos_ats[i]
            colorear_celda(celda, "1B365D")
            p = celda.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(255, 255, 255)

        for etapa in datos_ats.get("etapas", []):
            row = tabla_etapas.add_row().cells
            vals = [etapa.get("paso", ""), etapa.get("riesgos", ""), etapa.get("controles", "")]
            for i, v in enumerate(vals):
                row[i].width = anchos_ats[i]
                r = row[i].paragraphs[0].add_run(str(v))
                r.font.size = Pt(8.5)

        doc.add_heading('3. NOTIFICACIÓN AL PERSONAL EJECUTANTE', level=1)
        tabla_op = doc.add_table(rows=5, cols=4)
        tabla_op.style = 'Table Grid'
        enc_op = ['Nombre y Apellido del Operario', 'DNI', 'Función', 'Firma de Conformidad']
        anchos_op = [Inches(2.3), Inches(1.2), Inches(1.4), Inches(1.6)]
        for i, txt in enumerate(enc_op):
            c = tabla_op.rows[0].cells[i]
            c.width = anchos_op[i]
            colorear_celda(c, "F0F4F8")
            r = c.paragraphs[0].add_run(txt)
            r.bold = True
            r.font.size = Pt(8.5)
        for fila_i in range(1, 5):
            for col_i in range(4):
                tabla_op.rows[fila_i].cells[col_i].width = anchos_op[col_i]
                tabla_op.rows[fila_i].cells[col_i].paragraphs[0].add_run("\n").font.size = Pt(8.5)

        agregar_doble_firma(doc, profesional, matricula, "Firma Supervisor / Encargado", "Autorización de inicio de tarea")

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return buf

    def generar_pdf_ats(datos_ats):
        pdf = ReportePDF("ANÁLISIS DE TRABAJO SEGURO (ATS)")
        pdf.add_page()
        pdf.titulo_principal("ANÁLISIS DE TRABAJO SEGURO (ATS)")
        pdf.ficha_datos([
            ("Empresa / Obra:", empresa if empresa else "________________________"),
            ("Sector / Ubicación:", sector if sector else "________________________"),
            ("Tarea a Ejecutar:", datos_ats.get("nombre_tarea", "")),
            ("Fecha y Profesional:", f"{fecha} | {profesional}")
        ])

        pdf.subtitulo_seccion("1. EPP OBLIGATORIOS Y PERMISOS ESPECIALES")
        pdf.set_font("Helvetica", "", 9)
        pdf.set_x(10)
        pdf.multi_cell(0, 5, limpiar_txt_pdf(f"EPP Específicos: {datos_ats.get('epp_obligatorios', '')}"), new_x="LMARGIN", new_y="NEXT")
        pdf.set_x(10)
        pdf.multi_cell(0, 5, limpiar_txt_pdf(f"Permisos / Bloqueos LOTO: {datos_ats.get('permisos_bloqueos', '')}"), new_x="LMARGIN", new_y="NEXT")

        pdf.subtitulo_seccion("2. DESGLOSE DE ETAPAS, RIESGOS Y MEDIDAS DE CONTROL")
        with pdf.table(col_widths=(55, 60, 75), line_height=5) as tabla:
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.set_fill_color(27, 54, 93)
            pdf.set_text_color(255, 255, 255)
            rh = tabla.row()
            for c in ["Etapa / Paso", "Riesgos Potenciales", "Medidas Preventivas"]:
                rh.cell(limpiar_txt_pdf(c))
            pdf.set_font("Helvetica", "", 8)
            pdf.set_text_color(0, 0, 0)
            for et in datos_ats.get("etapas", []):
                r = tabla.row()
                r.cell(limpiar_txt_pdf(et.get("paso", "")))
                r.cell(limpiar_txt_pdf(et.get("riesgos", "")))
                r.cell(limpiar_txt_pdf(et.get("controles", "")))

        pdf.subtitulo_seccion("3. NOTIFICACIÓN AL PERSONAL EJECUTANTE")
        with pdf.table(col_widths=(68, 34, 42, 46), line_height=6) as tabla_op:
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.set_fill_color(240, 244, 248)
            rh2 = tabla_op.row()
            for c in ["Nombre y Apellido", "DNI", "Función", "Firma"]:
                rh2.cell(limpiar_txt_pdf(c))
            pdf.set_font("Helvetica", "", 8.5)
            for _ in range(4):
                r = tabla_op.row()
                for _ in range(4):
                    r.cell("")

        pdf.bloque_doble_firma(profesional, matricula, "Firma Supervisor / Encargado", "Autorización de tarea")
        return bytes(pdf.output())

    if st.button("⚠️ Generar Planilla ATS", type="primary"):
        if not api_key:
            st.error("⚠️ Ingresá tu API Key en la barra lateral o guardala en Mi Perfil.")
        elif not tarea_ats:
            st.warning("⚠️ Describí la tarea crítica para armar el ATS.")
        else:
            with st.spinner("Analizando etapas críticas, bloqueos LOTO y EPP..."):
                try:
                    client = genai.Client(api_key=api_key)
                    prompt_ats = f"""
                    Actuá como especialista senior en Higiene y Seguridad en Argentina ({rubro}).
                    Elaborá un Análisis de Trabajo Seguro (ATS) riguroso para la siguiente tarea: {tarea_ats}.
                    Incluí criterios de bloqueo y etiquetado (LOTO), permisos de trabajo (altura, caliente, eléctrico) y normativa argentina aplicable.
                    
                    Devolvé ÚNICAMENTE JSON válido:
                    {{
                        "nombre_tarea": "Nombre técnico resumido de la tarea",
                        "epp_obligatorios": "Lista detallada de EPP requeridos.",
                        "permisos_bloqueos": "Permisos de trabajo especiales y consignación/bloqueo LOTO requeridos.",
                        "etapas": [
                            {{
                                "paso": "1. Preparación y consignación del área...",
                                "riesgos": "Riesgos específicos de esa etapa.",
                                "controles": "Medidas de ingeniería, administrativas y de protección."
                            }}
                        ]
                    }}
                    """
                    res_ats = consultar_gemini_seguro(
                        client,
                        prompt_ats,
                        types.GenerateContentConfig(response_mime_type="application/json")
                    )
                    datos_ats = json.loads(res_ats.text)
                    registrar_trabajo("ATS (Análisis de Trabajo Seguro)", empresa, sector, 0, 0)
                    
                    nombre_emp_limpio = empresa.replace(' ', '_') if empresa else "Empresa"
                    st.session_state["ats_base"] = f"{nombre_emp_limpio}_{fecha}"
                    st.session_state["ats_word"] = generar_word_ats(datos_ats)
                    st.session_state["ats_pdf"] = generar_pdf_ats(datos_ats)
                    st.session_state["ats_datos"] = datos_ats
                except Exception as e:
                    st.error(f"Error al generar ATS: {e}")

    if "ats_datos" in st.session_state and "ats_word" in st.session_state:
        da = st.session_state["ats_datos"]
        base_ats = st.session_state.get("ats_base", f"ATS_{fecha}")
        st.success("✅ ATS generado correctamente y registrado en tu historial")
        st.table(da.get("etapas", []))
        
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="📥 Descargar Word (.docx)",
                data=st.session_state["ats_word"],
                file_name=f"ATS_HyS_{base_ats}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with c2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=st.session_state["ats_pdf"],
                file_name=f"ATS_HyS_{base_ats}.pdf",
                mime="application/pdf",
                use_container_width=True
            )

# ==============================================================================
# VISTA 4: CALCULADORA DE CARGA DE FUEGO (DEC. 351/79 - ANEXO VII)
# ==============================================================================
elif modulo_activo == MOD_CARGA_FUEGO:
    st.subheader("🔥 Estudio de Carga de Fuego y Dotación de Extintores (Dec. 351/79 - Anexo VII)")
    st.markdown("Cálculo exacto en base al poder calorífico estándar de la madera ($4400\\text{ kcal/kg}$) y determinación de potencial extintor mínimo.")

    col_cf1, col_cf2 = st.columns(2)
    with col_cf1:
        superficie_m2 = st.number_input("Superficie del sector de incendio (m²):", min_value=1.0, value=450.0, step=10.0)
    with col_cf2:
        riesgo_tipo = st.selectbox(
            "Clasificación del Riesgo predominante (Anexo VII):",
            [
                "Riesgo 3 - Muy Combustible (Ej. Madera, papel, textiles, plásticos)",
                "Riesgo 4 - Combustible (Ej. Materiales de combustión lenta)",
                "Riesgo 2 - Inflamable (Ej. Líquidos inflamables, solventes, pinturas)"
            ]
        )

    st.markdown("**📦 Inventario de Materiales Combustibles en el Sector:**")
    poderes_calorificos = {
        "Madera / Pallets / Muebles (4.400 kcal/kg)": 4400,
        "Papel / Cartón corrugado (4.000 kcal/kg)": 4000,
        "Textiles / Algodón / Telas (4.200 kcal/kg)": 4200,
        "Plásticos / Polietileno / PVC (9.000 kcal/kg)": 9000,
        "Caucho / Neumáticos / Goma (8.500 kcal/kg)": 8500,
        "Líquidos inflamables / Solventes / Aceites (10.000 kcal/kg)": 10000
    }

    df_materiales_base = pd.DataFrame([
        {"Material Combustible": "Madera / Pallets / Muebles (4.400 kcal/kg)", "Peso Estimado (kg)": 1200.0},
        {"Material Combustible": "Líquidos inflamables / Solventes / Aceites (10.000 kcal/kg)", "Peso Estimado (kg)": 150.0},
        {"Material Combustible": "Plásticos / Polietileno / PVC (9.000 kcal/kg)", "Peso Estimado (kg)": 250.0},
    ])

    tabla_editada = st.data_editor(
        df_materiales_base,
        num_rows="dynamic",
        use_container_width=True,
        column_config={
            "Material Combustible": st.column_config.SelectboxColumn(
                "Material Combustible",
                options=list(poderes_calorificos.keys()),
                required=True
            ),
            "Peso Estimado (kg)": st.column_config.NumberColumn(
                "Peso Estimado (kg)",
                min_value=0.0,
                step=10.0,
                required=True
            )
        }
    )

    calorias_totales = 0.0
    detalle_calculo = []
    for _, fila in tabla_editada.iterrows():
        mat = fila["Material Combustible"]
        peso = float(fila["Peso Estimado (kg)"] or 0)
        if mat in poderes_calorificos and peso > 0:
            pc = poderes_calorificos[mat]
            kcal = peso * pc
            calorias_totales += kcal
            detalle_calculo.append({
                "material": mat.split("(")[0].strip(),
                "peso": peso,
                "pc": pc,
                "kcal": kcal
            })

    peso_equiv_madera = calorias_totales / 4400.0
    carga_fuego_kg_m2 = peso_equiv_madera / superficie_m2

    def obtener_potencial_A(qf, riesgo_str):
        if "Riesgo 2" in riesgo_str:
            if qf <= 15: return "No requerido (ver Clase B)"
            elif qf <= 30: return "2A"
            elif qf <= 60: return "4A"
            elif qf <= 100: return "6A"
            else: return "8A"
        elif "Riesgo 3" in riesgo_str:
            if qf <= 15: return "1A"
            elif qf <= 30: return "2A"
            elif qf <= 60: return "3A"
            elif qf <= 100: return "4A"
            else: return "6A"
        else:
            if qf <= 15: return "1A"
            elif qf <= 30: return "1A"
            elif qf <= 60: return "2A"
            elif qf <= 100: return "3A"
            else: return "4A"

    def obtener_potencial_B(qf, riesgo_str):
        if "Riesgo 2" in riesgo_str:
            if qf <= 15: return "6B"
            elif qf <= 30: return "8B"
            elif qf <= 60: return "10B"
            elif qf <= 100: return "20B"
            else: return "40B"
        elif "Riesgo 3" in riesgo_str:
            if qf <= 15: return "4B"
            elif qf <= 30: return "6B"
            elif qf <= 60: return "8B"
            elif qf <= 100: return "10B"
            else: return "20B"
        else:
            if qf <= 15: return "No requerido"
            elif qf <= 30: return "4B"
            elif qf <= 60: return "6B"
            elif qf <= 100: return "8B"
            else: return "10B"

    pot_A = obtener_potencial_A(carga_fuego_kg_m2, riesgo_tipo)
    pot_B = obtener_potencial_B(carga_fuego_kg_m2, riesgo_tipo)
    cant_extintores_min = max(1, math.ceil(superficie_m2 / 200.0))

    st.divider()
    c_res1, c_res2, c_res3, c_res4 = st.columns(4)
    c_res1.metric("🔥 Carga de Fuego (Qf)", f"{carga_fuego_kg_m2:.2f} kg/m²")
    c_res2.metric("⚖️ Madera Equivalente", f"{peso_equiv_madera:.1f} kg")
    c_res3.metric("🧯 Potencial Mínimo", f"{pot_A} / {pot_B}")
    c_res4.metric("📍 Dotación Mínima", f"{cant_extintores_min} extintor(es)")

    def generar_word_carga_fuego():
        doc = Document()
        agregar_encabezado_con_logo(doc, "ESTUDIO DE CARGA DE FUEGO - ANEXO VII")
        
        titulo = doc.add_heading('MEMORIA DE CÁLCULO DE CARGA DE FUEGO', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

        tabla_info = doc.add_table(rows=4, cols=2)
        tabla_info.style = 'Table Grid'
        filas_info = [
            ("Empresa / Razón Social:", empresa if empresa else "________________________"),
            ("Sector Evaluado:", f"{sector if sector else 'Sector Único'}  (Superficie: {superficie_m2:.2f} m²)"),
            ("Clasificación de Riesgo:", riesgo_tipo),
            ("Fecha y Profesional:", f"{fecha}  |  {profesional}")
        ]
        for idx, (etiq, val) in enumerate(filas_info):
            celdas = tabla_info.rows[idx].cells
            colorear_celda(celdas[0], "F0F4F8")
            celdas[0].width = Inches(2.0)
            celdas[1].width = Inches(4.5)
            r0 = celdas[0].paragraphs[0].add_run(etiq)
            r0.bold = True
            r0.font.size = Pt(9.5)
            r1 = celdas[1].paragraphs[0].add_run(val)
            r1.font.size = Pt(9.5)

        doc.add_heading('1. INVENTARIO DE MATERIALES Y CÁLCULO CALÓRICO', level=1)
        tabla_mat = doc.add_table(rows=1, cols=4)
        tabla_mat.style = 'Table Grid'
        enc_m = ['Material Combustible', 'Peso (kg)', 'Poder Calorífico (kcal/kg)', 'Total Calorías (kcal)']
        anchos_m = [Inches(2.5), Inches(1.1), Inches(1.4), Inches(1.5)]
        for i, txt in enumerate(enc_m):
            c = tabla_mat.rows[0].cells[i]
            c.width = anchos_m[i]
            colorear_celda(c, "1B365D")
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.bold = True
            r.font.size = Pt(9)
            r.font.color.rgb = RGBColor(255, 255, 255)

        for item in detalle_calculo:
            row = tabla_mat.add_row().cells
            vals = [item["material"], f"{item['peso']:.1f}", f"{item['pc']:,}", f"{item['kcal']:,.0f}"]
            for i, v in enumerate(vals):
                row[i].width = anchos_m[i]
                p = row[i].paragraphs[0]
                if i > 0:
                    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                r = p.add_run(v)
                r.font.size = Pt(9)

        doc.add_heading('2. RESULTADOS DEL CÁLCULO (DEC. 351/79 - ANEXO VII)', level=1)
        p_res = doc.add_paragraph()
        p_res.add_run(f"• Total de Calorías del Sector: {calorias_totales:,.0f} kcal\n").font.size = Pt(9.5)
        p_res.add_run(f"• Peso Equivalente en Madera (4.400 kcal/kg): {peso_equiv_madera:.2f} kg\n").font.size = Pt(9.5)
        r_qf = p_res.add_run(f"• Carga de Fuego Resultante (Qf): {carga_fuego_kg_m2:.2f} kg/m²\n")
        r_qf.bold = True
        r_qf.font.size = Pt(10)
        p_res.add_run(f"• Potencial Extintor Mínimo Requerido (Tablas 2.1 y 2.2): {pot_A} / {pot_B}\n").font.size = Pt(9.5)
        p_res.add_run(f"• Dotación Mínima de Extintores (1 cada 200 m² - Art. 176): {cant_extintores_min} unidad(es) distribuida(s) a distancia máxima de 20 m (Clase A) / 15 m (Clase B).").font.size = Pt(9.5)

        agregar_doble_firma(doc, profesional, matricula)

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return buf

    def generar_pdf_carga_fuego():
        pdf = ReportePDF("ESTUDIO DE CARGA DE FUEGO - ANEXO VII")
        pdf.add_page()
        pdf.titulo_principal("MEMORIA DE CÁLCULO DE CARGA DE FUEGO")
        pdf.ficha_datos([
            ("Empresa / Razón Social:", empresa if empresa else "________________________"),
            ("Sector Evaluado:", f"{sector if sector else 'Sector Único'} (Superficie: {superficie_m2:.2f} m2)"),
            ("Clasificación de Riesgo:", riesgo_tipo),
            ("Fecha y Profesional:", f"{fecha} | {profesional}")
        ])

        pdf.subtitulo_seccion("1. INVENTARIO DE MATERIALES Y CÁLCULO CALÓRICO")
        with pdf.table(col_widths=(75, 30, 42, 43), text_align=("L", "R", "R", "R"), line_height=5.5) as tabla_m:
            pdf.set_font("Helvetica", "B", 8.5)
            pdf.set_fill_color(27, 54, 93)
            pdf.set_text_color(255, 255, 255)
            rh = tabla_m.row()
            for c in ["Material Combustible", "Peso (kg)", "P. Calorífico", "Total (kcal)"]:
                rh.cell(limpiar_txt_pdf(c))
            pdf.set_font("Helvetica", "", 8.5)
            pdf.set_text_color(0, 0, 0)
            for item in detalle_calculo:
                r = tabla_m.row()
                r.cell(limpiar_txt_pdf(item["material"]))
                r.cell(f"{item['peso']:.1f}")
                r.cell(f"{item['pc']:,}")
                r.cell(f"{item['kcal']:,.0f}")

        pdf.subtitulo_seccion("2. RESULTADOS DEL CÁLCULO (DEC. 351/79 - ANEXO VII)")
        pdf.set_x(10)
        pdf.set_font("Helvetica", "", 9.5)
        pdf.multi_cell(0, 5.5, limpiar_txt_pdf(
            f"- Total de Calorías del Sector: {calorias_totales:,.0f} kcal\n"
            f"- Peso Equivalente en Madera (4.400 kcal/kg): {peso_equiv_madera:.2f} kg\n"
            f"- Carga de Fuego Resultante (Qf): {carga_fuego_kg_m2:.2f} kg/m2\n"
            f"- Potencial Extintor Mínimo Requerido: {pot_A} / {pot_B}\n"
            f"- Dotación Mínima de Extintores (1 cada 200 m2 - Art. 176): {cant_extintores_min} unidad(es)."
        ), new_x="LMARGIN", new_y="NEXT")
        pdf.bloque_doble_firma(profesional, matricula)
        return bytes(pdf.output())

    if st.button("🔥 Generar Memoria de Carga de Fuego", type="primary"):
        registrar_trabajo("Estudio Carga de Fuego", empresa, sector, 0, 0)
        nombre_emp_limpio = empresa.replace(' ', '_') if empresa else "Empresa"
        st.session_state["cf_base"] = f"{nombre_emp_limpio}_{fecha}"
        st.session_state["cf_word"] = generar_word_carga_fuego()
        st.session_state["cf_pdf"] = generar_pdf_carga_fuego()

    if "cf_word" in st.session_state:
        base_cf = st.session_state.get("cf_base", f"CargaFuego_{fecha}")
        st.success("✅ Memoria de cálculo generada y registrada en tu historial")
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="📥 Descargar Word (.docx)",
                data=st.session_state["cf_word"],
                file_name=f"Carga_Fuego_{base_cf}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with c2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=st.session_state["cf_pdf"],
                file_name=f"Carga_Fuego_{base_cf}.pdf",
                mime="application/pdf",
                use_container_width=True
            )

# ==============================================================================
# VISTA 5: CONSTANCIA DE ENTREGA DE EPP (RESOLUCIÓN SRT 299/11)
# ==============================================================================
elif modulo_activo == MOD_EPP:
    st.subheader("🦺 Constancia de Entrega de Ropa de Trabajo y EPP (Resolución SRT 299/11)")
    st.markdown("Generá la planilla oficial obligatoria de entrega de elementos de protección personal certificados.")

    col_e1, col_e2, col_e3 = st.columns(3)
    with col_e1:
        trabajador_nombre = st.text_input("Apellido y Nombre del Trabajador:", placeholder="Ej: Fernández, Héctor Darío")
    with col_e2:
        trabajador_dni = st.text_input("DNI / CUIL:", placeholder="Ej: 20-32654987-4")
    with col_e3:
        trabajador_puesto = st.text_input("Puesto / Tarea Habitual:", placeholder="Ej: Oficial soldador MIG/MAG y corte con amoladora")

    def generar_word_epp(lista_epp):
        doc = Document()
        agregar_encabezado_con_logo(doc, "CONSTANCIA ENTREGA EPP - RES. SRT 299/11")
        
        titulo = doc.add_heading('CONSTANCIA DE ENTREGA DE ROPA DE TRABAJO Y EPP', 0)
        titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub = doc.add_paragraph("(Formulario conforme Resolución S.R.T. N° 299/2011)")
        p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_sub.runs[0].italic = True
        p_sub.runs[0].font.size = Pt(9)

        tabla_info = doc.add_table(rows=3, cols=2)
        tabla_info.style = 'Table Grid'
        filas_info = [
            ("Razón Social / CUIT:", f"{empresa if empresa else '________________________'}  ({cuit if cuit else 'CUIT s/d'})"),
            ("Trabajador / DNI:", f"{trabajador_nombre if trabajador_nombre else '________________________'}  |  DNI: {trabajador_dni if trabajador_dni else '____________'}"),
            ("Puesto / Sector:", f"{trabajador_puesto if trabajador_puesto else '________________________'}  |  Sector: {sector if sector else 'General'}")
        ]
        for idx, (etiq, val) in enumerate(filas_info):
            celdas = tabla_info.rows[idx].cells
            colorear_celda(celdas[0], "F0F4F8")
            celdas[0].width = Inches(1.8)
            celdas[1].width = Inches(4.7)
            r0 = celdas[0].paragraphs[0].add_run(etiq)
            r0.bold = True
            r0.font.size = Pt(9)
            r1 = celdas[1].paragraphs[0].add_run(val)
            r1.font.size = Pt(9)

        doc.add_paragraph("\n")
        tabla_epp = doc.add_table(rows=1, cols=6)
        tabla_epp.style = 'Table Grid'
        enc_epp = ['Producto / EPP', 'Tipo / Modelo / Norma', 'Certif. (SÍ/NO)', 'Cant.', 'Fecha Entrega', 'Firma del Trabajador']
        anchos_epp = [Inches(1.5), Inches(1.8), Inches(0.7), Inches(0.5), Inches(0.9), Inches(1.1)]
        
        for i, txt in enumerate(enc_epp):
            c = tabla_epp.rows[0].cells[i]
            c.width = anchos_epp[i]
            colorear_celda(c, "1B365D")
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            r = p.add_run(txt)
            r.bold = True
            r.font.size = Pt(8)
            r.font.color.rgb = RGBColor(255, 255, 255)

        for item in lista_epp:
            row = tabla_epp.add_row().cells
            vals = [
                item.get("producto", ""),
                item.get("modelo", ""),
                "SÍ",
                str(item.get("cantidad", 1)),
                str(fecha),
                ""
            ]
            for i, v in enumerate(vals):
                row[i].width = anchos_epp[i]
                p = row[i].paragraphs[0]
                if i in (2, 3, 4):
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                r = p.add_run(v)
                r.font.size = Pt(8.5)

        agregar_doble_firma(doc, profesional, matricula, "Firma Responsable Empresa", "Entrega conforme Res. SRT 299/11")

        buf = io.BytesIO()
        doc.save(buf)
        buf.seek(0)
        return buf

    def generar_pdf_epp(lista_epp):
        pdf = ReportePDF("CONSTANCIA ENTREGA EPP - RES. SRT 299/11")
        pdf.add_page()
        pdf.titulo_principal("CONSTANCIA DE ENTREGA DE ROPA DE TRABAJO Y EPP")
        pdf.ficha_datos([
            ("Razón Social / CUIT:", f"{empresa if empresa else '________________________'} ({cuit if cuit else 'CUIT s/d'})"),
            ("Trabajador / DNI:", f"{trabajador_nombre if trabajador_nombre else '________________________'} | DNI: {trabajador_dni if trabajador_dni else '________'}"),
            ("Puesto / Sector:", f"{trabajador_puesto if trabajador_puesto else '________________________'} | Sector: {sector if sector else 'General'}")
        ])

        with pdf.table(col_widths=(44, 54, 18, 14, 26, 34), text_align=("L", "L", "C", "C", "C", "C"), line_height=5.5) as tabla_e:
            pdf.set_font("Helvetica", "B", 8)
            pdf.set_fill_color(27, 54, 93)
            pdf.set_text_color(255, 255, 255)
            rh = tabla_e.row()
            for c in ["Producto / EPP", "Modelo / Norma", "Certif.", "Cant.", "Fecha", "Firma"]:
                rh.cell(limpiar_txt_pdf(c))
            pdf.set_font("Helvetica", "", 8)
            pdf.set_text_color(0, 0, 0)
            for it in lista_epp:
                r = tabla_e.row()
                r.cell(limpiar_txt_pdf(it.get("producto", "")))
                r.cell(limpiar_txt_pdf(it.get("modelo", "")))
                r.cell("SI")
                r.cell(str(it.get("cantidad", 1)))
                r.cell(str(fecha))
                r.cell("")

        pdf.bloque_doble_firma(profesional, matricula, "Firma Responsable Empresa", "Entrega conforme Res. SRT 299/11")
        return bytes(pdf.output())

    if st.button("🦺 Sugerir EPP por Puesto y Generar Planilla", type="primary"):
        if not api_key:
            st.error("⚠️ Ingresá tu API Key en la barra lateral o guardala en Mi Perfil.")
        elif not trabajador_puesto:
            st.warning("⚠️ Indicá el puesto o tarea del trabajador para determinar los EPP obligatorios.")
        else:
            with st.spinner("Determinando EPP certificados según normativa argentina..."):
                try:
                    client = genai.Client(api_key=api_key)
                    prompt_epp = f"""
                    Actuá como especialista en Higiene y Seguridad en Argentina ({rubro}).
                    Para un trabajador con el puesto "{trabajador_puesto}", determiná los Elementos de Protección Personal (EPP) y ropa de trabajo obligatorios bajo Resolución SRT 299/11 y normas IRAM/UL aplicables.
                    
                    Devolvé ÚNICAMENTE JSON válido:
                    {{
                        "epp_lista": [
                            {{
                                "producto": "Nombre del EPP (ej. Calzado de seguridad)",
                                "modelo": "Especificación técnica y norma IRAM (ej. Botín con puntera de acero y suela dieléctrica - IRAM 3610)",
                                "cantidad": 1
                            }}
                        ]
                    }}
                    """
                    res_epp = consultar_gemini_seguro(
                        client,
                        prompt_epp,
                        types.GenerateContentConfig(response_mime_type="application/json")
                    )
                    datos_epp = json.loads(res_epp.text)
                    lista_items = datos_epp.get("epp_lista", [])
                    registrar_trabajo("Constancia EPP (Res. 299/11)", empresa, sector, 0, 0)
                    
                    nombre_trab_limpio = trabajador_nombre.replace(' ', '_').replace(',', '') if trabajador_nombre else "Trabajador"
                    st.session_state["epp_base"] = f"{nombre_trab_limpio}_{fecha}"
                    st.session_state["epp_word"] = generar_word_epp(lista_items)
                    st.session_state["epp_pdf"] = generar_pdf_epp(lista_items)
                    st.session_state["epp_lista"] = lista_items
                except Exception as e:
                    st.error(f"Error al generar planilla de EPP: {e}")

    if "epp_lista" in st.session_state and "epp_word" in st.session_state:
        base_epp = st.session_state.get("epp_base", f"EPP_{fecha}")
        st.success("✅ Planilla Res. SRT 299/11 generada y registrada en tu historial")
        st.table(st.session_state["epp_lista"])
        
        c1, c2 = st.columns(2)
        with c1:
            st.download_button(
                label="📥 Descargar Word (.docx)",
                data=st.session_state["epp_word"],
                file_name=f"EPP_Res299_{base_epp}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True
            )
        with c2:
            st.download_button(
                label="📕 Descargar PDF (.pdf)",
                data=st.session_state["epp_pdf"],
                file_name=f"EPP_Res299_{base_epp}.pdf",
                mime="application/pdf",
                use_container_width=True
            )

# ==============================================================================
# VISTA 6: MI PERFIL, ESTADÍSTICAS E HISTORIAL
# ==============================================================================
elif modulo_activo == MOD_PERFIL:
    st.subheader("👤 Mi Perfil Profesional y Estadísticas de Gestión")
    
    historial_datos = cargar_historial()
    total_docs = len(historial_datos)
    total_informes = sum(1 for h in historial_datos if h["tipo"] == "Informe de Relevamiento")
    total_caps = sum(1 for h in historial_datos if h["tipo"] == "Constancia de Capacitación")
    total_ats = sum(1 for h in historial_datos if "ATS" in h["tipo"])
    total_otros = sum(1 for h in historial_datos if "Carga" in h["tipo"] or "EPP" in h["tipo"])
    total_desvios = sum(h.get("desvios", 0) for h in historial_datos)
    total_altos = sum(h.get("riesgos_altos", 0) for h in historial_datos)

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    m1.metric("📁 Total Emitidos", total_docs)
    m2.metric("📄 Informes", total_informes)
    m3.metric("🎓 Capacitaciones", total_caps)
    m4.metric("⚠️ ATS", total_ats)
    m5.metric("🔥/🦺 Fuego y EPP", total_otros)
    m6.metric("🚨 Desvíos", f"{total_desvios} ({total_altos} Altos)")

    st.divider()

    col_p1, col_p2 = st.columns([1, 2])
    
    with col_p1:
        st.markdown("### 🪪 Mis Datos y Configuración")
        st.caption("Todo lo que guardes acá queda fijo en tu PC para no volver a cargarlo.")
        with st.form("form_perfil"):
            p_nombre = st.text_input("Nombre y Título:", value=perfil_actual.get("nombre", ""))
            p_matricula = st.text_input("N° de Matrícula:", value=perfil_actual.get("matricula", ""), placeholder="Ej: Mat. Prov. N° 12345")
            p_consultora = st.text_input("Nombre de Consultora / Servicio:", value=perfil_actual.get("consultora", ""))
            p_contacto = st.text_input("Teléfono / Email profesional:", value=perfil_actual.get("contacto", ""))
            p_api = st.text_input("Gemini API Key (Guardado local):", value=perfil_actual.get("api_key", ""), type="password")
            p_logo = st.file_uploader("Subir o actualizar Logo Institucional (PNG/JPG):", type=["png", "jpg", "jpeg"])
            
            if st.form_submit_button("💾 Guardar Perfil, Logo y Clave", type="primary"):
                nuevo_perfil = {
                    "nombre": p_nombre,
                    "matricula": p_matricula,
                    "consultora": p_consultora,
                    "contacto": p_contacto,
                    "api_key": p_api
                }
                guardar_perfil(nuevo_perfil)
                if p_logo:
                    img_l = Image.open(p_logo)
                    img_l.save(ARCHIVO_LOGO, format="PNG")
                st.success("✅ Datos, clave y logo guardados de forma permanente.")
                st.rerun()

    with col_p2:
        st.markdown("### 📊 Registro Histórico de Trabajos Emitidos")
        if historial_datos:
            df_hist = pd.DataFrame(historial_datos)
            df_hist.columns = ["Fecha y Hora", "Tipo de Documento", "Empresa", "Sector", "Desvíos", "Riesgos Altos"]
            st.dataframe(df_hist, use_container_width=True, hide_index=True)
            
            if st.button("🗑️ Limpiar Historial de Registros"):
                if os.path.exists(ARCHIVO_HISTORIAL):
                    os.remove(ARCHIVO_HISTORIAL)
                st.rerun()
        else:
            st.info("Todavía no registraste trabajos. Cada vez que generes un documento, aparecerá acá automáticamente.")
