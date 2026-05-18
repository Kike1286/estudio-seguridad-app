pythonimport streamlit as st
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
import io

# --- CONFIGURACIÓN DE PÁGINA ---
st.set_page_config(page_title="Acceso - Estudios de Seguridad", layout="wide")

# --- SISTEMA DE CONTROL DE ACCESO ---
# Definición de credenciales autorizadas en tu organización
USUARIO_CORRECTO = "seguridad_produbanco"
PASSWORD_CORRECTO = "Promerica2026*"  # Recomiendo cambiar esta contraseña antes de subirla

# Inicializar variables de estado de sesión
if "autenticado" not in st.session_state:
    st.session_state.autenticado = False

# Función para verificar las credenciales ingresadas
def verificar_login():
    if (st.session_state.usuario_input == USUARIO_CORRECTO and 
            st.session_state.password_input == PASSWORD_CORRECTO):
        st.session_state.autenticado = True
        st.session_state.error_login = False
    else:
        st.session_state.autenticado = False
        st.session_state.error_login = True

# --- MOSTRAR FORMULARIO DE ACCESO SI NO ESTÁ AUTENTICADO ---
if not st.session_state.autenticado:
    col_l1, col_l2, col_l3 = st.columns([1, 2, 1])
    with col_l2:
        st.write("\n\n")
        st.markdown("<h2 style='text-align: center; color: #006450;'>🔐 Control de Acceso Restringido</h2>", unsafe_allow_html=True)
        st.markdown("<p style='text-align: center;'>Por favor, introduce tus credenciales institucionales para acceder al generador de estudios de seguridad.</p>", unsafe_allow_html=True)
        
        with st.form("formulario_login"):
            st.text_input("Nombre de Usuario", key="usuario_input")
            st.text_input("Contraseña", type="password", key="password_input")
            st.form_submit_button("Iniciar Sesión", on_click=verificar_login)
            
        if st.session_state.get("error_login", False):
            st.error("❌ El usuario o la contraseña ingresada son incorrectos.")
    st.stop()  # Detiene la carga del resto de la página si no ha iniciado sesión

# --- ÁREA PROTEGIDA - APLICACIÓN PRINCIPAL DE ESTUDIOS ---
st.sidebar.markdown(f"**Usuario:** `{USUARIO_CORRECTO}`")
if st.sidebar.button("Cerrar Sesión 🔓"):
    st.session_state.autenticado = False
    st.rerun()

st.title("🛡️ Sistema de Generación de Estudios de Seguridad")
st.caption("Herramienta corporativa autorizada para el procesamiento de análisis de riesgo de infraestructuras.")

# --- PESTAÑAS DINÁMICAS ---
tabs = st.tabs(["1. Datos de Instalación", "2. Personal e Infraestructura", "3. Equipos de Seguridad", "4. Conclusiones y Firmas"])

with tabs[0]:
    st.header("Datos Generales de la Agencia")
    col1, col2 = st.columns(2)
    with col1:
        institucion = st.text_input("Institución Financiera", "PRODUBANCO GRUPO PROMERICA")
        agencia = st.text_input("Nombre de la Agencia/Sucursal", "AGENCIA BAÑOS")
        direccion = st.text_input("Dirección", "Thomas Halflants N640 entre Ambato Y Oriente")
        telefonos = st.text_input("Teléfonos", "03-2741661 Ext. 4750")
    with col2:
        fecha_realizacion = st.date_input("Fecha de Realización")
        fecha_actualizacion = st.date_input("Fecha de Actualización")
        actualizado_por = st.text_input("Actualizado Por", "Enrique Vásquez")
        ejecutivo_cajas = st.text_input("Ejecutivo de Cajas", "Marcia Elena Hidalgo Ganan")
    
    st.subheader("Fotografía de la Fachada Frontal")
    img_fachada = st.file_uploader("Subir imagen de la fachada", type=["jpg", "jpeg", "png"], key="fachada")

with tabs[1]:
    st.header("Información de Personal e Instalación")
    st.subheader("Ubicación Geográfica")
    col_geo1, col_geo2 = st.columns(2)
    with col_geo1:
        latitud = st.text_input("Latitud Coordenada", "1°23´50´´ S")
    with col_geo2:
        longitud = st.text_input("Longitud Coordenada", "78°25´23´´ W")
    
    img_croquis = st.file_uploader("Subir Croquis de Ubicación Geográfica", type=["jpg", "jpeg", "png"], key="croquis")
    
    st.subheader("Descripción de la Edificación")
    tipo_construccion = st.text_area("Tipo de construcción (materiales)", 
                                     "Bloque de hormigón prensado de 40x20x15 cm, enlucidas en las dos caras con mortero de 2cm de espesor.")

with tabs[2]:
    st.header("Sistemas y Accesos de Seguridad")
    st.subheader("Cerraduras y Accesos Perimetrales")
    img_puertas = st.file_uploader("Subir foto de Accesos/Esclusas", type=["jpg", "jpeg", "png"], key="puertas")
    detalles_puertas = st.text_area("Descripción de accesos y puertas", "Puerta principal para ingresar a la edificación es de metal...")
    
    st.subheader("Monitoreo de Video Vigilancia (CCTV)")
    num_camaras = st.number_input("Número de cámaras digitales IP", min_value=0, value=14)
    tiempo_respaldo = st.text_input("Tiempo de conservación de respaldos", "Superior a los 90 días")

with tabs[3]:
    st.header("Conclusiones y Responsables")
    conclusiones = st.text_area("Conclusiones del Análisis de Riesgo", "La amenaza delincuencial continúa en incremento...")
    
    st.subheader("Firma de Responsabilidad")
    col_f1, col_f2 = st.columns(2)
    with col_f1:
        nombre_responsable = st.text_input("Nombre del Supervisor de Seguridad", "BERMEO RUIZ JORGE MAURICIO")
        cedula_responsable = st.text_input("Número de Cédula", "1709065559")
    with col_f2:
        senescyt = st.text_input("Registro SENESCYT", "2196-2023-2686408")
        img_firma = st.file_uploader("Cargar Código QR / Firma Digital", type=["jpg", "jpeg", "png"], key="firma")

# --- COMPILADOR AUTOMÁTICO DE REPORTES ---
def generar_documento():
    doc = Document()
    
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    style = doc.styles['Normal']
    font = style.font
    font.name = 'Arial'
    font.size = Pt(11)
    
    p_header = doc.add_paragraph()
    p_header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run_h = p_header.add_run("ESTUDIO DE SEGURIDAD\n")
    run_h.bold = True
    run_h.font.color.rgb = RGBColor(0, 100, 80)
    
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run_t = p_title.add_run(f"{institucion}\n{agencia}\n")
    run_t.bold = True
    run_t.font.size = Pt(16)
    run_t.font.color.rgb = RGBColor(120, 160, 40)
    
    if img_fachada:
        doc.add_picture(io.BytesIO(img_fachada.read()), width=Inches(4.5))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph("\n")

    doc.add_heading("Datos de la instalación", level=2)
    table = doc.add_table(rows=6, cols=2)
    table.style = 'Table Grid'
    
    datos = [
        ("FECHA DE REALIZACIÓN", str(fecha_realizacion)),
        ("FECHA DE ACTUALIZACIÓN", str(fecha_actualizacion)),
        ("ACTUALIZADO POR", actualizado_por),
        ("DIRECCIÓN", direccion),
        ("TELÉFONOS", telefonos),
        ("EJECUTIVO DE CAJAS", ejecutivo_cajas)
    ]
    
    for i, (campo, valor) in enumerate(datos):
        row = table.rows[i]
        row.cells[0].text = campo
        row.cells[0].paragraphs[0].runs[0].font.bold = True
        shading_elm = parse_xml(r'<w:shd {} w:fill="F2F2F2"/>'.format(nsdecls('w')))
        row.cells[0]._tc.get_or_add_tcPr().append(shading_elm)
        row.cells[1].text = valor

    doc.add_page_break()

    doc.add_heading("1. DESCRIPCIÓN DE LA EDIFICACIÓN", level=1)
    doc.add_paragraph(tipo_construccion)
    
    if img_croquis:
        doc.add_heading("Coordenadas y Ubicación Geográfica", level=2)
        doc.add_picture(io.BytesIO(img_croquis.read()), width=Inches(4))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_coords = doc.add_paragraph()
        p_coords.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_coords.add_run(f"Latitud: {latitud}      Longitud: {longitud}").bold = True

    doc.add_heading("2. ACCESOS Y SISTEMAS ELECTRÓNICOS DE SEGURIDAD", level=1)
    doc.add_paragraph(detalles_puertas)
    
    if img_puertas:
        doc.add_picture(io.BytesIO(img_puertas.read()), width=Inches(3.5))
        doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
        
    p_cctv = doc.add_paragraph()
    p_cctv.add_run(f"La instalación cuenta con un Circuito Cerrado de Televisión con ")
    p_cctv.add_run(f"{num_camaras} cámaras digitales IP. ").bold = True
    p_cctv.add_run(f"Los respaldos de video se conservan en un lapso {tiempo_respaldo}.")

    doc.add_heading("3. CONCLUSIONES Y RESPONSABILIDADES", level=1)
    doc.add_paragraph(conclusiones)
    
    doc.add_paragraph("\n\nFIRMAS DE RESPONSABILIDAD")
    f_table = doc.add_table(rows=3, cols=2)
    f_table.style = 'Table Grid'
    
    f_table.rows[0].cells[0].text = "CARGO / DESCRIPCIÓN"
    f_table.rows[0].cells[1].text = "RESPONSABLE"
    for cell in f_table.rows[0].cells:
        cell.paragraphs[0].runs[0].font.bold = True
        shd = parse_xml(r'<w:shd {} w:fill="D9EAD3"/>'.format(nsdecls('w')))
        cell._tc.get_or_add_tcPr().append(shd)
        
    f_table.rows[1].cells[0].text = "SUPERVISOR DE SEGURIDAD"
    f_table.rows[1].cells[1].text = f"{nombre_responsable}\nC.I: {cedula_responsable}\nReg. SENESCYT: {senescyt}"
    
    f_table.rows[2].cells[0].text = "FIRMA / VALIDACIÓN ELECTRÓNICA"
    if img_firma:
        cell_firma = f_table.rows[2].cells[1]
        p_f = cell_firma.paragraphs[0]
        run_f = p_f.add_run()
        run_f.add_picture(io.BytesIO(img_firma.read()), width=Inches(1.5))
        
    target_stream = io.BytesIO()
    doc.save(target_stream)
    target_stream.seek(0)
    return target_stream

# --- PROCESO DE GENERACIÓN Y DESCARGA ---
st.markdown("---")
if st.button("🚀 Procesar e Imprimir Estudio de Seguridad"):
    with st.spinner("Compilando textos, formateando tablas e integrando imágenes..."):
        documento_listo = generar_documento()
        st.success("¡Informe generado exitosamente!")
        st.download_button(
            label="💾 Descargar Reporte Completo (.docx)",
            data=documento_listo,
            file_name=f"Estudio_Seguridad_{agencia.replace(' ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )