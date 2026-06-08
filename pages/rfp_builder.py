import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv
import os
import io
import re
import json
import pandas as pd
from docx import Document
from docx.shared import Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

load_dotenv()
client = OpenAI(api_key=os.getenv("OPENAI_API_KEY"))

st.set_page_config(
    page_title="RFP Builder — Procurement Suite",
    page_icon="📋",
    layout="wide"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Fraunces:ital,wght@0,300;0,700;0,900;1,300;1,700&family=DM+Sans:wght@300;400;500&family=DM+Mono:wght@400;500&display=swap');

/* ── SUITE TOKENS ── */
:root {
  --bg:         #F7F8FA;
  --bg-card:    #FFFFFF;
  --bg-subtle:  #EEF1F7;
  --border:     #D6D9E0;
  
  --accent:     #1A56DB;
  --accent-light: rgba(26,86,219,0.08);
  --text:       #1A2233;
  --muted:      #6B7A94;
  --success:    #198754;
  --warning:    #FD7E14;
  --danger:     #DC3545;
}

/* ── RESET / LAYOUT ── */
*, *::before, *::after { box-sizing: border-box; }
.stApp { background: var(--bg) !important; }
.block-container { padding-top: 1rem !important; padding-bottom: 3rem !important; }
header[data-testid="stHeader"] { height: 0 !important; min-height: 0 !important; background: transparent !important; }
[data-testid="stToolbar"] { display: none !important; }
footer { display: none !important; }
section[data-testid="stSidebar"] { background: var(--bg-card) !important; border-right: 1px solid var(--border) !important; }

/* ── TYPOGRAPHY ── */
body, .stMarkdown, .stText { font-family: 'DM Sans', sans-serif !important; color: var(--text) !important; }

/* ── SECTION LABEL ── */
.ps-label {
  font-family: 'DM Mono', monospace;
  font-size: 11px; color: var(--accent);
  letter-spacing: 0.12em; text-transform: uppercase;
  font-weight: 600; margin-bottom: 6px;
}

/* ── CARDS ── */
.ps-card {
  background: var(--bg-card);
  border: 1px solid var(--border);
  border-radius: 12px;
  padding: 24px;
}
.ps-card:hover {
  border-color: rgba(26,86,219,0.35);
  box-shadow: 0 4px 16px rgba(26,86,219,0.08);
}

/* ── STATUS BOXES ── */
.ps-box-info    { background: var(--bg-subtle); border-left: 4px solid var(--accent);   border-radius: 0 8px 8px 0; padding: 16px 20px; font-size: 14px; color: var(--text); line-height: 1.7; margin: 12px 0; }
.ps-box-success { background: #E8F5E9;           border-left: 4px solid var(--success);  border-radius: 0 8px 8px 0; padding: 16px 20px; font-size: 14px; color: var(--text); line-height: 1.7; margin: 12px 0; }
.ps-box-warning { background: #FFF8E1;           border-left: 4px solid var(--warning);  border-radius: 0 8px 8px 0; padding: 16px 20px; font-size: 14px; color: var(--text); line-height: 1.7; margin: 12px 0; }
.ps-box-danger  { background: #FFF0F0;           border-left: 4px solid var(--danger);   border-radius: 0 8px 8px 0; padding: 16px 20px; font-size: 14px; color: var(--text); line-height: 1.7; margin: 12px 0; }

/* ── RISK ITEMS ── */
.ps-risk       { background: #FFF8E1; border: 1px solid #FFE082; border-radius: 8px; padding: 12px 16px; margin-bottom: 6px; font-size: 13px; }
.ps-risk.ok    { background: #E8F5E9; border-color: #A5D6A7; }
.ps-risk.crit  { background: #FFF0F0; border-color: #FFCDD2; }

/* ── METHOD CARD (import confirmation) ── */
.ps-method-card { background: #E8F5E9; border: 1px solid #A5D6A7; border-radius: 12px; padding: 18px 22px; margin-bottom: 16px; }
.ps-method-stat { display: inline-flex; align-items: center; gap: 6px; background: #fff; border: 1px solid #C8E6C9; border-radius: 6px; padding: 4px 11px; margin: 0 6px 4px 0; font-family: 'DM Mono', monospace; font-size: 12px; color: #2E7D32; }

/* ── IMPORT OPTIONS ── */
.ps-import-primary   { background: var(--bg-card); border: 2px solid var(--accent); border-radius: 12px; padding: 22px; margin-bottom: 10px; }
.ps-import-secondary { background: var(--bg);      border: 1px solid var(--border);  border-radius: 12px; padding: 18px; margin-bottom: 10px; }
.ps-badge     { font-family: 'DM Mono', monospace; font-size: 10px; letter-spacing: 0.1em; text-transform: uppercase; padding: 3px 8px; border-radius: 4px; margin-bottom: 8px; display: inline-block; }
.ps-badge-rec { background: #E8F5E9; color: #2E7D32; }
.ps-badge-adv { background: var(--bg); color: var(--muted); }

/* ── KPI CARDS ── */
.kpi-winner { background: #E8F5E9; border: 2px solid var(--success); border-radius: 14px; padding: 24px; text-align: center; box-shadow: 0 4px 16px rgba(25,135,84,0.12); }
.kpi-second { background: #FFF8E1; border: 2px solid var(--warning); border-radius: 14px; padding: 20px; text-align: center; }
.kpi-normal { background: var(--bg-card); border: 1px solid var(--border); border-radius: 14px; padding: 20px; text-align: center; }
.kpi-desc   { background: #FFF0F0; border: 2px solid var(--danger);  border-radius: 14px; padding: 20px; text-align: center; }
.kpi-empty  { background: var(--bg); border: 1px solid var(--border); border-radius: 14px; padding: 20px; text-align: center; opacity: 0.7; }

/* ── OUTPUT BOX (RFP preview) ── */
.rfp-preview {
  background: var(--bg-card); border: 1px solid var(--border); border-radius: 10px;
  padding: 32px 40px; font-family: 'Georgia', serif; font-size: 14px;
  line-height: 1.8; color: var(--text); max-height: 620px; overflow-y: auto;
}

/* ── COUNTER / META BOX ── */
.ps-counter {
  background: var(--bg); border: 1px solid var(--border); border-radius: 8px;
  padding: 10px 16px; font-size: 13px; color: var(--muted); text-align: center;
}

/* ── DIVIDERS ── */
hr { border-color: var(--border) !important; }

/* ── BUTTONS ── */
.stButton > button {
  font-family: 'DM Sans', sans-serif !important;
  font-weight: 600 !important; font-size: 14px !important;
  border-radius: 8px !important; transition: all 0.2s !important;
}
[data-testid="baseButton-primary"] { background: var(--accent) !important; color: #fff !important; border: none !important; }
[data-testid="baseButton-primary"]:hover { background: #1648c0 !important; box-shadow: 0 4px 14px rgba(26,86,219,0.28) !important; }
[data-testid="baseButton-secondary"] { background: var(--bg-card) !important; color: var(--text) !important; border: 1.5px solid var(--border) !important; }
[data-testid="baseButton-secondary"]:hover { border-color: var(--accent) !important; color: var(--accent) !important; }

/* ── DOWNLOAD BUTTON ── */
.stDownloadButton > button { background: var(--bg-card) !important; color: var(--accent) !important; border: 1.5px solid var(--accent) !important; font-weight: 600 !important; font-family: 'DM Sans', sans-serif !important; border-radius: 8px !important; }
.stDownloadButton > button:hover { background: var(--accent) !important; color: #fff !important; }
</style>""", unsafe_allow_html=True)

# ── ESTADO ────────────────────────────────────────────────────────
for k,v in [("rfp_builder_rfp",""),("rfp_builder_criterios",[]),
            ("rfp_builder_req",[]),("rfp_builder_datos",{}),
            ("rfp_builder_generaciones",0)]:
    if k not in st.session_state: st.session_state[k]=v

MAX_GEN = 3

# ── NAV ───────────────────────────────────────────────────────────
col_nav1, col_nav2, col_nav3 = st.columns([1,6,1])
with col_nav1:
    if st.button("← Inicio"):
        st.switch_page("app.py")
with col_nav3:
    if st.button("Evaluator →"):
        st.switch_page("pages/supplier_evaluator.py")

st.divider()

# ── HEADER ────────────────────────────────────────────────────────
st.markdown('<div class="ps-label">Módulo 01</div>', unsafe_allow_html=True)
st.title("📋 RFP Builder")
st.caption("Diseña tu licitación: genera la RFP, define criterios y exporta la metodología lista para Ariba o Coupa")

# ── SIDEBAR ───────────────────────────────────────────────────────
with st.sidebar:
    st.markdown("**📋 RFP Builder**")
    st.divider()
    st.markdown("""
    **Output de este módulo:**
    - 📄 Documento RFP completo
    - ✅ Requisitos obligatorios
    - 📊 Criterios de evaluación
    - 📥 Word + Excel para Ariba/Coupa
    """)
    st.divider()
    restantes = MAX_GEN - st.session_state.rfp_builder_generaciones
    color = "#198754" if restantes > 1 else "#fd7e14" if restantes == 1 else "#dc3545"
    st.markdown(f"""
    <div class="ps-counter">
        Generaciones disponibles<br/>
        <strong style="font-size:22px;color:{color}">{restantes}</strong> de {MAX_GEN}
    </div>
    """, unsafe_allow_html=True)
    if restantes == 0:
        st.warning("Límite demo alcanzado.")
        st.markdown("[✉️ Contactar](mailto:dcdiedrichs@gmail.com)")
    st.divider()
    st.markdown("**Secciones opcionales**")
    inc_visita         = st.toggle("Visita a terreno",          value=False)
    inc_garantias      = st.toggle("Garantías y seguros",       value=True)
    inc_sostenibilidad = st.toggle("Sostenibilidad / ESG",      value=False)
    inc_sla            = st.toggle("Niveles de servicio (SLA)", value=True)
    inc_referencias    = st.toggle("Referencias de clientes",   value=True)
    st.divider()
    tono = st.radio("Tono", options=["Formal estricto","Formal amigable"], index=1)
    st.divider()
    st.caption("RFP Builder v1.0")

st.divider()

# ── FORMULARIO ────────────────────────────────────────────────────
col1, col2 = st.columns(2)

with col1:
    st.subheader("📝 Información del proyecto")
    nombre_proyecto = st.text_input("Nombre del proyecto",
        placeholder="Ej: Servicio de Transporte Corporativo 2025")
    categoria = st.selectbox("Categoría de compra", [
        "Seleccionar...", "IT y Tecnología", "Software y Licencias",
        "Marketing y Publicidad", "Logística y Distribución",
        "Facilities y Servicios Generales",
        "MRO (Mantenimiento, Reparación y Operaciones)",
        "Recursos Humanos", "Consultoría", "Transporte",
        "Construcción y Obras", "Otra"])
    descripcion = st.text_area("Descripción de la necesidad",
        placeholder="Ej: Necesitamos contratar transporte diario para 1.500 colaboradores...",
        height=130)
    objetivos = st.text_area("Objetivos del proyecto",
        placeholder="Ej:\n- Reducir costos en 15%\n- Mejorar puntualidad al 95%", height=100)

with col2:
    st.subheader("⚙️ Parámetros del proceso")
    presupuesto = st.selectbox("Presupuesto estimado (USD)", [
        "Seleccionar...", "Menor a USD 50.000", "USD 50.000 – 250.000",
        "USD 250.000 – 1.000.000", "Mayor a USD 1.000.000"])
    duracion = st.selectbox("Duración esperada del contrato", [
        "Seleccionar...", "Compra puntual", "1 año", "2 años", "3 años", "Más de 3 años"])
    pais = st.selectbox("País", [
        "Seleccionar...", "Chile", "Perú", "Colombia", "Argentina",
        "México", "Brasil", "Ecuador", "Uruguay", "Paraguay", "Otro"])
    rango_prov = st.radio("Proveedores a invitar",
        ["2 a 3", "4 a 6", "Más de 6"], horizontal=True)
    if rango_prov == "2 a 3":     num_prov = st.slider("¿Cuántos?", 2, 3, 3)
    elif rango_prov == "4 a 6":   num_prov = st.slider("¿Cuántos?", 4, 6, 5)
    else:                          num_prov = st.number_input("¿Cuántos?", 7, 15, 8)
    fecha_respuesta = st.date_input("Fecha límite de respuesta")
    requisitos_especiales = st.text_area("Requisitos especiales",
        placeholder="Ej: ISO 9001, experiencia minería, cobertura regional...", height=80)

st.divider()

generar = st.button("✨ Generar RFP con IA", type="primary",
    use_container_width=True, disabled=(restantes == 0))

if generar:
    errores = []
    if not nombre_proyecto.strip():     errores.append("Nombre del proyecto")
    if categoria == "Seleccionar...":   errores.append("Categoría")
    if not descripcion.strip():         errores.append("Descripción")
    if not objetivos.strip():           errores.append("Objetivos")
    if presupuesto == "Seleccionar...": errores.append("Presupuesto")
    if duracion == "Seleccionar...":    errores.append("Duración")
    if pais == "Seleccionar...":        errores.append("País")
    if errores:
        st.warning(f"⚠️ Completa: {', '.join(errores)}")
        st.stop()

    secciones = []
    if inc_visita:         secciones.append("Visita a terreno obligatoria")
    if inc_garantias:      secciones.append("Garantías y seguros requeridos")
    if inc_sostenibilidad: secciones.append("Compromisos de sostenibilidad y ESG")
    if inc_sla:            secciones.append("Niveles de servicio (SLA) con penalidades")
    if inc_referencias:    secciones.append("Referencias de clientes anteriores")

    prompt_rfp = f"""
Eres un Category Manager senior con 15 años de experiencia en Procurement en Latinoamérica.
Redacta una RFP profesional, específica y lista para enviar a proveedores.

DATOS:
- Nombre: {nombre_proyecto} | Categoría: {categoria} | País: {pais}
- Descripción: {descripcion}
- Objetivos: {objetivos}
- Presupuesto: {presupuesto} USD | Duración: {duracion}
- Proveedores: {num_prov} | Fecha límite: {fecha_respuesta}
- Requisitos especiales: {requisitos_especiales if requisitos_especiales.strip() else "Ninguno"}
- Secciones adicionales: {", ".join(secciones) if secciones else "Ninguna"}
- Tono: {tono}

REGLAS: NUNCA uses placeholders genéricos. Si falta un dato escribe [Definir por el comprador].

ESTRUCTURA:
## 1. Antecedentes y contexto
## 2. Objeto de la licitación
## 3. Alcance del servicio
## 4. Requisitos técnicos mínimos
## 5. Requisitos del oferente
### 5.1 Requisitos obligatorios (eliminatorios)
### 5.2 Antecedentes y experiencia requerida
## 6. Criterios de evaluación
## 7. Estructura de la propuesta económica
{"## 8. Niveles de servicio (SLA)" if inc_sla else ""}
{"## 9. Garantías y seguros" if inc_garantias else ""}
{"## 10. Visita a terreno" if inc_visita else ""}
{"## 11. Compromisos de sostenibilidad" if inc_sostenibilidad else ""}
{"## 12. Referencias de clientes" if inc_referencias else ""}
## {8+len(secciones)}. Cronograma del proceso
## {9+len(secciones)}. Condiciones generales y confidencialidad
"""

    prompt_criterios = f"""
Experto en evaluación de proveedores para {categoria} en {pais}.
Licitación: {descripcion} | Presupuesto: {presupuesto} | Duración: {duracion}
Requisitos especiales: {requisitos_especiales if requisitos_especiales.strip() else "Ninguno"}

Separa completamente requisitos obligatorios y criterios evaluables.

Responde SOLO con JSON válido:
{{
  "requisitos_obligatorios": [
    {{"requisito": "Nombre", "descripcion": "Cómo se verifica"}}
  ],
  "criterios": [
    {{"criterio": "Nombre", "peso": 30, "descripcion": "Qué y cómo se evalúa"}}
  ]
}}

- 3 a 5 requisitos obligatorios reales para {categoria} en {pais}
- 5 a 7 criterios evaluables, pesos suman exactamente 100
- Criterios específicos para {categoria}
- Requisitos obligatorios NO aparecen como criterios evaluables
"""

    with st.spinner("Generando RFP con IA..."):
        resp_rfp = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role":"system","content":f"Category Manager senior experto en {categoria}. NUNCA uses placeholders. Responde en español."},
                {"role":"user","content":prompt_rfp}],
            temperature=0.3, max_tokens=4000)

        resp_crit = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role":"system","content":"Responde SOLO con JSON válido. Sin texto adicional."},
                {"role":"user","content":prompt_criterios}],
            temperature=0.1, max_tokens=1000)

    rfp_texto = resp_rfp.choices[0].message.content
    crit_raw  = re.sub(r"```json|```","",resp_crit.choices[0].message.content).strip()

    try:
        data             = json.loads(crit_raw)
        criterios        = data.get("criterios",[])
        req_obligatorios = data.get("requisitos_obligatorios",[])
    except Exception:
        criterios        = [{"criterio":"Experiencia","peso":25,"descripcion":"Años y casos similares"},
                            {"criterio":"Propuesta técnica","peso":30,"descripcion":"Calidad de la solución"},
                            {"criterio":"Precio","peso":25,"descripcion":"Competitividad"},
                            {"criterio":"SLA","peso":10,"descripcion":"Niveles de servicio"},
                            {"criterio":"Solidez financiera","peso":10,"descripcion":"Capacidad financiera"}]
        req_obligatorios = [{"requisito":"Personería jurídica","descripcion":"Escritura y RUT vigentes"}]

    st.session_state.rfp_builder_rfp        = rfp_texto
    st.session_state.rfp_builder_criterios  = criterios
    st.session_state.rfp_builder_req        = req_obligatorios
    st.session_state.rfp_builder_generaciones += 1
    st.session_state.rfp_builder_datos      = {
        "nombre":nombre_proyecto,"categoria":categoria,"pais":pais,
        "presupuesto":presupuesto,"duracion":duracion,
        "fecha":str(fecha_respuesta),"num_prov":num_prov,
    }
    st.rerun()

# ── RESULTADO ─────────────────────────────────────────────────────
if st.session_state.rfp_builder_rfp:
    st.divider()
    datos            = st.session_state.rfp_builder_datos
    criterios        = st.session_state.rfp_builder_criterios
    req_obligatorios = st.session_state.rfp_builder_req
    num_prov         = datos.get("num_prov",3)
    prov_cols        = [f"Proveedor {chr(65+i)}" for i in range(num_prov)]

    col_h1, col_h2 = st.columns([3,1])
    with col_h1:
        st.subheader(f"📄 {datos.get('nombre','RFP Generada')}")
        st.caption(f"{datos.get('categoria','')} · {datos.get('pais','')} · {datos.get('presupuesto','')} · {datos.get('duracion','')}")
    with col_h2:
        st.markdown(f'<div class="ps-counter">Usadas: <strong>{st.session_state.rfp_builder_generaciones}</strong> / {MAX_GEN}</div>',
            unsafe_allow_html=True)

    tab1, tab2, tab3 = st.tabs(["📄 Documento RFP","📊 Metodología de evaluación","📥 Exportar"])

    # ── TAB 1: RFP ────────────────────────────────────────────────
    with tab1:
        rfp_html = st.session_state.rfp_builder_rfp.replace("\n","<br/>")
        st.markdown(f'<div class="rfp-preview">{rfp_html}</div>', unsafe_allow_html=True)

    # ── TAB 2: METODOLOGÍA ────────────────────────────────────────
    with tab2:
        st.markdown('<div class="ps-label">Requisitos obligatorios</div>', unsafe_allow_html=True)
        st.caption("Estos requisitos son de cumplimiento obligatorio. Un proveedor que no los cumpla queda descalificado.")

        df_req = pd.DataFrame([{"Requisito":r.get("requisito",""),"Descripción / Cómo verificar":r.get("descripcion","")}
                                for r in req_obligatorios])
        st.dataframe(df_req, use_container_width=True, hide_index=True)

        st.divider()
        st.markdown('<div class="ps-label">Criterios de evaluación</div>', unsafe_allow_html=True)
        st.caption("Criterios puntuables (0-100). Los pesos suman 100%.")

        df_crit = pd.DataFrame([{"Criterio":c.get("criterio",""),"Peso (%)":c.get("peso",0),
                                  "Descripción":c.get("descripcion","")} for c in criterios])
        st.dataframe(df_crit, use_container_width=True, hide_index=True)

        total_peso = sum(c.get("peso",0) for c in criterios)
        if total_peso == 100:
            st.success(f"✅ Los pesos suman exactamente 100%")
        else:
            st.warning(f"⚠️ Los pesos suman {total_peso}% — revisa la distribución")

        st.divider()
        st.markdown("""
        <div class="ps-box-info">
            <strong>💡 Próximo paso</strong><br/>
            Exporta los documentos, publica la RFP en tu plataforma de sourcing (Ariba, Coupa, etc.)
            y recibe las propuestas. Cuando tengas las ofertas, usa el
            <strong>Supplier Evaluator</strong> para comparar y adjudicar.
        </div>
        """, unsafe_allow_html=True)

        if st.button("→ Ir al Supplier Evaluator", use_container_width=True):
            # Pasar metodología al evaluador
            st.session_state.eval_criterios_importados = criterios
            st.session_state.eval_req_importados       = req_obligatorios
            st.session_state.eval_datos_importados     = datos
            st.switch_page("pages/supplier_evaluator.py")

    # ── TAB 3: EXPORTAR ───────────────────────────────────────────
    with tab3:
        st.markdown("**Descarga los documentos del proceso**")
        st.caption("El Excel incluye la matriz vacía lista para completar con los puntajes de cada proveedor.")
        col_e1, col_e2, col_e3 = st.columns(3)

        with col_e1:
            def shade_cell(cell, hex_color):
                tc=cell._tc; tcPr=tc.get_or_add_tcPr()
                shd=OxmlElement('w:shd')
                shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
                shd.set(qn('w:fill'),hex_color); tcPr.append(shd)

            def generar_rfp_word(rfp_texto, criterios, req_obligatorios, datos):
                doc = Document()
                h0=doc.add_heading(datos.get("nombre","RFP"),0)
                h0.alignment=WD_ALIGN_PARAGRAPH.CENTER
                doc.add_paragraph()
                tm=doc.add_table(rows=5,cols=2); tm.style="Table Grid"
                for i,(k,v) in enumerate([
                    ("Categoría",datos.get("categoria","")),("País",datos.get("pais","")),
                    ("Presupuesto",datos.get("presupuesto","")),("Duración",datos.get("duracion","")),
                    ("Fecha límite",datos.get("fecha","")),
                ]):
                    tm.rows[i].cells[0].text=k; tm.rows[i].cells[1].text=v
                    r=tm.rows[i].cells[0].paragraphs[0].runs
                    if r: r[0].bold=True
                doc.add_page_break()

                for linea in rfp_texto.split("\n"):
                    linea=linea.strip()
                    if not linea: doc.add_paragraph(); continue
                    if linea.startswith("## "): doc.add_heading(linea[3:],level=1)
                    elif linea.startswith("### "): doc.add_heading(linea[4:],level=2)
                    elif linea.startswith("- ") or linea.startswith("• "): doc.add_paragraph(linea.lstrip("-• "),style="List Bullet")
                    elif re.match(r'^\d+\.',linea): doc.add_paragraph(linea,style="List Number")
                    elif linea.startswith("**") and linea.endswith("**"):
                        p=doc.add_paragraph(); p.add_run(linea.strip("**")).bold=True
                    else: doc.add_paragraph(linea)

                doc.add_page_break()
                doc.add_heading("Anexo: Metodología de Evaluación",level=1)
                doc.add_heading("Requisitos Obligatorios",level=2)
                tbl_r=doc.add_table(rows=1+len(req_obligatorios),cols=2); tbl_r.style="Table Grid"
                for j,h in enumerate(["Requisito","Descripción / Cómo verificar"]):
                    tbl_r.rows[0].cells[j].text=h
                    shade_cell(tbl_r.rows[0].cells[j],"1A56DB")
                    r_=tbl_r.rows[0].cells[j].paragraphs[0].runs
                    if r_: r_[0].bold=True; r_[0].font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
                for i,r in enumerate(req_obligatorios):
                    tbl_r.rows[i+1].cells[0].text=r.get("requisito","")
                    tbl_r.rows[i+1].cells[1].text=r.get("descripcion","")

                doc.add_paragraph()
                doc.add_heading("Criterios de Evaluación",level=2)
                tbl_c=doc.add_table(rows=1+len(criterios)+1,cols=3); tbl_c.style="Table Grid"
                for j,h in enumerate(["Criterio","Peso (%)","Descripción"]):
                    tbl_c.rows[0].cells[j].text=h
                    shade_cell(tbl_c.rows[0].cells[j],"1A56DB")
                    r_=tbl_c.rows[0].cells[j].paragraphs[0].runs
                    if r_: r_[0].bold=True; r_[0].font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
                for i,c in enumerate(criterios):
                    tbl_c.rows[i+1].cells[0].text=c.get("criterio","")
                    tbl_c.rows[i+1].cells[1].text=str(c.get("peso",""))
                    tbl_c.rows[i+1].cells[2].text=c.get("descripcion","")
                tbl_c.rows[-1].cells[0].text="TOTAL"
                tbl_c.rows[-1].cells[1].text=str(sum(c.get("peso",0) for c in criterios))
                r_=tbl_c.rows[-1].cells[0].paragraphs[0].runs
                if r_: r_[0].bold=True

                buf=io.BytesIO(); doc.save(buf); buf.seek(0); return buf

            word_buf=generar_rfp_word(
                st.session_state.rfp_builder_rfp,criterios,req_obligatorios,datos)
            st.download_button("📄 Descargar RFP (Word)",data=word_buf,
                file_name=f"RFP_{datos.get('nombre','').replace(' ','_')}.docx",
                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                use_container_width=True)

        with col_e2:
            def generar_matriz_excel(criterios, req_obligatorios, datos, num_prov):
                wb=openpyxl.Workbook()

                # ── Hoja 1: Instrucciones ──────────────────────────
                ws0=wb.active; ws0.title="Instrucciones"
                azul=PatternFill("solid",fgColor="1A56DB")
                azul_cl=PatternFill("solid",fgColor="EEF0F7")
                fw=Font(bold=True,color="FFFFFF",size=11)
                fb=Font(bold=True,color="1A2233",size=10)
                fn=Font(color="1A2233",size=10)
                bdr=Border(left=Side(style="thin",color="DDE2ED"),right=Side(style="thin",color="DDE2ED"),
                           top=Side(style="thin",color="DDE2ED"),bottom=Side(style="thin",color="DDE2ED"))
                center=Alignment(horizontal="center",vertical="center")
                left=Alignment(horizontal="left",vertical="center",wrap_text=True)

                ws0.merge_cells("A1:C1")
                ws0["A1"]="Instrucciones de uso"
                ws0["A1"].font=Font(bold=True,color="1A2233",size=13)
                ws0["A1"].fill=azul_cl; ws0.row_dimensions[1].height=28

                pasos=[
                    ("Paso 1","Usa la hoja 'Requisitos Obligatorios' para verificar si cada proveedor cumple o no cumple cada requisito."),
                    ("Paso 2","Un proveedor que no cumple cualquier requisito obligatorio queda descalificado y no se evalúa."),
                    ("Paso 3","Para los proveedores que sí cumplen, usa la hoja 'Matriz de Evaluación' para ingresar puntajes (0-100)."),
                    ("Paso 4","Los puntajes ponderados se calculan automáticamente. El ranking se genera en la hoja 'Ranking'."),
                    ("Paso 5","Cuando tengas todos los puntajes, sube el archivo al Supplier Evaluator para obtener el informe ejecutivo."),
                ]
                for i,(paso,desc) in enumerate(pasos,2):
                    ws0.cell(row=i,column=1,value=paso).font=fb
                    ws0.cell(row=i,column=2,value=desc).font=fn
                    ws0.cell(row=i,column=2).alignment=left
                    ws0.row_dimensions[i].height=20
                ws0.column_dimensions["A"].width=12; ws0.column_dimensions["B"].width=60

                # ── Hoja 2: Requisitos Obligatorios ───────────────
                prov_cols=[f"Proveedor {chr(65+i)}" for i in range(num_prov)]
                ws1=wb.create_sheet("Requisitos Obligatorios")
                verde_cl=PatternFill("solid",fgColor="E8F5E9")
                rojo_cl=PatternFill("solid",fgColor="FFF0F0")

                ws1.merge_cells(f"A1:{get_column_letter(2+num_prov)}1")
                ws1["A1"]="Verificación de Requisitos Obligatorios — "+datos.get("nombre","")
                ws1["A1"].font=Font(bold=True,color="1A2233",size=13)
                ws1["A1"].fill=azul_cl; ws1.row_dimensions[1].height=28

                for j,h in enumerate(["Requisito","Descripción / Verificación"]+prov_cols,1):
                    c=ws1.cell(row=3,column=j,value=h)
                    c.fill=azul; c.font=fw; c.alignment=center; c.border=bdr
                ws1.row_dimensions[3].height=22

                for i,r in enumerate(req_obligatorios):
                    rn=4+i
                    ws1.cell(row=rn,column=1,value=r.get("requisito","")).font=fb
                    ws1.cell(row=rn,column=1).border=bdr
                    ws1.cell(row=rn,column=2,value=r.get("descripcion","")).font=fn
                    ws1.cell(row=rn,column=2).alignment=left; ws1.cell(row=rn,column=2).border=bdr
                    for k in range(num_prov):
                        c=ws1.cell(row=rn,column=3+k,value="✓ Cumple")
                        c.fill=verde_cl; c.font=Font(bold=True,color="198754",size=10)
                        c.alignment=center; c.border=bdr
                    ws1.row_dimensions[rn].height=18

                ws1.column_dimensions["A"].width=28; ws1.column_dimensions["B"].width=40
                for k in range(num_prov): ws1.column_dimensions[get_column_letter(3+k)].width=14

                ws1.cell(row=4+len(req_obligatorios)+1,column=1,
                    value="Cambia '✓ Cumple' por '✗ No cumple' para los proveedores que no acrediten el requisito."
                    ).font=Font(italic=True,color="6B7A94",size=9)

                # ── Hoja 3: Matriz de Evaluación ──────────────────
                gris=PatternFill("solid",fgColor="F5F7FB")
                blanco=PatternFill("solid",fgColor="FFFFFF")
                ws2=wb.create_sheet("Matriz de Evaluación")

                ncols=4+num_prov+1
                ws2.merge_cells(f"A1:{get_column_letter(ncols)}1")
                ws2["A1"]="Matriz de Evaluación — "+datos.get("nombre","")
                ws2["A1"].font=Font(bold=True,color="1A2233",size=13)
                ws2["A1"].fill=azul_cl; ws2.row_dimensions[1].height=28

                ws2.merge_cells(f"A2:{get_column_letter(ncols)}2")
                ws2["A2"]=f"{datos.get('categoria','')} · {datos.get('pais','')} · {datos.get('presupuesto','')} · {datos.get('duracion','')}"
                ws2["A2"].font=Font(color="6B7A94",size=9); ws2.row_dimensions[2].height=16

                headers=["#","Criterio","Peso (%)","Descripción"]+prov_cols+["Puntaje pond."]
                for j,h in enumerate(headers,1):
                    c=ws2.cell(row=4,column=j,value=h)
                    c.fill=azul; c.font=fw; c.alignment=center; c.border=bdr
                ws2.row_dimensions[4].height=22

                for i,cr in enumerate(criterios):
                    rn=5+i; fill=gris if i%2==0 else blanco
                    for j,v in enumerate([i+1,cr.get("criterio",""),cr.get("peso",0),cr.get("descripcion","")]+[None]*num_prov+[""],1):
                        cell=ws2.cell(row=rn,column=j,value=v)
                        cell.fill=fill; cell.font=fn; cell.border=bdr
                        cell.alignment=center if j!=4 else left
                    ws2.row_dimensions[rn].height=20

                pc=4+num_prov+1
                for i in range(len(criterios)):
                    rn=5+i; peso_ref=f"C{rn}"
                    scores=[f"{get_column_letter(5+k)}{rn}" for k in range(num_prov)]
                    formula=f'=IFERROR(AVERAGE({",".join(scores)})*{peso_ref}/100,"")'
                    cell=ws2.cell(row=rn,column=pc,value=formula)
                    cell.fill=azul_cl; cell.font=fb; cell.border=bdr; cell.alignment=center

                tr=5+len(criterios)
                for j in range(1,len(headers)+1):
                    ws2.cell(row=tr,column=j).fill=azul_cl; ws2.cell(row=tr,column=j).border=bdr
                ws2.cell(row=tr,column=2,value="TOTAL").font=fb
                ws2.cell(row=tr,column=3,value=sum(c.get("peso",0) for c in criterios)).font=fb
                ws2.cell(row=tr,column=3).alignment=center
                sr=[f"{get_column_letter(pc)}{5+i}" for i in range(len(criterios))]
                ws2.cell(row=tr,column=pc,value=f'=IFERROR(SUM({",".join(sr)}),"")')
                ws2.cell(row=tr,column=pc).font=fb; ws2.cell(row=tr,column=pc).alignment=center
                ws2.row_dimensions[tr].height=22

                anchos=[4,22,10,36]+[14]*num_prov+[16]
                for j,w in enumerate(anchos,1):
                    ws2.column_dimensions[get_column_letter(j)].width=w

                er=tr+2
                ws2.cell(row=er,column=1,value="Escala:").font=fb
                for k,txt in enumerate(["0=No cumple","25=Parcial","50=Con observaciones","75=Satisfactorio","100=Supera"],1):
                    ws2.cell(row=er+k,column=1,value=txt).font=Font(color="1A2233",size=9)
                ws2.cell(row=er+7,column=1,
                    value="Puntaje Final = (Puntaje obtenido × Peso) / 100"
                    ).font=Font(italic=True,color="6B7A94",size=9)

                # ── Hoja 4: Ranking (vacío, con fórmulas) ─────────
                ws3=wb.create_sheet("Ranking")
                ws3["A1"]="Ranking de Proveedores"
                ws3["A1"].font=Font(bold=True,color="1A2233",size=13)
                ws3["A1"].fill=azul_cl; ws3.row_dimensions[1].height=24
                for j,h in enumerate(["Proveedor","Puntaje Total","Estado"],1):
                    c=ws3.cell(row=3,column=j,value=h)
                    c.fill=azul; c.font=fw; c.alignment=center; c.border=bdr
                for k,p in enumerate(prov_cols):
                    rn=4+k
                    ws3.cell(row=rn,column=1,value=p).font=fb
                    ws3.cell(row=rn,column=1).border=bdr
                    total_col=get_column_letter(pc)
                    ws3.cell(row=rn,column=2,value=f"='Matriz de Evaluación'!{total_col}{tr}").font=fn
                    ws3.cell(row=rn,column=2).alignment=center; ws3.cell(row=rn,column=2).border=bdr
                    ws3.cell(row=rn,column=3,value="Pendiente").font=fn
                    ws3.cell(row=rn,column=3).alignment=center; ws3.cell(row=rn,column=3).border=bdr
                    ws3.row_dimensions[rn].height=18
                for j in range(1,4):
                    ws3.column_dimensions[get_column_letter(j)].width=[24,16,16][j-1]

                buf=io.BytesIO(); wb.save(buf); buf.seek(0); return buf

            excel_buf=generar_matriz_excel(criterios,req_obligatorios,datos,num_prov)
            st.download_button("📊 Descargar Matriz (Excel)",data=excel_buf,
                file_name=f"Metodologia_{datos.get('nombre','').replace(' ','_')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True)

        with col_e3:
            if st.session_state.rfp_builder_generaciones < MAX_GEN:
                if st.button("🔄 Regenerar", use_container_width=True):
                    for k in ["rfp_builder_rfp","rfp_builder_criterios","rfp_builder_req"]:
                        st.session_state[k]="" if k=="rfp_builder_rfp" else []
                    st.rerun()
            else:
                st.markdown("""
                <div style="text-align:center;padding:12px;font-size:13px;
                            color:#6b7a94;border:1px solid #dde2ed;border-radius:8px">
                    Límite alcanzado.<br/>
                    <a href="mailto:dcdiedrichs@gmail.com">Acceso completo</a>
                </div>""", unsafe_allow_html=True)