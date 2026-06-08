import streamlit as st
from openai import OpenAI
from dotenv import load_dotenv
import os, io, re, json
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

st.set_page_config(page_title="Supplier Evaluator — Procurement Suite", page_icon="📊", layout="wide")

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

for k,v in [("eval_criterios",[]),("eval_req",[]),("eval_datos",{}),("eval_puntajes",None),
            ("eval_num_prov",3),("eval_nombres_prov",{}),("eval_criterios_importados",None),
            ("eval_req_importados",None),("eval_datos_importados",None),
            ("eval_crit_manual",[]),("eval_req_manual",[])]:
    if k not in st.session_state: st.session_state[k]=v

BAFO_THRESHOLD=8

col_nav1,_,col_nav3=st.columns([1,6,1])
with col_nav1:
    if st.button("← Inicio"): st.switch_page("app.py")
with col_nav3:
    if st.button("RFP Builder →"): st.switch_page("pages/rfp_builder.py")

st.divider()
st.markdown('<div class="ps-label">Módulo 02</div>',unsafe_allow_html=True)
st.title("📊 Supplier Evaluator")
st.caption("Compara proveedores y genera la recomendación técnica para el comité.")

with st.sidebar:
    st.markdown("**📊 Supplier Evaluator**")
    st.divider()
    st.markdown("""**Flujo:**\n1. Importar metodología\n2. Verificar requisitos eliminatorios\n3. Ingresar puntajes\n4. Revisar análisis comparativo\n5. Exportar informe""")
    st.divider()
    st.caption("Supplier Evaluator v2.0")

st.divider()

# Import desde RFP Builder
if st.session_state.eval_criterios_importados and not st.session_state.eval_criterios:
    datos_imp=st.session_state.eval_datos_importados or {}
    crit_imp=st.session_state.eval_criterios_importados
    req_imp=st.session_state.eval_req_importados or []
    st.markdown(f"""<div class="ps-method-card"><div style="font-family:'DM Sans',sans-serif;font-weight:600;font-size:15px;color:#1a2233;margin-bottom:12px">✅ Metodología lista para usar</div><span class="ps-method-stat">📋 {len(req_imp)} requisitos eliminatorios</span><span class="ps-method-stat">📊 {len(crit_imp)} criterios evaluables</span><span class="ps-method-stat">⚖️ {sum(c.get('peso',0) for c in crit_imp)}%</span><div style="margin-top:10px;font-size:13px;color:#6b7a94">Proyecto: <strong>{datos_imp.get('nombre','—')}</strong></div></div>""",unsafe_allow_html=True)
    num_prov_imp=st.slider("¿Cuántos proveedores vas a evaluar?",2,15,3,key="slider_imp")
    if st.button("✅ Comenzar evaluación con esta metodología",type="primary",use_container_width=True):
        st.session_state.eval_criterios=crit_imp; st.session_state.eval_req=req_imp
        st.session_state.eval_datos=datos_imp; st.session_state.eval_num_prov=num_prov_imp
        st.session_state.eval_criterios_importados=None; st.session_state.eval_req_importados=None
        st.rerun()
    st.stop()

# Pantalla inicial
if not st.session_state.eval_criterios:
    st.subheader("¿Cómo quieres cargar la metodología?")
    st.caption("La metodología define qué se evalúa y con qué peso. Los puntajes de proveedores se completan en el siguiente paso.")

    st.markdown("""<div class="ps-import-primary"><span class="ps-badge ps-badge-rec">🟢 Recomendado</span><div class="option-title">Importar metodología de evaluación</div><div class="option-desc">Importa los requisitos eliminatorios, criterios y ponderaciones generados por el RFP Builder. Los puntajes de proveedores se completan posteriormente durante la evaluación.</div></div>""",unsafe_allow_html=True)

    archivo_xls=st.file_uploader("Sube el archivo Excel generado por el RFP Builder",type=["xlsx"],key="uploader_met")
    if archivo_xls:
        try:
            wb=openpyxl.load_workbook(archivo_xls,data_only=True)
            req_imp=[]; crit_imp=[]
            if "Requisitos Obligatorios" in wb.sheetnames:
                for row in wb["Requisitos Obligatorios"].iter_rows(min_row=4,values_only=True):
                    if row[0] and str(row[0]).strip() not in ["","Requisito"]:
                        req_imp.append({"requisito":str(row[0]).strip(),"descripcion":str(row[1]).strip() if row[1] else ""})
            if "Matriz de Evaluación" in wb.sheetnames:
                for row in wb["Matriz de Evaluación"].iter_rows(min_row=5,values_only=True):
                    if not row[1] or str(row[1]).strip() in ["","TOTAL","Criterio"]: continue
                    try: peso=int(float(str(row[2]).replace("%",""))) if row[2] else 0
                    except: peso=0
                    if peso>0: crit_imp.append({"criterio":str(row[1]).strip(),"peso":peso,"descripcion":str(row[3]).strip() if len(row)>3 and row[3] else ""})
            if crit_imp:
                total_p=sum(c["peso"] for c in crit_imp)
                st.markdown(f"""<div class="ps-method-card"><div style="font-family:'DM Sans',sans-serif;font-weight:600;font-size:15px;color:#1a2233;margin-bottom:12px">✅ Metodología importada correctamente</div><span class="ps-method-stat">📋 {len(req_imp)} requisitos eliminatorios</span><span class="ps-method-stat">📊 {len(crit_imp)} criterios evaluables</span><span class="ps-method-stat">⚖️ Ponderación total: {total_p}%</span></div>""",unsafe_allow_html=True)
                nombre_proy=st.text_input("Nombre del proyecto",placeholder="Ej: Transporte Corporativo 2025")
                num_prov_xl=st.slider("¿Cuántos proveedores vas a evaluar?",2,15,3)
                if st.button("✅ Comenzar evaluación",type="primary",use_container_width=True):
                    st.session_state.eval_criterios=crit_imp; st.session_state.eval_req=req_imp
                    st.session_state.eval_num_prov=num_prov_xl
                    st.session_state.eval_datos={"nombre":nombre_proy or "Evaluación de Proveedores"}
                    st.rerun()
            else: st.warning("No se encontraron criterios. Verifica que sea un Excel del RFP Builder.")
        except Exception as e: st.error(f"Error: {e}")

    st.divider()
    st.markdown("""<div class="ps-import-secondary"><span class="ps-badge ps-badge-adv">⚙ Opción avanzada</span><div class="option-title">Crear metodología manualmente</div><div class="option-desc">Para procesos donde no se usó el RFP Builder o cuando necesitas personalizar completamente los criterios.</div></div>""",unsafe_allow_html=True)

    with st.expander("Crear metodología manualmente"):
        nombre_eval=st.text_input("Nombre del proyecto",placeholder="Ej: Transporte Corporativo 2025",key="nombre_manual")
        num_prov_m=st.slider("¿Cuántos proveedores?",2,15,3,key="slider_manual")

        st.divider()

        # ── REQUISITOS: campo + botón agregar ─────────────────────
        st.markdown("**Requisitos eliminatorios**")
        st.caption("Agrega los requisitos de cumplimiento obligatorio (Sí/No). Un proveedor que no los cumpla quedará descalificado.")

        col_ri1, col_ri2 = st.columns([5,1])
        with col_ri1:
            nuevo_req = st.text_input("",placeholder="Ej: ISO 9001 vigente",key="input_nuevo_req",label_visibility="collapsed")
        with col_ri2:
            if st.button("+ Agregar",key="btn_add_req",use_container_width=True):
                if nuevo_req.strip():
                    st.session_state.eval_req_manual.append({"requisito":nuevo_req.strip()})
                    st.rerun()

        # Lista de requisitos agregados
        if st.session_state.eval_req_manual:
            st.markdown("<div style='margin-top:8px'>",unsafe_allow_html=True)
            for i,req in enumerate(st.session_state.eval_req_manual):
                col_rl1,col_rl2=st.columns([6,1])
                with col_rl1:
                    st.markdown(f"""<div style='background:#e8f5e9;border:1px solid #c8e6c9;border-radius:6px;padding:8px 14px;font-size:13px;color:#1a2233;margin-bottom:4px'>✓ {req.get("requisito","")}</div>""",unsafe_allow_html=True)
                with col_rl2:
                    if st.button("✕",key=f"del_req_{i}",help="Eliminar"):
                        st.session_state.eval_req_manual.pop(i); st.rerun()
            st.markdown("</div>",unsafe_allow_html=True)
        else:
            st.caption("_Aún no has agregado requisitos. Puedes continuar sin ellos._")

        st.divider()

        # ── CRITERIOS: campo + peso + botón agregar ───────────────
        st.markdown("**Criterios evaluables**")
        st.caption("Agrega los criterios con su peso (%). Los pesos deben sumar 100%.")

        col_ci1,col_ci2,col_ci3=st.columns([4,1,1])
        with col_ci1:
            nuevo_crit=st.text_input("",placeholder="Ej: Capacidad de flota",key="input_nuevo_crit",label_visibility="collapsed")
        with col_ci2:
            nuevo_peso=st.number_input("%",min_value=1,max_value=100,value=20,key="input_nuevo_peso",label_visibility="collapsed")
        with col_ci3:
            if st.button("+ Agregar",key="btn_add_crit",use_container_width=True):
                if nuevo_crit.strip():
                    st.session_state.eval_crit_manual.append({"criterio":nuevo_crit.strip(),"peso":nuevo_peso})
                    st.rerun()

        # Tabla de criterios agregados
        if st.session_state.eval_crit_manual:
            total_m=sum(c.get("peso",0) for c in st.session_state.eval_crit_manual)
            color_total="#198754" if total_m==100 else "#fd7e14" if total_m<100 else "#dc3545"

            st.markdown(f"""
            <div style='margin-top:8px;background:#fff;border:1px solid #dde2ed;border-radius:8px;overflow:hidden'>
                <div style='display:grid;grid-template-columns:1fr 80px 36px;background:#eef0f7;padding:8px 14px;font-family:DM Mono,monospace;font-size:11px;color:#6b7a94;text-transform:uppercase;letter-spacing:0.06em'>
                    <span>Criterio</span><span style='text-align:center'>Peso</span><span></span>
                </div>""",unsafe_allow_html=True)

            for i,crit in enumerate(st.session_state.eval_crit_manual):
                col_cl1,col_cl2,col_cl3=st.columns([5,1,1])
                with col_cl1:
                    st.markdown(f"""<div style='padding:8px 14px;font-size:13px;color:#1a2233;border-top:1px solid #f0f2f7'>{crit.get("criterio","")}</div>""",unsafe_allow_html=True)
                with col_cl2:
                    st.markdown(f"""<div style='padding:8px 0;font-size:13px;color:#1a56db;font-weight:600;text-align:center;border-top:1px solid #f0f2f7'>{crit.get("peso",0)}%</div>""",unsafe_allow_html=True)
                with col_cl3:
                    if st.button("✕",key=f"del_crit_{i}",help="Eliminar"):
                        st.session_state.eval_crit_manual.pop(i); st.rerun()

            st.markdown("</div>",unsafe_allow_html=True)
            st.markdown(f"""<div style='text-align:right;font-size:13px;font-weight:600;color:{color_total};margin-top:6px'>Total: {total_m}% {"✅" if total_m==100 else "— debe ser 100%"}</div>""",unsafe_allow_html=True)
        else:
            st.caption("_Aún no has agregado criterios._")

        st.divider()

        if st.button("✅ Confirmar y comenzar evaluación",type="primary",use_container_width=True,key="btn_manual"):
            crit_ok=[c for c in st.session_state.eval_crit_manual if c.get("criterio","").strip() and c.get("peso",0)>0]
            req_ok=[r for r in st.session_state.eval_req_manual if r.get("requisito","").strip()]
            if not crit_ok: st.warning("⚠️ Agrega al menos un criterio.")
            elif sum(c["peso"] for c in crit_ok)!=100: st.warning(f"⚠️ Los pesos deben sumar 100%. Actualmente: {sum(c['peso'] for c in crit_ok)}%")
            else:
                st.session_state.eval_criterios=crit_ok; st.session_state.eval_req=req_ok
                st.session_state.eval_num_prov=num_prov_m
                st.session_state.eval_datos={"nombre":nombre_eval or "Evaluación de Proveedores"}
                st.rerun()
    st.stop()

# ── EVALUACIÓN ────────────────────────────────────────────────────
criterios=st.session_state.eval_criterios; req_obligatorios=st.session_state.eval_req
num_prov=st.session_state.eval_num_prov; datos=st.session_state.eval_datos; total_crit=len(criterios)

if not st.session_state.eval_nombres_prov or len(st.session_state.eval_nombres_prov)!=num_prov:
    st.session_state.eval_nombres_prov={f"prov_{i}":f"Proveedor {chr(65+i)}" for i in range(num_prov)}

nombres_prov=st.session_state.eval_nombres_prov; prov_ids=[f"prov_{i}" for i in range(num_prov)]

col_h1,col_h2=st.columns([3,1])
with col_h1:
    st.subheader(f"📊 {datos.get('nombre','Evaluación de Proveedores')}")
    st.caption(f"{len(req_obligatorios)} requisitos eliminatorios · {len(criterios)} criterios evaluables · {num_prov} proveedores")
with col_h2:
    if st.button("↺ Nueva evaluación"):
        for k in ["eval_criterios","eval_req","eval_crit_manual","eval_req_manual"]:
            st.session_state[k]=[]
        st.session_state.eval_puntajes=None; st.session_state.eval_datos={}
        st.session_state.eval_nombres_prov={}; st.rerun()

with st.expander("✏️ Personalizar nombres de proveedores"):
    cols_n=st.columns(min(num_prov,4))
    for i,pid in enumerate(prov_ids):
        with cols_n[i%min(num_prov,4)]:
            nuevo=st.text_input(f"Proveedor {i+1}",value=nombres_prov[pid],key=f"nombre_{pid}")
            st.session_state.eval_nombres_prov[pid]=nuevo

nombres_prov=st.session_state.eval_nombres_prov; prov_cols=[nombres_prov[pid] for pid in prov_ids]
st.divider()

# Paso 1
st.markdown('<div class="ps-label">Paso 1 — Requisitos eliminatorios (Cumple / No cumple)</div>',unsafe_allow_html=True)
st.caption("Un proveedor que no cumpla alguno queda descalificado y no pasa a la evaluación.")
descalificados_req={p:False for p in prov_cols}
if req_obligatorios:
    req_filas=[dict({"Requisito":r.get("requisito",""),"Descripción":r.get("descripcion","")},**{p:True for p in prov_cols}) for r in req_obligatorios]
    df_req=pd.DataFrame(req_filas)
    edited_req=st.data_editor(df_req,use_container_width=True,hide_index=True,
        column_config={"Requisito":st.column_config.TextColumn("Requisito",width="medium"),"Descripción":st.column_config.TextColumn("Descripción",width="large"),**{p:st.column_config.CheckboxColumn(p,width="small") for p in prov_cols}},
        disabled=["Requisito","Descripción"])
    for _,row in edited_req.iterrows():
        for p in prov_cols:
            if not row[p]: descalificados_req[p]=True
else:
    st.info("No hay requisitos eliminatorios definidos."); edited_req=pd.DataFrame()

desc_activos=[p for p in prov_cols if descalificados_req[p]]
if desc_activos: st.error(f"🚫 Descalificados: **{', '.join(desc_activos)}**")
st.divider()

# Paso 2
aptos=[p for p in prov_cols if not descalificados_req[p]]
st.markdown('<div class="ps-label">Paso 2 — Evaluación de criterios (Puntaje 0–100)</div>',unsafe_allow_html=True)
st.caption("Ingresa el puntaje de cada proveedor en cada criterio.")

filas=[dict({"Criterio":c.get("criterio",""),"Peso":f"{c.get('peso',0)}%","Descripción":c.get("descripcion","")},**{p:None if not descalificados_req[p] else "—" for p in prov_cols}) for c in criterios]
df_edit=pd.DataFrame(filas)
edited_df=st.data_editor(df_edit,use_container_width=True,hide_index=True,
    column_config={"Criterio":st.column_config.TextColumn("Criterio",width="medium"),"Peso":st.column_config.TextColumn("Peso",width="small"),"Descripción":st.column_config.TextColumn("Descripción",width="large"),**{p:st.column_config.NumberColumn(p,min_value=0,max_value=100,width="small") if not descalificados_req[p] else st.column_config.TextColumn(p,width="small") for p in prov_cols}},
    disabled=["Criterio","Peso","Descripción"]+[p for p in prov_cols if descalificados_req[p]])

resumen={p:0.0 for p in prov_cols}; evaluados={p:0 for p in prov_cols}
matriz_rows=[]; puntajes_raw={p:{} for p in prov_cols}

for i,c in enumerate(criterios):
    peso=float(c.get("peso",0)); criterio=c.get("criterio","")
    row_data={"Criterio":criterio,"Peso":f"{int(peso)}%"}
    for p in prov_cols:
        if descalificados_req[p]: row_data[p]="DESC."; continue
        val=edited_df.iloc[i][p]
        if val is None or str(val)=="None": row_data[p]="—"
        else:
            try:
                puntaje=float(val); resultado=round((puntaje*peso)/100,1)
                resumen[p]+=resultado; evaluados[p]+=1; row_data[p]=resultado; puntajes_raw[p][criterio]=puntaje
            except: row_data[p]="—"
    matriz_rows.append(row_data)

total_row={"Criterio":"TOTAL","Peso":"100%"}
for p in prov_cols:
    total_row[p]="DESC." if descalificados_req[p] else (round(resumen[p],1) if resumen[p]>0 else "—")
matriz_rows.append(total_row)

st.divider()
st.markdown("**Resultado ponderado**"); st.caption("Valor = (Puntaje × Peso) / 100")
st.dataframe(pd.DataFrame(matriz_rows),use_container_width=True,hide_index=True)

evaluados_completos=[p for p in aptos if evaluados[p]==total_crit]
pct_evaluados=len(evaluados_completos)/len(aptos)*100 if aptos else 0
st.divider()

if pct_evaluados<50 and len(aptos)>0:
    st.markdown(f"""<div class="ps-box-warning">⚠️ <strong>Información insuficiente para el análisis comparativo.</strong><br/>{len(evaluados_completos)} de {len(aptos)} proveedores aptos tienen evaluación completa. Completa al menos el 50% para continuar.</div>""",unsafe_allow_html=True)

scores_validos={p:resumen[p] for p in prov_cols if not descalificados_req[p] and evaluados[p]==total_crit}
scores_desc=sorted(scores_validos.items(),key=lambda x:x[1],reverse=True)

st.markdown("**Estado de la evaluación**")
orden=[(p,i) for i,(p,_) in enumerate(scores_desc)]
for p in prov_cols:
    if descalificados_req[p] and p not in [x[0] for x in orden]: orden.append((p,"desc"))
for p in aptos:
    if p not in [x[0] for x in orden]: orden.append((p,"empty"))

cols_dash=st.columns(min(num_prov,5))
for idx,(p,pos) in enumerate(orden):
    col_idx=idx%min(num_prov,5)
    with cols_dash[col_idx]:
        pct_prog=int((evaluados[p]/total_crit)*100) if total_crit>0 else 0
        if descalificados_req[p]:
            req_f=[] if edited_req.empty else [row["Requisito"] for _,row in edited_req.iterrows() if not row.get(p,True)]
            st.markdown(f"""<div class="kpi-desc"><div style="font-size:20px">🚫</div><div style="font-weight:700;color:#dc3545;margin:4px 0;font-size:14px">{p}</div><div style="font-size:11px;color:#dc3545">Descalificado</div><div style="font-size:10px;color:#999;margin-top:3px">{req_f[0] if req_f else 'Req. eliminatorio'}</div></div>""",unsafe_allow_html=True)
        elif evaluados[p]<total_crit:
            st.markdown(f"""<div class="kpi-empty"><div style="font-size:20px">⏳</div><div style="font-weight:700;color:#6b7a94;margin:4px 0;font-size:14px">{p}</div><div style="font-size:11px;color:#6b7a94">{pct_prog}% completado</div><div style="background:#e0e0e0;border-radius:4px;height:5px;overflow:hidden;margin:6px 0"><div style="width:{pct_prog}%;height:100%;background:#9e9e9e;border-radius:4px"></div></div><div style="font-size:10px;color:#9e9e9e">{evaluados[p]}/{total_crit} criterios</div></div>""",unsafe_allow_html=True)
        else:
            score=resumen[p]
            if pos==0: css="kpi-winner";med="🥇";color="#198754";fs="34px"
            elif pos==1: css="kpi-second";med="🥈";color="#fd7e14";fs="28px"
            else:
                css="kpi-normal";color="#1a56db";fs="26px"
                meds=["🥉","4°","5°","6°","7°","8°","9°","10°"]
                med=meds[pos-2] if pos-2<len(meds) else f"{pos+1}°"
            pct=int(score)
            st.markdown(f"""<div class="{css}"><div style="font-size:20px">{med}</div><div style="font-weight:700;color:#1a2233;margin:4px 0;font-size:14px">{p}</div><div style="font-size:{fs};font-weight:900;color:{color}">{score:.1f}</div><div style="font-size:10px;color:#6b7a94;margin-bottom:5px">pts / 100</div><div style="background:#eef0f7;border-radius:4px;height:5px;overflow:hidden"><div style="width:{pct}%;height:100%;background:{color};border-radius:4px"></div></div></div>""",unsafe_allow_html=True)

if scores_validos:
    st.divider(); st.markdown("**Riesgos detectados**")
    for p in [x[0] for x in scores_desc]:
        rp=[]
        for c in criterios:
            criterio=c.get("criterio","");peso=c.get("peso",0);pc=puntajes_raw[p].get(criterio)
            if pc is not None:
                if pc<40 and peso>=15: rp.append(f"Puntaje bajo en **{criterio}** ({int(pc)}/100 · peso {peso}%)")
                elif pc<60 and peso>=25: rp.append(f"Puntaje moderado en **{criterio}** ({int(pc)}/100 · alto peso)")
        if rp: st.markdown(f'<div class="ps-risk"><strong>{p}</strong><br/><span style="color:#6b7a94">{"<br/>".join(["⚠️ "+r for r in rp])}</span></div>',unsafe_allow_html=True)
        else: st.markdown(f'<div class="ps-risk ok"><strong>✅ {p}</strong> — Sin riesgos significativos ({resumen[p]:.1f} pts)</div>',unsafe_allow_html=True)
    for p in prov_cols:
        if descalificados_req[p]:
            req_f=[] if edited_req.empty else [row["Requisito"] for _,row in edited_req.iterrows() if not row.get(p,True)]
            st.markdown(f'<div class="ps-risk crit"><strong>🚫 {p}</strong> — Descalificado por: {", ".join(req_f) if req_f else "requisito eliminatorio"}</div>',unsafe_allow_html=True)

if pct_evaluados>=50 and scores_desc:
    st.divider()
    ganador=scores_desc[0][0];score_gan=scores_desc[0][1]
    n_desc=sum(1 for v in descalificados_req.values() if v)
    desc_txt=f" {n_desc} proveedor{'s' if n_desc>1 else ''} descalificado{'s' if n_desc>1 else ''}." if n_desc else ""
    ventajas=[c.get("criterio","") for c in criterios if puntajes_raw[ganador].get(c.get("criterio",""),0)>=75 and c.get("peso",0)>=15]
    ventajas_txt=" · ".join(ventajas[:3]) if ventajas else "evaluación global"

    if len(scores_desc)>=2:
        segundo=scores_desc[1][0];score_seg=scores_desc[1][1];diferencia=round(score_gan-score_seg,1)
        comparativo=f"superando a {segundo} por {diferencia:.1f} puntos"
        if diferencia<BAFO_THRESHOLD:
            resultado_txt=f"La diferencia entre {ganador} ({score_gan:.1f} pts) y {segundo} ({score_seg:.1f} pts) es de solo {diferencia:.1f} puntos. Se sugiere solicitar una oferta final (BAFO) a ambos antes de adjudicar."
            es_bafo=True
        else:
            resultado_txt=f"Según los criterios definidos, el proveedor mejor evaluado fue {ganador}, con {diferencia:.1f} puntos de ventaja. La adjudicación directa está técnicamente justificada, sujeta a validación comercial y documental."
            es_bafo=False
    else:
        comparativo="siendo el único proveedor con evaluación completa"
        resultado_txt=f"Según los criterios definidos, el proveedor mejor evaluado fue {ganador}. Se sugiere avanzar a negociación comercial y validación documental."
        es_bafo=False

    st.markdown(f"""<div class="ps-box-info"><strong>Análisis comparativo</strong><br/><br/>Según los criterios definidos por el comprador, el proveedor mejor evaluado fue <strong>{ganador}</strong> con <strong>{score_gan:.1f} puntos</strong>, {comparativo}.{desc_txt} Destacó en: <strong>{ventajas_txt}</strong>.</div>""",unsafe_allow_html=True)
    if es_bafo:
        st.markdown(f"""<div class="ps-box-warning"><strong>🔄 Sugerencia: BAFO (Best and Final Offer)</strong><br/><br/>{resultado_txt}</div>""",unsafe_allow_html=True)
    else:
        st.markdown(f"""<div class="ps-box-success"><strong>📋 Resultado técnico</strong><br/><br/>{resultado_txt}</div>""",unsafe_allow_html=True)

    st.session_state.eval_puntajes={"resumen":resumen,"descalificados":descalificados_req,"scores_desc":scores_desc,"resultado":resultado_txt,"ganador":ganador,"score_gan":score_gan,"n_desc":n_desc,"comparativo":comparativo,"matriz_rows":matriz_rows,"evaluados":evaluados,"ventajas":ventajas,"es_bafo":es_bafo,"puntajes_raw":puntajes_raw}

if st.session_state.eval_puntajes:
    st.divider()
    puntajes=st.session_state.eval_puntajes

    # ── Funciones de exportación (sin retorno implícito a Streamlit) ──
    def shade_cell(cell, hex_color):
        tc=cell._tc; tcPr=tc.get_or_add_tcPr(); shd=OxmlElement('w:shd')
        shd.set(qn('w:val'),'clear'); shd.set(qn('w:color'),'auto')
        shd.set(qn('w:fill'),hex_color); tcPr.append(shd)

    def generar_word(criterios, req_obligatorios, datos, puntajes, prov_cols):
        doc=Document()
        h0=doc.add_heading("INFORME DE EVALUACIÓN DE PROVEEDORES",0)
        h0.alignment=WD_ALIGN_PARAGRAPH.CENTER
        h1=doc.add_heading(datos.get("nombre",""),level=1)
        h1.alignment=WD_ALIGN_PARAGRAPH.CENTER
        doc.add_paragraph()

        ganador=puntajes.get("ganador",""); score_gan=puntajes.get("score_gan",0)
        comparativo=puntajes.get("comparativo",""); n_desc=puntajes.get("n_desc",0)
        ventajas=puntajes.get("ventajas",[]); es_bafo=puntajes.get("es_bafo",False)
        resultado=puntajes.get("resultado",""); scores_desc=puntajes.get("scores_desc",[])
        desc_map=puntajes.get("descalificados",{}); prd=puntajes.get("puntajes_raw",{})
        desc_txt=f" {n_desc} proveedor(s) descalificado(s)." if n_desc else ""

        doc.add_heading("1. Análisis Comparativo", level=1)
        doc.add_heading("Proveedor mejor evaluado", level=2)
        p_=doc.add_paragraph()
        run=p_.add_run(f"{ganador} — {score_gan:.1f} puntos")
        run.bold=True; run.font.size=Pt(14)
        doc.add_paragraph(f"Según los criterios definidos, {ganador} obtuvo la mejor evaluación, {comparativo}.{desc_txt}")

        if ventajas:
            doc.add_heading("Aspectos destacados", level=2)
            for v in ventajas[:4]:
                doc.add_paragraph(v, style="List Bullet")

        # Riesgos de TODOS los proveedores (misma lógica que pantalla)
        riesgos_por_prov = {}
        for p in prov_cols:
            if desc_map.get(p, False): continue
            rp = []
            for c in criterios:
                crit = c.get('criterio',''); peso = c.get('peso', 0)
                pc = prd.get(p, {}).get(crit)
                if pc is not None:
                    if pc < 40 and peso >= 15:
                        rp.append(f"Puntaje bajo en {crit} ({int(pc)}/100 · peso {peso}%)")
                    elif pc < 60 and peso >= 25:
                        rp.append(f"Puntaje moderado en {crit} ({int(pc)}/100 · criterio de alto peso)")
            if rp:
                riesgos_por_prov[p] = rp
        if riesgos_por_prov:
            doc.add_heading("Riesgos identificados", level=2)
            for p, rp in riesgos_por_prov.items():
                doc.add_heading(p, level=3)
                for r in rp:
                    doc.add_paragraph(r, style="List Bullet")

        doc.add_heading("Resultado técnico"+(" — BAFO sugerido" if es_bafo else ""), level=2)
        doc.add_paragraph(resultado)
        doc.add_page_break()

        doc.add_heading("2. Ranking Técnico", level=1)
        medallas=["1°","2°","3°","4°","5°","6°","7°","8°"]
        for i,(prov,score) in enumerate(scores_desc):
            pos=medallas[i] if i<len(medallas) else f"{i+1}°"
            doc.add_paragraph(f"{pos} {prov}: {score:.1f} pts", style="List Bullet")
        for p_key,is_d in desc_map.items():
            if is_d:
                doc.add_paragraph(f"DESCALIFICADO: {p_key}", style="List Bullet")
        doc.add_page_break()

        if req_obligatorios:
            doc.add_heading("3. Verificación de Requisitos Eliminatorios", level=1)
            headers_r=["Requisito","Descripción"]+prov_cols
            tbl_r=doc.add_table(rows=1+len(req_obligatorios), cols=len(headers_r))
            tbl_r.style="Table Grid"
            for j,h in enumerate(headers_r):
                tbl_r.rows[0].cells[j].text=h
                shade_cell(tbl_r.rows[0].cells[j],"1A56DB")
                r_=tbl_r.rows[0].cells[j].paragraphs[0].runs
                if r_: r_[0].bold=True; r_[0].font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
            for i,r in enumerate(req_obligatorios):
                tbl_r.rows[i+1].cells[0].text=r.get("requisito","")
                tbl_r.rows[i+1].cells[1].text=r.get("descripcion","")
                for k,p in enumerate(prov_cols):
                    cumple=not desc_map.get(p,False)
                    tbl_r.rows[i+1].cells[2+k].text="✓ Cumple" if cumple else "✗ No cumple"
                    shade_cell(tbl_r.rows[i+1].cells[2+k],"E8F5E9" if cumple else "FFEBEE")
            doc.add_page_break()

        doc.add_heading("4. Matriz de Evaluación", level=1)
        mrows=puntajes.get("matriz_rows",[])
        if mrows:
            hm=["Criterio","Peso"]+prov_cols
            tm=doc.add_table(rows=1+len(mrows), cols=len(hm))
            tm.style="Table Grid"
            for j,h in enumerate(hm):
                tm.rows[0].cells[j].text=h
                shade_cell(tm.rows[0].cells[j],"1A56DB")
                r_=tm.rows[0].cells[j].paragraphs[0].runs
                if r_: r_[0].bold=True; r_[0].font.color.rgb=RGBColor(0xFF,0xFF,0xFF)
            for i,row in enumerate(mrows):
                for j,h in enumerate(hm):
                    tm.rows[i+1].cells[j].text=str(row.get(h,"")) if row.get(h) is not None else "—"

        buf=io.BytesIO(); doc.save(buf); buf.seek(0)
        return buf

    # ── UI de exportación ─────────────────────────────────────────
    st.markdown("""
    <div style="font-family:'DM Sans',sans-serif;font-size:11px;color:#1a56db;
                letter-spacing:0.1em;text-transform:uppercase;font-weight:600;margin-bottom:16px">
        Exportar resultados
    </div>
    """, unsafe_allow_html=True)

    col_e1, col_e2 = st.columns(2)

    with col_e1:
        st.markdown("""
        <div style="background:#fff;border:1px solid #dde2ed;border-radius:12px;padding:20px 24px;margin-bottom:12px">
            <div style="font-size:22px;margin-bottom:8px">📋</div>
            <div style="font-family:'DM Sans',sans-serif;font-weight:600;font-size:15px;color:#1a2233;margin-bottom:8px">Informe ejecutivo para comité</div>
            <div style="font-size:13px;color:#6b7a94;margin-bottom:12px">
                ✓ Análisis comparativo<br/>
                ✓ Ranking técnico<br/>
                ✓ Riesgos identificados<br/>
                ✓ Verificación de requisitos<br/>
                ✓ Matriz de evaluación completa
            </div>
        </div>
        """, unsafe_allow_html=True)
        word_buf = generar_word(criterios, req_obligatorios, datos, puntajes, prov_cols)
        st.download_button(
            "📥 Descargar Word",
            data=word_buf,
            file_name=f"Informe_{datos.get('nombre','').replace(' ','_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True
        )

    with col_e2:
        st.markdown("""
        <div style="background:#fff;border:1px solid #dde2ed;border-radius:12px;padding:20px 24px;margin-bottom:12px">
            <div style="font-size:22px;margin-bottom:8px">📊</div>
            <div style="font-family:'DM Sans',sans-serif;font-weight:600;font-size:15px;color:#1a2233;margin-bottom:8px">Matriz de evaluación</div>
            <div style="font-size:13px;color:#6b7a94;margin-bottom:12px">
                ✓ Puntajes por criterio<br/>
                ✓ Ponderaciones aplicadas<br/>
                ✓ Ranking completo<br/>
                ✓ Resultado técnico
            </div>
        </div>
        """, unsafe_allow_html=True)
        def generar_excel(criterios,req_obligatorios,datos,puntajes,num_prov,prov_cols):
            wb=openpyxl.Workbook();azul=PatternFill("solid",fgColor="1A56DB");azul_cl=PatternFill("solid",fgColor="EEF0F7")
            rojo_cl=PatternFill("solid",fgColor="FFF0F0");verde_cl=PatternFill("solid",fgColor="E8F5E9")
            nar_cl=PatternFill("solid",fgColor="FFF8E1");gris=PatternFill("solid",fgColor="F5F7FB");blanco=PatternFill("solid",fgColor="FFFFFF")
            fw=Font(bold=True,color="FFFFFF",size=11);fb=Font(bold=True,color="1A2233",size=10);fn=Font(color="1A2233",size=10);fr=Font(bold=True,color="DC3545",size=10)
            bdr=Border(*[Side(style="thin",color="DDE2ED") for _ in range(4)])
            center=Alignment(horizontal="center",vertical="center");left=Alignment(horizontal="left",vertical="center",wrap_text=True)
            desc_map=puntajes.get("descalificados",{});scores_desc=puntajes.get("scores_desc",[]);prd=puntajes.get("puntajes_raw",{})
            ws=wb.active;ws.title="Matriz de Evaluación";ncols=4+num_prov+1
            ws.merge_cells(f"A1:{get_column_letter(ncols)}1");ws["A1"]="Matriz de Evaluación — "+datos.get("nombre","")
            ws["A1"].font=Font(bold=True,color="1A2233",size=13);ws["A1"].fill=azul_cl;ws["A1"].alignment=left;ws.row_dimensions[1].height=28
            headers=["#","Criterio","Peso (%)","Descripción"]+prov_cols+["Puntaje pond."]
            for j,h in enumerate(headers,1):
                c=ws.cell(row=4,column=j,value=h);c.fill=azul;c.font=fw;c.alignment=center;c.border=bdr
            ws.row_dimensions[4].height=22
            for i,cr in enumerate(criterios):
                rn=5+i;fill=gris if i%2==0 else blanco;crit=cr.get("criterio","");peso=cr.get("peso",0)
                vals=[i+1,crit,peso,cr.get("descripcion","")]+[prd.get(p,{}).get(crit) for p in prov_cols]+[""]
                for j,v in enumerate(vals,1):
                    cell=ws.cell(row=rn,column=j,value=v);cell.fill=fill;cell.font=fn;cell.border=bdr
                    cell.alignment=center if j!=4 else left
                ws.row_dimensions[rn].height=20
            pc=4+num_prov+1
            for i,cr in enumerate(criterios):
                rn=5+i;ponderado=sum((prd.get(p,{}).get(cr.get("criterio",""),0) or 0)*cr.get("peso",0)/100 for p in prov_cols if not desc_map.get(p,False))
                cell=ws.cell(row=rn,column=pc,value=round(ponderado,1) if ponderado>0 else "")
                cell.fill=azul_cl;cell.font=fb;cell.border=bdr;cell.alignment=center
            tr=5+len(criterios)
            for j in range(1,len(headers)+1): ws.cell(row=tr,column=j).fill=azul_cl;ws.cell(row=tr,column=j).border=bdr
            ws.cell(row=tr,column=2,value="TOTAL").font=fb
            ws.cell(row=tr,column=3,value=sum(c.get("peso",0) for c in criterios)).font=fb;ws.cell(row=tr,column=3).alignment=center
            for k,p in enumerate(prov_cols):
                val=round(puntajes.get("resumen",{}).get(p,0),1)
                cell=ws.cell(row=tr,column=5+k,value=val)
                cell.fill=verde_cl if scores_desc and p==scores_desc[0][0] else azul_cl
                cell.font=fb;cell.alignment=center;cell.border=bdr
            ws.row_dimensions[tr].height=22
            anchos=[4,22,10,36]+[14]*num_prov+[16]
            for j,w in enumerate(anchos,1): ws.column_dimensions[get_column_letter(j)].width=w
            ws2=wb.create_sheet("Ranking");ws2["A1"]="Ranking Técnico — "+datos.get("nombre","")
            ws2["A1"].font=Font(bold=True,color="1A2233",size=13);ws2["A1"].fill=azul_cl;ws2.row_dimensions[1].height=24
            for j,h in enumerate(["Pos.","Proveedor","Puntaje","Estado"],1):
                c=ws2.cell(row=3,column=j,value=h);c.fill=azul;c.font=fw;c.alignment=center;c.border=bdr
            row_num=4;medallas=["1°","2°","3°","4°","5°","6°","7°","8°","9°","10°","11°","12°","13°","14°","15°"]
            for i,(prov,score) in enumerate(scores_desc):
                pos=medallas[i] if i<len(medallas) else f"{i+1}°";fill_r=verde_cl if i==0 else nar_cl if i==1 else blanco
                for j,v in enumerate([pos,prov,score,"Avanzar"],1):
                    c=ws2.cell(row=row_num,column=j,value=v);c.fill=fill_r
                    c.font=Font(bold=True,color="198754",size=10) if i==0 else fn;c.alignment=center;c.border=bdr
                row_num+=1
            for p_key,is_d in desc_map.items():
                if is_d:
                    for j,v in enumerate(["—",p_key,0,"DESCALIFICADO"],1):
                        c=ws2.cell(row=row_num,column=j,value=v);c.fill=rojo_cl;c.font=fr;c.alignment=center;c.border=bdr
                    row_num+=1
            if puntajes.get("resultado"):
                ws2.cell(row=row_num+2,column=1,value="Resultado técnico:").font=fb
                ws2.merge_cells(f"A{row_num+3}:D{row_num+3}")
                ws2.cell(row=row_num+3,column=1,value=puntajes.get("resultado","")).font=Font(italic=True,color="1A2233",size=10)
            for j in range(1,5): ws2.column_dimensions[get_column_letter(j)].width=[8,24,14,18][j-1]
            buf=io.BytesIO();wb.save(buf);buf.seek(0);return buf

        excel_buf=generar_excel(criterios,req_obligatorios,datos,puntajes,num_prov,prov_cols)
        st.download_button("📊 Evaluación + Ranking (Excel)",data=excel_buf,file_name=f"Evaluacion_{datos.get('nombre','').replace(' ','_')}.xlsx",mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",use_container_width=True)