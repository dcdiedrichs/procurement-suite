import streamlit as st

st.set_page_config(
    page_title="Procurement Suite",
    page_icon="⚡",
    layout="wide",
    initial_sidebar_state="collapsed"
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Fraunces:ital,wght@0,300;0,700;0,900;1,300;1,700&family=DM+Sans:wght@300;400;500&family=DM+Mono:wght@400;500&display=swap');

*, *::before, *::after { box-sizing: border-box; }
.stApp { background: #f5f7fb; }
.block-container { padding: 3rem 5rem !important; max-width: 100% !important; }
section[data-testid="stSidebar"] { display: none; }
header[data-testid="stHeader"] { background: transparent !important; }
footer { display: none; }

.ps-eyebrow {
    font-family: 'DM Mono', monospace; font-size: 11px;
    letter-spacing: 0.2em; color: #1a56db; text-transform: uppercase;
    text-align: center; margin-bottom: 16px;
}
.ps-title {
    font-family: 'Fraunces', serif; font-size: clamp(44px, 6vw, 80px);
    font-weight: 900; line-height: 0.95; letter-spacing: -0.03em;
    text-align: center; color: #1a2233; margin-bottom: 20px;
}
.ps-title em { font-style: italic; color: #1a56db; }
.ps-sub {
    font-family: 'DM Sans', sans-serif; font-size: 16px; color: #6b7a94;
    text-align: center; max-width: 500px; margin: 0 auto 56px; line-height: 1.7;
}

/* FLOW */
.flow-section {
    background: #fff; border: 1px solid #dde2ed; border-radius: 16px;
    padding: 32px 40px; margin-bottom: 40px;
}
.flow-title {
    font-family: 'DM Mono', monospace; font-size: 11px; color: #6b7a94;
    letter-spacing: 0.12em; text-transform: uppercase; margin-bottom: 20px;
}
.flow-steps {
    display: flex; align-items: center; gap: 0; justify-content: space-between;
}
.flow-step {
    display: flex; flex-direction: column; align-items: center;
    gap: 8px; flex: 1;
}
.flow-step-num {
    width: 36px; height: 36px; border-radius: 50%;
    display: flex; align-items: center; justify-content: center;
    font-family: 'Fraunces', serif; font-size: 16px; font-weight: 900;
    flex-shrink: 0;
}
.flow-step-num.active   { background: #1a56db; color: #fff; }
.flow-step-num.muted    { background: #eef0f7; color: #6b7a94; }
.flow-step-num.external { background: #f5f7fb; color: #b0b8c8; border: 1.5px dashed #c8cdd8; }
.flow-step-label {
    font-family: 'DM Sans', sans-serif; font-size: 12px; text-align: center;
    line-height: 1.4;
}
.flow-step-label.active   { color: #1a2233; font-weight: 500; }
.flow-step-label.muted    { color: #9aa3b2; }
.flow-step-label.external { color: #b0b8c8; font-style: italic; }
.flow-arrow {
    color: #dde2ed; font-size: 18px; flex-shrink: 0; padding: 0 4px; margin-bottom: 20px;
}

/* MODULE CARDS */
.module-card {
    background: #fff; border: 1px solid #dde2ed; border-radius: 16px;
    padding: 36px; height: 100%; position: relative; overflow: hidden;
    transition: all 0.2s;
}
.module-card:hover {
    border-color: #1a56db; box-shadow: 0 8px 32px rgba(26,86,219,0.10);
}
.module-card::before {
    content: ''; position: absolute; top: 0; left: 0; right: 0; height: 4px;
    background: linear-gradient(90deg, #1a56db, #4ECDC4);
}
.card-num {
    font-family: 'Fraunces', serif; font-size: 48px; font-weight: 900;
    color: #eef0f7; line-height: 1; margin-bottom: 8px;
}
.card-tag {
    font-family: 'DM Mono', monospace; font-size: 10px;
    letter-spacing: 0.15em; color: #1a56db; text-transform: uppercase;
    margin-bottom: 10px; display: block;
}
.card-title {
    font-family: 'Fraunces', serif; font-size: 26px; font-weight: 700;
    color: #1a2233; margin-bottom: 10px;
}
.card-desc {
    font-family: 'DM Sans', sans-serif; font-size: 14px;
    color: #6b7a94; line-height: 1.7; margin-bottom: 20px;
}
.card-when {
    font-family: 'DM Mono', monospace; font-size: 11px; color: #9aa3b2;
    margin-bottom: 16px;
}
.card-when strong { color: #6b7a94; }
.card-features { list-style: none; padding: 0; margin-bottom: 0; }
.card-features li {
    font-family: 'DM Sans', sans-serif; font-size: 13px; color: #6b7a94;
    padding: 6px 0; border-bottom: 1px solid #f0f2f7;
    display: flex; align-items: center; gap: 8px;
}
.card-features li::before { content: '✓'; color: #1a56db; font-weight: 700; font-size: 11px; }

/* BUTTONS */
.stButton > button {
    font-family: 'DM Sans', sans-serif !important;
    font-weight: 600 !important; font-size: 14px !important;
    border-radius: 8px !important; padding: 12px 28px !important;
    width: 100% !important; transition: all 0.2s !important;
}
[data-testid="baseButton-primary"] {
    background: #1a56db !important; color: white !important; border: none !important;
}
[data-testid="baseButton-primary"]:hover {
    background: #1648c0 !important; box-shadow: 0 4px 16px rgba(26,86,219,0.3) !important;
}
[data-testid="baseButton-secondary"] {
    background: #fff !important; color: #1a2233 !important;
    border: 1.5px solid #dde2ed !important;
}
[data-testid="baseButton-secondary"]:hover {
    border-color: #1a56db !important; color: #1a56db !important;
}
</style>
""", unsafe_allow_html=True)

# ── HERO ──────────────────────────────────────────────────────────
st.markdown("""
<div class="ps-eyebrow">Procurement · IA · Decisiones</div>
<h1 class="ps-title">Procurement<br/><em>Suite</em></h1>
<p class="ps-sub">Dos herramientas especializadas que cubren el ciclo completo de sourcing, desde el diseño de la licitación hasta la adjudicación.</p>
""", unsafe_allow_html=True)

# ── FLUJO COMPLETO ────────────────────────────────────────────────
st.markdown("""
<div class="flow-section">
  <div class="flow-title">El flujo completo de sourcing</div>
  <div class="flow-steps">
    <div class="flow-step">
      <div class="flow-step-num active">1</div>
      <div class="flow-step-label active">Diseñar<br/>la RFP</div>
    </div>
    <div class="flow-arrow">→</div>
    <div class="flow-step">
      <div class="flow-step-num active">2</div>
      <div class="flow-step-label active">Definir<br/>criterios</div>
    </div>
    <div class="flow-arrow">→</div>
    <div class="flow-step">
      <div class="flow-step-num external">3</div>
      <div class="flow-step-label external">Publicar en<br/>Ariba / Coupa</div>
    </div>
    <div class="flow-arrow">→</div>
    <div class="flow-step">
      <div class="flow-step-num external">4</div>
      <div class="flow-step-label external">Recibir<br/>ofertas</div>
    </div>
    <div class="flow-arrow">→</div>
    <div class="flow-step">
      <div class="flow-step-num active">5</div>
      <div class="flow-step-label active">Comparar<br/>proveedores</div>
    </div>
    <div class="flow-arrow">→</div>
    <div class="flow-step">
      <div class="flow-step-num active">6</div>
      <div class="flow-step-label active">Informe para<br/>comité</div>
    </div>
  </div>
</div>
""", unsafe_allow_html=True)

# ── MODULE CARDS ──────────────────────────────────────────────────
col1, col2 = st.columns(2, gap="large")

with col1:
    st.markdown("""
    <div class="module-card">
        <div class="card-num">01</div>
        <span class="card-tag">RFP Builder</span>
        <div class="card-title">Diseña la licitación</div>
        <div class="card-desc">Genera una RFP profesional con IA, define los criterios de evaluación y exporta la metodología lista para publicar en Ariba o Coupa.</div>
        <div class="card-when"><strong>Cuándo usarlo:</strong> Antes de publicar la licitación, cuando necesitas diseñar el proceso.</div>
        <ul class="card-features">
            <li>RFP adaptada a categoría, país y contexto</li>
            <li>Requisitos obligatorios separados de criterios evaluables</li>
            <li>Documento Word listo para enviar a proveedores</li>
            <li>Matriz Excel vacía lista para completar</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
    if st.button("Diseñar licitación →", key="btn_builder", type="primary"):
        st.switch_page("pages/rfp_builder.py")

with col2:
    st.markdown("""
    <div class="module-card">
        <div class="card-num">02</div>
        <span class="card-tag">Supplier Evaluator</span>
        <div class="card-title">Evalúa y compara</div>
        <div class="card-desc">Ingresa los puntajes de las propuestas recibidas, obtén un análisis comparativo con ranking y genera el informe técnico para el comité.</div>
        <div class="card-when"><strong>Cuándo usarlo:</strong> Después de recibir las ofertas, cuando necesitas comparar y decidir.</div>
        <ul class="card-features">
            <li>Importa la metodología generada por el RFP Builder</li>
            <li>Verificación de requisitos obligatorios (Cumple / No cumple)</li>
            <li>Análisis comparativo con ranking y detección de riesgos</li>
            <li>Informe ejecutivo Word + Excel para comité</li>
        </ul>
    </div>
    """, unsafe_allow_html=True)
    st.markdown("<div style='height:12px'></div>", unsafe_allow_html=True)
    if st.button("Evaluar proveedores →", key="btn_evaluator", type="primary"):
        st.switch_page("pages/supplier_evaluator.py")

# ── FOOTER ────────────────────────────────────────────────────────
st.markdown("""
<div style="margin-top:48px;padding-top:20px;border-top:1px solid #dde2ed;
            display:flex;justify-content:space-between;align-items:center">
    <span style="font-family:'Fraunces',serif;font-size:16px;font-weight:700;color:#1a56db">PS.</span>
    <span style="font-family:'DM Mono',monospace;font-size:11px;color:#9aa3b2">Procurement Suite v1.0 · Powered by OpenAI</span>
</div>
""", unsafe_allow_html=True)