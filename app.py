import streamlit as st
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
from io import BytesIO
from docxtpl import DocxTemplate, InlineImage
from docx.shared import Mm
from docx import Document
import os
from datetime import datetime

# ---------- Configuración ----------
st.set_page_config(page_title="Generador de Informe Institucional", layout="wide")
st.title("📊 Generador Automático de Informe Institucional Avanzado (.docx)")

# ---------- Funciones ----------
def normalize_columns(df):
    df.columns = [str(c).strip() for c in df.columns]
    return df

def guess_columns(df):
    mapping = {}
    for c in df.columns:
        lc = str(c).lower()
        if "curso" in lc or "grado" in lc:
            mapping['curso'] = c
        if "nombre" in lc or "nomb" in lc or "alum" in lc:
            mapping['nombre'] = c
        if "nota" in lc or "score" in lc or "porc" in lc or "punt" in lc:
            mapping['nota'] = c
    return mapping

def to_percent_series(series):
    max_val = pd.to_numeric(series, errors='coerce').max(skipna=True)
    if pd.isna(max_val):
        return None, None
    if max_val <= 5.5:
        return pd.to_numeric(series, errors='coerce') * 20.0, 5
    else:
        return pd.to_numeric(series, errors='coerce'), 100

def compute_stats(s):
    s_clean = s.dropna().astype(float)
    mean = s_clean.mean()
    std = s_clean.std(ddof=0)
    median = s_clean.median()
    r = s_clean.max() - s_clean.min()
    return {"mean": mean, "std": std, "median": median, "range": r}

def nivel_from_pct(pct):
    if pct < 10:
        return "Sin datos"
    elif 10 <= pct <= 74:
        return "Bajo"
    elif 75 <= pct <= 84:
        return "Básico"
    elif 85 <= pct <= 94:
        return "Alto"
    elif 95 <= pct <= 100:
        return "Superior"
    else:
        return "Fuera de rango"

def interpret_stats(stats, threshold):
    mean = stats["mean"]
    std = stats["std"]
    median = stats["median"]
    r = stats["range"]
    lines = []
    if mean >= threshold:
        lines.append(f"El promedio general ({mean:.2f}%) está por encima del nivel esperado ({threshold}%).")
    else:
        lines.append(f"El promedio general ({mean:.2f}%) está por debajo del nivel esperado ({threshold}%). Se requiere intervención y plan de mejora.")
    if std > 15:
        lines.append(f"Existe alta dispersión entre los resultados (desviación estándar {std:.2f}), reflejando diferencias marcadas en el grupo.")
    elif std > 8:
        lines.append(f"La dispersión es moderada (desviación estándar {std:.2f}), indicando cierta variabilidad en el rendimiento.")
    else:
        lines.append(f"Los resultados son homogéneos (desviación estándar {std:.2f}), la mayoría de estudiantes se concentra cerca del promedio.")
    if mean > median:
        lines.append("La media es ligeramente mayor que la mediana, indicando que algunos estudiantes con alto desempeño elevan el promedio.")
    elif median > mean:
        lines.append("La mediana es mayor que la media, lo que sugiere presencia de estudiantes con notas bajas que afectan el promedio general.")
    lines.append(f"El rango de calificaciones es {r:.2f} puntos, representando la distancia entre el mayor y menor resultado.")
    return " ".join(lines)

# ---------- Plan de mejora avanzado por estudiante ----------
def generar_plan_estudiante_avanzado(nombre, nota, asignatura):
    plan = []
    # Nivel bajo
    if nota < 50:
        plan.append(f"{nombre} presenta dificultades significativas en {asignatura}. Se sugiere reforzar los conceptos básicos y practicar con ejercicios prácticos diarios.")
        plan.append("Actividades: tutorías individuales, ejercicios guiados, seguimiento semanal de avances.")
        plan.append("Tiempo estimado de seguimiento: 4-6 semanas.")
        plan.append("Evaluación recomendada: ejercicios prácticos + pruebas cortas de comprensión.")
    # Nivel medio
    elif nota < 65:
        plan.append(f"{nombre} necesita consolidar conocimientos en {asignatura}. Se recomienda actividades de refuerzo centradas en los temas débiles detectados.")
        plan.append("Actividades: talleres de refuerzo, mini-proyectos en grupo, autoevaluación con retroalimentación.")
        plan.append("Tiempo estimado de seguimiento: 3-4 semanas.")
        plan.append("Evaluación recomendada: cuestionarios, ejercicios prácticos y pequeños proyectos.")
    # Nivel básico-alto
    elif nota < 85:
        plan.append(f"{nombre} puede mejorar su desempeño en {asignatura} mediante práctica dirigida y autoevaluación.")
        plan.append("Actividades: ejercicios de aplicación, resolución de casos, participación en actividades de grupo.")
        plan.append("Tiempo estimado de seguimiento: 2-3 semanas.")
        plan.append("Evaluación recomendada: proyectos cortos y pruebas prácticas.")
    # Nivel alto
    else:
        plan.append(f"{nombre} demuestra buen dominio de {asignatura}. Se recomienda profundizar en retos avanzados para consolidar habilidades.")
        plan.append("Actividades: retos de aplicación, proyectos de investigación, participación activa en clase.")
        plan.append("Tiempo estimado de seguimiento: 1-2 semanas.")
        plan.append("Evaluación recomendada: proyectos, exposiciones y actividades prácticas de mayor complejidad.")
    return "\n".join(plan)

# ---------- Panel lateral ----------
st.sidebar.header("Datos del Informe")
school_name = st.sidebar.text_input("Nombre de la institución", value="FUNDACIÓN COLEGIO CRISTIANO EL SALVADOR")
docente = st.sidebar.text_input("Nombre del docente")
asignatura = st.sidebar.text_input("Asignatura / Área")
curso_text = st.sidebar.text_input("Curso")
periodo = st.sidebar.selectbox("Periodo", ["I", "II", "III", "IV"])
tipo_prueba = st.sidebar.text_input("Tipo de prueba")
fecha_str = st.sidebar.text_input("Fecha", value=datetime.now().strftime("%d.%m.%Y"))
threshold = st.sidebar.number_input("Umbral aprobación (%)", 0, 100, 75)
uploaded = st.sidebar.file_uploader("📂 Carga el archivo CSV o Excel con notas", type=["csv", "xlsx"])

if uploaded is None:
    st.info("Por favor, carga el archivo de notas para generar el informe.")
    st.stop()

try:
    if uploaded.name.endswith(".csv"):
        df_raw = pd.read_csv(uploaded)
    else:
        df_raw = pd.read_excel(uploaded)
except Exception as e:
    st.error(f"Error al leer el archivo: {e}")
    st.stop()

df_raw = normalize_columns(df_raw)
colmap = guess_columns(df_raw)
if not all(k in colmap for k in ["curso", "nombre", "nota"]):
    st.error("No se detectaron las columnas necesarias (curso, nombre, nota).")
    st.stop()

df_raw.rename(columns={colmap['curso']: "curso", colmap['nombre']: "nombre", colmap['nota']: "nota"}, inplace=True)
df_raw['nota'] = pd.to_numeric(df_raw['nota'], errors='coerce')
df_raw.dropna(subset=['nota'], inplace=True)
nota_pct_series, _ = to_percent_series(df_raw['nota'])
df_raw['nota_pct'] = nota_pct_series.clip(0, 100)
df_raw['Nivel'] = df_raw['nota_pct'].apply(nivel_from_pct)

# ---------- Vista previa ----------
st.subheader("Vista previa de datos")
st.dataframe(df_raw.head(10))

# ---------- Estadísticas ----------
stats = compute_stats(df_raw['nota_pct'])
interpretation = interpret_stats(stats, threshold)
st.subheader("📈 Estadísticas del grupo")
c1, c2, c3, c4 = st.columns(4)
c1.metric("Promedio general (%)", f"{stats['mean']:.2f}")
c2.metric("Desviación estándar", f"{stats['std']:.2f}")
c3.metric("Mediana (%)", f"{stats['median']:.2f}")
c4.metric("Rango", f"{stats['range']:.2f}")
st.info(interpretation)

# ---------- Gráficos ----------
st.subheader("📊 Distribución de niveles")
nivel_counts = df_raw['Nivel'].value_counts().reindex(['Bajo', 'Básico', 'Alto', 'Superior']).fillna(0).to_dict()
fig, ax = plt.subplots(figsize=(6,3))
ax.bar(list(nivel_counts.keys()), list(nivel_counts.values()), color=['#e74c3c','#f1c40f','#3498db','#27ae60'])
ax.set_title("Distribución por niveles de desempeño")
ax.set_ylabel("Cantidad de estudiantes")
plt.tight_layout()
buf_bar = BytesIO()
plt.savefig(buf_bar, format='png', dpi=150)
buf_bar.seek(0)
plt.close(fig)
fig2, ax2 = plt.subplots(figsize=(4,4))
ax2.pie(list(nivel_counts.values()), labels=list(nivel_counts.keys()), autopct='%1.1f%%', startangle=90)
ax2.axis('equal')
plt.tight_layout()
buf_pie = BytesIO()
plt.savefig(buf_pie, format='png', dpi=150)
buf_pie.seek(0)
plt.close(fig2)
colA, colB = st.columns(2)
with colA:
    st.image(buf_bar, caption="Gráfico de barras", use_container_width=True)
with colB:
    st.image(buf_pie, caption="Gráfico de torta", use_container_width=True)

# ---------- Estudiantes con nota <75 ----------
students_below = df_raw[df_raw['nota_pct'] < 75].sort_values('nota_pct')
st.subheader("📉 Estudiantes con rendimiento bajo (<75%)")
st.dataframe(students_below[['curso','nombre','nota_pct']])

# ---------- Plan general ----------
default_plan = (
    "Objetivo: Mejorar el desempeño del grupo mediante estrategias pedagógicas.\n"
    "- Reforzar competencias básicas mediante talleres prácticos.\n"
    "- Implementar tutorías y acompañamiento individual.\n"
    "- Promover la autoevaluación y retroalimentación continua.\n"
    "- Fomentar hábitos de estudio y trabajo colaborativo."
)
plan_general = st.text_area("Plan de mejora general", value=default_plan, height=180)

# ---------- Contexto plantilla ----------
context = {
    'INSTITUCION': school_name,
    'DOCENTE': docente,
    'ASIGNATURA': asignatura,
    'CURSO': curso_text,
    'PERIODO': periodo,
    'PRUEBA': tipo_prueba,
    'FECHA': fecha_str,
    'PROMEDIO': f"{stats['mean']:.2f}",
    'DESVIACION': f"{stats['std']:.2f}",
    'MEDIANA': f"{stats['median']:.2f}",
    'RANGO': f"{stats['range']:.2f}",
    'INTERPRETACION': interpretation,
    'PLAN_MEJORA': plan_general,
}

# ---------- Generar informe ----------
if st.button("📥 Generar Informe Word (.docx)"):
    template_path = "plantilla_informe.docx"
    if not os.path.exists(template_path):
        st.error("No se encontró el archivo plantilla_informe.docx.")
        st.stop()

    tpl = DocxTemplate(template_path)
    img_bar = InlineImage(tpl, BytesIO(buf_bar.getvalue()), width=Mm(120))
    img_pie = InlineImage(tpl, BytesIO(buf_pie.getvalue()), width=Mm(80))
    context['grafico_barras'] = img_bar
    context['grafico_torta'] = img_pie
    tpl.render(context)
    rendered_path = f"reports/Informe_{asignatura}_{curso_text}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"
    os.makedirs("reports", exist_ok=True)
    tpl.save(rendered_path)

    # Tabla de estudiantes con plan de mejora avanzado
    doc = Document(rendered_path)
    doc.add_page_break()
    doc.add_heading("Estudiantes con nota inferior al 75%", level=2)
    if students_below.empty:
        doc.add_paragraph("No hay estudiantes con rendimiento bajo.")
    else:
        table = doc.add_table(rows=1, cols=3)
        hdr_cells = table.rows[0].cells
        hdr_cells[0].text = "Nombre"
        hdr_cells[1].text = "Nota (%)"
        hdr_cells[2].text = "Plan de mejora avanzado"
        for _, row in students_below.iterrows():
            r = table.add_row().cells
            r[0].text = row['nombre']
            r[1].text = f"{row['nota_pct']:.2f}"
            r[2].text = generar_plan_estudiante_avanzado(row['nombre'], row['nota_pct'], asignatura)

    doc.save(rendered_path)

    with open(rendered_path, "rb") as f:
        doc_bytes = f.read()
    st.success("✅ Informe avanzado generado correctamente.")
    st.download_button("⬇️ Descargar Informe Word", data=doc_bytes, file_name=os.path.basename(rendered_path),
                       mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
