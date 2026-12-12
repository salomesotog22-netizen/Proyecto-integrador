import io
import pandas as pd
import numpy as np
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# ==============================================================================
# 1. CONFIGURACIÓN DE PÁGINA Y ESTILOS CORPORATIVOS (OSS)
# ==============================================================================
st.set_page_config(
    page_title="OSS | Sistema Analítico y Prescriptivo B2B",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

st.markdown("""
    <style>
    .main { background-color: #F8FAFC; }
    .kpi-card {
        background-color: #EBF3FA;
        border-left: 5px solid #2B6CB0;
        border-radius: 8px;
        padding: 16px 20px;
        margin-bottom: 12px;
    }
    .kpi-title {
        font-size: 13px;
        color: #1A365D;
        font-weight: 700;
        text-transform: uppercase;
        margin-bottom: 4px;
    }
    .kpi-value {
        font-size: 26px;
        color: #1A365D;
        font-weight: 800;
        margin: 0;
    }
    .kpi-sub {
        font-size: 12px;
        color: #4A5568;
        margin-top: 2px;
    }
    .rule-box {
        background-color: #EBF3FA;
        border: 1px solid #90CDF4;
        border-radius: 8px;
        padding: 15px;
        height: 100%;
    }
    </style>
""", unsafe_allow_html=True)

# ==============================================================================
# 2. FUNCIONES DE CARGA, LIMPIEZA E INGENIERÍA DE CARACTERÍSTICAS
# ==============================================================================
@st.cache_data
def cargar_y_limpiar_linkedin(archivo):
    df = pd.read_csv(archivo)
    # Filtrar solo LinkedIn y descartar impresiones nulas o cero
    df = df[df['platform'].astype(str).str.strip().str.lower() == 'linkedin'].copy()
    df['impressions'] = pd.to_numeric(df['impressions'], errors='coerce')
    df = df[df['impressions'].notna() & (df['impressions'] > 0)].copy()

    for col in ['reactions', 'comments', 'shares_reposts']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    df['post_category'] = df['post_category'].fillna('Sin Categoría').astype(str).str.strip()
    df['content_type'] = df['content_type'].fillna('Sin Formato').astype(str).str.strip()
    df['weekday'] = df['weekday'].astype(str).str.strip()

    # Tasa de interacción individual
    df['total_interactions'] = df['reactions'] + df['comments'] + df['shares_reposts']
    df['engagement_rate'] = (df['total_interactions'] / df['impressions']) * 100
    return df

@st.cache_data
def cargar_y_limpiar_keywords(archivo):
    df = pd.read_csv(archivo)
    for col in ['tier', 'search_volume', 'keyword_difficulty', 'cpc_usd', 'traffic_potential']:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    df['keyword'] = df['keyword'].astype(str).str.strip()
    df['oss_action_or_note'] = df['oss_action_or_note'].fillna('Contenido Estratégico').astype(str).str.strip()

    # Normalización Min-Max [0, 1] y cálculo de Índice de Prioridad SEO/AEO (0-100)
    mapa_tier = {1: 1.0, 2: 0.7, 3: 0.4}
    peso_tier = df['tier'].map(mapa_tier).fillna(0.4)
    max_vol = df['search_volume'].max() if df['search_volume'].max() > 0 else 1
    max_cpc = df['cpc_usd'].max() if df['cpc_usd'].max() > 0 else 1

    vol_norm = df['search_volume'] / max_vol
    cpc_norm = df['cpc_usd'] / max_cpc
    facilidad_norm = 1 - (df['keyword_difficulty'].clip(0, 100) / 100)

    df['seo_priority_score'] = (
        0.40 * peso_tier +
        0.30 * vol_norm +
        0.15 * cpc_norm +
        0.15 * facilidad_norm
    ) * 100

    return df.sort_values('seo_priority_score', ascending=False).reset_index(drop=True)

def generar_parrilla(df_li, df_kw, top_n=12):
    # Top 2 formatos visuales ganadores
    top_formatos = (
        df_li.groupby('content_type')['engagement_rate']
        .mean().sort_values(ascending=False).head(2).index.tolist()
    )
    if len(top_formatos) < 2:
        top_formatos = ['Copy + Image', 'Copy + Carrousel']

    # Top 3 categorías editoriales ganadoras
    top_categorias = (
        df_li.groupby('post_category')['engagement_rate']
        .mean().sort_values(ascending=False).head(3).index.tolist()
    )
    if len(top_categorias) < 3:
        top_categorias = ['Insider Post', 'Teach Me Post', 'SOP']

    dias_optimos = ['Martes', 'Miércoles', 'Jueves']
    top_kw = df_kw.head(top_n).copy()

    filas = []
    for idx, row in top_kw.iterrows():
        semana = (idx // 3) + 1
        dia = dias_optimos[idx % 3]
        formato = top_formatos[idx % len(top_formatos)]
        categoria = top_categorias[idx % len(top_categorias)]
        filas.append({
            'Semana': f'Semana {semana}',
            'Día Óptimo': dia,
            'Keyword Objetivo (SEO/AEO)': row['keyword'],
            'Tier': int(row['tier']),
            'Volumen Mensual': int(row['search_volume']),
            'Índice Prioridad (0-100)': round(row['seo_priority_score'], 1),
            'Formato Visual Ganador': formato,
            'Categoría Editorial': categoria,
            'Enfoque Sugerido': row['oss_action_or_note']
        })
    return pd.DataFrame(filas), top_formatos, top_categorias

def convertir_excel_bytes(df_parrilla):
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        df_parrilla.to_excel(writer, index=False, sheet_name='Parrilla_Mensual_OSS')
    return buffer.getvalue()

# ==============================================================================
# 3. BARRA LATERAL (CARGA DE ARCHIVOS)
# ==============================================================================
with st.sidebar:
    st.markdown("## 🏢 Online Seller Solutions")
    st.caption("Panel Ejecutivo de Analítica de Contenidos B2B")
    st.divider()
    st.markdown("### 📂 Archivos de Datos")
    up_posts = st.file_uploader("1. Historial LinkedIn (CSV)", type=["csv"], help="Sube posts_dataset_2024_2026.csv")
    up_kw = st.file_uploader("2. Plan Keywords SEO/AEO (CSV)", type=["csv"], help="Sube seo_aeo_keywords.csv")

    ruta_posts = up_posts if up_posts is not None else "data/posts_dataset_2024_2026.csv"
    ruta_kw = up_kw if up_kw is not None else "data/seo_aeo_keywords.csv"

    st.divider()
    st.info("💡 Si los archivos están en la carpeta `data/`, se cargan automáticamente. También puedes subir versiones nuevas aquí.")

# ==============================================================================
# 4. ENCABEZADO PRINCIPAL Y PESTAÑAS
# ==============================================================================
st.title("📊 Sistema Inteligente de Optimización y Planificación de Contenidos")
st.markdown("Integración diagnóstica de **LinkedIn (2024–2026)** y priorización estratégica **SEO/AEO** para **Online Seller Solutions**.")

try:
    df_li = cargar_y_limpiar_linkedin(ruta_posts)
    df_kw = cargar_y_limpiar_keywords(ruta_kw)
except Exception as e:
    st.warning("⚠️ No se encontraron los archivos automáticamente en `data/`. Por favor cárgalos usando el menú de la izquierda (`posts_dataset_2024_2026.csv` y `seo_aeo_keywords.csv`).")
    st.stop()

tab1, tab2, tab3 = st.tabs([
    "📈 1. Diagnóstico LinkedIn",
    "🎯 2. Priorización SEO/AEO",
    "📅 3. Parrilla Prescriptiva y Descarga"
])

# ------------------------------------------------------------------------------
# PESTAÑA 1: DASHBOARD LINKEDIN
# ------------------------------------------------------------------------------
with tab1:
    c1, c2, c3, c4 = st.columns(4)
    with c1:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Posts Analizados</div><p class="kpi-value">{len(df_li):,}</p><div class="kpi-sub">LinkedIn (2024–2026)</div></div>', unsafe_allow_html=True)
    with c2:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Impresiones Promedio</div><p class="kpi-value">{df_li["impressions"].mean():,.0f}</p><div class="kpi-sub">Alcance medio por post</div></div>', unsafe_allow_html=True)
    with c3:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Engagement Rate</div><p class="kpi-value">{df_li["engagement_rate"].mean():.2f}%</p><div class="kpi-sub">Promedio general</div></div>', unsafe_allow_html=True)
    with c4:
        mejor_fmt = df_li.groupby('content_type')['engagement_rate'].mean().idxmax()
        mejor_val = df_li.groupby('content_type')['engagement_rate'].mean().max()
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Formato Líder</div><p class="kpi-value">{mejor_val:.2f}%</p><div class="kpi-sub">{mejor_fmt}</div></div>', unsafe_allow_html=True)

    st.markdown("---")
    col_izq, col_der = st.columns(2)

    with col_izq:
        categorias_disp = ['Todas'] + sorted(df_li['post_category'].unique().tolist())
        cat_sel = st.selectbox("Filtrar Gráfico 1 por Categoría Editorial:", categorias_disp)
        df_g1 = df_li if cat_sel == 'Todas' else df_li[df_li['post_category'] == cat_sel]

        res_fmt = (
            df_g1.groupby('content_type', as_index=False)['engagement_rate']
            .mean().sort_values('engagement_rate', ascending=True)
        )
        fig1 = px.bar(
            res_fmt, x='engagement_rate', y='content_type', orientation='h',
            text=res_fmt['engagement_rate'].apply(lambda x: f" {x:.2f}%"),
            title=f"Gráfico 1. Engagement (%) por Formato Visual ({cat_sel})",
            color_discrete_sequence=['#2B6CB0'], template='plotly_white'
        )
        fig1.update_traces(textposition='outside')
        fig1.update_layout(xaxis_title="Engagement Rate (%)", yaxis_title="Formato", xaxis_range=[0, res_fmt['engagement_rate'].max() * 1.25])
        st.plotly_chart(fig1, use_container_width=True)

    with col_der:
        res_cat = (
            df_li.groupby('post_category', as_index=False)['engagement_rate']
            .mean().sort_values('engagement_rate', ascending=True)
        )
        fig2 = px.bar(
            res_cat, x='engagement_rate', y='post_category', orientation='h',
            text=res_cat['engagement_rate'].apply(lambda x: f" {x:.2f}%"),
            title="Gráfico 2. Engagement (%) por Categoría Editorial",
            color_discrete_sequence=['#1A365D'], template='plotly_white'
        )
        fig2.update_traces(textposition='outside')
        fig2.update_layout(xaxis_title="Engagement Rate (%)", yaxis_title="Categoría", xaxis_range=[0, res_cat['engagement_rate'].max() * 1.25])
        st.plotly_chart(fig2, use_container_width=True)

    # Gráfico 3: Mapa de calor Día x Formato
    orden_dias = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday']
    pivot_heat = df_li.pivot_table(index='content_type', columns='weekday', values='engagement_rate', aggfunc='mean')
    cols_presentes = [d for d in orden_dias if d in pivot_heat.columns]
    pivot_heat = pivot_heat[cols_presentes]
    texto_heat = pivot_heat.applymap(lambda v: f"{v:.2f}%" if pd.notna(v) else "-")

    fig3 = go.Figure(data=go.Heatmap(
        z=pivot_heat.values,
        x=pivot_heat.columns.tolist(),
        y=pivot_heat.index.tolist(),
        text=texto_heat.values,
        texttemplate="%{text}",
        colorscale="Blues",
        colorbar=dict(title="Eng. (%)")
    ))
    fig3.update_layout(
        title="Gráfico 3. Mapa de Calor: Engagement (%) por Día y Formato Visual",
        xaxis_title="Día de la Semana", yaxis_title="Formato Visual",
        template="plotly_white", height=420
    )
    st.plotly_chart(fig3, use_container_width=True)

# ------------------------------------------------------------------------------
# PESTAÑA 2: PRIORIZACIÓN SEO/AEO
# ------------------------------------------------------------------------------
with tab2:
    k1, k2, k3 = st.columns(3)
    with k1:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Keywords Estratégicas</div><p class="kpi-value">{len(df_kw)}</p><div class="kpi-sub">Plan SEO / AEO activo</div></div>', unsafe_allow_html=True)
    with k2:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Volumen Mensual Total</div><p class="kpi-value">{df_kw["search_volume"].sum():,.0f}</p><div class="kpi-sub">Búsquedas en Google (EE. UU.)</div></div>', unsafe_allow_html=True)
    with k3:
        st.markdown(f'<div class="kpi-card"><div class="kpi-title">Dificultad Promedio</div><p class="kpi-value">{df_kw["keyword_difficulty"].mean():.1f} / 100</p><div class="kpi-sub">Baja competencia (alta oportunidad)</div></div>', unsafe_allow_html=True)

    st.markdown("---")
    tier_sel = st.selectbox("Filtrar Top 10 Keywords por Nivel de Prioridad (Tier):", ["Todos", 1, 2, 3])
    sub_kw = df_kw if tier_sel == "Todos" else df_kw[df_kw['tier'] == tier_sel]
    top10_kw = sub_kw.sort_values('search_volume', ascending=False).head(10).sort_values('search_volume', ascending=True)

    col_s1, col_s2 = st.columns(2)
    with col_s1:
        fig4 = px.bar(
            top10_kw, x='search_volume', y='keyword', orientation='h',
            text=top10_kw['search_volume'].apply(lambda x: f" {x:,.0f}"),
            title=f"Gráfico 4. Top Keywords por Volumen (Tier: {tier_sel})",
            color_discrete_sequence=['#2B6CB0'], template='plotly_white',
            hover_data=['tier', 'keyword_difficulty', 'cpc_usd', 'seo_priority_score']
        )
        fig4.update_traces(textposition='outside')
        fig4.update_layout(xaxis_title="Búsquedas Mensuales", yaxis_title="Keyword", xaxis_range=[0, top10_kw['search_volume'].max() * 1.25 if len(top10_kw) > 0 else 100])
        st.plotly_chart(fig4, use_container_width=True)

    with col_s2:
        df_kw_plot = df_kw.copy()
        df_kw_plot['Tier_Label'] = "Tier " + df_kw_plot['tier'].astype(int).astype(str)
        fig5 = px.scatter(
            df_kw_plot, x='keyword_difficulty', y='cpc_usd', size='search_volume',
            color='Tier_Label', hover_name='keyword',
            title="Gráfico 5. Matriz de Oportunidad: Dificultad vs. CPC vs. Volumen",
            color_discrete_sequence=['#1A365D', '#2B6CB0', '#63B3ED'],
            template='plotly_white', size_max=40
        )
        fig5.update_layout(xaxis_title="Dificultad SEO (0-100)", yaxis_title="CPC Promedio (USD)")
        st.plotly_chart(fig5, use_container_width=True)

# ------------------------------------------------------------------------------
# PESTAÑA 3: PARRILLA PRESCRIPTIVA Y DESCARGA EXCEL
# ------------------------------------------------------------------------------
with tab3:
    num_posts = st.slider("Cantidad de publicaciones a programar en la parrilla mensual:", min_value=6, max_value=24, value=12, step=3)
    df_parrilla, fmts_win, cats_win = generar_parrilla(df_li, df_kw, top_n=num_posts)

    st.subheader("🧭 Reglas Maestras de Publicación Detectadas")
    r1, r2, r3 = st.columns(3)
    with r1:
        st.markdown('<div class="rule-box"><b>1. Ventana Óptima Laboral</b><br>Martes, Miércoles y Jueves<br><small>Mayor consistencia de engagement B2B</small></div>', unsafe_allow_html=True)
    with r2:
        st.markdown(f'<div class="rule-box"><b>2. Formatos Visuales Ganadores</b><br>{" y ".join(fmts_win)}<br><small>Duplican el rendimiento frente a solo texto</small></div>', unsafe_allow_html=True)
    with r3:
        st.markdown(f'<div class="rule-box"><b>3. Pilares Editoriales Líderes</b><br>{", ".join(cats_win)}<br><small>Rotación semanal de temáticas de alto impacto</small></div>', unsafe_allow_html=True)

    st.markdown("### 📋 Parrilla de Contenidos Automatizada")
    st.dataframe(df_parrilla, use_container_width=True, hide_index=True)

    excel_bytes = convertir_excel_bytes(df_parrilla)
    st.download_button(
        label="📥 Descargar Parrilla de Contenidos en Excel (.xlsx)",
        data=excel_bytes,
        file_name="parrilla_contenidos_oss.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        type="primary"
    )
