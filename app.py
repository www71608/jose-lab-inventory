import streamlit as st
import pandas as pd
import datetime
import numpy as np
import re
import plotly.express as px
import io # For Excel Download

# --- 1. Configuración de Página y Título ---
st.set_page_config(
    page_title="JOSE LAB.", 
    layout="wide",
    initial_sidebar_state="expanded"
)

# --- 2. CSS: SEE+SAW Gallery Style (Strict) ---
st.markdown("""
<style>
    @import url('https://fonts.googleapis.com/css2?family=Inter:wght@400;600;900&display=swap');

    .stApp {
        background-color: #FFFFFF;
        color: #000000;
        font-family: 'Inter', sans-serif;
    }
    
    [data-testid="stSidebar"] {
        background-color: #F7F7F7;
        border-right: 1px solid #E5E5E5;
    }

    h1, h2, h3 {
        color: #000000 !important;
        font-weight: 900 !important;
        letter-spacing: -0.05rem;
    }
    
    h4, h5, h6 {
        color: #000000 !important;
        font-weight: 700 !important;
    }

    [data-testid="stMetricValue"] {
        color: #000000 !important;
        font-size: 2.0rem !important; 
        font-weight: 900 !important;
        line-height: 1.1;
        overflow-wrap: break-word;
    }
    [data-testid="stMetricLabel"] {
        color: #666666 !important;
        font-size: 0.9rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.05rem;
    }

    .stButton > button {
        background-color: #000000 !important;
        color: #FFFFFF !important;
        border-radius: 0px;
        font-weight: 700;
        border: none;
        padding: 0.6rem 1.2rem;
        text-transform: uppercase;
    }
    .stButton > button:hover {
        background-color: #333333 !important;
        color: #FFFFFF !important;
    }

    .stAlert, div[data-testid="stExpander"] {
        background-color: #FFFFFF;
        border: 2px solid #000000;
        border-radius: 0px;
        color: #000000;
        box-shadow: none;
    }
    
    thead tr th {
        background-color: #000000 !important;
        color: #FFFFFF !important;
        font-weight: 700 !important;
        text-transform: uppercase;
        border: none;
    }
    tbody tr td {
        color: #000000 !important;
        border-bottom: 1px solid #E5E5E5 !important;
        font-weight: 500;
    }

    .stTabs [data-baseweb="tab-list"] {
        gap: 2rem;
    }
    .stTabs [data-baseweb="tab"] {
        font-weight: 600;
        color: #999999;
        border: none;
    }
    .stTabs [data-baseweb="tab"][aria-selected="true"] {
        color: #000000;
        font-weight: 900;
        border-bottom: 3px solid #000000;
        background-color: transparent;
    }
    
    hr {
        border-top: 2px solid #000000;
        border-bottom: none;
        opacity: 1;
    }
</style>
""", unsafe_allow_html=True)

# --- 3. 定義語言包 ---
TRANSLATIONS = {
    'zh': {
        'title': "Jose Lab.", 
        'subtitle': "THE LAB bringing clarity and strategy to OPPO’s inventory across Walmart and Bodega.",
        'sec_settings': "參數設定",
        'sec_financial': "價格表",
        'sec_filters': "全域篩選",
        'sec_npi': "NPI 策略",
        'sec_metrics': "PO 概況",
        'target_woi': "目標庫存週數",
        'growth_rate': "預估成長率 (%)",
        'seasonality': "季節係數",
        'force_npi': "NPI 0庫存強制補貨",
        'po_date': "預計 PO 下單日",
        'arrival_info': "🚚 到貨：{}\n(Lead: {} 週)",
        'upload_att': "1. 上傳 AT&T (SO+INV)",
        'upload_inv': "2. 上傳 Telcel (INV)",
        'upload_so': "3. 上傳 Telcel (SO)",
        'upload_prompt': "👋 請上傳 Excel 檔案以開始分析。",
        'loading_data': "數據處理中...",
        'loading_npi': "計算鋪貨邏輯...",
        'week_header': "📅 選擇銷量週次",
        'week_select': "選擇週次",
        'npi_select_label': "確認 NPI 機型:",
        'npi_warning': "⚠️ 未選擇 NPI 機型。",
        'store_type': "門店類型",
        'type_all': "全部",
        'type_active': "🔥 活躍",
        'type_inactive': "💤 非活躍",
        'total_po_units': "Total PO (台數)",
        'total_po_value': "Total PO (金額)",
        'deur_total': "Deur (1-8)",
        'r9_total': "R9 (9C+9E)",
        'po_breakdown': "📋 PO 機型細項 (Breakdown)",
        'tab1': "🔥 門店詳細",
        'tab2': "🗺️ 區域分析",
        'tab3': "📈 總部匯總",
        'tab_high_end': "💎 高端機分析",
        'tab4': "🧠 AI 超級診斷",
        'tab5': "🔮 未來預測",
        'tab6': "💰 促銷計算",
        'tab7': "✍️ PO 試算表",
        'tab8': "📅 2026 預測",
        'fin_set_price': "設定 ASP (平均售價)",
        'plan_checklist': "### 🎯 執行清單",
        'check_npi': "確認 NPI 訂單",
        'check_risk': "下載斷貨清單",
        'check_zombie': "下載呆滯清單",
        'high_end_title': "💎 高端機 vs A系列 結構分析",
        'he_mix_title': "📦 庫存金額佔比",
        'he_sales_title': "💳 銷售台數佔比",
        'he_table_header': "💎 RENO 系列詳細監控",
        'promo_title': "💰 促銷 ROI 計算",
        'promo_summary': "### 💵 財務預覽",
        'ai_no_data': "無資料。",
        'hygiene_title': "數據健康度",
        'hygiene_ok': "數據結構健康",
        'hygiene_bad_model': "發現未知機型: {}",
        'ai_share_sales_title': "📈 銷量全機型佔比 (Sales Share)",
        'ai_share_inv_title': "📦 庫存全機型佔比 (Inventory Share)",
        'ai_loss_title': "📉 NPI 12週斷貨潛在損失 (Cost of Inaction)",
        'ai_loss_desc': "計算公式：(預測12週銷量 - 現有庫存) * ASP。代表如果不補貨，未來一季將流失的市場價值。",
        'ai_reno_top10_title': "💎 Top 10 RENO 銷售冠軍店",
        'ai_all_top10_title': "🔥 Top 10 全機型總銷量冠軍店",
        'future_high_title': "🌟 近期高光 (Top Performers)",
        'future_low_title': "❄️ 近期低光 (Slow Moving Models)",
        'future_risk_title': "⚠️ 未來危機 (Stock Risk Alert)",
        'future_highlight_msg': "機型 **{}** 表現優異，全通路週銷量 **{:.0f}** 台，WOS **{:.1f}** 週 (健康)。",
        'future_lowlight_msg': "機型 **{}** 全通路積壓 **{:.0f}** 台，但週銷僅 **{:.1f}** 台。請考慮降價出清，勿再進貨。",
        'future_risk_msg': "機型 **{}** 買氣強勁 (週銷 {:.0f})，但庫存僅剩 {:.0f} 台，預計 **{:.1f}** 週後斷貨！",
        'future_advice_restock': "🚨 **緊急補貨**：市場缺口巨大，請立即為 **{}** 下單。",
        'promo_total_units': "預計總銷量",
        'promo_total_budget': "總預算",
        'po_manual_title': "✍️ PO 手動試算 (Manual Worksheet)",
        'po_manual_col_model': "機型 (Model)",
        'po_manual_col_telcel': "Telcel DEUR",
        'po_manual_col_att': "ATT",
        'po_manual_col_total': "TOTAL",
        'promo_detail_title': "📊 預測結果詳情 (Detailed Breakdown)",
        'promo_col_promo_price': "促銷後價格",
        'promo_col_spending': "我方支出 (50%)",
        'shop_filter_label': "門店代號 (Shop Number)",
        'clear_cache_btn': "🔄 清除快取 & 重新讀取",
        'promo_ai_advisor_title': "🤖 AI 促銷策略顧問 (AI Promo Advisor)",
        'promo_ai_zombie': "🧟 **殭屍庫存 (Zombie)**：庫存 {:,} 台 / 銷量 0",
        'promo_ai_critical': "🛑 **嚴重滯銷 (WOS > 30)**：週轉 {} 週，建議 30%-40% OFF！",
        'promo_ai_slow': "🐢 **滯銷 (WOS 12-30)**：週轉 {} 週，建議 10% OFF。",
        'promo_ai_healthy': "🟢 **健康 (Healthy)**：週轉 {} 週 (8-12週)，無需促銷。",
        'promo_ai_oos': "🔴 **缺貨風險 (OOS)**：週轉 {} 週 (<8週)，請勿促銷。",
        'promo_act_clearance': "📉 **策略：強力清倉 (Aggressive Clearance)**",
        'promo_act_stimulate': "✨ **策略：刺激買氣 (Stimulate Sales)**",
        'promo_act_bundle': "🎁 **策略：捆綁銷售 (Bundle)**",
        'promo_act_hold': "🛡️ **策略：維持原價 (Hold)**",
        'promo_impact_critical': "⚠️ **影響**：庫存嚴重積壓，需大幅降價以求快速變現。",
        'promo_impact_slow': "💡 **影響**：庫存稍高，小幅折扣可提升週轉率。",
        'promo_impact_do': "✅ **如果執行 (Action)**：預計回收現金 $ {:,.0f}，釋放 OTB 採購額度。",
        'promo_impact_dont': "❌ **如果不執行 (Inaction)**：資金積壓成本每月約 $ {:,.0f}，且機型面臨跌價風險。",
        'promo_impact_risk': "⚠️ **警告**：此機型庫存不足，促銷將導致斷貨，建議優先補貨。",
        'heatmap_title': "🗺️ 區域庫存熱力圖 (Inventory Heatmap - Red Alert)",
        'download_report_btn': "📥 下載完整戰略報告 (Excel)",
        'trend_wow_title': "📈 Tendencia Semanal (WoW)",
        'forecast_title': "🔮 2026 全年銷量預測 (分價位段)",
        'forecast_growth_label': "2026 目標增長率 (%)",
        'seg_low': "A LOW",
        'seg_mid': "A MEDIUM",
        'seg_mid_high': "A HIGH",
        'seg_high': "RENO + FIND"
    },
    'es': {
        'title': "Jose Lab.", 
        'subtitle': "THE LAB bringing clarity and strategy to OPPO’s inventory across Walmart and Bodega.",
        'sec_settings': "CONFIGURACIÓN",
        'sec_financial': "PRECIOS",
        'sec_filters': "FILTROS",
        'sec_npi': "ESTRATEGIA NPI",
        'sec_metrics': "RESUMEN PO",
        'target_woi': "Target WOS",
        'growth_rate': "Crecimiento (%)",
        'seasonality': "Factor Estacional",
        'force_npi': "Min Qty NPI (Inv 0)",
        'po_date': "Fecha PO",
        'arrival_info': "LLEGADA: {}\nLEAD TIME: {} SEM",
        'upload_att': "1. Cargar AT&T",
        'upload_inv': "2. Cargar Telcel (INV)",
        'upload_so': "3. Cargar Telcel (SO)",
        'upload_prompt': "Carga los archivos.",
        'loading_data': "PROCESANDO...",
        'loading_npi': "CALCULANDO...",
        'week_header': "Semanas de Venta",
        'week_select': "Semanas",
        'npi_select_label': "Confirmar NPI:",
        'npi_warning': "Sin NPI seleccionado.",
        'store_type': "Estado Tienda",
        'type_all': "Todas",
        'type_active': "Activas",
        'type_inactive': "Inactivas",
        'total_po_units': "Total PO (Pzs)",
        'total_po_value': "Total PO ($ Value)",
        'deur_total': "Deur",
        'r9_total': "R9",
        'po_breakdown': "📋 Desglose PO",
        'tab1': "Detalle Tienda",
        'tab2': "Regional",
        'tab3': "Resumen HQ",
        'tab_high_end': "Análisis High-End",
        'tab4': "Diagnóstico AI",
        'tab5': "Predicción",
        'tab6': "Calculadora",
        'tab7': "✍️ Hoja PO",
        'tab8': "📅 Pronóstico 2026",
        'fin_set_price': "Configurar ASP",
        'plan_checklist': "### CHECKLIST",
        'check_npi': "Confirmar PO NPI",
        'check_risk': "Descargar Lista Riesgo",
        'check_zombie': "Descargar Lista Zombie",
        'high_end_title': "High-End vs Serie A",
        'he_mix_title': "Mix Valor Inventario",
        'he_sales_title': "Mix Venta Unidades",
        'he_table_header': "Monitor Serie Reno",
        'promo_title': "Calculadora ROI",
        'promo_summary': "### RESUMEN FINANCIERO",
        'ai_no_data': "Sin datos.",
        'hygiene_title': "Salud de Datos",
        'hygiene_ok': "Datos Saludables",
        'hygiene_bad_model': "Modelos Desconocidos: {}",
        'ai_share_sales_title': "📈 Share de Venta (Sales Mix)",
        'ai_share_inv_title': "📦 Share de Inventario (Inv Mix)",
        'ai_loss_title': "📉 Costo de Oportunidad NPI (12 Sem)",
        'ai_loss_desc': "Valor de mercado perdido si no se reabastece.",
        'ai_reno_top10_title': "💎 Top 10 Tiendas RENO",
        'ai_all_top10_title': "🔥 Top 10 Tiendas Total",
        'future_high_title': "🌟 Highlights (Top Sales)",
        'future_low_title': "❄️ Lowlights (Stock Pesado / Baja Venta)",
        'future_risk_title': "⚠️ Riesgos (OOS en 4 Sem)",
        'future_highlight_msg': "Modelo **{}** líder. Venta sem **{:.0f}** pzs. WOS **{:.1f}** (Saludable).",
        'future_lowlight_msg': "Modelo **{}** tiene **{:.0f}** pzs pero venta **{:.1f}**. ¡Liquidación requerida!",
        'future_risk_msg': "Modelo **{}** vende bien ({:.0f}) pero stock bajo ({:.0f}). ¡Quiebre en **{:.1f}** sem!",
        'future_advice_restock': "🚨 **Urgente**: Generar PO para **{}** inmediatamente.",
        'promo_total_units': "Unidades Est.",
        'promo_total_budget': "Presupuesto Total",
        'po_manual_title': "✍️ Hoja de Cálculo PO (Manual)",
        'po_manual_col_model': "Modelo",
        'po_manual_col_telcel': "Telcel DEUR",
        'po_manual_col_att': "ATT",
        'po_manual_col_total': "TOTAL",
        'promo_detail_title': "📊 Detalle de Resultados (Breakdown)",
        'promo_col_promo_price': "Precio Promo",
        'promo_col_spending': "Gasto (50%)",
        'shop_filter_label': "ID Tienda (Shop Number)",
        'clear_cache_btn': "🔄 Borrar Caché y Recargar",
        'promo_ai_advisor_title': "🤖 AI Promo Advisor",
        'promo_ai_zombie': "🧟 **Zombie**: Stock {:,} / Venta 0",
        'promo_ai_critical': "🛑 **Crítico (>30 WOS)**: WOS {} sem. ¡Liquidación 30-40%!",
        'promo_ai_slow': "🐢 **Lento (12-30 WOS)**: WOS {} sem. Desc. 10%.",
        'promo_ai_healthy': "🟢 **Saludable (8-12 WOS)**: WOS {} sem. Balanceado.",
        'promo_ai_oos': "🔴 **Riesgo (<8 WOS)**: WOS {} sem. No Promocionar.",
        'promo_act_clearance': "📉 **Acción: Liquidación Agresiva**",
        'promo_act_stimulate': "✨ **Acción: Estimular Venta**",
        'promo_act_bundle': "🎁 **Acción: Bundle / Spiff**",
        'promo_act_hold': "🛡️ **Acción: Mantener Precio**",
        'promo_impact_critical': "⚠️ **Impacto**: Exceso crítico. Se requiere descuento profundo (30-40%) para mover stock.",
        'promo_impact_slow': "💡 **Impacto**: Rotación lenta. Descuento ligero (10%) para reactivar.",
        'promo_impact_do': "✅ **Si actúas**: Recuperas $ {:,.0f} en efectivo y liberas OTB.",
        'promo_impact_dont': "❌ **Si no actúas**: Costo de inventario estancado $ {:,.0f} / mes.",
        'promo_impact_risk': "⚠️ **Alerta**: Stock bajo. Promoción causará quiebre de stock.",
        'heatmap_title': "🗺️ Mapa de Calor de Inventario (Red Alert)",
        'download_report_btn': "📥 Descargar Reporte Completo (Excel)",
        'trend_wow_title': "📈 Tendencia Semanal (WoW)",
        'forecast_title': "🔮 Pronóstico 2026 (Por Segmento de Precio)",
        'forecast_growth_label': "Crecimiento 2026 (%)",
        'seg_low': "A LOW",
        'seg_mid': "A MEDIUM",
        'seg_mid_high': "A HIGH",
        'seg_high': "RENO + FIND"
    }
}

# --- 4. Language Selector ---
st.sidebar.header("Language / Idioma")
lang_choice = st.sidebar.radio("Select:", ("🇹🇼 繁體中文", "🇲🇽 Español", "🇺🇸 English"), label_visibility="collapsed")

if "繁體中文" in lang_choice: lang = 'zh'
elif "Español" in lang_choice: lang = 'es'
else: lang = 'en'
if lang == 'en': lang = 'es'

def t(key, *args):
    text = TRANSLATIONS[lang].get(key, key)
    if args: return text.format(*args)
    return text

st.title(t('title'))
st.markdown(t('subtitle'))

pd.set_option("styler.render.max_elements", 2000000)

# --- V31.1: Cache Clearing ---
if st.sidebar.button(t('clear_cache_btn')):
    st.cache_data.clear()
    st.rerun()

# --- 5. 檔案上傳區 ---
with st.container():
    c1, c2, c3 = st.columns(3)
    file_att = c1.file_uploader(t('upload_att'), type=['xlsx', 'csv'])
    file_telcel_inv = c2.file_uploader(t('upload_inv'), type=['xlsx', 'csv'])
    file_telcel_so = c3.file_uploader(t('upload_so'), type=['xlsx', 'csv'])

# --- 6. 核心處理函數 ---

def clean_week_format(val):
    s = str(val).strip()
    match = re.search(r'(\d+)', s)
    if match:
        return str(int(match.group(1)))
    return s

def normalize_model_names(df, col='MODELO OPPO'):
    if col in df.columns:
        df[col] = df[col].astype(str).str.upper().str.replace(r'\s+', '', regex=True)
        df = df[~df[col].isin(['NAN', '', 'NONE'])]
    return df

def standardize_columns(df):
    df.columns = df.columns.str.strip().str.upper()
    if 'SEMANA' in df.columns:
        df.rename(columns={'SEMANA': 'WEEK'}, inplace=True)
    df = df.loc[:, ~df.columns.duplicated()]
    if 'SUB REGION' in df.columns:
        if 'REGION' in df.columns: df = df.drop(columns=['REGION']) 
        df.rename(columns={'SUB REGION': 'REGION'}, inplace=True)
    elif 'REGION' not in df.columns: df['REGION'] = 'Unknown'
    if 'WEEK' in df.columns: df['WEEK'] = df['WEEK'].apply(clean_week_format)
    return df

def safe_read_csv(file):
    try:
        file.seek(0)
        return pd.read_csv(file)
    except UnicodeDecodeError:
        file.seek(0)
        return pd.read_csv(file, encoding='ISO-8859-1')

@st.cache_data(ttl=3600, show_spinner=False)
def get_all_weeks(files):
    weeks = set()
    for f in files:
        if f is not None:
            try:
                f.seek(0)
                if f.name.endswith('xlsx'): 
                    header = pd.read_excel(f, nrows=1)
                    week_col = None
                    for c in header.columns:
                        c_upper = str(c).upper().strip()
                        if c_upper == 'WEEK' or c_upper == 'SEMANA' or c_upper == 'WK':
                            week_col = c
                            break
                    if week_col:
                        temp = pd.read_excel(f, usecols=[week_col])
                        temp.rename(columns={week_col: 'WEEK'}, inplace=True)
                    else: temp = pd.DataFrame()
                else: 
                    temp = safe_read_csv(f)
                    temp.columns = temp.columns.str.upper()
                    if 'SEMANA' in temp.columns: temp.rename(columns={'SEMANA': 'WEEK'}, inplace=True)
                    if 'WEEK' in temp.columns: temp = temp[['WEEK']]
                
                if 'WEEK' in temp.columns:
                    w_list = temp['WEEK'].dropna().apply(clean_week_format).unique()
                    weeks.update(w_list)
                f.seek(0)
            except: pass
    try: return sorted(list(weeks), key=lambda x: int(x), reverse=True)
    except: return sorted(list(weeks), reverse=True)

def get_latest_week(df):
    if 'WEEK' not in df.columns: return None
    try:
        weeks = pd.to_numeric(df['WEEK'], errors='coerce').dropna()
        if not weeks.empty:
            return str(int(weeks.max()))
        return df['WEEK'].max()
    except: return df['WEEK'].max()

@st.cache_data(ttl=3600, show_spinner=False)
def process_att(file, selected_weeks):
    try: df = pd.read_excel(file)
    except: df = safe_read_csv(file)
    df = standardize_columns(df)
    df = normalize_model_names(df)
    df['SHOP SO'] = pd.to_numeric(df['SHOP SO'], errors='coerce').fillna(0)
    df['SHOP INV'] = pd.to_numeric(df['SHOP INV'], errors='coerce').fillna(0)
    
    if 'PROMOTOR' not in df.columns: df['PROMOTOR'] = 'No'
    def check_promotor(val):
        s = str(val).lower().strip()
        if s in ['no', 'nan', '0', '0.0', 'false', 'none', '']: return "No"
        return "Yes"
    df['Has_Promotor'] = df['PROMOTOR'].apply(check_promotor)
    if 'TIPO' not in df.columns: df['TIPO'] = 'Regular'
    else: df['TIPO'] = df['TIPO'].astype(str).str.strip().str.upper()

    # --- UPDATED: Granular Trend for Global Filtering ---
    # We keep relevant columns to allow filtering later
    trend_att = df.groupby(['WEEK', 'MODELO OPPO', 'REGION', 'SHOP NAME', 'Has_Promotor', 'TIPO'])[['SHOP SO', 'SHOP INV']].sum().reset_index()
    trend_att['Channel'] = 'AT&T'
    trend_att['SHOP NUMBER'] = trend_att['SHOP NAME']
    trend_att.rename(columns={'REGION': 'SUB REGION'}, inplace=True)
    # ----------------------------------------------------

    latest_week = get_latest_week(df)
    df_stock = df[df['WEEK'] == latest_week].groupby(['MODELO OPPO', 'SHOP NAME', 'REGION', 'Has_Promotor', 'TIPO'])['SHOP INV'].sum().reset_index()
    df_sales_filtered = df[df['WEEK'].isin(selected_weeks)].copy()
    raw_sales_data = df_sales_filtered[['WEEK', 'REGION', 'MODELO OPPO', 'SHOP SO']].copy()
    raw_sales_data['Channel'] = 'AT&T'
    raw_sales_data['SHOP NAME'] = df_sales_filtered['SHOP NAME']
    raw_sales_data['SHOP NUMBER'] = df_sales_filtered['SHOP NAME']

    divisor = len(selected_weeks) if len(selected_weeks) > 0 else 1
    df_sales_avg = df_sales_filtered.groupby(['MODELO OPPO', 'SHOP NAME'])['SHOP SO'].sum().reset_index()
    df_sales_avg['Avg_Weekly_Sales'] = df_sales_avg['SHOP SO'] / divisor
    
    final = pd.merge(df_stock, df_sales_avg[['MODELO OPPO', 'SHOP NAME', 'Avg_Weekly_Sales']], on=['MODELO OPPO', 'SHOP NAME'], how='left').fillna(0)
    final['Channel'] = 'AT&T'
    final['SHOP NUMBER'] = final['SHOP NAME']
    return final, raw_sales_data, trend_att # Updated Return

@st.cache_data(ttl=3600, show_spinner=False)
def process_telcel(file_inv, file_so, selected_weeks):
    if file_inv.name.endswith('xlsx'): df_inv = pd.read_excel(file_inv)
    else: df_inv = safe_read_csv(file_inv)
    if file_so.name.endswith('xlsx'): df_so = pd.read_excel(file_so)
    else: df_so = safe_read_csv(file_so)
    
    df_inv = standardize_columns(df_inv)
    df_so = standardize_columns(df_so) 
    df_inv = normalize_model_names(df_inv)
    df_so = normalize_model_names(df_so)
    
    df_inv['SHOP NUMBER'] = df_inv['SHOP NUMBER'].astype(str).str.strip()
    df_so['SHOP NUMBER'] = df_so['SHOP NUMBER'].astype(str).str.strip()
    df_inv['SHOP INV'] = pd.to_numeric(df_inv['SHOP INV'], errors='coerce').fillna(0)
    df_so['SHOP SO'] = pd.to_numeric(df_so['SHOP SO'], errors='coerce').fillna(0)

    # --- UPDATED: Granular Trend for Global Filtering ---
    # Merge SO and INV for all weeks to get full history with details
    t_inv = df_inv.groupby(['WEEK', 'SHOP NUMBER', 'MODELO OPPO'])['SHOP INV'].sum().reset_index()
    t_so = df_so.groupby(['WEEK', 'SHOP NUMBER', 'MODELO OPPO'])['SHOP SO'].sum().reset_index()
    trend_telcel = pd.merge(t_so, t_inv, on=['WEEK', 'SHOP NUMBER', 'MODELO OPPO'], how='outer').fillna(0)
    
    # Map Regions for filtering
    shop_region_map = df_inv[['SHOP NUMBER', 'REGION']].drop_duplicates(subset=['SHOP NUMBER'])
    trend_telcel = pd.merge(trend_telcel, shop_region_map, on='SHOP NUMBER', how='left')
    trend_telcel['REGION'] = trend_telcel['REGION'].fillna('Unknown')
    
    trend_telcel['Channel'] = 'Telcel'
    trend_telcel.rename(columns={'REGION': 'SUB REGION'}, inplace=True)
    # ----------------------------------------------------

    if 'PROMOTOR' not in df_inv.columns: df_inv['PROMOTOR'] = 'No'
    def check_promotor(val):
        s = str(val).lower().strip()
        if s in ['no', 'nan', '0', '0.0', 'false', 'none', '']: return "No"
        return "Yes"
    df_inv['Has_Promotor'] = df_inv['PROMOTOR'].apply(check_promotor)
    if 'TIPO' not in df_inv.columns: df_inv['TIPO'] = 'Regular'
    else: df_inv['TIPO'] = df_inv['TIPO'].astype(str).str.strip().str.upper()
    if 'REGION' not in df_inv.columns: df_inv['REGION'] = 'Unknown'

    latest_week = get_latest_week(df_inv)
    inv_grouped = df_inv[df_inv['WEEK'] == latest_week].groupby(['MODELO OPPO', 'SHOP NUMBER', 'SHOP NAME', 'REGION', 'Has_Promotor', 'TIPO'])['SHOP INV'].sum().reset_index()
    
    df_so_filtered = df_so[df_so['WEEK'].isin(selected_weeks)].copy()
    cols_to_drop = [c for c in df_so_filtered.columns if 'REGION' in c]
    if cols_to_drop: df_so_filtered = df_so_filtered.drop(columns=cols_to_drop)
    
    df_so_with_region = pd.merge(df_so_filtered, shop_region_map, on='SHOP NUMBER', how='left')
    df_so_with_region['REGION'] = df_so_with_region['REGION'].fillna('Unknown')
    
    raw_sales_data = df_so_with_region[['WEEK', 'REGION', 'MODELO OPPO', 'SHOP SO', 'SHOP NUMBER']].copy()
    raw_sales_data['Channel'] = 'Telcel'

    divisor = len(selected_weeks) if len(selected_weeks) > 0 else 1
    so_grouped = df_so_filtered.groupby(['MODELO OPPO', 'SHOP NUMBER'])['SHOP SO'].sum().reset_index()
    so_grouped['Avg_Weekly_Sales'] = so_grouped['SHOP SO'] / divisor

    merged = pd.merge(inv_grouped, so_grouped[['MODELO OPPO', 'SHOP NUMBER', 'Avg_Weekly_Sales']], on=['SHOP NUMBER', 'MODELO OPPO'], how='outer')
    merged['Channel'] = 'Telcel'
    merged = pd.merge(merged, shop_region_map, on='SHOP NUMBER', how='left', suffixes=('', '_map'))
    merged['REGION'] = merged['REGION'].fillna(merged['REGION_map']).fillna('Unknown')
    
    merged['SHOP INV'] = merged['SHOP INV'].fillna(0)
    merged['Avg_Weekly_Sales'] = merged['Avg_Weekly_Sales'].fillna(0)
    if 'SHOP NAME' in merged.columns: merged['SHOP NAME'] = merged['SHOP NAME'].fillna('Store ' + merged['SHOP NUMBER'].astype(str))
    if 'TIPO' in merged.columns: merged['TIPO'] = merged['TIPO'].fillna('Regular')
    if 'Has_Promotor' in merged.columns: merged['Has_Promotor'] = merged['Has_Promotor'].fillna('No')
    
    final_cols = ['MODELO OPPO', 'SHOP NUMBER', 'SHOP NAME', 'REGION', 'Has_Promotor', 'TIPO', 'SHOP INV', 'Avg_Weekly_Sales', 'Channel']
    return merged[final_cols], raw_sales_data, trend_telcel # Updated Return

def expand_npi_opportunities(df, active_npi_list):
    if not active_npi_list: return df
    df_list = []
    for channel in df['Channel'].unique():
        df_channel = df[df['Channel'] == channel].copy()
        df_channel = df_channel.loc[:, ~df_channel.columns.duplicated()]
        unique_key = 'SHOP NUMBER' if channel == 'Telcel' else 'SHOP NAME'
        cols_to_select = [unique_key, 'SUB REGION', 'Has_Promotor', 'Channel']
        if 'SHOP NAME' not in cols_to_select: cols_to_select.append('SHOP NAME')
        cols_to_select = [c for c in cols_to_select if c in df_channel.columns]
        stores = df_channel[cols_to_select].drop_duplicates(subset=[unique_key])
        if stores.empty: continue
        stores['key'] = 1
        npi_df = pd.DataFrame({'MODELO OPPO': active_npi_list, 'TIPO': 'NPI', 'key': 1})
        full_grid = pd.merge(stores, npi_df, on='key').drop('key', axis=1)
        merge_keys = [unique_key, 'MODELO OPPO']
        expanded = pd.merge(full_grid, df_channel[[unique_key, 'MODELO OPPO', 'SHOP INV', 'Avg_Weekly_Sales']], on=merge_keys, how='left')
        expanded['SHOP INV'] = expanded['SHOP INV'].fillna(0)
        expanded['Avg_Weekly_Sales'] = expanded['Avg_Weekly_Sales'].fillna(0)
        non_npi_df = df_channel[~df_channel['MODELO OPPO'].isin(active_npi_list)]
        final_channel_df = pd.concat([expanded, non_npi_df], ignore_index=True)
        agg_dict = {'SHOP INV': 'sum', 'Avg_Weekly_Sales': 'sum'}
        for c in final_channel_df.columns:
            if c not in agg_dict and c not in [unique_key, 'MODELO OPPO']:
                agg_dict[c] = 'first'
        final_channel_df = final_channel_df.groupby([unique_key, 'MODELO OPPO']).agg(agg_dict).reset_index()
        df_list.append(final_channel_df)
    if not df_list: return df
    return pd.concat(df_list, ignore_index=True)

# --- 7. 主程式邏輯 ---
if file_att and file_telcel_inv and file_telcel_so:
    
    with st.spinner(t('loading_data')):
        # V34.0 Turbo: Cache
        all_available_weeks = get_all_weeks([file_att, file_telcel_so])
        
        # --- Settings ---
        with st.sidebar.expander(t('sec_settings'), expanded=False):
            c1, c2 = st.columns(2)
            target_woi = c1.number_input(t('target_woi'), value=12)
            growth_rate = c2.slider(t('growth_rate'), -50, 50, 0) / 100
            seasonality_factor = st.slider(t('seasonality'), 0.8, 2.0, 1.0, 0.1)
            force_npi_qty = st.number_input(t('force_npi'), value=4)
            po_date = st.date_input(t('po_date'), datetime.date.today())
            lead_time_weeks = 2
            st.info(t('arrival_info', po_date + datetime.timedelta(weeks=lead_time_weeks), lead_time_weeks))
            st.markdown("---")
            st.caption(t('week_header'))
            default_selection = all_available_weeks[:4] if len(all_available_weeks) >= 4 else all_available_weeks
            selected_weeks = st.multiselect(t('week_select'), options=all_available_weeks, default=default_selection)
        
        if not selected_weeks:
            st.error(t('week_error'))
            st.stop()

        # V34.0 Turbo: Cache Data Processing
        if 'processed_data' not in st.session_state or st.session_state.get('weeks_id') != str(selected_weeks):
            df_att, raw_sales_att, trend_att = process_att(file_att, selected_weeks) # Unpack 3
            df_telcel, raw_sales_telcel, trend_telcel = process_telcel(file_telcel_inv, file_telcel_so, selected_weeks) # Unpack 3
            
            # Merge Main Data
            cols = ['Channel', 'REGION', 'SHOP NAME', 'SHOP NUMBER', 'MODELO OPPO', 'TIPO', 'SHOP INV', 'Avg_Weekly_Sales', 'Has_Promotor']
            for c in cols:
                if c not in df_att.columns: df_att[c] = None
                if c not in df_telcel.columns: df_telcel[c] = None
            
            df_all = pd.concat([df_att[cols], df_telcel[cols]], ignore_index=True)
            df_all.rename(columns={'REGION': 'SUB REGION'}, inplace=True)
            df_all = df_all.loc[:, ~df_all.columns.duplicated()]
            
            # --- UPDATED: Merge Granular Trends for Session State ---
            # Concatenate granular data to allow filtering later
            all_trends_granular = pd.concat([trend_att, trend_telcel], ignore_index=True)
            all_trends_granular['WEEK_NUM'] = pd.to_numeric(all_trends_granular['WEEK'], errors='coerce')
            all_trends_granular = all_trends_granular.sort_values('WEEK_NUM')
            # --------------------------------------------------------

            st.session_state.processed_data = df_all
            st.session_state.raw_sales_att = raw_sales_att
            st.session_state.raw_sales_telcel = raw_sales_telcel
            st.session_state.all_trends_granular = all_trends_granular # Store Granular Trend
            st.session_state.weeks_id = str(selected_weeks)

        df_all = st.session_state.processed_data
        raw_sales_att = st.session_state.raw_sales_att
        raw_sales_telcel = st.session_state.raw_sales_telcel
        all_trends_granular = st.session_state.all_trends_granular # Retrieve Granular Trend
        
        # Combine raw sales for trend analysis (Legacy logic kept for WoW)
        df_raw_sales_all = pd.concat([raw_sales_att, raw_sales_telcel], ignore_index=True)
        df_raw_sales_all.rename(columns={'REGION': 'SUB REGION'}, inplace=True)

    # --- Data Hygiene ---
    with st.expander(t('hygiene_title'), expanded=False):
        unknown_models = df_all[~df_all['MODELO OPPO'].str.contains(r'[A-Z0-9]', regex=True, na=False)]['MODELO OPPO'].unique()
        if len(unknown_models) > 0:
            st.warning(t('hygiene_bad_model', len(unknown_models)))
            st.write(unknown_models)
        else:
            st.success(t('hygiene_ok'))

    # --- Financial Layer ---
    all_models = sorted(df_all['MODELO OPPO'].dropna().unique().tolist())
    DEFAULT_PRICES = {
        'A16': 3899, 'A17': 2999, 'A38': 3499, 'A40': 3799, 'A5': 3799,
        'A57': 5999, 'A58': 3999, 'A58B': 5499, 'A58BDLE': 5499,
        'A5PRO': 5299, 'A5PRO5G': 6499, 'A60': 5699, 'A77': 4999, 
        'A78': 5499, 'A79': 6499, 'A80': 6999, 'RENO11': 8499,
        'RENO125G': 10999, 'RENO12F': 8999, 'RENO13': 13999,
        'RENO135G': 13999, 'RENO13F': 8999, 'RENO14F': 9799, 'RENO7': 6999
    }

    with st.sidebar.expander(t('sec_financial'), expanded=True):
        st.caption(t('fin_set_price'))
        initial_data = []
        for model in all_models:
            clean_model = str(model).upper().replace(" ", "")
            price = DEFAULT_PRICES.get(clean_model, 0.0)
            initial_data.append({'MODELO OPPO': model, 'ASP': float(price)})
        price_data = pd.DataFrame(initial_data)
        edited_prices = st.data_editor(
            price_data,
            column_config={
                "MODELO OPPO": st.column_config.TextColumn(t('fin_col_model'), disabled=True),
                "ASP": st.column_config.NumberColumn(t('fin_col_price'), min_value=0, step=100)
            },
            hide_index=True, use_container_width=True, key='price_editor'
        )
        price_map = dict(zip(edited_prices['MODELO OPPO'], edited_prices['ASP']))

    # --- NPI Logic ---
    with st.sidebar.expander(t('sec_npi'), expanded=False):
        detected_npis = df_all[df_all['TIPO'] == 'NPI']['MODELO OPPO'].unique().tolist()
        default_npi = detected_npis if detected_npis else (all_models[:5] if len(all_models) > 0 else [])
        final_npi_list = st.multiselect(t('npi_select_label'), options=all_models, default=default_npi)
        if not final_npi_list: st.warning(t('npi_warning'))
        st.caption(f"📦 NPI Active Models: {len(final_npi_list)}")
    
    with st.spinner(t('loading_npi')):
        df_all = expand_npi_opportunities(df_all, final_npi_list)
        if final_npi_list:
            df_all.loc[df_all['MODELO OPPO'].isin(final_npi_list), 'TIPO'] = 'NPI'
    
    df_all['ASP'] = df_all['MODELO OPPO'].map(price_map).fillna(0)

    # --- Calculations ---
    df_all['Predicted_Sales'] = df_all['Avg_Weekly_Sales'] * (1 + growth_rate) * seasonality_factor
    df_all['WOI'] = df_all.apply(lambda x: x['SHOP INV'] / x['Predicted_Sales'] if x['Predicted_Sales'] > 0 else 99, axis=1)
    
    sales_during_lead_time = df_all['Predicted_Sales'] * lead_time_weeks
    
    def calculate_po(row):
        if row['MODELO OPPO'] not in final_npi_list: return 0
        standard_po = 0
        if row['WOI'] < target_woi:
            standard_po = (target_woi - row['WOI']) * row['Predicted_Sales']
        if row['SHOP INV'] == 0:
            return max(standard_po, force_npi_qty)
        return max(standard_po, 0)

    df_all['Suggested_PO_Qty'] = df_all.apply(calculate_po, axis=1).round(0)
    df_all['Suggested_PO_Value'] = df_all['Suggested_PO_Qty'] * df_all['ASP']
    df_all['Stock_in_2w_NO_PO'] = df_all['SHOP INV'] - sales_during_lead_time

    def get_store_activity(row):
        if row['SHOP INV'] > 0 or row['Predicted_Sales'] > 0: return 'Active'
        else: return 'Inactive'
    df_all['Store_Activity'] = df_all.apply(get_store_activity, axis=1)

    # --- Binary Region Logic (R9 vs Deur) ---
    def get_region_group(val):
        s = str(val).upper().strip()
        if '9C' in s or '9E' in s:
            return 'R9 (9C+9E)'
        return 'Deur (1-8)'
    df_all['Region_Group'] = df_all['SUB REGION'].apply(get_region_group)

    # --- Filters ---
    st.sidebar.divider()
    st.sidebar.subheader(t('sec_filters'))
    activity_filter = st.sidebar.radio(t('store_type'), [t('type_all'), t('type_active'), t('type_inactive')], index=0)
    channel_options = df_all['Channel'].unique()
    channel_filter = st.sidebar.multiselect(t('channel'), options=channel_options, default=channel_options)
    
    # Shop Filter
    all_shops = sorted(df_all['SHOP NUMBER'].astype(str).unique())
    shop_filter = st.sidebar.multiselect(t('shop_filter_label'), options=all_shops)
    
    all_regions = sorted(df_all['SUB REGION'].astype(str).unique())
    agree_all_regions = st.sidebar.checkbox(t('region_all'), value=True)
    if agree_all_regions: region_filter = all_regions
    else: region_filter = st.sidebar.multiselect(t('region'), options=all_regions, default=[])
    model_options = sorted([x for x in df_all['MODELO OPPO'].unique() if str(x).lower() != 'nan'])
    agree_all_models = st.sidebar.checkbox(t('model_all'), value=True)
    if agree_all_models: model_filter = model_options
    else: model_filter = st.sidebar.multiselect(t('model'), options=model_options, default=[])

    df_calc = df_all.copy()
    if t('type_active') in activity_filter: df_calc = df_calc[df_calc['Store_Activity'] == 'Active']
    elif t('type_inactive') in activity_filter: df_calc = df_calc[df_calc['Store_Activity'] == 'Inactive']
    if channel_filter: df_calc = df_calc[df_calc['Channel'].isin(channel_filter)]
    
    # Apply Shop Filter
    if shop_filter:
        df_calc = df_calc[df_calc['SHOP NUMBER'].astype(str).isin(shop_filter)]
        
    if region_filter: df_calc = df_calc[df_calc['SUB REGION'].isin(region_filter)]
    else: df_calc = df_calc[df_calc['SUB REGION'].isin([])]
    if model_filter: df_calc = df_calc[df_calc['MODELO OPPO'].isin(model_filter)]
    else: df_calc = df_calc[df_calc['MODELO OPPO'].isin([])]

    # --- High-End vs A-Series Logic ---
    def get_model_tier(val):
        s = str(val).upper().strip()
        if s.startswith('RENO'): return 'High-End'
        if s.startswith('A'): return 'A-Series'
        return 'Other'
    df_calc['Model_Tier'] = df_calc['MODELO OPPO'].apply(get_model_tier)

    # --- Metrics ---
    grand_total = int(df_calc['Suggested_PO_Qty'].sum())
    grand_total_val = df_calc['Suggested_PO_Value'].sum()
    df_deur = df_calc[df_calc['Region_Group'] == 'Deur (1-8)']
    df_r9 = df_calc[df_calc['Region_Group'] == 'R9 (9C+9E)']
    
    st.sidebar.divider()
    st.sidebar.header(t('sec_metrics'))
    st.sidebar.metric(t('total_po_units'), f"{grand_total:,}")
    st.sidebar.metric(t('total_po_value'), f"$ {grand_total_val:,.0f}")
    c1, c2 = st.sidebar.columns(2)
    c1.metric("Deur", f"{int(df_deur['Suggested_PO_Qty'].sum()):,}")
    c2.metric("R9", f"{int(df_r9['Suggested_PO_Qty'].sum()):,}")

    st.sidebar.markdown("---")
    with st.sidebar.expander(t('po_breakdown'), expanded=True):
        tab_deur, tab_r9 = st.tabs(["Deur", "R9"])
        with tab_deur:
            po_deur = df_deur.groupby('MODELO OPPO')['Suggested_PO_Qty'].sum().reset_index()
            po_deur = po_deur[po_deur['Suggested_PO_Qty'] > 0].sort_values('Suggested_PO_Qty', ascending=False)
            st.dataframe(po_deur.style.format({'Suggested_PO_Qty': '{:,.0f}'}), hide_index=True, use_container_width=True)
        with tab_r9:
            po_r9 = df_r9.groupby('MODELO OPPO')['Suggested_PO_Qty'].sum().reset_index()
            po_r9 = po_r9[po_r9['Suggested_PO_Qty'] > 0].sort_values('Suggested_PO_Qty', ascending=False)
            st.dataframe(po_r9.style.format({'Suggested_PO_Qty': '{:,.0f}'}), hide_index=True, use_container_width=True)

    # --- Tabs ---
    tabs = st.tabs([t('tab1'), t('tab2'), t('tab3'), t('tab_high_end'), t('tab4'), t('tab5'), t('tab6'), t('tab7'), t('tab8')])

    with tabs[0]: # Detail (WoW Added)
        st.subheader(t('tab1'))
        df_view = df_calc.copy()
        
        # V34.0 WoW for Detail View
        if not df_raw_sales_all.empty:
            latest_wk = get_latest_week(df_raw_sales_all)
            if latest_wk and latest_wk.isdigit():
                prev_wk = str(int(latest_wk) - 1)
                sales_trend_shop = df_raw_sales_all[df_raw_sales_all['WEEK'].isin([latest_wk, prev_wk])].groupby(['SHOP NUMBER', 'MODELO OPPO', 'WEEK'])['SHOP SO'].sum().unstack(fill_value=0)
                if latest_wk in sales_trend_shop.columns and prev_wk in sales_trend_shop.columns:
                    sales_trend_shop['WoW %'] = ((sales_trend_shop[latest_wk] - sales_trend_shop[prev_wk]) / (sales_trend_shop[prev_wk] + 0.1) * 100)
                    df_view = pd.merge(df_view, sales_trend_shop[['WoW %']], on=['SHOP NUMBER', 'MODELO OPPO'], how='left')

        c1, c2 = st.columns(2)
        promotor_filter = c1.checkbox(t('promotor'), value=True)
        npi_only_filter = c2.checkbox(t('show_npi'), value=True)
        if promotor_filter: df_view = df_view[df_view['Has_Promotor'] == 'Yes']
        if npi_only_filter: df_view = df_view[df_view['TIPO'] == 'NPI']
        
        def get_risk_status(row):
            if row['TIPO'] == 'EOL': return t('risk_eol')
            if row['Stock_in_2w_NO_PO'] < 0: return t('risk_oos')
            if row['Stock_in_2w_NO_PO'] < 10: return t('risk_low')
            return t('risk_safe')
        df_view['Status'] = df_view.apply(get_risk_status, axis=1)
        
        def highlight_status(val):
            s = str(val)
            if any(x in s for x in ['risk_oos', 'OOS', 'Agotado', '斷貨']):
                return 'background-color: #FF5252; color: white; font-weight: bold;'
            elif any(x in s for x in ['risk_low', 'Low', 'Bajo', '危險']):
                return 'background-color: #FFD700; color: black; font-weight: bold;'
            elif 'EOL' in s:
                return 'color: #999999;'
            return ''
            
        def trend_icon_sm(val):
            if pd.isna(val): return ""
            if val > 20: return f"🔥"
            if val < -20: return f"❄️"
            return f"{val:.0f}%"

        if 'WoW %' in df_view.columns:
            df_view['Trend'] = df_view['WoW %'].apply(trend_icon_sm)
            cols_to_show = ['SHOP NUMBER', 'Channel', 'SHOP NAME', 'SUB REGION', 'Store_Activity', 'MODELO OPPO', 'TIPO', 'SHOP INV', 'Predicted_Sales', 'Trend', 'Status', 'Suggested_PO_Qty']
        else:
            cols_to_show = ['SHOP NUMBER', 'Channel', 'SHOP NAME', 'SUB REGION', 'Store_Activity', 'MODELO OPPO', 'TIPO', 'SHOP INV', 'Predicted_Sales', 'Status', 'Suggested_PO_Qty']

        st.dataframe(
            df_view[cols_to_show]
            .sort_values(by=['TIPO', 'Suggested_PO_Qty'], ascending=[False, False])
            .style.format({
                'SHOP INV': '{:.0f}', 
                'Predicted_Sales': '{:.1f}', 
                'Suggested_PO_Qty': '{:.0f}'
            })
            .applymap(highlight_status, subset=['Status']),
            use_container_width=True,
            hide_index=True
        )

    with tabs[1]: # Regional (V34.0 Heatmap Added)
        st.subheader(t('tab2'))
        
        # V34.0 Heatmap
        st.markdown(f"### {t('heatmap_title')}")
        if not df_calc.empty:
            heatmap_data = df_calc.groupby(['SUB REGION', 'MODELO OPPO'])['SHOP INV'].sum().reset_index()
            fig_heat = px.density_heatmap(
                heatmap_data, 
                x='SUB REGION', 
                y='MODELO OPPO', 
                z='SHOP INV', 
                color_continuous_scale='Reds', # V34.2 Requested Red
                title='Inventory Heatmap'
            )
            st.plotly_chart(fig_heat, use_container_width=True)
        
        region_pivot = df_calc.groupby(['Channel', 'SUB REGION', 'Region_Group', 'MODELO OPPO']).agg({
            'SHOP INV': 'sum', 'Predicted_Sales': 'sum', 'Suggested_PO_Qty': 'sum'
        }).reset_index()
        region_pivot['Region_WOI'] = region_pivot.apply(lambda x: x['SHOP INV'] / x['Predicted_Sales'] if x['Predicted_Sales'] > 0 else 99, axis=1)
        st.dataframe(region_pivot.style.format({'SHOP INV': '{:,.0f}', 'Predicted_Sales': '{:.1f}', 'Suggested_PO_Qty': '{:.0f}', 'Region_WOI': '{:.1f}'}).background_gradient(subset=['Region_WOI'], cmap='Greys_r', vmin=4, vmax=16), use_container_width=True)
        
        st.markdown(t('trend_title'))
        if not df_raw_sales_all.empty:
            trend_pivot = df_raw_sales_all.groupby(['MODELO OPPO', 'WEEK'])['SHOP SO'].sum().unstack(fill_value=0)
            try:
                sorted_cols = sorted(trend_pivot.columns, key=lambda x: int(x))
                trend_pivot = trend_pivot[sorted_cols]
            except: pass
            trend_pivot['Total'] = trend_pivot.sum(axis=1)
            trend_pivot = trend_pivot.sort_values('Total', ascending=False)
            st.dataframe(trend_pivot.style.format("{:,.0f}").background_gradient(axis=1, cmap="Greys", subset=trend_pivot.columns[:-1]), use_container_width=True)

    with tabs[2]: # HQ Summary (V34.0 WoW Trend)
        st.subheader(t('tab3'))

        # --- UPDATED: VISUALIZATION (SALES & INVENTORY TREND WITH GLOBAL FILTERS) ---
        if 'all_trends_granular' in st.session_state and not st.session_state.all_trends_granular.empty:
            
            # 1. Get the granular trend data
            trend_filtered = st.session_state.all_trends_granular.copy()
            
            # 2. Apply Global Filters (Same logic as df_calc)
            if shop_filter:
                trend_filtered = trend_filtered[trend_filtered['SHOP NUMBER'].astype(str).isin(shop_filter)]
            if region_filter:
                trend_filtered = trend_filtered[trend_filtered['SUB REGION'].isin(region_filter)]
            if model_filter:
                trend_filtered = trend_filtered[trend_filtered['MODELO OPPO'].isin(model_filter)]
            if channel_filter:
                trend_filtered = trend_filtered[trend_filtered['Channel'].isin(channel_filter)]
            
            # 3. Aggregate by Week/Channel for Plotting
            trend_agg = trend_filtered.groupby(['WEEK', 'Channel'])[['SHOP SO', 'SHOP INV']].sum().reset_index()
            
            # 4. Sort by Week Number for correct X-axis order
            trend_agg['WEEK_NUM'] = pd.to_numeric(trend_agg['WEEK'], errors='coerce')
            trend_agg = trend_agg.sort_values('WEEK_NUM')

            st.markdown("### 📊 總部匯總 (Trends - Filtered)")
            c_trend1, c_trend2 = st.columns(2)
            
            # Chart 1: Sales Trend
            with c_trend1:
                st.markdown("**銷量趨勢 (Sales)**")
                if not trend_agg.empty:
                    fig_so = px.line(trend_agg, x='WEEK', y='SHOP SO', color='Channel', markers=True, 
                                     color_discrete_map={'AT&T': '#003366', 'Telcel': '#87CEEB'}) # Dark Blue / Light Blue
                    st.plotly_chart(fig_so, use_container_width=True)
                else:
                    st.info("No Data for Chart")
            
            # Chart 2: Inventory Trend
            with c_trend2:
                st.markdown("**庫存趨勢 (Inventory)**")
                if not trend_agg.empty:
                    fig_inv = px.line(trend_agg, x='WEEK', y='SHOP INV', color='Channel', markers=True,
                                      color_discrete_map={'AT&T': '#003366', 'Telcel': '#87CEEB'})
                    st.plotly_chart(fig_inv, use_container_width=True)
                else:
                    st.info("No Data for Chart")
            st.divider()
        # ----------------------------------------------------------------------------

        pivot = df_calc.groupby(['Channel', 'TIPO', 'MODELO OPPO']).agg({
            'SHOP INV': 'sum', 'Predicted_Sales': 'sum', 'Suggested_PO_Qty': 'sum', 'Suggested_PO_Value': 'sum'
        }).reset_index()
        
        # V34.0 WoW Calculation
        if not df_raw_sales_all.empty:
            latest_wk = get_latest_week(df_raw_sales_all)
            if latest_wk and latest_wk.isdigit():
                prev_wk = str(int(latest_wk) - 1)
                sales_trend = df_raw_sales_all[df_raw_sales_all['WEEK'].isin([latest_wk, prev_wk])].groupby(['MODELO OPPO', 'WEEK'])['SHOP SO'].sum().unstack(fill_value=0)
                if latest_wk in sales_trend.columns and prev_wk in sales_trend.columns:
                    sales_trend['WoW %'] = ((sales_trend[latest_wk] - sales_trend[prev_wk]) / (sales_trend[prev_wk] + 0.1) * 100)
                    pivot = pd.merge(pivot, sales_trend[['WoW %']], on='MODELO OPPO', how='left')

        pivot['WOI'] = pivot['SHOP INV'] / pivot['Predicted_Sales']
        
        def trend_icon(val):
            if pd.isna(val): return ""
            if val > 20: return f"🔥 +{val:.1f}%"
            if val < -20: return f"❄️ {val:.1f}%"
            return f"{val:.1f}%"

        if 'WoW %' in pivot.columns:
            pivot['Trend'] = pivot['WoW %'].apply(trend_icon)
            cols = ['Channel', 'TIPO', 'MODELO OPPO', 'SHOP INV', 'Predicted_Sales', 'Suggested_PO_Qty', 'Suggested_PO_Value', 'WOI', 'Trend']
        else:
            cols = pivot.columns

        st.dataframe(pivot[cols].style.format({'SHOP INV': '{:,.0f}', 'Predicted_Sales': '{:.1f}', 'Suggested_PO_Qty': '{:.0f}', 'Suggested_PO_Value': '$ {:,.0f}', 'WOI': '{:.1f}'}).background_gradient(subset=['WOI'], cmap='Greys_r', vmin=4, vmax=16), use_container_width=True)

    with tabs[3]: # High-End Analysis
        st.subheader(t('high_end_title'))
        st.caption(t('high_end_desc'))
        
        if df_calc.empty:
            st.warning(t('ai_no_data'))
        else:
            tier_stats = df_calc.groupby('Model_Tier').agg({'SHOP INV': 'sum', 'Predicted_Sales': 'sum', 'Suggested_PO_Qty': 'sum'}).reset_index()
            df_calc['Inv_Value'] = df_calc['SHOP INV'] * df_calc['ASP']
            df_calc['Sales_Value'] = df_calc['Predicted_Sales'] * df_calc['ASP']
            tier_value_stats = df_calc.groupby('Model_Tier').agg({'Inv_Value': 'sum', 'Sales_Value': 'sum'}).reset_index()
            
            c1, c2 = st.columns(2)
            with c1:
                st.markdown(t('he_mix_title'))
                if not tier_value_stats.empty:
                    st.bar_chart(tier_value_stats.set_index('Model_Tier')['Inv_Value'], color='#000000')
            with c2:
                st.markdown(t('he_sales_title'))
                if not tier_stats.empty:
                    st.bar_chart(tier_stats.set_index('Model_Tier')['Predicted_Sales'], color='#999999')

            st.divider()
            st.markdown(t('he_table_header'))
            reno_df = df_calc[df_calc['Model_Tier'] == 'High-End'].groupby('MODELO OPPO').agg({'SHOP INV': 'sum', 'Predicted_Sales': 'sum', 'Suggested_PO_Qty': 'sum', 'Suggested_PO_Value': 'sum'}).reset_index()
            if not reno_df.empty:
                reno_df['WOI'] = reno_df['SHOP INV'] / reno_df['Predicted_Sales']
                reno_df = reno_df.sort_values('Suggested_PO_Value', ascending=False)
                st.dataframe(reno_df.style.format({'SHOP INV': '{:,.0f}', 'Predicted_Sales': '{:.1f}', 'Suggested_PO_Qty': '{:,.0f}', 'Suggested_PO_Value': '$ {:,.0f}', 'WOI': '{:.1f}'}).background_gradient(subset=['WOI'], cmap='Greys_r', vmin=4, vmax=16), use_container_width=True)
            else:
                st.info("No High-End (RENO) models found in current selection.")

    with tabs[4]: # AI Powerhouse (V30.6)
        st.subheader(t('tab4'))
        if not df_calc.empty:
            c1, c2 = st.columns(2)
            with c1:
                st.markdown(f"### {t('ai_share_sales_title')}")
                so_share = df_calc.groupby('MODELO OPPO')['Predicted_Sales'].sum().reset_index()
                fig_sales = px.pie(so_share, values='Predicted_Sales', names='MODELO OPPO', color_discrete_sequence=px.colors.sequential.Greys_r)
                st.plotly_chart(fig_sales, use_container_width=True)
            with c2:
                st.markdown(f"### {t('ai_share_inv_title')}")
                inv_share = df_calc.groupby('MODELO OPPO')['SHOP INV'].sum().reset_index()
                fig_inv = px.pie(inv_share, values='SHOP INV', names='MODELO OPPO', color_discrete_sequence=px.colors.sequential.Greys_r)
                st.plotly_chart(fig_inv, use_container_width=True)
            
            st.divider()
            st.markdown(f"### {t('ai_loss_title')}")
            st.caption(t('ai_loss_desc'))
            npi_df = df_calc[df_calc['TIPO'] == 'NPI'].copy()
            npi_df['Gap_12w'] = (npi_df['Predicted_Sales'] * 12 - npi_df['SHOP INV']).clip(lower=0)
            npi_df['Loss_Val'] = npi_df['Gap_12w'] * npi_df['ASP']
            total_loss = npi_df['Loss_Val'].sum()
            c2.metric("Total Opportunity Cost", f"$ {total_loss:,.0f}", delta="Risk", delta_color="inverse")
            if not npi_df.empty and total_loss > 0:
                loss_by_model = npi_df.groupby('MODELO OPPO')['Loss_Val'].sum().sort_values(ascending=False)
                st.bar_chart(loss_by_model, color='#000000')

    with tabs[5]: # Future & Strategy (V34.0 Download Button)
        st.subheader(t('tab5'))
        
        # V34.0 Feature: Download Report Button
        st.markdown(f"### {t('download_report_btn')}")
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df_calc.to_excel(writer, sheet_name='Full_Data', index=False)
            
            model_stats = df_calc.groupby('MODELO OPPO').agg({'SHOP INV': 'sum', 'Predicted_Sales': 'sum', 'ASP': 'max'}).reset_index()
            model_stats['WOS'] = np.where(model_stats['Predicted_Sales'] > 0, model_stats['SHOP INV'] / model_stats['Predicted_Sales'], 999)
            risks = model_stats[(model_stats['SHOP INV'] - (model_stats['Predicted_Sales'] * 4) < 0) & (model_stats['Predicted_Sales'] > 10) & (model_stats['WOS'] < 4)]
            risks.to_excel(writer, sheet_name='Urgent_Restock', index=False)
            
            zombies = df_calc[(df_calc['SHOP INV'] >= 5) & (df_calc['Predicted_Sales'] == 0)]
            zombies.to_excel(writer, sheet_name='Zombie_List', index=False)
            
        st.download_button(
            label=t('download_report_btn'),
            data=output.getvalue(),
            file_name=f"KAM_Report_{datetime.date.today()}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        )

        st.divider()
        
        # AI Promo Advisor
        st.markdown(f"### {t('promo_ai_advisor_title')}")
        heavy_stock_models = df_calc.groupby('MODELO OPPO')['SHOP INV'].sum()
        heavy_stock_list = heavy_stock_models[heavy_stock_models > 100].index.tolist()
        target_models = list(set(final_npi_list + heavy_stock_list))
        target_models.sort(key=lambda x: heavy_stock_models.get(x, 0), reverse=True)

        st.info(f"🤖 Analyzing {len(target_models)} models")

        for model in target_models:
            model_data = df_calc[df_calc['MODELO OPPO'] == model]
            total_inv = model_data['SHOP INV'].sum()
            total_sales = model_data['Predicted_Sales'].sum()
            wos = total_inv / total_sales if total_sales > 0 else 999
            
            with st.expander(f"🔎 **{model}** - Stock: {int(total_inv)} - WOS: {int(wos)}"):
                if total_sales == 0 and total_inv > 0:
                    st.error(t('promo_ai_zombie', total_inv))
                    st.write(t('promo_suggest_depth', 30))
                    st.markdown(t('promo_act_bundle'))
                elif wos > 30:
                    st.error(t('promo_ai_critical', int(wos)))
                    st.write(t('promo_suggest_depth', "30-40"))
                    st.markdown(t('promo_act_clearance'))
                elif wos > 12:
                    st.warning(t('promo_ai_slow', int(wos), int(total_inv)))
                    st.write(t('promo_suggest_depth', 10))
                    st.markdown(t('promo_act_stimulate'))
                elif wos < 8:
                    st.error(t('promo_ai_oos', int(wos)))
                    st.markdown(t('promo_act_hold'))
                else:
                    st.success(t('promo_ai_healthy', int(wos)))
                    st.markdown("✅ **Action: Maintain**")

    with tabs[6]: # Promo
        st.subheader(t('promo_title'))
        c1, c2 = st.columns(2)
        promo_start = c1.date_input("Start", datetime.date.today())
        promo_end = c2.date_input("End", datetime.date.today() + datetime.timedelta(weeks=4))
        promo_models = st.multiselect(t('promo_models_label'), options=model_options, default=final_npi_list)
        if promo_models:
            base_run_rate = df_calc[df_calc['MODELO OPPO'].isin(promo_models)].groupby('MODELO OPPO').agg({'Predicted_Sales': 'sum', 'SHOP INV': 'sum', 'ASP': 'max'}).reset_index()
            base_run_rate.rename(columns={'Predicted_Sales': 'Weekly_Velocity', 'ASP': 'Original_Price'}, inplace=True)
            base_run_rate['Promo_Depth_%'] = 0.0
            edited_df = st.data_editor(base_run_rate, column_config={"Original_Price": st.column_config.NumberColumn(disabled=True), "Promo_Depth_%": st.column_config.NumberColumn(min_value=0, max_value=100, step=1)}, hide_index=True, use_container_width=True)
            if not edited_df.empty:
                duration_weeks = (promo_end - promo_start).days / 7
                edited_df['Forecast_SO'] = edited_df['Weekly_Velocity'] * duration_weeks * (1 + edited_df['Promo_Depth_%']/100) 
                contribution_factor = 0.5 
                edited_df['Total_Spending'] = edited_df['Forecast_SO'] * edited_df['Original_Price'] * (edited_df['Promo_Depth_%']/100) * contribution_factor
                edited_df['Promo_Price'] = edited_df['Original_Price'] * (1 - edited_df['Promo_Depth_%']/100)
                st.markdown("---")
                m1, m2 = st.columns(2)
                m1.metric("Total Forecast Units", f"{int(edited_df['Forecast_SO'].sum()):,}")
                m2.metric("Total Promo Budget (50%)", f"$ {edited_df['Total_Spending'].sum():,.0f}")
                st.divider()
                breakdown_df = edited_df[['MODELO OPPO', 'Original_Price', 'Promo_Depth_%', 'Promo_Price', 'Forecast_SO', 'Total_Spending']].copy()
                st.dataframe(breakdown_df.style.format({'Original_Price': '$ {:,.0f}', 'Promo_Depth_%': '{:.0f}%', 'Promo_Price': '$ {:,.0f}', 'Forecast_SO': '{:,.0f}', 'Total_Spending': '$ {:,.0f}'}), use_container_width=True, column_config={"Promo_Price": t('promo_col_promo_price'), "Forecast_SO": t('promo_col_forecast'), "Total_Spending": t('promo_col_spending')})

    with tabs[7]: # PO Worksheet
        st.subheader(t('po_manual_title'))
        if 'po_worksheet_data' not in st.session_state:
            models_for_po = ["A5", "A5 pro 4G", "A5 pro 5G", "Reno 14 F", "A6x", "A6 pro 5G", "FIND X9 PRO"]
            st.session_state.po_worksheet_data = pd.DataFrame({
                "MODELO": models_for_po,
                "Telcel DEUR": [0] * len(models_for_po),
                "ATT": [0] * len(models_for_po)
            })
        edited_po = st.data_editor(st.session_state.po_worksheet_data, column_config={"MODELO": st.column_config.TextColumn(t('po_manual_col_model'), disabled=True), "Telcel DEUR": st.column_config.NumberColumn(t('po_manual_col_telcel'), min_value=0, step=10), "ATT": st.column_config.NumberColumn(t('po_manual_col_att'), min_value=0, step=1)}, hide_index=True, use_container_width=True, key="po_editor_widget")
        st.session_state.po_worksheet_data = edited_po
        display_df = edited_po.copy()
        display_df["TOTAL"] = display_df["Telcel DEUR"] + display_df["ATT"]
        total_telcel = display_df["Telcel DEUR"].sum()
        total_att = display_df["ATT"].sum()
        total_grand = display_df["TOTAL"].sum()
        st.divider()
        c1, c2, c3 = st.columns(3)
        c1.metric("Telcel Total", f"{total_telcel:,}")
        c2.metric("ATT Total", f"{total_att:,}")
        c3.metric("Grand Total", f"{total_grand:,}")
        st.markdown("#### 📊 計算結果 (Calculated View)")
        st.dataframe(display_df.style.format("{:,}", subset=["Telcel DEUR", "ATT", "TOTAL"]), use_container_width=True, column_config={"TOTAL": t('po_manual_col_total')})

    # --- NEW: TAB 8 (2026 Forecast with Editable Seasonality) ---
    with tabs[8]:
        st.subheader(t('forecast_title'))
        
        c_set1, c_set2 = st.columns([1, 2])
        
        with c_set1:
            st.markdown("### 1. 增長設定")
            growth_2026 = st.slider(t('forecast_growth_label'), -50, 100, 10, format="%d%%") / 100.0

        if 'all_trends_granular' in st.session_state:
            forecast_base = st.session_state.all_trends_granular.copy()
            
            # Global Filters
            if shop_filter: forecast_base = forecast_base[forecast_base['SHOP NUMBER'].astype(str).isin(shop_filter)]
            if region_filter: forecast_base = forecast_base[forecast_base['SUB REGION'].isin(region_filter)]
            if model_filter: forecast_base = forecast_base[forecast_base['MODELO OPPO'].isin(model_filter)]
            if channel_filter: forecast_base = forecast_base[forecast_base['Channel'].isin(channel_filter)]
            
            # Calculate Base (Current Average)
            weeks_count = forecast_base['WEEK'].nunique()
            if weeks_count == 0: weeks_count = 1
            current_weekly_volume = forecast_base['SHOP SO'].sum() / weeks_count
            
            with c_set1:
                st.markdown("### 2. 基準校正")
                st.caption(f"目前數據平均週銷: {int(current_weekly_volume):,}")
                manual_base = st.number_input("手動調整基準週銷量 (可選)", value=int(current_weekly_volume), step=10)
                final_base_volume = manual_base if manual_base > 0 else 1

            # Editable Seasonality Table
            with c_set2:
                st.markdown("### 3. 季節係數 (Seasonality Index)")
                if 'seasonality_df' not in st.session_state:
                    default_season = pd.DataFrame({
                        'Month': ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
                        'Index': [0.9, 0.9, 0.95, 1.0, 1.2, 1.0, 1.0, 1.0, 0.95, 1.0, 1.5, 1.8]
                    })
                    st.session_state.seasonality_df = default_season
                
                edited_seasonality = st.data_editor(
                    st.session_state.seasonality_df,
                    column_config={
                        "Index": st.column_config.NumberColumn("Weight (1.0 = Avg)", min_value=0.1, max_value=5.0, step=0.1)
                    },
                    hide_index=True,
                    use_container_width=True
                )
                season_map = dict(zip(edited_seasonality['Month'], edited_seasonality['Index']))

            # Segment Distribution Logic (UPDATED V36.0)
            def get_forecast_tier(price):
                if price < 3000: return "Unknown"
                if price <= 4499: return t('seg_low')      # A LOW
                if price <= 5999: return t('seg_mid')      # A MEDIUM
                if price <= 7999: return t('seg_mid_high') # A HIGH
                return t('seg_high')                       # RENO + FIND

            forecast_base['ASP'] = forecast_base['MODELO OPPO'].map(price_map).fillna(0)
            forecast_base['Price_Segment'] = forecast_base['ASP'].apply(get_forecast_tier)
            forecast_base = forecast_base[forecast_base['Price_Segment'] != "Unknown"]
            
            # Calculate Share per Segment based on filtered history
            seg_share = forecast_base.groupby('Price_Segment')['SHOP SO'].sum().reset_index()
            total_vol = seg_share['SHOP SO'].sum()
            seg_share['Share'] = seg_share['SHOP SO'] / total_vol if total_vol > 0 else 0
            share_map = dict(zip(seg_share['Price_Segment'], seg_share['Share']))

            # Generate Forecast Data
            forecast_rows = []
            month_list = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec']
            
            # Simple 4-4-5 mapping approximation for visualization
            weeks_per_month = [4, 4, 5, 4, 4, 5, 4, 4, 5, 4, 4, 5] 
            
            current_week = 1
            for m_idx, month in enumerate(month_list):
                month_factor = season_map.get(month, 1.0)
                n_weeks = weeks_per_month[m_idx]
                
                # Monthly Total for this month
                monthly_total_base = final_base_volume * n_weeks * (1 + growth_2026) * month_factor
                
                for w in range(n_weeks):
                    for seg, share in share_map.items():
                        vol = (monthly_total_base / n_weeks) * share
                        forecast_rows.append({
                            'Month': month,
                            'Week_Num': current_week,
                            'Price_Segment': seg,
                            'Forecast_Sales': vol
                        })
                    current_week += 1

            df_forecast = pd.DataFrame(forecast_rows)
            
            st.divider()
            
            if not df_forecast.empty:
                c_chart1, c_chart2 = st.columns(2)
                
                with c_chart1:
                    st.markdown("#### 📅 月份視圖 (Monthly View)")
                    monthly_agg = df_forecast.groupby(['Month', 'Price_Segment'])['Forecast_Sales'].sum().reset_index()
                    # Sort by Month Order
                    monthly_agg['Month'] = pd.Categorical(monthly_agg['Month'], categories=month_list, ordered=True)
                    monthly_agg = monthly_agg.sort_values('Month')
                    
                    # Updated Order for V36.0
                    fig_month = px.bar(
                        monthly_agg, x='Month', y='Forecast_Sales', color='Price_Segment',
                        category_orders={"Price_Segment": [t('seg_low'), t('seg_mid'), t('seg_mid_high'), t('seg_high')]},
                        color_discrete_sequence=['#E0E0E0', '#999999', '#4D4D4D', '#000000']
                    )
                    st.plotly_chart(fig_month, use_container_width=True)
                
                with c_chart2:
                    st.markdown("#### 📈 週次視圖 (Weekly Trend)")
                    # Updated Order for V36.0
                    fig_week = px.area(
                        df_forecast, x='Week_Num', y='Forecast_Sales', color='Price_Segment',
                        category_orders={"Price_Segment": [t('seg_low'), t('seg_mid'), t('seg_mid_high'), t('seg_high')]},
                        color_discrete_sequence=['#E0E0E0', '#999999', '#4D4D4D', '#000000']
                    )
                    st.plotly_chart(fig_week, use_container_width=True)

                # Total Table
                total_2026 = df_forecast['Forecast_Sales'].sum()
                st.metric("🏆 2026 全年預測總量", f"{int(total_2026):,}")
                
                # Summary Table (V36.0)
                st.markdown("### 📊 總量細項 (Summary)")
                summary_table = df_forecast.groupby('Price_Segment')['Forecast_Sales'].sum().reset_index()
                summary_table['Monthly_Avg'] = summary_table['Forecast_Sales'] / 12
                # Sort manually
                sorter = {t('seg_low'): 1, t('seg_mid'): 2, t('seg_mid_high'): 3, t('seg_high'): 4}
                summary_table['Order'] = summary_table['Price_Segment'].map(sorter)
                summary_table = summary_table.sort_values('Order').drop('Order', axis=1)
                
                st.dataframe(
                    summary_table.style.format({'Forecast_Sales': '{:,.0f}', 'Monthly_Avg': '{:,.0f}'}), 
                    use_container_width=True
                )
            
        else:
             st.info("請先上傳檔案以產生預測 (Please upload files).")

else:
    st.info(t('upload_prompt'))