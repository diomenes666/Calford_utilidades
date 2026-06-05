import streamlit as st
import pandas as pd
import numpy as np
from sqlalchemy import text
import io
import datetime
import plotly.express as px
import plotly.graph_objects as go
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# 1. Page Configuration & Custom Premium Styling
st.set_page_config(
    page_title="Control de Utilidades - Calford Import",
    page_icon="💼",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Premium CSS Styling
st.markdown("""
    <style>
    /* Global Styles */
    @import url('https://fonts.googleapis.com/css2?family=Outfit:wght@300;400;600;700&display=swap');
    
    html, body, [class*="css"] {
        font-family: 'Outfit', sans-serif;
    }
    
    /* KPI Card styling */
    .kpi-container {
        background: #111827; /* Fondo oscuro sólido premium */
        border-radius: 16px;
        padding: 24px;
        border: 1px solid #1F2937;
        box-shadow: 0 8px 32px 0 rgba(0, 0, 0, 0.25);
        margin-bottom: 20px;
        transition: transform 0.3s ease;
    }
    .kpi-container:hover {
        transform: translateY(-5px);
        border: 1px solid #374151;
    }
    .kpi-title {
        font-size: 14px;
        color: #9CA3AF;
        text-transform: uppercase;
        font-weight: 600;
        letter-spacing: 1.2px;
        margin-bottom: 8px;
    }
    .kpi-value {
        font-size: 32px;
        font-weight: 700;
        color: #FFFFFF; /* Blanco sólido visible sobre fondo oscuro */
        margin-bottom: 4px;
    }
    .kpi-sub {
        font-size: 12px;
        color: #10B981;
        font-weight: 500;
    }
    .kpi-sub-negative {
        font-size: 12px;
        color: #EF4444;
        font-weight: 500;
    }
    
    /* Header styling */
    .header-title {
        font-size: 40px;
        font-weight: 700;
        background: linear-gradient(135deg, #1E88E5 0%, #1565C0 100%);
        -webkit-background-clip: text;
        -webkit-text-fill-color: transparent;
        margin-bottom: 5px;
    }
    .header-subtitle {
        font-size: 16px;
        color: #8A99AD;
        margin-bottom: 25px;
    }
    </style>
""", unsafe_allow_html=True)

# 2. Authentication Logic
if 'authenticated' not in st.session_state:
    st.session_state['authenticated'] = False

with st.sidebar:
    st.markdown("<h2 style='text-align: center; color: #1E88E5;'>🔐 Acceso Sistema</h2>", unsafe_allow_html=True)
    st.markdown("---")
    
    if not st.session_state['authenticated']:
        username = st.text_input("Usuario", placeholder="Ingresa usuario")
        password = st.text_input("Contraseña", type="password", placeholder="Ingresa contraseña")
        login_btn = st.button("Iniciar Sesión", use_container_width=True)
        
        if login_btn:
            try:
                secret_user = st.secrets["credentials"]["username"]
                secret_pass = st.secrets["credentials"]["password"]
                if username == secret_user and password == secret_pass:
                    st.session_state['authenticated'] = True
                    st.session_state['username'] = username
                    st.success("¡Acceso concedido!")
                    st.rerun()
                else:
                    st.error("Usuario o contraseña incorrectos.")
            except KeyError:
                st.error("Error: Configura el archivo .streamlit/secrets.toml con las credenciales correspondientes.")
    else:
        st.markdown(f"<p style='text-align: center;'>Bienvenido, <b>{st.session_state['username']}</b></p>", unsafe_allow_html=True)
        logout_btn = st.button("Cerrar Sesión", use_container_width=True)
        if logout_btn:
            st.session_state['authenticated'] = False
            st.session_state['username'] = None
            st.success("Sesión cerrada.")
            st.rerun()

# 3. Stop App Execution if Not Authenticated
if not st.session_state['authenticated']:
    st.markdown("<div style='text-align: center; margin-top: 100px;'>", unsafe_allow_html=True)
    st.markdown("<h1 class='header-title'>💼 Control Financiero de Utilidades</h1>", unsafe_allow_html=True)
    st.markdown("<p style='font-size: 18px; color: #8A99AD;'>Por favor, inicia sesión desde el panel lateral para visualizar la información confidencial de utilidades y stock de Calford Import.</p>", unsafe_allow_html=True)
    st.markdown("</div>", unsafe_allow_html=True)
    st.stop()

# 4. Database Connection & Schema Auto-Creation
try:
    conn = st.connection("postgresql", type="sql")
    
    # Auto-initialize table if it does not exist
    with conn.session as session:
        session.execute(text("""
            CREATE TABLE IF NOT EXISTS reporte_guias (
                guia_eer VARCHAR(100) PRIMARY KEY,
                fecha_importacion DATE NULL,
                costo_usd DECIMAL(12, 2) DEFAULT 0.00,
                venta_usd DECIMAL(12, 2) DEFAULT 0.00,
                actualizado_el TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            );
        """))
        session.commit()
except Exception as e:
    st.error(f"Error al conectar con Supabase: {e}")
    st.stop()

# Helper to load data in real-time
def load_db_data():
    try:
        # We query with ttl=0 to bypass internal caches and get actual DB values
        df = conn.query("SELECT guia_eer, fecha_importacion, costo_usd, venta_usd, actualizado_el FROM reporte_guias ORDER BY fecha_importacion DESC, guia_eer ASC;", ttl=0)
        # Ensure correct datatypes
        df['costo_usd'] = df['costo_usd'].astype(float)
        df['venta_usd'] = df['venta_usd'].astype(float)
        df['fecha_importacion'] = pd.to_datetime(df['fecha_importacion']).dt.date
        return df
    except Exception as e:
        st.error(f"Error al descargar la data de Supabase: {e}")
        return pd.DataFrame()

# Premium formatted Excel exporter
def to_excel_premium(df_sold, df_stock):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Sheet 1: Vendidos
        df_sold_to_write = df_sold.copy()[['guia_eer', 'fecha_importacion', 'costo_usd', 'venta_usd', 'utilidad_usd', 'ganancia_pct']]
        df_sold_to_write.columns = ['Guía EER', 'Fecha Importación', 'Costo USD', 'Venta USD', 'Utilidad USD', '% Ganancia']
        df_sold_to_write.to_excel(writer, index=False, sheet_name='Reporte Utilidades')
        
        # Sheet 2: Stock Disponible
        df_stock_to_write = df_stock.copy()[['guia_eer', 'fecha_importacion', 'costo_usd']]
        df_stock_to_write.columns = ['Guía EER', 'Fecha Importación', 'Costo USD']
        df_stock_to_write.to_excel(writer, index=False, sheet_name='Stock Disponible')
        
        workbook = writer.book
        
        # Style Definitions
        header_font = Font(name='Segoe UI', size=11, bold=True, color='FFFFFF')
        header_fill = PatternFill(start_color='1F4E78', end_color='1F4E78', fill_type='solid') # Slate Blue
        header_alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        
        thin_border = Border(
            left=Side(style='thin', color='D9D9D9'),
            right=Side(style='thin', color='D9D9D9'),
            top=Side(style='thin', color='D9D9D9'),
            bottom=Side(style='thin', color='D9D9D9')
        )
        
        data_font = Font(name='Segoe UI', size=10)
        
        # Style Sheets
        for sheet_name in ['Reporte Utilidades', 'Stock Disponible']:
            ws = writer.sheets[sheet_name]
            
            # Format Headers
            for col_num in range(1, ws.max_column + 1):
                cell = ws.cell(row=1, column=col_num)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = thin_border
                
            # Format Data
            for row in range(2, ws.max_row + 1):
                for col in range(1, ws.max_column + 1):
                    cell = ws.cell(row=row, column=col)
                    cell.font = data_font
                    cell.border = thin_border
                    
                    val = cell.value
                    col_name = ws.cell(row=1, column=col).value
                    
                    if isinstance(val, (int, float)):
                        cell.alignment = Alignment(horizontal='right')
                        if 'pct' in str(col_name).lower() or '%' in str(col_name).lower() or 'ganancia' in str(col_name).lower():
                            cell.number_format = '0.0"%"'
                        else:
                            cell.number_format = '$#,##0.00'
                    elif isinstance(val, (datetime.date, datetime.datetime, pd.Timestamp)) or 'fecha' in str(col_name).lower():
                        cell.alignment = Alignment(horizontal='center')
                    else:
                        cell.alignment = Alignment(horizontal='left')
                        
            # Auto-fit Column Width
            for col in ws.columns:
                max_len = 0
                col_letter = get_column_letter(col[0].column)
                for cell in col:
                    val_str = str(cell.value or '')
                    if len(val_str) > max_len:
                        max_len = len(val_str)
                ws.column_dimensions[col_letter].width = max(max_len + 3, 12)
                
    return output.getvalue()

# 5. Header Area
st.markdown("<h1 class='header-title'>💼 Sistema de Control de Utilidades</h1>", unsafe_allow_html=True)
st.markdown("<p class='header-subtitle'>Control financiero incremental en tiempo real de importaciones y ventas de Calford Import</p>", unsafe_allow_html=True)

# 6. Load Fresh Data
df_raw = load_db_data()

# 7. Navigation Tabs
tab1, tab2, tab3 = st.tabs(["📈 Reporte de Utilidades", "📦 Stock Disponible", "📤 Cargar Archivos"])

# TAB 3: LOAD FILES (We define this first in thought/code flow as it fills the DB)
with tab3:
    st.markdown("### 📤 Carga Incremental de Datos")
    st.info("La carga se realiza mediante un proceso de **UPSERT**. Los registros nuevos se guardan, y los existentes se actualizan respetando las ventas o costos ya guardados.")
    
    col_u1, col_u2 = st.columns(2)
    
    with col_u1:
        st.subheader("1. Archivo de Costos")
        st.caption("Sube el documento de importación y costos (ej. Excel con hoja 'RICARDO', donde las columnas inician en la fila física 4).")
        file_costs = st.file_uploader("Subir Archivo de Costos", type=["xlsx", "xls"], key="uploader_costs")
        
        if file_costs is not None:
            try:
                # Load excel skipping headers
                df_costs = pd.read_excel(file_costs, sheet_name='RICARDO', skiprows=3)
                
                # Clean and validate
                df_costs = df_costs.dropna(subset=['GUIA EER'])
                df_costs['GUIA EER'] = df_costs['GUIA EER'].astype(str).str.strip()
                
                df_costs = df_costs.rename(columns={
                    'GUIA EER': 'guia_eer',
                    'FECHA': 'fecha_importacion',
                    'TOTAL US$': 'costo_usd'
                })
                
                df_costs['costo_usd'] = pd.to_numeric(df_costs['costo_usd'], errors='coerce').fillna(0.0)
                df_costs['fecha_importacion'] = pd.to_datetime(df_costs['fecha_importacion'], errors='coerce')
                
                # Check for invalid dates
                df_costs['fecha_importacion'] = df_costs['fecha_importacion'].where(df_costs['fecha_importacion'].notnull(), None)
                
                # DB fields
                df_costs_db = df_costs[['guia_eer', 'fecha_importacion', 'costo_usd']].copy()
                
                if st.button("Guardar/Actualizar Costos en Supabase", type="primary"):
                    with st.spinner("Guardando en la base de datos..."):
                        params = []
                        for _, r in df_costs_db.iterrows():
                            # Format date for postgres
                            f_date = r['fecha_importacion'].date().isoformat() if r['fecha_importacion'] is not None else None
                            params.append({
                                "guia_eer": r['guia_eer'],
                                "fecha_importacion": f_date,
                                "costo_usd": float(r['costo_usd'])
                            })
                            
                        # Batch execution
                        with conn.session as session:
                            session.execute(
                                text("""
                                    INSERT INTO reporte_guias (guia_eer, fecha_importacion, costo_usd)
                                    VALUES (:guia_eer, :fecha_importacion, :costo_usd)
                                    ON CONFLICT (guia_eer)
                                    DO UPDATE SET
                                        fecha_importacion = EXCLUDED.fecha_importacion,
                                        costo_usd = EXCLUDED.costo_usd,
                                        actualizado_el = CURRENT_TIMESTAMP;
                                """),
                                params
                            )
                            session.commit()
                            
                        st.success(f"¡Carga de costos exitosa! Se procesaron {len(params)} guías.")
                        # Force refresh
                        st.rerun()
            except Exception as e:
                st.error(f"Error al procesar el archivo de costos: {e}")
                
    with col_u2:
        st.subheader("2. Archivo de Ventas")
        st.caption("Sube el documento de ventas (ej. Excel .xlsm con hoja 'TRACKING', donde se agrupa por la columna 'GUIA' y suma 'MONTO A FACTURAR').")
        file_sales = st.file_uploader("Subir Archivo de Ventas", type=["xlsx", "xlsm"], key="uploader_sales")
        
        if file_sales is not None:
            try:
                # Load sheet 'TRACKING'
                df_sales = pd.read_excel(file_sales, sheet_name='TRACKING')
                
                # Clean and validate
                df_sales = df_sales.dropna(subset=['GUIA'])
                df_sales['GUIA'] = df_sales['GUIA'].astype(str).str.strip()
                
                df_sales['MONTO A FACTURAR'] = pd.to_numeric(df_sales['MONTO A FACTURAR'], errors='coerce').fillna(0.0)
                
                # Group by and aggregate
                df_sales_grouped = df_sales.groupby('GUIA', as_index=False)['MONTO A FACTURAR'].sum()
                df_sales_grouped = df_sales_grouped.rename(columns={
                    'GUIA': 'guia_eer',
                    'MONTO A FACTURAR': 'venta_usd'
                })
                
                if st.button("Guardar/Actualizar Ventas en Supabase", type="primary"):
                    with st.spinner("Guardando en la base de datos..."):
                        params = []
                        for _, r in df_sales_grouped.iterrows():
                            params.append({
                                "guia_eer": r['guia_eer'],
                                "venta_usd": float(r['venta_usd'])
                            })
                            
                        # Batch execution
                        with conn.session as session:
                            session.execute(
                                text("""
                                    INSERT INTO reporte_guias (guia_eer, venta_usd)
                                    VALUES (:guia_eer, :venta_usd)
                                    ON CONFLICT (guia_eer)
                                    DO UPDATE SET
                                        venta_usd = EXCLUDED.venta_usd,
                                        actualizado_el = CURRENT_TIMESTAMP;
                                """),
                                params
                            )
                            session.commit()
                            
                        st.success(f"¡Carga de ventas exitosa! Se actualizaron {len(params)} guías.")
                        # Force refresh
                        st.rerun()
            except Exception as e:
                st.error(f"Error al procesar el archivo de ventas: {e}")

# Process and prepare datasets for reports
if not df_raw.empty:
    # Build complete report on the fly
    df_report = df_raw.copy()
    
    # Calculate columns
    df_report['utilidad_usd'] = df_report['venta_usd'] - df_report['costo_usd']
    
    # Gain Percentage calculation (Handle divide by zero safely)
    df_report['ganancia_pct'] = 0.0
    valid_cost = df_report['costo_usd'] > 0
    df_report.loc[valid_cost, 'ganancia_pct'] = (df_report.loc[valid_cost, 'utilidad_usd'] / df_report.loc[valid_cost, 'costo_usd']) * 100
    
    # 7.1. --- FECHA FILTERS IN INTERFACE ---
    dates = df_report['fecha_importacion'].dropna()
    if not dates.empty:
        min_date = min(dates)
        max_date = max(dates)
    else:
        min_date = datetime.date.today() - datetime.timedelta(days=60)
        max_date = datetime.date.today()
        
    st.markdown("### 📅 Filtro por Fecha de Importación")
    col_f1, col_f2, col_f3 = st.columns([2, 2, 8])
    with col_f1:
        start_date = st.date_input("Fecha Inicio", value=min_date, min_value=min_date, max_value=max_date)
    with col_f2:
        end_date = st.date_input("Fecha Fin", value=max_date, min_value=min_date, max_value=max_date)
        
    # Filtrar el reporte por el rango de fechas seleccionado para la visualización en interfaz
    df_report_interface = df_report[
        (df_report['fecha_importacion'] >= start_date) & 
        (df_report['fecha_importacion'] <= end_date)
    ].copy()
    
    # 7.2. --- REGLAS DE NEGOCIO PARA INTERFAZ ---
    # TABLA UTILIDADES (INTERFAZ): Solo guías que tienen Costo > 0 y Venta > 0 simultáneamente
    df_sold_interface = df_report_interface[
        (df_report_interface['venta_usd'] > 0) & 
        (df_report_interface['costo_usd'] > 0)
    ].copy()
    
    # STOCK DISPONIBLE (INTERFAZ): Guías con Costo > 0 y Venta == 0
    df_stock_interface = df_report_interface[
        (df_report_interface['venta_usd'] == 0) & 
        (df_report_interface['costo_usd'] > 0)
    ].copy()
    
    # CALCULATE KPIs (Basados en el conjunto filtrado de la interfaz para consistencia)
    total_cost_sold = df_sold_interface['costo_usd'].sum()
    total_sales = df_sold_interface['venta_usd'].sum()
    total_utility = total_sales - total_cost_sold
    overall_gain_pct = (total_utility / total_cost_sold * 100) if total_cost_sold > 0 else 0.0
else:
    df_report = pd.DataFrame()
    df_sold_interface = pd.DataFrame()
    df_stock_interface = pd.DataFrame()
    total_cost_sold = 0.0
    total_sales = 0.0
    total_utility = 0.0
    overall_gain_pct = 0.0
    start_date = datetime.date.today()
    end_date = datetime.date.today()

# TAB 1: REPORT OF UTILIDADES (SOLD)
with tab1:
    if df_sold_interface.empty:
        st.warning("No hay guías vendidas que cumplan con tener costos y ventas en el rango de fechas seleccionado.")
    else:
        # Display KPI cards (Letras blancas sólidas y colores de estados sobre fondo oscuro)
        kpi_col1, kpi_col2, kpi_col3, kpi_col4 = st.columns(4)
        
        with kpi_col1:
            st.markdown(f"""
                <div class="kpi-container">
                    <div class="kpi-title">Costo Vendido</div>
                    <div class="kpi-value">${total_cost_sold:,.2f}</div>
                    <span class="kpi-sub" style="color: #9CA3AF;">Total costo de lo vendido</span>
                </div>
            """, unsafe_allow_html=True)
            
        with kpi_col2:
            st.markdown(f"""
                <div class="kpi-container">
                    <div class="kpi-title">Venta Total</div>
                    <div class="kpi-value">${total_sales:,.2f}</div>
                    <span class="kpi-sub" style="color: #9CA3AF;">Total facturado</span>
                </div>
            """, unsafe_allow_html=True)
            
        with kpi_col3:
            st.markdown(f"""
                <div class="kpi-container">
                    <div class="kpi-title">Utilidad Total</div>
                    <div class="kpi-value" style="color: {'#10B981' if total_utility >= 0 else '#EF4444'};">${total_utility:,.2f}</div>
                    <span class="{'kpi-sub' if total_utility >= 0 else 'kpi-sub-negative'}">Venta - Costo Vendido</span>
                </div>
            """, unsafe_allow_html=True)
            
        with kpi_col4:
            st.markdown(f"""
                <div class="kpi-container">
                    <div class="kpi-title">% Ganancia General</div>
                    <div class="kpi-value" style="color: {'#10B981' if overall_gain_pct >= 0 else '#EF4444'};">{overall_gain_pct:.2f}%</div>
                    <span class="{'kpi-sub' if overall_gain_pct >= 0 else 'kpi-sub-negative'}">Utilidad / Costo Vendido</span>
                </div>
            """, unsafe_allow_html=True)
            
        st.markdown("### 📊 Detalle de Guías Facturadas")
        
        # Display Interactive Table
        df_sold_display = df_sold_interface[['guia_eer', 'fecha_importacion', 'costo_usd', 'venta_usd', 'utilidad_usd', 'ganancia_pct']].copy()
        
        st.dataframe(
            df_sold_display,
            column_config={
                "guia_eer": st.column_config.TextColumn("Guía EER"),
                "fecha_importacion": st.column_config.DateColumn("Fecha Importación", format="YYYY-MM-DD"),
                "costo_usd": st.column_config.NumberColumn("Costo USD", format="$%,.2f"),
                "venta_usd": st.column_config.NumberColumn("Venta USD", format="$%,.2f"),
                "utilidad_usd": st.column_config.NumberColumn("Utilidad USD", format="$%,.2f"),
                "ganancia_pct": st.column_config.NumberColumn("% Ganancia", format="%.2f%%")
            },
            use_container_width=True,
            hide_index=True
        )

# TAB 2: STOCK DISPONIBLE
with tab2:
    if df_stock_interface.empty:
        st.info("No hay stock disponible registrado en el rango de fechas seleccionado.")
    else:
        total_value_stock = df_stock_interface['costo_usd'].sum()
        
        # Display KPI for Stock value
        st.markdown(f"""
            <div style="max-width: 300px;">
                <div class="kpi-container">
                    <div class="kpi-title">Valor en Stock</div>
                    <div class="kpi-value">${total_value_stock:,.2f}</div>
                    <span class="kpi-sub" style="color: #60A5FA;">Capital inmovilizado en stock</span>
                </div>
            </div>
        """, unsafe_allow_html=True)
        
        st.markdown("### 📦 Detalle de Stock Disponible (Sin Venta)")
        df_stock_display = df_stock_interface[['guia_eer', 'fecha_importacion', 'costo_usd']].copy()
        
        st.dataframe(
            df_stock_display,
            column_config={
                "guia_eer": st.column_config.TextColumn("Guía EER"),
                "fecha_importacion": st.column_config.DateColumn("Fecha Importación", format="YYYY-MM-DD"),
                "costo_usd": st.column_config.NumberColumn("Costo de Stock USD", format="$%,.2f")
            },
            use_container_width=True,
            hide_index=True
        )

# 8. Premium Export Button
if not df_raw.empty:
    st.sidebar.markdown("---")
    st.sidebar.markdown("### 📥 Descargar Reporte")
    st.sidebar.caption("Configura el alcance y rango de fechas para el reporte consolidado de Excel:")
    
    excel_scope = st.sidebar.radio(
        "Alcance de la descarga:",
        options=["Descargar todo (Historial completo)", "Descargar según fechas filtradas"],
        index=0,
        key="excel_scope_selection"
    )
    
    # Preparar data completa para el Excel sin restricciones de filtro (pero sí separando vendidos y stock)
    if excel_scope == "Descargar todo (Historial completo)":
        # En el excel va TODA la data
        df_sold_excel = df_report[df_report['venta_usd'] > 0].copy()
        df_stock_excel = df_report[df_report['venta_usd'] == 0].copy()
    else:
        # Filtrado por fechas pero incluyendo toda la data de ese rango (incluso si tienen venta sin costo)
        df_report_filtered = df_report[
            (df_report['fecha_importacion'] >= start_date) & 
            (df_report['fecha_importacion'] <= end_date)
        ].copy()
        df_sold_excel = df_report_filtered[df_report_filtered['venta_usd'] > 0].copy()
        df_stock_excel = df_report_filtered[df_report_filtered['venta_usd'] == 0].copy()
        
    excel_data = to_excel_premium(df_sold_excel, df_stock_excel)
    
    st.sidebar.download_button(
        label="📥 Descargar Reporte (.xlsx)",
        data=excel_data,
        file_name=f"Reporte_Consolidado_Calford_{datetime.date.today().strftime('%Y-%m-%d')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True
    )
