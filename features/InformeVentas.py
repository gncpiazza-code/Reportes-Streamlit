import streamlit as st
import pandas as pd
import plotly.express as px
import ventas_analysis
from datetime import datetime

def render(uploaded_file=None):
    # --- SIDEBAR ---
    st.sidebar.markdown("---")
    st.sidebar.header("Opciones")
    
    # Switch Visual
    modo_visual = st.sidebar.radio(
        "Formato de Cantidades:",
        options=["Opcion 1: Bultos", "Opcion 2: Pallets - Bultos - Unidades"],
        index=0
    )
    complex_mode = True if "Opcion 2" in modo_visual else False

    # --- CARGA ---
    if uploaded_file:
        if 'sales_data_raw' not in st.session_state or st.session_state.get('last_file') != uploaded_file.name:
            try:
                with st.spinner("Procesando datos..."):
                    df_raw = ventas_analysis.load_sales_report(uploaded_file)
                    st.session_state['sales_data_raw'] = df_raw
                    st.session_state['last_file'] = uploaded_file.name
                    st.session_state['weekly_purchases'] = {} 
            except Exception as e:
                st.error(f"Error critico: {e}")
                return
    else:
        st.header("Sistema de Reportes")
        st.info("Carga el Excel 'Informe de Ventas'.")
        return

    df = st.session_state['sales_data_raw']
    empresa = df['dsempresa'].iloc[0] if not df.empty else "Empresa Desconocida"
    st.title(f"Reporte: {empresa}")
    
    semanas_unicas = df['periodo_label'].unique()
    master_articles = ventas_analysis.get_unique_articles(df)

    # --- ITERACION SEMANAL ---
    for semana in semanas_unicas:
        st.markdown("---")
        st.header(f"Semana: {semana}")
        
        df_week = df[df['periodo_label'] == semana]
        
        # A) STOCK
        st.subheader("1. Carga de Stock / Compras")
        
        if semana not in st.session_state['weekly_purchases']:
            plantilla = master_articles.copy()
            plantilla['Compras'] = 0.0 
            st.session_state['weekly_purchases'][semana] = plantilla

        with st.form(key=f"form_{semana}"):
            st.write("Edita la columna Compras (Bultos) y confirma.")
            
            edited_df = st.data_editor(
                st.session_state['weekly_purchases'][semana],
                column_config={
                    "cod_articulo": st.column_config.TextColumn("Cod", disabled=True),
                    "descrip": st.column_config.TextColumn("Etiqueta", disabled=True, width="medium"),
                    "Compras": st.column_config.NumberColumn(
                        "Ingresar Bultos", 
                        format="%.4f", 
                        step=0.01,
                        min_value=0.0
                    )
                },
                hide_index=True,
                use_container_width=True,
                num_rows="fixed",
                height=300
            )
            submit_btn = st.form_submit_button("Confirmar y Calcular")
        
        if submit_btn:
            st.session_state['weekly_purchases'][semana] = edited_df
            st.success("Stock actualizado.")

        # B) BALANCE
        df_stock_confirmed = st.session_state['weekly_purchases'][semana]
        ventas_semanales = df_week.groupby('cod_articulo')['cantidad_total_bultos'].sum().reset_index()
        total_compras = df_stock_confirmed['Compras'].sum()
        total_ventas = ventas_semanales['cantidad_total_bultos'].sum()
        saldo = total_compras - total_ventas
        
        c1, c2, c3 = st.columns(3)
        fmt_gen = lambda x: ventas_analysis.format_quantity_logic(x, "Standard", complex_mode)
        
        c1.metric("Ingreso Stock", fmt_gen(total_compras))
        c2.metric("Ventas Semana", fmt_gen(total_ventas))
        c3.metric("Saldo Parcial", fmt_gen(saldo))

        # C) DETALLE VENDEDOR
        st.subheader("2. Detalle por Vendedor")
        granular = df_week.groupby(['dsvendedor', 'descrip'])['cantidad_total_bultos'].sum().reset_index()
        
        if not granular.empty:
            pivot = granular.pivot_table(index='dsvendedor', columns='descrip', values='cantidad_total_bultos', aggfunc='sum', fill_value=0)
            
            pivot_display = pivot.copy()
            for col in pivot_display.columns:
                pivot_display[col] = pivot_display[col].apply(
                    lambda x: ventas_analysis.format_quantity_logic(x, col, complex_mode)
                )
                
            with st.expander(f"Ver Tabla Vendedores ({semana})"):
                st.dataframe(pivot_display, use_container_width=True)

    # --- DASHBOARD GLOBAL ---
    st.markdown("---")
    st.header("ANALISIS GLOBAL")

    # Preparar Datos Balance
    list_compras = list(st.session_state['weekly_purchases'].values())
    balance_global = pd.DataFrame()
    
    if list_compras:
        df_compras_total = pd.concat(list_compras).groupby(['cod_articulo', 'descrip'])['Compras'].sum().reset_index()
        df_ventas_total = df.groupby(['cod_articulo'])['cantidad_total_bultos'].sum().reset_index()
        df_ventas_total.rename(columns={'cantidad_total_bultos': 'Total Vendido'}, inplace=True)
        
        balance_global = pd.merge(df_compras_total, df_ventas_total, on='cod_articulo', how='left').fillna(0)
        balance_global['Stock Final'] = balance_global['Compras'] - balance_global['Total Vendido']

        # Tabla Balance
        st.subheader("Balance Total")
        df_display = balance_global.copy()
        for col in ['Compras', 'Total Vendido', 'Stock Final']:
            df_display[col] = df_display.apply(lambda x: ventas_analysis.format_quantity_logic(x[col], x['descrip'], complex_mode), axis=1)
        
        st.dataframe(df_display[['descrip', 'Compras', 'Total Vendido', 'Stock Final']], use_container_width=True, hide_index=True)

    # --- TABLERO INTERACTIVO (POWER BI) ---
    st.markdown("---")
    st.subheader("Tablero Interactivo")
    
    # Listas completas
    all_weeks = list(df['periodo_label'].unique())
    all_vendors = sorted(list(df['dsvendedor'].unique()))
    all_articles = sorted(list(df['descrip'].unique()))
    all_clients = sorted(list(df['nomcli'].unique()))

    # Filtros
    c_f1, c_f2, c_f3, c_f4 = st.columns(4)
    
    def filter_ui(label, options, key_prefix):
        check_all = st.checkbox(f"Todos ({label})", value=True, key=f"all_{key_prefix}")
        if check_all: return options
        else: return st.multiselect(f"Filtrar {label}", options, key=f"multi_{key_prefix}")

    with c_f1: sel_semanas = filter_ui("Semanas", all_weeks, "sem")
    with c_f2: sel_vendedores = filter_ui("Vendedores", all_vendors, "vend")
    with c_f3: sel_articulos = filter_ui("Etiquetas", all_articles, "art")
    with c_f4: sel_clientes = filter_ui("Clientes", all_clients, "cli")
    
    # Aplicar Filtros
    df_filt = df.copy()
    if sel_semanas: df_filt = df_filt[df_filt['periodo_label'].isin(sel_semanas)]
    if sel_vendedores: df_filt = df_filt[df_filt['dsvendedor'].isin(sel_vendedores)]
    if sel_articulos: df_filt = df_filt[df_filt['descrip'].isin(sel_articulos)]
    if sel_clientes: df_filt = df_filt[df_filt['nomcli'].isin(sel_clientes)]
    
    if not df_filt.empty:
        # Pestañas
        tab1, tab2, tab3 = st.tabs(["Por Etiqueta", "Por Vendedor", "Por Cliente"])
        
        with tab1:
            agrupado = df_filt.groupby('descrip')['cantidad_total_bultos'].sum().reset_index().sort_values('cantidad_total_bultos', ascending=True)
            fig = px.bar(agrupado, y='descrip', x='cantidad_total_bultos', orientation='h', title="Ventas Bultos", text_auto=True)
            st.plotly_chart(fig, use_container_width=True)
            
        with tab2:
            agrupado = df_filt.groupby('dsvendedor')['cantidad_total_bultos'].sum().reset_index().sort_values('cantidad_total_bultos', ascending=False)
            fig = px.bar(agrupado, x='dsvendedor', y='cantidad_total_bultos', title="Ventas Bultos", text_auto=True)
            st.plotly_chart(fig, use_container_width=True)
            
        with tab3:
            agrupado = df_filt.groupby('nomcli')['cantidad_total_bultos'].sum().reset_index().sort_values('cantidad_total_bultos', ascending=False)
            agrupado['cantidad_total_bultos'] = agrupado['cantidad_total_bultos'].apply(lambda x: f"{x:g} Bultos")
            st.dataframe(agrupado, use_container_width=True)
    else:
        st.warning("Sin datos para los filtros seleccionados.")

    # --- BOTON DE EXPORTAR (AL FINAL) ---
    st.markdown("---")
    st.subheader("Descargar Reporte")
    
    fecha_hoy = datetime.now().strftime("%Y-%m-%d")
    nombre_clean = empresa.replace(" ", "_")
    filename = f"Reporte_{nombre_clean}_{fecha_hoy}.xlsx"
    
    # Generar Excel
    excel_data = ventas_analysis.generate_enhanced_excel(
        df, balance_global, empresa, fecha_hoy, st.session_state['weekly_purchases']
    )
    
    st.download_button("Descargar Excel Completo", excel_data, filename, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")