import pandas as pd
import numpy as np
from datetime import timedelta
import io

# Definicion de columnas esperadas
REQUIRED_COLUMNS = [
    'dsempresa', 'fecha_pedido', 'fecha_factura', 'anulado', 'cod_tipo_docs',
    'nro_documento', 'codi_cliente', 'nomcli', 'descanal', 'dessubcanal',
    'c_perso', 'dsvendedor', 'ruta', 'cod_articulo', 'descrip',
    'cantidad_total_bultos', 'importe_final', 'cantidad_total_unidades'
]

# Constantes de conversion
BULTOS_PER_PALLET = 60
UNITS_PER_BULTO = 250
# SE ELIMINARON LOS CARTONES

PAPER_UNITS = 1000
KEYWORD_PAPER = "paper in booklets"

def load_sales_report(path_or_buffer, date_basis='fecha_factura', exclude_anulados=True):
    try:
        df = pd.read_excel(path_or_buffer)
    except Exception as e:
        raise ValueError(f"Error al leer el archivo Excel: {e}")

    missing_cols = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing_cols:
        raise ValueError(f"Faltan columnas: {missing_cols}")

    for col in ['fecha_pedido', 'fecha_factura']:
        df[col] = pd.to_datetime(df[col], dayfirst=True, errors='coerce')
    
    if df[date_basis].isnull().all():
        raise ValueError(f"No se pudieron leer las fechas en '{date_basis}'.")

    numeric_cols = ['cantidad_total_bultos', 'cantidad_total_unidades', 'importe_final']
    for col in numeric_cols:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

    df['nomcli'] = df['nomcli'].fillna("Desconocido").astype(str)
    df['dsvendedor'] = df['dsvendedor'].fillna("Sin Vendedor").astype(str)
    df['descrip'] = df['descrip'].fillna("Sin Descripcion").astype(str)
    
    df['vendedor_full'] = df['c_perso'].astype(str) + " - " + df['dsvendedor']
    df['cliente_full'] = df['codi_cliente'].astype(str) + " - " + df['nomcli']
    df['articulo_full'] = df['cod_articulo'].astype(str) + " - " + df['descrip']

    df['anulado_norm'] = df['anulado'].astype(str).str.lower().isin(['1', 'true', 'si', 's', 'yes'])
    if exclude_anulados:
        df = df[~df['anulado_norm']].copy()

    df = df.dropna(subset=[date_basis]).copy()
    
    df['week_start_date'] = df.apply(lambda row: row[date_basis] - timedelta(days=row[date_basis].weekday()), axis=1)
    df['week_end_date'] = df['week_start_date'] + timedelta(days=6)
    
    df['periodo_label'] = (
        df['week_start_date'].dt.strftime('%d/%m') + 
        " al " + 
        df['week_end_date'].dt.strftime('%d/%m')
    )
    
    df = df.sort_values('week_start_date')

    return df

def get_unique_articles(df):
    return df[['cod_articulo', 'descrip']].drop_duplicates().sort_values('descrip').reset_index(drop=True)

def format_quantity_logic(valor_bultos, descripcion_articulo, complex_mode=False):
    """
    Formato Final.
    Default: '10.5 Bultos' (Palabra completa)
    Complex: '1 P - 5 B - 2 Un' (Abreviado, sin cartones)
    """
    if pd.isna(valor_bultos) or valor_bultos == 0:
        return "0"

    desc = str(descripcion_articulo).lower()
    is_paper = KEYWORD_PAPER in desc

    # Opcion 1: Modo Simple (Palabra Completa)
    if not complex_mode:
        return f"{valor_bultos:g} Bultos"

    # Opcion 2: Modo Jerarquico Abreviado (P - B - Un)
    
    # Caso Papel (Excepcion: 1000u = 1B, sin pallets)
    if is_paper:
        enteros = int(valor_bultos)
        decimal = valor_bultos - enteros
        unidades = int(round(decimal * PAPER_UNITS))
        
        parts = []
        if enteros > 0: parts.append(f"{enteros} B")
        if unidades > 0: parts.append(f"{unidades} Un")
        return " - ".join(parts) if parts else "0"

    # Caso Estandar (P - B - Un)
    # 1. Pallets
    pallets = int(valor_bultos // BULTOS_PER_PALLET)
    resto_bultos = valor_bultos % BULTOS_PER_PALLET
    
    # 2. Bultos (Enteros)
    bultos_enteros = int(resto_bultos)
    
    # 3. Unidades (Decimal * 250)
    decimal_bultos = resto_bultos - bultos_enteros
    unidades = int(round(decimal_bultos * UNITS_PER_BULTO))
    
    parts = []
    if pallets > 0: parts.append(f"{pallets} P")
    if bultos_enteros > 0: parts.append(f"{bultos_enteros} B")
    if unidades > 0: parts.append(f"{unidades} Un")

    return " - ".join(parts) if parts else "0"

def get_ranking(df, group_col, metric_col='cantidad_total_bultos', top_n=None):
    rank = df.groupby(group_col)[metric_col].sum().reset_index()
    rank = rank.sort_values(metric_col, ascending=False)
    if top_n: rank = rank.head(top_n)
    return rank

def auto_adjust_columns(worksheet, df, start_row=0, start_col=0):
    """Ajusta el ancho de columnas en Excel automaticamente."""
    for i, col in enumerate(df.columns):
        # Ancho base por encabezado
        max_len = len(str(col)) + 2
        
        # Revisar contenido (maximo primeros 100 registros para no lentitud)
        sample = df[col].astype(str).head(100)
        if not sample.empty:
            max_val = sample.map(len).max()
            max_len = max(max_len, max_val + 2)
            
        # Limite razonable (50 caracteres)
        final_len = min(max_len, 50) 
        worksheet.set_column(start_col + i, start_col + i, final_len)

def generate_enhanced_excel(df_sales, df_balance_global, company_name, report_date, weekly_data_dict):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
        workbook = writer.book
        
        # Formatos
        fmt_title = workbook.add_format({'bold': True, 'font_size': 14, 'color': '#1F497D'})
        fmt_subtitle = workbook.add_format({'bold': True, 'font_size': 12})
        fmt_header = workbook.add_format({'bold': True, 'bg_color': '#D9E1F2', 'border': 1})
        fmt_link = workbook.add_format({'font_color': 'blue', 'underline': 1, 'bold': True})
        fmt_number = workbook.add_format({'num_format': '#,##0.00'})
        
        # Calcular rango de fechas
        min_date = df_sales['week_start_date'].min().strftime('%d/%m/%Y')
        max_date = df_sales['week_end_date'].max().strftime('%d/%m/%Y')
        rango_analisis = f"{min_date} al {max_date}"

        # --- HOJA 1: BALANCE GLOBAL ---
        ws_global = workbook.add_worksheet('Balance Global')
        ws_global.write('A1', f"EMPRESA: {company_name}", fmt_title)
        ws_global.write('A2', f"FECHA REPORTE: {report_date}", fmt_subtitle)
        ws_global.write('A3', f"PERIODO ANALIZADO: {rango_analisis}", fmt_subtitle)
        
        # Tabla Balance
        cols_export = ['cod_articulo', 'descrip', 'Compras', 'Total Vendido', 'Stock Final']
        ws_global.write('A5', "BALANCE DE STOCK TOTAL", fmt_title)
        
        # Escribir headers
        for c, val in enumerate(cols_export): ws_global.write(5, c, val, fmt_header)
        
        if not df_balance_global.empty:
            for r, row in df_balance_global.iterrows():
                ws_global.write(r+6, 0, row['cod_articulo'])
                ws_global.write(r+6, 1, row['descrip'])
                ws_global.write(r+6, 2, row['Compras'], fmt_number)
                ws_global.write(r+6, 3, row['Total Vendido'], fmt_number)
                ws_global.write(r+6, 4, row['Stock Final'], fmt_number)
            
            # Autoajuste
            ws_global.set_column(0, 0, 15) # Codigo
            ws_global.set_column(1, 1, 40) # Descripcion
            ws_global.set_column(2, 4, 15) # Numeros

        # Rankings Globales
        start_rank = len(df_balance_global) + 9
        
        # Vendedores
        ws_global.write(start_rank, 0, "RANKING VENDEDORES", fmt_title)
        r_vend = get_ranking(df_sales, 'vendedor_full')
        r_vend.to_excel(writer, sheet_name='Balance Global', startrow=start_rank+1, index=False)
        auto_adjust_columns(ws_global, r_vend, start_row=start_rank+1, start_col=0)
        
        # Clientes
        ws_global.write(start_rank, 4, "RANKING CLIENTES", fmt_title)
        r_cli = get_ranking(df_sales, 'cliente_full')
        r_cli.to_excel(writer, sheet_name='Balance Global', startrow=start_rank+1, startcol=4, index=False)
        auto_adjust_columns(ws_global, r_cli, start_row=start_rank+1, start_col=4)
        
        # Productos
        ws_global.write(start_rank, 8, "RANKING PRODUCTOS", fmt_title)
        r_prod = get_ranking(df_sales, 'articulo_full')
        r_prod.to_excel(writer, sheet_name='Balance Global', startrow=start_rank+1, startcol=8, index=False)
        auto_adjust_columns(ws_global, r_prod, start_row=start_rank+1, start_col=8)

        # --- HOJA 2: DETALLE SEMANAL ---
        ws_detail = workbook.add_worksheet('Detalle Semanal')
        
        # HIPERVINCULOS EN CABECERA
        ws_detail.write(0, 0, "NAVEGACION RAPIDA:", fmt_header)
        semanas = df_sales['periodo_label'].unique()
        week_rows = {}
        current_row = 2 
        
        # Primer paso: calcular posiciones
        for semana in semanas:
            week_rows[semana] = current_row
            
            ws_detail.write(current_row, 0, f"SEMANA: {semana}", fmt_title)
            current_row += 1
            
            # Balance Semanal
            ws_detail.write(current_row, 0, "Movimientos de Stock", fmt_header)
            current_row += 1
            
            df_stock_week = weekly_data_dict.get(semana)
            df_sales_week = df_sales[df_sales['periodo_label'] == semana]
            
            if df_stock_week is not None:
                sales_agg = df_sales_week.groupby('cod_articulo')['cantidad_total_bultos'].sum().reset_index()
                balance = pd.merge(df_stock_week, sales_agg, on='cod_articulo', how='left').fillna(0)
                balance['Saldo'] = balance['Compras'] - balance['cantidad_total_bultos']
                
                cols_b = ['cod_articulo', 'descrip', 'Compras', 'Ventas', 'Saldo']
                for c, h in enumerate(cols_b): ws_detail.write(current_row, c, h, fmt_header)
                # SE ELIMINO LA COLUMNA DE TEXTO EXTRA
                current_row += 1
                
                for _, r in balance.iterrows():
                    ws_detail.write(current_row, 0, r['cod_articulo'])
                    ws_detail.write(current_row, 1, r['descrip'])
                    ws_detail.write(current_row, 2, r['Compras'], fmt_number)
                    ws_detail.write(current_row, 3, r['cantidad_total_bultos'], fmt_number)
                    ws_detail.write(current_row, 4, r['Saldo'], fmt_number)
                    current_row += 1
            
            current_row += 2
            
            # Rankings Semanales
            ws_detail.write(current_row, 0, "Top Vendedores", fmt_header)
            ws_detail.write(current_row, 4, "Listado Clientes (Completo)", fmt_header)
            ws_detail.write(current_row, 8, "Top Productos", fmt_header)
            current_row += 1
            
            r_v = get_ranking(df_sales_week, 'vendedor_full') 
            r_c = get_ranking(df_sales_week, 'cliente_full') 
            r_p = get_ranking(df_sales_week, 'articulo_full')
            
            max_len = max(len(r_v), len(r_c), len(r_p))
            
            # Escribir tablas manualmente
            for i in range(max_len):
                # Vendedor
                if i < len(r_v):
                    row = r_v.iloc[i]
                    ws_detail.write(current_row+i, 0, row['vendedor_full'])
                    ws_detail.write(current_row+i, 1, row['cantidad_total_bultos'], fmt_number)
                # Cliente
                if i < len(r_c):
                    row = r_c.iloc[i]
                    ws_detail.write(current_row+i, 4, row['cliente_full'])
                    ws_detail.write(current_row+i, 5, row['cantidad_total_bultos'], fmt_number)
                # Producto
                if i < len(r_p):
                    row = r_p.iloc[i]
                    ws_detail.write(current_row+i, 8, row['articulo_full'])
                    ws_detail.write(current_row+i, 9, row['cantidad_total_bultos'], fmt_number)
            
            current_row += max_len + 4

        # Escribir hipervínculos
        col_link = 1
        for sem, row_idx in week_rows.items():
            ws_detail.write_url(0, col_link, f"internal:'Detalle Semanal'!A{row_idx+1}", string=f"Ir a {sem}", cell_format=fmt_link)
            col_link += 2

        # Autoajuste de columnas hoja detalle
        ws_detail.set_column(0, 0, 30)
        ws_detail.set_column(1, 3, 12)
        ws_detail.set_column(4, 4, 30)
        ws_detail.set_column(5, 7, 12)
        ws_detail.set_column(8, 8, 30)
        ws_detail.set_column(9, 10, 12)

    return output.getvalue()