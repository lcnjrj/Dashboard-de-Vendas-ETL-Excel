import pandas as pd
import xlsxwriter
import os

print("--- INICIANDO GERAÇÃO V6 (COM LINHA DO TEMPO) ---")

# --- 1. CARREGAMENTO E HIGIENIZAÇÃO ---
df = None
file_excel = 'base.xlsx'

if os.path.exists(file_excel):
    try:
        print(f"🔄 Analisando arquivo: '{file_excel}'...")
        xls = pd.ExcelFile(file_excel, engine='openpyxl')
        for sheet in xls.sheet_names:
            try:
                temp_df = pd.read_excel(file_excel, sheet_name=sheet, engine='openpyxl')
                # Limpa cabeçalhos
                temp_df.columns = [str(c).strip().replace('\n', ' ') for c in temp_df.columns]

                # Procura colunas essenciais
                if 'Plan' in temp_df.columns and 'Start Date' in temp_df.columns:
                    print(f"   ✅ DADOS TEMPORAIS ENCONTRADOS NA ABA: '{sheet}'!")
                    df = temp_df
                    break
            except: pass
    except Exception as e: print(f"❌ Erro Excel: {e}")

# Fail-Safe (Dados Fictícios com Datas)
if df is None:
    print("⚠️ Usando dados fictícios com datas...")
    datas = pd.date_range(start='2024-01-01', periods=100, freq='D')
    data = {
        'Subscriber ID': range(1, 101),
        'Start Date': datas,
        'Plan': ['Ultimate', 'Standard', 'Core', 'Ultimate', 'Standard'] * 20,
        'Subscription Type': ['Monthly', 'Annual', 'Quarterly', 'Monthly', 'Annual'] * 20,
        'Auto Renewal': ['Yes', 'No', 'Yes', 'Yes', 'No'] * 20,
        'Subscription Price': [45, 30, 15, 45, 30] * 20,
        'EA Play Season Pass': ['Yes', 'No', 'No', 'Yes', 'Yes'] * 20,
        'EA Play Season Pass Price': [10, 0, 0, 10, 10] * 20,
        'Minecraft Season Pass': ['No', 'Yes', 'No', 'Yes', 'No'] * 20,
        'Minecraft Season Pass Price': [0, 5, 0, 5, 0] * 20,
        'Total Value': [55, 35, 15, 60, 40] * 20
    }
    df = pd.DataFrame(data)

# --- 2. TRATAMENTO (ETL) ---
print("⚙️ Processando datas e valores...")

# 2.1 Converte Datas
df['Start Date'] = pd.to_datetime(df['Start Date'], errors='coerce')

# 2.2 Converte Dinheiro
money_cols = ['Subscription Price', 'EA Play Season Pass Price', 'Minecraft Season Pass Price', 'Total Value']
for col in money_cols:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

# 2.3 Limpa Texto
cols_txt = ['EA Play Season Pass', 'Minecraft Season Pass', 'Auto Renewal']
for col in cols_txt:
    if col in df.columns: df[col] = df[col].astype(str).str.strip()

# --- 3. CÁLCULOS (ENGINEERIA DE DADOS) ---

# CÁLCULO A: VOLUME (QTD)
df_qty = df.groupby('Subscription Type').agg(
    Qtd_Xbox=('Subscriber ID', 'nunique'),
    Qtd_EA=('EA Play Season Pass', lambda x: (x == 'Yes').sum()),
    Qtd_Mine=('Minecraft Season Pass', lambda x: (x == 'Yes').sum())
).reset_index()

# CÁLCULO B: RECEITA (R$)
df_rev = df.groupby('Subscription Type').agg(
    Rev_Xbox=('Subscription Price', 'sum'),
    Rev_EA=('EA Play Season Pass Price', 'sum'),
    Rev_Mine=('Minecraft Season Pass Price', 'sum')
).reset_index()

# CÁLCULO C: TENDÊNCIA TEMPORAL (NOVO!)
# Agrupa por Mês (Month Start) e conta novos assinantes
df_trend = df.groupby(pd.Grouper(key='Start Date', freq='ME')).agg(
    Novos_Assinantes=('Subscriber ID', 'nunique'),
    Receita_Mensal=('Total Value', 'sum')
).reset_index()
# Formata a data para ficar bonita no Excel (Jan/24, Fev/24...)
df_trend['Mês'] = df_trend['Start Date'].dt.strftime('%b/%Y')
# Reordena para o Excel ler fácil
df_trend = df_trend[['Mês', 'Novos_Assinantes', 'Receita_Mensal']]

# CÁLCULO D: AUXILIARES
df_plan = df.groupby('Plan')['Total Value'].sum().reset_index()
df_renew = df['Auto Renewal'].value_counts().reset_index()

# --- 4. GERAÇÃO DO DASHBOARD ---
output_file = 'Xbox_Dashboard_V6_Timeline.xlsx'
writer = pd.ExcelWriter(output_file, engine='xlsxwriter')
workbook = writer.book

# DESIGN SYSTEM
c_bg = '#0D1B2A'
c_accent = '#4CC9F0'
c_ea = '#FF4747'
c_mc = '#43AA8B'

fmt_bg = workbook.add_format({'bg_color': c_bg})
fmt_title = workbook.add_format({'bold': True, 'font_size': 24, 'font_color': c_accent, 'bg_color': c_bg})
fmt_sub = workbook.add_format({'bold': True, 'font_size': 14, 'font_color': 'white', 'bg_color': c_bg})
fmt_header = workbook.add_format({'bold': True, 'bg_color': c_accent, 'border': 1})

# ABA CÁLCULOS
sheet_calc = workbook.add_worksheet('Cálculos')
writer.sheets['Cálculos'] = sheet_calc

sheet_calc.write('A1', 'VOLUME', fmt_header)
df_qty.to_excel(writer, sheet_name='Cálculos', startrow=2, index=False)

sheet_calc.write('A10', 'RECEITA', fmt_header)
df_rev.to_excel(writer, sheet_name='Cálculos', startrow=11, index=False)

sheet_calc.write('A20', 'PLANOS', fmt_header)
df_plan.to_excel(writer, sheet_name='Cálculos', startrow=21, index=False)

sheet_calc.write('D20', 'TIMELINE (NOVO)', fmt_header)
df_trend.to_excel(writer, sheet_name='Cálculos', startrow=21, startcol=3, index=False)

# ABA DASHBOARD
sheet_dash = workbook.add_worksheet('Dashboard')
writer.sheets['Dashboard'] = sheet_dash

# Setup Fundo
sheet_dash.set_zoom(70) # Zoom menor para caber tudo
for row in range(80): sheet_dash.set_row(row, 20, fmt_bg)
for col in range(25): sheet_dash.set_column(col, col, 10, fmt_bg)

# Título
sheet_dash.merge_range('B2:O3', 'XBOX SALES ANALYTICS (Full View)', fmt_title)

# --- GRÁFICOS SUPERIORES (Mantidos da V5) ---
sheet_dash.write('B5', '1. ANÁLISE FINANCEIRA (R$)', fmt_sub)
chart_rev = workbook.add_chart({'type': 'column'})
chart_rev.add_series({'name': 'Xbox', 'categories': ['Cálculos', 12, 0, 14, 0], 'values': ['Cálculos', 12, 1, 14, 1], 'fill': {'color': '#4CC9F0'}, 'data_labels': {'value': True, 'num_format': 'R$ #,##0', 'font': {'color': 'white'}}})
chart_rev.add_series({'name': 'EA Play', 'values': ['Cálculos', 12, 2, 14, 2], 'fill': {'color': c_ea}, 'data_labels': {'value': True, 'num_format': 'R$ #,##0', 'font': {'color': 'white'}}})
chart_rev.add_series({'name': 'Minecraft', 'values': ['Cálculos', 12, 3, 14, 3], 'fill': {'color': c_mc}, 'data_labels': {'value': True, 'num_format': 'R$ #,##0', 'font': {'color': 'white'}}})
chart_rev.set_chartarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_rev.set_plotarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_rev.set_legend({'position': 'top', 'font': {'color': 'white'}})
chart_rev.set_y_axis({'visible': False})
sheet_dash.insert_chart('B7', chart_rev, {'x_scale': 2.5, 'y_scale': 1.5})

sheet_dash.write('B23', '2. ANÁLISE DE ASSINATURAS (QTD)', fmt_sub)
chart_qty = workbook.add_chart({'type': 'column'})
chart_qty.add_series({'name': 'Xbox', 'categories': ['Cálculos', 3, 0, 5, 0], 'values': ['Cálculos', 3, 1, 5, 1], 'fill': {'color': '#4CC9F0'}, 'data_labels': {'value': True, 'font': {'color': 'white'}}})
chart_qty.add_series({'name': 'EA Play', 'values': ['Cálculos', 3, 2, 5, 2], 'fill': {'color': c_ea}, 'data_labels': {'value': True, 'font': {'color': 'white'}}})
chart_qty.add_series({'name': 'Minecraft', 'values': ['Cálculos', 3, 3, 5, 3], 'fill': {'color': c_mc}, 'data_labels': {'value': True, 'font': {'color': 'white'}}})
chart_qty.set_chartarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_qty.set_plotarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_qty.set_legend({'position': 'top', 'font': {'color': 'white'}})
chart_qty.set_y_axis({'visible': False})
sheet_dash.insert_chart('B25', chart_qty, {'x_scale': 2.5, 'y_scale': 1.5})

chart_pie = workbook.add_chart({'type': 'doughnut'})
chart_pie.add_series({'name': 'Planos', 'categories': ['Cálculos', 22, 0, 24, 0], 'values': ['Cálculos', 22, 1, 24, 1], 'data_labels': {'value': True, 'percentage': True, 'font': {'color': 'white'}}, 'points': [{'fill': {'color': '#4CC9F0'}}, {'fill': {'color': '#0077B6'}}, {'fill': {'color': '#023E8A'}}]})
chart_pie.set_title({'name': 'Mix de Planos', 'name_font': {'color': 'white'}})
chart_pie.set_chartarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_pie.set_plotarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_pie.set_legend({'position': 'top', 'font': {'color': 'white'}})
sheet_dash.insert_chart('O7', chart_pie, {'x_scale': 1.0, 'y_scale': 1.5})

# --- GRÁFICO 3: TIMELINE (NOVO) ---
sheet_dash.write('B40', '3. CRESCIMENTO MENSAL DE ASSINANTES', fmt_sub)
chart_trend = workbook.add_chart({'type': 'area'}) # Gráfico de Área

# Definindo o intervalo dinâmico da Timeline (linhas 22 até o fim dos dados)
# Como não sabemos quantos meses tem, vamos chutar um range seguro (ex: 24 meses)
chart_trend.add_series({
    'name': 'Novos Assinantes',
    'categories': ['Cálculos', 22, 3, 40, 3], # Coluna D (Mês)
    'values':     ['Cálculos', 22, 4, 40, 4], # Coluna E (Novos Assinantes)
    'fill':       {'color': '#4CC9F0', 'transparency': 30},
    'border':     {'color': '#FFFFFF'},
    'data_labels': {'value': True, 'font': {'color': 'white'}}
})

chart_trend.set_chartarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_trend.set_plotarea({'fill': {'color': c_bg}, 'border': {'none': True}})
chart_trend.set_legend({'none': True})
chart_trend.set_x_axis({'name_font': {'color': 'white'}, 'num_font': {'color': 'white', 'rotation': -45}, 'line': {'color': 'white'}})
chart_trend.set_y_axis({'visible': False, 'major_gridlines': {'visible': False}})

sheet_dash.insert_chart('B42', chart_trend, {'x_scale': 2.5, 'y_scale': 1.5})

writer.close()
print(f"✅ SUCESSO! Dashboard V6 gerado em: {output_file}")
