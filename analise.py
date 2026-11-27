import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment

caminho_arquivo = 'heart_disease_uci.csv'
dados = pd.read_csv(caminho_arquivo)

print("--- INICIANDO LIMPEZA DE DADOS ---")

dados['chol'] = dados['chol'].replace(0, pd.NA)
dados['trestbps'] = dados['trestbps'].replace(0, pd.NA)

print("Valores zero de colesterol e pressão foram tratados como nulos.\n")


media_idade = round(dados['age'].mean(), 1)
media_colesterol = round(dados['chol'].mean(), 1)
total_pacientes = len(dados)
pacientes_doentes = len(dados[dados['num'] > 0])
pacientes_saudaveis = len(dados[dados['num'] == 0])
porcentagem_doentes = round((pacientes_doentes / total_pacientes) * 100, 1)

print("--- INDICADORES GERAIS ---")
print(f"Total de pacientes na base: {total_pacientes}")
print(f"Média de idade: {media_idade} anos")
print(f"Média de colesterol: {media_colesterol} mg/dl")
print(f"Pacientes com doença: {pacientes_doentes} ({porcentagem_doentes}%)")
print(f"Pacientes sem doença: {pacientes_saudaveis}\n")

print("--- INDICADORES POR FONTE (Instituição) ---")
indicadores_por_fonte = dados.groupby('dataset').agg(
    Total_Pacientes=('id', 'count'),
    Media_Idade=('age', 'mean'),
    Media_Colesterol=('chol', 'mean')
).round(1)

print(indicadores_por_fonte)

print("\n--- GERANDO RELATÓRIO EXCEL ---")

resumo_geral = pd.DataFrame({
    'Indicador': ['Total de Pacientes', 'Média de Idade', 'Média de Colesterol', 'Pacientes com Doença', 'Pacientes sem Doença'],
    'Valor': [total_pacientes, f"{media_idade} anos", f"{media_colesterol} mg/dl", f"{pacientes_doentes} ({porcentagem_doentes}%)", pacientes_saudaveis]
})

df_fonte_export = indicadores_por_fonte.reset_index()
arquivo_excel = 'relatorio_heart_disease.xlsx'

with pd.ExcelWriter(arquivo_excel, engine='openpyxl') as writer:
    resumo_geral.to_excel(writer, sheet_name='Resumo Geral', index=False)
    df_fonte_export.to_excel(writer, sheet_name='Indicadores por Fonte', index=False)

wb = load_workbook(arquivo_excel)

for sheet_name in wb.sheetnames:
    ws = wb[sheet_name]
    
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
        cell.alignment = Alignment(horizontal="center")

 
    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = (max_length + 2)
        ws.column_dimensions[column_letter].width = adjusted_width

wb.save(arquivo_excel)
print(f"Arquivo '{arquivo_excel}' criado e formatado com sucesso!")
