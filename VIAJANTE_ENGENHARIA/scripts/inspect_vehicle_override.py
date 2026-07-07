import pandas as pd
import os

print('cwd:', os.getcwd())
if not os.path.exists('VIAJANTE.xlsx'):
    print('VIAJANTE.xlsx not found; cannot inspect template.')
    raise SystemExit(1)

template = pd.read_excel('VIAJANTE.xlsx', sheet_name='Template Completo')
# ensure consistent types
if 'COD FORNECEDOR' in template.columns:
    template['COD FORNECEDOR'] = template['COD FORNECEDOR'].astype(str)

print('Template rows:', len(template))

grouped = template.groupby(['COD FORNECEDOR', 'Mês', 'COD DESTINO']).agg({'M³': 'sum'}).reset_index()
print('Groups:', len(grouped))

print('\nSample groups and VEICULO values:')
for _, row in grouped.head(10).iterrows():
    cod_fornecedor = row['COD FORNECEDOR']
    mes = row['Mês']
    cod_dest = row['COD DESTINO']
    temp_rows = template[(template['COD FORNECEDOR'] == cod_fornecedor) & (template['Mês'] == mes) & (template['COD DESTINO'] == cod_dest)]
    veic_vals = temp_rows['VEICULO'].dropna().unique() if not temp_rows.empty and 'VEICULO' in temp_rows.columns else []
    print(cod_fornecedor, '|', mes, '|', cod_dest, '| VEICULO in template:', veic_vals)
