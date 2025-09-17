import pandas as pd
import numpy as np

df1 = pd.read_excel("MWN 05.08 253865.xlsx", header=2)
df2 = pd.read_excel("DEVOLUÇÃO - MAI-JUN-JUL 2025.xlsx", header=0)
df3 = pd.read_excel("DEVOLUÇÃO -AGO- 2025.xlsx", sheet_name="BASE ATUAL.10.08",header=0, )

df1 = df1[
    df1['Coluna1'].isin([
        'DEVREC','DEVATO'  
])]
df2 = df2[
    (df2['SUPERVISOR'] == 'Cleiton') & 
    (df2['Fornecedor'].isin([
        'MWN COML ALIM LTDA', 
        'MWN COMERCIAL DE ALIMENTOS LLTDA', 
        'MWN COMERCIAL DE ALIMENTOS LTDA'
    ]))]
df3 = df3[
    (df3['SUPERVISOR'] == 'Cleiton') & 
    (df3['Fornecedor'].isin([
        'MWN COML ALIM LTDA', 
        'MWN COMERCIAL DE ALIMENTOS LLTDA', 
        'MWN COMERCIAL DE ALIMENTOS LTDA'
    ]))]
df1 = df1.iloc[:, [0,1,6,7,9,10,11,19,21,22]]
df2 = df2.iloc[:, [2,6,7,10]]
df3 = df3.iloc[:, [2,6,7,10]]

df2['SENHA AUTORIZAÇÃO'] = np.where(
    df2['OBSERVAÇÕES'] == 'RECUSAR',
    df2['SENHA AUTORIZAÇÃO'],     
    np.nan
)
df3['SENHA AUTORIZAÇÃO'] = np.where(
    df3['OBSERVAÇÕES'] == 'RECUSAR',
    df3['SENHA AUTORIZAÇÃO'],     
    np.nan
)

df1["Coluna2"] = pd.to_datetime(df1["Coluna2"]).dt.date
df1["EMISSAO"] = pd.to_datetime(df1["EMISSAO"]).dt.date

df2 = pd.concat([df2, df3], ignore_index=True)

df2 = df2.drop_duplicates()
df1_naotem = df1[~df1["TITULO"].isin(df2["Número de documento de nove posições"])]
# df2['Nº CNPJ do emissor'] = df2['Nº CNPJ do emissor'].astype('Int64').astype(str)
# df2["Data documento"] = pd.to_datetime(df2["Data documento"]).dt.date
print(df1_naotem.info())

df_final = df1.merge(df2, left_on='TITULO', right_on='Número de documento de nove posições')
df_final = df_final.drop(columns='Número de documento de nove posições')
df_final["EMISSAO"] = pd.to_datetime(df_final["EMISSAO"]).dt.strftime('%d/%m/%Y')
df_final["Coluna2"] = pd.to_datetime(df_final["Coluna2"]).dt.strftime('%d/%m/%Y')

df_final.to_excel("resultado_comparacao.xlsx",index=False)

with pd.ExcelWriter("resultado_comparacao.xlsx",engine='openpyxl', mode='a') as writer:
    df1_naotem.to_excel(writer, sheet_name="Sheet2", index=False)

print("✅ Nova planilha 'resultado_comparacao.xlsx' gerada com sucesso!")
