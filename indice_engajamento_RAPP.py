'''
Geração de uma tabela por estudante (identificador: Matrícula) com os seguintes indicadores:
Matrícula;
Aluno;
Escola;
Cód. Inep Escola;
DIREC;
Etapa de Ensino;
Série;
Recorrência;
Realização;
Cobertura;
Desempenho;
Índice de Engajamento;
Classificação.

O índice e seus indicadores são calculados segundo a lógica abaixo:
Dimensão            Peso                    Dado da planilha                                            Por quê
Recorrência         15%                     Dias de acesso (coluna AG)                                  Mostra que não foi um acesso isolado
Realização          35%                     Percentual de questões realizadas (coluna O)                É a principal evidência de atividade
Cobertura           20%                     Percentual de listas realizadas (coluna L)                  Mostra avanço pela trilha
Desempenho          30%                     Acertos nas realizadas (coluna T)                           Mostra resultado da atividade


Realização, Cobertura e Desempenho são índices dados como percentuais.
Recorrência é um número absoluto. Para referência do que seria o 100% para essa dimensão vamos usar o valor posto no variável "dias_max".
Valores iguais ou acima disso terão 100% de pontuação. Valores inferiores terão pontuação proporcional.


A Classificação é de acordo com a pokntuação no Indice de Engajamento:
Faixa	            Classificação
<25	                Crítico
=25 a <50	        Baixo
=50 a <70	        Moderado
=70 a <85	        Bom
>=85	            Alto


Acesso aos dados da Plurall com os indicadores de interesse:
Plurall > Painel de Gestão > Trilhas de RPP > Alunos > Acompanhamento por alunos > Exportar
Filtros: Agrupamentos: SEEC-RN; Ano letivo: 2026; Grupos: Todos


Dados para 'de-para' do ID Plurall com cód. Inep (planilha no Excel: Escola_ID_cod_INEP).
'''

# Importação das bibliotecas
import pandas as pd
import glob
import os
from tqdm import tqdm  # Para barra de progresso
import numpy as np
import warnings
warnings.filterwarnings('ignore')
import openpyxl
import re


# Carregar os dados da Plurall
df_plurall = pd.read_excel(r"D:\Scripts_Python\FGV\Indice_Engajamento_Trilha_RAPP\Estudo Orientado e Plurall Olímpico_Acompanhamento_por_alunos_22_7_2026.xlsx")

# Carregar as informações para 'de-para' para cód. INEP
df_inep = pd.read_excel(r"D:\Scripts_Python\FGV\Indice_Engajamento_Trilha_RAPP\Escola_ID_cod_INEP.xlsx", sheet_name="Planilha1")


# Tem linhas com a mesma Matrícula. Vou manter elas, pois podem ser informações relevantes. Porém essa correção deveria ser feita na base, na geração de informações que vão ou estão na Plurall
qtd_matriculas_duplicadas = (
    df_plurall['Matrícula']
    .value_counts()
    .gt(1)
    .sum()
)

print(qtd_matriculas_duplicadas)

# Manter somente as colunas de interesse para construção do dataframe
df_iet = df_plurall[["Matrícula",
                    'Aluno',
                    'Escola',
                    'ID Escola',
                    'Grupo',
                    'Segmentos',
                    'Ano/Série',
                    'Dias de acesso',
                    'Percentual de questões realizadas',
                    'Percentual de listas realizadas',
                    'Acertos nas realizadas'
    ]].copy()

# Renomear as  colunas de acordo com os nomes do IET
df_iet = df_iet.rename(columns={
    'Grupo': 'DIREC',
    'Segmentos': 'Etapa de Ensino',
    'Percentual de questões realizadas': 'Realização',
    'Percentual de listas realizadas': 'Cobertura',
    'Acertos nas realizadas': 'Desempenho' 
})

# Adicionar coluna de 'cod_INEP', de acordo com o valor em 'ID Escola'
df_iet = df_iet.merge(
    df_inep[['ID_Plurall_Escola', 'cod_INEP']],
    left_on='ID Escola',
    right_on='ID_Plurall_Escola',
    how='left'
).drop(columns='ID_Plurall_Escola')

# Excluir a coluna 'ID Escola'
df_iet = df_iet.drop(columns='ID Escola')


# Calcular a coluna 'Recorrência'
# Variável de dias máximos
dias_max = 12

df_iet['Recorrência'] = (
    (df_iet['Dias de acesso'] / dias_max)
    .clip(upper=1)
)
# Converter as colunas para valores numéricos
colunas_percentuais = ['Realização', 'Cobertura', 'Desempenho']

for col in colunas_percentuais:
    df_iet[col] = (
        df_iet[col]
        .str.rstrip('%')      # Remove o %
        .str.replace(',', '.', regex=False)  # Caso existam decimais com vírgula
        .astype(float)
        / 100
    )


# Deixar com 2 casas decimais todas as 4 colunas que compoe o IET
fatores_iet = ['Realização', 'Cobertura', 'Desempenho', 'Recorrência']

for col in fatores_iet:
    df_iet[col] = df_iet[col].round(2)


# Criar a coluna 'Índice de Engajamento'
pesos = {
    'Recorrência': 0.15,
    'Realização': 0.35,
    'Cobertura': 0.20,
    'Desempenho': 0.30
}

df_iet['Índice de Engajamento'] = sum(
    df_iet[col] * peso
    for col, peso in pesos.items()
)

# Criar a coluna 'Classificação' de acordo com os valores do 'Índice de Engajamento'
df_iet['Classificação'] = pd.cut(
    df_iet['Índice de Engajamento'],
    bins=[0, 0.25, 0.50, 0.70, 0.85, 1.01],
    labels=['Crítico', 'Baixo', 'Moderado', 'Bom', 'Alto'],
    include_lowest=True,
    right=False
)


# Organizar a ordem das colunas no dataframe final
df_iet = df_iet[
    ['Matrícula',
    'Aluno',
    'Escola',
    'cod_INEP',
    'DIREC',
    'Etapa de Ensino',
    'Ano/Série',
    'Recorrência',
    'Realização',
    'Cobertura',
    'Desempenho',
    'Índice de Engajamento',
    'Classificação']
]

# Convertendo 'Matrícula' para string
df_iet['Matrícula'] = df_iet['Matrícula'].astype(str)


# Salvar o dataframe final em Excel
df_iet.to_excel(r"D:\Scripts_Python\FGV\Indice_Engajamento_Trilha_RAPP\20260727_Indice_Engajamento_Trilha_RAPP.xlsx", index=False)









