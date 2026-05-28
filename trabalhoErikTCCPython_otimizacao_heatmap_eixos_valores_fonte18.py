
# ============================================================
# O DEFINITIVO — ANÁLISE ANUAL DE AÇÕES — 2020 A 2025
# VERSÃO AJUSTADA — ROE, ROIC, METODO_ROIC E AÇÕES CALCULÁVEIS
# ============================================================
# Este código:
# - Coleta preços das ações pelo Yahoo Finance;
# - Coleta Ibovespa pelo Yahoo Finance;
# - Coleta Selic pelo Banco Central do Brasil — SGS 432;
# - Coleta dados da CVM DFP para calcular ROE e ROIC;
# - Mantém empresas financeiras, bancos, seguradoras, holdings e serviços financeiros;
# - Usa ROE como proxy do ROIC quando o ROIC tradicional não for adequado;
# - Cria Metodo_ROIC na aba Fund_CVM_Anual;
# - Cria Acoes_Calculaveis para mostrar as ações que entraram na amostra final;
# - Mantém painel balanceado completo de 2020 a 2025;
# - Cria rankings anuais e consolidados separados por indicador;
# - Cria ranking setorial anual e consolidado;
# - Cria matrizes de correlação e covariância;
# - Cria otimização de carteira consolidada 2020 a 2025;
# - Cria carteira de máximo Sharpe e carteira de mínima variância;
# - Cria gráfico comparativo das carteiras otimizadas contra Ibovespa e Selic;
# - Exporta tudo para Excel com explicações no topo das abas.
# ============================================================

import pandas as pd
import numpy as np
import yfinance as yf
import requests
import zipfile
import io
import warnings
import os
import matplotlib.pyplot as plt

try:
    from scipy.optimize import minimize
    SCIPY_DISPONIVEL = True
except Exception:
    minimize = None
    SCIPY_DISPONIVEL = False

from openpyxl.drawing.image import Image as OpenpyxlImage

warnings.filterwarnings("ignore")

# ============================================================
# CONFIGURAÇÕES GERAIS
# ============================================================

inicio = "2020-01-01"
fim = "2025-12-31"
anos = list(range(2020, 2026))

aliquota_imposto = 0.34
TOP_N = 25
TOP_N_OTIMIZACAO_GRAFICO = 15

# Otimização de carteira consolidada:
# - Permite apenas posições compradas;
# - A soma dos pesos da carteira deve ser igual a 100%;
# - Define um limite máximo por ativo para evitar concentração excessiva.
PESO_MAXIMO_OTIMIZACAO = 0.20

arquivo_saida = "O_Definitivo_Analise_Anual_2020_2025.xlsx"
pasta_graficos = "graficos_tcc"

os.makedirs(pasta_graficos, exist_ok=True)

# ============================================================
# LISTA DE ATIVOS
# ============================================================
# Observação:
# Esta lista pode ter ações que posteriormente serão excluídas.
# A entrada na amostra final depende dos filtros aplicados depois:
# preços, indicadores, ROE, ROIC/proxy, setor e painel completo.

ativos = [
    "ABEV3.SA", "ALOS3.SA", "ALPA3.SA", "ALPA4.SA", "ALSO3.SA",
    "AMER3.SA", "AMOB3.SA", "ARZZ3.SA", "ASAI3.SA", "AURE3.SA",
    "AZUL4.SA", "AZZA3.SA", "B3SA3.SA", "BBAS3.SA", "BBDC3.SA",
    "BBDC4.SA", "BBSE3.SA", "BEEF3.SA", "BHIA3.SA", "BIDI3.SA",
    "BIDI4.SA", "BIDI11.SA", "BPAC3.SA", "BPAC5.SA", "BPAC11.SA",
    "BPAN4.SA", "BRAP3.SA", "BRAP4.SA", "BRAV3.SA", "BRDT3.SA",
    "BRFS3.SA", "BRKM3.SA", "BRKM5.SA", "BRKM6.SA", "BRML3.SA",
    "BTOW3.SA", "CASH3.SA", "CCRO3.SA", "CEAB3.SA", "CIEL3.SA",
    "CMIG3.SA", "CMIG4.SA", "CMIN3.SA", "COGN3.SA", "CPFE3.SA",
    "CPLE3.SA", "CPLE5.SA", "CPLE6.SA", "CRFB3.SA", "CSAN3.SA",
    "CSNA3.SA", "CURY3.SA", "CVCB3.SA", "CXSE3.SA", "CYRE3.SA",
    "DIRR3.SA", "DXCO3.SA", "ECOR3.SA", "EGIE3.SA", "ELET3.SA",
    "ELET5.SA", "ELET6.SA", "EMBR3.SA", "ENAT3.SA", "ENBR3.SA",
    "ENEV3.SA", "ENGI3.SA", "ENGI4.SA", "ENGI11.SA", "EQTL3.SA",
    "EZTC3.SA", "FLRY3.SA", "GGBR3.SA", "GGBR4.SA", "GNDI3.SA",
    "GOAU3.SA", "GOAU4.SA", "GOLL4.SA", "HAPV3.SA", "HGTX3.SA",
    "HYPE3.SA", "IGTA3.SA", "IGTI3.SA", "IGTI11.SA", "IRBR3.SA",
    "ITSA3.SA", "ITSA4.SA", "ITUB3.SA", "ITUB4.SA", "JBSS3.SA",
    "JHSF3.SA", "KLBN3.SA", "KLBN4.SA", "KLBN11.SA", "LAME3.SA",
    "LAME4.SA", "LCAM3.SA", "LREN3.SA", "LWSA3.SA", "MGLU3.SA",
    "MOVI3.SA", "MRFG3.SA", "MRVE3.SA", "MULT3.SA", "NATU3.SA",
    "NTCO3.SA", "PCAR3.SA", "PETR3.SA", "PETR4.SA", "PETZ3.SA",
    "POMO3.SA", "POMO4.SA", "PRIO3.SA", "PSSA3.SA", "QUAL3.SA",
    "RAIZ4.SA", "RADL3.SA", "RAIL3.SA", "RDOR3.SA", "RECV3.SA",
    "RENT3.SA", "RRRP3.SA", "SANB3.SA", "SANB4.SA", "SANB11.SA",
    "SBSP3.SA", "SLCE3.SA", "SMLS3.SA", "SMTO3.SA", "SOMA3.SA",
    "SULA3.SA", "SULA4.SA", "SULA11.SA", "SUZB3.SA", "TAEE3.SA",
    "TAEE4.SA", "TAEE11.SA", "TIMS3.SA", "TIMP3.SA", "TOTS3.SA",
    "UGPA3.SA", "USIM3.SA", "USIM5.SA", "USIM6.SA", "VALE3.SA",
    "VAMO3.SA", "VBBR3.SA", "VIIA3.SA", "VIVA3.SA", "VIVT3.SA",
    "VIVT4.SA", "VVAR3.SA", "WEGE3.SA", "YDUQ3.SA"
]

ativos = sorted(list(set(ativos)))

# ============================================================
# MAPA TICKER -> CNPJ
# ============================================================
# Importante:
# O CNPJ é usado internamente para buscar dados da CVM.
# O CNPJ não precisa aparecer na Base_Anual_Completa.

ticker_cnpj = {
    "ABEV3": "07.526.557/0001-00",
    "ALPA3": "61.079.117/0001-05",
    "ALPA4": "61.079.117/0001-05",

    "B3SA3": "09.346.601/0001-25",
    "BBAS3": "00.000.000/0001-91",
    "BBDC3": "60.746.948/0001-12",
    "BBDC4": "60.746.948/0001-12",
    "BBSE3": "17.152.719/0001-70",
    "BPAC3": "30.306.294/0001-45",
    "BPAC5": "30.306.294/0001-45",
    "BPAC11": "30.306.294/0001-45",
    "BPAN4": "59.285.411/0001-13",
    "BRAP3": "03.847.461/0001-92",
    "BRAP4": "03.847.461/0001-92",

    "BRFS3": "01.838.723/0001-27",
    "BRKM3": "42.150.391/0001-70",
    "BRKM5": "42.150.391/0001-70",
    "BRKM6": "42.150.391/0001-70",

    "CCRO3": "02.846.056/0001-97",
    "CIEL3": "01.027.058/0001-91",
    "CMIG3": "17.155.730/0001-64",
    "CMIG4": "17.155.730/0001-64",
    "COGN3": "02.800.026/0001-40",
    "CPFE3": "02.429.144/0001-93",
    "CPLE3": "76.483.817/0001-20",
    "CPLE5": "76.483.817/0001-20",
    "CPLE6": "76.483.817/0001-20",

    "CSAN3": "50.746.577/0001-15",
    "CSNA3": "33.042.730/0001-04",
    "CYRE3": "73.178.600/0001-18",
    "ECOR3": "04.149.454/0001-80",
    "EGIE3": "02.474.103/0001-19",
    "ELET3": "00.001.180/0001-26",
    "ELET5": "00.001.180/0001-26",
    "ELET6": "00.001.180/0001-26",
    "EMBR3": "07.689.002/0001-89",
    "ENEV3": "04.423.567/0001-21",

    "ENGI3": "00.864.214/0001-06",
    "ENGI4": "00.864.214/0001-06",
    "ENGI11": "00.864.214/0001-06",
    "EQTL3": "03.220.438/0001-73",
    "EZTC3": "08.312.229/0001-73",
    "FLRY3": "60.840.055/0001-31",

    "GGBR3": "92.690.783/0001-09",
    "GGBR4": "92.690.783/0001-09",
    "GOAU3": "92.690.783/0001-09",
    "GOAU4": "92.690.783/0001-09",

    "HAPV3": "63.554.067/0001-98",
    "HYPE3": "02.932.074/0001-91",
    "IRBR3": "33.376.989/0001-91",

    "ITSA3": "61.532.644/0001-15",
    "ITSA4": "61.532.644/0001-15",
    "ITUB3": "60.872.504/0001-23",
    "ITUB4": "60.872.504/0001-23",

    "JBSS3": "02.916.265/0001-60",
    "JHSF3": "08.294.224/0001-65",
    "KLBN3": "89.637.490/0001-45",
    "KLBN4": "89.637.490/0001-45",
    "KLBN11": "89.637.490/0001-45",

    "LREN3": "92.754.738/0001-62",
    "MGLU3": "47.960.950/0001-21",
    "MRFG3": "03.853.896/0001-40",
    "MRVE3": "08.343.492/0001-20",
    "MULT3": "07.816.890/0001-53",

    "NTCO3": "32.785.497/0001-97",
    "PCAR3": "47.508.411/0001-56",
    "PETR3": "33.000.167/0001-01",
    "PETR4": "33.000.167/0001-01",
    "POMO3": "84.683.374/0001-49",
    "POMO4": "84.683.374/0001-49",
    "PRIO3": "10.629.105/0001-68",
    "PSSA3": "61.198.164/0001-60",

    "RADL3": "61.585.865/0001-51",
    "RAIL3": "02.387.241/0001-60",
    "RENT3": "16.670.085/0001-55",

    "SANB3": "90.400.888/0001-42",
    "SANB4": "90.400.888/0001-42",
    "SANB11": "90.400.888/0001-42",

    "SBSP3": "43.776.517/0001-80",
    "SLCE3": "89.096.457/0001-55",
    "SMTO3": "51.466.860/0001-56",

    "SULA3": "29.978.814/0001-87",
    "SULA4": "29.978.814/0001-87",
    "SULA11": "29.978.814/0001-87",

    "SUZB3": "16.404.287/0001-55",

    "TAEE3": "07.859.971/0001-30",
    "TAEE4": "07.859.971/0001-30",
    "TAEE11": "07.859.971/0001-30",

    "TIMS3": "02.421.421/0001-11",
    "TIMP3": "02.421.421/0001-11",
    "TOTS3": "53.113.791/0001-22",
    "UGPA3": "33.256.439/0001-39",

    "USIM3": "60.894.730/0001-05",
    "USIM5": "60.894.730/0001-05",
    "USIM6": "60.894.730/0001-05",

    "VALE3": "33.592.510/0001-54",
    "VBBR3": "34.274.233/0001-02",
    "VIVT3": "02.558.157/0001-62",
    "VIVT4": "02.558.157/0001-62",
    "WEGE3": "84.429.695/0001-11",
    "YDUQ3": "08.807.432/0001-10"
}

# ============================================================
# MAPA TICKER -> SETOR
# ============================================================
# Empresas financeiras devem permanecer no código.
# O ROIC delas será tratado com proxy pelo ROE quando necessário.

ticker_setor = {
    "ABEV3": "Bebidas",
    "ALPA3": "Vestuário e Calçados",
    "ALPA4": "Vestuário e Calçados",

    "B3SA3": "Serviços Financeiros",
    "CIEL3": "Serviços Financeiros",

    "BBAS3": "Bancos",
    "BBDC3": "Bancos",
    "BBDC4": "Bancos",
    "BPAC3": "Bancos",
    "BPAC5": "Bancos",
    "BPAC11": "Bancos",
    "BPAN4": "Bancos",
    "SANB3": "Bancos",
    "SANB4": "Bancos",
    "SANB11": "Bancos",
    "ITUB3": "Bancos",
    "ITUB4": "Bancos",

    "BBSE3": "Seguros",
    "IRBR3": "Seguros",
    "PSSA3": "Seguros",
    "SULA3": "Seguros",
    "SULA4": "Seguros",
    "SULA11": "Seguros",

    "ITSA3": "Holdings",
    "ITSA4": "Holdings",
    "BRAP3": "Holdings",
    "BRAP4": "Holdings",

    "BRFS3": "Alimentos",
    "JBSS3": "Alimentos",
    "MRFG3": "Alimentos",
    "BEEF3": "Alimentos",
    "SMTO3": "Açúcar e Etanol",
    "SLCE3": "Agronegócio",

    "BRKM3": "Petroquímicos",
    "BRKM5": "Petroquímicos",
    "BRKM6": "Petroquímicos",

    "CCRO3": "Infraestrutura",
    "ECOR3": "Infraestrutura",
    "RAIL3": "Logística",

    "CMIG3": "Energia Elétrica",
    "CMIG4": "Energia Elétrica",
    "CPFE3": "Energia Elétrica",
    "CPLE3": "Energia Elétrica",
    "CPLE5": "Energia Elétrica",
    "CPLE6": "Energia Elétrica",
    "EGIE3": "Energia Elétrica",
    "ELET3": "Energia Elétrica",
    "ELET5": "Energia Elétrica",
    "ELET6": "Energia Elétrica",
    "ENEV3": "Energia Elétrica",
    "ENGI3": "Energia Elétrica",
    "ENGI4": "Energia Elétrica",
    "ENGI11": "Energia Elétrica",
    "EQTL3": "Energia Elétrica",
    "TAEE3": "Energia Elétrica",
    "TAEE4": "Energia Elétrica",
    "TAEE11": "Energia Elétrica",

    "COGN3": "Educação",
    "YDUQ3": "Educação",

    "CYRE3": "Construção Civil",
    "EZTC3": "Construção Civil",
    "MRVE3": "Construção Civil",
    "JHSF3": "Construção Civil",

    "MULT3": "Shopping Centers",

    "FLRY3": "Saúde",
    "HAPV3": "Saúde",
    "RADL3": "Varejo Farmacêutico",
    "HYPE3": "Farmacêutico",

    "GGBR3": "Siderurgia",
    "GGBR4": "Siderurgia",
    "GOAU3": "Siderurgia",
    "GOAU4": "Siderurgia",
    "CSNA3": "Siderurgia",
    "USIM3": "Siderurgia",
    "USIM5": "Siderurgia",
    "USIM6": "Siderurgia",

    "VALE3": "Mineração",

    "KLBN3": "Papel e Celulose",
    "KLBN4": "Papel e Celulose",
    "KLBN11": "Papel e Celulose",
    "SUZB3": "Papel e Celulose",

    "LREN3": "Varejo",
    "MGLU3": "Varejo",
    "PCAR3": "Varejo Alimentar",

    "PETR3": "Petróleo, Gás e Biocombustíveis",
    "PETR4": "Petróleo, Gás e Biocombustíveis",
    "PRIO3": "Petróleo, Gás e Biocombustíveis",

    "VBBR3": "Distribuição de Combustíveis",
    "UGPA3": "Distribuição de Combustíveis",
    "CSAN3": "Energia e Combustíveis",

    "POMO3": "Material Rodoviário",
    "POMO4": "Material Rodoviário",
    "RENT3": "Locação de Veículos",

    "EMBR3": "Aeroespacial",
    "WEGE3": "Bens Industriais",
    "TOTS3": "Tecnologia",

    "TIMS3": "Telecomunicações",
    "TIMP3": "Telecomunicações",
    "VIVT3": "Telecomunicações",
    "VIVT4": "Telecomunicações",

    "SBSP3": "Saneamento",
    "NTCO3": "Cosméticos"
}

# ============================================================
# SETORES COM TRATAMENTO ESPECIAL DO ROIC
# ============================================================
# Esses setores não devem ser excluídos automaticamente.
# Quando o ROIC tradicional não for adequado ou calculável,
# o ROE será usado como proxy do ROIC.

setores_roic_proxy_financeiro = [
    "Bancos",
    "Seguros",
    "Serviços Financeiros",
    "Holdings"
]
# ============================================================
# AJUSTES MANUAIS CONTROLADOS — ROE 2020 A 2025
# ============================================================
# Valores informados manualmente para ações/anos em que a CVM
# não conseguiu retornar o ROE corretamente pelo código.
# Os valores estão em formato decimal.
# Exemplo: 7,15% = 0.0715

roe_manual_excecoes = {
    # BRAP3
    ("BRAP3", 2020): 0.1303,
    ("BRAP3", 2021): 1.0768,
    ("BRAP3", 2022): 0.4986,
    ("BRAP3", 2023): 0.2421,
    ("BRAP3", 2024): 0.1405,
    ("BRAP3", 2025): 0.0715,

    # BRAP4
    ("BRAP4", 2020): 0.1303,
    ("BRAP4", 2021): 1.0768,
    ("BRAP4", 2022): 0.4986,
    ("BRAP4", 2023): 0.2421,
    ("BRAP4", 2024): 0.1405,
    ("BRAP4", 2025): 0.0715,

    # BBSE3
    ("BBSE3", 2020): 0.6026,
    ("BBSE3", 2021): 0.5402,
    ("BBSE3", 2022): 0.7957,
    ("BBSE3", 2023): 0.8096,
    ("BBSE3", 2024): 0.8977,
    ("BBSE3", 2025): 0.8684,

    # PSSA3
    ("PSSA3", 2020): 0.1883,
    ("PSSA3", 2021): 0.1603,
    ("PSSA3", 2022): 0.1072,
    ("PSSA3", 2023): 0.1825,
    ("PSSA3", 2024): 0.1882,
    ("PSSA3", 2025): 0.2148,

    # SBSP3
    ("SBSP3", 2020): 0.0428,
    ("SBSP3", 2021): 0.0927,
    ("SBSP3", 2022): 0.1142,
    ("SBSP3", 2023): 0.1180,
    ("SBSP3", 2024): 0.2594,
    ("SBSP3", 2025): 0.1996,
}
# ============================================================
# VARIÁVEL GLOBAL DE AÇÕES EXCLUÍDAS
# ============================================================

acoes_excluidas = []

# ============================================================
# FUNÇÕES AUXILIARES GERAIS
# ============================================================

def limpar_ticker(ticker):
    return str(ticker).replace(".SA", "").strip()


def normalizar_cnpj(cnpj):
    return "".join(filter(str.isdigit, str(cnpj))).zfill(14)


def normalizar_texto(texto):
    texto = str(texto).upper()

    substituicoes = {
        "Á": "A", "À": "A", "Ã": "A", "Â": "A",
        "É": "E", "Ê": "E",
        "Í": "I",
        "Ó": "O", "Õ": "O", "Ô": "O",
        "Ú": "U",
        "Ç": "C"
    }

    for antigo, novo in substituicoes.items():
        texto = texto.replace(antigo, novo)

    return texto


def registrar_exclusao(ativo, ano, motivo):
    acoes_excluidas.append({
        "Ativo": limpar_ticker(ativo),
        "Ano": str(ano),
        "Motivo_Exclusao": motivo
    })


def criar_pasta_categoria(categoria):
    caminho = os.path.join(pasta_graficos, categoria)
    os.makedirs(caminho, exist_ok=True)
    return caminho


def escrever_aba_com_explicacao(writer, df, sheet_name, explicacao, startrow=8, index=False):
    if len(sheet_name) > 31:
        sheet_name = sheet_name[:31]

    df.to_excel(writer, sheet_name=sheet_name, index=index, startrow=startrow)

    worksheet = writer.sheets[sheet_name]

    worksheet.cell(row=1, column=1, value="Explicação da aba")
    worksheet.cell(row=2, column=1, value="Descrição:")
    worksheet.cell(row=3, column=1, value="Como interpretar:")
    worksheet.cell(row=4, column=1, value="Objetivo:")
    worksheet.cell(row=5, column=1, value="Critério:")

    textos = explicacao if isinstance(explicacao, list) else [str(explicacao)]

    for i, texto in enumerate(textos, start=2):
        worksheet.cell(row=i, column=2, value=texto)

    worksheet.column_dimensions["A"].width = 22
    worksheet.column_dimensions["B"].width = 120

    for col in worksheet.columns:
        try:
            col_letter = col[0].column_letter

            if col_letter in ["A", "B"]:
                continue

            max_length = 0

            for cell in col:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))

            worksheet.column_dimensions[col_letter].width = min(max_length + 2, 35)

        except Exception:
            pass
# ============================================================
# FUNÇÕES DE RANKING DAS AÇÕES
# ============================================================

def criar_ranking_anual(df, coluna_indicador, nome_indicador, maior_melhor=True):
    ranking = df[["Ano", "Ativo", coluna_indicador]].copy()
    ranking = ranking.dropna(subset=[coluna_indicador])

    ranking["Posicao"] = (
        ranking.groupby("Ano")[coluna_indicador]
        .rank(ascending=not maior_melhor, method="first")
    )

    ranking = ranking.sort_values(
        by=["Ano", "Posicao", "Ativo"],
        ascending=[True, True, True]
    )

    ranking = ranking.rename(columns={coluna_indicador: nome_indicador})

    return ranking[["Ano", "Posicao", "Ativo", nome_indicador]]


def criar_ranking_consolidado(df, coluna_indicador, nome_indicador, maior_melhor=True):
    nome_medio = f"{nome_indicador}_Medio_2020_2025"

    ranking = (
        df.groupby("Ativo", as_index=False)
        .agg(**{nome_medio: (coluna_indicador, "mean")})
    )

    ranking = ranking.dropna(subset=[nome_medio])

    ranking["Posicao"] = ranking[nome_medio].rank(
        ascending=not maior_melhor,
        method="first"
    )

    ranking = ranking.sort_values(
        by=["Posicao", "Ativo"],
        ascending=[True, True]
    )

    return ranking[["Posicao", "Ativo", nome_medio]]



# ============================================================
# FUNÇÕES DO RANKING SETORIAL
# ============================================================

def normalizar_serie_setorial(serie, maior_melhor=True):
    minimo = serie.min()
    maximo = serie.max()

    if pd.isna(minimo) or pd.isna(maximo) or maximo == minimo:
        return pd.Series(1, index=serie.index)

    if maior_melhor:
        return (serie - minimo) / (maximo - minimo)

    return (maximo - serie) / (maximo - minimo)


def pontuar_0_a_5(serie, maior_melhor=True):
    minimo = serie.min()
    maximo = serie.max()

    if pd.isna(minimo) or pd.isna(maximo) or maximo == minimo:
        return pd.Series(5, index=serie.index)

    if maior_melhor:
        return ((serie - minimo) / (maximo - minimo)) * 5

    return ((maximo - serie) / (maximo - minimo)) * 5


def criar_ranking_setorial_anual(base):
    base_setor = base.dropna(subset=["Setor"]).copy()

    ranking = (
        base_setor
        .groupby(["Ano", "Setor"], as_index=False)
        .agg(
            Qtd_Empresas=("Ativo", "nunique"),
            Empresas_Setor=("Ativo", lambda x: ", ".join(sorted(x.unique()))),

            Sharpe_Medio=("Sharpe_Anual", "mean"),
            Beta_Medio=("Beta", "mean"),
            Volatilidade_Media=("Volatilidade_Anual", "mean"),
            Alpha_Medio=("Alpha", "mean"),
            CAPM_Medio=("CAPM_Retorno_Esperado", "mean"),
            ROE_Medio=("ROE", "mean"),
            ROIC_Medio=("ROIC", "mean")
        )
    )

    ranking["Pontos_Sharpe"] = ranking.groupby("Ano")["Sharpe_Medio"].transform(
        lambda x: pontuar_0_a_5(x, True)
    )

    ranking["Pontos_Beta"] = ranking.groupby("Ano")["Beta_Medio"].transform(
        lambda x: pontuar_0_a_5(x, False)
    )

    ranking["Pontos_Volatilidade"] = ranking.groupby("Ano")["Volatilidade_Media"].transform(
        lambda x: pontuar_0_a_5(x, False)
    )

    ranking["Pontos_Alpha"] = ranking.groupby("Ano")["Alpha_Medio"].transform(
        lambda x: pontuar_0_a_5(x, True)
    )

    ranking["Pontos_CAPM"] = ranking.groupby("Ano")["CAPM_Medio"].transform(
        lambda x: pontuar_0_a_5(x, True)
    )

    ranking["Pontos_ROE"] = ranking.groupby("Ano")["ROE_Medio"].transform(
        lambda x: pontuar_0_a_5(x, True)
    )

    ranking["Pontos_ROIC"] = ranking.groupby("Ano")["ROIC_Medio"].transform(
        lambda x: pontuar_0_a_5(x, True)
    )

    colunas_pontos = [
        "Pontos_Sharpe",
        "Pontos_Beta",
        "Pontos_Volatilidade",
        "Pontos_Alpha",
        "Pontos_CAPM",
        "Pontos_ROE",
        "Pontos_ROIC"
    ]

    ranking["Pontos_Setoriais"] = ranking[colunas_pontos].sum(axis=1)
    ranking["Pontuacao_Maxima_Setorial"] = 35

    ranking["Score_Sharpe"] = ranking.groupby("Ano")["Sharpe_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, True)
    )

    ranking["Score_Beta"] = ranking.groupby("Ano")["Beta_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, False)
    )

    ranking["Score_Volatilidade"] = ranking.groupby("Ano")["Volatilidade_Media"].transform(
        lambda x: normalizar_serie_setorial(x, False)
    )

    ranking["Score_Alpha"] = ranking.groupby("Ano")["Alpha_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, True)
    )

    ranking["Score_CAPM"] = ranking.groupby("Ano")["CAPM_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, True)
    )

    ranking["Score_ROE"] = ranking.groupby("Ano")["ROE_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, True)
    )

    ranking["Score_ROIC"] = ranking.groupby("Ano")["ROIC_Medio"].transform(
        lambda x: normalizar_serie_setorial(x, True)
    )

    colunas_score = [
        "Score_Sharpe",
        "Score_Beta",
        "Score_Volatilidade",
        "Score_Alpha",
        "Score_CAPM",
        "Score_ROE",
        "Score_ROIC"
    ]

    ranking["Pontuacao_Setorial_Multivariada"] = ranking[colunas_score].mean(axis=1)

    ranking = ranking.sort_values(
        by=[
            "Ano",
            "Pontos_Setoriais",
            "Pontuacao_Setorial_Multivariada",
            "Setor"
        ],
        ascending=[True, False, False, True]
    )

    ranking["Posicao_Setorial"] = ranking.groupby("Ano").cumcount() + 1

    colunas_finais = [
        "Ano",
        "Posicao_Setorial",
        "Setor",
        "Qtd_Empresas",
        "Empresas_Setor",

        "Pontos_Setoriais",
        "Pontuacao_Maxima_Setorial",
        "Pontuacao_Setorial_Multivariada",

        "Pontos_Sharpe",
        "Pontos_Beta",
        "Pontos_Volatilidade",
        "Pontos_Alpha",
        "Pontos_CAPM",
        "Pontos_ROE",
        "Pontos_ROIC",

        "Sharpe_Medio",
        "Beta_Medio",
        "Volatilidade_Media",
        "Alpha_Medio",
        "CAPM_Medio",
        "ROE_Medio",
        "ROIC_Medio"
    ]

    return ranking[colunas_finais]


def criar_ranking_setorial_consolidado(base):
    base_setor = base.dropna(subset=["Setor"]).copy()

    ranking = (
        base_setor
        .groupby("Setor", as_index=False)
        .agg(
            Qtd_Empresas=("Ativo", "nunique"),
            Empresas_Setor=("Ativo", lambda x: ", ".join(sorted(x.unique()))),

            Sharpe_Medio_2020_2025=("Sharpe_Anual", "mean"),
            Beta_Medio_2020_2025=("Beta", "mean"),
            Volatilidade_Media_2020_2025=("Volatilidade_Anual", "mean"),
            Alpha_Medio_2020_2025=("Alpha", "mean"),
            CAPM_Medio_2020_2025=("CAPM_Retorno_Esperado", "mean"),
            ROE_Medio_2020_2025=("ROE", "mean"),
            ROIC_Medio_2020_2025=("ROIC", "mean")
        )
    )

    ranking["Pontos_Sharpe"] = pontuar_0_a_5(
        ranking["Sharpe_Medio_2020_2025"], True
    )

    ranking["Pontos_Beta"] = pontuar_0_a_5(
        ranking["Beta_Medio_2020_2025"], False
    )

    ranking["Pontos_Volatilidade"] = pontuar_0_a_5(
        ranking["Volatilidade_Media_2020_2025"], False
    )

    ranking["Pontos_Alpha"] = pontuar_0_a_5(
        ranking["Alpha_Medio_2020_2025"], True
    )

    ranking["Pontos_CAPM"] = pontuar_0_a_5(
        ranking["CAPM_Medio_2020_2025"], True
    )

    ranking["Pontos_ROE"] = pontuar_0_a_5(
        ranking["ROE_Medio_2020_2025"], True
    )

    ranking["Pontos_ROIC"] = pontuar_0_a_5(
        ranking["ROIC_Medio_2020_2025"], True
    )

    colunas_pontos = [
        "Pontos_Sharpe",
        "Pontos_Beta",
        "Pontos_Volatilidade",
        "Pontos_Alpha",
        "Pontos_CAPM",
        "Pontos_ROE",
        "Pontos_ROIC"
    ]

    ranking["Pontos_Setoriais"] = ranking[colunas_pontos].sum(axis=1)
    ranking["Pontuacao_Maxima_Setorial"] = 35

    ranking["Score_Sharpe"] = normalizar_serie_setorial(
        ranking["Sharpe_Medio_2020_2025"], True
    )

    ranking["Score_Beta"] = normalizar_serie_setorial(
        ranking["Beta_Medio_2020_2025"], False
    )

    ranking["Score_Volatilidade"] = normalizar_serie_setorial(
        ranking["Volatilidade_Media_2020_2025"], False
    )

    ranking["Score_Alpha"] = normalizar_serie_setorial(
        ranking["Alpha_Medio_2020_2025"], True
    )

    ranking["Score_CAPM"] = normalizar_serie_setorial(
        ranking["CAPM_Medio_2020_2025"], True
    )

    ranking["Score_ROE"] = normalizar_serie_setorial(
        ranking["ROE_Medio_2020_2025"], True
    )

    ranking["Score_ROIC"] = normalizar_serie_setorial(
        ranking["ROIC_Medio_2020_2025"], True
    )

    colunas_score = [
        "Score_Sharpe",
        "Score_Beta",
        "Score_Volatilidade",
        "Score_Alpha",
        "Score_CAPM",
        "Score_ROE",
        "Score_ROIC"
    ]

    ranking["Pontuacao_Setorial_Multivariada"] = ranking[colunas_score].mean(axis=1)

    ranking = ranking.sort_values(
        by=[
            "Pontos_Setoriais",
            "Pontuacao_Setorial_Multivariada",
            "Setor"
        ],
        ascending=[False, False, True]
    )

    ranking["Posicao_Setorial"] = range(1, len(ranking) + 1)

    colunas_finais = [
        "Posicao_Setorial",
        "Setor",
        "Qtd_Empresas",
        "Empresas_Setor",

        "Pontos_Setoriais",
        "Pontuacao_Maxima_Setorial",
        "Pontuacao_Setorial_Multivariada",

        "Pontos_Sharpe",
        "Pontos_Beta",
        "Pontos_Volatilidade",
        "Pontos_Alpha",
        "Pontos_CAPM",
        "Pontos_ROE",
        "Pontos_ROIC",

        "Sharpe_Medio_2020_2025",
        "Beta_Medio_2020_2025",
        "Volatilidade_Media_2020_2025",
        "Alpha_Medio_2020_2025",
        "CAPM_Medio_2020_2025",
        "ROE_Medio_2020_2025",
        "ROIC_Medio_2020_2025"
    ]

    return ranking[colunas_finais]


# ============================================================
# SELIC — BANCO CENTRAL DO BRASIL — SGS 432
# ============================================================

def baixar_selic_media(inicio, fim):
    data_inicial = pd.to_datetime(inicio).strftime("%d/%m/%Y")
    data_final = pd.to_datetime(fim).strftime("%d/%m/%Y")

    url = (
        "https://api.bcb.gov.br/dados/serie/bcdata.sgs.432/dados"
        f"?formato=json&dataInicial={data_inicial}&dataFinal={data_final}"
    )

    try:
        selic = pd.read_json(url)

        if selic.empty:
            raise Exception("A API do Banco Central retornou vazia.")

        selic["data"] = pd.to_datetime(selic["data"], dayfirst=True)
        selic["valor"] = pd.to_numeric(selic["valor"], errors="coerce")
        selic["Ano"] = selic["data"].dt.year

        rf_anual_media = selic["valor"].mean() / 100

        selic_anual = (
            selic.groupby("Ano", as_index=False)
            .agg(Selic_Media_Anual=("valor", "mean"))
        )

        selic_anual["Rf_Anual"] = selic_anual["Selic_Media_Anual"] / 100

        return rf_anual_media, selic, selic_anual

    except Exception as e:
        raise Exception(
            f"Erro ao baixar a Selic do Banco Central. "
            f"O código foi interrompido para evitar taxa incorreta. "
            f"Detalhe: {e}"
        )


# ============================================================
# FUNÇÕES CVM — AJUSTADAS PARA ROE, ROIC E METODO_ROIC
# ============================================================

def baixar_zip_cvm(ano):
    url = f"https://dados.cvm.gov.br/dados/CIA_ABERTA/DOC/DFP/DADOS/dfp_cia_aberta_{ano}.zip"

    resposta = requests.get(url, timeout=60)

    if resposta.status_code != 200:
        raise Exception(f"Erro ao baixar CVM {ano}. Status: {resposta.status_code}")

    return zipfile.ZipFile(io.BytesIO(resposta.content))


def ler_arquivo_cvm_zip(zip_cvm, nome_parcial):
    for arquivo in zip_cvm.namelist():
        if nome_parcial in arquivo and arquivo.endswith(".csv"):
            with zip_cvm.open(arquivo) as f:
                return pd.read_csv(
                    f,
                    sep=";",
                    encoding="latin1",
                    decimal=",",
                    dtype={"CNPJ_CIA": str, "CD_CONTA": str},
                    low_memory=False
                )

    return pd.DataFrame()


def preparar_df_cvm(df):
    if df.empty:
        return df

    df = df.copy()

    df["CNPJ_LIMPO"] = df["CNPJ_CIA"].apply(normalizar_cnpj)

    df["DT_FIM_EXERC"] = pd.to_datetime(df["DT_FIM_EXERC"], errors="coerce")
    df["Ano"] = df["DT_FIM_EXERC"].dt.year

    df["VL_CONTA"] = pd.to_numeric(df["VL_CONTA"], errors="coerce")

    if "DS_CONTA" in df.columns:
        df["DS_CONTA_NORMALIZADA"] = df["DS_CONTA"].apply(normalizar_texto)
    else:
        df["DS_CONTA_NORMALIZADA"] = ""

    if "ORDEM_EXERC" in df.columns:
        df = df[
            df["ORDEM_EXERC"]
            .astype(str)
            .str.upper()
            .str.contains("ÚLTIMO|ULTIMO", na=False)
        ]

    return df


def filtrar_base_cvm(df, cnpj, ano):
    if df.empty:
        return pd.DataFrame()

    base = df[
        (df["CNPJ_LIMPO"] == normalizar_cnpj(cnpj)) &
        (df["Ano"] == ano)
    ].copy()

    if base.empty:
        return base

    if "VERSAO" in base.columns:
        base["VERSAO"] = pd.to_numeric(base["VERSAO"], errors="coerce")
        versao_max = base["VERSAO"].max()

        if pd.notna(versao_max):
            base = base[base["VERSAO"] == versao_max]

    return base


def selecionar_conta_por_codigo_ou_texto(
    df,
    cnpj,
    ano,
    codigos=None,
    grupos_palavras=None,
    modo_soma=False
):
    base = filtrar_base_cvm(df, cnpj, ano)

    if base.empty:
        return np.nan

    if codigos and "CD_CONTA" in base.columns:
        filtro_codigo = base[base["CD_CONTA"].astype(str).isin(codigos)]

        if not filtro_codigo.empty:
            valores = filtro_codigo["VL_CONTA"].dropna()

            if valores.empty:
                return np.nan

            if modo_soma:
                return valores.sum()

            return valores.iloc[-1]

    if grupos_palavras and "DS_CONTA_NORMALIZADA" in base.columns:
        for grupo in grupos_palavras:
            filtro = base.copy()

            for palavra in grupo:
                palavra_norm = normalizar_texto(palavra)

                filtro = filtro[
                    filtro["DS_CONTA_NORMALIZADA"]
                    .str.contains(palavra_norm, na=False, regex=False)
                ]

            if not filtro.empty:
                valores = filtro["VL_CONTA"].dropna()

                if valores.empty:
                    continue

                if modo_soma:
                    return valores.sum()

                return valores.iloc[-1]

    return np.nan


def calcular_roe_roic_cvm(dre, bpa, bpp, cnpj, ano, setor):
    lucro_liquido = selecionar_conta_por_codigo_ou_texto(
        dre,
        cnpj,
        ano,
        codigos=["3.11", "3.09"],
        grupos_palavras=[
            ["LUCRO", "PREJUIZO", "PERIODO"],
            ["LUCRO", "PREJUIZO", "LIQUIDO"],
            ["LUCRO", "LIQUIDO"],
            ["RESULTADO", "LIQUIDO"]
        ],
        modo_soma=False
    )

    patrimonio_liquido = selecionar_conta_por_codigo_ou_texto(
        bpp,
        cnpj,
        ano,
        codigos=["2.03"],
        grupos_palavras=[
            ["PATRIMONIO", "LIQUIDO"]
        ],
        modo_soma=False
    )

    ebit = selecionar_conta_por_codigo_ou_texto(
        dre,
        cnpj,
        ano,
        codigos=["3.05"],
        grupos_palavras=[
            ["RESULTADO", "ANTES", "FINANCEIRO"],
            ["RESULTADO", "OPERACIONAL"],
            ["LUCRO", "OPERACIONAL"]
        ],
        modo_soma=False
    )

    caixa = selecionar_conta_por_codigo_ou_texto(
        bpa,
        cnpj,
        ano,
        codigos=["1.01.01"],
        grupos_palavras=[
            ["CAIXA", "EQUIVALENTES"],
            ["CAIXA"]
        ],
        modo_soma=False
    )

    divida_cp = selecionar_conta_por_codigo_ou_texto(
        bpp,
        cnpj,
        ano,
        codigos=["2.01.04"],
        grupos_palavras=[
            ["EMPRESTIMOS", "FINANCIAMENTOS"],
            ["DEBENTURES"]
        ],
        modo_soma=True
    )

    divida_lp = selecionar_conta_por_codigo_ou_texto(
        bpp,
        cnpj,
        ano,
        codigos=["2.02.01"],
        grupos_palavras=[
            ["EMPRESTIMOS", "FINANCIAMENTOS"],
            ["DEBENTURES"]
        ],
        modo_soma=True
    )

    divida_cp = 0 if pd.isna(divida_cp) else divida_cp
    divida_lp = 0 if pd.isna(divida_lp) else divida_lp
    caixa = 0 if pd.isna(caixa) else caixa

    divida_bruta = divida_cp + divida_lp

    capital_investido = (
        patrimonio_liquido + divida_bruta - caixa
        if pd.notna(patrimonio_liquido)
        else np.nan
    )

    nopat = (
        ebit * (1 - aliquota_imposto)
        if pd.notna(ebit)
        else np.nan
    )

    roe = (
        lucro_liquido / patrimonio_liquido
        if pd.notna(lucro_liquido)
        and pd.notna(patrimonio_liquido)
        and patrimonio_liquido != 0
        else np.nan
    )

    roic_tradicional = (
        nopat / capital_investido
        if pd.notna(nopat)
        and pd.notna(capital_investido)
        and capital_investido != 0
        else np.nan
    )

    roic = np.nan
    metodo_roic = "Não calculável"

    if pd.notna(roic_tradicional):
        roic = roic_tradicional
        metodo_roic = "ROIC tradicional"

    elif setor in setores_roic_proxy_financeiro and pd.notna(roe):
        roic = roe
        metodo_roic = (
            "Proxy financeiro: ROIC tratado pelo ROE devido à estrutura contábil do setor financeiro"
        )

    elif pd.notna(roe):
        roic = roe
        metodo_roic = (
            "Proxy alternativa: ROIC tratado pelo ROE por insuficiência das contas tradicionais na CVM"
        )

    else:
        roic = np.nan
        metodo_roic = "Não calculável"

    return {
        "Lucro_Liquido": lucro_liquido,
        "Patrimonio_Liquido": patrimonio_liquido,
        "EBIT": ebit,
        "NOPAT": nopat,
        "Divida_Bruta": divida_bruta,
        "Caixa": caixa,
        "Capital_Investido": capital_investido,
        "ROE": roe,
        "ROIC": roic,
        "Metodo_ROIC": metodo_roic
    }


# ============================================================
# PREÇOS — YAHOO FINANCE
# ============================================================

def baixar_dados(tickers):
    dados = {}

    for ticker in tickers:
        try:
            print(f"Baixando {ticker}...")

            df = yf.download(
                ticker,
                start=inicio,
                end=fim,
                progress=False,
                auto_adjust=False
            )

            if df.empty:
                registrar_exclusao(
                    ticker,
                    "2020-2025",
                    "Sem dados de preço no Yahoo Finance"
                )
                continue

            if isinstance(df.columns, pd.MultiIndex):
                df.columns = df.columns.get_level_values(0)

            if "Adj Close" in df.columns:
                dados[ticker] = df["Adj Close"]

            elif "Close" in df.columns:
                dados[ticker] = df["Close"]

            else:
                registrar_exclusao(
                    ticker,
                    "2020-2025",
                    "Sem coluna Adj Close ou Close no Yahoo Finance"
                )

        except Exception as e:
            registrar_exclusao(
                ticker,
                "2020-2025",
                f"Erro no Yahoo Finance: {e}"
            )

    return pd.DataFrame(dados)

# ============================================================
# FUNÇÕES DE OTIMIZAÇÃO DE CARTEIRA — CONSOLIDADO 2020 A 2025
# ============================================================

def preparar_dados_otimizacao(retornos_diarios, ativos_completos):
    """
    Prepara os retornos diários da amostra final para a otimização de carteira.
    A otimização é consolidada, considerando o período completo de 2020 a 2025.
    """

    colunas_validas = [
        ativo + ".SA"
        for ativo in ativos_completos
        if ativo + ".SA" in retornos_diarios.columns
    ]

    if len(colunas_validas) < 2:
        return pd.DataFrame(), [], pd.Series(dtype=float), pd.DataFrame()

    retornos_otimizacao = retornos_diarios[colunas_validas].dropna(how="any").copy()

    if retornos_otimizacao.empty or retornos_otimizacao.shape[1] < 2:
        return pd.DataFrame(), [], pd.Series(dtype=float), pd.DataFrame()

    ativos_limpos = [limpar_ticker(coluna) for coluna in retornos_otimizacao.columns]

    # Retorno esperado anualizado a partir dos retornos logarítmicos diários.
    retornos_esperados = np.exp(retornos_otimizacao.mean() * 252) - 1
    matriz_covariancia_anual = retornos_otimizacao.cov() * 252

    retornos_esperados.index = ativos_limpos
    matriz_covariancia_anual.index = ativos_limpos
    matriz_covariancia_anual.columns = ativos_limpos

    return retornos_otimizacao, ativos_limpos, retornos_esperados, matriz_covariancia_anual


def calcular_metricas_carteira(pesos, retornos_esperados, matriz_covariancia_anual, rf_anual):
    pesos = np.array(pesos, dtype=float)
    retorno = float(np.dot(pesos, retornos_esperados.values))
    variancia = float(np.dot(pesos.T, np.dot(matriz_covariancia_anual.values, pesos)))
    volatilidade = float(np.sqrt(variancia)) if variancia >= 0 else np.nan

    sharpe = (
        (retorno - rf_anual) / volatilidade
        if pd.notna(volatilidade) and volatilidade != 0
        else np.nan
    )

    return retorno, volatilidade, sharpe


def otimizar_com_scipy(retornos_esperados, matriz_covariancia_anual, rf_anual, objetivo):
    n = len(retornos_esperados)

    if n < 2:
        return None

    peso_maximo = min(PESO_MAXIMO_OTIMIZACAO, 1.0)

    # Caso o número de ativos seja pequeno, ajusta o limite para manter a viabilidade.
    if n * peso_maximo < 1:
        peso_maximo = 1 / n

    pesos_iniciais = np.repeat(1 / n, n)
    limites = tuple((0, peso_maximo) for _ in range(n))
    restricoes = ({"type": "eq", "fun": lambda pesos: np.sum(pesos) - 1},)

    def volatilidade_carteira(pesos):
        return calcular_metricas_carteira(
            pesos,
            retornos_esperados,
            matriz_covariancia_anual,
            rf_anual
        )[1]

    def sharpe_negativo(pesos):
        sharpe = calcular_metricas_carteira(
            pesos,
            retornos_esperados,
            matriz_covariancia_anual,
            rf_anual
        )[2]

        if pd.isna(sharpe):
            return 999999

        return -sharpe

    funcao_objetivo = sharpe_negativo if objetivo == "max_sharpe" else volatilidade_carteira

    resultado = minimize(
        funcao_objetivo,
        pesos_iniciais,
        method="SLSQP",
        bounds=limites,
        constraints=restricoes,
        options={"maxiter": 1000, "ftol": 1e-12}
    )

    if resultado.success:
        pesos = np.array(resultado.x, dtype=float)
        pesos = np.where(pesos < 1e-8, 0, pesos)
        pesos = pesos / pesos.sum()
        return pesos

    return None


def otimizar_fallback_sem_scipy(retornos_esperados, matriz_covariancia_anual, rf_anual, objetivo):
    """
    Alternativa caso o scipy não esteja instalado.
    Gera várias carteiras aleatórias long-only e escolhe a melhor pelo objetivo.
    """

    n = len(retornos_esperados)

    if n < 2:
        return None

    peso_maximo = min(PESO_MAXIMO_OTIMIZACAO, 1.0)

    if n * peso_maximo < 1:
        peso_maximo = 1 / n

    rng = np.random.default_rng(42)
    melhor_pesos = None
    melhor_valor = -np.inf if objetivo == "max_sharpe" else np.inf

    for _ in range(20000):
        pesos = rng.dirichlet(np.ones(n))

        if pesos.max() > peso_maximo:
            continue

        retorno, volatilidade, sharpe = calcular_metricas_carteira(
            pesos,
            retornos_esperados,
            matriz_covariancia_anual,
            rf_anual
        )

        if objetivo == "max_sharpe":
            valor = sharpe
            if pd.notna(valor) and valor > melhor_valor:
                melhor_valor = valor
                melhor_pesos = pesos

        else:
            valor = volatilidade
            if pd.notna(valor) and valor < melhor_valor:
                melhor_valor = valor
                melhor_pesos = pesos

    if melhor_pesos is None:
        melhor_pesos = np.repeat(1 / n, n)

    return melhor_pesos


def criar_otimizacao_carteira_consolidada(retornos_diarios, ativos_completos, rf_anual):
    """
    Cria duas carteiras otimizadas no período consolidado de 2020 a 2025:
    1) carteira de máximo Índice de Sharpe;
    2) carteira de mínima variância.

    As restrições adotadas são:
    - somente posições compradas;
    - soma dos pesos igual a 100%;
    - peso máximo por ativo definido em PESO_MAXIMO_OTIMIZACAO.
    """

    (
        retornos_otimizacao,
        ativos_limpos,
        retornos_esperados,
        matriz_covariancia_anual
    ) = preparar_dados_otimizacao(retornos_diarios, ativos_completos)

    if retornos_otimizacao.empty or len(ativos_limpos) < 2:
        resumo_vazio = pd.DataFrame([{
            "Carteira": "Não calculável",
            "Retorno_Esperado_Anual": np.nan,
            "Volatilidade_Anual": np.nan,
            "Sharpe_Estimado": np.nan,
            "Taxa_Livre_Risco_Selic_Media": rf_anual,
            "Peso_Maximo_Por_Ativo": PESO_MAXIMO_OTIMIZACAO,
            "Metodo": "Otimização não realizada por dados insuficientes."
        }])

        return pd.DataFrame(), resumo_vazio, pd.DataFrame()

    carteiras = [
        ("Carteira_Maximo_Sharpe", "max_sharpe"),
        ("Carteira_Minima_Variancia", "min_variancia")
    ]

    lista_pesos = []
    lista_resumo = []

    for nome_carteira, objetivo in carteiras:

        if SCIPY_DISPONIVEL:
            pesos = otimizar_com_scipy(
                retornos_esperados,
                matriz_covariancia_anual,
                rf_anual,
                objetivo
            )

            metodo = "scipy.optimize — SLSQP"

        else:
            pesos = otimizar_fallback_sem_scipy(
                retornos_esperados,
                matriz_covariancia_anual,
                rf_anual,
                objetivo
            )

            metodo = "Fallback por geração aleatória de carteiras, pois scipy não está disponível"

        if pesos is None:
            pesos = np.repeat(1 / len(ativos_limpos), len(ativos_limpos))
            metodo = metodo + " — pesos iguais por falha na otimização"

        retorno, volatilidade, sharpe = calcular_metricas_carteira(
            pesos,
            retornos_esperados,
            matriz_covariancia_anual,
            rf_anual
        )

        for ativo, peso in zip(ativos_limpos, pesos):
            if peso > 0.0001:
                lista_pesos.append({
                    "Carteira": nome_carteira,
                    "Ativo": ativo,
                    "Peso": peso,
                    "Peso_%": peso * 100,
                    "Retorno_Esperado_Anual_Ativo": retornos_esperados.loc[ativo],
                    "Volatilidade_Anual_Ativo": np.sqrt(matriz_covariancia_anual.loc[ativo, ativo])
                })

        lista_resumo.append({
            "Carteira": nome_carteira,
            "Retorno_Esperado_Anual": retorno,
            "Volatilidade_Anual": volatilidade,
            "Sharpe_Estimado": sharpe,
            "Taxa_Livre_Risco_Selic_Media": rf_anual,
            "Peso_Maximo_Por_Ativo": PESO_MAXIMO_OTIMIZACAO,
            "Qtd_Ativos_Com_Peso": int(np.sum(pesos > 0.0001)),
            "Metodo": metodo
        })

    df_pesos = pd.DataFrame(lista_pesos)

    if not df_pesos.empty:
        df_pesos = df_pesos.sort_values(
            by=["Carteira", "Peso"],
            ascending=[True, False]
        )

    df_resumo = pd.DataFrame(lista_resumo)

    df_matriz_cov_otimizacao = matriz_covariancia_anual.copy()

    return df_pesos, df_resumo, df_matriz_cov_otimizacao


# ============================================================
# EXPLICAÇÕES DAS ABAS
# ============================================================

def explicacao_ranking(nome, indicador, criterio, objetivo):
    return [
        f"Esta aba apresenta o ranking {nome} das ações.",
        f"As ações são classificadas com base em {indicador}.",
        objetivo,
        criterio
    ]


explicacoes_abas = {
    "Base_Anual_Completa": [
        "Esta aba apresenta a base principal da pesquisa, reunindo os indicadores anuais das ações aprovadas nos filtros.",
        "Cada linha representa uma ação em um determinado ano, com indicadores de risco, retorno e fundamentos.",
        "Servir como base consolidada para os rankings, gráficos e análises do TCC.",
        "Inclui somente ações com dados completos de 2020 a 2025, ROE e ROIC calculáveis, setor cadastrado e indicadores essenciais preenchidos."
    ],

    "Acoes_Calculaveis": [
        "Esta aba lista as ações que possuem dados suficientes para entrar na amostra final.",
        "As ações listadas passaram pelos filtros de preço, indicadores de mercado, ROE, ROIC tradicional ou proxy, setor cadastrado e painel completo de 2020 a 2025.",
        "Facilitar a conferência da amostra final utilizada no TCC.",
        "Se a ação aparece nesta aba, ela foi considerada calculável dentro dos critérios do código."
    ],

    "Indicadores_Anuais": [
        "Esta aba apresenta os indicadores anuais de mercado calculados para cada ação.",
        "Os dados mostram retorno, preço inicial, preço final, risco, beta, Sharpe, Treynor, CAPM, Alpha e Selic usada no ano.",
        "Analisar o desempenho e o risco das ações ano a ano.",
        "Indicadores calculados a partir dos preços históricos das ações, do Ibovespa e da taxa Selic."
    ],

    "Fund_CVM_Anual": [
        "Esta aba apresenta os indicadores fundamentalistas calculados com dados da CVM.",
        "Mostra ROE, ROIC e Metodo_ROIC de cada ação por ano.",
        "Avaliar a rentabilidade contábil das empresas de forma objetiva e transparente.",
        "Quanto maior o ROE e o ROIC, melhor o desempenho fundamentalista. A coluna Metodo_ROIC informa se o ROIC foi tradicional, proxy financeiro, proxy alternativa ou não calculável."
    ],

    "Ranking_Setorial_Anual": [
        "Esta aba apresenta o ranking anual dos setores.",
        "Os setores são avaliados pela média dos indicadores das empresas pertencentes a cada setor.",
        "Identificar quais setores apresentaram melhor desempenho relativo em cada ano.",
        "Cada indicador atribui pontuação de 0 a 5. A pontuação máxima setorial é de 35 pontos."
    ],

    "Setorial_Consolidado": [
        "Esta aba apresenta o ranking consolidado dos setores no período de 2020 a 2025.",
        "Os setores são avaliados pela média dos indicadores no período completo.",
        "Identificar quais setores tiveram melhor desempenho geral entre 2020 e 2025.",
        "A posição final é definida pela soma dos pontos setoriais. Em caso de empate, usa-se a Pontuacao_Setorial_Multivariada."
    ],

    "Selic_Anual": [
        "Esta aba apresenta a taxa Selic média anual utilizada na pesquisa.",
        "A Selic representa a taxa livre de risco usada nos cálculos dos indicadores ajustados ao risco.",
        "Documentar a taxa livre de risco utilizada no estudo.",
        "A Selic foi coletada no Banco Central do Brasil pela série SGS 432."
    ],

    "Selic_Base_BCB": [
        "Esta aba apresenta a base original da Selic coletada no Banco Central.",
        "Mostra os dados históricos usados para calcular a média anual da Selic.",
        "Dar transparência à fonte da taxa livre de risco.",
        "Dados obtidos pela API do Banco Central."
    ],

    "Correlacao_Ativos": [
        "Esta aba apresenta a matriz de correlação entre os ativos da amostra final.",
        "Valores próximos de 1 indicam maior associação positiva; valores próximos de 0 indicam menor associação; valores negativos indicam movimentos opostos.",
        "Apoiar a análise de diversificação e a discussão relacionada à teoria de carteiras.",
        "Calculada a partir dos retornos diários dos ativos no período consolidado de 2020 a 2025."
    ],

    "Covariancia_Ativos": [
        "Esta aba apresenta a matriz de covariância entre os ativos da amostra final.",
        "Mostra como os retornos diários dos ativos variam conjuntamente ao longo do período analisado.",
        "Apoiar a análise de risco conjunto entre os ativos.",
        "Calculada a partir dos retornos diários dos ativos no período consolidado de 2020 a 2025."
    ],

    "Criterios_e_Explicacao": [
        "Esta aba documenta os critérios utilizados na pesquisa.",
        "Apresenta as fontes de dados, os indicadores, os critérios dos rankings, filtros e função das abas.",
        "Tornar a planilha autoexplicativa para análise, apresentação e banca.",
        "Contém explicações metodológicas sobre a construção dos rankings, tabelas, gráficos e filtros."
    ],

    "Acoes_Excluidas": [
        "Esta aba registra apenas as ações que ficaram fora da amostra final.",
        "Cada linha informa o ativo, o ano e o motivo da exclusão.",
        "Documentar a validação e limpeza da base de dados.",
        "Se uma ação entrou na Base_Anual_Completa, ela não aparece nesta aba."
    ],

    "Base_Consolidada_TCC": [
        "Esta aba consolida os indicadores médios das ações aprovadas entre 2020 e 2025.",
        "Cada linha representa uma ação, com médias de retorno, risco, retorno ajustado ao risco, ROE e ROIC.",
        "Servir de base para os rankings consolidados e gráficos do TCC.",
        "Calculada apenas com ações aprovadas em todos os filtros e com painel completo de 2020 a 2025."
    ],

    "Otimizacao_Carteira": [
        "Esta aba apresenta os pesos das carteiras otimizadas no período consolidado de 2020 a 2025.",
        "Foram construídas duas carteiras: uma de máximo Índice de Sharpe e uma de mínima variância.",
        "Mostrar como os indicadores calculados podem apoiar uma decisão prática de alocação de ativos.",
        "As carteiras usam retornos diários dos ativos da amostra final, matriz de covariância anualizada, taxa Selic média como taxa livre de risco, posições compradas, soma dos pesos igual a 100% e limite máximo por ativo."
    ],

    "Resumo_Otimizacao": [
        "Esta aba resume os resultados das carteiras otimizadas.",
        "Apresenta retorno esperado anual, volatilidade anual, Sharpe estimado, taxa livre de risco usada, quantidade de ativos com peso e método de otimização.",
        "Comparar a carteira de máximo Sharpe com a carteira de mínima variância.",
        "A carteira de máximo Sharpe prioriza a melhor relação entre retorno e risco. A carteira de mínima variância prioriza a menor volatilidade total."
    ],

    "Cov_Otimizacao": [
        "Esta aba apresenta a matriz de covariância anualizada utilizada na otimização de carteira.",
        "A matriz mostra como os retornos dos ativos da amostra final variam conjuntamente.",
        "Dar transparência aos dados usados na construção das carteiras otimizadas.",
        "Calculada a partir dos retornos diários dos ativos da amostra final, anualizada por 252 pregões."
    ]
}


explicacoes_abas.update({
    "Ranking_Retorno": explicacao_ranking(
        "anual", "retorno anual",
        "Critério de ranking: Quanto maior o retorno anual, melhor a posição.",
        "Identificar as ações com maior retorno em cada ano."
    ),

    "Retorno_Consolidado": explicacao_ranking(
        "consolidado", "retorno médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o retorno médio, melhor a posição.",
        "Identificar as ações com maior retorno médio no período."
    ),

    "Ranking_Desvio_Padrao": explicacao_ranking(
        "anual", "desvio-padrão anual",
        "Critério de ranking: Quanto menor o desvio-padrão, melhor a posição.",
        "Identificar as ações com menor dispersão dos retornos em cada ano."
    ),

    "DesvPad_Consolidado": explicacao_ranking(
        "consolidado", "desvio-padrão médio entre 2020 e 2025",
        "Critério de ranking: Quanto menor o desvio-padrão médio, melhor a posição.",
        "Identificar as ações com menor risco médio no período."
    ),

    "Ranking_Variancia": explicacao_ranking(
        "anual", "variância anual",
        "Critério de ranking: Quanto menor a variância, melhor a posição.",
        "Identificar as ações com menor dispersão quadrática dos retornos."
    ),

    "Variancia_Consolidado": explicacao_ranking(
        "consolidado", "variância média entre 2020 e 2025",
        "Critério de ranking: Quanto menor a variância média, melhor a posição.",
        "Identificar as ações com menor risco médio pela variância."
    ),

    "Ranking_Volatilidade": explicacao_ranking(
        "anual", "volatilidade anual",
        "Critério de ranking: Quanto menor a volatilidade, melhor a posição.",
        "Identificar as ações menos voláteis em cada ano."
    ),

    "Vol_Consolidado": explicacao_ranking(
        "consolidado", "volatilidade média entre 2020 e 2025",
        "Critério de ranking: Quanto menor a volatilidade média, melhor a posição.",
        "Identificar as ações menos voláteis no período."
    ),

    "Ranking_Beta": explicacao_ranking(
        "anual", "beta",
        "Critério de ranking: Quanto menor o beta, melhor a posição.",
        "Identificar as ações com menor risco sistemático em cada ano."
    ),

    "Beta_Consolidado": explicacao_ranking(
        "consolidado", "beta médio entre 2020 e 2025",
        "Critério de ranking: Quanto menor o beta médio, melhor a posição.",
        "Identificar as ações com menor risco sistemático médio."
    ),


    "Ranking_Sharpe": explicacao_ranking(
        "anual", "Índice de Sharpe",
        "Critério de ranking: Quanto maior o Sharpe, melhor a posição.",
        "Identificar as ações com melhor retorno ajustado ao risco total."
    ),

    "Sharpe_Consolidado": explicacao_ranking(
        "consolidado", "Sharpe médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o Sharpe médio, melhor a posição.",
        "Identificar as ações com melhor retorno ajustado ao risco no período."
    ),

    "Ranking_Treynor": explicacao_ranking(
        "anual", "Índice de Treynor",
        "Critério de ranking: Quanto maior o Treynor, melhor a posição.",
        "Identificar as ações com melhor retorno ajustado ao risco sistemático."
    ),

    "Treynor_Consolidado": explicacao_ranking(
        "consolidado", "Treynor médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o Treynor médio, melhor a posição.",
        "Identificar as ações com melhor retorno por unidade de beta no período."
    ),

    "Ranking_CAPM": explicacao_ranking(
        "anual", "retorno esperado pelo CAPM/KPM",
        "Critério de ranking: Quanto maior o CAPM/KPM, melhor a posição.",
        "Identificar as ações com maior retorno esperado em cada ano."
    ),

    "CAPM_Consolidado": explicacao_ranking(
        "consolidado", "CAPM/KPM médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o CAPM/KPM médio, melhor a posição.",
        "Identificar as ações com maior retorno esperado médio no período."
    ),

    "Ranking_Alpha": explicacao_ranking(
        "anual", "Alpha",
        "Critério de ranking: Quanto maior o Alpha, melhor a posição.",
        "Identificar as ações com maior desempenho acima do retorno esperado."
    ),

    "Alpha_Consolidado": explicacao_ranking(
        "consolidado", "Alpha médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o Alpha médio, melhor a posição.",
        "Identificar as ações com maior desempenho médio acima do esperado."
    ),

    "Ranking_ROE": explicacao_ranking(
        "anual", "ROE",
        "Critério de ranking: Quanto maior o ROE, melhor a posição.",
        "Identificar as empresas com maior retorno sobre o patrimônio líquido."
    ),

    "ROE_Consolidado": explicacao_ranking(
        "consolidado", "ROE médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o ROE médio, melhor a posição.",
        "Identificar as empresas com maior retorno médio sobre o patrimônio líquido."
    ),

    "Ranking_ROIC": explicacao_ranking(
        "anual", "ROIC",
        "Critério de ranking: Quanto maior o ROIC, melhor a posição.",
        "Identificar as empresas com maior retorno sobre o capital investido."
    ),

    "ROIC_Consolidado": explicacao_ranking(
        "consolidado", "ROIC médio entre 2020 e 2025",
        "Critério de ranking: Quanto maior o ROIC médio, melhor a posição.",
        "Identificar as empresas com maior retorno médio sobre o capital investido."
    )
})


# ============================================================
# ABA DE CRITÉRIOS E EXPLICAÇÃO
# ============================================================

criterios_e_explicacao = [
    {
        "Secao": "Fontes de Dados",
        "Item": "Yahoo Finance",
        "Descricao": "Fonte utilizada para coletar os preços históricos das ações e do Ibovespa.",
        "Criterio": "Os preços foram usados para calcular retorno, risco, beta, Sharpe, Treynor, CAPM e Alpha."
    },
    {
        "Secao": "Fontes de Dados",
        "Item": "Banco Central do Brasil",
        "Descricao": "Fonte utilizada para coletar a taxa Selic pela série SGS 432.",
        "Criterio": "A Selic foi usada como taxa livre de risco nos cálculos de Sharpe, Treynor e CAPM."
    },
    {
        "Secao": "Fontes de Dados",
        "Item": "CVM",
        "Descricao": "Fonte utilizada para coletar dados contábeis das companhias abertas.",
        "Criterio": "Os dados da CVM foram usados internamente para calcular ROE e ROIC."
    },
    {
        "Secao": "Amostra",
        "Item": "Painel balanceado",
        "Descricao": "Apenas ações com dados completos de 2020 a 2025 entram na base final.",
        "Criterio": "Ações com anos faltantes ou indicadores essenciais incompletos são excluídas."
    },
    {
        "Secao": "Amostra",
        "Item": "Ações calculáveis",
        "Descricao": "A aba Acoes_Calculaveis lista somente as ações que entraram na amostra final.",
        "Criterio": "A ação deve possuir preço, indicadores, ROE, ROIC tradicional ou proxy, setor e painel completo."
    },
    {
        "Secao": "ROE",
        "Item": "ROE pela CVM",
        "Descricao": "O ROE é calculado com base no lucro líquido dividido pelo patrimônio líquido.",
        "Criterio": "Quanto maior o ROE, melhor a rentabilidade sobre o patrimônio líquido."
    },
    {
        "Secao": "ROIC",
        "Item": "ROIC tradicional",
        "Descricao": "O ROIC tradicional é calculado pelo NOPAT dividido pelo capital investido.",
        "Criterio": "Quando as contas tradicionais estão disponíveis, o ROIC tradicional é priorizado."
    },
    {
        "Secao": "ROIC",
        "Item": "Proxy financeiro",
        "Descricao": "Para bancos, seguradoras, holdings e serviços financeiros, o ROE pode ser usado como proxy do ROIC devido à estrutura contábil desses setores.",
        "Criterio": "Esse tratamento evita a exclusão automática de empresas financeiras quando o ROIC tradicional não é adequado."
    },
    {
        "Secao": "ROIC",
        "Item": "Proxy alternativa",
        "Descricao": "Para empresas não financeiras, quando as contas tradicionais da CVM forem insuficientes, o ROE pode ser usado como proxy alternativa do ROIC.",
        "Criterio": "Esse tratamento preserva empresas com ROE calculável, mesmo quando o ROIC tradicional não puder ser apurado."
    },
    {
        "Secao": "ROIC",
        "Item": "Metodo_ROIC",
        "Descricao": "A coluna Metodo_ROIC mostra se o ROIC foi tradicional, proxy financeiro, proxy alternativa ou não calculável.",
        "Criterio": "A coluna Metodo_ROIC permanece na aba Fund_CVM_Anual para transparência metodológica."
    },
    {
        "Secao": "Ranking das ações",
        "Item": "Ranking individual por indicador",
        "Descricao": "As ações são classificadas separadamente em cada indicador.",
        "Criterio": "O trabalho não utiliza ranking geral único por soma de pontos para ações."
    },
    {
        "Secao": "Metodologia",
        "Item": "Resultados anuais como apoio",
        "Descricao": "A versão ano a ano permanece no código e na planilha como base de cálculo, conferência e apoio metodológico.",
        "Criterio": "No texto do TCC, os resultados anuais servem como apoio para a montagem dos resultados consolidados de 2020 a 2025."
    },
    {
        "Secao": "Ranking Setorial",
        "Item": "Pontuação de 0 a 5",
        "Descricao": "Cada indicador setorial atribui pontuação de 0 a 5 para os setores.",
        "Criterio": "A pontuação máxima setorial é de 35 pontos."
    },
    {
        "Secao": "Ranking Setorial",
        "Item": "Indicadores utilizados",
        "Descricao": "O ranking setorial utiliza Sharpe, Beta, Volatilidade, Alpha, CAPM/KPM, ROE e ROIC.",
        "Criterio": "O ranking setorial utiliza apenas indicadores de risco, retorno ajustado ao risco e fundamentos."
    },
    {
        "Secao": "Otimização de Carteira",
        "Item": "Carteira consolidada",
        "Descricao": "A otimização de carteira é realizada apenas no período consolidado de 2020 a 2025.",
        "Criterio": "A decisão evita a criação de várias carteiras ano a ano e mantém o tópico mais direto e objetivo."
    },
    {
        "Secao": "Otimização de Carteira",
        "Item": "Carteira de máximo Sharpe",
        "Descricao": "Carteira construída para buscar a melhor relação entre retorno esperado e volatilidade.",
        "Criterio": "O objetivo é maximizar o Índice de Sharpe estimado, usando a Selic média como taxa livre de risco."
    },
    {
        "Secao": "Otimização de Carteira",
        "Item": "Carteira de mínima variância",
        "Descricao": "Carteira construída para reduzir a volatilidade total do portfólio.",
        "Criterio": "O objetivo é minimizar a volatilidade anual estimada a partir da matriz de covariância dos retornos."
    },
    {
        "Secao": "Otimização de Carteira",
        "Item": "Restrições da carteira",
        "Descricao": "As carteiras permitem apenas posições compradas, com soma dos pesos igual a 100%.",
        "Criterio": "Foi adotado limite máximo por ativo para evitar concentração excessiva na carteira."
    },
    {
        "Secao": "Correlação e Covariância",
        "Item": "Matrizes",
        "Descricao": "As matrizes são calculadas com retornos diários dos ativos da amostra final.",
        "Criterio": "As matrizes apoiam a análise de diversificação e risco conjunto."
    }
]

df_criterios_e_explicacao = pd.DataFrame(criterios_e_explicacao)


# ============================================================
# FUNÇÕES DE TOP 15 E BASE CONSOLIDADA
# ============================================================

def criar_base_consolidada_tcc(base_anual):
    base = (
        base_anual
        .groupby(["Ativo", "Setor"], as_index=False)
        .agg(
            Retorno_Medio=("Retorno_Anual", "mean"),
            Desvio_Padrao_Medio=("Desvio_Padrao_Anual", "mean"),
            Variancia_Media=("Variancia_Anual", "mean"),
            Volatilidade_Media=("Volatilidade_Anual", "mean"),
            Beta_Medio=("Beta", "mean"),
            Sharpe_Medio=("Sharpe_Anual", "mean"),
            Treynor_Medio=("Treynor", "mean"),
            CAPM_Medio=("CAPM_Retorno_Esperado", "mean"),
            Alpha_Medio=("Alpha", "mean"),
            ROE_Medio=("ROE", "mean"),
            ROIC_Medio=("ROIC", "mean"),
            Quantidade_Anos=("Ano", "nunique")
        )
    )
    return base


# ============================================================
# FUNÇÕES DE GRÁFICOS
# ============================================================

def preparar_top_para_grafico(df, coluna_valor, maior_melhor=True, top_n=TOP_N):
    if df.empty or coluna_valor not in df.columns:
        return pd.DataFrame()

    base = df.dropna(subset=[coluna_valor]).copy()

    if base.empty:
        return pd.DataFrame()

    base = base.sort_values(
        by=coluna_valor,
        ascending=not maior_melhor
    ).head(top_n)

    return base


def adicionar_grafico(lista, aba, titulo, caminho, explicacao):
    if caminho is None:
        return

    lista.append({
        "Aba": aba,
        "Titulo": titulo,
        "Caminho": caminho,
        "Explicacao": explicacao
    })


def descricao_grafico(indicador, criterio, periodo, tipo, top_n=TOP_N):
    return [
        f"Gráfico de {tipo} apresentando o Top {top_n} de {indicador} para {periodo}.",
        "Compare o tamanho das barras para identificar as ações com melhor desempenho segundo o critério do indicador.",
        f"Apoiar a análise visual do indicador {indicador}.",
        criterio
    ]


def salvar_grafico_barras_vertical(
    df,
    coluna_categoria,
    coluna_valor,
    titulo,
    nome_arquivo,
    categoria,
    maior_melhor=True,
    top_n=TOP_N
):
    if df.empty or coluna_categoria not in df.columns or coluna_valor not in df.columns:
        return None

    base = preparar_top_para_grafico(df, coluna_valor, maior_melhor, top_n=top_n)

    if base.empty:
        return None

    pasta = criar_pasta_categoria(categoria)
    cores = plt.get_cmap("tab20")(np.linspace(0, 1, len(base)))

    plt.figure(figsize=(13, 7))
    barras = plt.bar(base[coluna_categoria], base[coluna_valor], color=cores)

    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel(coluna_categoria)
    plt.ylabel(coluna_valor)
    plt.xticks(rotation=45, ha="right")
    plt.grid(axis="y", alpha=0.25)

    for barra in barras:
        altura = barra.get_height()

        if pd.notna(altura):
            plt.text(
                barra.get_x() + barra.get_width() / 2,
                altura,
                f"{altura:.2f}",
                ha="center",
                va="bottom",
                fontsize=8
            )

    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def salvar_grafico_barras_horizontal(
    df,
    coluna_categoria,
    coluna_valor,
    titulo,
    nome_arquivo,
    categoria,
    maior_melhor=True,
    top_n=TOP_N
):
    if df.empty or coluna_categoria not in df.columns or coluna_valor not in df.columns:
        return None

    base = preparar_top_para_grafico(df, coluna_valor, maior_melhor, top_n=top_n)

    if base.empty:
        return None

    base = base.sort_values(by=coluna_valor, ascending=True)

    pasta = criar_pasta_categoria(categoria)
    cores = plt.get_cmap("tab20")(np.linspace(0, 1, len(base)))

    plt.figure(figsize=(13, 8))
    barras = plt.barh(base[coluna_categoria], base[coluna_valor], color=cores)

    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel(coluna_valor)
    plt.ylabel(coluna_categoria)
    plt.grid(axis="x", alpha=0.25)

    for barra in barras:
        largura = barra.get_width()

        if pd.notna(largura):
            plt.text(
                largura,
                barra.get_y() + barra.get_height() / 2,
                f" {largura:.2f}",
                va="center",
                fontsize=8
            )

    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def salvar_grafico_setores_horizontal(df, coluna_valor, titulo, nome_arquivo, categoria):
    if df.empty or coluna_valor not in df.columns or "Setor" not in df.columns:
        return None

    base = preparar_top_para_grafico(df, coluna_valor, True)

    if base.empty:
        return None

    base = base.sort_values(by=coluna_valor, ascending=True)

    pasta = criar_pasta_categoria(categoria)
    cores = plt.get_cmap("tab20")(np.linspace(0, 1, len(base)))

    plt.figure(figsize=(14, 8))
    barras = plt.barh(base["Setor"], base[coluna_valor], color=cores)

    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel(coluna_valor)
    plt.ylabel("Setores")
    plt.grid(axis="x", alpha=0.25)

    for barra in barras:
        largura = barra.get_width()

        if pd.notna(largura):
            plt.text(
                largura,
                barra.get_y() + barra.get_height() / 2,
                f" {largura:.2f}",
                va="center",
                fontsize=8
            )

    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def salvar_grafico_setores_vertical(df, coluna_valor, titulo, nome_arquivo, categoria):
    if df.empty or coluna_valor not in df.columns or "Setor" not in df.columns:
        return None

    base = preparar_top_para_grafico(df, coluna_valor, True)

    if base.empty:
        return None

    pasta = criar_pasta_categoria(categoria)
    cores = plt.get_cmap("tab20")(np.linspace(0, 1, len(base)))

    plt.figure(figsize=(14, 8))
    barras = plt.bar(base["Setor"], base[coluna_valor], color=cores)

    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel("Setores")
    plt.ylabel(coluna_valor)
    plt.xticks(rotation=45, ha="right")
    plt.grid(axis="y", alpha=0.25)

    for barra in barras:
        altura = barra.get_height()

        if pd.notna(altura):
            plt.text(
                barra.get_x() + barra.get_width() / 2,
                altura,
                f"{altura:.2f}",
                ha="center",
                va="bottom",
                fontsize=8
            )

    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def salvar_grafico_dispersao(
    df,
    coluna_x,
    coluna_y,
    titulo,
    nome_arquivo,
    categoria
):
    if df.empty or coluna_x not in df.columns or coluna_y not in df.columns:
        return None

    base = df.dropna(subset=[coluna_x, coluna_y]).copy()

    if base.empty:
        return None

    pasta = criar_pasta_categoria(categoria)

    plt.figure(figsize=(12, 7))
    plt.scatter(base[coluna_x], base[coluna_y], alpha=0.75)

    for _, linha in base.iterrows():
        plt.text(
            linha[coluna_x],
            linha[coluna_y],
            str(linha["Ativo"]),
            fontsize=8
        )

    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel(coluna_x)
    plt.ylabel(coluna_y)
    plt.grid(alpha=0.25)
    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho

def salvar_heatmap_matriz(
    matriz,
    titulo,
    nome_arquivo,
    categoria,
    cmap="Blues",
    vmin=None,
    vmax=None,
    casas_decimais=2,
    usar_notacao_cientifica=False,
    tamanho_figura=None,
    fonte_titulo=16,
    fonte_rotulos=18,
    fonte_valores=18,
    escala_valores=1.0,
    rotulo_barra=None
):
    """
    Salva um mapa de calor com valores legíveis.

    Ajustes principais:
    - usa tamanho de fonte moderado para evitar sobreposição;
    - permite multiplicar os valores apenas para visualização;
    - mantém os dados originais sem alteração nas abas da planilha;
    - evita que a covariância apareça como 0.00 quando os valores são pequenos.

    Observação:
    A opção escala_valores altera apenas o valor mostrado no gráfico.
    Ela não altera os cálculos nem as matrizes exportadas para o Excel.
    """

    if matriz.empty:
        return None

    pasta = criar_pasta_categoria(categoria)

    # Ajuste dinâmico do tamanho da figura.
    # Carteiras maiores precisam de mais espaço para os valores ficarem legíveis.
    if tamanho_figura is None:
        qtd = max(len(matriz.index), len(matriz.columns))
        largura = max(14, qtd * 1.05)
        altura = max(11, qtd * 0.95)
        tamanho_figura = (largura, altura)

    fig, ax = plt.subplots(figsize=tamanho_figura)

    matriz_plot = matriz.astype(float).copy() * escala_valores
    dados = matriz_plot.values.astype(float)

    if vmin is None:
        vmin = np.nanmin(dados)

    if vmax is None:
        vmax = np.nanmax(dados)

    im = ax.imshow(
        dados,
        cmap=cmap,
        aspect="auto",
        interpolation="nearest",
        vmin=vmin,
        vmax=vmax
    )

    cbar = plt.colorbar(im, ax=ax, fraction=0.046, pad=0.04)
    cbar.ax.tick_params(labelsize=10)

    if rotulo_barra:
        cbar.set_label(rotulo_barra, fontsize=10, fontweight="bold")

    ax.set_xticks(range(len(matriz.columns)))
    ax.set_xticklabels(
        matriz.columns,
        rotation=90,
        fontsize=fonte_rotulos,
        fontweight="bold"
    )

    ax.set_yticks(range(len(matriz.index)))
    ax.set_yticklabels(
        matriz.index,
        fontsize=fonte_rotulos,
        fontweight="bold"
    )

    def formatar_valor(valor):
        if pd.isna(valor):
            return ""

        limite_zero = 0.5 * (10 ** (-casas_decimais))

        if abs(valor) < limite_zero:
            valor = 0.0

        if usar_notacao_cientifica:
            return f"{valor:.2e}"

        return f"{valor:.{casas_decimais}f}"

    for i in range(len(matriz_plot.index)):
        for j in range(len(matriz_plot.columns)):
            valor = matriz_plot.iloc[i, j]

            if pd.notna(valor):
                texto = formatar_valor(valor)

                ax.text(
                    j,
                    i,
                    texto,
                    ha="center",
                    va="center",
                    fontsize=fonte_valores,
                    fontweight="bold",
                    color="black",
                    bbox=dict(
                        facecolor="white",
                        edgecolor="none",
                        alpha=0.55,
                        boxstyle="round,pad=0.06"
                    )
                )

    ax.set_title(titulo, fontsize=fonte_titulo, fontweight="bold")

    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=500, bbox_inches="tight")
    plt.close()

    return caminho







# ============================================================
# GERAÇÃO DOS GRÁFICOS ORGANIZADOS
# ============================================================

def gerar_graficos_anuais_e_consolidados(
    base_anual,
    base_consolidada,
    ranking_setorial_anual,
    ranking_setorial_consolidado
):
    """
    Gera apenas gráficos consolidados com Top 25 ações.
    Os dados anuais continuam existindo no código para apoiar o cálculo dos consolidados,
    mas os gráficos ano a ano não são mais exportados para o Excel.
    """
    caminhos = []

    indicadores = [
        {
            "aba": "Graficos_Retorno",
            "categoria": "retorno",
            "titulo": "Retorno",
            "coluna_consolidada": "Retorno_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o retorno, melhor."
        },
        {
            "aba": "Graficos_Desvio_Padrao",
            "categoria": "desvio_padrao",
            "titulo": "Desvio-Padrão",
            "coluna_consolidada": "Desvio_Padrao_Medio",
            "maior_melhor": False,
            "criterio": "Quanto menor o desvio-padrão, melhor."
        },
        {
            "aba": "Graficos_Volatilidade",
            "categoria": "volatilidade",
            "titulo": "Volatilidade",
            "coluna_consolidada": "Volatilidade_Media",
            "maior_melhor": False,
            "criterio": "Quanto menor a volatilidade, melhor."
        },
        {
            "aba": "Graficos_Variancia",
            "categoria": "variancia",
            "titulo": "Variância",
            "coluna_consolidada": "Variancia_Media",
            "maior_melhor": False,
            "criterio": "Quanto menor a variância, melhor."
        },
        {
            "aba": "Graficos_Beta",
            "categoria": "beta",
            "titulo": "Beta",
            "coluna_consolidada": "Beta_Medio",
            "maior_melhor": False,
            "criterio": "Quanto menor o Beta, melhor."
        },
        {
            "aba": "Graficos_Sharpe",
            "categoria": "sharpe",
            "titulo": "Sharpe",
            "coluna_consolidada": "Sharpe_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o Sharpe, melhor."
        },
        {
            "aba": "Graficos_Treynor",
            "categoria": "treynor",
            "titulo": "Treynor",
            "coluna_consolidada": "Treynor_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o Treynor, melhor."
        },
        {
            "aba": "Graficos_CAPM",
            "categoria": "capm",
            "titulo": "CAPM/KPM",
            "coluna_consolidada": "CAPM_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o retorno esperado pelo CAPM/KPM, melhor."
        },
        {
            "aba": "Graficos_Alpha",
            "categoria": "alpha",
            "titulo": "Alpha",
            "coluna_consolidada": "Alpha_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o Alpha, melhor."
        },
        {
            "aba": "Graficos_ROE",
            "categoria": "roe",
            "titulo": "ROE",
            "coluna_consolidada": "ROE_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o ROE, melhor."
        },
        {
            "aba": "Graficos_ROIC",
            "categoria": "roic",
            "titulo": "ROIC",
            "coluna_consolidada": "ROIC_Medio",
            "maior_melhor": True,
            "criterio": "Quanto maior o ROIC, melhor."
        }
    ]

    for item in indicadores:
        top_n_item = item.get("top_n", TOP_N)

        caminho = salvar_grafico_barras_horizontal(
            df=base_consolidada,
            coluna_categoria="Ativo",
            coluna_valor=item["coluna_consolidada"],
            titulo=f"Top {top_n_item} — {item['titulo']} consolidado 2020–2025",
            nome_arquivo=f"{item['categoria']}_consolidado_top25_horizontal.png",
            categoria=item["categoria"],
            maior_melhor=item["maior_melhor"],
            top_n=top_n_item
        )

        adicionar_grafico(
            caminhos,
            item["aba"],
            f"{item['titulo']} — Consolidado 2020–2025",
            caminho,
            descricao_grafico(
                item["titulo"],
                item["criterio"],
                "o período consolidado de 2020 a 2025",
                "barras horizontais",
                top_n=top_n_item
            )
        )

    caminho = salvar_grafico_setores_horizontal(
        ranking_setorial_consolidado,
        "Pontos_Setoriais",
        "Ranking setorial consolidado — 2020 a 2025",
        "setorial_consolidado_horizontal.png",
        "setorial"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Setorial",
        "Ranking setorial — Consolidado 2020–2025",
        caminho,
        [
            "Gráfico de barras horizontais do ranking setorial consolidado no período de 2020 a 2025.",
            "Compare o tamanho das barras para identificar os setores com maior pontuação total.",
            "Identificar quais setores tiveram melhor desempenho geral no período.",
            "Quanto maior Pontos_Setoriais, melhor a posição setorial."
        ]
    )

    return caminhos



def gerar_graficos_resumo_correlacao(
    base_consolidada
):
    caminhos = []

    caminho = salvar_grafico_dispersao(
        base_consolidada,
        "Volatilidade_Media",
        "Retorno_Medio",
        "Risco x Retorno — volatilidade média e retorno médio",
        "risco_x_retorno.png",
        "resumo"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Resumo",
        "Risco x Retorno",
        caminho,
        [
            "Gráfico de dispersão entre volatilidade média e retorno médio.",
            "Pontos mais à esquerda possuem menor risco; pontos mais altos possuem maior retorno.",
            "Visualizar o equilíbrio entre risco e retorno das ações.",
            "Melhor combinação: menor volatilidade e maior retorno."
        ]
    )

    caminho = salvar_grafico_dispersao(
        base_consolidada,
        "Beta_Medio",
        "Retorno_Medio",
        "Beta x Retorno médio",
        "beta_x_retorno.png",
        "resumo"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Resumo",
        "Beta x Retorno",
        caminho,
        [
            "Gráfico de dispersão entre beta médio e retorno médio.",
            "Pontos mais à esquerda possuem menor sensibilidade ao mercado; pontos mais altos possuem maior retorno.",
            "Avaliar o retorno das ações em relação ao risco sistemático.",
            "Melhor combinação: menor beta e maior retorno."
        ]
    )


    return caminhos



def salvar_grafico_pesos_carteira_otimizada(
    df_pesos,
    nome_carteira,
    titulo,
    nome_arquivo,
    categoria="otimizacao_carteira",
    top_n=TOP_N_OTIMIZACAO_GRAFICO
):
    if df_pesos.empty or "Carteira" not in df_pesos.columns:
        return None

    base = df_pesos[df_pesos["Carteira"] == nome_carteira].copy()

    if base.empty or "Peso_%" not in base.columns:
        return None

    # Para facilitar a visualização no TCC, o gráfico apresenta apenas
    # os ativos com maior participação na carteira. A aba Otimizacao_Carteira
    # continua mantendo todos os pesos calculados pelo modelo.
    base = base.sort_values("Peso_%", ascending=False).head(top_n)
    base = base.sort_values("Peso_%", ascending=True)
    pasta = criar_pasta_categoria(categoria)

    plt.figure(figsize=(14, 8))
    plt.barh(base["Ativo"], base["Peso_%"])
    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel("Peso na carteira (%)")
    plt.ylabel("Ativo")
    plt.grid(axis="x", alpha=0.25)

    for indice, valor in enumerate(base["Peso_%"]):
        plt.text(valor, indice, f" {valor:.2f}%", va="center", fontsize=9)

    plt.tight_layout()
    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def salvar_grafico_comparativo_otimizacao(
    df_resumo,
    titulo,
    nome_arquivo,
    categoria="otimizacao_carteira"
):
    if df_resumo.empty or "Carteira" not in df_resumo.columns:
        return None

    colunas = [
        "Retorno_Esperado_Anual",
        "Volatilidade_Anual",
        "Sharpe_Estimado"
    ]

    colunas_validas = [col for col in colunas if col in df_resumo.columns]

    if not colunas_validas:
        return None

    base = df_resumo[["Carteira"] + colunas_validas].copy()

    if base.empty:
        return None

    base_plot = base.set_index("Carteira")[colunas_validas].copy()

    # Retorno e volatilidade são apresentados em percentual; Sharpe é índice.
    for col in ["Retorno_Esperado_Anual", "Volatilidade_Anual"]:
        if col in base_plot.columns:
            base_plot[col] = base_plot[col] * 100

    base_plot = base_plot.rename(columns={
        "Retorno_Esperado_Anual": "Retorno esperado (%)",
        "Volatilidade_Anual": "Volatilidade (%)",
        "Sharpe_Estimado": "Sharpe estimado"
    })

    pasta = criar_pasta_categoria(categoria)

    ax = base_plot.plot(kind="bar", figsize=(12, 7))
    ax.set_title(titulo, fontsize=14, fontweight="bold")
    ax.set_xlabel("Carteira")
    ax.set_ylabel("Valor")
    ax.grid(axis="y", alpha=0.25)
    ax.legend(title="Métrica")
    plt.xticks(rotation=0)
    plt.tight_layout()

    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho



def salvar_grafico_comparativo_otimizacao_metrica(
    df_resumo,
    coluna_metrica,
    titulo,
    nome_arquivo,
    categoria="otimizacao_carteira",
    multiplicar_por_100=False,
    rotulo_y="Valor"
):
    if df_resumo.empty or "Carteira" not in df_resumo.columns or coluna_metrica not in df_resumo.columns:
        return None

    base = df_resumo[["Carteira", coluna_metrica]].dropna().copy()

    if base.empty:
        return None

    if multiplicar_por_100:
        base[coluna_metrica] = base[coluna_metrica] * 100

    pasta = criar_pasta_categoria(categoria)

    plt.figure(figsize=(10, 6))
    barras = plt.bar(base["Carteira"], base[coluna_metrica])
    plt.title(titulo, fontsize=14, fontweight="bold")
    plt.xlabel("Carteira")
    plt.ylabel(rotulo_y)
    plt.xticks(rotation=0)
    plt.grid(axis="y", alpha=0.25)

    for barra in barras:
        altura = barra.get_height()
        if pd.notna(altura):
            sufixo = "%" if multiplicar_por_100 else ""
            plt.text(
                barra.get_x() + barra.get_width() / 2,
                altura,
                f"{altura:.2f}{sufixo}",
                ha="center",
                va="bottom",
                fontsize=9
            )

    plt.tight_layout()
    caminho = os.path.join(pasta, nome_arquivo)
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def criar_matrizes_otimizacao_top_pesos(
    df_pesos,
    retornos_diarios,
    nome_carteira,
    top_n=TOP_N_OTIMIZACAO_GRAFICO
):
    """
    Cria as matrizes de correlação e covariância dos ativos com maior peso
    em uma carteira otimizada. Essa seleção é apenas visual: não altera os
    pesos calculados pelo modelo.
    """

    if (
        df_pesos.empty
        or retornos_diarios is None
        or retornos_diarios.empty
        or "Carteira" not in df_pesos.columns
        or "Ativo" not in df_pesos.columns
        or "Peso_%" not in df_pesos.columns
    ):
        return pd.DataFrame(), pd.DataFrame()

    base = (
        df_pesos[df_pesos["Carteira"] == nome_carteira]
        .sort_values("Peso_%", ascending=False)
        .head(top_n)
        .copy()
    )

    if base.empty:
        return pd.DataFrame(), pd.DataFrame()

    ativos_top = base["Ativo"].tolist()
    colunas_yahoo = [
        ativo + ".SA"
        for ativo in ativos_top
        if ativo + ".SA" in retornos_diarios.columns
    ]

    if len(colunas_yahoo) < 2:
        return pd.DataFrame(), pd.DataFrame()

    dados = retornos_diarios[colunas_yahoo].dropna(how="any").copy()

    if dados.empty or dados.shape[1] < 2:
        return pd.DataFrame(), pd.DataFrame()

    matriz_corr = dados.corr()
    matriz_cov = dados.cov()

    matriz_corr.columns = [limpar_ticker(c) for c in matriz_corr.columns]
    matriz_corr.index = [limpar_ticker(i) for i in matriz_corr.index]

    matriz_cov.columns = [limpar_ticker(c) for c in matriz_cov.columns]
    matriz_cov.index = [limpar_ticker(i) for i in matriz_cov.index]

    return matriz_corr, matriz_cov



def contar_ativos_carteira_otimizada(
    df_pesos,
    nome_carteira,
    limite_maximo=TOP_N_OTIMIZACAO_GRAFICO
):
    """
    Conta quantos ativos realmente possuem peso na carteira otimizada.

    O limite máximo continua existindo apenas como teto visual.
    Exemplo:
    - Se a carteira de máximo Sharpe tiver 9 ativos com peso, retorna 9;
    - Se a carteira de mínima variância tiver 15 ou mais ativos, retorna 15.
    """

    if (
        df_pesos.empty
        or "Carteira" not in df_pesos.columns
        or "Ativo" not in df_pesos.columns
        or "Peso_%" not in df_pesos.columns
    ):
        return 0

    base = df_pesos[
        (df_pesos["Carteira"] == nome_carteira)
        & (df_pesos["Peso_%"] > 0.0001)
    ].copy()

    if base.empty:
        return 0

    return min(len(base), limite_maximo)



def gerar_graficos_otimizacao_carteira(df_pesos, df_resumo, retornos_diarios=None):
    caminhos = []

    qtd_max_sharpe = contar_ativos_carteira_otimizada(
        df_pesos=df_pesos,
        nome_carteira="Carteira_Maximo_Sharpe",
        limite_maximo=TOP_N_OTIMIZACAO_GRAFICO
    )

    qtd_min_variancia = contar_ativos_carteira_otimizada(
        df_pesos=df_pesos,
        nome_carteira="Carteira_Minima_Variancia",
        limite_maximo=TOP_N_OTIMIZACAO_GRAFICO
    )

    # ============================================================
    # GRÁFICO DE PESOS — CARTEIRA DE MÁXIMO SHARPE
    # ============================================================

    if qtd_max_sharpe > 0:

        caminho = salvar_grafico_pesos_carteira_otimizada(
            df_pesos,
            "Carteira_Maximo_Sharpe",
            f"Principais Ativos da Carteira Otimizada — Máximo Sharpe ({qtd_max_sharpe} ativos)",
            f"otimizacao_pesos_maximo_sharpe_top{qtd_max_sharpe}.png",
            top_n=qtd_max_sharpe
        )

        adicionar_grafico(
            caminhos,
            "Graficos_Otimizacao",
            "Principais Ativos — Carteira de Máximo Sharpe",
            caminho,
            [
                f"Gráfico de barras horizontais com os {qtd_max_sharpe} ativos com participação na carteira de máximo Índice de Sharpe.",
                "Quanto maior o peso, maior a participação do ativo na carteira otimizada.",
                "Visualizar os principais ativos da carteira que busca a melhor relação entre risco e retorno.",
                "O gráfico considera apenas os ativos que efetivamente receberam peso na carteira otimizada."
            ]
        )

    # ============================================================
    # GRÁFICO DE PESOS — CARTEIRA DE MÍNIMA VARIÂNCIA
    # ============================================================

    if qtd_min_variancia > 0:

        caminho = salvar_grafico_pesos_carteira_otimizada(
            df_pesos,
            "Carteira_Minima_Variancia",
            f"Principais Ativos da Carteira Otimizada — Mínima Variância ({qtd_min_variancia} ativos)",
            f"otimizacao_pesos_minima_variancia_top{qtd_min_variancia}.png",
            top_n=qtd_min_variancia
        )

        adicionar_grafico(
            caminhos,
            "Graficos_Otimizacao",
            "Principais Ativos — Carteira de Mínima Variância",
            caminho,
            [
                f"Gráfico de barras horizontais com os {qtd_min_variancia} ativos com participação na carteira de mínima variância.",
                "Quanto maior o peso, maior a participação do ativo na carteira otimizada.",
                "Visualizar os principais ativos da carteira que busca reduzir a volatilidade total do portfólio.",
                "O gráfico considera apenas os ativos que efetivamente receberam peso na carteira otimizada."
            ]
        )

    # ============================================================
    # GRÁFICOS COMPARATIVOS DAS CARTEIRAS
    # ============================================================

    caminho = salvar_grafico_comparativo_otimizacao_metrica(
        df_resumo,
        "Retorno_Esperado_Anual",
        "Retorno Esperado Anual das Carteiras Otimizadas",
        "otimizacao_comparativo_retorno_esperado.png",
        multiplicar_por_100=True,
        rotulo_y="Retorno esperado anual (%)"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Otimizacao",
        "Comparativo — Retorno Esperado",
        caminho,
        [
            "Gráfico comparativo do retorno esperado anual das carteiras otimizadas.",
            "Valores maiores indicam maior retorno esperado anual estimado.",
            "Comparar o retorno esperado da carteira de máximo Sharpe com a carteira de mínima variância.",
            "Retorno apresentado em percentual ao ano."
        ]
    )

    caminho = salvar_grafico_comparativo_otimizacao_metrica(
        df_resumo,
        "Volatilidade_Anual",
        "Volatilidade Anual das Carteiras Otimizadas",
        "otimizacao_comparativo_volatilidade.png",
        multiplicar_por_100=True,
        rotulo_y="Volatilidade anual (%)"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Otimizacao",
        "Comparativo — Volatilidade",
        caminho,
        [
            "Gráfico comparativo da volatilidade anual das carteiras otimizadas.",
            "Valores menores indicam menor risco estimado da carteira.",
            "Comparar o risco da carteira de máximo Sharpe com a carteira de mínima variância.",
            "Volatilidade apresentada em percentual ao ano."
        ]
    )

    caminho = salvar_grafico_comparativo_otimizacao_metrica(
        df_resumo,
        "Sharpe_Estimado",
        "Índice de Sharpe Estimado das Carteiras Otimizadas",
        "otimizacao_comparativo_sharpe.png",
        multiplicar_por_100=False,
        rotulo_y="Sharpe estimado"
    )

    adicionar_grafico(
        caminhos,
        "Graficos_Otimizacao",
        "Comparativo — Índice de Sharpe",
        caminho,
        [
            "Gráfico comparativo do Índice de Sharpe estimado das carteiras otimizadas.",
            "Valores maiores indicam melhor relação entre retorno esperado e risco.",
            "Comparar a eficiência risco-retorno das carteiras otimizadas.",
            "Sharpe apresentado como índice, sem transformação percentual."
        ]
    )

    # ============================================================
    # MAPAS DE CALOR — CORRELAÇÃO E COVARIÂNCIA
    # ============================================================
    # Correção aplicada:
    # - A carteira de máximo Sharpe mostra a quantidade real de ativos com peso;
    # - Se ela tiver 9 ações, os mapas e nomes dos arquivos usarão "top9";
    # - A carteira de mínima variância continua usando até 15 ativos, se houver;
    # - Essa alteração não muda a otimização nem o benchmark contra Ibovespa e Selic.

    carteiras_heatmap = [
        (
            "Carteira_Maximo_Sharpe",
            "Máximo Sharpe",
            "maximo_sharpe",
            qtd_max_sharpe
        ),
        (
            "Carteira_Minima_Variancia",
            "Mínima Variância",
            "minima_variancia",
            qtd_min_variancia
        )
    ]

    for nome_carteira, nome_curto, arquivo_base, qtd_ativos_mapa in carteiras_heatmap:

        if qtd_ativos_mapa < 2:
            continue

        matriz_corr_otim, matriz_cov_otim = criar_matrizes_otimizacao_top_pesos(
            df_pesos,
            retornos_diarios,
            nome_carteira,
            top_n=qtd_ativos_mapa
        )

        # Mapa de calor da correlação

        caminho = salvar_heatmap_matriz(
            matriz_corr_otim,
            f"Mapa de calor da correlação — Carteira {nome_curto} ({qtd_ativos_mapa} ativos)",
            f"heatmap_correlacao_otimizacao_{arquivo_base}_top{qtd_ativos_mapa}.png",
            "otimizacao_carteira",
            cmap="RdBu_r",
            vmin=-1,
            vmax=1,
            casas_decimais=2,
            usar_notacao_cientifica=False,
            tamanho_figura=(18, 14),
            fonte_titulo=17,
            fonte_rotulos=18,
            fonte_valores=18,
            escala_valores=1.0
        )

        adicionar_grafico(
            caminhos,
            "Graficos_Otimizacao",
            f"Heatmap Correlação — Carteira {nome_curto}",
            caminho,
            [
                f"Mapa de calor da correlação entre os {qtd_ativos_mapa} ativos com participação na carteira {nome_curto}.",
                "Valores próximos de 1 indicam movimentos semelhantes; valores próximos de 0 indicam menor associação; valores negativos indicam movimentos opostos.",
                "Apoiar a análise de diversificação da carteira otimizada.",
                "O mapa é calculado com retornos diários de 2020 a 2025 e considera apenas os ativos que efetivamente receberam peso na carteira otimizada."
            ]
        )

        # Mapa de calor da covariância

        caminho = salvar_heatmap_matriz(
            matriz_cov_otim,
            f"Mapa de calor da covariância — Carteira {nome_curto} ({qtd_ativos_mapa} ativos, valores ×10.000)",
            f"heatmap_covariancia_otimizacao_{arquivo_base}_top{qtd_ativos_mapa}.png",
            "otimizacao_carteira",
            cmap="Blues",
            casas_decimais=2,
            usar_notacao_cientifica=False,
            tamanho_figura=(18, 14),
            fonte_titulo=17,
            fonte_rotulos=18,
            fonte_valores=18,
            escala_valores=10000,
            rotulo_barra="Covariância × 10.000"
        )

        adicionar_grafico(
            caminhos,
            "Graficos_Otimizacao",
            f"Heatmap Covariância — Carteira {nome_curto}",
            caminho,
            [
                f"Mapa de calor da covariância entre os {qtd_ativos_mapa} ativos com participação na carteira {nome_curto}.",
                "A covariância mostra como os retornos dos ativos variam conjuntamente.",
                "Apoiar a análise do risco conjunto da carteira otimizada.",
                "Para facilitar a leitura visual, os valores exibidos no gráfico foram multiplicados por 10.000; os dados originais permanecem sem alteração nas abas da planilha."
            ]
        )

    return caminhos


# ============================================================
# BENCHMARK DAS CARTEIRAS OTIMIZADAS — IBOVESPA E SELIC
# ============================================================

def calcular_benchmark_carteiras_otimizadas(
    df_pesos,
    retornos_diarios,
    ret_ibov_diario,
    df_selic
):
    """
    Calcula a evolução acumulada das duas carteiras otimizadas
    e compara com Ibovespa e Selic no período de 2020 a 2025.

    Todas as séries são transformadas em índice base 100.
    """

    if df_pesos.empty or retornos_diarios is None or retornos_diarios.empty:
        return pd.DataFrame()

    if "Carteira" not in df_pesos.columns or "Ativo" not in df_pesos.columns or "Peso" not in df_pesos.columns:
        return pd.DataFrame()

    # Converte retornos logarítmicos dos ativos para retornos simples.
    retornos_simples = np.exp(retornos_diarios.copy()) - 1

    # Padroniza os nomes das colunas para tickers sem .SA.
    retornos_simples.columns = [
        limpar_ticker(coluna) for coluna in retornos_simples.columns
    ]

    retornos_comparativo = pd.DataFrame(index=retornos_simples.index)

    carteiras = {
        "Carteira_Maximo_Sharpe": "Carteira Máximo Sharpe",
        "Carteira_Minima_Variancia": "Carteira Mínima Variância"
    }

    for nome_carteira, nome_grafico in carteiras.items():

        pesos_carteira = df_pesos[
            df_pesos["Carteira"] == nome_carteira
        ].copy()

        if pesos_carteira.empty:
            continue

        pesos_carteira["Ativo"] = pesos_carteira["Ativo"].apply(limpar_ticker)

        ativos_validos = [
            ativo
            for ativo in pesos_carteira["Ativo"].tolist()
            if ativo in retornos_simples.columns
        ]

        if len(ativos_validos) == 0:
            continue

        pesos = (
            pesos_carteira
            .set_index("Ativo")
            .loc[ativos_validos, "Peso"]
            .astype(float)
        )

        # Reescala os pesos para garantir soma igual a 100%.
        pesos = pesos / pesos.sum()

        retornos_carteira = (
            retornos_simples[ativos_validos]
            .mul(pesos, axis=1)
            .sum(axis=1, min_count=len(ativos_validos))
        )

        retornos_comparativo[nome_grafico] = retornos_carteira

    # Ibovespa como benchmark de mercado.
    if ret_ibov_diario is not None and not ret_ibov_diario.empty:
        retorno_ibov_simples = np.exp(ret_ibov_diario.copy()) - 1
        retornos_comparativo["Ibovespa"] = retorno_ibov_simples.reindex(
            retornos_comparativo.index
        )

    # Selic como benchmark de renda fixa / taxa livre de risco.
    if df_selic is not None and not df_selic.empty:

        selic = df_selic.copy()
        selic["data"] = pd.to_datetime(selic["data"], errors="coerce")
        selic["valor"] = pd.to_numeric(selic["valor"], errors="coerce")

        selic = (
            selic
            .dropna(subset=["data", "valor"])
            .sort_values("data")
            .set_index("data")
        )

        if not selic.empty:
            # A série SGS 432 representa a meta Selic anual em percentual.
            # Para o benchmark diário, ela é convertida em taxa diária aproximada.
            selic["Selic_Diaria"] = (1 + selic["valor"] / 100) ** (1 / 252) - 1

            selic_diaria = (
                selic["Selic_Diaria"]
                .reindex(retornos_comparativo.index)
                .ffill()
                .fillna(0)
            )

            retornos_comparativo["Selic"] = selic_diaria

    retornos_comparativo = retornos_comparativo.dropna(how="all")

    if retornos_comparativo.empty:
        return pd.DataFrame()

    benchmark = pd.DataFrame(index=retornos_comparativo.index)

    for coluna in retornos_comparativo.columns:
        retornos_coluna = retornos_comparativo[coluna].copy()

        if retornos_coluna.dropna().empty:
            continue

        # Nos dias sem retorno disponível, considera variação zero apenas
        # para manter a continuidade visual da série acumulada.
        evolucao = (1 + retornos_coluna.fillna(0)).cumprod() * 100

        primeira_observacao = evolucao.dropna().iloc[0]

        if pd.notna(primeira_observacao) and primeira_observacao != 0:
            evolucao = evolucao / primeira_observacao * 100

        benchmark[coluna] = evolucao

    return benchmark.dropna(how="all")


def salvar_grafico_benchmark_carteiras_otimizadas(df_benchmark):
    """
    Salva o gráfico comparativo das carteiras otimizadas
    contra Ibovespa e Selic.
    """

    if df_benchmark.empty:
        return None

    pasta = criar_pasta_categoria("otimizacao_carteira")
    caminho = os.path.join(
        pasta,
        "benchmark_carteiras_otimizadas_ibovespa_selic.png"
    )

    plt.figure(figsize=(14, 8))

    for coluna in df_benchmark.columns:
        plt.plot(
            df_benchmark.index,
            df_benchmark[coluna],
            linewidth=2,
            label=coluna
        )

    plt.title(
        "Evolução acumulada das carteiras otimizadas versus Ibovespa e Selic — 2020 a 2025",
        fontsize=14,
        fontweight="bold"
    )
    plt.xlabel("Ano")
    plt.ylabel("Índice acumulado — base 100")
    plt.legend()
    plt.grid(True, alpha=0.3)
    plt.tight_layout()
    plt.savefig(caminho, dpi=300, bbox_inches="tight")
    plt.close()

    return caminho


def gerar_grafico_benchmark_otimizacao(
    df_pesos,
    retornos_diarios,
    ret_ibov_diario,
    df_selic
):
    """
    Gera o gráfico comparativo das carteiras otimizadas
    com os benchmarks Ibovespa e Selic.
    """

    caminhos = []

    df_benchmark = calcular_benchmark_carteiras_otimizadas(
        df_pesos=df_pesos,
        retornos_diarios=retornos_diarios,
        ret_ibov_diario=ret_ibov_diario,
        df_selic=df_selic
    )

    caminho = salvar_grafico_benchmark_carteiras_otimizadas(df_benchmark)

    adicionar_grafico(
        caminhos,
        "Graficos_Otimizacao",
        "Benchmark — Carteiras Otimizadas x Ibovespa x Selic",
        caminho,
        [
            "Gráfico comparativo da evolução acumulada das carteiras otimizadas em relação ao Ibovespa e à Selic.",
            "Todas as séries são apresentadas em índice base 100, permitindo comparar a trajetória acumulada entre 2020 e 2025.",
            "Avaliar se as carteiras otimizadas apresentaram desempenho superior, inferior ou semelhante aos benchmarks de mercado e de taxa livre de risco.",
            "As carteiras utilizam os pesos calculados na otimização consolidada. O Ibovespa representa o benchmark de mercado e a Selic representa a taxa livre de risco aproximada."
        ]
    )

    return caminhos

def inserir_graficos_por_abas_excel(writer, caminhos_graficos):
    workbook = writer.book

    abas = sorted(list(set(item["Aba"] for item in caminhos_graficos)))

    explicacao_abas_graficos = {
        "Graficos_Resumo": [
            "Esta aba reúne gráficos gerais de apoio à análise do TCC.",
            "Os gráficos apresentam retorno, risco x retorno e beta x retorno.",
            "Fornecer uma visão geral dos resultados principais.",
            "Os gráficos usam ações aprovadas nos filtros finais."
        ],
        "Graficos_Retorno": [
            "Esta aba apresenta o gráfico consolidado do retorno médio no período de 2020 a 2025.",
            "O gráfico mostra as 25 ações com maior retorno médio no período consolidado.",
            "Avaliar o desempenho médio das ações pela rentabilidade.",
            "Quanto maior o retorno, melhor."
        ],
        "Graficos_Desvio_Padrao": [
            "Esta aba apresenta o gráfico consolidado do desvio-padrão médio no período de 2020 a 2025.",
            "O desvio-padrão mede a dispersão dos retornos em relação à média.",
            "Avaliar o risco das ações pela oscilação dos retornos.",
            "Quanto menor o desvio-padrão, melhor."
        ],
        "Graficos_Beta": [
            "Esta aba apresenta o gráfico consolidado do indicador Beta médio no período de 2020 a 2025.",
            "O gráfico consolidado é apresentado em barras horizontais para facilitar a leitura visual.",
            "Avaliar o risco sistemático das ações.",
            "Quanto menor o Beta, melhor."
        ],
        "Graficos_Volatilidade": [
            "Esta aba apresenta o gráfico consolidado da volatilidade média no período de 2020 a 2025.",
            "O gráfico consolidado é apresentado em barras horizontais para facilitar a comparação.",
            "Avaliar a oscilação dos retornos das ações.",
            "Quanto menor a volatilidade, melhor."
        ],
        "Graficos_Variancia": [
            "Esta aba apresenta o gráfico consolidado da variância média no período de 2020 a 2025.",
            "A variância mede a dispersão dos retornos em relação à média.",
            "Avaliar o risco individual das ações pela dispersão quadrática dos retornos.",
            "Quanto menor a variância, melhor."
        ],
        "Graficos_Sharpe": [
            "Esta aba apresenta o gráfico consolidado do Índice de Sharpe médio no período de 2020 a 2025.",
            "O Sharpe mostra o retorno ajustado ao risco total.",
            "Avaliar o retorno ajustado ao risco total.",
            "Quanto maior o Sharpe, melhor."
        ],
        "Graficos_Treynor": [
            "Esta aba apresenta o gráfico consolidado do Índice de Treynor médio no período de 2020 a 2025.",
            "O Treynor mostra o retorno ajustado ao risco sistemático, representado pelo beta.",
            "Avaliar o retorno das ações por unidade de risco sistemático.",
            "Quanto maior o Treynor, melhor."
        ],
        "Graficos_CAPM": [
            "Esta aba apresenta o gráfico consolidado do retorno esperado médio pelo CAPM/KPM no período de 2020 a 2025.",
            "O CAPM/KPM estima o retorno esperado da ação com base na taxa livre de risco, no beta e no retorno do mercado.",
            "Comparar o retorno esperado das ações segundo o modelo CAPM/KPM.",
            "Quanto maior o retorno esperado pelo CAPM/KPM, melhor."
        ],
        "Graficos_Alpha": [
            "Esta aba apresenta o gráfico consolidado do Alpha médio no período de 2020 a 2025.",
            "O Alpha mostra a diferença entre o retorno realizado e o retorno esperado pelo CAPM/KPM.",
            "Avaliar quais ações superaram o retorno esperado pelo modelo.",
            "Quanto maior o Alpha, melhor."
        ],
        "Graficos_ROE": [
            "Esta aba apresenta o gráfico consolidado do ROE médio no período de 2020 a 2025.",
            "O ROE mostra o retorno sobre o patrimônio líquido.",
            "Avaliar o retorno sobre o patrimônio líquido.",
            "Quanto maior o ROE, melhor."
        ],
        "Graficos_ROIC": [
            "Esta aba apresenta o gráfico consolidado do ROIC médio no período de 2020 a 2025.",
            "O ROIC mostra o retorno sobre o capital investido.",
            "Avaliar o retorno sobre o capital investido.",
            "Quanto maior o ROIC, melhor."
        ],
        "Graficos_Setorial": [
            "Esta aba apresenta o gráfico consolidado do ranking setorial.",
            "O gráfico mostra os setores classificados pela pontuação setorial consolidada.",
            "Comparar o desempenho dos setores pelo sistema de pontos.",
            "Quanto maior Pontos_Setoriais, melhor."
        ],
        "Graficos_Otimizacao": [
            "Esta aba apresenta os gráficos da otimização de carteira consolidada.",
            "Inclui os principais ativos por peso, comparativos separados de retorno, volatilidade e Sharpe, mapas de calor dos ativos com maior participação e benchmark contra Ibovespa e Selic.",
            "Apoiar a interpretação das carteiras de máximo Sharpe e mínima variância em relação aos referenciais de mercado e taxa livre de risco.",
            "Os gráficos de pesos mostram apenas os ativos com maior participação para facilitar a leitura; o benchmark usa índice base 100 para comparar a evolução acumulada das carteiras, do Ibovespa e da Selic."
        ]
    }

    for aba in abas:
        worksheet = workbook.create_sheet(aba[:31])

        explicacao = explicacao_abas_graficos.get(aba, [
            "Esta aba apresenta gráficos gerados automaticamente.",
            "Cada gráfico possui explicação própria.",
            "Facilitar a análise visual do TCC.",
            "Os critérios dependem do indicador apresentado."
        ])

        worksheet["A1"] = "Explicação da aba"
        worksheet["A2"] = "Descrição:"
        worksheet["B2"] = explicacao[0]
        worksheet["A3"] = "Como interpretar:"
        worksheet["B3"] = explicacao[1]
        worksheet["A4"] = "Objetivo:"
        worksheet["B4"] = explicacao[2]
        worksheet["A5"] = "Critério:"
        worksheet["B5"] = explicacao[3]

        linha_atual = 7

        itens_aba = [item for item in caminhos_graficos if item["Aba"] == aba]

        for item in itens_aba:
            titulo = item["Titulo"]
            caminho = item["Caminho"]
            explicacao_grafico = item["Explicacao"]

            worksheet[f"A{linha_atual}"] = f"Gráfico: {titulo}"
            worksheet[f"A{linha_atual + 1}"] = "Descrição:"
            worksheet[f"B{linha_atual + 1}"] = explicacao_grafico[0]
            worksheet[f"A{linha_atual + 2}"] = "Como interpretar:"
            worksheet[f"B{linha_atual + 2}"] = explicacao_grafico[1]
            worksheet[f"A{linha_atual + 3}"] = "Objetivo:"
            worksheet[f"B{linha_atual + 3}"] = explicacao_grafico[2]
            worksheet[f"A{linha_atual + 4}"] = "Critério:"
            worksheet[f"B{linha_atual + 4}"] = explicacao_grafico[3]

            if caminho is not None and os.path.exists(caminho):
                try:
                    img = OpenpyxlImage(caminho)
                    img.width = 720
                    img.height = 430
                    worksheet.add_image(img, f"A{linha_atual + 6}")
                    linha_atual += 31

                except Exception as erro:
                    worksheet[f"A{linha_atual + 6}"] = f"Erro ao inserir imagem: {erro}"
                    linha_atual += 8

            else:
                worksheet[f"A{linha_atual + 6}"] = "Imagem não encontrada."
                linha_atual += 8

        worksheet.column_dimensions["A"].width = 25
        worksheet.column_dimensions["B"].width = 120

# ============================================================
# EXECUÇÃO PRINCIPAL
# ============================================================

print("============================================================")
print("INICIANDO O DEFINITIVO — ANÁLISE ANUAL DE AÇÕES 2020 A 2025")
print("============================================================")

# ============================================================
# SELIC
# ============================================================

print("Coletando Selic pelo Banco Central do Brasil — SGS 432...")

rf_anual_media, df_selic, df_selic_anual = baixar_selic_media(inicio, fim)

print(f"Selic média anual 2020–2025: {rf_anual_media:.2%}")

# ============================================================
# PREÇOS DAS AÇÕES
# ============================================================

print("Baixando preços das ações pelo Yahoo Finance...")

precos = baixar_dados(ativos)

if precos.empty:
    raise Exception(
        "Nenhum dado de preço foi baixado pelo Yahoo Finance. "
        "Verifique sua conexão, os tickers ou a instalação do yfinance."
    )

# ============================================================
# IBOVESPA
# ============================================================

print("Baixando Ibovespa pelo Yahoo Finance...")

df_ibov = yf.download(
    "^BVSP",
    start=inicio,
    end=fim,
    progress=False,
    auto_adjust=False
)

if df_ibov.empty:
    raise Exception("Não foi possível baixar o Ibovespa pelo Yahoo Finance.")

if isinstance(df_ibov.columns, pd.MultiIndex):
    df_ibov.columns = df_ibov.columns.get_level_values(0)

if "Adj Close" in df_ibov.columns:
    ibov = df_ibov["Adj Close"].dropna()
elif "Close" in df_ibov.columns:
    ibov = df_ibov["Close"].dropna()
else:
    raise Exception("O Ibovespa não possui coluna Adj Close ou Close.")

# ============================================================
# RETORNOS DIÁRIOS
# ============================================================

print("Calculando retornos diários...")

retornos_diarios = np.log(precos / precos.shift(1)).dropna(how="all")
ret_ibov_diario = np.log(ibov / ibov.shift(1)).dropna()

# ============================================================
# INDICADORES ANUAIS DE MERCADO
# ============================================================

print("Calculando indicadores anuais de mercado...")

resultados_anuais = []

for ano in anos:

    rf_ano_linha = df_selic_anual[df_selic_anual["Ano"] == ano]

    if rf_ano_linha.empty:
        rf_ano = rf_anual_media
    else:
        rf_ano = rf_ano_linha["Rf_Anual"].iloc[0]

    dados_ano = retornos_diarios[retornos_diarios.index.year == ano]
    mercado_ano = ret_ibov_diario[ret_ibov_diario.index.year == ano]

    for ativo in dados_ano.columns:

        ticker = limpar_ticker(ativo)

        serie_preco_ano = precos[precos.index.year == ano][ativo].dropna()

        if len(serie_preco_ano) < 2:
            registrar_exclusao(
                ticker,
                ano,
                "Dados insuficientes para identificar preço inicial e final do ano"
            )
            continue

        preco_inicial_ano = serie_preco_ano.iloc[0]
        preco_final_ano = serie_preco_ano.iloc[-1]

        ra = dados_ano[ativo].dropna()
        rb = mercado_ano.loc[mercado_ano.index.intersection(ra.index)]
        ra = ra.loc[rb.index]

        if len(ra) < 30:
            registrar_exclusao(
                ticker,
                ano,
                "Dados de preço insuficientes no ano para calcular indicadores de mercado"
            )
            continue

        retorno_anual = np.exp(ra.sum()) - 1
        retorno_mercado_anual = np.exp(rb.sum()) - 1

        desvio_padrao_diario = ra.std()
        desvio_padrao_anual = desvio_padrao_diario * np.sqrt(252)
        volatilidade_anual = desvio_padrao_diario * np.sqrt(252)
        variancia_anual = ra.var() * 252


        sharpe_anual = (
            (retorno_anual - rf_ano) / volatilidade_anual
            if pd.notna(volatilidade_anual) and volatilidade_anual != 0
            else np.nan
        )

        cov = np.cov(ra, rb)[0][1]
        var = np.var(rb)

        beta = cov / var if var != 0 else np.nan

        treynor = (
            (retorno_anual - rf_ano) / beta
            if pd.notna(beta) and beta != 0
            else np.nan
        )

        capm = (
            rf_ano + beta * (retorno_mercado_anual - rf_ano)
            if pd.notna(beta)
            else np.nan
        )

        alpha = retorno_anual - capm if pd.notna(capm) else np.nan

        resultados_anuais.append({
            "Ano": ano,
            "Ativo": ticker,
            "Preco_Inicial_Ano": preco_inicial_ano,
            "Preco_Final_Ano": preco_final_ano,
            "Retorno_Anual": retorno_anual,
            "Desvio_Padrao_Anual": desvio_padrao_anual,
            "Variancia_Anual": variancia_anual,
            "Volatilidade_Anual": volatilidade_anual,
            "Beta": beta,
            "Sharpe_Anual": sharpe_anual,
            "Treynor": treynor,
            "CAPM_Retorno_Esperado": capm,
            "Alpha": alpha,
            "Rf_Anual_Selic": rf_ano
        })

df_indicadores_anuais = pd.DataFrame(resultados_anuais)

# ============================================================
# FUNDAMENTALISTAS CVM — ROE, ROIC E METODO_ROIC
# ============================================================

print("Calculando ROE, ROIC e Metodo_ROIC pela CVM...")

fundamentalistas_anuais = []

for ano in anos:

    print(f"Baixando dados CVM DFP {ano}...")

    try:
        zip_cvm = baixar_zip_cvm(ano)

        dre = ler_arquivo_cvm_zip(zip_cvm, f"DRE_con_{ano}")
        bpa = ler_arquivo_cvm_zip(zip_cvm, f"BPA_con_{ano}")
        bpp = ler_arquivo_cvm_zip(zip_cvm, f"BPP_con_{ano}")

        if dre.empty:
            dre = ler_arquivo_cvm_zip(zip_cvm, f"DRE_ind_{ano}")

        if bpa.empty:
            bpa = ler_arquivo_cvm_zip(zip_cvm, f"BPA_ind_{ano}")

        if bpp.empty:
            bpp = ler_arquivo_cvm_zip(zip_cvm, f"BPP_ind_{ano}")

        dre = preparar_df_cvm(dre)
        bpa = preparar_df_cvm(bpa)
        bpp = preparar_df_cvm(bpp)

        for ativo in ativos:

            ticker = limpar_ticker(ativo)
            cnpj = ticker_cnpj.get(ticker)
            setor = ticker_setor.get(ticker)

            if cnpj is None:
                registrar_exclusao(
                    ticker,
                    ano,
                    "Ticker sem CNPJ cadastrado no mapeamento interno"
                )
                continue

            if setor is None:
                registrar_exclusao(
                    ticker,
                    ano,
                    "Ticker sem setor cadastrado no mapeamento interno"
                )
                continue

            resultado = calcular_roe_roic_cvm(
                dre=dre,
                bpa=bpa,
                bpp=bpp,
                cnpj=cnpj,
                ano=ano,
                setor=setor
            )

            roe = resultado["ROE"]
            roic = resultado["ROIC"]
            metodo_roic = resultado["Metodo_ROIC"]
            # ============================================================
            # APLICAÇÃO DE AJUSTE MANUAL CONTROLADO DE ROE
            # ============================================================

            chave_manual = (ticker, ano)

            if pd.isna(roe) and chave_manual in roe_manual_excecoes:
                roe_manual = roe_manual_excecoes[chave_manual]

                roe = roe_manual
                roic = roe_manual
                metodo_roic = (
                    "Proxy manual: ROIC tratado pelo ROE por ajuste controlado de dado CVM"
                )

            if pd.isna(roe):
                registrar_exclusao(
                    ticker,
                    ano,
                    "Dados CVM insuficientes para calcular ROE"
                )
                continue 


            if pd.isna(roe):
                registrar_exclusao(
                    ticker,
                    ano,
                    "Dados CVM insuficientes para calcular ROE"
                )
                continue

            if pd.isna(roic):
                registrar_exclusao(
                    ticker,
                    ano,
                    "Dados CVM insuficientes para calcular ROIC tradicional ou proxy"
                )
                continue

            fundamentalistas_anuais.append({
                "Ano": ano,
                "Ativo": ticker,
                "Setor_CVM": setor,
                "ROE": roe,
                "ROIC": roic,
                "Metodo_ROIC": metodo_roic,
                "Lucro_Liquido": resultado["Lucro_Liquido"],
                "Patrimonio_Liquido": resultado["Patrimonio_Liquido"],
                "EBIT": resultado["EBIT"],
                "NOPAT": resultado["NOPAT"],
                "Divida_Bruta": resultado["Divida_Bruta"],
                "Caixa": resultado["Caixa"],
                "Capital_Investido": resultado["Capital_Investido"]
            })

    except Exception as e:
        for ativo in ativos:
            registrar_exclusao(
                limpar_ticker(ativo),
                ano,
                f"Erro ao processar CVM DFP do ano: {e}"
            )

df_fundamentalistas_anuais = pd.DataFrame(fundamentalistas_anuais)

# ============================================================
# BASE ANUAL COMPLETA
# ============================================================

print("Consolidando base anual...")

base_anual = df_indicadores_anuais.copy()

# Metodo_ROIC fica na aba Fund_CVM_Anual.
# Para a Base_Anual_Completa, entram apenas ROE e ROIC.

base_anual = base_anual.merge(
    df_fundamentalistas_anuais[
        [
            "Ano",
            "Ativo",
            "ROE",
            "ROIC"
        ]
    ],
    on=["Ano", "Ativo"],
    how="left"
)

base_anual["Setor"] = base_anual["Ativo"].map(ticker_setor)

# ============================================================
# VALIDAÇÃO DA BASE ANUAL
# ============================================================

print("Aplicando filtros rigorosos da amostra...")

colunas_essenciais = [
    "Preco_Inicial_Ano",
    "Preco_Final_Ano",
    "Retorno_Anual",
    "Desvio_Padrao_Anual",
    "Variancia_Anual",
    "Volatilidade_Anual",
    "Beta",
    "Sharpe_Anual",
    "Treynor",
    "CAPM_Retorno_Esperado",
    "Alpha",
    "ROE",
    "ROIC",
    "Setor"
]

linhas_invalidas = base_anual[
    base_anual[colunas_essenciais].isna().any(axis=1)
].copy()

for _, linha in linhas_invalidas.iterrows():
    registrar_exclusao(
        linha["Ativo"],
        linha["Ano"],
        "Removida da base anual por ausência de dados essenciais"
    )

base_anual = base_anual.dropna(subset=colunas_essenciais).copy()

# ============================================================
# PAINEL BALANCEADO — SOMENTE ATIVOS COMPLETOS DE 2020 A 2025
# ============================================================

print("Aplicando painel balanceado completo de 2020 a 2025...")

anos_necessarios = set(anos)

ativos_completos = (
    base_anual
    .groupby("Ativo")["Ano"]
    .apply(lambda x: set(x) == anos_necessarios)
)

ativos_completos = ativos_completos[ativos_completos].index.tolist()

ativos_incompletos = sorted(
    set(base_anual["Ativo"].unique()) - set(ativos_completos)
)

for ativo in ativos_incompletos:

    anos_disponiveis = sorted(
        base_anual.loc[base_anual["Ativo"] == ativo, "Ano"].unique()
    )

    anos_faltantes = sorted(
        list(anos_necessarios - set(anos_disponiveis))
    )

    registrar_exclusao(
        ativo,
        "2020-2025",
        f"Excluída da amostra balanceada. Anos faltantes: {anos_faltantes}"
    )

base_anual = base_anual[
    base_anual["Ativo"].isin(ativos_completos)
].copy()

df_indicadores_anuais = df_indicadores_anuais[
    df_indicadores_anuais["Ativo"].isin(ativos_completos)
].copy()

df_fundamentalistas_anuais = df_fundamentalistas_anuais[
    df_fundamentalistas_anuais["Ativo"].isin(ativos_completos)
].copy()

# ============================================================
# AÇÕES CALCULÁVEIS — AMOSTRA FINAL
# ============================================================

df_acoes_calculaveis = pd.DataFrame({
    "Ativo": sorted(base_anual["Ativo"].unique())
})

df_acoes_calculaveis["Setor"] = df_acoes_calculaveis["Ativo"].map(ticker_setor)

df_acoes_calculaveis["Situacao"] = "Entrou na amostra final"

df_acoes_calculaveis["Criterio"] = (
    "Possui dados completos de 2020 a 2025, indicadores de mercado, "
    "ROE, ROIC tradicional ou proxy e setor cadastrado."
)

# ============================================================
# RANKINGS INDIVIDUAIS POR INDICADOR — ANUAL
# ============================================================

print("Criando rankings anuais e consolidados...")

ranking_retorno = criar_ranking_anual(
    base_anual,
    "Retorno_Anual",
    "Retorno_Anual",
    True
)

ranking_desvio_padrao = criar_ranking_anual(
    base_anual,
    "Desvio_Padrao_Anual",
    "Desvio_Padrao_Anual",
    False
)

ranking_variancia = criar_ranking_anual(
    base_anual,
    "Variancia_Anual",
    "Variancia_Anual",
    False
)

ranking_volatilidade = criar_ranking_anual(
    base_anual,
    "Volatilidade_Anual",
    "Volatilidade_Anual",
    False
)

ranking_beta = criar_ranking_anual(
    base_anual,
    "Beta",
    "Beta",
    False
)


ranking_sharpe = criar_ranking_anual(
    base_anual,
    "Sharpe_Anual",
    "Sharpe_Anual",
    True
)

ranking_treynor = criar_ranking_anual(
    base_anual,
    "Treynor",
    "Treynor",
    True
)

ranking_capm = criar_ranking_anual(
    base_anual,
    "CAPM_Retorno_Esperado",
    "CAPM_Retorno_Esperado",
    True
)

ranking_alpha = criar_ranking_anual(
    base_anual,
    "Alpha",
    "Alpha",
    True
)

ranking_roe = criar_ranking_anual(
    base_anual,
    "ROE",
    "ROE",
    True
)

ranking_roic = criar_ranking_anual(
    base_anual,
    "ROIC",
    "ROIC",
    True
)


# ============================================================
# RANKINGS CONSOLIDADOS
# ============================================================

ranking_retorno_consolidado = criar_ranking_consolidado(
    base_anual,
    "Retorno_Anual",
    "Retorno_Anual",
    True
)

ranking_desvio_padrao_consolidado = criar_ranking_consolidado(
    base_anual,
    "Desvio_Padrao_Anual",
    "Desvio_Padrao_Anual",
    False
)

ranking_variancia_consolidado = criar_ranking_consolidado(
    base_anual,
    "Variancia_Anual",
    "Variancia_Anual",
    False
)

ranking_volatilidade_consolidado = criar_ranking_consolidado(
    base_anual,
    "Volatilidade_Anual",
    "Volatilidade_Anual",
    False
)

ranking_beta_consolidado = criar_ranking_consolidado(
    base_anual,
    "Beta",
    "Beta",
    False
)


ranking_sharpe_consolidado = criar_ranking_consolidado(
    base_anual,
    "Sharpe_Anual",
    "Sharpe_Anual",
    True
)

ranking_treynor_consolidado = criar_ranking_consolidado(
    base_anual,
    "Treynor",
    "Treynor",
    True
)

ranking_capm_consolidado = criar_ranking_consolidado(
    base_anual,
    "CAPM_Retorno_Esperado",
    "CAPM_Retorno_Esperado",
    True
)

ranking_alpha_consolidado = criar_ranking_consolidado(
    base_anual,
    "Alpha",
    "Alpha",
    True
)

ranking_roe_consolidado = criar_ranking_consolidado(
    base_anual,
    "ROE",
    "ROE",
    True
)

ranking_roic_consolidado = criar_ranking_consolidado(
    base_anual,
    "ROIC",
    "ROIC",
    True
)


# ============================================================
# RANKINGS SETORIAIS
# ============================================================

print("Criando rankings setoriais...")

ranking_setorial_anual = criar_ranking_setorial_anual(base_anual)
ranking_setorial_consolidado = criar_ranking_setorial_consolidado(base_anual)

# ============================================================
# MATRIZ DE CORRELAÇÃO E COVARIÂNCIA DOS ATIVOS DA AMOSTRA FINAL
# ============================================================

print("Calculando correlação e covariância com retornos diários...")

colunas_validas_yahoo = [
    ativo + ".SA"
    for ativo in ativos_completos
    if ativo + ".SA" in retornos_diarios.columns
]

matriz_correlacao = retornos_diarios[colunas_validas_yahoo].corr()
matriz_covariancia = retornos_diarios[colunas_validas_yahoo].cov()

matriz_correlacao.columns = [
    limpar_ticker(c) for c in matriz_correlacao.columns
]

matriz_correlacao.index = [
    limpar_ticker(i) for i in matriz_correlacao.index
]

matriz_covariancia.columns = [
    limpar_ticker(c) for c in matriz_covariancia.columns
]

matriz_covariancia.index = [
    limpar_ticker(i) for i in matriz_covariancia.index
]


# ============================================================
# OTIMIZAÇÃO DE CARTEIRA — CONSOLIDADO 2020 A 2025
# ============================================================

print("Calculando otimização de carteira consolidada 2020 a 2025...")

df_otimizacao_carteira, df_resumo_otimizacao, matriz_covariancia_otimizacao = (
    criar_otimizacao_carteira_consolidada(
        retornos_diarios=retornos_diarios,
        ativos_completos=ativos_completos,
        rf_anual=rf_anual_media
    )
)

# ============================================================
# BASE CONSOLIDADA TCC
# ============================================================

print("Criando base consolidada do TCC...")

base_consolidada_tcc = criar_base_consolidada_tcc(
    base_anual
)


# ============================================================
# GERAÇÃO DOS GRÁFICOS
# ============================================================

print("Gerando gráficos...")

caminhos_graficos = []

caminhos_graficos.extend(
    gerar_graficos_anuais_e_consolidados(
        base_anual,
        base_consolidada_tcc,
        ranking_setorial_anual,
        ranking_setorial_consolidado
    )
)

caminhos_graficos.extend(
    gerar_graficos_resumo_correlacao(
        base_consolidada_tcc
    )
)


caminhos_graficos.extend(
    gerar_graficos_otimizacao_carteira(
        df_otimizacao_carteira,
        df_resumo_otimizacao,
        retornos_diarios
    )
)

# Gráfico de benchmark das carteiras otimizadas contra Ibovespa e Selic.
caminhos_graficos.extend(
    gerar_grafico_benchmark_otimizacao(
        df_otimizacao_carteira,
        retornos_diarios,
        ret_ibov_diario,
        df_selic
    )
)

# ============================================================
# AÇÕES EXCLUÍDAS
# ============================================================

print("Organizando ações excluídas...")

df_acoes_excluidas = pd.DataFrame(acoes_excluidas)

if not df_acoes_excluidas.empty:

    df_acoes_excluidas["Ativo"] = df_acoes_excluidas["Ativo"].apply(limpar_ticker)
    df_acoes_excluidas["Ano"] = df_acoes_excluidas["Ano"].astype(str)

    ativos_base_final = set(base_anual["Ativo"].unique())

    df_acoes_excluidas = df_acoes_excluidas[
        ~df_acoes_excluidas["Ativo"].isin(ativos_base_final)
    ].copy()

    df_acoes_excluidas = df_acoes_excluidas.drop_duplicates()

    df_acoes_excluidas = df_acoes_excluidas.sort_values(
        by=["Ano", "Ativo", "Motivo_Exclusao"]
    )

else:
    df_acoes_excluidas = pd.DataFrame(
        columns=["Ativo", "Ano", "Motivo_Exclusao"]
    )

# ============================================================
# EXPORTAÇÃO PARA EXCEL
# ============================================================

print("Exportando resultados para Excel...")

with pd.ExcelWriter(arquivo_saida, engine="openpyxl") as writer:

    escrever_aba_com_explicacao(
        writer,
        base_anual,
        "Base_Anual_Completa",
        explicacoes_abas["Base_Anual_Completa"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_acoes_calculaveis,
        "Acoes_Calculaveis",
        explicacoes_abas["Acoes_Calculaveis"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_indicadores_anuais,
        "Indicadores_Anuais",
        explicacoes_abas["Indicadores_Anuais"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_fundamentalistas_anuais,
        "Fund_CVM_Anual",
        explicacoes_abas["Fund_CVM_Anual"]
    )

    # Rankings anuais e consolidados lado a lado.

    escrever_aba_com_explicacao(
        writer,
        ranking_retorno,
        "Ranking_Retorno",
        explicacoes_abas["Ranking_Retorno"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_retorno_consolidado,
        "Retorno_Consolidado",
        explicacoes_abas["Retorno_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_desvio_padrao,
        "Ranking_Desvio_Padrao",
        explicacoes_abas["Ranking_Desvio_Padrao"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_desvio_padrao_consolidado,
        "DesvPad_Consolidado",
        explicacoes_abas["DesvPad_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_variancia,
        "Ranking_Variancia",
        explicacoes_abas["Ranking_Variancia"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_variancia_consolidado,
        "Variancia_Consolidado",
        explicacoes_abas["Variancia_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_volatilidade,
        "Ranking_Volatilidade",
        explicacoes_abas["Ranking_Volatilidade"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_volatilidade_consolidado,
        "Vol_Consolidado",
        explicacoes_abas["Vol_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_beta,
        "Ranking_Beta",
        explicacoes_abas["Ranking_Beta"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_beta_consolidado,
        "Beta_Consolidado",
        explicacoes_abas["Beta_Consolidado"]
    )


    escrever_aba_com_explicacao(
        writer,
        ranking_sharpe,
        "Ranking_Sharpe",
        explicacoes_abas["Ranking_Sharpe"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_sharpe_consolidado,
        "Sharpe_Consolidado",
        explicacoes_abas["Sharpe_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_treynor,
        "Ranking_Treynor",
        explicacoes_abas["Ranking_Treynor"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_treynor_consolidado,
        "Treynor_Consolidado",
        explicacoes_abas["Treynor_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_capm,
        "Ranking_CAPM",
        explicacoes_abas["Ranking_CAPM"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_capm_consolidado,
        "CAPM_Consolidado",
        explicacoes_abas["CAPM_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_alpha,
        "Ranking_Alpha",
        explicacoes_abas["Ranking_Alpha"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_alpha_consolidado,
        "Alpha_Consolidado",
        explicacoes_abas["Alpha_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_roe,
        "Ranking_ROE",
        explicacoes_abas["Ranking_ROE"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_roe_consolidado,
        "ROE_Consolidado",
        explicacoes_abas["ROE_Consolidado"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_roic,
        "Ranking_ROIC",
        explicacoes_abas["Ranking_ROIC"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_roic_consolidado,
        "ROIC_Consolidado",
        explicacoes_abas["ROIC_Consolidado"]
    )

    # Ranking setorial.

    escrever_aba_com_explicacao(
        writer,
        ranking_setorial_anual,
        "Ranking_Setorial_Anual",
        explicacoes_abas["Ranking_Setorial_Anual"]
    )

    escrever_aba_com_explicacao(
        writer,
        ranking_setorial_consolidado,
        "Setorial_Consolidado",
        explicacoes_abas["Setorial_Consolidado"]
    )

    # Base consolidada do TCC.

    escrever_aba_com_explicacao(
        writer,
        base_consolidada_tcc,
        "Base_Consolidada_TCC",
        explicacoes_abas["Base_Consolidada_TCC"]
    )

    # Selic.

    escrever_aba_com_explicacao(
        writer,
        df_selic_anual,
        "Selic_Anual",
        explicacoes_abas["Selic_Anual"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_selic,
        "Selic_Base_BCB",
        explicacoes_abas["Selic_Base_BCB"]
    )

    # Matrizes completas da amostra final com index=True.

    escrever_aba_com_explicacao(
        writer,
        matriz_correlacao,
        "Correlacao_Ativos",
        explicacoes_abas["Correlacao_Ativos"],
        index=True
    )

    escrever_aba_com_explicacao(
        writer,
        matriz_covariancia,
        "Covariancia_Ativos",
        explicacoes_abas["Covariancia_Ativos"],
        index=True
    )

    # Otimização de carteira consolidada.

    escrever_aba_com_explicacao(
        writer,
        df_otimizacao_carteira,
        "Otimizacao_Carteira",
        explicacoes_abas["Otimizacao_Carteira"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_resumo_otimizacao,
        "Resumo_Otimizacao",
        explicacoes_abas["Resumo_Otimizacao"]
    )

    escrever_aba_com_explicacao(
        writer,
        matriz_covariancia_otimizacao,
        "Cov_Otimizacao",
        explicacoes_abas["Cov_Otimizacao"],
        index=True
    )

    # Abas finais.

    escrever_aba_com_explicacao(
        writer,
        df_criterios_e_explicacao,
        "Criterios_e_Explicacao",
        explicacoes_abas["Criterios_e_Explicacao"]
    )

    escrever_aba_com_explicacao(
        writer,
        df_acoes_excluidas,
        "Acoes_Excluidas",
        explicacoes_abas["Acoes_Excluidas"]
    )

    # Abas de gráficos.

    inserir_graficos_por_abas_excel(writer, caminhos_graficos)

# ============================================================
# FINALIZAÇÃO
# ============================================================

print("\n✅ O DEFINITIVO — ANÁLISE ANUAL DE AÇÕES 2020 A 2025 foi executado com sucesso!")
print(f"Arquivo Excel gerado: {arquivo_saida}")
print(f"Pasta dos gráficos gerada: {pasta_graficos}")

print("\nQuantidade de ações na amostra final:")
print(len(ativos_completos))

print("\nAções calculáveis que entraram na amostra final:")
print(df_acoes_calculaveis)

print("\nAjustes aplicados:")
print("- Filtros rigorosos mantidos.")
print("- Apenas ações completas de 2020 a 2025 entram na amostra final.")
print("- Criada a aba Acoes_Calculaveis para listar as ações que entraram na amostra final.")
print("- A aba Acoes_Excluidas mostra apenas ações realmente fora da amostra final.")
print("- Ações que entraram na Base_Anual_Completa não aparecem em Acoes_Excluidas.")
print("- Empresas financeiras, bancos, seguradoras, holdings e serviços financeiros permanecem na amostra se forem calculáveis.")
print("- ROIC tradicional foi mantido quando calculável.")
print("- Empresas financeiras recebem proxy de ROIC pelo ROE quando necessário.")
print("- Proxy alternativa de ROIC pelo ROE foi usada quando as contas tradicionais da CVM foram insuficientes.")
print("- Metodo_ROIC fica na aba Fund_CVM_Anual.")
print("- Base_Anual_Completa recebe apenas ROE e ROIC.")
print("- Rankings anuais e consolidados por indicador foram mantidos.")
print("- Não há ranking geral por soma de posições.")
print("- Ranking setorial usa pontuação de 0 a 5 por indicador.")
print("- Pontuação máxima setorial: 35 pontos.")
print("- Correlação e covariância são calculadas com retornos diários de 2020 a 2025.")
print("- Correlacao_Ativos e Covariancia_Ativos foram exportadas com index=True.")
print("- Otimização de carteira consolidada 2020 a 2025 foi incluída.")
print("- Foram criadas as abas Otimizacao_Carteira, Resumo_Otimizacao e Cov_Otimizacao.")
print("- Foram geradas duas carteiras: máximo Sharpe e mínima variância.")
print("- As carteiras, tabelas, abas e gráficos ano a ano foram removidos da exportação visual.")
print("- Mantidas as tabelas de apoio do ranking setorial consolidado.")
print("- Cada aba possui explicação no topo.")

print("\nAções excluídas:")
print(df_acoes_excluidas)