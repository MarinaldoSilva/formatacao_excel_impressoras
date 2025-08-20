import pandas as pd
import os

# Definição do caminho do arquivo
nome_arquivo = "Julho - 2024.xls"
caminho_base = os.path.join(r"\\192.168.150.3\ti\CPD\Planilhas para Dashboard\Impressora", nome_arquivo)

def carregar_arquivo():
    try:
        with open(caminho_base, "rb") as f:
            df = pd.read_excel(f, engine="xlrd", header=None)
        if df.empty:
            print("Arquivo não lido.")
            return None
        else:
            print("Arquivo lido com sucesso.")
            return df
    except Exception as e:
        print(f"Erro ao abrir o arquivo: {e}")
        return None

def extrair_info_endereco(endereco):
    """Quebra a coluna 'ENDEREÇO' em três partes sem removê-la."""
    if pd.isna(endereco):
        return pd.Series(["", "", ""])

    # Separar pela primeira ocorrência de "("
    if "(" in endereco:
        parte_principal = endereco.split("(")[0].strip()
        info_adicional = endereco.split("(")[1].split(")")[0].strip()  # Texto dentro de "()"
    else:
        parte_principal = endereco
        info_adicional = ""

    # Separar pelo "-"
    if "-" in endereco:
        complemento = endereco.split("-")[-1].strip()
    else:
        complemento = ""

    return pd.Series([parte_principal, info_adicional, complemento])

def processar_dados(df):
    try:
        df = df.drop(df.columns[[0,5,6,8,11]], axis=1)
        df = df.dropna(axis=0, how="all")
        df[4] = df[[3, 4]].apply(lambda x: " ".join(x.dropna().astype(str)), axis=1)

        # Renomear colunas
        df = df.rename(columns={1: "ENDEREÇO", 2: "IP", 4: "P&B", 7: "Cor", 9: "Páginas", 12: "Custo", 15: "%"})

        # Criar novas colunas sem remover "ENDEREÇO"
        if "ENDEREÇO" in df.columns:
            df[["Nome da Impressora", "Marca e Modelo", "Número de série"]] = df["ENDEREÇO"].apply(extrair_info_endereco)

        # Criar a nova coluna "Modelo" e mover o valor após "-" da coluna "Marca e Modelo"
        if "Marca e Modelo" in df.columns:
            df["Modelo"] = df["Marca e Modelo"].apply(lambda x: x.split("-")[-1].strip() if "-" in str(x) else "")

            # Atualizar "Marca e Modelo" para remover o trecho que foi movido
            df["Marca e Modelo"] = df["Marca e Modelo"].apply(lambda x: x.split("-")[0].strip() if "-" in str(x) else x)

        # Remover as linhas de 1 até 4
        df = df.drop(df.index[1:4])
        df = df.drop(df.columns[[2,6,7,8]], axis=1)

        caminho_saida = os.path.join(r"\\192.168.150.3\ti\CPD\Planilhas para Dashboard\Impressora", "dados_processados.xlsx")
        df.to_excel(caminho_saida, index=False, engine="openpyxl")

        print(df.columns)
        print(f"Arquivo salvo em: {caminho_saida}")
        return df

    except Exception as e:
        print(f"Erro ao processar os dados: {e}")
        return None

df_carregado = carregar_arquivo()
if df_carregado is not None:
    df_processado = processar_dados(df_carregado)
