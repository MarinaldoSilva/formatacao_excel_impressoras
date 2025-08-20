import pandas as pd
import os
import re

# Definição do diretório onde estão as planilhas
caminho_base = r"\\192.168.150.3\ti\CPD\Planilhas para Dashboard\Impressora"

# Lista de arquivos para processar (de Janeiro a Dezembro)
arquivos = [f"{mes} - 2024.xls" for mes in [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]]

# Lista para armazenar os dados processados
dados_consolidados = []
total_geral = 0  # Variável para armazenar o total geral ao longo dos meses

def carregar_arquivo(caminho_arquivo):
    try:
        with open(caminho_arquivo, "rb") as f:
            df = pd.read_excel(caminho_arquivo, engine="xlrd", header=None)
        if df.empty:
            print(f"Arquivo {caminho_arquivo} não lido.")
            return None
        else:
            print(f"Arquivo {caminho_arquivo} lido com sucesso.")
            return df
    except Exception as e:
        print(f"Erro ao abrir o arquivo {caminho_arquivo}: {e}")
        return None

def extrair_info_endereco(endereco):
    """Quebra a coluna 'ENDEREÇO' em três partes sem removê-la."""
    if pd.isna(endereco):
        return pd.Series(["", "", ""])

    # Separar pela primeira ocorrência de "("
    if "(" in endereco:
        parte_principal = endereco.split("(")[0].strip()
        info_adicional = endereco.split("(")[1].split(")")[0].strip()
    else:
        parte_principal = endereco
        info_adicional = ""

    # Separar pelo "-"
    complemento = endereco.split("-")[-1].strip() if "-" in endereco else ""

    return pd.Series([parte_principal, info_adicional, complemento])

def ajustar_modelo(df):
    """Move corretamente o conteúdo após os delimitadores para 'Modelo'."""
    delimitadores = ["HP", "Samsung"]

    def separar_modelo(texto):
        if pd.isna(texto):
            return "", texto

        for delimitador in delimitadores:
            if delimitador in texto:
                partes = texto.split(delimitador, 1)
                if len(partes) > 1:
                    modelo_extracao = partes[1].strip()
                    palavras_ignoradas = ["Network", "Local"]
                    modelo_extracao = " ".join([palavra for palavra in modelo_extracao.split() if palavra not in palavras_ignoradas])
                    return modelo_extracao, delimitador

        return "", texto  

    df[["Modelo", "Marca e Modelo"]] = df["Marca e Modelo"].apply(lambda x: pd.Series(separar_modelo(x)))
    return df

def processar_dados(df, nome_arquivo):
    global total_geral  # Permite atualizar a variável total_geral

    try:
        df = df.drop(df.columns[[0,5,6,8,11]], axis=1)
        df = df.dropna(axis=0, how="all")
        df[4] = df[[3, 4]].apply(lambda x: " ".join(x.dropna().astype(str)), axis=1)

        # Renomear colunas
        df = df.rename(columns={1: "ENDEREÇO", 2: "IP", 4: "P&B", 7: "Cor", 9: "Páginas", 12: "Custo", 15: "%"})

        # Criar novas colunas sem remover "ENDEREÇO"
        if "ENDEREÇO" in df.columns:
            df[["Nome da Impressora", "Marca e Modelo", "Número de série"]] = df["ENDEREÇO"].apply(extrair_info_endereco)

        # Ajustar corretamente "Modelo"
        if "Marca e Modelo" in df.columns:
            df = ajustar_modelo(df)

        # Criar a coluna "Modo" e mover "Network" ou "Local" da coluna "IP"
        df["Modo"] = df["IP"].apply(lambda x: "Network" if "Network" in str(x) else ("Local" if "Local" in str(x) else ""))

        # Extrair mês e ano do nome do arquivo
        match = re.match(r"(\w+) - (\d{4})", nome_arquivo)
        if match:
            mes, ano = match.groups()
            df["Mês"] = mes
            df["Ano"] = ano

        # Remover as linhas que contêm "Relatório por impressoras"
        df = df[~df.apply(lambda row: row.astype(str).str.contains("Relatório por impressoras", case=False, na=False).any(), axis=1)]

        # Remover as últimas 3 linhas do DataFrame
        df = df.iloc[:-3] if len(df) > 3 else df

        # Remover linhas contendo "Total geral", "Total de registros" ou datas no formato "DD/MM/YYYY | HH:MM:SS"
        df = df[~df.apply(lambda row: row.astype(str).str.contains(r"\d{2}/\d{2}/\d{4} \| \d{2}:\d{2}:\d{2}", regex=True, na=False).any(), axis=1)]
        df = df[~df.apply(lambda row: row.astype(str).str.contains("Total geral", case=False, na=False).any(), axis=1)]
        df = df[~df.apply(lambda row: row.astype(str).str.contains("Total de registros", case=False, na=False).any(), axis=1)]

        # Atualizar o total geral com o número de registros do mês
        total_geral += len(df)

        # Adicionar os dados processados à lista para consolidação
        dados_consolidados.append(df)

        return df

    except Exception as e:
        print(f"Erro ao processar os dados do arquivo {nome_arquivo}: {e}")
        return None

# Processamento em lote para todas as planilhas
for nome_arquivo in arquivos:
    caminho_arquivo = os.path.join(caminho_base, nome_arquivo)
    df_carregado = carregar_arquivo(caminho_arquivo)
    if df_carregado is not None:
        processar_dados(df_carregado, nome_arquivo)

# Criar um único DataFrame consolidado e adicionar o total geral
df_final = pd.concat(dados_consolidados, ignore_index=True)

# Adicionar a última linha com o total geral de registros corretamente
df_total = pd.DataFrame([["Total Geral"] + [""] * (len(df_final.columns) - 2) + [total_geral]], columns=df_final.columns)

# Adicionar ao DataFrame consolidado
df_final = pd.concat([df_final, df_total], ignore_index=True)

# Salvar em um único arquivo
caminho_saida_consolidado = os.path.join(caminho_base, "dados_consolidados.xlsx")
df_final.to_excel(caminho_saida_consolidado, index=False, engine="openpyxl")

print(f"Todos os dados foram consolidados e salvos em: {caminho_saida_consolidado}")
