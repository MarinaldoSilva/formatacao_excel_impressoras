import pandas as pd
import os
import re

caminho_base = r"\\127.0.0.1\planilhas\Planilhas para Dashboard\Impressora"

arquivos = [f"{mes} - 2024.xls" for mes in [
    "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro"
]]

dados_consolidados = []
total_geral = 0 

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
    if pd.isna(endereco):
        return pd.Series(["", "", ""])
    if "(" in endereco:
        parte_principal = endereco.split("(")[0].strip()
        info_adicional = endereco.split("(")[1].split(")")[0].strip()
    else:
        parte_principal = endereco
        info_adicional = ""

    complemento = endereco.split("-")[-1].strip() if "-" in endereco else ""

    return pd.Series([parte_principal, info_adicional, complemento])

def ajustar_modelo(df):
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
    global total_geral

    try:
        df = df.drop(df.columns[[0,5,6,8,11]], axis=1)
        df = df.dropna(axis=0, how="all")
        df[4] = df[[3, 4]].apply(lambda x: " ".join(x.dropna().astype(str)), axis=1)

        df = df.rename(columns={1: "ENDEREÇO", 2: "IP", 4: "P&B", 7: "Cor", 9: "Páginas", 12: "Custo", 15: "%"})

        if "ENDEREÇO" in df.columns:
            df[["Nome da Impressora", "Marca e Modelo", "Número de série"]] = df["ENDEREÇO"].apply(extrair_info_endereco)

        if "Marca e Modelo" in df.columns:
            df = ajustar_modelo(df)

        df["Modo"] = df["IP"].apply(lambda x: "Network" if "Network" in str(x) else ("Local" if "Local" in str(x) else ""))

        match = re.match(r"(\w+) - (\d{4})", nome_arquivo)
        if match:
            mes, ano = match.groups()
            df["Mês"] = mes
            df["Ano"] = ano

        df = df[~df.apply(lambda row: row.astype(str).str.contains("Relatório por impressoras", case=False, na=False).any(), axis=1)]

        df = df.iloc[:-3] if len(df) > 3 else df

        df = df[~df.apply(lambda row: row.astype(str).str.contains(r"\d{2}/\d{2}/\d{4} \| \d{2}:\d{2}:\d{2}", regex=True, na=False).any(), axis=1)]
        df = df[~df.apply(lambda row: row.astype(str).str.contains("Total geral", case=False, na=False).any(), axis=1)]
        df = df[~df.apply(lambda row: row.astype(str).str.contains("Total de registros", case=False, na=False).any(), axis=1)]

        df = df[~df.apply(lambda row: row.astype(str).str.startswith("01/").any(), axis=1)]
        df = df[~df.apply(lambda row: row.astype(str).str.startswith("PROCAPE").any(), axis=1)]

        df = df.dropna(axis=1, how="all")

        total_geral += len(df)

        dados_consolidados.append(df)

        return df

    except Exception as e:
        print(f"Erro ao processar os dados do arquivo {nome_arquivo}: {e}")
        return None

for nome_arquivo in arquivos:
    caminho_arquivo = os.path.join(caminho_base, nome_arquivo)
    df_carregado = carregar_arquivo(caminho_arquivo)
    if df_carregado is not None:
        processar_dados(df_carregado, nome_arquivo)

df_final = pd.concat(dados_consolidados, ignore_index=True)

df_total = pd.DataFrame([["Total Geral"] + [""] * (len(df_final.columns) - 2) + [total_geral]], columns=df_final.columns)

df_final = pd.concat([df_final, df_total], ignore_index=True)

caminho_saida_consolidado = os.path.join(caminho_base, "dados_processados.xlsx")
df_final.to_excel(caminho_saida_consolidado, index=False, engine="openpyxl")

print(f"Todos os dados foram processados e salvos em: {caminho_saida_consolidado}")
