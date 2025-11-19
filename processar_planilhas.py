import os
import pandas as pd
import sys

# Perguntar a empresa
empresa = input("Qual empresa deseja processar? [essentia / voltalia]: ").strip().lower()
if empresa not in ["essentia", "voltalia"]:
    print("Empresa inválida.")
    sys.exit(1)

# Caminhos das planilhas raiz
master_path = f"{empresa}.xlsx"
pasta_planilhas = f"{empresa}_homol"

# Verificações
if not os.path.exists(master_path):
    print(f"❌ Planilha raiz '{master_path}' não encontrada.")
    sys.exit(1)

if not os.path.exists(pasta_planilhas):
    print(f"❌ Pasta '{pasta_planilhas}' não encontrada.")
    sys.exit(1)

# Carregar planilha raiz para mapeamento {codigo_agente: id_empresa}
print(f"📄 Carregando planilha raiz: {master_path}")
df_master = pd.read_excel(master_path, engine="openpyxl")
df_master = df_master[["CODIGO_AGENTE", "DSC_EMPRESA", "ID_EMPRESA"]].dropna()
df_master["CODIGO_AGENTE"] = df_master["CODIGO_AGENTE"].astype(int)
df_master["ID_EMPRESA"] = df_master["ID_EMPRESA"].astype(int)
mapa_id_empresa = dict(zip(df_master["CODIGO_AGENTE"], df_master["ID_EMPRESA"]))

# Processar cada planilha
print(f"📂 Lendo planilhas em: {pasta_planilhas}")
arquivos = [f for f in os.listdir(pasta_planilhas) if f.lower().endswith(".xlsx")]
for nome in arquivos:
    caminho = os.path.join(pasta_planilhas, nome)
    try:
        df = pd.read_excel(caminho, header=None, engine="openpyxl")

        codigo_agente = int(df.iloc[1, 0])
        id_empresa = mapa_id_empresa.get(codigo_agente, "NÃO ENCONTRADO")

        # Encontrar linha com "transmissoras" na coluna B (índice 1)
        linha_inicio = None
        for i, val in enumerate(df.iloc[:, 1]):
            if isinstance(val, str) and "transmissoras" in val.lower():
                linha_inicio = i + 1
                break

        if linha_inicio is None:
            print(f"⚠️  Palavra 'transmissoras' não encontrada em {nome}")
            continue

        # Ler apenas 3 linhas úteis com CNPJ e valor
        linhas_exibidas = 0
        for _, row in df.iloc[linha_inicio:].iterrows():
            if linhas_exibidas >= 3:
                break
            cnpj = row[2] if pd.notna(row[2]) else None
            valor = row[7] if pd.notna(row[7]) else None
            if cnpj and valor:
                print(f"{nome}\t{codigo_agente}\t{id_empresa}\t{str(cnpj).strip()}\t{valor}")
                linhas_exibidas += 1

    except Exception as e:
        print(f"❌ Erro ao processar {nome}: {e}")
