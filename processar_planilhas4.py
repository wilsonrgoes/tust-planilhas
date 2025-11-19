import os
import sys
import pandas as pd
import oracledb
from dotenv import load_dotenv
from datetime import datetime

# 🌐 Parâmetros fixos
MES_REFERENCIA = 62025
DAT_1_PARCELA = datetime.strptime("15/07/2025", "%d/%m/%Y")
DAT_2_PARCELA = datetime.strptime("25/07/2025", "%d/%m/%Y")
DAT_3_PARCELA = datetime.strptime("05/08/2025", "%d/%m/%Y")

# 🔍 Perguntar empresa
empresa = input("Qual empresa deseja processar? [essentia / voltalia]: ").strip().lower()
if empresa not in ["essentia", "voltalia"]:
    print("Empresa inválida.")
    sys.exit(1)

# 🔧 Carregar variáveis do ambiente correspondente
env_path = f".env.{empresa}"
if not os.path.exists(env_path):
    print(f"Arquivo de ambiente {env_path} não encontrado.")
    sys.exit(1)
load_dotenv(dotenv_path=env_path)

DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")
DB_DSN = os.getenv("DB_DSN")

if not all([DB_USER, DB_PASSWORD, DB_DSN]):
    print("Credenciais de banco de dados incompletas.")
    sys.exit(1)

# 📦 Caminhos
master_path = f"{empresa}.xlsx"
pasta_planilhas = f"{empresa}_homol"

if not os.path.exists(master_path):
    print(f"❌ Planilha raiz '{master_path}' não encontrada.")
    sys.exit(1)

if not os.path.exists(pasta_planilhas):
    print(f"❌ Pasta '{pasta_planilhas}' não encontrada.")
    sys.exit(1)

# 📄 Planilha mestre
print(f"📄 Carregando planilha raiz: {master_path}")
df_master = pd.read_excel(master_path, engine="openpyxl")
df_master = df_master[["CODIGO_AGENTE", "DSC_EMPRESA", "ID_EMPRESA"]].dropna()
df_master = df_master[df_master["CODIGO_AGENTE"].notna()]
df_master["CODIGO_AGENTE"] = df_master["CODIGO_AGENTE"].astype(int)
df_master["ID_EMPRESA"] = df_master["ID_EMPRESA"].astype(int)
mapa_empresa = df_master.set_index("CODIGO_AGENTE").to_dict(orient="index")

# 🔌 Conexão Oracle (modo thick)
oracledb.init_oracle_client(lib_dir=r"C:\instantclient_23_7")
conn = oracledb.connect(user=DB_USER, password=DB_PASSWORD, dsn=DB_DSN)
cursor = conn.cursor()

# 📂 Processar planilhas
print(f"📂 Lendo planilhas em: {pasta_planilhas}")
arquivos = [f for f in os.listdir(pasta_planilhas) if f.lower().endswith(".xlsx")]

for nome in arquivos:
    caminho = os.path.join(pasta_planilhas, nome)
    try:
        df = pd.read_excel(caminho, header=None, engine="openpyxl")

        codigo_agente = int(df.iloc[1, 0])
        nome_empresa_b2 = str(df.iloc[1, 1]).strip()

        dados = mapa_empresa.get(codigo_agente)
        if not dados:
            print(f"⚠️ Código agente {codigo_agente} não encontrado na planilha mestre. ({nome})")
            continue

        id_empresa = dados["ID_EMPRESA"]
        dsc_empresa = dados["DSC_EMPRESA"]

        # Buscar ou criar TB_ARQUIVO_ONS
        cursor.execute("""
            SELECT id_arquivo_ons FROM tb_arquivo_ons 
            WHERE id_empresa = :id_empresa AND mes_referencia = :mes_ref
        """, [id_empresa, MES_REFERENCIA])
        row = cursor.fetchone()
        if row:
            id_arquivo_ons = row[0]
        else:
            cursor.execute("SELECT sq_arquivo_ons.NEXTVAL FROM dual")
            id_arquivo_ons = cursor.fetchone()[0]
            cursor.execute("""
                INSERT INTO tb_arquivo_ons (
                    id_arquivo_ons, numero_arquivo, tipo_arquivo,
                    id_empresa, adceust_must_superacao, adceust_must_desconto,
                    adceust_must_temporario, total_parcela_variavel,
                    total_rede_basica, pis_cofins, total_pagamentos,
                    mes_referencia, eust_must_permanente, piu_geracao,
                    dat_1_parcela, dat_2_parcela, dat_3_parcela, arquivo
                ) VALUES (
                    :id, :num_arq, 1, :id_emp, 0, 0, 0, 0,
                    0, 0, 0, :mes, 0, 0,
                    :d1, :d2, :d3, NULL
                )
            """, {
                "id": id_arquivo_ons,
                "num_arq": nome[:20],
                "id_emp": id_empresa,
                "mes": MES_REFERENCIA,
                "d1": DAT_1_PARCELA,
                "d2": DAT_2_PARCELA,
                "d3": DAT_3_PARCELA
            })

        # Localizar início da seção "transmissoras"
        linha_inicio = None
        for i, val in enumerate(df.iloc[:, 1]):
            if isinstance(val, str) and "transmissoras" in val.lower():
                linha_inicio = i + 1
                break
        if linha_inicio is None:
            print(f"⚠️ Palavra 'transmissoras' não encontrada em {nome}")
            continue

        # Processar todas as linhas úteis
        for _, row in df.iloc[linha_inicio:].iterrows():
            cnpj = row[2]
            valor = row[7]

            if pd.isna(cnpj) or pd.isna(valor):
                continue

            cnpj_limpo = str(cnpj).replace(".", "").replace("/", "").replace("-", "").strip()

            # Verifica se já existe o CNPJ
            cursor.execute("""
                SELECT id_arquivo_ons_det, vlr_total FROM tb_arquivo_ons_det
                WHERE id_arquivo_ons = :id AND cnpj_transmissora = :cnpj
            """, [id_arquivo_ons, cnpj_limpo])
            row_existente = cursor.fetchone()

            if row_existente:
                id_det, valor_atual = row_existente
                novo_valor = valor_atual + float(valor)
                cursor.execute("""
                    UPDATE tb_arquivo_ons_det
                    SET vlr_total = :valor
                    WHERE id_arquivo_ons_det = :id
                """, {"valor": novo_valor, "id": id_det})
            else:
                cursor.execute("SELECT sq_arquivo_ons_det.NEXTVAL FROM dual")
                id_novo = cursor.fetchone()[0]
                cursor.execute("""
                    INSERT INTO tb_arquivo_ons_det (
                        id_arquivo_ons_det, nome_trasmissora, cnpj_transmissora,
                        perc_red_basica, vlr_rede_basica, parcerla_i,
                        parcela_ii, parcela_iii, id_arquivo_ons,
                        vlr_total, old_cnpj_transmissora
                    ) VALUES (
                        :id, :nome, :cnpj, NULL, NULL, NULL,
                        NULL, NULL, :id_ons, :vlr, :old
                    )
                """, {
                    "id": id_novo,
                    "nome": dsc_empresa[:255],
                    "cnpj": cnpj_limpo,
                    "id_ons": id_arquivo_ons,
                    "vlr": float(valor),
                    "old": cnpj_limpo
                })

        conn.commit()
        print(f"✅ Processado: {nome} ({codigo_agente} - {id_empresa})")

    except Exception as e:
        print(f"❌ Erro ao processar {nome}: {e}")
        conn.rollback()

cursor.close()
conn.close()
