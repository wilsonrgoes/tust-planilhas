import os
import sys
import pandas as pd
from dotenv import load_dotenv
import oracledb
oracledb.init_oracle_client(lib_dir=r"C:\instantclient_23_7")
from datetime import datetime

# Carregar variáveis de ambiente
load_dotenv()
DB_USER = os.getenv("DB_USER")
DB_PASSWORD = os.getenv("DB_PASSWORD")
DB_DSN = os.getenv("DB_DSN")

# Parâmetros fixos
MES_REFERENCIA = 62025
DAT_1 = datetime.strptime("15/07/2025", "%d/%m/%Y")
DAT_2 = datetime.strptime("25/07/2025", "%d/%m/%Y")
DAT_3 = datetime.strptime("05/08/2025", "%d/%m/%Y")

# Entrada
empresa = input("Qual empresa deseja processar? [essentia / voltalia]: ").strip().lower()
if empresa not in ["essentia", "voltalia"]:
    print("Empresa inválida.")
    sys.exit(1)

master_path = f"{empresa}.xlsx"
pasta_planilhas = f"{empresa}_homol"

# Verificações
if not os.path.exists(master_path):
    print(f"❌ Planilha raiz '{master_path}' não encontrada.")
    sys.exit(1)

if not os.path.exists(pasta_planilhas):
    print(f"❌ Pasta '{pasta_planilhas}' não encontrada.")
    sys.exit(1)

# Conectar Oracle
conn = oracledb.connect(user=DB_USER, password=DB_PASSWORD, dsn=DB_DSN)
cursor = conn.cursor()

# Carregar planilha mestre
print(f"📄 Carregando planilha raiz: {master_path}")
df_master = pd.read_excel(master_path, engine="openpyxl")
df_master = df_master[["CODIGO_AGENTE", "DSC_EMPRESA", "ID_EMPRESA"]].dropna()
df_master["CODIGO_AGENTE"] = df_master["CODIGO_AGENTE"].astype(int)
df_master["ID_EMPRESA"] = df_master["ID_EMPRESA"].astype(int)

# Mapeamento {codigo_agente: (id_empresa, dsc_empresa)}
mapa = df_master.set_index("CODIGO_AGENTE")[["ID_EMPRESA", "DSC_EMPRESA"]].to_dict("index")

# Processar cada planilha
print(f"📂 Lendo planilhas em: {pasta_planilhas}")
arquivos = [f for f in os.listdir(pasta_planilhas) if f.lower().endswith(".xlsx")]

for nome in arquivos:
    try:
        df = pd.read_excel(os.path.join(pasta_planilhas, nome), header=None, engine="openpyxl")
        codigo_agente = int(df.iloc[1, 0])
        nome_empresa_b2 = str(df.iloc[1, 1]).strip()

        dados = mapa.get(codigo_agente, {"ID_EMPRESA": None, "DSC_EMPRESA": "DESCONHECIDA"})
        id_empresa = dados["ID_EMPRESA"]
        dsc_empresa = dados["DSC_EMPRESA"]

        if id_empresa is None:
            print(f"⚠️ Código agente {codigo_agente} não encontrado na planilha mestre.")
            continue

        # Verificar ou criar entrada em tb_arquivo_ons
        cursor.execute("""
            SELECT id_arquivo_ons FROM tb_arquivo_ons
            WHERE id_empresa = :id_empresa AND mes_referencia = :mes
        """, [id_empresa, MES_REFERENCIA])
        row = cursor.fetchone()

        if row:
            id_arquivo_ons = row[0]
        else:
            cursor.execute("SELECT sq_arquivo_ons.NEXTVAL FROM dual")
            id_arquivo_ons = cursor.fetchone()[0]
            cursor.execute("""
                INSERT INTO tb_arquivo_ons (
                    id_arquivo_ons, numero_arquivo, tipo_arquivo, id_empresa,
                    adceust_must_superacao, adceust_must_desconto, adceust_must_temporario,
                    total_parcela_variavel, total_rede_basica, pis_cofins, total_pagamentos,
                    mes_referencia, eust_must_permanente, piu_geracao,
                    dat_1_parcela, dat_2_parcela, dat_3_parcela, arquivo
                ) VALUES (
                    :id, :nome, 1, :empresa,
                    0, 0, 0,
                    0, 0, 0, 0,
                    :mes, 0, 0,
                    :d1, :d2, :d3, NULL
                )
            """, {
                "id": id_arquivo_ons,
                "nome": nome,
                "empresa": id_empresa,
                "mes": MES_REFERENCIA,
                "d1": DAT_1,
                "d2": DAT_2,
                "d3": DAT_3
            })

        # Buscar linha de "transmissoras"
        linha_inicio = None
        for i, val in enumerate(df.iloc[:, 1]):
            if isinstance(val, str) and "transmissoras" in val.lower():
                linha_inicio = i + 1
                break
        if linha_inicio is None:
            print(f"⚠️ Palavra 'transmissoras' não encontrada em {nome}")
            continue

        # Processar até 3 linhas com dados
        count = 0
        for _, row in df.iloc[linha_inicio:].iterrows():
            if count >= 3:
                break
            cnpj = row[2]
            valor = row[7]
            if pd.isna(cnpj) or pd.isna(valor):
                continue

            cnpj_limp = str(cnpj).replace(".", "").replace("-", "").replace("/", "").strip()
            valor = float(valor)

            cursor.execute("""
                SELECT id_arquivo_ons_det FROM tb_arquivo_ons_det
                WHERE id_arquivo_ons = :id AND cnpj_transmissora = :cnpj
            """, [id_arquivo_ons, cnpj_limp])
            found = cursor.fetchone()

            if found:
                cursor.execute("""
                    UPDATE tb_arquivo_ons_det
                    SET vlr_total = vlr_total + :valor
                    WHERE id_arquivo_ons = :id AND cnpj_transmissora = :cnpj
                """, [valor, id_arquivo_ons, cnpj_limp])
            else:
                cursor.execute("SELECT sq_arquivo_ons_det.NEXTVAL FROM dual")
                id_arquivo_ons_det = cursor.fetchone()[0]
                cursor.execute("""
                    INSERT INTO tb_arquivo_ons_det (
                        id_arquivo_ons_det, nome_trasmissora, cnpj_transmissora,
                        perc_red_basica, vlr_rede_basica, parcerla_i, parcela_ii, parcela_iii,
                        id_arquivo_ons, vlr_total, old_cnpj_transmissora
                    ) VALUES (
                        :id, :nome, :cnpj, 0, 0, 0, 0, 0,
                        :id_arq, :valor, :cnpj
                    )
                """, {
                    "id": id_arquivo_ons_det,
                    "nome": nome_empresa_b2,
                    "cnpj": cnpj_limp,
                    "id_arq": id_arquivo_ons,
                    "valor": valor
                })
            count += 1

        conn.commit()

    except Exception as e:
        print(f"❌ Erro ao processar {nome}: {e}")

cursor.close()
conn.close()
