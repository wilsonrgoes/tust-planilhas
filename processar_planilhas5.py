import os
import sys
import pandas as pd
from decimal import Decimal, ROUND_HALF_UP
from dotenv import dotenv_values
import oracledb

# Inicializar Oracle em modo thick (requer o Instant Client instalado)
oracledb.init_oracle_client(lib_dir=r"C:\instantclient_23_7")

# Configurações fixas
MES_REFERENCIA = 62025
DAT_1_PARCELA = "15/07/2025"
DAT_2_PARCELA = "25/07/2025"
DAT_3_PARCELA = "05/08/2025"

# Escolha da empresa
empresa = input("Qual empresa deseja processar? [essentia / voltalia]: ").strip().lower()
if empresa not in ["essentia", "voltalia"]:
    print("Empresa inválida.")
    sys.exit(1)

# Caminhos
master_path = f"{empresa}.xlsx"
pasta_planilhas = f"{empresa}_homol"
env_path = f".env.{empresa}"

# Verificações
if not os.path.exists(master_path):
    print(f"❌ Planilha raiz '{master_path}' não encontrada.")
    sys.exit(1)

if not os.path.exists(pasta_planilhas):
    print(f"❌ Pasta '{pasta_planilhas}' não encontrada.")
    sys.exit(1)

if not os.path.exists(env_path):
    print(f"❌ Arquivo de ambiente '{env_path}' não encontrado.")
    sys.exit(1)

# Carregar variáveis de ambiente
config = dotenv_values(env_path)
DB_USER = config.get("DB_USER")
DB_PASSWORD = config.get("DB_PASSWORD")
DB_DSN = config.get("DB_DSN")

if not all([DB_USER, DB_PASSWORD, DB_DSN]):
    print("❌ Variáveis de ambiente incompletas.")
    sys.exit(1)

# Conectar ao Oracle
conn = oracledb.connect(user=DB_USER, password=DB_PASSWORD, dsn=DB_DSN)
cursor = conn.cursor()

# Carregar planilha mestre
df_master = pd.read_excel(master_path, engine="openpyxl")
df_master = df_master[["CODIGO_AGENTE", "DSC_EMPRESA", "ID_EMPRESA"]].dropna()
df_master["CODIGO_AGENTE"] = df_master["CODIGO_AGENTE"].astype(int)
df_master["ID_EMPRESA"] = df_master["ID_EMPRESA"].astype(int)
mapa_id_empresa = df_master.set_index("CODIGO_AGENTE").to_dict(orient="index")

# Processar cada planilha
arquivos = [f for f in os.listdir(pasta_planilhas) if f.lower().endswith(".xlsx")]
for nome in arquivos:
    caminho = os.path.join(pasta_planilhas, nome)
    try:
        df = pd.read_excel(caminho, header=None, engine="openpyxl")
        codigo_agente = int(df.iloc[1, 0])
        transmissora = str(df.iloc[1, 1]).strip()

        dados_empresa = mapa_id_empresa.get(codigo_agente)
        if not dados_empresa:
            print(f"⚠️  Código agente {codigo_agente} não encontrado na planilha mestre.")
            continue

        id_empresa = dados_empresa["ID_EMPRESA"]
        dsc_empresa = dados_empresa["DSC_EMPRESA"]

        # Verifica/inserir em tb_arquivo_ons
        cursor.execute("""
            SELECT id_arquivo_ons FROM tb_arquivo_ons
            WHERE id_empresa = :id_empresa AND mes_referencia = :mes
        """, {"id_empresa": id_empresa, "mes": MES_REFERENCIA})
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
                    :id, :num, :tipo, :emp, 0, 0, 0, 0, 0, 0, 0,
                    :mes, 0, 0, TO_DATE(:d1, 'DD/MM/YYYY'),
                    TO_DATE(:d2, 'DD/MM/YYYY'), TO_DATE(:d3, 'DD/MM/YYYY'), EMPTY_CLOB()
                )
            """, {
                "id": id_arquivo_ons,
                "num": nome[:20],
                "tipo": 1,
                "emp": id_empresa,
                "mes": MES_REFERENCIA,
                "d1": DAT_1_PARCELA,
                "d2": DAT_2_PARCELA,
                "d3": DAT_3_PARCELA,
            })
            print(f"✅ Inserido tb_arquivo_ons para empresa {id_empresa} ({dsc_empresa})")

        # Encontrar linha de início dos dados
        linha_inicio = None
        for i, val in enumerate(df.iloc[:, 1]):
            if isinstance(val, str) and "transmissoras" in val.lower():
                linha_inicio = i + 1
                break

        if linha_inicio is None:
            print(f"⚠️  Palavra 'transmissoras' não encontrada em {nome}")
            continue

        # Processar todas as linhas com CNPJ e valor
        for _, row in df.iloc[linha_inicio:].iterrows():
            cnpj = row[2] if pd.notna(row[2]) else None
            valor = row[7] if pd.notna(row[7]) else None
            if not cnpj or not valor:
                continue

            cnpj = str(cnpj).replace(".", "").replace("/", "").replace("-", "").strip()
            valor = Decimal(valor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)

            # Verifica se já existe detalhe
            cursor.execute("""
                SELECT id_arquivo_ons_det, vlr_total FROM tb_arquivo_ons_det
                WHERE id_arquivo_ons = :id AND cnpj_transmissora = :cnpj
            """, {"id": id_arquivo_ons, "cnpj": cnpj})
            existing = cursor.fetchone()

            if existing:
                novo_total = (Decimal(existing[1]) + valor).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
                cursor.execute("""
                    UPDATE tb_arquivo_ons_det
                    SET vlr_total = :vlr
                    WHERE id_arquivo_ons_det = :id
                """, {"vlr": novo_total, "id": existing[0]})
            else:
                cursor.execute("SELECT sq_arquivo_ons_det.NEXTVAL FROM dual")
                id_arquivo_ons_det = cursor.fetchone()[0]
                cursor.execute("""
                    INSERT INTO tb_arquivo_ons_det (
                        id_arquivo_ons_det, nome_trasmissora, cnpj_transmissora,
                        id_arquivo_ons, vlr_total
                    ) VALUES (
                        :id_det, :nome, :cnpj, :id_ons, :valor
                    )
                """, {
                    "id_det": id_arquivo_ons_det,
                    "nome": transmissora[:255],
                    "cnpj": cnpj,
                    "id_ons": id_arquivo_ons,
                    "valor": valor
                })

        conn.commit()
        print(f"📥 Processado: {nome} → empresa {id_empresa} ({dsc_empresa})")

    except Exception as e:
        print(f"❌ Erro ao processar {nome}: {e}")

cursor.close()
conn.close()
print("🏁 Finalizado.")
