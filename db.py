import cx_Oracle
import os
from dotenv import load_dotenv

def conectar(empresa):
    env_path = f".env.{empresa}"
    if not os.path.exists(env_path):
        raise FileNotFoundError(f"Arquivo {env_path} não encontrado.")
    load_dotenv(env_path)

    user = os.getenv("DB_USER")
    password = os.getenv("DB_PASSWORD")
    dsn = os.getenv("DB_DSN")

    if not all([user, password, dsn]):
        raise ValueError("Credenciais incompletas no .env")

    conn = cx_Oracle.connect(user=user, password=password, dsn=dsn)
    return conn
