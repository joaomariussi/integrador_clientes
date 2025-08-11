import pandas as pd
import requests
import mysql.connector
import re
import logging
from datetime import datetime
from typing import Optional, Dict, Any
from time import sleep
from pathlib import Path
import colorama
from colorama import Fore, Style
import os
from dotenv import load_dotenv

# === CONFIGURAÇÕES ===

# Carrega o arquivo .env
load_dotenv()

class Config:
    CAMINHO_ARQUIVO = os.getenv("CAMINHO_ARQUIVO")
    TOKEN_API = os.getenv("TOKEN_API")
    URL_API_BASE = os.getenv("URL_API_BASE")
    COD_EMP = os.getenv("COD_EMP")

    DB_CONFIG = {
        "host": os.getenv("DB_HOST"),
        "port": int(os.getenv("DB_PORT", 0)),
        "user": os.getenv("DB_USER"),
        "password": os.getenv("DB_PASSWORD"),
        "database": os.getenv("DB_DATABASE")
    }

    @classmethod
    def validar(cls):
        """Valida se todas as variáveis obrigatórias estão no .env"""
        variaveis_faltando = [
            var for var, valor in {
                "CAMINHO_ARQUIVO": cls.CAMINHO_ARQUIVO,
                "TOKEN_API": cls.TOKEN_API,
                "URL_API_BASE": cls.URL_API_BASE,
                "COD_EMP": cls.COD_EMP,
                "DB_HOST": cls.DB_CONFIG["host"],
                "DB_PORT": cls.DB_CONFIG["port"],
                "DB_USER": cls.DB_CONFIG["user"],
                "DB_PASSWORD": cls.DB_CONFIG["password"],
                "DB_DATABASE": cls.DB_CONFIG["database"]
            }.items() if not valor
        ]
        if variaveis_faltando:
            raise ValueError(
                f"As seguintes variáveis estão ausentes no arquivo .env: {', '.join(variaveis_faltando)}"
            )

# === CONFIGURAÇÃO DE LOGGING COM CORES ===
class ColoredFormatter(logging.Formatter):
    COLORS = {
        'DEBUG': Fore.CYAN,
        'INFO': Fore.GREEN,
        'WARNING': Fore.YELLOW,
        'ERROR': Fore.RED,
        'CRITICAL': Fore.MAGENTA
    }
    def format(self, record):
        log_color = self.COLORS.get(record.levelname, '')
        record.levelname = f"{log_color}{record.levelname}{Style.RESET_ALL}"
        record.msg = f"{log_color}{record.msg}{Style.RESET_ALL}"
        return super().format(record)

colorama.init(autoreset=True)
console_handler = logging.StreamHandler()
console_handler.setFormatter(ColoredFormatter('%(asctime)s - %(levelname)s - %(message)s'))
file_handler = logging.FileHandler('consulta_api.log', encoding='utf-8')
file_handler.setFormatter(logging.Formatter('%(asctime)s - %(levelname)s - %(message)s'))
logging.basicConfig(level=logging.INFO, handlers=[file_handler, console_handler])
logger = logging.getLogger(__name__)

# === EXCEÇÃO PERSONALIZADA ===
class EmailObrigatorioAusente(Exception):
    pass

# === FUNÇÕES AUXILIARES ===
def limpar_cpf(cpf: str) -> str:
    return re.sub(r'\D', '', cpf)

def limpar_telefone(telefone: str) -> str:
    return re.sub(r'\D', '', telefone)

def converter_data_nascimento(data_nascimento: str) -> Optional[str]:
    try:
        if not data_nascimento:
            return None
        return datetime.strptime(data_nascimento.strip(), '%d/%m/%Y').strftime('%Y-%m-%d')
    except ValueError as e:
        logger.warning(f"Erro ao converter data {data_nascimento}: {e}")
        return None

def verificar_arquivo_existe(caminho: str) -> bool:
    return Path(caminho).exists()

def salvar_documento_sem_email(doc: str):
    try:
        with open("sem_email.txt", "a", encoding="utf-8") as f:
            f.write(doc + "\n")
        logger.warning(f"Documento sem e-mail salvo: {doc}")
    except Exception as e:
        logger.error(f"Erro ao salvar documento sem e-mail: {e}")

# === CLASSE PRINCIPAL ===
class ConsultarAPI:
    def __init__(self, config: Config):
        self.config = config
        self.conn = None
        self.cursor = None

    def conectar_banco(self):
        self.conn = mysql.connector.connect(**self.config.DB_CONFIG)
        self.cursor = self.conn.cursor()
        logger.info("Conexão com o banco estabelecida")

    def desconectar_banco(self):
        if self.cursor: self.cursor.close()
        if self.conn: self.conn.close()
        logger.info("Conexão com o banco encerrada")

    def carregar_planilha(self) -> pd.DataFrame:
        if not verificar_arquivo_existe(self.config.CAMINHO_ARQUIVO):
            raise FileNotFoundError(f"Arquivo não encontrado: {self.config.CAMINHO_ARQUIVO}")
        df = pd.read_excel(self.config.CAMINHO_ARQUIVO)
        logger.info(f"Planilha carregada: {len(df)} registros encontrados")
        return df

    def consultar_api(self, cpf: Optional[str] = None, cnpj: Optional[str] = None) -> Optional[Dict[str, Any]]:
        try:
            url = f"{self.config.URL_API_BASE}?codigo=0&cpf={cpf or ''}&cnpj={cnpj or ''}&codEmp={self.config.COD_EMP}"
            headers = {"token": self.config.TOKEN_API}
            logger.info(f"Consultando API: CPF={cpf} | CNPJ={cnpj}")
            response = requests.post(url, headers=headers, timeout=30)

            if response.status_code != 200:
                logger.warning(f"Resposta da API ({response.status_code}): {response.text}")
                return None

            try:
                return response.json()
            except ValueError:
                logger.error("Resposta da API não é um JSON válido")
                return None

        except requests.exceptions.RequestException as e:
            logger.error(f"Erro na consulta API: {e}")
            return None

    def preparar_dados_pf(self, dados_api: Dict[str, Any]) -> Dict[str, Any]:
        email = dados_api.get("mail", "").strip()
        if not email: raise EmailObrigatorioAusente()
        return {
            "name": dados_api.get("nome", "").strip(),
            "email": email,
            "cpf": limpar_cpf(dados_api.get("cpf", "")),
            "birth_date": converter_data_nascimento(dados_api.get("nascimento", "")),
            "phone": limpar_telefone(dados_api.get("fone1", "")),
            "cellphone": limpar_telefone(dados_api.get("fone1", "")),
            "status": 1,
            "sync": 0
        }

    def preparar_dados_pj(self, dados_api: Dict[str, Any]) -> Dict[str, Any]:
        email = dados_api.get("mail", "").strip()
        if not email: raise EmailObrigatorioAusente()
        return {
            "corporate_name": dados_api.get("razao", "").strip(),
            "fantasy_name": dados_api.get("nome", "").strip(),
            "email": email,
            "cnpj": limpar_cpf(dados_api.get("cnpj", "")),
            "phone": limpar_telefone(dados_api.get("fone1", "")),
            "cellphone": limpar_telefone(dados_api.get("fone2", "")),
            "extra_1": dados_api.get("info", "").strip(),
            "status": 1,
            "sync": 0
        }

    def inserir_pf_banco(self, dados: Dict[str, Any]):
        sql = """INSERT INTO pr_pf_customers (name, email, cpf, birth_date, phone, cellphone, status, sync)
                 VALUES (%(name)s, %(email)s, %(cpf)s, %(birth_date)s, %(phone)s, %(cellphone)s, %(status)s, %(sync)s)"""
        self.cursor.execute(sql, dados)
        self.conn.commit()
        logger.info("Cliente PF inserido")

    def inserir_pj_banco(self, dados: Dict[str, Any]):
        sql = """INSERT INTO pr_pj_customers (corporate_name, fantasy_name, email, cnpj,
                 phone, cellphone, extra_1, status, sync)
                 VALUES (%(corporate_name)s, %(fantasy_name)s, %(email)s, %(cnpj)s,
                         %(phone)s, %(cellphone)s, %(extra_1)s, %(status)s, %(sync)s)"""
        self.cursor.execute(sql, dados)
        self.conn.commit()
        logger.info("Cliente PJ inserido")

# === EXECUÇÃO ===
def main():
    try:
        Config.validar()
        config = Config()
        api = ConsultarAPI(config)
        df = api.carregar_planilha()
        docs = df['CNPJ/ CPF'].dropna().astype(str).str.strip().unique()
        api.conectar_banco()

        for i, doc in enumerate(docs, 1):
            try:
                is_cnpj = bool(re.match(r'\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}', doc))
                is_cpf = bool(re.match(r'\d{3}\.\d{3}\.\d{3}-\d{2}', doc))

                if not is_cnpj and not is_cpf:
                    logger.warning(f"[{i}] Documento inválido ignorado: {doc}")
                    continue

                doc_clean = limpar_cpf(doc)
                if is_cnpj:
                    api.cursor.execute("SELECT 1 FROM pr_pj_customers WHERE cnpj = %s", (doc_clean,))
                    if api.cursor.fetchone():
                        logger.info(f"[{i}] CNPJ já inserido: {doc}")
                        continue
                    dados = api.consultar_api(cnpj=doc)
                    if not dados:
                        logger.warning(f"[{i}] CNPJ não encontrado: {doc}")
                        continue
                    try:
                        pj = api.preparar_dados_pj(dados)
                        api.inserir_pj_banco(pj)
                    except EmailObrigatorioAusente:
                        salvar_documento_sem_email(doc)
                        continue

                if is_cpf:
                    api.cursor.execute("SELECT 1 FROM pr_pf_customers WHERE cpf = %s", (doc_clean,))
                    if api.cursor.fetchone():
                        logger.info(f"[{i}] CPF já inserido: {doc}")
                        continue
                    dados = api.consultar_api(cpf=doc)
                    if not dados:
                        logger.warning(f"[{i}] CPF não encontrado: {doc}")
                        continue
                    try:
                        pf = api.preparar_dados_pf(dados)
                        api.inserir_pf_banco(pf)
                    except EmailObrigatorioAusente:
                        salvar_documento_sem_email(doc)
                        continue

                sleep(0.2)

            except Exception as e:
                logger.error(f"[{i}] Falha ao processar {doc}: {e}")

        api.desconectar_banco()
        logger.info("✅ Processamento concluído")

    except Exception as e:
        logger.critical(f"Erro crítico: {e}")

if __name__ == "__main__":
    main()