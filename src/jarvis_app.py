# ==============================================================================
# 🖥️ CENTRAL EAD - SISTEMA CORPORATIVO INTEGRADO (UNIP EAD)
# VERSÃO COMPLETA ESTÁVEL: COM LOGIN, AUDITORIA, PAINEL ADMIN E TODAS AS ABAS
# ==============================================================================

from openpyxl import load_workbook
from pathlib import Path
import os
import sys
import re
import time
import gc
import uuid
import io
import json
import socket
import zipfile
import hashlib
import sqlite3
import shutil
import msvcrt
import subprocess
import threading
import queue
import secrets
import urllib.request
import urllib.error
import unicodedata
from datetime import datetime, timedelta, time as dt_time
from typing import Tuple, Optional, List, Dict, Any
from dataclasses import dataclass
from logging.handlers import TimedRotatingFileHandler
import logging

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext, simpledialog

from PIL import Image, ImageTk, ImageOps, ImageEnhance
try:
    import fitz  # PyMuPDF
except ImportError:
    fitz = None
try:
    import pytesseract
except ImportError:
    pytesseract = None
import pandas as pd
try:
    import win32print
    import win32com.client
    import pythoncom
except ImportError:
    win32print = None
    win32com = None
    pythoncom = None

# Dependências Lyceum
from selenium.webdriver.chrome.webdriver import WebDriver as ChromeWebDriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.common.exceptions import (
    TimeoutException,
    StaleElementReferenceException
)
from selenium.webdriver.chrome.service import Service
from webdriver_manager.chrome import ChromeDriverManager

try:
    import protheus_restituicoes_modulo as PROTHEUS_REST_MODULO
except ImportError:
    PROTHEUS_REST_MODULO = None

try:
    import jarvis_hud as JARVIS_HUD
except ImportError:
    JARVIS_HUD = None

try:
    import jarvis_modulos_futuro as JARVIS_MODS
except ImportError:
    JARVIS_MODS = None

# ==============================================================================
# 1. CONFIGURAÇÕES E PARÂMETROS GLOBAIS
# ==============================================================================


class AppConfig:
    NOME_SISTEMA = "🤖 J.A.R.V.I.S. UNIP | Sistema Interno"
    CRIADOR = "João Pedro Barbosa"
    EMAIL_OBRIGATORIO = "financeiro.ead@exemplo.edu.br"

    HORARIO_INICIO = dt_time(7, 30, 0)
    HORARIO_FIM = dt_time(18, 0, 0)

    CNPJ_TOMADOR_FILTRO = "11222333000181"
    INTERVALO_MONITORAMENTO = 15
    MAX_TENTATIVAS_IMPRESSAO = 3
    INTERVALO_ENTRE_IMPRESSOES = 3
    TEMPO_ESPERA_IMPRESSORA = 8
    TEMPO_ESPERA_RECUPERACAO_ERRO = 40

    DEMO_MODE = os.environ.get("JARVIS_DEMO_MODE", "1").strip().lower() not in ("0", "false", "no")
    USER_PROFILE = os.environ.get("USERPROFILE", r"C:\Users\Default")
    LOCALAPPDATA = os.environ.get(
        "LOCALAPPDATA", os.path.join(USER_PROFILE, "AppData", "Local"))
    DEMO_DATA_HOME = os.path.join(LOCALAPPDATA, "JarvisUNIP_Demo")
    PROGRAM_FILES = os.environ.get("ProgramFiles", r"C:\Program Files")
    CONFIG_JSON_PATH = os.path.join(DEMO_DATA_HOME, "config_demo.json")

    IP_REDE_OFICIAL = r".\mock_data"
    PASTA_DOWNLOADS_PADRAO = os.path.join(DEMO_DATA_HOME, "Notas_Demo")
    PASTA_REJEITADOS_PADRAO = r".\mock_data\WARNING"
    PASTA_DADOS_GERAIS_PADRAO = os.path.join(
        PASTA_REJEITADOS_PADRAO, "Dados_Gerais_App")
    PLANILHA_PADRAO = r".\mock_data\sample_cnpj_polos.xlsx"

    SUMATRA_PADRAO = os.path.join(LOCALAPPDATA, "SumatraPDF", "SumatraPDF.exe")
    TESSERACT_PADRAO = os.path.join(
        PROGRAM_FILES, "Tesseract-OCR", "tesseract.exe")

    PLANILHA_LYCEUM_PADRAO = r".\mock_data\sample_lyceum_ra.xlsx"
    URL_LYCEUM = "https://portal.exemplo.edu.br/secretaria/consulta-aluno"
    INDICE_COLUNA_POLO_LYCEUM = 6
    SALVAR_A_CADA_LYCEUM = 25

    PLANILHA_RESTITUICOES_PADRAO = r".\mock_data\sample_restituicoes.xlsx"
    ABA_RESTITUICOES = "Dados"
    PASTA_CONCILIACAO_PIX_PADRAO = r".\mock_data"
    PASTA_REPASSE_SEPI_PADRAO = r".\mock_data"
    PLANILHA_REPASSE_ANUAL_PADRAO = r".\mock_data\sample_repasse.xlsx"
    PLANILHA_REPASSE_PRECEPTORES_PADRAO = r".\mock_data\sample_repasse.xlsx"
    PASTA_EXPORTACAO_PADRAO = r".\mock_data\Relatorios_Exportados"
    RAIZ_ESCRITA_PERMITIDA = r".\mock_data"
    CACHE_REDES_IA_PATH = r".\mock_data\cache\jarvis_cache_redes.json"
    DOMINIOS_NF_ALLOWLIST = (
        "exemplo.edu.br", "mail.exemplo.edu.br",
        "gov.br", "nfe.prefeitura.sp.gov.br", "notacarioca.rio.gov.br",
        "nfse.gov.br", "ginfes.com.br", "issnetonline.com.br", "betha.com.br",
        "webiss.com.br", "gissonline.com.br", "el.com.br", "nfs-e.net",
        "e-nfs.com.br", "sigiss.com.br", "tributosmunicipais.com.br",
    )
    CNPJS_FORNECEDOR_NAO_POLO = {"99888777000166"}
    PASTAS_HUB_FINANCEIRO = [
        ("Repasse EAD", "Repasse Repasse Demo (Raiz)", r".\mock_data", "READ-ONLY"),
        ("Repasse EAD", "Repasse 2026 (Mensais e SIAP)", r".\mock_data\REPASSE_2026", "READ-ONLY"),
        ("Repasse EAD", "Repasse 2025 (Histórico)", r".\mock_data\REPASSE_2025", "READ-ONLY"),
        ("Repasse EAD", "Borderôs Bancários (TXT)", r".\mock_data\BORDERO_BANCARIO", "READ-ONLY"),
        ("Repasse EAD", "Penhoras — Depto. Jurídico", r".\mock_data\JURIDICO", "READ-ONLY"),
        ("Restituição", "Restituição Aluno — Borderô 2026", r".\mock_data\Bordero", "READ-ONLY"),
        ("Restituição", "Restituição Aluno — Pendências", r".\mock_data\Pendencias", "READ-ONLY"),
        ("Cartão EAD", "Pesquisa RA & Saída Cartão UNIP", r".\mock_data", "READ-ONLY"),
        ("PIX / Fechamento", "Conciliação PIX (STEC/STRAD)", r".\mock_data", "READ-ONLY"),
        ("Cadastro / Polos", "Planilhas Mestre (sample_cnpj_polos)", r".\mock_data", "APP"),
        ("Auditoria NFs", "WARNING & Dados Gerais do App", r".\mock_data\WARNING", "APP"),
        ("Financeiro MOCK:", "Preceptores / Serasa / Voucher", r".\mock_data", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Conciliação (Entidades/Coligadas Exemplo)", r".\mock_data\fechamento\Conciliacao", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Cartões (Entidades/Coligadas Exemplo)", r".\mock_data\fechamento\Cartoes", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Graduação Presencial Exemplo 2026", r"./mock_data/fechamento/Graduação Presencial Exemplo\2026", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Financeiro (Preceptores e Restituição Polo)", r".\mock_data\fechamento\Financeiro", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Pós-Graduação & Relatórios Fechamento", r".\mock_data\fechamento\Pos", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "FIES (Caixa 245-3 / 508-3)", r".\mock_data\fechamento\FIES", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Microsiga / Extratos (Equipe Microsiga)", r".\mock_data\fechamento\Microsiga", "READ-ONLY"),
        ("Fechamento MOCK_FECH:", "Auttar Códigos (Equipe Auttar)", r".\mock_data\fechamento\Auttar", "READ-ONLY"),
    ]

    MAX_TENTATIVAS_LOGIN = 5
    TEMPO_BLOQUEIO_MINUTOS = 15
    VALIDADE_SESSAO_HORAS = 8

    CNPJS_ASSOCIACOES = [
        "10000001000101", "10000002000102", "10000003000103", "10000004000104",
        "10000005000105", "10000006000106", "10000007000107", "10000008000108",
        "10000009000109", "10000010000110", "10000011000111"
    ]

    @classmethod
    def obter_raiz_aplicativo(cls) -> str:
        """Resolve a raiz do projeto portfólio / mock_data tanto em .py quanto congelado (PyInstaller)."""
        candidatos = []
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            candidatos.append(meipass)
        if getattr(sys, "frozen", False):
            exe_dir = os.path.dirname(os.path.abspath(sys.executable))
            candidatos.extend([exe_dir, os.path.dirname(exe_dir)])
        else:
            src_dir = os.path.dirname(os.path.abspath(__file__))
            candidatos.extend([os.path.dirname(src_dir), src_dir])
        for cand in candidatos:
            if cand and os.path.isdir(os.path.join(cand, "mock_data")):
                os.environ["JARVIS_MOCK_DIR"] = os.path.join(cand, "mock_data")
                return cand
        return os.getcwd()

    @classmethod
    def resolver_recurso_asset(cls, nome_arquivo: str) -> str:
        """Localiza assets (logo/ícone) em sys._MEIPASS, diretório do script/executável ou raiz do aplicativo."""
        cands = []
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            cands.append(os.path.join(meipass, "assets", nome_arquivo))
            cands.append(os.path.join(meipass, nome_arquivo))
        if getattr(sys, "frozen", False):
            exe_dir = os.path.dirname(os.path.abspath(sys.executable))
            cands.append(os.path.join(exe_dir, "assets", nome_arquivo))
            cands.append(os.path.join(os.path.dirname(exe_dir), "assets", nome_arquivo))
        else:
            src_dir = os.path.dirname(os.path.abspath(__file__))
            cands.append(os.path.join(src_dir, "assets", nome_arquivo))
            cands.append(os.path.join(os.path.dirname(src_dir), "assets", nome_arquivo))
        raiz = cls.obter_raiz_aplicativo()
        cands.append(os.path.join(raiz, "assets", nome_arquivo))
        for c in cands:
            if c and os.path.isfile(c):
                return c
        return os.path.join(raiz, "assets", nome_arquivo)

    @classmethod
    def aplicar_icone_janela(cls, janela) -> None:
        """Aplica jarvis_unip.ico (e fallback PNG via iconphoto) na janela Tkinter."""
        try:
            ico = cls.resolver_recurso_asset("jarvis_unip.ico")
            if os.path.isfile(ico):
                janela.iconbitmap(default=ico)
        except Exception:
            pass
        try:
            png = cls.resolver_recurso_asset("jarvis_unip_logo.png")
            if os.path.isfile(png):
                foto = ImageTk.PhotoImage(Image.open(png).resize((64, 64), Image.Resampling.LANCZOS))
                janela.iconphoto(True, foto)
                janela._jarvis_icon_ref = foto
        except Exception:
            pass

    @classmethod
    def carregar_preferencias(cls) -> Dict[str, str]:
        os.makedirs(cls.DEMO_DATA_HOME, exist_ok=True)
        os.makedirs(cls.PASTA_DOWNLOADS_PADRAO, exist_ok=True)
        raiz = cls.obter_raiz_aplicativo()
        mock_dir = os.path.join(raiz, "mock_data")
        pasta_warn_auto = os.path.join(mock_dir, "WARNING")
        pasta_db_demo = os.path.join(cls.DEMO_DATA_HOME, "Dados_Demo")
        os.makedirs(pasta_db_demo, exist_ok=True)
        cfg = {
            "pasta_downloads": cls.PASTA_DOWNLOADS_PADRAO,
            "pasta_rejeitados": pasta_warn_auto if os.path.isdir(pasta_warn_auto) else cls.PASTA_REJEITADOS_PADRAO,
            "pasta_dados_gerais": pasta_db_demo,
            "planilha_path": os.path.join(mock_dir, "sample_cnpj_polos.xlsx"),
            "planilha_lyceum_path": os.path.join(mock_dir, "sample_lyceum_ra.xlsx"),
            "planilha_restituicoes_path": os.path.join(mock_dir, "sample_restituicoes.xlsx"),
            "sumatra_path": cls.SUMATRA_PADRAO,
            "tesseract_path": cls.TESSERACT_PADRAO,
            "impressora": "",
            "tema_ui": "light",
            "som_mute": False
        }
        if os.path.exists(cls.CONFIG_JSON_PATH):
            try:
                with open(cls.CONFIG_JSON_PATH, "r", encoding="utf-8") as f:
                    lidos = json.load(f)
                cfg.update(lidos)
            except Exception:
                pass
        return cfg

    @classmethod
    def salvar_preferencias(cls, dados: Dict[str, str]):
        try:
            os.makedirs(os.path.dirname(cls.CONFIG_JSON_PATH), exist_ok=True)
            with open(cls.CONFIG_JSON_PATH, "w", encoding="utf-8") as f:
                json.dump(dados, f, indent=4, ensure_ascii=False)
        except Exception:
            pass


# ==============================================================================
# 2. LOGGING E CONTROLE DE INSTÂNCIA
# ==============================================================================
logger = logging.getLogger("CentralEAD")
logger.setLevel(logging.INFO)


def configurar_logging(pasta_base: str):
    os.makedirs(pasta_base, exist_ok=True)
    caminho_log = os.path.join(pasta_base, "central_ead_desktop.log")
    if not logger.handlers:
        handler = TimedRotatingFileHandler(
            caminho_log, when="midnight", interval=1, backupCount=60, encoding="utf-8")
        handler.setFormatter(logging.Formatter(
            "%(asctime)s [%(levelname)s] %(message)s"))
        logger.addHandler(handler)


class ProcessLock:
    _lock_handle = None

    @classmethod
    def adquirir(cls, pasta_base: str) -> bool:
        os.makedirs(pasta_base, exist_ok=True)
        caminho_lock = os.path.join(pasta_base, "central_ead.lock")
        try:
            cls._lock_handle = open(caminho_lock, 'a+')
            cls._lock_handle.seek(0)
            msvcrt.locking(cls._lock_handle.fileno(), msvcrt.LK_NBLCK, 1)
            cls._lock_handle.truncate(0)
            cls._lock_handle.write(str(os.getpid()))
            cls._lock_handle.flush()
            return True
        except (IOError, OSError):
            return False

    @classmethod
    def liberar(cls):
        if cls._lock_handle:
            try:
                cls._lock_handle.seek(0)
                msvcrt.locking(cls._lock_handle.fileno(), msvcrt.LK_UNLCK, 1)
                cls._lock_handle.close()
            except Exception:
                pass
            finally:
                cls._lock_handle = None

# ==============================================================================
# 3. CRIPTOGRAFIA E SEGURANÇA DE SENHAS (PBKDF2-HMAC-SHA256)
# ==============================================================================


class SecurityManager:
    @staticmethod
    def gerar_hash_senha(senha: str) -> str:
        salt = secrets.token_hex(16)
        kdf = hashlib.pbkdf2_hmac('sha256', senha.encode(
            'utf-8'), salt.encode('utf-8'), 50000)
        return f"pbkdf2_sha256$50000${salt}${kdf.hex()}"

    @staticmethod
    def verificar_senha(senha_fornecida: str, hash_armazenado: str) -> bool:
        try:
            partes = hash_armazenado.split('$')
            if len(partes) != 4 or partes[0] != "pbkdf2_sha256":
                return False
            iteracoes = int(partes[1])
            salt = partes[2]
            hash_esperado = partes[3]
            kdf = hashlib.pbkdf2_hmac('sha256', senha_fornecida.encode(
                'utf-8'), salt.encode('utf-8'), iteracoes)
            return secrets.compare_digest(kdf.hex(), hash_esperado)
        except Exception:
            return False

    @staticmethod
    def validar_complexidade_senha(senha: str) -> Tuple[bool, str]:
        if len(senha) < 8:
            return False, "A senha deve ter pelo menos 8 caracteres."
        if not re.search(r"[A-Z]", senha):
            return False, "A senha deve conter pelo menos uma letra maiúscula."
        if not re.search(r"[a-z]", senha):
            return False, "A senha deve conter pelo menos uma letra minúscula."
        if not re.search(r"[0-9]", senha):
            return False, "A senha deve conter pelo menos um número."
        return True, ""

    @staticmethod
    def obter_identificador_dispositivo() -> str:
        try:
            return socket.gethostname()
        except Exception:
            return "HOST-LOCAL"

# ==============================================================================
# 4. BANCO DE DADOS, MIGRATIONS E AUDITORIA (COM RLOCK ANTITRAVAMENTO)
# ==============================================================================


class DBManager:
    _lock = threading.RLock()
    _db_path = ""

    @classmethod
    def _conectar(cls) -> sqlite3.Connection:
        """Abre conexão SQLite resiliente para SMB com timeout e busy_timeout."""
        conn = sqlite3.connect(cls._db_path, timeout=25.0, check_same_thread=False)
        try:
            conn.execute("PRAGMA busy_timeout=15000")
        except sqlite3.Error:
            pass
        return conn

    @classmethod
    def _executar_com_retry(cls, fn, tentativas: int = 5):
        """Retenta operações em caso de SQLite locked/busy sobre rede SMB."""
        ultimo_erro = None
        for i in range(tentativas):
            try:
                with cls._lock:
                    return fn()
            except sqlite3.OperationalError as exc:
                ultimo_erro = exc
                msg = str(exc).lower()
                if "locked" in msg or "busy" in msg:
                    time.sleep(0.25 * (i + 1))
                    continue
                raise
        raise ultimo_erro

    @classmethod
    def inicializar(cls, pasta_dados: str):
        if isinstance(pasta_dados, str) and re.match(r"^[A-Za-z]:[^\\/]", pasta_dados):
            pasta_dados = pasta_dados[:2] + "\\" + pasta_dados[2:]
        pasta_oficial = os.path.join(
            AppConfig.obter_raiz_aplicativo(),
            "ENGENHARIA DE SOFTWARE – DADOS", "WARNING", "Dados_Gerais_App")
        if os.path.isdir(pasta_oficial) and os.path.isfile(os.path.join(pasta_oficial, "historico_processamento_central.db")):
            pasta_dados = pasta_oficial
        os.makedirs(pasta_dados, exist_ok=True)
        cls._db_path = os.path.join(
            pasta_dados, "historico_processamento_central.db")
        with cls._lock:
            with cls._conectar() as conn:
                try:
                    conn.execute("PRAGMA journal_mode=WAL")
                    conn.execute("PRAGMA synchronous=NORMAL")
                except sqlite3.Error as exc:
                    logger.warning("Aviso PRAGMA SQLite em SMB: %s", exc)

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS auditoria_nf (
                        hash_documento TEXT PRIMARY KEY,
                        email_id TEXT,
                        arquivo_nome TEXT,
                        numero_nf TEXT,
                        valor_nf TEXT,
                        cnpj_prestador TEXT,
                        caminho_fisico TEXT,
                        status_processamento TEXT, 
                        status_impressao TEXT,     
                        tentativas_impressao INTEGER DEFAULT 0,
                        motivo_rejeicao TEXT,
                        data_atualizacao TEXT
                    )
                """)
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_email ON auditoria_nf(email_id);")

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS users (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        full_name TEXT NOT NULL,
                        email TEXT UNIQUE NOT NULL,
                        functional_id TEXT UNIQUE NOT NULL,
                        department TEXT NOT NULL,
                        password_hash TEXT NOT NULL,
                        role TEXT NOT NULL DEFAULT 'USER',
                        status TEXT NOT NULL DEFAULT 'ACTIVE',
                        must_change_password INTEGER NOT NULL DEFAULT 0,
                        created_at TEXT NOT NULL,
                        updated_at TEXT NOT NULL,
                        last_login_at TEXT
                    )
                """)

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS audit_logs (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        user_id INTEGER,
                        functional_id TEXT,
                        user_name TEXT,
                        department TEXT,
                        action TEXT NOT NULL,
                        resource TEXT NOT NULL,
                        resource_id TEXT,
                        description TEXT,
                        metadata TEXT,
                        ip_address TEXT,
                        created_at TEXT NOT NULL
                    )
                """)
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_audit_created ON audit_logs(created_at);")
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_audit_action ON audit_logs(action);")

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS login_attempts (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        login_identifier TEXT NOT NULL,
                        success INTEGER NOT NULL,
                        ip_address TEXT,
                        created_at TEXT NOT NULL
                    )
                """)
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_login_ident ON login_attempts(login_identifier, created_at);")

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS documentos_assinatura (
                        id TEXT PRIMARY KEY,
                        titulo TEXT NOT NULL,
                        observacao TEXT,
                        arquivo_original TEXT NOT NULL,
                        arquivo_assinado TEXT,
                        solicitante_id INTEGER,
                        solicitante_nome TEXT NOT NULL,
                        solicitante_email TEXT,
                        status TEXT NOT NULL DEFAULT 'PENDENTE',
                        parecer TEXT,
                        aprovador_id INTEGER,
                        aprovador_nome TEXT,
                        criado_em TEXT NOT NULL,
                        atualizado_em TEXT NOT NULL,
                        assinado_em TEXT
                    )
                """)
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_docs_status ON documentos_assinatura(status, criado_em)")

                # Avisos de agenda/ausência: somente Criador e Gerente consultam os registros.
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS avisos_agenda (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        data_evento TEXT NOT NULL,
                        hora_evento TEXT NOT NULL DEFAULT '',
                        motivo TEXT NOT NULL DEFAULT '',
                        descricao TEXT NOT NULL DEFAULT '',
                        solicitante_id INTEGER,
                        solicitante_nome TEXT NOT NULL,
                        criado_em TEXT NOT NULL,
                        status TEXT NOT NULL DEFAULT 'PENDENTE',
                        parecer_gerencia TEXT,
                        analisado_por TEXT,
                        analisado_em TEXT
                    )
                """)
                # Migração segura para bancos criados por versões anteriores.
                colunas_agenda = {r[1] for r in conn.execute(
                    "PRAGMA table_info(avisos_agenda)").fetchall()}
                for nome_coluna, definicao in {
                    "hora_evento": "TEXT NOT NULL DEFAULT ''",
                    "motivo": "TEXT NOT NULL DEFAULT ''",
                    "status": "TEXT NOT NULL DEFAULT 'PENDENTE'",
                    "parecer_gerencia": "TEXT",
                    "analisado_por": "TEXT",
                    "analisado_em": "TEXT",
                }.items():
                    if nome_coluna not in colunas_agenda:
                        conn.execute(
                            f"ALTER TABLE avisos_agenda ADD COLUMN {nome_coluna} {definicao}")
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_agenda_data ON avisos_agenda(data_evento)")

                # Central persistente de notificações: destinatários individuais ou equipes de gestão.
                conn.execute("""
                    CREATE TABLE IF NOT EXISTS app_notifications (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        recipient_user_id INTEGER,
                        recipient_role TEXT,
                        titulo TEXT NOT NULL,
                        mensagem TEXT NOT NULL,
                        tipo TEXT NOT NULL DEFAULT 'INFO',
                        recurso TEXT NOT NULL DEFAULT '',
                        recurso_id TEXT NOT NULL DEFAULT '',
                        criado_em TEXT NOT NULL,
                        lida_em TEXT
                    )
                """)
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_notifications_user ON app_notifications(recipient_user_id, lida_em, criado_em)")
                conn.execute(
                    "CREATE INDEX IF NOT EXISTS idx_notifications_role ON app_notifications(recipient_role, lida_em, criado_em)")

                conn.execute("""CREATE TABLE IF NOT EXISTS solicitacoes_adm (
                    id INTEGER PRIMARY KEY AUTOINCREMENT, usuario_id INTEGER, usuario_nome TEXT NOT NULL,
                    setor TEXT NOT NULL DEFAULT '', titulo TEXT NOT NULL, mensagem TEXT NOT NULL,
                    anexo_path TEXT, anexo_nome TEXT, criado_em TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'ABERTA')""")
                # Migração compatível com bancos já existentes.
                colunas_req = {r[1] for r in conn.execute(
                    "PRAGMA table_info(solicitacoes_adm)").fetchall()}
                for nome_coluna, definicao in [("resposta_adm", "TEXT NOT NULL DEFAULT ''"),
                                               ("respondido_em", "TEXT"),
                                               ("lida_adm",
                                                "INTEGER NOT NULL DEFAULT 0"),
                                               ("lida_usuario", "INTEGER NOT NULL DEFAULT 1")]:
                    if nome_coluna not in colunas_req:
                        conn.execute(
                            f"ALTER TABLE solicitacoes_adm ADD COLUMN {nome_coluna} {definicao}")

                conn.execute("""
                    CREATE TABLE IF NOT EXISTS user_tab_permissions (
                        user_id INTEGER NOT NULL,
                        tab_key TEXT NOT NULL,
                        enabled INTEGER NOT NULL DEFAULT 1,
                        PRIMARY KEY (user_id, tab_key)
                    )
                """)
                cls._provisionar_admin_inicial(conn)

    @classmethod
    def _provisionar_admin_inicial(cls, conn: sqlite3.Connection):
        cur = conn.execute("SELECT id FROM users WHERE email = ? OR functional_id = ?",
                           ("criador@demo.local", "000001"))
        row = cur.fetchone()
        if not row:
            senha_env = os.environ.get("CENTRAL_EAD_ADMIN_PASSWORD", "").strip()
            hash_pw = SecurityManager.gerar_hash_senha(senha_env if senha_env else "Demo@2026")
            must_change = 0
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

            contas_demo = [
                ("João Pedro Barbosa", "criador@demo.local", "000001", "Financeiro / Automação (Demo)", hash_pw, "ADMIN"),
                ("Gestor Demo", "gerente@demo.local", "000002", "Gestão Financeira (Demo)", hash_pw, "MANAGER"),
                ("Operador Demo", "operador@demo.local", "000003", "Financeiro Repasse (Demo)", hash_pw, "USER"),
            ]
            for full_n, em, func_id, dep, h_pw, rl in contas_demo:
                conn.execute("""
                    INSERT OR IGNORE INTO users
                    (full_name, email, functional_id, department, password_hash, role, status, must_change_password, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, ?, 'ACTIVE', ?, ?, ?)
                """, (full_n, em, func_id, dep, h_pw, rl, must_change, agora, agora))
            conn.commit()

            cls.gravar_auditoria(None, "SISTEMA", "INITIAL_SETUP", "DEMO_ACCOUNTS", "000001",
                                 "Contas de demonstração RBAC (CRIADOR / GERENTE / USER) provisionadas.")
        else:
            conn.execute(
                "UPDATE users SET full_name = ?, role = 'ADMIN', status = 'ACTIVE' WHERE id = ?",
                ("João Pedro Barbosa", row[0]))
            conn.commit()

    @classmethod
    def criar_solicitacao_assinatura(cls, dados: dict) -> None:
        """Registra um documento na fila de assinatura."""
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.execute("""
                    INSERT INTO documentos_assinatura
                    (id, titulo, observacao, arquivo_original, arquivo_assinado,
                     solicitante_id, solicitante_nome, solicitante_email, status,
                     parecer, aprovador_id, aprovador_nome, criado_em, atualizado_em, assinado_em)
                    VALUES (?, ?, ?, ?, NULL, ?, ?, ?, 'PENDENTE', NULL, NULL, NULL, ?, ?, NULL)
                """, (dados["id"], dados["titulo"], dados.get("observacao", ""),
                      dados["arquivo_original"], dados.get("solicitante_id"),
                      dados.get("solicitante_nome", "Usuário"), dados.get(
                          "solicitante_email", ""),
                      agora, agora))
                conn.commit()

    @classmethod
    def listar_documentos_assinatura(cls, usuario: Optional[dict] = None, somente_proprios: bool = False) -> list:
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.row_factory = sqlite3.Row
                if somente_proprios:
                    if not usuario or usuario.get("id") is None:
                        return []
                    rows = conn.execute(
                        "SELECT * FROM documentos_assinatura WHERE solicitante_id = ? ORDER BY criado_em DESC",
                        (usuario.get("id"),)).fetchall()
                else:
                    rows = conn.execute(
                        "SELECT * FROM documentos_assinatura ORDER BY criado_em DESC").fetchall()
                return [dict(row) for row in rows]

    @classmethod
    def reenviar_documento_assinatura(cls, doc_id: str, arquivo_original: str, usuario: dict) -> None:
        """Substitui o PDF devolvido por uma versão corrigida e reabre a análise."""
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                cur = conn.execute("""
                    UPDATE documentos_assinatura
                    SET arquivo_original = ?, status = 'PENDENTE', atualizado_em = ?
                    WHERE id = ? AND solicitante_id = ? AND status = 'DEVOLVIDO'
                """, (arquivo_original, agora, doc_id, usuario.get("id")))
                if cur.rowcount == 0:
                    raise ValueError(
                        "O documento não está devolvido ou não pertence a este usuário.")
                conn.commit()

    @classmethod
    def atualizar_documento_assinatura(cls, doc_id: str, status: str,
                                       aprovador: Optional[dict] = None,
                                       parecer: str = "",
                                       arquivo_assinado: Optional[str] = None) -> None:
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        aprovador = aprovador or {}
        assinado_em = agora if status == "ASSINADO" else None
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                cur = conn.execute("""
                    UPDATE documentos_assinatura
                    SET status = ?, parecer = ?, aprovador_id = ?, aprovador_nome = ?,
                        arquivo_assinado = COALESCE(?, arquivo_assinado),
                        atualizado_em = ?, assinado_em = COALESCE(?, assinado_em)
                    WHERE id = ?
                """, (status, parecer, aprovador.get("id"), aprovador.get("full_name"),
                      arquivo_assinado, agora, assinado_em, doc_id))
                if cur.rowcount == 0:
                    raise ValueError(f"Documento não encontrado: {doc_id}")
                conn.commit()

    @classmethod
    def criar_aviso_agenda(cls, data_evento: str, hora_evento: str, motivo: str,
                           descricao: str, usuario: dict) -> None:
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.execute("""
                    INSERT INTO avisos_agenda
                    (data_evento, hora_evento, motivo, descricao, solicitante_id,
                     solicitante_nome, criado_em, status)
                    VALUES (?, ?, ?, ?, ?, ?, ?, 'PENDENTE')
                """, (data_evento, hora_evento, motivo, descricao, usuario.get("id"),
                      usuario.get("full_name", "Usuário"), agora))
                conn.commit()

    @classmethod
    def listar_avisos_agenda(cls, usuario: Optional[dict] = None, somente_proprios: bool = False) -> list:
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.row_factory = sqlite3.Row
                if somente_proprios:
                    rows = conn.execute("SELECT * FROM avisos_agenda WHERE solicitante_id = ? ORDER BY criado_em DESC",
                                        ((usuario or {}).get("id", -1),)).fetchall()
                else:
                    rows = conn.execute(
                        "SELECT * FROM avisos_agenda ORDER BY data_evento ASC, hora_evento ASC, criado_em DESC").fetchall()
                return [dict(r) for r in rows]

    @classmethod
    def analisar_aviso_agenda(cls, aviso_id: int, status: str, parecer: str, gerente: dict) -> None:
        if status not in ("APROVADO", "NEGADO"):
            raise ValueError("Status de análise inválido.")
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                cur = conn.execute("UPDATE avisos_agenda SET status=?, parecer_gerencia=?, analisado_por=?, analisado_em=? WHERE id=?",
                                   (status, parecer, gerente.get("full_name", "Gestão"), agora, aviso_id))
                if not cur.rowcount:
                    raise ValueError("Aviso não encontrado.")
                conn.commit()

    @classmethod
    def criar_notificacao(cls, titulo: str, mensagem: str, tipo: str = "INFO",
                          usuario_id: Optional[int] = None, perfil: Optional[str] = None,
                          recurso: str = "", recurso_id: str = "") -> None:
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        perfil = (perfil or "").upper().strip() or None
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            conn.execute("""INSERT INTO app_notifications
                (recipient_user_id, recipient_role, titulo, mensagem, tipo, recurso, recurso_id, criado_em)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                         (usuario_id, perfil, titulo, mensagem, tipo, recurso, str(recurso_id or ""), agora))
            conn.commit()

    @classmethod
    def notificar_gestao(cls, titulo: str, mensagem: str, tipo: str = "SOLICITACAO",
                         recurso: str = "", recurso_id: str = "") -> None:
        """Cria uma notificação individual para cada conta ativa de gestão."""
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            conn.row_factory = sqlite3.Row
            gestores = conn.execute("""SELECT id, role FROM users WHERE status='ACTIVE'
                AND UPPER(role) IN ('ADMIN','CREATOR','CRIADOR','MANAGER','GERENTE')""").fetchall()
            for gestor in gestores:
                conn.execute("""INSERT INTO app_notifications
                    (recipient_user_id, recipient_role, titulo, mensagem, tipo, recurso, recurso_id, criado_em)
                    VALUES (?, NULL, ?, ?, ?, ?, ?, ?)""",
                             (gestor['id'], titulo, mensagem, tipo, recurso, str(recurso_id or ""), agora))
            conn.commit()

    @classmethod
    def listar_notificacoes(cls, usuario: dict, limite: int = 100) -> list:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return []
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute("""SELECT * FROM app_notifications
                WHERE recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?)
                ORDER BY criado_em DESC, id DESC LIMIT ?""", (uid, role, max(1, min(int(limite), 500)))).fetchall()
            return [dict(r) for r in rows]

    @classmethod
    def contar_notificacoes_nao_lidas(cls, usuario: dict) -> int:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return 0
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            row = conn.execute("""SELECT COUNT(*) FROM app_notifications
                WHERE lida_em IS NULL AND (recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?))""", (uid, role)).fetchone()
            return int(row[0] or 0)

    @classmethod
    def marcar_notificacao_lida(cls, notificacao_id: int, usuario: dict) -> None:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            conn.execute("""UPDATE app_notifications SET lida_em=? WHERE id=? AND lida_em IS NULL
                AND (recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?))""",
                         (datetime.now().strftime("%Y-%m-%d %H:%M:%S"), notificacao_id, uid, role))
            conn.commit()

    @classmethod
    def marcar_todas_notificacoes_lidas(cls, usuario: dict) -> int:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return 0
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            cur = conn.execute("""UPDATE app_notifications SET lida_em=? WHERE lida_em IS NULL
                AND (recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?))""",
                               (agora, uid, role))
            conn.commit()
            return cur.rowcount

    @classmethod
    def excluir_notificacao(cls, notificacao_id: int, usuario: dict) -> bool:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return False
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            cur = conn.execute("""DELETE FROM app_notifications WHERE id=?
                AND (recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?))""",
                               (notificacao_id, uid, role))
            conn.commit()
            return cur.rowcount > 0

    @classmethod
    def excluir_todas_notificacoes(cls, usuario: dict) -> int:
        uid = (usuario or {}).get("id")
        role = str((usuario or {}).get("role", "USER")).upper()
        if not uid:
            return 0
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            cur = conn.execute("""DELETE FROM app_notifications
                WHERE recipient_user_id=? OR (recipient_user_id IS NULL AND recipient_role=?)""",
                               (uid, role))
            conn.commit()
            return cur.rowcount

    @classmethod
    def obter_permissoes_abas(cls, user_id: int) -> dict:
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            rows = conn.execute(
                "SELECT tab_key, enabled FROM user_tab_permissions WHERE user_id=?", (user_id,)).fetchall()
        return {r[0]: bool(r[1]) for r in rows}

    @classmethod
    def salvar_permissoes_abas(cls, user_id: int, permissoes: dict, admin_user: dict) -> None:
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            for chave, habilitada in permissoes.items():
                conn.execute("INSERT INTO user_tab_permissions(user_id, tab_key, enabled) VALUES (?, ?, ?) "
                             "ON CONFLICT(user_id, tab_key) DO UPDATE SET enabled=excluded.enabled",
                             (user_id, chave, 1 if habilitada else 0))
            conn.commit()
        cls.gravar_auditoria(admin_user, "ADMIN_ACTION", "USER_TAB_PERMISSIONS", str(user_id),
                             "Permissões de abas atualizadas: " + ", ".join(k for k, v in permissoes.items() if v))

    @classmethod
    def excluir_documento_assinatura(cls, doc_id: str, admin_user: dict) -> Optional[dict]:
        """Exclui uma solicitação específica e registra a ação na auditoria."""
        admin_user = admin_user or {}
        perfil = str(admin_user.get("role", "")).strip().upper()
        if perfil not in ("CRIADOR", "CREATOR", "ADMIN", "GERENTE", "MANAGER"):
            raise PermissionError(
                "Somente Criador/Admin ou Gerente pode excluir solicitações de assinatura.")
        with cls._lock, sqlite3.connect(cls._db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                "SELECT id, titulo, arquivo_original, arquivo_assinado, solicitante_nome, status "
                "FROM documentos_assinatura WHERE id=?", (str(doc_id),)
            ).fetchone()
            if not row:
                return None
            dados = dict(row)
            conn.execute(
                "DELETE FROM documentos_assinatura WHERE id=?", (str(doc_id),))
            conn.commit()
        cls.gravar_auditoria(
            admin_user, "EXCLUIR_DOCUMENTO_ASSINATURA", "DOCUMENTOS_ASSINATURA", str(
                doc_id),
            f"Solicitação excluída por {admin_user.get('full_name', 'gestor')}: "
            f"{dados.get('titulo', '')}; solicitante: {dados.get('solicitante_nome', '')}; "
            f"status: {dados.get('status', '')}."
        )
        return dados

    @classmethod
    def excluir_todas_solicitacoes_assinatura(cls) -> list:
        """Exclui registros da fila e retorna seus caminhos para limpeza dos PDFs."""
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.row_factory = sqlite3.Row
                rows = [dict(r) for r in conn.execute(
                    "SELECT id, arquivo_original, arquivo_assinado FROM documentos_assinatura").fetchall()]
                conn.execute("DELETE FROM documentos_assinatura")
                conn.commit()
                # Recupera espaço físico no banco depois da exclusão dos registros.
                conn.execute("PRAGMA wal_checkpoint(TRUNCATE)")
                conn.execute("VACUUM")
                return rows

    @classmethod
    def gravar_auditoria(cls, usuario_logado: Optional[dict], action: str, resource: str,
                         resource_id: str = "", description: str = "", metadata: str = ""):
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                u_id = usuario_logado.get("id") if usuario_logado else None
                func = usuario_logado.get(
                    "functional_id", "ANONIMO") if usuario_logado else "SISTEMA"
                nome = usuario_logado.get(
                    "full_name", "Sistema Automático") if usuario_logado else "Sistema Automático"
                dep = usuario_logado.get(
                    "department", "Operação") if usuario_logado else "Sistema"
                ip = SecurityManager.obter_identificador_dispositivo()
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

                conn.execute("""
                    INSERT INTO audit_logs 
                    (user_id, functional_id, user_name, department, action, resource, resource_id, description, metadata, ip_address, created_at)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (u_id, func, nome, dep, action, resource, resource_id, description, metadata, ip, agora))
                conn.commit()

    @classmethod
    def verificar_bloqueio_forca_bruta(cls, identificador: str) -> Tuple[bool, int]:
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                limite_tempo = (datetime.now(
                ) - timedelta(minutes=AppConfig.TEMPO_BLOQUEIO_MINUTOS)).strftime("%Y-%m-%d %H:%M:%S")
                cur = conn.execute("""
                    SELECT success, created_at FROM login_attempts 
                    WHERE login_identifier = ? AND created_at >= ?
                    ORDER BY id DESC LIMIT ?
                """, (identificador, limite_tempo, AppConfig.MAX_TENTATIVAS_LOGIN))
                tentativas = cur.fetchall()

                if len(tentativas) >= AppConfig.MAX_TENTATIVAS_LOGIN and all(t[0] == 0 for t in tentativas):
                    return True, AppConfig.TEMPO_BLOQUEIO_MINUTOS
                return False, 0

    @classmethod
    def registrar_tentativa_login(cls, identificador: str, sucesso: bool):
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                ip = SecurityManager.obter_identificador_dispositivo()
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                conn.execute("""
                    INSERT INTO login_attempts (login_identifier, success, ip_address, created_at)
                    VALUES (?, ?, ?, ?)
                """, (identificador, 1 if sucesso else 0, ip, agora))
                conn.commit()

    @classmethod
    def autenticar_usuario(cls, identificador: str, senha_plana: str) -> Tuple[bool, str, Optional[dict]]:
        identificador = identificador.strip()
        bloqueado, min_rest = cls.verificar_bloqueio_forca_bruta(identificador)
        if bloqueado:
            return False, f"Conta temporariamente bloqueada por excesso de tentativas. Aguarde {min_rest} minutos.", None

        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.row_factory = sqlite3.Row
                cur = conn.execute(
                    "SELECT * FROM users WHERE email = ? OR functional_id = ?", (identificador, identificador))
                user = cur.fetchone()

                if not user:
                    cls.registrar_tentativa_login(identificador, False)
                    return False, "Usuário ou senha inválidos.", None

                user_dict = dict(user)
                if user_dict["status"] != "ACTIVE":
                    cls.registrar_tentativa_login(identificador, False)
                    if str(user_dict["status"]).upper() == "PENDING":
                        return False, "Seu cadastro ainda aguarda aprovação do ADM. Aguarde a ativação da sua conta.", None
                    return False, "Você não tem mais acesso ao J.A.R.V.I.S. UNIP. Fale com a sua gerência para resolver isso.", None

                if not SecurityManager.verificar_senha(senha_plana, user_dict["password_hash"]):
                    cls.registrar_tentativa_login(identificador, False)
                    cls.gravar_auditoria(user_dict, "LOGIN_FAILED", "AUTH", str(
                        user_dict["id"]), "Senha incorreta informada.")
                    return False, "Usuário ou senha inválidos.", None

                cls.registrar_tentativa_login(identificador, True)
                agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                conn.execute(
                    "UPDATE users SET last_login_at = ? WHERE id = ?", (agora, user_dict["id"]))
                conn.commit()

                cls.gravar_auditoria(user_dict, "LOGIN_SUCCESS", "AUTH", str(
                    user_dict["id"]), "Login corporativo autenticado.")
                return True, "Autenticado com sucesso.", user_dict

    @classmethod
    def cadastrar_novo_usuario(cls, nome: str, email: str, funcional: str, setor: str, senha_plana: str) -> Tuple[bool, str]:
        valida, msg_val = SecurityManager.validar_complexidade_senha(
            senha_plana)
        if not valida:
            return False, msg_val

        hash_pw = SecurityManager.gerar_hash_senha(senha_plana)
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                cur = conn.execute(
                    "SELECT 1 FROM users WHERE email = ?", (email,))
                if cur.fetchone():
                    return False, "Já existe um usuário cadastrado com este e-mail."
                cur = conn.execute(
                    "SELECT 1 FROM users WHERE functional_id = ?", (funcional,))
                if cur.fetchone():
                    return False, "Já existe um usuário cadastrado com esta funcional."

                conn.execute("""
                    INSERT INTO users 
                    (full_name, email, functional_id, department, password_hash, role, status, must_change_password, created_at, updated_at)
                    VALUES (?, ?, ?, ?, ?, 'USER', 'PENDING', 0, ?, ?)
                """, (nome, email, funcional, setor, hash_pw, agora, agora))
                conn.commit()

        cls.gravar_auditoria(None, "SIGNUP", "USER", funcional,
                             f"Cadastro aguardando aprovação: {nome} ({email})")
        cls.notificar_gestao("Novo cadastro aguardando ativação",
                             f"{nome} solicitou acesso ao J.A.R.V.I.S. UNIP. Setor: {setor}. Entre em Administração > Gerenciamento de Usuários para revisar e ativar a conta.", "NOVO_CADASTRO", "USUARIOS", funcional)
        return True, "Cadastro recebido! Sua conta ficará pendente até a ativação pelo ADM. Você poderá entrar após a liberação."

    @classmethod
    def redefinir_senha_usuario(cls, user_id: int, nova_senha: str, admin_user: Optional[dict] = None) -> Tuple[bool, str]:
        valida, msg_val = SecurityManager.validar_complexidade_senha(
            nova_senha)
        if not valida:
            return False, msg_val

        hash_pw = SecurityManager.gerar_hash_senha(nova_senha)
        agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.execute("UPDATE users SET password_hash = ?, must_change_password = 0, updated_at = ? WHERE id = ?",
                             (hash_pw, agora, user_id))
                conn.commit()

        cls.gravar_auditoria(admin_user, "PASSWORD_RESET", "USER", str(
            user_id), "Senha de acesso redefinida com sucesso.")
        return True, "Senha atualizada com sucesso!"

    @classmethod
    def alterar_status_usuario(cls, user_id: int, novo_status: str, admin_user: dict):
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.execute(
                    "UPDATE users SET status = ?, updated_at = datetime('now','localtime') WHERE id = ?", (novo_status, user_id))
                conn.commit()
        cls.gravar_auditoria(admin_user, "ADMIN_ACTION", "USER_STATUS", str(
            user_id), f"Status alterado para {novo_status}")

    @classmethod
    def alterar_perfil_usuario(cls, user_id: int, novo_perfil: str, admin_user: dict):
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.execute(
                    "UPDATE users SET role = ?, updated_at = datetime('now','localtime') WHERE id = ?", (novo_perfil, user_id))
                conn.commit()
        cls.gravar_auditoria(admin_user, "ADMIN_ACTION", "USER_ROLE", str(
            user_id), f"Perfil alterado para {novo_perfil}")

    @classmethod
    def obter_estatisticas_admin(cls) -> Dict[str, Any]:
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                total_u = conn.execute(
                    "SELECT COUNT(1) FROM users").fetchone()[0]
                ativos_u = conn.execute(
                    "SELECT COUNT(1) FROM users WHERE status = 'ACTIVE'").fetchone()[0]
                inativos_u = total_u - ativos_u
                logins_ok = conn.execute(
                    "SELECT COUNT(1) FROM login_attempts WHERE success = 1").fetchone()[0]
                logins_falha = conn.execute(
                    "SELECT COUNT(1) FROM login_attempts WHERE success = 0").fetchone()[0]
                total_acoes = conn.execute(
                    "SELECT COUNT(1) FROM audit_logs").fetchone()[0]
                return {
                    "total_usuarios": total_u,
                    "usuarios_ativos": ativos_u,
                    "usuarios_inativos": inativos_u,
                    "logins_sucesso": logins_ok,
                    "logins_falha": logins_falha,
                    "total_acoes": total_acoes
                }

    @classmethod
    def obter_decisao_skip_email(cls, email_id: str, forcar_reprocessamento: bool = False) -> Tuple[bool, str]:
        """
        Decide se um e-mail deve ser pulado, retornando (pular, motivo_explicito).
        - Bloqueia idempotentemente e-mails já carimbados/impressos (APROVADO / VALIDAR_CNPJ / FORNECEDOR_NAO_POLO com impressão).
        - E-mails SEM_ANEXO_OU_LINK entram em cooldown longo no automático (só reanalisa com ação manual).
        - Falhas de OCR/sistema ou itens não carimbados continuam elegíveis para reprocessamento.
        """
        def _op():
            with cls._conectar() as conn:
                rows = conn.execute(
                    "SELECT status_processamento, status_impressao, motivo_rejeicao, caminho_fisico "
                    "FROM auditoria_nf WHERE email_id = ?",
                    (email_id,),
                ).fetchall()
            if not rows:
                return False, "NOVO_EMAIL"
            for st_proc, st_imp, _mot, cam in rows:
                st_u = str(st_proc).upper()
                imp_u = str(st_imp).upper()
                if st_u in ("APROVADO", "VALIDAR_CNPJ", "FORNECEDOR_NAO_POLO") and (
                    imp_u in ("PENDENTE", "ENVIADO_PARA_IMPRESSAO", "IMPRESSO")
                    or (st_u == "APROVADO" and cam and os.path.isfile(str(cam)))
                ):
                    if forcar_reprocessamento and st_u in ("VALIDAR_CNPJ", "FORNECEDOR_NAO_POLO"):
                        return False, f"REPROCESSAMENTO_MANUAL ({st_u})"
                    return True, f"IDEMPOTENCIA_JA_CARIMBADO ({st_u})"

            # Cooldown longo no automático para e-mails sem anexo nem link
            sem_anexo = any(
                str(st_proc).upper() == "SEM_ANEXO_OU_LINK"
                or "sem anexo" in str(mot or "").lower()
                for st_proc, _st_imp, mot, _cam in rows
            )
            if sem_anexo:
                if forcar_reprocessamento:
                    return False, "REPROCESSAMENTO_MANUAL (SEM_ANEXO_OU_LINK)"
                return True, "COOLDOWN_SEM_ANEXO_OU_LINK"

            revisoes = [
                (str(st_proc).upper(), str(mot or ""))
                for st_proc, _st_imp, mot, _cam in rows
                if str(st_proc).upper() in ("PENDENTE_LINK", "FORNECEDOR_NAO_POLO")
            ]
            if revisoes:
                if forcar_reprocessamento:
                    return False, f"REPROCESSAMENTO_MANUAL ({revisoes[0][0]})"
                return True, f"EM_REVISAO/{revisoes[0][0]}"

            # Falhas anteriores ou documentos não carimbados NÃO ficam bloqueados pela idempotência
            ultimo_st, _, ultimo_mot, _ = rows[-1]
            return False, f"REPROCESSAR_NAO_CARIMBADO (anterior: {ultimo_st} - {str(ultimo_mot or '')[:50]})"
        return cls._executar_com_retry(_op)

    @classmethod
    def email_ja_respondido(cls, email_id: str) -> bool:
        """Trava persistente de envio único de resposta automática por e-mail/mensagem."""
        if not email_id:
            return False
        def _op():
            with cls._conectar() as conn:
                cur = conn.execute(
                    "SELECT 1 FROM audit_logs WHERE action = 'EMAIL_REPLY_SENT' AND resource_id = ? LIMIT 1",
                    (email_id[:120],),
                )
                return cur.fetchone() is not None
        return cls._executar_com_retry(_op)

    @classmethod
    def registrar_resposta_enviada(cls, usuario: Optional[dict], email_id: str, situacao: str, qtd_anexos: int):
        cls.gravar_auditoria(
            usuario, "EMAIL_REPLY_SENT", "OUTLOOK_REPLY", (email_id or "")[:120],
            f"Resposta automática única enviada (situação={situacao}, anexos={qtd_anexos})."
        )

    @classmethod
    def verificar_email_analisado(cls, email_id: str) -> bool:
        pular, _ = cls.obter_decisao_skip_email(email_id, forcar_reprocessamento=False)
        return pular

    @classmethod
    def consultar_documento(cls, hash_doc: str) -> Optional[dict]:
        def _op():
            with cls._conectar() as conn:
                conn.row_factory = sqlite3.Row
                cur = conn.execute(
                    "SELECT * FROM auditoria_nf WHERE hash_documento = ?", (hash_doc,))
                row = cur.fetchone()
                return dict(row) if row else None
        return cls._executar_com_retry(_op)

    @classmethod
    def ja_aprovado_idempotente(cls, hash_doc: str, cnpj: str, num_nf: str) -> bool:
        """Idempotência real: bloqueia reimpressão por hash OU por (CNPJ + NF válida já carimbada/enfileirada)."""
        def _op():
            with cls._conectar() as conn:
                cur = conn.execute(
                    "SELECT 1 FROM auditoria_nf WHERE hash_documento = ? "
                    "AND status_processamento IN ('APROVADO', 'VALIDAR_CNPJ', 'FORNECEDOR_NAO_POLO') "
                    "AND status_impressao IN ('PENDENTE', 'ENVIADO_PARA_IMPRESSAO', 'IMPRESSO')",
                    (hash_doc,))
                if cur.fetchone():
                    return True
                if cnpj and cnpj != "00000000000000" and num_nf and num_nf != "0":
                    cur2 = conn.execute(
                        "SELECT 1 FROM auditoria_nf WHERE cnpj_prestador = ? AND numero_nf = ? "
                        "AND status_processamento IN ('APROVADO', 'VALIDAR_CNPJ', 'FORNECEDOR_NAO_POLO') "
                        "AND status_impressao IN ('PENDENTE', 'ENVIADO_PARA_IMPRESSAO', 'IMPRESSO')",
                        (cnpj, num_nf))
                    if cur2.fetchone():
                        return True
                return False
        return cls._executar_com_retry(_op)

    @classmethod
    def registrar_ou_atualizar(cls, hash_doc, email_id, arquivo, nf, valor, cnpj, caminho, status_proc, status_imp, motivo=""):
        def _op():
            with cls._conectar() as conn:
                conn.execute("""
                    INSERT INTO auditoria_nf 
                    (hash_documento, email_id, arquivo_nome, numero_nf, valor_nf, cnpj_prestador, caminho_fisico, status_processamento, status_impressao, motivo_rejeicao, data_atualizacao)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, datetime('now','localtime'))
                    ON CONFLICT(hash_documento) DO UPDATE SET 
                        status_processamento=excluded.status_processamento,
                        status_impressao=excluded.status_impressao,
                        motivo_rejeicao=excluded.motivo_rejeicao,
                        data_atualizacao=datetime('now','localtime')
                """, (hash_doc, email_id, arquivo, nf, valor, cnpj, caminho, status_proc, status_imp, motivo))
                conn.commit()
        cls._executar_com_retry(_op)

    @classmethod
    def atualizar_status_impressao(cls, hash_doc: str, status_imp: str, inc_tentativa: bool = False):
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                if inc_tentativa:
                    conn.execute("UPDATE auditoria_nf SET status_impressao = ?, tentativas_impressao = tentativas_impressao + 1, data_atualizacao = datetime('now','localtime') WHERE hash_documento = ?", (status_imp, hash_doc))
                else:
                    conn.execute(
                        "UPDATE auditoria_nf SET status_impressao = ?, data_atualizacao = datetime('now','localtime') WHERE hash_documento = ?", (status_imp, hash_doc))
                conn.commit()

    @classmethod
    def buscar_pendentes_recuperacao(cls) -> list:
        with cls._lock:
            with sqlite3.connect(cls._db_path) as conn:
                conn.row_factory = sqlite3.Row
                cur = conn.execute("""
                    SELECT hash_documento, caminho_fisico, arquivo_nome, numero_nf, tentativas_impressao
                    FROM auditoria_nf 
                    WHERE status_processamento = 'APROVADO' 
                    AND status_impressao IN ('PENDENTE', 'ENVIADO_PARA_IMPRESSAO', 'ERRO_IMPRESSAO')
                    AND tentativas_impressao < ?
                """, (AppConfig.MAX_TENTATIVAS_IMPRESSAO,))
                return [dict(r) for r in cur.fetchall()]

# ==============================================================================
# 5. GESTÃO E CONSULTA ESTRITA NA BASE DE CNPJs / POLOS
# ==============================================================================


class PlanilhaManager:
    _cache_estrito: Dict[str, dict] = {}
    _cache_df_polos: Optional[pd.DataFrame] = None
    _ultimo_modificado = 0

    @staticmethod
    def normalizar_cnpj_14(valor) -> str:
        if pd.isna(valor):
            return ""
        s = str(valor).strip()
        if s.endswith(".0"):
            s = s[:-2]
        limpo = re.sub(r"\D", "", s)
        if len(limpo) > 14:
            limpo = limpo[-14:]
        elif 0 < len(limpo) < 14:
            limpo = limpo.zfill(14)
        return limpo if len(limpo) == 14 else ""

    @staticmethod
    def formatar_cnpj_mascara(cnpj_limpo: str) -> str:
        c = re.sub(r"\D", "", str(cnpj_limpo or ""))
        if len(c) == 14:
            return f"{c[:2]}.{c[2:5]}.{c[5:8]}/{c[8:12]}-{c[12:]}"
        return cnpj_limpo

    @classmethod
    def recarregar_se_necessario(cls, caminho_planilha: str, callback_log=None):
        if not os.path.isfile(caminho_planilha):
            if callback_log:
                callback_log(
                    f"⚠️ Planilha não localizada em: {caminho_planilha}")
            return False

        try:
            stat = os.stat(caminho_planilha)
            if stat.st_mtime_ns == cls._ultimo_modificado and cls._cache_estrito and cls._cache_df_polos is not None:
                return True

            if callback_log:
                callback_log(
                    "📊 Indexando planilha oficial de Polos (sample_cnpj_polos.xlsx)...")
            df = pd.read_excel(caminho_planilha, sheet_name="Sheet1",
                               dtype=str, engine='openpyxl').fillna("")
            df.columns = df.columns.astype(str).str.replace(
                r"[\r\n]+", " ", regex=True).str.replace(r"\s+", " ", regex=True).str.strip().str.upper()

            col_cnpj = next((c for c in df.columns if "CNPJ" in c), None)
            col_simples = next(
                (c for c in df.columns if "SIMPLES" in c), "SIMPLES NACIONAL")
            col_situacao = next(
                (c for c in df.columns if "SITUAÇÃO" in c or "SITUACAO" in c), "SITUAÇÃO CADASTRAL")
            col_contrato = next(
                (c for c in df.columns if "CONTRATO" in c), "EAD- CONTRATO")
            col_polo = next((c for c in df.columns if "POLO" in c), "POLO EAD")
            col_fornec = next(
                (c for c in df.columns if "FORNECEDOR" in c), "FORNECEDOR")
            col_nome = next(
                (c for c in df.columns if "NOME" in c), "NOME_ABREV")

            if not col_cnpj:
                if callback_log:
                    callback_log("❌ Coluna CNPJ não encontrada na planilha!")
                return False

            novo_cache = {}
            for row in df.to_dict("records"):
                cnpj_14 = cls.normalizar_cnpj_14(row.get(col_cnpj, ""))
                if not cnpj_14:
                    continue

                simples_val = str(row.get(col_simples, "")).strip()
                if simples_val.endswith(".0"):
                    simples_val = simples_val[:-2]

                forn_val = str(row.get(col_fornec, "")).strip().split(".")[0]
                if forn_val and forn_val.isdigit():
                    forn_val = forn_val.zfill(6)

                contrato_val = str(row.get(col_contrato, "")).strip()
                polo_val = str(row.get(col_polo, "")).strip()
                situacao_val = str(
                    row.get(col_situacao, "ATIVA")).strip().upper()
                cidade_val = str(row.get(col_nome, "")).strip()

                if cnpj_14 in novo_cache:
                    existente = novo_cache[cnpj_14]
                    if contrato_val and contrato_val not in existente["contrato"]:
                        existente["contrato"] = f"{existente['contrato']} / {contrato_val}"
                    if polo_val and polo_val not in existente["polo"]:
                        existente["polo"] = f"{existente['polo']} / {polo_val}"
                else:
                    novo_cache[cnpj_14] = {
                        "cnpj_completo": cnpj_14,
                        "simples": simples_val if simples_val else "Não Enquadrado",
                        "situacao": situacao_val,
                        "contrato": contrato_val or "N/A",
                        "polo": polo_val or "N/A",
                        "fornecedor": forn_val or "N/A",
                        "cidade_polo": cidade_val or "N/A"
                    }

            df["__CNPJ_LIMPO__"] = df[col_cnpj].apply(cls.normalizar_cnpj_14)
            df["__COL_SIMPLES__"] = col_simples
            df["__COL_SITUACAO__"] = col_situacao
            df["__COL_CONTRATO__"] = col_contrato
            df["__COL_POLO__"] = col_polo
            df["__COL_FORNEC__"] = col_fornec
            df["__COL_NOME__"] = col_nome

            cls._cache_estrito = novo_cache
            cls._cache_df_polos = df
            cls._ultimo_modificado = stat.st_mtime_ns
            if callback_log:
                callback_log(
                    f"✅ Polos indexados com sucesso: {len(cls._cache_estrito)} CNPJs catalogados.")
            return True
        except Exception as e:
            if callback_log:
                callback_log(f"❌ Erro ao ler planilha: {e}")
            return False

    @classmethod
    def buscar_por_cnpj_estrito(cls, cnpj_nota: str) -> Optional[dict]:
        cnpj_14 = cls.normalizar_cnpj_14(cnpj_nota)
        if not cnpj_14:
            return None
        return cls._cache_estrito.get(cnpj_14)

    @classmethod
    def pesquisar_polos_geral(cls, tipo: str, termo: str) -> pd.DataFrame:
        if cls._cache_df_polos is None or cls._cache_df_polos.empty:
            return pd.DataFrame()

        df = cls._cache_df_polos
        termo_limpo = termo.strip()

        col_smp = df["__COL_SIMPLES__"].iloc[0]
        col_sit = df["__COL_SITUACAO__"].iloc[0]
        col_cnt = df["__COL_CONTRATO__"].iloc[0]
        col_pol = df["__COL_POLO__"].iloc[0]
        col_for = df["__COL_FORNEC__"].iloc[0]
        col_nom = df["__COL_NOME__"].iloc[0]

        if tipo == "cnpj":
            c_14 = cls.normalizar_cnpj_14(termo_limpo)
            if c_14:
                return df[df["__CNPJ_LIMPO__"] == c_14]
            return df[df["__CNPJ_LIMPO__"].str.contains(re.sub(r"\D", "", termo_limpo), na=False)]
        elif tipo == "polo":
            return df[df[col_pol].astype(str).str.contains(termo_limpo, case=False, na=False)]
        elif tipo == "contrato":
            return df[df[col_cnt].astype(str).str.contains(termo_limpo, case=False, na=False)]
        elif tipo == "fornecedor":
            f_zfill = termo_limpo.zfill(
                6) if termo_limpo.isdigit() else termo_limpo
            return df[df[col_for].astype(str).str.contains(f_zfill, case=False, na=False)]
        elif tipo == "cidade":
            return df[df[col_nom].astype(str).str.contains(termo_limpo, case=False, na=False)]
        elif tipo == "somente_ativos":
            return df[df[col_sit].astype(str).str.upper().str.strip() == "ATIVA"]
        elif tipo == "inaptas_baixadas":
            return df[df[col_sit].astype(str).str.upper().str.strip().isin(["INAPTA", "BAIXADA", "SUSPENSA", "NULA"])]
        elif tipo == "associacoes":
            return df[df[col_smp].astype(str).str.contains("Associa", case=False, na=False)]
        elif tipo == "optantes_simples":
            return df[df[col_smp].astype(str).str.contains("Optante", case=False, na=False)]
        return pd.DataFrame()

    @classmethod
    def formatar_resultado_consulta_polo(cls, sub_df: pd.DataFrame, titulo="CONSULTA POLO") -> str:
        if sub_df.empty:
            return "⚠️ Nenhum registro correspondente foi encontrado na base de CNPJs / Polos."

        col_smp = sub_df["__COL_SIMPLES__"].iloc[0]
        col_sit = sub_df["__COL_SITUACAO__"].iloc[0]
        col_cnt = sub_df["__COL_CONTRATO__"].iloc[0]
        col_pol = sub_df["__COL_POLO__"].iloc[0]
        col_for = sub_df["__COL_FORNEC__"].iloc[0]
        col_nom = sub_df["__COL_NOME__"].iloc[0]

        blocos = [
            "=" * 68,
            f"🏢 {titulo}",
            f"Total de registros encontrados: {len(sub_df)}",
            "=" * 68
        ]

        for num, (_, r) in enumerate(sub_df.iterrows(), start=1):
            c_mask = cls.formatar_cnpj_mascara(r.get("__CNPJ_LIMPO__", ""))
            smp = str(r.get(col_smp, "")).strip() or "Não Enquadrado"
            sit = str(r.get(col_sit, "")).strip().upper() or "ATIVA"
            cnt = str(r.get(col_cnt, "")).strip() or "N/A"
            pol = str(r.get(col_pol, "")).strip() or "N/A"
            forn = str(r.get(col_for, "")).strip() or "N/A"
            nom = str(r.get(col_nom, "")).strip() or "N/A"

            blocos.extend([
                f"Registro #{num}",
                f"• CNPJ:                 {c_mask}",
                f"• Simples Nacional:     {smp}",
                f"• Situação Cadastral:   {sit}",
                f"• EAD-Contrato:         {cnt}",
                f"• Polo EAD:             {pol}",
                f"• Código Fornecedor:    {forn}",
                f"• Cidade / Unidade:     {nom}",
                "-" * 68
            ])
        return "\n".join(blocos)

# ==============================================================================
# 6. PROCESSAMENTO E CARIMBO INTELIGENTE DE NOTAS
# ==============================================================================


class PDFProcessor:
    REGEX_CNPJ = re.compile(r"\d{2}\.\d{3}\.\d{3}/\d{4}-\d{2}|\d{14}")
    REGEX_NUM = re.compile(
        r"(?:NF-e|NFS-e|Nota\s+Fiscal(?:\s+Eletr[oô]nica)?|Documento\s+Fiscal|N[uú]mero(?:\s+da\s+Nota)?|N[º°])\s*[\:\-\.\_#]?\s*0*(\d{1,9})", re.IGNORECASE)
    REGEX_VAL = re.compile(
        r"(?:Valor\s+Total(?:\s+dos\s+Servi[cç]os|\s+da\s+Nota)?|Valor\s+L[ií]quido|Total\s+L[ií]quido|L[ií]quido|Bruto|Servi[cç]os)\s*(?:R\$)?\s*:?\s*(?:R\$)?\s*(\d{1,3}(?:\.\d{3})*,\d{2}|\d+[.,]\d{2})", re.IGNORECASE)
    REGEX_DATA = re.compile(
        r"(?:Emiss[aã]o|Compet[eê]ncia|Data)\s*[:\-]?\s*(\d{2}/\d{2}/\d{4})", re.IGNORECASE)

    @staticmethod
    def validar_cnpj_matematico(cnpj: str) -> bool:
        """Validação oficial de dígitos verificadores do CNPJ (módulo 11)."""
        d = re.sub(r"\D", "", str(cnpj or ""))
        if len(d) != 14 or len(set(d)) == 1:
            return False
        pesos1 = [5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
        pesos2 = [6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2]
        s1 = sum(int(a) * b for a, b in zip(d[:12], pesos1))
        r1 = s1 % 11
        dv1 = 0 if r1 < 2 else 11 - r1
        if int(d[12]) != dv1:
            return False
        s2 = sum(int(a) * b for a, b in zip(d[:13], pesos2))
        r2 = s2 % 11
        dv2 = 0 if r2 < 2 else 11 - r2
        return int(d[13]) == dv2

    @staticmethod
    def _preprocessar_imagem_ocr(img: Image.Image) -> Image.Image:
        """Pré-processamento antes do Tesseract: cinza, autocontraste, reforço de contraste e binarização."""
        cinza = ImageOps.grayscale(img)
        cinza = ImageOps.autocontrast(cinza)
        cinza = ImageEnhance.Contrast(cinza).enhance(1.8)
        # Binarização simples e nítida para texto fiscal
        binarizada = cinza.point(lambda p: 255 if p > 155 else 0)
        return binarizada

    @staticmethod
    def _ocr_com_rotacao(img: Image.Image) -> str:
        if pytesseract is None:
            return ""
        prep = PDFProcessor._preprocessar_imagem_ocr(img)
        try:
            osd = pytesseract.image_to_osd(prep)
            m_rot = re.search(r"Rotate:\s*(\d+)", osd)
            if m_rot:
                ang = int(m_rot.group(1))
                if ang in (90, 180, 270):
                    prep = prep.rotate(-ang, expand=True)
        except Exception:
            pass
        txt = pytesseract.image_to_string(prep, lang="por+eng", config="--psm 6")
        if len(txt.strip()) < 35:
            for ang in (90, 270, 180):
                alt = pytesseract.image_to_string(
                    prep.rotate(ang, expand=True), lang="por+eng", config="--psm 6")
                if len(alt.strip()) > len(txt.strip()):
                    txt = alt
                    if len(txt.strip()) >= 80:
                        break
        return txt

    @staticmethod
    def converter_imagem_para_pdf(caminho_imagem: str, caminho_pdf_saida: str) -> bool:
        """Converte anexo/imagem embutida (.png/.jpg/.webp) para PDF de 1 página."""
        try:
            with Image.open(caminho_imagem) as im:
                rgb = im.convert("RGB")
                rgb.save(caminho_pdf_saida, "PDF", resolution=200.0)
            return os.path.isfile(caminho_pdf_saida)
        except Exception as exc:
            logger.error("Erro ao converter imagem para PDF (%s): %s", caminho_imagem, exc)
            return False

    @staticmethod
    def extrair_texto(caminho: str, path_tesseract: str) -> Tuple[str, bool]:
        if fitz is None:
            logger.warning("PyMuPDF (fitz) indisponível neste ambiente.")
            return "", False
        try:
            with fitz.open(caminho) as doc:
                texto = "".join([p.get_text("text") for p in doc])
            if len(texto.strip()) > 50:
                return texto, False

            if pytesseract is not None and path_tesseract and os.path.isfile(path_tesseract):
                pytesseract.pytesseract.tesseract_cmd = path_tesseract
                texto_ocr = []
                with fitz.open(caminho) as doc:
                    for pagina in doc:
                        pix = pagina.get_pixmap(dpi=240)
                        img = Image.open(io.BytesIO(pix.tobytes("png")))
                        texto_ocr.append(PDFProcessor._ocr_com_rotacao(img))
                return "\n".join(texto_ocr), True
            return "", True
        except Exception as exc:
            logger.error("Erro na extração de texto/OCR: %s", exc)
            return "", False

    @staticmethod
    def calcular_score_nota(texto: str) -> int:
        score = 0
        texto_lower = texto.lower()
        if any(k in texto_lower for k in ["nota fiscal", "nfs-e", "nf-e", "prefeitura", "danfe", "serviços"]):
            score += 35
        if "cnpj" in texto_lower:
            score += 15
        if any(k in texto_lower for k in ["valor total", "líquido", "liquido", "bruto", "r$"]):
            score += 20
        cnpjs_validos = [c for c in PDFProcessor.REGEX_CNPJ.findall(texto)
                         if PDFProcessor.validar_cnpj_matematico(c)]
        if cnpjs_validos:
            score += 30
        elif PDFProcessor.REGEX_CNPJ.findall(texto):
            score += 10
        return min(100, score)

    @staticmethod
    def identificar_cnpj_prestador_estrito(texto: str) -> str:
        candidatos_validos = []
        candidatos_brutos = []
        for c in PDFProcessor.REGEX_CNPJ.findall(texto):
            cl = PlanilhaManager.normalizar_cnpj_14(c)
            if not cl or cl == AppConfig.CNPJ_TOMADOR_FILTRO:
                continue
            if cl not in candidatos_brutos:
                candidatos_brutos.append(cl)
            if PDFProcessor.validar_cnpj_matematico(cl) and cl not in candidatos_validos:
                candidatos_validos.append(cl)

        # Prioridade 1: CNPJ matematicamente válido presente na PlanilhaManager
        for c in candidatos_validos:
            if PlanilhaManager.buscar_por_cnpj_estrito(c):
                return c
        # Prioridade 2: Qualquer candidato presente na PlanilhaManager
        for c in candidatos_brutos:
            if PlanilhaManager.buscar_por_cnpj_estrito(c):
                return c
        # Prioridade 3: Primeiro CNPJ matematicamente válido encontrado
        if candidatos_validos:
            return candidatos_validos[0]
        return candidatos_brutos[0] if candidatos_brutos else "00000000000000"

    @staticmethod
    def extrair_numero_valor_data_com_confianca(texto: str) -> Tuple[str, str, str, int]:
        texto_norm = re.sub(r'[ \t]+', ' ', texto)
        num_match = PDFProcessor.REGEX_NUM.search(texto_norm)
        num_nf = (num_match.group(1).lstrip('0') or "0") if num_match else "0"

        val_match = PDFProcessor.REGEX_VAL.search(texto_norm)
        val_nf = val_match.group(1).strip() if val_match else "0,00"

        data_match = PDFProcessor.REGEX_DATA.search(texto_norm)
        if not data_match:
            data_match = re.search(r"\b(\d{2}/\d{2}/20\d{2})\b", texto_norm)
        data_nf = data_match.group(1) if data_match else ""

        confianca = 0
        if num_nf != "0":
            confianca += 40
        if val_nf != "0,00":
            confianca += 40
        if data_nf:
            confianca += 20
        return num_nf, val_nf, data_nf, confianca

    @staticmethod
    def extrair_numero_e_valor(texto: str) -> Tuple[str, str]:
        num_nf, val_nf, _, _ = PDFProcessor.extrair_numero_valor_data_com_confianca(texto)
        return num_nf, val_nf

    @staticmethod
    def hash_seguro(caminho: str, cnpj: str, nf: str) -> str:
        sha = hashlib.sha256()
        try:
            with open(caminho, "rb") as f:
                while chunk := f.read(8192):
                    sha.update(chunk)
            return f"DOC_{cnpj}_{nf}_{sha.hexdigest()[:16]}"
        except Exception:
            return f"DOC_{uuid.uuid4().hex}"

    @staticmethod
    def aplicar_carimbo_inteligente(caminho_origem: str, caminho_destino: str, texto_carimbo: str) -> bool:
        if fitz is None:
            return False
        doc = None
        try:
            doc = fitz.open(caminho_origem)
            if doc.page_count <= 0:
                return False
            pagina = doc[0]
            largura = pagina.rect.width
            altura = pagina.rect.height

            blocos = [fitz.Rect(b[0], b[1], b[2], b[3]) for b in pagina.get_text("blocks") if len(b) >= 4]
            margem_lateral = 10
            altura_tarja = 24

            # Testa faixas candidatas livres (topo, rodapé, topo interno) sem sobrepor texto existente
            candidatas = [
                fitz.Rect(margem_lateral, 3, largura - margem_lateral, 3 + altura_tarja),
                fitz.Rect(margem_lateral, altura - altura_tarja - 3, largura - margem_lateral, altura - 3),
                fitz.Rect(margem_lateral, 28, largura - margem_lateral, 28 + altura_tarja),
            ]
            rect_tarja = None
            for cand in candidatas:
                if not any(cand.intersects(b) for b in blocos):
                    rect_tarja = cand
                    break
            if rect_tarja is None:
                # Escolhe a faixa com menor área de interseção (fallback seguro)
                rect_tarja = min(
                    candidatas,
                    key=lambda c: sum((c & b).get_area() for b in blocos if c.intersects(b))
                )

            # Cartão institucional UNIP limpo e legível (borda azul #07366A, fundo claro)
            cor_azul_unip = (7 / 255.0, 54 / 255.0, 106 / 255.0)
            cor_ciano_unip = (58 / 255.0, 176 / 255.0, 195 / 255.0)
            pagina.draw_rect(rect_tarja, color=cor_azul_unip,
                             fill=(0.96, 0.98, 1.0), width=0.9)
            # Faixa lateral de acento ciano
            pagina.draw_rect(
                fitz.Rect(rect_tarja.x0, rect_tarja.y0, rect_tarja.x0 + 3.5, rect_tarja.y1),
                color=cor_ciano_unip, fill=cor_ciano_unip, width=0)

            # Divide em até 2 linhas se o texto for longo, mantendo legibilidade
            partes = [p.strip() for p in texto_carimbo.split("|") if p.strip()]
            if len(texto_carimbo) > 105 and len(partes) >= 4:
                meio = len(partes) // 2
                linhas = [" | ".join(partes[:meio]), " | ".join(partes[meio:])]
            else:
                linhas = [texto_carimbo]

            largura_disp = rect_tarja.width - 12
            if len(linhas) == 1:
                fs = 7.6
                comp = fitz.get_text_length(linhas[0], fontname="helv", fontsize=fs)
                if comp > largura_disp:
                    fs = max(5.8, fs * (largura_disp / comp))
                pagina.insert_text(
                    fitz.Point(rect_tarja.x0 + 7, rect_tarja.y0 + altura_tarja * 0.66),
                    linhas[0], fontname="helv", fontsize=fs, color=cor_azul_unip)
            else:
                for idx_l, ln in enumerate(linhas[:2]):
                    fs = 6.8
                    comp = fitz.get_text_length(ln, fontname="helv", fontsize=fs)
                    if comp > largura_disp:
                        fs = max(5.5, fs * (largura_disp / comp))
                    y_pos = rect_tarja.y0 + (9.5 if idx_l == 0 else 19.5)
                    pagina.insert_text(
                        fitz.Point(rect_tarja.x0 + 7, y_pos),
                        ln, fontname="helv", fontsize=fs, color=cor_azul_unip)

            doc.save(caminho_destino, incremental=False)
            return True
        except Exception as e:
            logger.error(f"Erro no carimbo inteligente: {e}")
            return False
        finally:
            if doc:
                doc.close()

# ==============================================================================
# 7. FILA DE IMPRESSÃO GERENCIADA
# ==============================================================================


@dataclass
class JobImpressao:
    hash_doc: str
    caminho_pdf: str
    nome_exibicao: str


class PrinterManager:
    fila = queue.Queue()

    @staticmethod
    def checar_status_windows(nome_impressora: str) -> bool:
        try:
            h_printer = win32print.OpenPrinter(nome_impressora)
            info = win32print.GetPrinter(h_printer, 2)
            win32print.ClosePrinter(h_printer)
            status = info.get('Status', 0)
            if status & (win32print.PRINTER_STATUS_OFFLINE | win32print.PRINTER_STATUS_PAPER_OUT | win32print.PRINTER_STATUS_ERROR | win32print.PRINTER_STATUS_PAUSED):
                return False
            return True
        except Exception:
            return False

    @staticmethod
    def enviar_sumatra(path_sumatra: str, nome_impressora: str, caminho_pdf: str) -> bool:
        try:
            proc = subprocess.Popen([path_sumatra, "-print-to", nome_impressora, "-print-settings", "fit", caminho_pdf],
                                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            return proc.wait(timeout=15.0) == 0
        except Exception:
            return False

    @staticmethod
    def worker_loop(app_state):
        pythoncom.CoInitialize()
        while app_state.executando:
            try:
                job: JobImpressao = PrinterManager.fila.get(timeout=2.0)
            except queue.Empty:
                continue

            if job is None:
                break

            reg = DBManager.consultar_documento(job.hash_doc)
            if not reg or reg['status_impressao'] == 'IMPRESSO':
                app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())
                PrinterManager.fila.task_done()
                continue

            if reg['tentativas_impressao'] >= AppConfig.MAX_TENTATIVAS_IMPRESSAO:
                DBManager.atualizar_status_impressao(
                    job.hash_doc, 'ERRO_IMPRESSAO', False)
                app_state.notificar_gui(
                    "extrator", f"❌ Limite de tentativas de impressão atingido: {job.nome_exibicao}")
                app_state.incrementar_contador("rejeitados")
                app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())
                PrinterManager.fila.task_done()
                continue

            while not PrinterManager.checar_status_windows(app_state.impressora_selecionada) and app_state.executando:
                app_state.notificar_gui(
                    "extrator", "⚠️ Impressora sem papel ou offline. João Pedro aguarda a normalização...")
                time.sleep(AppConfig.TEMPO_ESPERA_RECUPERACAO_ERRO)

            if not app_state.executando:
                PrinterManager.fila.task_done()
                break

            DBManager.atualizar_status_impressao(
                job.hash_doc, 'ENVIADO_PARA_IMPRESSAO', True)
            app_state.incrementar_contador("enviados")
            app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())

            ok = PrinterManager.enviar_sumatra(
                app_state.path_sumatra, app_state.impressora_selecionada, job.caminho_pdf)

            if ok:
                time.sleep(AppConfig.TEMPO_ESPERA_IMPRESSORA)
                DBManager.atualizar_status_impressao(
                    job.hash_doc, 'IMPRESSO', False)
                app_state.notificar_gui(
                    "extrator", f"🖨️ Documento impresso no spooler: {job.nome_exibicao}")
                app_state.incrementar_contador("impressos")
                DBManager.gravar_auditoria(
                    app_state.usuario_ativo, "PRINT", "NOTA_FISCAL", job.hash_doc, f"Impresso: {job.nome_exibicao}")
            else:
                DBManager.atualizar_status_impressao(
                    job.hash_doc, 'ERRO_IMPRESSAO', False)
                app_state.notificar_gui(
                    "extrator", f"⚠️️ Erro ao enviar trabalho. Reenfileirando: {job.nome_exibicao}")
                PrinterManager.fila.put(job)
                time.sleep(5)

            app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())
            PrinterManager.fila.task_done()
            time.sleep(AppConfig.INTERVALO_ENTRE_IMPRESSOES)

        pythoncom.CoUninitialize()

# ==============================================================================
# 8. OUTLOOK MAPI COM VARREDURA RECURSIVA DE CONTAS
# ==============================================================================


class OutlookMAPI:
    def __init__(self):
        self.outlook = None
        self.ns = None
        self.pastas_monitoradas = []

    def conectar_e_localizar_caixas(self) -> Tuple[bool, str]:
        pythoncom.CoInitialize()
        try:
            try:
                self.outlook = win32com.client.GetActiveObject(
                    "Outlook.Application")
            except Exception:
                self.outlook = win32com.client.Dispatch("Outlook.Application")

            self.ns = self.outlook.GetNamespace("MAPI")
            self.pastas_monitoradas = []

            email_alvo = AppConfig.EMAIL_OBRIGATORIO.lower()
            pasta_alvo_encontrada = False

            for folder in self.ns.Folders:
                f_name = folder.Name.lower()
                if email_alvo in f_name or "financeiro_ead" in f_name or "repasse" in f_name:
                    for sub in folder.Folders:
                        if sub.Name.lower() in ["inbox", "caixa de entrada"]:
                            self.pastas_monitoradas.append(sub)
                            pasta_alvo_encontrada = True
                            break

            default_inbox = self.ns.GetDefaultFolder(6)
            if not pasta_alvo_encontrada:
                self.pastas_monitoradas.append(default_inbox)

            return True, f"Outlook operacional. Monitorando {len(self.pastas_monitoradas)} caixa(s) de entrada."
        except Exception as e:
            return False, f"O aplicativo Outlook não está acessível! Detalhe: {e}"

    def desconectar(self):
        self.pastas_monitoradas = []
        self.ns = None
        self.outlook = None
        try:
            gc.collect()
        except Exception:
            pass
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

    def get_unread_ids(
        self,
        log_cb=None,
        limite_msgs: int = 80,
        forcar_reprocessamento: bool = False,
        estado_delta: Optional[Dict[str, str]] = None,
    ) -> list:
        ids = []
        delta = estado_delta if estado_delta is not None else {}
        for pasta in self.pastas_monitoradas:
            msgs = None
            try:
                nome_pasta = getattr(pasta, "Name", "Inbox")
                msgs = pasta.Items.Restrict("[UnRead] = True")
                msgs.Sort("[ReceivedTime]", True)
                total_nao_lidas = min(int(msgs.Count), limite_msgs)
                for i in range(1, total_nao_lidas + 1):
                    m = None
                    try:
                        m = msgs.Item(i)
                        eid = getattr(m, "EntryID", None) if m else None
                        assunto = str(getattr(m, "Subject", "Sem Assunto") or "Sem Assunto")[:70]
                        remetente = str(getattr(m, "SenderName", "") or "")[:35]
                        if not eid:
                            continue
                        pular, motivo = DBManager.obter_decisao_skip_email(
                            eid, forcar_reprocessamento=forcar_reprocessamento)
                        if pular:
                            if delta.get(eid) != motivo:
                                delta[eid] = motivo
                                if log_cb:
                                    log_cb(f"⏭️ SKIP [{motivo}] '{assunto}' ({remetente})")
                        else:
                            ids.append(eid)
                            if delta.get(eid) != f"FILA:{motivo}":
                                delta[eid] = f"FILA:{motivo}"
                                if log_cb and motivo != "NOVO_EMAIL":
                                    log_cb(f"🔄 NA FILA [{motivo}] '{assunto}' ({remetente})")
                    except Exception as exc_m:
                        logger.warning("Falha ao inspecionar item #%s de '%s': %s", i, nome_pasta, exc_m)
                        chave_err = f"ERR_ITEM_{i}_{str(exc_m)[:40]}"
                        if delta.get(chave_err) != "LOGGED":
                            delta[chave_err] = "LOGGED"
                            if log_cb:
                                log_cb(f"⏭️ SKIP [ERRO_LEITURA_MAPI] item #{i}: {str(exc_m)[:80]}")
                    finally:
                        m = None
            except Exception as e:
                logger.warning(f"Erro ao ler pasta {getattr(pasta, 'Name', '?')}: {e}")
                chave_p = f"ERR_PASTA_{str(e)[:50]}"
                if delta.get(chave_p) != "LOGGED":
                    delta[chave_p] = "LOGGED"
                    if log_cb:
                        log_cb(f"⚠️ Erro ao listar mensagens da pasta: {e}")
            finally:
                msgs = None
        return ids

    def responder(self, email_obj, situacao: str, anexos: list):
        try:
            resp = email_obj.Reply()
            if "BAIXADA" in situacao:
                resp.Body = "Prezado,\n\nAo analisarmos a Nota Fiscal, identificamos que o CNPJ consta como BAIXADO na Receita Federal.\nFavor emitir a nota por meio de CNPJ regular e ativo.\n\nAtenciosamente,\nDepartamento EAD Repasse Automático - UNIP."
            elif "INAPTA" in situacao:
                resp.Body = "Prezado,\n\nAo analisarmos a Nota Fiscal, identificamos que o CNPJ consta como INAPTO na Receita Federal.\nFavor providenciar a regularização cadastral.\n\nAtenciosamente,\nDepartamento EAD Repasse Automático - UNIP."
            else:
                resp.Body = (
                    "Prezado(a),\n\n"
                    "Nota(s) Fiscal(is) recebida(s) e será(ão) validada(s) "
                    "pelo Departamento EAD Repasse.\n\n"
                    "Atenciosamente,\n"
                    "Departamento EAD Repasse Automático - UNIP."
                )

            for a in anexos:
                resp.Attachments.Add(a)

            resp.Send()
            email_obj.UnRead = False
            email_obj.Save()
            return True
        except Exception as e:
            logger.error(f"Erro ao responder e-mail: {e}")
            return False

# ==============================================================================
# 9. MÓDULO LYCEUM (CONSULTA RA X POLO)
# ==============================================================================


class LyceumAutomation:
    @staticmethod
    def formatar_ra(valor):
        if pd.isna(valor):
            return None
        v = str(valor).strip()
        if v == "" or v.upper() == "NAN":
            return None
        if v.endswith(".0"):
            try:
                v = str(int(float(v)))
            except ValueError:
                pass
        return v

    @staticmethod
    def localizar_campo_aluno(driver):
        xpaths = [
            "//td[normalize-space()='Aluno']/following-sibling::td[1]//input[1]",
            "//*[normalize-space()='Aluno']/ancestor::tr[1]//input[1]",
            "//input[contains(translate(@id, 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'aluno')]",
            "//input[contains(translate(@name, 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz'), 'aluno')]"
        ]
        for xpath in xpaths:
            try:
                return WebDriverWait(driver, 2, poll_frequency=0.1).until(EC.element_to_be_clickable((By.XPATH, xpath)))
            except TimeoutException:
                continue
        raise TimeoutException("Não foi possível localizar o campo Aluno.")

    @staticmethod
    def localizar_campo_unidade_fisica(driver):
        xpaths = [
            "//td[normalize-space()='Unidade Física']/following-sibling::td[1]//input[1]",
            "//*[normalize-space()='Unidade Física']/parent::*//input[1]",
            "//label[normalize-space()='Unidade Física']/following-sibling::input[1]",
            "//*[normalize-space()='Unidade Física']/ancestor::tr[1]//input[1]"
        ]
        for xpath in xpaths:
            try:
                campo = driver.find_element(By.XPATH, xpath)
                if campo.is_displayed():
                    return campo
            except Exception:
                continue

        script = """
        const elementos = Array.from(document.querySelectorAll('td, span, label, div, font'));
        let label = null;
        for (const elemento of elementos) {
            const texto = elemento.innerText ? elemento.innerText.trim() : '';
            if (texto === 'Unidade Física') { label = elemento; break; }
        }
        if (!label) return null;
        const rectLabel = label.getBoundingClientRect();
        const inputs = Array.from(document.querySelectorAll('input')).filter(input => {
            const rect = input.getBoundingClientRect();
            return (rect.width > 0 && rect.height > 0);
        });
        const candidatos = inputs.filter(input => {
            const rect = input.getBoundingClientRect();
            const centroYInput = rect.top + (rect.height / 2);
            const centroYLabel = rectLabel.top + (rectLabel.height / 2);
            const mesmaLinha = Math.abs(centroYInput - centroYLabel) < 25;
            const estaADireita = rect.left >= rectLabel.right - 15;
            return mesmaLinha && estaADireita;
        });
        if (candidatos.length === 0) return null;
        candidatos.sort((a, b) => a.getBoundingClientRect().left - b.getBoundingClientRect().left);
        return candidatos[0];
        """
        campo = driver.execute_script(script)
        if campo is not None:
            return campo
        raise TimeoutException(
            "Não foi possível localizar o campo Unidade Física.")

    @staticmethod
    def capturar_codigo_polo(driver):
        time.sleep(0.25)
        inicio = time.time()
        while time.time() - inicio < 3.0:
            try:
                campo = LyceumAutomation.localizar_campo_unidade_fisica(driver)
                codigo = campo.get_attribute("value")
                codigo = str(codigo or "").strip()
                if re.fullmatch(r"\d{4}", codigo):
                    return codigo
            except (StaleElementReferenceException, Exception):
                pass
            time.sleep(0.10)
        return ""

    @staticmethod
    def salvar_planilha(df, caminho, nome_aba):
        df.to_excel(caminho, sheet_name=nome_aba, index=False)


def rotina_executar_lyceum(app_state, driver_compartilhado):
    caminho = app_state.path_planilha_lyceum
    if not os.path.isfile(caminho):
        app_state.notificar_gui(
            "lyceum", f"❌ Planilha do Lyceum não encontrada: {caminho}")
        app_state.executando_lyceum = False
        return

    app_state.notificar_gui(
        "lyceum", "=== INICIANDO CONSULTAS DE POLOS NO LYCEUM ===")
    try:
        arquivo_excel = pd.ExcelFile(caminho)
        nome_aba = arquivo_excel.sheet_names[0]
        df = pd.read_excel(caminho, sheet_name=nome_aba, dtype=str)

        if df.empty or len(df.columns) < 7:
            app_state.notificar_gui(
                "lyceum", "❌ Planilha vazia ou com menos de 7 colunas (Coluna G de Polo ausente).")
            app_state.executando_lyceum = False
            return

        coluna_polo = df.columns[AppConfig.INDICE_COLUNA_POLO_LYCEUM]
        total_ras = len(df)
        app_state.contadores_lyceum["total"] = total_ras
        app_state.contadores_lyceum["restantes"] = total_ras
        if app_state.metricas_callback:
            app_state.metricas_callback()

        app_state.notificar_gui(
            "lyceum", f"📊 Planilha carregada: {total_ras} linhas. Coluna de gravação: {coluna_polo}")

        for index, row in df.iterrows():
            if not app_state.executando_lyceum:
                app_state.notificar_gui(
                    "lyceum", "🛑 Consulta no Lyceum pausada pelo operador.")
                break

            ra = LyceumAutomation.formatar_ra(row.iloc[0])
            if ra is None:
                app_state.notificar_gui(
                    "lyceum", f"ℹ️ Linha {index + 2}: RA vazio encontrado. Fim da lista de alunos.")
                break

            inicio_ra = time.time()
            try:
                campo_aluno = LyceumAutomation.localizar_campo_aluno(
                    driver_compartilhado)
                campo_aluno.click()
                campo_aluno.send_keys(Keys.CONTROL, "a")
                campo_aluno.send_keys(Keys.BACKSPACE)
                campo_aluno.send_keys(ra)
                campo_aluno.send_keys(Keys.TAB)

                codigo_polo = LyceumAutomation.capturar_codigo_polo(
                    driver_compartilhado)

                if codigo_polo:
                    df.at[index, coluna_polo] = codigo_polo
                    app_state.contadores_lyceum["processados"] += 1
                    tempo_g = time.time() - inicio_ra
                    app_state.notificar_gui(
                        "lyceum", f"✓ RA {ra} -> POLO {codigo_polo} ({tempo_g:.2f}s)")
                else:
                    app_state.contadores_lyceum["sem_polo"] += 1
                    app_state.notificar_gui(
                        "lyceum", f"⚠ RA {ra}: Nenhum Polo de 4 dígitos retornado.")

                app_state.contadores_lyceum["consultados"] += 1
                app_state.contadores_lyceum["restantes"] = max(
                    0, total_ras - app_state.contadores_lyceum["consultados"])

                if app_state.contadores_lyceum["consultados"] % AppConfig.SALVAR_A_CADA_LYCEUM == 0:
                    LyceumAutomation.salvar_planilha(df, caminho, nome_aba)
                    app_state.notificar_gui(
                        "lyceum", "💾 Progresso intermediário salvo com sucesso na rede.")

            except TimeoutException as e:
                app_state.contadores_lyceum["erros"] += 1
                app_state.contadores_lyceum["consultados"] += 1
                app_state.notificar_gui("lyceum", f"✗ Timeout no RA {ra}: {e}")
            except Exception as e:
                app_state.contadores_lyceum["erros"] += 1
                app_state.contadores_lyceum["consultados"] += 1
                app_state.notificar_gui(
                    "lyceum", f"✗ Falha inesperada no RA {ra}: {e}")

            if app_state.metricas_callback:
                app_state.metricas_callback()

        LyceumAutomation.salvar_planilha(df, caminho, nome_aba)
        app_state.notificar_gui(
            "lyceum", "✅ Planilha final do Lyceum salva com sucesso!")
        DBManager.gravar_auditoria(app_state.usuario_ativo, "BATCH_UPDATE",
                                   "LYCEUM_POLOS", caminho, f"Concluídas consultas de {total_ras} RAs.")

    except Exception as e:
        app_state.notificar_gui("lyceum", f"❌ Erro crítico no Lyceum: {e}")
    finally:
        app_state.executando_lyceum = False
        if app_state.metricas_callback:
            app_state.metricas_callback()

# ==============================================================================
# 10. MÓDULO RESTITUIÇÕES 2026 (CONSULTAS LOCAIS)
# ==============================================================================


class RestituicoesManager:
    _cache_df: Optional[pd.DataFrame] = None
    _colunas: Dict[str, str] = {}
    _ultimo_modificado = 0

    @staticmethod
    def normalizar_texto(texto):
        if texto is None:
            return ""
        t = str(texto).strip().upper()
        t = unicodedata.normalize("NFKD", t)
        return "".join(c for c in t if not unicodedata.combining(c))

    @classmethod
    def encontrar_coluna(cls, df, possiveis_nomes):
        colunas_norm = {cls.normalizar_texto(c): c for c in df.columns}
        for nome in possiveis_nomes:
            n_norm = cls.normalizar_texto(nome)
            if n_norm in colunas_norm:
                return colunas_norm[n_norm]
        for nome in possiveis_nomes:
            n_norm = cls.normalizar_texto(nome)
            for c_norm, c_orig in colunas_norm.items():
                if n_norm in c_norm:
                    return c_orig
        return None

    @classmethod
    def carregar_base_restituicoes(cls, caminho_excel: str, callback_log=None):
        if not os.path.isfile(caminho_excel):
            if callback_log:
                callback_log(
                    f"⚠️ Planilha de Restituições não encontrada em: {caminho_excel}")
            return False

        try:
            stat = os.stat(caminho_excel)
            if stat.st_mtime_ns == cls._ultimo_modificado and cls._cache_df is not None:
                return True

            if callback_log:
                callback_log(
                    f"📂 Carregando base de Restituições ({os.path.basename(caminho_excel)})...")
            df = pd.read_excel(
                caminho_excel, sheet_name=AppConfig.ABA_RESTITUICOES)
            df.columns = df.columns.astype(str).str.strip()

            cls._colunas = {
                "ra": cls.encontrar_coluna(df, ["RA", "MATRICULA", "MATRÍCULA"]),
                "nome": cls.encontrar_coluna(df, ["NOME", "NOME DO ALUNO", "ALUNO"]),
                "bordero": cls.encontrar_coluna(df, ["BORDERO", "BORDERÔ", "NUMERO BORDERO"]),
                "status": cls.encontrar_coluna(df, ["STATUS DO PAGAMENTO", "STATUS PAGAMENTO", "STATUS"]),
                "valor": cls.encontrar_coluna(df, ["VALOR RESTITUIÇÃO C/C", "VALOR RESTITUICAO C/C", "VALOR RESTITUICAO", "VALOR"]),
                "banco": cls.encontrar_coluna(df, ["BANCO", "NOME BANCO"]),
                "agencia": cls.encontrar_coluna(df, ["AG", "AGENCIA", "AGÊNCIA"]),
                "conta": cls.encontrar_coluna(df, ["CONTA", "CONTA CORRENTE", "C/C"]),
                "data": cls.encontrar_coluna(df, ["DATA RESTITUIÇÃO", "DATA DE RESTITUIÇÃO", "DATA PAGAMENTO", "DATA DO PAGAMENTO", "DATA"])
            }

            if cls._colunas["ra"]:
                df[cls._colunas["ra"]] = df[cls._colunas["ra"]].astype(
                    str).str.strip().str.replace(".0", "", regex=False)

            cls._cache_df = df
            cls._ultimo_modificado = stat.st_mtime_ns
            if callback_log:
                callback_log(
                    f"✅ Base de Restituições carregada: {len(df)} registros indexados.")
            return True
        except Exception as e:
            if callback_log:
                callback_log(f"❌ Erro ao ler planilha de Restituições: {e}")
            return False

    @staticmethod
    def formatar_moeda(valor) -> str:
        if pd.isna(valor) or str(valor).strip().upper() in ["", "NAN", "NONE"]:
            return "R$ 0,00"
        if isinstance(valor, (int, float)) and not isinstance(valor, bool):
            num = float(valor)
        else:
            try:
                num = float(str(valor).replace("R$", "").replace(
                    ".", "").replace(",", ".").strip())
            except Exception:
                return str(valor)
        return f"R$ {num:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    @staticmethod
    def formatar_data(valor) -> str:
        if pd.isna(valor) or str(valor).strip().upper() in ["", "NAN", "NONE"]:
            return "Não informado"
        try:
            d = pd.to_datetime(valor, errors="coerce", dayfirst=True)
            return d.strftime("%d/%m/%Y") if not pd.isna(d) else str(valor)
        except Exception:
            return str(valor)

    @classmethod
    def formatar_resultado_texto(cls, sub_df: pd.DataFrame, titulo="CONSULTA RESTITUIÇÃO") -> str:
        if sub_df.empty:
            return "⚠️ Nenhum registro correspondente foi localizado na base de restituições."
        linhas_txt = [
            "=" * 65,
            f"📋 {titulo}",
            f"Total de registros encontrados: {len(sub_df)}",
            "=" * 65
        ]
        for num, (_, r) in enumerate(sub_df.iterrows(), start=1):
            linhas_txt.append(f"Registro #{num}")
            if cls._colunas["ra"]:
                linhas_txt.append(f"• RA: {r.get(cls._colunas['ra'], 'N/A')}")
            if cls._colunas["nome"]:
                linhas_txt.append(
                    f"• Nome: {r.get(cls._colunas['nome'], 'N/A')}")
            if cls._colunas["bordero"]:
                linhas_txt.append(
                    f"• Borderô: {r.get(cls._colunas['bordero'], 'N/A')}")
            if cls._colunas["status"]:
                linhas_txt.append(
                    f"• Status: {r.get(cls._colunas['status'], 'N/A')}")
            if cls._colunas["valor"]:
                linhas_txt.append(
                    f"• Valor: {cls.formatar_moeda(r.get(cls._colunas['valor']))}")
            if cls._colunas["data"]:
                linhas_txt.append(
                    f"• Data: {cls.formatar_data(r.get(cls._colunas['data']))}")
            banco_det = f"Banco: {r.get(cls._colunas.get('banco'), 'N/A')} | Ag: {r.get(cls._colunas.get('agencia'), 'N/A')} | CC: {r.get(cls._colunas.get('conta'), 'N/A')}"
            linhas_txt.append(f"• Dados Bancários: {banco_det}")
            linhas_txt.append("-" * 65)
        return "\n".join(linhas_txt)

    @classmethod
    def executar_pesquisa(cls, tipo: str, termo: str) -> Tuple[pd.DataFrame, float]:
        if cls._cache_df is None or cls._cache_df.empty:
            return pd.DataFrame(), 0.0

        df = cls._cache_df
        col = cls._colunas.get(tipo.lower())
        termo_limpo = termo.strip()

        if tipo == "ra":
            lista_ras = re.findall(r"\b\d{5,12}\b", termo_limpo)
            if lista_ras and col:
                sub = df[df[col].astype(str).str.strip().isin(lista_ras)]
            elif col:
                sub = df[df[col].astype(str).str.strip()
                         == termo_limpo.replace(".0", "")]
            else:
                sub = pd.DataFrame()
        elif tipo == "nome":
            sub = df[df[col].fillna("").astype(str).str.contains(
                termo_limpo, case=False, na=False)] if col else pd.DataFrame()
        elif tipo == "bordero":
            sub = df[df[col].fillna("").astype(str).str.strip().str.contains(
                termo_limpo, case=False, na=False)] if col else pd.DataFrame()
        elif tipo == "status":
            sub = df[df[col].fillna("").astype(str).str.strip().str.contains(
                termo_limpo, case=False, na=False)] if col else pd.DataFrame()
        elif tipo == "sem_bordero":
            col_b = cls._colunas.get("bordero")
            if col_b:
                t = df[col_b].fillna("").astype(str).str.strip().str.upper()
                sub = df[(t == "") | (t == "0") | (t == "0.0") | (t == "NAN")]
            else:
                sub = pd.DataFrame()
        elif tipo == "com_bordero":
            col_b = cls._colunas.get("bordero")
            if col_b:
                t = df[col_b].fillna("").astype(str).str.strip().str.upper()
                sub = df[(t != "") & (t != "0") & (t != "0.0") & (t != "NAN")]
            else:
                sub = pd.DataFrame()
        else:
            sub = pd.DataFrame()

        soma_total = 0.0
        col_v = cls._colunas.get("valor")
        if col_v and not sub.empty:
            for val in sub[col_v]:
                if pd.isna(val):
                    continue
                if isinstance(val, (int, float)) and not isinstance(val, bool):
                    soma_total += float(val)
                else:
                    try:
                        soma_total += float(str(val).replace("R$",
                                            "").replace(".", "").replace(",", ".").strip())
                    except Exception:
                        pass

        return sub, soma_total

# ==============================================================================
# 11. GESTOR DE ESTADO E PROCESSAMENTO OPERACIONAL
# ==============================================================================


class AppState:
    def __init__(self):
        self.executando = False
        self.executando_atualizacao_cnpj = False
        self.executando_lyceum = False
        self.driver_lyceum = None
        self.usuario_ativo: Optional[dict] = None

        self.impressora_selecionada = ""
        self.path_sumatra = ""
        self.path_tesseract = ""
        self.path_planilha = ""
        self.path_planilha_lyceum = ""
        self.path_planilha_restituicoes = ""
        self.pasta_downloads = ""
        self.pasta_rejeitados = ""
        self.pasta_dados_gerais = ""
        self.gui_callback = None
        self.metricas_callback = None

        self.contadores_notas = {"emails_fila": 0, "processadas": 0,
                                 "aguardando_fila": 0, "enviados": 0, "impressos": 0, "erros": 0}
        self.contadores_consulta_cnpj = {
            "total": 0, "localizados": 0, "optantes": 0, "associacoes": 0, "ativos": 0, "inaptos_baixados": 0}
        self.contadores_cnpj = {"total": 0,
                                "atualizados": 0, "pendentes": 0, "alertas": 0}
        self.contadores_lyceum = {"total": 0, "consultados": 0,
                                  "processados": 0, "restantes": 0, "sem_polo": 0, "erros": 0}
        self.contadores_restituicoes = {
            "total": 0, "localizados": 0, "valor_total": "R$ 0,00", "pendentes": 0, "pagos": 0, "sem_bordero": 0}
        self.contadores_config = {"tesseract": "PENDENTE", "sumatra": "PENDENTE", "planilha_polos": "PENDENTE",
                                  "planilha_lyceum": "PENDENTE", "planilha_restituicoes": "PENDENTE", "status_geral": "ANALISANDO..."}

    def notificar_gui(self, canal: str, mensagem: str):
        if self.gui_callback:
            self.gui_callback(canal, mensagem)
        logger.info(f"[{canal.upper()}] {mensagem}")

    def definir_fila_emails(self, quantidade: int):
        self.contadores_notas["emails_fila"] = quantidade
        if self.metricas_callback:
            self.metricas_callback()

    def atualizar_contagem_fila(self, tamanho_fila: int):
        self.contadores_notas["aguardando_fila"] = tamanho_fila
        if self.metricas_callback:
            self.metricas_callback()

    def incrementar_contador(self, chave: str):
        if chave == "processadas":
            self.contadores_notas["processadas"] += 1
        elif chave == "enviados":
            self.contadores_notas["enviados"] += 1
        elif chave == "impressos":
            self.contadores_notas["impressos"] += 1
        elif chave == "rejeitados":
            self.contadores_notas["erros"] += 1
        if self.metricas_callback:
            self.metricas_callback()

    def obter_subpastas(self) -> Dict[str, str]:
        return {
            "ORIGINAL": os.path.join(self.pasta_downloads, "Processados", "Original"),
            "CARIMBADO": os.path.join(self.pasta_downloads, "Processados", "Carimbado"),
            "PDF_SEM_TEXTO": os.path.join(self.pasta_rejeitados, "PDF_SEM_TEXTO"),
            "TOMADOR_INVALIDO": os.path.join(self.pasta_rejeitados, "TOMADOR_INVALIDO"),
            "CNPJ_NAO_CADASTRADO": os.path.join(self.pasta_rejeitados, "CNPJ_NAO_CADASTRADO"),
            "RESTRICAO_CADASTRAL": os.path.join(self.pasta_rejeitados, "RESTRICAO_CADASTRAL"),
            "IMPRESSAO_FALHOU": os.path.join(self.pasta_rejeitados, "IMPRESSAO_FALHOU"),
            "PENDENTE_LINK": os.path.join(self.pasta_rejeitados, "PENDENTE_LINK"),
            "FORNECEDOR_NAO_POLO_REVISAO": os.path.join(self.pasta_rejeitados, "FORNECEDOR_NAO_POLO_REVISAO"),
            "ERRO_SISTEMA": os.path.join(self.pasta_downloads, "ERRO_SISTEMA"),
        }


EXTENSOES_IMAGEM_NF = {".png", ".jpg", ".jpeg", ".webp"}
REGEX_URL_EMAIL = re.compile(r"https?://[^\s<>\"'\]\)]+", re.IGNORECASE)


def desencapsular_url_seguranca(url: str) -> str:
    """Desencapsula URLs protegidas por Proofpoint/urldefense.com (v1/v2/v3) antes da allowlist."""
    u = (url or "").strip()
    if not u:
        return u
    try:
        from urllib.parse import urlparse, parse_qs, unquote
        parsed = urlparse(u)
        host = (parsed.hostname or "").lower()
        if "urldefense.com" in host or "urldefense.proofpoint.com" in host:
            # v3: https://urldefense.com/v3/__https://destino...__;!!...
            m_v3 = re.search(r"__(https?://.+?)__", u, re.IGNORECASE)
            if m_v3:
                return unquote(m_v3.group(1))
            # v2/v1: ?u=https-3A__...
            qs = parse_qs(parsed.query)
            if "u" in qs and qs["u"]:
                bruta = qs["u"][0]
                dec = bruta.replace("_", "/").replace("-", "%")
                dec = unquote(dec)
                if dec.lower().startswith(("http://", "https://")):
                    return dec
    except Exception:
        pass
    return u


def extrair_urls_email(email_obj) -> List[str]:
    """Extrai e desencapsula URLs do corpo texto/HTML do e-mail em lista deduplicada."""
    fontes = []
    for attr in ("Body", "HTMLBody"):
        try:
            val = getattr(email_obj, attr, "") or ""
            if val:
                fontes.append(str(val))
        except Exception:
            pass
    urls = []
    vistos = set()
    ignorados = ("schemas.microsoft.com", "w3.org", "outlook.com", "unip.br/assinatura")
    for txt in fontes:
        for raw in REGEX_URL_EMAIL.findall(txt):
            u = desencapsular_url_seguranca(raw.rstrip(".,;:\"')"))
            low = u.lower()
            if any(ig in low for ig in ignorados):
                continue
            if low not in vistos:
                vistos.add(low)
                urls.append(u)
    return urls


def baixar_nf_por_link(url: str, pasta_destino: str) -> Tuple[Optional[str], Optional[str], str]:
    """
    Tenta baixar PDF de NF a partir de URL desencapsulada e permitida (allowlist + timeout curto).
    Retorna (caminho_pdf, nome_arquivo, motivo_pendente_se_falhar).
    """
    try:
        from urllib.parse import urlparse
        url_real = desencapsular_url_seguranca(url)
        parsed = urlparse(url_real)
        host = (parsed.hostname or "").lower()
        permitido = any(host == d or host.endswith("." + d) for d in AppConfig.DOMINIOS_NF_ALLOWLIST)
        if not permitido:
            return None, None, f"Domínio fora da allowlist ({host or url_real[:50]})"

        req = urllib.request.Request(
            url_real, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
        with urllib.request.urlopen(req, timeout=10) as resp:
            ctype = str(resp.headers.get("Content-Type", "")).lower()
            dados = resp.read(15 * 1024 * 1024)
            if dados[:5].startswith(b"%PDF") or "application/pdf" in ctype:
                nome = f"LINK_NF_{uuid.uuid4().hex[:8]}.pdf"
                caminho = os.path.join(pasta_destino, nome)
                with open(caminho, "wb") as f_out:
                    f_out.write(dados)
                return caminho, nome, ""
            amostra = dados[:8192].decode("utf-8", errors="ignore").lower()
            if any(k in amostra for k in ("captcha", "recaptcha", "hcaptcha", "turnstile", "login", "senha", "autentic", "mfa", "código de verificação")):
                return None, None, "Requer interação manual (CAPTCHA/Login/MFA)"
            return None, None, f"Link não retornou PDF direto (Content-Type: {ctype or 'desconhecido'})"
    except Exception as exc:
        return None, None, f"Falha ao consultar link ({str(exc)[:100]})"


def extrair_anexos_suportados(email_obj, pasta_destino: str) -> List[Tuple[str, str]]:
    """Coleta .pdf, .zip e imagens anexas/embutidas (CID: .png, .jpg, .jpeg, .webp)."""
    arquivos_localizados = []
    anexos = email_obj.Attachments

    for i in range(1, anexos.Count + 1):
        try:
            att = anexos.Item(i)
            nome_original = str(getattr(att, "FileName", "") or f"anexo_{i}")
            extensao = os.path.splitext(nome_original)[1].lower()
            nome_limpo = re.sub(r'[<>:"/\\|?*]', '_', nome_original)

            if extensao == ".pdf":
                caminho_tmp = os.path.join(
                    pasta_destino, f"TMP_{uuid.uuid4().hex[:6]}_{nome_limpo}")
                att.SaveAsFile(caminho_tmp)
                arquivos_localizados.append((caminho_tmp, nome_limpo))

            elif extensao in EXTENSOES_IMAGEM_NF:
                caminho_img = os.path.join(
                    pasta_destino, f"IMG_{uuid.uuid4().hex[:6]}_{nome_limpo}")
                att.SaveAsFile(caminho_img)
                # Ignora ícones/assinaturas minúsculas (< 12 KB) em imagens embutidas/CID
                if os.path.isfile(caminho_img) and os.path.getsize(caminho_img) >= 12 * 1024:
                    nome_pdf = os.path.splitext(nome_limpo)[0] + ".pdf"
                    caminho_pdf = os.path.join(
                        pasta_destino, f"IMG_PDF_{uuid.uuid4().hex[:6]}_{nome_pdf}")
                    if PDFProcessor.converter_imagem_para_pdf(caminho_img, caminho_pdf):
                        arquivos_localizados.append((caminho_pdf, nome_pdf))
                try:
                    os.remove(caminho_img)
                except Exception:
                    pass

            elif extensao == ".zip":
                caminho_zip = os.path.join(
                    pasta_destino, f"ZIP_{uuid.uuid4().hex[:6]}_{nome_limpo}")
                att.SaveAsFile(caminho_zip)
                try:
                    with zipfile.ZipFile(caminho_zip, 'r') as zip_ref:
                        for zip_info in zip_ref.infolist():
                            if zip_info.is_dir():
                                continue
                            ext_int = os.path.splitext(zip_info.filename)[1].lower()
                            nome_int = re.sub(r'[<>:"/\\|?*]', '_', os.path.basename(zip_info.filename))
                            if ext_int == ".pdf":
                                caminho_extraido = os.path.join(
                                    pasta_destino, f"ZIP_PDF_{uuid.uuid4().hex[:6]}_{nome_int}")
                                with open(caminho_extraido, "wb") as f_out:
                                    f_out.write(zip_ref.read(zip_info.filename))
                                arquivos_localizados.append((caminho_extraido, nome_int))
                            elif ext_int in EXTENSOES_IMAGEM_NF:
                                dados_img = zip_ref.read(zip_info.filename)
                                if len(dados_img) >= 12 * 1024:
                                    c_img = os.path.join(pasta_destino, f"ZIP_IMG_{uuid.uuid4().hex[:6]}_{nome_int}")
                                    with open(c_img, "wb") as f_img:
                                        f_img.write(dados_img)
                                    nome_pdf = os.path.splitext(nome_int)[0] + ".pdf"
                                    c_pdf = os.path.join(pasta_destino, f"ZIP_IMGPDF_{uuid.uuid4().hex[:6]}_{nome_pdf}")
                                    if PDFProcessor.converter_imagem_para_pdf(c_img, c_pdf):
                                        arquivos_localizados.append((c_pdf, nome_pdf))
                                    try:
                                        os.remove(c_img)
                                    except Exception:
                                        pass
                except Exception as e:
                    logger.error(f"Erro ao descompactar anexo ZIP: {e}")
                finally:
                    try:
                        os.remove(caminho_zip)
                    except Exception:
                        pass
        except Exception as exc_att:
            logger.warning("Falha ao extrair anexo #%s: %s", i, exc_att)

    return arquivos_localizados


def extrair_texto_com_timeout(caminho: str, path_tesseract: str, timeout_s: int = 25) -> Tuple[str, bool, bool]:
    """Executa PDFProcessor.extrair_texto em thread isolada com timeout curto para nunca travar o Extrator."""
    resultado: Dict[str, Any] = {"texto": "", "usou_ocr": False, "erro": None}

    def _run():
        try:
            txt, ocr = PDFProcessor.extrair_texto(caminho, path_tesseract)
            resultado["texto"] = txt
            resultado["usou_ocr"] = ocr
        except Exception as exc:
            resultado["erro"] = exc

    t = threading.Thread(target=_run, daemon=True, name="Worker-OCR-Timeout")
    t.start()
    t.join(timeout=timeout_s)
    if t.is_alive():
        return "", True, True  # timed_out=True
    return resultado["texto"], resultado["usou_ocr"], False


def processar_lote_email(mapi: OutlookMAPI, entry_id: str, app_state: AppState, idx_msg: int = 1, total_msgs: int = 1):
    email = None
    subpastas = app_state.obter_subpastas()
    os.makedirs(subpastas["PENDENTE_LINK"], exist_ok=True)
    os.makedirs(subpastas["FORNECEDOR_NAO_POLO_REVISAO"], exist_ok=True)

    try:
        app_state.notificar_gui(
            "extrator", f"📧 [{idx_msg}/{total_msgs}] Lendo e-mail (ID: {entry_id[:16]}...)...")
        email = mapi.ns.GetItemFromID(entry_id)
        assunto = str(getattr(email, "Subject", "Sem Assunto") or "Sem Assunto")[:90]
        app_state.notificar_gui(
            "extrator", f"📄 [{idx_msg}/{total_msgs}] E-mail aberto: '{assunto}'. Extraindo anexos...")

        arquivos_para_processar = extrair_anexos_suportados(
            email, app_state.pasta_downloads)
        app_state.notificar_gui(
            "extrator", f"📎 [{idx_msg}/{total_msgs}] {len(arquivos_para_processar)} anexo(s) PDF/ZIP/Imagem extraído(s). Verificando URLs (urldefense)...")

        urls_email = extrair_urls_email(email)
        if urls_email:
            app_state.notificar_gui(
                "extrator", f"🔗 [{idx_msg}/{total_msgs}] {len(urls_email)} URL(s) desencapsulada(s) para verificação.")

        # Tenta baixar PDFs de URLs permitidas e deduplica logs por (mensagem, domínio/url)
        from urllib.parse import urlparse
        links_logados = set()
        for url in urls_email:
            try:
                url_limpa = desencapsular_url_seguranca(url)
                host_url = (urlparse(url_limpa).hostname or url_limpa[:60]).lower()
                chave_dedup = (entry_id, host_url, url_limpa.lower())
                if chave_dedup in links_logados:
                    continue
                c_pdf, n_pdf, motivo_pend = baixar_nf_por_link(url_limpa, app_state.pasta_downloads)
                if c_pdf and n_pdf:
                    links_logados.add(chave_dedup)
                    arquivos_para_processar.append((c_pdf, n_pdf))
                    app_state.notificar_gui("extrator", f"⬇️ PDF baixado via link ({host_url}): {n_pdf}")
                elif motivo_pend and not arquivos_para_processar:
                    links_logados.add(chave_dedup)
                    chave_dom = (entry_id, host_url)
                    if chave_dom in links_logados:
                        continue
                    links_logados.add(chave_dom)
                    nome_pend = f"LINK_{uuid.uuid4().hex[:8]}.txt"
                    caminho_pend = os.path.join(subpastas["PENDENTE_LINK"], nome_pend)
                    try:
                        with open(caminho_pend, "w", encoding="utf-8") as f_p:
                            f_p.write(
                                f"Assunto: {assunto}\n"
                                f"URL: {url_limpa}\n"
                                f"Motivo: {motivo_pend}\n"
                                f"Data: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}\n"
                            )
                    except Exception:
                        pass
                    DBManager.registrar_ou_atualizar(
                        f"LNK_{hashlib.sha256((entry_id + url_limpa).encode('utf-8')).hexdigest()[:12]}",
                        entry_id, nome_pend, "", "", "",
                        caminho_pend, "PENDENTE_LINK", "PENDENTE_MANUAL", f"{motivo_pend} | {url_limpa[:120]}")
                    app_state.notificar_gui(
                        "extrator", f"🔗 Link encaminhado para PENDENTE_LINK ({host_url}): {motivo_pend}")
            except Exception as exc_link:
                logger.warning("Erro isolado ao processar link '%s': %s", url[:80], exc_link)
                app_state.notificar_gui("extrator", f"⚠️ Erro isolado em link (pulando): {str(exc_link)[:90]}")

        if not arquivos_para_processar:
            if not urls_email:
                app_state.notificar_gui(
                    "extrator", f"⏭️ SKIP [SEM_ANEXO_OU_LINK] '{assunto}': marcado em cooldown longo no automático.")
                DBManager.registrar_ou_atualizar(
                    f"MSG_{hashlib.sha256(entry_id.encode('utf-8')).hexdigest()[:12]}",
                    entry_id, "Sem Anexo", "", "", "", "", "SEM_ANEXO_OU_LINK", "IGNORADO", "Sem anexos PDF/ZIP/Imagem ou links")
                app_state.incrementar_contador("rejeitados")
            return

        situacoes = []
        carimbados = []

        for caminho_tmp, nome_original in arquivos_para_processar:
            try:
                app_state.notificar_gui(
                    "extrator", f"🔍 Executando leitura/OCR em '{nome_original}' (timeout 25s)...")
                texto, usou_ocr, timed_out = extrair_texto_com_timeout(
                    caminho_tmp, app_state.path_tesseract, timeout_s=25)
                if timed_out:
                    app_state.notificar_gui(
                        "extrator", f"⏱️ Timeout de OCR em '{nome_original}' (>25s). Pulando para o próximo anexo.")
                    try:
                        shutil.move(caminho_tmp, os.path.join(subpastas['ERRO_SISTEMA'], nome_original))
                    except Exception:
                        pass
                    DBManager.registrar_ou_atualizar(
                        f"TMO_{uuid.uuid4().hex[:8]}", entry_id, nome_original, "", "", "", caminho_tmp, "REJEITADO", "IGNORADO", "Timeout OCR (>25s)")
                    app_state.incrementar_contador("rejeitados")
                    continue

                if not texto:
                    app_state.notificar_gui(
                        "extrator", f"⚠️ Imagem ilegível ou sem texto: {nome_original}")
                    shutil.move(caminho_tmp, os.path.join(
                        subpastas['PDF_SEM_TEXTO'], nome_original))
                    DBManager.registrar_ou_atualizar(
                        f"ERR_{uuid.uuid4().hex[:8]}", entry_id, nome_original, "", "", "", caminho_tmp, "REJEITADO", "IGNORADO", "Ilegível")
                    app_state.incrementar_contador("rejeitados")
                    continue

                score = PDFProcessor.calcular_score_nota(texto)
                if score < 40:
                    app_state.notificar_gui(
                        "extrator", f"⚠️ Documento não qualificado como NF (Score {score}): {nome_original}")
                    shutil.move(caminho_tmp, os.path.join(
                        subpastas['ERRO_SISTEMA'], nome_original))
                    DBManager.registrar_ou_atualizar(
                        f"LOW_{uuid.uuid4().hex[:8]}", entry_id, nome_original, "", "", "", caminho_tmp, "REJEITADO", "IGNORADO", f"Baixo Score ({score})")
                    app_state.incrementar_contador("rejeitados")
                    continue

                cnpj_prestador = PDFProcessor.identificar_cnpj_prestador_estrito(texto)
                num_nf, val_nf, data_nf, conf_nf = PDFProcessor.extrair_numero_valor_data_com_confianca(texto)
                hash_doc = PDFProcessor.hash_seguro(caminho_tmp, cnpj_prestador, num_nf)

                if DBManager.ja_aprovado_idempotente(hash_doc, cnpj_prestador, num_nf):
                    app_state.notificar_gui(
                        "extrator", f"⏭️ SKIP [IDEMPOTENCIA_HASH_OU_NF] NF {num_nf} (CNPJ: {cnpj_prestador}) já aprovada/carimbada anteriormente.")
                    try:
                        os.remove(caminho_tmp)
                    except Exception:
                        pass
                    continue

                dados_polo = PlanilhaManager.buscar_por_cnpj_estrito(cnpj_prestador)
                cnpj_fmt = PlanilhaManager.formatar_cnpj_mascara(cnpj_prestador)
                if not dados_polo:
                    eh_forn_nao_polo = cnpj_prestador in AppConfig.CNPJS_FORNECEDOR_NAO_POLO
                    status_proc_nao_loc = "FORNECEDOR_NAO_POLO" if eh_forn_nao_polo else "VALIDAR_CNPJ"
                    motivo_nao_loc = "FORNECEDOR_NAO_POLO / REVISAO" if eh_forn_nao_polo else "CNPJ NÃO LOCALIZADO - VALIDAR"
                    pasta_alerta_nao_loc = (
                        subpastas["FORNECEDOR_NAO_POLO_REVISAO"] if eh_forn_nao_polo
                        else subpastas["CNPJ_NAO_CADASTRADO"]
                    )
                    nome_final = f"NF_VALIDAR_{num_nf}_{cnpj_prestador}_{uuid.uuid4().hex[:4]}.pdf"
                    path_orig = os.path.join(subpastas["ORIGINAL"], nome_final)
                    path_carimbo = os.path.join(subpastas["CARIMBADO"], nome_final)
                    shutil.copy2(caminho_tmp, path_orig)

                    partes_carimbo = [
                        "CNPJ NÃO LOCALIZADO - VALIDAR",
                        f"NF: {num_nf}",
                        f"CNPJ: {cnpj_fmt}",
                        f"Classificação: {motivo_nao_loc}",
                    ]
                    if val_nf and val_nf != "0,00":
                        partes_carimbo.append(f"Valor: R$ {val_nf}")
                    if data_nf:
                        partes_carimbo.append(f"Data: {data_nf}")
                    txt_carimbo = " | ".join(partes_carimbo)

                    if PDFProcessor.aplicar_carimbo_inteligente(caminho_tmp, path_carimbo, txt_carimbo):
                        try:
                            shutil.copy2(path_carimbo, os.path.join(pasta_alerta_nao_loc, nome_final))
                        except Exception:
                            pass
                        try:
                            os.remove(caminho_tmp)
                        except Exception:
                            pass
                        DBManager.registrar_ou_atualizar(
                            hash_doc, entry_id, nome_original, num_nf, val_nf, cnpj_prestador,
                            path_carimbo, status_proc_nao_loc, "PENDENTE",
                            f"{motivo_nao_loc} | Score={score} | Conf={conf_nf}%")
                        PrinterManager.fila.put(JobImpressao(
                            hash_doc, path_carimbo, f"NF {num_nf} - CNPJ VALIDAR ({cnpj_prestador})"))
                        app_state.incrementar_contador("processadas")
                        app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())
                        situacoes.append("VALIDAR")
                        carimbados.append(path_carimbo)
                        app_state.notificar_gui(
                            "extrator",
                            f"🖨️ NF {num_nf} ({cnpj_fmt}) carimbada como 'CNPJ NÃO LOCALIZADO - VALIDAR' ({motivo_nao_loc}) e enviada à fila de impressão.")
                        DBManager.gravar_auditoria(
                            app_state.usuario_ativo, "PROCESS_NF_VALIDAR", "NOTA_FISCAL", hash_doc,
                            f"NF {num_nf} carimbada ({motivo_nao_loc}) e enviada à fila de impressão.")
                    else:
                        shutil.move(caminho_tmp, os.path.join(pasta_alerta_nao_loc, nome_original))
                        DBManager.registrar_ou_atualizar(
                            hash_doc, entry_id, nome_original, num_nf, val_nf, cnpj_prestador,
                            os.path.join(pasta_alerta_nao_loc, nome_original), "REJEITADO", "IGNORADO",
                            f"Falha ao carimbar ({motivo_nao_loc})")
                        app_state.incrementar_contador("rejeitados")
                    continue

                nome_final = f"NF_{num_nf}_{cnpj_prestador}_{uuid.uuid4().hex[:4]}.pdf"
                path_orig = os.path.join(subpastas['ORIGINAL'], nome_final)
                path_carimbo = os.path.join(subpastas['CARIMBADO'], nome_final)

                shutil.copy2(caminho_tmp, path_orig)

                partes_carimbo = [
                    f"NF: {num_nf}",
                    f"CNPJ: {cnpj_fmt}",
                    f"Status: {dados_polo['situacao']}",
                    f"Simples: {dados_polo['simples']}",
                    f"Contrato: {dados_polo['contrato']}",
                    f"Polo: {dados_polo['polo']}",
                    f"Forn: {dados_polo['fornecedor']}",
                ]
                if val_nf and val_nf != "0,00":
                    partes_carimbo.append(f"Valor: R$ {val_nf}")
                if data_nf:
                    partes_carimbo.append(f"Data: {data_nf}")
                txt_carimbo = " | ".join(partes_carimbo)
                if dados_polo['situacao'] != 'ATIVA':
                    txt_carimbo = f"ATENÇÃO {dados_polo['situacao']} | " + txt_carimbo

                if PDFProcessor.aplicar_carimbo_inteligente(caminho_tmp, path_carimbo, txt_carimbo):
                    os.remove(caminho_tmp)
                    DBManager.registrar_ou_atualizar(
                        hash_doc, entry_id, nome_original, num_nf, val_nf, cnpj_prestador, path_carimbo, "APROVADO", "PENDENTE",
                        f"Score NF={score} | Conf={conf_nf}% | OCR={'SIM' if usou_ocr else 'NAO'}")
                    PrinterManager.fila.put(JobImpressao(
                        hash_doc, path_carimbo, f"NF {num_nf} - {dados_polo['fornecedor']}"))

                    app_state.incrementar_contador("processadas")
                    app_state.atualizar_contagem_fila(PrinterManager.fila.qsize())

                    situacoes.append(dados_polo['situacao'])
                    carimbados.append(path_carimbo)
                    app_state.notificar_gui(
                        "extrator", f"✅ NF {num_nf} (Conf: {conf_nf}%) carimbada e enfileirada! Contrato: {dados_polo['contrato']} | Polo: {dados_polo['polo']} | {dados_polo['cidade_polo']}")
                    DBManager.gravar_auditoria(app_state.usuario_ativo, "PROCESS_NF",
                                               "NOTA_FISCAL", hash_doc, f"NF {num_nf} processada (Score {score}, Conf {conf_nf}%).")
                else:
                    shutil.move(caminho_tmp, os.path.join(
                        subpastas['ERRO_SISTEMA'], nome_original))
                    app_state.incrementar_contador("rejeitados")
            except Exception as exc_anexo:
                logger.error("Erro isolado no anexo '%s': %s", nome_original, exc_anexo)
                app_state.notificar_gui(
                    "extrator", f"⚠️ Erro no anexo '{nome_original}' (pulando): {str(exc_anexo)[:100]}")
                DBManager.gravar_auditoria(app_state.usuario_ativo, "NF_ANEXO_ERROR",
                                           "NOTA_FISCAL", nome_original, str(exc_anexo)[:200])

        if carimbados:
            if not DBManager.email_ja_respondido(entry_id):
                sit_geral = "BAIXADA" if "BAIXADA" in situacoes else "INAPTA" if "INAPTA" in situacoes else "ATIVA"
                if mapi.responder(email, sit_geral, carimbados):
                    DBManager.registrar_resposta_enviada(
                        app_state.usuario_ativo, entry_id, sit_geral, len(carimbados))
                    app_state.notificar_gui(
                        "extrator", f"✉️ Resposta automática enviada para '{assunto}' ({len(carimbados)} anexo(s) carimbado(s)).")
            else:
                app_state.notificar_gui(
                    "extrator", f"🔒 Trava de envio único: resposta já enviada anteriormente para '{assunto}'.")

    except Exception as e:
        logger.error(f"Erro no processamento do e-mail {entry_id[:16]}: {e}")
        app_state.notificar_gui(
            "extrator", f"⚠️ Falha no e-mail [{idx_msg}/{total_msgs}] (pulando): {str(e)[:110]}")
        DBManager.gravar_auditoria(app_state.usuario_ativo, "EMAIL_PROCESS_ERROR",
                                   "OUTLOOK_MAPI", entry_id[:32], str(e)[:200])
    finally:
        email = None
        gc.collect()


def thread_monitoramento(app_state: AppState):
    mapi = OutlookMAPI()
    app_state.notificar_gui(
        "extrator", f"⚙️ {AppConfig.CRIADOR} iniciou o monitoramento operacional de notas (modo log delta).")

    estado_delta: Dict[str, str] = {}
    ultimo_erro_mapi = ""
    ultimo_aviso_horario = False
    conectado_logado = False
    ultimo_heartbeat = time.monotonic()

    while app_state.executando:
        agora = datetime.now().time()
        if not (AppConfig.HORARIO_INICIO <= agora < AppConfig.HORARIO_FIM):
            if not ultimo_aviso_horario:
                app_state.notificar_gui(
                    "extrator", "⏳ Fora do horário de expediente (07:30 - 18:00). Monitoramento em espera silenciosa...")
                ultimo_aviso_horario = True
            for _ in range(30):
                if not app_state.executando:
                    break
                time.sleep(1)
            continue
        ultimo_aviso_horario = False

        try:
            PlanilhaManager.recarregar_se_necessario(
                app_state.path_planilha, lambda m: app_state.notificar_gui("extrator", m))

            ok, msg = mapi.conectar_e_localizar_caixas()
            if not ok:
                if msg != ultimo_erro_mapi:
                    ultimo_erro_mapi = msg
                    conectado_logado = False
                    app_state.notificar_gui("extrator", f"⚠️ Atenção MAPI: {msg}")
                mapi.desconectar()
                for _ in range(AppConfig.INTERVALO_MONITORAMENTO):
                    if not app_state.executando:
                        break
                    time.sleep(1)
                continue
            ultimo_erro_mapi = ""
            if not conectado_logado:
                conectado_logado = True
                app_state.notificar_gui("extrator", f"✅ {msg} (log em modo delta ativo).")

            forcar_rev = bool(getattr(app_state, "forcar_reprocessamento_revisao", False))
            if forcar_rev:
                estado_delta.clear()
                app_state.notificar_gui(
                    "extrator", "🔄 Reprocessamento Manual ativo: reanalisando itens em REVISAO / PENDENTE_LINK / FORNECEDOR_NAO_POLO / SEM_ANEXO.")

            unread_ids = mapi.get_unread_ids(
                log_cb=lambda m: app_state.notificar_gui("extrator", m),
                forcar_reprocessamento=forcar_rev,
                estado_delta=estado_delta)
            app_state.definir_fila_emails(len(unread_ids))

            if unread_ids:
                ultimo_heartbeat = time.monotonic()
                app_state.notificar_gui(
                    "extrator", f"📬 {len(unread_ids)} nova(s) mensagem(ns) elegível(is) na fila.")
                for idx_m, eid in enumerate(unread_ids, 1):
                    if not app_state.executando:
                        break
                    processar_lote_email(mapi, eid, app_state, idx_m, len(unread_ids))
                    restantes = max(
                        0, app_state.contadores_notas["emails_fila"] - 1)
                    app_state.definir_fila_emails(restantes)
            elif time.monotonic() - ultimo_heartbeat >= 300:
                ultimo_heartbeat = time.monotonic()
                app_state.notificar_gui(
                    "extrator", "💓 Monitoramento ativo — sem novidades nos últimos 5 minutos.")

            if forcar_rev:
                app_state.forcar_reprocessamento_revisao = False
        except Exception as exc_ciclo:
            logger.error("Erro no ciclo do Extrator de Notas: %s", exc_ciclo)
            txt_err = str(exc_ciclo)[:120]
            if estado_delta.get("__ULTIMO_ERRO_CICLO__") != txt_err:
                estado_delta["__ULTIMO_ERRO_CICLO__"] = txt_err
                app_state.notificar_gui(
                    "extrator", f"⚠️ Erro recuperável no ciclo do Extrator: {txt_err}")
        finally:
            mapi.desconectar()

        for _ in range(AppConfig.INTERVALO_MONITORAMENTO):
            if not app_state.executando:
                break
            time.sleep(1)

    mapi.desconectar()
    app_state.notificar_gui("extrator", "🛑 Monitoramento interrompido com segurança.")


def consultar_receitaws_direto(cnpj: str) -> Tuple[str, str]:
    url = f"https://receitaws.com.br/v1/cnpj/{cnpj}"
    req = urllib.request.Request(
        url, headers={"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64)"})
    try:
        with urllib.request.urlopen(req, timeout=20) as response:
            if response.status == 200:
                dados = json.loads(response.read().decode('utf-8'))
                situacao = str(dados.get("situacao", "Não detectada")).upper()
                simples_obj = dados.get("simples", {})
                if isinstance(simples_obj, dict):
                    optante = simples_obj.get("optante")
                    if optante is True:
                        simples = "Optante"
                    elif optante is False:
                        simples = "Não Enquadrado"
                    else:
                        simples = "Não informado"
                else:
                    simples = "Não informado"
                return simples, situacao
            elif response.status == 429:
                return "Limite Excedido", "Aguardando"
    except urllib.error.HTTPError as e:
        if e.code == 429:
            return "Limite Excedido", "Aguardando"
        return "Erro HTTP", f"Erro {e.code}"
    except Exception as e:
        return "Erro Conexão", str(e)
    return "Não localizado", "Não localizada"


def rotina_atualizar_planilha_cnpj(app_state: AppState):
    caminho = app_state.path_planilha
    if not os.path.isfile(caminho):
        app_state.notificar_gui(
            "atualizador", f"❌ Planilha não encontrada: {caminho}")
        app_state.executando_atualizacao_cnpj = False
        return

    app_state.notificar_gui(
        "atualizador", "=== INICIANDO ATUALIZAÇÃO E TRATAMENTO DA PLANILHA CNPJ ===")
    try:
        df = pd.read_excel(caminho, sheet_name="Sheet1",
                           dtype=str, engine="openpyxl").fillna("")

        col_fornec = next(
            (c for c in df.columns if "FORNECEDOR" in c.upper()), None)
        if col_fornec:
            app_state.notificar_gui(
                "atualizador", "⚙️ Padronizando códigos de fornecedor com 6 dígitos (zfill)...")
            df[col_fornec] = df[col_fornec].astype(
                str).str.split('.').str[0].str.strip()
            df[col_fornec] = df[col_fornec].apply(
                lambda x: x.zfill(6) if x and x.isdigit() else x)

        col_cnpj = next((c for c in df.columns if "CNPJ" in c.upper()), None)
        col_simples = next(
            (c for c in df.columns if "SIMPLES" in c.upper()), "Simples Nacional")
        col_situacao = next((c for c in df.columns if "SITUAÇÃO" in c.upper(
        ) or "SITUACAO" in c.upper()), "Situação Cadastral")

        if col_simples not in df.columns:
            df[col_simples] = ""
        if col_situacao not in df.columns:
            df[col_situacao] = ""

        if col_cnpj:
            app_state.notificar_gui(
                "atualizador", "⚙️ Aplicando enquadramento especial de Associações...")
            for idx, r in df.iterrows():
                c_limpo = PlanilhaManager.normalizar_cnpj_14(r[col_cnpj])
                if c_limpo in AppConfig.CNPJS_ASSOCIACOES:
                    df.at[idx, col_simples] = "Associação"

        total_cnpjs = len(df)
        app_state.contadores_cnpj["total"] = total_cnpjs

        def recalcular_metricas_cnpj():
            atualizados = 0
            alertas = 0
            for _, r in df.iterrows():
                sit = str(r.get(col_situacao, "")).strip().upper()
                smp = str(r.get(col_simples, "")).strip()
                if sit in ["ATIVA", "BAIXADA", "INAPTA", "SUSPENSA", "NULA"] and smp and smp not in ["Erro", "Timeout", "Não localizado"]:
                    atualizados += 1
                if sit in ["INAPTA", "BAIXADA", "SUSPENSA", "NULA"]:
                    alertas += 1
            app_state.contadores_cnpj["atualizados"] = atualizados
            app_state.contadores_cnpj["pendentes"] = max(
                0, total_cnpjs - atualizados)
            app_state.contadores_cnpj["alertas"] = alertas
            if app_state.metricas_callback:
                app_state.metricas_callback()

        recalcular_metricas_cnpj()
        app_state.notificar_gui(
            "atualizador", "⚙️️ Consultando status na Receita Federal (ReceitaWS)...")

        consultados = 0
        for idx, row in df.iterrows():
            if not app_state.executando_atualizacao_cnpj:
                app_state.notificar_gui(
                    "atualizador", "🛑 Atualização interrompida pelo operador.")
                break

            cnpj_atual = PlanilhaManager.normalizar_cnpj_14(row[col_cnpj])
            if not cnpj_atual:
                continue

            situacao_atual = str(row[col_situacao]).strip().upper()
            simples_atual = str(row[col_simples]).strip()

            if situacao_atual in ["ATIVA", "BAIXADA", "INAPTA", "SUSPENSA", "NULA"] and simples_atual and simples_atual not in ["Erro", "Timeout", "Não localizado"]:
                continue

            consultados += 1
            app_state.notificar_gui(
                "atualizador", f"[{consultados}] Consultando CNPJ {cnpj_atual}...")

            simples, situacao = consultar_receitaws_direto(cnpj_atual)
            if simples == "Limite Excedido":
                app_state.notificar_gui(
                    "atualizador", "⏳ Limite de requisições ReceitaWS atingido. Aguardando 20 segundos...")
                time.sleep(20)
                simples, situacao = consultar_receitaws_direto(cnpj_atual)

            if simples_atual != "Associação":
                df.at[idx, col_simples] = simples
            df.at[idx, col_situacao] = situacao

            recalcular_metricas_cnpj()

            if consultados % 3 == 0:
                try:
                    with pd.ExcelWriter(caminho, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
                        df.to_excel(writer, sheet_name="Sheet1", index=False)
                except Exception:
                    pass

            time.sleep(20)

        with pd.ExcelWriter(caminho, engine="openpyxl", mode="a", if_sheet_exists="replace") as writer:
            df.to_excel(writer, sheet_name="Sheet1", index=False)

        recalcular_metricas_cnpj()
        app_state.notificar_gui(
            "atualizador", f"✅ Atualização concluída com sucesso! Total consultados: {consultados}")
        PlanilhaManager.recarregar_se_necessario(
            caminho, lambda m: app_state.notificar_gui("atualizador", m))
        DBManager.gravar_auditoria(app_state.usuario_ativo, "RECEITAWS_UPDATE",
                                   "PLANILHA_POLOS", caminho, f"Consultas concluídas: {consultados}")

    except Exception as e:
        app_state.notificar_gui(
            "atualizador", f"❌ Erro na rotina de atualização: {e}")
    finally:
        app_state.executando_atualizacao_cnpj = False

# ==============================================================================
# 12. TELAS DE AUTENTICAÇÃO E CRIAÇÃO DE CONTA (LOGIN GATE EM THREAD CORRIGIDO)
# ==============================================================================


class AuthDialog:
    def __init__(self, parent_root, on_success_callback, sound_fx=None, boot_info=None):
        self.root = parent_root
        self.on_success = on_success_callback
        self.sound_fx = sound_fx
        self.boot_info = boot_info or {}
        self.top = tk.Toplevel(self.root)
        self.top.title("Acesso Corporativo — J.A.R.V.I.S. UNIP")
        self.top.geometry("860x600")
        AppConfig.aplicar_icone_janela(self.top)
        self.top.resizable(False, False)
        self.top.configure(bg="#030D1B")
        self.top.protocol("WM_DELETE_WINDOW", self._cancelar)

        self.top.update_idletasks()
        w, h = 860, 600
        x = (self.top.winfo_screenwidth() // 2) - (w // 2)
        y = (self.top.winfo_screenheight() // 2) - (h // 2)
        self.top.geometry(f"{w}x{h}+{x}+{y}")

        self._clock_alive = True
        self._carregar_layout_login()

    def _cancelar(self):
        self._clock_alive = False
        self.root.destroy()
        sys.exit(0)

    def _criar_input_futurista(self, parent, show: str = "", com_toggle_olho: bool = False):
        """Campo de entrada dark-glass com foco iluminado em ciano e opção mostrar/ocultar senha."""
        wrap = tk.Frame(parent, bg="#0B223D", highlightbackground="#1A4570",
                        highlightthickness=1, bd=0)
        wrap.pack(fill="x", pady=(4, 14))
        ent = tk.Entry(
            wrap, font=("Segoe UI", 10), bg="#0B223D", fg="#F0F9FF",
            insertbackground="#00E5FF", relief="flat", bd=7, show=show
        )
        ent.pack(side="left", fill="x", expand=True)

        if com_toggle_olho:
            estado = {"visivel": False}
            def _toggle():
                estado["visivel"] = not estado["visivel"]
                ent.config(show="" if estado["visivel"] else "•")
                btn_olho.config(text="🙈" if estado["visivel"] else "👁")
            btn_olho = tk.Button(
                wrap, text="👁", command=_toggle, font=("Segoe UI", 10),
                bg="#0B223D", fg="#7EC8E3", activebackground="#12345B",
                activeforeground="#FFED00", relief="flat", cursor="hand2", padx=8
            )
            btn_olho.pack(side="right", fill="y")

        ent.bind("<FocusIn>", lambda _e: wrap.config(highlightbackground="#00E5FF", highlightthickness=2))
        ent.bind("<FocusOut>", lambda _e: wrap.config(highlightbackground="#1A4570", highlightthickness=1))
        return ent

    def _carregar_layout_login(self):
        for widget in self.top.winfo_children():
            widget.destroy()

        tk.Frame(self.top, bg="#00E5FF", height=3).pack(fill="x", side="top")
        tk.Frame(self.top, bg="#FFED00", height=2).pack(fill="x", side="top")

        body = tk.Frame(self.top, bg="#030D1B")
        body.pack(fill="both", expand=True)

        # Painel esquerdo — Núcleo HUD Vivo + Telemetria de Rede
        frame_esq = tk.Frame(body, bg="#041225", width=370,
                             highlightbackground="#0F355C", highlightthickness=1)
        frame_esq.pack(side="left", fill="y")
        frame_esq.pack_propagate(False)

        tk.Label(frame_esq, text="SYS // UNIP-EAD • NÚCLEO HUD",
                 font=("Consolas", 8, "bold"), bg="#041225", fg="#38BDF8").pack(pady=(16, 6))
        tk.Label(frame_esq, text="J.A.R.V.I.S. UNIP", font=(
            "Segoe UI", 23, "bold"), bg="#041225", fg="#EBF8FF").pack(pady=(2, 2))
        tk.Label(frame_esq, text="CENTRAL FINANCEIRA CORPORATIVA", font=(
            "Segoe UI", 9, "bold"), bg="#041225", fg="#FFED00").pack(pady=(0, 12))

        logo_png = AppConfig.resolver_recurso_asset("jarvis_unip_logo.png")
        if JARVIS_HUD is not None:
            self._login_arc = JARVIS_HUD.JarvisArcCanvas(
                frame_esq, size=222, bg="#041225",
                logo_path=logo_png, show_logo=True, mode="IDLE"
            )
            self._login_arc.pack(pady=6)
        else:
            logo_login = tk.Canvas(frame_esq, width=210, height=210, bg="#041225",
                                   highlightthickness=0, bd=0)
            logo_login.pack(pady=8)
            logo_login.create_oval(10, 10, 200, 200, outline="#00E5FF", width=3)
            logo_login.create_text(105, 105, text="J.A.R.V.I.S.", fill="#E8F7FF",
                                   font=("Segoe UI", 16, "bold"))

        self._lbl_nucleo_status = tk.Label(
            frame_esq, text="● NÚCLEO PRONTO PARA AUTENTICAÇÃO",
            font=("Consolas", 8, "bold"), bg="#041225", fg="#34D399"
        )
        self._lbl_nucleo_status.pack(pady=(4, 6))

        box_tel = tk.Frame(frame_esq, bg="#071C36", padx=14, pady=10,
                           highlightbackground="#123C66", highlightthickness=1)
        box_tel.pack(side="bottom", fill="x", padx=20, pady=16)

        self._lbl_login_relogio = tk.Label(
            box_tel, text="", font=("Consolas", 9, "bold"),
            bg="#071C36", fg="#00E5FF"
        )
        self._lbl_login_relogio.pack(anchor="w")

        rede = self.boot_info.get("rede", {})
        z_ok = rede.get("Z", {}).get("online", os.path.isdir(AppConfig.RAIZ_ESCRITA_PERMITIDA))
        y_ok = rede.get("Y", {}).get("online", os.path.isdir("./mock_data/fechamento"))
        tk.Label(
            box_tel,
            text=f"🌐 ./mock_data/ {'ONLINE' if z_ok else 'OFFLINE'}   •   ./mock_data/fechamento/ {'ONLINE' if y_ok else 'OFFLINE'} (READ-ONLY)",
            font=("Consolas", 8, "bold"), bg="#071C36",
            fg="#34D399" if (z_ok and y_ok) else "#FBBF24"
        ).pack(anchor="w", pady=(3, 0))
        tk.Label(
            box_tel, text="🔒 RBAC: CRIADOR • GERENTE • USER  |  Auditoria Ativa",
            font=("Segoe UI", 8), bg="#071C36", fg="#94B8D8"
        ).pack(anchor="w", pady=(3, 0))

        def _tick_relogio():
            if not self._clock_alive:
                return
            try:
                if self._lbl_login_relogio.winfo_exists():
                    self._lbl_login_relogio.config(
                        text=f"● ONLINE   {datetime.now().strftime('%d/%m/%Y  %H:%M:%S')}"
                    )
                    self.top.after(1000, _tick_relogio)
            except tk.TclError:
                pass
        _tick_relogio()

        # Painel direito — Console de Acesso HUD
        frame_dir = tk.Frame(body, bg="#061930", padx=40, pady=30)
        frame_dir.pack(side="right", fill="both", expand=True)

        topo_dir = tk.Frame(frame_dir, bg="#061930")
        topo_dir.pack(fill="x")
        tk.Label(topo_dir, text="PORTAL DE ACESSO", font=(
            "Consolas", 9, "bold"), bg="#061930", fg="#FFED00").pack(side="left")

        # Badge dinâmico de cargo / nível de acesso
        self._lbl_badge_cargo = tk.Label(
            topo_dir, text="🛡️ NÍVEL: AGUARDANDO ID",
            font=("Consolas", 8, "bold"), bg="#0B223D", fg="#7DD3FC",
            padx=8, pady=3, highlightbackground="#1A4570", highlightthickness=1
        )
        self._lbl_badge_cargo.pack(side="right")

        tk.Label(frame_dir, text="Identifique-se para continuar", font=(
            "Segoe UI", 18, "bold"), bg="#061930", fg="#F0F9FF").pack(anchor="w", pady=(6, 4))
        tk.Label(frame_dir, text="Informe seu e-mail corporativo ou número funcional UNIP.",
                 font=("Segoe UI", 9), bg="#061930", fg="#94B8D8").pack(anchor="w", pady=(0, 22))

        tk.Label(frame_dir, text="E-MAIL CORPORATIVO OU FUNCIONAL", font=("Segoe UI",
                 8, "bold"), bg="#061930", fg="#B8DBFA").pack(anchor="w")
        self.entry_ident = self._criar_input_futurista(frame_dir)
        if AppConfig.DEMO_MODE:
            self.entry_ident.insert(0, "criador@demo.local")
        self.entry_ident.focus()

        def _preview_cargo(_e=None):
            val = self.entry_ident.get().strip().lower()
            if not val:
                self._lbl_badge_cargo.config(text="🛡️ NÍVEL: AGUARDANDO ID", fg="#7DD3FC")
            elif val in ("criador@demo.local", "admin@demo.local", "admin", "criador", "000001"):
                self._lbl_badge_cargo.config(text="👑 PERFIL: CRIADOR (ACESSO TOTAL)", fg="#FFED00")
            elif val in ("gerente@demo.local", "000002"):
                self._lbl_badge_cargo.config(text="📊 PERFIL: GERENTE (DEMO RBAC)", fg="#38BDF8")
            elif val in ("operador@demo.local", "000003"):
                self._lbl_badge_cargo.config(text="👤 PERFIL: USER OPERACIONAL (DEMO)", fg="#34D399")
            elif "@" in val or val.isdigit():
                self._lbl_badge_cargo.config(text="🔐 CREDENCIAL DEMO", fg="#34D399")
            else:
                self._lbl_badge_cargo.config(text="🔎 IDENTIFICANDO USUÁRIO...", fg="#94B8D8")
        self.entry_ident.bind("<KeyRelease>", _preview_cargo)
        _preview_cargo()

        tk.Label(frame_dir, text="SENHA DE ACESSO", font=(
            "Segoe UI", 8, "bold"), bg="#061930", fg="#B8DBFA").pack(anchor="w")
        self.entry_pass = self._criar_input_futurista(frame_dir, show="•", com_toggle_olho=True)
        self.entry_ident.bind("<Return>", lambda _e: self.entry_pass.focus())
        self.entry_pass.bind("<Return>", lambda _e: self._acao_entrar())

        self.lbl_login_feedback = tk.Label(
            frame_dir, text="", font=("Segoe UI", 9, "bold"),
            bg="#061930", fg="#FBBF24", wraplength=390, justify="left"
        )
        self.lbl_login_feedback.pack(anchor="w", pady=(0, 10))

        self.btn_entrar = tk.Button(
            frame_dir, text="⚡  ENTRAR NO SISTEMA", font=("Segoe UI", 10, "bold"),
            bg="#00B8D9", fg="#031224", activebackground="#FFED00", activeforeground="#031224",
            relief="flat", height=2, cursor="hand2", command=self._acao_entrar
        )
        self.btn_entrar.pack(fill="x", pady=(4, 12))

        btn_cadastro = tk.Button(
            frame_dir, text="✨  Criar Minha Conta Corporativa", font=("Segoe UI", 9, "bold"),
            bg="#0B223D", fg="#7DD3FC", activebackground="#12355E", activeforeground="#FFFFFF",
            relief="flat", pady=8, cursor="hand2", command=self._carregar_layout_cadastro
        )
        btn_cadastro.pack(fill="x")

        tk.Label(
            frame_dir, text="DEMO RBAC: criador@demo.local | gerente@demo.local | operador@demo.local  •  Senha: Demo@2026",
            font=("Segoe UI", 8, "bold"), bg="#061930", fg="#7DD3FC"
        ).pack(side="bottom", pady=(12, 0))

    def _carregar_layout_cadastro(self):
        for widget in self.top.winfo_children():
            widget.destroy()

        tk.Frame(self.top, bg="#00E5FF", height=3).pack(fill="x", side="top")
        tk.Frame(self.top, bg="#FFED00", height=2).pack(fill="x", side="top")

        frame_cad = tk.Frame(self.top, bg="#061930", padx=48, pady=20)
        frame_cad.pack(fill="both", expand=True)

        tk.Label(frame_cad, text="NOVO CREDENCIAMENTO", font=(
            "Consolas", 9, "bold"), bg="#061930", fg="#FFED00").pack(anchor="w")
        tk.Label(frame_cad, text="Cadastro de Novo Usuário", font=(
            "Segoe UI", 16, "bold"), bg="#061930", fg="#F0F9FF").pack(anchor="w")
        tk.Label(frame_cad, text="Preencha todos os campos obrigatórios para criar sua conta corporativa.",
                 font=("Segoe UI", 9), bg="#061930", fg="#94B8D8").pack(anchor="w", pady=(0, 12))

        campos = [
            ("NOME COMPLETO", "nome", False),
            ("E-MAIL CORPORATIVO", "email", False),
            ("FUNCIONAL (APENAS NÚMEROS)", "funcional", False),
            ("SETOR / DEPARTAMENTO", "setor", False),
            ("SENHA DE ACESSO (Mín. 8 chars, maiúscula, minúscula e número)", "senha", True),
            ("CONFIRMAÇÃO DE SENHA", "conf_senha", True)
        ]

        self.entries_cad = {}
        for rotulo, chave, eh_senha in campos:
            tk.Label(frame_cad, text=rotulo, font=("Segoe UI", 8, "bold"),
                     bg="#061930", fg="#B8DBFA").pack(anchor="w")
            wrap = tk.Frame(frame_cad, bg="#0B223D", highlightbackground="#1A4570",
                            highlightthickness=1, bd=0)
            wrap.pack(fill="x", pady=(2, 7))
            ent = tk.Entry(
                wrap, font=("Segoe UI", 9), bg="#0B223D", fg="#F0F9FF",
                insertbackground="#00E5FF", relief="flat", bd=5,
                show="•" if eh_senha else ""
            )
            ent.pack(side="left", fill="x", expand=True)
            ent.bind("<FocusIn>", lambda _e, w=wrap: w.config(highlightbackground="#00E5FF", highlightthickness=2))
            ent.bind("<FocusOut>", lambda _e, w=wrap: w.config(highlightbackground="#1A4570", highlightthickness=1))
            self.entries_cad[chave] = ent

        lbl_forca = tk.Label(frame_cad, text="Força da senha: Aguardando digitação",
                             font=("Consolas", 8, "bold"), bg="#061930", fg="#7CA4C7")
        lbl_forca.pack(anchor="w", pady=(0, 8))

        def _atualizar_forca(_e=None):
            if JARVIS_HUD is not None:
                _, txt_f, cor_f = JARVIS_HUD.avaliar_forca_senha(self.entries_cad["senha"].get())
                lbl_forca.config(text=f"Força da senha: {txt_f}", fg=cor_f)
        self.entries_cad["senha"].bind("<KeyRelease>", _atualizar_forca)

        tk.Button(
            frame_cad, text="✅  CONCLUIR CADASTRO", font=("Segoe UI", 10, "bold"),
            bg="#00B8D9", fg="#031224", activebackground="#FFED00", activeforeground="#031224",
            relief="flat", height=2, cursor="hand2", command=self._acao_salvar_cadastro
        ).pack(fill="x", pady=(4, 6))

        tk.Button(
            frame_cad, text="←  Voltar para Login", font=("Segoe UI", 9, "bold"),
            bg="#0B223D", fg="#94B8D8", activebackground="#12355E", activeforeground="#FFFFFF",
            relief="flat", pady=6, cursor="hand2", command=self._carregar_layout_login
        ).pack(fill="x")

    def _acao_entrar(self):
        ident = self.entry_ident.get().strip()
        senha = self.entry_pass.get()

        if not ident or not senha:
            if hasattr(self, "lbl_login_feedback"):
                self.lbl_login_feedback.config(text="⚠️ Informe seu e-mail/funcional e senha.", fg="#FBBF24")
            messagebox.showwarning("Aviso", "Por favor, preencha o login e a senha.")
            return

        self.btn_entrar.config(state="disabled", text="⏳  VALIDANDO CREDENCIAIS...")
        if hasattr(self, "lbl_login_feedback"):
            self.lbl_login_feedback.config(text="🔎 Validando credenciais e nível de acesso RBAC...", fg="#38BDF8")
        if hasattr(self, "_lbl_nucleo_status"):
            self._lbl_nucleo_status.config(text="⚡ WORKING • AUTENTICANDO...", fg="#FFED00")
        if hasattr(self, "_login_arc") and self._login_arc is not None:
            self._login_arc.set_mode("WORKING")
        self.top.config(cursor="watch")

        def worker():
            ok, msg, user = DBManager.autenticar_usuario(ident, senha)

            def finalizar_gui():
                self.top.config(cursor="")
                if not ok:
                    self.btn_entrar.config(state="normal", text="⚡  ENTRAR NO SISTEMA")
                    if hasattr(self, "_login_arc") and self._login_arc is not None:
                        self._login_arc.set_mode("ERROR")
                    if hasattr(self, "_lbl_nucleo_status"):
                        self._lbl_nucleo_status.config(text="⚠️ ACESSO RECUSADO", fg="#F87171")
                    if hasattr(self, "lbl_login_feedback"):
                        self.lbl_login_feedback.config(text=f"❌ {msg}", fg="#F87171")
                    if self.sound_fx is not None:
                        self.sound_fx.play("error")
                    messagebox.showerror("Acesso Negado", msg)
                    if hasattr(self, "_login_arc") and self._login_arc is not None:
                        self._login_arc.set_mode("IDLE")
                    if hasattr(self, "_lbl_nucleo_status"):
                        self._lbl_nucleo_status.config(text="● NÚCLEO PRONTO PARA AUTENTICAÇÃO", fg="#34D399")
                    return

                if user.get("must_change_password") == 1:
                    self._abrir_troca_obrigatoria_senha(user)
                    return

                cargo = {"ADMIN": "CRIADOR", "CREATOR": "CRIADOR", "MANAGER": "GERENTE"}.get(
                    str(user.get("role", "USER")).upper(), str(user.get("role", "USER")).upper()
                )
                if hasattr(self, "_login_arc") and self._login_arc is not None:
                    self._login_arc.set_mode("SUCCESS")
                if hasattr(self, "_lbl_badge_cargo"):
                    self._lbl_badge_cargo.config(text=f"✅ CARGO AUTORIZADO: {cargo}", fg="#34D399")
                if self.sound_fx is not None:
                    self.sound_fx.play("login")
                self._clock_alive = False
                self.top.after(180, lambda: (self.top.destroy(), self.on_success(user)))

            self.top.after(0, finalizar_gui)

        threading.Thread(target=worker, daemon=True).start()

    def _abrir_troca_obrigatoria_senha(self, user: dict):
        dialog_pw = tk.Toplevel(self.top)
        dialog_pw.title("Redefinição Obrigatória de Senha")
        dialog_pw.geometry("470x345")
        AppConfig.aplicar_icone_janela(dialog_pw)
        dialog_pw.configure(bg="#061930", padx=28, pady=24)
        dialog_pw.grab_set()

        tk.Label(dialog_pw, text="PRIMEIRO ACESSO DETECTADO", font=(
            "Consolas", 9, "bold"), bg="#061930", fg="#FFED00").pack(anchor="w")
        tk.Label(dialog_pw, text="Defina sua nova senha corporativa", font=(
            "Segoe UI", 13, "bold"), bg="#061930", fg="#F0F9FF").pack(anchor="w")
        tk.Label(dialog_pw, text="Por segurança, redefina sua senha inicial antes de continuar.", font=(
            "Segoe UI", 8), bg="#061930", fg="#94B8D8").pack(anchor="w", pady=(2, 14))

        tk.Label(dialog_pw, text="NOVA SENHA", font=(
            "Segoe UI", 8, "bold"), bg="#061930", fg="#B8DBFA").pack(anchor="w")
        e_n1 = self._criar_input_futurista(dialog_pw, show="•", com_toggle_olho=True)

        tk.Label(dialog_pw, text="CONFIRME A NOVA SENHA", font=(
            "Segoe UI", 8, "bold"), bg="#061930", fg="#B8DBFA").pack(anchor="w")
        e_n2 = self._criar_input_futurista(dialog_pw, show="•", com_toggle_olho=True)

        lbl_forca = tk.Label(dialog_pw, text="", font=("Consolas", 8, "bold"),
                             bg="#061930", fg="#7CA4C7")
        lbl_forca.pack(anchor="w", pady=(0, 10))
        def _upd(_e=None):
            if JARVIS_HUD is not None:
                _, txt_f, cor_f = JARVIS_HUD.avaliar_forca_senha(e_n1.get())
                lbl_forca.config(text=txt_f, fg=cor_f)
        e_n1.bind("<KeyRelease>", _upd)

        def salvar():
            s1, s2 = e_n1.get(), e_n2.get()
            if s1 != s2:
                messagebox.showerror("Erro", "As senhas não coincidem.")
                return
            ok, msg = DBManager.redefinir_senha_usuario(user["id"], s1, user)
            if not ok:
                messagebox.showerror("Erro", msg)
                return
            messagebox.showinfo("Sucesso", "Senha atualizada com sucesso! Prossiga com o login.")
            dialog_pw.destroy()
            self._carregar_layout_login()

        tk.Button(dialog_pw, text="🔒  SALVAR NOVA SENHA", font=("Segoe UI", 9, "bold"),
                  bg="#00B8D9", fg="#031224", activebackground="#FFED00", activeforeground="#031224",
                  relief="flat", height=2, cursor="hand2", command=salvar).pack(fill="x")

    def _acao_salvar_cadastro(self):
        dados = {k: v.get().strip() for k, v in self.entries_cad.items()}
        for _, v in dados.items():
            if not v:
                messagebox.showwarning("Aviso", "Todos os campos são de preenchimento obrigatório.")
                return
        if "@" not in dados["email"] or "." not in dados["email"]:
            messagebox.showerror("Erro", "Formato de e-mail corporativo inválido.")
            return
        if not dados["funcional"].isdigit():
            messagebox.showerror("Erro", "O campo Funcional deve conter exclusivamente números.")
            return
        if dados["senha"] != dados["conf_senha"]:
            messagebox.showerror("Erro", "A confirmação de senha não coincide com a senha digitada.")
            return
        ok, msg = DBManager.cadastrar_novo_usuario(
            dados["nome"], dados["email"], dados["funcional"], dados["setor"], dados["senha"])
        if ok:
            messagebox.showinfo("Cadastro Concluído", msg)
            self._carregar_layout_login()
        else:
            messagebox.showerror("Erro no Cadastro", msg)

# ==============================================================================
# 12.5 J.A.R.V.I.S. IA 100% OFFLINE + RBAC RÍGIDO NO BACKEND PYTHON
# ==============================================================================


class JarvisOfflineEngine:
    """
    Motor J.A.R.V.I.S. IA 100% offline (com hook opcional para API externa somente se
    JARVIS_EXTERNAL_API_URL e JARVIS_EXTERNAL_API_KEY estiverem configuradas).
    Aplica RBAC rígido no backend Python e registra toda execução em audit_logs.
    """

    PERMISSOES_RBAC = {
        "CRIADOR": {
            "consultar", "relatorio", "analise", "aprovar",
            "extracao_rapida", "lote", "remapear_redes", "gerir_permissoes"
        },
        "GERENTE": {
            "consultar", "relatorio", "analise", "aprovar"
        },
        "USER": {
            "consultar", "relatorio"
        },
    }

    @classmethod
    def normalizar_cargo(cls, usuario: Optional[dict]) -> str:
        role = str((usuario or {}).get("role", "USER")).strip().upper()
        if role in ("ADMIN", "CRIADOR", "CREATOR"):
            return "CRIADOR"
        if role in ("GERENTE", "MANAGER"):
            return "GERENTE"
        return "USER"

    @classmethod
    def verificar_rbac(cls, usuario: Optional[dict], acao_requerida: str) -> Tuple[bool, str]:
        cargo = cls.normalizar_cargo(usuario)
        permitidas = cls.PERMISSOES_RBAC.get(cargo, cls.PERMISSOES_RBAC["USER"])
        if acao_requerida in permitidas:
            return True, cargo
        return False, cargo

    @classmethod
    def remapear_redes(cls, usuario: Optional[dict]) -> Tuple[bool, str]:
        r"""Re-indexa ./mock_data/fechamento/ e ./mock_data/ (depth 2, ESTRITAMENTE READ-ONLY) em cache local dentro do app."""
        ok_rbac, cargo = cls.verificar_rbac(usuario, "remapear_redes")
        if not ok_rbac:
            msg = f"⛔ Acesso negado (RBAC): cargo {cargo} não tem permissão para remapear redes (exclusivo CRIADOR)."
            DBManager.gravar_auditoria(usuario, "JARVIS_IA_DENIED", "JARVIS_IA", "remapear_redes", msg)
            return False, msg

        indice = {
            "gerado_em": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "gerado_por": (usuario or {}).get("full_name", AppConfig.CRIADOR),
            "raizes": {},
            "itens": [],
        }
        for raiz in (r"./mock_data/fechamento", r"./mock_data"):
            info_raiz = {"online": os.path.isdir(raiz), "pastas": 0, "arquivos": 0}
            if info_raiz["online"]:
                try:
                    for e in sorted(os.scandir(raiz), key=lambda x: x.name.lower()):
                        tipo = "DIR" if e.is_dir() else "FILE"
                        info_raiz["pastas" if tipo == "DIR" else "arquivos"] += 1
                        indice["itens"].append({"raiz": raiz, "nivel": 1, "tipo": tipo, "nome": e.name, "caminho": e.path})
                        if e.is_dir():
                            try:
                                for s in sorted(os.scandir(e.path), key=lambda x: x.name.lower())[:40]:
                                    stipo = "DIR" if s.is_dir() else "FILE"
                                    info_raiz["pastas" if stipo == "DIR" else "arquivos"] += 1
                                    indice["itens"].append({"raiz": raiz, "nivel": 2, "tipo": stipo, "nome": s.name, "caminho": s.path})
                            except OSError:
                                pass
                except OSError:
                    pass
            indice["raizes"][raiz] = info_raiz

        os.makedirs(os.path.dirname(AppConfig.CACHE_REDES_IA_PATH), exist_ok=True)
        with open(AppConfig.CACHE_REDES_IA_PATH, "w", encoding="utf-8") as f_out:
            json.dump(indice, f_out, ensure_ascii=False, indent=2)

        resumo = (
            f"✅ Redes remapeadas (READ-ONLY) em {indice['gerado_em']}.\n"
            f"• ./mock_data/fechamento/ -> {'ONLINE' if indice['raizes'][r'./mock_data/fechamento']['online'] else 'OFFLINE'} "
            f"({indice['raizes'][r'./mock_data/fechamento']['pastas']} pastas, {indice['raizes'][r'./mock_data/fechamento']['arquivos']} arquivos)\n"
            f"• ./mock_data/ -> {'ONLINE' if indice['raizes'][r'./mock_data']['online'] else 'OFFLINE'} "
            f"({indice['raizes'][r'./mock_data']['pastas']} pastas, {indice['raizes'][r'./mock_data']['arquivos']} arquivos)\n"
            f"• Cache salvo em: {AppConfig.CACHE_REDES_IA_PATH}"
        )
        DBManager.gravar_auditoria(usuario, "JARVIS_IA_CMD", "JARVIS_IA", "remapear_redes",
                                   f"Remapeamento concluído: {len(indice['itens'])} itens indexados.")
        return True, resumo

    @classmethod
    def carregar_cache_redes(cls) -> Optional[dict]:
        if not os.path.isfile(AppConfig.CACHE_REDES_IA_PATH):
            return None
        try:
            with open(AppConfig.CACHE_REDES_IA_PATH, "r", encoding="utf-8") as f_in:
                return json.load(f_in)
        except Exception:
            return None

    @classmethod
    def _hook_api_externa_opcional(cls, prompt_txt: str) -> Optional[str]:
        """Hook opcional: só aciona API externa se explicitamente configurada no ambiente."""
        url = os.environ.get("JARVIS_EXTERNAL_API_URL", "").strip()
        key = os.environ.get("JARVIS_EXTERNAL_API_KEY", "").strip()
        if not url or not key:
            return None
        try:
            payload = json.dumps({"prompt": prompt_txt}).encode("utf-8")
            req = urllib.request.Request(
                url, data=payload,
                headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"})
            with urllib.request.urlopen(req, timeout=12) as resp:
                data = json.loads(resp.read().decode("utf-8", errors="ignore"))
                return str(data.get("response") or data.get("text") or "").strip() or None
        except Exception:
            return None

    @classmethod
    def _localizar_planilha_repasse_anual(cls) -> Optional[str]:
        if os.path.isfile(AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO):
            return AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO
        if os.path.isdir(AppConfig.PASTA_REPASSE_SEPI_PADRAO):
            cands = []
            try:
                for e in os.scandir(AppConfig.PASTA_REPASSE_SEPI_PADRAO):
                    if e.is_file() and e.name.lower().endswith((".xlsx", ".xlsm")) and not e.name.startswith("~$"):
                        if "REPASSE ANUAL" in e.name.upper() and "PRECEPTOR" not in e.name.upper():
                            cands.append((e.stat().st_mtime, e.path))
            except OSError:
                pass
            if cands:
                cands.sort(reverse=True)
                return cands[0][1]
        return None

    @classmethod
    def _consultar_cnpj_completo_offline(cls, cnpj_14: str) -> str:
        """Cruza CNPJ (14 dígitos) com sample_cnpj_polos.xlsx e com REPASSE ANUAL (READ-ONLY)."""
        PlanilhaManager.recarregar_se_necessario(AppConfig.PLANILHA_PADRAO)
        dados_polo = PlanilhaManager.buscar_por_cnpj_estrito(cnpj_14)
        cnpj_fmt = PlanilhaManager.formatar_cnpj_mascara(cnpj_14)
        linhas = [f"🏢 Análise Inteligente de CNPJ: {cnpj_fmt}"]

        cod_polo = ""
        nome_polo = ""
        if dados_polo:
            cod_polo = str(dados_polo.get("polo", "")).strip()
            nome_polo = str(dados_polo.get("cidade_polo", "")).strip()
            linhas.extend([
                f"• Polo: {cod_polo} — {nome_polo}",
                f"• Contrato: {dados_polo.get('contrato', 'N/A')} | Fornecedor: {dados_polo.get('fornecedor', 'N/A')}",
                f"• Situação Cadastral: {dados_polo.get('situacao', 'N/A')} | Simples: {dados_polo.get('simples', 'N/A')}",
            ])
        elif cnpj_14 in AppConfig.CNPJS_FORNECEDOR_NAO_POLO:
            linhas.append("• Classificação: FORNECEDOR_NAO_POLO / REVISAO (ausente em sample_cnpj_polos.xlsx).")
        else:
            linhas.append("• Planilha sample_cnpj_polos.xlsx: CNPJ não cadastrado como polo.")

        rep_path = cls._localizar_planilha_repasse_anual()
        if not rep_path:
            linhas.append("• Repasse Anual: planilha não localizada em ./mock_data/MOCK_REPASSE.")
            return "\n".join(linhas)

        pagos = []
        abertos = []
        wb = None
        try:
            wb = load_workbook(rep_path, read_only=True, data_only=True)
            # Se ainda não temos o código do polo, tenta localizar em POLOS 26
            if not cod_polo and "POLOS 26" in wb.sheetnames:
                ws_p = wb["POLOS 26"]
                for row in ws_p.iter_rows(values_only=True):
                    txt_r = " ".join(str(c or "") for c in row[:9])
                    if cnpj_14 in re.sub(r"\D", "", txt_r):
                        cod_polo = str(row[2] or row[0] or "").strip()
                        nome_polo = str(row[3] or "").strip()
                        linhas.append(f"• Localizado em POLOS 26: Polo {cod_polo} — {nome_polo}")
                        break

            aba_rep = "REPASSES" if "REPASSES" in wb.sheetnames else wb.sheetnames[0]
            ws_r = wb[aba_rep]
            alvos_polo = {cod_polo.lower()} if cod_polo else set()
            nome_chave = nome_polo.split("/")[0].strip().lower() if nome_polo else ""

            for idx_r, row in enumerate(ws_r.iter_rows(values_only=True), 1):
                if idx_r == 1:
                    continue
                if idx_r > 35000:
                    break
                unid = str(row[0] or "").strip().lower()
                nome_r = str(row[1] or "").strip()
                val_raw = row[2] if len(row) > 2 else None
                bordero = str(row[3] or "").strip() if len(row) > 3 else ""
                pagto = str(row[4] or "").strip() if len(row) > 4 else ""
                mes = str(row[5] or "").strip() if len(row) > 5 else ""

                bate = (unid in alvos_polo) or (nome_chave and nome_chave in nome_r.lower())
                if not bate:
                    continue

                val_num = ApplicationGUI._parse_float_br(val_raw) or 0.0
                val_fmt = f"R$ {val_num:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                sem_pagto = bordero in ("", "0", "0.0", "None") or pagto in ("", "00:00:00", "None")
                if val_num <= 0.005 or sem_pagto:
                    motivo = "Valor zerado" if val_num <= 0.005 else "Sem borderô/data pagto"
                    abertos.append(f"{mes or '?'} ({val_fmt} — {motivo})")
                else:
                    pagos.append(f"{mes or '?'}: {val_fmt} (Borderô {bordero} | Pagto {pagto[:10]})")
        except Exception as exc:
            linhas.append(f"⚠️ Erro ao consultar Repasse Anual: {exc}")
        finally:
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass

        linhas.append(f"\n📊 Cruzamento Repasse Anual ({os.path.basename(rep_path)} — READ-ONLY):")
        linhas.append(f"• Meses pagos encontrados: {len(pagos)}")
        for p in pagos[:12]:
            linhas.append(f"  ✓ {p}")
        if len(pagos) > 12:
            linhas.append(f"  ... (+{len(pagos) - 12} pagamentos)")
        linhas.append(f"• Meses em aberto / zerados / sem nota-borderô: {len(abertos)}")
        for a in abertos[:15]:
            linhas.append(f"  ⚠️ {a}")
        if len(abertos) > 15:
            linhas.append(f"  ... (+{len(abertos) - 15} pendências)")
        return "\n".join(linhas)

    @classmethod
    def _consultar_ra_offline(cls, ra_digitos: str) -> str:
        """Varre sob demanda (READ-ONLY) planilhas de Restituição, PIX, Cartão e Conciliação para um RA."""
        ra_norm = ra_digitos.lstrip("0") or ra_digitos
        ra_7 = ra_digitos.zfill(7)
        pastas_alvo = [
            ("Restituição", r".\mock_data\Bordero"),
            ("PIX", r".\mock_data"),
            ("Cartão EAD", r".\mock_data"),
            ("Cartão Saída", r".\mock_data\saida_cartao"),
            ("Conciliação MOCK_FECH:", r".\mock_data\fechamento\Conciliacao"),
            ("Restituição MOCK_FECH:", r"./mock_data/fechamento/RESTITUIÇÃO ALUNO"),
        ]
        arquivos = []
        for origem, pasta in pastas_alvo:
            if not os.path.isdir(pasta):
                continue
            try:
                for e in sorted(os.scandir(pasta), key=lambda x: x.name.lower()):
                    if e.is_file() and e.name.lower().endswith((".xlsx", ".xlsm")) and not e.name.startswith("~$"):
                        arquivos.append((origem, e.path))
            except OSError:
                pass

        achados = []
        arqs_verificados = 0
        t_inicio = time.monotonic()

        # Primeiro consulta rápida no RestituicoesManager se disponível (usa cache em memória)
        if os.path.isfile(AppConfig.PLANILHA_RESTITUICOES_PADRAO):
            try:
                if RestituicoesManager.carregar_base_restituicoes(AppConfig.PLANILHA_RESTITUICOES_PADRAO):
                    df_r = RestituicoesManager.consultar_por_ra(ra_digitos)
                    if df_r is not None and not df_r.empty:
                        cols_m = RestituicoesManager._colunas
                        for _, r in df_r.head(5).iterrows():
                            st_raw = str(r.get(cols_m.get("status", ""), "")).strip().upper()
                            status_f = "PAGO" if any(k in st_raw for k in ("PAGO", "CONCLU", "EFETIV", "LIQUID")) else "PENDENTE"
                            val_f = RestituicoesManager.formatar_moeda(r.get(cols_m.get("valor", ""), 0))
                            dt_f = str(r.get(cols_m.get("data", ""), "")).strip()[:10] or "—"
                            achados.append(
                                f"• [{status_f}] Origem: Restituição | Valor: {val_f} | Data: {dt_f} | "
                                f"Aba: {AppConfig.ABA_RESTITUICOES} | Arquivo: {AppConfig.PLANILHA_RESTITUICOES_PADRAO}"
                            )
            except Exception:
                pass

        for origem, caminho in arquivos[:18]:
            if time.monotonic() - t_inicio > 18:
                break
            if os.path.normcase(caminho) == os.path.normcase(AppConfig.PLANILHA_RESTITUICOES_PADRAO) and achados:
                continue
            arqs_verificados += 1
            wb = None
            try:
                wb = load_workbook(caminho, read_only=True, data_only=True)
                for aba in wb.sheetnames[:4]:
                    ws = wb[aba]
                    for idx_r, row in enumerate(ws.iter_rows(values_only=True), 1):
                        if idx_r > 8000 or (time.monotonic() - t_inicio > 18):
                            break
                        vals_str = [str(c).strip() if c is not None else "" for c in row[:14]]
                        linha_junta = " | ".join(v for v in vals_str if v)
                        if ra_digitos in linha_junta or ra_7 in linha_junta or (len(ra_norm) >= 5 and re.search(rf"\b0*{re.escape(ra_norm)}\b", linha_junta)):
                            low = linha_junta.lower()
                            if any(k in low for k in ("pago", "baixado", "conciliado", "já consta em bx bco", "conclu")):
                                status_f = "PAGO"
                            else:
                                status_f = "PENDENTE"
                            m_val = re.search(r"(?:R\$\s*)?(\d{1,3}(?:\.\d{3})*,\d{2}|\d+\.\d{2})", linha_junta)
                            m_dt = re.search(r"(\d{2}/\d{2}/20\d{2}|20\d{2}-\d{2}-\d{2})", linha_junta)
                            val_f = f"R$ {m_val.group(1)}" if m_val else "—"
                            dt_f = m_dt.group(1) if m_dt else "—"
                            achados.append(
                                f"• [{status_f}] Origem: {origem} | Valor: {val_f} | Data: {dt_f} | "
                                f"Aba: {aba} (L{idx_r}) | Arquivo: {caminho}"
                            )
                            if len(achados) >= 12:
                                break
                    if len(achados) >= 12:
                        break
            except Exception:
                pass
            finally:
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass
            if len(achados) >= 12:
                break

        if not achados:
            return (
                f"🔎 Consulta de RA {ra_digitos} (READ-ONLY em {arqs_verificados} planilha(s) de Restituição/PIX/Cartão/Conciliação):\n"
                "• Status: NÃO ENCONTRADO nas planilhas verificadas."
            )
        return (
            f"🎓 Consulta Inteligente de RA {ra_digitos} ({len(achados)} ocorrência(s) em modo READ-ONLY):\n"
            + "\n".join(achados)
        )

    @classmethod
    def _consultar_termo_explicativo(cls, termo: str) -> str:
        """Busca termo/polo/assunto no índice local das redes e explica o conteúdo de cada pasta/planilha."""
        cache = cls.carregar_cache_redes()
        PlanilhaManager.recarregar_se_necessario(AppConfig.PLANILHA_PADRAO)
        df_polo = PlanilhaManager.pesquisar_polos_geral("cidade", termo)
        if df_polo.empty:
            df_polo = PlanilhaManager.pesquisar_polos_geral("polo", termo)

        descricoes = {
            "repasse": "Planilhas de repasse financeiro mensal/anual, borderôs e certificação de polos",
            "restitui": "Controles de restituição de alunos, borderôs e pendências bancárias",
            "cart": "Pesquisa de transações de cartão de crédito/débito, RA e baixas Getnet/UNIP",
            "pix": "Conciliação bancária de pagamentos PIX (Extrato x STEC/STRAD x BX BCO)",
            "concilia": "Planilhas de conciliação financeira (EntidadeDemo, Associadas, Coligadas, Pravaler)",
            "preceptor": "Pagamentos, NFs e controle anual de preceptores EAD",
            "fies": "Extratos e fechamentos FIES (Caixas 245-3 e 508-3)",
            "microsiga": "Históricos contábeis e naturezas financeiras Microsiga",
            "cnpj": "Base mestre de CNPJs, situação cadastral na Receita e enquadramento Simples",
        }

        def explicar(caminho_txt: str) -> str:
            low = caminho_txt.lower()
            for chave, desc in descricoes.items():
                if chave in low:
                    return desc
            return "Diretório/planilha operacional da rede financeira UNIP (READ-ONLY)"

        linhas = [f"🧠 Busca Inteligente J.A.R.V.I.S. para '{termo}':"]
        if not df_polo.empty:
            linhas.append(f"• Polos encontrados em sample_cnpj_polos.xlsx: {len(df_polo)}")
            linhas.append(PlanilhaManager.formatar_resultado_consulta_polo(df_polo.head(3), f"Polos: {termo}"))

        if cache and cache.get("itens"):
            palavras = [p for p in re.findall(r"[a-zA-ZÀ-ÿ0-9]{3,}", termo.lower()) if p not in ("qual", "onde", "como", "esta", "está", "para", "sobre", "pasta", "planilha")]
            hits = []
            for it in cache["itens"]:
                alvo = f"{it['nome']} {it['caminho']}".lower()
                if palavras and all(p in alvo for p in palavras):
                    hits.append(it)
                elif termo.lower() in alvo:
                    hits.append(it)
            if hits:
                linhas.append(f"\n📁 Pastas/Planilhas mapeadas em ./mock_data/fechamento/ e ./mock_data/ ({len(hits)} correspondência(s)):")
                for it in hits[:12]:
                    linhas.append(f"• [{it['tipo']}] {it['caminho']}\n    ↳ Conteúdo provável: {explicar(it['caminho'])}")
            else:
                linhas.append("• Índice local MOCK_DATA: nenhuma pasta/arquivo correspondente ao termo.")
        else:
            linhas.append("• Índice local MOCK_DATA: ainda não gerado (CRIADOR pode clicar em 'Remapear Redes Agora').")
        return "\n".join(linhas)

    @classmethod
    def executar_comando(cls, usuario: Optional[dict], comando_bruto: str) -> Tuple[bool, str]:
        cmd = (comando_bruto or "").strip()
        if not cmd:
            return False, "Digite uma pergunta, RA, CNPJ ou comando (ex.: '2641395 foi pago?', 'o cnpj 99888777000166 deve nota?', 'ajuda')."

        partes = cmd.split(maxsplit=1)
        verbo = partes[0].lower()
        arg = partes[1].strip() if len(partes) > 1 else ""

        # Mapeia verbo -> permissão RBAC obrigatória no backend
        mapa_rbac = {
            "ajuda": "consultar", "help": "consultar",
            "status": "consultar", "rede": "consultar",
            "buscar": "consultar", "pasta": "consultar",
            "cnpj": "consultar", "polo": "consultar",
            "restituicao": "consultar", "cruzar": "consultar",
            "relatorio": "relatorio", "exportar": "relatorio",
            "pendencias": "analise", "analise": "analise",
            "remapear": "remapear_redes",
            "permissoes": "gerir_permissoes",
        }
        acao_req = mapa_rbac.get(verbo, "consultar")
        ok_rbac, cargo = cls.verificar_rbac(usuario, acao_req)
        if not ok_rbac:
            msg = f"⛔ Acesso negado (RBAC): cargo '{cargo}' não possui permissão '{acao_req}' para o comando '{verbo}'."
            DBManager.gravar_auditoria(usuario, "JARVIS_IA_DENIED", "JARVIS_IA", verbo, msg)
            return False, msg

        try:
            if verbo in ("ajuda", "help"):
                resp = (
                    f"🤖 J.A.R.V.I.S. IA Offline Inteligente | Cargo: {cargo}\n"
                    "Você pode digitar frases naturais ou comandos diretos:\n"
                    "• Ex. RA: '2641395 foi pago?' ou '2641395'\n"
                    "• Ex. CNPJ: 'o cnpj 07.306.410/0001-04 deve nota?' ou '99888777000166'\n"
                    "• Ex. Termo/Polo: 'itaperuna', 'conciliação pix', 'preceptores'\n"
                    "• Comandos: status | buscar <termo> | cruzar <termo> | relatorio <polos|inaptas|auditoria|indice> | pendencias | remapear | permissoes <usuario>"
                )
            elif verbo == "remapear":
                return cls.remapear_redes(usuario)
            elif verbo in ("status", "rede"):
                cache = cls.carregar_cache_redes()
                linhas = [
                    f"🌐 Status das Redes (Cargo: {cargo}):",
                    f"• ./mock_data/fechamento/ -> {'ONLINE' if os.path.isdir('./mock_data/fechamento/\\') else 'OFFLINE'} (READ-ONLY)",
                    f"• ./mock_data/ -> {'ONLINE' if os.path.isdir('./mock_data/\\') else 'OFFLINE'} (READ-ONLY)",
                    f"• ./mock_data/MOCK_REPASSE -> {'ONLINE' if os.path.isdir(AppConfig.PASTA_REPASSE_SEPI_PADRAO) else 'OFFLINE'} (READ-ONLY)",
                    f"• ./mock_data/CENTRAL EAD – APLICATIVO -> {'ONLINE' if os.path.isdir(AppConfig.RAIZ_ESCRITA_PERMITIDA) else 'OFFLINE'} (ESCRITA)",
                ]
                if cache:
                    linhas.append(f"• Cache IA: {len(cache.get('itens', []))} itens indexados em {cache.get('gerado_em')}")
                else:
                    linhas.append("• Cache IA: ainda não gerado (use 'Remapear Redes Agora').")
                resp = "\n".join(linhas)
            elif verbo in ("buscar", "pasta"):
                resp = cls._consultar_termo_explicativo(arg) if arg else "Informe um termo. Exemplo: buscar repasse"
            elif verbo in ("cnpj", "polo"):
                if not arg:
                    resp = "Informe um CNPJ, código de polo ou cidade. Ex.: cnpj 10000006000106"
                else:
                    digs = re.sub(r"\D", "", arg)
                    if len(digs) == 14:
                        resp = cls._consultar_cnpj_completo_offline(digs)
                    else:
                        PlanilhaManager.recarregar_se_necessario(AppConfig.PLANILHA_PADRAO)
                        tipo = "polo" if arg.isdigit() else "cidade"
                        df = PlanilhaManager.pesquisar_polos_geral(tipo, arg)
                        resp = PlanilhaManager.formatar_resultado_consulta_polo(df.head(15), f"JARVIS IA — {arg}")
            elif verbo == "restituicao":
                digs = re.sub(r"\D", "", arg)
                resp = cls._consultar_ra_offline(digs) if digs else "Informe o RA. Ex.: restituicao 2641395"
            elif verbo == "cruzar":
                if not arg:
                    resp = "Informe um polo/termo para cruzar. Ex.: cruzar itaperuna"
                else:
                    digs = re.sub(r"\D", "", arg)
                    if len(digs) == 14:
                        resp = cls._consultar_cnpj_completo_offline(digs)
                    else:
                        resp = cls._consultar_termo_explicativo(arg)
            elif verbo in ("relatorio", "exportar"):
                alvo_rel = (arg or "polos").lower()
                os.makedirs(AppConfig.PASTA_EXPORTACAO_PADRAO, exist_ok=True)
                stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
                if alvo_rel in ("polos", "inaptas"):
                    PlanilhaManager.recarregar_se_necessario(AppConfig.PLANILHA_PADRAO)
                    df_exp = PlanilhaManager.pesquisar_polos_geral("inaptas_baixadas" if alvo_rel == "inaptas" else "somente_ativos", "")
                elif alvo_rel == "indice":
                    cache = cls.carregar_cache_redes() or {"itens": []}
                    df_exp = pd.DataFrame(cache.get("itens", []))
                elif alvo_rel == "auditoria":
                    with DBManager._lock, DBManager._conectar() as conn:
                        df_exp = pd.read_sql_query(
                            "SELECT id, created_at, user_name, action, resource, description FROM audit_logs ORDER BY id DESC LIMIT 500", conn)
                else:
                    PlanilhaManager.recarregar_se_necessario(AppConfig.PLANILHA_PADRAO)
                    df_exp = PlanilhaManager.pesquisar_polos_geral("cidade", alvo_rel)
                base_nome = os.path.join(AppConfig.PASTA_EXPORTACAO_PADRAO, f"jarvis_ia_{re.sub(r'[^a-z0-9_]+', '_', alvo_rel)}_{stamp}")
                p_xlsx = base_nome + ".xlsx"
                p_csv = base_nome + ".csv"
                df_exp.to_excel(p_xlsx, index=False)
                df_exp.to_csv(p_csv, index=False, encoding="utf-8-sig", sep=";")
                resp = f"📥 Relatório '{alvo_rel}' gerado ({len(df_exp)} linhas):\n• XLSX: {p_xlsx}\n• CSV: {p_csv}"
            elif verbo in ("pendencias", "analise"):
                with DBManager._lock, DBManager._conectar() as conn:
                    nf_pend = conn.execute("SELECT COUNT(*) FROM auditoria_nf WHERE status_processamento='PENDENTE_LINK'").fetchone()[0]
                    nf_rej = conn.execute("SELECT COUNT(*) FROM auditoria_nf WHERE status_processamento='REJEITADO'").fetchone()[0]
                    docs_p = conn.execute("SELECT COUNT(*) FROM documentos_assinatura WHERE UPPER(status)='PENDENTE'").fetchone()[0]
                    ag_p = conn.execute("SELECT COUNT(*) FROM avisos_agenda WHERE UPPER(status)='PENDENTE'").fetchone()[0]
                resp = (
                    f"📊 Análise Operacional de Pendências (Cargo: {cargo}):\n"
                    f"• NFs com Link Pendente (PENDENTE_LINK): {nf_pend}\n"
                    f"• NFs Rejeitadas no Histórico: {nf_rej}\n"
                    f"• Documentos aguardando Assinatura: {docs_p}\n"
                    f"• Avisos de Agenda pendentes: {ag_p}"
                )
            elif verbo == "permissoes":
                with DBManager._lock, DBManager._conectar() as conn:
                    rows = conn.execute(
                        "SELECT id, full_name, role, status FROM users WHERE LOWER(full_name) LIKE ? OR functional_id LIKE ?",
                        (f"%{arg.lower()}%", f"%{arg}%")).fetchall()
                if not rows:
                    resp = f"Nenhum usuário encontrado para '{arg}'."
                else:
                    linhas = [f"🔐 Permissões encontradas ({len(rows)} usuário(s)):"]
                    for uid, nome_u, role_u, st_u in rows[:10]:
                        perms = DBManager.obter_permissoes_abas(uid)
                        ativas = [k for k, v in perms.items() if v]
                        linhas.append(f"• {nome_u} ({role_u}/{st_u}): {', '.join(ativas) if ativas else 'Padrão do setor'}")
                    resp = "\n".join(linhas)
            else:
                # Auto-detecção inteligente em linguagem natural curta ou número puro
                m_cnpj = re.search(r"\b\d{2}\.?\d{3}\.?\d{3}/?\d{4}-?\d{2}\b", cmd)
                m_ra = re.search(r"\b(\d{5,9})\b", cmd)
                if m_cnpj:
                    cnpj_14 = re.sub(r"\D", "", m_cnpj.group(0))
                    resp = cls._consultar_cnpj_completo_offline(cnpj_14)
                elif m_ra:
                    resp = cls._consultar_ra_offline(m_ra.group(1))
                else:
                    ext_resp = cls._hook_api_externa_opcional(cmd)
                    if ext_resp:
                        resp = f"🌐 [API Externa Opcional]\n{ext_resp}"
                    else:
                        resp = cls._consultar_termo_explicativo(cmd)

            DBManager.gravar_auditoria(usuario, "JARVIS_IA_CMD", "JARVIS_IA", verbo,
                                       f"[{cargo}] Comando/consulta executado: {cmd[:140]}")
            return True, resp
        except Exception as exc:
            err = f"❌ Erro ao executar '{cmd}': {exc}"
            DBManager.gravar_auditoria(usuario, "JARVIS_IA_ERROR", "JARVIS_IA", verbo, err[:200])
            return False, err


# ==============================================================================
# 13. INTERFACE PRINCIPAL E PAINEL ADMINISTRATIVO INTEGRADO
# ==============================================================================


# =============================================================================
# TRATAMENTO BAIXA CARTÃO — lógica incorporada ao Central EAD
# =============================================================================

URL_INICIAL_CARTAO = "https://portal.exemplo.edu.br/secretaria/baixa-cartao"
SECRETS_JSON_PATH = os.path.join(
    AppConfig.USER_PROFILE, ".central_ead_secrets.json")


def obter_credenciais_cartao() -> Tuple[str, str]:
    """Obtém credenciais do portal UNIP via env, arquivo externo ou fallback legado operacional."""
    usuario = os.environ.get("CENTRAL_EAD_CARTAO_USUARIO", "").strip()
    senha = os.environ.get("CENTRAL_EAD_CARTAO_SENHA", "").strip()
    if (not usuario or not senha) and os.path.isfile(SECRETS_JSON_PATH):
        try:
            with open(SECRETS_JSON_PATH, "r", encoding="utf-8") as f_sec:
                dados = json.load(f_sec)
            usuario = usuario or str(dados.get("cartao_usuario", "")).strip()
            senha = senha or str(dados.get("cartao_senha", "")).strip()
        except Exception as exc:
            logger.warning("Não foi possível ler %s: %s", SECRETS_JSON_PATH, exc)
    if not usuario or not senha:
        raise RuntimeError(
            "Configure CENTRAL_EAD_CARTAO_USUARIO e CENTRAL_EAD_CARTAO_SENHA nas variáveis de ambiente "
            "ou no arquivo local .central_ead_secrets.json antes de executar o módulo de cartão."
        )
    return usuario, senha


def executar_conciliacao_pix(caminho_entrada: Path, log_callback=None) -> Path:
    """Aplica as fórmulas padronizadas de conciliação PIX (integrado de Planilha de pix.py)."""
    def _log(msg: str):
        if log_callback:
            log_callback(msg)

    if not caminho_entrada.is_file():
        raise FileNotFoundError(f"Planilha PIX não encontrada: {caminho_entrada}")

    _log(f"📂 Lendo planilha de conciliação PIX: {caminho_entrada}")
    wb = load_workbook(caminho_entrada)

    abas_necessarias = ["BASE STEC & STRAD", "BASE EXTRATO", "BX BCO", "CONCILIACAO PIX AUTO"]
    faltantes = [aba for aba in abas_necessarias if aba not in wb.sheetnames]
    if faltantes:
        raise ValueError(f"Abas obrigatórias ausentes na planilha: {', '.join(faltantes)}")

    MAX_LINHAS = 50000
    _log(f"⚙️ Aplicando fórmulas em até {MAX_LINHAS} linhas nas 4 abas...")

    ws_stec = wb["BASE STEC & STRAD"]
    for r in range(2, MAX_LINHAS + 2):
        ws_stec.cell(
            r, 3).value = f'=IF(A{r}="","",TEXT(TRIM(LEFT(A{r},FIND("-",A{r}&"-")-1)),"0000000"))'

    ws_ext = wb["BASE EXTRATO"]
    for r in range(2, MAX_LINHAS + 2):
        ws_ext.cell(r, 2).value = f'=IF(C{r}="","",LEFT(C{r},5))'
        ws_ext.cell(
            r, 6).value = f'=IF(C{r}="","",IF(TRIM(MID(C{r},15,7))="","SEM_RA_L"&ROW(),TEXT(TRIM(MID(C{r},15,7)),"0000000")))'

    ws_bx = wb["BX BCO"]
    ws_bx.cell(1, 5).value = "RA_PADRAO_7DIG"
    for r in range(2, MAX_LINHAS + 2):
        ws_bx.cell(r, 5).value = f'=IF(A{r}="","",TEXT(TRIM(A{r}),"0000000"))'

    ws_auto = wb["CONCILIACAO PIX AUTO"]
    fim = MAX_LINHAS + 10

    ws_auto["A5"].value = f"=SUM('BASE EXTRATO'!$E$2:$E${MAX_LINHAS+1})"
    ws_auto["C5"].value = f"=SUM('BASE STEC & STRAD'!$G$2:$G${MAX_LINHAS+1})"
    ws_auto["E5"].value = "=A5-C5"
    ws_auto["G5"].value = f'=SUMIFS($B$10:$B${fim},$F$10:$F${fim},"JÁ CONSTA EM BX BCO")'
    ws_auto["I5"].value = f'=SUMIFS($B$10:$B${fim},$F$10:$F${fim},"PENDENTE LANÇAR BX BCO")'

    ws_auto["B8"].value = f"=SUM($B$10:$B${fim})"
    ws_auto["C8"].value = f'=COUNTIF($A$10:$A${fim},"?*")'
    ws_auto["F8"].value = f'=COUNTIF($F$10:$F${fim},"JÁ CONSTA EM BX BCO")&" baixado(s) | "&COUNTIF($F$10:$F${fim},"PENDENTE LANÇAR BX BCO")&" pendente(s)"'
    ws_auto["I8"].value = f"=SUM($I$10:$I${fim})"
    ws_auto["J8"].value = f"=SUM($J$10:$J${fim})"
    ws_auto["K8"].value = f"=SUM($K$10:$K${fim})"

    for idx in range(1, MAX_LINHAS + 1):
        r = idx + 9
        r_base = idx + 1
        ws_auto.cell(
            r, 1).value = f'=IFERROR(INDEX($H$10:$H${fim},MATCH({idx},$M$10:$M${fim},0)),"")'
        ws_auto.cell(
            r, 2).value = f'=IF(A{r}="","",INDEX($K$10:$K${fim},MATCH({idx},$M$10:$M${fim},0)))'
        ws_auto.cell(
            r, 3).value = f'=IF(A{r}="","",MATCH({idx},$M$10:$M${fim},0)+1)'
        ws_auto.cell(
            r, 4).value = f'=IF(A{r}="","",INDEX(\'BASE EXTRATO\'!$A$2:$A${MAX_LINHAS+1},MATCH({idx},$M$10:$M${fim},0)))'
        ws_auto.cell(
            r, 5).value = f'=IF(A{r}="","",IF(LEFT(A{r},6)="SEM_RA","Sem RA no Extrato",IF(INDEX($J$10:$J${fim},MATCH({idx},$M$10:$M${fim},0))=0,"Ausente STEC/STRAD","Diferença Parcial")))'
        ws_auto.cell(r, 6).value = f'=IF(A{r}="","",IF(COUNTIFS(\'BX BCO\'!$E:$E,A{r},\'BX BCO\'!$B:$B,">="&B{r}-0.01,\'BX BCO\'!$B:$B,"<="&B{r}+0.01)>0,"JÁ CONSTA EM BX BCO",IF(COUNTIF(\'BX BCO\'!$E:$E,A{r})>0,"RA EM BX BCO (VALOR DIFERENTE)","PENDENTE LANÇAR BX BCO")))'
        ws_auto.cell(
            r, 8).value = f'=IF(\'BASE EXTRATO\'!F{r_base}="","",TEXT(\'BASE EXTRATO\'!F{r_base},"@"))'
        ws_auto.cell(
            r, 9).value = f'=IF(H{r}="","",SUMIF(\'BASE EXTRATO\'!$F:$F,H{r},\'BASE EXTRATO\'!$E:$E))'
        ws_auto.cell(
            r, 10).value = f'=IF(H{r}="","",SUMIF(\'BASE STEC & STRAD\'!$C:$C,H{r},\'BASE STEC & STRAD\'!$G:$G))'
        ws_auto.cell(r, 11).value = f'=IF(H{r}="","",ROUND(I{r}-J{r},2))'
        ws_auto.cell(
            r, 12).value = f'=IF(H{r}="","",IF(COUNTIF($H$10:H{r},H{r})>1,"RA DUPLICADO NO EXTRATO",IF(K{r}=0,"OK (CONCILIADO)",IF(COUNTIFS(\'BX BCO\'!$E:$E,H{r},\'BX BCO\'!$B:$B,">="&K{r}-0.01,\'BX BCO\'!$B:$B,"<="&K{r}+0.01)>0,"DIVERGENTE (JÁ EM BX BCO)","DIVERGENTE (PENDENTE BX BCO)"))))'
        ws_auto.cell(
            r, 13).value = f'=IF(H{r}="",0,IF(AND(K{r}<>0,COUNTIF($H$10:H{r},H{r})=1),MAX($M$9:M{r-1})+1,0))'

    caminho_saida = caminho_entrada.with_name(
        f"{caminho_entrada.stem}_CORRIGIDA.xlsx")
    _log(f"💾 Salvando planilha corrigida em: {caminho_saida}")
    wb.save(caminho_saida)
    _log(f"✅ Conciliação PIX concluída com sucesso: {caminho_saida.name}")
    return caminho_saida
SELETOR_CELULA_VALOR_INICIAL = (
    ".x-grid3-row.techne-grid-row.x-grid3-row-last "
    "> .x-grid3-row-table > tbody > tr "
    "> .x-grid3-col.x-grid3-cell.x-grid3-td-txtValor > .x-grid3-cell-inner"
)
SELETOR_CELULA_VALOR_APOS_LIMPAR = (
    ".x-grid3-col.x-grid3-cell.x-grid3-td-txtValor.x-grid3-cell-last.t-editorgrid-cell-inner.x-grid3-dirty-cell "
    "> .x-grid3-cell-inner"
)


def normalizar_aluno_7_digitos(valor: str) -> str:
    """Mantém o código do aluno sempre com 7 dígitos, preservando zeros à esquerda."""
    digitos = re.sub(r"\D", "", str(valor or "").strip())
    if not digitos:
        return str(valor or "").strip()
    return digitos.zfill(7)


def carregar_pedidos_a2(caminho_xlsx: Path) -> list[dict]:
    """Lê os pedidos em sequência a partir de A2 na primeira aba."""
    if not caminho_xlsx.exists():
        raise FileNotFoundError(f"Planilha não encontrada: {caminho_xlsx}")

    wb = load_workbook(caminho_xlsx)
    ws = wb.active

    itens = []
    for linha in range(2, ws.max_row + 1):
        val_a = ws.cell(row=linha, column=1).value
        if val_a is None:
            continue

        pedido_str = str(val_a).strip()
        if pedido_str.endswith(".0"):
            pedido_str = pedido_str[:-2]

        if not pedido_str:
            continue

        itens.append({
            "linha_excel": linha,
            "celula_origem": f"A{linha}",
            "celula_destino": f"B{linha}",
            "id_pedido_pgto": pedido_str,
        })

    return itens


def registrar_resultado_na_planilha(
    caminho_xlsx: Path, linha_excel: int, texto_resultado: str, como_texto_7_digitos: bool = False
) -> Path:
    """Escreve o resultado na coluna B (B2, B3, ...) preservando zeros à esquerda quando aplicável."""
    wb = load_workbook(caminho_xlsx)
    ws = wb.active
    celula = ws.cell(row=linha_excel, column=2)
    valor_str = str(texto_resultado)
    celula.value = valor_str
    if como_texto_7_digitos:
        celula.number_format = "@"

    try:
        wb.save(caminho_xlsx)
        return caminho_xlsx
    except PermissionError:
        alternativa = caminho_xlsx.with_name(
            f"{caminho_xlsx.stem}_atualizada{caminho_xlsx.suffix}")
        wb.save(alternativa)
        return alternativa


def extrair_dados_pdf(caminho_pdf: Path, item_origem: dict) -> tuple[list[dict], str, bool]:
    """Lê o PDF salvo e retorna (registros_completos, valor_aluno_7_digitos_ou_status, eh_aluno_valido)."""
    # O import feito dentro do trabalhador() é local àquela função; por isso
    # esta função precisa importar pdfplumber no próprio escopo.
    import pdfplumber

    if not caminho_pdf.exists() or caminho_pdf.stat().st_size == 0:
        return [], "Arquivo vazio ou inexistente", False

    if not caminho_pdf.read_bytes()[:5].startswith(b"%PDF"):
        return [], f"Arquivo não é PDF ({caminho_pdf.name})", False

    # Linha do relatório: COBRANCA FINAL_CARTAO [BANDEIRA opcional] VALOR_TOTAL ALUNO DATA_INSERCAO ID_PEDIDO_PGTO
    padrao_linha = re.compile(
        r"^(\S+)\s+(\d{4})\s+(?:([A-Za-zÀ-ÿ]+)\s+)?([\d.,]+)\s+(\d+)\s+(\d{2}/\d{2}/\d{4})\s+(\d+)$"
    )

    registros = []
    try:
        with pdfplumber.open(caminho_pdf) as pdf:
            for pagina in pdf.pages:
                texto = pagina.extract_text() or ""
                for linha in texto.splitlines():
                    linha_limpa = " ".join(linha.strip().split())
                    match = padrao_linha.match(linha_limpa)
                    if match:
                        cobranca, final_cartao, bandeira, valor_total, aluno_raw, data_ins, id_pedido = match.groups()
                        aluno_7 = normalizar_aluno_7_digitos(aluno_raw)
                        registros.append({
                            "CELULA_ORIGEM": item_origem["celula_origem"],
                            "CELULA_DESTINO": item_origem["celula_destino"],
                            "COBRANCA": cobranca,
                            "FINAL CARTAO": final_cartao,
                            "BANDEIRA": bandeira or "",
                            "VALOR TOTAL": valor_total,
                            "ALUNO": aluno_7,
                            "DATA INSERCAO": data_ins,
                            "ID PEDIDO PGTO": id_pedido,
                            "ARQUIVO_PDF": caminho_pdf.name,
                        })

        if registros:
            return registros, registros[0]["ALUNO"], True

        return [], "ALUNO não encontrado no PDF", False
    except Exception as e:
        return [], f"Erro leitura PDF: {str(e)[:80]}", False


def emitir_e_baixar_arquivo(page, id_pedido: str, pasta_saida: Path, segunda_em_diante: bool = False) -> Path:
    """Executa uma pesquisa no grid de parâmetros e baixa o arquivo clicando em rptEmitirRelatorio:text."""
    frame = page.locator("iframe").content_frame

    if segunda_em_diante:
        botao_limpar = frame.get_by_text("Limpar Valor do Parâmetro")
        if botao_limpar.count() > 0:
            try:
                botao_limpar.first.click(timeout=5000)
            except Exception:
                pass

        celula_pos_limpar = frame.locator(
            SELETOR_CELULA_VALOR_APOS_LIMPAR).first
        if celula_pos_limpar.count() > 0:
            try:
                celula_pos_limpar.wait_for(state="visible", timeout=5000)
                celula_pos_limpar.click()
            except Exception:
                celula = frame.locator(SELETOR_CELULA_VALOR_INICIAL).first
                celula.wait_for(state="visible", timeout=20000)
                celula.click()
        else:
            celula = frame.locator(SELETOR_CELULA_VALOR_INICIAL).first
            celula.wait_for(state="visible", timeout=20000)
            celula.click()
    else:
        celula = frame.locator(SELETOR_CELULA_VALOR_INICIAL).first
        celula.wait_for(state="visible", timeout=20000)
        celula.click()

    editor = frame.locator("#ext-comp-1087")
    editor.wait_for(state="visible", timeout=15000)
    editor.fill(str(id_pedido))

    confirmar = frame.locator("#ext-gen97")
    if confirmar.count() > 0:
        try:
            confirmar.first.click(timeout=5000)
        except Exception:
            editor.press("Tab")
    else:
        editor.press("Tab")

    with page.expect_download(timeout=30000) as download_info:
        frame.locator('[id="rptEmitirRelatorio:text"]').click()

    download = download_info.value
    nome_sugerido = download.suggested_filename or f"{id_pedido}.pdf"
    extensao = Path(nome_sugerido).suffix or ".pdf"
    caminho_arquivo = pasta_saida / f"{id_pedido}{extensao}"
    download.save_as(caminho_arquivo)
    return caminho_arquivo


def _lancar_navegador_playwright(playwright, log_callback):
    """Lança navegador em modo ghost priorizando channel='msedge' (validado), com fallback para ms-playwright e chrome."""
    local_pw = os.path.join(os.environ.get("LOCALAPPDATA", ""), "ms-playwright")
    if os.path.isdir(local_pw) and not os.environ.get("PLAYWRIGHT_BROWSERS_PATH"):
        os.environ["PLAYWRIGHT_BROWSERS_PATH"] = local_pw

    tentativas = [
        ("Microsoft Edge ghost (channel='msedge')", lambda: playwright.chromium.launch(channel="msedge", headless=True)),
        ("Chromium padrão (ms-playwright)", lambda: playwright.chromium.launch(headless=True)),
        ("Google Chrome ghost (channel='chrome')", lambda: playwright.chromium.launch(channel="chrome", headless=True)),
    ]
    erros = []
    for nome, fn in tentativas:
        try:
            browser = fn()
            log_callback(f"🌐 Navegador ghost iniciado via {nome}.")
            return browser
        except Exception as exc:
            erros.append(f"{nome}: {str(exc)[:110]}")
    raise RuntimeError(
        "Não foi possível iniciar o navegador Playwright (Edge/Chromium/Chrome). Detalhes: "
        + " | ".join(erros)
    )


def _cartao_run(playwright, caminho_planilha: Path, pasta_saida: Path, log_callback, stop_event=None) -> None:
    """Executa o fluxo original de tratamento, com início/parada pelo Central EAD."""
    def parada_solicitada():
        return stop_event is not None and stop_event.is_set()

    itens = carregar_pedidos_a2(caminho_planilha)
    log_callback(f"Total de pedidos carregados a partir de A2: {len(itens)}")
    if parada_solicitada():
        log_callback("Tratamento cancelado antes de abrir o navegador.")
        return

    browser = None
    context = None
    try:
        browser = _lancar_navegador_playwright(playwright, log_callback)
        context = browser.new_context(accept_downloads=True)
        page = context.new_page()

        log_callback(
            "Acessando o portal UNIP em modo ghost e executando o fluxo de autenticação.")
        page.goto(URL_INICIAL_CARTAO,
                  wait_until="domcontentloaded", timeout=60000)

        if parada_solicitada():
            log_callback("Parada solicitada durante a abertura do portal.")
            return

        # Autenticação automática usando credenciais obtidas fora do código-fonte
        # (variáveis de ambiente ou arquivo seguro externo).
        cartao_usuario, cartao_senha = obter_credenciais_cartao()
        campo_usuario = page.get_by_role("textbox", name="Usuário")
        campo_usuario.wait_for(state="visible", timeout=30000)
        campo_usuario.fill(cartao_usuario)
        campo_senha = page.get_by_role("textbox", name="Senha")
        campo_senha.wait_for(state="visible", timeout=30000)
        campo_senha.fill(cartao_senha)
        page.get_by_role("button", name="Entrar").click()
        log_callback(
            "Login enviado. Aguardando a tela de relatórios da UNIP...")

        # Espera em intervalos curtos para permitir que o botão PARAR responda.
        campo_relatorio = page.get_by_role(
            "textbox", name="Nome/Descrição do Relatório:")
        limite = time.monotonic() + 300
        while time.monotonic() < limite:
            if parada_solicitada():
                log_callback(
                    "⏹ Tratamento interrompido enquanto aguardava a tela de relatórios.")
                return
            try:
                campo_relatorio.wait_for(state="visible", timeout=2000)
                break
            except Exception as exc:
                if page.is_closed() or (context and context.pages == []):
                    raise RuntimeError(
                        "A janela do navegador foi fechada antes de abrir a tela de relatórios. "
                        "Mantenha o navegador aberto durante o tratamento."
                    ) from exc
        else:
            raise TimeoutError(
                "A tela 'Nome/Descrição do Relatório' não apareceu em até 5 minutos. "
                "Verifique o acesso à UNIP e se o login foi aceito."
            )

        if parada_solicitada():
            log_callback(
                "⏹ Tratamento interrompido antes da consulta do relatório.")
            return

        campo_relatorio.fill("relunipident")
        campo_relatorio.press("Enter")
        page.get_by_role(
            "row",
            name="RelUnipIdentificaTransacaoCartao Relatório de Consulta de Transação de"
        ).get_by_role("img").click(timeout=60000)

        frame = page.locator("iframe").content_frame
        frame.locator(SELETOR_CELULA_VALOR_INICIAL).first.wait_for(
            state="visible", timeout=60000)

        todos_registros = []
        sem_resultado = []

        for indice, item in enumerate(itens):
            if parada_solicitada():
                log_callback(
                    "⏹ Parada solicitada. Nenhum novo pedido será iniciado.")
                break

            pedido = item["id_pedido_pgto"]
            cel_dest = item["celula_destino"]
            log_callback(
                f"[{item['celula_origem']} -> {cel_dest}] "
                f"Pesquisando pedido {pedido} ({indice + 1}/{len(itens)})..."
            )
            try:
                arquivo_path = emitir_e_baixar_arquivo(
                    page, pedido, pasta_saida, segunda_em_diante=(indice > 0)
                )
                if parada_solicitada():
                    log_callback(
                        "Parada solicitada após o download. O PDF foi preservado; encerrando antes do próximo pedido.")
                    break

                extraidos, resultado_b, eh_aluno = extrair_dados_pdf(
                    arquivo_path, item)
                if extraidos:
                    todos_registros.extend(extraidos)
                else:
                    sem_resultado.append({**item, "motivo": resultado_b})

                planilha_salva = registrar_resultado_na_planilha(
                    caminho_planilha, item["linha_excel"], resultado_b,
                    como_texto_7_digitos=eh_aluno
                )
                log_callback(
                    f"   [{cel_dest}] {resultado_b} -> {planilha_salva.name}")

            except Exception as exc:
                if parada_solicitada():
                    log_callback(
                        "Parada solicitada durante a etapa atual. Encerrando o tratamento.")
                    break
                msg_erro = f"Erro: {str(exc)[:120]}"
                planilha_salva = registrar_resultado_na_planilha(
                    caminho_planilha, item["linha_excel"], msg_erro,
                    como_texto_7_digitos=False
                )
                sem_resultado.append({**item, "motivo": str(exc)})
                log_callback(
                    f"   [{cel_dest}] {msg_erro} -> {planilha_salva.name}")

        # Gera os relatórios com tudo que já foi processado, inclusive se houve parada.
        if todos_registros:
            df_out = pd.DataFrame(todos_registros)
            df_out["ALUNO"] = df_out["ALUNO"].astype(
                str).apply(normalizar_aluno_7_digitos)
            excel_saida = pasta_saida / "resultado_pesquisa_cartao.xlsx"
            with pd.ExcelWriter(excel_saida, engine="openpyxl") as writer:
                df_out.to_excel(writer, index=False)
                ws_out = writer.sheets["Sheet1"]
                col_aluno_idx = list(df_out.columns).index("ALUNO") + 1
                for row_idx in range(2, len(df_out) + 2):
                    ws_out.cell(
                        row=row_idx, column=col_aluno_idx).number_format = "@"
            log_callback(
                f"Consolidado salvo em: {excel_saida} ({len(df_out)} linhas)")

        if sem_resultado:
            df_pend = pd.DataFrame(sem_resultado)
            pend_saida = pasta_saida / "pedidos_pendentes_ou_erro.xlsx"
            df_pend.to_excel(pend_saida, index=False)
            log_callback(
                f"Pendências/erros salvos em: {pend_saida} ({len(df_pend)} itens)")

        if parada_solicitada():
            log_callback(
                "Tratamento interrompido pelo usuário. Os resultados já gravados foram preservados.")
        else:
            log_callback("Todos os pedidos foram processados.")
    finally:
        try:
            if context is not None:
                context.close()
        except Exception:
            pass
        try:
            if browser is not None:
                browser.close()
        except Exception:
            pass


class ApplicationGUI:
    # Identidade visual UNIP Institucional (Tema Claro de Alto Contraste):
    # Azul UNIP #07366A | Ciano #3AB0C3 | Amarelo UNIP #FFED00 (acentos/bordas ativas)
    COR_NAVY = "#07366A"
    COR_GOLD = "#FFED00"
    COR_RED = "#C81E1E"
    COR_BG = "#F2F5F9"
    COR_CARD = "#FFFFFF"
    COR_TEXTO = "#0F172A"
    COR_CYAN = "#3AB0C3"
    COR_MUTED = "#475569"
    COR_BORDER = "#CBD5E1"

    def __init__(self, root, state: AppState, prefs: Dict[str, str], sound_fx=None, boot_info=None):
        self.root = root
        self.state = state
        self.prefs = prefs
        self.boot_info = boot_info or {}
        self.sound_fx = sound_fx or (JARVIS_HUD.JarvisSoundFX(muted=bool(prefs.get("som_mute", False))) if JARVIS_HUD else None)
        self.aba_atual = 0
        self.tema_atual = prefs.get("tema_ui", "light") if prefs.get("tema_ui") in ("light", "dark") else "light"
        self._sincronizar_cores_tema()

        self.consoles: Dict[str, scrolledtext.ScrolledText] = {}
        self.state.gui_callback = self.escrever_log_canal
        self.state.metricas_callback = self.atualizar_dashboard
        self._repasse_stop_event = threading.Event()
        self._hub_stop_event = threading.Event()
        self._repasse_em_execucao = False
        self._hub_em_execucao = False
        self._jarvis_ia_em_execucao = False
        self._radar_em_execucao = False
        self._sidebar_robos_ativos: set = set()
        self._sidebar_rotulos_originais: Dict[str, str] = {}
        self._paleta_ativa = None
        self.hud_robo = None
        self.header_arc = None
        self._repasse_registros: List[Dict[str, Any]] = []
        self._repasse_colunas: List[str] = []
        self._repasse_metricas = {
            "total": 0, "filtrados": 0, "alertas": 0, "valor_total": "R$ 0,00", "meses": 0, "status": "PRONTO"
        }
        self._hub_resultados: List[Dict[str, Any]] = []
        self._hub_metricas = {
            "pastas": len(AppConfig.PASTAS_HUB_FINANCEIRO), "online": 0, "lote_arquivos": 0,
            "lote_linhas": 0, "exportacoes": 0, "status": "PRONTO"
        }

        self.root.title("J.A.R.V.I.S. UNIP | Central Financeira [MODO DEMO / PORTFÓLIO]")
        self.root.geometry("1440x900")
        self.root.minsize(1160, 720)
        self.root.configure(bg=self.COR_BG)
        AppConfig.aplicar_icone_janela(self.root)
        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar_aplicacao)
        try:
            self.root.state("zoomed")
        except tk.TclError:
            pass

        self._configurar_estilos()
        self._criar_layout()
        self._carregar_impressoras()
        self._avaliar_diagnostico_ambiente()
        self.atualizar_dashboard()
        self._notificacoes_ultimo_total = DBManager.contar_notificacoes_nao_lidas(
            self.state.usuario_ativo or {})
        self._atualizar_badge_notificacoes()
        self.root.after(15000, self._ciclo_atualizacao_notificacoes)
        self._iniciar_telemetria_header()
        # Atalhos globais de produtividade HUD
        self.root.bind_all("<Control-k>", lambda _e: self.abrir_paleta_comandos())
        self.root.bind_all("<Control-K>", lambda _e: self.abrir_paleta_comandos())
        self.root.bind_all("<Control-Shift-M>", lambda _e: self.hud_robo.toggle_mini_hud() if self.hud_robo else None)
        self.root.bind_all("<Control-Shift-m>", lambda _e: self.hud_robo.toggle_mini_hud() if self.hud_robo else None)
        self.root.bind_all("<Control-Shift-T>", lambda _e: self.alternar_tema())
        self.root.bind_all("<Control-Shift-t>", lambda _e: self.alternar_tema())
        self.root.bind_all("<F5>", lambda _e: self.atualizar_dashboard())

    def _obter_raiz_app_segura(self) -> str:
        return AppConfig.obter_raiz_aplicativo()

    def _obter_db_manager(self):
        return DBManager

    def _obter_jarvis_engine(self):
        return JarvisOfflineEngine

    def _tema_dict(self) -> Dict[str, str]:
        if JARVIS_HUD is not None:
            return JARVIS_HUD.THEMES.get(self.tema_atual, JARVIS_HUD.THEMES["light"])
        return {
            "header_bg": "#051B38", "header_fg": "#FFFFFF", "header_sub": "#7DD3FC",
            "accent_gold": "#FFED00", "accent_cyan": "#3AB0C3", "accent_navy": "#07366A",
            "accent_red": "#C81E1E", "bg": "#F2F5F9", "card": "#FFFFFF", "text": "#0F172A",
            "muted": "#475569", "border": "#CBD5E1", "sidebar_bg": "#E2E8F0",
            "sidebar_btn_bg": "#E2E8F0", "sidebar_btn_hover": "#CBD5E1", "sidebar_btn_fg": "#0F172A",
            "sidebar_active_bg": "#07366A", "sidebar_active_fg": "#FFED00",
            "entry_bg": "#FFFFFF", "entry_fg": "#0F172A", "tree_bg": "#FFFFFF",
            "tree_fg": "#0F172A", "tree_head_bg": "#07366A", "tree_head_fg": "#FFFFFF",
            "tree_sel_bg": "#3AB0C3", "console_bg": "#081426", "console_fg": "#DCEEFF",
            "icone_toggle": "🌌 HUD Dark",
        }

    def _sincronizar_cores_tema(self):
        t = self._tema_dict()
        self.COR_NAVY = t["accent_navy"]
        self.COR_GOLD = t["accent_gold"]
        self.COR_RED = t["accent_red"]
        self.COR_BG = t["bg"]
        self.COR_CARD = t["card"]
        self.COR_TEXTO = t["text"]
        self.COR_CYAN = t["accent_cyan"]
        self.COR_MUTED = t["muted"]
        self.COR_BORDER = t["border"]

    def alternar_mute(self):
        """Alterna o estado MUTE dos efeitos sonoros sutis e persiste nas preferências."""
        if self.sound_fx is None:
            return
        mudo = self.sound_fx.toggle_mute()
        self.prefs["som_mute"] = mudo
        AppConfig.salvar_preferencias(self.prefs)
        if hasattr(self, "btn_mute_hud"):
            try:
                self.btn_mute_hud.config(
                    text="🔇 MUTE" if mudo else "🔊 SOM",
                    fg="#F87171" if mudo else "#34D399",
                )
            except tk.TclError:
                pass
        if not mudo:
            self.sound_fx.play("click")

    def alternar_tema(self):
        """Alterna entre UNIP Institucional Tech (Claro) e J.A.R.V.I.S. HUD Dark em tempo real."""
        self.tema_atual = "dark" if self.tema_atual == "light" else "light"
        self.prefs["tema_ui"] = self.tema_atual
        AppConfig.salvar_preferencias(self.prefs)
        self._sincronizar_cores_tema()
        t = self._tema_dict()
        self.root.configure(bg=self.COR_BG)
        self._configurar_estilos()

        for attr in ("container_principal", "frame_dashboard", "frame_acoes_topo", "frame_workspace"):
            w = getattr(self, attr, None)
            if w is not None:
                try:
                    w.configure(bg=self.COR_BG)
                except tk.TclError:
                    pass
        if hasattr(self, "frame_header_hud"):
            try:
                self.frame_header_hud.configure(bg=t["header_bg"])
                for child in self.frame_header_hud.winfo_children():
                    if isinstance(child, (tk.Frame, tk.Label)):
                        child.configure(bg=t["header_bg"])
                for box in (getattr(self, "frame_sessao_hud", None), getattr(self, "frame_telemetria_hud", None)):
                    if box is not None:
                        box.configure(bg=t["header_bg"])
                        for c in box.winfo_children():
                            if isinstance(c, (tk.Frame, tk.Label)):
                                c.configure(bg=t["header_bg"])
                                if isinstance(c, tk.Frame):
                                    for cc in c.winfo_children():
                                        if isinstance(cc, tk.Label):
                                            cc.configure(bg=t["header_bg"])
                if self.header_arc is not None:
                    self.header_arc.set_bg_color(t["header_bg"])
            except tk.TclError:
                pass
        if hasattr(self, "btn_tema_hud"):
            try:
                self.btn_tema_hud.config(text=t.get("icone_toggle", "🎨 Tema"))
            except tk.TclError:
                pass
        if hasattr(self, "frame_sidebar_wrap"):
            try:
                self.frame_sidebar_wrap.configure(bg=t["sidebar_bg"], highlightbackground=self.COR_BORDER)
                self.canvas_sidebar.configure(bg=t["sidebar_bg"])
                self.frame_sidebar_inner.configure(bg=t["sidebar_bg"])
                if hasattr(self, "frame_sidebar_busca"):
                    self.frame_sidebar_busca.configure(bg=t["sidebar_bg"])
                if hasattr(self, "entry_sidebar_busca"):
                    self.entry_sidebar_busca.configure(bg=t["entry_bg"], fg=t["entry_fg"], insertbackground=self.COR_CYAN)
            except tk.TclError:
                pass
        for i in range(6):
            card = getattr(self, f"card_box_{i}", None)
            if card is not None:
                try:
                    card.configure(bg=self.COR_CARD, highlightbackground=self.COR_BORDER)
                    getattr(self, f"card_topo_{i}").configure(bg=self.COR_CARD, fg=self.COR_MUTED)
                    getattr(self, f"card_val_{i}").configure(
                        bg=self.COR_CARD,
                        fg="#F0F9FF" if self.tema_atual == "dark" else self.COR_NAVY
                    )
                except tk.TclError:
                    pass
        if self.hud_robo is not None:
            self.hud_robo.aplicar_tema()
        if JARVIS_HUD is not None:
            for txt_w in self.consoles.values():
                JARVIS_HUD.configurar_tags_console(txt_w, self.tema_atual)
        self._reconstruir_sidebar()
        if hasattr(self, "frame_setores") and hasattr(self, "container_principal"):
            estava_visivel = self.frame_setores.winfo_ismapped()
            try:
                self.frame_setores.destroy()
            except Exception:
                pass
            self._criar_tela_setores(self.container_principal)
            if not estava_visivel:
                self.frame_setores.pack_forget()
        self.atualizar_dashboard()

    def abrir_paleta_comandos(self):
        if JARVIS_HUD is None:
            return
        if self._paleta_ativa is not None:
            try:
                if self._paleta_ativa.win.winfo_exists():
                    self._paleta_ativa.fechar()
                    self._paleta_ativa = None
                    return
            except Exception:
                pass
        self._paleta_ativa = JARVIS_HUD.JarvisCommandPalette(self)

    def _iniciar_telemetria_header(self):
        def _tick():
            try:
                if not self.root.winfo_exists():
                    return
                if hasattr(self, "lbl_header_relogio"):
                    self.lbl_header_relogio.config(text=f"🕒 {datetime.now().strftime('%H:%M:%S')}")
                self.root.after(1000, _tick)
            except tk.TclError:
                pass
        _tick()

    def _parar_workers_ativos(self):
        """Sinaliza parada segura para todos os workers em execução (sem deixar threads soltas)."""
        self._repasse_stop_event.set()
        self._hub_stop_event.set()
        if hasattr(self, "_cartao_stop_event"):
            self._cartao_stop_event.set()
        self.state.executando = False
        self.state.executando_atualizacao_cnpj = False
        self.state.executando_lyceum = False

    def _ao_fechar_aplicacao(self):
        self._parar_workers_ativos()
        try:
            self.root.destroy()
        except Exception:
            pass

    def _configurar_estilos(self):
        t = self._tema_dict()
        style = ttk.Style()
        style.theme_use("clam")
        style.configure(".", background=self.COR_BG, foreground=self.COR_TEXTO,
                        font=("Segoe UI", 10))
        self.root.option_add("*Label.foreground", self.COR_TEXTO)
        self.root.option_add("*Label.font", ("Segoe UI", 9, "bold"))
        self.root.option_add("*Text.background", t["console_bg"])
        self.root.option_add("*Text.foreground", t["console_fg"])
        self.root.option_add("*Text.insertBackground", self.COR_CYAN)
        self.root.option_add("*Text.selectBackground", "#0284C7")
        self.root.option_add("*Text.selectForeground", "#FFFFFF")
        self.root.option_add("*Entry.background", t["entry_bg"])
        self.root.option_add("*Entry.foreground", t["entry_fg"])
        self.root.option_add("*Entry.insertBackground", self.COR_CYAN)
        self.root.option_add("*Listbox.background", t["entry_bg"])
        self.root.option_add("*Listbox.foreground", t["entry_fg"])
        self.root.option_add("*Listbox.selectBackground", self.COR_NAVY)
        self.root.option_add("*Listbox.selectForeground", "#FFFFFF")
        style.configure("TFrame", background=self.COR_BG)
        style.configure("TNotebook", background=self.COR_BG, borderwidth=0,
                        tabposition="wn", padding=0)
        style.configure("HiddenTabs.TNotebook", background=self.COR_BG, borderwidth=0, padding=0)
        style.layout("HiddenTabs.TNotebook.Tab", [])
        style.configure("TNotebook.Tab", background=t["sidebar_bg"],
                        foreground=self.COR_TEXTO if self.tema_atual == "dark" else "#07366A",
                        font=("Segoe UI", 9, "bold"), padding=[10, 8], width=25,
                        bordercolor=self.COR_BORDER)
        style.map("TNotebook.Tab",
                  background=[("selected", self.COR_NAVY), ("active", t["sidebar_btn_hover"])],
                  foreground=[("selected", "#FFED00"), ("active", self.COR_TEXTO)])
        style.configure("TLabelframe", background=self.COR_CARD,
                        foreground=self.COR_CYAN if self.tema_atual == "dark" else self.COR_NAVY,
                        relief="solid", borderwidth=1, bordercolor=self.COR_BORDER)
        style.configure("TLabelframe.Label", background=self.COR_CARD,
                        foreground=self.COR_CYAN if self.tema_atual == "dark" else self.COR_NAVY,
                        font=("Segoe UI", 10, "bold"))
        style.configure("TLabel", background=self.COR_CARD, foreground=self.COR_TEXTO,
                        font=("Segoe UI", 9, "bold"))
        style.configure("TButton", background=self.COR_NAVY, foreground="#FFFFFF",
                        borderwidth=1, padding=(10, 6), font=("Segoe UI", 9, "bold"))
        style.map("TButton",
                  background=[("active", "#0284C7"), ("pressed", "#05264C")],
                  foreground=[("active", "#FFFFFF"), ("pressed", "#FFED00")])
        style.configure("TEntry", fieldbackground=t["entry_bg"], foreground=t["entry_fg"],
                        insertcolor=self.COR_CYAN, bordercolor=self.COR_BORDER,
                        font=("Segoe UI", 9), padding=5)
        style.configure("TCombobox", fieldbackground=t["entry_bg"], background=t["sidebar_bg"],
                        foreground=t["entry_fg"], arrowcolor=self.COR_CYAN if self.tema_atual == "dark" else self.COR_NAVY,
                        font=("Segoe UI", 9), padding=4)
        style.map("TCombobox",
                  fieldbackground=[("readonly", t["entry_bg"])],
                  foreground=[("readonly", t["entry_fg"]), ("disabled", self.COR_MUTED)],
                  selectbackground=[("readonly", self.COR_NAVY)],
                  selectforeground=[("readonly", "#FFFFFF")])
        style.configure("Treeview", background=t["tree_bg"], fieldbackground=t["tree_bg"],
                        foreground=t["tree_fg"], rowheight=28, bordercolor=self.COR_BORDER,
                        font=("Segoe UI", 9, "bold"))
        style.configure("Treeview.Heading", background=t["tree_head_bg"], foreground=t["tree_head_fg"],
                        font=("Segoe UI", 9, "bold"), relief="flat", padding=6)
        style.map("Treeview",
                  background=[("selected", t["tree_sel_bg"])],
                  foreground=[("selected", "#FFFFFF")])
        style.configure("TCheckbutton", background=self.COR_CARD, foreground=self.COR_TEXTO,
                        font=("Segoe UI", 9, "bold"))
        style.map("TCheckbutton", foreground=[("active", self.COR_CYAN), ("selected", self.COR_CYAN)])
        style.configure("TRadiobutton", background=self.COR_CARD, foreground=self.COR_TEXTO,
                        font=("Segoe UI", 9, "bold"))
        style.map("TRadiobutton", foreground=[("active", self.COR_CYAN), ("selected", self.COR_CYAN)])
        style.configure("TScrollbar", background=self.COR_BORDER, troughcolor=self.COR_BG,
                        arrowcolor=self.COR_CYAN if self.tema_atual == "dark" else self.COR_NAVY)

    def _criar_card(self, parent, idx: int):
        card = tk.Frame(parent, bg=self.COR_CARD, bd=0, relief="flat",
                        highlightbackground=self.COR_BORDER, highlightthickness=1)
        card.pack(side="left", fill="both", expand=True, padx=3)

        accent = tk.Frame(card, bg=self.COR_CYAN if idx % 2 == 0 else self.COR_NAVY, height=3)
        accent.pack(fill="x", side="top")

        lbl_topo = tk.Label(card, text="", font=(
            "Segoe UI", 8, "bold"), bg=self.COR_CARD, fg=self.COR_MUTED)
        lbl_topo.pack(anchor="w", padx=9, pady=(5, 0))

        val_fg = "#F0F9FF" if self.tema_atual == "dark" else self.COR_NAVY
        lbl_valor = tk.Label(card, text="0", font=(
            "Segoe UI", 15, "bold"), bg=self.COR_CARD, fg=val_fg)
        lbl_valor.pack(anchor="w", padx=9, pady=(0, 6))

        setattr(self, f"card_box_{idx}", card)
        setattr(self, f"card_accent_{idx}", accent)
        setattr(self, f"card_topo_{idx}", lbl_topo)
        setattr(self, f"card_val_{idx}", lbl_valor)

    def _criar_area_console(self, parent, canal_id: str, titulo="Monitoramento e Resultados em Tempo Real"):
        frame_console = ttk.LabelFrame(parent, text=f" {titulo} ", padding=6)
        frame_console.pack(fill="both", expand=True, pady=(8, 0))

        frame_topo_con = tk.Frame(frame_console, bg=self.COR_CARD)
        frame_topo_con.pack(fill="x", pady=(0, 5))

        tk.Label(
            frame_topo_con, text="🔎 Filtrar:", font=("Segoe UI", 8, "bold"),
            bg=self.COR_CARD, fg=self.COR_MUTED
        ).pack(side="left", padx=(0, 4))
        var_busca = tk.StringVar()
        ent_busca = ttk.Entry(frame_topo_con, textvariable=var_busca, width=26)
        ent_busca.pack(side="left", padx=(0, 6))
        lbl_hits = tk.Label(
            frame_topo_con, text="", font=("Consolas", 8, "bold"),
            bg=self.COR_CARD, fg=self.COR_CYAN
        )
        lbl_hits.pack(side="left", padx=(0, 8))

        btn_limpar = tk.Button(
            frame_topo_con, text="🧹 Limpar", font=("Segoe UI", 8, "bold"),
            bg="#E2E8F0", fg="#07366A", relief="flat", cursor="hand2", padx=8, pady=2,
            command=lambda: self._limpar_console_especifico(canal_id)
        )
        btn_limpar.pack(side="right", padx=(4, 0))

        txt_widget = scrolledtext.ScrolledText(
            frame_console, wrap=tk.WORD, font=("Consolas", 9),
            bg="#081426", fg="#DCEEFF", insertbackground="#00E5FF", relief="solid", bd=1
        )
        if JARVIS_HUD is not None:
            JARVIS_HUD.configurar_tags_console(txt_widget, self.tema_atual)

        def _copiar():
            conteudo = txt_widget.get("1.0", tk.END).strip()
            if conteudo:
                self.root.clipboard_clear()
                self.root.clipboard_append(conteudo)
                lbl_hits.config(text="✓ Copiado!")
                self.root.after(1800, lambda: lbl_hits.config(text=""))

        def _exportar():
            if JARVIS_HUD is not None:
                JARVIS_HUD.exportar_console_seguro(
                    txt_widget, canal_id, AppConfig.PASTA_EXPORTACAO_PADRAO, self.root
                )

        def _buscar(_e=None):
            if JARVIS_HUD is not None:
                n = JARVIS_HUD.destacar_busca_console(txt_widget, var_busca.get())
                lbl_hits.config(text=f"{n} ocorrência(s)" if var_busca.get().strip() else "")

        ent_busca.bind("<KeyRelease>", _buscar)

        tk.Button(
            frame_topo_con, text="💾 Exportar", font=("Segoe UI", 8, "bold"),
            bg="#07366A", fg="#FFFFFF", relief="flat", cursor="hand2", padx=8, pady=2,
            command=_exportar
        ).pack(side="right", padx=(4, 0))
        tk.Button(
            frame_topo_con, text="📋 Copiar", font=("Segoe UI", 8, "bold"),
            bg="#E2E8F0", fg="#07366A", relief="flat", cursor="hand2", padx=8, pady=2,
            command=_copiar
        ).pack(side="right", padx=(4, 0))

        txt_widget.pack(fill="both", expand=True)
        self.consoles[canal_id] = txt_widget

    def _limpar_console_especifico(self, canal_id: str):
        if canal_id in self.consoles:
            self.consoles[canal_id].delete("1.0", tk.END)

    def escrever_log_canal(self, canal: str, mensagem: str):
        if threading.current_thread() is not threading.main_thread():
            try:
                self.root.after(0, self.escrever_log_canal, canal, mensagem)
            except tk.TclError:
                pass
            return
        if self.hud_robo is not None:
            self.hud_robo.registrar_atividade(canal, mensagem)
        widget = self.consoles.get(canal)
        if widget:
            try:
                timestamp = datetime.now().strftime("%H:%M:%S")
                if JARVIS_HUD is not None:
                    JARVIS_HUD.inserir_linha_console_colorida(widget, timestamp, mensagem)
                else:
                    widget.insert(tk.END, f"[{timestamp}] {mensagem}\n")
                    widget.see(tk.END)
            except tk.TclError:
                pass

    def _avaliar_diagnostico_ambiente(self):
        p_tess = self.prefs.get("tesseract_path", "")
        p_sum = self.prefs.get("sumatra_path", "")
        p_pol = self.prefs.get("planilha_path", "")
        p_lyc = self.prefs.get("planilha_lyceum_path", "")
        p_res = self.prefs.get("planilha_restituicoes_path", "")

        tess_ok = os.path.isfile(p_tess)
        sum_ok = os.path.isfile(p_sum)
        pol_ok = os.path.isfile(p_pol)
        lyc_ok = os.path.isfile(p_lyc)
        res_ok = os.path.isfile(p_res)

        self.state.contadores_config["tesseract"] = "INSTALADO" if tess_ok else "NÃO DETECTADO"
        self.state.contadores_config["sumatra"] = "OK" if sum_ok else "AUSENTE"
        self.state.contadores_config["planilha_polos"] = "OK" if pol_ok else "NÃO ENCONTRADA"
        self.state.contadores_config["planilha_lyceum"] = "OK" if lyc_ok else "NÃO ENCONTRADA"
        self.state.contadores_config["planilha_restituicoes"] = "OK" if res_ok else "NÃO ENCONTRADA"

        if tess_ok and sum_ok and pol_ok:
            self.state.contadores_config["status_geral"] = "100% PRONTO"
        else:
            self.state.contadores_config["status_geral"] = "REQUER ATENÇÃO"

    def _criar_layout(self):
        t = self._tema_dict()
        h_bg = t["header_bg"]
        frame_header = tk.Frame(self.root, bg=h_bg, height=76)
        frame_header.pack(fill="x", side="top")
        frame_header.pack_propagate(False)
        self.frame_header_hud = frame_header
        tk.Frame(self.root, bg="#00D4FF", height=2).pack(fill="x", side="top")
        tk.Frame(self.root, bg=self.COR_GOLD, height=2).pack(fill="x", side="top")

        logo_png = AppConfig.resolver_recurso_asset("jarvis_unip_logo.png")
        if JARVIS_HUD is not None:
            self.header_arc = JARVIS_HUD.JarvisArcCanvas(
                frame_header, size=58, bg=h_bg, logo_path=logo_png, show_logo=True, mode="IDLE"
            )
            self.header_arc.pack(side="left", padx=(14, 10), pady=8)
        else:
            logo = tk.Canvas(frame_header, width=52, height=52, bg=h_bg, highlightthickness=0, bd=0)
            logo.pack(side="left", padx=(16, 10), pady=10)
            logo.create_oval(4, 4, 48, 48, outline=self.COR_GOLD, width=2)

        bloco_brand = tk.Frame(frame_header, bg=h_bg)
        bloco_brand.pack(side="left", pady=10)
        tk.Label(bloco_brand, text="J.A.R.V.I.S. UNIP", font=(
            "Segoe UI", 15, "bold"), bg=h_bg, fg="#FFFFFF").pack(anchor="w")
        tk.Label(bloco_brand, text="CENTRAL FINANCEIRA CORPORATIVA  •  HUD vNEXT", font=(
            "Consolas", 8, "bold"), bg=h_bg, fg="#5CE1FF").pack(anchor="w")

        # Barra superior de telemetria ao vivo (Motores, ./mock_data/fechamento/, ./mock_data/ e Relógio)
        frame_tel = tk.Frame(frame_header, bg=h_bg)
        frame_tel.pack(side="left", padx=(22, 8), pady=12)
        self.frame_telemetria_hud = frame_tel

        self.lbl_header_motores = tk.Label(
            frame_tel, text="● IDLE • MOTORES EM PRONTIDÃO",
            font=("Consolas", 9, "bold"), bg=h_bg, fg="#5CE1FF"
        )
        self.lbl_header_motores.pack(anchor="w")

        linha_tel2 = tk.Frame(frame_tel, bg=h_bg)
        linha_tel2.pack(anchor="w")
        rede = self.boot_info.get("rede", {})
        z_ok = rede.get("Z", {}).get("online", os.path.isdir(AppConfig.RAIZ_ESCRITA_PERMITIDA))
        y_ok = rede.get("Y", {}).get("online", os.path.isdir("./mock_data/fechamento"))
        tk.Label(
            linha_tel2,
            text=f"🌐 MOCK: {'ON' if z_ok else 'OFF'} | MOCK_FECH: {'ON' if y_ok else 'OFF'}",
            font=("Consolas", 8, "bold"), bg=h_bg,
            fg="#34D399" if (z_ok and y_ok) else "#FBBF24"
        ).pack(side="left", padx=(0, 12))
        self.lbl_header_relogio = tk.Label(
            linha_tel2, text=f"🕒 {datetime.now().strftime('%H:%M:%S')}",
            font=("Consolas", 8, "bold"), bg=h_bg, fg="#CBD5E1"
        )
        self.lbl_header_relogio.pack(side="left")

        frame_sessao = tk.Frame(frame_header, bg=h_bg)
        frame_sessao.pack(side="right", padx=14, pady=6)
        self.frame_sessao_hud = frame_sessao

        mudo = bool(self.sound_fx.muted) if self.sound_fx else True
        self.btn_mute_hud = tk.Button(
            frame_sessao, text="🔇 MUTE" if mudo else "🔊 SOM",
            command=self.alternar_mute,
            font=("Segoe UI", 8, "bold"), bg="#0D2F59",
            fg="#F87171" if mudo else "#34D399",
            activebackground="#00A8CC", activeforeground="#031224",
            relief="flat", cursor="hand2", padx=9, pady=5)
        self.btn_mute_hud.pack(side="left", padx=(0, 6), pady=6)

        self.btn_tema_hud = tk.Button(
            frame_sessao, text=t.get("icone_toggle", "🌌 HUD Dark"),
            command=self.alternar_tema,
            font=("Segoe UI", 8, "bold"), bg="#0D2F59", fg="#E8F7FF",
            activebackground="#00A8CC", activeforeground="#031224",
            relief="flat", cursor="hand2", padx=9, pady=5)
        self.btn_tema_hud.pack(side="left", padx=(0, 8), pady=6)

        self.btn_chamado_adm = tk.Button(
            frame_sessao, text="✉️ Chamado ADM",
            command=self._abrir_janela_solicitacao_adm,
            font=("Segoe UI", 9, "bold"), bg=self.COR_CYAN, fg="#031224",
            activebackground="#FFED00", activeforeground="#031224",
            relief="flat", cursor="hand2", padx=11, pady=5, width=14)
        self.btn_chamado_adm.pack(side="left", padx=(0, 12), pady=5)

        user_box = tk.Frame(frame_sessao, bg=h_bg)
        user_box.pack(side="left")
        user = self.state.usuario_ativo or {}
        perfil_exibicao = {"ADMIN": "CRIADOR", "CREATOR": "CRIADOR", "MANAGER": "GERENTE"}.get(
            str(user.get("role", "USER")).upper(), str(user.get("role", "USER")).upper())
        nome_exibicao = AppConfig.CRIADOR if perfil_exibicao == "CRIADOR" else user.get(
            "full_name", "Operador")
        lbl_u_info = tk.Label(user_box, text=f"👤 {nome_exibicao} | {perfil_exibicao}",
                              font=("Segoe UI", 9, "bold"), bg=h_bg, fg=self.COR_GOLD)
        lbl_u_info.pack(anchor="e")

        self.lbl_status_robo = tk.Label(user_box, text="💤 Em repouso...", font=(
            "Segoe UI", 8, "bold"), bg=h_bg, fg="#B8DBFA")
        self.lbl_status_robo.pack(anchor="e")

        container = tk.Frame(self.root, bg=self.COR_BG)
        container.pack(fill="both", expand=True, padx=(8, 10), pady=(8, 6))
        self.container_principal = container

        # Widget vivo do Robô Trabalhando (IDLE / WORKING / SUCCESS / ERROR + Mini-HUD + Ctrl+K)
        if JARVIS_HUD is not None:
            self.hud_robo = JARVIS_HUD.JarvisRobotHUD(self, container, logo_png, sound_fx=self.sound_fx)

        self.frame_dashboard = tk.Frame(container, bg=self.COR_BG)
        self.frame_dashboard.pack(fill="x", pady=(0, 8))

        for i in range(6):
            self._criar_card(self.frame_dashboard, i)

        frame_acoes = tk.Frame(container, bg=self.COR_BG)
        frame_acoes.pack(fill="x", pady=(0, 6))
        self.frame_acoes_topo = frame_acoes
        self.btn_notificacoes = tk.Button(
            frame_acoes, text="🔔 Notificações (0)", command=self._abrir_central_notificacoes,
            font=("Segoe UI", 8, "bold"), bg=self.COR_NAVY, fg="#FFFFFF",
            activebackground=self.COR_CYAN, activeforeground="#FFFFFF", relief="flat",
            cursor="hand2", padx=10, pady=4)
        self.btn_notificacoes.pack(side="right", padx=(5, 0))
        self.btn_logout = tk.Button(
            frame_acoes, text="🚪 Sair", command=self._logout,
            font=("Segoe UI", 8, "bold"), bg=self.COR_RED, fg="#FFFFFF",
            activebackground="#991B1B", activeforeground="#FFFFFF", relief="flat",
            cursor="hand2", padx=12, pady=4)
        self.btn_logout.pack(side="right", padx=(5, 0))
        self.btn_inicio = tk.Button(
            frame_acoes, text="⌂ Painel Inicial", command=self._voltar_tela_setores,
            font=("Segoe UI", 8, "bold"), bg="#E2E8F0", fg="#000000",
            activebackground="#CBD5E1", activeforeground="#000000", relief="flat",
            cursor="hand2", padx=10, pady=4)
        self.btn_inicio.pack(side="left", padx=(0, 5))

        role_admin = str(user.get("role", "")).strip().upper()
        if role_admin in ("ADMIN", "CRIADOR", "CREATOR"):
            self.btn_atalho_adm = tk.Button(
                frame_acoes, text="🛡️ Administração", command=lambda: self._abrir_modulo_setor("admin"),
                font=("Segoe UI", 8, "bold"), bg=self.COR_NAVY, fg="#FFED00",
                activebackground=self.COR_CYAN, activeforeground="#000000", relief="flat",
                cursor="hand2", padx=10, pady=4)
            self.btn_atalho_adm.pack(side="left", padx=(0, 5))

        # Container principal: Sidebar inteligente + Notebook
        self.frame_workspace = tk.Frame(container, bg=self.COR_BG)
        self.frame_workspace.pack(fill="both", expand=True, padx=0, pady=(0, 2))

        self.frame_sidebar_wrap = tk.Frame(
            self.frame_workspace, bg=t["sidebar_bg"], width=250,
            highlightbackground=self.COR_BORDER, highlightthickness=1)
        self.frame_sidebar_wrap.pack(side="left", fill="y", padx=(0, 8))
        self.frame_sidebar_wrap.pack_propagate(False)

        self.frame_sidebar_busca = tk.Frame(self.frame_sidebar_wrap, bg=t["sidebar_bg"], padx=6, pady=6)
        self.frame_sidebar_busca.pack(fill="x", side="top")
        self.var_sidebar_busca = tk.StringVar()
        self.entry_sidebar_busca = tk.Entry(
            self.frame_sidebar_busca, textvariable=self.var_sidebar_busca,
            font=("Segoe UI", 9), bg=t["entry_bg"], fg=t["entry_fg"],
            insertbackground=self.COR_CYAN, relief="solid", bd=1
        )
        self.entry_sidebar_busca.pack(fill="x", ipady=3)
        self.entry_sidebar_busca.insert(0, "🔎 Filtrar módulos...")
        def _sb_focus_in(_e):
            if self.var_sidebar_busca.get() == "🔎 Filtrar módulos...":
                self.entry_sidebar_busca.delete(0, tk.END)
        def _sb_focus_out(_e):
            if not self.var_sidebar_busca.get().strip():
                self.entry_sidebar_busca.insert(0, "🔎 Filtrar módulos...")
        self.entry_sidebar_busca.bind("<FocusIn>", _sb_focus_in)
        self.entry_sidebar_busca.bind("<FocusOut>", _sb_focus_out)
        self.var_sidebar_busca.trace_add("write", lambda *_: self._filtrar_sidebar())

        sidebar_scroll_box = tk.Frame(self.frame_sidebar_wrap, bg=t["sidebar_bg"])
        sidebar_scroll_box.pack(fill="both", expand=True)

        self.canvas_sidebar = tk.Canvas(
            sidebar_scroll_box, bg=t["sidebar_bg"], highlightthickness=0, bd=0, width=230)
        self.scroll_sidebar = ttk.Scrollbar(
            sidebar_scroll_box, orient="vertical", command=self.canvas_sidebar.yview)
        self.frame_sidebar_inner = tk.Frame(self.canvas_sidebar, bg=t["sidebar_bg"])
        self._sidebar_win_id = self.canvas_sidebar.create_window(
            (0, 0), window=self.frame_sidebar_inner, anchor="nw")
        self.canvas_sidebar.configure(yscrollcommand=self.scroll_sidebar.set)
        self.canvas_sidebar.pack(side="left", fill="both", expand=True)
        self.scroll_sidebar.pack(side="right", fill="y")

        def _ajustar_scroll_sidebar(_e=None):
            self.canvas_sidebar.configure(scrollregion=self.canvas_sidebar.bbox("all"))
            self.canvas_sidebar.itemconfig(self._sidebar_win_id, width=self.canvas_sidebar.winfo_width())

        self.frame_sidebar_inner.bind("<Configure>", _ajustar_scroll_sidebar)
        self.canvas_sidebar.bind("<Configure>", _ajustar_scroll_sidebar)

        def _on_sidebar_mousewheel(event):
            delta = int(-1 * (event.delta / 120)) if event.delta else 0
            if delta:
                self.canvas_sidebar.yview_scroll(delta, "units")

        self.frame_sidebar_wrap.bind("<Enter>", lambda _e=None: self.canvas_sidebar.bind_all("<MouseWheel>", _on_sidebar_mousewheel))
        self.frame_sidebar_wrap.bind("<Leave>", lambda _e=None: self.canvas_sidebar.unbind_all("<MouseWheel>"))
        self._sidebar_botoes: Dict[str, tk.Button] = {}
        self._sidebar_rows: Dict[str, Tuple[tk.Frame, tk.Frame]] = {}

        self.notebook = ttk.Notebook(self.frame_workspace, style="HiddenTabs.TNotebook")
        self.notebook.pack(side="left", fill="both", expand=True, padx=0, pady=0)
        self.notebook.bind("<<NotebookTabChanged>>", self._ao_mudar_aba)

        # TODAS AS ABAS ORIGINAIS PRESERVADAS + 2 NOVAS ABAS DE ALTO VALOR (READ-ONLY)
        tab_radar = ttk.Frame(self.notebook, padding=10)
        tab_telemetria = ttk.Frame(self.notebook, padding=10)
        tab_extrator = ttk.Frame(self.notebook, padding=10)
        tab_consulta_cnpj = ttk.Frame(self.notebook, padding=10)
        tab_atualizador_cnpj = ttk.Frame(self.notebook, padding=10)
        tab_lyceum = ttk.Frame(self.notebook, padding=10)
        tab_restituicoes = ttk.Frame(self.notebook, padding=10)
        tab_protheus_rest = ttk.Frame(self.notebook, padding=10)
        tab_configuracoes = ttk.Frame(self.notebook, padding=10)
        tab_documentos = ttk.Frame(self.notebook, padding=10)
        tab_agenda = ttk.Frame(self.notebook, padding=10)
        tab_tratamento_cartao = ttk.Frame(self.notebook, padding=10)
        tab_conciliacao_pix = ttk.Frame(self.notebook, padding=10)
        tab_repasse_anual = ttk.Frame(self.notebook, padding=10)
        tab_hub_financeiro = ttk.Frame(self.notebook, padding=10)
        tab_jarvis_ia = ttk.Frame(self.notebook, padding=10)

        self.notebook.add(tab_radar, text="  📡 Radar de Anomalias  ")
        self.notebook.add(tab_hub_financeiro, text="  🏦 Hub Financeiro  ")
        self.notebook.add(tab_repasse_anual, text="  📊 Repasse Anual  ")
        self.notebook.add(tab_jarvis_ia, text="  🤖 JARVIS IA  ")
        self.notebook.add(tab_telemetria, text="  🛰️ Telemetria & Console  ")
        self.notebook.add(tab_extrator, text="  🖨️ Extrator de Notas  ")
        self.notebook.add(tab_consulta_cnpj, text="  🏢 Consulta CNPJ / Polo  ")
        self.notebook.add(tab_atualizador_cnpj, text="  🔄 Atualizador CNPJ (ReceitaWS)  ")
        self.notebook.add(tab_lyceum, text="  🎓 Lyceum (RA x Polo)  ")
        self.notebook.add(tab_restituicoes, text="  💰 Consulta Restituições (Borderô)  ")
        self.notebook.add(tab_protheus_rest, text="  💰 Restituição Alunos  ")
        self.notebook.add(tab_documentos, text="  ✍️ Documentos para Assinatura  ")
        self.notebook.add(tab_agenda, text="  📅 Agenda & Avisos de Ausência  ")
        self.notebook.add(tab_tratamento_cartao, text="  💳 Tratamento Baixa Cartão  ")
        self.notebook.add(tab_conciliacao_pix, text="  💸 Conciliação PIX  ")
        self.notebook.add(tab_configuracoes, text="  ⚙️ Configurações & Ambiente  ")

        # ADMIN, CRIADOR e CREATOR mantêm acesso exclusivo à Administração.
        if role_admin in ("ADMIN", "CRIADOR", "CREATOR"):
            tab_admin = ttk.Frame(self.notebook, padding=10)
            self.notebook.add(tab_admin, text="  🛡️ Administração  ")
            self._criar_layout_administracao(tab_admin)

        if JARVIS_MODS is not None:
            JARVIS_MODS.criar_layout_radar_anomalias(self, tab_radar)
            JARVIS_MODS.criar_layout_telemetria_console(self, tab_telemetria)
        self._criar_layout_hub_financeiro(tab_hub_financeiro)
        self._criar_layout_repasse_anual(tab_repasse_anual)
        self._criar_painel_jarvis_ia_adm(tab_jarvis_ia)
        self._criar_layout_extrator(tab_extrator)
        self._criar_layout_consulta_cnpj(tab_consulta_cnpj)
        self._criar_layout_atualizador_cnpj(tab_atualizador_cnpj)
        self._criar_layout_lyceum(tab_lyceum)
        self._criar_layout_restituicoes(tab_restituicoes)
        self._criar_layout_protheus_restituicoes(tab_protheus_rest)
        self._criar_layout_configuracoes(tab_configuracoes)
        self._criar_layout_documentos_assinatura(tab_documentos)
        self._criar_layout_agenda(tab_agenda)
        self._criar_layout_tratamento_cartao(tab_tratamento_cartao)
        self._criar_layout_conciliacao_pix(tab_conciliacao_pix)
        self._aplicar_permissoes_abas()
        self._reconstruir_sidebar()
        self.frame_workspace.pack_forget()
        self._criar_tela_setores(container)

    def _reconstruir_sidebar(self):
        """Renderiza os botões da barra lateral inteligente sincronizados com abas permitidas e robôs ativos."""
        if not hasattr(self, "frame_sidebar_inner"):
            return
        t = self._tema_dict()
        for w in self.frame_sidebar_inner.winfo_children():
            w.destroy()
        self._sidebar_botoes = {}
        self._sidebar_rows = {}
        self._sidebar_rotulos_originais = {}
        try:
            atual = self.notebook.select()
        except Exception:
            atual = ""
        for tab_id in self.notebook.tabs():
            rotulo = self.notebook.tab(tab_id, "text").strip()
            self._sidebar_rotulos_originais[tab_id] = rotulo
            eh_atual = (tab_id == atual)
            row = tk.Frame(self.frame_sidebar_inner, bg=t["sidebar_bg"])
            row.pack(fill="x", padx=4, pady=2)
            bar = tk.Frame(row, width=4, bg="#FFED00" if eh_atual else t["sidebar_bg"])
            bar.pack(side="left", fill="y")
            btn = tk.Button(
                row, text=rotulo, anchor="w", font=("Segoe UI", 9, "bold"),
                bg=t["sidebar_active_bg"] if eh_atual else t["sidebar_btn_bg"],
                fg=t["sidebar_active_fg"] if eh_atual else t["sidebar_btn_fg"],
                activebackground=t["sidebar_btn_hover"], activeforeground=t["sidebar_btn_fg"],
                relief="flat", cursor="hand2", padx=8, pady=6,
                command=lambda tid=tab_id: self._selecionar_aba_sidebar(tid),
            )
            btn.pack(side="left", fill="x", expand=True)
            self._sidebar_botoes[tab_id] = btn
            self._sidebar_rows[tab_id] = (row, bar)
        self._atualizar_indicadores_sidebar_robos(self._sidebar_robos_ativos)
        self._filtrar_sidebar()
        self.frame_sidebar_inner.update_idletasks()
        self.canvas_sidebar.configure(scrollregion=self.canvas_sidebar.bbox("all"))

    def _filtrar_sidebar(self):
        if not hasattr(self, "var_sidebar_busca") or not hasattr(self, "_sidebar_rows"):
            return
        raw = self.var_sidebar_busca.get().strip()
        if raw == "🔎 Filtrar módulos...":
            raw = ""
        termo = JARVIS_HUD.normalizar_busca(raw) if JARVIS_HUD is not None else raw.lower()
        for tid, (row, _bar) in self._sidebar_rows.items():
            rot = self._sidebar_rotulos_originais.get(tid, "")
            alvo = JARVIS_HUD.normalizar_busca(rot) if JARVIS_HUD is not None else rot.lower()
            if not termo or termo in alvo:
                if not row.winfo_ismapped():
                    row.pack(fill="x", padx=4, pady=2)
            else:
                row.pack_forget()
        self.frame_sidebar_inner.update_idletasks()
        self.canvas_sidebar.configure(scrollregion=self.canvas_sidebar.bbox("all"))

    def _atualizar_indicadores_sidebar_robos(self, chaves_ativas: set):
        self._sidebar_robos_ativos = set(chaves_ativas)
        mapa = {
            "extrator": "extrator de notas", "protheus": "restituição alunos",
            "cartao": "tratamento baixa cartão", "pix": "conciliação pix",
            "lyceum": "lyceum", "cnpj": "atualizador cnpj",
            "repasse": "repasse anual", "hub": "hub financeiro",
            "jarvis_ia": "jarvis ia", "radar": "radar de anomalias",
        }
        ativos_frags = [mapa[k] for k in chaves_ativas if k in mapa]
        for tid, btn in getattr(self, "_sidebar_botoes", {}).items():
            base = self._sidebar_rotulos_originais.get(tid, "")
            rodando = any(f in base.lower() for f in ativos_frags)
            novo_txt = f"{base}  ⚡" if rodando else base
            try:
                if btn.cget("text") != novo_txt:
                    btn.config(text=novo_txt)
            except tk.TclError:
                pass

    def _selecionar_aba_sidebar(self, tab_id: str):
        try:
            if hasattr(self, "frame_setores"):
                self.frame_setores.pack_forget()
            if not self.frame_workspace.winfo_ismapped():
                self.frame_workspace.pack(fill="both", expand=True, padx=0, pady=(0, 2))
            self.notebook.select(tab_id)
            self._destacar_botao_sidebar(tab_id)
        except Exception:
            pass

    def _destacar_botao_sidebar(self, tab_ativa: str):
        t = self._tema_dict()
        for tid, btn in getattr(self, "_sidebar_botoes", {}).items():
            row_info = getattr(self, "_sidebar_rows", {}).get(tid)
            if tid == tab_ativa:
                btn.config(bg=t["sidebar_active_bg"], fg=t["sidebar_active_fg"])
                if row_info:
                    row_info[1].config(bg="#FFED00")
            else:
                btn.config(bg=t["sidebar_btn_bg"], fg=t["sidebar_btn_fg"])
                if row_info:
                    row_info[1].config(bg=t["sidebar_bg"])

    def _setor_usuario(self):
        user = self.state.usuario_ativo or {}
        return str(user.get("department") or user.get("setor") or "").strip().lower()

    def _criar_tela_setores(self, parent):
        """Hub de Comando inicial futurista; cards clicáveis 100% fiéis às abas permitidas pelo RBAC."""
        self.frame_setores = tk.Frame(parent, bg=self.COR_BG)
        self.frame_setores.pack(fill="both", expand=True, padx=6, pady=6)

        user = self.state.usuario_ativo or {}
        nome = str(user.get("full_name") or user.get("name") or user.get("username") or "Usuário").strip()
        setor = str(user.get("department") or user.get("setor") or "Setor não informado").strip()
        perfil = self._doc_perfil()
        hora = datetime.now().hour
        saudacao = "Bom dia" if hora < 12 else ("Boa tarde" if hora < 18 else "Boa noite")

        hero = tk.Frame(self.frame_setores, bg="#051B38", padx=22, pady=16,
                        highlightbackground="#00C8E8", highlightthickness=1)
        hero.pack(fill="x", pady=(0, 10))

        logo_png = AppConfig.resolver_recurso_asset("jarvis_unip_logo.png")
        if JARVIS_HUD is not None:
            JARVIS_HUD.JarvisArcCanvas(
                hero, size=100, bg="#051B38", logo_path=logo_png, show_logo=True, mode="IDLE"
            ).pack(side="left", padx=(0, 18))

        hero_txt = tk.Frame(hero, bg="#051B38")
        hero_txt.pack(side="left", fill="both", expand=True)
        tk.Label(hero_txt, text="J.A.R.V.I.S. UNIP  •  CENTRO DE COMANDO FINANCEIRO",
                 bg="#051B38", fg="#00E5FF", font=("Consolas", 9, "bold")).pack(anchor="w")
        tk.Label(hero_txt, text=f"{saudacao}, {nome}",
                 bg="#051B38", fg="#FFFFFF", font=("Segoe UI", 19, "bold")).pack(anchor="w", pady=(2, 2))
        tk.Label(hero_txt, text=f"Setor: {setor}   •   Perfil RBAC: {perfil}   •   Atalho rápido: Ctrl+K",
                 bg="#051B38", fg="#A8CBE8", font=("Segoe UI", 9, "bold")).pack(anchor="w")

        tk.Button(
            hero, text="▶  INICIAR ÁREA DE TRABALHO",
            command=self._iniciar_area_trabalho, bg="#FFED00", fg="#031224",
            activebackground="#00E5FF", activeforeground="#031224",
            relief="flat", cursor="hand2", font=("Segoe UI", 10, "bold"),
            padx=20, pady=12
        ).pack(side="right", padx=(12, 0))

        tk.Label(
            self.frame_setores, text="ACESSO RÁPIDO AOS SEUS MÓDULOS LIBERADOS",
            bg=self.COR_BG, fg=self.COR_MUTED, font=("Consolas", 9, "bold")
        ).pack(anchor="w", padx=4, pady=(0, 4))

        grid_wrap = tk.Frame(self.frame_setores, bg=self.COR_BG)
        grid_wrap.pack(fill="both", expand=True)

        abas_visiveis = list(self.notebook.tabs())
        cols = 4
        for c in range(cols):
            grid_wrap.columnconfigure(c, weight=1, uniform="modcard")

        descricoes = {
            "radar de anomalias": "Quarentenas WARNING, checkpoints Protheus e saúde MOCK_DATA",
            "telemetria": "Feed unificado de logs e console rápido J.A.R.V.I.S.",
            "hub financeiro": "Catálogo de redes MOCK_DATA e extração em lote Read-Only",
            "repasse anual": "Análise e alertas de planilhas de repasse anual",
            "jarvis ia": "Assistente corporativo 100% offline com RBAC",
            "extrator de notas": "Monitor Outlook, OCR, carimbo inteligente e impressão",
            "consulta cnpj": "Consulta rápida na base mestre de Polos e CNPJs",
            "atualizador cnpj": "Atualização cadastral automática via ReceitaWS",
            "lyceum": "Robô Selenium de consulta RA × Polo no Lyceum",
            "consulta restituições": "Pesquisa de borderôs e histórico de restituições",
            "restituição alunos": "Motor assistido Protheus 02.9.0006 via CDP 9222",
            "documentos para assinatura": "Fluxo de envio, devolução e assinatura digital",
            "agenda": "Controle de avisos de ausência e aprovações",
            "tratamento baixa cartão": "Automação Playwright ghost + leitura pdfplumber",
            "conciliação pix": "Gerador padronizado de fórmulas STEC/STRAD",
            "configurações": "Diagnóstico de ambiente, impressora e caminhos",
            "administração": "Gestão de usuários, permissões RBAC e auditoria",
        }

        for idx, tid in enumerate(abas_visiveis):
            rotulo = self.notebook.tab(tid, "text").strip()
            low = rotulo.lower()
            desc = next((d for k, d in descricoes.items() if k in low), "Módulo operacional corporativo UNIP")
            r, c = divmod(idx, cols)

            card = tk.Frame(
                grid_wrap, bg=self.COR_CARD, cursor="hand2",
                highlightbackground=self.COR_BORDER, highlightthickness=1
            )
            card.grid(row=r, column=c, sticky="nsew", padx=4, pady=4)
            cor_topo = "#FFED00" if ("admin" in low or "radar" in low) else "#00C8E8"
            tk.Frame(card, bg=cor_topo, height=3).pack(fill="x", side="top")

            inner = tk.Frame(card, bg=self.COR_CARD, padx=10, pady=8, cursor="hand2")
            inner.pack(fill="both", expand=True)
            lbl_t = tk.Label(
                inner, text=rotulo, bg=self.COR_CARD,
                fg="#F0F9FF" if self.tema_atual == "dark" else self.COR_NAVY,
                font=("Segoe UI", 9, "bold"), anchor="w", justify="left"
            )
            lbl_t.pack(fill="x")
            lbl_d = tk.Label(
                inner, text=desc, bg=self.COR_CARD, fg=self.COR_MUTED,
                font=("Segoe UI", 8), anchor="w", justify="left", wraplength=240
            )
            lbl_d.pack(fill="x", pady=(3, 0))

            for w_part in (card, inner, lbl_t, lbl_d):
                w_part.bind("<Button-1>", lambda _e, t_id=tid: self._selecionar_aba_sidebar(t_id))
                w_part.bind("<Enter>", lambda _e, bx=card: bx.config(highlightbackground="#00E5FF", highlightthickness=2))
                w_part.bind("<Leave>", lambda _e, bx=card: bx.config(highlightbackground=self.COR_BORDER, highlightthickness=1))

    def _iniciar_area_trabalho(self):
        """Abre a área de trabalho com apenas as abas permitidas para a conta."""
        permissoes = self._permissoes_efetivas()
        self._aplicar_permissoes_abas()
        abas = [tab_id for tab_id in self.notebook.tabs()
                if "administração" not in self.notebook.tab(tab_id, "text").lower()
                and "auditoria" not in self.notebook.tab(tab_id, "text").lower()]
        if not abas:
            messagebox.showwarning("Nenhum módulo liberado",
                                   "Sua conta ainda não possui módulos liberados. Fale com a gerência ou com o ADM.")
            return
        self.frame_setores.pack_forget()
        self.frame_workspace.pack(fill="both", expand=True, padx=0, pady=(0, 2))
        self._reconstruir_sidebar()
        # Seleciona a primeira aba visível/liberada, evitando entrar em módulo revogado.
        self.notebook.select(abas[0])
        self._destacar_botao_sidebar(abas[0])

    def _abrir_modulo_setor(self, chave):
        if chave != "admin" and not self._permissoes_efetivas().get(chave, False):
            messagebox.showerror(
                "Acesso não autorizado", "Este módulo não está liberado para sua conta. Solicite ao ADM a revisão das permissões.")
            return
        if chave == "admin":
            if self._doc_perfil() != "CRIADOR":
                messagebox.showerror(
                    "Acesso restrito", "Somente o perfil ADM/Criador pode abrir o painel administrativo.")
                return
            # O Criador já possui todas as abas; o botão ADM seleciona a área administrativa.
            encontrado = None
            for tab_id in self.notebook.tabs():
                rotulo = self.notebook.tab(tab_id, "text").lower()
                if "administração" in rotulo or "auditoria" in rotulo:
                    encontrado = tab_id
                    break
            if encontrado is None:
                messagebox.showwarning(
                    "Painel ADM", "A aba de Administração & Auditoria não foi encontrada.")
                return
            self._selecionar_aba_sidebar(encontrado)
        else:
            aliases = {
                "extrator": "Extrator de Notas", "cnpj": "Consulta CNPJ / Polo",
                "atualizador": "Atualizador CNPJ", "lyceum": "Lyceum (RA x Polo)",
                "restituicoes": "Consulta Restituições",
                "protheus_restituicoes": "Restituição Alunos",
                "documentos": "Documentos para Assinatura",
                "agenda": "Agenda & Avisos", "configuracoes": "Configurações & Ambiente"
            }
            alvo = aliases.get(chave, "")
            encontrado = None
            for tab_id in self.notebook.tabs():
                if alvo.lower() in self.notebook.tab(tab_id, "text").lower():
                    encontrado = tab_id
                    break
            if encontrado is None:
                messagebox.showwarning(
                    "Módulo indisponível", "Esse módulo não está liberado para seu perfil/setor.")
                return
            self.notebook.select(encontrado)
        self.frame_setores.pack_forget()
        self.notebook.pack(fill="both", expand=True,
                           padx=0, pady=(0, 2), anchor="nw")

    def _voltar_tela_setores(self):
        if hasattr(self, "frame_workspace"):
            self.frame_workspace.pack_forget()
        elif hasattr(self, "notebook"):
            self.notebook.pack_forget()
        if hasattr(self, "frame_setores"):
            self.frame_setores.pack(fill="both", expand=True, padx=12, pady=12)

    def _atualizar_badge_notificacoes(self):
        if not hasattr(self, "btn_notificacoes"):
            return
        try:
            total = DBManager.contar_notificacoes_nao_lidas(
                self.state.usuario_ativo or {})
            self.btn_notificacoes.configure(
                text=f"🔔 Notificações ({total})",
                bg="#7B2636" if total else "#07334A",
                fg="white" if total else self.COR_CYAN)
        except Exception:
            logger.exception(
                "Não foi possível atualizar o contador de notificações")

    def _ciclo_atualizacao_notificacoes(self):
        try:
            if self.root.winfo_exists():
                total = DBManager.contar_notificacoes_nao_lidas(
                    self.state.usuario_ativo or {})
                anterior = getattr(self, "_notificacoes_ultimo_total", total)
                self._atualizar_badge_notificacoes()
                if total > anterior:
                    self._mostrar_toast_notificacao(total - anterior)
                self._notificacoes_ultimo_total = total
                self.root.after(15000, self._ciclo_atualizacao_notificacoes)
        except tk.TclError:
            pass
        except Exception:
            logger.exception(
                "Falha ao atualizar notificações em segundo plano")

    def _mostrar_toast_notificacao(self, quantidade=1):
        """Aviso discreto na tela quando chega uma nova notificação."""
        try:
            toast = tk.Toplevel(self.root)
            toast.title("J.A.R.V.I.S. UNIP")
            toast.configure(bg=self.COR_CARD)
            toast.overrideredirect(True)
            toast.attributes("-topmost", True)
            largura, altura = 360, 112
            x = self.root.winfo_rootx() + max(10, self.root.winfo_width() - largura - 24)
            y = self.root.winfo_rooty() + max(10, self.root.winfo_height() - altura - 55)
            toast.geometry(f"{largura}x{altura}+{x}+{y}")
            outer = tk.Frame(toast, bg=self.COR_CARD, highlightbackground=self.COR_CYAN,
                             highlightthickness=1, padx=14, pady=10)
            outer.pack(fill="both", expand=True)
            tk.Label(outer, text="🔔  NOVA NOTIFICAÇÃO", bg=self.COR_CARD, fg=self.COR_CYAN,
                     font=("Segoe UI", 10, "bold")).pack(anchor="w")
            texto = "Você recebeu uma nova atualização." if quantidade == 1 else f"Você recebeu {quantidade} novas atualizações."
            tk.Label(outer, text=texto, bg=self.COR_CARD, fg=self.COR_TEXTO,
                     font=("Segoe UI", 9)).pack(anchor="w", pady=(5, 7))
            tk.Button(outer, text="Abrir central", command=lambda: (toast.destroy(), self._abrir_central_notificacoes()),
                      bg="#075578", fg="white", relief="flat", cursor="hand2", padx=8, pady=3).pack(anchor="e")
            toast.after(8000, lambda: toast.destroy()
                        if toast.winfo_exists() else None)
        except Exception:
            logger.exception("Não foi possível mostrar o aviso visual")

    def _abrir_central_notificacoes(self):
        usuario = self.state.usuario_ativo or {}
        win = tk.Toplevel(self.root)
        win.title("Notificações | J.A.R.V.I.S. UNIP")
        win.geometry("1040x650")
        win.minsize(820, 520)
        win.configure(bg=self.COR_BG)
        win.transient(self.root)
        cab = tk.Frame(win, bg=self.COR_NAVY, padx=18, pady=12)
        cab.pack(fill="x")
        tk.Label(cab, text="CENTRAL DE NOTIFICAÇÕES", bg=self.COR_NAVY, fg=self.COR_CYAN,
                 font=("Segoe UI", 15, "bold")).pack(anchor="w")
        tk.Label(cab, text="Marque avisos como lidos ou exclua notificações individualmente ou em lote.",
                 bg=self.COR_NAVY, fg=self.COR_MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(4, 0))
        body = tk.Frame(win, bg=self.COR_BG, padx=12, pady=10)
        body.pack(fill="both", expand=True)
        cols = ("estado", "data", "tipo", "titulo", "mensagem")
        style = ttk.Style(win)
        try:
            style.configure("Notificacoes.Treeview", background="#101C2A", foreground="#FFFFFF",
                            fieldbackground="#101C2A", rowheight=27, font=("Segoe UI", 9))
            style.configure("Notificacoes.Treeview.Heading", background="#17334A", foreground="#FFFFFF",
                            font=("Segoe UI", 9, "bold"))
            style.map("Notificacoes.Treeview", background=[("selected", "#087EAD")],
                      foreground=[("selected", "#FFFFFF")])
        except Exception:
            pass
        holder = tk.Frame(body, bg=self.COR_BG)
        holder.pack(fill="both", expand=True)
        tree = ttk.Treeview(holder, columns=cols, show="headings", height=10,
                            selectmode="extended", style="Notificacoes.Treeview")
        for col, title, width in (("estado", "Estado", 85), ("data", "Data", 145), ("tipo", "Tipo", 105), ("titulo", "Notificação", 220), ("mensagem", "Detalhes", 390)):
            tree.heading(col, text=title)
            tree.column(col, width=width, anchor="w")
        vsb = ttk.Scrollbar(holder, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(holder, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        mapa = {}
        empty_label = tk.Label(body, text="Você está em dia. Nenhuma notificação foi registrada.",
                               bg=self.COR_BG, fg=self.COR_MUTED, font=("Segoe UI", 11))

        def carregar():
            nonlocal mapa
            for iid in tree.get_children():
                tree.delete(iid)
            registros = DBManager.listar_notificacoes(usuario)
            mapa = {str(r["id"]): r for r in registros}
            for r in registros:
                estado = "NOVA" if not r.get("lida_em") else "LIDA"
                tree.insert("", "end", iid=str(r["id"]), values=(estado, r.get(
                    "criado_em", ""), r.get("tipo", "INFO"), r.get("titulo", ""), r.get("mensagem", "")))
            if registros:
                empty_label.pack_forget()
            else:
                empty_label.pack(pady=10)
            self._atualizar_badge_notificacoes()
            self._notificacoes_ultimo_total = DBManager.contar_notificacoes_nao_lidas(
                usuario)

        def marcar_selecionadas():
            selecionadas = tree.selection()
            if not selecionadas:
                messagebox.showinfo(
                    "Selecione", "Selecione uma ou mais notificações para marcar como lidas.", parent=win)
                return
            quantidade = 0
            for iid in selecionadas:
                registro = mapa.get(str(iid), {})
                if registro and not registro.get("lida_em"):
                    DBManager.marcar_notificacao_lida(int(iid), usuario)
                    quantidade += 1
            carregar()
            messagebox.showinfo(
                "Notificações", f"{quantidade} notificação(ões) selecionada(s) marcada(s) como lida(s).", parent=win)

        def marcar_todas():
            quantidade = DBManager.marcar_todas_notificacoes_lidas(usuario)
            carregar()
            messagebox.showinfo(
                "Notificações", f"{quantidade} notificação(ões) marcada(s) como lida(s).", parent=win)

        def excluir_selecionadas():
            selecionadas = tree.selection()
            if not selecionadas:
                messagebox.showinfo(
                    "Selecione", "Selecione uma ou mais notificações para excluir.", parent=win)
                return
            if not messagebox.askyesno("Confirmar exclusão", f"Excluir {len(selecionadas)} notificação(ões) selecionada(s)?", parent=win):
                return
            removidas = sum(
                1 for iid in selecionadas if DBManager.excluir_notificacao(int(iid), usuario))
            carregar()
            messagebox.showinfo(
                "Notificações", f"{removidas} notificação(ões) excluída(s).", parent=win)

        def excluir_todas():
            if not mapa:
                messagebox.showinfo(
                    "Notificações", "Não há notificações para excluir.", parent=win)
                return
            if not messagebox.askyesno("Excluir todas", "Deseja excluir TODAS as suas notificações? Esta ação não pode ser desfeita.", icon="warning", parent=win):
                return
            removidas = DBManager.excluir_todas_notificacoes(usuario)
            carregar()
            messagebox.showinfo(
                "Notificações", f"{removidas} notificação(ões) excluída(s).", parent=win)

        def abrir_selecionada():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo(
                    "Selecione uma notificação", "Selecione uma notificação para abrir.", parent=win)
                return
            r = mapa.get(sel[0], {})
            DBManager.marcar_notificacao_lida(int(sel[0]), usuario)
            self._atualizar_badge_notificacoes()
            self._notificacoes_ultimo_total = DBManager.contar_notificacoes_nao_lidas(
                usuario)
            recurso = r.get("recurso", "")
            if recurso == "DOCUMENTOS_ASSINATURA" and hasattr(self, "_doc_tree"):
                self._doc_atualizar_lista()
                for tab_id in self.notebook.tabs():
                    if "Documentos para Assinatura" in self.notebook.tab(tab_id, "text"):
                        self.notebook.select(tab_id)
                        break
                rid = r.get("recurso_id", "")
                if rid and self._doc_tree.exists(rid):
                    self._doc_tree.selection_set(rid)
                    self._doc_tree.focus(rid)
                    self._doc_tree.see(rid)
            elif recurso == "AGENDA_AUSENCIAS":
                self._agenda_atualizar()
                for tab_id in self.notebook.tabs():
                    if "Agenda & Avisos" in self.notebook.tab(tab_id, "text"):
                        self.notebook.select(tab_id)
                        break
                rid = r.get("recurso_id", "")
                if rid and hasattr(self, "_agenda_tree") and self._agenda_tree.exists(rid):
                    self._agenda_tree.selection_set(rid)
                    self._agenda_tree.focus(rid)
                    self._agenda_tree.see(rid)
            carregar()
            win.destroy()

        # Ações em duas linhas para que os botões não fiquem cortados em telas menores.
        actions = tk.Frame(win, bg=self.COR_BG, padx=12, pady=8)
        actions.pack(fill="x", before=body)
        linha1 = tk.Frame(actions, bg=self.COR_BG)
        linha1.pack(fill="x", pady=(0, 5))
        linha2 = tk.Frame(actions, bg=self.COR_BG)
        linha2.pack(fill="x")

        def action_button(parent, text, command, color="#075578", fg="white"):
            return tk.Button(parent, text=text, command=command, bg=color, fg="#FFFFFF",
                             activebackground="#0B4B67", activeforeground="#FFFFFF",
                             disabledforeground="#FFFFFF", relief="flat",
                             font=("Segoe UI", 9, "bold"), padx=10, pady=7,
                             cursor="hand2", takefocus=True)

        action_button(linha1, "↗ Abrir selecionada",
                      abrir_selecionada).pack(side="left", padx=(0, 7))
        action_button(linha1, "✓ Marcar selecionada(s) como lida(s)",
                      marcar_selecionadas, "#0B4B3A").pack(side="left", padx=(0, 7))
        action_button(linha1, "✓ Marcar todas como lidas",
                      marcar_todas, "#126047").pack(side="left", padx=(0, 7))
        action_button(linha2, "🗑 Excluir selecionada(s)",
                      excluir_selecionadas, "#5A2630").pack(side="left", padx=(0, 7))
        action_button(linha2, "🗑 Excluir todas", excluir_todas,
                      "#7A202B").pack(side="left", padx=(0, 7))
        action_button(linha2, "↻ Atualizar", carregar,
                      "#0B2434").pack(side="left", padx=(0, 7))
        action_button(linha2, "🚪 Fechar", win.destroy,
                      self.COR_RED).pack(side="right")
        carregar()

    def _logout(self):
        resp = messagebox.askyesno(
            "Sair", "Deseja realmente encerrar sua sessão de trabalho?")
        if resp:
            DBManager.gravar_auditoria(self.state.usuario_ativo, "LOGOUT", "AUTH", str(
                self.state.usuario_ativo.get("id")), "Logout realizado pelo usuário.")
            self._parar_workers_ativos()
            ProcessLock.liberar()
            self.root.destroy()
            main()

    def _criar_layout_tratamento_cartao(self, tab):
        """Interface nativa para executar o tratamento de baixa de cartão integrado."""
        base = tk.Frame(tab, bg=self.COR_CARD, padx=14, pady=14)
        base.pack(fill="both", expand=True)
        tk.Label(base, text="TRATAMENTO BAIXA CARTÃO", bg=self.COR_CARD, fg=self.COR_NAVY,
                 font=("Segoe UI", 15, "bold")).pack(anchor="w", pady=(0, 5))
        tk.Label(base, text="Consulta os pedidos da planilha em segundo plano (navegador oculto / headless), baixa e lê os PDFs, preenche a coluna B e gera os arquivos consolidados. A autenticação no portal UNIP ocorre automaticamente via variáveis de ambiente (CENTRAL_EAD_CARTAO_USUARIO / CENTRAL_EAD_CARTAO_SENHA) ou arquivo seguro externo.",
                 bg=self.COR_CARD, fg=self.COR_TEXTO, font=("Segoe UI", 9), wraplength=950, justify="left").pack(anchor="w", pady=(0, 12))

        grid = tk.Frame(base, bg=self.COR_CARD)
        grid.pack(fill="x")
        self.cartao_planilha_var = tk.StringVar(
            value=r".\mock_data\Pesquisa_RA_DEMO.xlsx")
        self.cartao_saida_var = tk.StringVar(
            value=r".\mock_data\saida_cartao")

        tk.Label(grid, text="Planilha de pesquisa RA:", bg=self.COR_CARD,
                 fg=self.COR_TEXTO).grid(row=0, column=0, sticky="w", pady=5)
        tk.Entry(grid, textvariable=self.cartao_planilha_var, bg="#FFFFFF", fg=self.COR_TEXTO,
                 insertbackground=self.COR_NAVY, relief="solid", bd=1).grid(row=0, column=1, sticky="ew", padx=7, pady=5)
        tk.Button(grid, text="Procurar...", command=self._cartao_procurar_planilha,
                  bg=self.COR_NAVY, fg="#FFFFFF", relief="flat").grid(row=0, column=2, padx=3)
        tk.Label(grid, text="Pasta de saída:", bg=self.COR_CARD,
                 fg=self.COR_TEXTO).grid(row=1, column=0, sticky="w", pady=5)
        tk.Entry(grid, textvariable=self.cartao_saida_var, bg="#FFFFFF", fg=self.COR_TEXTO,
                 insertbackground=self.COR_NAVY, relief="solid", bd=1).grid(row=1, column=1, sticky="ew", padx=7, pady=5)
        tk.Button(grid, text="Procurar...", command=self._cartao_procurar_saida,
                  bg=self.COR_NAVY, fg="#FFFFFF", relief="flat").grid(row=1, column=2, padx=3)
        grid.columnconfigure(1, weight=1)

        linha_botoes = tk.Frame(base, bg=self.COR_CARD)
        linha_botoes.pack(anchor="w", fill="x", pady=(12, 8))
        self.btn_cartao_iniciar = tk.Button(linha_botoes, text="▶ INICIAR TRATAMENTO BAIXA CARTÃO", command=self._cartao_iniciar,
                                            bg="#087EA4", fg="#FFFFFF", activebackground="#0A9BC9", activeforeground="#FFFFFF",
                                            font=("Segoe UI", 10, "bold"), relief="flat", padx=16, pady=9, cursor="hand2")
        self.btn_cartao_iniciar.pack(side="left", padx=(0, 8))
        self.btn_cartao_parar = tk.Button(linha_botoes, text="⏹ PARAR TRATAMENTO", command=self._cartao_parar,
                                          bg="#8B2635", fg="#FFFFFF", activebackground="#B83245", activeforeground="#FFFFFF",
                                          font=("Segoe UI", 10, "bold"), relief="flat", padx=16, pady=9, cursor="hand2", state="disabled")
        self.btn_cartao_parar.pack(side="left")
        self.lbl_cartao_status = tk.Label(
            base, text="Pronto para iniciar.", bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"))
        self.lbl_cartao_status.pack(anchor="w", pady=(0, 6))
        self.txt_cartao_log = scrolledtext.ScrolledText(base, height=12, bg="#F8FAFC", fg="#0F172A", insertbackground="#07366A",
                                                        font=("Consolas", 9), relief="solid", bd=1, wrap="word")
        self.txt_cartao_log.pack(fill="both", expand=True)
        self._cartao_em_execucao = False
        self._cartao_stop_event = threading.Event()

    def _cartao_procurar_planilha(self):
        caminho = filedialog.askopenfilename(title="Selecione a planilha de pesquisa RA", filetypes=[
                                             ("Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.cartao_planilha_var.set(caminho)

    def _cartao_procurar_saida(self):
        caminho = filedialog.askdirectory(
            title="Selecione a pasta de saída dos PDFs e relatórios")
        if caminho:
            self.cartao_saida_var.set(caminho)

    def _cartao_log(self, mensagem):
        def atualizar():
            try:
                if self.hud_robo is not None:
                    self.hud_robo.registrar_atividade("cartao", str(mensagem))
                self.txt_cartao_log.insert(tk.END, str(mensagem) + "\n")
                self.txt_cartao_log.see(tk.END)
            except tk.TclError:
                pass
        self.root.after(0, atualizar)

    def _cartao_parar(self):
        if not self._cartao_em_execucao:
            return
        self._cartao_stop_event.set()
        self.btn_cartao_parar.config(state="disabled")
        self.lbl_cartao_status.config(
            text="Solicitando parada segura... aguarde a etapa atual terminar.", fg="#FFC857")
        self._cartao_log(
            "⏹ Solicitação de parada recebida. O pedido atual poderá terminar antes do encerramento.")

    def _cartao_iniciar(self):
        if self._cartao_em_execucao:
            messagebox.showinfo(
                "Tratamento em andamento", "O tratamento de baixa de cartão já está em execução.", parent=self.root)
            return
        planilha = self.cartao_planilha_var.get().strip()
        pasta_saida = self.cartao_saida_var.get().strip()
        if not planilha or not os.path.isfile(planilha):
            messagebox.showerror(
                "Planilha não encontrada", "Selecione uma planilha .xlsx válida.", parent=self.root)
            return
        if not pasta_saida:
            messagebox.showwarning(
                "Dados obrigatórios", "Informe a pasta de saída.", parent=self.root)
            return
        try:
            os.makedirs(pasta_saida, exist_ok=True)
        except Exception as exc:
            messagebox.showerror(
                "Pasta de saída", f"Não foi possível criar/acessar a pasta de saída:\n{exc}", parent=self.root)
            return
        self._cartao_em_execucao = True
        self._cartao_stop_event.clear()
        self.btn_cartao_iniciar.config(state="disabled")
        self.btn_cartao_parar.config(state="normal")
        self.lbl_cartao_status.config(
            text="Executando em modo oculto (ghost)...", fg="#FFC857")
        self.txt_cartao_log.delete("1.0", tk.END)
        self._cartao_log(
            "Iniciando o tratamento em modo ghost: o navegador será executado em segundo plano, sem janela visível.")

        def trabalhador():
            try:
                from playwright.sync_api import sync_playwright
                import pdfplumber
                from openpyxl import load_workbook
                with sync_playwright() as playwright:
                    _cartao_run(playwright, Path(planilha), Path(
                        pasta_saida), self._cartao_log, self._cartao_stop_event)
                if self._cartao_stop_event.is_set():
                    self.root.after(0, lambda: self.lbl_cartao_status.config(
                        text="Tratamento interrompido pelo usuário.", fg="#FFC857"))
                    self._cartao_log(
                        "Tratamento interrompido. Resultados já gravados foram preservados.")
                else:
                    self.root.after(0, lambda: self.lbl_cartao_status.config(
                        text="Concluído.", fg="#000000"))
                    self._cartao_log("Processamento finalizado.")
            except Exception as exc:
                self._cartao_log(f"ERRO: {type(exc).__name__}: {exc}")
                self.root.after(0, lambda: self.lbl_cartao_status.config(
                    text="Finalizado com erro. Consulte o log.", fg="#FF7070"))
            finally:
                def liberar():
                    self._cartao_em_execucao = False
                    try:
                        self.btn_cartao_iniciar.config(state="normal")
                        self.btn_cartao_parar.config(state="disabled")
                    except tk.TclError:
                        pass
                self.root.after(0, liberar)
        threading.Thread(target=trabalhador, daemon=True,
                         name="TratamentoBaixaCartao").start()

    def _criar_layout_conciliacao_pix(self, tab):
        """Interface nativa para geração de fórmulas da Conciliação PIX (integrado de Planilha de pix.py)."""
        base = tk.Frame(tab, bg=self.COR_CARD, padx=14, pady=14)
        base.pack(fill="both", expand=True)
        tk.Label(base, text="CONCILIAÇÃO PIX — GERADOR DE FÓRMULAS", bg=self.COR_CARD, fg=self.COR_NAVY,
                 font=("Segoe UI", 15, "bold")).pack(anchor="w", pady=(0, 5))
        tk.Label(base, text="Aplica as fórmulas padronizadas nas abas BASE STEC & STRAD, BASE EXTRATO, BX BCO e CONCILIACAO PIX AUTO (até 50.000 linhas) e salva uma cópia com sufixo _CORRIGIDA.xlsx na mesma pasta.",
                 bg=self.COR_CARD, fg=self.COR_TEXTO, font=("Segoe UI", 9), wraplength=950, justify="left").pack(anchor="w", pady=(0, 12))

        grid = tk.Frame(base, bg=self.COR_CARD)
        grid.pack(fill="x")
        padrao_pix = os.path.join(
            AppConfig.PASTA_CONCILIACAO_PIX_PADRAO, "sample_pix_demo.xlsx")
        self.pix_planilha_var = tk.StringVar(value=padrao_pix)

        tk.Label(grid, text="Planilha de Conciliação PIX:", bg=self.COR_CARD,
                 fg=self.COR_TEXTO).grid(row=0, column=0, sticky="w", pady=5)
        tk.Entry(grid, textvariable=self.pix_planilha_var, bg="#FFFFFF", fg=self.COR_TEXTO,
                 insertbackground=self.COR_NAVY, relief="solid", bd=1).grid(row=0, column=1, sticky="ew", padx=7, pady=5)
        tk.Button(grid, text="Procurar...", command=self._pix_procurar_planilha,
                  bg=self.COR_NAVY, fg="#FFFFFF", relief="flat").grid(row=0, column=2, padx=3)
        grid.columnconfigure(1, weight=1)

        linha_botoes = tk.Frame(base, bg=self.COR_CARD)
        linha_botoes.pack(anchor="w", fill="x", pady=(12, 8))
        self.btn_pix_executar = tk.Button(
            linha_botoes, text="▶ GERAR PLANILHA PIX CORRIGIDA", command=self._pix_iniciar,
            bg="#087EA4", fg="#FFFFFF", activebackground="#0A9BC9", activeforeground="#FFFFFF",
            font=("Segoe UI", 10, "bold"), relief="flat", padx=16, pady=9, cursor="hand2")
        self.btn_pix_executar.pack(side="left")

        self.lbl_pix_status = tk.Label(
            base, text="Pronto para processar.", bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"))
        self.lbl_pix_status.pack(anchor="w", pady=(0, 6))
        self.txt_pix_log = scrolledtext.ScrolledText(
            base, height=12, bg="#F8FAFC", fg="#0F172A", insertbackground="#07366A",
            font=("Consolas", 9), relief="solid", bd=1, wrap="word")
        self.txt_pix_log.pack(fill="both", expand=True)
        self._pix_em_execucao = False

    def _pix_procurar_planilha(self):
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de Conciliação PIX",
            initialdir=AppConfig.PASTA_CONCILIACAO_PIX_PADRAO if os.path.isdir(
                AppConfig.PASTA_CONCILIACAO_PIX_PADRAO) else None,
            filetypes=[("Excel", "*.xlsx"), ("Todos os arquivos", "*.*")])
        if caminho:
            self.pix_planilha_var.set(caminho)

    def _pix_log(self, mensagem: str):
        def atualizar():
            try:
                if self.hud_robo is not None:
                    self.hud_robo.registrar_atividade("pix", mensagem)
                timestamp = datetime.now().strftime("%H:%M:%S")
                self.txt_pix_log.insert(tk.END, f"[{timestamp}] {mensagem}\n")
                self.txt_pix_log.see(tk.END)
            except tk.TclError:
                pass
        self.root.after(0, atualizar)

    def _pix_iniciar(self):
        if self._pix_em_execucao:
            messagebox.showinfo(
                "Em andamento", "A conciliação PIX já está em execução.", parent=self.root)
            return

        caminho_str = self.pix_planilha_var.get().strip()
        caminho_entrada = Path(caminho_str) if caminho_str else None
        if not caminho_entrada or not caminho_entrada.is_file():
            pasta_base = Path(AppConfig.PASTA_CONCILIACAO_PIX_PADRAO)
            if pasta_base.is_dir():
                candidatos = [
                    p for p in pasta_base.glob("*.xlsx")
                    if not p.name.startswith("~$") and not p.name.endswith("_CORRIGIDA.xlsx")
                ]
                if candidatos:
                    caminho_entrada = max(candidatos, key=lambda p: p.stat().st_mtime)
                    self.pix_planilha_var.set(str(caminho_entrada))

        if not caminho_entrada or not caminho_entrada.is_file():
            messagebox.showerror(
                "Planilha não encontrada",
                f"Selecione uma planilha .xlsx válida para Conciliação PIX.\nCaminho informado: {caminho_str}",
                parent=self.root)
            return

        self._pix_em_execucao = True
        self.btn_pix_executar.config(state="disabled")
        self.lbl_pix_status.config(text="Processando fórmulas PIX...", fg="#FFC857")
        self.txt_pix_log.delete("1.0", tk.END)

        def trabalhador_pix():
            try:
                saida = executar_conciliacao_pix(caminho_entrada, self._pix_log)
                self.root.after(0, lambda: self.lbl_pix_status.config(
                    text=f"Concluído: {saida.name}", fg="#000000"))
            except Exception as exc:
                self._pix_log(f"❌ ERRO: {type(exc).__name__}: {exc}")
                self.root.after(0, lambda: self.lbl_pix_status.config(
                    text="Finalizado com erro. Consulte o log.", fg="#FF7070"))
            finally:
                def liberar():
                    self._pix_em_execucao = False
                    try:
                        self.btn_pix_executar.config(state="normal")
                    except tk.TclError:
                        pass
                self.root.after(0, liberar)

        threading.Thread(target=trabalhador_pix, daemon=True,
                         name="Worker-ConciliacaoPIX").start()

    # ==========================================================================
    # ABA: REPASSE ANUAL (READ-ONLY SOBRE .\mock_data)
    # ==========================================================================
    @staticmethod
    def _destino_exportacao_seguro(caminho_destino: str) -> bool:
        r"""Garante que exportações não escrevam nas áreas READ-ONLY (./mock_data/fechamento/ ou .\mock_data)."""
        norm = os.path.normcase(os.path.abspath(caminho_destino))
        bloqueados = (
            os.path.normcase("./mock_data/fechamento"),
            os.path.normcase(r".\mock_data"),
        )
        return not any(norm.startswith(b) for b in bloqueados)

    def _criar_layout_repasse_anual(self, tab):
        base = tk.Frame(tab, bg=self.COR_CARD, padx=14, pady=12)
        base.pack(fill="both", expand=True)

        topo = tk.Frame(base, bg=self.COR_CARD)
        topo.pack(fill="x", pady=(0, 8))
        tk.Label(topo, text="REPASSE ANUAL — CONSULTA READ-ONLY & ALERTAS",
                 bg=self.COR_CARD, fg=self.COR_NAVY, font=("Segoe UI", 14, "bold")).pack(anchor="w")
        tk.Label(topo, text="Leitura estritamente somente-leitura (sem editar a planilha na rede). Filtre por polo, valor, data/mês ou assunto/NF e identifique meses zerados ou sem nota.",
                 bg=self.COR_CARD, fg=self.COR_MUTED, font=("Segoe UI", 9), wraplength=1050, justify="left").pack(anchor="w", pady=(2, 0))

        # Linha 1: Seletor de arquivo .xlsx e aba
        frm_arq = tk.Frame(base, bg=self.COR_CARD)
        frm_arq.pack(fill="x", pady=(0, 6))
        self.repasse_arquivo_var = tk.StringVar(value=AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO)
        self.repasse_aba_var = tk.StringVar(value="REPASSES")

        tk.Label(frm_arq, text="Planilha (.xlsx):", bg=self.COR_CARD, fg=self.COR_TEXTO).grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(frm_arq, textvariable=self.repasse_arquivo_var).grid(row=0, column=1, sticky="ew", padx=(0, 6))
        ttk.Button(frm_arq, text="📂 Selecionar...", command=self._repasse_selecionar_arquivo).grid(row=0, column=2, padx=2)
        ttk.Button(frm_arq, text="📌 Repasse Anual", command=lambda: self._repasse_definir_atalho(AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO)).grid(row=0, column=3, padx=2)
        ttk.Button(frm_arq, text="📌 Preceptores", command=lambda: self._repasse_definir_atalho(AppConfig.PLANILHA_REPASSE_PRECEPTORES_PADRAO)).grid(row=0, column=4, padx=2)
        frm_arq.columnconfigure(1, weight=1)

        frm_aba = tk.Frame(base, bg=self.COR_CARD)
        frm_aba.pack(fill="x", pady=(0, 8))
        tk.Label(frm_aba, text="Aba da Planilha:", bg=self.COR_CARD, fg=self.COR_TEXTO).pack(side="left", padx=(0, 6))
        self.cb_repasse_aba = ttk.Combobox(frm_aba, textvariable=self.repasse_aba_var, width=26, state="readonly")
        self.cb_repasse_aba.pack(side="left", padx=(0, 8))
        self.btn_repasse_carregar = tk.Button(
            frm_aba, text="▶ CARREGAR (READ-ONLY)", command=self._repasse_carregar_async,
            bg="#0B5ED7", fg="#FFFFFF", activebackground="#084298", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=12, pady=5, cursor="hand2")
        self.btn_repasse_carregar.pack(side="left", padx=3)
        self.btn_repasse_parar = tk.Button(
            frm_aba, text="⏹ PARAR", command=self._repasse_parar,
            bg=self.COR_RED, fg="#FFFFFF", activebackground="#8F2A38", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=10, pady=5, cursor="hand2", state="disabled")
        self.btn_repasse_parar.pack(side="left", padx=3)
        ttk.Button(frm_aba, text="📥 Exportar XLSX", command=lambda: self._repasse_exportar("xlsx")).pack(side="right", padx=3)
        ttk.Button(frm_aba, text="📥 Exportar CSV", command=lambda: self._repasse_exportar("csv")).pack(side="right", padx=3)

        # Linha 2: Filtros (polo, valor, data, assunto, alertas)
        frm_filt = ttk.LabelFrame(base, text=" Filtros de Pesquisa & Alertas ", padding=8)
        frm_filt.pack(fill="x", pady=(0, 8))

        self.repasse_f_polo = tk.StringVar()
        self.repasse_f_valor = tk.StringVar()
        self.repasse_f_data = tk.StringVar()
        self.repasse_f_assunto = tk.StringVar()
        self.repasse_so_alertas = tk.BooleanVar(value=False)

        tk.Label(frm_filt, text="Polo:", bg=self.COR_CARD).grid(row=0, column=0, sticky="w", padx=4, pady=3)
        ttk.Entry(frm_filt, textvariable=self.repasse_f_polo, width=22).grid(row=0, column=1, sticky="ew", padx=4, pady=3)
        tk.Label(frm_filt, text="Valor (ex: 1500 ou >1000):", bg=self.COR_CARD).grid(row=0, column=2, sticky="w", padx=4, pady=3)
        ttk.Entry(frm_filt, textvariable=self.repasse_f_valor, width=18).grid(row=0, column=3, sticky="ew", padx=4, pady=3)
        tk.Label(frm_filt, text="Data / Mês:", bg=self.COR_CARD).grid(row=0, column=4, sticky="w", padx=4, pady=3)
        ttk.Entry(frm_filt, textvariable=self.repasse_f_data, width=16).grid(row=0, column=5, sticky="ew", padx=4, pady=3)
        tk.Label(frm_filt, text="Assunto / NF / Obs:", bg=self.COR_CARD).grid(row=0, column=6, sticky="w", padx=4, pady=3)
        ttk.Entry(frm_filt, textvariable=self.repasse_f_assunto, width=22).grid(row=0, column=7, sticky="ew", padx=4, pady=3)

        ttk.Checkbutton(
            frm_filt, text="⚠️ Somente Alertas (Meses Zerados / Sem Nota)",
            variable=self.repasse_so_alertas, command=self._repasse_aplicar_filtros
        ).grid(row=1, column=0, columnspan=4, sticky="w", padx=4, pady=(6, 0))
        ttk.Button(frm_filt, text="🔍 Aplicar Filtros", command=self._repasse_aplicar_filtros).grid(row=1, column=6, sticky="e", padx=4, pady=(6, 0))
        ttk.Button(frm_filt, text="🧹 Limpar Filtros", command=self._repasse_limpar_filtros).grid(row=1, column=7, sticky="w", padx=4, pady=(6, 0))
        for c in (1, 3, 5, 7):
            frm_filt.columnconfigure(c, weight=1)

        self.lbl_repasse_status = tk.Label(
            base, text="Selecione uma planilha e clique em CARREGAR (READ-ONLY).",
            bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"))
        self.lbl_repasse_status.pack(anchor="w", pady=(0, 6))

        # Tabela com scrollbars X e Y
        frm_tree = tk.Frame(base, bg=self.COR_CARD)
        frm_tree.pack(fill="both", expand=True)
        cols_init = ("alerta", "col1", "col2", "col3", "col4", "col5", "col6")
        self.tree_repasse = ttk.Treeview(frm_tree, columns=cols_init, show="headings")
        self.tree_repasse.tag_configure("alerta", background="#FEF3C7", foreground="#92400E")
        self.tree_repasse.tag_configure("normal", background="#FFFFFF", foreground="#0F172A")
        ysb = ttk.Scrollbar(frm_tree, orient="vertical", command=self.tree_repasse.yview)
        xsb = ttk.Scrollbar(frm_tree, orient="horizontal", command=self.tree_repasse.xview)
        self.tree_repasse.configure(yscrollcommand=ysb.set, xscrollcommand=xsb.set)
        self.tree_repasse.grid(row=0, column=0, sticky="nsew")
        ysb.grid(row=0, column=1, sticky="ns")
        xsb.grid(row=1, column=0, sticky="ew")
        frm_tree.rowconfigure(0, weight=1)
        frm_tree.columnconfigure(0, weight=1)

        if os.path.isfile(AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO):
            self._repasse_atualizar_lista_abas(AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO)

    def _repasse_definir_atalho(self, caminho: str):
        self.repasse_arquivo_var.set(caminho)
        if os.path.isfile(caminho):
            self._repasse_atualizar_lista_abas(caminho)
            self._repasse_carregar_async()
        else:
            messagebox.showwarning("Arquivo indisponível", f"Planilha não localizada:\n{caminho}", parent=self.root)

    def _repasse_selecionar_arquivo(self):
        inicial = AppConfig.PASTA_REPASSE_SEPI_PADRAO if os.path.isdir(AppConfig.PASTA_REPASSE_SEPI_PADRAO) else None
        caminho = filedialog.askopenfilename(
            title="Selecione a planilha de Repasse (Somente Leitura)",
            initialdir=inicial,
            filetypes=[("Excel", "*.xlsx *.xlsm"), ("Todos os arquivos", "*.*")],
            parent=self.root,
        )
        if caminho:
            self.repasse_arquivo_var.set(caminho)
            self._repasse_atualizar_lista_abas(caminho)

    def _repasse_atualizar_lista_abas(self, caminho: str):
        try:
            wb = load_workbook(caminho, read_only=True, data_only=True)
            try:
                abas = list(wb.sheetnames)
            finally:
                wb.close()
            self.cb_repasse_aba["values"] = abas
            preferida = next((a for a in abas if a.upper() in ("REPASSES", "REPASSE PENDENTE", "PLANILHA1")), abas[0] if abas else "")
            if preferida:
                self.repasse_aba_var.set(preferida)
        except Exception as exc:
            self.lbl_repasse_status.config(text=f"⚠️ Não foi possível listar abas: {exc}", fg="#FFC857")

    def _repasse_parar(self):
        self._repasse_stop_event.set()
        self.lbl_repasse_status.config(text="⏹ Parada solicitada... encerrando leitura com segurança.", fg="#FFC857")

    @staticmethod
    def _parse_float_br(valor) -> Optional[float]:
        if valor is None or isinstance(valor, bool):
            return None
        if isinstance(valor, (int, float)):
            return float(valor)
        txt = str(valor).strip().replace("R$", "").replace(" ", "")
        if not txt or txt.startswith("#"):
            return None
        if "," in txt and "." in txt:
            txt = txt.replace(".", "").replace(",", ".")
        elif "," in txt:
            txt = txt.replace(",", ".")
        try:
            return float(txt)
        except ValueError:
            return None

    def _repasse_carregar_async(self):
        caminho = self.repasse_arquivo_var.get().strip()
        if not caminho or not os.path.isfile(caminho):
            messagebox.showerror("Planilha não encontrada", f"Arquivo não localizado:\n{caminho}", parent=self.root)
            return
        aba_escolhida = self.repasse_aba_var.get().strip()
        self._repasse_stop_event.clear()
        self._repasse_em_execucao = True
        if self.hud_robo is not None:
            self.hud_robo.registrar_atividade("repasse", f"📊 Lendo Repasse Anual (READ-ONLY): {os.path.basename(caminho)}")
        self.btn_repasse_carregar.config(state="disabled")
        self.btn_repasse_parar.config(state="normal")
        self.lbl_repasse_status.config(text="📂 Carregando planilha em modo READ-ONLY...", fg="#FFC857")

        def worker():
            wb = None
            try:
                wb = load_workbook(caminho, read_only=True, data_only=True)
                aba = aba_escolhida if aba_escolhida in wb.sheetnames else wb.sheetnames[0]
                ws = wb[aba]

                # Detecta linha de cabeçalho nas primeiras 5 linhas
                linhas_iter = ws.iter_rows(values_only=True)
                cabecalho = None
                amostra_pre = []
                for _ in range(5):
                    try:
                        row = next(linhas_iter)
                    except StopIteration:
                        break
                    amostra_pre.append(row)
                    nao_vazias = [str(c).strip() for c in row if c is not None and str(c).strip()]
                    if len(nao_vazias) >= 3:
                        cabecalho = [
                            " ".join(str(c).split()) if c is not None and str(c).strip() else f"Col_{idx+1}"
                            for idx, c in enumerate(row[:16])
                        ]
                        break
                if not cabecalho:
                    cabecalho = [f"Col_{i+1}" for i in range(8)]

                # Identifica colunas semânticas para alertas de valor zerado / sem nota / data
                idx_valor = next((i for i, h in enumerate(cabecalho) if any(k in h.upper() for k in ("VALOR", "TOTAL", "RECEBER", "REPASSE"))), -1)
                idx_nf = next((i for i, h in enumerate(cabecalho) if any(k in h.upper() for k in ("NF", "NOTA", "BORDER"))), -1)
                idx_data = next((i for i, h in enumerate(cabecalho) if any(k in h.upper() for k in ("DATA", "MÊS", "MES", "PAGAMENTO", "PAGTO", "REFER"))), -1)
                idx_polo = next((i for i, h in enumerate(cabecalho) if any(k in h.upper() for k in ("POLO", "NOME", "UNID", "PRECEPTOR", "RAZÃO", "RAZAO"))), 0)

                registros = []
                meses_vistos = set()
                for row in linhas_iter:
                    if self._repasse_stop_event.is_set():
                        break
                    vals = list(row[:len(cabecalho)])
                    if not any(v is not None and str(v).strip() != "" for v in vals):
                        continue
                    str_vals = []
                    for v in vals:
                        if isinstance(v, datetime):
                            str_vals.append(v.strftime("%d/%m/%Y"))
                        elif v is None:
                            str_vals.append("")
                        else:
                            str_vals.append(str(v).strip())
                    while len(str_vals) < len(cabecalho):
                        str_vals.append("")

                    # Detecta alertas: valor zerado/nulo ou sem NF/borderô
                    motivos_alerta = []
                    num_val = self._parse_float_br(vals[idx_valor]) if 0 <= idx_valor < len(vals) else None
                    if idx_valor >= 0 and (num_val is None or abs(num_val) < 0.005):
                        motivos_alerta.append("VALOR ZERADO")
                    if 0 <= idx_nf < len(str_vals):
                        nf_txt = str_vals[idx_nf].upper()
                        if nf_txt in ("", "0", "NÃO", "NAO", "SEM NF", "PENDENTE", "#N/A", "0.0"):
                            motivos_alerta.append("SEM NOTA/BORDERÔ")
                    if 0 <= idx_data < len(str_vals):
                        dt_txt = str_vals[idx_data]
                        if dt_txt and dt_txt != "00:00:00":
                            meses_vistos.add(dt_txt[:10])
                        elif dt_txt in ("", "00:00:00"):
                            motivos_alerta.append("SEM DATA PAGTO")

                    alerta_str = " | ".join(motivos_alerta) if motivos_alerta else "OK"
                    registros.append({
                        "alerta": alerta_str,
                        "tem_alerta": bool(motivos_alerta),
                        "valor_num": num_val or 0.0,
                        "polo_txt": f"{str_vals[0]} {str_vals[idx_polo] if idx_polo < len(str_vals) else ''}".lower(),
                        "data_txt": (str_vals[idx_data] if 0 <= idx_data < len(str_vals) else "").lower(),
                        "full_txt": " ".join(str_vals).lower(),
                        "vals": str_vals,
                    })
                    if len(registros) >= 25000:
                        break

                def finalizar():
                    self._repasse_colunas = cabecalho
                    self._repasse_registros = registros
                    self._repasse_metricas["meses"] = len(meses_vistos)
                    self._repasse_metricas["status"] = "INTERROMPIDO" if self._repasse_stop_event.is_set() else "CARREGADO"
                    self._repasse_reconfigurar_colunas()
                    self._repasse_aplicar_filtros()
                    self.btn_repasse_carregar.config(state="normal")
                    self.btn_repasse_parar.config(state="disabled")
                self.root.after(0, finalizar)
            except Exception as exc:
                def erro():
                    self.lbl_repasse_status.config(text=f"❌ Erro ao ler planilha: {exc}", fg="#FF7070")
                    self.btn_repasse_carregar.config(state="normal")
                    self.btn_repasse_parar.config(state="disabled")
                self.root.after(0, erro)
            finally:
                self._repasse_em_execucao = False
                if wb is not None:
                    try:
                        wb.close()
                    except Exception:
                        pass

        threading.Thread(target=worker, daemon=True, name="Worker-RepasseAnual").start()

    def _repasse_reconfigurar_colunas(self):
        cols = ["Alerta"] + self._repasse_colunas[:12]
        self.tree_repasse["columns"] = cols
        for col in cols:
            self.tree_repasse.heading(col, text=col)
            largura = 150 if col == "Alerta" else 135
            self.tree_repasse.column(col, width=largura, minwidth=80)

    def _repasse_aplicar_filtros(self):
        for item in self.tree_repasse.get_children():
            self.tree_repasse.delete(item)

        f_polo = self.repasse_f_polo.get().strip().lower()
        f_val = self.repasse_f_valor.get().strip()
        f_data = self.repasse_f_data.get().strip().lower()
        f_assunto = self.repasse_f_assunto.get().strip().lower()
        so_alertas = self.repasse_so_alertas.get()

        op_val = None
        num_alvo = None
        if f_val.startswith((">=", "<=", ">", "<")):
            op_val = f_val[:2] if f_val[:2] in (">=", "<=") else f_val[0]
            num_alvo = self._parse_float_br(f_val[len(op_val):])
        elif f_val:
            num_alvo = self._parse_float_br(f_val)

        filtrados = []
        soma_valor = 0.0
        total_alertas = 0
        for reg in self._repasse_registros:
            if so_alertas and not reg["tem_alerta"]:
                continue
            if f_polo and f_polo not in reg["polo_txt"] and f_polo not in reg["full_txt"]:
                continue
            if f_data and f_data not in reg["data_txt"] and f_data not in reg["full_txt"]:
                continue
            if f_assunto and f_assunto not in reg["full_txt"]:
                continue
            if f_val:
                v = reg["valor_num"]
                if op_val == ">=" and num_alvo is not None and not (v >= num_alvo):
                    continue
                elif op_val == "<=" and num_alvo is not None and not (v <= num_alvo):
                    continue
                elif op_val == ">" and num_alvo is not None and not (v > num_alvo):
                    continue
                elif op_val == "<" and num_alvo is not None and not (v < num_alvo):
                    continue
                elif op_val is None and f_val.lower() not in reg["full_txt"]:
                    continue
            filtrados.append(reg)
            soma_valor += reg["valor_num"]
            if reg["tem_alerta"]:
                total_alertas += 1

        self._repasse_filtrados_cache = filtrados
        limite_exibicao = 1500
        for reg in filtrados[:limite_exibicao]:
            tag = "alerta" if reg["tem_alerta"] else "normal"
            self.tree_repasse.insert("", "end", values=[reg["alerta"]] + reg["vals"][:12], tags=(tag,))

        valor_fmt = f"R$ {soma_valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        self._repasse_metricas.update({
            "total": len(self._repasse_registros),
            "filtrados": len(filtrados),
            "alertas": total_alertas,
            "valor_total": valor_fmt,
        })
        aviso_lim = f" (exibindo {limite_exibicao} de {len(filtrados)})" if len(filtrados) > limite_exibicao else ""
        self.lbl_repasse_status.config(
            text=f"✅ {len(filtrados)} registros encontrados{aviso_lim} | ⚠️ {total_alertas} alertas (zerados/sem nota) | Total: {valor_fmt}",
            fg="#000000" if total_alertas == 0 else "#92400E",
        )
        self.atualizar_dashboard()

    def _repasse_limpar_filtros(self):
        self.repasse_f_polo.set("")
        self.repasse_f_valor.set("")
        self.repasse_f_data.set("")
        self.repasse_f_assunto.set("")
        self.repasse_so_alertas.set(False)
        self._repasse_aplicar_filtros()

    def _repasse_exportar(self, formato: str):
        dados = getattr(self, "_repasse_filtrados_cache", [])
        if not dados:
            messagebox.showinfo("Nada para exportar", "Carregue e filtre uma planilha primeiro.", parent=self.root)
            return
        os.makedirs(AppConfig.PASTA_EXPORTACAO_PADRAO, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        destino = filedialog.asksaveasfilename(
            title=f"Exportar Repasse Anual ({formato.upper()})",
            initialdir=AppConfig.PASTA_EXPORTACAO_PADRAO,
            initialfile=f"repasse_anual_filtrado_{stamp}.{formato}",
            defaultextension=f".{formato}",
            filetypes=[(f"Arquivo {formato.upper()}", f"*.{formato}")],
            parent=self.root,
        )
        if not destino:
            return
        if not self._destino_exportacao_seguro(destino):
            messagebox.showerror(
                "Destino Protegido (READ-ONLY)",
                "Por segurança, não é permitido gravar arquivos em ./mock_data/fechamento/ ou ./mock_data/MOCK_REPASSE.\n"
                f"Salve dentro de {AppConfig.PASTA_EXPORTACAO_PADRAO}.",
                parent=self.root,
            )
            return
        cols = ["Alerta"] + self._repasse_colunas
        linhas = [[r["alerta"]] + r["vals"] for r in dados]
        df = pd.DataFrame(linhas, columns=cols)
        if formato == "csv":
            df.to_csv(destino, index=False, encoding="utf-8-sig", sep=";")
        else:
            df.to_excel(destino, index=False)
        messagebox.showinfo("Exportação Concluída", f"Relatório salvo em:\n{destino}", parent=self.root)

    # ==========================================================================
    # ABA: HUB FINANCEIRO (CATÁLOGO MOCK_DATA, LOTE READ-ONLY & EXPORTAÇÃO)
    # ==========================================================================
    def _criar_layout_hub_financeiro(self, tab):
        base = tk.Frame(tab, bg=self.COR_CARD, padx=14, pady=12)
        base.pack(fill="both", expand=True)

        tk.Label(base, text="HUB FINANCEIRO — CATÁLOGO DE REDE (MOCK_DATA) & EXTRAÇÃO EM LOTE",
                 bg=self.COR_CARD, fg=self.COR_NAVY, font=("Segoe UI", 14, "bold")).pack(anchor="w")
        tk.Label(base, text="Acesso rápido às pastas úteis de ./mock_data/fechamento/ e ./mock_data/ (modo somente leitura), varredura/extração em lote de planilhas e exportação segura em .xlsx/.csv.",
                 bg=self.COR_CARD, fg=self.COR_MUTED, font=("Segoe UI", 9), wraplength=1050, justify="left").pack(anchor="w", pady=(2, 8))

        # Painel Superior: Catálogo de Pastas
        frm_cat = ttk.LabelFrame(base, text=" Catálogo de Pastas Úteis (./mock_data/fechamento/ e ./mock_data/) ", padding=8)
        frm_cat.pack(fill="both", expand=True, pady=(0, 8))

        barra_cat = tk.Frame(frm_cat, bg=self.COR_CARD)
        barra_cat.pack(fill="x", pady=(0, 6))
        tk.Label(barra_cat, text="Filtrar catálogo:", bg=self.COR_CARD).pack(side="left", padx=(0, 6))
        self.hub_filtro_cat = tk.StringVar()
        ent_cat = ttk.Entry(barra_cat, textvariable=self.hub_filtro_cat, width=32)
        ent_cat.pack(side="left", padx=(0, 6))
        ent_cat.bind("<KeyRelease>", lambda _e: self._hub_filtrar_catalogo())
        ttk.Button(barra_cat, text="📂 Abrir Pasta Selecionada", command=self._hub_abrir_pasta_selecionada).pack(side="left", padx=3)
        ttk.Button(barra_cat, text="📋 Usar no Lote Abaixo", command=self._hub_usar_no_lote).pack(side="left", padx=3)
        ttk.Button(barra_cat, text="🔄 Atualizar Status", command=self._hub_verificar_catalogo_async).pack(side="right", padx=3)

        frm_tree_cat = tk.Frame(frm_cat, bg=self.COR_CARD)
        frm_tree_cat.pack(fill="both", expand=True)
        self.tree_hub_cat = ttk.Treeview(
            frm_tree_cat, columns=("setor", "recurso", "caminho", "modo", "status"), show="headings", height=7)
        for col, tit, w in [("setor", "Setor", 130), ("recurso", "Pasta / Recurso", 260),
                            ("caminho", "Caminho na Rede", 420), ("modo", "Modo", 95), ("status", "Status", 95)]:
            self.tree_hub_cat.heading(col, text=tit)
            self.tree_hub_cat.column(col, width=w, minwidth=70)
        self.tree_hub_cat.tag_configure("online", foreground="#000000", font=("Segoe UI", 9, "bold"))
        self.tree_hub_cat.tag_configure("offline", foreground="#B91C1C", font=("Segoe UI", 9, "bold"))
        ysb_c = ttk.Scrollbar(frm_tree_cat, orient="vertical", command=self.tree_hub_cat.yview)
        self.tree_hub_cat.configure(yscrollcommand=ysb_c.set)
        self.tree_hub_cat.pack(side="left", fill="both", expand=True)
        ysb_c.pack(side="right", fill="y")

        # Painel Inferior: Extração / Consolidação em Lote + Exportação
        frm_lote = ttk.LabelFrame(base, text=" Extração em Lote (Somente Leitura) & Exportação de Relatórios ", padding=8)
        frm_lote.pack(fill="both", expand=True)

        ctrl = tk.Frame(frm_lote, bg=self.COR_CARD)
        ctrl.pack(fill="x", pady=(0, 6))
        self.hub_pasta_lote = tk.StringVar(value=r".\mock_data\REPASSE_2026")
        self.hub_termo_lote = tk.StringVar()

        tk.Label(ctrl, text="Pasta de Origem:", bg=self.COR_CARD).grid(row=0, column=0, sticky="w", padx=(0, 6))
        ttk.Entry(ctrl, textvariable=self.hub_pasta_lote).grid(row=0, column=1, sticky="ew", padx=(0, 6))
        ttk.Button(ctrl, text="Procurar...", command=self._hub_procurar_pasta_lote).grid(row=0, column=2, padx=2)
        tk.Label(ctrl, text="Filtrar termo (opcional):", bg=self.COR_CARD).grid(row=0, column=3, sticky="w", padx=(10, 4))
        ttk.Entry(ctrl, textvariable=self.hub_termo_lote, width=22).grid(row=0, column=4, sticky="ew", padx=(0, 6))
        ctrl.columnconfigure(1, weight=2)
        ctrl.columnconfigure(4, weight=1)

        botoes_lote = tk.Frame(frm_lote, bg=self.COR_CARD)
        botoes_lote.pack(fill="x", pady=(0, 6))
        self.btn_hub_iniciar = tk.Button(
            botoes_lote, text="▶ EXTRAIR EM LOTE (READ-ONLY)", command=self._hub_executar_lote_async,
            bg="#0B5ED7", fg="#FFFFFF", activebackground="#084298", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=12, pady=5, cursor="hand2")
        self.btn_hub_iniciar.pack(side="left", padx=(0, 4))
        self.btn_hub_parar = tk.Button(
            botoes_lote, text="⏹ PARAR", command=self._hub_parar_lote,
            bg=self.COR_RED, fg="#FFFFFF", activebackground="#8F2A38", activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=10, pady=5, cursor="hand2", state="disabled")
        self.btn_hub_parar.pack(side="left", padx=4)
        ttk.Button(botoes_lote, text="📥 Exportar Excel (.xlsx)", command=lambda: self._hub_exportar_lote("xlsx")).pack(side="right", padx=3)
        ttk.Button(botoes_lote, text="📥 Exportar CSV (.csv)", command=lambda: self._hub_exportar_lote("csv")).pack(side="right", padx=3)

        self.lbl_hub_status = tk.Label(
            frm_lote, text="Pronto para inventariar ou extrair dados em lote das planilhas.",
            bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"))
        self.lbl_hub_status.pack(anchor="w", pady=(0, 4))

        frm_tree_l = tk.Frame(frm_lote, bg=self.COR_CARD)
        frm_tree_l.pack(fill="both", expand=True)
        self.tree_hub_lote = ttk.Treeview(
            frm_tree_l, columns=("arquivo", "aba", "linha", "resumo"), show="headings", height=6)
        for col, tit, w in [("arquivo", "Arquivo", 260), ("aba", "Aba", 140),
                            ("linha", "Linha / Info", 95), ("resumo", "Cabeçalho / Registro Extraído", 520)]:
            self.tree_hub_lote.heading(col, text=tit)
            self.tree_hub_lote.column(col, width=w, minwidth=70)
        ysb_l = ttk.Scrollbar(frm_tree_l, orient="vertical", command=self.tree_hub_lote.yview)
        self.tree_hub_lote.configure(yscrollcommand=ysb_l.set)
        self.tree_hub_lote.pack(side="left", fill="both", expand=True)
        ysb_l.pack(side="right", fill="y")

        self._hub_status_cache: Dict[str, str] = {}
        self._hub_filtrar_catalogo()
        self._hub_verificar_catalogo_async()

    def _hub_filtrar_catalogo(self):
        for item in self.tree_hub_cat.get_children():
            self.tree_hub_cat.delete(item)
        termo = self.hub_filtro_cat.get().strip().lower()
        for setor, recurso, caminho, modo in AppConfig.PASTAS_HUB_FINANCEIRO:
            if termo and termo not in f"{setor} {recurso} {caminho}".lower():
                continue
            st = self._hub_status_cache.get(caminho, "Verificando...")
            tag = "online" if st == "ONLINE" else ("offline" if st == "OFFLINE" else "")
            self.tree_hub_cat.insert("", "end", values=(setor, recurso, caminho, modo, st), tags=(tag,) if tag else ())

    def _hub_verificar_catalogo_async(self):
        def worker():
            res = {}
            online = 0
            for _, _, caminho, _ in AppConfig.PASTAS_HUB_FINANCEIRO:
                ok = os.path.isdir(caminho)
                res[caminho] = "ONLINE" if ok else "OFFLINE"
                if ok:
                    online += 1
            def atualizar():
                self._hub_status_cache = res
                self._hub_metricas["online"] = online
                self._hub_filtrar_catalogo()
                self.atualizar_dashboard()
            self.root.after(0, atualizar)
        threading.Thread(target=worker, daemon=True, name="Worker-HubStatus").start()

    def _hub_abrir_pasta_selecionada(self):
        sel = self.tree_hub_cat.selection()
        if not sel:
            messagebox.showinfo("Selecione uma pasta", "Selecione um item do catálogo primeiro.", parent=self.root)
            return
        caminho = self.tree_hub_cat.item(sel[0])["values"][2]
        if os.path.isdir(caminho):
            os.startfile(caminho)
        else:
            messagebox.showwarning("Pasta indisponível", f"Caminho não acessível no momento:\n{caminho}", parent=self.root)

    def _hub_usar_no_lote(self):
        sel = self.tree_hub_cat.selection()
        if not sel:
            return
        caminho = self.tree_hub_cat.item(sel[0])["values"][2]
        self.hub_pasta_lote.set(caminho)

    def _hub_procurar_pasta_lote(self):
        pasta = filedialog.askdirectory(title="Selecione a pasta de origem (Somente Leitura)", parent=self.root)
        if pasta:
            self.hub_pasta_lote.set(pasta)

    def _hub_parar_lote(self):
        self._hub_stop_event.set()
        self.lbl_hub_status.config(text="⏹ Interrompendo extração em lote...", fg="#FFC857")

    def _hub_executar_lote_async(self):
        pasta = self.hub_pasta_lote.get().strip()
        if not pasta or not os.path.isdir(pasta):
            messagebox.showerror("Pasta inválida", f"Pasta não encontrada:\n{pasta}", parent=self.root)
            return
        termo = self.hub_termo_lote.get().strip().lower()
        self._hub_stop_event.clear()
        self._hub_em_execucao = True
        if self.hud_robo is not None:
            self.hud_robo.registrar_atividade("hub", f"🏦 Varrendo planilhas (READ-ONLY): {os.path.basename(pasta)}")
        self.btn_hub_iniciar.config(state="disabled")
        self.btn_hub_parar.config(state="normal")
        self.lbl_hub_status.config(text="⏳ Lendo planilhas em lote (READ-ONLY)...", fg="#FFC857")
        for item in self.tree_hub_lote.get_children():
            self.tree_hub_lote.delete(item)

        def worker():
            resultados = []
            arqs_lidos = 0
            try:
                candidatos = [
                    e.path for e in sorted(os.scandir(pasta), key=lambda x: x.name.lower())
                    if e.is_file() and e.name.lower().endswith((".xlsx", ".xlsm")) and not e.name.startswith("~$")
                ]
                for arq_path in candidatos:
                    if self._hub_stop_event.is_set():
                        break
                    nome_arq = os.path.basename(arq_path)
                    arqs_lidos += 1
                    wb = None
                    try:
                        wb = load_workbook(arq_path, read_only=True, data_only=True)
                        aba = wb.sheetnames[0]
                        ws = wb[aba]
                        if not termo:
                            # Modo inventário rápido: captura cabeçalho + 1ª linha de dados
                            amostra = []
                            for idx_r, row in enumerate(ws.iter_rows(values_only=True), 1):
                                if idx_r > 3:
                                    break
                                vals = [str(v).strip() for v in row[:8] if v is not None and str(v).strip()]
                                if vals:
                                    amostra.append(" | ".join(vals[:6]))
                            resultados.append({
                                "arquivo": nome_arq, "aba": aba, "linha": f"Abas: {len(wb.sheetnames)}",
                                "resumo": " // ".join(amostra)[:220] or "(planilha vazia)"
                            })
                        else:
                            encontrados_arq = 0
                            for idx_r, row in enumerate(ws.iter_rows(values_only=True), 1):
                                if self._hub_stop_event.is_set() or idx_r > 5000 or encontrados_arq >= 100:
                                    break
                                texto_linha = " | ".join(str(v).strip() for v in row[:10] if v is not None and str(v).strip())
                                if termo in texto_linha.lower():
                                    encontrados_arq += 1
                                    resultados.append({
                                        "arquivo": nome_arq, "aba": aba, "linha": f"L{idx_r}",
                                        "resumo": texto_linha[:240]
                                    })
                    except Exception as ex_arq:
                        resultados.append({
                            "arquivo": nome_arq, "aba": "-", "linha": "ERRO",
                            "resumo": f"Não foi possível ler: {str(ex_arq)[:120]}"
                        })
                    finally:
                        if wb is not None:
                            try:
                                wb.close()
                            except Exception:
                                pass

                def finalizar():
                    self._hub_resultados = resultados
                    for r in resultados[:1000]:
                        self.tree_hub_lote.insert("", "end", values=(r["arquivo"], r["aba"], r["linha"], r["resumo"]))
                    self._hub_metricas.update({
                        "lote_arquivos": arqs_lidos,
                        "lote_linhas": len(resultados),
                        "status": "INTERROMPIDO" if self._hub_stop_event.is_set() else "CONCLUÍDO",
                    })
                    self.lbl_hub_status.config(
                        text=f"✅ Lote finalizado: {arqs_lidos} planilha(s) lida(s), {len(resultados)} registro(s) extraído(s).",
                        fg="#000000",
                    )
                    self.btn_hub_iniciar.config(state="normal")
                    self.btn_hub_parar.config(state="disabled")
                    self.atualizar_dashboard()
                self.root.after(0, finalizar)
            except Exception as exc:
                def erro():
                    self.lbl_hub_status.config(text=f"❌ Erro na extração em lote: {exc}", fg="#FF7070")
                    self.btn_hub_iniciar.config(state="normal")
                    self.btn_hub_parar.config(state="disabled")
                self.root.after(0, erro)
            finally:
                self._hub_em_execucao = False

        threading.Thread(target=worker, daemon=True, name="Worker-HubLote").start()

    def _hub_exportar_lote(self, formato: str):
        if not self._hub_resultados:
            messagebox.showinfo("Sem dados", "Execute uma extração em lote primeiro.", parent=self.root)
            return
        os.makedirs(AppConfig.PASTA_EXPORTACAO_PADRAO, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        destino = filedialog.asksaveasfilename(
            title=f"Exportar Relatório do Hub ({formato.upper()})",
            initialdir=AppConfig.PASTA_EXPORTACAO_PADRAO,
            initialfile=f"hub_financeiro_lote_{stamp}.{formato}",
            defaultextension=f".{formato}",
            filetypes=[(f"Arquivo {formato.upper()}", f"*.{formato}")],
            parent=self.root,
        )
        if not destino:
            return
        if not self._destino_exportacao_seguro(destino):
            messagebox.showerror(
                "Destino Protegido (READ-ONLY)",
                "Não é permitido gravar arquivos em ./mock_data/fechamento/ ou ./mock_data/MOCK_REPASSE.\n"
                f"Escolha uma pasta dentro de {AppConfig.PASTA_EXPORTACAO_PADRAO}.",
                parent=self.root,
            )
            return
        df = pd.DataFrame(self._hub_resultados)
        if formato == "csv":
            df.to_csv(destino, index=False, encoding="utf-8-sig", sep=";")
        else:
            df.to_excel(destino, index=False)
        self._hub_metricas["exportacoes"] += 1
        self.atualizar_dashboard()
        messagebox.showinfo("Exportação Concluída", f"Arquivo exportado com sucesso:\n{destino}", parent=self.root)

    def _criar_layout_extrator(self, tab):
        frame_top = tk.Frame(tab, bg=self.COR_CARD)
        frame_top.pack(fill="x")

        ttk.Label(frame_top, text="Impressora Alvo:").grid(
            row=0, column=0, sticky="w", pady=4)
        self.cb_impressoras = ttk.Combobox(
            frame_top, width=45, state="readonly")
        self.cb_impressoras.grid(
            row=0, column=1, columnspan=2, sticky="ew", padx=6, pady=4)

        ttk.Label(frame_top, text="Planilha Polos (Excel):").grid(
            row=1, column=0, sticky="w", pady=4)
        self.entry_planilha = ttk.Entry(frame_top)
        self.entry_planilha.insert(0, self.prefs["planilha_path"])
        self.entry_planilha.grid(row=1, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(frame_top, text="Procurar...", command=self._procurar_planilha).grid(
            row=1, column=2, padx=2)

        ttk.Label(frame_top, text="Executável SumatraPDF:").grid(
            row=2, column=0, sticky="w", pady=4)
        self.entry_sumatra = ttk.Entry(frame_top)
        self.entry_sumatra.insert(0, self.prefs["sumatra_path"])
        self.entry_sumatra.grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(frame_top, text="Procurar...", command=self._procurar_sumatra).grid(
            row=2, column=2, padx=2)

        frame_top.columnconfigure(1, weight=1)

        frame_acoes = tk.Frame(frame_top, bg=self.COR_CARD)
        frame_acoes.grid(row=3, column=0, columnspan=3,
                         sticky="ew", pady=(8, 4))

        self.btn_iniciar = tk.Button(frame_acoes, text="▶ INICIAR J.A.R.V.I.S.", bg=self.COR_NAVY, fg=self.COR_GOLD,
                                     font=("Segoe UI", 10, "bold"), relief="flat", height=2, cursor="hand2", command=self._iniciar)
        self.btn_iniciar.pack(side="left", fill="x", expand=True, padx=(0, 4))

        self.btn_parar = tk.Button(frame_acoes, text="⏹ PARAR", bg=self.COR_RED, fg="#E8F7FF",
                                   font=("Segoe UI", 10, "bold"), relief="flat", height=2, state="disabled", cursor="hand2", command=self._parar)
        self.btn_parar.pack(side="left", fill="x", expand=True, padx=4)

        self.btn_reprocessar_rev = tk.Button(
            frame_acoes, text="🔄 REPROCESSAR REVISÃO / PENDENTES", bg="#E2E8F0", fg="#000000",
            activebackground=self.COR_CYAN, activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", height=2, cursor="hand2",
            command=self._acionar_reprocessamento_revisao)
        self.btn_reprocessar_rev.pack(side="right", fill="x", expand=True, padx=(4, 0))

        self._criar_area_console(
            tab, "extrator", "Monitoramento em Tempo Real - Processamento de Notas & Impressão")

    def _acionar_reprocessamento_revisao(self):
        self.state.forcar_reprocessamento_revisao = True
        DBManager.gravar_auditoria(
            self.state.usuario_ativo, "REPROCESS_REVISAO", "EXTRATOR_NF", "MANUAL",
            "Operador solicitou reprocessamento manual de itens em PENDENTE_LINK / FORNECEDOR_NAO_POLO.")
        if self.state.executando:
            self.escrever_log_canal(
                "extrator", "🔄 Reprocessamento manual agendado: o próximo ciclo reanalisará itens em REVISAO, PENDENTE_LINK e FORNECEDOR_NAO_POLO.")
        else:
            self.escrever_log_canal(
                "extrator", "🔄 Reprocessamento manual ativado! Clique em '▶ INICIAR J.A.R.V.I.S.' para reanalisar itens em REVISAO / PENDENTE_LINK / FORNECEDOR_NAO_POLO.")

    def _criar_layout_consulta_cnpj(self, tab):
        frame_top = tk.Frame(tab, bg=self.COR_CARD)
        frame_top.pack(fill="x")

        ttk.Label(frame_top, text="Planilha Polos (Excel):").grid(
            row=0, column=0, sticky="w", pady=4)
        self.entry_planilha_consulta_polo = ttk.Entry(frame_top)
        self.entry_planilha_consulta_polo.insert(
            0, self.prefs["planilha_path"])
        self.entry_planilha_consulta_polo.grid(
            row=0, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(frame_top, text="Procurar...", command=self._procurar_planilha).grid(
            row=0, column=2, padx=2)
        frame_top.columnconfigure(1, weight=1)

        frame_busca = tk.Frame(frame_top, bg=self.COR_CARD,
                               bd=1, relief="solid", padx=8, pady=8)
        frame_busca.grid(row=1, column=0, columnspan=3,
                         sticky="ew", pady=(8, 4))

        tk.Label(frame_busca, text="Consultar por:", font=(
            "Segoe UI", 9, "bold"), bg=self.COR_CARD).pack(side="left", padx=4)
        self.cb_tipo_busca_polo = ttk.Combobox(frame_busca, values=[
                                               "CNPJ", "Polo", "Contrato", "Fornecedor", "Cidade"], width=11, state="readonly")
        self.cb_tipo_busca_polo.set("CNPJ")
        self.cb_tipo_busca_polo.pack(side="left", padx=4)

        self.entry_termo_polo = ttk.Entry(frame_busca, width=32)
        self.entry_termo_polo.pack(side="left", fill="x", expand=True, padx=6)
        self.entry_termo_polo.bind(
            "<Return>", lambda e: self._executar_busca_polo())

        btn_buscar = tk.Button(frame_busca, text="🔍 PESQUISAR", bg=self.COR_NAVY, fg=self.COR_GOLD,
                               font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, command=self._executar_busca_polo)
        btn_buscar.pack(side="left", padx=4)

        frame_filtros = tk.Frame(frame_top, bg=self.COR_CARD)
        frame_filtros.grid(row=2, column=0, columnspan=3,
                           sticky="ew", pady=(4, 0))

        ttk.Button(frame_filtros, text="🟢 Somente Ativos", command=lambda: self._executar_filtro_rapido_polo(
            "somente_ativos")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="⚠️ Inaptas / Baixadas",
                   command=lambda: self._executar_filtro_rapido_polo("inaptas_baixadas")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="🏛 Associações", command=lambda: self._executar_filtro_rapido_polo(
            "associacoes")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="✨ Optantes Simples", command=lambda: self._executar_filtro_rapido_polo(
            "optantes_simples")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="🔄 Recarregar Base",
                   command=self._recarregar_base_polos).pack(side="right", padx=2)

        self._criar_area_console(
            tab, "consulta_cnpj", "Resultado da Consulta Cadastral de Polos e CNPJs")

    def _criar_layout_atualizador_cnpj(self, tab):
        frame_top = tk.Frame(tab, bg=self.COR_CARD)
        frame_top.pack(fill="x")

        lbl_info = tk.Label(frame_top, text="J.A.R.V.I.S. UNIP: varredura oficial e tratamento de CNPJs na planilha via ReceitaWS.",
                            bg=self.COR_CARD, fg="#E8F7FF", justify="left")
        lbl_info.pack(anchor="w", pady=(0, 8))

        self.btn_atualizar_cnpj = tk.Button(frame_top, text="🔄 EXECUTAR ATUALIZAÇÃO E TRATAMENTO DA PLANILHA",
                                            bg=self.COR_NAVY, fg=self.COR_GOLD, font=(
                                                "Segoe UI", 10, "bold"),
                                            relief="flat", height=2, cursor="hand2", command=self._iniciar_atualizacao_cnpj)
        self.btn_atualizar_cnpj.pack(fill="x")

        self._criar_area_console(
            tab, "atualizador", "Progresso em Tempo Real - Atualização ReceitaWS")

    def _criar_layout_lyceum(self, tab):
        frame_top = tk.Frame(tab, bg=self.COR_CARD)
        frame_top.pack(fill="x")

        ttk.Label(frame_top, text="Planilha Borderô (RA x Polo):").grid(
            row=0, column=0, sticky="w", pady=4)
        self.entry_planilha_lyceum = ttk.Entry(frame_top)
        self.entry_planilha_lyceum.insert(
            0, self.prefs["planilha_lyceum_path"])
        self.entry_planilha_lyceum.grid(
            row=0, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(frame_top, text="Procurar...", command=self._procurar_planilha_lyceum).grid(
            row=0, column=2, padx=2)
        frame_top.columnconfigure(1, weight=1)

        frame_acoes = tk.Frame(frame_top, bg=self.COR_CARD)
        frame_acoes.grid(row=2, column=0, columnspan=3,
                         sticky="ew", pady=(8, 0))

        self.btn_abrir_chrome_lyceum = tk.Button(frame_acoes, text="🌐 1. ABRIR CHROME NO LYCEUM", bg=self.COR_NAVY, fg=self.COR_GOLD,
                                                 font=("Segoe UI", 9, "bold"), relief="flat", height=2, cursor="hand2", command=self._abrir_chrome_lyceum)
        self.btn_abrir_chrome_lyceum.pack(
            side="left", fill="x", expand=True, padx=(0, 4))

        self.btn_iniciar_lyceum = tk.Button(frame_acoes, text="▶ 2. INICIAR CONSULTA DE POLOS", bg=self.COR_GOLD, fg=self.COR_NAVY,
                                            font=("Segoe UI", 9, "bold"), relief="flat", height=2, state="disabled", cursor="hand2", command=self._iniciar_consulta_lyceum)
        self.btn_iniciar_lyceum.pack(
            side="left", fill="x", expand=True, padx=4)

        self.btn_parar_lyceum = tk.Button(frame_acoes, text="⏹ PARAR", bg=self.COR_RED, fg="#E8F7FF",
                                          font=("Segoe UI", 9, "bold"), relief="flat", height=2, state="disabled", cursor="hand2", command=self._parar_consulta_lyceum)
        self.btn_parar_lyceum.pack(
            side="right", fill="x", expand=True, padx=(4, 0))

        self._criar_area_console(
            tab, "lyceum", "Retorno em Tempo Real - Consultas Lyceum (RA x Polo)")

    def _criar_layout_restituicoes(self, tab):
        frame_top = tk.Frame(tab, bg=self.COR_CARD)
        frame_top.pack(fill="x")

        ttk.Label(frame_top, text="Planilha Restituições (Excel):").grid(
            row=0, column=0, sticky="w", pady=4)
        self.entry_planilha_restituicoes = ttk.Entry(frame_top)
        self.entry_planilha_restituicoes.insert(
            0, self.prefs["planilha_restituicoes_path"])
        self.entry_planilha_restituicoes.grid(
            row=0, column=1, sticky="ew", padx=6, pady=4)
        ttk.Button(frame_top, text="Procurar...", command=self._procurar_planilha_restituicoes).grid(
            row=0, column=2, padx=2)
        frame_top.columnconfigure(1, weight=1)

        frame_busca = tk.Frame(frame_top, bg=self.COR_CARD,
                               bd=1, relief="solid", padx=8, pady=8)
        frame_busca.grid(row=1, column=0, columnspan=3,
                         sticky="ew", pady=(8, 4))

        tk.Label(frame_busca, text="Consultar por:", font=(
            "Segoe UI", 9, "bold"), bg=self.COR_CARD).pack(side="left", padx=4)
        self.cb_tipo_busca_rest = ttk.Combobox(frame_busca, values=[
                                               "RA", "Nome", "Borderô", "Status"], width=10, state="readonly")
        self.cb_tipo_busca_rest.set("RA")
        self.cb_tipo_busca_rest.pack(side="left", padx=4)

        self.entry_termo_rest = ttk.Entry(frame_busca, width=32)
        self.entry_termo_rest.pack(side="left", fill="x", expand=True, padx=6)
        self.entry_termo_rest.bind(
            "<Return>", lambda e: self._executar_busca_restituicao())

        btn_buscar = tk.Button(frame_busca, text="🔍 PESQUISAR", bg=self.COR_NAVY, fg=self.COR_GOLD,
                               font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, command=self._executar_busca_restituicao)
        btn_buscar.pack(side="left", padx=4)

        frame_filtros = tk.Frame(frame_top, bg=self.COR_CARD)
        frame_filtros.grid(row=2, column=0, columnspan=3,
                           sticky="ew", pady=(4, 0))

        ttk.Button(frame_filtros, text="⚠️ Listar Sem Borderô", command=lambda: self._executar_filtro_rapido_rest(
            "sem_bordero")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="✅ Listar Com Borderô", command=lambda: self._executar_filtro_rapido_rest(
            "com_bordero")).pack(side="left", padx=2)
        ttk.Button(frame_filtros, text="🔄 Recarregar Base",
                   command=self._recarregar_base_restituicoes).pack(side="right", padx=2)

        self._criar_area_console(
            tab, "restituicoes", "Resultados da Consulta de Restituições e Borderô")

    def _criar_layout_protheus_restituicoes(self, tab):
        """Aba própria 'Restituição Alunos' — Protheus Web [02.9.0006] (read_only=True, LGPD, logs delta, checkpoint)."""
        self._protheus_rest_delta = {}
        self._protheus_rest_stop_event = threading.Event()
        self._protheus_rest_em_execucao = False
        perfil = self._doc_perfil()

        topo = tk.Frame(tab, bg=self.COR_NAVY, padx=12, pady=8)
        topo.pack(fill="x", pady=(0, 6))
        tk.Label(
            topo,
            text="RESTITUIÇÃO ALUNOS — PROTHEUS WEB [02.9.0006]",
            bg=self.COR_NAVY,
            fg="white",
            font=("Segoe UI", 12, "bold"),
        ).pack(anchor="w")
        tk.Label(
            topo,
            text=(
                "sample_restituicoes.xlsx em read_only=True (zero escrita no .xlsx; gera baixa_sugerida_YYYYMMDD.csv) | "
                "Zero escrita em ./mock_data/fechamento/ ou ./mock_data/MOCK_REPASSE | LGPD ativo | Gate manual CDP 9222"
            ),
            bg=self.COR_NAVY,
            fg="#9BB8CA",
            font=("Segoe UI", 8),
        ).pack(anchor="w", pady=(2, 0))

        # Resumo da prévia da fila (Elegíveis | SIM | Deduplicados | Exceções)
        cards = tk.Frame(tab, bg=self.COR_CARD)
        cards.pack(fill="x", pady=(0, 6))
        self._lbl_rest_prev_elegiveis = tk.Label(cards, text="Elegíveis: -", bg="#DCFCE7", fg="#166534", font=("Segoe UI", 9, "bold"), padx=10, pady=4)
        self._lbl_rest_prev_elegiveis.pack(side="left", padx=(0, 6))
        self._lbl_rest_prev_sim = tk.Label(cards, text="SIM (Excel): -", bg="#E2E8F0", fg="#1E293B", font=("Segoe UI", 9, "bold"), padx=10, pady=4)
        self._lbl_rest_prev_sim.pack(side="left", padx=(0, 6))
        self._lbl_rest_prev_dedup = tk.Label(cards, text="Deduplicados (Log): -", bg="#DBEAFE", fg="#1E40AF", font=("Segoe UI", 9, "bold"), padx=10, pady=4)
        self._lbl_rest_prev_dedup.pack(side="left", padx=(0, 6))
        self._lbl_rest_prev_exc = tk.Label(cards, text="Exceções (Soberana): -", bg="#FEF3C7", fg="#92400E", font=("Segoe UI", 9, "bold"), padx=10, pady=4)
        self._lbl_rest_prev_exc.pack(side="left", padx=(0, 6))
        self._lbl_rest_prev_ck = tk.Label(cards, text="Checkpoint: nenhum", bg="#F1F5F9", fg="#475569", font=("Segoe UI", 8, "bold"), padx=8, pady=4)
        self._lbl_rest_prev_ck.pack(side="right")

        frm = ttk.LabelFrame(tab, text=" Parâmetros da Fila & CDP 9222 ", padding=6)
        frm.pack(fill="x", pady=(0, 6))

        ttk.Label(frm, text="Planilha (Read-Only):").grid(row=0, column=0, sticky="w", padx=(0, 6), pady=2)
        self.entry_prot_planilha = ttk.Entry(frm)
        self.entry_prot_planilha.insert(0, self.prefs.get("planilha_restituicoes_path", AppConfig.PLANILHA_RESTITUICOES_PADRAO))
        self.entry_prot_planilha.grid(row=0, column=1, columnspan=3, sticky="ew", padx=4, pady=2)
        ttk.Button(frm, text="Procurar...", command=self._protheus_rest_procurar_planilha).grid(row=0, column=4, padx=4, pady=2)

        ttk.Label(frm, text="Aba:").grid(row=1, column=0, sticky="w", padx=(0, 6), pady=2)
        self.entry_prot_aba = ttk.Entry(frm, width=18)
        self.entry_prot_aba.insert(0, "Fila_Lancamento")
        self.entry_prot_aba.grid(row=1, column=1, sticky="w", padx=4, pady=2)

        ttk.Label(frm, text="Linhas (ex.: 7,8,22,26):").grid(row=1, column=2, sticky="e", padx=(10, 6), pady=2)
        self.entry_prot_linhas = ttk.Entry(frm, width=22)
        self.entry_prot_linhas.grid(row=1, column=3, sticky="ew", padx=4, pady=2)

        ttk.Label(frm, text="Filtrar RA:").grid(row=2, column=0, sticky="w", padx=(0, 6), pady=2)
        self.entry_prot_ra = ttk.Entry(frm, width=18)
        self.entry_prot_ra.grid(row=2, column=1, sticky="w", padx=4, pady=2)

        ttk.Label(frm, text="URL CDP / Limite:").grid(row=2, column=2, sticky="e", padx=(10, 6), pady=2)
        sub_cdp = tk.Frame(frm, bg=self.COR_CARD)
        sub_cdp.grid(row=2, column=3, sticky="ew", padx=4, pady=2)
        self.entry_prot_cdp = ttk.Entry(sub_cdp, width=22)
        self.entry_prot_cdp.insert(0, "http://127.0.0.1:9222")
        self.entry_prot_cdp.pack(side="left", fill="x", expand=True)
        self.entry_prot_limite = ttk.Entry(sub_cdp, width=6)
        self.entry_prot_limite.pack(side="left", padx=(6, 0))

        self.var_prot_incluir_excecoes = tk.BooleanVar(value=True)
        chk_exc = ttk.Checkbutton(
            frm,
            text="Planilha soberana (não bloquear CP / AG sem hífen / conta)",
            variable=self.var_prot_incluir_excecoes,
        )
        chk_exc.grid(row=3, column=0, columnspan=4, sticky="w", pady=(3, 0))
        if perfil not in ("CRIADOR", "GERENTE"):
            chk_exc.configure(state="disabled")

        frm.columnconfigure(3, weight=1)

        # Botões operacionais obrigatórios
        barra = tk.Frame(tab, bg=self.COR_CARD)
        barra.pack(fill="x", pady=(2, 6))

        tk.Button(
            barra, text="🔍 Prévia da Fila", bg=self.COR_NAVY, fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=self._protheus_rest_diagnosticar,
        ).pack(side="left", padx=(0, 5))

        self.btn_prot_executar = tk.Button(
            barra, text="▶ Rodar Lote", bg="#15803D", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=lambda: self._protheus_rest_executar_cdp(sem_salvar=False, retomar=False),
        )
        self.btn_prot_executar.pack(side="left", padx=(0, 5))

        tk.Button(
            barra, text="🧪 Conferência (sem Salvar)", bg="#0F766E", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=lambda: self._protheus_rest_executar_cdp(sem_salvar=True, retomar=False),
        ).pack(side="left", padx=(0, 5))

        tk.Button(
            barra, text="⏯ Retomar Checkpoint", bg="#B45309", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=lambda: self._protheus_rest_executar_cdp(sem_salvar=False, retomar=True),
        ).pack(side="left", padx=(0, 5))

        tk.Button(
            barra, text="⏭ Pular Linha", bg="#475569", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=self._protheus_rest_pular_linha,
        ).pack(side="left", padx=(0, 5))

        self.btn_prot_parar = tk.Button(
            barra, text="⏹ Parar", bg="#991B1B", fg="white",
            font=("Segoe UI", 9, "bold"), relief="flat", cursor="hand2", padx=10, pady=5,
            command=self._protheus_rest_parar,
        )
        self.btn_prot_parar.pack(side="left")

        # Tabela de prévia da fila (LGPD-safe)
        frm_prev = ttk.LabelFrame(tab, text=" Prévia da Fila Pendente (LGPD — nomes mascarados) ", padding=4)
        frm_prev.pack(fill="both", expand=False, pady=(0, 4))
        cols = ("linha", "ra", "nome", "bco", "ag", "conta", "obs", "situacao")
        self.tree_prot_fila = ttk.Treeview(frm_prev, columns=cols, show="headings", height=6)
        cabecalhos = [
            ("linha", "Lin", 45), ("ra", "RA", 85), ("nome", "Nome (LGPD)", 150),
            ("bco", "Bco", 48), ("ag", "Agência", 75), ("conta", "Conta", 125),
            ("obs", "Obs", 45), ("situacao", "Situação", 150),
        ]
        for cid, txt, larg in cabecalhos:
            self.tree_prot_fila.heading(cid, text=txt)
            self.tree_prot_fila.column(cid, width=larg, anchor="w")
        sb_prev = ttk.Scrollbar(frm_prev, orient="vertical", command=self.tree_prot_fila.yview)
        self.tree_prot_fila.configure(yscrollcommand=sb_prev.set)
        self.tree_prot_fila.pack(side="left", fill="both", expand=True)
        sb_prev.pack(side="right", fill="y")

        self._criar_area_console(
            tab,
            "protheus_restituicoes",
            "Monitoramento Restituição Alunos [02.9.0006] — Logs Delta & LGPD Ativo",
        )
        self.escrever_log_canal(
            "protheus_restituicoes",
            f"🛡️ Aba 'Restituição Alunos' pronta (Perfil: {perfil} | read_only=True | LGPD ativo | Logs delta).",
        )

    def _protheus_rest_procurar_planilha(self):
        arq = filedialog.askopenfilename(
            title="Selecionar sample_restituicoes.xlsx (Somente Leitura)",
            filetypes=[("Planilha Excel", "*.xlsx")],
        )
        if arq:
            self.entry_prot_planilha.delete(0, tk.END)
            self.entry_prot_planilha.insert(0, arq)

    def _protheus_rest_obter_modulo(self):
        if PROTHEUS_REST_MODULO is None:
            messagebox.showerror(
                "Módulo indisponível",
                "O arquivo protheus_restituicoes_modulo.py não foi carregado no ambiente.",
            )
            return None
        return PROTHEUS_REST_MODULO

    def _protheus_rest_atualizar_preview_gui(self, res: dict):
        try:
            self._lbl_rest_prev_elegiveis.config(text=f"Elegíveis: {len(res['elegiveis_auto'])}")
            self._lbl_rest_prev_sim.config(text=f"SIM (Excel): {res['ja_lancados_sim']}")
            self._lbl_rest_prev_dedup.config(text=f"Deduplicados (Log): {len(res['ja_salvos_em_log'])}")
            self._lbl_rest_prev_exc.config(text=f"Exceções (Soberana): {len(res['excecoes'])}")
            ck = res.get("checkpoint")
            if ck:
                self._lbl_rest_prev_ck.config(
                    text=f"Checkpoint: L{ck.get('linha_parada')} ({ck.get('ra_parado')})",
                    bg="#FEF3C7", fg="#92400E",
                )
            else:
                self._lbl_rest_prev_ck.config(text="Checkpoint: nenhum", bg="#F1F5F9", fg="#475569")

            for item_id in self.tree_prot_fila.get_children():
                self.tree_prot_fila.delete(item_id)
            for row in res.get("linhas_preview", []):
                self.tree_prot_fila.insert(
                    "", "end",
                    values=(
                        row["linha_excel"], row["ra"], row["nome_mascarado"],
                        row["banco_chq"], row["agencia"], row["conta"],
                        row["obs"], row["situacao"],
                    ),
                )
        except Exception:
            pass

    def _protheus_rest_diagnosticar(self):
        mod = self._protheus_rest_obter_modulo()
        if mod is None:
            return
        arq = self.entry_prot_planilha.get().strip()
        aba = self.entry_prot_aba.get().strip() or "Fila_Lancamento"
        raiz = AppConfig.obter_raiz_aplicativo()

        def _worker():
            try:
                self._protheus_rest_delta.clear()
                res = mod.diagnosticar_fila_protheus(
                    caminho_xlsx=arq,
                    aba=aba,
                    raiz_app=raiz,
                    callback_log=lambda m: self.escrever_log_canal("protheus_restituicoes", m),
                    estado_delta=self._protheus_rest_delta,
                )
                self.root.after(0, self._protheus_rest_atualizar_preview_gui, res)
                DBManager.gravar_auditoria(
                    self.state.usuario_ativo,
                    "DIAGNOSTIC",
                    "RESTITUICAO_ALUNOS",
                    aba,
                    f"Prévia read_only=True: sim={res['ja_lancados_sim']}, elegiveis={len(res['elegiveis_auto'])}, dedup={len(res['ja_salvos_em_log'])}, excecoes={len(res['excecoes'])}.",
                )
            except Exception as exc:
                self.escrever_log_canal("protheus_restituicoes", f"❌ Erro na prévia: {exc}")

        threading.Thread(target=_worker, daemon=True).start()

    def _protheus_rest_ler_limite(self):
        raw = self.entry_prot_limite.get().strip()
        if not raw:
            return None
        try:
            v = int(raw)
            return v if v > 0 else None
        except ValueError:
            messagebox.showwarning("Limite inválido", "Informe um inteiro positivo em Limite (ou deixe em branco).")
            return -1

    def _protheus_rest_executar_cdp(self, sem_salvar: bool = False, retomar: bool = False):
        if self._protheus_rest_em_execucao:
            messagebox.showinfo("Em execução", "Já existe uma execução ativa na aba Restituição Alunos.")
            return
        mod = self._protheus_rest_obter_modulo()
        if mod is None:
            return
        lim = self._protheus_rest_ler_limite()
        if lim == -1:
            return

        perfil = self._doc_perfil()
        if not self._permissoes_efetivas().get("protheus_restituicoes", False):
            messagebox.showerror("Acesso negado", "Sua conta não possui permissão para a aba Restituição Alunos.")
            return

        arq = self.entry_prot_planilha.get().strip()
        aba = self.entry_prot_aba.get().strip() or "Fila_Lancamento"
        cdp_url = self.entry_prot_cdp.get().strip() or "http://127.0.0.1:9222"
        linhas_expr = self.entry_prot_linhas.get().strip() or None
        ra_f = self.entry_prot_ra.get().strip() or None
        inc_exc = bool(self.var_prot_incluir_excecoes.get()) and perfil in ("CRIADOR", "GERENTE")

        acao_txt = "CONFERÊNCIA (sem Salvar)" if sem_salvar else ("RETOMAR CHECKPOINT" if retomar else "RODAR LOTE")
        if not messagebox.askyesno(
            f"Confirmar — {acao_txt}",
            f"Deseja executar [{acao_txt}] no Protheus [02.9.0006] via {cdp_url}?\n\n"
            f"• Planilha: read_only=True (zero escrita no .xlsx; gera baixa_sugerida_YYYYMMDD.csv)\n"
            f"• Linhas: {linhas_expr or 'Todas pendentes'} | RA: {ra_f or 'Todos'} | Limite: {lim or 'Sem limite'}\n"
            f"• Edge nunca será fechado ao final; login é sempre manual.",
        ):
            return

        self._protheus_rest_stop_event.clear()
        self._protheus_rest_em_execucao = True
        raiz = AppConfig.obter_raiz_aplicativo()
        usuario_exec = (self.state.usuario_ativo or {}).get("username", "SISTEMA")

        def _worker():
            try:
                self._protheus_rest_delta.clear()
                res = mod.executar_lote_protheus_cdp(
                    caminho_xlsx=arq,
                    aba=aba,
                    cdp_url=cdp_url,
                    linhas_expr=linhas_expr,
                    incluir_excecoes=inc_exc,
                    somente_dry_run=False,
                    sem_salvar=sem_salvar,
                    retomar_checkpoint=retomar,
                    aceitar_sx7_loja=True,
                    limite=lim,
                    filtro_ra=ra_f,
                    raiz_app=raiz,
                    stop_event=self._protheus_rest_stop_event,
                    callback_log=lambda m: self.escrever_log_canal("protheus_restituicoes", m),
                    estado_delta=self._protheus_rest_delta,
                    usuario_executor=usuario_exec,
                )
                st = res.get("status", "")
                if st in ("aguardando_login_manual", "aguardando_tela_incluir"):
                    self.root.after(
                        0,
                        lambda m=res.get("motivo", "Posicione o Protheus 02.9.0006 em Incluir."): messagebox.showinfo(
                            "Gate Manual de Sessão (CDP 9222)", m
                        ),
                    )
                DBManager.gravar_auditoria(
                    self.state.usuario_ativo,
                    "EXECUTE",
                    "RESTITUICAO_ALUNOS",
                    ra_f or (linhas_expr or "LOTE"),
                    f"[{acao_txt}] status={st}, salvos={res.get('salvos', 0)}/{res.get('alvo', 0)}, erros={res.get('erros', 0)}.",
                )
                self.root.after(100, self._protheus_rest_diagnosticar)
            except Exception as exc:
                self.escrever_log_canal("protheus_restituicoes", f"❌ Erro na execução CDP: {exc}")
            finally:
                self._protheus_rest_em_execucao = False

        threading.Thread(target=_worker, daemon=True).start()

    def _protheus_rest_pular_linha(self):
        mod = self._protheus_rest_obter_modulo()
        if mod is None:
            return
        try:
            res = mod.pular_linha_checkpoint_protheus(raiz_app=AppConfig.obter_raiz_aplicativo())
            if not res:
                messagebox.showinfo("Checkpoint", "Não há linha parada em checkpoint para pular.")
                return
            self.escrever_log_canal(
                "protheus_restituicoes",
                f"⏭ Linha L{res['linha_pulada']} ({res['ra_pulado']}) pulada no checkpoint. Restantes: {res['restantes']}.",
            )
            self._protheus_rest_diagnosticar()
        except Exception as exc:
            self.escrever_log_canal("protheus_restituicoes", f"❌ Erro ao pular linha: {exc}")

    def _protheus_rest_parar(self):
        if self._protheus_rest_em_execucao:
            self._protheus_rest_stop_event.set()
            self.escrever_log_canal("protheus_restituicoes", "⏹ Parada solicitada; salvando checkpoint após o registro atual...")
        else:
            self.escrever_log_canal("protheus_restituicoes", "ℹ️ Nenhuma execução ativa no momento.")

    def _doc_perfil(self):
        """Normaliza os perfis antigos e novos para controlar o fluxo."""
        role = str((self.state.usuario_ativo or {}).get(
            "role", "USER")).upper()
        if role in ("ADMIN", "CRIADOR", "CREATOR"):
            return "CRIADOR"
        if role in ("GERENTE", "MANAGER"):
            return "GERENTE"
        return "USER"

    def _doc_pode_ver_todos(self):
        return self._doc_perfil() in ("CRIADOR", "GERENTE")

    def _criar_layout_documentos_assinatura(self, tab):
        """Módulo de solicitação, acompanhamento e fila de assinatura."""
        self._doc_arquivo_selecionado = tk.StringVar(
            value="Nenhum PDF selecionado")
        self._doc_titulo = tk.StringVar()
        self._doc_observacao = tk.StringVar()
        user = self.state.usuario_ativo or {}

        topo = tk.Frame(tab, bg=self.COR_NAVY, padx=12, pady=10)
        topo.pack(fill="x", pady=(0, 10))
        tk.Label(topo, text="DOCUMENTOS PARA ASSINATURA", bg=self.COR_NAVY, fg="white",
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(topo, text="Envie arquivos PDF, acompanhe o status das assinaturas e visualize o histórico de aprovações.",
                 bg=self.COR_NAVY, fg="#9BB8CA", font=("Segoe UI", 9)).pack(anchor="w", pady=(3, 0))

        # Formulário compacto em duas linhas para aumentar a área da fila de solicitações.
        form = ttk.LabelFrame(tab, text=" Nova solicitação ", padding=5)
        form.pack(fill="x", pady=(0, 5))
        ttk.Label(form, text="Assunto / título:").grid(row=0,
                                                       column=0, sticky="w", padx=(0, 5), pady=2)
        ttk.Entry(form, textvariable=self._doc_titulo, width=34).grid(
            row=0, column=1, sticky="ew", padx=(0, 10), pady=2)
        ttk.Label(form, text="Observação:").grid(
            row=0, column=2, sticky="w", padx=(0, 5), pady=2)
        ttk.Entry(form, textvariable=self._doc_observacao, width=30).grid(
            row=0, column=3, sticky="ew", pady=2)
        ttk.Button(form, text="📎 Selecionar PDF", command=self._doc_selecionar_arquivo).grid(
            row=1, column=0, sticky="w", pady=3)
        ttk.Label(form, textvariable=self._doc_arquivo_selecionado).grid(
            row=1, column=1, columnspan=2, sticky="ew", padx=(0, 8), pady=3)
        ttk.Button(form, text="Enviar para assinatura", command=self._doc_enviar).grid(
            row=1, column=3, sticky="e", pady=3)
        form.columnconfigure(1, weight=2)
        form.columnconfigure(3, weight=2)

        toolbar = ttk.Frame(tab)
        toolbar.pack(fill="x", pady=(0, 5))
        # Duas linhas horizontais: os botões mantêm o alinhamento e não ficam cortados.
        linha1 = ttk.Frame(toolbar)
        linha1.pack(fill="x", pady=(0, 2))
        linha2 = ttk.Frame(toolbar)
        linha2.pack(fill="x")

        ttk.Button(linha1, text="🔄 Atualizar lista", command=self._doc_atualizar_lista).pack(
            side="left", padx=3, pady=3)
        ttk.Button(linha1, text="⬇ Baixar documento selecionado",
                   command=self._doc_baixar).pack(side="left", padx=3, pady=3)
        ttk.Button(linha1, text="📩 Ver motivo da devolução",
                   command=self._doc_abrir_motivo_devolucao).pack(side="left", padx=3, pady=3)

        self._doc_btn_aprovar = ttk.Button(
            linha2, text="✓ Aprovar", command=lambda: self._doc_mudar_status("APROVADO"))
        self._doc_btn_devolver = ttk.Button(
            linha2, text="↩ Devolver para correção", command=lambda: self._doc_mudar_status("DEVOLVIDO"))
        self._doc_btn_assinado = ttk.Button(
            linha2, text="📄 Anexar PDF assinado", command=self._doc_anexar_assinado)
        self._doc_btn_reenviar = ttk.Button(
            linha2, text="📤 Reenviar corrigido", command=self._doc_reenviar_corrigido)
        self._doc_btn_limpar_historico = ttk.Button(
            linha2, text="🧹 Limpar histórico (Criador)", command=self._doc_limpar_historico)

        perfil = self._doc_perfil()
        if perfil == "USER":
            self._doc_btn_reenviar.pack(side="left", padx=3, pady=3)
            ttk.Label(linha2, text="Reenvie aqui o documento corrigido.").pack(
                side="left", padx=8, pady=3)
            ttk.Label(linha1, text="Acompanhe seus documentos e consulte os retornos.").pack(
                side="left", padx=8, pady=3)
        if perfil == "CRIADOR":
            self._doc_btn_limpar_historico.pack(side="left", padx=3, pady=3)
        if perfil in ("CRIADOR", "GERENTE"):
            self._doc_btn_aprovar.pack(side="left", padx=3, pady=3)
            self._doc_btn_devolver.pack(side="left", padx=3, pady=3)
            self._doc_btn_assinado.pack(side="left", padx=3, pady=3)

        filtros = ttk.LabelFrame(tab, text=" Filtros da fila ", padding=6)
        filtros.pack(fill="x", pady=(0, 5))
        # Duas linhas fixas: os botões Filtrar e Limpar ficam sempre visíveis.
        filtros_linha1 = ttk.Frame(filtros)
        filtros_linha1.pack(fill="x", pady=(0, 5))
        filtros_linha2 = ttk.Frame(filtros)
        filtros_linha2.pack(fill="x")
        ttk.Label(filtros_linha1, text="Status:").pack(
            side="left", padx=(0, 4))
        self._doc_filtro_status = tk.StringVar(value="Todos")
        ttk.Combobox(filtros_linha1, textvariable=self._doc_filtro_status, state="readonly", width=16,
                     values=("Todos", "PENDENTE", "APROVADO", "DEVOLVIDO", "ASSINADO")).pack(side="left", padx=3)
        ttk.Label(filtros_linha1, text="Buscar protocolo, documento ou solicitante:").pack(
            side="left", padx=(10, 4))
        self._doc_filtro_texto = tk.StringVar()
        ttk.Entry(filtros_linha1, textvariable=self._doc_filtro_texto,
                  width=32).pack(side="left", padx=3, fill="x", expand=True)
        ttk.Button(filtros_linha1, text="Filtrar", command=self._doc_atualizar_lista).pack(
            side="left", padx=(6, 3))
        tk.Button(filtros_linha1, text="✖ LIMPAR FILTROS", command=self._doc_limpar_filtros,
                  bg="#5A2630", fg="#FFFFFF", activebackground="#7A202B",
                  activeforeground="#FFFFFF", relief="flat", cursor="hand2",
                  font=("Segoe UI", 9, "bold"), padx=10, pady=4).pack(side="left", padx=(3, 5))
        ttk.Label(
            filtros_linha2, text="Enviado de (DD/MM/AAAA):").pack(side="left", padx=(0, 3))
        self._doc_data_inicio = tk.StringVar()
        ttk.Entry(filtros_linha2, textvariable=self._doc_data_inicio,
                  width=12).pack(side="left", padx=2)
        ttk.Label(filtros_linha2, text="até:").pack(side="left", padx=3)
        self._doc_data_fim = tk.StringVar()
        ttk.Entry(filtros_linha2, textvariable=self._doc_data_fim,
                  width=12).pack(side="left", padx=2)
        self._doc_lista_expandida = False
        self._doc_btn_expandir = ttk.Button(
            filtros_linha2, text="⤢ Abrir lista em janela", command=self._doc_alternar_expansao_lista)
        self._doc_btn_expandir.pack(side="right", padx=3)

        cols = ("id", "titulo", "solicitante",
                "status", "criado", "atualizado")
        tree_holder = tk.Frame(tab, bg=self.COR_BG)
        tree_holder.pack(fill="both", expand=True, pady=(2, 0))
        self._doc_tree = ttk.Treeview(
            tree_holder, columns=cols, show="headings", height=16, selectmode="browse")
        labels = {"id": "Protocolo", "titulo": "Documento", "solicitante": "Solicitante",
                  "status": "Status", "criado": "Enviado em", "atualizado": "Atualizado em"}
        widths = {"id": 105, "titulo": 230, "solicitante": 170,
                  "status": 150, "criado": 135, "atualizado": 135}
        for c in cols:
            self._doc_tree.heading(c, text=labels[c])
            self._doc_tree.column(c, width=widths[c], anchor="w")
        doc_vsb = ttk.Scrollbar(
            tree_holder, orient="vertical", command=self._doc_tree.yview)
        doc_hsb = ttk.Scrollbar(
            tree_holder, orient="horizontal", command=self._doc_tree.xview)
        self._doc_tree.configure(
            yscrollcommand=doc_vsb.set, xscrollcommand=doc_hsb.set)
        self._doc_tree.grid(row=0, column=0, sticky="nsew")
        doc_vsb.grid(row=0, column=1, sticky="ns")
        doc_hsb.grid(row=1, column=0, sticky="ew")
        tree_holder.rowconfigure(0, weight=1)
        tree_holder.columnconfigure(0, weight=1)
        self._doc_tree.bind("<<TreeviewSelect>>", self._doc_mostrar_detalhes)
        detalhes = ttk.LabelFrame(
            tab, text=" Detalhes / motivo da devolução ", padding=7)
        detalhes.pack(fill="x", pady=(6, 0))
        self._doc_detalhes_texto = tk.Text(detalhes, height=4, wrap="word", state="disabled",
                                           bg="#061725", fg="#FFFFFF", insertbackground="#FFFFFF",
                                           selectbackground="#075578", selectforeground="#FFFFFF",
                                           font=("Segoe UI", 10, "bold"), relief="flat", padx=6, pady=5)
        self._doc_detalhes_texto.pack(fill="x", expand=True)
        retorno = ttk.LabelFrame(
            tab, text=" Retorno do Gerente ao solicitante ", padding=7)
        retorno.pack(fill="x", pady=(5, 0))
        ttk.Label(retorno, text="Este campo mostra o motivo da devolução do documento selecionado. O User só consegue consultar o retorno dos próprios protocolos.", wraplength=920).pack(anchor="w")
        self._doc_retorno_texto = tk.Text(retorno, height=4, wrap="word", state="disabled",
                                          bg="#061725", fg="#FFFFFF", insertbackground="#FFFFFF",
                                          selectbackground="#075578", selectforeground="#FFFFFF",
                                          font=("Segoe UI", 10, "bold"), relief="flat", padx=6, pady=5)
        self._doc_retorno_texto.pack(fill="x", expand=True, pady=(4, 0))
        ttk.Label(tab, text="Atenção: esta tela registra o fluxo e permite anexar o PDF final assinado; ela não aplica assinatura criptográfica automaticamente. A assinatura deverá ser feita pelo método aprovado pela empresa.", wraplength=920).pack(fill="x", pady=(7, 0))
        self._doc_atualizar_lista()

    def _doc_selecionar_arquivo(self):
        caminho = filedialog.askopenfilename(
            title="Selecionar documento PDF", filetypes=[("Documento PDF", "*.pdf")])
        if caminho:
            self._doc_caminho_origem = caminho
            self._doc_arquivo_selecionado.set(os.path.basename(caminho))

    def _doc_pasta_arquivos(self):
        base = self.prefs.get("pasta_dados_gerais") or os.path.dirname(
            DBManager._db_path)
        pasta = os.path.join(base, "Documentos_Assinatura")
        os.makedirs(pasta, exist_ok=True)
        return pasta

    def _doc_enviar(self):
        titulo = self._doc_titulo.get().strip()
        origem = getattr(self, "_doc_caminho_origem", "")
        if not titulo:
            messagebox.showwarning("Campo obrigatório",
                                   "Informe o assunto ou título do documento.")
            return
        if not origem or not os.path.isfile(origem):
            messagebox.showwarning("Anexo obrigatório",
                                   "Selecione um arquivo PDF antes de enviar.")
            return
        if not origem.lower().endswith(".pdf"):
            messagebox.showwarning(
                "Formato inválido", "Nesta primeira versão, somente arquivos PDF são aceitos.")
            return
        try:
            user = self.state.usuario_ativo or {}
            doc_id = uuid.uuid4().hex[:12].upper()
            pasta = self._doc_pasta_arquivos()
            destino = os.path.join(pasta, f"{doc_id}_ORIGINAL.pdf")
            shutil.copy2(origem, destino)
            DBManager.criar_solicitacao_assinatura({
                "id": doc_id, "titulo": titulo, "observacao": self._doc_observacao.get().strip(),
                "arquivo_original": destino, "solicitante_id": user.get("id"),
                "solicitante_nome": user.get("full_name", "Usuário"), "solicitante_email": user.get("email", "")})
            DBManager.gravar_auditoria(
                user, "DOCUMENTO_ENVIADO_ASSINATURA", "DOCUMENTOS_ASSINATURA", doc_id, titulo)
            DBManager.notificar_gestao("Novo documento para assinatura",
                                       f"{user.get('full_name', 'Colaborador')} enviou: {titulo}.", "DOCUMENTO", "DOCUMENTOS_ASSINATURA", doc_id)
            self._atualizar_badge_notificacoes()
            self._doc_titulo.set("")
            self._doc_observacao.set("")
            self._doc_arquivo_selecionado.set("Nenhum PDF selecionado")
            self._doc_caminho_origem = ""
            self._doc_atualizar_lista()
            messagebox.showinfo(
                "Solicitação enviada", f"Documento enviado para análise. Protocolo: {doc_id}")
        except Exception as e:
            logger.exception("Falha ao enviar documento para assinatura")
            messagebox.showerror(
                "Erro ao enviar", f"Não foi possível registrar o documento.\n\n{e}")

    def _doc_alternar_expansao_lista(self):
        """Abre a fila em uma janela independente, maior e redimensionável."""
        existente = getattr(self, "_doc_popup_lista", None)
        if existente is not None and existente.winfo_exists():
            existente.deiconify()
            existente.lift()
            existente.focus_force()
            return
        win = tk.Toplevel(self.root)
        self._doc_popup_lista = win
        win.title(
            "J.A.R.V.I.S. UNIP | Lista completa de documentos para assinatura")
        win.geometry("1250x700")
        win.minsize(850, 450)
        win.configure(bg=self.COR_BG)
        topo = tk.Frame(win, bg=self.COR_NAVY, padx=12, pady=10)
        topo.pack(fill="x")
        tk.Label(topo, text="FILA COMPLETA DE DOCUMENTOS PARA ASSINATURA", bg=self.COR_NAVY,
                 fg="#FFFFFF", font=("Segoe UI", 13, "bold")).pack(side="left")
        tk.Button(topo, text="✕ Fechar janela", command=win.destroy, bg="#5A2630", fg="#FFFFFF",
                  activebackground="#7A202B", activeforeground="#FFFFFF", relief="flat",
                  font=("Segoe UI", 9, "bold"), padx=10, pady=5).pack(side="right")
        holder = tk.Frame(win, bg=self.COR_BG, padx=10, pady=10)
        holder.pack(fill="both", expand=True)
        cols = ("id", "titulo", "solicitante",
                "status", "criado", "atualizado")
        tree = ttk.Treeview(holder, columns=cols,
                            show="headings", selectmode="browse")
        labels = {"id": "Protocolo", "titulo": "Documento", "solicitante": "Solicitante",
                  "status": "Status", "criado": "Enviado em", "atualizado": "Atualizado em"}
        widths = {"id": 130, "titulo": 300, "solicitante": 220,
                  "status": 150, "criado": 160, "atualizado": 160}
        for c in cols:
            tree.heading(c, text=labels[c])
            tree.column(c, width=widths[c], anchor="w")
        vsb = ttk.Scrollbar(holder, orient="vertical", command=tree.yview)
        hsb = ttk.Scrollbar(holder, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        holder.rowconfigure(0, weight=1)
        holder.columnconfigure(0, weight=1)
        for item in self._doc_tree.get_children():
            tree.insert("", "end", iid=str(item),
                        values=self._doc_tree.item(item, "values"))

        def sincronizar_selecao(_event=None):
            sel = tree.selection()
            if sel and self._doc_tree.exists(sel[0]):
                self._doc_tree.selection_set(sel[0])
                self._doc_tree.focus(sel[0])
                self._doc_tree.see(sel[0])
                self._doc_mostrar_detalhes()
        tree.bind("<<TreeviewSelect>>", sincronizar_selecao)
        barra = tk.Frame(win, bg=self.COR_BG, padx=10, pady=(0, 10))
        barra.pack(fill="x")
        tk.Label(barra, text="Dica: selecione um documento nesta janela; os detalhes serão atualizados na tela principal.",
                 bg=self.COR_BG, fg="#FFFFFF", font=("Segoe UI", 9, "bold")).pack(side="left")
        win.protocol("WM_DELETE_WINDOW", win.destroy)

    def _doc_limpar_filtros(self):
        self._doc_filtro_status.set("Todos")
        self._doc_filtro_texto.set("")
        self._doc_data_inicio.set("")
        self._doc_data_fim.set("")
        self._doc_atualizar_lista()

    def _doc_atualizar_lista(self):
        if not hasattr(self, "_doc_tree"):
            return
        for item in self._doc_tree.get_children():
            self._doc_tree.delete(item)
        user = self.state.usuario_ativo or {}
        perfil = self._doc_perfil()
        try:
            rows = DBManager.listar_documentos_assinatura(
                user, somente_proprios=(perfil == "USER"))
            status_filtro = getattr(
                self, "_doc_filtro_status", tk.StringVar(value="Todos")).get()
            termo = getattr(self, "_doc_filtro_texto",
                            tk.StringVar()).get().strip().casefold()
            inicio_txt = getattr(self, "_doc_data_inicio",
                                 tk.StringVar()).get().strip()
            fim_txt = getattr(self, "_doc_data_fim",
                              tk.StringVar()).get().strip()
            try:
                inicio = datetime.strptime(
                    inicio_txt, "%d/%m/%Y").date() if inicio_txt else None
                fim = datetime.strptime(
                    fim_txt, "%d/%m/%Y").date() if fim_txt else None
            except ValueError:
                messagebox.showwarning(
                    "Data inválida", "Informe as datas no formato DD/MM/AAAA.", parent=self.root)
                return
            if inicio and fim and inicio > fim:
                messagebox.showwarning(
                    "Período inválido", "A data inicial não pode ser posterior à data final.", parent=self.root)
                return
            for r in rows:
                if status_filtro != "Todos" and r.get("status") != status_filtro:
                    continue
                criado_txt = str(r.get("criado_em", ""))[:10]
                try:
                    criado_data = datetime.strptime(
                        criado_txt, "%Y-%m-%d").date()
                except ValueError:
                    criado_data = None
                if inicio and (criado_data is None or criado_data < inicio):
                    continue
                if fim and (criado_data is None or criado_data > fim):
                    continue
                pesquisavel = " ".join(str(r.get(k, "") or "") for k in (
                    "id", "titulo", "solicitante_nome")).casefold()
                if termo and termo not in pesquisavel:
                    continue
                self._doc_tree.insert("", "end", iid=r["id"], values=(
                    r["id"], r["titulo"], r["solicitante_nome"], r["status"], r["criado_em"], r["atualizado_em"]))
            self._doc_mostrar_detalhes()
        except Exception as e:
            logger.exception("Falha ao atualizar fila de documentos")
            messagebox.showerror(
                "Erro", f"Não foi possível carregar os documentos.\n\n{e}")

    def _doc_selecionado(self):
        sel = self._doc_tree.selection()
        if not sel:
            messagebox.showwarning("Seleção necessária",
                                   "Selecione um documento na lista.")
            return None
        user = self.state.usuario_ativo or {}
        somente_proprios = self._doc_perfil() == "USER"
        for r in DBManager.listar_documentos_assinatura(user, somente_proprios=somente_proprios):
            if r["id"] == sel[0]:
                return r
        return None

    def _doc_mostrar_detalhes(self, _event=None):
        if not hasattr(self, "_doc_detalhes_texto"):
            return
        sel = self._doc_tree.selection() if hasattr(self, "_doc_tree") else ()
        r = None
        if sel:
            user = self.state.usuario_ativo or {}
            for item in DBManager.listar_documentos_assinatura(user, somente_proprios=(self._doc_perfil() == "USER")):
                if item["id"] == sel[0]:
                    r = item
                    break
        if r:
            perfil = self._doc_perfil()
            usuario = self.state.usuario_ativo or {}
            eh_solicitante = r.get("solicitante_id") == usuario.get("id")
            parecer = r.get("parecer") or "Nenhum parecer registrado."
            # O parecer é exibido somente ao solicitante do próprio protocolo e à equipe de gestão.
            if not (eh_solicitante or perfil in ("CRIADOR", "GERENTE")):
                parecer = "Parecer restrito ao solicitante e à equipe de gestão."
            rotulo_parecer = "MOTIVO DA DEVOLUÇÃO / RETORNO DO GERENTE"
            texto = (f"Protocolo: {r.get('id', '')}\nStatus: {r.get('status', '')}\n"
                     f"Observação do envio: {r.get('observacao') or 'Nenhuma'}\n"
                     f"{rotulo_parecer}:\n{parecer}\n"
                     f"Responsável pela análise: {r.get('aprovador_nome') or 'Ainda não analisado'}")
        else:
            texto = "Selecione um documento para consultar observações, parecer e motivo de devolução."
        self._doc_detalhes_texto.config(state="normal")
        self._doc_detalhes_texto.delete("1.0", tk.END)
        self._doc_detalhes_texto.insert("1.0", texto)
        self._doc_detalhes_texto.config(state="disabled")
        if hasattr(self, "_doc_retorno_texto"):
            retorno_txt = ""
            if r and r.get("status") == "DEVOLVIDO":
                perfil = self._doc_perfil()
                usuario = self.state.usuario_ativo or {}
                eh_solicitante = r.get("solicitante_id") == usuario.get("id")
                if eh_solicitante or perfil in ("CRIADOR", "GERENTE"):
                    retorno_txt = r.get(
                        "parecer") or "O documento foi devolvido, mas não há motivo registrado. Solicite ao Gerente que informe o motivo."
            if not retorno_txt:
                retorno_txt = "Nenhum retorno de correção para exibir. Se o documento for devolvido, o motivo aparecerá aqui."
            self._doc_retorno_texto.config(state="normal")
            self._doc_retorno_texto.delete("1.0", tk.END)
            self._doc_retorno_texto.insert("1.0", retorno_txt)
            self._doc_retorno_texto.config(state="disabled")

    def _doc_abrir_motivo_devolucao(self):
        """Abre uma janela explícita com o parecer/motivo registrado para o documento selecionado."""
        r = self._doc_selecionado()
        if not r:
            return
        if r.get("status") != "DEVOLVIDO":
            messagebox.showinfo(
                "Motivo da devolução",
                "O documento selecionado não está com status DEVOLVIDO.\n\n"
                f"Status atual: {r.get('status', 'Não informado')}\n"
                "Se o gerente devolver o documento, o motivo aparecerá nesta opção.",
                parent=self.root,
            )
            return
        parecer = (r.get(
            "parecer") or "O documento foi devolvido, mas nenhum motivo foi registrado.").strip()
        janela = tk.Toplevel(self.root)
        janela.title(f"Motivo da devolução — Protocolo {r.get('id', '')}")
        janela.geometry("620x360")
        janela.transient(self.root)
        janela.grab_set()
        ttk.Label(janela, text=f"Protocolo: {r.get('id', '')}", font=(
            "Segoe UI", 10, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
        ttk.Label(janela, text=f"Documento: {r.get('titulo', '')}").pack(
            anchor="w", padx=12, pady=(0, 8))
        ttk.Label(janela, text=f"Devolvido por: {r.get('aprovador_nome') or 'Gerente não identificado'}").pack(
            anchor="w", padx=12, pady=(0, 8))
        caixa = tk.Text(janela, wrap="word", height=10, bg="#061725", fg="#FFFFFF",
                        insertbackground="#FFFFFF", selectbackground="#075578",
                        selectforeground="#FFFFFF", font=("Segoe UI", 10, "bold"), relief="flat")
        caixa.pack(fill="both", expand=True, padx=12, pady=4)
        caixa.insert("1.0", parecer)
        caixa.config(state="disabled")
        ttk.Button(janela, text="Fechar", command=janela.destroy).pack(
            anchor="e", padx=12, pady=10)

    def _doc_baixar(self):
        r = self._doc_selecionado()
        if not r:
            return
        caminho = r.get("arquivo_assinado") if r.get("status") == "ASSINADO" and r.get(
            "arquivo_assinado") else r.get("arquivo_original")
        if not caminho or not os.path.isfile(caminho):
            messagebox.showerror(
                "Arquivo indisponível", "O arquivo não foi encontrado no armazenamento compartilhado.")
            return
        destino = filedialog.asksaveasfilename(title="Salvar documento", initialfile=os.path.basename(
            caminho), defaultextension=".pdf", filetypes=[("Documento PDF", "*.pdf")])
        if destino:
            try:
                shutil.copy2(caminho, destino)
                messagebox.showinfo("Download concluído",
                                    "O documento foi salvo no local escolhido.")
            except Exception as e:
                messagebox.showerror("Erro no download", str(e))

    def _doc_reenviar_corrigido(self):
        user = self.state.usuario_ativo or {}
        r = self._doc_selecionado()
        if not r:
            return
        if r.get("status") != "DEVOLVIDO":
            messagebox.showinfo(
                "Reenvio indisponível", "Só é possível reenviar um documento que foi devolvido para correção.")
            return
        origem = filedialog.askopenfilename(
            title="Selecione o PDF corrigido", filetypes=[("Documento PDF", "*.pdf")])
        if not origem:
            return
        if not origem.lower().endswith(".pdf"):
            messagebox.showwarning(
                "Formato inválido", "Selecione um arquivo PDF.")
            return
        try:
            pasta = self._doc_pasta_arquivos()
            destino = os.path.join(
                pasta, f"{r['id']}_CORRIGIDO_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
            shutil.copy2(origem, destino)
            DBManager.reenviar_documento_assinatura(r["id"], destino, user)
            DBManager.gravar_auditoria(user, "DOCUMENTO_REENVIADO_CORRIGIDO",
                                       "DOCUMENTOS_ASSINATURA", r["id"], os.path.basename(origem))
            DBManager.notificar_gestao(
                "Documento corrigido reenviado", f"{user.get('full_name', 'Colaborador')} reenviou a versão corrigida de '{r.get('titulo', 'Documento')}'.", "DOCUMENTO", "DOCUMENTOS_ASSINATURA", r["id"])
            self._atualizar_badge_notificacoes()
            self._doc_atualizar_lista()
            messagebox.showinfo(
                "Reenviado", "A versão corrigida foi enviada para nova análise. O motivo da devolução anterior permanece no histórico do protocolo.")
        except Exception as e:
            logger.exception("Falha ao reenviar documento corrigido")
            messagebox.showerror("Erro ao reenviar", str(e))

    def _doc_mudar_status(self, status):
        user = self.state.usuario_ativo or {}
        if self._doc_perfil() not in ("CRIADOR", "GERENTE"):
            messagebox.showerror(
                "Acesso restrito", "Somente Gerente ou Criador pode aprovar ou devolver documentos.")
            return
        r = self._doc_selecionado()
        if not r:
            return
        if status == "APROVADO":
            if not messagebox.askyesno("Aprovar documento", "Confirma a aprovação deste documento? A aprovação não equivale à assinatura digital."):
                return
            parecer = "Aprovado; aguardando assinatura pelo método oficial."
        else:
            parecer = simpledialog.askstring(
                "Devolver documento", "Informe o motivo da devolução:", parent=self.root)
            if not parecer:
                return
        DBManager.atualizar_documento_assinatura(
            r["id"], status, user, parecer)
        DBManager.gravar_auditoria(
            user, "DOCUMENTO_" + status, "DOCUMENTOS_ASSINATURA", r["id"], parecer)
        if r.get("solicitante_id"):
            DBManager.criar_notificacao("Atualização do seu documento", f"{r.get('titulo', 'Documento')}: {status}. Parecer: {parecer}", "DECISAO", usuario_id=int(
                r["solicitante_id"]), recurso="DOCUMENTOS_ASSINATURA", recurso_id=r["id"])
        self._atualizar_badge_notificacoes()
        self._doc_atualizar_lista()

    def _doc_anexar_assinado(self):
        user = self.state.usuario_ativo or {}
        if self._doc_perfil() not in ("CRIADOR", "GERENTE"):
            messagebox.showerror(
                "Acesso restrito", "Somente Gerente ou Criador pode registrar o PDF assinado.")
            return
        r = self._doc_selecionado()
        if not r:
            return
        origem = filedialog.askopenfilename(
            title="Selecionar PDF já assinado", filetypes=[("Documento PDF", "*.pdf")])
        if not origem:
            return
        try:
            pasta = self._doc_pasta_arquivos()
            destino = os.path.join(pasta, f"{r['id']}_ASSINADO.pdf")
            shutil.copy2(origem, destino)
            DBManager.atualizar_documento_assinatura(
                r["id"], "ASSINADO", user, "PDF assinado anexado pelo responsável.", destino)
            DBManager.gravar_auditoria(user, "DOCUMENTO_PDF_ASSINADO_ANEXADO",
                                       "DOCUMENTOS_ASSINATURA", r["id"], os.path.basename(origem))
            if r.get("solicitante_id"):
                DBManager.criar_notificacao("Documento assinado disponível", f"O PDF assinado de '{r.get('titulo', 'Documento')}' está disponível para download.", "ASSINADO", usuario_id=int(
                    r["solicitante_id"]), recurso="DOCUMENTOS_ASSINATURA", recurso_id=r["id"])
            self._atualizar_badge_notificacoes()
            self._doc_atualizar_lista()
            messagebox.showinfo(
                "Documento atualizado", "PDF final registrado. Confirme que o arquivo foi assinado pelo método aprovado pela empresa.")
        except Exception as e:
            logger.exception("Falha ao anexar PDF assinado")
            messagebox.showerror("Erro", str(e))

    def _doc_limpar_historico(self):
        """Limpeza destrutiva exclusiva do Criador; preserva a auditoria geral."""
        if self._doc_perfil() != "CRIADOR":
            messagebox.showerror(
                "Acesso restrito", "Somente o Criador pode limpar o histórico.")
            return
        confirm = messagebox.askyesno(
            "Confirmar limpeza do histórico",
            "Isso excluirá TODAS as solicitações de assinatura e os PDFs originais/assinados associados.\n\n"
            "Os registros de auditoria serão preservados. Esta ação não pode ser desfeita.\n\nDeseja continuar?",
            icon="warning", parent=self.root)
        if not confirm:
            return
        user = self.state.usuario_ativo or {}
        try:
            existentes = DBManager.listar_documentos_assinatura(
                user, somente_proprios=False)
            DBManager.gravar_auditoria(user, "LIMPEZA_HISTORICO_DOCUMENTOS", "DOCUMENTOS_ASSINATURA", "TODOS",
                                       f"Criador iniciou limpeza de {len(existentes)} solicitações.")
            caminhos = DBManager.excluir_todas_solicitacoes_assinatura()
            pasta = self._doc_pasta_arquivos()
            ids = {str(r.get("id", "")) for r in existentes}
            removidos = 0
            # Remove arquivos vinculados aos protocolos, inclusive versões corrigidas antigas.
            for nome in os.listdir(pasta):
                if any(nome.startswith(doc_id + "_") for doc_id in ids if doc_id):
                    caminho = os.path.join(pasta, nome)
                    try:
                        if os.path.isfile(caminho):
                            os.remove(caminho)
                            removidos += 1
                    except OSError:
                        logger.warning(
                            "Não foi possível remover arquivo do histórico: %s", caminho)
            self._doc_atualizar_lista()
            messagebox.showinfo(
                "Histórico limpo", f"Solicitações excluídas: {len(caminhos)}\nArquivos removidos: {removidos}\nAuditoria preservada.")
        except Exception as e:
            logger.exception("Falha ao limpar histórico de documentos")
            messagebox.showerror(
                "Erro na limpeza", f"Não foi possível limpar o histórico.\n\n{e}")

    def _criar_layout_agenda(self, tab):
        """Solicitação de agenda com calendário e aprovação da gestão."""
        topo = tk.Frame(tab, bg=self.COR_NAVY, padx=12, pady=10)
        topo.pack(fill="x", pady=(0, 10))
        tk.Label(topo, text="AGENDA & AVISOS DE AUSÊNCIA", bg=self.COR_NAVY, fg="white",
                 font=("Segoe UI", 13, "bold")).pack(anchor="w")
        tk.Label(topo, text="Informe a data, horário e motivo. O Criador e o Gerente analisam o pedido; você acompanha o resultado aqui.",
                 bg=self.COR_NAVY, fg="#9BB8CA", font=("Segoe UI", 9), wraplength=900, justify="left").pack(anchor="w", pady=(3, 0))

        form = ttk.LabelFrame(
            tab, text=" Novo aviso / solicitação ", padding=10)
        form.pack(fill="x", pady=(0, 8))
        self._agenda_data = tk.StringVar(
            value=datetime.now().strftime("%d/%m/%Y"))
        self._agenda_hora = tk.StringVar(value="09:00")
        self._agenda_motivo = tk.StringVar(value="Exame")
        self._agenda_descricao = tk.StringVar()
        ttk.Label(form, text="Data da Ausência (DD/MM/AAAA):").grid(row=0,
                                                                    column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self._agenda_data, width=14).grid(
            row=0, column=1, sticky="w", pady=4)
        ttk.Button(form, text="📅 Calendário", command=self._agenda_abrir_calendario).grid(
            row=0, column=2, padx=5, pady=4)
        ttk.Label(form, text="Horário (HH:MM):").grid(
            row=0, column=3, sticky="w", padx=(12, 8), pady=4)
        ttk.Entry(form, textvariable=self._agenda_hora, width=9).grid(
            row=0, column=4, sticky="w", pady=4)
        ttk.Label(form, text="Motivo (Atraso, Falta, Exame):").grid(
            row=1, column=0, sticky="w", padx=(0, 8), pady=4)
        ttk.Combobox(form, textvariable=self._agenda_motivo, state="readonly", width=22,
                     values=("Chegada mais tarde", "Exame", "Consulta médica", "Ausência", "Compromisso pessoal", "Outro")).grid(row=1, column=1, columnspan=2, sticky="w", pady=4)
        ttk.Label(form, text="Descrição:").grid(
            row=2, column=0, sticky="nw", padx=(0, 8), pady=4)
        ttk.Entry(form, textvariable=self._agenda_descricao, width=75).grid(
            row=2, column=1, columnspan=4, sticky="ew", pady=4)
        ttk.Button(form, text="📨 Enviar para aprovação", command=self._agenda_enviar).grid(
            row=3, column=1, sticky="w", pady=(8, 0))
        form.columnconfigure(4, weight=1)

        user = self.state.usuario_ativo or {}
        filtros_agenda = ttk.LabelFrame(
            tab, text=" Filtro por data de solicitação ", padding=6)
        filtros_agenda.pack(fill="x", pady=(0, 5))
        ttk.Label(
            filtros_agenda, text="Solicitado de (DD/MM/AAAA):").pack(side="left", padx=(0, 4))
        self._agenda_data_inicio = tk.StringVar()
        ttk.Entry(filtros_agenda, textvariable=self._agenda_data_inicio,
                  width=12).pack(side="left", padx=3)
        ttk.Label(filtros_agenda, text="até:").pack(side="left", padx=3)
        self._agenda_data_fim = tk.StringVar()
        ttk.Entry(filtros_agenda, textvariable=self._agenda_data_fim,
                  width=12).pack(side="left", padx=3)
        ttk.Button(filtros_agenda, text="Filtrar período",
                   command=self._agenda_atualizar).pack(side="left", padx=4)
        ttk.Button(filtros_agenda, text="Limpar", command=lambda: (self._agenda_data_inicio.set(
            ""), self._agenda_data_fim.set(""), self._agenda_atualizar())).pack(side="left", padx=3)
        agenda_holder = tk.Frame(tab, bg=self.COR_BG)
        agenda_holder.pack(fill="both", expand=True, pady=(3, 5))
        self._agenda_tree = ttk.Treeview(agenda_holder, columns=(
            "data", "hora", "motivo", "solicitante", "status", "parecer"), show="headings", height=12)
        for col, titulo, largura in (("data", "Data", 95), ("hora", "Hora", 65), ("motivo", "Motivo", 150), ("solicitante", "Solicitante", 160), ("status", "Status", 100), ("parecer", "Retorno da gestão", 280)):
            self._agenda_tree.heading(col, text=titulo)
            self._agenda_tree.column(col, width=largura, anchor="w")
        agenda_vsb = ttk.Scrollbar(
            agenda_holder, orient="vertical", command=self._agenda_tree.yview)
        agenda_hsb = ttk.Scrollbar(
            agenda_holder, orient="horizontal", command=self._agenda_tree.xview)
        self._agenda_tree.configure(
            yscrollcommand=agenda_vsb.set, xscrollcommand=agenda_hsb.set)
        self._agenda_tree.grid(row=0, column=0, sticky="nsew")
        agenda_vsb.grid(row=0, column=1, sticky="ns")
        agenda_hsb.grid(row=1, column=0, sticky="ew")
        agenda_holder.rowconfigure(0, weight=1)
        agenda_holder.columnconfigure(0, weight=1)
        self._agenda_cache = {}
        self._agenda_tree.bind("<<TreeviewSelect>>",
                               self._agenda_mostrar_retorno)

        painel_retorno = ttk.LabelFrame(
            tab, text="Retorno da Gestão", padding=7)
        painel_retorno.pack(fill="x", pady=(0, 6))
        self._agenda_txt_retorno = scrolledtext.ScrolledText(
            painel_retorno, height=3, wrap="word", font=("Segoe UI", 9), state="disabled")
        self._agenda_txt_retorno.pack(fill="x", expand=False)

        acoes = ttk.Frame(tab)
        acoes.pack(fill="x")
        self._agenda_lista_expandida = False
        self._agenda_btn_expandir = ttk.Button(
            acoes, text="⤢ Expandir lista", command=self._agenda_alternar_expansao_lista)
        self._agenda_btn_expandir.pack(side="left", padx=(0, 6))
        ttk.Button(acoes, text="🔄 Atualizar lista",
                   command=self._agenda_atualizar).pack(side="left")
        if self._doc_perfil() in ("CRIADOR", "GERENTE"):
            ttk.Button(acoes, text="✅ Aprovar selecionado", command=lambda: self._agenda_analisar(
                "APROVADO")).pack(side="left", padx=5)
            ttk.Button(acoes, text="❌ Negar selecionado", command=lambda: self._agenda_analisar(
                "NEGADO")).pack(side="left", padx=5)
        self._agenda_atualizar()

    def _agenda_alternar_expansao_lista(self):
        self._agenda_lista_expandida = not getattr(
            self, "_agenda_lista_expandida", False)
        self._agenda_tree.configure(
            height=22 if self._agenda_lista_expandida else 12)
        self._agenda_btn_expandir.configure(
            text="⤡ Recolher lista" if self._agenda_lista_expandida else "⤢ Expandir lista")

    def _agenda_abrir_calendario(self):
        import calendar
        try:
            atual = datetime.strptime(self._agenda_data.get(), "%d/%m/%Y")
        except ValueError:
            atual = datetime.now()
        win = tk.Toplevel(self.root)
        win.title("Escolher data")
        win.transient(self.root)
        mes_var = tk.IntVar(value=atual.month)
        ano_var = tk.IntVar(value=atual.year)
        cab = ttk.Frame(win, padding=8)
        cab.pack(fill="x")
        grade = ttk.Frame(win, padding=8)
        grade.pack()

        def render():
            for w in grade.winfo_children():
                w.destroy()
            for w in cab.winfo_children():
                w.destroy()
            ttk.Button(cab, text="◀", width=3,
                       command=lambda: mudar(-1)).grid(row=0, column=0)
            ttk.Label(cab, text=f"{calendar.month_name[mes_var.get()]} {ano_var.get()}").grid(
                row=0, column=1, padx=12)
            ttk.Button(cab, text="▶", width=3,
                       command=lambda: mudar(1)).grid(row=0, column=2)
            for c, dia in enumerate(("Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom")):
                ttk.Label(grade, text=dia, width=4,
                          anchor="center").grid(row=0, column=c)
            for r, semana in enumerate(calendar.monthcalendar(ano_var.get(), mes_var.get()), start=1):
                for c, dia in enumerate(semana):
                    if dia:
                        ttk.Button(grade, text=str(dia), width=4,
                                   command=lambda d=dia: selecionar(d)).grid(row=r, column=c, padx=1, pady=1)

        def mudar(delta):
            m, a = mes_var.get()+delta, ano_var.get()
            if m < 1:
                m, a = 12, a-1
            if m > 12:
                m, a = 1, a+1
            mes_var.set(m)
            ano_var.set(a)
            render()

        def selecionar(dia):
            self._agenda_data.set(
                f"{dia:02d}/{mes_var.get():02d}/{ano_var.get():04d}")
            win.destroy()
        render()

    def _agenda_enviar(self):
        data_txt = self._agenda_data.get().strip()
        hora_txt = self._agenda_hora.get().strip()
        motivo = self._agenda_motivo.get().strip()
        descricao = self._agenda_descricao.get().strip()
        try:
            data_iso = datetime.strptime(
                data_txt, "%d/%m/%Y").strftime("%Y-%m-%d")
            datetime.strptime(hora_txt, "%H:%M")
        except ValueError:
            messagebox.showwarning(
                "Data ou hora inválida", "Escolha uma data no calendário e informe a hora no formato HH:MM.", parent=self.root)
            return
        if not motivo:
            messagebox.showwarning(
                "Motivo obrigatório", "Selecione o motivo do aviso.", parent=self.root)
            return
        user = self.state.usuario_ativo or {}
        try:
            DBManager.criar_aviso_agenda(
                data_iso, hora_txt, motivo, descricao, user)
            aviso_id = None
            try:
                with sqlite3.connect(DBManager._db_path) as _conn:
                    _row = _conn.execute(
                        "SELECT id FROM avisos_agenda WHERE solicitante_id=? ORDER BY id DESC LIMIT 1", (user.get("id"),)).fetchone()
                    aviso_id = _row[0] if _row else None
            except Exception:
                logger.exception(
                    "Não foi possível localizar o protocolo do aviso recém-criado")
            DBManager.gravar_auditoria(user, "AVISO_AGENDA_ENVIADO", "AGENDA_AUSENCIAS", str(
                aviso_id or data_iso), f"{hora_txt} - {motivo}")
            DBManager.notificar_gestao(
                "Novo aviso de agenda", f"{user.get('full_name', 'Colaborador')}: {motivo}, em {data_txt} às {hora_txt}.", "AGENDA", "AGENDA_AUSENCIAS", str(aviso_id or ""))
            self._atualizar_badge_notificacoes()
            self._agenda_descricao.set("")
            self._agenda_atualizar()
            messagebox.showinfo(
                "Enviado", "Sua solicitação foi enviada. O Criador e o Gerente poderão aprovar ou negar.", parent=self.root)
        except Exception as e:
            logger.exception("Falha ao enviar aviso de agenda")
            messagebox.showerror("Erro ao enviar aviso",
                                 str(e), parent=self.root)

    def _agenda_atualizar(self):
        if not hasattr(self, "_agenda_tree"):
            return
        for item in self._agenda_tree.get_children():
            self._agenda_tree.delete(item)
        user = self.state.usuario_ativo or {}
        gestor = self._doc_perfil() in ("CRIADOR", "GERENTE")
        try:
            registros = DBManager.listar_avisos_agenda(
                user, somente_proprios=not gestor)
            inicio_txt = getattr(self, "_agenda_data_inicio",
                                 tk.StringVar()).get().strip()
            fim_txt = getattr(self, "_agenda_data_fim",
                              tk.StringVar()).get().strip()
            try:
                inicio = datetime.strptime(
                    inicio_txt, "%d/%m/%Y").date() if inicio_txt else None
                fim = datetime.strptime(
                    fim_txt, "%d/%m/%Y").date() if fim_txt else None
            except ValueError:
                messagebox.showwarning(
                    "Data inválida", "Informe as datas no formato DD/MM/AAAA.", parent=self.root)
                return
            if inicio and fim and inicio > fim:
                messagebox.showwarning(
                    "Período inválido", "A data inicial não pode ser posterior à data final.", parent=self.root)
                return
            self._agenda_cache = {str(r.get("id")): dict(r) for r in registros}
            for r in registros:
                criado_txt = str(r.get("criado_em", ""))[:10]
                try:
                    criado_data = datetime.strptime(
                        criado_txt, "%Y-%m-%d").date()
                except ValueError:
                    criado_data = None
                if inicio and (criado_data is None or criado_data < inicio):
                    continue
                if fim and (criado_data is None or criado_data > fim):
                    continue
                data_exibida = datetime.strptime(
                    r["data_evento"], "%Y-%m-%d").strftime("%d/%m/%Y")
                detalhe = r.get("parecer_gerencia") or r.get(
                    "descricao") or "—"
                self._agenda_tree.insert("", "end", iid=str(r["id"]), values=(data_exibida, r.get(
                    "hora_evento", ""), r.get("motivo", ""), r["solicitante_nome"], r.get("status", "PENDENTE"), detalhe))
            if hasattr(self, "_agenda_txt_retorno"):
                self._agenda_txt_retorno.configure(state="normal")
                self._agenda_txt_retorno.delete("1.0", tk.END)
                self._agenda_txt_retorno.insert(
                    "1.0", "Selecione um aviso na lista para consultar a descrição e o retorno da gestão.")
                self._agenda_txt_retorno.configure(state="disabled")
        except Exception as e:
            logger.exception("Falha ao listar avisos de agenda")
            messagebox.showerror(
                "Erro", f"Não foi possível carregar os avisos.\n\n{e}", parent=self.root)

    def _agenda_mostrar_retorno(self, _event=None):
        """Exibe descrição do aviso e parecer da gestão sem alterar o fluxo de aprovação."""
        if not hasattr(self, "_agenda_txt_retorno"):
            return
        selecao = self._agenda_tree.selection() if hasattr(self, "_agenda_tree") else ()
        registro = getattr(self, "_agenda_cache", {}).get(
            str(selecao[0])) if selecao else None
        self._agenda_txt_retorno.configure(state="normal")
        self._agenda_txt_retorno.delete("1.0", tk.END)
        if not registro:
            texto = "Selecione um aviso na lista para consultar a descrição e o retorno da gestão."
        else:
            texto = (
                f"Aviso nº {registro.get('id', '—')} | {registro.get('data_evento', '')} "
                f"às {registro.get('hora_evento', '')} | {registro.get('motivo', '')}\n"
                f"Descrição do solicitante: {registro.get('descricao') or 'Não informada.'}\n"
                f"Status: {registro.get('status') or 'PENDENTE'}\n"
                f"Retorno da gestão: {registro.get('parecer_gerencia') or 'Ainda não há retorno da gestão.'}"
            )
        self._agenda_txt_retorno.insert("1.0", texto)
        self._agenda_txt_retorno.configure(state="disabled")

    def _agenda_analisar(self, status):
        if self._doc_perfil() not in ("CRIADOR", "GERENTE"):
            messagebox.showerror(
                "Acesso negado", "Somente Criador e Gerente podem analisar avisos.", parent=self.root)
            return
        sel = self._agenda_tree.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione", "Selecione uma solicitação na lista.", parent=self.root)
            return
        from tkinter import simpledialog
        parecer = simpledialog.askstring(
            "Parecer da gestão", "Informe o retorno para o solicitante (opcional):", parent=self.root) or ""
        try:
            _aviso_rows = DBManager.listar_avisos_agenda(
                self.state.usuario_ativo or {}, somente_proprios=False)
            _aviso = next((x for x in _aviso_rows if str(
                x.get("id")) == str(sel[0])), {})
            DBManager.analisar_aviso_agenda(
                int(sel[0]), status, parecer, self.state.usuario_ativo or {})
            if _aviso.get("solicitante_id"):
                DBManager.criar_notificacao("Resposta da gerência sobre sua agenda", f"Sua solicitação de {_aviso.get('motivo', 'agenda')} foi {status.lower()}. Parecer: {parecer or 'Sem observações adicionais.'}", "DECISAO", usuario_id=int(
                    _aviso["solicitante_id"]), recurso="AGENDA_AUSENCIAS", recurso_id=str(sel[0]))
            self._atualizar_badge_notificacoes()
            DBManager.gravar_auditoria(self.state.usuario_ativo, "AVISO_AGENDA_ANALISADO",
                                       "AGENDA_AUSENCIAS", sel[0], status + " - " + parecer)
            self._agenda_atualizar()
            messagebox.showinfo(
                "Atualizado", f"Solicitação {status.lower()}.", parent=self.root)
        except Exception as e:
            messagebox.showerror("Erro", str(e), parent=self.root)

    def _criar_layout_configuracoes(self, tab):
        frame_modo = tk.Frame(tab, bg=self.COR_CARD, bd=1,
                              relief="solid", padx=10, pady=8)
        frame_modo.pack(fill="x", pady=(0, 8))

        tk.Label(frame_modo, text="MODO DE CONFIGURAÇÃO:", font=("Segoe UI", 10, "bold"),
                 bg=self.COR_CARD, fg="#FFFFFF").pack(side="left", padx=(0, 10))

        self.modo_config_var = tk.StringVar(value="automatico")
        rb_auto = tk.Radiobutton(frame_modo, text="⚡ Automática", variable=self.modo_config_var,
                                 value="automatico", bg=self.COR_CARD, fg="#FFFFFF",
                                 activebackground=self.COR_CARD, activeforeground="#FFFFFF",
                                 selectcolor="#0B3045", font=("Segoe UI", 9, "bold"),
                                 command=self._alternar_modo_configuracao)
        rb_auto.pack(side="left", padx=6)

        rb_manual = tk.Radiobutton(frame_modo, text="🛠️ Manual", variable=self.modo_config_var,
                                   value="manual", bg=self.COR_CARD, fg="#FFFFFF",
                                   activebackground=self.COR_CARD, activeforeground="#FFFFFF",
                                   selectcolor="#0B3045", font=("Segoe UI", 9, "bold"),
                                   command=self._alternar_modo_configuracao)
        rb_manual.pack(side="left", padx=6)

        self.btn_varredura_auto = tk.Button(frame_modo, text="🔎 LOCALIZAR TUDO NO MEU COMPUTADOR / REDE", bg=self.COR_NAVY, fg=self.COR_GOLD,
                                            font=("Segoe UI", 8, "bold"), relief="flat", cursor="hand2", padx=10, command=self._executar_varredura_automatica)
        self.btn_varredura_auto.pack(side="right")

        self.frame_cfg_controls = tk.Frame(tab, bg=self.COR_CARD)
        self.frame_cfg_controls.pack(fill="x")
        # Tkinter clássico não herda o foreground do tema ttk: fixar branco nesta área.
        self.frame_cfg_controls.option_add("*Label.foreground", "#FFFFFF")
        self.frame_cfg_controls.option_add(
            "*Label.font", ("Segoe UI", 10, "bold"))

        ttk.Label(self.frame_cfg_controls, text="Pasta Local (Processados):").grid(
            row=0, column=0, sticky="w", pady=4)
        self.entry_downloads = ttk.Entry(self.frame_cfg_controls)
        self.entry_downloads.insert(0, self.prefs["pasta_downloads"])
        self.entry_downloads.grid(row=0, column=1, sticky="ew", padx=6, pady=4)
        self.btn_browse_downloads = ttk.Button(
            self.frame_cfg_controls, text="Alterar...", command=self._procurar_pasta_downloads)
        self.btn_browse_downloads.grid(row=0, column=2, padx=2)

        ttk.Label(self.frame_cfg_controls, text="Pasta Central (WARNING / Alertas):").grid(
            row=1, column=0, sticky="w", pady=4)
        self.entry_rejeitados = ttk.Entry(self.frame_cfg_controls)
        self.entry_rejeitados.insert(0, self.prefs["pasta_rejeitados"])
        self.entry_rejeitados.grid(
            row=1, column=1, sticky="ew", padx=6, pady=4)
        self.btn_browse_rejeitados = ttk.Button(
            self.frame_cfg_controls, text="Alterar...", command=self._procurar_pasta_rejeitados)
        self.btn_browse_rejeitados.grid(row=1, column=2, padx=2)

        ttk.Label(self.frame_cfg_controls, text="Executável Tesseract OCR:").grid(
            row=2, column=0, sticky="w", pady=4)
        self.entry_tesseract = ttk.Entry(self.frame_cfg_controls)
        self.entry_tesseract.insert(0, self.prefs["tesseract_path"])
        self.entry_tesseract.grid(row=2, column=1, sticky="ew", padx=6, pady=4)
        self.btn_browse_tesseract = ttk.Button(
            self.frame_cfg_controls, text="Procurar...", command=self._procurar_tesseract)
        self.btn_browse_tesseract.grid(row=2, column=2, padx=2)

        self.frame_cfg_controls.columnconfigure(1, weight=1)

        frame_atalhos = tk.Frame(self.frame_cfg_controls, bg=self.COR_CARD)
        frame_atalhos.grid(row=3, column=0, columnspan=3,
                           sticky="ew", pady=(8, 2))

        ttk.Button(frame_atalhos, text="📂 Abrir Pasta Carimbados",
                   command=self._abrir_pasta_carimbados).pack(side="left", padx=2)
        ttk.Button(frame_atalhos, text="📂 Abrir Pasta Central (WARNING)",
                   command=self._abrir_pasta_warning).pack(side="left", padx=2)
        ttk.Button(frame_atalhos, text="💾 Salvar Configurações",
                   command=self._salvar_configuracoes_formulario).pack(side="right", padx=2)

        self._alternar_modo_configuracao()
        self._criar_area_console(
            tab, "sistema", "Log Técnico & Diagnóstico do J.A.R.V.I.S. UNIP")

    def _criar_layout_administracao(self, tab):
        sub_nb = ttk.Notebook(tab)
        sub_nb.pack(fill="both", expand=True)
        # Mantém referências para abrir a gestão de documentos diretamente pelo painel.
        self.nb_administracao = sub_nb

        tab_dash_adm = ttk.Frame(sub_nb, padding=8)
        tab_usuarios_adm = ttk.Frame(sub_nb, padding=8)
        tab_auditoria_adm = ttk.Frame(sub_nb, padding=8)
        tab_solicitacoes_adm = ttk.Frame(sub_nb, padding=8)
        tab_gestao_documentos = ttk.Frame(sub_nb, padding=8)
        tab_rede_adm = ttk.Frame(sub_nb, padding=8)
        self.tab_gestao_documentos = tab_gestao_documentos

        sub_nb.add(tab_dash_adm, text="  📊 Estatísticas & Visão Geral  ")
        sub_nb.add(tab_usuarios_adm, text="  👥 Gerenciamento de Usuários  ")
        sub_nb.add(tab_auditoria_adm,
                   text="  📜 Trilha de Auditoria & Exportação  ")
        sub_nb.add(tab_solicitacoes_adm, text="  ✉ Solicitações ao ADM  ")
        self._criar_painel_solicitacoes_adm(tab_solicitacoes_adm)
        sub_nb.add(tab_gestao_documentos,
                   text="  📄 Documentos para Assinatura  ")
        self._criar_painel_gestao_documentos(tab_gestao_documentos)
        sub_nb.add(tab_rede_adm, text="  🌐 Status da Rede  ")
        self._criar_painel_status_rede_adm(tab_rede_adm)

        self.lbl_stats_adm = tk.Label(tab_dash_adm, text="Carregando estatísticas...", font=(
            "Segoe UI", 10), bg=self.COR_CARD, justify="left")
        self.lbl_stats_adm.pack(anchor="w", padx=10, pady=10)
        ttk.Button(tab_dash_adm, text="🔄 Atualizar Estatísticas",
                   command=self._carregar_metricas_admin).pack(anchor="w", padx=10, pady=(0, 8))
        ttk.Button(
            tab_dash_adm,
            text="🗂️ ABRIR GESTÃO DE DOCUMENTOS — EXCLUIR TESTES",
            command=self._abrir_gestao_documentos_admin
        ).pack(anchor="w", padx=10, pady=(0, 10))
        tk.Label(
            tab_dash_adm,
            text="Selecione documentos na lista e use 'Excluir selecionado(s)'. A exclusão remove o protocolo e os PDFs vinculados; a trilha de auditoria é preservada.",
            bg=self.COR_CARD, fg=self.COR_TEXTO, wraplength=900, justify="left"
        ).pack(anchor="w", padx=10, pady=(0, 8))

        frame_filtro_u = tk.Frame(tab_usuarios_adm, bg=self.COR_CARD)
        frame_filtro_u.pack(fill="x", pady=(0, 6))

        tk.Label(frame_filtro_u, text="Buscar:", font=("Segoe UI", 9,
                 "bold"), bg=self.COR_CARD).pack(side="left", padx=4)
        self.entry_filtro_user = ttk.Entry(frame_filtro_u, width=22)
        self.entry_filtro_user.pack(side="left", padx=4)
        tk.Label(frame_filtro_u, text="Perfil:", font=("Segoe UI", 9,
                 "bold"), bg=self.COR_CARD).pack(side="left", padx=4)
        self.cb_filtro_perfil_user = ttk.Combobox(
            frame_filtro_u, values=["Todos", "ADMIN", "GERENTE", "USER"], width=11, state="readonly")
        self.cb_filtro_perfil_user.set("Todos")
        self.cb_filtro_perfil_user.pack(side="left", padx=2)
        tk.Label(frame_filtro_u, text="Status:", font=("Segoe UI", 9,
                 "bold"), bg=self.COR_CARD).pack(side="left", padx=4)
        self.cb_filtro_status_user = ttk.Combobox(
            frame_filtro_u, values=["Todos", "ACTIVE", "INACTIVE"], width=11, state="readonly")
        self.cb_filtro_status_user.set("Todos")
        self.cb_filtro_status_user.pack(side="left", padx=2)
        ttk.Button(frame_filtro_u, text="🔍 Filtrar",
                   command=self._atualizar_tabela_usuarios).pack(side="left", padx=4)
        ttk.Button(frame_filtro_u, text="🧹 Limpar",
                   command=self._limpar_filtros_usuarios).pack(side="left", padx=2)

        self.tree_usuarios = ttk.Treeview(tab_usuarios_adm, columns=(
            "id", "nome", "email", "func", "setor", "perfil", "status", "ultimo_login"), show="headings", height=8)
        for col, titulo in [("id", "ID"), ("nome", "Nome"), ("email", "E-mail"), ("func", "Funcional"),
                            ("setor", "Setor"), ("perfil", "Perfil"), ("status", "Status"), ("ultimo_login", "Último Acesso")]:
            self.tree_usuarios.heading(col, text=titulo)
            self.tree_usuarios.column(col, width=105 if col != "nome" else 180)
        self.tree_usuarios.pack(fill="both", expand=True)

        # Ações em duas linhas para que Permissões de Abas nunca fique cortado.
        frame_acoes_u = tk.Frame(tab_usuarios_adm, bg=self.COR_CARD)
        frame_acoes_u.pack(fill="x", pady=6)
        linha_acoes_1 = tk.Frame(frame_acoes_u, bg=self.COR_CARD)
        linha_acoes_1.pack(fill="x", pady=(0, 4))
        linha_acoes_2 = tk.Frame(frame_acoes_u, bg=self.COR_CARD)
        linha_acoes_2.pack(fill="x")
        ttk.Button(linha_acoes_1, text="🟢 Ativar", command=lambda: self._acao_alterar_status_user(
            "ACTIVE")).pack(side="left", padx=3)
        ttk.Button(linha_acoes_1, text="🔴 Desativar", command=lambda: self._acao_alterar_status_user(
            "INACTIVE")).pack(side="left", padx=3)
        ttk.Button(linha_acoes_1, text="✏ Editar dados",
                   command=self._editar_usuario_selecionado).pack(side="left", padx=3)
        ttk.Button(linha_acoes_1, text="🔑 Redefinir Senha",
                   command=self._acao_admin_redefinir_senha).pack(side="left", padx=3)
        ttk.Button(linha_acoes_2, text="👑 Tornar Criador",
                   command=lambda: self._acao_alterar_perfil_user("ADMIN")).pack(side="left", padx=3)
        ttk.Button(linha_acoes_2, text="🛡️ Tornar Gerente", command=lambda: self._acao_alterar_perfil_user(
            "GERENTE")).pack(side="left", padx=3)
        ttk.Button(linha_acoes_2, text="👤 Tornar User", command=lambda: self._acao_alterar_perfil_user(
            "USER")).pack(side="left", padx=3)
        ttk.Button(linha_acoes_2, text="🔐 Permissões de Abas",
                   command=self._abrir_permissoes_abas).pack(side="left", padx=3)

        frame_filtro_aud = tk.Frame(tab_auditoria_adm, bg=self.COR_CARD)
        frame_filtro_aud.pack(fill="x", pady=(0, 6))

        tk.Label(frame_filtro_aud, text="Ação:", font=("Segoe UI", 8,
                 "bold"), bg=self.COR_CARD).pack(side="left", padx=2)
        self.entry_filtro_acao = ttk.Entry(frame_filtro_aud, width=14)
        self.entry_filtro_acao.pack(side="left", padx=2)

        tk.Label(frame_filtro_aud, text="Usuário/Func:", font=("Segoe UI",
                 8, "bold"), bg=self.COR_CARD).pack(side="left", padx=2)
        self.entry_filtro_usuario_aud = ttk.Entry(frame_filtro_aud, width=14)
        self.entry_filtro_usuario_aud.pack(side="left", padx=2)

        tk.Label(frame_filtro_aud, text="Recurso/Texto:", font=("Segoe UI",
                 8, "bold"), bg=self.COR_CARD).pack(side="left", padx=2)
        self.entry_filtro_recurso_aud = ttk.Entry(frame_filtro_aud, width=16)
        self.entry_filtro_recurso_aud.pack(side="left", padx=2)

        ttk.Button(frame_filtro_aud, text="🔍 Buscar Logs",
                   command=self._atualizar_tabela_auditoria).pack(side="left", padx=4)
        ttk.Button(frame_filtro_aud, text="🧹 Limpar",
                   command=self._limpar_filtros_auditoria).pack(side="left", padx=2)

        btn_exp_csv = tk.Button(frame_filtro_aud, text="📥 Exportar CSV", font=(
            "Segoe UI", 8, "bold"), bg=self.COR_NAVY, fg=self.COR_GOLD, relief="flat", command=lambda: self._exportar_auditoria("csv"))
        btn_exp_csv.pack(side="right", padx=2)
        btn_exp_json = tk.Button(frame_filtro_aud, text="📥 Exportar JSON", font=(
            "Segoe UI", 8, "bold"), bg=self.COR_NAVY, fg=self.COR_GOLD, relief="flat", command=lambda: self._exportar_auditoria("json"))
        btn_exp_json.pack(side="right", padx=2)

        self.tree_auditoria = ttk.Treeview(tab_auditoria_adm, columns=(
            "id", "data", "func", "nome", "setor", "acao", "recurso", "detalhes"), show="headings", height=10)
        for col, titulo in [("id", "#"), ("data", "Data/Hora"), ("func", "Funcional"), ("nome", "Usuário"),
                            ("setor", "Setor"), ("acao", "Ação"), ("recurso", "Recurso"), ("detalhes", "Descrição Detalhada")]:
            self.tree_auditoria.heading(col, text=titulo)
            self.tree_auditoria.column(
                col, width=110 if col != "detalhes" else 260)
        self.tree_auditoria.pack(fill="both", expand=True)

        self._carregar_metricas_admin()
        self._atualizar_tabela_usuarios()
        self._atualizar_tabela_auditoria()

    def _abrir_gestao_documentos_admin(self):
        """Abre diretamente a área de exclusão de documentos do administrador."""
        if str((self.state.usuario_ativo or {}).get("role", "")).strip().upper() not in ("ADMIN", "CRIADOR", "CREATOR"):
            messagebox.showerror(
                "Acesso restrito",
                "Somente o administrador/Criador pode acessar a gestão de exclusão de documentos.",
                parent=self.root,
            )
            return
        notebook = getattr(self, "nb_administracao", None)
        tab = getattr(self, "tab_gestao_documentos", None)
        if notebook is None or tab is None:
            messagebox.showerror(
                "Gestão indisponível",
                "A área de Gestão de Documentos não foi inicializada. Feche e abra o J.A.R.V.I.S. novamente.",
                parent=self.root,
            )
            return
        notebook.select(tab)
        self._admin_docs_atualizar()

    def _criar_painel_gestao_documentos(self, tab):
        """Painel administrativo para localizar, revisar e excluir protocolos de teste."""
        topo = tk.Frame(tab, bg=self.COR_NAVY, padx=10, pady=8)
        topo.pack(fill="x", pady=(0, 8))
        tk.Label(topo, text="DOCUMENTOS PARA ASSINATURA — ADMINISTRAÇÃO", bg=self.COR_NAVY,
                 fg="#FFFFFF", font=("Segoe UI", 11, "bold")).pack(side="left")
        ttk.Button(topo, text="🔄 Atualizar lista",
                   command=self._admin_docs_atualizar).pack(side="right")

        tk.Label(tab, text="Pesquise pelo protocolo ou filtre por documento, solicitante e status. "
                 "Selecione os registros na tabela e confirme a exclusão. Os registros de auditoria são preservados.",
                 bg=self.COR_CARD, fg="#FFFFFF", anchor="w", justify="left",
                 wraplength=1000, padx=8, pady=7).pack(fill="x", pady=(0, 7))

        filtros = tk.Frame(tab, bg=self.COR_CARD, padx=8, pady=8)
        filtros.pack(fill="x", pady=(0, 7))
        tk.Label(filtros, text="Protocolo:", bg=self.COR_CARD, fg="#FFFFFF").grid(
            row=0, column=0, sticky="w", padx=(0, 5), pady=3)
        self.entry_admin_doc_protocolo = ttk.Entry(filtros, width=24)
        self.entry_admin_doc_protocolo.grid(
            row=0, column=1, sticky="ew", padx=(0, 8), pady=3)
        tk.Label(filtros, text="Texto (documento/solicitante):", bg=self.COR_CARD,
                 fg="#FFFFFF").grid(row=0, column=2, sticky="w", padx=(0, 5), pady=3)
        self.entry_admin_doc_texto = ttk.Entry(filtros, width=30)
        self.entry_admin_doc_texto.grid(
            row=0, column=3, sticky="ew", padx=(0, 8), pady=3)
        tk.Label(filtros, text="Status:", bg=self.COR_CARD, fg="#FFFFFF").grid(
            row=1, column=0, sticky="w", padx=(0, 5), pady=3)
        self.combo_admin_doc_status = ttk.Combobox(filtros, width=21, state="readonly", values=(
            "Todos", "Pendente", "Em análise", "Aprovado", "Assinado", "Devolvido", "Rejeitado"))
        self.combo_admin_doc_status.set("Todos")
        self.combo_admin_doc_status.grid(
            row=1, column=1, sticky="ew", padx=(0, 8), pady=3)
        ttk.Button(filtros, text="🔎 Pesquisar / Filtrar", command=self._admin_docs_atualizar).grid(
            row=1, column=2, padx=(0, 5), pady=3, sticky="ew")
        ttk.Button(filtros, text="✖ Limpar filtros", command=self._admin_docs_limpar_filtros).grid(
            row=1, column=3, padx=(0, 5), pady=3, sticky="w")
        self.btn_admin_doc_excluir_solicitacao = ttk.Button(
            filtros, text="🗑 Excluir Solicitação", command=self._admin_docs_excluir_solicitacao
        )
        self.btn_admin_doc_excluir_solicitacao.grid(
            row=1, column=4, padx=(4, 0), pady=3, sticky="w")
        filtros.columnconfigure(1, weight=1)
        filtros.columnconfigure(3, weight=1)
        filtros.columnconfigure(4, weight=0)
        self.entry_admin_doc_protocolo.bind(
            "<Return>", lambda _e: self._admin_docs_atualizar())
        self.entry_admin_doc_texto.bind(
            "<Return>", lambda _e: self._admin_docs_atualizar())

        cols = ("id", "titulo", "solicitante",
                "status", "criado", "atualizado")
        self.tree_admin_documentos = ttk.Treeview(
            tab, columns=cols, show="headings", selectmode="extended", height=12)
        headers = {"id": "Protocolo", "titulo": "Documento", "solicitante": "Solicitante",
                   "status": "Status", "criado": "Enviado em", "atualizado": "Atualizado em"}
        widths = {"id": 150, "titulo": 260, "solicitante": 200,
                  "status": 130, "criado": 150, "atualizado": 150}
        for col in cols:
            self.tree_admin_documentos.heading(col, text=headers[col])
            self.tree_admin_documentos.column(
                col, width=widths[col], anchor="w")
        vsb = ttk.Scrollbar(tab, orient="vertical",
                            command=self.tree_admin_documentos.yview)
        hsb = ttk.Scrollbar(tab, orient="horizontal",
                            command=self.tree_admin_documentos.xview)
        self.tree_admin_documentos.configure(
            yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.tree_admin_documentos.pack(side="top", fill="both", expand=True)
        vsb.pack(side="right", fill="y")
        hsb.pack(fill="x")

        acoes = tk.Frame(tab, bg=self.COR_CARD)
        acoes.pack(fill="x", pady=(8, 0))
        ttk.Button(acoes, text="🗑️ EXCLUIR SELECIONADO(S)",
                   command=self._admin_docs_excluir_selecionados).pack(side="left", padx=(0, 6))
        ttk.Button(acoes, text="🗑️ Excluir protocolo encontrado",
                   command=self._admin_docs_excluir_protocolo_filtrado).pack(side="left", padx=6)
        ttk.Button(acoes, text="☑ Selecionar todos visíveis", command=lambda: self.tree_admin_documentos.selection_set(
            self.tree_admin_documentos.get_children())).pack(side="left", padx=6)
        ttk.Button(acoes, text="Limpar seleção", command=lambda: self.tree_admin_documentos.selection_remove(
            self.tree_admin_documentos.selection())).pack(side="left", padx=6)
        self.lbl_admin_docs_total = tk.Label(
            acoes, text="0 documento(s)", bg=self.COR_CARD, fg="#FFFFFF", font=("Segoe UI", 9, "bold"))
        self.lbl_admin_docs_total.pack(side="right", padx=6)
        self._admin_docs_atualizar()

    def _admin_docs_limpar_filtros(self):
        for nome in ("entry_admin_doc_protocolo", "entry_admin_doc_texto"):
            campo = getattr(self, nome, None)
            if campo is not None:
                campo.delete(0, "end")
        combo = getattr(self, "combo_admin_doc_status", None)
        if combo is not None:
            combo.set("Todos")
        self._admin_docs_atualizar()

    def _admin_docs_excluir_protocolo_filtrado(self):
        protocolo = (self.entry_admin_doc_protocolo.get() or "").strip(
        ) if hasattr(self, "entry_admin_doc_protocolo") else ""
        if not protocolo:
            messagebox.showwarning(
                "Informe o protocolo", "Digite o protocolo que deseja localizar no campo Protocolo e clique em Pesquisar.", parent=self.root)
            return
        visiveis = list(self.tree_admin_documentos.get_children()) if hasattr(
            self, "tree_admin_documentos") else []
        correspondentes = [
            iid for iid in visiveis if protocolo.casefold() in str(iid).casefold()]
        if len(correspondentes) != 1:
            messagebox.showwarning(
                "Protocolo não único", f"A pesquisa encontrou {len(correspondentes)} protocolo(s) correspondente(s). Refine o número até encontrar exatamente um registro.", parent=self.root)
            return
        self.tree_admin_documentos.selection_set(correspondentes)
        self.tree_admin_documentos.focus(correspondentes[0])
        self._admin_docs_excluir_selecionados()

    def _admin_docs_atualizar(self):
        tree = getattr(self, "tree_admin_documentos", None)
        if tree is None or not tree.winfo_exists():
            return
        for item in tree.get_children():
            tree.delete(item)
        try:
            rows = DBManager.listar_documentos_assinatura(
                somente_proprios=False)
            protocolo = (self.entry_admin_doc_protocolo.get() or "").strip(
            ).casefold() if hasattr(self, "entry_admin_doc_protocolo") else ""
            termo = (self.entry_admin_doc_texto.get() or "").strip(
            ).casefold() if hasattr(self, "entry_admin_doc_texto") else ""
            status = self.combo_admin_doc_status.get().strip().casefold() if hasattr(self,
                                                                                     "combo_admin_doc_status") else "todos"
            exibidos = 0
            for r in rows:
                doc_id = str(r.get("id", ""))
                titulo = str(r.get("titulo", "") or "")
                solicitante = str(r.get("solicitante_nome", "") or "")
                status_doc = str(r.get("status", "") or "")
                if protocolo and protocolo not in doc_id.casefold():
                    continue
                if termo and termo not in f"{titulo} {solicitante}".casefold():
                    continue
                if status not in ("", "todos") and status not in status_doc.casefold():
                    continue
                tree.insert("", "end", iid=doc_id, values=(doc_id, titulo, solicitante, status_doc, r.get(
                    "criado_em", ""), r.get("atualizado_em", "")))
                exibidos += 1
            if hasattr(self, "lbl_admin_docs_total"):
                self.lbl_admin_docs_total.config(
                    text=f"Exibindo {exibidos} de {len(rows)} documento(s)")
        except Exception as e:
            logger.exception("Falha ao carregar gestão de documentos")
            messagebox.showerror(
                "Erro", f"Não foi possível carregar os documentos.\n\n{e}", parent=self.root)

    def _admin_docs_excluir_solicitacao(self):
        """Exclui uma única solicitação selecionada na tabela administrativa."""
        user = self.state.usuario_ativo or {}
        perfil = str(user.get("role", "")).strip().upper()
        if perfil not in ("CRIADOR", "CREATOR", "ADMIN", "GERENTE", "MANAGER"):
            messagebox.showerror(
                "Acesso restrito",
                "Somente Criador/Admin ou Gerente pode excluir solicitações.",
                parent=self.root,
            )
            return

        tree = getattr(self, "tree_admin_documentos", None)
        selecionados = list(tree.selection()) if tree else []
        if len(selecionados) != 1:
            messagebox.showwarning(
                "Selecione uma solicitação",
                "Selecione exatamente uma solicitação na tabela administrativa para excluir.",
                parent=self.root,
            )
            return

        doc_id = str(selecionados[0])
        valores = tree.item(doc_id, "values")
        titulo = str(valores[1]) if len(valores) > 1 else "Solicitação"
        if not messagebox.askyesno(
            "Confirmar exclusão",
            f"Deseja excluir esta solicitação de assinatura?\n\n"
            f"Protocolo: {doc_id}\nDocumento: {titulo}\n\n"
            "Os PDFs vinculados serão removidos quando possível e a auditoria será preservada. "
            "Esta ação não pode ser desfeita.",
            icon="warning",
            parent=self.root,
        ):
            return

        try:
            registro = DBManager.excluir_documento_assinatura(doc_id, user)
            if not registro:
                messagebox.showwarning(
                    "Solicitação não encontrada",
                    "Este protocolo já não existe no banco de dados.",
                    parent=self.root,
                )
                self._admin_docs_atualizar()
                return

            pasta = self._doc_pasta_arquivos()
            caminhos = [registro.get("arquivo_original"),
                        registro.get("arquivo_assinado")]
            try:
                caminhos.extend(
                    os.path.join(pasta, nome)
                    for nome in os.listdir(pasta)
                    if nome.startswith(doc_id + "_")
                )
            except OSError:
                pass
            falhas = 0
            for caminho in set(c for c in caminhos if c):
                try:
                    if os.path.isfile(caminho):
                        os.remove(caminho)
                except OSError:
                    falhas += 1
                    logger.warning(
                        "Não foi possível remover PDF da solicitação %s: %s", doc_id, caminho)

            self._admin_docs_atualizar()
            if hasattr(self, "_doc_atualizar_lista"):
                self._doc_atualizar_lista()
            mensagem = f"A solicitação {doc_id} foi excluída.\nAuditoria preservada."
            if falhas:
                mensagem += f"\n{falhas} arquivo(s) não puderam ser removidos."
            messagebox.showinfo("Solicitação excluída",
                                mensagem, parent=self.root)
        except Exception as e:
            logger.exception("Falha ao excluir solicitação pela administração")
            messagebox.showerror(
                "Erro na exclusão",
                f"Não foi possível excluir a solicitação.\n\n{e}",
                parent=self.root,
            )

    def _admin_docs_excluir_selecionados(self):
        if str((self.state.usuario_ativo or {}).get("role", "")).strip().upper() not in ("ADMIN", "CRIADOR", "CREATOR"):
            messagebox.showerror(
                "Acesso restrito", "Somente o administrador/Criador pode excluir documentos.", parent=self.root)
            return
        tree = getattr(self, "tree_admin_documentos", None)
        selecionados = list(tree.selection()) if tree else []
        if not selecionados:
            messagebox.showwarning(
                "Seleção necessária", "Selecione pelo menos um documento na lista.", parent=self.root)
            return
        if not messagebox.askyesno("Confirmar exclusão", f"Excluir {len(selecionados)} documento(s) selecionado(s), seus PDFs vinculados e os registros de protocolo?\n\nA ação não pode ser desfeita. A auditoria será preservada.", icon="warning", parent=self.root):
            return
        user = self.state.usuario_ativo or {}
        pasta = self._doc_pasta_arquivos()
        excluidos = 0
        falhas_arquivo = 0
        try:
            for doc_id in selecionados:
                registro = DBManager.excluir_documento_assinatura(
                    str(doc_id), user)
                if not registro:
                    continue
                excluidos += 1
                # Remove todas as versões vinculadas ao protocolo, inclusive PDFs corrigidos.
                try:
                    nomes_pasta = os.listdir(
                        pasta) if os.path.isdir(pasta) else []
                except OSError:
                    nomes_pasta = []
                for nome in nomes_pasta:
                    if nome.startswith(str(doc_id) + "_"):
                        caminho = os.path.join(pasta, nome)
                        try:
                            if os.path.isfile(caminho):
                                os.remove(caminho)
                        except OSError:
                            falhas_arquivo += 1
                for caminho in (registro.get("arquivo_original"), registro.get("arquivo_assinado")):
                    if caminho and os.path.isfile(caminho):
                        try:
                            os.remove(caminho)
                        except OSError:
                            falhas_arquivo += 1
            self._admin_docs_atualizar()
            if hasattr(self, "_doc_atualizar_lista"):
                self._doc_atualizar_lista()
            mensagem = f"Documentos excluídos: {excluidos}.\nAuditoria preservada."
            if falhas_arquivo:
                mensagem += f"\nArquivos que não puderam ser removidos: {falhas_arquivo}."
            messagebox.showinfo("Exclusão concluída",
                                mensagem, parent=self.root)
        except Exception as e:
            logger.exception("Falha ao excluir documentos selecionados")
            messagebox.showerror(
                "Erro na exclusão", f"Ocorreu um erro ao excluir os documentos.\n\n{e}", parent=self.root)

    def _abrir_janela_solicitacao_adm(self):
        """Abre a central de solicitações ao ADM em uma janela flutuante."""
        janela_existente = getattr(self, "_janela_solicitacao_adm", None)
        if janela_existente is not None:
            try:
                if janela_existente.winfo_exists():
                    janela_existente.deiconify()
                    janela_existente.lift()
                    janela_existente.focus_force()
                    self._atualizar_meus_chamados_adm()
                    return
            except tk.TclError:
                pass

        janela = tk.Toplevel(self.root)
        self._janela_solicitacao_adm = janela
        janela.title("J.A.R.V.I.S. UNIP — Solicitação ao ADM")
        janela.geometry("1180x820")
        janela.minsize(900, 650)
        janela.configure(bg=self.COR_BG)
        janela.transient(self.root)

        tab = tk.Frame(janela, bg=self.COR_CARD, padx=12, pady=12)
        tab.pack(fill="both", expand=True)
        tk.Label(tab, text="SOLICITAÇÃO AO ADM", bg=self.COR_CARD, fg=self.COR_CYAN,
                 font=("Segoe UI", 14, "bold")).pack(anchor="w", pady=(0, 2))
        tk.Label(tab, text="Abra um chamado, acompanhe o prazo e veja a resposta do ADM no mesmo lugar.",
                 bg=self.COR_CARD, fg=self.COR_MUTED, font=("Segoe UI", 9)).pack(anchor="w", pady=(0, 8))

        # Abertura do chamado fica compacta; a maior parte da tela é dedicada ao acompanhamento.
        form_box = ttk.LabelFrame(
            tab, text="Novo chamado para o ADM", padding=8)
        form_box.pack(fill="x", pady=(0, 8))
        linha_form = ttk.Frame(form_box)
        linha_form.pack(fill="x")
        ttk.Label(linha_form, text="Título:").pack(side="left")
        self._adm_req_titulo = ttk.Entry(linha_form)
        self._adm_req_titulo.pack(
            side="left", fill="x", expand=True, padx=(6, 10))
        ttk.Button(linha_form, text="📎 Anexar",
                   command=self._selecionar_anexo_solicitacao).pack(side="left", padx=2)
        self._adm_req_anexo = tk.StringVar(value="Nenhum arquivo")
        ttk.Label(linha_form, textvariable=self._adm_req_anexo,
                  width=24).pack(side="left", padx=6)
        ttk.Button(linha_form, text="Enviar chamado",
                   command=self._enviar_solicitacao_adm).pack(side="right")

        self._adm_req_texto = scrolledtext.ScrolledText(
            form_box, height=4, wrap="word")
        self._adm_req_texto.pack(fill="x", pady=(6, 0))
        self._adm_req_caminho = ""

        acompanhamento = ttk.LabelFrame(
            tab, text="MEUS CHAMADOS — acompanhamento completo", padding=8)
        acompanhamento.pack(fill="both", expand=True)

        barra_acomp = ttk.Frame(acompanhamento)
        barra_acomp.pack(fill="x", pady=(0, 6))
        ttk.Button(barra_acomp, text="↻ Atualizar",
                   command=self._atualizar_meus_chamados_adm).pack(side="left")
        self.lbl_meus_chamados_info = ttk.Label(
            barra_acomp, text="Todos os chamados enviados por você aparecem aqui.")
        self.lbl_meus_chamados_info.pack(side="left", padx=12)

        # Lista ampla: nenhum chamado é escondido; a resposta pode ser consultada no painel inferior.
        lista_box = ttk.Frame(acompanhamento)
        lista_box.pack(fill="both", expand=True)
        colunas = ("id", "data", "titulo", "status",
                   "tempo", "respondido", "resposta")
        self.tree_meus_chamados_adm = ttk.Treeview(
            lista_box, columns=colunas, show="headings", height=15)
        configuracoes = [
            ("id", "Nº", 55), ("data", "Data de envio",
                               145), ("titulo", "Chamado / Assunto", 280),
            ("status", "Status", 120), ("tempo", "Tempo", 130),
            ("respondido", "Resposta em", 145), ("resposta", "Retorno", 210)
        ]
        for col, titulo, largura in configuracoes:
            self.tree_meus_chamados_adm.heading(col, text=titulo)
            self.tree_meus_chamados_adm.column(
                col, width=largura, anchor="w", stretch=(col in ("titulo", "resposta")))
        self.tree_meus_chamados_adm.tag_configure(
            "nova_resposta", font=("Segoe UI", 9, "bold"))
        self.tree_meus_chamados_adm.tag_configure(
            "pendente", font=("Segoe UI", 9))
        scroll_y = ttk.Scrollbar(
            lista_box, orient="vertical", command=self.tree_meus_chamados_adm.yview)
        scroll_x = ttk.Scrollbar(
            lista_box, orient="horizontal", command=self.tree_meus_chamados_adm.xview)
        self.tree_meus_chamados_adm.configure(
            yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.tree_meus_chamados_adm.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        lista_box.grid_rowconfigure(0, weight=1)
        lista_box.grid_columnconfigure(0, weight=1)
        self.tree_meus_chamados_adm.bind(
            "<<TreeviewSelect>>", self._mostrar_meu_chamado_adm)

        ttk.Label(
            acompanhamento, text="Detalhes do chamado / conversa com o ADM:").pack(anchor="w", pady=(7, 2))
        self.txt_meu_chamado_adm = scrolledtext.ScrolledText(
            acompanhamento, height=10, wrap="word", state="disabled")
        self.txt_meu_chamado_adm.pack(fill="both", expand=True)

        self._atualizar_indicadores_solicitacao_adm()
        self._atualizar_meus_chamados_adm()

    def _atualizar_meus_chamados_adm(self):
        if not hasattr(self, "tree_meus_chamados_adm"):
            return
        user = self.state.usuario_ativo or {}
        uid = user.get("id")
        for iid in self.tree_meus_chamados_adm.get_children():
            self.tree_meus_chamados_adm.delete(iid)
        if uid is None:
            return
        try:
            with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                conn.row_factory = sqlite3.Row
                rows = conn.execute("""
                    SELECT id, criado_em, titulo, status, respondido_em, resposta_adm, lida_usuario
                    FROM solicitacoes_adm
                    WHERE usuario_id=?
                    ORDER BY id DESC
                """, (uid,)).fetchall()
            for r in rows:
                tempo = self._tempo_chamado_adm(
                    r["criado_em"], r["respondido_em"])
                status = r["status"] or "ABERTA"
                resposta = (r["resposta_adm"] or "").strip().replace("\n", " ")
                if len(resposta) > 65:
                    resposta = resposta[:62] + "..."
                aviso = "🔔 NOVA RESPOSTA" if r["respondido_em"] and not r["lida_usuario"] else (
                    resposta or "Aguardando retorno")
                tag = "nova_resposta" if r["respondido_em"] and not r["lida_usuario"] else (
                    "pendente" if not r["respondido_em"] else "")
                self.tree_meus_chamados_adm.insert(
                    "", "end", iid=str(r["id"]),
                    values=(r["id"], r["criado_em"] or "—", r["titulo"] or "(sem título)",
                            status, tempo, r["respondido_em"] or "—", aviso), tags=(tag,) if tag else ()
                )
            self._atualizar_indicadores_solicitacao_adm()
            if hasattr(self, "lbl_meus_chamados_info"):
                self.lbl_meus_chamados_info.configure(
                    text=f"{len(rows)} chamado(s) encontrado(s) • clique em um chamado para ver sua solicitação e o retorno do ADM.")
        except Exception as e:
            messagebox.showerror(
                "Meus chamados", f"Não foi possível carregar seus chamados.\n{e}")

    def _tempo_chamado_adm(self, criado_em, respondido_em=None):
        """Tempo até a resposta ou tempo atual em aberto."""
        try:
            inicio = datetime.fromisoformat(str(criado_em))
            fim = datetime.fromisoformat(
                str(respondido_em)) if respondido_em else datetime.now()
            segundos = max(0, int((fim - inicio).total_seconds()))
            dias, resto = divmod(segundos, 86400)
            horas, resto = divmod(resto, 3600)
            minutos = resto // 60
            if dias:
                return f"{dias}d {horas}h"
            if horas:
                return f"{horas}h {minutos}min"
            return f"{minutos} min"
        except (ValueError, TypeError):
            return "—"

    def _mostrar_meu_chamado_adm(self, _event=None):
        if not hasattr(self, "tree_meus_chamados_adm"):
            return
        selecionados = self.tree_meus_chamados_adm.selection()
        if not selecionados:
            return
        sid = selecionados[0]
        user = self.state.usuario_ativo or {}
        try:
            with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                conn.row_factory = sqlite3.Row
                r = conn.execute("""
                    SELECT id, usuario_id, usuario_nome, setor, criado_em, titulo, mensagem, status,
                           resposta_adm, respondido_em, anexo_nome
                    FROM solicitacoes_adm WHERE id=? AND usuario_id=?
                """, (sid, user.get("id"))).fetchone()
                if r and r["respondido_em"]:
                    conn.execute(
                        "UPDATE solicitacoes_adm SET lida_usuario=1 WHERE id=? AND usuario_id=?", (sid, user.get("id")))
                    conn.commit()
            if not r:
                return
            detalhes = (
                f"CHAMADO Nº {r['id']}\n"
                f"ABERTO EM: {r['criado_em'] or '—'}\n"
                f"TEMPO ATÉ O RETORNO / TEMPO EM ABERTO: {self._tempo_chamado_adm(r['criado_em'], r['respondido_em'])}\n"
                f"STATUS: {r['status'] or 'ABERTA'}\n"
                f"ASSUNTO: {r['titulo'] or ''}\n"
                f"SOLICITANTE: {r['usuario_nome'] or 'Você'}\n"
                f"SETOR: {r['setor'] or '—'}\n\n"
                "════════════════════════════════════\n"
                "SUA SOLICITAÇÃO\n"
                "════════════════════════════════════\n"
                f"{r['mensagem'] or ''}\n\n"
                "════════════════════════════════════\n"
                f"RETORNO DO ADM — {r['respondido_em'] or 'aguardando resposta'}\n"
                "════════════════════════════════════\n"
                f"{r['resposta_adm'] or 'O ADM ainda não respondeu a este chamado.'}\n"
            )
            if r["anexo_nome"]:
                detalhes += f"\nANEXO ENVIADO: {r['anexo_nome']}\n"
            self.txt_meu_chamado_adm.configure(state="normal")
            self.txt_meu_chamado_adm.delete("1.0", tk.END)
            self.txt_meu_chamado_adm.insert("1.0", detalhes)
            self.txt_meu_chamado_adm.configure(state="disabled")
            self._atualizar_indicadores_solicitacao_adm()
            # A seleção representa a leitura da nova resposta.
            self.root.after(50, self._atualizar_meus_chamados_adm)
        except Exception as e:
            messagebox.showerror("Detalhes do chamado",
                                 f"Não foi possível abrir o chamado.\n{e}")

    def _atualizar_indicadores_solicitacao_adm(self):
        """Calcula os indicadores do solicitante e atualiza o dashboard global."""
        try:
            with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                usuario = self.state.usuario_ativo or {}
                uid = usuario.get("id")
                if uid is not None:
                    total = conn.execute(
                        "SELECT COUNT(*) FROM solicitacoes_adm WHERE usuario_id=?", (uid,)
                    ).fetchone()[0]
                    respondidos = conn.execute(
                        "SELECT COUNT(*) FROM solicitacoes_adm WHERE usuario_id=? AND respondido_em IS NOT NULL", (uid,)
                    ).fetchone()[0]
                    novas = conn.execute(
                        "SELECT COUNT(*) FROM solicitacoes_adm WHERE usuario_id=? AND respondido_em IS NOT NULL AND COALESCE(lida_usuario,1)=0", (uid,)
                    ).fetchone()[0]
                    ultimo = conn.execute(
                        "SELECT MAX(criado_em) FROM solicitacoes_adm WHERE usuario_id=?", (uid,)
                    ).fetchone()[0]
                else:
                    total = respondidos = novas = 0
                    ultimo = None
            abertos = max(0, total - respondidos)
            ultimo_txt = "—"
            if ultimo:
                try:
                    ultimo_txt = datetime.fromisoformat(
                        str(ultimo)).strftime("%d/%m/%Y %H:%M")
                except (ValueError, TypeError):
                    ultimo_txt = str(ultimo)
            # Mantém os cálculos disponíveis para o dashboard principal, sem widgets duplicados na aba.
            self._dados_dashboard_solicitacao_adm = {
                "total": total, "aguardando": abertos, "respondidos": respondidos,
                "novas": novas, "ultimo": ultimo_txt,
            }
        except Exception:
            self._dados_dashboard_solicitacao_adm = {
                "total": "—", "aguardando": "—", "respondidos": "—",
                "novas": "—", "ultimo": "—",
            }

    def _selecionar_anexo_solicitacao(self):
        caminho = filedialog.askopenfilename(
            parent=self.root, title="Selecione uma foto ou arquivo")
        if caminho:
            self._adm_req_caminho = caminho
            self._adm_req_anexo.set(os.path.basename(caminho))

    def _enviar_solicitacao_adm(self):
        user = self.state.usuario_ativo or {}
        titulo = self._adm_req_titulo.get().strip()
        mensagem = self._adm_req_texto.get("1.0", tk.END).strip()
        if not titulo or not mensagem:
            messagebox.showwarning(
                "Campos obrigatórios", "Preencha o título e a descrição da solicitação.")
            return
        anexo_path = None
        anexo_nome = None
        try:
            if getattr(self, "_adm_req_caminho", ""):
                pasta = os.path.join(os.path.dirname(
                    DBManager._db_path), "anexos_solicitacoes_adm")
                os.makedirs(pasta, exist_ok=True)
                nome_seguro = f"{datetime.now().strftime('%Y%m%d%H%M%S')}_{os.path.basename(self._adm_req_caminho)}"
                anexo_path = os.path.join(pasta, nome_seguro)
                shutil.copy2(self._adm_req_caminho, anexo_path)
                anexo_nome = os.path.basename(self._adm_req_caminho)
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                conn.execute("INSERT INTO solicitacoes_adm(usuario_id,usuario_nome,setor,titulo,mensagem,anexo_path,anexo_nome,criado_em) VALUES(?,?,?,?,?,?,?,?)",
                             (user.get("id"), user.get("full_name", "Usuário"), user.get("department", ""), titulo, mensagem, anexo_path, anexo_nome, agora))
                conn.commit()
                req_id = conn.execute(
                    "SELECT last_insert_rowid()").fetchone()[0]
            DBManager.notificar_gestao(
                "Nova solicitação ao ADM", f"{user.get('full_name', 'Usuário')} ({user.get('department', '')}) enviou: {titulo}", "SOLICITACAO_ADM", "SOLICITACAO_ADM", str(req_id))
            DBManager.gravar_auditoria(
                user, "USER_REQUEST", "SOLICITACAO_ADM", str(req_id), titulo)
            self._adm_req_titulo.delete(0, tk.END)
            self._adm_req_texto.delete("1.0", tk.END)
            self._adm_req_caminho = ""
            self._adm_req_anexo.set("Nenhum arquivo anexado")
            self._atualizar_meus_chamados_adm()
            messagebox.showinfo(
                "Solicitação enviada", f"Sua solicitação nº {req_id} foi encaminhada ao ADM. Você pode acompanhar o status e a resposta na seção 'Meus chamados e respostas do ADM'.")
        except Exception as e:
            messagebox.showerror(
                "Erro", f"Não foi possível enviar a solicitação.\n{e}")

    def _criar_painel_solicitacoes_adm(self, tab):
        """Caixa de entrada exclusiva da gestão para solicitações recebidas."""
        barra = ttk.Frame(tab)
        barra.pack(fill="x", pady=(0, 6))
        ttk.Button(barra, text="↻ Atualizar", command=self._atualizar_solicitacoes_adm).pack(
            side="left", padx=2)
        ttk.Button(barra, text="✓ Marcar como lida",
                   command=self._marcar_solicitacao_lida).pack(side="left", padx=2)
        ttk.Button(barra, text="✉ Responder", command=self._responder_solicitacao_adm).pack(
            side="left", padx=2)
        ttk.Button(barra, text="⛔ Recusar", command=lambda: self._definir_status_solicitacao(
            "RECUSADA")).pack(side="left", padx=2)
        ttk.Button(barra, text="✓ Concluir", command=lambda: self._definir_status_solicitacao(
            "CONCLUÍDA")).pack(side="left", padx=2)
        ttk.Button(barra, text="🗑 Excluir", command=self._excluir_solicitacao_adm).pack(
            side="left", padx=2)
        cols = ("id", "data", "usuario", "setor",
                "titulo", "status", "lida", "anexo")
        self.tree_solicitacoes_adm = ttk.Treeview(
            tab, columns=cols, show="headings", height=9, selectmode="browse")
        labels = ("ID", "Data", "Solicitante", "Setor",
                  "Título", "Status", "Leitura", "Anexo")
        for c, label in zip(cols, labels):
            self.tree_solicitacoes_adm.heading(c, text=label)
            self.tree_solicitacoes_adm.column(c, width=75 if c in (
                "id", "lida") else (220 if c == "titulo" else 125), anchor="w")
        self.tree_solicitacoes_adm.pack(fill="both", expand=True)
        ttk.Button(tab, text="📎 Abrir anexo selecionado",
                   command=self._abrir_anexo_solicitacao).pack(anchor="w", pady=(5, 2))
        ttk.Label(
            tab, text="Detalhes da solicitação / resposta enviada:").pack(anchor="w", pady=(5, 0))
        self.txt_solicitacao_adm = scrolledtext.ScrolledText(
            tab, height=8, wrap="word")
        self.txt_solicitacao_adm.pack(fill="both", expand=True, pady=4)
        self.tree_solicitacoes_adm.bind(
            "<<TreeviewSelect>>", self._mostrar_solicitacao_adm)
        self._atualizar_solicitacoes_adm()

    def _atualizar_solicitacoes_adm(self):
        if not hasattr(self, "tree_solicitacoes_adm"):
            return
        for i in self.tree_solicitacoes_adm.get_children():
            self.tree_solicitacoes_adm.delete(i)
        with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
            conn.row_factory = sqlite3.Row
            rows = conn.execute(
                "SELECT * FROM solicitacoes_adm ORDER BY CASE WHEN UPPER(status) IN ('ABERTA','PENDENTE','AGUARDANDO') THEN 0 ELSE 1 END, id DESC").fetchall()
        self._solicitacoes_adm_cache = {str(r["id"]): dict(r) for r in rows}
        for r in rows:
            self.tree_solicitacoes_adm.insert("", "end", iid=str(r["id"]), values=(
                r["id"], r["criado_em"], r["usuario_nome"], r["setor"], r["titulo"], r["status"], "Lida" if r["lida_adm"] else "NOVA", r["anexo_nome"] or "—"))
        self._atualizar_indicadores_solicitacao_adm()

    def _solicitacao_adm_selecionada(self):
        sel = self.tree_solicitacoes_adm.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione", "Selecione uma solicitação na fila.")
            return None
        return sel[0], getattr(self, "_solicitacoes_adm_cache", {}).get(sel[0], {})

    def _mostrar_solicitacao_adm(self, _event=None):
        item = self._solicitacao_adm_selecionada_silenciosa()
        if not item:
            return
        _, r = item
        self.txt_solicitacao_adm.delete("1.0", tk.END)
        detalhes = (f"Solicitante: {r.get('usuario_nome', '')}\n"
                    f"Setor: {r.get('setor', '')}\nData: {r.get('criado_em', '')}\n"
                    f"Status: {r.get('status', '')}\nTítulo: {r.get('titulo', '')}\n\n"
                    f"Solicitação:\n{r.get('mensagem', '')}\n\n"
                    f"Resposta do ADM:\n{r.get('resposta_adm') or 'Ainda não respondida.'}\n\n"
                    f"Anexo: {r.get('anexo_nome') or 'Nenhum'}")
        self.txt_solicitacao_adm.insert(tk.END, detalhes)

    def _solicitacao_adm_selecionada_silenciosa(self):
        sel = self.tree_solicitacoes_adm.selection()
        if not sel:
            return None
        return sel[0], getattr(self, "_solicitacoes_adm_cache", {}).get(sel[0], {})

    def _marcar_solicitacao_lida(self):
        item = self._solicitacao_adm_selecionada()
        if not item:
            return
        sid, _ = item
        with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
            conn.execute(
                "UPDATE solicitacoes_adm SET lida_adm=1 WHERE id=?", (sid,))
            conn.commit()
        self._atualizar_solicitacoes_adm()
        if self.tree_solicitacoes_adm.exists(sid):
            self.tree_solicitacoes_adm.selection_set(sid)
            self._mostrar_solicitacao_adm()

    def _responder_solicitacao_adm(self):
        item = self._solicitacao_adm_selecionada()
        if not item:
            return
        sid, r = item
        win = tk.Toplevel(self.root)
        win.title(f"Responder solicitação #{sid}")
        win.geometry("620x420")
        win.transient(self.root)
        win.grab_set()
        ttk.Label(win, text=f"Resposta para {r.get('usuario_nome', 'usuário')} — {r.get('titulo', '')}", wraplength=580).pack(
            anchor="w", padx=12, pady=10)
        campo = scrolledtext.ScrolledText(win, height=12, wrap="word")
        campo.pack(fill="both", expand=True, padx=12, pady=5)
        if r.get("resposta_adm"):
            campo.insert("1.0", r["resposta_adm"])

        def enviar():
            resposta = campo.get("1.0", tk.END).strip()
            if not resposta:
                messagebox.showwarning(
                    "Resposta vazia", "Escreva uma resposta antes de enviar.", parent=win)
                return
            agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                conn.execute(
                    "UPDATE solicitacoes_adm SET resposta_adm=?, respondido_em=?, status='RESPONDIDA', lida_adm=1, lida_usuario=0 WHERE id=?", (resposta, agora, sid))
                conn.commit()
            try:
                if r.get("usuario_id"):
                    DBManager.criar_notificacao("O ADM respondeu ao seu chamado", f"Chamado nº {sid} — {r.get('titulo', '')}\nResposta: {resposta}", "RESPOSTA_ADM", usuario_id=int(
                        r["usuario_id"]), recurso="SOLICITACAO_ADM", recurso_id=str(sid))
            except Exception as e:
                logging.exception(
                    "Falha ao notificar solicitante do chamado %s: %s", sid, e)
            DBManager.gravar_auditoria(self.state.usuario_ativo or {
            }, "RESPONDER_SOLICITACAO", "SOLICITACAO_ADM", str(sid), r.get("titulo", ""))
            win.destroy()
            self._atualizar_solicitacoes_adm()
            if self.tree_solicitacoes_adm.exists(str(sid)):
                self.tree_solicitacoes_adm.selection_set(str(sid))
                self._mostrar_solicitacao_adm()
            messagebox.showinfo(
                "Resposta enviada", "A resposta foi registrada e o solicitante foi notificado.")
        ttk.Button(win, text="Enviar resposta", command=enviar).pack(
            anchor="e", padx=12, pady=10)

    def _definir_status_solicitacao(self, status):
        item = self._solicitacao_adm_selecionada()
        if not item:
            return
        sid, r = item
        if not messagebox.askyesno("Confirmar ação", f"Deseja marcar esta solicitação como {status.lower()}?"):
            return
        with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
            conn.execute(
                "UPDATE solicitacoes_adm SET status=?, lida_adm=1 WHERE id=?", (status, sid))
            conn.commit()
        try:
            if r.get("usuario_id"):
                DBManager.criar_notificacao(
                    f"Chamado nº {sid} atualizado pelo ADM",
                    f"O chamado \"{r.get('titulo', '')}\" foi marcado como {status.lower()}.",
                    "STATUS_SOLICITACAO_ADM", usuario_id=int(r["usuario_id"]),
                    recurso="SOLICITACAO_ADM", recurso_id=str(sid)
                )
        except Exception:
            logging.exception(
                "Falha ao notificar solicitante sobre status do chamado %s", sid)
        DBManager.gravar_auditoria(self.state.usuario_ativo or {
        }, "STATUS_SOLICITACAO", "SOLICITACAO_ADM", str(sid), status)
        self._atualizar_solicitacoes_adm()
        if self.tree_solicitacoes_adm.exists(str(sid)):
            self.tree_solicitacoes_adm.selection_set(str(sid))
            self._mostrar_solicitacao_adm()

    def _excluir_solicitacao_adm(self):
        item = self._solicitacao_adm_selecionada()
        if not item:
            return
        sid, r = item
        if not messagebox.askyesno("Confirmar exclusão", f"Excluir a solicitação #{sid} de {r.get('usuario_nome', '')}? Esta ação não pode ser desfeita."):
            return
        with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
            conn.execute("DELETE FROM solicitacoes_adm WHERE id=?", (sid,))
            conn.commit()
        DBManager.gravar_auditoria(self.state.usuario_ativo or {
        }, "EXCLUIR_SOLICITACAO", "SOLICITACAO_ADM", str(sid), r.get("titulo", ""))
        self._atualizar_solicitacoes_adm()
        self.txt_solicitacao_adm.delete("1.0", tk.END)

    def _abrir_anexo_solicitacao(self):
        item = self._solicitacao_adm_selecionada()
        if not item:
            return
        _, r = item
        path = r.get("anexo_path")
        if path and os.path.isfile(path):
            try:
                os.startfile(path)
            except Exception as e:
                messagebox.showerror("Erro", str(e))
        else:
            messagebox.showinfo(
                "Anexo", "Esta solicitação não possui anexo disponível.")

    def _editar_usuario_selecionado(self):
        sel = self.tree_usuarios.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione", "Selecione um usuário para editar.")
            return
        vals = self.tree_usuarios.item(sel[0])["values"]
        uid = int(vals[0])
        with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
            conn.row_factory = sqlite3.Row
            row = conn.execute(
                "SELECT * FROM users WHERE id=?", (uid,)).fetchone()
        if not row:
            return
        win = tk.Toplevel(self.root)
        win.title("Editar dados do usuário")
        win.geometry("520x430")
        win.transient(self.root)
        win.grab_set()
        campos = [("Nome completo", "full_name"), ("E-mail", "email"),
                  ("Funcional", "functional_id"), ("Setor / Departamento", "department")]
        entradas = {}
        for rotulo, chave in campos:
            ttk.Label(win, text=rotulo).pack(anchor="w", padx=14, pady=(8, 0))
            e = ttk.Entry(win)
            e.pack(fill="x", padx=14)
            e.insert(0, row[chave] or "")
            entradas[chave] = e
        ttk.Label(win, text="Perfil").pack(anchor="w", padx=14, pady=(8, 0))
        perfil = ttk.Combobox(
            win, values=["USER", "GERENTE", "ADMIN"], state="readonly")
        perfil.pack(fill="x", padx=14)
        perfil.set(row["role"])

        def salvar():
            d = {k: e.get().strip() for k, e in entradas.items()}
            if not all(d.values()):
                messagebox.showwarning(
                    "Campos obrigatórios", "Preencha todos os dados.", parent=win)
                return
            if not d["email"] or "@" not in d["email"]:
                messagebox.showerror(
                    "E-mail inválido", "Informe um e-mail válido.", parent=win)
                return
            try:
                with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                    conn.execute("UPDATE users SET full_name=?, email=?, functional_id=?, department=?, role=?, updated_at=? WHERE id=?", (
                        d["full_name"], d["email"], d["functional_id"], d["department"], perfil.get(), datetime.now().strftime("%Y-%m-%d %H:%M:%S"), uid))
                    conn.commit()
                DBManager.gravar_auditoria(self.state.usuario_ativo, "ADMIN_EDIT_USER", "USER", str(
                    uid), "Dados cadastrais atualizados pelo ADM")
                win.destroy()
                self._atualizar_tabela_usuarios()
                messagebox.showinfo("Salvo", "Dados do usuário atualizados.")
            except sqlite3.IntegrityError:
                messagebox.showerror(
                    "Duplicidade", "E-mail ou funcional já pertence a outra conta.", parent=win)
        ttk.Button(win, text="Salvar alterações", command=salvar).pack(pady=14)

    def _carregar_metricas_admin(self):
        stats = DBManager.obter_estatisticas_admin()
        txt = (
            f"=== PAINEL DE CONTROLE ADMINISTRATIVO ===\n\n"
            f"• Total de Usuários Cadastrados:  {stats['total_usuarios']}\n"
            f"• Usuários Ativos no Sistema:     {stats['usuarios_ativos']}\n"
            f"• Usuários Inativos / Bloqueados: {stats['usuarios_inativos']}\n"
            f"• Logins Bem-sucedidos:          {stats['logins_sucesso']}\n"
            f"• Tentativas com Falha:           {stats['logins_falha']}\n"
            f"• Total de Eventos de Auditoria:  {stats['total_acoes']}\n"
        )
        if hasattr(self, "lbl_stats_adm"):
            self.lbl_stats_adm.config(text=txt)

    def _criar_painel_status_rede_adm(self, tab):
        """Painel administrativo de monitoramento de conectividade e latência de rede (MOCK_DATA)."""
        tk.Label(tab, text="MONITORAMENTO DE REDE & INTEGRIDADE DE CAMINHOS (MOCK_DATA)",
                 bg=self.COR_CARD, fg=self.COR_NAVY, font=("Segoe UI", 12, "bold")).pack(anchor="w", pady=(0, 6))
        barra = tk.Frame(tab, bg=self.COR_CARD)
        barra.pack(fill="x", pady=(0, 8))
        self.lbl_adm_rede_resumo = tk.Label(
            barra, text="Verificando pontos de rede...", bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"))
        self.lbl_adm_rede_resumo.pack(side="left")
        ttk.Button(barra, text="🔄 Verificar Rede Agora", command=self._adm_verificar_rede_async).pack(side="right")

        self.tree_adm_rede = ttk.Treeview(
            tab, columns=("recurso", "caminho", "modo", "status", "latencia"), show="headings", height=11)
        for col, tit, w in [("recurso", "Recurso", 220), ("caminho", "Caminho", 430),
                            ("modo", "Política", 110), ("status", "Status", 100), ("latencia", "Latência", 90)]:
            self.tree_adm_rede.heading(col, text=tit)
            self.tree_adm_rede.column(col, width=w, minwidth=70)
        self.tree_adm_rede.tag_configure("ok", foreground="#000000", font=("Segoe UI", 9, "bold"))
        self.tree_adm_rede.tag_configure("fail", foreground="#B91C1C", font=("Segoe UI", 9, "bold"))
        self.tree_adm_rede.pack(fill="both", expand=True)
        self._adm_verificar_rede_async()

    def _criar_painel_jarvis_ia_adm(self, tab):
        """Painel J.A.R.V.I.S. IA 100% Offline na barra principal (RBAC rígido no backend)."""
        cargo = JarvisOfflineEngine.normalizar_cargo(self.state.usuario_ativo)
        base = tk.Frame(tab, bg=self.COR_CARD, padx=14, pady=12)
        base.pack(fill="both", expand=True)
        tk.Label(base, text="🤖 J.A.R.V.I.S. IA — MOTOR 100% OFFLINE (RBAC BACKEND)",
                 bg=self.COR_CARD, fg=self.COR_NAVY, font=("Segoe UI", 13, "bold")).pack(anchor="w", pady=(0, 4))
        tk.Label(
            base,
            text=f"Cargo autenticado: {cargo} | Execução 100% local (sem exigir API externa). Ações de escrita/admin são bloqueadas no backend para GERENTE e USER; toda execução grava em audit_logs.",
            bg=self.COR_CARD, fg="#000000", font=("Segoe UI", 9, "bold"), wraplength=1020, justify="left"
        ).pack(anchor="w", pady=(0, 8))

        barra = tk.Frame(base, bg=self.COR_CARD)
        barra.pack(fill="x", pady=(0, 8))
        self.btn_ia_remapear = tk.Button(
            barra, text="🔄 Remapear Redes Agora (MOCK_DATA)", command=self._ia_remapear_async,
            bg=self.COR_NAVY, fg="#FFED00", activebackground=self.COR_CYAN, activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=12, pady=6, cursor="hand2",
            state="normal" if cargo == "CRIADOR" else "disabled")
        self.btn_ia_remapear.pack(side="left", padx=(0, 6))
        ttk.Button(barra, text="❓ Ajuda", command=lambda: self._ia_enviar_comando("ajuda")).pack(side="left", padx=3)
        ttk.Button(barra, text="🌐 Status", command=lambda: self._ia_enviar_comando("status")).pack(side="left", padx=3)
        if cargo in ("CRIADOR", "GERENTE"):
            ttk.Button(barra, text="📊 Pendências", command=lambda: self._ia_enviar_comando("pendencias")).pack(side="left", padx=3)
        ttk.Button(barra, text="📥 Relatório Inaptas", command=lambda: self._ia_enviar_comando("relatorio inaptas")).pack(side="left", padx=3)

        self.txt_jarvis_ia = scrolledtext.ScrolledText(
            base, height=14, wrap=tk.WORD, font=("Consolas", 9),
            bg="#F8FAFC", fg="#000000", insertbackground="#07366A", relief="solid", bd=1)
        self.txt_jarvis_ia.pack(fill="both", expand=True, pady=(0, 8))

        frm_cmd = tk.Frame(base, bg=self.COR_CARD)
        frm_cmd.pack(fill="x")
        self.ia_cmd_var = tk.StringVar()
        ent_cmd = ttk.Entry(frm_cmd, textvariable=self.ia_cmd_var)
        ent_cmd.pack(side="left", fill="x", expand=True, padx=(0, 6))
        ent_cmd.bind("<Return>", lambda _e: self._ia_enviar_comando())
        tk.Button(
            frm_cmd, text="▶ EXECUTAR", command=self._ia_enviar_comando,
            bg=self.COR_NAVY, fg="#FFFFFF", activebackground=self.COR_CYAN, activeforeground="#FFFFFF",
            font=("Segoe UI", 9, "bold"), relief="flat", padx=14, pady=6, cursor="hand2"
        ).pack(side="right")

        self._ia_append_chat(f"🤖 J.A.R.V.I.S. IA pronto (modo 100% offline | Cargo: {cargo}). Digite 'ajuda' para ver seus comandos permitidos.")

    def _ia_append_chat(self, texto: str):
        def _upd():
            try:
                ts = datetime.now().strftime("%H:%M:%S")
                self.txt_jarvis_ia.insert(tk.END, f"[{ts}] {texto}\n\n")
                self.txt_jarvis_ia.see(tk.END)
            except tk.TclError:
                pass
        self.root.after(0, _upd)

    def _ia_remapear_async(self):
        self._ia_append_chat("⏳ Remapeando ./mock_data/fechamento/ e ./mock_data/ (READ-ONLY, depth 2) para cache local...")
        def worker():
            _, resp = JarvisOfflineEngine.remapear_redes(self.state.usuario_ativo)
            self._ia_append_chat(resp)
        threading.Thread(target=worker, daemon=True, name="Worker-JarvisIARemap").start()

    def _ia_enviar_comando(self, cmd_forcado: Optional[str] = None):
        cmd = cmd_forcado if cmd_forcado is not None else self.ia_cmd_var.get().strip()
        if not cmd:
            return
        if cmd_forcado is None:
            self.ia_cmd_var.set("")
        self._ia_append_chat(f"👤 Você: {cmd}")
        self._jarvis_ia_em_execucao = True
        if self.hud_robo is not None:
            self.hud_robo.registrar_atividade("jarvis_ia", f"🤖 Processando comando offline: {cmd}")
        def worker():
            try:
                _, resp = JarvisOfflineEngine.executar_comando(self.state.usuario_ativo, cmd)
                self._ia_append_chat(resp)
            finally:
                self._jarvis_ia_em_execucao = False
        threading.Thread(target=worker, daemon=True, name="Worker-JarvisIACmd").start()

    def _adm_verificar_rede_async(self):
        alvos = [
            ("Unidade MOCK_FECH: (Fechamento Mensal)", r"./mock_data/fechamento", "READ-ONLY"),
            ("Unidade MOCK: (FinanceiroDemo\\financeiro)", r"./mock_data", "READ-ONLY"),
            ("Repasse Repasse Demo", AppConfig.PASTA_REPASSE_SEPI_PADRAO, "READ-ONLY"),
            ("Planilha Repasse Anual", AppConfig.PLANILHA_REPASSE_ANUAL_PADRAO, "READ-ONLY"),
            ("Pasta do Aplicativo", AppConfig.RAIZ_ESCRITA_PERMITIDA, "LEITURA/ESCRITA"),
            ("Planilha Mestre sample_cnpj_polos", AppConfig.PLANILHA_PADRAO, "APP"),
            ("Planilha Restituições", AppConfig.PLANILHA_RESTITUICOES_PADRAO, "READ-ONLY"),
            ("Planilha Lyceum RA x Polo", AppConfig.PLANILHA_LYCEUM_PADRAO, "READ-ONLY"),
            ("Banco SQLite Oficial", DBManager._db_path or os.path.join(AppConfig.PASTA_DADOS_GERAIS_PADRAO, "historico_processamento_central.db"), "APP"),
        ]

        def worker():
            linhas = []
            ok_cnt = 0
            for nome, caminho, modo in alvos:
                t0 = time.perf_counter()
                existe = os.path.exists(caminho)
                ms = f"{(time.perf_counter() - t0) * 1000:.0f} ms"
                if existe:
                    ok_cnt += 1
                linhas.append((nome, caminho, modo, "ONLINE" if existe else "OFFLINE", ms, "ok" if existe else "fail"))

            def render():
                if not hasattr(self, "tree_adm_rede"):
                    return
                for item in self.tree_adm_rede.get_children():
                    self.tree_adm_rede.delete(item)
                for nome, caminho, modo, st, ms, tag in linhas:
                    self.tree_adm_rede.insert("", "end", values=(nome, caminho, modo, st, ms), tags=(tag,))
                agora = datetime.now().strftime("%H:%M:%S")
                self.lbl_adm_rede_resumo.config(
                    text=f"Última verificação: {agora} | {ok_cnt}/{len(linhas)} recursos ONLINE",
                    fg="#000000" if ok_cnt == len(linhas) else "#92400E",
                )
            self.root.after(0, render)

        threading.Thread(target=worker, daemon=True, name="Worker-AdmRede").start()

    def _limpar_filtros_usuarios(self):
        if hasattr(self, "entry_filtro_user"):
            self.entry_filtro_user.delete(0, tk.END)
        if hasattr(self, "cb_filtro_perfil_user"):
            self.cb_filtro_perfil_user.set("Todos")
        if hasattr(self, "cb_filtro_status_user"):
            self.cb_filtro_status_user.set("Todos")
        self._atualizar_tabela_usuarios()

    def _limpar_filtros_auditoria(self):
        for attr in ("entry_filtro_acao", "entry_filtro_usuario_aud", "entry_filtro_recurso_aud"):
            w = getattr(self, attr, None)
            if w:
                w.delete(0, tk.END)
        self._atualizar_tabela_auditoria()

    def _atualizar_tabela_usuarios(self):
        for item in self.tree_usuarios.get_children():
            self.tree_usuarios.delete(item)
        termo = getattr(self, "entry_filtro_user", None)
        termo_txt = termo.get().strip().lower() if termo else ""
        perfil_f = getattr(self, "cb_filtro_perfil_user", None)
        perfil_txt = perfil_f.get().strip().upper() if perfil_f else "TODOS"
        status_f = getattr(self, "cb_filtro_status_user", None)
        status_txt = status_f.get().strip().upper() if status_f else "TODOS"

        with DBManager._lock:
            with sqlite3.connect(DBManager._db_path) as conn:
                cur = conn.execute(
                    "SELECT id, full_name, email, functional_id, department, role, status, last_login_at FROM users ORDER BY id DESC")
                for r in cur.fetchall():
                    if termo_txt and termo_txt not in f"{r[1]} {r[2]} {r[3]} {r[4]}".lower():
                        continue
                    if perfil_txt not in ("", "TODOS") and str(r[5]).upper() != perfil_txt:
                        continue
                    if status_txt not in ("", "TODOS") and str(r[6]).upper() != status_txt:
                        continue
                    self.tree_usuarios.insert("", "end", values=(
                        r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7] or "Nunca"))

    def _atualizar_tabela_auditoria(self):
        for item in self.tree_auditoria.get_children():
            self.tree_auditoria.delete(item)
        acao = getattr(self, "entry_filtro_acao", None)
        acao_txt = acao.get().strip().upper() if acao else ""
        u_aud = getattr(self, "entry_filtro_usuario_aud", None)
        u_aud_txt = u_aud.get().strip() if u_aud else ""
        rec_aud = getattr(self, "entry_filtro_recurso_aud", None)
        rec_aud_txt = rec_aud.get().strip() if rec_aud else ""

        with DBManager._lock:
            with sqlite3.connect(DBManager._db_path) as conn:
                query = "SELECT id, created_at, functional_id, user_name, department, action, resource, description FROM audit_logs WHERE 1=1"
                params = []
                if acao_txt:
                    query += " AND action LIKE ?"
                    params.append(f"%{acao_txt}%")
                if u_aud_txt:
                    query += " AND (functional_id LIKE ? OR user_name LIKE ?)"
                    params.extend([f"%{u_aud_txt}%", f"%{u_aud_txt}%"])
                if rec_aud_txt:
                    query += " AND (resource LIKE ? OR description LIKE ?)"
                    params.extend([f"%{rec_aud_txt}%", f"%{rec_aud_txt}%"])
                query += " ORDER BY id DESC LIMIT 200"

                cur = conn.execute(query, params)
                for r in cur.fetchall():
                    self.tree_auditoria.insert("", "end", values=r)

    def _acao_alterar_status_user(self, novo_status: str):
        sel = self.tree_usuarios.selection()
        if not sel:
            messagebox.showinfo("Aviso", "Selecione um usuário na tabela.")
            return
        u_id = self.tree_usuarios.item(sel[0])["values"][0]
        DBManager.alterar_status_usuario(
            int(u_id), novo_status, self.state.usuario_ativo)
        self._atualizar_tabela_usuarios()
        self._carregar_metricas_admin()
        messagebox.showinfo("Sucesso", f"Status alterado para {novo_status}!")

    def _acao_alterar_perfil_user(self, novo_perfil: str):
        sel = self.tree_usuarios.selection()
        if not sel:
            messagebox.showinfo("Aviso", "Selecione um usuário na tabela.")
            return
        u_id = self.tree_usuarios.item(sel[0])["values"][0]
        DBManager.alterar_perfil_usuario(
            int(u_id), novo_perfil, self.state.usuario_ativo)
        self._atualizar_tabela_usuarios()
        messagebox.showinfo("Sucesso", f"Perfil alterado para {novo_perfil}!")

    def _abrir_permissoes_abas(self):
        sel = self.tree_usuarios.selection()
        if not sel:
            messagebox.showinfo(
                "Selecione um usuário", "Selecione um usuário na tabela antes de configurar as abas.")
            return
        vals = self.tree_usuarios.item(sel[0])["values"]
        user_id, nome, perfil = int(vals[0]), str(
            vals[1]), str(vals[5]).upper()
        if perfil in ("ADMIN", "CRIADOR", "CREATOR"):
            messagebox.showinfo(
                "Criador", "O Criador mantém acesso total às abas.")
            return
        chaves = {
            "hub_financeiro": "Hub Financeiro", "repasse_anual": "Repasse Anual",
            "jarvis_ia": "JARVIS IA",
            "extrator": "Extrator de Notas", "cnpj": "Consulta CNPJ / Polo",
            "atualizador": "Atualizador CNPJ", "lyceum": "Lyceum (RA x Polo)",
            "restituicoes": "Consulta Restituições",
            "protheus_restituicoes": "Restituição Alunos",
            "documentos": "Documentos para Assinatura",
            "agenda": "Agenda & Avisos de Ausência", "configuracoes": "Configurações & Ambiente",
            "cartao": "Tratamento Baixa Cartão", "pix": "Conciliação PIX"
        }
        atuais = DBManager.obter_permissoes_abas(user_id)
        win = tk.Toplevel(self.root)
        win.title("Permissões de abas — " + nome)
        win.transient(self.root)
        frame = ttk.Frame(win, padding=12)
        frame.pack(fill="both", expand=True)
        ttk.Label(frame, text=f"Selecione as abas liberadas para {nome}:").pack(
            anchor="w", pady=(0, 8))
        vars_perm = {}
        for chave, titulo in chaves.items():
            vars_perm[chave] = tk.BooleanVar(value=atuais.get(
                chave, chave in ("documentos", "agenda")))
            ttk.Checkbutton(frame, text=titulo, variable=vars_perm[chave]).pack(
                anchor="w", pady=2)
        ttk.Label(frame, text="Abas marcadas serão liberadas; abas desmarcadas serão bloqueadas no próximo login do usuário.",
                  foreground="#555").pack(anchor="w", pady=8)

        def salvar():
            DBManager.salvar_permissoes_abas(user_id, {k: v.get(
            ) for k, v in vars_perm.items()}, self.state.usuario_ativo or {})
            messagebox.showinfo(
                "Permissões salvas", "Permissões salvas. No próximo login, o usuário verá somente as abas liberadas; abas desmarcadas ficarão bloqueadas.", parent=win)
            win.destroy()
        ttk.Button(frame, text="Salvar permissões",
                   command=salvar).pack(anchor="e", pady=(6, 0))

    def _permissoes_efetivas(self):
        """Retorna as permissões salvas para este usuário; sem configuração usa o padrão do setor."""
        user = self.state.usuario_ativo or {}
        perfil = self._doc_perfil()
        chaves_validas = {"hub_financeiro", "repasse_anual", "jarvis_ia", "extrator", "cnpj", "atualizador",
                          "lyceum", "restituicoes", "protheus_restituicoes", "documentos", "agenda", "configuracoes", "cartao", "pix"}
        if perfil == "CRIADOR":
            return {k: True for k in chaves_validas}
        uid = user.get("id")
        salvas = DBManager.obter_permissoes_abas(int(uid)) if uid else {}
        # Uma configuração salva é a fonte de verdade: marcar libera e desmarcar revoga.
        if salvas:
            return {k: bool(salvas.get(k, False)) for k in chaves_validas}
        setor = self._setor_usuario()
        padrao = {k: False for k in chaves_validas}
        padrao.update(
            {"jarvis_ia": True, "documentos": True, "agenda": True, "configuracoes": True})
        if perfil == "GERENTE":
            padrao.update({"hub_financeiro": True, "repasse_anual": True, "protheus_restituicoes": True})
            return padrao
        if "repasse" in setor or "financeiro" in setor:
            padrao.update({"hub_financeiro": True, "repasse_anual": True, "extrator": True,
                           "cnpj": True, "atualizador": True, "cartao": True, "pix": True})
        elif "restitui" in setor or "aluno" in setor:
            padrao.update(
                {"lyceum": True, "restituicoes": True, "cartao": True})
        return padrao

    def _aplicar_permissoes_abas(self):
        """Aplica as permissões salvas; revoga abas desmarcadas e mantém ADM exclusivo do Criador."""
        perfil = self._doc_perfil()
        if perfil == "CRIADOR":
            return  # ADM/Criador mantém acesso total.
        permitidas = {
            k for k, habilitada in self._permissoes_efetivas().items() if habilitada}
        mapeamento = [
            ("hub_financeiro", "Hub Financeiro"), ("repasse_anual", "Repasse Anual"),
            ("jarvis_ia", "JARVIS IA"),
            ("extrator", "Extrator de Notas"), ("cnpj", "Consulta CNPJ / Polo"),
            ("atualizador", "Atualizador CNPJ"), ("lyceum", "Lyceum (RA x Polo)"),
            ("restituicoes", "Consulta Restituições"),
            ("protheus_restituicoes", "Restituição Alunos"),
            ("documentos",
                                                        "Documentos para Assinatura"),
            ("agenda", "Agenda & Avisos"), ("configuracoes",
                                            "Configurações & Ambiente"),
            ("cartao", "Tratamento Baixa Cartão"), ("pix", "Conciliação PIX")]
        for chave, fragmento in mapeamento:
            if chave in permitidas:
                continue
            for tab_id in self.notebook.tabs():
                if fragmento.lower() in self.notebook.tab(tab_id, "text").lower():
                    self.notebook.forget(tab_id)
                    break

    def _acao_admin_redefinir_senha(self):
        sel = self.tree_usuarios.selection()
        if not sel:
            messagebox.showinfo("Aviso", "Selecione um usuário na tabela.")
            return
        u_id = int(self.tree_usuarios.item(sel[0])["values"][0])
        u_nome = self.tree_usuarios.item(sel[0])["values"][1]

        dialog_pw = tk.Toplevel(self.root)
        dialog_pw.title("Redefinir Senha do Usuário")
        dialog_pw.geometry("400x200")
        dialog_pw.configure(bg=self.COR_CARD, padx=20, pady=20)
        dialog_pw.grab_set()

        tk.Label(dialog_pw, text=f"Redefinir Senha: {u_nome}", font=(
            "Segoe UI", 10, "bold"), bg=self.COR_CARD, fg=self.COR_NAVY).pack(anchor="w")
        tk.Label(dialog_pw, text="Digite a nova senha provisória:", font=(
            "Segoe UI", 8), bg=self.COR_CARD, fg=self.COR_TEXTO).pack(anchor="w", pady=(10, 2))
        e_pw = ttk.Entry(dialog_pw, show="•")
        e_pw.pack(fill="x", pady=(0, 15))

        def salvar():
            nova_s = e_pw.get()
            ok, msg = DBManager.redefinir_senha_usuario(
                u_id, nova_s, self.state.usuario_ativo)
            if ok:
                messagebox.showinfo("Sucesso", "Senha redefinida com sucesso!")
                dialog_pw.destroy()
            else:
                messagebox.showerror("Erro", msg)

        tk.Button(dialog_pw, text="CONFIRMAR REDEFINIÇÃO", font=("Segoe UI", 9, "bold"),
                  bg=self.COR_NAVY, fg=self.COR_GOLD, relief="flat", command=salvar).pack(fill="x")

    def _exportar_auditoria(self, formato: str):
        caminho_salvar = filedialog.asksaveasfilename(
            title=f"Exportar Auditoria ({formato.upper()})",
            defaultextension=f".{formato}",
            filetypes=[(f"Arquivo {formato.upper()}", f"*.{formato}")]
        )
        if not caminho_salvar:
            return

        with DBManager._lock:
            with sqlite3.connect(DBManager._db_path) as conn:
                df_aud = pd.read_sql_query(
                    "SELECT id, created_at, functional_id, user_name, department, action, resource, resource_id, description, ip_address FROM audit_logs ORDER BY id DESC", conn)

        if formato == "csv":
            df_aud.to_csv(caminho_salvar, index=False, encoding="utf-8-sig")
        elif formato == "json":
            df_aud.to_json(caminho_salvar, orient="records",
                           indent=4, force_ascii=False)

        DBManager.gravar_auditoria(self.state.usuario_ativo, "ADMIN_EXPORT", "AUDIT_LOGS", caminho_salvar,
                                   f"Exportação em formato {formato.upper()} realizada com {len(df_aud)} registros.")
        messagebox.showinfo(
            "Exportação Concluída", f"Arquivo exportado com sucesso em:\n{caminho_salvar}")

    def _ao_mudar_aba(self, event):
        # Parada segura de varreduras de leitura caso o operador saia da aba
        self._repasse_stop_event.set()
        self._hub_stop_event.set()
        tab_sel = self.notebook.select()
        self.aba_atual = self.notebook.index(tab_sel)
        self._destacar_botao_sidebar(tab_sel)
        aba_txt = self.notebook.tab(tab_sel, "text").lower()
        if "consulta cnpj" in aba_txt:
            self._recarregar_base_polos(silencioso=True)
        elif "restitui" in aba_txt:
            self._recarregar_base_restituicoes(silencioso=True)
        elif "configura" in aba_txt:
            self._avaliar_diagnostico_ambiente()
        elif "telemetria" in aba_txt and hasattr(self, "_telemetria_atualizar_feed"):
            self._telemetria_atualizar_feed()
        self.atualizar_dashboard()

    def atualizar_dashboard(self, aba_forcada=None):
        if threading.current_thread() is not threading.main_thread():
            try:
                self.root.after(0, self.atualizar_dashboard, aba_forcada)
            except tk.TclError:
                pass
            return
        # Os painéis superiores seguem a aba selecionada; nenhuma rotina de negócio é alterada.
        try:
            aba_texto = (str(aba_forcada) if aba_forcada else
                         self.notebook.tab(self.notebook.select(), "text")).strip().lower()
        except Exception:
            aba_texto = ""

        if "radar de anomalias" in aba_texto:
            rm = getattr(self, "_radar_metricas", {})
            titulos = ["⚠️ ITENS WARNING", "🚨 ALERTAS ALTOS", "💰 PROTHEUS SALVOS",
                       "📋 PEND. FLUXOS", "🌐 REDE MOCK_DATA", "🕒 ÚLTIMA VARREDURA"]
            valores = [
                str(rm.get("quarentena", 0)),
                str(rm.get("alertas", 0)),
                str(rm.get("protheus_salvos", 0)),
                str(rm.get("pend_fluxos", 0)),
                str(rm.get("rede", "—")),
                str(rm.get("atualizado", "—")),
            ]
        elif "telemetria" in aba_texto:
            _, cnt = self.hud_robo.obter_eventos_sessao() if self.hud_robo else ([], {"total": 0, "ok": 0, "warn": 0, "err": 0})
            ativos = len(self.hud_robo.detectar_robos_ativos()) if self.hud_robo else 0
            titulos = ["📡 EVENTOS SESSÃO", "✅ SUCESSOS", "⚠️ ALERTAS",
                       "❌ ERROS", "⚡ ROBÔS ATIVOS", "🛡️ MODO"]
            valores = [
                str(cnt.get("total", 0)), str(cnt.get("ok", 0)),
                str(cnt.get("warn", 0)), str(cnt.get("err", 0)),
                str(ativos), "DELTA / RBAC",
            ]
        elif "repasse anual" in aba_texto:
            titulos = ["📊 REGISTROS LIDOS", "🔎 FILTRADOS", "⚠️ ALERTAS (ZERADOS/NF)",
                       "💰 VALOR FILTRADO", "📅 COMPETÊNCIAS", "🛡️ MODO"]
            valores = [
                str(self._repasse_metricas.get("total", 0)),
                str(self._repasse_metricas.get("filtrados", 0)),
                str(self._repasse_metricas.get("alertas", 0)),
                str(self._repasse_metricas.get("valor_total", "R$ 0,00")),
                str(self._repasse_metricas.get("meses", 0)),
                "READ-ONLY",
            ]
        elif "hub financeiro" in aba_texto:
            titulos = ["📁 PASTAS NO HUB", "🟢 ONLINE (MOCK_DATA)", "📄 PLANILHAS LOTE",
                       "🔎 REGISTROS LOTE", "📥 EXPORTAÇÕES", "🛡️ ORIGEM"]
            valores = [
                str(self._hub_metricas.get("pastas", 0)),
                str(self._hub_metricas.get("online", 0)),
                str(self._hub_metricas.get("lote_arquivos", 0)),
                str(self._hub_metricas.get("lote_linhas", 0)),
                str(self._hub_metricas.get("exportacoes", 0)),
                "READ-ONLY",
            ]
        elif "jarvis ia" in aba_texto:
            cargo_ia = JarvisOfflineEngine.normalizar_cargo(self.state.usuario_ativo)
            cache_ia = JarvisOfflineEngine.carregar_cache_redes() or {}
            titulos = ["🤖 MOTOR IA", "🛡️ CARGO RBAC", "🗂️ ITENS CACHE",
                       "🔒 ESCRITA/ADM", "📜 AUDITORIA", "🌐 REDE MOCK_DATA"]
            valores = [
                "100% OFFLINE",
                cargo_ia,
                str(len(cache_ia.get("itens", []))),
                "LIBERADA" if cargo_ia == "CRIADOR" else "BLOQUEADA",
                "GRAVANDO",
                "READ-ONLY",
            ]
        elif "agenda" in aba_texto and ("ausência" in aba_texto or "ausencia" in aba_texto):
            user = self.state.usuario_ativo or {}
            gestor = self._doc_perfil() in ("CRIADOR", "GERENTE")
            try:
                registros = DBManager.listar_avisos_agenda(
                    user, somente_proprios=not gestor)
                hoje = datetime.now().date()
                total = len(registros)
                pendentes = sum(1 for r in registros if str(
                    r.get("status", "PENDENTE")).upper() in ("PENDENTE", "ABERTO", "ABERTA"))
                aprovados = sum(1 for r in registros if str(
                    r.get("status", "")).upper() in ("APROVADO", "APROVADA", "APROVADOS"))
                recusados = sum(1 for r in registros if str(r.get("status", "")).upper() in (
                    "NEGADO", "NEGADA", "RECUSADO", "RECUSADA", "REJEITADO", "REJEITADA"))
                futuros = []
                for r in registros:
                    try:
                        data_evento = datetime.strptime(
                            str(r.get("data_evento", ""))[:10], "%Y-%m-%d").date()
                        if data_evento >= hoje:
                            futuros.append(
                                (data_evento, str(r.get("hora_evento", ""))))
                    except ValueError:
                        pass
                proxima = "—"
                if futuros:
                    data_prox, hora_prox = min(futuros)
                    proxima = data_prox.strftime(
                        "%d/%m/%Y") + (f" {hora_prox}" if hora_prox else "")
                titulos = ["TOTAL DE AVISOS", "PENDENTES", "APROVADOS",
                           "RECUSADOS", "PRÓXIMA AUSÊNCIA", "STATUS"]
                valores = [str(total), str(pendentes), str(
                    aprovados), str(recusados), proxima, "ATIVO"]
            except Exception:
                titulos = ["TOTAL DE AVISOS", "PENDENTES", "APROVADOS",
                           "RECUSADOS", "PRÓXIMA AUSÊNCIA", "STATUS"]
                valores = ["—", "—", "—", "—", "—", "INDISPONÍVEL"]
        elif "documentos para assinatura" in aba_texto:
            titulos = ["DOCUMENTOS PARA ASSINATURA", "PENDENTES",
                       "APROVADOS", "DEVOLVIDOS", "ASSINADOS", "STATUS"]
            try:
                with DBManager._lock, sqlite3.connect(DBManager._db_path) as conn:
                    rows = conn.execute(
                        "SELECT UPPER(COALESCE(status,'PENDENTE')), COUNT(*) FROM documentos_assinatura GROUP BY UPPER(COALESCE(status,'PENDENTE'))").fetchall()
                cont = {str(k): int(v) for k, v in rows}
                valores = [str(sum(cont.values())), str(cont.get("PENDENTE", 0)), str(cont.get(
                    "APROVADO", 0)), str(cont.get("DEVOLVIDO", 0)), str(cont.get("ASSINADO", 0)), "ATIVO"]
            except Exception:
                valores = ["—", "—", "—", "—", "—", "INDISPONÍVEL"]
        elif "extrator de notas" in aba_texto:
            titulos = ["📬 E-MAILS NA FILA", "📄 PROCESSADAS", "⏳ AGUARDANDO FILA",
                       "🚀 ENVIADOS À IMPRESSORA", "🖨️ IMPRESSOS (SPOOLER)", "❌ ERROS / ALERTAS"]
            valores = [
                str(self.state.contadores_notas["emails_fila"]),
                str(self.state.contadores_notas["processadas"]),
                str(self.state.contadores_notas["aguardando_fila"]),
                str(self.state.contadores_notas["enviados"]),
                str(self.state.contadores_notas["impressos"]),
                str(self.state.contadores_notas["erros"])
            ]
        elif "consulta cnpj" in aba_texto:
            titulos = ["🏢 TOTAL DE POLOS", "🔎 LOCALIZADOS", "✨ OPTANTES SIMPLES",
                       "🏛️ ASSOCIAÇÕES", "🟢 ATIVOS NA RECEITA", "⚠️ INAPTA / BAIXADA"]
            valores = [
                str(self.state.contadores_consulta_cnpj["total"]),
                str(self.state.contadores_consulta_cnpj["localizados"]),
                str(self.state.contadores_consulta_cnpj["optantes"]),
                str(self.state.contadores_consulta_cnpj["associacoes"]),
                str(self.state.contadores_consulta_cnpj["ativos"]),
                str(self.state.contadores_consulta_cnpj["inaptos_baixados"])
            ]
        elif "atualizador cnpj" in aba_texto:
            titulos = ["🏢 TOTAL DE CNPJs", "✅ JÁ ATUALIZADOS", "⏳ PENDENTES",
                       "⚠️ INAPTA / BAIXADA", "⚙️ PADRÃO FORNECEDOR", "🏛️ ASSOCIAÇÕES"]
            valores = [
                str(self.state.contadores_cnpj["total"]),
                str(self.state.contadores_cnpj["atualizados"]),
                str(self.state.contadores_cnpj["pendentes"]),
                str(self.state.contadores_cnpj["alertas"]),
                "6 DÍGITOS",
                "ENQUADRADAS"
            ]
        elif "lyceum" in aba_texto:
            titulos = ["📋 TOTAL DE RAs", "🔎 CONSULTADOS",
                       "✅ POLOS SALVOS", "⏳ RESTANTES", "⚠️ SEM POLO", "❌ ERROS"]
            valores = [
                str(self.state.contadores_lyceum["total"]),
                str(self.state.contadores_lyceum["consultados"]),
                str(self.state.contadores_lyceum["processados"]),
                str(self.state.contadores_lyceum["restantes"]),
                str(self.state.contadores_lyceum["sem_polo"]),
                str(self.state.contadores_lyceum["erros"])
            ]
        elif "restitui" in aba_texto:
            titulos = ["📋 TOTAL REGISTROS", "🔎 LOCALIZADOS",
                       "💰 VALOR TOTAL (R$)", "⏳ PENDENTES", "✅ PAGOS / CONCLUÍDOS", "⚠️ SEM BORDERÔ"]
            valores = [
                str(self.state.contadores_restituicoes["total"]),
                str(self.state.contadores_restituicoes["localizados"]),
                str(self.state.contadores_restituicoes["valor_total"]),
                str(self.state.contadores_restituicoes["pendentes"]),
                str(self.state.contadores_restituicoes["pagos"]),
                str(self.state.contadores_restituicoes["sem_bordero"])
            ]
        elif "configura" in aba_texto:
            titulos = ["👁️ TESSERACT OCR", "⚡ SUMATRA PDF", "📊 PLANILHA POLOS",
                       "🎓 PLAN. LYCEUM", "💰 PLAN. RESTITUIÇÃO", "🖨️ STATUS GERAL"]
            valores = [
                str(self.state.contadores_config["tesseract"]),
                str(self.state.contadores_config["sumatra"]),
                str(self.state.contadores_config["planilha_polos"]),
                str(self.state.contadores_config["planilha_lyceum"]),
                str(self.state.contadores_config["planilha_restituicoes"]),
                str(self.state.contadores_config["status_geral"])
            ]
        else:
            titulos = ["🛡️ SEGURANÇA", "👤 USUÁRIOS", "🔒 ACESSOS",
                       "📜 AUDITORIA", "⚙️ SISTEMA", "⏱️ UPTIME"]
            valores = ["ATIVA", "MONITORADOS",
                       "RESTRITO", "GRAVANDO", "OK", "ONLINE"]

        for i in range(6):
            card_topo = getattr(self, f"card_topo_{i}")
            card_val = getattr(self, f"card_val_{i}")
            card_topo.config(text=titulos[i])
            card_val.config(text=valores[i])
            accent = getattr(self, f"card_accent_{i}", None)
            if accent is not None:
                t_up = titulos[i].upper()
                v_up = str(valores[i]).upper()
                if any(k in t_up for k in ("ERRO", "ALERTA", "INAPTA", "RECUSAD", "DEVOLVID", "WARNING")) and v_up not in ("0", "—", "OK"):
                    cor_a = "#EF4444"
                elif any(k in v_up for k in ("OK", "ATIVO", "ONLINE", "100% PRONTO", "LIBERADA", "INSTALADO")):
                    cor_a = "#10B981"
                elif any(k in v_up for k in ("ATENÇÃO", "AUSENTE", "BLOQUEADA", "INDISPON")):
                    cor_a = "#F59E0B"
                elif i == 0:
                    cor_a = "#00C8E8"
                elif i == 3:
                    cor_a = "#FFED00"
                else:
                    cor_a = self.COR_CYAN if i % 2 == 0 else self.COR_NAVY
                try:
                    accent.config(bg=cor_a)
                except tk.TclError:
                    pass

    def _recarregar_base_polos(self, silencioso: bool = False):
        p_polos = self.entry_planilha_consulta_polo.get().strip()
        if not os.path.isfile(p_polos):
            if not silencioso:
                messagebox.showerror(
                    "Erro", f"Planilha de Polos não encontrada em:\n{p_polos}")
            return

        ok = PlanilhaManager.recarregar_se_necessario(
            p_polos, lambda m: self.escrever_log_canal("consulta_cnpj", m) if not silencioso else None)
        if ok and PlanilhaManager._cache_df_polos is not None:
            df = PlanilhaManager._cache_df_polos
            total = len(df)
            self.state.contadores_consulta_cnpj["total"] = total
            self.state.contadores_consulta_cnpj["localizados"] = total

            col_smp = df["__COL_SIMPLES__"].iloc[0]
            col_sit = df["__COL_SITUACAO__"].iloc[0]

            smp_series = df[col_smp].astype(str)
            sit_series = df[col_sit].astype(str).str.upper().str.strip()

            self.state.contadores_consulta_cnpj["optantes"] = smp_series.str.contains(
                "Optante", case=False).sum()
            self.state.contadores_consulta_cnpj["associacoes"] = smp_series.str.contains(
                "Associa", case=False).sum()
            self.state.contadores_consulta_cnpj["ativos"] = (
                sit_series == "ATIVA").sum()
            self.state.contadores_consulta_cnpj["inaptos_baixados"] = sit_series.isin(
                ["INAPTA", "BAIXADA", "SUSPENSA", "NULA"]).sum()
            self.atualizar_dashboard()

    def _executar_busca_polo(self):
        tipo = self.cb_tipo_busca_polo.get().lower()
        termo = self.entry_termo_polo.get().strip()

        if not termo:
            messagebox.showinfo(
                "Aviso", "Digite o termo desejado para pesquisar (CNPJ, Polo, Contrato, Fornecedor ou Cidade).")
            return

        p_polos = self.entry_planilha_consulta_polo.get().strip()
        PlanilhaManager.recarregar_se_necessario(
            p_polos, lambda m: self.escrever_log_canal("consulta_cnpj", m))

        sub_df = PlanilhaManager.pesquisar_polos_geral(tipo, termo)
        resultado_txt = PlanilhaManager.formatar_resultado_consulta_polo(
            sub_df, f"BUSCA POR {tipo.upper()}: '{termo}'")

        self.state.contadores_consulta_cnpj["localizados"] = len(sub_df)
        self.atualizar_dashboard()
        self.escrever_log_canal("consulta_cnpj", f"\n{resultado_txt}\n")
        DBManager.gravar_auditoria(self.state.usuario_ativo, "SEARCH",
                                   "POLOS", termo, f"Consulta de polo realizada por {tipo}.")

    def _executar_filtro_rapido_polo(self, filtro_tipo: str):
        p_polos = self.entry_planilha_consulta_polo.get().strip()
        PlanilhaManager.recarregar_se_necessario(
            p_polos, lambda m: self.escrever_log_canal("consulta_cnpj", m))

        sub_df = PlanilhaManager.pesquisar_polos_geral(filtro_tipo, "")
        titulos_map = {
            "somente_ativos": "POLOS COM SITUAÇÃO CADASTRAL ATIVA",
            "inaptas_baixadas": "POLOS COM RESTRIÇÃO CADASTRAL (INAPTA / BAIXADA)",
            "associacoes": "POLOS ENQUADRADOS COMO ASSOCIAÇÃO",
            "optantes_simples": "POLOS OPTANTES DO SIMPLES NACIONAL"
        }
        resultado_txt = PlanilhaManager.formatar_resultado_consulta_polo(
            sub_df, titulos_map.get(filtro_tipo, "FILTRO DE POLOS"))

        self.state.contadores_consulta_cnpj["localizados"] = len(sub_df)
        self.atualizar_dashboard()
        self.escrever_log_canal("consulta_cnpj", f"\n{resultado_txt}\n")

    def _recarregar_base_restituicoes(self, silencioso: bool = False):
        p_rest = self.entry_planilha_restituicoes.get().strip()
        if not os.path.isfile(p_rest):
            if not silencioso:
                messagebox.showerror(
                    "Erro", f"Planilha de Restituições não encontrada em:\n{p_rest}")
            return

        ok = RestituicoesManager.carregar_base_restituicoes(
            p_rest, lambda m: self.escrever_log_canal("restituicoes", m) if not silencioso else None)
        if ok and RestituicoesManager._cache_df is not None:
            df = RestituicoesManager._cache_df
            total = len(df)
            self.state.contadores_restituicoes["total"] = total
            self.state.contadores_restituicoes["localizados"] = total

            soma = 0.0
            col_v = RestituicoesManager._colunas.get("valor")
            if col_v:
                for v in df[col_v]:
                    if pd.isna(v):
                        continue
                    if isinstance(v, (int, float)) and not isinstance(v, bool):
                        soma += float(v)
                    else:
                        try:
                            soma += float(str(v).replace("R$", "").replace(".",
                                          "").replace(",", ".").strip())
                        except Exception:
                            pass
            self.state.contadores_restituicoes["valor_total"] = RestituicoesManager.formatar_moeda(
                soma)

            col_b = RestituicoesManager._colunas.get("bordero")
            if col_b:
                tb = df[col_b].fillna("").astype(str).str.strip().str.upper()
                sem_b = ((tb == "") | (tb == "0") | (
                    tb == "0.0") | (tb == "NAN")).sum()
                self.state.contadores_restituicoes["sem_bordero"] = sem_b

            col_s = RestituicoesManager._colunas.get("status")
            if col_s:
                ts = df[col_s].fillna("").astype(str).str.strip().str.upper()
                self.state.contadores_restituicoes["pagos"] = ts.str.contains(
                    "PAGO|CONCLU|LIQUID", case=False).sum()
                self.state.contadores_restituicoes["pendentes"] = total - \
                    self.state.contadores_restituicoes["pagos"]

            self.atualizar_dashboard()

    def _executar_busca_restituicao(self):
        tipo = self.cb_tipo_busca_rest.get().lower()
        termo = self.entry_termo_rest.get().strip()

        if not termo:
            messagebox.showinfo(
                "Aviso", "Digite o termo desejado para pesquisar (RA, Nome ou Borderô).")
            return

        p_rest = self.entry_planilha_restituicoes.get().strip()
        RestituicoesManager.carregar_base_restituicoes(
            p_rest, lambda m: self.escrever_log_canal("restituicoes", m))

        sub_df, soma = RestituicoesManager.executar_pesquisa(tipo, termo)
        resultado_txt = RestituicoesManager.formatar_resultado_texto(
            sub_df, f"BUSCA POR {tipo.upper()}: '{termo}'")

        self.state.contadores_restituicoes["localizados"] = len(sub_df)
        self.state.contadores_restituicoes["valor_total"] = RestituicoesManager.formatar_moeda(
            soma)
        self.atualizar_dashboard()
        self.escrever_log_canal("restituicoes", f"\n{resultado_txt}\n")
        DBManager.gravar_auditoria(self.state.usuario_ativo, "SEARCH",
                                   "RESTITUICOES", termo, f"Consulta de restituição por {tipo}.")

    def _executar_filtro_rapido_rest(self, filtro_tipo: str):
        p_rest = self.entry_planilha_restituicoes.get().strip()
        RestituicoesManager.carregar_base_restituicoes(
            p_rest, lambda m: self.escrever_log_canal("restituicoes", m))

        sub_df, soma = RestituicoesManager.executar_pesquisa(filtro_tipo, "")
        titulo = "RESTITUIÇÕES SEM BORDERÔ (PENDENTES)" if filtro_tipo == "sem_bordero" else "RESTITUIÇÕES COM BORDERÔ GERADO"
        resultado_txt = RestituicoesManager.formatar_resultado_texto(
            sub_df, titulo)

        self.state.contadores_restituicoes["localizados"] = len(sub_df)
        self.state.contadores_restituicoes["valor_total"] = RestituicoesManager.formatar_moeda(
            soma)
        self.atualizar_dashboard()
        self.escrever_log_canal("restituicoes", f"\n{resultado_txt}\n")

    def _procurar_planilha_restituicoes(self):
        arq = filedialog.askopenfilename(
            title="Selecione a Planilha de Restituições 2026", filetypes=[("Excel", "*.xlsx *.xls")])
        if arq:
            self.entry_planilha_restituicoes.delete(0, tk.END)
            self.entry_planilha_restituicoes.insert(0, arq)
            self._recarregar_base_restituicoes()

    def _carregar_impressoras(self):
        try:
            printers = [p[2] for p in win32print.EnumPrinters(
                win32print.PRINTER_ENUM_LOCAL | win32print.PRINTER_ENUM_CONNECTIONS)]
            self.cb_impressoras['values'] = printers
            pref_imp = self.prefs.get("impressora", "")
            if pref_imp in printers:
                self.cb_impressoras.set(pref_imp)
            else:
                alvo = next((p for p in printers if "Impressora Demo PDF" in p), None)
                if alvo:
                    self.cb_impressoras.set(alvo)
                elif printers:
                    self.cb_impressoras.current(0)
        except Exception as e:
            self.escrever_log_canal(
                "sistema", f"⚠️ Erro ao listar impressoras: {e}")

    def _procurar_planilha(self):
        arq = filedialog.askopenfilename(
            title="Selecione a Planilha Mestre (sample_cnpj_polos.xlsx)", filetypes=[("Excel", "*.xlsx *.xls")])
        if arq:
            self.entry_planilha.delete(0, tk.END)
            self.entry_planilha.insert(0, arq)
            self.entry_planilha_consulta_polo.delete(0, tk.END)
            self.entry_planilha_consulta_polo.insert(0, arq)
            self._recarregar_base_polos()

    def _procurar_planilha_lyceum(self):
        arq = filedialog.askopenfilename(
            title="Selecione a Planilha Borderô (RA x Polo)", filetypes=[("Excel", "*.xlsx *.xls")])
        if arq:
            self.entry_planilha_lyceum.delete(0, tk.END)
            self.entry_planilha_lyceum.insert(0, arq)

    def _procurar_sumatra(self):
        arq = filedialog.askopenfilename(
            title="Selecione o SumatraPDF.exe", filetypes=[("Executável", "*.exe")])
        if arq:
            self.entry_sumatra.delete(0, tk.END)
            self.entry_sumatra.insert(0, arq)

    def _procurar_tesseract(self):
        arq = filedialog.askopenfilename(title="Selecione o tesseract.exe", filetypes=[
                                         ("Executável", "*.exe")])
        if arq:
            self.entry_tesseract.delete(0, tk.END)
            self.entry_tesseract.insert(0, arq)
            self._avaliar_diagnostico_ambiente()

    def _procurar_pasta_downloads(self):
        pasta = filedialog.askdirectory(
            title="Selecione a Pasta de Trabalho Local")
        if pasta:
            self.entry_downloads.delete(0, tk.END)
            self.entry_downloads.insert(0, pasta)

    def _procurar_pasta_rejeitados(self):
        pasta = filedialog.askdirectory(
            title="Selecione a Pasta de Alertas (Rede)")
        if pasta:
            self.entry_rejeitados.delete(0, tk.END)
            self.entry_rejeitados.insert(0, pasta)

    def _abrir_pasta_carimbados(self):
        pasta = os.path.join(
            self.entry_downloads.get().strip(), "Processados", "Carimbado")
        os.makedirs(pasta, exist_ok=True)
        os.startfile(pasta)

    def _abrir_pasta_warning(self):
        pasta = self.entry_rejeitados.get().strip()
        if os.path.exists(pasta):
            os.startfile(pasta)
        else:
            messagebox.showwarning(
                "Aviso", f"A pasta central não está acessível:\n{pasta}")

    def _iniciar_atualizacao_cnpj(self):
        if self.state.executando_atualizacao_cnpj:
            messagebox.showinfo(
                "Aviso", "A rotina de atualização já está em andamento.")
            return

        p_planilha = self.entry_planilha.get().strip()
        if not os.path.isfile(p_planilha):
            messagebox.showerror(
                "Erro", f"Planilha não localizada:\n{p_planilha}")
            return

        self.state.path_planilha = p_planilha
        self.state.executando_atualizacao_cnpj = True
        threading.Thread(target=rotina_atualizar_planilha_cnpj, args=(
            self.state,), daemon=True, name="Worker-CNPJ").start()

    def _abrir_chrome_lyceum(self):
        # Evita abrir várias sessões se o operador clicar repetidamente.
        driver_existente = getattr(self.state, "driver_lyceum", None)
        if driver_existente is not None:
            try:
                driver_existente.current_url
                self.escrever_log_canal(
                    "lyceum", "ℹ️ A sessão do Chrome para o Lyceum já está aberta."
                )
                self.btn_iniciar_lyceum.config(state="normal")
                return
            except Exception:
                self.state.driver_lyceum = None

        self.btn_iniciar_lyceum.config(state="disabled")
        self.escrever_log_canal(
            "lyceum", "🌐 Preparando Google Chrome para o Lyceum..."
        )
        try:
            # Importação local: se o Selenium estiver incompleto, a aplicação
            # continua abrindo e exibe uma orientação específica no log.
            try:
                from selenium.webdriver.chrome.options import Options
            except (ImportError, ModuleNotFoundError) as import_error:
                raise RuntimeError(
                    "A instalação do Selenium parece estar incompleta ou corrompida "
                    "(módulo selenium.webdriver.chrome.options indisponível). "
                    f"Python em uso: {sys.executable}. Feche a aplicação e execute "
                    f'no terminal: "{sys.executable}" -m pip install --upgrade --force-reinstall selenium'
                ) from import_error

            options = Options()
            options.add_argument("--start-maximized")
            options.add_argument("--disable-notifications")

            # Primeiro utiliza o Selenium Manager, padrão nas versões atuais.
            try:
                driver = ChromeWebDriver(options=options)
            except Exception as erro_selenium_manager:
                # Alternativa para ambientes em que o Selenium Manager não consiga
                # localizar/baixar o ChromeDriver. Pode exigir acesso à internet.
                try:
                    caminho_driver = ChromeDriverManager().install()
                    driver = ChromeWebDriver(
                        service=Service(caminho_driver), options=options
                    )
                except Exception as erro_driver_manager:
                    raise RuntimeError(
                        "Não foi possível iniciar o Chrome nem pelo Selenium Manager "
                        "nem pelo ChromeDriverManager. "
                        f"Selenium Manager: {erro_selenium_manager}. "
                        f"ChromeDriverManager: {erro_driver_manager}"
                    ) from erro_driver_manager

            self.state.driver_lyceum = driver
            try:
                driver.get(AppConfig.URL_LYCEUM)
            except Exception:
                # Não deixa uma sessão parcialmente inicializada presa no estado.
                try:
                    driver.quit()
                except Exception:
                    pass
                self.state.driver_lyceum = None
                raise

            self.btn_iniciar_lyceum.config(state="normal")
            self.escrever_log_canal(
                "lyceum",
                "✅ Chrome aberto para o Lyceum. Faça login e deixe a tela de Aluno aberta. "
                "Em seguida, clique em '2. INICIAR CONSULTA DE POLOS'."
            )
        except Exception as e:
            self.state.driver_lyceum = None
            self.btn_iniciar_lyceum.config(state="normal")
            logger.exception("Falha ao iniciar o Chrome para o Lyceum")
            self.escrever_log_canal(
                "lyceum", f"❌ Não foi possível abrir o Google Chrome: {e}"
            )

    def _iniciar_consulta_lyceum(self):
        if not self.state.driver_lyceum:
            messagebox.showwarning(
                "Aviso", "Por favor, abra o Chrome pelo botão '1. ABRIR CHROME NO LYCEUM' antes de iniciar.")
            return

        p_lyceum = self.entry_planilha_lyceum.get().strip()
        if not os.path.isfile(p_lyceum):
            messagebox.showerror(
                "Erro", f"Planilha de Borderô não encontrada em:\n{p_lyceum}")
            return

        self.state.path_planilha_lyceum = p_lyceum
        self.state.executando_lyceum = True

        self.btn_iniciar_lyceum.config(state="disabled")
        self.btn_parar_lyceum.config(state="normal")
        self.lbl_status_robo.config(
            text="🎓 Consultando Lyceum...", fg=self.COR_CYAN)

        threading.Thread(target=rotina_executar_lyceum, args=(
            self.state, self.state.driver_lyceum), daemon=True, name="Worker-Lyceum").start()

    def _parar_consulta_lyceum(self):
        self.state.executando_lyceum = False
        self.btn_iniciar_lyceum.config(state="normal")
        self.btn_parar_lyceum.config(state="disabled")
        self.lbl_status_robo.config(text="💤 Em repouso...", fg="#9BB8CA")

    def _alternar_modo_configuracao(self):
        modo = self.modo_config_var.get()
        if modo == "automatico":
            self.entry_downloads.config(state="readonly")
            self.entry_rejeitados.config(state="readonly")
            self.entry_tesseract.config(state="readonly")
            self.btn_browse_downloads.config(state="disabled")
            self.btn_browse_rejeitados.config(state="disabled")
            self.btn_browse_tesseract.config(state="disabled")
            self.btn_varredura_auto.pack(side="right")
        else:
            self.entry_downloads.config(state="normal")
            self.entry_rejeitados.config(state="normal")
            self.entry_tesseract.config(state="normal")
            self.btn_browse_downloads.config(state="normal")
            self.btn_browse_rejeitados.config(state="normal")
            self.btn_browse_tesseract.config(state="normal")
            self.btn_varredura_auto.pack_forget()

    def _executar_varredura_automatica(self):
        self.escrever_log_canal(
            "sistema", "🔎 INICIANDO VARREDURA AUTOMÁTICA DE PROGRAMAS E PASTAS...")

        tess_candidatos = [
            r"C:\Program Files\Tesseract-OCR\tesseract.exe",
            r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
            os.path.join(AppConfig.LOCALAPPDATA, "Programs",
                         "Tesseract-OCR", "tesseract.exe"),
            r"./mock_data/Robôs\Tesseract-OCR\tesseract.exe",
            r"C:\Tesseract-OCR\tesseract.exe"
        ]
        tess_encontrado = next(
            (c for c in tess_candidatos if os.path.isfile(c)), None)
        if tess_encontrado:
            self.prefs["tesseract_path"] = tess_encontrado
            self.entry_tesseract.config(state="normal")
            self.entry_tesseract.delete(0, tk.END)
            self.entry_tesseract.insert(0, tess_encontrado)
            if self.modo_config_var.get() == "automatico":
                self.entry_tesseract.config(state="readonly")
            self.escrever_log_canal(
                "sistema", f"✓ Tesseract OCR localizado: {tess_encontrado}")

        sum_candidatos = [
            os.path.join(AppConfig.LOCALAPPDATA,
                         "SumatraPDF", "SumatraPDF.exe"),
            r"C:\Program Files\SumatraPDF\SumatraPDF.exe",
            r"C:\Program Files (x86)\SumatraPDF\SumatraPDF.exe",
            r"C:\SumatraPDF\SumatraPDF.exe",
            r"./mock_data/Robôs\SumatraPDF.exe"
        ]
        sum_encontrado = next(
            (c for c in sum_candidatos if os.path.isfile(c)), None)
        if sum_encontrado:
            self.prefs["sumatra_path"] = sum_encontrado
            self.entry_sumatra.delete(0, tk.END)
            self.entry_sumatra.insert(0, sum_encontrado)
            self.escrever_log_canal(
                "sistema", f"✓ SumatraPDF localizado: {sum_encontrado}")

        bases_para_teste = ["./mock_data", "./mock_data/fechamento", "X:", "W:",
                            "V:", "D:", "C:", AppConfig.IP_REDE_OFICIAL]
        for b in bases_para_teste:
            cand_pol = os.path.join(
                b, r"CENTRAL EAD – APLICATIVO\ENGENHARIA DE SOFTWARE – DADOS\Planilhas\sample_cnpj_polos.xlsx")
            if os.path.isfile(cand_pol):
                self.prefs["planilha_path"] = cand_pol
                self.entry_planilha.delete(0, tk.END)
                self.entry_planilha.insert(0, cand_pol)
                self.entry_planilha_consulta_polo.delete(0, tk.END)
                self.entry_planilha_consulta_polo.insert(0, cand_pol)
                self.escrever_log_canal(
                    "sistema", f"✓ Planilha de Polos localizada: {cand_pol}")

                cand_warn = os.path.join(
                    b, r"CENTRAL EAD – APLICATIVO\ENGENHARIA DE SOFTWARE – DADOS\WARNING")
                self.prefs["pasta_rejeitados"] = cand_warn
                self.prefs["pasta_dados_gerais"] = os.path.join(
                    cand_warn, "Dados_Gerais_App")
                self.entry_rejeitados.config(state="normal")
                self.entry_rejeitados.delete(0, tk.END)
                self.entry_rejeitados.insert(0, cand_warn)
                if self.modo_config_var.get() == "automatico":
                    self.entry_rejeitados.config(state="readonly")
                self.escrever_log_canal(
                    "sistema", f"✓ Pasta Central de Alertas vinculada: {cand_warn}")
                break

        for b in bases_para_teste:
            cand_lyc = os.path.join(
                b, r"RESTITUIÇÃO ALUNO\Borderô\2026\sample_lyceum_ra.xlsx")
            if os.path.isfile(cand_lyc):
                self.prefs["planilha_lyceum_path"] = cand_lyc
                self.entry_planilha_lyceum.delete(0, tk.END)
                self.entry_planilha_lyceum.insert(0, cand_lyc)
                self.escrever_log_canal(
                    "sistema", f"✓ Planilha Lyceum localizada: {cand_lyc}")
                break

        for b in bases_para_teste:
            encontrado_res = None
            for nome_rest in ("sample_restituicoes.xlsx", "LISTA 2026.xlsx"):
                cand_res = os.path.join(
                    b, r"RESTITUIÇÃO ALUNO\Borderô\2026", nome_rest)
                if os.path.isfile(cand_res):
                    encontrado_res = cand_res
                    break
            if encontrado_res:
                self.prefs["planilha_restituicoes_path"] = encontrado_res
                self.entry_planilha_restituicoes.delete(0, tk.END)
                self.entry_planilha_restituicoes.insert(0, encontrado_res)
                self.escrever_log_canal(
                    "sistema", f"✓ Planilha de Restituições localizada: {encontrado_res}")
                break

        AppConfig.salvar_preferencias(self.prefs)
        self._avaliar_diagnostico_ambiente()
        self.atualizar_dashboard()
        self.escrever_log_canal(
            "sistema", "✅ Varredura automática concluída! Configurações atualizadas com sucesso.")

    def _salvar_configuracoes_formulario(self):
        p_down = self.entry_downloads.get().strip()
        p_rej = self.entry_rejeitados.get().strip()
        p_tess = self.entry_tesseract.get().strip()

        self.prefs["pasta_downloads"] = p_down
        self.prefs["pasta_rejeitados"] = p_rej
        self.prefs["pasta_dados_gerais"] = os.path.join(
            p_rej, "Dados_Gerais_App")
        self.prefs["tesseract_path"] = p_tess

        AppConfig.salvar_preferencias(self.prefs)
        self._avaliar_diagnostico_ambiente()
        self.atualizar_dashboard()
        messagebox.showinfo("Sucesso", "Configurações salvas com sucesso!")

    def _iniciar(self):
        imp = self.cb_impressoras.get()
        if not imp:
            messagebox.showwarning(
                "Aviso", "Por favor, selecione uma impressora válida.")
            return

        sumatra = self.entry_sumatra.get().strip()
        if not os.path.isfile(sumatra):
            messagebox.showerror(
                "Erro", f"Executável SumatraPDF não encontrado em:\n{sumatra}")
            return

        p_downloads = self.entry_downloads.get().strip()
        p_rejeitados = self.entry_rejeitados.get().strip()
        p_dados_gerais = os.path.join(p_rejeitados, "Dados_Gerais_App")
        p_planilha = self.entry_planilha.get().strip()
        p_planilha_lyceum = self.entry_planilha_lyceum.get().strip()
        p_planilha_restituicoes = self.entry_planilha_restituicoes.get().strip()
        p_tesseract = self.entry_tesseract.get().strip()

        os.makedirs(p_downloads, exist_ok=True)
        os.makedirs(os.path.join(p_downloads, "Processados",
                    "Original"), exist_ok=True)
        os.makedirs(os.path.join(p_downloads, "Processados",
                    "Carimbado"), exist_ok=True)
        os.makedirs(os.path.join(p_downloads, "ERRO_SISTEMA"), exist_ok=True)
        os.makedirs(p_dados_gerais, exist_ok=True)

        if os.path.exists(p_rejeitados):
            for sub in ["PDF_SEM_TEXTO", "TOMADOR_INVALIDO", "CNPJ_NAO_CADASTRADO", "RESTRICAO_CADASTRAL", "IMPRESSAO_FALHOU"]:
                try:
                    os.makedirs(os.path.join(p_rejeitados, sub), exist_ok=True)
                except Exception:
                    pass

        AppConfig.salvar_preferencias({
            "pasta_downloads": p_downloads,
            "pasta_rejeitados": p_rejeitados,
            "pasta_dados_gerais": p_dados_gerais,
            "planilha_path": p_planilha,
            "planilha_lyceum_path": p_planilha_lyceum,
            "planilha_restituicoes_path": p_planilha_restituicoes,
            "sumatra_path": sumatra,
            "tesseract_path": p_tesseract,
            "impressora": imp
        })

        self.state.impressora_selecionada = imp
        self.state.path_sumatra = sumatra
        self.state.path_planilha = p_planilha
        self.state.path_planilha_lyceum = p_planilha_lyceum
        self.state.path_planilha_restituicoes = p_planilha_restituicoes
        self.state.path_tesseract = p_tesseract
        self.state.pasta_downloads = p_downloads
        self.state.pasta_rejeitados = p_rejeitados
        self.state.pasta_dados_gerais = p_dados_gerais
        self.state.executando = True

        self.btn_iniciar.config(state="disabled", bg="#A0AEC0")
        self.btn_parar.config(state="normal", bg=self.COR_RED)
        self.cb_impressoras.config(state="disabled")

        self.lbl_status_robo.config(
            text="⚙️ A trabalhar a todo o vapor!", fg=self.COR_CYAN)

        threading.Thread(target=PrinterManager.worker_loop, args=(
            self.state,), daemon=True, name="Worker-Spooler").start()
        threading.Thread(target=thread_monitoramento, args=(
            self.state,), daemon=True, name="Worker-Outlook").start()

    def _parar(self):
        self.state.executando = False
        self.btn_iniciar.config(state="normal", bg=self.COR_NAVY)
        self.btn_parar.config(state="disabled", bg=self.COR_RED)
        self.cb_impressoras.config(state="readonly")
        self.lbl_status_robo.config(text="💤 Em repouso...", fg="#9BB8CA")

# ==============================================================================
# 14. ENTRADA PRINCIPAL (INICIALIZAÇÃO SEGURA EM BACKGROUND)
# ==============================================================================


def main():
    prefs = AppConfig.carregar_preferencias()
    pasta_base_local = prefs["pasta_downloads"]
    pasta_dados_gerais = prefs.get(
        "pasta_dados_gerais",
        os.path.join(prefs["pasta_rejeitados"], "Dados_Gerais_App")
    )

    configurar_logging(pasta_base_local)

    if not ProcessLock.adquirir(pasta_base_local):
        root_temp = tk.Tk()
        root_temp.withdraw()
        messagebox.showerror(
            "Instância Ativa", "A Central EAD já se encontra em execução neste computador!")
        sys.exit(0)

    root = tk.Tk()
    root.withdraw()

    state = AppState()
    sound_fx = JARVIS_HUD.JarvisSoundFX(muted=bool(prefs.get("som_mute", False))) if JARVIS_HUD else None
    boot_info: Dict[str, Any] = {}

    def on_login_success(usuario_autenticado: dict):
        state.usuario_ativo = usuario_autenticado

        def carregar_pendentes():
            try:
                pendentes = DBManager.buscar_pendentes_recuperacao()
                for item in pendentes:
                    if os.path.exists(item['caminho_fisico']):
                        PrinterManager.fila.put(
                            JobImpressao(
                                item['hash_documento'], item['caminho_fisico'], item['arquivo_nome'])
                        )
            except Exception:
                pass

        threading.Thread(target=carregar_pendentes, daemon=True).start()

        root.deiconify()
        ApplicationGUI(root, state, prefs, sound_fx=sound_fx, boot_info=boot_info)

    def _inicializar_sistema_boot(report_cb):
        report_cb("Carregando preferências corporativas...", 18, None)
        # 1. Banco SQLite + auditoria
        db_modo = "REDE"
        try:
            DBManager.inicializar(pasta_dados_gerais)
            report_cb("Banco de dados SQLite conectado na rede.", 42, {"db": ("DB SQLite: OK", "#34D399")})
        except Exception as e:
            db_modo = "LOCAL"
            logger.warning(f"Aviso ao inicializar na rede, usando fallback local: {e}")
            DBManager.inicializar(pasta_base_local)
            report_cb("Banco SQLite inicializado em fallback local.", 42, {"db": ("DB SQLite: LOCAL", "#FBBF24")})

        # 2. Permissões RBAC
        report_cb("Validando matriz RBAC (CRIADOR / GERENTE / USER)...", 62, {"rbac": ("RBAC: ATIVO", "#34D399")})

        # 3. Conectividade real ./mock_data/fechamento/ e ./mock_data/ (READ-ONLY)
        rede = JARVIS_HUD.verificar_conectividade_rede() if JARVIS_HUD else {}
        boot_info["rede"] = rede
        boot_info["db_modo"] = db_modo
        z_st = rede.get("Z", {})
        y_st = rede.get("Y", {})
        report_cb(
            f"Conectividade verificada — ./mock_data/ ({z_st.get('ms', 0)}ms) | ./mock_data/fechamento/ ({y_st.get('ms', 0)}ms) [READ-ONLY].",
            84,
            {
                "z": (f"Rede ./mock_data/: {'OK' if z_st.get('online') else 'OFF'}", "#34D399" if z_st.get("online") else "#F87171"),
                "y": (f"Rede ./mock_data/fechamento/: {'OK' if y_st.get('online') else 'OFF'}", "#34D399" if y_st.get("online") else "#FBBF24"),
            },
        )
        report_cb("Módulos principais, Radar de Anomalias e HUD prontos.", 96, None)
        return boot_info

    def _apos_abertura(_res):
        AuthDialog(root, on_login_success, sound_fx=sound_fx, boot_info=boot_info)

    if JARVIS_HUD is not None:
        logo_png = AppConfig.resolver_recurso_asset("jarvis_unip_logo.png")
        JARVIS_HUD.JarvisSplashScreen(
            root=root,
            logo_path=logo_png,
            init_task=_inicializar_sistema_boot,
            on_complete=_apos_abertura,
            sound_fx=sound_fx,
            min_duration_ms=2100,
        )
    else:
        _inicializar_sistema_boot(lambda *_a: None)
        AuthDialog(root, on_login_success, sound_fx=sound_fx, boot_info=boot_info)

    try:
        root.mainloop()
    finally:
        state.executando = False
        state.executando_atualizacao_cnpj = False
        state.executando_lyceum = False
        if state.driver_lyceum:
            try:
                state.driver_lyceum.quit()
            except Exception:
                pass
        PrinterManager.fila.put(None)
        ProcessLock.liberar()


if __name__ == "__main__":
    main()
