# jarvis_completo.py
# JARVIS: coleta de rotina de trabalho (Excel, navegador, Outlook, pastas, cópia e colagem).
#
# REGISTRA: programa e título da janela, nome de botões e campos clicados, aba e célula
#           ativa do Excel, cabeçalhos das colunas, cópias e colagens (por assinatura),
#           arquivos novos ou alterados nas pastas e quantidade de e-mails não lidos.
# NÃO REGISTRA: teclas digitadas, valores de células, texto copiado, corpo de e-mails,
#           conteúdo de arquivos ou de páginas, senhas. Números longos e e-mails são mascarados.
#           Rótulos de cartão, titular, aluno, valor e semelhantes viram "(campo sensível)".
#
# Comandos:
#   python jarvis_completo.py              -> coleta (Ctrl+C ou "parar" encerra e sincroniza)
#   python jarvis_completo.py parar        -> pede para a coleta em execução encerrar
#   python jarvis_completo.py relatorio --dias 7
#   python jarvis_completo.py sincronizar
#
# Dependências: pip install psutil pywin32 pynput uiautomation

import argparse
import csv
import ctypes
import hashlib
import hmac
import json
import logging
import os
import platform
import queue
import re
import shutil
import sqlite3
import threading
import time
from collections import Counter
from contextlib import closing
from datetime import datetime, timedelta

import psutil
import pythoncom
import uiautomation as auto
import win32clipboard
import win32com.client
import win32gui
import win32process
from pynput import mouse

# ==============================================================================
# 1. CONFIGURAÇÃO
# ==============================================================================
BASE = os.path.join(os.environ.get("LOCALAPPDATA", "."),
                    "CentralEAD", "jarvis")
DB_LOCAL = os.path.join(BASE, "coleta.db")
CHAVE_PATH = os.path.join(BASE, "chave.bin")
INVENTARIO_PATH = os.path.join(BASE, "inventario.json")
LOG_PATH = os.path.join(BASE, "jarvis.log")
PARAR_FLAG = os.path.join(BASE, "parar.flag")

USUARIO = os.environ.get("USERNAME", "usuario")
PASTA_REDE = (r".\mock_data"
              r"\WARNING\Dados_Gerais_App")
DB_REDE = os.path.join(PASTA_REDE, f"jarvis_coleta_{USUARIO}.db")

# Pastas de trabalho observadas (arquivos novos ou alterados). Ajuste se necessário.
PASTAS_OBSERVADAS = [
    r"C:\Notas_Recebidas",
    r".\mock_data",
]

# Programas e janelas que nunca entram na coleta (o próprio JARVIS e o editor de código)
EXCLUIR_APPS = {"python.exe", "pythonw.exe", "code.exe", "old_code.exe"}
EXCLUIR_TITULOS = re.compile(
    r"jarvis_completo|jarvis_coleta|coleta\.db|jarvis", re.I)

INTERVALO_JANELA_S = 2       # amostragem da janela ativa
INTERVALO_SCAN_S = 60        # varredura de pastas e e-mails não lidos
INTERVALO_SYNC_S = 900       # cópia para a rede a cada 15 min
JANELA_COLA_S = 900          # tempo máximo entre copiar e colar
PAUSA_TAREFA_MIN = 5         # pausa maior que isso separa duas tarefas
RETENCAO_DIAS = 30           # eventos mais antigos são apagados do banco local

REGEX_GOOGLE = re.compile(
    r"^(.*?) - Google (Sheets|Planilhas|Docs|Documentos|Slides|Apresentações)\b", re.I)
REGEX_SENSIVEL = re.compile(
    r"senha|password|token|cart[ãa]o|cvv|nsu|titular|validade|aluno|cpf|cnpj|"
    r"valor|total|r\$|matr[ií]cula|\bra\b|rg\b", re.I)

os.makedirs(BASE, exist_ok=True)
logging.basicConfig(filename=LOG_PATH, level=logging.INFO, encoding="utf-8",
                    format="%(asctime)s [%(levelname)s] %(threadName)s: %(message)s")
log = logging.getLogger("JARVIS")


# ==============================================================================
# 2. UTILITÁRIOS, MASCARAMENTO E CHAVE DE ASSINATURA
# ==============================================================================
def carregar_chave() -> bytes:
    """Chave local (32 bytes) usada em HMAC. Liga cópia e colagem sem guardar o texto."""
    if not os.path.exists(CHAVE_PATH):
        with open(CHAVE_PATH, "wb") as f:
            f.write(os.urandom(32))
    with open(CHAVE_PATH, "rb") as f:
        return f.read()


CHAVE = carregar_chave()


def mascarar(texto, limite=80) -> str:
    t = re.sub(r"\d{4,}", "#", str(texto or ""))
    t = re.sub(r"[\w.\-]+@[\w.\-]+", "<email>", t)
    return t.strip()[:limite]


def sensivel(texto) -> bool:
    return bool(REGEX_SENSIVEL.search(str(texto or "")))


def nome_seguro(texto, limite=60) -> str:
    t = mascarar(texto, limite)
    return "(campo sensível)" if sensivel(t) else t


def titulo_seguro(texto, limite=90) -> str:
    t = mascarar(texto, limite)
    return "(janela sensível)" if sensivel(t) else t


def deve_ignorar(app, titulo_bruto) -> bool:
    return (app or "").lower() in EXCLUIR_APPS or bool(EXCLUIR_TITULOS.search(titulo_bruto or ""))


# ==============================================================================
# 3. INVENTÁRIO: o que esta máquina e esta conta conseguem alcançar
# ==============================================================================
def inventario() -> dict:
    info = {
        "gerado_em": datetime.now().isoformat(timespec="seconds"),
        "sistema": platform.platform(),
        "usuario": USUARIO,
        "unidades": [],
        "apps": {},
        "pastas": {},
    }
    try:
        for p in psutil.disk_partitions(all=False):
            tipo = ctypes.windll.kernel32.GetDriveTypeW(p.mountpoint)
            info["unidades"].append(
                {"letra": p.mountpoint, "rede": tipo == 4})  # 4 = rede
    except Exception:
        log.exception("falha ao listar unidades")
    apps = {
        "excel": r"%ProgramFiles%\Microsoft Office\root\Office16\EXCEL.EXE",
        "outlook": r"%ProgramFiles%\Microsoft Office\root\Office16\OUTLOOK.EXE",
        "chrome": r"%ProgramFiles%\Google\Chrome\Application\chrome.exe",
        "chrome_x86": r"%ProgramFiles(x86)%\Google\Chrome\Application\chrome.exe",
    }
    for nome, caminho in apps.items():
        info["apps"][nome] = os.path.exists(os.path.expandvars(caminho))
    for pasta in PASTAS_OBSERVADAS + [PASTA_REDE]:
        existe = os.path.isdir(pasta)
        info["pastas"][pasta] = {
            "existe": existe,
            "leitura": existe and os.access(pasta, os.R_OK),
            "escrita": existe and os.access(pasta, os.W_OK),
        }
    with open(INVENTARIO_PATH, "w", encoding="utf-8") as f:
        json.dump(info, f, indent=2, ensure_ascii=False)
    return info


# ==============================================================================
# 4. BANCO LOCAL: uma thread grava, o resto só enfileira
# ==============================================================================
SCHEMA = """
CREATE TABLE IF NOT EXISTS eventos (
    id INTEGER PRIMARY KEY,
    ts TEXT NOT NULL,
    tipo TEXT NOT NULL,
    app TEXT,
    janela TEXT,
    alvo TEXT,
    contexto TEXT,
    assin TEXT
);
CREATE INDEX IF NOT EXISTS ix_eventos_ts ON eventos(ts);
CREATE INDEX IF NOT EXISTS ix_eventos_tipo ON eventos(tipo);
"""


def _migrar_banco_antigo(path):
    """Versões anteriores usavam outro formato de tabela. Move o arquivo antigo e começa limpo."""
    if not os.path.exists(path):
        return
    with closing(sqlite3.connect(path)) as c:
        cols = {r[1] for r in c.execute("PRAGMA table_info(eventos)")}
    if cols and "contexto" not in cols:
        destino = f"{path}.antigo_{datetime.now():%Y%m%d%H%M%S}"
        os.replace(path, destino)
        log.warning("Banco de versão anterior movido para %s", destino)


class Banco:
    def __init__(self):
        _migrar_banco_antigo(DB_LOCAL)
        with closing(sqlite3.connect(DB_LOCAL, timeout=10)) as c:
            c.execute("PRAGMA journal_mode=WAL")
            c.executescript(SCHEMA)
            limite = (datetime.now() - timedelta(days=RETENCAO_DIAS)
                      ).isoformat(timespec="seconds")
            c.execute("DELETE FROM eventos WHERE ts < ?", (limite,))
            c.commit()
        self.fila = queue.Queue()
        self.thread = threading.Thread(
            target=self._loop, name="JARVIS-DB", daemon=True)
        self.thread.start()

    def registrar(self, tipo, app="", janela="", alvo="", contexto=None, assin=""):
        ts = datetime.now().isoformat(timespec="seconds")
        ctx = json.dumps(contexto, ensure_ascii=False,
                         default=str) if contexto else ""
        self.fila.put((ts, tipo, app or "", janela or "",
                      alvo or "", ctx, assin or ""))

    def _loop(self):
        with closing(sqlite3.connect(DB_LOCAL, timeout=10)) as c:
            while True:
                item = self.fila.get()
                if item is None:
                    break
                try:
                    c.execute("INSERT INTO eventos (ts, tipo, app, janela, alvo, contexto, assin) "
                              "VALUES (?,?,?,?,?,?,?)", item)
                    c.commit()
                except sqlite3.Error:
                    log.exception("falha ao gravar evento")

    def fechar(self):
        self.fila.put(None)


# ==============================================================================
# 5. SENSORES
# ==============================================================================
def janela_frente():
    """Devolve (programa, título bruto). O título só é mascarado depois, em titulo_seguro."""
    h = win32gui.GetForegroundWindow()
    if not h:
        return "", ""
    _, pid = win32process.GetWindowThreadProcessId(h)
    try:
        app = psutil.Process(pid).name()
    except psutil.Error:
        app = "?"
    return app, win32gui.GetWindowText(h)


class ExcelObs:
    """Lê pasta, aba, célula ativa e cabeçalhos. Nunca lê valores."""

    def __init__(self):
        self.ultimo = None
        self._planilha = None
        self._cabecalho = []

    def ler(self):
        try:
            xl = win32com.client.GetActiveObject("Excel.Application")
            wb = xl.ActiveWorkbook
            if wb is None:
                return None
            sh = wb.ActiveSheet
            celula = xl.ActiveCell.Address(False, False)
            caminho = str(wb.FullName)
        except Exception:
            return None
        chave = (caminho, sh.Name)
        if chave != self._planilha:          # cabeçalho só é relido ao trocar de aba
            self._planilha = chave
            self._cabecalho = self._ler_cabecalho(sh)
        self.ultimo = {
            "arquivo": mascarar(wb.Name, 60),
            "rede": caminho.upper().startswith(("./mock_data", "\\\\")),
            "aba": mascarar(sh.Name, 40),
            "celula": celula,
            "cabecalho": self._cabecalho,
        }
        return self.ultimo

    @staticmethod
    def _ler_cabecalho(sh):
        try:
            n = min(sh.UsedRange.Columns.Count, 30)
            vals = sh.Range(sh.Cells(1, 1), sh.Cells(1, n)).Value
            if isinstance(vals, tuple) and vals and isinstance(vals[0], tuple):
                vals = vals[0]
            elif not isinstance(vals, tuple):
                vals = (vals,)
            return [nome_seguro(v, 25) for v in vals]
        except Exception:
            return []


def assinar_clipboard():
    """Devolve (assinatura, tamanho) do texto copiado. O texto não é guardado."""
    try:
        win32clipboard.OpenClipboard()
        try:
            if not win32clipboard.IsClipboardFormatAvailable(win32clipboard.CF_UNICODETEXT):
                return None, 0
            texto = win32clipboard.GetClipboardData(
                win32clipboard.CF_UNICODETEXT)
        finally:
            win32clipboard.CloseClipboard()
    except Exception:
        return None, 0
    if not texto:
        return None, 0
    assin = hmac.new(CHAVE, texto.encode("utf-8"),
                     hashlib.sha256).hexdigest()[:16]
    return assin, len(texto)


def campo_com_foco():
    try:
        c = auto.GetFocusedControl()
        return c.ControlTypeName, nome_seguro(c.Name) or "(sem nome)"
    except Exception:
        return "", ""


# ==============================================================================
# 6. SINCRONIZAÇÃO COM A PASTA DE REDE
# ==============================================================================
def sincronizar_rede() -> bool:
    """Envia um retrato consistente do banco local para a rede. Não cria pastas."""
    if not os.path.exists(DB_LOCAL):
        return False
    if not os.path.isdir(PASTA_REDE):
        log.warning("Pasta de rede indisponível; dados ficam só no local.")
        return False
    snap = DB_LOCAL + ".snap"
    with closing(sqlite3.connect(DB_LOCAL, timeout=10)) as src, \
            closing(sqlite3.connect(snap)) as dst:
        # cópia consistente, mesmo com gravação ativa
        src.backup(dst)
    tmp = DB_REDE + ".tmp"
    shutil.copyfile(snap, tmp)
    # troca atômica: ninguém lê arquivo pela metade
    os.replace(tmp, DB_REDE)
    log.info("sincronizado com a rede: %s", DB_REDE)
    return True


# ==============================================================================
# 7. OBSERVADOR
# ==============================================================================
class Observador:
    def __init__(self):
        self.banco = Banco()
        self.parar_ev = threading.Event()
        self.cliques = queue.Queue()
        self.listener = None
        self.threads = []
        self.excel = ExcelObs()
        self._seq = -1
        self._copia = None
        self._janela_ant = None
        self._excel_ant = None
        self._pastas = {}
        self._mail_ant = None

    def iniciar(self):
        self.banco.registrar("sistema", alvo="inicio", contexto=inventario())
        self.listener = mouse.Listener(on_click=self._on_click)
        self.listener.start()
        for alvo, nome in [(self._loop_cliques, "JARVIS-cliques"),
                           (self._loop_contexto, "JARVIS-contexto"),
                           (self._loop_sync, "JARVIS-sync")]:
            t = threading.Thread(target=alvo, name=nome, daemon=True)
            t.start()
            self.threads.append(t)
        log.info("JARVIS iniciado para %s", USUARIO)

    def parar(self):
        self.parar_ev.set()
        if self.listener:
            self.listener.stop()
        for t in self.threads:
            t.join(timeout=5)
        self.banco.fechar()
        # espera gravar tudo que estiver na fila
        self.banco.thread.join(timeout=15)
        try:
            sincronizar_rede()
        except Exception:
            log.exception("sincronização final falhou")
        log.info("JARVIS encerrado")

    # --- cliques: só o nome do alvo, nunca o texto digitado ---
    def _on_click(self, x, y, button, pressed):
        if pressed and not self.parar_ev.is_set():
            self.cliques.put((x, y))

    def _loop_cliques(self):
        pythoncom.CoInitialize()
        try:
            while not self.parar_ev.is_set():
                try:
                    x, y = self.cliques.get(timeout=1)
                except queue.Empty:
                    continue
                app, bruta = janela_frente()
                if deve_ignorar(app, bruta):
                    continue
                janela = titulo_seguro(bruta)
                try:
                    ctrl = auto.ControlFromPoint(x, y)
                    tipo = ctrl.ControlTypeName
                    if app.lower() == "excel.exe":
                        # conteúdo de célula não é gravado
                        alvo = f"(Excel: {tipo})"
                    else:
                        alvo = nome_seguro(ctrl.Name) or tipo
                except Exception:
                    alvo, tipo = "(sem UIA)", ""
                self.banco.registrar("clique", app, janela,
                                     alvo, {"controle": tipo})
        finally:
            pythoncom.CoUninitialize()

    # --- contexto: janela, Google, Excel, cópia/colagem, pastas, Outlook ---
    def _loop_contexto(self):
        pythoncom.CoInitialize()
        ultimo_scan = 0.0
        try:
            while not self.parar_ev.is_set():
                try:
                    self._amostrar()
                    if time.time() - ultimo_scan >= INTERVALO_SCAN_S:
                        ultimo_scan = time.time()
                        self._varrer_pastas()
                        self._checar_outlook()
                except Exception:
                    log.exception("falha na amostragem (seguindo)")
                self.parar_ev.wait(INTERVALO_JANELA_S)
        finally:
            pythoncom.CoUninitialize()

    def _amostrar(self):
        app, bruta = janela_frente()
        if deve_ignorar(app, bruta):
            return
        janela = titulo_seguro(bruta)
        if (app, janela) != self._janela_ant:
            self._janela_ant = (app, janela)
            self.banco.registrar("janela", app, janela)
            g = REGEX_GOOGLE.search(bruta)
            if g:
                self.banco.registrar("google", app, janela, nome_seguro(g.group(1), 60),
                                     {"produto": g.group(2)})
        if app.lower() == "excel.exe":
            ctx = self.excel.ler()
            if ctx:
                chave = (ctx["arquivo"], ctx["aba"], ctx["celula"])
                if chave != self._excel_ant:
                    self._excel_ant = chave
                    self.banco.registrar("excel_celula", app, ctx["arquivo"],
                                         f'{ctx["aba"]}!{ctx["celula"]}', ctx)
        self._amostrar_copia_cola(app, janela)

    def _amostrar_copia_cola(self, app, janela):
        seq = ctypes.windll.user32.GetClipboardSequenceNumber()
        if seq != self._seq:                 # o Windows muda este número a cada cópia
            self._seq = seq
            assin, tam = assinar_clipboard()
            if assin:
                origem = {
                    "app": app,
                    "janela": janela,
                    "excel": self.excel.ultimo if app.lower() == "excel.exe" else None,
                }
                self._copia = {"assin": assin,
                               "origem": origem, "ts": time.time()}
                self.banco.registrar("copia", app, janela,
                                     f"{tam} caracteres", origem, assin)
            return
        if (self._copia and app != self._copia["origem"]["app"]
                and time.time() - self._copia["ts"] < JANELA_COLA_S):
            tipo, campo = campo_com_foco()
            if tipo == "EditControl":
                # Colagem provável: troca de programa + campo de edição com foco.
                self.banco.registrar("colagem_provavel", app, janela, campo,
                                     {"origem": self._copia["origem"]}, self._copia["assin"])
                self._copia = None

    def _varrer_pastas(self):
        for pasta in PASTAS_OBSERVADAS:
            if not os.path.isdir(pasta):
                continue
            try:
                with os.scandir(pasta) as it:
                    atual = {e.name: e.stat().st_mtime for e in it
                             if e.is_file() and not e.name.startswith("~$")}
            except OSError:
                continue
            anterior = self._pastas.get(pasta)
            if anterior is not None:         # a 1ª varredura só cria a linha de base
                for nome, mt in atual.items():
                    if anterior.get(nome) != mt:
                        self.banco.registrar(
                            "arquivo", "explorer.exe", "",
                            os.path.basename(os.path.normpath(pasta)),
                            {"nome": nome_seguro(nome),
                             "ext": os.path.splitext(nome)[1].lower()})
            self._pastas[pasta] = atual

    def _checar_outlook(self):
        try:
            ns = win32com.client.GetActiveObject(
                "Outlook.Application").GetNamespace("MAPI")
            n = ns.GetDefaultFolder(6).UnReadItemCount   # 6 = Caixa de Entrada
        except Exception:
            return                            # Outlook fechado: normal
        if n != self._mail_ant:
            self._mail_ant = n
            self.banco.registrar("email", "OUTLOOK.EXE",
                                 "", "caixa_entrada", {"nao_lidos": n})

    def _loop_sync(self):
        while not self.parar_ev.wait(INTERVALO_SYNC_S):
            try:
                sincronizar_rede()
            except Exception:
                log.exception("sincronização falhou; dados seguem no local")


# ==============================================================================
# 8. RELATÓRIO DE ROTINA
# ==============================================================================
def sequencia_apps(bloco) -> str:
    out = []
    for e in bloco:
        if e["app"] and (not out or out[-1] != e["app"]):
            out.append(e["app"])
    return " > ".join(out)


def agrupar_tarefas(ev):
    tarefas, atual, ultimo = [], [], None
    for e in ev:
        t = datetime.fromisoformat(e["ts"])
        if atual and ultimo and t - ultimo > timedelta(minutes=PAUSA_TAREFA_MIN):
            tarefas.append(atual)
            atual = []
        atual.append(e)
        ultimo = t
    if atual:
        tarefas.append(atual)
    return [t for t in tarefas if len(t) >= 3]


def gerar_relatorio(dias=7, saida=None) -> str:
    if not os.path.exists(DB_LOCAL):
        raise FileNotFoundError(
            "Banco local não encontrado. Rode a coleta primeiro.")
    lim = (datetime.now() - timedelta(days=dias)).isoformat(timespec="seconds")
    with closing(sqlite3.connect(DB_LOCAL, timeout=10)) as c:
        c.row_factory = sqlite3.Row
        ev = [dict(r) for r in c.execute(
            "SELECT * FROM eventos WHERE ts >= ? ORDER BY ts", (lim,))]
    if not ev:
        raise ValueError("Sem dados no período.")

    tarefas = agrupar_tarefas(ev)
    rotinas = Counter(sequencia_apps(t) for t in tarefas)

    # Mapeamentos copia → colagem, ligados pela assinatura
    ultima_copia, mapas = {}, Counter()
    for e in ev:
        if e["tipo"] == "copia":
            ultima_copia[e["assin"]] = e
        elif e["tipo"] == "colagem_provavel" and e["assin"] in ultima_copia:
            o = json.loads(ultima_copia[e["assin"]]["contexto"] or "{}")
            ex = (o.get("origem") or {}).get("excel")
            if ex:
                cols = ", ".join(ex.get("cabecalho", []))
                src = (f'Excel {ex.get("arquivo")} › {ex.get("aba")}!{ex.get("celula")} '
                       f'(colunas: {cols})')
            else:
                orig = o.get("origem") or {}
                src = f'{orig.get("app")} › {orig.get("janela")}'
            dst = f'{e["app"]} › {e["janela"]} › campo "{e["alvo"]}"'
            mapas[(src, dst)] += 1

    cliques = Counter((e["app"], e["alvo"])
                      for e in ev if e["tipo"] == "clique")
    planilhas = Counter(e["janela"] for e in ev if e["tipo"] == "excel_celula")
    arquivos = Counter(e["alvo"] for e in ev if e["tipo"] == "arquivo")
    docs_google = Counter(e["alvo"] for e in ev if e["tipo"] == "google")
    n_copias = sum(1 for e in ev if e["tipo"] == "copia")
    n_colagens = sum(1 for e in ev if e["tipo"] == "colagem_provavel")

    L = [f"# Relatório de rotina — {USUARIO} — últimos {dias} dias",
         f"Gerado em {datetime.now():%d/%m/%Y %H:%M}", "",
         f"- Eventos: {len(ev)} | Tarefas identificadas: {len(tarefas)}",
         f"- Cópias: {n_copias} | Colagens prováveis: {n_colagens}", "",
         "## Mapeamentos copia → colagem (candidatos a automação)"]
    L += [f"- {n}x: {src}  →  {dst}" for (src, dst),
          n in mapas.most_common(20)]
    L += ["", "## Rotinas repetidas (mesma sequência de programas)"]
    L += [f"- {n}x: {s}" for s, n in rotinas.most_common(10) if n >= 2]
    L += ["", "## Tarefas recentes (últimas 20)"]
    for t in tarefas[-20:]:
        ini = datetime.fromisoformat(t[0]["ts"])
        fim = datetime.fromisoformat(t[-1]["ts"])
        L.append(f"- {ini:%d/%m %H:%M} ({(fim - ini).total_seconds() / 60:.0f} min) "
                 f"{sequencia_apps(t)}")
    L += ["", "## Alvos mais clicados"]
    L += [f"- {a} › {alvo}: {n}x" for (a, alvo), n in cliques.most_common(20)]
    if planilhas:
        L += ["", "## Planilhas trabalhadas"]
        L += [f"- {w}: {n} mudanças de célula" for w,
              n in planilhas.most_common(10)]
    if arquivos:
        L += ["", "## Arquivos novos ou alterados por pasta"]
        L += [f"- {p}: {n}" for p, n in arquivos.most_common(10)]
    if docs_google:
        L += ["", "## Documentos Google abertos"]
        L += [f"- {d}: {n}x" for d, n in docs_google.most_common(15)]

    saida = saida or BASE
    os.makedirs(saida, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M")
    md = os.path.join(saida, f"relatorio_rotina_{USUARIO}_{stamp}.md")
    with open(md, "w", encoding="utf-8") as f:
        f.write("\n".join(L))
    csv_path = os.path.join(saida, f"eventos_{USUARIO}_{stamp}.csv")
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=list(ev[0].keys()))
        w.writeheader()
        w.writerows(ev)
    return md


# ==============================================================================
# 9. ENTRADA
# ==============================================================================
def main():
    parser = argparse.ArgumentParser(description="JARVIS: coleta de rotina")
    parser.add_argument("comando", nargs="?", default="coletar",
                        choices=["coletar", "parar", "relatorio", "sincronizar"])
    parser.add_argument("--dias", type=int, default=7)
    args = parser.parse_args()

    if args.comando == "parar":
        with open(PARAR_FLAG, "w", encoding="utf-8") as f:
            f.write(datetime.now().isoformat(timespec="seconds"))
        print("Sinal de parada enviado. A coleta encerra e sincroniza em alguns segundos.")
        return

    if args.comando == "relatorio":
        print(gerar_relatorio(args.dias))
        return

    if args.comando == "sincronizar":
        print("Sincronizado." if sincronizar_rede()
              else "Não sincronizou (sem banco ou sem rede).")
        return

    # coletar
    if os.path.exists(PARAR_FLAG):           # sinal antigo de uma execução anterior
        os.remove(PARAR_FLAG)
    obs = Observador()
    obs.iniciar()
    print(f"JARVIS coletando para {USUARIO}. Logs: {LOG_PATH}")
    print("Para encerrar: Ctrl+C aqui, ou 'python jarvis_completo.py parar' em outro terminal.")
    try:
        while not os.path.exists(PARAR_FLAG):
            time.sleep(2)
    except KeyboardInterrupt:
        pass
    finally:
        if os.path.exists(PARAR_FLAG):
            os.remove(PARAR_FLAG)
        obs.parar()
        print("JARVIS encerrado e dados sincronizados.")


if __name__ == "__main__":
    main()
