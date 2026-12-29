# -*- coding: utf-8 -*-
"""
==============================================================================
J.A.R.V.I.S. UNIP — HUD FUTURISTA, ABERTURA, SOM SUTIL E ROBÔ TRABALHANDO
==============================================================================
Localização: ./mock_data/CENTRAL EAD – APLICATIVO\\projeto jarvis\\jarvis_hud.py

Componentes procedurais leves (tkinter + tk.Canvas + PIL + winsound):
- THEMES: tema UNIP Institucional Tech (Claro) e J.A.R.V.I.S. HUD Dark
- JarvisSoundFX: efeitos sonoros sutis assíncronos com controle MUTE persistente
- JarvisArcCanvas: núcleo orbital procedural animado (IDLE/WORKING/SUCCESS/ERROR/BOOT)
- JarvisSplashScreen: abertura sem bordas com telemetria real (BD, RBAC, ./mock_data/fechamento/ e ./mock_data/)
- JarvisRobotHUD: barra viva do robô trabalhando com frases bem-humoradas,
  equalizador espectral, scanner neural, pílulas clicáveis e Mini-HUD flutuante
- JarvisCommandPalette: paleta global de comandos rápidos (Ctrl+K) 100% RBAC
- Aprimorador de consoles (cores sintáticas, busca instantânea, cópia e exportação segura)
"""

from __future__ import annotations

import math
import os
import random
import threading
import time
import unicodedata
from datetime import datetime
from typing import Any, Callable, Dict, List, Optional, Tuple

import tkinter as tk
from tkinter import ttk, filedialog, messagebox

try:
    import winsound
except ImportError:
    winsound = None

try:
    from PIL import Image, ImageDraw, ImageTk
except ImportError:
    Image = None
    ImageDraw = None
    ImageTk = None


# ==============================================================================
# 1. PALETAS VISUAIS DE ALTO CONTRASTE (UNIP CLARO TECH & J.A.R.V.I.S. HUD DARK)
# ==============================================================================
THEMES: Dict[str, Dict[str, str]] = {
    "light": {
        "nome": "UNIP Institucional Tech",
        "icone_toggle": "🌌 HUD Dark",
        "header_bg": "#051B38",
        "header_fg": "#FFFFFF",
        "header_sub": "#7DD3FC",
        "accent_gold": "#FFED00",
        "accent_cyan": "#00C8E8",
        "accent_cyan_soft": "#3AB0C3",
        "accent_navy": "#07366A",
        "accent_green": "#10B981",
        "accent_amber": "#F59E0B",
        "accent_red": "#DC2626",
        "bg": "#EDF2F8",
        "card": "#FFFFFF",
        "card_alt": "#F8FAFC",
        "border": "#CBD5E1",
        "text": "#0F172A",
        "muted": "#475569",
        "sidebar_bg": "#E4ECF6",
        "sidebar_btn_bg": "#E4ECF6",
        "sidebar_btn_hover": "#D1E0F3",
        "sidebar_btn_fg": "#0F172A",
        "sidebar_active_bg": "#07366A",
        "sidebar_active_fg": "#FFED00",
        "entry_bg": "#FFFFFF",
        "entry_fg": "#0F172A",
        "tree_bg": "#FFFFFF",
        "tree_fg": "#0F172A",
        "tree_head_bg": "#07366A",
        "tree_head_fg": "#FFFFFF",
        "tree_sel_bg": "#0284C7",
        "console_bg": "#081426",
        "console_fg": "#DCEEFF",
        "console_ts": "#6495B8",
        "console_ok": "#34D399",
        "console_warn": "#FBBF24",
        "console_err": "#F87171",
        "console_info": "#38BDF8",
        "hud_dock_bg": "#061933",
        "hud_dock_border": "#0E3F73",
        "hud_dock_fg": "#E6F4FF",
        "hud_dock_muted": "#8CB8D9",
    },
    "dark": {
        "nome": "J.A.R.V.I.S. HUD Dark",
        "icone_toggle": "☀️ UNIP Claro",
        "header_bg": "#030D1C",
        "header_fg": "#F0F9FF",
        "header_sub": "#5CE1FF",
        "accent_gold": "#FFED00",
        "accent_cyan": "#00E5FF",
        "accent_cyan_soft": "#22B8CF",
        "accent_navy": "#0A3A70",
        "accent_green": "#10B981",
        "accent_amber": "#F59E0B",
        "accent_red": "#EF4444",
        "bg": "#061224",
        "card": "#0B1D36",
        "card_alt": "#0F2646",
        "border": "#1B4270",
        "text": "#E8F4FF",
        "muted": "#8CB3D9",
        "sidebar_bg": "#07162B",
        "sidebar_btn_bg": "#07162B",
        "sidebar_btn_hover": "#102B4F",
        "sidebar_btn_fg": "#D2E8FF",
        "sidebar_active_bg": "#0D3566",
        "sidebar_active_fg": "#FFED00",
        "entry_bg": "#0D223F",
        "entry_fg": "#F0F9FF",
        "tree_bg": "#09182E",
        "tree_fg": "#E8F4FF",
        "tree_head_bg": "#0D2E59",
        "tree_head_fg": "#FFED00",
        "tree_sel_bg": "#0088A8",
        "console_bg": "#040C18",
        "console_fg": "#DCF0FF",
        "console_ts": "#5C89B0",
        "console_ok": "#34D399",
        "console_warn": "#FCD34D",
        "console_err": "#FB7185",
        "console_info": "#38BDF8",
        "hud_dock_bg": "#040F20",
        "hud_dock_border": "#0099B8",
        "hud_dock_fg": "#E8F7FF",
        "hud_dock_muted": "#7EC8E3",
    },
}


# ==============================================================================
# 2. FRASES CURTAS & BEM-HUMORADAS DO ROBÔ (ESTILO J.A.R.V.I.S. CORPORATIVO)
# ==============================================================================
FRASES_ROBO: Dict[str, List[str]] = {
    "IDLE": [
        "Sistemas calibrados. Aguardando suas ordens, chefe.",
        "Tudo em ordem no financeiro UNIP. Pronto para acelerar.",
        "Núcleo em repouso elegante — pressione Ctrl+K para voar.",
    ],
    "extrator": [
        "Escaneando notas e carimbando PDFs — sem amassar nenhuma folha.",
        "OCR em modo águia: caçando CNPJs escondidos nos anexos.",
        "Spooler e Outlook sincronizados. Deixa a papelada comigo.",
    ],
    "protheus": [
        "Operando Protheus 02.9.0006 via CDP — planilha 100% intocada.",
        "Lançando restituições com precisão cirúrgica e LGPD ativa.",
        "Checkpoint armado. Se piscar, eu continuo exatamente de onde parei.",
    ],
    "cartao": [
        "Modo fantasma (ghost) ligado: navegador invisível, resultado bem visível.",
        "Garimpando comprovantes de cartão com pdfplumber em alta rotação.",
    ],
    "pix": [
        "Alinhando fórmulas STEC/STRAD — até o Excel está aplaudindo.",
        "Conciliando linhas PIX sem perder um centavo de vista.",
    ],
    "repasse": [
        "Lendo Repasse Anual em modo READ-ONLY — zero risco para a rede.",
        "Auditando competências e caçando alertas de NF zerada.",
    ],
    "hub": [
        "Varrendo ./mock_data/fechamento/ e ./mock_data/ em modo somente leitura — tudo catalogado.",
        "Mapeando pastas financeiras em velocidade de cruzeiro.",
    ],
    "lyceum": [
        "Consultando RA × Polo no Lyceum — sem fila na secretaria.",
        "Mapeando polos dos alunos em ritmo acelerado.",
    ],
    "cnpj": [
        "Consultando ReceitaWS — conferindo se cada polo está nos trinques.",
        "Atualizando base cadastral com calma e respeito ao rate-limit.",
    ],
    "jarvis_ia": [
        "Motor 100% offline pensando — nem a internet precisa estar acordada.",
        "Cruzando cache de redes e planilhas sob guarda do RBAC.",
    ],
    "radar": [
        "Varrendo anomalias, quarentenas WARNING e saúde das unidades MOCK_DATA.",
        "Radar ativo: nenhum PDF perdido escapa da varredura.",
    ],
    "SUCCESS": [
        "Missão cumprida sem um arranhão.",
        "Operação concluída com precisão de relógio suíço.",
        "Tudo finalizado e auditado. Próxima missão?",
    ],
    "ERROR": [
        "Detectei uma turbulência — confira os detalhes no console.",
        "Ops, encontramos um obstáculo na rota. Logs prontos para inspeção.",
    ],
}


def normalizar_busca(texto: str) -> str:
    txt = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in txt if not unicodedata.combining(c)).lower().strip()


def carregar_logo_tk(logo_path: Optional[str], size: int, circular: bool = True) -> Optional[Any]:
    if not logo_path or not os.path.isfile(logo_path) or Image is None or ImageTk is None:
        return None
    try:
        img = Image.open(logo_path).convert("RGBA")
        img = img.resize((size, size), Image.Resampling.LANCZOS)
        if circular and ImageDraw is not None:
            mask = Image.new("L", (size, size), 0)
            draw = ImageDraw.Draw(mask)
            draw.ellipse((1, 1, size - 2, size - 2), fill=255)
            out = Image.new("RGBA", (size, size), (0, 0, 0, 0))
            out.paste(img, (0, 0), mask)
            img = out
        return ImageTk.PhotoImage(img)
    except Exception:
        return None


# ==============================================================================
# 3. EFEITOS SONOROS SUTIS COM BOTÃO MUTE (ZERO TRAVAMENTO / THREAD DAEMON)
# ==============================================================================
class JarvisSoundFX:
    """Tons futuristas ultracurtos via winsound (Windows), totalmente assíncronos e mutáveis."""

    SEQUENCIAS: Dict[str, List[Tuple[int, int]]] = {
        "boot": [(587, 45), (880, 55)],
        "login": [(659, 45), (988, 65)],
        "start": [(523, 40), (784, 55)],
        "success": [(659, 45), (880, 45), (1175, 70)],
        "error": [(330, 75), (247, 95)],
        "click": [(920, 22)],
    }

    def __init__(self, muted: bool = False):
        self.muted = bool(muted)
        self._lock = threading.Lock()
        self._last_play = 0.0

    def set_muted(self, muted: bool) -> None:
        self.muted = bool(muted)

    def toggle_mute(self) -> bool:
        self.muted = not self.muted
        return self.muted

    def play(self, efeito: str) -> None:
        if self.muted or winsound is None:
            return
        now = time.monotonic()
        with self._lock:
            if now - self._last_play < 0.18:
                return
            self._last_play = now
        notas = self.SEQUENCIAS.get(efeito)
        if not notas:
            return

        def _worker():
            try:
                for freq, dur in notas:
                    if self.muted:
                        break
                    winsound.Beep(int(freq), int(dur))
            except Exception:
                pass

        threading.Thread(target=_worker, daemon=True, name="Jarvis-SFX").start()


# ==============================================================================
# 4. NÚCLEO ORBITAL PROCEDURAL ANIMADO (IDLE / WORKING / SUCCESS / ERROR / BOOT)
# ==============================================================================
class JarvisArcCanvas(tk.Canvas):
    """Núcleo HUD procedural leve em tk.Canvas, reativo em tempo real ao estado."""

    def __init__(
        self,
        parent,
        size: int = 56,
        bg: str = "#051B38",
        logo_path: Optional[str] = None,
        show_logo: bool = True,
        mode: str = "IDLE",
        **kwargs,
    ):
        super().__init__(
            parent, width=size, height=size, bg=bg,
            highlightthickness=0, bd=0, **kwargs,
        )
        self._size = size
        self._bg = bg
        self._mode = mode.upper()
        self._angle = 0.0
        self._pulse = 0.0
        self._alive = True
        self._after_id = None
        self._logo_photo = None
        ratio = 0.62 if size >= 110 else 0.66
        if show_logo and logo_path:
            self._logo_photo = carregar_logo_tk(logo_path, max(16, int(size * ratio)), circular=True)
        self.bind("<Destroy>", self._on_destroy)
        self._tick()

    def set_mode(self, mode: str) -> None:
        self._mode = str(mode or "IDLE").upper()

    def set_bg_color(self, bg: str) -> None:
        self._bg = bg
        try:
            self.configure(bg=bg)
        except tk.TclError:
            pass

    def _on_destroy(self, _event=None) -> None:
        self._alive = False
        if self._after_id is not None:
            try:
                self.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None

    def _tick(self) -> None:
        if not self._alive:
            return
        try:
            if not self.winfo_exists():
                self._alive = False
                return
            speeds = {"IDLE": 1.3, "WORKING": 6.4, "BOOT": 4.8, "SUCCESS": 2.8, "ERROR": 4.2}
            self._angle = (self._angle + speeds.get(self._mode, 1.5)) % 360.0
            self._pulse = (self._pulse + (0.20 if self._mode in ("WORKING", "ERROR") else 0.08)) % (2 * math.pi)
            self._render()
            delay = 36 if self._mode in ("WORKING", "BOOT", "ERROR") else 72
            self._after_id = self.after(delay, self._tick)
        except tk.TclError:
            self._alive = False

    def _render(self) -> None:
        self.delete("all")
        s = self._size
        cx = cy = s / 2.0
        pad = max(2.0, s * 0.04)

        pal = {
            "WORKING": ("#00E5FF", "#FFED00", "#38BDF8", "#FFED00"),
            "SUCCESS": ("#10B981", "#34D399", "#6EE7B7", "#10B981"),
            "ERROR": ("#EF4444", "#F59E0B", "#FCA5A5", "#EF4444"),
            "BOOT": ("#00E5FF", "#F5C542", "#7DD3FC", "#00E5FF"),
            "IDLE": ("#3AB0C3", "#F5C542", "#1B5E8A", "#3AB0C3"),
        }
        c_outer, c_mid, c_inner, c_tick = pal.get(self._mode, pal["IDLE"])

        r1 = cx - pad
        self.create_oval(
            cx - r1, cy - r1, cx + r1, cy + r1,
            outline="#10365C", width=max(1.0, s * 0.018),
        )

        w_arc = max(1.6, s * 0.032)
        ext1 = 76 if self._mode == "WORKING" else 58
        for offset in (0, 120, 240):
            self.create_arc(
                cx - r1, cy - r1, cx + r1, cy + r1,
                start=(self._angle + offset) % 360, extent=ext1,
                style="arc", outline=c_outer, width=w_arc,
            )

        r2 = r1 * 0.85
        w_mid = max(1.4, s * 0.026)
        ext2 = 108 if self._mode == "WORKING" else 82
        for offset in (30, 210):
            self.create_arc(
                cx - r2, cy - r2, cx + r2, cy + r2,
                start=(-self._angle * 1.45 + offset) % 360, extent=ext2,
                style="arc", outline=c_mid, width=w_mid,
            )

        if s >= 90:
            n_ticks = 24
            r_t1, r_t2 = r1 * 0.90, r1 * 0.96
            for i in range(n_ticks):
                ang = math.radians(i * (360 / n_ticks) + self._angle * 0.25)
                x1, y1 = cx + r_t1 * math.cos(ang), cy + r_t1 * math.sin(ang)
                x2, y2 = cx + r_t2 * math.cos(ang), cy + r_t2 * math.sin(ang)
                self.create_line(
                    x1, y1, x2, y2,
                    fill=c_tick if i % 6 == 0 else "#1B4F78",
                    width=2 if i % 6 == 0 else 1,
                )

        pulse_k = 0.025 * math.sin(self._pulse)
        r3 = r1 * (0.71 + pulse_k)
        self.create_oval(
            cx - r3, cy - r3, cx + r3, cy + r3,
            outline=c_inner, width=max(1.0, s * 0.016),
        )

        if self._logo_photo is not None:
            self.create_image(cx, cy, image=self._logo_photo)
        else:
            r4 = r1 * 0.44
            self.create_oval(
                cx - r4, cy - r4, cx + r4, cy + r4,
                fill="#072244", outline=c_outer, width=1.5,
            )
            simbolo = "✓" if self._mode == "SUCCESS" else ("!" if self._mode == "ERROR" else "J")
            self.create_text(
                cx, cy, text=simbolo, fill=c_mid if self._mode == "IDLE" else c_outer,
                font=("Segoe UI", max(10, int(s * 0.28)), "bold"),
            )

        if self._mode in ("WORKING", "BOOT", "SUCCESS"):
            rad = math.radians(-self._angle * 2.1)
            px, py = cx + r2 * math.cos(rad), cy + r2 * math.sin(rad)
            dot = max(2.2, s * 0.036)
            self.create_oval(px - dot, py - dot, px + dot, py + dot, fill="#FFFFFF", outline=c_outer, width=1)


# ==============================================================================
# 5. ABERTURA TECNOLÓGICA (SPLASH SCREEN COM TELEMETRIA DE BOOT REAL)
# ==============================================================================
class JarvisSplashScreen:
    """
    Splash borderless com núcleo procedural animado e telemetria real de boot:
    banco SQLite, permissões RBAC, conectividade ./mock_data/fechamento/ e ./mock_data/ e módulos principais.
    """

    def __init__(
        self,
        root: tk.Tk,
        logo_path: Optional[str],
        init_task: Callable[[Callable[[str, int, Optional[Dict[str, str]]], None]], Any],
        on_complete: Callable[[Any], None],
        sound_fx: Optional[JarvisSoundFX] = None,
        min_duration_ms: int = 2100,
    ):
        self.root = root
        self.init_task = init_task
        self.on_complete = on_complete
        self.sound_fx = sound_fx
        self.min_duration_ms = min_duration_ms
        self._start_ts = time.monotonic()
        self._init_done = False
        self._init_result: Any = None
        self._finished = False
        self._target_pct = 10.0
        self._shown_pct = 0.0
        self._alpha = 0.0
        self._status_msg = "Iniciando sequência de boot J.A.R.V.I.S. UNIP..."
        self._boot_lines: List[str] = ["[BOOT] Inicializando núcleo visual HUD..."]
        self._badges_estado: Dict[str, Tuple[str, str]] = {
            "db": ("DB SQLite: ...", "#7CA8CC"),
            "rbac": ("RBAC: ...", "#7CA8CC"),
            "z": ("Rede ./mock_data/: ...", "#7CA8CC"),
            "y": ("Rede ./mock_data/fechamento/: ...", "#7CA8CC"),
        }

        self.win = tk.Toplevel(self.root)
        self.win.overrideredirect(True)
        self.win.configure(bg="#030B17")
        try:
            self.win.attributes("-topmost", True)
            self.win.attributes("-alpha", 0.0)
        except tk.TclError:
            pass

        w, h = 680, 450
        sw, sh = self.win.winfo_screenwidth(), self.win.winfo_screenheight()
        self.win.geometry(f"{w}x{h}+{(sw - w) // 2}+{(sh - h) // 2}")

        self.bg_canvas = tk.Canvas(self.win, width=w, height=h, bg="#030B17", highlightthickness=0, bd=0)
        self.bg_canvas.place(x=0, y=0, width=w, height=h)
        self._desenhar_moldura_hud(w, h)

        self.arc = JarvisArcCanvas(
            self.win, size=168, bg="#030B17", logo_path=logo_path, show_logo=True, mode="BOOT"
        )
        self.arc.place(relx=0.5, y=116, anchor="center")

        tk.Label(
            self.win, text="J.A.R.V.I.S.  UNIP",
            font=("Segoe UI", 22, "bold"), bg="#030B17", fg="#EBF8FF"
        ).place(relx=0.5, y=220, anchor="center")

        tk.Label(
            self.win, text="CENTRAL FINANCEIRA CORPORATIVA  •  SISTEMA INTEGRADO",
            font=("Segoe UI", 9, "bold"), bg="#030B17", fg="#00E5FF"
        ).place(relx=0.5, y=246, anchor="center")

        # Badges reais de telemetria (DB, RBAC, ./mock_data/, ./mock_data/fechamento/)
        frm_badges = tk.Frame(self.win, bg="#030B17")
        frm_badges.place(relx=0.5, y=274, anchor="center")
        self._lbl_badges: Dict[str, tk.Label] = {}
        for chave in ("db", "rbac", "z", "y"):
            txt0, fg0 = self._badges_estado[chave]
            lbl = tk.Label(
                frm_badges, text=txt0, font=("Consolas", 8, "bold"),
                bg="#071B33", fg=fg0, padx=8, pady=3,
                highlightbackground="#13426B", highlightthickness=1
            )
            lbl.pack(side="left", padx=4)
            self._lbl_badges[chave] = lbl

        self.bar_canvas = tk.Canvas(
            self.win, width=520, height=10, bg="#071B33",
            highlightthickness=1, highlightbackground="#13426B", bd=0
        )
        self.bar_canvas.place(relx=0.5, y=308, anchor="center")

        self.lbl_status = tk.Label(
            self.win, text=self._status_msg,
            font=("Consolas", 9, "bold"), bg="#030B17", fg="#FFED00"
        )
        self.lbl_status.place(relx=0.5, y=332, anchor="center")

        self.lbl_log = tk.Label(
            self.win, text="", font=("Consolas", 8), bg="#030B17",
            fg="#7CB3D9", justify="left", anchor="nw"
        )
        self.lbl_log.place(x=80, y=348, width=520, height=62)

        tk.Label(
            self.win, text="Clique ou pressione ESC para avançar assim que pronto  •  HUD vNEXT",
            font=("Segoe UI", 8), bg="#030B17", fg="#4B7296"
        ).place(relx=0.5, y=428, anchor="center")

        self.win.bind("<Button-1>", lambda _e: self._tentar_pular())
        self.win.bind("<Escape>", lambda _e: self._tentar_pular())
        self.win.focus_force()

        if self.sound_fx is not None:
            self.sound_fx.play("boot")

        threading.Thread(target=self._run_init, daemon=True, name="Jarvis-Boot").start()
        self._animar()

    def _desenhar_moldura_hud(self, w: int, h: int) -> None:
        c = self.bg_canvas
        for gx in range(0, w, 34):
            c.create_line(gx, 0, gx, h, fill="#07162B", width=1)
        for gy in range(0, h, 30):
            c.create_line(0, gy, w, gy, fill="#07162B", width=1)
        c.create_rectangle(2, 2, w - 3, h - 3, outline="#0D3B66", width=1)
        L = 28
        for (x0, y0, dx, dy, cor) in [
            (10, 10, L, L, "#00E5FF"),
            (w - 10, 10, -L, L, "#FFED00"),
            (10, h - 10, L, -L, "#FFED00"),
            (w - 10, h - 10, -L, -L, "#00E5FF"),
        ]:
            c.create_line(x0, y0, x0 + dx, y0, fill=cor, width=3)
            c.create_line(x0, y0, x0, y0 + dy, fill=cor, width=3)
        c.create_text(28, 22, text="SYS // UNIP-EAD • BOOT TELEMETRY", anchor="w", fill="#2C699A", font=("Consolas", 8, "bold"))
        c.create_text(w - 28, 22, text="READ-ONLY SAFE • AUDIT ON", anchor="e", fill="#2C699A", font=("Consolas", 8, "bold"))

    def _report_progress(self, msg: str, pct: int, badges: Optional[Dict[str, Tuple[str, str]]] = None) -> None:
        def _upd():
            self._status_msg = msg
            self._target_pct = max(self._target_pct, float(min(100, pct)))
            self._boot_lines.append(f"[OK] {msg}")
            self._boot_lines = self._boot_lines[-4:]
            if badges:
                for k, (txt, cor) in badges.items():
                    if k in self._lbl_badges:
                        try:
                            self._lbl_badges[k].config(text=txt, fg=cor)
                        except tk.TclError:
                            pass
        try:
            self.root.after(0, _upd)
        except tk.TclError:
            pass

    def _run_init(self) -> None:
        try:
            res = self.init_task(self._report_progress)
            self._init_result = res
        except Exception as exc:
            self._init_result = {"error": exc}
        finally:
            self._report_progress("Telemetria validada. Abrindo portal de acesso...", 100, None)
            self._init_done = True

    def _tentar_pular(self) -> None:
        if self._init_done and not self._finished:
            self._shown_pct = 100.0
            self._encerrar()

    def _animar(self) -> None:
        if self._finished:
            return
        try:
            if not self.win.winfo_exists():
                return
            if self._alpha < 0.98:
                self._alpha = min(0.98, self._alpha + 0.09)
                try:
                    self.win.attributes("-alpha", self._alpha)
                except tk.TclError:
                    pass

            elapsed_ms = (time.monotonic() - self._start_ts) * 1000.0
            min_ratio = min(92.0, (elapsed_ms / max(1, self.min_duration_ms)) * 92.0)
            alvo = 100.0 if (self._init_done and elapsed_ms >= self.min_duration_ms) else max(self._target_pct, min_ratio)
            if not self._init_done:
                alvo = min(alvo, 94.0)
            self._shown_pct += (alvo - self._shown_pct) * 0.22
            if abs(alvo - self._shown_pct) < 0.6:
                self._shown_pct = alvo

            self.bar_canvas.delete("all")
            fill_w = int(520 * (self._shown_pct / 100.0))
            if fill_w > 0:
                self.bar_canvas.create_rectangle(0, 0, fill_w, 10, fill="#00D9FF", outline="")
                if fill_w > 12:
                    self.bar_canvas.create_rectangle(fill_w - 10, 0, fill_w, 10, fill="#FFED00", outline="")

            self.lbl_status.config(text=f"{self._status_msg}  [{int(self._shown_pct)}%]")
            self.lbl_log.config(text="\n".join(self._boot_lines))

            if self._init_done and elapsed_ms >= self.min_duration_ms and self._shown_pct >= 99.0:
                self._encerrar()
                return

            self.win.after(30, self._animar)
        except tk.TclError:
            pass

    def _encerrar(self) -> None:
        if self._finished:
            return
        self._finished = True

        def _fade_out(a: float) -> None:
            try:
                if not self.win.winfo_exists():
                    self.on_complete(self._init_result)
                    return
                if a <= 0.08:
                    self.win.destroy()
                    self.on_complete(self._init_result)
                    return
                self.win.attributes("-alpha", a)
                self.win.after(18, lambda: _fade_out(a - 0.14))
            except tk.TclError:
                try:
                    self.win.destroy()
                except Exception:
                    pass
                self.on_complete(self._init_result)

        _fade_out(self._alpha)


# ==============================================================================
# 6. MONITOR VIVO DO ROBÔ TRABALHANDO (IDLE/WORKING/SUCCESS/ERROR + MINI-HUD)
# ==============================================================================
class JarvisRobotHUD:
    """
    Widget vivo do robô/núcleo reagindo em tempo real nos 4 estados:
    IDLE, WORKING, SUCCESS, ERROR — com frases bem-humoradas, equalizador,
    cronômetro, pílulas clicáveis e Mini-HUD flutuante Always-on-Top.
    """

    ROBOT_SPECS = [
        ("extrator", "🖨️ EXTRATOR NF", "Extrator de Notas"),
        ("protheus", "💰 PROTHEUS", "Restituição Alunos"),
        ("cartao", "💳 BAIXA CARTÃO", "Tratamento Baixa Cartão"),
        ("pix", "💸 CONC. PIX", "Conciliação PIX"),
        ("lyceum", "🎓 LYCEUM", "Lyceum (RA x Polo)"),
        ("cnpj", "🔄 ATUALIZ. CNPJ", "Atualizador CNPJ"),
        ("repasse", "📊 REPASSE", "Repasse Anual"),
        ("hub", "🏦 HUB LOTE", "Hub Financeiro"),
        ("jarvis_ia", "🤖 JARVIS IA", "JARVIS IA"),
        ("radar", "📡 RADAR", "Radar de Anomalias"),
    ]

    def __init__(self, app_gui: Any, parent: tk.Widget, logo_path: Optional[str], sound_fx: Optional[JarvisSoundFX] = None):
        self.app = app_gui
        self.parent = parent
        self.logo_path = logo_path
        self.sound_fx = sound_fx
        self._alive = True
        self._after_id = None
        self._start_times: Dict[str, float] = {}
        self._estado_override: Optional[str] = None  # "SUCCESS" | "ERROR"
        self._estado_override_until: float = 0.0
        self._last_phrase: str = random.choice(FRASES_ROBO["IDLE"])
        self._last_phrase_ts: float = time.monotonic()
        self._last_event_text: str = self._last_phrase
        self._pulse_energy: float = 0.0
        self._bars = [0.15] * 12
        self._scan_pos = 0.0
        self._last_active_keys: Tuple[str, ...] = ()
        self._teve_erro_na_execucao: bool = False
        self._session_events: List[Dict[str, str]] = []
        self._session_counts: Dict[str, int] = {"total": 0, "ok": 0, "warn": 0, "err": 0}
        self._mini_win: Optional[tk.Toplevel] = None
        self._mini_arc: Optional[JarvisArcCanvas] = None
        self._mini_lbl_title: Optional[tk.Label] = None
        self._mini_lbl_msg: Optional[tk.Label] = None
        self._mini_eq: Optional[tk.Canvas] = None

        t = self._theme()
        self.frame = tk.Frame(
            parent, bg=t["hud_dock_bg"], height=60,
            highlightbackground=t["hud_dock_border"], highlightthickness=1
        )
        self.frame.pack(fill="x", pady=(0, 6))
        self.frame.pack_propagate(False)

        self.arc = JarvisArcCanvas(
            self.frame, size=46, bg=t["hud_dock_bg"],
            logo_path=logo_path, show_logo=False, mode="IDLE"
        )
        self.arc.pack(side="left", padx=(10, 8), pady=6)

        self.eq_canvas = tk.Canvas(
            self.frame, width=78, height=40, bg=t["hud_dock_bg"],
            highlightthickness=0, bd=0
        )
        self.eq_canvas.pack(side="left", padx=(0, 10), pady=9)

        self.center = tk.Frame(self.frame, bg=t["hud_dock_bg"])
        self.center.pack(side="left", fill="both", expand=True, pady=4)

        self.row_top = tk.Frame(self.center, bg=t["hud_dock_bg"])
        self.row_top.pack(fill="x")

        self.lbl_estado = tk.Label(
            self.row_top, text="● IDLE  •  J.A.R.V.I.S. CORE PRONTO",
            font=("Segoe UI", 9, "bold"), bg=t["hud_dock_bg"], fg="#38BDF8"
        )
        self.lbl_estado.pack(side="left")

        self.frame_pills = tk.Frame(self.row_top, bg=t["hud_dock_bg"])
        self.frame_pills.pack(side="left", padx=(10, 0))

        self.lbl_timer = tk.Label(
            self.row_top, text="", font=("Consolas", 9, "bold"),
            bg=t["hud_dock_bg"], fg="#FFED00"
        )
        self.lbl_timer.pack(side="right", padx=(6, 4))

        self.lbl_feed = tk.Label(
            self.center, text=self._last_event_text,
            font=("Consolas", 8), bg=t["hud_dock_bg"], fg=t["hud_dock_muted"],
            anchor="w"
        )
        self.lbl_feed.pack(fill="x", pady=(1, 2))

        self.scan_canvas = tk.Canvas(
            self.center, height=3, bg="#0E2747", highlightthickness=0, bd=0
        )
        self.scan_canvas.pack(fill="x")

        self.right = tk.Frame(self.frame, bg=t["hud_dock_bg"])
        self.right.pack(side="right", padx=(8, 10), pady=9)

        self.btn_cmd = tk.Button(
            self.right, text="⌘ Comandos (Ctrl+K)",
            command=lambda: self.app.abrir_paleta_comandos(),
            font=("Segoe UI", 8, "bold"), bg="#0E3460", fg="#E6F4FF",
            activebackground="#00A8CC", activeforeground="#FFFFFF",
            relief="flat", cursor="hand2", padx=10, pady=5
        )
        self.btn_cmd.pack(side="left", padx=(0, 6))

        self.btn_mini = tk.Button(
            self.right, text="📌 Mini-HUD",
            command=self.toggle_mini_hud,
            font=("Segoe UI", 8, "bold"), bg="#0E3460", fg="#FFED00",
            activebackground="#00A8CC", activeforeground="#FFFFFF",
            relief="flat", cursor="hand2", padx=10, pady=5
        )
        self.btn_mini.pack(side="left")

        self.frame.bind("<Destroy>", self._on_destroy)
        self._loop()

    def _theme(self) -> Dict[str, str]:
        return THEMES.get(getattr(self.app, "tema_atual", "light"), THEMES["light"])

    def aplicar_tema(self) -> None:
        t = self._theme()
        bg = t["hud_dock_bg"]
        try:
            self.frame.configure(bg=bg, highlightbackground=t["hud_dock_border"])
            for w in (self.center, self.row_top, self.frame_pills, self.right):
                w.configure(bg=bg)
            self.arc.set_bg_color(bg)
            self.eq_canvas.configure(bg=bg)
            self.lbl_estado.configure(bg=bg)
            self.lbl_timer.configure(bg=bg)
            self.lbl_feed.configure(bg=bg, fg=t["hud_dock_muted"])
        except tk.TclError:
            pass

    def notificar_estado(self, estado: str, canal: str = "", detalhe: str = "") -> None:
        """Permite sinalizar explicitamente SUCCESS ou ERROR com frase bem-humorada e som sutil."""
        est = estado.upper()
        if est in ("SUCCESS", "ERROR"):
            self._estado_override = est
            self._estado_override_until = time.monotonic() + 6.5
            frase = random.choice(FRASES_ROBO[est])
            self._last_event_text = f"{frase}  —  {detalhe[:85]}" if detalhe else frase
            self._pulse_energy = 1.0
            if self.sound_fx is not None:
                self.sound_fx.play("success" if est == "SUCCESS" else "error")

    def registrar_atividade(self, canal: str, mensagem: str) -> None:
        txt = " ".join(str(mensagem or "").split())
        if not txt:
            return
        self._last_event_text = txt[:140]
        self._pulse_energy = 1.0
        low = txt.lower()
        nivel = "INFO"
        if any(k in txt for k in ("❌", "ERRO", "FALHA")) or "erro:" in low:
            nivel = "ERROR"
            self._teve_erro_na_execucao = True
            self._session_counts["err"] += 1
        elif any(k in txt for k in ("⚠️", "ALERTA", "AVISO", "WARNING")):
            nivel = "WARN"
            self._session_counts["warn"] += 1
        elif any(k in txt for k in ("✅", "SUCESSO", "CONCLUÍDO", "CONCLUIDO", "IMPRESSO")):
            nivel = "OK"
            self._session_counts["ok"] += 1
        self._session_counts["total"] += 1
        self._session_events.append({
            "ts": datetime.now().strftime("%H:%M:%S"),
            "canal": canal or "sistema",
            "nivel": nivel,
            "msg": txt[:240],
        })
        if len(self._session_events) > 400:
            self._session_events = self._session_events[-400:]

    def obter_eventos_sessao(self) -> Tuple[List[Dict[str, str]], Dict[str, int]]:
        return list(self._session_events), dict(self._session_counts)

    def detectar_robos_ativos(self) -> List[Tuple[str, str, str]]:
        ativos: List[Tuple[str, str, str]] = []
        st = self.app.state
        checks = {
            "extrator": bool(getattr(st, "executando", False)),
            "protheus": bool(getattr(self.app, "_protheus_rest_em_execucao", False)),
            "cartao": bool(getattr(self.app, "_cartao_em_execucao", False)),
            "pix": bool(getattr(self.app, "_pix_em_execucao", False)),
            "lyceum": bool(getattr(st, "executando_lyceum", False)),
            "cnpj": bool(getattr(st, "executando_atualizacao_cnpj", False)),
            "repasse": bool(getattr(self.app, "_repasse_em_execucao", False)),
            "hub": bool(getattr(self.app, "_hub_em_execucao", False)),
            "jarvis_ia": bool(getattr(self.app, "_jarvis_ia_em_execucao", False)),
            "radar": bool(getattr(self.app, "_radar_em_execucao", False)),
        }
        for key, label, tab_hint in self.ROBOT_SPECS:
            if checks.get(key):
                ativos.append((key, label, tab_hint))
        return ativos

    def _focar_aba_robo(self, tab_hint: str) -> None:
        try:
            for tid in self.app.notebook.tabs():
                if tab_hint.lower() in self.app.notebook.tab(tid, "text").lower():
                    self.app._selecionar_aba_sidebar(tid)
                    break
        except Exception:
            pass

    def _atualizar_pilulas(self, ativos: List[Tuple[str, str, str]]) -> None:
        keys = tuple(k for k, _, _ in ativos)
        if keys == self._last_active_keys:
            return

        # Transição de início / término automático com som e estado SUCCESS/ERROR
        tinha_ativos = bool(self._last_active_keys)
        tem_ativos = bool(keys)
        if not tinha_ativos and tem_ativos:
            self._teve_erro_na_execucao = False
            self._estado_override = None
            primeiro = keys[0]
            self._last_phrase = random.choice(FRASES_ROBO.get(primeiro, FRASES_ROBO["IDLE"]))
            self._last_event_text = self._last_phrase
            if self.sound_fx is not None:
                self.sound_fx.play("start")
        elif tinha_ativos and not tem_ativos:
            self.notificar_estado("ERROR" if self._teve_erro_na_execucao else "SUCCESS")
            self._teve_erro_na_execucao = False

        self._last_active_keys = keys
        for w in self.frame_pills.winfo_children():
            w.destroy()
        for key, label, tab_hint in ativos:
            b = tk.Button(
                self.frame_pills, text=label,
                command=lambda th=tab_hint: self._focar_aba_robo(th),
                font=("Segoe UI", 7, "bold"), bg="#00A8CC", fg="#031224",
                activebackground="#FFED00", activeforeground="#031224",
                relief="flat", cursor="hand2", padx=7, pady=1
            )
            b.pack(side="left", padx=2)
        if hasattr(self.app, "_atualizar_indicadores_sidebar_robos"):
            self.app._atualizar_indicadores_sidebar_robos(set(keys))
        if hasattr(self.app, "lbl_header_motores"):
            try:
                if ativos:
                    self.app.lbl_header_motores.config(
                        text=f"⚡ WORKING • {len(ativos)} ROBÔ(S) ATIVO(S)", fg="#FFED00"
                    )
                else:
                    self.app.lbl_header_motores.config(
                        text="● IDLE • MOTORES EM PRONTIDÃO", fg="#5CE1FF"
                    )
            except tk.TclError:
                pass

    def _desenhar_equalizador(self, canvas: tk.Canvas, modo: str, w: int, h: int) -> None:
        canvas.delete("all")
        n = len(self._bars)
        gap = 2
        bw = max(3, (w - (n - 1) * gap) // n)
        ativo = (modo == "WORKING")
        for i in range(n):
            target = (
                random.uniform(0.30, 0.96) * (0.65 + 0.35 * self._pulse_energy)
                if ativo
                else (0.42 if modo == "SUCCESS" else (0.50 if modo == "ERROR" else 0.14 + 0.07 * math.sin(time.monotonic() * 2.0 + i * 0.6)))
            )
            self._bars[i] = self._bars[i] * 0.55 + target * 0.45
            bh = max(3, int(self._bars[i] * (h - 4)))
            x0 = i * (bw + gap)
            y0 = h - bh - 2
            if modo == "ERROR":
                cor = "#EF4444" if i % 2 == 0 else "#F59E0B"
            elif modo == "SUCCESS":
                cor = "#10B981" if i % 2 == 0 else "#34D399"
            elif ativo:
                cor = "#FFED00" if self._bars[i] > 0.72 else "#00E5FF"
            else:
                cor = "#1C4F78"
            canvas.create_rectangle(x0, y0, x0 + bw, h - 2, fill=cor, outline="")

    def _desenhar_scanner(self, modo: str) -> None:
        c = self.scan_canvas
        c.delete("all")
        w = max(120, c.winfo_width())
        if modo == "IDLE":
            c.create_line(0, 1, w, 1, fill="#11355C", width=2)
            return
        if modo == "SUCCESS":
            c.create_rectangle(0, 0, w, 3, fill="#10B981", outline="")
            return
        if modo == "ERROR":
            c.create_rectangle(0, 0, w, 3, fill="#EF4444", outline="")
            return
        self._scan_pos = (self._scan_pos + 0.048) % 2.0
        pos = self._scan_pos if self._scan_pos <= 1.0 else (2.0 - self._scan_pos)
        seg = max(60, int(w * 0.25))
        x0 = int(pos * (w - seg))
        c.create_rectangle(0, 0, w, 3, fill="#0A2342", outline="")
        c.create_rectangle(x0, 0, x0 + seg, 3, fill="#00E5FF", outline="")
        c.create_rectangle(x0 + seg // 3, 0, x0 + (2 * seg) // 3, 3, fill="#FFED00", outline="")

    def _loop(self) -> None:
        if not self._alive:
            return
        try:
            if not self.frame.winfo_exists():
                self._alive = False
                return

            ativos = self.detectar_robos_ativos()
            now = time.monotonic()
            ativos_keys = {k for k, _, _ in ativos}
            for k in list(self._start_times.keys()):
                if k not in ativos_keys:
                    del self._start_times[k]
            for k in ativos_keys:
                if k not in self._start_times:
                    self._start_times[k] = now

            self._atualizar_pilulas(ativos)

            if ativos:
                modo = "WORKING"
                # Rotaciona frase bem-humorada a cada 14s se não houver log novo recente
                if now - self._last_phrase_ts > 14.0 and self._pulse_energy < 0.05:
                    self._last_phrase_ts = now
                    self._last_event_text = random.choice(FRASES_ROBO.get(ativos[0][0], FRASES_ROBO["IDLE"]))
            elif self._estado_override and now < self._estado_override_until:
                modo = self._estado_override
            else:
                self._estado_override = None
                modo = "IDLE"

            self.arc.set_mode(modo)
            if hasattr(self.app, "header_arc") and self.app.header_arc is not None:
                self.app.header_arc.set_mode(modo)

            t = self._theme()
            borda_cor = {"WORKING": "#00E5FF", "SUCCESS": "#10B981", "ERROR": "#EF4444"}.get(modo, t["hud_dock_border"])
            self.frame.configure(highlightbackground=borda_cor)

            if modo == "WORKING":
                decorrido = int(now - min(self._start_times.values()))
                mm, ss = divmod(decorrido, 60)
                hh, mm = divmod(mm, 60)
                tempo_str = f"{hh:02d}:{mm:02d}:{ss:02d}" if hh else f"{mm:02d}:{ss:02d}"
                self.lbl_estado.config(text="⚡ WORKING  •  ROBÔ EM AÇÃO:", fg="#FFED00")
                self.lbl_timer.config(text=f"⏱ {tempo_str}")
            elif modo == "SUCCESS":
                self.lbl_estado.config(text="✅ SUCCESS  •  OPERAÇÃO CONCLUÍDA", fg="#34D399")
                self.lbl_timer.config(text="")
            elif modo == "ERROR":
                self.lbl_estado.config(text="⚠️ ERROR  •  ATENÇÃO NO PROCESSO", fg="#F87171")
                self.lbl_timer.config(text="")
            else:
                self.lbl_estado.config(text="● IDLE  •  J.A.R.V.I.S. CORE PRONTO", fg="#38BDF8")
                self.lbl_timer.config(text="")

            self.lbl_feed.config(text=self._last_event_text)
            self._pulse_energy = max(0.0, self._pulse_energy - 0.08)
            self._desenhar_equalizador(self.eq_canvas, modo, 78, 40)
            self._desenhar_scanner(modo)

            if self._mini_win is not None and self._mini_win.winfo_exists():
                if self._mini_arc:
                    self._mini_arc.set_mode(modo)
                if self._mini_lbl_title:
                    if modo == "WORKING":
                        nomes = " • ".join(lbl for _, lbl, _ in ativos[:2])
                        self._mini_lbl_title.config(text=f"⚡ {nomes}  {self.lbl_timer.cget('text')}", fg="#FFED00")
                    elif modo == "SUCCESS":
                        self._mini_lbl_title.config(text="✅ MISSÃO CONCLUÍDA", fg="#34D399")
                    elif modo == "ERROR":
                        self._mini_lbl_title.config(text="⚠️ TURBULÊNCIA DETECTADA", fg="#F87171")
                    else:
                        self._mini_lbl_title.config(text="● J.A.R.V.I.S. PRONTO (IDLE)", fg="#38BDF8")
                if self._mini_lbl_msg:
                    self._mini_lbl_msg.config(text=self._last_event_text[:78])
                if self._mini_eq:
                    self._desenhar_equalizador(self._mini_eq, modo, 118, 22)

            self._after_id = self.frame.after(90 if modo == "WORKING" else 220, self._loop)
        except tk.TclError:
            self._alive = False

    def toggle_mini_hud(self) -> None:
        if self._mini_win is not None and self._mini_win.winfo_exists():
            try:
                self._mini_win.destroy()
            except Exception:
                pass
            self._mini_win = None
            return

        win = tk.Toplevel(self.app.root)
        win.overrideredirect(True)
        win.configure(bg="#041022", highlightbackground="#00E5FF", highlightthickness=2)
        try:
            win.attributes("-topmost", True)
            win.attributes("-alpha", 0.94)
        except tk.TclError:
            pass

        w, h = 370, 122
        sw, sh = win.winfo_screenwidth(), win.winfo_screenheight()
        win.geometry(f"{w}x{h}+{sw - w - 24}+{sh - h - 72}")

        drag = {"x": 0, "y": 0}
        def _start_drag(ev):
            drag["x"], drag["y"] = ev.x, ev.y
        def _do_drag(ev):
            win.geometry(f"+{win.winfo_x() + ev.x - drag['x']}+{win.winfo_y() + ev.y - drag['y']}")

        top = tk.Frame(win, bg="#071B36", height=24)
        top.pack(fill="x")
        top.pack_propagate(False)
        lbl_drag = tk.Label(
            top, text="  🤖 J.A.R.V.I.S. UNIP — MINI-HUD LIVE",
            font=("Segoe UI", 8, "bold"), bg="#071B36", fg="#00E5FF", cursor="fleur"
        )
        lbl_drag.pack(side="left", fill="both", expand=True)
        lbl_drag.bind("<Button-1>", _start_drag)
        lbl_drag.bind("<B1-Motion>", _do_drag)

        tk.Button(
            top, text="↗", command=self._trazer_app_frente,
            font=("Segoe UI", 8, "bold"), bg="#071B36", fg="#FFED00",
            relief="flat", cursor="hand2", padx=6
        ).pack(side="right")
        tk.Button(
            top, text="✕", command=self.toggle_mini_hud,
            font=("Segoe UI", 8, "bold"), bg="#071B36", fg="#F87171",
            relief="flat", cursor="hand2", padx=6
        ).pack(side="right")

        body = tk.Frame(win, bg="#041022", padx=10, pady=8)
        body.pack(fill="both", expand=True)

        self._mini_arc = JarvisArcCanvas(
            body, size=64, bg="#041022", logo_path=self.logo_path, show_logo=True, mode="IDLE"
        )
        self._mini_arc.pack(side="left", padx=(0, 10))

        info = tk.Frame(body, bg="#041022")
        info.pack(side="left", fill="both", expand=True)

        self._mini_lbl_title = tk.Label(
            info, text="● J.A.R.V.I.S. PRONTO (IDLE)",
            font=("Segoe UI", 8, "bold"), bg="#041022", fg="#38BDF8", anchor="w"
        )
        self._mini_lbl_title.pack(fill="x")

        self._mini_lbl_msg = tk.Label(
            info, text=self._last_event_text[:78],
            font=("Consolas", 8), bg="#041022", fg="#B6D8F2",
            anchor="w", wraplength=256, justify="left"
        )
        self._mini_lbl_msg.pack(fill="x", pady=(2, 4))

        self._mini_eq = tk.Canvas(info, width=118, height=22, bg="#041022", highlightthickness=0, bd=0)
        self._mini_eq.pack(anchor="w")
        self._mini_win = win

    def _trazer_app_frente(self) -> None:
        try:
            self.app.root.deiconify()
            self.app.root.lift()
            self.app.root.focus_force()
        except Exception:
            pass

    def _on_destroy(self, _event=None) -> None:
        self._alive = False
        if self._after_id is not None:
            try:
                self.frame.after_cancel(self._after_id)
            except Exception:
                pass
            self._after_id = None
        if self._mini_win is not None:
            try:
                self._mini_win.destroy()
            except Exception:
                pass


# ==============================================================================
# 7. PALETA DE COMANDOS RÁPIDOS (CTRL+K) — 100% ADERENTE AO RBAC
# ==============================================================================
class JarvisCommandPalette:
    def __init__(self, app_gui: Any):
        self.app = app_gui
        self.win = tk.Toplevel(app_gui.root)
        self.win.title("J.A.R.V.I.S. Command Palette")
        self.win.overrideredirect(True)
        self.win.configure(bg="#06172E", highlightbackground="#00E5FF", highlightthickness=2)
        try:
            self.win.attributes("-topmost", True)
        except tk.TclError:
            pass

        w, h = 640, 430
        rx = app_gui.root.winfo_rootx() + (app_gui.root.winfo_width() - w) // 2
        ry = app_gui.root.winfo_rooty() + 84
        self.win.geometry(f"{w}x{h}+{max(20, rx)}+{max(20, ry)}")

        topo = tk.Frame(self.win, bg="#092140", padx=12, pady=10)
        topo.pack(fill="x")
        tk.Label(topo, text="⌘", font=("Segoe UI", 13, "bold"), bg="#092140", fg="#00E5FF").pack(side="left", padx=(0, 8))

        self.var_busca = tk.StringVar()
        self.entry = tk.Entry(
            topo, textvariable=self.var_busca, font=("Segoe UI", 11),
            bg="#0D2A4F", fg="#FFFFFF", insertbackground="#00E5FF", relief="flat", bd=6
        )
        self.entry.pack(side="left", fill="x", expand=True)
        tk.Label(topo, text="ESC fechar", font=("Consolas", 8), bg="#092140", fg="#7CA8CC").pack(side="right", padx=(8, 0))

        self.listbox = tk.Listbox(
            self.win, font=("Segoe UI", 10, "bold"),
            bg="#06172E", fg="#E6F4FF", selectbackground="#00A8CC",
            selectforeground="#031224", relief="flat", bd=0,
            highlightthickness=0, activestyle="none"
        )
        self.listbox.pack(fill="both", expand=True, padx=10, pady=(8, 6))

        tk.Label(
            self.win,
            text="↑↓ navegar  •  ENTER executar  •  Dica: digite '? status' ou um CNPJ/RA para consultar no JARVIS IA",
            font=("Consolas", 8), bg="#041022", fg="#7CA8CC", pady=6
        ).pack(fill="x")

        self._todas_acoes = self._coletar_acoes()
        self._filtradas: List[Tuple[str, str, Callable[[], None]]] = []

        self.var_busca.trace_add("write", lambda *_: self._atualizar_lista())
        self.entry.bind("<Escape>", lambda _e: self.fechar())
        self.win.bind("<Escape>", lambda _e: self.fechar())
        self.entry.bind("<Down>", self._mover_baixo)
        self.entry.bind("<Up>", self._mover_cima)
        self.entry.bind("<Return>", lambda _e: self._executar_selecionado())
        self.listbox.bind("<Double-Button-1>", lambda _e: self._executar_selecionado())
        self.listbox.bind("<Return>", lambda _e: self._executar_selecionado())
        self.win.bind("<FocusOut>", self._on_focus_out)

        self._atualizar_lista()
        self.entry.focus_force()

    def _coletar_acoes(self) -> List[Tuple[str, str, Callable[[], None]]]:
        acoes: List[Tuple[str, str, Callable[[], None]]] = []
        try:
            for tid in self.app.notebook.tabs():
                rotulo = self.app.notebook.tab(tid, "text").strip()
                acoes.append((f"Módulo  ›  {rotulo}", f"aba modulo abrir {rotulo}", lambda t=tid: self.app._selecionar_aba_sidebar(t)))
        except Exception:
            pass
        acoes.extend([
            ("🎨  Alternar Tema (UNIP Claro ↔ J.A.R.V.I.S. HUD Dark)", "tema dark claro escuro hud", lambda: self.app.alternar_tema()),
            ("🔊  Ativar / Silenciar Efeitos Sonoros (MUTE)", "som mute audio efeitos silencio", lambda: self.app.alternar_mute()),
            ("📌  Abrir / Fechar Mini-HUD Flutuante de Robô Trabalhando", "mini hud robo flutuante monitor", lambda: self.app.hud_robo.toggle_mini_hud() if getattr(self.app, "hud_robo", None) else None),
            ("🏠  Voltar ao Painel Inicial (Hub de Boas-Vindas)", "inicio home setores hub", lambda: self.app._voltar_tela_setores()),
            ("🔔  Abrir Central de Notificações", "notificacoes alertas avisos", lambda: self.app._abrir_central_notificacoes()),
            ("✉️  Abrir Chamado / Solicitação ao ADM", "chamado adm suporte", lambda: self.app._abrir_janela_solicitacao_adm()),
            ("🔄  Atualizar Dashboard & Telemetria", "atualizar dashboard kpi metricas", lambda: self.app.atualizar_dashboard()),
            ("📂  Abrir Pasta de Notas Carimbadas", "pasta carimbados notas pdf", lambda: self.app._abrir_pasta_carimbados()),
            ("📂  Abrir Pasta WARNING / Quarentena", "pasta warning rejeitados quarentena", lambda: self.app._abrir_pasta_warning()),
        ])
        return acoes

    def _atualizar_lista(self) -> None:
        raw = self.var_busca.get().strip()
        q = normalizar_busca(raw)
        self._filtradas = []
        self.listbox.delete(0, tk.END)

        if raw and (raw.startswith("?") or raw.startswith(">") or any(ch.isdigit() for ch in raw)):
            cmd_ia = raw.lstrip("?> ").strip()
            if cmd_ia:
                self._filtradas.append((f"🤖  Perguntar ao J.A.R.V.I.S. IA Offline: \"{cmd_ia}\"", "", lambda c=cmd_ia: self._enviar_para_ia(c)))

        for titulo, keywords, fn in self._todas_acoes:
            alvo = normalizar_busca(f"{titulo} {keywords}")
            if not q or all(tok in alvo for tok in q.split()):
                self._filtradas.append((titulo, keywords, fn))

        for titulo, _, _ in self._filtradas:
            self.listbox.insert(tk.END, f"  {titulo}")

        if self._filtradas:
            self.listbox.selection_set(0)
            self.listbox.activate(0)

    def _enviar_para_ia(self, cmd: str) -> None:
        try:
            for tid in self.app.notebook.tabs():
                if "jarvis ia" in self.app.notebook.tab(tid, "text").lower():
                    self.app._selecionar_aba_sidebar(tid)
                    self.app._ia_enviar_comando(cmd)
                    return
        except Exception:
            pass

    def _mover_baixo(self, _e=None):
        if not self._filtradas:
            return "break"
        sel = self.listbox.curselection()
        idx = (sel[0] + 1) % len(self._filtradas) if sel else 0
        self.listbox.selection_clear(0, tk.END)
        self.listbox.selection_set(idx)
        self.listbox.see(idx)
        return "break"

    def _mover_cima(self, _e=None):
        if not self._filtradas:
            return "break"
        sel = self.listbox.curselection()
        idx = (sel[0] - 1) % len(self._filtradas) if sel else len(self._filtradas) - 1
        self.listbox.selection_clear(0, tk.END)
        self.listbox.selection_set(idx)
        self.listbox.see(idx)
        return "break"

    def _executar_selecionado(self) -> None:
        sel = self.listbox.curselection()
        if not sel or sel[0] >= len(self._filtradas):
            return
        _, _, fn = self._filtradas[sel[0]]
        self.fechar()
        try:
            fn()
        except Exception:
            pass

    def _on_focus_out(self, _e=None) -> None:
        try:
            foco = self.win.focus_get()
            if foco is None or not str(foco).startswith(str(self.win)):
                self.fechar()
        except Exception:
            pass

    def fechar(self) -> None:
        try:
            self.win.destroy()
        except Exception:
            pass


# ==============================================================================
# 8. CONSOLES TURBINADOS & FORÇA DE SENHA
# ==============================================================================
def configurar_tags_console(txt_widget: tk.Text, tema: str = "light") -> None:
    t = THEMES.get(tema, THEMES["light"])
    try:
        txt_widget.configure(
            bg=t["console_bg"], fg=t["console_fg"],
            insertbackground=t["accent_cyan"],
            selectbackground="#0284C7", selectforeground="#FFFFFF",
        )
        txt_widget.tag_configure("ts", foreground=t["console_ts"])
        txt_widget.tag_configure("ok", foreground=t["console_ok"], font=("Consolas", 9, "bold"))
        txt_widget.tag_configure("warn", foreground=t["console_warn"], font=("Consolas", 9, "bold"))
        txt_widget.tag_configure("err", foreground=t["console_err"], font=("Consolas", 9, "bold"))
        txt_widget.tag_configure("info", foreground=t["console_info"])
        txt_widget.tag_configure("search_hit", background="#FFED00", foreground="#041022")
    except tk.TclError:
        pass


def inserir_linha_console_colorida(txt_widget: tk.Text, timestamp: str, mensagem: str) -> None:
    msg = str(mensagem or "")
    low = msg.lower()
    if any(k in msg for k in ("❌", "ERRO", "FALHA")) or "erro:" in low or "falha" in low:
        tag = "err"
    elif any(k in msg for k in ("⚠️", "ALERTA", "AVISO", "WARNING", "PENDENTE")):
        tag = "warn"
    elif any(k in msg for k in ("✅", "SUCESSO", "CONCLUÍDO", "CONCLUIDO", "SALVO", "IMPRESSO")):
        tag = "ok"
    elif any(k in msg for k in ("🤖", "🔄", "📊", "🚀", "⚡", "🌐", "🔎", "🖨️", "📡")):
        tag = "info"
    else:
        tag = ""
    txt_widget.insert(tk.END, f"[{timestamp}] ", "ts")
    if tag:
        txt_widget.insert(tk.END, f"{msg}\n", tag)
    else:
        txt_widget.insert(tk.END, f"{msg}\n")
    txt_widget.see(tk.END)


def destacar_busca_console(txt_widget: tk.Text, termo: str) -> int:
    txt_widget.tag_remove("search_hit", "1.0", tk.END)
    termo = termo.strip()
    if not termo:
        return 0
    count, pos, primeiro = 0, "1.0", None
    while True:
        idx = txt_widget.search(termo, pos, stopindex=tk.END, nocase=True)
        if not idx:
            break
        end = f"{idx}+{len(termo)}c"
        txt_widget.tag_add("search_hit", idx, end)
        if primeiro is None:
            primeiro = idx
        count += 1
        pos = end
    if primeiro:
        txt_widget.see(primeiro)
    return count


def exportar_console_seguro(txt_widget: tk.Text, canal_id: str, pasta_exportacao: str, parent: tk.Widget) -> None:
    conteudo = txt_widget.get("1.0", tk.END).strip()
    if not conteudo:
        messagebox.showinfo("Console vazio", "Não há registros no console para exportar.", parent=parent)
        return
    try:
        os.makedirs(pasta_exportacao, exist_ok=True)
    except Exception:
        pasta_exportacao = os.path.expanduser("~")
    destino = filedialog.asksaveasfilename(
        parent=parent,
        title="Exportar Log do Console",
        initialdir=pasta_exportacao,
        initialfile=f"log_{canal_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.txt",
        defaultextension=".txt",
        filetypes=[("Arquivo de Texto", "*.txt")],
    )
    if not destino:
        return
    norm = os.path.normcase(os.path.abspath(destino))
    if norm.startswith("./mock_data/fechamento") or "mock_repasse" in norm or norm.endswith((".xlsx", ".xls")):
        messagebox.showerror(
            "Destino bloqueado",
            "Por política corporativa, logs não podem ser salvos em ./mock_data/fechamento/, ./mock_data/MOCK_REPASSE ou em arquivos Excel.",
            parent=parent,
        )
        return
    with open(destino, "w", encoding="utf-8") as f:
        f.write(conteudo + "\n")
    messagebox.showinfo("Log exportado", f"Log salvo com sucesso em:\n{destino}", parent=parent)


def avaliar_forca_senha(senha: str) -> Tuple[int, str, str]:
    if not senha:
        return 0, "Aguardando digitação", "#64748B"
    pts = sum([
        len(senha) >= 8,
        any(c.isupper() for c in senha),
        any(c.islower() for c in senha),
        any(c.isdigit() for c in senha),
    ])
    if pts <= 1:
        return pts, "Fraca (mín. 8 chars, maiúsc., minúsc. e número)", "#F87171"
    if pts == 2:
        return pts, "Regular — adicione maiúscula/minúscula/número", "#FBBF24"
    if pts == 3:
        return pts, "Quase lá — falta 1 requisito", "#38BDF8"
    return 4, "Forte • Atende padrão corporativo UNIP", "#34D399"


def verificar_conectividade_rede() -> Dict[str, Dict[str, Any]]:
    """Mede conectividade e latência READ-ONLY dos diretórios locais do Modo DEMO (sem rede corporativa)."""
    base_mock = os.environ.get("JARVIS_MOCK_DIR") or os.path.abspath("./mock_data")
    alvos = {
        "Z": base_mock,
        "Y": os.path.join(base_mock, "fechamento"),
        "REPASSE": base_mock,
    }
    res: Dict[str, Dict[str, Any]] = {}
    for k, caminho in alvos.items():
        t0 = time.perf_counter()
        ok = False
        try:
            ok = os.path.isdir(caminho)
        except Exception:
            ok = False
        ms = int((time.perf_counter() - t0) * 1000)
        res[k] = {"path": caminho, "online": ok, "ms": ms}
    return res
