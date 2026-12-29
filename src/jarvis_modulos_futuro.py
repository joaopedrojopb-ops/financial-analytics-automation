# -*- coding: utf-8 -*-
"""
==============================================================================
J.A.R.V.I.S. UNIP — NOVOS MÓDULOS FUTURISTAS DE ALTO VALOR (100% READ-ONLY)
==============================================================================
Localização: ./mock_data/CENTRAL EAD – APLICATIVO\\projeto jarvis\\jarvis_modulos_futuro.py

1. Radar de Anomalias & Pendências:
   - Varre em tempo real (READ-ONLY) as quarentenas reais de WARNING/:
     CNPJ_NAO_CADASTRADO, PENDENTE_LINK, FORNECEDOR_NAO_POLO_REVISAO,
     PDF_SEM_TEXTO, RESTRICAO_CADASTRAL, IMPRESSAO_FALHOU, TOMADOR_INVALIDO.
   - Lê em READ-ONLY o status real de `aprendizado do protheus\\logs\\`
     (lançamentos auditados, último lote CDP e checkpoints pendentes).
   - Consolida pendências do SQLite (documentos para assinatura, avisos de
     agenda, notificações não lidas) e saúde/latência de ./mock_data/ e ./mock_data/fechamento/.

2. Telemetria & Console Rápido:
   - Feed unificado ao vivo de todos os logs da sessão (modo delta preservado),
     com filtro por canal e severidade + métricas operacionais.
   - Botões rápidos de comandos J.A.R.V.I.S. IA + leitura segura dos logs de
     rotina (`jarvis_observer`) e auditoria recente (respeitando RBAC: auditoria
     global restrita ao perfil CRIADOR).
"""

from __future__ import annotations

import csv
import json
import os
import sqlite3
import threading
import time
from datetime import datetime
from typing import Any, Dict, List

import tkinter as tk
from tkinter import ttk, messagebox


QUARENTENAS_WARNING = [
    ("CNPJ_NAO_CADASTRADO", "ALTA", "Notas/guias com CNPJ fora da planilha mestre"),
    ("PENDENTE_LINK", "ALTA", "Links de NF-e pendentes de download ou revisão"),
    ("FORNECEDOR_NAO_POLO_REVISAO", "MÉDIA", "Fornecedores bloqueados aguardando validação"),
    ("RESTRICAO_CADASTRAL", "ALTA", "CNPJs com restrição cadastral na Receita"),
    ("IMPRESSAO_FALHOU", "CRÍTICA", "Documentos que falharam no spooler/Sumatra"),
    ("PDF_SEM_TEXTO", "MÉDIA", "PDFs sem camada de texto após OCR"),
    ("TOMADOR_INVALIDO", "BAIXA", "Documentos cujo tomador não é a UNIP"),
    ("ERRO_SISTEMA", "CRÍTICA", "Falhas técnicas capturadas durante o lote"),
]


def _coletar_diagnostico_radar(app_gui: Any) -> Dict[str, Any]:
    """Executa varredura estritamente READ-ONLY em rede, WARNING, Protheus e SQLite."""
    raiz = app_gui._obter_raiz_app_segura()
    mock_root = os.path.join(raiz, "mock_data")
    pasta_warn = app_gui.prefs.get("pasta_rejeitados") or os.path.join(mock_root, "WARNING")
    pasta_protheus_logs = os.path.join(mock_root, "protheus_logs")

    # 1. Saúde e latência READ-ONLY do ambiente DEMO
    saude_rede = []
    for nome, caminho in [
        ("Mock Data (Raiz Demo)", mock_root),
        ("Mock Fechamento (Read-Only)", os.path.join(mock_root, "fechamento")),
        ("Mock Quarentena WARNING", pasta_warn),
        ("Planilha Demo Polos/CNPJ", app_gui.prefs.get("planilha_path", "")),
        ("Planilha Demo Restituições", app_gui.prefs.get("planilha_restituicoes_path", "")),
    ]:
        t0 = time.perf_counter()
        ok = False
        try:
            ok = os.path.exists(caminho) if caminho else False
        except Exception:
            ok = False
        ms = int((time.perf_counter() - t0) * 1000)
        saude_rede.append({"nome": nome, "caminho": caminho, "ok": ok, "ms": ms})

    # 2. Quarentenas WARNING (somente leitura)
    itens_anomalias: List[Dict[str, Any]] = []
    total_quarentena = 0
    for sub, sev, desc in QUARENTENAS_WARNING:
        p_sub = os.path.join(pasta_warn, sub)
        if not os.path.isdir(p_sub):
            continue
        try:
            arqs = [
                e for e in os.scandir(p_sub)
                if e.is_file() and not e.name.startswith("~$") and e.name.lower() != "thumbs.db"
            ]
        except OSError:
            arqs = []
        if not arqs:
            continue
        total_quarentena += len(arqs)
        mais_recente = max(arqs, key=lambda e: e.stat().st_mtime)
        dt_str = datetime.fromtimestamp(mais_recente.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
        itens_anomalias.append({
            "origem": "WARNING / Extrator",
            "categoria": sub,
            "severidade": sev,
            "qtd": len(arqs),
            "atualizado": dt_str,
            "detalhe": f"{desc} (último: {mais_recente.name[:44]})",
            "caminho": p_sub,
        })

    # 3. Aprendizado do Protheus (READ-ONLY)
    protheus_salvos = 0
    protheus_erros = 0
    if os.path.isdir(pasta_protheus_logs):
        aud_csv = os.path.join(pasta_protheus_logs, "auditoria_lancamentos.csv")
        if os.path.isfile(aud_csv):
            try:
                with open(aud_csv, "r", encoding="utf-8-sig", errors="ignore") as f:
                    rows = list(csv.DictReader(f))
                protheus_salvos = len(rows)
                dt_aud = datetime.fromtimestamp(os.path.getmtime(aud_csv)).strftime("%d/%m/%Y %H:%M")
                itens_anomalias.append({
                    "origem": "Protheus 02.9.0006",
                    "categoria": "AUDITORIA_LANCAMENTOS",
                    "severidade": "INFO",
                    "qtd": protheus_salvos,
                    "atualizado": dt_aud,
                    "detalhe": f"{protheus_salvos} lançamento(s) auditado(s) em auditoria_lancamentos.csv",
                    "caminho": pasta_protheus_logs,
                })
            except Exception:
                pass
        try:
            arqs_err = [e for e in os.scandir(pasta_protheus_logs) if e.is_file() and e.name.startswith("erros_lote_")]
            protheus_erros = len(arqs_err)
            if arqs_err:
                ult = max(arqs_err, key=lambda e: e.stat().st_mtime)
                dt_e = datetime.fromtimestamp(ult.stat().st_mtime).strftime("%d/%m/%Y %H:%M")
                itens_anomalias.append({
                    "origem": "Protheus 02.9.0006",
                    "categoria": "ERROS_LOTE_CDP",
                    "severidade": "MÉDIA",
                    "qtd": protheus_erros,
                    "atualizado": dt_e,
                    "detalhe": f"{protheus_erros} relatório(s) de erro em lote (último: {ult.name})",
                    "caminho": ult.path,
                })
        except OSError:
            pass
        ck_path = os.path.join(pasta_protheus_logs, "checkpoint_lote.json")
        if os.path.isfile(ck_path):
            try:
                with open(ck_path, "r", encoding="utf-8") as f:
                    ck = json.load(f)
                restantes = len(ck.get("restantes", [])) if isinstance(ck, dict) else 0
                if restantes > 0:
                    itens_anomalias.append({
                        "origem": "Protheus 02.9.0006",
                        "categoria": "CHECKPOINT_PENDENTE",
                        "severidade": "ALTA",
                        "qtd": restantes,
                        "atualizado": datetime.fromtimestamp(os.path.getmtime(ck_path)).strftime("%d/%m/%Y %H:%M"),
                        "detalhe": f"Checkpoint ativo aguardando retomada ({restantes} linha(s) restante(s))",
                        "caminho": ck_path,
                    })
            except Exception:
                pass

    # 4. SQLite corporativo (READ-ONLY)
    docs_pend = 0
    agenda_pend = 0
    notifs_nao_lidas = 0
    try:
        db_cls = app_gui._obter_db_manager()
        user = app_gui.state.usuario_ativo or {}
        notifs_nao_lidas = db_cls.contar_notificacoes_nao_lidas(user)
        with db_cls._lock, sqlite3.connect(db_cls._db_path) as conn:
            docs_pend = int(conn.execute(
                "SELECT COUNT(*) FROM documentos_assinatura WHERE UPPER(COALESCE(status,'PENDENTE')) IN ('PENDENTE','DEVOLVIDO')"
            ).fetchone()[0])
            agenda_pend = int(conn.execute(
                "SELECT COUNT(*) FROM agenda_ausencias WHERE UPPER(COALESCE(status,'PENDENTE')) IN ('PENDENTE','ABERTO','ABERTA')"
            ).fetchone()[0])
        if docs_pend > 0:
            itens_anomalias.append({
                "origem": "Fluxo Assinaturas",
                "categoria": "DOCS_PENDENTES",
                "severidade": "MÉDIA",
                "qtd": docs_pend,
                "atualizado": datetime.now().strftime("%d/%m/%Y %H:%M"),
                "detalhe": f"{docs_pend} documento(s) pendente(s) ou devolvido(s) aguardando ação",
                "caminho": "",
            })
        if agenda_pend > 0:
            itens_anomalias.append({
                "origem": "Agenda & Ausências",
                "categoria": "AVISOS_PENDENTES",
                "severidade": "BAIXA",
                "qtd": agenda_pend,
                "atualizado": datetime.now().strftime("%d/%m/%Y %H:%M"),
                "detalhe": f"{agenda_pend} aviso(s) de ausência aguardando análise",
                "caminho": "",
            })
    except Exception:
        pass

    # Ordena por severidade
    ordem = {"CRÍTICA": 0, "ALTA": 1, "MÉDIA": 2, "BAIXA": 3, "INFO": 4}
    itens_anomalias.sort(key=lambda x: (ordem.get(x["severidade"], 9), -int(x["qtd"])))

    return {
        "saude_rede": saude_rede,
        "itens": itens_anomalias,
        "total_quarentena": total_quarentena,
        "protheus_salvos": protheus_salvos,
        "docs_pend": docs_pend,
        "agenda_pend": agenda_pend,
        "notifs": notifs_nao_lidas,
        "rede_online": sum(1 for r in saude_rede if r["ok"]),
        "rede_total": len(saude_rede),
        "atualizado_em": datetime.now().strftime("%H:%M:%S"),
    }


def criar_layout_radar_anomalias(app_gui: Any, tab: tk.Widget) -> None:
    """Constrói a aba 📡 Radar de Anomalias & Pendências (100% READ-ONLY)."""
    app_gui._radar_em_execucao = False
    app_gui._radar_metricas = {
        "quarentena": 0, "pend_fluxos": 0, "protheus_salvos": 0,
        "rede": "—", "alertas": 0, "atualizado": "—"
    }

    base = tk.Frame(tab, bg=app_gui.COR_CARD, padx=14, pady=12)
    base.pack(fill="both", expand=True)

    topo = tk.Frame(base, bg=app_gui.COR_CARD)
    topo.pack(fill="x", pady=(0, 8))
    tk.Label(
        topo, text="📡 RADAR DE ANOMALIAS, QUARENTENAS & PENDÊNCIAS (READ-ONLY)",
        bg=app_gui.COR_CARD, fg=app_gui.COR_NAVY, font=("Segoe UI", 13, "bold")
    ).pack(side="left")

    app_gui.lbl_radar_status = tk.Label(
        topo, text="Pronto para varredura.", bg=app_gui.COR_CARD,
        fg=app_gui.COR_MUTED, font=("Consolas", 9, "bold")
    )
    app_gui.lbl_radar_status.pack(side="right")

    tk.Label(
        base,
        text="Monitora em modo 100% somente leitura: pastas de quarentena WARNING, logs/checkpoints do Protheus 02.9.0006, pendências de Assinaturas/Agenda e latência das unidades ./mock_data/fechamento/ e ./mock_data/.",
        bg=app_gui.COR_CARD, fg=app_gui.COR_MUTED, font=("Segoe UI", 9),
        wraplength=1040, justify="left"
    ).pack(anchor="w", pady=(0, 8))

    # Barra de ações
    acoes = tk.Frame(base, bg=app_gui.COR_CARD)
    acoes.pack(fill="x", pady=(0, 8))

    def _abrir_selecionado():
        sel = app_gui.tree_radar.selection()
        if not sel:
            messagebox.showinfo("Radar", "Selecione um item na tabela.", parent=app_gui.root)
            return
        vals = app_gui.tree_radar.item(sel[0], "values")
        caminho = vals[5] if len(vals) > 5 else ""
        origem = vals[0] if vals else ""
        if caminho and os.path.exists(caminho):
            os.startfile(caminho)
        elif "Assinaturas" in origem:
            app_gui._abrir_modulo_setor("documentos")
        elif "Agenda" in origem:
            app_gui._abrir_modulo_setor("agenda")
        else:
            messagebox.showinfo("Radar", "Este item não possui pasta física associada.", parent=app_gui.root)

    def _atualizar_radar():
        if app_gui._radar_em_execucao:
            return
        app_gui._radar_em_execucao = True
        app_gui.btn_radar_scan.config(state="disabled", text="⏳ Varrendo...")
        app_gui.lbl_radar_status.config(text="🔎 Varrendo rede, WARNING e Protheus (READ-ONLY)...", fg="#0284C7")
        if getattr(app_gui, "hud_robo", None) is not None:
            app_gui.hud_robo.registrar_atividade("radar", "📡 Varrendo quarentenas WARNING, Protheus e unidades MOCK_DATA...")

        def _worker():
            try:
                dados = _coletar_diagnostico_radar(app_gui)
                def _aplicar():
                    for it in app_gui.tree_radar.get_children():
                        app_gui.tree_radar.delete(it)
                    for row in dados["itens"]:
                        tag = row["severidade"].lower()
                        app_gui.tree_radar.insert(
                            "", "end",
                            values=(row["origem"], row["categoria"], row["severidade"], row["qtd"], row["atualizado"], row["caminho"], row["detalhe"]),
                            tags=(tag,),
                        )
                    for it in app_gui.tree_radar_rede.get_children():
                        app_gui.tree_radar_rede.delete(it)
                    for r in dados["saude_rede"]:
                        app_gui.tree_radar_rede.insert(
                            "", "end",
                            values=(r["nome"], "🟢 ONLINE" if r["ok"] else "🔴 OFFLINE", f"{r['ms']} ms", r["caminho"]),
                            tags=("ok" if r["ok"] else "crit",),
                        )
                    app_gui._radar_metricas.update({
                        "quarentena": dados["total_quarentena"],
                        "pend_fluxos": dados["docs_pend"] + dados["agenda_pend"],
                        "protheus_salvos": dados["protheus_salvos"],
                        "rede": f"{dados['rede_online']}/{dados['rede_total']} ON",
                        "alertas": sum(1 for x in dados["itens"] if x["severidade"] in ("CRÍTICA", "ALTA")),
                        "atualizado": dados["atualizado_em"],
                    })
                    app_gui.lbl_radar_status.config(
                        text=f"✅ Varredura concluída às {dados['atualizado_em']} • {len(dados['itens'])} item(ns) no radar",
                        fg="#059669",
                    )
                    app_gui.btn_radar_scan.config(state="normal", text="🔄 Atualizar Radar Agora")
                    if getattr(app_gui, "hud_robo", None) is not None:
                        app_gui.hud_robo.registrar_atividade(
                            "radar",
                            f"✅ Radar atualizado: {dados['total_quarentena']} item(ns) em WARNING | Protheus={dados['protheus_salvos']} | Rede {dados['rede_online']}/{dados['rede_total']}"
                        )
                    app_gui.atualizar_dashboard()
                try:
                    app_gui.root.after(0, _aplicar)
                except (tk.TclError, RuntimeError):
                    pass
            except Exception as exc:
                def _erro():
                    try:
                        app_gui.lbl_radar_status.config(text=f"❌ Erro na varredura: {exc}", fg="#DC2626")
                        app_gui.btn_radar_scan.config(state="normal", text="🔄 Atualizar Radar Agora")
                    except tk.TclError:
                        pass
                try:
                    app_gui.root.after(0, _erro)
                except (tk.TclError, RuntimeError):
                    pass
            finally:
                app_gui._radar_em_execucao = False

        threading.Thread(target=_worker, daemon=True, name="Worker-RadarAnomalias").start()

    app_gui.btn_radar_scan = tk.Button(
        acoes, text="🔄 Atualizar Radar Agora", command=_atualizar_radar,
        bg=app_gui.COR_NAVY, fg="#FFED00", activebackground=app_gui.COR_CYAN,
        activeforeground="#031224", font=("Segoe UI", 9, "bold"),
        relief="flat", padx=14, pady=6, cursor="hand2"
    )
    app_gui.btn_radar_scan.pack(side="left", padx=(0, 6))

    ttk.Button(acoes, text="📂 Abrir Pasta / Módulo Selecionado", command=_abrir_selecionado).pack(side="left", padx=3)
    ttk.Button(acoes, text="🖨️ Ir ao Extrator", command=lambda: app_gui._abrir_modulo_setor("extrator")).pack(side="left", padx=3)
    ttk.Button(acoes, text="💰 Ir à Restituição Protheus", command=lambda: app_gui._abrir_modulo_setor("protheus_restituicoes")).pack(side="left", padx=3)

    # Tabela principal de anomalias e pendências
    frm_tbl = ttk.LabelFrame(base, text=" Pendências & Quarentenas Detectadas ", padding=6)
    frm_tbl.pack(fill="both", expand=True, pady=(0, 8))

    cols = ("origem", "categoria", "severidade", "qtd", "atualizado", "caminho", "detalhe")
    app_gui.tree_radar = ttk.Treeview(frm_tbl, columns=cols, show="headings", height=11)
    titulos = [
        ("origem", "Origem", 145),
        ("categoria", "Categoria", 190),
        ("severidade", "Severidade", 90),
        ("qtd", "Qtd.", 55),
        ("atualizado", "Última Atualização", 130),
        ("caminho", "Caminho", 220),
        ("detalhe", "Detalhe", 340),
    ]
    for cid, txt, larg in titulos:
        app_gui.tree_radar.heading(cid, text=txt)
        app_gui.tree_radar.column(cid, width=larg, minwidth=50)
    app_gui.tree_radar.tag_configure("crítica", foreground="#DC2626")
    app_gui.tree_radar.tag_configure("alta", foreground="#D97706")
    app_gui.tree_radar.tag_configure("média", foreground="#0284C7")
    app_gui.tree_radar.tag_configure("info", foreground="#059669")
    sb1 = ttk.Scrollbar(frm_tbl, orient="vertical", command=app_gui.tree_radar.yview)
    app_gui.tree_radar.configure(yscrollcommand=sb1.set)
    app_gui.tree_radar.pack(side="left", fill="both", expand=True)
    sb1.pack(side="right", fill="y")
    app_gui.tree_radar.bind("<Double-1>", lambda _e: _abrir_selecionado())

    # Tabela compacta de saúde/latência de rede
    frm_rede = ttk.LabelFrame(base, text=" Saúde & Latência de Rede (./mock_data/fechamento/ e ./mock_data/ — Somente Leitura) ", padding=6)
    frm_rede.pack(fill="x")
    app_gui.tree_radar_rede = ttk.Treeview(frm_rede, columns=("nome", "status", "ms", "caminho"), show="headings", height=5)
    for cid, txt, larg in [("nome", "Recurso", 190), ("status", "Status", 110), ("ms", "Latência", 85), ("caminho", "Caminho", 520)]:
        app_gui.tree_radar_rede.heading(cid, text=txt)
        app_gui.tree_radar_rede.column(cid, width=larg, minwidth=60)
    app_gui.tree_radar_rede.tag_configure("ok", foreground="#059669")
    app_gui.tree_radar_rede.tag_configure("crit", foreground="#DC2626")
    app_gui.tree_radar_rede.pack(fill="x")

    app_gui._radar_atualizar = _atualizar_radar
    app_gui.root.after(900, _atualizar_radar)


def criar_layout_telemetria_console(app_gui: Any, tab: tk.Widget) -> None:
    """Constrói a aba 🛰️ Telemetria & Console Rápido (logs da sessão + atalhos IA + observador)."""
    base = tk.Frame(tab, bg=app_gui.COR_CARD, padx=14, pady=12)
    base.pack(fill="both", expand=True)

    topo = tk.Frame(base, bg=app_gui.COR_CARD)
    topo.pack(fill="x", pady=(0, 8))
    tk.Label(
        topo, text="🛰️ TELEMETRIA DE LOGS & CONSOLE RÁPIDO J.A.R.V.I.S.",
        bg=app_gui.COR_CARD, fg=app_gui.COR_NAVY, font=("Segoe UI", 13, "bold")
    ).pack(side="left")
    app_gui.lbl_tel_resumo = tk.Label(
        topo, text="Eventos na sessão: 0", bg=app_gui.COR_CARD,
        fg=app_gui.COR_MUTED, font=("Consolas", 9, "bold")
    )
    app_gui.lbl_tel_resumo.pack(side="right")

    # Barra de comando rápido (dispara direto no J.A.R.V.I.S. IA Offline respeitando RBAC)
    frm_cmd = ttk.LabelFrame(base, text=" Console Rápido J.A.R.V.I.S. (Atalho Direto — RBAC Ativo) ", padding=8)
    frm_cmd.pack(fill="x", pady=(0, 8))
    row_c = tk.Frame(frm_cmd, bg=app_gui.COR_CARD)
    row_c.pack(fill="x")
    var_cmd = tk.StringVar()
    ent_cmd = ttk.Entry(row_c, textvariable=var_cmd)
    ent_cmd.pack(side="left", fill="x", expand=True, padx=(0, 6))

    def _executar_rapido(cmd_forcado=None):
        cmd = (cmd_forcado if cmd_forcado is not None else var_cmd.get()).strip()
        if not cmd:
            return
        if cmd_forcado is None:
            var_cmd.set("")
        app_gui.escrever_log_canal("telemetria_console", f"👤 Comando rápido: {cmd}")
        app_gui._jarvis_ia_em_execucao = True

        def _w():
            try:
                eng = app_gui._obter_jarvis_engine()
                _, resp = eng.executar_comando(app_gui.state.usuario_ativo, cmd)
                app_gui.escrever_log_canal("telemetria_console", resp)
            except Exception as exc:
                app_gui.escrever_log_canal("telemetria_console", f"❌ Erro: {exc}")
            finally:
                app_gui._jarvis_ia_em_execucao = False
        threading.Thread(target=_w, daemon=True, name="Worker-TelCmd").start()

    ent_cmd.bind("<Return>", lambda _e: _executar_rapido())
    tk.Button(
        row_c, text="⚡ EXECUTAR", command=_executar_rapido,
        bg=app_gui.COR_NAVY, fg="#FFED00", font=("Segoe UI", 9, "bold"),
        relief="flat", padx=14, pady=5, cursor="hand2"
    ).pack(side="left", padx=(0, 4))
    ttk.Button(row_c, text="🌐 Status Rede", command=lambda: _executar_rapido("status")).pack(side="left", padx=2)
    ttk.Button(row_c, text="❓ Ajuda", command=lambda: _executar_rapido("ajuda")).pack(side="left", padx=2)
    ttk.Button(row_c, text="📥 Inaptas", command=lambda: _executar_rapido("relatorio inaptas")).pack(side="left", padx=2)
    ttk.Button(row_c, text="⌘ Paleta Ctrl+K", command=app_gui.abrir_paleta_comandos).pack(side="left", padx=2)

    # Tabela de telemetria unificada de eventos da sessão
    frm_ev = ttk.LabelFrame(base, text=" Feed Unificado de Telemetria da Sessão (Todos os Motores) ", padding=6)
    frm_ev.pack(fill="both", expand=True, pady=(0, 6))

    bar_f = tk.Frame(frm_ev, bg=app_gui.COR_CARD)
    bar_f.pack(fill="x", pady=(0, 4))
    var_nivel = tk.StringVar(value="TODOS")
    tk.Label(bar_f, text="Severidade:", bg=app_gui.COR_CARD, fg=app_gui.COR_MUTED).pack(side="left", padx=(0, 4))
    cb_niv = ttk.Combobox(bar_f, textvariable=var_nivel, values=("TODOS", "ERROR", "WARN", "OK", "INFO"), state="readonly", width=12)
    cb_niv.pack(side="left", padx=(0, 8))

    tree_ev = ttk.Treeview(frm_ev, columns=("ts", "canal", "nivel", "msg"), show="headings", height=8)
    for cid, txt, larg in [("ts", "Hora", 78), ("canal", "Motor / Canal", 135), ("nivel", "Nível", 72), ("msg", "Evento", 660)]:
        tree_ev.heading(cid, text=txt)
        tree_ev.column(cid, width=larg, minwidth=55)
    tree_ev.tag_configure("ERROR", foreground="#DC2626")
    tree_ev.tag_configure("WARN", foreground="#D97706")
    tree_ev.tag_configure("OK", foreground="#059669")
    sb_ev = ttk.Scrollbar(frm_ev, orient="vertical", command=tree_ev.yview)
    tree_ev.configure(yscrollcommand=sb_ev.set)
    tree_ev.pack(side="left", fill="both", expand=True)
    sb_ev.pack(side="right", fill="y")

    def _atualizar_feed():
        if getattr(app_gui, "hud_robo", None) is None:
            return
        evs, cnt = app_gui.hud_robo.obter_eventos_sessao()
        filtro = var_nivel.get()
        for it in tree_ev.get_children():
            tree_ev.delete(it)
        for ev in reversed(evs[-120:]):
            if filtro != "TODOS" and ev["nivel"] != filtro:
                continue
            tree_ev.insert("", "end", values=(ev["ts"], ev["canal"], ev["nivel"], ev["msg"]), tags=(ev["nivel"],))
        app_gui.lbl_tel_resumo.config(
            text=f"Eventos: {cnt['total']}  |  ✅ {cnt['ok']}  |  ⚠️ {cnt['warn']}  |  ❌ {cnt['err']}"
        )

    ttk.Button(bar_f, text="🔄 Atualizar Feed", command=_atualizar_feed).pack(side="left")
    cb_niv.bind("<<ComboboxSelected>>", lambda _e: _atualizar_feed())
    app_gui._telemetria_atualizar_feed = _atualizar_feed

    # Console de saída rápida
    app_gui._criar_area_console(base, "telemetria_console", "Saída do Console Rápido J.A.R.V.I.S.")
    app_gui.escrever_log_canal(
        "telemetria_console",
        "🛰️ Console Rápido J.A.R.V.I.S. inicializado. Digite um CNPJ, RA ou comando ('status', 'ajuda', 'relatorio inaptas')."
    )
