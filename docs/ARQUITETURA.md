# Arquitetura — J.A.R.V.I.S. UNIP

## Visão Modular

```mermaid
flowchart TD
    A["Splash Boot Screen (jarvis_hud.py)"] --> B["AuthDialog + PBKDF2 + RBAC"]
    B --> C["ApplicationGUI (jarvis_app.py)"]
    C --> D["Header HUD + Telemetria + MUTE + Tema Dual"]
    C --> E["JarvisRobotHUD (IDLE / WORKING / SUCCESS / ERROR + Mini-HUD)"]
    C --> F["Paleta de Comandos (Ctrl+K)"]
    C --> G["Abas Operacionais RPA & Consulta"]
    C --> H["Novos Módulos (jarvis_modulos_futuro.py)"]
    G --> G1["Extrator de Notas (OCR + Carimbo + Spooler)"]
    G --> G2["Baixa Cartão (Playwright Ghost + pdfplumber)"]
    G --> G3["Conciliação PIX & Repasse Anual (Read-Only)"]
    G --> G4["Restituição Protheus (Bridge CDP + Checkpoint)"]
    G --> G5["J.A.R.V.I.S. IA (100% Offline + RBAC)"]
    H --> H1["Radar de Anomalias & Pendências (Read-Only)"]
    H --> H2["Telemetria & Console Rápido (Modo Delta)"]
    C --> I[("SQLite Corporativo: users, audit_logs, permissions, docs, agenda")]
```

## Pilares de Engenharia

1. **Performance em Rede & Desktop**: interface 100% procedural em `tkinter` + `tk.Canvas` com `after()` otimizado (sem Electron/WebView ou vídeos pesados) e operações de I/O isoladas em threads daemon.
2. **Desacoplamento**: estética futurista, animações, áudio sutil com MUTE e paleta de comandos isolados em `src/jarvis_hud.py`; módulos analíticos em `src/jarvis_modulos_futuro.py`; integração ERP em `src/protheus_restituicoes_modulo.py`.
3. **Observabilidade & Governança**: logs em modo delta, trilha de auditoria (`audit_logs`) e controle de acesso baseado em papéis (`CRIADOR`, `GERENTE`, `USER`).
4. **Empacotamento Corporativo**: pronto para distribuição via PyInstaller (`--onedir --noconsole`) com resolução transparente de recursos (`sys.frozen` / `sys._MEIPASS`).
