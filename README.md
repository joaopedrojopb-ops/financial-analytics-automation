<p align="center">
  <img src="assets/jarvis_unip_logo.png" alt="J.A.R.V.I.S. UNIP Logo" width="160" />
</p>

<h1 align="center">J.A.R.V.I.S. — Central Financeira & Automação RPA (Portfolio Demo)</h1>

<p align="center">
  <strong>Plataforma desktop modular em Python para automação financeira, OCR fiscal, telemetria em tempo real, governança RBAC e assistente 100% offline.</strong>
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.11%2B-07366A?style=for-the-badge&logo=python&logoColor=white" />
  <img src="https://img.shields.io/badge/UI-Tkinter%20HUD%20Procedural-00C8E8?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Modo-DEMO%20%2F%20MOCK%20Offline-F5C542?style=for-the-badge" />
  <img src="https://img.shields.io/badge/Seguran%C3%A7a-RBAC%20%7C%20PBKDF2%20%7C%20LGPD-10B981?style=for-the-badge" />
</p>

---

> **Aviso de Portfólio & Privacidade:**  
> Esta é uma versão **100% sanitizada e demonstrativa** para portfólio técnico. Nenhum dado real, CNPJ real, e-mail corporativo, IP interno, caminho de rede, planilha real ou credencial está presente. Todos os arquivos de `mock_data/` são fictícios (`POLO_DEMO_01`, `RA_999999`, `sample_repasse.xlsx`).

---

## Visão Geral da Arquitetura

O sistema foi projetado para rodar com **baixo consumo de CPU/memória** (zero Electron/WebView/MP4), usando `tkinter` + `tk.Canvas` procedural animado (`after()` + threads daemon) e isolamento completo de estado em **Modo DEMO/MOCK** (`JARVIS_DEMO_MODE=1`, padrão neste repositório).

```mermaid
flowchart LR
    S["Splash Boot HUD"] --> L["AuthDialog (PBKDF2 + RBAC)"]
    L --> G["ApplicationGUI + Tema Dual + MUTE"]
    G --> H["JarvisRobotHUD (IDLE / WORKING / SUCCESS / ERROR + Mini-HUD)"]
    G --> P["Paleta de Comandos (Ctrl+K)"]
    G --> M["17 Abas Modulares (RPA, OCR, IA Offline, Radar, Telemetria)"]
    M --> D[("SQLite Demo Local + mock_data/ Read-Only")]
```

---

## Contas RBAC no Modo DEMO (Sem Rede Corporativa)

Na primeira execução, o banco SQLite local (`%LOCALAPPDATA%\JarvisUNIP_Demo\`) provisiona automaticamente **3 perfis RBAC** para você testar a segregação de acesso:

| Perfil RBAC | Login Demo | Senha Padrão | O que libera |
|---|---|---|---|
| **CRIADOR (ADMIN)** | `criador@demo.local` | `Demo@2026` | Acesso total às **17 abas**, incluindo **🛡️ Administração**, gestão de usuários, permissões por aba e auditoria. |
| **GERENTE** | `gerente@demo.local` | `Demo@2026` | Acesso gerencial (Hub, Repasse, Restituição, Assinaturas, Agenda, Radar, Telemetria). **Administração bloqueada.** |
| **USER (Operador)** | `operador@demo.local` | `Demo@2026` | Acesso operacional conforme setor/permissões liberadas. **Administração bloqueada.** |

*(Você pode sobrescrever a senha inicial via variável de ambiente `CENTRAL_EAD_ADMIN_PASSWORD`.)*

---

## Descrição das Telas & Módulos

- **Abertura Tecnológica (`JarvisSplashScreen`)**: janela borderless com núcleo orbital animado e telemetria real de boot (banco SQLite, matriz RBAC e status de `mock_data/`).
- **Tela de Login HUD (`AuthDialog`)**: visual dark-glass de alto contraste, badge dinâmico de perfil RBAC, botão exibir/ocultar senha (`👁`), medidor de força de senha no cadastro e troca obrigatória.
- **Cabeçalho HUD & Robô Trabalhando (`src/jarvis_hud.py`)**:
  - Alternância instantânea **☀️ UNIP Claro ↔ 🌌 HUD Dark** (`Ctrl+Shift+T`) e botão **🔊 SOM / 🔇 MUTE**.
  - Widget animado reagindo aos 4 estados (**`IDLE`**, **`WORKING`**, **`SUCCESS`**, **`ERROR`**) com equalizador espectral, scanner neural, frases bem-humoradas e **📌 Mini-HUD Flutuante** (`Ctrl+Shift+M`).
  - **Paleta de Comandos (`Ctrl+K`)** e **Consoles Turbinados** (coloração sintática, busca instantânea, cópia e exportação segura).
- **Novos Módulos Futuristas (`src/jarvis_modulos_futuro.py`)**:
  - **📡 Radar de Anomalias**: monitora em modo somente leitura as quarentenas de `mock_data/WARNING/`, pendências de fluxo e latência dos diretórios.
  - **🛰️ Telemetria & Console Rápido**: feed unificado de logs da sessão em modo delta + console rápido do assistente offline.
- **Módulos Operacionais Integrados (`src/jarvis_app.py`)**:
  - **🏦 Hub Financeiro** · **📊 Repasse Anual** · **🤖 JARVIS IA (100% Offline)** · **🖨️ Extrator de Notas (OCR + Carimbo)** · **🏢 Consulta CNPJ / Polo** · **🔄 Atualizador CNPJ** · **🎓 Lyceum (RA × Polo)** · **💰 Consulta Restituições** · **💰 Restituição Alunos (Bridge CDP)** · **✍️ Documentos para Assinatura** · **📅 Agenda & Avisos** · **💳 Tratamento Baixa Cartão** · **💸 Conciliação PIX** · **⚙️ Configurações** · **🛡️ Administração & Auditoria**.

---

## Como Rodar em Desenvolvimento

```powershell
# 1. Instalar dependências
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt

# 2. Executar em Modo DEMO (usa mock_data/ automaticamente)
python src/jarvis_app.py
```

---

## Como Gerar o Executável Demo (PyInstaller)

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\build_demo_exe.ps1
```

O script empacota `src/jarvis_app.py`, `src/jarvis_hud.py`, `src/jarvis_modulos_futuro.py`, `assets/` e `mock_data/` em `release/JARVIS_UNIP_DEMO.exe` (`--onefile --noconsole`).

---

## Estrutura do Projeto

```text
jarvis-unip-portfolio/
├── assets/
│   ├── jarvis_unip_logo.png
│   └── jarvis_unip.ico
├── docs/
│   └── ARQUITETURA.md
├── mock_data/
│   ├── sample_cnpj_polos.xlsx
│   ├── sample_lyceum_ra.xlsx
│   ├── sample_repasse.xlsx
│   ├── sample_restituicoes.xlsx
│   └── WARNING/                      # Quarentenas fictícias para o Radar
├── scripts/
│   └── build_demo_exe.ps1            # Build PyInstaller pronto
├── src/
│   ├── jarvis_app.py
│   ├── jarvis_hud.py
│   ├── jarvis_modulos_futuro.py
│   ├── protheus_restituicoes_modulo.py
│   └── jarvis_observer.py
├── config.example.json
├── requirements.txt
├── .gitignore
├── LICENSE
└── README.md
```

---

## Autor

**João Pedro Barbosa** — Engenharia de Automação Financeira, RPA & Sistemas Corporativos em Python.
