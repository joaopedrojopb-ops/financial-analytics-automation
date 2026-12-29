"""Bridge fino entre a aba 'Restituição Alunos' do Central EAD / J.A.R.V.I.S. UNIP
e o módulo único `aprendizado do protheus\\lote_restituicoes_assistido.py`.

Segurança:
- Planilha `sample_restituicoes.xlsx` aberta estritamente em `read_only=True, data_only=True`.
- Zero escrita em `./mock_data/fechamento/`, `./mock_data/MOCK_REPASSE` ou `.xlsx`/`.xls`.
- LGPD ativo e logs em modo delta.
"""

from __future__ import annotations

import importlib
import os
import sys
import threading
from collections import Counter
from pathlib import Path
from typing import Any, Callable, Optional

import openpyxl

RAIZ_APP_PADRAO = Path(r".\mock_data")
UNC_APP_PADRAO = Path(r".\mock_data")
PLANILHA_RESTITUICOES_PADRAO = Path(r".\mock_data\sample_restituicoes.xlsx")
ABA_FILA_PADRAO = "Fila_Lancamento"
CDP_URL_PADRAO = "http://127.0.0.1:9222"


def _resolver_pasta_protheus(raiz_app: Optional[str] = None) -> Path:
    candidatos = []
    if raiz_app:
        candidatos.append(Path(raiz_app) / "aprendizado do protheus")
    candidatos.append(RAIZ_APP_PADRAO / "aprendizado do protheus")
    candidatos.append(UNC_APP_PADRAO / "aprendizado do protheus")
    for cand in candidatos:
        if (cand / "lote_restituicoes_assistido.py").is_file():
            return cand
    return candidatos[0]


def validar_caminho_escrita_permitido(caminho: Path, raiz_app: Optional[str] = None) -> Path:
    """Garante zero escrita fora de `CENTRAL EAD – APLICATIVO` (bloqueia ./mock_data/fechamento/, Repasse SEPI/SEI e .xlsx)."""
    p_str = os.path.normcase(os.path.abspath(str(caminho)))
    if p_str.endswith(".xlsx") or p_str.endswith(".xls"):
        raise PermissionError("Escrita em planilhas Excel (.xlsx/.xls) é estritamente proibida.")
    if p_str.startswith("./mock_data/fechamento") or "mock_repasse" in p_str:
        raise PermissionError("Escrita proibida em ./mock_data/fechamento/ ou ./mock_data/MOCK_REPASSE.")
    raizes_permitidas = [
        os.path.normcase(os.path.abspath(str(RAIZ_APP_PADRAO))),
        os.path.normcase(os.path.abspath(str(UNC_APP_PADRAO))),
    ]
    if raiz_app:
        raizes_permitidas.append(os.path.normcase(os.path.abspath(str(raiz_app))))
    if not any(p_str.startswith(r) for r in raizes_permitidas):
        raise PermissionError(f"Escrita fora da raiz permitida do aplicativo: {caminho}")
    return caminho


def carregar_modulo_lote_protheus(raiz_app: Optional[str] = None) -> Any:
    pasta = _resolver_pasta_protheus(raiz_app)
    if not (pasta / "lote_restituicoes_assistido.py").is_file():
        raise FileNotFoundError(f"lote_restituicoes_assistido.py não encontrado em: {pasta}")
    pasta_str = str(pasta)
    if pasta_str not in sys.path:
        sys.path.insert(0, pasta_str)
    if "lote_restituicoes_assistido" in sys.modules:
        return importlib.reload(sys.modules["lote_restituicoes_assistido"])
    return importlib.import_module("lote_restituicoes_assistido")


def _emitir_delta(
    callback_log: Optional[Callable[[str], None]],
    estado_delta: Optional[dict[str, str]],
    chave: str,
    mensagem: str,
) -> None:
    if callback_log is None:
        return
    if estado_delta is not None:
        if estado_delta.get(chave) == mensagem:
            return
        estado_delta[chave] = mensagem
    callback_log(mensagem)


def diagnosticar_fila_protheus(
    caminho_xlsx: Optional[str] = None,
    aba: str = ABA_FILA_PADRAO,
    raiz_app: Optional[str] = None,
    callback_log: Optional[Callable[[str], None]] = None,
    estado_delta: Optional[dict[str, str]] = None,
) -> dict[str, Any]:
    """Lê sample_restituicoes.xlsx em read_only=True e retorna prévia completa (Elegíveis, SIM, Deduplicados, Exceções)."""
    lra = carregar_modulo_lote_protheus(raiz_app)
    arq = Path(caminho_xlsx) if caminho_xlsx else lra.PLANILHA_PADRAO
    if not arq.is_file():
        raise FileNotFoundError(f"Planilha não encontrada: {arq}")

    salvos_logs = lra.carregar_ras_ja_salvos_auditoria()

    wb = openpyxl.load_workbook(arq, read_only=True, data_only=True)
    todos_ras: list[tuple[int, str]] = []
    try:
        ws = wb[aba]
        for num_linha, row_cells in enumerate(
            ws.iter_rows(min_row=lra.LINHA_CABECALHO + 1, max_col=len(lra.COLUNAS_ESPERADAS), values_only=False),
            start=lra.LINHA_CABECALHO + 1,
        ):
            if not any(c.value is not None and str(c.value).strip() != "" for c in row_cells):
                continue
            ra_pres, _ = lra._preservar_zeros_esquerda_celula(row_cells[2])
            ra_txt, _ = lra.normalizar_texto_utf8(ra_pres)
            todos_ras.append((num_linha, ra_txt))
    finally:
        wb.close()

    cnt = Counter(ra for _, ra in todos_ras if ra)
    duplicidades = {ra: [ln for ln, r in todos_ras if r == ra] for ra, c in cnt.items() if c > 1}

    itens, stats = lra.carregar_fila_pendente(arq, aba)
    elegiveis_auto: list[dict[str, Any]] = []
    excecoes: list[dict[str, Any]] = []
    erros_bloq: list[dict[str, Any]] = []
    ja_em_log: list[dict[str, Any]] = []
    linhas_preview: list[dict[str, Any]] = []

    for it in itens:
        excs = lra.excecoes_bloqueantes_auto(it)
        if it["erros"]:
            situacao = "ERRO"
        elif it["ra"] in salvos_logs:
            situacao = "DEDUPLICADO (LOG)"
        elif excs:
            situacao = "EXCEÇÃO (SOBERANA)"
        else:
            situacao = "ELEGÍVEL"

        resumo = {
            "linha_excel": it["linha_excel"],
            "ra": it["ra"],
            "nome_mascarado": it["nome_mascarado"],
            "banco_chq": it["banco_chq"],
            "agencia": f"{it['agencia_chq']}-{it['agencia_dg']}" if it["agencia_dg"] else it["agencia_chq"],
            "conta": f"{it['conta_chq']}-{it['conta_dg']}" if it["conta_dg"] else it["conta_chq"],
            "obs": it["observacao_aba_outros"],
            "situacao": situacao,
            "erros": list(it["erros"]),
            "excecoes": list(excs),
        }
        linhas_preview.append(resumo)
        if it["erros"]:
            erros_bloq.append(resumo)
        elif it["ra"] in salvos_logs:
            ja_em_log.append(resumo)
        elif excs:
            excecoes.append(resumo)
        else:
            elegiveis_auto.append(resumo)

    ck = lra.carregar_checkpoint()
    resultado = {
        "planilha": str(arq),
        "aba": aba,
        "total_linhas_com_dados": stats["total_linhas_com_dados"],
        "ja_lancados_sim": stats["ja_lancados_sim"],
        "pendentes_excel": stats["selecionados_para_lote"],
        "elegiveis_auto": elegiveis_auto,
        "excecoes": excecoes,
        "erros_bloqueantes": erros_bloq,
        "ja_salvos_em_log": ja_em_log,
        "duplicidades": duplicidades,
        "linhas_preview": linhas_preview,
        "checkpoint": ck,
    }

    msg = (
        f"📊 Prévia (read_only=True | LGPD): total={resultado['total_linhas_com_dados']} | "
        f"SIM={resultado['ja_lancados_sim']} | Elegíveis={len(elegiveis_auto)} | "
        f"Deduplicados={len(ja_em_log)} | Exceções={len(excecoes)} | Duplicidades={len(duplicidades)}"
    )
    _emitir_delta(callback_log, estado_delta, "diag_resumo", msg)
    return resultado


def executar_lote_protheus_cdp(
    caminho_xlsx: Optional[str] = None,
    aba: str = ABA_FILA_PADRAO,
    cdp_url: str = CDP_URL_PADRAO,
    linhas_expr: Optional[str] = None,
    incluir_excecoes: bool = True,
    somente_dry_run: bool = True,
    sem_salvar: bool = False,
    retomar_checkpoint: bool = False,
    aceitar_sx7_loja: bool = True,
    limite: Optional[int] = None,
    filtro_ra: Optional[str] = None,
    raiz_app: Optional[str] = None,
    stop_event: Optional[threading.Event] = None,
    callback_log: Optional[Callable[[str], None]] = None,
    estado_delta: Optional[dict[str, str]] = None,
    usuario_executor: str = "SISTEMA",
) -> dict[str, Any]:
    """Delega integralmente ao motor único `lote_restituicoes_assistido.executar_lote_cdp`."""
    lra = carregar_modulo_lote_protheus(raiz_app)
    if not somente_dry_run:
        validar_caminho_escrita_permitido(lra.ARQUIVO_AUDITORIA_CSV, raiz_app=raiz_app)
        validar_caminho_escrita_permitido(lra.PASTA_LOGS / "baixa_sugerida_check.csv", raiz_app=raiz_app)

    linhas_set = lra.parsear_especificacao_linhas(linhas_expr)
    return lra.executar_lote_cdp(
        caminho_xlsx=Path(caminho_xlsx) if caminho_xlsx else None,
        nome_aba=aba,
        cdp_url=cdp_url,
        linhas_filtro=linhas_set,
        filtro_ra=filtro_ra,
        limite=limite,
        somente_dry_run=somente_dry_run,
        sem_salvar=sem_salvar,
        retomar_checkpoint=retomar_checkpoint,
        aceitar_sx7_loja=aceitar_sx7_loja,
        planilha_soberana=incluir_excecoes,
        interativo_cli=False,
        stop_event=stop_event,
        callback_log=callback_log,
        estado_delta=estado_delta,
        usuario_executor=usuario_executor,
    )


def pular_linha_checkpoint_protheus(raiz_app: Optional[str] = None, motivo: str = "Pulado via GUI") -> Optional[dict[str, Any]]:
    lra = carregar_modulo_lote_protheus(raiz_app)
    validar_caminho_escrita_permitido(lra.ARQUIVO_CHECKPOINT, raiz_app=raiz_app)
    return lra.pular_linha_checkpoint(motivo=motivo)
