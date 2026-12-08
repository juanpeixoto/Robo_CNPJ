from __future__ import annotations

import argparse
import ctypes
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
import queue
import random
import sqlite3
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext, ttk
from typing import Callable, Sequence
from urllib.parse import quote

SCRIPT_DIR = Path(__file__).resolve().parent
if str(SCRIPT_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPT_DIR))

from processador import exportar_excel_seguro, garantir_coluna_erro_detalhe  # noqa: E402
from telefone import classificar_telefone, limpar_digitos  # noqa: E402

# Caminhos relativos a raiz do projeto
BASE_DIR = SCRIPT_DIR.parent
BANCO_DADOS = BASE_DIR / "Contatos_Oficiais.db"
EXCEL_SAIDA = BASE_DIR / "Contatos_CRM.xlsx"
PERFIL_WHATSAPP_DIR = BASE_DIR / "whatsapp_session"
PASTA_BACKUPS = BASE_DIR / "backups"
MAX_BACKUPS_LOCAIS = 15

# Regras de seguranca e operacao
DDD_PRIORITARIO = "51"  # Apenas Porto Alegre nesta etapa
LIMITE_MAXIMO_DIA = 50
TIMEOUT_LOGIN_WHATSAPP = 90   # Segundos maximos aguardando QR Code na primeira vez
TIMEOUT_CONVERSA_SEG = 35     # Segundos maximos aguardando abrir a conversa
INTERVALO_MIN_SEG = 60        # 1 minuto
INTERVALO_MAX_SEG = 900       # 15 minutos
INTERVALO_DRY_RUN_SEG = 2

EXTENSOES_IMAGEM_VALIDAS = {".png", ".jpg", ".jpeg", ".webp"}
EXTENSOES_DOCUMENTO_VALIDAS = {".pdf"}
EXTENSOES_ANEXO_VALIDAS = EXTENSOES_IMAGEM_VALIDAS | EXTENSOES_DOCUMENTO_VALIDAS
VK_ESCAPE = 0x1B

MENSAGEM_PADRAO = (
    "Olá{saudacao_nome}! Tudo bem?\n"
    "Entro em contato para apresentar uma solução voltada para clínicas e "
    "profissionais de odontologia em Porto Alegre. Podemos conversar rapidamente?"
)

# Mensagens conhecidas do WhatsApp Web quando o numero nao existe / nao tem conta
TEXTOS_NUMERO_INVALIDO = (
    "o número de telefone compartilhado por url é inválido",
    "número de telefone compartilhado por url é inválido",
    "número de telefone inválido",
    "phone number shared via url is invalid",
    "não está no whatsapp",
    "isn't on whatsapp",
)

SELETORES_CAIXA_MENSAGEM = (
    'footer div[contenteditable="true"][role="textbox"]',
    'div[contenteditable="true"][data-tab="10"]',
    'footer [data-testid="conversation-compose-box-input"]',
)

SELETORES_BOTAO_ENVIAR = (
    'footer button[aria-label="Enviar"]',
    'footer button[aria-label="Send"]',
    'footer div[role="button"][aria-label*="Enviar" i]',
    'footer div[role="button"][aria-label*="Send" i]',
    'footer [data-testid="compose-btn-send"]',
    'footer span[data-icon="wds-ic-send-filled"]',
    'footer span[data-icon="send"]',
)

SELETORES_BOTAO_ANEXAR = (
    'footer button[title="Anexar"]',
    'footer button[title="Attach"]',
    'footer button[aria-label*="Anexar" i]',
    'footer button[aria-label*="Attach" i]',
    'footer div[role="button"][aria-label*="Anexar" i]',
    'footer div[role="button"][aria-label*="Attach" i]',
    'footer span[data-icon="wds-ic-plus"]',
    'footer span[data-icon="plus-rounded"]',
    'footer span[data-icon="plus"]',
    'footer span[data-icon="clip"]',
    'footer span[data-icon="attach-menu-plus"]',
)

SELETORES_MENU_FOTOS_VIDEOS = (
    'li:has-text("Fotos e vídeos")',
    'li:has-text("Photos & videos")',
    'li:has-text("Mídia")',
    'li:has-text("Midia")',
    'li:has-text("Media")',
    '[role="menuitem"]:has-text("Fotos e vídeos")',
    '[role="menuitem"]:has-text("Photos & videos")',
    '[role="menuitem"]:has-text("Mídia")',
    '[role="menuitem"]:has-text("Midia")',
    '[role="menuitem"]:has-text("Media")',
    'span:has-text("Fotos e vídeos")',
    'span:has-text("Photos & videos")',
    'span:has-text("Mídia")',
    'span:has-text("Midia")',
    'span:has-text("Media")',
)

SELETORES_MENU_DOCUMENTO = (
    'li:has-text("Documento")',
    'li:has-text("Documentos")',
    'li:has-text("Document")',
    'li:has-text("Arquivo")',
    'li:has-text("Arquivos")',
    '[role="menuitem"]:has-text("Documento")',
    '[role="menuitem"]:has-text("Documentos")',
    '[role="menuitem"]:has-text("Document")',
    '[role="menuitem"]:has-text("Arquivo")',
    '[role="menuitem"]:has-text("Arquivos")',
    'button:has-text("Documento")',
    'button:has-text("Document")',
    'span:has-text("Documento")',
    'span:has-text("Documentos")',
    'span:has-text("Document")',
    'span:has-text("Arquivo")',
)

SELETORES_CAIXA_LEGENDA = (
    'div[contenteditable="true"][aria-placeholder*="legenda" i]',
    'div[contenteditable="true"][aria-placeholder*="caption" i]',
    'div[contenteditable="true"][aria-label*="legenda" i]',
    'div[contenteditable="true"][aria-label*="caption" i]',
    'div[contenteditable="true"][data-lexical-editor="true"]:not(footer div)',
    'div[contenteditable="true"][role="textbox"]:not(footer div)',
)

SELETORES_BOTAO_ENVIAR_MIDIA = (
    'div[role="button"][aria-label="Enviar"]:not(footer *)',
    'div[role="button"][aria-label="Send"]:not(footer *)',
    'button[aria-label="Enviar"]:not(footer *)',
    'button[aria-label="Send"]:not(footer *)',
    'div[role="button"]:has(span[data-icon="wds-ic-send-filled"]):not(footer *)',
    'button:has(span[data-icon="wds-ic-send-filled"]):not(footer *)',
    'span[data-icon="wds-ic-send-filled"]',
    'div[role="button"]:has(span[data-icon="send"]):not(footer *)',
    'button:has(span[data-icon="send"]):not(footer *)',
    'span[data-icon="send"]',
    '[data-testid="media-caption-send-btn"]',
    '[data-testid="send"]',
    'div[role="button"][aria-label*="Enviar" i]:not(footer *)',
    'button[aria-label*="Enviar" i]:not(footer *)',
    'div[role="button"][aria-label*="Send" i]:not(footer *)',
    'button[aria-label*="Send" i]:not(footer *)',
    '[role="button"][title*="Enviar" i]:not(footer *)',
    '[role="button"][title*="Send" i]:not(footer *)',
)

SELETORES_PREVIA_MIDIA = (
    *SELETORES_CAIXA_LEGENDA,
    *SELETORES_BOTAO_ENVIAR_MIDIA,
    'div[role="button"][aria-label="Adicionar arquivo"]',
    'button[aria-label="Adicionar arquivo"]',
    'div[role="button"][aria-label="Add file"]',
    'button[aria-label="Add file"]',
    'div[role="button"][aria-label="Fechar"]',
    'button[aria-label="Fechar"]',
    'div[role="button"][aria-label="Close"]',
    'button[aria-label="Close"]',
)

SELETORES_FECHAR_PREVIA = (
    'div[role="button"][aria-label="Fechar"]',
    'button[aria-label="Fechar"]',
    'div[role="button"][aria-label="Close"]',
    'button[aria-label="Close"]',
    'span[data-icon="wds-ic-close"]',
    'span[data-icon="x-viewer"]',
    'span[data-icon="x"]',
)

SELETORES_LOGADO = (
    "#pane-side",
    '[data-testid="chat-list"]',
    'div[aria-label="Lista de conversas"]',
    'div[aria-label="Chat list"]',
)

SELETORES_ENVIO_PENDENTE = (
    'span[data-icon="msg-time"]',
    'span[data-icon="status-time"]',
    'span[data-icon="wds-ic-clock"]',
    '[data-testid="msg-time"]',
    'span[aria-label="Pendente"]',
    'span[aria-label="Pending"]',
)


class _UploadMultiploNaoSuportado(Exception):
    """Sinaliza que o input de upload rejeitou multiplos arquivos simultaneos."""


@dataclass(frozen=True)
class ContatoEnvio:
    cnpj: str
    nome_fantasia: str
    whatsapp_e164: str
    bairro: str
    ddd: str


@dataclass(frozen=True)
class ResultadoEnvio:
    status: str  # "enviado" | "interrompido" | "erro"
    detalhe: str


def validar_limite(valor: int) -> int:
    """Garante limite inteiro entre 1 e LIMITE_MAXIMO_DIA (50)."""
    if valor < 1:
        raise ValueError("A quantidade de envios deve ser pelo menos 1.")
    if valor > LIMITE_MAXIMO_DIA:
        raise ValueError(f"O limite maximo permitido por dia e {LIMITE_MAXIMO_DIA} envios.")
    return valor


def validar_anexo(caminho_anexo: str | Path | None) -> Path | None:
    """Valida caminho opcional de anexo (.pdf, .png, .jpg, .jpeg, .webp)."""
    if caminho_anexo is None:
        return None
    texto = str(caminho_anexo).strip()
    if not texto:
        return None
    caminho = Path(texto)
    if not caminho.exists() or not caminho.is_file():
        raise ValueError(f"Arquivo de anexo nao encontrado: {caminho}")
    if caminho.suffix.lower() not in EXTENSOES_ANEXO_VALIDAS:
        exts = ", ".join(sorted(EXTENSOES_ANEXO_VALIDAS))
        raise ValueError(f"Formato de arquivo nao suportado ({caminho.suffix}). Use: {exts}")
    return caminho


def validar_anexos(
    caminhos: Sequence[str | Path] | str | Path | None,
) -> tuple[str, list[Path]]:
    """Valida anexos garantindo 1 PDF OU 1+ imagens (sem misturar tipos).

    Retorna (tipo, lista_paths) onde tipo e 'texto', 'pdf' ou 'imagem'.
    """
    if caminhos is None:
        return "texto", []
    if isinstance(caminhos, (str, Path)):
        item = validar_anexo(caminhos)
        if item is None:
            return "texto", []
        tipo = "pdf" if item.suffix.lower() in EXTENSOES_DOCUMENTO_VALIDAS else "imagem"
        return tipo, [item]

    validos: list[Path] = []
    vistas: set[Path] = set()
    tem_pdf = False
    tem_img = False

    for bruto in caminhos:
        arq = validar_anexo(bruto)
        if arq is None:
            continue
        chave = arq.resolve()
        if chave in vistas:
            continue
        vistas.add(chave)
        if arq.suffix.lower() in EXTENSOES_DOCUMENTO_VALIDAS:
            tem_pdf = True
        else:
            tem_img = True
        validos.append(arq)

    if not validos:
        return "texto", []
    if tem_pdf and tem_img:
        raise ValueError(
            "Nao e permitido misturar PDF e imagens no mesmo envio. "
            "Clique em 'Limpar' antes de trocar o tipo de anexo."
        )
    if tem_pdf and len(validos) > 1:
        raise ValueError("Selecione apenas 1 arquivo PDF por envio.")
    return ("pdf" if tem_pdf else "imagem"), validos


def validar_imagem(caminho_imagem: str | Path | None) -> Path | None:
    """Valida caminho opcional de imagem (.png, .jpg, .jpeg, .webp)."""
    if caminho_imagem is None:
        return None
    texto = str(caminho_imagem).strip()
    if not texto:
        return None
    caminho = Path(texto)
    if not caminho.exists() or not caminho.is_file():
        raise ValueError(f"Arquivo de imagem nao encontrado: {caminho}")
    if caminho.suffix.lower() not in EXTENSOES_IMAGEM_VALIDAS:
        exts = ", ".join(sorted(EXTENSOES_IMAGEM_VALIDAS))
        raise ValueError(f"Formato de imagem nao suportado ({caminho.suffix}). Use: {exts}")
    return caminho


def validar_imagens(
    caminhos: Sequence[str | Path] | str | Path | None,
) -> list[Path]:
    """Valida uma ou varias imagens, preservando a ordem e removendo duplicatas."""
    if caminhos is None:
        return []
    if isinstance(caminhos, (str, Path)):
        item = validar_imagem(caminhos)
        return [item] if item is not None else []

    validas: list[Path] = []
    vistas: set[Path] = set()
    for bruto in caminhos:
        img = validar_imagem(bruto)
        if img is not None:
            chave = img.resolve()
            if chave not in vistas:
                vistas.add(chave)
                validas.append(img)
    return validas


def resumir_anexos(anexos: Sequence[Path], limite_nomes: int = 3) -> str:
    """Gera resumo curto e legivel dos anexos selecionados (PDF ou imagens)."""
    qtd = len(anexos)
    if qtd == 0:
        return "Nenhum anexo selecionado (envio apenas de texto)"
    if qtd == 1 and anexos[0].suffix.lower() in EXTENSOES_DOCUMENTO_VALIDAS:
        return f"1 PDF: {anexos[0].name}"
    if qtd == 1:
        return f"1 imagem: {anexos[0].name}"
    nomes = ", ".join(p.name for p in anexos[:limite_nomes])
    if qtd > limite_nomes:
        nomes += f" (+{qtd - limite_nomes})"
    return f"{qtd} imagens: {nomes}"


def resumir_imagens(imagens: Sequence[Path], limite_nomes: int = 3) -> str:
    """Alias retrocompativel para resumir_anexos."""
    return resumir_anexos(imagens, limite_nomes=limite_nomes)


def normalizar_numero_avulso(numero_bruto: str) -> str:
    """Normaliza telefone avulso para +55DD9XXXXXXXX (adiciona 9 em celular de 8 digitos)."""
    digitos = limpar_digitos(numero_bruto)
    if not digitos:
        raise ValueError(
            "Informe um numero de telefone com DDD (ex.: +55 51 99999-0000 ou 51 9999-0000)."
        )

    # Remove zero a esquerda do DDD (ex.: 051999990000 -> 51999990000)
    if digitos.startswith("0") and len(digitos) in (11, 12):
        digitos = digitos[1:]

    resultado = classificar_telefone("", digitos)
    if resultado.tipo_telefone != "celular" or not resultado.whatsapp_e164:
        detalhes = {
            "telefone_fixo": "O numero informado parece ser um telefone fixo (nao celular).",
            "numero_ficticio": "O numero informado parece ficticio/invalido.",
            "ddd_invalido": "DDD invalido ou ausente. Informe com DDD (ex.: +55 51 99999-0000).",
            "comprimento_invalido": "Quantidade de digitos invalida. Use DDD + 8 ou 9 digitos (ex.: +55 51 99999-0000).",
            "prefixo_invalido": "Prefixo de celular invalido. Verifique o numero informado.",
        }
        msg = detalhes.get(
            resultado.motivo,
            "Numero invalido. Informe com DDD (ex.: +55 51 99999-0000 ou 51 9999-0000).",
        )
        raise ValueError(msg)

    return resultado.whatsapp_e164


def formatar_mensagem(template: str, nome_fantasia: str) -> str:
    """Formata a mensagem lidando com nomes vazios sem deixar espacos sobrando."""
    nome_limpo = (nome_fantasia or "").strip()
    saudacao_nome = f", {nome_limpo.title()}" if nome_limpo else ""
    try:
        return template.format(
            saudacao_nome=saudacao_nome,
            nome=nome_limpo.title() if nome_limpo else "tudo bem",
        ).strip()
    except KeyError:
        return template.strip()


def validar_telefone_e164_envio(whatsapp_e164: str) -> tuple[bool, str]:
    """Valida previamente o numero antes de abrir o Playwright (exige +55 + DDD + 9 digitos)."""
    texto = (whatsapp_e164 or "").strip()
    if not texto:
        return False, "telefone vazio"
    if not texto.startswith("+55"):
        return False, f"numero fora do padrao +55 ({texto})"
    digitos = limpar_digitos(texto)
    if len(digitos) != 13 or not digitos.startswith("55"):
        return False, f"comprimento invalido para celular BR ({texto})"
    res = classificar_telefone("", digitos)
    if res.tipo_telefone != "celular" or res.whatsapp_e164 != f"+{digitos}":
        return False, f"numero nao classificado como celular valido ({res.motivo})"
    return True, "ok"


def criar_backup_banco(
    caminho_banco: Path = BANCO_DADOS,
    pasta_backups: Path = PASTA_BACKUPS,
    manter_ultimos: int = MAX_BACKUPS_LOCAIS,
) -> Path:
    """Gera copia de seguranca consistente do SQLite antes de iniciar um lote real."""
    if not caminho_banco.exists():
        raise FileNotFoundError(f"Banco nao encontrado para backup: {caminho_banco}")

    pasta_backups.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    destino = pasta_backups / f"{caminho_banco.stem}_{timestamp}{caminho_banco.suffix}"

    origem = sqlite3.connect(f"file:{caminho_banco}?mode=ro", uri=True)
    copia = sqlite3.connect(destino)
    try:
        origem.backup(copia)
    finally:
        copia.close()
        origem.close()

    # Mantem apenas os N backups mais recentes
    if manter_ultimos > 0:
        existentes = sorted(
            pasta_backups.glob(f"{caminho_banco.stem}_*{caminho_banco.suffix}"),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        for antigo in existentes[manter_ultimos:]:
            try:
                antigo.unlink()
            except OSError:
                pass

    return destino


def obter_resumo_base_poa(conn: sqlite3.Connection) -> dict[str, int]:
    """Retorna contagem rapida de pendentes, enviados e erros para Porto Alegre (DDD 51)."""
    cur = conn.cursor()
    pendentes = cur.execute(
        """
        SELECT COUNT(*)
        FROM contatos
        WHERE DDD = ?
          AND Pronto_Disparo = 1
          AND Ja_Falou = 'N'
          AND Status_Envio = 'pendente'
          AND Opt_Out = 0
          AND COALESCE(WhatsApp_E164, '') != ''
        """,
        (DDD_PRIORITARIO,),
    ).fetchone()[0]
    enviados = cur.execute(
        """
        SELECT COUNT(*)
        FROM contatos
        WHERE DDD = ?
          AND (Ja_Falou = 'S' OR Status_Envio = 'enviado')
        """,
        (DDD_PRIORITARIO,),
    ).fetchone()[0]
    erros = cur.execute(
        """
        SELECT COUNT(*)
        FROM contatos
        WHERE DDD = ?
          AND Status_Envio = 'erro'
        """,
        (DDD_PRIORITARIO,),
    ).fetchone()[0]
    return {"pendentes": pendentes, "enviados": enviados, "erros": erros}


def contar_pendentes_poa(conn: sqlite3.Connection) -> int:
    return obter_resumo_base_poa(conn)["pendentes"]


def classificar_erro_envio(detalhe: str) -> str:
    """Classifica o erro em um codigo especifico + resumo para gravar em Erro_Detalhe."""
    texto = (detalhe or "").strip()
    lower = texto.lower()
    if lower.startswith("telefone_invalido:") or "telefone vazio" in lower or "fora do padrao +55" in lower or "celular valido" in lower:
        codigo = "telefone_invalido"
    elif "sem whatsapp" in lower or "numero invalido" in lower or "url é inválido" in lower:
        codigo = "sem_whatsapp"
    elif "qr code" in lower or "desconectada" in lower:
        codigo = "sessao_desconectada"
    elif "ao abrir conversa" in lower:
        codigo = "timeout_conversa"
    elif "pre-visualizacao" in lower or "etapa 'confirmacao'" in lower or "nao carregou a tempo" in lower:
        codigo = "timeout_midia"
    elif "etapa 'legenda'" in lower or "campo de legenda" in lower:
        codigo = "erro_legenda"
    elif "etapa 'upload'" in lower or "etapa 'anexar'" in lower or "etapa 'botao enviar'" in lower:
        codigo = "erro_upload"
    else:
        codigo = "erro_temporario"
    if texto.lower().startswith(f"{codigo}:"):
        return texto
    return f"{codigo}: {texto}" if texto else codigo


def buscar_contatos_poa(conn: sqlite3.Connection, limite: int) -> list[ContatoEnvio]:
    """Busca contatos pendentes e prontos do DDD 51, priorizando quem tem Nome_Fantasia preenchido."""
    limite_validado = validar_limite(limite)
    cur = conn.cursor()
    rows = cur.execute(
        """
        SELECT CNPJ, COALESCE(Nome_Fantasia, ''), WhatsApp_E164, COALESCE(Bairro, ''), DDD
        FROM contatos
        WHERE DDD = ?
          AND Pronto_Disparo = 1
          AND Ja_Falou = 'N'
          AND Status_Envio = 'pendente'
          AND Opt_Out = 0
          AND COALESCE(WhatsApp_E164, '') != ''
        ORDER BY
            CASE WHEN TRIM(COALESCE(Nome_Fantasia, '')) != '' THEN 0 ELSE 1 END ASC,
            Nome_Fantasia ASC,
            CNPJ ASC
        LIMIT ?
        """,
        (DDD_PRIORITARIO, limite_validado),
    ).fetchall()
    return [ContatoEnvio(*row) for row in rows]


def registrar_envio_sucesso(conn: sqlite3.Connection, cnpj: str) -> None:
    garantir_coluna_erro_detalhe(conn)
    agora = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE contatos
        SET Ja_Falou = 'S',
            Status_Envio = 'enviado',
            Erro_Detalhe = NULL,
            Tentativas = COALESCE(Tentativas, 0) + 1,
            Ultimo_Envio_Em = ?,
            Pronto_Disparo = 0
        WHERE CNPJ = ?
        """,
        (agora, cnpj),
    )
    conn.commit()


def registrar_envio_erro(conn: sqlite3.Connection, cnpj: str, detalhe_erro: str = "") -> str:
    garantir_coluna_erro_detalhe(conn)
    motivo = classificar_erro_envio(detalhe_erro)
    agora = datetime.now().isoformat(timespec="seconds")
    conn.execute(
        """
        UPDATE contatos
        SET Status_Envio = 'erro',
            Erro_Detalhe = ?,
            Tentativas = COALESCE(Tentativas, 0) + 1,
            Ultimo_Envio_Em = ?
        WHERE CNPJ = ?
        """,
        (motivo, agora, cnpj),
    )
    conn.commit()
    return motivo


class MonitorEscGlobal:
    """Monitora a tecla ESC no Windows mesmo quando o navegador esta em foco."""

    def __init__(self, stop_event: threading.Event, on_stop: Callable[[str], None] | None = None) -> None:
        self._stop_event = stop_event
        self._on_stop = on_stop
        self._encerrar_monitor = threading.Event()
        self._thread: threading.Thread | None = None

    def iniciar(self) -> None:
        if sys.platform != "win32":
            return
        try:
            ctypes.windll.user32.GetAsyncKeyState(VK_ESCAPE)
        except Exception:
            return

        self._encerrar_monitor.clear()
        self._thread = threading.Thread(target=self._loop, daemon=True)
        self._thread.start()

    def _loop(self) -> None:
        user32 = ctypes.windll.user32
        while not self._encerrar_monitor.is_set() and not self._stop_event.is_set():
            if user32.GetAsyncKeyState(VK_ESCAPE) & 0x8000:
                if not self._stop_event.is_set():
                    self._stop_event.set()
                    if self._on_stop:
                        self._on_stop("[EMERGENCIA] Tecla ESC detectada! Interrompendo operacao com seguranca...")
                break
            time.sleep(0.1)

    def encerrar(self) -> None:
        self._encerrar_monitor.set()


def aguardar_com_interrupcao(
    segundos: float,
    stop_event: threading.Event,
    on_tick: Callable[[int], None] | None = None,
) -> bool:
    """Aguarda `segundos` verificando `stop_event` a cada 0,2s. Retorna True se interrompido."""
    inicio = time.monotonic()
    ultimo_restante = -1
    while True:
        if stop_event.is_set():
            return True
        decorrido = time.monotonic() - inicio
        restante = int(max(0, round(segundos - decorrido)))
        if on_tick and restante != ultimo_restante:
            on_tick(restante)
            ultimo_restante = restante
        if decorrido >= segundos:
            return False
        time.sleep(0.2)


class SessaoWhatsAppPlaywright:
    """Gerencia uma sessao persistente do WhatsApp Web via Playwright (Chromium)."""

    def __init__(
        self,
        perfil_dir: Path = PERFIL_WHATSAPP_DIR,
        stop_event: threading.Event | None = None,
        log: Callable[[str], None] = print,
        on_etapa: Callable[[str, str], None] | None = None,
    ) -> None:
        self.perfil_dir = perfil_dir
        self.stop_event = stop_event or threading.Event()
        self.log = log
        self.on_etapa = on_etapa
        self._pw = None
        self._context = None
        self._page = None

    def _etapa(self, texto: str, nivel: str = "info") -> None:
        if self.on_etapa:
            self.on_etapa(texto, nivel)

    def __enter__(self) -> SessaoWhatsAppPlaywright:
        self.abrir()
        return self

    def __exit__(self, exc_type, exc, tb) -> None:
        self.fechar()

    def abrir(self) -> None:
        try:
            from playwright.sync_api import sync_playwright
        except Exception as exc:
            raise RuntimeError(
                f"Playwright nao esta instalado ({type(exc).__name__}: {exc}). "
                "Execute `setup.bat` ou `.venv\\Scripts\\python.exe -m pip install playwright` "
                "e `.venv\\Scripts\\python.exe -m playwright install chromium`."
            ) from exc

        self.perfil_dir.mkdir(parents=True, exist_ok=True)
        self.log(f"Abrindo navegador Playwright (perfil persistente: {self.perfil_dir.name})...")
        self._etapa("Abrindo navegador Playwright...", "info")

        self._pw = sync_playwright().start()
        try:
            self._context = self._pw.chromium.launch_persistent_context(
                user_data_dir=str(self.perfil_dir),
                headless=False,
                viewport={"width": 1200, "height": 820},
                args=["--disable-notifications"],
            )
        except Exception as exc:
            self.fechar()
            raise RuntimeError(
                f"Nao foi possivel iniciar o Chromium do Playwright: {exc}. "
                "Se for a primeira vez, rode: `.venv\\Scripts\\python.exe -m playwright install chromium` "
                "e verifique se nao ha outra janela do robo ja aberta usando o mesmo perfil."
            ) from exc

        self._page = self._context.pages[0] if self._context.pages else self._context.new_page()
        self._garantir_login()

    def fechar(self) -> None:
        if self._context is not None:
            try:
                self._context.close()
            except Exception:
                pass
            self._context = None
            self._page = None
        if self._pw is not None:
            try:
                self._pw.stop()
            except Exception:
                pass
            self._pw = None

    def _localizar_primeiro_visivel_com_seletor(
        self, seletores: tuple[str, ...]
    ) -> tuple[object | None, str]:
        assert self._page is not None
        for seletor in seletores:
            loc = self._page.locator(seletor).first
            try:
                if loc.is_visible(timeout=200):
                    return loc, seletor
            except Exception:
                continue
        return None, ""

    def _localizar_primeiro_visivel(self, seletores: tuple[str, ...]):
        loc, _ = self._localizar_primeiro_visivel_com_seletor(seletores)
        return loc

    def _localizar_input_midia(self, permitir_multiplo: bool):
        """Localiza EXCLUSIVAMENTE o input de 'Midia / Fotos e videos' (nunca o de figurinhas)."""
        assert self._page is not None
        # No WhatsApp Web, o input de Midia / Fotos e videos aceita image E video;
        # o input de Nova figurinha aceita apenas image (sem video).
        candidatos_menu = (
            'li:has-text("Fotos e vídeos") input[type="file"]',
            'li:has-text("Photos & videos") input[type="file"]',
            'li:has-text("Mídia") input[type="file"]',
            'li:has-text("Midia") input[type="file"]',
            'li:has-text("Media") input[type="file"]',
            '[role="menuitem"]:has-text("Fotos e vídeos") input[type="file"]',
            '[role="menuitem"]:has-text("Photos & videos") input[type="file"]',
            '[role="menuitem"]:has-text("Mídia") input[type="file"]',
            '[role="menuitem"]:has-text("Midia") input[type="file"]',
            '[role="menuitem"]:has-text("Media") input[type="file"]',
        )
        candidatos = (
            (
                'input[type="file"][accept*="image"][accept*="video"][multiple]',
                'input[type="file"][accept*="image"][accept*="video"]',
                *candidatos_menu,
            )
            if permitir_multiplo
            else (
                'input[type="file"][accept*="image"][accept*="video"]',
                *candidatos_menu,
            )
        )
        for seletor in candidatos:
            loc = self._page.locator(seletor).first
            try:
                if loc.count() > 0:
                    return loc, seletor
            except Exception:
                continue
        return None, ""

    def _localizar_input_documento(self):
        """Localiza o input de upload de 'Documento' (aceitando PDF, '*' ou sem restricao de imagem)."""
        assert self._page is not None
        candidatos = (
            'input[type="file"][accept*="pdf" i]',
            'input[type="file"][accept="*"]',
            'input[type="file"]:not([accept])',
            'input[type="file"][accept=""]',
            'li:has-text("Documento") input[type="file"]',
            'li:has-text("Documentos") input[type="file"]',
            'li:has-text("Document") input[type="file"]',
            'li:has-text("Arquivo") input[type="file"]',
            '[role="menuitem"]:has-text("Documento") input[type="file"]',
            '[role="menuitem"]:has-text("Documentos") input[type="file"]',
            '[role="menuitem"]:has-text("Document") input[type="file"]',
            '[role="menuitem"]:has-text("Arquivo") input[type="file"]',
        )
        for seletor in candidatos:
            loc = self._page.locator(seletor).first
            try:
                if loc.count() > 0:
                    return loc, seletor
            except Exception:
                continue

        # Varredura nos inputs ocultos da pagina para encontrar qualquer input que aceite PDF/generico
        try:
            todos = self._page.locator('input[type="file"]')
            qtd = todos.count()
            for idx in range(qtd):
                loc = todos.nth(idx)
                accept = (loc.get_attribute("accept") or "").strip().lower()
                aceita_todos = accept in ("", "*", "*/*")
                aceita_pdf = "pdf" in accept or "application/" in accept
                if aceita_todos or (aceita_pdf and "image/" not in accept):
                    return loc, f'input[type="file"]#{idx}(accept="{accept}")'
        except Exception:
            pass

        return None, ""

    def _abrir_menu_anexos(self, botao_anexar, sel_anexar: str) -> bool:
        """Garante que o menu de anexos (+) da conversa abriu antes de buscar Documento/Midia."""
        assert self._page is not None
        self.log(f"   Abrindo menu de anexos ({sel_anexar})...")
        botao_anexar.click(timeout=5000)

        tentou_reabrir = False
        inicio = time.monotonic()
        while time.monotonic() - inicio < 3.5:
            if self.stop_event.is_set():
                return False

            try:
                if self._page.locator('input[type="file"]').count() > 0:
                    return True
            except Exception:
                pass

            if self._localizar_primeiro_visivel(SELETORES_MENU_DOCUMENTO) is not None:
                return True
            if self._localizar_primeiro_visivel(SELETORES_MENU_FOTOS_VIDEOS) is not None:
                return True

            if not tentou_reabrir and (time.monotonic() - inicio) >= 1.5:
                tentou_reabrir = True
                try:
                    botao_anexar.click(timeout=3000)
                except Exception:
                    pass

            time.sleep(0.25)

        return False

    def _anexar_via_documento(self, caminho_pdf: Path) -> tuple[bool, str]:
        """Anexa um PDF exclusivamente pelo fluxo 'Documento' do WhatsApp Web."""
        assert self._page is not None
        input_doc, sel_input = self._localizar_input_documento()
        if input_doc is not None:
            self.log(f"   Fluxo 'Documento' localizado ({sel_input}). Anexando PDF '{caminho_pdf.name}'...")
            input_doc.set_input_files(str(caminho_pdf))
            return True, sel_input

        item_menu, sel_menu = self._localizar_primeiro_visivel_com_seletor(
            SELETORES_MENU_DOCUMENTO
        )
        if item_menu is not None:
            self.log(f"   Clicando no menu 'Documento' ({sel_menu}) via file chooser para '{caminho_pdf.name}'...")
            with self._page.expect_file_chooser(timeout=5000) as fc_info:
                item_menu.click(timeout=5000)
            fc_info.value.set_files(str(caminho_pdf))
            return True, f"file_chooser:{sel_menu}"

        return False, ""

    def _anexar_via_fotos_e_videos(
        self, arquivos_str: list[str], permitir_multiplo: bool
    ) -> tuple[bool, str]:
        """Anexa arquivos exclusivamente pelo fluxo de 'Midia / Fotos e videos' (evitando figurinhas)."""
        assert self._page is not None
        eh_multiplo = len(arquivos_str) > 1
        payload = arquivos_str[0] if not eh_multiplo else arquivos_str

        input_midia, sel_input = self._localizar_input_midia(permitir_multiplo=permitir_multiplo)
        if input_midia is not None:
            self.log(
                f"   Fluxo 'Midia / Fotos e videos' localizado ({sel_input}). "
                f"Anexando {len(arquivos_str)} arquivo(s) em uma unica operacao..."
            )
            try:
                input_midia.set_input_files(payload)
            except Exception as exc:
                if eh_multiplo:
                    raise _UploadMultiploNaoSuportado(str(exc)) from exc
                raise
            return True, sel_input

        # Fallback: clicar diretamente no item de menu 'Midia' / 'Fotos e videos' interceptando o file chooser
        item_menu, sel_menu = self._localizar_primeiro_visivel_com_seletor(
            SELETORES_MENU_FOTOS_VIDEOS
        )
        if item_menu is not None:
            self.log(
                f"   Clicando no menu 'Midia / Fotos e videos' ({sel_menu}) via file chooser "
                f"para {len(arquivos_str)} arquivo(s)..."
            )
            with self._page.expect_file_chooser(timeout=5000) as fc_info:
                item_menu.click(timeout=5000)
            try:
                fc_info.value.set_files(payload)
            except Exception as exc:
                if eh_multiplo:
                    raise _UploadMultiploNaoSuportado(str(exc)) from exc
                raise
            return True, f"file_chooser:{sel_menu}"

        return False, ""

    def _aguardar_upload_concluir(self, qtd_imagens: int) -> tuple[bool, bool]:
        """Aguarda a midia aparecer na conversa e todos os icones de envio pendente sumirem.

        Retorna (upload_confirmado, interrompido_por_esc).
        """
        assert self._page is not None
        timeout_upload = 15 if qtd_imagens == 1 else 25
        self.log(
            f"   Pre-visualizacao fechada. Aguardando conclusao do upload de "
            f"{qtd_imagens} imagem(ns) na conversa (ate {timeout_upload}s)..."
        )
        self._etapa(f"Aguardando upload de {qtd_imagens} imagem(ns)...", "info")

        # Pequena espera inicial para os baloes de midia entrarem no DOM da conversa
        if aguardar_com_interrupcao(1.0, self.stop_event):
            return False, True

        inicio = time.monotonic()
        estavel_sem_pendente = 0
        while time.monotonic() - inicio < timeout_upload:
            if self.stop_event.is_set():
                return False, True

            conversa_visivel = self._localizar_primeiro_visivel(SELETORES_CAIXA_MENSAGEM) is not None
            tem_pendente = self._localizar_primeiro_visivel(SELETORES_ENVIO_PENDENTE) is not None

            if conversa_visivel and not tem_pendente:
                estavel_sem_pendente += 1
                # Exige 3 leituras consecutivas (~1,2s) sem icone pendente para garantir estabilidade
                if estavel_sem_pendente >= 3:
                    self.log("   Upload concluido na conversa (nenhuma imagem pendente).")
                    time.sleep(1.0 if qtd_imagens == 1 else 2.0)
                    return True, False
            else:
                estavel_sem_pendente = 0

            time.sleep(0.4)

        self.log(
            f"   [AVISO] Tempo de espera ({timeout_upload}s) atingido com possivel upload ainda pendente; "
            "confira a conversa no WhatsApp Web."
        )
        return False, False

    def _confirmar_texto_legenda(self, caixa_legenda, legenda_esperada: str) -> bool:
        """Verifica se o texto da legenda realmente foi inserido no campo de legenda."""
        try:
            texto_atual = (caixa_legenda.inner_text(timeout=2000) or "").strip()
        except Exception:
            return False
        if not texto_atual:
            return False
        primeira_linha = next(
            (ln.strip() for ln in legenda_esperada.splitlines() if ln.strip()),
            legenda_esperada.strip(),
        )
        trecho_esperado = primeira_linha[:20].lower()
        return trecho_esperado in texto_atual.lower()

    def _diagnostico_dom_midia(self) -> str:
        """Coleta inputs file, botoes do footer/composer e itens de menu/modal para diagnostico."""
        assert self._page is not None
        try:
            info = self._page.evaluate(
                """() => {
                    const inputs = [];
                    for (const inp of document.querySelectorAll('input[type="file"]')) {
                        const acc = inp.getAttribute('accept') || '(vazio)';
                        const mult = inp.hasAttribute('multiple') ? 'multiple' : 'single';
                        const pai = inp.closest('li, [role="menuitem"], button, div');
                        const txt = pai ? (pai.innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 30) : '';
                        inputs.push(`accept=${acc}(${mult})${txt ? ':' + txt : ''}`);
                    }
                    const footerBtns = [];
                    for (const el of document.querySelectorAll('footer button, footer [role="button"], footer span[data-icon]')) {
                        const r = el.getBoundingClientRect();
                        if (r.width === 0 || r.height === 0) continue;
                        const lbl = el.getAttribute('aria-label') || el.getAttribute('title') || el.getAttribute('data-icon') || '';
                        if (lbl && !footerBtns.includes(lbl)) footerBtns.push(lbl);
                        if (footerBtns.length >= 12) break;
                    }
                    const menuItens = [];
                    for (const el of document.querySelectorAll('[role="menu"] *, [role="menuitem"], [role="dialog"] button, [role="dialog"] [role="button"], ul li')) {
                        const r = el.getBoundingClientRect();
                        if (r.width === 0 || r.height === 0) continue;
                        const txt = (el.getAttribute('aria-label') || el.innerText || '').trim().replace(/\\s+/g, ' ').slice(0, 30);
                        if (txt && !menuItens.includes(txt)) menuItens.push(txt);
                        if (menuItens.length >= 12) break;
                    }
                    return { inputs, footerBtns, menuItens };
                }"""
            )
            inputs = ", ".join(info.get("inputs", [])) or "nenhum"
            footer = ", ".join(info.get("footerBtns", [])) or "nenhum"
            menu = ", ".join(info.get("menuItens", [])) or "nenhum"
            return f"inputs_file=[{inputs}] | footer=[{footer}] | menu=[{menu}]"
        except Exception:
            return "nao foi possivel inspecionar DOM"

    def _previa_midia_ainda_aberta(self) -> bool:
        """Verifica se o overlay de pre-visualizacao de midia ainda esta visivel."""
        if self._localizar_primeiro_visivel(SELETORES_BOTAO_ENVIAR_MIDIA) is not None:
            return True
        if self._localizar_primeiro_visivel(SELETORES_CAIXA_LEGENDA) is not None:
            return True
        return False

    def _fechar_previa_se_aberta(self) -> None:
        if not self._previa_midia_ainda_aberta():
            return
        botao_fechar = self._localizar_primeiro_visivel(SELETORES_FECHAR_PREVIA)
        if botao_fechar is not None:
            try:
                botao_fechar.click(timeout=2000)
                time.sleep(0.5)
            except Exception:
                pass

    def _esta_logado(self) -> bool:
        return self._localizar_primeiro_visivel(SELETORES_LOGADO) is not None

    def _detectar_popup_numero_invalido(self) -> str | None:
        assert self._page is not None
        try:
            dialogos = self._page.locator('div[role="dialog"], [data-testid="popup-contents"]')
            qtd = dialogos.count()
            for idx in range(min(qtd, 3)):
                loc = dialogos.nth(idx)
                if not loc.is_visible(timeout=150):
                    continue
                texto = (loc.inner_text(timeout=300) or "").strip()
                texto_lower = texto.lower()
                if any(trecho in texto_lower for trecho in TEXTOS_NUMERO_INVALIDO):
                    return texto.replace("\n", " ")
        except Exception:
            pass
        return None

    def _garantir_login(self) -> None:
        assert self._page is not None
        self.log("Verificando sessao no WhatsApp Web...")
        self._etapa("Verificando login no WhatsApp Web...", "info")
        self._page.goto("https://web.whatsapp.com", wait_until="domcontentloaded", timeout=45000)

        inicio = time.monotonic()
        aviso_qr_exibido = False
        while time.monotonic() - inicio < TIMEOUT_LOGIN_WHATSAPP:
            if self.stop_event.is_set():
                raise InterruptedError("Interrompido pelo usuario (ESC) durante verificacao de login.")

            if self._esta_logado():
                self.log("[OK] WhatsApp Web conectado e pronto.")
                self._etapa("WhatsApp Web conectado.", "ok")
                return

            try:
                qr_visivel = self._page.locator("canvas").first.is_visible(timeout=200)
            except Exception:
                qr_visivel = False

            if qr_visivel and not aviso_qr_exibido:
                aviso_qr_exibido = True
                self.log(
                    "[ACAO NECESSARIA] WhatsApp Web desconectado. "
                    f"Escaneie o QR Code na janela do navegador (aguardando ate {TIMEOUT_LOGIN_WHATSAPP}s)..."
                )
                self._etapa("Escaneie o QR Code no navegador Playwright...", "alerta")

            time.sleep(0.5)

        raise TimeoutError(
            f"Tempo limite ({TIMEOUT_LOGIN_WHATSAPP}s) excedido aguardando login no WhatsApp Web."
        )

    def _digitar_texto_multilinha(self, caixa, texto: str) -> None:
        """Digita texto preservando quebras de linha com Shift+Enter (sem enviar antes da hora)."""
        assert self._page is not None
        caixa.click(timeout=5000)
        linhas = texto.splitlines()
        for idx, linha in enumerate(linhas):
            if linha:
                self._page.keyboard.insert_text(linha)
            if idx < len(linhas) - 1:
                self._page.keyboard.press("Shift+Enter")

    def enviar_mensagem(
        self,
        whatsapp_e164: str,
        mensagem: str,
        caminho_imagem: Path | None = None,
        caminhos_imagens: Sequence[Path] | None = None,
        caminhos_anexos: Sequence[Path] | None = None,
    ) -> ResultadoEnvio:
        """Abre a conversa no WhatsApp Web, diagnostica o status e envia texto, PDF ou imagem(ns)+legenda."""
        assert self._page is not None
        if self.stop_event.is_set():
            return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) antes de abrir a conversa.")

        brutos = (
            caminhos_anexos
            if caminhos_anexos is not None
            else (caminhos_imagens if caminhos_imagens is not None else caminho_imagem)
        )
        tipo_anexo, anexos = validar_anexos(brutos)

        telefone_url = limpar_digitos(whatsapp_e164)
        if anexos:
            url = f"https://web.whatsapp.com/send?phone={telefone_url}"
        else:
            url = f"https://web.whatsapp.com/send?phone={telefone_url}&text={quote(mensagem)}"

        self.log(f"   Abrindo conversa para {whatsapp_e164} no WhatsApp Web...")
        self._etapa(f"Abrindo conversa ({whatsapp_e164})...", "info")

        try:
            self._page.goto(url, wait_until="domcontentloaded", timeout=45000)
        except Exception as exc:
            return ResultadoEnvio("erro", f"Falha ao carregar URL da conversa: {type(exc).__name__}: {exc}")

        # Aguarda abrir a caixa de mensagem OU exibir alerta de numero invalido
        inicio = time.monotonic()
        caixa_msg = None
        while time.monotonic() - inicio < TIMEOUT_CONVERSA_SEG:
            if self.stop_event.is_set():
                return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) enquanto abria a conversa.")

            aviso_invalido = self._detectar_popup_numero_invalido()
            if aviso_invalido:
                return ResultadoEnvio(
                    "erro",
                    f"Numero invalido ou sem WhatsApp cadastrado ({aviso_invalido}).",
                )

            caixa_msg = self._localizar_primeiro_visivel(SELETORES_CAIXA_MENSAGEM)
            if caixa_msg is not None:
                break

            try:
                if self._page.locator("canvas").first.is_visible(timeout=150):
                    return ResultadoEnvio(
                        "erro",
                        "Sessao do WhatsApp Web foi desconectada (QR Code exibido).",
                    )
            except Exception:
                pass

            time.sleep(0.4)

        if caixa_msg is None:
            return ResultadoEnvio(
                "erro",
                f"Tempo limite ({TIMEOUT_CONVERSA_SEG}s) ao abrir conversa — "
                "verifique conexao ou se o numero e valido.",
            )

        self.log("   Conversa aberta com sucesso.")
        if self.stop_event.is_set():
            return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) antes do envio.")

        # --- Fluxo com PDF (Documento) ou uma/varias imagens (Midia) + legenda ---
        if tipo_anexo == "pdf":
            return self._enviar_pdf_com_legenda(anexos[0], mensagem)
        if tipo_anexo == "imagem":
            return self._enviar_imagens_com_legenda(anexos, mensagem)

        # --- Fluxo apenas texto ---
        return self._enviar_somente_texto(caixa_msg, mensagem)

    def _enviar_somente_texto(self, caixa_msg, mensagem: str) -> ResultadoEnvio:
        assert self._page is not None
        self.log("   Enviando mensagem de texto...")
        self._etapa("Enviando mensagem de texto...", "info")

        try:
            # Garante que o texto esteja preenchido na caixa (caso o ?text= nao tenha populado)
            texto_atual = (caixa_msg.inner_text(timeout=1500) or "").strip()
            if not texto_atual and mensagem:
                self._digitar_texto_multilinha(caixa_msg, mensagem)

            if self.stop_event.is_set():
                return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) antes de clicar em Enviar.")

            botao_enviar = self._localizar_primeiro_visivel(SELETORES_BOTAO_ENVIAR)
            if botao_enviar is not None:
                botao_enviar.click(timeout=5000)
            else:
                caixa_msg.click(timeout=3000)
                self._page.keyboard.press("Enter")

            # Aguarda confirmacao visual de que a caixa esvaziou apos o envio
            aguardou_ok = False
            for _ in range(15):
                if self.stop_event.is_set():
                    return ResultadoEnvio(
                        "interrompido",
                        "ESC pressionado logo apos acionar envio. Confira no WhatsApp Web se foi entregue.",
                    )
                restante = (caixa_msg.inner_text(timeout=500) or "").strip()
                if not restante:
                    aguardou_ok = True
                    break
                time.sleep(0.3)

            if not aguardou_ok:
                return ResultadoEnvio(
                    "erro",
                    "O texto permaneceu na caixa de mensagem; nao foi possivel confirmar o envio.",
                )

            time.sleep(1.5)
            return ResultadoEnvio("enviado", "Mensagem de texto enviada e confirmada na conversa.")
        except Exception as exc:
            return ResultadoEnvio("erro", f"Falha ao enviar texto: {type(exc).__name__}: {exc}")

    def _anexar_e_enviar_pacote_midia(
        self,
        imagens: Sequence[Path],
        legenda: str,
        rotulo_lote: str,
        tipo_anexo: str = "imagem",
    ) -> ResultadoEnvio:
        """Anexa 1 PDF (Documento) ou 1..N imagens (Midia/Fotos e videos) no WhatsApp Web e envia."""
        assert self._page is not None
        eh_pdf = tipo_anexo == "pdf"
        qtd = len(imagens)
        nomes = ", ".join(p.name for p in imagens)
        self.log(f"   Anexando {rotulo_lote}: {nomes}...")
        self._etapa(f"Anexando {rotulo_lote}...", "info")

        botao_anexar, sel_anexar = self._localizar_primeiro_visivel_com_seletor(SELETORES_BOTAO_ANEXAR)
        if botao_anexar is None:
            diag = self._diagnostico_dom_midia()
            self.log(f"   [DIAGNOSTICO] Botao de anexar (+) nao localizado ({diag}).")
            return ResultadoEnvio(
                "erro",
                "Etapa 'anexar': botao de anexar (+) nao encontrado na conversa do WhatsApp Web.",
            )

        menu_abriu = self._abrir_menu_anexos(botao_anexar, sel_anexar)
        if self.stop_event.is_set():
            return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) ao anexar arquivo(s).")
        if not menu_abriu:
            diag = self._diagnostico_dom_midia()
            self.log(f"   [AVISO] Menu de anexos nao exibiu opcoes esperadas apos clicar em '+' ({diag}).")

        arquivos_str = [str(p) for p in imagens]
        if eh_pdf:
            anexou, origem_upload = self._anexar_via_documento(imagens[0])
            if not anexou:
                diag = self._diagnostico_dom_midia()
                self.log(f"   [DIAGNOSTICO] Fluxo 'Documento' nao localizado ({diag}).")
                return ResultadoEnvio(
                    "erro",
                    "Etapa 'upload': opcao/input de 'Documento' nao encontrada no menu de anexos para envio de PDF.",
                )
        else:
            anexou, origem_upload = self._anexar_via_fotos_e_videos(
                arquivos_str, permitir_multiplo=qtd > 1
            )
            if not anexou:
                diag = self._diagnostico_dom_midia()
                self.log(f"   [DIAGNOSTICO] Fluxo 'Midia / Fotos e videos' nao localizado ({diag}).")
                return ResultadoEnvio(
                    "erro",
                    "Etapa 'upload': opcao/input de 'Midia / Fotos e videos' nao encontrada no menu de anexos "
                    "(abortado para evitar envio como figurinha).",
                )

        # 1) Aguarda a tela de pre-visualizacao de midia renderizar
        previa_detectada = False
        sel_previa = ""
        botao_enviar_midia = None
        sel_enviar = ""
        caixa_legenda = None
        sel_legenda = ""

        inicio = time.monotonic()
        while time.monotonic() - inicio < 25:
            if self.stop_event.is_set():
                return ResultadoEnvio(
                    "interrompido",
                    "Interrompido pelo usuario (ESC) durante pre-visualizacao da(s) imagem(ns).",
                )
            caixa_legenda, sel_legenda = self._localizar_primeiro_visivel_com_seletor(
                SELETORES_CAIXA_LEGENDA
            )
            botao_enviar_midia, sel_enviar = self._localizar_primeiro_visivel_com_seletor(
                SELETORES_BOTAO_ENVIAR_MIDIA
            )
            if caixa_legenda is not None:
                previa_detectada = True
                sel_previa = sel_legenda
                break
            if botao_enviar_midia is not None:
                previa_detectada = True
                sel_previa = sel_enviar
                break
            loc_previa, sel_previa = self._localizar_primeiro_visivel_com_seletor(
                SELETORES_PREVIA_MIDIA
            )
            if loc_previa is not None:
                previa_detectada = True
                break
            time.sleep(0.3)

        if not previa_detectada:
            diag = self._diagnostico_dom_midia()
            self.log(f"   [DIAGNOSTICO] Modal de pre-visualizacao nao detectado em 25s ({diag}).")
            return ResultadoEnvio(
                "erro",
                "Etapa 'pre-visualizacao': modal de midia nao localizado a tempo no WhatsApp Web.",
            )

        self.log(f"   Pre-visualizacao de midia detectada ({sel_previa} | origem={origem_upload}).")
        time.sleep(0.5)

        # 2) Valida campo de legenda no modal de midia (garante que NAO e editor de figurinha)
        if caixa_legenda is None:
            for _ in range(15):
                caixa_legenda, sel_legenda = self._localizar_primeiro_visivel_com_seletor(
                    SELETORES_CAIXA_LEGENDA
                )
                if caixa_legenda is not None:
                    break
                time.sleep(0.3)

        if caixa_legenda is None:
            diag = self._diagnostico_dom_midia()
            self.log(
                f"   [ERRO] Campo de legenda nao encontrado no modal ({diag}). "
                "Abortando para evitar envio como figurinha ou sem legenda."
            )
            self._fechar_previa_se_aberta()
            return ResultadoEnvio(
                "erro",
                "Etapa 'legenda': campo de legenda ausente no modal de midia "
                "(possivel tela de figurinha); envio abortado.",
            )

        legenda_confirmada = False
        if legenda:
            self.log(f"   Preenchendo legenda para {rotulo_lote} ({sel_legenda})...")
            self._etapa("Preenchendo legenda...", "info")
            self._digitar_texto_multilinha(caixa_legenda, legenda)
            time.sleep(0.3)
            legenda_confirmada = self._confirmar_texto_legenda(caixa_legenda, legenda)

            if not legenda_confirmada:
                self.log("   [AVISO] Primeira tentativa de legenda nao confirmada; tentando preencher novamente...")
                self._digitar_texto_multilinha(caixa_legenda, legenda)
                time.sleep(0.3)
                legenda_confirmada = self._confirmar_texto_legenda(caixa_legenda, legenda)

            if not legenda_confirmada:
                diag = self._diagnostico_dom_midia()
                self.log(
                    f"   [ERRO] Texto da legenda nao confirmado no campo ({sel_legenda} | {diag}). "
                    "Envio abortado para nao enviar imagem sem legenda."
                )
                self._fechar_previa_se_aberta()
                return ResultadoEnvio(
                    "erro",
                    "Etapa 'legenda': texto da legenda nao foi confirmado no campo de legenda; envio abortado.",
                )

            self.log(f"   Legenda preenchida e confirmada ({len(legenda)} caracteres).")

        if self.stop_event.is_set():
            return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) antes de enviar a(s) imagem(ns).")

        # 3) Localiza e clica explicitamente no botao de enviar da midia
        if botao_enviar_midia is None:
            for _ in range(15):
                botao_enviar_midia, sel_enviar = self._localizar_primeiro_visivel_com_seletor(
                    SELETORES_BOTAO_ENVIAR_MIDIA
                )
                if botao_enviar_midia is not None:
                    break
                time.sleep(0.3)

        if botao_enviar_midia is None:
            diag = self._diagnostico_dom_midia()
            self.log(f"   [DIAGNOSTICO] Botao enviar midia nao localizado ({diag}).")
            self._fechar_previa_se_aberta()
            return ResultadoEnvio(
                "erro",
                "Etapa 'botao enviar': botao verde de enviar midia nao localizado na pre-visualizacao.",
            )

        self.log(f"   Enviando {rotulo_lote} como midia/imagem" + (" com legenda..." if legenda else "..."))
        self._etapa(f"Enviando {rotulo_lote}...", "info")
        self.log(f"   Clicando no botao enviar ({sel_enviar})...")
        botao_enviar_midia.click(timeout=5000)

        # 4) Confirma que a pre-visualizacao fechou apos o envio (evita falso positivo)
        previa_fechou = False
        for _ in range(40):
            if self.stop_event.is_set():
                return ResultadoEnvio(
                    "interrompido",
                    "ESC pressionado apos acionar envio da(s) imagem(ns). Confira no WhatsApp Web.",
                )
            if not self._previa_midia_ainda_aberta():
                previa_fechou = True
                break
            time.sleep(0.3)

        if not previa_fechou:
            diag = self._diagnostico_dom_midia()
            self.log(f"   [DIAGNOSTICO] Pre-visualizacao permaneceu aberta apos clicar em Enviar ({diag}).")
            return ResultadoEnvio(
                "erro",
                "Etapa 'confirmacao': a tela de pre-visualizacao permaneceu aberta apos clicar em Enviar.",
            )

        # 5) Aguarda o upload das imagens concluir na conversa antes de seguir/fechar navegador
        _, interrompido_upload = self._aguardar_upload_concluir(qtd)
        if interrompido_upload:
            return ResultadoEnvio(
                "interrompido",
                "ESC pressionado enquanto aguardava conclusao do upload da(s) imagem(ns).",
            )

        sufixo_legenda = "com legenda confirmada" if legenda_confirmada else "sem legenda"
        if eh_pdf:
            return ResultadoEnvio(
                "enviado",
                f"Documento PDF '{imagens[0].name}' enviado {sufixo_legenda} na conversa.",
            )
        if qtd > 1:
            return ResultadoEnvio(
                "enviado",
                f"Pacote com {qtd} imagens enviado junto ({sufixo_legenda}) na conversa ({nomes}).",
            )
        return ResultadoEnvio(
            "enviado",
            f"Midia/imagem ({rotulo_lote}) enviada {sufixo_legenda} na conversa ({nomes}).",
        )

    def _enviar_pdf_com_legenda(self, caminho_pdf: Path, legenda: str) -> ResultadoEnvio:
        """Envia 1 arquivo PDF pelo fluxo de Documento com legenda opcional."""
        assert self._page is not None
        self.log(f"   Modo de envio: documento PDF '{caminho_pdf.name}'" + (" com legenda." if legenda else "."))
        try:
            return self._anexar_e_enviar_pacote_midia(
                [caminho_pdf], legenda, f"PDF '{caminho_pdf.name}'", tipo_anexo="pdf"
            )
        except Exception as exc:
            return ResultadoEnvio(
                "erro",
                f"Falha ao anexar/enviar PDF '{caminho_pdf.name}': {type(exc).__name__}: {exc}",
            )

    def _enviar_imagens_com_legenda(
        self, imagens: Sequence[Path], legenda: str
    ) -> ResultadoEnvio:
        """Envia 1 ou varias imagens (prioriza pacote unico; so faz fallback se input rejeitar multiplos)."""
        assert self._page is not None
        qtd = len(imagens)
        if qtd == 1:
            try:
                return self._anexar_e_enviar_pacote_midia(
                    imagens, legenda, f"imagem '{imagens[0].name}'"
                )
            except Exception as exc:
                return ResultadoEnvio("erro", f"Falha ao anexar/enviar imagem: {type(exc).__name__}: {exc}")

        # Prioridade: anexar e enviar TODAS juntas em uma unica operacao (pacote/album)
        self.log(f"   Modo de envio: pacote unico com {qtd} imagens e 1 legenda.")
        try:
            return self._anexar_e_enviar_pacote_midia(
                imagens, legenda, f"pacote com {qtd} imagens"
            )
        except _UploadMultiploNaoSuportado as exc_multi:
            if self.stop_event.is_set():
                return ResultadoEnvio("interrompido", "Interrompido pelo usuario (ESC) ao anexar imagens.")
            self.log(
                f"   [AVISO] Input de 'Fotos e videos' nao aceitou multiplos arquivos ({exc_multi}); "
                f"usando fallback para envio individual em sequencia ({qtd} imagens)..."
            )
            self._fechar_previa_se_aberta()
        except Exception as exc_pacote:
            return ResultadoEnvio(
                "erro",
                f"Falha ao enviar pacote com {qtd} imagens: {type(exc_pacote).__name__}: {exc_pacote}",
            )

        # Fallback: somente quando o input realmente nao aceita multiplos arquivos
        nomes_enviados: list[str] = []
        for idx, img in enumerate(imagens, start=1):
            if self.stop_event.is_set():
                return ResultadoEnvio(
                    "interrompido",
                    f"Interrompido pelo usuario (ESC) antes da imagem {idx}/{qtd}.",
                )
            legenda_atual = legenda if idx == 1 else ""
            try:
                res = self._anexar_e_enviar_pacote_midia(
                    [img], legenda_atual, f"imagem {idx}/{qtd} ({img.name})"
                )
            except Exception as exc_seq:
                return ResultadoEnvio(
                    "erro",
                    f"Falha no fallback individual na imagem {idx}/{qtd} ({img.name}): {type(exc_seq).__name__}: {exc_seq}",
                )
            if res.status != "enviado":
                return res
            nomes_enviados.append(img.name)

        return ResultadoEnvio(
            "enviado",
            f"Fallback individual concluido: {len(nomes_enviados)} imagens enviadas em sequencia na conversa ({', '.join(nomes_enviados)}).",
        )


def executar_lote(
    limite: int,
    mensagem_template: str,
    dry_run: bool,
    stop_event: threading.Event,
    log: Callable[[str], None],
    on_progresso: Callable[[int, int, str, str], None] | None = None,
    caminho_imagem: str | Path | None = None,
    caminhos_imagens: Sequence[str | Path] | None = None,
    caminhos_anexos: Sequence[str | Path] | None = None,
    fabrica_sessao: Callable[..., SessaoWhatsAppPlaywright] = SessaoWhatsAppPlaywright,
) -> dict[str, int]:
    """Executa o lote de disparos (ou simulacao) via Playwright para contatos de DDD 51."""
    limite_validado = validar_limite(limite)
    brutos_anexos = (
        caminhos_anexos
        if caminhos_anexos is not None
        else (caminhos_imagens if caminhos_imagens is not None else caminho_imagem)
    )
    tipo_anexo, anexos_validados = validar_anexos(brutos_anexos)

    if not BANCO_DADOS.exists():
        raise FileNotFoundError(
            f"Banco de dados nao encontrado em {BANCO_DADOS}. "
            "Execute Scripts\\processador.py primeiro."
        )

    resumo = {"selecionados": 0, "enviados": 0, "erros": 0, "interrompido": 0}

    with sqlite3.connect(BANCO_DADOS) as conn:
        if on_progresso:
            on_progresso(0, 1, "Consultando contatos pendentes de Porto Alegre (DDD 51)...", "info")

        contatos_brutos = buscar_contatos_poa(conn, limite_validado)
        resumo["selecionados"] = len(contatos_brutos)

        if not contatos_brutos:
            log("Nenhum contato pendente e pronto para disparo encontrado para o DDD 51.")
            if on_progresso:
                on_progresso(1, 1, "Nenhum contato pendente no DDD 51.", "info")
            return resumo

        # Validacao previa de telefones ANTES de abrir o Playwright
        contatos: list[ContatoEnvio] = []
        for contato in contatos_brutos:
            valido, motivo_tel = validar_telefone_e164_envio(contato.whatsapp_e164)
            if valido:
                contatos.append(contato)
            else:
                resumo["erros"] += 1
                msg_inv = f"telefone_invalido: {motivo_tel}"
                log(
                    f"[PRE-VALIDACAO] CNPJ {contato.cnpj} ignorado antes de abrir o navegador ({msg_inv})."
                )
                if not dry_run:
                    registrar_envio_erro(conn, contato.cnpj, msg_inv)

        if not contatos:
            log("Nenhum contato com telefone valido restou apos a pre-validacao. Navegador nao foi aberto.")
            if not dry_run and resumo["erros"] > 0:
                try:
                    exportar_excel_seguro(conn, EXCEL_SAIDA)
                except Exception as exc_excel:
                    log(f"[AVISO] Falha ao atualizar Excel apos pre-validacao: {exc_excel}")
            if on_progresso:
                on_progresso(1, 1, "Nenhum telefone válido no lote selecionado.", "alerta")
            return resumo

        modo_txt = "SIMULACAO (DRY-RUN)" if dry_run else "ENVIO REAL (PLAYWRIGHT)"
        log(f"=== Iniciando lote em modo {modo_txt} ===")
        log(f"Filtro ativo: DDD {DDD_PRIORITARIO} | Pronto_Disparo=1 | Ja_Falou='N'")
        log(f"Contatos validados para envio: {len(contatos)} (limite maximo: {LIMITE_MAXIMO_DIA})")
        if tipo_anexo == "pdf":
            log(f"Anexo selecionado (PDF / Documento): {anexos_validados[0].name} (texto sera enviado como legenda)")
        elif tipo_anexo == "imagem":
            log(
                f"Imagens selecionadas ({len(anexos_validados)}): "
                f"{', '.join(p.name for p in anexos_validados)} (texto sera enviado como legenda)"
            )
        else:
            log("Anexos selecionados: Nenhum (envio apenas de texto)")
        log("Pressione ESC a qualquer momento para interromper com seguranca.\n")

        # Backup automatico local do SQLite antes de iniciar lote real
        if not dry_run:
            try:
                caminho_bkp = criar_backup_banco(BANCO_DADOS, PASTA_BACKUPS)
                log(f"[BACKUP] Copia de seguranca criada em: {PASTA_BACKUPS.name}/{caminho_bkp.name}")
            except Exception as exc_bkp:
                log(f"[AVISO] Nao foi possivel criar backup antes do lote: {exc_bkp}")

        sessao: SessaoWhatsAppPlaywright | None = None
        try:
            if not dry_run:
                def _etapa_sessao(texto: str, nivel: str) -> None:
                    if on_progresso:
                        on_progresso(0, len(contatos), texto, nivel)

                sessao = fabrica_sessao(
                    perfil_dir=PERFIL_WHATSAPP_DIR,
                    stop_event=stop_event,
                    log=log,
                    on_etapa=_etapa_sessao,
                )
                sessao.abrir()

            total = len(contatos)
            for idx, contato in enumerate(contatos, start=1):
                if stop_event.is_set():
                    resumo["interrompido"] = 1
                    log("\n[PARADO] Interrompido pelo usuario (ESC) antes do proximo envio.")
                    break

                nome_exibicao = contato.nome_fantasia or "(Sem Nome Fantasia)"
                mensagem = formatar_mensagem(mensagem_template, contato.nome_fantasia)

                if on_progresso:
                    on_progresso(
                        idx - 1,
                        total,
                        f"[{idx}/{total}] Validando número {contato.whatsapp_e164}...",
                        "info",
                    )

                log(
                    f"[{idx}/{total}] Validando numero... CNPJ {contato.cnpj} | {nome_exibicao} "
                    f"| {contato.whatsapp_e164} | Bairro: {contato.bairro or '-'}"
                )

                if dry_run:
                    if on_progresso:
                        on_progresso(idx - 1, total, f"[{idx}/{total}] Simulando envio para {contato.whatsapp_e164}...", "info")
                    if tipo_anexo == "pdf":
                        log(f"   [DRY-RUN] Anexaria PDF (Documento): {anexos_validados[0]}")
                    elif tipo_anexo == "imagem":
                        log(
                            f"   [DRY-RUN] Anexaria {len(anexos_validados)} imagem(ns): "
                            f"{', '.join(str(p) for p in anexos_validados)}"
                        )
                    log(f"   [DRY-RUN] Enviaria via Playwright: {mensagem.replace(chr(10), ' / ')}")
                    log("   [DRY-RUN] Banco e Excel NAO foram alterados.")
                    resumo["enviados"] += 1
                else:
                    assert sessao is not None

                    def _etapa_lote(texto_status: str, nivel: str) -> None:
                        if on_progresso:
                            on_progresso(idx - 1, total, f"[{idx}/{total}] {texto_status}", nivel)

                    sessao.on_etapa = _etapa_lote
                    res_envio = sessao.enviar_mensagem(
                        whatsapp_e164=contato.whatsapp_e164,
                        mensagem=mensagem,
                        caminhos_anexos=anexos_validados,
                    )

                    if res_envio.status == "enviado":
                        if on_progresso:
                            on_progresso(idx, total, f"[{idx}/{total}] Salvando status no banco e Excel...", "info")
                        registrar_envio_sucesso(conn, contato.cnpj)
                        resumo["enviados"] += 1
                        log(
                            f"   [OK] {res_envio.detalhe} "
                            "Salvo no SQLite (Ja_Falou='S', Status_Envio='enviado')."
                        )

                        try:
                            caminho_salvo = exportar_excel_seguro(conn, EXCEL_SAIDA)
                            if caminho_salvo != EXCEL_SAIDA:
                                log(
                                    f"   [AVISO] Excel aberto; copia salva em '{caminho_salvo.name}' "
                                    "(banco SQLite atualizado normalmente)."
                                )
                            else:
                                log("   [OK] Contatos_CRM.xlsx atualizado.")
                        except Exception as exc_excel:
                            log(f"   [AVISO] Falha ao atualizar Excel (SQLite ja esta salvo): {exc_excel}")

                    elif res_envio.status == "interrompido":
                        resumo["interrompido"] = 1
                        log(f"   [PARADO] {res_envio.detalhe}")
                        log("   [AVISO] Contato mantido como pendente (Ja_Falou='N').")
                        break
                    else:
                        motivo_salvo = registrar_envio_erro(conn, contato.cnpj, res_envio.detalhe)
                        resumo["erros"] += 1
                        log(
                            f"   [ERRO] {motivo_salvo} "
                            "(Status_Envio='erro', Erro_Detalhe atualizado, Ja_Falou='N')."
                        )

                if on_progresso:
                    on_progresso(idx, total, f"Contato {idx}/{total} processado.", "info")

                # Intervalo aleatorio entre 60 e 900 segundos antes do proximo contato
                if idx < total:
                    espera_real = random.randint(INTERVALO_MIN_SEG, INTERVALO_MAX_SEG)
                    if dry_run:
                        log(
                            f"   [DRY-RUN] Intervalo de seguranca sorteado para modo real: {espera_real}s "
                            f"({espera_real / 60:.1f} min). Aguardando {INTERVALO_DRY_RUN_SEG}s na simulacao...\n"
                        )
                        espera_efetiva = INTERVALO_DRY_RUN_SEG
                    else:
                        log(
                            f"   Aguardando intervalo de seguranca: {espera_real}s "
                            f"({espera_real / 60:.1f} min) antes do proximo envio... (ESC para parar)\n"
                        )
                        espera_efetiva = espera_real

                    def _tick(restante: int) -> None:
                        if on_progresso:
                            on_progresso(
                                idx,
                                total,
                                f"Aguardando intervalo de segurança ({restante}s restantes) — ESC para parar",
                                "info",
                            )

                    if aguardar_com_interrupcao(espera_efetiva, stop_event, on_tick=_tick):
                        resumo["interrompido"] = 1
                        log("\n[PARADO] Espera interrompida pelo usuario (ESC).")
                        break
        except InterruptedError as exc:
            resumo["interrompido"] = 1
            log(f"\n[PARADO] {exc}")
        finally:
            if sessao is not None:
                log("Fechando janela do Playwright...")
                sessao.fechar()

        # Reexportacao final do Excel ao concluir o lote (garante sincronizacao se houve envios/erros)
        if not dry_run and (resumo["enviados"] > 0 or resumo["erros"] > 0):
            try:
                caminho_final = exportar_excel_seguro(conn, EXCEL_SAIDA)
                if caminho_final != EXCEL_SAIDA:
                    log(
                        f"[AVISO] Excel aberto ao final do lote; planilha salva em '{caminho_final.name}'."
                    )
                else:
                    log("[OK] Contatos_CRM.xlsx sincronizado ao final do lote.")
            except Exception as exc_excel:
                log(f"[AVISO] Nao foi possivel reexportar Excel ao final do lote: {exc_excel}")

    if resumo["interrompido"]:
        log("\n[STATUS] Ciclo interrompido pelo usuario (ESC).")
    else:
        log("\n[STATUS] Ciclo finalizado com sucesso!")

    log(
        f"=== Fim do lote === "
        f"Enviados: {resumo['enviados']} | "
        f"Erros: {resumo['erros']} | "
        f"Interrompido: {'Sim' if resumo['interrompido'] else 'Nao'}"
    )
    return resumo


def executar_teste_avulso(
    numero_bruto: str,
    mensagem_template: str,
    dry_run: bool,
    stop_event: threading.Event,
    log: Callable[[str], None],
    on_progresso: Callable[[int, int, str, str], None] | None = None,
    caminho_imagem: str | Path | None = None,
    caminhos_imagens: Sequence[str | Path] | None = None,
    caminhos_anexos: Sequence[str | Path] | None = None,
    fabrica_sessao: Callable[..., SessaoWhatsAppPlaywright] = SessaoWhatsAppPlaywright,
) -> dict[str, int]:
    """Envia uma mensagem de teste via Playwright para um numero avulso sem alterar banco, Excel ou fila."""
    if on_progresso:
        on_progresso(0, 1, "Validando número avulso...", "info")
    log("Validando numero avulso...")

    whatsapp_e164 = normalizar_numero_avulso(numero_bruto)
    brutos_anexos = (
        caminhos_anexos
        if caminhos_anexos is not None
        else (caminhos_imagens if caminhos_imagens is not None else caminho_imagem)
    )
    tipo_anexo, anexos_validados = validar_anexos(brutos_anexos)
    mensagem = formatar_mensagem(mensagem_template, "")
    resumo = {"selecionados": 1, "enviados": 0, "erros": 0, "interrompido": 0, "avulso": 1}

    modo_txt = "SIMULACAO (DRY-RUN)" if dry_run else "ENVIO REAL (PLAYWRIGHT)"
    log(f"=== Teste com Numero Avulso ({modo_txt}) ===")
    log(f"Entrada informada: {numero_bruto.strip()} -> Normalizado: {whatsapp_e164}")
    if tipo_anexo == "pdf":
        log(f"Anexo selecionado (PDF / Documento): {anexos_validados[0].name} (texto sera enviado como legenda)")
    elif tipo_anexo == "imagem":
        log(
            f"Imagens selecionadas ({len(anexos_validados)}): "
            f"{', '.join(p.name for p in anexos_validados)} (texto sera enviado como legenda)"
        )
    else:
        log("Anexos selecionados: Nenhum (envio apenas de texto)")
    log("Garantia: Contatos_Oficiais.db, Contatos_CRM.xlsx e fila DDD 51 NAO serao alterados.")

    if stop_event.is_set():
        resumo["interrompido"] = 1
        log("[PARADO] Interrompido pelo usuario (ESC).\n")
        return resumo

    if dry_run:
        if on_progresso:
            on_progresso(0, 1, f"Simulando envio avulso para {whatsapp_e164}...", "info")
        if tipo_anexo == "pdf":
            log(f"   [DRY-RUN][AVULSO] Anexaria PDF (Documento): {anexos_validados[0]}")
        elif tipo_anexo == "imagem":
            log(
                f"   [DRY-RUN][AVULSO] Anexaria {len(anexos_validados)} imagem(ns): "
                f"{', '.join(str(p) for p in anexos_validados)}"
            )
        log(f"   [DRY-RUN][AVULSO] Enviaria via Playwright: {mensagem.replace(chr(10), ' / ')}")
        log("   [DRY-RUN][AVULSO] Simulacao concluida!\n")
        resumo["enviados"] = 1
        if on_progresso:
            on_progresso(1, 1, "Teste avulso (simulação) concluído!", "ok")
        return resumo

    def _etapa_avulso(texto_status: str, nivel: str) -> None:
        if on_progresso:
            on_progresso(0, 1, texto_status, nivel)

    sessao = fabrica_sessao(
        perfil_dir=PERFIL_WHATSAPP_DIR,
        stop_event=stop_event,
        log=log,
        on_etapa=_etapa_avulso,
    )
    try:
        sessao.abrir()
        res_envio = sessao.enviar_mensagem(
            whatsapp_e164=whatsapp_e164,
            mensagem=mensagem,
            caminhos_anexos=anexos_validados,
        )
    except InterruptedError as exc:
        res_envio = ResultadoEnvio("interrompido", str(exc))
    finally:
        log("Fechando janela do Playwright...")
        sessao.fechar()

    if res_envio.status == "enviado":
        resumo["enviados"] = 1
        log(f"   [OK][AVULSO] {res_envio.detalhe} ({whatsapp_e164})")
        log("   [STATUS] Teste avulso concluido com sucesso!\n")
        if on_progresso:
            on_progresso(1, 1, f"Concluído ({whatsapp_e164})!", "ok")
    elif res_envio.status == "interrompido":
        resumo["interrompido"] = 1
        log(f"   [PARADO][AVULSO] {res_envio.detalhe}\n")
    else:
        resumo["erros"] = 1
        log(f"   [ERRO][AVULSO] {res_envio.detalhe}\n")

    return resumo


class AplicacaoDisparador:
    def __init__(self, root: tk.Tk, limite_inicial: int = 5, dry_run_inicial: bool = False) -> None:
        self.root = root
        self.root.title("Robô CNPJ — Disparador WhatsApp via Playwright (Porto Alegre / DDD 51)")
        self.root.geometry("820x780")
        self.root.minsize(720, 680)

        self.stop_event = threading.Event()
        self.monitor_esc = MonitorEscGlobal(self.stop_event, on_stop=self._enfileirar_log)
        self.fila_ui: queue.Queue[tuple[str, object]] = queue.Queue()
        self.em_execucao = False

        self.var_limite = tk.StringVar(value=str(min(max(limite_inicial, 1), LIMITE_MAXIMO_DIA)))
        self.var_dry_run = tk.BooleanVar(value=dry_run_inicial)
        self.var_topo = tk.BooleanVar(value=False)
        self.var_numero_avulso = tk.StringVar()
        self.imagens_selecionadas: list[Path] = []
        self.var_imagem_exibicao = tk.StringVar(value=resumir_imagens([]))
        self.var_disponiveis = tk.StringVar(value="Carregando base...")
        self.var_status = tk.StringVar(value="Pronto para iniciar. Pressione ESC a qualquer momento para parar.")

        self._montar_interface()
        self._atualizar_contador_base()
        self._atualizar_preview()

        self.root.bind_all("<Escape>", self._acao_esc)
        self.root.protocol("WM_DELETE_WINDOW", self._ao_fechar)
        self.root.after(150, self._processar_fila_ui)

    def _montar_interface(self) -> None:
        container = ttk.Frame(self.root, padding=12)
        container.pack(fill=tk.BOTH, expand=True)

        # Cabecalho
        topo = ttk.Frame(container)
        topo.pack(fill=tk.X)

        ttk.Label(
            topo,
            text="Disparador WhatsApp (Playwright) — Porto Alegre (DDD 51)",
            font=("Segoe UI", 12, "bold"),
        ).pack(side=tk.LEFT)

        self.chk_topo = ttk.Checkbutton(
            topo,
            text="Manter janela sempre no topo",
            variable=self.var_topo,
            command=self._alternar_sempre_no_topo,
        )
        self.chk_topo.pack(side=tk.RIGHT)

        ttk.Label(container, textvariable=self.var_disponiveis, foreground="#1f5f3b").pack(
            anchor=tk.W, pady=(2, 8)
        )

        # Configuracao do lote
        controles = ttk.LabelFrame(container, text="Configuração do Lote", padding=8)
        controles.pack(fill=tk.X, pady=(0, 8))

        linha_qtd = ttk.Frame(controles)
        linha_qtd.pack(fill=tk.X, pady=(0, 4))

        ttk.Label(
            linha_qtd,
            text=f"Quantidade de envios do dia (máx. {LIMITE_MAXIMO_DIA}):",
        ).pack(side=tk.LEFT)

        self.spin_limite = ttk.Spinbox(
            linha_qtd,
            from_=1,
            to=LIMITE_MAXIMO_DIA,
            textvariable=self.var_limite,
            width=7,
        )
        self.spin_limite.pack(side=tk.LEFT, padx=(8, 16))

        self.chk_dry_run = ttk.Checkbutton(
            linha_qtd,
            text="Modo Simulação (Dry-Run — não abre navegador nem altera banco/Excel)",
            variable=self.var_dry_run,
        )
        self.chk_dry_run.pack(side=tk.LEFT)

        ttk.Label(
            controles,
            text=(
                f"Segurança: DDD {DDD_PRIORITARIO} | perfil persistente em whatsapp_session/ | "
                f"intervalo aleatório {INTERVALO_MIN_SEG}s–{INTERVALO_MAX_SEG}s | ESC = parada imediata"
            ),
            foreground="#555555",
        ).pack(anchor=tk.W)

        # Mensagem + Preview
        frame_msg = ttk.LabelFrame(
            container,
            text="Mensagem / Legenda (use {saudacao_nome} para inserir ', Nome Fantasia' quando existir)",
            padding=8,
        )
        frame_msg.pack(fill=tk.X, pady=(0, 8))

        self.txt_mensagem = tk.Text(frame_msg, height=3, wrap=tk.WORD, font=("Segoe UI", 10))
        self.txt_mensagem.pack(fill=tk.X)
        self.txt_mensagem.insert("1.0", MENSAGEM_PADRAO)
        self.txt_mensagem.bind("<KeyRelease>", lambda _e: self._atualizar_preview())

        ttk.Label(frame_msg, text="Prévia formatada (exemplo):", foreground="#555555").pack(
            anchor=tk.W, pady=(6, 2)
        )
        self.txt_preview = tk.Text(
            frame_msg,
            height=3,
            wrap=tk.WORD,
            font=("Segoe UI", 9),
            background="#f4f6f8",
            foreground="#222222",
            relief=tk.FLAT,
            state=tk.DISABLED,
        )
        self.txt_preview.pack(fill=tk.X)

        # Anexos opcionais (1 PDF ou 1+ imagens)
        frame_img = ttk.LabelFrame(
            container,
            text="Anexo Opcional (1 PDF ou 1+ imagens .png/.jpg/.jpeg/.webp — texto acima vai como legenda)",
            padding=8,
        )
        frame_img.pack(fill=tk.X, pady=(0, 8))

        linha_img = ttk.Frame(frame_img)
        linha_img.pack(fill=tk.X)

        self.btn_sel_imagem = ttk.Button(
            linha_img, text="Selecionar Anexo(s)...", command=self._selecionar_anexos
        )
        self.btn_sel_imagem.pack(side=tk.LEFT, padx=(0, 6))

        self.btn_limpar_imagem = ttk.Button(
            linha_img, text="Limpar", command=self._limpar_anexos
        )
        self.btn_limpar_imagem.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(
            linha_img, textvariable=self.var_imagem_exibicao, foreground="#333333"
        ).pack(side=tk.LEFT, fill=tk.X, expand=True)

        # Teste com numero avulso
        frame_avulso = ttk.LabelFrame(
            container,
            text="Teste com Número Avulso (não altera banco, Excel nem consome a fila DDD 51)",
            padding=8,
        )
        frame_avulso.pack(fill=tk.X, pady=(0, 8))

        linha_avulso = ttk.Frame(frame_avulso)
        linha_avulso.pack(fill=tk.X)

        ttk.Label(linha_avulso, text="Telefone com DDD:").pack(side=tk.LEFT)

        self.entry_numero_avulso = ttk.Entry(
            linha_avulso, textvariable=self.var_numero_avulso, width=22
        )
        self.entry_numero_avulso.pack(side=tk.LEFT, padx=(8, 8))

        self.btn_testar_avulso = ttk.Button(
            linha_avulso,
            text="Testar Número Avulso",
            command=self._iniciar_teste_avulso,
        )
        self.btn_testar_avulso.pack(side=tk.LEFT, padx=(0, 10))

        ttk.Label(
            linha_avulso,
            text="Ex.: +55 51 99999-0000 ou 51 9999-0000 (normaliza para +55...)",
            foreground="#555555",
        ).pack(side=tk.LEFT)

        # Botoes de acao
        frame_botoes = ttk.Frame(container)
        frame_botoes.pack(fill=tk.X, pady=(0, 6))

        self.btn_iniciar = ttk.Button(
            frame_botoes, text="Iniciar Disparos", command=self._iniciar_disparos
        )
        self.btn_iniciar.pack(side=tk.LEFT, padx=(0, 8))

        self.btn_parar = ttk.Button(
            frame_botoes, text="Parar Agora (ESC)", command=self._parar_disparos, state=tk.DISABLED
        )
        self.btn_parar.pack(side=tk.LEFT)

        # Progresso e status
        self.progresso = ttk.Progressbar(container, mode="determinate")
        self.progresso.pack(fill=tk.X, pady=(0, 4))

        self.lbl_status = ttk.Label(
            container,
            textvariable=self.var_status,
            font=("Segoe UI", 9, "bold"),
            foreground="#333333",
        )
        self.lbl_status.pack(anchor=tk.W, pady=(0, 6))

        # Log em tempo real
        self.txt_log = scrolledtext.ScrolledText(
            container, height=11, state=tk.DISABLED, font=("Consolas", 9)
        )
        self.txt_log.pack(fill=tk.BOTH, expand=True)

    def _alternar_sempre_no_topo(self) -> None:
        self.root.attributes("-topmost", bool(self.var_topo.get()))

    def definir_anexos(self, caminhos: Sequence[str | Path]) -> None:
        _, validos = validar_anexos(caminhos)
        self.imagens_selecionadas = validos
        self.var_imagem_exibicao.set(resumir_anexos(self.imagens_selecionadas))
        self._atualizar_preview()

    def definir_imagens(self, caminhos: Sequence[str | Path]) -> None:
        """Alias retrocompativel para definir_anexos."""
        self.definir_anexos(caminhos)

    def adicionar_anexos(self, caminhos: Sequence[str | Path]) -> None:
        """Acumula novas imagens a lista atual (ou define 1 PDF), sem misturar tipos."""
        combinados = [*self.imagens_selecionadas, *caminhos]
        self.definir_anexos(combinados)

    def adicionar_imagens(self, caminhos: Sequence[str | Path]) -> None:
        """Alias retrocompativel para adicionar_anexos."""
        self.adicionar_anexos(caminhos)

    def _selecionar_anexos(self) -> None:
        caminhos = filedialog.askopenfilenames(
            title="Selecionar 1 PDF ou 1+ imagens para envio",
            filetypes=[
                ("PDF e Imagens", "*.pdf *.png *.jpg *.jpeg *.webp"),
                ("PDF (Documento)", "*.pdf"),
                ("Imagens", "*.png *.jpg *.jpeg *.webp"),
                ("Todos os arquivos", "*.*"),
            ],
        )
        if not caminhos:
            return
        try:
            self.adicionar_anexos(list(caminhos))
        except ValueError as exc:
            messagebox.showwarning("Anexo inválido", str(exc))

    def _limpar_anexos(self) -> None:
        self.definir_anexos([])

    def _limpar_imagens(self) -> None:
        self._limpar_anexos()

    def _atualizar_preview(self) -> None:
        template = self.txt_mensagem.get("1.0", tk.END).strip()
        preview_texto = formatar_mensagem(template, "CLINICA EXEMPLO") if template else "(mensagem vazia)"
        if not self.imagens_selecionadas:
            cabecalho = "[Apenas texto]\n"
        elif (
            len(self.imagens_selecionadas) == 1
            and self.imagens_selecionadas[0].suffix.lower() in EXTENSOES_DOCUMENTO_VALIDAS
        ):
            cabecalho = f"[1 PDF anexo: {self.imagens_selecionadas[0].name} + legenda]\n"
        else:
            cabecalho = f"[{resumir_anexos(self.imagens_selecionadas, limite_nomes=4)} + legenda]\n"

        self.txt_preview.configure(state=tk.NORMAL)
        self.txt_preview.delete("1.0", tk.END)
        self.txt_preview.insert("1.0", cabecalho + preview_texto)
        self.txt_preview.configure(state=tk.DISABLED)

    def _atualizar_contador_base(self) -> None:
        if not BANCO_DADOS.exists():
            self.var_disponiveis.set("Banco Contatos_Oficiais.db não encontrado. Rode Scripts\\processador.py.")
            return
        try:
            with sqlite3.connect(f"file:{BANCO_DADOS}?mode=ro", uri=True) as conn:
                resumo = obter_resumo_base_poa(conn)
            self.var_disponiveis.set(
                f"Porto Alegre (DDD {DDD_PRIORITARIO}) — "
                f"Pendentes: {resumo['pendentes']}  |  "
                f"Enviados: {resumo['enviados']}  |  "
                f"Erros: {resumo['erros']}"
            )
        except Exception as exc:
            self.var_disponiveis.set(f"Erro ao consultar banco: {exc}")

    def _definir_status_ui(self, texto: str, nivel: str = "info") -> None:
        cores = {
            "info": "#333333",
            "alerta": "#b00020",
            "ok": "#1f5f3b",
            "erro": "#b00020",
        }
        self.var_status.set(texto)
        self.lbl_status.configure(foreground=cores.get(nivel, "#333333"))

    def _enfileirar_log(self, texto: str) -> None:
        self.fila_ui.put(("log", texto))

    def _enfileirar_progresso(
        self, atual: int, total: int, status: str, nivel: str = "info"
    ) -> None:
        self.fila_ui.put(("progresso", (atual, total, status, nivel)))

    def _escrever_log(self, texto: str) -> None:
        hora = datetime.now().strftime("%H:%M:%S")
        linhas_formatadas = []
        for linha in texto.splitlines() or [""]:
            if linha.strip():
                linhas_formatadas.append(f"[{hora}] {linha}")
            else:
                linhas_formatadas.append("")
        bloco = "\n".join(linhas_formatadas) + "\n"

        self.txt_log.configure(state=tk.NORMAL)
        self.txt_log.insert(tk.END, bloco)
        self.txt_log.see(tk.END)
        self.txt_log.configure(state=tk.DISABLED)

    def _processar_fila_ui(self) -> None:
        try:
            while True:
                tipo, dado = self.fila_ui.get_nowait()
                if tipo == "log":
                    self._escrever_log(str(dado))
                elif tipo == "progresso":
                    atual, total, status, nivel = dado  # type: ignore[misc]
                    self.progresso.configure(maximum=max(total, 1), value=atual)
                    self._definir_status_ui(status, nivel)
                elif tipo == "fim":
                    self._finalizar_execucao_ui(dado)  # type: ignore[arg-type]
        except queue.Empty:
            pass
        self.root.after(150, self._processar_fila_ui)

    def _definir_controles_execucao(self, executando: bool) -> None:
        self.em_execucao = executando
        estado_inputs = tk.DISABLED if executando else tk.NORMAL
        estado_parar = tk.NORMAL if executando else tk.DISABLED

        self.btn_iniciar.configure(state=estado_inputs)
        self.btn_testar_avulso.configure(state=estado_inputs)
        self.btn_sel_imagem.configure(state=estado_inputs)
        self.btn_limpar_imagem.configure(state=estado_inputs)
        self.entry_numero_avulso.configure(state=estado_inputs)
        self.spin_limite.configure(state=estado_inputs)
        self.chk_dry_run.configure(state=estado_inputs)
        self.txt_mensagem.configure(state=estado_inputs)
        self.btn_parar.configure(state=estado_parar)

    def _obter_anexos_validados(self) -> tuple[str, list[Path]]:
        return validar_anexos(self.imagens_selecionadas)

    def _obter_imagens_validadas(self) -> list[Path]:
        _, anexos = self._obter_anexos_validados()
        return anexos

    def _iniciar_teste_avulso(self) -> None:
        if self.em_execucao:
            return

        numero_bruto = self.var_numero_avulso.get().strip()
        try:
            whatsapp_e164 = normalizar_numero_avulso(numero_bruto)
            tipo_anexo, anexos = self._obter_anexos_validados()
        except ValueError as exc:
            messagebox.showwarning("Dados inválidos", str(exc))
            return

        mensagem = self.txt_mensagem.get("1.0", tk.END).strip()
        if not mensagem and not anexos:
            messagebox.showwarning(
                "Conteúdo vazio",
                "Informe uma mensagem ou selecione um PDF/imagem antes de testar.",
            )
            return

        dry_run = self.var_dry_run.get()
        if not dry_run:
            if tipo_anexo == "pdf":
                detalhe_anexo = f"\nPDF (Documento): {anexos[0].name}"
            elif tipo_anexo == "imagem":
                detalhe_anexo = f"\nImagens ({len(anexos)}): {', '.join(p.name for p in anexos)}"
            else:
                detalhe_anexo = "\nAnexo: Nenhum (apenas texto)"
            confirmar = messagebox.askyesno(
                "Confirmar Teste com Número Avulso",
                f"Enviar mensagem de teste via Playwright para:\n{whatsapp_e164}{detalhe_anexo}\n\n"
                "Este teste NÃO altera o banco, NÃO altera o Excel e NÃO consome a fila DDD 51.\n"
                "Você pode apertar ESC a qualquer momento para interromper.\n\n"
                "Deseja continuar?",
            )
            if not confirmar:
                return

        self._definir_controles_execucao(True)
        self.stop_event.clear()
        self.progresso.configure(value=0)
        self._definir_status_ui(f"Validando número avulso {whatsapp_e164}...", "info")

        self.monitor_esc.iniciar()

        def _worker_avulso() -> None:
            try:
                resumo = executar_teste_avulso(
                    numero_bruto=numero_bruto,
                    mensagem_template=mensagem,
                    dry_run=dry_run,
                    stop_event=self.stop_event,
                    log=self._enfileirar_log,
                    on_progresso=self._enfileirar_progresso,
                    caminhos_anexos=anexos,
                )
                self.fila_ui.put(("fim", ("ok", resumo)))
            except Exception as exc:
                self._enfileirar_log(f"[ERRO CRITICO][AVULSO] {exc}")
                self.fila_ui.put(("fim", ("erro", str(exc))))
            finally:
                self.monitor_esc.encerrar()

        threading.Thread(target=_worker_avulso, daemon=True).start()

    def _iniciar_disparos(self) -> None:
        if self.em_execucao:
            return

        try:
            qtd = validar_limite(int(self.var_limite.get().strip()))
            tipo_anexo, anexos = self._obter_anexos_validados()
        except ValueError as exc:
            messagebox.showwarning("Dados inválidos", str(exc))
            return

        mensagem = self.txt_mensagem.get("1.0", tk.END).strip()
        if not mensagem and not anexos:
            messagebox.showwarning(
                "Conteúdo vazio",
                "Informe uma mensagem ou selecione um PDF/imagem antes de iniciar.",
            )
            return

        dry_run = self.var_dry_run.get()
        if not dry_run:
            if tipo_anexo == "pdf":
                detalhe_anexo = f"\nPDF anexo: {anexos[0].name}"
            elif tipo_anexo == "imagem":
                detalhe_anexo = f"\nImagens anexas ({len(anexos)}): {', '.join(p.name for p in anexos)}"
            else:
                detalhe_anexo = "\nAnexo: Nenhum"
            confirmar = messagebox.askyesno(
                "Confirmar Envio Real (Playwright)",
                f"Você está prestes a iniciar até {qtd} envio(s) REAL(IS) via Playwright "
                f"para contatos de Porto Alegre (DDD {DDD_PRIORITARIO}).{detalhe_anexo}\n\n"
                "Você pode apertar ESC a qualquer momento para interromper.\n\n"
                "Deseja continuar?",
            )
            if not confirmar:
                return

        self._definir_controles_execucao(True)
        self.stop_event.clear()
        self.progresso.configure(value=0)
        self._definir_status_ui("Iniciando lote via Playwright... (ESC para parar)", "info")

        self.monitor_esc.iniciar()

        def _worker() -> None:
            try:
                resumo = executar_lote(
                    limite=qtd,
                    mensagem_template=mensagem,
                    dry_run=dry_run,
                    stop_event=self.stop_event,
                    log=self._enfileirar_log,
                    on_progresso=self._enfileirar_progresso,
                    caminhos_anexos=anexos,
                )
                self.fila_ui.put(("fim", ("ok", resumo)))
            except Exception as exc:
                self._enfileirar_log(f"[ERRO CRITICO] {exc}")
                self.fila_ui.put(("fim", ("erro", str(exc))))
            finally:
                self.monitor_esc.encerrar()

        threading.Thread(target=_worker, daemon=True).start()

    def _parar_disparos(self) -> None:
        if self.em_execucao and not self.stop_event.is_set():
            self.stop_event.set()
            self._enfileirar_log("[PARADA] Interrupção solicitada pelo usuário (ESC)...")
            self._definir_status_ui("Interrompendo com segurança (ESC)...", "alerta")

    def _acao_esc(self, _event: tk.Event) -> None:
        self._parar_disparos()

    def _finalizar_execucao_ui(self, resultado: tuple[str, object]) -> None:
        self._definir_controles_execucao(False)
        self._atualizar_contador_base()

        status_tipo, detalhe = resultado
        if status_tipo == "erro":
            self._definir_status_ui("Erro na execução — veja o log abaixo.", "erro")
        else:
            resumo = detalhe  # type: ignore[assignment]
            if isinstance(resumo, dict) and resumo.get("interrompido"):
                self._definir_status_ui("Interrompido pelo usuário (ESC).", "alerta")
            elif isinstance(resumo, dict) and resumo.get("avulso"):
                if resumo.get("erros"):
                    self._definir_status_ui("Erro no teste avulso — veja o log abaixo.", "erro")
                else:
                    self._definir_status_ui("Teste com número avulso concluído!", "ok")
            else:
                if isinstance(resumo, dict) and resumo.get("erros"):
                    self._definir_status_ui(
                        f"Ciclo finalizado com {resumo['erros']} erro(s) — veja o log.",
                        "alerta",
                    )
                else:
                    self._definir_status_ui("Ciclo finalizado com sucesso!", "ok")

    def _ao_fechar(self) -> None:
        self.stop_event.set()
        self.monitor_esc.encerrar()
        self.root.destroy()


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Disparador de mensagens WhatsApp via Playwright (Porto Alegre / DDD 51)."
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Modo simulacao: nao abre navegador e nao altera banco nem Excel.",
    )
    parser.add_argument(
        "--limite",
        type=int,
        default=5,
        help=f"Quantidade inicial de envios (1 a {LIMITE_MAXIMO_DIA}).",
    )
    parser.add_argument(
        "--anexo",
        "--imagem",
        dest="anexos",
        action="extend",
        nargs="+",
        default=[],
        help="1 arquivo PDF (.pdf) OU 1+ imagens (.png, .jpg, .jpeg, .webp); pode repetir o parametro.",
    )
    parser.add_argument(
        "--sem-interface",
        action="store_true",
        help="Executa direto no terminal (util para testes automatizados com --dry-run).",
    )
    args = parser.parse_args()

    try:
        limite_inicial = validar_limite(args.limite)
        _, anexos_iniciais = validar_anexos(args.anexos)
    except ValueError as exc:
        print(f"[ERRO] {exc}")
        sys.exit(1)

    if args.sem_interface:
        stop_event = threading.Event()
        monitor = MonitorEscGlobal(stop_event, on_stop=print)
        monitor.iniciar()
        try:
            executar_lote(
                limite=limite_inicial,
                mensagem_template=MENSAGEM_PADRAO,
                dry_run=args.dry_run,
                stop_event=stop_event,
                log=print,
                caminhos_anexos=anexos_iniciais,
            )
        finally:
            monitor.encerrar()
        return

    root = tk.Tk()
    app = AplicacaoDisparador(root, limite_inicial=limite_inicial, dry_run_inicial=args.dry_run)
    if anexos_iniciais:
        app.definir_anexos(anexos_iniciais)
    root.mainloop()


if __name__ == "__main__":
    main()
