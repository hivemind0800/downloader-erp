#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Baixador de XML do ERP Adaptive Business
=========================================

Automatiza a rotina:
  1. localiza a janela do ERP pela base (ex.: redenovoposto);
  2. abre/localiza a tela "Processamento de DF-e em Lote";
  3. preenche Data Inicial = Data Final = dia desejado e Situacao = Confirmado;
  4. pesquisa, marca todos e salva os XMLs na pasta configurada;
  5. confere a quantidade de arquivos gravados;
  6. registra a quantidade de registros marcados na planilha, no dia correspondente.

Uso:
    python baixar_xml.py                 -> abre o menu
    python baixar_xml.py --data 16/11/2026
    python baixar_xml.py --pendentes
    python baixar_xml.py --teste --data 16/11/2026

Requisitos: Windows, Python 3.10+, uiautomation, openpyxl.
"""

from __future__ import annotations

import argparse
import calendar
import csv
import ctypes
import ctypes.wintypes as wt
import json
import math
import os
import platform
import re
import shutil
import subprocess
import sys
import threading
import time
import traceback
import unicodedata
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Callable, Optional

try:
    import uiautomation as auto
except Exception as exc:  # pragma: no cover
    print("ERRO: instale a biblioteca 'uiautomation' com:")
    print("  python -m pip install uiautomation")
    print(f"Detalhe: {exc}")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
except Exception as exc:  # pragma: no cover
    print("ERRO: instale a biblioteca 'openpyxl' com:")
    print("  python -m pip install openpyxl")
    print(f"Detalhe: {exc}")
    sys.exit(1)


# ---------------------------------------------------------------------------
# Caminhos e constantes
# ---------------------------------------------------------------------------

APP_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)

# ---------------------------------------------------------------------------
# Pasta unica de dados
# ---------------------------------------------------------------------------
# Tudo o que o programa grava fica dentro de uma pasta so, ao lado do EXE:
#
#   dados-baixador/
#     config.json  estado.json  progresso.json
#     trabalhos/  manifestos/  conferencias/
#     logs/  diagnosticos/  quarentena/  backups/
#
# Antes eram 9 pastas soltas ao lado do EXE. A migracao abaixo move as antigas
# para dentro da nova na primeira execucao (move, nao copia).
DADOS_DIR = APP_DIR / "dados-baixador"

# Pastas antigas (antes da pasta unica) -> movidas para dentro de DADOS_DIR.
_PASTAS_ANTIGAS = (
    "trabalhos", "manifestos", "conferencias", "logs",
    "diagnosticos", "quarentena", "backups",
)
_ARQUIVOS_ANTIGOS = ("config.json", "estado.json", "progresso.json")


def _migrar_para_pasta_unica() -> None:
    """Move as pastas/arquivos antigos para DADOS_DIR (uma vez).

    Nunca sobrescreve: se ja existe o destino, o antigo fica onde esta (o
    operador decide o que fazer). Falhas sao silenciosas de proposito: o
    programa continua funcionando mesmo sem permissao para mover.
    """
    try:
        DADOS_DIR.mkdir(parents=True, exist_ok=True)
    except OSError:
        return
    for nome in _PASTAS_ANTIGAS:
        origem = APP_DIR / nome
        destino = DADOS_DIR / nome
        try:
            if not origem.is_dir() or destino.exists():
                continue
            # Se o destino nao existe, move a pasta inteira de uma vez.
            shutil.move(str(origem), str(destino))
        except Exception:
            # Fallback: junta arquivo por arquivo sem sobrescrever.
            try:
                destino.mkdir(parents=True, exist_ok=True)
                for item in origem.iterdir():
                    alvo = destino / item.name
                    if not alvo.exists():
                        shutil.move(str(item), str(alvo))
                try:
                    origem.rmdir()
                except OSError:
                    pass
            except Exception:
                pass
    for nome in _ARQUIVOS_ANTIGOS:
        origem = APP_DIR / nome
        destino = DADOS_DIR / nome
        try:
            if origem.is_file() and not destino.exists():
                shutil.move(str(origem), str(destino))
        except Exception:
            pass


try:
    _migrar_para_pasta_unica()
except Exception:
    pass

CONFIG_PATH = DADOS_DIR / "config.json"
LOG_DIR = DADOS_DIR / "logs"
BACKUP_DIR = DADOS_DIR / "backups"
STATE_PATH = DADOS_DIR / "estado.json"
PROGRESS_PATH = DADOS_DIR / "progresso.json"
TRABALHOS_DIR = DADOS_DIR / "trabalhos"
MANIFESTOS_DIR = DADOS_DIR / "manifestos"
QUARENTENA_DIR = DADOS_DIR / "quarentena"
DIAGNOSTICOS_DIR = DADOS_DIR / "diagnosticos"
CONFERENCIAS_DIR = DADOS_DIR / "conferencias"


def recurso_app(nome: str) -> Path:
    """Localiza um arquivo de apoio tanto no fonte quanto no EXE (onefile)."""
    candidatos = [APP_DIR / nome]
    meipass = getattr(sys, "_MEIPASS", "")
    if meipass:
        candidatos.append(Path(meipass) / nome)
    for c in candidatos:
        try:
            if c.exists():
                return c
        except Exception:
            pass
    return candidatos[0]


MESES_PT = [
    "", "janeiro", "fevereiro", "março", "abril", "maio", "junho",
    "julho", "agosto", "setembro", "outubro", "novembro", "dezembro",
]
MESES_ABREV = ["", "JAN", "FEV", "MAR", "ABR", "MAI", "JUN",
               "JUL", "AGO", "SET", "OUT", "NOV", "DEZ"]

WM_MDIGETACTIVE = 0x0229
WM_MDIACTIVATE = 0x0222
SW_RESTORE = 9
MOUSEEVENTF_LEFTDOWN = 0x0002
MOUSEEVENTF_LEFTUP = 0x0004
# AutomationId das telas do Processamento (MDI filho). As telas sao janelas
# Win32 de verdade dentro do MDICLIENT, entao da para localiza-las por
# `EnumChildWindows` (~0,05 ms) em vez de varrer a arvore de UI Automation
# (~480 ms por varredura: cada GetChildren() custa ~150 ms no ERP).
AUTOMATION_FORM_LOTE = "FormLoteNFe"


# ---------------------------------------------------------------------------
# Utilitários
# ---------------------------------------------------------------------------

def norm_text(s: str) -> str:
    """Minusculo, sem acentos, sem espacos extras."""
    if not s:
        return ""
    s = unicodedata.normalize("NFKD", s)
    s = "".join(ch for ch in s if not unicodedata.combining(ch))
    return re.sub(r"\s+", " ", s).strip().lower()


def fmt_date(d: date) -> str:
    return d.strftime("%d/%m/%Y")


def _fmt_se_possivel(texto) -> str:
    """Devolve dd/mm/aaaa quando o texto e uma data; senao devolve como veio.

    Usado para mostrar no painel valores do config.json gravados em outros
    formatos (01012021, 30-06-2021), sem esconder o que o operador digitou.
    """
    bruto = str(texto or "")
    valor = normalizar_data(bruto)
    return fmt_date(valor) if valor is not None else bruto


# Formatos aceitos para digitar/colar uma data. A ordem importa: os formatos
# de 4 digitos vem antes do compacto de 8 digitos para "01012021" cair certo
# em dd/mm/aaaa (e nao em aaaa/mm/dd).
FORMATOS_DATA = (
    "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d %m %Y",
    "%d/%m/%y", "%d-%m-%y", "%d.%m.%y",
    "%Y-%m-%d", "%Y/%m/%d",
    "%d%m%Y", "%d%m%y",
    "%d/%m", "%d-%m", "%d%m",   # ano ausente: usa o ano corrente
    "%d/%m/%Y %H:%M", "%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M:%S",
)


def normalizar_data(texto: str, *, padrao: Optional[date] = None) -> Optional[date]:
    """Converte texto livre em date. Devolve None quando nao da para entender.

    Aceita 01/01/2021, 01-01-2021, 01.01.2021, 01012021, 2021-01-01,
    1/1/2021, 01/01 (ano atual), "hoje", "ontem" e "amanha". Espacos e
    pontuacao sobrando sao ignorados. Quando o dia nao existe naquele mes
    (31/06) NAO ajusta: devolve None, para quem chama decidir.
    """
    bruto = str(texto or "").strip()
    if not bruto:
        return None
    hoje = date.today()
    chave = norm_text(bruto)
    apelidos = {
        "hoje": hoje, "today": hoje,
        "ontem": hoje - timedelta(days=1), "yesterday": hoje - timedelta(days=1),
        "amanha": hoje + timedelta(days=1), "tomorrow": hoje + timedelta(days=1),
    }
    if chave in apelidos:
        return apelidos[chave]
    if padrao is not None and chave in ("", "mesmo dia"):
        return padrao
    # Separa data e hora e mantem a data; a hora do ERP e sempre 00:00.
    texto_limpo = re.sub(r"\s+", " ", bruto)
    candidatos = [texto_limpo, texto_limpo.split(" ")[0]]
    # So digitos (01012021 / 112021 / 10121): deixa o strptime decidir.
    digitos = re.sub(r"\D", "", texto_limpo.split(" ")[0])
    if digitos and digitos == texto_limpo.split(" ")[0].strip():
        candidatos.append(digitos)
    for candidato in candidatos:
        for fmt in FORMATOS_DATA:
            try:
                valor = datetime.strptime(candidato, fmt)
            except ValueError:
                continue
            if "%Y" not in fmt and "%y" not in fmt:
                valor = valor.replace(year=hoje.year)
            return valor.date()
    # 1/1/2021 (sem zero a esquerda) nao casa com %d/%m/%Y em versoes antigas
    # do strptime no Windows: normaliza os numeros e tenta de novo.
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})$", texto_limpo)
    if m:
        d, mo, a = (int(x) for x in m.groups())
        if a < 100:
            a += 2000 if a < 70 else 1900
        try:
            return date(a, mo, d)
        except ValueError:
            return None
    m = re.match(r"^(\d{1,2})[/\-.](\d{1,2})$", texto_limpo)
    if m:
        d, mo = (int(x) for x in m.groups())
        try:
            return date(hoje.year, mo, d)
        except ValueError:
            return None
    return None


def parse_date_arg(value: str) -> date:
    valor = normalizar_data(value)
    if valor is not None:
        return valor
    raise argparse.ArgumentTypeError(
        f"Data invalida: {value!r}. Use dd/mm/aaaa, dd-mm-aaaa ou ddmmaaaa "
        "(ex.: 16/11/2026, 16-11-2026 ou 16112026)."
    )


def parse_date_arg_fim(value: str) -> date:
    """Como parse_date_arg, mas aceita 31/06 e ajusta para o ultimo dia do mes."""
    try:
        return parse_date_arg(value)
    except Exception:
        m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$", value.strip())
        if not m:
            raise argparse.ArgumentTypeError(
                f"Data invalida: {value!r}. Use dd/mm/aaaa."
            )
        dia, mes, ano = (int(x) for x in m.groups())
        try:
            ultimo = calendar.monthrange(ano, mes)[1]
            return date(ano, mes, min(dia, ultimo))
        except ValueError:
            raise argparse.ArgumentTypeError(
                f"Data invalida: {value!r}. Use dd/mm/aaaa."
            )


def parse_long_date(value: str) -> Optional[date]:
    """Le 'segunda-feira, 16 de novembro de 2026'."""
    if not value:
        return None
    m = re.search(r"(\d{1,2})\s+de\s+([^\d,]+?)\s+de\s+(\d{4})", value, re.I)
    if not m:
        # formato alternativo dd/mm/aaaa
        m2 = re.search(r"(\d{2})/(\d{2})/(\d{4})", value)
        if m2:
            try:
                return date(int(m2.group(3)), int(m2.group(2)), int(m2.group(1)))
            except ValueError:
                return None
        return None
    dia = int(m.group(1))
    mes_nome = norm_text(m.group(2))
    ano = int(m.group(3))
    for i, nome in enumerate(MESES_PT):
        if i and norm_text(nome) == mes_nome:
            try:
                return date(ano, i, dia)
            except ValueError:
                return None
    return None


def safe_int(value: str) -> int:
    if value is None:
        return 0
    digits = re.sub(r"\D", "", str(value))
    return int(digits) if digits else 0


def human_duration(seconds: float) -> str:
    seconds = int(seconds)
    h, rem = divmod(seconds, 3600)
    m, s = divmod(rem, 60)
    if h:
        return f"{h}h {m:02d}min"
    if m:
        return f"{m}min {s:02d}s"
    return f"{s}s"


def erro_sessao_texto(nl: str) -> bool:
    """True quando o texto indica sessao do ERP perdida ou canal caido.

    O ERP (RemObjects DataAbstract) fala "SessionNotFoundException: An
    exception occurred on the server: Session could not be found.". Pelo log,
    isso vem DEPOIS de o canal cair ("SuperChannelException: No connection
    available" e "Nao foi possivel conectar ao Servidor"), ou seja: e queda de
    conexao com o servidor, nao expiracao por tempo (a sessao dura horas).

    Quando a pesquisa volta vazia por causa disso, o dia NAO pode ser aceito
    como sem registros: e falha de comunicacao.
    """
    if not nl:
        return False
    if "sessionnotfound" in nl or "session could not be found" in nl:
        return True
    if "sessao" in nl and any(
        x in nl for x in ("could not", "nao encontrada", "expirad", "perdid")
    ):
        return True
    # Canal RPC caido de vez: a sessao morre junto.
    if "superchannelexception" in nl or "no connection available" in nl:
        return True
    if "requestexceptioneventargs" in nl:
        return True
    return False


# Marcadores de um TIMEOUT transitorio do canal RPC. O ERP registra
# "SuperChannelTimeoutException" quando uma chamada demorou demais, mas ele
# mesmo continua salvando em seguida (o log mostra "atualizando grid..." e
# novos documentos depois do timeout). Tratar isso como sessao morta abortava
# blocos inteiros que estavam indo bem -- foi o que derrubou 3 rodadas em
# 01/12/2026 sem que o ERP tivesse realmente caido.
TIMEOUT_TRANSITORIO_MARCADORES = (
    "superchanneltimeout",
    "timeout",
    "timed out",
)


def erro_conexao_transitoria(nl: str) -> bool:
    """True quando o erro do log e um timeout que o ERP costuma superar.

    Diferente de `erro_sessao_texto`: aqui NAO ha prova de que a sessao morreu.
    Serve para esperar/repetir em vez de abortar a rodada e jogar fora os dias.
    """
    if not nl:
        return False
    # Prova de sessao morta: nunca e transitorio.
    if "sessionnotfound" in nl or "session could not be found" in nl:
        return False
    if "no connection available" in nl:
        return False
    return any(m in nl for m in TIMEOUT_TRANSITORIO_MARCADORES)


def erro_sessao_sem_timeout(nl: str) -> bool:
    """Sessao morta confirmada, ignorando avisos genericos de canal/timeout.

    `RequestExceptionEventArgs` e `Channel_OnException` sao apenas avisos de que
    o canal teve um problema -- nos incidentes de 01/12/2026 eles vinham junto
    de "SuperChannelTimeoutException" e o ERP seguia gravando normalmente. Por
    isso so contam como prova os marcadores duros: sessao inexistente ou canal
    sem conexao. O resto e tratado como transitorio e confirmado pelo progresso
    (se o ERP parar de gravar, ai sim vira falha).
    """
    if not nl:
        return False
    if "sessionnotfound" in nl or "session could not be found" in nl:
        return True
    if "sessao" in nl and any(
        x in nl for x in ("nao encontrada", "expirad", "perdid")
    ):
        return True
    if "no connection available" in nl:
        return True
    # SuperChannelException so sem indicio de timeout.
    if "superchannelexception" in nl:
        return not any(m in nl for m in TIMEOUT_TRANSITORIO_MARCADORES)
    return False


def msg_do_log_erp(linha: str, padrao: str) -> str:
    """Mensagem legivel de uma linha de log do ERP (depois do ultimo '|')."""
    try:
        msg = linha.split("|")[-1].strip()
    except Exception:
        msg = ""
    return msg or padrao


def erp_processando(nome: str, habilitado: bool, abortar: bool) -> bool:
    """True quando o proprio ERP indica que ainda esta processando.

    Sinais lidos na tela do Processamento:
    - botao de salvar comecando com "Salvando N...";
    - "Abortar Processamento" habilitado;
    - se o botao voltou para "Salvar DFe/Xml" e habilitado, terminou.
    """
    nome = (nome or "").strip()
    if nome.startswith("Salvando"):
        return True
    if nome == "Salvar DFe/Xml" and habilitado:
        return False
    return bool(abortar)


def limite_sem_progresso(cfg, ocupado: bool) -> float:
    """Segundos de silencio tolerados antes de abortar.

    Sem sinal nenhum usa `timeout_sem_progresso`; com o ERP dizendo que ainda
    processa usa `timeout_sem_progresso_erp` (bem maior).
    """
    base = max(60.0, float(getattr(cfg, "timeout_sem_progresso", 900) or 900))
    if not ocupado:
        return base
    extra = float(getattr(cfg, "timeout_sem_progresso_erp", 3600) or 3600)
    return max(base, extra)


def data_documento_log(linha: str) -> Optional[date]:
    """Data de emissao do dia a que uma linha do log do ERP se refere.

    O ERP grava `Documento Selecionado: Nº: ...; Emissão: dd/mm/aaaa hh:mm:ss;`
    e `Documentos sem resultado: N` sem data. Devolve None quando nao da para
    saber a qual dia a linha pertence.
    """
    if not linha:
        return None
    nl = norm_text(linha).replace("emissao:", "emissao :")
    if "documento selecionado" not in nl:
        return None
    m = re.search(r"emissao\s*:\s*(\d{2})/(\d{2})/(\d{4})", nl)
    if not m:
        return None
    try:
        return date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
    except ValueError:
        return None


# ---------------------------------------------------------------------------
# Aborto pelo operador (F12)
# ---------------------------------------------------------------------------

class Abortado(RuntimeError):
    pass


class Abortador:
    """Hotkey global (F12 por padrao) para o operador abortar o processo."""

    TECLAS = {
        "F10": 0x79, "F11": 0x7A, "F12": 0x7B,
        "ESC": 0x1B, "PAUSE": 0x13,
    }
    HOTKEY_ID = 0xB0B
    WM_HOTKEY = 0x0312
    WM_QUIT = 0x0012

    def __init__(self):
        self.evento = threading.Event()
        self.tecla = "F12"
        self._vk = self.TECLAS["F12"]
        self._thread: Optional[threading.Thread] = None
        self._rodando = False
        self._tid = 0
        self._registrado = False

    def iniciar(self, tecla: str = "F12") -> None:
        if self._thread is not None and self._thread.is_alive():
            return
        self.tecla = (tecla or "F12").upper()
        self._vk = self.TECLAS.get(self.tecla, self.TECLAS["F12"])
        self.evento.clear()
        self._rodando = True
        # Limpa o bit "pressionada desde a ultima leitura" de um F12 anterior.
        try:
            ctypes.windll.user32.GetAsyncKeyState(self._vk)
        except Exception:
            pass
        self._thread = threading.Thread(
            target=self._loop, name="abortador-f12", daemon=True
        )
        self._thread.start()

    def _loop(self) -> None:
        u = ctypes.windll.user32
        self._tid = ctypes.windll.kernel32.GetCurrentThreadId()
        try:
            self._registrado = bool(
                u.RegisterHotKey(None, self.HOTKEY_ID, 0, self._vk)
            )
        except Exception:
            self._registrado = False
        if self._registrado:
            msg = wt.MSG()
            while self._rodando:
                r = u.GetMessageW(ctypes.byref(msg), None, 0, 0)
                if r in (0, -1):
                    break
                if (
                    msg.message == self.WM_HOTKEY
                    and int(msg.wParam) == self.HOTKEY_ID
                ):
                    self.evento.set()
                    break
            try:
                u.UnregisterHotKey(None, self.HOTKEY_ID)
            except Exception:
                pass
        else:
            # Fallback: polling global (nao consome a tecla).
            try:
                u.GetAsyncKeyState(self._vk)  # limpa bit antigo
            except Exception:
                pass
            while self._rodando and not self.evento.is_set():
                try:
                    # 0x8000 = pressionada agora; 0x0001 = pressionada desde a
                    # ultima leitura (nao perde toque curto).
                    if u.GetAsyncKeyState(self._vk) & 0x8001:
                        self.evento.set()
                        break
                except Exception:
                    pass
                time.sleep(0.05)

    def checar(self) -> None:
        if not self.evento.is_set():
            try:
                # So o estado atual aqui; o bit 0x0001 e tratado na thread de
                # polling para nao pegar um F12 antigo de outra thread.
                if ctypes.windll.user32.GetAsyncKeyState(self._vk) & 0x8000:
                    self.evento.set()
            except Exception:
                pass
        if self.evento.is_set():
            raise Abortado(
                f"{self.tecla} pressionado pelo operador; processamento abortado."
            )

    def parar(self) -> None:
        self._rodando = False
        if self._registrado and self._tid:
            try:
                ctypes.windll.user32.PostThreadMessageW(
                    self._tid, self.WM_QUIT, 0, 0
                )
            except Exception:
                pass


ABORTADOR = Abortador()


def checar_aborto() -> None:
    ABORTADOR.checar()


# ---------------------------------------------------------------------------
# Modo insistente (espera e recomeca sozinho)
# ---------------------------------------------------------------------------

def _fmt_espera(segundos: float) -> str:
    """ '5 min', '1 h 20 min', '45 s' — texto curto para logs/avisos."""
    s = int(max(0, segundos))
    if s < 60:
        return f"{s} s"
    m, s = divmod(s, 60)
    if m < 60:
        return f"{m} min" if not s else f"{m} min {s} s"
    h, m = divmod(m, 60)
    return f"{h} h" if not m else f"{h} h {m} min"


def esperar_insistente(
    segundos: float,
    log: "Log",
    motivo: str = "",
    *,
    publicar_cada: float = 30.0,
) -> None:
    """Espera `segundos` antes da proxima rodada do modo insistente.

    A espera e ABORTAVEL: F12 / Parar levantamm `Abortado` na hora (o
    `checar_aborto` e chamado a cada segundo), entao o operador nunca fica
    preso esperando os 5 minutos. O painel recebe o tempo restante para
    mostrar na barra de status.
    """
    total = max(0.0, float(segundos))
    if total <= 0:
        # Mesmo com espera zero, respeita um Parar que tenha chegado agora.
        checar_aborto()
        return
    log.info(
        f"Modo insistente: esperando {_fmt_espera(total)}"
        + (f" ({motivo})" if motivo else "")
        + " antes de recomecar. Use Parar/F12 para interromper."
    )
    sinal_painel(
        "esperando",
        f"Modo insistente: recomeca em {_fmt_espera(total)}"
        + (f" ({motivo})" if motivo else ""),
    )
    fim = time.time() + total
    proximo_aviso = 0.0
    while True:
        checar_aborto()
        restante = fim - time.time()
        if restante <= 0:
            break
        if restante >= proximo_aviso:
            sinal_painel(
                "esperando",
                f"Modo insistente: recomeca em {_fmt_espera(restante)}"
                + (f" ({motivo})" if motivo else ""),
            )
            proximo_aviso = restante - max(5.0, float(publicar_cada))
        time.sleep(min(0.25, restante))


# ---------------------------------------------------------------------------
# Console (mostrar o progresso na tela)
# ---------------------------------------------------------------------------

def _console_hwnd() -> int:
    try:
        return int(ctypes.windll.kernel32.GetConsoleWindow() or 0)
    except Exception:
        return 0


def definir_titulo_console(texto: str) -> None:
    try:
        ctypes.windll.kernel32.SetConsoleTitleW(str(texto))
    except Exception:
        pass


def _janela_visivel_por_titulo(titulo: str) -> int:
    """Acha a janela visivel cujo titulo contem o texto (Windows Terminal/conhost)."""
    alvo = norm_text(titulo)
    if not alvo:
        return 0
    achado = 0
    u = ctypes.windll.user32
    u.GetWindowTextLengthW.argtypes = [wt.HWND]
    u.GetWindowTextLengthW.restype = ctypes.c_int
    u.GetWindowTextW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
    u.GetWindowTextW.restype = ctypes.c_int
    u.IsWindowVisible.argtypes = [wt.HWND]
    u.IsWindowVisible.restype = wt.BOOL
    Proc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)

    def cb(hwnd, _):
        nonlocal achado
        try:
            if not u.IsWindowVisible(hwnd):
                return True
            n = u.GetWindowTextLengthW(hwnd)
            buf = ctypes.create_unicode_buffer(n + 1)
            u.GetWindowTextW(hwnd, buf, n + 1)
            if alvo in norm_text(buf.value):
                achado = int(hwnd)
                return False
        except Exception:
            pass
        return True

    u.EnumWindows(Proc(cb), 0)
    return achado


def mostrar_console(titulo: Optional[str] = None) -> None:
    """Traz a janela do console para a frente (sem deixar 'sempre no topo')."""
    if titulo:
        definir_titulo_console(titulo)
    if MODO_TRABALHO_ATIVO:
        # No modo trabalho o operador esta usando o PC: o console muda o titulo
        # (progresso) mas nao rouba o foco.
        return
    try:
        u = ctypes.windll.user32
        u.GetForegroundWindow.restype = wt.HWND
        u.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
        u.GetWindowThreadProcessId.restype = wt.DWORD
        u.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
        u.ShowWindow.restype = wt.BOOL
        u.SetForegroundWindow.argtypes = [wt.HWND]
        u.SetForegroundWindow.restype = wt.BOOL
        u.BringWindowToTop.argtypes = [wt.HWND]
        u.BringWindowToTop.restype = wt.BOOL
        u.SetActiveWindow.argtypes = [wt.HWND]
        u.SetActiveWindow.restype = wt.BOOL
        u.AttachThreadInput.argtypes = [wt.DWORD, wt.DWORD, wt.BOOL]
        u.AttachThreadInput.restype = wt.BOOL
        u.IsWindowVisible.argtypes = [wt.HWND]
        u.IsWindowVisible.restype = wt.BOOL

        hwnd = _console_hwnd()
        if not (hwnd and u.IsWindowVisible(hwnd)):
            # Windows Terminal usa uma janela propria; o titulo e a unica pista.
            hwnd = 0
            if titulo:
                for _ in range(5):
                    hwnd = _janela_visivel_por_titulo(titulo)
                    if hwnd:
                        break
                    time.sleep(0.15)
        if not hwnd:
            return
        u.ShowWindow(hwnd, SW_RESTORE)
        if int(u.GetForegroundWindow() or 0) == hwnd:
            return
        fg = int(u.GetForegroundWindow() or 0)
        ft = u.GetWindowThreadProcessId(fg, None) if fg else 0
        tt = u.GetWindowThreadProcessId(hwnd, None)
        ct = ctypes.windll.kernel32.GetCurrentThreadId()
        u.AttachThreadInput(ct, ft, True)
        u.AttachThreadInput(ct, tt, True)
        u.BringWindowToTop(hwnd)
        u.SetForegroundWindow(hwnd)
        u.SetActiveWindow(hwnd)
        u.AttachThreadInput(ct, ft, False)
        u.AttachThreadInput(ct, tt, False)
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Sinal de estado para o painel (arquivo JSON)
# ---------------------------------------------------------------------------

PAINEL_STATUS_PATH = os.environ.get("BAIXADOR_PAINEL_STATUS", "").strip()

# Ultimo estado/texto enviado ao painel e o bloco de progresso da rodada.
# O painel le esse arquivo a cada 0,5 s: o progresso precisa ser atualizado
# durante a rodada (e nao so no fim), senao a tela parece congelada.
_PAINEL_ESTADO = ""
_PAINEL_TEXTO = ""
_PAINEL_PROGRESSO: dict = {}


def sinal_painel(estado: str, texto: str = "", **extra) -> None:
    """Avisa o painel o que esta acontecendo: 'erp', 'salvando' ou 'fim'.

    Sem a variavel BAIXADOR_PAINEL_STATUS (execucao pelo console), nao faz nada.
    `extra` (ex.: progresso={...}) vai junto para o painel mostrar o andamento.
    """
    global _PAINEL_ESTADO, _PAINEL_TEXTO
    # O aviso flutuante (toast) do modo trabalho espelha os mesmos estados e
    # textos, mas funciona tambem no console (sem BAIXADOR_PAINEL_STATUS).
    _espelhar_no_toast(estado, texto)
    if not PAINEL_STATUS_PATH:
        return
    # No modo insistente, as rodadas intermediarias nao devem dizer "fim":
    # o painel acharia que o programa acabou (e roubaria o foco) entre as
    # rodadas. Se o programa realmente parou, `estado` nao sera "fim" e nada
    # e publicado; o "fim" de verdade vem do laco, que desliga INSISTINDO.
    if estado == "fim" and INSISTINDO:
        _PAINEL_ESTADO = estado
        _PAINEL_TEXTO = texto
        return
    _PAINEL_ESTADO = estado
    _PAINEL_TEXTO = texto
    try:
        dados = {
            "estado": estado,
            "texto": texto,
            "ts": datetime.now().isoformat(timespec="seconds"),
        }
        if _PAINEL_PROGRESSO:
            dados["progresso"] = dict(_PAINEL_PROGRESSO)
        dados.update({k: v for k, v in extra.items() if v is not None})
        p = Path(PAINEL_STATUS_PATH)
        p.parent.mkdir(parents=True, exist_ok=True)
        tmp = p.with_name(p.name + ".tmp")
        tmp.write_text(
            json.dumps(dados, ensure_ascii=False), encoding="utf-8"
        )
        os.replace(tmp, p)
    except Exception:
        pass


def sinal_progresso(**campos) -> None:
    """Atualiza o bloco de progresso da rodada e reenvia o ultimo sinal.

    Usado pelas abas paralelas para publicar, durante a rodada, quantos dias
    ja terminaram e o que cada aba esta fazendo agora.
    """
    for chave, valor in campos.items():
        if valor is None:
            _PAINEL_PROGRESSO.pop(chave, None)
        else:
            _PAINEL_PROGRESSO[chave] = valor
    sinal_painel(_PAINEL_ESTADO or "erp", _PAINEL_TEXTO)


def limpar_progresso_painel() -> None:
    _PAINEL_PROGRESSO.clear()


# ---------------------------------------------------------------------------
# Modo trabalho (aviso antes de assumir o mouse/teclado)
# ---------------------------------------------------------------------------
#
# O macro so precisa do mouse/teclado na *preparacao* de cada dia (ativar aba,
# datas, pesquisar, marcar, escolher a pasta). Enquanto o ERP apenas salva, o
# operador pode usar o computador. Com o modo trabalho ligado, antes de cada
# preparacao aparece um aviso com contagem regressiva (padrao 60 s) e botoes
# para prorrogar; ao terminar a preparacao, um aviso curto diz que o PC voltou.

# Ligado por main() a partir do config/--modo-trabalho. Enquanto estiver ligado,
# nenhuma janela deste processo rouba o foco do operador.
MODO_TRABALHO_ATIVO = False

# Ligado enquanto o modo insistente roda varias rodadas: cada rodada NAO deve
# publicar "fim" no painel (senao ele acharia que o programa terminou entre as
# rodadas). O "fim" verdadeiro e publicado quando o laco insistente para.
INSISTINDO = False

# Revezamento: True = o operador esta com o PC (o robo devolveu o controle).
_PC_LIBERADO = True
_LIBERADO_EM = 0.0
# Serializa as janelinhas do modo trabalho (uma de cada vez).
_UI_LOCK = threading.Lock()

def modo_trabalho_ligado(cfg) -> bool:
    return bool(getattr(cfg, "modo_trabalho", False))


def _beep(vezes: int = 1) -> None:
    """Bipe curto do Windows (sem quebrar se o winsound nao existir)."""
    try:
        import winsound
        for _ in range(max(1, int(vezes))):
            winsound.MessageBeep(winsound.MB_ICONEXCLAMATION)
    except Exception:
        pass


def _esperar_abortavel(segundos: float) -> None:
    """Espera simples (sem interface) que ainda respeita o F12."""
    fim = time.time() + max(0.0, float(segundos))
    while time.time() < fim:
        checar_aborto()
        time.sleep(0.2)


def _rotulo_prorrogar(segundos: int) -> str:
    if segundos % 60 == 0 and segundos >= 60:
        return f"Prorrogar +{segundos // 60} min"
    return f"Prorrogar +{segundos}s"


def _definir_pc_robot() -> None:
    global _PC_LIBERADO
    _PC_LIBERADO = False


def avisar_uso_do_pc(cfg, log, detalhe: str = "") -> None:
    """Avisa que o robo vai usar o mouse/teclado e espera o tempo do aviso.

    Chamado antes de cada preparacao de dia (ativar aba, datas, pesquisar,
    marcar, escolher pasta) e antes de "conferir no gerencial". Regras:

    - sem o modo trabalho ligado, nao faz nada;
    - se o PC ja esta com o robo (preparacoes emendadas, como as 5 abas do
      inicio da rodada, ou a retentativa de um dia), nao repete o aviso;
    - F12 (ou "Cancelar rodada") levanta `Abortado` sem clicar no ERP;
    - fechar a janela no X conta como prorrogar (nunca inicia sem querer).
    """
    if not modo_trabalho_ligado(cfg):
        return
    if not _PC_LIBERADO:
        log.info("Modo trabalho: o PC ja esta com o robo; sem novo aviso.")
        return

    total = max(5, int(getattr(cfg, "modo_trabalho_aviso", 60) or 60))
    passo = max(5, int(getattr(cfg, "modo_trabalho_prorrogar", 60) or 60))
    log.info(
        f"Modo trabalho: o ERP vai precisar do mouse/teclado em {total}s. "
        "Use Prorrogar no aviso se precisar de mais tempo."
    )
    sinal_painel("aviso", f"vai usar o PC em {total}s")

    try:
        import tkinter as tk
    except Exception as exc:  # sem tkinter: espera as cegas, mas abortavel
        log.warn(f"Sem interface para o aviso ({exc}); esperando {total}s.")
        _esperar_abortavel(total)
        _definir_pc_robot()
        return

    estado = {"iniciar": False, "cancelar": False, "fim_em": 0.0}
    pegou = _UI_LOCK.acquire(timeout=3.0)
    raiz = None
    try:
        raiz = tk.Tk()
    except Exception as exc:
        log.warn(f"Nao consegui abrir o aviso ({exc}); esperando {total}s.")
        if pegou:
            _UI_LOCK.release()
        _esperar_abortavel(total)
        _definir_pc_robot()
        return

    def _fechar() -> None:
        try:
            raiz.destroy()
        except Exception:
            pass

    try:
        raiz.title("Modo trabalho - o robo vai usar o computador")
        raiz.configure(bg="#111827")
        raiz.resizable(False, False)
        try:
            raiz.attributes("-topmost", True)
        except Exception:
            pass

        largura, altura = 660, 310
        try:
            sw = raiz.winfo_screenwidth()
            sh = raiz.winfo_screenheight()
        except Exception:
            sw, sh = 1366, 768
        raiz.geometry(
            f"{largura}x{altura}+{max(0, (sw - largura) // 2)}"
            f"+{max(30, (sh - altura) // 3)}"
        )

        caixa = tk.Frame(raiz, bg="#111827", padx=22, pady=18)
        caixa.pack(fill="both", expand=True)

        tk.Label(
            caixa, text="O robô vai usar o mouse e o teclado",
            bg="#111827", fg="#fde68a", font=("Segoe UI", 16, "bold"),
        ).pack(anchor="w")
        if detalhe:
            tk.Label(
                caixa, text=detalhe, bg="#111827", fg="#e5e7eb",
                font=("Segoe UI", 9), wraplength=600, justify="left",
            ).pack(anchor="w", pady=(2, 0))

        contador = tk.Label(
            caixa, text="", bg="#111827", fg="#f87171",
            font=("Consolas", 40, "bold"),
        )
        contador.pack(pady=(2, 0))

        tk.Label(
            caixa,
            text=(
                "Salve o que estiver fazendo. Enquanto ele baixa os XMLs você "
                "usa o computador normalmente; este aviso volta quando "
                "precisar preparar mais dias."
            ),
            bg="#111827", fg="#cbd5e1", font=("Segoe UI", 9),
            wraplength=600, justify="left",
        ).pack(anchor="w", pady=(0, 12))

        botoes = tk.Frame(caixa, bg="#111827")
        botoes.pack(anchor="w")

        def _botao(rotulo: str, cor: str, comando):
            return tk.Button(
                botoes, text=rotulo, command=comando, bg=cor, fg="#0b1220",
                activebackground=cor, activeforeground="#0b1220",
                relief="flat", bd=0, padx=16, pady=9,
                font=("Segoe UI", 9, "bold"), cursor="hand2",
            )

        def _restante() -> float:
            return max(0.0, estado["fim_em"] - time.time())

        def _mostrar() -> None:
            seg = int(math.ceil(_restante()))
            try:
                contador.configure(text=f"{seg // 60:02d}:{seg % 60:02d}")
            except Exception:
                pass

        def iniciar_agora() -> None:
            estado["iniciar"] = True
            _fechar()

        def prorrogar() -> None:
            estado["fim_em"] = max(time.time(), estado["fim_em"]) + passo
            log.info(f"Modo trabalho: prorrogado em {passo}s.")
            _mostrar()
        def cancelar() -> None:
            estado["cancelar"] = True
            _fechar()

        bipado = {"v": set()}

        def tick() -> None:
            if ABORTADOR.evento.is_set():
                estado["cancelar"] = True
                _fechar()
                return
            seg = int(math.ceil(_restante()))
            if seg <= 0:
                estado["iniciar"] = True
                _fechar()
                return
            _mostrar()
            if seg in (30, 10, 5) and seg not in bipado["v"]:
                bipado["v"].add(seg)
                _beep(1)
            try:
                raiz.after(250, tick)
            except Exception:
                pass

        _botao("Começar agora", "#4ade80", iniciar_agora).pack(side="left")
        _botao(_rotulo_prorrogar(passo), "#fbbf24", prorrogar).pack(
            side="left", padx=(8, 0)
        )
        _botao("Cancelar rodada", "#f87171", cancelar).pack(
            side="left", padx=(8, 0)
        )

        estado["fim_em"] = time.time() + total
        _mostrar()
        _beep(2)
        raiz.protocol("WM_DELETE_WINDOW", prorrogar)
        raiz.after(250, tick)
        try:
            raiz.lift()
        except Exception:
            pass
        raiz.mainloop()
    except Exception as exc:
        log.warn(f"Falha no aviso do modo trabalho ({exc}); seguindo.")
    finally:
        try:
            raiz.destroy()
        except Exception:
            pass
        if pegou:
            try:
                _UI_LOCK.release()
            except Exception:
                pass

    if estado["cancelar"]:
        log.warn("Modo trabalho: cancelado; nenhum clique foi feito no ERP.")
        raise Abortado("modo trabalho cancelado pelo operador")
    _definir_pc_robot()
    log.info("Modo trabalho: o robo vai usar o computador agora.")


_TOAST: Optional["_Toast"] = None
_TOAST_LOCK = threading.Lock()

# Estado do painel -> tipo visual do toast.
_TOAST_TIPO_POR_ESTADO = {
    "salvando": "salvando",
    "erp": "trabalhando",
    "liberado": "liberado",
    "esperando": "esperando",
    "aviso": "aviso",
    "fim": "ok",
}


def _espelhar_no_toast(estado: str, texto: str) -> None:
    """Leva o mesmo estado do painel para o aviso flutuante (se ligado).

    Fica aqui (e nao em `sinal_painel`) para o toast funcionar tambem no
    console, onde nao existe painel nem BAIXADOR_PAINEL_STATUS.
    """
    toast = _TOAST
    if toast is None or not texto:
        return
    tipo = _TOAST_TIPO_POR_ESTADO.get(estado)
    if tipo is None:
        return
    toast.atualizar(texto, tipo)


_TOAST_SCRIPT = r'''
"""Janela flutuante (toast) do modo trabalho — roda em PROCESSO separado.

Por que um processo separado: criar `tk.Tk()` fora da thread principal do
processo faz o Tcl abortar no encerramento ("Tcl_AsyncDelete: async handler
deleted by the wrong thread"). Num processo proprio o problema nao existe e,
de quebra, o toast nao e' afetado pelo trabalho pesado da automacao.

Conversa com o programa principal por STDIN: cada linha e'
    <tipo>|<texto>
O processo morre sozinho quando o STDIN fecha (o pai terminou).
"""
import json
import sys
import threading

CORES = {
    "trabalhando": ("#7c2d12", "#fed7aa", "#fdba74"),
    "salvando": ("#1e3a8a", "#dbeafe", "#93c5fd"),
    "liberado": ("#065f46", "#d1fae5", "#a7f3d0"),
    "esperando": ("#4c1d95", "#ede9fe", "#c4b5fd"),
    "erro": ("#7f1d1d", "#fecaca", "#fca5a5"),
    "ok": ("#14532d", "#dcfce7", "#86efac"),
    "aviso": ("#78350f", "#fde68a", "#fbbf24"),
}

ALFA = 0.85
POSICAO = None
ARQUIVO_POSICAO = None
LARGURA = 396


def _ler_posicao():
    global POSICAO
    if not ARQUIVO_POSICAO:
        return None
    try:
        with open(ARQUIVO_POSICAO, "r", encoding="utf-8") as f:
            dados = json.load(f)
        pos = dados.get("_toast_posicao")
        if isinstance(pos, list) and len(pos) == 2:
            return int(pos[0]), int(pos[1])
    except Exception:
        pass
    return None


def _salvar_posicao(x, y):
    if not ARQUIVO_POSICAO:
        return
    try:
        dados = {}
        try:
            with open(ARQUIVO_POSICAO, "r", encoding="utf-8") as f:
                dados = json.load(f)
        except Exception:
            dados = {}
        if not isinstance(dados, dict):
            dados = {}
        dados["_toast_posicao"] = [int(x), int(y)]
        with open(ARQUIVO_POSICAO, "w", encoding="utf-8") as f:
            json.dump(dados, f, indent=2, ensure_ascii=False)
    except Exception:
        pass


def main():
    global ALFA, POSICAO, ARQUIVO_POSICAO

    # Primeira linha: JSON com as opcoes (antes do primeiro texto).
    try:
        cfg_txt = sys.stdin.readline()
        if cfg_txt.strip():
            opcoes = json.loads(cfg_txt)
            ALFA = max(0.3, min(1.0, float(opcoes.get("alfa") or 0.85)))
            ARQUIVO_POSICAO = opcoes.get("arquivo_posicao") or None
            POSICAO = _ler_posicao()
    except Exception:
        pass

    import tkinter as tk

    raiz = tk.Tk()
    raiz.overrideredirect(True)
    raiz.resizable(False, False)
    try:
        raiz.attributes("-topmost", True)
    except Exception:
        pass
    try:
        raiz.attributes("-alpha", ALFA)
    except Exception:
        pass

    fundo, principal, secundaria = CORES["trabalhando"]
    caixa = tk.Frame(raiz, bg=fundo, padx=14, pady=10)
    caixa.pack(fill="both", expand=True)

    topo = tk.Frame(caixa, bg=fundo)
    topo.pack(fill="x")
    tk.Label(
        topo, text="BAIXADOR", bg=fundo, fg=secundaria,
        font=("Segoe UI", 7, "bold"),
    ).pack(side="left")
    titulo = tk.Label(
        caixa, text="Iniciando...", bg=fundo, fg=principal,
        font=("Segoe UI", 10, "bold"),
        wraplength=LARGURA - 40, justify="left", anchor="w",
    )
    titulo.pack(fill="x", pady=(3, 0))
    rodape = tk.Label(
        caixa, text="pode arrastar esta janela", bg=fundo, fg=secundaria,
        font=("Segoe UI", 7, "italic"), anchor="w",
    )
    rodape.pack(fill="x", pady=(5, 0))
    barra = tk.Frame(raiz, bg=fundo, height=3)
    barra.pack(fill="x", side="bottom")

    if POSICAO:
        x, y = POSICAO
    else:
        try:
            sw = raiz.winfo_screenwidth()
        except Exception:
            sw = 1366
        x, y = max(0, sw - LARGURA - 30), 40
    raiz.geometry(f"{LARGURA}x100+{x}+{y}")
    raiz.update_idletasks()
    altura = max(88, raiz.winfo_reqheight())
    raiz.geometry(f"{LARGURA}x{altura}+{x}+{y}")

    # Arrastar: vale em qualquer ponto da janela.
    estado = {"inicio": None}

    def arrastar_inicio(evento):
        estado["inicio"] = (evento.x_root, evento.y_root)

    def arrastar_mover(evento):
        try:
            x0, y0 = estado["inicio"] or (evento.x_root, evento.y_root)
            dx = evento.x_root - x0
            dy = evento.y_root - y0
            x = raiz.winfo_x() + dx
            y = raiz.winfo_y() + dy
            raiz.geometry(f"+{max(0, x)}+{max(0, y)}")
            estado["inicio"] = (evento.x_root, evento.y_root)
        except Exception:
            pass

    def arrastar_fim(_evento):
        try:
            x = raiz.winfo_x()
            y = raiz.winfo_y()
            _salvar_posicao(x, y)
            rodape.configure(text="pode arrastar · posicao salva")
            raiz.after(
                2500,
                lambda: rodape.configure(text="pode arrastar esta janela"),
            )
        except Exception:
            pass

    for alvo in (raiz, caixa, topo, titulo, rodape):
        alvo.bind("<ButtonPress-1>", arrastar_inicio)
        alvo.bind("<B1-Motion>", arrastar_mover)
        alvo.bind("<ButtonRelease-1>", arrastar_fim)

    # Le os textos numa thread e aplica na thread do tk via after().
    def aplicar(tipo, texto):
        fundo, principal, secundaria = CORES.get(tipo) or CORES["trabalhando"]
        try:
            caixa.configure(bg=fundo)
            topo.configure(bg=fundo)
            titulo.configure(text=texto, bg=fundo, fg=principal)
            rodape.configure(bg=fundo, fg=secundaria)
            barra.configure(bg=fundo)
        except Exception:
            pass

    def ler_stdin():
        while True:
            try:
                linha = sys.stdin.readline()
            except Exception:
                linha = ""
            if not linha:
                # O pai fechou a entrada: encerra a janela.
                try:
                    raiz.after(0, raiz.destroy)
                except Exception:
                    pass
                return
            linha = linha.rstrip("\n")
            if not linha:
                continue
            tipo, _, texto = linha.partition("|")
            try:
                raiz.after(0, aplicar, tipo.strip(), texto.strip())
            except Exception:
                return

    threading.Thread(target=ler_stdin, daemon=True).start()
    raiz.mainloop()


if __name__ == "__main__":
    main()
'''


class _Toast:
    """Aviso flutuante do modo trabalho, em processo separado.

    Transparente, sempre por cima e arrastavel; a posicao escolhida fica
    salva em `estado.json`. Roda num processo proprio porque `tk.Tk` fora da
    thread principal faz o Tcl abortar no fim do programa
    ("Tcl_AsyncDelete: async handler deleted by the wrong thread").
    """

    def __init__(self, cfg, log, texto: str, tipo: str = "trabalhando"):
        self.cfg = cfg
        self.log = log
        self._texto = str(texto or "")
        self._tipo = tipo if tipo in _TOAST_TIPOS else "trabalhando"
        self._proc: Optional[subprocess.Popen] = None
        self._lock = threading.Lock()

    def iniciar(self) -> bool:
        """Sobe o processo do toast. Devolve False se nao der."""
        try:
            self._proc = subprocess.Popen(
                [*_comando_toast()],
                stdin=subprocess.PIPE,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                text=True,
                encoding="utf-8",
                errors="replace",
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except Exception as exc:
            self.log.warn(f"Nao consegui abrir o aviso flutuante: {exc}")
            return False
        try:
            alfa = float(
                getattr(self.cfg, "aviso_flutuante_transparencia", 0.85)
            )
        except Exception:
            alfa = 0.85
        cabeçalho = json.dumps({
            "alfa": alfa,
            "arquivo_posicao": str(STATE_PATH),
        }, ensure_ascii=False)
        try:
            self._escrever(cabeçalho)
            self._escrever(f"{self._tipo}|{self._texto}")
        except Exception:
            pass
        return True

    def _escrever(self, linha: str) -> None:
        with self._lock:
            proc = self._proc
            if proc is None or proc.poll() is not None:
                return
            try:
                assert proc.stdin is not None
                proc.stdin.write(linha + "\n")
                proc.stdin.flush()
            except Exception:
                pass

    def atualizar(self, texto: str, tipo: Optional[str] = None) -> None:
        """Troca o texto/tipo (thread-safe: so escreve no STDIN)."""
        self._texto = str(texto or "")
        if tipo and tipo in _TOAST_TIPOS:
            self._tipo = tipo
        if self._texto:
            self._escrever(f"{self._tipo}|{self._texto}")

    def fechar(self) -> None:
        """Fecha o toast (fecha o STDIN; o processo termina sozinho)."""
        with self._lock:
            proc = self._proc
            self._proc = None
        if proc is None:
            return
        try:
            if proc.stdin is not None:
                proc.stdin.close()
        except Exception:
            pass
        try:
            proc.wait(timeout=2.0)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass


_TOAST_TIPOS = {
    "trabalhando", "salvando", "liberado", "esperando", "erro", "ok", "aviso",
}


def _comando_toast() -> list[str]:
    """Comando que sobe o toast.

    No fonte (python.exe) da para usar `-c` com um trecho de codigo. No EXE
    `sys.executable` e o proprio BaixadorXML.exe, que nao aceita `-c` — por
    isso ele ganhou a opcao escondida `--toast` (ver `main`).
    """
    if getattr(sys, "frozen", False):
        return [sys.executable, "--toast"]
    codigo = (
        "import sys;"
        "sys.path.insert(0, r'" + str(APP_DIR) + "');"
        "import baixar_xml as bx;"
        "bx._toast_processo_main()"
    )
    return [sys.executable, "-c", codigo]


def _toast_processo_main() -> None:
    """Ponto de entrada do processo do toast (executa `_TOAST_SCRIPT`)."""
    codigo = compile(_TOAST_SCRIPT, "<toast>", "exec")
    escopo = {"__name__": "__toast__"}
    exec(codigo, escopo)
    escopo["main"]()


def iniciar_aviso_flutuante(cfg, log, texto: str = "Preparando...") -> None:
    """Liga o toast (se configurado no modo trabalho). Nao falha o programa."""
    global _TOAST
    if not modo_trabalho_ligado(cfg):
        return
    if not bool(getattr(cfg, "aviso_flutuante", True)):
        return
    with _TOAST_LOCK:
        if _TOAST is not None:
            _TOAST.atualizar(texto)
            return
        toast = _Toast(cfg, log, texto)
        if toast.iniciar():
            _TOAST = toast
            log.info("Modo trabalho: aviso flutuante ligado (arrastavel).")
        else:
            log.warn("Modo trabalho: nao consegui ligar o aviso flutuante.")


def atualizar_aviso_flutuante(texto: str, tipo: Optional[str] = None) -> None:
    """Muda o texto do toast, se ele estiver ligado."""
    toast = _TOAST
    if toast is not None:
        toast.atualizar(texto, tipo)


def fechar_aviso_flutuante() -> None:
    """Fecha o toast (no fim da execucao)."""
    global _TOAST
    with _TOAST_LOCK:
        toast = _TOAST
        _TOAST = None
    if toast is not None:
        toast.fechar()


def avisar_pc_liberado(cfg, log, texto: str = "Pode usar o computador") -> None:
    """Aviso curto (nao bloqueante) de que o robo devolveu o mouse/teclado.

    Com o aviso flutuante ligado, so troca o texto do toast (ele continua na
    tela e nao e' fechado). Sem toast, mostra o balao desenhado por um
    PROCESSO separado — nunca `tk.Tk` numa thread do processo principal, que
    faz o Tcl abortar no encerramento.
    """
    global _PC_LIBERADO, _LIBERADO_EM
    if not modo_trabalho_ligado(cfg):
        return
    if _PC_LIBERADO:
        return
    _PC_LIBERADO = True
    _LIBERADO_EM = time.time()
    log.info(f"Modo trabalho: {texto}.")
    sinal_painel("liberado", texto)
    if _TOAST is not None:
        _beep(1)
        return

    def _mostrar() -> None:
        _beep(1)
        try:
            cmd = _comando_balao_liberado(texto)
            subprocess.run(
                cmd,
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
                timeout=30,
            )
        except Exception:
            pass

    threading.Thread(
        target=_mostrar, name="aviso-pc-liberado", daemon=True
    ).start()


def _comando_balao_liberado(texto: str) -> list[str]:
    """Comando que mostra o balao 'pode usar o computador' (processo separado)."""
    if getattr(sys, "frozen", False):
        return [sys.executable, "--toast-liberado", str(texto)]
    codigo = (
        "import sys;"
        "sys.path.insert(0, r'" + str(APP_DIR) + "');"
        "import baixar_xml as bx;"
        "bx._balao_liberado_main(sys.argv[1])"
    )
    return [sys.executable, "-c", codigo, str(texto)]


def _balao_liberado_main(texto: str) -> None:
    """Janela curta de "pode usar o computador" (roda em processo separado)."""
    import tkinter as tk

    raiz = tk.Tk()
    raiz.overrideredirect(True)
    try:
        raiz.attributes("-topmost", True)
    except Exception:
        pass
    try:
        raiz.attributes("-alpha", 0.95)
    except Exception:
        pass
    largura, altura = 470, 110
    try:
        sw = raiz.winfo_screenwidth()
        sh = raiz.winfo_screenheight()
    except Exception:
        sw, sh = 1366, 768
    raiz.geometry(
        f"{largura}x{altura}+{max(0, sw - largura - 30)}"
        f"+{max(0, sh - altura - 90)}"
    )
    caixa = tk.Frame(raiz, bg="#065f46", padx=14, pady=10)
    caixa.pack(fill="both", expand=True)
    tk.Label(
        caixa, text="Pode usar o computador",
        bg="#065f46", fg="#d1fae5", font=("Segoe UI", 12, "bold"),
    ).pack(anchor="w")
    tk.Label(
        caixa, text=texto, bg="#065f46", fg="#ecfdf5",
        font=("Segoe UI", 8), wraplength=430, justify="left",
    ).pack(anchor="w")
    tk.Label(
        caixa, text="O robo avisa antes de precisar de novo.",
        bg="#065f46", fg="#a7f3d0",
        font=("Segoe UI", 8, "italic"), wraplength=430, justify="left",
    ).pack(anchor="w", pady=(3, 0))
    raiz.after(12000, raiz.destroy)
    raiz.mainloop()
    try:
        raiz.destroy()
    except Exception:
        pass


# ---------------------------------------------------------------------------
# Log
# ---------------------------------------------------------------------------

class Log:
    """Log da automacao.

    Com `log_detalhado` desligado (config/checkbox do painel) o arquivo recebe
    apenas AVISO, ERRO, tracebacks e o resumo da rodada; o console/painel
    continua mostrando o andamento normal. O arquivo e criado so quando ha o
    que gravar (rodada limpa nao deixa arquivo vazio).
    """

    def __init__(self, echo: bool = True, detalhado: Optional[bool] = None):
        if detalhado is None:
            try:
                detalhado = bool(Config.load().log_detalhado)
            except Exception:
                detalhado = False
        self.path = LOG_DIR / f"automacao_{date.today():%Y%m%d}.log"
        self.echo = echo
        self.detalhado = bool(detalhado)
        self.file = None

    def _abrir(self):
        if self.file is not None and not self.file.closed:
            # A pasta pode ter sido apagada com o programa aberto: o arquivo
            # aberto continua valido no Windows, mas o proximo open falharia.
            return self.file
        try:
            LOG_DIR.mkdir(parents=True, exist_ok=True)
            self.file = open(self.path, "a", encoding="utf-8")
        except OSError:
            # Pasta apagada/bloqueada no meio da rodada: segue sem arquivo em
            # vez de derrubar a automacao.
            self.file = None
        return self.file

    def _write(self, nivel: str, msg: str, gravar_sempre: bool = False) -> None:
        line = f"{datetime.now():%d/%m/%Y %H:%M:%S} [{nivel}] {msg}"
        if self.echo:
            print(line, flush=True)
        if not (self.detalhado or gravar_sempre or nivel in ("AVISO", "ERRO")):
            return
        try:
            arq = self._abrir()
            if arq is None:
                return
            arq.write(line + "\n")
            arq.flush()
        except Exception:
            pass

    def info(self, msg: str) -> None:
        self._write("OK", msg)

    def warn(self, msg: str) -> None:
        self._write("AVISO", msg)

    def error(self, msg: str) -> None:
        self._write("ERRO", msg)

    def resumo(self, msg: str) -> None:
        """Linha de resumo: gravada mesmo com o log detalhado desligado."""
        self._write("RESUMO", msg, gravar_sempre=True)

    def traceback(self) -> None:
        """Detalhe tecnico de excecao: sempre vai para o arquivo."""
        try:
            arq = self._abrir()
            if arq is None:
                return
            arq.write(traceback.format_exc() + "\n")
            arq.flush()
        except Exception:
            pass

    def caminho(self) -> str:
        return str(self.path) if self.path.exists() else ""

    def close(self) -> None:
        try:
            if self.file is not None:
                self.file.close()
        except Exception:
            pass
        self.file = None


# ---------------------------------------------------------------------------
# Configuracao
# ---------------------------------------------------------------------------

PASTA_XML_NOME = "REDE NOVO POSTO"


def documentos_usuario() -> Path:
    """Pasta Documentos do usuario que esta rodando o programa.

    Evita caminho fixo de uma maquina (ex.: C:\\Users\\Tiago\\...). Em ultimo
    caso usa a pasta do app, que sempre existe.
    """
    try:
        # USERPROFILE e o mais confiavel no Windows, mesmo elevado.
        perfil = os.environ.get("USERPROFILE") or ""
        if perfil:
            doc = Path(perfil) / "Documents"
            if doc.exists():
                return doc
            if Path(perfil).exists():
                return Path(perfil)
    except Exception:
        pass
    try:
        alvo = Path.home() / "Documents"
        if alvo.exists():
            return alvo
        return Path.home()
    except Exception:
        return APP_DIR


def pasta_xml_padrao() -> Path:
    """Acervo legado: Documentos\\REDE NOVO POSTO do usuario atual."""
    return documentos_usuario() / PASTA_XML_NOME


def nome_pasta_instancia(instancia: str) -> str:
    """Nome de pasta seguro para a instancia (o nome que aparece no ERP).

    A pasta do acervo segue o nome da instancia: 'postocasarao' vira
    'Documentos\\postocasarao'. So troca o que o Windows nao aceita em nome de
    pasta; o resto fica como o operador digitou.
    """
    texto = " ".join(str(instancia or "").split())
    texto = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", texto).strip(" .")
    return texto or PASTA_XML_NOME


def pasta_instancia(instancia: str) -> Path:
    """Acervo sugerido de uma instancia: Documentos\\<nome da instancia>."""
    return documentos_usuario() / nome_pasta_instancia(instancia)


def corrigir_usuario_caminho(caminho: Path) -> Path:
    """Troca C:\\Users\\<outro>\\... pelo usuario atual, mantendo o resto.

    Roda quando o config/pasta foi copiado de outra maquina (ex.: usuario
    "Tiago" x "User"). So mexe em caminho absoluto dentro de C:\\Users, e
    apenas se o dono do caminho nao for o usuario atual.
    """
    try:
        partes = caminho.parts
        if len(partes) < 4:
            return caminho
        if norm_text(partes[0].rstrip("\\/")) != "c:":
            return caminho
        if norm_text(partes[1]) != "users":
            return caminho
        dono = partes[2]
        perfil = Path(os.environ.get("USERPROFILE") or Path.home())
        if norm_text(dono) == norm_text(perfil.name):
            return caminho
        # So corrige quando o caminho original realmente nao existe nesta
        # maquina (config copiado de outro perfil). Assim nao estraga quem tem
        # mais de um perfil valido no mesmo micro.
        try:
            if caminho.exists():
                return caminho
        except OSError:
            pass
        resto = Path(*partes[3:]) if len(partes) > 3 else Path()
        novo = perfil / resto
        try:
            if novo.exists() or novo.parent.exists():
                return novo
        except OSError:
            pass
        return caminho
    except Exception:
        return caminho


def expandir_caminho(valor, padrao=None) -> Path:
    """Aceita '~', %USERPROFILE% e variaveis de ambiente no config.json."""
    texto = str(valor or "").strip()
    if not texto:
        return Path(padrao) if padrao is not None else pasta_xml_padrao()
    try:
        texto = os.path.expandvars(os.path.expanduser(texto))
    except Exception:
        pass
    return corrigir_usuario_caminho(Path(texto))


BLOCO_MODOS = ("dia", "7", "15", "mes")
BLOCO_ROTULOS = {
    "dia": "Dia a dia",
    "7": "7 em 7 dias",
    "15": "15 em 15 dias",
    "mes": "Mes a mes",
}


# ---------------------------------------------------------------------------
# Empresa (filial) dentro da instancia
# ---------------------------------------------------------------------------

@dataclass
class Empresa:
    """Uma empresa/filial da instancia, como aparece no combo do ERP.

    O mesmo Adaptive Business pode ter varias empresas (matriz/filiais); cada
    uma tem um codigo curto ("001") e um CNPJ. O download e feito empresa por
    empresa, e o trabalho/manifesto carregam esse codigo para nao misturar os
    acervos.
    """

    codigo: str = ""
    nome: str = ""
    cnpj: str = ""
    texto: str = ""          # linha inteira como veio do ERP

    @property
    def rotulo(self) -> str:
        """Texto curto para o painel e para os logs."""
        nome = self.nome or self.texto or "?"
        if self.codigo:
            return f"{self.codigo} - {nome}"
        return nome

    @property
    def slug(self) -> str:
        """Pedaco de nome de arquivo: usa o codigo, que e estavel."""
        if self.codigo:
            return re.sub(r"[^0-9A-Za-z_-]+", "_", f"emp{self.codigo}")
        base = self.nome or self.texto or ""
        return re.sub(r"[^0-9A-Za-z_-]+", "_", base)[:24] or "empresa"

    @staticmethod
    def slug_de(valor: str) -> str:
        """Aceita codigo ("001"), slug ("emp001") ou vazio e devolve o slug."""
        texto = str(valor or "").strip()
        if not texto:
            return ""
        m = re.fullmatch(r"emp([0-9A-Za-z_-]+)", texto)
        if m:
            return texto
        return Empresa.de_codigo(texto).slug

    @staticmethod
    def codigo_de_slug(valor: str) -> str:
        """Caminho inverso: "emp001" -> "001"; codigo puro fica igual."""
        texto = str(valor or "").strip()
        m = re.fullmatch(r"emp([0-9A-Za-z_-]+)", texto)
        if m:
            return m.group(1)
        return texto

    def como_dict(self) -> dict:
        return {
            "codigo": self.codigo,
            "nome": self.nome,
            "cnpj": self.cnpj,
            "texto": self.texto,
        }

    @classmethod
    def de_dict(cls, dados: dict) -> "Empresa":
        if not isinstance(dados, dict):
            return cls()
        return cls(
            codigo=str(dados.get("codigo") or "").strip(),
            nome=str(dados.get("nome") or "").strip(),
            cnpj=re.sub(r"\D", "", str(dados.get("cnpj") or "")),
            texto=str(dados.get("texto") or "").strip(),
        )

    @classmethod
    def de_codigo(cls, codigo: str, nome: str = "") -> "Empresa":
        """Cria a partir do codigo digitado (modo manual, sem ler o ERP)."""
        limpo = re.sub(r"[^0-9A-Za-z_-]", "", str(codigo or ""))
        if limpo.isdigit():
            limpo = limpo.zfill(3)
        return cls(codigo=limpo, nome=nome.strip(), texto=nome.strip())


def normalizar_empresas(valor) -> list[dict]:
    """Aceita o formato antigo (lista de dicts) e devolve sempre dicts."""
    if not isinstance(valor, list):
        return []
    out = []
    for item in valor:
        if isinstance(item, dict):
            info = Empresa.de_dict(item)
        elif isinstance(item, str):
            info = Empresa.de_codigo(item)
        else:
            continue
        if info.codigo or info.nome:
            out.append(info.como_dict())
    return out


def normalizar_bloco(valor) -> str:
    """Aceita 0/1/7/15/'dia'/'semana'/'mes' e devolve um modo valido."""
    texto = str(valor if valor is not None else "dia").strip().lower()
    texto = (
        texto.replace("á", "a").replace("â", "a").replace("ã", "a")
        .replace("é", "e").replace("ê", "e").replace("í", "i")
        .replace("ó", "o").replace("ô", "o").replace("ú", "u")
    )
    if texto in ("", "0", "1", "dia", "diario", "diario ", "dias"):
        return "dia"
    if texto in ("7", "semana", "semanal", "semanal ", "7 dias", "7 dias "):
        return "7"
    if texto in ("15", "quinzena", "quinzenal", "15 dias"):
        return "15"
    if texto in ("30", "mes", "mensal", "month", "31"):
        return "mes"
    try:
        if int(float(texto)) <= 1:
            return "dia"
    except (TypeError, ValueError):
        pass
    return "dia"


@dataclass
class Config:
    base: str = "redenovoposto"
    pasta_xml: Path = field(default_factory=pasta_xml_padrao)
    planilha: Path = APP_DIR / "NOVO POSTO - XML.xlsx"
    situacao: str = "Confirmado"
    situacao_indice: int = 1          # Cancelado(0), Confirmado(1), Denegado(2)...
    # Empresa/filial escolhida dentro da instancia. Vazio = todas (comportamento
    # antigo, sem filtro). `empresas` guarda a lista lida do ERP para o combo.
    empresa: str = ""
    empresas: list = field(default_factory=list)
    espera_pesquisa: float = 2.5
    timeout_pesquisa: int = 1800       # tempo maximo esperando a pesquisa terminar
    timeout_salvamento: int = 7200    # 2 horas (limite total)
    timeout_sem_progresso: int = 900  # sem sinal nenhum = travado (15 min)
    timeout_sem_progresso_erp: int = 3600  # ERP diz "Salvando"/Abortar ativo (1 h)
    intervalo_amostragem: float = 3.0
    tentativas_salvamento: int = 2
    tentativas_tela: int = 3
    tentativas_conexao: int = 2
    retentativas_falhas: int = 1      # voltas extras para os dias que ficarem FALHA
    validar_xml: bool = True
    verificar_conexao: bool = True
    erp_porta: int = 7459
    conferir_antes_continuar: bool = True
    conferir_validar_xml: bool = True
    abortar_em_timeout: bool = True
    mostrar_console: bool = True
    abas: int = 5
    pasta_tmp: str = ""              # vazio = pasta_xml.parent / _tmp_baixador
    limite_pendentes: int = 0        # 0 = todos os dias pendentes
    periodo_inicio: str = "01/01/2021"
    periodo_fim: str = "30/06/2021"
    limite_periodo: int = 0          # 0 = todos os dias do periodo
    atalho_abortar: str = "F12"
    modo_trabalho: bool = False       # avisa antes de assumir o mouse/teclado
    modo_trabalho_aviso: int = 60     # segundos de contagem antes de comecar
    modo_trabalho_prorrogar: int = 60 # quanto cada "Prorrogar" acrescenta
    modo_trabalho_espera_lote: int = 900  # seg. maximos esperando o lote salvar
    # Aviso flutuante (toast) durante o modo trabalho: mostra no canto da tela
    # o que a automacao esta fazendo. Transparente e arrastavel pela janela.
    aviso_flutuante: bool = True
    aviso_flutuante_transparencia: float = 0.85  # 0.3 = bem transparente
    bloco_modo: str = "dia"           # dia | 7 | 15 | mes (dias por pesquisa/save)
    log_detalhado: bool = False       # False = grava so avisos/erros/resumo
    # Conexao com o ERP: depois de uma queda de canal, espera reconectar e
    # refaz o dia/bloco sozinho, em vez de encerrar a rodada.
    tentativas_reconexao: int = 2     # 0 desliga a retentativa automatica
    espera_reconexao: int = 90        # segundos esperando o ERP voltar
    # Modo insistente: enquanto sobrarem dias, espera `insistente_espera`
    # segundos e recomeca a rodada sozinho. Roda ate o trabalho terminar ou o
    # operador parar (Parar/F12). Limite de horas em 0 = sem limite.
    modo_insistente: bool = False
    insistente_espera: int = 300      # 5 minutos entre as rodadas
    insistente_limite_horas: float = 0  # 0 = insiste ate terminar
    # Atualizacao pelas releases do GitHub (repositorio fixo em versao.py).
    atualizacao_auto: bool = True     # verifica sozinho ao abrir o painel
    atualizacao_canal: str = "estavel"  # estavel | pre
    atualizacao_intervalo_horas: int = 24
    # Ignorado: mantido so para configs antigos. O repositorio e fixo.
    atualizacao_repo: str = ""

    @property
    def staging_root(self) -> Path:
        if self.pasta_tmp:
            return expandir_caminho(self.pasta_tmp)
        return self.pasta_xml.parent / "_tmp_baixador"

    @property
    def empresa_atual(self) -> Optional[Empresa]:
        """Empresa escolhida (None = todas as empresas da instancia)."""
        codigo = str(self.empresa or "").strip()
        if not codigo:
            return None
        for item in self.empresas or []:
            info = Empresa.de_dict(item)
            if info.codigo == codigo or info.nome == codigo:
                return info
        return Empresa.de_codigo(codigo)

    def sufixo_empresa(self) -> str:
        """Pedaco do nome de trabalho/manifesto: vazio quando sao todas."""
        emp = self.empresa_atual
        return emp.slug if emp is not None else ""

    def nome_empresa(self) -> str:
        """Nome da empresa para o NOME DO ARQUIVO (vazio = todas).

        Usa o nome como o operador ve no ERP ("POSTO VILAR"), trocando espacos
        e acentos por "_"; cai para o codigo se o nome nao for conhecido.
        """
        emp = self.empresa_atual
        if emp is None:
            return ""
        bruto = (emp.nome or "").strip()
        if not bruto:
            return emp.codigo or ""
        limpo = re.sub(r"\s+", "-", bruto)
        limpo = re.sub(r"[^0-9A-Za-z_-]+", "", limpo).strip("-_")
        return limpo or emp.codigo or ""

    def __post_init__(self) -> None:
        # Aceita "~", %USERPROFILE% e caminhos relativos vindos do config.json.
        self.pasta_xml = expandir_caminho(self.pasta_xml)
        self.empresas = normalizar_empresas(self.empresas)
        self.empresa = str(self.empresa or "").strip()

    @classmethod
    def load(cls) -> "Config":
        cfg = cls()
        if CONFIG_PATH.exists():
            try:
                data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
                for key, value in data.items():
                    if hasattr(cfg, key):
                        if key == "pasta_xml":
                            value = expandir_caminho(value)
                        elif key == "planilha":
                            value = expandir_caminho(value, APP_DIR / "NOVO POSTO - XML.xlsx")
                        elif key == "log_detalhado":
                            if isinstance(value, str):
                                value = value.strip().lower() not in (
                                    "", "0", "false", "nao", "não", "off",
                                )
                            else:
                                value = bool(value)
                        elif key == "bloco_modo":
                            value = normalizar_bloco(value)
                        elif key == "empresas":
                            value = normalizar_empresas(value)
                        setattr(cfg, key, value)
            except Exception as exc:
                print(f"AVISO: config.json invalido ({exc}); usando padroes.")
        else:
            cfg.save()
        return cfg

    def save(self) -> None:
        # Se a pasta for a padrao do usuario, grava "~" para o config.json
        # continuar valido em outra maquina/usuario. Vale para a pasta da
        # instancia (Documentos\<instancia>) e para a pasta antiga fixa.
        pasta_txt = str(self.pasta_xml)
        padroes = [pasta_xml_padrao(), pasta_instancia(self.base)]
        for padrao in padroes:
            try:
                if Path(self.pasta_xml).resolve() == Path(padrao).resolve():
                    pasta_txt = "~/Documents/" + padrao.name
                    break
            except OSError:
                continue
        data = {
            "base": self.base,
            "empresa": self.empresa,
            "empresas": normalizar_empresas(self.empresas),
            "pasta_xml": pasta_txt,
            "planilha": str(self.planilha),
            "situacao": self.situacao,
            "situacao_indice": self.situacao_indice,
            "espera_pesquisa": self.espera_pesquisa,
            "timeout_pesquisa": self.timeout_pesquisa,
            "timeout_salvamento": self.timeout_salvamento,
            "timeout_sem_progresso": self.timeout_sem_progresso,
            "timeout_sem_progresso_erp": self.timeout_sem_progresso_erp,
            "intervalo_amostragem": self.intervalo_amostragem,
            "tentativas_salvamento": self.tentativas_salvamento,
            "tentativas_tela": self.tentativas_tela,
            "tentativas_conexao": self.tentativas_conexao,
            "retentativas_falhas": self.retentativas_falhas,
            "validar_xml": self.validar_xml,
            "verificar_conexao": self.verificar_conexao,
            "erp_porta": self.erp_porta,
            "conferir_antes_continuar": self.conferir_antes_continuar,
            "conferir_validar_xml": self.conferir_validar_xml,
            "abortar_em_timeout": self.abortar_em_timeout,
            "mostrar_console": self.mostrar_console,
            "abas": self.abas,
            "pasta_tmp": self.pasta_tmp,
            "limite_pendentes": self.limite_pendentes,
            "periodo_inicio": self.periodo_inicio,
            "periodo_fim": self.periodo_fim,
            "limite_periodo": self.limite_periodo,
            "atalho_abortar": self.atalho_abortar,
            "modo_trabalho": self.modo_trabalho,
            "modo_trabalho_aviso": self.modo_trabalho_aviso,
            "modo_trabalho_prorrogar": self.modo_trabalho_prorrogar,
            "modo_trabalho_espera_lote": self.modo_trabalho_espera_lote,
            "aviso_flutuante": bool(self.aviso_flutuante),
            "aviso_flutuante_transparencia": float(
                self.aviso_flutuante_transparencia
            ),
            "bloco_modo": normalizar_bloco(self.bloco_modo),
            "log_detalhado": bool(self.log_detalhado),
            "tentativas_reconexao": int(self.tentativas_reconexao),
            "espera_reconexao": int(self.espera_reconexao),
            "modo_insistente": bool(self.modo_insistente),
            "insistente_espera": int(self.insistente_espera),
            "insistente_limite_horas": float(self.insistente_limite_horas),
            "atualizacao_auto": bool(self.atualizacao_auto),
            "atualizacao_canal": str(self.atualizacao_canal or "estavel"),
            "atualizacao_intervalo_horas": int(
                self.atualizacao_intervalo_horas or 24
            ),
        }
        CONFIG_PATH.write_text(
            json.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8"
        )


# ---------------------------------------------------------------------------
# Estado persistente (dias sem registro / tentativas)
# ---------------------------------------------------------------------------

class Estado:
    def __init__(self, path: Path = STATE_PATH):
        self.path = path
        self.data: dict = {}
        if path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                self.data = {}

    def get(self, d: date) -> dict:
        return self.data.get(d.isoformat(), {})

    def set(self, d: date, **kwargs) -> None:
        item = self.data.setdefault(d.isoformat(), {})
        item.update(kwargs)
        item["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        self.path.write_text(
            json.dumps(self.data, indent=2, ensure_ascii=False), encoding="utf-8"
        )


class Progresso:
    """Guarda o periodo em andamento para poder continuar de onde parou."""

    def __init__(self, path: Path = PROGRESS_PATH):
        self.path = path
        self.data: dict = {}
        if path.exists():
            try:
                self.data = json.loads(path.read_text(encoding="utf-8"))
            except Exception:
                self.data = {}

    def _save(self) -> None:
        self.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        self.path.write_text(
            json.dumps(self.data, indent=2, ensure_ascii=False), encoding="utf-8"
        )

    def ativo(self) -> bool:
        return bool(self.data.get("inicio") and self.data.get("fim"))

    def iniciar(self, inicio: date, fim: date, forcar: bool) -> None:
        self.data = {
            "inicio": inicio.isoformat(),
            "fim": fim.isoformat(),
            "forcar": bool(forcar),
            "concluidos": [],
            "falhas": {},
            "criado_em": datetime.now().isoformat(timespec="seconds"),
            "concluido": False,
        }
        self._save()

    def inicio(self) -> date:
        return date.fromisoformat(self.data["inicio"])

    def fim(self) -> date:
        return date.fromisoformat(self.data["fim"])

    def concluir_dia(self, d: date) -> None:
        lst = self.data.setdefault("concluidos", [])
        if d.isoformat() not in lst:
            lst.append(d.isoformat())
            lst.sort()
        self.data.setdefault("falhas", {}).pop(d.isoformat(), None)
        self._save()

    def falhar_dia(self, d: date, msg: str) -> None:
        self.data.setdefault("falhas", {})[d.isoformat()] = msg
        self._save()

    def concluido(self) -> bool:
        return bool(self.data.get("concluido"))

    def marcar_concluido(self) -> None:
        self.data["concluido"] = True
        self._save()

    def concluidos(self) -> set[str]:
        return set(self.data.get("concluidos", []))

    def restantes(
        self, plan: "Planilha", estado: "Estado", limite: int = 0
    ) -> list[date]:
        """Dias do periodo que ainda faltam, na ordem."""
        if not self.ativo():
            return []
        todos = dias_periodo(self.inicio(), self.fim())
        pend = filtrar_a_processar(
            plan, estado, todos, forcar=bool(self.data.get("forcar"))
        )
        feitos = self.concluidos()
        rest = [d for d in pend if d.isoformat() not in feitos]
        if limite > 0:
            rest = rest[:limite]
        return rest

    def resumo(self, plan: "Planilha", estado: "Estado") -> str:
        if not self.ativo():
            return "Nenhum periodo em andamento."
        inicio, fim = self.inicio(), self.fim()
        todos = dias_periodo(inicio, fim)
        pend = filtrar_a_processar(
            plan, estado, todos, forcar=bool(self.data.get("forcar"))
        )
        feitos = self.concluidos()
        feitos_no_periodo = [d for d in pend if d.isoformat() in feitos]
        rest = [d for d in pend if d.isoformat() not in feitos]
        falhas = self.data.get("falhas", {})
        prox = f" | proximo: {fmt_date(rest[0])}" if rest else " | periodo concluido"
        txt = (
            f"Periodo {fmt_date(inicio)} a {fmt_date(fim)}: "
            f"{len(todos)} dia(s), {len(pend)} a fazer, "
            f"{len(feitos_no_periodo)} feito(s), {len(rest)} restante(s)"
        )
        if falhas:
            ultimas = list(falhas.keys())[-3:]
            txt += f" | falhas: {', '.join(ultimas)}"
        return txt + prox


# ---------------------------------------------------------------------------
# Snapshot da pasta e manifesto por dia
# ---------------------------------------------------------------------------

def contar_xmls(pasta: Path) -> tuple[int, int]:
    """(quantidade, bytes) de XMLs na arvore, sem montar dicionario."""
    qtd = 0
    total = 0
    if not pasta.exists():
        return 0, 0
    pilha = [pasta]
    while pilha:
        atual = pilha.pop()
        try:
            with os.scandir(atual) as it:
                for e in it:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            pilha.append(Path(e.path))
                        elif e.name.lower().endswith(".xml"):
                            qtd += 1
                            total += e.stat(follow_symlinks=False).st_size
                    except OSError:
                        continue
        except OSError:
            continue
    return qtd, total


def snapshot_xmls(pasta: Path) -> dict[str, tuple[int, int]]:
    """Mapa caminho-relativo -> (tamanho, mtime_ns) de todos os XMLs."""
    snap: dict[str, tuple[int, int]] = {}
    if not pasta.exists():
        return snap
    pilha = [pasta]
    while pilha:
        atual = pilha.pop()
        try:
            with os.scandir(atual) as it:
                for e in it:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            pilha.append(Path(e.path))
                        elif e.name.lower().endswith(".xml"):
                            st = e.stat(follow_symlinks=False)
                            rel = Path(e.path).relative_to(pasta).as_posix()
                            snap[rel] = (st.st_size, st.st_mtime_ns)
                    except OSError:
                        continue
        except OSError:
            continue
    return snap


def diff_snapshots(
    antes: dict[str, tuple[int, int]], depois: dict[str, tuple[int, int]]
) -> list[str]:
    """Arquivos novos ou modificados entre dois snapshots."""
    return [rel for rel, meta in depois.items() if antes.get(rel) != meta]


def arquivos_do_save(pasta: Path, desde: float) -> list[str]:
    """XMLs criados/modificados desde `desde`, podando por mtime de diretorio.

    Nao monta um snapshot da arvore inteira (inviavel com milhoes de XMLs):
    so lista os arquivos de diretorios tocados desde o inicio do save. Arquivos
    sobrescritos em diretorios antigos podem nao aparecer; nesse caso eles ja
    estao no manifesto de uma tentativa anterior.
    """
    limite = desde - 5.0
    out: list[str] = []
    if not pasta.exists():
        return out
    pilha = [pasta]
    while pilha:
        atual = pilha.pop()
        try:
            recente = atual.stat().st_mtime >= limite
        except OSError:
            continue
        try:
            with os.scandir(atual) as it:
                for e in it:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            pilha.append(Path(e.path))
                        elif e.name.lower().endswith(".xml") and recente:
                            if e.stat(follow_symlinks=False).st_mtime >= limite:
                                out.append(
                                    Path(e.path).relative_to(pasta).as_posix()
                                )
                    except OSError:
                        continue
        except OSError:
            continue
    return out


def xml_bem_formado(path: Path) -> bool:
    try:
        ET.parse(str(path))
        return True
    except (ET.ParseError, OSError, ValueError):
        return False


def _ler_inicio_xml(path: Path, limite: int = 16384) -> str:
    try:
        with open(path, "rb") as f:
            raw = f.read(limite)
    except OSError:
        return ""
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", errors="replace")
    try:
        return raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw.decode("cp1252", errors="replace")


def ler_xml_resumo(
    path: Path, validar: bool = True
) -> tuple[str, str, Optional[date], str]:
    """Le o comeco do XML e devolve (tipo, chave, data de emissao, problema).

    tipo    = 'nfe' | 'evento' | 'outro' | 'ausente' | 'vazio' | 'invalido'
    chave   = 44 digitos (NF-e) ou 52 digitos (evento)
    data    = dhEmi/dEmi do documento (None se nao houver)
    problema= '' ou descricao curta

    NF-e e evento sao coisas diferentes: o nome do evento tambem contem a
    chave da NF-e, entao contar/duplicar apenas pelo nome gera falso positivo.
    """
    try:
        st = path.stat()
    except OSError:
        return "ausente", "", None, "ausente"
    if not path.is_file():
        return "ausente", "", None, "nao e arquivo"
    if st.st_size <= 0:
        return "vazio", "", None, "vazio"
    if validar and not xml_bem_formado(path):
        return "invalido", "", None, "xml invalido"

    texto = _ler_inicio_xml(path)
    if not texto:
        return "invalido", "", None, "nao consegui ler"

    tipo = "outro"
    if re.search(r"<\s*nfeProc\b", texto) or re.search(r"<\s*NFe\b", texto):
        tipo = "nfe"
    elif re.search(r"<\s*procEventoNFe\b", texto) or re.search(r"<\s*evento\b", texto):
        tipo = "evento"

    chave = ""
    m = re.search(
        r"infNFe[^>]{0,200}\bId\s*=\s*[\"']\s*NFe\s*(\d{44})", texto, re.I | re.S
    )
    if m:
        chave = m.group(1)
    else:
        m = re.search(
            r"infEvento[^>]{0,200}\bId\s*=\s*[\"']\s*ID\s*(\d{52})",
            texto, re.I | re.S,
        )
        if m:
            chave = m.group(1)
        else:
            m = re.search(r"<chNFe>\s*(\d{44})\s*</chNFe>", texto, re.I)
            if m:
                chave = m.group(1)

    def _achar_data(txt: str) -> Optional[date]:
        if not txt:
            return None
        m = re.search(
            r"<(?:\w+:)?(?:dhEmi|dEmi|dhEmissao)\b[^>]*>\s*"
            r"(\d{4})-(\d{2})-(\d{2})",
            txt, re.I,
        )
        if not m and tipo == "evento":
            m = re.search(
                r"<(?:\w+:)?dhEvento\b[^>]*>\s*(\d{4})-(\d{2})-(\d{2})",
                txt, re.I,
            )
        if not m:
            return None
        try:
            return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
        except ValueError:
            return None

    data = _achar_data(texto)

    # Se o trecho inicial nao bastou, tenta o arquivo inteiro (XMLs sao pequenos).
    if (not chave or data is None) and tipo in ("nfe", "evento") \
            and st.st_size <= 2 * 1024 * 1024:
        try:
            texto = path.read_text(encoding="utf-8", errors="replace")
        except OSError:
            texto = ""
        if texto:
            if not chave:
                m = re.search(
                    r"infNFe[^>]{0,200}\bId\s*=\s*[\"']\s*NFe\s*(\d{44})",
                    texto, re.I | re.S,
                )
                if not m:
                    m = re.search(
                        r"infEvento[^>]{0,200}\bId\s*=\s*[\"']\s*ID\s*(\d{52})",
                        texto, re.I | re.S,
                    )
                if not m:
                    m = re.search(r"<chNFe>\s*(\d{44})\s*</chNFe>", texto, re.I)
                if m:
                    chave = m.group(1)
            if data is None:
                data = _achar_data(texto)

    problema = ""
    if tipo == "nfe" and not chave:
        problema = "sem chave infNFe"
    elif tipo == "evento" and not chave:
        problema = "sem chave infEvento/chNFe"
    elif tipo == "outro":
        problema = "tipo de XML nao reconhecido"

    # O nome do arquivo deve conter a mesma chave do conteudo.
    nome_chave = re.search(r"(\d{44})", path.name)
    if nome_chave and chave and tipo in ("nfe", "evento"):
        chave_nome = nome_chave.group(1)
        if tipo == "nfe":
            confere_nome = chave == chave_nome
        else:
            # infEvento Id = tpEvento(6) + chave NF-e(44) + sequencia(2)
            confere_nome = (
                chave[6:50] == chave_nome or chave_nome in chave
            )
        if not confere_nome:
            problema = (
                (problema + "; ") if problema else ""
            ) + "chave do nome difere do XML"

    return tipo, chave, data, problema


def classificar_xml(
    path: Path, validar: bool = True
) -> tuple[str, str, str]:
    """Classifica um XML do acervo sem alterar nada.

    Retorna (tipo, chave, problema); ver ler_xml_resumo() para a data tambem.
    """
    tipo, chave, _data, problema = ler_xml_resumo(path, validar=validar)
    return tipo, chave, problema


class Manifesto:
    """Lista auditavel dos XMLs gravados para um dia.

    A uniao das tentativas e a fonte de verdade da conferencia: nao depende de
    mtime, do mes de emissao nem de a pasta estar limpa. Se o ERP abortar no
    meio, o manifesto tem menos arquivos que o marcado e o dia falha.
    """

    def __init__(self, base: str, d: date, situacao: str = "",
                 empresa: str = ""):
        """`empresa` aceita o codigo ("001") ou o slug ("emp001") do arquivo.

        O nome do arquivo usa SEMPRE o slug; o JSON guarda o codigo, que e o
        que o operador ve no painel.
        """
        MANIFESTOS_DIR.mkdir(parents=True, exist_ok=True)
        slug = Empresa.slug_de(empresa)
        codigo = Empresa.codigo_de_slug(empresa)
        self.empresa = codigo
        self.path = manifesto_path(base, d, slug)
        self.data: dict = {
            "versao": 1,
            "base": base,
            "empresa": codigo,
            "data": d.isoformat(),
            "situacao": situacao,
            "marcados": 0,
            "arquivos": [],
            "tentativas": [],
            "criado_em": datetime.now().isoformat(timespec="seconds"),
            "atualizado_em": "",
        }
        if self.path.exists():
            try:
                carregado = json.loads(self.path.read_text(encoding="utf-8"))
                if isinstance(carregado, dict):
                    antiga = carregado.get("situacao") or ""
                    if situacao and antiga and antiga != situacao:
                        # Manifesto de outra situacao (ex.: Cancelado): recomeca.
                        pass
                    else:
                        self.data.update(carregado)
                        self.data["situacao"] = situacao or antiga
            except Exception:
                pass
        self.arquivos: set[str] = set(self.data.get("arquivos") or [])

    @staticmethod
    def para(base: str, d: date, situacao: str = "",
             empresa: str = "") -> "Manifesto":
        return Manifesto(base, d, situacao, empresa)

    def total(self) -> int:
        return len(self.arquivos)

    @property
    def documentos(self) -> Optional[int]:
        """NF-e validas e unicas (nao conta eventos). None = manifesto antigo."""
        valor = self.data.get("documentos")
        if valor is None:
            return None
        try:
            return int(valor)
        except (TypeError, ValueError):
            return None

    @property
    def eventos(self) -> int:
        try:
            return int(self.data.get("eventos") or 0)
        except (TypeError, ValueError):
            return 0

    def base_contagem(self) -> int:
        docs = self.documentos
        return docs if docs is not None else self.total()

    def faltam(self, marcados: int) -> int:
        return max(0, int(marcados) - self.base_contagem())

    def completo(self, marcados: int) -> bool:
        return self.base_contagem() >= int(marcados)

    def adicionar(
        self, arquivos: list[str], marcados: int, tentativa: int, erro: str = ""
    ) -> None:
        novos = set(arquivos) - self.arquivos
        self.arquivos.update(arquivos)
        self.data["marcados"] = int(marcados)
        if novos:
            # A contagem por tipo sera refeita no proximo validar().
            for campo in ("documentos", "eventos", "outros", "nfe_arquivos",
                          "sem_chave"):
                self.data.pop(campo, None)
        tentativas = self.data.get("tentativas")
        if not isinstance(tentativas, list):
            tentativas = []
            self.data["tentativas"] = tentativas
        tentativas.append({
            "em": datetime.now().isoformat(timespec="seconds"),
            "tentativa": int(tentativa),
            "novos": len(arquivos),
            "total": self.total(),
            "erro": erro,
        })
        self._salvar()

    def validar(
        self,
        pasta: Path,
        log: Optional["Log"] = None,
        validar_xml: bool = True,
    ) -> int:
        """Remove ausentes/vazios/corrompidos e recontam NF-e x eventos.

        A contagem de NF-e usa a chave infNFe unica. Um evento (procEventoNFe)
        tem a mesma chave da NF-e no nome, mas nao e um documento: fica em
        'eventos' e nao entra no total que precisa bater com 'marcados'.
        """
        invalidos: list[tuple[str, str]] = []
        chaves_nfe: set[str] = set()
        nfe_arquivos = eventos = outros = sem_chave = 0
        avisos_chave: list[str] = []
        for rel in sorted(self.arquivos):
            checar_aborto()
            p = pasta / Path(rel)
            tipo, chave, problema = classificar_xml(p, validar=validar_xml)
            if tipo == "invalido" and validar_xml:
                # antivirus/ERP podem segurar o arquivo por instantes
                time.sleep(0.25)
                tipo, chave, problema = classificar_xml(p, validar=validar_xml)
            if tipo in ("ausente", "vazio", "invalido"):
                motivo = problema or {
                    "ausente": "ausente",
                    "vazio": "vazio",
                    "invalido": "xml invalido",
                }[tipo]
                invalidos.append((rel, motivo))
                if tipo == "invalido":
                    self._quarentenar(pasta, rel)
                continue
            if tipo == "nfe":
                nfe_arquivos += 1
                if chave:
                    chaves_nfe.add(chave)
                else:
                    sem_chave += 1
            elif tipo == "evento":
                eventos += 1
            else:
                outros += 1
            if problema:
                avisos_chave.append(f"{rel}: {problema}")
        for rel, motivo in invalidos:
            self.arquivos.discard(rel)
            if log:
                log.warn(f"Manifesto: removendo {rel} ({motivo}).")
        for aviso in avisos_chave:
            if log:
                log.warn(f"Manifesto: {aviso}.")
        documentos = len(chaves_nfe) + sem_chave
        mudou = (
            bool(invalidos)
            or self.data.get("documentos") != documentos
            or self.data.get("eventos") != eventos
            or self.data.get("outros") != outros
            or self.data.get("nfe_arquivos") != nfe_arquivos
            or self.data.get("sem_chave") != sem_chave
        )
        self.data["documentos"] = documentos
        self.data["nfe_arquivos"] = nfe_arquivos
        self.data["eventos"] = eventos
        self.data["outros"] = outros
        self.data["sem_chave"] = sem_chave
        if mudou:
            self._salvar()
        return self.total()

    def _quarentenar(self, pasta: Path, rel: str) -> None:
        src = pasta / Path(rel)
        if not src.exists():
            return
        dest = QUARENTENA_DIR / self.data["data"] / Path(rel)
        try:
            dest.parent.mkdir(parents=True, exist_ok=True)
            shutil.move(str(src), str(dest))
        except OSError:
            pass

    def _salvar(self) -> None:
        self.data["arquivos"] = sorted(self.arquivos)
        self.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        MANIFESTOS_DIR.mkdir(parents=True, exist_ok=True)
        tmp = self.path.with_suffix(".json.tmp")
        tmp.write_text(
            json.dumps(self.data, indent=2, ensure_ascii=False), encoding="utf-8"
        )
        os.replace(tmp, self.path)

    def resumo(self) -> str:
        return (
            f"manifesto {self.data.get('data')}: {self.base_contagem()} NF-e + "
            f"{self.eventos} evento(s) de {self.data.get('marcados', 0)} marcado(s)"
        )


# ---------------------------------------------------------------------------
# Staging por dia (abas paralelas)
# ---------------------------------------------------------------------------

def pasta_staging(cfg: "Config", d: date) -> Path:
    # Uma pasta por empresa quando ha filtro: senao os XMLs de empresas
    # diferentes se misturariam e o manifesto nao fecharia.
    empresa = cfg.sufixo_empresa() if hasattr(cfg, "sufixo_empresa") else ""
    extra = f"_{empresa}" if empresa else ""
    return cfg.staging_root / f"{d:%Y-%m-%d}{extra}"


def semear_manifesto(
    manifest: "Manifesto", staging: Path, marcados: int, log: Optional["Log"] = None
) -> int:
    """Adiciona ao manifesto os XMLs que ja estao no staging (recuperacao)."""
    if not staging.exists():
        return manifest.total()
    snap = snapshot_xmls(staging)
    if not snap:
        return manifest.total()
    antes = manifest.total()
    manifest.adicionar(
        list(snap.keys()),
        int(marcados or manifest.data.get("marcados") or 0),
        0,
        "semeado do staging",
    )
    if manifest.total() != antes and log:
        log.info(
            f"Manifesto recuperado do staging: {manifest.total()} arquivo(s) em {staging}."
        )
    return manifest.total()


def evidencias_do_dia(cfg: "Config", d: date) -> tuple[int, int]:
    """Quantos arquivos ja existem para o dia (staging e manifesto).

    Serve para desconfiar de um "0 registros" novo: se o dia ja tem XMLs no
    staging ou marcados no manifesto, o ERP nao pode estar dizendo 0.
    """
    stg_arquivos = 0
    marcados_man = 0
    try:
        stg = pasta_staging(cfg, d)
        if stg.exists():
            stg_arquivos = contar_xmls(stg)[0]
    except Exception:
        pass
    try:
        man = Manifesto.para(cfg.base, d, cfg.situacao, cfg.sufixo_empresa())
        marcados_man = safe_int(man.data.get("marcados"))
    except Exception:
        pass
    return marcados_man, stg_arquivos


def dia_testemunha(
    estado: Optional["Estado"], d: date, limite_dias: int = 15
) -> Optional[date]:
    """Dia proximo ja confirmado COM registros, para provar que o ERP responde.

    Serve de testemunha: se o ERP devolver 0 tambem nesse dia (que ja se sabe
    ter XMLs), o zero do dia em duvida nao e do dia, e sim do ERP (sessao/canal
    caido). Sem testemunha nao da para provar nada.
    """
    if estado is None:
        return None
    candidatos: list[tuple[int, date]] = []
    for iso, item in (getattr(estado, "data", None) or {}).items():
        try:
            if item.get("status") != "ok":
                continue
            if safe_int(item.get("marcados")) <= 0:
                continue
            dd = date.fromisoformat(iso)
        except (ValueError, TypeError):
            continue
        if dd == d:
            continue
        candidatos.append((abs((dd - d).days), dd))
    if not candidatos:
        return None
    candidatos.sort()
    for distancia, dd in candidatos:
        if distancia <= limite_dias:
            return dd
    return None


def provar_erp_responde(
    erp: "ERP",
    cfg: "Config",
    form,
    d: date,
    log: Optional["Log"] = None,
    estado: Optional["Estado"] = None,
) -> None:
    """Pesquisa um dia testemunha para saber se o ERP ainda responde.

    Chamado quando o ERP diz 0 registros: um zero falso (sessao caida, canal
    perdido) e o que ja marcou dias inteiros como SEM REGISTROS por engano.
    Se a testemunha tambem vier 0, levanta ErroSessaoERP; se vier > 0, o ERP
    esta vivo e o zero do dia pode ser levado a serio.
    """
    testemunha = dia_testemunha(estado, d)
    if testemunha is None:
        if log is not None:
            log.warn(
                "Sem dia de controle (nenhum dia proximo ja confirmado com "
                "registros); o zero sera aceito apenas pela releitura."
            )
        return
    if log is not None:
        log.info(
            f"Conferindo se o ERP ainda responde: pesquisa de controle em "
            f"{fmt_date(testemunha)} (dia com registros ja confirmados)."
        )
    try:
        erp.preencher_filtros(form, testemunha)
        erp.pesquisar(form, testemunha)
        n, _soma = erp.marcar_todos(form)
        erp.desmarcar_todos(form)
    except ErroSessaoERP:
        raise
    except ErroERP as exc:
        raise ErroSessaoERP(
            f"a pesquisa de controle em {fmt_date(testemunha)} falhou ({exc}); "
            "o ERP nao esta respondendo, entao o dia nao pode ser SEM REGISTROS"
        ) from exc
    if n <= 0:
        if log is not None:
            log.error(
                f"O dia de controle {fmt_date(testemunha)} (que tem registros) "
                "tambem voltou 0: o ERP esta sem resposta. Nao vou aceitar o 0."
            )
        raise ErroSessaoERP(
            f"o ERP respondeu 0 tambem para {fmt_date(testemunha)}, que tem "
            "registros confirmados; a sessao/canal do ERP caiu"
        )
    if log is not None:
        log.info(
            f"ERP respondeu normal no dia de controle {fmt_date(testemunha)} "
            f"({n} registros)."
        )


def sem_registros_confiavel(
    erp: "ERP",
    cfg: "Config",
    form,
    d: date,
    log: Optional["Log"] = None,
    estado: Optional["Estado"] = None,
) -> bool:
    """Decide se o '0 registros' pode ser aceito como SEM REGISTROS.

    Regra: so aceita quando o proprio ERP confirma (releitura estavel + sem
    erro de conexao), o dia de controle comprova que o ERP responde E nao ha
    prova contraria (staging/manifesto do dia com arquivos). Caso contrario
    levanta ErroERP/ErroSessaoERP, e o dia fica FALHA e volta na proxima rodada
    em vez de ser descartado.
    """
    marcados_man, stg_arquivos = evidencias_do_dia(cfg, d)
    if marcados_man > 0 or stg_arquivos > 0:
        msg = (
            f"o ERP respondeu 0 registros, mas o dia ja tem "
            f"{stg_arquivos} arquivo(s) no staging e {marcados_man} "
            "registro(s) no manifesto; nao vou marcar como SEM REGISTROS"
        )
        if log is not None:
            log.error(msg)
        raise ErroERP(msg)
    ok, motivo = erp.confirmar_sem_registros(form, 0)
    if log is not None:
        if ok:
            log.info(f"0 registros confirmado ({motivo}).")
        else:
            log.error(f"0 registros NAO confirmado ({motivo}).")
    if not ok:
        raise ErroERP(
            f"o ERP respondeu 0 registros mas nao consegui confirmar "
            f"({motivo}); o dia fica FALHA para tentar de novo."
        )
    # Ultima prova: o ERP ainda responde em um dia que tem registros?
    provar_erp_responde(erp, cfg, form, d, log, estado)
    return True


def mesclar_staging(staging: Path, destino: Path, log: "Log") -> dict:
    """Move os XMLs do staging para o acervo final, sem sobrescrever iguais."""
    res = {"movidos": 0, "iguais": 0, "substituidos": 0, "erros": 0}
    if not staging.exists():
        return res
    for raiz, _, arquivos in os.walk(staging):
        for nome in arquivos:
            if not nome.lower().endswith(".xml"):
                continue
            src = Path(raiz) / nome
            rel = src.relative_to(staging)
            dst = destino / rel
            try:
                dst.parent.mkdir(parents=True, exist_ok=True)
                if dst.exists():
                    if dst.stat().st_size == src.stat().st_size:
                        src.unlink()
                        res["iguais"] += 1
                    else:
                        os.replace(src, dst)
                        res["substituidos"] += 1
                else:
                    os.replace(src, dst)
                    res["movidos"] += 1
            except OSError as exc:
                res["erros"] += 1
                log.warn(f"Falha ao mesclar {rel}: {exc}")
    # remove diretorios vazios do staging
    for raiz, _, _ in os.walk(staging, topdown=False):
        try:
            Path(raiz).rmdir()
        except OSError:
            pass
    log.info(
        "Mesclagem: "
        f"{res['movidos']} novo(s), {res['iguais']} igual(is), "
        f"{res['substituidos']} substituido(s), {res['erros']} erro(s)."
    )
    return res


# ---------------------------------------------------------------------------
# Arquivo de trabalho (um por periodo)
# ---------------------------------------------------------------------------

class Trabalho:
    """Registro paralelo por periodo: uma linha por dia, com o que foi baixado.

    O JSON e a fonte de verdade e a visao humana. No final do arquivo fica a
    chave 'exportacao_mensal' com uma linha por mes (dias 1..31), pronta para
    copiar para a planilha.
    """

    STATUS_PENDENTE = "PENDENTE"
    STATUS_OK = "OK"
    STATUS_FALHA = "FALHA"
    STATUS_ABORTADO = "ABORTADO"
    STATUS_SEM = "SEM REGISTROS"
    STATUS_JA = "JA NA PLANILHA"

    def __init__(self, json_path: Path):
        self.json_path = Path(json_path)
        # Aceita .work (formato atual), .json (trabalhos antigos) e .xlsx
        # (modo legado de planilha).
        if self.json_path.suffix.lower() == ".xlsx":
            self.json_path = self.json_path.with_suffix(Trabalho.EXTENSAO)
        if self.json_path.suffix.lower() not in (
            Trabalho.EXTENSAO, *Trabalho.EXTENSOES_ANTIGAS,
        ):
            self.json_path = self.json_path.with_suffix(Trabalho.EXTENSAO)
        self.xlsx_path = self.json_path.with_suffix(".xlsx")
        self.data: dict = {}
        if self.json_path.exists():
            try:
                self.data = json.loads(self.json_path.read_text(encoding="utf-8"))
            except Exception:
                self.data = {}

    # ---- criacao / carga ----------------------------------------------
    # Extensao propria do programa: por dentro e JSON, mas o nome deixa claro
    # que o arquivo e do Baixador e nao deve ser aberto/editado a mao.
    EXTENSAO = ".work"
    # Extensao antiga (.json), aceita para nao perder trabalhos ja criados.
    EXTENSOES_ANTIGAS = (".json",)

    @staticmethod
    def nome_arquivo(base: str, inicio: date, fim: date,
                     empresa_nome: str = "", numero: int = 0) -> str:
        """Nome do arquivo de trabalho.

        Formato: `<instancia>_<empresa>_<inicio>_a_<fim>.work`
        Ex.: `postosvilar_posto-vilar_2026-01-01_a_2026-10-31.work`

        Sem o prefixo "trabalho_" (o arquivo ja e um trabalho) e sem data/hora
        de criacao. Quando ja existe um arquivo com esse nome, `numero` entra
        como sufixo (`..._2.work`).
        """
        inst = re.sub(r"[^0-9A-Za-z_-]+", "_", base or "base").strip("_")
        emp = re.sub(r"[^0-9A-Za-z_-]+", "_", empresa_nome or "").strip("_")
        partes = [inst]
        if emp:
            partes.append(emp)
        partes.append(f"{inicio:%Y-%m-%d}_a_{fim:%Y-%m-%d}")
        nome = "_".join(partes)
        if numero > 1:
            nome += f"_{numero}"
        return nome + Trabalho.EXTENSAO

    @classmethod
    def criar(
        cls,
        base: str,
        inicio: date,
        fim: date,
        pasta_xml: Path,
        plan: "Planilha",
        estado: "Estado",
        refazer: bool = False,
        sufixo: str = "",
        empresa: str = "",
        empresa_nome: str = "",
    ) -> "Trabalho":
        """Cria o trabalho.

        `empresa` e o CODIGO ("001") gravado no JSON (usado nos manifestos e no
        staging). `empresa_nome` e o nome que aparece no NOME DO ARQUIVO, para
        o operador reconhecer o trabalho sem abrir. `sufixo` nao e mais usado
        no nome (o numero de desambiguacao e automatico).
        """
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        codigo = str(empresa or "").strip()
        nome_emp = (empresa_nome or "").strip()
        if not nome_emp and codigo:
            nome_emp = Empresa.de_codigo(codigo).nome or codigo
        # Se ja existe um arquivo com esse nome, acrescenta _2, _3...
        # (nunca usa data/hora no nome).
        numero = 1
        while True:
            nome = cls.nome_arquivo(base, inicio, fim, nome_emp, numero)
            path = TRABALHOS_DIR / nome
            if not path.exists():
                break
            numero += 1
        t = cls(path)
        t.data = {
            "versao": 1,
            "base": base,
            "empresa": codigo,
            "empresa_nome": nome_emp,
            "inicio": inicio.isoformat(),
            "fim": fim.isoformat(),
            "pasta_xml": str(pasta_xml),
            "refazer": bool(refazer),
            "criado_em": datetime.now().isoformat(timespec="seconds"),
            "atualizado_em": datetime.now().isoformat(timespec="seconds"),
            "dias": {},
        }
        for d in dias_periodo(inicio, fim):
            item = {
                "status": cls.STATUS_PENDENTE,
                "registros": 0,
                "baixados": 0,
                "novos": 0,
                "documentos": 0,
                "eventos": 0,
                "duracao": 0,
                "mensagem": "",
                "atualizado_em": "",
            }
            if not refazer and plan is not None and plan.has_value(d):
                valor = safe_int(plan.get(d))
                item.update(
                    status=cls.STATUS_JA,
                    registros=valor,
                    baixados=valor,
                    mensagem="valor ja existente na planilha",
                )
            elif not refazer and estado.get(d).get("status") == "sem_registros":
                item.update(
                    status=cls.STATUS_SEM,
                    mensagem="conferido antes: nenhum registro",
                )
            t.data["dias"][d.isoformat()] = item
        t._salvar_json()
        t.definir_ultimo()
        return t

    @classmethod
    def arquivos(cls) -> list[Path]:
        """Todos os arquivos de trabalho, `.work` (atual) e `.json` (antigos)."""
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        vistos: set[Path] = set()
        out: list[Path] = []
        for padrao in (f"*{cls.EXTENSAO}", "*.json"):
            for p in sorted(TRABALHOS_DIR.glob(padrao)):
                try:
                    if not p.is_file():
                        continue
                except OSError:
                    continue
                # Ignora lixo: ultimo.txt, exportações e afins.
                if p.name.lower().startswith(("ultimo", "export")):
                    continue
                chave = p.resolve()
                if chave in vistos:
                    continue
                vistos.add(chave)
                out.append(p)
        return out

    @classmethod
    def migrar_legado(cls, path: Path) -> Optional[Path]:
        """Converte um trabalho antigo `.json` para `.work` na primeira carga.

        Mantem o conteudo exatamente igual (o arquivo e JSON por dentro) e so
        ajusta o nome: tira o prefixo "trabalho_", tira a data/hora de criacao
        e usa o NOME da empresa no lugar do codigo. Devolve o novo caminho, ou
        None quando nao havia nada a migrar.

        Nada e apagado: o `.json` original fica ao lado como `*.json.bak`.
        """
        path = Path(path)
        if path.suffix.lower() != ".json":
            return None
        try:
            dados = json.loads(path.read_text(encoding="utf-8"))
        except Exception:
            return None
        if not isinstance(dados, dict):
            return None

        def _data(txt: str) -> Optional[date]:
            try:
                return date.fromisoformat(str(txt)[:10])
            except Exception:
                return None

        inicio = _data(dados.get("inicio") or "")
        fim = _data(dados.get("fim") or "")
        if inicio is None or fim is None:
            return None
        base = str(dados.get("base") or "")
        codigo = str(dados.get("empresa") or "")
        nome_emp = str(dados.get("empresa_nome") or "").strip()
        if not nome_emp and codigo:
            # JSON antigo so tinha o codigo: procura o nome na lista de
            # empresas que o painel ja leu do ERP.
            try:
                cfg = Config.load()
                for item in cfg.empresas or []:
                    info = Empresa.de_dict(item)
                    if info.codigo == codigo and info.nome:
                        nome_emp = info.nome
                        break
            except Exception:
                pass
        if not nome_emp and codigo:
            nome_emp = codigo

        numero = 1
        while True:
            nome = cls.nome_arquivo(base, inicio, fim, nome_emp, numero)
            destino = TRABALHOS_DIR / nome
            if not destino.exists() or destino.resolve() == path.resolve():
                break
            numero += 1
        if destino.resolve() == path.resolve():
            return None

        # Completa o que faltava no JSON antigo, sem mexer nos dias.
        if nome_emp and not dados.get("empresa_nome"):
            dados["empresa_nome"] = nome_emp
        try:
            destino.write_text(
                json.dumps(dados, indent=2, ensure_ascii=False), encoding="utf-8"
            )
        except Exception:
            return None
        # Guarda o original (nao apaga): fica claro de onde veio.
        try:
            antigo = path.with_suffix(".json.bak")
            if antigo.exists():
                antigo.unlink()
            path.rename(antigo)
        except Exception:
            pass
        return destino

    def definir_empresa(self, codigo: str, nome: str = "") -> None:
        """Troca a empresa do trabalho (ex.: comecou com todas, agora so uma).

        Grava o codigo e o nome no arquivo. Os dias ja baixados NAO sao
        apagados: o que foi baixado continua valendo e o restante passa a ser
        baixado com o filtro novo. Os manifestos antigos (sem empresa) ficam
        onde estao e nao atrapalham a conferencia dos dias novos.
        """
        codigo = str(codigo or "").strip()
        nome = str(nome or "").strip()
        anterior = str(self.data.get("empresa") or "")
        self.data["empresa"] = codigo
        self.data["empresa_nome"] = nome
        self.tocar()
        self.registrar_edicao(
            f"empresa {anterior or 'todas'} -> {codigo or 'todas'}"
            + (f" ({nome})" if nome else "")
        )
        self._salvar_json()

    def registrar_edicao(self, texto: str) -> None:
        """Guarda no proprio arquivo o historico de edicoes do trabalho."""
        try:
            hist = self.data.setdefault("edicoes", [])
            if not isinstance(hist, list):
                hist = []
                self.data["edicoes"] = hist
            hist.append({
                "em": datetime.now().isoformat(timespec="seconds"),
                "o_que": str(texto or "")[:300],
            })
            # Mantem so as 50 ultimas, para o arquivo nao crescer sem limite.
            if len(hist) > 50:
                del hist[:-50]
        except Exception:
            pass

    def tocar(self) -> None:
        """Marca o trabalho como alterado agora (ordena a lista por isto)."""
        self.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")

    def renomear_para_empresa(self, nome_empresa: str) -> Optional[Path]:
        """Renomeia o arquivo para refletir a empresa nova.

        Devolve o caminho novo, ou None quando nao foi preciso/o arquivo
        destino ja existia. O conteudo nao muda.
        """
        try:
            novo_nome = Trabalho.nome_arquivo(
                str(self.data.get("base") or ""),
                self.inicio(),
                self.fim(),
                nome_empresa,
            )
        except Exception:
            return None
        destino = self.json_path.parent / novo_nome
        if destino.resolve() == self.json_path.resolve():
            return None
        if destino.exists():
            # Ja existe um arquivo com esse nome: mantem o atual (o operador
            # decide o que fazer) e avisa.
            return None
        try:
            self.json_path.rename(destino)
        except Exception:
            return None
        self.json_path = destino
        self.xlsx_path = destino.with_suffix(".xlsx")
        self.definir_ultimo()
        return destino

    @classmethod
    def carregar(cls, path: Path) -> "Trabalho":
        path = Path(path)
        if path.suffix.lower() == ".xlsx":
            path = path.with_suffix(cls.EXTENSAO)
        # Retrocompatibilidade: trabalho antigo em .json passa a .work.
        if path.suffix.lower() == ".json" and path.exists():
            novo = cls.migrar_legado(path)
            if novo is not None:
                path = novo
        t = cls(path)
        if not t.data:
            xlsx = path.with_suffix(".xlsx")
            if xlsx.exists():
                t._ler_xlsx()
            if not t.data:
                raise FileNotFoundError(f"Trabalho nao encontrado/invalido: {path}")
        t.definir_ultimo()
        return t

    @classmethod
    def carregar_ultimo(cls) -> Optional["Trabalho"]:
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        ponteiro = TRABALHOS_DIR / "ultimo.txt"
        if ponteiro.exists():
            try:
                p = Path(ponteiro.read_text(encoding="utf-8").strip())
                if p.exists():
                    return cls.carregar(p)
            except Exception:
                pass
        arquivos = sorted(cls.arquivos(),
                          key=lambda p: p.stat().st_mtime, reverse=True)
        if arquivos:
            return cls.carregar(arquivos[0])
        return None

    @classmethod
    def ultimo_para_conferencia(cls) -> Optional["Trabalho"]:
        """Como carregar_ultimo(), mas sem gravar o ponteiro ultimo.txt."""
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        ponteiro = TRABALHOS_DIR / "ultimo.txt"
        if ponteiro.exists():
            try:
                p = Path(ponteiro.read_text(encoding="utf-8").strip())
                if p.exists():
                    t = cls(p)
                    if t.data:
                        return t
            except Exception:
                pass
        arquivos = sorted(
            cls.arquivos(), key=lambda p: p.stat().st_mtime, reverse=True,
        )
        for p in arquivos:
            t = cls(p)
            if t.data:
                return t
        return None

    def definir_ultimo(self) -> None:
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        try:
            (TRABALHOS_DIR / "ultimo.txt").write_text(
                str(self.json_path), encoding="utf-8"
            )
        except Exception:
            pass

    @classmethod
    def listar(cls) -> list["Trabalho"]:
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        out: list[Trabalho] = []
        # carregar() migra .json antigos para .work na primeira leitura.
        for p in cls.arquivos():
            try:
                t = cls.carregar(p)
                if t.data:
                    out.append(t)
            except Exception:
                pass
        out.sort(key=lambda t: t.data.get("atualizado_em", ""), reverse=True)
        return out

    def sem_registros(self, limite: int = 0) -> list[date]:
        """Somente os dias em SEM REGISTROS (para reconferir com --forcar)."""
        dias = []
        for iso, item in self.data.get("dias", {}).items():
            if item.get("status") == self.STATUS_SEM:
                try:
                    dias.append(date.fromisoformat(iso))
                except ValueError:
                    pass
        dias.sort()
        if limite > 0:
            dias = dias[:limite]
        return dias

    # ---- dados ---------------------------------------------------------
    def inicio(self) -> date:
        return date.fromisoformat(self.data["inicio"])

    def fim(self) -> date:
        return date.fromisoformat(self.data["fim"])

    def item(self, d: date) -> dict:
        return self.data.setdefault("dias", {}).setdefault(
            d.isoformat(),
            {"status": self.STATUS_PENDENTE, "registros": 0, "baixados": 0,
             "novos": 0, "duracao": 0, "mensagem": "",
             "atualizado_em": ""},
        )

    def registrar(self, d: date, r: "ResultadoDia") -> None:
        if r.status == "teste":
            return
        item = self.item(d)
        if r.status == "sem_registros":
            status = self.STATUS_SEM
        elif r.status == "ok":
            if r.marcados == 0:
                status = self.STATUS_SEM
            elif "ja registrado" in (r.mensagem or "").lower():
                status = self.STATUS_JA
            else:
                status = self.STATUS_OK
        elif r.status == "falha":
            status = self.STATUS_FALHA
        elif r.status == "abortado":
            status = self.STATUS_ABORTADO
        else:
            status = (r.status or "").upper()
        baixados = max(int(r.arquivos_novos or 0), int(r.arquivos_dia or 0))
        if status in (self.STATUS_OK, self.STATUS_JA):
            baixados = max(baixados, int(r.marcados or 0))
        item.update(
            status=status,
            registros=int(r.marcados or 0),
            baixados=baixados,
            novos=int(r.arquivos_novos or 0),
            documentos=int(r.documentos or 0),
            eventos=int(r.eventos or 0),
            duracao=int(r.duracao or 0),
            mensagem=r.mensagem or "",
            atualizado_em=datetime.now().isoformat(timespec="seconds"),
        )
        self.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        self._salvar_json()

    def pendentes(self, limite: int = 0) -> list[date]:
        dias = []
        for iso, item in self.data.get("dias", {}).items():
            if item.get("status") in (self.STATUS_PENDENTE, self.STATUS_FALHA, self.STATUS_ABORTADO):
                try:
                    dias.append(date.fromisoformat(iso))
                except ValueError:
                    pass
        dias.sort()
        if limite > 0:
            dias = dias[:limite]
        return dias

    def falhas(self, limite: int = 0) -> list[date]:
        """Somente os dias em FALHA (para a opcao de retentar)."""
        dias = []
        for iso, item in self.data.get("dias", {}).items():
            if item.get("status") == self.STATUS_FALHA:
                try:
                    dias.append(date.fromisoformat(iso))
                except ValueError:
                    pass
        dias.sort()
        if limite > 0:
            dias = dias[:limite]
        return dias

    def concluidos(self) -> list[date]:
        """Dias realmente resolvidos: OK, JA NA PLANILHA ou SEM REGISTROS.

        O modo insistente para quando este conjunto cobre o periodo inteiro.
        Dias em FALHA/ABORTADO/PENDENTE continuam faltando.
        """
        dias = []
        for iso, item in self.data.get("dias", {}).items():
            if item.get("status") in (
                self.STATUS_OK, self.STATUS_JA, self.STATUS_SEM,
            ):
                try:
                    dias.append(date.fromisoformat(iso))
                except ValueError:
                    pass
        dias.sort()
        return dias

    def terminou(self) -> bool:
        """True quando nao falta nenhum dia do periodo (nada em FALHA/PENDENTE).

        Diferente de `pendentes() == []`: aqui os dias do periodo que nem
        entraram no arquivo (fora da lista) tambem contam como faltando.
        """
        if not self.data.get("dias"):
            # Arquivo sem dias ainda: usa o periodo para decidir.
            try:
                return self.inicio() > self.fim()
            except Exception:
                return False
        total = sum(1 for _ in dias_periodo(self.inicio(), self.fim()))
        return len(self.concluidos()) >= total and not self.pendentes()

    def contagem(self) -> dict:
        c = {s: 0 for s in (self.STATUS_PENDENTE, self.STATUS_OK, self.STATUS_FALHA,
                            self.STATUS_ABORTADO, self.STATUS_SEM, self.STATUS_JA)}
        for item in self.data.get("dias", {}).values():
            s = item.get("status", self.STATUS_PENDENTE)
            c[s] = c.get(s, 0) + 1
        return c

    def resumo(self) -> str:
        c = self.contagem()
        total = sum(c.values())
        reg = sum(int(i.get("registros", 0)) for i in self.data.get("dias", {}).values())
        baix = sum(int(i.get("baixados", 0)) for i in self.data.get("dias", {}).values())
        pend = self.pendentes()
        return (
            f"Trabalho {fmt_date(self.inicio())} a {fmt_date(self.fim())}: "
            f"{total} dia(s) | OK {c.get(self.STATUS_OK, 0)} | "
            f"pendentes {c.get(self.STATUS_PENDENTE, 0)} | "
            f"falhas {c.get(self.STATUS_FALHA, 0)} | "
            f"abortados {c.get(self.STATUS_ABORTADO, 0)} | "
            f"sem registros {c.get(self.STATUS_SEM, 0)} | "
            f"registros {reg} | baixados {baix} | "
            f"proximo {fmt_date(pend[0]) if pend else '-'}"
        )

    # ---- persistencia --------------------------------------------------
    def _linhas_exportacao(self) -> list[str]:
        """Uma linha por mes, com os dias 1..31.

        OK/JA saem com o numero de registros; FALHA, ABORTADO e SEM REGISTROS
        saem com o texto do status (para a planilha mostrar o que aconteceu em
        vez de deixar a celula vazia). PENDENTE continua em branco.
        """
        meses: dict[tuple[int, int], dict[int, str]] = {}
        for iso, item in self.data.get("dias", {}).items():
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            key = (d.year, d.month)
            meses.setdefault(key, {})
            st = item.get("status")
            if st in (self.STATUS_OK, self.STATUS_JA):
                valor = str(int(item.get("registros", 0)))
            elif st == self.STATUS_FALHA:
                valor = "FALHA"
            elif st == self.STATUS_SEM:
                valor = "SEM REGISTROS"
            elif st == self.STATUS_ABORTADO:
                valor = "ABORTADO"
            else:
                valor = ""
            meses[key][d.day] = valor
        linhas = []
        for (ano, mes) in sorted(meses):
            valores = [meses[(ano, mes)].get(dia, "") for dia in range(1, 32)]
            linhas.append(f"{ano}-{mes:02d};" + ";".join(valores))
        return linhas

    def exportar_csv(self, path: Optional[Path] = None) -> Path:
        if path is None:
            path = self.json_path.with_name(self.json_path.stem + "_export.csv")
        path = Path(path)
        with open(path, "w", newline="", encoding="utf-8-sig") as f:
            f.write("Mes;" + ";".join(str(d) for d in range(1, 32)) + "\n")
            for linha in self._linhas_exportacao():
                f.write(linha + "\n")
        return path

    def _salvar_json(self) -> None:
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        # deixa a exportacao mensal sempre no final do arquivo
        exportacao = self._linhas_exportacao()
        dados = {k: v for k, v in self.data.items() if k != "exportacao_mensal"}
        dados["exportacao_mensal"] = exportacao
        self.data = dados
        tmp = self.json_path.with_suffix(".json.tmp")
        tmp.write_text(
            json.dumps(self.data, indent=2, ensure_ascii=False), encoding="utf-8"
        )
        os.replace(tmp, self.json_path)

    def _ler_xlsx(self) -> None:
        """Reconstroi o JSON a partir da aba Dias, se o JSON sumir."""
        try:
            wb = openpyxl.load_workbook(self.xlsx_path, data_only=True)
            ws = wb["Dias"] if "Dias" in wb.sheetnames else wb.active
            headers = [c.value for c in ws[1]]
            idx = {h: i for i, h in enumerate(headers) if h}
            data = {
                "versao": 1,
                "base": "",
                "inicio": "",
                "fim": "",
                "pasta_xml": "",
                "refazer": False,
                "criado_em": "",
                "atualizado_em": datetime.now().isoformat(timespec="seconds"),
                "dias": {},
            }
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or not row[idx.get("Data", 0)]:
                    continue
                v = row[idx["Data"]]
                if isinstance(v, datetime):
                    d = v.date()
                elif isinstance(v, date):
                    d = v
                else:
                    try:
                        d = datetime.strptime(str(v)[:10], "%Y-%m-%d").date()
                    except Exception:
                        continue
                item = {
                    "status": row[idx.get("Status", 2)] or self.STATUS_PENDENTE,
                    "registros": safe_int(row[idx.get("Registros no ERP", 3)]),
                    "baixados": safe_int(row[idx.get("XMLs baixados", 4)]),
                    "novos": safe_int(row[idx.get("XMLs novos", 5)]),
                    "planilha": row[idx.get("Planilha", 6)] or "",
                    "duracao": safe_int(row[idx.get("Duracao (s)", 8)]),
                    "mensagem": row[idx.get("Observacao", 10)] or "",
                    "atualizado_em": "",
                }
                data["dias"][d.isoformat()] = item
            if data["dias"]:
                chaves = sorted(data["dias"])
                data["inicio"] = chaves[0]
                data["fim"] = chaves[-1]
                self.data = data
                self._salvar_json()
        except Exception:
            pass

    # ---- Excel ---------------------------------------------------------
    def gerar_xlsx(self) -> None:
        TRABALHOS_DIR.mkdir(parents=True, exist_ok=True)
        try:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.title = "Dias"
            headers = [
                "Data", "Dia", "Status", "Registros no ERP", "XMLs baixados",
                "XMLs novos", "Diferenca", "Planilha", "Duracao (s)",
                "Atualizado em", "Observacao",
            ]
            ws.append(headers)
            hdr_fill = PatternFill("solid", fgColor="1F4E78")
            hdr_font = Font(bold=True, color="FFFFFF")
            thin = Side(style="thin", color="D9D9D9")
            border = Border(left=thin, right=thin, top=thin, bottom=thin)
            for cell in ws[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
                cell.alignment = Alignment(horizontal="center", vertical="center")
                cell.border = border

            fills = {
                self.STATUS_OK: ("C6EFCE", "006100"),
                self.STATUS_FALHA: ("FFC7CE", "9C0006"),
                self.STATUS_PENDENTE: ("FFEB9C", "9C6500"),
                self.STATUS_SEM: ("D9D9D9", "404040"),
                self.STATUS_JA: ("DDEBF7", "1F4E78"),
            }
            dias = sorted(self.data.get("dias", {}).items())
            for iso, item in dias:
                d = date.fromisoformat(iso)
                reg = int(item.get("registros", 0))
                baix = int(item.get("baixados", 0))
                ws.append([
                    d,
                    ["seg", "ter", "qua", "qui", "sex", "sab", "dom"][d.weekday()],
                    item.get("status", self.STATUS_PENDENTE),
                    reg,
                    baix,
                    int(item.get("novos", 0)),
                    baix - reg,
                    item.get("planilha", ""),
                    int(item.get("duracao", 0)),
                    item.get("atualizado_em", ""),
                    item.get("mensagem", ""),
                ])
                row = ws.max_row
                ws.cell(row=row, column=1).number_format = "DD/MM/YYYY"
                st = item.get("status", self.STATUS_PENDENTE)
                if st in fills:
                    bg, fg = fills[st]
                    fill = PatternFill("solid", fgColor=bg)
                    for col in range(1, len(headers) + 1):
                        c = ws.cell(row=row, column=col)
                        c.fill = fill
                        if col == 3:
                            c.font = Font(bold=True, color=fg)
                        c.border = border

            widths = [12, 6, 16, 17, 15, 12, 11, 12, 11, 20, 60]
            for i, w in enumerate(widths, 1):
                ws.column_dimensions[chr(64 + i)].width = w
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = f"A1:K{ws.max_row}"
            ws.sheet_view.showGridLines = False

            ws2 = wb.create_sheet("Resumo")
            c = self.contagem()
            reg = sum(int(i.get("registros", 0)) for i in self.data.get("dias", {}).values())
            baix = sum(int(i.get("baixados", 0)) for i in self.data.get("dias", {}).values())
            linhas = [
                ("Periodo", f"{fmt_date(self.inicio())} a {fmt_date(self.fim())}"),
                ("Base", self.data.get("base", "")),
                ("Pasta dos XMLs", self.data.get("pasta_xml", "")),
                ("Total de dias", sum(c.values())),
                ("OK", c.get(self.STATUS_OK, 0)),
                ("Pendentes", c.get(self.STATUS_PENDENTE, 0)),
                ("Falhas", c.get(self.STATUS_FALHA, 0)),
                ("Sem registros", c.get(self.STATUS_SEM, 0)),
                ("Total de registros no ERP", reg),
                ("Total de XMLs baixados", baix),
                ("Diferenca", baix - reg),
                ("Criado em", self.data.get("criado_em", "")),
                ("Atualizado em", self.data.get("atualizado_em", "")),
                ("Refazer dias ja existentes", "Sim" if self.data.get("refazer") else "Nao"),
            ]
            ws2.append(["Item", "Valor"])
            for cell in ws2[1]:
                cell.fill = hdr_fill
                cell.font = hdr_font
            for k, v in linhas:
                ws2.append([k, v])
            ws2.column_dimensions["A"].width = 30
            ws2.column_dimensions["B"].width = 60
            for row in ws2.iter_rows(min_row=1):
                for cell in row:
                    cell.border = border
            ws2.sheet_view.showGridLines = False

            wb.save(self.xlsx_path)
        except PermissionError:
            print(
                f"AVISO: nao consegui atualizar {self.xlsx_path.name} (arquivo aberto). "
                "O JSON esta salvo; feche o XLSX que ele sera regerado no proximo dia."
            )
        except Exception as exc:
            print(f"AVISO: falha ao gerar o XLSX do trabalho: {exc}")

    # ---- planilha ------------------------------------------------------
    def atualizar_planilha(self, plan: "Planilha", log: "Log") -> int:
        feitos = 0
        for iso, item in sorted(self.data.get("dias", {}).items()):
            d = date.fromisoformat(iso)
            st = item.get("status")
            if st == self.STATUS_SEM:
                item["planilha"] = "branco"
                continue
            if st != self.STATUS_OK:
                continue
            reg = int(item.get("registros", 0))
            if reg <= 0:
                continue
            atual = str(item.get("planilha", ""))
            if atual and not atual.startswith("PENDENTE") and atual != "desativada":
                continue
            if plan.has_value(d):
                item["planilha"] = plan.cell(d).coordinate
                continue
            try:
                coord = plan.set(d, reg)
            except PermissionError as exc:
                raise PermissionError(
                    f"Nao consegui gravar a planilha (ela deve estar aberta). {exc}"
                )
            item["planilha"] = coord
            feitos += 1
            log.info(f"Planilha atualizada: {fmt_date(d)} -> {coord} = {reg}")
        self.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        self._salvar_json()
        self.gerar_xlsx()
        return feitos


# ---------------------------------------------------------------------------
# Planilha
# ---------------------------------------------------------------------------

class Planilha:
    """Le/grava a quantidade de registros na celula ano/mes/dia."""

    def __init__(self, path: Path):
        self.path = Path(path)
        if not self.path.exists():
            raise FileNotFoundError(f"Planilha nao encontrada: {self.path}")
        self.wb = openpyxl.load_workbook(self.path)
        self.ws = self.wb.active
        self._anos = self._scan_anos()

    def _scan_anos(self) -> dict[int, int]:
        anos: dict[int, int] = {}
        for row in range(1, self.ws.max_row + 1):
            v = self.ws.cell(row=row, column=1).value
            if isinstance(v, (int, float)) and 2000 <= int(v) <= 2100:
                anos[int(v)] = row
        return anos

    def ano_row(self, ano: int) -> int:
        if ano not in self._anos:
            self._criar_bloco_ano(ano)
        return self._anos[ano]

    def cell(self, d: date):
        row = self.ano_row(d.year) + d.month
        col = 1 + d.day
        return self.ws.cell(row=row, column=col)

    def get(self, d: date):
        if d.year not in self._anos:
            return None
        return self.cell(d).value

    def has_value(self, d: date) -> bool:
        v = self.get(d)
        return v is not None and str(v).strip() != ""

    def verificar_gravavel(self) -> None:
        """Falha cedo se a planilha estiver aberta no Excel/WPS."""
        try:
            with open(self.path, "r+b"):
                pass
        except PermissionError:
            raise PermissionError(
                "A planilha esta aberta em outro programa (Excel/WPS). "
                f"Feche o arquivo e tente de novo:\n{self.path}"
            )

    def backup(self) -> Path:
        BACKUP_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        dest = BACKUP_DIR / f"{self.path.stem}_{stamp}{self.path.suffix}"
        shutil.copy2(self.path, dest)
        backups = sorted(BACKUP_DIR.glob(f"{self.path.stem}_*{self.path.suffix}"))
        for old in backups[:-30]:
            try:
                old.unlink()
            except OSError:
                pass
        return dest

    def set(self, d: date, valor: int, criar_backup: bool = True) -> str:
        if criar_backup:
            self.backup()
        c = self.cell(d)
        c.value = valor
        coord = c.coordinate
        self.wb.calculation.fullCalcOnLoad = True
        self._salvar_com_retry()
        # recarrega para manter o objeto consistente
        self.wb = openpyxl.load_workbook(self.path)
        self.ws = self.wb.active
        self._anos = self._scan_anos()
        return coord

    def _salvar_com_retry(self, tentativas: int = 30) -> None:
        for i in range(tentativas):
            try:
                self.wb.save(self.path)
                return
            except PermissionError:
                if i == 0:
                    print(f"\nAVISO: a planilha esta aberta ({self.path}). Feche-a no Excel.")
                time.sleep(1)
        raise PermissionError(
            f"Nao consegui gravar a planilha. Feche o arquivo no Excel e tente de novo:\n{self.path}"
        )

    def _criar_bloco_ano(self, ano: int) -> None:
        """Cria um bloco de ano novo copiando o formato do ultimo bloco."""
        if not self._anos:
            raise RuntimeError("A planilha nao tem nenhum bloco de ano (A1, A15, ...).")
        ultimo = max(self._anos.values())
        novo = ultimo + 14
        # copia estilo da linha do ano e das 12 linhas de meses
        for offset in range(0, 13):
            src_row = ultimo + offset
            dst_row = novo + offset
            for col in range(1, 34):
                src = self.ws.cell(row=src_row, column=col)
                dst = self.ws.cell(row=dst_row, column=col)
                if src.has_style:
                    dst._style = src._style
        self.ws.cell(row=novo, column=1).value = ano
        for dia in range(1, 32):
            self.ws.cell(row=novo, column=1 + dia).value = dia
        self.ws.cell(row=novo, column=33).value = f"=SUM(B{novo}:AF{novo})"
        for mes in range(1, 13):
            row = novo + mes
            self.ws.cell(row=row, column=1).value = MESES_ABREV[mes]
            self.ws.cell(row=row, column=33).value = f"=SUM(B{row}:AF{row})"
        self._anos[ano] = novo
        self.backup()
        self.wb.calculation.fullCalcOnLoad = True
        self._salvar_com_retry()
        print(f"Bloco do ano {ano} criado na linha {novo}.")


# ---------------------------------------------------------------------------
# ERP (UI Automation)
# ---------------------------------------------------------------------------

class ErroERP(RuntimeError):
    pass


class ErroSessaoERP(ErroERP):
    """Sessao do ERP expirou (Session could not be found).

    Herda de ErroERP para o tratamento existente continuar valendo, mas
    permite identificar o caso e orientar o operador.
    """


class SessaoExpirada(RuntimeError):
    """A rodada precisa parar: o ERP perdeu a conexao/sessao com o servidor."""


# Quantas vezes rolar a lista de empresas antes de desistir. A lista do ERP tem
# umas 7 linhas visiveis e pode ter dezenas de empresas; 40 rolagens cobrem com
# folga (o laco tambem para quando o conteudo para de mudar).
_MAX_ROLAGENS_LISTA = 40


@dataclass
class JanelaERP:
    hwnd: int
    pid: int
    titulo: str


class ERP:
    def __init__(self, cfg: Config, log: Log):
        self.cfg = cfg
        self.log = log
        self.hwnd: Optional[int] = None
        self.pid: Optional[int] = None
        self.titulo: str = ""
        self.contexto: str = ""
        self.aviso_sem_documentos: bool = False
        self.erro_conexao: bool = False
        self.erro_sessao: bool = False
        # Marca que a rodada parou por sessao/conexao morta (exige login
        # manual). O modo insistente usa isto para nao insistir em vao.
        self.sessao_expirada: bool = False
        self.ultimo_erro_dialogo: str = ""
        self.conexao_tentativas: int = 0
        self.exe_path: Optional[Path] = None
        self.log_path: Optional[Path] = None
        self._log_offset: int = 0
        self._erros_catalogados: set[str] = set()
        # Cache curto das telas abertas: `listar_forms()` varre a arvore do ERP
        # (caro) e era chamado varias vezes por ciclo de espera.
        self._cache_forms: Optional[list] = None
        self._cache_forms_em: float = 0.0
        # AutomationId do combo Empresa que funcionou nesta sessao. Cada
        # candidato errado custa o timeout inteiro, entao guardar o certo
        # economiza ~4 s depois de abrir a tela.
        self._ids_campo_empresa: list[str] = []
        # Posicao de cada empresa na lista do combo (indice, rolagens). Evita
        # refazer o OCR da lista a cada dia/aba so para achar a mesma linha.
        self._posicao_empresas: dict[str, tuple[int, int]] = {}
        auto.SetGlobalSearchTimeout(5)
        self._config_api()

    # ---- catalogo de dialogos ------------------------------------------
    def _catalogo_dialogo(
        self, titulo: str, texto: str, acao: str, imagem: str = ""
    ) -> None:
        try:
            LOG_DIR.mkdir(parents=True, exist_ok=True)
            path = LOG_DIR / "dialogos_erp.csv"
            novo = not path.exists()
            with open(path, "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                if novo:
                    w.writerow(["data_hora", "contexto", "titulo", "texto", "acao"])
                if imagem:
                    acao = f"{acao} | img={imagem}"
                w.writerow([
                    datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                    self.contexto,
                    titulo,
                    texto,
                    acao,
                ])
        except Exception:
            pass

    # ---- Win32 helpers -------------------------------------------------
    @staticmethod
    def _config_api() -> None:
        u = ctypes.windll.user32
        u.GetForegroundWindow.restype = wt.HWND
        u.GetWindowThreadProcessId.argtypes = [wt.HWND, ctypes.POINTER(wt.DWORD)]
        u.GetWindowThreadProcessId.restype = wt.DWORD
        u.SendMessageW.argtypes = [wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM]
        u.SendMessageW.restype = wt.LPARAM
        u.SendMessageTimeoutW.argtypes = [
            wt.HWND, wt.UINT, wt.WPARAM, wt.LPARAM,
            wt.UINT, wt.UINT, ctypes.POINTER(ctypes.c_size_t),
        ]
        u.SendMessageTimeoutW.restype = wt.LPARAM
        u.SetForegroundWindow.argtypes = [wt.HWND]
        u.SetForegroundWindow.restype = wt.BOOL
        u.ShowWindow.argtypes = [wt.HWND, ctypes.c_int]
        u.ShowWindow.restype = wt.BOOL
        u.BringWindowToTop.argtypes = [wt.HWND]
        u.BringWindowToTop.restype = wt.BOOL
        u.SetActiveWindow.argtypes = [wt.HWND]
        u.SetActiveWindow.restype = wt.HWND
        u.IsWindowVisible.argtypes = [wt.HWND]
        u.IsWindowVisible.restype = wt.BOOL
        u.IsHungAppWindow.argtypes = [ctypes.c_void_p]
        u.IsHungAppWindow.restype = ctypes.c_bool
        u.SetWindowPos.argtypes = [wt.HWND, wt.HWND, ctypes.c_int, ctypes.c_int,
                                   ctypes.c_int, ctypes.c_int, ctypes.c_uint]
        u.SetWindowPos.restype = wt.BOOL
        u.AttachThreadInput.argtypes = [wt.DWORD, wt.DWORD, wt.BOOL]
        u.AttachThreadInput.restype = wt.BOOL
        u.EnumWindows.argtypes = [ctypes.c_void_p, wt.LPARAM]
        u.EnumWindows.restype = wt.BOOL
        u.GetWindowTextLengthW.argtypes = [wt.HWND]
        u.GetWindowTextLengthW.restype = ctypes.c_int
        u.GetWindowTextW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
        u.GetWindowTextW.restype = ctypes.c_int
        u.GetClassNameW.argtypes = [wt.HWND, wt.LPWSTR, ctypes.c_int]
        u.GetClassNameW.restype = ctypes.c_int

    @staticmethod
    def _fg() -> int:
        return int(ctypes.windll.user32.GetForegroundWindow() or 0)

    @staticmethod
    def enum_windows() -> list[tuple[int, int, str, str]]:
        """(hwnd, pid, classe, titulo) das janelas visiveis."""
        u = ctypes.windll.user32
        out: list[tuple[int, int, str, str]] = []
        Proc = ctypes.WINFUNCTYPE(wt.BOOL, wt.HWND, wt.LPARAM)

        def cb(hwnd, _):
            if not u.IsWindowVisible(hwnd):
                return True
            n = u.GetWindowTextLengthW(hwnd)
            buf = ctypes.create_unicode_buffer(n + 1)
            u.GetWindowTextW(hwnd, buf, n + 1)
            cls = ctypes.create_unicode_buffer(256)
            u.GetClassNameW(hwnd, cls, 256)
            pid = wt.DWORD()
            u.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
            out.append((int(hwnd), pid.value, cls.value, buf.value))
            return True

        u.EnumWindows(Proc(cb), 0)
        return out

    @classmethod
    def listar_janelas(cls, base: str = "") -> list[JanelaERP]:
        res = []
        for hwnd, pid, cls, titulo in cls.enum_windows():
            if "adaptive business" in norm_text(titulo):
                if base and norm_text(base) not in norm_text(titulo):
                    continue
                res.append(JanelaERP(hwnd, pid, titulo))
        return res

    def localizar(self) -> JanelaERP:
        candidatos = self.listar_janelas(self.cfg.base)
        if not candidatos:
            todas = self.listar_janelas("")
            if len(todas) == 1:
                self.log.warn(
                    f"Nao achei a base '{self.cfg.base}' no titulo; usando a unica janela: {todas[0].titulo}"
                )
                candidatos = todas
            else:
                linhas = "\n".join(f"  - {j.titulo}" for j in todas) or "  (nenhuma)"
                raise ErroERP(
                    "Nao encontrei a janela do ERP para a base "
                    f"'{self.cfg.base}'.\nJanelas abertas:\n{linhas}\n"
                    "Abra o BackOffice da base correta ou ajuste 'base' no config.json."
                )
        if len(candidatos) > 1:
            linhas = "\n".join(f"  - {j.titulo} (PID {j.pid})" for j in candidatos)
            raise ErroERP(
                "Ha mais de uma janela do ERP para essa base:\n"
                f"{linhas}\nFeche as extras ou ajuste 'base' no config.json."
            )
        j = candidatos[0]
        self.hwnd, self.pid, self.titulo = j.hwnd, j.pid, j.titulo
        self.exe_path = self._descobrir_exe()
        if self.exe_path is not None:
            self.log_path = self.exe_path.parent / "log" / "log_BackOffice.txt"
            if self.log_path.exists():
                self.log.info(f"Log do ERP: {self.log_path}")
        self.log.info(f"ERP encontrado: {j.titulo} (PID {j.pid})")
        return j

    def _descobrir_exe(self) -> Optional[Path]:
        try:
            PROCESS_QUERY_LIMITED_INFORMATION = 0x1000
            k = ctypes.windll.kernel32
            h = k.OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, False, self.pid)
            if not h:
                return None
            buf = ctypes.create_unicode_buffer(1024)
            size = wt.DWORD(1024)
            ok = k.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(size))
            k.CloseHandle(h)
            if ok:
                return Path(buf.value)
        except Exception:
            pass
        return None

    def log_offset(self) -> int:
        try:
            if self.log_path and self.log_path.exists():
                return self.log_path.stat().st_size
        except Exception:
            pass
        return 0

    def ler_log_novo(self, offset: int = 0) -> list[str]:
        if not self.log_path or not self.log_path.exists():
            return []
        try:
            size = self.log_path.stat().st_size
            if offset > size:
                offset = 0
            with open(self.log_path, "rb") as f:
                f.seek(offset)
                raw = f.read()
            if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
                texto = raw.decode("utf-16", errors="replace")
            else:
                texto = raw.decode("utf-8", errors="replace")
            linhas = texto.splitlines()
            self.catalogar_erros_log(linhas)
            return linhas
        except Exception as exc:
            self.log.warn(f"Nao consegui ler o log do ERP: {exc}")
            return []

    def erro_conexao_log(self, linhas: list[str]) -> str:
        """Erro de conexao/sessao registrado pelo ERP durante a pesquisa."""
        for line in reversed(linhas):
            nl = norm_text(line)
            if erro_sessao_texto(nl):
                return msg_do_log_erp(line, "Sessao do ERP expirou")
            if ("formlotenfe" in nl or "formlote" in nl) and (
                "conectar" in nl or "servidor" in nl
            ) and (("|error|" in nl) or ("|fatal|" in nl)):
                return msg_do_log_erp(line, "Nao foi possivel conectar ao Servidor.")
        return ""

    def erro_conexao_salvamento(self, linhas: list[str]) -> str:
        """Erro de conexao/sessao registrado pelo proprio save."""
        for line in reversed(linhas):
            nl = norm_text(line)
            if erro_sessao_texto(nl):
                return msg_do_log_erp(line, "Sessao do ERP expirou")
            if (
                "|error|" in nl
                and ("salvardanfexml" in nl or "formlotenfe" in nl)
                and any(
                    x in nl
                    for x in ("conectar", "servidor", "timeout", "socket", "rede")
                )
            ):
                return msg_do_log_erp(line, "Erro de conexao durante o salvamento.")
        return ""

    def catalogar_erros_log(self, linhas: list[str]) -> int:
        """Registra erros do log do ERP em logs/erros_erp.csv.

        Serve para catalogar mensagens ainda desconhecidas: o pacote de
        diagnostico inclui esse CSV. Deduplica por execucao.
        """
        novos = 0
        try:
            LOG_DIR.mkdir(parents=True, exist_ok=True)
            path = LOG_DIR / "erros_erp.csv"
            novo = not path.exists()
            with open(path, "a", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f, delimiter=";")
                if novo:
                    w.writerow([
                        "data_hora", "contexto", "nivel", "origem",
                        "linha_origem", "mensagem",
                    ])
                for linha in linhas:
                    if "|Error|" not in linha and "|Fatal|" not in linha:
                        continue
                    chave = linha.strip()
                    if not chave or chave in self._erros_catalogados:
                        continue
                    self._erros_catalogados.add(chave)
                    partes = linha.split("|")
                    if len(partes) >= 7:
                        data_hora, _, nivel, _, origem, linha_orig, msg = (
                            partes[0], partes[1], partes[2], partes[3],
                            partes[4], partes[5], "|".join(partes[6:]),
                        )
                    else:
                        data_hora, nivel, origem, linha_orig = "", "", "", ""
                        msg = linha
                    w.writerow([
                        data_hora.strip(),
                        self.contexto,
                        nivel.strip(),
                        origem.strip(),
                        linha_orig.strip(),
                        msg.strip(),
                    ])
                    novos += 1
        except Exception:
            pass
        return novos

    @classmethod
    def trazer_para_frente(cls, hwnd: int) -> bool:
        u = ctypes.windll.user32
        u.ShowWindow(hwnd, SW_RESTORE)
        time.sleep(0.25)
        if cls._fg() == hwnd:
            return True
        fg = cls._fg()
        ft = u.GetWindowThreadProcessId(fg, None)
        tt = u.GetWindowThreadProcessId(hwnd, None)
        ct = ctypes.windll.kernel32.GetCurrentThreadId()
        u.AttachThreadInput(ct, ft, True)
        u.AttachThreadInput(ct, tt, True)
        u.BringWindowToTop(hwnd)
        u.SetForegroundWindow(hwnd)
        u.SetActiveWindow(hwnd)
        u.AttachThreadInput(ct, ft, False)
        u.AttachThreadInput(ct, tt, False)
        time.sleep(0.7)
        if cls._fg() == hwnd:
            return True
        # truque do ALT
        VK_MENU = 0x12
        u.keybd_event(VK_MENU, 0, 0, 0)
        u.SetForegroundWindow(hwnd)
        u.keybd_event(VK_MENU, 0, 2, 0)
        time.sleep(0.5)
        if cls._fg() == hwnd:
            return True
        # topmost temporario
        HWND_TOPMOST, HWND_NOTOPMOST = -1, -2
        flags = 0x2 | 0x1 | 0x40
        u.SetWindowPos(hwnd, HWND_TOPMOST, 0, 0, 0, 0, flags)
        u.SetForegroundWindow(hwnd)
        time.sleep(0.2)
        u.SetWindowPos(hwnd, HWND_NOTOPMOST, 0, 0, 0, 0, flags)
        time.sleep(0.5)
        return cls._fg() == hwnd

    def foco(self) -> bool:
        if not self.hwnd:
            raise ErroERP("Janela do ERP nao localizada.")
        return self.trazer_para_frente(self.hwnd)

    def exigir_foco(self) -> None:
        if self._fg() != self.hwnd:
            if not self.foco():
                raise ErroERP(
                    "O ERP perdeu o primeiro plano. Nao mexa no mouse/teclado durante a automacao."
                )
        # confere se o controle ativo pertence ao ERP
        try:
            ativo = auto.GetForegroundControl()
            if ativo and ativo.ProcessId not in (0, self.pid):
                raise ErroERP(
                    "A janela em primeiro plano nao e o ERP. Nao mexa no mouse/teclado."
                )
        except ErroERP:
            raise
        except Exception:
            pass

    @staticmethod
    def digitar_texto(texto: str) -> None:
        """Digita texto; usa a area de transferencia se houver caracteres especiais."""
        especiais = set("+^%~(){}[]")
        if any(ch in especiais for ch in texto):
            antigo = ""
            try:
                antigo = auto.GetClipboardText() or ""
            except Exception:
                pass
            auto.SetClipboardText(texto)
            time.sleep(0.15)
            auto.SendKeys("{Ctrl}v")
            time.sleep(0.4)
            try:
                auto.SetClipboardText(antigo)
            except Exception:
                pass
        else:
            auto.SendKeys(texto)

    # ---- controles -----------------------------------------------------
    def _win(self):
        return auto.ControlFromHandle(self.hwnd)

    def _form_por_handle(self, hwnd_native: int):
        return auto.ControlFromHandle(hwnd_native)

    def mdi_control(self):
        for ch in self._win().GetChildren():
            if ch.ClassName and "MDICLIENT" in ch.ClassName:
                return ch
        return None

    def _mdi_hwnd(self) -> int:
        """hwnd do MDICLIENT do ERP (0 se nao houver).

        Acha por `EnumChildWindows` + classe, que custa microssegundos; o
        caminho antigo (`_win().GetChildren()`) e uma chamada COM de ~20 ms.
        """
        if not self.hwnd:
            return 0
        achado = {"h": 0}

        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def _cb(hwnd, _lparam):
            try:
                cls = ctypes.create_unicode_buffer(64)
                ctypes.windll.user32.GetClassNameW(
                    ctypes.c_void_p(hwnd), cls, 64
                )
                if "MDICLIENT" in cls.value:
                    achado["h"] = int(hwnd)
                    return False  # interrompe
            except Exception:
                pass
            return True

        try:
            ctypes.windll.user32.EnumChildWindows(
                ctypes.c_void_p(self.hwnd), _cb, 0
            )
        except Exception:
            return 0
        return achado["h"]

    def _filhos_mdi(self) -> list[int]:
        """hwnds das janelas abertas dentro do MDICLIENT (ordem do z-order)."""
        mdi = self._mdi_hwnd()
        if not mdi:
            return []
        u = ctypes.windll.user32
        u.GetParent.restype = ctypes.c_void_p
        u.GetParent.argtypes = [ctypes.c_void_p]
        out: list[int] = []

        @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
        def _cb(hwnd, _lparam):
            try:
                if u.GetParent(ctypes.c_void_p(hwnd)) == mdi:
                    out.append(int(hwnd))
            except Exception:
                pass
            return True

        try:
            u.EnumChildWindows(ctypes.c_void_p(mdi), _cb, 0)
        except Exception:
            return []
        return out

    def _forms_por_win32(self) -> list:
        """Telas do Processamento abertas, achadas pela arvore Win32.

        Cada aba do Processamento e uma janela Win32 independente dentro do
        MDICLIENT, entao da para chegar nelas por `EnumChildWindows` (custo
        ~0,05 ms) e so confirmar o AutomationId via UI Automation no punhado
        de janelas encontradas. Antes isso era feito varrendo a arvore inteira
        do ERP por `GetChildren()`: ~480 ms **por consulta**.

        Devolve objetos de controle (sempre com `.NativeWindowHandle`) ou
        `None` se o metodo rapido nao se aplica — nesse caso quem chamou deve
        usar a varredura tradicional.
        """
        if not self.hwnd:
            return None
        if self._mdi_hwnd() == 0:
            return []
        forms = []
        for hwnd in self._filhos_mdi():
            try:
                ctrl = auto.ControlFromHandle(hwnd)
            except Exception:
                continue
            if ctrl is None:
                continue
            try:
                if ctrl.AutomationId == AUTOMATION_FORM_LOTE:
                    forms.append(ctrl)
            except Exception:
                continue
        forms.sort(key=lambda f: int(f.NativeWindowHandle))
        return forms

    def listar_forms(self):
        """Telas do Processamento abertas (FormLoteNFe).

        Caminho rapido: `_forms_por_win32()` (~1 ms). So cai na varredura da
        arvore de UI Automation (~480 ms) se o MDICLIENT nao for encontrado.
        """
        if not self.hwnd or not auto.ControlFromHandle(self.hwnd):
            self.localizar()
        forms = self._forms_por_win32()
        if forms is not None:
            forms = [f for f in forms if f is not None]
            self._cache_forms = forms
            self._cache_forms_em = time.time()
            return list(forms)
        forms = sorted(
            self._descendentes(self._win(), AUTOMATION_FORM_LOTE, 9),
            key=lambda f: int(f.NativeWindowHandle),
        )
        self._cache_forms = forms
        self._cache_forms_em = time.time()
        return forms

    def ativar_form(self, form) -> None:
        self.tratar_dialogos()
        alvo = int(form.NativeWindowHandle)
        mdi_hwnd = self._mdi_hwnd()
        if mdi_hwnd:
            for tentativa in range(3):
                res = ctypes.c_size_t(0)
                ok = ctypes.windll.user32.SendMessageTimeoutW(
                    ctypes.c_void_p(mdi_hwnd), WM_MDIACTIVATE,
                    alvo, 0, 0x0002, 3000,
                    ctypes.byref(res),
                )
                if not ok:
                    self.log.warn("WM_MDIACTIVATE nao respondeu; tentando foco direto.")
                # Antes dormia 0,35 s fixo; agora confere a cada 30 ms e sai
                # assim que a aba certa ficou ativa.
                self._esperar_ate(
                    lambda: self._aba_ativa(alvo),
                    limite=0.6, inicial=0.03, maximo=0.12,
                )
                if self._aba_ativa(alvo) and self._aba_ativa_estavel(alvo):
                    break
            else:
                # Uma aba errada ficou ativa. Digitar/clicar agora cairia nela e
                # gravaria o dia no staging errado; melhor falhar o dia.
                raise ErroERP(
                    "Nao consegui ativar a aba "
                    f"{alvo} do Processamento; outra aba ficou ativa."
                )
        try:
            form.SetFocus()
        except Exception:
            pass
        self.limpar_dialogos_programa()
        self.exigir_foco()

    def _aba_ativa(self, alvo: int) -> bool:
        """True se a aba `alvo` ja esta ativa no MDI (ou se nao da para saber)."""
        mdi_hwnd = self._mdi_hwnd()
        if not mdi_hwnd:
            return True
        try:
            ativo = int(
                ctypes.windll.user32.SendMessageW(
                    ctypes.c_void_p(mdi_hwnd), WM_MDIGETACTIVE, 0, 0
                )
            )
        except Exception:
            return True
        return ativo == int(alvo)

    def _aba_ativa_estavel(self, alvo: int, janela: float = 0.2) -> bool:
        """Confirma que a ativacao "colou": a aba continua ativa apos `janela`.

        Uma tela recem-aberta pode roubar a ativacao logo depois do
        WM_MDIACTIVATE; sem esta conferencia o dia seguinte poderia digitar na
        aba errada.
        """
        fim = time.time() + janela
        while time.time() < fim:
            time.sleep(0.05)
            if not self._aba_ativa(alvo):
                return False
        return True

    def garantir_aba_ativa(self, form, limite: float = 3.0) -> bool:
        """Garante que `form` e a aba ativa do MDI antes de digitar nela.

        Logo depois de abrir uma tela, o `WM_MDIGETACTIVE` pode continuar
        apontando para a janela ANTERIOR por alguns decimos de segundo. Quem
        for digitar (datas, pesquisar) precisa da aba certa ativa, senao os
        dados vao para a tela errada — que e o bug do ERP com duas janelas.
        """
        alvo = int(form.NativeWindowHandle)
        if self._aba_ativa(alvo):
            return True
        fim = time.time() + limite
        while time.time() < fim:
            try:
                self.ativar_form(form)
            except ErroERP as exc:
                self.log.warn(f"Nao consegui ativar a aba {alvo}: {exc}")
            if self._esperar_ate(
                lambda: self._aba_ativa(alvo), limite=0.6, inicial=0.05
            ):
                return True
        return False

    def estado_salvamento(self, form) -> tuple[str, bool]:
        b = form.ButtonControl(AutomationId="btnSalvarXml")
        return (b.Name or "").strip(), bool(b.IsEnabled)

    def indicadores_processamento(self, form) -> dict:
        """Le os sinais que o proprio ERP mostra durante o download.

        - btnSalvarXml: vira "Salvando N..." enquanto grava e volta para
          "Salvar DFe/Xml" (habilitado) quando termina.
        - btnAbortar ("Abortar Processamento"): fica habilitado enquanto o
          ERP esta processando. Se ele esta ativo, o ERP nao esta travado.
        """
        dados = {
            "nome": "",
            "habilitado": False,
            "abortar": False,
            "numero": None,
        }
        try:
            dados["nome"], dados["habilitado"] = self.estado_salvamento(form)
        except Exception:
            pass
        m = re.search(r"(\d[\d.]*)", str(dados["nome"]))
        if m:
            dados["numero"] = safe_int(m.group(1))
        try:
            ab = form.ButtonControl(AutomationId="btnAbortar")
            dados["abortar"] = bool(ab.Exists(0.2) and ab.IsEnabled)
        except Exception:
            pass
        return dados

    def form_ativo(self, estrito: bool = False):
        """Tela do Processamento que esta em primeiro plano no MDI.

        Usa o caminho Win32 (`listar_forms` via `EnumChildWindows`) e
        `WM_MDIGETACTIVE` para saber qual esta ativa: antes isso custava
        ~500 ms por chamada (varredura da arvore de UI Automation) e era o
        principal motivo da demora ao apertar Ctrl+L.

        `estrito=True` devolve None quando o MDI nao diz qual aba esta ativa
        (em vez de chutar a primeira). Quem vai DIGITAR no ERP deve usar o
        modo estrito: chutar a aba errada gravaria o dia no lugar errado.
        """
        mdi_hwnd = self._mdi_hwnd()
        if not mdi_hwnd:
            return None
        ativo = int(
            ctypes.windll.user32.SendMessageW(
                ctypes.c_void_p(mdi_hwnd), WM_MDIGETACTIVE, 0, 0
            )
        )
        forms = self.listar_forms()
        for f in forms:
            if int(f.NativeWindowHandle) == ativo:
                return f
        if estrito:
            return None
        return forms[0] if forms else None

    def _descendentes(self, ctrl, automation_id: str, max_depth: int = 6):
        out = []

        def walk(c, depth):
            if depth > max_depth:
                return
            for ch in c.GetChildren():
                try:
                    if ch.AutomationId == automation_id:
                        out.append(ch)
                    walk(ch, depth + 1)
                except Exception:
                    pass

        walk(ctrl, 0)
        return out

    def _aguardar_form(self, timeout: float = 15.0):
        """Espera a tela do Processamento aparecer.

        Agora `form_ativo()` custa ~1 ms (Win32/`EnumChildWindows`), entao da
        para consultar em intervalos curtos e sair no instante em que a tela
        existe.
        """
        fim = time.time() + timeout
        intervalo = 0.05
        while time.time() < fim:
            checar_aborto()
            f = self.form_ativo()
            if f is not None:
                return f
            time.sleep(intervalo)
            intervalo = min(0.25, intervalo * 1.2)
        return None

    def _talvez_tenha_form(self) -> bool:
        """Compatibilidade: True se houver janela aberta no MDI."""
        try:
            if not self.hwnd:
                return True
            mdi = self._mdi_hwnd()
            if not mdi:
                return True
            return bool(self._mdi_tem_filhos(mdi))
        except Exception:
            return True

    @staticmethod
    def _mdi_tem_filhos(mdi_hwnd: int) -> bool:
        """True se o MDICLIENT tem janelas filhas (Win32, barato)."""
        try:
            u = ctypes.windll.user32
            achou = {"sim": False}

            @ctypes.WINFUNCTYPE(ctypes.c_bool, ctypes.c_void_p, ctypes.c_void_p)
            def _cb(hwnd, _lparam):
                achou["sim"] = True
                return False  # interrompe a enumeracao

            u.EnumChildWindows(ctypes.c_void_p(mdi_hwnd), _cb, 0)
            return achou["sim"]
        except Exception:
            return True

    def _dialogo_e_nosso(self, pid: int) -> bool:
        """True se a janela pertence ao ERP que estamos automatizando.

        Isso importa porque pode haver MAIS DE UMA instancia do ERP aberta.
        O dialogo 'Selecione um Programa' e criado pelo proprio processo do
        ERP (tem o mesmo PID), entao filtrar por PID garante que nunca vamos
        clicar/escrever numa janela de outra instancia.
        """
        if not self.pid:
            return True        # ainda nao localizamos: nao da para filtrar
        return int(pid) == int(self.pid)

    def _achar_dialogo_programa(self):
        """Retorna (hwnd, pid, titulo) do dialogo 'Selecione um Programa'."""
        for hwnd, pid, cls, titulo in self.enum_windows():
            if "selecione um programa" not in norm_text(titulo):
                continue
            if not self._dialogo_e_nosso(pid):
                continue
            return hwnd, pid, titulo
        return None

    def _esperar_achar_dialogo_programa(self, limite: float = 10.0):
        """Espera o dialogo 'Selecione um Programa' aparecer.

        `enum_windows()` percorre todas as janelas do sistema; chamar isso em
        intervalos muito curtos tambem pesa. Aqui comeca com 120 ms e afrouxa
        ate 400 ms — o dialogo leva alguns segundos, nao precisa de precisao
        de milissegundos.

        Se houver MAIS DE UMA janela igual (bug do ERP), prefere a que esta em
        primeiro plano: e nela que o operador acabou de ver o Ctrl+L abrir.
        """
        fim = time.time() + limite
        achar = self._achar_dialogo_programa
        while time.time() < fim:
            achado = achar()
            if achado:
                return self._dialogo_preferido(achado)
            time.sleep(0.12)
        achado = achar()
        return self._dialogo_preferido(achado) if achado else None

    def _dialogo_preferido(self, achado):
        """Entre janelas iguais, a que esta em primeiro plano."""
        hwnd = achado[0]
        try:
            fg = self._fg()
        except Exception:
            return achado
        if fg == hwnd:
            return achado
        for outro in self.listar_dialogos_programa():
            if outro[0] == fg:
                return outro
        return achado

    def _fechar_dialogo_ok(self, dlg, hwnd: int) -> None:
        """Clica em OK/Fechar num dialogo de mensagem do ERP."""
        for nome in ("OK", "Fechar", "Close"):
            try:
                b = dlg.ButtonControl(Name=nome)
                if b.Exists(0.25):
                    b.Click()
                    time.sleep(0.4)
                    return
            except Exception:
                pass
        try:
            self.trazer_para_frente(hwnd)
            auto.SendKeys("{Enter}", waitTime=0.6)
        except Exception:
            pass

    def _fechar_dialogo_programa(self, hwnd: int) -> None:
        """Fecha uma janela 'Selecione um Programa'.

        O fechamento NAO usa clique de mouse. Quando o ERP abre o dialogo
        duas vezes, a janela extra fica SOBRE a outra; um clique em
        coordenada poderia cair na janela errada, ou o foco voltar para o ERP
        no meio do caminho. Por isso, em ordem:

          1. `InvokePattern` no botao Fechar (nao mexe no cursor);
          2. `WindowPattern.Close()` na janela;
          3. `Esc`, se a janela estiver em primeiro plano.

        Nao devolve nada: quem chamou confere com `_janela_existe`.
        """
        # 1) Botao Fechar por InvokePattern (nao mexe no mouse nem no foco).
        try:
            dlg = auto.ControlFromHandle(hwnd)
            btn = dlg.ButtonControl(Name="Fechar")
            if btn.Exists(0.3):
                ip = btn.GetInvokePattern()
                if ip is not None:
                    ip.Invoke()
                    if self._esperar_ate(
                        lambda: not self._janela_existe(hwnd),
                        limite=1.0, inicial=0.05,
                    ):
                        self.log.info("Dialogo de programas fechado.")
                        return True
        except Exception:
            pass
        # 2) Fecha pela janela (padrao Window do UI Automation).
        try:
            dlg = auto.ControlFromHandle(hwnd)
            wp = dlg.GetWindowPattern()
            if wp is not None:
                wp.Close()
                if self._esperar_ate(
                    lambda: not self._janela_existe(hwnd),
                    limite=1.0, inicial=0.05,
                ):
                    self.log.info("Dialogo de programas fechado (Window.Close).")
                    return True
        except Exception:
            pass
        # 3) Ultimo recurso: Esc, mas SO se essa janela estiver na frente.
        try:
            if self._fg() == hwnd:
                auto.SendKeys("{Esc}")
                self._esperar_ate(
                    lambda: not self._janela_existe(hwnd),
                    limite=1.0, inicial=0.05,
                )
        except Exception:
            pass

    @staticmethod
    def _janela_existe(hwnd: int) -> bool:
        """True se a janela ainda existe (checagem Win32, barata)."""
        try:
            return bool(ctypes.windll.user32.IsWindow(ctypes.c_void_p(hwnd)))
        except Exception:
            return False

    def listar_dialogos_programa(self) -> list[tuple[int, int, str]]:
        return [
            (h, p, t)
            for h, p, c, t in self.enum_windows()
            if "selecione um programa" in norm_text(t)
            and self._dialogo_e_nosso(p)
        ]

    def limpar_dialogos_programa(self, exceto: Optional[int] = None) -> int:
        """Fecha janelas extras de 'Selecione um Programa' (sem tocar no mouse).

        E o caso do bug do ERP: o Ctrl+L as vezes abre DUAS janelas iguais.
        Fechar a extra ANTES de digitar evita escrever na errada (o texto vai
        para a janela que estiver em primeiro plano). Se sobrar uma, e a que
        foi mantida (a informada em `exceto`).
        """
        n = 0
        for hwnd, _, _ in self.listar_dialogos_programa():
            if exceto is not None and hwnd == exceto:
                continue
            self._fechar_dialogo_programa(hwnd)
            n += 1
        if n:
            self.log.warn(
                f"{n} janela(s) extra(s) de 'Selecione um Programa' fechada(s)."
            )
            self._catalogo_dialogo(
                "Selecione um Programa", "", f"fechada(s) {n} duplicata(s)"
            )
        return n

    def _dialogos_mensagem(self) -> list[tuple[int, str]]:
        """Todos os dialogos top-level do ERP (inclui DevExpress, nao so #32770)."""
        out = []
        for hwnd, pid, cls, titulo in self.enum_windows():
            if pid != self.pid or not titulo or hwnd == self.hwnd:
                continue
            nt = norm_text(titulo)
            if "selecione um programa" in nt:
                continue
            if any(
                x in nt
                for x in ("selecionar pasta", "select folder", "salvando",
                          "aguarde", "processando", "form1", "progresspanel")
            ):
                continue
            if "adaptive business" in nt:
                continue
            out.append((hwnd, titulo))
        return out

    def _texto_dialogo(self, dlg) -> str:
        partes = []
        vistos = set()
        ignorar = {"ok", "fechar", "cancelar", "sim", "nao", "yes", "no", "close"}

        def walk(c, d=0):
            if d > 5:
                return
            for ch in c.GetChildren():
                try:
                    nome = (ch.Name or "").strip()
                    if (
                        nome
                        and norm_text(nome) not in ignorar
                        and nome not in vistos
                        and ch.ControlTypeName in (
                            "TextControl", "DocumentControl", "EditControl",
                            "ListItemControl", "PaneControl", "CustomControl",
                            "Static",
                        )
                    ):
                        vistos.add(nome)
                        partes.append(nome)
                    walk(ch, d + 1)
                except Exception:
                    pass

        walk(dlg)
        return " | ".join(partes[:10])

    def _screenshot_dialogo(self, hwnd: int, titulo: str) -> str:
        try:
            from PIL import ImageGrab
            r = auto.ControlFromHandle(hwnd).BoundingRectangle
            pasta = LOG_DIR / "dialogos_erp"
            pasta.mkdir(parents=True, exist_ok=True)
            slug = re.sub(r"[^0-9A-Za-z]+", "_", titulo or "dialogo")[:30]
            path = pasta / f"{datetime.now():%Y%m%d_%H%M%S}_{slug}.png"
            ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom)).save(path)
            return str(path)
        except Exception:
            return ""

    def _ocr_linhas(self, path: str) -> list[dict]:
        """OCR da imagem inteira, uma vez, devolvendo as linhas com posicao.

        Cada item tem `texto`, `x`, `y`, `w`, `h` (pixels da imagem). Uma
        chamada so para a lista toda: antes era uma chamada de PowerShell por
        linha, o que abria dezenas de consoles e demorava.
        """
        if not path:
            return []
        helper = recurso_app("ocr_dialogo.ps1")
        if not helper.exists():
            return []
        try:
            flags = 0
            if os.name == "nt":
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
            subprocess.run(
                ["powershell", "-NoProfile", "-WindowStyle", "Hidden",
                 "-ExecutionPolicy", "Bypass",
                 "-File", str(helper), "-Path", path, "-Lines"],
                capture_output=True, text=True, timeout=40,
                creationflags=flags,
            )
            arq = Path(path + ".ocr.json")
            if not arq.exists():
                return []
            dados = json.loads(arq.read_text(encoding="utf-8-sig", errors="replace"))
        except Exception as exc:
            self.log.warn(f"OCR das linhas falhou: {exc}")
            return []
        # ConvertTo-Json devolve objeto (nao lista) quando ha 1 item.
        if isinstance(dados, dict):
            dados = [dados]
        out: list[dict] = []
        for item in dados or []:
            if not isinstance(item, dict):
                continue
            texto = " ".join(str(item.get("texto") or "").split())
            if not texto:
                continue
            try:
                out.append({
                    "texto": texto,
                    "x": int(item.get("x") or 0),
                    "y": int(item.get("y") or 0),
                    "w": int(item.get("w") or 0),
                    "h": int(item.get("h") or 0),
                })
            except Exception:
                continue
        return out

    def _ocr_screenshot(self, path: str) -> str:
        """Le o texto do dialogo via OCR nativo do Windows (screenshot)."""
        if not path:
            return ""
        helper = recurso_app("ocr_dialogo.ps1")
        if not helper.exists():
            return ""
        try:
            # CREATE_NO_WINDOW: sem isso cada OCR abria uma janela de console
            # do PowerShell. Na lista de empresas sao dezenas de chamadas, e
            # varias janelas piscando assustam o operador.
            flags = 0
            if os.name == "nt":
                flags = getattr(subprocess, "CREATE_NO_WINDOW", 0x08000000)
            subprocess.run(
                ["powershell", "-NoProfile", "-WindowStyle", "Hidden",
                 "-ExecutionPolicy", "Bypass",
                 "-File", str(helper), "-Path", path],
                capture_output=True, text=True, timeout=20,
                creationflags=flags,
            )
            ocr_txt = Path(path + ".ocr.txt")
            if ocr_txt.exists():
                texto = ocr_txt.read_text(encoding="utf-8-sig", errors="replace")
            else:
                return ""
            texto = " ".join(texto.split())
            texto = re.sub(r"\s+OK\s*$", "", texto, flags=re.IGNORECASE)
            return texto.strip()
        except Exception as exc:
            self.log.warn(f"OCR do dialogo falhou: {exc}")
            return ""

    def tratar_dialogos(self) -> None:
        """Fecha duplicatas e trata qualquer dialogo do ERP (DevExpress/#32770)."""
        self.limpar_dialogos_programa()
        for hwnd, titulo in self._dialogos_mensagem():
            try:
                dlg = auto.ControlFromHandle(hwnd)
                texto = self._texto_dialogo(dlg)
                # Garante o dialogo visivel para o screenshot/OCR.
                self.trazer_para_frente(hwnd)
                time.sleep(0.2)
                imagem = self._screenshot_dialogo(hwnd, titulo)
                if not texto and imagem:
                    texto = self._ocr_screenshot(imagem)
                nt = norm_text(titulo + " " + texto)
                self.log.warn(f"Dialogo do ERP: {titulo!r} | {texto}")

                # Sessao do ERP perdida: o dialogo "Erro | Session could not be
                # found" precisa abortar o dia. Antes ele era so fechado no OK e
                # a pesquisa voltava vazia, virando "sem registros" por engano.
                if erro_sessao_texto(nt):
                    self._catalogo_dialogo(
                        titulo, texto, "sessao do ERP expirou", imagem
                    )
                    self._fechar_dialogo_ok(dlg, hwnd)
                    self.erro_sessao = True
                    raise ErroSessaoERP(
                        "A sessao do ERP expirou (Session could not be found). "
                        "O dia NAO e sem registros: refaca a pesquisa."
                    )

                if any(
                    x in nt
                    for x in ("login", "senha", "entrar", "autentic", "acesso")
                ):
                    self._catalogo_dialogo(
                        titulo, texto, "login/autenticacao solicitado", imagem
                    )
                    raise ErroERP(
                        f"O ERP pediu login/autenticacao ({titulo}: {texto}). "
                        "Faca login no ERP e rode de novo."
                    )

                sem_docs = (
                    "nao foram encontrados documentos" in nt
                    or "nenhum documento" in nt
                    or "nao ha documentos" in nt
                )
                conexao = any(
                    x in nt
                    for x in (
                        "conectar", "conexao", "servidor", "socket",
                        "timeout", "tempo esgotado", "falha de rede",
                        "sem conexao", "exception",
                    )
                )

                def achar_botao(nomes):
                    for nome in nomes:
                        try:
                            b = dlg.ButtonControl(Name=nome)
                            if b.Exists(0.2):
                                return b, nome
                        except Exception:
                            pass
                    return None, ""

                btn_ok, nome_ok = achar_botao(("OK", "Fechar", "Continuar"))
                btn_sim, nome_sim = achar_botao(("Sim", "Yes"))
                btn_nao, nome_nao = achar_botao(("Não", "Nao", "No"))
                retry = (
                    "tentar novamente" in nt
                    or "tentar de novo" in nt
                    or "deseja tentar" in nt
                    or (btn_sim is not None and btn_nao is not None)
                )
                if sem_docs:
                    self.aviso_sem_documentos = True
                if conexao:
                    self.ultimo_erro_dialogo = texto or titulo

                # Confirmacao do proprio ERP para abortar o processamento
                # ("Deseja realmente abortar o Processo de Emissao de DFe em
                # Lote?"). Quem pediu o aborto foi o script, entao a resposta e
                # sempre SIM. Clicar em "Fechar"/X aqui cancelaria o aborto e a
                # aba ficaria presa esperando o save terminar.
                if (
                    "abortar" in nt
                    and ("deseja realmente" in nt or "processo de emissao" in nt)
                ):
                    if btn_sim is not None:
                        btn_sim.Click()
                        acao = f"clicou {nome_sim} (confirmou o aborto)"
                    else:
                        self.trazer_para_frente(hwnd)
                        auto.SendKeys("{Enter}")
                        acao = "Enter (confirmou o aborto)"
                    self._catalogo_dialogo(
                        titulo, texto, acao, imagem
                    )
                    self.log.warn("Confirmacao de aborto do ERP aceita (Sim).")
                    time.sleep(0.6)
                    continue

                # Conexao com "Deseja tentar novamente?" (Sim/Nao):
                # tenta Sim ate N vezes; depois clica Nao e falha o dia.
                if conexao and retry:
                    max_t = max(1, int(getattr(self.cfg, "tentativas_conexao", 2)))
                    if btn_sim is not None and self.conexao_tentativas < max_t:
                        self.conexao_tentativas += 1
                        btn_sim.Click()
                        acao = (
                            f"clicou Sim (tentativa {self.conexao_tentativas}/{max_t})"
                        )
                        self._catalogo_dialogo(
                            titulo, texto, acao + " (erro de conexao)", imagem
                        )
                        self.log.warn(
                            f"Conexao: tentando novamente "
                            f"({self.conexao_tentativas}/{max_t})..."
                        )
                        time.sleep(2.0)
                        continue
                    self.erro_conexao = True
                    if btn_nao is not None:
                        btn_nao.Click()
                        acao = "clicou Nao (desistiu)"
                    elif btn_ok is not None:
                        btn_ok.Click()
                        acao = f"clicou {nome_ok}"
                    else:
                        self.trazer_para_frente(hwnd)
                        auto.SendKeys("{Esc}")
                        acao = "Esc"
                    self._catalogo_dialogo(
                        titulo, texto, acao + " (erro de conexao)", imagem
                    )
                    time.sleep(0.6)
                    raise ErroERP(f"ERP: {self.ultimo_erro_dialogo}")

                # "Nao foram encontrados documentos..." (OK).
                if sem_docs:
                    if btn_ok is not None:
                        btn_ok.Click()
                        acao = f"clicou {nome_ok}"
                    elif btn_sim is not None:
                        btn_sim.Click()
                        acao = f"clicou {nome_sim}"
                    else:
                        self.trazer_para_frente(hwnd)
                        auto.SendKeys("{Enter}")
                        acao = "Enter"
                    self._catalogo_dialogo(
                        titulo, texto, acao + " (sem documentos)", imagem
                    )
                    time.sleep(0.6)
                    continue

                # Conexao sem retry / confirmacao / dialogo desconhecido.
                if btn_ok is not None:
                    btn_ok.Click()
                    acao = f"clicou {nome_ok}"
                elif btn_sim is not None:
                    btn_sim.Click()
                    acao = f"clicou {nome_sim}"
                else:
                    self.trazer_para_frente(hwnd)
                    auto.SendKeys("{Enter}")
                    acao = "Enter"
                if conexao:
                    acao += " (erro de conexao)"
                self._catalogo_dialogo(titulo, texto, acao, imagem)
                time.sleep(0.6)
                if conexao:
                    self.erro_conexao = True
                    raise ErroERP(f"ERP: {self.ultimo_erro_dialogo}")
            except ErroERP:
                raise
            except Exception as exc:
                self.log.warn(f"Nao consegui tratar o dialogo {titulo!r}: {exc}")

    def garantir_form(self, tentativas: Optional[int] = None):
        """Deixa a tela do Processamento ativa, reabrindo e limpando dialogos."""
        tentativas = tentativas or max(
            1, int(getattr(self.cfg, "tentativas_tela", 3))
        )
        ultimo = ""
        for i in range(1, tentativas + 1):
            aberta = self.form_ativo()
            if aberta is not None:
                # A tela existe; garante que ela (e nao a anterior) esta
                # ativa e manda a pesquisa fantasma embora.
                if self.garantir_aba_ativa(aberta, limite=1.2):
                    self.limpar_dialogos_programa()
                    self.exigir_foco()
                    return aberta
                ultimo = (
                    "A tela do Processamento existe, mas nao ficou ativa "
                    "(outra aba/janela esta na frente)."
                )
                self.log.warn(ultimo)
                if i < tentativas:
                    continue
            dialogs = self.listar_dialogos_programa()
            if dialogs:
                self.log.info("Seletor de programas ja estava aberto; usando-o.")
                # Se houver duplicata, prefere a que esta na frente e fecha a outra.
                escolhido = self._dialogo_preferido(dialogs[0])[0]
                self.limpar_dialogos_programa(exceto=escolhido)
                self.trazer_para_frente(escolhido)
                self._abrir_programa_no_dialogo(escolhido)
                f = self._aguardar_form(15)
                self.limpar_dialogos_programa()
                if f is not None and self.garantir_aba_ativa(f, limite=2.0):
                    self.exigir_foco()
                    return f
            else:
                # Sem tela e sem seletor: trata qualquer dialogo e tenta abrir.
                self.tratar_dialogos()
            try:
                f = self.abrir_tela_lote()
                self.limpar_dialogos_programa()
                if f is not None and self.garantir_aba_ativa(f, limite=2.0):
                    self.exigir_foco()
                    return f
            except ErroERP as exc:
                ultimo = str(exc)
                self.log.warn(
                    f"Tentativa {i}/{tentativas} de abrir a tela falhou: {exc}"
                )
            # Respiro curto entre tentativas (era 1 s fixo).
            time.sleep(0.4 if i < tentativas else 0)
        raise ErroERP(
            f"Nao consegui manter a tela do Processamento ativa apos "
            f"{tentativas} tentativa(s). {ultimo}"
        )

    def _abrir_programa_no_dialogo(self, hwnd: int) -> bool:
        """No dialogo 'Selecione um Programa', abre o Processamento de DF-e.

        Antes este metodo levava ~7 s porque:
          - clicava no campo e apertava 100 backspaces ({BACK 100} = 2,2 s);
          - digitava o nome letra por letra (~1,4 s);
          - esperava 1,5 s por um botao "Processamento" que so existe nos
            atalhos F1..F10 (nunca aparecia, entao sempre gastava o limite).
        Agora escreve direto no campo (ValuePattern.SetValue), espera a grade
        filtrar (deteccao barata pelo numero de filhos) e invoca o Abrir
        Programa — ~1,2 s no total, sem digitacao simulada.
        """
        try:
            dlg = auto.ControlFromHandle(hwnd)
            if dlg is None:
                return False
        except Exception:
            return False

        campo = None
        try:
            e = dlg.EditControl(AutomationId="txtPesquisa")
            if e.Exists(0.4):
                campo = e
        except Exception:
            campo = None

        if campo is not None and self._pesquisar_e_abrir(dlg, campo, hwnd):
            return True
        # Plano B: algum botao/atalho do proprio dialogo que abra o Processamento.
        try:
            for b in self._botoes(dlg):
                if "processamento" in norm_text(getattr(b, "Name", "") or ""):
                    self.log.info(f"Abrindo pelo botao do dialogo: {b.Name}")
                    b.Click()
                    return True
        except Exception:
            pass
        return False

    def _pesquisar_e_abrir(self, dlg, campo, hwnd: int = 0) -> bool:
        """Escreve o nome do programa no filtro e aciona Abrir Programa.

        Confere que o texto chegou no campo antes de acionar o Abrir
        Programa: com duas janelas iguais abertas (bug do ERP), escrever na
        errada faria a tela abrir no lugar errado — ou nao abrir. Se o valor
        nao confirmar, desiste em vez de clicar as cegas.
        """
        grid = None
        try:
            g = dlg.TableControl(AutomationId="gridControl1")
            if g.Exists(0.2):
                grid = g
        except Exception:
            grid = None

        def n_linhas() -> int:
            if grid is None:
                return -1
            try:
                return len(grid.GetChildren())
            except Exception:
                return -1

        def valor_atual() -> str:
            try:
                vp = campo.GetValuePattern()
                return (vp.Value or "").strip() if vp else ""
            except Exception:
                return ""

        antes = n_linhas()
        texto = "Processamento de DF-e em Lote"
        escrito = False
        try:
            vp = campo.GetValuePattern()
            if vp is not None:
                if valor_atual() != texto:
                    vp.SetValue(texto)
                escrito = True
        except Exception:
            escrito = False
        if not escrito:
            # Sem ValuePattern: digita mesmo (mais lento, mas funciona).
            try:
                campo.Click()
                auto.SendKeys("{End}", waitTime=0.05)
                auto.SendKeys("{BACK 60}", waitTime=0.05)
                auto.SendKeys(texto, interval=0.03, waitTime=0.2)
                escrito = True
            except Exception:
                return False

        # CONFIRMA que o texto esta no campo desta janela. Sem isso, um
        # dialogo duplicado por cima faz o "Abrir Programa" acionar a janela
        # errada.
        #
        # Quando a janela escolhida nao esta em primeiro plano, o texto pode
        # ir para a outra. Nesse caso NAO e motivo para abrir uma aba nova:
        # basta trazer esta para a frente e escrever de novo.
        for tentativa_texto in range(1, 3):
            if self._esperar_ate(
                lambda: "processamento de df-e em lote" in norm_text(valor_atual()),
                limite=0.6, inicial=0.03, maximo=0.1,
            ):
                break
            if tentativa_texto == 2:
                self.log.warn(
                    "O texto de pesquisa nao ficou no campo do seletor de "
                    "programas (janela duplicada?). Vou tentar de novo."
                )
                return False
            self.log.warn(
                "O texto de pesquisa nao entrou no seletor; trazendo a janela "
                "para a frente e escrevendo de novo."
            )
            try:
                if hwnd:
                    self.trazer_para_frente(hwnd)
                vp = campo.GetValuePattern()
                if vp is not None:
                    vp.SetValue(texto)
            except Exception:
                pass

        # A grade filtra na hora; se der para ver o numero de linhas, espera
        # ele mudar em vez de dormir um tempo fixo.
        if antes > 0:
            self._esperar_ate(
                lambda: n_linhas() not in (antes, -1),
                limite=1.2, inicial=0.03, maximo=0.15,
            )
        else:
            time.sleep(0.25)

        btn = None
        try:
            b = dlg.ButtonControl(AutomationId="btnOK")
            if b.Exists(0.3) and b.IsEnabled:
                btn = b
        except Exception:
            btn = None
        if btn is None:
            try:
                # Enter SO com esta janela na frente: com duplicata, o Enter
                # acionaria a outra.
                if hwnd and self._fg() not in (0, hwnd):
                    self.log.warn(
                        "O seletor de programas perdeu o foco; trazendo para "
                        "a frente antes de confirmar."
                    )
                    self.trazer_para_frente(hwnd)
                    if hwnd and self._fg() not in (0, hwnd):
                        return False
                auto.SendKeys("{Enter}", waitTime=0.15)
                return True
            except Exception:
                return False
        try:
            ip = btn.GetInvokePattern()
            if ip is not None:
                ip.Invoke()
            else:
                btn.Click()
            return True
        except Exception:
            try:
                btn.Click()
                return True
            except Exception:
                return False

    def _botao_processamento_habil(self, dlg):
        """Botao do Processamento entre os atalhos do dialogo (None se nao houver).

        Mantido por compatibilidade: o dialogo "Selecione um Programa" mostra
        atalhos F1..F10, mas o Processamento normalmente NAO esta entre eles,
        por isso a abertura e pela pesquisa (campo `txtPesquisa`).
        """
        try:
            for ch in dlg.GetChildren():
                try:
                    if (ch.ControlTypeName == "ButtonControl"
                            and "processamento" in norm_text(ch.Name or "")):
                        return ch
                except Exception:
                    pass
        except Exception:
            pass
        return None

    def abrir_tela_lote(self, timeout: float = 20.0):
        """Abre o Processamento pelo Ctrl+L -> 'Selecione um Programa'."""
        self.exigir_foco()
        achado = self._achar_dialogo_programa()
        if achado is None:
            self.log.info("Tela nao encontrada; abrindo pelo Ctrl+L...")
            auto.SendKeys("{Ctrl}l")
            # aguarda o dialogo aparecer: consulta rapida em vez de 0,4 s fixo
            achado = self._esperar_achar_dialogo_programa(limite=10.0)
        if achado is None:
            # pode ser que a tela ja tenha aberto por outro caminho
            f = self._aguardar_form(3)
            if f is not None:
                return f
            raise ErroERP(
                "Nao consegui abrir a tela 'Processamento de DF-e em Lote'.\n"
                "Abra essa tela no ERP manualmente e rode de novo. "
                "(Ctrl+L nao abriu o 'Selecione um Programa'.)"
            )
        hwnd, _, titulo = achado
        # Se o Ctrl+L abriu duas janelas (bug conhecido do ERP), usa uma e
        # fecha as extras. Fechar ANTES de digitar e o que garante que a
        # pesquisa va para a janela que sobrou.
        self.limpar_dialogos_programa(exceto=hwnd)
        # Depois de fechar a extra, a que sobrou pode ter ficado atras: traz
        # para a frente, senao o Enter/Pesquisar iria para a janela errada.
        if self._janela_existe(hwnd):
            self.trazer_para_frente(hwnd)
        else:
            # A que escolhemos sumiu (a extra era a boa): usa a que sobrou.
            restantes = self.listar_dialogos_programa()
            if restantes:
                hwnd, _, titulo = restantes[0]
                self.trazer_para_frente(hwnd)
        self.log.info(f"Dialogo aberto: {titulo!r}. Selecionando o Processamento...")
        f = None
        tentativas_seletor = max(2, int(getattr(self.cfg, "tentativas_tela", 3)))
        for tentativa in range(1, tentativas_seletor + 1):
            checar_aborto()
            # Se ainda houver duplicata, fecha de novo (o ERP pode reabrir).
            self.limpar_dialogos_programa(exceto=hwnd)
            self._abrir_programa_no_dialogo(hwnd)
            f = self._aguardar_form(timeout)
            if f is not None:
                break
            self.log.warn(
                f"O Processamento nao abriu pelo seletor "
                f"(tentativa {tentativa}); tentando de novo."
            )
            # Recupera o seletor caso ele tenha se fechado/duplicado.
            restantes = self.listar_dialogos_programa()
            if restantes:
                hwnd = restantes[0][0]
                self.limpar_dialogos_programa(exceto=hwnd)
                self.trazer_para_frente(hwnd)
            else:
                break
        if f is None:
            # ultimo recurso: o F3 funciona com o dialogo aberto
            try:
                auto.SendKeys("{F3}")
                f = self._aguardar_form(10)
            except Exception:
                pass
        # se o dialogo ficou aberto, fecha para nao atrapalhar
        self._fechar_dialogo_programa(hwnd)
        self.limpar_dialogos_programa()
        if f is None:
            f = self._aguardar_form(5)
        if f is None:
            raise ErroERP(
                "O dialogo 'Selecione um Programa' abriu, mas a tela de Processamento "
                "nao apareceu. Abra manualmente e rode de novo."
            )
        self.log.info("Tela de processamento aberta.")
        return f

    def obter_form(self):
        # se a janela foi fechada/reaberta, localiza de novo
        if not self.hwnd or auto.ControlFromHandle(self.hwnd) is None:
            self.localizar()
        f = self.garantir_form()
        self.exigir_foco()
        return f

    def _botoes(self, ctrl, max_depth: int = 6) -> list:
        """Todos os botoes descendentes de um dialogo."""
        out = []

        def walk(c, d=0):
            if d > max_depth:
                return
            try:
                for ch in c.GetChildren():
                    try:
                        if ch.ControlTypeName == "ButtonControl":
                            out.append(ch)
                    except Exception:
                        pass
                    walk(ch, d + 1)
            except Exception:
                pass

        walk(ctrl, 0)
        return out

    def _botao_por_nome(self, dlg, nomes: tuple[str, ...]):
        """Acha um botao pelo texto, sem depender do AutomationId."""
        alvos = {norm_text(n) for n in nomes}
        for b in self._botoes(dlg):
            try:
                if norm_text(b.Name or "") in alvos:
                    return b
            except Exception:
                continue
        return None

    def confirmar_dialogo_sim(self, contem: str = "confirma", timeout: float = 8.0) -> bool:
        """Clica em Sim no dialogo do ERP (ex.: confirmacao de aborto)."""
        fim = time.time() + timeout
        while time.time() < fim:
            for hwnd, pid, cls, titulo in self.enum_windows():
                if pid != self.pid or contem not in norm_text(titulo):
                    continue
                try:
                    dlg = auto.ControlFromHandle(hwnd)
                    b = dlg.ButtonControl(AutomationId="133820")
                    if not b.Exists(0.25):
                        b = dlg.ButtonControl(Name="Sim")
                    if not b.Exists(0.25):
                        # AutomationId muda entre telas: procura pelo texto.
                        b = self._botao_por_nome(dlg, ("Sim", "Yes"))
                    if b is not None and b.Exists(0.25):
                        b.Click()
                        time.sleep(0.6)
                        return True
                except Exception:
                    pass
            time.sleep(0.25)
        return False

    def garantir_abas(self, n: int, timeout: float = 30.0) -> tuple[list, set[int]]:
        """Garante n abas do Processamento e devolve (forms, hwnds preexistentes)."""
        if not self.hwnd or auto.ControlFromHandle(self.hwnd) is None:
            self.localizar()
        forms = self.listar_forms()
        iniciais = {int(f.NativeWindowHandle) for f in forms}
        faltam = max(0, int(n) - len(forms))
        tentativas = max(2, int(getattr(self.cfg, "tentativas_tela", 3)))
        for _ in range(faltam):
            abriu = False
            for tent in range(1, tentativas + 1):
                checar_aborto()
                antes = len(self.listar_forms())
                self.exigir_foco()
                achado = self._achar_dialogo_programa()
                if achado is None:
                    auto.SendKeys("{Ctrl}l")
                    achado = self._esperar_achar_dialogo_programa(limite=12.0)
                if achado is None:
                    self.log.warn(
                        f"Nao consegui abrir o seletor de programas "
                        f"(tentativa {tent}/{tentativas})."
                    )
                    time.sleep(1)
                    continue
                # Se abriu duas janelas (bug do ERP), prefere a da frente,
                # MANTEM essa e fecha a extra antes de pesquisar.
                escolhido = self._dialogo_preferido(achado)
                self.limpar_dialogos_programa(exceto=escolhido[0])
                self.trazer_para_frente(escolhido[0])
                self.log.info(f"Abrindo nova aba: {escolhido[2]!r}")
                self._abrir_programa_no_dialogo(escolhido[0])
                fim = time.time() + timeout
                while time.time() < fim:
                    checar_aborto()
                    time.sleep(0.6)
                    if len(self.listar_forms()) > antes:
                        break
                # Fecha a janela usada e qualquer duplicata que tenha aberto.
                self._fechar_dialogo_programa(escolhido[0])
                self.limpar_dialogos_programa()
                if len(self.listar_forms()) > antes:
                    abriu = True
                    break
                self.log.warn(
                    f"A aba nao abriu (tentativa {tent}/{tentativas}); tentando de novo."
                )
                time.sleep(1)
            if not abriu:
                self.log.warn("Nao consegui abrir uma nova aba do Processamento.")
                break
        return self.listar_forms(), iniciais

    def fechar_form(self, form) -> bool:
        hwnd = int(form.NativeWindowHandle)
        try:
            self.ativar_form(form)
        except Exception:
            pass
        m = self.mdi_control()
        if m:
            for ch in m.GetChildren():
                if ch.ControlTypeName != "TabItemControl":
                    continue
                try:
                    pat = ch.GetSelectionItemPattern()
                    if not (pat and pat.IsSelected):
                        continue
                except Exception:
                    continue
                for b in ch.GetChildren():
                    if (b.ControlTypeName == "ButtonControl"
                            and (b.Name or "").lower() == "close"):
                        try:
                            ip = b.GetInvokePattern()
                            if ip is not None:
                                ip.Invoke()
                            else:
                                b.Click()
                        except Exception:
                            try:
                                b.Click()
                            except Exception:
                                pass
                break
        time.sleep(0.8)
        self.confirmar_dialogo_sim("confirma", 5)
        try:
            if any(int(f.NativeWindowHandle) == hwnd for f in self.listar_forms()):
                auto.SendKeys("{Ctrl}{F4}", waitTime=0.8)
                self.confirmar_dialogo_sim("confirma", 3)
        except Exception:
            pass
        fim = time.time() + 10
        while time.time() < fim:
            if not any(int(f.NativeWindowHandle) == hwnd for f in self.listar_forms()):
                return True
            time.sleep(0.4)
        return False

    def valor(self, ctrl) -> str:
        try:
            vp = ctrl.GetValuePattern()
            return (vp.Value or "").strip() if vp else ""
        except Exception:
            return ""

    def clicar(self, ctrl, descricao: str = "") -> None:
        self.tratar_dialogos()
        self.exigir_foco()
        if getattr(ctrl, "ProcessId", self.pid) != self.pid:
            raise ErroERP(f"Controle {descricao!r} nao pertence ao ERP (outra janela em foco).")
        ctrl.Click()
        time.sleep(0.08)

    def clicar_em(self, ctrl, x: int, y: int, descricao: str = "") -> None:
        self.tratar_dialogos()
        self.exigir_foco()
        if getattr(ctrl, "ProcessId", self.pid) != self.pid:
            raise ErroERP(f"Controle {descricao!r} nao pertence ao ERP (outra janela em foco).")
        ctrl.Click(x, y)
        time.sleep(0.08)

    def _esperar_ate(
        self,
        condicao: Callable[[], bool],
        limite: float = 3.0,
        inicial: float = 0.03,
        maximo: float = 0.2,
    ) -> bool:
        """Espera uma condicao virar verdadeira, ate `limite` segundos.

        Em vez de dormir um tempo fixo ("espera 0,8 s e segue"), consulta a
        condicao em intervalos curtos (backoff de 30 ms ate 200 ms) e retorna
        assim que ela acontece. Isso corta boa parte da lentidao percebida ao
        preencher campos, sem perder robustez: se a condicao nunca ocorrer, o
        tempo maximo continua o mesmo de antes.

        Devolve True se a condicao foi satisfeita dentro do limite.
        """
        fim = time.time() + max(0.0, limite)
        intervalo = max(0.005, inicial)
        while True:
            try:
                if condicao():
                    return True
            except Exception:
                pass
            if time.time() >= fim:
                return False
            time.sleep(intervalo)
            intervalo = min(maximo, intervalo * 1.4)

    # ---- filtros -------------------------------------------------------
    def _campo_data(self, form, aid: str):
        return form.ComboBoxControl(AutomationId=aid)

    def _ler_data(self, form, aid: str) -> Optional[date]:
        return parse_long_date(self.valor(self._campo_data(form, aid)))

    def _digitar_data(self, ctrl, d: date) -> None:
        # Clica na esquerda do campo (secao do dia), vai para a primeira secao
        # e digita os 8 digitos. Clicar no centro cai na secao do ano e nao funciona.
        self.clicar_em(ctrl, 20, 10, "campo de data")
        esperado = d
        # Antes de digitar, espera o campo assumir o foco (curto): nao ha por
        # que dormir um tempo fixo se o ERP ja esta pronto.
        self._esperar_ate(
            lambda: self.valor(ctrl) != "" or True, limite=0.05
        )
        auto.SendKeys("{Home}", waitTime=0.1)
        auto.SendKeys(d.strftime("%d%m%Y"), interval=0.05, waitTime=0.15)
        # Confirma que o campo realmente recebeu a data; se nao, tenta de novo
        # uma vez (antes o codigo seguia cego e so falhava na conferencia).
        if self._esperar_ate(
            lambda: self._ler_data_ctrl(ctrl) == esperado, limite=0.6
        ):
            return
        auto.SendKeys("{Home}", waitTime=0.1)
        auto.SendKeys(d.strftime("%d%m%Y"), interval=0.05, waitTime=0.2)

    def _ler_data_ctrl(self, ctrl) -> Optional[date]:
        """Le a data direto de um controle ja localizado."""
        return parse_long_date(self.valor(ctrl))

    def limpar_pesquisa(self, form) -> None:
        """Limpa o resultado da pesquisa anterior antes de trocar a data."""
        try:
            btn = form.ButtonControl(AutomationId="btnLimparPesquisa")
        except Exception:
            return
        if not btn.IsEnabled:
            return
        self.clicar(btn, "Limpar Pesquisa")
        # Antes: sleep fixo de 1 s. Agora sai assim que o botao volta a ficar
        # desabilitado (o ERP limpou o grid).
        self._esperar_ate(
            lambda: not btn.IsEnabled, limite=2.0, inicial=0.05, maximo=0.25
        )
        self.log.info("Pesquisa anterior limpa.")

    def preencher_filtros(self, form, d: date, fim: Optional[date] = None) -> None:
        """Preenche as datas inicial/final. `fim` ausente = dia unico."""
        checar_aborto()
        self.tratar_dialogos()
        if self.erro_conexao:
            raise ErroERP(
                f"ERP: {self.ultimo_erro_dialogo or 'erro de conexao'}"
            )
        di = self._campo_data(form, "dateEditInicial")
        df = self._campo_data(form, "dateEditFinal")
        ate = fim or d
        self.exigir_foco()

        # Importante: limpa a pesquisa anterior antes de trocar a data
        self.limpar_pesquisa(form)
        checar_aborto()

        # Data Inicial; clicar na Data Final confirma o valor digitado.
        # As esperas entre os campos sao "ate a condicao", nao tempo fixo:
        # quando o ERP ja confirmou, o proximo passo comeca na hora.
        self._digitar_data(di, d)
        self.clicar_em(df, 20, 10, "Data Final")
        self._esperar_ate(
            lambda: self._ler_data_ctrl(di) == d, limite=0.8
        )

        # Data Final
        self._digitar_data(df, ate)
        checar_aborto()

        # Clicar de novo na Data Inicial confirma o valor da Data Final
        self.clicar_em(di, 20, 10, "Data Inicial")
        self._esperar_ate(
            lambda: self._ler_data_ctrl(df) == ate, limite=0.8
        )

        # Situacao (se ja estiver correta, nao mexe)
        self.definir_situacao(form, self.cfg.situacao, self.cfg.situacao_indice)

        # Empresa/filial escolhida no painel (vazio/None = todas).
        try:
            self.definir_empresa(form, self.cfg.empresa_atual)
        except ErroERP:
            raise
        except Exception as exc:
            raise ErroERP(f"Nao consegui aplicar a empresa no filtro: {exc}")

        # Confere os valores antes de pesquisar
        lido_i = self._ler_data(form, "dateEditInicial")
        lido_f = self._ler_data(form, "dateEditFinal")
        if lido_i != d or lido_f != ate:
            # Se um dialogo de conexao/erro abriu durante a digitacao, ele e a
            # causa real; deixa ele falar mais alto que o erro de data.
            self.tratar_dialogos()
            raise ErroERP(
                f"Nao consegui confirmar as datas. Inicial lida={lido_i}, Final lida={lido_f}, esperado={d}..{ate}."
            )
        self.log.info(
            f"Filtros preenchidos: {fmt_date(d)}"
            + (f" a {fmt_date(ate)}" if fim else "")
            + f" | situacao={self.cfg.situacao}"
            + (
                f" | empresa={self.cfg.empresa_atual.rotulo}"
                if self.cfg.empresa_atual is not None
                else ""
            )
        )

    # ---- empresas -------------------------------------------------------
    def _campo_empresa(self, form, timeout: float = 0.2):
        """Localiza o combo "Empresa" da tela do Processamento.

        O nome do AutomationId muda entre versoes do ERP, entao tentamos os
        conhecidos e, por ultimo, procuramos pelo rotulo "Empresa" ao lado.
        Devolve None quando nao encontra (o chamador cai no modo manual).

        `timeout` e quanto esperar pelo controle. A tela do Processamento
        aparece no MDI ANTES de montar os campos: logo depois de abri-la o
        combo ainda nao existe (leva ~1 s para aparecer). Quem vai usar o
        campo deve passar um timeout maior.
        """
        # Tenta primeiro o id que ja funcionou antes, depois os candidatos.
        ids = list(self._ids_campo_empresa)
        for aid in ("lookUpEditEmpresa", "cmbEmpresa", "comboBoxEmpresa",
                    "lookUpEditEmpresas", "comboEmpresa"):
            if aid not in ids:
                ids.append(aid)
        for aid in ids:
            try:
                c = form.ComboBoxControl(AutomationId=aid)
                if c.Exists(timeout):
                    # Guarda o id que funcionou para as proximas chamadas.
                    self._ids_campo_empresa = [aid]
                    return c
            except Exception:
                pass
        # Fallback: qualquer combo cujo rotulo proximo contenha "Empresa".
        try:
            for c in self._combos(form):
                rotulo = self._rotulo_de(form, c)
                if "empresa" in norm_text(rotulo):
                    return c
        except Exception:
            pass
        return None

    def _tela_tem_campos(self, form) -> bool:
        """Checagem BARATA de que a tela ja montou os controles.

        O MDI mostra a janela da tela ANTES de criar os campos, e perguntar
        pelo combo custa o timeout inteiro (~0,6 s por candidato errado)
        quando ele ainda nao existe. Aqui procuramos o cabecalho pela arvore
        rasa: `form.GetChildren()` custa ~4 ms e a segunda camada ~10 ms,
        entao achar um `PaneControl`/`GroupControl` filho ja indica que a
        tela montou (a janela vazia nao tem filhos).
        """
        try:
            if not form.GetChildren():
                return False
            for ch in form.GetChildren():
                if ch.ControlTypeName in (
                    "PaneControl", "GroupControl", "TableControl",
                    "ComboBoxControl",
                ):
                    return True
            return False
        except Exception:
            return True

    def aguardar_tela_pronta(self, form, timeout: float = 15.0) -> bool:
        """Espera os campos da tela do Processamento existirem de verdade.

        O que aparece primeiro no MDI e a JANELA da tela; os combos e botoes
        sao criados logo depois (~1 s). Sem essa espera, quem chama
        `listar_empresas`/`definir_empresa` imediatamente apos abrir a tela
        recebia "nao encontrei o campo Empresa".
        """
        fim = time.time() + timeout
        while time.time() < fim:
            checar_aborto()
            if not self._tela_tem_campos(form):
                time.sleep(0.1)
                continue
            if self._campo_empresa(form, timeout=0.4) is not None:
                return True
            time.sleep(0.1)
        return False

    def _combos(self, form, max_depth: int = 8):
        out = []

        def walk(c, d):
            if d > max_depth:
                return
            for ch in c.GetChildren():
                try:
                    if "ComboBox" in (ch.ControlTypeName or ""):
                        out.append(ch)
                    walk(ch, d + 1)
                except Exception:
                    pass

        walk(form, 0)
        return out

    def _rotulo_de(self, form, ctrl) -> str:
        """Texto do rotulo mais proximo a esquerda do controle."""
        try:
            r = ctrl.BoundingRectangle
            melhor, dist = "", 10 ** 9
            for ch in self._textos(form):
                try:
                    rr = ch.BoundingRectangle
                    if rr.right > r.left + 5 or abs(rr.top - r.top) > 40:
                        continue
                    d = r.left - rr.right
                    if 0 <= d < dist:
                        nome = ch.Name or ""
                        if nome.strip():
                            melhor, dist = nome.strip(), d
                except Exception:
                    pass
            return melhor
        except Exception:
            return ""

    def _textos(self, form, max_depth: int = 8):
        out = []

        def walk(c, d):
            if d > max_depth:
                return
            for ch in c.GetChildren():
                try:
                    if (ch.ControlTypeName or "") in (
                        "TextControl", "LabelControl", "PaneControl"
                    ):
                        out.append(ch)
                    walk(ch, d + 1)
                except Exception:
                    pass

        walk(form, 0)
        return out

    def listar_empresas(self, form) -> tuple[list[dict], str]:
        """Abre o combo de Empresa e le a lista. Devolve (empresas, aviso).

        Cada empresa vira um dict com `codigo`, `nome`, `cnpj` e `texto` (a
        linha inteira, como aparece no ERP).

        Duas estrategias, porque o ERP varia:
          1. UI Automation: percorre os itens do popup (funciona se o ERP
             expuser ListItem/DataItem);
          2. OCR: captura o popup e le linha a linha. O Adaptive Business
             desenha a lista num painel WinForms que NAO expoe o texto dos
             itens (confirmado no ERP real: a arvore para num PaneControl
             vazio), entao o OCR e o caminho que realmente funciona.

        A lista e lida com `_ler_lista_inteira`, que usa a barra de rolagem
        do proprio popup para pular de tela em tela (era uma roda de mouse por
        linha, ~0,9 s cada).
        """
        # A tela aparece no MDI antes de montar os campos: a checagem barata
        # (_tela_tem_campos, ~5 ms) evita gastar ~2,9 s procurando o combo
        # numa janela ainda vazia (cada candidato errado custa ~0,6 s).
        campo = None
        if self._tela_tem_campos(form):
            campo = self._campo_empresa(form, timeout=0.3)
        if campo is None:
            self.aguardar_tela_pronta(form, timeout=8.0)
            campo = self._campo_empresa(form, timeout=0.5)
        if campo is None:
            return [], (
                "Nao encontrei o campo Empresa nesta tela do ERP. "
                "Abra a tela Processamento de DF-e em Lote e tente de novo."
            )
        self.exigir_foco()
        try:
            if self._popup_combo_aberto(form, campo):
                auto.SendKeys("{Esc}")
                self._esperar_ate(
                    lambda: not self._popup_combo_aberto(form, campo),
                    limite=0.5, inicial=0.03, maximo=0.15,
                )
            campo.Click()
            # Antes dormia 1,2 s fixo depois do clique; agora espera a lista
            # abrir de fato (e sai no instante em que ela aparece).
            self._esperar_ate(
                lambda: self._popup_combo_aberto(form, campo),
                limite=2.0, inicial=0.04, maximo=0.2,
            )
        except Exception as exc:
            return [], f"Nao consegui abrir a lista de empresas: {exc}"

        empresas: list[dict] = []
        pasta = LOG_DIR / "dialogos_erp"
        pasta.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        try:
            popup = self._popup_do_combo(form, campo)
            if popup is not None:
                empresas = self._empresas_por_uia(popup)
                if not empresas:
                    empresas = self._ler_lista_inteira(popup, pasta, stamp)
        finally:
            try:
                auto.SendKeys("{Esc}")
                self._esperar_ate(
                    lambda: not self._popup_combo_aberto(form, campo),
                    limite=0.5, inicial=0.03, maximo=0.15,
                )
            except Exception:
                pass
        if not empresas:
            return [], (
                "Abri a lista de empresas, mas nao consegui ler os itens. "
                "Use o codigo manual no painel (ex.: 001)."
            )
        self.log.info(
            f"Empresas encontradas no ERP: {len(empresas)} "
            f"({', '.join(e['codigo'] for e in empresas[:8])}"
            + ("..." if len(empresas) > 8 else "") + ")"
        )
        return empresas, ""

    def _popup_do_combo(self, form, campo):
        """Janela da lista aberta logo abaixo do combo."""
        try:
            r = campo.BoundingRectangle
            for ch in self._win().GetChildren():
                try:
                    rr = ch.BoundingRectangle
                    if (
                        ch.ControlTypeName == "WindowControl"
                        and rr.top >= r.bottom - 30
                        and rr.left >= r.left - 20
                        and (rr.bottom - rr.top) > 40
                    ):
                        return ch
                except Exception:
                    pass
        except Exception:
            pass
        return None

    def _empresas_por_uia(self, popup) -> list[dict]:
        """Le os itens quando o ERP os expoe via UI Automation."""
        empresas: list[dict] = []
        vistas: set[str] = set()
        try:
            itens = self._descendentes_tipo(
                popup, ("DataItemControl", "ListItemControl", "TreeItemControl")
            )
        except Exception:
            itens = []
        for item in itens:
            texto = self._linha_item(item)
            info = self._interpretar_empresa(texto)
            chave = info.get("codigo") or info.get("texto")
            if not chave or chave in vistas:
                continue
            # Descarta cabecalho/linha sem nome util.
            if not info.get("nome") and not info.get("codigo"):
                continue
            vistas.add(chave)
            empresas.append(info)
        return empresas

    # ---- rolagem pelo thumb da lista ------------------------------------
    # O popup de empresas tem uma barra de rolagem de verdade no UI
    # Automation (`ScrollBarControl` com `ThumbControl`). Posicionar o thumb
    # leva a lista direto a QUALQUER posicao; antes era uma roda de mouse por
    # linha (~0,9 s cada).
    #
    # IMPORTANTE: a posicao do thumb muda a cada captura, entao a geometria
    # tem que ser lida de novo ANTES de cada arrasto — usar a antiga faz o
    # press cair fora do thumb e o arrasto nao faz nada.
    def _geometria_scroll_lista(self, popup) -> Optional[dict]:
        """Posicao/tamanho da barra de rolagem da lista (None se nao houver)."""
        try:
            sb = popup.ScrollBarControl(Name="Vertical")
            if not sb.Exists(0.15):
                # Versoes do ERP sem Name: usa a primeira barra vertical.
                sb = popup.ScrollBarControl()
                if not sb.Exists(0.1):
                    return None
            thumb = None
            for c in sb.GetChildren():
                if c.ControlTypeName == "ThumbControl":
                    thumb = c
                    break
            if thumb is None:
                return None
            sr = sb.BoundingRectangle
            tr = thumb.BoundingRectangle
        except Exception:
            return None
        h_thumb = max(1, tr.bottom - tr.top)
        topo, base = sr.top + 21, sr.bottom - 21   # desconta as setas
        return {
            "cx": (sr.left + sr.right) // 2,
            # curso REAL do thumb: do topo do trilho ate o fim (base - altura)
            "topo": topo,
            "curso": max(1, (base - topo) - h_thumb),
            "h_thumb": h_thumb,
            # Fracao da lista visivel de uma vez (indica quantas telas ha).
            "frac_visivel": min(1.0, h_thumb / max(1, base - topo)),
            "y": tr.top,
        }

    @staticmethod
    def _arrastar_thumb(g: dict, fracao: float) -> bool:
        """Leva a barra para `fracao` (0 = topo, 1 = fim) arrastando o thumb."""
        u = ctypes.windll.user32
        fracao = max(0.0, min(1.0, fracao))
        try:
            alvo = g["topo"] + int(g["curso"] * fracao)
            meio = g["h_thumb"] // 2
            atual = g["y"]
            auto.SetCursorPos(g["cx"], atual + meio)
            time.sleep(0.04)
            u.mouse_event(MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
            time.sleep(0.04)
            passo = 10 if alvo > atual else -10
            y = atual
            while (passo > 0 and y < alvo) or (passo < 0 and y > alvo):
                y += passo
                u.SetCursorPos(g["cx"], y + meio)
                time.sleep(0.01)
            u.SetCursorPos(g["cx"], alvo + meio)
            time.sleep(0.05)
            u.mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
            time.sleep(0.12)
            return True
        except Exception:
            try:
                u.mouse_event(MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)
            except Exception:
                pass
            return False

    def _capturar_lista(self, popup, pasta: Path, stamp: str, tag: str) -> Path:
        """Salva uma captura do popup da lista (o arquivo fica no log)."""
        from PIL import ImageGrab

        r = popup.BoundingRectangle
        img = pasta / f"{stamp}_empresas_{tag}.png"
        ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom)).save(img)
        return img

    def _ler_lista_inteira(self, popup, pasta: Path, stamp: str) -> list[dict]:
        """Le todas as empresas da lista, pulando com o thumb da scrollbar.

        Estrategia: posiciona no topo, le uma tela, e avanca quase uma tela
        por vez (uma linha de sobreposicao) ate o fim. Sem a scrollbar cai no
        caminho antigo (roda do mouse + leitura ate repetir).
        """
        try:
            from PIL import ImageGrab
        except Exception as exc:
            self.log.warn(f"PIL indisponivel para o OCR da lista: {exc}")
            return []
        try:
            r = popup.BoundingRectangle
        except Exception:
            return []

        g = self._geometria_scroll_lista(popup)
        if g is None:
            # Sem barra de rolagem a lista cabe inteira na tela: uma captura
            # basta. (Antes caia no caminho da roda do mouse, que gastava
            # ~2,7 s lendo a mesma imagem duas vezes.)
            return self._ler_linhas_da_imagem(
                self._capturar_lista(popup, pasta, stamp, "unica"),
                pasta, stamp, 0,
            ) or self._empresas_por_ocr(popup)

        empresas: list[dict] = []
        vistos: set[str] = set()

        def juntar(novas: list[dict]) -> int:
            n = 0
            for info in novas:
                chave = f"{info.get('codigo') or ''}|{info.get('nome') or ''}"
                if chave.strip("|") == "" or chave in vistos:
                    continue
                vistos.add(chave)
                empresas.append(info)
                n += 1
            return n

        def captura(tag: str) -> list[dict]:
            img = pasta / f"{stamp}_empresas_{tag}.png"
            try:
                ImageGrab.grab(
                    bbox=(r.left, r.top, r.right, r.bottom)
                ).save(img)
            except Exception as exc:
                self.log.warn(f"Nao consegui capturar a lista de empresas: {exc}")
                return []
            return self._ler_linhas_da_imagem(img, pasta, stamp, 0)

        # Topo (um pouco acima, para garantir a primeira linha).
        self._arrastar_thumb(g, -1.0)
        g = self._geometria_scroll_lista(popup)
        if g is None or not self._arrastar_thumb(g, 0.0):
            return self._empresas_por_ocr(popup)
        printadas = captura("0")
        juntar(printadas)
        visiveis = max(1, len(printadas))

        # Quantas telas a lista tem? A fracao visivel diz a proporcao.
        frac = g.get("frac_visivel") or 1.0
        total_estimado = max(visiveis, int(round(visiveis / frac)))
        # Avanca (visiveis - 1) linhas por vez: sobrepoe uma linha para nunca
        # pular empresa, mesmo se a estimativa do total estiver imprecisa.
        passo = max(0.03, (visiveis - 1) / max(1, total_estimado))

        pos = 0.0
        for _ in range(min(_MAX_ROLAGENS_LISTA, 40)):
            pos = min(1.0, pos + passo)
            # Geometria NOVA a cada passo: o thumb mudou de lugar.
            atual = self._geometria_scroll_lista(popup)
            if atual is None:
                break
            if not self._arrastar_thumb(atual, pos):
                break
            juntar(captura(str(round(pos * 100))))
            if pos >= 1.0:
                break
        return empresas

    def _empresas_por_ocr(self, popup) -> list[dict]:
        """Le a lista pela imagem do popup, rolando ate o fim.

        O OCR do Windows agrupa por coluna quando recebe a imagem inteira, e o
        ERP ainda desenha uma grade cujo separador vira "1" no texto. Por isso
        lemos linha a linha. A lista tem barra de rolagem (podem ser dezenas de
        empresas), entao rolamos e lemos de novo ate o conteudo parar de mudar.
        """
        try:
            from PIL import Image, ImageGrab
        except Exception as exc:
            self.log.warn(f"PIL indisponivel para o OCR da lista: {exc}")
            return []
        try:
            r = popup.BoundingRectangle
        except Exception:
            return []
        pasta = LOG_DIR / "dialogos_erp"
        pasta.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        empresas: list[dict] = []
        vistos: set[str] = set()
        assinatura_anterior = None
        # A lista abre já rolada até a empresa selecionada. Volta ao topo,
        # senão as primeiras empresas nunca são lidas.
        self._rolar_lista(r, para_cima=True)
        for passo in range(_MAX_ROLAGENS_LISTA):
            img = pasta / f"{stamp}_empresas_{passo}.png"
            try:
                ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom)).save(img)
            except Exception as exc:
                self.log.warn(f"Nao consegui capturar a lista de empresas: {exc}")
                break
            novas = self._ler_linhas_da_imagem(img, pasta, stamp, passo)
            # Assinatura = texto das linhas; se nao mudou, chegamos ao fim.
            assinatura = tuple(
                (e.get("codigo", ""), e.get("nome", "")) for e in novas
            )
            for pos, info in enumerate(novas):
                chave = f"{info.get('codigo') or ''}|{info.get('nome') or ''}"
                if chave.strip("|") == "" or chave in vistos:
                    continue
                vistos.add(chave)
                empresas.append(info)
                # Aproveita a leitura para gravar a posicao de cada empresa:
                # assim a selecao nao precisa refazer OCR depois.
                try:
                    if info.get("codigo"):
                        self._posicao_empresas[
                            f"{self.cfg.base}|{info['codigo']}"
                        ] = (pos, passo)
                except Exception:
                    pass
            if not novas or assinatura == assinatura_anterior:
                break
            assinatura_anterior = assinatura
            # Rola UM passo de roda por vez: a roda age onde esta o ponteiro e
            # rolagens grandes pulavam linhas entre uma captura e outra.
            if not self._rolar_lista(r, para_cima=False, vezes=1):
                break
        return empresas

    def _rolar_lista(self, r, *, para_cima: bool, vezes: int = 15) -> bool:
        """Rola a lista de empresas com a roda do mouse sobre o popup."""
        try:
            auto.SetCursorPos(r.left + 40, r.top + 40)
            time.sleep(0.05)
            if para_cima:
                auto.WheelUp(wheelTimes=vezes)
            else:
                auto.WheelDown(wheelTimes=vezes)
            time.sleep(0.3)
            return True
        except Exception:
            return False

    def _ler_linhas_da_imagem(
        self, imagem, pasta: Path, stamp: str, passo: int
    ) -> list[dict]:
        """Le as linhas de uma captura da lista.

        Usa UMA chamada de OCR para a imagem inteira (com as posicoes) e agrupa
        os pedacos que estao na mesma altura, montando uma linha por empresa.
        Antes era um OCR por linha: lento e abria uma janela de console cada.
        """
        try:
            from PIL import Image
        except Exception:
            return []
        itens = self._ocr_linhas(str(imagem))
        if not itens:
            return []
        # Agrupa por altura (mesma linha da lista).
        itens.sort(key=lambda i: (i["y"], i["x"]))
        grupos: list[list[dict]] = []
        for item in itens:
            if not grupos:
                grupos.append([item])
                continue
            grupo = grupos[-1]
            centro_grupo = sum(
                i["y"] + i["h"] / 2 for i in grupo
            ) / len(grupo)
            centro_item = item["y"] + item["h"] / 2
            altura = max(i["h"] for i in grupo) or 1
            if abs(centro_item - centro_grupo) <= altura * 0.6:
                grupo.append(item)
            else:
                grupos.append([item])
        linhas: list[dict] = []
        for grupo in grupos:
            grupo.sort(key=lambda i: i["x"])
            texto = " ".join(i["texto"] for i in grupo)
            info = self._interpretar_empresa(texto)
            info["y"] = min(i["y"] for i in grupo)
            info["h"] = max(i["h"] for i in grupo)
            if not _linha_e_empresa(info):
                # A captura pode pegar texto do formulario atras do popup
                # ("Data Inicial", "Modelo de Doc. Fiscal"...).
                continue
            linhas.append(info)
        return linhas

    @staticmethod
    def _faixas_de_texto(imagem, minimo_altura: int = 6) -> list[tuple[int, int]]:
        """Faixas horizontais (y0, y1) da imagem que contem texto."""
        try:
            from PIL import Image
            img = Image.open(imagem).convert("L")
            larg, alt = img.size
            px = img.load()
        except Exception:
            return []
        faixas: list[tuple[int, int]] = []
        inicio = None
        for y in range(alt):
            escuros = 0
            for x in range(0, larg, 2):
                if px[x, y] < 140:
                    escuros += 1
                    if escuros >= 3:
                        break
            tem_texto = escuros >= 3
            if tem_texto and inicio is None:
                inicio = y
            elif not tem_texto and inicio is not None:
                if y - inicio >= minimo_altura:
                    faixas.append((inicio, y))
                inicio = None
        if inicio is not None and alt - inicio >= minimo_altura:
            faixas.append((inicio, alt))
        return faixas

    def _popup_combo_aberto(self, form, campo) -> bool:
        """True se ha uma janela de lista aberta logo abaixo do combo."""
        try:
            r = campo.BoundingRectangle
            for ch in self._win().GetChildren():
                try:
                    rr = ch.BoundingRectangle
                    if (
                        ch.ControlTypeName == "WindowControl"
                        and rr.top >= r.bottom - 5
                        and rr.left >= r.left - 10
                        and (rr.bottom - rr.top) > 40
                    ):
                        return True
                except Exception:
                    pass
        except Exception:
            pass
        return False

    def _itens_popup(self, form, campo):
        """Itens da lista aberta (versao antiga, mantida por compatibilidade)."""
        try:
            popup = self._popup_do_combo(form, campo)
            if popup is None:
                return []
            return self._descendentes_tipo(
                popup, ("DataItemControl", "ListItemControl", "TreeItemControl")
            )
        except Exception:
            return []

    def _descendentes_tipo(self, ctrl, tipos, max_depth: int = 8):
        out = []

        def walk(c, d):
            if d > max_depth:
                return
            for ch in c.GetChildren():
                try:
                    if (ch.ControlTypeName or "") in tipos:
                        out.append(ch)
                except Exception:
                    pass
                walk(ch, d + 1)

        walk(ctrl, 0)
        return out

    def _linha_item(self, item) -> str:
        """Texto de uma linha da lista (concatena as celulas)."""
        partes: list[str] = []
        try:
            nome = (item.Name or "").strip()
            if nome:
                partes.append(nome)
        except Exception:
            pass
        try:
            for ch in item.GetChildren():
                try:
                    nome = (ch.Name or "").strip()
                    if nome and nome not in partes:
                        partes.append(nome)
                except Exception:
                    pass
        except Exception:
            pass
        return " | ".join(partes)

    def _interpretar_empresa(self, texto: str) -> dict:
        """Separa nome / codigo / CNPJ de uma linha da lista do ERP.

        Aceita dois formatos:
          - colunas do UI Automation: "POSTO VILAR | 001 | 15062410000134 | SANTA BRIGIDA"
          - linha do OCR (sem separador): "POSTO VILAR 001 15062410000134 SANTA BRIGIDA"
        """
        limpo = " ".join(str(texto or "").split())
        if not limpo:
            return {"texto": "", "codigo": "", "nome": "", "cnpj": ""}
        cnpj = ""
        # Pega os 14 digitos do CNPJ mesmo quando o OCR cola os vizinhos
        # ("122329170001091" -> "12232917000109").
        m = re.search(r"(\d{14})", limpo)
        if m:
            cnpj = m.group(1)
        codigo = ""
        # O codigo fica entre o nome e o CNPJ (NOME | CODIGO | CNPJ | CIDADE).
        # O OCR cola ruido da linha separadora da grade no fim do numero
        # ("002" vira "0021", "014" vira "0141"), por isso o codigo real e o
        # comeco do numero, nao o fim. O ERP usa codigos de 1 a 4 digitos.
        antes = limpo.split(cnpj)[0] if cnpj else limpo
        achados = list(re.finditer(r"(?<![\d./-])(\d{1,5})(?![\d./-])", antes))
        if achados:
            ultimo = achados[-1]
            bruto = ultimo.group(1)
            nome = antes[:ultimo.start()]
            if len(bruto) <= 3:
                codigo = bruto
            elif len(bruto) == 5 and bruto.startswith("00"):
                codigo = bruto[:3]      # "0021"/"0141": ruido colado no fim
            elif len(bruto) == 4 and bruto.startswith("0"):
                # "0021"/"0141" (OCR colou o "1" da linha da grade).
                codigo = bruto[:3]
            elif len(bruto) == 4:
                codigo = bruto          # ex.: 1001? mantem o de 4 digitos
            else:
                # 5+ digitos: ruido no meio; os 3 primeiros sao o codigo.
                codigo = bruto[:3]
        else:
            nome = antes.strip(" -|") or limpo
        codigo = re.sub(r"\D", "", codigo)
        if codigo.isdigit() and len(codigo) < 3:
            codigo = codigo.zfill(3)
        # Nome: tira ruido de separador/aspas nas pontas.
        nome = re.sub(r"\s*[|]\s*", " ", nome)
        nome = nome.strip(" -|'`\"[]{}")
        return {
            "texto": limpo,
            "codigo": codigo,
            "nome": nome or limpo,
            "cnpj": cnpj,
        }

    def definir_empresa(self, form, empresa: Optional["Empresa"]) -> None:
        """Deixa a empresa escolhida selecionada no filtro do ERP.

        `empresa=None` significa "todas": limpa o filtro, para nao herdar a
        empresa de uma rodada anterior.

        A selecao e por COORDENADA dentro da lista: no ERP real, digitar o
        codigo no combo e dar Enter nao aplica a escolha (o combo exige o
        clique no item). A lista e lida pela mesma rotina do OCR, entao o
        indice de cada linha e conhecido.
        """
        # A tela aparece no MDI antes de montar os campos: a checagem barata
        # (_tela_tem_campos, ~5 ms) evita gastar ~2,9 s procurando o combo
        # numa janela ainda vazia (cada candidato errado custa ~0,6 s).
        campo = None
        if self._tela_tem_campos(form):
            campo = self._campo_empresa(form, timeout=0.3)
        if campo is None:
            self.aguardar_tela_pronta(form, timeout=8.0)
            campo = self._campo_empresa(form, timeout=0.5)
        if empresa is None or not empresa.codigo:
            if campo is None:
                return
            if not self.valor(campo):
                return
            self.log.info("Limpando o filtro de Empresa (todas as empresas).")
            # O combo DevExpress tem um botao "Delete" proprio (o X ao lado);
            # Ctrl+A/Delete no texto NAO limpa o filtro aplicado.
            try:
                for ch in campo.GetChildren():
                    try:
                        if (ch.ControlTypeName == "ButtonControl"
                                and "delete" in norm_text(ch.Name or "")):
                            self.exigir_foco()
                            ch.Click()
                            break
                    except Exception:
                        pass
            except Exception:
                pass
            if self._esperar_ate(
                lambda: not self.valor(campo), limite=0.8, inicial=0.04
            ):
                return
            for _ in range(3):
                self.exigir_foco()
                try:
                    campo.Click()
                    auto.SendKeys("{Ctrl}{A}", waitTime=0.05)
                    auto.SendKeys("{Delete}", waitTime=0.05)
                    auto.SendKeys("{Enter}", waitTime=0.1)
                except Exception:
                    pass
                if self._esperar_ate(
                    lambda: not self.valor(campo), limite=0.8, inicial=0.05
                ):
                    return
            self.log.warn(
                "Nao consegui limpar o filtro de Empresa; confira no ERP."
            )
            return
        if campo is None:
            raise ErroERP(
                "Nao encontrei o campo Empresa na tela do ERP. "
                "Selecione a empresa manualmente antes de continuar."
            )
        if _empresa_confere(self.valor(campo), empresa):
            self.log.info(f"Empresa ja selecionada: {empresa.rotulo}")
            return

        for tentativa in range(1, 4):
            checar_aborto()
            self.exigir_foco()
            try:
                if self._popup_combo_aberto(form, campo):
                    auto.SendKeys("{Esc}")
                # Caminho direto: digitar o nome FILTRA a lista e o Enter
                # aplica. Sem OCR e sem rolar a lista (que tinha dezenas de
                # linhas e chegava a levar 12 s).
                if self._selecionar_empresa_digitando(form, campo, empresa):
                    self.log.info(f"Empresa selecionada: {empresa.rotulo}")
                    return
                # Plano B: localizar na lista (OCR + barra de rolagem).
                alvo = self._indice_empresa_na_lista(form, campo, empresa)
                if alvo is None:
                    raise ErroERP(
                        f"Nao consegui localizar a empresa {empresa.rotulo} na "
                        "lista do ERP. Selecione-a manualmente no campo Empresa "
                        "e rode de novo (ou escolha \"Todas as empresas\")."
                    )
                self._clicar_linha_da_lista(form, campo, alvo)
                # Confirma a escolha pelo valor do campo, sem dormir fixo.
                self._esperar_ate(
                    lambda: _empresa_confere(self.valor(campo), empresa),
                    limite=1.5, inicial=0.05, maximo=0.25,
                )
            except ErroERP:
                raise
            except Exception as exc:
                self.log.warn(
                    f"Tentativa {tentativa} de escolher empresa: {exc}"
                )
                continue
            lido = self.valor(campo)
            if _empresa_confere(lido, empresa):
                self.log.info(f"Empresa selecionada: {empresa.rotulo}")
                return
            self.log.warn(
                f"Tentativa {tentativa}: Empresa ficou {lido!r}, "
                f"esperado {empresa.rotulo!r}."
            )
        raise ErroERP(
            f"Nao consegui selecionar a empresa {empresa.rotulo} no ERP. "
            "Confira se ela aparece na lista e selecione manualmente."
        )

    def _selecionar_empresa_digitando(self, form, campo, empresa: "Empresa") -> bool:
        """Escolhe a empresa escrevendo o nome no combo (filtro do ERP).

        O combo filtra a lista enquanto se escreve — o mesmo que o operador
        faz. O nome reduz a lista a poucas linhas, entao nem e preciso rolar
        nem ler a tela por OCR: basta confirmar que o valor do campo ficou
        igual ao nome da empresa.

        Escreve por `ValuePattern.SetValue` (uma chamada, ~0,5 s) em vez de
        teclar letra por letra (~1 s) e NAO usa o botao Delete do combo: com
        o combo aberto, ele sai da tela. Ordem que funciona:

          1. clique no combo (abre a lista);
          2. Ctrl+A + Delete (limpa o texto, sem fechar a lista);
          3. escreve o nome;
          4. Enter aplica a linha filtrada.

        Devolve True quando o campo passou a mostrar a empresa desejada.
        """
        nome = " ".join(str(empresa.nome or "").split())
        codigo = str(empresa.codigo or "").strip()
        # O nome costuma bastar; se houver nomes parecidos, "nome + codigo"
        # desempata (a linha mostra os dois).
        tentativas = [nome]
        if codigo:
            tentativas.append(f"{nome} {codigo}")

        for termo in tentativas:
            if not termo:
                continue
            try:
                if not self._popup_combo_aberto(form, campo):
                    campo.Click()
                    self._esperar_ate(
                        lambda: self._popup_do_combo(form, campo) is not None,
                        limite=1.5, inicial=0.04, maximo=0.15,
                    )
                # Limpa o texto sem sair da lista.
                auto.SendKeys("{Ctrl}a", waitTime=0.05)
                auto.SendKeys("{Delete}", waitTime=0.05)
                # Escreve de uma vez (SetValue filtra igual a digitacao).
                vp = campo.GetValuePattern()
                if vp is not None:
                    vp.SetValue(termo)
                else:
                    auto.SendKeys(termo, interval=0.03)
                # A lista filtra enquanto escreve: deixa o ERP processar.
                time.sleep(0.28)
                auto.SendKeys("{Enter}", waitTime=0.1)
                if self._esperar_ate(
                    lambda: _empresa_confere(self.valor(campo), empresa),
                    limite=1.2, inicial=0.05, maximo=0.2,
                ):
                    return True
                if self._popup_combo_aberto(form, campo):
                    auto.SendKeys("{Esc}")
            except Exception as exc:
                self.log.warn(
                    f"Selecao por nome de empresa falhou ({termo!r}): {exc}"
                )
                continue
        return False

    def _indice_empresa_na_lista(
        self, form, campo, empresa: "Empresa"
    ) -> Optional[tuple[int, float]]:
        """Descobre a linha da empresa e em que posicao da lista ela aparece.

        Devolve (indice_na_tela, posicao) ou None. `posicao` e a fracao da
        barra de rolagem onde a linha aparece (0 = topo, 1 = fim); com ela a
        selecao vai DIRETO ao ponto certo, sem rolar tela por tela.

        Se a empresa ja foi localizada antes nesta sessao
        (`self._posicao_empresas`), usa a posicao conhecida e NAO faz OCR de
        novo — e isso que deixa a segunda rodada (e as abas seguintes) rapidas.
        """
        chave = self._chave_posicao_empresa(empresa)
        if chave in self._posicao_empresas:
            indice, posicao = self._posicao_empresas[chave]
            return indice, posicao, -1
        if not self._popup_combo_aberto(form, campo):
            campo.Click()
            self._esperar_ate(
                lambda: self._popup_do_combo(form, campo) is not None,
                limite=2.0, inicial=0.03, maximo=0.12,
            )
        popup = self._popup_do_combo(form, campo)
        if popup is None:
            return None
        try:
            r = popup.BoundingRectangle
            from PIL import Image, ImageGrab
        except Exception:
            return None
        pasta = LOG_DIR / "dialogos_erp"
        pasta.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")

        geo = self._geometria_scroll_lista(popup)
        if geo is None:
            # Sem barra de rolagem: caminho antigo (roda do mouse).
            self._topo_da_lista(r)
            for rolagem in range(_MAX_ROLAGENS_LISTA):
                img = pasta / f"{stamp}_busca_{rolagem}.png"
                try:
                    ImageGrab.grab(
                        bbox=(r.left, r.top, r.right, r.bottom)
                    ).save(img)
                except Exception:
                    return None
                linhas = self._ler_linhas_da_imagem(img, pasta, stamp, rolagem)
                for indice, info in enumerate(linhas):
                    alvo = f"{info.get('codigo', '')} {info.get('nome', '')}".strip()
                    if _empresa_confere(alvo, empresa):
                        self._posicao_empresas[chave] = (indice, -1)
                        return indice, -1, int(info.get("y") or -1)
                if not linhas or not self._rolar_lista(
                    r, para_cima=False, vezes=1
                ):
                    break
            return None

        # Com a barra: pula direto ao topo e percorre as telas pelo thumb.
        if not self._arrastar_thumb(geo, 0.0):
            return None
        geo = self._geometria_scroll_lista(popup) or geo
        frac = geo.get("frac_visivel") or 1.0
        passo = max(0.05, 1.0 - frac)
        pos = 0.0
        for _ in range(min(_MAX_ROLAGENS_LISTA, 40)):
            img = pasta / f"{stamp}_busca_{round(pos * 100)}.png"
            try:
                ImageGrab.grab(
                    bbox=(r.left, r.top, r.right, r.bottom)
                ).save(img)
            except Exception:
                return None
            linhas = self._ler_linhas_da_imagem(img, pasta, stamp, 0)
            for indice, info in enumerate(linhas):
                alvo = f"{info.get('codigo', '')} {info.get('nome', '')}".strip()
                if _empresa_confere(alvo, empresa):
                    self._posicao_empresas[chave] = (indice, pos)
                    return indice, pos, int(info.get("y") or -1)
            if pos >= 1.0:
                break
            pos = min(1.0, pos + passo)
            atual = self._geometria_scroll_lista(popup)
            if atual is None or not self._arrastar_thumb(atual, pos):
                break
        return None

    def _chave_posicao_empresa(self, empresa: "Empresa") -> str:
        """Chave do cache de posicoes (depende da instancia e da empresa)."""
        return f"{self.cfg.base}|{empresa.codigo}"

    def _topo_da_lista(self, r) -> None:
        """Leva a lista aberta para a primeira linha (roda do mouse).

        Nao usa Home/End: no combo DevExpress essas teclas podem mover a
        selecao em vez de rolar. A roda sobe de uma vez (a lista tem poucas
        linhas visiveis) e a pausa e curta.
        """
        try:
            auto.SetCursorPos(r.left + 40, r.top + 40)
            time.sleep(0.05)
            auto.WheelUp(wheelTimes=20)
            time.sleep(0.2)
        except Exception:
            pass

    def _clicar_linha_da_lista(
        self, form, campo, alvo: tuple[int, float, int]
    ) -> None:
        """Abre a lista, vai ate a tela certa e clica na linha.

        `alvo` = (indice, posicao, y_lido). `posicao` e a fracao da barra de
        rolagem onde a linha aparece (o thumb pula direto ate la; `-1` = topo,
        usado no caminho antigo). O `y_lido` vem do OCR da busca e e o mais
        confiavel: clicar nele e a mesma linha que foi conferida.
        """
        indice, posicao, y_lido = alvo
        if not self._popup_combo_aberto(form, campo):
            campo.Click()
            # Espera o popup aparecer em vez de dormir 1,2 s fixos.
            self._esperar_ate(
                lambda: self._popup_do_combo(form, campo) is not None,
                limite=2.0, inicial=0.05, maximo=0.2,
            )
        popup = self._popup_do_combo(form, campo)
        if popup is None:
            raise ErroERP("A lista de empresas nao esta aberta.")
        try:
            from PIL import Image, ImageGrab
        except Exception as exc:
            raise ErroERP(f"PIL indisponivel para clicar na lista: {exc}")
        r = popup.BoundingRectangle
        pasta = LOG_DIR / "dialogos_erp"
        pasta.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if posicao is None or posicao < 0:
            # Caminho antigo (sem barra de rolagem): topo + roda do mouse.
            self._topo_da_lista(r)
            for _ in range(int(max(0, posicao or 0))):
                if not self._rolar_lista(r, para_cima=False, vezes=1):
                    break
        else:
            geo = self._geometria_scroll_lista(popup)
            if geo is not None:
                # Direto ao ponto: ~100 ms em vez de uma roda por tela.
                self._arrastar_thumb(geo, posicao)
        img = pasta / f"{stamp}_clique.png"
        ImageGrab.grab(bbox=(r.left, r.top, r.right, r.bottom)).save(img)
        # Para clicar so precisamos da ALTURA da linha: a deteccao de faixas
        # por pixels e muito mais rapida que OCR (que so serve para ler texto).
        # Antes o clique relia a tela toda por OCR a cada vez.
        y_clique = -1
        if y_lido and y_lido > 0:
            y_clique = int(y_lido)
        if y_clique < 0:
            faixas = self._faixas_de_texto(img)
            if indice >= len(faixas):
                raise ErroERP(
                    f"A lista mostrou {len(faixas)} linha(s) na tela; "
                    f"a empresa estava na linha {indice + 1}."
                )
            y0, y1 = faixas[indice]
            y_clique = (y0 + y1) // 2
        auto.Click(r.left + 20, r.top + y_clique)

    def _popup_situacao_aberto(self, form) -> bool:
        """O dropdown do DevExpress e uma janela filha logo abaixo do combo."""
        try:
            sit = form.ComboBoxControl(AutomationId="lookUpEditSituacao")
            r = sit.BoundingRectangle
            for ch in self._win().GetChildren():
                try:
                    rr = ch.BoundingRectangle
                    if (
                        ch.ControlTypeName == "WindowControl"
                        and rr.top >= r.bottom - 5
                        and rr.left >= r.left - 10
                        and rr.right <= r.right + 200
                        and (rr.bottom - rr.top) > 50
                    ):
                        return True
                except Exception:
                    pass
        except Exception:
            pass
        return False

    def definir_situacao(self, form, nome: str, indice: int) -> None:
        sit = form.ComboBoxControl(AutomationId="lookUpEditSituacao")
        atual = self.valor(sit)
        if norm_text(atual) == norm_text(nome):
            return
        self.log.info(f"Ajustando Situacao: {atual!r} -> {nome!r}")
        for tentativa in range(1, 4):
            checar_aborto()
            self.exigir_foco()
            if self._popup_situacao_aberto(form):
                auto.SendKeys("{Esc}")
                # Sai do popup assim que ele sumir (era 0,4 s fixo).
                self._esperar_ate(
                    lambda: not self._popup_situacao_aberto(form),
                    limite=0.6, inicial=0.03,
                )
            sit.Click()
            # Espera o popup ABRIR em vez de dormir 0,8 s.
            if not self._esperar_ate(
                lambda: self._popup_situacao_aberto(form),
                limite=1.2, inicial=0.04, maximo=0.15,
            ):
                sit.Click()
                self._esperar_ate(
                    lambda: self._popup_situacao_aberto(form),
                    limite=1.2, inicial=0.04, maximo=0.15,
                )
            auto.SendKeys("{Home}", waitTime=0.08)
            for _ in range(indice):
                auto.SendKeys("{Down}", waitTime=0.04)
            auto.SendKeys("{Enter}", waitTime=0.1)
            # Confirma a escolha em vez de dormir 0,8 s.
            if self._esperar_ate(
                lambda: norm_text(self.valor(sit)) == norm_text(nome),
                limite=1.5, inicial=0.05, maximo=0.25,
            ):
                return
            atual = self.valor(sit)
            self.log.warn(f"Tentativa {tentativa}: Situacao ficou {atual!r}.")
        raise ErroERP(
            f"Nao consegui selecionar a Situacao '{nome}'. "
            "Confira a ordem da lista no ERP e ajuste 'situacao_indice' no config.json."
        )

    # ---- pesquisa / marcacao ------------------------------------------
    def validar_datas(self, form, d: date) -> None:
        i = self._ler_data(form, "dateEditInicial")
        f = self._ler_data(form, "dateEditFinal")
        if i is None or f is None:
            raise ErroERP("Nao consegui ler as datas depois da pesquisa.")
        if i > f:
            raise ErroERP(
                f"Datas invertidas: inicial={fmt_date(i)} > final={fmt_date(f)}."
            )
        if i != d or f != d:
            raise ErroERP(
                f"Datas nao conferem: inicial={fmt_date(i)}, "
                f"final={fmt_date(f)}, esperado={fmt_date(d)}."
            )

    def conexao_servidor_ativa(self, porta: Optional[int] = None) -> Optional[bool]:
        """True/False se o processo do ERP tem conexao TCP estabelecida na porta."""
        porta = int(porta or getattr(self.cfg, "erp_porta", 7459))
        if not self.pid:
            return None
        try:
            out = subprocess.check_output(
                ["netstat", "-ano", "-p", "tcp"],
                text=True, errors="replace", timeout=5,
            )
        except Exception as exc:
            self.log.warn(f"Nao consegui checar a conexao do ERP: {exc}")
            return None
        estados = {"ESTABLISHED", "ESTABELECIDO"}
        for line in out.splitlines():
            parts = line.split()
            if len(parts) < 5 or parts[0].upper() != "TCP":
                continue
            if parts[3].upper() not in estados:
                continue
            remote, pid = parts[2], parts[4]
            if pid == str(self.pid) and remote.endswith(f":{porta}"):
                return True
        return False

    def _pesquisa_terminou(self, form) -> bool:
        """True quando o ERP ja terminou de pesquisar/carregar o grid.

        O `espera_pesquisa` e um tempo MINIMO de respiro, nao um sleep cego:
        enquanto os indicadores do ERP disserem que a consulta roda, continua
        esperando (ate `timeout_pesquisa`). Quando o ERP ja terminou, volta na
        hora — antes dormia os 2,5 s inteiros mesmo com a pesquisa pronta.
        """
        try:
            # "Pesquisar" fica desabilitado enquanto a consulta roda no ERP.
            btn = form.ButtonControl(AutomationId="btnPesquisar")
            if btn.Exists(0.2) and not btn.IsEnabled:
                return False
        except Exception:
            pass
        try:
            # Enquanto processa, o botao Abortar fica habilitado.
            if self.abortar_disponivel(form):
                return False
        except Exception:
            pass
        return True

    def abortar_disponivel(self, form) -> bool:
        """True quando o 'Abortar Processamento' esta habilitado (ERP ocupado)."""
        try:
            ab = form.ButtonControl(AutomationId="btnAbortar")
            return bool(ab.Exists(0.15) and ab.IsEnabled)
        except Exception:
            return False

    def aguardar_pesquisa(self, form, d: Optional[date] = None) -> None:
        """Espera a pesquisa terminar, com limite e abortavel.

        Primeiro respeita `espera_pesquisa` (respiro minimo), depois observa os
        indicadores do ERP ate `timeout_pesquisa`. Se estourar, levanta ErroERP
        em vez de seguir com um grid incompleto — o dia fica FALHA e volta.
        """
        inicio = time.time()
        espera = max(0.0, float(self.cfg.espera_pesquisa))
        limite = max(espera, float(getattr(self.cfg, "timeout_pesquisa", 600) or 600))
        ultimo_aviso = inicio
        # Antes: dormia `espera_pesquisa` inteiro (2,5 s) antes da primeira
        # leitura, mesmo com a pesquisa ja concluida (caso de um dia so). Agora
        # consulta de imediato e respeita a espera apenas como tempo MINIMO
        # enquanto os indicadores disserem que ainda esta processando.
        # Na pratica: um dia pronto sai em ~0,3 s em vez de 2,5 s.
        intervalo = 0.15
        while time.time() - inicio < limite:
            checar_aborto()
            terminou = self._pesquisa_terminou(form)
            if terminou and time.time() - inicio >= min(espera, 0.6):
                decorrido = time.time() - inicio
                if decorrido > espera + 5:
                    self.log.info(
                        f"Pesquisa levou {human_duration(decorrido)} (periodo grande)."
                    )
                return
            agora = time.time()
            if agora - ultimo_aviso >= 30:
                self.sinal_pesquisa_lenta(decorrido=agora - inicio, limite=limite)
                ultimo_aviso = agora
            time.sleep(intervalo)
            # depois do primeiro ciclo, afrouxa (nao precisa ser tao agressivo)
            intervalo = min(0.9, intervalo + 0.12)
        msg = (
            f"a pesquisa no ERP nao terminou em {human_duration(limite)} "
            "(periodo grande demais ou ERP travado)"
        )
        self.log.error(msg)
        raise ErroERP(msg)

    def sinal_pesquisa_lenta(self, decorrido: float, limite: float) -> None:
        """Avisa no log e no painel que a pesquisa esta demorando."""
        texto = (
            f"Pesquisando... {human_duration(decorrido)} "
            f"(limite {human_duration(limite)})"
        )
        try:
            self.log.info(texto)
        except Exception:
            pass
        sinal_painel("erp", texto)

    def recuperar_sessao(self, tentativas: int = 1) -> bool:
        """Desativado de proposito.

        A senha do ERP e dinamica e nao da para relogar pela automacao. E,
        pelos logs, o Session NotFound vem de uma QUEDA DE CONEXAO com o
        servidor (antes dele aparecem "No connection available" e "Nao foi
        possivel conectar ao Servidor"), nao de expiracao por tempo. Por isso a
        rodada para e o operador refaz o login.
        """
        return False

    def aguardar_reconexao(
        self,
        espera: float = 90.0,
        log: Optional["Log"] = None,
    ) -> bool:
        """Espera o ERP recuperar a conexao com o servidor (sem relogar).

        As quedas registradas no log do ERP sao do canal RPC
        ("SuperChannelTimeoutException" / "No connection available"). Quando a
        rede volta, o proprio ERP restabelece o canal sozinho e a sessao segue
        valida -- o que faltava era ESPERAR e refazer a pesquisa em vez de
        encerrar a rodada na hora. Devolve True se voltou, False se estourou.
        """
        limite = max(0.0, float(espera))
        inicio = time.time()
        while True:
            checar_aborto()
            try:
                ativa = self.conexao_servidor_ativa()
            except Exception:
                ativa = None
            if ativa is True:
                if log is not None:
                    log.info(
                        "ERP voltou a responder (conexao com o servidor "
                        f"restabelecida em {human_duration(time.time() - inicio)})."
                    )
                sinal_painel("erp", "ERP reconectado; refazendo a pesquisa")
                return True
            if time.time() - inicio >= limite:
                if log is not None:
                    log.warn(
                        "O ERP nao reconectou em "
                        f"{human_duration(limite)}; a rodada vai parar."
                    )
                return False
            restante = limite - (time.time() - inicio)
            sinal_painel(
                "erp",
                f"aguardando o ERP reconectar ({human_duration(restante)})",
            )
            _esperar_abortavel(min(10.0, restante))

    def _fechar_dialogos_erro(self) -> int:
        """Fecha dialogos de erro abertos (Erro/Exception) sem tratar nada."""
        n = 0
        for hwnd, titulo in self._dialogos_mensagem():
            try:
                dlg = auto.ControlFromHandle(hwnd)
                texto = self._texto_dialogo(dlg)
                nt = norm_text(titulo + " " + texto)
                if "erro" in nt or "exception" in nt or erro_sessao_texto(nt):
                    self._fechar_dialogo_ok(dlg, hwnd)
                    n += 1
            except Exception:
                continue
        return n

    def pesquisar(self, form, d: Optional[date] = None) -> None:
        checar_aborto()
        self.aviso_sem_documentos = False
        self.erro_sessao = False
        self._log_offset = self.log_offset()
        btn = form.ButtonControl(AutomationId="btnPesquisar")
        self.clicar(btn, "Pesquisar")
        self.log.info("Pesquisando...")
        # Espera de verdade: um dia e rapido, um periodo grande pode levar
        # minutos. Nao segue em frente com o grid ainda carregando.
        self.aguardar_pesquisa(form, d)
        # Fecha o "Atencao: nao foram encontrados documentos..." e sinaliza.
        self.tratar_dialogos()
        if self.erro_sessao:
            raise ErroSessaoERP(
                "A sessao do ERP expirou durante a pesquisa "
                "(Session could not be found)."
            )
        if self.log_path:
            msg = self.erro_conexao_log(self.ler_log_novo(self._log_offset))
            if msg:
                self.erro_conexao = True
                self.ultimo_erro_dialogo = msg
                self.log.error(f"ERP log: {msg}")
                self._catalogo_dialogo("Log BackOffice", msg, "erro de pesquisa")
                raise ErroERP(f"ERP: {msg}")
        if d is not None:
            self.validar_datas(form, d)
        checar_aborto()

    def desmarcar_todos(self, form) -> None:
        try:
            btn = form.ButtonControl(AutomationId="btnDesmarcarTodos")
            if btn.IsEnabled:
                self.clicar(btn, "Desmarcar Todos")
                time.sleep(0.5)
        except Exception:
            pass

    def marcados(self, form) -> tuple[int, str]:
        spin = form.SpinnerControl(AutomationId="spinEditMarcados")
        soma = form.EditControl(AutomationId="calcEditTotalMarcados")
        return safe_int(self.valor(spin)), self.valor(soma)

    def confirmar_sem_registros(
        self,
        form,
        marcados: int,
        timeout: float = 25.0,
        minimo_leituras: int = 3,
    ) -> tuple[bool, str]:
        """Confirma que o dia realmente nao tem registros.

        O `marcar_todos` pode devolver 0 enquanto o grid do ERP ainda esta
        carregando (com varias abas o ERP fica lento). Aceitar esse 0 marcava o
        dia como SEM REGISTROS e o descartava para sempre. Aqui, antes de
        aceitar, relemos o contador varias vezes e esperamos ele estabilizar em
        zero. Devolve (confiavel, motivo); se nao der para confirmar, False.
        """
        if marcados > 0:
            return True, f"marcados={marcados}"
        # Sessao/canal caido: o 0 e do erro, nao do dia.
        if getattr(self, "erro_sessao", False):
            return False, "o ERP perdeu a conexao com o servidor (Session could not be found)"
        # Se a pesquisa ainda estiver rodando, espera antes de olhar o zero:
        # senao o 0 e do grid vazio, nao do dia sem registros.
        try:
            self.aguardar_pesquisa(form)
        except ErroERP:
            raise
        except Exception:
            pass
        # O aviso do ERP ("nao foram encontrados documentos") e um bom sinal,
        # mas o flag e compartilhado pelas abas: usa-lo como prova unica ja
        # marcou dia errado. Agora ele nunca encurta a confirmacao; so evita
        # reclicar "Marcar Todos" quando ja sabemos que o grid esta vazio.
        alvo = max(1, int(minimo_leituras))
        inicio = time.time()
        zeros = 0
        leituras = 0
        ultimo = -1
        while time.time() - inicio < timeout:
            checar_aborto()
            time.sleep(max(0.5, float(self.cfg.intervalo_amostragem)))
            try:
                n, _soma = self.marcados(form)
            except Exception:
                continue
            leituras += 1
            ultimo = n
            if n > 0:
                # Apareceu registro: o 0 anterior era grid carregando.
                self.log.warn(
                    f"Contador do ERP mudou de 0 para {n}; o 0 anterior nao "
                    "era confiavel (grid ainda carregando)."
                )
                return False, f"0 instavel (virou {n})"
            zeros += 1
            if zeros < alvo:
                try:
                    self.tratar_dialogos()
                except ErroERP:
                    raise
                except Exception:
                    pass
                # Sempre tenta marcar de novo: o aviso "nao foram encontrados
                # documentos" pode ser de outra aba (flag compartilhado) e nao
                # pode impedir esta aba de marcar os registros dela.
                try:
                    btn = form.ButtonControl(AutomationId="btnMarcarTodos")
                    if btn.Exists(0.3) and btn.IsEnabled:
                        self.clicar(btn, "Marcar Todos (conferindo)")
                except Exception:
                    pass
                continue
            # Ja releu zero o bastante: confirma, desde que o ERP esteja
            # respondendo e a conexao com o servidor esteja ativa.
            if getattr(self.cfg, "verificar_conexao", True):
                try:
                    ativa = self.conexao_servidor_ativa()
                except Exception:
                    ativa = None
                if ativa is False:
                    return False, "sem conexao TCP com o servidor"
            if self.log_path:
                try:
                    msg = self.erro_conexao_log(self.ler_log_novo(self.log_offset()))
                    if msg:
                        return False, f"erro no log do ERP: {msg}"
                except Exception:
                    pass
            return True, f"releu zero {zeros}x em {leituras} leitura(s)"
        return False, f"nao consegui confirmar o zero (ultima leitura={ultimo})"


    def marcar_todos(self, form) -> tuple[int, str]:
        checar_aborto()
        self.tratar_dialogos()
        if self.aviso_sem_documentos:
            self.log.info("ERP: nenhum documento para esta pesquisa; nada a marcar.")
            return 0, ""
        # se sobrou marcacao de uma pesquisa anterior, limpa
        n, _ = self.marcados(form)
        if n:
            self.desmarcar_todos(form)
        btn = form.ButtonControl(AutomationId="btnMarcarTodos")
        self.clicar(btn, "Marcar Todos")
        n = 0
        # A espera aqui e curta de proposito: quem decide se um 0 e verdade e
        # `confirmar_sem_registros` (releitura + evidencia de staging/manifesto).
        # Ainda assim, com o ERP lento (varias abas), tentamos marcar mais
        # vezes antes de devolver 0.
        for tentativa in range(1, 7):
            checar_aborto()
            time.sleep(0.8 + 0.4 * (tentativa - 1))
            n, soma = self.marcados(form)
            if n > 0:
                return n, soma
            self.tratar_dialogos()
            if self.aviso_sem_documentos:
                self.log.info("ERP: nenhum documento para esta pesquisa; nada a marcar.")
                return 0, ""
            # a pesquisa pode ter demorado; tenta marcar de novo
            self.clicar(btn, "Marcar Todos")
        n, soma = self.marcados(form)
        if n == 0:
            self.log.warn(
                "Marcar Todos continuou em 0 apos varias tentativas; "
                "vou confirmar antes de tratar o dia como sem registros."
            )
        return n, soma

    # ---- salvar --------------------------------------------------------
    def _aguardar_dialogo_pasta(self, antes: set[int], timeout: float = 25.0):
        fim = time.time() + timeout
        while time.time() < fim:
            checar_aborto()
            for hwnd, pid, cls, titulo in self.enum_windows():
                if hwnd in antes:
                    continue
                nt = norm_text(titulo)
                if cls == "#32770" and (
                    "selecionar pasta" in nt or "select folder" in nt or "pasta" in nt
                ):
                    return hwnd, pid, titulo
            time.sleep(0.25)
        return None

    def _achar_botao(self, dlg, nomes: list[str], ids: list[str]):
        for aid in ids:
            try:
                b = dlg.ButtonControl(AutomationId=aid)
                if b.Exists(0.3):
                    return b
            except Exception:
                pass
        for nome in nomes:
            try:
                b = dlg.ButtonControl(Name=nome)
                if b.Exists(0.3):
                    return b
            except Exception:
                pass
        return None

    def _cancelar_dialogo(self, dlg) -> None:
        btn = self._achar_botao(
            dlg, ["Cancelar", "Cancel", "Fechar", "Close"], ["2"]
        )
        if btn is not None:
            btn.Click()
        else:
            auto.SendKeys("{Esc}")

    def _definir_pasta_dialogo(self, dlg, dlg_hwnd: int, pasta: Path, confirmar: bool = True) -> None:
        # Garante que o seletor de pasta esta em primeiro plano
        if not self.trazer_para_frente(dlg_hwnd):
            raise ErroERP("Nao consegui trazer o seletor de pasta para o primeiro plano.")
        # Campo "Pasta:" do seletor de pastas do Windows
        edit = None
        for aid in ("1152",):
            try:
                edit = dlg.EditControl(AutomationId=aid)
                if edit.Exists(0.2):
                    break
            except Exception:
                edit = None
        if edit is None:
            # fallback: primeiro Edit visivel que nao seja coluna da lista
            try:
                for ch in dlg.GetChildren():
                    if ch.ControlTypeName == "EditControl":
                        edit = ch
                        break
            except Exception:
                pass
        if edit is not None:
            alvo = norm_text(pasta.name)
            atual = norm_text(self.valor(edit))
            # Caso normal: o seletor ja abre na pasta configurada.
            if alvo not in atual:
                definiu = False
                # 1) tenta ValuePattern (mais confiavel, se permitido)
                try:
                    vp = edit.GetValuePattern()
                    if vp is not None and not vp.IsReadOnly:
                        vp.SetValue(str(pasta))
                        definiu = True
                except Exception:
                    definiu = False
                # 2) teclado: Home, Shift+End, Delete e digita
                if not definiu:
                    edit.Click()
                    auto.SendKeys("{Home}", waitTime=0.08)
                    auto.SendKeys("{Shift}{End}", waitTime=0.08)   # seleciona tudo
                    auto.SendKeys("{Delete}", waitTime=0.08)  # limpa
                    self.digitar_texto(str(pasta))
                    # Confirma pelo valor do campo, sem sleep fixo.
                    self._esperar_ate(
                        lambda: alvo in norm_text(self.valor(edit)),
                        limite=1.0, inicial=0.04, maximo=0.2,
                    )
                auto.SendKeys("{Enter}", waitTime=0.3)
                # Espera o dialogo fechar em vez de dormir 0,8 s.
                self._esperar_ate(
                    lambda: not auto.ControlFromHandle(
                        int(dlg.NativeWindowHandle)
                    ).Exists(0.1),
                    limite=2.0, inicial=0.06, maximo=0.3,
                )
                self.log.info(f"Pasta informada no dialogo: {pasta}")
            else:
                self.log.info(f"Seletor ja esta na pasta: {pasta}")

            # Confere o campo antes de confirmar
            conferido = norm_text(self.valor(edit))
            if conferido and alvo not in conferido and norm_text(str(pasta)) not in conferido:
                self._cancelar_dialogo(dlg)
                raise ErroERP(
                    "Nao consegui confirmar a pasta no seletor "
                    f"(campo ficou {self.valor(edit)!r}). Nada foi salvo."
                )

        btn = self._achar_botao(
            dlg,
            ["Selecionar pasta", "Selecionar Pasta", "Select Folder", "OK"],
            ["1", "CommandButton_1"],
        )
        if btn is None:
            raise ErroERP("Nao achei o botao 'Selecionar pasta' no dialogo.")
        time.sleep(0.3)
        if confirmar:
            btn.Click()
            return
        # modo de teste: cancela o dialogo sem salvar
        self._cancelar_dialogo(dlg)

    def abortar_salvamento(self, form, esperar: float = 20.0) -> bool:
        """Clica em 'Abortar Processamento' e confirma o dialogo 'Confirmacao'."""
        sinal_painel("erp", "abortando processamento")
        try:
            btn = form.ButtonControl(AutomationId="btnAbortar")
            if not btn.Exists(0.5) or not btn.IsEnabled:
                return False
            self.log.warn("Abortando o processamento no ERP...")
            self.clicar(btn, "Abortar Processamento")
        except Exception as exc:
            self.log.warn(f"Nao consegui clicar em Abortar: {exc}")
            return False

        # O ERP pode reabrir a confirmacao mais de uma vez (uma por aba/thread).
        # Fechar no X cancelaria o aborto, entao insiste no Sim ate nao aparecer.
        confirmou = False
        fim_conf = time.time() + 12
        while time.time() < fim_conf:
            if self.confirmar_dialogo_sim("confirma", 2):
                confirmou = True
                time.sleep(0.4)
                continue
            break
        if not confirmou:
            self.log.warn("Dialogo de confirmacao do aborto nao apareceu.")

        fim = time.time() + esperar
        while time.time() < fim:
            time.sleep(0.5)
            # Se reaparecer a confirmacao durante a espera, responde Sim.
            if self.confirmar_dialogo_sim("confirma", 0.3):
                confirmou = True
                continue
            try:
                f = auto.ControlFromHandle(int(form.NativeWindowHandle))
                nome = f.ButtonControl(AutomationId="btnSalvarXml").Name or ""
                if not nome.startswith("Salvando"):
                    return True
            except Exception:
                pass
        return confirmou

    def _aguardar_salvamento(
        self,
        form,
        timeout: int,
        log_cb: Callable[[str], None],
        pasta: Optional[Path] = None,
        esperado: int = 0,
    ) -> None:
        hwnd_form = int(form.NativeWindowHandle)
        inicio = time.time()
        ultimo_log = 0.0
        ultimo_progresso = time.time()
        ultimo_restante: Optional[int] = None
        ultimo_abortar: Optional[bool] = None
        ultimo_nome = ""
        amostra: Optional[tuple[int, int]] = None
        ultima_amostra_em = 0.0
        hung_desde: Optional[float] = None
        # Timeout transitorio do canal RPC: tolera alguns seguidos antes de
        # tratar como conexao perdida (igual ao modo com varias abas).
        timeouts_seguidos = 0
        timeout_desde: Optional[float] = None
        limite_silencio = limite_sem_progresso(self.cfg, False)
        limite_silencio_erp = limite_sem_progresso(self.cfg, True)
        intervalo = max(1.0, float(self.cfg.intervalo_amostragem))
        console_mostrado = False
        sinalizado = False
        log_offset = self.log_offset() if self.log_path else 0

        while time.time() - inicio < timeout:
            checar_aborto()
            time.sleep(intervalo)
            try:
                # Janela de pesquisa/duplicata ou mensagem do ERP.
                self.tratar_dialogos()
            except ErroERP:
                raise
            except Exception:
                pass

            # O log do ERP mostra cada documento salvo e o erro real da conexao.
            # Serve de heartbeat quando a UI do DevExpress congela.
            if self.log_path:
                try:
                    novas = self.ler_log_novo(log_offset)
                    if novas:
                        log_offset = self.log_offset()
                        for linha in novas:
                            nl = norm_text(linha)
                            if (
                                "documento selecionado" in nl
                                or "documentos sem resultado" in nl
                                or "atualizando grid" in nl
                            ):
                                ultimo_progresso = time.time()
                                # Voltou a gravar: o canal esta vivo de novo.
                                timeouts_seguidos = 0
                                timeout_desde = None
                        msg = self.erro_conexao_salvamento(novas)
                        if msg:
                            msg_nl = norm_text(msg)
                            self.ultimo_erro_dialogo = msg
                            if erro_conexao_transitoria(msg_nl) or not \
                                    erro_sessao_sem_timeout(msg_nl):
                                # Timeout/aviso de canal: o ERP costuma retomar
                                # sozinho. Nao aborta na hora; espera voltar a
                                # gravar (limite em timeouts_seguidos/tempo).
                                if timeout_desde is None:
                                    timeout_desde = time.time()
                                timeouts_seguidos += 1
                                self.log.warn(
                                    f"ERP lento/travando no canal durante o "
                                    f"salvamento; aguardando retomar "
                                    f"({timeouts_seguidos}/"
                                    f"{Pista._MAX_TIMEOUTS_SEGUIDOS})."
                                )
                                sinal_painel(
                                    "salvando", "ERP lento, aguardando retomar"
                                )
                                continue
                            self.erro_conexao = True
                            self.log.error(
                                f"ERP log durante o salvamento: {msg}"
                            )
                            if self.cfg.abortar_em_timeout:
                                try:
                                    self.abortar_salvamento(form)
                                except Exception:
                                    pass
                            if erro_sessao_texto(msg_nl):
                                self.erro_sessao = True
                                raise ErroSessaoERP(f"ERP: {msg}")
                            raise ErroERP(f"ERP: {msg}")
                except ErroERP:
                    raise
                except Exception as exc:
                    self.log.warn(f"Nao consegui ler o log durante o salvamento: {exc}")

            # Timeout(s) tolerados: se o ERP nao voltar a gravar, ai sim desiste.
            if timeout_desde is not None:
                esperando = time.time() - timeout_desde
                if (
                    timeouts_seguidos > Pista._MAX_TIMEOUTS_SEGUIDOS
                    or esperando > Pista._LIMITE_TIMEOUT_ESPERA
                ):
                    self.log.error(
                        "O ERP ficou "
                        f"{human_duration(esperando)} sem gravar depois de "
                        f"{timeouts_seguidos} timeout(s); tratando como conexao "
                        "perdida."
                    )
                    if self.cfg.abortar_em_timeout:
                        try:
                            self.abortar_salvamento(form)
                        except Exception:
                            pass
                    self.erro_conexao = True
                    self.erro_sessao = True
                    raise ErroSessaoERP(
                        "o ERP parou de responder depois de varios timeouts"
                    )
            try:
                f = auto.ControlFromHandle(hwnd_form)
                sinais = self.indicadores_processamento(f)
            except Exception:
                continue
            nome = sinais["nome"]
            habilitado = sinais["habilitado"]

            # O contador "Salvando 1234..." tambem prova que o ERP esta vivo.
            restante = sinais["numero"]
            if restante is not None:
                if ultimo_restante is None or restante != ultimo_restante:
                    ultimo_progresso = time.time()
                ultimo_restante = restante

            # O ERP desabilita "Abortar Processamento" quando nao esta mais
            # processando. Enquanto ele estiver ativo (ou o nome do botao
            # mudar), o ERP esta vivo e nao pode ser tratado como travado.
            abortar_ativo = sinais["abortar"]
            if abortar_ativo and not ultimo_abortar:
                ultimo_progresso = time.time()
            if nome != ultimo_nome:
                if ultimo_nome:
                    ultimo_progresso = time.time()
                ultimo_nome = nome
            ultimo_abortar = abortar_ativo

            # Progresso em arquivos/bytes: caro em acervo grande, entao so de
            # tempo em tempo. O contador "Salvando N..." ja e o sinal principal.
            if pasta is not None and time.time() - ultima_amostra_em >= max(60.0, intervalo * 20):
                try:
                    atual = contar_xmls(pasta)
                except Exception:
                    atual = None
                if atual is not None:
                    if amostra is not None and atual != amostra:
                        ultimo_progresso = time.time()
                    amostra = atual
                ultima_amostra_em = time.time()

            if nome.startswith("Salvando"):
                if not sinalizado:
                    sinal_painel("salvando", nome)
                    sinalizado = True
                if self.cfg.mostrar_console and not console_mostrado:
                    titulo = f"Baixador XML | {nome}"
                    if amostra is not None:
                        titulo += f" | {amostra[0]} arquivos"
                    mostrar_console(titulo)
                    console_mostrado = True
                if time.time() - ultimo_log >= 30:
                    extra = ""
                    if amostra is not None:
                        extra = f" | arquivos={amostra[0]} ({amostra[1] / 1e6:.1f} MB)"
                    log_cb(f"{nome}{extra}")
                    sinal_painel("salvando", f"{nome}{extra}")
                    if self.cfg.mostrar_console:
                        titulo = f"Baixador XML | {nome}"
                        if amostra is not None:
                            titulo += f" | {amostra[0]} arquivos"
                        definir_titulo_console(titulo)
                    ultimo_log = time.time()
            elif nome == "Salvar DFe/Xml" and habilitado:
                # Terminou: confirma que o ultimo arquivo parou de crescer.
                sinal_painel("salvando", "conferindo arquivos...")
                if self.cfg.mostrar_console:
                    definir_titulo_console("Baixador XML | conferindo arquivos...")
                estavel = 0
                anterior = None
                for _ in range(8):
                    checar_aborto()
                    try:
                        atual = contar_xmls(pasta) if pasta is not None else None
                    except Exception:
                        atual = None
                    if atual is not None and atual == anterior:
                        estavel += 1
                        if estavel >= 2:
                            break
                    else:
                        estavel = 0
                    anterior = atual
                    time.sleep(1.0)
                return

            # Dialogo de erro (o seletor de pasta nao conta).
            for hwnd, pid, cls, titulo in self.enum_windows():
                if cls == "#32770" and pid == self.pid and "pasta" not in norm_text(titulo):
                    sinal_painel("erp", "dialogo do ERP")
                    try:
                        texto = self._texto_dialogo(auto.ControlFromHandle(hwnd))
                    except Exception:
                        texto = ""
                    self._catalogo_dialogo(
                        titulo, texto, "dialogo durante o salvamento"
                    )
                    raise ErroERP(
                        f"O ERP abriu um dialogo: {titulo!r} | {texto}. Verifique a tela."
                    )

            # Estado do ERP agora: se ele diz que esta processando, uma janela
            # "sem responder" pode ser so o DevExpress ocupado salvando.
            erp_ocupado = erp_processando(nome, habilitado, bool(ultimo_abortar))

            # Janela travada (so conta se o ERP nao disser que esta salvando).
            try:
                hung = bool(
                    ctypes.windll.user32.IsHungAppWindow(
                        ctypes.c_void_p(hwnd_form)
                    )
                )
            except Exception:
                hung = False
            if hung and not erp_ocupado:
                if hung_desde is None:
                    hung_desde = time.time()
                elif time.time() - hung_desde > 60:
                    if self.cfg.abortar_em_timeout:
                        self.abortar_salvamento(form)
                    raise ErroERP(
                        "A janela do ERP ficou travada por mais de 60s durante o salvamento."
                    )
            else:
                hung_desde = None

            # Espaco em disco.
            if pasta is not None:
                try:
                    livre = shutil.disk_usage(pasta).free
                    if livre < 200 * 1024 * 1024:
                        if self.cfg.abortar_em_timeout:
                            self.abortar_salvamento(form)
                        raise ErroERP(
                            f"Pouco espaco em disco ({livre / 1e6:.0f} MB) durante o salvamento."
                        )
                except OSError:
                    pass

            # Silencio prolongado: nem contador, nem arquivos avancaram.
            # Enquanto o ERP disser que ainda processa, toleramos bem mais.
            erp_ocupado = erp_processando(nome, habilitado, bool(ultimo_abortar))
            limite = limite_silencio_erp if erp_ocupado else limite_silencio
            if time.time() - ultimo_progresso > limite:
                if self.cfg.abortar_em_timeout:
                    self.abortar_salvamento(form)
                raise ErroERP(
                    f"Salvamento sem progresso por {human_duration(limite)} "
                    f"(marcados={esperado}). Abortado."
                )

        if self.cfg.abortar_em_timeout:
            self.abortar_salvamento(form)
        raise ErroERP(
            f"O salvamento nao terminou em {human_duration(timeout)}. "
            "Verifique o ERP; os arquivos podem ter sido gravados parcialmente."
        )

    def iniciar_salvamento(
        self, form, pasta: Path, esperado: int = 0, timeout_dialogo: float = 25.0
    ) -> float:
        """Clica em Salvar, escolhe a pasta e retorna quando o save comecou."""
        pasta.mkdir(parents=True, exist_ok=True)
        self.ativar_form(form)
        antes = {h for h, _, _, _ in self.enum_windows()}
        btn = form.ButtonControl(AutomationId="btnSalvarXml")
        self.clicar(btn, "Salvar DFe/Xml")
        self.log.info("Aguardando o seletor de pasta...")
        achado = self._aguardar_dialogo_pasta(antes, timeout=timeout_dialogo)
        if achado is None:
            nome = ""
            try:
                nome = form.ButtonControl(AutomationId="btnSalvarXml").Name or ""
            except Exception:
                pass
            if nome.startswith("Salvando"):
                self.log.warn(
                    "O seletor nao apareceu; abortando para nao gravar na pasta errada."
                )
                try:
                    self.abortar_salvamento(form)
                except Exception:
                    pass
            raise ErroERP(
                "O seletor 'Selecionar pasta' nao apareceu. Salvamento abortado."
            )
        hwnd, pid, titulo = achado
        self.log.info(f"Seletor de pasta aberto: {titulo!r}")
        dlg = auto.ControlFromHandle(hwnd)
        self._definir_pasta_dialogo(dlg, hwnd, pasta)
        # espera o dialogo fechar
        fim = time.time() + 15
        fechou = False
        while time.time() < fim:
            checar_aborto()
            if not any(h == hwnd for h, _, _, _ in self.enum_windows()):
                fechou = True
                break
            time.sleep(0.3)
        if not fechou:
            raise ErroERP(
                "O seletor de pasta nao fechou. Clique em 'Selecionar pasta' ou cancele e tente de novo."
            )
        time.sleep(1.0)
        return time.time()

    def salvar_xml(self, form, pasta: Path, esperado: int = 0) -> float:
        t0 = time.time()
        self.iniciar_salvamento(form, pasta, esperado, timeout_dialogo=25.0)
        self._aguardar_salvamento(
            form, self.cfg.timeout_salvamento, self.log.info,
            pasta=pasta, esperado=esperado,
        )
        return time.time() - t0

    # ---- conferencia de arquivos --------------------------------------
    def listar_xmls_mes(self, pasta: Path, d: date) -> list[Path]:
        alvo = norm_text(MESES_PT[d.month])
        out: list[Path] = []
        if not pasta.exists():
            return out
        for empresa in pasta.iterdir():
            if not empresa.is_dir():
                continue
            pasta_ano = empresa / str(d.year)
            if not pasta_ano.is_dir():
                continue
            for pasta_mes in pasta_ano.iterdir():
                if pasta_mes.is_dir() and norm_text(pasta_mes.name) == alvo:
                    out.extend(pasta_mes.glob("*.xml"))
                    out.extend(pasta_mes.glob("*/*.xml"))
        return out

    @staticmethod
    def _data_xml(path: Path) -> Optional[date]:
        try:
            for _, elem in ET.iterparse(str(path), events=("end",)):
                tag = elem.tag.rsplit("}", 1)[-1]
                if tag in ("dhEmi", "dEmi", "dhEmissao"):
                    txt = (elem.text or "").strip()
                    if len(txt) >= 10:
                        try:
                            return date.fromisoformat(txt[:10])
                        except ValueError:
                            return None
                elem.clear()
        except Exception:
            return None
        return None

    def conferir_arquivos(
        self, pasta: Path, d: date, desde: float, marcados: int, log_cb: Callable[[str], None]
    ) -> tuple[int, int, bool]:
        arquivos = self.listar_xmls_mes(pasta, d)
        novos = 0
        for p in arquivos:
            try:
                if p.stat().st_mtime >= desde - 3:
                    novos += 1
            except OSError:
                pass
        if novos >= marcados:
            return novos, novos, True
        # fallback: conta pelo conteudo (dhEmi) para o caso de o ERP pular arquivos existentes
        log_cb(f"Arquivos novos={novos}; conferindo o conteudo de {len(arquivos)} XML(s)...")
        do_dia = 0
        for p in arquivos:
            if self._data_xml(p) == d:
                do_dia += 1
        return novos, do_dia, do_dia >= marcados


# ---------------------------------------------------------------------------
# Execucao de um dia
# ---------------------------------------------------------------------------

@dataclass
class ResultadoDia:
    data: date
    marcados: int = 0
    soma: str = ""
    arquivos_novos: int = 0
    arquivos_dia: int = 0
    documentos: int = 0
    eventos: int = 0
    duracao: float = 0.0
    status: str = "pendente"
    mensagem: str = ""
    planilha: str = ""

    @property
    def ok(self) -> bool:
        return self.status in ("ok", "sem_registros", "teste")


def registrar_historico(r: ResultadoDia, cfg: Config) -> None:
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    path = LOG_DIR / "historico.csv"
    novo = not path.exists()
    with open(path, "a", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        if novo:
            w.writerow([
                "data", "base", "marcados", "total", "arquivos_novos",
                "arquivos_dia", "duracao_s", "status", "mensagem",
            ])
        w.writerow([
            fmt_date(r.data), cfg.base, r.marcados, r.soma, r.arquivos_novos,
            r.arquivos_dia, int(r.duracao), r.status, r.mensagem,
        ])


def processar_dia(
    erp: ERP,
    plan: Optional[Planilha],
    estado: Estado,
    cfg: Config,
    log: Log,
    d: date,
    *,
    teste: bool = False,
    forcar: bool = False,
    confirmar: Optional[Callable[[str], bool]] = None,
) -> ResultadoDia:
    r = ResultadoDia(data=d)
    t0 = time.time()
    erp.contexto = fmt_date(d)
    erp.erro_conexao = False
    erp.ultimo_erro_dialogo = ""
    erp.conexao_tentativas = 0
    erp._log_offset = erp.log_offset()
    checar_aborto()
    log.info("=" * 70)
    log.info(f"Dia {fmt_date(d)}")
    if d > date.today():
        r.status = "falha"
        r.mensagem = f"data no futuro ({fmt_date(d)})"
        log.error(r.mensagem)
        r.duracao = time.time() - t0
        return r
    if d == date.today():
        log.warn("O dia de hoje ainda pode receber novos XMLs; o total pode aumentar depois.")

    if plan is not None and plan.has_value(d) and not forcar and not teste:
        r.status = "ok"
        r.marcados = safe_int(plan.get(d))
        r.mensagem = f"ja registrado na planilha ({plan.get(d)})"
        log.info(f"Ja existe registro na planilha ({plan.get(d)}); pulando. Use --forcar para refazer.")
        r.duracao = time.time() - t0
        return r

    st = estado.get(d)
    if not forcar and not teste and st.get("status") == "sem_registros":
        r.status = "sem_registros"
        r.mensagem = "ja conferido: nenhum registro no dia"
        log.info("Dia ja conferido sem registros; pulando. Use --forcar para conferir de novo.")
        r.duracao = time.time() - t0
        return r

    manifest = Manifesto.para(cfg.base, d, cfg.situacao, cfg.sufixo_empresa())
    # Recuperacao sem tocar no ERP: manifesto ja completo de uma execucao anterior.
    if not forcar and not teste:
        marcados_man = safe_int(manifest.data.get("marcados"))
        if marcados_man > 0 and manifest.completo(marcados_man):
            total = manifest.validar(cfg.pasta_xml, log, cfg.validar_xml)
            docs = manifest.base_contagem()
            if docs >= marcados_man:
                estado.set(d, status="ok", marcados=marcados_man, manifesto=total)
                r.status = "ok"
                r.marcados = marcados_man
                r.arquivos_dia = total
                r.documentos = docs
                r.eventos = manifest.eventos
                r.mensagem = (
                    f"manifesto ja completo ({docs} NF-e + "
                    f"{manifest.eventos} evento(s) para {marcados_man} registros)"
                )
                log.info(
                    f"Manifesto ja completo ({docs} NF-e + "
                    f"{manifest.eventos} evento(s) para {marcados_man} "
                    "registros); pulando sem abrir o ERP."
                )
                r.duracao = time.time() - t0
                return r

    sinal_painel("erp", f"preparando {fmt_date(d)}")
    try:
        if not erp.hwnd:
            erp.localizar()
        if not erp.foco():
            raise ErroERP("Nao consegui trazer o ERP para o primeiro plano.")
        form = erp.obter_form()

        erp.preencher_filtros(form, d)
        erp.pesquisar(form, d)
        marcados, soma = erp.marcar_todos(form)
        r.marcados, r.soma = marcados, soma
        checar_aborto()
        if erp.log_path:
            msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
            if msg:
                erp.erro_conexao = True
                erp.ultimo_erro_dialogo = msg
                raise ErroERP(f"ERP: {msg}")
        log.info(f"Registros marcados: {marcados} | Total: {soma}")

        if marcados == 0:
            if erp.log_path and not erp.aviso_sem_documentos:
                for _ in range(5):
                    msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
                    if msg:
                        erp.erro_conexao = True
                        erp.ultimo_erro_dialogo = msg
                        raise ErroERP(f"ERP: {msg}")
                    time.sleep(1)
            if getattr(cfg, "verificar_conexao", True):
                ativa = erp.conexao_servidor_ativa()
                if ativa is False:
                    raise ErroERP(
                        "ERP sem conexao TCP com o servidor na porta "
                        f"{getattr(cfg, 'erp_porta', 7459)}; "
                        "0 registros NAO e confiavel (possivel queda de rede)."
                    )
                if ativa is None:
                    log.warn(
                        "Nao consegui confirmar a conexao do ERP; "
                        "aceitando 0 como sem registros."
                    )
                else:
                    log.info("Conexao do ERP com o servidor confirmada.")
            # Confirmacao posterior: nao aceita o 0 so porque o contador leu 0
            # uma vez (com o ERP lento o grid ainda pode estar carregando).
            sem_registros_confiavel(erp, cfg, form, d, log, estado)
            r.status = "sem_registros"
            if erp.aviso_sem_documentos:
                r.mensagem = "ERP: nao foram encontrados documentos para a pesquisa"
            else:
                r.mensagem = "nenhum registro no dia"
            if not teste:
                estado.set(d, status="sem_registros", marcados=0)
                log.info(f"Nenhum registro ({r.mensagem}).")
            r.duracao = time.time() - t0
            registrar_historico(r, cfg)
            return r

        if teste:
            r.status = "teste"
            r.mensagem = "teste: marcou mas nao salvou"
            erp.desmarcar_todos(form)
            log.info("TESTE: nenhum arquivo foi salvo e a planilha nao foi alterada.")
            r.duracao = time.time() - t0
            registrar_historico(r, cfg)
            return r

        if not forcar and manifest.completo(marcados):
            total = manifest.validar(cfg.pasta_xml, log, cfg.validar_xml)
            docs = manifest.base_contagem()
            if docs >= marcados:
                estado.set(d, status="ok", marcados=marcados, manifesto=total)
                r.status = "ok"
                r.arquivos_dia = total
                r.documentos = docs
                r.eventos = manifest.eventos
                r.arquivos_novos = 0
                r.mensagem = (
                    f"manifesto ja completo ({docs} NF-e + "
                    f"{manifest.eventos} evento(s) para {marcados} registros)"
                )
                log.info(
                    f"Manifesto ja completo ({docs} NF-e + "
                    f"{manifest.eventos} evento(s) para {marcados} registros); "
                    "nao salva de novo."
                )
                r.duracao = time.time() - t0
                registrar_historico(r, cfg)
                return r

        sucesso = False
        ultimo_erro = ""
        for tentativa in range(1, cfg.tentativas_salvamento + 1):
            if tentativa > 1:
                # Reinicia o dia inteiro: nao tenta desmarcar venda por venda.
                log.warn(
                    "Conferencia falhou. Refazendo o DIA INTEIRO: "
                    "limpando a pesquisa, pesquisando, marcando todos e salvando de novo."
                )
                sinal_painel("erp", f"refazendo {fmt_date(d)}")
                erp.conexao_tentativas = 0
                form = erp.obter_form()
                erp.preencher_filtros(form, d)
                erp.pesquisar(form, d)
                marcados, soma = erp.marcar_todos(form)
                r.marcados, r.soma = marcados, soma
                log.info(f"Nova pesquisa: {marcados} registros | Total {soma}")
                if marcados == 0:
                    ultimo_erro = "a nova pesquisa nao encontrou registros"
                    log.error(ultimo_erro)
                    break

            log.info(
                f"Salvando XMLs (tentativa {tentativa}/{cfg.tentativas_salvamento}) "
                f"em {cfg.pasta_xml} ..."
            )
            erro_save = ""
            inicio_save = time.time()
            try:
                erp.salvar_xml(form, cfg.pasta_xml, esperado=marcados)
            except Abortado as exc:
                try:
                    erp.abortar_salvamento(form)
                except Exception:
                    pass
                r.status = "abortado"
                r.mensagem = str(exc)
                r.duracao = time.time() - t0
                estado.set(d, status="abortado", mensagem=str(exc),
                           marcados=marcados)
                log.warn(f"Dia {fmt_date(d)} abortado: {exc}")
                registrar_historico(r, cfg)
                return r
            except ErroERP as exc:
                erro_save = str(exc)
                log.warn(f"Salvamento interrompido: {erro_save}")
            except Exception as exc:
                erro_save = str(exc)
                log.warn(f"Falha durante o salvamento: {erro_save}")

            novos = arquivos_do_save(cfg.pasta_xml, inicio_save)
            manifest.adicionar(novos, marcados, tentativa, erro_save)
            total = manifest.validar(cfg.pasta_xml, log, cfg.validar_xml)
            docs = manifest.base_contagem()
            r.arquivos_novos, r.arquivos_dia = len(novos), total
            r.documentos, r.eventos = docs, manifest.eventos
            log.info(
                f"Manifesto: {docs} NF-e + {manifest.eventos} evento(s) "
                f"de {marcados} registros | "
                f"novos/alterados nesta tentativa={len(novos)}"
            )
            if docs >= marcados:
                sucesso = True
                break
            ultimo_erro = (
                f"marcados={marcados}, NF-e no manifesto={docs}, "
                f"eventos={manifest.eventos}, faltam={max(0, marcados - docs)}"
            )
            if erro_save:
                ultimo_erro += f" | ultimo erro: {erro_save}"
            log.warn(f"Conferencia falhou ({ultimo_erro}).")
            if confirmar and not confirmar(
                "A conferencia falhou. Refazer o dia inteiro (pesquisar e salvar tudo de novo)?"
            ):
                break

        if not sucesso:
            r.status = "falha"
            r.mensagem = f"conferencia falhou: {ultimo_erro}"
            estado.set(d, status="falha", mensagem=r.mensagem, marcados=marcados)
            log.error(r.mensagem)
            r.duracao = time.time() - t0
            registrar_historico(r, cfg)
            return r

        estado.set(d, status="ok", marcados=marcados, manifesto=r.arquivos_dia)
        r.status = "ok"
        r.mensagem = f"{marcados} registros no ERP, {r.arquivos_dia} XMLs no manifesto"
        log.info(f"OK: {marcados} registros | {r.arquivos_dia} XMLs no manifesto")
        r.duracao = time.time() - t0
        registrar_historico(r, cfg)
        return r

    except Abortado as exc:
        r.status = "abortado"
        r.mensagem = str(exc)
        r.duracao = time.time() - t0
        if not teste:
            estado.set(d, status="abortado", mensagem=str(exc), marcados=r.marcados)
        log.warn(f"Dia {fmt_date(d)} abortado pelo operador: {exc}")
        registrar_historico(r, cfg)
        return r
    except ErroSessaoERP:
        # Sessao/canal caiu: sem conexao com o servidor nao da para seguir.
        msg = (
            "O ERP perdeu a conexao com o servidor "
            "(Session could not be found). Verifique a rede e faca login "
            "de novo no ERP antes de continuar."
        )
        r.status = "falha"
        r.mensagem = msg
        r.duracao = time.time() - t0
        if not teste:
            estado.set(d, status="falha", mensagem=msg)
        log.error(f"[{fmt_date(d)}] {msg}")
        registrar_historico(r, cfg)
        raise
    except Exception as exc:
        r.status = "falha"
        r.mensagem = str(exc)
        r.duracao = time.time() - t0
        if not teste:
            estado.set(d, status="falha", mensagem=str(exc))
        log.error(f"Falha em {fmt_date(d)}: {exc}")
        log.traceback()
        registrar_historico(r, cfg)
        return r


# ---------------------------------------------------------------------------
# Dias pendentes
# ---------------------------------------------------------------------------

def dias_periodo(inicio: date, fim: date) -> list[date]:
    """Todos os dias do periodo (inclusive), limitado a hoje."""
    if fim > date.today():
        fim = date.today()
    out: list[date] = []
    d = inicio
    while d <= fim:
        out.append(d)
        d += timedelta(days=1)
    return out


def filtrar_a_processar(
    plan: Planilha, estado: Estado, dias: list[date],
    *, forcar: bool = False, teste: bool = False,
) -> list[date]:
    """Remove dias ja registrados / ja conferidos sem registros."""
    if forcar or teste:
        return list(dias)
    out: list[date] = []
    for d in dias:
        if plan is not None and plan.has_value(d):
            continue
        if estado.get(d).get("status") == "sem_registros":
            continue
        out.append(d)
    return out


def dias_pendentes(
    plan: Planilha, estado: Estado, inicio: date, fim: date, incluir_sem_registros: bool = False
) -> list[date]:
    out: list[date] = []
    fim = min(fim, date.today())
    d = inicio
    while d <= fim:
        if plan is not None and plan.has_value(d):
            d += timedelta(days=1)
            continue
        item = estado.get(d)
        if incluir_sem_registros or item.get("status") != "sem_registros":
            out.append(d)
        d += timedelta(days=1)
    return out


def resumo_pendentes(plan: Planilha, pendentes: list[date]) -> str:
    if not pendentes:
        return "Nenhum dia pendente no periodo."
    linhas = [f"  {fmt_date(d)}" for d in pendentes[:10]]
    if len(pendentes) > 10:
        linhas.append(f"  ... e mais {len(pendentes) - 10} dia(s)")
    return f"{len(pendentes)} dia(s) pendente(s):\n" + "\n".join(linhas)


# ---------------------------------------------------------------------------
# CLI / menu
# ---------------------------------------------------------------------------

def pausar(msg: str = "Pressione ENTER para continuar...") -> None:
    try:
        input(msg)
    except EOFError:
        pass


def perguntar_sim(msg: str, padrao: bool = True) -> bool:
    sufixo = "[S/n]" if padrao else "[s/N]"
    try:
        resp = input(f"{msg} {sufixo}: ").strip().lower()
    except EOFError:
        return padrao
    if not resp:
        return padrao
    return resp in ("s", "sim", "y", "yes")


def escolher_data(
    pergunta: str, padrao: Optional[date] = None, *, fim: bool = False
) -> date:
    parser = parse_date_arg_fim if fim else parse_date_arg
    while True:
        sufixo = f" [{fmt_date(padrao)}]" if padrao else ""
        try:
            txt = input(f"{pergunta}{sufixo}: ").strip()
        except EOFError:
            if padrao:
                return padrao
            raise
        if not txt and padrao:
            return padrao
        try:
            return parser(txt)
        except Exception:
            pass
        print("Data invalida. Use dd/mm/aaaa.")


def mostrar_cabecalho(cfg: Config, erp: ERP) -> None:
    print("=" * 78)
    print(" BAIXADOR DE XML - ADAPTIVE BUSINESS")
    print("=" * 78)
    print(f" Base.........: {cfg.base}")
    print(f" Pasta dos XML: {cfg.pasta_xml}")
    print(f" Planilha (opc): {cfg.planilha}")
    print(f" Trabalhos....: {TRABALHOS_DIR}")
    print(f" Periodo padrao: {cfg.periodo_inicio} a {cfg.periodo_fim}")
    print(f" Abortar......: {cfg.atalho_abortar} (tecla global)")
    try:
        janelas = ERP.listar_janelas("")
        if janelas:
            for j in janelas:
                print(f" ERP aberto...: {j.titulo} (PID {j.pid})")
        else:
            print(" ERP aberto...: nenhum encontrado")
    except Exception:
        pass
    print("=" * 78)


@dataclass
class Bloco:
    """Um intervalo continuo de dias processado numa unica pesquisa/save.

    O modo "dia a dia" cria um bloco por dia (comportamento antigo). Os blocos
    maiores reduzem as pesquisas no ERP: um save cobre 7, 15 ou o mes inteiro.
    """

    inicio: date
    fim: date
    dias: list[date]

    @property
    def rotulo(self) -> str:
        if self.inicio == self.fim:
            return fmt_date(self.inicio)
        return (
            f"{fmt_date(self.inicio)} a {fmt_date(self.fim)} "
            f"({len(self.dias)} dia(s))"
        )

    def __len__(self) -> int:
        return len(self.dias)


def montar_blocos(dias: list[date], modo: str) -> list[Bloco]:
    """Agrupa dias pendentes em blocos continuos conforme o modo.

    - dia: um bloco por dia (comportamento antigo)
    - 7 / 15: blocos de ate N dias corridos
    - mes: um bloco por mes (cada trecho continuo dentro do mes)
    Lacunas (dias ja concluidos) sempre quebram o bloco: assim o intervalo
    enviado ao ERP contem apenas dias que realmente faltam.
    """
    modo = normalizar_bloco(modo)
    ordenados = sorted(set(dias))
    if not ordenados:
        return []
    if modo == "dia":
        return [Bloco(d, d, [d]) for d in ordenados]

    # Trechos continuos (sem lacunas).
    trechos: list[list[date]] = []
    atual: list[date] = [ordenados[0]]
    for d in ordenados[1:]:
        if d == atual[-1] + timedelta(days=1):
            atual.append(d)
        else:
            trechos.append(atual)
            atual = [d]
    trechos.append(atual)

    blocos: list[Bloco] = []
    if modo == "mes":
        for trecho in trechos:
            parte: list[date] = [trecho[0]]
            for d in trecho[1:]:
                anterior = parte[-1]
                if (d.year, d.month) != (anterior.year, anterior.month):
                    blocos.append(Bloco(parte[0], parte[-1], parte))
                    parte = [d]
                else:
                    parte.append(d)
            blocos.append(Bloco(parte[0], parte[-1], parte))
        return blocos

    tamanho = 7 if modo == "7" else 15
    for trecho in trechos:
        for i in range(0, len(trecho), tamanho):
            parte = trecho[i:i + tamanho]
            blocos.append(Bloco(parte[0], parte[-1], parte))
    return blocos


def pasta_staging_bloco(cfg: "Config", bloco: Bloco) -> Path:
    nome = f"bloco_{bloco.inicio:%Y-%m-%d}_{bloco.fim:%Y-%m-%d}"
    empresa = cfg.sufixo_empresa() if hasattr(cfg, "sufixo_empresa") else ""
    if empresa:
        nome += f"_{empresa}"
    return cfg.staging_root / nome


def bloco_sem_registros_confiavel(
    erp: "ERP", cfg: "Config", form, bloco: Bloco, log: Optional["Log"] = None,
    estado: Optional["Estado"] = None,
) -> bool:
    """Confirma que o intervalo inteiro esta sem registros (nada de aceitar 0).

    Pesquisa de bloco grande (mes) pode demorar e o grid pode ficar vazio por
    um tempo. Por isso a confirmacao e proporcional ao tamanho do bloco: mais
    leituras e mais tempo antes de aceitar o zero.
    """
    for d in bloco.dias:
        marcados_man, stg_arquivos = evidencias_do_dia(cfg, d)
        if marcados_man > 0 or stg_arquivos > 0:
            msg = (
                f"o ERP respondeu 0 registros, mas {fmt_date(d)} ja tem "
                f"{stg_arquivos} arquivo(s) no staging e {marcados_man} "
                "registro(s) no manifesto; nao vou marcar como SEM REGISTROS"
            )
            if log is not None:
                log.error(msg)
            raise ErroERP(msg)

    dias = max(1, len(bloco.dias))
    # 7 dias ~ 90 s; 15 dias ~ 2 min; mes ~ 4 min. Nunca menos de 60 s.
    timeout = max(60.0, min(300.0, 45.0 + 7.0 * dias))
    minimo = int(max(4, min(8, 3 + dias // 5)))
    if log is not None:
        log.info(
            f"Confirmando zero do bloco {bloco.rotulo}: ate "
            f"{human_duration(timeout)} e {minimo} leitura(s) zeradas."
        )
        sinal_painel("erp", f"confirmando zero do bloco ({fmt_date(bloco.inicio)})")
    # Deixa a pesquisa/grid assentarem antes da primeira releitura.
    _esperar_abortavel(min(8.0, 2.0 + 0.2 * dias))

    ok, motivo = erp.confirmar_sem_registros(
        form, 0, timeout=timeout, minimo_leituras=minimo
    )
    if log is not None:
        if ok:
            log.info(f"0 registros confirmado no bloco ({motivo}).")
        else:
            log.error(f"0 registros NAO confirmado no bloco ({motivo}).")
    if not ok:
        raise ErroERP(
            f"o ERP respondeu 0 registros no bloco mas nao consegui confirmar "
            f"({motivo}); o bloco fica FALHA para tentar de novo."
        )
    # Ultima prova: o ERP ainda responde em um dia com registros confirmados?
    # Um zero falso (canal RPC caido) devolve 0 para TUDO, inclusive para um dia
    # que ja se sabe cheio -- foi assim que uma rodada marcou 86 dias como
    # SEM REGISTROS por engano.
    provar_erp_responde(erp, cfg, form, bloco.inicio, log, estado)
    return True


def _linha_e_empresa(info: dict) -> bool:
    """True quando a linha lida parece mesmo uma empresa da lista do ERP.

    A captura de tela do popup pode incluir pedacos do formulario atras dele
    ("01/12/2026", "Modelo de Doc. Fiscal Numero Cliente Empresa..."), que o
    OCR devolve como se fossem linhas da lista. Regras para aceitar:

      - precisa de um codigo de 1 a 4 digitos;
      - o nome precisa ter pelo menos 3 letras e nao pode ser um rotulo do
        proprio formulario;
      - nao pode ser uma data/label solto.
    """
    codigo = str(info.get("codigo") or "")
    nome = str(info.get("nome") or "").strip()
    if not codigo or not codigo.isdigit() or not (1 <= len(codigo) <= 4):
        return False
    letras = re.sub(r"[^A-Za-z]", "", nome)
    if len(letras) < 3:
        return False
    nl = norm_text(nome)
    # Rotulos/vizinhos do formulario que ja apareceram em capturas reais.
    lixo = (
        "data inicial", "data final", "modelo de doc", "modelo doc",
        "numero cliente", "cliente empresa", "situacao", "empresa",
        "marcado", "cadastro", "todos", "selecione",
    )
    if any(x in nl for x in lixo) and len(letras) < 24:
        return False
    # Data solta tipo "01/12/2026".
    if re.fullmatch(r"[\d/.\-]+", nome):
        return False
    return True


def _empresa_confere(lido: str, empresa: Optional["Empresa"]) -> bool:
    """True quando o texto lido do combo corresponde a empresa desejada.

    A comparacao NAO pode ser "substring" nos digitos: o codigo "1" casaria com
    o CNPJ "15062410000134" e um codigo errado ("999") passaria como certo.
    Aqui comparamos campo a campo, exigindo o codigo inteiro igual.
    """
    texto = " ".join(str(lido or "").split())
    if not texto or empresa is None:
        return False
    campos = [c.strip() for c in re.split(r"\s*\|\s*", texto) if c.strip()]
    if not campos:
        return False
    nome = norm_text(empresa.nome or "")
    texto_norm = norm_text(texto)
    # O combo, depois de escolher, mostra SO o nome (ex.: "POSTO VILAR").
    # Nesse caso a comparacao tem que ser exatamente o nome.
    if nome and texto_norm == nome:
        return True
    alvo = str(empresa.codigo or "").strip().lstrip("0") or ""
    # 1) Codigo exato em um dos campos (comparando numero a numero).
    for campo in campos:
        if not re.fullmatch(r"[\d.\-/\s]+", campo):
            continue
        digitos = re.sub(r"\D", "", campo)
        if not digitos:
            continue
        num = digitos.lstrip("0") or "0"
        if alvo and num == alvo:
            return True
    # 2) Nome exato (ou contido, quando o combo mostra nome + codigo).
    nome = norm_text(empresa.nome or "")
    texto_norm = norm_text(texto)
    if nome and len(nome) >= 3 and nome in texto_norm:
        # Evita "POSTO VILAR" casar com "POSTO VILAR 2".
        resto = texto_norm.split(nome, 1)[1]
        if not re.match(r"\s*\d", resto.strip()):
            return True
    # 3) CNPJ completo.
    cnpj = re.sub(r"\D", "", empresa.cnpj or "")
    if cnpj and len(cnpj) == 14 and cnpj in re.sub(r"\D", "", texto):
        return True
    return False


def _dia_ainda_pendente(trabalho: Optional["Trabalho"], d: date) -> bool:
    """True se o dia ainda nao foi concluido no trabalho.

    Serve para nao marcar como FALHA um dia que nem chegou a ser tentado (nem
    ja estava OK): rodada interrompida por conexao nao e falha do dia.
    """
    if trabalho is None:
        return False
    try:
        item = (trabalho.data.get("dias") or {}).get(d.isoformat()) or {}
        return str(item.get("status") or "") not in (
            Trabalho.STATUS_OK, Trabalho.STATUS_SEM, Trabalho.STATUS_JA,
        )
    except Exception:
        return False


@dataclass
class Pista:
    # Quantos timeouts seguidos (sem nenhum documento novo) o robo tolera antes
    # de considerar que o ERP realmente caiu. Um timeout isolado nao e queda:
    # o log do ERP mostra gravacao normal logo depois dele. O limite geral de
    # estagnacao (timeout_sem_progresso, 900 s) continua sendo a rede de
    # seguranca final.
    _MAX_TIMEOUTS_SEGUIDOS = 5
    # Tempo maximo (s) esperando o ERP voltar a gravar depois de um timeout.
    # 10 min: o ERP pode ficar varios minutos so processando um bloco grande
    # (o log mostra "atualizando grid..." sem soltar XML), e desistir em 3 min
    # derrubava blocos que estavam indo bem.
    _LIMITE_TIMEOUT_ESPERA = 600.0

    indice: int
    form: object
    aberta_pelo_script: bool = False
    dia: Optional[date] = None
    marcados: int = 0
    soma: str = ""
    staging: Optional[Path] = None
    manifest: Optional[Manifesto] = None
    inicio_save: float = 0.0
    tentativa: int = 1
    fase: str = "livre"          # livre | salvando | travada
    ultima_contagem: tuple[int, int] = (0, 0)
    ultima_mudanca: float = 0.0
    ultima_leitura_botao: float = 0.0
    ultimo_log: float = 0.0
    hung_desde: Optional[float] = None
    ultimo_numero: Optional[int] = None
    ultimo_abortar: Optional[bool] = None
    ultimo_nome: str = ""
    log_offset: int = 0
    linhas_erp: int = 0
    bloco: Optional[Bloco] = None
    contagem_dias: dict = field(default_factory=dict)
    reconexoes: int = 0
    # Timeout transitorio do canal RPC: quantos seguidos e desde quando. Eles
    # nao abortam o bloco na hora; so viram falha se o ERP parar de gravar.
    timeouts_seguidos: int = 0
    timeout_desde: Optional[float] = None

    @property
    def dias(self) -> list[date]:
        if self.bloco is not None:
            return self.bloco.dias
        return [self.dia] if self.dia else []

    @property
    def eh_bloco(self) -> bool:
        return bool(self.bloco and len(self.bloco) > 1)


def executar_lote_paralelo(
    erp: ERP,
    plan: Optional[Planilha],
    estado: Estado,
    cfg: Config,
    log: Log,
    dias: list[date],
    *,
    forcar: bool = False,
    trabalho: Optional[Trabalho] = None,
) -> list[ResultadoDia]:
    """Processa dias em N abas, cada uma com staging proprio."""
    resultados: list[ResultadoDia] = []
    fila: list[Bloco] = []
    if not erp.hwnd:
        erp.localizar()

    def registrar(r: ResultadoDia, historico: bool = True) -> None:
        r.duracao = r.duracao or 0.0
        if historico:
            registrar_historico(r, cfg)
        if trabalho is not None:
            trabalho.registrar(r.data, r)
        resultados.append(r)
        print(
            f">>> {fmt_date(r.data)}: {r.status} | marcados={r.marcados} | "
            f"arquivos={r.arquivos_dia or r.arquivos_novos} | "
            f"{human_duration(r.duracao)}"
        )
        try:
            publicar_progresso()
        except Exception:
            pass

    def mesclar_ok(stg: Path, total: int) -> bool:
        res = mesclar_staging(stg, cfg.pasta_xml, log)
        movidos = res["movidos"] + res["iguais"] + res["substituidos"]
        if res["erros"] or movidos < total:
            log.warn(
                f"Mesclagem incompleta em {stg}: {movidos}/{total}, "
                f"{res['erros']} erro(s). Staging mantido."
            )
            return False
        return True

    def preprocessar(d: date):
        if plan is not None and plan.has_value(d) and not forcar:
            r = ResultadoDia(
                data=d, status="ok", marcados=safe_int(plan.get(d)),
                mensagem=f"ja registrado na planilha ({plan.get(d)})",
            )
            r.arquivos_dia = r.marcados
            return r, False
        st = estado.get(d)
        if not forcar and st.get("status") == "sem_registros":
            return ResultadoDia(
                data=d, status="sem_registros",
                mensagem="ja conferido: nenhum registro no dia",
            ), False
        stg = pasta_staging(cfg, d)
        man = Manifesto.para(cfg.base, d, cfg.situacao, cfg.sufixo_empresa())
        marc_man = safe_int(man.data.get("marcados"))
        if stg.exists():
            semear_manifesto(man, stg, marc_man, log)
            total = man.validar(stg, log, cfg.validar_xml)
            docs = man.base_contagem()
            if marc_man > 0 and docs >= marc_man:
                if not mesclar_ok(stg, total):
                    return None
                shutil.rmtree(stg, ignore_errors=True)
                r = ResultadoDia(
                    data=d, status="ok", marcados=marc_man, arquivos_dia=total,
                    documentos=docs, eventos=man.eventos,
                    mensagem=f"recuperado do staging ({docs} NF-e + {man.eventos} evento(s))",
                )
                estado.set(d, status="ok", marcados=marc_man, manifesto=total)
                return r, True
        if marc_man > 0 and man.completo(marc_man):
            total = man.validar(cfg.pasta_xml, log, cfg.validar_xml)
            docs = man.base_contagem()
            if docs >= marc_man:
                r = ResultadoDia(
                    data=d, status="ok", marcados=marc_man, arquivos_dia=total,
                    documentos=docs, eventos=man.eventos,
                    mensagem=f"manifesto ja completo ({docs} NF-e + {man.eventos} evento(s))",
                )
                estado.set(d, status="ok", marcados=marc_man, manifesto=total)
                return r, True
        return None

    pendentes: list[date] = []
    for d in dias:
        checar_aborto()
        item = preprocessar(d)
        if item is not None:
            r, hist = item
            registrar(r, hist)
            continue
        pendentes.append(d)

    modo_bloco = normalizar_bloco(getattr(cfg, "bloco_modo", "dia"))
    fila.extend(montar_blocos(pendentes, modo_bloco))
    if modo_bloco != "dia" and fila:
        log.info(
            f"Blocos de download: {BLOCO_ROTULOS.get(modo_bloco, modo_bloco)} "
            f"({len(fila)} bloco(s) para {len(pendentes)} dia(s))."
        )
        print(
            f"Modo de bloco: {BLOCO_ROTULOS.get(modo_bloco, modo_bloco)} — "
            f"{len(fila)} bloco(s) para {len(pendentes)} dia(s)."
        )

    # Progresso da rodada para o painel: quantos dos dias que realmente vao
    # ao ERP ja terminaram e o que cada aba esta fazendo agora. Antes o painel
    # so recebia atualizacoes do "salvando"; a barra/badges ficavam parados
    # ate a rodada acabar.
    pendentes_set = {d.isoformat() for d in pendentes}
    pistas: list[Pista] = []

    def publicar_progresso(etapa: str = "") -> None:
        abas = []
        for p in pistas:
            item = {"aba": p.indice + 1, "fase": p.fase}
            if p.dia:
                item["dia"] = fmt_date(p.dia)
            if p.bloco is not None:
                item["bloco"] = p.bloco.rotulo
            if p.marcados:
                item["marcados"] = p.marcados
            if p.fase in ("salvando", "preparando") and p.staging:
                try:
                    item["arquivos"] = contar_xmls(p.staging)[0]
                except Exception:
                    pass
            abas.append(item)
        feitos = {
            r.data.isoformat()
            for r in resultados
            if r.data.isoformat() in pendentes_set
            and r.status in ("ok", "sem_registros")
        }
        sinal_progresso(
            total=len(pendentes_set),
            concluidos=len(feitos),
            abas=abas,
            etapa=etapa or _PAINEL_PROGRESSO.get("etapa", ""),
        )

    publicar_progresso("iniciando a rodada")

    if not fila:
        ok = sum(1 for r in resultados if r.ok)
        print("=" * 78)
        print(f"Resumo: {ok}/{len(resultados)} dia(s) concluido(s).")
        if trabalho is not None:
            print(trabalho.resumo())
        log.resumo(f"Rodada sem dias pendentes ({ok}/{len(resultados)} ok).")
        print(f"Log: {log.caminho() or '(log detalhado desativado)'}")
        print("=" * 78)
        if cfg.mostrar_console:
            mostrar_console("Baixador XML - Adaptive Business")
        sinal_painel("fim", "Concluido")
        return resultados

    n_pistas = max(1, min(int(cfg.abas), len(fila)))
    forms, iniciais = erp.garantir_abas(n_pistas)
    if len(forms) < n_pistas:
        log.warn(
            f"Consegui abrir {len(forms)} de {n_pistas} aba(s); "
            "seguindo com as disponiveis."
        )
        n_pistas = min(n_pistas, len(forms))
    if n_pistas <= 0:
        log.error("Nao consegui abrir nenhuma aba do Processamento.")
        for bloco in fila:
            for d in bloco.dias:
                estado.set(d, status="falha", mensagem="sem aba do Processamento")
        sinal_painel("fim", "Sem abas do Processamento")
        return resultados

    pistas = [
        Pista(
            indice=i,
            form=forms[i],
            aberta_pelo_script=int(forms[i].NativeWindowHandle) not in iniciais,
        )
        for i in range(n_pistas)
    ]
    log.info(f"Abas: {n_pistas} | staging: {cfg.staging_root}")
    print()
    print(f"Rodando com {n_pistas} aba(s) em paralelo.")
    print("IMPORTANTE: nao use o mouse/teclado enquanto a automacao estiver rodando.")

    def titulo() -> str:
        partes = []
        for p in pistas:
            if p.fase in ("salvando", "preparando") and p.dia and p.staging:
                try:
                    c, _ = contar_xmls(p.staging)
                except Exception:
                    c = 0
                partes.append(f"{p.dia:%d/%m}: {c}")
        if partes:
            return "Baixador XML | " + " | ".join(partes)
        return "Baixador XML | preparando..."

    def registrar_bloco(
        p: Pista, status: str, msg: str, marcados: int = 0, arquivos: int = 0
    ) -> None:
        """Grava o mesmo desfecho para todos os dias da tarefa da aba."""
        for d in (p.dias or [p.dia]):
            if d is None:
                continue
            if status == "sem_registros":
                estado.set(d, status="sem_registros", marcados=0)
            else:
                estado.set(d, status=status, mensagem=msg, marcados=marcados)
            registrar(
                ResultadoDia(
                    data=d, status=status, marcados=marcados,
                    arquivos_dia=arquivos, mensagem=msg,
                ),
                True,
            )
        p.fase = "livre"
        p.dia = None
        p.bloco = None

    def tentar_reconectar(p: Pista, bloco: Bloco, rotulo: str) -> bool:
        """Espera o ERP voltar e refaz o bloco. False = nao reconectou."""
        tentativas_recon = max(0, int(getattr(cfg, "tentativas_reconexao", 2)))
        for tentativa in range(1, tentativas_recon + 1):
            if not erp.aguardar_reconexao(
                float(getattr(cfg, "espera_reconexao", 90) or 90), log
            ):
                return False
            log.warn(
                f"[aba{p.indice + 1}] reconectado; refazendo {rotulo} "
                f"(tentativa {tentativa}/{tentativas_recon})."
            )
            try:
                erp.erro_sessao = False
                iniciar(p, bloco, retry=True)
                return True
            except SessaoExpirada:
                continue
        return False

    def iniciar(p: Pista, bloco: Bloco, retry: bool = False) -> None:
        # Numa nova tentativa (refazer o bloco) a queda de sessao e propagada:
        # quem controla as reconexoes e o `tentar_reconectar`, evitando recursao.
        propagar_sessao = retry
        checar_aborto()
        rotulo = bloco.rotulo
        # Modo trabalho: avisa (com prorrogacao) antes de pegar o mouse/teclado.
        # Na primeira leva as abas preparam em sequencia: o aviso aparece so na
        # primeira, porque as outras comecam com o PC ja tomado.
        avisar_uso_do_pc(
            cfg, log,
            f"Preparando {rotulo} na aba {p.indice + 1} "
            f"({len(pistas)} aba(s)).",
        )
        checar_aborto()
        erp.erro_conexao = False
        erp.ultimo_erro_dialogo = ""
        erp.conexao_tentativas = 0
        erp._log_offset = erp.log_offset()
        erp.contexto = f"aba{p.indice + 1} {rotulo}"
        sinal_painel("erp", f"aba {p.indice + 1}: preparando {rotulo}")
        p.bloco = bloco
        p.dia = bloco.inicio
        p.fase = "preparando"
        try:
            publicar_progresso(f"aba {p.indice + 1}: pesquisando {rotulo}")
        except Exception:
            pass
        if not retry:
            p.tentativa = 1
            p.marcados = 0
            p.soma = ""
            p.staging = None
            p.manifest = None
            p.contagem_dias = {}
        # Cada bloco/tentativa comeca zerado na contagem de timeouts: o que
        # importa e o ERP estar gravando agora, nao o que houve no bloco anterior.
        p.timeouts_seguidos = 0
        p.timeout_desde = None
        try:
            erp.ativar_form(p.form)
            if p.eh_bloco:
                erp.preencher_filtros(p.form, bloco.inicio, bloco.fim)
                erp.pesquisar(p.form)
            else:
                erp.preencher_filtros(p.form, bloco.inicio)
                erp.pesquisar(p.form, bloco.inicio)
            marcados, soma = erp.marcar_todos(p.form)
            checar_aborto()
            if erp.log_path:
                msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
                if msg:
                    erp.erro_conexao = True
                    erp.ultimo_erro_dialogo = msg
                    raise ErroERP(f"ERP: {msg}")
            p.marcados, p.soma = marcados, soma
            log.info(
                f"[aba{p.indice + 1}] {rotulo} marcados={marcados} | total={soma}"
            )
            if marcados == 0:
                if erp.log_path and not erp.aviso_sem_documentos:
                    for _ in range(3):
                        msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
                        if msg:
                            erp.erro_conexao = True
                            erp.ultimo_erro_dialogo = msg
                            raise ErroERP(f"ERP: {msg}")
                        time.sleep(1)
                if getattr(cfg, "verificar_conexao", True):
                    ativa = erp.conexao_servidor_ativa()
                    if ativa is False:
                        raise ErroERP(
                            "ERP sem conexao TCP com o servidor na porta "
                            f"{getattr(cfg, 'erp_porta', 7459)}; "
                            "0 registros NAO e confiavel (possivel queda de rede)."
                        )
                    if ativa is None:
                        log.warn(
                            f"[aba{p.indice + 1}] nao consegui confirmar a conexao "
                            "do ERP; aceitando 0 como sem registros."
                        )
                    else:
                        log.info(
                            f"[aba{p.indice + 1}] conexao do ERP confirmada."
                        )
                # Confirmacao posterior: nao aceita o 0 so porque o contador
                # leu 0 uma vez (com 5 abas o grid do ERP ainda pode estar
                # carregando). Se nao confirmar, o dia/bloco fica FALHA. Vale
                # tambem quando o ERP mostrou "nao foram encontrados
                # documentos": esse aviso pode vir adiantado num periodo grande.
                try:
                    if p.eh_bloco:
                        bloco_sem_registros_confiavel(
                            erp, cfg, p.form, bloco, log, estado
                        )
                    else:
                        sem_registros_confiavel(
                            erp, cfg, p.form, bloco.inicio, log, estado
                        )
                except Abortado:
                    raise
                except ErroERP as exc:
                    log.error(f"[aba{p.indice + 1}] {rotulo}: {exc}")
                    registrar_bloco(p, "falha", str(exc))
                    return
                msg = "nenhum registro no dia" if not p.eh_bloco else (
                    "nenhum registro no periodo/bloco"
                )
                if erp.aviso_sem_documentos:
                    msg = "ERP: nao foram encontrados documentos para a pesquisa"
                log.info(f"[aba{p.indice + 1}] {rotulo}: {msg}")
                registrar_bloco(p, "sem_registros", msg)
                return

            if p.eh_bloco:
                stg = pasta_staging_bloco(cfg, bloco)
                # Save de bloco sempre comeca de pasta limpa: assim todo XML
                # que aparece ali veio desta pesquisa.
                if stg.exists():
                    shutil.rmtree(stg, ignore_errors=True)
                stg.mkdir(parents=True, exist_ok=True)
                p.staging = stg
                p.manifest = None
                p.contagem_dias = {}
            else:
                stg = pasta_staging(cfg, bloco.inicio)
                stg.mkdir(parents=True, exist_ok=True)
                p.staging = stg
                p.manifest = Manifesto.para(cfg.base, bloco.inicio, cfg.situacao, cfg.sufixo_empresa())
                p.manifest.data["marcados"] = marcados
                semear_manifesto(p.manifest, stg, marcados, log)
                total = p.manifest.validar(stg, log, cfg.validar_xml)
                docs = p.manifest.base_contagem()
                if docs >= marcados and mesclar_ok(stg, total):
                    r = ResultadoDia(
                        data=bloco.inicio, status="ok", marcados=marcados,
                        arquivos_dia=total, documentos=docs,
                        eventos=p.manifest.eventos,
                        mensagem=f"recuperado do staging ({docs} NF-e + {p.manifest.eventos} evento(s))",
                    )
                    estado.set(
                        bloco.inicio, status="ok", marcados=marcados,
                        manifesto=total,
                    )
                    registrar(r, True)
                    shutil.rmtree(stg, ignore_errors=True)
                    p.fase = "livre"
                    p.dia = None
                    p.bloco = None
                    return

            p.inicio_save = time.time()
            erp.iniciar_salvamento(p.form, stg, marcados, timeout_dialogo=60.0)
            sinal_painel(
                "salvando",
                f"aba {p.indice + 1} {rotulo}: salvando",
            )
            p.fase = "salvando"
            p.ultima_contagem = contar_xmls(stg)
            p.ultima_mudanca = time.time()
            p.ultima_leitura_botao = 0.0
            p.hung_desde = None
            p.ultimo_log = 0.0
            p.ultimo_numero = None
            p.ultimo_abortar = None
            p.ultimo_nome = ""
            # Marca o ponto do log do ERP para detectar gravacao em andamento.
            p.log_offset = erp.log_offset()
            p.linhas_erp = 0
            log.info(f"[aba{p.indice + 1}] salvando em {stg}")
        except Abortado as exc:
            parcial = 0
            try:
                if p.staging:
                    parcial = contar_xmls(p.staging)[0]
            except Exception:
                pass
            registrar_bloco(
                p, "abortado", f"{exc} (staging mantido)",
                marcados=p.marcados, arquivos=parcial,
            )
            return
        except ErroSessaoERP as exc:
            # Canal/sessao caiu (o log mostra "No connection available" antes
            # do SessionNotFound): e queda de conexao com o servidor, nao
            # expiracao por tempo. Quando a rede volta o ERP restabelece o canal
            # sozinho, entao tentamos esperar e refazer o bloco; so encerramos a
            # rodada se o ERP nao voltar. Nunca marcamos o dia como SEM REGISTROS.
            msg = (
                "O ERP perdeu a conexao com o servidor "
                "(Session could not be found)."
            )
            log.error(f"[aba{p.indice + 1}] {rotulo}: {msg}")
            if not propagar_sessao and tentar_reconectar(p, bloco, rotulo):
                return
            msg += (
                " Rodada interrompida; verifique a rede, faca login de novo e "
                "use 'Continuar trabalho'."
            )
            registrar_bloco(p, "falha", msg, marcados=p.marcados)
            raise SessaoExpirada(msg) from exc
        except Exception as exc:
            log.error(f"[aba{p.indice + 1}] falha em {rotulo}: {exc}")
            registrar_bloco(p, "falha", str(exc), marcados=p.marcados)

    def concluir_bloco(p: Pista, erro: str = "") -> None:
        """Fecha um save de varios dias: separa os XMLs por data e registra."""
        checar_aborto()
        sinal_painel("salvando", f"aba {p.indice + 1}: conferindo bloco")
        bloco = p.bloco
        if not p.staging or bloco is None:
            p.fase = "livre"
            p.dia = None
            p.bloco = None
            return

        # espera o ultimo arquivo estabilizar
        anterior = None
        estavel = 0
        for _ in range(10):
            checar_aborto()
            atual = contar_xmls(p.staging)
            if atual == anterior:
                estavel += 1
                if estavel >= 2:
                    break
            else:
                estavel = 0
            anterior = atual
            time.sleep(1.0)

        dias_set = set(bloco.dias)
        arquivos = sorted(p.staging.rglob("*.xml"))
        itens: list[tuple[Path, str, str, Optional[date]]] = []
        nfe_dia: dict[str, date] = {}
        for src in arquivos:
            checar_aborto()
            # validar=False aqui e de proposito: a validacao completa (e a
            # quarentena de XML corrompido) acontece depois, no manifesto de
            # cada dia. Aqui so precisamos da data/tipo para separar.
            tipo, chave, data, problema = ler_xml_resumo(src, validar=False)
            itens.append((src, tipo, chave, data))
            if tipo == "nfe" and chave and data in dias_set:
                nfe_dia[chave] = data
            if tipo in ("invalido", "ausente", "vazio"):
                log.warn(
                    f"[aba{p.indice + 1}] XML ignorado no bloco "
                    f"({src.name}): {problema or tipo}"
                )

        # Separa por dia pela data de emissao de dentro do XML. Evento que caiu
        # fora do bloco vai para o dia da NF-e da mesma chave.
        por_dia: dict[date, list[Path]] = {d: [] for d in bloco.dias}
        for src, tipo, chave, data in itens:
            alvo = data if data in dias_set else None
            if alvo is None and tipo == "evento" and len(chave) >= 50:
                alvo = nfe_dia.get(chave[6:50])
            if alvo is None:
                alvo = bloco.dias[0]
                log.warn(
                    f"[aba{p.indice + 1}] {src.name} sem data dentro do bloco; "
                    f"atribuido a {fmt_date(alvo)}"
                )
            por_dia[alvo].append(src)

        resumo_dias: dict[date, tuple[Manifesto, int, int, int]] = {}
        docs_total = 0
        erros_mov = 0
        for d in bloco.dias:
            rels: list[str] = []
            for src in por_dia[d]:
                rel = src.relative_to(p.staging)
                dst = cfg.pasta_xml / rel
                try:
                    dst.parent.mkdir(parents=True, exist_ok=True)
                    if dst.exists() and dst.stat().st_size == src.stat().st_size:
                        src.unlink()
                    else:
                        os.replace(src, dst)
                    rels.append(str(rel))
                except OSError as exc:
                    erros_mov += 1
                    log.warn(
                        f"[aba{p.indice + 1}] nao consegui mover {rel}: {exc}"
                    )
            man = Manifesto.para(cfg.base, d, cfg.situacao, cfg.sufixo_empresa())
            esperado = p.contagem_dias.get(d)
            marcados_dia = int(esperado) if esperado is not None else len(rels)
            if rels:
                man.adicionar(rels, marcados_dia, p.tentativa, erro)
            total = man.validar(cfg.pasta_xml, log, cfg.validar_xml)
            docs = man.base_contagem()
            docs_total += docs
            resumo_dias[d] = (man, total, docs, marcados_dia)

        if not erros_mov:
            shutil.rmtree(p.staging, ignore_errors=True)
        else:
            log.warn(
                f"[aba{p.indice + 1}] {erros_mov} arquivo(s) ficaram no "
                f"staging {p.staging} (nao consegui mover)."
            )
        total_ok = docs_total >= p.marcados
        log.info(
            f"[aba{p.indice + 1}] bloco {bloco.rotulo}: {docs_total}/"
            f"{p.marcados} NF-e no manifesto em {cfg.pasta_xml}"
        )

        if not total_ok and p.tentativa < cfg.tentativas_salvamento:
            p.tentativa += 1
            log.warn(
                f"[aba{p.indice + 1}] bloco com {docs_total} de {p.marcados} "
                f"NF-e; refazendo (tentativa {p.tentativa}/"
                f"{cfg.tentativas_salvamento})."
            )
            iniciar(p, bloco, retry=True)
            return

        if total_ok:
            # Staging antigo do dia (rodadas anteriores) nao serve mais: o
            # bloco baixou tudo de novo e o que valia ja foi para o acervo.
            for d in bloco.dias:
                antigo = pasta_staging(cfg, d)
                if antigo.exists():
                    shutil.rmtree(antigo, ignore_errors=True)

        duracao_dia = max(0.0, time.time() - p.inicio_save) / max(
            1, len(bloco.dias)
        )
        for d in bloco.dias:
            man, total, docs, marcados_dia = resumo_dias[d]
            if not total_ok:
                msg = (
                    f"bloco incompleto: {docs_total} de {p.marcados} NF-e no "
                    f"manifesto (dia com {docs})"
                )
                estado.set(d, status="falha", mensagem=msg,
                           marcados=marcados_dia)
                registrar(
                    ResultadoDia(
                        data=d, status="falha", mensagem=msg,
                        marcados=marcados_dia, arquivos_dia=total,
                        duracao=duracao_dia,
                    ),
                    True,
                )
                continue
            if docs == 0 and marcados_dia == 0:
                msg = "nenhum registro no dia (bloco sem XML deste dia)"
                estado.set(d, status="sem_registros", marcados=0)
                log.info(f"[aba{p.indice + 1}] {fmt_date(d)}: {msg}")
                registrar(
                    ResultadoDia(
                        data=d, status="sem_registros", mensagem=msg,
                        duracao=duracao_dia,
                    ),
                    True,
                )
                continue
            if docs == 0:
                msg = (
                    "o bloco foi baixado, mas este dia nao recebeu XML "
                    f"(ERP disse {marcados_dia} registro(s))"
                )
                log.warn(f"[aba{p.indice + 1}] {fmt_date(d)}: {msg}")
                estado.set(d, status="falha", mensagem=msg,
                           marcados=marcados_dia)
                registrar(
                    ResultadoDia(
                        data=d, status="falha", mensagem=msg,
                        marcados=marcados_dia, arquivos_dia=total,
                        duracao=duracao_dia,
                    ),
                    True,
                )
                continue
            marcados_final = max(docs, marcados_dia)
            r = ResultadoDia(
                data=d, status="ok", marcados=marcados_final,
                arquivos_dia=total, documentos=docs, eventos=man.eventos,
                duracao=duracao_dia,
                mensagem=(
                    f"{marcados_final} registros no ERP, {docs} NF-e + "
                    f"{man.eventos} evento(s) no manifesto (bloco)"
                ),
            )
            estado.set(
                d, status="ok", marcados=marcados_final, manifesto=total
            )
            registrar(r, True)
        p.fase = "livre"
        p.dia = None
        p.bloco = None

    def concluir(p: Pista, erro: str = "") -> None:
        if p.eh_bloco:
            concluir_bloco(p, erro)
            return
        checar_aborto()
        sinal_painel("salvando", f"aba {p.indice + 1}: conferindo")
        if not p.staging or not p.manifest or not p.dia:
            p.fase = "livre"
            p.dia = None
            return
        # espera o ultimo arquivo estabilizar
        anterior = None
        estavel = 0
        for _ in range(10):
            checar_aborto()
            atual = contar_xmls(p.staging)
            if atual == anterior:
                estavel += 1
                if estavel >= 2:
                    break
            else:
                estavel = 0
            anterior = atual
            time.sleep(1.0)

        novos = arquivos_do_save(p.staging, p.inicio_save)
        p.manifest.adicionar(novos, p.marcados, p.tentativa, erro)
        total = p.manifest.validar(p.staging, log, cfg.validar_xml)
        log.info(
            f"[aba{p.indice + 1}] manifesto: {total}/{p.marcados} | "
            f"novos/alterados nesta tentativa={len(novos)}"
        )
        if total >= p.marcados:
            if not mesclar_ok(p.staging, total):
                msg = "mesclagem incompleta; staging mantido para a proxima rodada"
                log.error(f"[aba{p.indice + 1}] {msg}")
                r = ResultadoDia(data=p.dia, status="falha", mensagem=msg,
                                 arquivos_dia=total, arquivos_novos=len(novos))
                estado.set(p.dia, status="falha", mensagem=msg)
                registrar(r, True)
                p.fase = "livre"
                p.dia = None
                return
            r = ResultadoDia(
                data=p.dia, status="ok", marcados=p.marcados,
                arquivos_dia=total, arquivos_novos=len(novos),
                mensagem=f"{p.marcados} registros no ERP, {total} XMLs no manifesto",
            )
            estado.set(
                p.dia, status="ok", marcados=p.marcados, manifesto=total
            )
            registrar(r, True)
            shutil.rmtree(p.staging, ignore_errors=True)
            p.fase = "livre"
            p.dia = None
            return

        if p.tentativa < cfg.tentativas_salvamento:
            p.tentativa += 1
            log.warn(
                f"[aba{p.indice + 1}] faltam {p.marcados - total}; "
                f"refazendo (tentativa {p.tentativa}/{cfg.tentativas_salvamento})."
            )
            iniciar(p, p.bloco or Bloco(p.dia, p.dia, [p.dia]), retry=True)
            return

        msg = (
            f"conferencia falhou: marcados={p.marcados}, "
            f"arquivos no manifesto={total}, faltam={p.marcados - total}"
        )
        if erro:
            msg += f" | {erro}"
        log.error(f"[aba{p.indice + 1}] {msg}")
        r = ResultadoDia(data=p.dia, status="falha", mensagem=msg,
                         arquivos_dia=total, arquivos_novos=len(novos))
        estado.set(p.dia, status="falha", mensagem=msg)
        registrar(r, True)
        p.fase = "livre"
        p.dia = None
        # staging e manifesto ficam para a proxima rodada

    def monitorar(p: Pista) -> None:
        checar_aborto()
        agora = time.time()
        try:
            contagem = contar_xmls(p.staging) if p.staging else (0, 0)
        except Exception:
            contagem = (0, 0)
        if contagem != p.ultima_contagem:
            p.ultima_contagem = contagem
            p.ultima_mudanca = agora
        if agora - p.ultimo_log >= 30:
            log.info(
                f"[aba{p.indice + 1}] {p.dia:%d/%m} arquivos={contagem[0]} "
                f"({contagem[1] / 1e6:.1f} MB)"
            )
            sinal_painel(
                "salvando",
                f"aba {p.indice + 1} {p.dia:%d/%m}: {contagem[0]} arquivos",
            )
            p.ultimo_log = agora

        # O log do ERP registra cada documento gravado ("Documento Selecionado
        # ... Emissao: dd/mm/aaaa"). O save pode levar minutos sem soltar
        # nenhum XML na pasta, entao e este log que prova que aquele dia/bloco
        # continua andando. So conta a linha cuja data e de um dia desta aba,
        # para uma aba travada nao "pegar carona" no trabalho das outras.
        try:
            tamanho = erp.log_offset()
            if tamanho and tamanho != p.log_offset:
                if tamanho < p.log_offset:
                    p.log_offset = tamanho      # log rotacionou/zerou
                else:
                    novas = erp.ler_log_novo(p.log_offset)
                    p.log_offset = tamanho
                    dias_aba = set(p.dias)
                    for linha in novas:
                        data_linha = data_documento_log(linha)
                        if data_linha is not None and data_linha in dias_aba:
                            p.linhas_erp += 1
                            p.contagem_dias[data_linha] = (
                                p.contagem_dias.get(data_linha, 0) + 1
                            )
                            p.ultima_mudanca = agora
                            # Voltou a gravar: o canal esta vivo de novo.
                            p.timeouts_seguidos = 0
                            p.timeout_desde = None
                    # Canal RPC/sessao caiu durante o save.
                    #
                    # Nem todo erro aqui e sessao morta: o ERP tambem registra
                    # "SuperChannelTimeoutException" quando UMA chamada demorou,
                    # e segue salvando normalmente logo depois (foi o caso de
                    # 01/12/2026: o log mostrava "atualizando grid..." e novos
                    # documentos DEPOIS do timeout, e mesmo assim a rodada
                    # abortou 5 blocos que estavam indo bem).
                    #
                    # Por isso a decisao agora separa os dois casos:
                    #  - sessao/canal morto de verdade -> SessaoExpirada;
                    #  - timeout transitorio -> tolera, esperando que o ERP
                    #    volte a gravar dentro de `_LIMITE_TIMEOUT_ESPERA`.
                    for linha in novas:
                        erro_nl = norm_text(linha)
                        # Timeout do canal E reconhecido aqui tambem: ele nao
                        # aparece em `erro_sessao_texto` (que so cobre sessao
                        # morta), e sem esta linha o timeout passava batido.
                        transitorio = erro_conexao_transitoria(erro_nl)
                        if not transitorio and not erro_sessao_texto(erro_nl):
                            continue
                        if transitorio or not erro_sessao_sem_timeout(erro_nl):
                            # Timeout (ou aviso generico de canal): o ERP
                            # costuma retomar sozinho. Comeca/continua a
                            # contagem em vez de abortar na hora.
                            if p.timeout_desde is None:
                                p.timeout_desde = agora
                            p.timeouts_seguidos += 1
                            log.warn(
                                f"[aba{p.indice + 1}] timeout/aviso de canal do "
                                "ERP durante o salvamento; esperando retomar "
                                f"({p.timeouts_seguidos}/"
                                f"{Pista._MAX_TIMEOUTS_SEGUIDOS})."
                            )
                            sinal_painel(
                                "salvando",
                                f"aba {p.indice + 1} {p.dia:%d/%m}: "
                                "ERP lento, aguardando retomar",
                            )
                            return
                        log.error(
                            f"[aba{p.indice + 1}] o ERP perdeu a conexao "
                            "com o servidor durante o salvamento."
                        )
                        try:
                            erp.ativar_form(p.form)
                            erp.abortar_salvamento(p.form)
                        except Exception:
                            pass
                        # Nao fecha o bloco como concluido: o que veio esta
                        # no staging e o proprio laco recoloca o bloco na
                        # fila para ser refeito depois de reconectar.
                        raise SessaoExpirada(
                            "o ERP perdeu a conexao com o servidor "
                            "(Session could not be found)"
                        )
        except SessaoExpirada:
            raise
        except Exception:
            pass

        # Timeout(s) tolerados: se o ERP nao voltar a gravar, ai sim desiste.
        if p.timeout_desde is not None:
            esperando = agora - p.timeout_desde
            if (
                p.timeouts_seguidos > Pista._MAX_TIMEOUTS_SEGUIDOS
                or esperando > Pista._LIMITE_TIMEOUT_ESPERA
            ):
                log.error(
                    f"[aba{p.indice + 1}] o ERP ficou "
                    f"{human_duration(esperando)} sem gravar depois de "
                    f"{p.timeouts_seguidos} timeout(s); tratando como conexao "
                    "perdida."
                )
                try:
                    erp.ativar_form(p.form)
                    erp.abortar_salvamento(p.form)
                except Exception:
                    pass
                p.timeout_desde = None
                p.timeouts_seguidos = 0
                raise SessaoExpirada(
                    "o ERP parou de responder depois de varios timeouts "
                    "(sem gravar por "
                    f"{human_duration(esperando)})"
                )

        # Os indicadores do proprio ERP: o botao "Salvando N..." (contador) e o
        # "Abortar Processamento" (ativo = ERP ainda processando). Enquanto
        # qualquer um deles mexer, a aba esta viva mesmo que os XMLs ainda nao
        # tenham sido gravados na pasta.
        sinais: dict = {}
        try:
            sinais = erp.indicadores_processamento(p.form)
        except Exception:
            sinais = {}
        if sinais:
            numero = sinais.get("numero")
            if numero is not None and numero != p.ultimo_numero:
                p.ultimo_numero = numero
                p.ultima_mudanca = agora
            abortar_ativo = bool(sinais.get("abortar"))
            if abortar_ativo and not p.ultimo_abortar:
                p.ultima_mudanca = agora
            p.ultimo_abortar = abortar_ativo
            nome = str(sinais.get("nome") or "")
            if nome and nome != p.ultimo_nome:
                p.ultimo_nome = nome
                p.ultima_mudanca = agora

        try:
            hung = bool(
                ctypes.windll.user32.IsHungAppWindow(
                    ctypes.c_void_p(int(erp.hwnd))
                )
            )
        except Exception:
            hung = False
        # "Sem responder" pode ser apenas o DevExpress ocupado: se o ERP ainda
        # disser que esta processando, nao trata como travamento.
        processando = erp_processando(
            p.ultimo_nome, bool(sinais.get("habilitado")), bool(p.ultimo_abortar)
        )
        if hung and not processando:
            if p.hung_desde is None:
                p.hung_desde = agora
            elif agora - p.hung_desde > 60:
                log.warn(f"[aba{p.indice + 1}] janela travada; abortando.")
                try:
                    erp.ativar_form(p.form)
                    erp.abortar_salvamento(p.form)
                    concluir(p, "janela travada")
                except Exception as exc:
                    log.error(f"[aba{p.indice + 1}] nao consegui abortar: {exc}")
                    p.fase = "travada"
                return
        else:
            p.hung_desde = None

        try:
            livre = shutil.disk_usage(p.staging).free
            if livre < 200 * 1024 * 1024:
                log.warn(f"[aba{p.indice + 1}] disco com {livre / 1e6:.0f} MB; abortando.")
                try:
                    erp.ativar_form(p.form)
                    erp.abortar_salvamento(p.form)
                    concluir(p, "pouco espaco em disco")
                except Exception:
                    p.fase = "travada"
                return
        except OSError:
            pass

        # Se os arquivos pararam, confirma o botao (leitura pontual).
        if agora - p.ultima_mudanca >= 30 and agora - p.ultima_leitura_botao >= 30:
            p.ultima_leitura_botao = agora
            nome = str(sinais.get("nome") or "")
            habilitado = bool(sinais.get("habilitado"))
            if nome == "Salvar DFe/Xml" and habilitado:
                concluir(p)
                return
            if cfg.mostrar_console:
                mostrar_console(titulo())

        silencio = limite_sem_progresso(cfg, False)
        silencio_erp = limite_sem_progresso(cfg, True)
        # Enquanto o ERP disser que esta processando, tolera mais.
        ocupado = erp_processando(
            p.ultimo_nome, bool(sinais.get("habilitado")), bool(p.ultimo_abortar)
        )
        limite = silencio_erp if ocupado else silencio
        if agora - p.ultima_mudanca > limite:
            log.warn(
                f"[aba{p.indice + 1}] sem progresso por "
                f"{human_duration(limite)}"
                f"{' (ERP ainda processando)' if ocupado else ''}; abortando."
            )
            try:
                erp.ativar_form(p.form)
                nome, _ = erp.estado_salvamento(p.form)
                if nome.startswith("Salvando"):
                    erp.abortar_salvamento(p.form)
                    nome, _ = erp.estado_salvamento(p.form)
                if nome.startswith("Salvando"):
                    log.error(f"[aba{p.indice + 1}] nao parou; aba travada.")
                    p.fase = "travada"
                    return
                concluir(p, "sem progresso")
            except Exception as exc:
                log.error(f"[aba{p.indice + 1}] erro no aborto: {exc}")
                p.fase = "travada"

    def abortar_tudo(motivo: str) -> None:
        log.warn(f"F12: {motivo}. Abortando as abas em andamento...")
        sinal_painel("fim", "Abortado pelo operador")
        for p in pistas:
            if p.fase not in ("salvando", "preparando") or not p.dias:
                p.fase = "livre"
                p.dia = None
                p.bloco = None
                continue
            try:
                erp.ativar_form(p.form)
                erp.abortar_salvamento(p.form)
            except Exception:
                pass
            parcial = 0
            try:
                if p.staging:
                    parcial = contar_xmls(p.staging)[0]
            except Exception:
                pass
            registrar_bloco(
                p, "abortado", f"{motivo} (staging mantido para continuar)",
                marcados=p.marcados, arquivos=parcial,
            )

    # primeira rodada de preparacao
    for p in pistas:
        if not fila:
            break
        iniciar(p, fila.pop(0))
    if modo_trabalho_ligado(cfg) and any(
        p.fase in ("salvando", "preparando") for p in pistas
    ):
        avisar_pc_liberado(
            cfg, log, "O ERP esta salvando; pode usar o computador."
        )
    if cfg.mostrar_console and any(
        p.fase in ("salvando", "preparando") for p in pistas
    ):
        mostrar_console(titulo())

    limite_teste = 0.0
    try:
        limite_teste = float(os.environ.get("BAIXADOR_SEGUNDOS_TESTE", "0") or 0)
    except ValueError:
        limite_teste = 0.0
    t_inicio = time.time()
    # Modo trabalho: quando o lote atual comecou (para o limite de espera).
    t_lote = time.time()

    abortado = False
    sessao_expirada = False
    # Motivo real da parada por conexao (timeout acumulado x sessao morta),
    # para o resumo final e o log dizerem a verdade.
    ultimo_motivo_conexao = ""
    # Sinalizado pelo monitoramento quando o canal caiu; o laco espera o ERP
    # reconectar antes de preparar o proximo bloco.
    reconectar_pendente = [False]
    # Quantas vezes cada bloco ja voltou para a fila por queda de conexao.
    voltas: dict[str, int] = {}
    retentativas = max(0, int(getattr(cfg, "retentativas_falhas", 1)))
    fila_volta = list(fila)
    volta = 0
    while True:
        fila = list(fila_volta)
        while fila or any(
            p.fase in ("salvando", "preparando") for p in pistas
        ):
            try:
                checar_aborto()
            except Abortado as exc:
                abortar_tudo(str(exc))
                abortado = True
                break
            if limite_teste and time.time() - t_inicio > limite_teste:
                log.warn("Limite de teste atingido; abortando as abas.")
                for p in pistas:
                    if p.fase == "salvando":
                        try:
                            erp.ativar_form(p.form)
                            erp.abortar_salvamento(p.form)
                        except Exception:
                            pass
                        r = ResultadoDia(
                            data=p.dia, status="falha", marcados=p.marcados,
                            arquivos_dia=(
                                contar_xmls(p.staging)[0] if p.staging else 0
                            ),
                            mensagem="interrompido pelo limite de teste",
                        )
                        estado.set(p.dia, status="falha",
                                   mensagem="interrompido pelo limite de teste")
                        registrar(r, True)
                        p.fase = "livre"
                        p.dia = None
                abortado = True
                break
            abortado = False
            for p in pistas:
                if p.fase == "salvando":
                    try:
                        monitorar(p)
                    except Abortado as exc:
                        abortar_tudo(str(exc))
                        abortado = True
                        break
                    except SessaoExpirada as exc:
                        ultimo_motivo_conexao = str(exc).strip()
                        log.error(f"ERP sem conexao durante o salvamento: {exc}")
                        # O bloco volta para a fila e a aba fica livre: o laco
                        # reconecta e refaz. O que chegou ficou no staging.
                        # O numero de voltas e limitado, senao uma queda longa
                        # ficaria refazendo para sempre.
                        chave_bloco = (
                            p.bloco.rotulo if p.bloco is not None else "?"
                        )
                        voltas[chave_bloco] = voltas.get(chave_bloco, 0) + 1
                        limite_voltas = 1 + max(
                            0, int(getattr(cfg, "tentativas_reconexao", 2))
                        )
                        if voltas[chave_bloco] > limite_voltas:
                            log.error(
                                f"O bloco {chave_bloco} ja caiu "
                                f"{voltas[chave_bloco]} vez(es) por falta de "
                                "conexao; parando a rodada."
                            )
                            if p.bloco is not None:
                                for d_queda in p.bloco.dias:
                                    if _dia_ainda_pendente(trabalho, d_queda):
                                        estado.set(
                                            d_queda,
                                            status=Trabalho.STATUS_PENDENTE,
                                            mensagem=(
                                                "aguardando: ERP sem conexao "
                                                "(limite de reconexoes)"
                                            ),
                                        )
                            p.fase = "livre"
                            p.dia = None
                            p.bloco = None
                            p.staging = None
                            p.manifest = None
                            reconectar_pendente[0] = False
                            sinal_painel("fim", "ERP sem conexao com o servidor")
                            sessao_expirada = True
                            erp.sessao_expirada = True
                            abortado = True
                            fila.clear()
                            break
                        if p.bloco is not None:
                            fila.insert(0, p.bloco)
                        p.fase = "livre"
                        p.dia = None
                        p.bloco = None
                        p.staging = None
                        p.manifest = None
                        reconectar_pendente[0] = True
                        continue
            if abortado:
                break
            # Houve queda de conexao: espera o ERP voltar antes de preparar
            # outra aba. Sem isso a rodada inteira parava na primeira queda
            # (o que aconteceu varias vezes na madrugada, com a rede oscilando).
            if reconectar_pendente[0]:
                if not erp.aguardar_reconexao(
                    float(getattr(cfg, "espera_reconexao", 90) or 90), log
                ):
                    log.error(
                        "O ERP nao reconectou; parando a rodada para nao marcar "
                        "dias como SEM REGISTROS por engano."
                    )
                    sinal_painel("fim", "ERP sem conexao com o servidor")
                    sessao_expirada = True
                    erp.sessao_expirada = True
                    abortado = True
                    # Os blocos que ainda nao comecaram ficam PENDENTES: nao
                    # houve falha deles, so nao deu tempo. Antes viravam FALHA e
                    # poluiam o trabalho, exigindo "Retentar falhas" para nada.
                    for bloco_restante in fila:
                        for d_restante in bloco_restante.dias:
                            if _dia_ainda_pendente(trabalho, d_restante):
                                estado.set(
                                    d_restante,
                                    status=Trabalho.STATUS_PENDENTE,
                                    mensagem=(
                                        "aguardando: rodada parada por falta de "
                                        "conexao com o ERP"
                                    ),
                                )
                    fila.clear()
                    break
                reconectar_pendente[0] = False
                erp.erro_sessao = False
                erp.conexao_tentativas = 0
                # Reabre a tela se o ERP a tiver fechado durante a queda.
                try:
                    erp.garantir_form(max(2, int(cfg.tentativas_tela)))
                except Exception as exc:
                    log.warn(f"Nao consegui reabrir a tela do ERP: {exc}")
            # Modo trabalho: o robo prepara um LOTE de dias por vez. Enquanto
            # alguma aba estiver salvando, o PC e do operador; so quando o lote
            # inteiro termina o robo pede o mouse de novo (um aviso so, e nao um
            # por dia). `modo_trabalho_espera_lote` evita esperar para sempre
            # quando uma aba demora muito.
            if modo_trabalho_ligado(cfg) and fila:
                salvando = [q for q in pistas if q.fase == "salvando"]
                livres = [q for q in pistas if q.fase == "livre"]
                limites = max(
                    60.0,
                    float(getattr(cfg, "modo_trabalho_espera_lote", 900) or 900),
                )
                # Enquanto alguma aba salva (e ha aba livre esperando), aguarda
                # o lote terminar. Sem aba livre nao ha o que preparar: segue
                # apenas monitorando.
                if salvando and livres and time.time() - t_lote < limites:
                    if cfg.mostrar_console:
                        definir_titulo_console(titulo())
                    time.sleep(max(1.0, float(cfg.intervalo_amostragem)))
                    continue
                if salvando and livres:
                    log.warn(
                        f"Modo trabalho: {human_duration(time.time() - t_lote)} "
                        f"esperando o lote terminar (limite "
                        f"{human_duration(limites)}); preparando o proximo."
                    )
                preparou = False
                for q in pistas:
                    if not fila or q.fase != "livre":
                        continue
                    preparou = True
                    try:
                        iniciar(q, fila.pop(0))
                    except Abortado as exc:
                        abortar_tudo(str(exc))
                        abortado = True
                        break
                    except SessaoExpirada as exc:
                        log.error(f"Sessao expirada; parando a rodada: {exc}")
                        sinal_painel("fim", "Sessao do ERP expirou")
                        abortado = True
                        sessao_expirada = True
                        erp.sessao_expirada = True
                        for bloco_restante in fila:
                            for d_restante in bloco_restante.dias:
                                estado.set(
                                    d_restante, status="falha",
                                    mensagem="rodada parada: sessao do ERP expirou",
                                )
                        fila.clear()
                        break
                if preparou:
                    t_lote = time.time()
                if abortado:
                    break
                if any(q.fase == "salvando" for q in pistas):
                    avisar_pc_liberado(
                        cfg, log,
                        "O ERP esta salvando; pode usar o computador.",
                    )
            else:
                for p in pistas:
                    if p.fase == "livre" and fila:
                        try:
                            iniciar(p, fila.pop(0))
                        except Abortado as exc:
                            abortar_tudo(str(exc))
                            abortado = True
                            break
                        except SessaoExpirada as exc:
                            log.error(f"Sessao expirada; parando a rodada: {exc}")
                            sinal_painel("fim", "Sessao do ERP expirou")
                            abortado = True
                            sessao_expirada = True
                            erp.sessao_expirada = True
                            for bloco_restante in fila:
                                for d_restante in bloco_restante.dias:
                                    estado.set(
                                        d_restante, status="falha",
                                        mensagem="rodada parada: sessao do ERP expirou",
                                    )
                            fila.clear()
                            break
                        if cfg.mostrar_console and any(
                            q.fase == "salvando" for q in pistas
                        ):
                            mostrar_console(titulo())
            if abortado:
                break
            if cfg.mostrar_console:
                definir_titulo_console(titulo())
            if not any(
                p.fase in ("salvando", "preparando", "livre") for p in pistas
            ) and fila:
                log.error("Nenhuma aba disponivel; interrompendo.")
                for bloco_restante in fila:
                    for d in bloco_restante.dias:
                        estado.set(d, status="falha",
                                   mensagem="nenhuma aba disponivel")
                abortado = True
                break
            if fila or any(
                p.fase in ("salvando", "preparando") for p in pistas
            ):
                try:
                    publicar_progresso()
                except Exception:
                    pass
                time.sleep(max(1.0, float(cfg.intervalo_amostragem)))

        if abortado or volta >= retentativas:
            break
        # Dia que falhou volta para a fila e e tentado de novo (volta extra).
        falhos = []
        vistos = set()
        for r in reversed(resultados):
            if r.data in vistos:
                continue
            vistos.add(r.data)
            if r.status == "falha":
                falhos.append(r.data)
        falhos.sort()
        if not falhos:
            break
        volta += 1
        log.warn(
            f"Retentando {len(falhos)} dia(s) que falharam "
            f"({volta}/{retentativas}): "
            + ", ".join(fmt_date(d) for d in falhos[:10])
            + ("..." if len(falhos) > 10 else "")
        )
        print()
        print(
            f"*** Retentativa {volta}/{retentativas}: "
            f"{len(falhos)} dia(s) que falharam ***"
        )
        for p in pistas:
            if p.fase == "livre":
                p.dia = None
        # Uma aba travada continua fora de uso nas voltas de retentativa.
        if not any(p.fase == "livre" for p in pistas):
            log.error("Nenhuma aba livre para a retentativa; interrompendo.")
            break
        # Respiro para o ERP reconectar antes de refazer os dias.
        time.sleep(max(2.0, float(cfg.espera_pesquisa)))
        fila_volta = montar_blocos(falhos, modo_bloco)

    for p in pistas:
        if p.aberta_pelo_script:
            try:
                erp.fechar_form(p.form)
            except Exception as exc:
                log.warn(f"Nao consegui fechar a aba {p.indice + 1}: {exc}")

    # Um resultado final por dia (a retentativa substitui a falha anterior).
    finais: dict[date, ResultadoDia] = {}
    for r in resultados:
        finais[r.data] = r
    finais_lista = [finais[d] for d in sorted(finais)]
    print()
    print("=" * 78)
    if sessao_expirada:
        motivo = (
            str(ultimo_motivo_conexao).strip()
            or "o ERP perdeu a conexao com o servidor"
        )
        print(
            f"*** RODADA INTERROMPIDA: {motivo}. ***\n"
            "Verifique a rede. Se o ERP estiver travado, faca login de novo "
            "nele; depois use 'Continuar trabalho' para retomar de onde parou."
        )
        log.error(
            f"Rodada interrompida: {motivo}. Verifique a rede e, se preciso, "
            "faca login de novo no ERP."
        )
        sinal_painel(
            "fim", "ERP sem conexao com o servidor - verifique e continue"
        )
    ok = sum(1 for r in finais_lista if r.ok)
    print(f"Resumo: {ok}/{len(finais_lista)} dia(s) concluido(s).")
    falhas_final = [r for r in finais_lista if r.status == "falha"]
    log.resumo(
        f"Rodada: {ok}/{len(finais_lista)} dia(s) concluido(s), "
        f"{len(falhas_final)} falha(s)."
    )
    if falhas_final:
        print(
            f"Dias que continuam em FALHA ({len(falhas_final)}): "
            + ", ".join(fmt_date(r.data) for r in falhas_final[:10])
            + ("..." if len(falhas_final) > 10 else "")
        )
        print("Use a opcao 'Retentar falhas' (ou --falhas) para tentar de novo.")
    if trabalho is not None:
        print(trabalho.resumo())
        pend = trabalho.pendentes()
        if not pend:
            print("TRABALHO CONCLUIDO! Nao faltam dias.")
        else:
            print(f"Proximo dia: {fmt_date(pend[0])}. Use a opcao de continuar.")
    print(f"Log: {log.caminho() or '(log detalhado desativado)'}")
    print("=" * 78)
    if cfg.mostrar_console:
        mostrar_console("Baixador XML - Adaptive Business")
    if sessao_expirada:
        # Quem chama (modo insistente) precisa saber que insistir nao adianta:
        # a sessao morreu e exige login manual.
        sinal_fim("Sessao do ERP expirou - faca login e continue")
    else:
        sinal_fim("Concluido")
    return finais_lista


def executar_lote(
    erp: ERP,
    plan: Planilha,
    estado: Estado,
    cfg: Config,
    log: Log,
    dias: list[date],
    *,
    teste: bool = False,
    forcar: bool = False,
    interativo: bool = True,
    trabalho: Optional[Trabalho] = None,
    escopo: str = "pendentes",
) -> list[ResultadoDia]:
    """Roda os dias e, no modo insistente, recomeca sozinho ate terminar.

    Sem `modo_insistente` (padrao), e uma rodada so — igual sempre foi.
    Com o modo ligado, a cada rodada que terminar com dias faltando o
    programa espera `insistente_espera` segundos (5 min por padrao) e
    recomeca. Para quando:

    - o trabalho nao tem mais dias faltando;
    - o operador para (Parar no painel / F12);
    - o ERP perdeu o login (insistir nao resolve sem alguem logar de novo);
    - passa de `insistente_limite_horas` (se diferente de 0).

    `escopo` decide QUAIS dias cada rodada seguinte processa:
      "pendentes" (padrao) = tudo que falta (PENDENTE/FALHA/ABORTADO);
      "falhas" = so os que falharam (usado com --falhas), sem pegar os
      PENDENTES de outros dias do trabalho.
    """
    tentar_insistir = (
        not teste
        and trabalho is not None
        and bool(getattr(cfg, "modo_insistente", False))
    )
    if not tentar_insistir:
        return _executar_lote_uma_volta(
            erp, plan, estado, cfg, log, dias,
            teste=teste, forcar=forcar, interativo=interativo,
            trabalho=trabalho,
        )
    # Enquanto o laco roda, as rodadas nao publicam "fim" no painel.
    global INSISTINDO
    INSISTINDO = True
    try:
        return _laco_insistente(
            erp, plan, estado, cfg, log, dias,
            forcar=forcar, interativo=interativo, trabalho=trabalho,
            escopo=escopo,
        )
    finally:
        INSISTINDO = False


def _laco_insistente(
    erp: ERP,
    plan: Planilha,
    estado: Estado,
    cfg: Config,
    log: Log,
    dias: list[date],
    *,
    forcar: bool,
    interativo: bool,
    trabalho: "Trabalho",
    escopo: str,
) -> list[ResultadoDia]:
    """O laco do modo insistente (chamado por `executar_lote`)."""
    def faltantes() -> list[date]:
        """O que ainda falta DENTRO do escopo desta execucao."""
        if escopo == "falhas":
            return trabalho.falhas()
        return trabalho.pendentes()

    limite_horas = float(getattr(cfg, "insistente_limite_horas", 0) or 0)
    espera = max(0.0, float(getattr(cfg, "insistente_espera", 300) or 0))
    t_inicio = time.time()
    rodada = 0
    resultados: list[ResultadoDia] = []
    pendentes = list(dias)
    # Detecta rodadas que nao andaram nada (ex.: a lista veio vazia). Sem isto,
    # um problema silencioso faria o laco girar para sempre a cada 5 minutos.
    sem_progresso = 0
    anteriores: Optional[set[str]] = None
    log.info(
        f"Modo insistente LIGADO: recomeca a cada {_fmt_espera(espera)} "
        f"enquanto faltar dia"
        + (f" (limite {limite_horas:g} h)." if limite_horas > 0 else " (sem limite de horas).")
    )
    while True:
        rodada += 1
        checar_aborto()
        # Zera o sinal de sessao expirada: o valor que importa e o da rodada.
        erp.sessao_expirada = False
        if rodada > 1:
            print()
            print("=" * 78)
            print(
                f"*** MODO INSISTENTE: rodada {rodada} | "
                f"{len(pendentes)} dia(s) faltando ***"
            )
            print("=" * 78)
            log.info(
                f"Modo insistente: rodada {rodada} com {len(pendentes)} "
                "dia(s) faltando."
            )
        resultados = _executar_lote_uma_volta(
            erp, plan, estado, cfg, log, pendentes,
            teste=False, forcar=forcar, interativo=interativo,
            trabalho=trabalho,
        )

        # O trabalho e a fonte da verdade: ele e regravado a cada dia.
        faltando = faltantes()
        if not faltando:
            print()
            print("*** MODO INSISTENTE: trabalho concluido, nada mais a fazer. ***")
            log.resumo("Modo insistente: trabalho concluido.")
            sinal_painel("fim", "Trabalho concluido (modo insistente)")
            break
        # A sessao do ERP morreu: insistir nao resolve sem alguem logar de novo.
        if getattr(erp, "sessao_expirada", False) or getattr(
            erp, "erro_sessao", False
        ):
            print()
            print(
                "*** MODO INSISTENTE: o ERP perdeu a conexao/sessao. ***\n"
                "Faca login de novo no ERP e use 'Continuar trabalho'. "
                "O modo insistente nao insiste em erro de login."
            )
            log.error(
                "Modo insistente interrompido: ERP sem conexao/sessao "
                "(precisa de login manual)."
            )
            sinal_painel("fim", "ERP sem conexao - faca login e continue")
            break
        if limite_horas > 0 and (
            time.time() - t_inicio
        ) / 3600.0 >= limite_horas:
            print()
            print(
                f"*** MODO INSISTENTE: limite de {limite_horas:g} h atingido; "
                f"ainda faltam {len(faltando)} dia(s). ***"
            )
            log.warn(
                f"Modo insistente: limite de {limite_horas:g} h atingido com "
                f"{len(faltando)} dia(s) faltando."
            )
            sinal_painel("fim", "Modo insistente: limite de tempo atingido")
            break

        pendentes = faltando
        # Trava de seguranca: se a rodada nao mudou NADA (mesmos dias faltando,
        # sem erro de sessao), insistir seria girar em falso para sempre.
        assinatura = {d.isoformat() for d in faltando}
        if assinatura == anteriores:
            sem_progresso += 1
        else:
            sem_progresso = 0
            anteriores = assinatura
        if sem_progresso >= 3:
            print()
            print(
                "*** MODO INSISTENTE: 3 rodadas seguidas sem nenhum progresso. ***\n"
                "Parando para nao ficar tentando em vazio. Os dias que falharam "
                "estao no log; use 'Continuar trabalho' quando quiser tentar de novo."
            )
            log.error(
                "Modo insistente interrompido: 3 rodadas seguidas sem "
                f"progresso ({len(faltando)} dia(s) faltando)."
            )
            sinal_painel("fim", "Modo insistente: parado por falta de progresso")
            break
        esperar_insistente(
            espera, log,
            motivo=f"{len(faltando)} dia(s) faltando",
        )
    return resultados


def _executar_lote_uma_volta(
    erp: ERP,
    plan: Planilha,
    estado: Estado,
    cfg: Config,
    log: Log,
    dias: list[date],
    *,
    teste: bool = False,
    forcar: bool = False,
    interativo: bool = True,
    trabalho: Optional[Trabalho] = None,
) -> list[ResultadoDia]:
    """Uma rodada de download (o modo insistente chama isto varias vezes)."""
    resultados: list[ResultadoDia] = []
    # No modo insistente a rodada nao e o fim do programa: cada uma nao deve
    # anunciar "fim" (o painel acharia que acabou e roubaria o foco entre as
    # rodadas). O `fim` de verdade e publicado por quem chamou.
    insistindo = bool(getattr(cfg, "modo_insistente", False)) and trabalho is not None

    def sinal_fim(texto: str = "Concluido") -> None:
        if not insistindo:
            sinal_painel("fim", texto)

    if not dias:
        print("Nenhum dia para processar.")
        sinal_fim("Nenhum dia para processar")
        return resultados
    print()
    print(f"Vao ser processados {len(dias)} dia(s).")
    print("IMPORTANTE: nao use o mouse/teclado enquanto a automacao estiver rodando.")
    print("Cada dia pode demorar varios minutos (a taxa do ERP varia: ~0,5 a 2 arquivos/s).")
    if interativo and not perguntar_sim("Comecar agora?", True):
        return resultados
    modo_bloco = normalizar_bloco(getattr(cfg, "bloco_modo", "dia"))
    if not teste and (int(cfg.abas) > 1 or modo_bloco != "dia"):
        return executar_lote_paralelo(
            erp, plan, estado, cfg, log, dias,
            forcar=forcar, trabalho=trabalho,
        )
    retentativas = max(0, int(getattr(cfg, "retentativas_falhas", 1)))
    fila = list(dias)
    parar = False
    alvo_rodada = {d.isoformat() for d in dias}

    def publicar() -> None:
        """Progresso para o painel (uma aba): dias feitos e o dia em curso."""
        try:
            feitos = {
                r.data.isoformat()
                for r in resultados
                if r.data.isoformat() in alvo_rodada
                and r.status in ("ok", "sem_registros")
            }
            sinal_progresso(
                total=len(alvo_rodada),
                concluidos=len(feitos),
                abas=[{
                    "aba": 1,
                    "fase": "livre" if parar else "salvando",
                    "dia": fmt_date(dia_atual) if dia_atual else "",
                }],
            )
        except Exception:
            pass

    dia_atual: Optional[date] = None
    for volta in range(retentativas + 1):
        if volta:
            print()
            print(
                f"*** Retentativa {volta}/{retentativas}: "
                f"{len(fila)} dia(s) que falharam ***"
            )
        for i, d in enumerate(list(fila), 1):
            checar_aborto()
            dia_atual = d
            publicar()
            print()
            print(f"--- Dia {i}/{len(fila)}: {fmt_date(d)} ---")
            # Modo trabalho (abas=1): avisa antes de pegar o mouse/teclado.
            # No teste o operador ja esta acompanhando: nao faz sentido esperar.
            if not teste:
                avisar_uso_do_pc(
                    cfg, log, f"Dia {i}/{len(fila)}: {fmt_date(d)}."
                )
            # pequena pausa para o usuario largar o mouse
            time.sleep(1.5)
            try:
                r = processar_dia(
                    erp, plan, estado, cfg, log, d, teste=teste, forcar=forcar,
                    confirmar=(
                        (lambda m: perguntar_sim(m, True)) if interativo else None
                    ),
                )
            except ErroSessaoERP as exc:
                # Queda de conexao: espera o ERP voltar e refaz o mesmo dia.
                # So interrompe a rodada se o ERP nao voltar (antes parava na
                # primeira oscilacao e o dia ficava pendente ate alguem notar).
                log.error(f"ERP sem conexao em {fmt_date(d)}: {exc}")
                tentativas_recon = max(
                    0, int(getattr(cfg, "tentativas_reconexao", 2))
                )
                refeito = False
                for tentativa in range(1, tentativas_recon + 1):
                    if not erp.aguardar_reconexao(
                        float(getattr(cfg, "espera_reconexao", 90) or 90), log
                    ):
                        break
                    log.warn(
                        f"Reconectado; refazendo {fmt_date(d)} "
                        f"(tentativa {tentativa}/{tentativas_recon})."
                    )
                    try:
                        erp.erro_sessao = False
                        erp.garantir_form(max(2, int(cfg.tentativas_tela)))
                        r = processar_dia(
                            erp, plan, estado, cfg, log, d, teste=teste,
                            forcar=forcar,
                            confirmar=(
                                (lambda m: perguntar_sim(m, True))
                                if interativo else None
                            ),
                        )
                        refeito = True
                        break
                    except ErroSessaoERP:
                        continue
                    except Exception as exc2:
                        log.error(f"Falha ao refazer {fmt_date(d)}: {exc2}")
                        r = ResultadoDia(
                            data=d, status="falha", mensagem=str(exc2),
                        )
                        refeito = True
                        break
                if refeito:
                    resultados = [x for x in resultados if x.data != d]
                    resultados.append(r)
                    if trabalho is not None and not teste:
                        trabalho.registrar(d, r)
                    publicar()
                    continue
                print()
                print(
                    "*** RODADA INTERROMPIDA: o ERP perdeu a conexao com o "
                    "servidor. ***"
                )
                print(
                    "Verifique a rede, faca login de novo no ERP e use "
                    "'Continuar trabalho' para retomar."
                )
                log.error(
                    f"Rodada interrompida: ERP sem conexao com o servidor ({exc})."
                )
                erp.sessao_expirada = True
                sinal_painel("fim", "Sessao do ERP expirou - faca login e continue")
                for d_restante in fila[i - 1:]:
                    if d_restante == d:
                        continue
                    estado.set(
                        d_restante, status="falha",
                        mensagem="rodada parada: sessao do ERP expirou",
                    )
                parar = True
                break
            # A retentativa substitui o resultado anterior do mesmo dia.
            resultados = [x for x in resultados if x.data != d]
            resultados.append(r)
            if trabalho is not None and not teste:
                trabalho.registrar(d, r)
            publicar()
            print(
                f">>> {fmt_date(d)}: {r.status} | marcados={r.marcados} | "
                f"arquivos={r.arquivos_dia or r.arquivos_novos} | {human_duration(r.duracao)}"
            )
            avisar_pc_liberado(
                cfg, log, f"{fmt_date(d)} concluido; pode usar o computador."
            )
            if r.status == "abortado":
                print("Processamento abortado pelo operador (F12); parando os proximos dias.")
                parar = True
                break
            if r.status == "falha" and interativo:
                if not perguntar_sim("Esse dia falhou. Continuar com os proximos?", True):
                    parar = True
                    break
        if parar or teste:
            break
        falhas = [r.data for r in resultados if r.status == "falha"]
        if not falhas or volta >= retentativas:
            break
        log.warn(
            f"Retentando {len(falhas)} dia(s) que falharam "
            f"({volta + 1}/{retentativas}): "
            + ", ".join(fmt_date(d) for d in falhas[:10])
            + ("..." if len(falhas) > 10 else "")
        )
        # Respiro para o ERP reconectar antes de refazer os dias.
        time.sleep(max(2.0, float(cfg.espera_pesquisa)))
        fila = falhas
    resultados.sort(key=lambda r: r.data)
    print()
    print("=" * 78)
    ok = sum(1 for r in resultados if r.ok)
    print(f"Resumo: {ok}/{len(resultados)} dia(s) concluido(s).")
    falhas_final = [r for r in resultados if r.status == "falha"]
    log.resumo(
        f"Rodada: {ok}/{len(resultados)} dia(s) concluido(s), "
        f"{len(falhas_final)} falha(s)."
    )
    if falhas_final:
        print(
            f"Dias que continuam em FALHA ({len(falhas_final)}): "
            + ", ".join(fmt_date(r.data) for r in falhas_final[:10])
            + ("..." if len(falhas_final) > 10 else "")
        )
        print("Use a opcao 'Retentar falhas' (ou --falhas) para tentar de novo.")
    if trabalho is not None and not teste:
        print(trabalho.resumo())
        pend = trabalho.pendentes()
        if not pend:
            print("TRABALHO CONCLUIDO! Nao faltam dias.")
        else:
            print(f"Proximo dia: {fmt_date(pend[0])}. Use a opcao de continuar.")
        print(f"Arquivo de trabalho: {trabalho.json_path}")
    print(f"Log: {log.caminho() or '(log detalhado desativado)'}")
    print("=" * 78)
    if cfg.mostrar_console:
        mostrar_console("Baixador XML - Adaptive Business")
    sinal_painel("fim", "Concluido")
    return resultados



def _escolher_trabalho() -> Optional[Trabalho]:
    lista = Trabalho.listar()
    if not lista:
        print("Nenhum trabalho encontrado em", TRABALHOS_DIR)
        return None
    print()
    for i, t in enumerate(lista, 1):
        print(f" {i} - {t.json_path.name}")
        print(f"     {t.resumo()}")
    print(" 0 - Voltar")
    try:
        n = int(input("Escolha o trabalho: ").strip())
    except (ValueError, EOFError):
        return None
    if n == 0 or not (1 <= n <= len(lista)):
        return None
    return lista[n - 1]


def _processar_trabalho(erp, plan, estado, cfg, log, trabalho: Trabalho) -> None:
    pend = trabalho.pendentes()
    print()
    print(trabalho.resumo())
    if not conferir_antes_de_continuar(trabalho, cfg, log, interativo=True):
        print("Continuacao cancelada; o trabalho nao foi alterado.")
        return
    if not pend:
        print("Trabalho concluido! Nao faltam dias.")
        print(f"Exporte as linhas mensais na opcao 3. Arquivo: {trabalho.json_path}")
        return
    print(f"Proximo dia: {fmt_date(pend[0])} | pendentes: {len(pend)}")
    limite = cfg.limite_periodo
    try:
        txt = input(f"Quantos dias processar nesta rodada? [{limite}] (0 = todos): ").strip()
        if txt:
            limite = int(txt)
    except (ValueError, EOFError):
        pass
    dias = pend[:limite] if limite > 0 else pend
    executar_lote(
        erp, plan, estado, cfg, log, dias,
        forcar=bool(trabalho.data.get("refazer")), trabalho=trabalho,
    )


def _retentar_falhas(erp, plan, estado, cfg, log, trabalho: Trabalho) -> None:
    """Processa SOMENTE os dias em FALHA do trabalho escolhido."""
    falhas = trabalho.falhas()
    print()
    print(trabalho.resumo())
    if not falhas:
        print("Nenhum dia em FALHA neste trabalho. Nada a retentar.")
        return
    print(f"Dias em FALHA ({len(falhas)}): "
          + ", ".join(fmt_date(d) for d in falhas[:10])
          + ("..." if len(falhas) > 10 else ""))
    limite = cfg.limite_periodo
    try:
        txt = input(
            f"Quantos dias retentar nesta rodada? [{limite}] (0 = todos): "
        ).strip()
        if txt:
            limite = int(txt)
    except (ValueError, EOFError):
        pass
    dias = falhas[:limite] if limite > 0 else falhas
    if not perguntar_sim(
        f"Retentar {len(dias)} dia(s) que falharam (refaz o dia no ERP)?", True
    ):
        return
    executar_lote(
        erp, plan, estado, cfg, log, dias,
        forcar=bool(trabalho.data.get("refazer")), trabalho=trabalho,
    )


def _contar_acervo(cfg: Config, log: Log) -> None:
    """Conta os XMLs do acervo pela data de emissao e compara com o trabalho."""
    t = _escolher_trabalho()
    if t is None:
        t = Trabalho.ultimo_para_conferencia()
    print()
    try:
        cont = conferir_contagem_acervo(cfg, log, trabalho=t)
        print(cont.resumo())
        for d, esp, nfe in cont.divergencias[:30]:
            print(
                f" DIVERGENCIA {fmt_date(d)}: JSON diz {esp}, "
                f"acervo tem {nfe} ({nfe - esp:+d})"
            )
        if len(cont.divergencias) > 30:
            print(f" ... e mais {len(cont.divergencias) - 30} dia(s).")
        print(f"CSV da contagem: {cont.csv}")
        print(f"Resumo completo: {cont.txt}")
    except Exception as exc:
        print(f"Nao consegui contar o acervo: {exc}")


def _contar_erp(erp: ERP, cfg: Config, log: Log) -> None:
    """Confere no ERP quantos registros existem por dia (somente leitura)."""
    t = _escolher_trabalho()
    if t is None:
        t = Trabalho.ultimo_para_conferencia()
    if not perguntar_sim(
        "Conferir no ERP os registros do periodo? "
        "Vai pesquisar dia a dia, marcar e desmarcar. NAO salva XML.",
        True,
    ):
        return
    dias = cfg.limite_periodo
    txt = ""
    try:
        txt = input(
            f"Quantos dias conferir nesta rodada? [{dias}] (0 = todos): "
        ).strip()
    except (ValueError, EOFError):
        pass
    limite = int(txt) if txt else dias
    print()
    ABORTADOR.iniciar(getattr(cfg, "atalho_abortar", "F12"))
    try:
        cont = conferir_contagem_erp(
            erp, cfg, log, trabalho=t,
            max_dias=max(0, limite),
        )
        print(cont.resumo())
        for d, esp, erp_n, st in cont.divergencias[:30]:
            print(
                f" DIVERGENCIA {fmt_date(d)} [{st}]: trabalho diz {esp}, "
                f"ERP tem {erp_n} ({erp_n - esp:+d})"
            )
        if len(cont.divergencias) > 30:
            print(f" ... e mais {len(cont.divergencias) - 30} dia(s).")
        for d, msg in list(sorted(cont.erros.items()))[:10]:
            print(f" ERRO {fmt_date(d)}: {msg}")
        print(f"CSV da conferencia: {cont.csv}")
        print(f"Resumo completo: {cont.txt}")
    except Exception as exc:
        print(f"Nao consegui conferir no ERP: {exc}")


def menu(cfg: Config, erp: ERP, plan: Optional[Planilha], estado: Estado, log: Log) -> None:
    hoje = date.today()
    while True:
        mostrar_cabecalho(cfg, erp)
        ultimo = Trabalho.carregar_ultimo()
        if ultimo:
            print(f" TRABALHO.....: {ultimo.json_path.name}")
            print(f"                {ultimo.resumo()}")
            print("=" * 78)
        print(" 1 - Criar/abrir trabalho de um PERIODO")
        print(" 2 - CONTINUAR um trabalho existente")
        print(" 3 - Exportar linhas mensais (1 linha por mes)")
        print(" 4 - Baixar uma data especifica (sem trabalho)")
        print(" 5 - Testar sem salvar")
        print(" 6 - Gerar pacote de diagnostico (suporte)")
        print(" 7 - Conferir acervo (auditoria, somente leitura)")
        print(" 8 - RETENTAR os dias em FALHA de um trabalho")
        print(" 9 - CONTAR XMLs do acervo por data de emissao (bater com o trabalho)")
        print("10 - CONFERIR no ERP os registros do periodo (bater com o trabalho)")
        print(" 0 - Sair")
        print()
        try:
            op = input("Escolha uma opcao: ").strip()
        except EOFError:
            return
        if op == "0":
            return
        if op == "1":
            try:
                ini_pad = parse_date_arg(cfg.periodo_inicio)
            except Exception:
                ini_pad = date(2021, 1, 1)
            try:
                fim_pad = parse_date_arg_fim(cfg.periodo_fim)
            except Exception:
                fim_pad = date(2021, 6, 30)
            print()
            print(f"Periodo padrao: {fmt_date(ini_pad)} a {fmt_date(fim_pad)}")
            inicio = escolher_data("Data inicial do periodo", ini_pad)
            fim = escolher_data("Data final do periodo", fim_pad, fim=True)
            if fim < inicio:
                print("A data final e menor que a inicial.")
                continue
            nome = Trabalho.nome_arquivo(
                cfg.base, inicio, fim, cfg.nome_empresa()
            )
            path = TRABALHOS_DIR / nome
            if path.exists():
                t = Trabalho.carregar(path)
                print()
                print("Ja existe um trabalho para esse periodo:")
                print(t.resumo())
                print(f"Arquivo: {t.json_path}")
                if perguntar_sim("Continuar esse trabalho?", True):
                    trabalho = t
                else:
                    if not perguntar_sim("Criar um NOVO trabalho para o mesmo periodo?", False):
                        continue
                    trabalho = Trabalho.criar(
                        cfg.base, inicio, fim, cfg.pasta_xml, plan, estado,
                        False, "",
                        cfg.empresa, cfg.nome_empresa(),
                    )
                    print("Novo trabalho:", trabalho.json_path)
            else:
                trabalho = Trabalho.criar(
                    cfg.base, inicio, fim, cfg.pasta_xml, plan, estado,
                    False, '', cfg.empresa, cfg.nome_empresa(),
                )
                print("Trabalho criado:", trabalho.json_path)
                print("Cada dia e uma linha no JSON; o final tem a exportacao mensal.")
            _processar_trabalho(erp, plan, estado, cfg, log, trabalho)
        elif op == "2":
            t = _escolher_trabalho()
            if t:
                _processar_trabalho(erp, plan, estado, cfg, log, t)
        elif op == "3":
            t = _escolher_trabalho()
            if not t:
                continue
            print()
            print("Linhas mensais (Mes;dia1;dia2;...;dia31):")
            for linha in t._linhas_exportacao():
                print("  " + linha)
            csv = t.exportar_csv()
            print()
            print(f"CSV salvo em: {csv}")
            print(f"No JSON, a chave 'exportacao_mensal' fica no final: {t.json_path}")
        elif op == "4":
            d = escolher_data("Data (dd/mm/aaaa)", hoje)
            executar_lote(erp, plan, estado, cfg, log, [d])
        elif op == "5":
            d = escolher_data("Data do teste (dd/mm/aaaa)", hoje)
            executar_lote(erp, plan, estado, cfg, log, [d], teste=True)
        elif op == "6":
            print()
            try:
                pacote = coletar_diagnostico("menu do operador", log)
                print(f"Pacote de diagnostico: {pacote}")
                print("Envie esse arquivo para o suporte.")
            except Exception as exc:
                print(f"Nao consegui gerar o pacote: {exc}")
        elif op == "7":
            if perguntar_sim(
                "Conferir TODOS os manifestos (inclusive dias pendentes)?", False
            ):                t = None
            else:
                t = _escolher_trabalho()
                if t is None:
                    t = Trabalho.ultimo_para_conferencia()
            print()
            try:
                au = auditar_acervo(
                    cfg, log, trabalho=t,
                    validar_xml=cfg.conferir_validar_xml,
                    checar_extras=True,
                )
                print(au.resumo())
                avisos = au.avisos_dias()
                if avisos:
                    print("AVISOS (nao bloqueiam):")
                    for aviso in avisos[:10]:
                        print(f" - {aviso}")
                if au.criticos():
                    print()
                    print("PROBLEMAS CRITICOS:")
                    for problema in au.criticos()[:30]:
                        print(f" - {problema}")
                print(f"Relatorios: {au.dir}")
            except Exception as exc:
                print(f"Nao consegui conferir o acervo: {exc}")
        elif op == "8":
            t = _escolher_trabalho()
            if t:
                _retentar_falhas(erp, plan, estado, cfg, log, t)
        elif op == "9":
            _contar_acervo(cfg, log)
        elif op == "10":
            _contar_erp(erp, cfg, log)
        else:
            print("Opcao invalida.")

# ---------------------------------------------------------------------------
# Diagnostico de suporte
# ---------------------------------------------------------------------------

DIAG_MAX_BYTES = 4 * 1024 * 1024
_DIAG_REDIGIR = (
    (re.compile(r"(?i)\b(senha|password|passwd|pwd|pass)\b\s*([=:])\s*[^;\s\"']+"),
     r"\1\2 ***"),
    (re.compile(r"(?i)\b(Bearer)\s+[A-Za-z0-9._\-]+"), r"\1 ***"),
    (re.compile(r"(?i)\b(api[_-]?key|token)\b\s*([=:])\s*[^;\s\"']+"),
     r"\1\2 ***"),
)
_CRASH_EM_ANDAMENTO = False


def _diag_ler_texto(path: Path, max_bytes: int = DIAG_MAX_BYTES) -> str:
    """Le texto tolerando UTF-8/UTF-16/ANSI e arquivos grandes (pega o final)."""
    try:
        size = path.stat().st_size
        with open(path, "rb") as f:
            if size > max_bytes:
                f.seek(size - max_bytes)
            raw = f.read()
    except Exception:
        return ""
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16", errors="replace")
    try:
        texto = raw.decode("utf-8-sig")
        return texto
    except UnicodeDecodeError:
        pass
    texto = raw.decode("utf-8", errors="replace")
    if texto.count("\ufffd") > 3:
        texto = raw.decode("cp1252", errors="replace")
    return texto


def _diag_tail(texto: str, linhas: int) -> str:
    if not texto:
        return ""
    partes = texto.splitlines()
    if linhas > 0 and len(partes) > linhas:
        omitidas = len(partes) - linhas
        return f"... ({omitidas} linhas omitidas) ...\n" + "\n".join(partes[-linhas:])
    return texto


def _diag_redigir(texto: str) -> str:
    for padrao, troca in _DIAG_REDIGIR:
        texto = padrao.sub(troca, texto)
    return texto


def _diag_juntar(zf: zipfile.ZipFile, nome: str, texto: str,
                 incluidos: list[str]) -> None:
    try:
        zf.writestr(nome, texto.encode("utf-8", errors="replace"))
        incluidos.append(nome)
    except Exception:
        pass


def _diag_arquivo(zf: zipfile.ZipFile, path: Path, nome: str,
                  incluidos: list[str], max_bytes: int = DIAG_MAX_BYTES,
                  redigir: bool = False, linhas: int = 0) -> bool:
    try:
        if not path.exists() or not path.is_file():
            return False
        if path.suffix.lower() in (".png", ".jpg", ".jpeg", ".zip"):
            if path.stat().st_size > max_bytes:
                return False
            zf.write(path, nome)
        else:
            texto = _diag_ler_texto(path, max_bytes)
            if redigir:
                texto = _diag_redigir(texto)
            if linhas:
                texto = _diag_tail(texto, linhas)
            _diag_juntar(zf, nome, texto, incluidos)
            return True
        incluidos.append(nome)
        return True
    except Exception:
        return False


def _diag_contar_xml(pasta: Path, limite: float = 4.0) -> tuple[int, bool]:
    """Conta XMLs da pasta destino sem travar; retorna (qtd, terminou)."""
    try:
        if not pasta.exists():
            return 0, True
    except Exception:
        return 0, True
    total = 0
    inicio = time.time()
    try:
        for _raiz, _dirs, arquivos in os.walk(pasta):
            total += sum(1 for a in arquivos if a.lower().endswith(".xml"))
            if time.time() - inicio > limite:
                return total, False
    except Exception:
        return total, False
    return total, True


def _diag_sistema(cfg: Config) -> list[str]:
    try:
        elevado = bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        elevado = False
    linhas = [
        f"Gerado em.....: {datetime.now():%d/%m/%Y %H:%M:%S}",
        f"Base..........: {cfg.base}",
        f"Pasta do app..: {APP_DIR}",
        f"Executavel....: {sys.executable}",
        f"Congelado(EXE): {bool(getattr(sys, 'frozen', False))}",
        f"Windows.......: {platform.platform()}",
        f"Python........: {platform.python_version()} ({platform.architecture()[0]})",
        f"Elevado.......: {'sim' if elevado else 'nao'}",
        f"Pasta XML.....: {cfg.pasta_xml}",
        f"Periodo.......: {cfg.periodo_inicio} a {cfg.periodo_fim}",
    ]
    try:
        livre = shutil.disk_usage(cfg.pasta_xml).free
        linhas.append(f"Espaco livre..: {livre / (1024 ** 3):.1f} GB na pasta XML")
    except Exception:
        pass
    qtd, terminou = _diag_contar_xml(Path(cfg.pasta_xml))
    linhas.append(
        f"XMLs na pasta.: {qtd}{'' if terminou else ' (contagem parcial)'}"
    )
    return linhas


def _diag_versao_arquivo(path: Path) -> str:
    """Versao do arquivo (FileVersion) via Win32, sem executar nada."""
    try:
        size = ctypes.windll.version.GetFileVersionInfoSizeW(str(path), None)
        if not size:
            return ""
        buf = ctypes.create_string_buffer(size)
        if not ctypes.windll.version.GetFileVersionInfoW(
            str(path), 0, size, buf
        ):
            return ""
        ptr = ctypes.c_void_p()
        tam = ctypes.c_uint()
        if not ctypes.windll.version.VerQueryValueW(
            buf, "\\", ctypes.byref(ptr), ctypes.byref(tam)
        ):
            return ""

        class VS_FIXEDFILEINFO(ctypes.Structure):
            _fields_ = [
                ("dwSignature", wt.DWORD),
                ("dwStrucVersion", wt.DWORD),
                ("dwFileVersionMS", wt.DWORD),
                ("dwFileVersionLS", wt.DWORD),
                ("dwProductVersionMS", wt.DWORD),
                ("dwProductVersionLS", wt.DWORD),
                ("dwFileFlagsMask", wt.DWORD),
                ("dwFileFlags", wt.DWORD),
                ("dwFileOS", wt.DWORD),
                ("dwFileType", wt.DWORD),
                ("dwFileSubtype", wt.DWORD),
                ("dwFileDateMS", wt.DWORD),
                ("dwFileDateLS", wt.DWORD),
            ]

        info = ctypes.cast(ptr, ctypes.POINTER(VS_FIXEDFILEINFO)).contents
        ms, ls = info.dwFileVersionMS, info.dwFileVersionLS
        return f"{ms >> 16}.{ms & 0xFFFF}.{ls >> 16}.{ls & 0xFFFF}"
    except Exception:
        return ""


def _diag_erp(cfg: Config, log: Log) -> tuple[list[str], Optional[dict]]:
    linhas: list[str] = []
    info: Optional[dict] = None
    try:
        janelas = ERP.listar_janelas(cfg.base)
        if not janelas:
            janelas = ERP.listar_janelas("")
        if not janelas:
            linhas.append("ERP...........: nenhuma janela encontrada")
            return linhas, None
        j = janelas[0]
        erp = ERP(cfg, log)
        erp.hwnd, erp.pid, erp.titulo = j.hwnd, j.pid, j.titulo
        exe = erp._descobrir_exe()
        if exe is not None:
            erp.exe_path = exe
            candidato = exe.parent / "log" / "log_BackOffice.txt"
            if candidato.exists():
                erp.log_path = candidato
        conexao = erp.conexao_servidor_ativa()
        linhas.append(f"ERP janela....: {j.titulo}")
        linhas.append(f"ERP PID.......: {j.pid}")
        linhas.append(f"ERP EXE.......: {exe}")
        if exe is not None:
            versoes = []
            for nome in ("BackOffice.exe", "BackOffice.dll", "Fiscal.dll",
                         "Automacao.dll"):
                arq = exe.parent / nome
                if arq.exists():
                    v = _diag_versao_arquivo(arq) or "?"
                    try:
                        quando = datetime.fromtimestamp(
                            arq.stat().st_mtime
                        ).strftime("%d/%m/%Y")
                    except Exception:
                        quando = "?"
                    versoes.append(f"{nome} {v} ({quando})")
            if versoes:
                linhas.append("ERP versao....: " + " | ".join(versoes))
        linhas.append(f"ERP log.......: {erp.log_path}")
        linhas.append(
            "Conexao ERP...: "
            + {True: "ativa", False: "SEM conexao", None: "indeterminada"}[conexao]
            + f" (porta {getattr(cfg, 'erp_porta', 7459)})"
        )
        if erp.log_path and erp.log_path.exists():
            try:
                st = erp.log_path.stat()
                linhas.append(
                    f"ERP log tam...: {st.st_size} bytes | "
                    f"modificado {datetime.fromtimestamp(st.st_mtime):%d/%m/%Y %H:%M:%S}"
                )
            except Exception:
                pass
        info = {
            "pid": j.pid,
            "exe": str(exe) if exe else "",
            "log": str(erp.log_path) if erp.log_path else "",
        }
        # Arquivos de log rotacionados
        if erp.log_path:
            pasta_arq = erp.log_path.parent / "arquivos"
            try:
                if pasta_arq.exists():
                    linhas.append(f"ERP arquivos..: {pasta_arq}")
            except Exception:
                pass
    except Exception as exc:
        linhas.append(f"ERP...........: erro ao inspecionar ({exc})")
        info = None
    return linhas, info


def _diag_trabalhos() -> tuple[list[str], list[tuple[str, str, str]]]:
    linhas: list[str] = []
    resumo: list[tuple[str, str, str]] = []
    try:
        arquivos = sorted(
            Trabalho.arquivos(),
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
    except Exception:
        arquivos = []
    for path in arquivos:
        try:
            t = Trabalho(path)
            if not t.data:
                continue
            c = t.contagem()
            total = sum(c.values())
            linhas.append(
                f"{path.name}: {fmt_date(t.inicio())} a {fmt_date(t.fim())} | "
                f"{total} dias | OK {c.get(Trabalho.STATUS_OK, 0)} | "
                f"falhas {c.get(Trabalho.STATUS_FALHA, 0)} | "
                f"abortados {c.get(Trabalho.STATUS_ABORTADO, 0)} | "
                f"sem registros {c.get(Trabalho.STATUS_SEM, 0)} | "
                f"pendentes {c.get(Trabalho.STATUS_PENDENTE, 0)}"
            )
            resumo.append((
                path.name,
                f"{t.inicio()} a {t.fim()}",
                f"{t.resumo()}",
            ))
        except Exception as exc:
            linhas.append(f"{path.name}: nao consegui ler ({exc})")
    return linhas, resumo


def _diag_manifestos(zf: zipfile.ZipFile, incluidos: list[str]) -> list[str]:
    linhas: list[str] = []
    csv_linhas = ["data;marcados;arquivos_no_manifesto;completo"]
    try:
        arquivos = sorted(MANIFESTOS_DIR.glob("*.json"))
    except Exception:
        arquivos = []
    for path in arquivos:
        try:
            dados = json.loads(path.read_text(encoding="utf-8"))
            marcados = int(dados.get("marcados", 0))
            qtd = len(dados.get("arquivos", []) or [])
            csv_linhas.append(
                f"{dados.get('data', path.stem)};{marcados};{qtd};"
                f"{'sim' if marcados and qtd >= marcados else 'nao'}"
            )
        except Exception:
            continue
    linhas.append(f"Manifestos....: {max(0, len(csv_linhas) - 1)} dia(s)")
    _diag_juntar(zf, "manifestos/resumo.csv", "\n".join(csv_linhas) + "\n", incluidos)
    # Manifestos completos (uteis para conferir XMLs faltantes), com limite.
    # Prioriza os dias em FALHA e os mais recentes, que sao os que costumam
    # importar no diagnostico.
    def _prioridade(path: Path) -> tuple[int, str]:
        try:
            dados = json.loads(path.read_text(encoding="utf-8"))
            marcados = int(dados.get("marcados", 0))
            qtd = len(dados.get("arquivos", []) or [])
            completo = 1 if (marcados and qtd >= marcados) else 0
        except Exception:
            completo = 0
        return (completo, path.name)

    try:
        selecionados = sorted(arquivos, key=_prioridade)[:60]
    except Exception:
        selecionados = arquivos[-60:]
    for path in selecionados:
        _diag_arquivo(zf, path, f"manifestos/{path.name}", incluidos,
                      max_bytes=512 * 1024)
    return linhas


def _diag_ultimas_linhas_csv(path: Path, n: int) -> list[str]:
    texto = _diag_ler_texto(path, 512 * 1024)
    if not texto:
        return []
    return [l for l in texto.splitlines() if l.strip()][-n:]


def coletar_diagnostico(
    motivo: str = "", log: Optional[Log] = None, incluir_xml: bool = True
) -> Path:
    """Monta um pacote ZIP com tudo que é necessário para analisar um erro."""
    fechar = False
    if log is None:
        log = Log(echo=False)
        fechar = True
    try:
        DIAGNOSTICOS_DIR.mkdir(parents=True, exist_ok=True)
        cfg = Config.load()
        nome = f"diagnostico_{datetime.now():%Y%m%d_%H%M%S}.zip"
        destino = DIAGNOSTICOS_DIR / nome
        incluidos: list[str] = []
        sistema = _diag_sistema(cfg)
        erp_linhas, erp_info = _diag_erp(cfg, log)
        trabalho_linhas, _resumo_t = _diag_trabalhos()

        with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED,
                             compresslevel=6) as zf:
            # Configuracao e estado
            _diag_arquivo(zf, CONFIG_PATH, "config.json", incluidos)
            _diag_arquivo(zf, STATE_PATH, "estado.json", incluidos)
            _diag_arquivo(zf, PROGRESS_PATH, "progresso.json", incluidos)

            # Trabalhos (fonte da verdade)
            for path in sorted(Trabalho.arquivos()):
                _diag_arquivo(zf, path, f"trabalhos/{path.name}", incluidos,
                              max_bytes=8 * 1024 * 1024)

            # Logs da automacao
            logs_auto = sorted(
                LOG_DIR.glob("automacao_*.log"),
                key=lambda p: p.stat().st_mtime, reverse=True,
            )[:10]
            for path in logs_auto:
                _diag_arquivo(zf, path, f"logs/{path.name}", incluidos,
                              max_bytes=8 * 1024 * 1024)
            for nome_csv in ("historico.csv", "dialogos_erp.csv",
                             "erros_erp.csv"):
                _diag_arquivo(zf, LOG_DIR / nome_csv, f"logs/{nome_csv}",
                              incluidos)
            for path in sorted(LOG_DIR.glob("crash_*.txt"))[-10:]:
                _diag_arquivo(zf, path, f"logs/{path.name}", incluidos)

            # Ultimas conferencias do acervo
            try:
                conferencias = sorted(
                    CONFERENCIAS_DIR.glob("*"),
                    key=lambda p: p.stat().st_mtime, reverse=True,
                )[:8]
            except Exception:
                conferencias = []
            for path in conferencias:
                _diag_arquivo(
                    zf, path, f"conferencias/{path.name}", incluidos,
                    max_bytes=8 * 1024 * 1024,
                )

            paineis = sorted(
                LOG_DIR.glob("painel_*.log"),
                key=lambda p: p.stat().st_mtime, reverse=True,
            )[:5]
            for path in paineis:
                _diag_arquivo(zf, path, f"logs/{path.name}", incluidos,
                              linhas=2000)

            # Prints e OCR dos dialogos do ERP
            pasta_dlg = LOG_DIR / "dialogos_erp"
            if pasta_dlg.exists():
                arquivos_dlg = sorted(
                    (p for p in pasta_dlg.iterdir() if p.is_file()),
                    key=lambda p: p.stat().st_mtime, reverse=True,
                )[:120]
                for path in arquivos_dlg:
                    _diag_arquivo(
                        zf, path, f"logs/dialogos_erp/{path.name}", incluidos,
                        max_bytes=3 * 1024 * 1024,
                    )

            # Manifestos
            erp_manifestos = _diag_manifestos(zf, incluidos)

            # Log do ERP (BackOffice)
            if erp_info and erp_info.get("log"):
                log_erp = Path(erp_info["log"])
                texto = _diag_ler_texto(log_erp, 8 * 1024 * 1024)
                _diag_juntar(
                    zf, "erp/log_BackOffice_ultimas.txt",
                    _diag_tail(texto, 5000), incluidos,
                )
                erros = [
                    l for l in texto.splitlines()
                    if "|Error|" in l or "|Fatal|" in l
                ]
                _diag_juntar(
                    zf, "erp/log_BackOffice_erros.txt",
                    "\n".join(erros[-2000:]), incluidos,
                )
                pasta_arq = log_erp.parent / "arquivos"
                if pasta_arq.exists():
                    lista = []
                    for p in sorted(pasta_arq.glob("*")):
                        try:
                            lista.append(f"{p.name};{p.stat().st_size}")
                        except Exception:
                            lista.append(p.name)
                    _diag_juntar(
                        zf, "erp/log_arquivos.txt",
                        "\n".join(lista), incluidos,
                    )
                exe_dir = log_erp.parent.parent
                _diag_arquivo(
                    zf, exe_dir / "NLog.config", "erp/NLog.config", incluidos,
                )
                _diag_arquivo(
                    zf, exe_dir / "debug.log", "erp/debug_ultimas.txt",
                    incluidos, linhas=1500, redigir=True,
                )

            # Resumo legivel
            resumo = [
                "DIAGNOSTICO DO BAIXADOR XML",
                "=" * 60,
                f"Motivo........: {motivo or 'solicitado manualmente'}",
                "",
                "--- SISTEMA ---",
                *sistema,
                "",
                "--- ERP ---",
                *erp_linhas,
                "",
                "--- TRABALHOS ---",
                *(trabalho_linhas or ["(nenhum trabalho encontrado)"]),
                "",
                "--- MANIFESTOS ---",
                *erp_manifestos,
                "",
                "--- ULTIMOS ERROS DO ERP (catalogo) ---",
                *(_diag_ultimas_linhas_csv(LOG_DIR / "erros_erp.csv", 25)
                  or ["(nenhum)"]),
                "",
                "--- ULTIMOS DIALOGOS DO ERP ---",
                *(_diag_ultimas_linhas_csv(LOG_DIR / "dialogos_erp.csv", 15)
                  or ["(nenhum)"]),
                "",
                "--- ULTIMAS LINHAS DO LOG DA AUTOMACAO ---",
                _diag_tail(_diag_ler_texto(log.path, 512 * 1024), 80) or "(vazio)",
                "",
                "--- ARQUIVOS INCLUIDOS NO ZIP ---",
                *incluidos,
                "",
            ]
            _diag_juntar(zf, "resumo.txt", "\n".join(resumo), incluidos)
        return destino
    finally:
        if fechar:
            log.close()


def _diag_crash(tipo, valor, tb, log: Optional[Log],
                origem: str = "principal") -> None:
    global _CRASH_EM_ANDAMENTO
    if _CRASH_EM_ANDAMENTO:
        return
    _CRASH_EM_ANDAMENTO = True
    try:
        LOG_DIR.mkdir(parents=True, exist_ok=True)
        agora = datetime.now()
        caminho = LOG_DIR / f"crash_{agora:%Y%m%d_%H%M%S}.txt"
        texto = [
            "FALHA NAO TRATADA NO BAIXADOR XML",
            "=" * 60,
            f"Data/hora: {agora:%d/%m/%Y %H:%M:%S}",
            f"Origem...: {origem}",
            f"App......: {APP_DIR}",
            f"Windows..: {platform.platform()}",
            f"Python...: {platform.python_version()}",
            "",
            _diag_texto_excecao(tipo, valor, tb),
        ]
        try:
            caminho.write_text("\n".join(texto), encoding="utf-8")
        except Exception:
            pass
        if log is not None:
            log.error(
                f"FALHA NAO TRATADA ({origem}): {tipo.__name__ if tipo else '?'}: {valor}"
            )
            log.error(f"Detalhes em {caminho}")
        print()
        print("*** FALHA NAO TRATADA ***")
        print(f"Detalhes salvos em: {caminho}")
        try:
            pacote = coletar_diagnostico(
                f"falha nao tratada ({origem}): "
                f"{getattr(tipo, '__name__', tipo)}: {valor}",
                log,
            )
            print(f"Pacote de diagnostico: {pacote}")
            print("Envie esse ZIP para o suporte.")
        except Exception as exc:
            print(f"Nao consegui montar o pacote de diagnostico: {exc}")
    finally:
        _CRASH_EM_ANDAMENTO = False


def _diag_texto_excecao(tipo, valor, tb) -> str:
    try:
        return "".join(traceback.format_exception(tipo, valor, tb))
    except Exception:
        return f"{tipo}: {valor}"


def instalar_captura_global(log: Log) -> None:
    """Garante que qualquer erro nao tratado vire log + pacote de diagnostico."""

    def principal(tipo, valor, tb):
        _diag_crash(tipo, valor, tb, log, "principal")

    def em_thread(args):
        nome = "?"
        try:
            nome = args.thread.name if args.thread else "?"
        except Exception:
            pass
        _diag_crash(
            args.exc_type, args.exc_value, args.exc_traceback, log,
            f"thread {nome}",
        )

    sys.excepthook = principal
    threading.excepthook = em_thread


# ---------------------------------------------------------------------------
# Conferencia do acervo (somente leitura)
# ---------------------------------------------------------------------------

def manifesto_path(base: str, d: date, empresa: str = "") -> Path:
    slug = re.sub(r"[^0-9A-Za-z_-]+", "_", base or "base")
    extra = ""
    if empresa:
        extra = "_" + re.sub(r"[^0-9A-Za-z_-]+", "_", empresa)
    return MANIFESTOS_DIR / f"{slug}{extra}_{d:%Y-%m-%d}.json"


def _dias_com_xml_no_mes(
    pasta: Path, ano: int, mes: int, workers: int = 16
) -> set[date]:
    """Datas de emissao presentes no mes, numa passada so pelo acervo.

    Antes, cada dia consultado varria a pasta do mes inteira e abria cada XML
    de novo (`_xmls_do_dia_no_acervo`). Com 86 dias do mesmo mes isso dava
    ~18 minutos travado na interface. Aqui a pasta e listada UMA vez e serve
    para todos os dias do mes.

    A leitura dos XMLs roda em varias threads porque o custo e de DISCO (abrir
    e ler o comeco de cada arquivo), nao de CPU: medido em 10.800 XMLs, caiu de
    65 s para ~1,7 s. A data sai de `ler_xml_resumo`, que le so o comeco de
    cada arquivo e e o que o resto do programa ja usa.
    """
    alvo = norm_text(MESES_PT[mes])
    achados: set[date] = set()
    arquivos: list[Path] = []
    try:
        if not pasta.exists():
            return achados
        for empresa in pasta.iterdir():
            try:
                if not empresa.is_dir():
                    continue
                pasta_ano = empresa / str(ano)
                if not pasta_ano.is_dir():
                    continue
                for pasta_mes in pasta_ano.iterdir():
                    try:
                        if not pasta_mes.is_dir():
                            continue
                        if norm_text(pasta_mes.name) != alvo:
                            continue
                        for raiz, _dirs, nomes in os.walk(pasta_mes):
                            for nome in nomes:
                                if nome.lower().endswith(".xml"):
                                    arquivos.append(Path(raiz) / nome)
                    except OSError:
                        continue
            except OSError:
                continue
    except Exception:
        pass
    if not arquivos:
        return achados

    def ler(path: Path) -> Optional[date]:
        try:
            _tipo, _chave, data, _prob = ler_xml_resumo(path, validar=False)
            return data
        except Exception:
            return None

    if len(arquivos) < 50 or workers <= 1:
        for path in arquivos:
            data = ler(path)
            if data is not None:
                achados.add(data)
        return achados

    try:
        from concurrent.futures import ThreadPoolExecutor

        with ThreadPoolExecutor(max_workers=max(1, int(workers))) as pool:
            for data in pool.map(ler, arquivos, chunksize=64):
                if data is not None:
                    achados.add(data)
    except Exception:
        # Sem threads: cai para a leitura simples (mais lenta, mas funciona).
        for path in arquivos:
            data = ler(path)
            if data is not None:
                achados.add(data)
    return achados


def _xmls_do_dia_no_acervo(pasta: Path, d: date, limite: int = 1) -> int:
    """Quantos XMLs com data de emissao `d` existem na pasta do acervo.

    Usado como prova contra um "SEM REGISTROS" falso. Olha so as pastas do
    mes (o ERP grava em EMPRESA/ANO/MES/MODELO), entao nao e uma varredura
    gigante: para no `limite` encontrado.
    """
    alvo = norm_text(MESES_PT[d.month])
    achados = 0
    try:
        if not pasta.exists():
            return 0
        for empresa in pasta.iterdir():
            try:
                if not empresa.is_dir():
                    continue
                pasta_ano = empresa / str(d.year)
                if not pasta_ano.is_dir():
                    continue
                for pasta_mes in pasta_ano.iterdir():
                    try:
                        if not pasta_mes.is_dir():
                            continue
                        if norm_text(pasta_mes.name) != alvo:
                            continue
                        for raiz, _dirs, nomes in os.walk(pasta_mes):
                            for nome in nomes:
                                if not nome.lower().endswith(".xml"):
                                    continue
                                p = Path(raiz) / nome
                                if ERP._data_xml(p) == d:
                                    achados += 1
                                    if achados >= limite:
                                        return achados
                    except OSError:
                        continue
            except OSError:
                continue
    except Exception:
        pass
    return achados


def pasta_do_trabalho(trabalho: Optional["Trabalho"], cfg: "Config") -> Path:
    """Pasta do acervo a usar para um trabalho, sem depender da maquina.

    Ordem: pasta gravada no trabalho (expandida) se existir; senao a do
    config.json; por fim o padrao do usuario. Config copiado de outro perfil
    (C:\\Users\\Outro\\...) e corrigido por `expandir_caminho`.
    """
    candidatos: list[Path] = []
    if trabalho is not None:
        bruto = str(trabalho.data.get("pasta_xml") or "").strip()
        if bruto:
            candidatos.append(expandir_caminho(bruto))
    try:
        candidatos.append(Path(cfg.pasta_xml))
    except Exception:
        pass
    # Acervo sugerido da instancia (Documentos\<instancia>), caso o config
    # ainda aponte para a pasta antiga fixa.
    try:
        candidatos.append(pasta_instancia(cfg.base))
    except Exception:
        pass
    candidatos.append(pasta_xml_padrao())
    for pasta in candidatos:
        try:
            if pasta.exists():
                return pasta
        except OSError:
            continue
    return candidatos[0] if candidatos else pasta_xml_padrao()


@dataclass
class AuditoriaDia:
    data: Optional[date]
    status: str = ""
    marcados: int = 0
    arquivos: int = 0
    nfe: int = 0
    documentos: int = 0
    eventos: int = 0
    outros: int = 0
    ausentes: int = 0
    vazios: int = 0
    invalidos: int = 0
    sem_chave: int = 0
    chave_divergente: int = 0
    duplicados: int = 0
    problemas: list[str] = field(default_factory=list)
    pode_bloquear: bool = True

    def critico(self) -> bool:
        if not self.pode_bloquear:
            return False
        return bool(
            self.ausentes
            or self.vazios
            or self.invalidos
            or self.sem_chave
            or self.chave_divergente
            or self.duplicados
            or (self.marcados > 0 and self.documentos < self.marcados)
        )

    def resumo_linha(self) -> str:
        dia = fmt_date(self.data) if self.data else "?"
        if self.problemas:
            situacao = "CRITICO" if self.critico() else "aviso"
        else:
            situacao = "ok"
        base = (
            f"{dia} [{self.status}] marcados={self.marcados} "
            f"NF-e={self.documentos} eventos={self.eventos} "
            f"arquivos={self.arquivos}"
        )
        if self.problemas:
            base += " | " + "; ".join(self.problemas)
        return f"{situacao}: {base}"


@dataclass
class Auditoria:
    base: str
    pasta_xml: Path
    dir: Path
    iniciado: datetime
    dias: list[AuditoriaDia] = field(default_factory=list)
    problemas_globais: list[str] = field(default_factory=list)
    avisos: list[str] = field(default_factory=list)
    extras: int = 0
    indice: Optional[Path] = None
    csv_dias: Optional[Path] = None
    csv_problemas: Optional[Path] = None
    txt_resumo: Optional[Path] = None

    def criticos(self) -> list[str]:
        out = list(self.problemas_globais)
        for a in self.dias:
            if a.critico():
                dia = fmt_date(a.data) if a.data else "?"
                detalhe = "; ".join(a.problemas[:8]) or "divergencia"
                if len(a.problemas) > 8:
                    detalhe += f"; ... mais {len(a.problemas) - 8}"
                if len(detalhe) > 500:
                    detalhe = detalhe[:500] + "..."
                out.append(f"{dia}: {detalhe}")
        return out

    def avisos_dias(self) -> list[str]:
        out = []
        for a in self.dias:
            if a.problemas and not a.critico():
                linha = a.resumo_linha()
                if len(linha) > 350:
                    linha = linha[:350] + "..."
                out.append(linha)
        out.extend(self.avisos)
        return out

    def resumo(self) -> str:
        n_dias = len(self.dias)
        n_ok = sum(1 for a in self.dias if a.status == "OK")
        nfe = sum(a.documentos for a in self.dias)
        eventos = sum(a.eventos for a in self.dias)
        arquivos = sum(a.arquivos for a in self.dias)
        criticos = len(self.criticos())
        avisos = len(self.avisos_dias())
        sem_manifesto = sum(
            1 for a in self.dias
            if any("sem manifesto" in p for p in a.problemas)
        )
        linhas = [
            f"Conferencia: {n_dias} dia(s) manifesto(s), {n_ok} OK | "
            f"{nfe} NF-e | {eventos} evento(s) | {arquivos} arquivo(s) | "
            f"criticos={criticos} avisos={avisos}"
        ]
        if sem_manifesto:
            linhas.append(
                f"Sem manifesto para auditar: {sem_manifesto} dia(s) "
                "(nao bloqueiam, mas nao foram conferidos)"
            )
        if self.indice is not None:
            linhas.append(f"Indice: {self.indice}")
        if self.csv_dias is not None:
            linhas.append(f"Relatorio: {self.csv_dias}")
        if self.txt_resumo is not None:
            linhas.append(f"Resumo: {self.txt_resumo}")
        return "\n".join(linhas)


def _auditar_manifesto(
    caminho: Path,
    pasta: Path,
    status: str,
    validar_xml: bool,
    writer_dias,
    writer_problemas,
    writer_indice,
    chaves_globais: dict[str, tuple[Optional[date], str]],
    pode_bloquear: bool,
    log: Optional[Log] = None,
) -> AuditoriaDia:
    dados = json.loads(caminho.read_text(encoding="utf-8"))
    dia_txt = str(dados.get("data") or "")
    try:
        dia = date.fromisoformat(dia_txt)
    except ValueError:
        dia = None
    a = AuditoriaDia(
        data=dia,
        status=status,
        marcados=safe_int(dados.get("marcados")),
        pode_bloquear=pode_bloquear,
    )
    vistos: dict[str, str] = {}
    arquivos = list(dados.get("arquivos") or [])
    for pos, rel in enumerate(arquivos, 1):
        p = pasta / Path(rel)
        tipo, chave, problema = classificar_xml(p, validar=validar_xml)
        try:
            tam = p.stat().st_size if p.exists() else 0
        except OSError:
            tam = 0
        if tipo == "ausente":
            a.ausentes += 1
        elif tipo == "vazio":
            a.vazios += 1
        elif tipo == "invalido":
            a.invalidos += 1
        elif tipo == "nfe":
            a.nfe += 1
            if chave:
                if chave in vistos:
                    a.duplicados += 1
                    problema = (
                        (problema + "; ") if problema else ""
                    ) + f"chave repetida ({vistos[chave]})"
                else:
                    vistos[chave] = rel
                    anterior = chaves_globais.get(chave)
                    if anterior and anterior[0] != dia:
                        a.problemas.append(
                            "chave tambem no dia "
                            f"{fmt_date(anterior[0]) if anterior[0] else '?'}"
                        )
                    chaves_globais.setdefault(chave, (dia, rel))
        elif tipo == "evento":
            a.eventos += 1
        else:
            a.outros += 1
        if problema:
            if "sem chave" in problema:
                a.sem_chave += 1
            if "difere" in problema:
                a.chave_divergente += 1
        if tipo in ("ausente", "vazio", "invalido"):
            a.problemas.append(f"{rel}: {problema or tipo}")
        elif problema:
            a.problemas.append(f"{rel}: {problema}")

        resultado = problema or "ok"
        writer_indice.writerow([
            dia_txt, status, rel, tipo, chave, tam, resultado,
        ])
        if resultado != "ok" or tipo == "outro":
            writer_problemas.writerow([
                dia_txt, rel, tipo, chave, resultado,
            ])
        if log is not None and pos % 1000 == 0:
            log.info(
                f"Conferindo {dia_txt}: {pos}/{len(arquivos)} arquivo(s)..."
            )

    a.arquivos = len(arquivos)
    a.documentos = len(vistos)
    if a.marcados > 0 and a.documentos < a.marcados:
        a.problemas.insert(
            0,
            f"faltam {a.marcados - a.documentos} NF-e "
            f"(unicas={a.documentos}, marcados={a.marcados})",
        )
    elif a.marcados > 0 and a.documentos > a.marcados:
        a.problemas.append(
            f"{a.documentos - a.marcados} NF-e a mais que os {a.marcados} marcados"
        )
    elif a.marcados == 0 and a.nfe > 0:
        a.problemas.append("ha NF-e sem 'marcados' no manifesto")

    if a.problemas:
        writer_problemas.writerow([
            dia_txt, "-", "-", "-", " | ".join(a.problemas),
        ])
    writer_dias.writerow([
        dia_txt, status, a.marcados, a.arquivos, a.nfe, a.documentos,
        a.eventos, a.outros, a.ausentes, a.vazios, a.invalidos,
        a.sem_chave, a.chave_divergente, a.duplicados,
        "sim" if a.critico() else "nao",
        " | ".join(a.problemas),
    ])
    return a


def _conferencia_status_map(trabalho: Optional[Trabalho]) -> dict[str, str]:
    if trabalho is None:
        return {}
    try:
        return {
            iso: str(item.get("status") or "")
            for iso, item in (trabalho.data.get("dias") or {}).items()
        }
    except Exception:
        return {}


def auditar_acervo(
    cfg: Config,
    log: Optional[Log] = None,
    *,
    trabalho: Optional[Trabalho] = None,
    validar_xml: bool = True,
    checar_extras: bool = False,
) -> Auditoria:
    """Audita manifestos x acervo. Nao altera trabalho, manifesto ou XML."""
    CONFERENCIAS_DIR.mkdir(parents=True, exist_ok=True)
    base = str(
        (trabalho.data.get("base") if trabalho is not None else "") or cfg.base
    )
    # Manifestos sao por trabalho: usam a empresa gravada nele (ou a escolhida).
    # Aqui `empresa` e sempre o SLUG ("emp001"), que e o que compoe o nome do
    # arquivo do manifesto.
    empresa = Empresa.slug_de(str(
        (trabalho.data.get("empresa") if trabalho is not None else "")
        or cfg.sufixo_empresa()
    ))
    # A pasta gravada no trabalho pode ser de outra maquina (usuario antigo).
    # `pasta_do_trabalho` corrige C:\Users\Outro\... e cai para o config.json
    # quando o caminho original nao existe, em vez de acusar todos os dias como
    # "arquivo ausente" e bloquear a continuacao por engano.
    pasta = pasta_do_trabalho(trabalho, cfg)
    pasta_trabalho = Path(
        (trabalho.data.get("pasta_xml") if trabalho is not None else "")
        or cfg.pasta_xml
    )
    agora = datetime.now()
    stamp = agora.strftime("%Y%m%d_%H%M%S")
    slug = re.sub(r"[^0-9A-Za-z_-]+", "_", base or "base")
    au = Auditoria(
        base=base,
        pasta_xml=pasta,
        dir=CONFERENCIAS_DIR,
        iniciado=agora,
    )
    if trabalho is not None and pasta != pasta_trabalho:
        au.avisos.append(
            f"a pasta gravada no trabalho ({pasta_trabalho}) nao foi usada; "
            f"conferi pela pasta ({pasta})"
        )
        if log is not None:
            log.warn(
                "Pasta gravada no trabalho indisponivel "
                f"({pasta_trabalho}); usando {pasta}."
            )
    if not pasta.exists():
        au.problemas_globais.append(
            f"pasta do acervo nao encontrada: {pasta} "
            "(nao da para conferir nenhum dia)"
        )
        if log is not None:
            log.error(f"Pasta do acervo nao encontrada: {pasta}")
    au.indice = CONFERENCIAS_DIR / (
        f"indice_{slug}_{'todos' if trabalho is None else 'ok'}.csv"
    )
    au.csv_dias = CONFERENCIAS_DIR / f"conferencia_{slug}_{stamp}.csv"
    au.csv_problemas = CONFERENCIAS_DIR / f"problemas_{slug}_{stamp}.csv"
    au.txt_resumo = CONFERENCIAS_DIR / f"resumo_{slug}_{stamp}.txt"

    mapa_status = _conferencia_status_map(trabalho)
    if not mapa_status:
        ref = Trabalho.ultimo_para_conferencia()
        if ref is not None and str(ref.data.get("base") or "") == base:
            mapa_status = _conferencia_status_map(ref)
    alvos: list[tuple[date, Path, str, bool]] = []
    sem_manifesto: list[AuditoriaDia] = []

    if trabalho is not None:
        for iso, item in sorted((trabalho.data.get("dias") or {}).items()):
            if item.get("status") != Trabalho.STATUS_OK:
                continue
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            mp = manifesto_path(base, d, empresa)
            if not mp.exists():
                a = AuditoriaDia(
                    data=d,
                    status="OK",
                    marcados=safe_int(item.get("registros")),
                    problemas=[
                        "status OK no trabalho, mas sem manifesto; "
                        "nao foi possivel auditar"
                    ],
                    pode_bloquear=False,
                )
                au.dias.append(a)
                sem_manifesto.append(a)
            else:
                alvos.append((d, mp, "OK", True))
        # Dias aceitos como SEM REGISTROS merecem uma segunda olhada: se a
        # pasta do acervo tem XMLs daquele dia, o "0 registros" foi falso
        # (aconteceu com o grid do ERP ainda carregando).
        for iso, item in sorted((trabalho.data.get("dias") or {}).items()):
            if item.get("status") != Trabalho.STATUS_SEM:
                continue
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            no_acervo = _xmls_do_dia_no_acervo(pasta, d, limite=1)
            if no_acervo:
                a = AuditoriaDia(
                    data=d,
                    status="SEM REGISTROS",
                    marcados=0,
                    problemas=[
                        "marcado como SEM REGISTROS, mas existe XML do dia "
                        "no acervo; confira e refaca o dia (--forcar)"
                    ],
                    pode_bloquear=False,
                )
                au.dias.append(a)
                if log is not None:
                    log.warn(
                        f"{fmt_date(d)}: trabalho diz SEM REGISTROS, mas achei "
                        "XML desse dia no acervo."
                    )
    else:
        padrao = f"{slug}_{empresa}_*.json" if empresa else f"{slug}_*.json"
        for mp in sorted(MANIFESTOS_DIR.glob(padrao)):
            try:
                dados = json.loads(mp.read_text(encoding="utf-8"))
                d = date.fromisoformat(str(dados.get("data") or ""))
            except (ValueError, OSError):
                continue
            st = mapa_status.get(d.isoformat(), "?")
            alvos.append((d, mp, st, st == Trabalho.STATUS_OK))

    chaves_globais: dict[str, tuple[Optional[date], str]] = {}
    with open(au.indice, "w", newline="", encoding="utf-8-sig") as fi, \
            open(au.csv_dias, "w", newline="", encoding="utf-8-sig") as fd, \
            open(au.csv_problemas, "w", newline="", encoding="utf-8-sig") as fp:
        wi = csv.writer(fi, delimiter=";")
        wd = csv.writer(fd, delimiter=";")
        wp = csv.writer(fp, delimiter=";")
        wi.writerow(["dia", "status", "arquivo", "tipo", "chave", "bytes", "resultado"])
        wd.writerow([
            "dia", "status", "marcados", "arquivos", "nfe", "documentos",
            "eventos", "outros", "ausentes", "vazios", "invalidos",
            "sem_chave", "chave_divergente", "duplicados", "critico",
            "problemas",
        ])
        wp.writerow(["dia", "arquivo", "tipo", "chave", "problema"])

        for a in sem_manifesto:
            dia_txt = a.data.isoformat() if a.data else "?"
            wd.writerow([
                dia_txt, a.status, a.marcados, a.arquivos, a.nfe,
                a.documentos, a.eventos, a.outros, a.ausentes, a.vazios,
                a.invalidos, a.sem_chave, a.chave_divergente, a.duplicados,
                "sim" if a.critico() else "nao", " | ".join(a.problemas),
            ])
            wp.writerow([
                dia_txt, "-", "-", "-", " | ".join(a.problemas),
            ])

        if log is not None:
            log.info(
                f"Conferindo {len(alvos)} dia(s) de {base} em {pasta}..."
            )
        for d, mp, st, bloqueante in alvos:
            try:
                a = _auditar_manifesto(
                    mp, pasta, st, validar_xml,
                    wd, wp, wi, chaves_globais, bloqueante, log,
                )
                au.dias.append(a)
            except Exception as exc:
                a = AuditoriaDia(
                    data=d, status=st,
                    problemas=[f"erro ao auditar manifesto: {exc}"],
                    pode_bloquear=bloqueante,
                )
                au.dias.append(a)
                wp.writerow([d.isoformat(), str(mp), "-", "-", str(exc)])

        # Arquivos no acervo que nao estao em manifesto nenhum.
        if checar_extras:
            todos: set[str] = set()
            padrao = f"{slug}_{empresa}_*.json" if empresa else f"{slug}_*.json"
            for mp in MANIFESTOS_DIR.glob(padrao):
                try:
                    dados = json.loads(mp.read_text(encoding="utf-8"))
                except Exception:
                    continue
                for rel in dados.get("arquivos") or []:
                    todos.add(str(rel).replace("\\", "/").lower())
            disco: list[str] = []
            try:
                for raiz, _dirs, nomes in os.walk(pasta):
                    for nome in nomes:
                        if not nome.lower().endswith(".xml"):
                            continue
                        p = Path(raiz) / nome
                        try:
                            rel = p.relative_to(pasta).as_posix()
                        except ValueError:
                            continue
                        disco.append(rel)
            except OSError:
                pass
            extras = [r for r in disco if r.lower() not in todos]
            au.extras = len(extras)
            if extras:
                au.avisos.append(
                    f"{len(extras)} XML(s) no acervo fora dos manifestos"
                )
                for rel in extras[:5000]:
                    tipo, chave, problema = classificar_xml(
                        pasta / rel, validar=False
                    )
                    try:
                        tam = (pasta / rel).stat().st_size
                    except OSError:
                        tam = 0
                    resultado = problema or "arquivo fora dos manifestos"
                    wi.writerow([
                        "-", "-", rel, tipo, chave, tam, resultado,
                    ])
                    wp.writerow([
                        "-", rel, tipo, chave, resultado,
                    ])
                if log is not None:
                    log.warn(
                        f"Conferencia: {len(extras)} XML(s) fora dos manifestos."
                    )

    # Resumo legivel
    criticos = au.criticos()
    linhas = [
        "CONFERENCIA DO ACERVO XML",
        "=" * 60,
        f"Base..........: {base}",
        f"Pasta XML.....: {pasta}",
        f"Gerado em.....: {agora:%d/%m/%Y %H:%M:%S}",
        f"Trabalho......: {trabalho.json_path.name if trabalho else '(todos os manifestos)'}",
        "",
        f"Dias..........: {len(au.dias)}",
        f"NF-e..........: {sum(a.documentos for a in au.dias)}",
        f"Eventos.......: {sum(a.eventos for a in au.dias)}",
        f"Arquivos......: {sum(a.arquivos for a in au.dias)}",
        f"Criticos......: {len(criticos)}",
        f"Avisos........: {len(au.avisos)}",
        f"Fora dos manifestos: {au.extras}",
        "",
    ]
    if criticos:
        linhas.append("PROBLEMAS CRITICOS:")
        linhas.extend(f" - {p}" for p in criticos)
        linhas.append("")
    if au.avisos:
        linhas.append("AVISOS:")
        linhas.extend(f" - {p}" for p in au.avisos)
        linhas.append("")
    linhas.append("DIAS:")
    linhas.extend(f" - {a.resumo_linha()}" for a in au.dias)
    linhas.extend([
        "",
        f"Indice completo: {au.indice}",
        f"Relatorio por dia: {au.csv_dias}",
        f"Problemas: {au.csv_problemas}",
        "",
    ])
    au.txt_resumo.write_text("\n".join(linhas), encoding="utf-8")

    # Mantem os relatorios recentes, sem acumular indefinidamente.
    for padrao in ("conferencia_", "problemas_", "resumo_"):
        antigos = sorted(
            CONFERENCIAS_DIR.glob(f"{padrao}{slug}_*"),
            key=lambda p: p.stat().st_mtime, reverse=True,
        )[40:]
        for p in antigos:
            try:
                p.unlink()
            except OSError:
                pass
    return au


@dataclass
class Suspeita:
    """Um dia FALHA/SEM REGISTROS do trabalho com prova de que tem registros."""

    data: str
    status: str
    motivo: str
    marcados: int = 0
    arquivos_no_acervo: int = 0
    fonte: str = ""


def detectar_sem_registros_suspeitos(
    trabalho: "Trabalho",
    cfg: "Config",
    log: Optional["Log"] = None,
    verificar_acervo: bool = True,
) -> list[Suspeita]:
    """Acha dias marcados SEM REGISTROS (ou FALHA por conexao) que na verdade
    tem XMLs no acervo/manifesto.

    Foi o que aconteceu com 86 dias de 2025: com o canal do ERP caido, a
    pesquisa voltava 0 e o programa aceitava o zero. Aqui procuramos a prova
    contraria para o operador reconferir so esses dias, em vez de refazer o
    trabalho inteiro.
    """
    out: list[Suspeita] = []
    pasta = pasta_do_trabalho(trabalho, cfg)
    # A base dos manifestos/staging e a do TRABALHO, nao a do config: o
    # operador pode estar com outra base selecionada no painel, e ai os
    # manifestos do dia nao seriam encontrados (foi o que fez um dia FALHA com
    # 576 arquivos ficar de fora da lista).
    base = str(trabalho.data.get("base") or cfg.base or "")
    situacao = str(cfg.situacao or "")
    # A empresa tambem vem do TRABALHO: os manifestos e o staging daquele
    # trabalho foram gravados com o sufixo dela (slug: "emp001").
    empresa = Empresa.slug_de(str(
        trabalho.data.get("empresa") or cfg.sufixo_empresa() or ""
    ))
    # Mesma pasta de staging que o download usa para este trabalho.
    cfg_trab = cfg
    if str(cfg.base or "") != base:
        try:
            import copy

            cfg_trab = copy.copy(cfg)
            cfg_trab.base = base
        except Exception:
            cfg_trab = cfg
    # Indice por mes: le cada pasta de mes UMA vez e reaproveita para todos os
    # dias. Sem isso, cada dia varria o mes inteiro de novo (86 dias do mesmo
    # mes davam ~18 minutos travado na interface).
    cache_mes: dict[tuple[int, int], set[date]] = {}

    def dias_do_mes(d: date) -> set[date]:
        chave = (d.year, d.month)
        if chave not in cache_mes:
            if log is not None:
                log.info(
                    f"Conferindo o acervo de {MESES_PT[d.month]}/{d.year} "
                    "(uma leitura para todos os dias do mes)..."
                )
            cache_mes[chave] = _dias_com_xml_no_mes(pasta, d.year, d.month)
        return cache_mes[chave]

    for iso, item in sorted((trabalho.data.get("dias") or {}).items()):
        try:
            d = date.fromisoformat(iso)
        except ValueError:
            continue
        st = str(item.get("status") or "")
        if st not in (Trabalho.STATUS_SEM, Trabalho.STATUS_FALHA):
            continue
        motivos: list[str] = []
        fonte: list[str] = []
        # 1) manifesto gravado para o dia tem arquivos (ou diz que havia
        # registros). Vale para SEM REGISTROS (zero falso) e para FALHA (o dia
        # tinha registros e o save foi interrompido no meio).
        try:
            man = Manifesto.para(base, d, situacao, empresa)
            docs = safe_int(man.data.get("marcados"))
            total_man = len(man.data.get("arquivos") or [])
            if docs > 0:
                motivos.append(
                    f"o manifesto diz que o ERP tinha {docs} registro(s) "
                    f"neste dia ({total_man} arquivo(s) gravado(s))"
                )
                fonte.append("manifesto")
            elif total_man > 0:
                motivos.append(
                    f"manifesto tem {total_man} arquivo(s) gravados"
                )
                fonte.append("manifesto")
        except Exception:
            pass
        # 2) staging tem arquivos
        try:
            stg = pasta_staging(cfg_trab, d)
            if stg.exists():
                n, _tam = contar_xmls(stg)
                if n > 0:
                    motivos.append(f"staging tem {n} arquivo(s)")
                    fonte.append("staging")
        except Exception:
            pass
        # 3) o proprio acervo tem NF-e emitida no dia. So vale a pena ler o
        # acervo quando manifesto/staging nao deram prova: se ja ha prova, a
        # leitura do mes inteiro seria trabalho perdido.
        arquivos_acervo = 0
        if verificar_acervo and not motivos:
            try:
                arquivos_acervo = 1 if d in dias_do_mes(d) else 0
            except Exception:
                arquivos_acervo = 0
            if arquivos_acervo > 0:
                motivos.append("ha XML no acervo com esta data de emissao")
                fonte.append("acervo")
        if not motivos:
            continue
        out.append(Suspeita(
            data=iso,
            status=st,
            motivo="; ".join(motivos),
            marcados=safe_int(item.get("registros")),
            arquivos_no_acervo=arquivos_acervo,
            fonte=",".join(fonte),
        ))
        if log is not None:
            log.warn(
                f"{fmt_date(d)} esta {st} mas tem prova contraria "
                f"({out[-1].motivo}); vale reconferir no ERP."
            )
    return out


@dataclass
class PlanoReconferencia:
    """Dias que o "Reconferir dias" vai refazer, com o motivo de cada um."""

    dias: list[date] = field(default_factory=list)
    detalhes: dict[str, str] = field(default_factory=dict)   # iso -> motivo
    sem_registros: int = 0
    suspeitos: int = 0
    falhas: int = 0

    def motivo(self, d: date) -> str:
        return self.detalhes.get(d.isoformat(), "")


def plano_reconferencia(
    trabalho: "Trabalho",
    cfg: "Config",
    log: Optional["Log"] = None,
    incluir_falhas: bool = True,
    verificar_acervo: bool = True,
) -> PlanoReconferencia:
    """Junta tudo o que vale reconferir em UMA lista de dias.

    Antes eram dois botoes quase iguais:
      - "Reconferir Sem Registros": refazia TODOS os dias SEM REGISTROS;
      - "Reconferir Suspeitos": achava dias com prova contraria (XML no acervo).

    Agora e um so: entram os dias SEM REGISTROS (todos, porque e barato
    pesquisar de novo) MAIS os dias em FALHA que tem prova de que o ERP tinha
    registros (manifesto/staging/acervo). Assim nao sobra trabalho repetido e
    os dias perdidos por queda de conexao aparecem com o motivo.
    """
    plano = PlanoReconferencia()
    suspeitas = detectar_sem_registros_suspeitos(
        trabalho, cfg, log, verificar_acervo=verificar_acervo
    )
    por_dia = {s.data: s for s in suspeitas}

    for iso, item in (trabalho.data.get("dias") or {}).items():
        try:
            d = date.fromisoformat(iso)
        except ValueError:
            continue
        st = str(item.get("status") or "")
        s = por_dia.get(iso)
        if st == Trabalho.STATUS_SEM:
            plano.dias.append(d)
            plano.sem_registros += 1
            if s is not None:
                plano.suspeitos += 1
                plano.detalhes[iso] = f"SEM REGISTROS, mas {s.motivo}"
            else:
                plano.detalhes[iso] = (
                    "marcado como SEM REGISTROS (vai conferir de novo)"
                )
        elif st == Trabalho.STATUS_FALHA and incluir_falhas and s is not None:
            plano.dias.append(d)
            plano.falhas += 1
            plano.suspeitos += 1
            plano.detalhes[iso] = f"FALHA, mas {s.motivo}"
    plano.dias.sort()
    return plano


def reabrir_suspeitos(
    trabalho: "Trabalho",
    suspeitas: list[Suspeita],
    log: Optional["Log"] = None,
) -> int:
    """Devolve os dias suspeitos para PENDENTE no trabalho (nao apaga nada).

    Eles voltam a ser pesquisados no ERP na proxima rodada. O manifesto e o
    staging continuam no lugar: se o dia de fato tem registros, o que ja foi
    baixado e aproveitado.
    """
    n = 0
    for s in suspeitas:
        try:
            d = date.fromisoformat(s.data)
        except ValueError:
            continue
        item = trabalho.item(d)
        anterior = str(item.get("status") or "")
        item.update(
            status=Trabalho.STATUS_PENDENTE,
            mensagem=(
                f"reaberto: {s.motivo} (antes {anterior})"
            ),
            atualizado_em=datetime.now().isoformat(timespec="seconds"),
        )
        n += 1
        if log is not None:
            log.warn(f"{fmt_date(d)} voltou para PENDENTE ({s.motivo}).")
    if n:
        trabalho.data["atualizado_em"] = datetime.now().isoformat(timespec="seconds")
        trabalho._salvar_json()
    return n


@dataclass
class ContagemAcervo:
    """Resultado da contagem dos XMLs do acervo pela data de emissao."""

    pasta: Path
    inicio: date
    fim: date
    arquivos: int = 0
    chaves_por_dia: dict = field(default_factory=dict)   # date -> set(chave)
    eventos_por_dia: dict = field(default_factory=dict)  # date -> int
    arquivos_por_dia: dict = field(default_factory=dict) # date -> int
    invalidos_por_dia: dict = field(default_factory=dict)
    fora_periodo: int = 0
    sem_data: int = 0
    invalidos: int = 0
    outros: int = 0
    duplicados: dict = field(default_factory=dict)       # chave -> [rel, rel]
    divergencias: list = field(default_factory=list)     # (dia, esperado, encontrado)
    faltam: list = field(default_factory=list)           # dias do JSON sem XML
    sobram: list = field(default_factory=list)           # dias com XML a mais
    por_mes: dict = field(default_factory=dict)          # "AAAA-MM" -> [json, acervo]
    csv: Optional[Path] = None
    txt: Optional[Path] = None
    segundos: float = 0.0

    def documentos(self, d: date) -> int:
        return len(self.chaves_por_dia.get(d) or ())

    def eventos(self, d: date) -> int:
        return int(self.eventos_por_dia.get(d) or 0)

    def total_documentos(self) -> int:
        return sum(len(v) for v in self.chaves_por_dia.values())

    def total_eventos(self) -> int:
        return sum(int(v) for v in self.eventos_por_dia.values())

    def resumo(self) -> str:
        linhas = [
            f"Contagem do acervo por data de emissao: "
            f"{fmt_date(self.inicio)} a {fmt_date(self.fim)}",
            f"Pasta: {self.pasta}",
            f"Arquivos varridos: {self.arquivos} em "
            f"{human_duration(self.segundos)}",
            f"NF-e unicas no periodo: {self.total_documentos()} | "
            f"eventos: {self.total_eventos()}",
        ]
        if self.fora_periodo:
            linhas.append(
                f"Fora do periodo (emitidos em outra data): {self.fora_periodo}"
            )
        if self.sem_data:
            linhas.append(f"Sem data de emissao: {self.sem_data}")
        if self.invalidos:
            linhas.append(f"Invalidos/ausentes: {self.invalidos}")
        if self.outros:
            linhas.append(f"XML de tipo desconhecido: {self.outros}")
        if self.duplicados:
            linhas.append(
                f"Chaves gravadas em mais de um arquivo: {len(self.duplicados)}"
            )
        if self.divergencias:
            linhas.append(
                f"Dias divergentes do trabalho: {len(self.divergencias)} "
                f"({len(self.faltam)} sem XML no acervo, "
                f"{len(self.sobram)} com XML a mais)"
            )
        if self.por_mes:
            linhas.append("")
            linhas.append("MES;REGISTROS_JSON;NFE_ACERVO;DIFERENCA")
            for mes, (esp, achado) in sorted(self.por_mes.items()):
                linhas.append(
                    f"{mes};{esp};{achado};{achado - esp:+d}"
                )
        return "\n".join(linhas)


def conferir_contagem_acervo(
    cfg: Config,
    log: Optional[Log] = None,
    *,
    trabalho: Optional["Trabalho"] = None,
    inicio: Optional[date] = None,
    fim: Optional[date] = None,
    validar_xml: bool = False,
) -> ContagemAcervo:
    """Conta os XMLs do acervo pela data de emissao (dhEmi) do proprio XML.

    Diferente de `auditar_acervo`, que segue os manifestos, esta contagem varre
    a pasta e responde: "quantos documentos existem de verdade em cada dia?".
    Assim da para bater com o trabalho (registros por dia) e descobrir dias em
    que o manifesto ficou com mais/menos arquivos do que o ERP realmente tinha.
    """
    CONFERENCIAS_DIR.mkdir(parents=True, exist_ok=True)
    # Mesma regra da auditoria: caminho copiado de outra maquina e corrigido e,
    # se a pasta do trabalho nao existe, usa a do config.json.
    pasta = pasta_do_trabalho(trabalho, cfg)
    base = str(
        (trabalho.data.get("base") if trabalho is not None else "") or cfg.base
    )
    if inicio is None:
        if trabalho is not None:
            inicio = trabalho.inicio()
        else:
            try:
                inicio = parse_date_arg(cfg.periodo_inicio)
            except Exception:
                inicio = date(2021, 1, 1)
    if fim is None:
        if trabalho is not None:
            fim = trabalho.fim()
        else:
            try:
                fim = parse_date_arg_fim(cfg.periodo_fim)
            except Exception:
                fim = date(2021, 6, 30)

    agora = datetime.now()
    cont = ContagemAcervo(pasta=pasta, inicio=inicio, fim=fim)
    t0 = time.time()
    if not pasta.exists():
        if log:
            log.error(f"Pasta do acervo nao encontrada: {pasta}")
        cont.segundos = time.time() - t0
        return cont

    if log:
        log.info(
            f"Contando XMLs de {pasta} por data de emissao "
            f"({fmt_date(inicio)} a {fmt_date(fim)})..."
        )
    for raiz, _dirs, nomes in os.walk(pasta):
        checar_aborto()
        for nome in nomes:
            if not nome.lower().endswith(".xml"):
                continue
            path = Path(raiz) / nome
            tipo, chave, d, problema = ler_xml_resumo(path, validar=validar_xml)
            cont.arquivos += 1
            if cont.arquivos % 5000 == 0:
                if log:
                    log.info(
                        f"Contagem: {cont.arquivos} arquivo(s) varrido(s), "
                        f"{cont.total_documentos()} NF-e no periodo..."
                    )
            if tipo in ("ausente", "vazio", "invalido"):
                cont.invalidos += 1
                if d is not None and inicio <= d <= fim:
                    cont.invalidos_por_dia[d] = (
                        int(cont.invalidos_por_dia.get(d) or 0) + 1
                    )
                continue
            if tipo == "outro":
                cont.outros += 1
                continue
            if d is None:
                cont.sem_data += 1
                continue
            if not (inicio <= d <= fim):
                cont.fora_periodo += 1
                continue
            rel = path.relative_to(pasta).as_posix()
            cont.arquivos_por_dia[d] = int(cont.arquivos_por_dia.get(d) or 0) + 1
            if tipo == "nfe":
                identidade = chave or f"sem-chave:{rel}"
                vistos = cont.chaves_por_dia.setdefault(d, set())
                if identidade in vistos:
                    cont.duplicados.setdefault(identidade, []).append(rel)
                vistos.add(identidade)
            elif tipo == "evento":
                cont.eventos_por_dia[d] = int(cont.eventos_por_dia.get(d) or 0) + 1

    cont.segundos = time.time() - t0
    stamp = agora.strftime("%Y%m%d_%H%M%S")
    slug = re.sub(r"[^0-9A-Za-z_-]+", "_", base or "base")
    cont.csv = CONFERENCIAS_DIR / f"contagem_{slug}_{stamp}.csv"
    cont.txt = CONFERENCIAS_DIR / f"contagem_{slug}_{stamp}.txt"

    esperado: dict[date, int] = {}
    esperado_status: dict[date, str] = {}
    if trabalho is not None:
        for iso, item in (trabalho.data.get("dias") or {}).items():
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            if inicio <= d <= fim:
                esperado[d] = safe_int(item.get("registros"))
                esperado_status[d] = str(item.get("status") or "")

    # Só compara dias que o trabalho afirma ter concluído (OK/JÁ/SEM REGISTROS):
    # PENDENTE/FALHA não têm número confiável para bater.
    confiaveis = (
        Trabalho.STATUS_OK,
        Trabalho.STATUS_JA,
        Trabalho.STATUS_SEM,
    )
    dias = sorted(
        set(cont.chaves_por_dia)
        | {d for d, st in esperado_status.items() if st in confiaveis}
    )
    linhas_txt = [
        "CONTAGEM DO ACERVO POR DATA DE EMISSAO",
        "=" * 60,
        f"Base..........: {base}",
        f"Pasta XML.....: {pasta}",
        f"Periodo.......: {fmt_date(inicio)} a {fmt_date(fim)}",
        f"Gerado em.....: {agora:%d/%m/%Y %H:%M:%S}",
        f"Tempo.........: {human_duration(cont.segundos)}",
        "",
        cont.resumo(),
        "",
        "DIA;STATUS;REGISTROS_JSON;NFE_ACERVO;EVENTOS_ACERVO;ARQUIVOS;DIFERENCA",
    ]
    with open(cont.csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([
            "dia", "status_trabalho", "registros_json", "nfe_acervo",
            "eventos_acervo", "arquivos", "diferenca", "invalidos",
        ])
        itens = (trabalho.data.get("dias") or {}) if trabalho is not None else {}
        for d in dias:
            nfe = cont.documentos(d)
            eventos = cont.eventos(d)
            arquivos = int(cont.arquivos_por_dia.get(d) or 0)
            invalidos = int(cont.invalidos_por_dia.get(d) or 0)
            status = str((itens.get(d.isoformat()) or {}).get("status") or "-")
            esp = esperado.get(d)
            dif = None
            if esp is not None and status in confiaveis:
                dif = nfe - esp
                if dif:
                    cont.divergencias.append((d, esp, nfe))
                    if dif < 0:
                        cont.faltam.append((d, esp, nfe))
                    else:
                        cont.sobram.append((d, esp, nfe))
            w.writerow([
                d.isoformat(), status, "" if esp is None else esp, nfe,
                eventos, arquivos, "" if dif is None else dif, invalidos,
            ])
            linhas_txt.append(
                f"{fmt_date(d)};{status};{'' if esp is None else esp};{nfe};"
                f"{eventos};{arquivos};{'' if dif is None else dif}"
            )
            if esp is not None and status in confiaveis:
                mes = d.strftime("%Y-%m")
                par = cont.por_mes.setdefault(mes, [0, 0])
                par[0] += esp
                par[1] += nfe

    if cont.divergencias:
        linhas_txt.extend(["", "DIVERGENCIAS (JSON x ACERVO):"])
        for d, esp, nfe in cont.divergencias:
            linhas_txt.append(
                f" - {fmt_date(d)}: JSON diz {esp}, acervo tem {nfe} "
                f"({nfe - esp:+d})"
            )
    if cont.duplicados:
        linhas_txt.extend(["", "CHAVES EM MAIS DE UM ARQUIVO:"])
        for chave, rels in list(cont.duplicados.items())[:200]:
            linhas_txt.append(f" - {chave}: {', '.join(rels[:3])}")
        if len(cont.duplicados) > 200:
            linhas_txt.append(f" ... e mais {len(cont.duplicados) - 200}")

    cont.txt.write_text("\n".join(linhas_txt), encoding="utf-8")
    for padrao in ("contagem_",):
        antigos = sorted(
            CONFERENCIAS_DIR.glob(f"{padrao}{slug}_*"),
            key=lambda p: p.stat().st_mtime, reverse=True,
        )[20:]
        for p in antigos:
            try:
                p.unlink()
            except OSError:
                pass
    if log:
        log.info(f"Contagem do acervo: {cont.txt}")
    return cont


@dataclass
class ContagemERP:
    """Registros que o proprio ERP informa por dia (sem salvar nada)."""

    inicio: date
    fim: date
    por_dia: dict = field(default_factory=dict)      # date -> registros no ERP
    erros: dict = field(default_factory=dict)        # date -> mensagem
    esperado: dict = field(default_factory=dict)     # date -> registros do JSON
    status: dict = field(default_factory=dict)       # date -> status do JSON
    divergencias: list = field(default_factory=list)
    total_periodo: Optional[int] = None        # registros do periodo inteiro
    soma_periodo: str = ""
    erros_periodo: str = ""
    csv: Optional[Path] = None
    txt: Optional[Path] = None
    segundos: float = 0.0

    def total_erp(self) -> int:
        return sum(int(v or 0) for v in self.por_dia.values())

    def total_json(self) -> int:
        return sum(
            int(self.esperado.get(d) or 0)
            for d in self.esperado
            if d in self.por_dia
            and self.status.get(d) in (Trabalho.STATUS_OK, Trabalho.STATUS_JA)
        )

    def resumo(self) -> str:
        linhas = [
            f"Conferencia NO ERP: {fmt_date(self.inicio)} a {fmt_date(self.fim)}",
        ]
        if self.total_periodo is not None:
            linhas.append(
                f"Registros no ERP (periodo inteiro, 1 pesquisa): "
                f"{self.total_periodo}"
                + (f" | soma {self.soma_periodo}" if self.soma_periodo else "")
            )
        elif self.erros_periodo:
            linhas.append(
                f"Pesquisa do periodo inteiro falhou: {self.erros_periodo}"
            )
        linhas.append(
            f"Dias conferidos dia a dia: {len(self.por_dia)} | "
            f"erros: {len(self.erros)} | tempo: {human_duration(self.segundos)}"
        )
        if self.por_dia:
            linhas.append(
                f"Soma dia a dia no ERP: {self.total_erp()} | "
                f"registros no trabalho (OK): {self.total_json()} | "
                f"diferenca: {self.total_erp() - self.total_json():+d}"
            )
        if self.divergencias:
            linhas.append(
                f"Dias em que o ERP tem mais/menos que o trabalho: "
                f"{len(self.divergencias)}"
            )
        return "\n".join(linhas)


def conferir_contagem_erp(
    erp: "ERP",
    cfg: Config,
    log: Optional[Log] = None,
    *,
    trabalho: Optional["Trabalho"] = None,
    inicio: Optional[date] = None,
    fim: Optional[date] = None,
    max_dias: int = 0,
) -> ContagemERP:
    """Pergunta ao ERP quantos registros existem em cada dia do periodo.

    Para cada dia: preenche a data, clica em Pesquisar e em Marcar Todos (o
    proprio ERP mostra o total em spinEditMarcados), depois Desmarcar Todos.
    Nao salva XML e nao altera o trabalho: serve para bater o baixado com o
    que realmente existe no sistema.
    """
    CONFERENCIAS_DIR.mkdir(parents=True, exist_ok=True)
    base = str(
        (trabalho.data.get("base") if trabalho is not None else "") or cfg.base
    )
    if inicio is None:
        if trabalho is not None:
            inicio = trabalho.inicio()
        else:
            inicio = parse_date_arg(cfg.periodo_inicio)
    if fim is None:
        if trabalho is not None:
            fim = trabalho.fim()
        else:
            fim = parse_date_arg_fim(cfg.periodo_fim)
    cont = ContagemERP(inicio=inicio, fim=fim)
    t0 = time.time()

    if trabalho is not None:
        for iso, item in (trabalho.data.get("dias") or {}).items():
            try:
                d = date.fromisoformat(iso)
            except ValueError:
                continue
            if inicio <= d <= fim:
                cont.esperado[d] = safe_int(item.get("registros"))
                cont.status[d] = str(item.get("status") or "")

    dias = dias_periodo(inicio, fim)
    if max_dias > 0:
        dias = dias[:max_dias]
    if not dias:
        return cont
    if log:
        log.info(
            f"Conferindo no ERP {len(dias)} dia(s) de {fmt_date(inicio)} a "
            f"{fmt_date(fim)} (somente leitura: pesquisa + marcar/desmarcar)..."
        )

    if not erp.hwnd:
        erp.localizar()
    # Conferir no ERP pesquisa e marca dia a dia: tambem toma o mouse/teclado.
    avisar_uso_do_pc(
        cfg, log, f"Conferindo no ERP {len(dias)} dia(s) (somente leitura)."
    )
    if not erp.foco():
        raise ErroERP("Nao consegui trazer o ERP para o primeiro plano.")
    form = erp.obter_form()

    # 1) Total do periodo inteiro numa pesquisa so (rapido, e o numero real).
    try:
        erp.erro_conexao = False
        erp.ultimo_erro_dialogo = ""
        erp.conexao_tentativas = 0
        erp._log_offset = erp.log_offset()
        erp.preencher_filtros(form, inicio, fim)
        erp.pesquisar(form)
        n_periodo, soma_periodo = erp.marcar_todos(form)
        erp.desmarcar_todos(form)
        if erp.log_path:
            msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
            if msg:
                erp.erro_conexao = True
                erp.ultimo_erro_dialogo = msg
                raise ErroERP(f"ERP: {msg}")
        if n_periodo == 0 and getattr(cfg, "verificar_conexao", True):
            ativa = erp.conexao_servidor_ativa()
            if ativa is False:
                raise ErroERP(
                    "ERP sem conexao TCP com o servidor na porta "
                    f"{getattr(cfg, 'erp_porta', 7459)}; 0 registros NAO e "
                    "confiavel (possivel queda de rede)."
                )
        cont.total_periodo = int(n_periodo)
        cont.soma_periodo = str(soma_periodo or "")
        if log:
            log.info(
                f"ERP: {n_periodo} registro(s) no periodo "
                f"{fmt_date(inicio)} a {fmt_date(fim)} (total={soma_periodo})."
            )
    except Abortado:
        raise
    except Exception as exc:
        cont.erros_periodo = str(exc)
        if log:
            log.warn(f"Pesquisa do periodo inteiro falhou ({exc}); indo dia a dia.")

    for i, d in enumerate(dias, 1):
        checar_aborto()
        try:
            erp.erro_conexao = False
            erp.ultimo_erro_dialogo = ""
            erp.conexao_tentativas = 0
            erp._log_offset = erp.log_offset()
            erp.preencher_filtros(form, d)
            erp.pesquisar(form, d)
            n, soma = erp.marcar_todos(form)
            erp.desmarcar_todos(form)
            if erp.log_path:
                msg = erp.erro_conexao_log(erp.ler_log_novo(erp._log_offset))
                if msg:
                    erp.erro_conexao = True
                    erp.ultimo_erro_dialogo = msg
                    raise ErroERP(f"ERP: {msg}")
            # 0 registros pode ser queda de rede: nao aceita sem confirmar.
            if n == 0 and getattr(cfg, "verificar_conexao", True):
                ativa = erp.conexao_servidor_ativa()
                if ativa is False:
                    raise ErroERP(
                        "ERP sem conexao TCP com o servidor na porta "
                        f"{getattr(cfg, 'erp_porta', 7459)}; "
                        "0 registros NAO e confiavel."
                    )
            cont.por_dia[d] = int(n)
            if log:
                log.info(
                    f"[{i}/{len(dias)}] {fmt_date(d)}: ERP tem {n} registro(s)"
                )
        except Abortado:
            raise
        except Exception as exc:
            cont.erros[d] = str(exc)
            if log:
                log.warn(f"[{i}/{len(dias)}] {fmt_date(d)}: falhou ({exc})")

    cont.segundos = time.time() - t0
    agora = datetime.now()
    stamp = agora.strftime("%Y%m%d_%H%M%S")
    slug = re.sub(r"[^0-9A-Za-z_-]+", "_", base or "base")
    cont.csv = CONFERENCIAS_DIR / f"erp_{slug}_{stamp}.csv"
    cont.txt = CONFERENCIAS_DIR / f"erp_{slug}_{stamp}.txt"
    confiaveis = (Trabalho.STATUS_OK, Trabalho.STATUS_JA, Trabalho.STATUS_SEM)
    with open(cont.csv, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f, delimiter=";")
        w.writerow([
            "dia", "status_trabalho", "registros_json", "registros_erp",
            "diferenca", "erro",
        ])
        for d in sorted(set(cont.por_dia) | set(cont.esperado)):
            erp_n = cont.por_dia.get(d)
            esp = cont.esperado.get(d)
            st = cont.status.get(d, "-")
            dif = ""
            if erp_n is not None and esp is not None and st in confiaveis:
                dif = erp_n - esp
                if dif:
                    cont.divergencias.append((d, esp, erp_n, st))
            w.writerow([
                d.isoformat(), st or "-", "" if esp is None else esp,
                "" if erp_n is None else erp_n, dif, cont.erros.get(d, ""),
            ])
    linhas = [
        "CONFERENCIA NO ERP (SEM SALVAR)",
        "=" * 60,
        f"Base..........: {base}",
        f"Periodo.......: {fmt_date(inicio)} a {fmt_date(fim)}",
        f"Gerado em.....: {agora:%d/%m/%Y %H:%M:%S}",
        "",
        cont.resumo(),
        "",
    ]
    if cont.total_periodo is not None:
        linhas.extend([
            "O total do periodo acima vem de UMA pesquisa (inicio..fim) no ERP.",
            "Os dias abaixo sao a conferencia dia a dia (para achar divergencia).",
            "",
        ])
    if cont.divergencias:
        linhas.append("DIVERGENCIAS (ERP x trabalho):")
        for d, esp, erp_n, st in cont.divergencias:
            linhas.append(
                f" - {fmt_date(d)} [{st}]: trabalho diz {esp}, "
                f"ERP tem {erp_n} ({erp_n - esp:+d})"
            )
        linhas.append("")
    if cont.erros:
        linhas.append("DIAS COM ERRO NA CONSULTA:")
        for d, msg in sorted(cont.erros.items()):
            linhas.append(f" - {fmt_date(d)}: {msg}")
        linhas.append("")
    cont.txt.write_text("\n".join(linhas), encoding="utf-8")
    if log:
        log.info(f"Conferencia no ERP: {cont.txt}")
    return cont


def conferir_antes_de_continuar(
    trabalho: Trabalho,
    cfg: Config,
    log: Log,
    interativo: bool = True,
) -> bool:
    """Roda a auditoria dos dias OK e decide se pode continuar."""
    if not getattr(cfg, "conferir_antes_continuar", True):
        return True
    print()
    print("Conferindo os dias ja concluidos antes de continuar...")
    try:
        au = auditar_acervo(
            cfg, log, trabalho=trabalho,
            validar_xml=getattr(cfg, "conferir_validar_xml", True),
            checar_extras=False,
        )
    except Exception as exc:
        log.error(f"Nao consegui conferir o acervo antes de continuar: {exc}")
        return False
    print(au.resumo())
    avisos = au.avisos_dias()
    if avisos:
        print("AVISOS (nao bloqueiam):")
        for aviso in avisos[:10]:
            print(f" - {aviso}")
    criticos = au.criticos()
    if not criticos:
        if au.avisos_dias():
            print(
                "Nenhum problema critico; ha apenas avisos (nao bloqueiam). "
                "Pode continuar."
            )
        else:
            print("Conferencia OK: os dias ja concluidos batem com o acervo.")
        return True
    print()
    print("PROBLEMAS NA CONFERENCIA:")
    for problema in criticos[:25]:
        print(f" - {problema}")
    if len(criticos) > 25:
        print(f" ... e mais {len(criticos) - 25} problema(s).")
    print(f"Detalhes: {au.txt_resumo}")
    if interativo:
        return perguntar_sim(
            "Continuar SEM validar o acervo desta vez?", False
        )
    log.error(
        "Continuacao bloqueada: a conferencia encontrou problemas no acervo. "
        f"Veja {au.txt_resumo} ou rode --conferir; use --sem-conferir para ignorar."
    )
    return False


# ---------------------------------------------------------------------------
# main
# ---------------------------------------------------------------------------


def main(argv: Optional[list[str]] = None) -> int:
    # Opcoes internas do aviso flutuante: o EXE precisa de um jeito de rodar
    # o toast num processo proprio (nao aceita `python -c`). Ficam antes do
    # argparse e sem help para nao poluir a lista de opcoes do usuario.
    argv = list(sys.argv[1:] if argv is None else argv)
    if "--toast" in argv:
        _toast_processo_main()
        return 0
    if "--toast-liberado" in argv:
        indice = argv.index("--toast-liberado")
        texto = argv[indice + 1] if indice + 1 < len(argv) else ""
        _balao_liberado_main(texto)
        return 0

    parser = argparse.ArgumentParser(
        description="Baixa XMLs do ERP Adaptive Business e registra em um arquivo de trabalho JSON."
    )
    parser.add_argument("--data", type=parse_date_arg, help="dia a processar (dd/mm/aaaa)")
    parser.add_argument("--periodo", action="store_true", help="processa o periodo do config.json")
    parser.add_argument("--de", "--desde", dest="de", type=parse_date_arg,
                        help="inicio do periodo (dd/mm/aaaa)")
    parser.add_argument("--ate", dest="ate", type=parse_date_arg_fim,
                        help="fim do periodo (aceita 31/06 e ajusta para 30/06)")
    parser.add_argument("--trabalho", help="arquivo de trabalho JSON a continuar")
    parser.add_argument("--continuar", action="store_true", help="continua o ultimo trabalho")
    parser.add_argument("--novo-trabalho", action="store_true", help="cria um novo trabalho mesmo se ja existir um do periodo")
    parser.add_argument("--exportar", nargs="?", const="ultimo", default=None,
                        help="exporta as linhas mensais (do ultimo trabalho ou do caminho informado)")
    parser.add_argument("--pendentes", action="store_true", help="processa dias sem registro (sem trabalho)")
    parser.add_argument("--limite", type=int, help="maximo de dias por rodada (0 = todos)")
    parser.add_argument("--teste", action="store_true", help="pesquisa e marca, mas nao salva nem grava")
    parser.add_argument("--forcar", action="store_true", help="refaz os dias ja existentes (trabalho novo)")
    parser.add_argument("--falhas", action="store_true",
                        help="com --trabalho/--continuar: processa SOMENTE os dias em FALHA")
    parser.add_argument("--sem-registros", action="store_true", dest="sem_registros",
                        help="com --trabalho/--continuar: reconfere SOMENTE os dias em SEM REGISTROS")
    parser.add_argument("--reconferir", action="store_true",
                        help="reconfere no ERP os dias SEM REGISTROS e os FALHA com prova de registros")
    parser.add_argument("--listar-reconferir", action="store_true",
                        help="com --reconferir: so lista os dias, sem pesquisar no ERP")
    parser.add_argument("--dias", action="append", type=parse_date_arg, default=[],
                        help="processa SOMENTE estas datas (pode repetir: --dias 01/03/2025 --dias 02/03/2025)")
    parser.add_argument("--retentativas", type=int,
                        help="voltas extras para os dias que ficarem em FALHA nesta rodada")
    parser.add_argument("--insistente", action="store_true",
                        help="modo insistente: espera e recomeca sozinho enquanto faltar dia")
    parser.add_argument("--insistente-espera", type=int, dest="insistente_espera",
                        help="segundos entre as rodadas do modo insistente (padrao 300)")
    parser.add_argument("--insistente-horas", type=float, dest="insistente_horas",
                        help="limite de horas do modo insistente (padrao 0 = sem limite)")
    parser.add_argument("--base", help="nome da base no titulo do ERP")
    parser.add_argument("--pasta", help="pasta destino dos XMLs")
    parser.add_argument("--situacao", help="nome da situacao no ERP (ex.: Confirmado)")
    parser.add_argument("--situacao-indice", type=int,
                        help="indice da situacao na lista do ERP (0 a 6)")
    parser.add_argument("--planilha", help="planilha opcional (somente leitura, modo legado)")
    parser.add_argument("--config", action="store_true", help="mostra a configuracao e sai")
    parser.add_argument("--diagnostico", action="store_true",
                        help="gera um ZIP com logs, estado e config para suporte")
    parser.add_argument("--conferir", action="store_true",
                        help="confere os manifestos contra o acervo (somente leitura)")
    parser.add_argument("--contar", action="store_true",
                        help="conta os XMLs do acervo pela data de emissao e compara com o trabalho")
    parser.add_argument("--erp", action="store_true",
                        help="com --contar: confere os registros direto no ERP (somente leitura)")
    parser.add_argument("--validar-xml-contagem", action="store_true",
                        help="com --contar: valida se cada XML e bem formado (mais lento)")
    parser.add_argument("--todos", action="store_true",
                        help="com --conferir: audita todos os manifestos, inclusive pendentes")
    parser.add_argument("--sem-conferir", action="store_true",
                        help="nao confere o acervo antes de continuar um trabalho")
    parser.add_argument("--modo-trabalho", action="store_true", dest="modo_trabalho",
                        help="avisa (com prorrogacao) antes de usar o mouse/teclado")
    parser.add_argument("--sem-modo-trabalho", action="store_true", dest="sem_modo_trabalho",
                        help="ignora o modo trabalho mesmo que esteja ligado no config")
    parser.add_argument("--aviso-segundos", type=int, dest="aviso_segundos",
                        help="com --modo-trabalho: segundos do aviso (padrao 60)")
    parser.add_argument("--bloco", dest="bloco",
                        help="bloco de download: dia, 7, 15 ou mes")
    parser.add_argument("--empresa", help="codigo da empresa/filial (ex.: 001); vazio = todas")
    parser.add_argument("--listar-empresas", action="store_true", dest="listar_empresas",
                        help="abre a tela do ERP e lista as empresas disponiveis")
    parser.add_argument("--log-detalhado", action="store_true", dest="log_detalhado",
                        help="grava todos os detalhes no log (padrao)")
    parser.add_argument("--log-resumido", action="store_true", dest="log_resumido",
                        help="grava so avisos, erros e o resumo da rodada")
    args = parser.parse_args(argv)

    cfg = Config.load()
    if args.base:
        cfg.base = args.base
    if args.empresa is not None:
        # "" desliga o filtro (todas as empresas da instancia).
        cfg.empresa = str(args.empresa).strip()
    if args.pasta:
        cfg.pasta_xml = Path(args.pasta)
    if args.situacao:
        cfg.situacao = args.situacao
    if args.situacao_indice is not None:
        cfg.situacao_indice = args.situacao_indice
    if args.planilha:
        cfg.planilha = Path(args.planilha)
    if args.limite is not None:
        cfg.limite_pendentes = args.limite
        cfg.limite_periodo = args.limite
    if args.retentativas is not None:
        cfg.retentativas_falhas = max(0, args.retentativas)
    if args.insistente:
        cfg.modo_insistente = True
    if args.insistente_espera is not None:
        cfg.insistente_espera = max(0, int(args.insistente_espera))
    if args.insistente_horas is not None:
        cfg.insistente_limite_horas = max(0.0, float(args.insistente_horas))
    if args.modo_trabalho:
        cfg.modo_trabalho = True
    if args.sem_modo_trabalho:
        cfg.modo_trabalho = False
    if args.aviso_segundos is not None:
        cfg.modo_trabalho_aviso = max(5, int(args.aviso_segundos))
    if args.bloco:
        cfg.bloco_modo = normalizar_bloco(args.bloco)
    if args.log_resumido:
        cfg.log_detalhado = False
    if args.log_detalhado:
        cfg.log_detalhado = True
    # Modo trabalho ligado: nenhuma janela deste processo rouba o foco (o
    # console continua mostrando o progresso no titulo, mas sem vir a frente).
    global MODO_TRABALHO_ATIVO
    MODO_TRABALHO_ATIVO = bool(cfg.modo_trabalho)

    if args.config:
        try:
            planilha_existe = cfg.planilha.exists()
        except Exception:
            planilha_existe = False
        print(json.dumps({
            "base": cfg.base,
            "empresa": cfg.sufixo_empresa(),
            "empresas": cfg.empresas,
            "pasta_xml": str(cfg.pasta_xml),
            "situacao": cfg.situacao,
            "situacao_indice": cfg.situacao_indice,
            "planilha_opcional": str(cfg.planilha),
            "planilha_existe": planilha_existe,
            "periodo_inicio": cfg.periodo_inicio,
            "periodo_fim": cfg.periodo_fim,
            "limite_periodo": cfg.limite_periodo,
            "bloco_modo": normalizar_bloco(cfg.bloco_modo),
            "log_detalhado": bool(cfg.log_detalhado),
            "timeout_pesquisa": cfg.timeout_pesquisa,
            "timeout_sem_progresso": cfg.timeout_sem_progresso,
            "timeout_sem_progresso_erp": cfg.timeout_sem_progresso_erp,
            "retentativas_falhas": cfg.retentativas_falhas,
            "modo_insistente": bool(cfg.modo_insistente),
            "insistente_espera": int(cfg.insistente_espera),
            "insistente_limite_horas": float(cfg.insistente_limite_horas),
            "verificar_conexao": cfg.verificar_conexao,
            "erp_porta": cfg.erp_porta,
            "conferir_antes_continuar": cfg.conferir_antes_continuar,
            "conferir_validar_xml": cfg.conferir_validar_xml,
            "atalho_abortar": cfg.atalho_abortar,
            "validar_xml": cfg.validar_xml,
            "mostrar_console": cfg.mostrar_console,
            "abas": cfg.abas,
            "staging": str(cfg.staging_root),
            "trabalhos": str(TRABALHOS_DIR),
            "manifestos": str(MANIFESTOS_DIR),
            "diagnosticos": str(DIAGNOSTICOS_DIR),
            "conferencias": str(CONFERENCIAS_DIR),
            "elevado": bool(ctypes.windll.shell32.IsUserAnAdmin()),
        }, indent=2, ensure_ascii=False))
        return 0

    if args.listar_empresas:
        log = Log(detalhado=True)
        try:
            erp = ERP(cfg, log)
            erp.localizar()
            form = erp.garantir_form()
            empresas, aviso = erp.listar_empresas(form)
            # Uma linha JSON so, para o painel ler sem depender do formato
            # humano abaixo (que continua util no console).
            print("EMPRESAS_JSON:" + json.dumps(
                {"empresas": empresas, "aviso": aviso}, ensure_ascii=False
            ))
            print()
            if aviso:
                print(f"AVISO: {aviso}")
            for emp in empresas:
                print(
                    f"  codigo={emp['codigo']:<5} nome={emp['nome']:<35} "
                    f"cnpj={emp['cnpj'] or '-'}"
                )
            if empresas:
                print()
                print(
                    "Para baixar somente uma empresa, use: "
                    f"--empresa {empresas[0]['codigo']}"
                )
            return 0 if empresas else 3
        except Exception as exc:
            print("EMPRESAS_JSON:" + json.dumps(
                {"empresas": [], "aviso": str(exc)}, ensure_ascii=False
            ))
            print(f"Falhou ao listar empresas: {exc}")
            return 2
        finally:
            log.close()

    if args.diagnostico:
        log = Log(detalhado=cfg.log_detalhado)
        try:
            pacote = coletar_diagnostico("solicitado pelo operador", log)
            log.info(f"Pacote de diagnostico: {pacote}")
            print()
            print(f"Pacote de diagnostico: {pacote}")
            print("Envie esse arquivo ZIP para o suporte.")
            return 0
        finally:
            log.close()

    if args.conferir:
        log = Log(detalhado=cfg.log_detalhado)
        try:
            trabalho: Optional[Trabalho] = None
            if args.trabalho:
                trabalho = Trabalho(Path(args.trabalho))
                if not trabalho.data:
                    log.error(f"Trabalho invalido: {args.trabalho}")
                    return 2
            elif not args.todos:
                trabalho = Trabalho.ultimo_para_conferencia()
            log.info(
                "Conferencia do acervo: "
                + (trabalho.json_path.name if trabalho else "todos os manifestos")
            )
            au = auditar_acervo(
                cfg, log, trabalho=trabalho,
                validar_xml=cfg.conferir_validar_xml,
                checar_extras=True,
            )
            print()
            print(au.resumo())
            avisos = au.avisos_dias()
            if avisos:
                print("AVISOS (nao bloqueiam):")
                for aviso in avisos[:10]:
                    print(f" - {aviso}")
            if au.criticos():
                print()
                print("PROBLEMAS CRITICOS:")
                for problema in au.criticos()[:30]:
                    print(f" - {problema}")
            print(f"Relatorios: {au.dir}")
            return 0 if not au.criticos() else 3
        except Exception as exc:
            log.error(f"Falha na conferencia do acervo: {exc}")
            return 2
        finally:
            log.close()

    if args.contar:
        log = Log(detalhado=cfg.log_detalhado)
        try:
            trabalho: Optional[Trabalho] = None
            if args.trabalho:
                trabalho = Trabalho(Path(args.trabalho))
                if not trabalho.data:
                    log.error(f"Trabalho invalido: {args.trabalho}")
                    return 2
            elif not args.todos:
                trabalho = Trabalho.ultimo_para_conferencia()
            if args.erp:
                ABORTADOR.iniciar(getattr(cfg, "atalho_abortar", "F12"))
                erp_c = ERP(cfg, log)
                if not erp_c.hwnd:
                    erp_c.localizar()
                cont_erp = conferir_contagem_erp(
                    erp_c, cfg, log, trabalho=trabalho,
                    max_dias=max(0, int(args.limite or 0)),
                )
                print()
                print(cont_erp.resumo())
                for d, esp, erp_n, st in cont_erp.divergencias[:30]:
                    print(
                        f" DIVERGENCIA {fmt_date(d)} [{st}]: trabalho diz "
                        f"{esp}, ERP tem {erp_n} ({erp_n - esp:+d})"
                    )
                if len(cont_erp.divergencias) > 30:
                    print(
                        f" ... e mais {len(cont_erp.divergencias) - 30} dia(s)."
                    )
                for d, msg in list(sorted(cont_erp.erros.items()))[:10]:
                    print(f" ERRO {fmt_date(d)}: {msg}")
                print(f"CSV da conferencia: {cont_erp.csv}")
                print(f"Resumo completo: {cont_erp.txt}")
                return 0 if not cont_erp.divergencias and not cont_erp.erros else 3
            cont = conferir_contagem_acervo(
                cfg, log, trabalho=trabalho,
                validar_xml=bool(args.validar_xml_contagem),
            )
            print()
            print(cont.resumo())
            for d, esp, nfe in cont.divergencias[:30]:
                print(
                    f" DIVERGENCIA {fmt_date(d)}: JSON diz {esp}, "
                    f"acervo tem {nfe} ({nfe - esp:+d})"
                )
            if len(cont.divergencias) > 30:
                print(f" ... e mais {len(cont.divergencias) - 30} dia(s).")
            print(f"CSV da contagem: {cont.csv}")
            print(f"Resumo completo: {cont.txt}")
            return 0 if not cont.divergencias else 3
        except Exception as exc:
            log.error(f"Falha na contagem do acervo: {exc}")
            return 2
        finally:
            log.close()

    if args.reconferir:
        log = Log(detalhado=cfg.log_detalhado)
        try:
            trabalho: Optional[Trabalho] = None
            if args.trabalho:
                trabalho = Trabalho(Path(args.trabalho))
                if not trabalho.data:
                    log.error(f"Trabalho invalido: {args.trabalho}")
                    return 2
            else:
                trabalho = Trabalho.ultimo_para_conferencia()
            if trabalho is None:
                log.error("Nenhum trabalho encontrado.")
                return 2
            # Mesma regra do fluxo normal: a base do trabalho manda.
            base_trab = str(trabalho.data.get("base") or "").strip()
            if base_trab and base_trab != cfg.base:
                log.warn(
                    f"Usando a base do trabalho: {base_trab} "
                    f"(config estava {cfg.base})."
                )
                cfg.base = base_trab
            print(f"Trabalho: {trabalho.json_path.name}")
            print(
                "Procurando dias SEM REGISTROS e FALHA que valem reconferir..."
            )
            plano = plano_reconferencia(trabalho, cfg, log)
            print()
            if not plano.dias:
                print(
                    "Nada para reconferir: nenhum dia SEM REGISTROS e nenhum "
                    "dia FALHA com prova de registros."
                )
                return 0
            print(
                f"{len(plano.dias)} dia(s) para reconferir "
                f"({plano.sem_registros} sem registros, "
                f"{plano.falhas} falha(s) com prova, "
                f"{plano.suspeitos} suspeito(s))."
            )
            for d in plano.dias[:60]:
                motivo = plano.motivo(d)
                print(f" - {fmt_date(d)}: {motivo}")
            if len(plano.dias) > 60:
                print(f" ... e mais {len(plano.dias) - 60} dia(s).")
            if args.listar_reconferir:
                print()
                print("Somente listagem (--listar-reconferir). Nada foi alterado.")
                return 0
            if not args.teste and not args.sem_conferir:
                interativo = (
                    sys.stdin.isatty()
                    and not os.environ.get("BAIXADOR_PAINEL_STATUS")
                )
                if not conferir_antes_de_continuar(
                    trabalho, cfg, log, interativo=interativo
                ):
                    return 3
            ABORTADOR.iniciar(getattr(cfg, "atalho_abortar", "F12"))
            # `estado`/`erp` sao criados mais abaixo, no fluxo normal. Aqui o
            # `--reconferir` retorna antes disso, entao precisa dos proprios.
            estado_rec = Estado()
            erp_rec = ERP(cfg, log)
            if not erp_rec.hwnd:
                erp_rec.localizar()
            executar_lote(
                erp_rec, None, estado_rec, cfg, log, plano.dias,
                teste=args.teste,
                forcar=True,
                interativo=False,
                trabalho=None if args.teste else trabalho,
            )
            return 0
        except Exception as exc:
            log.error(f"Falha ao reconferir: {exc}")
            log.traceback()
            return 2
        finally:
            log.close()

    log = Log(detalhado=cfg.log_detalhado)
    instalar_captura_global(log)
    ABORTADOR.iniciar(getattr(cfg, "atalho_abortar", "F12"))
    log.info(
        f"Pressione {getattr(cfg, 'atalho_abortar', 'F12')} para abortar o processamento."
    )
    log.resumo(
        f"Inicio: base={cfg.base} | bloco="
        f"{BLOCO_ROTULOS.get(normalizar_bloco(cfg.bloco_modo), cfg.bloco_modo)} | "
        f"log_detalhado={'sim' if cfg.log_detalhado else 'nao'}"
    )
    if not ctypes.windll.shell32.IsUserAnAdmin():
        log.warn(
            "Este processo NAO esta elevado. Se o ERP estiver como administrador, "
            "a automacao nao conseguira ver os controles. Use o executar.bat ou abra "
            "o terminal como administrador."
        )
    try:
        # Planilha desativada no fluxo normal. So o --planilha explicito (legado)
        # ainda carrega uma planilha, para importar dias antigos.
        plan: Optional[Planilha] = None
        if args.planilha:
            try:
                plan = Planilha(Path(args.planilha))
                log.warn(
                    "Planilha em modo legado (--planilha); o normal e usar o trabalho JSON."
                )
            except Exception as exc:
                log.warn(f"Planilha legada nao carregada ({exc}); seguindo sem ela.")
        estado = Estado()
        erp = ERP(cfg, log)

        # Exportacao das linhas mensais
        if args.exportar is not None:
            try:
                if args.exportar in ("ultimo", ""):
                    t = Trabalho.carregar_ultimo()
                else:
                    t = Trabalho.carregar(Path(args.exportar))
            except Exception as exc:
                log.error(f"Trabalho nao encontrado: {exc}")
                return 2
            if t is None:
                log.error("Nenhum trabalho encontrado.")
                return 2
            print(f"Trabalho: {t.json_path}")
            print("Mes;" + ";".join(str(d) for d in range(1, 32)))
            for linha in t._linhas_exportacao():
                print(linha)
            csv = t.exportar_csv()
            print(f"CSV salvo em: {csv}")
            return 0

        # Continuar um trabalho existente
        if args.trabalho or args.continuar:
            try:
                if args.trabalho:
                    t = Trabalho.carregar(Path(args.trabalho))
                else:
                    t = Trabalho.carregar_ultimo()
            except Exception as exc:
                log.error(f"Trabalho nao encontrado: {exc}")
                return 2
            if t is None:
                log.error("Nenhum trabalho encontrado em " + str(TRABALHOS_DIR))
                return 2
            # Usa a base do TRABALHO: o config pode estar com outra base
            # selecionada, e ai manifesto/staging/acervo nao seriam achados.
            base_trab = str(t.data.get("base") or "").strip()
            if base_trab and base_trab != cfg.base:
                log.warn(
                    f"Usando a base do trabalho: {base_trab} "
                    f"(config estava {cfg.base})."
                )
                cfg.base = base_trab
            # Mesma ideia para a EMPRESA: o trabalho manda. Sem isso, escolher
            # uma empresa no topo do painel faria o download de outro filtro
            # ao continuar um trabalho criado com "todas" (ou com outra).
            emp_trab = str(t.data.get("empresa") or "").strip()
            if emp_trab and emp_trab != str(cfg.empresa or "").strip():
                log.info(
                    f"Usando a empresa do trabalho: {emp_trab} "
                    f"(config estava {cfg.empresa or 'todas'})."
                )
                cfg.empresa = emp_trab
                nome_trab = str(t.data.get("empresa_nome") or "").strip()
                if nome_trab:
                    # Mantem o nome bonito disponivel para o nome do arquivo.
                    try:
                        cfg.empresas = normalizar_empresas(
                            [*cfg.empresas,
                             {"codigo": emp_trab, "nome": nome_trab}]
                        )
                    except Exception:
                        pass
                log.info(
                    "Continuando SOMENTE a empresa do trabalho. Para mudar a "
                    "empresa, use Editar Trabalho no painel."
                )
            limite = args.limite if args.limite is not None else cfg.limite_periodo
            if args.dias:
                # Lista explicita (usada pelo "Reconferir dias" do painel): so
                # estes dias, mesmo que ja estejam OK/SEM REGISTROS no JSON.
                pend = sorted(set(args.dias))
                print(
                    f"Modo --dias: processando SOMENTE {len(pend)} dia(s) "
                    "escolhido(s)."
                )
            elif args.sem_registros:
                pend = t.sem_registros(limite)
            elif args.falhas:
                pend = t.falhas(limite)
            else:
                pend = t.pendentes(limite)
            print(t.resumo())
            print(f"Arquivo: {t.json_path}")
            if args.falhas:
                print(
                    f"Modo --falhas: somente os dias em FALHA "
                    f"({len(t.falhas())} no trabalho)."
                )
            if args.sem_registros:
                print(
                    "Modo --sem-registros: reconferindo os dias marcados como "
                    f"SEM REGISTROS ({len(t.sem_registros())} no trabalho)."
                )
            interativo = (
                sys.stdin.isatty()
                and not os.environ.get("BAIXADOR_PAINEL_STATUS")
            )
            if not args.teste and not args.sem_conferir and not args.dias and not args.sem_registros:
                if not conferir_antes_de_continuar(
                    t, cfg, log, interativo=interativo
                ):
                    return 3
            if not pend:
                if args.sem_registros:
                    print("Nenhum dia marcado como SEM REGISTROS neste trabalho.")
                else:
                    print("Trabalho concluido! Nao faltam dias.")
                return 0
            erp.localizar()
            # `--dias` e `--sem-registros` sao operacoes pontuais sobre uma
            # lista fixa: o modo insistente nao se aplica (insistiria em dias
            # de fora do escopo). `--falhas` insiste so nas falhas.
            insistir_aqui = bool(cfg.modo_insistente) and not (
                args.dias or args.sem_registros
            )
            cfg_insistente_anterior = cfg.modo_insistente
            cfg.modo_insistente = insistir_aqui
            try:
                executar_lote(
                    erp, plan, estado, cfg, log, pend,
                    teste=args.teste,
                    forcar=(
                        bool(t.data.get("refazer"))
                        or bool(args.sem_registros)
                        or bool(args.dias)
                    ),
                    interativo=False,
                    trabalho=None if args.teste else t,
                    escopo="falhas" if args.falhas else "pendentes",
                )
            finally:
                cfg.modo_insistente = cfg_insistente_anterior
            return 0
        modo_periodo = args.periodo or (args.de is not None or args.ate is not None)

        if args.teste and not (args.data or modo_periodo or args.pendentes):
            parser.error("--teste precisa de --data, --periodo/--de/--ate, --trabalho ou --pendentes")

        if args.falhas and not (args.trabalho or args.continuar):
            parser.error("--falhas precisa de --trabalho ou --continuar")
        if args.erp and not args.contar:
            parser.error("--erp precisa de --contar")



        # Um dia especifico
        if args.data:
            erp.localizar()
            executar_lote(
                erp, plan, estado, cfg, log, [args.data],
                teste=args.teste, forcar=args.forcar, interativo=False,
            )
            return 0

        # Periodo com arquivo de trabalho
        if modo_periodo:
            try:
                inicio = args.de or parse_date_arg(cfg.periodo_inicio)
            except Exception as exc:
                log.error(f"Periodo inicial invalido no config.json: {exc}")
                return 2
            try:
                fim = args.ate or parse_date_arg_fim(cfg.periodo_fim)
            except Exception as exc:
                log.error(f"Periodo final invalido no config.json: {exc}")
                return 2
            if fim < inicio:
                log.error("A data final do periodo e menor que a inicial.")
                return 2

            if args.teste:
                dias = dias_periodo(inicio, fim)
                dias = filtrar_a_processar(plan, estado, dias, forcar=args.forcar, teste=True)
                if not dias:
                    print("Nada para testar.")
                    return 0
                erp.localizar()
                executar_lote(
                    erp, plan, estado, cfg, log, dias,
                    teste=True, forcar=args.forcar, interativo=False,
                )
                return 0

            path = TRABALHOS_DIR / Trabalho.nome_arquivo(
                cfg.base, inicio, fim, cfg.nome_empresa()
            )
            if path.exists() and not args.novo_trabalho:
                t = Trabalho.carregar(path)
                print(f"Trabalho existente encontrado; continuando: {t.json_path}")
            else:
                t = Trabalho.criar(
                    cfg.base, inicio, fim, cfg.pasta_xml, plan, estado,
                    refazer=args.forcar,
                    empresa=cfg.empresa, empresa_nome=cfg.nome_empresa(),
                )
                print(f"Trabalho criado: {t.json_path}")
                print("Cada dia e uma linha no JSON; o final tem a exportacao mensal.")

            limite = args.limite if args.limite is not None else cfg.limite_periodo
            if args.dias:
                pend = sorted(set(args.dias))
                print(
                    f"Modo --dias: processando SOMENTE {len(pend)} dia(s) "
                    "escolhido(s)."
                )
            elif args.sem_registros:
                pend = t.sem_registros(limite)
            elif args.falhas:
                pend = t.falhas(limite)
            else:
                pend = t.pendentes(limite)
            print(t.resumo())
            interativo = (
                sys.stdin.isatty()
                and not os.environ.get("BAIXADOR_PAINEL_STATUS")
            )
            if (
                not args.teste
                and not args.sem_conferir
                and not args.falhas
                and not args.sem_registros
                and not args.dias
            ):
                if not conferir_antes_de_continuar(
                    t, cfg, log, interativo=interativo
                ):
                    return 3
            if not pend:
                if args.sem_registros:
                    print("Nenhum dia marcado como SEM REGISTROS neste trabalho.")
                elif args.falhas:
                    print("Nenhum dia em FALHA neste trabalho.")
                else:
                    print("Trabalho concluido! Nao faltam dias.")
                return 0
            erp.localizar()
            # Aviso flutuante (toast) do modo trabalho: fica na tela ate o fim.
            iniciar_aviso_flutuante(cfg, log, f"Preparando: {t.resumo()}")
            try:
                executar_lote(
                    erp, plan, estado, cfg, log, pend,
                    forcar=(
                        bool(t.data.get("refazer"))
                        or bool(args.sem_registros)
                        or bool(args.dias)
                    ),
                    interativo=False,
                    trabalho=t,
                )
            finally:
                fechar_aviso_flutuante()
            return 0

        # Dias pendentes (sem trabalho)
        if args.pendentes:
            hoje = date.today()
            inicio = args.de or date(hoje.year, 1, 1)
            fim = args.ate or (hoje - timedelta(days=1))
            dias = dias_pendentes(plan, estado, inicio, fim)
            limite = args.limite if args.limite is not None else cfg.limite_pendentes
            if limite > 0:
                dias = dias[:limite]
            print(resumo_pendentes(plan, dias))
            if not dias:
                print("Nada para fazer.")
                return 0
            erp.localizar()
            iniciar_aviso_flutuante(
                cfg, log, f"{len(dias)} dia(s) pendente(s) no periodo"
            )
            try:
                executar_lote(
                    erp, plan, estado, cfg, log, dias,
                    teste=args.teste, forcar=args.forcar,
                    interativo=False, trabalho=None,
                )
            finally:
                fechar_aviso_flutuante()
            return 0

        menu(cfg, erp, plan, estado, log)
        return 0
    except Abortado as exc:
        log.warn(f"Processamento abortado pelo operador: {exc}")
        print()
        print(f"*** PROCESSAMENTO ABORTADO PELO OPERADOR ({exc}) ***")
        print("O trabalho foi salvo; use a opcao Continuar para retomar.")
        return 130
    finally:
        ABORTADOR.parar()
        log.close()

if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\nInterrompido pelo usuario.")
        sys.exit(130)
