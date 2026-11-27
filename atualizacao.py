# -*- coding: utf-8 -*-
"""Atualizacao do Baixador XML pelas releases do GitHub.

Fluxo:
  1. `verificar()` pergunta a API do GitHub qual e a ultima release;
  2. se a versao da release for maior que a local (`versao.py`), o painel
     mostra as notas e pergunta se quer atualizar;
  3. `baixar()` salva o novo BaixadorXML.exe em uma pasta temporaria;
  4. `aplicar()` grava um .bat que espera este programa fechar, troca o EXE
     e abre a versao nova.

Nada aqui mexe em config.json, trabalhos, manifestos, logs ou no acervo de
XMLs: a troca e somente do executavel.
"""
from __future__ import annotations

import ctypes
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.error
import urllib.request
from dataclasses import dataclass, field
from pathlib import Path
from typing import Callable, Optional

try:
    import versao as versao_mod
except Exception:  # pragma: no cover - so acontece em build mal montado
    class versao_mod:  # type: ignore[no-redef]
        VERSAO = "0.0.0"
        REPO_PADRAO = ""

        @staticmethod
        def eh_mais_nova(candidata: str, atual: str) -> bool:
            return False


APP_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
NOME_EXE = "BaixadorXML.exe"
API_RELEASE = "https://api.github.com/repos/{repo}/releases/{canal}"
USER_AGENT = f"BaixadorXML/{versao_mod.VERSAO}"


class ErroAtualizacao(RuntimeError):
    """Falha ao consultar, baixar ou aplicar uma atualizacao."""


@dataclass
class Release:
    """Uma release encontrada no GitHub (e a comparacao com a versao local)."""

    versao: str = ""
    tag: str = ""
    notas: str = ""
    pagina: str = ""
    url_exe: str = ""
    nome_exe: str = ""
    tamanho: int = 0
    publicado_em: str = ""
    atual: str = versao_mod.VERSAO
    pre_release: bool = False

    @property
    def tem_nova(self) -> bool:
        return bool(self.versao) and versao_mod.eh_mais_nova(self.versao, self.atual)

    def resumo(self) -> str:
        if not self.versao:
            return "Nenhuma release encontrada."
        linha = f"Versao publicada: {self.versao} | instalada: {self.atual}"
        if self.tem_nova:
            linha += " — atualizacao disponivel."
        else:
            linha += " — voce ja esta na versao mais nova."
        if self.url_exe:
            tamanho = f" ({self.tamanho / 1e6:.1f} MB)" if self.tamanho else ""
            linha += f"\nArquivo: {self.nome_exe or 'BaixadorXML.exe'}{tamanho}"
        elif self.tem_nova:
            linha += (
                "\nAtencao: a release nao tem o BaixadorXML.exe anexado; "
                "baixe manualmente pela pagina."
            )
        return linha


def normalizar_repo(repo: str) -> str:
    """Aceita 'dono/repo', a URL do GitHub ou o .git e devolve 'dono/repo'."""
    texto = (repo or "").strip()
    if not texto:
        return ""
    texto = re.sub(r"^https?://(www\.)?github\.com/", "", texto, flags=re.I)
    texto = re.sub(r"^git@github\.com:", "", texto, flags=re.I)
    texto = texto.removesuffix(".git").strip("/")
    partes = [p for p in texto.split("/") if p]
    if len(partes) >= 2:
        return f"{partes[0]}/{partes[1]}"
    return texto


def repositorio_oficial() -> str:
    """Repositorio fixo das releases (versao.py).

    De proposito NAO le config.json: a fonte de atualizacao tem que ser a
    mesma em todas as instalacoes. Se o modulo de versao estiver ausente,
    cai no valor conhecido.
    """
    fixo = str(getattr(versao_mod, "REPO", "") or "").strip()
    if not fixo:
        fixo = str(getattr(versao_mod, "REPO_PADRAO", "") or "").strip()
    return normalizar_repo(fixo)


def _pedir_json(url: str, timeout: float = 20.0):
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": USER_AGENT,
            "Accept": "application/vnd.github+json",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            bruto = resp.read()
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise ErroAtualizacao(
                "Repositorio/release nao encontrado no GitHub. Confira o nome "
                "do repositorio e se existe uma release publicada."
            ) from exc
        if exc.code in (403, 429):
            raise ErroAtualizacao(
                "O GitHub limitou as consultas (muitas verificacoes seguidas). "
                "Tente de novo mais tarde."
            ) from exc
        raise ErroAtualizacao(f"O GitHub respondeu erro {exc.code} ({exc.reason}).") from exc
    except urllib.error.URLError as exc:
        raise ErroAtualizacao(
            f"Sem conexao com o GitHub ({exc.reason}). Verifique a internet."
        ) from exc
    try:
        dados = json.loads(bruto.decode("utf-8", errors="replace"))
    except Exception as exc:
        raise ErroAtualizacao(f"Resposta inesperada do GitHub: {exc}") from exc
    # As listas (ex.: /releases) tambem sao validas; a validacao do formato e
    # feita por quem chamou.
    return dados


def _montar_release(dados: dict) -> Release:
    tag = str(dados.get("tag_name") or dados.get("name") or "")
    info = Release(
        versao=tag.lstrip("vV"),
        tag=tag,
        notas=str(dados.get("body") or "").strip(),
        pagina=str(dados.get("html_url") or ""),
        publicado_em=str(dados.get("published_at") or ""),
        pre_release=bool(dados.get("prerelease")),
    )
    melhor: Optional[dict] = None
    for asset in dados.get("assets") or []:
        if not isinstance(asset, dict):
            continue
        nome = str(asset.get("name") or "")
        if not nome.lower().endswith(".exe"):
            continue
        # Prefere o BaixadorXML.exe; senao aceita o primeiro .exe.
        if nome.lower() == NOME_EXE.lower():
            melhor = asset
            break
        if melhor is None:
            melhor = asset
    if melhor is not None:
        info.url_exe = str(
            melhor.get("browser_download_url") or melhor.get("url") or ""
        )
        info.nome_exe = str(melhor.get("name") or "")
        try:
            info.tamanho = int(melhor.get("size") or 0)
        except (TypeError, ValueError):
            info.tamanho = 0
    return info


def verificar(
    repo: str = "",
    canal: str = "estavel",
    timeout: float = 20.0,
) -> Release:
    """Consulta a ultima release e diz se ha versao nova.

    O repositorio e o oficial (fixo em versao.py); o parametro `repo` existe
    so para testes. `canal`: "estavel" (latest) ou "pre" (inclui pre-releases).
    """
    nome = normalizar_repo(repo) or repositorio_oficial()
    if not nome or "/" not in nome:
        raise ErroAtualizacao(
            "Repositorio de atualizacao nao definido no programa "
            "(versao.py -> REPO). Avise o suporte."
        )
    if canal == "pre":
        url = f"https://api.github.com/repos/{nome}/releases?per_page=10"
        lista = _pedir_json(url, timeout=timeout)
        if isinstance(lista, dict):
            lista = [lista]
        for dados in lista:
            if isinstance(dados, dict) and not dados.get("draft"):
                return _montar_release(dados)
        raise ErroAtualizacao(
            f"O repositorio {nome} existe, mas ainda nao tem release "
            "publicada. Crie uma release com a tag da versao (ex.: v1.6.0) e "
            "anexe o BaixadorXML.exe."
        )
    try:
        dados = _pedir_json(
            API_RELEASE.format(repo=nome, canal="latest"), timeout=timeout
        )
    except ErroAtualizacao as exc:
        if "nao encontrado" not in str(exc).lower():
            raise
        # Repositorio existe mas sem release (a API responde 404 nos dois
        # casos). Confere o repositorio para dar a mensagem certa.
        try:
            _pedir_json(f"https://api.github.com/repos/{nome}", timeout=timeout)
        except ErroAtualizacao:
            raise exc
        raise ErroAtualizacao(
            f"O repositorio {nome} existe, mas ainda nao tem release "
            "publicada.\n\nPara publicar: crie uma release no GitHub com a "
            "tag da versao (ex.: v1.6.0) e anexe o BaixadorXML.exe como "
            "arquivo da release."
        ) from exc
    return _montar_release(dados)


def baixar(
    info: Release,
    destino: Optional[Path] = None,
    progresso: Optional[Callable[[int, int], None]] = None,
    timeout: float = 60.0,
) -> Path:
    """Baixa o EXE da release. Devolve o caminho do arquivo baixado."""
    if not info.url_exe:
        raise ErroAtualizacao(
            "A release nao tem um BaixadorXML.exe anexado. Baixe manualmente "
            + (f"em {info.pagina}" if info.pagina else "pela pagina da release.")
        )
    if destino is None:
        pasta = Path(tempfile.gettempdir()) / "baixador_atualizacao"
        pasta.mkdir(parents=True, exist_ok=True)
        nome = info.nome_exe or NOME_EXE
        destino = pasta / f"{info.versao}_{nome}"
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    tmp = destino.with_suffix(destino.suffix + ".part")
    req = urllib.request.Request(
        info.url_exe, headers={"User-Agent": USER_AGENT}
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp, open(tmp, "wb") as f:
            total = int(resp.headers.get("Content-Length") or info.tamanho or 0)
            baixado = 0
            while True:
                bloco = resp.read(1024 * 256)
                if not bloco:
                    break
                f.write(bloco)
                baixado += len(bloco)
                if progresso is not None:
                    try:
                        progresso(baixado, total)
                    except Exception:
                        pass
    except urllib.error.HTTPError as exc:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise ErroAtualizacao(
            f"Falha ao baixar a atualizacao (HTTP {exc.code})."
        ) from exc
    except urllib.error.URLError as exc:
        try:
            tmp.unlink()
        except OSError:
            pass
        raise ErroAtualizacao(
            f"Sem conexao para baixar a atualizacao ({exc.reason})."
        ) from exc
    except OSError as exc:
        raise ErroAtualizacao(f"Nao consegui gravar o arquivo baixado: {exc}") from exc
    tamanho = tmp.stat().st_size
    if tamanho < 1024 * 1024:
        # Um EXE com menos de 1 MB e erro de download/pagina de login.
        try:
            tmp.unlink()
        except OSError:
            pass
        raise ErroAtualizacao(
            "O arquivo baixado parece invalido (muito pequeno). "
            "Tente de novo ou baixe pela pagina da release."
        )
    os.replace(tmp, destino)
    return destino


def exe_atual() -> Optional[Path]:
    """Caminho do EXE em execucao (None quando roda pelo codigo-fonte)."""
    if not getattr(sys, "frozen", False):
        return None
    return Path(sys.executable).resolve()


def _log_instalacao(texto: str) -> None:
    try:
        pasta = Path(tempfile.gettempdir())
        with open(pasta / "baixador_atualizacao.log", "a", encoding="utf-8") as f:
            f.write(f"[{_agora()}] {texto}\n")
    except Exception:
        pass


def _agora() -> str:
    import datetime as _dt

    return _dt.datetime.now().strftime("%d/%m/%Y %H:%M:%S")


def esperar_processo(pid: int, timeout: float = 300.0) -> bool:
    """Espera o processo `pid` terminar. True se ele ja nao existe."""
    if pid <= 0:
        return True
    try:
        SYNCHRONIZE = 0x00100000
        k = ctypes.windll.kernel32
        k.OpenProcess.restype = ctypes.c_void_p
        h = k.OpenProcess(SYNCHRONIZE, False, int(pid))
        if not h:
            return True  # processo ja saiu
        try:
            # WAIT_OBJECT_0 = sinalizado (saiu); WAIT_TIMEOUT = ainda rodando.
            r = k.WaitForSingleObject(ctypes.c_void_p(h), int(timeout * 1000))
            return r == 0
        finally:
            k.CloseHandle(ctypes.c_void_p(h))
    except Exception:
        return False


def _copiar_com_retry(origem: Path, destino: Path, tentativas: int = 40) -> bool:
    """Copia o EXE, insistindo enquanto o Windows ainda segura o arquivo."""
    alvo = Path(destino)
    for i in range(1, tentativas + 1):
        try:
            tmp = alvo.with_suffix(alvo.suffix + f".novo{i}")
            shutil.copyfile(origem, tmp)
            os.replace(tmp, alvo)
            return alvo.stat().st_size == Path(origem).stat().st_size
        except (OSError, PermissionError) as exc:
            if i == tentativas:
                _log_instalacao(f"copia falhou apos {i} tentativas: {exc}")
                return False
            time.sleep(0.75)
    return False


def executar_instalacao(
    pid: int,
    alvo: Path,
    origem: Optional[Path] = None,
    reabrir: bool = True,
) -> int:
    """Troca o EXE antigo pelo novo e reabre o programa (roda no EXE novo).

    Chamado pelo proprio BaixadorXML.exe novo, com `--aplicar-atualizacao`.
    Nao usa .bat: caminho com acento e espacos passa como argumento do Windows
    (Unicode) sem depender da pagina de codigo do console.
    """
    alvo = Path(alvo)
    origem = Path(origem) if origem else exe_atual()
    if origem is None:
        _log_instalacao("origem desconhecida (nao esta congelado)")
        return 2
    _log_instalacao(f"instalando {origem} -> {alvo} (pid antigo={pid})")
    if not esperar_processo(pid):
        _log_instalacao("o processo antigo nao terminou; desistindo")
        return 3
    _log_instalacao("processo antigo encerrado")
    antigo = alvo.with_suffix(alvo.suffix + ".old")
    try:
        if alvo.exists():
            shutil.copyfile(alvo, antigo)
            _log_instalacao(f"backup: {antigo}")
    except Exception as exc:
        _log_instalacao(f"sem backup ({exc}); seguindo")
    if not _copiar_com_retry(origem, alvo):
        _log_instalacao("nao consegui trocar o executavel; mantendo o antigo")
        if reabrir and alvo.exists():
            try:
                subprocess.Popen([str(alvo)], cwd=str(alvo.parent))
            except Exception:
                pass
        return 4
    _log_instalacao("executavel trocado")
    if reabrir:
        try:
            subprocess.Popen([str(alvo)], cwd=str(alvo.parent))
            _log_instalacao("versao nova aberta")
        except Exception as exc:
            _log_instalacao(f"nao consegui abrir a versao nova: {exc}")
    try:
        if antigo.exists():
            antigo.unlink()
    except OSError:
        pass
    return 0


def _esta_elevado() -> bool:
    try:
        return bool(ctypes.windll.shell32.IsUserAnAdmin())
    except Exception:
        return False


def _shell_executar(exe: Path, argumentos: list[str], log_detalhe: str = "") -> bool:
    """Inicia um executavel que pode pedir elevacao (UAC).

    O BaixadorXML.exe e compilado com `--uac-admin`. Quando o painel JA esta
    elevado (o caso normal), o processo filho herda o token e sobe direto.
    Quando nao esta, `subprocess.Popen` falha com WinError 740 ("requer
    elevacao") e ai a elevacao e pedida ao Shell do Windows (`runas`).

    Devolve True se conseguiu disparar.
    """
    # 1) Caminho rapido: ja elevado, o filho herda a permissao.
    if os.name == "nt" and _esta_elevado():
        try:
            subprocess.Popen(
                [str(exe), *argumentos],
                cwd=str(Path(exe).parent),
                close_fds=True,
            )
            _log_instalacao(f"instalador iniciado (ja elevado): {exe.name}")
            return True
        except OSError as exc:
            _log_instalacao(f"Popen direto falhou ({exc}); tentando runas")

    # 2) Pedindo elevacao ao Shell (mostra o UAC).
    try:
        r = ctypes.windll.shell32.ShellExecuteW(
            None,
            "runas",
            str(exe),
            subprocess.list2cmdline(argumentos),
            str(Path(exe).parent),
            1,  # SW_SHOWNORMAL
        )
        if int(r) > 32:
            _log_instalacao(
                f"instalador elevado iniciado: {exe.name} {log_detalhe}"
            )
            return True
        if int(r) == 1223:
            _log_instalacao("UAC cancelado pelo usuario")
        elif int(r) == 5:
            _log_instalacao("acesso negado ao iniciar o instalador (codigo 5)")
        else:
            _log_instalacao(f"ShellExecuteW retornou {r}")
    except Exception as exc:
        _log_instalacao(f"ShellExecuteW levantou {exc!r}")

    # Nao ha terceiro caminho: `cmd /c start` responde sucesso mesmo quando
    # nada e executado, e um falso "iniciado" faria o painel fechar sem trocar
    # nada. Melhor devolver False e avisar o operador.
    return False


def aplicar(exe_baixado: Path, alvo: Optional[Path] = None) -> Path:
    """Inicia a troca do EXE pelo proprio arquivo baixado.

    Devolve o caminho do EXE baixado (que esta rodando como instalador).
    Quem chama deve encerrar o programa logo em seguida.
    """
    alvo = Path(alvo) if alvo else exe_atual()
    if alvo is None:
        raise ErroAtualizacao(
            "Este programa esta rodando pelo codigo-fonte (nao e um EXE), "
            "entao nao da para trocar o executavel sozinho. Baixe a release "
            "e use o novo BaixadorXML.exe."
        )
    exe_baixado = Path(exe_baixado)
    if not exe_baixado.exists():
        raise ErroAtualizacao("O arquivo baixado nao existe mais; baixe de novo.")
    if not alvo.exists():
        raise ErroAtualizacao(f"Nao encontrei o executavel em {alvo}.")
    # O EXE novo e o instalador: ele espera o processo atual sair, troca o
    # arquivo e reabre o programa.
    argumentos = [
        "--aplicar-atualizacao",
        "--pid", str(os.getpid()),
        "--alvo", str(alvo),
    ]
    if not _shell_executar(exe_baixado, argumentos, f"pid={os.getpid()}"):
        raise ErroAtualizacao(
            "Não consegui iniciar o instalador da atualização.\n"
            "Feche o programa e abra manualmente o arquivo baixado:\n"
            f"{exe_baixado}"
        )
    return exe_baixado


def verificar_e_baixar(
    repo: str = "",
    canal: str = "estavel",
    progresso: Optional[Callable[[int, int], None]] = None,
) -> tuple[Release, Optional[Path]]:
    """Atalho: verifica e, se houver versao nova com EXE, ja baixa."""
    info = verificar(repo=repo, canal=canal)
    if not info.tem_nova:
        return info, None
    return info, baixar(info, progresso=progresso)


def ultima_verificacao() -> float:
    """Epoch da ultima verificacao bem-sucedida (0 = nunca)."""
    try:
        return float(os.environ.get("BAIXADOR_ULTIMA_VERIFICACAO", "0") or 0)
    except Exception:
        return 0.0


def precisa_verificar(intervalo_horas: float = 24.0) -> bool:
    """True quando ja passou tempo suficiente da ultima verificacao."""
    marco = ultima_verificacao()
    if not marco:
        return True
    return (time.time() - marco) >= max(1.0, intervalo_horas) * 3600
