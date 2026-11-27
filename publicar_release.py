# -*- coding: utf-8 -*-
"""Publica o codigo e a release (com o EXE) no GitHub.

Faz tudo em um passo:
  1. confere se o token do GitHub tem permissao no repositorio;
  2. envia o codigo (commit + push) para o repositorio principal;
  3. cria a release da versao atual (versao.py) e anexa o BaixadorXML.exe;
  4. confere pela mesma API que o painel usa.

De onde vem o token (o primeiro que existir):
  - variavel de ambiente GITHUB_TOKEN;
  - arquivo `.github_token` na pasta do programa (fica no .gitignore).

O token precisa de "Contents: Read and write" nesse repositorio
(token fine-grained) ou do escopo `repo` (token classic).

Uso:
    python publicar_release.py                 (codigo + release)
    python publicar_release.py --so-release    (so a release)
    python publicar_release.py --notas "texto"
    python publicar_release.py --pre           (pre-release)
"""
from __future__ import annotations

import argparse
import json
import os
import subprocess
import sys
import urllib.error
import urllib.request
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

APP_DIR = Path(__file__).resolve().parent
import baixar_xml as bx
import versao as versao_mod

API = "https://api.github.com"
ARQUIVO = "BaixadorXML.exe"
TOKEN_ARQUIVO = APP_DIR / ".github_token"


def _token() -> str:
    token = (os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN") or "").strip()
    if not token and TOKEN_ARQUIVO.exists():
        try:
            token = TOKEN_ARQUIVO.read_text(encoding="utf-8").strip()
        except OSError:
            token = ""
    if not token:
        print(
            "Falta o token do GitHub.\n\n"
            "Crie um token em: GitHub -> Settings -> Developer settings ->\n"
            "  Personal access tokens -> Tokens (classic) -> Generate new token\n"
            "  (escopo `repo`)  -- ou fine-grained com Contents: Read and write.\n\n"
            f"Salve o token (so o token, uma linha) em:\n  {TOKEN_ARQUIVO}\n"
            "Esse arquivo esta no .gitignore e nao vai para o repositorio."
        )
        raise SystemExit(2)
    return token


def _pedir(metodo: str, url: str, token: str, corpo=None, bruto: bytes | None = None):
    headers = {
        "Authorization": f"Bearer {token}",
        "Accept": "application/vnd.github+json",
        "User-Agent": f"BaixadorXML/{versao_mod.VERSAO}",
        "X-GitHub-Api-Version": "2022-11-28",
    }
    dados = None
    if bruto is not None:
        dados = bruto
        headers["Content-Type"] = "application/octet-stream"
    elif corpo is not None:
        dados = json.dumps(corpo).encode("utf-8")
        headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=dados, headers=headers, method=metodo)
    try:
        with urllib.request.urlopen(req, timeout=300) as resp:
            texto = resp.read()
            return resp.status, (json.loads(texto) if texto else {})
    except urllib.error.HTTPError as exc:
        detalhe = exc.read().decode("utf-8", errors="replace")
        try:
            msg = json.loads(detalhe).get("message") or detalhe
        except Exception:
            msg = detalhe
        return exc.code, {"erro": msg}
    except urllib.error.URLError as exc:
        return 0, {"erro": f"sem conexao ({exc.reason})"}


def _git(*args: str) -> tuple[int, str]:
    p = subprocess.run(
        ["git", *args], cwd=str(APP_DIR), capture_output=True, text=True,
        errors="replace", timeout=300,
    )
    return p.returncode, (p.stdout or "") + (p.stderr or "")


def _repo_web(repo: str) -> str:
    return f"https://github.com/{repo}.git"


def _configurar_remoto(repo: str) -> None:
    rc, saida = _git("remote", "get-url", "origin")
    desejado = _repo_web(repo)
    if rc != 0:
        _git("remote", "add", "origin", desejado)
        print("remoto 'origin' criado")
    elif saida.strip() != desejado:
        _git("remote", "set-url", "origin", desejado)
        print(f"remoto 'origin' atualizado para {desejado}")


def enviar_codigo(repo: str) -> bool:
    _configurar_remoto(repo)
    if not (APP_DIR / ".git").exists():
        _git("init")
        _git("branch", "-M", "main")
    rc, saida = _git("add", "-A")
    if rc != 0:
        print("git add falhou:", saida.strip()[:400])
        return False
    rc, saida = _git("status", "--porcelain")
    if saida.strip():
        _git(
            "commit", "-m",
            f"Baixador XML {versao_mod.VERSAO}",
        )
        print("commit criado")
    else:
        print("nada novo para commitar")
    # envia a main
    rc, saida = _git("push", "-u", "origin", "HEAD:main")
    if rc != 0:
        print("git push falhou:")
        print(saida.strip()[:800])
        return False
    print("codigo enviado para o GitHub")
    return True


def _notas_padrao(versao: str) -> str:
    return (
        f"Versão {versao} do Baixador XML.\n\n"
        "- Atualização pelo painel via GitHub Releases\n"
        "  (verifica, baixa e troca o EXE sozinho, com sua confirmação).\n"
        "- Progresso da rodada ao vivo: barra, badges e dia/aba atual.\n"
        "- O \"0 registros\" só é aceito com dia de controle: evita marcar\n"
        "  dias como SEM REGISTROS quando o ERP perde a conexão.\n"
        "- Reconexão automática do ERP, refazendo o dia/bloco.\n"
        "- Botão \"Reconferir Suspeitos\" para recuperar dias perdidos.\n"
        "- Versão carimbada no EXE (Propriedades do arquivo).\n"
    )


def _release_existente(repo: str, tag: str, token: str) -> dict | None:
    status, dados = _pedir(
        "GET", f"{API}/repos/{repo}/releases/tags/{tag}", token
    )
    if status == 200 and isinstance(dados, dict):
        return dados
    return None


def _remover_asset(repo: str, release: dict, nome: str, token: str) -> None:
    for asset in release.get("assets") or []:
        if str(asset.get("name") or "").lower() == nome.lower():
            _pedir(
                "DELETE",
                f"{API}/repos/{repo}/releases/assets/{asset.get('id')}",
                token,
            )
            print(f"asset antigo removido: {nome}")


def _anexar(repo: str, release: dict, exe: Path, token: str) -> bool:
    upload = str(release.get("upload_url") or "").split("{")[0]
    if not upload:
        print("a API nao devolveu upload_url")
        return False
    print(f"enviando {exe.name} ({exe.stat().st_size / 1e6:.1f} MB)...")
    status, asset = _pedir(
        "POST", f"{upload}?name={ARQUIVO}", token, bruto=exe.read_bytes()
    )
    if status not in (200, 201):
        print(f"envio falhou ({status}): {asset.get('erro')}")
        return False
    print(f"anexado: {asset.get('name')} ({asset.get('size')} bytes)")
    return True


def publicar_release(
    repo: str,
    versao: str,
    exe: Path | None,
    token: str,
    notas: str,
    pre: bool,
    substituir: bool = True,
) -> bool:
    tag = f"v{versao}"
    existente = _release_existente(repo, tag, token)
    if existente and not substituir:
        print(f"a release {tag} ja existe; nada a fazer")
        return True
    if existente:
        print(f"release {tag} ja existe; atualizando")
        if exe is not None:
            _remover_asset(repo, existente, ARQUIVO, token)
        status, release = _pedir(
            "PATCH",
            f"{API}/repos/{repo}/releases/{existente.get('id')}",
            token,
            corpo={"body": notas, "prerelease": bool(pre)},
        )
    else:
        status, release = _pedir(
            "POST",
            f"{API}/repos/{repo}/releases",
            token,
            corpo={
                "tag_name": tag,
                "name": tag,
                "body": notas,
                "draft": False,
                "prerelease": bool(pre),
            },
        )
    if status not in (200, 201):
        print(f"GitHub respondeu {status}: {release.get('erro')}")
        return False
    print(f"release: {release.get('html_url')}")
    if exe is not None:
        if not _anexar(repo, release, exe, token):
            return False
    return True


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Publica codigo e release no GitHub.")
    p.add_argument("--notas", default="", help="texto das notas da release")
    p.add_argument("--exe", default="", help="exe a anexar (padrao: dist/BaixadorXML.exe)")
    p.add_argument("--pre", action="store_true", help="marca como pre-release")
    p.add_argument("--so-release", action="store_true", help="nao envia o codigo")
    p.add_argument("--so-codigo", action="store_true", help="nao publica a release")
    p.add_argument("--sem-anexo", action="store_true", help="release sem o exe")
    args = p.parse_args(argv)

    repo = _repo_do_programa()
    if not repo or "/" not in repo:
        print("Nao encontrei o repositorio fixo no programa (versao.py -> REPO).")
        return 2
    versao = versao_mod.VERSAO
    exe = Path(args.exe) if args.exe else (APP_DIR / "dist" / ARQUIVO)

    print(f"Repositorio: {repo}")
    print(f"Versao/tag.: v{versao}")
    if exe.exists():
        print(f"Executavel..: {exe} ({exe.stat().st_size / 1e6:.1f} MB)")
    elif not args.sem_anexo and not args.so_codigo:
        print(f"Nao encontrei {exe}. Rode build_exe.bat primeiro.")
        return 2

    token = _token()

    # 1) o token consegue publicar aqui?
    status, eu = _pedir("GET", f"{API}/user", token)
    if status != 200:
        print(f"Token invalido ou expirado (HTTP {status}). Gere outro.")
        return 2
    print(f"Token do usuario: {eu.get('login')}")
    status, info = _pedir("GET", f"{API}/repos/{repo}", token)
    if status != 200:
        print(
            f"O token nao tem acesso a {repo} (HTTP {status}: "
            f"{info.get('erro')}). Confira se o repositorio e o token batem."
        )
        return 2
    perms = info.get("permissions") or {}
    if not perms.get("push"):
        print(
            "O token NAO tem permissao de escrita nesse repositorio.\n"
            "Use um token do dono/colaborador com 'Contents: Read and write'."
        )
        return 2
    print("Permissao de escrita: ok")

    if not args.so_release:
        if not enviar_codigo(repo):
            return 3
    if args.so_codigo:
        print("\nCodigo publicado. (release nao solicitada)")
        return 0

    notas = args.notas.strip() or _notas_padrao(versao)
    if not publicar_release(
        repo, versao, None if args.sem_anexo else exe, token, notas, args.pre
    ):
        return 3

    # 3) confere pela mesma API que o painel usa
    print()
    try:
        import atualizacao as atu
        rel = atu.verificar(canal="pre" if args.pre else "estavel")
        print("Verificacao pelo painel:")
        print("  " + rel.resumo().replace("\n", "\n  "))
    except Exception as exc:
        print(f"(nao consegui confirmar agora: {exc})")

    print()
    print("Pronto. Os paineis vao ver a versao nova na proxima verificacao.")
    return 0


def _repo_do_programa() -> str:
    try:
        import atualizacao as atu
        return atu.repositorio_oficial()
    except Exception:
        return str(getattr(versao_mod, "REPO", "") or "")


if __name__ == "__main__":
    sys.exit(main())
