# -*- coding: utf-8 -*-
"""Publica uma release no GitHub com o BaixadorXML.exe anexado.

Uso (o token NAO fica salvo em arquivo):

    set GITHUB_TOKEN=ghp_...
    python publicar_release.py
    python publicar_release.py --notas "corrige X, melhora Y"

O repositorio vem do config.json (`atualizacao_repo`) e a versao de
`versao.py`. A tag sai como `v1.6.0`.

Antes de rodar: gere o EXE com build_exe.bat (dist\\BaixadorXML.exe).

Para criar um token: GitHub -> Settings -> Developer settings ->
Personal access tokens -> Tokens (classic) -> Generate new token, com o
escopo `repo` (ou fine-grained com "Contents: Read and write" no repositorio).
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

import baixar_xml as bx
import versao as versao_mod

API = "https://api.github.com"
ARQUIVO = "BaixadorXML.exe"


def _token() -> str:
    token = (os.environ.get("GITHUB_TOKEN") or "").strip()
    if not token:
        print(
            "Falta o token do GitHub.\n\n"
            "No mesmo terminal, rode:\n"
            "    set GITHUB_TOKEN=seu_token_aqui\n"
            "e execute de novo."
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
        with urllib.request.urlopen(req, timeout=180) as resp:
            texto = resp.read()
            return resp.status, (json.loads(texto) if texto else {})
    except urllib.error.HTTPError as exc:
        detalhe = exc.read().decode("utf-8", errors="replace")
        try:
            msg = json.loads(detalhe).get("message") or detalhe
        except Exception:
            msg = detalhe
        raise SystemExit(f"GitHub respondeu {exc.code}: {msg}") from exc


def _notas_padrao(versao: str) -> str:
    return (
        f"Versão {versao} do Baixador XML.\n\n"
        "- Atualização agora é feita pelo próprio painel (GitHub Releases).\n"
        "- Progresso da rodada ao vivo: dia/aba atual e arquivos gravados.\n"
        "- O \"0 registros\" só é aceito com dia de controle (evita marcar dias\n"
        "  como SEM REGISTROS quando o ERP perde a conexão).\n"
        "- Reconexão automática após queda do ERP.\n"
        "- Botão \"Reconferir Suspeitos\" para recuperar dias perdidos.\n"
    )


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(description="Publica a release no GitHub.")
    p.add_argument("--notas", default="", help="texto das notas da release")
    p.add_argument("--repo", default="", help="dono/repositorio (padrao: config.json)")
    p.add_argument("--exe", default="", help="caminho do exe (padrao: dist/BaixadorXML.exe)")
    p.add_argument("--pre", action="store_true", help="marca como pre-release")
    p.add_argument("--sem-anexo", action="store_true",
                   help="cria a release sem anexar o exe (nao recomendado)")
    args = p.parse_args(argv)

    cfg = bx.Config.load()
    repo = (args.repo or getattr(cfg, "atualizacao_repo", "") or "").strip()
    if not repo or "/" not in repo:
        print("Configure 'atualizacao_repo' (dono/repositorio) no config.json.")
        return 2
    versao = versao_mod.VERSAO
    tag = f"v{versao}"
    exe = Path(args.exe) if args.exe else (
        bx.APP_DIR / "dist" / ARQUIVO
    )
    if not args.sem_anexo and not exe.exists():
        print(
            f"Nao encontrei {exe}.\n"
            "Rode build_exe.bat primeiro (ele gera dist\\BaixadorXML.exe)."
        )
        return 2

    token = _token()
    print(f"Repositorio: {repo}")
    print(f"Versao/tag.: {tag}")
    if exe.exists():
        print(f"Executavel..: {exe} ({exe.stat().st_size / 1e6:.1f} MB)")

    notas = args.notas.strip() or _notas_padrao(versao)

    # 1) cria a release
    corpo = {
        "tag_name": tag,
        "name": tag,
        "body": notas,
        "draft": False,
        "prerelease": bool(args.pre),
    }
    status, release = _pedir(
        "POST", f"{API}/repos/{repo}/releases", token, corpo=corpo
    )
    if status not in (200, 201):
        print(f"Resposta inesperada: {status}")
        return 2
    print(f"Release criada: {release.get('html_url')}")

    # 2) anexa o exe
    if not args.sem_anexo:
        upload = str(release.get("upload_url") or "").split("{")[0]
        if not upload:
            print("A release foi criada, mas a API nao devolveu upload_url.")
            return 2
        url = f"{upload}?name={ARQUIVO}"
        print("Enviando o executavel... (pode demorar)")
        status, asset = _pedir("POST", url, token, bruto=exe.read_bytes())
        if status not in (200, 201):
            print(f"Falha no upload: {status}")
            return 2
        print(f"Anexado: {asset.get('name')} ({asset.get('size')} bytes)")

    # 3) confere pela mesma API que o painel usa
    print()
    try:
        import atualizacao as atu
        info = atu.verificar(repo=repo, canal="pre" if args.pre else "estavel")
        print("Verificacao pelo painel:")
        print(" ", info.resumo().replace("\n", "\n  "))
    except Exception as exc:
        print(f"(nao consegui confirmar agora: {exc})")

    print()
    print("Pronto. Os paineis com este repositorio configurado vao ver a")
    print(f"versao {versao} na proxima verificacao.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
