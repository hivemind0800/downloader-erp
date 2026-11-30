# -*- coding: utf-8 -*-
"""Versao do programa em um lugar so.

O build (build_exe.bat) le este arquivo para carimbar a versao no EXE e o
atualizador compara esta versao com a ultima release publicada no GitHub.
Para lancar uma versao nova: suba VERSAO, gere o EXE e publique a release
com o mesmo numero na tag (ex.: v1.6.0).
"""
from __future__ import annotations

# Formato: MAIOR.MENOR.CORRECAO (aceita tambem 4 numeros).
VERSAO = "1.6.5"

# Repositorio oficial das releases. Fica FIXO no codigo (nao e configuravel no
# painel): assim qualquer instalacao aponta para a mesma fonte de atualizacao.
REPO = "hivemind0800/downloader-erp"

# Mantido por compatibilidade; e o mesmo valor de REPO.
REPO_PADRAO = REPO


def versao_tupla(texto: str) -> tuple[int, ...]:
    """'v1.6.0' -> (1, 6, 0). Numeros ausentes viram 0."""
    import re

    if not texto:
        return (0,)
    m = re.search(r"(\d+(?:\.\d+)*)", str(texto))
    if not m:
        return (0,)
    partes = [int(x) for x in m.group(1).split(".")]
    while len(partes) < 3:
        partes.append(0)
    return tuple(partes)


def eh_mais_nova(candidata: str, atual: str = VERSAO) -> bool:
    """True quando a versao candidata e maior que a atual."""
    return versao_tupla(candidata) > versao_tupla(atual)
