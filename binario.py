# -*- coding: utf-8 -*-
"""Launcher do executavel.

Sem argumentos: abre o painel (console escondido).
Com argumentos: roda o CLI do baixar_xml.py (mesmos parametros do .py).
Com `--aplicar-atualizacao`: roda como instalador (troca o EXE antigo).
"""
from __future__ import annotations

import ctypes
import os
import sys


def _esconder_console() -> None:
    if os.name != "nt":
        return
    try:
        hwnd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd:
            ctypes.windll.user32.ShowWindow(hwnd, 0)
    except Exception:
        pass


def _arg(nome: str) -> str:
    """Valor do argumento '--nome valor' (vazio se nao vier)."""
    try:
        i = sys.argv.index(nome)
        return sys.argv[i + 1]
    except (ValueError, IndexError):
        return ""


def main() -> int:
    args = sys.argv[1:]

    # Instalador da atualizacao: o EXE NOVO espera o antigo sair, troca o
    # arquivo e reabre o programa. Feito aqui (e nao em .bat) para nao
    # depender da pagina de codigo do console com caminhos acentuados.
    if "--aplicar-atualizacao" in args:
        _esconder_console()
        from pathlib import Path

        import atualizacao as atu

        try:
            pid = int(_arg("--pid") or 0)
        except ValueError:
            pid = 0
        alvo = _arg("--alvo")
        if not alvo:
            atu._log_instalacao("--aplicar-atualizacao sem --alvo")
            return 2
        # Executa a troca e registra o resultado no log; se falhar, reabre o
        # programa antigo para o operador nao ficar sem nada na tela.
        return atu.executar_instalacao(pid, Path(alvo))

    if args:
        from baixar_xml import main as cli_main

        return cli_main(args)

    _esconder_console()

    from painel import main as panel_main

    return panel_main()


if __name__ == "__main__":
    sys.exit(main())
