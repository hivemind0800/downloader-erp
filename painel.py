# -*- coding: utf-8 -*-
"""Painel (Tkinter + ttkbootstrap) para configurar e disparar o baixador de XML.

Rode pelo painel.bat (ele eleva). O processamento roda em um subprocesso,
com o log aparecendo nesta janela.

Esta versao mudou APENAS a interface: ttkbootstrap, abas, barra de progresso,
badges e log colorido. Nenhuma regra de negocio foi alterada.
"""
from __future__ import annotations

import calendar
import ctypes
import json
import os
import subprocess
import sys
import tempfile
import threading
import time
from datetime import date, datetime
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

try:
    import ttkbootstrap as tb
except Exception:  # dependencia opcional: main() avisa se faltar
    tb = None  # type: ignore[assignment]

APP_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False)
    else Path(__file__).resolve().parent
)
sys.path.insert(0, str(APP_DIR))

try:
    import baixar_xml as bx
except (Exception, SystemExit) as exc:  # dependencia faltando ou config invalida
    raiz = tk.Tk()
    raiz.withdraw()
    messagebox.showerror(
        "Baixador XML",
        "Nao consegui carregar o baixar_xml.py.\n\n"
        f"{exc}\n\nRode o executar.bat uma vez para conferir as dependencias.",
    )
    sys.exit(1)

try:
    import versao as versao_mod
except Exception:  # pragma: no cover
    versao_mod = None  # type: ignore[assignment]

try:
    import atualizacao as updater
except Exception:  # pragma: no cover
    updater = None  # type: ignore[assignment]

VERSAO_APP = getattr(versao_mod, "VERSAO", "?")

TITULO = "Baixador XML - Painel"

# ---- tema (troque aqui em um lugar so) -------------------------------------
TEMA = "flatly"          # claro (padrao)
# TEMA = "darkly"        # escuro
TEMA_ESCURO = TEMA in ("darkly", "superhero", "cyborg", "vapor", "solar")

TAXA_ESTIMADA = {1: 0.50, 2: 0.95, 3: 1.40, 4: 1.65, 5: 1.85}
# Altura minima (px) reservada para o painel de log na janela. Em telas
# pequenas (1366x768) o conteudo das abas pedia mais altura do que existia e o
# log era esmagado ate sumir; esta reserva garante que ele continue visivel.
ALTURA_MIN_LOG = 190

MESES_PAINEL = (
    "", "Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
    "Julho", "Agosto", "Setembro", "Outubro", "Novembro", "Dezembro",
)
BLOCO_OPCOES = (
    ("Dia a dia", "dia"),
    ("7 em 7 dias", "7"),
    ("15 em 15 dias", "15"),
    ("Mês a mês", "mes"),
)
BLOCO_ROTULO_POR_MODO = {modo: rotulo for rotulo, modo in BLOCO_OPCOES}
MODO_POR_ROTULO = {rotulo: modo for rotulo, modo in BLOCO_OPCOES}
DESCRICAO = (
    "O que faz: baixa os XMLs do ERP dia a dia (ou em blocos de 7, 15 ou um mês), "
    "em abas paralelas. Cada dia é conferido por manifesto e só entra no acervo "
    "quando completo; se falhar, o staging fica e a próxima rodada retoma. "
    "Trabalho = um JSON por instância e período."
)

AJUDA = (
    DESCRICAO + "\n\n"
    "Configuração:\n"
    "• Instância (no topo da janela): empresa/banco que aparece no título do "
    "ERP. O nome da pasta de download acompanha a instância "
    "(Documentos\\<instância>) enquanto você não escolher outra pasta. Para "
    "outra instância, mude aqui e crie um novo trabalho.\n"
    "• Abas: quantas abas do Processamento salvam juntas (5 é o ponto doce).\n"
    "• Lote: dias por rodada; 0 = todos os pendentes.\n"
    "• Baixar em: Dia a dia pesquisa e salva um dia por vez no ERP. "
    "7 em 7, 15 em 15 e Mês a mês pesquisam o intervalo inteiro, salvam tudo "
    "numa tacada e separam os XMLs por dia no final (bem mais rápido). O lote "
    "continua valendo para dividir os dias entre as abas; se um bloco não "
    "fechar a conta, os dias ficam em FALHA (use Dia a dia ou Retentar falhas).\n"
    "• Gerar log detalhado: desligado, o arquivo de log recebe só avisos, "
    "erros e o resumo da rodada; a janela do painel continua mostrando o "
    "andamento normal.\n"
    "• Pasta XML: acervo final; o staging fica em _tmp_baixador, na pasta pai.\n"
    "• Avançado: abre o config.json para ajustar situação/índice, espera, "
    "timeouts e tentativas.\n\n"
    "Trabalho:\n"
    "• Continuar trabalho: processa os próximos dias PENDENTE/FALHA do JSON "
    "escolhido, em blocos do tamanho do lote.\n"
    "• Retentar falhas: processa SOMENTE os dias em FALHA do JSON escolhido, "
    "sem validar o acervo antes. Use quando a rodada terminou com falhas "
    "(ex.: queda de conexão, conferência sem bater) e você quer tentar de "
    "novo sem mexer nos dias pendentes.\n"
    "• Reconferir dias: UM botão que junta os dois casos antigos. Ele lista os "
    "dias marcados como SEM REGISTROS e os dias em FALHA que tem prova de "
    "registros (XML no acervo, manifesto ou staging) e pesquisa todos de novo "
    "no ERP. Se o dia tiver venda, é baixado; se continuar zerado, é "
    "reconfirmado antes de aceitar. Nada é apagado e os dias OK não são "
    "tocados.\n"
    "• Exportar mensais: gera o CSV do trabalho; não abre o ERP.\n"
    "• Validar trabalho: valida SOMENTE o trabalho escolhido contra os XMLs; "
    "separa NF-e de eventos e mostra faltantes, inválidos, duplicados e "
    "arquivos fora dos manifestos.\n"
    "• Contar acervo: conta os XMLs que existem de verdade na pasta, pela "
    "data de emissão dentro de cada XML (não pelo manifesto), e compara dia "
    "a dia com os registros do trabalho. Use para bater o período quando o "
    "JSON diz mais arquivos do que realmente existiu. Somente leitura.\n"
    "• Conferir no ERP: pergunta ao próprio sistema quantos registros existem "
    "em cada dia do período (pesquisa, marca e desmarca, sem salvar) e "
    "compara com o trabalho. É a conferência do total real do sistema; "
    "também somente leitura.\n"
    "• Validar antes de continuar: se marcado, os dias OK são validados antes "
    "de continuar e a rodada para se faltar arquivo. Desmarque para continuar "
    "sem validar (ou confirme no aviso de bloqueio).\n"
    "• Criar Novo Trabalho: cria SEMPRE um JSON novo para o período "
    "informado (instância + empresa escolhidas). Para retomar um trabalho "
    "que já existe, escolha-o na lista e use Continuar Trabalho.\n"
    "• Testar automação: marca e desmarca um dia no ERP, mas NÃO salva XML "
    "nem altera o trabalho. Use para ver se a rotina funciona nesta máquina.\n"
    "• Diagnóstico: gera um ZIP com logs, estado, trabalho e trecho do log do "
    "ERP para enviar ao suporte quando aparecer um erro desconhecido.\n"
    "• Atualizações: o repositório é fixo no programa. O painel consulta a "
    "última release e, com sua confirmação, baixa o BaixadorXML.exe novo e "
    "troca o executável. Config, trabalhos, manifestos e XMLs não são "
    "alterados.\n\n"
    "Falhas e retentativas:\n"
    "• Quando um dia não bate a conferência (ou o ERP cai), ele fica FALHA e "
    "o staging é mantido.\n"
    "• Queda de conexão do ERP: o programa espera a rede voltar "
    "(`espera_reconexao`, padrão 90 s) e refaz o dia/bloco sozinho, até "
    "`tentativas_reconexao` vezes. Só encerra a rodada se o ERP não voltar.\n"
    "• Um \"0 registros\" só é aceito como SEM REGISTROS depois que o ERP "
    "responde normal em um dia de controle que já se sabe ter registros. "
    "Isso impede que uma queda de conexão marque dias inteiros como vazios.\n"
    "• Na mesma rodada, o programa faz automaticamente "
    "`retentativas_falhas` voltas extras só nos dias que falharam "
    "(config.json, padrão 1; 0 desliga).\n"
    "• Depois, use 'Retentar falhas' no painel (ou `--falhas` no console) para "
    "tentar de novo quantas vezes quiser.\n\n"
    "Se a rotina não funcionar:\n"
    "• veja o log e o erro do teste;\n"
    "• confira Instância, ERP aberto/logado e Execute como administrador;\n"
    "• ajuste situação/índice, espera e timeouts no config.json (Avançado);\n"
    "• os IDs dos controles do ERP (dateEditInicial, btnPesquisar etc.) não "
    "são parâmetros: se o ERP mudar a tela, o código precisa ser ajustado.\n\n"
    "A planilha foi desativada; o trabalho JSON é a fonte de verdade.\n\n"
    "Durante a execução:\n"
    "• deixe o ERP aberto e logado;\n"
    "• não use o mouse/teclado;\n"
    "• o painel fica em foco enquanto o ERP salva; o ERP volta quando precisa clicar;\n"
    "• se um dia falhar, o staging fica e a próxima rodada retoma;\n"
    "• Parar encerra o processo, mas o save no ERP pode continuar."
)


def cores_do_tema(widget) -> dict:
    """Cores do tema ativo (ttkbootstrap) com fallback para o tema claro.

    Usado pelo calendario e pelo campo de data para nao destoar do resto da
    janela: fundo, texto, borda, cor fraca e a cor de destaque (a mesma dos
    botoes primarios do painel).
    """
    padrao = {
        "fundo": "#ffffff",
        "texto": "#212529",
        "fraco": "#95a5a6",
        "borda": "#d6d6d6",
        "destaque": "#2c3e50",
        "hover": "#efefef",
        "active": "#efefef",
        "light": "#ECF0F1",
        "hoje": "#3498db",
        "erro": "#e74c3c",
    }
    try:
        estilo = widget.winfo_toplevel().style
        cores = estilo.colors
        padrao.update(
            fundo=str(cores.bg),
            texto=str(cores.fg),
            fraco=str(cores.secondary),
            borda=str(cores.border),
            destaque=str(cores.primary),
            hover=str(cores.active),
            active=str(cores.active),
            light=str(cores.light),
            hoje=str(cores.info),
            erro=str(cores.danger),
        )
    except Exception:
        pass
    return padrao


class CalendarioPopup:
    """Calendario flutuante (modal) com dois modos:

    - **Dias**: grade do mes, com o dia escolhido em destaque;
    - **Meses**: os 12 meses do ano, para pular de ano/mes rapido.

    O titulo (ex.: "Março 2021") e clicavel e alterna entre os modos; as setas
    do topo andam um mes, e as setas duplas andam um ano. As cores vem do tema
    ativo do painel (`cores_do_tema`), para combinar com o resto da janela.
    """

    DIAS = ("dom", "seg", "ter", "qua", "qui", "sex", "sáb")

    def __init__(
        self,
        mestre,
        inicial: date,
        *,
        ao_escolher=None,
        cores: Optional[dict] = None,
    ):
        self.ao_escolher = ao_escolher
        self.cores = cores or cores_do_tema(mestre)
        self.fundo = self.cores["fundo"]
        self.texto = self.cores["texto"]
        self.fraco = self.cores["fraco"]
        self.destaque = self.cores["destaque"]
        self.hover = self.cores["hover"]
        self.cor_hoje = self.cores["hoje"]
        self.escolhido: Optional[date] = None
        self.ano = inicial.year
        self.mes = inicial.month
        self.selecionado = inicial
        self.hoje = date.today()
        self.modo = "dias"          # "dias" | "meses"
        self._botoes: dict[date, tk.Label] = {}

        self.janela = tk.Toplevel(mestre)
        self.janela.wm_overrideredirect(True)
        try:
            self.janela.attributes("-topmost", True)
        except Exception:
            pass
        self.janela.configure(
            bg=self.fundo, highlightthickness=1,
            highlightbackground=self.cores["borda"],
        )
        self.janela.bind("<Escape>", lambda _e: self.fechar())
        # Fecha ao clicar fora. Com grab_set, o clique fora do popup chega
        # neste toplevel; o teste de coordenadas separa dentro de fora (o
        # bind no toplevel tambem recebe os cliques dos filhos, via bindtags).
        self.janela.bind("<ButtonPress-1>", self._clique)
        self.janela.bind("<ButtonPress-3>", self._clique)
        # Alt+Tab para outro programa tambem fecha o calendario. O teste
        # evita fechar quando o foco so passou para um filho do popup.
        self.janela.bind("<FocusOut>", self._perdeu_foco)

        self.corpo = tk.Frame(self.janela, bg=self.fundo, padx=14, pady=12)
        self.corpo.pack(fill="both", expand=True)

        self._montar_topo()
        self.grade = tk.Frame(self.corpo, bg=self.fundo)
        self.grade.pack(fill="both", expand=True)
        self._desenhar()
        self._posicionar(mestre)
        try:
            self.janela.grab_set()
        except Exception:
            pass
        self.janela.focus_force()

    def _clique(self, evento=None) -> None:
        """Clique com o botao esquerdo/direito: fecha se foi fora do popup.

        Quando o popup ainda nao esta mapeado (clique que o abriu) ou o clique
        veio sem coordenadas de tela, mantem aberto; senao compara as
        coordenadas com a area da janela.
        """
        if evento is None:
            return
        try:
            if not self.janela.winfo_exists() or not self.janela.winfo_ismapped():
                return
            x_root = float(getattr(evento, "x_root", 0) or 0)
            y_root = float(getattr(evento, "y_root", 0) or 0)
            if x_root <= 0 and y_root <= 0:
                return
            x0 = self.janela.winfo_rootx()
            y0 = self.janela.winfo_rooty()
            x1 = x0 + self.janela.winfo_width()
            y1 = y0 + self.janela.winfo_height()
            dentro = x0 <= x_root < x1 and y0 <= y_root < y1
        except Exception:
            return
        if not dentro:
            self.fechar()

    def _perdeu_foco(self, _evento=None) -> None:
        """Fecha quando o foco vai para outra janela (ex.: Alt+Tab)."""
        try:
            foco = self.janela.focus_displayof() or ""
        except Exception:
            foco = ""
        if foco.startswith(str(self.janela)):
            return
        self.fechar()

    # ---- construcao ------------------------------------------------------
    def _botao_seta(self, pai, glifo: str, comando) -> tk.Label:
        alvo = tk.Label(
            pai, text=glifo, bg=self.fundo, fg=self.destaque,
            font=("Segoe UI", 11, "bold"), cursor="hand2", padx=4,
        )
        alvo.pack(side="right", padx=(4, 0))
        alvo.bind("<Button-1>", lambda _e: comando())
        alvo.bind(
            "<Enter>",
            lambda _e: alvo.configure(fg=self.texto, bg=self.hover),
        )
        alvo.bind(
            "<Leave>",
            lambda _e: alvo.configure(fg=self.destaque, bg=self.fundo),
        )
        return alvo

    def _montar_topo(self) -> None:
        self.topo = tk.Frame(self.corpo, bg=self.fundo)
        self.topo.pack(fill="x", pady=(0, 8))

        # Titulo clicavel: alterna dias <-> meses do ano.
        self.lbl_mes = tk.Label(
            self.topo, text="", bg=self.fundo, fg=self.texto,
            font=("Segoe UI", 12, "bold"), anchor="w", cursor="hand2",
            padx=2,
        )
        self.lbl_mes.pack(side="left")
        self.lbl_mes.bind("<Button-1>", lambda _e: self.alternar_modo())
        self.lbl_mes.bind(
            "<Enter>", lambda _e: self.lbl_mes.configure(fg=self.destaque)
        )
        self.lbl_mes.bind(
            "<Leave>", lambda _e: self.lbl_mes.configure(fg=self.texto)
        )
        self._tip_titulo = Tooltip(
            self.lbl_mes,
            "Clique no título para ver os meses do ano (pula de ano rápido). "
            "Setas simples: um mês. Setas duplas: um ano.",
        )

        # Setas a direita: « ano anterior | < mes anterior | > mes seguinte |
        # » ano seguinte. Empacotadas da direita para a esquerda.
        self._botao_seta(self.topo, "»", lambda: self._mudar_ano(1))
        self._botao_seta(self.topo, ">", lambda: self._mudar_mes(1))
        self._botao_seta(self.topo, "<", lambda: self._mudar_mes(-1))
        self._botao_seta(self.topo, "«", lambda: self._mudar_ano(-1))

        self.semana = tk.Frame(self.corpo, bg=self.fundo)
        self.semana.pack(fill="x")
        for i, nome in enumerate(self.DIAS):
            tk.Label(
                self.semana, text=nome.upper(), bg=self.fundo, fg=self.fraco,
                font=("Segoe UI", 8), width=4,
            ).grid(row=0, column=i, pady=(0, 4))

    def alternar_modo(self, modo: Optional[str] = None) -> None:
        """Troca entre a grade de dias e a lista de meses do ano."""
        if modo is None:
            modo = "meses" if self.modo == "dias" else "dias"
        self.modo = modo
        self._desenhar()

    def _mudar_mes(self, passo: int) -> None:
        total = (self.ano * 12 + self.mes - 1) + passo
        self.ano, self.mes = divmod(total, 12)
        self.mes += 1
        self._desenhar()

    def _mudar_ano(self, passo: int) -> None:
        self.ano += passo
        self._desenhar()

    def _escolher_mes(self, mes: int) -> None:
        self.mes = mes
        self.modo = "dias"
        self._desenhar()

    def _desenhar(self) -> None:
        self._desenhar_titulo()
        for filho in self.grade.winfo_children():
            filho.destroy()
        self._botoes.clear()
        if self.modo == "meses":
            self.semana.pack_forget()
            self._desenhar_meses()
        else:
            if not self.semana.winfo_ismapped():
                self.semana.pack(fill="x", before=self.grade)
            self._desenhar_dias()
        self._redimensionar()

    def _desenhar_titulo(self) -> None:
        if self.modo == "meses":
            texto = f"{self.ano}"
        else:
            texto = f"{MESES_PAINEL[self.mes]} {self.ano}"
        self.lbl_mes.configure(text=texto)

    def _redimensionar(self) -> None:
        """Ajusta a janela ao conteudo ao trocar entre dias e meses."""
        try:
            self.janela.update_idletasks()
            larg = max(self.janela.winfo_reqwidth(), 300)
            alt = self.janela.winfo_reqheight()
            x = getattr(self, "_x", None) or self.janela.winfo_rootx()
            y = getattr(self, "_y", None) or self.janela.winfo_rooty()
            tela_w = self.janela.winfo_screenwidth()
            tela_h = self.janela.winfo_screenheight()
            x = max(0, min(x, tela_w - larg - 8))
            if y + alt > tela_h - 8:
                y = max(0, tela_h - alt - 8)
            self.janela.geometry(f"{larg}x{alt}+{x}+{y}")
            self._x, self._y = x, y
        except Exception:
            pass

    def _desenhar_meses(self) -> None:
        """12 meses do ano, 3 por linha; o mes atual fica em destaque."""
        # 4 linhas x 3 colunas ocupando o mesmo espaco da grade de dias.
        for linha in range(4):
            self.grade.rowconfigure(linha, weight=1, uniform="mes")
        for coluna in range(3):
            self.grade.columnconfigure(coluna, weight=1, uniform="mes")
        for indice in range(12):
            mes = indice + 1
            nome = ("Janeiro", "Fevereiro", "Março", "Abril", "Maio", "Junho",
                    "Julho", "Agosto", "Setembro", "Outubro", "Novembro",
                    "Dezembro")[indice]
            atual = mes == self.mes
            selecionado = atual and self.selecionado.year == self.ano
            if selecionado:
                bg, fg = self.destaque, "#ffffff"
            elif atual:
                bg, fg = self.fundo, self.destaque
            else:
                bg, fg = self.fundo, self.texto
            lbl = tk.Label(
                self.grade, text=nome, bg=bg, fg=fg,
                font=("Segoe UI", 10,
                      "bold" if (selecionado or atual) else "normal"),
                cursor="hand2", padx=6, pady=8,
            )
            lbl.grid(
                row=indice // 3, column=indice % 3, padx=3, pady=3,
                sticky="nsew",
            )
            if not selecionado:
                lbl.bind(
                    "<Enter>",
                    lambda _e, w=lbl, f=fg, b=bg: w.configure(
                        bg=self.hover, fg=f if f != b else self.texto
                    ),
                )
                lbl.bind(
                    "<Leave>",
                    lambda _e, w=lbl, b=bg, f=fg: w.configure(bg=b, fg=f),
                )
            lbl.bind("<Button-1>", lambda _e, m=mes: self._escolher_mes(m))

    def _desenhar_dias(self) -> None:
        cal = calendar.Calendar(firstweekday=6)  # domingo primeiro
        for linha, semana in enumerate(cal.monthdatescalendar(self.ano, self.mes)):
            for coluna, dia in enumerate(semana):
                do_mes = dia.month == self.mes
                escolhido = dia == self.selecionado
                eh_hoje = dia == self.hoje and do_mes
                if escolhido:
                    bg, fg = self.destaque, "#ffffff"
                elif eh_hoje:
                    bg, fg = self.fundo, self.cor_hoje
                elif do_mes:
                    bg, fg = self.fundo, self.texto
                else:
                    bg, fg = self.fundo, self.cores["borda"]
                lbl = tk.Label(
                    self.grade, text=str(dia.day), bg=bg, fg=fg, width=4,
                    font=("Segoe UI", 10,
                          "bold" if (escolhido or eh_hoje) else "normal"),
                    cursor="hand2", padx=2, pady=4,
                )
                lbl.grid(row=linha, column=coluna, padx=1, pady=1)
                if not escolhido:
                    lbl.bind(
                        "<Enter>",
                        lambda _e, w=lbl, f=fg, b=bg: w.configure(
                            bg=self.hover, fg=f if f != b else self.texto
                        ),
                    )
                    lbl.bind(
                        "<Leave>",
                        lambda _e, w=lbl, b=bg, f=fg: w.configure(bg=b, fg=f),
                    )
                lbl.bind("<Button-1>", lambda _e, d=dia: self._escolher(d))
                self._botoes[dia] = lbl

        # Rodape: hoje + atalhos de teclado.
        if not hasattr(self, "rodape"):
            self.rodape = tk.Frame(self.corpo, bg=self.fundo)
            self.rodape.pack(fill="x", pady=(8, 0))
            self.b_hoje = tk.Label(
                self.rodape, text="Hoje", bg=self.fundo, fg=self.destaque,
                font=("Segoe UI", 9, "bold"), cursor="hand2",
            )
            self.b_hoje.pack(side="left")
            self.b_hoje.bind("<Button-1>", lambda _e: self._escolher(self.hoje))
            self.b_hoje.bind(
                "<Enter>", lambda _e: self.b_hoje.configure(fg=self.texto)
            )
            self.b_hoje.bind(
                "<Leave>", lambda _e: self.b_hoje.configure(fg=self.destaque)
            )
            tk.Label(
                self.rodape, text="Esc cancela", bg=self.fundo, fg=self.fraco,
                font=("Segoe UI", 8),
            ).pack(side="right")

    def _posicionar(self, mestre) -> None:
        try:
            self.janela.update_idletasks()
            larg = max(self.janela.winfo_reqwidth(), 300)
            alt = self.janela.winfo_reqheight()
            x = mestre.winfo_rootx()
            y = mestre.winfo_rooty() + mestre.winfo_height() + 4
            tela_w = self.janela.winfo_screenwidth()
            tela_h = self.janela.winfo_screenheight()
            x = max(0, min(x, tela_w - larg - 8))
            if y + alt > tela_h - 8:
                y = max(0, mestre.winfo_rooty() - alt - 4)
            self.janela.geometry(f"{larg}x{alt}+{x}+{y}")
            # Guarda a posicao para o _redimensionar nao pular de lugar.
            self._x, self._y = x, y
        except Exception:
            pass

    # ---- selecao ---------------------------------------------------------
    def _escolher(self, dia: date) -> None:
        self.escolhido = dia
        if self.ao_escolher is not None:
            try:
                self.ao_escolher(dia)
            except Exception:
                pass
        self.fechar()

    def fechar(self) -> None:
        try:
            self.janela.grab_release()
        except Exception:
            pass
        try:
            self.janela.destroy()
        except Exception:
            pass


class CampoData(tb.Frame if tb is not None else tk.Frame):
    """Campo de data: digita em qualquer formato e/ou escolhe no calendario.

    Aceita 01/01/2021, 01-01-2021, 01012021, 01.01.2021, 2021-01-01 e
    "hoje"/"ontem". Ao confirmar (Enter, Tab ou sair do campo) o texto e
    normalizado para dd/mm/aaaa; se nao der para entender, fica marcado em
    vermelho e nao sobrescreve o valor antigo.
    """

    COR_ERRO = "#e74c3c"
    def __init__(self, mestre, textvariable: tk.StringVar, *, width: int = 11,
                 ao_mudar=None):
        if tb is not None:
            super().__init__(mestre, padding=0)
        else:
            super().__init__(mestre)
        self.var = textvariable
        self.ao_mudar = ao_mudar
        self._valido = True
        self._estado = "normal"
        self.cores = cores_do_tema(mestre)
        self._imagem = self._icone()

        self.entry = tb.Entry(self, textvariable=self.var, width=width) if tb \
            else tk.Entry(self, textvariable=self.var, width=width)
        self.entry.pack(side="left", fill="both", expand=True)
        self.botao = tk.Label(
            self, text="" if self._imagem else "▦",
            image=self._imagem or "",
            bg=self.cores["light"], fg=self.cores["destaque"],
            font=("Segoe UI Symbol", 9), padx=6, cursor="hand2",
        )
        self.botao.pack(side="left", fill="y")
        self.botao.bind("<Button-1>", lambda _e: self.abrir_calendario())
        self.botao.bind(
            "<Enter>",
            lambda _e: self.botao.configure(bg=self.cores["hover"]),
        )
        self.botao.bind(
            "<Leave>",
            lambda _e: self.botao.configure(bg=self.cores["light"]),
        )

        self.entry.bind("<Return>", self._confirmar_evento)
        self.entry.bind("<FocusOut>", self._confirmar_evento)
        self.entry.bind("<Down>", lambda _e: self.abrir_calendario())
        self.var.trace_add("write", self._digitando)

    # ---- estado visual ---------------------------------------------------
    def _pintar(self, erro: bool) -> None:
        self._valido = not erro
        try:
            if tb is not None:
                self.entry.configure(bootstyle="danger" if erro else "default")
            else:
                self.entry.configure(
                    highlightthickness=1 if erro else 0,
                    highlightbackground=self.cores["erro"],
                    highlightcolor=self.cores["erro"],
                )
        except Exception:
            pass

    def _digitando(self, *_args) -> None:
        # Digitou de novo: tira a marca de erro ate confirmar.
        if not self._valido:
            self._pintar(False)

    # ---- leitura ---------------------------------------------------------
    def _icone(self):
        """Icone de calendario do ttkbootstrap (None = usa o glifo)."""
        try:
            if tb is None:
                return None
            return tb.Icon("calendar3", size=14, color="primary")
        except Exception:
            return None

    def valor(self) -> Optional[date]:
        return bx.normalizar_data(self.var.get())

    def esta_valido(self) -> bool:
        return self.valor() is not None

    def definir(self, dia: Optional[date]) -> None:
        self.var.set(bx.fmt_date(dia) if dia else "")
        self._pintar(False)
        if self.ao_mudar is not None:
            self.ao_mudar()

    # ---- eventos ---------------------------------------------------------
    def _confirmar_evento(self, _evento=None) -> None:
        self.confirmar()

    def confirmar(self) -> bool:
        """Normaliza o texto para dd/mm/aaaa. False quando nao e data."""
        texto = self.var.get().strip()
        if not texto:
            self._pintar(False)
            return True
        dia = bx.normalizar_data(texto)
        if dia is None:
            self._pintar(True)
            return False
        self.var.set(bx.fmt_date(dia))
        self._pintar(False)
        if self.ao_mudar is not None:
            self.ao_mudar()
        return True

    def abrir_calendario(self) -> None:
        if self._estado == "disabled":
            return
        inicial = self.valor() or date.today()
        CalendarioPopup(
            self.entry, inicial, ao_escolher=self._escolhido,
            cores=cores_do_tema(self),
        )

    # ---- state (o painel trava/libera campos durante a execucao) ---------
    def cget(self, chave):  # noqa: D102 - mesma interface de um tk.Widget
        if str(chave).lower() == "state":
            return self._estado
        return super().cget(chave)

    def configure(self, **kwargs):
        estado = None
        for chave in list(kwargs):
            if chave.lower() == "state":
                estado = kwargs.pop(chave)
        resultado = super().configure(**kwargs) if kwargs else None
        if estado is not None:
            self._estado = str(estado)
            try:
                self.entry.configure(state=estado)
            except Exception:
                pass
            travado = str(estado) == "disabled"
            try:
                self.botao.configure(
                    cursor="arrow" if travado else "hand2",
                    bg=self.cores["active"] if travado else self.cores["light"],
                    fg=self.cores["fraco"] if travado else self.cores["destaque"],
                )
            except Exception:
                pass
        return resultado

    config = configure

    def _escolhido(self, dia: date) -> None:
        self.definir(dia)


class AreaRolavel(tb.Frame if tb is not None else tk.Frame):
    """Conteudo de aba com rolagem vertical e barra que aparece so quando
    precisa.

    Serve para telas pequenas: em vez de o conteudo da aba empurrar o log
    para fora da janela, a aba rola dentro do proprio espaco. A roda do mouse
    rola quando o ponteiro esta sobre a aba.
    """

    def __init__(self, mestre, padding: int = 10):
        super().__init__(mestre)
        self.columnconfigure(0, weight=1)
        self.rowconfigure(0, weight=1)

        self.canvas = tk.Canvas(self, highlightthickness=0, borderwidth=0)
        if tb is not None:
            try:
                self.canvas.configure(bg=self._cor_fundo())
            except Exception:
                pass
        self.canvas.grid(row=0, column=0, sticky="nsew")

        self.barra = tb.Scrollbar(
            self, orient="vertical", command=self.canvas.yview,
            bootstyle="secondary-round",
        ) if tb is not None else tk.Scrollbar(
            self, orient="vertical", command=self.canvas.yview
        )
        self.canvas.configure(yscrollcommand=self._ao_rolar)

        self.corpo = tb.Frame(self.canvas, padding=padding) if tb is not None \
            else tk.Frame(self.canvas, padx=padding, pady=padding)
        self._janela = self.canvas.create_window(
            (0, 0), window=self.corpo, anchor="nw"
        )
        self.corpo.bind("<Configure>", self._conteudo_mudou)
        self.canvas.bind("<Configure>", self._canvas_mudou)
        self.canvas.bind("<Enter>", self._ligar_roda)
        self.canvas.bind("<Leave>", self._desligar_roda)
        self._barra_visivel = False

    def _cor_fundo(self) -> str:
        try:
            return str(self.winfo_toplevel().style.colors.bg)
        except Exception:
            return "#ffffff"

    def _conteudo_mudou(self, _evento=None) -> None:
        try:
            self.canvas.configure(scrollregion=self.canvas.bbox("all"))
        except Exception:
            pass

    def _canvas_mudou(self, evento) -> None:
        # O conteudo acompanha a largura da aba (sem rolagem horizontal).
        try:
            self.canvas.itemconfigure(self._janela, width=evento.width)
        except Exception:
            pass
        self._ajustar_barra()

    def _ajustar_barra(self) -> None:
        """Mostra a barra so quando o conteudo nao cabe na aba."""
        precisa = False
        try:
            precisa = self.corpo.winfo_reqheight() > self.canvas.winfo_height() + 2
        except Exception:
            precisa = False
        if precisa and not self._barra_visivel:
            self.barra.grid(row=0, column=1, sticky="ns")
            self._barra_visivel = True
        elif not precisa and self._barra_visivel:
            self.barra.grid_remove()
            self._barra_visivel = False

    def _ao_rolar(self, inicio, fim) -> None:
        self.barra.set(inicio, fim)
        self._ajustar_barra()

    def _ligar_roda(self, _evento=None) -> None:
        self.canvas.bind_all("<MouseWheel>", self._roda)

    def _desligar_roda(self, _evento=None) -> None:
        try:
            self.canvas.unbind_all("<MouseWheel>")
        except Exception:
            pass

    def _roda(self, evento) -> None:
        if not self._barra_visivel:
            return
        try:
            self.canvas.yview_scroll(int(-evento.delta / 120), "units")
        except Exception:
            pass


class Tooltip:
    """Dica flutuante simples para explicar cada controle."""

    def __init__(self, widget, texto: str):
        self.widget = widget
        self.texto = texto
        self.tip = None
        self._after = None
        widget.bind("<Enter>", self._agendar, add="+")
        widget.bind("<Leave>", self._esconder, add="+")
        widget.bind("<ButtonPress>", self._esconder, add="+")

    def _agendar(self, _evento=None) -> None:
        self._cancelar()
        self._after = self.widget.after(450, self._mostrar)

    def _cancelar(self) -> None:
        if self._after is not None:
            try:
                self.widget.after_cancel(self._after)
            except Exception:
                pass
            self._after = None

    def _mostrar(self) -> None:
        if self.tip is not None:
            return
        x = self.widget.winfo_rootx() + 10
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        self.tip = tk.Toplevel(self.widget)
        self.tip.wm_overrideredirect(True)
        self.tip.wm_geometry(f"+{x}+{y}")
        try:
            self.tip.attributes("-topmost", True)
        except Exception:
            pass
        # Texto dinamico: se o widget tiver `tip_texto`, usa o valor atual.
        try:
            texto = getattr(self.widget, "tip_texto", None) or self.texto
        except Exception:
            texto = self.texto
        tk.Label(
            self.tip, text=texto, justify="left", background="#fffbe6",
            foreground="#1f2937", relief="solid", borderwidth=1,
            wraplength=380, font=("Segoe UI", 9), padx=6, pady=4,
        ).pack()

    def _esconder(self, _evento=None) -> None:
        self._cancelar()
        if self.tip is not None:
            try:
                self.tip.destroy()
            except Exception:
                pass
            self.tip = None


class Painel:
    def __init__(self, raiz: tk.Tk):
        self.raiz = raiz
        self.cfg = bx.Config.load()
        self.proc: subprocess.Popen | None = None
        self.log_fh = None
        self.log_path: Path | None = None
        self.log_pos = 0
        # Quando o log detalhado esta desligado, a saida completa vai para um
        # temporario (so para a tela) e o arquivo em logs/ recebe apenas
        # avisos/erros. Assim a pasta de logs nao cresce tanto.
        self.log_temp_path: Path | None = None
        self.log_filtrado_path: Path | None = None
        self.trabalhos: list[bx.Trabalho] = []
        self.ultima_linha = ""
        self.status_path: Path | None = None
        self._ultimo_estado = ""
        self._ultimo_foco = 0.0
        self._tooltips: list[Tooltip] = []
        self.ultimo_args: list[str] = []
        self.ultimo_rotulo = ""
        # Controles que ficam desabilitados/ocultos durante a execucao.
        self._controles: list[tuple[tk.Widget, str]] = []
        self._botoes_ocultar: list[tk.Widget] = []
        self._layout: dict[tk.Widget, tuple[str, dict]] = {}
        self._ordem: dict[str, list[tuple[tk.Widget, dict]]] = {}
        self._executando = False
        # Somente apresentacao (progresso/badges do trabalho selecionado).
        self._badges: dict[str, tk.Widget] = {}

        raiz.title(TITULO)
        # A altura pedida pelo conteudo pode passar de 1080p: limita a tela.
        # O log tem rowconfigure(weight=1), entao encolhe junto.
        try:
            tela_w = raiz.winfo_screenwidth()
            tela_h = raiz.winfo_screenheight()
        except tk.TclError:
            tela_w, tela_h = 1366, 768
        # Caber em 1366x768 sem cortar o log.
        larg = min(1180, max(1000, tela_w - 140))
        alt = min(tela_h - 90, 900)
        raiz.geometry(f"{larg}x{max(alt, 620)}")
        raiz.minsize(940, 700)
        raiz.protocol("WM_DELETE_WINDOW", self.fechar)
        self._estilo()

        self.base_var = tk.StringVar(value=self.cfg.base)
        self.pasta_var = tk.StringVar(value=str(self.cfg.pasta_xml))
        # Texto curto do cabecalho ("pasta do download: ...").
        self.pasta_resumo_var = tk.StringVar()
        # True enquanto o operador nao escolheu outra pasta na mao: nesse caso
        # a pasta acompanha o nome da instancia (Documentos\<instancia>).
        self._pasta_auto = self._pasta_parece_automatica(self._base_atual())
        self._instancia_ultima = self._base_atual()
        self.abas_var = tk.IntVar(value=max(1, min(8, int(self.cfg.abas or 5))))
        # lote 0 = todos: nao pode cair no "or 5", senao 0 vira 5 na tela.
        self.lote_var = tk.IntVar(value=max(0, int(self.cfg.limite_periodo or 0)))
        modo_bloco = bx.normalizar_bloco(getattr(self.cfg, "bloco_modo", "dia"))
        self.bloco_var = tk.StringVar(
            value=BLOCO_ROTULO_POR_MODO.get(modo_bloco, BLOCO_OPCOES[0][0])
        )
        self.log_detalhado_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "log_detalhado", False))
        )
        # Mostra sempre dd/mm/aaaa, mesmo que o config tenha 01012021 ou
        # 30-06-2021 (formatos aceitos na entrada sao normalizados na tela).
        self.de_var = tk.StringVar(
            value=bx._fmt_se_possivel(self.cfg.periodo_inicio)
        )
        self.ate_var = tk.StringVar(
            value=bx._fmt_se_possivel(self.cfg.periodo_fim)
        )
        self.teste_var = tk.StringVar(value=datetime.now().strftime("%d/%m/%Y"))
        self.foco_var = tk.BooleanVar(value=True)
        self.data_dica_var = tk.StringVar(value="")
        self.modo_trabalho_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "modo_trabalho", False))
        )
        self.aviso_var = tk.IntVar(
            value=max(1, int(getattr(self.cfg, "modo_trabalho_aviso", 60) or 60) // 60)
        )
        self.validar_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "conferir_antes_continuar", True))
        )
        # Modo insistente: espera e recomeca sozinho enquanto faltar dia.
        self.insistente_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "modo_insistente", False))
        )
        # Aviso flutuante do modo trabalho (toast transparente e movel).
        self.toast_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "aviso_flutuante", True))
        )
        self.trabalho_var = tk.StringVar()
        # Empresa/filial dentro da instancia. Lista vazia = todas.
        self.empresa_novo_var = tk.StringVar()
        self.empresa_novo_dica_var = tk.StringVar(value="todas as empresas")
        self.empresas: list[bx.Empresa] = []
        self._emp_identificando = False
        repo_painel = ""
        if updater is not None:
            try:
                repo_painel = updater.repositorio_oficial()
            except Exception:
                repo_painel = ""
        self.repo_var = tk.StringVar(value=repo_painel)
        self.atu_auto_var = tk.BooleanVar(
            value=bool(getattr(self.cfg, "atualizacao_auto", True))
        )
        self.atu_canal_var = tk.StringVar(
            value=str(getattr(self.cfg, "atualizacao_canal", "estavel") or "estavel")
        )
        self._atu_verificando = False
        self._reconf_verificando = False
        self.rodada_total = 0
        self.rodada_feitos = 0
        self.status_var = tk.StringVar(value="Pronto.")
        # Texto do badge do cabecalho (apresentacao do status_var).
        self.status_curto_var = tk.StringVar(value="Pronto.")
        # Progresso do trabalho selecionado (apresentacao).
        self.progresso_var = tk.DoubleVar(value=0.0)
        self.pct_var = tk.StringVar(value="—")
        self.dica_var = tk.StringVar()

        self._montar()
        self._preparar_layout()
        self._set_executando(False)
        self._atualizar_dica()
        self._dica_data()
        self._atualizar_pasta_resumo()
        # Aplica o estado salvo (icone do modo trabalho + foco do painel).
        self._aplicar_estado_modo(salvar=False)
        self._adotar_pasta_da_instancia()
        self._refresh_trabalhos()
        # Carrega a lista de empresas salva no config (se houver).
        try:
            self.empresas = [
                bx.Empresa.de_dict(d) for d in (self.cfg.empresas or [])
            ]
            self._preencher_combo_empresas()
            # O novo trabalho comeca com a empresa atual (facilita o uso).
            self._preencher_combo_novo()
            if self.cfg.empresa:
                self._selecionar_empresa_novo(self.cfg.empresa)
        except Exception:
            pass
        # O badge acompanha o status_var (mesma fonte de verdade de antes).
        self.status_var.trace_add("write", self._status_badge_atualizado)
        self._status_badge_atualizado()
        if not ctypes.windll.shell32.IsUserAnAdmin():
            self.status_var.set(
                "ATENÇÃO: sem privilégios de administrador. Abra pelo painel.bat."
            )
        # Verificacao de versao em segundo plano (nunca instala sem confirmar).
        try:
            self.raiz.after(2500, self._verificar_atualizacao_silenciosa)
        except Exception:
            pass

    # ---- aparencia ------------------------------------------------------
    def _estilo(self) -> None:
        """Fonte/tema dos estilos nomeados (sem mexer em comportamento)."""
        estilo = getattr(self.raiz, "style", None)
        if estilo is None:
            estilo = ttk.Style(self.raiz)
        try:
            estilo.theme_use(TEMA)
        except Exception:
            try:
                estilo.theme_use("vista")
            except tk.TclError:
                pass
        estilo.configure("Titulo.TLabel", font=("Segoe UI", 16, "bold"))
        estilo.configure("Sub.TLabel", font=("Segoe UI", 9))
        estilo.configure("Dica.TLabel", font=("Segoe UI", 8))
        estilo.configure("Secao.TLabel", font=("Segoe UI", 10, "bold"))
        estilo.configure("Acao.TButton", font=("Segoe UI", 9, "bold"))
        estilo.configure("Parar.TButton", font=("Segoe UI", 9, "bold"))

    def _tip(self, widget, texto: str) -> None:
        self._tooltips.append(Tooltip(widget, texto))

    def _travar(self, widget) -> None:
        """Registra um campo que fica desabilitado durante a execucao."""
        try:
            estado = str(widget.cget("state"))
        except Exception:
            estado = "normal"
        if estado not in ("normal", "readonly"):
            estado = "normal"
        self._controles.append((widget, estado))

    def _ocultar(self, widget) -> None:
        """Registra um botao que sai da tela durante a execucao."""
        self._botoes_ocultar.append(widget)

    # ---- montagem -------------------------------------------------------
    def _montar(self) -> None:
        raiz = self.raiz
        raiz.columnconfigure(0, weight=1)
        # O log e a area util durante a execucao: fica sempre visivel com uma
        # altura minima garantida (ALTURA_MIN_LOG eo texto dentro dele). O
        # espaco que sobra vai para as abas.
        raiz.rowconfigure(1, weight=1)   # abas (absorvem o que sobrar)
        raiz.rowconfigure(2, weight=0, minsize=ALTURA_MIN_LOG)   # log

        self._cabecalho(raiz)
        self._corpo(raiz)
        self._area_log(raiz)

    def _cabecalho(self, raiz) -> None:
        """Cabecalho: titulo, Instancia (sempre visivel) e badge de status."""
        cab = tb.Frame(raiz, padding=(16, 10, 16, 6))
        cab.grid(row=0, column=0, sticky="ew")
        cab.columnconfigure(1, weight=1)

        titulos = tb.Frame(cab)
        titulos.grid(row=0, column=0, sticky="w")
        tb.Label(titulos, text="Baixador XML", style="Titulo.TLabel").grid(
            row=0, column=0, sticky="w"
        )

        # Instancia no topo: fica visivel em qualquer aba (antes so existia em
        # Configuracoes). O nome da pasta do acervo acompanha a instancia.
        inst = tb.Frame(cab)
        inst.grid(row=0, column=1, sticky="w", padx=(24, 12))
        inst.columnconfigure(1, weight=1)
        self.lbl_instancia = tb.Label(
            inst, text="Instância", style="Secao.TLabel",
        )
        self.lbl_instancia.grid(row=0, column=0, sticky="w", padx=(0, 8))
        self.e_inst = tb.Entry(
            inst, textvariable=self.base_var, width=26,
            font=("Segoe UI", 10, "bold"),
        )
        self.e_inst.grid(row=0, column=1, sticky="w")
        self.lbl_pasta_inst = tb.Label(
            cab, textvariable=self.pasta_resumo_var, style="Dica.TLabel",
            bootstyle="secondary", anchor="w", justify="left",
        )
        self.lbl_pasta_inst.grid(row=3, column=0, columnspan=4, sticky="w",
                                 pady=(2, 0))
        self.e_inst.bind("<Return>", self._instancia_editada)
        self.e_inst.bind("<FocusOut>", self._instancia_editada)
        # Durante a execucao a instancia fica visivel, mas travada (o processo
        # em andamento ja recebeu esse valor).
        self._travar(self.e_inst)

        # A empresa NAO fica mais aqui no topo: ela pertence ao trabalho, e o
        # seletor fica junto de "Criar Novo Trabalho" (e no Editar Trabalho).

        self.status_badge = tb.Label(
            cab, textvariable=self.status_curto_var,
            bootstyle="inverse-info", padding=(10, 4), anchor="center",
            font=("Segoe UI", 9, "bold"), width=30,
        )
        self.status_badge.grid(row=0, column=4, sticky="e")

        # Modo trabalho: um botao-icone no topo, ao lado da Ajuda. Clique liga,
        # clique de novo desliga. O estado aparece pela cor do icone (azul =
        # ligado, cinza = desligado); a explicacao fica na dica.
        self.b_modo = tb.Button(
            cab, bootstyle="link", padding=(8, 4), width=3,
            command=self._alternar_modo_trabalho,
        )
        self.b_modo.grid(row=0, column=3, sticky="e", padx=(0, 10))
        self._travar(self.b_modo)

        # Ajuda no cabecalho (texto longo saiu do topo da janela).
        self.b_ajuda = tb.Button(
            cab, text="Ajuda", command=self._ajuda, bootstyle="info-link",
            padding=(10, 2),
        )
        self.b_ajuda.grid(row=0, column=2, sticky="e", padx=(0, 12))
        self._ocultar(self.b_ajuda)

        self._tip(
            self.b_modo,
            "Modo trabalho: o robô só pede o mouse/teclado quando vai preparar "
            "os dias. Antes, aparece um aviso com contagem regressiva e botão "
            "Prorrogar. Enquanto o ERP só está salvando, o computador é seu. "
            "Tempo do aviso e detalhes em Ajuda.",
        )

        self._tip(
            self.e_inst,
            "Instância = nome da empresa/banco que aparece no título do ERP "
            "e que vira o nome do JSON do trabalho. Ao trocar aqui, a pasta "
            "de download acompanha o nome (se você não tiver escolhido outra).",
        )
        self._tip(
            self.lbl_pasta_inst,
            "Pasta onde os XMLs são gravados. Para usar outro disco, mude "
            "em Configurações e Ferramentas → Pasta XML.",
        )
        self._tip(
            self.status_badge,
            "Resumo do último estado do painel. O histórico completo fica no log.",
        )
        self._tip(self.b_ajuda, "Mostra a explicação do programa e de cada botão.")

    def _corpo(self, raiz) -> None:
        """Notebook com as abas Execucao e Configuracoes/Ferramentas.

        Cada aba fica dentro de uma area rolavel: em tela pequena o conteudo
        rola em vez de empurrar o log (que precisa ficar sempre visivel).
        """
        self.nb = tb.Notebook(raiz)
        self.nb.grid(row=1, column=0, sticky="nsew", padx=16, pady=(0, 4))
        self.tab_execucao = tb.Frame(self.nb)
        self.tab_config = tb.Frame(self.nb)
        self.nb.add(self.tab_execucao, text="  Execução  ")
        self.nb.add(self.tab_config, text="  Configurações e Ferramentas  ")

        self._execucao = AreaRolavel(self.tab_execucao)
        self._execucao.pack(fill="both", expand=True)
        self._config = AreaRolavel(self.tab_config)
        self._config.pack(fill="both", expand=True)

        self._montar_aba_execucao(self._execucao.corpo)
        self._montar_aba_ferramentas(self._config.corpo)

    # ---- aba 1: execucao ------------------------------------------------
    def _montar_aba_execucao(self, pai) -> None:
        pai.columnconfigure(0, weight=1)

        # --- Criar novo trabalho (em cima) ---
        # Independente do que esta selecionado: sempre cria um JSON novo.
        novo_lf = tb.Labelframe(pai, text=" Criar Novo Trabalho ", padding=(10, 6))
        novo_lf.grid(row=0, column=0, sticky="ew")
        novo_lf.columnconfigure(3, weight=1)
        tb.Label(novo_lf, text="De").grid(row=0, column=0, sticky="w")
        e_de = CampoData(novo_lf, self.de_var, width=11, ao_mudar=self._dica_data)
        e_de.grid(row=0, column=1, sticky="w", padx=(4, 10))

        tb.Label(novo_lf, text="Até").grid(row=0, column=2, sticky="w")
        e_ate = CampoData(novo_lf, self.ate_var, width=11,
                          ao_mudar=self._dica_data)
        e_ate.grid(row=0, column=3, sticky="w", padx=(4, 10))

        self.btn_periodo = tb.Button(
            novo_lf, text="Criar Novo Trabalho", command=self._periodo,
            bootstyle="primary", width=22,
        )
        self.btn_periodo.grid(row=0, column=4, sticky="e", padx=(8, 0))

        tb.Label(
            novo_lf, textvariable=self.data_dica_var, style="Dica.TLabel",
            bootstyle="info", justify="left",
        ).grid(row=1, column=0, columnspan=5, sticky="w", pady=(4, 0))

        # Empresa DESTE trabalho novo. A lista vem do botao "Identificar
        # empresas" (que fica aqui, ao lado). "Todas as empresas" equivale a
        # nao selecionar nenhuma empresa no ERP.
        emp_linha = tb.Frame(novo_lf)
        emp_linha.grid(row=2, column=0, columnspan=5, sticky="w", pady=(6, 0))
        tb.Label(emp_linha, text="Empresa deste trabalho:").pack(side="left")
        self.combo_emp_novo = tb.Combobox(
            emp_linha, textvariable=self.empresa_novo_var,
            state="readonly", width=30,
        )
        self.combo_emp_novo.pack(side="left", padx=(6, 8))
        self.combo_emp_novo.bind(
            "<<ComboboxSelected>>", lambda _e: self._empresa_novo_escolhida()
        )
        self.b_empresas = tb.Button(
            emp_linha, text="Identificar empresas",
            command=self._identificar_empresas, bootstyle="info-outline",
        )
        self.b_empresas.pack(side="left", padx=(0, 8))
        tb.Label(
            emp_linha, textvariable=self.empresa_novo_dica_var,
            style="Dica.TLabel", bootstyle="secondary",
        ).pack(side="left")
        self._travar(self.combo_emp_novo)
        self._travar(self.b_empresas)
        self._ocultar(self.b_empresas)
        self._tip(
            self.combo_emp_novo,
            "Empresa/filial que ESTE trabalho vai baixar. \"Todas as "
            "empresas\" equivale a não selecionar nenhuma empresa no ERP.",
        )
        self._tip(
            self.b_empresas,
            "Abre o ERP e lê a lista de empresas desta instância. Depois "
            "escolha no combo. O ERP precisa estar aberto e logado.",
        )

        # --- Trabalho selecionado (embaixo) ---
        # "Continuar" so age no trabalho escolhido aqui.
        trab = tb.Labelframe(pai, text=" Trabalho ", padding=(10, 6))
        trab.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        trab.columnconfigure(0, weight=1)

        linha = tb.Frame(trab)
        linha.grid(row=0, column=0, sticky="ew")
        linha.columnconfigure(0, weight=1)
        self.combo = tb.Combobox(linha, textvariable=self.trabalho_var,
                                 state="readonly")
        self.combo.grid(row=0, column=0, sticky="ew")
        self.combo.bind("<<ComboboxSelected>>", lambda _e: self._mostrar_trabalho())

        # Acao principal: continua o trabalho escolhido no combo. Em destaque,
        # ao lado dos icones de manutencao.
        self.btn_continuar = tb.Button(
            linha, text="  Continuar", command=self._continuar,
            bootstyle="success", state="disabled", padding=(12, 5),
        )
        self.btn_continuar.grid(row=0, column=1, sticky="w", padx=(8, 0))

        b_atualizar = self._botao_icone(
            linha, "arrow-clockwise", self._refresh_trabalhos,
            "Atualizar a lista de trabalhos",
        )
        b_atualizar.grid(row=0, column=2, padx=(8, 0))
        b_exportar = self._botao_icone(
            linha, "file-earmark-spreadsheet", self._exportar,
            "Exportar Mensais — gera o CSV do trabalho escolhido",
        )
        b_exportar.grid(row=0, column=3, padx=(6, 0))
        # Retentar: refaz so os dias em FALHA (seta circular + alerta).
        self.btn_retentar = self._botao_icone(
            linha, "arrow-repeat", self._retentar_falhas,
            "Retentar Falhas — refaz SOMENTE os dias em FALHA do trabalho "
            "escolhido (não valida o acervo antes)",
            habilitavel=True,
        )
        self.btn_retentar.grid(row=0, column=4, padx=(6, 0))
        # Reconferir: pesquisa de novo os dias duvidosos (lupa + check).
        self.btn_reconferir = self._botao_icone(
            linha, "search", self._reconferir_dias,
            "Reconferir Dias — refaz no ERP os dias SEM REGISTROS e os dias em "
            "FALHA que têm prova de registros. Mostra a lista com o motivo de "
            "cada dia antes de começar; nada é apagado",
            habilitavel=True,
        )
        self.btn_reconferir.grid(row=0, column=5, padx=(6, 0))
        # Editar: muda a empresa do trabalho ja existente (menu).
        self.btn_editar = self._botao_icone(
            linha, "pencil-square", self._menu_editar,
            "Editar Trabalho — muda a empresa, o período (visualização) e o "
            "nome do trabalho escolhido",
            habilitavel=True,
        )
        self.btn_editar.grid(row=0, column=6, padx=(6, 0))

        self.info = tb.Label(trab, text="", style="Dica.TLabel",
                             bootstyle="secondary", wraplength=820)
        self.info.grid(row=1, column=0, sticky="w", pady=(6, 4))

        # --- Progresso + badges ---
        prog = tb.Frame(trab)
        prog.grid(row=2, column=0, sticky="ew", pady=(2, 6))
        prog.columnconfigure(0, weight=1)
        self.progresso = tb.Progressbar(
            prog, variable=self.progresso_var, maximum=100.0,
            bootstyle="success-striped", length=320,
        )
        self.progresso.grid(row=0, column=0, sticky="ew")
        tb.Label(prog, textvariable=self.pct_var, width=26, anchor="e",
                 bootstyle="secondary").grid(row=0, column=1, padx=(10, 0))

        # Linha da rodada em andamento: aparece so durante a execucao e mostra
        # o dia/aba atual e os arquivos ja gravados, sem esperar o fim.
        self.rodada_var = tk.DoubleVar(value=0.0)
        self.rodada_pct_var = tk.StringVar(value="")
        self.rodada_lf = tb.Frame(trab)
        self.rodada_lf.grid(row=3, column=0, sticky="ew", pady=(0, 4))
        self.rodada_lf.columnconfigure(0, weight=1)
        self.rodada_prog = tb.Progressbar(
            self.rodada_lf, variable=self.rodada_var, maximum=100.0,
            bootstyle="info-striped", length=200,
        )
        self.rodada_prog.grid(row=0, column=0, sticky="ew")
        tb.Label(
            self.rodada_lf, textvariable=self.rodada_pct_var, width=16,
            anchor="e", bootstyle="secondary",
        ).grid(row=0, column=1, padx=(8, 0))
        self.rodada_lbl = tb.Label(
            self.rodada_lf, text="", style="Dica.TLabel",
            bootstyle="secondary", anchor="w", wraplength=820, justify="left",
        )
        self.rodada_lbl.grid(row=1, column=0, columnspan=2, sticky="w",
                             pady=(2, 0))
        self.rodada_lf.grid_remove()

        badges = tb.Frame(trab)
        badges.grid(row=4, column=0, sticky="w", pady=(0, 8))
        definicao = (
            ("total", "Total", "inverse-secondary"),
            ("ok", "OK", "inverse-success"),
            ("pend", "Pendentes", "inverse-info"),
            ("falha", "Falhas", "inverse-danger"),
            ("abort", "Abortados", "inverse-warning"),
            ("sem", "Sem Registros", "inverse-light"),
        )
        for i, (chave, rotulo, estilo) in enumerate(definicao):
            lbl = tb.Label(badges, text=f"{rotulo} 0", bootstyle=estilo,
                           padding=(8, 2), font=("Segoe UI", 8, "bold"))
            lbl.grid(row=0, column=i, padx=(0, 6))
            self._badges[chave] = lbl

        # --- Acoes do trabalho selecionado ---
        # As acoes ficam na linha do seletor (acima). Aqui so as opcoes.
        acoes = tb.Frame(trab)
        acoes.grid(row=5, column=0, sticky="ew")
        acoes.columnconfigure(2, weight=1)
        chk_validar = tb.Checkbutton(
            acoes, text="Validar antes de continuar", variable=self.validar_var,
        )
        chk_validar.grid(row=0, column=0, sticky="w", pady=(8, 0))
        chk_foco = tb.Checkbutton(
            acoes, text="Manter painel em foco", variable=self.foco_var,
        )
        chk_foco.grid(row=0, column=1, sticky="w", padx=(14, 0), pady=(8, 0))
        chk_insistente = tb.Checkbutton(
            acoes, text="Modo insistente (recomeça sozinho)",
            variable=self.insistente_var,
        )
        chk_insistente.grid(row=0, column=2, sticky="w", padx=(14, 0), pady=(8, 0))
        self._tip(
            chk_insistente,
            "Quando uma rodada terminar com dias faltando, espera 5 minutos "
            "e recomeça sozinho — até o trabalho terminar. Para quando o ERP "
            "perde o login. Use Parar/F12 para interromper a espera.",
        )

        # "Parar / Abortar" ja existia como self.parar: so trocou o visual.
        self.btn_parar = tb.Button(
            acoes, text="Parar / Abortar", command=self.parar, state="disabled",
            bootstyle="danger",
        )
        self.btn_parar.grid(row=0, column=3, sticky="e", pady=(8, 0))

        for campo in (e_de, e_ate, self.combo, chk_validar, chk_foco,
                      chk_insistente):
            self._travar(campo)
        for botao in (self.btn_periodo, b_atualizar, b_exportar,
                      self.btn_continuar, self.btn_retentar,
                      self.btn_reconferir):
            self._ocultar(botao)

        self._tip(self.combo, "Trabalho = um JSON por instância + empresa + "
                              "período. Escolha qual continuar.")
        self._tip(
            self.btn_continuar,
            "Processa os próximos dias PENDENTE/FALHA do trabalho escolhido, "
            "respeitando o lote. Antes, confere os dias já OK contra os XMLs; "
            "se faltar arquivo, a rodada para. Fica indisponível enquanto não "
            "houver um trabalho selecionado.",
        )
        self._tip(
            self.btn_periodo,
            "Cria SEMPRE um trabalho novo (um JSON novo) para o período "
            "informado, com a instância e a empresa escolhidas. Não continua "
            "nenhum trabalho existente — para isso, use \"Continuar\".",
        )
        self._tip(
            chk_validar,
            "Ligado: antes de continuar, os dias já OK são validados e a rodada "
            "para se faltar arquivo. Desligado: continua sem validar (equivale "
            "a --sem-conferir).",
        )
        self._tip(
            chk_foco,
            "Traz o painel para a frente enquanto o ERP está salvando. "
            "Desligado no modo trabalho (o computador fica com você).",
        )
        self._tip(
            self.btn_parar,
            "Encerra o processo. O save em andamento no ERP pode continuar; "
            "o staging e o trabalho retomam na próxima rodada.",
        )
        self._tip(e_de, "Data inicial. Digite 01/01/2021, 01-01-2021, "
                        "01012021 ou clique no ▦ para o calendário.")
        self._tip(e_ate, "Data final. Aceita os mesmos formatos da data inicial.")
        self._tip(
            self.btn_periodo,
            "Cria um trabalho novo para o período ou continua o existente. "
            "Para outra instância, mude a Instância no topo da janela.",
        )

    # ---- aba 2: configuracoes e ferramentas -----------------------------
    def _montar_aba_ferramentas(self, pai) -> None:
        pai.columnconfigure(0, weight=1)
        pai.rowconfigure(2, weight=1)

        # --- Configuracao ---
        cfg = tb.Labelframe(pai, text=" Configuração ", padding=(10, 6))
        cfg.grid(row=0, column=0, sticky="ew")
        cfg.columnconfigure(1, weight=1)

        # A Instancia (antiga "Base") fica no cabecalho da janela, sempre
        # visivel. Aqui ficam so as opcoes de execucao e a pasta do acervo.

        abas_lf = tb.Frame(cfg)
        abas_lf.grid(row=0, column=0, sticky="w")
        tb.Label(abas_lf, text="Abas").pack(side="left")
        spin_abas = tb.Spinbox(abas_lf, from_=1, to=8, width=4,
                               textvariable=self.abas_var)
        spin_abas.pack(side="left", padx=(4, 14))

        lote_lf = tb.Frame(cfg)
        lote_lf.grid(row=0, column=1, sticky="w")
        tb.Label(lote_lf, text="Lote").pack(side="left")
        spin_lote = tb.Spinbox(lote_lf, from_=0, to=365, width=5,
                               textvariable=self.lote_var)
        spin_lote.pack(side="left", padx=(4, 4))
        tb.Label(lote_lf, text="0 = todos", style="Dica.TLabel",
                 bootstyle="secondary").pack(side="left")

        bloco_lf = tb.Frame(cfg)
        bloco_lf.grid(row=0, column=2, sticky="w", padx=(14, 0))
        tb.Label(bloco_lf, text="Baixar em").pack(side="left")
        combo_bloco = tb.Combobox(
            bloco_lf, textvariable=self.bloco_var, state="readonly", width=14,
            values=[rotulo for rotulo, _modo in BLOCO_OPCOES],
        )
        combo_bloco.pack(side="left", padx=(4, 0))

        tb.Label(cfg, text="Pasta XML").grid(row=1, column=0, sticky="w",
                                             pady=(8, 0))
        e_pasta = tb.Entry(cfg, textvariable=self.pasta_var)
        e_pasta.grid(row=1, column=1, columnspan=2, sticky="ew",
                     padx=(4, 8), pady=(8, 0))
        b_pasta = tb.Button(cfg, text="Procurar", command=self._procurar_pasta)
        b_pasta.grid(row=1, column=3, sticky="ew", pady=(8, 0))

        b_pasta_inst = tb.Button(
            cfg, text="Usar pasta da instância",
            command=self._pasta_da_instancia_click,
        )
        b_pasta_inst.grid(row=1, column=4, sticky="ew", padx=(8, 0),
                          pady=(8, 0))

        # Tempo do aviso do modo trabalho (o toggle fica no topo da janela).
        aviso_lf = tb.Frame(cfg)
        aviso_lf.grid(row=2, column=0, columnspan=5, sticky="w", pady=(8, 0))
        tb.Label(aviso_lf, text="Modo trabalho — aviso antes de usar o PC:").pack(
            side="left"
        )
        spin_aviso = tb.Spinbox(
            aviso_lf, from_=1, to=30, width=4, textvariable=self.aviso_var,
        )
        spin_aviso.pack(side="left", padx=(6, 4))
        tb.Label(aviso_lf, text="minuto(s)", bootstyle="secondary").pack(
            side="left"
        )
        tb.Label(
            aviso_lf,
            text="  ·  o aviso tem “Prorrogar” para você ganhar mais tempo",
            bootstyle="secondary", style="Dica.TLabel",
        ).pack(side="left")
        self.aviso_var.trace_add(
            "write", lambda *_: self._aplicar_estado_modo(salvar=True)
        )
        self._travar(spin_aviso)
        self._tip(
            spin_aviso, "Quanto tempo o aviso conta antes de o robô começar."
        )

        # Aviso flutuante (toast): transparencia e ligar/desligar.
        linha_toast = tb.Frame(aviso_lf)
        linha_toast.pack(side="left", padx=(14, 0))
        chk_toast = tb.Checkbutton(
            linha_toast, text="Aviso flutuante",
            variable=self.toast_var,
        )
        chk_toast.pack(side="left")
        self._tip(
            chk_toast,
            "Janela pequena, transparente e sempre por cima, mostrando o que "
            "o robô está fazendo. Pode ser arrastada para qualquer canto da "
            "tela; a posição fica salva.",
        )
        self.toast_alfa_var = tk.DoubleVar(
            value=float(
                getattr(self.cfg, "aviso_flutuante_transparencia", 0.85)
            )
        )
        spin_toast = tb.Spinbox(
            linha_toast, from_=0.3, to=1.0, increment=0.05, width=5,
            textvariable=self.toast_alfa_var, format="%.2f",
        )
        spin_toast.pack(side="left", padx=(8, 3))
        tb.Label(
            linha_toast, text="opacidade", bootstyle="secondary",
            style="Dica.TLabel",
        ).pack(side="left")
        self._tip(
            spin_toast,
            "0,30 = bem transparente; 1,00 = opaco. O texto continua legível "
            "nos dois casos.",
        )
        for campo_toast in (chk_toast, spin_toast):
            self._travar(campo_toast)

        acoes_cfg = tb.Frame(cfg)
        acoes_cfg.grid(row=3, column=0, columnspan=5, sticky="ew", pady=(8, 0))
        acoes_cfg.columnconfigure(1, weight=1)
        b_salvar = tb.Button(
            acoes_cfg, text="Salvar Configuração", command=self._salvar_cfg_click,
            bootstyle="primary",
        )
        b_salvar.grid(row=0, column=0, sticky="w")
        chk_log = tb.Checkbutton(
            acoes_cfg, text="Gerar log detalhado",
            variable=self.log_detalhado_var, bootstyle="round-toggle",
        )
        chk_log.grid(row=0, column=1, sticky="w", padx=(18, 0))
        b_avancado = tb.Button(acoes_cfg, text="Avançado (config.json)",
                               command=self._abrir_config)
        b_avancado.grid(row=0, column=2, sticky="e")

        tb.Label(acoes_cfg, textvariable=self.dica_var, style="Dica.TLabel",
                 bootstyle="secondary").grid(row=1, column=0, columnspan=3,
                                             sticky="w", pady=(6, 0))

        for campo in (spin_abas, spin_lote, e_pasta, combo_bloco, chk_log):
            self._travar(campo)
        for botao in (b_pasta, b_pasta_inst, b_salvar, b_avancado):
            self._ocultar(botao)

        self._tip(spin_abas, "Quantas abas do Processamento rodam juntas. "
                             "5 foi o melhor resultado medido (~3,7x uma aba).")
        self._tip(spin_lote, "Dias por rodada. 0 = todos os dias pendentes do trabalho.")
        self._tip(
            combo_bloco,
            "Tamanho do bloco de download. No modo Dia a dia o ERP é "
            "pesquisado e salvo um dia por vez. Em 7/15/Mês o robô pesquisa o "
            "intervalo inteiro, salva tudo numa tacada e separa os XMLs por dia "
            "ao final — bem mais rápido. Se um bloco não fechar, os dias ficam "
            "em FALHA e podem ser refeitos em Dia a dia.",
        )
        self._tip(
            chk_log,
            "Ligado: grava todos os detalhes no arquivo de log. Desligado: o "
            "arquivo recebe só avisos, erros e o resumo da rodada (a janela "
            "continua mostrando o andamento normal).",
        )
        self._tip(e_pasta, "Pasta final do acervo. O staging fica na pasta pai, em _tmp_baixador.")
        self._tip(b_pasta, "Escolher a pasta final dos XMLs.")
        self._tip(
            b_pasta_inst,
            "Volta a pasta para Documentos\\<instância>, que acompanha o nome "
            "da instância digitado no topo da janela.",
        )
        self._tip(b_salvar, "Grava instância, abas, lote e pasta no config.json.")

        self.abas_var.trace_add("write", lambda *_: self._atualizar_dica())
        self.lote_var.trace_add("write", lambda *_: self._atualizar_dica())
        self.bloco_var.trace_add("write", lambda *_: self._atualizar_dica())
        # Pasta editada na mao: deixa de seguir o nome da instancia.
        self.pasta_var.trace_add("write", self._pasta_editada)

        # --- Ferramentas de manutencao ---
        fer = tb.Labelframe(pai, text=" Ferramentas de manutenção ",
                            padding=(10, 6))
        fer.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        for col in (1, 2):
            fer.columnconfigure(col, weight=1)

        teste = tb.Frame(fer)
        teste.grid(row=0, column=0, columnspan=3, sticky="ew")
        tb.Label(teste, text="Testar automação:").pack(side="left")
        e_teste = CampoData(teste, self.teste_var, width=11)
        e_teste.pack(side="left", padx=4)
        self.btn_teste = tb.Button(
            teste, text="Testar automação", command=self._testar,
            bootstyle="info-outline",
        )
        self.btn_teste.pack(side="left")
        tb.Label(
            teste, text="Não salva XML; só marca e desmarca.",
            style="Dica.TLabel", bootstyle="secondary",
        ).pack(side="left", padx=8)

        self.btn_conferir = tb.Button(
            fer, text="Validar trabalho", command=self._conferir,
        )
        self.btn_conferir.grid(row=1, column=0, sticky="ew", pady=(8, 0))
        self.btn_contar_erp = tb.Button(
            fer, text="Conferir no ERP", command=self._conferir_no_erp,
        )
        self.btn_contar_erp.grid(row=1, column=1, sticky="ew",
                                 padx=(8, 0), pady=(8, 0))
        self.btn_contar = tb.Button(
            fer, text="Contar acervo", command=self._contar_acervo,
        )
        self.btn_contar.grid(row=1, column=2, sticky="ew",
                             padx=(8, 0), pady=(8, 0))

        b_diag = tb.Button(fer, text="Diagnóstico", command=self._diagnostico)
        b_diag.grid(row=2, column=0, sticky="ew", pady=(8, 0))
        b_abrir_pasta = tb.Button(fer, text="Abrir pasta XML",
                                  command=self._abrir_pasta)
        b_abrir_pasta.grid(row=2, column=1, sticky="ew",
                           padx=(8, 0), pady=(8, 0))
        b_abrir_logs = tb.Button(fer, text="Abrir logs", command=self._abrir_logs)
        b_abrir_logs.grid(row=2, column=2, sticky="ew",
                          padx=(8, 0), pady=(8, 0))

        # --- Atualizacoes ---
        atu = tb.Labelframe(
            fer, text=" Atualizações (GitHub Releases) ", padding=(10, 6),
        )
        atu.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(10, 0))
        atu.columnconfigure(1, weight=1)

        tb.Label(atu, text="Repositório").grid(row=0, column=0, sticky="w")
        e_repo = tb.Entry(
            atu, textvariable=self.repo_var, state="readonly",
        )
        e_repo.grid(row=0, column=1, sticky="ew", padx=(6, 8))
        self.btn_atualizar = tb.Button(
            atu, text="Verificar atualizações", command=self._verificar_atualizacao,
            bootstyle="primary-outline",
        )
        self.btn_atualizar.grid(row=0, column=2, sticky="e")

        linha_atu = tb.Frame(atu)
        linha_atu.grid(row=1, column=0, columnspan=3, sticky="w", pady=(6, 0))
        chk_auto = tb.Checkbutton(
            linha_atu, text="Verificar sozinho ao abrir",
            variable=self.atu_auto_var, bootstyle="round-toggle",
        )
        chk_auto.pack(side="left")
        tb.Label(linha_atu, text="Canal:", style="Dica.TLabel",
                 bootstyle="secondary").pack(side="left", padx=(14, 4))
        self.combo_canal = tb.Combobox(
            linha_atu, textvariable=self.atu_canal_var, state="readonly",
            width=10, values=["estavel", "pre"],
        )
        self.combo_canal.pack(side="left")
        tb.Label(
            linha_atu,
            text=f"  versão instalada: {VERSAO_APP}",
            style="Dica.TLabel", bootstyle="secondary",
        ).pack(side="left", padx=(12, 0))

        self.atu_status = tb.Label(
            atu, text="", style="Dica.TLabel", bootstyle="secondary",
            wraplength=820, justify="left",
        )
        self.atu_status.grid(row=2, column=0, columnspan=3, sticky="w",
                             pady=(6, 0))

        for botao in (self.btn_teste, self.btn_conferir, self.btn_contar,
                      self.btn_contar_erp, b_diag, b_abrir_pasta, b_abrir_logs,
                      teste):
            self._ocultar(botao)
        self._travar(e_repo)
        self._travar(e_teste)
        self._tip(
            e_repo,
            "Repositório oficial das atualizações, definido no próprio "
            "programa (versao.py). Não é editável aqui para que todas as "
            "instalações apontem para a mesma fonte.",
        )
        self._tip(
            self.btn_atualizar,
            "Consulta a última release no GitHub e, se houver uma versão mais "
            "nova, pergunta se quer baixar e atualizar agora. A troca é só do "
            "BaixadorXML.exe: config, trabalhos, manifestos e XMLs não são "
            "tocados.",
        )
        self._tip(
            chk_auto,
            "Ao abrir o painel, consulta o GitHub (no máximo uma vez por dia) e "
            "avisa se houver versão nova. Nunca instala sem você confirmar.",
        )

        self._tip(
            self.btn_contar,
            "Conta os XMLs que existem de verdade na pasta, pela data de "
            "emissão dentro de cada XML (não pelo manifesto), e compara dia a "
            "dia com os registros do trabalho.",
        )
        self._tip(
            self.btn_contar_erp,
            "Pergunta ao próprio ERP quantos registros existem em cada dia do "
            "período (pesquisa, marca e desmarca — não salva XML) e compara "
            "com o trabalho.",
        )
        self._tip(
            self.btn_conferir,
            "Valida SOMENTE o trabalho escolhido: compara os dias OK com os "
            "XMLs, gera índice/CSV e diz se pode continuar.",
        )
        self._tip(b_abrir_pasta, "Abre a pasta final dos XMLs no Explorer.")
        self._tip(b_abrir_logs, "Abre a pasta de logs (automação e painel).")
        self._tip(b_diag, "Gera um ZIP com logs, estado, trabalho e log do ERP.")
        self._tip(e_teste, "Dia do teste (aceita 01/01/2021, 01-01-2021 ou 01012021).")
        self._tip(
            self.btn_teste,
            "Abre o ERP, pesquisa e marca o dia, mas NÃO salva XML nem altera "
            "o trabalho. Serve para conferir a automação.",
        )
        self._tip(
            fer,
            "Somente leitura: Validar trabalho, Conferir no ERP e Contar "
            "acervo não alteram o trabalho nem o acervo.",
        )

    # ---- log ------------------------------------------------------------
    def _area_log(self, raiz) -> None:
        quadro = tb.Labelframe(raiz, text=" Log ", padding=(8, 4))
        quadro.grid(row=2, column=0, sticky="nsew", padx=16, pady=(0, 10))
        quadro.rowconfigure(1, weight=1)
        quadro.columnconfigure(0, weight=1)

        barra = tb.Frame(quadro)
        barra.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        barra.columnconfigure(0, weight=1)
        tb.Label(barra, text="Saída da execução", style="Dica.TLabel",
                 bootstyle="secondary").grid(row=0, column=0, sticky="w")
        b_limpar = tb.Button(
            barra, text="Limpar log", command=self._limpar_log,
            bootstyle="secondary-link",
        )
        b_limpar.grid(row=0, column=1, sticky="e")

        fundo = "#0f172a" if not TEMA_ESCURO else "#0b1220"
        self.log = tk.Text(
            quadro, height=8, width=40, wrap="none", state="disabled",
            bg=fundo, fg="#e5e7eb", insertbackground="#e5e7eb",
            selectbackground="#334155", font=("Consolas", 9),
            relief="flat", padx=8, pady=6, borderwidth=0,
        )
        self.log.grid(row=1, column=0, sticky="nsew")
        sb = tb.Scrollbar(quadro, orient="vertical", command=self.log.yview,
                          bootstyle="secondary-round")
        sb.grid(row=1, column=1, sticky="ns")
        self.log.configure(yscrollcommand=sb.set)
        # Cores por nivel (mesmos marcadores do log de automacao).
        self.log.tag_configure("info", foreground="#e5e7eb")
        self.log.tag_configure("sucesso", foreground="#4ade80")
        self.log.tag_configure("aviso", foreground="#fbbf24")
        self.log.tag_configure("erro", foreground="#f87171")
        self._tip(b_limpar, "Limpa apenas o log desta janela; os arquivos de log continuam.")

    # ---- apresentacao do status/progresso -------------------------------
    def _status_badge_atualizado(self, *_args) -> None:
        """Reflete o status_var no badge do cabecalho (somente visual)."""
        badge = getattr(self, "status_badge", None)
        if badge is None:
            return
        texto = " ".join((self.status_var.get() or "Pronto.").split())
        limite = 44
        curto = texto if len(texto) <= limite else texto[:limite - 1].rstrip() + "…"
        self.status_curto_var.set(curto or "Pronto.")
        nl = bx.norm_text(texto)
        estilo = "inverse-info"
        if any(x in nl for x in ("erro", "falha", "falhou", "travad")):
            estilo = "inverse-danger"
        elif any(x in nl for x in ("atencao", "aviso", "administrador", "bloquead")):
            estilo = "inverse-warning"
        elif any(x in nl for x in ("conclu", "pronto", "salv", " codigo", "ok")):
            estilo = "inverse-success"
        try:
            badge.configure(bootstyle=estilo)
        except Exception:
            pass

    def _atualizar_progresso(self, c: dict, total: int) -> None:
        """Barra e badges a partir do MESMO dicionario de contagem do trabalho."""
        ok = c.get(bx.Trabalho.STATUS_OK, 0)
        pend = c.get(bx.Trabalho.STATUS_PENDENTE, 0)
        falhas = c.get(bx.Trabalho.STATUS_FALHA, 0)
        abortados = c.get(bx.Trabalho.STATUS_ABORTADO, 0)
        sem = c.get(bx.Trabalho.STATUS_SEM, 0)
        ja = c.get(bx.Trabalho.STATUS_JA, 0)
        concluidos = ok + sem + ja
        pct = (concluidos / total * 100.0) if total else 0.0
        pct = max(0.0, min(100.0, pct))
        self.progresso_var.set(pct)
        self.pct_var.set(
            f"{pct:.0f}%  ({concluidos}/{total} dias)" if total else "—"
        )
        valores = (
            ("total", "Total", total),
            ("ok", "OK", ok),
            ("pend", "Pendentes", pend),
            ("falha", "Falhas", falhas),
            ("abort", "Abortados", abortados),
            ("sem", "Sem Registros", sem),
        )
        for chave, rotulo, valor in valores:
            lbl = self._badges.get(chave)
            if lbl is not None:
                try:
                    lbl.configure(text=f"{rotulo} {valor}")
                except Exception:
                    pass

    def _progresso_vazio(self) -> None:
        self.progresso_var.set(0.0)
        self.pct_var.set("—")
        for chave, rotulo in (
            ("total", "Total"), ("ok", "OK"), ("pend", "Pendentes"),
            ("falha", "Falhas"), ("abort", "Abortados"),
            ("sem", "Sem Registros"),
        ):
            lbl = self._badges.get(chave)
            if lbl is not None:
                try:
                    lbl.configure(text=f"{rotulo} 0")
                except Exception:
                    pass

    # ---- configuracao ---------------------------------------------------
    def _atualizar_dica(self) -> None:
        try:
            abas = int(self.abas_var.get())
            lote = int(self.lote_var.get())
        except Exception:
            return
        abas = max(1, min(8, abas))
        lote = max(0, lote)
        taxa = TAXA_ESTIMADA.get(abas, 1.85 + 0.05 * max(0, abas - 5))
        if lote:
            horas = lote * 1800 / max(taxa, 0.1) / 3600
            tempo = f"~{horas:.1f} h para {lote} dia(s)"
        else:
            tempo = "todos os dias pendentes"
        self.dica_var.set(
            f"{abas} aba(s)  ·  {tempo} (estimativa)  ·  "
            f"bloco: {self.bloco_var.get()}"
        )

    def _base_atual(self) -> str:
        """Nome da instancia digitado no topo (ou a do config)."""
        try:
            return self.base_var.get().strip()
        except Exception:
            return ""

    def _pasta_parece_automatica(self, base: str) -> bool:
        """True quando a pasta ainda segue o nome da instancia.

        Considera automatica a pasta padrao da instancia e a pasta fixa antiga
        (Documentos\\REDE NOVO POSTO): nesta ultima o operador nunca escolheu
        outra pasta, entao ela pode acompanhar o novo nome da instancia.
        """
        texto = self.pasta_var.get().strip()
        if not texto:
            return True
        try:
            pasta = bx.expandir_caminho(texto)
            padroes = {bx.pasta_xml_padrao(), bx.pasta_instancia(base)}
            for padrao in padroes:
                if pasta.resolve() == Path(padrao).resolve():
                    return True
        except Exception:
            return False
        return False
    def _atualizar_pasta_resumo(self) -> None:
        """Mostra no cabecalho a pasta que sera usada no download."""
        pasta = self.pasta_var.get().strip() or "?"
        # Caminho dentro do perfil vira "~\\..." para caber no cabecalho.
        try:
            perfil = Path(os.environ.get("USERPROFILE") or Path.home())
            caminho = Path(bx.expandir_caminho(pasta))
            if caminho.is_absolute() and caminho.parent != caminho:
                rel = caminho.relative_to(perfil)
                pasta = "~\\" + str(rel)
        except Exception:
            pass
        segue = "  ·  segue a instância" if self._pasta_auto else ""
        try:
            self.pasta_resumo_var.set(f"pasta do download: {pasta}{segue}")
        except Exception:
            pass

    def _pasta_da_instancia(self) -> None:
        """Passa a usar Documentos\\<instancia> como pasta do acervo."""
        pasta = bx.pasta_instancia(self._base_atual())
        # O trace de pasta_var recalcula _pasta_auto e o resumo do cabecalho.
        self.pasta_var.set(str(pasta))

    def _pasta_da_instancia_click(self) -> None:
        self._pasta_da_instancia()
        self.status_var.set(f"Pasta do acervo: {self.pasta_var.get()}")

    def _pasta_editada(self, *_args) -> None:
        """Pasta mudou: decide se ela ainda acompanha o nome da instancia."""
        self._pasta_auto = self._pasta_parece_automatica(self._base_atual())
        self._atualizar_pasta_resumo()

    def _pasta_tem_arquivos(self, pasta: Path) -> bool:
        """True se a pasta ja tem algum arquivo (nao mexe em acervo existente)."""
        try:
            for _raiz, _dirs, arquivos in os.walk(pasta):
                if arquivos:
                    return True
        except OSError:
            return True
        return False

    def _adotar_pasta_da_instancia(self) -> None:
        """Ao abrir: adota Documentos\\<instancia> se a pasta antiga estiver vazia.

        A pasta fixa antiga (Documentos\\REDE NOVO POSTO) so e trocada quando
        nao tem nenhum arquivo. Com XMLs dentro, ela fica como esta: o acervo
        existente nao e movido nem renomeado (o operador pode usar o botao
        "Usar pasta da instância" quando quiser separar).
        """
        base = self._base_atual()
        if not base or not self._pasta_auto:
            return
        if bx.nome_pasta_instancia(base) == bx.PASTA_XML_NOME:
            return
        try:
            atual = bx.expandir_caminho(self.pasta_var.get().strip())
            mesma_legada = atual.resolve() == Path(bx.pasta_xml_padrao()).resolve()
        except Exception:
            return
        if not mesma_legada:
            return
        if self._pasta_tem_arquivos(atual):
            self.status_var.set(
                f"A instância é {base}, mas o acervo ainda está em {atual.name}. "
                "Use “Usar pasta da instância” em Configurações para separar."
            )
            return
        self._pasta_da_instancia()
        try:
            cfg = bx.Config.load()
            cfg.base = base
            cfg.pasta_xml = bx.expandir_caminho(self.pasta_var.get())
            cfg.save()
        except Exception:
            pass

    def _instancia_editada(self, _evento=None) -> None:
        """Aplica o nome novo da instancia: pasta (se automatica) e avisos.

        A pasta so muda enquanto o operador nao tiver escolhido outra. A troca
        de nome NAO move nem renomeia pasta antiga: o acervo que ja existe fica
        onde esta (o log avisa para o operador conferir).
        """
        base = self._base_atual()
        if base == getattr(self, "_instancia_ultima", None):
            return
        self._instancia_ultima = base
        if not base:
            return
        if self._pasta_auto:
            self._pasta_da_instancia()
        else:
            self._atualizar_pasta_resumo()
        self.status_var.set(f"Instância: {base}")

    # ---- empresa --------------------------------------------------------
    def _empresa_atual(self) -> Optional[bx.Empresa]:
        """Empresa escolhida no seletor de trabalho (None = todas).

        Passou a ser o MESMO combo do "Criar Novo Trabalho": antes havia outro
        no topo da janela, o que era redundante. Quem manda no download e a
        empresa gravada no trabalho (ou, ao criar um novo, o combo do bloco).
        """
        return self._empresa_do_novo()

    def _preencher_combo_empresas(self) -> None:
        """Atualiza a lista de empresas (unico combo, do novo trabalho)."""
        self._preencher_combo_novo()

    def _atualizar_dica_empresa(self) -> None:
        self._atualizar_dica_novo()

    def _empresa_escolhida(self) -> None:
        self._empresa_novo_escolhida()

    # ---- empresa do NOVO trabalho ---------------------------------------
    def _empresa_do_novo(self) -> Optional[bx.Empresa]:
        """Empresa escolhida no bloco "Criar Novo Trabalho" (None = todas)."""
        rotulo = self.empresa_novo_var.get().strip()
        if not rotulo or bx.norm_text(rotulo).startswith("todas"):
            return None
        for emp in self.empresas:
            if emp.rotulo == rotulo:
                return emp
        return bx.Empresa.de_codigo(rotulo.split(" - ")[0])

    def _preencher_combo_novo(self) -> None:
        """Mantem o combo de empresa do novo trabalho com a lista atual."""
        valores = ["Todas as empresas"] + [e.rotulo for e in self.empresas]
        # Preserva uma escolha que nao esteja mais na lista (config antigo).
        atual = self.empresa_novo_var.get().strip()
        if atual and atual not in valores:
            self.empresa_novo_var.set("Todas as empresas")
        try:
            self.combo_emp_novo.configure(values=valores, state="readonly")
        except Exception:
            return
        if not atual:
            self.empresa_novo_var.set("Todas as empresas")
        self._atualizar_dica_novo()

    def _atualizar_dica_novo(self) -> None:
        emp = self._empresa_do_novo()
        try:
            if emp is None:
                self.empresa_novo_dica_var.set("todas as empresas da instância")
            elif emp.cnpj:
                self.empresa_novo_dica_var.set(f"CNPJ {emp.cnpj}")
            else:
                self.empresa_novo_dica_var.set("")
        except Exception:
            pass

    def _empresa_novo_escolhida(self) -> None:
        self._atualizar_dica_novo()

    def _selecionar_empresa_novo(self, codigo: str) -> None:
        """Coloca uma empresa (codigo) no combo do novo trabalho."""
        if not codigo:
            self.empresa_novo_var.set("Todas as empresas")
            self._atualizar_dica_novo()
            return
        for emp in self.empresas:
            if emp.codigo == codigo:
                self.empresa_novo_var.set(emp.rotulo)
                self._atualizar_dica_novo()
                return
        rotulo = bx.Empresa.de_codigo(codigo).rotulo
        valores = list(self.combo_emp_novo.cget("values") or ())
        if rotulo not in valores:
            valores.append(rotulo)
            try:
                self.combo_emp_novo.configure(values=valores)
            except Exception:
                pass
        self.empresa_novo_var.set(rotulo)
        self._atualizar_dica_novo()

    def _identificar_empresas(self) -> None:
        """Le a lista de empresas do ERP (roda em segundo plano).

        A automacao precisa do ERP em primeiro plano, entao avisa antes e
        devolve o resultado para a thread da interface.
        """
        if self._emp_identificando:
            messagebox.showinfo(
                "Empresas", "Já estou lendo a lista de empresas; aguarde."
            )
            return
        if self.proc is not None and self.proc.poll() is None:
            messagebox.showinfo(
                "Empresas", "Há um processamento em andamento. Aguarde terminar."
            )
            return
        if not messagebox.askyesno(
            "Identificar empresas",
            "Vou abrir a tela do Processamento no ERP e ler a lista de "
            "empresas desta instância.\n\n"
            "• o ERP precisa estar aberto e logado;\n"
            "• não use o mouse/teclado durante a leitura (alguns segundos).\n\n"
            "Continuar?",
        ):
            return
        self._emp_identificando = True
        self.status_var.set("Lendo as empresas no ERP...")
        try:
            self.b_empresas.configure(state="disabled")
        except Exception:
            pass
        base = self._base_atual() or self.cfg.base

        def trabalho() -> None:
            achadas: list[dict] = []
            aviso = ""
            try:
                import json as _json
                import subprocess as _sp
                args = ["--listar-empresas", "--base", base]
                env = os.environ.copy()
                env["PYTHONUTF8"] = "1"
                env["PYTHONIOENCODING"] = "utf-8"
                flags = _sp.CREATE_NO_WINDOW if os.name == "nt" else 0
                if getattr(sys, "frozen", False):
                    cmd = [sys.executable, *args]
                else:
                    cmd = [sys.executable, "-u", str(APP_DIR / "baixar_xml.py"), *args]
                r = _sp.run(
                    cmd, cwd=str(APP_DIR), capture_output=True, text=True,
                    encoding="utf-8", errors="replace", timeout=300,
                    creationflags=flags, env=env,
                )
                saida = (r.stdout or "") + (r.stderr or "")
                for linha in saida.splitlines():
                    if linha.startswith("EMPRESAS_JSON:"):
                        dados = _json.loads(linha[len("EMPRESAS_JSON:"):])
                        achadas = dados.get("empresas") or []
                        aviso = str(dados.get("aviso") or "")
                        break
                else:
                    aviso = self._mensagem_falha_lista(saida, r.returncode)
            except Exception as exc:
                aviso = str(exc)
            self.raiz.after(
                0, lambda: self._fim_identificar_empresas(achadas, aviso)
            )

        threading.Thread(target=trabalho, daemon=True).start()

    @staticmethod
    def _mensagem_falha_lista(saida: str, codigo: int) -> str:
        """Traduz a falha do CLI em um recado util para o operador."""
        texto = " ".join((saida or "").split())
        if "Nao encontrei a janela do ERP" in texto or "nao encontrei a janela" in texto.lower():
            return (
                "O ERP não está aberto.\n\nAbra o BackOffice da instância, "
                "faça login e tente de novo."
            )
        if "administrador" in texto.lower() or codigo == 2 and not texto:
            return (
                "Não consegui falar com o ERP.\n\n"
                "Feche o painel e abra pelo painel.bat (precisa de "
                "administrador) e confira se o ERP está aberto e logado."
            )
        if "campo Empresa" in texto or "Nao encontrei o campo Empresa" in texto:
            return (
                "Não encontrei o campo Empresa nesta tela do ERP.\n\n"
                "Abra a tela Processamento de DF-e em Lote e tente de novo."
            )
        return texto[-500:] or f"O ERP não respondeu (código {codigo})."

    def _fim_identificar_empresas(self, achadas, aviso: str) -> None:
        self._emp_identificando = False
        try:
            self.b_empresas.configure(state="normal")
        except Exception:
            pass
        # A automacao levou o ERP para a frente. Devolve o painel ao operador
        # antes de qualquer mensagem, senao o aviso abre atras da janela do ERP.
        self._voltar_ao_painel()
        if aviso:
            self.status_var.set("Não consegui ler as empresas.")
            messagebox.showwarning("Identificar empresas", aviso)
            return
        if not achadas:
            self.status_var.set("Nenhuma empresa encontrada.")
            messagebox.showinfo(
                "Identificar empresas",
                "Não encontrei empresas na lista do ERP.\n\n"
                "A tela do Processamento precisa estar aberta e logada.",
            )
            return
        self.empresas = [bx.Empresa.de_dict(d) for d in achadas]
        self._preencher_combo_empresas()
        self._preencher_combo_novo()
        self.status_var.set(f"{len(self.empresas)} empresa(s) encontrada(s).")
        self._salvar_empresas()

    def _voltar_ao_painel(self) -> None:
        """Traz o painel de volta ao primeiro plano e para a frente.

        Usado depois de qualquer automacao no ERP (identificar empresas,
        conferencias): sem isso o operador fica olhando para a janela do ERP e
        as mensagens do painel aparecem atras dela.
        """
        try:
            self.raiz.deiconify()
        except Exception:
            pass
        try:
            self.raiz.lift()
        except Exception:
            pass
        root = 0
        try:
            u = ctypes.windll.user32
            u.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
            u.GetAncestor.restype = ctypes.c_void_p
            root = int(u.GetAncestor(ctypes.c_void_p(self.raiz.winfo_id()), 2) or 0)
        except Exception:
            root = 0
        try:
            if root:
                # Mesmo caminho que o robo usa para o ERP (SetForegroundWindow
                # com os ajustes de janela em primeiro plano).
                try:
                    bx.ERP._config_api()
                except Exception:
                    pass
                bx.ERP.trazer_para_frente(root)
        except Exception:
            pass
        try:
            self.raiz.focus_force()
            self.raiz.attributes("-topmost", True)
            # Solta o "sempre na frente" logo depois: senao o painel ficaria
            # cobrindo o ERP durante a automacao.
            self.raiz.after(1200, lambda: self._soltar_topo())
        except Exception:
            pass
        self._ultimo_foco = time.monotonic()

    def _soltar_topo(self) -> None:
        try:
            self.raiz.attributes("-topmost", False)
        except Exception:
            pass

    def _salvar_empresas(self) -> None:
        """Grava a lista e a escolha no config.json (sem tocar no resto)."""
        try:
            cfg = bx.Config.load()
            cfg.empresa = (self._empresa_atual().codigo
                           if self._empresa_atual() is not None else "")
            cfg.empresas = [e.como_dict() for e in self.empresas]
            cfg.save()
            self.cfg = cfg
        except Exception:
            pass

    def _sincronizar_empresa_do_trabalho(self, t) -> None:
        """Ajusta o combo para a empresa gravada no trabalho escolhido.

        Trabalhos antigos nao tem `empresa`: nesse caso o combo vai para
        "Todas as empresas", que e o que eles realmente baixaram.
        """
        if t is None:
            return
        codigo = bx.Empresa.codigo_de_slug(str(t.data.get("empresa") or ""))
        atual = self._empresa_atual()
        if (atual.codigo if atual else "") == codigo:
            return
        self._selecionar_empresa(codigo)

    def _selecionar_empresa(self, codigo: str) -> None:
        """Coloca o codigo no seletor de empresa (combo do novo trabalho)."""
        self._selecionar_empresa_novo(codigo)

    def _dica_data(self) -> None:
        """Mostra no rodape do periodo SO a contagem de dias.

        As datas ja estao nos campos ao lado ("De"/"Até"): repetir aqui era
        redundante. Esta linha serve para o operador ver na hora quantos dias
        o periodo tem (e se ele esta invertido).
        """
        try:
            ini = bx.normalizar_data(self.de_var.get())
            fim = bx.normalizar_data(self.ate_var.get())
        except Exception:
            return
        if ini is None or fim is None:
            self.data_dica_var.set("")
            return
        dias = (fim - ini).days + 1
        if dias <= 0:
            self.data_dica_var.set("período invertido (o fim é antes do início)")
            return
        self.data_dica_var.set(f"{dias} dia(s)")

    def _salvar_cfg(self) -> bool:
        try:
            abas = int(self.abas_var.get())
            lote = int(self.lote_var.get())
        except Exception:
            messagebox.showerror("Configuração", "Abas e lote precisam ser números.")
            return False
        if not 1 <= abas <= 8:
            messagebox.showerror("Configuração", "Use de 1 a 8 abas.")
            return False
        if lote < 0:
            messagebox.showerror(
                "Configuração", "O lote não pode ser negativo (0 = todos)."
            )
            return False
        pasta = self.pasta_var.get().strip()
        if not pasta:
            messagebox.showerror("Configuração", "Informe a pasta dos XMLs.")
            return False
        # Aceita "~", %USERPROFILE% e caminho copiado de outra maquina.
        pasta_path = bx.expandir_caminho(pasta)
        try:
            pasta_path.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            messagebox.showerror(
                "Configuração", f"Não consegui criar a pasta:\n{exc}"
            )
            return False
        self.pasta_var.set(str(pasta_path))

        cfg = bx.Config.load()
        cfg.base = self.base_var.get().strip() or "redenovoposto"
        # Mantem o campo e o cfg coerentes com o que vai para o config.json.
        self.base_var.set(cfg.base)
        cfg.pasta_xml = pasta_path
        cfg.abas = abas
        cfg.limite_periodo = lote
        cfg.limite_pendentes = lote
        cfg.bloco_modo = MODO_POR_ROTULO.get(
            self.bloco_var.get(), bx.normalizar_bloco(self.bloco_var.get())
        )
        cfg.log_detalhado = bool(self.log_detalhado_var.get())
        cfg.conferir_antes_continuar = bool(self.validar_var.get())
        cfg.modo_insistente = bool(self.insistente_var.get())
        cfg.modo_trabalho = bool(self.modo_trabalho_var.get())
        try:
            minutos = max(1, min(30, int(self.aviso_var.get())))
        except Exception:
            minutos = 1
        cfg.modo_trabalho_aviso = minutos * 60
        cfg.aviso_flutuante = bool(self.toast_var.get())
        try:
            cfg.aviso_flutuante_transparencia = max(
                0.3, min(1.0, float(self.toast_alfa_var.get()))
            )
        except Exception:
            cfg.aviso_flutuante_transparencia = 0.85
        # O repositorio de atualizacao e fixo no programa (versao.py), nao vai
        # para o config.json: assim todas as instalacoes usam a mesma fonte.
        cfg.atualizacao_auto = bool(self.atu_auto_var.get())
        cfg.atualizacao_canal = self.atu_canal_var.get().strip() or "estavel"
        # Empresa/filial escolhida (vazio = todas as da instancia).
        emp = self._empresa_atual()
        cfg.empresa = emp.codigo if emp is not None else ""
        cfg.empresas = [e.como_dict() for e in self.empresas]
        try:
            cfg.save()
        except Exception as exc:
            messagebox.showerror(
                "Configuração", f"Não consegui salvar o config.json:\n{exc}"
            )
            return False
        self.cfg = cfg
        self.status_var.set("Configuração salva em config.json.")
        return True

    def _salvar_cfg_click(self) -> None:
        if self._salvar_cfg():
            self._atualizar_dica()

    def _icone_modo(self, ligado: bool):
        """Icone do modo trabalho (boneco na mesa), na cor do estado."""
        try:
            if tb is None:
                return None
            return tb.Icon(
                "person-workspace", size=22,
                color="info" if ligado else "secondary",
            )
        except Exception:
            return None

    def _alternar_modo_trabalho(self, salvar: bool = True) -> None:
        """Liga/desliga o modo trabalho ao clicar no icone do topo."""
        ligado = not bool(self.modo_trabalho_var.get())
        self.modo_trabalho_var.set(ligado)
        self._aplicar_estado_modo(salvar=salvar)

    def _aplicar_estado_modo(self, salvar: bool = True) -> None:
        """Reflete o estado atual do modo trabalho na tela e no config."""
        ligado = bool(self.modo_trabalho_var.get())
        try:
            minutos = max(1, min(30, int(self.aviso_var.get())))
        except Exception:
            minutos = 1
            self.aviso_var.set(1)
        # Icone na cor do estado + dica dizendo o que o proximo clique faz.
        try:
            self.b_modo.configure(image=self._icone_modo(ligado))
        except Exception:
            pass
        estado = "LIGADO" if ligado else "desligado"
        acao = "Clique para desligar" if ligado else "Clique para ligar"
        try:
            self.b_modo.tip_texto = (
                f"Modo trabalho: {estado}. {acao}.\n\n"
                "Ligado: o robô só pede o mouse/teclado quando vai preparar "
                f"os dias. Antes, aparece um aviso de {minutos} minuto(s) com "
                "contagem regressiva e botão Prorrogar. Enquanto o ERP só está "
                "salvando, o computador é seu.\n\n"
                "Desligado: o robô assume o mouse/teclado direto.\n\n"
                "O tempo do aviso fica em Configurações e Ferramentas."
            )
        except Exception:
            pass
        # O status do modo trabalho NAO usa o badge: o proprio icone (azul/cinza)
        # e a dica ja mostram o estado. Mexer no badge apagaria o ultimo estado
        # da execucao e poluiria o cabecalho.
        # No modo trabalho o painel nao fica roubando o foco: o operador esta
        # usando o PC. A caixa "Manter painel em foco" deixa de fazer sentido.
        try:
            if ligado and self.foco_var.get():
                self.foco_var.set(False)
        except Exception:
            pass
        try:
            self._estilo_modo()
        except Exception:
            pass
        # Grava a escolha na hora: a proxima execucao ja comeca como o operador
        # deixou (o _rodar tambem salva antes de disparar).
        if not salvar:
            return
        try:
            cfg = bx.Config.load()
            cfg.modo_trabalho = ligado
            cfg.modo_trabalho_aviso = minutos * 60
            cfg.save()
        except Exception:
            pass

    def _estilo_modo(self) -> None:
        """Mantem o icone do modo trabalho coerente com o estado."""
        ligado = bool(self.modo_trabalho_var.get())
        try:
            self.b_modo.configure(image=self._icone_modo(ligado))
        except Exception:
            pass

    def _procurar_pasta(self) -> None:
        pasta = filedialog.askdirectory(initialdir=self.pasta_var.get() or str(APP_DIR))
        if pasta:
            self.pasta_var.set(pasta)

    def _abrir_config(self) -> None:
        try:
            os.startfile(str(bx.CONFIG_PATH))
        except OSError as exc:
            messagebox.showerror("Config", f"Não consegui abrir o config.json:\n{exc}")

    # ---- trabalhos ------------------------------------------------------
    @staticmethod
    def _nome_trabalho(t) -> str:
        """Nome do trabalho para a tela: sem a extensao .work.

        A extensao e detalhe de arquivo; o operador so precisa identificar o
        trabalho (instancia, empresa e periodo).
        """
        try:
            nome = t.json_path.name
        except Exception:
            return "?"
        if nome.lower().endswith(bx.Trabalho.EXTENSAO):
            return nome[: -len(bx.Trabalho.EXTENSAO)]
        return nome

    def _trabalho_por_nome(self, nome: str):
        for t in self.trabalhos:
            if self._nome_trabalho(t) == nome:
                return t
        return None

    def _refresh_trabalhos(self) -> None:
        try:
            self.trabalhos = bx.Trabalho.listar()
        except Exception as exc:
            self.trabalhos = []
            self.status_var.set(f"Não consegui listar trabalhos: {exc}")
        nomes = [self._nome_trabalho(t) for t in self.trabalhos]
        self.combo["values"] = nomes
        if nomes:
            atual = self.trabalho_var.get()
            if atual not in nomes:
                self.trabalho_var.set(nomes[0])
            self._mostrar_trabalho()
        else:
            self.trabalho_var.set("")
            self.info.configure(text="Nenhum trabalho em trabalhos/.")
            self._progresso_vazio()
        self._habilitar_acoes_trabalho()

    def _botao_icone(self, pai, icone: str, comando, dica: str,
                     habilitavel: bool = False):
        """Botao so com icone (sem texto), com dica ao passar o mouse.

        `habilitavel=True` cria o botao ja desabilitado: sao as acoes que
        dependem de um trabalho selecionado (Retentar/Reconferir).
        """
        imagem = None
        try:
            if tb is not None:
                imagem = tb.Icon(icone, size=15)
        except Exception:
            imagem = None
        botao = tb.Button(
            pai, image=imagem, text="" if imagem else "…",
            bootstyle="secondary-outline", padding=(8, 4),
            command=comando,
            state="disabled" if habilitavel else "normal",
        )
        if dica:
            self._tip(botao, dica)
        return botao

    def _habilitar_acoes_trabalho(self) -> None:
        """So deixa Continuar/Retentar/Reconferir ativos com trabalho escolhido.

        Sem trabalho selecionado nao ha o que continuar: os botoes ficam
        desabilitados (e o tooltip explica), em vez de darem erro ao clicar.
        """
        tem = self._trabalho_atual() is not None and not self._executando
        for botao, estilo_ativo, estilo_inativo in (
            (self.btn_continuar, "success", "success"),
            (self.btn_retentar, "warning-outline", "secondary-outline"),
            (self.btn_reconferir, "info-outline", "secondary-outline"),
            (self.btn_editar, "secondary-outline", "secondary-outline"),
        ):
            try:
                botao.configure(
                    state="normal" if tem else "disabled",
                    bootstyle=estilo_ativo if tem else estilo_inativo,
                )
            except Exception:
                try:
                    botao.configure(state="normal" if tem else "disabled")
                except Exception:
                    pass

    def _trabalho_atual(self):
        return self._trabalho_por_nome(self.trabalho_var.get())

    def _mostrar_trabalho(self) -> None:
        t = self._trabalho_atual()
        if t is None:
            self.info.configure(text="")
            self._progresso_vazio()
            self._habilitar_acoes_trabalho()
            return
        base = str(t.data.get("base") or "?")
        empresa_t = str(t.data.get("empresa_nome") or t.data.get("empresa") or "")
        c = t.contagem()
        total = sum(c.values())
        texto_emp = f"  ·  Empresa: {empresa_t}" if empresa_t else "  ·  todas as empresas"
        self.info.configure(
            text=(
                f"Instância: {base}{texto_emp}  ·  {bx.fmt_date(t.inicio())} a "
                f"{bx.fmt_date(t.fim())}"
            )
        )
        # Barra e badges saem da MESMA contagem usada no texto acima.
        self._atualizar_progresso(c, total)

    # ---- execucao -------------------------------------------------------
    def _preparar_layout(self) -> None:
        """Guarda como cada botao esta posicionado, para esconder e devolver."""
        for w in [self.btn_parar, *self._botoes_ocultar]:
            ger = w.winfo_manager()
            info: dict = {}
            if ger == "pack":
                info = dict(w.pack_info())
            elif ger == "grid":
                info = dict(w.grid_info())
            self._layout[w] = (ger, info)
            if ger == "pack":
                pai = str(info.get("in"))
                if pai not in self._ordem:
                    self._ordem[pai] = [
                        (s, dict(s.pack_info())) for s in info["in"].pack_slaves()
                    ]

    def _esconder_controle(self, widget) -> None:
        ger, _info = self._layout.get(widget, ("", {}))
        try:
            if ger == "grid":
                widget.grid_remove()
            elif ger == "pack":
                widget.pack_forget()
            else:  # ainda nao mapeado: esconde pelo gerenciador atual
                ger = widget.winfo_manager()
                if ger == "grid":
                    widget.grid_remove()
                elif ger == "pack":
                    widget.pack_forget()
        except Exception:
            pass

    def _mostrar_controle(self, widget) -> None:
        ger, info = self._layout.get(widget, ("", {}))
        try:
            if ger == "grid":
                widget.grid(**info)
            elif ger == "pack":
                widget.pack(**info)
        except Exception:
            pass

    def _restaurar_ordem(self) -> None:
        """Devolve os irmaos empacotados a ordem original (esq./dir.)."""
        for _pai, ordem in self._ordem.items():
            try:
                for w, _info in ordem:
                    if w.winfo_manager() == "pack":
                        w.pack_forget()
                for w, info in ordem:
                    if w is self.btn_parar and not self._executando:
                        continue
                    if self._executando and w in self._botoes_ocultar:
                        continue
                    w.pack(**info)
            except Exception:
                pass

    def _posicionar_parar(self, visivel: bool) -> None:
        """Mostra/esconde o 'Parar' na celula dele do grid (acoes)."""
        ger, info = self._layout.get(self.btn_parar, ("", {}))
        try:
            if ger == "grid" and info:
                if visivel:
                    self.btn_parar.grid(**info)
                else:
                    self.btn_parar.grid_remove()
                return
        except Exception:
            pass
        # Fallback (layout antigo com pack).
        try:
            if visivel:
                self.btn_parar.pack(side="right")
            else:
                self.btn_parar.pack_forget()
        except Exception:
            pass

    def _set_executando(self, rodando: bool) -> None:
        self._executando = rodando
        for widget, estado in self._controles:
            try:
                widget.configure(state="disabled" if rodando else estado)
            except Exception:
                pass
        for widget in self._botoes_ocultar:
            if rodando:
                self._esconder_controle(widget)
            else:
                self._mostrar_controle(widget)
        self.btn_parar.configure(state="normal" if rodando else "disabled")
        # Durante a execucao o "Parar" e o unico botao que fica na tela; fora
        # dela some. Sem isso, com o layout em grid, ele nunca aparecia.
        self._posicionar_parar(rodando)
        self._restaurar_ordem()
        # Fora da execucao, Continuar/Retentar/Reconferir dependem de haver
        # trabalho selecionado (e nao somente do estado global anterior).
        try:
            self._habilitar_acoes_trabalho()
        except Exception:
            pass

    def _rodar(self, args: list[str], rotulo: str) -> None:
        if self.proc is not None and self.proc.poll() is None:
            messagebox.showinfo("Baixador XML", "Já existe um processamento em andamento.")
            return
        if not self._salvar_cfg():
            return
        # Leva a empresa escolhida para o processo (o config.json pode ter sido
        # salvo por outro painel no meio do caminho).
        emp = self._empresa_atual()
        codigo = emp.codigo if emp is not None else ""
        if "--empresa" not in args:
            args = [*args, "--empresa", codigo]
        if os.name == "nt" and not ctypes.windll.shell32.IsUserAnAdmin():
            messagebox.showwarning(
                "Permissão",
                "Sem administrador a automação não enxerga o ERP.\n"
                "Feche e abra pelo painel.bat.",
            )
            return
        # O trabalho pode ter sido criado/alterado; recarrega antes de rodar.
        self._refresh_trabalhos()

        detalhado = bool(self.log_detalhado_var.get())
        bx.LOG_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        if detalhado:
            self.log_path = bx.LOG_DIR / f"painel_{stamp}.log"
            self.log_temp_path = None
            self.log_filtrado_path = None
        else:
            # Saida completa so para a tela (temporario); em logs/ fica apenas
            # o que for aviso/erro.
            try:
                fd, temp = tempfile.mkstemp(
                    prefix="baixador_painel_", suffix=".log"
                )
                os.close(fd)
                self.log_path = Path(temp)
                self.log_temp_path = self.log_path
                self.log_filtrado_path = bx.LOG_DIR / f"painel_{stamp}.log"
            except OSError:
                # Sem temp gravavel: mantem o log completo (melhor que perder).
                self.log_path = bx.LOG_DIR / f"painel_{stamp}.log"
                self.log_temp_path = None
                self.log_filtrado_path = None
        self.status_path = bx.LOG_DIR / f"painel_status_{stamp}.json"
        try:
            self.status_path.write_text(
                json.dumps({"estado": "iniciando", "texto": rotulo},
                           ensure_ascii=False),
                encoding="utf-8",
            )
        except OSError:
            self.status_path = None
        self._ultimo_estado = "iniciando"
        self._ultimo_foco = 0.0
        try:
            self.log_fh = open(self.log_path, "w", encoding="utf-8", buffering=1)
        except OSError as exc:
            messagebox.showerror("Log", f"Não consegui criar o log:\n{exc}")
            return
        self.log_fh.write(f"$ python baixar_xml.py {' '.join(args)}\n")
        self.log_fh.flush()

        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        if self.status_path is not None:
            env["BAIXADOR_PAINEL_STATUS"] = str(self.status_path)
        if self.modo_trabalho_var.get():
            # O subprocesso recebe a flag abaixo; nada de roubar o foco.
            if "--modo-trabalho" not in args:
                args = [*args, "--modo-trabalho"]
        modo_bloco = MODO_POR_ROTULO.get(
            self.bloco_var.get(), bx.normalizar_bloco(self.bloco_var.get())
        )
        if "--bloco" not in args:
            args = [*args, "--bloco", modo_bloco]
        if not detalhado and "--log-resumido" not in args:
            args = [*args, "--log-resumido"]
        flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
        if getattr(sys, "frozen", False):
            comando = [sys.executable, *args]
        else:
            comando = [sys.executable, "-u", str(APP_DIR / "baixar_xml.py"), *args]
        try:
            self.proc = subprocess.Popen(
                comando,
                cwd=str(APP_DIR),
                stdin=subprocess.DEVNULL,
                stdout=self.log_fh,
                stderr=subprocess.STDOUT,
                env=env,
                creationflags=flags,
            )
        except Exception as exc:
            messagebox.showerror("Execução", f"Não consegui iniciar:\n{exc}")
            self.log_fh.close()
            self.log_fh = None
            return

        self.log_pos = 0
        self.ultima_linha = ""
        self.ultimo_args = list(args)
        self.ultimo_rotulo = rotulo
        self._limpar_log()
        self._set_executando(True)
        # Zera a linha da rodada anterior antes de comecar (o CLI publica de novo).
        try:
            self.rodada_var.set(0.0)
            self.rodada_pct_var.set("0/0 da rodada")
            self.rodada_lbl.configure(text="Preparando a rodada...")
            self._mostrar_rodada(True)
        except Exception:
            pass
        self.status_var.set(f"Executando: {rotulo}")
        self.raiz.title(f"Painel XML | {rotulo}")
        self._poll_log()
        self.raiz.after(400, self._poll_status)

    def _tag_linha(self, linha: str) -> str:
        """Nivel da linha do log (mesmos marcadores do log de automacao)."""
        nl = bx.norm_text(linha)
        if "[erro]" in nl or "traceback" in nl or "|error|" in nl:
            return "erro"
        if "[aviso]" in nl or "|warn|" in nl:
            return "aviso"
        if "[ok]" in nl:
            return "sucesso"
        return "info"

    def _inserir_log(self, dados: str) -> None:
        """Insere no console mantendo o texto e colorindo por nivel."""
        self.log.configure(state="normal")
        for linha in dados.splitlines(keepends=True):
            self.log.insert("end", linha, (self._tag_linha(linha),))
        self.log.see("end")
        self.log.configure(state="disabled")
        linhas = int(self.log.index("end-1c").split(".")[0])
        if linhas > 6000:
            self.log.configure(state="normal")
            self.log.delete("1.0", f"{linhas - 5000}.0")
            self.log.configure(state="disabled")

    def _gravar_log_filtrado(self, dados: str) -> None:
        """Com log detalhado desligado, grava em logs/ so avisos/erros."""
        if self.log_filtrado_path is None:
            return
        linhas = [
            linha for linha in dados.splitlines(keepends=True)
            if self._tag_linha(linha) != "info"
        ]
        if not linhas:
            return
        try:
            # A pasta pode ter sido apagada com o painel aberto: recria.
            self.log_filtrado_path.parent.mkdir(parents=True, exist_ok=True)
            novo = not self.log_filtrado_path.exists()
            with open(self.log_filtrado_path, "a", encoding="utf-8") as f:
                if novo:
                    f.write(
                        "$ python baixar_xml.py "
                        f"{' '.join(self.ultimo_args)} "
                        "(log resumido: avisos/erros)\n"
                    )
                f.writelines(linhas)
        except OSError:
            pass

    def _limpar_log_temp(self) -> None:
        if self.log_temp_path is not None:
            try:
                self.log_temp_path.unlink()
            except OSError:
                pass
            self.log_temp_path = None

    def _poll_log(self) -> None:
        if self.log_path and self.log_path.exists():
            try:
                with open(self.log_path, "r", encoding="utf-8", errors="replace") as f:
                    f.seek(self.log_pos)
                    dados = f.read()
                    self.log_pos = f.tell()
            except OSError:
                dados = ""
            if dados:
                self._inserir_log(dados)
                self._gravar_log_filtrado(dados)
                ultimas = [l for l in dados.splitlines() if l.strip()]
                if ultimas:
                    self.ultima_linha = ultimas[-1][:160]
                    self.status_var.set(self.ultima_linha)

        if self.proc is not None:
            rc = self.proc.poll()
            if rc is None:
                self.raiz.after(400, self._poll_log)
                return
            self._set_executando(False)
            # Recarrega o trabalho do disco antes de redesenhar: e o JSON que
            # o CLI acabou de atualizar (inclusive quando o trabalho e novo).
            try:
                self._refresh_trabalhos()
            except Exception:
                pass
            self.raiz.title(TITULO)
            try:
                if self.log_fh:
                    self.log_fh.close()
            except Exception:
                pass
            self.log_fh = None
            self.proc = None
            self._limpar_log_temp()
            try:
                self._mostrar_rodada(False)
            except Exception:
                pass
            self.rodada_total = 0
            self.rodada_feitos = 0
            # O trabalho ja foi recarregado acima: volta a mostrar o total real.
            try:
                self._mostrar_trabalho()
            except Exception:
                pass
            self.raiz.after(800, self._refresh_trabalhos)
            if rc == 3:
                self.status_var.set("Bloqueado pela conferência do acervo.")
                if messagebox.askyesno(
                    "Conferência do acervo",
                    "A rodada foi bloqueada porque a conferência encontrou "
                    "problema nos dias já OK.\n\n"
                    "Clique em 'Validar trabalho' para ver o relatório e "
                    "refaça o dia indicado.\n\n"
                    "Deseja continuar SEM validar o acervo desta vez?",
                ):
                    args = list(self.ultimo_args)
                    if "--sem-conferir" not in args:
                        args.append("--sem-conferir")
                    self._rodar(
                        args,
                        f"{self.ultimo_rotulo} (sem validar)",
                    )
            else:
                self.status_var.set(f"Concluído (código {rc}).")

    def _focar(self) -> None:
        if not self.foco_var.get():
            return
        if self.modo_trabalho_var.get():
            # Modo trabalho: o operador esta usando o PC. O painel nunca vem
            # para a frente por conta propria.
            return
        root = 0
        try:
            u = ctypes.windll.user32
            u.GetForegroundWindow.restype = ctypes.c_void_p
            u.GetAncestor.argtypes = [ctypes.c_void_p, ctypes.c_uint]
            u.GetAncestor.restype = ctypes.c_void_p
            root = int(u.GetAncestor(ctypes.c_void_p(self.raiz.winfo_id()), 2) or 0)
            fg = int(u.GetForegroundWindow() or 0)
            if root and root == fg:
                self._ultimo_foco = time.monotonic()
                return
        except Exception:
            pass
        try:
            if root:
                try:
                    bx.ERP._config_api()
                except Exception:
                    pass
                bx.ERP.trazer_para_frente(root)
            else:
                self.raiz.deiconify()
                self.raiz.lift()
                self.raiz.focus_force()
        except Exception:
            try:
                self.raiz.deiconify()
                self.raiz.lift()
                self.raiz.focus_force()
            except Exception:
                pass
        self._ultimo_foco = time.monotonic()

    def _poll_status(self) -> None:
        if self.status_path is not None and self.status_path.exists():
            try:
                dados = json.loads(self.status_path.read_text(encoding="utf-8"))
            except Exception:
                dados = {}
            estado = str(dados.get("estado") or "")
            texto = str(dados.get("texto") or "")
            if texto:
                self.status_var.set(texto)
            # Progresso da rodada em andamento (dias feitos + abas). Sem isso a
            # barra e os badges so mudavam quando a rodada terminava e um
            # trabalho novo nao mostrava que estava rodando.
            self._aplicar_progresso_rodada(dados.get("progresso"))
            if estado and estado != self._ultimo_estado:
                self._ultimo_estado = estado
                if estado in ("salvando", "fim") and not self.modo_trabalho_var.get():
                    self._focar()
            if estado == "salvando" and self.foco_var.get():
                if time.monotonic() - self._ultimo_foco >= 8:
                    self._focar()
        if self.proc is not None and self.proc.poll() is None:
            self.raiz.after(500, self._poll_status)
        elif self._ultimo_estado and self._ultimo_estado != "fim":
            self._focar()
            self._ultimo_estado = "fim"

    def _mostrar_rodada(self, mostrar: bool) -> None:
        try:
            if mostrar:
                self.rodada_lf.grid()
            else:
                self.rodada_lf.grid_remove()
        except Exception:
            pass

    def _aplicar_progresso_rodada(self, progresso) -> None:
        """Pinta a linha 'Rodada em andamento' com o que o CLI publica."""
        if not isinstance(progresso, dict):
            return
        try:
            total = int(progresso.get("total") or 0)
            feitos = int(progresso.get("concluidos") or 0)
        except (TypeError, ValueError):
            total = feitos = 0
        abas = progresso.get("abas")
        if not isinstance(abas, list):
            abas = []
        if total <= 0 and not abas:
            return
        pct = (feitos / total * 100.0) if total > 0 else 0.0
        pct = max(0.0, min(100.0, pct))
        self.rodada_var.set(pct)
        self.rodada_pct_var.set(
            f"{feitos}/{total} da rodada" if total else "iniciando"
        )
        partes = []
        for item in abas[:8]:
            if not isinstance(item, dict):
                continue
            aba = item.get("aba") or "?"
            fase = str(item.get("fase") or "")
            dia = str(item.get("dia") or "")
            arquivos = item.get("arquivos")
            marcados = item.get("marcados")
            rotulo = f"Aba {aba}"
            if dia:
                rotulo += f": {dia}"
            if marcados:
                rotulo += f" ({marcados} registros)"
            if arquivos is not None:
                rotulo += f" — {arquivos} arquivo(s)"
            elif fase == "livre":
                rotulo += " — pronto"
            elif fase == "preparando":
                rotulo += " — pesquisando no ERP"
            partes.append(rotulo)
        texto = "   ·   ".join(partes)
        if not texto:
            texto = str(progresso.get("etapa") or "preparando...")
        self.rodada_lbl.configure(text=texto)
        self._mostrar_rodada(True)

        # A barra principal tambem acompanha a rodada: antes ela so mudava no
        # fim, entao um trabalho novo parecia nao estar rodando.
        if total > 0:
            self.rodada_total = total
            self.rodada_feitos = feitos
            self.progresso_var.set(pct)
            self.pct_var.set(
                f"{pct:.0f}%  ({feitos}/{total} desta rodada)"
            )

    def parar(self) -> None:
        if self.proc is None or self.proc.poll() is not None:
            return
        if not messagebox.askyesno(
            "Parar",
            "Encerrar o processamento agora?\n\n"
            "O save em andamento no ERP pode continuar; o staging e o trabalho "
            "retomam na próxima rodada. Se ficar 'Salvando', use Abortar no ERP.",
        ):
            return
        self.status_var.set("Parando...")
        try:
            self.proc.terminate()
            self.raiz.after(1500, self._matar_se_preciso)
        except Exception as exc:
            self.status_var.set(f"Erro ao parar: {exc}")

    def _matar_se_preciso(self) -> None:
        if self.proc is not None and self.proc.poll() is None:
            try:
                self.proc.kill()
            except Exception:
                pass

    def fechar(self) -> None:
        if self.proc is not None and self.proc.poll() is None:
            if not messagebox.askyesno(
                "Processamento em andamento",
                "O processamento está rodando. Parar e fechar o painel?",
            ):
                return
            try:
                self.proc.terminate()
            except Exception:
                pass
            try:
                if self.log_fh:
                    self.log_fh.close()
            except Exception:
                pass
            self._limpar_log_temp()
            self.raiz.after(300, self.raiz.destroy)
            return
        try:
            if self.log_fh:
                self.log_fh.close()
        except Exception:
            pass
        self._limpar_log_temp()
        self.raiz.destroy()

    # ---- acoes ----------------------------------------------------------
    def _confirmar_inicio(self, titulo: str, detalhes: str) -> bool:
        abas = max(1, int(self.abas_var.get()))
        lote = max(0, int(self.lote_var.get()))
        emp = self._empresa_atual()
        msg = (
            f"{DESCRICAO}\n\n"
            f"{detalhes}\n\n"
            f"Instância: {self.base_var.get().strip() or '?'}\n"
            f"Empresa: {emp.rotulo if emp is not None else 'todas'}\n"
            f"Abas: {abas} | Lote: {lote or 'todos'}\n"
            f"Baixar em: {self.bloco_var.get()}\n"
            f"Log detalhado: {'sim' if self.log_detalhado_var.get() else 'não'}\n"
            f"Acervo: {self.pasta_var.get().strip()}\n\n"
        )
        if self.modo_trabalho_var.get():
            minutos = max(1, int(self.aviso_var.get() or 1))
            msg += (
                "Modo trabalho LIGADO:\n"
                "• deixe o ERP aberto e logado na instância acima;\n"
                f"• antes de usar o mouse/teclado aparece um aviso de {minutos} "
                "min, com Prorrogar;\n"
                "• enquanto o ERP só está salvando, o computador é seu;\n"
                "• o painel não vem para a frente sozinho;\n"
                "• se um dia falhar, o staging fica e a próxima rodada retoma.\n\n"
                "Continuar?"
            )
        else:
            msg += (
                "Antes de continuar:\n"
                "• deixe o ERP aberto e logado na instância acima;\n"
                "• não use o mouse/teclado durante a execução;\n"
                "• o painel fica em foco enquanto o ERP salva; o ERP volta ao foco "
                "quando precisa clicar;\n"
                "• se um dia falhar, o staging fica e a próxima rodada retoma.\n\n"
                "Continuar?"
            )
        return messagebox.askyesno(titulo, msg)

    def _continuar(self) -> None:
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Trabalho", "Escolha um trabalho na lista.")
            return
        base_trab = str(t.data.get("base") or "")
        if base_trab and base_trab != self.base_var.get().strip():
            self.base_var.set(base_trab)
            self._instancia_ultima = base_trab
            self.status_var.set(f"Usando a instância do trabalho: {base_trab}")
        self._sincronizar_empresa_do_trabalho(t)
        lote = max(0, int(self.lote_var.get()))
        pend = t.pendentes()
        prox = bx.fmt_date(pend[0]) if pend else "-"
        selecionados = pend[:lote] if lote > 0 else list(pend)
        if selecionados:
            faixa = (
                f"{bx.fmt_date(selecionados[0])} até {bx.fmt_date(selecionados[-1])} "
                f"({len(selecionados)} dia(s))"
            )
        else:
            faixa = "nenhum"
        detalhes = (
            f"Vai continuar o trabalho:\n{self._nome_trabalho(t)}\n"
            f"Pendentes: {len(pend)} | próximo: {prox}\n"
            f"Esta rodada: {faixa}.\n"
            f"Validação antes de continuar: "
            f"{'SIM' if self.validar_var.get() else 'NÃO (sem validar)'}.\n"
            "Dias já OK, sem registros ou já conferidos são pulados automaticamente."
        )
        if not self._confirmar_inicio("Continuar trabalho", detalhes):
            return
        args = ["--trabalho", str(t.json_path), "--limite", str(lote)]
        if not self.validar_var.get():
            args.append("--sem-conferir")
        if self.insistente_var.get():
            args.append("--insistente")
        self._rodar(
            args,
            f"continuar {self._nome_trabalho(t)} ({lote or 'todos'})",
        )

    def _retentar_falhas(self) -> None:
        """Processa SOMENTE os dias em FALHA do trabalho escolhido."""
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Trabalho", "Escolha um trabalho na lista.")
            return
        base_trab = str(t.data.get("base") or "")
        if base_trab and base_trab != self.base_var.get().strip():
            self.base_var.set(base_trab)
            self._instancia_ultima = base_trab
            self.status_var.set(f"Usando a instância do trabalho: {base_trab}")
        self._sincronizar_empresa_do_trabalho(t)
        falhas = t.falhas()
        if not falhas:
            messagebox.showinfo(
                "Retentar falhas",
                "Nenhum dia em FALHA neste trabalho.\n"
                "Os dias que ainda faltam estão como PENDENTE; use "
                "'Continuar trabalho'.",
            )
            return
        lote = max(0, int(self.lote_var.get()))
        selecionados = falhas[:lote] if lote > 0 else list(falhas)
        faixa = ", ".join(bx.fmt_date(d) for d in selecionados[:6])
        if len(selecionados) > 6:
            faixa += f"... (+{len(selecionados) - 6})"
        detalhes = (
            f"Vai RETENTAR somente os dias em FALHA do trabalho:\n"
            f"{self._nome_trabalho(t)}\n"
            f"Falhas no trabalho: {len(falhas)}\n"
            f"Esta rodada: {len(selecionados)} dia(s) — {faixa}.\n"
            "Cada dia é refeito por inteiro no ERP (pesquisar, marcar e salvar).\n"
            "O staging e o manifesto já existentes são aproveitados."
        )
        if not self._confirmar_inicio("Retentar falhas", detalhes):
            return
        args = ["--trabalho", str(t.json_path), "--falhas",
                "--limite", str(lote)]
        if self.insistente_var.get():
            args.append("--insistente")
        self._rodar(
            args,
            f"retentar falhas {self._nome_trabalho(t)} ({lote or 'todas'})",
        )

    def _reconferir_dias(self) -> None:
        """Reconfere num so passo: dias SEM REGISTROS + FALHA com prova.

        Antes eram dois botoes quase iguais ("Reconferir Sem Registros" e
        "Reconferir Suspeitos"). Agora a lista e montada uma vez, mostrada com
        o motivo de cada dia, e os dias escolhidos vao direto para o ERP.

        A montagem da lista le o acervo e pode demorar em pasta grande, entao
        roda em segundo plano: a janela continua respondendo (antes travava).
        """
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Trabalho", "Escolha um trabalho na lista.")
            return
        if self._reconf_verificando:
            messagebox.showinfo(
                "Reconferir dias", "Já estou montando a lista; aguarde."
            )
            return
        base_trab = str(t.data.get("base") or "")
        if base_trab and base_trab != self.base_var.get().strip():
            self.base_var.set(base_trab)
            self._instancia_ultima = base_trab
            self.status_var.set(f"Usando a instância do trabalho: {base_trab}")
        self._sincronizar_empresa_do_trabalho(t)
        self._reconf_verificando = True
        self.status_var.set(
            "Procurando dias para reconferir (lendo o acervo)..."
        )
        try:
            self.btn_reconferir.configure(state="disabled")
        except Exception:
            pass

        def trabalho() -> None:
            plano = None
            erro = ""
            try:
                plano = bx.plano_reconferencia(t, self.cfg, None)
            except Exception as exc:
                erro = str(exc)
            self.raiz.after(
                0, lambda: self._fim_plano_reconferencia(t, plano, erro)
            )

        threading.Thread(target=trabalho, daemon=True).start()

    def _fim_plano_reconferencia(self, t, plano, erro: str) -> None:
        self._reconf_verificando = False
        try:
            self.btn_reconferir.configure(state="normal")
        except Exception:
            pass
        self.raiz.config(cursor="")
        if erro:
            self.status_var.set("Falha ao procurar dias para reconferir.")
            messagebox.showerror("Reconferir dias", f"Falhou:\n{erro}")
            return
        if plano is None or not plano.dias:
            self.status_var.set("Nada para reconferir.")
            messagebox.showinfo(
                "Reconferir dias",
                "Nada para reconferir neste trabalho:\n\n"
                "• nenhum dia marcado como SEM REGISTROS;\n"
                "• nenhum dia em FALHA com prova de registros (XML no acervo, "
                "manifesto ou staging).",
            )
            return

        lote = max(0, int(self.lote_var.get()))
        selecionados = plano.dias[:lote] if lote > 0 else list(plano.dias)
        linhas = []
        for d in selecionados[:20]:
            linhas.append(f"• {bx.fmt_date(d)} — {plano.motivo(d)}")
        if len(selecionados) > 20:
            linhas.append(f"... e mais {len(selecionados) - 20} dia(s)")
        detalhes = (
            f"Reconferir no ERP {len(selecionados)} dia(s) do trabalho:\n"
            f"{self._nome_trabalho(t)}\n\n"
            f"Sem registros: {plano.sem_registros}  ·  "
            f"Falhas com prova: {plano.falhas}  ·  "
            f"Suspeitos (XML já existe): {plano.suspeitos}\n\n"
            + "\n".join(linhas)
            + "\n\nCada dia é pesquisado de novo no ERP. Se tiver registros, é "
            "baixado; se continuar zerado, é reconfirmado antes de aceitar."
        )
        if not self._confirmar_inicio("Reconferir dias", detalhes):
            self.status_var.set("Pronto.")
            return
        args = ["--trabalho", str(t.json_path), "--reconferir"]
        if lote > 0:
            args += ["--limite", str(lote)]
        self._rodar(
            args,
            f"reconferir {len(selecionados)} dia(s) de {self._nome_trabalho(t)}",
        )

    def _contar_acervo(self) -> None:
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Trabalho", "Escolha um trabalho na lista.")
            return
        if not messagebox.askyesno(
            "Contar acervo",
            "Vou contar os XMLs da pasta pela data de emissão e comparar com "
            f"os registros do trabalho:\n{self._nome_trabalho(t)}\n\n"
            "É somente leitura (não altera nada). Em acervo grande pode "
            "demorar.\n\nContinuar?",
        ):
            return
        self.status_var.set("Contando o acervo por data de emissão...")
        try:
            cont = bx.conferir_contagem_acervo(self.cfg, None, trabalho=t)
        except Exception as exc:
            messagebox.showerror("Contar acervo", f"Falhou:\n{exc}")
            return
        detalhes = cont.resumo()
        if cont.divergencias:
            linhas = [
                f"{bx.fmt_date(d)}: JSON {esp} x acervo {nfe} ({nfe - esp:+d})"
                for d, esp, nfe in cont.divergencias[:25]
            ]
            if len(cont.divergencias) > 25:
                linhas.append(
                    f"... e mais {len(cont.divergencias) - 25} dia(s)"
                )
            detalhes += "\n\nDivergências:\n" + "\n".join(linhas)
        detalhes += (
            f"\n\nCSV: {cont.csv}\nResumo: {cont.txt}"
        )
        messagebox.showinfo("Contagem do acervo", detalhes)
        try:
            os.startfile(str(bx.CONFERENCIAS_DIR))
        except OSError:
            pass
        self.status_var.set("Contagem concluída.")

    def _conferir_no_erp(self) -> None:
        """Confere no ERP quantos registros existem por dia (somente leitura)."""
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Trabalho", "Escolha um trabalho na lista.")
            return
        lote = max(0, int(self.lote_var.get()))
        if not messagebox.askyesno(
            "Conferir no ERP",
            "Vou pesquisar o período dia a dia no ERP e anotar quantos "
            "registros o sistema informa em cada dia "
            "(marcar/desmarcar, sem salvar nada).\n\n"
            f"Trabalho: {self._nome_trabalho(t)}\n"
            f"Dias desta rodada: {lote or 'todos os do período'}\n\n"
            "O ERP precisa estar aberto e logado. Continuar?",
        ):
            return
        self.rodar_conferencia_erp(str(t.json_path), lote)

    def rodar_conferencia_erp(self, trabalho: str, lote: int) -> None:
        """Dispara o CLI com as flags certas para a conferência no ERP."""
        self._rodar(
            ["--contar", "--erp", "--trabalho", trabalho,
             "--limite", str(lote)],
            f"conferir no ERP {Path(trabalho).name} ({lote or 'todos'})",
        )

    def _periodo(self) -> None:
        de_txt = self.de_var.get().strip()
        ate_txt = self.ate_var.get().strip()
        # Aceita 01/01/2021, 01-01-2021, 01012021, 01.01.2021 e "hoje".
        ini = bx.normalizar_data(de_txt)
        fim = bx.normalizar_data(ate_txt)
        for nome, texto, valor in (
            ("Data inicial", de_txt, ini), ("Data final", ate_txt, fim)
        ):
            if not texto:
                messagebox.showerror("Período", f"Informe a {nome.lower()}.")
                return
            if valor is None:
                messagebox.showerror(
                    "Período",
                    f"{nome} inválida: {texto}\n\n"
                    "Use 01/01/2021, 01-01-2021, 01012021 ou clique no "
                    "calendário.",
                )
                return
        # 31/06 na data final vira 30/06 (mesmo ajuste do CLI).
        try:
            fim = bx.parse_date_arg_fim(bx.fmt_date(fim))
        except Exception:
            pass
        if fim < ini:
            messagebox.showerror(
                "Período",
                f"A data final ({bx.fmt_date(fim)}) é anterior à inicial "
                f"({bx.fmt_date(ini)}).",
            )
            return
        de, ate = bx.fmt_date(ini), bx.fmt_date(fim)
        # Deixa os campos no formato padrao depois de aceitar.
        self.de_var.set(de)
        self.ate_var.set(ate)
        lote = max(0, int(self.lote_var.get()))
        # Empresa do bloco "Criar Novo Trabalho" (nao a do topo).
        emp = self._empresa_do_novo()
        detalhes = (
            f"Instância: {self.base_var.get().strip() or '?'}\n"
            f"Empresa: {emp.rotulo if emp is not None else 'todas'}\n"
            f"Período: {de} a {ate}\n\n"
            "Vai criar um NOVO trabalho (um arquivo novo) para esse período, "
            "mesmo que já exista outro igual. Todas as datas começam como "
            "PENDENTE.\n"
            "Para retomar um trabalho já existente, use \"Continuar\" no bloco "
            "de baixo."
        )
        if not self._confirmar_inicio("Criar novo trabalho", detalhes):
            return
        args = ["--de", de, "--ate", ate, "--limite", str(lote),
                "--novo-trabalho", "--empresa",
                emp.codigo if emp is not None else ""]
        if not self.validar_var.get():
            args.append("--sem-conferir")
        self._rodar(args, f"novo trabalho {de} a {ate} ({lote or 'todos'})")

    def _testar(self) -> None:
        texto = self.teste_var.get().strip()
        dia = bx.normalizar_data(texto)
        if dia is None:
            messagebox.showerror(
                "Teste",
                f"Data inválida: {texto}\n\n"
                "Use 01/01/2021, 01-01-2021, 01012021 ou clique no calendário.",
            )
            return
        data = bx.fmt_date(dia)
        self.teste_var.set(data)
        detalhes = (
            f"Teste do dia {data}:\n"
            "O script abre o ERP, pesquisa e marca o dia, e depois desmarca.\n"
            "NÃO salva XML e NÃO altera o trabalho.\n"
            "Serve para conferir a automação antes de baixar de verdade."
        )
        if not self._confirmar_inicio("Testar dia", detalhes):
            return
        self._rodar(["--teste", "--data", data], f"teste {data}")

    def _exportar(self) -> None:
        t = self._trabalho_atual()
        alvo = str(t.json_path) if t is not None else "ultimo"
        self._rodar(["--exportar", alvo], "exportar mensais")

    # ---- editar trabalho ------------------------------------------------
    def _menu_editar(self) -> None:
        """Menu do botao "Editar": o que da para alterar no trabalho aberto."""
        t = self._trabalho_atual()
        if t is None:
            messagebox.showinfo("Editar trabalho", "Escolha um trabalho na lista.")
            return
        menu = tk.Menu(self.raiz, tearoff=0)
        menu.add_command(
            label="Empresa do trabalho…", command=self._editar_empresa,
        )
        menu.add_command(
            label="Renomear arquivo pela empresa", command=self._renomear_trabalho,
        )
        menu.add_separator()
        menu.add_command(label="Ver resumo (Ajuda rápida)", command=self._resumo_trabalho)
        try:
            menu.tk_popup(
                self.btn_editar.winfo_rootx(),
                self.btn_editar.winfo_rooty() + self.btn_editar.winfo_height(),
            )
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass

    def _editar_empresa(self) -> None:
        """Troca a empresa do trabalho selecionado.

        Serve para o caso de ter começado com "todas as empresas" e agora
        querer continuar com uma só: o trabalho passa a apontar para ela e as
        próximas rodadas baixam apenas essa empresa. Os dias já baixados
        continuam como estão (nada é apagado).
        """
        t = self._trabalho_atual()
        if t is None:
            return
        atual = str(t.data.get("empresa") or "")
        atual_nome = str(t.data.get("empresa_nome") or "")
        janela = tk.Toplevel(self.raiz)
        janela.title("Editar trabalho — empresa")
        janela.transient(self.raiz)
        janela.resizable(False, False)
        try:
            janela.grab_set()
        except Exception:
            pass
        corpo = tb.Frame(janela, padding=14)
        corpo.pack(fill="both", expand=True)
        corpo.columnconfigure(0, weight=1)

        tb.Label(
            corpo, text=self._nome_trabalho(t),
            font=("Segoe UI", 10, "bold"),
        ).grid(row=0, column=0, sticky="w")
        resumo_atual = (
            f"Empresa atual: {atual_nome or atual}" if (atual or atual_nome)
            else "Empresa atual: todas as empresas da instância"
        )
        tb.Label(
            corpo, text=resumo_atual, style="Dica.TLabel",
            bootstyle="secondary",
        ).grid(row=1, column=0, sticky="w", pady=(2, 10))

        tb.Label(corpo, text="Nova empresa:").grid(row=2, column=0, sticky="w")
        var = tk.StringVar()
        # Garante a lista mais recente: se o painel foi aberto antes de existir
        # a lista, ou se ela veio do config, recarrega do config.json agora.
        if not self.empresas:
            try:
                cfg_lido = bx.Config.load()
                self.empresas = [
                    bx.Empresa.de_dict(d) for d in (cfg_lido.empresas or [])
                ]
            except Exception:
                pass
        valores = ["Todas as empresas"] + [e.rotulo for e in self.empresas]
        if atual or atual_nome:
            rot = ""
            for e in self.empresas:
                if e.codigo == atual:
                    rot = e.rotulo
                    break
            rot = rot or (f"{atual} - {atual_nome}" if atual_nome else atual)
            if rot not in valores:
                valores.append(rot)
            var.set(rot)
        else:
            var.set("Todas as empresas")
        combo = tb.Combobox(
            corpo, textvariable=var, state="readonly", width=40,
            values=valores,
        )
        combo.grid(row=3, column=0, sticky="ew", pady=(4, 0))
        dica = tk.StringVar()
        lbl_dica = tb.Label(
            corpo, textvariable=dica, style="Dica.TLabel",
            bootstyle="secondary",
        )
        lbl_dica.grid(row=4, column=0, sticky="w", pady=(4, 0))
        if len(valores) <= 2:
            tb.Label(
                corpo,
                text=(
                    "A lista de empresas ainda está vazia. Feche esta janela e "
                    "clique em \"Identificar empresas\" para carregar as "
                    "empresas desta instância."
                ),
                style="Dica.TLabel", bootstyle="warning", wraplength=440,
                justify="left",
            ).grid(row=4, column=0, sticky="w", pady=(4, 0))
        aviso = tb.Label(
            corpo,
            text=(
                "Os dias já baixados continuam como estão. As próximas rodadas "
                "usam apenas a empresa escolhida."
            ),
            style="Dica.TLabel", bootstyle="info", wraplength=440,
            justify="left",
        )
        aviso.grid(row=5, column=0, sticky="w", pady=(10, 0))

        def _atualizar():
            rot = var.get().strip()
            if not rot or bx.norm_text(rot).startswith("todas"):
                dica.set("todas as empresas da instância")
                return
            for e in self.empresas:
                if e.rotulo == rot:
                    dica.set(f"CNPJ {e.cnpj}" if e.cnpj else "")
                    return
            dica.set("")

        combo.bind("<<ComboboxSelected>>", lambda _e: _atualizar())
        _atualizar()

        botoes = tb.Frame(corpo)
        botoes.grid(row=6, column=0, sticky="e", pady=(14, 0))

        def salvar():
            rot = var.get().strip()
            emp = None
            if rot and not bx.norm_text(rot).startswith("todas"):
                for e in self.empresas:
                    if e.rotulo == rot:
                        emp = e
                        break
                if emp is None:
                    cod = rot.split(" - ")[0].strip()
                    emp = bx.Empresa.de_codigo(
                        cod, rot.split(" - ", 1)[1] if " - " in rot else ""
                    )
            codigo = emp.codigo if emp is not None else ""
            nome = emp.nome if emp is not None else ""
            if codigo == atual and nome == atual_nome:
                janela.destroy()
                return
            try:
                t.definir_empresa(codigo, nome)
            except Exception as exc:
                messagebox.showerror("Editar trabalho", f"Falhou:\n{exc}")
                return
            janela.destroy()
            self._refresh_trabalhos()
            self.status_var.set(
                "Empresa do trabalho: "
                + (f"{nome} ({codigo})" if codigo else "todas as empresas")
            )
            if not codigo:
                self._selecionar_empresa("")
            # Mantem o combo do topo coerente com o trabalho escolhido.
            self._sincronizar_empresa_do_trabalho(t)

        tb.Button(
            botoes, text="Cancelar", bootstyle="secondary",
            command=janela.destroy,
        ).pack(side="right", padx=(8, 0))
        tb.Button(
            botoes, text="Salvar", bootstyle="primary", command=salvar,
        ).pack(side="right")

    def _renomear_trabalho(self) -> None:
        """Renomeia o arquivo do trabalho com o nome da empresa atual."""
        t = self._trabalho_atual()
        if t is None:
            return
        nome_emp = str(t.data.get("empresa_nome") or "")
        if not nome_emp:
            codigo = str(t.data.get("empresa") or "")
            nome_emp = bx.Empresa.de_codigo(codigo).nome if codigo else ""
        if not nome_emp:
            messagebox.showinfo(
                "Renomear trabalho",
                "Este trabalho é de \"todas as empresas\", então o nome do "
                "arquivo não tem empresa.\n\n"
                "Para continuar com uma empresa só, use "
                "\"Empresa do trabalho…\".",
            )
            return
        novo = t.renomear_para_empresa(nome_emp)
        self._refresh_trabalhos()
        if novo is None:
            messagebox.showinfo(
                "Renomear trabalho",
                "O arquivo já está com o nome esperado, ou já existe outro "
                "arquivo com esse nome.\n\nNada foi alterado.",
            )
            return
        self.trabalho_var.set(self._nome_trabalho(t))
        self._mostrar_trabalho()
        self.status_var.set(f"Trabalho renomeado para {novo.name}")

    def _resumo_trabalho(self) -> None:
        t = self._trabalho_atual()
        if t is None or not t.data:
            return
        empresa = str(t.data.get("empresa_nome") or t.data.get("empresa") or "")
        edicoes = t.data.get("edicoes") or []
        linhas = [
            f"Arquivo: {t.json_path.name}",
            f"Instância: {t.data.get('base') or '?'}",
            f"Empresa: {empresa or 'todas'}",
            f"Período: {bx.fmt_date(t.inicio())} a {bx.fmt_date(t.fim())}",
            "",
            t.resumo(),
        ]
        if edicoes:
            linhas += ["", f"Últimas edições ({len(edicoes)}):"]
            for item in edicoes[-5:]:
                linhas.append(f"  {item.get('em','')} — {item.get('o_que','')}")
        messagebox.showinfo("Trabalho", "\n".join(linhas))

    def _ajuda(self) -> None:
        """Janela de ajuda com o texto que antes ficava no topo."""
        janela = tk.Toplevel(self.raiz)
        janela.title("Ajuda - Baixador XML")
        janela.geometry("760x560")
        janela.minsize(560, 360)
        janela.transient(self.raiz)
        try:
            janela.grab_set()
        except Exception:
            pass
        janela.columnconfigure(0, weight=1)
        janela.rowconfigure(1, weight=1)

        tb.Label(
            janela, text="Ajuda do Baixador XML", style="Titulo.TLabel",
            padding=(12, 10, 12, 4),
        ).grid(row=0, column=0, sticky="w")

        quadro = tb.Frame(janela, padding=(12, 0, 12, 8))
        quadro.grid(row=1, column=0, sticky="nsew")
        quadro.columnconfigure(0, weight=1)
        quadro.rowconfigure(0, weight=1)
        texto = tk.Text(
            quadro, wrap="word", font=("Segoe UI", 9), relief="flat",
            padx=10, pady=8, borderwidth=0, height=20,
        )
        texto.grid(row=0, column=0, sticky="nsew")
        sb = tb.Scrollbar(quadro, orient="vertical", command=texto.yview,
                          bootstyle="secondary-round")
        sb.grid(row=0, column=1, sticky="ns")
        texto.configure(yscrollcommand=sb.set)
        texto.insert("1.0", AJUDA)
        texto.configure(state="disabled")

        rodape = tb.Frame(janela, padding=(12, 0, 12, 12))
        rodape.grid(row=2, column=0, sticky="ew")
        tb.Button(rodape, text="Fechar", command=janela.destroy,
                  bootstyle="secondary").pack(side="right")

    def _abrir_pasta(self) -> None:
        pasta = bx.expandir_caminho(self.pasta_var.get().strip())
        try:
            pasta.mkdir(parents=True, exist_ok=True)
            os.startfile(str(pasta))
        except OSError as exc:
            messagebox.showerror("Pasta", f"Não consegui abrir:\n{exc}")

    def _abrir_logs(self) -> None:
        try:
            bx.LOG_DIR.mkdir(parents=True, exist_ok=True)
            os.startfile(str(bx.LOG_DIR))
        except OSError as exc:
            messagebox.showerror("Logs", f"Não consegui abrir:\n{exc}")

    def _conferir(self) -> None:
        """Auditoria somente leitura dos manifestos contra o acervo."""
        t = self._trabalho_atual()
        args = ["--conferir"]
        if t is not None:
            args += ["--trabalho", str(t.json_path)]
        env = os.environ.copy()
        env["PYTHONUTF8"] = "1"
        env["PYTHONIOENCODING"] = "utf-8"
        flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
        if getattr(sys, "frozen", False):
            comando = [sys.executable, *args]
        else:
            comando = [
                sys.executable, "-u", str(APP_DIR / "baixar_xml.py"), *args,
            ]
        self.raiz.config(cursor="watch")
        self.status_var.set("Conferindo acervo (somente leitura)...")
        try:
            self.raiz.update_idletasks()
            r = subprocess.run(
                comando, cwd=str(APP_DIR), capture_output=True, text=True,
                encoding="utf-8", errors="replace", env=env,
                creationflags=flags, timeout=900,
            )
            texto = (r.stdout or "") + (r.stderr or "")
            resumo = ""
            for linha in texto.splitlines():
                if linha.startswith("Conferencia:"):
                    resumo = linha.strip()
            pasta = str(bx.CONFERENCIAS_DIR)
            if r.returncode == 0:
                messagebox.showinfo(
                    "Validação do trabalho",
                    (resumo or "Validação concluída.")
                    + "\n\nNenhum problema crítico: pode continuar."
                    + f"\n\nRelatórios em:\n{pasta}",
                )
            else:
                messagebox.showwarning(
                    "Validação do trabalho",
                    (resumo or "A validação encontrou problemas.")
                    + f"\n\nVeja o resumo e o CSV em:\n{pasta}\n\n"
                    "A continuação será bloqueada. Se quiser prosseguir mesmo "
                    "assim, desmarque 'Validar antes de continuar' ou confirme "
                    "'continuar sem validar' quando o bloqueio aparecer.",
                )
            try:
                os.startfile(pasta)
            except OSError:
                pass
        except Exception as exc:
            messagebox.showerror(
                "Validação do trabalho", f"Falha ao validar:\n{exc}"
            )
        finally:
            self.raiz.config(cursor="")
            self.status_var.set("Pronto.")

    # ---- atualizacao ----------------------------------------------------
    def _atu_texto(self, texto: str, erro: bool = False) -> None:
        try:
            self.atu_status.configure(
                text=texto, bootstyle="danger" if erro else "secondary"
            )
        except Exception:
            pass

    def _ler_repo(self) -> str:
        """Repositorio oficial das releases (fixo no programa)."""
        if updater is None:
            return ""
        try:
            return updater.repositorio_oficial()
        except Exception:
            return ""

    def _verificar_atualizacao(self, silencioso: bool = False) -> None:
        """Consulta a release mais nova do GitHub e oferece a atualizacao."""
        if updater is None:
            self._atu_texto(
                "Módulo de atualização indisponível neste build.", erro=True
            )
            return
        if self._atu_verificando:
            return
        repo = self._ler_repo()
        if not repo:
            self._atu_texto(
                "O programa não tem o repositório de atualização definido.",
                erro=True,
            )
            if not silencioso:
                messagebox.showwarning(
                    "Atualizações",
                    "Este build não sabe de onde baixar atualizações "
                    "(versao.py -> REPO). Avise o suporte.",
                )
            return
        self._atu_verificando = True
        canal = self.atu_canal_var.get().strip() or "estavel"
        self._atu_texto("Consultando o GitHub...")
        try:
            self.btn_atualizar.configure(state="disabled")
        except Exception:
            pass
        self.raiz.config(cursor="watch")

        def trabalho() -> None:
            info = None
            erro = ""
            try:
                info = updater.verificar(repo=repo, canal=canal)
            except Exception as exc:
                erro = str(exc)
            self.raiz.after(
                0, lambda: self._fim_verificacao(info, erro, silencioso)
            )

        threading.Thread(target=trabalho, daemon=True).start()

    def _fim_verificacao(self, info, erro: str, silencioso: bool) -> None:
        self._atu_verificando = False
        self.raiz.config(cursor="")
        try:
            self.btn_atualizar.configure(state="normal")
        except Exception:
            pass
        if erro:
            self._atu_texto(f"Não consegui verificar: {erro}", erro=True)
            if not silencioso:
                messagebox.showwarning("Atualizações", erro)
            return
        if info is None:
            self._atu_texto("Não recebi resposta do GitHub.", erro=True)
            return
        self._atu_texto(info.resumo())
        if not info.tem_nova:
            if not silencioso:
                messagebox.showinfo(
                    "Atualizações",
                    f"Você está na versão mais nova ({info.atual}).\n\n"
                    + (f"Última publicação: {info.versao}." if info.versao else ""),
                )
            return
        if not info.url_exe:
            self._atu_texto(
                f"Versão {info.versao} publicada, mas sem o BaixadorXML.exe "
                "anexado. Baixe manualmente pela página da release.",
                erro=True,
            )
            if not silencioso:
                messagebox.showwarning(
                    "Atualizações",
                    f"Saiu a versão {info.versao}, mas a release não tem o "
                    "BaixadorXML.exe anexado.\n\n"
                    + (f"Baixe em: {info.pagina}" if info.pagina else ""),
                )
            return
        notas = (info.notas or "").strip()
        if len(notas) > 1200:
            notas = notas[:1200] + "..."
        resposta = messagebox.askyesno(
            "Atualização disponível",
            f"Versão {info.versao} disponível "
            f"(instalada: {info.atual}).\n\n"
            + (f"Novidades:\n{notas}\n\n" if notas else "")
            + "Baixar e atualizar agora?\n\n"
            "O programa fecha, troca o BaixadorXML.exe e abre de novo. "
            "Config, trabalhos, manifestos e os XMLs não são alterados.",
        )
        if resposta:
            self._baixar_aplicar(info)

    def _baixar_aplicar(self, info) -> None:
        """Baixa o EXE novo em segundo plano e prepara a troca."""
        if updater is None:
            return
        self._atu_verificando = True
        self._atu_texto(
            f"Baixando a versão {info.versao}..."
        )
        self.raiz.config(cursor="watch")
        try:
            self.btn_atualizar.configure(state="disabled")
        except Exception:
            pass

        def progresso(baixado: int, total: int) -> None:
            if total <= 0:
                texto = f"Baixando... {baixado / 1e6:.1f} MB"
            else:
                texto = (
                    f"Baixando... {baixado / 1e6:.1f} de {total / 1e6:.1f} MB "
                    f"({baixado * 100 // total}%)"
                )
            try:
                self.raiz.after(0, lambda: self._atu_texto(texto))
            except Exception:
                pass

        def trabalho() -> None:
            caminho = None
            erro = ""
            try:
                caminho = updater.baixar(info, progresso=progresso)
            except Exception as exc:
                erro = str(exc)
            self.raiz.after(0, lambda: self._fim_download(caminho, erro))

        threading.Thread(target=trabalho, daemon=True).start()

    def _fim_download(self, caminho, erro: str) -> None:
        self._atu_verificando = False
        self.raiz.config(cursor="")
        try:
            self.btn_atualizar.configure(state="normal")
        except Exception:
            pass
        if erro or caminho is None:
            self._atu_texto(f"Falha no download: {erro}", erro=True)
            messagebox.showerror("Atualizações", erro or "Download falhou.")
            return
        if updater is None:
            return
        if updater.exe_atual() is None:
            self._atu_texto(
                "Download concluído. Este programa roda pelo código-fonte; "
                f"use o EXE baixado: {caminho}",
            )
            messagebox.showinfo(
                "Atualização baixada",
                "Você está rodando pelo código-fonte (não é o EXE), então não "
                "dá para trocar o executável automaticamente.\n\n"
                f"O arquivo novo está em:\n{caminho}",
            )
            return
        if self.proc is not None and self.proc.poll() is None:
            messagebox.showwarning(
                "Atualizações",
                "Há um processamento em andamento. Pare a rodada antes de "
                "atualizar (o EXE não pode ser trocado em uso).",
            )
            return
        try:
            updater.aplicar(caminho)
        except Exception as exc:
            self._atu_texto(f"Não consegui aplicar: {exc}", erro=True)
            messagebox.showerror(
                "Atualizações",
                f"Não consegui aplicar a atualização:\n{exc}\n\n"
                f"O arquivo baixado está em:\n{caminho}\n\n"
                "O programa continua aberto na versão atual; nada foi alterado.",
            )
            return
        # O instalador foi disparado. Ele espera este processo sair para trocar
        # o arquivo. Antes de fechar, avisa como conferir/desfazer.
        self._atu_texto(
            "Atualização pronta: o programa vai fechar e reabrir na versão nova."
        )
        messagebox.showinfo(
            "Atualizando",
            "O programa vai fechar agora, trocar o executável e abrir de "
            "novo.\n\nO EXE atual é mantido como BaixadorXML.exe.old caso "
            "precise voltar.\n\n"
            "Se alguma coisa falhar, o log fica em:\n"
            "%TEMP%\\baixador_atualizacao.log",
        )
        # Fecha para liberar o arquivo: o instalador (o proprio EXE novo)
        # espera este processo terminar antes de trocar o arquivo.
        try:
            if self.log_fh:
                self.log_fh.close()
        except Exception:
            pass
        try:
            self.raiz.destroy()
        except Exception:
            pass
        os._exit(0)

    def _verificar_atualizacao_silenciosa(self) -> None:
        """Chamado na abertura do painel, respeitando o intervalo do config."""
        if updater is None or not self.atu_auto_var.get():
            return
        if not self._ler_repo():
            return
        try:
            horas = int(getattr(self.cfg, "atualizacao_intervalo_horas", 24) or 24)
        except Exception:
            horas = 24
        marco_path = bx.LOG_DIR / "ultima_verificacao_atualizacao.txt"
        try:
            if marco_path.exists():
                quando = float(marco_path.read_text(encoding="utf-8").strip() or 0)
                if time.time() - quando < max(1, horas) * 3600:
                    return
        except Exception:
            pass
        self._verificar_atualizacao(silencioso=True)
        try:
            marco_path.parent.mkdir(parents=True, exist_ok=True)
            marco_path.write_text(str(time.time()), encoding="utf-8")
        except OSError:
            pass

    def _diagnostico(self) -> None:
        """Gera o pacote de diagnostico sem iniciar um processamento."""
        try:
            env = os.environ.copy()
            env["PYTHONUTF8"] = "1"
            env["PYTHONIOENCODING"] = "utf-8"
            flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
            if getattr(sys, "frozen", False):
                comando = [sys.executable, "--diagnostico"]
            else:
                comando = [
                    sys.executable, "-u",
                    str(APP_DIR / "baixar_xml.py"), "--diagnostico",
                ]
            r = subprocess.run(
                comando, cwd=str(APP_DIR), capture_output=True, text=True,
                encoding="utf-8", errors="replace", env=env,
                creationflags=flags, timeout=180,
            )
            texto = (r.stdout or "") + (r.stderr or "")
            caminho = ""
            for linha in reversed(texto.splitlines()):
                if "Pacote de diagnostico:" in linha and ".zip" in linha:
                    caminho = linha.split("Pacote de diagnostico:")[-1].strip()
                    break
            alvo = Path(caminho) if caminho else None
            if alvo is not None and alvo.exists():
                messagebox.showinfo(
                    "Diagnóstico",
                    f"Pacote criado:\n{alvo}\n\nEnvie esse ZIP para o suporte.",
                )
                try:
                    os.startfile(str(alvo.parent))
                except OSError:
                    pass
            else:
                messagebox.showerror(
                    "Diagnóstico",
                    "Não consegui gerar o pacote.\n\n" + texto[-1500:],
                )
        except Exception as exc:
            messagebox.showerror("Diagnóstico", f"Falha ao gerar o pacote:\n{exc}")

    def _limpar_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")


def _criar_janela():
    """Cria a janela com ttkbootstrap (fallback para Tk puro)."""
    if tb is None:
        janela = tk.Tk()
        try:
            ttk.Style(janela).theme_use("vista")
        except tk.TclError:
            pass
        return janela
    return tb.Window(themename=TEMA)


def main() -> int:
    if tb is None:
        raiz = tk.Tk()
        raiz.withdraw()
        messagebox.showerror(
            "Baixador XML",
            "Falta a dependência ttkbootstrap.\n\n"
            "Instale com:\n    pip install ttkbootstrap\n\n"
            "Depois abra o painel de novo.",
        )
        raiz.destroy()
        return 1
    raiz = _criar_janela()
    painel = Painel(raiz)
    if "--self-test" in sys.argv:
        raiz.after(900, raiz.destroy)
    if "--self-test-run" in sys.argv:
        raiz.after(600, lambda: painel._rodar(["--exportar", "ultimo"], "teste exportar"))
        raiz.after(6500, raiz.destroy)
    if "--self-test-focus" in sys.argv:
        painel.status_path = bx.LOG_DIR / "teste_foco.json"
        try:
            painel.status_path.write_text(
                json.dumps({"estado": "salvando",
                            "texto": "teste de foco: painel em primeiro plano"},
                           ensure_ascii=False),
                encoding="utf-8",
            )
        except OSError:
            pass
        raiz.after(700, painel._poll_status)
        raiz.after(3500, raiz.destroy)
    raiz.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())
