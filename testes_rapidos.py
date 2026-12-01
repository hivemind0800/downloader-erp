# -*- coding: utf-8 -*-
"""Testes rapidos das mudancas (nao tocam no ERP nem em dados reais).

Rode na pasta do projeto:  python testes_rapidos.py
"""
from __future__ import annotations

import json
import sys
import tempfile
import types
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

falhas = []


def checar(nome, condicao, detalhe=""):
    if condicao:
        print(f"OK   {nome}")
    else:
        print(f"FALHA {nome} {detalhe}")
        falhas.append(nome)


# ---------------------------------------------------------------- versao
import versao as v

checar("versao_tupla simples", v.versao_tupla("1.6.0") == (1, 6, 0))
checar("versao_tupla com v", v.versao_tupla("v1.7.2") == (1, 7, 2))
checar("versao_tupla preenche", v.versao_tupla("2.1") == (2, 1, 0))
checar("versao nova", v.eh_mais_nova("1.6.1", "1.6.0") is True)
checar("versao igual", v.eh_mais_nova("1.6.0", "1.6.0") is False)
checar("versao antiga", v.eh_mais_nova("1.5.9", "1.6.0") is False)
checar("versao 4 partes", v.eh_mais_nova("1.6.0.1", "1.6.0") is True)

# ------------------------------------------------------------ atualizacao
import atualizacao as atu

checar(
    "repo oficial fixo",
    atu.repositorio_oficial() == "hivemind0800/downloader-erp",
    atu.repositorio_oficial(),
)
checar(
    "repo ignora config",
    atu.normalizar_repo(atu.repositorio_oficial()) == "hivemind0800/downloader-erp",
)
checar(
    "normalizar_repo url",
    atu.normalizar_repo("https://github.com/dono/repo") == "dono/repo",
)
checar(
    "normalizar_repo git",
    atu.normalizar_repo("git@github.com:dono/repo.git") == "dono/repo",
)
checar(
    "normalizar_repo .git",
    atu.normalizar_repo("dono/repo.git") == "dono/repo",
)
release = atu._montar_release({
    "tag_name": "v9.9.9",
    "body": "notas",
    "html_url": "https://github.com/d/releases/v9.9.9",
    "assets": [
        {"name": "outro.zip", "browser_download_url": "http://x/z.zip", "size": 5},
        {"name": "BaixadorXML.exe",
         "browser_download_url": "http://x/exe", "size": 1234},
    ],
})
checar("montar release versao", release.versao == "9.9.9")
checar("montar release exe", release.url_exe == "http://x/exe")
checar("montar release tamanho", release.tamanho == 1234)
checar("release tem nova", release.tem_nova is True)

# -------------------------------------------------------------- progresso
import baixar_xml as bx

tmp = Path(tempfile.mkdtemp(prefix="baixador_teste_"))
bx.PAINEL_STATUS_PATH = str(tmp / "status.json")
bx.sinal_progresso(total=10, concluidos=3, abas=[{"aba": 1, "fase": "salvando"}])
dados = json.loads((tmp / "status.json").read_text(encoding="utf-8"))
prog = dados.get("progresso") or {}
checar("sinal guarda total", prog.get("total") == 10, str(prog))
checar("sinal guarda concluidos", prog.get("concluidos") == 3)
checar("sinal guarda abas", prog.get("abas") == [{"aba": 1, "fase": "salvando"}])
bx.sinal_progresso(concluidos=4)
dados = json.loads((tmp / "status.json").read_text(encoding="utf-8"))
checar(
    "sinal preserva campos",
    (dados.get("progresso") or {}).get("total") == 10,
    str(dados.get("progresso")),
)
bx.limpar_progresso_painel()
bx.sinal_progresso(total=1)
dados = json.loads((tmp / "status.json").read_text(encoding="utf-8"))
checar(
    "limpar progresso",
    (dados.get("progresso") or {}).get("concluidos") is None,
    str(dados.get("progresso")),
)

# ------------------------------------------------- dia testemunha
class EstadoFake:
    def __init__(self, data):
        self.data = data


estado = EstadoFake({
    "2025-03-18": {"status": "ok", "marcados": 1709},
    "2025-03-14": {"status": "ok", "marcados": 1950},
    "2025-03-19": {"status": "ok", "marcados": 0},
    "2025-04-30": {"status": "ok", "marcados": 100},
})
checar(
    "testemunha mais proxima",
    bx.dia_testemunha(estado, date(2025, 3, 20)) == date(2025, 3, 18),
    str(bx.dia_testemunha(estado, date(2025, 3, 20))),
)
checar(
    "testemunha ignora zero",
    bx.dia_testemunha(estado, date(2025, 3, 19)) == date(2025, 3, 18),
)
checar(
    "testemunha limite de distancia",
    bx.dia_testemunha(estado, date(2025, 4, 20)) == date(2025, 4, 30),
)
checar(
    "testemunha sem candidatos",
    bx.dia_testemunha(EstadoFake({}), date(2025, 3, 20)) is None,
)

# provar_erp_responde: ERP "caido" devolve 0 em tudo -> ErroSessaoERP
class ERPZumbi:
    def __init__(self, resposta):
        self.resposta = resposta

    def preencher_filtros(self, form, d, fim=None):
        pass

    def pesquisar(self, form, d=None):
        pass

    def marcar_todos(self, form):
        return self.resposta, "0,00"

    def desmarcar_todos(self, form):
        pass


try:
    bx.provar_erp_responde(
        ERPZumbi(0), bx.Config(), object(), date(2025, 3, 20),
        estado=estado,
    )
    checar("ERP zumbi detectado", False, "nao levantou ErroSessaoERP")
except bx.ErroSessaoERP:
    checar("ERP zumbi detectado", True)
except Exception as exc:
    checar("ERP zumbi detectado", False, f"excecao errada: {exc!r}")

try:
    bx.provar_erp_responde(
        ERPZumbi(1709), bx.Config(), object(), date(2025, 3, 20),
        estado=estado,
    )
    checar("ERP vivo aceito", True)
except Exception as exc:
    checar("ERP vivo aceito", False, f"levantou {exc!r}")

# sem testemunha nao bloqueia
try:
    bx.provar_erp_responde(
        ERPZumbi(0), bx.Config(), object(), date(2025, 3, 20),
        estado=EstadoFake({}),
    )
    checar("sem testemunha nao bloqueia", True)
except Exception as exc:
    checar("sem testemunha nao bloqueia", False, f"levantou {exc!r}")

# ---------------------------------- timeout transitorio x sessao morta
# 01/12/2026: o ERP soltou SuperChannelTimeoutException e seguiu gravando; o
# programa tratava como sessao morta e abortava blocos que estavam indo bem.
for linha, rotulo, fatal_esperado in (
    ("RequestExceptionEventArgs", "aviso generico de canal", False),
    ("SuperChannelTimeoutException: SuperChannel timeout", "timeout", False),
    ("SuperChannelException: No connection available", "canal sem conexao", True),
    ("System.Exception: Session could not be found.", "sessao morta", True),
    ("SalvarDanfeXml|571|atualizando grid...", "linha normal", False),
):
    nl = bx.norm_text(linha)
    checar(
        f"classificacao de conexao: {rotulo}",
        bx.erro_sessao_sem_timeout(nl) is fatal_esperado,
        f"fatal={bx.erro_sessao_sem_timeout(nl)} esperado={fatal_esperado}",
    )

checar(
    "timeout e transitorio",
    bx.erro_conexao_transitoria(
        bx.norm_text("SuperChannelTimeoutException: SuperChannel timeout")
    ) is True,
)
checar(
    "sessao morta nao e transitoria",
    bx.erro_conexao_transitoria(
        bx.norm_text("Session could not be found")
    ) is False,
)
checar(
    "limites de timeout definidos",
    bx.Pista._MAX_TIMEOUTS_SEGUIDOS >= 1
    and bx.Pista._LIMITE_TIMEOUT_ESPERA >= 300,
    f"{bx.Pista._MAX_TIMEOUTS_SEGUIDOS} / {bx.Pista._LIMITE_TIMEOUT_ESPERA}s",
)

# ------------------------------------------ dia pendente nao vira falha
TRAB_DIR = Path(tempfile.mkdtemp(prefix="baixador_trab_"))
bx.TRABALHOS_DIR = TRAB_DIR
bx.MANIFESTOS_DIR = tmp / "manifestos"
bx.MANIFESTOS_DIR.mkdir(parents=True, exist_ok=True)

trab_pend = bx.Trabalho(TRAB_DIR / "trabalho_pend.json")
trab_pend.data = {
    "versao": 1, "base": "teste", "inicio": "2025-03-01", "fim": "2025-03-31",
    "pasta_xml": str(tmp / "acervo"),
    "dias": {
        "2025-03-01": {"status": bx.Trabalho.STATUS_OK},
        "2025-03-02": {"status": bx.Trabalho.STATUS_PENDENTE},
        "2025-03-03": {"status": bx.Trabalho.STATUS_SEM},
    },
}
checar(
    "rodada interrompida nao marca OK como pendente",
    bx._dia_ainda_pendente(trab_pend, date(2025, 3, 1)) is False,
)
checar(
    "rodada interrompida mantem PENDENTE",
    bx._dia_ainda_pendente(trab_pend, date(2025, 3, 2)) is True,
)
checar(
    "rodada interrompida nao mexe em SEM REGISTROS",
    bx._dia_ainda_pendente(trab_pend, date(2025, 3, 3)) is False,
)
checar(
    "sem trabalho nao marca nada",
    bx._dia_ainda_pendente(None, date(2025, 3, 2)) is False,
)

trab = bx.Trabalho(TRAB_DIR / "trabalho_teste.json")
trab.data = {
    "versao": 1,
    "base": "teste",
    "inicio": "2025-03-01",
    "fim": "2025-03-31",
    "pasta_xml": str(tmp / "acervo"),
    "dias": {
        "2025-03-20": {"status": bx.Trabalho.STATUS_SEM, "registros": 0},
        "2025-03-21": {"status": bx.Trabalho.STATUS_SEM, "registros": 0},
        "2025-03-22": {"status": bx.Trabalho.STATUS_OK, "registros": 10},
    },
}
trab._salvar_json()

man = bx.Manifesto("teste", date(2025, 3, 20), "Confirmado")
man.data["marcados"] = 5
man.adicionar(["NOVO POSTO/2025/marco/NFCe/x.xml"], 5, 1)
man._salvar()

cfg = bx.Config()
cfg.base = "teste"
cfg.pasta_xml = tmp / "acervo"

suspeitas = bx.detectar_sem_registros_suspeitos(
    trab, cfg, None, verificar_acervo=False
)
checar(
    "suspeito por manifesto",
    len(suspeitas) == 1 and suspeitas[0].data == "2025-03-20",
    str([(s.data, s.motivo) for s in suspeitas]),
)
n = bx.reabrir_suspeitos(trab, suspeitas, None)
checar("reabrir conta", n == 1)
recarregado = bx.Trabalho(trab.json_path)
checar(
    "reabrir volta para pendente",
    recarregado.data["dias"]["2025-03-20"]["status"] == bx.Trabalho.STATUS_PENDENTE,
    recarregado.data["dias"]["2025-03-20"]["status"],
)
checar(
    "reabrir nao mexe no dia OK",
    recarregado.data["dias"]["2025-03-22"]["status"] == bx.Trabalho.STATUS_OK,
)
checar(
    "reabrir nao mexe no sem registro limpo",
    recarregado.data["dias"]["2025-03-21"]["status"] == bx.Trabalho.STATUS_SEM,
)

# ------------------------------------------- config grava novos campos
cfg2 = bx.Config()
cfg2.base = "teste2"
cfg2.tentativas_reconexao = 3
caminho_cfg = tmp / "config.json"
bx.CONFIG_PATH = caminho_cfg
cfg2.save()
salvo = json.loads(caminho_cfg.read_text(encoding="utf-8"))
checar("config NAO grava repo (fixo no programa)",
       "atualizacao_repo" not in salvo, str(salvo.get("atualizacao_repo")))
checar("config grava reconexao", salvo.get("tentativas_reconexao") == 3)
lido = bx.Config.load()
checar("config le canal", lido.atualizacao_canal in ("estavel", "pre"))

# ------------------------------------------- plano de reconferencia unificado
trab_rec = bx.Trabalho(TRAB_DIR / "trabalho_reconf.json")
trab_rec.data = {
    "versao": 1,
    "base": "teste",
    "inicio": "2025-03-01",
    "fim": "2025-03-31",
    "pasta_xml": str(tmp / "acervo"),
    "dias": {
        "2025-03-20": {"status": bx.Trabalho.STATUS_SEM, "registros": 0},
        "2025-03-21": {"status": bx.Trabalho.STATUS_OK, "registros": 10},
        "2025-03-22": {"status": bx.Trabalho.STATUS_FALHA, "registros": 1875},
        "2025-03-23": {"status": bx.Trabalho.STATUS_PENDENTE},
    },
}
trab_rec._salvar_json()
man2 = bx.Manifesto("teste", date(2025, 3, 22), "Confirmado")
man2.data["marcados"] = 1875
man2.adicionar(["NOVO POSTO/2025/marco/NFCe/y.xml"], 1875, 1)
man2._salvar()

plano = bx.plano_reconferencia(trab_rec, cfg, None, verificar_acervo=False)
checar("plano inclui SEM REGISTROS", date(2025, 3, 20) in plano.dias, str(plano.dias))
checar(
    "plano inclui FALHA com prova",
    date(2025, 3, 22) in plano.dias,
    str([bx.fmt_date(d) for d in plano.dias]),
)
checar("plano nao inclui OK", date(2025, 3, 21) not in plano.dias)
checar("plano nao inclui PENDENTE", date(2025, 3, 23) not in plano.dias)
checar("plano conta falhas", plano.falhas == 1, str(plano.falhas))
checar("plano conta sem registros", plano.sem_registros == 1, str(plano.sem_registros))
checar(
    "plano tem motivo do dia",
    "1875" in plano.motivo(date(2025, 3, 22)),
    plano.motivo(date(2025, 3, 22)),
)
checar("plano dias ordenados", plano.dias == sorted(plano.dias))

# base do CONFIG diferente da base do trabalho: os manifestos do trabalho tem
# que ser encontrados do mesmo jeito (bug: procurava pela base do config e o
# dia FALHA com manifestos ficava de fora)
cfg_errada = bx.Config()
cfg_errada.base = "outra_base"
cfg_errada.pasta_xml = tmp / "acervo"
plano2 = bx.plano_reconferencia(
    trab_rec, cfg_errada, None, verificar_acervo=False
)
checar(
    "plano usa a base do trabalho, nao a do config",
    date(2025, 3, 22) in plano2.dias,
    str([bx.fmt_date(d) for d in plano2.dias]),
)

# ---------------------------------------------------- instalador nativo
base_inst = tmp / "Pasta Ação Baixador"
base_inst.mkdir(parents=True, exist_ok=True)
alvo = base_inst / "BaixadorXML.exe"
novo = base_inst / "novo.exe"
alvo.write_text("ANTIGO", encoding="utf-8")
novo.write_text("NOVO", encoding="utf-8")
# pid 0 = nao espera ninguem; reabrir=False para nao abrir nada no teste
rc = atu.executar_instalacao(0, alvo, origem=novo, reabrir=False)
checar("instalador copia o novo", rc == 0 and alvo.read_text(encoding="utf-8") == "NOVO",
       f"rc={rc} conteudo={alvo.read_text(encoding='utf-8')!r}")
checar("instalador nao deixa .old", not alvo.with_suffix(".exe.old").exists())
checar(
    "instalador aceita caminho acentuado",
    alvo.read_text(encoding="utf-8") == "NOVO",
)
checar("esperar_processo pid inexistente", atu.esperar_processo(999999, timeout=1) is True)

# ------------------------------------- sem funcoes duplicadas no modulo
# (uma `def aplicar` antiga sobrescrevia a nova e chamava _script_troca, que
#  nao existia mais -> "name '_script_troca' is not defined" no painel)
import ast
import collections

for arquivo in ("atualizacao.py", "painel.py", "baixar_xml.py", "binario.py"):
    caminho = Path(__file__).resolve().parent / arquivo
    arvore = ast.parse(caminho.read_text(encoding="utf-8"))
    nomes = [
        n.name for n in arvore.body
        if isinstance(n, (ast.FunctionDef, ast.ClassDef))
    ]
    repetidos = [n for n, c in collections.Counter(nomes).items() if c > 1]
    checar(f"sem funcoes duplicadas em {arquivo}", not repetidos, str(repetidos))

checar(
    "aplicar() usa o instalador (nao .bat)",
    "_script_troca" not in Path(__file__).resolve().parent.joinpath(
        "atualizacao.py"
    ).read_text(encoding="utf-8"),
)
checar(
    "aplicar() trata elevacao/UAC",
    hasattr(atu, "_shell_executar") and hasattr(atu, "_esta_elevado"),
)

print()
if falhas:
    print(f"{len(falhas)} TESTE(S) FALHARAM: {', '.join(falhas)}")
    sys.exit(1)
print("Todos os testes passaram.")
