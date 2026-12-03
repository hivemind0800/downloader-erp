# Baixador de XML do ERP — arquivo de trabalho por período

Automatiza o **Processamento de DF-e em Lote** do Adaptive Business e registra tudo em um
**arquivo de trabalho JSON**, um por base/período. A planilha foi **desativada**: o JSON é a
fonte de verdade. No final do JSON fica uma exportação mensal pronta para copiar para o Excel.

Para cada dia o trabalho guarda:

- **Registros no ERP** (quantos apareceram em “Registros Marcados”);
- **XMLs baixados** (quantos foram conferidos na pasta);
- **XMLs novos**;
- **diferença** entre baixado e registrado;
- **status** (PENDENTE, OK, FALHA, SEM REGISTROS);
- duração, data/hora e observação.

---

## Requisitos (primeira vez nesta máquina)

Instale o **Python 3.12** (usuário atual) e as dependências:

```bat
winget install --id Python.Python.3.12 --scope user
"%LOCALAPPDATA%\Programs\Python\Python312\python.exe" -m pip install uiautomation openpyxl ttkbootstrap
```

Depois **feche e abra o terminal** para o comando `python` funcionar. Confira com:

```bat
python --version
```

Se aparecer a mensagem da Microsoft Store em vez da versão, abra
**Configurações > Aplicativos > Configurações avançadas do aplicativo > Aliases de execução do aplicativo**
e desative os aliases `python.exe` e `python3.exe`.

## Antes de rodar

- Deixe o ERP **aberto e logado** na base correta. Não precisa abrir a tela do processamento:
  o script usa **Ctrl+L** → **Selecione um Programa** → pesquisa **Processamento de DF-e em Lote**.
  Esse caminho ficou rápido (~2 s): antes o programa varria a árvore inteira do ERP para achar a
  tela, o que custava ~0,5 s por consulta e dava a impressão de "estar pensando".
- Execute o **`executar.bat`** e aceite o UAC: o ERP roda elevado e a automação precisa do mesmo
  nível para enxergar os controles.
- **Não abra nem feche abas do Processamento** durante a execução. O script usa `abas`
  (padrão **5**) e alterna entre elas; se você já tinha abas abertas, ele aproveita e limpa a
  pesquisa delas.
- **Feche o arquivo de trabalho no editor/Excel** durante a execução (o JSON é regravado a cada dia).
- **Não use o mouse/teclado enquanto a automação estiver rodando.**
- Durante o download, o console volta para a frente e o título mostra o progresso
  (`Salvando 1234... | 206 arquivos`). **Não digite nele**: o ERP volta ao foco sozinho
  quando o script precisa clicar.
- O computador precisa estar **desbloqueado** e com espaço em disco.

## Como rodar

Duplo clique em **`painel.bat`** (interface) ou em **`executar.bat`** (menu no console). Os dois
usam o **`baixar_xml.py` atualizado**. O **`BaixadorXML.exe`** é um build separado: se você o usa,
rode **`build_exe.bat`** para embutir as mudanças (F12, tratamento de diálogos etc.).

Menu:

```
1 - Criar/abrir trabalho de um PERIODO
2 - CONTINUAR um trabalho existente
3 - Exportar linhas mensais (1 linha por mes)
4 - Baixar uma data especifica (sem trabalho)
5 - Testar sem salvar
6 - Gerar pacote de diagnostico (suporte)
7 - Conferir acervo (auditoria, somente leitura)
8 - RETENTAR os dias em FALHA de um trabalho
9 - CONTAR XMLs do acervo por data de emissao (bater com o trabalho)
10 - CONFERIR no ERP os registros do periodo (bater com o trabalho)
0 - Sair
```

Para rodar em horário de expediente, use o **modo trabalho** (`--modo-trabalho` ou o bloco em
destaque no painel): o robô devolve o computador enquanto o ERP salva e avisa **1 minuto antes**
de precisar do mouse, com **Prorrogar**. Veja
[Modo trabalho](#modo-trabalho-usar-o-computador-enquanto-baixa).

## Abortar o processamento — F12

Com o script rodando, pressione **F12** a qualquer momento. É um atalho **global**: funciona
mesmo com o ERP em foco.

O que acontece:

- para de iniciar novos dias;
- tenta clicar em **Abortar Processamento** nas abas que estão salvando;
- marca o dia como **ABORTADO** no JSON e mantém o staging/manifesto para retomar;
- fecha as abas que o script abriu e encerra com a mensagem
  `*** PROCESSAMENTO ABORTADO PELO OPERADOR ***`.

No log aparecem `Pressione F12...`, `F12 pressionado...` e `Processamento abortado`.
O botão **Parar** do painel faz o mesmo. Para trocar a tecla, use `"atalho_abortar": "F11"`
(F10, F11, F12, ESC ou PAUSE). Se outro programa já usa F12, o script tem um modo alternativo
de leitura global; se ainda houver conflito, troque a tecla.

Depois de abortar, use **Continuar** (opção 2 ou o painel): os dias ABORTADOS/PENDENTES são
retomados e o staging é aproveitado.

## Painel (interface)

Duplo clique em **`painel.bat`** (pede UAC). A janela usa **ttkbootstrap** com o tema claro
`flatly` (para o escuro, troque `TEMA = "flatly"` por `TEMA = "darkly"` no topo do `painel.py`)
e é dividida em duas abas:

**Topo (sempre visível)**: o campo **Instância** — a empresa/banco que aparece no título do ERP
(a antiga **Base**) — fica no cabeçalho, fora das abas, para conferir/trocar sem abrir
Configurações. Abaixo dele aparece a **pasta do download** em uso. Ao trocar a instância, a pasta
acompanha o nome (`Documentos\<instância>`, ex.: `Documentos\postocasarao`) **enquanto você não
tiver escolhido outra pasta** em Configurações; depois disso, a pasta escolhida é respeitada. A
troca de nome não move nem renomeia nenhuma pasta: o acervo que já existe continua onde está.

**Empresa (filial)**: cada instância do Adaptive Business pode ter várias empresas (matriz e
filiais), e a lista muda de instância para instância. No cabeçalho, clique em **Identificar
empresas** — o programa abre a tela do Processamento no ERP, lê a lista do combo **Empresa** e
devolve no combo do painel (código, nome e CNPJ). Escolha a empresa e rode normalmente;
**"Todas as empresas"** mantém o comportamento antigo (instância inteira).

- O download é feito **empresa por empresa**: trabalho, manifesto e staging ganham o sufixo do
  código (`trabalho_postosvilar_..._emp001.json`, `postosvilar_emp001_2026-01-01.json`,
  `_tmp_baixador\2026-01-01_emp001`). Assim a conferência e o retry não misturam acervos.
- Ao escolher um trabalho na lista, o painel ajusta o combo para a empresa gravada nele.
- Se o botão não achar o campo Empresa (ERP mudou a tela), ainda dá para usar o console:
  `--listar-empresas` mostra a lista e `--empresa 001` seleciona sem o painel.

**Como a lista é lida (e por que usa OCR)**: o Adaptive Business desenha a lista de empresas num
painel WinForms que **não expõe o texto dos itens** para o UI Automation (a árvore para num
`PaneControl` vazio — confirmado no ERP real). Por isso a leitura é feita por **captura de tela +
OCR**, pulando de tela em tela pela **barra de rolagem** do próprio popup. Medido no ERP real:

- base `postosvilar` — 4 empresas, todas lidas corretamente;
- base `postosuniao` — **19 empresas**, todas lidas, sem duplicatas, estável em várias execuções.

A lista também expõe uma `ScrollBarControl` de verdade, com um `ThumbControl` que mostra a
**posição exata**. Em vez de girar a roda do mouse uma vez por linha (~0,9 s cada), o programa
arrasta o thumb direto para a posição desejada: a leitura cai de ~12 s para ~6 s e o número de
capturas/OCR cai de 6 para 5. Sem essa barra (versões antigas do ERP), volta para a roda do mouse.

O OCR roda **uma vez por captura** (não uma vez por linha) e **sem abrir janela de console**
(`CREATE_NO_WINDOW`), para não piscar telas pretas durante a leitura. As linhas do formulário que
aparecem atrás da lista (datas, "Modelo de Doc. Fiscal"…) são descartadas por um filtro.

**Selecionar a empresa**: o combo **filtra a lista enquanto se escreve** o nome. É assim que a
seleção é feita agora — escreve o nome da empresa no campo, o ERP deixa só as linhas que casam e o
`Enter` aplica. Não precisa rolar nem ler a tela: cai de até ~12 s para ~1,8 s por empresa, e
funciona para qualquer empresa da lista (inclusive as que exigem rolagem). A escolha é **confirmada
pelo valor do campo** antes de seguir; se o nome não casar com nenhuma empresa, o campo não muda e o
programa cai no caminho antigo (encontrar a linha na lista) antes de desistir. Ao final, se nada
funcionar, o painel **avisa** e pede para selecionar manualmente, em vez de escolher a empresa errada.

**Aba Execução**

A tela segue a ordem "**criar novo em cima, trabalho embaixo**", com as ações do trabalho na
mesma linha do seletor:

- **Criar Novo Trabalho** (topo): de/até, **Empresa deste trabalho**, **Identificar empresas** e o
  botão **Criar Novo Trabalho**. Este botão **sempre cria um arquivo novo** para o período (mesmo que
  já exista outro igual) — não continua nada. Para retomar um trabalho existente, use **Continuar**
  no bloco de baixo.
  A **Empresa deste trabalho** é o **único** seletor de empresa do painel (antes havia outro no topo,
  redundante). **"Todas as empresas"** equivale a **não selecionar nenhuma empresa no ERP**. O botão
  **Identificar empresas** fica ao lado, lendo a lista direto do ERP.
  Os campos de data têm **calendário** (clique no ícone de calendário, ou seta para baixo) e aceitam
  **vários formatos digitados**: `01/01/2021`, `01-01-2021`, `01.01.2021` e `01012021` (também
  `hoje`, `ontem`). O texto é normalizado para `dd/mm/aaaa` ao sair do campo, e uma data impossível
  (ex.: `32/01/2021`) fica marcada em vermelho.
  No calendário: **clique no título** (“Março 2021”) para abrir a **lista de meses do ano** e
  pular de ano/mês rápido; **setas simples** andam um mês e **setas duplas** um ano. Clicar
  **fora** do calendário (ou `Esc`) fecha sem alterar a data.
- **Trabalho**: escolha o JSON no combo e, ao lado, ficam as ações:
  - **Continuar** (botão verde, em destaque) — retoma os dias PENDENTE/FALHA do trabalho escolhido;
  - **↻ Atualizar** (ícone) — recarrega a lista de trabalhos;
  - **📊 Exportar** (ícone) — gera o CSV mensal do trabalho escolhido, sem abrir o ERP;
  - **⟳ Retentar falhas** (ícone) — refaz só os dias em **FALHA** (não toca nos pendentes e não
    audita os OK);
  - **🔍 Reconferir dias** (ícone) — refaz no ERP os dias marcados como **SEM REGISTROS** e os dias
    em **FALHA** que têm prova de registros (XML no acervo, manifesto ou staging). Lista os dias com
    o motivo de cada um antes de começar; nada é apagado.
  - **✎ Editar** (ícone) — abre o menu do trabalho:
    - **Empresa do trabalho…** — troca a empresa do trabalho já existente. Serve para o caso de ter
      começado com **todas as empresas** e querer continuar com só uma: as próximas rodadas passam a
      baixar apenas essa empresa. **Os dias já baixados não são apagados** e o histórico da edição
      fica gravado no próprio arquivo. A lista mostra todas as empresas identificadas, mais a opção
      **Todas as empresas** (que no ERP é o mesmo que não selecionar nenhuma);
    - **Renomear arquivo pela empresa** — ajusta o nome do arquivo para refletir a empresa atual
      (por exemplo, tirar de `postosvilar_2026-...` para `postosvilar_POSTO_VILAR_2026-...`);
    - **Ver resumo** — mostra instância, empresa, período, contagem e as últimas edições.
  - Os três primeiros botões de ação ficam **desabilitados enquanto não houver trabalho
    selecionado** (sem trabalho não há o que continuar) e são habilitados ao escolher um JSON.
  - Abaixo do combo ficam o resumo (Instância, Empresa, período, arquivo), a barra de progresso, os
    badges, **Validar antes de continuar**, **Manter painel em foco** e **Parar / Abortar**.
- **Progresso**: barra com a porcentagem concluída e badges Total, OK, Pendentes, Falhas,
  Abortados e Sem Registros — todos alimentados pela mesma contagem de `Trabalho.contagem()`.

**Aba Configurações e Ferramentas**

- **Configuração**: abas, lote, **Baixar em** (dia a dia / 7 / 15 / mês),
  **Gerar log detalhado** e pasta XML (com **Procurar** e **Usar pasta da instância**, que volta
  para `Documentos\<instância>`); **Salvar Configuração** e a estimativa de tempo. A **Instância**
  agora fica no topo da janela, sempre visível.
- **Ferramentas de manutenção**: **Testar automação** (não salva XML; só marca e desmarca),
  **Validar trabalho**, **Conferir no ERP**, **Contar acervo**, **Diagnóstico**,
  **Abrir pasta XML**, **Abrir logs**, **Avançado (config.json)** e **Ajuda** (o texto completo
  que antes ficava no topo da janela).
  **Contar acervo** conta os XMLs do disco pela data de emissão; **Conferir no ERP** pergunta ao
  sistema quantos registros existem em cada dia. As duas são somente leitura.
- **Gerar log detalhado**: desligado (padrão) o arquivo recebe só **avisos, erros e o resumo da
  rodada** (e pode nem ser criado quando a rodada termina limpa). Ligado, grava todos os detalhes
  em `logs/automacao_AAAAMMDD.log`. O log do painel segue a mesma regra; a janela continua
  mostrando o andamento normal.
- **Baixar em**: escolhe o tamanho do bloco de download (veja
  [Download em blocos](#download-em-blocos-7-15-ou-mês)).
- **Validar antes de continuar** (aba Execução): se marcado (padrão), valida os dias já OK antes
  de continuar; se desmarcado, continua sem validar (equivale a `--sem-conferir`). No aviso de
  bloqueio também dá para confirmar “continuar sem validar desta vez”.

**Log** fixo na parte de baixo, visível nas duas abas: fundo escuro, `Consolas`, rolagem e cores
por nível (`[OK]` verde, `[AVISO]` amarelo, `[ERRO]` vermelho) com **Limpar log**.

- **Durante a execução**, os campos de texto, as caixas de seleção e os demais botões ficam
  bloqueados/ocultos: só o **Parar** continua na tela. Ao terminar, tudo volta ao normal.
- **Manter painel em foco**: traz a janela para a frente enquanto o ERP está salvando;
  o ERP volta ao foco sozinho quando precisa clicar. Desmarque se não quiser.
- **Modo trabalho** (ícone de boneco na mesa, no **topo da janela**, ao lado da Ajuda): clique
  liga, clique de novo desliga. Fica **azul quando ligado** e cinza quando desligado; a dica ao
  passar o mouse explica o estado e o que o próximo clique faz. Ligado, deixa você usar o
  computador enquanto o ERP salva e avisa **1 minuto antes** de o robô precisar do mouse, com opção
  de **Prorrogar**. O tempo do aviso fica em **Configurações → “Modo trabalho — aviso antes de usar
  o PC”**. Detalhes na seção
  [Modo trabalho](#modo-trabalho-usar-o-computador-enquanto-baixa).

A planilha foi **desativada** no painel: o trabalho JSON é a fonte de verdade. Não há mais
campo de planilha nem “Refazer planilha”.

Antes de **Continuar Trabalho** ou **Criar Novo Trabalho**, o painel mostra um resumo do que vai
fazer (instância, empresa, período, pendentes, abas, lote) e os avisos: ERP aberto/logado, não
mexer no mouse/teclado, staging/retomada. O botão **Validar trabalho** valida somente o JSON
escolhido antes; a continuação também valida os dias já OK se a caixa **Validar antes de
continuar** estiver marcada. Se a validação bloquear, o painel pergunta se quer continuar **sem
validar** naquela rodada. Cada campo e botão tem uma dica ao passar o mouse; o botão **Ajuda**
mostra o guia completo, inclusive os parâmetros de diagnóstico e validação.

**Novo trabalho / outra instância:** trabalho é um JSON por **instância + empresa + período**.
Para começar do zero em outra instância, mude a **Instância** no topo, ajuste o período e clique em
**Criar Novo Trabalho** — este botão **sempre** cria um JSON novo. Para retomar algo já existente,
escolha o JSON na lista e use **Continuar Trabalho**. Ao escolher um trabalho de outra instância, o
painel troca a Instância para a do trabalho.

O processamento roda em um subprocesso elevado e o log aparece na janela. O painel já
abre com **5 abas e lote 0 (todos os pendentes)**. Se fechar durante a execução, ele pergunta
se quer parar; o save no ERP pode continuar e o staging/trabalho retomam na próxima.

## Executável (`BaixadorXML.exe`)

O exe junta o painel e o CLI e **não precisa de Python instalado** para rodar.

- **Onde colocar**: em qualquer pasta (por exemplo, `D:\Downloader`). Ele usa os arquivos **ao lado
  do exe** e guarda tudo o que grava dentro de `dados-baixador/` nessa mesma pasta — não mistura com
  a instalação do Python.
- **Duplo clique**: pede UAC e abre o painel; o console fica escondido.
- **CLI** (terminal como administrador):
  ```bat
  BaixadorXML.exe --continuar --limite 30
  BaixadorXML.exe --config
  BaixadorXML.exe --diagnostico
  BaixadorXML.exe --teste --data 15/07/2026
  ```
  Os mesmos parâmetros do `python baixar_xml.py`: `--base`, `--pasta`, `--situacao`,
  `--situacao-indice`, `--limite`, `--data`, `--trabalho`, `--continuar`, `--de/--ate`,
  `--config`, `--teste`, `--forcar`, `--falhas`, `--reconferir`, `--sem-registros`, `--dias`,
  `--retentativas`, `--contar`, `--erp`, `--diagnostico`, `--conferir`, `--todos`,
  `--sem-conferir`, `--modo-trabalho`, `--sem-modo-trabalho`, `--aviso-segundos`.
- **Regerar o exe** (se mexer no código): duplo clique em **`build_exe.bat`**. Ele instala/atualiza
  o PyInstaller, gera em `dist\BaixadorXML.exe` e copia para esta pasta. O `ocr_dialogo.ps1` vai
  **embutido** no exe; se existir um `ocr_dialogo.ps1` ao lado dele, esse tem prioridade.
  O `ttkbootstrap` (e seus temas) também vai embutido (`--collect-all ttkbootstrap`).
  A versão vem de **`versao.py`** (`VERSAO`) e é gravada no próprio EXE
  (Propriedades → Detalhes → Versão do arquivo).
- O `painel.bat` e o `executar.bat` continuam funcionando para rodar direto pelo Python.
  O painel precisa de `pip install ttkbootstrap` (sem ele, mostra um aviso de como instalar).

### Atualização automática (GitHub Releases)

O repositório é **fixo no programa**: `hivemind0800/downloader-erp` (definido em
`versao.py` → `REPO`). Não é configurável no painel nem no `config.json`, de propósito:
todas as instalações passam a apontar para a mesma fonte de atualização.

O painel consulta as releases e, quando há versão nova, **avisa e pergunta** antes de
atualizar (nunca instala sozinho).

**Publicar uma versão** (fluxo normal):

1. suba `VERSAO` em `versao.py` (ex.: `1.6.1`);
2. rode `build_exe.bat` (gera `dist\BaixadorXML.exe` com a versão carimbada);
3. rode `python publicar_release.py` — ele envia o código, cria a release `v1.6.1` e
   **anexa o EXE automaticamente**.

O token fica em `.github_token` (na pasta do programa, fora do Git) ou na variável
`GITHUB_TOKEN`. Para token fine-grained: **Repository access** inclui o repositório e
**Repository permissions → Contents = Read and write** (só `Read` dá o erro
`403 Resource not accessible by personal access token`). Token classic: escopo `repo`.

Opções do script: `--so-release` (não envia código), `--so-codigo`, `--pre`
(pre-release), `--notas "texto"`, `--exe caminho`.

No painel, **Verificar atualizações** consulta na hora; com *Verificar sozinho ao abrir*
ligado, ele checa no máximo uma vez por dia (`atualizacao_intervalo_horas`).

Como funciona a troca: o EXE novo é baixado para a pasta temporária e **ele mesmo** roda como
instalador (`--aplicar-atualizacao`), espera o programa fechar, troca o `BaixadorXML.exe`
(o antigo fica como `BaixadorXML.exe.old`) e abre a versão nova. Não usa `.bat`, então
caminho com acento/espaço funciona. **Config, trabalhos, manifestos, logs e XMLs não são
tocados.** O log da instalação fica em `%TEMP%\baixador_atualizacao.log`.

## Paralelismo (abas)

O script abre até `abas` (padrão **5**) abas do Processamento e processa **um dia por aba**:

- a **preparação** (ativar aba, datas, pesquisar, marcar, Salvar, seletor de pasta) é feita
  uma aba por vez;
- depois os **saves rodam juntos**;
- cada dia grava em uma pasta de staging própria
  (`pasta_tmp\<data>`, padrão `C:\Users\tiago\Documents\_tmp_baixador\<data>`);
- quando o manifesto fecha, o dia é **mesclado** no acervo final; se não fechar, o staging fica
  para a próxima rodada (o ERP pula os arquivos que já existem);
- o painel (ou o console) mostra a contagem de cada aba no título e no log;
- medido nesta base: 2 abas ~0,95 arq/s (~1,9x); 3 ~1,40 arq/s (~2,8x);
  **5 ~1,85 arq/s (~3,7x)**. Com 5 abas, 30 dias ficam em ~8 h; 120 em ~31 h.
  6+ pode saturar o servidor/banco; teste antes.

`abas: 1` volta ao modo de uma aba (grava direto no acervo, sem staging).

## Modo trabalho (usar o computador enquanto baixa)

Feito para rodar em horário de expediente: o robô só **toma o mouse/teclado** quando precisa
preparar o próximo lote de dias. No resto do tempo — enquanto o ERP está salvando — o computador
é seu.

**Como ligar**: no **topo da janela**, ao lado do botão Ajuda, clique no **ícone de boneco na
mesa** (ficar azul = ligado; cinza = desligado). A escolha é gravada na hora no `config.json`,
então a próxima abertura já vem como você deixou. O tempo de antecedência do aviso fica em
**Configurações → “Modo trabalho — aviso antes de usar o PC”** (1 a 30 minutos). No console, use
`--modo-trabalho` (ou `--sem-modo-trabalho` para desligar uma vez).

**O que acontece**:

1. O robô prepara o lote (até `abas` dias), dispara os saves e **devolve o computador**: aparece um
   aviso verde no canto por **12 segundos** (com bipe) — **“Pode usar o computador”** — e o rodapé
   do painel passa a mostrar o mesmo recado.
2. Enquanto qualquer aba estiver salvando, a fila **espera o lote terminar** (até
   `modo_trabalho_espera_lote`, padrão 900 s = 15 min) em vez de sair preparando o próximo dia.
3. Quando o lote acaba e ainda há dias na fila, aparece o **aviso de 1 minuto** (janela sempre na
   frente, com contagem regressiva real e bipes em 30, 10 e 5 s):
   - **Começar agora** — o robô assume imediatamente;
   - **Prorrogar +N min** — empurra o prazo (padrão 60 s; dá para repetir);
   - **Cancelar rodada** — encerra sem clicar em nada no ERP;
   - fechar a janela no **X** equivale a **Prorrogar**; **F12** cancela a rodada.
4. Se você já estiver com o PC entregue ao robô, o aviso **não se repete** para cada dia do mesmo
   lote — é um aviso por lote.

**Cuidados**:

- Não mexa no mouse/teclado durante o minuto do aviso: o robô começa a clicar no fim da contagem.
- Mexer no ERP manualmente durante o save pode atrapalhar a automação; espere o aviso verde.
- O modo trabalho **não** altera o que é baixado: é só o revezamento do mouse/teclado e a espera
  do lote.

### Aviso flutuante (toast)

Com o modo trabalho ligado, uma **janela pequena (toast)** fica na tela mostrando o que o robô está
fazendo — o dia que está preparando, quanto já baixou, quando devolveu o computador, e a contagem
do modo insistente.

- **Sempre por cima** das outras janelas, mas **transparente** (padrão 0,85; dá para deixar em 0,30).
- **Arrastável**: clique em qualquer ponto e arraste para o canto que preferir. A posição fica
  salva em `dados-baixador/estado.json` e é usada nas próximas execuções.
- As cores mudam com o estado: laranja = preparando, azul = salvando, verde = PC liberado,
  roxo = esperando pelo modo insistente.
- Não rouba o foco e não atrapalha o ERP (o programa ignora a própria janela ao procurar o ERP).

Ligar/desligar e ajustar a opacidade: **Configurações → “Modo trabalho”** → **Aviso flutuante** +
campo de opacidade. No `config.json`: `aviso_flutuante` e `aviso_flutuante_transparencia`.
No console o toast também aparece (o modo trabalho funciona sem o painel).

### 1 — Criar/abrir trabalho de um período

O `config.json` já vem com o seu período:

```json
"periodo_inicio": "01/01/2021",
"periodo_fim": "30/06/2021"
```

A opção 1 pergunta as datas, cria o JSON em `trabalhos/` e já começa o processamento dos dias
**PENDENTES**. Se já existir um trabalho do mesmo período, ela pergunta se quer **continuar** esse
trabalho.

O nome fica assim:

```
trabalhos/postosvilar_POSTO_VILAR_2021-01-01_a_2021-06-30.work
```

**Sobre o arquivo `.work`**: por dentro é um JSON normal (pode abrir no Bloco de Notas ou num editor
se precisar conferir), mas a extensão própria deixa claro que o arquivo é do Baixador — não é para
renomear nem editar à mão. O nome traz **instância + nome da empresa + período**, sem o prefixo
"trabalho_" (o arquivo já é um trabalho) e **sem data/hora de criação**. Quando já existe um arquivo
com esse nome, entra um número no fim (`..._2.work`, `..._3.work`).

**Trabalhos antigos**: os arquivos `.json` criados antes desta versão são **migrados
automaticamente** na primeira vez que o painel abre (ou que o trabalho é usado no console). O
conteúdo é preservado; o arquivo é renomeado para o padrão novo e o original fica como
`*.json.bak` ao lado, por segurança.

Cada dia é uma entrada. Exemplo:

```json
"2021-01-01": {
  "status": "OK",
  "registros": 413,
  "baixados": 413,
  "novos": 413,
  "duracao": 754,
  "mensagem": "413 registros no ERP, 413 XMLs no manifesto",
  "atualizado_em": "2026-11-16T12:41:08"
},
"2021-01-02": {
  "status": "PENDENTE",
  "registros": 0,
  "baixados": 0,
  ...
}
```

### 2 — Continuar um trabalho existente

Lista os trabalhos de `trabalhos/`, mostra o resumo de cada um e pergunta qual continuar.
Ele processa somente os dias **PENDENTE** e **FALHA**, em ordem. Para apontar direto para um
trabalho:

```bat
python baixar_xml.py --trabalho trabalhos\trabalho_redenovoposto_2021-01-01_a_2021-06-30.json --limite 5
python baixar_xml.py --continuar --limite 5
```

`--limite 0` processa todos os dias que faltam (pode levar muitas horas).

### 3 — Exportar as linhas mensais

No **final do JSON** fica a chave `exportacao_mensal`, com **uma linha por mês** e os dias 1 a 31:

```json
"exportacao_mensal": [
  "2021-01;FALHA;567;;;;;;;;;;;SEM REGISTROS;;;;;;;;",
  "2021-02;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;"
]
```

- O primeiro campo é `AAAA-MM`.
- Depois vêm os dias 1, 2, 3, ..., 31, separados por `;`.
- Dias **OK / JÁ NA PLANILHA** saem com o número de registros.
- Dias **FALHA**, **ABORTADO** e **SEM REGISTROS** saem com esse texto, para a planilha
  mostrar o que aconteceu em vez de deixar a célula vazia.
- Dias **PENDENTE** (ainda não processados) continuam em branco.

A opção 3 também gera um CSV com cabeçalho, fácil de abrir no Excel:

```
Mes;1;2;3;...;31
2021-01;FALHA;567;;;;;;;;;;;SEM REGISTROS;;;;;;;;...
```

Para copiar no Excel: abra o CSV, selecione a linha do mês e cole a partir da coluna do dia 1.

## Download em blocos (7, 15 ou mês)

No modo **Dia a dia** (padrão) cada dia é uma pesquisa + um save no ERP. Nos modos **7 em 7**,
**15 em 15** e **Mês a mês** (aba **Configurações → Baixar em**, `bloco_modo` no `config.json` ou
`--bloco` no console) o robô junta os dias pendentes consecutivos e faz **uma pesquisa e um save
para o bloco inteiro**:

1. monta blocos só com dias **PENDENTE/FALHA consecutivos** (um dia já OK no meio quebra o bloco,
   então o intervalo enviado ao ERP nunca inclui dia que não precisa);
2. preenche **Data Inicial/Final** com o intervalo e pesquisa uma única vez;
3. **Marca Todos** e salva todos os XMLs numa pasta de staging do bloco;
4. ao terminar, lê a **data de emissão dentro de cada XML** e separa os arquivos por dia
   (eventos vão para o dia da NF-e da mesma chave);
5. monta/atualiza o **manifesto de cada dia** e confere o total de NF-e contra os registros que o
   ERP marcou. Se a conta não fechar, o bloco é refeito (`tentativas_salvamento`);
6. os XMLs são mesclados no acervo e o trabalho JSON recebe uma linha **OK** por dia.

Pontos importantes:

- **Abas** continuam valendo: cada aba pega um **bloco** (ex.: 5 abas = 5 semanas/meses em
  paralelo). Se houver menos blocos do que abas, as abas sobrando ficam paradas.
- **Lote** continua sendo o máximo de dias da rodada: ele corta os pendentes antes de montar os
  blocos.
- **Mês a mês** respeita o mês do calendário: cada trecho contínuo de pendentes dentro do mês vira
  um bloco (se houver dias já OK no meio, o mês pode gerar mais de um). Período que começa no meio
  do mês gera um bloco do dia inicial até o fim daquele mês.
- Se um bloco falhar, os dias ficam **FALHA** e os XMLs já baixados **não são perdidos** (entram no
  manifesto). Para refazer, use **Retentar falhas** ou volte para **Dia a dia** — o dia a dia
  aproveita o que já está no manifesto e só completa o que falta.
- Como o ERP recebe um intervalo maior, a pesquisa pode demorar mais; o limite é
  `timeout_pesquisa` (padrão 30 min) e o salvamento é acompanhado pelo mesmo watchdog
  (arquivos + log do ERP + botões da tela).
- **Zero registros no bloco é confirmado com paciência**: o robô relê o contador várias vezes,
  espera o grid assentar e exige de 4 a 8 leituras zeradas (de acordo com o tamanho do bloco),
  mesmo que o ERP já tenha mostrado “não foram encontrados documentos”. Um mês pode levar alguns
  minutos para o ERP responder; se o zero não se confirmar, o bloco fica **FALHA** em vez de
  marcar os dias como **SEM REGISTROS**.
- Console: `--bloco dia`, `--bloco 7`, `--bloco 15` ou `--bloco mes`.

## Download incompleto

O ERP pode terminar o salvamento sem gravar todos os arquivos. O script confere por
**manifesto**, não por data de modificação:

- cada dia grava em uma pasta de **staging** própria; só entra no acervo depois de conferido;
- antes de salvar, ele marca o início; depois varre só os diretórios tocados desde então e
  registra em `manifestos/<base>_<data>.json` os arquivos **novos ou alterados** (não varre o
  acervo inteiro, então escala para milhões de XMLs);
- o manifesto é a **união das tentativas**: o retry só precisa acrescentar o que faltou;
- cada arquivo é verificado (existe, tamanho > 0 e XML bem formado). XML corrompido vai para
  `quarentena/<data>/` para o ERP gravar de novo;
- se `manifesto < registros marcados`, ele **refaz o dia inteiro** (limpa a pesquisa, pesquisa
  de novo, marca todos e salva outra vez);
- se continuar sem bater, o dia fica **FALHA** no trabalho, o staging é mantido e você pode
  continuar depois pela opção 2.

Isso funciona mesmo quando o XML foi emitido em outro mês/ano (o ERP grava pela **data de
emissão**, não pela data pesquisada). O dia só vira **OK** e é mesclado no acervo quando o
manifesto tem pelo menos a quantidade marcada.

O ERP mostra na própria tela quando está processando: o botão **Abortar Processamento** fica
**habilitado** e o botão de salvar troca o texto para `Salvando N...`. O script lê esses dois
indicadores a cada ciclo (sem clicar em nada):

- **qualquer mudança no contador** `Salvando N...`, no texto do botão ou na habilitação do
  **Abortar** reinicia o relógio de progresso;
- o **log do ERP também conta como progresso**: cada linha `Documento Selecionado: ... Emissão:
  dd/mm/aaaa` reinicia o relógio **do dia correspondente**. Isso cobre o caso em que o ERP está
  gravando normalmente mas os XMLs ainda não apareceram na pasta (o salvamento só materializa os
  arquivos no fim);
- se os **arquivos nem o log do ERP** avançarem por **15 minutos** (`timeout_sem_progresso`), o
  script clica em **Abortar Processamento**, confirma o diálogo e marca o dia como falha;
- se o ERP **continua dizendo que está processando** (Abortar ativo / `Salvando N...`), a
  tolerância sobe para **1 hora** (`timeout_sem_progresso_erp`) — cobre salvamento lento no
  servidor sem derrubar o dia à toa;
- se o botão voltar para **Salvar DFe/Xml** habilitado e o **Abortar** ficar desabilitado, o
  save terminou, mesmo que o contador não tenha mudado;
- o diálogo do próprio ERP **“Deseja realmente abortar o Processo de Emissão de DFe em Lote?”**
  é respondido automaticamente com **Sim** (antes ele era fechado no X, o que cancelava o aborto
  e deixava a aba presa).

### “Não foram encontrados documentos para esta pesquisa”

Esse é o diálogo **Atenção** do ERP. O script o fecha automaticamente e registra no catálogo
(`logs/dialogos_erp.csv`). O resultado depende das datas:

- **datas corretas e iguais** (o dia realmente não teve venda): o dia vira **SEM REGISTROS**,
  aparece como **SEM REGISTROS** na exportação e não é tratado como falha;
- **datas invertidas ou diferentes do dia pesquisado** (ex.: inicial 02/01 e final 01/01):
  o script valida as duas datas depois da pesquisa e marca **FALHA**; não deixa passar como
  “sem registros”.

Ou seja: zero venda legítimo é aceito; erro de data é tratado como erro.

### ERP perdeu a conexão com o servidor (“Session could not be found”)

**Não é expiração por tempo.** A sessão do ERP dura horas; o que acontece é uma **queda de
conexão com o servidor**. A cronologia do log do próprio ERP mostra a ordem exata:

```
07:17:20  SuperChannelException: No connection available        ← canal caiu
07:17:24  System.Exception: Não foi possível conectar ao Servidor
07:18:16  FormLoteNFe.doPesquisa: Não foi possível conectar ao Servidor
07:19:32  SessionNotFoundException: Session could not be found   ← sessão morre junto
09:11:59  FormPrincipal.Logout: Servidor não conectado.
```

Ou seja: o `SessionNotFound` é **consequência** da queda do canal RPC (RemObjects), não a causa.

O problema era que, quando isso acontecia durante a pesquisa, o ERP abria o diálogo
`Erro | Session could not be found`, o script **fechava no OK e seguia**, a pesquisa voltava vazia
e o dia era aceito como **SEM REGISTROS** — descartando dias com venda (08–13/06/2025).

Hoje o comportamento é:

- o erro é detectado em **três caminhos**: diálogo do ERP, log do BackOffice
  (`FormLoteNFe.doPesquisa`, `SessionNotFoundException`, `SuperChannelException`,
  `No connection available`, `RequestExceptionEventArgs`) e log do salvamento;
- **timeout transitório é tolerado**: `SuperChannelTimeoutException` (e o aviso genérico
  `RequestExceptionEventArgs`/`Channel_OnException`) **não** aborta na hora. O ERP registra esse
  timeout quando uma chamada demora e continua gravando em seguida, então o programa espera ele
  retomar. Só trata como queda quando o ERP fica **5 timeouts seguidos** sem gravar nenhum documento
  ou **10 minutos** sem progresso — aí a sessão é considerada perdida de verdade;
- o dia em andamento fica **FALHA** (nunca SEM REGISTROS);
- **reconexão automática**: o programa espera a conexão voltar (`espera_reconexao`, padrão 90 s,
  verificando a porta do ERP) e **refaz o dia/bloco sozinho**, até `tentativas_reconexao` vezes
  (padrão 2). Quem perdeu só uma oscilação de rede não precisa fazer nada;
- se o ERP não voltar, **os dias da fila que nem começaram voltam a PENDENTE** (não viram FALHA, já
  que não falharam: só não deu tempo), e a rodada termina com:
  `*** RODADA INTERROMPIDA: o ERP perdeu a conexao com o servidor. *** Verifique a rede, faca
  login de novo no ERP e use 'Continuar trabalho' para retomar.`;
- a confirmação do “0 registros” recusa explicitamente esse caso **e** faz uma pesquisa de
  controle (veja abaixo).

Não há tentativa automática de relogin: a senha do ERP é dinâmica. Mas a espera/reconexão cobre a
queda de canal, que é a causa registrada nos logs.

**O que fazer quando acontecer** (só se a rodada parou de fato):
1. confira a rede/estabilidade do servidor (o problema real costuma estar aí);
2. faça login de novo no ERP;
3. clique em **Continuar Trabalho** — os dias parados estão em FALHA e entram na fila.

### Pesquisa lenta (período grande)

Antes, depois de clicar em **Pesquisar** o script esperava `espera_pesquisa` (2,5 s) e seguia em
frente. Numa pesquisa de **um dia** isso basta, mas quando o ERP pega um período grande — por
exemplo o **Conferir no ERP**, que pesquisa o intervalo inteiro de uma vez — ele pode ficar
minutos carregando. O script lia o contador cedo e via **0 registros** num grid ainda vazio.

Agora existe **espera ativa** (`ERP.aguardar_pesquisa`):

- **sai assim que a pesquisa termina**: antes dormia `espera_pesquisa` (2,5 s) mesmo com o grid já
  pronto. Agora consulta os indicadores de imediato e volta em ~0,3 s no caso de um dia; o
  `espera_pesquisa` funciona como respiro mínimo (limitado a 0,6 s) enquanto o ERP diz que ainda
  está processando;
- **observa os indicadores do ERP**: enquanto **Pesquisar** estiver desabilitado ou **Abortar
  Processamento** habilitado, a pesquisa ainda está rodando;
- a cada **30 s** grava no log e no painel `Pesquisando... 2min 30s (limite 30min)`, para você ver
  que não travou;
- se passar de **`timeout_pesquisa`** (padrão 30 min), o dia vira **FALHA** com a mensagem
  “a pesquisa no ERP não terminou em …”, em vez de seguir com dados incompletos;
- continua abortável por **F12** / **Parar** durante a espera.

Como isso vale também para a confirmação do “0 registros”, um dia só é aceito como
**SEM REGISTROS** depois que a pesquisa realmente terminou.

### Confirmação do “0 registros” (proteção contra dia perdido)

Antes de aceitar um dia como **SEM REGISTROS**, o script faz uma **confirmação posterior**. Isso
existe porque, com 5 abas, o grid do ERP pode demorar a carregar e `Marcar Todos` pode devolver
**0** por alguns segundos — aceitar esse 0 descartava o dia para sempre (foi o que aconteceu em
18/09 e 27/09/2026).

A confirmação, em `ERP.confirmar_sem_registros`:

- **releitura**: relê o contador de marcados várias vezes (intervalo de `intervalo_amostragem`),
  tentando `Marcar Todos` no meio. Se o contador virar um valor > 0, o 0 anterior não era
  confiável e o dia é processado normalmente;
- **estabilidade**: só aceita depois de ler zero em **3 leituras** seguidas (ou 1 se o ERP já
  mostrou o aviso “não foram encontrados documentos”, que é indício forte);
- **conexão**: se a verificação de conexão falhar, não aceita — o dia fica **FALHA**;
- **evidência contrária**: se o dia já tem XMLs no **staging** ou `marcados` no **manifesto**,
  o 0 é contraditório e o dia fica **FALHA** em vez de virar SEM REGISTROS;
- **dia de controle (testemunha)**: por último, o ERP pesquisa de novo um dia próximo que já se
  sabe ter registros (status OK no `estado.json`). Se **esse** dia também voltar 0, o problema é o
  ERP (canal/sessão), não o dia consultado — então nada é marcado como SEM REGISTROS. Foi
  exatamente esse furo que marcou 86 dias de 2025 como vazios depois de uma queda de sessão.

Se não conseguir confirmar, o dia vira **FALHA** (“0 registros não confirmado”) e volta na
próxima rodada — nunca é descartado.

Além disso, `Marcar Todos` passou a tentar **6 vezes** com espera crescente antes de devolver 0,
e o log avisa quando isso acontece.

### Reconferir Dias (dias SEM REGISTROS e FALHA com prova de registros)

Antes existiam dois botões quase iguais: **Reconferir Sem Registros** e **Reconferir Suspeitos**.
Agora é **um só**, porque os dois fazem a mesma coisa: pesquisar o dia de novo no ERP.

Ele monta **uma lista** com:

- **todos** os dias marcados como **SEM REGISTROS** (é barato pesquisar de novo);
- os dias em **FALHA** que têm **prova de registros** — `marcados` > 0 no **manifesto**, arquivos
  no **manifesto**, arquivos no **staging**, ou XML no **acervo** com aquela data de emissão.

E mostra o motivo de cada dia antes de começar, por exemplo:

```
19/03/2025: SEM REGISTROS, mas o manifesto diz que o ERP tinha 1744 registro(s) neste dia
22/03/2025: FALHA, mas o manifesto diz que o ERP tinha 1875 registro(s) neste dia (576 gravados)
25/03/2025: marcado como SEM REGISTROS (vai conferir de novo)
```

No painel: **Reconferir Dias** (aba Execução). No console:

```bat
BaixadorXML.exe --reconferir --trabalho <json> --listar-reconferir   (só lista)
BaixadorXML.exe --reconferir --trabalho <json>                       (lista e pesquisa)
```

Os dias vão ao ERP com `--forcar`: se tiverem venda, são baixados; se continuarem zerados, são
reconfirmados antes de aceitar (inclusive com o dia de controle). **Dias OK nunca entram** e nada
é apagado: o manifesto e o staging existentes são aproveitados.

**No seu diagnóstico de 27/11/2026** o comando encontra 87 dias, incluindo os 4 perdidos por queda
de sessão (19, 20, 21 e 23/03/2025, com 1.744, 1.696, 1.881 e 1.407 registros no manifesto) e o
22/03/2025 em FALHA com 576 de 1.875 arquivos já gravados.

O **Validar trabalho** também avisa quando o trabalho diz **SEM REGISTROS** mas existe XML
daquele dia no acervo — sinal de que o dia foi perdido e precisa ser refeito.

## Log do BackOffice (erros de conexão)

O script também lê o log da própria base:

```
<...>\Retaguarda\<base>\log\log_BackOffice.txt
```

Antes de cada pesquisa ele guarda o tamanho do arquivo; depois lê só as linhas novas. Se encontrar

```
FormLoteNFe.doPesquisa ... System.Exception: Não foi possível conectar ao Servidor.
```

o dia vira **FALHA** com essa mensagem, **nunca** `SEM REGISTROS`. Isso cobre o caso em que o ERP
mostra 0 registros porque perdeu a conexão. O log do ERP não é alterado.

### Durante o salvamento

O mesmo log é lido a cada ciclo do salvamento. O ERP grava, por documento:

```
SalvarDanfeXml ... Buscando documentos sem resultado...
SalvarDanfeXml ... Documentos sem resultado: N
SalvarDanfeXml ... Documento Selecionado: Nº: ...; Total: ...; Emissão: ...
```

Duas coisas saem daí:

- **heartbeat**: cada linha nova dessas reinicia o relógio de “sem progresso”, mesmo que a janela
  do DevExpress pareça congelada;
- **erro real**: se aparecer `Error` em `SalvarDanfeXml`/`FormLoteNFe` com “conectar”, “servidor”,
  “timeout”, “socket” ou “rede”, o script clica em **Abortar Processamento** e marca o dia como
  **FALHA** com a mensagem do ERP — em vez de esperar o tempo de silêncio e dizer só “sem progresso”.

## O que dá para inferir do ERP (pelos arquivos)

Sem descompilar nada, os arquivos da instalação e o log mostram:

- **ERP**: .NET/Windows Forms, DevExpress 22.1, cliente **RemObjects DataAbstract** (RPC binário)
  falando com o servidor na porta **7459**; banco **PostgreSQL** via Devart; frontend web em
  `https://<base>.adaptive.ws` dentro do CEF/Chromium (`debug.log` é só o console desse navegador).
- **Log**: NLog, `log/log_BackOffice.txt`, rotação em `log/arquivos/*.zip` a cada 100 MB
  (`NLog.config`). O script lê sempre o arquivo atual e, se ele encolher/reiniciar, volta ao
  começo (`offset > tamanho`).
- **Fluxo fiscal**: tudo em `AdaptiveSoft.AdaptiveERP.Fiscal.FormLoteNFe` — `doPesquisa` para
  pesquisar e `SalvarDanfeXml` para salvar, um documento por vez, atualizando a grid a cada arquivo.
- **Alertas paralelos**: `FormPrincipal.atualizaStatusAlertas` também registra “não foi possível
  conectar” de tempos em tempos. O script **não** usa essa linha para condenar o dia; ele exige
  `FormLoteNFe`/`doPesquisa`/`SalvarDanfeXml`, para não confundir um alerta solto com a pesquisa.
- **Atualizações**: `Arquivos.md5`, `AtualizadorUtil.dll` e `SincronizadorETL` indicam que a
  instalação se atualiza sozinha. Por isso o diagnóstico inclui a versão do `BackOffice.exe`:
  se a tela mudar depois de uma atualização, a versão no `resumo.txt` mostra o que mudou.

## Diálogos DevExpress (texto por OCR)

O ERP usa janelas DevExpress que **não são `#32770`** e não expõem o texto no UI Automation.
O script:

- enumera qualquer janela top-level do ERP (exceto a principal, o seletor de programas, a pasta
  e o painel de progresso);
- salva um print em `logs/dialogos_erp/AAAA...png`;
- usa o **OCR nativo do Windows** (`ocr_dialogo.ps1`) para ler a mensagem;
- registra título, texto, ação e imagem em `logs/dialogos_erp.csv`.

Se o OCR não estiver disponível, o print e o título ficam no catálogo; o erro de conexão ainda
é pego pelo log do BackOffice.

## Status do trabalho

| Status | Significado |
|---|---|
| `PENDENTE` | ainda não processado |
| `OK` | baixou e conferiu todos os registros |
| `FALHA` | tentou, mas a conferência não bateu (veja `mensagem`) |
| `SEM REGISTROS` | o ERP não tinha nenhum registro no dia |

### Retentar os dias que falharam

Um dia em **FALHA** não fica só marcado: ele volta para a fila.

- **Na mesma rodada**: ao terminar o lote, o programa refaz automaticamente só os dias que
  ficaram em **FALHA**, em `retentativas_falhas` voltas extras (padrão **1**; `0` desliga).
  O staging e o manifesto já existentes são reaproveitados, então a nova tentativa só
  precisa acrescentar o que faltou.
- **Depois, quando quiser**: o painel tem o botão **Retentar falhas** (abaixo de
  *Continuar trabalho*), que processa **somente** os dias em **FALHA** do trabalho escolhido,
  sem auditar os dias OK. No console, a mesma coisa:

  ```bat
  python baixar_xml.py --trabalho trabalhos\trabalho_...json --falhas --limite 5
  python baixar_xml.py --continuar --falhas --limite 0
  BaixadorXML.exe --continuar --falhas      (no exe, rode build_exe.bat para embutir)
  ```

  No menu do console é a opção **8 — RETENTAR os dias em FALHA de um trabalho**.
- No fim de cada rodada, o resumo lista os dias que continuam em **FALHA** e lembra de usar
  `--falhas` / **Retentar falhas**.
- Para forçar um número diferente de voltas numa execução: `--retentativas 2`
  (ou ajuste `retentativas_falhas` no `config.json`).

### Modo insistente (recomeça sozinho até terminar)

Quando uma rodada termina com dias faltando, o programa **espera 5 minutos e recomeça
sozinho**, repetindo até o trabalho terminar. É para deixar rodando de madrugada, sem
precisar clicar em "Continuar" a cada falha.

- **No painel**: marque **Modo insistente (recomeça sozinho)** e use *Continuar trabalho*
  ou *Retentar falhas* normalmente.
- **No console**:

  ```bat
  python baixar_xml.py --continuar --insistente
  python baixar_xml.py --trabalho trabalhos\trabalho_....work --insistente --insistente-espera 600
  ```

  `--insistente-espera` é o tempo em segundos entre as rodadas (padrão **300** = 5 min).
  `--insistente-horas` limita a quantas horas insistir (padrão **0** = sem limite).

O modo insistente **para** quando:

| Situação | Por quê |
|---|---|
| Não falta mais nenhum dia | o trabalho terminou |
| Você aperta **Parar** no painel ou **F12** | você pediu para parar (a espera também é interrompida na hora) |
| O ERP perdeu o login/sessão | insistir não resolve; alguém precisa entrar no ERP de novo |
| Passou de `insistente_horas` (se você definir) | você limitou o tempo |

Durante a espera, o painel mostra `Modo insistente: recomeca em 4 min`. Cada rodada nova
**retoma de onde parou**: os dias já OK não são refeitos, e o staging/manifesto existentes
são aproveitados. No modo `--falhas`, o insistente só repete os **dias em FALHA** — não pega
os pendentes de outros dias.

## Conferência do acervo (antes de continuar)

Antes de continuar um trabalho, o script audita os dias já **OK** contra os XMLs no disco. Se
faltar arquivo, estiver vazio, corrompido, duplicado ou a chave não bater, a continuação é
**bloqueada** e o relatório mostra o dia e o arquivo. Para ignorar conscientemente:
`--sem-conferir`.

Cada dia confere a **pasta do acervo** assim, nesta ordem: a pasta gravada no trabalho (se
existir), depois a do `config.json` e por fim `Documentos\REDE NOVO POSTO` do usuário atual. Um
caminho copiado de outra máquina (`C:\Users\Outro\...`) é traduzido para o perfil atual quando o
original não existe — antes isso fazia **todos** os dias aparecerem como “arquivo ausente” e
bloqueava a continuação por engano. A divergência de pasta vira **aviso**, não bloqueio.

Dias **OK** que não têm manifesto (trabalhos começados antes do manifesto existir) **não são
auditáveis**: aparecem como aviso (“status OK no trabalho, mas sem manifesto”) e **não bloqueiam**.
O resumo mostra quantos são.

Formas de rodar:

- painel → **Validar trabalho** (valida somente o JSON escolhido);
- menu → **7 - Conferir acervo (auditoria, somente leitura)**;
- `python baixar_xml.py --conferir` (último trabalho) ou `--conferir --trabalho <json>`;
- `--conferir --todos` audita todos os manifestos, inclusive dias pendentes.

Para continuar mesmo com um problema conhecido, use **`--sem-conferir`** ou, no painel, desmarque
**Validar antes de continuar** (ou confirme “continuar sem validar” no aviso). Isso vale para
aquela rodada e não altera o trabalho.

O que ele separa:

- **NF-e** (`nfeProc`/`NFe`) contada por chave `infNFe` única; é o que bate com `marcados`;
- **eventos** (`procEventoNFe`, ex.: cancelamento/CCe): têm a mesma chave da NF-e no nome, mas
  são contados à parte e **não** entram no total de documentos.

Relatórios em `conferencias/`:

- `indice_<base>_todos.csv` / `indice_<base>_ok.csv` — um registro por arquivo do manifesto
  (dia, tipo, chave, bytes, resultado); `todos` inclui dias pendentes, `ok` só os dias concluídos;
- `conferencia_<base>_<data>.csv` — um dia por linha (`marcados`, NF-e, eventos, faltantes etc.);
- `problemas_<base>_<data>.csv` — só os arquivos problemáticos;
- `resumo_<base>_<data>.txt` — leitura humana.

## Bater o baixado com o sistema (período)

Quando parece que “veio mais XML do que existia”, use uma destas duas conferências. As duas são
**somente leitura**: não salvam XML e não alteram o trabalho.

**Conferir no ERP** — pergunta ao próprio sistema quantos registros existem no período:

- painel → **Conferir no ERP** (pesquisa, marca e desmarca; não salva);
- menu → **10 - CONFERIR no ERP os registros do período**;
- `python baixar_xml.py --contar --erp --trabalho <json> --limite 0`.

Ele faz **uma pesquisa do período inteiro** (data inicial = início, data final = fim) e mostra o
total que o ERP informa — é a resposta direta para “quantos registros existem no período?”. Depois
pesquisa **dia a dia** para achar onde diverge do trabalho e desmarca tudo ao final. O resultado
traz:

- `Registros no ERP (período inteiro)` — o total real do sistema (ex.: ~41 mil);
- por dia: `registros_erp` x `registros_json`, com a diferença;
- dias com erro de consulta (queda de conexão etc.) ficam separados, nunca contados como zero.

**Contar acervo** — conta os XMLs que estão no disco, pela **data de emissão dentro do XML**
(`dhEmi`), sem confiar no manifesto:

- painel → **Contar acervo**;
- menu → **9 - CONTAR XMLs do acervo por data de emissão**;
- `python baixar_xml.py --contar --trabalho <json>`.

Mostra NF-e únicas por dia, eventos, chaves duplicadas, XMLs sem data/inválidos, o comparativo
**por mês** e os dias em que o acervo tem menos (ou mais) do que o JSON.

No ERP de 2021 (jan–jun) o acervo atual tem ~19,5 mil NF-e emitidas em janeiro e nenhuma em
fevereiro–junho; já o JSON diz ~61,7 mil registros OK. A conferência no ERP mostra se o período
realmente rende ~41 mil registros, separando o que é falta de download do que é contagem inflada.

Arquivos em `conferencias/`: `contagem_<base>_<data>.csv` / `.txt` (acervo) e
`erp_<base>_<data>.csv` / `.txt` (ERP), com a coluna `diferenca`.

Custo: valida o XML de cada arquivo (config `conferir_validar_xml`). Nos 30 dias atuais (~19,5 mil
XMLs) leva ~10–30 s; pode desligar a validação para uma varredura mais rápida, mas aí XML
corrompido pode passar. O índice é **derivado**: a fonte de verdade continua sendo o manifesto por
dia; a conferência **não altera** trabalho, manifesto ou XML.

Se aparecer faltante, não tente baixar um XML isolado: refaça o **dia** indicado no relatório.
Dias `PENDENTE`/`FALHA`/`ABORTADO` não bloqueiam; eles já serão refeitos. Arquivos no disco que
não estão em manifesto nenhum aparecem como **aviso** (podem ser de outro período/base). Dia OK
**sem manifesto** (trabalho antigo) também é **aviso**, não bloqueio: não dá para auditar pelo
manifesto, mas a continuação não é impedida.

## Pacote de diagnóstico (suporte)

Para distribuir na empresa: se aparecer um erro que o script ainda não conhece, gere um ZIP e
envie para análise.

Formas de gerar:

- duplo clique em **`diagnostico.bat`**;
- no menu do console: **`6 - Gerar pacote de diagnostico (suporte)`**;
- ou `python baixar_xml.py --diagnostico`.

O ZIP é salvo em `diagnosticos/diagnostico_AAAAMMDD_HHMMSS.zip` e contém:

- `resumo.txt` — motivo, sistema, versão, estado do ERP, resumo do trabalho e últimos erros;
- `config.json`, `estado.json`, `progresso.json`;
- `trabalhos/*.json` — o andamento de cada dia;
- `logs/automacao_*.log`, `logs/historico.csv`, `logs/dialogos_erp.csv`, `logs/erros_erp.csv`;
- prints e OCR dos diálogos (`logs/dialogos_erp/*.png` e `*.ocr.txt`);
- `manifestos/resumo.csv` e os manifestos mais recentes;
- `erp/log_BackOffice_ultimas.txt`, `erp/log_BackOffice_erros.txt`, `erp/NLog.config` e
  `erp/debug_ultimas.txt` (senhas/chaves são mascaradas);
- as últimas conferências do acervo (`conferencias/*.csv` e `resumo_*.txt`).

Os **XMLs não são incluídos** (o pacote fica pequeno). Se o programa quebrar sozinho (exceção não
tratada), ele grava `logs/crash_AAAAMMDD_HHMMSS.txt`, cria o ZIP automaticamente e mostra o caminho
no console.

### Catálogo de erros do ERP

Cada linha nova de erro no log do BackOffice (`Error`/`Fatal`) vira uma linha em
`logs/erros_erp.csv`, com data, contexto (dia/aba), classe.método, linha e mensagem. É isso que
permite reconhecer um erro novo mesmo quando a tela não expõe o texto: o ZIP leva o catálogo e o
trecho do log do ERP para classificar e implementar o tratamento depois.

## Planilha

A planilha foi **desativada** no painel e no fluxo normal: não há campo, nem “Refazer planilha”,
nem status `JA NA PLANILHA`. O trabalho JSON é a fonte de verdade. O `--planilha` do console é
modo legado, apenas para importar dias antigos se você realmente quiser.

## Testar a automação e parâmetros

**Testar automação** (antes era “Testar dia”) abre o ERP, seleciona o dia, pesquisa, marca todos
e **desmarca**. Ele **não salva XML**, não altera o trabalho e não mexe no acervo. Serve para
conferir, nesta máquina, se o ERP abre, se as datas entram e se o botão **Marcar Todos** funciona;
o resultado aparece no log (`Registros marcados: N`).

Se a rotina não funcionar:

- **Instância/empresa**: ajuste no topo do painel (ou `--base NOME`), com o ERP dessa instância
  aberto e logado. A pasta de download acompanha o nome enquanto você não escolher outra.
- **Administrador**: abra pelo `painel.bat`/`executar.bat` e aceite o UAC.
- **Situação**: ajuste `situacao` e `situacao_indice` no `config.json` (botão **Avançado**) ou use
  `--situacao NOME --situacao-indice N`.
- **Tempos**: `espera_pesquisa`, `timeout_pesquisa`, `timeout_sem_progresso`,
  `timeout_sem_progresso_erp`,
  `timeout_salvamento` e `tentativas_salvamento` no `config.json`.
- **Pastas**: Instância (no topo da janela) e Pasta XML no painel (`--pasta`).
- **IDs dos controles do ERP** (`dateEditInicial`, `btnPesquisar`, `lookUpEditSituacao` etc.)
  **não são parâmetros**: se o ERP mudar a tela, o código precisa ser ajustado. O log do teste
  mostra em qual controle falhou.

CLI útil: `--base`, `--pasta`, `--situacao`, `--situacao-indice`, `--limite`, `--teste`,
`--data`, `--trabalho`, `--continuar`, `--de/--ate`, `--config`, `--diagnostico`,
`--conferir`, `--todos`, `--sem-conferir`, `--falhas`, `--retentativas`, `--contar`,
`--erp`, `--empresa`, `--listar-empresas`. As opções de data (`--data`, `--de`, `--ate`,
`--dias`) aceitam `01/01/2021`, `01-01-2021`, `01.01.2021` e `01012021`.

## Como testar falhas de conexão e diálogos

Faça isso na máquina/VM da automação, nunca na rede da loja. No fim, desligue o Clumsy e remova
a regra de firewall.

**Clumsy 0.3** (simula falha do servidor, inclusive em conexão já aberta):

1. abra `clumsy.exe` **como administrador** (ele usa WinDivert);
2. filtro:
   `tcp and (ip.DstAddr == 136.243.39.23 or ip.SrcAddr == 136.243.39.23) and (tcp.DstPort == 7459 or tcp.SrcPort == 7459)`;
3. para **queda imediata**, marque **Set TCP RST**, **Inbound**, **100%** (o servidor “derruba” a
   conexão); para lentidão, use **Lag 2000 ms** ou **Drop 30%**;
4. clique **Start** — o status deve mudar para `Started filtering. Enable functionalities...`;
5. rode o dia/teste, depois pare o Clumsy e confirme que o ERP reconectou.

Por linha de comando (precisa estar elevado; com parâmetros ele já inicia filtro):

```powershell
clumsy.exe --filter "tcp and (ip.DstAddr == 136.243.39.23 or ip.SrcAddr == 136.243.39.23) and (tcp.DstPort == 7459 or tcp.SrcPort == 7459)" `
  --reset on --reset-chance 100 --reset-inbound on --reset-outbound off --timeout 120
```

`--timeout 120` fecha sozinho em 2 minutos. Troque `--reset` por `--drop on --drop-chance 30`
para perda de pacotes. Se iniciar com `Start-Process`, **coloque aspas** no valor do filtro
(`--filter "..."`), senão o filtro chega quebrado e o Clumsy fecha na hora.

Resultado do teste feito aqui: com RST inbound 100%, uma conexão TCP nova era recusada em ~3 s; a
pesquisa do ERP devolveu 0 e abriu o diálogo **Erro: Não foi possível conectar ao Servidor**; o log
mostrou `FormLoteNFe.doPesquisa ... Não foi possível conectar ao Servidor.` e o dia virou
**FALHA**. Depois de parar o Clumsy, o ERP reconectou sozinho (`Established` no netstat).

Diferença para o firewall: o firewall bloqueia **conexões novas**; o Clumsy mexe nos pacotes da
conexão **já aberta**, então é o teste certo para queda no meio do salvamento.

**Firewall do Windows** (mais determinístico que o Clumsy):

```powershell
$ips = (Resolve-DnsName rededovosto.petros.ws -Type A).IPAddress
New-NetFirewallRule -DisplayName "TESTE ERP BLOQUEIO" -Direction Outbound `
  -RemoteAddress $ips -Protocol TCP -RemotePort 7459 -Action Block
# rode o script / um dia
Remove-NetFirewallRule -DisplayName "TESTE ERP BLOQUEIO"
```

- Execute o PowerShell **como administrador**.
- Bloqueia só aquele IP/porta naquela máquina; não afeta a rede toda.
- Teste em quatro fases: **antes da pesquisa**, **durante a pesquisa**, **durante o salvamento**
  e **depois do salvamento**. Veja o status no JSON e o log.

Resultado do teste feito aqui: com a regra ativa, o ERP retornou 0 e o log do BackOffice mostrou
`FormLoteNFe.doPesquisa ... Não foi possível conectar ao Servidor.`; o script marcou o dia como
**FALHA**, não `SEM REGISTROS`. Sem a regra, o dia 01/01/2010 (0 registros) virou **SEM REGISTROS**
com a conexão confirmada.

**Diálogos reais do ERP:**

O script trata apenas janelas do **processo do ERP** (pelo PID). Um `MessageBox` aberto pelo
PowerShell é de outro processo e **não** é capturado. Para gerar o diálogo real:

- inverta as datas **no próprio ERP** e clique em **Pesquisar** (aparece
  “Atenção: Não foram encontrados documentos para esta pesquisa”);
- ou use o Clumsy/firewall para provocar um erro de conexão;
- o script registra o título/texto em `logs/dialogos_erp.csv` e clica em OK/Sim.

Para o teste do catálogo em si, a lógica já foi validada com um diálogo fake **dentro do processo**
(no desenvolvimento); em produção, o importante é capturar os diálogos reais do ERP.

**“Não foi possível se conectar ao Adaptive Business… Deseja tentar novamente?” (Sim/Não):**

- o script clica **Sim** até `tentativas_conexao` (padrão 2);
- se o ERP continuar sem conexão, clica **Não**, registra o texto no catálogo e marca o dia como
  **FALHA**;
- o dia fica pendente para a próxima rodada (não é dado como “sem venda”);
- ajuste `tentativas_conexao` no `config.json` se a rede da loja oscilar muito.

**Janela de pesquisa duplicada:**
- durante um dia, aperte **Ctrl+L**; o script deve fechar a janela extra e continuar;
- o log mostra `janela(s) extra(s) de 'Selecione um Programa' fechada(s)`;
- a duplicata é fechada pelo padrão do Windows (sem clique de mouse), e a janela que sobra
  é trazida para a frente antes da pesquisa;
- se ela insistir, aumente `tentativas_tela`.

**F12:**
- teste antes da pesquisa, durante a pesquisa e durante o salvamento;
- o dia deve ficar **ABORTADO**, o staging mantido e a opção **Continuar** deve retomar.

**Matriz mínima de teste:**

1. sem rede antes da pesquisa;
2. queda no meio da pesquisa;
3. queda no meio do salvamento;
4. lag alto (2 s);
5. diálogo de aviso/erro;
6. janela de pesquisa duplicada;
7. F12 em cada fase;
8. disco cheio (staging em disco com menos de 200 MB);
9. JSON do trabalho aberto/bloqueado;
10. ERP elevado x script normal (deve avisar).

Me mande as linhas de `logs/dialogos_erp.csv` dos testes: com o título/texto eu classifico e
ajusto o tratamento (fechar, repetir, abortar o dia ou parar tudo).

## Configuração (`config.json`)

```json
{
  "base": "redenovoposto",
  "empresa": "",
  "empresas": [],
  "pasta_xml": "~/Documents/REDE NOVO POSTO",
  "planilha": "D:\\Downloader\\_planilha_desativada.xlsx",
  "situacao": "Confirmado",
  "situacao_indice": 1,
  "espera_pesquisa": 2.5,
  "timeout_pesquisa": 1800,
  "timeout_salvamento": 7200,
  "timeout_sem_progresso": 900,
  "timeout_sem_progresso_erp": 3600,
  "intervalo_amostragem": 3.0,
  "tentativas_salvamento": 2,
  "tentativas_tela": 3,
  "retentativas_falhas": 1,
  "modo_insistente": false,
  "insistente_espera": 300,
  "insistente_limite_horas": 0,
  "validar_xml": true,
  "verificar_conexao": true,
  "erp_porta": 7459,
  "conferir_antes_continuar": true,
  "conferir_validar_xml": true,
  "abortar_em_timeout": true,
  "mostrar_console": true,
  "abas": 5,
  "pasta_tmp": "",
  "limite_pendentes": 0,
  "periodo_inicio": "01/01/2021",
  "periodo_fim": "30/06/2021",
  "limite_periodo": 0,
  "atalho_abortar": "F12",
  "modo_trabalho": true,
  "modo_trabalho_aviso": 60,
  "modo_trabalho_prorrogar": 60,
  "aviso_flutuante": true,
  "aviso_flutuante_transparencia": 0.85,
  "modo_trabalho_espera_lote": 900,
  "bloco_modo": "dia",
  "log_detalhado": false,
  "tentativas_reconexao": 2,
  "espera_reconexao": 90,
  "atualizacao_auto": true,
  "atualizacao_canal": "estavel",
  "atualizacao_intervalo_horas": 24
}
```

- **empresa**: código da empresa/filial a baixar (ex.: `"001"`). Vazio = todas as empresas da
  instância (comportamento antigo). Equivale a `--empresa 001` no console.
- **empresas**: lista lida do ERP pelo botão **Identificar empresas** (código, nome, CNPJ e a
  linha original). É só cache para o combo; apagar a lista não estraga nada, basta identificar de
  novo.
- **pasta_xml**: pasta raiz dos XMLs. O ERP cria as subpastas `EMPRESA\ANO\MÊS\MODELO\`.
  Por padrão fica **`Documentos\<instância>` do usuário que está rodando** (ex.:
  `Documentos\postocasarao`) — não é mais um caminho fixo de uma máquina. Quando a pasta é a
  padrão do usuário, o `config.json` grava `~/Documents/<instância>` (a pasta antiga
  `~/Documents/REDE NOVO POSTO` continua sendo aceita e gravada do mesmo jeito); o programa
  expande `~` e variáveis de ambiente. Assim o
  `config.json` e os trabalhos podem ser copiados para outro micro/usuário: se o caminho gravado
  apontar para outro perfil (`C:\Users\Outro\...`) e não existir nesta máquina, ele é traduzido
  para o perfil atual mantendo as subpastas.
- **planilha**: modo legado; o painel não usa. Um caminho inexistente desativa de vez.
- **situacao_indice**: posição do “Confirmado” na lista:
  `0 Cancelado, 1 Confirmado, 2 Denegado, 3 Encerrado, 4 Inutilizado, 5 Pendência SEFAZ, 6 Pendente`.
- **timeout_pesquisa**: tempo máximo esperando a pesquisa do ERP terminar (padrão 1800 = 30 min).
  Um dia costuma levar segundos; um período grande (bloco de 7/15/mês) pode levar vários minutos.
  Se estourar, o dia/bloco vira **FALHA** em vez de seguir com o grid incompleto.
- **timeout_salvamento**: tempo máximo total esperando o ERP salvar (7200 = 2 horas).
- **verificar_conexao**: confere se o processo do ERP tem conexão TCP real com a porta
  `erp_porta` antes de aceitar 0 registros como “sem venda” (padrão true).
- **erp_porta**: porta do servidor no ERP (padrão 7459).
- **conferir_antes_continuar**: antes de continuar, audita os dias já OK contra o acervo e bloqueia
  se faltar/corromper arquivo (padrão true). No painel, é a caixa **Validar antes de continuar**;
  use `--sem-conferir` para ignorar uma vez.
- **conferir_validar_xml**: na conferência, valida se cada XML é bem formado (padrão true). Desligue
  só se quiser uma varredura mais rápida e aceitar não detectar XML corrompido.
- **timeout_sem_progresso**: segundos **sem nenhum sinal** (contador `Salvando N...`, botão
  **Abortar Processamento**, arquivos e log do ERP todos parados) até abortar. Padrão 900 (15 min).
- **timeout_sem_progresso_erp**: tolerância maior usada quando o **próprio ERP diz que ainda está
  processando** (botão **Abortar Processamento** habilitado ou botão mostrando `Salvando N...`).
  Padrão 3600 (1 hora). Nesse estado o ERP não é tratado como travado, mesmo que os XMLs demorem a
  aparecer na pasta — é o caso de acervo/consulta lenta no servidor.
- **intervalo_amostragem**: de quantos em quantos segundos o watchdog olha o ERP.
- **tentativas_salvamento**: quantas vezes refaz o dia inteiro antes de marcar FALHA.
- **retentativas_falhas**: quantas voltas extras a rodada faz só nos dias que terminaram em
  **FALHA** (padrão 1; 0 desliga). Para retentar de novo depois, use **Retentar falhas** no
  painel ou `--falhas` no console.
- **atalho_abortar**: tecla global para abortar (padrão **F12**; aceita F10, F11, ESC, PAUSE).
- **tentativas_tela**: quantas vezes tenta reabrir a tela do Processamento e fechar a janela de
  pesquisa extra antes de desistir (padrão 3).
- **validar_xml**: confere se cada XML do manifesto é bem formado.
- **abortar_em_timeout**: clica em “Abortar Processamento” em vez de só esperar.
- **mostrar_console**: durante o download, traz a janela do console para a frente e
  mostra `Salvando N... | X arquivos` no título. Use `false` para não roubar o foco.
- **abas**: quantas abas/abas paralelas (padrão **5**). `1` desativa o staging e o paralelismo.
- **pasta_tmp**: raiz do staging. Vazio = `<pasta pai de pasta_xml>\_tmp_baixador`.
- **limite_periodo**: dias por rodada na opção 1/2 (0 = todos).
- **bloco_modo**: tamanho do bloco de download: `"dia"` (padrão, um dia por pesquisa/save),
  `"7"`, `"15"` ou `"mes"` (intervalo inteiro numa pesquisa/save, separado por dia no final).
  Equivale a **Baixar em** no painel e a `--bloco` no console.
- **log_detalhado**: `false` (padrão) grava só avisos, erros e o resumo da rodada;
  `true` grava todos os detalhes em `logs/automacao_*.log`. Equivale à caixa
  **Gerar log detalhado** e a `--log-detalhado` (`--log-resumido` força desligado).
- **tentativas_reconexao**: quantas vezes, depois de uma queda do ERP, o programa espera reconectar
  e refaz o dia/bloco antes de encerrar a rodada (padrão 2; 0 desliga a reconexão automática).
- **espera_reconexao**: segundos esperando a conexão com o servidor do ERP voltar, por tentativa
  (padrão 90). Enquanto espera, o painel mostra "aguardando o ERP reconectar".
- **timeout transitório**: não há campo no `config.json` — o limite é fixo no código
  (`Pista._MAX_TIMEOUTS_SEGUIDOS = 5` e `Pista._LIMITE_TIMEOUT_ESPERA = 600 s`). Um
  `SuperChannelTimeoutException` isolado não aborta a rodada; só vira queda quando o ERP para de
  gravar por completo (5 timeouts seguidos ou 10 min sem documento novo). Ajuste essas duas
  constantes em `baixar_xml.py` se precisar de mais ou menos tolerância.
- **atualizacao_auto**: verifica sozinho ao abrir o painel, no máximo uma vez a cada
  `atualizacao_intervalo_horas` (padrão true). Nunca instala sem confirmação.
- **atualizacao_canal**: `"estavel"` (release `latest`) ou `"pre"` (inclui pre-releases).
- **atualizacao_intervalo_horas**: intervalo mínimo entre verificações automáticas (padrão 24).

### Esperas: por condição, não por tempo fixo

O preenchimento dos campos era lento porque o programa **dormia** um tempo fixo em cada passo
(“espera 0,8 s e segue”), mesmo quando o ERP já tinha respondido. Agora existe `ERP._esperar_ate`:
consulta a condição em intervalos curtos (30 ms a 200 ms) e **segue assim que ela acontece**, com o
mesmo limite de tempo de antes como rede de segurança.

| Passo | Antes | Agora |
|---|---|---|
| clique em campo | 0,20 s | 0,08 s |
| digitar data | 0,70 s de sono | espera o campo receber a data |
| entre data inicial/final | 0,40–0,50 s | confirma o valor lido |
| limpar pesquisa | 1,00 s | espera o botão desabilitar |
| escolher situação | ~1,85 s+ | espera o popup abrir/fechar e aplicar |
| pesquisa | sempre 2,50 s | 0,60 s de respiro + indicadores |
| abrir tela (retry) | 1,00 s | 0,40 s |
| seletor de pasta | ~2,4 s | espera o diálogo fechar |

Medido no fluxo de um dia (preencher + pesquisar): **~8,4 s → ~1,6 s**. Em 30 dias, cerca de
**4 min a menos**; em 120 dias, perto de **13 min**. Nenhuma condição de segurança foi removida —
só passou a ser verificada em vez de presumida por tempo.

**Abrir a tela do Processamento**: `_aguardar_form` dormia 0,5 s por ciclo; agora consulta a cada
30–120 ms e retorna no instante em que a tela existe (tela pronta em 0 s = 0 s de espera, em vez de
0,5 s). O Ctrl+L também espera o "Selecione um Programa" por consulta, não por sono.

**Selecionar a empresa**: cada seleção relia a lista do ERP por OCR (~0,6 s) só para descobrir a
linha. Agora a posição de cada empresa (índice e rolagem) fica em cache, preenchido na própria
leitura do "Identificar empresas" e na primeira seleção. Da segunda vez em diante a empresa é
localizada **sem OCR** (ordem de milissegundos). O clique na linha também passou a usar detecção de
faixas por pixels (~12 ms) em vez de OCR (~590 ms) — cerca de **50× mais rápido** só nesse passo.

O **repositório de atualização não fica no config**: é fixo no programa
(`versao.py → REPO = "hivemind0800/downloader-erp"`).
- **modo_trabalho**: liga o modo trabalho (no `config.json` atual está `true`; o padrão de fábrica é
  `false`). O robô devolve o computador enquanto o ERP salva e avisa antes de voltar a clicar.
- **modo_trabalho_aviso**: segundos do aviso antes de o robô assumir (padrão 60 = 1 minuto;
  o mínimo efetivo é 5 s, útil só em teste).
- **modo_trabalho_prorrogar**: quantos segundos o botão **Prorrogar** adiciona ao prazo
  (padrão 60 = +1 minuto).
- **modo_trabalho_espera_lote**: tempo máximo, em segundos, que a fila espera o lote atual
  terminar de salvar antes de preparar o próximo (padrão 900 = 15 min). Se estourar, o robô avisa
  e segue preparando o próximo lote — nada fica travado.

## Arquivos gerados

**Tudo fica dentro de `dados-baixador/`**, ao lado do `BaixadorXML.exe`:

```
dados-baixador/
  config.json      estado.json      progresso.json
  trabalhos/       manifestos/      conferencias/
  logs/            diagnosticos/    quarentena/     backups/
```

Antes eram 9 pastas soltas ao lado do EXE. Na primeira execução da versão nova, o programa **move
automaticamente** as pastas e os arquivos antigos para dentro de `dados-baixador/` (move, não
copia; nunca sobrescreve). Se não tiver permissão para mover, ele continua funcionando com a pasta
nova e deixa as antigas onde estão.

- `dados-baixador/trabalhos/<base>_<empresa>_<inicio>_a_<fim>.work` — o trabalho (fonte de verdade).
  Por dentro é JSON; a extensão é do programa. Trabalhos antigos em `.json` são migrados sozinhos na
  primeira carga (o original fica como `*.json.bak`).
- `dados-baixador/trabalhos/..._export.csv` — exportação mensal.
- `dados-baixador/trabalhos/ultimo.txt` — aponta para o último trabalho usado (para `--continuar`).
- `dados-baixador/manifestos/<base>_<data>.json` — arquivos conferidos de cada dia (auditoria e
  retry), com `documentos` (NF-e únicas) e `eventos` separados.
- `dados-baixador/conferencias/indice_<base>_todos.csv` e `indice_<base>_ok.csv` — índice derivado,
  um registro por XML do manifesto (todos os dias / somente OK).
- `dados-baixador/conferencias/conferencia_<base>_<data>.csv` — auditoria por dia.
- `dados-baixador/conferencias/problemas_<base>_<data>.csv` e `resumo_<base>_<data>.txt` — problemas
  e leitura humana. Nada disso altera o trabalho ou o manifesto.
- `_tmp_baixador/<data>/` (ou `pasta_tmp`) — staging dos dias em andamento, **na pasta pai do
  acervo** (não em `dados-baixador/`); é apagado depois que o dia fecha. Se um dia falhar, ele fica
  para a próxima rodada. No modo de blocos o staging é `_tmp_baixador/bloco_<inicio>_a_<fim>/` e some
  quando o bloco é separado por dia.
- `dados-baixador/quarentena/<data>/` — XMLs corrompidos encontrados na conferência.
- `dados-baixador/logs/automacao_AAAAMMDD.log` e `historico.csv` — histórico técnico. Com **Gerar log
  detalhado** desligado, o `automacao_*.log` recebe só avisos/erros/resumo e pode nem ser criado.
- `dados-baixador/logs/dialogos_erp.csv` — catálogo dos diálogos do ERP (data, contexto, título,
  texto, ação).
- `dados-baixador/logs/dialogos_erp/*.png` — print de cada diálogo tratado (para conferência/OCR).
- `dados-baixador/logs/erros_erp.csv` — catálogo de erros lidos do log do BackOffice.
- `dados-baixador/logs/crash_AAAAMMDD_HHMMSS.txt` — detalhes de uma falha não tratada.
- `dados-baixador/diagnosticos/diagnostico_AAAAMMDD_HHMMSS.zip` — pacote de suporte.
- `diagnostico.bat` — atalho para gerar o pacote de diagnóstico (fica ao lado do EXE).
- `ocr_dialogo.ps1` — OCR nativo usado para ler o texto dos diálogos DevExpress (ao lado do EXE).
- `dados-baixador/logs/painel_AAAAMMDD_HHMMSS.log` — saída de cada execução disparada pelo painel.
  Com **Gerar log detalhado** desligado, grava só avisos/erros (o andamento completo continua na
  janela).


## Problemas comuns

**O Windows mostra “O Windows protegeu o seu PC” (SmartScreen) ao abrir o BaixadorXML.exe**
O exe é **novo e não assinado digitalmente**. Cada rebuild muda o arquivo e o SmartScreen perde a
“reputação” que o binário anterior tinha; por isso o aviso aparece mesmo o programa sendo o mesmo.
Para liberar: clique em **Mais informações → Executar assim mesmo**. Se o arquivo tiver vindo de
outra máquina/download, rode uma vez:

```powershell
Unblock-File .\BaixadorXML.exe
```

Se preferir evitar o aviso, use o **painel.bat** (roda direto do Python, sem exe) ou mantenha uma
exceção no antivírus para a pasta do programa. Assinatura digital (certificado) eliminaria o
SmartScreen, mas não é algo que o projeto tenha hoje.

**Não abre a tela do processamento**
O script usa **Ctrl+L** e pesquisa **Processamento de DF-e em Lote** no diálogo
**Selecione um Programa**. Se o diálogo ficar aberto, ele fecha. Se ainda assim não abrir,
abra a tela manualmente e rode de novo.

**A janela “Selecione um Programa” abriu de novo e travou tudo**
Isso é a “janela fantasma” da pesquisa. É um bug do próprio ERP: o Ctrl+L às vezes abre
**duas janelas iguais**. O risco real não é a janela em si, é digitar/confirmar na errada —
e aí a tela abre no lugar errado, ou não abre. O script agora:

- só considera janelas **do processo do ERP que está sendo usado** (pode haver duas
  instâncias abertas; nunca mexe na da outra);
- entre as janelas iguais, prefere **a que está em primeiro plano** (a que acabou de aparecer);
- fecha a extra **sem clique de mouse** — usa o padrão de invocação do botão Fechar e o
  `Window.Close` do Windows. Antes usava clique em coordenada, que podia cair na janela por
  cima e deixar tudo mais confuso;
- **confirma que o texto da pesquisa entrou no campo** da janela escolhida antes de clicar em
  Abrir Programa. Se não entrou, traz a janela para a frente e escreve de novo;
- ao abrir uma aba, mantém uma janela, fecha as duplicatas e tenta de novo até `tentativas_tela` vezes;
- registra no log `janela(s) extra(s) ... fechada(s)`, `tentativa X/3` e o texto das mensagens
  do ERP (por exemplo, “Nenhum registro marcado”).

Logo depois de uma tela abrir, o Windows ainda diz por ~0,4 s que a aba ativa é a anterior
(por exemplo, “Monitoramento da Replicação”). Por isso o programa **confirma qual aba está ativa
antes de digitar**, em vez de assumir. Se não conseguir confirmar, ele **não digita** — preferir
falhar o dia é melhor do que lançar os dados na tela errada.

Se mesmo assim o ERP insistir, feche as janelas de pesquisa manualmente e rode a opção
**Continuar**; o trabalho não perde o que já foi baixado.

**“Não encontrei a janela do ERP para a base...”**
Abra o BackOffice da base correta. Ajuste `base` no `config.json` ou use `--base NOMEDABASE`.

**Apareceu um erro que o script não conhece**
Gere o pacote com `diagnostico.bat` (ou menu → opção 6) e envie o ZIP
`diagnosticos/diagnostico_...zip`. Ele leva os logs, o estado, o trabalho, os diálogos e o trecho
do log do BackOffice. Se o programa tiver quebrado sozinho, o ZIP já é criado automaticamente.

**A conferência bloqueou a continuação**
Abra `conferencias/resumo_<base>_<data>.txt` (ou o `problemas_...csv`). O relatório mostra o dia e o
arquivo. Refaça o **dia** indicado (não dá para baixar um XML isolado com segurança) — o mais simples
é clicar em **Retentar falhas**, que refaz só os dias em **FALHA**. Se quiser prosseguir mesmo assim,
desmarque **Validar antes de continuar** no painel, confirme “continuar sem validar” no aviso de
bloqueio ou rode com `--sem-conferir`; isso não altera o trabalho.

**Um dia ficou em FALHA e eu quero tentar de novo**
O dia volta sozinho para a fila na mesma rodada (uma volta extra, veja `retentativas_falhas`).
Depois, clique em **Retentar falhas** no painel ou rode
`python baixar_xml.py --trabalho <json> --falhas`. O staging é reaproveitado e só o que falta é
baixado; se o dia continuar sem bater, o staging permanece para a próxima tentativa.

**O arquivo de trabalho está aberto**
O JSON é regravado a cada dia. Se estiver aberto em um editor que bloqueia, feche. O script avisa.

**O salvamento é lento**
A velocidade varia: em pasta vazia o ERP pode ficar em ~0,5 arquivo/s por aba (busca cada XML
no servidor). Um dia com 400 registros pode levar 10–15 minutos; com 1.790, ~80 minutos naquela
aba. Com 5 abas o total medido foi ~1,85 arq/s (~3,7x): 5 dias correm juntos em ~80 min.
O progresso aparece no log e no título do console.

**Abriu só uma aba**
O ERP pode não abrir a segunda aba (diálogo ou limite do servidor). O script avisa e segue com
as disponíveis; o processamento continua, só que em série.

**Sobrou pasta em `_tmp_baixador`**
É o staging de um dia que não fechou. Não apague: a próxima rodada aproveita os arquivos e
baixa só o que falta. Depois que o dia vira OK, a pasta é removida.

**O ERP mudou de versão**
Controles usados: `dateEditInicial`, `dateEditFinal`, `lookUpEditSituacao`,
`btnLimparPesquisa`, `btnPesquisar`, `btnMarcarTodos`, `btnSalvarXml`, `spinEditMarcados`.
Diálogo de programas: `FormFiltraPrograma`, `txtPesquisa`, `btnOK`, `simpleButton1..10`.

## Observações

- O script **não acessa o banco de dados** nem a API do ERP: apenas opera a tela.
- O **`ocr_dialogo.ps1`** lê o texto dos diálogos DevExpress. No fonte ele fica na mesma pasta do
  `baixar_xml.py`; no EXE ele vai embutido (mas um arquivo ao lado do exe tem prioridade).
  Se você usa o EXE, rode `build_exe.bat` para incluir as mudanças e o Pillow (screenshot).
- O trabalho JSON é a fonte de verdade. Se o script for interrompido, rode a opção 2: ele continua
  do primeiro dia `PENDENTE` ou `FALHA`.
- Para agendar no Windows, aponte o Agendador para
  `python baixar_xml.py --continuar --limite 30`, **como administrador**. O PC precisa estar
  ligado, desbloqueado e com o ERP aberto e logado.
