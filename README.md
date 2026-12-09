# Lista & Corte

Cole uma lista de materiais copiada do Excel (ou várias, somadas na mesma consolidação), agrupe itens iguais e descubra quantas chapas e barras comerciais comprar — com o desenho de como distribuir o corte em cada uma.

## Novidades desta versão

- **Ler direto do SOLIDWORKS** (botão **🧩 Ler do SOLIDWORKS**, seção 1): escolha uma montagem ou peça e a lista de material vem do próprio modelo, sem exportar BOM nem planilha. Montagem: todos os componentes, subconjuntos inclusive (sem suprimidos, sem "excluir da lista de materiais", sem envelopes), com a quantidade somada. Peça soldada ou chapa metálica: cada item da cut list vira uma linha (quantidade = corpos do item × ocorrências da peça). Peça comum: as propriedades do arquivo e da configuração usada. Precisa do **auxiliar** aberto no PC (veja "Auxiliar do SOLIDWORKS" abaixo).
  - **Todas as propriedades** viram colunas (Title, TitlePT, Spec, SpecPT, Material, LENGTH, Mass, Dimensões…). Nos perfis/itens de cut list vêm as propriedades do item **e** as da peça soldada a que ele pertence, com o prefixo **"Peça · "** (a Mass da peça inteira não é a do perfil). Comprimento sai sempre em **mm** e massa em **kg**, qualquer que seja a unidade do documento (MMGS, IPS…).
  - Logo depois da leitura, o painel mostra **todas as propriedades com caixas de marcar**: escolha quais vão para o Excel (a mesma escolha fica em "Colunas do Excel", na seção 6). A exportação passa sozinha para "Mesmo padrão do documento", o formato que leva as propriedades.
  - **Sem o programa auxiliar aberto**, o botão mostra por que ele é necessário (o site não consegue abrir o assembly) e um botão **⬇ Baixar o programa auxiliar**; a página fica esperando o programa abrir e continua a leitura sozinha. Há também um link fixo de download na seção 1.
  - Para entender a peça, a ferramenta prefere o datacard em português (**TitlePT**, **SpecPT**, **MaterialPT**) e, célula vazia, cai para Title/Spec/MATERIAL, Denominação, Dimensões/Size; sem datacard nenhum, o item da cut list é o tipo e o nome da peça o detalhe. "Material <not specified>" não conta como material.
  - Cantoneiras de mesma especificação e comprimentos diferentes (comum na cut list) ficam num item só na lista, mas a otimização de corte recebe **cada comprimento** com a sua quantidade.
- **Colunas do Excel** (seção 6): nos formatos "Excel simples" e "Mesmo padrão do documento lido", marque quais colunas saem no arquivo. Vale para a pré-visualização e para o arquivo, e a escolha fica guardada no navegador. Nos formatos de modelo (Lista Preliminar, LLI) as colunas são as do modelo.
- **Coluna em mm volta em mm**: "Comprimento (mm)" / "LENGTH (mm)" saía em metros na exportação no padrão do documento; agora volta na unidade do título.

- **Escrever o item e a ferramenta separa as colunas**: no campo da seção 1 (texto sem tabulação = itens escritos, um por linha) ou no campo **"Escreva o item numa linha"** da seção 2 (Enter ou **+ Adicionar item**). Exemplo:
  ```
  TUBO Ø1.1/2'' SCH. 40 ASME B 36.10
  Comprimento Total dos Tubos - 113,7 m
  ```
  vira Título **Tubo** · Especificação **Ø1.1/2" SCH.40** · Norma **ASME B36.10** · comprimento total **113,7 m**. Numa linha só também vale: `4 Chapa #1/4" (6,35 mm) x 100 x 200 mm AISI 316 massa unitária 1,1 kg`.
  - Com rótulo vale o que foi dito: `Qtd: 4`, `Material: ...`, `Norma: ...`, `Massa 12 kg` (total) / `Massa unitária 1,1 kg`, `Comprimento total 113,7 m` / `Comprimento 6000 mm`, `Área total 3,2 m²`. Linha que começa com rótulo completa o item de cima.
  - Sem rótulo, pelo formato: número no começo é a quantidade (`4 TUBO...`, `4x`, `4 pç`); ASME/ANSI B…, DIN, ISO, NBR, EN, MSS SP, API são norma; ASTM A…, AISI/SAE…, A36, A572, "aço carbono", "inox" são material; `- 113,7 m` no fim é comprimento total.
  - O tipo são as primeiras palavras sem número ("TUBO" fica "Tubo", igual às listas); o resto é a especificação. Depois de adicionar, a tela mostra como cada item foi separado, para conferir.
  - **Exemplo e palavras-chave ao lado de cada campo**: "Como escrever — exemplo e palavras-chave" (abre e fecha) mostra exemplos pintados com a cor de cada coluna, como eles ficam depois de separados, a tabela das palavras-chave e um botão **usar este exemplo**. Enquanto se escreve, a **prévia** mostra na hora como o item vai entrar na lista.
  - **A unidade escrita manda**: `113.7 m` e `113,7 metros` são metros, `6000 mm` é milímetro; também valem `cm`, `km`, `pol`/`"`, `ft`, `mm²`/`cm²`/`m²`, `g`/`kg`/`t` — no texto escrito e nas células das planilhas ("600 cm", "500 g"). Sem unidade, comprimento total vale em m, comprimento de peça em mm, área em m², massa em kg — e a prévia avisa, em vermelho, o que foi suposto.
  - **Comprimento total é metragem a comprar**, não uma peça: no corte vira barras inteiras do maior tamanho marcado + a sobra (113,7 m → 9 barras de 12 m + 1 de 6 m).
- **LM com linha de conjunto soldado**: "Plataforma | Conjunto Soldado | 450,9 kg" não entra na soma (a massa é a das peças de baixo); volta na exportação no padrão do documento.
- **Tubo retangular "240 x 120 x 6.35 mm"**: o 6,35 é a parede, não o comprimento. O comprimento sai pela massa ÷ massa linear da seção (2·t·(a+b) − 4·t²) e é marcado **≈ pela massa**.

- **Qualquer formato de lista**: além das listas em português, a ferramenta reconhece a **BOM exportada do SolidWorks** (ITEM NO. · PART NUMBER · DESCRIPTION · Dimensions · Specification · Material · Treating_1 · QTY. · Mass · Area) e listas que **já vêm com os valores calculados** (Comprimento unitário · Área unitária · Massa unitária).
  - **Quem é o tipo e quem é a medida** é decidido pelo conteúdo: com uma coluna de medidas (*Dimensions*, *Dimensões*, *Medidas*), ela é o detalhe, e o tipo é a coluna de texto que mais parece nome de peça ("CHAPA", "CANTONEIRA", "PARAFUSO SEXTAVADO"). A que sobra (a norma, "ISO 4017") e o tratamento entram no agrupamento — arruela DIN 25201 e DIN 25201-4 não se somam — e, nos itens soltos, aparecem junto da medida ("M6 x 20 · ISO 7380").
  - **Massa por peça ou total**: "Massa unitária", "Mass"/"Weight" (SolidWorks) são por peça e são multiplicadas pela quantidade; "Massa"/"Peso" sozinhos continuam sendo o total da linha; "total" no título vale sempre como total.
  - **Número com ponto ou vírgula**: o separador decimal é decidido pela coluna inteira ("0.089", "13.2", "8.912 kg", "2E-3" são decimais), e célula numérica do .xlsx é lida como número.
  - **Valores já calculados valem mais**: o *Comprimento unitário* substitui o lido na descrição; a *Área unitária* é a área da peça no resumo em m² (uma chapa recortada de 500 × 500 com 0,089 m² conta 0,089). A *Area* do SolidWorks é a superfície inteira (duas faces + bordas) — a ferramenta confere com a massa e, quando é esse o caso, usa a área pela massa.
  - **O que faltar na medida é completado**: chapa com a espessura só no código ("CHAPA-3-8IN" + "120mm x 230mm" → `#3/8" x 120mm x 230mm`) ou o tamanho só no código ("CHAPA-300x300"); chapa só com a espessura ("1/2\"") tem a área calculada pela massa e é marcada **≈ pela massa**; perfil só com a seção ("C4\" x 9,3 kg/m") tem o comprimento calculado por massa ÷ kg/m. Medidas em polegada, "kg/m" e "SCH.40" não são mais confundidas com o comprimento.
  - **Devolver no padrão do documento traz todos os campos de entrada**: PART NUMBER, Dimensions, Treating_1, Area, Comprimento unitário… saem com o título original; massa, área e comprimento unitários voltam por peça. No consolidado, quando as linhas somadas têm valores diferentes num campo (dois códigos para a mesma porca), saem os dois, separados por "; ".

- **Arrastar e soltar**: arraste o arquivo do Windows e solte em qualquer lugar da página. Cada arquivo solto é **somado** ao que já está carregado — solta um, vê o que veio nele, solta o próximo. Vale soltar vários de uma vez.
- **Colunas reconhecidas pelo nome**: a ferramenta lê o cabeçalho e descobre onde estão Item, Qtd., Título, Especificação, Descrição, Material e Massa — **em qualquer ordem**. Listas com as colunas em posições diferentes se juntam na mesma consolidação sem embaralhar campo.
- **Juntar tabelas diferentes**: se uma lista tem *Descrição* e outra tem *Especificação*, a lista final sai com **as duas colunas** (a união do que apareceu), e o item que não tinha aquele dado fica com **"-"**. Colunas fora do padrão (Norma, Fornecedor…) também viajam junto.
- **Nada mais é descartado por falta de massa**: linhas com massa "-" (junta de vedação, parafuso, tampão) entravam como erro e sumiam da lista. Agora massa em branco vale 0 no cálculo e volta a sair como "-" na exportação. *(Numa das listas de referência, 3 dos 5 itens estavam sendo perdidos por causa disso.)*
- **Botões de ordem**: na seção 2, uma fila de botões — **Documento · Item · Especificação · Descrição · Material · Qtd · Massa**. Clicar de novo no que já está ligado **inverte o sentido** (a seta ↑/↓ mostra qual é). A escolha vale para a tela **e para o arquivo exportado**, inclusive no formato "mesmo padrão do documento lido" — que continua fiel enquanto a ordem for *Documento*, o padrão. O resumo de corte é a única exceção: ali a ordem é a do plano de corte, que é o que serve para quem vai cortar. Empate cai sempre na ordem do documento, para a lista não embaralhar a cada reagrupamento.
- **Ordem igual à do documento**: a lista sai na **mesma sequência em que veio** (é assim que a lista de material segue a montagem do desenho). Na seção 2 há um seletor para voltar à ordem alfabética, se preferir.
- **Linhas de conjunto**: a linha do subconjunto ("Suporte 2", "Linha de Incêndio", sem peça própria e com a massa do conjunto) não entra mais como item comprável — ela seria somada em duplicidade. Continua guardada e volta na exportação no padrão do documento.
- **Área e comprimento na planilha própria**: as colunas *Área (m²)* e *Comprimento (m)* do formato **Excel simples** existiam mas saíam sempre "-". Agora são calculadas por linha, com a mesma regra do resumo em m²/m: a medida real da peça vezes a quantidade daquela linha (chapa retangular `largura × altura`, chapa redonda `π·(d/2)²`, barra/tubo `comprimento`). Item que não é cortado de chapa nem de barra — parafuso, junta, flange, arruela — continua com "-", porque a medida não existe para ele. Peça pequena não sai como zero: as casas decimais acompanham o tamanho do número (0,0039 m² sai `0,0039`).
- **Pré-visualizar mostra o documento como ele vai sair**: as abas que a planilha vai ter, com o nome de cada uma, as colunas daquela aba (inclusive os títulos que vêm dos modelos, como `TitlePT`/`SPECPT`) e as linhas já formatadas. Se foi pedido *tudo numa aba só*, a prévia mostra **uma tabela só** — não mais três blocos de chapa/perfil/item solto. A prévia e a geração leem a mesma descrição (`planoDeExportacao`), então não tem como uma mostrar uma organização e a outra escrever outra.
- **Abas da planilha**:
  - **"Mesmo padrão do documento lido"** (formato novo): sai **separado**, uma aba por lista de origem, com as colunas daquela lista e as linhas na ordem original — do jeito que veio.
  - **"Lista consolidada"** e **"Excel simples"**: saem **tudo junto**, numa aba só (chapas, perfis/tubos e itens soltos na mesma planilha).
  - O nome da aba descarta o começo repetido dos arquivos: sete listas chamadas "LISTA DE MATERIAL - ..." viram abas **AREA 01**, **SUPORTE 1**, **LINHA DE INCÊNDIO** — o Excel só aceita 31 caracteres por aba e o que identifica a lista fica no fim do nome.
  - Os dois têm seletor para inverter (juntar tudo no formato original, ou separar a consolidada em abas por página A4).

## Auxiliar do SOLIDWORKS (`sw/`)

O navegador não abre arquivos do SOLIDWORKS; quem lê é o **lista-corte-sw.exe**, um programa pequeno que roda no PC que tem o SOLIDWORKS e atende a página em `http://127.0.0.1:47321`.

- **Instalar**: baixe o `lista-corte-sw.exe` da [última Release](https://github.com/matheusmerlim1/lista-corte-web/releases/latest) (a própria página mostra o link quando o auxiliar não está aberto) e abra. Fica uma janela preta aberta; fechar a janela encerra o auxiliar e o SOLIDWORKS que ele abriu. Na primeira vez o Windows pode avisar que o programa não é assinado, e o navegador pode perguntar se a página pode acessar dispositivos da rede local: permita (é o próprio PC).
- **O seu SOLIDWORKS não é usado**: o auxiliar abre um SOLIDWORKS só dele (minimizado), abre os arquivos **somente leitura** e nunca salva nada. Ele fica aberto entre leituras (a segunda leitura é rápida) e fecha junto com o auxiliar.
- **Atualização automática**: a página no GitHub Pages é sempre a mais nova. O auxiliar confere a última Release ao abrir e a cada 6 h; havendo versão nova, baixa, troca o próprio .exe e reinicia. Se a página precisar de um auxiliar mais novo (constante `SW_PROTOCOLO_MIN` no `app.js` × `PROTOCOLO` no auxiliar), ela mostra o botão **Atualizar auxiliar**.
- **Publicar versão nova do auxiliar**: altere `sw/`, suba `VERSAO` em `sw/lista_corte_sw.py` e faça push na `main`. O workflow `.github/workflows/auxiliar-sw.yml` roda os testes, gera o .exe (PyInstaller) e cria a Release `sw-vX.Y.Z`; os auxiliares instalados pegam sozinhos. Se a conversa com a página mudar, suba também `PROTOCOLO` e `SW_PROTOCOLO_MIN`.
- **Segurança**: só responde a `127.0.0.1` e só a pedidos vindos desta página (GitHub Pages ou `index.html` aberto do disco); qualquer outro site recebe 403.
- **Sem a página**: `lista-corte-sw.exe --ler "C:\...\montagem.SLDASM"` imprime a tabela (TSV).
- **Rodar do código**: `python -m pip install -r sw/requirements.txt` e `python sw/lista_corte_sw.py`; gerar o .exe localmente: `swuild_exe.bat`.

Arquivos: `sw/lista_corte_sw.py` (servidor, atualização), `sw/leitor_sw.py` (leitura no SOLIDWORKS pela API COM), `sw/tabela.py` (junta as ocorrências numa tabela; lógica pura, testada em `sw/testes/`).

## Conferência

`node tools/test_sw.js` simula o auxiliar (servidor falso na porta 47321) e confere a leitura do
SOLIDWORKS e a escolha de colunas: auxiliar ausente/antigo, TitlePT/SpecPT preferidos, LENGTH em mm,
Dimensões vazia, Description em inglês, cantoneiras de comprimentos diferentes no corte, colunas
desmarcadas fora da prévia e do arquivo. Feche o auxiliar de verdade antes (a porta é a mesma).
`python -m unittest discover -s sw/testes` testa a montagem da tabela e a conversão de unidades.

`node tools/test_listas.js` abre a página num Chrome sem janela, solta as listas de
`referencias/` como se viessem arrastadas do Windows e confere 11 pontos: contagem de itens,
ordem igual à do documento, soma de listas sem apagar a anterior, linha de conjunto fora da
lista de compra, união de colunas com "-", abas separadas/juntas e o arquivo gerado.

`node tools/test_formatos.js` confere os outros formatos: solta a BOM do SolidWorks que estiver
em `referencia/` (as 36 linhas entram, chapas e perfis interpretados, massa por peça, norma no
agrupamento, todas as colunas na devolução) e lê uma lista com Comprimento/Área/Massa unitários.
Os dois testes procuram Chrome ou Edge.

Com as sete listas de referência soltas de uma vez: 47 linhas de dados nos documentos,
47 linhas na exportação (7 abas), 37 itens depois do agrupamento e 5 linhas de conjunto.

## Como usar

1. Duas formas de entrada:
   - **Colar**: copie as colunas **Item, Qtd, Especificação, Descrição, Material, Massa** (nessa ordem) de uma planilha, cole no campo de texto e clique em **Processar lista colada**.
   - **Importar arquivo**: clique em **📂 Importar arquivo(s) .xlsx** e escolha o arquivo Excel direto — mesmas 6 colunas, cabeçalho na primeira ou segunda linha (detecta sozinho). Dá pra selecionar **vários arquivos de uma vez**.
2. **Mais de uma lista de material na mesma consolidação.** Os dois botões acima *substituem* o que estiver carregado; os botões **➕ Somar lista colada** e **➕ Somar arquivo(s) .xlsx** *acrescentam* outra lista à consolidação atual. Itens iguais vindos de arquivos diferentes viram **um item só**, com quantidade e massa somadas — é o ponto de carregar várias listas juntas (uma lista por área/subconjunto do projeto, por exemplo).
   - Um bloco **Listas carregadas** aparece logo abaixo dos botões, com uma pastilha por lista (nome + quantas linhas vieram dela) e um 🗑 que **tira aquela lista da consolidação** sem mexer nas outras.
   - Somar uma lista **não perde nada do que já estava ajustado**: as correções feitas à mão na seção 2 e os extras (%) continuam valendo, porque a soma parte das linhas de origem, não dos totais.
   - Com mais de uma lista carregada, a janela de itens de origem (seção 2) mostra **de qual lista** cada linha veio, junto do número da linha — a linha 12 existe em todos os arquivos, então só o número não bastaria.
   - Carregar o mesmo arquivo duas vezes é permitido (as linhas somam de novo), mas a ferramenta avisa e a segunda entra como `nome.xlsx (2)`, pra dar pra remover uma sem a outra.
3. Linhas sem especificação (separadores de seção) ou marcadas como "Esboço Remover" são descartadas automaticamente.
4. A ferramenta agrupa itens idênticos (mesma especificação + descrição + material), somando quantidade e massa.
5. Itens cuja "Especificação" contém **Chapa** viram grupos de corte 2D — chapas retangulares e circulares da mesma espessura e material entram no MESMO grupo (podem ser cortadas da mesma chapa comercial); itens com **Tubo, Perfil, Cantoneira, Barra, Viga** etc. viram grupos de corte 1D; o resto (parafusos, arruelas, curvas/joelhos, grades) aparece na tabela marcado como "Outro" e não entra na otimização — não são itens cortados de chapa/barra, mas podem ser exportados à parte (conteúdo "Itens soltos").
6. A tabela da seção **2 · Itens agrupados** é editável: qualquer célula (Especificação, Descrição, Material, Qtd, Extra %, Massa) pode ser corrigida direto ali, **+ Adicionar item** cria uma linha em branco pra um item que não veio na lista colada/importada, e o 🗑 de cada linha remove um item. Depois de editar, clique em **↻ Reagrupar** — ele relê a tabela inteira e reagrupa/reclassifica do zero, então dois grupos que só existiam separados por causa de um dado errado (ex.: mesma descrição, material digitado diferente) se juntam automaticamente quando a correção fizer os dois baterem. A lista sai sempre em ordem alfabética por Descrição.
7. Cada linha da seção **2 · Itens agrupados** tem um botão **⧉ N** (N = quantas linhas da lista original foram somadas naquele item). Ele abre, logo abaixo da linha, a **janela de itens de origem**: todas as linhas que entraram naquele grupo, com a linha de onde cada uma foi lida (`L12` = linha 12 da planilha/colagem, com o nome da lista embaixo quando há mais de uma carregada), o Item No. original e **todos os campos editáveis um a um** (Item, Especificação, Descrição, Material, Qtd, Massa). Ali também dá pra **remover** uma linha de origem (🗑) ou **adicionar** uma que faltou.
   - A Qtd e a Massa do item agrupado são sempre a **soma** das linhas de origem: editar uma origem atualiza o total na hora. No caminho inverso, digitar um total direto na linha agrupada **rateia** o valor entre as origens quando você sai do campo (proporcional ao que cada uma representava; com uma origem só, vai tudo pra ela).
   - Corrigir Especificação/Descrição/Material **na linha agrupada** corrige junto todas as origens que ainda estavam com o valor antigo — as que você já tinha editado à mão na janela ficam como estão.
   - Se uma linha de origem passar a divergir do grupo (especificação, descrição ou material diferentes), ela ganha o aviso **"sai do grupo"**: no próximo **↻ Reagrupar** ela sai dali sozinha e vai para o grupo que bater com ela (criando um novo, se não existir) — sem arrastar as outras junto. É o que resolve o caso "de dez peças iguais, só uma veio com o material errado".
   - O **↻ Reagrupar** trabalha a partir dessas linhas de origem, não dos totais já somados, então nada se perde no caminho: um item criado à mão com **+ Adicionar item** (que não tem origem nenhuma) continua valendo como uma linha só, com os próprios valores.
8. **Extra (%) — quantidade a mais.** Com a lista já consolidada, cada item agrupado pode levar uma porcentagem a mais — a folga/perda de obra que se compra junto: deu **100 parafusos**, com **10%** de extra vira **110**. Fica na seção **2 · Itens agrupados**, de duas formas:
   - **Item a item**, na coluna **Extra %** da tabela. A coluna **Qtd final** ao lado mostra na hora o total que vai ser comprado e, embaixo, quanto foi acrescentado (peças e massa).
   - **De uma vez**, na barra **Extra (%) — quantidade a mais** no topo da seção: escolha o percentual e a quem aplicar (**todos os itens**, **somente itens soltos** — parafusos, arruelas, curvas... — ou **somente itens cortáveis** — chapas, perfis/tubos) e clique em **+ Aplicar extra**. **Zerar extra** limpa o extra do mesmo grupo escolhido ali.
   - A **Qtd final** é a que vale em tudo o que a ferramenta gera: otimização de corte (mais peças podem significar mais uma chapa/barra comercial), pré-visualização e todas as exportações. A **massa sobe na mesma proporção**, e quantidade inteira é sempre **arredondada para cima** (3 peças com 10% viram 4, não 3,3).
   - A Qtd que continua editável na tabela é a **base** (a consolidada, sem extra) — o extra nunca é somado dentro dela, então dá pra mudar de ideia sem perder o número original. O percentual também **sobrevive ao ↻ Reagrupar**: ele viaja junto com as linhas de origem; se linhas com extras diferentes acabarem no mesmo grupo, vale o maior.
   - Processar/importar uma lista nova zera todos os extras.
9. Seção **3 · O que você vai gerar?** — escolha o **Conteúdo** aqui antes de descer a página: as seções de otimização de corte (**4 · Chapas** e **5 · Perfis/Tubos**) só aparecem quando o conteúdo escolhido é o **"Resumo de corte"** (o único que depende de escolher chapa/comprimento comercial); nos outros conteúdos (lista consolidada em m²/m, compactada, itens soltos) essas seções ficam escondidas, mesmo que existam grupos cortáveis na lista.
10. Nas seções 4/5 (quando aparecem), marque os tamanhos comerciais permitidos de cada grupo cortável (chapa: um por vez; barra: pode marcar mais de um ao mesmo tempo — veja "Barras com mais de um comprimento" abaixo) — o resultado (quantas comprar, aproveitamento, desenho do corte) atualiza na hora. O botão **▾ Minimizar** de cada card recolhe só aquele grupo; **▾ Minimizar todas as espessuras / todos os perfis**, no topo de cada seção, recolhe (ou expande) todos de uma vez.
11. **⇩ Excel compactado + resumo de corte**, na seção 2 — planilha própria com a lista agrupada e um resumo (chapas/barras comerciais necessárias, aproveitamento, massa).
12. Seção **6 · Exportar**, no fim da página — escolha o **Formato** e clique em **👁 Pré-visualizar lista** pra ver exatamente como as linhas vão ficar organizadas (nas mesmas abas/ordem que o arquivo real vai sair) antes de gastar tempo gerando e baixando; quando o resultado parecer certo, clique em **⇩ Gerar Excel**. É uma lista de material do projeto: se o item faz parte da obra, ele aparece na exportação, mesmo os que não passam pela otimização de corte (parafusos, arruelas, curvas etc.) — a única coisa que muda entre "consolidado" e "resumo de corte" é como as chapas e os perfis/tubos são quantificados (por m²/m ou por chapa/barra comercial a comprar); os itens soltos entram do mesmo jeito nos dois. As quantidades exportadas já incluem o **Extra (%)** do passo 8 — a pré-visualização avisa quando algum item está com extra.
   - **Conteúdo** (seção 3): lista consolidada (chapas em m² + perfis em m + itens soltos) / resumo de corte (chapas/barras comerciais a comprar + itens soltos) / lista de itens compactada (tudo, sem otimização) / itens soltos apenas (parafusos, arruelas, curvas... a categoria "Outro" — é o uso original da aba "LLI" do modelo, "Loose Load Items"). **A lista consolidada e a lista compactada saem em ordem alfabética por Descrição**; o resumo de corte mantém a ordem do plano de corte (mais útil ali do que ordem alfabética).
   - **Formato** (seção 6): Excel simples (planilha própria) / formato "Lista Preliminar" / **Lista consolidada (LLI)** — os dois últimos saem com o mesmo título, cabeçalho e formatação dos arquivos de referência, só os dados mudam. O formato **Lista consolidada** é um clone do arquivo de referência "LM Consolidada.xlsx": capa **sem logotipo, sem slogan e sem qualquer identificação de empresa, projeto ou pessoa**, com o título "LISTA DE MATERIAL CONSOLIDADA", e a lista na aba "LLI" com as 6 colunas Item No. | Especificação | Área total (m²) | Comprimento (m) | Material | Total QTY. A cada N itens é criada uma aba extra (LLI (2), LLI (3)...), com a área de impressão de cada aba ajustada ao número real de linhas.
   - No formato com **TitlePT + Spec/SPECPT separados** (Lista Preliminar, conteúdo "Resumo de corte"), TitlePT recebe a Especificação original que o usuário digitou na planilha (ex: "Chapa de Aço", "Tubo", "Perfil Estrutural") e Spec/SPECPT recebe o detalhe técnico (espessura/bitola + tamanho comercial escolhido) — igual à divisão da "LISTA PRELIMINAR" de referência original.
   - **Consolidado + Lista consolidada** gera a lista no layout do arquivo de referência do usuário ("LM Consolidada.xlsx"): Item No. | Especificação | Área total (m²) | Comprimento (m) | Material | Total QTY — cada linha preenche só a coluna que se aplica (chapa usa Área, perfil/tubo usa Comprimento, item solto usa Total QTY) e marca "-" nas outras. Os itens cortáveis (chapas + perfis/tubos, ordenados alfabeticamente) vão todos numa aba **"LLI"** só, sem paginar; os itens soltos (parafusos, arruelas, curvas etc., também ordenados alfabeticamente) vêm depois, em abas extras **"LLI (2)", "LLI (3)"...** — o Item No. continua contando sem reiniciar a cada aba nova. As abas são nomeadas pela posição, então uma lista **sem nenhum item cortável** (só parafusos, arruelas, curvas...) começa direto na **"LLI"**, sem deixar uma aba vazia na frente. A seção 6 tem um controle de **paginação dos itens soltos**: modo **automático** (estima quantas linhas cada descrição ocupa quebrada na largura da coluna e enche cada página até o limite de uma folha A4 impressa — itens com descrição mais longa cabem menos por página) ou **quantidade fixa** por página (você escolhe o número). O nome da especificação original (ex: "Tubo circular", "Perfil Estrutural") é adicionado antes da identidade do perfil/tubo quando ela ainda não menciona isso — assim "Ø48,30 SCH.40" vira "Tubo circular Ø48,30 SCH.40", mas "Tubo Ø12" SCH.80..." (que já começa com "Tubo") não fica duplicado.

### Barras com mais de um comprimento comercial

Cada grupo de barra/tubo tem uma caixa de seleção por comprimento comercial (6 m, 12 m) — os dois vêm marcados por padrão. Se só um estiver marcado, o corte usa só aquele tamanho; com mais de um marcado, a ferramenta escolhe o melhor comprimento pra cada barra nova (simulando o encaixe do restante da fila em cada opção antes de abrir a barra), então uma barra de 12m só é usada quando ela realmente aproveita bem o espaço — sobras pequenas fecham numa barra de 6m em vez de desperdiçar quase uma barra de 12m inteira.

## Como a descrição é interpretada

A ferramenta lê a coluna Descrição procurando por padrões como:

- `#1/2" (12,7 mm) x 301 x 130 mm` → chapa retangular, espessura 12,7 mm, 301×130 mm
- `Ø114,30 SCH.40 x 329,84 mm` → tubo circular Ø114,30 SCH.40, comprimento de corte 329,84 mm
- `#3/8" (9,3 mm) x Ø323,9 x 1422,50 mm` → tubo com parede 9,3 mm, Ø323,9 mm, comprimento 1422,50 mm
- `3/4" (19,05 mm) x Ø 482 mm` → chapa circular (disco), espessura 19,05 mm, Ø482 mm
- `3/4" (19,05 mm) x Ø1/2"` → chapa circular, espessura 19,05 mm (3/4"), Ø12,7 mm (1/2" — o diâmetro também pode vir em fração de polegada, não só em mm)

Itens que não seguem esses padrões aparecem em uma lista separada de "não interpretados", para ajuste manual da descrição na planilha — mas continuam saindo em todas as exportações como item avulso ("Outro"), com a quantidade certa, só sem área/comprimento calculado; nenhum item é descartado silenciosamente.

## Algoritmos

- **Chapas (2D):** heurístico de encaixe por prateleiras (shelf packing), com rotação de 90° permitida. Chapas circulares são encaixadas pelo quadrado que as envolve.
- **Barras/tubos (1D):** *first-fit decreasing* — ordena os cortes do maior para o menor e preenche as barras na ordem, considerando a perda de corte (serra) informada. Com mais de um comprimento comercial marcado, antes de abrir cada barra nova a ferramenta simula o encaixe guloso do restante da fila em cada tamanho disponível e escolhe o que dá o melhor aproveitamento — assim uma sobra pequena fecha numa barra menor em vez de abrir uma barra grande quase vazia.

Nenhum dos dois é o ótimo matemático absoluto (isso é um problema NP-difícil), mas são heurísticas padrão de mercado, com resultado tipicamente próximo do ótimo — suficiente para estimar quantidade de compra. Sempre confira com o encarregado de corte antes de fechar o pedido.

## Leitura e escrita de .xlsx

Não usa nenhuma biblioteca externa (SheetJS, ExcelJS etc.) — o `.xlsx` é lido e escrito na mão em JavaScript puro: o formato é um ZIP com XML dentro, e a descompressão usa a API nativa do navegador `DecompressionStream`. Isso funciona em qualquer navegador atual (Chrome, Edge, Firefox, Safari recentes); navegadores muito antigos podem não suportar.

Os formatos "Lista Preliminar" e "Lista consolidada", na seção **6 · Exportar**, funcionam clonando os arquivos de referência reais: o `.xlsx` original fica embutido na página em base64, é lido pelo mesmo leitor de ZIP, e só a área de dados da planilha é reescrita (título, cabeçalho, cores e estilos do modelo são preservados).

Os dois modelos embutidos foram preparados uma vez e **limpos antes de entrar no repositório** — eles guardam só a moldura da planilha (título, cabeçalho, estilos, largura de coluna e configuração de página), nunca dados de projeto:

- **Lista consolidada** — sobraram as abas "Cover Page" e "LLI" (essa vazia: o cabeçalho e uma linha guardando o estilo de cada coluna). Saíram as fórmulas (`calcChain.xml`), a lista de material do projeto de origem e os campos de autor. O arquivo de referência já não tinha logotipo nem menção a empresa, projeto ou pessoa, então **nada disso existe no modelo nem nos arquivos gerados** — não há sequer imagem dentro do pacote.
- **Lista Preliminar** — sobraram a linha de título e a linha de cabeçalho. As linhas de material do projeto de origem (que o gerador nunca usou: ele reescreve tudo a partir da linha 3), o histórico de revisão e o nome de quem salvou o arquivo foram removidos.

Os `.xlsx` de referência que deram origem aos modelos **não fazem parte deste repositório** (estão no `.gitignore`): eles carregam a lista de material completa de um projeto real. A ferramenta não precisa deles — os modelos já vão embutidos no `app.js`.

## Publicar no GitHub Pages

1. Suba esta pasta para um repositório no GitHub (o `index.html` na raiz do repositório, ou na pasta escolhida no passo 3).
2. **Settings → Pages** → escolha a branch e a pasta.
3. A página fica em `https://<seu-usuário>.github.io/<nome-do-repo>/`.

## Estrutura dos arquivos

- `index.html` — só a estrutura da página (marcação HTML).
- `styles.css` — todo o CSS (tema claro/escuro, layout, tabela editável, cartões de grupo, desenhos de corte).
- `app.js` — toda a lógica (parsing/agrupamento, interpretação da descrição, algoritmos de corte, leitura/escrita de `.xlsx`, geração das planilhas, wiring da interface) e os dois modelos de planilha embutidos em base64. Comentado por seção no topo do arquivo.
- `sw/` — auxiliar do SOLIDWORKS (Python → `lista-corte-sw.exe`); `.github/workflows/auxiliar-sw.yml` publica as Releases dele.
- `.gitignore` — mantém fora do repositório as planilhas de projeto real que deram origem aos modelos.

Os três arquivos precisam ficar na mesma pasta (é assim que o `index.html` os referencia). Nenhum dos dois (CSS/JS) usa bundler nem módulos — são carregados direto pela tag `<link>`/`<script>` do `index.html`.

## Rodar localmente

Abra `index.html` direto no navegador — não precisa de servidor nem instalação.

## Sobre o preview do Claude x a página publicada

O link de preview do Claude (o gerado ao conversar com o Claude sobre esse projeto) roda dentro de um sandbox que só libera download de alguns formatos (imagens, txt/json/md, docx/pptx/csv/html/svg/pdf) — **`.xlsx` não está nessa lista**, então os botões de exportar Excel não conseguem baixar nada ali, mesmo com a permissão concedida. Isso é uma limitação do preview, não um bug da ferramenta.

Para os downloads de `.xlsx` funcionarem, abra a ferramenta de uma dessas formas:
- direto o `index.html` no navegador (duplo clique no arquivo), ou
- pela página publicada no GitHub Pages, depois de seguir os passos acima.

Em qualquer uma dessas duas, o download funciona normalmente (é um `<a download>` comum, sem sandbox no meio).
