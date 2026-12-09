/*
 * Lista & Corte — lógica da aplicação.
 *
 * Tudo num arquivo só (sem módulos/bundler) pra rodar direto no navegador sem servidor nem
 * build — basta abrir index.html. Seções, em ordem:
 *   1. Tema claro/escuro
 *   2. Utilidades numéricas + parsing da colagem/Excel (linhas → grupos)
 *   3. Interpretação da descrição (chapa: espessura/dimensões; barra: bitola/comprimento)
 *   4. Encaixe 2D (chapas) e 1D (barras/tubos) — os dois algoritmos de corte
 *   5. Modelos .xlsx embutidos em base64 + leitura/escrita de .xlsx na mão (sem libs externas)
 *   6. Geradores de planilha (Excel simples / Lista Preliminar / Lista consolidada) e paginação
 *   7. Wiring da interface: tabela editável de itens agrupados, seções de otimização de
 *      corte (só aparecem para o conteúdo "Resumo de corte"), pré-visualização e exportação
 *
 * Ver README.md para o funcionamento do ponto de vista do usuário.
 */

/* ---------------- tema claro/escuro ---------------- */
const themeBtn = document.getElementById("themeBtn");
const themeIcon = document.getElementById("themeIcon");
const themeText = document.getElementById("themeText");
function readSavedTheme(){ try{ return localStorage.getItem("listaCorteTheme"); }catch(e){ return null; } }
function saveTheme(v){ try{ localStorage.setItem("listaCorteTheme", v); }catch(e){} }
function applyTheme(theme){
  document.documentElement.setAttribute("data-theme", theme);
  if(theme==="dark"){ themeIcon.textContent="☾"; themeText.textContent="Tela escura"; }
  else { themeIcon.textContent="☀"; themeText.textContent="Tela clara"; }
  // o nome acessível começa pelo texto visível (WCAG 2.5.3) e diz o que o clique faz
  themeBtn.setAttribute("aria-label", themeText.textContent + " — trocar para tela " + (theme==="dark" ? "clara" : "escura"));
}
applyTheme(readSavedTheme() || "light");
themeBtn.addEventListener("click", ()=>{
  const cur = document.documentElement.getAttribute("data-theme")==="dark" ? "dark" : "light";
  const next = cur==="dark" ? "light" : "dark";
  applyTheme(next); saveTheme(next);
});

/* ---------------- utilidades numéricas ---------------- */
function fmt(v, d=2){
  if(v==null || isNaN(v)) return "—";
  return Number(v).toLocaleString("pt-BR", {minimumFractionDigits:d, maximumFractionDigits:d});
}
function toNumBR(s){
  if(s==null) return NaN;
  if(typeof s === "number") return s;      // célula numérica do .xlsx: já é número
  s = String(s).trim();
  // "0.495" não é milhar (milhar nunca começa com zero): é decimal com ponto
  if(/^[1-9]\d{0,2}(\.\d{3})+(,\d+)?$/.test(s) || /^\d{1,3}(,\d+)$/.test(s)) s = s.replace(/\./g,"").replace(",", ".");
  else s = s.replace(",", ".");
  return parseFloat(s);
}
function toNumFlex(s){ return parseFloat(String(s).replace(",", ".")); }

// Cada documento escreve número de um jeito: "13,2" (padrão brasileiro), "13.2" ou
// "8.912 kg" (exportação do SolidWorks, com a unidade junto). O separador decimal é decidido
// pela COLUNA inteira, não célula a célula — "1.264" sozinho é ambíguo, mas numa coluna em
// que também aparece "0.36199999" ou "13.2" ele só pode ser decimal.
function decimalDaColuna(valores){
  let ponto = false;
  for(const v of valores){
    if(v==null || typeof v === "number") continue;
    const s = String(v).trim();
    if(/\d,\d/.test(s)) return ",";
    if(/^0\.\d/.test(s) || /\d\.\d{1,2}(?!\d)/.test(s) || /\d\.\d{4,}/.test(s)) ponto = true;
  }
  return ponto ? "." : ",";
}
// número de uma célula, tirando a unidade escrita junto ("8.912 kg", "1855 mm", "0,09 m²")
function lerNumero(v, dec){
  if(v==null) return NaN;
  if(typeof v === "number") return v;
  const s = String(v).trim().replace(/\s*(kg|g|m²|m2|mm²|mm2|m|mm|un|pç|pc|pcs)\.?$/i, "");
  if(dec === ".") return parseFloat(s.replace(/,/g, ""));
  return toNumBR(s);
}

// "-", "–", "n/a", vazio: valor não informado na planilha. Numa lista de material isso é
// comum na coluna Massa (junta, parafuso, tampão: o desenhista não preenche o peso) e não
// pode fazer a linha ser descartada — o item existe e tem que ser comprado do mesmo jeito.
const SEM_VALOR_RE = /^\s*(-+|–|—|n\/?a|na|nd|n\.d\.?|\?)\s*$/i;
function semValor(s){ return s==null || String(s).trim()==="" || SEM_VALOR_RE.test(String(s)); }
// massa: não informada vira 0 (a lista continua somando o resto)
function massaDaCelula(v, dec){
  if(semValor(v)) return 0;
  const n = lerNumero(v, dec);
  return isNaN(n) ? 0 : n;
}
// quantidade: não informada vira 1 (linha de conjunto ou campo em branco), e quem chamou
// recebe o aviso para conferir
function qtdDaCelula(v, dec){
  if(semValor(v)) return {qtd:1, suposta:true};
  const n = lerNumero(v, dec);
  if(isNaN(n)) return {qtd:1, suposta:true};
  return {qtd:n, suposta:false};
}

// Por onde a lista é ordenada. A escolha fica na seção 2, em botões, e vale para a tela e
// para todas as exportações — só o resumo de corte não obedece, porque ali a ordem é a do
// plano de corte, que é o que serve para quem vai cortar.
const CAMPOS_DE_ORDEM = [
  {campo:"documento",    rotulo:"Documento"},
  {campo:"item",         rotulo:"Item"},
  {campo:"especificacao",rotulo:"Especificação"},
  {campo:"descricao",    rotulo:"Descrição"},
  {campo:"material",     rotulo:"Material"},
  {campo:"qtd",          rotulo:"Qtd"},
  {campo:"massa",        rotulo:"Massa"},
];
let ordemDaLista = (function(){
  try{
    const salvo = JSON.parse(localStorage.getItem("listaCorteOrdem2") || "null");
    if(salvo && CAMPOS_DE_ORDEM.some(c=>c.campo===salvo.campo)) return {campo:salvo.campo, sentido:salvo.sentido===-1?-1:1};
    // preferência gravada pela versão anterior, que só tinha duas opções
    const antigo = localStorage.getItem("listaCorteOrdem");
    if(antigo==="alfabetica") return {campo:"descricao", sentido:1};
  }catch(e){}
  return {campo:"documento", sentido:1};
})();
function setOrdemDaLista(campo, sentido){
  if(!CAMPOS_DE_ORDEM.some(c=>c.campo===campo)) campo = "documento";
  ordemDaLista = {campo, sentido: sentido===-1 ? -1 : 1};
  try{ localStorage.setItem("listaCorteOrdem2", JSON.stringify(ordemDaLista)); }catch(e){}
}

// o item pode estar na própria linha ou só na linha de origem que deu forma ao grupo
function itemDaLinha(r){
  if(r.item) return String(r.item);
  const o = r.origem && r.origem[0];
  return o && o.item ? String(o.item) : "";
}
function textoParaOrdem(r, campo){
  if(campo==="item") return itemDaLinha(r);
  return String(r[campo] || "");
}
function numeroParaOrdem(r, campo){
  const v = Number(r[campo]);
  return Number.isFinite(v) ? v : null;
}
// ordem em que as linhas apareceram no documento de origem: é assim que a lista sai por
// padrão, para bater com a lista que a pessoa recebeu (as listas de material seguem a
// sequência de montagem do desenho, não a ordem alfabética)
function compararPorDocumento(a, b){
  const oa = Number(a.ordem), ob = Number(b.ordem);
  if(Number.isFinite(oa) && Number.isFinite(ob) && oa!==ob) return oa-ob;
  if(Number.isFinite(oa) !== Number.isFinite(ob)) return Number.isFinite(oa) ? -1 : 1;
  return String(a.descricao||"").localeCompare(String(b.descricao||""), "pt-BR", {sensitivity:"base"});
}
// compara pelo campo escolhido; empate cai sempre na ordem do documento, para a lista não
// embaralhar a cada reagrupamento
function compararLinhas(a, b){
  const {campo, sentido} = ordemDaLista;
  if(campo==="documento") return compararPorDocumento(a, b);
  let d = 0;
  if(campo==="qtd" || campo==="massa"){
    const na = numeroParaOrdem(a, campo), nb = numeroParaOrdem(b, campo);
    if(na===null && nb===null) d = 0;
    else if(na===null) d = 1;            // sem valor vai para o fim, nos dois sentidos
    else if(nb===null) d = -1;
    else d = na - nb;
    if(na!==null && nb!==null) d *= sentido;
  }else{
    const ta = textoParaOrdem(a, campo), tb = textoParaOrdem(b, campo);
    if(!ta && !tb) d = 0;
    else if(!ta) d = 1;
    else if(!tb) d = -1;
    else d = ta.localeCompare(tb, "pt-BR", {sensitivity:"base", numeric:true}) * sentido;
  }
  return d || compararPorDocumento(a, b);
}
function ordenarLista(rows){
  return [...rows].sort(compararLinhas);
}

/* ---------------- extra (% a mais) por item agrupado ---------------- */
// Depois que a lista está consolidada, cada item agrupado pode levar uma porcentagem a mais —
// a folga/perda de obra que se compra junto: deu 100 parafusos, com 10% de extra viram 110.
// O percentual mora no próprio grupo (`extraPct`) e nada é somado na Qtd editável: `lastGrouped`
// continua guardando os valores BASE (os que a pessoa edita na seção 2) e a quantidade final é
// calculada na hora por quem precisa dela. Todo o resto da ferramenta (otimização de corte,
// pré-visualização e exportações) consome cópias dos grupos já com o extra embutido — ver
// groupsWithExtra().
function extraPctOf(g){
  const p = Number(g && g.extraPct);
  return isFinite(p) ? p : 0;
}
// quantidade base + extra. Quantidade inteira (o caso normal: 100 parafusos) é arredondada
// PARA CIMA — não dá pra comprar 107,5 parafusos, e arredondar pra baixo comeria justamente a
// folga que a pessoa acabou de pedir. Quantidade já fracionária (resultado de um rateio entre
// linhas de origem) continua fracionária, com 2 casas.
function qtdComExtra(qtd, pct){
  const base = Number(qtd)||0;
  const p = Number(pct)||0;
  if(!p) return base;
  const v = Math.max(0, base * (1 + p/100));
  return Number.isInteger(base) ? Math.ceil(v - 1e-9) : Math.round(v*100)/100;
}
// a massa acompanha a quantidade na mesma proporção — 10% de peças a mais pesam 10% a mais.
function massaComExtra(g){
  const base = Number(g.qtd)||0;
  const massa = Number(g.massa)||0;
  const pct = extraPctOf(g);
  if(!pct) return massa;
  if(base>0) return massa * (qtdComExtra(base, pct) / base);
  return massa * (1 + pct/100);
}
// cópia do grupo com Qtd/Massa já somadas do extra (sem extra, devolve o próprio grupo)
function groupWithExtra(g){
  const pct = extraPctOf(g);
  if(!pct) return g;
  return {...g, qtd: qtdComExtra(g.qtd, pct), massa: massaComExtra(g)};
}
function groupsWithExtra(list){ return list.map(groupWithExtra); }

/* ---------------- colunas reconhecidas pelo cabeçalho ---------------- */
// As listas de material não vêm todas com as colunas na mesma ordem nem com os mesmos nomes:
// uma traz "Item | Qtd. | Título | Especificação | Material | Massa", outra troca Material de
// lugar, outra chama o detalhe de "Descrição". Aqui o cabeçalho é lido pelo NOME de cada
// coluna, então listas diferentes se juntam na mesma consolidação sem embaralhar campo.
// Além dos papéis de texto, a lista pode trazer valores já calculados pelo desenho
// (Comprimento unitário, Área unitária, Massa unitária) — eles têm prioridade sobre o que a
// ferramenta conseguiria deduzir da descrição.
const COLUNAS_CONHECIDAS = [
  {campo:"item",         termos:["item no","item nº","item n","item", "pos.", "posicao", "posição", "ref"]},
  {campo:"qtd",          termos:["qtd","qtde","quant","quantidade","quantity","qty","q."]},
  {campo:"codigo",       termos:["part number","part no","part n","part","codigo","cod.","cod","p/n","pn","numero da peca"]},
  {campo:"titulo",       termos:["titulo","título","title","denominacao","denominação","nome","name","part name","tipo","componente"]},
  {campo:"especificacao",termos:["especificacao","especificação","spec","specification","especificacoes","especificações"]},
  {campo:"descricao",    termos:["descricao","descrição","description","detalhe","observacao","observação"]},
  {campo:"dimensoes",    termos:["dimensoes","dimensions","dimension","dimensao","medidas","medida","size","tamanho"]},
  {campo:"comprimento",  termos:["comprimento","comp.","length","compr."]},
  {campo:"area",         termos:["area","área","superficie"]},
  {campo:"material",     termos:["material","mat.","materia prima","matéria-prima"]},
  {campo:"acabamento",   termos:["acabamento","tratamento","treating","treatment","finish","coating","revestimento","pintura"]},
  {campo:"norma",        termos:["norma","standard","norm"]},
  {campo:"massa",        termos:["massa","mass","peso","weight","kg"]}
];
// a coluna numérica vale por peça ou pelo total da linha? O título diz ("Massa unitária",
// "Peso total"). Sem qualificador: "Massa"/"Peso" das listas em português são o total da
// linha (é como a ferramenta sempre leu); "Mass"/"Weight" do SolidWorks são por peça — a
// propriedade de massa do componente —, e área/comprimento de peça são sempre por peça.
function modoDaColuna(titulo, campo){
  const t = normCabec(titulo);
  if(/\btotal\b/.test(t)) return "total";
  if(/\bunit|\bunid|\bun\b|\bpor peca\b|\beach\b|\bea\b/.test(t)) return "unit";
  if(campo==="massa") return /^(mass|weight)\b/.test(t) ? "unit" : "total";
  return "unit";
}
// unidade escrita no título: "Comprimento (mm)", "Área (mm²)" — o padrão é m e m²
function escalaDaColuna(titulo, campo){
  const t = String(titulo||"").toLowerCase();
  if(campo==="comprimento") return /\bmm\b/.test(t) ? 1/1000 : /\bcm\b/.test(t) ? 1/100 : 1;
  if(campo==="area") return /mm²|mm2/.test(t) ? 1/1e6 : /cm²|cm2/.test(t) ? 1/1e4 : 1;
  if(campo==="massa") return /\(\s*t\s*\)|\bton\b/.test(t) ? 1000 : /\(\s*g\s*\)/.test(t) ? 1/1000 : 1;
  return 1;
}
function normCabec(s){
  return String(s==null?"":s).toLowerCase()
    .normalize("NFD").replace(/[\u0300-\u036f]/g,"")
    .replace(/\[.*?\]|\(.*?\)/g," ")       // tira "[kg]", "(mm)"
    .replace(/[^a-z0-9º°.\/ ]/g," ")
    .replace(/\s+/g," ").trim();
}
// devolve {mapa:{campo:índice}, titulos:[...], achados:n} para uma linha de cabeçalho
function lerCabecalho(linha){
  const mapa = {}; const titulos = [];
  let achados = 0;
  (linha||[]).forEach((celula, i) => {
    const txt = normCabec(celula);
    titulos[i] = String(celula==null?"":celula).trim();
    if(!txt) return;
    for(const {campo, termos} of COLUNAS_CONHECIDAS){
      if(mapa[campo]!==undefined) continue;
      if(termos.some(t => txt===t || txt.startsWith(t+" ") || txt===t+"." || txt.replace(/\.$/,"")===t)){
        mapa[campo] = i; achados++; return;
      }
    }
  });
  return {mapa, titulos, achados};
}
// procura o cabeçalho nas primeiras linhas; se não achar, assume a ordem clássica da
// ferramenta (Item, Qtd, Especificação, Descrição, Material, Massa)
const MAPA_PADRAO = {item:0, qtd:1, especificacao:2, descricao:3, material:4, massa:5};
// papéis usados no cálculo: `tipo` (Chapa, Tubo, Junta…) e `detalhe` (a medida/especificação).
// Cada documento nomeia as colunas do seu jeito; aqui elas viram sempre os mesmos dois papéis.
function papeisDaLinha(valores){
  const titulo = String(valores.titulo || "").trim();
  const esp = String(valores.especificacao || "").trim();
  const desc = String(valores.descricao || "").trim();
  if(titulo && desc)  return {tipo:titulo, detalhe:desc};          // Título + Descrição
  if(titulo && esp)   return {tipo:titulo, detalhe:esp};           // Título + Especificação (listas de material usuais)
  if(esp && desc)     return {tipo:esp,    detalhe:desc};          // Especificação + Descrição (formato antigo da ferramenta)
  const unica = titulo || esp || desc;                             // só uma coluna de texto:
  return {tipo:unica, detalhe:unica};                              // ela serve de tipo e de detalhe
}
// Palavras que dizem O QUE a peça é. Servem para achar, entre as colunas de texto, a que
// traz o tipo — num BOM do SolidWorks é a "DESCRIPTION" ("CHAPA", "PARAFUSO SEXTAVADO"),
// enquanto a "Specification" traz a norma ("ISO 4017") e a "Dimensions" traz a medida.
const PALAVRAS_DE_TIPO = ["chapa","perfil","cantoneira","barra","tubo","viga","vergalh","parafuso","porca",
  "arruela","abracadeira","junta","flange","prisioneiro","eslinga","cabo","grade","curva","luva","niple",
  "valvula","placa","suporte","pino","rebite","chumbador","tampa","anel","trilho","eletroduto","cotovelo","te "];
function pontosDeTipo(valores){
  let pontos = 0, n = 0;
  for(const v of valores){
    const s = normCabec(v);
    if(!s) continue;
    n++;
    if(PALAVRAS_DE_TIPO.some(p => s.startsWith(p) || s.includes(" "+p))) pontos += 2;
    if(!/\d/.test(s)) pontos += 1;
  }
  return n ? pontos/n : -1;
}
// Com uma coluna própria de medidas (Dimensions / Dimensões / Medidas), ela é o detalhe, e o
// tipo é a coluna de texto que mais parece nome de peça. As outras colunas de texto (a norma,
// no BOM do SolidWorks) viram complemento: entram na chave de agrupamento, porque arruela
// DIN 25201 e arruela DIN 25201-4 não são a mesma peça.
function resolverPapeis(tabela, inicio, mapa){
  if(mapa.dimensoes === undefined) return null;
  const candidatos = ["titulo","descricao","especificacao"].filter(c => mapa[c] !== undefined);
  if(!candidatos.length) return {tipo:null, complemento:[]};
  const pontos = c => pontosDeTipo(tabela.slice(inicio).map(l => (l||[])[mapa[c]]));
  const tipo = candidatos.reduce((a, b) => pontos(b) > pontos(a) ? b : a);
  return {tipo, complemento: candidatos.filter(c => c !== tipo)};
}
// é chapa/perfil/tubo (cortado de material comercial)?
function tipoCortavel(tipo){
  const s = String(tipo||"").toLowerCase();
  return s.includes("chapa") || BARRA_KEYWORDS.some(k => s.includes(k));
}
// O desenho às vezes deixa a espessura ou o tamanho da chapa só no código da peça
// ("CHAPA-3-8IN-2" = 3/8", "CHAPA-300x300" = 300 × 300) e a coluna de medida vem pela metade
// ("120mm x 230mm", só "1/2\""). Sem a espessura, duas chapas de 120 × 230 de espessuras
// diferentes cairiam no mesmo grupo — então o que faltar é completado a partir do código.
function completarChapaPeloCodigo(detalhe, codigo){
  const cod = String(codigo||"");
  if(!cod) return detalhe;
  let d = String(detalhe||"").trim();
  const temEspessura = /\d+\s*\/\s*\d+\s*"|\(\s*\d+(?:[.,]\d+)?\s*mm\s*\)|#\s*\d/.test(d);
  if(!temEspessura){
    const m = cod.match(/(?:^|[^\d])(\d{1,2})-(\d{1,2})\s*IN\b/i) || cod.match(/(\d{1,2})\s*\/\s*(\d{1,2})\s*"/);
    if(m && Number(m[2])) d = `#${m[1]}/${m[2]}"` + (d ? " x " + d : "");
  }
  const semFracao = d.replace(/#?\d+(?:\.\d+)?\s*\/\s*\d+\s*"/g, " ").replace(/\(\s*\d+(?:[.,]\d+)?\s*mm\s*\)/gi, " ");
  const numeros = semFracao.match(/\d+(?:[.,]\d+)?/g) || [];
  if(numeros.length < 2 && !/Ø/.test(d)){
    const m = cod.match(/(\d{2,4})\s*[xX×]\s*(\d{2,4})/);
    if(m) d = `${d} x ${m[1]} x ${m[2]} mm`.trim();
  }
  return d;
}

/* ---------------- item escrito à mão, em texto livre ---------------- */
// "TUBO Ø1.1/2'' SCH. 40 ASME B 36.10 ASTM A106 Gr.B - Comprimento total 113,7 m" vira
// Título "Tubo" · Especificação "Ø1.1/2\" SCH.40" · Norma "ASME B36.10" · Material
// "ASTM A106 Gr.B" · comprimento total 113,7 m. O que vem com rótulo ("Qtd: 4", "Material:
// AISI 316", "Massa 12 kg") vale como dito; o resto é reconhecido pelo formato.
const NUM_RE = "(\\d+(?:[.,]\\d+)?)";
const NORMA_RE = /\b(?:(?:ASME|ANSI)\s*B\s*\d+(?:\.\d+)*M?|(?:DIN|ISO|NBR|EN|MSS\s*SP|BS|JIS)\s*[-\s]?\d+(?:[-.]\d+)*[A-Z]?|API\s*\d+[A-Z]*)\b/gi;
const MATERIAL_RES = [
  /\bASTM\s*A\s*-?\d+[A-Z]?(?:\s*(?:Gr\.?|Grau|Grade)\s*[A-Z0-9]+)*(?:\s*TP\s*\d+L?)?\b/i,
  /\b(?:AISI|SAE|ABNT)\s*\d{3,4}[A-Z]?\b/i,
  /\bA\s?(?:36|572(?:\s*Gr\.?\s*50)?|131(?:\s*Gr\.?\s*[A-Z]{2}\d+)?)\b/i,
  /\ba[çc]o\s+(?:carbono|inox(?:id[aá]vel)?|galvanizado|liga|ferramenta)\b/i,
  /\b(?:inox|alum[ií]nio|lat[aã]o|cobre|nylon|poliamida|PVC|PEAD|borracha|neoprene)\b/i,
];
// unidades aceitas no texto escrito, e o fator para a unidade de trabalho (m, m², kg)
const FATOR_COMP = {mm:0.001, cm:0.01, m:1, km:1000, pol:0.0254, ft:0.3048};
const FATOR_AREA = {"mm²":1e-6, "cm²":1e-4, "m²":1};
const FATOR_MASSA = {g:0.001, kg:1, t:1000};
const UNID_COMP_RE = /(mm|cm|km|metros?|mts?|m|pol(?:egadas?)?|"|in|ft|p[ée]s)(?![²2\p{L}\/])/iu;
const UNID_AREA_RE = /(mm²|mm2|cm²|cm2|m²|m2)/i;
const UNID_MASSA_RE = /(kg|g|toneladas?|ton|t)(?![\p{L}\/])/iu;
function normUnidade(u){
  const s = String(u||"").toLowerCase();
  if(/^(metros?|mts?|m)$/.test(s)) return "m";
  if(/^(pol|polegadas?|"|in)$/.test(s)) return "pol";
  if(/^(ft|p[ée]s)$/.test(s)) return "ft";
  if(/^mm(²|2)$/.test(s)) return "mm²";
  if(/^cm(²|2)$/.test(s)) return "cm²";
  if(/^m(²|2)$/.test(s)) return "m²";
  if(/^(t|ton|toneladas?)$/.test(s)) return "t";
  return s;
}
// unidade escrita logo depois do último número do trecho (null = não escrita)
function unidadeEscrita(trecho, re){
  const m = String(trecho).match(new RegExp("\\d\\s*" + re.source + "\\s*$", re.flags));
  return m ? normUnidade(m[1]) : null;
}
function tituloCurto(s){
  const t = String(s||"").trim();
  // "TUBO" escrito todo em maiúscula fica "Tubo", como nas listas de material
  return t && t === t.toUpperCase() && /[A-ZÀ-Ú]{2}/.test(t) ? t.charAt(0) + t.slice(1).toLowerCase() : t;
}
function interpretarItemEscrito(texto){
  let s = " " + String(texto||"")
    .replace(/[″”“]|''|´´|``/g, '"').replace(/[′’‘]/g, "'")
    .replace(/[\r\n]+/g, " ; ") + " ";
  const achado = {qtd:null, massa:null, massaUnit:false, material:"", norma:[], comprimento:null,
                  comprimentoTotal:false, area:null, areaTotal:false, unidadeComprimento:null, suposto:[]};
  const tirar = re => { const m = s.match(re); if(m) s = s.replace(m[0], " ; "); return m; };

  // valores com rótulo. A unidade escrita manda: "113.7 m" é metro, "6000 mm" é milímetro,
  // "600 cm", "20 ft", "12 pol" também valem. Sem unidade, a prévia avisa o que foi suposto.
  let m;
  const UC = UNID_COMP_RE.source, UA = UNID_AREA_RE.source, UM = UNID_MASSA_RE.source;
  if((m = tirar(new RegExp(`\\b(?:comprimento|compr\\.?|comp\\.?)\\b([^\\d;]*?)[:=\\-–]?\\s*${NUM_RE}\\s*(?:${UC})?`, "iu")))){
    const unid = unidadeEscrita(m[0], UNID_COMP_RE);
    // "total" no rótulo: total; "unitário"/"cada": por peça; sem nada, decide lá embaixo
    achado.comprimentoTotal = /total/i.test(m[1]) ? true : /unit|por pe[çc]a|cada/i.test(m[1]) ? false : null;
    achado.comprimento = toNumBR(m[2]);
    achado.unidadeComprimento = unid;               // null = não escrita (resolvida lá embaixo)
  }
  if((m = tirar(new RegExp(`\\b(?:[áa]rea)\\b([^\\d;]*?)[:=\\-–]?\\s*${NUM_RE}\\s*(?:${UA})?`, "iu")))){
    const unid = unidadeEscrita(m[0], UNID_AREA_RE);
    achado.area = toNumBR(m[2]) * (unid ? FATOR_AREA[unid] : 1);
    achado.areaTotal = !/unit|por pe[çc]a|cada/i.test(m[1]);
    if(!unid) achado.suposto.push("área sem unidade: considerei m²");
  }
  if((m = tirar(new RegExp(`\\b(?:massa|peso)\\b([^\\d;]*?)[:=\\-–]?\\s*${NUM_RE}\\s*(?:${UM})?`, "iu")))){
    const unid = unidadeEscrita(m[0], UNID_MASSA_RE);
    achado.massa = toNumBR(m[2]) * (unid ? FATOR_MASSA[unid] : 1);
    achado.massaUnit = /unit|por pe[çc]a|cada/i.test(m[1]);
    if(!unid) achado.suposto.push("massa sem unidade: considerei kg");
  }
  if((m = tirar(new RegExp(`\\b(?:qtd|qtde|quant(?:idade)?)\\.?\\s*[:=\\-–]?\\s*${NUM_RE}`, "i")))) achado.qtd = toNumBR(m[1]);
  if((m = tirar(/\bmaterial\s*[:=\-–]\s*([^;]+)/i))) achado.material = m[1].trim();
  if((m = tirar(/\bnorma\s*[:=\-–]\s*([^;]+)/i))) achado.norma.push(m[1].trim());
  // comprimento solto, sem rótulo, mas com unidade de comprimento que não é mm (a medida da
  // peça é escrita em mm): "- 113,7 m", "113.7 metros", "600 cm", "40 ft" = comprimento total
  if(achado.comprimento==null && (m = tirar(new RegExp(`(?:^|[\\s\\-–:;])${NUM_RE}\\s*(cm|km|metros?|mts?|m|ft|p[ée]s)(?![²2\\p{L}\\/])`, "iu")))){
    achado.comprimento = toNumBR(m[1]); achado.unidadeComprimento = normUnidade(m[2]); achado.comprimentoTotal = true;
  }
  // "12 kg", "1,2 t" soltos: massa total da linha ("kg/m" é massa linear, fica na medida)
  if(achado.massa==null && (m = tirar(new RegExp(`${NUM_RE}\\s*(kg|t|ton|toneladas?)(?![\\p{L}\\/]|\\s*\\/)`, "iu")))){
    achado.massa = toNumBR(m[1]) * FATOR_MASSA[normUnidade(m[2])];
  }
  // quantidade no começo: "4 TUBO ...", "4x Chapa ...", "4 pç Arruela ..."
  if(achado.qtd==null && (m = tirar(/^\s*(\d+)\s*(?:x|un\.?|unid\.?|p[çc]s?\.?|pe[çc]as?)?\s+(?![xX]\s*\d)(?=[A-Za-zÀ-ú])/i))) achado.qtd = Number(m[1]);
  // ... ou no fim: "... 4 pç", "... 4 un"
  if(achado.qtd==null && (m = tirar(/(\d+)\s*(?:un\.?|unid\.?|p[çc]s?\.?|pe[çc]as?)\s*;?\s*$/i))) achado.qtd = Number(m[1]);

  // comprimento sem "total" nem "unitário": com quantidade escrita é o de cada peça
  // ("4 Tubo ... comprimento 6000 mm"); sem quantidade é o total da linha
  if(achado.comprimento!=null && achado.comprimentoTotal==null) achado.comprimentoTotal = achado.qtd==null;
  // sem unidade: total de linha é metragem (m); comprimento de peça é o das listas (mm)
  if(achado.comprimento!=null){
    let u = achado.unidadeComprimento;
    if(!u){
      u = achado.comprimentoTotal ? "m" : "mm";
      achado.suposto.push(`comprimento sem unidade: considerei ${u}`);
    }
    achado.unidadeComprimento = u;
    achado.comprimento *= FATOR_COMP[u];            // sempre em metros daqui para frente
  }

  // norma e material pelo formato
  for(const n of (s.match(NORMA_RE) || [])){ achado.norma.push(n.replace(/\s+(?=\d)/, " ").replace(/B\s+(?=\d)/i, "B")); s = s.replace(n, " ; "); }
  if(!achado.material){
    for(const re of MATERIAL_RES){ if((m = tirar(re))){ achado.material = m[0].trim(); break; } }
  }

  // o que sobrou: o tipo são as primeiras palavras sem número; o resto é a medida
  const resto = s.split(";").map(p => p.replace(/\s+/g, " ").trim()).filter(p => p && !/^[-–,.]+$/.test(p)).join(" ")
    .replace(/\s+[-–,]\s*$/, "").replace(/^[-–,]\s*/, "").trim();
  const palavras = resto.split(" ");
  const tipoPal = [];
  for(const [i, p] of palavras.entries()){
    if(/\d|^[Ø#"]|^x$/i.test(p)) break;
    if(i > 0 && p.length < 3 && !/^(de|da|do|em)$/i.test(p)) break;
    tipoPal.push(p);
  }
  let tipo = tituloCurto(tipoPal.join(" "));
  let descricao = palavras.slice(tipoPal.length).join(" ").replace(/^[-–,:]\s*/, "").trim();
  if(!tipo){ tipo = descricao; }
  if(!descricao) descricao = tipo;
  return {...achado, tipo, descricao, norma: achado.norma.join(" · ")};
}
// linhas escritas: cada linha é um item, a não ser que comece com um rótulo ("Comprimento
// total...", "Qtd: 4", "Material: ...") — aí ela completa o item de cima
const ROTULO_CONTINUA_RE = /^\s*(comprimento|compr\.?|comp\.?|qtd|qtde|quantidade|quant\.?|material|massa|peso|[áa]rea|norma|total)\b/i;
function blocosDeTextoLivre(text){
  const blocos = [];
  for(const linha of String(text||"").split(/\r\n|\r|\n/)){
    if(!linha.trim()){ blocos.push(null); continue; }
    const ultimo = blocos[blocos.length-1];
    if(ultimo && ROTULO_CONTINUA_RE.test(linha)) ultimo.push(linha);
    else blocos.push([linha]);
  }
  return blocos.filter(Boolean).map(b => b.join("\n"));
}
const COLUNAS_TEXTO_LIVRE = [
  {campo:"item",titulo:"Item"},{campo:"qtd",titulo:"Qtd."},{campo:"titulo",titulo:"Título"},
  {campo:"especificacao",titulo:"Especificação"},{campo:"norma",titulo:"Norma"},
  {campo:"comprimento",titulo:"Comprimento total (m)"},{campo:"area",titulo:"Área total (m²)"},
  {campo:"material",titulo:"Material"},{campo:"massa",titulo:"Massa (kg)"}];
function lerTextoLivre(text, fonte){
  const rows = [], problems = [], lidos = [];
  blocosDeTextoLivre(text).forEach((bloco, i) => {
    const it = interpretarItemEscrito(bloco);
    if(isJunkRow(it.tipo) && isJunkRow(it.descricao)) return;
    const qtd = it.qtd!=null && it.qtd>0 ? it.qtd : 1;
    if(it.qtd==null && it.comprimento==null && it.area==null)
      problems.push(`Item ${i+1} ("${it.tipo}"): quantidade não escrita — entrou como 1, confira.`);
    const massa = it.massa!=null ? it.massa * (it.massaUnit ? qtd : 1) : 0;
    const medidas = {massaUnit:false};
    // comprimento e área escritos como total da linha: guardados por peça, como os das
    // planilhas, e marcados como corrida contínua (vira barras inteiras + a sobra no corte)
    if(it.comprimento > 0){
      medidas.comprimento = it.comprimentoTotal ? it.comprimento/qtd : it.comprimento;
      medidas.comprimentoModo = "total";
      medidas.continuo = it.comprimentoTotal;
    }
    if(it.area > 0){ medidas.area = it.areaTotal ? it.area/qtd : it.area; medidas.areaModo = "total"; }
    let descricao = it.descricao;
    if(it.norma && !tipoCortavel(it.tipo) && descricao !== it.tipo) descricao = `${descricao} · ${it.norma}`;
    rows.push(buildRow("", qtd, it.tipo, descricao, it.material, massa, i+1, fonte, {
      secao:false, massaAusente: it.massa==null, extras:{}, medidas,
      complemento: normalizeText(it.norma),
      campos: COLUNAS_TEXTO_LIVRE.map(c => c.campo),
      bruto: {item:"", titulo: normalizeText(it.tipo), especificacao: normalizeText(it.descricao),
              norma: normalizeText(it.norma), material: normalizeText(it.material)}
    }));
    lidos.push(it);
  });
  // só as colunas que algum item escrito preencheu (Norma, Comprimento, Área são opcionais)
  const usadas = COLUNAS_TEXTO_LIVRE.filter(c =>
    c.campo==="norma" ? lidos.some(it => it.norma) :
    c.campo==="comprimento" ? lidos.some(it => it.comprimento!=null) :
    c.campo==="area" ? lidos.some(it => it.area!=null) : true);
  const cabecalho = {titulos: usadas.map(c => c.titulo),
                     mapa: Object.fromEntries(usadas.map((c, i) => [c.campo, i])), achado:true};
  registrarColunas(cabecalho, fonte);
  return {rows, problems, cabecalho, lidos, textoLivre:true};
}
/* ---------------- ajuda para escrever: exemplo com as palavras-chave + prévia ao vivo ---------------- */
// Cada campo tem uma cor; o mesmo código de cor pinta o exemplo, a tabela de resultado, a
// lista de palavras-chave e a prévia do que a pessoa está digitando — dá para ver na hora
// qual pedaço do texto foi parar em qual coluna.
const CAMPOS_ESCRITA = [
  {k:"qtd",   rotulo:"Qtd",           como:"número no começo, ou com rótulo", ex:["4 TUBO…","4x","4 pç","Qtd: 4"]},
  {k:"tit",   rotulo:"Título",        como:"as primeiras palavras, antes do primeiro número ou Ø/#", ex:["TUBO","Chapa","Tubo Retangular","Cantoneira"]},
  {k:"esp",   rotulo:"Especificação", como:"a medida: tudo o que sobra", ex:["Ø1.1/2'' SCH. 40","#1/4\" (6,35 mm) x 630 x 455 mm","L 2\" x 2\" x 1/4\""]},
  {k:"norma", rotulo:"Norma",         como:"sigla de norma + número, ou com rótulo", ex:["ASME B 36.10","ANSI B16.5","DIN 934","ISO 4017","NBR 5590","Norma: …"]},
  {k:"mat",   rotulo:"Material",      como:"especificação de material, ou com rótulo", ex:["ASTM A106 Gr.B","AISI 316","A36","A572 Gr.50","aço carbono","inox","Material: …"]},
  {k:"med",   rotulo:"Comprimento / Área / Massa", como:"com rótulo; \"total\" = da linha toda, \"unitário\" = por peça", ex:["Comprimento total 113,7 m","- 113,7 m","Comprimento 6000 mm","Área total 3,2 m²","Massa 12 kg","Massa unitária 1,1 kg"]},
  {k:"un",    rotulo:"Unidade", como:"a unidade escrita manda — 113.7 m é metro, 113,7 mm é milímetro. Sem unidade: comprimento total em m, por peça em mm, área em m², massa em kg (a prévia avisa)",
              ex:["mm","cm","m / metros","km","pol / \"","ft","mm² · cm² · m²","g · kg · t"]},
];
const EXEMPLOS_ESCRITA = {
  // uma linha só (campo da seção 2)
  quick: [[["qtd","4"],["tit","TUBO"],["esp","Ø1.1/2'' SCH. 40"],["norma","ASME B 36.10"],["mat","ASTM A106 Gr.B"],["med","- Comprimento total 113,7 m"]],
          [["qtd","2"],["tit","Chapa"],["esp","#1/4\" (6,35 mm) x 630 x 455 mm"],["mat","AISI 316"],["med","massa unitária 7,2 kg"]]],
  // várias linhas (campo de colar/escrever da seção 1): a linha com rótulo completa a de cima
  paste: [[["tit","TUBO"],["esp","Ø1.1/2'' SCH. 40"],["norma","ASME B 36.10"],["quebra",""],["med","Comprimento Total dos Tubos - 113,7 m"]],
          [["qtd","2"],["tit","Chapa"],["esp","#1/4\" (6,35 mm) x 630 x 455 mm"],["mat","AISI 316"],["med","massa unitária 7,2 kg"]]],
};
function textoDoExemplo(ex){ return ex.map(([k, t]) => k==="quebra" ? "\n" : t).join(" ").replace(/ ?\n ?/g, "\n"); }
function chipsDoItem(it){
  const c = (k, rot, v) => `<span class="wkey wkey--${k}"><small>${rot}</small>${escapeHtml(v)}</span>`;
  const out = [];
  out.push(c("qtd", "Qtd", it.qtd!=null ? fmtQtd(it.qtd) : "1 (não escrita)"));
  out.push(c("tit", "Título", it.tipo || "—"));
  out.push(c("esp", "Especificação", normalizeText(it.descricao) || "—"));
  if(it.norma) out.push(c("norma", "Norma", it.norma));
  out.push(c("mat", "Material", it.material || "— (não escrito)"));
  if(it.comprimento!=null){
    // mostra na unidade que foi escrita e, se não for metro, quanto dá em metros
    const u = it.unidadeComprimento || "m";
    const noEscrito = it.comprimento / (FATOR_COMP[u] || 1);
    // sem separador de milhar: "6000 mm", não "6.000 mm" (que se confunde com 6 vírgula 0)
    const n = (v, max) => Number(v).toLocaleString("pt-BR", {useGrouping:false, maximumFractionDigits:max});
    const txt = u==="m" ? `${n(it.comprimento, 3)} m` : `${n(noEscrito, 2)} ${u} = ${n(it.comprimento, 3)} m`;
    out.push(c("med", it.comprimentoTotal ? "Comprimento total" : "Comprimento por peça", txt));
  }
  if(it.area!=null) out.push(c("med", it.areaTotal ? "Área total" : "Área por peça", fmt(it.area, 3) + " m²"));
  if(it.massa!=null) out.push(c("med", it.massaUnit ? "Massa por peça" : "Massa total", fmt(it.massa, 2) + " kg"));
  // unidade que não foi escrita: diz o que foi suposto, para a pessoa corrigir se não for isso
  for(const s of (it.suposto || [])) out.push(`<span class="wkey wkey--aviso"><small>atenção</small>${escapeHtml(s)}</span>`);
  return out.join("");
}
// "como vai ficar": o que foi separado de cada item escrito, antes de adicionar
function htmlPreviaEscrita(texto){
  const blocos = blocosDeTextoLivre(texto);
  if(!blocos.length) return "";
  return `<div class="wprev__titulo">Como vai entrar na lista${blocos.length>1 ? ` (${blocos.length} itens)` : ""}:</div>`
    + blocos.map(b => `<div class="wprev__item">${chipsDoItem(interpretarItemEscrito(b))}</div>`).join("");
}
function htmlAjudaEscrita(tipo){
  const exemplos = EXEMPLOS_ESCRITA[tipo] || EXEMPLOS_ESCRITA.quick;
  const exHtml = exemplos.map((ex, i) => {
    const linha = ex.map(([k, t]) => k==="quebra" ? "<br>" : `<mark class="wkey wkey--${k}" title="${escapeHtml(CAMPOS_ESCRITA.find(c=>c.k===k).rotulo)}">${escapeHtml(t)}</mark>`).join(" ");
    const it = interpretarItemEscrito(textoDoExemplo(ex));
    return `<div class="whelp__ex">
        <div class="whelp__linha">${linha}</div>
        <div class="whelp__seta">↳ vira:</div>
        <div class="wprev__item">${chipsDoItem(it)}</div>
        <button type="button" class="btn-link" data-usar-exemplo="${i}">usar este exemplo</button>
      </div>`;
  }).join("");
  const chaves = CAMPOS_ESCRITA.map(c => `<tr>
      <td><span class="wkey wkey--${c.k}">${escapeHtml(c.rotulo)}</span></td>
      <td>${escapeHtml(c.como)}</td>
      <td>${c.ex.map(e => `<code>${escapeHtml(e)}</code>`).join(" ")}</td></tr>`).join("");
  const dica = tipo==="paste"
    ? `Um item por linha. Linha que começa com <code>Comprimento</code>, <code>Qtd</code>, <code>Material</code>, <code>Massa</code>, <code>Área</code> ou <code>Norma</code> completa o item de cima. Com tabulação (colado do Excel) o campo é lido como tabela.`
    : `Tudo numa linha só, na ordem que quiser — Enter adiciona. Item igual a um que já está na lista soma nele.`;
  return `<details class="whelp">
      <summary>Como escrever — exemplo e palavras-chave</summary>
      <p class="help">${dica}</p>
      ${exHtml}
      <div class="table-wrap"><table class="data-table whelp__chaves">
        <thead><tr><th>Vai para</th><th>Como é reconhecido</th><th>Exemplos</th></tr></thead>
        <tbody>${chaves}</tbody></table></div>
    </details>`;
}
// liga a ajuda e a prévia a um campo de texto (input da seção 2 ou textarea da seção 1)
function ligarAjudaDeEscrita(campo, ajudaEl, previaEl, tipo){
  if(!campo || !ajudaEl) return;
  ajudaEl.innerHTML = htmlAjudaEscrita(tipo);
  const atualizar = () => {
    if(!previaEl) return;
    const t = campo.value;
    // tabela colada do Excel não é item escrito: sem prévia
    previaEl.innerHTML = (t.trim() && !t.includes("\t")) ? htmlPreviaEscrita(t) : "";
  };
  campo.addEventListener("input", atualizar);
  ajudaEl.addEventListener("click", ev => {
    const b = ev.target.closest("[data-usar-exemplo]");
    if(!b) return;
    campo.value = textoDoExemplo((EXEMPLOS_ESCRITA[tipo] || EXEMPLOS_ESCRITA.quick)[Number(b.dataset.usarExemplo)]);
    atualizar();
    campo.focus();
  });
  campo._atualizarPrevia = atualizar;
}

function acharCabecalho(tabela, limite=8){
  for(let i=0;i<Math.min(tabela.length, limite);i++){
    const r = lerCabecalho(tabela[i]);
    if(r.achados>=3 && r.mapa.qtd!==undefined) return {linha:i, ...r};
  }
  return {linha:-1, mapa:{...MAPA_PADRAO}, titulos:["Item","Qtd.","Especificação","Descrição","Material","Massa"], achados:0};
}
// pega o valor de um campo na linha, conforme o mapa de colunas
function celula(linha, mapa, campo){
  const i = mapa[campo];
  if(i===undefined) return "";
  const v = (linha||[])[i];
  return v==null ? "" : v;
}

/* ---------------- parsing da colagem (Excel) ---------------- */
// linhas "vazias" (sem especificação real) ou marcadas como esboço/placeholder são
// descartadas silenciosamente — não são um erro, são estrutura da planilha (cabeçalhos de
// seção, itens ainda não definidos etc.)
function isJunkRow(especificacao){
  const esp = String(especificacao||"").trim();
  if(!esp) return true;
  if(/^esbo[cç]o\s+remover$/i.test(esp)) return true;
  return false;
}
// colapsa espaços internos duplicados, tabs perdidos e espaços não separáveis (NBSP) —
// sem isso, duas linhas que parecem idênticas na tela (o HTML colapsa espaços ao exibir)
// podem ter texto diferente por baixo e não se agrupar (ex: "ASTM A36" com espaço duplo).
function normalizeText(s){
  return String(s||"")
    .replace(/\s+/g, " ")
    // "SCH. 80", "Gr. 50" etc. viram "SCH.80", "Gr.50" — mesma abreviação digitada com ou
    // sem espaço depois do ponto não pode virar grupo diferente na hora de agrupar peças
    .replace(/\.\s+(?=\d)/g, ".")
    // "SCH 80" (sem ponto nenhum) é a mesma abreviação que "SCH.80" — sem isso, a falta do
    // ponto (não só o espaço depois dele) também vira grupo diferente na hora de agrupar.
    .replace(/\b(SCH|Gr)\.?\s*(?=\d)/gi, "$1.")
    .trim();
}
// material às vezes vem com um "Aço" solto no final ("ASTM A36 Aço") em parte das linhas e
// sem em outras ("ASTM A36") — mesmo material, só um qualificador redundante ("aço" = "steel")
// digitado a mais; sem isso as duas viram grupos de corte separados só por essa diferença.
// Só remove quando "Aço" está sozinho no final — "Aço carbono"/"Aço inox" (material dos
// parafusos/arruelas) não é afetado, porque "Aço" ali não é a última palavra.
function normalizeMaterial(s){
  return normalizeText(s).replace(/\s+Aço$/i, "").trim();
}
// `linha` é o número da linha de onde o item veio e `fonte` é o nome da lista de onde ela foi
// lida (o arquivo .xlsx, ou "texto colado") — juntos são o endereço do item original, mostrado
// na janela de itens de origem da seção 2. `fonte` também é o que permite carregar VÁRIAS
// listas de material na mesma consolidação e, depois, remover uma delas sem mexer nas outras.
// cabeçalho da primeira lista lida: é o padrão que a exportação "mesmo padrão do documento"
// reproduz (mesmos nomes de coluna, mesma ordem). Listas seguintes podem vir com as colunas
// em outra ordem — elas são reconhecidas pelo nome e encaixadas neste padrão.
let cabecalhoOriginal = null;
// Colunas de TODAS as listas carregadas, na ordem em que apareceram pela primeira vez.
// É o que permite juntar uma lista que tem "Descrição" com outra que tem "Especificação":
// a lista final leva as duas colunas, e quem não tinha o dado fica com "-".
let colunasDoEstudo = [];        // [{campo, titulo}]
// as colunas de cada lista, separadas — é o que permite devolver cada uma "do jeito que veio"
let colunasPorFonte = new Map(); // fonte -> [{campo, titulo}]
function limparColunasDoEstudo(){ colunasDoEstudo = []; colunasPorFonte = new Map(); cabecalhoOriginal = null; }
function registrarColunas(cab, fonte){
  if(cab && fonte){
    const porIndiceF = {};
    Object.entries(cab.mapa || {}).forEach(([campo, i]) => { if(i!==undefined) porIndiceF[i] = campo; });
    const lista = [];
    (cab.titulos || []).forEach((titulo, i) => {
      const campo = porIndiceF[i] || ("extra:" + normCabec(titulo));
      if(!String(titulo||"").trim() && !porIndiceF[i]) return;
      if(lista.some(c => c.campo === campo)) return;
      lista.push({campo, titulo: String(titulo||"").trim() || campo});
    });
    if(lista.length) colunasPorFonte.set(fonte, lista);
  }
  return registrarColunasNoEstudo(cab);
}
function registrarColunasNoEstudo(cab){
  if(!cab) return;
  const titulos = cab.titulos || [];
  const porIndice = {};
  Object.entries(cab.mapa || {}).forEach(([campo, i]) => { if(i!==undefined) porIndice[i] = campo; });
  titulos.forEach((titulo, i) => {
    const campo = porIndice[i] || ("extra:" + normCabec(titulo));
    if(!String(titulo||"").trim() && !porIndice[i]) return;
    if(colunasDoEstudo.some(c => c.campo === campo)) return;
    colunasDoEstudo.push({campo, titulo: String(titulo||"").trim() || campo});
  });
}
// colunas que a lista final vai ter (união), com um padrão mínimo quando nada foi registrado
function colunasDaLista(){
  if(colunasDoEstudo.length) return colunasDoEstudo;
  return [{campo:"item",titulo:"Item"},{campo:"qtd",titulo:"Qtd."},{campo:"especificacao",titulo:"Título"},
          {campo:"descricao",titulo:"Especificação"},{campo:"material",titulo:"Material"},{campo:"massa",titulo:"Massa"}];
}
// linhas de conjunto (o subconjunto que agrupa as peças: "Suporte 2", "Linha de Incêndio").
// Não são peças a comprar, mas fazem parte do documento e voltam na exportação original.
let linhasDeConjunto = [];
let ordemGlobal = 0;                       // conta as linhas na ordem em que foram lidas
function proximaOrdem(){ return ++ordemGlobal; }
function buildRow(item, qtd, especificacao, descricao, material, massa, linha, fonte, extras){
  return Object.assign({
    item, qtd,
    especificacao:normalizeText(especificacao),
    descricao:normalizeText(descricao),
    material:normalizeMaterial(material),
    massa, linha, fonte,
    ordem: proximaOrdem()                  // posição no documento de origem, para a lista sair na mesma sequência
  }, extras||{});
}
// linha de conjunto: o desenho traz o subconjunto (item 8, 5, 1...) e as peças dele vêm
// numeradas 8.1, 8.2… Ela não é uma peça a comprar, mas organiza a lista e por isso é
// guardada como seção (aparece na exportação em ordem original, nunca na de compra).
function ehLinhaDeConjunto(item, descricao, material){
  // "Plataforma | Conjunto Soldado | 450,9 kg": a massa é a soma das peças de baixo
  if(/^(conjunto(\s+soldado|\s+montado)?|montagem|sub-?conjunto|assembly|weldment|soldagem)$/i.test(String(descricao||"").trim())) return true;
  const semDetalhe = semValor(descricao);
  const itemTxt = String(item==null?"":item).trim();
  const paiNumerado = /^\d+$/.test(itemTxt);
  return semDetalhe && (paiNumerado || semValor(material));
}

function parseRows(text, fonte){
  const linhas = text.split(/\r\n|\r|\n/).filter(l=>l.trim().length>0);
  // sem nenhuma tabulação não é tabela copiada do Excel: é item escrito à mão
  if(linhas.length && !linhas.some(l => l.includes("\t"))) return lerTextoLivre(text, fonte);
  const tabela = linhas.map(l => l.split("\t").map(c=>c.trim()));
  return lerTabela(tabela, fonte, "colagem");
}

// Lê uma tabela (matriz de células) já com o cabeçalho reconhecido pelo nome das colunas.
// Serve para o texto colado e para o .xlsx — os dois passam pelo mesmo caminho, então as
// mesmas regras valem nas duas entradas.
// `opcoes` (opcional) — usado na leitura do SOLIDWORKS, onde o datacard tem a mesma coisa em
// mais de uma propriedade (Title/TitlePT, Spec/SpecPT, MATERIAL/MaterialPT):
//   preferir:     {campo: [títulos]} — se a coluna existir, ela é a do campo (TitlePT antes de Title)
//   semPapel:     [campos] — a coluna não define tipo/detalhe (vira coluna extra)
//   alternativas: {campo: [títulos]} — célula vazia no campo: usa a 1ª destas que tiver valor na
//                 mesma linha (só para entender a peça; a exportação devolve as colunas como vieram)
function lerTabela(tabela, fonte, origemTipo, opcoes){
  const cab = acharCabecalho(tabela);
  const mapa = cab.mapa;
  const indicePorTitulo = {};
  (cab.titulos||[]).forEach((t, i) => { const k = normCabec(t); if(k && indicePorTitulo[k]===undefined) indicePorTitulo[k] = i; });
  const pref = (opcoes && opcoes.preferir) || {};
  for(const [campo, nomes] of Object.entries(pref)){
    const i = nomes.map(n => indicePorTitulo[normCabec(n)]).find(i => i!==undefined);
    if(i===undefined) continue;
    for(const c of Object.keys(mapa)) if(mapa[c]===i) delete mapa[c];   // a coluna muda de papel
    mapa[campo] = i;
  }
  // semPapel: campos que não entram no entendimento da peça (a coluna segue como coluna extra)
  for(const c of (opcoes && opcoes.semPapel) || []) delete mapa[c];
  const alternativas = {};
  for(const [campo, nomes] of Object.entries((opcoes && opcoes.alternativas) || {})){
    alternativas[campo] = nomes.map(n => indicePorTitulo[normCabec(n)]).filter(i => i!==undefined);
  }
  // "Material <not specified>": o SOLIDWORKS escreve isso quando a peça não tem material
  const vazioSW = v => semValor(v) || /^\s*material\s*<not specified>\s*$|<not specified>|n[ãa]o especificado/i.test(String(v));
  const papel = (linha, campo) => {
    const v = celula(linha, mapa, campo);
    if(!(alternativas[campo] || []).length) return v;
    if(!vazioSW(v)) return v;
    for(const i of alternativas[campo]){ const a = (linha||[])[i]; if(!vazioSW(a)) return a; }
    return vazioSW(v) ? "" : v;
  };
  const parsed = [];
  const problems = [];
  const inicio = cab.linha + 1;
  const titulosCab = cab.titulos || [];
  const dados = tabela.slice(inicio);
  // separador decimal e modo (por peça / total) de cada coluna numérica
  const dec = {}, modo = {}, escala = {};
  for(const campo of ["qtd","massa","area","comprimento"]){
    if(mapa[campo] === undefined) continue;
    dec[campo] = decimalDaColuna(dados.map(l => (l||[])[mapa[campo]]));
    modo[campo] = modoDaColuna(titulosCab[mapa[campo]], campo);
    escala[campo] = escalaDaColuna(titulosCab[mapa[campo]], campo);
  }
  const papeis = resolverPapeis(tabela, inicio, mapa);
  const texto = (linha, campo) => { const v = celula(linha, mapa, campo); return v==null ? "" : String(v).trim(); };
  for(let i=inicio;i<tabela.length;i++){
    const linha = tabela[i];
    if(!linha || !linha.some(c => String(c==null?"":c).trim())) continue;
    const item = celula(linha, mapa, "item");
    const textoPapel = campo => { const v = papel(linha, campo); return v==null ? "" : String(v).trim(); };
    const bruto = {
      titulo: textoPapel("titulo"),
      especificacao: textoPapel("especificacao"),
      descricao: textoPapel("descricao")
    };
    let tipo, detalhe, complemento = "";
    if(papeis){
      tipo = papeis.tipo ? bruto[papeis.tipo] : "";
      detalhe = texto(linha, "dimensoes");
      if(!tipo) tipo = detalhe;
      if(!detalhe) detalhe = tipo;
      complemento = papeis.complemento.map(c => bruto[c]).filter(v => !semValor(v)).join(" · ");
    } else {
      ({tipo, detalhe} = papeisDaLinha(bruto));
    }
    for(const c of ["norma","acabamento"]){
      const v = texto(linha, c);
      if(!semValor(v)) complemento = [complemento, v].filter(Boolean).join(" · ");
    }
    if(/chapa/i.test(tipo)) detalhe = completarChapaPeloCodigo(detalhe, texto(linha, "codigo"));
    // parafuso, arruela, porca: a norma e o tratamento fazem parte do que se compra, então
    // aparecem junto da medida ("M6 x 20 · ISO 7380"). Em chapa/perfil ficam só na chave de
    // agrupamento — no texto da medida atrapalhariam a leitura de espessura e comprimento.
    if(complemento && !tipoCortavel(tipo) && detalhe !== tipo) detalhe = `${detalhe} · ${complemento}`;
    const especificacao = tipo, descricao = detalhe;
    const material = papel(linha, "material");
    // descarta só o que é mesmo lixo: linha sem nenhum texto útil ou marcada como esboço
    if(isJunkRow(especificacao) && isJunkRow(descricao)) continue;
    const {qtd, suposta} = qtdDaCelula(celula(linha, mapa, "qtd"), dec.qtd);
    const celulaMassa = celula(linha, mapa, "massa");
    // internamente a massa é sempre o total da linha; a lista que traz massa por peça
    // ("Massa unitária", "Mass" do SolidWorks) é multiplicada pela quantidade aqui e volta a
    // sair por peça na exportação no padrão do documento
    const massaUnit = modo.massa === "unit";
    // "500 g" / "1,2 t" na célula: convertido para kg
    const uMassa = typeof celulaMassa === "string" ? unidadeEscrita(celulaMassa, UNID_MASSA_RE) : null;
    const massa = massaDaCelula(celulaMassa, dec.massa) * (uMassa ? FATOR_MASSA[uMassa] || 1 : escala.massa || 1) * (massaUnit ? qtd : 1);
    const massaAusente = semValor(celulaMassa);      // veio "-" ou vazio: sai "-" na exportação
    // área e comprimento já calculados pelo desenho, guardados sempre por peça (m² e m)
    const medidas = {massaUnit};
    for(const campo of ["area","comprimento"]){
      if(mapa[campo] === undefined) continue;
      medidas[campo+"Modo"] = modo[campo];
      const v = celula(linha, mapa, campo);
      if(semValor(v)) continue;
      let n = lerNumero(v, dec[campo]);
      if(!isFinite(n) || n <= 0) continue;
      // "1855 mm" escrito na célula vale mais que o título da coluna
      const u = typeof v === "string" ? unidadeEscrita(v, campo==="area" ? UNID_AREA_RE : UNID_COMP_RE) : null;
      n *= u ? (campo==="area" ? FATOR_AREA[u] : FATOR_COMP[u]) || 1 : escala[campo];
      if(modo[campo] === "total" && qtd > 0) n /= qtd;
      medidas[campo] = n;
      // unidade do título ("LENGTH (mm)"): a exportação no padrão do documento volta nela
      if(!u && escala[campo] !== 1) medidas[campo+"Escala"] = escala[campo];
    }
    // colunas que ESTA lista tinha (as que faltarem saem como "-" na lista final) e as
    // colunas fora do padrão, que viajam junto com a linha
    const camposPresentes = Object.keys(mapa);
    const extras = {};
    (linha||[]).forEach((v, i) => {
      if(Object.values(mapa).includes(i)) return;
      const titulo = (cab.titulos||[])[i];
      if(!String(titulo||"").trim()) return;
      extras["extra:" + normCabec(titulo)] = v==null ? "" : String(v).trim();
    });
    if(suposta) problems.push(`${origemTipo==="pdf" ? `${fonte}, linha ${i}` : `Linha ${i+1}`}${origemTipo==="planilha"?" da planilha":""}: quantidade em branco — entrou como 1, confira.`);
    parsed.push(buildRow(item, qtd, especificacao, descricao, material, massa, i+1, fonte, {
      secao: ehLinhaDeConjunto(item, descricao, material),
      campos: camposPresentes,
      massaAusente,
      extras,
      medidas,
      complemento: normalizeText(complemento),
      // o texto original de cada coluna de texto reconhecida, para a exportação no padrão
      // do documento devolver todos os campos como vieram
      bruto: Object.fromEntries(Object.keys(mapa)
        .filter(c => !["qtd","massa","area","comprimento"].includes(c))
        .map(c => [c, normalizeText(texto(linha, c))]))
    }));
  }
  const cabecalho = {titulos:cab.titulos, mapa, achado:cab.achados>0};
  if(!cabecalhoOriginal && cab.achados>0) cabecalhoOriginal = cabecalho;
  registrarColunas(cabecalho, fonte);
  return {rows:parsed, problems, cabecalho};
}

// cada grupo guarda em `origem` uma cópia de todas as linhas que entraram nele — é o que a
// janela "itens de origem" da seção 2 mostra e deixa editar. As linhas de origem são a fonte
// da verdade de Qtd/Massa: o total do grupo é sempre a soma delas.
function groupRows(rows){
  const map = new Map();
  for(const r of rows){
    const key = [r.especificacao, r.descricao, r.material, r.complemento||""].join("||");
    if(!map.has(key)) map.set(key, {especificacao:r.especificacao, descricao:r.descricao, material:r.material, qtd:0, massa:0, extraPct:0, origem:[], ordem:r.ordem, secao:!!r.secao});
    const g = map.get(key);
    // a posição do grupo é a da primeira linha que caiu nele — assim a consolidação sai na
    // mesma sequência do documento, mesmo quando o item se repete lá na frente
    if(Number.isFinite(Number(r.ordem)) && (!Number.isFinite(Number(g.ordem)) || Number(r.ordem) < Number(g.ordem))) g.ordem = r.ordem;
    if(!r.secao) g.secao = false;
    g.qtd += r.qtd;
    g.massa += r.massa;
    // o extra (% a mais) viaja junto com as linhas de origem, pra não se perder num ↻ Reagrupar
    // feito depois de uma correção. Quando linhas com extras diferentes caem no mesmo grupo,
    // vale o maior — é o único critério que não derruba sozinho uma folga já pedida.
    g.extraPct = Math.max(extraPctOf(g), Number(r.extraPct)||0);
    g.origem.push({
      item: r.item==null ? "" : String(r.item),
      linha: r.linha,
      fonte: r.fonte,
      ordem: r.ordem,
      secao: !!r.secao,
      campos: r.campos,
      extras: r.extras,
      bruto: r.bruto,
      massaAusente: r.massaAusente,
      medidas: r.medidas,
      complemento: r.complemento,
      especificacao: r.especificacao,
      descricao: r.descricao,
      material: r.material,
      qtd: r.qtd,
      massa: r.massa,
    });
  }
  return [...map.values()];
}

function sumOrigem(g, field){
  if(!g.origem || !g.origem.length) return null;
  return g.origem.reduce((a,m)=> a + (Number(m[field])||0), 0);
}
// o total do grupo "bate" com a soma das linhas de origem? (tolerância pra ponto flutuante)
function origemMatchesTotals(g){
  if(!g.origem || !g.origem.length) return true;
  return Math.abs(sumOrigem(g,"qtd") - (Number(g.qtd)||0)) < 1e-6
      && Math.abs(sumOrigem(g,"massa") - (Number(g.massa)||0)) < 1e-6;
}
// põe as linhas de origem de acordo com o total do grupo — usado quando a pessoa edita a Qtd
// (ou a Massa) direto na linha agrupada, que é um total, não um valor de uma linha só.
// Com uma linha de origem só (ou soma zero) o total vai inteiro pra primeira; com várias, é
// distribuído proporcionalmente ao que cada uma já representava.
function applyTotalsToOrigem(g){
  if(!g.origem || !g.origem.length) return false;
  let changed = false;
  for(const field of ["qtd","massa"]){
    const sum = sumOrigem(g, field);
    const target = Number(g[field])||0;
    if(Math.abs(sum - target) < 1e-6) continue;
    changed = true;
    if(g.origem.length===1 || sum===0){
      g.origem.forEach((m,i)=>{ m[field] = i===0 ? target : 0; });
    } else {
      const k = target / sum;
      g.origem.forEach(m=>{ m[field] = (Number(m[field])||0) * k; });
    }
  }
  return changed;
}
// desmonta os grupos de volta em linhas soltas (as de origem), pra reagrupar do zero. Grupo
// sem origem (linha criada à mão na seção 2) vira uma linha só, com os próprios valores.
function expandToSourceRows(groups){
  const out = [];
  for(const g of groups){
    applyTotalsToOrigem(g);
    const members = (g.origem && g.origem.length)
      ? g.origem
      : [{item:"", linha:undefined, fonte:undefined, especificacao:g.especificacao, descricao:g.descricao, material:g.material, qtd:g.qtd, massa:g.massa}];
    for(const m of members){
      out.push({
        item: m.item || "",
        linha: m.linha,
        fonte: m.fonte,
        especificacao: normalizeText(m.especificacao),
        descricao: normalizeText(m.descricao),
        material: normalizeMaterial(m.material),
        qtd: Number(m.qtd)||0,
        massa: Number(m.massa)||0,
        ordem: m.ordem,
        secao: !!m.secao,
        // as colunas que a lista de origem tinha, o texto original de cada uma e as colunas
        // fora do padrão viajam junto — é o que permite devolver a lista "do jeito que veio"
        // mesmo depois de somar outra lista e reagrupar
        campos: m.campos,
        extras: m.extras,
        bruto: m.bruto,
        massaAusente: m.massaAusente,
        medidas: m.medidas,
        complemento: m.complemento,
        // o extra é do grupo, não da linha; cada linha leva uma cópia só pra sobreviver ao
        // reagrupamento (inclusive quando a linha migra sozinha pra outro grupo)
        extraPct: extraPctOf(g),
      });
    }
  }
  return out;
}

/* ---------------- interpretação da descrição (espessura / dimensões / diâmetro) ---------------- */
function parseDescricao(descricao){
  let s = " " + descricao + " ";
  let thickness = null;
  const mThick = s.match(/\(\s*([\d]+(?:[.,]\d+)?)\s*mm\s*\)/i);
  if(mThick){ thickness = toNumFlex(mThick[1]); s = s.replace(mThick[0], " "); }

  // espessura às vezes vem digitada direto em mm decimal depois do "#", sem fração nem
  // parênteses — "#37,43 mm x 111 x 114 mm" (chapa de sobra/retalho, sem bitola comercial
  // padrão). Sem isso, os 3 números (espessura + 2 dimensões) ficam todos em `extras` e a
  // espessura entra no lugar da largura, além do item nunca fechar "ok" (thickness nulo).
  if(thickness==null){
    const mThickDecimal = s.match(/#\s*([\d]+(?:[.,]\d+)?)\s*mm\b/i);
    if(mThickDecimal){ thickness = toNumFlex(mThickDecimal[1]); s = s.replace(mThickDecimal[0], " "); }
  }

  // diâmetro de chapa circular às vezes vem em mm decimal (Ø482) e às vezes em fração de
  // polegada (Ø1/2") — igual a espessura, só que sem parênteses com o valor em mm do lado.
  let diametro = null;
  const mDiam = s.match(/Ø\s*(?:(\d+)\s*\/\s*(\d+)\s*"|([\d]+(?:[.,]\d+)?))/i);
  if(mDiam){
    diametro = (mDiam[1] && mDiam[2]) ? Math.round((parseInt(mDiam[1],10)/parseInt(mDiam[2],10))*25.4*100)/100 : toNumFlex(mDiam[3]);
    s = s.replace(mDiam[0], " ");
  }

  s = s.replace(/#?\d+\/\d+"/g, " ");

  let schedule = null;
  const mSch = s.match(/SCH\.?\s*(\d+)/i);
  if(mSch){ schedule = mSch[1]; s = s.replace(mSch[0], " "); }

  const nums = [...s.matchAll(/([\d]+(?:[.,]\d+)?)\s*(?:mm)?/gi)].map(m=>toNumFlex(m[1]));

  return {thickness, diametro, schedule, extras:nums};
}

// para barras/tubos/perfis: o último número da descrição original é o comprimento de corte;
// tudo antes dele é a "identidade" da seção transversal (usada para agrupar o que pode ser
// cortado de uma mesma barra comercial). Funciona para "W460 x 74,0 x 3975mm",
// "Ø114,30 SCH.40 x 329,84 mm", "Cantoneira ... 50,80 x 9,53 x 238,96 mm" etc.
// Número que é parte da SEÇÃO e não pode ser tomado por comprimento: medida em polegada
// ("C4\"", "2.1/2\""), massa linear ("9,3 kg/m") e schedule ("SCH.40").
function parseBarraDescricao(descricao){
  const re = /([\d]+(?:[.,]\d+)?)\s*(?:mm)?/gi;
  let m, last = null;
  while((m = re.exec(descricao))){
    const antes = descricao.slice(0, m.index), depois = descricao.slice(m.index + m[1].length);
    if(/^\s*("|''|\/|kg)/i.test(depois) || /\/\s*$/.test(antes) || /SCH\.?\s*$/i.test(antes)) continue;
    last = m;
  }
  const kg = descricao.match(/(\d+(?:[.,]\d+)?)\s*kg\s*\/\s*m\b/i);
  const kgPorM = kg ? toNumFlex(kg[1]) : null;
  if(!last) return {length:null, identidade:descricao.trim(), kgPorM};
  // "240 x 120 x 6.35 mm" (tubo retangular): o último número é a parede, não o comprimento —
  // é o menor de todos. A seção fica guardada para calcular a massa linear.
  const nums = (descricao.match(/\d+(?:[.,]\d+)?/g) || []).map(toNumFlex);
  if(!/Ø/.test(descricao) && nums.length === 3 && nums[2] <= 25 && nums[2] < nums[0] && nums[2] < nums[1]){
    return {length:null, identidade:descricao.trim().replace(/\s*mm\s*$/i, ""), kgPorM,
            secaoRet:{a:nums[0], b:nums[1], t:nums[2]}};
  }
  const length = toNumFlex(last[1]);
  let prefix = descricao.slice(0, last.index);
  prefix = prefix.replace(/[\s,;x×-]+$/i, "").trim();
  return {length, identidade: prefix || descricao.trim(), kgPorM};
}
// massa específica pelo nome do material (kg/m³) — só para estimar a área de chapa pela massa
function densidadeDoMaterial(material){
  const s = String(material||"").toLowerCase();
  if(/alum/.test(s)) return 2700;
  if(/inox|aisi\s*3|stainless/.test(s)) return 7950;
  if(/cobre|copper|lat[aã]o|brass/.test(s)) return 8700;
  return 7850;
}

// itens cuja Especificação contenha uma destas palavras são tratados como barra/perfil cortável;
// os demais (parafusos, arruelas, curvas/joelhos, grades, itens sem palavra reconhecida) entram
// como "outro" — aparecem na tabela agrupada, mas não passam pela otimização de corte.
const BARRA_KEYWORDS = ["tubo", "perfil", "cantoneira", "barra", "viga", "vergalh", "cordoalha", "trilho", "eletroduto"];

// espessura de chapa costuma vir como fração comercial em polegada — "#3/4"", "#1/2"" etc. —
// seguida do valor em mm entre parênteses, mas esse mm é digitado à mão e varia de arredondamento
// (19 mm numa linha, 19,05 mm noutra, mesma chapa de 3/4"). Quando há fração, usamos o valor
// exato dela (polegada × 25,4) como espessura "canônica" para agrupar — assim chapas do mesmo
//3/4" não viram grupos de corte separados só por causa do arredondamento de quem digitou.
// (?<!Ø\s{0,3}) evita pegar a fração do DIÂMETRO (ex: "Ø1/2\"") quando a chapa é circular
// e o diâmetro também vem em fração — essa fração é outra coisa, não a espessura.
const FRACTION_THICKNESS_RE = /(?<!Ø\s{0,3})#?\s*(\d+)\s*\/\s*(\d+)\s*"/;
function extractFractionMm(descricao){
  const m = descricao.match(FRACTION_THICKNESS_RE);
  if(!m) return null;
  const den = parseInt(m[2],10);
  if(!den) return null;
  return Math.round((parseInt(m[1],10)/den)*25.4*100)/100;
}
// texto original da fração em polegada (ex: "3/4\""), pra mostrar junto da espessura em mm
function extractFractionLabel(descricao){
  const m = descricao.match(FRACTION_THICKNESS_RE);
  return m ? `${m[1]}/${m[2]}"` : null;
}

// Área de UMA chapa. Vale, em ordem: a coluna de área do documento, quando confere com a
// massa; a área pela massa (m / (ρ·e)); a medida da descrição. Por que conferir: a "Área
// unitária" de uma lista de material é a da face da peça (0,089 m² para uma chapa recortada
// dentro de 500 × 500), mas a "Area" do SolidWorks é a superfície inteira — as duas faces e
// as bordas, mais que o dobro. A massa diz qual das duas veio.
function areaDaChapa(areaCol, massaUnit, espessuraMm, material){
  const pelaMassa = (massaUnit > 0 && espessuraMm > 0)
    ? massaUnit / (densidadeDoMaterial(material) * espessuraMm/1000) : null;
  if(areaCol > 0 && pelaMassa){
    const r = areaCol / pelaMassa;
    if(r > 0.75 && r < 1.35) return {area:areaCol, fonte:"documento"};
    if(r >= 1.6) return {area:pelaMassa, fonte:"massa"};      // superfície total, não a face
    return {area:areaCol, fonte:"documento"};
  }
  if(areaCol > 0) return {area:areaCol, fonte:"documento"};
  if(pelaMassa) return {area:pelaMassa, fonte:"massa"};
  return null;
}

function classifyGroup(g){
  const specLower = g.especificacao.toLowerCase();
  const md = medidasDoGrupo(g) || {};
  const qtd = Number(g.qtd)||0;
  const massaUnit = qtd > 0 ? (Number(g.massa)||0)/qtd : 0;

  if(specLower.includes("chapa")){
    const parsed = parseDescricao(g.descricao);
    const fracMm = extractFractionMm(g.descricao);
    const fracLabel = extractFractionLabel(g.descricao);
    const thickness = fracMm!=null ? fracMm : parsed.thickness;
    let width=null, height=null, circular=false, diamChapa=null, estimada=null;
    if(parsed.extras.length>=2){ width=parsed.extras[0]; height=parsed.extras[1]; }
    else if(parsed.diametro!=null){ circular=true; diamChapa=parsed.diametro; }
    const areaCol = md.areaCompleto ? md.area : null;
    const real = thickness!=null ? areaDaChapa(areaCol, massaUnit, thickness, g.material) : null;
    // chapa sem as duas medidas (só a espessura veio): o encaixe usa um quadrado com a área
    // da peça — serve para estimar quantas chapas comprar, e a tela avisa que foi estimado
    if(thickness!=null && !circular && !(width && height) && real){
      width = height = Math.round(Math.sqrt(real.area)*1000);
      estimada = real.fonte;
    }
    const ok = Boolean(thickness!=null && ((!circular && width && height) || (circular && diamChapa)));
    // área real da peça (m²), quando o documento a traz ou quando foi deduzida pela massa
    const areaRealM2 = real && (estimada || real.fonte==="documento") ? real.area : null;
    return {tipo:"chapa", thickness, width, height, circular, diametro:diamChapa, ok, fracLabel, estimada, areaRealM2};
  }

  const isBarra = BARRA_KEYWORDS.some(k=>specLower.includes(k));
  if(isBarra){
    let {length, identidade, kgPorM, secaoRet} = parseBarraDescricao(g.descricao);
    let estimada = null;
    // tubo retangular sem kg/m escrito: massa linear pela seção (2·t·(a+b) − 4·t²)
    if(!kgPorM && secaoRet){
      const {a, b, t} = secaoRet;
      kgPorM = (2*t*(a+b) - 4*t*t) * densidadeDoMaterial(g.material) / 1e6;
    }
    // comprimento que o documento já traz calculado vale mais que o lido na descrição
    if(md.comprimentoCompleto && md.comprimento > 0){ length = md.comprimento*1000; estimada = null; }
    // perfil descrito só pela seção ("C4\" x 9,3 kg/m"): comprimento = massa ÷ massa linear
    else if(length==null && kgPorM > 0 && massaUnit > 0){
      length = Math.round(massaUnit / kgPorM * 1000);
      estimada = "massa";
    }
    const ok = length!=null;
    // "Comprimento total dos tubos - 113,7 m": não é uma peça, é a metragem a comprar — no
    // corte vira barras inteiras + a sobra
    return {tipo:"barra", length, identidade, ok, estimada, continuo: !!md.continuo};
  }

  return {tipo:"outro"};
}
// chapa/barra cuja Descrição não bateu com o padrão esperado (classifyGroup ok:false) fica
// de fora de lastChapaResults/lastBarraResults (que só existem pras peças que a otimização
// de corte conseguiu ler) — sem isso, o item simplesmente some das planilhas exportadas,
// aparecendo só no painel "não interpretadas" da página. Aqui ele entra junto com os itens
// soltos ("Outro"): sem Área/Comprimento (não dá pra calcular sem entender a descrição), mas
// com a quantidade certa, pra continuar aparecendo na lista de compra.
function isLooseOrUnclassified(g){
  const cls = classifyGroup(g);
  return cls.tipo==="outro" || !cls.ok;
}

/* ---------------- encaixe 2D (chapas) — heurístico por prateleiras, com rotação ---------------- */
/* ---------------- modelos .xlsx embutidos (base64) ---------------- */
// modelo do formato "Lista Preliminar": só a moldura da planilha — título, cabeçalho e
// estilos. As linhas de material do arquivo de origem foram removidas (o gerador nunca as
// usou: ele reescreve tudo a partir da linha 3), junto com o histórico de revisão e o nome
// de quem salvou o arquivo.
const TEMPLATE_LISTA_B64 = "UEsDBBQAAAAIANo7LF1i7p1oTwEAAJAEAAATAAAAW0NvbnRlbnRfVHlwZXNdLnhtbK2UTW7CMBCF95V6h8hblBi6qKqKwKI/yxap9ABuPCEWjm15Bgq378RQVFWUqIJNrHjmve/Z0WQ83bQ2W0NE410pRsVQZOAqr41blOJ9/pzfiQxJOa2sd1CKLaCYTq6vxvNtAMxY7bAUDVG4lxKrBlqFhQ/guFL72Cri17iQQVVLtQB5Mxzeyso7Akc5dR5iMn6EWq0sZU8b3t4liWBRZA+7xo5VChWCNZUirsu1078o+Z5QsDL1YGMCDrhByKOErvI3YK975auJRkM2U5FeVMtdcmPlp4/LD++XxWmTIyl9XZsKtK9WLUsKDBGUxgaAWluktWiVcYN+fmpGmZbRhYMc/HtyEH9v2D3Pj5BseoBIWwt46WtPpn3kRkXQbxR5Mi4e4Kf3qRysn0UfkCcowv9DfI9Ip84DG0Ekc/rkByJbn31q6KZPgz7Clul/MvkCUEsDBBQAAAAIANo7LF21VTAj6wAAAEwCAAALAAAAX3JlbHMvLnJlbHOtks1qwzAMgO+DvYPRvVHawRijTi9j0NsY2QNotvJDEsvYbpe+/bzD2AJd6WFHy9KnT0Lb3TyN6sgh9uI0rIsSFDsjtnethrf6efUAKiZylkZxrOHEEXbV7c32lUdKuSh2vY8qU1zU0KXkHxGj6XiiWIhnl38aCROl/AwtejIDtYybsrzH8JsB1YKp9lZD2Ns7UPXJ8zVsaZre8JOYw8QunWmBPCd2lu3Kh1wfUp+nUTWFlpMGK+YlhyOS90VGA5432lxv9Pe0OHEiS4nQSODLPl8Zl4TW/7miZcaPzTzih4ThXWT4dsHFDVSfUEsDBBQAAAAIANo7LF0hSu71vAMAALkJAAAPAAAAeGwvd29ya2Jvb2sueG1srVbbbuM2EH0v0H8g9M6IlCjLEuIsdG2zTRaB401awMCCkWhbiC4uRcUOFvn3DhXLTjZ58KZr2LyODmfmnKF8+mlblehByLZo6olBT4iBRJ01eVEvJ8bXWYrHBmoVr3NeNrWYGI+iNT6d/f7b6aaR93dNc48AoG4nxkqptW+abbYSFW9PmrWoYWfRyIormMql2a6l4Hm7EkJVpWkRMjIrXtTGM4Ivj8FoFosiE3GTdZWo1TOIFCVX4H67KtbtgFZlx8BVXN53a5w11Rog7oqyUI89qIGqzD9f1o3kdyWEvaUO2kr4juBHCTTWcBJsvTmqKjLZtM1CnQD0zuk38VNiUvoqBdu3OTgOiUESHgrN4QFq9EGs0R5rdACj5H+jUXKAsz6I5uzRLOPsdFGU4uZZuoiv1194pZkqDVTyViV5oUQ+MVyYNhvxakF267ArSpjYxLZGhnm2l/OVRLlY8K5UM3BsgJ8YFrFsQrQlCCMolZA1VyJqagU6/EWa67GjVQOho6n4tyukaHvpwQ60PPP5XXvF1Qp1spwYM39+Nf08TwkEgTAKJX/gKKmFXBZ8fvsXJsTymN7grUB/8Hq54Y/IntpzCyVbkXW6ZubXSnaZ6iQv51dAwLqBYkfW/IW4+duofkLePNM5M/eBPY9/TCDEJ/2B2islEYzP4wug8Zo/AKkgnXxX8+fA2vjbd2KzsRvbFmaWF2Bmexb2PJriJE2dhHhWGiTjJ0MXrJ81vFOrHZMac2Iw952tS74ddijxuyI/nP+d7D74nWb4POlItYZuCrFpD5LSU7S9Leq82UwMTC2I5vH1dNPPbotcrUBqHmH7tT9FsVyBx9RxtSGUjvYMPHIcEgbxiOKI2SFmI+JiL2CQD2eUkjgKIyfyeo/MFy717Aw9qvuCudZjCre87nV2YSx9fYY8z2mPMDyW8TKDAtFdb+hRkJi2EFt10aq+B20W4B5lJHCJxzBJbAezMfAzZkBXxGIrcdwkTkLn6VdeoX2J+C/KOFtxqWaSZ/fwLpuKhS4DHZwOCPx86WzojEOiJcRSkBCjHsFhOGLYiVPbcWkcJU56cFaHv/igv2Ozf1pwKDl4k4LT/dzXbbpb3S/uzHY8vTrAn8Y6kCMMryH6UhxpnN4caRh9uZxdHml7kcy+3abHGgeXYRwcbx9Mp8E/s+Tv4Qjz3YT+SHhMmUfsJMC2HTHM3NTF45Q42GYuixwWJpS4B8LLTfbwMb4tZg6KjF7e97sbR/Ovwf3dHzDUCnV44xyUag71tUc7+w9QSwMEFAAAAAgA2jssXUoLU+MEAQAASQMAABoAAAB4bC9fcmVscy93b3JrYm9vay54bWwucmVsc62TTU7DMBCF90jcwZo9cVJQhVCdbhBSNywgHMBKJj9qYkcz00Juj0METaWqYpGVNTPye5/t5832q2vVEYkb7wwkUQwKXe6LxlUGPrKXu0dQLNYVtvUODQzIsE1vbzZv2FoJm7huelZBxbGBWqR/0przGjvLke/RhUnpqbMSSqp0b/O9rVCv4nitaa4B6Zmm2hUGaFfcg8qGHv+j7cuyyfHZ54cOnVyw0CxDGw6gMksVioGpjoIO6Mv2qyXtJezFk/tPOTWTawzJkgyfnvZcI8qJ468VLmhcrsKsl4Q5MJKz3fxJCI/NGMZp+DoOr+E8LBqP2hIW70Ih/fOUzNu/MPrsA6TfUEsDBBQAAAAIANo7LF1oPr6qsAIAAEcHAAAYAAAAeGwvd29ya3NoZWV0cy9zaGVldDEueG1snZVZj9owEMffK/U7WH4nh3NwCFixhKj7UKnq+WwSB6yN48g2l6p+99pOCAG0Kl0pRPb4P78ZeyZm+nRkJdgTISmvZtB3PAhIlfGcVpsZ/PE9HYwgkApXOS55RWbwRCR8mn/8MD1w8Sq3hCigCZWcwa1S9cR1ZbYlDEuH16TSKwUXDCs9FRtX1oLg3Dqx0kWeF7sM0wo2hIl4hMGLgmYk4dmOkUo1EEFKrHT+cktreaax7BEcw+J1Vw8yzmqNWNOSqpOFQsCyycum4gKvS73vox/iDByFfpD+Becw1n4XidFMcMkL5Whym/P99sfu2MVZR7rf/0MYP9QHsKemgBcUeicr6ljoAgveCYs7mDkuMdnRfAZ/L2Jv6I3RarCKRskgXETpYJysxoNlmDw/L4NhGoXeHzif5lRX2DgDQYoZXPiTFEF3PrUBflJykL0xUHj9jZQkU0TH8CEw7bnm/NUsvmiTZ1zdO9/U9sIXAXJS4F2pvvLDJ0I3W6UhkU7aVHeSnxIiM91uGuOgyJAyXkr7BoxWNiDDxyYwzdV2BkNnFEVhPBpG5vs5mRbSi2siVUqVHWc7qTj71cj9FtrgUItDHS7o4R6EBC0k6CAodoa+Nw7+AxK2kPCSyehh56h1jjpnP3DQKPKjGD2eQtxS4o4y/pev25THVjjBCs+ngh+AsGpZY3Nb+ZP4rfLq2Ea7MGIbVi9Ibd3Pvam7N/RW8XxWuK1heWtIbg2rW0PaM7g6yy5VdJ2q7cjYebMnz0kji0O9pP2bpBtF0FOga8WyUYQ9RXCtSO4Z4bVida+IrhXpvSLuFM1JuL0CMiI2ZEnKUoKM7ypb+Z71ckc0DXCRz6c13pDPWGxoJUFJCntiQwhE85nbseK1HZmu5Ep303m21TcaEWamEy04V+eJCdL9Bc7/AlBLAwQUAAAACADaOyxd9mC0QegGAAARIgAAEwAAAHhsL3RoZW1lL3RoZW1lMS54bWztWluLGzcUfi/0P4h5d+Zijy8hTvC1abKbLLublDzKY9mjWDMaJHl3TQmU9KkvhUJb+lLoWx9KaaCBhr70xwQSevkR1WjG45GtyaXZ9EJ3F3YtzfcdfXPO0dHx2FeunUUEnCDGMY27lnvJsQCKAzrF8bxr3Tke19oW4ALGU0hojLrWCnHr2tV337kCL4sQRQhIfswvw64VCpFctm0eyGnIL9EExfLajLIICjlkc3vK4Km0GxHbc5ymHUEcWyCGkTR7ezbDAQLHqUnr6tr4iMg/seDpREDYUaBWLDMUdrpw0398xQeEgRNIupZcZ0pPj9GZsACBXMgLXctRP5Z99YpdkIio4JZ4Y/WT83LCdOEpHptPCqIz8toNt7DvZfZ3caN2+lvYUwAYBPJO3R2s6zedtpdjS6DspcF2p+XWdXzJfn3XfqfZ9xoavr7BN3bvcdwZDX0N39jg/R18z/H6nbqG9zf45g6+Meq1vJGGV6CQ4Hixi2622u1mji4gM0quG+GdZtNpDXP4BmWXsivjx6Iq1yJ4n7KxBKjgQoFjIFYJmsFA4nqJoBwMMU8IXFkggTHlctrxXFcmXsPxil/lcXgZwRI7mwr4zlSqB/CA4UR0rRvSqlWCPHvy5OnDx08f/vT044+fPvwB7OF5KAy86zCel3m/f/vZH19/BH778ZvfP//CjOdl/PPvP3n+8y8vMi80WV8+ev740bOvPv31u88N8B6DkzL8GEeIg1voFBzSSN6gYQE0Ya/HOA4h1hgwlEgDcCRCDXhrBYkJ10e6C+8yWSlMwPeW9zWtRyFbCmwA3gwjDbhPKelTZrydm+la5dtZxnPz4mxZxh1CeGJae7AV4NEykSmPTSYHIdJkHhAZbThHMRIgvUYXCBlo9zDW/LqPA0Y5nQlwD4M+xEaXHOOJMJOu40jGZWUSKEOt+Wb/LuhTYjI/RCc6Um4LSEwmEdHc+B5cChgZFcOIlJF7UIQmkUcrFmgO50JGeo4IBaMp4tzEuc1WmtybUJYsY9j3ySrSkUzghQm5ByktI4d0MQhhlBg14zgsY9/nC5miEBxQYRRB9R2SjmUcYFwZ7rsYidfb1ndkBTInSHplyUxbAlF9P67IDCKT8R6LtOraY9iYHf3lXEvtPYQIPIVThMCd9014mlCz6BuhrCrXkck3N6Ceq+k4Rly2SWlfYwgs5lrKHqE5rdCzv9oqPCsYR5BVWb610FNmNGHYWEpvk2ChlVLM0k1rFnGbR/CVrB6EUEurdMzN+bpi8evuMcm5/xc46LU5srC/sm+OIUHmhDmGGOyZyq2kLM2UdDsp2tLIm+mbdhMGe6vfiXD8subnFmQsbZ7/id7nrXU959/vVNWV7S6nCvcf7G2GcBkfIHmcXLQ2F63N/7G1qdrLFw3NRUNz0dD8bQ3Npoexy496lJWo8rnPDBNyJFYE7XHV/XC596djOakGilQ8ZkpC+TJfTsPNGVSvAaPiAyzCoxAmchlXrTDnuek5BwnlsnWyKm2r/msZ7dNp/hTPXT/ZlAQoNvOOX8zLbk1ks83W5jFoYV6N5rwswFdGX11EaTFdRN0golV/NRGuc14qOgYVbfdFKuxSVOThBGD6UNxvZIpkusmUnqZxyvjr6J57pKucqd+2Z7i9TuPcIq2JKKWbLqKUhqE8PLanzznWnY451J5RRqv9NmJt79YGEusjcJpqaqV2Aph0rZl86yRfRok0yNNSBck87lqByD39V0pLwrgYQh5mMHUpc0CEBWKA4EgmezkOJC6J68hN828V56VB+LeJs7ejjGYzFIiKmc1QXsuMGK++ITgd0KUUfRROT8GELNkhlI7yW24a3Snmogj1FLNSdm+8uFWv8r2ofQC02aOQJCHMj5RyNc/g6nUhp3QfSun2XdkmF07m4/M4dl9O2qqaFSdIq7KMvb1TvqSqblblG4tdp+28+Jh48xOhJK1tllY3S6s6PM6xIygt16zwm1cZzTc8Draz1i41lmq089k2ndyXmT+U7eqSZDMkliMlOTlgSvuETlf5S8KzXZLd07oMkPgQzQCensmSaXJO/uFxUcQOswXSw6sgGr2qE3P8pvAUZPfl5IKx7tkLsmrLTQbEWbFyhs8CVlSN3FO2yYvyvR+Dg/VHu1k5VbPrEn0mwJLhrvWh4/caA88f1Jy2P6o16g2n1vZ79VrP9+vuyHedYd97IOWJMHL9LIBjGGGyyr//oOZ3vgMRrd+wXApoZFP1bsJWZPUdCNer/g6E9IqU5Y3chtfzBrXB0G3WGt6wWWu36r3awGsOvZ6s5M1x74EFThTY7Q+H47Hv1ZoDiWs4Pb/W69cHtWZ71PfG7qgxdCQ4D8SZWP9f56jSdfVPUEsDBBQAAAAIANo7LF1l+6JaJQMAAOwKAAANAAAAeGwvc3R5bGVzLnhtbNWW32/bNhDH3wfsfyD4rlBSJNc2LBdxHBUF2mBAPLSvtETZRPlDoKhE7rD/vUdJtmQ0XTpvRbcnksfj577UkScuXjdSoEdmKq5VgoMrHyOmMp1ztUvw75vUm2JUWapyKrRiCT6wCr9e/vrLorIHwR72jFkECFUleG9tOSekyvZM0upKl0zBTKGNpBaGZkeq0jCaV26RFCT0/QmRlCvcEeYy+x6IpOZTXXqZliW1fMsFt4eWhZHM5m93Shu6FSC1CSKaoSaYmBA15hiktX4VR/LM6EoX9gq4RBcFz9jXcmdkRmg2kIB8GSmIiR+e7b0xF5IiYtgjd+nDy0Whla1QpmtlExwB2212/knpJ5W6Kchw77VcVJ/RIxVgCTBZLjIttEEWIjPnBBZFJes8bkqrK3RPjdFPbqagkotDNxc6Q6u4d5YcEuCMpAtzHmz6YizDqXg2yLO84Pol4C1TtjYH9EbbPc/+TfLDhzfrzWh921TA4UKckhDizrBcwGm1zKgUBqjvbw4lYBVcrA7T+r3gvTP0EITxaEHbQNytNjlc5GNkl+nOtFwIVlhYYPhu71qrS+ImrYWDtVzknO60osIhjyv6DmAzJsSDu+wfizN2UyBVy1Tat3mCoWy43R+7IKjvdphu4PhjWsceYV9dhEVNceKfrY5mf2s5omUpDve13DKTtgWnT/k3ocGl0M7qruQwuhF8pyQ7fl56HKK9NvwzuLozl4GBQS2Dim15NrY8GVpuWHPUTJri29/yu3X/NIXhf17hj/yG7rpepO//dDhJf/lHFeasvpysyJXcBN87gWIkfltzYbl6prYAM2+GstLOWvcoOI8CjJwVtBZ2c5pM8NB/z3Jey/Dk9Rt/1Lb3GvrvXFENJi4G7PBdZdsW1YYn+I+71avZ+i4Nvam/mnrRNYu9Wbxae3F0u1qv05kf+rd/jp4m/+Bh0r4m4DwE0bwS4GX6zfbiHwYb/LqGQSe//X4ge6x9Fk78mzjwvfTaD7xoQqfedHIde2kchOtJtLqL03ikPb7wAeOTIBjEx3PLJRNcsXP5m7EVkgTDv9gEOWaCDM/U5RdQSwMEFAAAAAgA2jssXTiQeVPSAAAATwEAABQAAAB4bC9zaGFyZWRTdHJpbmdzLnhtbG2QzUoEMRCE7z5FyGk9OJn1oCJJFnZREFlcdXyAdtLOBPIzpjuib++ICDJ6rK+qoCi9eY9BvGEhn5OR66aVAlOfnU+DkU/d9cmFFMSQHISc0MgPJLmxR5qIxVxNZOTIPF0qRf2IEajJE6bZecklAs+yDIqmguBoROQY1GnbnqkIPknR55rYyHMpavKvFXc/2mryVrPd3u1FB88BVw9IXGrPtaA71oqtVl+R79gNY1yye3bNknWeAx66JX48XO3+0j0wFg/hP4cIxOp2+DVEzY/YT1BLAwQUAAAACADaOyxdkcYEcSoBAABRAgAAEQAAAGRvY1Byb3BzL2NvcmUueG1slZLLasMwEEX3hf6D0d6WHyEEYTvQlqwaKDSlJTshTRxR64Gk1vHfV3ESx4FsuhzdO2fuDCqXB9lGv2Cd0KpCWZKiCBTTXKimQh+bVbxAkfNUcdpqBRXqwaFl/fhQMkOYtvBmtQHrBbgokJQjzFRo770hGDu2B0ldEhwqiDttJfWhtA02lH3TBnCepnMswVNOPcVHYGxGIjojORuR5se2A4AzDC1IUN7hLMnw1evBSne3YVAmTil8b+Cu9SKO7oMTo7HruqQrBmvIn+Gv9ev7sGos1PFWDFBdckaYBeq1rUs8LcLhWur8Otx4J4A/9UG/83Ze5NQHPAoByCnuRfksnl82K1TnaT6P00WcLzZZQfI5KYrtceRN/xUoz0P+Q5zNJsQL4JT79hPUf1BLAwQUAAAACADaOyxdYUkJEHoBAAARAwAAEAAAAGRvY1Byb3BzL2FwcC54bWydkkFP4zAQhe9I/IfId+oEEEKVY4QKiMOuqNQCZ+NMGgvHtjxD1O6vx0nVkC6cuL2ZeXr5MmNxs21t1kFE413JilnOMnDaV8ZtSva8fji7ZhmScpWy3kHJdoDsRp6eiGX0ASIZwCxFOCxZQxTmnKNuoFU4S2OXJrWPraJUxg33dW003Hn90YIjfp7nVxy2BK6C6iyMgWyfOO/ot6GV1z0fvqx3IeVJcRuCNVpR+kv51+jo0deU3W81WMGnQ5GCVqA/oqGdzAWflmKllYVFCpa1sgiCfzXEI6h+aUtlIkrR0bwDTT5maP6ltZ2z7E0h9Dgl61Q0yhHb2/bFoG1AivLVx3dsAAgFH5uDnHqn2lzKYjAkcWzkI0jSx4hrQxbwqV6qSD8QF1PigYFNGFc9X/GN7/Cl/7IXvg3KpQXyUf0x7h2fw9rfKYLDOo+bYtWoCFW6wLjusSEeE1e0vX/RKLeB6uD5PuiP/7J/4bK4muUXeT7c/NAT/Osty09QSwECFAAUAAAACADaOyxdYu6daE8BAACQBAAAEwAAAAAAAAAAAAAAgAEAAAAAW0NvbnRlbnRfVHlwZXNdLnhtbFBLAQIUABQAAAAIANo7LF21VTAj6wAAAEwCAAALAAAAAAAAAAAAAACAAYABAABfcmVscy8ucmVsc1BLAQIUABQAAAAIANo7LF0hSu71vAMAALkJAAAPAAAAAAAAAAAAAACAAZQCAAB4bC93b3JrYm9vay54bWxQSwECFAAUAAAACADaOyxdSgtT4wQBAABJAwAAGgAAAAAAAAAAAAAAgAF9BgAAeGwvX3JlbHMvd29ya2Jvb2sueG1sLnJlbHNQSwECFAAUAAAACADaOyxdaD6+qrACAABHBwAAGAAAAAAAAAAAAAAAgAG5BwAAeGwvd29ya3NoZWV0cy9zaGVldDEueG1sUEsBAhQAFAAAAAgA2jssXfZgtEHoBgAAESIAABMAAAAAAAAAAAAAAIABnwoAAHhsL3RoZW1lL3RoZW1lMS54bWxQSwECFAAUAAAACADaOyxdZfuiWiUDAADsCgAADQAAAAAAAAAAAAAAgAG4EQAAeGwvc3R5bGVzLnhtbFBLAQIUABQAAAAIANo7LF04kHlT0gAAAE8BAAAUAAAAAAAAAAAAAACAAQgVAAB4bC9zaGFyZWRTdHJpbmdzLnhtbFBLAQIUABQAAAAIANo7LF2RxgRxKgEAAFECAAARAAAAAAAAAAAAAACAAQwWAABkb2NQcm9wcy9jb3JlLnhtbFBLAQIUABQAAAAIANo7LF1hSQkQegEAABEDAAAQAAAAAAAAAAAAAACAAWUXAABkb2NQcm9wcy9hcHAueG1sUEsFBgAAAAAKAAoAgAIAAA0ZAAAAAA==";
// modelo da lista consolidada: clone de "LM Consolidada.xlsx" com a aba LLI vazia
// (só o cabeçalho + a linha 2 guardando o estilo de cada coluna). A capa vem do próprio
// arquivo de referência — sem logotipo, slogan, nome de projeto ou de empresa.
const TEMPLATE_CONSOLIDADA_B64 = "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";
/* ---------------- leitura de arquivo .xlsx (sem bibliotecas externas) ---------------- */
// .xlsx é um ZIP contendo XML. Lemos o ZIP na mão (End Of Central Directory + Central
// Directory) e usamos a API nativa DecompressionStream("deflate-raw") do navegador para
// descomprimir cada parte — não precisa de nenhuma biblioteca de terceiros.
async function readZipEntries(arrayBuffer){
  const bytes = new Uint8Array(arrayBuffer);
  const dv = new DataView(arrayBuffer);
  let eocdOffset = -1;
  const minStart = Math.max(0, bytes.length - 22 - 65557);
  for(let i = bytes.length - 22; i >= minStart; i--){
    if(dv.getUint32(i, true) === 0x06054b50){ eocdOffset = i; break; }
  }
  if(eocdOffset < 0) throw new Error("Não parece ser um arquivo .xlsx válido (ZIP não encontrado).");

  const totalEntries = dv.getUint16(eocdOffset+10, true);
  const cdOffset = dv.getUint32(eocdOffset+16, true);

  const centralEntries = [];
  let p = cdOffset;
  for(let i=0; i<totalEntries; i++){
    if(dv.getUint32(p, true) !== 0x02014b50) break;
    const compMethod = dv.getUint16(p+10, true);
    const compSize = dv.getUint32(p+20, true);
    const nameLen = dv.getUint16(p+28, true);
    const extraLen = dv.getUint16(p+30, true);
    const commentLen = dv.getUint16(p+32, true);
    const localHeaderOffset = dv.getUint32(p+42, true);
    const name = new TextDecoder("utf-8").decode(bytes.slice(p+46, p+46+nameLen));
    centralEntries.push({name, compMethod, compSize, localHeaderOffset});
    p += 46 + nameLen + extraLen + commentLen;
  }

  const result = {};
  for(const e of centralEntries){
    const lp = e.localHeaderOffset;
    if(dv.getUint32(lp, true) !== 0x04034b50) continue;
    const lNameLen = dv.getUint16(lp+26, true);
    const lExtraLen = dv.getUint16(lp+28, true);
    const dataStart = lp + 30 + lNameLen + lExtraLen;
    const raw = bytes.slice(dataStart, dataStart + e.compSize);
    let data;
    if(e.compMethod === 0){
      data = raw;
    } else if(e.compMethod === 8){
      const ds = new DecompressionStream("deflate-raw");
      const stream = new Blob([raw]).stream().pipeThrough(ds);
      data = new Uint8Array(await new Response(stream).arrayBuffer());
    } else {
      continue;
    }
    result[e.name] = data;
  }
  return result;
}

function parseSharedStrings(xmlBytes){
  if(!xmlBytes) return [];
  const xml = new TextDecoder("utf-8").decode(xmlBytes);
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  return [...doc.getElementsByTagName("si")].map(si=>{
    const tNodes = [...si.getElementsByTagName("t")];
    return tNodes.map(t=>t.textContent).join("");
  });
}

function colLettersToIndex(letters){
  let n = 0;
  for(const ch of letters) n = n*26 + (ch.charCodeAt(0)-64);
  return n-1;
}

function parseWorksheetTable(xmlBytes, sharedStrings){
  const xml = new TextDecoder("utf-8").decode(xmlBytes);
  const doc = new DOMParser().parseFromString(xml, "application/xml");
  const table = [];
  for(const row of doc.getElementsByTagName("row")){
    const rIdx = parseInt(row.getAttribute("r"), 10);
    const rowData = [];
    for(const c of row.getElementsByTagName("c")){
      const ref = c.getAttribute("r") || "";
      const m = ref.match(/^[A-Z]+/);
      if(!m) continue;
      const colIdx = colLettersToIndex(m[0]);
      const type = c.getAttribute("t");
      const vNode = c.getElementsByTagName("v")[0];
      const isNode = c.getElementsByTagName("is")[0];
      let value = null;
      if(type === "s" && vNode) value = sharedStrings[parseInt(vNode.textContent,10)] ?? "";
      else if(type === "inlineStr" && isNode) value = isNode.textContent;
      else if(vNode){
        value = vNode.textContent;
        // célula numérica: o .xlsx guarda sempre com ponto ("0.495"), então vira número aqui
        // e ninguém mais adiante confunde o ponto com separador de milhar
        if((!type || type === "n") && value.trim() !== "" && isFinite(Number(value))) value = Number(value);
      }
      rowData[colIdx] = value;
    }
    if(!isNaN(rIdx)) table[rIdx-1] = rowData;
  }
  return table;
}

function findFirstSheetPath(zipData){
  try{
    const wbXml = new TextDecoder("utf-8").decode(zipData["xl/workbook.xml"]);
    const wbDoc = new DOMParser().parseFromString(wbXml, "application/xml");
    const sheetEl = wbDoc.getElementsByTagName("sheet")[0];
    let rId = sheetEl.getAttribute("r:id");
    if(!rId){
      for(const attr of sheetEl.attributes){ if(attr.name.endsWith(":id")){ rId = attr.value; break; } }
    }
    const relsXml = new TextDecoder("utf-8").decode(zipData["xl/_rels/workbook.xml.rels"]);
    const relsDoc = new DOMParser().parseFromString(relsXml, "application/xml");
    const rel = [...relsDoc.getElementsByTagName("Relationship")].find(r=>r.getAttribute("Id")===rId);
    let target = rel.getAttribute("Target");
    target = target.replace(/^\//, "");
    if(!target.startsWith("xl/")) target = "xl/" + target;
    return target;
  }catch(e){
    return null;
  }
}

async function parseXlsxFile(arrayBuffer, fonte){
  const zipData = await readZipEntries(arrayBuffer);
  if(!zipData["xl/workbook.xml"]) throw new Error("Não encontrei xl/workbook.xml — não parece ser uma planilha .xlsx válida.");
  const sharedStrings = parseSharedStrings(zipData["xl/sharedStrings.xml"]);
  let sheetPath = findFirstSheetPath(zipData);
  if(!sheetPath || !zipData[sheetPath]) sheetPath = "xl/worksheets/sheet1.xml";
  if(!zipData[sheetPath]) throw new Error("Não encontrei a planilha dentro do arquivo.");

  const table = parseWorksheetTable(zipData[sheetPath], sharedStrings);
  return lerTabela(table, fonte, "planilha");
}

/* ---------------- leitura de PDF (lista de material do desenho) ---------------- */
// A procura da tabela dentro do PDF fica em pdf-bom.js; aqui ela recebe o vocabulário de
// colunas do app (o mesmo da planilha) e devolve uma tabela comum, que segue pelo lerTabela.
function campoDoCabecalho(titulo){
  return Object.keys(lerCabecalho([titulo]).mapa)[0] || null;
}
async function parsePdfFile(arrayBuffer, fonte, aoProgredir){
  if(!window.PdfBom) throw new Error("o leitor de PDF (pdf-bom.js) não foi carregado.");
  const lido = await window.PdfBom.lerListaDoPdf(new Uint8Array(arrayBuffer), campoDoCabecalho, aoProgredir);
  if(lido.tabela.length <= 1){
    if(lido.paginas && lido.semTexto.length === lido.paginas)
      throw new Error("o PDF não tem texto selecionável (parece escaneado, só imagem) — não há o que ler.");
    throw new Error(`nenhuma lista de material encontrada nas ${lido.paginas} folha(s) — procurei um cabeçalho com Item, Qtd e Descrição/Título/Especificação.`);
  }
  const r = lerTabela(lido.tabela, fonte, "pdf");
  r.pdf = lido;
  return r;
}

/* ---------------- escrita de arquivo .xlsx (sem bibliotecas externas) ---------------- */
function crc32(bytes){
  if(!crc32.table){
    const t = [];
    for(let n=0;n<256;n++){
      let c = n;
      for(let k=0;k<8;k++) c = (c&1) ? (0xEDB88320 ^ (c>>>1)) : (c>>>1);
      t[n] = c>>>0;
    }
    crc32.table = t;
  }
  let crc = 0xFFFFFFFF;
  for(let i=0;i<bytes.length;i++) crc = crc32.table[(crc ^ bytes[i]) & 0xFF] ^ (crc >>> 8);
  return (crc ^ 0xFFFFFFFF) >>> 0;
}

function makeZip(files, mimeType){
  const encoder = new TextEncoder();
  const parts = [];
  const centralParts = [];
  let offset = 0;

  for(const f of files){
    const nameBytes = encoder.encode(f.name);
    const data = f.data;
    const crc = crc32(data);
    const size = data.length;

    const local = new Uint8Array(30 + nameBytes.length);
    const lv = new DataView(local.buffer);
    lv.setUint32(0, 0x04034b50, true);
    lv.setUint16(4, 20, true);
    lv.setUint32(14, crc, true);
    lv.setUint32(18, size, true);
    lv.setUint32(22, size, true);
    lv.setUint16(26, nameBytes.length, true);
    local.set(nameBytes, 30);
    parts.push(local, data);

    const central = new Uint8Array(46 + nameBytes.length);
    const cv = new DataView(central.buffer);
    cv.setUint32(0, 0x02014b50, true);
    cv.setUint16(4, 20, true);
    cv.setUint16(6, 20, true);
    cv.setUint32(16, crc, true);
    cv.setUint32(20, size, true);
    cv.setUint32(24, size, true);
    cv.setUint16(28, nameBytes.length, true);
    cv.setUint32(42, offset, true);
    central.set(nameBytes, 46);
    centralParts.push(central);

    offset += local.length + data.length;
  }

  const centralStart = offset;
  const centralSize = centralParts.reduce((s,c)=>s+c.length, 0);

  const end = new Uint8Array(22);
  const ev = new DataView(end.buffer);
  ev.setUint32(0, 0x06054b50, true);
  ev.setUint16(8, files.length, true);
  ev.setUint16(10, files.length, true);
  ev.setUint32(12, centralSize, true);
  ev.setUint32(16, centralStart, true);

  return new Blob([...parts, ...centralParts, end], {type: mimeType});
}

function xmlEscape(s){
  return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;").replace(/"/g,"&quot;").replace(/'/g,"&apos;");
}
function colLetter(i){
  let s = "", n = i+1;
  while(n>0){ const rem=(n-1)%26; s=String.fromCharCode(65+rem)+s; n=Math.floor((n-1)/26); }
  return s;
}

// gera um .xlsx com uma ou mais planilhas. sheets: [{name, headers, rows}], rows = array de
// arrays (number -> célula numérica, qualquer outra coisa -> célula de texto).
function buildXlsxWorkbookBlob(sheets){
  const stringSet = [];
  const stringIndex = new Map();
  function sIdx(str){
    str = String(str);
    if(stringIndex.has(str)) return stringIndex.get(str);
    const idx = stringSet.length;
    stringSet.push(str);
    stringIndex.set(str, idx);
    return idx;
  }

  const sheetXmls = sheets.map(sheet=>{
    const cell = (ci, ri, val)=> typeof val === "number"
      ? `<c r="${colLetter(ci)}${ri}"><v>${val}</v></c>`
      : `<c r="${colLetter(ci)}${ri}" t="s"><v>${sIdx(val)}</v></c>`;
    let rowsXml = `<row r="1">${sheet.headers.map((h,ci)=>cell(ci,1,h)).join("")}</row>`;
    sheet.rows.forEach((r,ri)=>{
      const rn = ri+2;
      rowsXml += `<row r="${rn}">${r.map((v,ci)=>cell(ci,rn,v)).join("")}</row>`;
    });
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rowsXml}</sheetData></worksheet>`;
  });

  const sharedStringsXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="${stringSet.length}" uniqueCount="${stringSet.length}">${stringSet.map(s=>`<si><t xml:space="preserve">${xmlEscape(s)}</t></si>`).join("")}</sst>`;
  const sheetEntriesXml = sheets.map((s,i)=>`<sheet name="${xmlEscape(s.name)}" sheetId="${i+1}" r:id="rId${i+1}"/>`).join("");
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetEntriesXml}</sheets></workbook>`;

  const wbRelEntries = sheets.map((s,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i+1}.xml"/>`).join("");
  const workbookRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRelEntries}<Relationship Id="rId${sheets.length+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>`;

  const contentTypesOverrides = sheets.map((s,i)=>`<Override PartName="/xl/worksheets/sheet${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join("");
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${contentTypesOverrides}<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>`;
  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`;

  const enc = new TextEncoder();
  const files = [
    {name:"[Content_Types].xml", data:enc.encode(contentTypes)},
    {name:"_rels/.rels", data:enc.encode(rootRels)},
    {name:"xl/workbook.xml", data:enc.encode(workbookXml)},
    {name:"xl/_rels/workbook.xml.rels", data:enc.encode(workbookRels)},
    {name:"xl/sharedStrings.xml", data:enc.encode(sharedStringsXml)},
  ];
  sheetXmls.forEach((xml,i)=> files.push({name:`xl/worksheets/sheet${i+1}.xml`, data:enc.encode(xml)}));

  return makeZip(files, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
}

function buildListaCompactadaSheet(grouped){
  const headers = ["Item","Qtd","Especificação","Descrição","Material","Massa (kg)"];
  const rows = grouped.map((g,i)=>[String(i+1), g.qtd, g.especificacao, g.descricao, g.material, Math.round(g.massa*100)/100]);
  return {name:"Lista Compactada", headers, rows};
}

// espessura de chapa com a fração em polegada junto do mm, quando disponível (ex:
// "3/4\" (19,05 mm)") — igual ao jeito que aparecia na descrição original.
function chapaThicknessLabel(r){
  return r.fracLabel ? `${r.fracLabel} (${fmt(r.thickness,2)} mm)` : `${fmt(r.thickness,2)} mm`;
}

function buildResumoCorteSheet(){
  const headers = ["Tipo","Material","Espessura / Bitola","Tamanho comercial","Qtd. comercial necessária","Aproveitamento","Peças","Massa total (kg)"];
  const rows = [];
  lastChapaResults.forEach(r=>{
    if(!r) return;
    rows.push([
      r.circular ? "Chapa circular" : "Chapa retangular", r.material,
      chapaThicknessLabel(r), r.comercialLabel, r.count,
      (r.utilization*100).toFixed(1)+"%", r.pecas, Math.round(r.massaTotal*100)/100,
    ]);
  });
  lastBarraResults.forEach(r=>{
    if(!r) return;
    rows.push([
      "Barra / Tubo", r.material, r.identidade, r.comercialLabel, r.count,
      (r.utilization*100).toFixed(1)+"%", r.pecas, Math.round(r.massaTotal*100)/100,
    ]);
  });
  return {name:"Resumo de Corte", headers, rows};
}

// quantidade de material em unidades de obra: chapas em m² (área real das peças) e
// perfis/tubos em m (comprimento total), por espessura/bitola + material. Ordenado
// alfabeticamente pela coluna descritiva (espessura / bitola), como o resto da lista
// consolidada.
function buildChapasM2Sheet(){
  const headers = ["Material","Espessura","Área total (m²)","Peças"];
  const items = lastChapaResults.filter(Boolean).map(r=>({label:(r.circular?"Ø ":"")+chapaThicknessLabel(r), r}));
  items.sort((a,b)=> a.label.localeCompare(b.label, "pt-BR", {sensitivity:"base"}));
  const rows = items.map(({label,r})=>[r.material, label, Math.round(r.areaM2*100)/100, r.pecas]);
  return {name:"Chapas (m²)", headers, rows};
}
function buildPerfisMSheet(){
  const headers = ["Material","Bitola / Perfil","Comprimento total (m)","Peças"];
  const items = [...lastBarraResults.filter(Boolean)];
  items.sort((a,b)=> a.identidade.localeCompare(b.identidade, "pt-BR", {sensitivity:"base"}));
  const rows = items.map(r=>[r.material, r.identidade, Math.round(r.lengthM*100)/100, r.pecas]);
  return {name:"Perfis (m)", headers, rows};
}

/* ---------------- exportação clonando os modelos reais (.xlsx) ---------------- */
function base64ToArrayBuffer(b64){
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for(let i=0;i<bin.length;i++) bytes[i] = bin.charCodeAt(i);
  return bytes.buffer;
}
function bytesToText(bytes){ return new TextDecoder("utf-8").decode(bytes); }
function textToBytes(text){ return new TextEncoder().encode(text); }

// lê o style="s" aplicado à célula `ref` (ex: "D2") dentro de um XML de worksheet já decodificado
function extractCellStyle(xml, ref){
  const idx = xml.indexOf(`<c r="${ref}"`);
  if(idx < 0) return null;
  const tagEnd = xml.indexOf(">", idx);
  const tag = xml.slice(idx, tagEnd+1);
  const m = tag.match(/\ss="(\d+)"/);
  return m ? m[1] : null;
}

// monta uma célula OOXML reaproveitando o estilo do modelo. Usa inlineStr para texto —
// assim não precisamos tocar em xl/sharedStrings.xml do arquivo original.
function tplCell(ref, style, value, isText){
  const sAttr = style ? ` s="${style}"` : "";
  if(value===null || value===undefined || value===""){
    return `<c r="${ref}"${sAttr}/>`;
  }
  if(isText){
    return `<c r="${ref}"${sAttr} t="inlineStr"><is><t xml:space="preserve">${xmlEscape(value)}</t></is></c>`;
  }
  return `<c r="${ref}"${sAttr}><v>${value}</v></c>`;
}

// melhor esforço: atualiza docProps/app.xml para refletir abas extras adicionadas (LLI (2), (3)...)
function patchAppXmlAddSheets(appXmlText, newSheetNames){
  if(!appXmlText || !newSheetNames.length) return appXmlText;
  let xml = appXmlText;

  // a contagem de planilhas é sempre o primeiro <vt:i4> dentro de HeadingPairs (o rótulo
  // pode estar em qualquer idioma — "Worksheets", "Planilhas" etc. — não filtramos por texto)
  const hpMatch = xml.match(/<HeadingPairs><vt:vector size="(\d+)" baseType="variant">([\s\S]*?)<\/vt:vector><\/HeadingPairs>/);
  const tpMatch = xml.match(/<TitlesOfParts><vt:vector size="(\d+)" baseType="lpstr">([\s\S]*?)<\/vt:vector><\/TitlesOfParts>/);
  if(!hpMatch || !tpMatch) return xml;

  const firstI4 = hpMatch[2].match(/<vt:i4>(\d+)<\/vt:i4>/);
  if(!firstI4) return xml;
  const oldSheetCount = parseInt(firstI4[1], 10);

  const newHpInner = hpMatch[2].replace(/<vt:i4>\d+<\/vt:i4>/, `<vt:i4>${oldSheetCount+newSheetNames.length}</vt:i4>`);
  xml = xml.replace(hpMatch[0], `<HeadingPairs><vt:vector size="${hpMatch[1]}" baseType="variant">${newHpInner}</vt:vector></HeadingPairs>`);

  const titleEntries = tpMatch[2].match(/<vt:lpstr>[\s\S]*?<\/vt:lpstr>/g) || [];
  titleEntries.splice(oldSheetCount, 0, ...newSheetNames.map(s=>`<vt:lpstr>${xmlEscape(s)}</vt:lpstr>`));
  const newSize = parseInt(tpMatch[1],10) + newSheetNames.length;
  xml = xml.replace(tpMatch[0], `<TitlesOfParts><vt:vector size="${newSize}" baseType="lpstr">${titleEntries.join("")}</vt:vector></TitlesOfParts>`);

  return xml;
}

// gera um .xlsx idêntico ao modelo "LISTA PRELIMINAR" (título + cabeçalho originais
// preservados), a partir de um ou mais grupos nomeados de linhas — cada grupo vira uma
// aba própria (a primeira reaproveita a aba "Sheet1" original; as demais são clonadas
// dela, com o mesmo título/cabeçalho/estilo, só o nome da aba muda).
async function buildListaXlsxFromTemplate(groups){
  const zipData = await readZipEntries(base64ToArrayBuffer(TEMPLATE_LISTA_B64));
  const sheetPath = "xl/worksheets/sheet1.xml";
  const templateXml = bytesToText(zipData[sheetPath]);

  // estilos observados nas linhas de dados reais do modelo
  const styles = {A:"2", B:"3", C:"4", D:"5", E:"3", F:"3"};

  const sheetDataStart = templateXml.indexOf("<sheetData>") + "<sheetData>".length;
  const sheetDataEnd = templateXml.indexOf("</sheetData>");
  const head = templateXml.slice(0, sheetDataStart);
  const body = templateXml.slice(sheetDataStart, sheetDataEnd);
  const row3Idx = body.indexOf('<row r="3"');
  const keptHead = row3Idx>=0 ? body.slice(0, row3Idx) : body; // título (linha 1) + cabeçalho (linha 2)
  const tail = templateXml.slice(sheetDataEnd);

  function buildSheetXml(rows){
    const rowsXml = rows.map((g,i)=>{
      const r = i+3;
      return `<row r="${r}">` +
        tplCell(`A${r}`, styles.A, String(i+1), true) +
        tplCell(`B${r}`, styles.B, Math.round(g.qtd*100)/100, false) +
        tplCell(`C${r}`, styles.C, g.especificacao, true) +
        tplCell(`D${r}`, styles.D, g.descricao, true) +
        tplCell(`E${r}`, styles.E, g.material, true) +
        tplCell(`F${r}`, styles.F, Math.round(g.massa*100)/100, false) +
        `</row>`;
    }).join("");
    const lastRow = 2 + rows.length;
    let xml = head + keptHead + rowsXml + tail;
    xml = xml.replace(/<dimension ref="[^"]*"\s*\/>/, `<dimension ref="A1:F${lastRow}"/>`);
    return xml;
  }

  const wbXmlOrig = bytesToText(zipData["xl/workbook.xml"]);
  const sheet1Tag = (wbXmlOrig.match(/<sheet [^>]*r:id="[^"]*"[^>]*\/>/) || [])[0]
    || '<sheet name="Sheet1" sheetId="1" r:id="rId1"/>';
  const sheet1IdM = sheet1Tag.match(/sheetId="(\d+)"/);
  const sheet1RidM = sheet1Tag.match(/r:id="([^"]+)"/);
  const sheet1Id = sheet1IdM ? parseInt(sheet1IdM[1],10) : 1;
  const sheet1Rid = sheet1RidM ? sheet1RidM[1] : "rId1";
  let nextSheetId = Math.max(1000, sheet1Id) + 1;

  const sheetEntries = [];
  const relEntries = [];
  const contentOverrides = [];
  const newFiles = [];
  const newSheetNames = [];

  groups.forEach((group, gIdx)=>{
    const isFirst = gIdx===0;
    const partName = isFirst ? "worksheets/sheet1.xml" : `worksheets/sheetLista${gIdx+1}.xml`;
    const rid = isFirst ? sheet1Rid : `rId${100+gIdx}`;
    const sheetId = isFirst ? sheet1Id : nextSheetId++;
    sheetEntries.push(`<sheet name="${xmlEscape(group.name)}" sheetId="${sheetId}" r:id="${rid}"/>`);
    if(!isFirst){
      relEntries.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${partName}"/>`);
      contentOverrides.push(`<Override PartName="/xl/${partName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
      newSheetNames.push(group.name);
    }
    newFiles.push({name:`xl/${partName}`, data: textToBytes(buildSheetXml(group.rows))});
  });

  let wbXml = wbXmlOrig.replace(/<sheets>[\s\S]*?<\/sheets>/, `<sheets>${sheetEntries.join("")}</sheets>`);
  let relsXml = bytesToText(zipData["xl/_rels/workbook.xml.rels"])
    .replace("</Relationships>", relEntries.join("") + "</Relationships>");
  let ctXml = bytesToText(zipData["[Content_Types].xml"])
    .replace("</Types>", contentOverrides.join("") + "</Types>");
  const appXml = zipData["docProps/app.xml"] ? bytesToText(zipData["docProps/app.xml"]) : null;
  const patchedAppXml = appXml ? patchAppXmlAddSheets(appXml, newSheetNames) : null;

  const skip = new Set(["xl/workbook.xml","xl/_rels/workbook.xml.rels","[Content_Types].xml","docProps/app.xml", sheetPath]);
  const files = [];
  for(const [name, data] of Object.entries(zipData)){
    if(skip.has(name)) continue;
    files.push({name, data});
  }
  files.push({name:"xl/workbook.xml", data: textToBytes(wbXml)});
  files.push({name:"xl/_rels/workbook.xml.rels", data: textToBytes(relsXml)});
  files.push({name:"[Content_Types].xml", data: textToBytes(ctXml)});
  if(patchedAppXml) files.push({name:"docProps/app.xml", data: textToBytes(patchedAppXml)});
  newFiles.forEach(f=>files.push(f));

  return makeZip(files, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
}

// leitor do modelo "Lista consolidada": pega da aba "LLI" do modelo (clone de
// "LM Consolidada.xlsx") o estilo de cada coluna, as larguras e a configuração de página, e
// devolve o construtor do XML de uma aba. Os dois geradores que usam o modelo passam por aqui,
// então qualquer conteúdo exportado sai com exatamente o mesmo layout de 6 colunas:
// Item No. | Especificação | Área total (m²) | Comprimento (m) | Material | Total QTY.
// Cada linha preenche só a coluna que se aplica (chapa usa Área, perfil/tubo usa Comprimento,
// item solto usa Total QTY) e marca "-" nas outras.
const CONSOLIDADA_HEADERS = ["Item No.", "Especificação", "Área total (m²)", "Comprimento (m)", "Material", "Total QTY"];
const CONSOLIDADA_COLS = ["A","B","C","D","E","F"];

function makeConsolidadaSheetWriter(templateXml){
  // os fallbacks são os índices de estilo do próprio modelo embutido — só entram em ação se
  // alguém trocar o modelo por um sem a linha 2 de referência
  const FALLBACK_DATA = {A:"23", B:"24", C:"23", D:"23", E:"23", F:"23"};
  const FALLBACK_HEAD = {A:"1", B:"1", C:"19", D:"1", E:"1", F:"1"};
  const dataStyle = {}, headStyle = {};
  CONSOLIDADA_COLS.forEach(c=>{
    dataStyle[c] = extractCellStyle(templateXml, c+"2") || FALLBACK_DATA[c];
    headStyle[c] = extractCellStyle(templateXml, c+"1") || FALLBACK_HEAD[c];
  });

  const rootTag = (templateXml.match(/<worksheet[^>]*>/) || [])[0]
    || '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">';
  const colsXml = (templateXml.match(/<cols>[\s\S]*?<\/cols>/) || [])[0] || "";
  // o r:id do pageSetup aponta para o printerSettings da aba original; as abas extras não têm
  // esse relacionamento, então sai fora (o resto — papel A4, paisagem, margens — fica igual)
  const pageMarginsXml = (templateXml.match(/<pageMargins[^>]*\/>/) || [])[0] || "";
  const pageSetupXml = ((templateXml.match(/<pageSetup[^>]*\/>/) || [])[0] || "")
    .replace(/\sr:id="[^"]*"/, "");
  const sheetFormatXml = (templateXml.match(/<sheetFormatPr[^>]*\/>/) || [])[0] || '<sheetFormatPr defaultRowHeight="15"/>';
  const headerRowAttrs = ((templateXml.match(/<row r="1"([^>]*)>/) || [])[1] || ' ht="52.5" customHeight="1"')
    .replace(/\sspans="[^"]*"/, "");

  const headerRowXml = `<row r="1"${headerRowAttrs}>` +
    CONSOLIDADA_COLS.map((c,i)=> tplCell(`${c}1`, headStyle[c], CONSOLIDADA_HEADERS[i], true)).join("") +
    `</row>`;

  // `pageRows`: linhas no shape consolidado ({especificacao, area, comprimento, material, qty});
  // `startItemNo`: primeiro "Item No." da aba — a numeração é contínua entre as abas, não
  // reinicia a cada página nova.
  return function buildSheetXml(pageRows, startItemNo){
    let rowsXml = headerRowXml;
    pageRows.forEach((g,i)=>{
      const r = i+2;
      const lines = estimateWrappedLines(g.especificacao);
      const rowAttrs = lines>1 ? ` ht="${lines*LLI_CONSOLIDADO_LINE_HEIGHT_PT}" customHeight="1"` : "";
      rowsXml += `<row r="${r}"${rowAttrs}>` +
        tplCell(`A${r}`, dataStyle.A, startItemNo + i, false) +
        tplCell(`B${r}`, dataStyle.B, g.especificacao, true) +
        tplCell(`C${r}`, dataStyle.C, g.area!=null ? g.area : "-", g.area==null) +
        tplCell(`D${r}`, dataStyle.D, g.comprimento!=null ? g.comprimento : "-", g.comprimento==null) +
        tplCell(`E${r}`, dataStyle.E, g.material, true) +
        tplCell(`F${r}`, dataStyle.F, g.qty!=null ? g.qty : "-", g.qty==null) +
        `</row>`;
    });
    const lastRow = 1 + pageRows.length;
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${rootTag}<dimension ref="A1:F${lastRow}"/>` +
      `${sheetFormatXml}${colsXml}<sheetData>${rowsXml}</sheetData>${pageMarginsXml}${pageSetupXml}</worksheet>`;
  };
}

// gera a lista consolidada a partir de um ou mais grupos nomeados de linhas no shape genérico
// ({especificacao, descricao, material, qtd, massa, pecas?}) — usado pelos conteúdos que não
// são a "lista consolidada" propriamente dita (resumo de corte, lista compactada, itens
// soltos). Cada grupo vira uma ou mais abas, no máximo 14 itens por aba (abas extras
// "Nome (2)", "Nome (3)"...). Especificação e descrição entram juntas na coluna B, e a
// quantidade na coluna "Total QTY" — as colunas de área e comprimento ficam com "-", porque
// esses conteúdos contam peças, não m²/m.
// `applyBuffer` soma os 5% de folga do modelo original (peças soltas/consumíveis); para
// conteúdos que já são a quantidade final a comprar (resumo de corte) ele vem desligado.
async function buildLLIXlsxFromTemplate(groups, applyBuffer=true){
  const zipData = await readZipEntries(base64ToArrayBuffer(TEMPLATE_CONSOLIDADA_B64));
  const templateXml = bytesToText(zipData["xl/worksheets/sheet2.xml"]);
  const writeSheet = makeConsolidadaSheetWriter(templateXml);

  const PAGE_SIZE = 14;
  // achata os grupos numa lista de páginas, cada uma sabendo seu nome de aba
  const pages = [];
  groups.forEach(group=>{
    const rows = group.rows.map(g=>({
      especificacao: `${g.especificacao||""} ${g.descricao||""}`.trim(),
      area: null,
      comprimento: null,
      material: g.material,
      qty: g.pecas!=null ? g.pecas
        : (applyBuffer ? Math.ceil((g.qtd||0)*1.05) : Math.round((g.qtd||0)*100)/100),
    }));
    const chunks = [];
    for(let i=0;i<rows.length;i+=PAGE_SIZE) chunks.push(rows.slice(i, i+PAGE_SIZE));
    if(chunks.length===0) chunks.push([]);
    chunks.forEach((chunk,ci)=> pages.push({rows:chunk, name: ci===0 ? group.name : `${group.name} (${ci+1})`}));
  });
  if(pages.length===0) pages.push({rows:[], name:"LLI"});

  return assembleLLIWorkbook(zipData, pages, writeSheet);
}

// monta o pacote final do .xlsx a partir do modelo "Lista consolidada" (aba Cover Page
// preservada como está no modelo) e uma lista de páginas já prontas ({rows, name}) — comum ao
// buildLLIXlsxFromTemplate (conteúdos genéricos) e ao buildConsolidadoLLIXlsx (lista
// consolidada propriamente dita). `buildSheetXml(pageRows, startItemNo)` gera o XML da
// planilha de cada página; o "Item No." é contínuo entre as abas, então cada chamada recebe o
// número em que aquela página começa.
function assembleLLIWorkbook(zipData, pages, buildSheetXml){
  const wbXmlOrig = bytesToText(zipData["xl/workbook.xml"]);
  const coverSheetTag = (wbXmlOrig.match(/<sheet [^>]*name="Cover Page"[^>]*\/>/) || [])[0]
    || '<sheet name="Cover Page" sheetId="2" r:id="rId1"/>';
  const lliSheetTag = (wbXmlOrig.match(/<sheet [^>]*name="LLI"[^>]*\/>/) || [])[0]
    || '<sheet name="LLI" sheetId="1" r:id="rId2"/>';
  // sheetId precisa ser único no workbook — usamos uma faixa alta para as páginas extras,
  // bem longe dos ids 1/2 já usados pelas abas originais (Cover Page e LLI).
  const usedSheetIds = [coverSheetTag, lliSheetTag].map(t=>{
    const m = t.match(/sheetId="(\d+)"/);
    return m ? parseInt(m[1],10) : 0;
  });
  let nextSheetId = Math.max(1000, ...usedSheetIds) + 1;

  // o r:id das abas extras também precisa ser único — o modelo já gasta rIds com as duas abas,
  // os estilos, o tema e a tabela de strings, então continuamos a partir do maior que existe
  // em vez de chutar uma faixa fixa (chutar colidia com o rId dos estilos).
  const relsXmlOrig = bytesToText(zipData["xl/_rels/workbook.xml.rels"]);
  const usedRelNums = (relsXmlOrig.match(/Id="rId(\d+)"/g) || [])
    .map(s=> parseInt(s.replace(/\D/g,""), 10));
  let nextRelNum = Math.max(0, ...usedRelNums) + 1;

  const sheetEntries = [coverSheetTag];
  const relEntries = [];
  const contentOverrides = [];
  const newFiles = [];
  const newSheetNames = [];
  // área de impressão de cada aba gerada: o modelo traz a do arquivo de referência, com o
  // número de linhas daquele arquivo — sem reescrever, a impressão cortaria (ou sobraria)
  // linhas conforme o tamanho da lista.
  const printAreas = [];
  let itemNo = 1;

  pages.forEach((page, pIdx)=>{
    const isFirst = pIdx===0;
    const partName = isFirst ? "worksheets/sheet2.xml" : `worksheets/sheetLLI${pIdx+1}.xml`;
    const sheetName = page.name;
    const rid = isFirst ? "rId2" : `rId${nextRelNum++}`;
    const sheetId = isFirst ? (usedSheetIds[1] || 1) : nextSheetId++;
    sheetEntries.push(`<sheet name="${xmlEscape(sheetName)}" sheetId="${sheetId}" r:id="${rid}"/>`);
    if(!isFirst){
      relEntries.push(`<Relationship Id="${rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="${partName}"/>`);
      contentOverrides.push(`<Override PartName="/xl/${partName}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`);
      newSheetNames.push(sheetName);
    }
    // localSheetId é a posição da aba na lista <sheets> — a Cover Page ocupa a 0, então as
    // páginas começam na 1.
    printAreas.push(`<definedName name="_xlnm.Print_Area" localSheetId="${pIdx+1}">'${sheetName.replace(/'/g,"''")}'!$A$1:$F$${1+page.rows.length}</definedName>`);
    newFiles.push({name:`xl/${partName}`, data: textToBytes(buildSheetXml(page.rows, itemNo))});
    itemNo += page.rows.length;
  });

  let wbXml = wbXmlOrig.replace(/<sheets>[\s\S]*?<\/sheets>/, `<sheets>${sheetEntries.join("")}</sheets>`);
  // troca as áreas de impressão das abas de lista (localSheetId >= 1) pelas recém-calculadas,
  // preservando a da Cover Page (localSheetId 0) e os demais nomes definidos do modelo
  wbXml = wbXml.replace(/<definedName name="_xlnm\.Print_Area" localSheetId="[1-9]\d*">[\s\S]*?<\/definedName>/g, "");
  wbXml = wbXml.replace(/<\/definedNames>/, printAreas.join("") + "</definedNames>");

  const relsXml = relsXmlOrig.replace("</Relationships>", relEntries.join("") + "</Relationships>");
  const ctXml = bytesToText(zipData["[Content_Types].xml"])
    .replace("</Types>", contentOverrides.join("") + "</Types>");

  const appXml = zipData["docProps/app.xml"] ? bytesToText(zipData["docProps/app.xml"]) : null;
  const patchedAppXml = appXml ? patchAppXmlAddSheets(appXml, newSheetNames) : null;

  const skip = new Set(["xl/workbook.xml","xl/_rels/workbook.xml.rels","[Content_Types].xml","docProps/app.xml","xl/worksheets/sheet2.xml"]);
  const files = [];
  for(const [name, data] of Object.entries(zipData)){
    if(skip.has(name)) continue;
    files.push({name, data});
  }
  files.push({name:"xl/workbook.xml", data: textToBytes(wbXml)});
  files.push({name:"xl/_rels/workbook.xml.rels", data: textToBytes(relsXml)});
  files.push({name:"[Content_Types].xml", data: textToBytes(ctXml)});
  if(patchedAppXml) files.push({name:"docProps/app.xml", data: textToBytes(patchedAppXml)});
  newFiles.forEach(f=>files.push(f));

  return makeZip(files, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet");
}

/* ---------------- paginação da lista consolidada ---------------- */
// medidas tiradas do arquivo de referência do usuário ("LM Consolidada.xlsx", A4 paisagem):
// largura da coluna B (Especificação, onde entra o texto mais longo) e altura de linha padrão
// — usadas só para ESTIMAR quantas linhas de texto quebrado cada item ocupa e decidir onde
// cortar a página no modo automático. Não é o motor de quebra de linha do Excel (isso exigiria
// medir a fonte de verdade), é uma estimativa por contagem de caracteres — suficiente pra
// decidir onde abrir aba nova sem estourar muito uma folha A4 impressa.
const LLI_CONSOLIDADO_CHARS_PER_LINE = 58;
const LLI_CONSOLIDADO_LINE_HEIGHT_PT = 15;
const LLI_CONSOLIDADO_PAGE_USABLE_PT = 430; // A4 paisagem, margens da referência, descontado o cabeçalho

function estimateWrappedLines(text){
  const len = String(text||"").length;
  return Math.max(1, Math.ceil(len / LLI_CONSOLIDADO_CHARS_PER_LINE));
}

// divide os itens soltos em páginas: modo "fixed" usa N itens por página (número fixo,
// escolhido pelo usuário); modo "auto" estima quantas linhas cada descrição ocupa quebrada na
// coluna B e enche cada página até o limite de altura impressa em A4 paisagem — itens com
// descrição longa cabem menos por página, igual ao ajuste manual que dá pra ver no arquivo de
// referência "LM Consolidada.xlsx" (as páginas de lá não têm todas o mesmo número de linhas).
function paginateConsolidadoOutro(rows, pageOpts){
  const pages = [];
  if(pageOpts && pageOpts.mode === "fixed"){
    const size = Math.max(1, pageOpts.size || 14);
    for(let i=0; i<rows.length; i+=size) pages.push(rows.slice(i, i+size));
  } else {
    let current = [], used = 0;
    rows.forEach(g=>{
      const h = estimateWrappedLines(g.especificacao) * LLI_CONSOLIDADO_LINE_HEIGHT_PT;
      if(current.length && used + h > LLI_CONSOLIDADO_PAGE_USABLE_PT){ pages.push(current); current = []; used = 0; }
      current.push(g); used += h;
    });
    if(current.length) pages.push(current);
  }
  if(pages.length===0) pages.push([]);
  return pages;
}

// linhas da lista consolidada, no shape usado pelo formato "Lista consolidada" (uma única coluna de texto
// combinando especificação+descrição — igual ao que vai pra coluna B do arquivo de
// referência). Funções puras e síncronas (sem precisar do template .xlsx) pra poderem ser
// reaproveitadas tanto na geração real quanto na pré-visualização, sem duplicar a lógica.
function buildConsolidadoCortavelRows(){
  return ordenarLista([
    ...lastChapaResults.filter(Boolean).map(r=>{
      const label = "Chapa " + (r.fracLabel ? `#${r.fracLabel} (${fmt(r.thickness,2)} mm)` : `e=${fmt(r.thickness,2)} mm`);
      return {especificacao: label, descricao: label, area: Math.round(r.areaM2*100)/100, comprimento: null, material: r.material, qty: null};
    }),
    ...lastBarraResults.filter(Boolean).map(r=>{
      const label = barraEspecificacaoCombinada(r);
      return {especificacao: label, descricao: label, area: null, comprimento: Math.round(r.lengthM*100)/100, material: r.material, qty: null};
    }),
  ]);
}
function buildConsolidadoOutroRows(){
  return ordenarLista(groupsWithExtra(lastGrouped).filter(isLooseOrUnclassified).map(g=>{
    const label = `${g.especificacao} ${g.descricao}`.trim();
    return {especificacao: label, descricao: label, area: null, comprimento: null, material: g.material, qty: Math.round(g.qtd*100)/100};
  }));
}

// gera a lista consolidada, igual ao arquivo de referência do usuário ("LM Consolidada.xlsx"):
// Item No. | Especificação | Área total (m²) | Comprimento (m) | Material | Total QTY — cada
// linha preenche só a coluna que se aplica (área OU comprimento OU quantidade) e usa "-" nas
// outras duas. Os itens cortáveis (chapas + perfis/tubos) vão todos numa aba "LLI" só, sem
// paginar; os itens soltos (parafusos, arruelas, curvas etc.) vêm depois, paginados em abas
// extras "LLI (2)", "LLI (3)"... conforme `pageOpts`. As duas listas saem em ordem alfabética
// por descrição (`pageOpts`: {mode:"auto"|"fixed", size}).
// monta as abas da lista consolidada: os itens cortáveis (chapas + perfis/tubos) numa aba só,
// sem paginar, e os itens soltos paginados logo depois. As abas são nomeadas pela POSIÇÃO —
// "LLI", "LLI (2)", "LLI (3)"... — e uma lista sem nenhum item cortável (só parafusos,
// arruelas, curvas etc.) começa direto na "LLI", sem deixar uma aba vazia na frente.
// Cada página sai marcada com `tipo` ("cortavel" ou "outro") para a prévia poder rotulá-la.
// Fonte única usada pela geração do .xlsx, pela pré-visualização e pela mensagem de status,
// pra que os três concordem sobre em que aba cada item vai parar.
function buildConsolidadoPages(cortavelRows, outroRows, pageOpts){
  const pages = [];
  // "uma aba só" (padrão): chapas, perfis/tubos e itens soltos saem juntos na mesma
  // planilha, na ordem da lista — é como a lista de material é lida na obra. A paginação
  // em abas "LLI (2)", "LLI (3)"… continua disponível para quem imprime folha a folha.
  if((pageOpts && pageOpts.mode) === "unica"){
    const todas = [...cortavelRows, ...outroRows];
    pages.push({rows: todas, tipo: "mista"});
    pages.forEach((pg,i)=>{ pg.name = i===0 ? "LLI" : `LLI (${i+1})`; });
    return pages;
  }
  if(cortavelRows.length) pages.push({rows: cortavelRows, tipo: "cortavel"});
  if(outroRows.length){
    paginateConsolidadoOutro(outroRows, pageOpts).forEach(rows=> pages.push({rows, tipo: "outro"}));
  }
  if(!pages.length) pages.push({rows: [], tipo: "cortavel"});
  pages.forEach((p,i)=>{ p.name = i===0 ? "LLI" : `LLI (${i+1})`; });
  return pages;
}

async function buildConsolidadoLLIXlsx(includeOutro=true, pageOpts={mode:"auto", size:14}){
  const zipData = await readZipEntries(base64ToArrayBuffer(TEMPLATE_CONSOLIDADA_B64));
  const templateXml = bytesToText(zipData["xl/worksheets/sheet2.xml"]);
  const writeSheet = makeConsolidadaSheetWriter(templateXml);

  const cortavelRows = buildConsolidadoCortavelRows();
  const outroRows = includeOutro ? buildConsolidadoOutroRows() : [];

  return assembleLLIWorkbook(zipData, buildConsolidadoPages(cortavelRows, outroRows, pageOpts), writeSheet);
}

function nestPlates(pieces, sheetW, sheetH, kerf){
  const items = [];
  pieces.forEach(p=>{ for(let i=0;i<p.qty;i++) items.push({w:p.w, h:p.h, label:p.label, circular:!!p.circular}); });
  items.sort((a,b)=> Math.max(b.w,b.h) - Math.max(a.w,a.h));

  const sheets = [];
  function newSheet(){ const sh={shelves:[], placements:[]}; sheets.push(sh); return sh; }
  let current = newSheet();

  for(const it of items){
    const orientations = it.w===it.h ? [[it.w,it.h]] : [[it.w,it.h],[it.h,it.w]];
    let placed = false;

    for(const shelf of current.shelves){
      for(const [w,h] of orientations){
        if(h <= shelf.height + 0.001 && shelf.usedWidth + w <= sheetW + 0.001){
          current.placements.push({x:shelf.usedWidth, y:shelf.y, w, h, label:it.label, circular:it.circular});
          shelf.usedWidth += w + kerf;
          placed = true; break;
        }
      }
      if(placed) break;
    }
    if(placed) continue;

    for(const [w,h] of orientations){
      const lastShelf = current.shelves[current.shelves.length-1];
      const nextY = lastShelf ? (lastShelf.y + lastShelf.height + kerf) : 0;
      if(nextY + h <= sheetH + 0.001 && w <= sheetW + 0.001){
        current.shelves.push({y:nextY, height:h, usedWidth:w+kerf});
        current.placements.push({x:0, y:nextY, w, h, label:it.label, circular:it.circular});
        placed = true; break;
      }
    }
    if(placed) continue;

    current = newSheet();
    let fitted = false;
    for(const [w,h] of orientations){
      if(w <= sheetW + 0.001 && h <= sheetH + 0.001){
        current.shelves.push({y:0, height:h, usedWidth:w+kerf});
        current.placements.push({x:0, y:0, w, h, label:it.label, circular:it.circular});
        fitted = true; break;
      }
    }
    if(!fitted){
      current.placements.push({x:0, y:0, w:Math.min(orientations[0][0],sheetW), h:Math.min(orientations[0][1],sheetH), label:it.label, circular:it.circular, overflow:true});
    }
  }

  const usedArea = sheets.reduce((s,sh)=> s + sh.placements.reduce((s2,p)=>s2+p.w*p.h,0), 0);
  const totalArea = sheets.length * sheetW * sheetH;
  return {sheets, count:sheets.length, utilization: totalArea>0 ? usedArea/totalArea : 0};
}

/* ---------------- corte 1D (barras/tubos) — first-fit decreasing ---------------- */
function cutStock1D(pieces, barLength, kerf){
  const items = [];
  pieces.forEach(p=>{ for(let i=0;i<p.qty;i++) items.push({len:p.len, label:p.label}); });
  items.sort((a,b)=> b.len - a.len);

  const bars = [];
  for(const it of items){
    if(it.len > barLength + 0.001){
      bars.push({cuts:[{len:it.len, label:it.label, overflow:true}], used:it.len});
      continue;
    }
    let target = null;
    for(const bar of bars){
      if(!bar.cuts.some(c=>c.overflow) && bar.used + it.len + kerf <= barLength + 0.001){ target = bar; break; }
    }
    if(!target){ target = {cuts:[], used:0}; bars.push(target); }
    target.cuts.push({len:it.len, label:it.label});
    target.used += it.len + kerf;
  }

  const totalUsed = bars.reduce((s,b)=> s + b.cuts.reduce((s2,c)=>s2+c.len,0), 0);
  const totalBarLen = bars.length * barLength;
  return {bars, count:bars.length, utilization: totalBarLen>0 ? totalUsed/totalBarLen : 0};
}

// variante de cutStock1D que aceita mais de um comprimento comercial ao mesmo tempo —
// permite, por exemplo, fechar a última barra num tamanho menor em vez de desperdiçar
// quase uma barra inteira de 12m para sobrar só uma peça pequena.
function cutStock1DMulti(pieces, barSizes, kerf){
  const sizesAsc = [...barSizes].sort((a,b)=>a.len-b.len);
  const maxLen = sizesAsc[sizesAsc.length-1].len;

  let pool = [];
  pieces.forEach(p=>{ for(let i=0;i<p.qty;i++) pool.push({len:p.len, label:p.label}); });
  pool.sort((a,b)=> b.len - a.len);

  const bars = [];

  // encaixe guloso (first-fit) de uma lista de peças, em ordem, dentro de um compartimento
  // de comprimento `size` — usado tanto para decidir quanto para de fato preencher uma barra
  function fillBin(size, items){
    let used = 0;
    const taken = [];
    for(const it of items){
      if(used + it.len + kerf <= size + 0.001){ taken.push(it); used += it.len + kerf; }
    }
    return {used, taken};
  }

  while(pool.length){
    const anchor = pool[0];
    if(anchor.len > maxLen + 0.001){
      const biggest = sizesAsc[sizesAsc.length-1];
      bars.push({cuts:[{len:anchor.len, label:anchor.label, overflow:true}], used:anchor.len, barLen:biggest.len, barLabel:biggest.label});
      pool = pool.slice(1);
      continue;
    }

    // primeiro tenta aproveitar espaço já sobrando numa barra aberta (best-fit)
    let existing = null, bestRemaining = Infinity;
    for(const bar of bars){
      if(bar.cuts.some(c=>c.overflow)) continue;
      const remaining = bar.barLen - bar.used;
      if(anchor.len + kerf <= remaining + 0.001 && remaining < bestRemaining){ existing = bar; bestRemaining = remaining; }
    }
    if(existing){
      existing.cuts.push({len:anchor.len, label:anchor.label});
      existing.used += anchor.len + kerf;
      pool = pool.slice(1);
      continue;
    }

    // nenhuma barra aberta serve — escolhe o tamanho comercial que dá o melhor
    // aproveitamento simulando o encaixe guloso do restante da fila em cada opção
    // disponível (evita abrir uma barra pequena "só porque cabe" quando uma maior
    // combinaria melhor com as próximas peças da fila)
    let bestSize = null, bestFill = null, bestUtil = -1;
    for(const size of sizesAsc){
      if(anchor.len > size.len + 0.001) continue;
      const fill = fillBin(size.len, pool);
      const util = fill.used / size.len;
      if(util > bestUtil){ bestUtil = util; bestSize = size; bestFill = fill; }
    }
    bars.push({cuts:bestFill.taken.map(it=>({len:it.len, label:it.label})), used:bestFill.used, barLen:bestSize.len, barLabel:bestSize.label});
    const takenSet = new Set(bestFill.taken);
    pool = pool.filter(it=> !takenSet.has(it));
  }

  const totalUsed = bars.reduce((s,b)=> s + b.cuts.reduce((s2,c)=>s2+c.len,0), 0);
  const totalBarLen = bars.reduce((s,b)=> s + b.barLen, 0);
  return {bars, count:bars.length, utilization: totalBarLen>0 ? totalUsed/totalBarLen : 0};
}

/* ---------------- desenho SVG ---------------- */
// desenha cada peça como retângulo ou círculo (inscrito no quadrado que a peça ocupa),
// conforme a própria peça — assim uma chapa retangular e uma circular da mesma espessura
// podem aparecer juntas na mesma folha, já que passaram a ser um grupo só.
function renderSheetSvg(sheet, sheetW, sheetH){
  const scale = 620 / Math.max(sheetW, sheetH);
  const W = sheetW*scale, H = sheetH*scale;
  let s = `<rect class="sheet-outline" x="0.5" y="0.5" width="${W-1}" height="${H-1}"/>`;
  sheet.placements.forEach(p=>{
    const x=p.x*scale, y=p.y*scale, w=p.w*scale, h=p.h*scale;
    if(p.circular){
      const r = Math.min(w,h)/2 - 1;
      s += `<circle class="piece-circle" cx="${(x+w/2).toFixed(1)}" cy="${(y+h/2).toFixed(1)}" r="${Math.max(r,0).toFixed(1)}"/>`;
      if(r>18){
        s += `<text class="piece-label" x="${(x+w/2).toFixed(1)}" y="${(y+h/2+3).toFixed(1)}" text-anchor="middle" font-size="10">${p.label}</text>`;
      }
    } else {
      s += `<rect class="piece-rect" x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${Math.max(w-1.5,0).toFixed(1)}" height="${Math.max(h-1.5,0).toFixed(1)}"/>`;
      if(w>34 && h>16){
        s += `<text class="piece-label" x="${(x+w/2).toFixed(1)}" y="${(y+h/2+3).toFixed(1)}" text-anchor="middle" font-size="10">${p.label}</text>`;
      }
    }
    if(p.overflow){
      s += `<text class="piece-label" x="${(x+w/2).toFixed(1)}" y="${(y+h/2+16).toFixed(1)}" text-anchor="middle" font-size="9" style="fill:var(--bad)">excede a chapa!</text>`;
    }
  });
  // o desenho é informativo: o leitor de tela recebe a lista de peças (medida × quantidade)
  const cont = new Map();
  sheet.placements.forEach(p => cont.set(p.label, (cont.get(p.label)||0) + 1));
  const desc = `Desenho de corte da chapa: ${[...cont].map(([l,q]) => `${q}× ${l}`).join(", ")}`
    + (sheet.placements.some(p => p.overflow) ? " — há peça que excede a chapa" : "");
  return `<svg viewBox="0 0 ${W.toFixed(1)} ${H.toFixed(1)}" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="${escapeHtml(desc)}">${s}</svg>`;
}

function renderBarSvg(bar, barLength){
  const H = 46;
  const scale = 900 / barLength;
  const W = barLength*scale;
  let s = `<rect class="bar-outline" x="0.5" y="0.5" width="${(W-1).toFixed(1)}" height="${H-1}"/>`;
  let x = 0;
  bar.cuts.forEach(c=>{
    const w = c.len*scale;
    s += `<rect class="cut-seg" x="${x.toFixed(1)}" y="0.5" width="${Math.max(w-1.5,0).toFixed(1)}" height="${H-1}"/>`;
    if(w>28){
      s += `<text class="cut-label" x="${(x+w/2).toFixed(1)}" y="${H/2+3}" text-anchor="middle">${fmt(c.len,0)}</text>`;
    }
    x += w;
  });
  const restW = W-x;
  if(restW>2 && !bar.cuts.some(c=>c.overflow)){
    s += `<rect x="${x.toFixed(1)}" y="0.5" width="${(restW-1).toFixed(1)}" height="${H-1}" fill="none" stroke="var(--border)" stroke-dasharray="3,3"/>`;
    if(restW>34) s += `<text class="waste-label" x="${(x+restW/2).toFixed(1)}" y="${H/2+3}" text-anchor="middle">sobra ${fmt(barLength-bar.used,0)}</text>`;
  }
  const desc = `Cortes da barra (mm): ${bar.cuts.map(c => fmt(c.len,0)).join(", ")}`
    + (restW>2 && !bar.cuts.some(c=>c.overflow) ? `; sobra ${fmt(barLength-bar.used,0)}` : "");
  return `<svg viewBox="0 0 ${W.toFixed(1)} ${H}" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="${escapeHtml(desc)}">${s}</svg>`;
}

/* ---------------- tamanhos comerciais ---------------- */
const CHAPAS_COMERCIAIS = [
  {w:1200, h:2400, label:"1,2 x 2,4 m"},
  {w:1500, h:3000, label:"1,5 x 3 m"},
  {w:2000, h:3000, label:"2 x 3 m"},
  {w:2000, h:6000, label:"2 x 6 m"},
  {w:2440, h:6000, label:"2,44 x 6 m"},
  {w:3000, h:6000, label:"3 x 6 m"},
];
const BARRAS_COMERCIAIS = [
  {len:6000, label:"6 m"},
  {len:12000, label:"12 m"},
];

/* ---------------- wiring da interface ---------------- */
const els = {
  pasteArea: document.getElementById("pasteArea"),
  processBtn: document.getElementById("processBtn"),
  clearBtn: document.getElementById("clearBtn"),
  xlsxInput: document.getElementById("xlsxInput"),
  xlsxAddInput: document.getElementById("xlsxAddInput"),
  pastaInput: document.getElementById("pastaInput"),
  importReport: document.getElementById("importReport"),
  swBtn: document.getElementById("swBtn"),
  swPanel: document.getElementById("swPanel"),
  colunasWrap: document.getElementById("colunasWrap"),
  colunasDetails: document.getElementById("colunasDetails"),
  colunasLista: document.getElementById("colunasLista"),
  colunasResumo: document.getElementById("colunasResumo"),
  colunasTodasBtn: document.getElementById("colunasTodasBtn"),
  colunasNenhumaBtn: document.getElementById("colunasNenhumaBtn"),
  colunasFixasAviso: document.getElementById("colunasFixasAviso"),
  addPasteBtn: document.getElementById("addPasteBtn"),
  sourcesWrap: document.getElementById("sourcesWrap"),
  sourcesList: document.getElementById("sourcesList"),
  parseStatus: document.getElementById("parseStatus"),
  groupedSection: document.getElementById("groupedSection"),
  groupedTable: document.getElementById("groupedTable"),
  groupedBody: document.getElementById("groupedBody"),
  groupedToggleBtn: document.getElementById("groupedToggleBtn"),
  addGroupedRowBtn: document.getElementById("addGroupedRowBtn"),
  extraPctInput: document.getElementById("extraPctInput"),
  extraScopeSel: document.getElementById("extraScopeSel"),
  extraApplyBtn: document.getElementById("extraApplyBtn"),
  extraClearBtn: document.getElementById("extraClearBtn"),
  extraSummary: document.getElementById("extraSummary"),
  extraStatus: document.getElementById("extraStatus"),
  reprocessBtn: document.getElementById("reprocessBtn"),
  exportXlsxBtn: document.getElementById("exportXlsxBtn"),
  exportStatus: document.getElementById("exportStatus"),
  contentSection: document.getElementById("contentSection"),
  exportSection: document.getElementById("exportSection"),
  exportContentSel: document.getElementById("exportContentSel"),
  exportFormatSel: document.getElementById("exportFormatSel"),
  consolidadaPageOpts: document.getElementById("consolidadaPageOpts"),
  pageModeSel: document.getElementById("pageModeSel"),
  ordemBtns: document.getElementById("ordemBtns"),
  ordemAviso: document.getElementById("ordemAviso"),
  abasOriginalSel: document.getElementById("abasOriginalSel"),
  abasOriginalWrap: document.getElementById("abasOriginalWrap"),
  pageSizeWrap: document.getElementById("pageSizeWrap"),
  pageSizeInput: document.getElementById("pageSizeInput"),
  previewBtn: document.getElementById("previewBtn"),
  previewPanel: document.getElementById("previewPanel"),
  previewBody: document.getElementById("previewBody"),
  previewCloseBtn: document.getElementById("previewCloseBtn"),
  exportFinalBtn: document.getElementById("exportFinalBtn"),
  exportFinalStatus: document.getElementById("exportFinalStatus"),
  chapasSection: document.getElementById("chapasSection"),
  chapaGroups: document.getElementById("chapaGroups"),
  chapasToggleAllBtn: document.getElementById("chapasToggleAllBtn"),
  barrasSection: document.getElementById("barrasSection"),
  barraGroups: document.getElementById("barraGroups"),
  barrasToggleAllBtn: document.getElementById("barrasToggleAllBtn"),
};

// minimiza/expande todos os cards de um contêiner de uma vez (usa o mesmo atributo
// data-*-toggle / data-*-body que cada card já tem individualmente)
function toggleAllGroupCards(container, toggleBtn, bodyAttr, toggleAttr, collapseLabel, expandLabel){
  const bodies = [...container.querySelectorAll(`[${bodyAttr}]`)];
  const shouldCollapse = bodies.some(b=>!b.hidden);
  bodies.forEach(b=> b.hidden = shouldCollapse);
  container.querySelectorAll(`[${toggleAttr}]`).forEach(btn=>{
    btn.textContent = shouldCollapse ? "▸ Expandir" : "▾ Minimizar";
  });
  toggleBtn.textContent = shouldCollapse ? expandLabel : collapseLabel;
}
els.chapasToggleAllBtn.addEventListener("click", ()=>{
  toggleAllGroupCards(els.chapaGroups, els.chapasToggleAllBtn, "data-chapa-body", "data-chapa-toggle",
    "▾ Minimizar todas as espessuras", "▸ Expandir todas as espessuras");
});
els.barrasToggleAllBtn.addEventListener("click", ()=>{
  toggleAllGroupCards(els.barraGroups, els.barrasToggleAllBtn, "data-barra-body", "data-barra-toggle",
    "▾ Minimizar todos os perfis", "▸ Expandir todos os perfis");
});

let lastGrouped = [];
let lastChapaResults = [];
let lastBarraResults = [];
let chapasHasData = false;
let barrasHasData = false;

els.clearBtn.addEventListener("click", ()=>{
  openOrigem.clear();
  lastGrouped = [];
  els.extraStatus.textContent = "";
  els.pasteArea.value = "";
  els.xlsxInput.value = "";
  els.xlsxAddInput.value = "";
  els.pastaInput.value = "";
  els.importReport.hidden = true;
  els.importReport.innerHTML = "";
  els.parseStatus.textContent = "";
  els.sourcesWrap.hidden = true;
  els.sourcesList.innerHTML = "";
  els.groupedSection.hidden = true;
  els.contentSection.hidden = true;
  els.chapasSection.hidden = true;
  els.barrasSection.hidden = true;
  els.exportSection.hidden = true;
  els.previewPanel.hidden = true;
});

// as seções 4/5 (otimização de corte de chapas e de perfis/tubos) só fazem sentido quando o
// usuário vai gerar o "Resumo de corte" (chapa/comprimento comercial escolhidos ali embaixo
// decidem quanto comprar) — nos outros conteúdos (lista consolidada em m²/m, compactada,
// itens soltos) elas ficam escondidas, mesmo que existam grupos cortáveis na lista.
function applySectionVisibility(){
  const relevantForCorte = els.exportContentSel.value === "corte";
  els.chapasSection.hidden = !chapasHasData || !relevantForCorte;
  els.barrasSection.hidden = !barrasHasData || !relevantForCorte;
}
els.exportContentSel.addEventListener("change", ()=>{
  applySectionVisibility();
  updateFormatOptsVisibility();
  els.previewPanel.hidden = true;
});

// os controles de paginação (itens por página nos soltos) só fazem sentido pra lista
// consolidada no formato "Lista consolidada" — nos outros conteúdos/formatos não há paginação em abas.
function updateFormatOptsVisibility(){
  const showPageOpts = els.exportContentSel.value === "consolidado" && els.exportFormatSel.value === "consolidada";
  els.consolidadaPageOpts.hidden = !showPageOpts;
  if(els.abasOriginalWrap) els.abasOriginalWrap.hidden = els.exportFormatSel.value !== "original";
  if(els.abasOriginalSel && !els.abasOriginalWrap.hidden && !els.abasOriginalSel.dataset.pronto){
    els.abasOriginalSel.dataset.pronto = "1";
  }
  els.pageSizeWrap.hidden = els.pageModeSel.value !== "fixed";
  renderColunasExport();
}
function currentPageOpts(){
  return {mode: els.pageModeSel.value, size: parseInt(els.pageSizeInput.value,10) || 14};
}
els.exportFormatSel.addEventListener("change", ()=>{ updateFormatOptsVisibility(); els.previewPanel.hidden = true; });
els.pageModeSel.addEventListener("change", ()=>{ updateFormatOptsVisibility(); els.previewPanel.hidden = true; });

// ordem da lista: botões na seção 2. Clicar no que já está ligado inverte o sentido.
function pintarBotoesDeOrdem(){
  if(!els.ordemBtns) return;
  for(const b of els.ordemBtns.querySelectorAll("[data-ordem]")){
    const ligado = b.dataset.ordem === ordemDaLista.campo;
    b.classList.toggle("is-on", ligado);
    b.setAttribute("aria-pressed", ligado ? "true" : "false");
    const seta = b.querySelector(".ordem-btn__seta");
    if(seta) seta.textContent = ligado && b.dataset.ordem !== "documento"
      ? (ordemDaLista.sentido === 1 ? " ↑" : " ↓") : "";
  }
  if(els.ordemAviso){
    const rotulo = (CAMPOS_DE_ORDEM.find(c=>c.campo===ordemDaLista.campo)||{}).rotulo;
    els.ordemAviso.textContent = ordemDaLista.campo === "documento"
      ? "Na ordem em que as linhas vieram no documento. Vale para a tela e para o arquivo exportado."
      : `Ordenada por ${rotulo}, ${ordemDaLista.sentido===1 ? "crescente" : "decrescente"}. ` +
        "Vale para a tela e para o arquivo exportado.";
  }
}
if(els.ordemBtns){
  els.ordemBtns.addEventListener("click", ev=>{
    const b = ev.target.closest("[data-ordem]");
    if(!b) return;
    const campo = b.dataset.ordem;
    // mesmo campo de novo: inverte. Campo novo: começa crescente.
    const sentido = (campo === ordemDaLista.campo && campo !== "documento") ? -ordemDaLista.sentido : 1;
    setOrdemDaLista(campo, sentido);
    pintarBotoesDeOrdem();
    lastGrouped = ordenarLista(lastGrouped);
    renderGroupedTable(lastGrouped);
    renderCutSections();
    els.previewPanel.hidden = true;
  });
  pintarBotoesDeOrdem();
}
els.pageSizeInput.addEventListener("input", ()=>{ els.previewPanel.hidden = true; });
updateFormatOptsVisibility();

// as seções 4/5 (otimização de corte) trabalham com os grupos JÁ com o extra (% a mais)
// embutido — é a quantidade que vai ser comprada de verdade, então é ela que decide quantas
// chapas/barras comerciais são necessárias.
function renderCutSections(){
  const comExtra = groupsWithExtra(lastGrouped);
  renderChapasSection(comExtra);
  renderBarrasSection(comExtra);
  applySectionVisibility();
}

// `append` = somar esta lista à que já está carregada, em vez de substituir. Somar parte das
// LINHAS DE ORIGEM do que já existe (expandToSourceRows), então nada se perde no caminho: as
// correções feitas à mão na seção 2 e os extras (%) continuam valendo, e itens iguais vindos de
// arquivos diferentes se juntam num grupo só — que é o ponto de carregar mais de uma lista.
function runPipeline(rows, problems, sourceLabel, append){
  if(rows.length===0){
    els.parseStatus.textContent = `Nenhuma linha válida encontrada em ${sourceLabel}. A lista precisa ter, no mínimo, as colunas de quantidade e de descrição/especificação — os nomes das colunas são reconhecidos sozinhos, em qualquer ordem.`;
    els.parseStatus.className = "status-msg err";
    return;
  }
  const anteriores = append ? expandToSourceRows(lastGrouped) : [];
  // linhas de conjunto ficam de fora da consolidação (a massa delas é a soma das peças
  // filhas — somar as duas contaria o mesmo peso duas vezes), mas seguem guardadas para a
  // exportação no padrão do documento
  const conjuntos = rows.filter(r => r.secao);
  // lista nova (sem somar): o registro de colunas recomeça com o que esta leitura trouxe
  
  const pecas = rows.filter(r => !r.secao);
  linhasDeConjunto = append ? [...linhasDeConjunto, ...conjuntos] : conjuntos;
  if(!append) cabecalhoOriginal = cabecalhoOriginal || null;
  const todas = [...anteriores, ...pecas];
  const grouped = ordenarLista(groupRows(todas));
  openOrigem.clear();
  lastGrouped = grouped;
  // lista nova = extras zerados; a mensagem do extra da lista anterior não vale mais. Somando
  // uma lista às que já estavam carregadas, os extras vêm junto nas linhas de origem e ficam.
  if(!append) els.extraStatus.textContent = "";

  els.parseStatus.textContent = append
    ? `${sourceLabel}: +${rows.length} linha(s) — ${todas.length} no total → ${grouped.length} item(ns) agrupado(s).`
    : `${sourceLabel}: ${rows.length} linha(s) lida(s) → ${grouped.length} item(ns) agrupado(s).`;
  els.parseStatus.textContent += (problems.length ? `  ${problems.length} aviso(s) de leitura.` : "");
  els.parseStatus.textContent += (conjuntos.length ? `  ${conjuntos.length} linha(s) de conjunto (subconjunto sem peça própria) ficaram fora da soma.` : "");
  els.parseStatus.className = "status-msg ok";

  renderGroupedTable(lastGrouped);
  renderCutSections();
  renderSources();
  els.contentSection.hidden = false;
  els.exportSection.hidden = false;
  renderColunasExport();
  els.previewPanel.hidden = true;
}

/* ---------------- listas de material carregadas (uma ou várias) ---------------- */
// Não existe uma lista de "arquivos importados" guardada à parte: as fontes são deduzidas das
// próprias linhas de origem, então elas nunca ficam fora de sincronia com o que está na tabela
// (remover itens à mão, reagrupar ou limpar já atualiza a lista sozinho).
const FONTE_MANUAL = "Adicionado à mão";
// lê as linhas de origem direto (sem passar por expandToSourceRows, que rateia totais e por
// isso não pode ser chamada durante um render), em ordem alfabética pra a lista não dançar.
function currentSources(){
  const map = new Map();
  for(const g of lastGrouped){
    const members = (g.origem && g.origem.length) ? g.origem : [{fonte:undefined}];
    for(const m of members){
      const f = m.fonte || FONTE_MANUAL;
      map.set(f, (map.get(f)||0) + 1);
    }
  }
  return [...map.entries()]
    .map(([label, n])=>({label, n}))
    .sort((a,b)=> a.label.localeCompare(b.label, "pt-BR", {sensitivity:"base"}));
}
// duas listas não podem dividir o mesmo nome (senão não dá pra remover uma sem a outra) — o
// mesmo arquivo carregado duas vezes vira "lista.xlsx (2)". `extra` são nomes já reservados
// nesta mesma leva de arquivos, que ainda não estão carregados.
function uniqueSourceLabel(base, extra, ignorarCarregadas){
  // substituindo tudo, as listas já carregadas vão embora: o nome delas fica livre
  const usados = new Set(ignorarCarregadas ? [] : currentSources().map(s=>s.label));
  if(extra) for(const e of extra) usados.add(e);
  if(!usados.has(base)) return base;
  let i = 2;
  while(usados.has(`${base} (${i})`)) i++;
  return `${base} (${i})`;
}
function renderSources(){
  const fontes = currentSources();
  els.sourcesWrap.hidden = !fontes.length;
  els.sourcesList.innerHTML = fontes.map(s=>`
    <span class="source-chip" data-source="${escapeHtml(s.label)}">
      <b>${escapeHtml(s.label)}</b><span class="source-n">${s.n} linha(s)</span>
      <button class="btn-icon" type="button" data-source-del aria-label="Remover a lista ${escapeHtml(s.label)}" title="Remover esta lista da consolidação"><span aria-hidden="true">🗑</span></button>
    </span>`).join("");
}
// tira da consolidação todas as linhas que vieram de uma lista, sem tocar nas outras
els.sourcesList.addEventListener("click", (ev)=>{
  const btn = ev.target.closest("button[data-source-del]");
  if(!btn) return;
  const label = btn.closest("[data-source]").dataset.source;
  const restantes = expandToSourceRows(lastGrouped).filter(r=> (r.fonte || FONTE_MANUAL) !== label);
  openOrigem.clear();
  if(!restantes.length){
    lastGrouped = [];
    renderSources();
    els.groupedSection.hidden = true;
    els.contentSection.hidden = true;
    els.chapasSection.hidden = true;
    els.barrasSection.hidden = true;
    els.exportSection.hidden = true;
    els.previewPanel.hidden = true;
    els.parseStatus.textContent = `"${label}" removida — não sobrou nenhuma lista carregada.`;
    els.parseStatus.className = "status-msg";
    return;
  }
  lastGrouped = ordenarLista(groupRows(restantes));
  renderGroupedTable(lastGrouped);
  renderCutSections();
  renderSources();
  els.previewPanel.hidden = true;
  els.parseStatus.textContent = `"${label}" removida — ${restantes.length} linha(s) restante(s) → ${lastGrouped.length} item(ns) agrupado(s).`;
  els.parseStatus.className = "status-msg ok";
});

// reconstrói tudo (reclassificação chapa/perfil/outro, reagrupamento, seções 4/5, export) a
// partir do estado atual da tabela da seção 2 — chamado depois que o usuário edita, adiciona
// ou remove uma linha ali. Reagrupar de novo é o que deixa dois grupos com a mesma
// especificação/descrição se juntarem quando a correção fizer o material (ou outro campo)
// bater entre eles.
function reprocessGrouped(){
  // reagrupa a partir das LINHAS DE ORIGEM (as da janela "itens de origem"), não dos totais
  // já somados — assim uma linha de origem corrigida individualmente migra sozinha para o
  // grupo certo, em vez de arrastar o grupo inteiro junto.
  const cleaned = expandToSourceRows(lastGrouped)
    .filter(r=> r.especificacao || r.descricao);

  if(!cleaned.length){
    els.parseStatus.textContent = "Nenhum item com Especificação ou Descrição preenchida — nada para reagrupar.";
    els.parseStatus.className = "status-msg err";
    return;
  }

  const before = lastGrouped.length;
  openOrigem.clear();
  lastGrouped = ordenarLista(groupRows(cleaned));

  els.parseStatus.textContent = `Reagrupado: ${cleaned.length} linha(s) de origem → ${lastGrouped.length} grupo(s)` + (before!==lastGrouped.length ? ` (era ${before}).` : ".");
  els.parseStatus.className = "status-msg ok";

  renderGroupedTable(lastGrouped);
  renderCutSections();
  renderSources();
  els.contentSection.hidden = false;
  els.exportSection.hidden = false;
  renderColunasExport();
  els.previewPanel.hidden = true;
}
els.reprocessBtn.addEventListener("click", reprocessGrouped);

// item escrito numa linha só: separado em colunas e somado à lista (se já existir um item
// igual, ele soma nele)
function adicionarItemEscrito(){
  const input = document.getElementById("quickItemInput");
  const status = document.getElementById("quickItemStatus");
  const texto = input ? input.value.trim() : "";
  if(!texto) return false;
  const lido = lerTextoLivre(texto, FONTE_MANUAL);
  if(!lido.rows.length){ status.textContent = "Não achei nada para adicionar nesse texto."; return true; }
  lido.rows.forEach(r => { r.linha = undefined; });
  runPipeline(lido.rows, lido.problems, "item escrito", true);
  status.innerHTML = "✓ Adicionado:" + lido.lidos.map(it => `<div class="wprev__item">${chipsDoItem(it)}</div>`).join("")
    + (lido.problems.length ? `<br><span class="pill-tag warn">${escapeHtml(lido.problems.join(" "))}</span>` : "");
  input.value = "";
  if(input._atualizarPrevia) input._atualizarPrevia();
  input.focus();
  return true;
}
const quickItemInput = document.getElementById("quickItemInput");
if(quickItemInput) quickItemInput.addEventListener("keydown", ev => {
  if(ev.key === "Enter"){ ev.preventDefault(); adicionarItemEscrito(); }
});
// exemplo com as palavras-chave + prévia do que está sendo escrito, nos dois campos
ligarAjudaDeEscrita(quickItemInput, document.getElementById("quickItemHelp"), document.getElementById("quickItemPreview"), "quick");
ligarAjudaDeEscrita(els.pasteArea, document.getElementById("pasteHelp"), document.getElementById("pastePreview"), "paste");
els.addGroupedRowBtn.addEventListener("click", ()=>{
  if(adicionarItemEscrito()) return;
  lastGrouped.push({especificacao:"", descricao:"", material:"", qtd:0, massa:0, extraPct:0, origem:[]});
  renderGroupedTable(lastGrouped);
  els.groupedSection.hidden = false;
  els.groupedBody.hidden = false;
  // foca a primeira célula da linha recém-criada
  const inputs = els.groupedTable.querySelectorAll(`tr[data-idx="${lastGrouped.length-1}"] input`);
  if(inputs[0]) inputs[0].focus();
});

/* ---------------- extra (% a mais): controle global da seção 2 ---------------- */
// numa lista longa ninguém vai digitar o mesmo percentual linha a linha — aqui ele é aplicado
// de uma vez só ao grupo escolhido (todos / só os soltos / só os cortáveis). A coluna
// "Extra %" da tabela continua valendo para ajustar um item específico depois.
function groupsInExtraScope(scope){
  if(scope==="outro") return lastGrouped.filter(isLooseOrUnclassified);
  if(scope==="cortavel") return lastGrouped.filter(g=>!isLooseOrUnclassified(g));
  return lastGrouped;
}
function applyExtraToScope(pct){
  if(!lastGrouped.length) return;
  const scope = els.extraScopeSel.value;
  const alvos = groupsInExtraScope(scope);
  alvos.forEach(g=>{ g.extraPct = pct; });
  renderGroupedTable(lastGrouped);
  renderCutSections();
  els.previewPanel.hidden = true;
  const nome = scope==="outro" ? "item(ns) solto(s)"
    : scope==="cortavel" ? "item(ns) cortável(is)"
    : "item(ns) agrupado(s)";
  els.extraStatus.textContent = pct
    ? `Extra de ${fmtPct(pct)}% aplicado em ${alvos.length} ${nome}.`
    : `Extra zerado em ${alvos.length} ${nome}.`;
  els.extraStatus.className = "status-msg ok";
}
els.extraApplyBtn.addEventListener("click", ()=>{
  const pct = toNumBR(els.extraPctInput.value);
  applyExtraToScope(isNaN(pct) ? 0 : pct);
});
els.extraClearBtn.addEventListener("click", ()=> applyExtraToScope(0));

// resumo no topo da seção 2: quantos itens estão com extra e quanto isso muda no total
function updateExtraSummary(){
  if(!els.extraSummary) return;
  const comExtra = lastGrouped.filter(g=>extraPctOf(g)!==0);
  if(!comExtra.length){
    els.extraSummary.textContent = "Nenhum extra aplicado — as quantidades exportadas são as consolidadas.";
    els.extraSummary.className = "extra-summary";
    return;
  }
  const base = comExtra.reduce((s,g)=> s + (Number(g.qtd)||0), 0);
  const fim = comExtra.reduce((s,g)=> s + qtdComExtra(g.qtd, extraPctOf(g)), 0);
  const d = fim - base;
  els.extraSummary.textContent = `Extra em ${comExtra.length} de ${lastGrouped.length} item(ns): ${fmtQtd(base)} → ${fmtQtd(fim)} un (${d>=0?"+":"−"}${fmtQtd(Math.abs(d))}).`;
  els.extraSummary.className = "extra-summary on";
}

// as duas entradas (colar e importar .xlsx) funcionam nos dois modos: SUBSTITUIR o que está
// carregado, ou SOMAR à consolidação atual — é assim que mais de uma lista de material entra
// no mesmo cálculo.
function processarColagem(append){
  const text = els.pasteArea.value;
  if(!text.trim()){
    els.parseStatus.textContent = "Cole os dados da planilha antes de processar.";
    els.parseStatus.className = "status-msg err";
    return;
  }
  const escrito = !text.includes("\t");
  const base = escrito ? "Itens escritos" : "Texto colado";
  const fonte = append ? uniqueSourceLabel(base) : base;
  const lido = parseRows(text, fonte);
  runPipeline(lido.rows, lido.problems, append ? `"${fonte}"` : base.toLowerCase(), append);
  // itens escritos à mão: mostra como cada um foi separado, para conferir na hora
  if(lido.textoLivre && lido.rows.length){
    els.parseStatus.innerHTML = escapeHtml(els.parseStatus.textContent) + "<br>"
      + lido.lidos.map(it => `<div class="wprev__item">${chipsDoItem(it)}</div>`).join("");
    const previa = document.getElementById("pastePreview");
    if(previa) previa.innerHTML = "";
  }
}
els.processBtn.addEventListener("click", ()=> processarColagem(false));
els.addPasteBtn.addEventListener("click", ()=> processarColagem(true));

// lê os arquivos escolhidos (o seletor aceita vários de uma vez) e junta tudo numa leitura só —
// um arquivo ilegível não derruba os outros, só entra na lista de problemas.
const EXT_LIDAS = /\.(xlsx|pdf)$/i;
const ehPdf = f => /\.pdf$/i.test(f.name);
// nome que aparece para o arquivo: dentro de pasta, com o caminho a partir dela
const nomeDoArquivo = f => f.caminho || f.webkitRelativePath || f.name;

// relatório da leitura, arquivo por arquivo — sobretudo para PDF, em que a pessoa precisa
// saber em quais folhas a lista foi achada e quais arquivos não tinham lista nenhuma
function mostrarRelatorio(linhas){
  if(!linhas.length){ els.importReport.hidden = true; els.importReport.innerHTML = ""; return; }
  const ok = linhas.filter(l => l.ok).length;
  els.importReport.hidden = false;
  els.importReport.innerHTML = `<details${linhas.length <= 6 || ok < linhas.length ? " open" : ""}>
      <summary>Leitura dos arquivos — ${ok} de ${linhas.length} com lista de material</summary>
      <ul>${linhas.map(l => `<li class="${l.ok ? "ok" : "err"}"><b>${escapeHtml(l.nome)}</b> — ${escapeHtml(l.txt)}</li>`).join("")}</ul>
    </details>`;
}
function resumoDoPdf(pdf, nLinhas){
  const folhas = [...new Set(pdf.tabelas.map(t => t.pagina))];
  const tabs = pdf.tabelas.length;
  return `${tabs} tabela(s) de lista de material na(s) folha(s) ${folhas.join(", ")} de ${pdf.paginas} → ${nLinhas} linha(s)`;
}

async function importarArquivos(input, append){
  const files = [...input.files];
  try{ input.value = ""; }catch(e){}   // permite reescolher o mesmo arquivo depois
  if(!files.length) return;
  const status = t => { els.parseStatus.textContent = t; els.parseStatus.className = "status-msg"; };
  status(files.length===1 ? `Lendo ${nomeDoArquivo(files[0])}…` : `Lendo ${files.length} arquivos…`);

  const rows = [], problems = [], lidos = [], repetidos = [], relatorio = [];
  // substituindo tudo, os nomes já carregados não contam (vão embora); somando, contam. Os
  // arquivos desta mesma leva também precisam ser únicos entre si.
  const usados = new Set(append ? currentSources().map(s=>s.label) : []);
  for(let i = 0; i < files.length; i++){
    const file = files[i];
    const nome = nomeDoArquivo(file);
    const conta = files.length > 1 ? ` (${i+1} de ${files.length})` : "";
    try{
      const buf = await file.arrayBuffer();
      // o nome do arquivo é a "fonte" das linhas dele; nome repetido vira "(2)" pra as duas
      // listas continuarem removíveis uma sem a outra
      const fonte = uniqueSourceLabel(file.name, usados, !append);
      if(fonte !== file.name) repetidos.push(file.name);
      usados.add(fonte);
      let r;
      if(ehPdf(file)){
        status(`Lendo ${nome}${conta}…`);
        r = await parsePdfFile(buf, fonte, (pag, total) => status(`Lendo ${nome}${conta} — folha ${pag} de ${total}…`));
        relatorio.push({nome, ok: true, txt: resumoDoPdf(r.pdf, r.rows.length)});
      } else {
        r = await parseXlsxFile(buf, fonte);
        relatorio.push({nome, ok: r.rows.length > 0, txt: `${r.rows.length} linha(s)`});
      }
      rows.push(...r.rows);
      problems.push(...r.problems);
      lidos.push(file.name);
    }catch(err){
      const msg = err && err.message ? err.message : String(err);
      problems.push(`${nome}: ${msg}`);
      relatorio.push({nome, ok: false, txt: msg});
    }
  }
  mostrarRelatorio(relatorio);

  if(!rows.length){
    els.parseStatus.textContent = "Não consegui ler nenhuma linha: " + problems.join(" | ");
    els.parseStatus.className = "status-msg err";
    return;
  }
  const label = lidos.length===1 ? `arquivo "${lidos[0]}"` : `${lidos.length} arquivos`;
  runPipeline(rows, problems, label, append);
  if(repetidos.length){
    els.parseStatus.textContent += `  Atenção: ${[...new Set(repetidos)].join(", ")} apareceu(ram) mais de uma vez — as linhas foram somadas de novo, e a lista repetida entrou como "(2)" em "Listas carregadas" (dá pra remover ali).`;
  }
}
/* ---------------- arrastar e soltar arquivos na página ---------------- */
// Cada arquivo solto é SOMADO ao que já está carregado (a não ser que nada tenha sido lido
// ainda): solta um, vê o que veio nele, solta o próximo, e assim por diante. Vale soltar
// vários de uma vez, e também uma pasta inteira (os .pdf e .xlsx de dentro dela entram).
async function importarSoltos(fileList){
  const arquivos = [...fileList].filter(f => EXT_LIDAS.test(f.name))
    .sort((a, b) => nomeDoArquivo(a).localeCompare(nomeDoArquivo(b), "pt-BR", {numeric:true}));
  const ignorados = [...fileList].filter(f => !EXT_LIDAS.test(f.name));
  if(!arquivos.length){
    els.parseStatus.textContent = ignorados.length
      ? `Só leio .xlsx e .pdf — ${ignorados.length} arquivo(s) não entrou(aram)${ignorados.length <= 5 ? ": " + ignorados.map(f=>f.name).join(", ") : ""}.`
      : "Nenhum arquivo .xlsx ou .pdf encontrado.";
    els.parseStatus.className = "status-msg err";
    return;
  }
  const somar = lastGrouped.length > 0;            // já tem lista aberta: soma nela
  await importarArquivos({files: arquivos, value: ""}, somar);
  if(ignorados.length){
    els.parseStatus.textContent += `  (${ignorados.length} arquivo(s) de outro tipo ignorado(s) — só .xlsx e .pdf.)`;
  }
}

// pasta solta na página: percorre as subpastas e devolve todos os arquivos de dentro
async function arquivosDoArraste(dt){
  const entradas = [...(dt.items || [])].map(it => it.webkitGetAsEntry && it.webkitGetAsEntry()).filter(Boolean);
  if(!entradas.length || !entradas.some(e => e.isDirectory)) return [...dt.files];
  const out = [];
  const lerPasta = leitor => new Promise((ok, falha) => leitor.readEntries(ok, falha));
  async function visitar(e, caminho){
    if(e.isFile){
      const f = await new Promise((ok, falha) => e.file(ok, falha));
      try{ f.caminho = caminho + f.name; }catch(err){}
      out.push(f);
    } else if(e.isDirectory){
      const leitor = e.createReader();
      // readEntries devolve em lotes: chama até vir vazio
      for(let lote = await lerPasta(leitor); lote.length; lote = await lerPasta(leitor)){
        for(const filho of lote) await visitar(filho, caminho + e.name + "/");
      }
    }
  }
  for(const e of entradas) await visitar(e, "");
  return out;
}

// botão "Importar pasta": todos os .pdf e .xlsx da pasta (e subpastas), substituindo o que
// está carregado
async function importarPasta(input){
  const todos = [...input.files];
  try{ input.value = ""; }catch(e){}
  if(!todos.length) return;
  const arquivos = todos.filter(f => EXT_LIDAS.test(f.name) && !/^~\$/.test(f.name))   // ~$ = arquivo temporário do Excel aberto
    .sort((a, b) => nomeDoArquivo(a).localeCompare(nomeDoArquivo(b), "pt-BR", {numeric:true}));
  if(!arquivos.length){
    els.parseStatus.textContent = `Nenhum .pdf ou .xlsx na pasta escolhida (${todos.length} arquivo(s) de outro tipo).`;
    els.parseStatus.className = "status-msg err";
    return;
  }
  await importarArquivos({files: arquivos, value: ""}, false);
  const outros = todos.length - arquivos.length;
  if(outros) els.parseStatus.textContent += `  (${outros} arquivo(s) de outro tipo na pasta ignorado(s).)`;
}
els.pastaInput.addEventListener("change", ()=> importarPasta(els.pastaInput));

/* ---------------- colunas do Excel (seção 6) ---------------- */
// Nos formatos de planilha própria ("Excel simples" e "Mesmo padrão do documento lido") a pessoa
// escolhe quais colunas saem. Lista lida do SOLIDWORKS traz TODAS as propriedades do datacard
// (Title, TitlePT, Spec, SpecPT, ANGLE1, UNIT_OF_MEASURE…) e quase nunca se quer todas no arquivo.
// A escolha é guardada pelo nome da coluna, então vale para as próximas listas também.
const COLUNAS_OCULTAS_KEY = "listaCorteColunasOcultas";
let colunasOcultas = new Set();
try{ colunasOcultas = new Set(JSON.parse(localStorage.getItem(COLUNAS_OCULTAS_KEY) || "[]")); }catch(e){}
function salvarColunasOcultas(){ try{ localStorage.setItem(COLUNAS_OCULTAS_KEY, JSON.stringify([...colunasOcultas])); }catch(e){} }
function chaveColuna(titulo){ return normCabec(titulo) || String(titulo==null?"":titulo).trim().toLowerCase(); }
function formatoComColunasLivres(format){ return format === "simples" || format === "original"; }
// tira da aba as colunas desmarcadas; se TODAS estiverem desmarcadas, devolve a aba inteira
// (planilha sem coluna nenhuma não serve para nada)
function filtrarColunasDaAba(aba){
  const manter = aba.headers.map((h, i) => colunasOcultas.has(chaveColuna(h)) ? -1 : i).filter(i => i >= 0);
  if(!manter.length || manter.length === aba.headers.length) return aba;
  return Object.assign({}, aba, {
    headers: manter.map(i => aba.headers[i]),
    rows: aba.rows.map(r => manter.map(i => r[i]))
  });
}
// todas as colunas que o arquivo teria (união das abas), na ordem em que aparecem
function colunasDoPlanoAtual(){
  let abas = [];
  try{ abas = planoBruto(els.exportContentSel.value, els.exportFormatSel.value); }catch(e){ return []; }
  const vistas = new Map();
  for(const a of abas) for(const h of a.headers || []){
    const k = chaveColuna(h);
    if(k && !vistas.has(k)) vistas.set(k, String(h));
  }
  return [...vistas].map(([chave, titulo]) => ({chave, titulo}));
}
function renderColunasExport(){
  if(!els.colunasWrap) return;
  const livres = formatoComColunasLivres(els.exportFormatSel.value);
  const temDados = lastGrouped && lastGrouped.length > 0;
  els.colunasFixasAviso.hidden = livres || !temDados;
  if(!livres || !temDados){ els.colunasWrap.hidden = true; return; }
  const cols = colunasDoPlanoAtual();
  els.colunasWrap.hidden = !cols.length;
  const marcadas = cols.filter(c => !colunasOcultas.has(c.chave)).length;
  els.colunasResumo.textContent = marcadas === cols.length
    ? `— todas as ${cols.length} saem no arquivo`
    : `— ${marcadas} de ${cols.length} saem no arquivo`;
  const html = cols.map(c => {
    const on = !colunasOcultas.has(c.chave);
    return `<label class="${on ? "" : "desligada"}"><input type="checkbox" data-coluna="${escapeHtml(c.chave)}"${on ? " checked" : ""}> ${escapeHtml(c.titulo)}</label>`;
  }).join("");
  els.colunasLista.innerHTML = html;
  // a mesma escolha aparece no painel do SOLIDWORKS, logo depois da leitura
  const noPainel = document.getElementById("swColunas");
  if(noPainel){
    noPainel.innerHTML = html;
    const r = document.getElementById("swColunasResumo");
    if(r) r.textContent = els.colunasResumo.textContent;
  }
}
function colunasMudaram(){
  salvarColunasOcultas();
  renderColunasExport();
  // prévia aberta: redesenha com as colunas novas
  if(!els.previewPanel.hidden) els.previewBtn.click();
}
document.addEventListener("change", ev => {
  if(!ev.target.closest || !ev.target.closest("#colunasLista, #swColunas")) return;
  const cb = ev.target.closest("input[data-coluna]");
  if(!cb) return;
  if(cb.checked) colunasOcultas.delete(cb.dataset.coluna); else colunasOcultas.add(cb.dataset.coluna);
  colunasMudaram();
});
els.colunasTodasBtn.addEventListener("click", () => {
  for(const c of colunasDoPlanoAtual()) colunasOcultas.delete(c.chave);
  colunasMudaram();
});
els.colunasNenhumaBtn.addEventListener("click", () => {
  for(const c of colunasDoPlanoAtual()) colunasOcultas.add(c.chave);
  colunasMudaram();
});
if(els.abasOriginalSel) els.abasOriginalSel.addEventListener("change", renderColunasExport);

/* ---------------- leitura direta do SOLIDWORKS (auxiliar local) ---------------- */
// O navegador não abre .SLDASM/.SLDPRT. Quem lê é o auxiliar (sw/lista_corte_sw.py, distribuído
// como lista-corte-sw.exe nas Releases do GitHub), que roda no PC com o SOLIDWORKS e atende em
// 127.0.0.1. Ele abre um SOLIDWORKS só dele (o do usuário não é tocado), percorre a montagem e
// devolve uma tabela (cabeçalho + linhas) que entra pelo mesmo lerTabela das planilhas.
// Versões: a página sempre é a mais nova (GitHub Pages); o auxiliar se atualiza sozinho pelas
// Releases. Se a página precisar de um auxiliar mais novo (SW_PROTOCOLO_MIN), ela pede a
// atualização com um botão.
const SW_URL = "http://127.0.0.1:47321";
const SW_PROTOCOLO_MIN = 1;
const SW_DOWNLOAD = "https://github.com/matheusmerlim1/lista-corte-web/releases/latest/download/lista-corte-sw.exe";
// o datacard tem a mesma coisa em inglês e em português: o português é o que a ferramenta
// entende ("Perfil Estrutural" é perfil; "Structural Profile" não). Célula vazia: a próxima.
const SW_OPCOES = {
  preferir: {titulo:["TitlePT","Título","Titulo"], especificacao:["SpecPT"], material:["MaterialPT"]},
  // "Description" do datacard repete o resto em inglês ("Hexagon nut, ISO 4032, Carbon steel…"):
  // o detalhe da peça é o SpecPT/Spec ("ISO 4032 - M6 - 8"); Description fica só como coluna
  // "Dimensões"/"Size" vêm vazias em parte das peças (chapas): não podem mandar no detalhe,
  // entram só como alternativa do SpecPT/Spec
  semPapel: ["descricao", "dimensoes"],
  alternativas: {
    // sem datacard nenhum: o item da cut list é o tipo e o nome da peça o detalhe (o contrário
    // inventaria medida: "Item da lista de corte1" virava barra de 1 mm numa peça com "barra" no nome)
    titulo: ["Title","Denominação","Denominacao","Description","Descrição","Cut list","Part Number"],
    especificacao: ["Spec","Specification","Especificação","Dimensões","Dimensoes","Dimensions","Size","Part Number"],
    material: ["Material","MATERIAL"]
  }
};
async function swFetch(caminho, corpo, tempoMs=5000){
  const ctl = new AbortController();
  const t = setTimeout(() => ctl.abort(), tempoMs);
  try{
    const r = await fetch(SW_URL + caminho, corpo === undefined
      ? {signal: ctl.signal}
      : {method:"POST", headers:{"Content-Type":"application/json"}, body:JSON.stringify(corpo), signal: ctl.signal});
    const d = await r.json();
    if(!r.ok) throw new Error(d && d.erro ? d.erro : `HTTP ${r.status}`);
    return d;
  } finally { clearTimeout(t); }
}
function swPainel(html, erro){
  els.swPanel.hidden = false;
  els.swPanel.classList.toggle("err", !!erro);
  els.swPanel.innerHTML = html;
}
const swEspera = ms => new Promise(r => setTimeout(r, ms));
function swHtmlSemAuxiliar(){
  return `<p><b>Para ler do SOLIDWORKS, baixe o programa auxiliar (só na primeira vez).</b></p>
    <p>Este site roda no navegador, e o navegador não tem acesso aos arquivos do SOLIDWORKS (.SLDASM / .SLDPRT) — só o próprio SOLIDWORKS consegue abrir uma montagem. O <b>lista-corte-sw.exe</b> é um programa pequeno que fica no seu PC (precisa do SOLIDWORKS instalado): ele abre a montagem, percorre todas as peças e manda a lista de material para esta página.</p>
    <div class="sw-acoes sw-baixar">
      <a class="btn-primary" href="${SW_DOWNLOAD}" data-sw="baixar"><span aria-hidden="true">⬇</span> Baixar o programa auxiliar (lista-corte-sw.exe)</a>
      <button class="btn-secondary" type="button" data-sw="tentar">Já abri o programa — continuar</button>
    </div>
    <ol class="sw-passos">
      <li><b>Baixe</b> pelo botão acima e <b>abra</b> o arquivo baixado. Se o Windows avisar que o programa não é conhecido, clique em <i>Mais informações → Executar assim mesmo</i>.</li>
      <li>Abre uma <b>janela preta</b>: deixe ela aberta enquanto usa a página (fechar = desligar o auxiliar).</li>
      <li>A página percebe sozinha quando o programa abre e já pede o arquivo. Se o navegador perguntar se a página pode acessar <i>dispositivos da rede local</i>, permita (é o próprio PC).</li>
    </ol>
    <p class="help" id="swEsperandoMsg">Esperando o programa auxiliar abrir…</p>
    <p class="help">Nas próximas vezes é só abrir o programa já baixado: ele se atualiza sozinho quando houver versão nova.</p>`;
}
// Depois de mostrar o "baixe o programa", a página fica conferindo se ele abriu (a cada 2 s,
// por até 15 min) e continua a leitura sozinha — a pessoa não precisa voltar e clicar de novo.
let swEspera_id = 0;
async function swAguardarAuxiliar(){
  const meu = ++swEspera_id;
  const fim = Date.now() + 15*60*1000;
  while(meu === swEspera_id && Date.now() < fim){
    await swEspera(2000);
    if(meu !== swEspera_id || els.swPanel.hidden || !document.getElementById("swEsperandoMsg")) return;
    try{
      const st = await swFetch("/status", undefined, 1500);
      if(st && st.app === "lista-corte-sw"){
        if(meu === swEspera_id){ swEspera_id++; lerDoSolidWorks(); }
        return;
      }
    }catch(e){ /* ainda não abriu */ }
  }
  const msg = document.getElementById("swEsperandoMsg");
  if(meu === swEspera_id && msg) msg.textContent = "O programa não respondeu. Abra o lista-corte-sw.exe e clique em “Já abri o programa — continuar”.";
}
async function swAtualizar(){
  try{
    const r = await swFetch("/atualizar", {}, 15000);
    if(!r.ok){ swPainel(`<p>${escapeHtml(r.msg || "Nada a atualizar.")}</p>`); return; }
    swPainel(`<p>${escapeHtml(r.msg)}…</p>`);
    for(let i = 0; i < 60; i++){
      await swEspera(2000);
      try{
        const st = await swFetch("/status", undefined, 1500);
        if(st.protocolo >= SW_PROTOCOLO_MIN && !(st.atualizacao && st.atualizacao.disponivel)){
          swPainel(`<p>Auxiliar atualizado para a versão <b>${escapeHtml(st.versao)}</b>. Pode ler o arquivo.</p>`);
          return;
        }
      }catch(e){ /* reiniciando */ }
    }
    swPainel(`<p>O auxiliar não voltou depois de atualizar. Abra o <b>lista-corte-sw.exe</b> de novo.</p>`, true);
  }catch(err){
    swPainel(`<p>Não consegui atualizar: ${escapeHtml(err.message || String(err))}</p><p><a href="${SW_DOWNLOAD}">Baixe a versão nova</a> e abra no lugar da antiga.</p>`, true);
  }
}
els.swPanel.addEventListener("click", ev => {
  const b = ev.target.closest("[data-sw]");
  if(!b) return;
  if(b.dataset.sw === "baixar"){
    // o download começa pelo próprio link; a espera pelo programa continua rodando
    const msg = document.getElementById("swEsperandoMsg");
    if(msg) msg.textContent = "Baixando… abra o arquivo quando terminar. Esperando o programa auxiliar abrir…";
    return;
  }
  if(b.dataset.sw === "todas"){ els.colunasTodasBtn.click(); return; }
  if(b.dataset.sw === "nenhuma"){ els.colunasNenhumaBtn.click(); return; }
  if(b.dataset.sw === "tentar") lerDoSolidWorks();
  else if(b.dataset.sw === "atualizar") swAtualizar();
  else if(b.dataset.sw === "fechar") els.swPanel.hidden = true;
});
let swOcupado = false;
// a tabela devolvida pelo auxiliar entra na consolidação (soma ao que já estiver carregado,
// como arrastar um arquivo). Separado de lerDoSolidWorks para os testes poderem chamar direto.
function importarTabelasDoSolidWorks(listas){
  const append = lastGrouped.length > 0;
  const usados = new Set(append ? currentSources().map(s => s.label) : []);
  const rows = [], problems = [], relatorio = [], lidos = [];
  let nColunas = 0;
  for(const l of listas || []){
    if(l.erro){ relatorio.push({nome:l.fonte, ok:false, txt:l.erro}); problems.push(`${l.fonte}: ${l.erro}`); continue; }
    const fonte = uniqueSourceLabel(l.fonte, usados, !append);
    usados.add(fonte);
    const r = lerTabela(l.tabela, fonte, "solidworks", SW_OPCOES);
    rows.push(...r.rows);
    problems.push(...r.problems, ...(l.avisos || []).map(a => `${l.fonte}: ${a}`));
    nColunas = Math.max(nColunas, (l.tabela[0] || []).length);
    relatorio.push({nome:l.fonte, ok:r.rows.length > 0,
      txt:`${l.tabela.length - 1} peça(s)/item(ns) de cut list distintos, ${(l.tabela[0]||[]).length} coluna(s)` +
          ((l.avisos||[]).length ? ` — ${l.avisos.length} aviso(s): ${l.avisos.join("; ")}` : "")});
    lidos.push(l.fonte);
  }
  mostrarRelatorio(relatorio);
  if(!rows.length) return {rows, problems, nColunas};
  runPipeline(rows, problems, lidos.length === 1 ? `SOLIDWORKS "${lidos[0]}"` : `${lidos.length} arquivos do SOLIDWORKS`, append);
  return {rows, problems, nColunas};
}
async function lerDoSolidWorks(){
  if(swOcupado) return;
  swEspera_id++;            // uma leitura começando encerra a espera pelo programa auxiliar
  swOcupado = true;
  els.swBtn.disabled = true;
  try{
    let st = null;
    try{ st = await swFetch("/status", undefined, 2500); }catch(e){ st = null; }
    if(!st || st.app !== "lista-corte-sw"){ swPainel(swHtmlSemAuxiliar()); swAguardarAuxiliar(); return; }
    if((st.protocolo||0) < SW_PROTOCOLO_MIN){
      swPainel(`<p><b>O auxiliar aberto (versão ${escapeHtml(st.versao)}) é antigo para esta página.</b></p>
        <div class="sw-acoes"><button class="btn-primary" type="button" data-sw="atualizar">⟳ Atualizar auxiliar</button></div>`, true);
      return;
    }
    const aviso = st.atualizacao && st.atualizacao.disponivel
      ? `<p class="help">Há uma versão nova do auxiliar (${escapeHtml(st.atualizacao.versao)}). <button class="btn-toggle" type="button" data-sw="atualizar">Atualizar agora</button></p>` : "";
    swPainel(`<p>Escolha a montagem ou peça na janela do Windows que abriu (pode estar atrás do navegador).</p>${aviso}`);
    const esc = await swFetch("/escolher", {}, 30*60*1000);
    const caminhos = esc.caminhos || [];
    if(!caminhos.length){ swPainel(`<p>Nenhum arquivo escolhido.</p>`); return; }
    const {job} = await swFetch("/ler", {caminhos});
    let j;
    for(;;){
      j = await swFetch("/job/" + job, undefined, 10000);
      const pct = j.progresso != null ? Math.round(j.progresso*100) : null;
      swPainel(`<p>${escapeHtml(j.msg || "Lendo…")}</p>` +
        (pct != null ? `<div class="sw-barra" role="progressbar" aria-label="Andamento da leitura" aria-valuenow="${pct}" aria-valuemin="0" aria-valuemax="100"><span style="width:${pct}%"></span></div>` : ""));
      if(j.estado !== "lendo") break;
      await swEspera(800);
    }
    if(j.estado === "erro"){ swPainel(`<p><b>Erro na leitura:</b> ${escapeHtml(j.erro || "")}</p>`, true); return; }
    const r = importarTabelasDoSolidWorks(j.listas);
    if(!r.rows.length){ swPainel(`<p>Nenhuma linha lida. ${escapeHtml(r.problems.join(" | "))}</p>`, true); return; }
    // as propriedades só saem no formato "Mesmo padrão do documento" (o "Excel simples" tem
    // colunas fixas): depois de ler do SOLIDWORKS, a exportação passa para ele
    if(els.exportFormatSel.value !== "original"){
      els.exportFormatSel.value = "original";
      els.exportFormatSel.dispatchEvent(new Event("change"));
    }
    swPainel(`<p>Lido do SOLIDWORKS: <b>${r.rows.length}</b> linha(s) com <b>todas as propriedades</b> das peças e dos perfis (cut list) — ${r.nColunas} coluna(s).</p>
      <p><b>Escolha as propriedades que vão para o Excel</b> <span id="swColunasResumo" class="colunas-resumo"></span></p>
      <div class="sw-acoes" style="margin:4px 0 6px;">
        <button class="btn-toggle" type="button" data-sw="todas">Marcar todas</button>
        <button class="btn-toggle" type="button" data-sw="nenhuma">Desmarcar todas</button>
      </div>
      <div id="swColunas" class="colunas-lista"></div>
      <p class="help" style="margin-top:8px;">"Peça · …" são as propriedades da peça soldada a que o perfil pertence. A mesma escolha fica em <b>Colunas do Excel</b> (seção 6), guardada neste navegador; a exportação foi posta em "Mesmo padrão do documento", que leva as propriedades.</p>
      <div class="sw-acoes"><button class="btn-toggle" type="button" data-sw="fechar">✕ Fechar</button></div>`);
    renderColunasExport();
  }catch(err){
    const msg = err && err.name === "AbortError" ? "o auxiliar não respondeu a tempo" : (err && err.message ? err.message : String(err));
    swPainel(`<p><b>Falha ao falar com o auxiliar:</b> ${escapeHtml(msg)}</p>
      <div class="sw-acoes"><button class="btn-secondary" type="button" data-sw="tentar">Tentar de novo</button></div>`, true);
  }finally{
    swOcupado = false;
    els.swBtn.disabled = false;
  }
}
els.swBtn.addEventListener("click", lerDoSolidWorks);


(function ligarArrastarSoltar(){
  // O realce fica no campo de colar, nao numa camada sobre a pagina: assim o mesmo lugar
  // serve para escrever e para receber o arquivo. O arquivo continua podendo ser solto em
  // qualquer ponto da pagina.
  const caixa = document.getElementById("pasteBox");
  let dentro = 0;
  const realcar = liga => { if(caixa) caixa.classList.toggle("is-drag", !!liga); };
  const temArquivo = ev => [...(ev.dataTransfer ? ev.dataTransfer.types : [])].includes("Files");
  window.addEventListener("dragenter", ev => {
    if(!temArquivo(ev)) return;
    ev.preventDefault(); dentro++; realcar(true);
  });
  window.addEventListener("dragover", ev => { if(temArquivo(ev)){ ev.preventDefault(); ev.dataTransfer.dropEffect = "copy"; } });
  window.addEventListener("dragleave", ev => {
    if(!temArquivo(ev)) return;
    dentro = Math.max(0, dentro-1);
    if(!dentro) realcar(false);
  });
  window.addEventListener("dragend", ()=>{ dentro = 0; realcar(false); });
  // se o arrastar terminou fora da janela, o dragleave as vezes nao chega: o primeiro
  // movimento do mouse dentro da pagina desliga o realce
  document.addEventListener("mouseover", ()=>{ if(!dentro) realcar(false); });
  window.addEventListener("drop", ev => {
    if(!temArquivo(ev)) return;
    ev.preventDefault(); dentro = 0; realcar(false);
    // as entradas do arraste só valem durante o evento: a lista de pastas é pega aqui
    arquivosDoArraste(ev.dataTransfer)
      .then(importarSoltos)
      .catch(err => {
        els.parseStatus.textContent = "Não consegui ler o que foi solto: " + (err && err.message ? err.message : err);
        els.parseStatus.className = "status-msg err";
      });
  });
})();

els.xlsxInput.addEventListener("change", ()=> importarArquivos(els.xlsxInput, false));
els.xlsxAddInput.addEventListener("change", ()=> importarArquivos(els.xlsxAddInput, true));

let downloadsCap = null;
async function initDownloads(){
  try{
    if(window.claude && typeof window.claude.use === "function") downloadsCap = await window.claude.use("downloads");
  }catch(e){ downloadsCap = null; }
}
initDownloads();

// tenta baixar direto no navegador (funciona em qualquer aba normal — GitHub Pages, ou o
// arquivo index.html aberto localmente). Dentro do preview do Claude isso fica bloqueado
// pelo sandbox, então nesse caso a mensagem final orienta a abrir a página "de verdade".
function nativeDownload(filename, data, statusEl){
  try{
    const blob = (data instanceof Blob) ? data : new Blob([data]);
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url; a.download = filename;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(()=>URL.revokeObjectURL(url), 2000);
    statusEl.textContent = "Baixado!"; statusEl.className = "status-msg ok";
    return true;
  }catch(e){
    return false;
  }
}

async function saveFile(filename, data, statusEl){
  const inClaudePreview = !!(window.claude && typeof window.claude.use === "function");

  if(!inClaudePreview){
    if(!nativeDownload(filename, data, statusEl)){
      statusEl.textContent = "Não foi possível baixar."; statusEl.className = "status-msg err";
    }
    return;
  }

  // dentro do preview do Claude: .xlsx não está na lista de formatos liberados para
  // download (só imagens, txt/json/md, docx/pptx/csv/html/svg/pdf) — então isso sempre
  // será recusado aqui, mesmo com a permissão de download habilitada. Avisa e orienta a
  // abrir a página publicada (GitHub Pages) ou o arquivo .html localmente, onde o
  // download funciona normalmente.
  if(downloadsCap){
    statusEl.textContent = "Salvando…"; statusEl.className = "status-msg";
    try{
      await downloadsCap.save({filename, data});
      statusEl.textContent = "Salvo!"; statusEl.className = "status-msg ok";
      return;
    }catch(err){
      const code = err && err.code;
      const msg = code==="declined" ? "Cancelado."
        : code==="rejected_extension" ? "Arquivo .xlsx não pode ser baixado neste preview do Claude — abra a página publicada (GitHub Pages) ou o arquivo .html direto no navegador para baixar."
        : code==="extension_not_enabled" ? "Formato não habilitado nesta visualização."
        : "Não foi possível salvar aqui — abra a página publicada (GitHub Pages) ou o arquivo .html direto no navegador para baixar.";
      statusEl.textContent = msg; statusEl.className = "status-msg err";
      return;
    }
  }
  statusEl.textContent = "Download indisponível neste preview — abra a página publicada (GitHub Pages) ou o arquivo .html direto no navegador para baixar.";
  statusEl.className = "status-msg err";
}

els.exportXlsxBtn.addEventListener("click", ()=>{
  if(!lastGrouped.length) return;
  const blob = buildXlsxWorkbookBlob([buildListaCompactadaSheet(groupsWithExtra(lastGrouped)), buildResumoCorteSheet()]);
  saveFile("lista_compactada.xlsx", blob, els.exportStatus);
});

// monta as linhas no "formato genérico" (mesmo shape de um item da lista compactada:
// especificacao/descricao/material/qtd/massa, com `pecas` opcional) a partir de cada
// conteúdo disponível para exportação, para reaproveitar os mesmos geradores de planilha
// (simples / Lista Preliminar / Lista consolidada) nos três casos.
// lista compactada ("lista simples") — todos os itens, sem otimização, em ordem alfabética
// por descrição.
function contentRowsCompactada(){
  return ordenarLista(groupsWithExtra(lastGrouped).map(g=>({especificacao:g.especificacao,
    descricao:g.descricao, material:g.material, qtd:g.qtd, massa:g.massa,
    ordem:g.ordem, item:itemDaLinha(g)})));
}
// itens que não são chapa nem barra/tubo (parafusos, arruelas, curvas, grades etc.) — a
// categoria "Outro", que não entra na otimização de corte mas ainda precisa aparecer numa
// lista de compra própria (é o uso original da aba "LLI" do modelo — "Loose Load Items").
// Também sai em ordem alfabética por descrição — é a mesma lista usada dentro da lista
// consolidada e do resumo de corte.
function contentRowsOutro(){
  return ordenarLista(groupsWithExtra(lastGrouped)
    .filter(isLooseOrUnclassified)
    .map(g=>({especificacao:g.especificacao, descricao:g.descricao, material:g.material,
              qtd:g.qtd, massa:g.massa, ordem:g.ordem, item:itemDaLinha(g)})));
}
// título (curto, categoria) x especificação/spec (detalhada): título = a "Especificação"
// original que o usuário digitou na planilha (ex: "Chapa de Aço", "Tubo", "Perfil
// Estrutural") — igual ao que a "LISTA PRELIMINAR" de referência guarda na coluna TitlePT;
// spec = o detalhe técnico (espessura/bitola + tamanho comercial), igual à coluna SPECPT.
function chapaTitulo(r){
  return r.especOriginal || (r.circular ? "Chapa Circular" : "Chapa");
}
function barraTitulo(r){
  return r.especOriginal || "Perfil/Tubo";
}
// pra colunas com um texto só (sem título/spec separados): junta a especificação original
// (ex: "Tubo circular", "Perfil Estrutural") com a identidade, mas só quando a identidade
// ainda não começa com essa mesma palavra — em muitas linhas a descrição original já
// começa com "Tubo ..." e duplicar viraria "Tubo Tubo Ø12" SCH.80...".
function barraEspecificacaoCombinada(r){
  const espec = (r.especOriginal || "").trim();
  const ident = r.identidade || "";
  if(!espec) return ident;
  const firstWord = espec.split(/\s+/)[0].toLowerCase();
  if(firstWord && ident.toLowerCase().startsWith(firstWord)) return ident;
  return `${espec} ${ident}`.trim();
}
function contentRowsResumoCorte(){
  const rows = [];
  lastChapaResults.forEach(r=>{
    if(!r) return;
    rows.push({
      especificacao: chapaTitulo(r),
      descricao: chapaThicknessLabel(r) + " — " + r.comercialLabel + " (" + r.count + " un.)",
      material: r.material, qtd: r.count, massa: r.massaTotal,
    });
  });
  lastBarraResults.forEach(r=>{
    if(!r) return;
    rows.push({
      especificacao: barraTitulo(r),
      descricao: r.identidade + " — " + r.comercialLabel + " (" + r.count + " un.)",
      material: r.material, qtd: r.count, massa: r.massaTotal,
    });
  });
  // é uma lista de material do projeto — se o item faz parte da obra, ele aparece aqui
  // também, mesmo não passando pela otimização de corte (parafusos, arruelas, curvas etc.)
  rows.push(...contentRowsOutro());
  return rows;
}
// área e comprimento viram DUAS listas separadas (uma aba cada nos formatos com modelo) —
// título curto na especificação, detalhe (espessura/bitola) na descrição, e `pecas` à parte
// para não perder a contagem de peças que a quantidade principal (área/comprimento) substituiu.
function contentRowsAreaChapas(){
  return ordenarLista(lastChapaResults.filter(Boolean).map(r=>({
    especificacao: chapaTitulo(r),
    descricao: chapaThicknessLabel(r),
    material: r.material, qtd: Math.round(r.areaM2*100)/100, pecas: r.pecas, massa: r.massaTotal,
  })));
}
function contentRowsComprimentoPerfis(){
  return ordenarLista(lastBarraResults.filter(Boolean).map(r=>({
    especificacao: barraTitulo(r),
    descricao: r.identidade,
    material: r.material, qtd: Math.round(r.lengthM*100)/100, pecas: r.pecas, massa: r.massaTotal,
  })));
}
// Tudo numa aba só: chapas (m²), perfis/tubos (m) e itens soltos na mesma planilha, na ordem
// da lista. Cada linha preenche a coluna que faz sentido para ela e marca "-" nas outras —
// é como a lista de material é lida na obra, sem precisar pular de aba em aba.
// Área e comprimento de UMA linha da lista. Mesma regra do resumo em m²/m: vale a medida real
// da peça (não a da chapa/barra comercial que vai ser comprada), multiplicada pela quantidade
// daquela linha. Linha cuja Descrição não deu para interpretar fica sem valor, e sai "-" —
// melhor do que mostrar um número inventado.
function areaM2DaLinha(g, c){
  if(!c || c.tipo !== "chapa" || !c.ok) return null;
  // área da peça que o documento já trouxe (ou deduzida pela massa) vale mais que o retângulo
  // da descrição, que é só o tamanho de onde a peça recortada sai
  if(c.areaRealM2 > 0) return c.areaRealM2 * (Number(g.qtd)||0);
  const umaMm2 = c.circular ? Math.PI*Math.pow(c.diametro/2, 2) : c.width*c.height;
  if(!isFinite(umaMm2)) return null;
  return (umaMm2 * (Number(g.qtd)||0)) / 1e6;
}
function comprimentoMDaLinha(g, c){
  if(!c || c.tipo !== "barra" || !c.ok || c.length == null) return null;
  return (c.length * (Number(g.qtd)||0)) / 1000;
}

// Duas casas servem para a maioria, mas uma peça pequena viraria 0 e pareceria não calculada.
// Então o número de casas acompanha o tamanho: 0,0039 m² sai 0,0039, e 0,14 m² sai 0,14.
function medidaArredondada(v){
  if(v == null || !isFinite(v)) return null;
  const casas = Math.abs(v) >= 0.1 ? 2 : Math.abs(v) >= 0.01 ? 3 : 4;
  const f = Math.pow(10, casas);
  return Math.round(v*f)/f;
}

function buildTudoNumaAbaSheet(sheetName){
  const headers = ["Item","Qtd","Especificação","Descrição","Material","Área (m²)","Comprimento (m)","Massa (kg)"];
  const linhas = [];
  let n = 0;
  for(const g of ordenarLista(groupsWithExtra(lastGrouped))){
    const c = classifyGroup(g);
    const area = areaM2DaLinha(g, c);
    const comp = comprimentoMDaLinha(g, c);
    linhas.push([
      String(++n), g.qtd, g.especificacao, g.descricao, g.material,
      area != null ? medidaArredondada(area) : "-",
      comp != null ? medidaArredondada(comp) : "-",
      Math.round((g.massa||0)*100)/100
    ]);
  }
  return {name:sheetName||"Lista de material", headers, rows:linhas};
}

// Lista no padrão dos documentos lidos: as colunas são a UNIÃO das que apareceram em todas
// as listas carregadas, na ordem em que surgiram. O item que veio de uma lista sem aquela
// coluna sai com "-" — assim juntar uma lista de "Descrição/Qtd/Massa" com outra de
// "Especificação/Qtd/Massa" dá uma tabela só, com as quatro colunas.
function valorDoCampo(reg, campo){
  if(campo.startsWith("extra:")) {
    const v = (reg.extras||{})[campo];
    return (v===undefined || v==="") ? null : v;
  }
  const temCampo = !reg.campos || reg.campos.includes(campo);
  if(!temCampo) return null;                       // a lista de origem não tinha essa coluna
  const b = reg.bruto || {};
  // Título / Especificação / Descrição saem como vieram no documento
  if(campo==="titulo" || campo==="especificacao" || campo==="descricao"){
    const v0 = b[campo];
    if(v0!==undefined && String(v0).trim()!=="") return v0;
    if(v0!==undefined && reg.campos) return null;  // a coluna existia e veio vazia: sai "-"
    // item corrigido à mão na tela (sem bruto): usa o papel equivalente
    if(campo==="descricao" || (campo==="especificacao" && !(reg.campos||[]).includes("descricao"))) return reg.descricao || null;
    return reg.especificacao || null;
  }
  const md = reg.medidas || {};
  const qtd = Number(reg.qtd)||0;
  const v = reg[campo];
  if(campo==="massa"){
    if(reg.massaAusente && !(Number(v)>0)) return null;   // não veio preenchida: sai "-"
    // lista com massa por peça: volta por peça, como estava no documento
    if(md.massaUnit) return qtd > 0 ? Math.round((Number(v)||0)/qtd*1e6)/1e6 : null;
    return Math.round((Number(v)||0)*100)/100;
  }
  if(campo==="area" || campo==="comprimento"){
    const u = md[campo];
    if(u==null || !isFinite(u)) return null;
    // valor do próprio documento: volta como veio, sem arredondar para 2 casas, e na unidade
    // do título da coluna ("Comprimento (mm)" volta em mm, não no metro usado nas contas)
    const esc = md[campo+"Escala"] || 1;
    return Math.round((md[campo+"Modo"]==="total" ? u*qtd : u)/esc*1e6)/1e6;
  }
  if(campo==="qtd") return Number(v)||0;
  // demais colunas reconhecidas (Dimensões, Código, Acabamento…): texto como veio
  if(b[campo]!==undefined) return String(b[campo]).trim()==="" ? null : b[campo];
  return (v===undefined || v===null || String(v).trim()==="") ? null : v;
}
// uma aba por lista de origem, cada uma com as SUAS colunas e na ordem em que as linhas
// vieram no documento — é o "me devolve do jeito que eu mandei"
// Os arquivos quase sempre comecam igual ("LISTA DE MATERIAL - ...") e o que identifica cada
// lista fica no fim, bem onde o Excel corta (31 caracteres por aba). Entao o comeco comum a
// todos e descartado antes do corte: sobra "AREA 01", "SUPORTE 1", "LINHA DE INCENDIO".
function nomesCurtosDeAba(fontes){
  const limpos = fontes.map(f => String(f).replace(/\.xlsx$/i, "").replace(/[\\\/?*\[\]:]/g, "-").trim());
  let corte = 0;
  if(limpos.length > 1){
    const menor = Math.min(...limpos.map(t => t.length));
    while(corte < menor && limpos.every(t => t[corte] === limpos[0][corte])) corte++;
    while(corte > 0 && !/[\s\-_.]/.test(limpos[0][corte-1])) corte--;   // nao corta no meio de uma palavra
    if(limpos.some(t => t.slice(corte).trim().length < 3)) corte = 0;   // sobraria pouco: melhor o nome inteiro
  }
  const nomes = new Map();
  fontes.forEach((f, i) => {
    const t = limpos[i].slice(corte).replace(/^[\s\-_.]+/, "").trim();
    nomes.set(f, (t || limpos[i]).slice(0, 28) || "Lista");
  });
  return nomes;
}

function buildPadraoOriginalSheets(){
  const registros = registrosOriginais();
  const porFonte = new Map();
  for(const reg of registros){
    const f = reg.fonte || FONTE_MANUAL;
    if(!porFonte.has(f)) porFonte.set(f, []);
    porFonte.get(f).push(reg);
  }
  if(!porFonte.size) return [buildPadraoOriginalSheet()];

  const usados = new Set();
  const abas = [];
  const curto = nomesCurtosDeAba([...porFonte.keys()]);
  for(const [fonte, regs] of porFonte){
    const colunas = colunasPorFonte.get(fonte) || colunasDaLista();
    let nome = curto.get(fonte);
    let n = 2;
    while(usados.has(nome)) nome = `${nome.slice(0, 25)} (${n++})`;
    usados.add(nome);
    abas.push({
      name: nome,
      headers: colunas.map(c => c.titulo),
      rows: ordenarLista(regs)
                .map(reg => colunas.map(c => { const v = valorDoCampo(reg, c.campo); return v===null ? "-" : v; }))
    });
  }
  return abas;
}

// as LINHAS como vieram no documento (uma por linha da planilha), já com as correções feitas
// na tela — é o que sai no modo "do jeito que veio"
function registrosOriginais(){
  const linhas = [];
  for(const g of groupsWithExtra(lastGrouped)){
    for(const o of (g.origem || [])){
      linhas.push({
        item: o.item || "", qtd: o.qtd, massa: o.massa,
        especificacao: o.especificacao, descricao: o.descricao, material: o.material,
        ordem: o.ordem, fonte: o.fonte, campos: o.campos, extras: o.extras, bruto: o.bruto,
        massaAusente: o.massaAusente, medidas: o.medidas
      });
    }
    if(!g.origem || !g.origem.length){
      linhas.push({item:"", qtd:g.qtd, massa:g.massa, especificacao:g.especificacao,
        descricao:g.descricao, material:g.material, ordem:g.ordem, fonte:FONTE_MANUAL});
    }
  }
  for(const r of (linhasDeConjunto || [])) linhas.push(Object.assign({conjunto:true}, r));
  // com "Documento" escolhido (o padrão) isto devolve as linhas na ordem em que vieram;
  // se a pessoa pediu outra ordem, ela vale aqui também
  return ordenarLista(linhas);
}

function juntarCampos(lista){
  const out = {};
  for(const obj of lista){
    for(const [k, v] of Object.entries(obj || {})){
      const t = v==null ? "" : String(v).trim();
      if(!(k in out)) out[k] = [];
      if(t && !out[k].includes(t)) out[k].push(t);
    }
  }
  for(const k of Object.keys(out)) out[k] = out[k].join("; ");
  return out;
}
// medidas por peça do item agrupado: média das linhas ponderada pela quantidade (as linhas
// de um grupo são a mesma peça, então na prática é o próprio valor de cada uma)
function medidasDoGrupo(g){
  const origem = (g && g.origem) || [];
  if(!origem.length) return null;
  const out = {massaUnit: origem.some(o => o.medidas && o.medidas.massaUnit),
               continuo: origem.some(o => o.medidas && o.medidas.continuo)};
  for(const campo of ["area","comprimento"]){
    const com = origem.filter(o => o.medidas && o.medidas[campo]!=null && isFinite(o.medidas[campo]));
    if(!com.length) continue;
    const q = com.reduce((s,o)=> s + (Number(o.qtd)||0), 0);
    out[campo] = q > 0 ? com.reduce((s,o)=> s + o.medidas[campo]*(Number(o.qtd)||0), 0)/q : com[0].medidas[campo];
    out[campo+"Modo"] = com[0].medidas[campo+"Modo"];
    if(com[0].medidas[campo+"Escala"]) out[campo+"Escala"] = com[0].medidas[campo+"Escala"];
    // só vale para o grupo inteiro se todas as linhas trouxeram o valor
    out[campo+"Completo"] = com.length === origem.length;
  }
  return out;
}

// registros da lista (itens agrupados + linhas de conjunto), já com origem, na ordem do documento
function registrosDaLista(){
  const itens = ordenarLista(groupsWithExtra(lastGrouped)).map(g => {
    const base = (g.origem && g.origem[0]) || {};
    const campos = [...new Set((g.origem||[]).flatMap(o => o.campos || []))];
    // item consolidado leva TODOS os campos das linhas que o formaram: onde elas diferem
    // (dois códigos de peça para a mesma arruela), sai a lista dos valores distintos
    const extras = juntarCampos((g.origem||[]).map(o => o.extras));
    const bruto = juntarCampos((g.origem||[]).map(o => o.bruto));
    return {
      item: base.item || "", qtd: g.qtd, especificacao: g.especificacao, descricao: g.descricao,
      material: g.material, massa: g.massa, ordem: g.ordem, fonte: base.fonte,
      campos: campos.length ? campos : null, extras, bruto, medidas: medidasDoGrupo(g),
      // so sai "-" se nenhuma das linhas juntadas tinha massa; se uma tinha, a soma vale
      massaAusente: (g.origem||[]).length ? (g.origem||[]).every(o => o.massaAusente) : false
    };
  });
  const conjuntos = (linhasDeConjunto||[]).map(r => ({
    item: r.item||"", qtd: r.qtd, especificacao: r.especificacao, descricao: r.descricao,
    material: r.material, massa: r.massa, ordem: r.ordem, fonte: r.fonte,
    campos: r.campos, extras: r.extras, bruto: r.bruto, massaAusente: r.massaAusente, medidas: r.medidas, conjunto:true
  }));
  return ordenarLista([...itens, ...conjuntos]);
}

function buildPadraoOriginalSheet(){
  const colunas = colunasDaLista();
  const rows = registrosDaLista().map(reg => colunas.map(c => {
    const v = valorDoCampo(reg, c.campo);
    return v===null ? "-" : v;
  }));
  return {name:"Lista de material", headers: colunas.map(c=>c.titulo), rows};
}

// "separado" (padrão do formato original): uma aba por lista de origem; "junto": uma aba só
function abasDoPadraoOriginal(){
  const modo = els.abasOriginalSel ? els.abasOriginalSel.value : "separado";
  return modo === "junto" ? [buildPadraoOriginalSheet()] : buildPadraoOriginalSheets();
}

function buildSimpleGenericSheet(rows, sheetName){
  const headers = ["Item","Qtd","Título/Especificação","Descrição/Spec","Material","Massa (kg)"];
  const dataRows = rows.map((g,i)=>[String(i+1), g.qtd, g.especificacao, g.descricao, g.material, Math.round((g.massa||0)*100)/100]);
  return {name:sheetName, headers, rows:dataRows};
}

/* ---------------- o que vai ser escrito: abas, colunas e linhas ---------------- */
// Uma descrição só do documento final. A pré-visualização desenha isto e a geração do
// arquivo escreve isto, então não tem como a prévia mostrar uma organização e o arquivo
// sair com outra. `rows` são as células já formatadas (é o que a prévia mostra) e `fonte`
// são as linhas cruas, do jeito que os modelos de planilha esperam receber.
// Estes são os títulos que estão dentro dos modelos de planilha embutidos: a ferramenta
// escreve as linhas por baixo deles e não os altera. A prévia mostra os mesmos, para a
// pessoa ver a planilha como ela vai abrir no Excel.
const COLS_LISTA_PRELIMINAR = ["Item","Qtd.","TitlePT","SPECPT","MaterialPT","Massa (Kg)"];
const COLS_LLI = CONSOLIDADA_HEADERS;
const arred2 = v => (typeof v === "number" && isFinite(v)) ? Math.round(v*100)/100 : v;

function linhasListaPreliminar(rows, inicio=1){
  return rows.map((g,i)=>[String(inicio+i), arred2(g.qtd||0), g.especificacao||"", g.descricao||"",
                          g.material||"", arred2(g.massa||0)]);
}
function linhasLLI(rows, inicio=1){
  return rows.map((g,i)=>[inicio+i, g.especificacao||"",
    g.area!=null ? arred2(g.area) : "-", g.comprimento!=null ? arred2(g.comprimento) : "-",
    g.material||"", g.qty!=null ? arred2(g.qty) : "-"]);
}

// abas vazias não entram: não faz sentido escrever (nem mostrar) uma aba "Itens Soltos" sem
// nenhum item solto
function planoDeExportacao(content, format){
  const abas = planoBruto(content, format);
  return abas.filter(a => a.rows.length).map(a => formatoComColunasLivres(format) ? filtrarColunasDaAba(a) : a);
}

function planoBruto(content, format){
  if(format==="original"){
    return abasDoPadraoOriginal().map(sh => ({name:sh.name, headers:sh.headers, rows:sh.rows}));
  }

  if(content==="consolidado"){
    if(format==="consolidada"){
      // a numeração do "Item No." é contínua entre as abas, não reinicia a cada página
      let n = 1;
      return buildConsolidadoPages(buildConsolidadoCortavelRows(), buildConsolidadoOutroRows(), currentPageOpts())
        .map(p => {
          const aba = {name:p.name, headers:COLS_LLI, rows:linhasLLI(p.rows, n), fonte:p.rows,
                       nota: p.tipo==="cortavel" ? "itens cortáveis (chapas + perfis/tubos)" : "itens soltos"};
          n += p.rows.length;
          return aba;
        });
    }
    const areaRows = contentRowsAreaChapas();
    const compRows = contentRowsComprimentoPerfis();
    const outroRows = contentRowsOutro();
    if(format==="lista"){
      const grupos = (els.pageModeSel && els.pageModeSel.value !== "unica")
        ? [{name:"Área (m²)", rows:areaRows}, {name:"Comprimento (m)", rows:compRows}, {name:"Itens Soltos", rows:outroRows}]
        : [{name:"Lista de material", rows:[...areaRows, ...compRows, ...outroRows],
            nota:"chapas, perfis/tubos e itens soltos juntos, na ordem da lista \u2014 o modelo ainda traz a linha de título \u201cBOM Table(Restructured)\u201d acima do cabeçalho"}];
      return grupos.map(g => ({name:g.name, headers:COLS_LISTA_PRELIMINAR,
                               rows:linhasListaPreliminar(g.rows), fonte:g.rows, nota:g.nota}));
    }
    const sh = buildTudoNumaAbaSheet("Lista consolidada");
    return [{name:sh.name, headers:sh.headers, rows:sh.rows,
             nota:"chapas, perfis/tubos e itens soltos juntos"}];
  }

  const rows = content==="corte" ? contentRowsResumoCorte()
             : content==="outro" ? contentRowsOutro()
             : contentRowsCompactada();
  const nome = content==="corte" ? "Resumo de Corte"
             : content==="outro" ? "Itens Soltos" : "Lista Compactada";
  if(format==="lista")      return [{name:"Sheet1", headers:COLS_LISTA_PRELIMINAR, rows:linhasListaPreliminar(rows), fonte:rows}];
  if(format==="consolidada") return [{name:"LLI", headers:COLS_LLI, rows:linhasLLI(rows), fonte:rows}];
  const sh = buildSimpleGenericSheet(rows, nome);
  return [{name:sh.name, headers:sh.headers, rows:sh.rows}];
}

/* ---------------- pré-visualização (antes de gerar o Excel) ---------------- */
function renderPreviewSheet(aba, i, total){
  const titulo = total > 1 ? `Aba ${i+1} de ${total} · “${aba.name}”` : `Aba única · “${aba.name}”`;
  const resumo = `${aba.headers.length} coluna(s) · ${aba.rows.length} linha(s)`;
  let html = `<div class="preview-page"><h4>${escapeHtml(titulo)}<span class="preview-count">${resumo}</span></h4>`;
  if(aba.nota) html += `<p class="help" style="margin:-4px 0 8px;">${escapeHtml(aba.nota)}</p>`;
  // a tabela pode rolar na horizontal: o contêiner recebe foco para rolar pelo teclado
  html += `<div class="table-wrap" tabindex="0" role="region" aria-label="${escapeHtml(titulo)}"><table class="data-table"><thead><tr>`;
  html += aba.headers.map(h => `<th>${escapeHtml(String(h))}</th>`).join("");
  html += `</tr></thead><tbody>`;
  for(const linha of aba.rows){
    html += "<tr>" + linha.map(c => {
      const num = typeof c === "number";
      return `<td class="${num ? "num" : ""}">${escapeHtml(c==null ? "" : String(c))}</td>`;
    }).join("") + "</tr>";
  }
  html += `</tbody></table></div></div>`;
  return html;
}
els.previewBtn.addEventListener("click", ()=>{
  const abas = planoDeExportacao(els.exportContentSel.value, els.exportFormatSel.value);
  const linhas = abas.reduce((t,a)=>t+a.rows.length, 0);
  // a prévia mostra a quantidade final (já com o extra) — deixa isso explícito pra ninguém
  // achar que está vendo a quantidade consolidada "crua"
  const nExtra = lastGrouped.filter(g=>extraPctOf(g)!==0).length;
  const notaExtra = nExtra
    ? `<p class="help" style="margin-bottom:12px;">As quantidades abaixo já incluem o <b>extra (%)</b> aplicado em ${nExtra} item(ns) na seção 2.</p>`
    : "";
  const cabecalho = abas.length
    ? `<p class="help" style="margin-bottom:12px;">A planilha vai sair com <b>${abas.length} aba(s)</b> e ${linhas} linha(s) de dados, assim:</p>`
    : "";
  els.previewBody.innerHTML = linhas
    ? cabecalho + notaExtra + abas.map((a,i)=>renderPreviewSheet(a, i, abas.length)).join("")
    : `<p class="help">Nada para pré-visualizar com essa combinação de conteúdo.</p>`;
  els.previewPanel.hidden = false;
  if(typeof els.previewPanel.scrollIntoView === "function") els.previewPanel.scrollIntoView({behavior:"smooth", block:"start"});
});
els.previewCloseBtn.addEventListener("click", ()=>{ els.previewPanel.hidden = true; });

els.exportFinalBtn.addEventListener("click", async ()=>{
  const content = els.exportContentSel.value;
  const format = els.exportFormatSel.value;

  if(content==="consolidado"){
    const areaRows = contentRowsAreaChapas();
    const compRows = contentRowsComprimentoPerfis();
    const outroRows = contentRowsOutro();
    if(!areaRows.length && !compRows.length && !outroRows.length){
      els.exportFinalStatus.textContent = "Nada para exportar.";
      els.exportFinalStatus.className = "status-msg err";
      return;
    }
    els.exportFinalStatus.textContent = "Gerando…"; els.exportFinalStatus.className = "status-msg";
    try{
      let blob, filename;
      if(format==="original"){
        blob = buildXlsxWorkbookBlob(abasDoPadraoOriginal().map(filtrarColunasDaAba));
        filename = "lista_no_padrao_do_documento.xlsx";
      } else if(format==="consolidada"){
        blob = await buildConsolidadoLLIXlsx(true, currentPageOpts());
        filename = "lista_consolidada_LLI.xlsx";
      } else if(format==="lista"){
        // as mesmas abas que a pré-visualização mostrou (uma só, ou uma por categoria se o
        // seletor "Abas — lista consolidada" pedir separado)
        blob = await buildListaXlsxFromTemplate(
          planoDeExportacao(content, format).map(a => ({name:a.name, rows:a.fonte})));
        filename = "lista_consolidada_lista_preliminar.xlsx";
      } else {
        blob = buildXlsxWorkbookBlob([filtrarColunasDaAba(buildTudoNumaAbaSheet("Lista consolidada"))]);
        filename = "lista_consolidada.xlsx";
      }
      await saveFile(filename, blob, els.exportFinalStatus);
      // resumo de quantas linhas de cada categoria foram geradas — pra conferir sem precisar
      // rolar a planilha até o fim (itens soltos ficam nas últimas linhas da lista)
      if(els.exportFinalStatus.className.includes("ok")){
        let onde = "";
        if(outroRows.length && format==="consolidada"){
          // pergunta às páginas de verdade em que aba cada parte caiu — sem itens cortáveis,
          // os soltos começam na própria "LLI", não na "LLI (2)"
          const pages = buildConsolidadoPages(buildConsolidadoCortavelRows(), buildConsolidadoOutroRows(), currentPageOpts());
          const abasOutro = pages.filter(p=>p.tipo==="outro").map(p=>p.name);
          const abaCortavel = (pages.find(p=>p.tipo==="cortavel" && p.rows.length) || {}).name;
          const parteCortavel = abaCortavel ? `itens cortáveis na aba "${abaCortavel}", ` : "";
          const parteOutro = abasOutro.length>1
            ? `itens soltos nas abas "${abasOutro[0]}" a "${abasOutro[abasOutro.length-1]}"`
            : `itens soltos na aba "${abasOutro[0]}"`;
          onde = ` — ${parteCortavel}${parteOutro}`;
        } else if(outroRows.length){
          onde = ` — itens soltos na aba "Itens Soltos"`;
        }
        els.exportFinalStatus.textContent += ` (${areaRows.length} chapa(s), ${compRows.length} perfil(is)/tubo(s), ${outroRows.length} item(ns) solto(s)${onde})`;
      }
    }catch(err){
      els.exportFinalStatus.textContent = "Erro ao gerar: " + (err && err.message ? err.message : err);
      els.exportFinalStatus.className = "status-msg err";
    }
    return;
  }


  if(format==="original"){
    els.exportFinalStatus.textContent = "Gerando…"; els.exportFinalStatus.className = "status-msg";
    try{
      await saveFile("lista_no_padrao_do_documento.xlsx",
        buildXlsxWorkbookBlob(abasDoPadraoOriginal().map(filtrarColunasDaAba)), els.exportFinalStatus);
    }catch(err){
      els.exportFinalStatus.textContent = "Erro ao gerar: " + (err && err.message ? err.message : err);
      els.exportFinalStatus.className = "status-msg err";
    }
    return;
  }

  let rows, sheetName, filenameBase;
  if(content==="corte"){ rows = contentRowsResumoCorte(); sheetName = "Resumo de Corte"; filenameBase = "resumo_corte"; }
  else if(content==="outro"){ rows = contentRowsOutro(); sheetName = "Itens Soltos"; filenameBase = "itens_soltos"; }
  else { rows = contentRowsCompactada(); sheetName = "Lista Compactada"; filenameBase = "lista_compactada"; }

  if(!rows.length){
    els.exportFinalStatus.textContent = "Nada para exportar com essa combinação de conteúdo.";
    els.exportFinalStatus.className = "status-msg err";
    return;
  }

  els.exportFinalStatus.textContent = "Gerando…"; els.exportFinalStatus.className = "status-msg";
  try{
    let blob, filename;
    if(format==="lista"){
      blob = await buildListaXlsxFromTemplate([{name:"Sheet1", rows}]);
      filename = `${filenameBase}_lista_preliminar.xlsx`;
    } else if(format==="consolidada"){
      blob = await buildLLIXlsxFromTemplate([{name:"LLI", rows}], content==="compactada" || content==="outro");
      filename = `${filenameBase}_lista_consolidada_LLI.xlsx`;
    } else {
      blob = buildXlsxWorkbookBlob([filtrarColunasDaAba(buildSimpleGenericSheet(rows, sheetName))]);
      filename = `${filenameBase}.xlsx`;
    }
    await saveFile(filename, blob, els.exportFinalStatus);
    if(content==="corte" && els.exportFinalStatus.className.includes("ok")){
      const nOutro = contentRowsOutro().length;
      if(nOutro){
        // linha 1 é sempre cabeçalho; no formato "Lista Preliminar" tem ainda uma linha de
        // título antes disso (dados começam na linha 3, não na 2)
        const headerRows = format==="lista" ? 2 : 1;
        const first = rows.length - nOutro + 1 + headerRows;
        els.exportFinalStatus.textContent += ` (${nOutro} item(ns) solto(s) nas linhas ${first} a ${rows.length+headerRows})`;
      }
    }
  }catch(err){
    els.exportFinalStatus.textContent = "Erro ao gerar: " + (err && err.message ? err.message : err);
    els.exportFinalStatus.className = "status-msg err";
  }
});

// tabela da seção 2 é editável: cada célula de texto/número é um <input>, identificado por
// data-idx (posição em lastGrouped) + data-field. A coluna "Interpretação" só mostra como a
// linha está sendo lida agora (não é editável) — ela é recalculada a cada tecla, mas o
// reagrupamento em si (reclassificar, juntar grupos que passaram a bater) só acontece quando
// o usuário clica em "↻ Reagrupar", pra não ficar reordenando a tabela embaixo do cursor
// enquanto a pessoa ainda está digitando.
//
// O botão "⧉ N" de cada linha abre, logo abaixo dela, a janela com as N linhas de origem que
// foram somadas naquele item agrupado — também editáveis, uma a uma (ver renderOrigemPanel).
const openOrigem = new Set();   // índices (em lastGrouped) com a janela de origem aberta

function interpretacaoHtml(cls){
  if(cls.tipo==="chapa"){
    return cls.ok
      ? (cls.circular ? `e=${fmt(cls.thickness,2)}mm · Ø${fmt(cls.diametro,1)}mm` : `e=${fmt(cls.thickness,2)}mm · ${fmt(cls.width,1)}×${fmt(cls.height,1)}mm`)
        + (cls.estimada ? ` <span class="pill-tag warn" title="A descrição só traz a espessura: a área da peça foi calculada pela ${cls.estimada==="massa"?"massa":"área do documento"} e o corte usa um quadrado com essa área.">≈ pela ${cls.estimada==="massa"?"massa":"área"}</span>`
           : cls.areaRealM2 ? ` · A=${fmt(cls.areaRealM2,3)}m²` : "")
      : `<span class="pill-tag warn">revisar descrição</span>`;
  }
  if(cls.tipo==="barra"){
    return cls.ok
      ? `${escapeHtml(cls.identidade)} · L=${fmt(cls.length,1)}mm`
        + (cls.estimada ? ` <span class="pill-tag warn" title="A descrição não traz o comprimento: ele foi calculado pela massa da peça dividida pela massa linear (kg/m).">≈ pela massa</span>` : "")
      : `<span class="pill-tag warn">revisar descrição</span>`;
  }
  return `<span style="color:var(--muted);">não entra na otimização de corte</span>`;
}
// quantidade pode ficar fracionária depois de um rateio, então só mostra decimais quando existem
function fmtQtd(v){ return Number.isInteger(Number(v)) ? fmt(v,0) : fmt(v,2); }
// percentual do extra: 0 aparece como campo vazio (o placeholder "0" já diz que não há extra)
function fmtPct(v){
  const n = Number(v)||0;
  if(!n) return "";
  return Number.isInteger(n) ? fmt(n,0) : fmt(n,2);
}
// coluna "Qtd final": sem extra, repete a Qtd em tom apagado; com extra, destaca o total que
// vai ser comprado e mostra embaixo quanto foi acrescentado (peças e massa).
function extraFinalHtml(g){
  const base = Number(g.qtd)||0;
  const pct = extraPctOf(g);
  if(!pct) return `<span class="extra-final off">${fmtQtd(base)}</span>`;
  const fim = qtdComExtra(base, pct);
  const d = fim - base;
  return `<span class="extra-final on">${fmtQtd(fim)}</span>`
    + `<div class="extra-hint">${d>=0?"+":"−"}${fmtQtd(Math.abs(d))} un · ${fmt(massaComExtra(g),2)} kg</div>`;
}

function renderGroupedTable(grouped){
  let html = `<thead><tr>
    <th>Especificação</th><th>Descrição</th><th>Material</th>
    <th class="num">Qtd</th>
    <th class="num" title="Porcentagem a mais pedida deste item (folga/perda de obra): 100 un com 10% viram 110 un.">Extra %</th>
    <th class="num" title="Qtd + Extra % — é esta quantidade que sai nas exportações e na otimização de corte.">Qtd final</th>
    <th class="num">Massa (kg)</th><th>Interpretação</th><th><span class="sr-only">Ações</span></th>
  </tr></thead><tbody>`;
  grouped.forEach((g,idx)=>{
    const cls = classifyGroup(g);
    let tagHtml;
    if(cls.tipo==="chapa") tagHtml = `<span class="pill-tag chapa">Chapa</span>`;
    else if(cls.tipo==="barra") tagHtml = `<span class="pill-tag barra">Barra/Tubo</span>`;
    else tagHtml = `<span class="pill-tag outro">Outro</span>`;
    const nOrig = (g.origem||[]).length;
    const aberto = openOrigem.has(idx);
    // a tabela não tem rótulo visível por célula (o cabeçalho da coluna faz esse papel);
    // o leitor de tela recebe coluna + número da linha
    const n = idx+1;
    html += `<tr data-idx="${idx}"${aberto?' class="has-origem-open"':''}>
      <td>${tagHtml}<br><input class="cell-input" data-field="especificacao" aria-label="Especificação, linha ${n}" value="${escapeHtml(g.especificacao)}"></td>
      <td><input class="cell-input" data-field="descricao" aria-label="Descrição, linha ${n}" value="${escapeHtml(g.descricao)}"></td>
      <td><input class="cell-input" data-field="material" aria-label="Material, linha ${n}" value="${escapeHtml(g.material)}"></td>
      <td class="num"><input class="cell-input num" data-field="qtd" aria-label="Qtd, linha ${n}" value="${fmtQtd(g.qtd)}"></td>
      <td class="num"><input class="cell-input num extra" data-field="extraPct" aria-label="Extra %, linha ${n}" value="${fmtPct(extraPctOf(g))}" placeholder="0" title="Deixe em branco (ou 0) para não pedir extra deste item."></td>
      <td class="num" data-extra-final>${extraFinalHtml(g)}</td>
      <td class="num"><input class="cell-input num" data-field="massa" aria-label="Massa (kg), linha ${n}" value="${fmt(g.massa,2)}"></td>
      <td data-interpret>${interpretacaoHtml(cls)}</td>
      <td><div class="cell-actions">
        <button class="btn-icon btn-origem${aberto?" open":""}" type="button" data-origem-toggle aria-expanded="${aberto}" aria-label="${nOrig} itens de origem da linha ${n} — ${aberto?"fechar":"ver e editar"}" title="${aberto?"Fechar":"Ver e editar"} os itens que formaram este item agrupado"><span aria-hidden="true">${aberto?"▾":"⧉"}</span> ${nOrig}</button>
        <button class="btn-icon" type="button" data-del aria-label="Remover item da linha ${n}" title="Remover item"><span aria-hidden="true">🗑</span></button>
      </div></td>
    </tr>`;
    if(aberto){
      html += `<tr class="origem-row" data-origem-for="${idx}"><td colspan="9">${renderOrigemPanel(g, idx)}</td></tr>`;
    }
  });
  html += "</tbody>";
  els.groupedTable.innerHTML = html;
  els.groupedSection.hidden = false;
  els.groupedBody.hidden = false;
  els.groupedToggleBtn.textContent = "▾ Minimizar";
  updateExtraSummary();
}

// conteúdo da janela de itens de origem de um item agrupado (a "gaveta" que abre embaixo da
// linha). Cada linha de origem é editável campo a campo; editar aqui recalcula na hora o
// total (Qtd/Massa) do item agrupado, que é sempre a soma das linhas de origem.
function renderOrigemPanel(g, idx){
  const members = g.origem || [];
  const head = `<div class="origem-head">
      <span class="origem-title">Itens de origem de <b>${escapeHtml(g.descricao || g.especificacao || "(item sem descrição)")}</b></span>
      <span class="origem-sub">${members.length} linha(s) somada(s) neste item agrupado</span>
      <button class="btn-toggle" type="button" data-origem-close>✕ Fechar</button>
    </div>`;

  if(!members.length){
    return `<div class="origem-panel">${head}
      <p class="origem-empty">Este item não tem linhas de origem registradas — ou foi adicionado à mão com <b>+ Adicionar item</b>, ou veio de uma versão anterior da lista. Use <b>+ Adicionar item de origem</b> abaixo para detalhar de onde ele vem; enquanto não houver nenhuma, a Qtd e a Massa continuam sendo as da própria linha agrupada.</p>
      <div class="origem-foot"><button class="btn-secondary" type="button" data-origem-add>+ Adicionar item de origem</button></div>
    </div>`;
  }

  // com mais de uma lista carregada, o número da linha sozinho é ambíguo (a linha 12 existe em
  // todas elas) — aí o nome da lista aparece junto, embaixo.
  const multi = currentSources().length > 1;
  const rows = members.map((m,oi)=>{
    const on = `, linha de origem ${oi+1}`;
    const differs = normalizeText(m.especificacao)!==normalizeText(g.especificacao)
      || normalizeText(m.descricao)!==normalizeText(g.descricao)
      || normalizeMaterial(m.material)!==normalizeMaterial(g.material);
    return `<tr data-oidx="${oi}">
      <td class="origem-src" title="${escapeHtml((m.fonte || FONTE_MANUAL) + (m.linha ? ", linha "+m.linha : ""))}">${m.linha ? "L"+m.linha : "—"}${multi ? `<div class="origem-fonte">${escapeHtml(m.fonte || FONTE_MANUAL)}</div>` : ""}</td>
      <td><input class="cell-input" data-ofield="item" aria-label="Item${on}" value="${escapeHtml(m.item||"")}"></td>
      <td><input class="cell-input" data-ofield="especificacao" aria-label="Especificação${on}" value="${escapeHtml(m.especificacao||"")}"></td>
      <td><input class="cell-input" data-ofield="descricao" aria-label="Descrição${on}" value="${escapeHtml(m.descricao||"")}"></td>
      <td><input class="cell-input" data-ofield="material" aria-label="Material${on}" value="${escapeHtml(m.material||"")}"></td>
      <td class="num"><input class="cell-input num" data-ofield="qtd" aria-label="Qtd${on}" value="${fmtQtd(m.qtd)}"></td>
      <td class="num"><input class="cell-input num" data-ofield="massa" aria-label="Massa (kg)${on}" value="${fmt(m.massa,2)}"></td>
      <td><div class="cell-actions">
        <span data-odiff>${differs?ORIGEM_DIFF_TAG:""}</span>
        <button class="btn-icon" type="button" data-odel aria-label="Remover linha de origem ${oi+1}" title="Remover esta linha de origem"><span aria-hidden="true">🗑</span></button>
      </div></td>
    </tr>`;
  }).join("");

  return `<div class="origem-panel">${head}
    <div class="table-wrap"><table class="data-table origem-table"><thead><tr>
      <th title="Linha da planilha / do texto colado">Linha</th><th>Item</th><th>Especificação</th><th>Descrição</th><th>Material</th>
      <th class="num">Qtd</th><th class="num">Massa (kg)</th><th><span class="sr-only">Ações</span></th>
    </tr></thead><tbody>${rows}</tbody></table></div>
    <div class="origem-foot">
      <span class="origem-sum" data-origem-sum>${origemSumLabel(g)}</span>
      <button class="btn-secondary" type="button" data-origem-add>+ Adicionar item de origem</button>
    </div>
  </div>`;
}

// aviso de uma linha de origem que não bate mais com o grupo onde está
const ORIGEM_DIFF_TAG = `<span class="pill-tag warn" title="Especificação, descrição ou material diferentes do item agrupado — ao clicar em ↻ Reagrupar esta linha sai daqui e vai para o grupo que bater com ela (criando um novo, se preciso).">sai do grupo</span>`;

function origemSumLabel(g){
  const q = sumOrigem(g,"qtd"), m = sumOrigem(g,"massa");
  if(q==null) return "";
  return `Soma das linhas de origem: <b>${fmtQtd(q)}</b> un · <b>${fmt(m,2)}</b> kg`;
}

// recalcula o total do item agrupado a partir das linhas de origem e atualiza a linha da
// tabela (inputs de Qtd/Massa + coluna Interpretação) sem re-renderizar tudo, pra não perder
// o cursor de quem está digitando na janela.
function syncGroupFromOrigem(idx){
  const g = lastGrouped[idx];
  if(!g || !g.origem || !g.origem.length) return;
  g.qtd = sumOrigem(g,"qtd");
  g.massa = sumOrigem(g,"massa");
  const row = els.groupedTable.querySelector(`tr[data-idx="${idx}"]`);
  if(!row) return;
  const qi = row.querySelector('input[data-field="qtd"]');
  const mi = row.querySelector('input[data-field="massa"]');
  if(qi && document.activeElement!==qi) qi.value = fmtQtd(g.qtd);
  if(mi && document.activeElement!==mi) mi.value = fmt(g.massa,2);
  refreshRowInterpretation(idx);
  refreshRowExtra(idx);
  const sumEl = els.groupedTable.querySelector(`tr[data-origem-for="${idx}"] [data-origem-sum]`);
  if(sumEl) sumEl.innerHTML = origemSumLabel(g);
}

// redesenha só o conteúdo da janela de origem de um grupo (quando a lista de linhas muda:
// adicionar, remover, ou rateio do total digitado na linha agrupada)
function refreshOrigemPanel(idx){
  const cell = els.groupedTable.querySelector(`tr[data-origem-for="${idx}"] > td`);
  if(!cell) return;
  cell.innerHTML = renderOrigemPanel(lastGrouped[idx], idx);
}

// atualiza a coluna "Qtd final" de uma linha (e o resumo do extra no topo da seção) sem
// re-renderizar a tabela inteira, pra quem está digitando não perder o foco do campo.
function refreshRowExtra(idx){
  const g = lastGrouped[idx];
  if(!g) return;
  const cell = els.groupedTable.querySelector(`tr[data-idx="${idx}"] [data-extra-final]`);
  if(cell) cell.innerHTML = extraFinalHtml(g);
  updateExtraSummary();
}

// atualiza só a coluna "Interpretação" de uma linha, sem re-renderizar a tabela inteira —
// dá feedback imediato de como a edição está sendo lida, sem perder o foco/cursor do input.
function refreshRowInterpretation(idx){
  const g = lastGrouped[idx];
  if(!g) return;
  const row = els.groupedTable.querySelector(`tr[data-idx="${idx}"]`);
  if(!row) return;
  row.querySelector("[data-interpret]").innerHTML = interpretacaoHtml(classifyGroup(g));
}

// marca/desmarca o aviso "sai do grupo" de uma linha de origem, sem re-renderizar a janela
function refreshOrigemDiff(idx, oidx){
  const g = lastGrouped[idx];
  const m = g && g.origem ? g.origem[oidx] : null;
  if(!m) return;
  const cell = els.groupedTable.querySelector(`tr[data-origem-for="${idx}"] tr[data-oidx="${oidx}"] [data-odiff]`);
  if(!cell) return;
  const differs = normalizeText(m.especificacao)!==normalizeText(g.especificacao)
    || normalizeText(m.descricao)!==normalizeText(g.descricao)
    || normalizeMaterial(m.material)!==normalizeMaterial(g.material);
  cell.innerHTML = differs ? ORIGEM_DIFF_TAG : "";
}

els.groupedTable.addEventListener("input", (ev)=>{
  const oinput = ev.target.closest("input[data-ofield]");
  if(oinput){
    // edição de uma LINHA DE ORIGEM, dentro da janela
    const orow = oinput.closest("tr[data-oidx]");
    const idx = parseInt(orow.closest("tr[data-origem-for]").dataset.origemFor, 10);
    const oidx = parseInt(orow.dataset.oidx, 10);
    const g = lastGrouped[idx];
    const m = g && g.origem ? g.origem[oidx] : null;
    if(!m) return;
    const field = oinput.dataset.ofield;
    if(field==="qtd" || field==="massa"){
      const v = toNumBR(oinput.value);
      m[field] = isNaN(v) ? 0 : v;
      syncGroupFromOrigem(idx);
    } else {
      m[field] = oinput.value;
      refreshOrigemDiff(idx, oidx);
    }
    return;
  }

  const input = ev.target.closest("input[data-field]");
  if(!input) return;
  const row = input.closest("tr[data-idx]");
  const idx = parseInt(row.dataset.idx, 10);
  const g = lastGrouped[idx];
  if(!g) return;
  const field = input.dataset.field;
  if(field==="extraPct"){
    // o extra é do item agrupado, não das linhas de origem: não rateia nada, só muda a
    // quantidade final. As seções de corte só são refeitas no fim da digitação (change).
    const v = toNumBR(input.value);
    g.extraPct = isNaN(v) ? 0 : v;
    refreshRowExtra(idx);
    return;
  }
  if(field==="qtd" || field==="massa"){
    // o valor da linha agrupada é um TOTAL; o rateio entre as linhas de origem só acontece
    // quando a pessoa termina de digitar (evento change), pra não redistribuir a cada tecla
    g[field] = toNumBR(input.value);
    refreshRowExtra(idx);
  } else {
    // corrigir especificação/descrição/material do item agrupado corrige junto as linhas de
    // origem que ainda estavam com o valor antigo — as que a pessoa já tinha editado à mão
    // na janela (e por isso divergem) são deixadas em paz.
    const prev = g[field];
    g[field] = input.value;
    if(g.origem){
      for(const m of g.origem){
        if(normalizeText(m[field]) === normalizeText(prev)) m[field] = input.value;
      }
    }
    if(openOrigem.has(idx)) refreshOrigemPanel(idx);
  }
  refreshRowInterpretation(idx);
});

// Qtd/Massa digitadas na linha agrupada são um total: ao sair do campo, o valor é rateado
// entre as linhas de origem (proporcional ao que cada uma representava; com uma linha só, vai
// tudo pra ela), pra soma e total nunca ficarem em desacordo.
els.groupedTable.addEventListener("change", (ev)=>{
  const extraInput = ev.target.closest('input[data-field="extraPct"]');
  if(extraInput){
    // terminou de digitar o extra: normaliza o que ficou no campo e refaz a otimização de
    // corte com a quantidade nova (mais peças podem significar mais uma chapa/barra).
    const idx = parseInt(extraInput.closest("tr[data-idx]").dataset.idx, 10);
    const g = lastGrouped[idx];
    if(!g) return;
    extraInput.value = fmtPct(extraPctOf(g));
    refreshRowExtra(idx);
    renderCutSections();
    els.previewPanel.hidden = true;
    return;
  }
  const input = ev.target.closest('input[data-field="qtd"], input[data-field="massa"]');
  if(!input) return;
  const row = input.closest("tr[data-idx]");
  const idx = parseInt(row.dataset.idx, 10);
  const g = lastGrouped[idx];
  if(!g || !g.origem || !g.origem.length) return;
  if(applyTotalsToOrigem(g) && openOrigem.has(idx)) refreshOrigemPanel(idx);
});

function focarToggleOrigem(idx){
  const b = els.groupedTable.querySelector(`tr[data-idx="${idx}"] button[data-origem-toggle]`);
  if(b) b.focus();
}
els.groupedTable.addEventListener("click", (ev)=>{
  const toggle = ev.target.closest("button[data-origem-toggle]");
  if(toggle){
    const idx = parseInt(toggle.closest("tr[data-idx]").dataset.idx, 10);
    if(openOrigem.has(idx)) openOrigem.delete(idx); else openOrigem.add(idx);
    renderGroupedTable(lastGrouped);
    focarToggleOrigem(idx);   // a tabela é redesenhada: sem isto o foco do teclado caía no <body>
    return;
  }
  const close = ev.target.closest("button[data-origem-close]");
  if(close){
    const idxFechado = parseInt(close.closest("tr[data-origem-for]").dataset.origemFor, 10);
    openOrigem.delete(idxFechado);
    renderGroupedTable(lastGrouped);
    focarToggleOrigem(idxFechado);
    return;
  }
  const add = ev.target.closest("button[data-origem-add]");
  if(add){
    const idx = parseInt(add.closest("tr[data-origem-for]").dataset.origemFor, 10);
    const g = lastGrouped[idx];
    if(!g) return;
    const primeiro = !g.origem || !g.origem.length;
    if(!g.origem) g.origem = [];
    // a primeira linha de origem de um item criado à mão herda o total dele (senão o item
    // agrupado zeraria ao passar a somar as origens)
    g.origem.push({
      item:"", linha:undefined, fonte:undefined,
      especificacao:g.especificacao, descricao:g.descricao, material:g.material,
      qtd: primeiro ? (Number(g.qtd)||0) : 0,
      massa: primeiro ? (Number(g.massa)||0) : 0,
    });
    renderGroupedTable(lastGrouped);
    const inputs = els.groupedTable.querySelectorAll(`tr[data-origem-for="${idx}"] tr[data-oidx="${g.origem.length-1}"] input`);
    if(inputs[0]) inputs[0].focus();
    return;
  }
  const odel = ev.target.closest("button[data-odel]");
  if(odel){
    const idx = parseInt(odel.closest("tr[data-origem-for]").dataset.origemFor, 10);
    const oidx = parseInt(odel.closest("tr[data-oidx]").dataset.oidx, 10);
    const g = lastGrouped[idx];
    if(!g || !g.origem) return;
    g.origem.splice(oidx, 1);
    if(g.origem.length){ g.qtd = sumOrigem(g,"qtd"); g.massa = sumOrigem(g,"massa"); }
    renderGroupedTable(lastGrouped);
    return;
  }

  const btn = ev.target.closest("button[data-del]");
  if(!btn) return;
  const row = btn.closest("tr[data-idx]");
  const idx = parseInt(row.dataset.idx, 10);
  lastGrouped.splice(idx, 1);
  openOrigem.clear();
  renderGroupedTable(lastGrouped);
  renderSources();
});

els.groupedToggleBtn.addEventListener("click", ()=>{
  els.groupedBody.hidden = !els.groupedBody.hidden;
  els.groupedToggleBtn.textContent = els.groupedBody.hidden ? "▸ Expandir" : "▾ Minimizar";
});

// aspas também: o valor vai em atributo (value="…", title="…") e polegada se escreve com ";
// sem isto, "#1/4\" x 300" cortava o value do input no meio e o resto virava atributo solto
function escapeHtml(s){
  return String(s).replace(/&/g,"&amp;").replace(/</g,"&lt;").replace(/>/g,"&gt;")
    .replace(/"/g,"&quot;").replace(/'/g,"&#39;");
}

/* ---------------- seção de chapas ---------------- */
function renderChapasSection(grouped){
  els.chapasToggleAllBtn.textContent = "▾ Minimizar todas as espessuras";
  const buckets = new Map();
  const naoClassificadas = [];

  // agrupa só por espessura + material — chapa circular e retangular da mesma espessura
  // são a mesma chapa comercial, então entram no mesmo grupo/corte (cada peça carrega seu
  // próprio formato, então o desenho mostra retângulos e círculos juntos na mesma folha).
  grouped.forEach(g=>{
    const cls = classifyGroup(g);
    if(cls.tipo !== "chapa") return;
    if(!cls.ok){ naoClassificadas.push(g); return; }
    const key = `${fmt(cls.thickness,2)}|${g.material}`;
    if(!buckets.has(key)){
      buckets.set(key, {thickness:cls.thickness, material:g.material, pieces:[], massaTotal:0, fracLabel:null, hasCircular:false, hasRect:false, especOriginal:null});
    }
    const b = buckets.get(key);
    b.massaTotal += g.massa;
    if(!b.fracLabel && cls.fracLabel) b.fracLabel = cls.fracLabel;
    // especificação original (ex: "Chapa de Aço") — usada como "título" curto nas planilhas
    // que separam título de especificação/spec detalhada
    if(!b.especOriginal) b.especOriginal = g.especificacao;
    if(cls.circular){
      b.hasCircular = true;
      b.pieces.push({w:cls.diametro, h:cls.diametro, qty:g.qtd, label:"Ø"+fmt(cls.diametro,0), diam:cls.diametro, circular:true});
    } else {
      b.hasRect = true;
      b.pieces.push({w:cls.width, h:cls.height, qty:g.qtd, label:`${fmt(cls.width,0)}×${fmt(cls.height,0)}`, circular:false,
                     areaReal: cls.areaRealM2 > 0 ? cls.areaRealM2*1e6 : null});
    }
  });

  els.chapaGroups.innerHTML = "";
  chapasHasData = buckets.size>0 || naoClassificadas.length>0;
  lastChapaResults = [];
  if(!chapasHasData) return;

  let i = 0;
  for(const [key, b] of buckets){
    els.chapaGroups.appendChild(buildChapaGroupCard(b, i));
    i++;
  }
  if(naoClassificadas.length){
    const div = document.createElement("div");
    div.className = "group-card";
    div.innerHTML = `<h3>Chapas não interpretadas (${naoClassificadas.length})</h3>
      <div class="group-meta">A descrição não seguiu o padrão esperado (espessura entre parênteses + duas dimensões, ou Ø para chapa circular). Ajuste a descrição na planilha e cole novamente para entrar na otimização de corte — até lá, este item é exportado como item avulso ("Outro"), com a quantidade certa mas sem área calculada.</div>
      <div class="table-wrap"><table class="data-table"><tbody>
      ${naoClassificadas.map(g=>`<tr><td>${escapeHtml(g.especificacao)}</td><td>${escapeHtml(g.descricao)}</td><td>${escapeHtml(g.material)}</td><td class="num">${fmt(g.qtd,0)}</td></tr>`).join("")}
      </tbody></table></div>`;
    els.chapaGroups.appendChild(div);
  }
}

function buildChapaGroupCard(b, idx){
  const div = document.createElement("div");
  div.className = "group-card";
  const totalQty = b.pieces.reduce((s,p)=>s+p.qty,0);
  const shapeLabel = (b.hasCircular && b.hasRect) ? "chapas retangulares e circulares"
    : b.hasCircular ? "chapas circulares" : "chapas retangulares";

  const optionsHtml = CHAPAS_COMERCIAIS.map((c,ci)=>`<option value="${ci}">${c.label}</option>`).join("");

  div.innerHTML = `
    <div class="group-card-header">
      <h3>Espessura ${fmt(b.thickness,2)} mm — ${escapeHtml(b.material)}</h3>
      <button class="btn-toggle" type="button" data-chapa-toggle="${idx}">▾ Minimizar</button>
    </div>
    <div data-chapa-body="${idx}">
      <div class="group-meta">${totalQty} peça(s), ${b.pieces.length} tamanho(s) distinto(s) de ${shapeLabel}</div>
      <div class="group-controls">
        <div>
          <label for="chapaSel${idx}">Chapa comercial</label><br>
          <select id="chapaSel${idx}" data-chapa-sel="${idx}">${optionsHtml}</select>
        </div>
        <div>
          <label for="chapaKerf${idx}">Perda de corte (mm)</label><br>
          <input type="number" id="chapaKerf${idx}" data-chapa-kerf="${idx}" value="3" min="0" step="0.5" style="width:56px;">
        </div>
      </div>
      <div class="result-summary" data-chapa-summary="${idx}"></div>
      <div class="sheets-wrap" data-chapa-sheets="${idx}"></div>
    </div>
  `;

  const sel = div.querySelector(`[data-chapa-sel="${idx}"]`);
  const kerfInput = div.querySelector(`[data-chapa-kerf="${idx}"]`);
  const recompute = ()=> computeChapaGroup(b, idx, div);
  sel.addEventListener("change", recompute);
  kerfInput.addEventListener("input", recompute);
  // calculado na hora (não em setTimeout) — o botão "Pré-visualizar"/"Reagrupar" pode ser
  // clicado logo em seguida e precisa encontrar lastChapaResults/lastBarraResults já prontos.
  recompute();

  const toggleBtn = div.querySelector(`[data-chapa-toggle="${idx}"]`);
  const bodyEl = div.querySelector(`[data-chapa-body="${idx}"]`);
  toggleBtn.addEventListener("click", ()=>{
    bodyEl.hidden = !bodyEl.hidden;
    toggleBtn.textContent = bodyEl.hidden ? "▸ Expandir" : "▾ Minimizar";
  });
  return div;
}

function computeChapaGroup(b, idx, container){
  const sel = container.querySelector(`[data-chapa-sel="${idx}"]`);
  const kerfInput = container.querySelector(`[data-chapa-kerf="${idx}"]`);
  const comercial = CHAPAS_COMERCIAIS[Number(sel.value)];
  const kerf = parseFloat(kerfInput.value) || 0;

  const result = nestPlates(b.pieces, comercial.w, comercial.h, kerf);

  const summaryEl = container.querySelector(`[data-chapa-summary="${idx}"]`);
  summaryEl.innerHTML = `
    <div class="result-stat"><div class="n">${result.count}</div><div class="lbl">chapa(s) comercial(is)</div></div>
    <div class="result-stat"><div class="n">${(result.utilization*100).toFixed(0)}%</div><div class="lbl">aproveitamento</div></div>
    <div class="result-stat"><div class="n">${comercial.label}</div><div class="lbl">tamanho escolhido</div></div>
  `;

  const sheetsEl = container.querySelector(`[data-chapa-sheets="${idx}"]`);
  sheetsEl.innerHTML = "";
  result.sheets.forEach((sh,si)=>{
    const fig = document.createElement("div");
    fig.className = "sheet-fig";
    const svg = renderSheetSvg(sh, comercial.w, comercial.h);
    fig.innerHTML = `<div class="sheet-label">Chapa ${si+1} de ${result.count} — ${comercial.label} (${sh.placements.length} peça(s))</div>${svg}`;
    sheetsEl.appendChild(fig);
  });

  const totalPecas = b.pieces.reduce((s,p)=>s+p.qty,0);
  // área real das peças (não da chapa comercial) — usada no resumo em m²
  const areaMm2 = b.pieces.reduce((s,p)=> s + (p.areaReal || (p.circular ? Math.PI*Math.pow(p.diam/2,2) : p.w*p.h)) * p.qty, 0);
  lastChapaResults[idx] = {
    thickness:b.thickness, material:b.material, circular:b.hasCircular && !b.hasRect, fracLabel:b.fracLabel,
    comercialLabel:comercial.label, count:result.count, utilization:result.utilization,
    pecas:totalPecas, massaTotal:b.massaTotal, areaM2: areaMm2/1e6, especOriginal:b.especOriginal,
  };
}

/* ---------------- seção de barras / tubos ---------------- */
// Peças de corte de um grupo de barra. O grupo junta linhas com a mesma especificação, mas
// cada linha pode trazer o SEU comprimento (cut list do SOLIDWORKS: 24 cantoneiras "L3\" x
// 3/16\"" de 4 comprimentos diferentes; lista com "Comprimento unitário"). O corte precisa de
// cada comprimento com a sua quantidade — a média daria o mesmo total em metros, mas outro plano
// de corte. Sem comprimento por linha, vale o do grupo. O extra (%) vai na peça mais longa.
function pecasDeCorteDoGrupo(g, cls){
  const origem = (g.origem || []).filter(o => !o.secao);
  const comL = origem.filter(o => o.medidas && o.medidas.comprimento > 0 && (Number(o.qtd)||0) > 0);
  const umaSo = [{len:cls.length, qty:g.qtd, label:fmt(cls.length,0), continuo:cls.continuo}];
  if(cls.continuo || !comL.length || comL.length !== origem.length) return umaSo;
  const porL = new Map();
  for(const o of comL){
    const L = Math.round(o.medidas.comprimento*1000*10)/10;
    porL.set(L, (porL.get(L)||0) + Number(o.qtd));
  }
  if(porL.size < 2) return umaSo;
  const pecas = [...porL].sort((a,b) => b[0]-a[0]).map(([L, q]) => ({len:L, qty:q, label:fmt(L,0), continuo:false}));
  const extra = (Number(g.qtd)||0) - pecas.reduce((s,p) => s + p.qty, 0);
  if(extra > 0) pecas[0].qty += extra;
  return pecas;
}
function renderBarrasSection(grouped){
  els.barrasToggleAllBtn.textContent = "▾ Minimizar todos os perfis";
  const buckets = new Map();
  const naoClassificadas = [];

  grouped.forEach(g=>{
    const cls = classifyGroup(g);
    if(cls.tipo !== "barra") return;
    if(!cls.ok){ naoClassificadas.push(g); return; }
    const key = `${cls.identidade}|${g.material}`;
    if(!buckets.has(key)){
      buckets.set(key, {identidade:cls.identidade, material:g.material, pieces:[], massaTotal:0, especOriginal:null});
    }
    const b = buckets.get(key);
    b.massaTotal += g.massa;
    // especificação original (ex: "Tubo", "Perfil Estrutural", "Cantoneira") — usada como
    // "título" curto nas planilhas que separam título de especificação/spec detalhada
    if(!b.especOriginal) b.especOriginal = g.especificacao;
    for(const pc of pecasDeCorteDoGrupo(g, cls)) b.pieces.push(pc);
  });

  els.barraGroups.innerHTML = "";
  barrasHasData = buckets.size>0 || naoClassificadas.length>0;
  lastBarraResults = [];
  if(!barrasHasData) return;

  let i = 0;
  for(const [key, b] of buckets){
    els.barraGroups.appendChild(buildBarraGroupCard(b, i));
    i++;
  }
  if(naoClassificadas.length){
    const div = document.createElement("div");
    div.className = "group-card";
    div.innerHTML = `<h3>Perfis/tubos não interpretados (${naoClassificadas.length})</h3>
      <div class="group-meta">Não foi possível identificar o comprimento de corte na descrição. Ajuste a descrição na planilha e cole novamente para entrar na otimização de corte — até lá, este item é exportado como item avulso ("Outro"), com a quantidade certa mas sem comprimento calculado.</div>
      <div class="table-wrap"><table class="data-table"><tbody>
      ${naoClassificadas.map(g=>`<tr><td>${escapeHtml(g.especificacao)}</td><td>${escapeHtml(g.descricao)}</td><td>${escapeHtml(g.material)}</td><td class="num">${fmt(g.qtd,0)}</td></tr>`).join("")}
      </tbody></table></div>`;
    els.barraGroups.appendChild(div);
  }
}

function buildBarraGroupCard(b, idx){
  const div = document.createElement("div");
  div.className = "group-card";
  const totalQty = b.pieces.reduce((s,p)=>s+p.qty,0);
  // por padrão, todos os comprimentos comerciais ficam habilitados — permite fechar a
  // última barra num tamanho menor em vez de desperdiçar quase uma barra inteira maior.
  const checksHtml = BARRAS_COMERCIAIS.map((c,ci)=>
    `<label style="font-weight:400; text-transform:none; letter-spacing:0; font-size:13px; display:inline-flex; align-items:center; gap:4px; margin-right:12px; min-height:24px;">
      <input type="checkbox" data-barra-size="${idx}" value="${ci}" checked> ${c.label}
    </label>`).join("");

  div.innerHTML = `
    <div class="group-card-header">
      <h3>${escapeHtml(b.identidade)} — ${escapeHtml(b.material)}</h3>
      <button class="btn-toggle" type="button" data-barra-toggle="${idx}">▾ Minimizar</button>
    </div>
    <div data-barra-body="${idx}">
      <div class="group-meta">${totalQty} peça(s), ${b.pieces.length} comprimento(s) distinto(s)</div>
      <div class="group-controls">
        <div>
          <span class="rotulo" id="barraTam${idx}">Barras comerciais permitidas</span><br>
          <div role="group" aria-labelledby="barraTam${idx}" style="display:inline">${checksHtml}</div>
        </div>
        <div>
          <label for="barraKerf${idx}">Perda de corte (mm)</label><br>
          <input type="number" id="barraKerf${idx}" data-barra-kerf="${idx}" value="3" min="0" step="0.5" style="width:56px;">
        </div>
      </div>
      <div class="result-summary" data-barra-summary="${idx}"></div>
      <div class="bars-wrap" data-barra-bars="${idx}"></div>
    </div>
  `;

  const sizeChecks = [...div.querySelectorAll(`[data-barra-size="${idx}"]`)];
  const kerfInput = div.querySelector(`[data-barra-kerf="${idx}"]`);
  const recompute = ()=> computeBarraGroup(b, idx, div);
  sizeChecks.forEach(chk=> chk.addEventListener("change", recompute));
  kerfInput.addEventListener("input", recompute);
  // calculado na hora (não em setTimeout) — o botão "Pré-visualizar"/"Reagrupar" pode ser
  // clicado logo em seguida e precisa encontrar lastChapaResults/lastBarraResults já prontos.
  recompute();

  const toggleBtn = div.querySelector(`[data-barra-toggle="${idx}"]`);
  const bodyEl = div.querySelector(`[data-barra-body="${idx}"]`);
  toggleBtn.addEventListener("click", ()=>{
    bodyEl.hidden = !bodyEl.hidden;
    toggleBtn.textContent = bodyEl.hidden ? "▸ Expandir" : "▾ Minimizar";
  });
  return div;
}

function computeBarraGroup(b, idx, container){
  const sizeChecks = [...container.querySelectorAll(`[data-barra-size="${idx}"]`)];
  const kerfInput = container.querySelector(`[data-barra-kerf="${idx}"]`);
  let checked = sizeChecks.filter(c=>c.checked).map(c=>BARRAS_COMERCIAIS[Number(c.value)]);
  if(!checked.length){ checked = BARRAS_COMERCIAIS; sizeChecks.forEach(c=>c.checked=true); }
  const kerf = parseFloat(kerfInput.value) || 0;

  // metragem corrida (comprimento total escrito): barras inteiras do maior tamanho marcado e
  // a sobra como uma peça — a sobra ainda escolhe o melhor tamanho (6 m em vez de 12 m).
  // A barra "inteira" desconta a perda de corte, senão ela não caberia na própria barra.
  const maior = Math.max(...checked.map(c => c.len));
  const pecas = [];
  for(const p of b.pieces){
    if(!p.continuo){ pecas.push(p); continue; }
    const util = Math.max(1, maior - kerf);
    const total = p.len * p.qty;
    const inteiras = Math.floor(total / util + 1e-9);
    const sobra = total - inteiras*util;
    if(inteiras) pecas.push({len:util, qty:inteiras, label:"barra inteira"});
    if(sobra > 0.5) pecas.push({len:sobra, qty:1, label:fmt(sobra,0)});
  }
  const result = cutStock1DMulti(pecas, checked, kerf);

  // resume os tamanhos comerciais realmente usados, ex: "7× 12 m + 1× 6 m"
  const counts = new Map();
  result.bars.forEach(bar=> counts.set(bar.barLabel, (counts.get(bar.barLabel)||0)+1));
  const comercialSummary = [...counts.entries()].map(([label,n])=>`${n}× ${label}`).join(" + ");

  const summaryEl = container.querySelector(`[data-barra-summary="${idx}"]`);
  summaryEl.innerHTML = `
    <div class="result-stat"><div class="n">${result.count}</div><div class="lbl">barra(s) comercial(is)</div></div>
    <div class="result-stat"><div class="n">${(result.utilization*100).toFixed(0)}%</div><div class="lbl">aproveitamento</div></div>
    <div class="result-stat"><div class="n">${comercialSummary}</div><div class="lbl">combinação usada</div></div>
  `;

  const barsEl = container.querySelector(`[data-barra-bars="${idx}"]`);
  barsEl.innerHTML = "";
  result.bars.forEach((bar,bi)=>{
    const fig = document.createElement("div");
    fig.className = "bar-fig";
    const overflow = bar.cuts.some(c=>c.overflow);
    fig.innerHTML = `<div class="bar-label">Barra ${bi+1} de ${result.count} — ${bar.barLabel} (${bar.cuts.length} corte(s))${overflow ? ' <span class="pill-tag warn">peça maior que a barra!</span>' : ""}</div>${renderBarSvg(bar, bar.barLen)}`;
    barsEl.appendChild(fig);
  });

  const totalPecas = b.pieces.reduce((s,p)=>s+p.qty,0);
  // comprimento real das peças (não das barras comerciais) — usado no resumo em m
  const lengthMm = b.pieces.reduce((s,p)=> s + p.len*p.qty, 0);
  lastBarraResults[idx] = {
    identidade:b.identidade, material:b.material,
    comercialLabel:comercialSummary, count:result.count, utilization:result.utilization,
    pecas:totalPecas, massaTotal:b.massaTotal, lengthM: lengthMm/1000, especOriginal:b.especOriginal,
  };
}
