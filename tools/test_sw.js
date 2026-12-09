/*
 * Teste da leitura do SOLIDWORKS e da escolha de colunas do Excel, sem SOLIDWORKS: um auxiliar
 * FALSO (servidor HTTP em 127.0.0.1:47321, a mesma porta do lista-corte-sw.exe) responde à página
 * com uma tabela no formato que o auxiliar de verdade devolve (sw/tabela.py).
 *
 * Confere: auxiliar ausente (link de download), auxiliar antigo (botão de atualizar), leitura com
 * TitlePT/SpecPT preferidos, LENGTH (mm) e Mass (kg) entendidos, item sem datacard não some,
 * seletor de colunas (prévia e arquivo sem as colunas desmarcadas; escolha guardada) e formatos de
 * modelo com colunas fixas.
 *
 * Uso: node tools/test_sw.js
 */
const { spawn } = require("child_process");
const http = require("http");
const fs = require("fs"), os = require("os"), path = require("path");

const RAIZ = path.join(__dirname, "..");
const NAVEGADOR = ["C:/Program Files/Google/Chrome/Application/chrome.exe",
  "C:/Program Files (x86)/Google/Chrome/Application/chrome.exe",
  "C:/Program Files (x86)/Microsoft/Edge/Application/msedge.exe",
  "C:/Program Files/Microsoft/Edge/Application/msedge.exe"].find(p => fs.existsSync(p));
const esperar = ms => new Promise(r => setTimeout(r, ms));

// tabela como o auxiliar devolve (peça soldada com cut list + peça comum), nomes fictícios
const CAB = ["Item", "Qtd.", "Part Number", "Configuração", "Cut list", "Origem", "Title", "TitlePT", "Spec", "SpecPT",
  "MATERIAL", "MaterialPT", "LENGTH (mm)", "Mass (kg)", "ANGLE1", "UNIT_OF_MEASURE", "Denominação", "Description", "Dimensões", "Peça · Title"];
const TABELA = [CAB,
  ["1", 2, "SKID-SOLDADO", "Default", "Item1", "Cut list", "Structural Profile", "Perfil Estrutural", "W200 x 22,5 x 2603mm", "W200 x 22,5 x 2603mm",
    "ASTM A572 Gr.50", "ASTM A572 Gr.50", "2603", "58.567", "0°", "LENGTH", "", "", "W200 x 22,5", "SKID"],
  ["2", 1, "SKID-SOLDADO", "Default", "Item2", "Cut list", "Structural Profile", "Perfil Estrutural", "W200 x 22,5 x 850mm", "W200 x 22,5 x 850mm",
    "ASTM A572 Gr.50", "", "850", "19.125", "0°", "LENGTH", "", "", "", "SKID"],
  ["3", 1, "SKID-SOLDADO", "Default", "Item3", "Cut list", "", "", "", "", "Material <not specified>", "", "2603", "", "-", "LENGTH", "BARRA RED. LAM. Ø1\"", "", "", "SKID"],
  ["4", 1, "SKID-SOLDADO", "Default", "Item4", "Cut list", "", "", "", "", "Material <not specified>", "", "", "", "", "", "", "", "", "SKID"],
  ["5", 4, "PARAFUSO-M16", "Default", "", "Peça", "Bolt", "Parafuso sextavado", "M16 x 60", "M16 x 60 ISO 4017", "Aço carbono", "Aço carbono", "", "0.12", "", "", "", "Hexagon head bolt, ISO 4017, Carbon steel", "M16", "SKID"],
  ["7", 3, "BASE-SOLDADA", "Default", "Item2", "Cut list", "Angle", "Cantoneira abas iguais", "L3\" x 3/16\"", "L3\" x 3/16\"",
    "ASTM A36", "ASTM A36", "790", "4.1", "", "", "", "", "", "SKID"],
  ["8", 1, "BASE-SOLDADA", "Default", "Item3", "Cut list", "Angle", "Cantoneira abas iguais", "L3\" x 3/16\"", "L3\" x 3/16\"",
    "ASTM A36", "ASTM A36", "1200", "6.2", "", "", "", "", "", "SKID"],
  ["6", 2, "BASE-SOLDADA", "Default", "Item1", "Cut list", "Plate", "Chapa da base", "#3/8\" ( 9.5 mm) x 1115 x 182 mm", "#3/8\" ( 9.5 mm) x 1115 x 182 mm",
    "ASTM A131 Gr AH36", "ASTM A131 Gr AH36", "", "6.668", "", "", "", "", "", "SKID"]
];

let modo = "normal";      // normal | antigo
function auxiliarFalso() {
  const jobs = {};
  return http.createServer((req, res) => {
    const json = (d, c = 200) => {
      res.writeHead(c, { "Content-Type": "application/json", "Access-Control-Allow-Origin": req.headers.origin || "*",
        "Access-Control-Allow-Headers": "Content-Type", "Access-Control-Allow-Private-Network": "true" });
      res.end(JSON.stringify(d));
    };
    if (req.method === "OPTIONS") return json({}, 204);
    if (req.url === "/status") return json({ app: "lista-corte-sw", versao: modo === "antigo" ? "0.9.0" : "1.0.0",
      protocolo: modo === "antigo" ? 0 : 1, atualizacao: { disponivel: false } });
    if (req.url === "/escolher") return json({ caminhos: ["C:\\projetos\\SKID.SLDASM"] });
    if (req.url === "/ler") { jobs.a = { n: 0 }; return json({ job: "a" }); }
    if (req.url === "/job/a") {
      jobs.a.n++;
      if (jobs.a.n < 2) return json({ estado: "lendo", msg: "SKID.SLDASM — componente 1 de 2", progresso: 0.5 });
      return json({ estado: "ok", listas: [{ fonte: "SKID.SLDASM", tabela: TABELA, avisos: [] }] });
    }
    json({ erro: "não encontrado" }, 404);
  });
}

(async () => {
  const perfil = fs.mkdtempSync(path.join(os.tmpdir(), "p9sw-"));
  const nav = spawn(NAVEGADOR, ["--headless=new", "--disable-gpu", "--allow-file-access-from-files",
    "--remote-debugging-port=9345", `--user-data-dir=${perfil}`, "about:blank"], { stdio: "ignore" });
  let alvo = null;
  for (let i = 0; i < 40 && !alvo; i++) {
    await esperar(250);
    try { alvo = (await (await fetch("http://127.0.0.1:9345/json/list")).json()).find(t => t.type === "page"); } catch (e) { /* subindo */ }
  }
  const ws = new WebSocket(alvo.webSocketDebuggerUrl);
  await new Promise(r => ws.addEventListener("open", r));
  let id = 0; const pend = new Map(); const logs = [];
  ws.addEventListener("message", ev => {
    const m = JSON.parse(ev.data);
    if (m.id && pend.has(m.id)) { pend.get(m.id)(m); pend.delete(m.id); }
    if (m.method === "Runtime.exceptionThrown") logs.push(String((m.params.exceptionDetails.exception || {}).description).split("\n")[0]);
  });
  const send = (metodo, params = {}) => new Promise(res => { const i = ++id; pend.set(i, res); ws.send(JSON.stringify({ id: i, method: metodo, params })); });
  const rodar = async expr => {
    const r = await send("Runtime.evaluate", { expression: expr, returnByValue: true, awaitPromise: true });
    if (r.result.exceptionDetails) throw new Error(String((r.result.exceptionDetails.exception || {}).description).split("\n")[0]);
    return r.result.result.value;
  };
  await send("Runtime.enable"); await send("Page.enable");
  await send("Page.navigate", { url: encodeURI("file:///" + RAIZ.replace(/\\/g, "/") + "/index.html") });
  await esperar(1500);

  const ok = [], falhas = [];
  const passo = async (oque, fn) => {
    try { const r = await fn(); if (r === false) falhas.push(oque); else ok.push(oque); }
    catch (e) { falhas.push(oque + " — " + String(e.message).split("\n")[0]); }
  };
  const clicarSW = async () => { await rodar(`lerDoSolidWorks()`); await esperar(300); };
  const painel = () => rodar(`els.swPanel.hidden ? "" : els.swPanel.innerText`);

  // 1. sem auxiliar aberto
  await passo("sem auxiliar: botão 'Baixar o programa auxiliar' com o .exe e a explicação do porquê", async () => {
    await clicarSW();
    const txt = await painel();
    const link = await rodar(`(els.swPanel.querySelector('a[data-sw="baixar"]')||{}).href || ""`);
    return /Baixar o programa auxiliar/.test(txt) && /não tem acesso aos arquivos do SOLIDWORKS/.test(txt)
      && /releases\/latest\/download\/lista-corte-sw\.exe$/.test(link);
  });
  await passo("link fixo de download do auxiliar na seção 1", async () =>
    /lista-corte-sw\.exe$/.test(await rodar(`(document.querySelector(".sw-dica a")||{}).href || ""`)));

  const srv = auxiliarFalso();
  try { await new Promise((r, e) => { srv.once("error", e); srv.listen(47321, "127.0.0.1", r); }); }
  catch (e) {
    console.log("A porta 47321 está ocupada: feche o lista-corte-sw (o auxiliar de verdade) antes de rodar este teste.");
    ws.close(); nav.kill(); process.exit(2);
  }

  // 2. o programa abre depois do aviso: a página percebe sozinha e continua (aqui ele é antigo)
  modo = "antigo";
  await passo("programa aberto depois do aviso: a página continua sozinha (sem clicar de novo)", async () => {
    for (let i = 0; i < 20 && !/antigo/.test(await painel()); i++) await esperar(300);
    return /antigo/.test(await painel());
  });
  await passo("auxiliar antigo: pede atualização (botão Atualizar auxiliar)", async () => {
    await clicarSW();
    return /antigo/.test(await painel()) && await rodar(`!!els.swPanel.querySelector('button[data-sw="atualizar"]')`);
  });
  modo = "normal";

  // 3. leitura
  await passo("leitura: 8 linhas da montagem entram na consolidação", async () => {
    await clicarSW();
    await esperar(1500);
    const n = await rodar(`lastGrouped.reduce((s,g)=>s+(g.origem||[]).length,0)`);
    if (n !== 8) throw new Error(`${n} linhas`);
    return /Lido do SOLIDWORKS/.test(await painel());
  });
  const grupos = async () => JSON.parse(await rodar(`JSON.stringify(lastGrouped.map(g => {
    const c = classifyGroup(g);
    return {esp:g.especificacao, desc:g.descricao, mat:g.material, qtd:g.qtd, massa:g.massa, tipo:c.tipo, ok:c.ok, L:c.length};
  }))`));
  await passo("depois da leitura: o painel mostra todas as propriedades para escolher e a exportação vai para o padrão do documento", async () => {
    const n = await rodar(`document.querySelectorAll("#swColunas input[data-coluna]").length`);
    const fmt = await rodar(`els.exportFormatSel.value`);
    if (n !== CAB.length) throw new Error(n + " caixas no painel; formato " + fmt);
    return fmt === "original" && await rodar(`!!document.querySelector('#swColunas input[data-coluna="peca title"]')`);
  });
  await passo("desmarcar no painel tira a coluna do arquivo e acompanha a seção 6", async () => {
    await rodar(`{ const cb = document.querySelector('#swColunas input[data-coluna="peca title"]'); cb.checked = false; cb.dispatchEvent(new Event("change", {bubbles:true})); } true`);
    const h = await rodar(`abasDoPadraoOriginal().map(filtrarColunasDaAba)[0].headers`);
    const s6 = await rodar(`document.querySelector('#colunasLista input[data-coluna="peca title"]').checked`);
    const painel = await rodar(`document.querySelector('#swColunas input[data-coluna="peca title"]').checked`);
    await rodar(`{ const c2 = document.querySelector('#swColunas input[data-coluna="peca title"]'); c2.checked = true; c2.dispatchEvent(new Event("change", {bubbles:true})); } true`);
    return !h.includes("Peça · Title") && s6 === false && painel === false;
  });
  await passo("TitlePT/SpecPT preferidos: 'Perfil Estrutural' vira barra com L = 2603 mm (LENGTH em mm)", async () => {
    const g = (await grupos()).find(g => g.esp === "Perfil Estrutural" && /2603/.test(g.desc));
    if (!g) throw new Error("perfil não achado");
    if (g.tipo !== "barra" || !g.ok || Math.abs(g.L - 2603) > 0.5) throw new Error(JSON.stringify(g));
    return Math.abs(g.massa - 2 * 58.567) < 0.01 && g.qtd === 2 && g.mat === "ASTM A572 Gr.50";
  });
  await passo("Dimensões vazia não apaga a medida da chapa: SpecPT vira o detalhe (9,5 x 1115 x 182)", async () => {
    const g = (await grupos()).find(g => g.esp === "Chapa da base");
    if (!g) throw new Error("chapa não achada");
    return g.tipo === "chapa" && g.ok && /1115 x 182/.test(g.desc);
  });
  await passo("Description em inglês não vira o detalhe do parafuso (fica o SpecPT)", async () => {
    const g = (await grupos()).find(g => g.esp === "Parafuso sextavado");
    return g && /^M16 x 60 ISO 4017/.test(g.desc) && !/Hexagon/.test(g.desc);
  });
  await passo("cantoneiras iguais de comprimentos diferentes: 1 item na lista, mas o corte recebe 3×790 + 1×1200", async () => {
    const r = JSON.parse(await rodar(`JSON.stringify((() => {
      const g = lastGrouped.find(g => g.especificacao === "Cantoneira abas iguais");
      return {qtd: g.qtd, pecas: pecasDeCorteDoGrupo(g, classifyGroup(g)).map(p => [p.len, p.qty])};
    })())`));
    if (JSON.stringify(r.pecas) !== JSON.stringify([[1200, 1], [790, 3]])) throw new Error(JSON.stringify(r));
    return r.qtd === 4;
  });
  await passo("MaterialPT vazio cai para MATERIAL; 'Material <not specified>' não vira material", async () => {
    const gs = await grupos();
    const g2 = gs.find(g => /850/.test(g.desc));
    const g3 = gs.find(g => /BARRA RED/i.test(g.esp));
    return g2 && g2.mat === "ASTM A572 Gr.50" && g3 && g3.mat === "";
  });
  await passo("sem Title/Spec: usa Denominação (barra Ø1\" com L 2603) e, sem nada, item da cut list + peça (sem medida inventada)", async () => {
    const gs = await grupos();
    const g3 = gs.find(g => /BARRA RED/i.test(g.esp));
    // sem datacard: tipo = item da cut list, detalhe = peça; nada de medida tirada do nome
    const g4 = gs.find(g => g.esp === "Item4");
    return g3 && g3.tipo === "barra" && Math.abs(g3.L - 2603) < 0.5 && g4 && g4.desc === "SKID-SOLDADO" && g4.tipo === "outro";
  });

  // 4. colunas do Excel
  await passo("seletor de colunas aparece no formato 'Mesmo padrão do documento' com as 17 colunas", async () => {
    await rodar(`els.exportFormatSel.value = "original"; els.exportFormatSel.dispatchEvent(new Event("change")); true`);
    const n = await rodar(`els.colunasWrap.hidden ? -1 : els.colunasLista.querySelectorAll("input").length`);
    if (n !== CAB.length) throw new Error(`${n} colunas`);
    return true;
  });
  await passo("desmarcar ANGLE1 e UNIT_OF_MEASURE: somem da prévia e do arquivo, as outras ficam", async () => {
    await rodar(`for(const t of ["angle1","unit of measure"]){
      const cb = els.colunasLista.querySelector('input[data-coluna="'+t+'"]'); cb.checked = false;
      cb.dispatchEvent(new Event("change", {bubbles:true})); } true`);
    await rodar(`els.previewBtn.click(); true`);
    const prev = await rodar(`[...els.previewBody.querySelectorAll("thead th")].map(th=>th.textContent.trim())`);
    const abas = await rodar(`JSON.stringify(abasDoPadraoOriginal().map(filtrarColunasDaAba).map(a=>a.headers))`);
    const h = JSON.parse(abas)[0];
    if (prev.includes("ANGLE1") || h.includes("ANGLE1") || h.includes("UNIT_OF_MEASURE")) throw new Error(h.join("|"));
    return h.length === CAB.length - 2 && h.includes("TitlePT") && prev.includes("TitlePT");
  });
  await passo("linha do arquivo continua alinhada com o cabeçalho depois de tirar colunas", async () => {
    const a = JSON.parse(await rodar(`JSON.stringify(abasDoPadraoOriginal().map(filtrarColunasDaAba)[0])`));
    const iLen = a.headers.indexOf("LENGTH (mm)"), iPT = a.headers.indexOf("TitlePT");
    const linha = a.rows.find(r => String(r[iLen]) === "2603" && r[iPT] === "Perfil Estrutural");
    return !!linha && a.rows.every(r => r.length === a.headers.length);
  });
  await passo("a escolha fica guardada no navegador (localStorage)", async () => {
    const s = await rodar(`localStorage.getItem("listaCorteColunasOcultas")`);
    return /angle1/.test(s) && /unit of measure/.test(s);
  });
  await passo("Excel simples também filtra (desmarcar Massa)", async () => {
    await rodar(`els.exportFormatSel.value = "simples"; els.exportFormatSel.dispatchEvent(new Event("change")); true`);
    await rodar(`const cb = els.colunasLista.querySelector('input[data-coluna="massa"]'); cb.checked=false; cb.dispatchEvent(new Event("change",{bubbles:true})); true`);
    const h = await rodar(`planoDeExportacao(els.exportContentSel.value, "simples")[0].headers`);
    return !h.some(x => /^Massa/.test(x)) && h.includes("Material");
  });
  await passo("formato de modelo (Lista Preliminar): seletor some e aviso de colunas fixas aparece", async () => {
    await rodar(`els.exportFormatSel.value = "lista"; els.exportFormatSel.dispatchEvent(new Event("change")); true`);
    return await rodar(`els.colunasWrap.hidden && !els.colunasFixasAviso.hidden`);
  });
  await passo("Marcar todas devolve todas as colunas", async () => {
    await rodar(`els.exportFormatSel.value = "original"; els.exportFormatSel.dispatchEvent(new Event("change")); els.colunasTodasBtn.click(); true`);
    return await rodar(`abasDoPadraoOriginal().map(filtrarColunasDaAba)[0].headers.length`) === CAB.length;
  });
  await passo("sem erro de JavaScript na página", () => logs.length === 0 || (() => { throw new Error(logs.join(" | ")); })());

  srv.close(); ws.close(); nav.kill();
  for (const o of ok) console.log("  ok    " + o);
  for (const f of falhas) console.log("  FALHA " + f);
  console.log(`\n${ok.length} ok, ${falhas.length} falha(s)`);
  process.exit(falhas.length ? 1 : 0);
})();
