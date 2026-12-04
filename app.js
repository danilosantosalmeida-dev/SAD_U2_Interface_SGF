/* =====================================================================
   Interface do SGF — SAD U2
   Dupla: Danilo Santos Almeida e Douglas Vitório Rufino dos Santos

   Tudo é calculado aqui, no navegador, a partir do texto CSV da base
   (dados/base_comum_tratada.csv, embutido em dados/dados.js).
   ===================================================================== */
"use strict";

/* ---------------------------------------------------------------------
   PARÂMETROS DO EXPERIMENTO (iguais ao roteiro do laboratório KNN)
   - X = quantidade + valor_unitario ; y = CLASSE
   - train_test_split(test_size=0.30, random_state=42, stratify=y)
   - StandardScaler ajustado SOMENTE no treino
   - KNeighborsClassifier(n_neighbors=3), distância euclidiana
   O JavaScript não tem o mesmo gerador aleatório do scikit-learn, por
   isso a partição gerada pelo notebook (random_state=42) é informada
   abaixo pelos códigos dos 6 registros de TESTE. Os outros 13 são treino.
   --------------------------------------------------------------------- */
const CODIGOS_TESTE = [
  "02-01-01-010 O H",
  "62-24-13-204 U H",
  "63-23-90-005 O H",
  "66-25-20-404 O H",
  "63-23-90-004 O H",
  "02-01-01-018 O H"
];
const CLASSES = ["A", "B", "C"];

/* Resultado de referência: saída do código do Apêndice do roteiro
   (Python/scikit-learn) executado sobre BASE_COMUM_SAD.xlsx.
   Usado apenas para COMPARAR com o que o JavaScript recalcula. */
const REFERENCIA_LAB = {
  3: { acertos: 4, total: 6, matriz: [[3, 0, 0], [1, 0, 1], [0, 0, 1]] },
  5: { acertos: 4, total: 6, matriz: [[2, 1, 0], [0, 1, 1], [0, 0, 1]] },
  casos: [
    { q: 2, v: 220, k: 3, classe: "C", vizinhos: ["C", "C", "B"] },
    { q: 3, v: 700, k: 3, classe: "A", vizinhos: ["A", "A", "A"] }
  ]
};

let BASE = [];      // todos os registros válidos
let TREINO = [];    // 13 registros
let TESTE = [];     // 6 registros
let SCALER = null;  // média e desvio-padrão do treino
let ORIGEM = "";

/* =====================================================================
   1. LEITURA DO CSV
   ===================================================================== */
function lerCSV(texto) {
  texto = texto.replace(/^﻿/, "");
  if (!texto.trim()) throw new Error("O arquivo está vazio.");
  // O Excel em português exporta CSV com ";" como separador e vírgula decimal.
  const primeira = texto.slice(0, texto.search(/\r?\n|$/));
  const SEP = primeira.includes(";") && !primeira.includes(",") ? ";" : ",";
  const linhas = [];
  let campo = "", linha = [], aspas = false;
  for (let i = 0; i < texto.length; i++) {
    const c = texto[i];
    if (aspas) {
      if (c === '"') {
        if (texto[i + 1] === '"') { campo += '"'; i++; }
        else aspas = false;
      } else campo += c;
    } else if (c === '"') aspas = true;
    else if (c === SEP) { linha.push(campo); campo = ""; }
    else if (c === "\n" || c === "\r") {
      if (c === "\r" && texto[i + 1] === "\n") i++;
      linha.push(campo); campo = "";
      if (linha.some(x => x.trim() !== "")) linhas.push(linha);
      linha = [];
    } else campo += c;
  }
  if (campo !== "" || linha.length) { linha.push(campo); if (linha.some(x => x.trim() !== "")) linhas.push(linha); }

  if (linhas.length < 2) throw new Error("O arquivo não tem cabeçalho e linhas de dados.");
  const cab = linhas.shift().map(h => h.trim());
  const col = nome => {
    const i = cab.indexOf(nome);
    if (i < 0) throw new Error(`Coluna "${nome}" não encontrada no CSV.`);
    return i;
  };
  const iCod = col("codigo"), iDesc = col("descricao"), iUn = col("unidade"),
        iQ = col("quantidade"), iV = col("valor_unitario"), iC = col("CLASSE");
  const iP = cab.indexOf("parcela");  // opcional: sem a coluna (ou célula vazia), parcela = quantidade × valor

  // Célula vazia vira NaN (Number("") daria 0 e o registro entraria errado na base).
  const numero = s => {
    s = (s || "").trim();
    if (s === "") return NaN;
    if (SEP === ";") s = s.replace(/\./g, "").replace(",", ".");
    return Number(s);
  };
  const registros = [];
  let descartados = 0;
  linhas.forEach(l => {
    const q = numero(l[iQ]), v = numero(l[iV]), classe = (l[iC] || "").trim().toUpperCase();
    if (!Number.isFinite(q) || !Number.isFinite(v) || q <= 0 || v <= 0 || !CLASSES.includes(classe)) { descartados++; return; }
    const p = iP >= 0 ? numero(l[iP]) : NaN;
    registros.push({
      codigo: (l[iCod] || "").trim(), descricao: (l[iDesc] || "").trim(), unidade: (l[iUn] || "").trim(),
      q, v, parcela: Number.isFinite(p) ? p : q * v, classe
    });
  });
  return { registros, descartados };
}

/* =====================================================================
   2. ESTATÍSTICA DESCRITIVA
   ===================================================================== */
const soma = a => a.reduce((s, x) => s + x, 0);
const media = a => soma(a) / a.length;
function mediana(a) {
  const s = [...a].sort((x, y) => x - y), m = Math.floor(s.length / 2);
  return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2;
}
function desvioAmostral(a) {               // = DESVPAD.A do Excel
  const m = media(a);
  return Math.sqrt(soma(a.map(x => (x - m) ** 2)) / (a.length - 1));
}
function desvioPopulacional(a) {           // = StandardScaler (ddof = 0)
  const m = media(a);
  return Math.sqrt(soma(a.map(x => (x - m) ** 2)) / a.length);
}
function pearson(x, y) {
  if (x.length < 2) return { r: null, motivo: "são necessários pelo menos 2 registros." };
  const mx = media(x), my = media(y);
  let sxy = 0, sxx = 0, syy = 0;
  for (let i = 0; i < x.length; i++) {
    sxy += (x[i] - mx) * (y[i] - my);
    sxx += (x[i] - mx) ** 2;
    syy += (y[i] - my) ** 2;
  }
  if (sxx === 0) return { r: null, motivo: "a quantidade é constante em todos os registros (variância zero), então a divisão fica 0/0." };
  if (syy === 0) return { r: null, motivo: "o valor unitário é constante em todos os registros (variância zero), então a divisão fica 0/0." };
  return { r: sxy / Math.sqrt(sxx * syy), motivo: "" };
}
function forcaCorrelacao(r) {
  const a = Math.abs(r);
  const forca = a < 0.1 ? "desprezível" : a < 0.3 ? "fraca" : a < 0.5 ? "fraca a moderada" : a < 0.7 ? "moderada" : a < 0.9 ? "forte" : "muito forte";
  const sentido = r > 0 ? "positiva" : r < 0 ? "negativa" : "nula";
  return `${forca}, ${sentido}`;
}

/* =====================================================================
   3. KNN (StandardScaler + distância euclidiana + voto da maioria)
   ===================================================================== */
function ajustarScaler(regs) {
  const q = regs.map(r => r.q), v = regs.map(r => r.v);
  return { mq: media(q), sq: desvioPopulacional(q), mv: media(v), sv: desvioPopulacional(v) };
}
const padronizar = (q, v) => [(q - SCALER.mq) / SCALER.sq, (v - SCALER.mv) / SCALER.sv];

function knn(q, v, k) {
  const [zq, zv] = padronizar(q, v);
  // todos os itens de treino, do mais perto ao mais longe (a tela mostra essa lista inteira)
  const ordenados = TREINO
    .map((r, ordem) => {
      const [rq, rv] = padronizar(r.q, r.v);
      return { ...r, zq: rq, zv: rv, dist: Math.hypot(zq - rq, zv - rv), ordem };
    })
    .sort((a, b) => a.dist - b.dist || a.ordem - b.ordem);
  const vizinhos = ordenados.slice(0, k);

  const votos = { A: 0, B: 0, C: 0 };
  vizinhos.forEach(n => votos[n.classe]++);
  const max = Math.max(...Object.values(votos));
  const empatadas = CLASSES.filter(c => votos[c] === max);
  // Em empate, o scikit-learn escolhe a primeira classe em ordem alfabética.
  return { zq, zv, ordenados, vizinhos, votos, classe: empatadas[0], empate: empatadas.length > 1 ? empatadas : null };
}

function avaliarTeste(k) {
  const matriz = CLASSES.map(() => CLASSES.map(() => 0));
  let acertos = 0;
  const linhas = TESTE.map(r => {
    const p = knn(r.q, r.v, k).classe;
    matriz[CLASSES.indexOf(r.classe)][CLASSES.indexOf(p)]++;
    if (p === r.classe) acertos++;
    return { ...r, previsto: p };
  });
  return { matriz, acertos, total: TESTE.length, linhas };
}

/* =====================================================================
   4. VALIDAÇÃO DA ENTRADA
   ===================================================================== */
function converterNumero(bruto, nome) {
  const s = String(bruto).trim().replace(/^R\$\s*/i, "").replace(/\s/g, "");
  if (s === "") return { erro: `O campo <strong>${nome}</strong> está vazio. Informe um número.` };
  let normal, milhar = false;
  if (/^\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) { normal = s.replace(/\./g, "").replace(",", "."); milhar = true; }  // 1.234,56
  else if (/^\d+([.,]\d+)?$/.test(s)) normal = s.replace(",", ".");                             // 1234,56 ou 1234.56
  else if (/^-/.test(s) && Number.isFinite(Number(s.replace(",", "."))))
    return { erro: `O campo <strong>${nome}</strong> recebeu um número negativo ("${escapar(bruto)}"). Use um valor maior que zero.` };
  else return { erro: `O campo <strong>${nome}</strong> recebeu "${escapar(bruto)}", que não é um número válido. Use apenas dígitos, com vírgula para os decimais (ex.: 220,50).` };
  const n = Number(normal);
  if (n <= 0) return { erro: `O campo <strong>${nome}</strong> precisa ser maior que zero.` };
  // "2.500" é lido como dois mil e quinhentos (padrão brasileiro); a tela avisa, para não passar despercebido
  return { valor: n, aviso: milhar && !s.includes(",") ? `${nome}: "${escapar(bruto)}" foi lido como ${n} (o ponto separa milhar). Se a intenção era um número decimal, use vírgula: ${escapar(s.replace(".", ","))}.` : "" };
}

/* =====================================================================
   5. FORMATAÇÃO
   ===================================================================== */
const fmt = (x, d = 2) => x.toLocaleString("pt-BR", { minimumFractionDigits: d, maximumFractionDigits: d });
const reais = x => "R$ " + fmt(x);
const pct = x => fmt(x * 100, 1) + "%";
function escapar(s) {
  return String(s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
}
const curta = (s, n = 70) => (s.length > n ? s.slice(0, n - 1) + "…" : s);
const $ = id => document.getElementById(id);



/* =====================================================================
   6. MONTAGEM DA TELA
   ===================================================================== */
let ULTIMA = null;      // última consulta válida { q, v } (para refazer ao trocar k)
let N_CONSULTAS = 0;   // conta as consultas, para cada clique mostrar um retorno visível

// Retorno visual a cada clique: o cartão pisca e, se estiver fora da tela, rola até ele.
function sinalizar(el) {
  el.classList.remove("piscar");
  void el.offsetWidth;  // reinicia a animação mesmo quando o resultado é igual ao anterior
  el.classList.add("piscar");
  const r = el.getBoundingClientRect();
  if (r.top < 70 || r.bottom > innerHeight) el.scrollIntoView({ behavior: "smooth", block: "center" });
}
const carimbo = () => `Consulta nº ${++N_CONSULTAS} · ${new Date().toLocaleTimeString("pt-BR")}`;
const kAtual = () => Number(document.querySelector('input[name="k"]:checked').value);
const qtdTxt = x => fmt(x, x % 1 ? 2 : 0);

function carregar(textoCSV, origem) {
  const { registros, descartados } = lerCSV(textoCSV);
  if (registros.length < 6) throw new Error("O CSV tem menos registros válidos do que o necessário.");
  const teste = registros.filter(r => CODIGOS_TESTE.includes(r.codigo));
  if (teste.length !== CODIGOS_TESTE.length)
    throw new Error("Os códigos da partição de teste do laboratório não foram encontrados neste CSV. Use a base comum da turma.");
  BASE = registros;
  TESTE = teste;
  TREINO = BASE.filter(r => !CODIGOS_TESTE.includes(r.codigo));
  SCALER = ajustarScaler(TREINO);
  ORIGEM = origem;
  ULTIMA = null;

  mostrarIdentificacao(descartados);
  mostrarIndicadores();
  mostrarModelo();
  preencherSelecao();
  mostrarValidacao();
}

function mostrarIdentificacao(descartados) {
  const n = BASE.length;
  $("qtd-registros").textContent = `${n} itens`;
  $("dist-classes").textContent = CLASSES.map(c => `${c} ${BASE.filter(r => r.classe === c).length}`).join(" · ");
  document.querySelectorAll(".n-reg").forEach(e => e.textContent = n);
  $("origem-dados").className = "";
  $("origem-dados").innerHTML =
    `Lido de ${ORIGEM}. Indicadores e KNN são calculados agora, neste navegador.` +
    (descartados ? ` ${descartados} linha(s) sem quantidade, valor ou classe válidos foram ignoradas.` : "");
}

/* ---------- Indicadores ---------- */
function nivelCV(cv) {
  return cv > 1 ? "dispersão muito alta" : cv > 0.5 ? "dispersão alta" : cv > 0.2 ? "dispersão moderada" : "dispersão baixa";
}

// Pontos dos valores unitários em escala linear de R$ 0 ao máximo da base.
function faixaValores(v, o) {
  const W = 320, e = 4, d = 4, max = Math.max(...v);
  const x = val => e + val / max * (W - e - d);
  let s = "";
  if (o.dp !== undefined) {
    const a = x(Math.max(0, o.media - o.dp)), b = x(Math.min(max, o.media + o.dp));
    s += `<rect class="kf-banda" x="${a}" y="12" width="${b - a}" height="20"/><text class="kf-rot kf-forte" x="${b + 6}" y="26">média ± 1 desvio</text>`;
  }
  s += `<line class="kf-eixo" x1="${e}" x2="${W - d}" y1="34" y2="34"/>`;
  v.forEach(val => { s += `<circle class="kf-pt" cx="${x(val)}" cy="23" r="4"><title>${reais(val)}</title></circle>`; });
  if (o.mediana !== undefined) {
    s += `<line class="kf-mediana" x1="${x(o.mediana)}" x2="${x(o.mediana)}" y1="8" y2="34"/>`;
    // legenda no canto direito (os marcadores ficam muito próximos para rótulos diretos)
    s += `<line class="kf-media" x1="${W - 118}" x2="${W - 118}" y1="2" y2="12"/><text class="kf-rot kf-forte" x="${W - 113}" y="11">média</text>`;
    s += `<line class="kf-mediana" x1="${W - 70}" x2="${W - 70}" y1="2" y2="12"/><text class="kf-rot" x="${W - 65}" y="11">mediana</text>`;
  }
  s += `<line class="kf-media" x1="${x(o.media)}" x2="${x(o.media)}" y1="8" y2="34"/>`;
  s += `<text class="kf-escala" x="${e}" y="48">R$ 0</text><text class="kf-escala" x="${W - d}" y="48" text-anchor="end">${reais(max)}</text>`;
  return `<div class="kpi-fig"><svg viewBox="0 0 ${W} 52" role="img" aria-label="Valores unitários dos ${v.length} itens">${s}</svg></div>`;
}

function reguaPearson(r) {
  const W = 320, e = 8, d = 8, x = t => e + (t + 1) / 2 * (W - e - d);
  let s = `<rect class="kf-trilho" x="${e}" y="18" width="${W - e - d}" height="10"/>`;
  s += `<rect class="kf-valor" x="${Math.min(x(0), x(r))}" y="18" width="${Math.abs(x(r) - x(0))}" height="10"/>`;
  [-1, -0.5, 0, 0.5, 1].forEach(t => { s += `<line class="kf-eixo" x1="${x(t)}" x2="${x(t)}" y1="${t === 0 ? 12 : 28}" y2="34"/><text class="kf-escala" x="${x(t)}" y="48" text-anchor="middle">${fmt(t, t % 1 ? 1 : 0)}</text>`; });
  s += `<polygon class="kf-marca" points="${x(r)},16 ${x(r) - 5},7 ${x(r) + 5},7"/>`;
  return `<div class="kpi-fig"><svg viewBox="0 0 ${W} 52" role="img" aria-label="Posição de r na escala de −1 a 1">${s}</svg></div>`;
}

function mostrarIndicadores() {
  const q = BASE.map(r => r.q), v = BASE.map(r => r.v);
  const n = BASE.length, ult = n + 1;  // linhas 2..n+1 da aba "base tratada"
  const p = pearson(q, v);
  const ind = {
    mediaV: media(v), medV: mediana(v), dpV: desvioAmostral(v),
    mediaQ: media(q), medQ: mediana(q), dpQ: desvioAmostral(q)
  };
  const cvV = ind.dpV / ind.mediaV;

  $("cards-indicadores").innerHTML = `
    <div class="kpi">
      <div class="kpi-rotulo">Média · valor unitário</div>
      <div class="kpi-valor">${reais(ind.mediaV)}</div>
      ${faixaValores(v, { media: ind.mediaV, mediana: ind.medV })}
      <div class="kpi-desc">Mediana <b>${reais(ind.medV)}</b>${ind.mediaV > ind.medV ? ": poucos itens caros puxam a média para cima." : "."}</div>
    </div>
    <div class="kpi">
      <div class="kpi-rotulo">Desvio-padrão · valor unitário</div>
      <div class="kpi-valor">${reais(ind.dpV)}</div>
      ${faixaValores(v, { media: ind.mediaV, dp: ind.dpV })}
      <div class="kpi-desc">CV <b>${pct(cvV)}</b>: ${nivelCV(cvV)}.</div>
    </div>
    <div class="kpi">
      <div class="kpi-rotulo">Pearson · quantidade × valor unitário</div>
      <div class="kpi-valor">${p.r === null ? "indefinido" : fmt(p.r, 4)}</div>
      ${p.r === null ? "" : reguaPearson(p.r)}
      <div class="kpi-desc">${p.r === null ? `Indefinido porque ${p.motivo}` : `Relação ${forcaCorrelacao(p.r)}${p.r < 0 ? ": mais quantidade, preço unitário um pouco menor." : "."}`}</div>
    </div>`;

  const L = (ind, varr, un, val, f) => `<tr><td>${ind}</td><td><code>${varr}</code></td><td class="apagado">${un}</td><td class="num"><b>${val}</b></td><td><code>${f}</code></td></tr>`;
  $("tabela-indicadores").querySelector("tbody").innerHTML = [
    L("Quantidade de registros", "codigo", "itens", n, `=CONT.VALORES(A2:A${ult})`),
    L("Média", "valor_unitario", "R$", reais(ind.mediaV), `=MÉDIA(E2:E${ult})`),
    L("Mediana", "valor_unitario", "R$", reais(ind.medV), `=MED(E2:E${ult})`),
    L("Desvio-padrão (amostral)", "valor_unitario", "R$", reais(ind.dpV), `=DESVPAD.A(E2:E${ult})`),
    L("Coeficiente de variação", "valor_unitario", "%", pct(cvV), `=DESVPAD.A(E2:E${ult})/MÉDIA(E2:E${ult})`),
    L("Média", "quantidade", "qtd. orçada", fmt(ind.mediaQ), `=MÉDIA(D2:D${ult})`),
    L("Mediana", "quantidade", "qtd. orçada", fmt(ind.medQ), `=MED(D2:D${ult})`),
    L("Desvio-padrão (amostral)", "quantidade", "qtd. orçada", fmt(ind.dpQ), `=DESVPAD.A(D2:D${ult})`),
    L("Coeficiente de variação", "quantidade", "%", pct(ind.dpQ / ind.mediaQ), `=DESVPAD.A(D2:D${ult})/MÉDIA(D2:D${ult})`),
    L("Correlação de Pearson (r)", "quantidade × valor_unitario", "−1 a 1", p.r === null ? "indefinido — " + p.motivo : fmt(p.r, 4), `=PEARSON(D2:D${ult};E2:E${ult})`),
    L("Soma das parcelas (orçamento)", "parcela", "R$", reais(soma(BASE.map(r => r.parcela))), `=SOMA(F2:F${ult})`)
  ].join("");
}

function mostrarModelo() {
  $("resumo-modelo").innerHTML = `X: quantidade e valor unitário · treino ${TREINO.length} / teste ${TESTE.length} · padronização no treino · distância euclidiana`;
  const item = (rot, val) => `<div><dt>${rot}</dt><dd>${val}</dd></div>`;
  $("descricao-modelo").innerHTML = [
    item("Atributos (X)", "<code>quantidade</code>, <code>valor_unitario</code>"),
    item("Alvo (y)", "<code>CLASSE</code>; classe e % acumulado não entram em X"),
    item("Partição", `${TREINO.length} treino · ${TESTE.length} teste · <code>random_state=42, stratify=y</code>`),
    item("Padronização", "<code>StandardScaler</code> ajustado só no treino"),
    item("Escala QTD", `média ${fmt(SCALER.mq, 4)} · desvio ${fmt(SCALER.sq, 4)}`),
    item("Escala VLR_UNIT", `média ${reais(SCALER.mv)} · desvio ${reais(SCALER.sv)}`),
    item("Distância", "euclidiana nos valores padronizados"),
    item("Decisão", "maioria dos k vizinhos; empate → ordem alfabética")
  ].join("");
}

function preencherSelecao() {
  const sel = $("sel-item");
  sel.querySelectorAll("option:not([value=''])").forEach(o => o.remove());
  BASE.forEach((r, i) => {
    const o = document.createElement("option");
    o.value = i;
    o.textContent = `${r.codigo} · ${qtdTxt(r.q)} × ${reais(r.v)} · classe ${r.classe}${CODIGOS_TESTE.includes(r.codigo) ? " · teste" : ""}`;
    sel.appendChild(o);
  });
}

/* ---------- Validação com o laboratório ---------- */
function mostrarValidacao() {
  const av = { 3: avaliarTeste(3), 5: avaliarTeste(5) };
  const igual = k => av[k].acertos === REFERENCIA_LAB[k].acertos && JSON.stringify(av[k].matriz) === JSON.stringify(REFERENCIA_LAB[k].matriz);
  const selo = ok => ok ? '<span class="confere">confere com o laboratório</span>' : '<span class="difere">diferente do laboratório</span>';

  const celK = k => `<div class="val-cel"><div class="rotulo">Acurácia · k = ${k}</div><div class="grande">${av[k].acertos}/${av[k].total} · ${pct(av[k].acertos / av[k].total)}</div><p>${selo(igual(k))}</p></div>`;
  const celCaso = (c, nome) => {
    const r = knn(c.q, c.v, c.k);
    const ok = r.classe === c.classe && r.vizinhos.map(n => n.classe).join() === c.vizinhos.join();
    return `<div class="val-cel"><div class="rotulo">${nome} · ${c.q}; ${reais(c.v)}</div><div class="grande">Classe ${r.classe}</div><p>vizinhos ${r.vizinhos.map(n => n.classe).join(", ")} · ${selo(ok)}</p></div>`;
  };

  const matriz = m => `<table class="matriz"><tr><th></th>${CLASSES.map(c => `<th>${c}</th>`).join("")}</tr>${m.map((l, i) => `<tr><th>${CLASSES[i]}</th>${l.map((x, j) => `<td class="${i === j ? "diag" : x ? "erro" : "zero"}">${x}</td>`).join("")}</tr>`).join("")}</table>`;

  const a3 = av[3];
  const confusoes = [];
  a3.matriz.forEach((l, i) => l.forEach((x, j) => { if (i !== j && x) confusoes.push(`${x} ${CLASSES[i]} → ${CLASSES[j]}`); }));
  const porClasse = CLASSES.map((c, i) => ({ c, total: soma(a3.matriz[i]), certo: a3.matriz[i][i] })).filter(x => x.total);
  const pior = porClasse.reduce((m, x) => (x.certo / x.total < m.certo / m.total ? x : m));

  $("validacao-conteudo").innerHTML = `
    <div class="val-topo">
      ${celK(3)}${celK(5)}
      ${celCaso(REFERENCIA_LAB.casos[0], "Item-desafio")}${celCaso(REFERENCIA_LAB.casos[1], "Exemplo")}
    </div>
    <details class="val-det" id="val-det">
      <summary>Matrizes de confusão e previsões no teste</summary>
      <div class="val-corpo">
        <div><h4>k = 3 · real × previsto</h4>${matriz(a3.matriz)}<p class="matriz-nota">${igual(3) ? "idêntica à do laboratório" : "laboratório: " + JSON.stringify(REFERENCIA_LAB[3].matriz)}</p></div>
        <div><h4>k = 5 · real × previsto</h4>${matriz(av[5].matriz)}<p class="matriz-nota">${igual(5) ? "idêntica à do laboratório" : "laboratório: " + JSON.stringify(REFERENCIA_LAB[5].matriz)}</p></div>
        <div><h4>Previsões · k = 3</h4>
          <table class="tabela"><thead><tr><th>Código</th><th class="num">QTD</th><th class="num">VLR_UNIT</th><th>Real</th><th>Previsto</th></tr></thead><tbody>
          ${a3.linhas.map(r => `<tr><td>${escapar(r.codigo)}</td><td class="num">${qtdTxt(r.q)}</td><td class="num">${reais(r.v)}</td><td><span class="tag tag-${r.classe}">${r.classe}</span></td><td><span class="tag tag-${r.previsto}">${r.previsto}</span> ${r.previsto === r.classe ? '<span class="ok-txt">✔</span>' : '<span class="erro-txt">✘</span>'}</td></tr>`).join("")}
          </tbody></table>
        </div>
        <p class="val-leitura">${confusoes.length ? `Erros com k = 3: ${confusoes.join(", ")}. A classe mais confundida foi a <b>${pior.c}</b> (${pior.certo} de ${pior.total} acertos): seu perfil QTD × VLR_UNIT fica perto de itens de outras classes.` : "Nenhum erro com k = 3."}</p>
      </div>
    </details>`;

  $("lim-base").textContent = `${TREINO.length} itens de treino e ${TESTE.length} de teste: cada acerto vale ${pct(1 / a3.total)}, então a acurácia de ${pct(a3.acertos / a3.total)} é pouco precisa.`;
}

/* =====================================================================
   7. CONSULTA
   ===================================================================== */
function consultar() {
  const res = $("resultado");
  if (!SCALER) {  // a base não carregou: não há com o que comparar
    res.className = "cartao resultado erro";
    res.innerHTML = `<p class="erro-titulo">Base não carregada — consulta não executada</p><p class="apagado">Veja a mensagem em <b>Origem dos dados</b>, no topo da página.</p><p class="carimbo">${carimbo()}</p>`;
    sinalizar(res);
    return;
  }
  $("inp-qtd").classList.remove("invalido");
  $("inp-vu").classList.remove("invalido");

  const q = converterNumero($("inp-qtd").value, "Quantidade");
  const v = converterNumero($("inp-vu").value, "Valor unitário");
  const erros = [];
  if (q.erro) { erros.push(q.erro); $("inp-qtd").classList.add("invalido"); }
  if (v.erro) { erros.push(v.erro); $("inp-vu").classList.add("invalido"); }

  if (erros.length) {
    ULTIMA = null;
    res.className = "cartao resultado erro";
    res.innerHTML = `<p class="erro-titulo">Entrada inválida — consulta não executada</p>
      <ul>${erros.map(e => `<li>${e}</li>`).join("")}</ul>
      <p class="apagado">Nenhuma classe foi prevista. Corrija o(s) campo(s) destacado(s) e classifique de novo.</p>
      <p class="carimbo">${carimbo()}</p>`;
    sinalizar(res);
    $("detalhe-knn").hidden = true;
    $("interpretacao-dinamica").className = "leitura erro";
    $("interpretacao-dinamica").textContent = "Sem consulta válida, não há interpretação: a interface não inventa uma classe quando a entrada está errada.";
    (q.erro ? $("inp-qtd") : $("inp-vu")).focus();
    return;
  }

  const k = kAtual();
  ULTIMA = { q: q.valor, v: v.valor };
  const r = knn(q.valor, v.valor, k);
  const qs = BASE.map(x => x.q), vs = BASE.map(x => x.v);
  const qMin = Math.min(...qs), qMax = Math.max(...qs), vMin = Math.min(...vs), vMax = Math.max(...vs);
  const fora = q.valor < qMin || q.valor > qMax || v.valor < vMin || v.valor > vMax;
  const selIdx = $("sel-item").value;
  const itemBase = selIdx !== "" ? BASE[selIdx] : null;
  const usandoItem = itemBase && itemBase.q === q.valor && itemBase.v === v.valor;
  const nv = r.votos[r.classe];
  const tipo = r.empate ? "empate" : nv === k ? "unânime" : "maioria";

  res.className = `cartao resultado ok classe-${r.classe}`;
  res.innerHTML = `
    <div class="res-topo">
      <div class="res-letra">${r.classe}</div>
      <div style="flex:1">
        <div class="res-titulo">Classe prevista</div>
        <div class="res-frase">${nv} de ${k} vizinhos · ${tipo}</div>
        <div class="votos">${CLASSES.map(c => `<div class="voto"><span>${c}</span><span class="voto-trilho"><i class="voto-${c}" style="width:${r.votos[c] / k * 100}%"></i></span><span class="voto-n">${r.votos[c]}/${k}</span></div>`).join("")}</div>
      </div>
    </div>
    <dl class="res-dados">
      <div><dt>Parcela</dt><dd>${reais(q.valor * v.valor)}</dd></div>
      <div><dt>z quantidade</dt><dd>${fmt(r.zq, 3)}</dd></div>
      <div><dt>z valor unit.</dt><dd>${fmt(r.zv, 3)}</dd></div>
    </dl>
    ${r.empate ? `<p class="alerta">Empate entre ${r.empate.join(" e ")}. Como no scikit-learn, vence a primeira em ordem alfabética.</p>` : ""}
    ${[q.aviso, v.aviso].filter(Boolean).map(a => `<p class="alerta">${a}</p>`).join("")}
    ${fora ? `<p class="alerta">Fora da faixa da base (QTD ${qtdTxt(qMin)} a ${qtdTxt(qMax)}; ${reais(vMin)} a ${reais(vMax)}). O KNN não extrapola bem.</p>` : ""}
    <p class="carimbo">${carimbo()}</p>
    ${usandoItem ? `<p class="res-item">Classe real de <b>${escapar(itemBase.codigo)}</b> na curva ABC: <b>${itemBase.classe}</b>${CODIGOS_TESTE.includes(itemBase.codigo) ? " (item de teste, o modelo nunca o viu)." : " (item de treino: ele próprio é o 1º vizinho)."}</p>` : ""}`;

  $("detalhe-knn").hidden = false;
  mostrarRanking(r, q.valor, v.valor, k);
  sinalizar(res);
  interpretar(r, q.valor, v.valor, k);
}

function interpretar(r, q, v, k) {
  const sentido = {
    A: "parecido com o dos itens de <b>maior peso</b> no orçamento: vale conferir o preço, buscar cotações e acompanhar de perto",
    B: "<b>intermediário</b>: controle periódico, sem o esforço de negociação dos itens A",
    C: "parecido com o dos itens de <b>menor peso</b>: controle simplificado, salvo se o item for crítico para a operação"
  }[r.classe];
  const nv = r.votos[r.classe];
  const certeza = r.empate ? "houve empate, então a incerteza é alta" : nv === k ? "decisão unânime" : "decisão por maioria, com alguma incerteza";
  $("interpretacao-dinamica").className = "leitura";
  $("interpretacao-dinamica").innerHTML =
    `O item (${qtdTxt(q)} × ${reais(v)}) ficou na <b>classe ${r.classe}</b> com ${nv} de ${k} votos (${certeza}). Seu perfil é ${sentido}. ` +
    `É uma evidência de apoio, não uma nova classificação ABC.`;
}

/* =====================================================================
   8. EXPLICAÇÃO VISUAL: os passos do KNN e o ranking de distâncias
   ===================================================================== */
function mostrarRanking(r, q, v, k) {
  const todos = r.ordenados;  // a mesma lista que o knn() usou para votar
  const maior = todos[todos.length - 1].dist || 1;
  // 4 casas; quando duas distâncias seguidas ficam iguais na tela, marca com ≈
  const txt = todos.map(t => fmt(t.dist, 4));
  const quase = txt.map((s, i) => i > 0 && s === txt[i - 1]);

  $("passos").innerHTML = `
    <li><b>Coloca na mesma escala</b><span>Quantidade e valor em R$ têm tamanhos muito diferentes; sem isso, o preço decidiria sozinho. ${qtdTxt(q)} vira ${fmt(r.zq, 2)} e ${reais(v)} vira ${fmt(r.zv, 2)}.</span></li>
    <li><b>Mede a distância</b><span>Compara o item com cada um dos ${TREINO.length} itens de treino. Quanto menor a distância, mais parecido ele é.</span></li>
    <li><b>Os ${k} mais próximos votam</b><span>Votos: ${r.vizinhos.map(n => `<b class="cor-${n.classe}">${n.classe}</b>`).join(", ")} → <b class="cor-${r.classe}">classe ${r.classe}</b>${r.empate ? " (empate resolvido pela ordem alfabética)" : ""}.</span></li>`;

  $("ranking").innerHTML = todos.map((t, i) => `
    <div class="rk-linha${i < k ? " vota" : ""}" title="${escapar(t.descricao)}">
      <span class="rk-pos">${i + 1}º</span>
      <span class="tag tag-${t.classe}">${t.classe}</span>
      <span class="rk-item"><b>${escapar(t.codigo)}</b><small>${qtdTxt(t.q)} × ${reais(t.v)}</small></span>
      <span class="rk-barra"><i class="voto-${t.classe}" style="width:${Math.max(0.6, t.dist / maior * 100)}%"></i></span>
      <span class="rk-dist">${quase[i] ? '<span class="rk-quase" title="igual ao anterior até a 4ª casa">≈ </span>' : ""}${txt[i]}</span>
    </div>${i === k - 1 ? `<div class="rk-corte">▲ estes ${k} votam · os itens abaixo não influenciam o resultado</div>` : ""}`).join("") +
    (quase.some(Boolean) ? `<p class="rk-nota">≈ distância igual à do item acima até a 4ª casa decimal. A ordem segue o valor exato, que difere nas casas seguintes.</p>` : "");
}

/* =====================================================================
   9. EVENTOS
   ===================================================================== */
function preencher(q, v) {
  $("inp-qtd").value = q;
  $("inp-vu").value = v;
}

document.addEventListener("DOMContentLoaded", () => {
  $("aviso-sem-js").remove();
  // Ligado antes de carregar a base: mesmo se ela falhar, o botão não recarrega a página e explica o problema.
  $("form-knn").addEventListener("submit", ev => { ev.preventDefault(); consultar(); });
  try {
    if (typeof window.BASE_CSV !== "string") throw new Error("O arquivo dados/dados.js não foi encontrado. Mantenha a pasta 'dados' ao lado do index.html.");
    carregar(window.BASE_CSV, "<code>dados/base_comum_tratada.csv</code> (cópia embutida em <code>dados/dados.js</code>)");
  } catch (e) {
    $("origem-dados").className = "erro";
    $("origem-dados").innerHTML = `<b>Erro ao carregar a base:</b> ${escapar(e.message)}`;
    $("identificacao").querySelector("details").open = true;
    return;
  }

  // Trocar k com uma consulta válida na tela refaz a classificação.
  document.querySelectorAll('input[name="k"]').forEach(i => i.addEventListener("change", () => { if (ULTIMA) consultar(); }));

  $("sel-item").addEventListener("change", ev => {
    const i = ev.target.value;
    if (i === "") return;
    const r = BASE[i];
    preencher(String(r.q).replace(".", ","), String(r.v).replace(".", ","));
    consultar();
  });

  document.querySelectorAll(".atalhos [data-q]").forEach(b => b.addEventListener("click", () => {
    $("sel-item").value = "";
    preencher(b.dataset.q, b.dataset.v);
    consultar();
  }));

  $("btn-limpar").addEventListener("click", () => {
    $("form-knn").reset();
    ULTIMA = null;
    $("inp-qtd").classList.remove("invalido");
    $("inp-vu").classList.remove("invalido");
    $("resultado").className = "cartao resultado vazio";
    $("resultado").innerHTML = '<p class="vazio-txt">Informe quantidade e valor unitário e clique em <b>Classificar</b>.</p>';
    $("detalhe-knn").hidden = true;
    $("interpretacao-dinamica").className = "leitura sem";
    $("interpretacao-dinamica").textContent = "Faça uma consulta para ver a leitura do resultado.";
  });

  $("arquivo-csv").addEventListener("change", ev => {
    const f = ev.target.files[0];
    if (!f) return;
    const leitor = new FileReader();
    leitor.onload = () => {
      try {
        carregar(leitor.result, `<code>${escapar(f.name)}</code>, selecionado agora`);
        $("btn-limpar").click();
      } catch (e) {
        $("origem-dados").className = "erro";
        $("origem-dados").innerHTML = `<b>Não foi possível usar "${escapar(f.name)}":</b> ${escapar(e.message)} A base anterior continua carregada.`;
      }
    };
    leitor.readAsText(f, "UTF-8");
  });

  // Navegação do topo: destaca a seção visível.
  const links = [...document.querySelectorAll(".topo-nav a")];
  const marcar = () => {
    let atual = null;
    links.forEach(a => { if (document.querySelector(a.getAttribute("href")).getBoundingClientRect().top < 140) atual = a; });
    if (innerHeight + scrollY >= document.documentElement.scrollHeight - 4) atual = links[links.length - 1];
    links.forEach(a => a.classList.toggle("ativo", a === atual));
  };
  addEventListener("scroll", marcar, { passive: true });
  marcar();

  $("interpretacao-dinamica").className = "leitura sem";

  // Abrir já com uma consulta: index.html?qtd=2&vu=220&k=3
  const p = new URLSearchParams(location.search);
  if (p.has("qtd") || p.has("vu")) {
    preencher(p.get("qtd") || "", p.get("vu") || "");
    if (p.get("k") === "5") document.querySelector('input[name="k"][value="5"]').checked = true;
    consultar();
  }
});
