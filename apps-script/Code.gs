// GEN ZY 2027 — recebe do site as inscrições e os resultados dos jogos e grava na planilha.
// Cole este código em Extensões > Apps Script da planilha "GEN ZY 2027 — Inscrições"
// e publique uma NOVA VERSÃO da implantação existente (Implantar > Gerenciar implantações > Editar > Nova versão),
// para o endereço do Web App continuar o mesmo.
//
// Inscrições: aba "Inscrições". Se o mesmo e-mail se inscrever de novo, a linha existente é atualizada.
// Resultados: aba "Resultados" guarda um resultado por jogo (o último enviado vale);
//             aba "Resultados (histórico)" guarda todos os envios, para auditoria.
// Jogo Ride to the Top: aba "Jogo" guarda uma linha por aparelho (nome, nível, títulos e tempo de jogo);
//             aba "Jogo (por dia)" guarda os minutos de cada aparelho em cada dia.
//             O ranking público mostra nome, atleta, visual, nível, títulos, prize money, colecionáveis e bens em destaque: o código do aparelho e o tempo ficam na planilha.

const ABA = 'Inscrições';
const CAMPOS = ['nome', 'apelido', 'favorito', 'joga2027', 'liga', 'camiseta', 'voluntario', 'email', 'whatsapp'];
const CABECALHO = ['Data', 'Nome', 'Apelido', 'Atleta favorito', 'Joga em 2027', 'Liga', 'Camiseta', 'Voluntário 2027', 'E-mail', 'WhatsApp'];
const I_EMAIL = CAMPOS.indexOf('email');

const ABA_RES = 'Resultados';
const ABA_RES_LOG = 'Resultados (histórico)';
const CAMPOS_RES = ['id', 'liga', 'rodada', 'j1', 'j2', 'tipo', 'vencedor', 'placar', 'por'];
const CABECALHO_RES = ['Data', 'Jogo', 'Liga', 'Rodada', 'Atleta 1', 'Atleta 2', 'Tipo', 'Vencedor', 'Placar', 'Lançado por'];

const ABA_JOGO = 'Jogo';
const CABECALHO_JOGO = ['Código do aparelho', 'Nome', 'Atleta', 'Nível nº', 'Nível', 'Títulos', 'Grand Slams', 'Melhor ranking', 'Desafios vencidos', 'Colecionáveis', 'Minutos jogados', 'Primeira vez', 'Última vez', 'Prize money (US$)', 'Veículo', 'Imóvel', 'Visual'];
const ABA_JOGO_DIA = 'Jogo (por dia)';
const CABECALHO_JOGO_DIA = ['Dia', 'Código do aparelho', 'Nome', 'Minutos'];
const MAX_APARELHOS = 1000; // trava contra envios em massa

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = (e && e.parameter) || {};
    if (p.acao === 'resultado') return gravarResultado(p);
    if (p.acao === 'jogo') return gravarJogo(p);
    return gravarInscricao(p);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.acao === 'resultados') return resposta({ ok: true, resultados: lerResultados() });
  if (p.acao === 'ranking') return resposta({ ok: true, ranking: lerRanking() });
  return resposta({ ok: true, servico: 'GEN ZY 2027' });
}

// ---------- Inscrições ----------
function gravarInscricao(p) {
  // Proteções: envios sem nome, e-mail válido ou WhatsApp válido são ignorados; campo-isca preenchido = robô;
  // textos cortados no tamanho máximo do formulário.
  const MAX = { nome: 80, apelido: 40, favorito: 60, email: 120, whatsapp: 16 };
  const valores = CAMPOS.map(k => String(p[k] || '').trim().slice(0, MAX[k] || 20));
  valores[I_EMAIL] = valores[I_EMAIL].toLowerCase();
  const digitos = valores[CAMPOS.indexOf('whatsapp')].replace(/\D/g, '');
  const valido = valores[0].length >= 3
    && /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(valores[I_EMAIL])
    && digitos.length >= 10 && digitos.length <= 11
    && !p.site;
  if (!valido) return resposta({ ok: false });
  const sh = aba(ABA, CABECALHO);
  const linha = [new Date()].concat(valores.map(seguro));

  const emailCol = I_EMAIL + 2; // coluna I
  const n = sh.getLastRow() - 1;
  let alvo = 0;
  if (n > 0) {
    const emails = sh.getRange(2, emailCol, n, 1).getValues();
    for (let i = 0; i < emails.length; i++) {
      if (String(emails[i][0]).toLowerCase() === valores[I_EMAIL]) { alvo = i + 2; break; }
    }
  }
  if (alvo) sh.getRange(alvo, 1, 1, linha.length).setValues([linha]);
  else sh.appendRow(linha);
  return resposta({ ok: true });
}

// ---------- Resultados ----------
function gravarResultado(p) {
  const v = {};
  CAMPOS_RES.forEach(k => { v[k] = String(p[k] || '').trim().slice(0, 60); });
  // Validações básicas: id do calendário, tipo, vencedor entre os dois atletas e placar no formato "6-4 3-6 10-8"
  if (!/^[AB]-R\d{1,2}-\d{2}$/.test(v.id)) return resposta({ ok: false, erro: 'id' });
  if (v.tipo !== 'normal' && v.tipo !== 'wo') return resposta({ ok: false, erro: 'tipo' });
  if (!v.j1 || !v.j2 || (v.vencedor !== v.j1 && v.vencedor !== v.j2)) return resposta({ ok: false, erro: 'vencedor' });
  if (v.tipo === 'wo') v.placar = '';
  else if (!/^\d{1,2}-\d{1,2}( \d{1,2}-\d{1,2}){1,2}$/.test(v.placar)) return resposta({ ok: false, erro: 'placar' });

  const linha = [new Date()].concat(CAMPOS_RES.map(k => seguro(v[k])));
  const sh = aba(ABA_RES, CABECALHO_RES);
  sh.getRange('B:J').setNumberFormat('@'); // texto puro: evita o Sheets ler "6-4" como data
  const n = sh.getLastRow() - 1;
  let alvo = 0;
  if (n > 0) {
    const ids = sh.getRange(2, 2, n, 1).getValues();
    for (let i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === v.id) { alvo = i + 2; break; }
    }
  }
  if (alvo) sh.getRange(alvo, 1, 1, linha.length).setValues([linha]);
  else sh.appendRow(linha);

  const log = aba(ABA_RES_LOG, CABECALHO_RES);
  log.getRange('B:J').setNumberFormat('@');
  log.appendRow(linha);
  return resposta({ ok: true });
}

function lerResultados() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_RES);
  if (!sh || sh.getLastRow() < 2) return [];
  const linhas = sh.getRange(2, 1, sh.getLastRow() - 1, CABECALHO_RES.length).getDisplayValues();
  return linhas.filter(l => l[1]).map(l => ({
    data: l[0], id: l[1], liga: l[2], rodada: l[3], j1: l[4], j2: l[5],
    tipo: l[6], vencedor: l[7], placar: l[8], por: l[9]
  }));
}

// ---------- Jogo ----------
function gravarJogo(p) {
  const cod = String(p.cod || '');
  if (!/^[a-z0-9]{12,24}$/.test(cod)) return resposta({ ok: false, erro: 'cod' });
  const inteiro = (v, max) => Math.max(0, Math.min(max, Math.floor(Number(v)) || 0));
  const texto = (v, n) => seguro(String(v || '').replace(/[\u0000-\u001f<>]/g, '').replace(/\s+/g, ' ').trim().slice(0, n));
  const nome = texto(p.nome, 20);
  const minutos = Math.round(inteiro(p.seg, 6000000) / 6) / 10;
  const agora = new Date();
  const sh = aba(ABA_JOGO, CABECALHO_JOGO);
  const alvo = acharLinha(sh, 1, cod);
  if (!alvo && sh.getLastRow() > MAX_APARELHOS) return resposta({ ok: false, erro: 'cheio' });
  const velha = alvo ? sh.getRange(alvo, 1, 1, CABECALHO_JOGO.length).getValues()[0] : null;
  // Versões antigas do jogo não mandam estes campos: nesse caso fica o que já estava na linha
  const id = v => String(v || '').replace(/[^a-z0-9]/g, '').slice(0, 20);
  const vis = String(p.vis || '');
  const extras = p.din === undefined ? (velha ? velha.slice(13, 17) : ['', '', '', ''])
    : [inteiro(p.din, 1e12), id(p.vei), id(p.imo), /^\{[\w"#:,.]*\}$/.test(vis) && vis.length < 700 ? vis : ''];
  // O tempo enviado é sempre o total do aparelho; nunca diminui
  const linha = [cod, nome, texto(p.atleta, 30), inteiro(p.nv, 22), texto(p.nivel, 30), inteiro(p.tit, 9999), inteiro(p.slams, 999),
    inteiro(p.rk, 20000) || '', inteiro(p.des, 9999), inteiro(p.col, 99), velha ? Math.max(Number(velha[10]) || 0, minutos) : minutos,
    velha ? velha[11] : agora, agora].concat(extras);
  if (alvo) sh.getRange(alvo, 1, 1, linha.length).setValues([linha]);
  else sh.appendRow(linha);

  const dia = Utilities.formatDate(agora, 'America/Sao_Paulo', 'yyyy-MM-dd');
  const hoje = Math.round(inteiro(p.hoje, 86400) / 6) / 10;
  if (String(p.dia || '') === dia && hoje > 0) {
    const sd = aba(ABA_JOGO_DIA, CABECALHO_JOGO_DIA);
    sd.getRange('A:B').setNumberFormat('@'); // texto puro: o dia não vira data
    const n = sd.getLastRow() - 1;
    const de = Math.max(2, n - 1200 + 2); // o dia de hoje está sempre no fim
    const ult = n > 0 ? sd.getRange(de, 1, n + 2 - de, 4).getValues() : [];
    let d = 0;
    for (let i = ult.length - 1; i >= 0; i--) if (String(ult[i][0]) === dia && String(ult[i][1]) === cod) { d = de + i; break; }
    const ld = [dia, cod, nome, d ? Math.max(Number(ult[d - de][3]) || 0, hoje) : hoje];
    if (d) sd.getRange(d, 1, 1, 4).setValues([ld]);
    else sd.appendRow(ld);
  }
  return resposta({ ok: true });
}

// Público: sem código de aparelho e sem tempo. Mesmo nome em dois aparelhos vira uma linha só, com a melhor carreira
function lerRanking() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ABA_JOGO);
  if (!sh || sh.getLastRow() < 2) return [];
  const melhor = (a, b) => b.nv - a.nv || b.slams - a.slams || b.tit - a.tit || (a.rk || 99999) - (b.rk || 99999);
  const por = {};
  sh.getRange(2, 1, sh.getLastRow() - 1, CABECALHO_JOGO.length).getValues().forEach(l => {
    const nome = String(l[1]).trim();
    if (!nome) return;
    const j = { nome: nome, atleta: String(l[2]), nv: Number(l[3]) || 0, tit: Number(l[5]) || 0, slams: Number(l[6]) || 0, rk: Number(l[7]) || 0,
      col: Number(l[9]) || 0, din: l[13] === '' ? null : Number(l[13]) || 0, vei: String(l[14]), imo: String(l[15]), vis: String(l[16]) };
    const k = nome.toLowerCase();
    if (!por[k] || melhor(j, por[k]) < 0) por[k] = j;
  });
  return Object.keys(por).map(k => por[k]).sort(melhor).slice(0, 100);
}

function acharLinha(sh, coluna, valor) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  const v = sh.getRange(2, coluna, n, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === valor) return i + 2;
  return 0;
}

// ---------- Utilidades ----------
function aba(nome, cabecalho) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(nome);
  if (!sh) sh = ss.insertSheet(nome);
  if (sh.getLastRow() === 0) {
    sh.appendRow(cabecalho);
    sh.setFrozenRows(1);
  }
  return sh;
}

// Evita que o texto vire fórmula no Sheets
function seguro(v) {
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function resposta(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
