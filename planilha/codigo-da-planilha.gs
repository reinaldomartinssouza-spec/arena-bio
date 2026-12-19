// =====================================================
// ARENA BIO: servidor do ranking online (Google Planilhas) · versão 2
// =====================================================
// 1) Troque a chave abaixo por uma senha só sua (a senha da Área do professor).
const CHAVE_PROFESSOR = 'troque-esta-chave';
// 2) Se o script NÃO foi criado pela própria planilha (Extensões > Apps Script),
//    cole aqui o código da planilha (o trecho entre /d/ e /edit no endereço dela).
const PLANILHA_ID = '';
// 3) Salve, clique em Implantar > Nova implantação > App da Web,
//    Executar como: Eu | Quem pode acessar: Qualquer pessoa.
// 4) Copie o endereço que termina em /exec e cole no arquivo config.js.
// =====================================================

const MAX_PONTOS = 8000; // pontuação máxima aceita em uma partida

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'rank') return saida({ ok: true, scores: lerPontuacoes() });
  if (p.a === 'temas') return saida({ ok: true, temas: lerTemas(), pin: lerProp('destaque'), cfg: lerProp('cfg'), alunos: lerAlunos() });
  if (p.a === 'alunos') return saida({ ok: true, alunos: lerAlunos() });
  if (p.a === 'check') return saida({ ok: p.k === CHAVE_PROFESSOR });
  if (p.a === 'live') return saida({ ok: true, st: lerCache('st:' + p.c) });
  if (p.k === CHAVE_PROFESSOR) {
    if (p.a === 'resp') return saida({ ok: true, r: resumoRespostas() });
    if (p.a === 'livep') return saida(lerSala(p.c, Number(p.q)));
    if (p.a === 'backup') return saida({ ok: true, scores: lerPontuacoes(), temas: lerTemas(), alunos: lerAlunos(), cfg: lerProp('cfg'), pin: lerProp('destaque'), respostas: lerRespostas() });
  }
  return saida({ ok: true, app: 'Arena Bio', v: 2 });
}

function doPost(e) {
  let d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return saida({ ok: false, erro: 'json' }); }
  // ações rápidas, sem trava (jogo ao vivo)
  if (d.a === 'ans') return saida(responderAoVivo(d));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (d.a === 'scores') return saida({ ok: true, n: gravarPontuacoes(d.list || []) });
    if (d.a === 'resp') return saida({ ok: true, n: gravarRespostas(d.list || []) });
    if (d.a === 'join') return saida(entrarNaSala(d));
    if (d.k !== CHAVE_PROFESSOR) return saida({ ok: false, erro: 'chave' });
    if (d.a === 'tema') { salvarTema(d.tema); return saida({ ok: true }); }
    if (d.a === 'deltema') { apagarTema(d.id); return saida({ ok: true }); }
    if (d.a === 'pin') { salvarProp('destaque', d.pin || null); return saida({ ok: true }); }
    if (d.a === 'cfg') { salvarProp('cfg', d.cfg || null); return saida({ ok: true }); }
    if (d.a === 'alunos') { salvarAlunos(d.alunos || {}); return saida({ ok: true }); }
    if (d.a === 'livenew') return saida(novaSala());
    if (d.a === 'livest') { CacheService.getScriptCache().put('st:' + d.c, JSON.stringify(d.st || null), 21600); return saida({ ok: true }); }
    if (d.a === 'zerar') {
      const s = aba('Pontuacoes');
      if (s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1);
      return saida({ ok: true });
    }
    return saida({ ok: false, erro: 'acao' });
  } catch (err) {
    return saida({ ok: false, erro: String(err) });
  } finally {
    lock.releaseLock();
  }
}

// ---------- planilha ----------
function planilha() {
  return PLANILHA_ID ? SpreadsheetApp.openById(PLANILHA_ID) : SpreadsheetApp.getActiveSpreadsheet();
}

const CABECALHOS = {
  Pontuacoes: ['Data', 'Nome', 'Turma', 'Jogo', 'Tema', 'Pontos', 'Id', 'Avatar'],
  Temas: ['Id', 'Nome', 'Conteudo'],
  Respostas: ['Data', 'Nome', 'Turma', 'Tema', 'Pergunta', 'Acertou'],
  Alunos: ['Turma', 'Alunos']
};

function aba(nome) {
  const ss = planilha();
  let s = ss.getSheetByName(nome);
  if (!s) { s = ss.insertSheet(nome); s.appendRow(CABECALHOS[nome]); }
  else if (nome === 'Pontuacoes' && s.getRange(1, 8).getValue() === '') s.getRange(1, 8).setValue('Avatar');
  return s;
}

function texto(v, n) {
  v = String(v == null ? '' : v).slice(0, n);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita fórmulas na planilha
}

// ---------- pontuações ----------
function lerPontuacoes() {
  const s = aba('Pontuacoes');
  const n = s.getLastRow();
  if (n < 2) return [];
  const ini = Math.max(2, n - 19999);
  return s.getRange(ini, 1, n - ini + 1, 8).getValues().map(r => ({
    n: String(r[1]).replace(/^'/, ''), t: String(r[2]).replace(/^'/, ''), g: String(r[3]), m: String(r[4] || 'todos'),
    s: Number(r[5]) || 0, d: Number(r[6]) || 0, a: String(r[7] || '')
  }));
}

function chave(x) { return [x.n, x.t, x.g, x.m, x.s, x.d].join('|'); }

function gravarPontuacoes(list) {
  const s = aba('Pontuacoes');
  const existentes = new Set(lerPontuacoes().map(chave));
  const novas = [];
  list.slice(0, 200).forEach(r => {
    const x = {
      n: String(r.n || '').slice(0, 30), t: String(r.t || '').slice(0, 12),
      g: String(r.g || '').slice(0, 20), m: String(r.m || 'todos').slice(0, 30),
      s: Math.max(0, Math.min(MAX_PONTOS, Math.round(Number(r.s) || 0))), d: Number(r.d) || Date.now(),
      a: String(r.a || '').slice(0, 12)
    };
    if (!x.n || existentes.has(chave(x))) return;
    existentes.add(chave(x));
    novas.push([new Date(x.d), texto(x.n, 30), texto(x.t, 12), x.g, x.m, x.s, x.d, x.a]);
  });
  if (novas.length) s.getRange(s.getLastRow() + 1, 1, novas.length, 8).setValues(novas);
  return novas.length;
}

// ---------- respostas (relatório de erros) ----------
function gravarRespostas(list) {
  const s = aba('Respostas');
  const linhas = list.slice(0, 400).map(r => [
    new Date(Number(r.d) || Date.now()), texto(r.n, 30), texto(r.t, 12), String(r.m || 'todos').slice(0, 30),
    texto(r.q, 220), r.ok ? 1 : 0
  ]).filter(l => l[4]);
  if (linhas.length) s.getRange(s.getLastRow() + 1, 1, linhas.length, 6).setValues(linhas);
  return linhas.length;
}

function lerRespostas() {
  const s = aba('Respostas');
  const n = s.getLastRow();
  if (n < 2) return [];
  const ini = Math.max(2, n - 59999);
  return s.getRange(ini, 1, n - ini + 1, 6).getValues().map(r => ({
    d: r[0] instanceof Date ? r[0].getTime() : Number(r[0]) || 0,
    n: String(r[1]).replace(/^'/, ''), t: String(r[2]).replace(/^'/, ''), m: String(r[3]), q: String(r[4]).replace(/^'/, ''), ok: Number(r[5]) ? 1 : 0
  }));
}

function semana(d) {
  const x = new Date(d); x.setHours(0, 0, 0, 0); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x.getTime();
}

function resumoRespostas() {
  const porQ = {}, porAluno = {}, porSemana = {};
  lerRespostas().forEach(r => {
    const w = semana(r.d || Date.now());
    const ke = r.n.toLowerCase() + '\u0001' + r.t + '\u0001' + w;
    const e = porSemana[ke] || (porSemana[ke] = { n: r.n, t: r.t, w: w, q: 0, ok: 0 });
    e.q++; e.ok += r.ok;
    const kq = r.m + '\u0001' + r.q + '\u0001' + r.t;
    const a = porQ[kq] || (porQ[kq] = { m: r.m, q: r.q, t: r.t, n: 0, ok: 0 });
    a.n++; a.ok += r.ok;
    const ka = r.n.toLowerCase() + '\u0001' + r.t + '\u0001' + r.m;
    const b = porAluno[ka] || (porAluno[ka] = { n: r.n, t: r.t, m: r.m, q: 0, ok: 0 });
    b.q++; b.ok += r.ok;
  });
  return { q: Object.keys(porQ).map(k => porQ[k]), a: Object.keys(porAluno).map(k => porAluno[k]), e: Object.keys(porSemana).map(k => porSemana[k]) };
}

// ---------- lista de alunos por turma ----------
function lerAlunos() {
  const s = aba('Alunos');
  const n = s.getLastRow();
  const out = {};
  if (n < 2) return out;
  s.getRange(2, 1, n - 1, 2).getValues().forEach(r => {
    try { out[String(r[0]).replace(/^'/, '')] = JSON.parse(r[1]); } catch (e) {}
  });
  return out;
}

function salvarAlunos(obj) {
  const s = aba('Alunos');
  if (s.getLastRow() > 1) s.deleteRows(2, s.getLastRow() - 1);
  const linhas = Object.keys(obj).slice(0, 40).map(t => {
    const nomes = (Array.isArray(obj[t]) ? obj[t] : []).map(x => String(x).slice(0, 30)).filter(Boolean).slice(0, 80);
    return [texto(t, 12), JSON.stringify(nomes)];
  }).filter(l => l[0]);
  if (linhas.length) s.getRange(2, 1, linhas.length, 2).setValues(linhas);
}

// ---------- temas ----------
function lerTemas() {
  const s = aba('Temas');
  const n = s.getLastRow();
  if (n < 2) return [];
  return s.getRange(2, 1, n - 1, 3).getValues()
    .map(r => { try { return JSON.parse(r[2]); } catch (e) { return null; } })
    .filter(Boolean);
}

function salvarTema(t) {
  if (!t || !/^c-[a-z0-9]{3,20}$/.test(t.id)) throw new Error('tema inválido');
  const json = JSON.stringify(t);
  if (json.length > 45000) throw new Error('tema grande demais');
  const s = aba('Temas');
  const n = s.getLastRow();
  const ids = n > 1 ? s.getRange(2, 1, n - 1, 1).getValues().map(r => r[0]) : [];
  const linha = [t.id, texto(t.nome, 40), json];
  const i = ids.indexOf(t.id);
  if (i >= 0) s.getRange(i + 2, 1, 1, 3).setValues([linha]); else s.appendRow(linha);
}

function apagarTema(id) {
  const s = aba('Temas');
  const n = s.getLastRow();
  if (n < 2) return;
  const ids = s.getRange(2, 1, n - 1, 1).getValues().map(r => r[0]);
  const i = ids.indexOf(id);
  if (i >= 0) s.deleteRow(i + 2);
}

// ---------- configurações (destaque, temporada, notas) ----------
function lerProp(k) {
  const v = PropertiesService.getScriptProperties().getProperty(k);
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}
function salvarProp(k, v) {
  const j = JSON.stringify(v);
  if (j.length > 8500) throw new Error('grande demais');
  PropertiesService.getScriptProperties().setProperty(k, j);
}

// ---------- jogo ao vivo (sala com código) ----------
function lerCache(k) {
  const v = CacheService.getScriptCache().get(k);
  try { return v ? JSON.parse(v) : null; } catch (e) { return null; }
}

function novaSala() {
  const c = CacheService.getScriptCache();
  let code = '';
  for (let i = 0; i < 30; i++) {
    code = String(Math.floor(1000 + Math.random() * 9000));
    if (!c.get('st:' + code)) break;
  }
  c.put('st:' + code, JSON.stringify({ ph: 'lobby', v: 1 }), 21600);
  c.put('pl:' + code, '{}', 21600);
  return { ok: true, c: code };
}

function entrarNaSala(d) {
  const c = CacheService.getScriptCache();
  const code = String(d.c || '');
  if (!c.get('st:' + code)) return { ok: false, erro: 'sala' };
  const pl = JSON.parse(c.get('pl:' + code) || '{}');
  const id = String(d.id || '').slice(0, 16);
  if (!id) return { ok: false, erro: 'id' };
  if (!pl[id] && Object.keys(pl).length >= 120) return { ok: false, erro: 'cheia' };
  pl[id] = [String(d.n || 'Aluno').slice(0, 30), String(d.t || '').slice(0, 12), String(d.av || '').slice(0, 12)];
  c.put('pl:' + code, JSON.stringify(pl), 21600);
  return { ok: true };
}

function responderAoVivo(d) {
  const c = CacheService.getScriptCache();
  const code = String(d.c || ''), id = String(d.id || '').slice(0, 16), q = Number(d.q);
  if (!code || !id || !(q >= 0)) return { ok: false };
  const k = 'an:' + code + ':' + q + ':' + id;
  if (c.get(k)) return { ok: true, dup: true };
  c.put(k, JSON.stringify([Number(d.k), Math.max(0, Math.min(120000, Number(d.ms) || 0))]), 21600);
  return { ok: true };
}

function lerSala(code, q) {
  const c = CacheService.getScriptCache();
  const pl = JSON.parse(c.get('pl:' + code) || '{}');
  const ans = {};
  if (q >= 0) {
    const ids = Object.keys(pl);
    for (let i = 0; i < ids.length; i += 90) {
      const keys = ids.slice(i, i + 90).map(id => 'an:' + code + ':' + q + ':' + id);
      const got = c.getAll(keys);
      Object.keys(got).forEach(k => { try { ans[k.split(':')[3]] = JSON.parse(got[k]); } catch (e) {} });
    }
  }
  return { ok: true, pl: pl, ans: ans };
}

function saida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
