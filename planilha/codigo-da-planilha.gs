// =====================================================
// ARENA BIO: servidor do ranking online (Google Planilhas)
// =====================================================
// 1) Troque a chave abaixo por uma senha só sua.
//    Ela é a "chave do professor" que abre a Área do professor no app.
const CHAVE_PROFESSOR = 'troque-esta-chave';
// 2) Salve, clique em Implantar > Nova implantação > App da Web,
//    Executar como: Eu | Quem pode acessar: Qualquer pessoa.
// 3) Copie o endereço que termina em /exec e cole no arquivo config.js.
// =====================================================

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.a === 'rank') return saida({ ok: true, scores: lerPontuacoes() });
  if (p.a === 'temas') return saida({ ok: true, temas: lerTemas(), pin: lerDestaque() });
  if (p.a === 'check') return saida({ ok: p.k === CHAVE_PROFESSOR });
  return saida({ ok: true, app: 'Arena Bio' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.a === 'scores') return saida({ ok: true, n: gravarPontuacoes(d.list || []) });
    if (d.k !== CHAVE_PROFESSOR) return saida({ ok: false, erro: 'chave' });
    if (d.a === 'tema') { salvarTema(d.tema); return saida({ ok: true }); }
    if (d.a === 'deltema') { apagarTema(d.id); return saida({ ok: true }); }
    if (d.a === 'pin') {
      PropertiesService.getScriptProperties().setProperty('destaque', JSON.stringify(d.pin || null));
      return saida({ ok: true });
    }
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

function aba(nome) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName(nome);
  if (!s) {
    s = ss.insertSheet(nome);
    if (nome === 'Pontuacoes') s.appendRow(['Data', 'Nome', 'Turma', 'Jogo', 'Tema', 'Pontos', 'Id']);
    if (nome === 'Temas') s.appendRow(['Id', 'Nome', 'Conteudo']);
  }
  return s;
}

function texto(v, n) {
  v = String(v == null ? '' : v).slice(0, n);
  return /^[=+\-@]/.test(v) ? "'" + v : v; // evita fórmulas na planilha
}

function lerPontuacoes() {
  const s = aba('Pontuacoes');
  const n = s.getLastRow();
  if (n < 2) return [];
  const ini = Math.max(2, n - 9999);
  return s.getRange(ini, 1, n - ini + 1, 7).getValues().map(r => ({
    n: String(r[1]), t: String(r[2]), g: String(r[3]), m: String(r[4] || 'todos'),
    s: Number(r[5]) || 0, d: Number(r[6]) || 0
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
      s: Math.max(0, Math.min(100000, Math.round(Number(r.s) || 0))), d: Number(r.d) || Date.now()
    };
    if (!x.n || existentes.has(chave(x))) return;
    existentes.add(chave(x));
    novas.push([new Date(x.d), texto(x.n, 30), texto(x.t, 12), x.g, x.m, x.s, x.d]);
  });
  if (novas.length) s.getRange(s.getLastRow() + 1, 1, novas.length, 7).setValues(novas);
  return novas.length;
}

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

function lerDestaque() {
  const v = PropertiesService.getScriptProperties().getProperty('destaque');
  return v ? JSON.parse(v) : null;
}

function saida(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
