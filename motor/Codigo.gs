/**
 * MONTE FINANCE — motor (Google Apps Script) — versão 2, várias igrejas
 *
 * NÃO escreva PINs neste código. Eles ficam em:
 *   Configurações do projeto (engrenagem) › Propriedades do script
 *     PIN_ADMIN_GERAL                     = administrador geral (todas as igrejas)
 *     PIN_IGMSP_RESP   / PIN_IGMSP_ADMIN  = São Paulo   (PIN_RESPONSAVEL / PIN_ADMIN antigos também valem)
 *     PIN_IGMARA_RESP  / PIN_IGMARA_ADMIN = Arapongas
 *     PIN_IGMMGA_RESP  / PIN_IGMMGA_ADMIN = Maringá
 *     PIN_MALPHA_RESP  / PIN_MALPHA_ADMIN = Alphaville
 *   Use um PIN diferente para cada um.
 *
 * Ao excluir um lançamento pelo app, ele vai para a aba "Excluídos" da planilha da igreja (nada se perde).
 *
 * Publicar: Implantar › Gerenciar implantações › editar › Versão: Nova versão › Implantar
 */
const VERSAO = 2;
const FUSO = 'America/Sao_Paulo';
const IGREJAS = {
  IGMSP:  { nome: 'Igreja do Monte São Paulo', planilha: '1Dcr5_Bk6OP-FOHDL2Q0zmE5zfLa2ZY-He1MXbdOudpY', fotos: '1Rn7XEfkcXjjijp9QPAYV-asuhiNDV5rr' },
  IGMARA: { nome: 'Igreja do Monte Arapongas', planilha: '1Db8OK0kk4vmYIXhmL1gmqGy2YSItkZRgd_b31hDuPrA', fotos: '1Y--bOzcagTEJb9uZxmoClpsZmURNG-tv' },
  IGMMGA: { nome: 'Igreja do Monte Maringá',   planilha: '156_BnM07VLS2CF_5wQda7ZFwfazk3B2zeV6qQBExOKQ', fotos: '1k1QSxElVUZnOrDS8xjMrS84ibqW8nZNV' },
  MALPHA: { nome: 'Monte Alphaville',          planilha: '14plWKXhjrM3-V50P4jxejHAQ3Q2hO4xTxkFI9tR9xs0', fotos: '1ov7Qi4iO7ZzdBJSlcKzJn4duUy7GRf6g' }
};
const ABA = 'Lançamentos';
const ABA_CFG = 'Config';
const ABA_EXCLUIDOS = 'Excluídos';
const AVULSO = 'Avulso';
// nome da coluna na planilha para cada campo; campos novos viram colunas novas sozinhos
const COLUNAS = {
  protocolo: 'Protocolo', data: 'Data', culto: 'Culto', campanha: 'Classificação',
  dinheiro: 'Dinheiro', maquina: 'Máquina', moedas: 'Moedas', pix: 'PIX', total: 'Total',
  responsavel: 'Responsável', conferente: 'Conferente', obs: 'Observação',
  fotos: 'Fotos', criadoEm: 'Registrado em'
};
const VALORES = ['dinheiro', 'maquina', 'moedas', 'pix'];

function doGet() {
  return saida({ ok: true, app: 'Monte Finance', versao: VERSAO });
}

function doPost(e) {
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ac = acesso(String(req.pin || ''));
    if (!ac) { Utilities.sleep(1500); return saida({ ok: false, erro: 'pin' }); }
    const geral = ac.papel === 'geral', admin = geral || ac.papel === 'admin';
    // igreja da operação: fixa pelo PIN; o admin geral escolhe
    let ig = ac.igreja;
    if (geral) ig = IGREJAS[req.igreja] ? req.igreja : (req.igreja === 'TODAS' ? 'TODAS' : 'IGMSP');
    const especifica = ig !== 'TODAS';
    switch (req.acao) {
      case 'entrar': {
        const base = especifica ? ig : 'IGMSP';
        const r = { ok: true, papel: ac.papel, igreja: base, nomeIgreja: IGREJAS[base].nome, cfg: lerConfig(base), versao: VERSAO };
        if (geral) r.igrejas = Object.keys(IGREJAS).map(s => ({ sigla: s, nome: IGREJAS[s].nome }));
        return saida(r);
      }
      case 'lancar':
        if (!especifica) return saida({ ok: false, erro: 'igreja' });
        return saida(lancar(ig, req.registro || {}, req.fotos || []));
      case 'listar':
        if (!admin) break;
        return saida({ ok: true, lista: especifica ? listar(ig) : Object.keys(IGREJAS).reduce((a, s) => a.concat(listar(s)), []) });
      case 'foto':
        if (!admin) break;
        return saida(foto(geral && IGREJAS[req.igrejaRegistro] ? req.igrejaRegistro : (especifica ? ig : ''), String(req.id || '')));
      case 'excluir':
        if (!admin) break;
        return saida(excluir(geral && IGREJAS[req.igrejaRegistro] ? req.igrejaRegistro : (especifica ? ig : ''), String(req.protocolo || ''), geral ? 'Adm geral' : 'Adm local (' + ac.igreja + ')'));
      case 'salvarConfig':
        if (!admin || !especifica) break;
        salvarConfig(ig, req.cfg || {});
        return saida({ ok: true, cfg: lerConfig(ig) });
    }
    return saida({ ok: false, erro: 'acesso' });
  } catch (err) {
    return saida({ ok: false, erro: 'falha', detalhe: String((err && err.message) || err) });
  }
}

function acesso(pin) {
  if (!pin) return null;
  const p = PropertiesService.getScriptProperties().getProperties();
  if (p.PIN_ADMIN_GERAL && pin === p.PIN_ADMIN_GERAL) return { papel: 'geral', igreja: null };
  for (const s of Object.keys(IGREJAS)) {
    const adm = p['PIN_' + s + '_ADMIN'] || (s === 'IGMSP' ? p.PIN_ADMIN : '');
    const resp = p['PIN_' + s + '_RESP'] || (s === 'IGMSP' ? p.PIN_RESPONSAVEL : '');
    if (adm && pin === adm) return { papel: 'admin', igreja: s };
    if (resp && pin === resp) return { papel: 'responsavel', igreja: s };
  }
  return null;
}

function aba(ig, nome) { return SpreadsheetApp.openById(IGREJAS[ig].planilha).getSheetByName(nome); }
function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function num(v) { const n = Number(v); return isFinite(n) && n > 0 ? Math.round(n * 100) / 100 : 0; }
function texto(v) { // evita que um texto vire fórmula na planilha
  let s = String(v == null ? '' : v).slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

/* ---------- configuração (aba Config de cada igreja) ---------- */
function lerConfig(ig) {
  const sh = aba(ig, ABA_CFG);
  const lista = col => sh.getRange(2, col, 200, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
  const cultos = lista(4);
  if (cultos.indexOf(AVULSO) < 0) cultos.push(AVULSO);
  return { nome: String(sh.getRange('B1').getValue() || IGREJAS[ig].nome), sigla: ig, cultos: cultos, campanhas: lista(5) };
}

function salvarConfig(ig, c) {
  const sh = aba(ig, ABA_CFG);
  const limpa = a => (Array.isArray(a) ? a : []).map(x => texto(x).trim()).filter(Boolean).slice(0, 150);
  if (c.nome) sh.getRange('B1').setValue(texto(c.nome));
  const cultos = limpa(c.cultos), camp = limpa(c.campanhas);
  if (cultos.length) { if (cultos.indexOf(AVULSO) < 0) cultos.push(AVULSO); sh.getRange(2, 4, 200, 1).clearContent(); sh.getRange(2, 4, cultos.length, 1).setValues(cultos.map(x => [x])); }
  if (camp.length) { sh.getRange(2, 5, 200, 1).clearContent(); sh.getRange(2, 5, camp.length, 1).setValues(camp.map(x => [x])); }
}

/* ---------- lançamentos ---------- */
function cabecalho(sh) {
  const n = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, n).getValues()[0].map(String);
}

function lancar(ig, reg, fotos) {
  const d = String(reg.data || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return { ok: false, erro: 'data' };
  if (!VALORES.some(k => num(reg[k]) > 0)) return { ok: false, erro: 'valor' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = aba(ig, ABA);
    const [y, m, dd] = d.split('-');
    const base = ig + dd + m + y;
    const cab = cabecalho(sh), cp = cab.indexOf(COLUNAS.protocolo);
    const usados = new Set();
    if (cp >= 0 && sh.getLastRow() > 1) sh.getRange(2, cp + 1, sh.getLastRow() - 1, 1).getValues().forEach(r => usados.add(String(r[0])));
    let prot = base, n = 1;
    while (usados.has(prot)) { n++; prot = base + '-' + ('0' + n).slice(-2); }

    const pasta = DriveApp.getFolderById(IGREJAS[ig].fotos);
    const links = [], ids = [];
    (Array.isArray(fotos) ? fotos : []).slice(0, 10).forEach((b64, i) => {
      const blob = Utilities.newBlob(Utilities.base64Decode(String(b64)), 'image/jpeg', prot + '-' + (i + 1) + '.jpg');
      const f = pasta.createFile(blob);
      ids.push(f.getId()); links.push('https://drive.google.com/file/d/' + f.getId() + '/view');
    });

    const rec = {};
    const reservados = ['protocolo', 'total', 'fotos', 'criadoEm', 'data', 'igreja'];
    Object.keys(reg).forEach(k => { if (/^[a-zA-Z][\w]{0,40}$/.test(k) && reservados.indexOf(k) < 0) rec[k] = typeof reg[k] === 'number' ? reg[k] : texto(reg[k]); });
    VALORES.forEach(k => rec[k] = num(reg[k]));
    rec.protocolo = prot;
    rec.data = new Date(Number(y), Number(m) - 1, Number(dd));
    rec.total = Math.round(VALORES.reduce((s, k) => s + rec[k], 0) * 100) / 100;
    rec.fotos = links.join('\n');
    rec.criadoEm = new Date();

    Object.keys(rec).forEach(k => {
      const t = COLUNAS[k] || k;
      if (cab.indexOf(t) < 0) { cab.push(t); sh.getRange(1, cab.length).setValue(t).setFontWeight('bold'); }
    });
    const linha = cab.map(t => {
      const k = Object.keys(COLUNAS).find(c => COLUNAS[c] === t) || t;
      return k in rec ? rec[k] : '';
    });
    sh.appendRow(linha);
    const r = sh.getLastRow(), cd = cab.indexOf(COLUNAS.data), cc = cab.indexOf(COLUNAS.criadoEm);
    if (cd >= 0) sh.getRange(r, cd + 1).setNumberFormat('dd/MM/yyyy');
    if (cc >= 0) sh.getRange(r, cc + 1).setNumberFormat('dd/MM/yyyy HH:mm');
    VALORES.concat(['total']).forEach(k => { const i = cab.indexOf(COLUNAS[k]); if (i >= 0) sh.getRange(r, i + 1).setNumberFormat('"R$" #,##0.00'); });
    return { ok: true, igreja: ig, protocolo: prot, criadoEm: rec.criadoEm.getTime(), total: rec.total, fotos: ids };
  } finally {
    lock.releaseLock();
  }
}

function listar(ig) {
  const sh = aba(ig, ABA);
  if (sh.getLastRow() < 2) return [];
  const cab = cabecalho(sh);
  const chave = t => Object.keys(COLUNAS).find(c => COLUNAS[c] === t) || t;
  return sh.getRange(2, 1, sh.getLastRow() - 1, cab.length).getValues().map(row => {
    const o = {};
    cab.forEach((t, i) => {
      const k = chave(t); let v = row[i];
      if (v instanceof Date) v = k === 'data' ? Utilities.formatDate(v, FUSO, 'yyyy-MM-dd') : v.getTime();
      o[k] = v;
    });
    o.fotos = String(o.fotos || '').match(/[-\w]{25,}/g) || [];
    VALORES.concat(['total']).forEach(k => o[k] = Number(o[k]) || 0);
    o.igreja = ig;
    return o;
  }).filter(o => o.protocolo);
}

function foto(ig, id) {
  if (!IGREJAS[ig] || !/^[-\w]{20,}$/.test(id)) return { ok: false, erro: 'foto' };
  const f = DriveApp.getFileById(id);
  const pais = f.getParents();
  let ok = false;
  while (pais.hasNext()) if (pais.next().getId() === IGREJAS[ig].fotos) ok = true;
  if (!ok) return { ok: false, erro: 'foto' };
  const b = f.getBlob();
  return { ok: true, mime: b.getContentType(), b64: Utilities.base64Encode(b.getBytes()) };
}

function excluir(ig, prot, quem) {
  if (!IGREJAS[ig]) return { ok: false, erro: 'igreja' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = aba(ig, ABA);
    const cab = cabecalho(sh), cp = cab.indexOf(COLUNAS.protocolo);
    if (cp < 0 || sh.getLastRow() < 2) return { ok: false, erro: 'nao_encontrado' };
    const vals = sh.getRange(2, cp + 1, sh.getLastRow() - 1, 1).getValues();
    for (let i = vals.length - 1; i >= 0; i--) {
      if (String(vals[i][0]) !== prot) continue;
      const linha = sh.getRange(i + 2, 1, 1, cab.length).getValues()[0];
      // guarda uma cópia na aba "Excluídos" antes de tirar da lista
      const ss = SpreadsheetApp.openById(IGREJAS[ig].planilha);
      let ex = ss.getSheetByName(ABA_EXCLUIDOS);
      if (!ex) ex = ss.insertSheet(ABA_EXCLUIDOS);
      const cabEx = cab.concat(['Excluído em', 'Excluído por']);
      if (ex.getLastRow() < 1) { ex.getRange(1, 1, 1, cabEx.length).setValues([cabEx]).setFontWeight('bold'); ex.setFrozenRows(1); }
      ex.appendRow(linha.concat([new Date(), quem || '']));
      const r = ex.getLastRow();
      const cd = cab.indexOf(COLUNAS.data), cc = cab.indexOf(COLUNAS.criadoEm);
      if (cd >= 0) ex.getRange(r, cd + 1).setNumberFormat('dd/MM/yyyy');
      if (cc >= 0) ex.getRange(r, cc + 1).setNumberFormat('dd/MM/yyyy HH:mm');
      ex.getRange(r, cabEx.length - 1).setNumberFormat('dd/MM/yyyy HH:mm');
      VALORES.concat(['total']).forEach(k => { const j = cab.indexOf(COLUNAS[k]); if (j >= 0) ex.getRange(r, j + 1).setNumberFormat('"R$" #,##0.00'); });
      sh.deleteRow(i + 2);
      return { ok: true };
    }
    return { ok: false, erro: 'nao_encontrado' };
  } finally {
    lock.releaseLock();
  }
}

/** Rode pelo editor (Executar) para autorizar e conferir planilhas, pastas e PINs. */
function autorizar() {
  const p = PropertiesService.getScriptProperties().getProperties();
  Logger.log('PIN_ADMIN_GERAL definido: ' + !!p.PIN_ADMIN_GERAL);
  Object.keys(IGREJAS).forEach(s => {
    Logger.log(s + ': planilha "' + SpreadsheetApp.openById(IGREJAS[s].planilha).getName() + '", fotos "' + DriveApp.getFolderById(IGREJAS[s].fotos).getName() + '"' +
      ' | RESP: ' + !!(p['PIN_' + s + '_RESP'] || (s === 'IGMSP' && p.PIN_RESPONSAVEL)) + ' | ADMIN: ' + !!(p['PIN_' + s + '_ADMIN'] || (s === 'IGMSP' && p.PIN_ADMIN)));
  });
}
