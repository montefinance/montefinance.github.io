/**
 * MONTE FINANCE — motor (Google Apps Script)
 * Igreja do Monte São Paulo
 *
 * NÃO escreva PINs neste código. Eles ficam em:
 *   Configurações do projeto (engrenagem) › Propriedades do script
 *     PIN_RESPONSAVEL  = PIN usado pelos Responsáveis
 *     PIN_ADMIN        = PIN só do administrador
 *
 * Publicar: Implantar › Nova implantação › App da Web
 *   Executar como: Eu   |   Quem pode acessar: Qualquer pessoa
 */
const VERSAO = 1;
const PLANILHA_ID = '1Dcr5_Bk6OP-FOHDL2Q0zmE5zfLa2ZY-He1MXbdOudpY';
const PASTA_FOTOS_ID = '1Rn7XEfkcXjjijp9QPAYV-asuhiNDV5rr';
const ABA = 'Lançamentos';
const ABA_CFG = 'Config';
const FUSO = 'America/Sao_Paulo';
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
    const papel = papelDoPin(String(req.pin || ''));
    if (!papel) { Utilities.sleep(1500); return saida({ ok: false, erro: 'pin' }); }
    const admin = papel === 'admin';
    switch (req.acao) {
      case 'entrar': return saida({ ok: true, papel: papel, cfg: lerConfig(), versao: VERSAO });
      case 'lancar': return saida(lancar(req.registro || {}, req.fotos || []));
      case 'listar': if (admin) return saida({ ok: true, lista: listar() }); break;
      case 'foto': if (admin) return saida(foto(String(req.id || ''))); break;
      case 'excluir': if (admin) return saida(excluir(String(req.protocolo || ''))); break;
      case 'salvarConfig': if (admin) { salvarConfig(req.cfg || {}); return saida({ ok: true, cfg: lerConfig() }); } break;
    }
    return saida({ ok: false, erro: 'acesso' });
  } catch (err) {
    return saida({ ok: false, erro: 'falha', detalhe: String((err && err.message) || err) });
  }
}

function papelDoPin(pin) {
  if (!pin) return null;
  const p = PropertiesService.getScriptProperties();
  const adm = p.getProperty('PIN_ADMIN'), resp = p.getProperty('PIN_RESPONSAVEL');
  if (adm && pin === adm) return 'admin';
  if (resp && pin === resp) return 'responsavel';
  return null;
}

function planilha() { return SpreadsheetApp.openById(PLANILHA_ID); }
function aba(nome) { return planilha().getSheetByName(nome); }
function saida(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function num(v) { const n = Number(v); return isFinite(n) && n > 0 ? Math.round(n * 100) / 100 : 0; }
function texto(v) { // evita que um texto vire fórmula na planilha
  let s = String(v == null ? '' : v).slice(0, 500);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

/* ---------- configuração (aba Config) ---------- */
function lerConfig() {
  const sh = aba(ABA_CFG);
  const lista = col => sh.getRange(2, col, 200, 1).getValues().map(r => String(r[0]).trim()).filter(Boolean);
  return {
    nome: String(sh.getRange('B1').getValue() || 'Igreja do Monte São Paulo'),
    sigla: String(sh.getRange('B2').getValue() || 'IGMSP'),
    cultos: lista(4),
    campanhas: lista(5)
  };
}

function salvarConfig(c) {
  const sh = aba(ABA_CFG);
  const limpa = a => (Array.isArray(a) ? a : []).map(x => texto(x).trim()).filter(Boolean).slice(0, 150);
  if (c.nome) sh.getRange('B1').setValue(texto(c.nome));
  if (c.sigla) sh.getRange('B2').setValue(String(c.sigla).toUpperCase().replace(/[^A-Z0-9]/g, '').slice(0, 10));
  const cultos = limpa(c.cultos), camp = limpa(c.campanhas);
  if (cultos.length) { sh.getRange(2, 4, 200, 1).clearContent(); sh.getRange(2, 4, cultos.length, 1).setValues(cultos.map(x => [x])); }
  if (camp.length) { sh.getRange(2, 5, 200, 1).clearContent(); sh.getRange(2, 5, camp.length, 1).setValues(camp.map(x => [x])); }
}

/* ---------- lançamentos ---------- */
function cabecalho(sh) {
  const n = Math.max(sh.getLastColumn(), 1);
  return sh.getRange(1, 1, 1, n).getValues()[0].map(String);
}

function lancar(reg, fotos) {
  const d = String(reg.data || '');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return { ok: false, erro: 'data' };
  if (!VALORES.some(k => num(reg[k]) > 0)) return { ok: false, erro: 'valor' };
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = aba(ABA);
    const cfg = lerConfig();
    const sigla = (cfg.sigla || 'IGMSP').toUpperCase().replace(/[^A-Z0-9]/g, '') || 'IGMSP';
    const [y, m, dd] = d.split('-');
    const base = sigla + dd + m + y;
    const cab = cabecalho(sh), cp = cab.indexOf(COLUNAS.protocolo);
    const usados = new Set();
    if (cp >= 0 && sh.getLastRow() > 1) sh.getRange(2, cp + 1, sh.getLastRow() - 1, 1).getValues().forEach(r => usados.add(String(r[0])));
    let prot = base, n = 1;
    while (usados.has(prot)) { n++; prot = base + '-' + ('0' + n).slice(-2); }

    const pasta = DriveApp.getFolderById(PASTA_FOTOS_ID);
    const links = [], ids = [];
    (Array.isArray(fotos) ? fotos : []).slice(0, 10).forEach((b64, i) => {
      const blob = Utilities.newBlob(Utilities.base64Decode(String(b64)), 'image/jpeg', prot + '-' + (i + 1) + '.jpg');
      const f = pasta.createFile(blob);
      ids.push(f.getId()); links.push('https://drive.google.com/file/d/' + f.getId() + '/view');
    });

    const rec = {};
    Object.keys(reg).forEach(k => { if (/^[a-zA-Z][\w]{0,40}$/.test(k) && !(k in COLUNAS && ['protocolo', 'total', 'fotos', 'criadoEm', 'data'].indexOf(k) >= 0)) rec[k] = typeof reg[k] === 'number' ? reg[k] : texto(reg[k]); });
    VALORES.forEach(k => rec[k] = num(reg[k]));
    rec.protocolo = prot;
    rec.data = new Date(Number(y), Number(m) - 1, Number(dd));
    rec.total = Math.round(VALORES.reduce((s, k) => s + rec[k], 0) * 100) / 100;
    rec.fotos = links.join('\n');
    rec.criadoEm = new Date();

    // monta a linha seguindo o cabeçalho; campos novos ganham coluna nova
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
    return { ok: true, protocolo: prot, criadoEm: rec.criadoEm.getTime(), total: rec.total, fotos: ids };
  } finally {
    lock.releaseLock();
  }
}

function listar() {
  const sh = aba(ABA);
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
    return o;
  }).filter(o => o.protocolo);
}

function foto(id) {
  if (!/^[-\w]{20,}$/.test(id)) return { ok: false, erro: 'foto' };
  const f = DriveApp.getFileById(id);
  const pais = f.getParents();
  let ok = false;
  while (pais.hasNext()) if (pais.next().getId() === PASTA_FOTOS_ID) ok = true;
  if (!ok) return { ok: false, erro: 'foto' };
  const b = f.getBlob();
  return { ok: true, mime: b.getContentType(), b64: Utilities.base64Encode(b.getBytes()) };
}

function excluir(prot) {
  const sh = aba(ABA);
  const cab = cabecalho(sh), cp = cab.indexOf(COLUNAS.protocolo);
  if (cp < 0 || sh.getLastRow() < 2) return { ok: false, erro: 'nao_encontrado' };
  const vals = sh.getRange(2, cp + 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]) === prot) { sh.deleteRow(i + 2); return { ok: true }; }
  }
  return { ok: false, erro: 'nao_encontrado' };
}

/** Rode esta função uma vez pelo editor (botão Executar) para autorizar o acesso à planilha e ao Drive. */
function autorizar() {
  Logger.log('Planilha: ' + planilha().getName());
  Logger.log('Pasta de fotos: ' + DriveApp.getFolderById(PASTA_FOTOS_ID).getName());
  const p = PropertiesService.getScriptProperties();
  Logger.log('PIN_RESPONSAVEL definido: ' + !!p.getProperty('PIN_RESPONSAVEL'));
  Logger.log('PIN_ADMIN definido: ' + !!p.getProperty('PIN_ADMIN'));
}
