/**
 * CONTROLE DE DESCARGAS - BRESCO (CD 381)
 * Use uma planilha Google NOVA (não use a da Belolli).
 *
 * PASSO A PASSO
 * 1. Crie a planilha. Menu Extensões > Apps Script, apague tudo e cole este arquivo.
 * 2. Troque a SENHA abaixo. Salve.
 * 3. No topo, escolha a função "configurar" e clique em Executar (autorize).
 *    Ela cria a aba da agenda (se não existir) e a aba "Status Descargas".
 * 4. Cole a agenda na aba "WIP Controle full", a partir da linha 2.
 *    (Se a agenda já existir em outra planilha Google, cole o ID dela em AGENDA_ID.
 *     Precisa ser Planilha Google, não arquivo .xlsx no Drive.)
 * 5. Implantar > Nova implantação > App da Web.
 *    Executar como: Eu. Quem pode acessar: Qualquer pessoa.
 * 6. Copie a URL (termina em /exec) e, no site, aba "Dados", cole a URL e a senha.
 *
 * Ao alterar este código: Implantar > Gerenciar implantações > editar > Nova versão.
 */
const SENHA = 'TROQUE-ESTA-SENHA';
const AGENDA_ID = '';                  // vazio = esta própria planilha
const ABA_AGENDA = 'WIP Controle full';
const ABA_STATUS = 'Status Descargas';
// Planilha das PO complementares (ID do link). NÃO publique este ID no GitHub.
const PO_ID = '';                       // preencha somente no Apps Script
const PO_GID = 0;                      // aba (número depois de gid= no link)
const COLS = ['Chave','Data','Id','Janela','Período','Fornecedor','PO','NF','Volume','Fora da agenda','st','Status','Chegada','Início','Fim','Observação','Atualizado em'];
const NOMES = {ag:'Agendada',ch:'Chegou',ds:'Em conferência',fi:'Finalizada',nc:'Não compareceu',rc:'Recusada'};

function configurar() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!AGENDA_ID && !ss.getSheetByName(ABA_AGENDA)) {
    const sh = ss.insertSheet(ABA_AGENDA);
    sh.appendRow(['Data','Horários','Período','Fornecedor','Volume','NNF','PO SAP','PO SAP 2','PO SAP 3']);
    sh.setFrozenRows(1);
  }
  abaStatus_();
}

function doGet(e) {
  try {
    const p = e.parameter;
    if (p.token !== SENHA) return json_({ok:false, erro:'senha incorreta'});
    if (p.action === 'dia') {
      const itens = agenda_(p.data, p.data), status = {}, extras = [];
      registros_().filter(r => r.d === p.data).forEach(r => r.extra ? extras.push(r) : status[r.id] = r);
      let avisoPo = '';
      try {
        const comp = complementares_(p.data);
        itens.concat(extras).forEach(x => x.comp = comp.filter(c => mesmoForn_(c.forn, x.forn)));
      } catch (err) { avisoPo = String(err.message || err); }
      return json_({ok:true, itens:itens, status:status, extras:extras, avisoPo:avisoPo});
    }
    if (p.action === 'periodo') {
      const itens = agenda_(p.ini, p.fim), status = {}, extras = [];
      registros_().filter(r => r.d >= p.ini && r.d <= p.fim)
        .forEach(r => r.extra ? extras.push(r) : status[r.d + '|' + r.id] = r);
      return json_({ok:true, itens:itens, status:status, extras:extras});
    }
    return json_({ok:false, erro:'ação desconhecida'});
  } catch (err) { return json_({ok:false, erro:String(err.message || err)}); }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const o = JSON.parse(e.postData.contents);
    if (o.token !== SENHA) return json_({ok:false, erro:'senha incorreta'});
    lock.waitLock(20000);
    const sh = abaStatus_(), chave = o.data + '|' + o.id, n = sh.getLastRow();
    const chaves = n > 1 ? sh.getRange(2, 1, n - 1, 1).getDisplayValues().map(r => r[0]) : [];
    const i = chaves.indexOf(chave);
    if (o.action === 'del') {
      if (i >= 0) sh.deleteRow(i + 2);
    } else if (o.action === 'set') {
      const linha = [chave, o.data, o.id, o.jan, o.per, o.forn, o.po, o.nf, o.vol,
        o.extra ? 'SIM' : 'NÃO', o.st, NOMES[o.st], o.tc, o.ti, o.tf, o.obs,
        Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm:ss')]
        .map(v => v == null ? '' : String(v));
      const alvo = sh.getRange(i >= 0 ? i + 2 : n + 1, 1, 1, COLS.length);
      alvo.setNumberFormat('@').setValues([linha]);
    } else return json_({ok:false, erro:'ação desconhecida'});
    SpreadsheetApp.flush();
    return json_({ok:true});
  } catch (err) { return json_({ok:false, erro:String(err.message || err)}); }
  finally { lock.releaseLock(); }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function abaStatus_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ABA_STATUS);
  if (!sh) {
    sh = ss.insertSheet(ABA_STATUS);
    sh.appendRow(COLS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function registros_() {
  const v = abaStatus_().getDataRange().getDisplayValues().slice(1);
  return v.map(r => ({d:r[1], id:r[2], forn:r[5], po:r[6], extra:r[9] === 'SIM',
    st:r[10], tc:r[12], ti:r[13], tf:r[14], obs:r[15]}));
}

function norm_(s) {
  return String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[^a-z0-9]/g, '');
}

function data_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : null;
}

function agenda_(ini, fim) {
  const ss = AGENDA_ID ? SpreadsheetApp.openById(AGENDA_ID) : SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(ABA_AGENDA);
  if (!sh) throw new Error('não encontrei a aba "' + ABA_AGENDA + '"');
  const faixa = sh.getDataRange(), val = faixa.getValues(), txt = faixa.getDisplayValues();
  const tz = ss.getSpreadsheetTimeZone();
  let h = -1;
  for (let i = 0; i < Math.min(val.length, 15); i++) {
    const n = val[i].map(norm_);
    if (n.indexOf('data') >= 0 && ['horarios','periodo','fonecedor','fornecedor'].some(x => n.indexOf(x) >= 0)) { h = i; break; }
  }
  if (h < 0) throw new Error('não encontrei o cabeçalho (Data / Horários / Fornecedor)');
  const hd = val[h].map(norm_);
  const ix = function () { for (const x of arguments) { const i = hd.indexOf(x); if (i >= 0) return i; } return -1; };
  const c = {jan:ix('horarios','horario','janela'), dat:ix('data'), per:ix('periodo'), frn:ix('fonecedor','fornecedor'),
    vol:ix('volume'), nf:ix('nnf','nf'), po:ix('posap','po','numerosap','nsap'), po2:ix('posap2'), po3:ix('posap3')};
  const cel = (r, i) => i >= 0 ? String(txt[r][i]).trim() : '';
  const out = [], vistos = {};
  for (let r = h + 1; r < val.length; r++) {
    const d = data_(val[r][c.dat], tz), forn = cel(r, c.frn).replace(/\s+/g, ' ');
    if (!d || !forn || d < ini || d > fim) continue;
    const jan = cel(r, c.jan);
    const base = jan + '|' + forn, k = d + '|' + base;
    vistos[k] = (vistos[k] || 0) + 1;
    const pos = [c.po, c.po2, c.po3].map(i => cel(r, i)).filter(p => p && p !== '0' && p !== '-');
    out.push({d:d, id:'a|' + base + '|' + vistos[k], jan:jan, per:cel(r, c.per), forn:forn,
      vol:cel(r, c.vol), nf:cel(r, c.nf), po:pos.filter((p, i) => pos.indexOf(p) === i).join(' / ')});
  }
  return out;
}

// Pendentes (status diferente de "Lançado em sistema") até o dia, mais as solicitadas no próprio dia.
function complementares_(dia) {
  if (!PO_ID) return [];
  const ss = SpreadsheetApp.openById(PO_ID);
  const sh = ss.getSheets().filter(s => s.getSheetId() === PO_GID)[0];
  if (!sh) throw new Error('aba das PO complementares não encontrada');
  const faixa = sh.getDataRange(), val = faixa.getValues(), txt = faixa.getDisplayValues();
  let h = -1;
  for (let i = 0; i < Math.min(val.length, 15); i++) {
    const n = val[i].map(norm_);
    if (n.indexOf('fornecedor') >= 0 && n.indexOf('pocomplementar') >= 0) { h = i; break; }
  }
  if (h < 0) throw new Error('não encontrei as colunas Fornecedor / PO Complementar');
  const hd = val[h].map(norm_), col = nome => hd.indexOf(nome);
  const c = {dat:col('datadasolicitacao'), loja:col('loja'), frn:col('fornecedor'), po:col('pocomplementar'), st:col('status')};
  const cel = (r, i) => i >= 0 ? String(txt[r][i]).trim() : '';
  const grupos = {};
  for (let r = h + 1; r < val.length; r++) {
    const forn = cel(r, c.frn), po = cel(r, c.po), st = cel(r, c.st), loja = norm_(cel(r, c.loja));
    const d = c.dat >= 0 ? data_(val[r][c.dat], ss.getSpreadsheetTimeZone()) : null;
    if (!forn || (!po && !st) || (loja && loja.indexOf('bresco') < 0)) continue;
    const pendente = norm_(st) !== 'lancadoemsistema';
    if (d !== dia && !(pendente && (!d || d < dia))) continue;
    const num = /\d{6,}/.test(po) ? po : '';
    const k = [norm_(forn), num, norm_(st || po), d].join('|');
    if (!grupos[k]) grupos[k] = {forn:forn, po:num, st:st || po, d:d || '', n:0};
    grupos[k].n++;
  }
  return Object.keys(grupos).map(k => grupos[k]);
}

function mesmoForn_(a, b) {
  const f = s => norm_(s).replace('nesltle', 'nestle');
  const x = f(a), y = f(b);
  return x === y || (Math.min(x.length, y.length) >= 4 && (x.indexOf(y) >= 0 || y.indexOf(x) >= 0));
}
