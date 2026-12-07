// CASA360 V4.0 — servidor Apps Script, vinculado à planilha privada.
// Cole este arquivo em Código.gs. Acrescente a função configurarCasa360 indicada no chat.
const CASA_HTML = 'https://raw.githubusercontent.com/PauloBza/casa360/7969651ad5d0368a5f5cd2f58d48aed4f8dcd6e3/apps-script/app.html';
const CASA_WIDTHS = {'01_FINANCEIRO':18,'02_ESTOQUE':12,'03_MOVIMENTACOES':13,'04_MANUTENCAO':18,'05_CULTIVO':18,'06_ANIMAIS':12,'07_AGENDA':15,'08_PESSOAS':4,'09_PATRIMONIO':13,'10_DOCUMENTOS':14,'11_CAIXA_DE_ENTRADA':13,'12_HISTORICO':10,'13_CONFIGURACOES':6,'14_CONTAS':10,'15_EXTRATOS':12};
const CASA_ACCOUNTS_HEADER = ['id','pessoa_id','nome','instituicao','saldo_inicial_brl','data_saldo_inicial','saldo_extrato_brl','data_saldo_extrato','ativo','observacoes'];
const CASA_MOVES_HEADER = ['id','conta_id','data','direcao','valor_brl','descricao','natureza','status','financeiro_id','entrada_id','origem','observacoes'];
function casaDatabase_() {
  const p = PropertiesService.getScriptProperties();
  const email = String(Session.getActiveUser().getEmail() || '').toLowerCase();
  const allowed = (p.getProperty('CASA_USERS') || '').split(',').map(s=>s.trim().toLowerCase()).filter(Boolean);
  if (!email || !allowed.includes(email)) throw new Error('Conta Google não autorizada para o CASA360.');
  const id = p.getProperty('CASA_DB');
  if (!id) throw new Error('Execute configurarCasa360 no editor primeiro.');
  return SpreadsheetApp.openById(id);
}
function casaRows_(db, name) {
  const width = CASA_WIDTHS[name], s = db.getSheetByName(name);
  if (!width || !s) throw new Error('Aba indisponível: '+name);
  const h = s.getLastRow();
  if (!h) return [];
  const values = s.getRange(1,1,h,width).getValues();
  return values.map((r,i)=>r.map((v,j)=> v instanceof Date ? (/^(data|validade)/.test(String(values[0][j])) ? Utilities.formatDate(v,db.getSpreadsheetTimeZone(),'yyyy-MM-dd') : v.toISOString()) : v));
}
function doGet() {
  casaDatabase_();
  const res = UrlFetchApp.fetch(CASA_HTML, {muteHttpExceptions:true});
  if (res.getResponseCode() !== 200) throw new Error('Não foi possível carregar a versão fixada do CASA360.');
  const html = res.getContentText().replace('<head>', '<head><meta name="casa360-mode" content="apps-script">').replace(/<script src="https:\/\/accounts\.google\.com\/gsi\/client"[^>]*><\/script>/g,'');
  return HtmlService.createHtmlOutput(html).setTitle('CASA360 | Central familiar').addMetaTag('viewport','width=device-width, initial-scale=1');
}
function casaRead(names) {
  const db = casaDatabase_();
  if (!Array.isArray(names) || !names.length || names.length>15 || names.some(n=>!Object.prototype.hasOwnProperty.call(CASA_WIDTHS,n))) throw new Error('Consulta não autorizada.');
  return {valueRanges:names.map(n=>({range:n,values:casaRows_(db,n)}))};
}
function casaSafe_(v) { return typeof v==='string' && v.startsWith('=') ? "'"+v : v; }
function casaAppend(name, row) {
  const db = casaDatabase_();
  if (!Object.prototype.hasOwnProperty.call(CASA_WIDTHS,name) || name==='12_HISTORICO' || !Array.isArray(row) || row.length!==CASA_WIDTHS[name] || typeof row[0]!=='string' || !row[0].trim() || row.some(v=>!['string','number','boolean'].includes(typeof v)||(typeof v==='number'&&!Number.isFinite(v)))) throw new Error('Registro inválido.');
  const lock = LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const existing = casaRows_(db,name);
    if (existing.slice(1).some(r=>r[0]===row[0])) throw new Error('ID já existente; não duplique o registro.');
    if(name==='14_CONTAS' && !casaRows_(db,'08_PESSOAS').slice(1).some(r=>r[0]===row[1])) throw new Error('Titular inválido.');
    if(name==='15_EXTRATOS' && (!casaRows_(db,'14_CONTAS').slice(1).some(r=>r[0]===row[1]) || !/^\d{4}-\d\d-\d\d$/.test(row[2]) || !['ENTRADA','SAIDA'].includes(row[3]) || typeof row[4]!=='number' || row[4]<=0)) throw new Error('Movimentação inválida.');
    db.getSheetByName(name).appendRow(row.map(casaSafe_));
    SpreadsheetApp.flush();
    return {updates:{updatedRows:1}};
  } finally {lock.releaseLock();}
}
function setupCasa360_(cfg) {
  const db=SpreadsheetApp.getActiveSpreadsheet();
  if (!db || db.getName()!=='CASA360_DATABASE') throw new Error('Abra o Apps Script pela planilha CASA360_DATABASE.');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  const created=[];
  try {
    const p=PropertiesService.getScriptProperties();
    const owner=String(Session.getEffectiveUser().getEmail()||'').toLowerCase();
    if (!owner) throw new Error('Não foi possível identificar a conta Google.');
    if (db.getSheetByName('14_CONTAS') || db.getSheetByName('15_EXTRATOS')) throw new Error('Uma aba bancária já existe. Instalação interrompida para não duplicar dados.');
    const fin=casaRows_(db,'01_FINANCEIRO').slice(1).filter(r=>r[0]);
    const inbox=casaRows_(db,'11_CAIXA_DE_ENTRADA').slice(1).filter(r=>r[0]);
    const linked=new Map(inbox.filter(r=>r[9]==='PROCESSADO'&&r[11]).map(r=>[r[11],r]));
    const account='CTA-NU-P001'; const moves=[]; const seen=new Set();
    function add(id,d,dir,v,desc,nature,status,finid,inid,source,obs){
      if(seen.has(id)||!/^\d{4}-\d\d-\d\d$/.test(d)||!Number.isFinite(v)||v<=0||!['ENTRADA','SAIDA'].includes(dir)) throw new Error('Movimentação inválida ou repetida: '+id);
      seen.add(id); moves.push([id,account,d,dir,v,desc,nature,status,finid,inid,source,obs]);
    }
    for(const r of fin){
      const j=JSON.parse(r[17]||'{}'); const inr=linked.get(r[0]); const src=inr?JSON.parse(inr[8]):j;
      if(!String(j.fonte||j.extrato||'').includes('Nubank') || !['RECEITA','DESPESA'].includes(r[4]) || !['PAGO','RECEBIDO'].includes(r[11])) throw new Error('Registro financeiro fora da migração conferida.');
      const tr=src.tipo==='Transferência entre contas próprias';
      add(src.id_movimento||r[0],r[1],r[4]==='RECEITA'?'ENTRADA':'SAIDA',r[9],r[8],tr?'TRANSFERENCIA':r[4],tr?'A_CONCILIAR':'CLASSIFICADO',r[0],inr?inr[0]:'','Nubank pessoal / registro CASA360',tr?'Transferência ao Itaú vinculada ao aluguel: conferir pagamento no destino.':'Migrado do financeiro; não duplicar.');
    }
    for(const r of inbox){
      if(r[9]!=='PENDENTE') continue;
      const j=JSON.parse(r[8]||'{}');
      if(!String(j.extrato).includes('Nubank')||!['ENTRADA','SAÍDA','SAIDA'].includes(j.direcao)) throw new Error('Movimentação pendente fora da migração conferida.');
      const kind=j.tipo==='Transferência entre contas próprias'?'TRANSFERENCIA':j.tipo==='Pagamento de fatura'?'FATURA':j.tipo==='Pagamento de parcela de empréstimo'?'EMPRESTIMO':'A_CLASSIFICAR';
      add(j.id_movimento,j.data,j.direcao==='ENTRADA'?'ENTRADA':'SAIDA',j.valor_brl,r[6],kind,'PENDENTE','',r[0],'Nubank pessoal / Central Dot',r[10]||'');
    }
    const sum=d=>moves.filter(v=>v[3]===d).reduce((s,v)=>s+Math.round(v[4]*100),0);
    if(moves.length!==cfg.count||sum('ENTRADA')!==Math.round(cfg.entries*100)||sum('SAIDA')!==Math.round(cfg.exits*100)||Math.round(cfg.opening*100)+sum('ENTRADA')-sum('SAIDA')!==Math.round(cfg.closing*100)) throw new Error('Os dados mudaram desde a conferência. Nada foi migrado; solicite nova revisão.');
    moves.sort((a,b)=>a[2].localeCompare(b[2])||a[0].localeCompare(b[0]));
    const accounts=[CASA_ACCOUNTS_HEADER,[account,'P001','Nubank pessoal','Nubank',cfg.opening,cfg.start,cfg.closing,cfg.end,true,'Saldos de abertura e fechamento informados pelo Dot; extrato original não conferido independentemente.'],['CTA-ITAU-P001','P001','Itaú pessoal','Itaú','','','','',true,'Conta identificada por transferência; saldo não informado.']];
    const trans=[CASA_MOVES_HEADER,...moves];
    for(const [name,values] of [['14_CONTAS',accounts],['15_EXTRATOS',trans]]){
      const s=db.insertSheet(name); created.push(s);
      s.setFrozenRows(1); s.setHiddenGridlines(true); s.setColumnWidths(1,values[0].length,175);
      if(name==='14_CONTAS'){s.getRange('F:F').setNumberFormat('@');s.getRange('H:H').setNumberFormat('@');s.getRange('E:E').setNumberFormat('#,##0.00');s.getRange('G:G').setNumberFormat('#,##0.00');}
      else {s.getRange('C:C').setNumberFormat('@');s.getRange('E:E').setNumberFormat('#,##0.00');}
      s.getRange(1,1,values.length,values[0].length).setValues(values.map(r=>r.map(casaSafe_)));
      s.getRange(1,1,1,values[0].length).setBackground('#1a1c20').setFontColor('#d5fa49').setFontWeight('bold');
    }
    SpreadsheetApp.flush();
    if(casaRows_(db,'14_CONTAS').length!==accounts.length||casaRows_(db,'15_EXTRATOS').length!==trans.length) throw new Error('Falha na releitura.');
    p.setProperties({'CASA_DB':db.getId(),'CASA_USERS':owner});
    Logger.log('CASA360: '+moves.length+' movimentações instaladas e conciliadas. Abas originais preservadas.');
  } catch(e) {
    for(const s of created.reverse()) {try {db.deleteSheet(s)}catch(ignored){}}
    throw e;
  } finally {lock.releaseLock();}
}
