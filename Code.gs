/**
 * ระบบแจ้งแก้ไขเอกสาร (บัญชี ⇄ จัดซื้อ) · บริษัท ศรีชลธร จำกัด
 * Google Apps Script — Backend
 *
 * วิธีติดตั้ง:
 * 1. เปิด Google Sheet → Extensions → Apps Script → วางโค้ดนี้
 * 2. Run setup() ครั้งเดียว
 * 3. Deploy → New deployment → Web app → Execute as Me / Anyone
 * 4. ใส่ URL ใน Configure sheet → APP_BASE_URL
 * 5. LINE Developer Console → Webhook URL = <Deployment URL>?p=webhook
 *
 * Workflow:  pending_ack → in_progress → pending_clear_received → cleared
 * LINE:      Create → 1:1 จัดซื้อ | Ack → 1:1 บัญชี | Receive/Clear → คิว (กด "ส่ง LINE วันนี้")
 *
 * Employee sheet columns:
 *   A=id, B=name, C=role (acc|pur|admin), D=nickname, E=active(TRUE/FALSE),
 *   F=email, G=line_user_id
 */

function CFG() {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Configure');
    if (!sh) { console.warn('CFG: ไม่พบ sheet "Configure"'); return {}; }
    const data = sh.getDataRange().getValues();
    const out = {};
    for (let i = 1; i < data.length; i++) {
      if (data[i][0]) out[data[i][0]] = data[i][1];
    }
    return out;
  } catch(e) { console.error('CFG error:', e); return {}; }
}

// ==================== DIAGNOSTIC ====================
/**
 * เรียก testDiagnose() ใน Apps Script editor เพื่อตรวจสอบ
 * ดูผลที่ View → Logs (Ctrl+Enter)
 */
function testDiagnose() {
  const ss = SpreadsheetApp.getActive();
  const required = ['Document','Employee','Configure','company','Project'];
  const results = [];
  required.forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh) {
      results.push(`❌ "${name}" — ไม่พบ sheet นี้`);
    } else {
      results.push(`✅ "${name}" — ${sh.getLastRow()} แถว, ${sh.getLastColumn()} คอลัมน์`);
    }
  });
  // ตรวจ Configure keys
  const cfg = CFG();
  const cfgKeys = ['APP_BASE_URL','LINE_CHANNEL_ACCESS_TOKEN','LINE_GROUP_ID','ENABLE_LINE_NOTIFICATION'];
  cfgKeys.forEach(k => {
    results.push(cfg[k] ? `⚙️ ${k} = "${String(cfg[k]).slice(0,30)}..."` : `⚠️ ${k} — ยังไม่ได้ตั้งค่า`);
  });
  // ตรวจ Employee
  const eSh = ss.getSheetByName('Employee');
  if (eSh && eSh.getLastRow() > 1) {
    const eData = eSh.getRange(2, 1, eSh.getLastRow()-1, Math.max(eSh.getLastColumn(),7)).getValues();
    const emps = eData.filter(r => r[1] && (r[4] === true || r[4] === 'TRUE'));
    results.push(`👥 Employee ที่ active: ${emps.length} คน (role acc/pur/admin)`);
    emps.forEach(r => results.push(`   · ${r[1]} [${r[2]}] line=${r[6]||'(ว่าง)'}`));
  } else {
    results.push(`⚠️ Employee sheet ว่างเปล่า — กรุณาเพิ่มข้อมูล`);
  }
  const log = results.join('\n');
  console.log(log);
  // แสดง popup ด้วย
  try {
    SpreadsheetApp.getUi().alert('ผลการตรวจสอบ\n\n' + log);
  } catch(e) { /* running from script editor */ }
  return log;
}

// ==================== ENTRY POINTS ====================
function doGet(e) {
  const p = (e.parameter && e.parameter.p) || '';
  const page = (e.parameter && e.parameter.page) || '';
  if (p === 'health') {
    return ContentService.createTextOutput(JSON.stringify({ ok: true, app: 'SCT-DocCorrection', time: new Date().toISOString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (page === 'mobile' || p === 'mobile') {
    return HtmlService.createHtmlOutputFromFile('doc-correction-mobile')
      .setTitle('แจ้งแก้ไขเอกสาร · Mobile')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width,initial-scale=1.0,user-scalable=no');
  }
  return HtmlService.createHtmlOutputFromFile('doc-correction-app')
    .setTitle('ระบบแจ้งแก้ไขเอกสาร · ศรีชลธร')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function doPost(e) {
  const cfg = CFG();
  try {
    const path = (e.parameter && e.parameter.p) || '';
    const payload = e.postData ? JSON.parse(e.postData.contents || '{}') : {};
    if (path !== 'webhook' && cfg.API_KEY && payload.api_key !== cfg.API_KEY) {
      return jsonOut({ ok: false, error: 'Unauthorized' });
    }
    let result;
    switch (path) {
      case 'create':  result = createDoc(payload); break;
      case 'ack':     result = updateStatus(payload, 'pending_ack', 'in_progress', 'ack'); break;
      case 'receive': result = updateStatus(payload, 'in_progress', 'pending_clear_received', 'receive'); break;
      case 'clear':   result = updateStatus(payload, 'pending_clear_received', 'cleared', 'clear'); break;
      case 'urgent':  result = sendUrgentDigest(payload); break;
      case 'webhook': result = handleLineWebhook(payload); break;
      default:        result = { ok: false, error: 'Unknown endpoint: ' + path };
    }
    return jsonOut(result);
  } catch (err) {
    console.error(err);
    return jsonOut({ ok: false, error: String(err) });
  }
}

function jsonOut(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ==================== WRAPPERS (google.script.run) ====================
function doAction(action, docId, actor) {
  const payload = { id: docId, actor: actor };
  switch (action) {
    case 'ack':     return updateStatus(payload, 'pending_ack', 'in_progress', 'ack');
    case 'receive': return updateStatus(payload, 'in_progress', 'pending_clear_received', 'receive');
    case 'clear':   return updateStatus(payload, 'pending_clear_received', 'cleared', 'clear');
    default: return { ok: false, error: 'unknown action: ' + action };
  }
}

function sendLineNow(note) {
  return sendUrgentDigest({ note: note || '' });
}

function getPendingDigestCount() {
  const props = PropertiesService.getScriptProperties();
  const key = 'digest_' + new Date().toISOString().slice(0, 10);
  const arr = JSON.parse(props.getProperty(key) || '[]');
  return { ok: true, count: arr.length };
}

// ==================== MASTER DATA ====================
function getMasters() {
  const ss = SpreadsheetApp.getActive();

  // Companies
  const cData = ss.getSheetByName('company').getDataRange().getValues();
  const companies = [];
  for (let i = 1; i < cData.length; i++) {
    if (cData[i][1] && (cData[i][2] === true || cData[i][2] === 'TRUE')) companies.push(String(cData[i][1]).trim());
  }

  // Projects
  const pData = ss.getSheetByName('Project').getDataRange().getValues();
  const projects = [];
  for (let i = 1; i < pData.length; i++) {
    const name = pData[i][1], active = pData[i][2], owner = pData[i][3];
    if (name && (active === true || active === 'TRUE')) {
      projects.push({ name: String(name).trim(), owner: owner ? String(owner).trim() : '' });
    }
  }

  // Employees — รองรับ role: acc | pur | admin
  const eSh = ss.getSheetByName('Employee');
  const acc = [], pur = [], employees = [];
  if (eSh && eSh.getLastRow() > 1) {
    const numCols = Math.max(eSh.getLastColumn(), 7);
    const eData = eSh.getRange(2, 1, eSh.getLastRow() - 1, numCols).getValues();
    for (let i = 0; i < eData.length; i++) {
      const name   = eData[i][1];
      const role   = String(eData[i][2] || '').toLowerCase().trim();
      const active = eData[i][4];
      if (!name || !(active === true || active === 'TRUE')) continue;
      const empName = String(name).trim();
      employees.push({ name: empName, role: role });
      if (role === 'acc')   acc.push(empName);
      if (role === 'pur')   pur.push(empName);
    }
  }

  // Documents (20 cols)
  const dSh = ss.getSheetByName('Document');
  const docs = [];
  if (dSh.getLastRow() > 1) {
    dSh.getRange(2, 1, dSh.getLastRow() - 1, 20).getValues().forEach(r => {
      if (!r[0]) return;
      docs.push({
        id: r[0],
        date: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Asia/Bangkok', 'yyyy-MM-dd') : String(r[1] || '').slice(0, 10),
        inv: r[2], before: Number(r[3] || 0), vat: Number(r[4] || 0), total: Number(r[5] || 0),
        company: r[6], project: r[7], assigned: r[8], detail: r[9], link: r[10],
        status: r[11] || 'pending_ack', created_by: r[12],
        ack_by: r[14] || '', ack_at: r[15] instanceof Date ? Utilities.formatDate(r[15], 'Asia/Bangkok', 'dd/MM HH:mm') : '',
        receive_by: r[16] || '', receive_at: r[17] instanceof Date ? Utilities.formatDate(r[17], 'Asia/Bangkok', 'dd/MM HH:mm') : '',
        clear_by: r[18] || '', clear_at: r[19] instanceof Date ? Utilities.formatDate(r[19], 'Asia/Bangkok', 'dd/MM HH:mm') : ''
      });
    });
  }

  return { companies, projects, acc, pur, employees, docs, ok: true };
}

// ==================== SHEET HELPERS ====================
function getDocSheet()  { return SpreadsheetApp.getActive().getSheetByName('Document'); }
function getHistSheet() { return SpreadsheetApp.getActive().getSheetByName('Received'); }
function getEmpSheet()  { return SpreadsheetApp.getActive().getSheetByName('Employee'); }

function nextDocId() {
  const sh = getDocSheet();
  const month = ('0' + (new Date().getMonth() + 1)).slice(-2);
  const prefix = 'T' + month + '-';
  let max = 0;
  if (sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().flat().forEach(id => {
      if (typeof id === 'string' && id.startsWith(prefix)) {
        const n = parseInt(id.split('-')[1], 10);
        if (n > max) max = n;
      }
    });
  }
  return prefix + String(max + 1).padStart(4, '0');
}

function findDocRow(docId) {
  const sh = getDocSheet();
  const ids = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().flat();
  const i = ids.indexOf(docId);
  return i < 0 ? -1 : i + 2;
}

function getDoc(docId) {
  const sh = getDocSheet();
  const row = findDocRow(docId);
  if (row < 0) return null;
  const v = sh.getRange(row, 1, 1, 20).getValues()[0];
  return { id:v[0],date:v[1],inv:v[2],before:v[3],vat:v[4],total:v[5],
    company:v[6],project:v[7],assigned:v[8],detail:v[9],link:v[10],
    status:v[11],created_by:v[12],created_at:v[13],row };
}

function lookupRole(actorId) {
  const data = getEmpSheet().getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === actorId || data[i][0] === actorId) return data[i][2];
  }
  return '';
}

function lookupLineUserId(name) {
  const sh = getEmpSheet();
  if (!sh || sh.getLastRow() <= 1) return null;
  const numCols = Math.max(sh.getLastColumn(), 7);
  const data = sh.getRange(1, 1, sh.getLastRow(), numCols).getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === name && data[i][6]) return data[i][6];
  }
  return null;
}

function logHistory(docId, action, actorId, from, to, note, link) {
  try {
    const sh = getHistSheet(); if (!sh) return;
    sh.appendRow([sh.getLastRow(), docId, action, actorId, lookupRole(actorId), from, to, note||'', link||'', new Date()]);
  } catch(e) { console.warn('logHistory:', e); }
}

// ==================== BUSINESS LOGIC ====================
function createDoc(p) {
  const id = nextDocId();
  getDocSheet().appendRow([id, new Date(p.date), p.inv, p.before||0, p.vat||0, p.total||0,
    p.company, p.project, p.assigned, p.detail, p.link||'', 'pending_ack', p.actor||'system', new Date()]);
  logHistory(id, 'create', p.actor, '', 'pending_ack', '', p.link);
  const lineId = lookupLineUserId(p.assigned);
  if (lineId) pushFlex(lineId, buildPinkFlex(Object.assign({ id }, p)));
  else console.warn('No LINE userId for:', p.assigned);
  return { ok: true, id };
}

function updateStatus(p, expectFrom, toStatus, action) {
  const doc = getDoc(p.id);
  if (!doc) return { ok: false, error: 'ไม่พบเอกสาร ' + p.id };
  const current = doc.status || 'pending_ack';
  if (current !== expectFrom) return { ok: false, error: `สถานะ "${current}" ไม่ตรง "${expectFrom}"` };
  const now = new Date();
  const sh = getDocSheet();
  sh.getRange(doc.row, 12).setValue(toStatus);
  if (action === 'ack')     { sh.getRange(doc.row, 15).setValue(p.actor||''); sh.getRange(doc.row, 16).setValue(now); }
  if (action === 'receive') { sh.getRange(doc.row, 17).setValue(p.actor||''); sh.getRange(doc.row, 18).setValue(now); }
  if (action === 'clear')   { sh.getRange(doc.row, 19).setValue(p.actor||''); sh.getRange(doc.row, 20).setValue(now); }
  logHistory(doc.id, action, p.actor, expectFrom, toStatus, p.note||'', '');
  if (action === 'ack') {
    const lineId = lookupLineUserId(doc.created_by);
    if (lineId) pushFlex(lineId, buildOrangeFlex(doc, p.actor));
  }
  if (action === 'receive' || action === 'clear') {
    queueForDigest(doc, action);
  }
  return { ok: true, id: doc.id, status: toStatus };
}

function queueForDigest(doc, action) {
  const props = PropertiesService.getScriptProperties();
  const key = 'digest_' + new Date().toISOString().slice(0, 10);
  const arr = JSON.parse(props.getProperty(key) || '[]');
  arr.push({ id:doc.id, inv:doc.inv, company:doc.company, total:doc.total, action, time:new Date().toISOString() });
  props.setProperty(key, JSON.stringify(arr));
}

function sendUrgentDigest(p) {
  const cfg = CFG();
  if (cfg.ENABLE_LINE_NOTIFICATION !== 'TRUE' && cfg.ENABLE_LINE_NOTIFICATION !== true)
    return { ok: false, error: 'LINE notification disabled' };
  const props = PropertiesService.getScriptProperties();
  const key = 'digest_' + new Date().toISOString().slice(0, 10);
  const arr = JSON.parse(props.getProperty(key) || '[]');
  if (!arr.length) return { ok: false, error: 'ไม่มีรายการรอส่ง LINE วันนี้' };
  pushFlex(cfg.LINE_GROUP_ID, buildDigestFlex(arr, true, p.note||''));
  props.deleteProperty(key);
  return { ok: true, count: arr.length };
}

function sendDailyDigest() {
  const cfg = CFG();
  if (cfg.ENABLE_LINE_NOTIFICATION !== 'TRUE' && cfg.ENABLE_LINE_NOTIFICATION !== true) return;
  const props = PropertiesService.getScriptProperties();
  const key = 'digest_' + new Date().toISOString().slice(0, 10);
  const arr = JSON.parse(props.getProperty(key) || '[]');
  if (!arr.length) { console.log('No digest items'); return; }
  pushFlex(cfg.LINE_GROUP_ID, buildDigestFlex(arr, false, ''));
  props.deleteProperty(key);
}

// ==================== FLEX BUILDERS ====================
function buildPinkFlex(p) {
  const appUrl = CFG().APP_BASE_URL + '?doc=' + p.id;
  return { type:'flex', altText:'📑 แจ้งแก้ไขเอกสาร '+p.id, contents:{ type:'bubble',
    header:{ type:'box', layout:'vertical', backgroundColor:'#FCE4EC', contents:[
      { type:'text', text:'📑 แจ้งเอกสารแก้ไข', weight:'bold', size:'md', color:'#AD1457' },
      { type:'text', text:'(ฝ่ายบัญชี → จัดซื้อ)', size:'xs', color:'#78909C', margin:'sm' }
    ]},
    body:{ type:'box', layout:'vertical', spacing:'sm', contents:[
      { type:'box', layout:'horizontal', backgroundColor:'#FFFBEB', cornerRadius:'4px', paddingAll:'sm',
        contents:[{ type:'text', text:'🟡 รอจัดซื้อรับทราบ', size:'xs', weight:'bold', color:'#B45309' }] },
      kv('เลขที่',p.id), kv('Invoice',p.inv), kv('วันที่',String(p.date).slice(0,10)),
      kv('ผู้ขาย',p.company), kv('โครงการ',p.project),
      kvH('ยอดรวม',fmtBaht(p.total)+' บาท','#C2185B'),
      kv('ผู้รับผิดชอบ',p.assigned), kv('รายละเอียด',p.detail)
    ]},
    footer:{ type:'box', layout:'vertical', contents:[
      { type:'button', style:'primary', color:'#AD1457', action:{ type:'uri', label:'📲 เปิด App กดรับทราบ', uri:appUrl } }
    ]}
  }};
}

function buildOrangeFlex(doc, ackBy) {
  const appUrl = CFG().APP_BASE_URL + '?doc=' + doc.id;
  return { type:'flex', altText:'📥 จัดซื้อรับทราบ '+doc.id, contents:{ type:'bubble',
    header:{ type:'box', layout:'vertical', backgroundColor:'#FFE0B2', contents:[
      { type:'text', text:'📥 จัดซื้อรับทราบแล้ว', weight:'bold', size:'md', color:'#E65100' },
      { type:'text', text:'(ฝ่ายจัดซื้อ → บัญชี)', size:'xs', color:'#78909C', margin:'sm' }
    ]},
    body:{ type:'box', layout:'vertical', spacing:'sm', contents:[
      { type:'box', layout:'horizontal', backgroundColor:'#FFF8F0', cornerRadius:'4px', paddingAll:'sm',
        contents:[{ type:'text', text:'🟠 กำลังดำเนินการแก้ไข', size:'xs', weight:'bold', color:'#E65100' }] },
      kv('เลขที่',doc.id), kv('Invoice',doc.inv), kv('ผู้ขาย',doc.company),
      kvH('ยอดรวม',fmtBaht(doc.total)+' บาท','#E65100'),
      kv('รับทราบโดย',ackBy), kv('เวลา',formatTH(new Date()))
    ]},
    footer:{ type:'box', layout:'vertical', contents:[
      { type:'button', style:'secondary', color:'#FFE0B2', action:{ type:'uri', label:'📲 เปิด App', uri:appUrl } }
    ]}
  }};
}

function buildDigestFlex(items, urgent, note) {
  const recv = items.filter(x=>x.action==='receive');
  const clr  = items.filter(x=>x.action==='clear');
  const totalAmt = items.reduce((s,x)=>s+(Number(x.total)||0),0);
  const d = new Date();
  const months = ['ม.ค.','ก.พ.','มี.ค.','เม.ย.','พ.ค.','มิ.ย.','ก.ค.','ส.ค.','ก.ย.','ต.ค.','พ.ย.','ธ.ค.'];
  const dateStr = d.getDate()+' '+months[d.getMonth()]+' '+(d.getFullYear()+543);
  const groups = [];
  if (recv.length) groups.push(buildGroup('🟢 บัญชีรับเอกสาร',recv,'#5A8862','#B8D9BD'));
  if (clr.length)  groups.push(buildGroup('🔵 บัญชีเคลียร์แล้ว',clr,'#4A82AB','#B0D2EC'));
  return { type:'flex', altText:`สรุปประจำวัน ${dateStr} · ${items.length} รายการ`, contents:{ type:'bubble', size:'mega',
    header:{ type:'box', layout:'vertical', backgroundColor:urgent?'#FFEBEE':'#E1BEE7', contents:[
      { type:'text', text:urgent?'🚨 แจ้งด่วน · บัญชี–จัดซื้อ':'📊 สรุปประจำวัน · บัญชี–จัดซื้อ',
        weight:'bold', size:'md', color:urgent?'#C2185B':'#6A1B9A' },
      { type:'text', text:dateStr, size:'xs', color:'#78909C', margin:'sm' },
      ...(note?[{ type:'text', text:note, size:'xs', color:'#C2185B', wrap:true, margin:'sm' }]:[])
    ]},
    body:{ type:'box', layout:'vertical', spacing:'md', contents:[
      ...groups,
      { type:'separator', margin:'md' },
      { type:'box', layout:'horizontal', paddingAll:'sm', backgroundColor:'#FFFBEB', cornerRadius:'4px', contents:[
        { type:'text', text:'💰 ยอดรวมทั้งวัน', size:'sm', weight:'bold', color:'#B45309' },
        { type:'text', text:fmtBaht(totalAmt)+' บาท', size:'sm', weight:'bold', color:'#B45309', align:'end' }
      ]}
    ]},
    footer:{ type:'box', layout:'vertical', contents:[
      { type:'button', style:'primary', color:'#6A1B9A', action:{ type:'uri', label:'📲 เปิด App', uri:CFG().APP_BASE_URL } }
    ]}
  }};
}

function buildGroup(title, items, color, bgColor) {
  const sumAmt = items.reduce((s,x)=>s+(Number(x.total)||0),0);
  return { type:'box', layout:'vertical', spacing:'xs', contents:[
    { type:'box', layout:'horizontal', backgroundColor:bgColor, paddingAll:'sm', cornerRadius:'4px', contents:[
      { type:'text', text:`${title} (${items.length})`, size:'sm', weight:'bold', color },
      { type:'text', text:'+'+fmtBaht(sumAmt), size:'sm', weight:'bold', color, align:'end' }
    ]},
    ...items.slice(0,8).map(it=>({ type:'box', layout:'horizontal', paddingAll:'xs', contents:[
      { type:'text', text:it.id, size:'xs', flex:2, weight:'bold', color:'#37474F' },
      { type:'text', text:it.company||'-', size:'xs', flex:5, color:'#78909C', wrap:false },
      { type:'text', text:fmtBaht(it.total), size:'xs', flex:3, color:'#37474F', align:'end' }
    ]})),
    ...(items.length>8?[{ type:'text', text:`… และอีก ${items.length-8} รายการ`, size:'xxs', color:'#90A4AE', align:'center' }]:[])
  ]};
}

function kv(k,v) {
  return { type:'box', layout:'horizontal', spacing:'sm', contents:[
    { type:'text', text:k, size:'sm', color:'#78909C', flex:3 },
    { type:'text', text:String(v||'-'), size:'sm', color:'#37474F', flex:7, wrap:true }
  ]};
}
function kvH(k,v,color) {
  return { type:'box', layout:'horizontal', spacing:'sm', contents:[
    { type:'text', text:k, size:'sm', color:'#78909C', flex:3 },
    { type:'text', text:String(v||'-'), size:'sm', color, weight:'bold', flex:7, wrap:true }
  ]};
}
function fmtBaht(n) { return Number(n||0).toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:2}); }
function formatTH(d) {
  const dt=new Date(d);
  return ('0'+dt.getDate()).slice(-2)+'/'+('0'+(dt.getMonth()+1)).slice(-2)+' '+('0'+dt.getHours()).slice(-2)+':'+('0'+dt.getMinutes()).slice(-2);
}

// ==================== LINE API ====================
function pushFlex(to, flex) {
  const cfg = CFG();
  if (cfg.ENABLE_LINE_NOTIFICATION !== 'TRUE' && cfg.ENABLE_LINE_NOTIFICATION !== true) {
    console.log('LINE disabled — would send to', to); return;
  }
  if (!cfg.LINE_CHANNEL_ACCESS_TOKEN) throw new Error('Missing LINE_CHANNEL_ACCESS_TOKEN');
  const res = UrlFetchApp.fetch('https://api.line.me/v2/bot/message/push', {
    method:'post', contentType:'application/json',
    headers:{ Authorization:'Bearer '+cfg.LINE_CHANNEL_ACCESS_TOKEN },
    payload:JSON.stringify({ to, messages:[flex] }), muteHttpExceptions:true
  });
  if (res.getResponseCode() !== 200) console.error('LINE push failed:', res.getContentText());
}

function handleLineWebhook(payload) {
  if (!payload.events) return { ok: true };
  payload.events.forEach(ev => {
    if (ev.type === 'message' && ev.message.type === 'text') {
      const m = (ev.message.text||'').trim().match(/^T\d{2}-\d{4}/);
      if (m) {
        const doc = getDoc(m[0]);
        if (doc) replyText(ev.replyToken,`📑 ${doc.id}\n${doc.inv}\n${doc.company}\nยอด: ${fmtBaht(doc.total)} บาท\nสถานะ: ${doc.status||'pending_ack'}`);
        else replyText(ev.replyToken,'ไม่พบเลขที่ '+m[0]);
      }
    }
  });
  return { ok: true };
}

function replyText(replyToken, text) {
  const cfg = CFG();
  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method:'post', contentType:'application/json',
    headers:{ Authorization:'Bearer '+cfg.LINE_CHANNEL_ACCESS_TOKEN },
    payload:JSON.stringify({ replyToken, messages:[{ type:'text', text }] }), muteHttpExceptions:true
  });
}

// ==================== SETUP / TRIGGERS ====================
function setup() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['sendDailyDigest','reminderOverdue'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });
  const cfg = CFG();
  ScriptApp.newTrigger('sendDailyDigest').timeBased().everyDays(1).atHour(16).nearMinute(30).create();
  ScriptApp.newTrigger('reminderOverdue').timeBased().everyDays(1).atHour(parseInt(cfg.REMINDER_OVERDUE_HOUR||'14',10)).create();
  console.log('Triggers installed ✓');
}

function reminderOverdue() {
  const cfg = CFG();
  const slaAck = parseInt(cfg.SLA_ACK_HOURS||'24',10)*3600000;
  const slaIp  = parseInt(cfg.SLA_INPROG_DAYS||'7',10)*86400000;
  const slaClr = parseInt(cfg.SLA_CLEAR_DAYS||'3',10)*86400000;
  const now = Date.now();
  const sh = getDocSheet();
  if (sh.getLastRow()<=1) return;
  const rows = sh.getRange(2,1,sh.getLastRow()-1,14).getValues();
  const overdue = rows.filter(r=>{
    const status=r[11]||'pending_ack', age=now-new Date(r[13]).getTime();
    if (status==='pending_ack'&&age>slaAck) return true;
    if (status==='in_progress'&&age>slaIp) return true;
    if (['pending_clear','pending_clear_received'].includes(status)&&age>slaClr) return true;
    return false;
  });
  if (!overdue.length) return;
  pushFlex(cfg.LINE_GROUP_ID,{ type:'flex', altText:'⏰ งานเกิน SLA', contents:{ type:'bubble',
    header:{ type:'box', layout:'vertical', backgroundColor:'#FFE0B2',
      contents:[{ type:'text', text:'⏰ แจ้งเตือน — งานเกินกำหนด', weight:'bold', color:'#E65100' }] },
    body:{ type:'box', layout:'vertical', spacing:'sm',
      contents:overdue.slice(0,10).map(r=>kv(r[0],(r[8]||'-')+' · '+fmtBaht(r[5]))) }
  }});
}

// ==================== TEST UTILS ====================
function testCreate() {
  console.log(createDoc({ date:'2026-05-20', inv:'TEST-001', before:1000, vat:70, total:1070,
    company:'บจก.224 ซัพพลาย', project:'ไม่สามารถระบุโครงการได้',
    assigned:'Sineenat (คุณนุ่น)', detail:'ทดสอบระบบ', link:'', actor:'Patcharee (คุณก้อย)' }));
}
function testDigest() { sendDailyDigest(); }
function testPending() { console.log(getPendingDigestCount()); }
