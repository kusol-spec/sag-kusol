// ================================================================
// School Adventure Guild — Google Apps Script
// รองรับ JSONP (callback) เพื่อแก้ปัญหา CORS จาก Netlify/browser ภายนอก
// ================================================================

const SHEET_PLAYERS  = 'Players';
const SHEET_QUESTS   = 'Quests';
const SHEET_SUBS     = 'Submissions';
const SHEET_REWARDS  = 'Rewards';
const SHEET_CONFIG   = 'Config';
const SHEET_LOG      = 'ActivityLog';

// ================================================================
// AUTO SETUP
// ================================================================
function setupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh;

  sh = getOrCreate(ss, SHEET_PLAYERS);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['name','password','displayName','role','level','exp','totalExp','points','score','rank','avatar','bio','completedQuests','questsAccepted','createdAt','lastActive']);
    fmtHeader(sh,'#4f46e5');
  }

  sh = getOrCreate(ss, SHEET_QUESTS);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['id','title','desc','exp','point','maxP','type','participants','createdAt','active']);
    fmtHeader(sh,'#7c3aed');
    const now = new Date().toISOString();
    sh.appendRow([1,'อ่านหนังสือ 10 หน้า','อ่านหนังสือเรียนหรือหนังสือนอกเวลา 10 หน้า แล้วสรุปสั้นๆ',10,5,10,'daily','[]',now,true]);
    sh.appendRow([2,'ทำ Mind Map','สร้าง Mind Map สรุปเนื้อหาวิชาใดก็ได้',25,12,5,'learning','[]',now,true]);
    sh.appendRow([3,'ตอบคำถามท้ายบท','ทำแบบฝึกหัดท้ายบทให้ครบ',15,8,20,'learning','[]',now,true]);
    sh.appendRow([4,'ช่วยเพื่อนติว','สอนหรือติวเพื่อนอย่างน้อย 30 นาที',30,15,8,'social','[]',now,true]);
    sh.appendRow([5,'Boss Fight: สอบย่อย','ทำข้อสอบย่อยได้คะแนน 80% ขึ้นไป',50,25,30,'challenge','[]',now,true]);
  }

  sh = getOrCreate(ss, SHEET_SUBS);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['id','userId','questId','note','link','status','submittedAt','reviewedAt','reviewNote']);
    fmtHeader(sh,'#dc2626');
  }

  sh = getOrCreate(ss, SHEET_REWARDS);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['id','name','cost','value','icon','active']);
    fmtHeader(sh,'#d97706');
    sh.appendRow([1,'แลก 5 คะแนนเก็บ',50,5,'⭐',true]);
    sh.appendRow([2,'แลก 10 คะแนนเก็บ',100,10,'🌟',true]);
    sh.appendRow([3,'แลก 20 คะแนนเก็บ',200,20,'💎',true]);
    sh.appendRow([4,'แลก 50 คะแนนเก็บ',500,50,'👑',true]);
  }

  sh = getOrCreate(ss, SHEET_CONFIG);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['key','value','updatedAt']);
    fmtHeader(sh,'#059669');
    const n = new Date().toISOString();
    sh.appendRow(['appTitle','School Adventure Guild',n]);
    sh.appendRow(['expMultiplier','1',n]);
    sh.appendRow(['enableRewards','true',n]);
    sh.appendRow(['enableRanking','true',n]);
  }

  sh = getOrCreate(ss, SHEET_LOG);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['timestamp','action','userId','detail']);
    fmtHeader(sh,'#6b7280');
  }

  log('SETUP','system','Database initialized');
  SpreadsheetApp.getUi().alert('✅ สร้างฐานข้อมูลสำเร็จ!\n\nDeploy as Web App ได้เลย');
}

// ================================================================
// ENTRY POINTS — รองรับ JSONP (callback param)
// ================================================================
function doGet(e) {
  const p      = e.parameter || {};
  const action = (p.action   || '').trim();
  const cb     = (p.callback || '').trim();   // JSONP callback name

  // ไม่มี action → หน้าสถานะ
  if (!action) {
    return HtmlService.createHtmlOutput(statusPage()).setTitle('SAG API');
  }

  let result;
  try {
    result = dispatch(action, p);
  } catch(err) {
    result = { ok: false, error: err.toString() };
    Logger.log('❌ doGet[' + action + ']: ' + err);
  }

  const json = JSON.stringify(result);

  // ถ้ามี callback → ตอบ JSONP (แก้ CORS ได้ 100%)
  if (cb) {
    return ContentService
      .createTextOutput(cb + '(' + json + ')')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }

  // ไม่มี callback → JSON ปกติ
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch(_) { p = e.parameter || {}; }
  const action = (p.action || '').trim();
  let result;
  try {
    result = dispatch(action, p);
  } catch(err) {
    result = { ok: false, error: err.toString() };
    Logger.log('❌ doPost[' + action + ']: ' + err);
  }
  return ContentService
    .createTextOutput(JSON.stringify(result))
    .setMimeType(ContentService.MimeType.JSON);
}

function dispatch(action, p) {
  switch (action) {
    case 'ping':              return { ok:true, ts:new Date().toISOString() };
    case 'getState':          return handleGetState();
    case 'login':             return handleLogin(p);
    case 'register':          return handleRegister(p);
    case 'updatePlayer':      return handleUpdatePlayer(p);
    case 'acceptQuest':       return handleAcceptQuest(p);
    case 'submitQuest':       return handleSubmitQuest(p);
    case 'redeemReward':      return handleRedeemReward(p);
    case 'getRanking':        return handleGetRanking();
    case 'approveSubmission': return handleApprove(p);
    case 'rejectSubmission':  return handleReject(p);
    case 'addQuest':          return handleAddQuest(p);
    case 'editQuest':         return handleEditQuest(p);
    case 'deleteQuest':       return handleDeleteQuest(p);
    case 'addReward':         return handleAddReward(p);
    case 'deleteReward':      return handleDeleteReward(p);
    case 'saveConfig':        return handleSaveConfig(p);
    default:                  return { ok:false, error:'Unknown action: ' + action };
  }
}

// ================================================================
// HANDLERS
// ================================================================
function handleGetState() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // strip password ออกก่อนส่ง
  var users = toArr(ss.getSheetByName(SHEET_PLAYERS)).map(function(u) {
    var safe = {};
    Object.keys(u).forEach(function(k){ if(k !== 'password') safe[k] = u[k]; });
    return safe;
  });
  return {
    ok:          true,
    users:       users,
    quests:      toArr(ss.getSheetByName(SHEET_QUESTS)),
    submissions: toArr(ss.getSheetByName(SHEET_SUBS)),
    rewards:     toArr(ss.getSheetByName(SHEET_REWARDS)),
    config:      toConfig(ss.getSheetByName(SHEET_CONFIG))
  };
}

function handleLogin(p) {
  if (p.name === 'admin' && String(p.password) === 'admin123') {
    return { ok:true, role:'teacher' };
  }
  // แปลงเป็น String ก่อนเปรียบเทียบ — Sheets อาจเก็บ password เป็นตัวเลข
  const users = toArr(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PLAYERS));
  const u = users.find(function(x) {
    return String(x.name).trim() === String(p.name).trim() &&
           String(x.password).trim() === String(p.password).trim();
  });
  if (!u) return { ok:false, error:'ชื่อผู้ใช้หรือรหัสผ่านไม่ถูกต้อง' };
  log('LOGIN', p.name, 'OK');
  // แปลง fields ก่อนส่งกลับ
  u.level    = +u.level    || 1;
  u.exp      = +u.exp      || 0;
  u.totalExp = +u.totalExp || 0;
  u.points   = +u.points   || 0;
  u.score    = +u.score    || 0;
  u.avatar   = u.avatar    || '🧙‍♂️';
  return { ok:true, role:'student', user: u };
}

function handleRegister(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_PLAYERS);
  // ตรวจชื่อซ้ำ (case-insensitive)
  const existing = toArr(sh).find(function(u) {
    return String(u.name).trim().toLowerCase() === String(p.name).trim().toLowerCase();
  });
  if (existing) return { ok:false, error:'ชื่อผู้ใช้นี้ถูกใช้แล้ว' };
  const now = new Date().toISOString();
  const nameStr = String(p.name).trim();
  const pwStr   = String(p.password);
  sh.appendRow([nameStr, pwStr, p.displayName||nameStr, 'student',
                1, 0, 0, 0, 0, 'E', '🧙‍♂️', '', '[]', '[]', now, now]);
  // บังคับ column password (คอล 2) ให้เป็น plain text เสมอ
  var lastRow = sh.getLastRow();
  sh.getRange(lastRow, 2).setNumberFormat('@').setValue(pwStr);
  log('REGISTER', p.name, 'New student');
  return { ok:true };
}

function handleUpdatePlayer(p) {
  if (!p.name) return { ok:false, error:'ต้องระบุ name' };
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_PLAYERS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('name')]) === String(p.name)) {
      const set = (k,v) => { const idx=h.indexOf(k); if(idx>=0&&v!==undefined&&v!=='')data[i][idx]=v; };
      set('displayName', p.displayName);
      set('avatar',      p.avatar);
      set('bio',         p.bio);
      if (p.level    !== undefined) data[i][h.indexOf('level')]    = +p.level;
      if (p.exp      !== undefined) data[i][h.indexOf('exp')]      = +p.exp;
      if (p.totalExp !== undefined) data[i][h.indexOf('totalExp')] = +p.totalExp;
      if (p.points   !== undefined) data[i][h.indexOf('points')]   = +p.points;
      if (p.score    !== undefined) data[i][h.indexOf('score')]    = +p.score;
      if (p.rank     !== undefined) data[i][h.indexOf('rank')]     = p.rank;
      if (p.completedQuests) data[i][h.indexOf('completedQuests')] = p.completedQuests;
      data[i][h.indexOf('lastActive')] = new Date().toISOString();
      sh.getDataRange().setValues(data);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบผู้ใช้' };
}

function handleAcceptQuest(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_QUESTS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  const iId   = h.indexOf('id');
  const iPart = h.indexOf('participants');
  const iMax  = h.indexOf('maxP');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][iId]) === String(p.questId)) {
      let parts = safeJSON(data[i][iPart], []);
      if (parts.includes(p.userId)) return { ok:false, error:'รับเควสนี้แล้ว' };
      if (parts.length >= +data[i][iMax]) return { ok:false, error:'เควสเต็มแล้ว' };
      parts.push(p.userId);
      data[i][iPart] = JSON.stringify(parts);
      sh.getDataRange().setValues(data);
      log('ACCEPT_QUEST', p.userId, 'Quest:'+p.questId);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบเควส' };
}

function handleSubmitQuest(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_SUBS);
  const subs = toArr(sh);
  if (subs.find(s => s.userId===p.userId && String(s.questId)===String(p.questId) && s.status==='pending'))
    return { ok:false, error:'มีงานรอตรวจอยู่แล้ว' };
  const id = Date.now();
  sh.appendRow([id, p.userId, +p.questId, p.note||'', p.link||'', 'pending', new Date().toISOString(),'','']);
  log('SUBMIT', p.userId, 'Quest:'+p.questId);
  return { ok:true, id };
}

function handleApprove(p) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const subSh  = ss.getSheetByName(SHEET_SUBS);
  const subData = subSh.getDataRange().getValues();
  const sh     = subData[0];
  for (let i = 1; i < subData.length; i++) {
    if (String(subData[i][sh.indexOf('id')]) === String(p.submissionId)) {
      // กัน approve ซ้ำ
      if (subData[i][sh.indexOf('status')] === 'approved') return { ok:false, error:'อนุมัติไปแล้ว' };
      subData[i][sh.indexOf('status')]     = 'approved';
      subData[i][sh.indexOf('reviewedAt')] = new Date().toISOString();
      if (p.reviewNote) subData[i][sh.indexOf('reviewNote')] = p.reviewNote;
      subSh.getDataRange().setValues(subData);

      // ให้ EXP + Point แก่นักเรียน
      const userId  = subData[i][sh.indexOf('userId')];
      const questId = subData[i][sh.indexOf('questId')];
      const quests  = toArr(ss.getSheetByName(SHEET_QUESTS));
      const quest   = quests.find(q => String(q.id) === String(questId));
      if (quest) {
        const cfg    = toConfig(ss.getSheetByName(SHEET_CONFIG));
        const mult   = parseFloat(cfg.expMultiplier) || 1;
        const expGain = Math.floor(+quest.exp * mult);
        const ptGain  = +quest.point;
        const plSh   = ss.getSheetByName(SHEET_PLAYERS);
        const plData = plSh.getDataRange().getValues();
        const ph     = plData[0];
        for (let j = 1; j < plData.length; j++) {
          if (plData[j][ph.indexOf('name')] === userId) {
            plData[j][ph.indexOf('exp')]      = (+plData[j][ph.indexOf('exp')]      || 0) + expGain;
            plData[j][ph.indexOf('totalExp')] = (+plData[j][ph.indexOf('totalExp')] || 0) + expGain;
            plData[j][ph.indexOf('points')]   = (+plData[j][ph.indexOf('points')]   || 0) + ptGain;
            // Level up
            let lv = +plData[j][ph.indexOf('level')] || 1;
            let ex = +plData[j][ph.indexOf('exp')];
            let nx = Math.floor(100 * Math.pow(lv, 1.5));
            while (ex >= nx) { ex -= nx; lv++; nx = Math.floor(100 * Math.pow(lv, 1.5)); }
            plData[j][ph.indexOf('level')] = lv;
            plData[j][ph.indexOf('exp')]   = ex;
            // Rank
            const te = +plData[j][ph.indexOf('totalExp')] || 0;
            plData[j][ph.indexOf('rank')] = te>=3000?'S':te>=1500?'A':te>=700?'B':te>=300?'C':te>=100?'D':'E';
            // completedQuests
            let cq = safeJSON(plData[j][ph.indexOf('completedQuests')], []);
            if (!cq.map(String).includes(String(questId))) cq.push(+questId);
            plData[j][ph.indexOf('completedQuests')] = JSON.stringify(cq);
            plData[j][ph.indexOf('lastActive')] = new Date().toISOString();
            plSh.getDataRange().setValues(plData);
            break;
          }
        }
      }
      log('APPROVE','teacher','Sub:'+p.submissionId+' User:'+userId);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบ submission' };
}

function handleReject(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_SUBS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('id')]) === String(p.submissionId)) {
      data[i][h.indexOf('status')]     = 'rejected';
      data[i][h.indexOf('reviewedAt')] = new Date().toISOString();
      if (p.reviewNote) data[i][h.indexOf('reviewNote')] = p.reviewNote;
      sh.getDataRange().setValues(data);
      log('REJECT','teacher','Sub:'+p.submissionId);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบ submission' };
}

function handleRedeemReward(p) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const rw = toArr(ss.getSheetByName(SHEET_REWARDS)).find(r=>String(r.id)===String(p.rewardId));
  if (!rw) return { ok:false, error:'ไม่พบรางวัล' };
  const plSh = ss.getSheetByName(SHEET_PLAYERS);
  const data = plSh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (data[i][h.indexOf('name')] === p.userId) {
      const pts = +data[i][h.indexOf('points')] || 0;
      if (pts < +rw.cost) return { ok:false, error:'Points ไม่พอ' };
      data[i][h.indexOf('points')] = pts - +rw.cost;
      data[i][h.indexOf('score')]  = (+data[i][h.indexOf('score')] || 0) + +rw.value;
      data[i][h.indexOf('lastActive')] = new Date().toISOString();
      plSh.getDataRange().setValues(data);
      log('REDEEM', p.userId, 'Reward:'+rw.name);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบผู้ใช้' };
}

function handleGetRanking() {
  const students = toArr(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_PLAYERS))
    .filter(u => u.role === 'student')
    .map(u => ({ name:u.name, displayName:u.displayName, level:+u.level, totalExp:+u.totalExp||0, score:+u.score||0, rank:u.rank, avatar:u.avatar }))
    .sort((a,b) => b.totalExp - a.totalExp);
  return { ok:true, ranking: students };
}

function handleAddQuest(p) {
  const id = Date.now();
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_QUESTS)
    .appendRow([id, p.title, p.desc||'', +p.exp, +p.point, +p.maxP, p.type, '[]', new Date().toISOString(), true]);
  return { ok:true, id };
}

function handleEditQuest(p) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_QUESTS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('id')]) === String(p.id)) {
      if (p.title) data[i][h.indexOf('title')] = p.title;
      if (p.desc  !== undefined) data[i][h.indexOf('desc')]  = p.desc;
      if (p.exp)  data[i][h.indexOf('exp')]   = +p.exp;
      if (p.point) data[i][h.indexOf('point')] = +p.point;
      if (p.maxP) data[i][h.indexOf('maxP')]  = +p.maxP;
      if (p.type) data[i][h.indexOf('type')]  = p.type;
      sh.getDataRange().setValues(data);
      return { ok:true };
    }
  }
  return { ok:false, error:'ไม่พบเควส' };
}

function handleDeleteQuest(p) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_QUESTS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('id')]) === String(p.id)) { sh.deleteRow(i+1); return { ok:true }; }
  }
  return { ok:false, error:'ไม่พบเควส' };
}

function handleAddReward(p) {
  const id = Date.now();
  SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REWARDS)
    .appendRow([id, p.name, +p.cost, +p.value, p.icon||'🎁', true]);
  return { ok:true, id };
}

function handleDeleteReward(p) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_REWARDS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][h.indexOf('id')]) === String(p.id)) { sh.deleteRow(i+1); return { ok:true }; }
  }
  return { ok:false, error:'ไม่พบรางวัล' };
}

function handleSaveConfig(p) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONFIG);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  const now = new Date().toISOString();
  const map = { appTitle:p.appTitle, expMultiplier:p.expMultiplier, enableRewards:String(p.enableRewards), enableRanking:String(p.enableRanking) };
  for (let i = 1; i < data.length; i++) {
    const k = data[i][h.indexOf('key')];
    if (map[k] !== undefined) { data[i][h.indexOf('value')] = map[k]; data[i][h.indexOf('updatedAt')] = now; }
  }
  sh.getDataRange().setValues(data);
  return { ok:true };
}

// ================================================================
// UTILITIES
// ================================================================
function getOrCreate(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}
function toArr(sh) {
  if (!sh) return [];
  const data = sh.getDataRange().getValues();
  if (data.length < 2) return [];
  const h = data[0];
  return data.slice(1).map(row => {
    const o = {};
    h.forEach((k, i) => { o[k] = row[i]; });
    return o;
  });
}
function toConfig(sh) {
  const o = {};
  toArr(sh).forEach(r => { o[r.key] = r.value; });
  return o;
}
function fmtHeader(sh, color) {
  const r = sh.getRange(1,1,1,Math.max(sh.getLastColumn(),1));
  r.setBackground(color).setFontColor('#fff').setFontWeight('bold');
  sh.setFrozenRows(1);
}
function safeJSON(v, def) {
  if (Array.isArray(v)) return v;
  if (v === null || v === undefined || v === '') return def;
  try { return JSON.parse(String(v)); } catch(_) { return def; }
}
function log(action, userId, detail) {
  try {
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LOG);
    if (sh) sh.appendRow([new Date().toISOString(), action, userId, detail]);
  } catch(_) {}
}
function statusPage() {
  return '<html><head><meta charset="UTF-8"><style>body{font-family:sans-serif;background:#0a0e1a;color:#e2e8f0;display:flex;align-items:center;justify-content:center;height:100vh;margin:0}.box{background:#131a2e;border:1px solid #2d3a5c;border-radius:16px;padding:40px;text-align:center;max-width:400px}h1{color:#fbbf24;font-size:24px;margin-bottom:8px}p{color:#94a3b8;font-size:14px;margin:6px 0}.ok{display:inline-block;background:#22c55e;color:#fff;padding:4px 16px;border-radius:99px;font-size:13px;font-weight:bold;margin-top:12px}</style></head><body><div class="box"><div style="font-size:48px">⚔️</div><h1>School Adventure Guild</h1><p>API กำลังทำงาน</p><div class="ok">🟢 Online</div><p style="margin-top:16px;font-size:12px;color:#475569">รองรับ JSONP · ไม่มีปัญหา CORS</p></div></body></html>';
}

// ================================================================
// MAINTENANCE TOOLS
// ================================================================
// แก้ไข password ที่ถูกเก็บเป็นตัวเลขใน Sheets ให้เป็น text ทั้งหมด
function fixPasswordFormat() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_PLAYERS);
  if (!sh) { SpreadsheetApp.getUi().alert('ไม่พบ Players sheet'); return; }
  var data = sh.getDataRange().getValues();
  var h = data[0];
  var pwIdx = h.indexOf('password');
  if (pwIdx < 0) { SpreadsheetApp.getUi().alert('ไม่พบ column password'); return; }
  var count = 0;
  for (var i = 1; i < data.length; i++) {
    var pw = data[i][pwIdx];
    if (pw !== '' && pw !== undefined) {
      var cell = sh.getRange(i+1, pwIdx+1);
      cell.setNumberFormat('@').setValue(String(pw));
      count++;
    }
  }
  SpreadsheetApp.getUi().alert('✅ แก้ไข password format แล้ว ' + count + ' รายการ\nตอนนี้ Login ได้ปกติ');
}

// ================================================================
// MENU
// ================================================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚔️ Guild Admin')
    .addItem('🚀 สร้างฐานข้อมูล (ครั้งแรก)', 'setupDatabase')
    .addItem('🔧 แก้ไข Password Format (แก้ Login ไม่ได้)', 'fixPasswordFormat')
    .addItem('🔄 รีเซตเควสทั้งหมด', 'resetAllQuests')
    .addItem('📊 สรุปสถิติ', 'showStats')
    .addToUi();
}
function resetAllQuests() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_QUESTS);
  const data = sh.getDataRange().getValues();
  const h = data[0];
  for (let i = 1; i < data.length; i++) data[i][h.indexOf('participants')] = '[]';
  sh.getDataRange().setValues(data);
  SpreadsheetApp.getUi().alert('✅ รีเซตเควสเรียบร้อย');
}
function showStats() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const u  = toArr(ss.getSheetByName(SHEET_PLAYERS)).filter(x=>x.role==='student');
  const s  = toArr(ss.getSheetByName(SHEET_SUBS));
  SpreadsheetApp.getUi().alert('สถิติ',
    '👥 นักเรียน: '+u.length+'\n⏳ รอตรวจ: '+s.filter(x=>x.status==='pending').length+
    '\n✅ อนุมัติ: '+s.filter(x=>x.status==='approved').length+
    '\n❌ ส่งกลับ: '+s.filter(x=>x.status==='rejected').length,
    SpreadsheetApp.getUi().ButtonSet.OK);
}
