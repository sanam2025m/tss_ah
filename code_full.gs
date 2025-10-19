/** ====================== سنام الأمن — نظام متكامل (GAS) ====================== */
/** إعداد عام *******************************************************************/

// مواقع التحقق الجغرافي (يمكن تعديل نصف القطر بالمتر)
const LOCATIONS = {
  "جولات ميدانية": { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "المكاتب الامامية": { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "المكاتب الخلفية": { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة الدخول":   { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة الخروج":   { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة 1":        { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة 2":        { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة 3":        { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "بوابة 4":        { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "المصلى":         { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "B1":             { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "B2":             { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "كنترول":         { lat: 21.402653715612537, lon: 39.790482002560196, radius: 500 },
  "Amany":          { lat: 21.362401699505586, lon: 39.819594631396775, radius: 100 }
};

// تهيئة الأوراق وعناوينها
function boot_() {
  ensureSheet_('البيانات', [
    'time','op','location','shift','workType',
    'fullName','nationalId','phone','deviceId',
    'status','minutes','reason','imageUrl','serverNote',
    'lat','lon','acc'
  ]);
  ensureSheet_('طلبات_التغطية', [
    'seq','time','status',
    'name','nationalId','phone','location','shift',
    'amountSAR','iban','coveredName','coveredNid','note',
    'deviceId','otp','approved_by','approved_at','email'
  ]);
  ensureSheet_('المخالفات', [
    'time','type','nationalId','fullName','phone','deviceId',
    'location','shift','minutes','note','otp','refRow'
  ]);
  ensureSheet_('طلبات_التوثيق', [
    'seq','time','national_id','site','device','fingerprint',
    'otp','status','verified_until','approved_by','approved_at','email'
  ]);
  ensureSheet_('الحالات_الأمنية', [
    'time','fullName','location','incidentDate','startTime','endTime',
    'description','clientNotified','clientInstruction','files','uniqueKey'
  ]);
  ensureSheet_('إعدادات', ['key','value','email']);
}

function ensureSheet_(name, headers) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); }
  if (sh.getLastRow() === 0) sh.appendRow(headers);
  return sh;
}

// أدوات مساعدة
function json_(obj){ return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }
function text_(s){ return ContentService.createTextOutput(String(s || '')); }
function now_(){ return new Date(); }
function fmtDate_(d){
  const pad = n => ('0'+n).slice(-2);
  return `${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}
function parseBody_(e){
  try{
    if (e.postData && e.postData.type === 'application/json') {
      return JSON.parse(e.postData.contents || '{}');
    }
    // x-www-form-urlencoded
    return e.parameter || {};
  }catch(err){ return {}; }
}
function num_(x){ x = Number(x); return isNaN(x)?0:x; }
function otp_(){ return (''+Math.floor(100000 + Math.random()*900000)); }
function metersBetween_(lat1,lon1,lat2,lon2){
  function toRad(v){ return v*Math.PI/180; }
  const R = 6371000;
  const dLat = toRad(lat2-lat1), dLon = toRad(lon2-lon1);
  const a = Math.sin(dLat/2)**2 + Math.cos(toRad(lat1))*Math.cos(toRad(lat2))*Math.sin(dLon/2)**2;
  return 2*R*Math.asin(Math.sqrt(a));
}
function getAdminEmails_(){
  const sh = SpreadsheetApp.getActive().getSheetByName('إعدادات');
  if(!sh) return [];
  const v = sh.getDataRange().getValues(); v.shift();
  return v.map(r=>String(r[2]||'').trim()).filter(Boolean);
}
function notifyEmail_(subject, html){
  const emails = getAdminEmails_();
  if (!emails.length) return;
  MailApp.sendEmail({
    to: emails.join(','),
    subject: subject,
    htmlBody: html
  });
}

/** ====================== الراوتر (GET/POST) ====================== */

function doGet(e){
  try{
    boot_();
    const a = (e.parameter && e.parameter.action) || '';
    if (a === 'attendance_list') return json_(attendance_list(e));
    if (a === 'coverage_list')   return json_(coverage_list(e));
    if (a === 'violations_list') return json_(violations_list(e));
    if (a === 'verify_list')     return json_(verify_list(e));
    if (a === 'security_list')   return json_(security_list(e));
    // قرارات الإدارة
    if (a === 'coverage_decide') return json_(coverage_decide(e));
    if (a === 'verify_decide')   return json_(verify_decide(e));
    return json_({ok:true, message:'SANAM API ready'});
  }catch(err){
    return json_({ok:false, error:String(err)});
  }
}

function doPost(e){
  try{
    boot_();
    const b = parseBody_(e);
    const act = String(b.action||'');
    if (act === 'attendance_submit') return json_(attendance_submit_(b));
    if (act === 'coverage_submit')   return json_(coverage_submit_(b));
    if (act === 'security_report')   return json_(security_report_(b));
    if (act === 'verify_request')    return json_(verify_request_(b));
    return json_({ok:false, error:'Unknown action'});
  }catch(err){
    return json_({ok:false, error:String(err)});
  }
}

/** ====================== الحضور/الانصراف ====================== */

// تحديد الوردية تلقائيًا (قابلة للتعديل)
function autoShift_(d){
  const h = d.getHours();
  if (h >= 6 && h < 14)  return 'الأولى';
  if (h >= 14 && h < 22) return 'الثانية';
  return 'الثالثة';
}

// التحقق من المدخلات + الجغرافيا + منع التكرار
function attendance_submit_(b){
  const sh = SpreadsheetApp.getActive().getSheetByName('البيانات');

  const fullName = (b.fullName||'').toString().trim();
  const nationalId = (b.nationalId||'').toString().trim();
  const phone = (b.phone||'').toString().trim();
  const location = (b.location||'').toString().trim();
  const workType = (b.workType||'رسمي').toString().trim(); // رسمي / تغطية / إضافي
  const op = (b.op||'حضور').toString().trim();              // حضور أو انصراف
  const deviceId = (b.deviceId||'').toString().trim();
  const reason = (b.reason||'').toString().trim();
  const imageUrl = (b.imageUrl||'').toString().trim();
  const lat = Number(b.lat||0), lon = Number(b.lon||0), acc = Number(b.acc||0);

  if (!fullName) return {ok:false, error:'الاسم الرباعي إجباري'};
  if (!/^\d{10}$/.test(nationalId)) return {ok:false, error:'رقم الهوية يجب أن يكون 10 أرقام'};
  if (!/^05\d{8}$/.test(phone)) return {ok:false, error:'رقم الجوال يجب أن يبدأ بـ 05 ويتكون من 10 أرقام'};
  if (!LOCATIONS[location]) return {ok:false, error:'الموقع غير موجود في قائمة المواقع'};
  // تحقّق جغرافي
  const target = LOCATIONS[location];
  const dist = metersBetween_(lat,lon,target.lat,target.lon);
  if (isFinite(target.radius) && dist > target.radius) {
    return {ok:false, error:'خارج نطاق الموقع'};
  }

  const now = now_();
  const shift = (b.shift||'').toString().trim() || autoShift_(now);

  // منع التكرار: نفس الهوية + العملية خلال 3 دقائق
  const v = sh.getDataRange().getValues(); const header = v.shift()||[];
  const COLS = Object.fromEntries(header.map((h,i)=>[h,i]));
  const lastRows = v.slice(-50); // آخر 50 يكفي
  for (let r of lastRows){
    if (String(r[COLS.nationalId])===nationalId &&
        String(r[COLS.op])===op){
      const t = new Date(r[COLS.time]);
      if ((now - t) / 60000 < 3) return {ok:false, error:'تم تسجيل نفس العملية قبل قليل'};
    }
  }

  // حساب دقائق التشغيل (إذا كان انصراف ونجد آخر حضور)
  let minutes = '';
  if (op === 'انصراف'){
    const day = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const recs = v.filter(r => String(r[COLS.nationalId])===nationalId && String(r[COLS.time]).startsWith(day) );
    const lastIn = recs.reverse().find(r => String(r[COLS.op])==='حضور');
    if (lastIn) {
      const tIn = new Date(lastIn[COLS.time]); minutes = Math.round((now - tIn)/60000);
    }
  }

  sh.appendRow([
    fmtDate_(now), op, location, shift, workType,
    fullName, nationalId, phone, deviceId,
    'موفق', minutes, reason, imageUrl, '', lat, lon, acc
  ]);

  // فحص مخالفات تلقائيًا
  detectViolations_(nationalId, fullName, phone, deviceId, location, shift, minutes);

  return {ok:true, message:'تم التسجيل بنجاح', time: fmtDate_(now), shift: shift};
}

// استخراج قائمة الحضور/الانصراف للواجهات
function attendance_list(e){
  const p = e.parameter || {};
  const sh = SpreadsheetApp.getActive().getSheetByName('البيانات');
  const v = sh.getDataRange().getValues(); v.shift();
  let rows = v.map(r=>({
    time: fmtDate_(new Date(r[0])), op:r[1], location:r[2], shift:r[3], workType:r[4],
    fullName:r[5], nationalId:r[6], phone:r[7], deviceId:r[8], status:r[9], minutes:r[10], reason:r[11]
  }));
  const from = p.date_from ? new Date(p.date_from+'T00:00:00') : null;
  const to   = p.date_to   ? new Date(p.date_to+'T23:59:59') : null;
  const q    = (p.q||'').toString().toLowerCase();
  const loc  = (p.location||'').toString().trim();
  rows = rows.filter(r=>{
    const t = new Date(r.time.replace(' ','T'));
    if (from && t<from) return false; if (to && t>to) return false;
    if (loc && r.location!==loc) return false;
    if (q){
      const s = (r.fullName+' '+r.nationalId+' '+r.phone+' '+r.location+' '+r.op+' '+r.deviceId+' '+(r.reason||'')).toLowerCase();
      if (!s.includes(q)) return false;
    }
    return true;
  });
  return {rows};
}

/** ====================== التغطيات ====================== */

function coverage_submit_(b){
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التغطية');
  const now = now_();
  const row = [
    sh.getLastRow(), fmtDate_(now), 'بانتظار الاعتماد',
    (b.name||'').toString().trim(),
    (b.nationalId||'').toString().trim(),
    (b.phone||'').toString().trim(),
    (b.location||'').toString().trim(),
    (b.shift||autoShift_(now)),
    Number(b.amountSAR||0),
    (b.iban||'').toString().trim(),
    (b.coveredName||'').toString().trim(),
    (b.coveredNid||'').toString().trim(),
    (b.note||'').toString().trim(),
    (b.deviceId||'').toString().trim(),
    otp_(), '', '', (b.email||'').toString().trim()
  ];
  // تحقق أساسي
  if (!/^\d{10}$/.test(row[4])) return {ok:false, error:'رقم الهوية (10 أرقام) للتغطية غير صحيح'};
  if (!/^05\d{8}$/.test(row[5])) return {ok:false, error:'الجوال يجب أن يبدأ بـ05 ويتكون من 10 أرقام'};
  if (row[9] && !/^SA/i.test(row[9])) return {ok:false, error:'الآيبان يجب أن يبدأ SA'};
  sh.appendRow(row);
  notifyEmail_('طلب تغطية جديد', `<b>المتقدّم:</b> ${row[3]}<br><b>الموقع:</b> ${row[6]}<br><b>الوردية:</b> ${row[7]}<br><b>المبلغ:</b> ${row[8]} ر.س`);
  return {ok:true, message:'تم إرسال الطلب', otp: row[14]};
}

function coverage_list(e){
  const p = e.parameter || {};
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التغطية');
  const v = sh.getDataRange().getValues(); v.shift();
  let rows = v.map(r=>({
    seq:r[0], time: fmtDate_(new Date(r[1])), status:r[2],
    name:r[3], nationalId:r[4], phone:r[5], location:r[6], shift:r[7],
    amountSAR:r[8], iban:r[9], coveredName:r[10], coveredNid:r[11], note:r[12],
    deviceId:r[13], otp:r[14], approved_by:r[15], approved_at:r[16], email:r[17]
  }));
  const q = (p.q||'').toLowerCase();
  if (q) rows = rows.filter(r=>{
    const s=(r.name+' '+r.nationalId+' '+r.phone+' '+r.location+' '+r.status).toLowerCase();
    return s.includes(q);
  });
  return {rows};
}

// اعتماد/رفض تغطية
function coverage_decide(e){
  const p = e.parameter||{};
  const seq = Number(p.seq||0);
  const decision = String(p.decision||'').trim(); // approve / reject
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التغطية');
  const v = sh.getDataRange().getValues(); const header = v.shift();
  for (let i=0;i<v.length;i++){
    const r = v[i];
    if (Number(r[0])===seq){
      const rowIdx = i+2;
      const who = Session.getActiveUser().getEmail() || 'admin';
      const now = fmtDate_(now_());
      sh.getRange(rowIdx,3).setValue(decision==='approve'?'تمت الموافقة':'مرفوض');
      sh.getRange(rowIdx,16).setValue(who);
      sh.getRange(rowIdx,17).setValue(now);
      // إشعار
      notifyEmail_('قرار تغطية', `الطلب رقم ${seq} — ${decision==='approve'?'موافقة ✅':'رفض ❌'}`);
      return {ok:true};
    }
  }
  return {ok:false, error:'لم يتم العثور على الطلب'};
}

/** ====================== المخالفات ====================== */

// منطق المخالفات: مشاركة جوال/جهاز — 16 ساعة في اليوم — وردية ثالثة > 8 ساعات (مع استثناء التغطية المقبولة)
function detectViolations_(nid, fullName, phone, deviceId, location, shift, minutes){
  const ss = SpreadsheetApp.getActive();
  const dataSh = ss.getSheetByName('البيانات');
  const vioSh = ss.getSheetByName('المخالفات');
  const covSh = ss.getSheetByName('طلبات_التغطية');

  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  // 1) مشاركة جوال/جهاز لنفس اليوم بين هويات مختلفة
  const data = dataSh.getDataRange().getValues(); const header = data.shift();
  const COLS = Object.fromEntries(header.map((h,i)=>[h,i]));
  const sameDay = data.filter(r => String(r[COLS.time]).startsWith(today));
  const othersWithSamePhone = sameDay.filter(r => String(r[COLS.phone])===phone && String(r[COLS.nationalId])!==nid);
  if (othersWithSamePhone.length){
    vioSh.appendRow([ fmtDate_(now_()), 'مشاركة جوال', nid, fullName, phone, deviceId, location, shift, minutes||'', 'استخدام نفس الجوال لهويات مختلفة', otp_(), dataSh.getLastRow() ]);
  }
  const othersWithSameDev = deviceId ? sameDay.filter(r => String(r[COLS.deviceId])===deviceId && String(r[COLS.nationalId])!==nid) : [];
  if (othersWithSameDev.length){
    vioSh.appendRow([ fmtDate_(now_()), 'مشاركة جهاز', nid, fullName, phone, deviceId, location, shift, minutes||'', 'استخدام نفس الجهاز لهويات مختلفة', otp_(), dataSh.getLastRow() ]);
  }

  // 2) تجاوز 16 ساعة في اليوم
  const mine = sameDay.filter(r => String(r[COLS.nationalId])===nid);
  // نجمع فترات (بين حضور/انصراف)
  let totalMin = 0, lastIn = null;
  mine.forEach(r=>{
    const op = String(r[COLS.op]);
    const t = new Date(r[COLS.time]);
    if (op==='حضور'){ lastIn = t; }
    else if (op==='انصراف' && lastIn){ totalMin += Math.max(0, Math.round((t-lastIn)/60000)); lastIn=null; }
  });
  if (totalMin >= 16*60){
    vioSh.appendRow([ fmtDate_(now_()), 'تجاوز 16 ساعة', nid, fullName, phone, deviceId, location, shift, totalMin, 'تجاوز حد الدوام اليومي', otp_(), dataSh.getLastRow() ]);
  }

  // 3) وردية ثالثة أكثر من 8 ساعات — يُستثنى إن لديه تغطية مقبولة
  if (shift==='الثالثة' && Number(minutes)>8*60){
    // هل لديه تغطية مُعتمدة اليوم؟
    const cov = covSh.getDataRange().getValues(); cov.shift();
    const hasApproved = cov.some(r => String(r[2])==='تمت الموافقة' &&
         String(r[1]).startsWith(today) && (String(r[4])===nid || String(r[11])===nid) );
    if (!hasApproved){
      vioSh.appendRow([ fmtDate_(now_()), 'وردية ثالثة>8س', nid, fullName, phone, deviceId, location, shift, minutes, 'وردية ثالثة تجاوزت 8 ساعات بدون تغطية معتمدة', otp_(), dataSh.getLastRow() ]);
    }
  }
}

function violations_list(e){
  const sh = SpreadsheetApp.getActive().getSheetByName('المخالفات');
  const v = sh.getDataRange().getValues(); v.shift();
  return { rows: v.map(r=>({
    time: fmtDate_(new Date(r[0])), type:r[1], nationalId:r[2], fullName:r[3], phone:r[4],
    deviceId:r[5], location:r[6], shift:r[7], minutes:r[8], note:r[9], otp:r[10], refRow:r[11]
  }))};
}

/** ====================== توثيق الأجهزة (للمشرف) ====================== */

function verify_request_(b){
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التوثيق');
  const now = now_();
  const row = [
    sh.getLastRow(), fmtDate_(now),
    (b.nationalId||'').toString().trim(),
    (b.site||'').toString().trim(),
    (b.device||'').toString().trim(),
    (b.fingerprint||'').toString().trim(),
    otp_(), 'معلق', '', '', '', (b.email||'').toString().trim()
  ];
  sh.appendRow(row);
  notifyEmail_('طلب توثيق جهاز', `<b>هوية:</b> ${row[2]}<br><b>موقع:</b> ${row[3]}<br><b>جهاز:</b> ${row[4]}`);
  return {ok:true, otp: row[6]};
}

function verify_list(e){
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التوثيق');
  const v = sh.getDataRange().getValues(); v.shift();
  return { rows: v.map(r=>({
    seq:r[0], time:fmtDate_(new Date(r[1])), national_id:r[2], site:r[3], device:r[4],
    fingerprint:r[5], otp:r[6], status:r[7], verified_until:r[8], approved_by:r[9], approved_at:r[10], email:r[11]
  }))};
}

function verify_decide(e){
  const p = e.parameter||{};
  const seq = Number(p.seq||0);
  const decision = String(p.decision||'').trim(); // approve / reject / mark
  const minutesValid = Number(p.minutes||5);      // صلاحية بعد الاعتماد (دقائق)
  const sh = SpreadsheetApp.getActive().getSheetByName('طلبات_التوثيق');
  const v = sh.getDataRange().getValues(); v.shift();
  for (let i=0;i<v.length;i++){
    const r = v[i];
    if (Number(r[0])===seq){
      const row = i+2;
      const who = Session.getActiveUser().getEmail() || 'admin';
      const now = now_();
      if (decision==='approve'){
        const until = new Date(now.getTime() + minutesValid*60000);
        sh.getRange(row,8).setValue('معتمد');
        sh.getRange(row,9).setValue(fmtDate_(until));
        sh.getRange(row,10).setValue(who);
        sh.getRange(row,11).setValue(fmtDate_(now));
      } else if (decision==='reject'){
        sh.getRange(row,8).setValue('مرفوض');
        sh.getRange(row,10).setValue(who);
        sh.getRange(row,11).setValue(fmtDate_(now));
      } else {
        sh.getRange(row,8).setValue('موسوم');
      }
      notifyEmail_('قرار توثيق جهاز', `الطلب #${seq} — ${decision}`);
      return {ok:true};
    }
  }
  return {ok:false, error:'طلب غير موجود'};
}

/** ====================== الحالات الأمنية ====================== */

function security_report_(b){
  const sh = SpreadsheetApp.getActive().getSheetByName('الحالات_الأمنية');
  const now = now_();
  const fullName = (b.fullName||'').toString().trim();
  const location = (b.location||'').toString().trim();
  const incidentDate = (b.incidentDate||'').toString().trim();
  const startTime = (b.startTime||'').toString().trim();
  const endTime = (b.endTime||'').toString().trim();
  const description = (b.description||'').toString().trim();
  const clientNotified = (b.clientNotified||'').toString().trim(); // نعم/لا
  const clientInstruction = (b.clientInstruction||'').toString().trim();
  const uniqueKey = (b.uniqueKey||'').toString().trim();

  if (!fullName || !location || !incidentDate || !startTime || !endTime || !description){
    return {ok:false, error:'حقول مطلوبة مفقودة'};
  }

  // منع تكرار نفس البلاغ (uniqueKey اختياري من الواجهة)
  if (uniqueKey){
    const vals = sh.getDataRange().getValues(); vals.shift();
    if (vals.some(r => String(r[10])===uniqueKey)) return {ok:true, message:'السجل موجود مسبقًا'};
  }

  // مرفقات (fileCount + file0.. + name0.. + type0..)
  const n = Number(b.fileCount||0);
  let links = [];
  for (let i=0;i<n;i++){
    const data = b['file'+i], name = b['name'+i]||('attach_'+i), type=b['type'+i]||'application/octet-stream';
    if (!data) continue;
    const blob = Utilities.newBlob(Utilities.base64Decode(String(data)), type, name);
    const folder = DriveApp.getFoldersByName('Sanam_Attachments').hasNext()
      ? DriveApp.getFoldersByName('Sanam_Attachments').next()
      : DriveApp.createFolder('Sanam_Attachments');
    const file = folder.createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    links.push(file.getUrl());
  }

  sh.appendRow([
    fmtDate_(now), fullName, location, incidentDate, startTime, endTime,
    description, clientNotified, clientInstruction, links.join('\n'), uniqueKey
  ]);
  notifyEmail_('بلاغ حالة أمنية', `<b>الموقع:</b> ${location}<br><b>المُبلِّغ:</b> ${fullName}<br><b>الوصف:</b> ${description}`);
  return {ok:true, message:'تم تسجيل الحالة الأمنية'};
}

function security_list(e){
  const p = e.parameter || {};
  const sh = SpreadsheetApp.getActive().getSheetByName('الحالات_الأمنية');
  const v = sh.getDataRange().getValues(); v.shift();
  let rows = v.map(r=>({
    time:fmtDate_(new Date(r[0])), fullName:r[1], location:r[2], incidentDate:r[3],
    startTime:r[4], endTime:r[5], description:r[6], clientNotified:r[7], clientInstruction:r[8], files:r[9], uniqueKey:r[10]
  }));
  const from = p.date_from ? new Date(p.date_from+'T00:00:00') : null;
  const to   = p.date_to   ? new Date(p.date_to+'T23:59:59') : null;
  const q    = (p.q||'').toLowerCase();
  const loc  = (p.location||'').trim();
  rows = rows.filter(r=>{
    const d = new Date((r.incidentDate||'')+'T'+(r.startTime||'00:00'));
    if (from && d<from) return false; if (to && d>to) return false;
    if (loc && r.location!==loc) return false;
    if (q){
      const s = (r.fullName+' '+r.location+' '+r.description).toLowerCase();
      if (!s.includes(q)) return false;
    }
    return true;
  });
  return {rows};
}
