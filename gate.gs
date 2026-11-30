/**
 * بوابة أجهزة ABAZA — Google Apps Script
 * الخطوات:
 * 1) افتح script.google.com بحساب المدير → مشروع جديد → الصق هذا الكود.
 * 2) أنشئ Google Sheet جديدة واربط المشروع بها (أو أنشئ المشروع من داخل الشيت: الإضافات ← Apps Script).
 * 3) Deploy ← New deployment ← Web app ← Execute as: Me ← Who has access: Anyone ← انسخ الرابط.
 * 4) ضع الرابط في index.html داخل: window.ABZ_GATE_URL='...' ثم ارفع الملف.
 * 5) أي جهاز جديد يظهر في شيت devices بحالة pending وتصلك رسالة إيميل. غيّر الحالة إلى approved للسماح أو blocked للحظر.
 */
const ADMIN_EMAIL = 'roshdy2882@gmail.com';

function out(o){ return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function mail(subject, body){ try{ MailApp.sendEmail(ADMIN_EMAIL, '[ABAZA] ' + subject, body); }catch(e){} }

function doGet(e){
  const p = e.parameter || {};
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('devices');
  if(!sh){ sh = ss.insertSheet('devices'); sh.appendRow(['device','name','status','first_seen','last_seen','note']); }
  const rows = sh.getDataRange().getValues();
  let idx = -1;
  for(let i=1;i<rows.length;i++){ if(rows[i][0]===p.d){ idx=i+1; break; } }
  const now = new Date();
  if(p.action==='check'){
    if(idx<0){
      sh.appendRow([p.d, p.n||'', 'pending', now, now, '']);
      mail('طلب دخول من جهاز جديد', 'الجهاز: '+p.d+'\nالاسم: '+(p.n||'')+'\nوافق من شيت devices بتغيير الحالة إلى approved.');
      return out({ok:false,status:'pending'});
    }
    sh.getRange(idx,5).setValue(now);
    const st = String(rows[idx-1][2]);
    return out({ok: st==='approved', status: st});
  }
  if(p.action==='fail'){
    mail('محاولة دخول فاشلة', 'الجهاز: '+p.d+'\nالتفاصيل: '+(p.note||'')+'\nالوقت: '+now);
    return out({ok:true});
  }
  if(p.action==='login'){
    const cache = CacheService.getScriptCache(), k = 'login_'+p.d;
    if(!cache.get(k)){ cache.put(k,'1',3600); mail('دخول ناجح', 'الجهاز: '+p.d+'\nالوقت: '+now); }
    return out({ok:true});
  }
  return out({ok:false});
}
