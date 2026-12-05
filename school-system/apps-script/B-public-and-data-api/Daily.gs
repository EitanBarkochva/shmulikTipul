/* ===== מערכת יומית (page=today) =====
 * מי מלמד בכל שעה, בכל כיתה, ביום מסוים – כולל מילוי מקום מהלשונית "מילוי מקום".
 *   <URL>?page=today                     היום (בשבת: יום ראשון הקרוב)
 *   <URL>?page=today&date=2026-11-29     יום מסוים
 *   <URL>?page=today&class=ז1            כיתה אחת
 *   <URL>?page=today&view=teachers       תצוגה לפי מורה
 * החלפה שנלקחה או אושרה מציגה את שם המחליף. בקשה פתוחה מוצגת "ממתין למחליף".
 * שם המורה החסר לא מוצג בדף הציבורי. */
var SUBS_TAB_ = 'מילוי מקום';

/** ימי השבוע (ראשון–שישי) של התאריך המבוקש. בשבת עוברים ליום ראשון הקרוב. */
function weekDates_(dateStr) {
  var base = /^\d{4}-\d{2}-\d{2}$/.test(String(dateStr || '')) ? String(dateStr) : todayStr_();
  var d = new Date(base + 'T12:00:00');
  if (isNaN(d.getTime())) d = new Date(todayStr_() + 'T12:00:00');
  if (d.getDay() === 6) d.setDate(d.getDate() + 1);
  var selected = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  var start = new Date(d.getTime());
  start.setDate(d.getDate() - d.getDay());
  var dates = [];
  for (var i = 0; i < 6; i++) {
    var x = new Date(start.getTime());
    x.setDate(start.getDate() + i);
    dates.push(Utilities.formatDate(x, TZ, 'yyyy-MM-dd'));
  }
  return { selected: selected, dates: dates };
}

/** מערכת כל הכיתות לכל ימי השבוע, אחרי שילוב מילוי מקום. נשמר במטמון לשתי דקות.
 * שם המורה החסר והמיילים לא נשלחים לדף הציבורי – רק מקצוע ושם המורה שמלמד בפועל. */
function dailyWeekData_(dates) {
  var cache = CacheService.getScriptCache();
  var key = cacheKey_('b:today:' + dates[0]);
  var hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  var names = {};
  readTable_('מורים').forEach(function (t) { names[lower_(t['מייל'])] = t['שם']; });
  var tt = readTable_('מערכת שעות');
  var subs = readTable_(SUBS_TAB_);
  var days = {};
  dates.forEach(function (date, i) {
    var dayName = DAY_ORDER[i], cells = {};
    tt.forEach(function (r) {
      if (r['יום'] !== dayName || !r['כיתה'] || !r['שעה']) return;
      var k = r['כיתה'] + '|' + r['שעה'];
      (cells[k] = cells[k] || []).push({ s: r['מקצוע'], t: names[lower_(r['מייל מורה'])] || '', e: lower_(r['מייל מורה']) });
    });
    subs.forEach(function (x) {
      if (x['תאריך'] !== date || !x['כיתה'] || !x['שעה']) return;
      var st = x['סטטוס'];
      if (st !== 'פתוח' && st !== 'נלקח' && st !== 'אושר') return;
      var k = x['כיתה'] + '|' + x['שעה'], absent = lower_(x['מייל מורה חסר']);
      var list = cells[k] = cells[k] || [];
      var c = list.filter(function (y) { return y.e === absent; })[0];
      if (!c) { c = { s: x['מקצוע'], t: '', e: absent }; list.push(c); }
      if (!c.s) c.s = x['מקצוע'];
      if (st === 'פתוח') { c.p = 1; c.r = 0; }
      else { c.t = x['ממלא מקום'] || names[lower_(x['מייל ממלא מקום'])] || ''; c.r = 1; c.p = 0; }
    });
    Object.keys(cells).forEach(function (k) {
      cells[k] = cells[k].map(function (c) {
        var o = { s: String(c.s || ''), t: c.p ? '' : String(c.t || '') };
        if (c.r) o.r = 1;
        if (c.p) o.p = 1;
        return o;
      });
    });
    days[date] = cells;
  });
  var out = { dates: dates, days: days, classes: classList_(), bells: bellsData_() };
  try { cache.put(key, JSON.stringify(out), CACHE_SECONDS); } catch (err) { /* גדול מדי למטמון */ }
  return out;
}

/** נקרא מהדף (google.script.run) כשבוחרים תאריך בשבוע אחר. */
function getDaily(dateStr) {
  var w = weekDates_(dateStr);
  return { selected: w.selected, data: dailyWeekData_(w.dates) };
}

/** בונה את דף ה-HTML של המערכת היומית (הנתונים מוטמעים בדף, והקוד בצד הלקוח ב-DAILY_JS_). */
function dailyPage_(p) {
  var w = weekDates_(p.date);
  var init = {
    selected: w.selected,
    cls: String(p['class'] || '').trim().slice(0, 20),
    view: p.view === 'teachers' ? 'teachers' : 'classes',
    base: ScriptApp.getService().getUrl(),
    data: dailyWeekData_(w.dates)
  };
  var json = JSON.stringify(init).replace(/</g, '\\x3c').replace(new RegExp('[' + String.fromCharCode(0x2028, 0x2029) + ']', 'g'), ' ');
  var html = '<!DOCTYPE html><html lang="he" dir="rtl"><head><meta charset="utf-8"><style>' +
    ':root{--ink:#1d2433;--muted:#6b7385;--line:#e2e6ee;--brand:#2457c5;--soft:#eef3fc;--sub:#fff4cc;--subink:#6b4e00;--pend:#ffe3e0;--pendink:#a12a1a}' +
    '*{box-sizing:border-box}body{margin:0;padding:12px;font:16px/1.4 "Assistant","Segoe UI",Arial,sans-serif;color:var(--ink);background:#fff}' +
    'h2{margin:0 0 10px;font-size:20px}.bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:10px}' +
    'select,input,button,.btn{font:inherit;font-size:15px;padding:6px 10px;border:1px solid var(--line);border-radius:8px;background:#fff;color:var(--ink)}' +
    'button,.btn{cursor:pointer;text-decoration:none;display:inline-block}.btn.wa{background:#1f9d55;border-color:#1f9d55;color:#fff;font-weight:600}' +
    '.days{display:flex;gap:6px;flex-wrap:wrap;margin-bottom:10px}.days button{border-radius:999px}.days button.on{background:var(--brand);border-color:var(--brand);color:#fff;font-weight:600}' +
    '.wrap{overflow-x:auto}table{border-collapse:collapse;width:100%;font-size:14px}th,td{border:1px solid var(--line);padding:6px;text-align:center;vertical-align:top}' +
    'th{background:var(--soft);white-space:nowrap}td.p{background:var(--soft);font-weight:700;white-space:nowrap}td.p small{display:block;font-weight:400;color:var(--muted);font-size:12px}' +
    '.s{font-weight:600}.t{color:var(--muted);font-size:13px}.cell+.cell{border-top:1px dashed var(--line);margin-top:4px;padding-top:4px}' +
    '.r{background:var(--sub);border-radius:6px;padding:2px 4px}.r .t{color:var(--subink);font-weight:600}' +
    '.pd{background:var(--pend);border-radius:6px;padding:2px 4px}.pd .t{color:var(--pendink);font-weight:600}' +
    '.legend{font-size:13px;color:var(--muted);margin-top:8px}.legend span{display:inline-block;padding:1px 8px;border-radius:6px;margin-inline-end:6px}' +
    '.msg{color:var(--muted);font-size:14px}' +
    '</style></head><body>' +
    '<h2 id="title"></h2>' +
    '<div class="days" id="days"></div>' +
    '<div class="bar">' +
    '<select id="cls"></select>' +
    '<select id="view"><option value="classes">לפי כיתה</option><option value="teachers">לפי מורה</option></select>' +
    '<input type="date" id="date" aria-label="תאריך">' +
    '<a class="btn wa" id="wa" target="_blank" rel="noopener">שליחה בוואטסאפ</a>' +
    '<button type="button" id="copy">העתקת קישור</button>' +
    '<span class="msg" id="msg"></span>' +
    '</div>' +
    '<div class="wrap" id="out"></div>' +
    '<div class="legend"><span style="background:var(--sub)">החלפה</span><span style="background:var(--pend)">ממתין למחליף</span></div>' +
    '<script>var INIT=' + json + ';</script>' +
    '<script>' + DAILY_JS_ + '</script>' +
    '</body></html>';
  return HtmlService.createHtmlOutput(html)
    .setTitle('מערכת יומית')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

var DAILY_JS_ = [
  "var S=INIT,D=S.data,DN=['ראשון','שני','שלישי','רביעי','חמישי','שישי','שבת'];",
  "function $(i){return document.getElementById(i);}",
  "function esc(s){return String(s==null?'':s).replace(/[&<>\"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','\"':'&quot;',\"'\":'&#39;'}[c];});}",
  "function dlabel(d){var x=new Date(d+'T12:00:00');return 'יום '+DN[x.getDay()]+' '+(+d.slice(8,10))+'.'+(+d.slice(5,7));}",
  "function periods(){var seen={},out=[];(D.bells||[]).forEach(function(b){if(b.period&&(!b.type||b.type==='שיעור')&&!seen[b.period]){seen[b.period]=1;out.push({p:b.period,time:b.start&&b.end?b.start+'–'+b.end:''});}});",
  " Object.keys(D.days[S.selected]||{}).forEach(function(k){var p=k.split('|')[1];if(!seen[p]){seen[p]=1;out.push({p:p,time:''});}});",
  " return out.sort(function(a,b){return(parseFloat(a.p)||0)-(parseFloat(b.p)||0);});}",
  "function cellHtml(list){return (list||[]).map(function(c){var cls=c.r?' r':c.p?' pd':'';return '<div class=\"cell'+cls+'\"><div class=\"s\">'+esc(c.s)+'</div><div class=\"t\">'+(c.p?'ממתין למחליף':(c.r?'מחליף/ה: ':'')+esc(c.t))+'</div></div>';}).join('');}",
  "function link(){return S.base+'?page=today&date='+S.selected+(S.cls?'&class='+encodeURIComponent(S.cls):'')+(S.view==='teachers'?'&view=teachers':'');}",
  "function shareText(){var day=D.days[S.selected]||{},ps=periods(),lines=[];",
  " if(S.cls){ps.forEach(function(p){(day[S.cls+'|'+p.p]||[]).forEach(function(c){lines.push(p.p+'. '+c.s+' – '+(c.p?'ממתין למחליף':c.t+(c.r?' (החלפה)':'')));});});}",
  " else{ps.forEach(function(p){D.classes.forEach(function(k){(day[k+'|'+p.p]||[]).forEach(function(c){if(c.r||c.p)lines.push('שעה '+p.p+', '+k+': '+c.s+' – '+(c.p?'ממתין למחליף':c.t+' מחליף/ה'));});});});",
  "  if(lines.length)lines.unshift('שינויים במערכת:');}",
  " return 'מערכת יומית – '+dlabel(S.selected)+(S.cls?' – כיתה '+S.cls:'')+'\\n'+(lines.length?lines.join('\\n')+'\\n':'')+link();}",
  "function render(){var day=D.days[S.selected]||{},ps=periods();",
  " $('title').textContent='מערכת יומית – '+dlabel(S.selected)+(S.cls?' – כיתה '+S.cls:'');",
  " $('days').innerHTML=D.dates.map(function(d){return '<button type=\"button\" data-d=\"'+d+'\"'+(d===S.selected?' class=\"on\"':'')+'>'+esc(dlabel(d))+'</button>';}).join('');",
  " $('date').value=S.selected;$('view').value=S.view;",
  " $('cls').innerHTML='<option value=\"\">כל הכיתות</option>'+D.classes.map(function(c){return '<option'+(c===S.cls?' selected':'')+'>'+esc(c)+'</option>';}).join('');",
  " $('cls').style.display=S.view==='teachers'?'none':'';",
  " var h='';",
  " if(S.view==='teachers'){var tm={};Object.keys(day).forEach(function(k){var a=k.split('|');day[k].forEach(function(c){if(!c.t)return;(tm[c.t]=tm[c.t]||{});(tm[c.t][a[1]]=tm[c.t][a[1]]||[]).push({k:a[0],s:c.s,r:c.r});});});",
  "  var names=Object.keys(tm).sort();",
  "  h='<table><thead><tr><th>מורה</th>'+ps.map(function(p){return '<th>'+esc(p.p)+(p.time?'<br><small dir=\"ltr\">'+esc(p.time)+'</small>':'')+'</th>';}).join('')+'</tr></thead><tbody>'+",
  "   names.map(function(n){return '<tr><td class=\"p\">'+esc(n)+'</td>'+ps.map(function(p){return '<td>'+(tm[n][p.p]||[]).map(function(x){return '<div class=\"cell'+(x.r?' r':'')+'\"><div class=\"s\">'+esc(x.k)+'</div><div class=\"t\">'+esc(x.s)+(x.r?' (החלפה)':'')+'</div></div>';}).join('')+'</td>';}).join('')+'</tr>';}).join('')+'</tbody></table>';",
  "  if(!names.length)h='<p class=\"msg\">אין שיעורים ביום הזה.</p>';}",
  " else if(S.cls){h='<table><thead><tr><th>שעה</th><th>מקצוע ומורה</th></tr></thead><tbody>'+ps.map(function(p){return '<tr><td class=\"p\">'+esc(p.p)+(p.time?'<small dir=\"ltr\">'+esc(p.time)+'</small>':'')+'</td><td>'+cellHtml(day[S.cls+'|'+p.p])+'</td></tr>';}).join('')+'</tbody></table>';}",
  " else{h='<table><thead><tr><th>שעה</th>'+D.classes.map(function(c){return '<th>'+esc(c)+'</th>';}).join('')+'</tr></thead><tbody>'+ps.map(function(p){return '<tr><td class=\"p\">'+esc(p.p)+(p.time?'<small dir=\"ltr\">'+esc(p.time)+'</small>':'')+'</td>'+D.classes.map(function(c){return '<td>'+cellHtml(day[c+'|'+p.p])+'</td>';}).join('')+'</tr>';}).join('')+'</tbody></table>';",
  "  if(!Object.keys(day).length)h='<p class=\"msg\">אין שיעורים ביום הזה.</p>';}",
  " $('out').innerHTML=h;",
  " $('wa').href='https://wa.me/?text='+encodeURIComponent(shareText());}",
  "function go(d){if(D.days[d]){S.selected=d;render();return;}$('msg').textContent='טוען…';",
  " google.script.run.withSuccessHandler(function(r){D=r.data;S.selected=r.selected;$('msg').textContent='';render();}).withFailureHandler(function(){$('msg').textContent='שגיאה בטעינה';}).getDaily(d);}",
  "$('days').onclick=function(e){var b=e.target.closest('button');if(b)go(b.getAttribute('data-d'));};",
  "$('date').onchange=function(){if($('date').value)go($('date').value);};",
  "$('cls').onchange=function(){S.cls=$('cls').value;render();};",
  "$('view').onchange=function(){S.view=$('view').value;if(S.view==='teachers')S.cls='';render();};",
  "$('copy').onclick=function(){var u=link(),ok=false;var ta=document.createElement('textarea');ta.value=u;document.body.appendChild(ta);ta.select();try{ok=document.execCommand('copy');}catch(e){}ta.remove();",
  " if(!ok&&navigator.clipboard){navigator.clipboard.writeText(u).then(function(){$('msg').textContent='הקישור הועתק';},function(){prompt('העתיקו את הקישור:',u);});return;}",
  " $('msg').textContent=ok?'הקישור הועתק':'';if(!ok)prompt('העתיקו את הקישור:',u);};",
  "render();"
].join('\n');
