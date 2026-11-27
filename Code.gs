function onOpen() {
  SpreadsheetApp.getUi().createMenu('إدارة المشاريع').addItem('تهيئة النظام','setup_').addItem('توليد الأكواد الناقصة','generateCodes_')
    .addSeparator().addItem('فتح صفحة المسؤول','openAdmin_').addItem('فتح ورقة الملخص','openDashboard_')
    .addItem('رابط تقديم الطلاب','showStudentLink_')
    .addItem('إنشاء كشف للتصدير','exportReport_').addToUi();
}
function setup_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('DB_ID',ss.getId());
  let p=ss.getSheetByName('Projects');
  if (!p) {
    p=ss.insertSheet('Projects');
    p.getRange(1,1,1,11).setValues([['رقم المشروع','عنوان المشروع','المشرف','كود التسجيل','الحالة','الطالب 1','الطالب 2','الطالب 3','الطالب 4','الطالب 5','تاريخ التسجيل']]);
    p.getRange('A2:J').setNumberFormat('@'); p.setFrozenRows(1); p.setRightToLeft(true);
    p.getRange('A1:K1').setBackground('#155e75').setFontColor('#ffffff').setFontWeight('bold');
    p.setColumnWidths(1,11,170); p.setColumnWidth(2,320); p.getRange('K2:K').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  const extra = ['القسم', ...Array.from({length:5}, (_,i) => 'الدراسة والشعبة '+(i+1))];
  if (p.getMaxColumns()<17) p.insertColumnsAfter(p.getMaxColumns(),17-p.getMaxColumns());
  const area=p.getRange(1,12,Math.max(p.getLastRow(),1),6);
  const headings=p.getRange(1,12,1,6);
  if (!headings.getValues()[0].every((v,i)=>v===extra[i])) {
    if (!area.isBlank()) throw Error('تحتاج الترقية إلى الأعمدة L:Q. انقل محتواها إلى أعمدة أخرى ثم أعد التهيئة.');
    headings.setValues([extra]);
  }
  p.getRange('L2:Q').setNumberFormat('@');
  const d = ss.getSheetByName('Dashboard') || ss.insertSheet('Dashboard');
  const props = PropertiesService.getScriptProperties();
  const email = Session.getActiveUser().getEmail();
  if (!props.getProperty('ADMIN_EMAIL') && email) props.setProperty('ADMIN_EMAIL',norm_(email));
  d.setRightToLeft(true);
  d.getRange('A1:B8').clearContent();
  d.getRange('A1').setFormula('=PROJECTSUMMARY(Projects!A2:K)');
  d.getRange('A1:B1').setBackground('#155e75').setFontColor('#ffffff').setFontWeight('bold');
  d.setColumnWidths(1,2,190);
}
function openDashboard_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Dashboard');
  if (!sheet) throw Error('اختر تهيئة النظام أولاً');
  ss.setActiveSheet(sheet);
}
function linkDialog_(title, url, label) {
  const template = HtmlService.createTemplate(
    '<main dir="rtl" style="font:16px Arial;padding:12px"><a target="_blank" rel="noopener" href="<?= url ?>"><?= label ?></a><p>للنسخ، حدد الرابط أدناه.</p><input dir="ltr" readonly style="width:95%" onclick="this.select()" value="<?= url ?>"></main>'
  );
  template.url = url;
  template.label = label;
  SpreadsheetApp.getUi().showModalDialog(template.evaluate().setHeight(160),title);
}
function showStudentLink_() {
  const url = ScriptApp.getService().getUrl();
  if (!url) return SpreadsheetApp.getUi().alert('انشر التطبيق أولاً ثم افتح هذه القائمة مجدداً.');
  linkDialog_('رابط تقديم الطلاب',url,'فتح استمارة التقديم');
}
function exportReport_() {
  const source = db_();
  const data = source.getLastRow() < 2 ? [] :
    source.getRange(2,1,source.getLastRow()-1,11).getDisplayValues();
  const table = [['رقم المشروع','عنوان المشروع','المشرف','الحالة','الطالب 1','الطالب 2','الطالب 3','الطالب 4','الطالب 5','تاريخ التسجيل']];
  data.filter(row => row[0] || row[2]).forEach(row => {
    const cells = row.slice(0,3).concat(row.slice(4));
    table.push(cells.map(value => /^[=+@'-]/.test(value) ? "'" + value : value));
  });
  const report = SpreadsheetApp.create('كشف مشاريع التخرج ' + Utilities.formatDate(new Date(),source.getParent().getSpreadsheetTimeZone(),'yyyy-MM-dd HH-mm'));
  const sheet = report.getSheets()[0].setName('كشف المشاريع');
  if (table.length > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), table.length-sheet.getMaxRows());
  const range = sheet.getRange(1,1,table.length,10);
  range.setNumberFormat('@').setValues(table);
  sheet.setRightToLeft(true).setFrozenRows(1);
  sheet.getRange(1,1,1,10).setBackground('#155e75').setFontColor('#ffffff').setFontWeight('bold');
  sheet.setColumnWidths(1,10,170).setColumnWidth(2,320);
  if (table.length > 1) range.createFilter();
  SpreadsheetApp.flush();
  linkDialog_('الكشف جاهز للتنزيل بصيغة Excel',report.getUrl(),'فتح الكشف المستقل');
}
function db_(){return SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('DB_ID')).getSheetByName('Projects');}
function rows_(s){return s.getLastRow()<2?[]:s.getRange(2,1,s.getLastRow()-1,11).getValues();}
function norm_(v){return String(v||'').normalize('NFKC').trim().replace(/\s+/g,' ').toLowerCase();}
function generateCodes_(){
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    const s=db_(), rows=rows_(s), ids=new Set(), codes=new Set();
    rows.forEach((r,i)=>{if(!r.some(Boolean))return; if(!norm_(r[2]))throw Error('أكمل اسم المشرف في الصف '+(i+2)); const id=norm_(r[0]), code=norm_(r[3]); if((id&&ids.has(id))||(code&&codes.has(code)))throw Error('رقم المشروع أو الكود مكرر في الصف '+(i+2)); ids.add(id); if(code)codes.add(code);});
    rows.forEach((r,i)=>{if(!norm_(r[2]))return; if(!r[3]&&(!r[4]||r[4]==='متاح')&&!r.slice(5).some(Boolean)){let c; do{c=Utilities.getUuid().replace(/-/g,'').slice(0,16).toUpperCase();}while(codes.has(norm_(c))); codes.add(norm_(c)); s.getRange(i+2,4,1,2).setValues([[c,'متاح']]);}}); SpreadsheetApp.flush();
  }finally{lock.releaseLock();}
}
function adminAllowed_() {
  const email = norm_(Session.getActiveUser().getEmail());
  return !!email && email === norm_(PropertiesService.getScriptProperties().getProperty('ADMIN_EMAIL'));
}
function adminPage_() {
  if (!adminAllowed_()) throw Error('افتح الصفحة بحساب المسؤول من قائمة إدارة المشاريع في الجدول.');
  return HtmlService.createHtmlOutputFromFile('Admin').setTitle('لوحة مسؤول مشاريع التخرج');
}
function openAdmin_() {
  SpreadsheetApp.getUi().showModelessDialog(adminPage_().setWidth(1050).setHeight(680),'صفحة المسؤول');
}
function doGet(e) {
  const page = e && e.parameter && e.parameter.page === 'admin' ? adminPage_() :
    HtmlService.createHtmlOutputFromFile('Index').setTitle('صفحة الطالب | تسجيل مشاريع التخرج');
  return page.addMetaTag('viewport','width=device-width, initial-scale=1');
}
function analyzeProjects_(rows) {
  const records = [];
  const titles = new Map(), ids = new Map(), codes = new Map(), students = new Map();
  function count(map,value) {
    if (value) map.set(value,(map.get(value)||0)+1);
  }
  rows.forEach((row,index) => {
    if (!row.some(v => String(v == null ? '' : v).trim())) return;
    const [id,title,supervisor,code,status] = row.slice(0,5).map(v => String(v ?? '').trim());
    const rawStatus = String(row[4] ?? '');
    const names = row.slice(5,10).map(v => String(v ?? '').trim()).filter(Boolean);
    count(titles,norm_(title)); count(ids,norm_(id)); count(codes,norm_(code));
    names.forEach(name => count(students,norm_(name)));
    records.push({row:index+2,id,title,supervisor,code,status,rawStatus,names,date:row[10],hasGroupData:row.slice(5).some(Boolean)});
  });
  const totals = {projects:ids.size, registered:0, available:0, pending:0, students:0, issues:0};
  records.forEach(r => {
    const notes = [];
    if (r.rawStatus !== r.status) notes.push('مسافات إضافية في حقل الحالة');
    if (!r.supervisor || (r.status === 'مسجل' && (!r.id || !r.title))) notes.push('بيانات المشروع ناقصة');
    if (titles.get(norm_(r.title))>1) notes.push('عنوان المشروع مكرر');
    if (ids.get(norm_(r.id))>1) notes.push('رقم المشروع مكرر');
    if (codes.get(norm_(r.code))>1) notes.push('الكود مكرر');
    if (r.code && !/^[0-9a-f]{16}$/i.test(r.code)) notes.push('صيغة الكود غير صحيحة');
    if (r.names.some(n => students.get(norm_(n))>1)) notes.push('اسم طالب مكرر');
    const validDate = r.date instanceof Date && Number.isFinite(r.date.getTime());
    let state;
    if (r.status === 'مسجل' && r.names.length && r.code && validDate) state='registered';
    else if (r.status === 'متاح' && r.code && !r.hasGroupData) state='available';
    else if (!r.code && !r.hasGroupData && (!r.status || r.status==='متاح')) state='pending';
    else notes.push('الحالة لا تتوافق مع الكود أو الأسماء أو تاريخ التسجيل');
    r.state = notes.length ? 'issues' : state;
    r.notes = notes.join('، ');
    totals[r.state]++;
    if (r.state==='registered') totals.students += r.names.length;
    delete r.code; delete r.rawStatus; delete r.hasGroupData;
  });
  totals.supervisors = new Set(records.filter(r=>r.state==='registered').map(r=>norm_(r.supervisor))).size;
  return {totals,records};
}
function PROJECTSUMMARY(rows) {
  const t = analyzeProjects_(rows).totals;
  return [['المؤشر','القيمة'],['أرقام المشاريع الفريدة',t.projects],['المشاريع المسجلة المؤكدة',t.registered],
    ['الطلاب في التسجيلات المؤكدة',t.students],['المشاريع المتاحة للتقديم',t.available],['صفوف بانتظار الكود',t.pending],['صفوف للمراجعة',t.issues],['مشرفون لديهم تسجيل مؤكد',t.supervisors]];
}
function getAdminDashboard() {
  if (!adminAllowed_()) throw Error('يتطلب عرض البيانات حساب المسؤول.');
  const sheet = db_();
  const data = analyzeProjects_(rows_(sheet));
  const zone = sheet.getParent().getSpreadsheetTimeZone();
  const format = d => Utilities.formatDate(d,zone,'yyyy-MM-dd HH:mm:ss');
  data.records.forEach(r => {r.date = r.date instanceof Date ? format(r.date) : String(r.date || '');});
  data.updated = format(new Date());
  return data;
}
function locate_(rows,code){
  if(typeof code!=='string'||!/^[A-Fa-f0-9]{16}$/.test(code.trim()))throw Error('الكود غير صحيح أو غير متاح');
  const matches=rows.map((r,i)=>({r,i})).filter(x=>norm_(x.r[3])===norm_(code));
  if(matches.length!==1)throw Error('الكود غير صحيح أو غير متاح');
  const x=matches[0], r=x.r;
  if(!norm_(r[2])||r[4]!=='متاح'||r.slice(5).some(Boolean))throw Error('الكود غير صحيح أو غير متاح');
  if(norm_(r[0]) && rows.some((y,i)=>i!==x.i && norm_(y[0])===norm_(r[0])))throw Error('توجد مشكلة في إعداد المشروع، راجع المسؤول');
  return x;
}
function verifyCode(code) {
  const rows = rows_(db_());
  const {r} = locate_(rows,code);
  const supervisors = [...new Set(rows.map(row => String(row[2] || '').trim()).filter(Boolean))];
  supervisors.sort((a,b) => a.localeCompare(b,'ar'));
  return {id:String(r[0]),title:String(r[1]),supervisors};
}
function registerGroup(code,names,project) {
  if (!project || ['id','title','supervisor'].some(key => typeof project[key] !== 'string')) {
    throw Error('أكمل حقول المشروع واختر المشرف');
  }
  const id = project.id.trim(), title = project.title.trim();
  if (!id || id.length > 50 || !title || title.length > 250 || [id,title].some(value => /^[=+@'-]/.test(value))) {
    throw Error('تحقق من رقم المشروع وعنوانه');
  }
  if(!Array.isArray(names)||names.length<1||names.length>5||Array.from(names).some(n=>typeof n!=='string'))throw Error('أدخل أسماء مجموعة من طالب واحد إلى خمسة طلاب');
  names=names.map(n=>n.normalize('NFKC').trim().replace(/\s+/g,' '));
  if(names.some(n=>n.length<3||n.length>120||!/^[\p{L}\p{M} .’'-]+$/u.test(n)||! /\p{L}/u.test(n)))throw Error('تحقق من الأسماء الكاملة');
  const department = project.department, sections = project.sections;
  const departments = ['حاسبات','ذكاء','أمن سبراني'];
  const allowedSections = new Set(['صباحي','مسائي'].flatMap(study => ['a','b','c','d'].map(section => study+' / '+section)));
  if (!departments.includes(department) || !Array.isArray(sections) || sections.length!==names.length || !Array.from(sections).every(value => allowedSections.has(value)))
    throw Error('اختر القسم والدراسة والشعبة من القوائم المتاحة');
  const keys=names.map(norm_); if(new Set(keys).size!==keys.length)throw Error('الأسماء مكررة داخل المجموعة');
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try{const s=db_(), rows=rows_(s), x=locate_(rows,code);
    if (norm_(project.supervisor) !== norm_(x.r[2])) throw Error('الكود مخصص لمشرف آخر. تحقق من اسم المشرف المختار');
    if (rows.some((r,i) => i !== x.i && norm_(r[0]) === norm_(id))) throw Error('رقم المشروع مستخدم مسبقاً');
    if (rows.some((r,i) => i !== x.i && norm_(r[1]) === norm_(title))) throw Error('عنوان المشروع مستخدم مسبقاً');
    const used=new Set(rows.flatMap(r=>r.slice(5,10).filter(Boolean).map(norm_)));
    if(keys.some(k=>used.has(k)))throw Error('أحد الأسماء مسجل مسبقاً؛ راجع المسؤول إذا كان تشابهاً في الأسماء');
    if(s.getMaxColumns()<17 || s.getRange(1,12).getValue()!=='القسم') throw Error('يجب على المسؤول تهيئة النظام بعد الترقية');
    s.getRange(x.i+2,1,1,17).setValues([[id,title,x.r[2],x.r[3],'مسجل',...names,...Array(5-names.length).fill(''),new Date(),department.trim(),...sections.map(s=>s.trim()),...Array(5-names.length).fill('')]]); SpreadsheetApp.flush();
    return {id,title,supervisor:String(x.r[2]),department:department.trim(),names,sections:sections.map(s=>s.trim())};
  }finally{lock.releaseLock();}
}
