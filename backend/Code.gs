/** FOCUS backend v1.9.4 — direct SpreadsheetApp bridge; archive retains legacy service account code. */
var REPORTS_SPREADSHEET_ID='1C0M094mlXAAwKJ32tUkCq8DEpDLlF8z2tNFbWPDTMLU';
var REPORTS_SHEET_NAME='Недельные отчёты';
var REPORT_PERIOD_MS=72*60*60*1000, MAX_REPORT_WEEKS=16, MAX_INIT_DATA_AGE_SECONDS=3600;
var REPORT_HEADERS=['ID отчёта','Telegram ID','Дата сохранения','Неделя программы','Средние ккал за неделю','Средний вес за неделю, кг','Минимальный вес за неделю, кг','Шея (ОШ), см','Талия (ОТ), см','Бёдра (ОБ), см','Среднее количество шагов','Уровень голода','Самочувствие','Точность FatSecret (1–5)','Лёгкость соблюдения плана (1–5)','Количество тренировок','Месячные с прошлого отчёта','Дата начала месячных','Комментарий'];
function doGet(e){return jsonOutput_({ok:false,error:'POST_REQUIRED'});}
function doPost(e){try{var raw=e&&e.postData&&e.postData.contents;if(!raw||raw.length>20000)throw Error('BAD_REQUEST');var req=JSON.parse(raw);var userId=verifyTelegramInitData_(req.initData||'');if(['profile','saveProfile'].indexOf(req.action)>=0)return jsonOutput_(profileAction_(req,userId));if(['questionnaire','saveQuestionnaire','trainerList','trainerParticipant'].indexOf(req.action)>=0)return jsonOutput_(questionnaireAction_(req,userId));if(req.action==='reports'){requireAdultProfile_(userId);return jsonOutput_({ok:true,reports:readReportsForUser_(userId)});}if(req.action!=='saveReport')throw Error('BAD_REQUEST');requireAdultProfile_(userId);var r=req.report||{},id=cleanText_(r.reportId,80);if(!/^[A-Za-z0-9_-]{8,80}$/.test(id))throw Error('BAD_REPORT');var date=new Date(r.date);if(!Number.isFinite(date.getTime())||date.getTime()>Date.now()+60000)throw Error('BAD_REPORT');var d=r.data||{},row=[id,userId,date.toISOString(),0,numberOrDash_(d.kcal),numberOrDash_(d.avg),numberOrDash_(d.min),numberOrDash_(d.neck),numberOrDash_(d.waist),numberOrDash_(d.hips),numberOrDash_(d.steps),safeSheetText_(d.hunger,100),safeSheetText_(d.feel,100),numberOrDash_(d.fatsecret),numberOrDash_(d.ease),numberOrDash_(d.work),safeSheetText_(d.cycle,100),safeSheetText_(d.cycleDate,40),safeSheetText_(d.comment,5000)];var lock=LockService.getScriptLock();lock.waitLock(10000);try{var rows=readSheetValues_(),entries=[];for(var i=1;i<rows.length;i++){if(String(rows[i][0]||'')===id){if(String(rows[i][1]||'')!==userId)throw Error('BAD_REPORT');return jsonOutput_({ok:true,duplicate:true,reportId:id,week:Number(rows[i][3])});}if(String(rows[i][1]||'')===userId)entries.push({row:i+1,date:new Date(rows[i][2]),reportId:String(rows[i][0])});}entries.push({row:-1,date:date,reportId:id});var planned=assignProgramWeeks_(entries);if(!planned[id]||planned[id]>MAX_REPORT_WEEKS)throw Error('LIMIT_REACHED');row[3]=planned[id];appendSheetRow_(row);entries[entries.length-1].row=rows.length+1;var weeks=assignProgramWeeks_(entries);updateWeeks_(entries,weeks);return jsonOutput_({ok:true,reportId:id,week:weeks[id]});}finally{lock.releaseLock();}}catch(err){return jsonOutput_({ok:false,error:publicError_(err)});}}
function verifyTelegramInitData_(raw){var token=PropertiesService.getScriptProperties().getProperty('TELEGRAM_BOT_TOKEN');if(!token)throw Error('NOT_CONFIGURED');if(!raw||raw.length>4096)throw Error('UNAUTHORIZED');var p=parseQuery_(raw),hash=String(p.hash||'').toLowerCase();if(!/^[a-f0-9]{64}$/.test(hash))throw Error('UNAUTHORIZED');delete p.hash;var check=Object.keys(p).sort().map(function(k){return k+'='+p[k];}).join('\n'),secret=Utilities.computeHmacSha256Signature(token,'WebAppData'),sig=bytesToHex_(Utilities.computeHmacSha256Signature(Utilities.newBlob(check).getBytes(),secret));if(!constantTimeEqual_(sig,hash))throw Error('UNAUTHORIZED');var auth=Number(p.auth_date||0),now=Math.floor(Date.now()/1000);if(!auth||auth>now+60||now-auth>MAX_INIT_DATA_AGE_SECONDS)throw Error('UNAUTHORIZED');var user;try{user=JSON.parse(p.user||'{}');}catch(_){throw Error('UNAUTHORIZED');}var id=user&&user.id!=null?String(user.id):'';if(!/^\d{1,24}$/.test(id))throw Error('UNAUTHORIZED');return id;}
function readReportsForUser_(userId){var rows=readSheetValues_();if(rows.length<2)return[];return rows.slice(1).filter(function(r){return String(r[1]||'')===userId;}).map(function(r){return{reportId:String(r[0]||''),date:String(r[2]||''),week:Number(r[3])||1,data:{kcal:r[4],avg:r[5],min:r[6],neck:r[7],waist:r[8],hips:r[9],steps:r[10],hunger:r[11],feel:r[12],fatsecret:r[13],ease:r[14],work:r[15],cycle:r[16],cycleDate:r[17],comment:r[18]}};}).sort(function(a,b){return new Date(a.date)-new Date(b.date);});}
function reportSheet_(){var id=PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')||REPORTS_SPREADSHEET_ID;var s=SpreadsheetApp.openById(id).getSheetByName(REPORTS_SHEET_NAME);if(!s)throw Error('NOT_CONFIGURED');return s;}
function initialize(){var s=reportSheet_(),rows=readSheetValues_();if(!rows.length||REPORT_HEADERS.some(function(h,i){return rows[0][i]!==h;}))throw Error('NOT_CONFIGURED');return 'FOCUS report sheet is ready';}
function readSheetValues_(){var s=reportSheet_(),n=s.getLastRow();if(!n)return [];var rows=s.getRange(1,1,n,19).getValues();if(REPORT_HEADERS.some(function(h,i){return rows[0][i]!==h;}))throw Error('NOT_CONFIGURED');return rows;}
function appendSheetRow_(row){var s=reportSheet_();s.getRange(s.getLastRow()+1,2).setNumberFormat('@');s.appendRow(row);}
function updateWeeks_(entries,weeks){var s=reportSheet_();entries.filter(function(x){return x.row>1;}).forEach(function(x){s.getRange(x.row,4).setValue(weeks[x.reportId]);});}
function assignProgramWeeks_(entries){var sorted=entries.slice().sort(function(a,b){return a.date.getTime()-b.date.getTime();}),week=0,anchor=null,result={};sorted.forEach(function(x){var t=x.date.getTime();if(!Number.isFinite(t))throw Error('BAD_REPORT');if(anchor===null||t-anchor>=REPORT_PERIOD_MS){week++;anchor=t;}result[x.reportId]=week;});return result;}
function parseQuery_(q){var r=Object.create(null);String(q).split('&').forEach(function(x){if(!x)return;var i=x.indexOf('='),k=i<0?x:x.slice(0,i),v=i<0?'':x.slice(i+1);var key=decodeURIComponent(k.replace(/\+/g,' '));if(Object.prototype.hasOwnProperty.call(r,key))throw Error('UNAUTHORIZED');r[key]=decodeURIComponent(v.replace(/\+/g,' '));});return r;}
function numberOrDash_(v){var t=String(v==null?'':v).trim();if(!t||t==='—'||t==='-')return'—';var n=Number(t.replace(/\s/g,'').replace(',','.'));return Number.isFinite(n)?n:'—';}
function safeSheetText_(v,max){var t=cleanText_(v,max);return/^[=+\-@]/.test(t)?"'"+t:t;}
function cleanText_(v,max){return String(v==null?'':v).trim().slice(0,max);}
function bytesToHex_(a){return a.map(function(b){var n=(b+256)%256;return('0'+n.toString(16)).slice(-2);}).join('');}
function constantTimeEqual_(a,b){if(a.length!==b.length)return false;var d=0;for(var i=0;i<a.length;i++)d|=a.charCodeAt(i)^b.charCodeAt(i);return d===0;}
function safeCallback_(x){var c=String(x||'');return/^focusGoogleCallback[A-Za-z0-9_]{1,64}$/.test(c)?c:'';}
function jsonp_(cb,x){var s=JSON.stringify(x);return cb?ContentService.createTextOutput(cb+'('+s+');').setMimeType(ContentService.MimeType.JAVASCRIPT):jsonOutput_(x);}
function jsonOutput_(x){return ContentService.createTextOutput(JSON.stringify(x)).setMimeType(ContentService.MimeType.JSON);}
function publicError_(e){var m=String(e&&e.message||'ERROR');return['UNAUTHORIZED','NOT_CONFIGURED','LIMIT_REACHED','BAD_REQUEST','BAD_REPORT','ADULT_FEATURE','PROFILE_REQUIRED','ACCESS_DENIED'].indexOf(m)>=0?m:'ERROR';}
function profileAction_(req,id){
 var props=PropertiesService.getScriptProperties(),admin=isTrainer_(id);
 var lock=LockService.getScriptLock();lock.waitLock(10000);
 try{
 var book=SpreadsheetApp.openById(props.getProperty('SPREADSHEET_ID')||REPORTS_SPREADSHEET_ID),sheet=book.getSheetByName('Участники');
 var headers=['Telegram ID','Имя','Фамилия','Пол','Возраст','Рост','Стартовый вес','Целевой вес','Шея','Талия','Бёдра','Дата обновления'];
 if(!sheet){sheet=book.insertSheet('Участники');sheet.appendRow(headers);sheet.setFrozenRows(1);}
 var rows=sheet.getDataRange().getValues();if(headers.some(function(h,i){return rows[0][i]!==h}))throw Error('NOT_CONFIGURED');
 var keys=['first','last','sex','age','height','start','goal','neck','waist','hips'],index=rows.findIndex(function(row,i){return i>0&&String(row[0])===id}),p=null;
 if(req.action==='saveProfile'){
 var d=req.report||{},values=[id],age=Number(d.age);if(!Number.isInteger(age)||age<16||age>120)throw Error('BAD_REQUEST');
 keys.forEach(function(k,i){var v=String(d[k]==null?'':d[k]).trim();if(age<18&&i>=5){values.push('—');return;}if(i<3){if(!v||v.length>100||(k==='sex'&&['female','male'].indexOf(v)<0))throw Error('BAD_REQUEST');values.push(safeSheetText_(v,100));}else{var n=Number(v.replace(',','.'));if((k==='goal'||i>=7)&&(!v||v==='—')){values.push('—');return;}if(!Number.isFinite(n)||n<=0||n>500||(k==='age'&&(!Number.isInteger(n)||n<16||n>120)))throw Error('BAD_REQUEST');values.push(n);}});
 values.push(new Date().toISOString());if(index<0){sheet.getRange(sheet.getLastRow()+1,1).setNumberFormat('@');sheet.appendRow(values);}else sheet.getRange(index+1,1,1,values.length).setValues([values]);p={};keys.forEach(function(k,i){p[k]=values[i+1]});
 }else if(index>=0){p={};keys.forEach(function(k,i){p[k]=rows[index][i+1]});}
 return {ok:true,profile:p,trainer:admin};
 }finally{lock.releaseLock();}
}


// No IDs, credentials, answers or real participant fixtures belong in public source.
// The spreadsheet ID below is read only from private script properties.
// All new actions run after Telegram HMAC verification. No client-supplied role or owner.
var START_SHEET='Стартовые анкеты · Mini App';
var Q_FIELDS=[
 ['phone','Телефон для связи'],['email','Электронная почта'],['location','Страна и город'],
 ['goals','Цели и ожидания от ФОКУС'],['history','История и точка А'],
 ['weightGoal','Желаемое изменение веса за поток'],['diets','Предыдущий опыт диет'],
 ['barriers','Что может мешать'],['yearMin','Минимальный вес за последний год'],
 ['childhood','Особенности телосложения в детстве',['ПОЛНЫМ РЕБЕНКОМ','С НОРМАЛЬНЫМ % ЖИРА','ДАЖЕ  ХУДОЩАВЫМ']],
 ['dailyActivity','Повседневная активность',['минимальный (работа и спать )','средний (прогулки 2 раза в неделю)','максимальный ( хожу очень много каждый день, больше 10 тыс шагов в день)']],
 ['training','Тренировочная активность',['не тренируюсь','в среднем 2 тренировки в неделю','стабильно от 3 тренировок и более в неделю']],
 ['gym','Тренировки с прогрессией',['ДА','НЕТ','НЕТ, НО ПЛАНИРУЮ В БЛИЖАЙШЕЕ ВРЕМЯ','НЕТ И НЕ ПЛАНИРУЮ']],
 ['sleep','Сон'],['digestion','Регулярность стула',['ДА','НЕТ']],
 ['health','Диагностированные состояния'],['medication','Принимаемые препараты'],
 ['nutrition','Тип питания',['всеядный','веган ( не  ем мясо, рыбу, молочку  и вообще все  что животного происхождения)','вегетарианец ( не ем мясо и рыбу)']],
 ['concerns','Опасения и предыдущий опыт'],['source','Откуда узнали о ФОКУС']
];
var Q_HEADERS=['Telegram ID','Дата сохранения','ФИО','Возраст','Рост','Стартовый вес','Талия','Бёдра','Согласие на хранение анкеты'].concat(Q_FIELDS.map(function(f){return f[1];}));
var PROFILE_KEYS=['first','last','sex','age','height','start','goal','neck','waist','hips'];
function isTrainer_(id){var configured=String(PropertiesService.getScriptProperties().getProperty('TRAINER_TELEGRAM_ID')||'');return /^\d{1,24}$/.test(configured)&&configured===id;}
function requireTrainer_(id){if(!isTrainer_(id))throw Error('ACCESS_DENIED');}
function allProfiles_(){
 var s=SpreadsheetApp.openById(PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID')||REPORTS_SPREADSHEET_ID).getSheetByName('Участники');
 if(!s||s.getLastRow()<2)return [];
 var rows=s.getRange(2,1,s.getLastRow()-1,12).getValues();
 return rows.filter(function(r){return /^\d{1,24}$/.test(String(r[0]));}).map(function(r){var p={};PROFILE_KEYS.forEach(function(k,i){p[k]=r[i+1];});return {id:String(r[0]),profile:p,updated:String(r[11]||'')};});
}
function getProfile_(id){var hit=allProfiles_().find(function(v){return v.id===id;});return hit?hit.profile:null;}
function requireAdultProfile_(id){var p=getProfile_(id);if(!p)throw Error('PROFILE_REQUIRED');var n=Number(p.age);if(!Number.isInteger(n)||n<18||n>120)throw Error('ADULT_FEATURE');return p;}
function questionnaireSheet_(create){
 var id=PropertiesService.getScriptProperties().getProperty('QUESTIONNAIRE_SPREADSHEET_ID');
 if(!id)throw Error('NOT_CONFIGURED');
 var book=SpreadsheetApp.openById(id),s=book.getSheetByName(START_SHEET);
 if(!s&&create){s=book.insertSheet(START_SHEET);if(s.getMaxColumns()<Q_HEADERS.length)s.insertColumnsAfter(s.getMaxColumns(),Q_HEADERS.length-s.getMaxColumns());s.getRange(1,1,1,Q_HEADERS.length).setValues([Q_HEADERS]);s.setFrozenRows(1);}
 if(s){var h=s.getRange(1,1,1,Q_HEADERS.length).getValues()[0];if(Q_HEADERS.some(function(v,i){return h[i]!==v;}))throw Error('NOT_CONFIGURED');}
 return s;
}
function questionnaireRows_(s){return s&&s.getLastRow()>1?s.getRange(2,1,s.getLastRow()-1,Q_HEADERS.length).getValues():[];}
function surveyFromRow_(r){if(!r)return null;var data={};Q_FIELDS.forEach(function(x,i){data[x[0]]=String(r[i+9]||'');});return {updated:String(r[1]||''),answers:data};}
function questionnaireAction_(req,id){
 var a=req.action, data=req.report||{};
 if(a==='trainerList'||a==='trainerParticipant'){
  requireTrainer_(id);
  var people=allProfiles_(), rows=questionnaireRows_(questionnaireSheet_(false));
  if(a==='trainerList'){
   var reports=readSheetValues_().slice(1);
   return {ok:true,participants:people.map(function(x){return {id:x.id,name:x.profile.first+' '+x.profile.last,age:x.profile.age,hasQuestionnaire:rows.some(function(r){return String(r[0])===x.id;}),reportCount:new Set(reports.filter(function(r){return String(r[1])===x.id;}).map(function(r){return r[3];})).size};})};
  }
  var target=String(data.participantId||'');if(!/^\d{1,24}$/.test(target))throw Error('BAD_REQUEST');var found=people.find(function(x){return x.id===target;});if(!found)throw Error('BAD_REQUEST');
  var adult=Number(found.profile.age)>=18;
  return {ok:true,participant:{id:target,profile:found.profile,questionnaire:adult?surveyFromRow_(rows.find(function(r){return String(r[0])===target;})):null,reports:adult?readReportsForUser_(target):[]}};
 }
 var p=requireAdultProfile_(id);
 if(a==='questionnaire'){var rows=questionnaireRows_(questionnaireSheet_(false));return {ok:true,questionnaire:surveyFromRow_(rows.find(function(r){return String(r[0])===id;}))};}
 if(a!=='saveQuestionnaire'||data.consent!==true||!data.answers||typeof data.answers!=='object'||Array.isArray(data.answers))throw Error('BAD_REQUEST');
 var answers=data.answers, keys=Object.keys(answers);
 if(keys.some(function(k){return !Q_FIELDS.some(function(f){return f[0]===k;});}))throw Error('BAD_REQUEST');
 var out=[id,new Date().toISOString(),safeSheetText_(p.first+' '+p.last,200),p.age,p.height,p.start,p.waist,p.hips,'Да'];
 Q_FIELDS.forEach(function(f){var v=answers[f[0]];if(v==null)v='';if(typeof v!=='string'||v.length>700)throw Error('BAD_REQUEST');if(f[2]&&v&&f[2].indexOf(v)<0)throw Error('BAD_REQUEST');out.push(safeSheetText_(v,700));});
 var lock=LockService.getScriptLock();lock.waitLock(10000);
 try{var s=questionnaireSheet_(true),rows=questionnaireRows_(s),index=rows.findIndex(function(r){return String(r[0])===id;});var at=index<0?s.getLastRow()+1:index+2;s.getRange(at,1).setNumberFormat('@');s.getRange(at,1,1,out.length).setValues([out]);return {ok:true,questionnaire:surveyFromRow_(out)};}finally{lock.releaseLock();}
}
// Read-only schema/config check from the editor, never a public action.
function checkQuestionnaire(){var s=questionnaireSheet_(false);return s?'FOCUS questionnaire tab ready':'FOCUS questionnaire destination ready; tab created only on first adult save';}
