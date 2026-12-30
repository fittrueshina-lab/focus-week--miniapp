const fs=require('node:fs'),vm=require('node:vm'),assert=require('node:assert/strict'),crypto=require('node:crypto');
const tokens={'TELEGRAM_BOT_TOKEN':'test-offline-not-a-real-secret','TRAINER_TELEGRAM_ID':'900','SPREADSHEET_ID':'P','QUESTIONNAIRE_SPREADSHEET_ID':'Q'};
class Sheet{constructor(rows=[]){this.rows=rows;this.cols=26;this.writes=0}
getLastRow(){return this.rows.length}
getMaxColumns(){return this.cols}
insertColumnsAfter(_,num){this.cols+=num}
setFrozenRows(){}
appendRow(x){this.rows.push([...x]);this.writes++}
getDataRange(){return this.getRange(1,1,this.rows.length,Math.max(...this.rows.map(x=>x.length),1))}
getRange(r,c,n=1,w=1){return {getValues:()=>Array.from({length:n},(_,i)=>Array.from({length:w},(_,j)=>this.rows[r-1+i]?.[c-1+j]??'')),setValues:v=>{for(let i=0;i<n;i++){this.rows[r-1+i]??=[];for(let j=0;j<w;j++)this.rows[r-1+i][c-1+j]=v[i][j]}this.writes++},setNumberFormat:()=>{},setValue:v=>{this.rows[r-1]??=[];this.rows[r-1][c-1]=v;this.writes++}}}
}
const books={P:new Map(),Q:new Map()};
const H=(x,k)=>crypto.createHmac('sha256',Buffer.isBuffer(k)?k:Buffer.from(k)).update(Buffer.isBuffer(x)?x:Buffer.from(x)).digest();
const ctx=vm.createContext({console,PropertiesService:{getScriptProperties:()=>({getProperty:k=>tokens[k]})},SpreadsheetApp:{openById:id=>({getSheetByName:n=>books[id].get(n)||null,insertSheet:n=>{const s=new Sheet();books[id].set(n,s);return s}})},Utilities:{computeHmacSha256Signature:(x,k)=>Array.from(H(x,k)),newBlob:x=>({getBytes:()=>Buffer.from(x)})},LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},ContentService:{MimeType:{JSON:'JSON'},createTextOutput:x=>({setMimeType:()=>JSON.parse(x)})}});
vm.runInContext(fs.readFileSync(__dirname+'/Code.gs','utf8'),ctx);
const hdr=Array.from(ctx.REPORT_HEADERS);
books.P.set('Недельные отчёты',new Sheet([hdr]));
function sign(id,delta=0){let p={auth_date:String(Math.floor(Date.now()/1000)+delta),user:JSON.stringify({id:Number(id)})};let check=Object.keys(p).sort().map(k=>k+'='+p[k]).join('\n');p.hash=H(check,H(tokens.TELEGRAM_BOT_TOKEN,'WebAppData')).toString('hex');return new URLSearchParams(p).toString()}
function req(id,action,report={},extra={},raw){return ctx.doPost({postData:{contents:JSON.stringify({action,initData:raw===undefined?sign(id):raw,report,...extra})}})}
function eq(result,val,msg){assert.equal(result,val,msg);console.log('PASS',msg)}
const profile=(first,age=31)=>({first,last:'Тест',sex:'female',age,height:170,start:72,goal:68,waist:80,hips:99,neck:32});
for(const [id,n] of [['101','Альфа'],['202','Бета'],['900','Тренер']])eq(req(id,'saveProfile',profile(n)).ok,true,'profile '+n);
eq(req('303','saveProfile',profile('Несовершеннолетний',16)).profile.goal,'—','16 years can register, goal ignored');
const A={consent:true,answers:{goals:'SYNTHETIC_ALPHA',health:'FAKE_A'}},B={consent:true,answers:{goals:'SYNTHETIC_BETA',health:'FAKE_B'}};
eq(req('101','saveQuestionnaire',A).ok,true,'A questionnaire saved');eq(req('202','saveQuestionnaire',B).ok,true,'B questionnaire saved');
eq(books.Q.get(ctx.START_SHEET).rows.length,3,'separate sheet has two rows');
eq(req('101','questionnaire',{participantId:'202'},{userId:'202',trainer:true}).questionnaire.answers.goals,'SYNTHETIC_ALPHA','A cannot request B questionnaire by modifying ID or role');
eq(req('202','questionnaire',{participantId:'101'}).questionnaire.answers.goals,'SYNTHETIC_BETA','B cannot read A');
eq(req('101','saveQuestionnaire',{...A,participantId:'202'}, {userId:'202'}).ok,true,'owner derived only from signed ID');
eq(req('202','questionnaire').questionnaire.answers.goals,'SYNTHETIC_BETA','B untouched after A save');
eq(req('101','trainerList',{}, {role:'trainer',trainer:true}).error,'ACCESS_DENIED','A denied trainer list');
eq(req('202','trainerParticipant',{participantId:'101'}).error,'ACCESS_DENIED','B denied trainer details');
for(const [id,name] of [['101','A'],['202','B']]){
 for(let i=0;i<5;i++){const r=req(id,'saveReport',{reportId:'test_'+name+'_week_'+i,date:new Date(Date.now()-(4-i)*96*3600000).toISOString(),data:{avg:70+i,waist:80+i,steps:5000+i*100,comment:'synthetic_'+name}});eq(r.ok,true,'report '+name+' week '+(i+1));}
}
const aReports=req('101','reports',{participantId:'202'},{userId:'202'}).reports;
eq(aReports.length,5,'A has five only');eq(aReports.every(r=>r.data.comment==='synthetic_A'),true,'A network reply contains only A');
eq(req('202','reports').reports.every(r=>r.data.comment==='synthetic_B'),true,'B network reply contains only B');
eq(req('101','saveReport',{reportId:'test_B_week_0',date:new Date().toISOString(),data:{comment:'INVALID'}}).error,'BAD_REPORT','cross-owner report ID rejected');
eq(req('900','trainerList').participants.length,4,'trainer sees list');const result=req('900','trainerParticipant',{participantId:'101'});eq(result.participant.questionnaire.answers.goals,'SYNTHETIC_ALPHA','trainer sees selected survey');eq(result.participant.reports.length,5,'trainer sees selected reports');
eq(req('101','reports',{}, {},'').error,'UNAUTHORIZED','missing signature denied');
let forged=sign('101').replace(/hash=./,'hash=z');eq(req('101','questionnaire',{}, {},forged).error,'UNAUTHORIZED','forged signature denied');
eq(req('101','reports',{}, {},sign('101',-7200)).error,'UNAUTHORIZED','expired signature denied');
let altered=new URLSearchParams(sign('101'));altered.set('user',JSON.stringify({id:202}));eq(req('101','questionnaire',{}, {},altered.toString()).error,'UNAUTHORIZED','signed owner tampering denied');
delete tokens.TRAINER_TELEGRAM_ID;eq(req('900','trainerList').error,'ACCESS_DENIED','unconfigured admin denied');tokens.TRAINER_TELEGRAM_ID='900';
eq(req('303','saveQuestionnaire',A).error,'ADULT_FEATURE','minor health questionnaire denied');eq(req('303','saveReport',{reportId:'minor_test',date:new Date().toISOString(),data:{}}).error,'ADULT_FEATURE','minor weight report denied');
eq(req('101','saveQuestionnaire',{consent:false,answers:{}}).error,'BAD_REQUEST','consent required');
eq(req('101','saveQuestionnaire',{consent:true,answers:{unexpected:'value'}}).error,'BAD_REQUEST','unknown schema field denied');
eq(books.P.get('Недельные отчёты').rows[0].length,19,'existing nineteen columns retained');
eq(books.P.get('Участники').rows[0].length,12,'existing twelve profile columns retained');
console.log('ALL PRIVACY CHECKS PASSED');
