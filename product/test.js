// Runs Code.gs against stand-ins for Google's services. node test.js
const fs=require('fs'),vm=require('vm'),assert=require('assert');
let sent=[],quota=100,rows=[],props={SHEET_ID:'x'},failFor='';
const col=n=>n-1;
const sh={appendRow:r=>rows.push([...r]),getLastRow:()=>rows.length,
 getRange:(r,c,h,w)=>({getValues:()=>[rows[r-1].slice()],setValue:v=>{rows[r-1][col(c)]=v}}),
 getDataRange:()=>({getValues:()=>rows.map(r=>r.slice())})};
const send=(a,b,c)=>{const m=typeof a==='object'?a:{to:a,subject:b,body:c};if(m.to===failFor)throw Error('Invalid email');sent.push(m)};
const ctx={Date,console,Logger:{log(){}},SpreadsheetApp:{openById:()=>({getSheetByName:()=>sh,getUrl:()=>'url'}),flush(){}},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]})},
 LockService:{getScriptLock:()=>({waitLock(){},releaseLock(){}})},
 Session:{getScriptTimeZone:()=>'UTC',getEffectiveUser:()=>({getEmail:()=>'owner@example.com'})},
 Utilities:{formatDate:d=>d.toISOString().slice(0,10)},
 MailApp:{getRemainingDailyQuota:()=>quota,sendEmail:send}};
vm.createContext(ctx);
vm.runInContext(fs.readFileSync(__dirname+'/Code.gs','utf8')+';globalThis.X={CONFIG,HEAD,COL,safeCell,compose}',ctx);
const {CONFIG,HEAD,COL,safeCell}=ctx.X;CONFIG.reviewLink='https://example.com/r';
const ans=o=>({response:{getItemResponses:()=>Object.entries(o).map(([k,v])=>({getItem:()=>({getTitle:()=>k}),getResponse:()=>v}))}});
const cust=()=>sent.filter(m=>m.to!=='owner@example.com');
const reset=()=>{rows=[[...HEAD]];sent=[];quota=100;failFor=''};
let n=0;const t=(name,f)=>{reset();f();n++;console.log('ok  '+name)};
const enquire=(e='a@example.com')=>ctx.onEnquiry(ans({Name:'Ana',Email:e,Service:'Haircut','Preferred day':'Friday',Message:'hi'}));
t('new enquiry is answered at once, reply goes to owner',()=>{enquire();assert.equal(sent.length,1);assert.match(sent[0].subject,/We got your enquiry/);assert.equal(sent[0].replyTo,'owner@example.com');assert(rows[1][COL.Replied])});
t('no follow-up before 24h',()=>{enquire();ctx.dailyRun();assert.equal(cust().length,1)});
t('one follow-up after 24h, never a second',()=>{enquire();rows[1][COL.Replied]=new Date(Date.now()-25*36e5);ctx.dailyRun();ctx.dailyRun();assert.equal(cust().length,2);assert.match(cust()[1].subject,/Still interested/)});
t('reminder the day before, once',()=>{enquire();rows[1][COL.Status]='Booked';rows[1][COL['Booked for']]=new Date(Date.now()+864e5);ctx.dailyRun();ctx.dailyRun();assert.equal(cust().length,2);assert.match(cust()[1].subject,/tomorrow/)});
t('review request the day after, once',()=>{enquire();rows[1][COL.Status]='Booked';rows[1][COL['Booked for']]=new Date(Date.now()-864e5);ctx.dailyRun();ctx.dailyRun();assert.equal(cust().length,2);assert.match(cust()[1].body,/example.com\/r/)});
t('old bookings are not chased',()=>{enquire();rows[1][COL.Status]='Booked';rows[1][COL['Booked for']]=new Date(Date.now()-10*864e5);ctx.dailyRun();assert.equal(cust().length,1)});
t('closed enquiries get nothing',()=>{enquire();rows[1][COL.Status]='Closed';rows[1][COL.Replied]=new Date(0);ctx.dailyRun();assert.equal(cust().length,1)});
t('booked without a valid date gets nothing',()=>{enquire();rows[1][COL.Status]='Booked';rows[1][COL['Booked for']]='soon';ctx.dailyRun();assert.equal(cust().length,1)});
t('one bad address does not stop the rest, owner is told',()=>{enquire('bad@example.com');enquire('b@example.com');rows[1][COL.Replied]=rows[2][COL.Replied]=new Date(0);failFor='bad@example.com';ctx.dailyRun();assert(rows[2][COL['Followed up']]);assert(!rows[1][COL['Followed up']]);assert.match(sent.at(-1).body,/Could not send/)});
t('quota used up: reply waits, then goes next run',()=>{quota=0;enquire();assert.equal(sent.length,0);quota=100;ctx.dailyRun();assert.equal(cust().length,1)});
t('formula text is neutralised',()=>{assert.equal(safeCell('=IMPORTXML(1)'),"'=IMPORTXML(1)")});
console.log(n+' passed');
