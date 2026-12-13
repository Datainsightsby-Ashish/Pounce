const fs=require('fs'),vm=require('vm');
const sheets={};let activeRow=2;const alerts=[];
function Range(sh,d,r,c,nr,nc){return{
  setValues(v){v.forEach((row,i)=>row.forEach((x,j)=>{while(d.length<r+i)d.push([]);d[r-1+i][c-1+j]=x}));return this},
  setValue(x){return this.setValues([[x]])},
  getValues(){return Array.from({length:nr},(_,i)=>Array.from({length:nc},(_,j)=>(d[r-1+i]||[])[c-1+j]??''))},
  getValue(){return this.getValues()[0][0]},
  clearContent(){for(let i=0;i<nr;i++)for(let j=0;j<nc;j++)if(d[r-1+i])d[r-1+i][c-1+j]='';return this},
  getSheet(){return sh},getRow(){return r},getColumn(){return c},
  setFontWeight(){return this},setDataValidation(){return this},setNote(t){sh.notes[r+','+c]=t;return this}}}
function Sheet(n){const d=[];const sh={n,d,notes:{},hidden:[],
 getName(){return n},
 getRange(r,c,nr=1,nc=1){return Range(sh,d,r,c,nr,nc)},
 getActiveCell(){return{getRow:()=>activeRow}},
 getDataRange(){const w=Math.max(1,...d.map(r=>r.length));return{getValues:()=>d.map(r=>Array.from({length:w},(_,j)=>r[j]??''))}},
 appendRow(row){d.push([...row])},getLastRow(){return d.length},setFrozenRows(){},hideSheet(){},hideColumns(c){sh.hidden.push(c)}};return sh}

/* ---- a tiny pretend Google Doc: paragraphs with per-letter bold, bullets, tables ---- */
const ET={PARAGRAPH:'P',LIST_ITEM:'L',TABLE:'T',TABLE_ROW:'R',TABLE_CELL:'C',HORIZONTAL_RULE:'H',PAGE_BREAK:'B'};
function Par(type,text,boldN=0){const o={_c:text.split(''),_a:text.split('').map((_,i)=>({BOLD:i<boldN,FONT_SIZE:11,FOREGROUND_COLOR:null}))};
 o.getType=()=>type;o.asParagraph=()=>o;o.asListItem=()=>o;o.getText=()=>o._c.join('');
 o.copy=()=>{const c=Par(type,'');c._c=[...o._c];c._a=o._a.map(a=>({...a}));return c};
 o.removeFromParent=()=>{o._p.kids.splice(o._p.kids.indexOf(o),1)};
 o.editAsText=()=>({getText:()=>o.getText(),getAttributes:i=>({...o._a[i]}),
  setAttributes(s,e,a){for(let i=s;i<=e;i++)Object.assign(o._a[i],a)},
  deleteText(s,e){o._c.splice(s,e-s+1);o._a.splice(s,e-s+1)},
  insertText(i,t){const prev={...o._a[i-1]};o._c.splice(i,0,...t.split(''));o._a.splice(i,0,...t.split('').map(()=>({...prev})))},   // new letters copy the letter before them
  setText(t){o._c=t.split('');o._a=t.split('').map(()=>({BOLD:false,FONT_SIZE:10,FOREGROUND_COLOR:null}))}});   // worst case: new letters fall back to the document default look
 return o}
function Box(type,kids){const o={kids};kids.forEach(k=>k._p=o);
 o.getType=()=>type;o.asTable=()=>o;o.asTableRow=()=>o;o.asTableCell=()=>o;
 o.getNumChildren=()=>o.kids.length;o.getChild=i=>o.kids[i];
 o.copy=()=>Box(type,o.kids.map(k=>k.copy()));return o}
function Body(kids){const o=Box('body',kids);
 o.getText=()=>{const t=[];(function w(e){if(e._c)t.push(e.getText());else(e.kids||[]).forEach(w)})(o);return t.join('\n')};
 o.getPageWidth=()=>595;o.getPageHeight=()=>842;o.getMarginTop=()=>36;o.getMarginBottom=()=>36;o.getMarginLeft=()=>40;o.getMarginRight=()=>40;
 for(const m of['PageWidth','PageHeight','MarginTop','MarginBottom','MarginLeft','MarginRight'])o['set'+m]=()=>{};
 const add=x=>{x._p=o;o.kids.push(x);return x};
 o.appendParagraph=add;o.appendListItem=x=>breakCopy?x:add(x);o.appendTable=add;o.appendHorizontalRule=()=>{};o.appendPageBreak=add;
 return o}
let breakCopy=false;
const master=()=>Body([
 Par('P','Asha Test',9),
 Par('P','asha@x.com | +91 98765 43210 | linkedin.com/in/asha'),
 Par('P','SUMMARY',7),
 Par('P','Data analyst with 3 years of experience in SQL and Excel.'),
 Par('P','SKILLS',6),
 Box('T',[Box('R',[Box('C',[Par('P','Skills: SQL, Excel, Power BI',7)])])]),
 Par('P','EXPERIENCE',10),
 Par('L','Built dashboards at Acme that cut reporting time by 40%.'),
 Par('P','Acme | Data Analyst | 2019 - 2022')]);
const masterBody=master();const resume=masterBody.getText();
const madeDocs={};

const props={},cache={},docs=[],fetched=[];
const sent=[];
const mails=[{id:'m1',from:'Naukri <info@naukri.com>',subject:'Jobs for you',body:'<a href="https://www.naukri.com/job?a=1&amp;b=2">Data Analyst at Zeta Corp</a><a href="https://x.com/u">Unsubscribe here</a>'}];
let jobicyDown=false;
const ctx={console,JSON,Date,Math,Number,String,Array,Object,RegExp,encodeURIComponent,
 SpreadsheetApp:{getActive:()=>({getSheetByName:n=>sheets[n]||null,insertSheet:n=>sheets[n]=Sheet(n),toast(){}}),
  getActiveSheet:()=>sheets['To Apply'],getUi:()=>({alert:m=>alerts.push(m)}),
  newDataValidation:()=>({requireValueInList(){return this},build(){}})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>props[k]=v})},
 CacheService:{getScriptCache:()=>({get:k=>cache[k],put:(k,v)=>cache[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
 Utilities:{sleep(){},base64DecodeWebSafe:d=>Buffer.from(d,'base64url'),newBlob:b=>({getDataAsString:()=>Buffer.from(b).toString()})},
 Gmail:{Users:{Messages:{list:(u,o)=>({messages:(o.q.includes('from:(')?mails.filter(m=>m.from.includes('naukri')):mails).map(m=>({id:m.id}))}),
  get:(u,id)=>{const m=mails.find(x=>x.id===id);return{payload:{headers:[{name:'From',value:m.from},{name:'Subject',value:m.subject}],parts:[{mimeType:'text/html',body:{data:m.id==='m1'?Array.from(Buffer.from(m.body)):Buffer.from(m.body).toString('base64url')}}]}}}}}},
 DocumentApp:{ElementType:ET,ParagraphHeading:{HEADING2:2},
  openByUrl:()=>({getBody:()=>masterBody}),
  create:n=>{docs.push(n);const b=Body([Par('P','')]);const d={getBody:()=>b,saveAndClose(){},getUrl:()=>'https://docs/'+n};madeDocs[n]=d;return d}},
 UrlFetchApp:{fetch:(url,o)=>{let body,code=200;fetched.push(url);
  if(url.includes('greenhouse'))body={jobs:[{title:'Senior Data Analyst',location:{name:'Gurugram'},absolute_url:'https://boards.greenhouse.io/z/1',content:'&lt;p&gt;'+'SQL dashboards '.repeat(30)+'&lt;/p&gt;'},{title:'Chef',location:{name:'Gurugram'},absolute_url:'https://x',content:''}]};
  else if(url.includes('remotive.com'))body={'0-legal-notice':'x','job-count':3,jobs:[
    {title:'Data Analyst',company_name:'RemCo',candidate_required_location:'Worldwide',url:'https://remotive.com/j/1',description:'&lt;p&gt;Tom &amp;amp; Jerry&lt;/p&gt;'},
    {title:'Data Analyst',company_name:'UsCo',candidate_required_location:'USA Only',url:'https://remotive.com/j/2',description:'x'},
    {title:'Plumber',company_name:'PipeCo',candidate_required_location:'Worldwide',url:'https://remotive.com/j/9',description:'x'}]};
  else if(url.includes('remoteok.com'))body=[{legal:'link back please'},{position:'Senior Data Analyst',company:'OkCo',location:'Worldwide',url:'https://remoteok.com/j/3',description:'<p>desc</p>'}];
  else if(url.includes('himalayas.app'))body={jobs:[{title:'Data Analyst',companyName:'HimCo',locationRestrictions:['India'],applicationLink:'https://himalayas.app/a/4',description:'<p>desc &amp; more</p>'}]};
  else if(url.includes('jobicy.com')){if(jobicyDown){code=429;body={}}else body={jobs:[{jobTitle:'Data Analyst',companyName:'JobiCo',jobGeo:'APAC',url:'https://jobicy.com/j/5',jobDescription:'<p>desc</p>'}]}}
  else{sent.push(o.payload);const q=JSON.parse(o.payload),s=q.system,u=q.messages[0].content;
   const nOf=re=>Number((u.split('\n').find(l=>re.test(l))||'[-1]').match(/^\[(\d+)\]/)[1]);
   let t=s.startsWith('Below')?'[{"n":0,"role":"Data Analyst","company":"Zeta Corp","location":""}]':
     s.startsWith('Rate')?'{"score":82,"resume":"Data","why":"fits","missing":"Python"}':
     s.startsWith('Tailor')?JSON.stringify([
       {n:nOf(/Data analyst with/),text:'Data analyst with 3 years of experience in SQL and Excel, building dashboards.'},
       {n:nOf(/^\[\d+\] Skills:/),text:'Skills: SQL, Excel, Power BI, Dashboards'},
       {n:nOf(/cut reporting time/),text:'- Built dashboards at Acme that cut reporting time by 50% for managers.'},
       {n:1,text:'HACKED contact line'},{n:999,text:'nothing'}]):
     '{"type":"interview"}';
   body={content:[{type:'text',text:t}]}}
  return{getResponseCode:()=>code,getContentText:()=>JSON.stringify(body)}}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(require('path').join(__dirname,'..','src','Code.gs'),'utf8'),ctx);
const assert=require('assert');
ctx.setup();
assert(sheets.Sources,'Sources sheet is created');assert.equal(sheets.Sources.d.length,5);
assert(sheets['To Apply'],'To Apply sheet is created');assert.deepEqual(sheets['To Apply'].hidden,[11],'Key column is hidden');
sheets.Resumes.d[1]=['Data','data analyst','https://docs.google.com/d/x'];
sheets.Companies.d.push(['Zed','greenhouse','zed']);
props.AI_KEY='k';
ctx.runNow();
const J=sheets.Jobs.d;
const by=c=>J.filter((r,i)=>i>0&&r[1]===c);
assert.equal(J.length,7,'greenhouse 1 + email 1 + 4 remote boards (US-only one dropped, repeat of Jobicy dropped)');
assert.equal(J[1][2],'Senior Data Analyst');assert.equal(by('Zeta Corp')[0][5],'https://www.naukri.com/job?a=1&b=2');
assert.equal(J[1][6],82);assert(String(J[1][12]).startsWith('https://docs/'));assert(!by('Zeta Corp')[0][12]);
// remote boards
assert.equal(by('RemCo')[0][4],'Remotive');assert.equal(by('RemCo')[0][5],'https://remotive.com/j/1');
assert.equal(by('UsCo').length,0,'US-only job is dropped');assert.equal(by('PipeCo').length,0,'title not wanted');
assert.equal(by('OkCo')[0][5],'https://remoteok.com/j/3');assert.equal(by('HimCo')[0][5],'https://himalayas.app/a/4');
assert.equal(by('JobiCo').length,1,'same job from two regions is kept once');
const d=String(by('RemCo')[0][15]);assert(d.includes('Tom & Jerry')&&!d.includes('&amp;')&&!d.includes('<p>'),'text is clean: '+d);
assert(!sheets.Problems,JSON.stringify(sheets.Problems&&sheets.Problems.d));

/* ---------- tailored resume keeps the look of the master ---------- */
const made=madeDocs['Resume_Zed_Senior_Data_Analyst'];assert(made,'a copy of the resume was made');
const kids=made.getBody().kids;
assert.equal(kids.length,9,'same blocks as the master, empty first paragraph removed');
assert.equal(kids[7].getType(),'L','bullet stays a bullet');assert.equal(kids[5].getType(),'T','table stays a table');
assert.equal(kids[0].getText(),'Asha Test');assert(kids[0]._a.every(a=>a.BOLD),'name stays bold');
assert.equal(kids[1].getText(),masterBody.kids[1].getText(),'contact line is never changed');
assert.equal(kids[3].getText(),'Data analyst with 3 years of experience in SQL and Excel, building dashboards.');
assert(kids[3]._a.every(a=>!a.BOLD),'summary text is not bold');
assert(kids[3]._a.every(a=>a.FONT_SIZE===11),'summary keeps the master font size');
assert(kids[7]._a.every(a=>a.FONT_SIZE===11),'bullet keeps the master font size');
const skills=kids[5].kids[0].kids[0].kids[0];
assert.equal(skills.getText(),'Skills: SQL, Excel, Power BI, Dashboards','edit inside a table works');
assert(skills._a.slice(0,7).every(a=>a.BOLD),'"Skills:" label stays bold');
assert(skills._a.slice(7).every(a=>!a.BOLD),'the rest of the line is not bold');
assert.equal(kids[7].getText(),'Built dashboards at Acme that cut reporting time by 50% for managers.','bullet symbol and markdown removed');
assert(!kids.some(k=>String(k.getText&&k.getText()).includes('HACKED')),'AI cannot edit the locked contact line');
assert.equal(masterBody.kids[3].getText(),'Data analyst with 3 years of experience in SQL and Excel.','master resume is untouched');
assert(sheets.Jobs.notes['2,13'].includes('50'),'a new number is flagged');

/* ---------- To Apply sheet ---------- */
const A=()=>sheets['To Apply'].d.filter((r,i)=>i>0&&r[0]!=='');
assert.equal(A().length,6,'all six scored jobs are at or above 60');
const ar=c=>A().find(r=>r[1]===c);
assert.equal(ar('Zed')[4],'https://boards.greenhouse.io/z/1');assert(String(ar('Zed')[6]).startsWith('https://docs/'));
assert.equal(ar('Zed')[8],'New');assert(ar('Zed')[10],'key is filled');assert.equal(ar('Zed')[9],'(saved - paste again to replace)');
assert.equal(ar('RemCo')[9],'','no description yet for short ones');
J[by('RemCo').length?J.indexOf(by('RemCo')[0]):0][6]=30;          // score under the limit
J[J.indexOf(by('OkCo')[0])][10]='Skipped';
ctx.refreshShortlist();
assert.equal(A().length,4);assert(!ar('RemCo')&&!ar('OkCo'),'low score and skipped jobs are not shown');
// choosing Applied in To Apply updates Jobs
const row=sheets['To Apply'].d.findIndex(r=>r[1]==='Zed')+1;
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,row,9,1,1),value:'Applied'});
// (the pretend range reads the cell, so set it as the person would)
sheets['To Apply'].d[row-1][8]='Applied';
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,row,9,1,1),value:'Applied'});
assert.equal(J[1][10],'Applied');assert(J[1][11] instanceof Date,'date applied is filled');
ctx.refreshShortlist();
assert.equal(A()[A().length-1][1],'Zed','applied jobs move to the bottom');
// pasting a description in To Apply is saved in Jobs, then tailoring works from To Apply
const hi=sheets['To Apply'].d.findIndex(r=>r[1]==='HimCo')+1;activeRow=hi;
ctx.tailorSelected();assert(alerts.pop().includes('paste'),'asks for the description first');
sheets['To Apply'].d[hi-1][9]='Reporting dashboards and SQL for the team. '.repeat(10);
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,hi,10,1,1),value:'x'});
assert(String(by('HimCo')[0][15]).startsWith('Reporting dashboards'));
ctx.tailorSelected();
assert(String(by('HimCo')[0][12]).startsWith('https://docs/Resume_HimCo'),'tailored from the To Apply sheet');
assert(String(A().find(r=>r[1]==='HimCo')[6]).startsWith('https://docs/Resume_HimCo'),'and shown in To Apply');
// jobs edited directly in the Jobs sheet still work as before
const jr=J.indexOf(by('JobiCo')[0])+1;J[jr-1][10]='';
ctx.onEdit({range:Range(sheets.Jobs,J,jr,11,1,1),value:'Applied'});assert(J[jr-1][11] instanceof Date);
assert(!sheets.Problems,JSON.stringify(sheets.Problems&&sheets.Problems.d));

/* ---------- employer replies ---------- */
by('Zeta Corp')[0][10]='Applied';mails.push({id:'m2',from:'HR <hr@zetacorp.com>',subject:'Zeta Corp interview',body:'Please join'});
ctx.runNow();
assert.equal(J.length,7,'no duplicates');assert.equal(by('Zeta Corp')[0][13],'interview');

/* ---------- boards failing, switched off, unknown ---------- */
for(const k in cache)delete cache[k];jobicyDown=true;sheets.Sources.d[1][1]='no';sheets.Sources.d.push(['Nonsense','yes','']);
const before=fetched.length;ctx.runNow();
const msgs=sheets.Problems.d.map(r=>r.join(' '));
assert(msgs.some(m=>m.includes('board Jobicy')&&m.includes('429')),'Jobicy failure logged: '+msgs);
assert(msgs.some(m=>m.includes('board Nonsense')),'unknown board logged');
assert(!fetched.slice(before).some(u=>u.includes('remotive.com')),'a board switched off is not called');

/* ---------- extra email senders typed on the Sources sheet ---------- */
sheets.Sources.d.push(['email: careers.tcsmail.com','yes','']);sheets.Sources.d.push(['email: skipped.example.com','no','']);sheets.Sources.d.push(['email: bad domain!','yes','']);
assert.deepEqual(ctx.extraSenders(),['careers.tcsmail.com'],'only valid, switched-on sender rows count');
assert(ctx.allSenders().includes('naukri.com')&&ctx.allSenders().includes('careers.tcsmail.com'),'built-in and typed senders are merged');
assert.equal(ctx.senderName('TCS <jobs@careers.tcsmail.com>'),'careers','typed sender is named');
for(const k in cache)delete cache[k];const pb=sheets.Problems.d.length;ctx.runNow();
assert(!sheets.Problems.d.slice(pb).some(r=>r.join(' ').includes('board email')),'email rows are not treated as unknown boards');
sheets.Sources.d.splice(-3,3);

/* ---------- tailoring is limited per role (2 each) ---------- */
{
  const hd=J[0],ix=n=>hd.indexOf(n);
  const long='x'.repeat(300);
  const mk=(co,role)=>{const r=hd.map(()=>'');r[ix('Company')]=co;r[ix('Role')]='Analyst '+co;r[ix('Score')]=90;r[ix('Best resume')]=role;r[ix('Status')]='New';r[ix('Description (paste here)')]=long;r[ix('Key')]='k-'+co;return r;};
  const rows=['A1','A2','A3','M1','M2','M3'].map(c=>mk('Role'+c,c[0]==='A'?'Data':'MIS'));
  rows.forEach(r=>J.push(r));
  sheets.Resumes.d[2]=['MIS','mis','https://docs.google.com/d/y'];
  for(const k in props)if(k.startsWith('tailored-'))delete props[k];
  ctx.tailorTopJobs();
  const got=n=>rows.filter(r=>r[ix('Best resume')]===n&&r[ix('Tailored resume')]).length;
  assert.equal(got('Data'),2,'only 2 resumes for Data');assert.equal(got('MIS'),2,'only 2 resumes for MIS');
  ctx.tailorTopJobs();
  assert.equal(got('Data'),2,'a second run the same day adds none');
  rows.forEach(r=>J.splice(J.indexOf(r),1));
}

/* ---------- if the copy does not match, nothing is edited and it is reported ---------- */
breakCopy=true;const p0=sheets.Problems.d.length;
J[J.indexOf(by('Zed')[0])][12]='';
activeRow=1+sheets['To Apply'].d.findIndex(r=>r[1]==='Zed');ctx.tailorSelected();
assert(sheets.Problems.d.slice(p0).some(r=>r.join(' ').includes('did not match')),'mismatch reported');
breakCopy=false;

/* ---------- privacy ---------- */
const all=sent.join(' ');for(const x of['asha@x.com','98765','linkedin.com/in'])assert(!all.includes(x),'leaked '+x);
assert(all.includes('2019 - 2022'));
const c=ctx.hideContacts(resume);assert.equal(ctx.showContacts(c.text,c.hidden),resume);
/* ---------- older Sheets without the new tabs keep working ---------- */
delete sheets.Sources;delete sheets['To Apply'];for(const k in cache)delete cache[k];const n=sheets.Problems.d.length;ctx.runNow();
assert.equal(sheets.Problems.d.length,n,'no new problem when Sources and To Apply do not exist yet');
console.log('sheet assistant: all checks passed');
