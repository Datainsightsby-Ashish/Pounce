const fs=require('fs'),vm=require('vm');
const sheets={};let activeRow=2;const alerts=[];
function Range(sh,d,r,c,nr,nc){return{
  setValues(v){v.forEach((row,i)=>row.forEach((x,j)=>{while(d.length<r+i)d.push([]);d[r-1+i][c-1+j]=x}));return this},
  setValue(x){return this.setValues([[x]])},
  getValues(){return Array.from({length:nr},(_,i)=>Array.from({length:nc},(_,j)=>(d[r-1+i]||[])[c-1+j]??''))},
  getValue(){return this.getValues()[0][0]},
  clearContent(){for(let i=0;i<nr;i++)for(let j=0;j<nc;j++)if(d[r-1+i])d[r-1+i][c-1+j]='';return this},
  getSheet(){return sh},getRow(){return r},getColumn(){return c},
  setFontWeight(){return this},setDataValidation(){return this},setNote(t){sh.notes[r+','+c]=t;return this},
  setBackground(){return this},setFontColor(){return this},merge(){return this},clearDataValidations(){return this},setRichTextValues(v){v.forEach((row,i)=>row.forEach((z,j)=>{sh.links[(r+i)+','+(c+j)]=z}));return this},setBorder(){return this},setVerticalAlignment(){return this},setWrap(){return this},setFontSize(){return this},setBold(){return this},setFontFamily(){return this},setFontStyle(){return this},setRichTextValue(){return this},clearFormat(){return this},setNumberFormat(){return this},setHorizontalAlignment(){return this}}}
function Sheet(n){const d=[];const sh={n,d,notes:{},links:{},hidden:[],getMaxRows(){return 2000},getMaxColumns(){return 20},showColumns(){},
 getName(){return n},getIndex(){return Object.keys(sheets).indexOf(n)+1},setTabColor(c){sh.tab=c},getLastColumn(){return Math.max(1,...d.map(r=>r.length))},setConditionalFormatRules(r){sh.rules=r},
 getRange(r,c,nr=1,nc=1){return Range(sh,d,r,c,nr,nc)},
 getActiveCell(){return{getRow:()=>activeRow}},
 getDataRange(){const w=Math.max(1,...d.map(r=>r.length));return{getValues:()=>d.map(r=>Array.from({length:w},(_,j)=>r[j]??''))}},
 appendRow(row){d.push([...row])},getLastRow(){return d.length},setFrozenRows(){},hideSheet(){},hideColumns(c){sh.hidden.push(c)},
 clear(){d.length=0},charts:[],getCharts(){return sh.charts.slice()},removeChart(c){sh.charts.splice(sh.charts.indexOf(c),1)},setHiddenGridlines(){},setColumnWidth(){},setRowHeight(){},
 newChart(){const o={opts:{},ranges:[]};for(const m of['setChartType','setNumHeaders','setPosition'])o[m]=(...a)=>{o[m+'Args']=a;return o};o.setOption=(k,v)=>{o.opts[k]=v;return o};o.addRange=r=>{o.ranges.push(r);return o};o.build=()=>o;return o},insertChart(c){sh.charts.push(c)}};return sh}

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
let jobicyDown=false;const menus=[];
const ctx={Charts:{ChartType:{COLUMN:'COLUMN',BAR:'BAR',PIE:'PIE'}},console,JSON,Date,Math,Number,String,Array,Object,RegExp,encodeURIComponent,
 SpreadsheetApp:{getActive:()=>({getSheetByName:n=>sheets[n]||null,insertSheet:n=>sheets[n]=Sheet(n),deleteSheet:s=>{delete sheets[s.n]},toast(){},setActiveSheet(){}}),
  getActiveSheet:()=>sheets['To Apply'],getUi:()=>({alert:m=>alerts.push(m),createMenu:t=>{const m={title:t,items:[],addItem(l,f){m.items.push([l,f]);return m},addSeparator(){m.items.push('---');return m},addSubMenu(x){m.items.push(['>'+x.title,x.items]);return m},addToUi(){menus.push(m)}};return m}}),newConditionalFormatRule:()=>({whenFormulaSatisfied(f){this.f=f;return this},setBackground(c){this.bg=c;return this},setFontColor(c){this.fc=c;return this},setBold(){return this},setRanges(r){this.r=r;return this},build(){return this}}),
  BorderStyle:{SOLID:'SOLID'},newTextStyle:()=>({setFontFamily(){return this},setBold(){return this},setItalic(){return this},setForegroundColor(){return this},setFontSize(){return this},build(){return this}}),newRichTextValue:()=>({setText(t){this.text=t;return this},setTextStyle(){return this},setLinkUrl(u){this.url=u;return this},build(){return{text:this.text,url:this.url}}}),newDataValidation:()=>({requireValueInList(l){this.l=l;return this},setAllowInvalid(){return this},build(){return this}})},
 PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]||null,setProperty:(k,v)=>props[k]=v})},
 CacheService:{getScriptCache:()=>({get:k=>cache[k],put:(k,v)=>cache[k]=v})},
 LockService:{getScriptLock:()=>({tryLock:()=>true,releaseLock(){}})},
 Session:{getScriptTimeZone:()=>'Asia/Kolkata'},Utilities:{formatDate:()=>'now',sleep(){},base64DecodeWebSafe:d=>Buffer.from(d,'base64url'),newBlob:b=>({getDataAsString:()=>Buffer.from(b).toString()})},
 Gmail:{Users:{Messages:{list:(u,o)=>({messages:(o.q.includes('from:(')?mails.filter(m=>m.from.includes('naukri')):mails).map(m=>({id:m.id}))}),
  get:(u,id)=>{const m=mails.find(x=>x.id===id);return{internalDate:m.internalDate,payload:{headers:[{name:'From',value:m.from},{name:'Subject',value:m.subject}],parts:[{mimeType:'text/html',body:{data:m.id==='m1'?Array.from(Buffer.from(m.body)):Buffer.from(m.body).toString('base64url')}}]}}}}}},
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
  else if(url.includes('generativelanguage.googleapis.com'))body={candidates:[{content:{parts:[{text:'GEMINI-OK'}]}}],usageMetadata:{promptTokenCount:120,candidatesTokenCount:30}};
  else{sent.push(o.payload);const q=JSON.parse(o.payload),s=q.system,u=q.messages[0].content;
   const nOf=re=>Number((u.split('\n').find(l=>re.test(l))||'[-1]').match(/^\[(\d+)\]/)[1]);
   let t=s.startsWith('Below')?'[{"n":0,"role":"Data Analyst","company":"Zeta Corp","location":"'+(u.includes('| Pune')?'Pune':'')+'"}]':
     s.startsWith('Rate')?'{"score":82,"resume":"Data","why":"fits","missing":"Python"}':
     s.startsWith('Tailor')?JSON.stringify([
       {n:nOf(/Data analyst with/),text:'Data analyst with 3 years of experience in SQL and Excel, building dashboards.'},
       {n:nOf(/^\[\d+\] Skills:/),text:'Skills: SQL, Excel, Power BI, Dashboards'},
       {n:nOf(/cut reporting time/),text:'- Built dashboards at Acme that cut reporting time by 50% for managers.'},
       {n:1,text:'HACKED contact line'},{n:999,text:'nothing'}]):
     '{"type":"interview"}';
   body={content:[{type:'text',text:t}],usage:{input_tokens:1000,output_tokens:200}}}
  return{getResponseCode:()=>code,getContentText:()=>JSON.stringify(body)}}}};
vm.createContext(ctx);vm.runInContext(fs.readFileSync(require('path').join(__dirname,'..','src','Code.gs'),'utf8'),ctx);
const assert=require('assert');
ctx.setup();
assert(sheets.Sources,'Sources sheet is created');assert.equal(sheets.Sources.d.length,5);
assert(sheets['To Apply'],'To Apply sheet is created');assert.deepEqual(sheets['To Apply'].hidden,[13],'Key column is hidden');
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
assert.equal(ar('Zed')[6],'https://boards.greenhouse.io/z/1');assert(String(ar('Zed')[8]).startsWith('https://docs/'));
assert.equal(ar('Zed')[10],'New');assert(ar('Zed')[12],'key is filled');assert.equal(ar('Zed')[11],'(saved - paste again to replace)');
assert.equal(ar('RemCo')[11],'','no description yet for short ones');
J[by('RemCo').length?J.indexOf(by('RemCo')[0]):0][6]=30;          // score under the limit
J[J.indexOf(by('OkCo')[0])][10]='Skipped';
ctx.refreshShortlist();
assert.equal(A().length,4);assert(!ar('RemCo')&&!ar('OkCo'),'low score and skipped jobs are not shown');
// choosing Applied in To Apply updates Jobs
const row=sheets['To Apply'].d.findIndex(r=>r[1]==='Zed')+1;
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,row,11,1,1),value:'Applied'});
// (the pretend range reads the cell, so set it as the person would)
sheets['To Apply'].d[row-1][10]='Applied';
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,row,11,1,1),value:'Applied'});
assert.equal(J[1][10],'Applied');assert(J[1][11] instanceof Date,'date applied is filled');
ctx.refreshShortlist();
assert.equal(A()[A().length-1][1],'Zed','applied jobs move to the bottom');
// pasting a description in To Apply is saved in Jobs, then tailoring works from To Apply
const hi=sheets['To Apply'].d.findIndex(r=>r[1]==='HimCo')+1;activeRow=hi;
ctx.tailorSelected();assert(alerts.pop().includes('paste'),'asks for the description first');
sheets['To Apply'].d[hi-1][11]='Reporting dashboards and SQL for the team. '.repeat(10);
ctx.onEdit({range:Range(sheets['To Apply'],sheets['To Apply'].d,hi,12,1,1),value:'x'});
assert(String(by('HimCo')[0][15]).startsWith('Reporting dashboards'));
ctx.tailorSelected();
assert(String(by('HimCo')[0][12]).startsWith('https://docs/Resume_HimCo'),'tailored from the To Apply sheet');
assert(String(A().find(r=>r[1]==='HimCo')[8]).startsWith('https://docs/Resume_HimCo'),'and shown in To Apply');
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

/* ---------- cost log and Efficiency dashboard ---------- */
const U=sheets.Usage.d;
assert.deepEqual(U[0],['Date','Kind','Provider','Input tokens','Output tokens'],'Usage sheet has its headers');
assert(U.length>3,'every AI answer is logged: '+U.length);
assert(U.slice(1).every(r=>r[3]===1000&&r[4]===200&&r[2]==='claude'),'tokens come from the AI answer');
assert(U.slice(1).some(r=>r[1]==='resume')&&U.slice(1).some(r=>r[1]==='score'),'both kinds are logged');
ctx.buildEfficiency();
const E=sheets.Efficiency;
assert(E,'Efficiency sheet is created');assert.equal(E.d[0][0],'Pounce Efficiency');
assert.equal(E.charts.length,2,'two charts');assert.deepEqual(E.charts.map(c=>c.setChartTypeArgs[0]),['BAR','COLUMN']);
const cells=E.d.flat().filter(x=>typeof x==='string');
assert(!cells.some(x=>/undefined|NaN|\[object/.test(x)),'no broken text in the sheet');
assert(cells.filter(x=>x.startsWith('=')).length>40,'formulas are in place');
{ // the daily table starts on the first day a job was found, not 14 days back
  const todayD=new Date(),mid=new Date(todayD.getFullYear(),todayD.getMonth(),todayD.getDate());
  sheets.Jobs.d.push([new Date(mid.getTime()-5*864e5),'DaysCo','Day Role','','x','https://d',70,'Data','','','New','','','','','','daysco|dayrole','']);
  assert.equal(ctx.chartDays(),6,'six days since the first job');
  ctx.ensureEfficiency();
  const E2=sheets.Efficiency;
  assert.equal(E2.d[35][16],6,'the chart length is remembered');
  assert(String(E2.d[4][11]).startsWith('=TODAY()-5')&&String(E2.d[9][11]).startsWith('=TODAY()-0'),'starts 5 days back, ends today');
  assert.equal(E2.d[10][11],'','no empty days after today');
  // a rebuild gives a clean sheet: one set of filters, nothing duplicated, the typed values kept
  E2.d[1][1]='Last 7 days';ctx.buildEfficiency(true);
  const E3=sheets.Efficiency;
  assert(E3!==E2,'the old sheet was replaced by a new one');
  assert.equal(E3.d[1][1],'Last 7 days','the chosen period is kept');
  assert.equal(E3.d.slice(0,4).flat().filter(x=>x==='Show results for').length,1,'the filters appear once');
  assert.equal(String(E3.d[3][0]),'1. Your results','the first block starts on row 4');
  // an old design is rebuilt once, a damaged price block cannot survive, and the next call changes nothing
  props.EFFICIENCY_VERSION='1';const before=sheets.Efficiency;
  before.d[4][16]=999;before.d[8][16]=3500;
  ctx.ensureEfficiency();
  assert(sheets.Efficiency!==before,'an old design version is rebuilt');
  assert.equal(sheets.Efficiency.d[4][16],0.1,'damaged hidden prices are reset');assert.equal(sheets.Efficiency.d[12][16],20,'minutes saved per resume is back to 20');
  // an inserted row on the old sheet cannot make Pounce read the wrong cells, and the budgets are kept
  const sh7=sheets.Efficiency;
  sh7.d.splice(1,0,Array(20).fill(''));                        // someone inserts a row under the title
  const at=sh7.d.findIndex(r=>String(r[0]).startsWith('If I spend this a month'));
  sh7.d[at+1][0]=750;sh7.d[2][1]='Last 7 days';
  ctx.buildEfficiency(true);
  const sh8=sheets.Efficiency;
  assert.equal(sh8.d[18][0],750,'budget amounts are found by their label and kept');
  assert.equal(sh8.d[1][1],'Last 7 days','the period is found by its label and kept');
  assert.equal(sh8.d[19][0],500,'the other budgets are not shifted');
  assert.equal(sh8.d[21][0],2000,'including the last one');
  const again=sheets.Efficiency;ctx.ensureEfficiency();assert.equal(sheets.Efficiency,again,'and it is not rebuilt again');
  const rebuilt=E2.charts;ctx.ensureEfficiency();assert.equal(sheets.Efficiency.d[35][16],6,'nothing is rebuilt when nothing changed');
  sheets.Jobs.d.pop();
}
const EL=sheets.Efficiency;EL.d[4][16]=0.25;EL.d[18][0]=750;EL.d[1][1]='Last 7 days';                 // user edits yellow cells
ctx.buildEfficiency();
assert.equal(sheets.Efficiency.d[4][16],0.1,'rebuilding always resets the hidden prices to the right values');assert.equal(sheets.Efficiency.d[18][0],750,'rebuilding keeps your budget amounts');assert.equal(sheets.Efficiency.d[1][1],'Last 7 days','rebuilding keeps the period you picked');
assert.equal(sheets.Efficiency.charts.length,2,'rebuilding does not stack charts');
console.log('efficiency dashboard: all checks passed');


/* ---------- company names from alert emails ---------- */
{ // old rows saved with the wrong company are corrected from the email
  mails.push({id:'m9',from:'Naukri <info@naukri.com>',subject:'Jobs',
    body:'<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000999?x=1">Executive CEO Office</a></td></tr><tr><td>Zeta Corp</td></tr></table>'});
  sheets.Jobs.d.push(['2026-01-01','Vutto','Executive CEO Office','','linkedin','https://www.linkedin.com/comm/jobs/view/4000000999?z=9',70,'Data','','','New','','','','','','vutto|executiveceooffice','']);
  ctx.checkCompanyNames();
  const rowW=sheets.Jobs.d.find(r=>String(r[5]).includes('4000000999'));
  assert.equal(rowW[1],'Zeta Corp','the wrong company is replaced by the one the email shows');
  assert.equal(rowW[16],'zetacorp|executiveceooffice','and the key follows');
}
{ // an existing location is never overwritten
  const lm2='<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000778?x=1">Zeta Analyst</a></td></tr><tr><td>Zeta Corp</td></tr><tr><td>Pune</td></tr></table>';
  mails.push({id:'m11',from:'Naukri <info@naukri.com>',subject:'Jobs',body:lm2});
  sheets.Jobs.d.push(['2026-01-01','Zeta Corp','Zeta Analyst Two','Mumbai','linkedin','https://www.linkedin.com/comm/jobs/view/4000000778?z=1',70,'Data','','','New','','','','','','zetacorp|zetaanalysttwo','']);
  ctx.checkCompanyNames();
  assert.equal(sheets.Jobs.d.find(r=>String(r[5]).includes('4000000778'))[3],'Mumbai','a location you already have is kept');
}
{ // a blank location is filled from the email, an existing one is kept
  const lm='<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000777?x=1">Zeta Analyst</a></td></tr><tr><td>Zeta Corp</td></tr><tr><td>Pune</td></tr></table>';
  mails.push({id:'m10',from:'Naukri <info@naukri.com>',subject:'Jobs',body:lm});
  sheets.Jobs.d.push(['2026-01-01','Zeta Corp','Zeta Analyst','','linkedin','https://www.linkedin.com/comm/jobs/view/4000000777?z=1',70,'Data','','','New','','','','','','zetacorp|zetaanalyst','']);
  ctx.checkCompanyNames();
  const rl=sheets.Jobs.d.find(r=>String(r[5]).includes('4000000777'));
  assert.equal(rl[1],'Zeta Corp','a correct company is left alone');
  assert.equal(rl[3],'Pune','the blank location is filled from the email');
}
{ // the AI names a company that is not written next to the link: it must be dropped, not trusted
  const wrong=ctx.alertJobs({subject:'x',html:'<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000555?x=1">Operations Associate</a></td></tr><tr><td>Inboxkit</td></tr></table>'});
  assert.equal(wrong[0].company,'','a company that is not printed beside the link is not used');
}
mails.push({id:'m3',from:'Naukri <info@naukri.com>',subject:'New jobs',
  body:'<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000001?x=1&amp;y=2">Business Analyst</a></td></tr><tr><td>Zeta Corp</td></tr><tr><td>Pune</td></tr></table>'});
sheets.Jobs.d.push(['2026-01-01','','Business Analyst','','linkedin','https://www.linkedin.com/comm/jobs/view/4000000001?z=9',70,'Data','','','New','','','','','','|businessanalyst']);
const sentBefore=sent.length;
ctx.fixMissingCompanies();
const aiText=JSON.parse(sent[sent.length-1]).messages[0].content;
assert(sent.length>sentBefore,'the AI was asked');
assert(/\[0\] Business Analyst \| Zeta Corp \| Pune/.test(aiText),'the AI sees the company written next to the link: '+aiText);
const fixed=sheets.Jobs.d[sheets.Jobs.d.length-1];
assert.equal(fixed[1],'Zeta Corp','blank company is filled in');
assert.equal(fixed[16],'zetacorp|businessanalyst','the job key now includes the company');
// two different jobs with no company are no longer treated as the same job
const keys2={};
const addA=ctx.addJob({company:'',role:'Data Analyst',link:'https://www.linkedin.com/comm/jobs/view/111111111?x=1',source:'t'},keys2);
const addB=ctx.addJob({company:'',role:'Data Analyst',link:'https://www.linkedin.com/comm/jobs/view/222222222?x=1',source:'t'},keys2);
const addC=ctx.addJob({company:'',role:'Data Analyst',link:'https://www.linkedin.com/comm/jobs/view/111111111?x=9',source:'t'},keys2);
assert(addA&&addB&&!addC,'same role without a company: different job ids are kept, the same id is not repeated');
console.log('company names: all checks passed');

/* ---------- clickable Apply links ---------- */
{
  const url='https://www.linkedin.com/comm/jobs/view/4123456789?trackingId=abc%3D%3D&refId=zz&lipi=urn%3Ali%3Apage';
  sheets.Jobs.d.push(['2026-02-01','LinkCo','Link Test','','linkedin',url,88,'Data','','','New','','','','','','linkco|linktest']);
  sheets['To Apply']=Object.assign(Sheet('To Apply'),{});
  ctx.setup();                       // makes the To Apply sheet again
  ctx.refreshShortlist();
  const ta=sheets['To Apply'];
  const li=Object.entries(ta.links).filter(([k,v])=>v.url===url);
  assert.equal(li.length,1,'the long LinkedIn link is stored as a real clickable link');
  assert.equal(li[0][1].text,'Open job (linkedin.com)','the cell shows a short label');
  assert(li[0][0].endsWith(',7'),'it is in the Apply link column');
  assert(Object.values(ta.links).every(v=>!v.url||/^https?:/.test(v.url)),'only real web links are clickable');
  console.log('apply links: all checks passed');
}

/* ---------- job posted date ---------- */
{
  const day=(y,m,d)=>new Date(y,m-1,d).getTime();
  const same=(v,y,m,d)=>v instanceof Date&&v.getTime()===day(y,m,d);
  assert(same(ctx.toDate('2026-07-30T12:00:00+00:00'),2026,7,30),'ISO text');
  assert(same(ctx.toDate(1785312000),2026,7,29),'unix seconds (Himalayas)');
  assert(same(ctx.toDate(1785312000000),2026,7,29),'milliseconds (Lever, Gmail)');
  assert.equal(ctx.toDate(''),'');assert.equal(ctx.toDate('not a date'),'');assert.equal(ctx.toDate(0),'');
  assert.equal(ctx.toDate('2099-01-01'),'','a date far in the future is ignored');
  const keys3={};
  ctx.addJob({company:'DateCo',role:'Analyst',link:'https://x.com/1',source:'t',posted:'2026-12-10T08:00:00Z'},keys3);
  ctx.addJob({company:'NoDateCo',role:'Analyst',link:'https://x.com/2',source:'t'},keys3);
  const jr=sheets.Jobs.d, dc=jr.find(r=>r[1]==='DateCo'), nd=jr.find(r=>r[1]==='NoDateCo');
  assert(dc[17] instanceof Date,'posted date is saved in column R of Jobs');assert.equal(nd[17],'','no date means blank, never a guess');
  assert.equal(jr[0][17],'Date posted','Jobs has the new header');

  // an old To Apply sheet (without Posted) is laid out again, and newer postings come first on equal scores
  const old=sheets['To Apply'];old.d.length=0;old.d.push(['Score','Company','Role','Location','Apply link','Resume to use','Tailored resume','Why','Status','Job description (paste here)','Key']);
  dc[6]=88;nd[6]=88;dc[10]='New';nd[10]='New';nd[17]=new Date(2020,0,1);dc[17]=new Date(2026,11,10);
  ctx.refreshShortlist();
  assert.deepEqual(old.d[0].slice(0,13),['Score','Company','Role','Location','Posted','Freshness','Apply link','Resume to use','Tailored resume','Why','Status','Job description (paste here)','Key'],'old layout is upgraded');
  const rows=old.d.filter((r,i)=>i>0&&r[0]===88);
  assert.equal(rows[0][1],'DateCo','same score: the newer posting is listed first');
  assert(rows[0][4] instanceof Date&&rows[0][6]==='https://x.com/1','Posted and Apply link are in their own columns');
  assert(old.notes['1,5'].includes('alert email'),'the Posted header explains where the date comes from');

  // alert emails: the date of the email is used, and old rows get it when their company is repaired
  mails.push({id:'m4',from:'Naukri <info@naukri.com>',subject:'More jobs',internalDate:String(day(2026,12,9)),
    body:'<table><tr><td><a href="https://www.linkedin.com/comm/jobs/view/4000000077?x=1">Process Analyst</a></td></tr><tr><td>Zeta Corp</td></tr></table>'});
  jr.push(['2026-01-01','','Process Analyst','','linkedin','https://www.linkedin.com/comm/jobs/view/4000000077?z=9',70,'Data','','','New','','','','','','|processanalyst','']);
  ctx.fixMissingCompanies();
  const pa=jr[jr.length-1];
  assert(pa[17] instanceof Date&&pa[17].getTime()===day(2026,12,9),'the alert date fills Date posted on repaired rows');
  // an old row that already has its company but no date gets the date of the earliest alert email containing it
  jr.push(['2026-01-01','Yodel','Ops Analyst','','linkedin','https://www.linkedin.com/comm/jobs/view/4000000088?q=1',70,'Data','','','New','','','','','','yodel|opsanalyst','']);
  mails.push({id:'m5',from:'Naukri <info@naukri.com>',subject:'Jobs',internalDate:String(day(2026,12,12)),
    body:'<a href="https://www.linkedin.com/comm/jobs/view/4000000088?y=2">Ops Analyst</a>'});
  ctx.fixMissingCompanies();
  const yo=jr.find(r=>r[1]==='Yodel');
  assert(yo[17] instanceof Date&&yo[17].getTime()===day(2026,12,12),'old rows with a company also get a date from the alert email');
  // a job saved earlier without a date gets the real date from a feed, but never an approximate one from an email
  jr.push(['2026-01-01','FeedCo','Feed Role','','Himalayas','https://x.com/f',70,'Data','','','New','','','','','','feedco|feedrole','']);
  const k4=ctx.existingKeys();
  ctx.addJob({company:'FeedCo',role:'Feed Role',link:'https://x.com/f',source:'e',posted:'2026-12-01',approx:true},k4);
  assert.equal(jr[jr.length-1][17],'','an alert-email date is not used to fill old rows');
  ctx.addJob({company:'FeedCo',role:'Feed Role',link:'https://x.com/f',source:'Himalayas',posted:1785312000},k4);
  assert(jr[jr.length-1][17] instanceof Date,'a feed date fills an old row');
  const lenBefore=jr.length;ctx.addJob({company:'FeedCo',role:'Feed Role',link:'https://x.com/f',source:'Himalayas',posted:1785312000},k4);
  assert.equal(jr.length,lenBefore,'and it is still not added twice');
  // Fresh jobs are listed first, even with a lower score
  const today=new Date(),dd=n=>new Date(today.getFullYear(),today.getMonth(),today.getDate()-n);
  jr.push(['2026-01-01','FreshLow','Fresh Role','','x','https://x.com/fl',61,'Data','','','New','','','','','','freshlow|freshrole',dd(1)]);
  jr.push(['2026-01-01','OldHigh','Old Role','','x','https://x.com/oh',99,'Data','','','New','','','','','','oldhigh|oldrole',dd(20)]);
  ctx.refreshShortlist();
  const names=old.d.slice(1).filter(r=>r[1]).map(r=>r[1]);
  assert(names.indexOf('FreshLow')<names.indexOf('OldHigh'),'a fresh job is listed above an older, higher-scored one');
  assert.equal(names[0].length>0&&old.d[1][5].indexOf('=IF')===0,true,'the first row has the Freshness formula');
  // health check: counts what is missing on the real sheet
  ctx.healthCheck();
  const hs=sheets.Health.d;
  assert.equal(hs[0][0],'Check');assert(hs.some(r=>r[0]==='Missing location'),'the report lists missing locations');
  assert(hs.some(r=>r[0]==='Jobs on your To Apply list'&&r[1]>0),'it counts the jobs');
  console.log('posted date: all checks passed');
}
{ // ---- final clean-up: simple menu, colours, dashboard builds itself
  ctx.onOpen();
  const m=menus[menus.length-1],names=m.items.filter(i=>i!=='---').map(i=>i[0]);
  assert.deepEqual(names,['Run now','Tailor resume for selected job','Refresh the To Apply sheet','Repair and health check','>Setup (first time only)'],'the menu is short');
  const sub=m.items.find(i=>String(i[0]).startsWith('>'))[1].map(i=>i[0]);
  assert.deepEqual(sub,['1. Set up sheets','2. Save AI key','3. Turn on automatic runs','Turn off automatic runs']);
  assert(!names.join().includes('Build Efficiency'),'no dashboard button');
  delete sheets.Efficiency;
  ctx.refreshShortlist();
  assert(sheets.Efficiency,'the dashboard is built by itself when it is missing');
  assert.equal(sheets['To Apply'].tab,'#F0A22E','To Apply has the marigold tab');
  assert(sheets['To Apply'].rules.length===3,'colour rules for Applied, Fresh and This week are set');
  assert(sheets['To Apply'].rules.some(r=>r.f.includes('"Applied"')&&r.f.includes('$K2')),'applied rows are dimmed by the Status column K');
  const prob=(sheets.Problems&&sheets.Problems.d||[]).filter(r=>String(r[1]).match(/colours|dashboard/));
  assert.equal(prob.length,0,'no colour or dashboard problems were logged: '+JSON.stringify(prob));
  // the one-button upkeep runs end to end
  ctx.repairAndCheck();
  assert(sheets.Health&&sheets.Health.d.length>3,'repair and health check writes the report');
  const hr=sheets.Health.d.find(r=>r[0]==='Company matches its alert email');
  assert.equal(hr[1],'Checked','the report says the emails were checked');
  assert(!JSON.stringify(sheets.Health.d).includes('Fix missing company'),'the report uses the new menu names');
  // the free route: Gemini works end to end (answer parsed, call counted, cost logged as zero-cost provider)
  const pv=sheets.Settings.d.find(r=>r[0]==='AI provider (claude or gemini)');pv[1]='gemini';
  const usageBefore=sheets.Usage.d.length;
  const ans=ctx.askText('Rate this job','some job text','score');
  assert.equal(ans,'GEMINI-OK','a Gemini answer is read correctly');
  assert(fetched.some(u=>u.includes('generativelanguage.googleapis.com/v1beta/models/gemini')),'the Gemini web address is used');
  const gu=sheets.Usage.d[sheets.Usage.d.length-1];
  assert(sheets.Usage.d.length===usageBefore+1&&gu[2]==='gemini'&&gu[3]===120&&gu[4]===30,'the Gemini call is logged with its tokens');
  pv[1]='claude';
  console.log('final clean-up: all checks passed');
}
