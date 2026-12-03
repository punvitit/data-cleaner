/* ================================================================
   SCREEN
   ================================================================ */
const $=s=>document.querySelector(s),$$=s=>[...document.querySelectorAll(s)];
const esc=v=>String(v).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const IC={chev:'M6 9l6 6 6-6',undo:'M8 5L4 9l4 4M4 9h10.5a5 5 0 0 1 0 10H10',redo:'M16 5l4 4-4 4M20 9H9.5a5 5 0 0 0 0 10H14',search:'M11 4a7 7 0 1 0 0 14 7 7 0 0 0 0-14M16 16l5 5',x:'M6 6l12 12M18 6L6 18',back:'M15 5l-7 7 7 7',left:'M19 12H5M11 6l-6 6 6 6',right:'M5 12h14M13 6l6 6-6 6',up:'M12 19V5M6 11l6-6 6 6',down:'M12 5v14M6 13l6 6 6-6',asc:'M4 7h6M4 12h9M4 17h12M19 5v14M16 8l3-3 3 3',desc:'M4 7h12M4 12h9M4 17h6M19 5v14M16 16l3 3 3-3',trash:'M5 7h14M10 7V4h4v3M7 7l1 13h8l1-13',pen:'M4 20l1-4L16 5l3 3L8 19z',sun:'M12 8a4 4 0 1 0 0 8 4 4 0 0 0 0-8M12 2v2M12 20v2M2 12h2M20 12h2M5 5l1.5 1.5M17.5 17.5L19 19M5 19l1.5-1.5M17.5 6.5L19 5',check:'M5 12l5 5 9-10',lock:'M6 11h12v9H6zM8 11V8a4 4 0 0 1 8 0v3',list:'M9 6h11M9 12h11M9 18h11M4 6h1M4 12h1M4 18h1',table:'M4 5h16v14H4zM4 10h16M10 5v14',plus:'M12 5v14M5 12h14',link:'M9 15l6-6M10 6l2-2a4 4 0 0 1 6 6l-2 2M14 18l-2 2a4 4 0 0 1-6-6l2-2',cols:'M4 5h16v14H4zM9.5 5v14M14.5 5v14',dl:'M12 4v11M7 11l5 5 5-5M5 20h14',warn:'M12 4l9 16H3zM12 10v4M12 17v.5',more:'M5 12h.01M12 12h.01M19 12h.01',open:'M4 19V6h6l2 2h8v11z',play:'M8 5l10 7-10 7z',filter:'M4 6h16M7 12h10M10 18h4',shield:'M12 3l8 3v6c0 5-4 8-8 9-4-1-8-4-8-9V6z',swap:'M4 10V7a2 2 0 0 1 2-2h11M14 2l3 3-3 3M20 14v3a2 2 0 0 1-2 2H7M10 22l-3-3 3-3'};
const ic=n=>`<svg class="i" viewBox="0 0 24 24" aria-hidden="true"><path d="${IC[n]}"/></svg>`;
const MARK='<svg class="mk" aria-hidden="true" viewBox="0 0 64 64"><rect x="2" y="2" width="60" height="60" rx="14" fill="#17624a"/><rect x="11" y="10" width="38" height="42" rx="4" fill="#fff"/><path d="M11 14a4 4 0 0 1 4-4h30a4 4 0 0 1 4 4v7H11z" fill="#9fd3bb"/><path d="M11 31h38v10H11z" fill="#d5ebdf"/><path d="M18 26h22" stroke="#cf3a30" stroke-width="4" stroke-linecap="round"/><path d="M18 36h10" stroke="#2a56d8" stroke-width="4" stroke-linecap="round"/><circle cx="46" cy="46" r="15" fill="#fff"/><circle cx="46" cy="46" r="12" fill="#1f4bc9"/><path d="M40.5 46.5l4 4 7.5-8.5" fill="none" stroke="#fff" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/></svg>';

const S={name:'',book:null,sheet:0,head:0,from:1,sample:false,hist:[],at:0,doc:null,orig:new Map(),tab:'clean',col:null,tool:null,o:{},pv:null,view:null,q:'',pick:new Set(),cur:null,edit:null,issues:null,ticks:{},open:null,mask:{},pw:'',pw2:'',pwShow:false,widths:{},changed:false,saved:0,list:[],notes:[],why:new Map(),seen:new Set(),allVals:false,bm:'after',pm:'both',lastPick:null};
let TH=LSget('ss-theme')||'',dl=null;
try{DF=LSget('ss-date')==='iso'?'iso':'dmy'}catch(e){}

const col=id=>S.doc.cols.find(c=>c.id===id);
const toastEl=()=>$('#toast>div');
function toast(m,undoable){const e=toastEl();e.innerHTML=`<span>${esc(m)}</span>`+(undoable?`<button data-a="undo">${t('undo')}</button>`:'');e.classList.add('on');clearTimeout(e._h);e._h=setTimeout(()=>e.classList.remove('on'),undoable?6000:3200)}
/* spaces and hidden characters made visible */
const vis=s=>esc(s).replace(/^ +| +$| {2,}/g,m=>'<i class="sp">'+'·'.repeat(m.length)+'</i>').replace(/[   -   　]/g,'<i class="sp">·</i>').replace(/[​-‏⁠﻿­]/g,'<i class="sp">¦</i>').replace(/\n/g,'<i class="sp">⏎</i>');
function showIn(v,c){if(typeof v==='number'&&c?.z){try{return globalThis.XLSX.SSF.format(c.z,v)}catch(e){}}return show(v)}
const cut=(s,n=60)=>s.length>n?s.slice(0,n)+'…':s;

/* ---------- history ---------- */
const RECOPS=new Set(['tidy','thai','thdig','br','err','ph','erows','ecols','sum','dupe','hid','unmerge','be','num','text','date','dur','phone','pad','title','case','repl','fill','extract','split','join','copycol','map','variants','dedupe','filter','rename','drop','order','sort','mask','section','notes','rephead','group','mail','html','years','score','tspan','swapdm','unpivot','pivot']);
const nameOf=(d,id)=>d.cols.find(c=>c.id===id)?.name;
function ser(d,o){if(!RECOPS.has(o.op))return null;const r={...o};if(Array.isArray(o.cols))r.cols=o.cols.map(i=>nameOf(d,i));else if(o.cols!=null&&o.cols!=='*')r.cols=[nameOf(d,o.cols)];if(o.by!=null)r.by=nameOf(d,o.by);if(o.plan)r.plan=o.plan.map(([i,m])=>[nameOf(d,+i),m]);if(o.op==='pivot'&&o.val!=null)r.val=nameOf(d,o.val);return r}
function deser(d,o){const id=n=>d.cols.find(c=>c.name===n)?.id,r={...o};if(!RECOPS.has(o.op))return null;if(Array.isArray(o.cols)){r.cols=o.cols.map(id).filter(x=>x!=null);if(o.op==='unpivot'?r.cols.length<o.cols.length:!r.cols.length||(o.op!=='order'&&o.op!=='drop'&&r.cols.length<o.cols.length&&o.op==='join'))return null;if(o.op==='order')r.keepRest=true}if(o.op==='pivot'){r.val=id(o.val);if(r.val==null)return null}if(o.by!=null){r.by=id(o.by);if(r.by==null)return null}if(o.plan){r.plan=o.plan.map(([n,m])=>[id(n),m]).filter(x=>x[0]!=null);if(!r.plan.length)return null}return r}
/* the column names a saved step needs; taking away or ordering a column that is not there loses nothing */
const needs=o=>/^(order|drop)$/.test(o.op)?[]:[...(Array.isArray(o.cols)?o.cols:[]),...(o.by!=null?[o.by]:[]),...(o.op==='pivot'&&o.val!=null?[o.val]:[]),...(o.plan||[]).map(x=>x[0])];
const stepWord=o=>{const k=['t_','i_','l_'].map(x=>x+({map:'spell'}[o.op]||o.op)).find(k=>T.en[k]);return k&&typeof T.en[k]==='string'?t(k):t('tab_clean')};
const missOf=(d,o)=>needs(o).filter(n=>!d.cols.some(c=>c.name===n));
/* what the recipe asks of the file it opens: names made by its own steps are not asked for */
function wanted(r){const from=r.need?new Set(r.need):null,out=new Map();for(const o of r.ops)for(const n of needs(o))if((!from||from.has(n))&&!S.doc.cols.some(c=>c.name===n)){const l=out.get(n)||out.set(n,[]).get(n),w=stepWord(o);if(!l.includes(w))l.push(w)}return out}
function statOf(a,b){const d=diff(a,b),s=[];if(d.cells)s.push(t('s_cells',d.cells));if(d.gone)s.push(t('s_gone',d.gone));if(d.added>0)s.push(t('s_added',d.added));if(d.colsGone.length)s.push(t('s_cgone',d.colsGone.length));if(d.colsAdd.length)s.push(t('s_cadd',d.colsAdd.length));
  if(!s.length)s.push(a.cols.some((c,i)=>b.cols[i]?.id!==c.id)||a.rows!==b.rows?t('s_order'):t('s_ren'));return s.join(L==='th'?' ':', ')}
/* label is [key, column name?, n?] so it follows the language */
const labelOf=l=>{const [k,c,n]=l;return t(k,n??c??'')+(c!=null&&n==null&&!/^(rec_ran)$/.test(k)?' '+c:'')};
function commit(ops,label,ctx){
  if(!ctx?.seal&&ops.some(o=>o.op==='mask'&&o.plan.some(p=>p[1]==='enc')))return false;
  const a=S.doc;let d=a;const rec=[];
  for(const o of ops){const r=ser(d,o),n=run(d,o,ctx);if(n!==d){rec.push(r);whyGone(d,n,o,S.why)}d=n}
  if(d===a){toast(t('nothing'));clearPv();renderAll();return false}
  S.hist=S.hist.slice(0,S.at+1);S.hist.push({doc:d,label,ops:rec,prot:ops.filter(o=>o.op==='mask').flatMap(o=>o.plan.map(x=>x[0])),how:ops.filter(o=>o.op==='mask').flatMap(o=>o.plan)});S.at++;
  const msg=statOf(a,d);after(d);toast(msg,true);return true;
}
function after(d){S.doc=d;S.pv=null;S.pm='both';if(S.bm==='before')S.bm='after';S.view=null;S.open=null;S.pick=new Set();S.cur=null;S.edit=null;if(S.col!=null&&!col(S.col)){S.col=null;S.tool=null}if(S.changed&&!changedCount())S.changed=false;analyse();renderAll()}
function goTo(i){if(i<0||i>=S.hist.length||i===S.at)return;const back=i<S.at,h=S.hist[back?i+1:i];S.at=i;after(S.hist[i].doc);toast(t(back?'undid':'redid',labelOf(h.label)))}
const undo=()=>goTo(S.at-1),redo=()=>goTo(S.at+1);

/* ---------- checking, in slices so the screen never freezes ---------- */
let job=0;
async function analyse(){
  const me=++job,doc=S.doc,out=[],pr=prot();S.issues=null;S.issuesPart=out;let t0=performance.now();
  for(const x of findIssues(doc)){if(x&&!(x.sev!=='auto'&&x.cols?.length&&x.cols.every(c=>pr.has(c)))){x.key||=x.id;out.push(x)}if(performance.now()-t0>14){await new Promise(r=>setTimeout(r));if(me!==job)return;t0=performance.now()}}
  if(me!==job)return;S.issues=out;renderPanel();renderTop();renderGrid(true);
}
const ticked=i=>S.ticks[i.key]??i.sev==='auto';

/* ---------- preview ---------- */
/* what separates sheet a from sheet b, ready to draw */
function marksOf(a,nx,d){
  const ci=new Set(nx.cols.map(c=>c.id)),cols=[];
  for(const c of a.cols)if(!ci.has(c.id))cols.push([a.cols.indexOf(c),c]);
  const shown=nx.cols.slice();for(const [i,c] of cols)shown.splice(Math.min(i,shown.length),0,c);
  const old=new Set(a.cols.map(c=>c.id)),touch=new Set();for(const r of d.aff){const n=d.next.get(r.id);if(n)for(const c of nx.cols)if(old.has(c.id)&&!touch.has(c.id)&&!same(r.v[c.id],n.v[c.id]))touch.add(c.id)}
  return {nx,d,cols:shown,gone:new Set(cols.map(x=>x[1].id)),add:new Set(d.colsAdd.map(c=>c.id)),touch};
}
const BASE=new WeakMap();
function baseMarks(){let m=BASE.get(S.doc);if(!m){const a=S.hist[0].doc,d=diff(a,S.doc),A=new Set(a.rows.map(r=>r.id));m={...marksOf(a,S.doc,d),list:d.aff,aff:new Set(d.aff.map(r=>r.id)),added:S.doc.rows.filter(r=>!A.has(r.id))};m.addIds=new Set(m.added.map(r=>r.id));BASE.set(S.doc,m)}return m}
/* Before, both or after. In a preview it compares with the change not yet made, else with the file as it was opened. */
const canCompare=()=>!!S.pv||S.hist[0]?.doc!==S.doc;
const mode=()=>S.pv?S.pm:canCompare()?S.bm:'after';
const canEdit=()=>!S.pv&&mode()==='after';
const RM=new WeakMap();const rowMap=d=>{let m=RM.get(d);if(!m)RM.set(d,m=new Map(d.rows.map(r=>[r.id,r])));return m};
let SC=null;
function scene(){
  const m=mode(),p=S.pv;
  if(p){const l=p.all?null:p.list;return {m,a:S.doc,b:p.nx,mk:p,doc:m==='after'?p.nx:S.doc,cols:m==='before'?S.doc.cols:m==='after'?p.nx.cols:p.cols,rows:m==='after'?(l?l.map(r=>p.d.next.get(r.id)).filter(Boolean):p.nx.rows):l||S.doc.rows}}
  const a=S.hist[0].doc,b=S.doc,mk=m==='after'?null:baseMarks();
  let rows=m==='after'?b.rows:m==='before'?a.rows:mk.added.length?[...a.rows,...mk.added]:a.rows;
  if(S.view){const k=new Set(S.view.rows.map(r=>r.id));rows=m==='after'?S.view.rows:rows.filter(r=>k.has(r.id))}
  else if(S.changed)rows=m==='after'?rows.filter(changedRow):rows.filter(r=>mk.aff.has(r.id)||mk.addIds.has(r.id));
  return {m,a,b,mk,doc:m==='before'?a:m==='both'?a:b,cols:m==='before'?a.cols:m==='after'?b.cols:mk.cols,rows};
}
function setMode(m){if(S.pv)S.pm=m;else S.bm=m;S.pick=new Set();S.cur=null;const g=$('#grid'),x=g.scrollLeft,y=g.scrollTop;renderGrid();g.scrollLeft=x;g.scrollTop=y;drawRows(true)}
function baSeg(){const m=mode(),on=S.doc&&canCompare();return `<div class="seg bas" role="group" aria-label="${t('ba')}">${['before','both','after'].map(k=>`<button data-ba="${k}" title="${t('ba_'+k+'T')}" aria-pressed="${!!on&&m===k}"${on?'':' disabled'}>${t('ba_'+k)}</button>`).join('')}</div>`}
function seeBtn(){const n=S.issues?S.issues.filter(i=>i.op&&ticked(i)).length:0,on=!!S.pv?.ticked;return `<button class="btn see" data-a="seeall" aria-pressed="${on}"${n||on?'':' disabled'}>${t('seeall')}</button>`}
const viewCtl=()=>seeBtn()+baSeg();
function setPv(ops,label,meta={}){
  const why=new Map();let nx=S.doc;for(const o of ops){const y=run(nx,o,{salt:'preview'});whyGone(nx,y,o,why);nx=y}
  const d=nx===S.doc?null:diff(S.doc,nx);
  if(!d){S.pv=null;return null}
  let list=(d.aff.length&&(d.cells||!d.colsAdd.length))||!(d.colsAdd.length||d.colsGone.length)?d.aff:S.doc.rows;const dop=ops.length===1&&/^(dupe|dedupe)$/.test(ops[0].op)&&ops[0];
  if(dop){const cs=dop.op==='dupe'?ids(S.doc,'*'):ids(S.doc,dop.cols),f=dop.op==='dupe'?exact:norm,g=new Map();for(const r of S.doc.rows){const k=rowKey(S.doc,r,cs,f);(g.get(k)||g.set(k,[]).get(k)).push(r)}list=[];for(const x of g.values())if(x.length>1&&x.some(r=>!d.next.has(r.id)))x.forEach((r,i)=>list.push(Object.assign(Object.create(r),{gs:i===0})))}
  S.pv={ops,label,list,why,...marksOf(S.doc,nx,d),...meta};return S.pv;
}
function pvStat(p=S.pv){const s=[];if(p.d.cells)s.push(t('p_cells',p.d.cells));if(p.d.gone)s.push(t('p_gone',p.d.gone));if(p.d.colsAdd.length)s.push(t('p_cadd',p.d.colsAdd.length));if(p.d.colsGone.length)s.push(t('p_cgone',p.d.colsGone.length));return s.join(L==='th'?' ':', ')}
function clearPv(){S.pv=null;S.pm='both';S.view=null;S.open=null}
function seeIssue(key){
  const i=(S.issues||[]).find(x=>x.key===key);if(!i)return;
  if(S.open===key){clearPv();renderAll();return}
  clearPv();S.open=key;S.q='';S.changed=false;S.bm='after';
  if(i.op)setPv([i.op],['i_'+i.id],{issue:key});
  else{let rows=S.doc.rows.filter(r=>i.cols.some(c=>i.test(r,c)));if(i.group!=null){const k=r=>norm(r.v[i.group]);rows=rows.slice().sort((a,b)=>k(a)<k(b)?-1:k(a)>k(b)?1:0)}S.view={label:t('i_'+i.id)+(i.col?` ${i.col}`:''),rows,test:i.test,issue:key,group:i.group}}
  renderAll();if(innerWidth<=860)mv('sheet');$('#grid').scrollTop=0;if(i.cols?.length)showCol(i.cols[0]);
}
function seeValue(id,k,label){S.bm='after';const on=S.view?.val===k&&S.view.colId===id;clearPv();if(!on)S.view={val:k,colId:id,label:`${col(id).name} = ${label}`,rows:S.doc.rows.filter(r=>exact(r.v[id]??'')===k),test:(r,c)=>c===id};renderAll();$('#grid').scrollTop=0}

/* ---------- tools ---------- */
const sel=(k,o)=>({k,type:'sel',o}),txt=(k,x={})=>({k,type:'txt',...x}),chk=k=>({k,type:'chk'});
const TOOLS={
 tidy:{g:'write',f:[],op:()=>({op:'tidy'})},
 case:{g:'write',f:[sel('mode',['title','upper','lower','sentence'])],op:o=>({op:'case',mode:o.mode})},
 repl:{g:'write',f:[txt('find'),txt('rep'),chk('mc'),chk('whole'),chk('rx')],op:o=>o.find&&{op:'repl',find:o.find,rep:o.rep||'',mc:!!o.mc,whole:!!o.whole,rx:!!o.rx},bad:o=>o.find&&!findRx(o)&&'badRx'},
 title:{g:'write',f:[{...sel('mode',['col','drop']),lab:{drop:'dropt'}}],op:o=>({op:'title',mode:o.mode,name:L==='th'?'คำนำหน้า':'Title'})},
 extract:{g:'write',f:[sel('mode',['digits','nodigits','before','after','inside','nobracket']),txt('sep',{lk:'sep2',if:o=>/before|after/.test(o.mode)})],op:o=>(!/before|after/.test(o.mode)||o.sep)&&{op:'extract',mode:o.mode,sep:o.sep}},
 pad:{g:'write',f:[{k:'len',type:'num',def:c=>{const p=profile(S.doc).get(c),w=[...p.vals.keys()].filter(s=>/^\d+$/.test(s)).map(s=>s.length);return Math.min(13,Math.max(2,...w))}}],op:o=>+o.len>0&&{op:'pad',len:+o.len}},
 phone:{g:'write',f:[sel('fmt',['dash','plain','e164'])],op:o=>({op:'phone',fmt:o.fmt})},
 num:{g:'type',f:[],op:()=>({op:'num'})},
 date:{g:'type',f:[sel('order',['auto','dmy','mdy']),sel('y2',['auto','be','ce']),sel('out',['date','text']),{...sel('time',['keept','drop'])}],op:o=>({op:'date',order:o.order,y2:o.y2,out:o.out,time:o.time==='drop'?'drop':'',compact:true,serial:HX.date.test(col(S.col)?.name||'')})},
 dur:{g:'type',f:[],op:()=>({op:'dur',unit:t('unitMin')})},
 text:{g:'type',f:[],op:()=>({op:'text'})},
 spell:{g:'vals',custom:true},
 fill:{g:'vals',f:[sel('mode',['value','down','up']),txt('val',{if:o=>o.mode==='value'})],op:o=>(o.mode!=='value'||o.val)&&{op:'fill',mode:o.mode,val:parseNum(o.val||'')!=null&&!lead0(o.val)&&profile(S.doc).get(S.col)?.type==='num'?parseNum(o.val):o.val}},
 filter:{g:'rows',f:[sel('cond',['eq','ne','has','nhas','starts','ends','blank','nblank','lt','gt']),txt('val',{if:o=>!/blank/.test(o.cond),list:true}),{...sel('act',['rm','keep']),lab:{keep:'keepr'}}],op:o=>(/blank/.test(o.cond)||o.val)&&{op:'filter',cond:o.cond,val:o.val||'',act:o.act}},
 dedupe:{g:'rows',bad:o=>{if(!/max|min/.test(o.keep))return;const p=profile(S.doc).get(+o.by);return p&&p.num+p.numT+p.date===0&&'byBad'},f:[sel('keep',['first','last','full','max','min']),{k:'by',type:'col',if:o=>/max|min/.test(o.keep)}],op:o=>({op:'dedupe',keep:o.keep,...(/max|min/.test(o.keep)?{by:+o.by}:{})})},
 split:{g:'col',f:[sel('sep',['space','comma','slash','dash','semi','line','custom']),txt('custom',{if:o=>o.sep==='custom'}),{k:'max',type:'num',def:()=>2},{...sel('keep',['yes','no']),lk:'keepcol'}],lab:{dash:'dash2'},op:o=>(o.sep!=='custom'||o.custom)&&{op:'split',sep:o.sep,custom:o.custom,max:+o.max||2,keep:o.keep}},
 join:{g:'col',f:[{k:'with',type:'col',skip:true},txt('joinsep',{def:' '}),txt('jname')],op:o=>({op:'join',sep:o.joinsep??' ',name:o.jname||undefined,_with:+o.with})},
 copycol:{g:'col',instant:true,op:()=>({op:'copycol'})},
 cols:{all:true,dialog:'cols'},reshape:{all:true,dialog:'reshape'},append:{all:true,dialog:'append'},lookup:{all:true,dialog:'lookup'}
};
const DATESEL={date:'date',text:'text'};
const optLab=(tl,f,x)=>t('o_'+(f.lab?.[x]||tl.lab?.[x]||x));
/* The column a highest or lowest value is read from: a score by its name, else any numbers. */
function guessBy(){const P=profile(S.doc),nm=c=>{const p=P.get(c.id);return p.filled&&(p.num+p.numT)/p.filled>=.5&&!/^(id|phone|thid|card|bank)$/.test(p.kind||'')},o=S.doc.cols.filter(c=>c.id!==S.col),rx=/score|grade|point|mark|คะแนน|เกรด|ผลสอบ/i;return o.find(c=>rx.test(c.name)&&nm(c))||o.find(nm)||o.find(c=>P.get(c.id).type==='date')||o[0]||S.doc.cols[0]}
function openTool(id,preset){
  const tl=TOOLS[id];clearPv();
  if(tl.dialog)return DIALOGS[tl.dialog]();
  if(tl.instant){commit([{...tl.op({}),cols:[S.col]}],['t_'+id,col(S.col)?.name]);return}
  S.tool=id;S.o={...(preset||{})};
  for(const f of tl.f||[])if(S.o[f.k]==null)S.o[f.k]=f.type==='sel'?f.o[0]:f.type==='col'?String((f.skip?S.doc.cols.find(c=>c.id!==S.col):guessBy()).id):f.def?(typeof f.def==='function'?f.def(S.col):f.def):'';
  if(id==='spell')spellInit();
  previewTool();renderAll();setTimeout(()=>{const e=$('#panel .form input:not([type=checkbox]),#panel .form select');if(e&&innerWidth>860)e.focus()},0);
}
function toolOps(){
  const tl=TOOLS[S.tool];if(!tl)return null;
  if(S.tool==='spell'){const m={};for(const g of S.sp||[])if(g.on)for(const [v] of g.list)if(v!==g.to&&g.to.trim())m[v]=g.to;return Object.keys(m).length?[{op:'map',cols:[S.col],map:m}]:null}
  if(tl.bad?.(S.o))return null;
  const op=tl.op(S.o);if(!op)return null;
  if(op._with!=null){const w=op._with;delete op._with;op.cols=[S.col,w]}else op.cols=S.col==null?'*':[S.col];
  return [op];
}
function previewTool(){const ops=toolOps();S.pv=null;if(ops)setPv(ops,['t_'+S.tool,S.col==null?t('allCols'):col(S.col).name],{tool:true})}
let deb;const later=f=>{clearTimeout(deb);deb=setTimeout(f,S.doc.rows.length>20000?260:110)};
function spellInit(){const a=spellings(S.doc,S.col).groups.map(g=>({...g,on:true,near:false})),b=nearSpellings(S.doc,S.col).map(g=>({...g,on:false,near:true}));S.sp=[...a,...b]}

/* ---------- protection ---------- */
function maskPlan(){return Object.entries(S.mask).filter(([i,m])=>m!=='keep'&&col(+i)).map(([i,m])=>[+i,m])}
function previewMask(){const p=maskPlan();S.pv=null;S.view=null;if(p.length)setPv([{op:'mask',plan:p}],['l_mask'],{mask:true})}
/* ---------- passwords ---------- */
const hasEncPlan=()=>maskPlan().some(([,m])=>m==='enc');
const randSalt=()=>[...crypto.getRandomValues(new Uint8Array(16))].join('-');
function pwBad(a,b){ // what is wrong with a new password, or ''
  if([...a].length<8)return 'pw_hint';
  const l=a.toLowerCase();if(new Set(l).size<3||'01234567890123456789'.includes(l)||'98765432109876543210'.includes(l)||'abcdefghijklmnopqrstuvwxyz'.includes(l)||'qwertyuiopasdfghjklzxcvbnm'.includes(l)||/^(password|passw0rd)\d{0,4}$/.test(l))return 'pw_weak';
  return a===b?'':'pw_diff';
}
const pwIn=(id,k,v)=>`<label class="f">${t(k)}<input type="${S.pwShow?'text':'password'}" class="pwi" id="${id}" value="${esc(v)}" autocomplete="off" autocapitalize="off" spellcheck="false" data-lpignore="true" data-1p-ignore></label>`;
const pwShow=()=>`<label class="ck"><input type="checkbox" id="pwshow"${S.pwShow?' checked':''}>${t('pw_show')}</label>`;
const pwMsg=(a,b)=>{const m=pwBad(a,b);return m==='pw_diff'&&!b?'pw_hint':m||'pw_hint'};
const cryptFail=e=>toast(t(['noCrypto','encLong','encCheck'].includes(e?.message)?e.message:'encCheck'));
async function working(k,f){$('#loadt').textContent=t(k);$('#load').hidden=false;await new Promise(r=>setTimeout(r,30));try{return await f()}catch(e){cryptFail(e);return null}finally{$('#load').hidden=true}}
async function applyMask(){
  const plan=maskPlan();if(!plan.length)return;const ctx={salt:randSalt()};
  if(hasEncPlan()){
    if(pwBad(S.pw,S.pw2)){if(innerWidth<=860)mv('panel');toast(t(pwBad(S.pw,S.pw2)==='pw_hint'?'pw_need':pwBad(S.pw,S.pw2)));return $('#pw')?.focus()}
    const doc=S.doc;ctx.seal=await working('encing',async()=>sealMap(doc,plan.filter(([,m])=>m==='enc').map(([i])=>i),await pwKey(S.pw)));if(!ctx.seal||S.doc!==doc)return;
  }
  const en=hasEncPlan()?plan.filter(x=>x[1]==='enc').reduce((n,[i])=>n+S.doc.rows.filter(r=>!blank(r.v[i])&&!isEnc(r.v[i])).length,0):0;
  if(commit([{op:'mask',plan}],['l_mask'],ctx)){if(en)toast(t('did_enc',en),true);S.mask={};S.pw=S.pw2='';renderPanel()}
}
/* opens every code this password opens, and with `next` closes it again under a new one */
async function swapCodes(pw,next){
  const doc=S.doc,T=tokensIn(doc),toks=[...T.keys()];
  const r=await working(next?'encing':'decing',async()=>{
    const k=await pwKey(pw),open=await inBatches(toks,x=>openOne(k,x)),swap=new Map(),cols=new Set();let left=0;const k2=next?await pwKey(next):null;
    const again=next?await inBatches(open,o=>o?sealOne(k2,o.v):null):null,chk=next?await inBatches(again,x=>x?openOne(k2,x):null):null;
    toks.forEach((x,i)=>{if(!open[i]){left+=T.get(x).n;return}if(next&&(!chk[i]||pack(chk[i].v)!==pack(open[i].v)))throw new Error('encCheck');swap.set(x,next?again[i]:open[i].v);T.get(x).cols.forEach(c=>cols.add(c))});
    return {swap,left,cols};
  });
  if(!r)return false;if(!r.swap.size)return 'pw_wrong';if(S.doc!==doc)return false;
  dx();if(commit([{op:'swap'}],[next?'l_rekey':'l_dec'],{swap:r.swap})){if(!next){S.hist[S.at].unprot=[...r.cols];toast(t('did_dec',[...T].reduce((n,[x,e])=>n+(r.swap.has(x)?e.n:0),0)),true);if(!tokensIn(S.doc).size)S.notes=S.notes.filter(x=>x.a!=='decrypt')}if(r.left)setTimeout(()=>toast(t('dec_part',r.left),true),60);analyse();renderPanel()}
  return true;
}
/* unprotected personal columns, for the download check */
const prot=()=>{const x=new Set();for(const h of S.hist.slice(1,S.at+1)){(h.prot||[]).forEach(c=>x.add(c));(h.unprot||[]).forEach(c=>x.delete(c))}return x};
const protHow=()=>{const m=new Map();for(const h of S.hist.slice(1,S.at+1)){(h.how||[]).forEach(([c,x])=>m.set(+c,x));(h.unprot||[]).forEach(c=>m.delete(c))}return m};
/* Once no name or number of a person is left readable: the rows that department, title, age and the like still pick out. */
const OUT=new WeakMap();
function outNow(){
  const P=profile(S.doc),pr=prot(),plan=new Map(maskPlan());if(!pr.size&&!plan.size)return null;
  if(S.doc.cols.some(c=>/^(email|phone|card|bank|thid|name|nick|line|address)$/.test(P.get(c.id).kind||'')&&!pr.has(c.id)&&!plan.has(c.id)))return null;
  const d=S.pv?.mask?S.pv.nx:S.doc,skip=new Set();for(const [c,m] of [...protHow(),...plan])if(/^(enc|pseudo|hash|drop|redact)$/.test(m))skip.add(+c);
  const k=[...skip].sort().join(),hit=OUT.get(d);if(hit&&hit.k===k)return hit.o;const o={...standOut(d,skip),doc:d};OUT.set(d,{k,o});return o;
}
const listOf=n=>{const a=n.slice(0,4),m=n.length-a.length;if(m)a.push(t('out_more',m));if(a.length<2)return a[0]||'';const z=a[a.length-1];return L==='th'?a.slice(0,-1).join(' ')+' '+t('and')+(/^[\w(]/.test(z)?' ':'')+z:a.slice(0,-1).join(', ')+' '+t('and')+' '+z};
function outHTML(){const o=outNow();if(!o||!o.rows.length||o.doc.rows.length<3)return '';return `<div class="warn out">${ic('warn')}<span>${esc(t('out_n',o.rows.length,o.doc.rows.length,listOf(o.cols.map(i=>colOf(o.doc,i).name))))}</span><button class="lnk" data-a="seeout">${t('out_see')}</button></div>`}
const numOf=v=>typeof v==='number'?v:typeof v==='string'&&!blank(v)&&!lead0(v)?parseNum(v):null;
const openPII=()=>{const P=profile(S.doc),pr=prot();return S.doc.cols.filter(c=>{const k=P.get(c.id).kind;return k&&k!=='id'&&k!=='enc'&&!pr.has(c.id)})};

/* ---------- top ---------- */
const base=()=>(S.name.replace(/\.[^.]+$/,'')||'sheet').slice(0,120);
function renderTop(){
  document.documentElement.lang=L;
  const sh=S.book?.sheets.length>1?S.book.sheets[S.sheet].name+', ':'';
  $('#top').innerHTML=`<span class="mkw" title="Data Cleaner ${VERSION}">${MARK}</span><button class="fname" data-a="setup" title="${esc(t('setup'))}"><b>${esc(S.sample?t('sampleNote'):S.name)}</b>${ic('chev')}<span>${esc(sh)}${t('u_rows',S.doc.rows.length)} ${t('u_cols',S.doc.cols.length)}</span></button><span class="sp"></span>
  <button class="ic" data-a="undo" title="${t('undo')} (${MOD}Z)" aria-label="${t('undo')}"${S.at?'':' disabled'}>${ic('undo')}</button><button class="ic d" data-a="redo" title="${t('redo')} (${MAC?'⇧⌘Z':'Ctrl+Y'})" aria-label="${t('redo')}"${S.at<S.hist.length-1?'':' disabled'}>${ic('redo')}</button>
  <span id="ba">${viewCtl()}</span>${langSeg()}<button class="ic d" data-a="theme" title="${t('theme')}" aria-label="${t('theme')}">${ic('sun')}</button>
  <button class="btn d" data-a="open">${ic('open')}${t('open')}</button><button class="btn d" data-a="install" id="install"${S.canInstall?'':' hidden'}>${t('install')}</button><button class="ic m" data-a="menu" aria-label="${t('more')}">${ic('more')}</button>
  <button class="btn pri" data-a="dl">${ic('dl')}<span>${t('download')}</span></button>`;
}
const langSeg=()=>`<div class="seg" role="group" aria-label="${t('lang')}"><button data-lang="th" aria-pressed="${L==='th'}">ไทย</button><button data-lang="en" aria-pressed="${L==='en'}">EN</button></div>`;
function renderTabs(){
  const n=S.issues?.length;const items=[['clean',n],['mask'],['steps',S.at||'']];
  $('#tabs').innerHTML=items.map(([k])=>`<button role="tab" data-tab="${k}" aria-selected="${S.tab===k}" aria-controls="panel">${t('tab_'+k)}</button>`).join('');
  const mv=$('#app').dataset.mv;$('#nav').innerHTML=[['clean','check'],['table','table'],['mask','shield'],['steps','list']].map(([k,i])=>`<button data-nav="${k}" aria-current="${k==='table'?mv==='sheet':mv==='panel'&&S.tab===k}">${ic(i)}${t('tab_'+k)}</button>`).join('');
}

/* ---------- panel ---------- */
function exOf(i){
  if(i.names)return `<span class="ex"><span class="q">${esc(i.names.slice(0,4).join(', '))}</span></span>`;
  if(!i.ex)return '';
  if(i.ex.pair)return `<span class="ex"><span class="q">${i.ex.pair.map(x=>esc(cut(x,34))).join(' / ')}</span></span>`;
  if(i.ex.b===undefined)return `<span class="ex"><span class="q">${vis(cut(show(i.ex.a),44))}</span></span>`;
  const a=cut(show(i.ex.a),44),b=cut(show(i.ex.b),44);return `<span class="ex">${a===b?'':`<del>${vis(a)}</del>`}${b!==''?`<ins>${esc(b)}</ins>`:''}</span>`;
}
function issueRow(i,inCol){
  const on=S.open===i.key;
  return `<li class="is${on?' on':''}"><span class="tk">${i.op&&inCol!==true?`<input type="checkbox" data-tick="${esc(i.key)}"${ticked(i)?' checked':''} aria-label="${esc(t('i_'+i.id))}">`:'<span class="dot"></span>'}</span><button class="isb" data-see="${esc(i.key)}" aria-pressed="${on}"><span class="t">${t('i_'+i.id)}${i.col?` <span class="q">${esc(i.col)}</span>`:''}</span><span class="n">${i.op&&/^(rows|cols|hid)$/.test(i.unit)&&i.id!=='section'?`<em class="dl">${t('dels')}</em> `:''}${t('u_'+i.unit,i.n)}</span>${exOf(i)}</button>${on&&i.cols?.length===1&&(inCol!==true||/near|dupkey/.test(i.id))?`<div class="isx">${i.cols?.length===1&&(inCol!==true||/near|dupkey/.test(i.id))?`<button class="btn sm" data-a="isscol" data-id="${i.cols[0]}" data-tool="${i.id==='near'?'spell':i.id==='dupkey'?'dedupe':''}">${t(i.id==='near'?'reviewCol':i.id==='dupkey'?'dedupeCol':'openCol')}</button>`:''}</div>`:''}</li>`;
}
function panelClean(){
  const I=S.issues;let h='';
  if(!I)h=`<p class="busy">${t('checking')}</p>`;
  else if(!I.length)h=`<h2>${t('nofound')}</h2><div class="okay"><span class="p">${t('nofoundP')}</span><button class="btn pri" style="justify-self:start;margin-top:8px" data-a="dl">${ic('dl')}${t('download')}</button></div>`;
  else{h=`<h2>${t('found',I.length)}</h2>`;for(const s of['auto','ask','look']){const l=I.filter(i=>i.sev===s);if(l.length)h+=`<h3><span>${t('sev_'+s)}</span>${s!=='look'&&l.length>1?`<button class="lnk" data-all="${s}">${t(l.every(ticked)?'none':'all')}</button>`:''}</h3><ul>${l.map(i=>issueRow(i)).join('')}</ul>`}}
  h+=`<h3>${t('tools')}</h3><div class="tl">${[['repl','search'],['filter','filter'],['cols','cols'],['reshape','swap'],['append','plus'],['lookup','link']].map(([k,i])=>`<button data-tool="${k}">${ic(i)}${t('t_'+k)}</button>`).join('')}</div>`;
  return h;
}
function actClean(){if(!S.issues?.length)return '';const l=S.issues.filter(i=>i.op);if(!l.length)return '';const k=l.filter(ticked),n=k.length,dn=delN(k);
  if(!n){const q=nextAsk();return `<div class="do">${q.length?`<button class="btn pri" data-a="nextask">${t('next_ask',q.length)}</button>`:`<button class="btn pri" data-a="dl">${ic('dl')}${t('download')}</button>`}</div>`}
  return `<div class="do"><button class="btn ph" data-a="seeall"${n?'':' disabled'}>${t('seeall')}</button><button class="btn pri" data-a="fixall"${n?'':' disabled'}>${t(dn?'fixdel':'fixn',n,dn)}</button></div>`}
const nextAsk=()=>(S.issues||[]).filter(i=>i.op&&i.sev==='ask'&&!S.seen.has(i.key));
const delN=l=>l.reduce((n,i)=>n+(i.unit==='rows'||i.unit==='hid'?i.n:0),0);
/* a button that removes says how much it removes */
function pvWord(p){const n=p.ops.length,g=p.d.gone,c=p.d.colsGone.length;if(p.ticked)return g?t('fixdel',n,g):t('fixn',n);if(!p.d.cells&&!p.d.colsAdd.length&&(g||c))return g?t('del_rows',g):t('del_cols',c);return t('fix1')}
const actPv=()=>`<div class="do"><button class="btn" data-a="pvno">${t('cancel')}</button><button class="btn pri" data-a="pvok">${pvWord(S.pv)}</button></div>`;
const tickedOps=()=>{const l=S.issues.filter(i=>i.op&&ticked(i)),rank=i=>ORDER.indexOf(i.op.op==='drop'?'ecolsN':i.op.op);return l.sort((a,b)=>rank(a)-rank(b))};
const fixLabel=l=>l.length===1?['i_'+l[0].id]:['l_fix',null,l.length];
function fixAll(){const l=tickedOps();commit(l.map(i=>i.op),fixLabel(l))}
function panelCol(){
  const c=col(S.col),p=profile(S.doc).get(c.id),vals=[...p.vals].sort((a,b)=>b[1]-a[1]),bl=S.doc.rows.length-p.filled,max=Math.max(bl,vals[0]?.[1]||1),lim=S.allVals?200:8;
  const iss=(S.issues||[]).filter(i=>i.cols?.includes(c.id)&&i.cols.length<=1);
  const ns=isMeasure(p)?numStats(S.doc,c.id):null,mm=ns&&ns.max>ns.min?['lo','hi'].map(k=>`<button class="lnk" data-mm="${k}" aria-pressed="${S.view?.val==='#'+k&&S.view.colId===c.id}">${esc(t(k,showIn(k==='lo'?ns.min:ns.max,c)))}</button>`).join(''):'';
  const groups={};for(const [k,x] of Object.entries(TOOLS))if(x.g)(groups[x.g]||=[]).push(k);
  const like=k=>({phone:p.kind==='phone',title:p.kind==='name'||p.title>0,dur:p.dur>0,pad:p.kind==='id'||p.num>0||p.numT>0,date:p.date>0||p.dateT>0||HX.date.test(p.name),num:p.numT>0,text:p.num+p.date>0,spell:p.str>0,case:/[A-Za-z]/.test(vals.slice(0,40).map(v=>v[0]).join(''))})[k]??true;
  return `<button class="bk" data-a="whole">${ic('back')}${t('back')}</button>
  <input class="cname" id="cname" value="${esc(c.name)}" aria-label="${t('name')}"><div class="meta"><span>${t('ty_'+p.type)}</span>${p.kind?`<span>${t('k_'+p.kind)}</span>`:''}<span>${t('filled',S.doc.rows.length?Math.floor(p.filled/S.doc.rows.length*100):0)}</span><span>${t('uniq',p.uniq)}</span>${mm}</div>
  <div class="quick">${[['sortA','asc'],['sortZ','desc'],['left','left'],['right','right'],['dropCol','trash']].map(([k,i])=>`<button class="ic" data-a="${k}" title="${t(k)}" aria-label="${t(k)}">${ic(i)}</button>`).join('')}</div>
  ${iss.length?`<ul style="margin-top:12px">${iss.map(i=>issueRow(i,true)).join('')}</ul>`:''}
  <div class="two3">${['write','type','vals','rows','col'].map(g=>{const l=groups[g].filter(like);return l.length?`<h3>${t('g_'+g)}</h3><div class="tl two">${l.map(k=>`<button data-tool="${k}">${t('t_'+k)}</button>`).join('')}</div>`:''}).join('')}</div>
  <h3>${t('topvals')}</h3><ul class="vals">${bl?`<li><button class="v${S.view?.val===''&&S.view.colId===c.id?' on':''}" style="--w:${bl/max*100}%" data-val=""><span><em>${t('blankv')}</em></span><b>${N(bl)}</b></button></li>`:''}${vals.slice(0,lim).map(([k,n],i)=>`<li><button class="v${S.view?.val===k&&S.view.colId===c.id?' on':''}" style="--w:${n/max*100}%" data-vi="${i}"><span>${vis(cut(k,50))}</span><b>${N(n)}</b></button><button class="ic sm" data-vr="${i}" title="${t('replv')}" aria-label="${t('replv')} ${esc(cut(k,30))}">${ic('pen')}</button></li>`).join('')}</ul>${vals.length>lim&&!S.allVals?`<button class="lnk" style="margin-top:8px;font-size:14px" data-a="morevals">${t('moreVals',Math.min(200,vals.length)-lim)}</button>`:''}`;
}
/* the first two-digit year this column really holds */
const yyOf=()=>{if(S.col==null)return '';const p=profile(S.doc).get(S.col);if(!p?.y2)return '';for(const s of p.vals.keys()){const m=thDigits(s).match(/^\s*\d{1,2}[\/\-]\d{1,2}[\/\-](\d{2})(?!\d)/);if(m)return m[1]}return ''};
function panelTool(){
  const tl=TOOLS[S.tool],c=S.col==null?t('allCols'):col(S.col).name;
  const fld=f=>{if(f.if&&!f.if(S.o))return '';const yy=f.k==='y2'&&yyOf(),lk=yy?t('f_y2x',yy):t('f_'+(f.lk||f.k)),v=S.o[f.k]??'';
    if(f.type==='chk')return `<label class="ck"><input type="checkbox" data-o="${f.k}"${v?' checked':''}>${lk}</label>`;
    if(f.type==='sel')return `<label class="f">${lk}<select data-o="${f.k}">${f.o.map(x=>`<option value="${x}"${x===v?' selected':''}>${esc(yy&&x!=='auto'?t('o_'+x+'x',x==='be'?'25'+yy:(+yy<50?'20':'19')+yy):x==='auto'&&f.k==='order'&&S.col!=null?t('o_autox',t(dayFirst(profile(S.doc).get(S.col))?'o_dmy':'o_mdy')):optLab(tl,f,x))}</option>`).join('')}</select></label>`;
    if(f.type==='col')return `<label class="f">${lk}<select data-o="${f.k}">${S.doc.cols.filter(x=>!f.skip||x.id!==S.col).map(x=>`<option value="${x.id}"${String(x.id)===String(v)?' selected':''}>${esc(x.name)}</option>`).join('')}</select></label>`;
    return `<label class="f">${lk}<input type="${f.type==='num'?'number':'text'}" ${f.type==='num'?'min="1" max="30"':''} data-o="${f.k}" value="${esc(v)}" autocomplete="off"${f.list&&S.col!=null?' list="vlist"':''}></label>`};
  let body='';
  if(S.tool==='spell'){body=S.sp.length?['',1].map(near=>{const l=S.sp.map((g,i)=>[g,i]).filter(([g])=>!!g.near===!!near);return l.length?`<p class="p">${t(near?'spellNear':'spellSame')}</p>`+l.map(([g,i])=>`<div class="sg${g.on?'':' off'}"><label class="ck"><input type="checkbox" data-sp="${i}"${g.on?' checked':''}><ul>${g.list.map(([v,n])=>`<li>${vis(cut(v,40))} ${N(n)}</li>`).join('')}</ul></label><label class="to">${t('spellTo')}<input type="text" data-spt="${i}" value="${esc(g.to)}"></label></div>`).join(''):''}).join(''):`<p class="p">${t('spellNone')}</p>`}
  else body=(tl.f||[]).map(fld).join('')+(S.col!=null&&(tl.f||[]).some(f=>f.list)?`<datalist id="vlist">${[...profile(S.doc).get(S.col).vals].sort((a,b)=>b[1]-a[1]).slice(0,60).map(([v])=>`<option value="${esc(v)}">`).join('')}</datalist>`:'');
  return `<button class="bk" data-a="untool">${ic('back')}${S.col==null?t('tab_clean'):esc(c)}</button><div class="form"><h2>${t('t_'+S.tool)}</h2>${S.col==null?`<p class="p" style="margin:0">${c}</p>`:''}${body}<p class="eff" id="eff"></p></div>`;
}
function effHTML(){if(S.pv)return [`<b>${pvStat()}</b>`,''];const tl=TOOLS[S.tool];const bk=tl?.bad?.(S.o);if(bk)return [t(bk),'no'];if(S.tool==='num'&&S.col!=null&&profile(S.doc).get(S.col)?.lead0)return [t('numZero'),'no'];if(S.tool==='case'&&S.col!=null&&S.o.mode!=='lower'&&profile(S.doc).get(S.col)?.kind==='email')return [t('caseMail'),'no'];return [toolOps()?t('noEffect'):'','no']}
function panelMask(){
  const P=profile(S.doc),hit=S.doc.cols.filter(c=>P.get(c.id).kind&&P.get(c.id).kind!=='enc'),rest=S.doc.cols.filter(c=>!P.get(c.id).kind),T=tokensIn(S.doc);let tn=0;const tc=new Set();for(const e of T.values()){tn+=e.n;e.cols.forEach(c=>tc.add(c))}
  const row=c=>{const p=P.get(c.id),m=S.mask[c.id]||'keep',r=S.doc.rows.find(r=>!blank(r.v[c.id])&&(m!=='scrub'||hasContact(show(r.v[c.id])))),a=r?r.v[c.id]:'',nr=r&&S.pv?.d.next.get(r.id),b=nr?nr.v[c.id]:undefined;
    const ms=['keep','partial','pseudo','enc','redact',...(p.type==='date'||p.dateT>0||p.kind==='birth'?['year']:[]),...(p.num>0?['band']:[]),...(p.contact>0?['scrub']:[]),'drop'];if(!ms.includes(m))ms.splice(-1,0,m);
    return `<div class="mr"><div><b>${esc(c.name)}</b>${p.kind?`<small>${t('k_'+p.kind)}</small>`:''}</div><select data-mask="${c.id}" aria-label="${esc(c.name)}">${ms.map(x=>`<option value="${x}"${x===m?' selected':''}>${t('mk_'+x)}</option>`).join('')}</select>${r?`<span class="ex">${m==='keep'?`<span class="q">${esc(cut(show(a),46))}</span>`:m==='drop'?`<del>${esc(cut(show(a),46))}</del>`:`<del>${esc(cut(show(a),40))}</del><ins>${esc(cut(show(b??''),40))}</ins>`}</span>`:''}${m==='keep'?'':`<small class="mo">${t(m==='enc'?'mk_open':'mk_shut')}</small>`}</div>`};
  return `${tn?`<div class="okay lockd"><b>${ic('lock')}${t('enc_h')}</b><span class="p">${t('enc_p',tc.size,tn)}</span><div class="do"><button class="btn" data-a="rekey">${t('rekey')}</button><button class="btn pri" data-a="decrypt">${t('dec')}</button></div></div>`:''}<h2>${t('mask_h')}</h2><p class="p">${t('mask_p',hit.length)}</p>${hit.length?`<div style="display:flex;gap:8px;margin:12px 0 10px;flex-wrap:wrap"><button class="btn sm" data-a="suggest">${t('suggest')}</button>${maskPlan().length?`<button class="btn sm" data-a="unmask">${t('clearMask')}</button>`:''}</div>`:''}${hit.map(row).join('')}
  ${rest.length?`<details${S.restOpen||!hit.length?' open':''} data-d="restOpen"><summary>${t('otherCols',rest.length)}</summary>${rest.map(row).join('')}</details>`:''}
  ${Object.values(S.mask).includes('scrub')?`<p class="p">${t('textWarn')}</p>`:''}`;
}
const recs=()=>{try{return JSON.parse(LSget('ss-recipes')||'[]')}catch(e){return []}};
const missHTML=m=>m?.length?`<div class="miss">${m.map(([,w,n])=>`<p>${esc(t('rec_miss',w,n.join(', ')))}</p>`).join('')}</div>`:'';
function panelSteps(){
  const R=recs(),can=S.hist.slice(1,S.at+1).some(h=>h.ops.some(Boolean));
  return `<h2>${t('steps_h')}</h2><ol class="hist" style="margin-top:10px">${S.hist.map((h,i)=>`<li class="${i===S.at?'cur':i>S.at?'fut':''}"><button data-go="${i}"${i===S.at?' aria-current="step"':` title="${t('goHere')}"`}><b>${esc(labelOf(h.label))}</b><small>${i?statOf(S.hist[i-1].doc,h.doc):t('u_rows',h.doc.rows.length)}</small></button>${missHTML(h.miss)}</li>`).join('')}</ol>
  <h3>${t('rec_h')}</h3><p class="p" style="margin:0 0 10px">${t('rec_p')}</p>${can?`<form class="g2" id="recform" style="grid-template-columns:minmax(0,1fr) auto"><input type="text" id="recname" placeholder="${t('rec_name')}" aria-label="${t('rec_name')}" value="${esc(base())}"><button class="btn">${t('rec_save')}</button></form><p class="p" style="margin:6px 0 12px;font-size:13px">${t('rec_manual')}</p>`:''}
  ${R.map((r,i)=>`<div class="rec"><div><b>${esc(r.name)}</b><small>${t('nsteps',r.ops.length)}</small></div><button class="btn sm" data-rec="${i}">${t('rec_run')}</button><button class="ic sm" data-recdl="${i}" title="${t('rec_dl')}" aria-label="${t('rec_dl')} ${esc(r.name)}">${ic('dl')}</button><button class="ic sm" data-recdel="${i}" title="${t('rec_del')}" aria-label="${t('rec_del')} ${esc(r.name)}">${ic('trash')}</button></div>`).join('')}<button class="btn sm" style="margin-top:10px" data-a="recload">${ic('open')}${t('rec_load')}</button>`;
}
/* as: Map(name in the recipe → column id here), from the matching dialog */
async function runRecipe(r,pw,as){
  const ask=wanted(r);
  if(!as){as=new Map();for(const n of ask.keys()){const c=S.doc.cols.find(c=>norm(c.name)===norm(n));if(c)as.set(n,c.id)}if([...ask.keys()].some(n=>!as.has(n)))return DIALOGS.match(r,ask,as)}
  if(!pw&&r.ops.some(o=>o.op==='mask'&&o.plan?.some(p=>p[1]==='enc')))return DIALOGS.runpw(r,as);
  let d=S.doc,skip=0;const from=d,ops=[],miss=[],ctx={salt:randSalt(),seal:new Map()};
  for(const [n,id] of as)if(ask.has(n)&&colOf(d,id)){const x={op:'rename',cols:[id],name:n};d=run(d,x);ops.push(x)}
  const named=ops.length;
  const go=async()=>{let key=null;for(const o of r.ops){const x=deser(d,o),m=missOf(d,o);if(m.length)miss.push([o.op==='map'?'spell':o.op,stepWord(o),m]);if(!x){skip++;continue}
    if(x.op==='mask'&&x.plan.some(p=>p[1]==='enc')){key||=await pwKey(pw);for(const [k,v] of await sealMap(d,x.plan.filter(p=>p[1]==='enc').map(p=>p[0]),key))ctx.seal.set(k,v)}
    d=run(d,x,ctx);ops.push(x)}return true};
  if(!await (pw?working('encing',go):go())||S.doc!==from)return;
  if(ops.length===named)return dlg(r.name,missHTML(miss)||`<p>${t('rec_skip',skip)}</p>`,`<button class="btn pri" data-a="dx">${t('close')}</button>`);
  if(commit(ops,['rec_ran',r.name],ctx)){S.hist[S.at].miss=miss;if(skip)toast(t('rec_skip',skip),true);renderPanel()}
}
function renderPanel(){
  if(!S.doc)return;const p=$('#panel'),y=p.scrollTop,key=S.tab+'|'+S.col+'|'+S.tool,keep=p._k===key;
  p.innerHTML=S.tab==='mask'?panelMask():S.tab==='steps'?panelSteps():S.tool?panelTool():S.col!=null?panelCol():panelClean();p._k=key;p.scrollTop=keep?y:0;
  if(S.tool&&S.tab==='clean'){const [h,c]=effHTML();$('#eff').innerHTML=h;$('#eff').className='eff '+c}
  $('#act').innerHTML=S.tab==='mask'?outHTML()+(maskPlan().length?`${hasEncPlan()?`<div class="pwb"><p class="p">${esc(t('pw_for',maskPlan().filter(x=>x[1]==='enc').map(x=>col(x[0]).name).join(', ')))}</p><div class="g2">${pwIn('pw','pw',S.pw)}${pwIn('pw2','pw2',S.pw2)}</div><p class="p" id="pwm">${t(pwMsg(S.pw,S.pw2))}</p>${pwShow()}</div>`:''}<button class="btn pri wide" data-a="applymask"${hasEncPlan()&&pwBad(S.pw,S.pw2)?' disabled':''}>${t('applyMask')} ${t('u_cols',maskPlan().length)}</button>`:''):S.tab==='clean'?(S.tool?`<div class="g2"><button class="btn" data-a="untool">${t('cancel')}</button><button class="btn pri" data-a="apply"${S.pv?'':' disabled'}>${t('apply')}</button></div>`:S.pv?actPv():S.col==null?actClean():''):'';const bx=$('#ba');if(bx)bx.innerHTML=viewCtl();
}

/* ---------- table ---------- */
const RH=matchMedia('(max-width:860px),(pointer:coarse)').matches?40:36;document.documentElement.style.setProperty('--rh',RH+'px');
const CNT=new WeakMap();
const isCh=(o,r,c)=>!same(o[c.id],r.v[c.id])&&show(o[c.id])!==show(r.v[c.id]);
function changedRow(r){const o=S.orig.get(r.id);return !!o&&o!==r.v&&S.doc.cols.some(c=>c.id in o&&isCh(o,r,c))}
function changedCount(){let n=CNT.get(S.doc);if(n==null){n=0;for(const r of S.doc.rows)if(S.orig.get(r.id)!==r.v&&changedRow(r))n++;CNT.set(S.doc,n)}return n}
const POS=new WeakMap();const posOf=d=>{let m=POS.get(d);if(!m){m=new Map(d.rows.map((r,i)=>[r.id,i]));POS.set(d,m)}return m};
function makeList(){
  SC=scene();let l=SC.rows;
  const q=S.q.trim().toLowerCase();if(q){const qd=q.replace(/[, ]/g,'');l=l.filter(r=>SC.cols.some(c=>{const s=show(r.v[c.id]).toLowerCase();return s.includes(q)||(typeof r.v[c.id]==='number'&&qd&&s.includes(qd))}))}
  S.list=l;
}
/* the reason a struck row goes, in words */
const whyOf=r=>{if(!SC||SC.m==='after'||SC.mk.d.next.get(r.id))return '';const w=(S.pv?S.pv.why:S.why).get(r.id);return w?t(!w[1]&&T.en['why_'+w[0]+'0']?'why_'+w[0]+'0':'why_'+w[0],w[1]):''};
const CW=s=>{let n=0;for(const ch of s){const c=ch.codePointAt(0);if(!(c===0xE31||(c>=0xE34&&c<=0xE3A)||(c>=0xE47&&c<=0xE4E)))n+=c>0x2E80?1.8:1}return n};
const WID=new WeakMap();
function widthOf(c){
  let w=S.widths[c.id];if(w)return w;
  let m=WID.get(S.doc);if(!m)WID.set(S.doc,m=new Map());w=m.get(c.id);
  if(!w){let x=CW(c.name)*9+46;const step=Math.max(1,Math.floor(S.doc.rows.length/160));for(const d of S.at?[S.doc,S.hist[0].doc]:[S.doc])for(let i=0;i<d.rows.length;i+=step)x=Math.max(x,Math.min(330,CW(showIn(d.rows[i].v[c.id],c))*7.9+24));w=Math.round(Math.max(112,Math.min(330,x)));m.set(c.id,w)}
  const p=SC?.m==='both'?SC.mk:null;if(p&&(p.touch.has(c.id)||p.add.has(c.id))){let x=w;for(const r of p.list.slice(0,60)){const n=p.d.next.get(r.id);if(!n)continue;const a=show(r.v[c.id]),b=show(n.v[c.id]);x=Math.max(x,p.add.has(c.id)?CW(b)*7.9+24:same(r.v[c.id],n.v[c.id])?0:a===b?CW(a)*8.4+24:(CW(a)+CW(b)+1)*8+26)}return Math.round(Math.min(470,x))}
  return w;
}
const viewCols=()=>SC?SC.cols:S.doc.cols;
const whyW=()=>{if(SC.m==='after')return 0;let w=0;for(const r of S.list){const s=whyOf(r);if(s)w=Math.max(w,CW(s)*7+10)}return Math.ceil(w)};
let win=[-1,-1];
function renderGrid(keep){
  if(!S.doc)return;makeList();const g=$('#grid'),C=viewCols(),ixw=Math.max(46,String(S.doc.rows.reduce((m,r)=>{const n=r.from??r.id;return n>m&&!r.added?n:m},0)+1).length*9+22)+whyW();S.ixw=ixw;
  const P=profile(S.pv||SC.m!=='before'?S.doc:SC.a),mk=SC.m==='both'?SC.mk:null,flags={};$('#sheetbox').dataset.m=SC.m;for(const i of S.issues||[])if(i.sev!=='auto'||ticked(i))for(const c of i.cols||[])flags[c]=1;
  const tw=ixw+C.reduce((a,c)=>a+widthOf(c),0);
  g.setAttribute('aria-label',t('tab_table'));
  g.innerHTML=`<table style="width:${tw}px"><colgroup><col style="width:${ixw}px">${C.map(c=>`<col style="width:${widthOf(c)}px">`).join('')}</colgroup><thead><tr><th class="ix"></th>${C.map(c=>{const p=P.get(c.id),add=mk?.add.has(c.id),off=!col(c.id);return `<th scope="col" class="${S.col===c.id&&S.tab==='clean'?'on':''}${mk?.gone.has(c.id)?' gone':''}${add?' new':''}${p?.type==='num'?' num':''}" data-h="${c.id}"><button class="hb" data-col="${c.id}" title="${esc(c.name)}"${off?' disabled':''}><b>${mk&&!add&&(colOf(SC.a,c.id)?.name??c.name)!==c.name?`<ins>${esc(c.name)}</ins>`:esc(c.name)}</b>${flags[c.id]&&!add&&SC.m!=='before'?'<span class="dot"></span>':''}<small>${p?t('ty_'+p.type)+(p.filled<S.doc.rows.length&&p.filled?' '+Math.floor(p.filled/S.doc.rows.length*100)+'%':'')+(c.hidden?' '+t('hiddenTag'):''):''}</small></button><span class="rz" data-rz="${c.id}"></span></th>`}).join('')}</tr></thead><tbody></tbody></table>${S.list.length?'':`<p class="nores">${t(S.q?'noMatch':'noEffect')}</p>`}`;
  win=[-1,-1];drawRows();renderBar();renderFoot();
}
function drawRows(force){
  const g=$('#grid'),n=S.list.length,h=g.clientHeight||600,a=Math.max(0,Math.floor(g.scrollTop/RH)-14),b=Math.min(n,Math.ceil((g.scrollTop+h)/RH)+14),A=a-a%8,B=Math.min(n,b+(8-b%8));
  if(!force&&win[0]===A&&win[1]===B)return;win=[A,B];
  const C=viewCols(),pos=posOf(SC.doc),posB=SC.m==='both'?posOf(SC.b):pos,out=[A?`<tr style="height:${A*RH}px"></tr>`:''],p=SC.m==='both'?SC.mk:null,V=SC.m==='after'&&!S.pv?S.view:null,was=SC.m==='before'?SC.mk.d.next:null,bIds=was&&new Set(SC.b.cols.map(c=>c.id)),from=SC.m==='after'&&S.pv?rowMap(SC.a):null,aIds=from&&new Set(SC.a.cols.map(c=>c.id));
  for(let i=A;i<B;i++){
    const r=S.list[i],nx=p?p.d.next.get(r.id):null,gone=p&&!nx,o=S.orig.get(r.id),k=pos.get(r.id)??posB.get(r.id),added=p&&p.addIds?.has(r.id),left=was&&!was.get(r.id),wr=was?.get(r.id),fr=from?.get(r.id);
    out.push(`<tr class="${(S.pv||V?i%2:Math.floor(i/3)%2)?'b':''}${gone?' gone':''}${left?' left':''}${added?' added':''}${S.pick.has(r.id)?' pk':''}${r.gs&&i?' gs':''}" data-i="${i}"><td class="ix" data-ix="${i}"${r.added?'':` title="${t('rowIn',rowNo(r))}"`}>${gone||left?(w=>w?`<em class="why">${esc(w)}</em>`:'')(whyOf(r)):''}${r.added?'+':N(rowNo(r))}</td>`);
    for(let j=0;j<C.length;j++){
      const c=C[j],v=r.v[c.id]??'';let cls='',inner;
      if(p&&!gone&&p.add.has(c.id)){inner=`<ins>${esc(showIn(nx.v[c.id],c))}</ins>`}
      else if(p&&!gone&&p.gone.has(c.id))inner=`<del>${esc(showIn(v,c))}</del>`;
      else if(p&&!gone&&!same(v,nx.v[c.id])){const y=nx.v[c.id];inner=(show(v)===''||showIn(v,c)===showIn(y,c)?'':`<del>${vis(showIn(v,c))}</del> `)+(show(y)===''?'':`<ins>${esc(showIn(y,c))}</ins>`)}
      else{const s=showIn(v,c);inner=s===''?'':V&&V.test(r,c.id)?vis(s):esc(s.replace(/\n/g,' ⏎ '));if(typeof v==='number')cls+=' num';if(s==='')cls+=' void';
        if(was){if(!left&&(!bIds.has(c.id)||(wr!==r&&!same(v,wr.v[c.id])&&show(v)!==show(wr.v[c.id]))))cls+=' old'}else if(from){if(!aIds.has(c.id)||(fr!==r&&fr&&!same(v,fr.v[c.id])&&show(v)!==show(fr.v[c.id])))cls+=' ch'}else if(!p&&o&&o!==r.v&&c.id in o&&isCh(o,r,c))cls+=' ch';if(V&&V.test(r,c.id))cls+=' bad'}
      const cur=S.cur&&S.cur.i===i&&S.cur.j===j;if(cur)cls+=' cur';
      out.push(`<td class="${cls}" data-j="${j}"${cur?' id="curcell"':''}>${inner}</td>`);
    }
    out.push('</tr>');
  }
  if(n-B>0)out.push(`<tr style="height:${(n-B)*RH}px"></tr>`);
  $('#grid tbody').innerHTML=out.join('');
}
function showCol(id){const C=viewCols(),g=$('#grid');let x=0;for(const c of C){if(c.id===id)break;x+=widthOf(c)}const w=widthOf(C.find(c=>c.id===id)||C[0]);if(x<g.scrollLeft||x+w+S.ixw>g.scrollLeft+g.clientWidth)g.scrollLeft=Math.max(0,x-60)}
function renderBar(){
  const b=$('#tbar'),p=S.pv,V=S.view;b.className='';const bx=$('#ba');if(bx)bx.innerHTML=viewCtl();
  const keepQ=document.activeElement?.id==='q',ss=keepQ?document.activeElement.selectionStart:0;
  if(p&&!S.pick.size){b.className='pv';b.innerHTML=`<span class="ttl">${esc(labelOf(p.label))}</span><span class="eff"><b>${pvStat()}</b></span><span class="sp"></span><span class="om">${baSeg()}</span>${p.list.length<S.doc.rows.length?`<button class="btn sm" data-a="pvall">${t(p.all?'affRows':'allRows')}</button>`:''}<span class="om"><span class="do"><button class="btn sm" data-a="pvno">${t('cancel')}</button>${p.mask?`<button class="btn sm pri" data-a="applymask">${t('applyMask')}</button>`:`<button class="btn sm pri" data-a="pvok">${p.tool?t('apply'):pvWord(p)}</button>`}</span></span>`}
  else if(S.pick.size){b.className='pk';b.innerHTML=`<span class="ttl">${t('nsel',S.pick.size)}</span><span class="sp"></span><button class="btn sm" data-a="keepsel">${t('keepSel')}</button><button class="btn sm red" data-a="delsel">${t('delSel')}</button><button class="ic sm" data-a="unpick" aria-label="${t('close')}">${ic('x')}</button>`}
  else if(V){b.className='vw';b.innerHTML=`<span class="ttl">${esc(V.label)}</span><span class="cnt">${t('u_rows',V.rows.length)}</span><span class="sp"></span>${V.issue&&V.rows.length?`<button class="btn sm ve" data-a="vedit">${ic('pen')}${t('editVal')}</button>`:''}${V.rows.length<S.doc.rows.length?`<button class="btn sm" data-a="vkeep">${t('keepThese')}</button><button class="btn sm red" data-a="vrm">${t('rmThese')}</button>`:''}<button class="ic sm" data-a="vno" aria-label="${t('close')}">${ic('x')}</button>`}
  else{const n=changedCount();b.innerHTML=`<span class="srch">${ic('search')}<input type="search" id="q" value="${esc(S.q)}" placeholder="${t('search')}" aria-label="${t('search')}"></span><span class="cnt" id="cnt"></span><span class="sp"></span>${n?`<button class="btn sm tog" data-a="chg" aria-pressed="${S.changed}" title="${t('changedT')}">${t('changed',n)}</button>`:''}${S.notes.map((x,i)=>`<span class="note"><span>${esc(x.text)}</span>${x.a?`<button class="lnk" data-a="${x.a}">${t(x.l||'change')}</button>`:''}<button class="ic sm" data-nx="${i}" aria-label="${t('close')}">${ic('x')}</button></span>`).join('')}`;if(canCompare())b.insertAdjacentHTML('beforeend',`<span class="om">${baSeg()}</span>`);cnt();if(keepQ){const q=$('#q');q.focus();q.setSelectionRange(ss,ss)}}
}
function cnt(){const e=$('#cnt');if(e){const n=SC.m==='both'?SC.a.rows.length+(SC.mk.added?.length||0):SC.doc.rows.length;e.textContent=S.list.length===n?'':t('ofRows',S.list.length,n)}}
function renderFoot(){
  const f=$('#foot');if(S.cur&&S.list[S.cur.i]&&viewCols()[S.cur.j]){const r=S.list[S.cur.i],c=viewCols()[S.cur.j],v=r.v[c.id]??'',o=S.orig.get(r.id),ch=SC.m==='after'&&!S.pv&&o&&c.id in o&&isCh(o,r,c)&&!prot().has(c.id);
    f.innerHTML=`<span class="v">${esc(showIn(v,c).replace(/\n/g,' ⏎ '))||`<em style="color:var(--mut);font-style:normal">${t('blankv')}</em>`}</span>${ch?`<span class="wz">${t('was')} <del>${vis(show(o[c.id]))||t('blankv')}</del></span>`:''}<span class="sp"></span>${!canEdit()?'':`<button class="btn sm" data-a="editc">${t('edit')}</button><button class="btn sm" data-a="samev">${t('sameVal')}</button>`}`}
  else f.innerHTML=`<span class="hint">${t('hint')}</span><span class="sp"></span><span class="lg"><span><del>${t('lg_del')}</del></span><span><ins>${t('lg_ins')}</ins></span><span class="y">${t('lg_chg')}</span></span>`;
}
function renderAll(){if(!S.doc){renderStart();return}renderTop();renderTabs();renderPanel();renderGrid()}

/* ---------- cells ---------- */
function setCur(i,j,scroll=true){
  i=Math.max(0,Math.min(S.list.length-1,i));j=Math.max(0,Math.min(viewCols().length-1,j));if(!S.list.length)return;S.cur={i,j};
  if(scroll){const g=$('#grid'),top=i*RH,C=viewCols();if(top<g.scrollTop)g.scrollTop=top;else if(top+RH+52+14>g.scrollTop+g.clientHeight)g.scrollTop=top+RH+52+14-g.clientHeight;let x=0;for(let k=0;k<j;k++)x+=widthOf(C[k]);const w=widthOf(C[j]);if(x<g.scrollLeft)g.scrollLeft=x;else if(x+w+S.ixw>g.scrollLeft+g.clientWidth)g.scrollLeft=x+w+S.ixw-g.clientWidth}
  drawRows(true);renderFoot();$('#grid').setAttribute('aria-activedescendant','curcell');
}
function editCell(init){
  if(!S.cur||!canEdit())return;const td=$('#curcell'),r=S.list[S.cur.i],c=viewCols()[S.cur.j];if(!td)return;
  td.classList.add('ed');const i=document.createElement('input');i.type='text';i.value=init??show(r.v[c.id]);td.textContent='';td.append(i);i.focus();if(init==null)i.select();let done=false;
  const end=(save,dj,di)=>{if(done)return;done=true;const s=i.value,at={...S.cur},pos=S.cur;$('#grid').focus({preventScroll:true});
    if(save&&s!==show(r.v[c.id])){const p=profile(S.doc).get(c.id);let v=s;if(p.type==='num'&&parseNum(s)!=null&&!lead0(s))v=parseNum(s);else if(p.type==='date'&&readDate(s))v=readDate(s).v;const y=$('#grid').scrollTop,x=$('#grid').scrollLeft,vw=S.view;commit([{op:'cell',cols:[c.id],row:r.id,val:v}],['l_cell',c.name]);if(vw?.test){const ids=new Set(vw.rows.map(x=>x.id));S.view={...vw,rows:S.doc.rows.filter(x=>ids.has(x.id))};S.open=vw.issue;renderGrid();renderPanel()}$('#grid').scrollTop=y;$('#grid').scrollLeft=x}else drawRows(true);
    setCur(at.i+(di||0),at.j+(dj||0))};
  i.addEventListener('keydown',e=>{e.stopPropagation();if(e.key==='Enter'){e.preventDefault();end(true,0,1)}else if(e.key==='Tab'){e.preventDefault();end(true,e.shiftKey?-1:1,0)}else if(e.key==='Escape'){e.preventDefault();end(false)}});
  i.addEventListener('blur',()=>end(true));
}

/* ---------- dialogs ---------- */
const D=$('#dlg');
function dlg(title,body,foot,wide){D.className=wide?'wide':'';D.innerHTML=`<header><h2>${esc(title)}</h2><button class="ic" data-a="dx" aria-label="${t('close')}">${ic('x')}</button></header><div class="bd">${body}</div>${foot?`<footer>${foot}</footer>`:''}`;if(!D.open)D.showModal()}
const dx=()=>{if(D.open)D.close()};
const DIALOGS={
 setup(){
  if(!S.book)return;const st=DIALOGS._s||={sheet:S.sheet,head:S.head,from:S.from,table:S.table,depth:S.depth},G=S.book.sheets[st.sheet].grid();mainTable(G);const tabs=G.tables||[],tb=tabs[st.table],g=G.aoa,c0=tb?.c0||0,r0=tb?Math.max(0,Math.min(tb.r0,st.head<0?st.from:st.head)-2):0,top=g.slice(r0,Math.max(r0+14,Math.min(g.length,st.from+6))),w=Math.min(14,Math.max(1,tb?tb.c1-c0+1:0,...(tb?[]:top.map(r=>r.length)))),inHead=i=>st.head>=0&&i>=st.head&&i<st.head+st.depth;
  const opt=x=>{const n=S.book.sheets[st.sheet],C=k=>globalThis.XLSX.utils.encode_cell(k);return t('tabOpt',C({r:Math.max(x.r0,x.head<0?x.from:x.head),c:x.c0})+':'+C({r:x.r1,c:x.c1}),Math.max(0,x.r1-x.from+1),x.c1-x.c0+1)};
  dlg(t('setup'),`${S.book.sheets.length>1?`<label class="f">${t('sheet')}<select id="st_sheet">${S.book.sheets.map((x,i)=>`<option value="${i}"${i===st.sheet?' selected':''}>${esc(x.name)}${x.hidden?` (${t('hiddenTag')})`:''}</option>`).join('')}</select></label>`:''}${tabs.length>1?`<label class="f">${t('tab_table')}<select id="st_table">${tabs.map((x,i)=>`<option value="${i}"${i===st.table?' selected':''}>${esc(opt(x))}</option>`).join('')}</select></label>`:''}<p class="p">${t('headQ')}</p><div class="prev"><table>${top.map((r,k)=>{const i=r0+k;return `<tr data-sh="${i}" class="${inHead(i)?'h':i<st.from?'x':''}"><td><input type="radio" name="sh" value="${i}"${i===st.head?' checked':''} aria-label="${t('row')} ${i+1}"> ${i+1}</td>${Array.from({length:w},(_,j)=>`<td>${esc(cut(show(r[c0+j]??'').replace(/\n/g,' '),28))}</td>`).join('')}</tr>`}).join('')}</table></div><label class="ck"><input type="radio" name="sh" value="-1"${st.head<0?' checked':''}>${t('noHead')}</label><div class="g2">${st.head<0?'':`<label class="f">${t('headN')}<input type="number" id="st_depth" min="1" max="4" value="${st.depth}"></label>`}<label class="f">${t('fromQ')}<input type="number" id="st_from" min="1" max="${g.length}" value="${st.from+1}"></label></div>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="setupok">${t('use')}</button>`,true)},
 reset(){dlg(t('setup'),`<p>${t('resetWarn')}</p>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn" data-a="resetgo">${t('resetGo')}</button><button class="btn pri" data-a="dl">${ic('dl')}${t('download')}</button>`)},
 dl(){
  const f=S.fmt||'xlsx',o=S.hist[0].doc,ch=changedCount(),cells=(()=>{let n=0;for(const r of S.doc.rows){const v=S.orig.get(r.id);if(v&&v!==r.v)for(const c of S.doc.cols)if(c.id in v&&!same(v[c.id],r.v[c.id]))n++}return n})(),W=[];
  if(S.issues?.length)W.push([t('w_left',S.issues.length),'go_clean']);const pii=openPII();if(pii.length)W.push([t('w_pii',pii.slice(0,5).map(c=>c.name).join(', ')+(pii.length>5?' …':'')),'go_mask']);
  const P=profile(S.doc),z=f==='csv'?S.doc.cols.filter(c=>P.get(c.id).lead0):[];if(z.length)W.push([t('w_zero',z.slice(0,4).map(c=>c.name).join(', ')),null]);
  if(S.book?.sheets.length>1)W.push([t('dlSheet',S.book.sheets[S.sheet].name),null]);if(S.book?.sheets[S.sheet]?.grid().fm)W.push([t('dlFm',S.book.sheets[S.sheet].grid().fm),null]);
  dlg(t('dl_h'),`<table class="ba"><thead><tr><th></th><th>${t('before')}</th><th>${t('after')}</th></tr></thead><tbody><tr><td>${t('row')}</td><td>${N(o.rows.length)}</td><td>${N(S.doc.rows.length)}</td></tr><tr><td>${t('colWord')}</td><td>${N(o.cols.length)}</td><td>${N(S.doc.cols.length)}</td></tr><tr><td>${t('cellsCh')}</td><td></td><td>${N(cells)}</td></tr></tbody></table>
  <label class="f">${t('fname')}<input type="text" id="outn" value="${esc(S.out??base()+'-clean')}" spellcheck="false"></label><div class="pick" role="radiogroup"><label><input type="radio" name="fmt" value="xlsx"${f==='xlsx'?' checked':''}>${t('fxlsx')}</label><label><input type="radio" name="fmt" value="csv"${f==='csv'?' checked':''}>${t('fcsv')}</label></div>
  <label class="f">${t('fdate')}<select id="dfmt"><option value="dmy"${DF==='dmy'?' selected':''}>31/12/2026</option><option value="iso"${DF==='iso'?' selected':''}>2026-12-31</option></select></label>${f==='xlsx'&&S.at?`<label class="ck"><input type="checkbox" id="wlog"${S.log?' checked':''}>${t('withLog')}</label>`:''}
  ${W.length?`<div>${W.map(([m,a])=>`<div class="warn">${ic('warn')}<span>${esc(m)}</span>${a?`<button class="lnk" data-a="${a}">${t('w_go')}</button>`:''}</div>`).join('')}</div>`:''}`,`<button class="btn" data-a="copyx">${t('copyX')}</button><button class="btn pri" data-a="save">${ic('dl')}${t('download')}</button>`)},
 cols(){const st=DIALOGS._c||={l:S.doc.cols.map(c=>({id:c.id,on:true,name:c.name}))};dlg(t('cols_h'),`<label class="ck"><input type="checkbox" id="callx"${st.l.every(x=>x.on)?' checked':''}>${t('all')}</label><ul class="clist">${st.l.map((x,i)=>`<li><input type="checkbox" id="cx${i}" data-cx="${i}"${x.on?' checked':''}><label for="cx${i}">${esc(x.name)}</label><button class="ic sm" data-cup="${i}" aria-label="${t('up')} ${esc(x.name)}"${i?'':' disabled'}>${ic('up')}</button><button class="ic sm" data-cdn="${i}" aria-label="${t('dn')} ${esc(x.name)}"${i<st.l.length-1?'':' disabled'}>${ic('down')}</button></li>`).join('')}</ul>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="colsok"${st.l.some(x=>x.on)?'':' disabled'}>${t('apply')}</button>`)},
 reshape(){
  const d=S.doc,P=profile(d),st=DIALOGS._rs||=(()=>{const g=turnGuess(d),few=c=>{const p=P.get(c.id);return p.uniq>1&&p.uniq<=60&&!/^(id|thid|email|phone|name)$/.test(p.kind||'')},cat=d.cols.filter(few).sort((a,b)=>P.get(a.id).uniq-P.get(b.id).uniq);
    const k=(d.cols.find(c=>few(c)&&[...P.get(c.id).vals.keys()].slice(0,12).every(x=>isMonName(x)||isYearName(x)))||cat[0]||d.cols[0]).id,v=(d.cols[d.cols.findIndex(c=>c.id===k)+1]||d.cols.find(c=>c.id!==k&&isMeasure(P.get(c.id)))||d.cols.filter(c=>c.id!==k).pop()||d.cols[0]).id;
    return {dir:'u',turn:new Set(g.turn),kn:t('rs_'+g.kind),vn:t('rs_value'),bl:false,k,v,agg:'all'}})();
  const seg=`<div class="seg" role="group" aria-label="${t('rs_dir')}">${['u','p'].map(x=>`<button data-rsd="${x}" aria-pressed="${st.dir===x}">${t('rs_'+x)}</button>`).join('')}</div>`;
  const sample=o=>{const x=run({...d,rows:d.rows.slice(0,60)},o),cs=x.cols.slice(0,8);return `<div><p class="p">${t('rs_ex')}</p><div class="prev rsx"><table><tr class="h">${cs.map(c=>`<td${o.op==='unpivot'&&c.id>=d.nc?` id="rs_h${c.id-d.nc}"`:''}>${esc(cut(c.name,28))}</td>`).join('')}</tr>${x.rows.slice(0,6).map(r=>`<tr>${cs.map(c=>`<td>${esc(cut(showIn(r.v[c.id]??'',c).replace(/\n/g,' '),28))}</td>`).join('')}</tr>`).join('')}</table></div></div>`};
  let body,op,ok,eff,cls='',more='';
  if(st.dir==='u'){
    const turn=d.cols.filter(c=>st.turn.has(c.id)),keep=d.cols.filter(c=>!st.turn.has(c.id)).map(c=>c.id);let n=0,none=0;
    for(const r of d.rows){let k=0;for(const c of turn)if(st.bl||!blank(r.v[c.id]))k++;n+=k;if(!k)none++}
    op={op:'unpivot',cols:keep,names:[st.kn,st.vn],...(st.bl?{blanks:'keep'}:{})};ok=turn.length>=2&&n>0&&n<1048576;
    body=`<div><p class="p">${t('rs_turn')}</p><ul class="clist">${d.cols.map(c=>`<li><input type="checkbox" id="rt${c.id}" data-rt="${c.id}"${st.turn.has(c.id)?' checked':''}><label for="rt${c.id}">${esc(c.name)}</label></li>`).join('')}</ul></div><div class="g2"><label class="f">${t('rs_kn')}<input type="text" id="rs_kn" value="${esc(st.kn)}" autocomplete="off"></label><label class="f">${t('rs_vn')}<input type="text" id="rs_vn" value="${esc(st.vn)}" autocomplete="off"></label></div><label class="ck"><input type="checkbox" id="rs_bl"${st.bl?' checked':''}>${t('rs_blank')}</label>`;
    if(d.cols.length<2){eff=t('rs_few');cls='no'}else if(turn.length<2){eff=t('rs_need2');cls='no'}else if(!n){eff=t('noEffect');cls='no'}else if(n>=1048576){eff=t('rs_big');cls='bad'}else{eff=`<b>${t('rs_eff',d.rows.length,d.cols.length,n,keep.length+2)}</b>`;if(none)more=`<p class="p">${t('rs_none',none)}</p>`}
  }else{
    op={op:'pivot',cols:[st.k],val:st.v,agg:st.agg,blank:t('blankv')};const pl=pivotPlan(d,op),pick=(id,v)=>`<select id="${id}">${d.cols.map(c=>`<option value="${c.id}"${c.id===v?' selected':''}>${esc(c.name)}</option>`).join('')}</select>`;
    ok=d.cols.length>=2&&st.k!==st.v&&pl.names.length>0&&pl.names.length<=PIVOT_MAX;
    body=`<div class="g2"><label class="f">${t('rs_namecol')}${pick('rs_k',st.k)}</label><label class="f">${t('rs_valcol')}${pick('rs_v',st.v)}</label></div>${ok&&pl.clash?`<label class="f">${t('rs_agg')}<select id="rs_agg">${['all','first','last','count'].map(x=>`<option value="${x}"${x===st.agg?' selected':''}>${t('o_agg_'+x)}</option>`).join('')}</select></label>`:''}`;
    if(d.cols.length<2){eff=t('rs_few');cls='no'}else if(st.k===st.v){eff=t('rs_same');cls='bad'}else if(pl.names.length>PIVOT_MAX){eff=t('rs_many',pl.names.length);cls='bad'}else if(!pl.names.length){eff=t('noEffect');cls='no'}else{eff=`<b>${t('rs_eff',d.rows.length,d.cols.length,pl.rows,d.cols.length-2+pl.names.length)}</b>`;if(pl.clash)more=`<p class="p">${t('rs_clash',pl.clash)}</p>`}
  }
  st.op=ok?op:null;
  dlg(t(st.dir==='u'?'l_unpivot':'l_pivot'),`${seg}${body}<div><p class="eff ${cls}">${eff}</p>${more}</div>${ok?sample(op):''}`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="rsok"${ok?'':' disabled'}>${t('apply')}</button>`)},
 append(){S.want='append';$('#file2').click()},
 lookup(){S.want='lookup';$('#file2').click()},
 appendUI(files){const st=DIALOGS._a={files,src:files.length>1,to:files.map(f=>{const have=new Set(f.cols.map(c=>norm(c.name))),taken=new Set(S.doc.cols.filter(c=>have.has(norm(c.name))).map(c=>c.id)),key=new Set(S.doc.cols.map(c=>norm(c.name))),P=profile(f),m=new Map();for(const c of f.cols)if(!key.has(norm(c.name))&&P.get(c.id).filled){const g=c.auto?null:guessCol(c.name,S.doc,taken,P.get(c.id).kind||HKIND(c.name));m.set(c.id,g);if(g!=null)taken.add(g)}return m})};const draw=()=>{const key=new Set(S.doc.cols.map(c=>norm(c.name)));dlg(t('app_h'),files.map((f,fi)=>{const m=f.cols.filter(c=>key.has(norm(c.name))),n=f.cols.filter(c=>!key.has(norm(c.name)));return `<div class="sg"><b>${esc(f.file)}</b><span class="p">${t('u_rows',f.rows.length)} ${t('app_match',m.length)}</span>${n.some(c=>st.to[fi].has(c.id))?`<span class="p">${t('app_diff')}</span>${n.filter(c=>st.to[fi].has(c.id)).map(c=>`<div class="mr"><div><b>${esc(c.name)}</b></div><select data-at="${fi},${c.id}" aria-label="${esc(c.name)}"><option value="">${t('app_to')}</option>${S.doc.cols.filter(x=>!m.some(k=>norm(k.name)===norm(x.name))).map(x=>`<option value="${x.id}"${st.to[fi].get(c.id)===x.id?' selected':''}>${esc(x.name)}</option>`).join('')}</select></div>`).join('')}`:''}</div>`}).join('')+`<label class="ck"><input type="checkbox" id="asrc"${st.src?' checked':''}>${t('app_src')}</label>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="appok">${t('app_go',files.reduce((a,f)=>a+f.rows.length,0))}</button>`)};draw()},
 lookupUI(f){
  const key=(d,w)=>d.cols.find(c=>profile(d).get(c.id).kind===w);
  const st=DIALOGS._l=f?{f,mine:(key(S.doc,'id')||S.doc.cols[0]).id,theirs:(key(f,'id')||f.cols[0]).id,bring:null}:DIALOGS._l;f=st.f;
  if(!st.bring){const same1=S.doc.cols.map(c=>[c,f.cols.find(x=>norm(x.name)===norm(c.name))]).find(x=>x[1]&&profile(S.doc).get(x[0].id).uniq>1);if(same1&&!key(f,'id')){st.mine=same1[0].id;st.theirs=same1[1].id}const have=new Set(S.doc.cols.map(c=>norm(c.name)));st.bring=new Set(f.cols.filter(c=>c.id!==st.theirs&&!have.has(norm(c.name))).map(c=>c.id))}
  const seen=new Set(),dup=new Set();for(const r of f.rows){const k=matchKey(r.v[st.theirs]??'');if(k==='')continue;if(seen.has(k))dup.add(k);seen.add(k)}
  const hit=S.doc.rows.filter(r=>seen.has(matchKey(r.v[st.mine]??''))).length,pick=(id,d,v)=>`<select id="${id}">${d.cols.map(c=>`<option value="${c.id}"${c.id===v?' selected':''}>${esc(c.name)}</option>`).join('')}</select>`;
  dlg(t('lk_h',f.file),`<div class="g2"><label class="f">${t('lk_mine')}${pick('lk_m',S.doc,st.mine)}</label><label class="f">${t('lk_theirs',cut(f.file,24))}${pick('lk_t',f,st.theirs)}</label></div><p class="eff"><b>${t('lk_match',hit,S.doc.rows.length)}</b></p>${dup.size?`<p class="p">${t('lk_dup',dup.size)}</p>`:''}<div><p class="p">${t('lk_bring')}</p><ul class="clist">${f.cols.filter(c=>c.id!==st.theirs).map(c=>`<li><input type="checkbox" id="lb${c.id}" data-lb="${c.id}"${st.bring.has(c.id)?' checked':''}><label for="lb${c.id}">${esc(c.name)}</label></li>`).join('')}</ul></div>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="lkok"${hit&&st.bring.size?'':' disabled'}>${t('lk_go')}</button>`)},
 fresh(files){DIALOGS._f=files;dlg(t('new_h'),`<p>${t('new_p')}</p>`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn" data-a="newadd">${t('new_add')}</button><button class="btn pri" data-a="newopen">${t('new_open')}</button>`)},
 decrypt(){dlg(t('dec'),`<form id="decform">${pwIn('dpw','pw','')}</form><p class="eff no" id="dm"></p>${pwShow()}`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="decok">${t('dec')}</button>`);$('#dpw').focus()},
 rekey(){dlg(t('rekey'),`<form id="rkform" class="form">${pwIn('rk0','pw_old','')}${pwIn('rk1','pw_new','')}${pwIn('rk2','pw_new2','')}<button hidden></button></form><p class="eff no" id="dm">${t('pw_hint')}</p>${pwShow()}`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="rkok">${t('rekey')}</button>`);$('#rk0').focus()},
 match(r,ask,as){
  const st=DIALOGS._m={r,as,pick:new Map()},taken=new Set([...as.values(),...S.doc.cols.filter(c=>r.ops.some(o=>needs(o).includes(c.name))).map(c=>c.id)]);
  for(const n of ask.keys())if(!as.has(n)){const g=guessCol(n,S.doc,taken);st.pick.set(n,g);if(g!=null)taken.add(g)}
  dlg(t('mt_h'),`<p class="p">${t('mt_p',r.name)}</p>${[...st.pick].map(([n,g],i)=>`<div class="mr"><div><b>${esc(n)}</b><small>${esc(ask.get(n).slice(0,3).join(', '))}</small></div><select data-mt="${i}" aria-label="${esc(n)}"><option value="">${t('mt_skip')}</option>${S.doc.cols.filter(c=>![...as.values()].includes(c.id)).map(c=>`<option value="${c.id}"${c.id===g?' selected':''}>${esc(c.name)}</option>`).join('')}</select></div>`).join('')}`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="mtok">${t('rec_run')}</button>`)},
 runpw(r,as){DIALOGS._r=r;DIALOGS._as=as;dlg(r.name,`<p>${t('pw_run')}</p><form id="rpform" class="form">${pwIn('rp1','pw','')}${pwIn('rp2','pw2','')}<button hidden></button></form><p class="eff no" id="dm">${t('pw_hint')}</p>${pwShow()}`,`<button class="btn" data-a="dx">${t('cancel')}</button><button class="btn pri" data-a="rpok">${t('rec_run')}</button>`);$('#rp1').focus()},
 menu(){dlg('Data Cleaner '+VERSION,`<div class="tl"><button data-a="open">${ic('open')}${t('open')}</button><button data-a="theme">${ic('sun')}${t('theme')}</button></div><div>${langSeg()}</div><p class="home">${homeLink()}</p>`,'')}
};

/* ---------- files ---------- */
const readBuf=f=>f.arrayBuffer?f.arrayBuffer():new Promise((y,n)=>{const r=new FileReader();r.onload=()=>y(r.result);r.onerror=n;r.readAsArrayBuffer(f)});
async function busy(f){$('#loadt').textContent=t('reading');$('#load').hidden=false;await new Promise(r=>setTimeout(r,30));try{return await f()}finally{$('#load').hidden=true}}
function fail(e){const m=String(e?.message||e),f=cut(String(e?.file||''),40),x=/password|encrypt/i.test(m)?t('passFail'):m==='empty'?t('emptyFail'):m==='format'?t('notTable',f):t('readFail',f),b=$('#dzmsg');if(b&&!S.doc){b.textContent=x;b.hidden=false}else toast(x)}
const bestSheet=b=>pickSheet(b);
const setWords=()=>{build.colWord=t('colWord');build.words={group:t('grpName'),span:t('spanW'),min:t('unitMin'),year:t('unitYear')}};
async function openFiles(fl){
  const files=[...fl].filter(f=>f);if(!files.length)return;
  if(S.doc&&!S.sample&&S.at!==S.saved)return DIALOGS.fresh(files);
  await startWith(files);
}
async function startWith(files){
  await busy(async()=>{try{const b=readBook(await readBuf(files[0]),files[0].name);loadBook(b,files[0].name)}catch(e){e.file=files[0].name;return fail(e)}});
  if(files.length>1&&S.doc)await addFiles(files.slice(1));
}
function parseOther(buf,name){const b=readBook(buf,name),g=b.sheets[bestSheet(b)].grid();if(!g.aoa.some(r=>r.some(v=>!blank(v))))throw new Error('empty');setWords();const d=buildTable(g,mainTable(g));d.file=name;return d}
async function addFiles(files){const out=[];await busy(async()=>{for(const f of files)try{out.push(parseOther(await readBuf(f),f.name))}catch(e){e.file=f.name;fail(e)}});if(out.length)DIALOGS.appendUI(out)}
function loadBook(b,name,sheet,head,from,tb){
  setWords();const si=sheet??bestSheet(b),g=b.sheets[si].grid();if(!g.aoa.some(r=>r.some(v=>!blank(v))))throw new Error('empty');
  mainTable(g);const auto=head==null,tabs=g.tables||[],T=auto?tabs.find(x=>x.main):tb,h=head??T?.head??0,f=from??T?.from??h+1,doc=build(g,h,f,T||{});
  Object.assign(S,{book:b,name,sheet:si,head:h,from:f,table:T?.r0!=null?tabs.findIndex(x=>x.r0===T.r0&&x.c0===T.c0):-1,depth:T?.depth||1,sample:!!b.sample,hist:[{doc,label:['opened',b.sample?t('sampleNote'):name],ops:[]}],at:0,saved:0,doc,orig:new Map(doc.rows.map(r=>[r.id,r.v])),pw:'',pw2:'',tab:'clean',col:null,tool:null,pv:null,view:null,open:null,q:'',pick:new Set(),cur:null,ticks:{},mask:{},widths:{},changed:false,out:undefined,notes:[],why:new Map(),seen:new Set()});
  S.hist[0].label=['opened',null,b.sample?t('sampleNote'):name];
  if(auto){const vs=b.sheets.filter(x=>!x.hidden).length,n=[];if(b.sheets.length>1)n.push(t('sheetNote',b.sheets[si].name,Math.max(vs,1)));
    if(T?.form)n.push(t('formNote'));else if(tabs.length>1)n.push(t('tabNote',tabs.length));
    if(h<0)n.push(t('noHeadNote'));else if(T?.depth>1)n.push(t('headNote2',h+1,h+T.depth));else if(h>0)n.push(t('headNote',h+1));
    if(n.length)S.notes.push({text:n.join(L==='th'?' ':'. '),a:'setup'})}
  
  if(b.enc==='TIS-620')S.notes.push({text:t('encNote')});if(doc.rows.some(r=>doc.cols.some(c=>isEnc(r.v[c.id]))))S.notes.push({text:t('noteEnc'),a:'decrypt',l:'dec'});
  document.body.classList.add('has');$('#start').hidden=true;$('#app').hidden=false;$('#app').dataset.mv='panel';S.bm='after';S.pm='both';analyse();renderAll();$('#grid').scrollTop=0;$('#grid').scrollLeft=0;
}
function loadText(s,name){const d=s.includes('\t')?'\t':sniff(s),aoa=parseCSV(s,d);if(!aoa.length)return;const g={aoa,text:true};loadBook({name,enc:'',sheets:[{name:'',grid:()=>g}]},name)}
/* Invented people. example.com cannot receive mail. */
/* One sheet that gives every tool something to do: months across columns to turn into rows, an age
   with a digit too many, and a title and an age that still pick people out once the names are covered. */
function sampleBook(){
  const h=t('smp'),rows=[[h[0]],[],h.slice(1),
  ['00412','นางสาวพิมพ์ชนก  ใจดี','pimchanok@example.com','081-234-5678','03/02/2567','ฝ่ายขาย','85','1 hour 7 mins','','พนักงาน',29,6,4,8],
  ['00587','นายธนกร แสงทอง ','thanakorn@example.com','0912345678','2024-02-11','ฝ่ายบัญชี','92','58 mins','ติดต่อ thanakorn.s@example.com','หัวหน้างาน',41,3,5,2],
  ['01033','Anna Miller','anna.m@example.com','+66 89 555 0192','15/03/2024','ฝ่ายขาย','78','1 hour 2 mins','Call 081-555-0134 after 5 pm','พนักงาน',29,8,'',6],
  ['01188','นางมาลี  ศรีสุข','malee.s@example.con','02-123-4567','21 มี.ค. 2567','ฝ่าย ขาย','1,090','45 mins','-','ผู้จัดการ',52,2,3,4],
  ['00412','นางสาวพิมพ์ชนก  ใจดี','pimchanok@example.com','081-234-5678','03/02/2567','ฝ่ายขาย','85','1 hour 7 mins','','พนักงาน',29,6,4,8],
  ['','','','','','','','','','','','','',''],
  ['02045','นายกิตติ ลํ้าเลิศ','kitti.l@example.com','812345679','๐๕/๐๔/๒๕๖๗','ฝ่ายผลิต','88','50 mins','N/A','พนักงาน',35,5,6,7],
  ['02101','David Chen','d.chen@example.com','062 777 1234','16/04/2024','IT','71','1 hour 15 mins','','พนักงาน',31,9,7,10],
  ['02377','นางสาวอรทัย  มั่นคง','orathai@example','0898765432','22/04/2024','it','95','1 hour','ไม่มี','พนักงาน',27,4,4,5],
  ['02398','นายวีระ บุญมา','weera.b@example.com','089-876-543','30/4/2567','ฝ่ายบัญชี','66','52 mins','','พนักงาน',344,7,2,3],
  ['02544','นางสาวเเพรวา งามตา','praewa@example.com','0861112233','2024-05-14','ฝ่ายบัญชึ','83','1 hour 3 mins','','พนักงาน',33,1,6,4],
  ['02610','นายสมศักดิ์ ใจกล้า','somsak@example.com','083-222-3344','20/05/2024','ฝ่ายผลิต','90','49 mins','#N/A','หัวหน้างาน',46,5,5,9],
  ['02377','นางสาวอรทัย มั่นคง','orathai@example.com','0898765432','28/05/2024','IT','97','55 mins','','พนักงาน',27,3,8,6],
  ['02733','Grace Lee','grace.lee@example.com','0954445566','3 มิถุนายน 2567','ฝ่ายขาย','74','1 hour 10 mins','','พนักงาน',38,6,5,7],
  [L==='th'?'รวม':'Total','','','','','','2,104','','','','',65,59,79]];
  const g={aoa:rows};return {name:'sample',sample:true,enc:'',sheets:[{name:'',grid:()=>g}]};
}
async function put(filename,data){
  if(dl){await dl.save({filename,data});return true}
  if(window.claude?.use)throw new Error(t('noDl'));
  const u=URL.createObjectURL(new Blob([data],{type:/csv$/.test(filename)?'text/csv;charset=utf-8':/json$/.test(filename)?'application/json':'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})),a=document.createElement('a');a.href=u;a.download=filename;document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(u),20000);return true;
}
async function save(){
  const k=S.fmt||'xlsx',n=(($('#outn')?.value||base()+'-clean').replace(/\.(xlsx|csv)$/i,'').replace(/[\\/:*?"<>|]/g,'-').trim()||'sheet')+'.'+k;
  const log=k==='xlsx'&&S.log&&S.at?[['#',t('steps_h'),''],...S.hist.slice(0,S.at+1).map((h,i)=>[i,labelOf(h.label),i?statOf(S.hist[i-1].doc,h.doc):''])]:null;
  try{await put(n,k==='xlsx'?bookOf(S.doc,log,S.book?.sheets[S.sheet]?.name):'﻿'+csvOf(S.doc));S.saved=S.at;dx();toast(t('saved',n))}catch(e){toast(e?.code==='declined'?t('dlCancel'):String(e?.message||e?.code||e))}
}
async function copyX(){const text=csvOf(S.doc,'\t'),html=htmlOf(S.doc);try{if(globalThis.ClipboardItem)await navigator.clipboard.write([new ClipboardItem({'text/plain':new Blob([text],{type:'text/plain'}),'text/html':new Blob([html],{type:'text/html'})})]);else await navigator.clipboard.writeText(text);toast(t('copied',S.doc.rows.length))}catch(e){try{await navigator.clipboard.writeText(text);toast(t('copied',S.doc.rows.length))}catch(e2){toast(t('copyFail'))}}}

/* ---------- start ---------- */
const homeLink=()=>`<a class="home" href="${HOME}" target="_blank" rel="noopener">${t('latest')}</a>`;
function renderStart(){
  document.documentElement.lang=L;const h=t('smp');$('#app').hidden=true;const s=$('#start');s.hidden=false;
  s.innerHTML=`<div class="sbar"><span class="mark">${MARK}<span>Data Cleaner <small>${VERSION} ${homeLink()}</small></span></span><span style="display:flex;gap:8px;align-items:center">${langSeg()}<button class="ic" data-a="theme" title="${t('theme')}" aria-label="${t('theme')}">${ic('sun')}</button><button class="btn" data-a="install"${S.canInstall?'':' hidden'}>${t('install')}</button></span></div>
  <div class="sbody"><div><h1>${t('start_h')}</h1><p class="lead">${t('start_p')}</p><div class="dz"><span class="big">${t('drop')}</span><div class="row"><button class="btn pri" data-a="open">${t('choose')}</button><button class="btn" data-a="sample">${t('sample')}</button></div><small class="pst">${t('paste')}</small><p class="dzm" id="dzmsg" role="alert" hidden></p></div><p class="safe">${ic('lock')}${t('tag')}</p></div>
  <figure class="proof" aria-label="${t('proof')}"><table><thead><tr><th>${esc(h[2])}</th><th>${esc(h[5])}</th><th>${esc(h[6])}</th></tr></thead><tbody>
  <tr><td>${esc('พิมพ์ชนก ใจดี')}</td><td><del>03/02/2567</del><ins>03/02/2024</ins></td><td>ฝ่ายขาย</td></tr>
  <tr><td><del>${vis(' ธนกร  แสงทอง')}</del><ins>ธนกร แสงทอง</ins></td><td><del>2024-02-11</del><ins>11/02/2024</ins></td><td>ฝ่ายบัญชี</td></tr>
  <tr class="g"><td>พิมพ์ชนก ใจดี</td><td>03/02/2567</td><td>ฝ่ายขาย</td></tr>
  <tr><td><del>${vis('มาลี  ศรีสุข')}</del><ins>มาลี ศรีสุข</ins></td><td><del>21 มี.ค. 2567</del><ins>21/03/2024</ins></td><td><del>ฝ่าย ขาย</del><ins>ฝ่ายขาย</ins></td></tr>
  <tr><td>Anna Miller</td><td>15/03/2024</td><td>ฝ่ายขาย</td></tr></tbody></table></figure></div>`;
}

/* ---------- events ---------- */
function pickCol(id){if(!col(id))return;const same0=S.col===id&&!S.tool;clearPv();S.col=same0?null:id;S.tool=null;S.tab='clean';S.allVals=false;S.cur=null;const g=$('#grid'),x=g.scrollLeft,y=g.scrollTop;renderAll();g.scrollLeft=x;g.scrollTop=y;if(innerWidth<=860&&S.col!=null)mv('panel')}
function mv(m){$('#app').dataset.mv=m;renderTabs();if(m==='sheet'){renderGrid();const p=S.pv,c=p&&(viewCols().find(c=>p.touch.has(c.id))||viewCols().find(c=>p.add.has(c.id)));if(c)showCol(c.id)}}
const A={
 undo,redo,open(){dx();$('#file').click()},sample(){loadBook(sampleBook(),'sample')},menu(){DIALOGS.menu()},
 theme(){const d=document.documentElement,cur=TH||(d.dataset.theme==='dark'||d.dataset.theme==='light'?d.dataset.theme:matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light');TH=cur==='dark'?'light':'dark';LSset('ss-theme',TH);applyTheme()},
 setup(){DIALOGS._s=null;DIALOGS.setup()},setupok(){if(S.at&&S.at!==S.saved)return DIALOGS.reset();A.resetgo()},resetgo(){const s=DIALOGS._s;if(!s)return dx();dx();try{const g=S.book.sheets[s.sheet].grid();mainTable(g);const x=g.tables?.[s.table];loadBook(S.book,S.name,s.sheet,s.head,s.from,{...(x||{}),head:s.head,from:s.from,depth:s.head<0?1:s.depth})}catch(e){fail(e)}},
 dl(){DIALOGS.dl()},dx,save,copyx:copyX,go_clean(){dx();clearPv();S.tab='clean';S.col=null;S.tool=null;renderAll();mv('panel')},go_mask(){dx();clearPv();S.tab='mask';renderAll();mv('panel')},
 fixall:fixAll,seeall(){if(S.pv?.ticked){clearPv();return renderAll()}const l=tickedOps();clearPv();S.tab='clean';S.col=null;S.tool=null;setPv(l.map(i=>i.op),fixLabel(l),{ticked:true});renderAll();$('#grid').scrollTop=0;if(innerWidth<=860)mv('sheet')},whole(){clearPv();S.col=null;S.tool=null;renderAll()},untool(){clearPv();S.tool=null;renderAll()},
 apply(){const ops=toolOps();if(ops){const k=S.tool,n=S.col==null?t('allCols'):col(S.col).name;S.tool=null;commit(ops,['t_'+k,n])}},
 pvok(){const p=S.pv;if(!p)return;if(p.issue)S.seen.add(p.issue);S.tool=null;commit(p.ops,p.label)},pvno(){if(S.pv?.issue)S.seen.add(S.pv.issue);if(S.pv?.mask)S.mask={};S.tool=null;clearPv();renderAll()},pvall(){S.pv.all=!S.pv.all;renderGrid();$('#grid').scrollTop=0},
 vno(){clearPv();renderAll()},nextask(){const i=nextAsk()[0];if(i&&S.open!==i.key)seeIssue(i.key)},vedit(){const V=S.view;if(!V)return;for(let i=0;i<S.list.length;i++){const j=viewCols().findIndex(c=>V.test(S.list[i],c.id));if(j>=0){setCur(i,j);return editCell()}}},vrm(){const r=S.view.rows.map(x=>x.id);commit([{op:'delrows',rows:r}],['l_delrows'])},vkeep(){const r=S.view.rows.map(x=>x.id);commit([{op:'delrows',rows:r,keep:true}],['l_keeprows'])},
 delsel(){commit([{op:'delrows',rows:[...S.pick]}],['l_delrows'])},keepsel(){commit([{op:'delrows',rows:[...S.pick],keep:true}],['l_keeprows'])},unpick(){S.pick=new Set();drawRows(true);renderBar()},
 chg(){S.changed=!S.changed;S.cur=null;renderGrid();$('#grid').scrollTop=0},
 sortA(){commit([{op:'sort',cols:[S.col],dir:'asc'}],['l_sort',col(S.col).name])},sortZ(){commit([{op:'sort',cols:[S.col],dir:'desc'}],['l_sort',col(S.col).name])},
 left(){shift(-1)},right(){shift(1)},dropCol(){const n=col(S.col).name;commit([{op:'drop',cols:[S.col]}],['l_drop',n])},
 morevals(){S.allVals=true;renderPanel()},
 isscol(b){const id=+b.dataset.id;clearPv();S.col=id;S.tab='clean';S.tool=null;if(b.dataset.tool)openTool(b.dataset.tool);else renderAll()},
 suggest(){const P=profile(S.doc);for(const c of S.doc.cols){const m=suggest(P.get(c.id));if(P.get(c.id).kind)S.mask[c.id]=m}previewMask();renderAll()},unmask(){S.mask={};clearPv();renderAll()},applymask:applyMask,
 recload(){$('#file3').click()},
 colsok(){const st=DIALOGS._c;dx();commit([{op:'order',cols:st.l.filter(x=>x.on).map(x=>x.id)}],['l_order'])},
 appok(){const st=DIALOGS._a;dx();commit([{op:'append',files:st.files.map((f,i)=>({...f,cols:f.cols.map(c=>{const g=st.to[i].get(c.id),x=g!=null&&col(g);return x?{...c,name:x.name}:c})})),source:st.src?t('srcName'):'',self:S.sample?t('sampleNote'):S.name}],['t_append'])&&S.doc.rows.forEach(r=>{if(!S.orig.has(r.id))S.orig.set(r.id,r.v)})},
 rsok(){const o=DIALOGS._rs?.op;if(!o)return;dx();commit([o],[o.op==='unpivot'?'l_unpivot':'l_pivot'])},
 seeout(){const o=outNow();if(!o)return;if(S.pv?.mask){const m=rowMap(S.doc);S.pv.list=o.rows.map(r=>m.get(r.id)).filter(Boolean);S.pv.all=false;renderGrid()}else{clearPv();S.bm='after';S.view={label:t('out_h'),rows:o.rows,test:(r,c)=>o.cols.includes(c)};renderAll()}$('#grid').scrollTop=0;if(o.cols.length)showCol(o.cols[0]);if(innerWidth<=860)mv('sheet')},
 lkok(){const st=DIALOGS._l;dx();commit([{op:'lookup',other:st.f,mine:st.mine,theirs:st.theirs,bring:[...st.bring]}],['t_lookup'])},
 newopen(){dx();startWith(DIALOGS._f)},newadd(){dx();addFiles(DIALOGS._f)},
 editc(){editCell()},samev(){const r=S.list[S.cur.i],c=viewCols()[S.cur.j],k=exact(r.v[c.id]??'');S.cur=null;seeValue(c.id,k,cut(k,40)||t('blankv'))},
 install(){S.install?.()},
 decrypt(){DIALOGS.decrypt()},rekey(){DIALOGS.rekey()},
 async decok(){const p=$('#dpw').value;if(!p)return $('#dpw').focus();const r=await swapCodes(p);if(r==='pw_wrong'){dmsg('pw_wrong');$('#dpw').select()}},
 async rkok(){const o=$('#rk0').value,a=$('#rk1').value,b=$('#rk2').value,m=pwBad(a,b)||(a===o?'pw_same':'');if(!o)return $('#rk0').focus();if(m)return dmsg(m);const r=await swapCodes(o,a);if(r==='pw_wrong'){dmsg('pw_wrong');$('#rk0').select()}},
 rpok(){const a=$('#rp1').value,m=pwBad(a,$('#rp2').value);if(m)return dmsg(m);const r=DIALOGS._r;dx();runRecipe(r,a,DIALOGS._as)},mtok(){const st=DIALOGS._m,as=new Map(st.as);dx();for(const [n,id] of st.pick)if(id!=null&&![...as.values()].includes(id))as.set(n,id);runRecipe(st.r,undefined,as)}
};
const dmsg=k=>{const e=$('#dm');e.textContent=t(k);e.className='eff bad'};
function shift(d){const cs=S.doc.cols.map(c=>c.id),i=cs.indexOf(S.col),j=i+d;if(j<0||j>=cs.length)return;[cs[i],cs[j]]=[cs[j],cs[i]];const n=col(S.col).name;commit([{op:'order',cols:cs}],['l_order',n]);showCol(S.col)}
document.addEventListener('click',e=>{
  const x=e.target;
  if(x===D)return dx();
  const b=x.closest('button,[data-ix],[data-j],[data-sh]');if(!b)return;const d=b.dataset;
  if(d.a)return A[d.a]?.(b,e);
  if(d.lang){L=d.lang;LSset('ss-lang',L);if(D.open)dx();if(S.sample&&S.at===0)return loadBook(sampleBook(),'sample');return renderAll()}
  if(d.ba)return setMode(d.ba);
  if(d.rsd){DIALOGS._rs.dir=d.rsd;return rsDraw()}
  if(d.mm){const c=col(S.col),ns=numStats(S.doc,c.id),n=d.mm==='lo'?ns.min:ns.max,on=S.view?.val==='#'+d.mm&&S.view.colId===c.id;S.bm='after';clearPv();if(!on)S.view={val:'#'+d.mm,colId:c.id,label:`${c.name} ${t(d.mm,showIn(n,c))}`,rows:S.doc.rows.filter(r=>numOf(r.v[c.id])===n),test:(r,k)=>k===c.id};renderAll();$('#grid').scrollTop=0;if(innerWidth<=860&&S.view)mv('sheet');return}
  if(d.tab){clearPv();S.tab=d.tab;if(d.tab==='clean'){S.tool=null}if(d.tab==='mask')previewMask();renderAll();return}
  if(d.nav){if(d.nav==='table')return mv('sheet');if(S.tab!==d.nav){clearPv();S.tab=d.nav;S.tool=null;if(d.nav==='mask')previewMask();renderAll()}return mv('panel')}
  if(d.all){const l=S.issues.filter(i=>i.op&&i.sev===d.all&&i.id!=='hid'),on=!l.every(ticked);l.forEach(i=>S.ticks[i.key]=on);if(S.pv?.ticked){const k=tickedOps();S.pv=null;if(k.length)setPv(k.map(i=>i.op),fixLabel(k),{ticked:true});renderGrid()}return renderPanel()}
  if(d.see)return seeIssue(d.see);
  if(d.tool)return openTool(d.tool);
  if(d.col!=null)return pickCol(+d.col);
  if(d.val!=null||d.vi!=null){const p=profile(S.doc).get(S.col),k=d.val!=null?'':[...p.vals].sort((m,n)=>n[1]-m[1])[+d.vi][0];seeValue(S.col,k,cut(k,40)||t('blankv'));if(innerWidth<=860&&S.view)mv('sheet');return}
  if(d.vr!=null){const k=[...profile(S.doc).get(S.col).vals].sort((m,n)=>n[1]-m[1])[+d.vr][0];return openTool('repl',{find:k,rep:'',mc:true,whole:true})}
  if(d.go!=null)return goTo(+d.go);
  if(d.rec!=null)return runRecipe(recs()[+d.rec]);
  /* A steps file is marked app:'sheet-scrub', the tool's first name, kept so steps pass between copies of before and after the rename. */
  if(d.recdl!=null){const r=recs()[+d.recdl];return put(r.name+'.steps.json',JSON.stringify({app:'sheet-scrub',...r},null,1))}
  if(d.recdel!=null){const r=recs();r.splice(+d.recdel,1);LSset('ss-recipes',JSON.stringify(r));return renderPanel()}
  if(d.nx!=null){S.notes.splice(+d.nx,1);return renderBar()}
  if(d.cup!=null||d.cdn!=null){const l=DIALOGS._c.l,i=+(d.cup??d.cdn),j=d.cup!=null?i-1:i+1;[l[i],l[j]]=[l[j],l[i]];const y=$('.bd').scrollTop;DIALOGS.cols();$('.bd').scrollTop=y;return}
  if(d.sh!=null){const s=DIALOGS._s;s.head=+d.sh;if(s.head!==S.book.sheets[s.sheet].grid().tables?.[s.table]?.head)s.depth=1;s.from=s.head+s.depth;const y=$('.prev').scrollTop;DIALOGS.setup();$('.prev').scrollTop=y;return}
  if(d.ix!=null){if(!canEdit())return;const i=+d.ix,r=S.list[i];if(e.shiftKey&&S.lastPick!=null){const [p,q]=[S.lastPick,i].sort((m,n)=>m-n);for(let k=p;k<=q;k++)S.pick.add(S.list[k].id)}else{S.pick.has(r.id)?S.pick.delete(r.id):S.pick.add(r.id);S.lastPick=i}drawRows(true);renderBar();return}
  if(d.j!=null&&!x.closest('input')){const i=+b.parentElement.dataset.i,j=+d.j;if(!S.cur||S.cur.i!==i||S.cur.j!==j)setCur(i,j,false);$('#grid').focus({preventScroll:true});if(e.detail===2)editCell();return}
});
document.addEventListener('dblclick',e=>{const z=e.target.closest('[data-rz]');if(z){delete S.widths[+z.dataset.rz];renderGrid()}});
document.addEventListener('change',e=>{
  const x=e.target,d=x.dataset;
  if(x.id==='file'){const f=[...x.files];x.value='';openFiles(f);return}
  if(x.id==='file2'){const f=[...x.files];x.value='';if(!f.length)return;if(S.want==='lookup')busy(async()=>{try{DIALOGS.lookupUI(parseOther(await readBuf(f[0]),f[0].name))}catch(er){fail(er)}});else addFiles(f);return}
  if(x.id==='file3'){const f=x.files[0];x.value='';if(f)f.text().then(s=>{const r=JSON.parse(s);if(r.app!=='sheet-scrub'||!Array.isArray(r.ops))throw 0;const l=recs().filter(y=>y.name!==r.name);l.unshift({name:String(r.name),ops:r.ops,...(Array.isArray(r.need)?{need:r.need.map(String)}:{})});LSset('ss-recipes',JSON.stringify(l));renderPanel();toast(t('rec_saved',r.name))}).catch(()=>toast(t('rec_bad')));return}
  if(d.tick){S.ticks[d.tick]=x.checked;if(S.pv?.ticked){const l=tickedOps();S.pv=null;if(l.length)setPv(l.map(i=>i.op),fixLabel(l),{ticked:true});renderGrid()}renderPanel();$(`[data-tick="${CSS.escape(d.tick)}"]`)?.focus();return}
  if(d.o){S.o[d.o]=x.type==='checkbox'?x.checked:x.value;previewTool();if(x.tagName==='SELECT'){renderPanel();$(`[data-o="${d.o}"]`)?.focus();renderGrid()}else pvOnly();return}
  if(d.sp!=null){S.sp[+d.sp].on=x.checked;x.closest('.sg').classList.toggle('off',!x.checked);previewTool();pvOnly();return}
  if(d.mask!=null){S.mask[d.mask]=x.value;previewMask();renderPanel();$(`[data-mask="${d.mask}"]`)?.focus();renderGrid();showCol(+d.mask);return}
  if(x.id==='pwshow'){S.pwShow=x.checked;$$('.pwi').forEach(i=>i.type=S.pwShow?'text':'password');return}
  if(x.id==='cname'){const n=x.value;if(!commit([{op:'rename',cols:[S.col],name:n}],['l_rename',tidy(n)]))x.value=col(S.col).name;return}
  if(x.name==='fmt'){S.fmt=x.value;S.out=$('#outn').value;DIALOGS.dl();return}
  if(x.id==='dfmt'){DF=x.value;LSset('ss-date',DF);renderGrid();return}
  if(x.id==='wlog'){S.log=x.checked;return}
  if(x.id==='st_sheet'){const s=DIALOGS._s;s.sheet=+x.value;const g=S.book.sheets[s.sheet].grid(),m=mainTable(g);s.table=m?g.tables.indexOf(m):-1;s.head=m?.head??0;s.from=m?.from??1;s.depth=m?.depth||1;DIALOGS.setup();return}
  if(x.id==='st_table'){const s=DIALOGS._s,m=S.book.sheets[s.sheet].grid().tables[s.table=+x.value];s.head=m.head;s.from=m.from;s.depth=m.depth||1;DIALOGS.setup();return}
  if(x.id==='st_depth'){const s=DIALOGS._s;s.depth=Math.max(1,Math.min(4,+x.value||1));s.from=Math.max(s.head+s.depth,0);DIALOGS.setup();return}
  if(x.name==='sh'){const s=DIALOGS._s;s.head=+x.value;if(s.head>=0&&s.depth>1&&s.head!==S.book.sheets[s.sheet].grid().tables?.[s.table]?.head)s.depth=1;s.from=s.head+(s.head<0?1:s.depth);DIALOGS.setup();return}
  if(x.id==='st_from'){const s=DIALOGS._s;s.from=Math.max(s.head<0?0:s.head+s.depth,(+x.value||1)-1);DIALOGS.setup();return}
  if(d.cx!=null){DIALOGS._c.l[+d.cx].on=x.checked;DIALOGS.cols();$('#cx'+d.cx).focus();return}
  if(x.id==='callx'){DIALOGS._c.l.forEach(y=>y.on=x.checked);DIALOGS.cols();return}
  if(x.id==='asrc'){DIALOGS._a.src=x.checked;return}
  if(x.dataset.at){const [f,c]=x.dataset.at.split(',').map(Number),m=DIALOGS._a.to[f],v=x.value===''?null:+x.value;if(v!=null)for(const [k,g] of m)if(k!==c&&g===v){m.set(k,null);const e=$(`[data-at="${f},${k}"]`);if(e)e.value=''}m.set(c,v);return}
  if(x.dataset.mt){const m=DIALOGS._m.pick,ks=[...m.keys()],v=x.value===''?null:+x.value;if(v!=null)ks.forEach((k,i)=>{if(i!==+x.dataset.mt&&m.get(k)===v){m.set(k,null);const e=$(`[data-mt="${i}"]`);if(e)e.value=''}});m.set(ks[+x.dataset.mt],v);return}
  if(d.rt!=null){const z=DIALOGS._rs.turn;x.checked?z.add(+d.rt):z.delete(+d.rt);return rsDraw('#rt'+d.rt)}
  if(x.id==='rs_bl'){DIALOGS._rs.bl=x.checked;return rsDraw('#rs_bl')}
  if(x.id==='rs_k'||x.id==='rs_v'){DIALOGS._rs[x.id.slice(3)]=+x.value;return rsDraw('#'+x.id)}
  if(x.id==='rs_agg'){DIALOGS._rs.agg=x.value;return rsDraw('#rs_agg')}
  if(x.id==='lk_m'){DIALOGS._l.mine=+x.value;DIALOGS.lookupUI();return}
  if(x.id==='lk_t'){DIALOGS._l.theirs=+x.value;DIALOGS._l.bring.delete(+x.value);DIALOGS.lookupUI();return}
  if(d.lb!=null){const b=DIALOGS._l.bring;x.checked?b.add(+d.lb):b.delete(+d.lb);DIALOGS.lookupUI();$('#lb'+d.lb).focus();return}
});
const rsDraw=f=>{const y=$('.bd').scrollTop;DIALOGS.reshape();$('.bd').scrollTop=y;if(f)$(f)?.focus()};
function pvOnly(){renderGrid();const [h,c]=effHTML();const e=$('#eff');if(e){e.innerHTML=h;e.className='eff '+c}const a=$('[data-a=apply]');if(a)a.disabled=!S.pv}
document.addEventListener('input',e=>{
  const x=e.target,d=x.dataset;
  if(x.id==='q'){S.q=x.value;S.cur=null;later(()=>{const g=$('#grid');makeList();g.scrollTop=0;const nr=$('.nores');if(nr)nr.remove();if(!S.list.length)g.insertAdjacentHTML('beforeend',`<p class="nores">${t('noMatch')}</p>`);drawRows(true);cnt();renderFoot()});return}
  if(x.id==='pw'||x.id==='pw2'){S[x.id]=x.value;const m=pwBad(S.pw,S.pw2),e=$('#pwm');e.textContent=t(pwMsg(S.pw,S.pw2));e.classList.toggle('bad',m==='pw_weak'||(m==='pw_diff'&&!!S.pw2));$('#act [data-a=applymask]').disabled=!!m;return}if(x.id==='outn'){S.out=x.value;return}
  if(d.o&&x.tagName==='INPUT'&&x.type!=='checkbox'){S.o[d.o]=x.value;later(()=>{previewTool();pvOnly()});return}
  if(d.spt!=null){S.sp[+d.spt].to=x.value;later(()=>{previewTool();pvOnly()})}
  if(x.id==='rs_kn'||x.id==='rs_vn'){const st=DIALOGS._rs;st[x.id.slice(3)]=x.value;if(st.op?.names)st.op.names=[st.kn,st.vn];const h=$('#rs_h'+(x.id==='rs_kn'?0:1));if(h)h.textContent=cut(tidy(x.value)||(x.id==='rs_kn'?'Name':'Value'),28)}
});
document.addEventListener('submit',e=>{e.preventDefault();const fa={decform:'decok',rkform:'rkok',rpform:'rpok'}[e.target.id];if(fa)return A[fa]();if(e.target.id==='recform'){const name=$('#recname').value.trim()||base(),ops=S.hist.slice(1,S.at+1).flatMap(h=>h.ops).filter(Boolean);if(!ops.length)return toast(t('rec_none'));const orig=new Set(S.hist[0].doc.cols.map(c=>c.name)),need=[...new Set(ops.flatMap(needs))].filter(n=>orig.has(n));const l=recs().filter(r=>r.name!==name);l.unshift({name,ops,need});LSset('ss-recipes',JSON.stringify(l.slice(0,30)));renderPanel();toast(t('rec_saved',name))}});
document.addEventListener('toggle',e=>{const k=e.target.dataset?.d;if(k)S[k]=e.target.open},true);
D.addEventListener('close',()=>{DIALOGS._c=DIALOGS._rs=null});
$('#grid').addEventListener('scroll',()=>{if(S.doc)requestAnimationFrame(()=>drawRows())},{passive:true});
new ResizeObserver(()=>{if(S.doc&&!$('#app').hidden)drawRows()}).observe($('#grid'));
$('#grid').addEventListener('keydown',e=>{
  if(!S.doc||e.target!==$('#grid'))return;const k=e.key,c=S.cur,m=e.metaKey||e.ctrlKey,page=Math.max(1,Math.floor($('#grid').clientHeight/RH)-3);
  const go={ArrowDown:[1,0],ArrowUp:[-1,0],ArrowRight:[0,1],ArrowLeft:[0,-1],PageDown:[page,0],PageUp:[-page,0]}[k];
  if(go&&!m){e.preventDefault();return c?setCur(c.i+go[0],c.j+go[1]):setCur(0,0)}
  if(go&&m&&c){e.preventDefault();return setCur(go[0]>0?1e9:go[0]<0?0:c.i,go[1]>0?1e9:go[1]<0?0:c.j)}
  if(!c)return;
  if(k==='Enter'||k==='F2'){e.preventDefault();return editCell()}
  if((k==='Delete'||k==='Backspace')&&canEdit()){e.preventDefault();const r=S.list[c.i],cc=viewCols()[c.j];if(!blank(r.v[cc.id])){const y=$('#grid').scrollTop,x=$('#grid').scrollLeft;commit([{op:'cell',cols:[cc.id],row:r.id,val:''}],['l_cell',cc.name]);$('#grid').scrollTop=y;$('#grid').scrollLeft=x;setCur(c.i,c.j)}return}
  if(m&&k.toLowerCase()==='c'){const r=S.list[c.i];navigator.clipboard?.writeText(show(r.v[viewCols()[c.j].id])).catch(()=>{});return}
  if(k.length===1&&!m&&!e.altKey&&k!==' '){e.preventDefault();editCell(k)}
});
document.addEventListener('keydown',e=>{
  const m=e.metaKey||e.ctrlKey,k=e.key.toLowerCase(),typing=/INPUT|SELECT|TEXTAREA/.test(document.activeElement?.tagName)&&document.activeElement.type!=='checkbox'&&document.activeElement.type!=='radio';
  if(e.key==='Escape'&&!D.open&&S.doc){if(S.pick.size)return A.unpick();if(S.pv||S.view||S.tool){if(S.pv?.mask)return;S.tool=null;clearPv();return renderAll()}if(S.cur){S.cur=null;drawRows(true);return renderFoot()}if(S.col!=null)return A.whole()}
  if(!m)return;
  if(k==='o'){e.preventDefault();return A.open()}
  if(!S.doc||D.open)return;
  if(k==='z'&&!typing){e.preventDefault();return e.shiftKey?redo():undo()}
  if(k==='y'&&!typing){e.preventDefault();return redo()}
  if(k==='s'){e.preventDefault();return A.dl()}
  if(k==='f'&&$('#q')){e.preventDefault();$('#q').focus();$('#q').select()}
});
document.addEventListener('paste',e=>{
  if(/INPUT|TEXTAREA/.test(document.activeElement?.tagName)||D.open)return;const f=[...(e.clipboardData?.files||[])].filter(x=>/\.(xlsx?|xlsm|xlsb|csv|tsv|ods|txt|numbers)$/i.test(x.name));
  if(f.length){e.preventDefault();return openFiles(f)}
  const s=e.clipboardData?.getData('text/plain')||'';if(!s.trim())return;
  if(/[\t]|\n./.test(s.trim())){e.preventDefault();const file=new File([s],t('pasted')+'.tsv');if(S.doc&&!S.sample&&S.at!==S.saved)DIALOGS.fresh([file]);else loadText(s,t('pasted'))}
  else if(S.doc&&S.cur&&canEdit()){e.preventDefault();const r=S.list[S.cur.i],c=viewCols()[S.cur.j];commit([{op:'cell',cols:[c.id],row:r.id,val:s.trim()}],['l_cell',c.name])}
});
let dd=0;
document.addEventListener('dragenter',e=>{e.preventDefault();dd++;document.body.classList.add('drop');$('#dropz .open').textContent=t(S.doc?'new_open':'drop');$('#dropz .add').textContent=t('new_add')});
document.addEventListener('dragover',e=>{e.preventDefault();const r=e.clientX>innerWidth/2&&S.doc;$('#dropz .open').classList.toggle('h',!r);$('#dropz .add').classList.toggle('h',!!r)});
document.addEventListener('dragleave',()=>{if(--dd<=0){dd=0;document.body.classList.remove('drop')}});
document.addEventListener('drop',e=>{e.preventDefault();dd=0;document.body.classList.remove('drop');const f=[...(e.dataTransfer?.files||[])];if(!f.length)return;if(S.doc&&e.clientX>innerWidth/2)addFiles(f);else openFiles(f)});
document.addEventListener('pointerdown',e=>{const z=e.target.closest?.('[data-rz]');if(!z)return;e.preventDefault();const id=+z.dataset.rz,c=viewCols().find(x=>x.id===id),x0=e.clientX,w0=widthOf(c),i=viewCols().indexOf(c)+1;
  const mvp=ev=>{const w=Math.max(60,Math.min(900,w0+ev.clientX-x0));S.widths[id]=Math.round(w);const tb=$('#grid table');tb.querySelectorAll('col')[i].style.width=w+'px';tb.style.width=S.ixw+viewCols().reduce((a,k)=>a+widthOf(k),0)+'px'},up=()=>{removeEventListener('pointermove',mvp);removeEventListener('pointerup',up)};addEventListener('pointermove',mvp);addEventListener('pointerup',up)});
addEventListener('beforeunload',e=>{if(S.doc&&!S.sample&&S.at!==S.saved){e.preventDefault();e.returnValue=''}});

function applyTheme(){const r=document.documentElement;if(TH)r.style.colorScheme=TH;else r.style.colorScheme=''}
const drawIcon=()=>$('link[rel=apple-touch-icon]').href;
applyTheme();renderStart();
(async()=>{
  if(!window.claude?.use)return;
  claude.use('downloads').then(d=>{dl=d}).catch(()=>{});
  const desk=await claude.use('desktop').catch(()=>null);
  if(desk?.window){desk.app.dock.setIcon(drawIcon()).catch(()=>{});return}
  if(await desk?.install?.state().catch(()=>null)==='available'){S.canInstall=true;S.install=()=>desk.install.request().then(r=>{if(r==='installed'){S.canInstall=false;renderAll()}}).catch(()=>{});renderAll()}
})();
