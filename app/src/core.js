/* ================================================================
   CORE  Pure functions, no DOM. A sheet is
     {cols:[{id,name,z?,hidden?}], rows:[{id,v:[value by col id],hidden?}], nc, nr}
   and is never changed in place: every operation returns a new one and
   shares the rows it did not touch, so undo, redo, the live preview and
   "what changed since I opened it" are all the same comparison.
   A value is '' | string | number | boolean | Date held in UTC.
   ================================================================ */
const isD=v=>v instanceof Date;
const p2=n=>String(n).padStart(2,'0');
const ZW=/[\u200B\u2060\uFEFF\u00AD\u200E\u200F]/g, JOINERS=/[\u200C\u200D]/g, NEEDS_JOIN=/[\u0600-\u0DFF\u2600-\u27BF]|[\u{1F000}-\u{1FAFF}]/u;
const blank=v=>v===''||v==null||(typeof v==='string'&&(v.trim()===''||v.replace(ZW,'').trim()===''));
const same=(a,b)=>a===b||(isD(a)&&isD(b)&&+a===+b)||((a==null||a==='')&&(b==null||b===''));
let DF='dmy';                                   // how a date is shown and written: dmy | iso
function fmtDate(v,f=DF){
  if(isNaN(v))return '';
  const y=v.getUTCFullYear(),m=p2(v.getUTCMonth()+1),d=p2(v.getUTCDate()),H=v.getUTCHours(),M=v.getUTCMinutes(),s=v.getUTCSeconds();
  return (f==='iso'?`${y}-${m}-${d}`:`${d}/${m}/${y}`)+(H||M||s?` ${p2(H)}:${p2(M)}`+(s?':'+p2(s):''):'');
}
const show=v=>v==null?'':isD(v)?fmtDate(v):typeof v==='boolean'?(v?'TRUE':'FALSE'):String(v);

/* ---------- text ---------- */
function tidy(x){
  x=x.replace(/\r\n?/g,'\n').replace(ZW,'').replace(/[\u0000-\u0009\u000B-\u001F\u007F-\u009F\u00A0\u1680\u2000-\u200A\u2028\u2029\u202F\u205F\u3000]/g,' ');
  if(!NEEDS_JOIN.test(x))x=x.replace(JOINERS,'');
  x=x.normalize('NFC');
  return x.replace(/ {2,}/g,' ').replace(/ *\n */g,'\n').trim();
}
/* Thai typed in an order that looks right and never matches a search. */
function thaiFix(x){
  return x.replace(/\u0E40\u0E40/g,'\u0E41').replace(/\u0E4D([\u0E48-\u0E4B]?)\u0E32/g,'$1\u0E33')
    .replace(/([\u0E48-\u0E4B])([\u0E31\u0E34-\u0E39])/g,'$2$1').replace(/([\u0E32\u0E33])([\u0E48-\u0E4B])(?=[\u0E01-\u0E2E\u0E40-\u0E44\s]|$)/g,'$2$1').replace(/(^|[\s\x21-\x7E])[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]+/g,'$1').replace(/([\u0E31\u0E34-\u0E3A\u0E47-\u0E4E])\1+/g,'$1');
}
const thDigits=x=>x.replace(/[\u0E50-\u0E59]/g,c=>String(c.charCodeAt(0)-0x0E50));
const norm=v=>typeof v==='string'?thaiFix(tidy(v)).toLowerCase().replace(/\s+/g,' '):show(v);
const exact=v=>typeof v==='string'?tidy(v):show(v);
/* A joined-up key that treats 00123 and 123 as one number. */
const matchKey=v=>{const s=norm(v);return /^\d+$/.test(s)?s.replace(/^0+(?=\d)/,''):s};

/* ---------- numbers ---------- */
function parseNum(x,pct=true){
  let s=thDigits(x).trim(),neg=false,p=false;
  if(!/\d/.test(s)||s.length>34)return null;
  if(/^\(.*\)$/.test(s)){neg=true;s=s.slice(1,-1).trim()}
  if(/%$/.test(s)){if(!pct)return null;p=true;s=s.slice(0,-1)}
  s=s.replace(/^(USD|THB|EUR|GBP|฿|\$|€|£|¥)\s*/i,'').replace(/\s*(บาท|baht|THB|USD|฿|\.-)$/i,'').replace(/^[\u2212\u2013]/,'-').trim();
  if(/^[-+]?[$€£¥฿]/.test(s))s=s.replace(/[$€£¥฿]/,'');
  if(!/^[-+]?(\d{1,3}([, ]\d{3})+|\d+)?(\.\d+)?$/.test(s)||!/\d/.test(s))return null;
  s=s.replace(/[, ]/g,'');
  if(s.replace(/\..*$/,'').replace(/\D/g,'').length>15)return null;
  let y=parseFloat(s);if(isNaN(y))return null;
  if(neg)y=-y;return p?+(y/100).toPrecision(12):y;
}
const toNum=v=>typeof v==='number'?v:isD(v)?+v:typeof v==='string'?(parseNum(v)??NaN):NaN;
const lead0=x=>/^\s*0\d/.test(x)&&!/^\s*0\d*[.]/.test(x);

/* ---------- dates ---------- */
const EMON=['jan','feb','mar','apr','may','jun','jul','aug','sep','oct','nov','dec'],EFULL=['january','february','march','april','may','june','july','august','september','october','november','december'];
const TMON=['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน','กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];
const TAB=['มค','กพ','มีค','เมย','พค','มิย','กค','สค','กย','ตค','พย','ธค'];
function monOf(w){
  const k=w.toLowerCase().replace(/\./g,'');
  let i=TMON.indexOf(k);if(i<0)i=TAB.indexOf(k);if(i>=0)return [i+1,true];
  i=EFULL.indexOf(k);if(i<0&&(k.length===3||k==='sept'))i=EMON.indexOf(k.slice(0,3));
  return [i+1,false];
}
/* → {y,m,d,H,M,S, kind, amb, dmy, mdy, be, y2, sep} or null */
function readDate(x,order='dmy',y2='ce'){
  if(x.length>48)return null;
  let s=thDigits(x).trim().replace(/\s+/g,' ');if(!/\d/.test(s))return null;
  s=s.replace(/^(วัน)?(จันทร์|อังคาร|พุธ|พฤหัสบดี|พฤหัส|ศุกร์|เสาร์|อาทิตย์)\s*(ที่)?\s*/,'').replace(/^(mon|tue|wed|thu|fri|sat|sun)[a-z]*\.?,? /i,'').replace(/^วันที่\s*/,'');
  let be=false;if(/พ\.?ศ\.?/.test(s)){be=true;s=s.replace(/\s*พ\.?ศ\.?\s*/,' ')}s=s.replace(/\s*ค\.?ศ\.?\s*/,' ').trim();
  let H=0,M=0,S=0,m,o={be,y2:false,amb:false,dmy:false,mdy:false,mon:false,sep:''};
  const tm=s.match(/(?:[ T,]+)(\d{1,2})[:.](\d{2})(?:[:.](\d{2})(?:\.\d+)?)?\s*(am|pm|น\.?)?(Z|[+-]\d\d:?\d\d)?$/i);
  if(tm){H=+tm[1];M=+tm[2];S=+(tm[3]||0);const ap=(tm[4]||'').toLowerCase();if(ap==='pm'&&H<12)H+=12;if(ap==='am'&&H===12)H=0;s=s.slice(0,tm.index).trim();if(H>23||M>59||S>59)return null}
  let y,mo,d;
  if(m=s.match(/^(\d{4})([\/\-.])(\d{1,2})\2(\d{1,2})$/)){y=+m[1];mo=+m[3];d=+m[4];o.sep=m[2]}
  else if(m=s.match(/^(\d{1,2})([\/\-. ])(\d{1,2})\2(\d{4}|\d{2})$/)){
    if(m[4].length===2&&/[. ]/.test(m[2]))return null;
    o.sep=m[2];y=+m[4];o.y2=m[4].length===2;const a=+m[1],b=+m[3];
    o.dmy=a>12&&b<=12;o.mdy=b>12&&a<=12;o.amb=a<=12&&b<=12&&a!==b;
    [d,mo]=o.mdy||(order==='mdy'&&!o.dmy)?[b,a]:[a,b];
  }
  else if(m=s.match(/^(\d{1,2})[ \-\/]?([^\s\d,\-\/]+)[ \-\/,]*(\d{4}|\d{2})$/)){d=+m[1];[mo,o.th]=monOf(m[2]);y=+m[3];o.y2=m[3].length===2;o.mon=true}
  else if(m=s.match(/^([^\s\d,]+) (\d{1,2})(?:st|nd|rd|th)?,? (\d{4})$/)){[mo,o.th]=monOf(m[1]);d=+m[2];y=+m[3];o.mon=true}
  else return null;
  if(!mo||mo>12||!d||d>31)return null;
  if(y<100){if(o.th||be){y+=2500;o.y2=false}else if(typeof y2==='number'){const ce=y+(y<50?2000:1900),be=y+1957;y=Math.abs(be-y2)<Math.abs(ce-y2)?be:ce}else y+=y2==='be'?2500:y<50?2000:1900}
  if(y>2400){if(!o.y2)o.be=true;y-=543}
  if(y<1000||y>2399)return null;
  const q=new Date(Date.UTC(y,mo-1,d,H,M,S));
  if(q.getUTCMonth()!==mo-1||q.getUTCDate()!==d)return null;
  o.v=q;return o;
}

/* ---------- other shapes ---------- */
const DURU='(?:days?|hours?|hrs?|hr|minutes?|mins?|seconds?|secs?|วัน|ชั่วโมง|ชม\\.?|นาที|วินาที|[dhms])';
const DURALL=new RegExp(`^\\s*(?:\\d+(?:\\.\\d+)?\\s*${DURU}[\\s,]*(?:and |และ)?)+$`,'i');
function parseDur(x){
  if(!DURALL.test(x))return null;
  const re=new RegExp(`(\\d+(?:\\.\\d+)?)\\s*(${DURU})`,'gi');let m,t=0;
  while(m=re.exec(x)){const u=m[2].toLowerCase(),q=+m[1];t+=/^(d|วัน)/.test(u)?q*1440:/^(h|ช)/.test(u)?q*60:/^(m|นาที)/.test(u)?q:q/60}
  return Math.round(t*100)/100;
}
const EMAIL=/^[A-Za-z0-9._%+'-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/;
const emailOK=s=>EMAIL.test(s)&&!/\.\.|\.@|^\./.test(s)&&!/@(gmial|gmal|gmai|hotmial|hotmal|yaho|outlok)\.|\.(con|cmo|ocm|vom)$/i.test(s);
/* Thai phone → its national digits, or null when it is not one. */
function thPhone(v){
  const raw=typeof v==='number'?String(v):typeof v==='string'?thDigits(v).trim():'';
  if(!raw||/[^\d\s+\-().]/.test(raw))return null;
  let d=raw.replace(/\D/g,'');const plus=/^\+/.test(raw);
  if(/^0066/.test(d))d=d.slice(4);else if(/^66/.test(d)&&(plus||d.length>=10))d=d.slice(2);else if(plus)return null;
  if(!d.startsWith('0'))d='0'+d;
  if(/^0[689]\d{8}$/.test(d))return d;
  if(/^0[2-57]\d{7}$/.test(d))return d;
  return null;
}
/* A desk phone with an extension, or two phones in one cell. → the cell rewritten, or null */
const EXT=/\s*(?:ต่อ|ext\.?|extension|#|x)\s*\.?\s*(\d{1,6})\s*$/i;
function phones(v,f){
  if(typeof v!=='string'){const d=thPhone(v);return d&&fmtPhone(d,f)}
  const one=s=>{const m=s.match(EXT),d=thPhone(m?s.slice(0,m.index):s);return d&&fmtPhone(d,f)+(m?' ต่อ '+thDigits(m[1]):'')};
  const all=one(v);if(all)return all;
  const part=v.split(/\s*(?:[\/,;\n]|หรือ|และ)\s*/).filter(x=>x.trim());if(part.length<2||part.length>4)return null;
  const out=part.map(one);return out.every(Boolean)?out.join(', '):null;
}
function fmtPhone(d,f){
  if(f==='e164')return '+66'+d.slice(1);if(f==='plain')return d;
  return d.length===10?`${d.slice(0,3)}-${d.slice(3,6)}-${d.slice(6)}`:d.startsWith('02')?`02-${d.slice(2,5)}-${d.slice(5)}`:`${d.slice(0,3)}-${d.slice(3,6)}-${d.slice(6)}`;
}
const thIdOK=s=>{const d=s.replace(/\D/g,'');if(d.length!==13)return false;let t=0;for(let i=0;i<12;i++)t+=+d[i]*(13-i);return (11-t%11)%10===+d[12]};
function luhn(d){let s=0,a=false;for(let i=d.length-1;i>=0;i--){let n=+d[i];if(a){n*=2;if(n>9)n-=9}s+=n;a=!a}return s%10===0}
/* Pieces of real sheets: e-mail with extra marks, web code in text, a span of time, years and months of service, a score with its label. */
function cleanMail(x){if(emailOK(x))return x;const s=x.replace(/^\s*mailto:/i,'').replace(/[\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]/g,'').replace(/\uFF20/g,'@').replace(/\s*@\s*/,'@').replace(/^[<("'\s]+|[>)"'\s;,.]+$/g,'');return emailOK(s)?s:x}
const TAGS=/<\/?(?:p|br|div|span|b|i|u|strong|em|a|ul|ol|li|font|table|tbody|tr|td|th|h[1-6])(?:\s[^<>]*)?\/?>/gi,ENT=/&(nbsp|amp|lt|gt|quot|apos|#\d{2,6}|#x[0-9a-f]{2,5});/gi,ENTS={nbsp:' ',amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"};
const isHtml=x=>x.search(TAGS)>=0||x.search(ENT)>=0;
function unHtml(x){if(!isHtml(x))return x;const dec=s=>s.replace(ENT,(m,e)=>{const k=e.toLowerCase();if(k[0]!=='#')return ENTS[k];const n=k[1]==='x'?parseInt(k.slice(2),16):+k.slice(1);return n>31&&n<0x110000&&!(n>=0xD800&&n<0xE000)?String.fromCodePoint(n):' '});return tidy(dec(dec(x.replace(/<br\s*\/?>|<\/(?:p|div|li|tr|h[1-6])>/gi,'\n').replace(TAGS,''))))}
const TSPAN=/^\s*(?:เวลา\s*)?(\d{1,2})[.:](\d{2})\s*(?:น\.?)?\s*(?:-|–|—|~|ถึง|to)\s*(\d{1,2})[.:](\d{2})\s*(?:น\.?|hrs?\.?)?\s*$/i;
function timeSpan(x){const m=thDigits(x).match(TSPAN);if(!m)return null;const [h,i,H,I]=m.slice(1).map(Number);if(h>24||H>24||i>59||I>59)return null;let n=H*60+I-h*60-i;if(n<0)n+=1440;return [p2(h)+':'+p2(i),p2(H)+':'+p2(I),n]}
const TEN=/^\s*(?:(\d{1,3})\s*(?:ปี|years?|yrs?\.?))?\s*,?\s*(?:(\d{1,2})\s*(?:เดือน|months?|mos?\.?))?\s*,?\s*(?:(\d{1,3})\s*(?:วัน|days?))?\s*$/i;
function yearsOf(x){const m=thDigits(x).match(TEN);if(!m||(m[1]===undefined&&m[2]===undefined))return null;return Math.round(((+m[1]||0)+(+m[2]||0)/12+(+m[3]||0)/365.25)*100)/100}
const SCORE=/^\s*(\d{1,2})\s*(?:[.):=–-]\s*|\(\s*)(?=[ก-๙A-Za-z])(.+?)\)?\s*$/;
const XERR=/^#(N\/A|REF!|VALUE!|DIV\/0!|NAME\?|NUM!|NULL!|SPILL!|CALC!)$/;
const PH=/^(-+|–|—|\.{2,}|n\/?a|n\.a\.?|null|none|nil|\?+|ไม่มี|ไม่ระบุ|ไม่ทราบ|ไม่มีข้อมูล)$/i;
const isPH=v=>typeof v==='string'&&(PH.test(v.trim())||/@noemail\./i.test(v));
const SUMX=/^((grand|overall|sub)[ -]?)?(totals?|average|avg|sum|mean)\s*:?$|^(รวม|ยอดรวม|รวมทั้งหมด|รวมทั้งสิ้น|รวมเป็นเงิน|รวมยอด|เฉลี่ย|ค่าเฉลี่ย|ผลรวม)\s*:?$/i;
const SUMS=/^((grand|overall|sub)[ -]?)?(total|average)\b|^(รวมทั้งหมด|รวมทั้งสิ้น|ยอดรวม|ค่าเฉลี่ย)/i;
const TITLE=/^(นางสาว|น\.\s?ส\.|นส\.|นาย|นาง|เด็กชาย|เด็กหญิง|ด\.ช\.|ด\.ญ\.|คุณ|ดร\.|ผศ\.|รศ\.|ศ\.|ว่าที่\s?ร\.?ต\.?(?:หญิง|\s?ต\.)?|Mr\.?|Mrs\.?|Ms\.?|Miss|Dr\.?)/i;
function splitTitle(x){
  const s=x.trim(),m=s.match(TITLE);if(!m)return null;
  const t=m[0],rest=s.slice(t.length);
  if(/^[A-Za-z]/.test(t)){if(!/^\s+\S/.test(rest)&&!/\.$/.test(t))return null}
  else if(t==='คุณ'){if(!/^\s+\S/.test(rest))return null}
  else if(!/^\s*[ก-ฮเแโใไA-Za-z]/.test(rest))return null;
  const r=rest.trim();return r.length<2?null:[t.trim(),r];
}

/* ---------- operations ---------- */
const ids=(doc,c)=>c==='*'||c==null?doc.cols.map(x=>x.id):(Array.isArray(c)?c:[c]);
const colOf=(doc,id)=>doc.cols.find(c=>c.id===id);
const uniqName=(doc,n)=>{const s=new Set(doc.cols.map(c=>c.name));if(!s.has(n))return n;let k=2;while(s.has(`${n} (${k})`))k++;return `${n} (${k})`};
function mapCells(doc,cs,fn){
  let n=0;const rows=doc.rows.map(r=>{let v=null;for(const id of cs){const x=r.v[id]??'',y=fn(x,r,id);if(y!==undefined&&!same(x,y)){if(!v)v=r.v.slice();v[id]=y;n++}}return v?{...r,v}:r});
  return n?{...doc,rows}:doc;
}
const str=f=>x=>typeof x==='string'?f(x):undefined;
const keepRows=(doc,f)=>{const rows=doc.rows.filter(f);return rows.length===doc.rows.length?doc:{...doc,rows}};
/* New columns go right after column `after`, their values from fn(row) → array. */
function addCols(doc,after,names,fn){
  const base=doc.nc,at=after==null?doc.cols.length:doc.cols.findIndex(c=>c.id===after)+1;let d=doc;const add=[];
  names.forEach((n,k)=>{const c={id:base+k,name:uniqName({cols:[...doc.cols,...add]},n)};add.push(c)});
  const cols=[...doc.cols];cols.splice(at,0,...add);
  d={...doc,cols,nc:base+names.length,rows:doc.rows.map(r=>{const v=r.v.slice(),out=fn(r);add.forEach((c,k)=>v[c.id]=out[k]??'');return {...r,v}})};
  return d;
}
const isSum=(doc,r)=>{
  const vs=doc.cols.map(c=>r.v[c.id]??''),f=vs.find(v=>!blank(v));
  if(typeof f!=='string')return false;const s=f.trim();
  if(!vs.some(blank))return false;
  if(SUMX.test(s))return true;
  return SUMS.test(s)&&vs.filter(v=>typeof v==='string'&&!blank(v)&&toNum(v)!==toNum(v)).length<=Math.max(1,doc.cols.length*.25);
};
const rowBlank=(doc,r)=>doc.cols.every(c=>blank(r.v[c.id]));
const rowKey=(doc,r,cs,f=exact)=>cs.map(i=>f(r.v[i]??'')).join('\u0001');

function rowPred(doc,o){
  const cs=ids(doc,o.cols),c=o.cond||'eq',q=norm(String(o.val??'')),qn=parseNum(String(o.val??'')),qd=readDate(String(o.val??''))?.v;
  const cmp=s=>x=>{if(blank(x))return false;if(isD(x))return qd?s*(x-qd)>0:false;const n=toNum(x);return qn!=null&&!isNaN(n)&&s*(n-qn)>0};
  const one={eq:x=>norm(x)===q,ne:x=>norm(x)!==q,has:x=>norm(x).includes(q),nhas:x=>!norm(x).includes(q),starts:x=>norm(x).startsWith(q),ends:x=>norm(x).endsWith(q),blank:x=>blank(x),nblank:x=>!blank(x),lt:cmp(-1),gt:cmp(1)}[c];
  return /^(ne|nhas|nblank)$/.test(c)?r=>cs.every(i=>one(r.v[i]??'')):r=>cs.some(i=>one(r.v[i]??''));
}
const TITLECASE=s=>s.toLowerCase().replace(/(^|[\s\-'’(.\/])(\p{L})/gu,(m,a,b)=>a+b.toUpperCase());
const CASES={upper:s=>s.toUpperCase(),lower:s=>s.toLowerCase(),title:TITLECASE,sentence:s=>{const t=s.toLowerCase(),i=t.search(/\p{L}/u);return i<0?t:t.slice(0,i)+t.charAt(i).toUpperCase()+t.slice(i+1)}};
const rxEsc=s=>s.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
function findRx(o){try{return new RegExp((o.whole?'^\\s*':'')+(o.rx?`(?:${o.find})`:rxEsc(o.find))+(o.whole?'\\s*$':''),'g'+(o.mc?'':'i')+'u')}catch(e){return null}}

/* spellings */
function fp(s){return thaiFix(tidy(s)).toLowerCase().replace(/(\d)[.\-\/,](?=\d)/g,'$1§').replace(/[\s.\-_,\/()'"“”‘’:;&]+/g,'')}
function best(list){ // [[value,count]] → the spelling to keep
  const score=([v,n])=>n*10+(v!==v.toUpperCase()&&v!==v.toLowerCase()?4:v===v.toUpperCase()&&v!==v.toLowerCase()&&v.length<=4?3:0)+(v===tidy(v)?2:0)+(TITLECASE(v)===v?1:0);
  return list.slice().sort((a,b)=>score(b)-score(a)||(a[0]<b[0]?-1:1))[0][0];
}
function spellings(doc,id){
  const c=new Map();for(const r of doc.rows){const v=r.v[id];if(typeof v==='string'&&!blank(v)&&/\p{L}/u.test(v))c.set(v,(c.get(v)||0)+1)}
  const g=new Map();for(const [v,n] of c){const k=fp(v);if(k)(g.get(k)||g.set(k,[]).get(k)).push([v,n])}
  return {groups:[...g.values()].filter(x=>x.length>1).map(list=>({list,to:tidy(best(list))})),all:g,count:c};
}
function lev(a,b,max){
  if(Math.abs(a.length-b.length)>max)return max+1;let p=Array.from({length:b.length+1},(_,i)=>i);
  for(let i=1;i<=a.length;i++){const q=[i];let mn=i;for(let j=1;j<=b.length;j++){q[j]=Math.min(p[j]+1,q[j-1]+1,p[j-1]+(a[i-1]===b[j-1]?0:1));if(q[j]<mn)mn=q[j]}if(mn>max)return max+1;p=q}
  return p[b.length];
}
/* Looks alike but is not the same letters: never merged without a person. */
function nearSpellings(doc,id){
  const {all}=spellings(doc,id);const ks=[...all.keys()].filter(k=>k.length>=5);if(ks.length>400||ks.length<2)return [];
  const dg=s=>s.replace(/\D/g,''),tot=k=>all.get(k).reduce((a,x)=>a+x[1],0),used=new Set(),out=[];
  ks.sort((a,b)=>tot(b)-tot(a));
  for(const a of ks){if(used.has(a))continue;const near=ks.filter(b=>b!==a&&!used.has(b)&&dg(a)===dg(b)&&lev(a,b,a.length>=9?2:1)<=(Math.min(a.length,b.length)>=9?2:1));
    if(near.length){used.add(a);near.forEach(b=>used.add(b));const list=[a,...near].flatMap(k=>all.get(k));out.push({list,to:tidy(best(list))})}}
  return out;
}
const isCat=p=>p.str>=4&&p.uniq>1&&p.uniq<=300&&p.uniq/p.filled<=.6&&!/^(email|phone|id|thid|card|bank|enc)$/.test(p.kind||'')&&p.dateT<p.str*.5&&p.numT<p.str*.5&&p.dur<p.str*.5;

/* protection */
function sha256(ascii){
  const K=sha256.k||=(()=>{const k=[];let n=2;const isP=x=>{for(let i=2;i*i<=x;i++)if(x%i===0)return false;return true};while(k.length<64){if(isP(n))k.push((Math.cbrt(n)%1)*4294967296|0);n++}return k})();
  const b=[...new TextEncoder().encode(ascii)],l=b.length*8;b.push(128);while(b.length%64!==56)b.push(0);
  for(let i=7;i>=0;i--)b.push(i>3?0:(l>>>(i*8))&255);
  let h=[0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19].map(x=>x|0);const rr=(x,n)=>x>>>n|x<<32-n;
  for(let o=0;o<b.length;o+=64){const w=[];for(let i=0;i<64;i++){if(i<16)w[i]=b[o+i*4]<<24|b[o+i*4+1]<<16|b[o+i*4+2]<<8|b[o+i*4+3];else{const s0=rr(w[i-15],7)^rr(w[i-15],18)^w[i-15]>>>3,s1=rr(w[i-2],17)^rr(w[i-2],19)^w[i-2]>>>10;w[i]=w[i-16]+s0+w[i-7]+s1|0}}
    let [A,B,C,D,E,F,G,H]=h;for(let i=0;i<64;i++){const t1=H+(rr(E,6)^rr(E,11)^rr(E,25))+(E&F^~E&G)+K[i]+w[i]|0,t2=(rr(A,2)^rr(A,13)^rr(A,22))+(A&B^A&C^B&C)|0;H=G;G=F;F=E;E=D+t1|0;D=C;C=B;B=A;A=t1+t2|0}
    h=h.map((x,i)=>x+[A,B,C,D,E,F,G,H][i]|0)}
  return h.map(x=>(x>>>0).toString(16).padStart(8,'0')).join('');
}
const hashOf=(s,salt)=>sha256(sha256(salt)+'\u0000'+s).slice(0,16);
const firstLetter=w=>(w.match(/^[เแโใไ]?[ก-ฮ][\u0E31\u0E34-\u0E3A\u0E47-\u0E4E]*/)||[[...w][0]||''])[0];
function partial(s){
  if(/^[^@\s]+@[^@\s]+$/.test(s)){const [u,d]=s.split('@');return [...u][0]+'***@'+d}
  const n=(s.match(/\d/g)||[]).length;
  if(n>=6){let k=0;return s.replace(/\d/g,c=>(++k>n-4)?c:'•')}
  return s.split(/\s+/).map(w=>w?firstLetter(w)+'•••':w).join(' ');
}
const IN_MAIL=/[A-Za-z0-9._%+'-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g,IN_ID=/(?<!\d)\d[- ]?\d{4}[- ]?\d{5}[- ]?\d{2}[- ]?\d(?!\d)/g,IN_PHONE=/(?<!\d)(?:\+66[\s-]?|0)\d{1,2}[\s-]?\d{3}[\s-]?\d{3,4}(?!\d)/g;
const hasContact=s=>s.search(IN_MAIL)>=0||s.search(IN_ID)>=0||s.search(IN_PHONE)>=0;
const scrubText=s=>s.replace(IN_MAIL,'[EMAIL]').replace(IN_ID,'[ID]').replace(IN_PHONE,'[PHONE]');
function band(vals){const a=vals.map(Math.abs).filter(x=>x>0).sort((x,y)=>x-y);const med=a[a.length>>1]||10;return Math.max(1,10**Math.floor(Math.log10(med)))}
function ageBand(v){const n=toNum(v);return isNaN(n)?null:n}
/* A password that opens again. The password makes two keys (PBKDF2-SHA-256, 600,000 rounds). The
   first 12 bytes of an HMAC of the value are its tag; the tag is also the AES-256-CTR counter, so
   one value under one password is one code, in every row and file, and a wrong password is caught. */
const ENC='enc1:';
const isEnc=v=>typeof v==='string'&&/^enc1:[A-Za-z0-9_-]{18,}$/.test(v);
const te=new TextEncoder(),td=new TextDecoder('utf-8',{fatal:true}),subtle=()=>{const c=globalThis.crypto?.subtle;if(!c)throw new Error('noCrypto');return c};
const b64=u=>{let x='';for(let i=0;i<u.length;i+=8192)x+=String.fromCharCode(...u.subarray(i,i+8192));return btoa(x).replace(/\+/g,'-').replace(/\//g,'_').replace(/=+$/,'')};
const unb64=x=>Uint8Array.from(atob(x.replace(/-/g,'+').replace(/_/g,'/')),c=>c.charCodeAt(0));
const pack=v=>typeof v==='number'?'n'+v:isD(v)?'d'+(+v):typeof v==='boolean'?'b'+(v?1:0):'s'+v;
const unpack=x=>x[0]==='n'?Number(x.slice(1)):x[0]==='d'?new Date(Number(x.slice(1))):x[0]==='b'?x[1]==='1':x.slice(1);
/* The salt keeps the tool's first name, sheet-scrub: changed, every code made before would no longer open. */
async function pwKey(pw){
  const c=subtle(),base=await c.importKey('raw',te.encode(pw.normalize('NFC')),'PBKDF2',false,['deriveBits']);
  const k=new Uint8Array(await c.deriveBits({name:'PBKDF2',hash:'SHA-256',salt:te.encode('sheet-scrub/enc1'),iterations:600000},base,512));
  return {mac:await c.importKey('raw',k.slice(0,32),{name:'HMAC',hash:'SHA-256'},false,['sign']),aes:await c.importKey('raw',k.slice(32),'AES-CTR',false,['encrypt','decrypt'])};
}
const ctrOf=tag=>{const u=new Uint8Array(16);u.set(tag);return {name:'AES-CTR',counter:u,length:32}};
async function sealOne(k,v){
  const p=te.encode(pack(v)),tag=new Uint8Array(await subtle().sign('HMAC',k.mac,p)).slice(0,12),c=new Uint8Array(await subtle().encrypt(ctrOf(tag),k.aes,p)),u=new Uint8Array(12+c.length);u.set(tag);u.set(c,12);
  const tok=ENC+b64(u);if(tok.length>32767)throw new Error('encLong');return tok;
}
async function openOne(k,tok){ // → {v}, or null when the password is another one
  try{const u=unb64(tok.slice(ENC.length)),tag=u.slice(0,12),p=new Uint8Array(await subtle().decrypt(ctrOf(tag),k.aes,u.slice(12))),t=new Uint8Array(await subtle().sign('HMAC',k.mac,p));
    let bad=0;for(let i=0;i<12;i++)bad|=t[i]^tag[i];return bad?null:{v:unpack(td.decode(p))}}catch(e){return null}
}
async function inBatches(list,f){const out=[];for(let i=0;i<list.length;i+=400)out.push(...await Promise.all(list.slice(i,i+400).map(f)));return out}
/* → Map(packed value → code) for these columns, each code opened again before it is trusted */
async function sealMap(doc,cs,key){
  const want=new Map();for(const r of doc.rows)for(const id of cs){const v=r.v[id];if(!blank(v)&&!isEnc(v))want.set(pack(v),v)}
  const keys=[...want.keys()],toks=await inBatches(keys,k=>sealOne(key,want.get(k))),back=await inBatches(toks,t=>openOne(key,t));
  if(back.some((b,i)=>!b||pack(b.v)!==keys[i]))throw new Error('encCheck');
  return new Map(keys.map((k,i)=>[k,toks[i]]));
}
const tokensIn=doc=>{const s=new Map();for(const r of doc.rows)for(const c of doc.cols){const v=r.v[c.id];if(isEnc(v)){let e=s.get(v);if(!e)s.set(v,e={n:0,cols:new Set()});e.n++;e.cols.add(c.id)}}return s};
function masker(doc,id,m,ctx){
  const salt=ctx?.salt||'';
  if(m==='enc')return v=>{if(isEnc(v))return v;if(!ctx?.seal)return ENC+'••••••••';const t=ctx.seal.get(pack(v));if(!t)throw new Error('encCheck');return t};
  const c=colOf(doc,id),base=c.name.replace(/[^\p{L}\p{M}\p{N}]+/gu,'')||'Value';
  if(m==='redact')return ()=>'[REDACTED]';
  if(m==='partial')return v=>partial(show(v));
  if(m==='scrub')return v=>typeof v==='string'?scrubText(v):v;
  if(m==='year')return v=>isD(v)?v.getUTCFullYear()-(v.getUTCFullYear()>2400?543:0):typeof v==='string'?(readDate(v)?.v.getUTCFullYear()??'[REDACTED]'):v>20000&&v<80000?new Date((v-25569)*864e5).getUTCFullYear():'[REDACTED]';
  if(m==='band'){const step=band(doc.rows.map(r=>ageBand(r.v[id])).filter(x=>x!=null));return v=>{const n=ageBand(v);if(n==null)return '[REDACTED]';const lo=Math.floor(n/step)*step;return lo.toLocaleString('en')+'-'+(lo+step-1).toLocaleString('en')}}
  if(m==='hash'){const mem=new Map();return v=>{const s=norm(v);if(!mem.has(s)){mem.set(s,hashOf(s,salt))}return mem.get(s)}}
  if(m==='pseudo'){const mem=new Map();return v=>{const s=norm(v);if(!mem.has(s)){mem.set(s,base+'_'+String(mem.size+1).padStart(4,'0'))}return mem.get(s)}}
  return v=>v;
}

/* A year of the Buddhist era is only ever written day first. */
const dayFirst=p=>!(p.mdy>0&&!p.dmy&&!p.beA);
/* the rows a sheet made for people holds between its data */
const filledOf=(d,r)=>{const out=[];for(const c of d.cols)if(!blank(r.v[c.id]))out.push(c.id);return out};
const isHeadRow=(d,r)=>{if(!d.head)return false;let n=0,hit=0;for(const c of d.cols){const v=r.v[c.id];if(blank(v))continue;n++;const k=norm(v),h=norm(c.name);if(h===k||h.replace(/ \(\d+\)$/,'')===k||h.split(' / ').includes(k))hit++}return n>=2&&hit>=n*.8&&hit>=2};
function loose(d){ // → {section:Map(row id → label), notes:Set(row id)}
  const section=new Map(),notes=new Set();if(d.cols.length<3)return {section,notes};
  const n=d.rows.map(r=>filledOf(d,r));let last=-1;n.forEach((f,i)=>{if(f.length>1)last=i});
  if(last<0)return {section,notes};
  const usual=n.filter(f=>f.length>1).map(f=>f.length).sort((a,b)=>a-b),mid=usual[usual.length>>1]||0;
  if(mid>=3){const lead=new Set(d.cols.slice(0,3).map(c=>c.id));
    for(let i=0;i<last;i++){const f=n[i];if(f.length!==1||!lead.has(f[0]))continue;const v=d.rows[i].v[f[0]];if(typeof v!=='string'||v.length>120||parseNum(v)!=null||SUMX.test(v.trim())||/^\s*(หมายเหตุ|ที่มา|note|source)/i.test(v))continue;
      let j=i+1;while(j<=last&&!n[j].length)j++;if(n[j]?.length>=Math.max(2,mid*.4))section.set(d.rows[i].id,tidy(v))}
    if(section.size>usual.length*.6)section.clear()}
  for(let i=last+1;i<n.length;i++)if(n[i].length===1){const v=d.rows[i].v[n[i][0]];if(typeof v==='string'&&!SUMX.test(v.trim())&&parseNum(v)==null)notes.add(d.rows[i].id)}
  if(notes.size>15||notes.size>usual.length)notes.clear();
  return {section,notes};
}
/* Names written once for the rows under them, with no merged cells: which columns. */
function groupCols(d){
  const rows=d.rows.filter(r=>filledOf(d,r).length>1);if(rows.length<6||d.cols.length<3)return [];
  const fill=c=>rows.filter(r=>!blank(r.v[c.id])).length,first=d.cols.find(c=>fill(c)>0);if(!first||blank(rows[0].v[first.id]))return [];
  if((d.merges||[]).some(m=>m.cells.some(([,c])=>c===first.id)))return [];
  const under=rows.filter(r=>blank(r.v[first.id])),head=rows.filter(r=>!blank(r.v[first.id]));
  if(under.length<3||head.length<2||under.length<rows.length*.2)return [];
  if(!d.cols.some(c=>c!==first&&under.filter(r=>!blank(r.v[c.id])).length>=under.length*.9))return [];
  const P=profile(d);
  return d.cols.filter(c=>c===first||(P.get(c.id).type!=='num'&&under.filter(r=>blank(r.v[c.id])).length>=under.length*.97&&head.filter(r=>!blank(r.v[c.id])).length>=head.length*.6)).map(c=>c.id);
}
/* Excel set to month first reads 03/02 as 2 March and leaves 15/02 as text: real dates that never pass day 12, beside text that always does. */
const swapped=(d,p)=>{if(!p.date||!p.dmy||p.mdy||p.amb)return false;let n=0;for(const r of d.rows){const v=r.v[p.id];if(isD(v)){if(v.getUTCDate()>12)return false;if(v.getUTCDate()!==v.getUTCMonth()+1)n++}}return n>=2&&p.dmy>=2};

/* A number that lost its unit says it in the column's name. */
function withUnit(d,x,o,said){
  if(x===d||!o.unit)return x;const touched=new Set();d.rows.forEach((r,i)=>{const n=x.rows[i];if(n!==r)for(const id of ids(d,o.cols))if(!same(r.v[id],n.v[id]))touched.add(id)});
  let y=x;for(const id of touched){const c=colOf(y,id);if(!said.test(c.name)){const nm=uniqName({cols:y.cols.filter(k=>k.id!==id)},`${c.name} (${o.unit})`);y={...y,cols:y.cols.map(k=>k.id===id?{...k,name:nm}:k)}}}
  return y;
}
/* Why a step takes a row away → Map(row id → [reason, row it repeats]); a row added from another file has no number: 0 */
const WHY={erows:'blank',sum:'sum',hid:'hid',notes:'notes',rephead:'rephead',section:'section',dupe:'dupe',dedupe:'dupe',unpivot:'novalue',pivot:'pivot'};
/* The number a row has in the file. A row made from another keeps that one's number. */
const rowNo=r=>r.added?0:(r.from??r.id)+1;
function whyGone(d,nx,o,out=new Map()){
  const k=WHY[o.op];if(!k||nx===d)return out;const left=new Set(nx.rows.map(r=>r.id)),cs=o.op==='dedupe'?ids(d,o.cols):o.op==='pivot'?pivotKeys(d,o):ids(d,'*'),f=o.op==='dedupe'?norm:exact,at=new Map(),to=k==='dupe'||k==='pivot';
  if(to)for(const r of d.rows)if(left.has(r.id)&&!rowBlank(d,r)){const q=rowKey(d,r,cs,f);if(!at.has(q))at.set(q,rowNo(r))}
  for(const r of d.rows)if(!left.has(r.id))out.set(r.id,to?[k,at.get(rowKey(d,r,cs,f))??0]:[k]);
  return out;
}
const OPS={
  section:(d,o)=>{const {section}=loose(d);if(!section.size)return d;let cur='';const at=new Map();for(const r of d.rows){if(section.has(r.id))cur=section.get(r.id);else at.set(r.id,cur)}
    const x=keepRows(d,r=>!section.has(r.id));return addCols(x,-1,[o.name||'Group'],r=>[rowBlank(d,r)?'':at.get(r.id)||''])},
  notes:d=>{const {notes}=loose(d);return notes.size?keepRows(d,r=>!notes.has(r.id)):d},
  rephead:d=>keepRows(d,r=>!isHeadRow(d,r)),
  group:(d,o)=>{const cs=ids(d,o.cols),last={};const out=new Map();for(const r of d.rows){if(filledOf(d,r).length<2||isSum(d,r))continue;for(const id of cs){if(blank(r.v[id])){if(last[id]!==undefined)(out.get(r.id)||out.set(r.id,{}).get(r.id))[id]=last[id]}else last[id]=r.v[id]}}return mapCells(d,cs,(x,r,id)=>out.get(r.id)?.[id])},
  mail:(d,o)=>mapCells(d,ids(d,o.cols),str(cleanMail)),
  html:(d,o)=>mapCells(d,ids(d,o.cols),str(unHtml)),
  years:(d,o)=>withUnit(d,mapCells(d,ids(d,o.cols),str(x=>yearsOf(x)??x)),o,/ปี|years?|\byrs?\b/i),
  score:(d,o)=>mapCells(d,ids(d,o.cols),str(x=>{const m=x.match(SCORE);return m?+m[1]:x})),
  tspan:(d,o)=>{const id=ids(d,o.cols)[0],c=colOf(d,id),w=o.names||['start','end','minutes'];return addCols(d,id,w.map(n=>`${c.name} ${n}`),r=>typeof r.v[id]==='string'?timeSpan(r.v[id])||[]:[])},
  swapdm:(d,o)=>mapCells(d,ids(d,o.cols),x=>isD(x)&&x.getUTCDate()<=12?new Date(Date.UTC(x.getUTCFullYear(),x.getUTCDate()-1,x.getUTCMonth()+1,x.getUTCHours(),x.getUTCMinutes(),x.getUTCSeconds())):undefined),
  tidy:(d,o)=>mapCells(d,ids(d,o.cols),str(tidy)),
  thai:(d,o)=>mapCells(d,ids(d,o.cols),str(x=>{const y=thaiFix(x);return y===x?x:y.replace(/^ +/,'')})),
  thdig:(d,o)=>mapCells(d,ids(d,o.cols),str(thDigits)),
  br:(d,o)=>mapCells(d,ids(d,o.cols),str(x=>x.includes('\n')||x.includes('\r')?x.replace(/\s*[\r\n]+\s*/g,' '):x)),
  err:(d,o)=>mapCells(d,ids(d,o.cols),str(x=>XERR.test(x.trim())?'':x)),
  ph:(d,o)=>mapCells(d,ids(d,o.cols),str(x=>isPH(x)?'':x)),
  erows:d=>keepRows(d,r=>!rowBlank(d,r)),
  ecols:(d,o)=>{const cols=d.cols.filter(c=>(c.auto?false:o.named!==true)||d.rows.some(r=>!blank(r.v[c.id])));return cols.length===d.cols.length?d:{...d,cols}},
  sum:d=>keepRows(d,r=>!isSum(d,r)),
  dupe:d=>{const s=new Set(),cs=ids(d,'*');return keepRows(d,r=>{if(rowBlank(d,r))return true;const k=rowKey(d,r,cs);if(s.has(k))return false;s.add(k);return true})},
  hid:d=>{const cols=d.cols.filter(c=>!c.hidden),x=keepRows(d,r=>!r.hidden);return cols.length===d.cols.length?x:{...x,cols}},
  unmerge:d=>{const by=new Map();for(const m of d.merges||[])for(const [r,c] of m.cells)(by.get(r)||by.set(r,[]).get(r)).push([c,m.v]);
    if(!by.size)return d;let n=0;const rows=d.rows.map(r=>{const l=by.get(r.id);if(!l)return r;let v=null;for(const [c,x] of l)if(blank(r.v[c])&&colOf(d,c)){v||=r.v.slice();v[c]=x;n++}return v?{...r,v}:r});return n?{...d,rows}:d},
  be:(d,o)=>mapCells(d,ids(d,o.cols),x=>isD(x)&&x.getUTCFullYear()>2400?new Date(Date.UTC(x.getUTCFullYear()-543,x.getUTCMonth(),x.getUTCDate(),x.getUTCHours(),x.getUTCMinutes(),x.getUTCSeconds())):undefined),
  num:(d,o)=>{const P=profile(d);return mapCells(d,ids(d,o.cols),(x,r,id)=>{if(typeof x!=='string'||blank(x)||(!o.force&&lead0(x)))return;const p=P.get(id);return parseNum(x,p.pct>=p.str*.5)??undefined})},
  text:(d,o)=>mapCells(d,ids(d,o.cols),x=>typeof x==='string'?undefined:show(x)),
  date:(d,o)=>{const P=profile(d);return mapCells(d,ids(d,o.cols),(x,r,id)=>{
    let v;if(isD(x))v=x;else if(typeof x==='number'){if(x<20000||x>80000||!o.serial)return;v=new Date(Math.round((x-25569)*86400)*1000)}
    else{const p=P.get(id),auto=!o.order||o.order==='auto',ord=auto?dayFirst(p)?'dmy':'mdy':o.order,y2=o.y2&&o.y2!=='auto'?o.y2:p.midY??(p.be4?'be':'ce');
      if(o.compact&&/^\s*\d{8}\s*$/.test(x)){const s=x.trim();v=readDate(`${s.slice(0,4)}-${s.slice(4,6)}-${s.slice(6)}`)?.v}else{let q=readDate(x,ord,y2);if(q&&auto&&ord==='mdy'&&q.be)q=readDate(x,'dmy',y2);v=q?.v}}
    if(!v)return;if(v.getUTCFullYear()>2400)v=new Date(Date.UTC(v.getUTCFullYear()-543,v.getUTCMonth(),v.getUTCDate(),v.getUTCHours(),v.getUTCMinutes()));
    if(o.time==='drop')v=new Date(Date.UTC(v.getUTCFullYear(),v.getUTCMonth(),v.getUTCDate()));
    return o.out==='text'?fmtDate(v):v})},
  dur:(d,o)=>withUnit(d,mapCells(d,ids(d,o.cols),str(x=>parseDur(thDigits(x))??x)),o,/นาที|minutes?|\bmins?\b/i),
  phone:(d,o)=>mapCells(d,ids(d,o.cols),x=>{if(blank(x))return;return phones(x,o.fmt||'dash')??undefined}),
  pad:(d,o)=>{const n=Math.min(30,+o.len||0);return mapCells(d,ids(d,o.cols),x=>{if(blank(x)||isD(x))return;const s=show(x).trim();return /^\d+$/.test(s)&&s.length<n?s.padStart(n,'0'):typeof x==='number'&&/^\d+$/.test(s)?s:undefined})},
  title:(d,o)=>{const id=ids(d,o.cols)[0],cut=mapCells(d,[id],str(x=>splitTitle(x)?.[1]??x));if(cut===d||o.mode==='drop')return cut;
    const src=new Map(d.rows.map(r=>[r.id,r.v[id]]));return addCols(cut,d.cols[d.cols.findIndex(c=>c.id===id)-1]?.id??-1,[o.name||'Title'],r=>{const x=src.get(r.id);return [typeof x==='string'?splitTitle(x)?.[0]??'':'']})},
  case:(d,o)=>{const f=CASES[o.mode||'title'];return mapCells(d,ids(d,o.cols),str(x=>x.includes('@')?(o.mode==='lower'?x.toLowerCase():x):f(x)))},
  repl:(d,o)=>{const rx=findRx(o);if(!rx||!o.find)return d;const to=o.rx?(o.rep||''):(o.rep||'').replace(/\$/g,'$$$$');
    return mapCells(d,ids(d,o.cols),x=>{if(blank(x)||isD(x))return;const s=show(x),y=s.replace(rx,to);if(y===s)return;if(typeof x==='number'){const n=parseNum(y);return n!=null&&!lead0(y)?n:y}return y})},
  fill:(d,o)=>{const cs=ids(d,o.cols),run=(list)=>{const last={};const out=new Map();for(const r of list){for(const id of cs){const x=r.v[id];if(blank(x)){const y=o.mode==='value'||!o.mode?(o.val??''):last[id];if(y!==undefined&&!blank(y))(out.get(r.id)||out.set(r.id,{}).get(r.id))[id]=y}else last[id]=x}}return out};
    const m=run(o.mode==='up'?d.rows.slice().reverse():d.rows);return mapCells(d,cs,(x,r,id)=>m.get(r.id)?.[id])},
  extract:(d,o)=>mapCells(d,ids(d,o.cols),x=>{if(blank(x)||isD(x))return;const s=show(x),q=o.sep||'';let y;
    switch(o.mode||'digits'){case 'digits':y=thDigits(s).replace(/\D+/g,'');break;case 'nodigits':y=s.replace(/[\d\u0E50-\u0E59]+/g,'');break;
      case 'inside':y=(s.match(/[(\[（]([^)\]）]*)[)\]）]/)||['',s])[1];break;case 'nobracket':y=s.replace(/\s*[(\[（][^)\]）]*[)\]）]/g,'');break;
      case 'before':y=q&&s.includes(q)?s.slice(0,s.indexOf(q)):s;break;case 'after':y=q&&s.includes(q)?s.slice(s.indexOf(q)+q.length):s;break}
    y=tidy(y);return y===s?undefined:y}),
  split:(d,o)=>{const id=ids(d,o.cols)[0],c=colOf(d,id),sep=o.sep==='custom'?o.custom:({space:' ',comma:',',slash:'/',dash:'-',semi:';',line:'\n'})[o.sep||'space'];if(!sep)return d;
    const max=Math.max(2,Math.min(8,+o.max||2)),cut=x=>{if(blank(x))return [];let p=show(x);p=(sep===' '?tidy(p).split(/ +/):p.split(sep)).map(s=>s.trim());return p.length>max?[...p.slice(0,max-1),p.slice(max-1).join(sep)]:p};
    let w=1;for(const r of d.rows)w=Math.max(w,cut(r.v[id]).length);if(w<2)return d;
    const out=addCols(d,id,Array.from({length:w},(_,k)=>`${c.name} ${k+1}`),r=>cut(r.v[id]));return o.keep==='no'?{...out,cols:out.cols.filter(x=>x.id!==id)}:out},
  join:(d,o)=>{const cs=ids(d,o.cols);if(cs.length<2)return d;const sep=o.sep??' ';return addCols(d,cs[cs.length-1],[o.name||cs.map(i=>colOf(d,i).name).join(' ')],r=>[cs.map(i=>show(r.v[i])).filter(s=>!blank(s)).join(sep)])},
  copycol:(d,o)=>{const id=ids(d,o.cols)[0];return addCols(d,id,[colOf(d,id).name],r=>[r.v[id]])},
  map:(d,o)=>mapCells(d,ids(d,o.cols),x=>typeof x==='string'&&Object.hasOwn(o.map,x)?o.map[x]:undefined),
  variants:(d,o)=>{const P=profile(d),cs=o.cols&&o.cols!=='*'?ids(d,o.cols):d.cols.filter(c=>isCat(P.get(c.id))).map(c=>c.id),M={};
    for(const id of cs){const m=M[id]=new Map();for(const g of spellings(d,id).groups)for(const [v] of g.list)if(v!==g.to)m.set(v,g.to)}
    return mapCells(d,cs,(x,r,id)=>typeof x==='string'?M[id].get(x):undefined)},
  dedupe:(d,o)=>{const cs=ids(d,o.cols),k=o.keep||'first',by=o.by,bestAt=new Map(),bl=r=>cs.every(i=>blank(r.v[i]));
    d.rows.forEach((r,j)=>{if(bl(r))return;const key=rowKey(d,r,cs,norm),cur=bestAt.get(key);if(cur==null||k==='last'){bestAt.set(key,j);return}if(k==='first')return;
      if(k==='full'){const f=x=>d.cols.filter(c=>!blank(x.v[c.id])).length;if(f(r)>f(d.rows[cur]))bestAt.set(key,j);return}
      const a=toNum(r.v[by]),b=toNum(d.rows[cur].v[by]);if((isNaN(b)&&!isNaN(a))||(k==='max'?a>b:a<b))bestAt.set(key,j)});
    const keep=new Set(bestAt.values());let j=-1;return keepRows(d,r=>{j++;return bl(r)||keep.has(j)})},
  filter:(d,o)=>{const p=rowPred(d,o);return keepRows(d,r=>(o.act==='keep')===p(r))},
  delrows:(d,o)=>{const s=new Set(o.rows);return keepRows(d,r=>o.keep?s.has(r.id):!s.has(r.id))},
  cell:(d,o)=>mapCells({...d,rows:d.rows},[o.cols[0]],(x,r)=>r.id===o.row?o.val:undefined),
  rename:(d,o)=>{const id=ids(d,o.cols)[0],n=tidy(o.name||'');if(!n||colOf(d,id).name===n)return d;const nm=uniqName({cols:d.cols.filter(c=>c.id!==id)},n);return {...d,cols:d.cols.map(c=>c.id===id?{...c,name:nm,auto:false}:c)}},
  drop:(d,o)=>{const s=new Set(ids(d,o.cols)),cols=d.cols.filter(c=>!s.has(c.id));return cols.length===d.cols.length||!cols.length?d:{...d,cols}},
  order:(d,o)=>{const cols=o.cols.map(i=>colOf(d,i)).filter(Boolean);return o.keepRest?{...d,cols:[...cols,...d.cols.filter(c=>!cols.includes(c))]}:{...d,cols}},
  sort:(d,o)=>{const id=ids(d,o.cols)[0],s=o.dir==='desc'?-1:1,col=new Intl.Collator('th',{numeric:true,sensitivity:'base'}),rank=v=>blank(v)?3:typeof v==='number'?0:isD(v)?1:2;
    const rows=d.rows.map((r,i)=>[r,i]).sort(([a,i],[b,j])=>{const x=a.v[id],y=b.v[id],p=rank(x),q=rank(y);if(p===3||q===3)return p-q||i-j;if(p!==q)return s*(p-q)||i-j;return s*(p===2?col.compare(show(x),show(y)):x-y)||i-j}).map(x=>x[0]);
    return rows.every((r,i)=>r===d.rows[i])?d:{...d,rows}},
  mask:(d,o,ctx)=>{let x=d;const drop=[];for(const [k,m] of o.plan){const id=+k;if(m==='keep'||!colOf(x,id))continue;if(m==='drop'){drop.push(id);continue}const f=masker(d,id,m,ctx);x=mapCells(x,[id],v=>blank(v)?undefined:f(v))}
    if(drop.length){const cols=x.cols.filter(c=>!drop.includes(c.id));if(cols.length)x={...x,cols}}
    return x},
  swap:(d,o,ctx)=>mapCells(d,ids(d,'*'),x=>isEnc(x)?ctx?.swap?.get(x):undefined),
  append:(d,o)=>{let x=d,cols=d.cols.slice(),nc=d.nc,nr=d.nr;const rows=d.rows.slice();const key=s=>norm(s);let src=-1,srcOld='';
    if(o.source){src=cols.find(c=>c.name===o.source)?.id??-1;if(src<0){src=nc++;cols.push({id:src,name:o.source});for(let i=0;i<rows.length;i++){const v=rows[i].v.slice();v[src]=o.self;rows[i]={...rows[i],v}}}}
    for(const f of o.files){const m=f.cols.map(c=>{let t=cols.find(x=>key(x.name)===key(c.name));if(!t){t={id:nc++,name:c.name,z:c.z};cols.push(t)}return [c.id,t.id]});
      for(const r of f.rows){if(f.cols.every(c=>blank(r.v[c.id])))continue;const v=[];for(const [a,b] of m)v[b]=r.v[a]??'';if(src>=0)v[src]=f.file;rows.push({id:nr++,v,added:true})}}
    return {...x,cols,rows,nc,nr}},
  lookup:(d,o)=>{const map=new Map();for(const r of o.other.rows){const k=matchKey(r.v[o.theirs]??'');if(k!==''&&!map.has(k))map.set(k,r)}
    return addCols(d,null,o.bring.map(i=>o.other.cols.find(c=>c.id===i).name),r=>{const hit=map.get(matchKey(r.v[o.mine]??''));return o.bring.map(i=>hit?hit.v[i]??'':'')})},
  /* Columns to rows. o.cols are the columns that stay; every other one becomes a row of its own, its
     name in one new column and its value in the next. The first row made keeps the number of the row
     it came from and the others carry it in `from`. A cell with nothing in it makes no row. */
  unpivot:(d,o)=>{const stay=new Set(ids(d,o.cols)),turn=d.cols.filter(c=>!stay.has(c.id));if(turn.length<2)return d;
    const keep=d.cols.filter(c=>stay.has(c.id)),at=d.cols.slice(0,d.cols.indexOf(turn[0])).filter(c=>stay.has(c.id)).length,[a,b]=o.names||[];
    const kc={id:d.nc,name:uniqName({cols:keep},tidy(a||'')||'Name')},z=turn.every(c=>c.z===turn[0].z)?turn[0].z:undefined,vc={id:d.nc+1,name:uniqName({cols:[...keep,kc]},tidy(b||'')||'Value'),...(z?{z}:{})};
    let nr=d.nr;const rows=[];
    for(const r of d.rows){let first=true;for(const c of turn){const x=r.v[c.id]??'';if(blank(x)&&o.blanks!=='keep')continue;
      const v=[];for(const k of keep)v[k.id]=r.v[k.id]??'';v[kc.id]=c.name;v[vc.id]=x;rows.push(first?{...r,v}:{...r,id:nr++,v,from:r.from??r.id});first=false}}
    const cols=keep.slice();cols.splice(at,0,kc,vc);return {...d,cols,rows,nc:d.nc+2,nr}},
  /* Rows to columns. o.cols[0] holds the names of the new columns and o.val their values; rows alike
     in every other column become one row, the first of them. Values that meet in one cell are added
     up when they are numbers and written side by side when they are not, unless o.agg says otherwise. */
  pivot:(d,o)=>{const k=ids(d,o.cols)[0],kc=colOf(d,k),vc=colOf(d,o.val);if(!kc||!vc||k===o.val)return d;
    const {order,names}=pivotGroups(d,o);if(!names.length||names.length>PIVOT_MAX)return d;
    const keep=d.cols.filter(c=>c!==kc&&c!==vc),at=d.cols.slice(0,d.cols.indexOf(kc)).filter(c=>c!==vc).length,add=[],f=AGG[o.agg]||AGG.all;
    names.forEach((n,i)=>add.push({id:d.nc+i,name:uniqName({cols:[...keep,...add]},n),...(vc.z?{z:vc.z}:{})}));
    const rows=order.map(g=>{if(!g.cells)return g.r;const v=[];for(const c of keep)v[c.id]=g.r.v[c.id]??'';names.forEach((n,i)=>v[d.nc+i]=g.cells.has(n)?f(g.cells.get(n)):'');return {...g.r,v}});
    const cols=keep.slice();cols.splice(at,0,...add);return {...d,cols,rows,nc:d.nc+names.length}}
};
const run=(doc,op,ctx)=>OPS[op.op](doc,op,ctx);
const runAll=(doc,ops,ctx)=>ops.reduce((d,o)=>run(d,o,ctx),doc);

/* ---------- rows to columns ---------- */
const PIVOT_MAX=200;
const pivotKeys=(d,o)=>{const k=ids(d,o.cols)[0];return d.cols.filter(c=>c.id!==k&&c.id!==o.val).map(c=>c.id)};
const AGG={all:l=>l.length<2?l[0]??'':l.every(x=>typeof x==='number')?Math.round(l.reduce((a,b)=>a+b,0)*1e10)/1e10:l.map(show).join(', '),first:l=>l[0]??'',last:l=>l[l.length-1]??'',count:l=>l.length||''};
/* → {order:[{r, cells:Map(name → values)}], names, clash}: clash counts the cells more than one value lands in */
function pivotGroups(d,o){
  const k=ids(d,o.cols)[0],cs=pivotKeys(d,o),G=new Map(),order=[],names=[],seen=new Set();let clash=0;
  for(const r of d.rows){
    if(rowBlank(d,r)){order.push({r,cells:null});continue}
    const q=rowKey(d,r,cs);let g=G.get(q);if(!g){g={r,cells:new Map()};G.set(q,g);order.push(g)}
    const x=r.v[o.val]??'',nb=blank(r.v[k]);if(nb&&blank(x))continue;
    const n=nb?(o.blank||'-'):exact(r.v[k]).replace(/\n/g,' ');if(!seen.has(n)){seen.add(n);names.push(n)}
    let l=g.cells.get(n);if(!l)g.cells.set(n,l=[]);if(!blank(x)){l.push(x);if(l.length===2)clash++}
  }
  return {order,names,clash};
}
function pivotPlan(d,o){const k=ids(d,o.cols)[0];if(!colOf(d,k)||!colOf(d,o.val)||k===o.val)return {rows:d.rows.length,names:[],clash:0};const g=pivotGroups(d,o);return {rows:g.order.length,names:g.names,clash:g.clash}}
/* ---------- columns to rows: which columns read like one measure under many names ---------- */
const isMonName=n=>{const s=thDigits(tidy(n)).replace(/[\d\s\/\-'’]+/g,' ').trim();return !!s&&!s.includes(' ')&&monOf(s)[0]>0};
const isYearName=n=>/^(?:ปี|พ\.?\s?ศ\.?|ค\.?\s?ศ\.?|fy|year)?\s*(?:19|20|25)\d\d$/i.test(thDigits(tidy(n)));
function turnGuess(d){
  const of=f=>d.cols.filter(c=>f(c.name)).map(c=>c.id);let t=of(isMonName);if(t.length>=2)return {turn:t,kind:'month'};
  t=of(isYearName);if(t.length>=2)return {turn:t,kind:'year'};
  t=of(n=>/\d/.test(n)&&!!readDate(n)&&!isYearName(n));if(t.length>=2)return {turn:t,kind:'date'};
  const g=new Map();for(const c of d.cols){if(!/\d/.test(c.name)||c.auto)continue;const k=thDigits(c.name).replace(/\d+/g,'#');(g.get(k)||g.set(k,[]).get(k)).push(c.id)}
  t=[...g.values()].sort((a,b)=>b.length-a.length)[0];return {turn:t&&t.length>=3?t:[],kind:'other'};
}

/* ---------- numbers: lowest, highest, and the ones far from the rest ----------
   Sizes are compared, not gaps: a salary with one zero too many is ten times its neighbours, so
   positive numbers are measured on a log scale. Far is three times the middle half's width past it,
   and never less than three times the size. More than a few such values are a spread, not mistakes. */
/* A total is not a mistake: its row is left out of the measure. */
const SUMR=new WeakMap(),sumRows=d=>{let s=SUMR.get(d);if(!s){s=new Set();for(const r of d.rows)if(isSum(d,r))s.add(r.id);SUMR.set(d,s)}return s};
const NST=new WeakMap();
function numStats(doc,id){
  let M=NST.get(doc);if(!M)NST.set(doc,M=new Map());if(M.has(id))return M.get(id);
  const a=[],tot=sumRows(doc);for(const r of doc.rows){if(tot.has(r.id))continue;const v=r.v[id];if(typeof v==='number'){if(isFinite(v))a.push([v,show(v)])}else if(typeof v==='string'&&!blank(v)&&!lead0(v)){const n=parseNum(v);if(n!=null)a.push([n,tidy(v)])}}
  let s=null;
  if(a.length){a.sort((x,y)=>x[0]-y[0]);const q=(l,p)=>{const i=(l.length-1)*p,f=Math.floor(i);return l[f]+(l[Math.min(f+1,l.length-1)]-l[f])*(i-f)},n=a.map(x=>x[0]);
    s={n:n.length,min:n[0],max:n[n.length-1],med:q(n,.5),far:new Set()};
    if(n.length>=8){const far=[],pos=a.filter(x=>x[0]>0);
      if(pos.length>=n.length*.95){const L=pos.map(x=>Math.log10(x[0])),q1=q(L,.25),q3=q(L,.75),w=Math.max(3*(q3-q1),Math.log10(3));pos.forEach((x,i)=>{if(L[i]>q3+w||L[i]<q1-w)far.push(x)});for(const x of a)if(x[0]<0)far.push(x)}
      else{const q1=q(n,.25),q3=q(n,.75),w=3*Math.max(q3-q1,(Math.abs(q1)+Math.abs(q3))/4);if(w>0)for(const x of a)if(x[0]>q3+w||x[0]<q1-w)far.push(x)}
      if(far.length<=Math.max(3,n.length*.02)&&far.length<=n.length*.25)s.far=new Set(far.map(x=>x[1]))}}
  M.set(id,s);return s;
}
const isMeasure=p=>!!p.filled&&p.type!=='date'&&(p.num+p.numT)/p.filled>=.8&&!/^(id|phone|thid|card|bank|enc)$/.test(p.kind||'');

/* ---------- after masking: who can still be picked out ----------
   A column describes a person when someone outside could know it: a department, a title, an age, a
   date. A name or a code is not counted, it is protected or it is not; nor is a measure, or a text
   whose values hardly repeat, a note or a time spent. A row no other row matches on all of them stands out. ARX calls these sample uniques. */
const NOTQ=/^(email|phone|card|bank|thid|id|name|nick|line|enc|text|salary|health)$/;
function isQuasi(p){if(!p||!p.filled||NOTQ.test(p.kind||''))return false;if(p.kind==='birth'||p.kind==='address'||p.type==='date')return true;if((p.num+p.numT)/p.filled>=.8)return p.uniq<=20&&p.uniq/p.filled<=.5;return p.uniq/p.filled<=.6}
function standOut(doc,skip){
  const P=profile(doc),cs=doc.cols.filter(c=>!skip?.has(c.id)&&isQuasi(P.get(c.id))).map(c=>c.id),g=new Map(),rows=[];if(!cs.length)return {cols:cs,rows};
  for(const r of doc.rows){if(cs.every(i=>blank(r.v[i])))continue;const k=rowKey(doc,r,cs,norm),l=g.get(k);l?l.push(r):g.set(k,[r])}
  for(const l of g.values())if(l.length===1)rows.push(l[0]);return {cols:cs,rows};
}

/* what one sheet has that another has not */
function diff(a,b,limit=Infinity){
  const A=new Set(a.cols.map(c=>c.id)),both=b.cols.filter(c=>A.has(c.id)).map(c=>c.id),B=new Map(b.rows.map(r=>[r.id,r])),aff=[];let cells=0,gone=0;
  for(const r of a.rows){const n=B.get(r.id);if(!n){gone++;aff.push(r);continue}if(n===r)continue;let k=0;for(const id of both)if(!same(r.v[id],n.v[id]))k++;if(k)cells+=k;if(k)aff.push(r)}
  const bi=new Set(b.cols.map(c=>c.id)),add=b.cols.filter(c=>!A.has(c.id)),drop=a.cols.filter(c=>!bi.has(c.id));
  return {cells,gone,added:b.rows.length-(a.rows.length-gone),colsAdd:add,colsGone:drop,aff,next:B};
}

/* ---------- what a column holds ---------- */
const HX={
  email:/e-?mail|อีเมล/i,thid:/national\s*id|citizen|บัตรประชาชน|บัตร\s*ปชช|ประจำตัวประชาชน|passport|หนังสือเดินทาง|\bssn\b|tax\s*id|ผู้เสียภาษี/i,
  phone:/phone|mobile|\btel\b|โทร|มือถือ|เบอร์/i,birth:/birth|\bdob\b|วันเกิด|^อายุ|^age$/i,salary:/salary|wage|income|เงินเดือน|ค่าจ้าง|รายได้|bonus|โบนัส/i,
  bank:/bank\s*acc|account\s*(no|num)|เลขที่บัญชี|เลขบัญชี/i,line:/line\s*id|^line$|ไลน์/i,nick:/nick|ชื่อเล่น/i,
  name:/name|ชื่อ|สกุล|contact person|ผู้ติดต่อ/i,notname:/file|user ?name|company|course|product|brand|project|event|department|dept|team|unit|column|sheet|group|บริษัท|หลักสูตร|สินค้า|โครงการ|ไฟล์|หน่วยงาน|ฝ่าย|แผนก|กิจกรรม|ทีม|กลุ่ม|วิชา|สาขา/i,
  address:/address|ที่อยู่|street|ถนน/i,health:/blood|disease|allerg|medical|โรค|แพ้อาหาร|แพ้ยา|กรุ๊ปเลือด|หมู่เลือด|สุขภาพ/i,
  id:/(^|[^a-z])(id|eid|code|sku|no)([^a-z]|$)|employee\s*(no|num)|รหัส|เลขที่|เลขทะเบียน/i,date:/date|\bday\b|วันที่|วัน/i
};
const PROF=new WeakMap();
function profile(doc){
  let P=PROF.get(doc);if(P)return P;P=new Map();
  for(const c of doc.cols)P.set(c.id,{id:c.id,name:c.name,filled:0,num:0,date:0,str:0,numT:0,pct:0,lead0:0,dateT:0,dmy:0,mdy:0,amb:0,be4:0,ce4:0,beA:0,y2:0,ys:[],span:0,yrs:0,score:0,html:0,mail:0,mon:0,be:0,email:0,at:0,phone:0,d13:0,card:0,dur:0,contact:0,title:0,enc:0,len:0,vals:new Map()});
  for(const r of doc.rows)for(const c of doc.cols){
    const v=r.v[c.id];if(blank(v))continue;const p=P.get(c.id);p.filled++;const s=show(v),k=typeof v==='string'?tidy(v):s;p.len+=s.length;
    p.vals.set(k,(p.vals.get(k)||0)+1);
    if(typeof v==='number'){p.num++;const t=String(v);if(/^\d{13}$/.test(t))p.d13++;if(v>=2e7&&v<1e9&&/^(2\d{7}|[3-57]\d{7}|[689]\d{8})$/.test(t))p.phone++;continue}
    if(isD(v)){p.date++;if(v.getUTCFullYear()>2400)p.be++;continue}
    if(typeof v!=='string')continue;if(isEnc(v)){p.enc++;continue}p.str++;
    if(v.includes('&')||v.includes('<')){if(isHtml(v))p.html++}
    if(v.includes('@')){p.at++;if(cleanMail(v)!==v)p.mail++;if(/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(k))p.email++}
    if(/[\d\u0E50-\u0E59]/.test(v)){
      if(v.length<34){if(lead0(v))p.lead0++;if(parseNum(v)!=null){p.numT++;if(/%\s*$/.test(v))p.pct++}if(thPhone(v))p.phone++;const dg=k.replace(/[\s-]/g,'');if(/^\d{13}$/.test(dg)&&/^\d[\d\s-]*$/.test(k))p.d13++;if(/^\d{15,19}$/.test(dg)&&luhn(dg))p.card++}
      if(v.length<50){const o=readDate(v);if(o&&!(o.y2&&!o.mon&&o.sep!=='/'&&!HX.date.test(c.name))){p.dateT++;if(o.dmy)p.dmy++;if(o.mdy)p.mdy++;if(o.amb)p.amb++;if(o.be)p.be4++;if(o.y2&&!o.mon)p.y2++;if(!o.y2){if(!o.be)p.ce4++;p.ys.push(o.v.getUTCFullYear())}if(o.be&&o.amb)p.beA++;if(o.mon)p.mon++}
        else if(parseDur(thDigits(v))!=null)p.dur++;if(timeSpan(v))p.span++;else if(yearsOf(v)!=null)p.yrs++;else if(SCORE.test(v)&&v.length<40)p.score++}
      if(v.length>14&&hasContact(v))p.contact++;
    }else if(v.length>14&&v.includes('@')&&hasContact(v))p.contact++;
    if(splitTitle(v))p.title++;
  }
  for(const p of P.values()){if(p.ys.length)p.midY=p.ys.sort((a,b)=>a-b)[p.ys.length>>1];p.uniq=p.vals.size;p.kind=kindOf(p);p.type=typeOf(p)}
  PROF.set(doc,P);return P;
}
function typeOf(p){if(!p.filled)return 'empty';if(p.date/p.filled>=.8)return 'date';if(p.num/p.filled>=.8)return 'num';return p.num+p.date>0&&p.str>0?'mixed':'text'}
function kindOf(p){
  const h=p.name,n=p.filled||1;if(!p.filled)return null;
  if(p.enc/n>.5)return 'enc';
  if(p.email/n>.6||(HX.email.test(h)&&p.at/n>.4))return 'email';
  if(HX.thid.test(h)||p.d13/n>.6)return 'thid';
  if(p.card/n>.6)return 'card';
  if(HX.bank.test(h))return 'bank';
  if(HX.phone.test(h)||(p.phone/n>.7&&!HX.id.test(h)&&!HX.date.test(h)&&p.lead0/n>.5))return 'phone';
  if(HX.birth.test(h))return 'birth';if(HX.salary.test(h))return 'salary';if(HX.line.test(h))return 'line';if(HX.nick.test(h))return 'nick';
  if(HX.health.test(h))return 'health';
  if(HX.address.test(h))return 'address';
  if((HX.name.test(h)&&!HX.notname.test(h)&&!/^(id|code|รหัส)/i.test(h)&&p.num<n*.5)||p.title/n>.5)return 'name';
  if(HX.id.test(h)&&p.date<n*.5&&p.dateT<n*.5)return 'id';
  if(p.contact>0)return 'text';
  return null;
}
const SENSITIVE={email:'partial',phone:'partial',card:'partial',bank:'partial',thid:'enc',id:'enc',name:'pseudo',nick:'redact',line:'redact',address:'redact',birth:'year',salary:'band',health:'redact',text:'scrub'};
const suggest=p=>p.kind==='birth'&&p.num>p.date&&p.num>p.dateT?'band':p.kind==='id'&&p.uniq/p.filled<.2?'keep':SENSITIVE[p.kind]||'keep';

/* ---------- the same column under another name ----------
   A guess a person confirms: the column of `doc` most like `name`, or null. kind: what the other file's column holds. */
const HKIND=n=>['email','thid','bank','phone','birth','salary','line','nick','address'].find(k=>HX[k].test(n))||(HX.name.test(n)&&!HX.notname.test(n)&&!/^(id|code|รหัส)/i.test(n)?'name':HX.id.test(n)?'id':null);
const bare=n=>fp(String(n).replace(/\s*[(\[（][^)\]）]*[)\]）]\s*/g,' '));
function guessCol(name,doc,taken=new Set(),kind=HKIND(name)){
  const P=profile(doc),a=bare(name),free=doc.cols.filter(c=>!taken.has(c.id)),of=c=>P.get(c.id).kind||HKIND(c.name),alike=kind?free.filter(c=>of(c)===kind).length:0;let best=null,bs=0;
  for(const c of free){const b=bare(c.name);let s=0;if(a&&a===b)s=1;else if(a.length>=4&&b.length>=4&&(a.includes(b)||b.includes(a)))s=.8;else if(a&&b){const m=Math.max(a.length,b.length);if(m>=5){const l=1-lev(a,b,Math.floor(m*.35))/m;if(l>=.65&&a.replace(/\D/g,'')===b.replace(/\D/g,''))s=l}}
    const k=of(c);if(kind&&k===kind)s=Math.max(s,alike===1?.7:0)+.05;else if(kind&&k&&k!==kind)s-=.3;
    if(s>bs){bs=s;best=c.id}}
  return bs>=.6?best:null;
}
/* ---------- what is wrong with a sheet ----------
   auto  changes how a value is written, never what it says. Ticked.
   ask   drops or guesses something. Left for a person to tick.
   look  cannot be fixed by a rule. Shown only. */
const ORDER=['rephead','notes','section','unmerge','group','html','tidy','mail','thai','thdig','br','err','ph','be','swapdm','date','years','score','num','dur','tspan','phone','title','variants','erows','ecols','ecolsN','hid','sum','dupe'];
function* findIssues(doc){
  const P=profile(doc),ps=[...P.values()];yield null;
  const made=(id,sev,op,unit,cols)=>{
    const nx=run(doc,op),d=nx===doc?null:diff(doc,nx);if(!d)return null;
    const n=unit==='rows'?d.gone:unit==='cols'?d.colsGone.length:unit==='hid'?d.gone+d.colsGone.length:d.cells;if(!n)return null;
    let ex=null;if(unit==='cells'){for(const r of d.aff){const m=d.next.get(r.id);for(const c of doc.cols)if(m&&!same(r.v[c.id],m.v[c.id])){const e={a:r.v[c.id],b:m.v[c.id],c:c.id};const w=q=>(show(q.a)===show(q.b)?100:0)+(show(q.a).length>34?10:0);if(!ex||w(e)<w(ex))ex=e;break}if(ex&&show(ex.a)!==show(ex.b)&&show(ex.a).length<=34)break}}
    const touched=unit==='cells'?doc.cols.filter(c=>d.aff.some(r=>{const m=d.next.get(r.id);return m&&!same(r.v[c.id],m.v[c.id])})).map(c=>c.id):unit==='cols'?d.colsGone.map(c=>c.id):[];
    return {id,sev,op,unit,n,ex,cols:touched,names:unit==='cols'?d.colsGone.map(c=>c.name):null};
  };
  const strs=doc.rows.length*doc.cols.length>0;
  if(!strs)return;
  const has=f=>ps.filter(f).map(p=>p.id);
  let x;
  if(doc.merges?.length&&(x=made('unmerge','ask',{op:'unmerge'},'cells')))yield x;
  const W=build.words||{};
  {const g=groupCols(doc);if(g.length&&(x=made('group','ask',{op:'group',cols:g},'cells')))yield x}
  if(x=made('rephead','ask',{op:'rephead'},'rows'))yield x;
  {const {section,notes}=loose(doc);if(section.size)yield {id:'section',sev:'ask',op:{op:'section',name:W.group||'Group'},unit:'rows',n:section.size,ex:{a:[...section.values()][0]},cols:[]};
   if(notes.size){const r=doc.rows.find(r=>notes.has(r.id));yield {id:'notes',sev:'ask',op:{op:'notes'},unit:'rows',n:notes.size,ex:{a:r.v[filledOf(doc,r)[0]]},cols:[]}}}yield null;
  {const h=has(p=>p.html>0);if(h.length&&(x=made('html','ask',{op:'html',cols:h},'cells')))yield x}
  {const m=has(p=>p.kind==='email'&&p.mail>0);if(m.length&&(x=made('mail','auto',{op:'mail',cols:m},'cells')))yield x}
  if(x=made('tidy','auto',{op:'tidy',cols:'*'},'cells'))yield x;yield null;
  if(x=made('thai','auto',{op:'thai',cols:'*'},'cells'))yield x;
  if(x=made('thdig','auto',{op:'thdig',cols:'*'},'cells'))yield x;yield null;
  if(x=made('br','ask',{op:'br',cols:'*'},'cells'))yield x;
  if(x=made('err','ask',{op:'err',cols:'*'},'cells'))yield x;
  if(x=made('ph','ask',{op:'ph',cols:'*'},'cells'))yield x;yield null;
  const be=has(p=>p.be>0);if(be.length&&(x=made('be','auto',{op:'be',cols:be},'cells')))yield x;
  const dates=ps.filter(p=>p.str>0&&p.dateT/p.str>=.6&&p.dateT+p.date>=2&&!/^(id|phone|thid)$/.test(p.kind||''));
  const sure=dates.filter(p=>(!p.amb||(p.dmy+p.beA>0)!==p.mdy>0)&&!(p.y2&&!(p.be4>0!==p.ce4>0))&&!swapped(doc,p)),unsure=dates.filter(p=>!sure.includes(p));
  for(const p of dates)if(swapped(doc,p)&&(x=made('swapdm','ask',{op:'swapdm',cols:[p.id]},'cells'))){x.key='swapdm'+p.id;yield x}
  if(sure.length&&(x=made('date','auto',{op:'date',cols:sure.map(p=>p.id),order:'auto',y2:'auto'},'cells')))yield x;
  if(unsure.length&&(x=made('dateq','ask',{op:'date',cols:unsure.map(p=>p.id),order:'auto',y2:'auto'},'cells')))yield x;yield null;
  const nums=has(p=>p.str>0&&p.numT>0&&(p.numT+p.num)/p.filled>=.8&&!p.lead0&&!/^(id|phone|thid|card|bank)$/.test(p.kind||'')&&p.dateT<p.numT);
  if(nums.length&&(x=made('num','auto',{op:'num',cols:nums},'cells')))yield x;
  const dur=has(p=>p.str>1&&p.dur/p.str>=.7&&p.numT<p.str*.5);if(dur.length&&(x=made('dur','ask',{op:'dur',cols:dur,unit:W.min},'cells')))yield x;
  const yrs=has(p=>p.yrs>1&&p.yrs/p.str>=.7&&p.numT<p.str*.3);if(yrs.length&&(x=made('years','ask',{op:'years',cols:yrs,unit:W.year},'cells')))yield x;
  const one=p=>{const m=new Map(),n=new Map();for(const s of p.vals.keys()){const q=s.match(SCORE);if(!q)continue;const l=norm(q[2]);if((m.has(q[1])&&m.get(q[1])!==l)||(n.has(l)&&n.get(l)!==q[1]))return false;m.set(q[1],l);n.set(l,q[1])}return m.size>1&&m.size<=11};
  const sco=has(p=>p.score>3&&p.score/p.str>=.8&&p.uniq<=14&&one(p));if(sco.length&&(x=made('score','ask',{op:'score',cols:sco},'cells')))yield x;
  for(const p of ps)if(p.span>1&&p.span/p.filled>=.6&&!doc.cols.some(c=>c.name===`${p.name} ${(W.span||['start'])[0]}`)){const nx=run(doc,{op:'tspan',cols:[p.id]}),s=[...p.vals.keys()].find(timeSpan);if(nx!==doc)yield {id:'tspan',key:'tspan'+p.id,sev:'ask',op:{op:'tspan',cols:[p.id],names:W.span},unit:'cells',n:p.span,cols:[p.id],ex:{a:s,b:timeSpan(s).slice(0,2).join('  ')}}}
  for(const p of ps)if(p.kind==='id'&&p.num>0&&p.lead0>1){const z=[...p.vals.keys()].filter(lead0),len=new Set(z.map(s=>s.length));let fit=true;for(const r of doc.rows){const v=r.v[p.id];if(typeof v==='number'&&String(v).length<[...len][0]-3){fit=false;break}}if(len.size===1&&fit&&(x=made('zero','ask',{op:'pad',cols:[p.id],len:[...len][0]},'cells'))){x.key='zero'+p.id;yield x}}
  const ph=ps.filter(p=>p.kind==='phone'&&p.phone>0);
  for(const p of ph){const c={dash:0,plain:0,e164:0};for(const [s,n] of p.vals){const t=thPhone(s);if(t)for(const f in c)if(fmtPhone(t,f)===s)c[f]+=n}const f=c.plain>c.dash?'plain':c.e164>c.dash?'e164':'dash';
    if(x=made('phone','ask',{op:'phone',cols:[p.id],fmt:f},'cells')){x.key='phone'+p.id;yield x}}
  yield null;
  for(const p of ps)if(p.kind==='name'&&p.title>0&&p.title/p.filled>=.2&&(x=made('title','ask',{op:'title',cols:[p.id],mode:'col'},'cells'))){x.key='title'+p.id;yield x}
  if(x=made('variants','ask',{op:'variants',cols:'*'},'cells'))yield x;yield null;
  if(x=made('erows','auto',{op:'erows'},'rows'))yield x;
  if(x=made('ecols','auto',{op:'ecols',named:true},'cols'))yield {...x,id:'ecols',op:{op:'ecols',named:true}};
  const en=doc.cols.filter(c=>!c.auto&&!P.get(c.id).filled);if(en.length&&en.length<doc.cols.length)yield {id:'ecolsN',sev:'ask',op:{op:'drop',cols:en.map(c=>c.id)},unit:'cols',n:en.length,cols:en.map(c=>c.id),names:en.map(c=>c.name)};
  if(x=made('hid','ask',{op:'hid'},'hid'))yield {...x,unit:'hid',names:doc.cols.filter(c=>c.hidden).map(c=>c.name)};
  if(x=made('sum','ask',{op:'sum'},'rows'))yield x;
  if(x=made('dupe','ask',{op:'dupe'},'rows'))yield x;yield null;
  /* look */
  const look=function(id,p,test){let n=0,ex=null;for(const [s,k] of p.vals)if(test(s)){n+=k;ex??=s}return n?{id,key:id+p.id,sev:'look',unit:'cells',n,cols:[p.id],col:p.name,ex:{a:ex},test:(r,c)=>c===p.id&&!blank(r.v[c])&&test(exact(r.v[c]))}:null};
  for(const p of ps){
    if(p.kind==='email'&&(x=look('email',p,s=>!emailOK(cleanMail(s))&&!isPH(s)&&!XERR.test(s))))yield x;
    if(p.kind==='phone'&&p.phone/p.filled>.3&&(x=look('phonebad',p,s=>!phones(s)&&!/^\+(?!66)/.test(s)&&!isPH(s)&&!XERR.test(s))))yield x;
    if(p.kind==='thid'&&p.d13/p.filled>.4&&(x=look('thid',p,s=>/^[\d\s-]{11,20}$/.test(s)&&!thIdOK(s))))yield x;
    if(!p.kind&&p.num>0&&(p.num+p.numT)/p.filled>=.8&&p.str>p.numT&&(x=look('odd',p,s=>parseNum(s)==null&&!isPH(s)&&!XERR.test(s))))yield x;
    if(isMeasure(p)){const s=numStats(doc,p.id);if(s?.far.size&&(x=look('far',p,k=>s.far.has(k))))yield x}
    if(/^(id|email|thid)$/.test(p.kind||'')&&p.filled>=5&&p.uniq<p.filled&&p.uniq/p.filled>=.8){const d=new Set([...p.vals].filter(([,n])=>n>1).map(([s])=>s));if(d.size){let n=0;for(const s of d)n+=p.vals.get(s);yield {id:'dupkey',key:'dupkey'+p.id,sev:'look',unit:'rows',n,cols:[p.id],col:p.name,ex:{a:[...d][0]},test:(r,c)=>c===p.id&&d.has(exact(r.v[c]??'')),group:p.id}}}
    if(isCat(p)&&p.uniq<=200){const near=nearSpellings(doc,p.id);if(near.length)yield {id:'near',key:'near'+p.id,sev:'look',unit:'near',n:near.length,cols:[p.id],col:p.name,ex:{pair:near[0].list.slice(0,2).map(x=>x[0])},test:(r,c)=>c===p.id&&near.some(g=>g.list.some(([v])=>v===r.v[c]))}}
    yield null;
  }
}
const allIssues=doc=>[...findIssues(doc)].filter(Boolean);

/* ---------- reading files ---------- */
function decode(buf){
  const u=new Uint8Array(buf);
  if(u[0]===0xFF&&u[1]===0xFE)return [new TextDecoder('utf-16le').decode(u),'UTF-16'];
  if(u[0]===0xFE&&u[1]===0xFF)return [new TextDecoder('utf-16be').decode(u),'UTF-16'];
  try{return [new TextDecoder('utf-8',{fatal:true}).decode(u),'UTF-8']}catch(e){return [new TextDecoder('windows-874').decode(u),'TIS-620']}
}
function sniff(text){const head=text.slice(0,20000);let bestD=',',bestS=-1;for(const d of[',','\t',';','|']){const w=parseCSV(head,d,12).map(r=>r.length),m=Math.max(...w,1);if(m<2)continue;const s=w.filter(x=>x===m).length/w.length*10+Math.min(m,9)*.1;if(s>bestS){bestS=s;bestD=d}}return bestD}
function parseCSV(t,d,max=Infinity){
  const out=[];let row=[],f='',q=false,i=0;const n=t.length;if(t.charCodeAt(0)===0xFEFF)i=1;
  for(;i<n;i++){const c=t[i];
    if(q){if(c==='"'){if(t[i+1]==='"'){f+='"';i++}else q=false}else f+=c}
    else if(c==='"'&&f==='')q=true;
    else if(c===d){row.push(f);f=''}
    else if(c==='\n'||c==='\r'){if(c==='\r'&&t[i+1]==='\n')i++;row.push(f);out.push(row);row=[];f='';if(out.length>=max)return out}
    else f+=c}
  if(f!==''||row.length){row.push(f);out.push(row)}return out;
}
/* A text file holds no types. A column becomes numbers only when nothing in it can be lost by it. */
function typeText(doc){
  const P=profile(doc),cs=doc.cols.filter(c=>{const p=P.get(c.id);return p.str>0&&p.numT===p.str&&!p.lead0&&!p.pct&&!/^(id|phone|thid|card|bank)$/.test(p.kind||'')&&[...p.vals.keys()].every(s=>/^-?\d+(\.\d+)?$/.test(s))}).map(c=>c.id);
  return cs.length?mapCells(doc,cs,x=>typeof x==='string'&&!blank(x)?parseNum(x)??undefined:undefined):doc;
}
/* ---------- finding the table in a sheet ----------
   A sheet made by hand holds title lines, two-row headers, a side table, notes and a second table
   below. findTables cuts it into {r0,r1,c0,c1,head,depth,from,cells}, positions in the sheet, both
   ends included; `main` marks the biggest. head -1: no row of names. */
const cellKind=v=>blank(v)||isPH(v)?'':typeof v==='number'?'n':isD(v)?'d':typeof v==='boolean'?'b':parseNum(v)!=null?'n':readDate(v)?'d':'x';
function coverOf(g){
  const a=g.aoa,down=new Map(),wide=new Map();
  for(const m of g.merges||[]){const e=Math.min(m.r1,a.length-1);if(blank(a[m.r0]?.[m.c0]))continue;
    for(let r=m.r0+1;r<=e;r++)(down.get(r)||down.set(r,new Set()).get(r)).add(m.c0);
    if(m.c1>m.c0)for(let r=m.r0;r<=e;r++){let w=wide.get(r);if(!w)wide.set(r,w=new Map());for(let c=m.c0+1;c<=m.c1;c++)w.set(c,m)}}
  return {down,wide};
}
/* Years, 1 2 3 and the like name columns even though they are numbers. */
function isSeries(r,c0,c1){
  const n=[];for(let c=c0;c<=c1;c++)if(typeof r[c]==='number')n.push(r[c]);else if(typeof r[c]==='string'&&/^\s*(19|20|25)\d\d\s*$/.test(r[c]))n.push(+r[c]);
  if(n.length<3||!n.every(Number.isInteger))return false;
  const year=n.every(x=>(x>=1990&&x<=2100)||(x>=2530&&x<=2600)),step=n.slice(1).every((x,i)=>x-n[i]===1);
  return (year&&new Set(n).size===n.length)||step;
}
function headIn(g,R,cov){
  const a=g.aoa,{r0,r1,c0,c1}=R,K=new Map(),kind=(r,c)=>{let k=K.get(r);if(!k)K.set(r,k=[]);return k[c]??=cellKind(a[r]?.[c])};
  const n=r=>{let k=0;for(let c=c0;c<=c1;c++)if(!blank(a[r]?.[c]))k++;return k};
  if(r1<=r0)return {head:r0,depth:1,from:r0+1,weak:true};
  const stop=Math.min(r0+25,r1-1);let first=-1;
  const below=i=>{ // what each column mostly holds under row i, and how many columns hold anything
    const m=[];let used=0;for(let c=c0;c<=c1;c++){const q={x:0,n:0,d:0,b:0};let t=0;for(let r=i+1;r<=Math.min(r1,i+40);r++){const k=kind(r,c);if(k){q[k]++;t++}}if(t)used++;m[c]=!t?'':q.n>t*.5?'n':q.d>t*.5?'d':q.x>=t*.5?'x':'?'}
    return {m,used};
  };
  for(let i=r0;i<=stop;i++){
    const k=n(i);if(!k)continue;if(first<0&&k>1)first=i;
    const {m,used}=below(i);if(!used)break;
    const series=isSeries(a[i],c0,c1);let head=0,diff=0,clash=0,rest=0;
    for(let c=c0;c<=c1;c++){const v=a[i][c];if(blank(v)){if(/[nd]/.test(m[c]||''))rest++;continue}
      const t=kind(i,c)||'x';if(t==='x'){head++;if(/[nd]/.test(m[c]))diff++}else if(t!==m[c]||(series&&t==='n'))head++;else clash++}
    const cover=k/used;
    if(k<2&&used>1&&!(diff===1&&used<=4))continue;
    if(head/k<.7||clash*2>diff&&clash>0)continue;
    if(cover>=.6||(cover>=.3&&diff>=2&&diff/k>=.2)||(cover>=.4&&diff+rest>0&&k>=2)||(k>=2&&diff===k&&diff>=2)){
      return {...spanHead(g,R,cov,i,kind,m),weak:cover<.6&&diff<2};
    }
  }
  if(first<0){let f=r0;while(f<r1&&!n(f))f++;return {head:-1,depth:0,from:f,weak:true}}
  const row=a[first],nd=row.some((v,c)=>c>=c0&&c<=c1&&/[nd]/.test(kind(first,c)));
  return nd&&r1>first?{head:-1,depth:0,from:first,weak:true}:{head:first,depth:1,from:first+1,weak:true};
}
/* A header of more than one row: merged downwards, grouped by a wide cell above, stepped, or in two languages. */
function spanHead(g,R,cov,h,kind,m){
  const a=g.aoa,{r0,r1,c0,c1}=R;let top=h,bot=h;
  const has=(r,c)=>!blank(a[r]?.[c]);
  for(const x of g.merges||[])if(x.r0<=h&&x.r0>=h-2&&x.r0>=r0&&x.c0>=c0&&x.c1<=c1&&x.r1>x.r0&&x.r1-x.r0<=3&&x.r1>=h&&x.r1<r1&&has(x.r0,x.c0)){top=Math.min(top,x.r0);bot=Math.max(bot,x.r1)}
  const only=r=>{for(let c=c0;c<=c1;c++){const k=kind(r,c);if(has(r,c)&&k!=='x'&&k!=='')return isSeries(a[r],c0,c1);}return true};
  for(let r=top-1;r>=Math.max(r0,top-2);r--){
    const cells=[];for(let c=c0;c<=c1;c++)if(has(r,c))cells.push(c);if(!cells.length||!only(r))break;
    const w=(g.merges||[]).filter(x=>x.r0===r&&x.r1<h&&x.c1>x.c0&&x.c0>=c0&&x.c0<=c1&&has(r,x.c0)),all=c1-c0+1;
    const group=w.some(x=>x.c1-x.c0+1<all*.8)&&cells.every(c=>w.some(x=>x.c0===c)||!has(h,c)||cells.length>1);
    const step=cells.every(c=>!has(h,c)&&/[nd]/.test(m[c]||''));
    if(!group&&!step)break;top=r;
  }
  if(bot===h&&h+2<=r1){ // a wide cell in the row itself, or a second row of words over numbers
    const w=(g.merges||[]).some(x=>x.r0===h&&x.r1===h&&x.c1>x.c0&&x.c0>=c0&&x.c1<=c1&&x.c1-x.c0+1<(c1-c0+1)*.8&&has(h,x.c0)&&Array.from({length:x.c1-x.c0+1},(_,i)=>has(h+1,x.c0+i)).filter(Boolean).length>1);
    let k=0,t=0,diff=0;for(let c=c0;c<=c1;c++)if(has(h+1,c)){k++;if((kind(h+1,c)||'')==='x'){t++;let nd=0,q=0;for(let r=h+2;r<=Math.min(r1,h+30);r++){const z=kind(r,c);if(z){q++;if(z!=='x')nd++}}if(q>=2&&nd>q*.6)diff++}}
    let hk=0;for(let c=c0;c<=c1;c++)if(has(h,c))hk++;
    if(k&&t===k&&((w&&k>=2)||(k>=hk*.6&&diff>=2&&diff>=k*.15)))bot=h+1;
  }
  let from=bot+1;while(from<r1&&Array.from({length:c1-c0+1},(_,i)=>a[from]?.[c0+i]).every(blank))from++;
  return {head:top,depth:bot-top+1,from};
}
function findTables(g){
  const a=g.aoa,H=a.length;let W=0;for(const r of a)if(r.length>W)W=r.length;
  if(!H||!W)return [];
  const cov=coverOf(g),colN=new Int32Array(W),rowN=new Int32Array(H);
  for(let r=0;r<H;r++)for(let c=0;c<a[r].length;c++)if(!blank(a[r][c])){colN[c]++;rowN[r]++}
  let cF=0;while(cF<W&&!colN[cF])cF++;let cL=W-1;while(cL>cF&&!colN[cL])cL--;
  let end=H-1;while(end>0&&!rowN[end])end--;if(!rowN[end])return [];
  const held=new Set();for(const [,s] of cov.down)for(const c of s)held.add(c);
  const segs=[];for(let c=cF;c<=cL;c++){if(!colN[c]&&!held.has(c))continue;let e=c;while(e+1<=cL&&(colN[e+1]||held.has(e+1)))e++;segs.push({c0:c,c1:e});c=e}
  const inRow=(r,s)=>{let n=0;const row=a[r],d=cov.down.get(r);for(let c=s.c0;c<=s.c1;c++)if(!blank(row[c])||d?.has(c))n++;return n};
  for(const s of segs){s.cells=0;s.rows=0;s.top=-1;s.bot=-1;const need=s.c1>s.c0?2:1;for(let r=0;r<=end;r++){const n=inRow(r,s);if(!n)continue;s.cells+=n;s.rows++;if(s.top<0&&n>=need)s.top=r;s.bot=r}if(s.top<0)s.top=s.bot}
  const apart=(p,s)=>{const q=Math.max(p.bot-p.top,s.bot-s.top)+1,o=Math.min(p.bot,s.bot)-Math.max(p.top,s.top)+1,solid=x=>x.rows/(x.bot-x.top+1)>=.8&&x.rows>=3&&x.c1>x.c0;return o/q<.6&&solid(s)&&(solid(p)||p.rows>=3)};
  const groups=[];let left=segs.slice();
  while(left.length){const p=left.reduce((x,y)=>y.cells>x.cells?y:x),i=left.indexOf(p);let lo=i,hi=i;
    const near=(x,y)=>segs.indexOf(y)-segs.indexOf(x)===1;
    while(hi+1<left.length&&near(left[hi],left[hi+1])&&!apart(p,left[hi+1]))hi++;while(lo>0&&near(left[lo-1],left[lo])&&!apart(p,left[lo-1]))lo--;
    groups.push({c0:left[lo].c0,c1:left[hi].c1});left=left.filter((_,k)=>k<lo||k>hi)}
  const out=[];
  for(const q of groups){
    const full=r=>inRow(r,q),blocks=[];for(let r=0;r<=end;r++){if(!full(r))continue;let e=r;while(e+1<=end&&full(e+1))e++;blocks.push({r0:r,r1:e});r=e}
    const tabs=[];let cur=null,names='';
    const words=r=>{const x=[];for(let c=q.c0;c<=q.c1;c++)x.push(norm(a[r]?.[c]??''));return x.join('|')};
    for(const b of blocks){
      if(cur){let hi=-1,w=0;for(let r=b.r0;r<=Math.min(b.r1,b.r0+20);r++)w=Math.max(w,full(r));
        for(let r=b.r0;r<=Math.min(b.r0+3,b.r1-1);r++){const k=full(r);if(k<2)continue;let ok=true,diff=0;
          for(let c=q.c0;c<=q.c1;c++){if(blank(a[r][c]))continue;if(cellKind(a[r][c])!=='x'){ok=false;break}let nd=0,t=0;for(let i=r+1;i<=Math.min(b.r1,r+8);i++){const z=cellKind(a[i][c]);if(z){t++;if(z!=='x')nd++}}if(t&&nd>t*.5)diff++}
          if(ok&&k>=Math.max(2,w*.6)&&diff>=1)hi=r;break}
        if(hi>=0&&words(hi)!==names){tabs.push(cur);cur={...b};names=words(hi);continue}
        cur.r1=b.r1;continue}
      cur={...b};for(let r=b.r0;r<=b.r1;r++)if(full(r)>1){names=words(r);break}
    }
    if(cur)tabs.push(cur);
    for(const x of tabs){let c0=q.c0,c1=q.c1,cells=0;const any=c=>{for(let r=x.r0;r<=x.r1;r++)if(!blank(a[r][c]))return true;return false};
      while(c0<c1&&!any(c0))c0++;while(c1>c0&&!any(c1))c1--;for(let r=x.r0;r<=x.r1;r++)for(let c=c0;c<=c1;c++)if(!blank(a[r][c]))cells++;
      out.push({r0:x.r0,r1:x.r1,c0,c1,cells})}
  }
  if(!out.length)return [];
  const main=out.reduce((x,y)=>y.cells>x.cells?y:x);
  let list=out.filter(x=>x===main||(x.cells>=6&&x.r1-x.r0>=2&&x.c1>x.c0));
  if(list.length===1)Object.assign(main,{r0:0,r1:end,c0:cF,c1:groups.length>1?main.c1:cL});
  list=list.map(x=>({...x,...headIn(g,x,cov),main:x===main}));
  for(const x of list){const body=(g.merges||[]).filter(m=>m.r0>=x.from&&m.r0<=x.r1&&m.c1>m.c0&&m.c0>=x.c0&&m.c0<=x.c1&&!blank(a[m.r0]?.[m.c0])).length,rows=x.r1-x.from+1,cols=x.c1-x.c0+1;x.form=rows>2&&body>=6&&x.cells/(rows*cols)<.35}
  return list.sort((x,y)=>x.r0-y.r0||x.c0-y.c0);
}
const mainTable=g=>{g.tables||=findTables(g);return g.tables.find(t=>t.main)||null};
const guessHeader=aoa=>{const m=mainTable({aoa});return m?m.head:0};
/* Opens on the first sheet people can see. Another is taken only when that one holds no real table. */
function pickSheet(b){
  const score=s=>{const m=mainTable(s.grid());if(!m)return 0;const rows=m.r1-m.from+1;return (rows<2||m.c1===m.c0?.1:1)*(m.form?.1:1)*m.cells};
  const vis=b.sheets.map((s,i)=>[s,i]).filter(([s])=>!s.hidden),list=vis.length?vis:b.sheets.map((s,i)=>[s,i]);
  let best=-1,bs=0;for(const [s,i] of list.slice(0,20)){const m=mainTable(s.grid()),v=score(s);if(best<0&&v>0||v>bs*4){best=i;bs=v}if(i===list[0][1]&&m&&!m.form&&m.r1-m.from>=2&&m.c1>m.c0)break}
  if(best>=0)return best;const any=b.sheets.findIndex(s=>s.grid().aoa.length);return any<0?0:any;
}
/* g = {aoa, z, merges, hidC, hidR}; head = first header row or -1; from = first data row;
   o = {c0,c1,r1,depth}: the part of the sheet to take, and how many rows the header has. */
function build(g,head,from,o={}){
  const a=g.aoa,c0=o.c0||0,depth=o.depth||1;let w=1;
  if(o.c1!=null)w=o.c1-c0+1;else for(const r of a)if(r.length-c0>w)w=r.length-c0;
  const lastRow=o.r1!=null?Math.min(o.r1,a.length-1):a.length-1;
  while(w>1){const c=c0+w-1;let any=false;for(let r=Math.max(0,head<0?from:head);r<=lastRow;r++)if(!blank(a[r]?.[c])){any=true;break}if(any)break;w--}
  const seen=new Set(),wide=depth>1?coverOf(g).wide:null;
  const nameOf=c=>{if(head<0)return '';const part=[];for(let r=head;r<head+depth;r++){let v=a[r]?.[c];if(blank(v)){const m=wide?.get(r)?.get(c);v=m&&r===m.r0?a[m.r0]?.[m.c0]:''}const s=tidy(show(v??'')).replace(/\n/g,' ');if(s&&part[part.length-1]!==s)part.push(s)}return part.join(' / ')};
  const cols=Array.from({length:w},(_,i)=>{let n=nameOf(c0+i);const auto=!n;if(auto)n=(build.colWord||'Column')+' '+(i+1);let k=n,j=2;while(seen.has(k))k=`${n} (${j++})`;seen.add(k);return {id:i,name:k,auto,z:g.z?.[c0+i],hidden:!!g.hidC?.has(c0+i)}});
  const rows=[];let end=lastRow+1;const gone=i=>{for(let j=0;j<w;j++)if(!blank(a[i]?.[c0+j]))return false;return true};while(end>from&&gone(end-1))end--;
  for(let i=from;i<end;i++){const v=Array.from({length:w},(_,j)=>a[i]?.[c0+j]??'');rows.push({id:i,v,hidden:g.hidR?.has(i)||undefined})}
  const merges=(g.merges||[]).filter(m=>m.r1>=from&&m.r0>=from&&m.r0<end&&m.c0>=c0&&m.c0<c0+w&&(m.r1>m.r0||m.c1>m.c0)).map(m=>{const cells=[];for(let r=m.r0;r<=Math.min(m.r1,end-1);r++)for(let c=m.c0;c<=Math.min(m.c1,c0+w-1);c++)if(r!==m.r0||c!==m.c0)cells.push([r,c-c0]);return {v:a[m.r0]?.[m.c0]??'',cells}}).filter(m=>!blank(m.v)&&m.cells.length);
  let doc={cols,rows,nc:w,nr:a.length+1,merges,head:head<0?null:cols.map(c=>c.name)};
  return g.text?{...typeText(doc),merges}:doc;
}
const buildTable=(g,t)=>t?build(g,t.head,t.from,t):build(g,0,1);
const DATEFMT=z=>{if(!z||typeof z!=='string'||z==='General'||z==='@')return 0;const s=z.replace(/\[[^\]]*\]/g,'').replace(/"[^"]*"/g,'').replace(/\\./g,'').split(';')[0].toLowerCase();return /[yd]/.test(s)||(/m/.test(s)&&!/[hs0#]/.test(s))?1:0};
function gridOf(ws,d1904){
  const X=globalThis.XLSX,ref=ws['!fullref']||ws['!ref'];if(!ref)return {aoa:[]};
  const R=X.utils.decode_range(ws['!ref']||ref),aoa=[],zc=[];let fm=0;
  if(ws['!data']){let last=-1,wide=-1;ws['!data'].forEach((r,i)=>{if(r)for(let c=r.length-1;c>=0;c--)if(r[c]&&r[c].t!=='z'&&r[c].v!==undefined&&r[c].v!==''){last=i;if(c>wide)wide=c;break}});R.e.r=Math.min(R.e.r,Math.max(0,last));R.e.c=Math.min(R.e.c,Math.max(0,wide))}
  for(let r=0;r<=R.e.r;r++){const row=[];const dr=ws['!data']?.[r];if(dr)for(const k of dr)if(k?.f)fm++;
    for(let c=0;c<=R.e.c;c++){const k=ws['!data']?dr?.[c]:ws[X.utils.encode_cell({r,c})];let v='';
      if(k&&k.t!=='z'){
        if(k.t==='n'){v=k.v;if(v>=1&&DATEFMT(k.z)){const q=X.SSF.parse_date_code(v,{date1904:d1904});if(q)v=new Date(Date.UTC(q.y,q.m-1,q.d,q.H,q.M,Math.round(q.S||0)))}else if(k.z&&k.z!=='General'&&k.z!=='@'){const m=zc[c]||=new Map();m.set(k.z,(m.get(k.z)||0)+1)}}
        else if(k.t==='d')v=new Date(k.v);
        else if(k.t==='e')v=k.w||'#N/A';
        else v=k.v??'';
      }
      row.push(v)}
    aoa.push(row)}
  return {aoa,fm,z:zc.map(m=>m?[...m].sort((a,b)=>b[1]-a[1])[0][0]:undefined),merges:(ws['!merges']||[]).map(m=>({r0:m.s.r,c0:m.s.c,r1:m.e.r,c1:m.e.c})),
    hidC:new Set((ws['!cols']||[]).map((c,i)=>c?.hidden?i:-1).filter(i=>i>=0)),hidR:new Set((ws['!rows']||[]).map((c,i)=>c?.hidden?i:-1).filter(i=>i>=0))};
}
/* → {name, sheets:[{name,grid(),hidden}], enc} */
function readBook(buf,name){
  const u=new Uint8Array(buf.slice?buf.slice(0,8):buf),zip=u[0]===0x50&&u[1]===0x4B,ole=u[0]===0xD0&&u[1]===0xCF;
  const htmlish=()=>/^\s*(<\?xml|<html|<!doctype|<table|<workbook)/i.test(decode(new Uint8Array(buf).slice(0,512))[0]);
  if(!zip&&!ole&&!htmlish()){const [t,enc]=decode(buf);if(/\u0000/.test(t.slice(0,2000)))throw new Error('format');const g={aoa:parseCSV(t,sniff(t)),text:true};return {name,enc,sheets:[{name:'',grid:()=>g}]}}
  const wb=globalThis.XLSX.read(new Uint8Array(buf),{type:'array',cellNF:true,cellStyles:true,dense:true,cellHTML:false});
  const d1904=!!wb.Workbook?.WBProps?.date1904;
  return {name,enc:'',sheets:wb.SheetNames.map((n,i)=>{let g;return {name:n,hidden:!!wb.Workbook?.Sheets?.[i]?.Hidden,grid:()=>g||=gridOf(wb.Sheets[n],d1904)}})};
}

/* ---------- writing files ---------- */
const csvOf=(doc,sep=',')=>[doc.cols.map(c=>c.name),...doc.rows.map(r=>doc.cols.map(c=>show(r.v[c.id])))].map(r=>r.map(s=>s.includes(sep)||/["\n\r]/.test(s)?'"'+s.replace(/"/g,'""')+'"':s).join(sep)).join('\r\n');
/* Excel counts a 29 February 1900 that never was. */
const serialOf=v=>{const n=+v/864e5+25569;return n<61?n-1:n};
const sheetName=n=>String(n||'').replace(/[\\\/?*\[\]:]/g,' ').replace(/^'+|'+$/g,'').trim().slice(0,31)||'Clean';
function bookOf(doc,log,name){
  const X=globalThis.XLSX,ws={},n=doc.rows.length,z=DF==='iso'?'yyyy-mm-dd':'dd/mm/yyyy';
  doc.cols.forEach((c,j)=>{ws[X.utils.encode_cell({r:0,c:j})]={t:'s',v:c.name};let w=[...c.name].length;
    for(let i=0;i<n;i++){const v=doc.rows[i].v[c.id];if(v===''||v==null)continue;let k;
      if(isD(v)){const tm=v.getUTCHours()||v.getUTCMinutes()||v.getUTCSeconds();k={t:'n',v:serialOf(v),z:z+(tm?' hh:mm':'')}}
      else if(typeof v==='number')k=c.z?{t:'n',v,z:c.z}:{t:'n',v};else if(typeof v==='boolean')k={t:'b',v};else k={t:'s',v:String(v).slice(0,32767),z:'@'};
      ws[X.utils.encode_cell({r:i+1,c:j})]=k;if(i<400)w=Math.max(w,Math.min(48,[...show(v)].length))}
    (ws['!cols']||=[])[j]={wch:w+2}});
  const last=X.utils.encode_cell({r:Math.max(0,n),c:Math.max(0,doc.cols.length-1)});ws['!ref']='A1:'+last;if(n)ws['!autofilter']={ref:'A1:'+last};
  const wb=X.utils.book_new();const nm=sheetName(name);X.utils.book_append_sheet(wb,ws,nm);
  if(log){const l=X.utils.aoa_to_sheet(log);l['!cols']=[{wch:6},{wch:50},{wch:50}];X.utils.book_append_sheet(wb,l,nm.toLowerCase()==='steps'?'Steps 2':'Steps')}
  return X.write(wb,{type:'array',bookType:'xlsx',compression:true});
}
const htmlOf=doc=>{const e=s=>s.replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c])).replace(/\n/g,'<br>');return '<table><tr>'+doc.cols.map(c=>`<th>${e(c.name)}</th>`).join('')+'</tr>'+doc.rows.map(r=>'<tr>'+doc.cols.map(c=>{const v=r.v[c.id];return typeof v==='number'?`<td>${v}</td>`:`<td style='mso-number-format:"\\@"'>${e(show(v))}</td>`}).join('')+'</tr>').join('')+'</table>'};
