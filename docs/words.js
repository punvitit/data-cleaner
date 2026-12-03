/* Every word on the page, Thai first, the English derived from it. Claude's draft, his to change.
   An element carries data-t="key" and takes its text here; data-t-aria sets its aria-label.
   The language and the theme are kept under the app's own keys, so the app opens the same way. */
/* The version the three new things below were written for. release.py refuses another. */
const NEWS_FOR='0.8 beta';
const WORDS={
th:{
 title:'Data Cleaner ทำความสะอาดไฟล์ Excel และ CSV',
 h:'ทำความสะอาดไฟล์ Excel และ CSV',
 lead:'ตรวจหาข้อผิดพลาดในตาราง แสดงค่าก่อนและหลังการแก้ไข แล้วบันทึกเป็นไฟล์ใหม่ โดยไฟล์ต้นฉบับยังคงเดิม',
 open:'เปิด Data Cleaner',
 download:'ดาวน์โหลด',
 dlNote:r=>`ไฟล์เดียว ขนาด ${r.size} ไม่ต้องติดตั้ง`,
 safe:'ไม่ส่งข้อมูลออกจากเครื่องนี้ และใช้ได้โดยไม่ต้องต่ออินเทอร์เน็ต',
 ver:r=>`Version ${r.version} วันที่ ${r.date}`,
 again:'Version ใหม่จะเผยแพร่ที่หน้านี้ หากต้องการใช้ Version ใหม่ กรุณาดาวน์โหลดอีกครั้ง',
 newH:r=>`มีอะไรใหม่ใน Version ${r.version}`,
 new1:'แปลงคอลัมน์เป็นแถว',
 new1p:'เปลี่ยนคอลัมน์ที่เป็นชุดเดียวกัน เช่น เดือน ให้เป็นแถว และเปลี่ยนกลับเป็นคอลัมน์ได้',
 new2:'ตัวเลขที่ต่างจากค่าอื่นมาก',
 new2p:'แสดงค่าต่ำสุด ค่าสูงสุด และตัวเลขที่ต่างจากค่าอื่นมากในแต่ละคอลัมน์ เพื่อให้ตรวจสอบก่อนนำไปใช้',
 new3:'แถวที่อาจระบุตัวบุคคลได้',
 new3p:'หลังปกปิดชื่อแล้ว แจ้งจำนวนแถวที่ยังอาจระบุตัวบุคคลได้จากข้อมูลในคอลัมน์อื่น',
 shot1:'แสดงปัญหาที่พบไว้ข้างตาราง',
 shot2:'เทียบค่าก่อนและหลังการแก้ไข',
 shot3:'แปลงคอลัมน์เป็นแถว',
 tryH:'ทดลองใช้กับไฟล์ตัวอย่าง',
 tryP:'ไฟล์ตัวอย่างเป็นข้อมูลสมมติที่มีข้อผิดพลาดให้ทดลองแก้ไข',
 tryB:'ดาวน์โหลดไฟล์ตัวอย่าง',
 qr:'สแกน QR เพื่อเปิดหน้านี้',
 qrOpen:'แสดง QR ขนาดใหญ่',
 qrBig:'สแกน QR เพื่อเปิด Data Cleaner',
 bugH:'แจ้งปัญหา',
 bugP:'หากพบปัญหาในการใช้งาน สามารถแจ้งได้ที่ GitHub กรุณาใช้ข้อมูลสมมติในการแจ้ง และไม่แนบไฟล์หรือข้อมูลจริง เนื่องจากหน้าแจ้งปัญหาเปิดให้ทุกคนอ่านได้',
 bugB:'แจ้งปัญหาที่ GitHub',
 free:'ใช้งานได้ฟรี',
 source:'Source code อยู่บน GitHub',
 lang:'ภาษา',theme:'สลับโหมดสี'
},
en:{
 title:'Data Cleaner: clean up Excel and CSV files',
 h:'Clean up Excel and CSV files',
 lead:'Finds the mistakes in a table, shows each value before and after, and saves a new file. The original is never changed.',
 open:'Open Data Cleaner',
 download:'Download',
 dlNote:r=>`One file, ${r.size}, nothing to install`,
 safe:'Nothing leaves this computer. Works without internet',
 ver:r=>`Version ${r.version}, ${r.date}`,
 again:'New versions are published on this page. To use one, download it again.',
 newH:r=>`New in version ${r.version}`,
 new1:'Columns to rows',
 new1p:'Turns columns of one kind, such as months, into rows, and rows back into columns.',
 new2:'Numbers far from the rest',
 new2p:'Shows the lowest, the highest and the numbers far from the rest in each column, to check before the data is used.',
 new3:'Rows that may still identify a person',
 new3p:'After names are hidden, counts the rows that other columns may still tie to one person.',
 shot1:'Problems are listed beside the table',
 shot2:'Each value before and after the fix',
 shot3:'Columns to rows',
 tryH:'Try it with a sample file',
 tryP:'The sample is invented data with mistakes to practise on.',
 tryB:'Download the sample file',
 qr:'Scan the QR to open this page',
 qrOpen:'Show the QR large',
 qrBig:'Scan the QR to open Data Cleaner',
 bugH:'Report a problem',
 bugP:'A problem can be reported on GitHub. Please report it with invented data and attach no real file or data: everyone can read that page.',
 bugB:'Report on GitHub',
 free:'Free to use',
 source:'Source code is on GitHub',
 lang:'Language',theme:'Switch light or dark'
}};
const LINKS={app:'app.html',sample:'data-cleaner-sample.xlsx',issues:'https://github.com/punvitit/data-cleaner/issues',source:'https://github.com/punvitit/data-cleaner',home:'https://punvitit.github.io/data-cleaner/'};
(()=>{
 const ls={get:k=>{try{return localStorage.getItem(k)}catch(e){return null}},set:(k,v)=>{try{localStorage.setItem(k,v)}catch(e){}}};
 let L=ls.get('ss-lang')||((navigator.language||'').startsWith('th')?'th':'en'),TH=ls.get('ss-theme');
 const word=k=>{const v=WORDS[L][k]??WORDS.en[k]??k;return typeof v==='function'?v(REL):v};
 function apply(){
  const d=document.documentElement;d.lang=L;document.title=word('title');
  if(TH)d.dataset.theme=TH;else delete d.dataset.theme;
  document.querySelectorAll('[data-t]').forEach(e=>{e.textContent=word(e.dataset.t)});
  document.querySelectorAll('[data-t-aria]').forEach(e=>{e.setAttribute('aria-label',word(e.dataset.tAria));e.title=word(e.dataset.tAria)});
  document.querySelectorAll('[data-lang]').forEach(b=>b.setAttribute('aria-pressed',String(b.dataset.lang===L)));
 }
 document.addEventListener('click',e=>{
  const b=e.target.closest('[data-lang],[data-a=theme]');if(!b)return;
  if(b.dataset.lang){L=b.dataset.lang;ls.set('ss-lang',L)}
  else{const cur=TH||(matchMedia('(prefers-color-scheme: dark)').matches?'dark':'light');TH=cur==='dark'?'light':'dark';ls.set('ss-theme',TH)}
  apply();
 });
 if(document.readyState==='loading')document.addEventListener('DOMContentLoaded',apply);else apply();
})();
