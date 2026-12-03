/* Invented files the checks open. No real person is in them. */
const X=require('../vendor/xlsx.full.min.js'),fs=require('fs');fs.mkdirSync('/tmp/data-cleaner-test/fx',{recursive:true});fs.mkdirSync('/tmp/data-cleaner-test/shots',{recursive:true});
{const d=(y,m,dd)=>Date.UTC(y,m-1,dd)/864e5+25569;
const ws=X.utils.aoa_to_sheet([['รหัส','วันที่','เริ่ม','ร้อยละ'],['00123',0,0,.15],['00456',0,0,.2]]);
ws.B2={t:'n',v:d(2024,3,15),z:'dd/mm/yyyy'};ws.B3={t:'n',v:d(2567,3,16),z:'dd/mm/yyyy'};
ws.C2={t:'n',v:d(2024,3,15)+.375,z:'dd/mm/yyyy hh:mm'};ws.C3={t:'n',v:.5,z:'hh:mm'};ws.D2.z='0%';ws.D3.z='0%';
const wb=X.utils.book_new();X.utils.book_append_sheet(wb,ws,'A');fs.writeFileSync('/tmp/data-cleaner-test/fx/dates.xlsx',X.write(wb,{type:'buffer'}));
fs.writeFileSync('/tmp/data-cleaner-test/fx/zero.csv','รหัสพนักงาน,ชื่อ,โทร,วันที่\r\n00123,ทดสอบ หนึ่ง,0812345678,03/02/2024\r\n00456,ทดสอบ สอง,0898765432,15/03/2567\r\n');
const t874=s=>Buffer.from([...s].map(c=>{const k=c.codePointAt(0);return k>=0xe01&&k<=0xe5b?k-0xe01+0xa1:k}));
fs.writeFileSync('/tmp/data-cleaner-test/fx/tis620.csv',t874('รหัส,ชื่อ,หน่วยงาน\r\n00123,ทดสอบ หนึ่ง,ฝ่ายขาย\r\n00456,ทดสอบ สอง,ฝ่ายบัญชี\r\n'));

const w=(f,a)=>{const wb=X.utils.book_new();X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet(a),'s');fs.writeFileSync('/tmp/data-cleaner-test/fx/'+f,X.write(wb,{type:'buffer'}))};
w('wide.xlsx',[['รหัสพนักงาน','ชื่อ นามสกุล','แผนก','ตำแหน่ง','อายุ','ม.ค.','ก.พ.','มี.ค.'],...[['ขาย','พนักงาน',30,120,95,110],['ขาย','พนักงาน',30,80,'',70],['ขาย','พนักงาน',31,60,65,70],['ขาย','พนักงาน',31,90,85,95],['ขาย','ผู้จัดการ',45,200,210,190],['ขาย','พนักงาน',29,'','',''],['บัญชี','พนักงาน',29,50,55,60],['บัญชี','พนักงาน',28,40,45,50],['บัญชี','พนักงาน',28,70,75,80],['บัญชี','พนักงาน',33,30,35,40],['บัญชี','พนักงาน',33,20,25,30],['บัญชี','ผู้จัดการ',250,300,310,320]].map((r,i)=>['E'+(9001+i),'ทดสอบ '+'กขคงจฉชซฌญฎฏ'[i],...r])]);
w('more.xlsx',[['รหัสพนักงาน','ชื่อ นามสกุล','ระดับ'],['09001','ทดสอบ ก','ส1'],['09002','ทดสอบ ข','ส2']]);
w('dept.xlsx',[['EID','ชื่อ นามสกุล','สายงาน'],[412,'x','Sales'],[587,'y','Finance'],[1033,'z','Sales']]);
w('next.xlsx',[['รหัสพนักงาน','ชื่อ นามสกุล','อีเมล','เบอร์โทร','วันที่อบรม','หน่วยงาน','คะแนน'],['00999',' ทดสอบ  ค ','a@example.com','0811111111','05/06/2567','ฝ่ายขาย','77'],['00998','ทดสอบ  ง','b@example.com','0822222222','15/06/2567','ฝ่ายขาย','71']]);
const r=[['id','name','email','date','dept','score','a','b','c','d']];for(let i=0;i<50000;i++)r.push(['E'+String(i).padStart(6,'0'),' name '+i,'u'+i+'@example.com',(i%28+1)+'/3/2567','dept '+(i%9),String(i%100),i*1.5,'t'+i%40,'','note '+i]);w('big.xlsx',r);
fs.writeFileSync('/tmp/data-cleaner-test/fx/empty.csv','');fs.writeFileSync('/tmp/data-cleaner-test/fx/bad.xlsx',Buffer.from([0x50,0x4b,3,4,1,2,3]));
fs.writeFileSync('/tmp/data-cleaner-test/fx/junk.png',Buffer.from([0x89,0x50,0,0,0,1,0,0,0]));
}
{const wb=X.utils.book_new();X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet([['รหัส','ชื่อ','คะแนน','ครั้งที่'],['00001','ทดสอบ หนึ่ง','8.50',1],['00001','ทดสอบ หนึ่ง','10.00',2],['00001','ทดสอบ  หนึ่ง','9',3],['00002','ทดสอบ สอง','-',1],['00002','ทดสอบ สอง','7',2],['00003','ทดสอบ สาม','5',1],['00004','ทดสอบ สี่','6',1],['00004','ทดสอบ สี่','6',2],['','ไม่มีรหัส','3',1],['','ไม่มีรหัส 2','4',1]]),'s');fs.writeFileSync('/tmp/data-cleaner-test/fx/dup.xlsx',X.write(wb,{type:'buffer'}));
}

/* A workbook the way people make them: a cover form, title lines, a two-row header, sections, a side table, notes, formulas, a second table. */
{const wb=X.utils.book_new(),cover=X.utils.aoa_to_sheet([['แบบฟอร์มสมมติ'],[],['','ชื่อ','','วันที่'],['','','','','ลงชื่อ']]);X.utils.book_append_sheet(wb,cover,'ปก');
const a=[['รายงานการอบรมสมมติ'],['ข้อมูล ณ วันที่ 1 มกราคม 2569'],[],['รหัส','ชื่อ นามสกุล','คะแนน','','เวลาเรียน','','ระดับ','จำนวน'],['','','ก่อน','หลัง','','','ดี',4],['ฝ่ายขาย','','','','','','พอใช้',2],['00123','ทดสอบ หนึ่ง',5,9,'09.00 - 16.00 น.','','ปรับปรุง',1],['00124','ทดสอบ สอง',6,8,'09.00 - 12.00 น.'],['รหัส','ชื่อ นามสกุล','ก่อน','หลัง','เวลาเรียน'],['ฝ่ายผลิต'],['00125','ทดสอบ สาม',4,7,'13.00 - 16.30 น.'],['00126','ทดสอบ สี่',3,8,'09.00 - 16.00 น.'],['00127','ทดสอบ ห้า',7,9,'13.00 - 16.30 น.'],[],['หมายเหตุ ข้อมูลทั้งหมดเป็นข้อมูลสมมติ']];
const ws=X.utils.aoa_to_sheet(a);ws['!merges']=['A1:E1','A4:A5','B4:B5','C4:D4','E4:E5'].map(X.utils.decode_range);ws.D7={t:'n',v:9,f:'C7+4'};X.utils.book_append_sheet(wb,ws,'อบรม ม.ค.');
fs.writeFileSync('/tmp/data-cleaner-test/fx/messy.xlsx',X.write(wb,{type:'buffer'}));}

/* The same list next month, its columns named another way. */
{const wb=X.utils.book_new();X.utils.book_append_sheet(wb,X.utils.aoa_to_sheet([['รหัสพนักงาน','ชื่อพนักงาน','E-mail','โทรศัพท์','วันอบรม','แผนก','คะแนน'],['00901','นางสาวทดสอบ  จ','c@example.com','083-111-1111','07/06/2567','ฝ่ายขาย','70'],['00902','นายทดสอบ ฉ','d@example.com','0842222222','21/06/2567','ฝ่ายขาย','64'],['00903','นายทดสอบ ช','e@example.com','085 333 3333','22/06/2567','ฝ่ายผลิต','81']]),'s');fs.writeFileSync('/tmp/data-cleaner-test/fx/renamed.xlsx',X.write(wb,{type:'buffer'}));}
