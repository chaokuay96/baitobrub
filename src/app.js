
const $=id=>document.getElementById(id);let D=[],cur=[],idx=0,SEL=new Set();
const th='๐๑๒๓๔๕๖๗๘๙';const s=v=>v==null?'':String(v).replace(/\s+/g,' ').trim();
const esc=t=>s(t).replace(/[&<>]/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;'}[c]));
const BUILD='__BUILD__',XLSX_SRC='__XLSX_SRC__';let _xl;
function loadXLSX(){if(window.XLSX)return Promise.resolve();return _xl||(_xl=new Promise((ok,no)=>{const e=document.createElement('script');e.src=XLSX_SRC.startsWith('__')?'vendor/xlsx.mini.min.js':XLSX_SRC;e.onload=ok;e.onerror=()=>{_xl=null;no(new Error('load'))};document.head.appendChild(e)}))}
function load(f){loadXLSX().then(()=>loadFile(f)).catch(()=>toast('โหลดตัวอ่านไฟล์ Excel ไม่สำเร็จ ตรวจสอบอินเทอร์เน็ตแล้วลองใหม่'))}
function ingest(rows){D=rows.map(r=>({raw:r,no:s(r['เลขประเมิน']),it:s(r['รายการ']),name:s(r['ชื่อ']),h:s(r['บ้านเลขที่']),m:s(r['หมู่']),t:s(r['ตำบล/แขวง']),a:s(r['อำเภอ/เขต']),p:s(r['จังหวัด']),z:s(r['ไปรษณีย์']).replace(/\.0$/,'')})).filter(r=>r.name||r.h||r.z);
 D.forEach(r=>{r.err=[];if(!r.name)r.err.push('ไม่มีชื่อ');if(!/^\d{5}$/.test(r.z))r.err.push('รหัสไปรษณีย์ไม่ครบ 5 หลัก');if(!r.p)r.err.push('ไม่มีจังหวัด')});PG.page=1;SEL=new Set();render()}
function loadFile(f){const r=new FileReader();r.onload=e=>{try{
 const wb=XLSX.read(e.target.result,{type:'array'});const ws=wb.Sheets[wb.SheetNames[0]];
 ingest(XLSX.utils.sheet_to_json(ws,{defval:''}));$('fn').textContent=f.name;toast('นำเข้า '+D.length.toLocaleString()+' รายการ')}catch(x){toast('อ่านไฟล์ไม่สำเร็จ: '+x.message)}};r.readAsArrayBuffer(f)}
try{window.indexedDB&&indexedDB.deleteDatabase('ocs')}catch(e){}/* ลบข้อมูลที่เคยจำไว้ในเวอร์ชันทดลอง (ถ้ามี) */
$('drop').onclick=()=>$('file').click();$('file').onchange=e=>e.target.files[0]&&load(e.target.files[0]);
$('drop').ondragover=e=>{e.preventDefault();$('drop').classList.add('on')};$('drop').ondragleave=()=>$('drop').classList.remove('on');
$('drop').ondrop=e=>{e.preventDefault();$('drop').classList.remove('on');e.dataTransfer.files[0]&&load(e.dataTransfer.files[0])};
const PG={size:50,page:1};
function pgHtml(total,pages){const a=total?(PG.page-1)*PG.size+1:0,b=Math.min(total,PG.page*PG.size);
 return '<span>แสดง</span><select class="psz">'+[25,50,100,200,500,1000].map(n=>'<option'+(n==PG.size?' selected':'')+'>'+n+'</option>').join('')+'</select><span>รายการ/หน้า</span><span class="sp"></span><span>รายการที่ '+a.toLocaleString()+'–'+b.toLocaleString()+' จาก '+total.toLocaleString()+'</span><button class="s" data-pg="first" type="button">«</button><button class="s" data-pg="prev" type="button">‹</button><span>หน้า</span><input class="ppg" value="'+PG.page+'" inputmode="numeric"><span>/ '+pages.toLocaleString()+'</span><button class="s" data-pg="next" type="button">›</button><button class="s" data-pg="last" type="button">»</button>'}
function render(){const q=$('q').value.trim();cur=(q?D.map((r,i)=>({r,i})).filter(({r})=>[r.no,r.name,r.h,r.t,r.a,r.p,r.z].join(' ').includes(q)):D.map((r,i)=>({r,i})));
 const bad=D.filter(r=>r.err.length).length;
 $('stats').innerHTML=`<div class="stat"><b>${D.length.toLocaleString()}</b>รายการทั้งหมด</div><div class="stat"><b>${(D.length-bad).toLocaleString()}</b>พร้อมพิมพ์</div>`+(bad?`<div class="stat w"><b>${bad.toLocaleString()}</b>ควรตรวจสอบ</div>`:'');
 const pages=Math.max(1,Math.ceil(cur.length/PG.size));PG.page=Math.min(Math.max(1,PG.page),pages);
 const vis=cur.slice((PG.page-1)*PG.size,PG.page*PG.size);
 $('em').style.display=cur.length?'none':'block';$('em').textContent=D.length?'ไม่พบรายการที่ค้นหา':'ยังไม่มีข้อมูล — นำเข้าไฟล์ Excel ก่อน';
 $('tb').innerHTML=vis.map(({r,i})=>`<tr class="${r.err.length?'bad':''}"><td><input type="checkbox" class="ck" data-i="${i}" ${SEL.has(i)?'checked':''}></td><td>${i+1}</td><td>${esc(r.no)}</td><td>${esc(r.name)}</td><td>${esc(addrB(r))}</td><td>${esc(r.z)}${r.err.length?' ⚠ <small>'+r.err.join(', ')+'</small>':''}</td><td><button class="s" data-pv="${i}">ดูตัวอย่าง</button></td></tr>`).join('');
 $('pgt').innerHTML=$('pgb2').innerHTML=D.length?pgHtml(cur.length,pages):'';$('ca').checked=false;
 $('pAll').disabled=$('pRg').disabled=!D.length;rgl()}
function pgGo(n){PG.page=n;render()}
document.addEventListener('click',e=>{const b=e.target.closest('[data-pg]');if(!b)return;const pages=Math.max(1,Math.ceil(cur.length/PG.size)),a=b.dataset.pg;pgGo(a=='first'?1:a=='prev'?PG.page-1:a=='next'?PG.page+1:pages)});
document.addEventListener('change',e=>{if(e.target.classList.contains('psz')){PG.size=+e.target.value;PG.page=1;render()}else if(e.target.classList.contains('ppg')){pgGo(parseInt(e.target.value)||1)}});

const addr=r=>`${r.h}${r.m?' หมู่ '+r.m:''} ต.${r.t} อ.${r.a} จ.${r.p}`;
$('q').oninput=()=>{PG.page=1;render()};$('ca').onchange=e=>{cur.slice((PG.page-1)*PG.size,PG.page*PG.size).forEach(({i})=>e.target.checked?SEL.add(i):SEL.delete(i));const ck=e.target.checked;render();$('ca').checked=ck};
document.addEventListener('change',e=>{if(e.target.classList.contains('ck')){const i=+e.target.dataset.i;e.target.checked?SEL.add(i):SEL.delete(i);rgl()}});
function cfg(){return{yr:$('yr').value,po:$('po').value,d:$('dd').value,m:$('mm').value,y:$('yy').value}}
let OX=0,OY=0;const mv=c=>/(^| )d( |$)/.test(c)?0:1;
let POS={},CK='f',KC=0;
var CUS=[],SELK='';
const STD={'เลขประเมิน':'no','รายการ':'it','ชื่อ':'name','บ้านเลขที่':'h','หมู่':'m','ตำบล/แขวง':'t','อำเภอ/เขต':'a','จังหวัด':'p','ไปรษณีย์':'z'};
const val=(r,c)=>{const v=r.raw?r.raw[c]:r[STD[c]];return v==null?'':String(v).replace(/\s+/g,' ').trim()};
const cmode=()=>em()?'E':'N';
const addrB=r=>[r.h,r.m?'หมู่ที่ '+r.m:'',r.t?'ต.'+r.t:'',r.a?'อ.'+r.a:'',r.p?'จ.'+r.p:''].filter(Boolean).join(' ');
function cusH(s,r){return CUS.filter(c=>c.s==s&&c.m==cmode()).map(c=>P(c.l,c.t,esc(c.type=='text'?sub(c.text,r):val(r,c.f))||'\u200b','t','','c'+c.id)).join('')}
function toast(m){let d=$('toast');if(!d){d=document.createElement('div');d.id='toast';document.body.appendChild(d)}d.textContent=m;d.className='on';clearTimeout(d._t);d._t=setTimeout(()=>d.className='',3200)}

const em=()=>!$('md').checked;
const kk=k=>(em()?'E':'N')+CK+k;
const P=(l,tp,x,cls='d',st='',key)=>{const m=mv(cls);let k='',o={dx:0,dy:0};if(m){k=kk(key===undefined?'a'+(KC++):key);o=POS[k]||o}
 return `<div class="${cls}${m?' mvb':''}"${m?` data-k="${k}" data-bl="${l+OX}" data-bt="${tp+OY}"`:''} style="left:${l+m*OX+o.dx}mm;top:${tp+m*OY+o.dy}mm;${st}${o.fs?'font-size:'+o.fs+'pt;':''}">${x}</div>`};
const BX=(l,tp,w,h)=>`<div class="d bx" style="left:${l}mm;top:${tp}mm;width:${w}mm;height:${h}mm"></div>`;
const LN=(l,tp,w)=>`<div class="d ln" style="left:${l}mm;top:${tp}mm;width:${w}mm"></div>`;
const Z=(l,tp,z,c)=>{const k=kk('z'),o=POS[k]||{dx:0,dy:0},ox=(c=='fz'||c=='fe')?0:OX,oy=(c=='fz'||c=='fe')?0:OY;return `<div class="zip ${c} mvb" data-k="${k}" data-bl="${l+ox}" data-bt="${tp+oy}" style="left:${l+ox+o.dx}mm;top:${tp+oy+o.dy}mm;${o.fs?'--fs:'+o.fs+'pt':''}">${(z+'     ').slice(0,5).split('').map(d=>`<i>${d.trim()}</i>`).join('')}</div>`};
function sd(v){document.querySelector('input[name=side][value='+v+']').checked=true;pv(idx)}
const side=()=>document.querySelector('input[name=side]:checked').value;
function nl(txt,w,ind){const d=document.createElement('div');d.style.cssText='position:absolute;visibility:hidden;left:-9999px;top:0;width:'+w+'mm;font:14pt "TH SarabunPSK","TH Sarabun New","Sarabun",Tahoma,sans-serif;line-height:5.6mm;white-space:normal;text-indent:'+ind+'mm';d.textContent='ก';document.body.appendChild(d);const h1=d.getBoundingClientRect().height;d.textContent=txt;const h=d.getBoundingClientRect().height;d.remove();return Math.max(1,Math.round(h/h1))}
function sub(txt,r){const c=cfg();return String(txt||'').replace(/\{([^{}]+)\}/g,(m,k)=>{k=k.trim();if(k=='ปี'||k=='ปีภาษี')return c.yr;const ok=r.raw?(k in r.raw):!!STD[k];return ok?val(r,k):m})}
function ftl(c,r){return($('ft').value||'').split('\n').map((s,k)=>P(60,30.8+10*k,esc(sub(s,r)),'tf','','L'+k)).join('')}
const PX={f:[4.8,-3],b:[1.95,-1.2]};
const tx=(x,y,w,s,fs,o='')=>`<text x="${x}" y="${y}" font-size="${fs}" textLength="${w}" lengthAdjust="spacingAndGlyphs" ${o}>${s}</text>`;
const tc=(cx,y,w,s,fs,o='')=>tx(+(cx-w/2).toFixed(2),y,w,s,fs,o);
const ln=(x1,y1,x2,y2,o='')=>`<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" ${o}/>`;
const dl=(x1,x2,y)=>ln(x1,y,x2,y,'class="dt"');
const rc=(x,y,w,h,o='')=>`<rect x="${x}" y="${y}" width="${w}" height="${h}" ${o}/>`;
const wrapSvg=(side,inner)=>`<div class="d cardw" style="left:${PX[side][0]}mm;top:${PX[side][1]}mm;width:148mm;height:105mm"><svg viewBox="0 0 148 105" width="148mm" height="105mm" class="dsv">${inner}</svg></div>`;
const boxes=(xs,w,y,h)=>xs.map(x=>rc(x,y,w,h,'style="stroke-width:.45"')).join('');
function dYF(){let s='';
 s+='<path d="M2,3.2 L24,2.4 L15.5,8.8 L11,5.6 L6.5,9.5 Z" style="fill:#e8591f;stroke:none"/>';
 s+=tx(25.5,8.3,25,'ไปรษณีย์ไทย',6.2,'class="b"')+tx(25.5,10.9,21,'Thailand Post',3.1,'class="b"')+tx(130,6.2,13.5,'ป. 133 ก.',3.3)+tx(50.3,15.6,93.5,'ใบตอบรับในประเทศ/ADVICE of receipt',6.4);
 s+=tx(3,25,28.5,'โปรดทำเครื่องหมาย',3.5)+tx(33,25.2,4.5,'✓',4.6)+tx(38.5,25,8,'ในช่อง',3.5)+rc(49,20.6,4.4,4.2)+tx(3,30.3,29.5,'หน้าข้อความที่ต้องการ',3.5)+tx(3,35.8,50,'Please tick in the appropriate box',3.6);
 [['ลงทะเบียน/Registered',26,8.8],['ธนาณัติ/Money order',25,8.8],['รับประกัน/Insured',22,8.8],['พัสดุไปรษณีย์/Parcel',26,8.8],['EMS JUMBO',15,10.2]].forEach((a,i)=>{const y=38.3+i*5.1;s+=rc(4,y,3.8,3.8)+tx(a[2],y+3.1,a[1],a[0],3.4)});
 s+='<path d="M4,67 V64 H7 M50,64 H53 V67 M4,90 V93.5 H7 M53,90 V93.5 H50"/>';
 s+=tx(11,76.5,26,'ผนึกเลขหมาย R ป.177',3.3)+ln(56,21,56,91,'style="stroke-width:.45"');
 s+=tx(60.5,30.3,57,"ชื่อและที่อยู่ของผู้ฝากส่ง/Sender's address",3.6);
 [38.4,48.4,58.4,68.4].forEach(y=>s+=dl(60.2,142,y));
 s+=tx(61.5,84,31,'รหัสไปรษณีย์/Postcode',3.6)+boxes([96.3,105,114.4,123.7,133.4],6.8,76,9.3);
 s+=tx(3,99,108,'กรุณากรอกชื่อที่อยู่ของผู้ฝากส่งในช่องด้านหน้า และกรอกชื่อที่อยู่ของผู้รับและอื่นๆ ในช่องด้านหลัง',2.9)+tx(3,102.4,142,"Please complete sender's address at the front and addressee's address including other information at the back.",2.9);
 return s}
function dYB(){let s='';
 s+=rc(4.4,2.5,100.2,47.7)+rc(4.4,56.6,100.2,46.2)+rc(109,2.6,36.5,31.3)+rc(109,37,36.5,31.5)+rc(109,71.7,36.5,31.1);
 s+=tx(7.5,8.3,44.5,'ชื่อและที่อยู่ของผู้รับ/Addressee',4.4,'class="b"')+ln(7.5,10.5,51,10.5);
 s+=tx(7.5,18,12,'ชื่อ/Name',3.4)+dl(20.5,102.5,17.8)+tx(7.5,23,16,'ที่อยู่/Address',3.4)+dl(24,102.5,22.7)+dl(7.5,102.5,28.3)+dl(7.5,40.5,33.6)+tx(43,34.5,27,'รหัสไปรษณีย์/Postcode',3.4)+boxes([73.2,79.4,85.6,91.8,98],4.5,30,6.4);
 s+=tx(7.5,42.6,48.5,'ฝากส่ง ณ ที่ทำการไปรษณีย์/At post office',3.4)+dl(56.5,102.5,41.9);
 s+=tx(7.5,47.7,15.5,'เมื่อวันที่/Date',3.4)+dl(23.5,35,47.1)+tx(35.3,47.7,1.5,'/',3.4)+dl(36.8,62.5,47.1)+tx(62.8,47.7,1.5,'/',3.4)+dl(64.5,102.5,47.1);
 s+=tx(7.5,63.5,46.5,'คำตอบรับของผู้รับ/Acknowledge',4.4,'class="b"')+ln(7.5,65.6,54,65.6)+tx(62,60.5,35.5,'ได้รับสิ่งของตามที่แจ้งไว้ข้างต้น',3.4)+tx(67,65.7,27,'เรียบร้อยแล้ว/Received',3.4);
 s+=tx(7.5,74,16,'เมื่อวันที่/Date',3.4)+dl(23.5,35,73.4)+tx(35.3,74,1.5,'/',3.4)+dl(36.8,56,73.4)+tx(56.3,74,1.5,'/',3.4)+dl(58,70,73.4)+tx(71,74,13,'เวลา/Time',3.4)+dl(84.5,99,73.4)+tx(99.8,74,2.6,'น.',3.4);
 s+=tx(7.5,79.7,78.5,'ลงชื่อผู้รับหรือผู้รับแทน/Signature of addressee/Authorized person',3.4)+dl(62.5,100.5,85);
 s+=tx(7.5,91.3,52,'เขียนชื่อตัวบรรจง/Write person name clearly (',3.4)+dl(60,99,90.7)+tx(100,91.3,1.6,')',3.4);
 s+=tx(7.5,96.3,48.5,'เกี่ยวพันกับผู้รับโดยเป็น/Relation with addressee',3.4)+dl(56,102.5,95.7)+tx(7.5,101.3,44.5,'ลงชื่อเจ้าหน้าที่ผู้นำจ่าย/Signature of postman',3.4)+dl(52,102.5,100.7);
 s+=tx(112,8.2,2.5,'1.',3.4)+tc(127.2,26.5,15,'ตราประจำวัน',3.3)+tc(127.2,31.8,22,'ของที่ทำการรับฝาก',3.3);
 s+=tx(112,44,30.5,'ช่องนี้สำหรับเจ้าหน้าที่',3.9,'class="b"')+ln(112.5,45.7,141,45.7)+tc(127.2,50.5,17,'หมายเลขสิ่งของ',3.3)+tc(127.2,55.7,15,'ที่ขอใบตอบรับ',3.3)+dl(111,143.5,65.5);
 s+=tx(112,76,2.5,'2.',3.4)+tc(127.2,94,15,'ตราประจำวัน',3.3)+tc(127.2,99.8,34,'ของที่ทำการนำจ่ายคืนผู้ฝาก',3.3);
 return s}
function dEF(){let s='';
 [[5,16],[7,14],[9,12],[11,10]].forEach((a,i)=>s+=`<rect x="${a[0]}" y="${7.6+i*2.7}" width="${a[1]}" height="1.7" style="fill:var(--ink);stroke:none"/>`);
 s+=tx(22,19.3,31,'EMS',15,'style="font-weight:900;font-style:italic"');
 [7.1,8.8,10.6,12.3].forEach(y=>s+=`<rect x="56" y="${y}" width="74" height="1.1" style="fill:var(--ink);stroke:none"/>`);
 s+=tx(130,12.6,13,'ป.133 ข.',3.4)+tx(58,21,71,'ใบตอบรับ EMS ในประเทศ',6.6);
 [['กรุณากรอกชื่อที่อยู่ของผู้ฝากส่ง',40],['ในช่องด้านหน้า รวมทั้งกรอก',36],['ชื่อและที่อยู่ของผู้รับและอื่นๆ',36],['ในช่องด้านหลัง',20]].forEach((a,i)=>s+=tx(5,30.3+i*5.9,a[1],a[0],3.1));
 s+='<path d="M5,58.5 V56.5 H7.3 M49,56.5 H51.2 V58.7 M5,87 V89.3 H7.3 M51.2,87 V89.3 H49"/>';
 s+=tx(10,75.4,34,'ผนึกหมายเลข EMS ป.159',3)+ln(53.5,25,53.5,89.5,'style="stroke-width:.5"');
 s+=tx(55.5,31,38,'ชื่อและที่อยู่ของผู้ฝากส่ง',4.2,'class="b"');
 [41.3,50,58.6,67.3,76].forEach(y=>s+=dl(55.2,144,y));
 s+=tx(55,86,21,'รหัสไปรษณีย์',4,'class="b"')+boxes([80.8,90.9,101,111,121.2],8.7,80.7,9.1);
 return s}
function dEB(){let s='';
 s+=rc(2.6,2.2,102.8,48.7)+rc(2.6,54.8,102.8,47.6)+rc(108.4,2.2,37.6,31.6)+rc(108.4,36.4,37.6,31.5)+rc(108.4,70.3,37.6,32.1);
 s+=tx(4.5,8.7,42.1,'ชื่อและที่อยู่ของผู้รับ/Addressee',5,'class="b"')+ln(4.5,9.4,46.6,9.4);
 s+=tx(4.5,13.7,10.6,'ชื่อ/Name',3.7)+dl(15.1,100.5,13.4);
 s+=tx(4.5,19.5,17,'ที่อยู่/Addressee',3.7)+dl(21.5,100.2,19.3)+dl(4.5,100.2,24.7);
 s+=dl(4.5,49.5,30.6)+tx(50,31.4,25.3,'รหัสไปรษณีย์/Postcode',3.7)+boxes([77.6,82.3,87,91.7,96.4],4.4,26.1,6.4);
 s+=tx(4.5,36.3,45.7,'ฝากส่ง ณ ที่ทำการไปรษณีย์/At Post office',3.7)+dl(4.5,65.4,41);
 s+=tx(4.5,47.3,10.6,'วันที่/Day',3.7)+dl(15.1,28.5,46.9)+tx(28.8,47.3,13.5,'เดือน/Month',3.7)+dl(42.3,70.4,46.9)+tx(70.7,47.3,11.1,'พ.ศ./Year',3.7)+dl(81.8,100.5,46.9);
 s+=tx(4.5,60.9,52.1,'คำตอบรับของผู้รับ/ADVICE of receipt',5,'class="b"')+ln(4.5,61.6,56.6,61.6)+tx(58.1,60.6,46.9,'ได้รับสิ่งของตามที่แจ้งไว้ข้างต้นเรียบร้อยแล้ว',3.7)+tc(82,64,15.5,'Received EMS',3.4,'class="b"');
 s+=tx(4.5,68.7,13.5,'เมื่อวันที่/On',3.7)+dl(18,26.3,68.2)+tx(26.6,68.7,13.9,'เดือน/Month',3.7)+dl(40.5,55,68.2)+tx(55.3,68.7,11.2,'พ.ศ./Year',3.7)+dl(66.5,75.7,68.2)+tx(76,68.7,11.8,'เวลา/Time',3.7)+dl(87.8,99.3,68.2)+tx(99.6,68.7,2.8,'น.',3.7);
 s+=tx(4.5,74.8,27.1,'ลงชื่อผู้รับหรือผู้รับแทน/',3.7)+tx(4.5,80.5,45.3,'Signature of addressee/Authorized person',3.7)+dl(49.8,102.3,79.9);
 s+=tx(4.5,86.3,35.6,'เขียนชื่อตัวบรรจง/Person name (',3.7)+dl(40.1,100.9,85.6)+tx(101.2,86.3,1.6,')',3.7);
 s+=tx(4.5,91.3,52.5,'เกี่ยวพันกับผู้รับโดยเป็น/Relation with addressee',3.7)+dl(57,102.3,90.8);
 s+=tx(4.5,97.4,49.1,'ลงชื่อเจ้าหน้าที่ผู้นำจ่าย/Signature of postman',3.7)+dl(53.6,102.3,96.8);
 s+=tx(110,6.2,1.9,'1.',3.7)+tc(127.4,27.5,15.2,'ตราประจำวัน',3.7)+tc(127.4,32.2,16.8,'ที่ทำการรับฝาก',3.7);
 s+=tx(111.8,43,30.9,'ช่องนี้สำหรับเจ้าหน้าที่',4.4,'class="b"')+ln(111.8,43.7,142.7,43.7)+tc(127.4,49.6,17.7,'หมายเลข EMS',3.7)+tc(127.4,55,17,'ตามกล่อง/ซอง',3.7)+dl(110.4,143.8,65.3);
 s+=tc(127.4,95,15.2,'ตราประจำวัน',3.7)+tc(127.4,100.2,24.3,'ที่ทำการที่ส่งคืนผู้ฝาก',3.7);
 return s}
function front(r){r=r||D[0]||SMP;const c=cfg();OX=+$('fx').value||0;OY=+$('fy').value||0;CK='f';KC=0;const E=em();
 let h='<div class="sheet fr'+(E?' em':'')+'">'+wrapSvg('f',E?dEF():dYF());
 if(E)h+=($('ft').value||'').split('\n').map((s,k)=>P(55,32+8.67*k,esc(sub(s,r)),'tf','','L'+k)).join('')+Z(85.6,77.7,($('fz').value||'').trim(),'fe');
 else h+=ftl(c,r)+Z(101,72.6,($('fz').value||'').trim(),'fz');
 return h+cusH('f',r)+'</div>'}
function back(r){r=r||D[0]||SMP;const c=cfg();CK='b';KC=0;OX=+$('bx').value||0;OY=+$('by').value||0;const E=em();
 let h='<div class="sheet'+(E?' em':'')+'">'+wrapSvg('b',E?dEB():dYB());
 if(E)h+=P(17.9,6.8,esc(r.name),'t','','n')+P(6.45,13.7,`${esc(addrB(r))}`,'t','width:95.7mm;white-space:normal;text-indent:17.8mm;line-height:5.4mm','a')+Z(79.55,24.9,r.z,'be')+P(7.3,34.4,esc(c.po),'t','','po')+P(18,40.3,esc(c.d),'t','','dd')+P(45.3,40.3,esc(c.m),'t','','mm')+P(84.8,40.3,esc(c.y),'t','','yy');
 else h+=P(21,10.3,esc(r.name),'t')+P(7,17.05,`${esc(addrB(r))}`,'t','width:95mm;white-space:normal;text-indent:17mm;line-height:5.6mm')+P(64,36.3,esc(c.po),'t')+P(32,42.1,`${esc(c.d)} ${esc(c.m)} ${esc(c.y)}`,'t')+Z(75.05,28.9,r.z,'b2');
 return h+cusH('b',r)+'</div>'}
const sheets=(r,s)=>(s||side())=='f'?front(r):back(r);
let mside='f';
function fit(){const pvb=$('pvb'),sc=pvb.querySelector('.sc');if(!sc)return;sc.style.zoom=1;const r=sc.firstChild.getBoundingClientRect(),z=Math.max(.4,Math.min(3,(pvb.clientWidth-40)/r.width,(pvb.clientHeight-60)/r.height));sc.style.zoom=z}
window.addEventListener('resize',fit);
function pv(i){idx=i;const r=D[i];$('mt').textContent=`ตัวอย่างก่อนพิมพ์ — ${i+1}/${D.length} · ${r.name}`;$('pvb').innerHTML=`<small>${mside=='f'?'ด้านหน้า':'ด้านหลัง'}</small><div class="sc">${mside=='f'?front(r):back(r)}</div>`;$('vf').classList.toggle('act',mside=='f');$('vb').classList.toggle('act',mside=='b');$('modal').classList.add('on');fit()}
document.querySelectorAll('input[name=side]').forEach(e=>e.onchange=()=>$('modal').classList.contains('on')&&pv(idx));
['fx','fy','bx','by','ft','fz'].forEach(i=>$(i).oninput=()=>$('modal').classList.contains('on')&&pv(idx));
$('vf').onclick=()=>{mside='f';pv(idx)};$('vb').onclick=()=>{mside='b';pv(idx)};
$('pv1').onclick=()=>idx>0&&pv(idx-1);$('pv2').onclick=()=>idx<D.length-1&&pv(idx+1);$('mx').onclick=()=>$('modal').classList.remove('on');

const SMP={name:'นายตัวอย่าง ใจดี',h:'99/9',m:'1',t:'สิงโตทอง',a:'บางน้ำเปรี้ยว',p:'ฉะเชิงเทรา',z:'24150'};
function cusList(){const el=$('cuslist');if(!el)return;el.innerHTML=CUS.length?'รายการที่เพิ่มบนการ์ด: '+CUS.map(c=>'<span class="chip ci" data-id="'+c.id+'" title="คลิกเพื่อลบ">'+(c.m=='E'?'EMS':'ทั่วไป')+' · '+(c.s=='f'?'หน้า':'หลัง')+' · '+esc(c.type=='text'?c.text:c.f)+' ✕</span>').join(' ')+' <button class="s" id="cusAll" type="button">ลบทั้งหมด</button>':'<span style="color:var(--mut)">ยังไม่มีรายการที่เพิ่มบนการ์ด (เพิ่มได้ในโหมดขยายเต็มจอ)</span>'}
function lv(){cusList();if($('more').style.display=='none')return;const r=D[0]||SMP;
 $('lvs').textContent=D[0]?'รายการที่ 1: '+r.name:'ข้อมูลสมมติ';
 $('lv').innerHTML='<div style="display:flex;flex-wrap:wrap;gap:18px;justify-content:center"><div><div class="lbl">ด้านหน้า</div>'+front(r)+'</div><div><div class="lbl">ด้านหลัง</div>'+back(r)+'</div></div>'}
$('mt2').onclick=()=>{const m=$('more');const op=m.style.display=='none';m.style.display=op?'block':'none';$('mt2').textContent='⚙ ตั้งค่าเพิ่มเติม '+(op?'▴':'▾');lv()};
document.querySelectorAll('#more input,#more textarea,#yr,#po,#dd,#mm,#yy').forEach(e=>e.addEventListener('input',lv));
document.querySelectorAll('input[name=lside]').forEach(e=>e.addEventListener('change',lv));
function rng(){const n=D.length,set=new Set();String($('rg').value).replace(/[–—~]|ถึง/g,'-').replace(/\s*-\s*/g,'-').split(/[,\s]+/).forEach(x=>{const m=x.match(/^(\d+)(?:-(\d+))?$/);if(!m)return;let a=+m[1],b=m[2]?+m[2]:a;if(a>b)[a,b]=[b,a];for(let i=Math.max(1,a);i<=Math.min(n,b);i++)set.add(i)});return[...set].sort((x,y)=>x-y)}
function rgl(){const v=$('rg').value.trim(),L=rng(),n=SEL.size;$('rgh').textContent='เลือกไว้ '+n+(D.length?' / '+D.length:'')+' รายการ'+(v&&!L.length?' (ลำดับไม่ถูกต้อง)':'');$('rgh').style.background=n?'var(--soft2)':'';$('rgh').style.fontWeight=n?'700':'400';$('pClr').style.visibility=n?'visible':'hidden';$('pRg').innerHTML=(v&&L.length)?'พิมพ์ตามลำดับ<br><small>('+esc(v)+')</small>':(n?'พิมพ์ตามลำดับ<br><small>(เลือก '+n+' รายการ)</small>':'พิมพ์ตามลำดับ')}
function rgu(){const L=rng();if($('rg').value.trim()&&L.length){SEL=new Set(L.map(i=>i-1));const f=Math.min(...SEL),ix=cur.findIndex(({i})=>i===f);if(ix>=0)PG.page=Math.floor(ix/PG.size)+1}render()}
$('rg').oninput=rgu;$('pRg').onclick=()=>{const L=[...SEL].sort((a,b)=>a-b);if(!L.length)return toast('ยังไม่ได้เลือกรายการ — ติ๊กที่ตาราง หรือกรอกลำดับ เช่น 1-10');pr(L.map(i=>D[i]))};
document.querySelectorAll('.card').forEach(c=>c.addEventListener('pointermove',e=>{const r=c.getBoundingClientRect();c.style.setProperty('--mx',(e.clientX-r.left)+'px');c.style.setProperty('--my',(e.clientY-r.top)+'px')}));

function mdUpd(){const E=em();$('mdt').textContent=E?'ใบตอบรับ EMS (สีฟ้า)':'ใบตอบรับทั่วไป (สีเหลือง)';$('bmode').textContent=(E?'🔵 โหมด EMS':'🟡 โหมดทั่วไป')+' · กดเพื่อสลับเป็น'+(E?'ทั่วไป':' EMS');document.body.className=E?'m-e':'m-n';}
function allv(){lv();if($('modal').classList.contains('on'))pv(idx);if($('big').classList.contains('on'))bg()}
$('md').onchange=()=>{mdUpd();allv()};$('bmode').onclick=()=>{$('md').checked=!$('md').checked;$('md').onchange()};
mdUpd();
const bside=()=>document.querySelector('input[name=bside]:checked').value;
function palette(){const cols=D[0]&&D[0].raw?Object.keys(D[0].raw):Object.keys(STD);$('bpal').innerHTML='';cols.forEach(c=>{const x=document.createElement('span');x.className='chip';x.textContent=c;x.addEventListener('pointerdown',e=>chipDown(e,c));$('bpal').appendChild(x)});$('bvars').innerHTML='';cols.forEach(c=>{const v=document.createElement('span');v.className='chip';v.textContent='{'+c+'}';v.addEventListener('click',()=>insVar('{'+c+'}'));$('bvars').appendChild(v)});$('bexs').innerHTML='';['(เลข {เลขประเมิน} , {รายการ})','เลข {เลขประเมิน}/{ปี}','ประจำปี {ปี}'].forEach(s=>{const v=document.createElement('span');v.className='chip tx';v.textContent=s;v.addEventListener('click',()=>{$('ftx').value=s;$('ftx').oninput()});$('bexs').appendChild(v)});const x=document.createElement('span');x.className='chip tx';x.textContent='＋ เพิ่มข้อความ';x.addEventListener('pointerdown',e=>chipDown(e,null));$('bpal').appendChild(x)}
function bg(){const s=bside(),r=D[0]||SMP;$('bsc').style.zoom=1;$('bsc').innerHTML=s=='f'?front(r):back(r);
 palette();selMark();zoomBig()}
function zoomBig(){const sh=$('bsc').firstChild;if(!sh)return;$('bsc').style.zoom=1;const bb=document.querySelector('#big .bb'),v=document.querySelector('#big .bv'),w=sh.getBoundingClientRect(),used=[...bb.children].filter(e=>e!==v&&e.id!='bvar').reduce((a,e)=>a+e.offsetHeight,0),rs=CUS.some(c=>c.s==bside()&&c.m==cmode())?140:0,ah=bb.clientHeight-used-rs-30;$('bsc').style.zoom=Math.max(.5,Math.min(3,(v.clientWidth-60-220)/w.width,ah/w.height))}
const cusOf=k=>CUS.find(c=>k===c.m+c.s+'c'+c.id);
const defFs=el=>el.classList.contains('fz')?36:el.classList.contains('b2')?16:el.classList.contains('tf')?16:14;
function selMark(){const el=SELK&&$('bsc').querySelector('[data-k="'+SELK+'"]');if(el)el.classList.add('sel');else SELK='';const c=SELK&&cusOf(SELK);
 $('bsel').textContent=el?(c?(c.type=='text'?'ข้อความที่เพิ่มเอง':'คอลัมน์: '+c.f):'ข้อความบนการ์ด: '+(el.textContent||'').trim().slice(0,22)):'คลิกที่ข้อความบนการ์ดเพื่อเลือก แล้วปรับขนาดตัวอักษร';
 ['fsm','fsp','fsz','fsr'].forEach(i=>$(i).disabled=!el);if(el)$('fsz').value=(POS[SELK]&&POS[SELK].fs)||defFs(el);
 poff();document.querySelectorAll('.vk,#prst').forEach(b=>b.disabled=!el);$('bvar').style.display=c?'flex':'none';$('bvt').style.display=c&&c.type=='text'?'contents':'none';if(c&&c.type=='text'){$('ftx').value=c.text;$('bres').textContent=sub(c.text,D[0]||SMP)}}
function insVar(s){const f=$('ftx'),a=f.selectionStart==null?f.value.length:f.selectionStart,b=f.selectionEnd==null?a:f.selectionEnd;f.value=f.value.slice(0,a)+s+f.value.slice(b);f.focus();f.selectionStart=f.selectionEnd=a+s.length;f.oninput()}
function setFs(v){if(!SELK)return;v=Math.max(4,Math.min(150,Math.round(v*2)/2));const o=POS[SELK]=POS[SELK]||{dx:0,dy:0};o.fs=v;bg();lv();sch()}
$('fsm').onclick=()=>setFs((parseFloat($('fsz').value)||14)-1);$('fsp').onclick=()=>setFs((parseFloat($('fsz').value)||14)+1);$('fsz').onchange=()=>{const v=parseFloat(String($('fsz').value).replace(',','.'));if(v>0)setFs(v)};$('fsz').addEventListener('keydown',e=>{if(e.key=='Enter')$('fsz').blur()});
$('fsr').onclick=()=>{if(POS[SELK]){delete POS[SELK].fs;bg();lv();sch()}};
$('ftx').oninput=()=>{const c=cusOf(SELK);if(!c)return;c.text=$('ftx').value;$('bres').textContent=sub(c.text,D[0]||SMP);const el=$('bsc').querySelector('[data-k="'+SELK+'"]');if(el)el.textContent=sub(c.text,D[0]||SMP)||'\u200b';lv();sch()};
$('fdel').onclick=()=>{const c=cusOf(SELK);if(!c)return;CUS=CUS.filter(x=>x!==c);delete POS[SELK];SELK='';bg();lv();sch()};
function addItem(f,l,t){const s=bside(),id=(Date.now()%1e9)*10+Math.floor(Math.random()*10);if(l==null){const n=CUS.filter(x=>x.s==s&&x.m==cmode()).length;l=s=='f'?62:10+(n%2)*52;t=s=='f'?72+n*6.5:47+Math.floor(n/2)*6.5}
 const c={id,s,m:cmode(),type:f?'field':'text',f,text:'ข้อความ',l:Math.round(l*10)/10,t:Math.round(t*10)/10};CUS.push(c);SELK=c.m+s+'c'+id;bg();lv();toast('เพิ่ม "'+(f||'ข้อความ')+'" บนการ์ดแล้ว — ลบได้ด้วยปุ่ม "ลบรายการนี้"');if(!f){$('ftx').focus();$('ftx').select()}sch()}
function chipDown(e,f){e.preventDefault();const sx=e.clientX,sy=e.clientY,lab=e.currentTarget.textContent;let g=null,moved=false;
 const mv=ev=>{if(!moved&&Math.hypot(ev.clientX-sx,ev.clientY-sy)>5){moved=true;g=document.createElement('div');g.className='ghost';g.textContent=lab;document.body.appendChild(g)}if(g){g.style.left=ev.clientX+'px';g.style.top=ev.clientY+'px'}};
 const up=ev=>{window.removeEventListener('pointermove',mv);window.removeEventListener('pointerup',up);if(g)g.remove();const sh=$('bsc').firstChild;if(!sh)return;const r=sh.getBoundingClientRect();
  if(!moved)addItem(f,null,null);else if(ev.clientX>=r.left&&ev.clientX<=r.right&&ev.clientY>=r.top&&ev.clientY<=r.bottom){const s=bside(),ppm=r.width/(s=='f'?152.4:148),ox=+$(s=='f'?'fx':'bx').value||0,oy=+$(s=='f'?'fy':'by').value||0;addItem(f,(ev.clientX-r.left)/ppm-ox-2,(ev.clientY-r.top)/ppm-oy-2.5)}};
 window.addEventListener('pointermove',mv);window.addEventListener('pointerup',up)}
$('bgo').onclick=()=>{$('big').classList.add('on');mdUpd();bg()};$('bcl').onclick=()=>{$('big').classList.remove('on');allv()};
document.querySelectorAll('input[name=bside]').forEach(e=>e.onchange=bg);window.addEventListener('resize',()=>$('big').classList.contains('on')&&bg());
$('bRst').onclick=()=>{const s=document.querySelector('input[name=bside]:checked').value,pre=(em()?'E':'N')+s;Object.keys(POS).forEach(k=>{if(k.startsWith(pre))delete POS[k]});sv();bg();lv()};
$('bRstAll').onclick=()=>{POS={};CUS=[];SELK='';bg();lv();sch();toast('รีเซ็ตตำแหน่งและรายการที่เพิ่มทั้งหมดแล้ว')};
function sv(){sch()}
$('bsc').addEventListener('pointerdown',e=>{const el=e.target.closest('.mvb');if(!el)return;const sh0=$('bsc').firstChild;if(sh0){sh0.scrollLeft=0;sh0.scrollTop=0}SELK=el.dataset.k;document.querySelectorAll('#bsc .sel').forEach(x=>x.classList.remove('sel'));el.classList.add('sel');selMark();if(!window._hint){window._hint=1;toast('ขยับด้วยปุ่มลูกศรบนแป้นพิมพ์ได้เลย · กด Shift เพื่อขยับเร็ว')}});
let STEP=0.5;const KEYS={ArrowUp:[0,-1],ArrowDown:[0,1],ArrowLeft:[-1,0],ArrowRight:[1,0]};
function poff(){const o=SELK&&POS[SELK];$('poff').textContent=SELK?('ซ้าย/ขวา '+((o&&o.dx)||0)+' · ขึ้น/ลง '+((o&&o.dy)||0)+' มม.'):'–'}
function move(key,mult){if(!SELK||!KEYS[key])return;const [ux,uy]=KEYS[key],o=POS[SELK]=POS[SELK]||{dx:0,dy:0};o.dx=+(((o.dx)||0)+ux*STEP*mult).toFixed(2);o.dy=+(((o.dy)||0)+uy*STEP*mult).toFixed(2);
 const el=$('bsc').querySelector('[data-k="'+SELK+'"]');if(el){el.style.left=(+el.dataset.bl+o.dx)+'mm';el.style.top=(+el.dataset.bt+o.dy)+'mm'}poff();lv();sch()}
const vk=k=>document.querySelector('.vk[data-k="'+k+'"]');
document.addEventListener('keydown',e=>{if(!$('big').classList.contains('on')||!KEYS[e.key])return;const t=e.target;if(t&&/^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName))return;e.preventDefault();if(!SELK){toast('คลิกที่ข้อความบนการ์ดก่อน แล้วจึงกดลูกศร');return}vk(e.key).classList.add('on');move(e.key,e.shiftKey?5:1)});
document.addEventListener('keyup',e=>{if(KEYS[e.key]){const v=vk(e.key);if(v)v.classList.remove('on')}});
document.querySelectorAll('.vk').forEach(b=>{let tm,iv;const stop=()=>{clearTimeout(tm);clearInterval(iv);b.classList.remove('on')};b.addEventListener('pointerdown',e=>{e.preventDefault();if(!SELK){toast('คลิกที่ข้อความบนการ์ดก่อน');return}b.classList.add('on');move(b.dataset.k,e.shiftKey?5:1);tm=setTimeout(()=>{iv=setInterval(()=>move(b.dataset.k,1),90)},380)});['pointerup','pointerleave','pointercancel'].forEach(ev=>b.addEventListener(ev,stop))});
document.querySelectorAll('.sb').forEach(b=>b.onclick=()=>{STEP=+b.dataset.st;document.querySelectorAll('.sb').forEach(x=>x.classList.toggle('act',x===b))});
$('prst').onclick=()=>{if(!SELK)return;const o=POS[SELK];if(o){o.dx=0;o.dy=0}const el=$('bsc').querySelector('[data-k="'+SELK+'"]');if(el){el.style.left=el.dataset.bl+'mm';el.style.top=el.dataset.bt+'mm'}poff();lv();sch()};
const FR='fonts/thsarabun-400.woff2',FB='fonts/thsarabun-700.woff2',fu=u=>u.startsWith('data:')?u:new URL(u,location.href).href;
const FONTFACE=()=>'@font-face{font-family:"TH SarabunPSK";font-weight:400;src:local("TH SarabunPSK"),local("THSarabunPSK"),local("TH Sarabun PSK"),local("TH Sarabun PSK Regular"),local("THSarabunPSK-Regular"),url('+fu(FR)+') format("woff2")}@font-face{font-family:"TH SarabunPSK";font-weight:700;src:local("TH SarabunPSK Bold"),local("THSarabunPSK-Bold"),local("TH Sarabun PSK Bold"),local("THSarabunPSK Bold"),url('+fu(FB)+') format("woff2")}';
function pr(list,s){s=s||side();if(!list.length)return toast('ยังไม่ได้เลือกรายการ');
 const css=FONTFACE()+'@page{size:'+(s=='f'?'152.4mm 101.6mm':'148mm 105mm')+';margin:0}html,body{margin:0;padding:0}.sheet{width:'+(s=='f'?'152.4mm':'148mm')+';height:'+(s=='f'?'101.2mm':'104.6mm')+';position:relative;overflow:clip;font-family:"TH SarabunPSK","TH Sarabun New","Sarabun",Tahoma,sans-serif;color:#000;line-height:1.1;page-break-after:always;break-after:page}.sheet:last-child{page-break-after:auto;break-after:auto}.sheet div{position:absolute;white-space:nowrap}.d{display:none!important}.t{font-size:14pt}.tf{font-size:16pt}.zip{display:flex;gap:1.2mm}.zip.b2{gap:1.6mm}.zip.fz{gap:2.68mm}.zip i{display:block;width:7mm;height:8mm;text-align:center;font:normal 16pt/8mm "TH SarabunPSK","Sarabun",Tahoma,sans-serif}.zip.b2 i{width:4.7mm;height:6.2mm;line-height:6.2mm;font-size:var(--fs,16pt)}.zip.fz i{width:6.7mm;height:10mm;line-height:10mm;font-size:var(--fs,36pt)}.zip.fe{gap:1.4mm}.zip.fe i{width:8.7mm;height:9.1mm;line-height:9.1mm;font-size:var(--fs,30pt)}.zip.be{gap:.3mm}.zip.be i{width:4.4mm;height:6.4mm;line-height:6.4mm;font-size:var(--fs,16pt)}';
 let f=$('prframe');if(f)f.remove();f=document.createElement('iframe');f.id='prframe';f.style.cssText='position:fixed;left:-9999px;width:152mm;height:105mm;border:0';document.body.appendChild(f);
 const d=f.contentDocument;d.open();d.write('<!DOCTYPE html><html><head><meta charset="utf-8"><title>ใบตอบรับ</title><style>'+css+'</style></head><body>'+list.map(r=>sheets(r,s)).join('')+'</body></html>');d.close();
 const go=()=>{f.contentWindow.focus();f.contentWindow.print()},fs=d.fonts,txt='กขคงจabc012 ()/-';
 Promise.race([fs&&fs.load?Promise.all([fs.load('400 16pt "TH SarabunPSK"',txt),fs.load('700 16pt "TH SarabunPSK"',txt)]).then(()=>fs.ready):Promise.resolve(),new Promise(r=>setTimeout(r,3000))]).catch(()=>{}).then(()=>setTimeout(go,150))}
$('pAll').onclick=()=>pr(D);$('pClr').onclick=()=>{SEL.clear();$('rg').value='';render()};
$('pf').onclick=()=>pr([D[idx]],'f');$('pb').onclick=()=>pr([D[idx]],'b');


(function(){const M=["กราบขอขอบพระคุณ ที่สนับสนุนค่ากาแฟ","ขอบคุณที่ช่วยสนับสนุนค่า Token Ai","ขอให้เจริญๆ","การงานรุ่งเรือง","ร่ำรวยๆ","สุขภาพดีมีสุข","มีความสุขความเจริญ","มั่งคั่ง มั่งมี","สาธุๆ","ขอบคุณหลายๆเด้ออออ"];
 const build=()=>{const rows=Math.max(4,Math.ceil(innerHeight/103)),mk=(i,n)=>{const k=i%M.length,arr=M.slice(k).concat(M.slice(0,k)),one='<span>'+arr.join('</span><span>')+'</span>';return one.repeat(n)};
  $('cfr').innerHTML=Array.from({length:rows},(_,i)=>'<div class="row'+(i%2?' rv':'')+'"><div class="trk" style="animation-duration:'+(170+(i*13)%60)+'s;animation-delay:-'+(10+(i*7)%25)+'s">'+mk(i,2)+'</div></div>').join('');
  [...$('cfr').querySelectorAll('.trk')].forEach((tr,i)=>{const w1=tr.scrollWidth/2;if(w1>0)tr.innerHTML=mk(i,2*Math.max(1,Math.ceil(innerWidth*1.1/w1)))})};
 const open=()=>{const q=$('qrimg');if(q&&!q.src&&q.dataset.src)q.src=q.dataset.src;$('cf').classList.add('on');build()},close=()=>$('cf').classList.remove('on');
 $('cfbtn').onclick=open;$('cfx').onclick=close;$('cf').addEventListener('click',e=>{if(e.target.classList.contains('cfb'))close()});document.addEventListener('keydown',e=>{if(e.key=='Escape')close()})})();
$('cuslist').addEventListener('click',e=>{const ci=e.target.closest('.ci');if(ci){const c=CUS.find(x=>String(x.id)==ci.dataset.id);if(c){delete POS[c.m+c.s+'c'+c.id];CUS=CUS.filter(x=>x!==c)}}else if(e.target.id=='cusAll'){CUS.forEach(c=>delete POS[c.m+c.s+'c'+c.id]);CUS=[]}else return;lv();if($('big').classList.contains('on'))bg();sch()});
const KEY='ocs_v3',SCHEMA=3,IDS=['ft','fz'];let _st;
function sch(){clearTimeout(_st);_st=setTimeout(save,400)}
function save(){try{localStorage.setItem(KEY,JSON.stringify({schema:SCHEMA,exp:Date.now()+14*864e5,mode:cmode(),ids:Object.fromEntries(IDS.map(i=>[i,$(i).value])),POS,CUS}))}catch(e){}}
['input','change','click'].forEach(ev=>document.addEventListener(ev,sch));
function restore(){try{const s=JSON.parse(localStorage.getItem(KEY)||'null');if(!s)return;if(s.schema!==SCHEMA||!s.exp||s.exp<Date.now()){localStorage.removeItem(KEY);return}
 IDS.forEach(i=>{if(s.ids&&s.ids[i]!=null)$(i).value=s.ids[i]});POS=s.POS||{};Object.keys(POS).forEach(k=>{const o=POS[k];if(!o||!isFinite(o.dx)||!isFinite(o.dy)||Math.abs(o.dx)>200||Math.abs(o.dy)>200)delete POS[k];else if(o.fs!=null&&!(o.fs>=4&&o.fs<=150))delete o.fs});CUS=(s.CUS||[]).filter(c=>c&&isFinite(c.l)&&isFinite(c.t)&&c.l>-30&&c.l<180&&c.t>-30&&c.t<130);mdUpd();render();rgl();lv();save()}catch(e){}}

document.querySelectorAll('.cl').forEach(b=>b.onclick=()=>{const x=$(b.dataset.t),o=x.style.display=='none';x.style.display=o?'':'none';b.textContent=o?'▾ ย่อ':'▸ ขยาย'});
restore();
document.fonts&&document.fonts.ready.then(()=>{lv();if($('big').classList.contains('on'))bg()});

document.addEventListener('click',e=>{const b=e.target.closest('[data-pv]');if(b)pv(+b.dataset.pv)});

(function(){if(!/^https?:/.test(location.protocol)||BUILD.startsWith('__'))return;let shown=false;
 async function chk(){if(shown||document.hidden)return;try{const r=await fetch('version.json?'+Date.now(),{cache:'no-store'});if(!r.ok)return;const v=await r.json();if(v.build&&v.build!==BUILD){shown=true;const b=document.createElement('div');b.id='upd';b.innerHTML='มีเวอร์ชันใหม่ของโปรแกรม <button type="button">โหลดเวอร์ชันใหม่</button> <span>(ข้อมูลที่นำเข้าจะหายเมื่อโหลดใหม่ — พิมพ์งานที่ค้างให้เสร็จก่อนได้)</span>';b.querySelector('button').onclick=()=>location.reload();document.body.appendChild(b)}}catch(e){}}
 chk();document.addEventListener('visibilitychange',chk);setInterval(chk,10*60*1000)})();
if('requestIdleCallback' in window&&/^https?:/.test(location.protocol))requestIdleCallback(()=>loadXLSX().catch(()=>{}),{timeout:4000});

(function(){const hw=$('hw'),open=()=>{const q=$('tkimg');if(q&&!q.src&&q.dataset.src)q.src=q.dataset.src;hw.classList.add('on')},close=()=>hw.classList.remove('on');
 $('hwbtn').onclick=open;$('hwx').onclick=close;hw.addEventListener('click',e=>{if(e.target.classList.contains('cfb'))close()});document.addEventListener('keydown',e=>{if(e.key=='Escape')close()})})();
