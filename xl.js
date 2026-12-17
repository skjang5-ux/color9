'use strict';
/* 엑셀 템플릿 엔진 (오프라인) — 서식·수식·병합·여백·배율·쪽나눔을 엑셀 파일에서 그대로 읽어 재현 */
const XL=(()=>{

/* ===== ZIP (무설치, 인터넷 불필요) ===== */
const td=new TextDecoder(),te=new TextEncoder();
const CRC=(()=>{const t=[];for(let n=0;n<256;n++){let c=n;for(let k=0;k<8;k++)c=c&1?0xEDB88320^(c>>>1):c>>>1;t[n]=c>>>0}return t})();
const crc32=b=>{let c=~0;for(let i=0;i<b.length;i++)c=CRC[(c^b[i])&255]^(c>>>8);return ~c>>>0};
async function unzip(buf){const u=new Uint8Array(buf),dv=new DataView(buf);let e=u.length-22;while(dv.getUint32(e,true)!==0x06054b50)e--;
 const n=dv.getUint16(e+10,true);let p=dv.getUint32(e+16,true);const out={};
 for(let i=0;i<n;i++){const m=dv.getUint16(p+10,true),cs=dv.getUint32(p+20,true),nl=dv.getUint16(p+28,true),el=dv.getUint16(p+30,true),cl=dv.getUint16(p+32,true),off=dv.getUint32(p+42,true);
  const name=td.decode(u.subarray(p+46,p+46+nl));const ds=off+30+dv.getUint16(off+26,true)+dv.getUint16(off+28,true);let d=u.subarray(ds,ds+cs);
  if(m===8)d=new Uint8Array(await new Response(new Blob([d]).stream().pipeThrough(new DecompressionStream('deflate-raw'))).arrayBuffer());
  out[name]=d;p+=46+nl+el+cl}return out}
function zip(files){const parts=[],cen=[];let off=0;
 for(const[name,d]of Object.entries(files)){const nb=te.encode(name),c=crc32(d);
  const h=new DataView(new ArrayBuffer(30));h.setUint32(0,0x04034b50,true);h.setUint16(4,20,true);h.setUint16(6,0x800,true);h.setUint32(14,c,true);h.setUint32(18,d.length,true);h.setUint32(22,d.length,true);h.setUint16(26,nb.length,true);
  parts.push(new Uint8Array(h.buffer),nb,d);
  const g=new DataView(new ArrayBuffer(46));g.setUint32(0,0x02014b50,true);g.setUint16(4,20,true);g.setUint16(6,20,true);g.setUint16(8,0x800,true);g.setUint32(16,c,true);g.setUint32(20,d.length,true);g.setUint32(24,d.length,true);g.setUint16(28,nb.length,true);g.setUint32(42,off,true);
  cen.push(new Uint8Array(g.buffer),nb);off+=30+nb.length+d.length}
 const cl=cen.reduce((a,b)=>a+b.length,0),en=new DataView(new ArrayBuffer(22));en.setUint32(0,0x06054b50,true);en.setUint16(8,cen.length/2,true);en.setUint16(10,cen.length/2,true);en.setUint32(12,cl,true);en.setUint32(16,off,true);
 return new Blob([...parts,...cen,new Uint8Array(en.buffer)],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'})}

/* ===== 엑셀 읽기/쓰기 ===== */
let FILES,V={},FM={},E={},dirty=false,handle=null;
const KEY=(n,a)=>n+'!'+a;
async function parseBook(files){XC=null;MEMO={};FILES=files;V={};FM={};E={};dirty=false;
 const ss=[];if(files['xl/sharedStrings.xml']){const d=new DOMParser().parseFromString(td.decode(files['xl/sharedStrings.xml']),'text/xml');
  d.querySelectorAll('si').forEach(si=>ss.push([...si.querySelectorAll('t')].filter(t=>!t.closest('rPh')).map(t=>t.textContent).join('')))}
 for(let n=1;n<=9;n++){const f=files[`xl/worksheets/sheet${n}.xml`];if(!f)continue;
  const d=new DOMParser().parseFromString(td.decode(f),'text/xml');
  d.querySelectorAll('c').forEach(c=>{const a=c.getAttribute('r'),t=c.getAttribute('t'),v=c.querySelector('v');let val=null;
   const fe=c.querySelector('f');if(fe)FM[KEY(n,a)]=fe.textContent||1;
   if(t==='inlineStr')val=[...c.querySelectorAll('t')].map(x=>x.textContent).join('');
   else if(v){val=t==='s'?ss[+v.textContent]:(t==='str'||t==='e'||t==='b')?v.textContent:Number(v.textContent)}
   if(val!==null&&val!=='')V[KEY(n,a)]=val})}}
const esc=s=>String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g,'').replace(/[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
function patch(xml,a,val){const re=new RegExp('<c r="'+a+'"((?:\\s+[\\w:]+="[^"]*")*)\\s*(/>|>[\\s\\S]*?</c>)');const m=xml.match(re);if(!m)return xml;
 const s=(m[1].match(/\ss="\d+"/)||[''])[0];let c;
 if(val===''||val==null||(typeof val==='number'&&!isFinite(val)))c=`<c r="${a}"${s}/>`;else if(typeof val==='string'&&val[0]==='=')c=`<c r="${a}"${s}><f>${esc(val.slice(1))}</f></c>`;else if(typeof val==='number')c=`<c r="${a}"${s}><v>${val}</v></c>`;
 else c=`<c r="${a}"${s} t="inlineStr"><is><t xml:space="preserve">${esc(val)}</t></is></c>`;
 return xml.replace(re,()=>c)}
function fixRows(x){const a=x.indexOf('<sheetData>'),b=x.indexOf('</sheetData>');if(a<0||b<0)return x;
 const body=x.slice(a+11,b),re=/<row r="(\d+)"([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g,rows=new Map();let m,bad=false,prev=0;
 const cre=/<c r="([A-Z]+)(\d+)"[^>]*?(?:\/>|>[\s\S]*?<\/c>)/g;
 while((m=re.exec(body))){const r=+m[1];if(r<=prev)bad=true;prev=Math.max(prev,r);
  let o=rows.get(r);if(!o){o={at:m[2],cells:new Map()};rows.set(r,o)}
  let c,last=0;cre.lastIndex=0;const inner=m[3]||'';while((c=cre.exec(inner))){const n=colN(c[1]);if(n<=last)bad=true;last=Math.max(last,n);if(o.cells.has(n))bad=true;o.cells.set(n,c[0])}}
 if(!bad)return x;
 const out=[...rows.keys()].sort((p,q)=>p-q).map(r=>{const o=rows.get(r),cs=[...o.cells.keys()].sort((p,q)=>p-q).map(k=>o.cells.get(k)).join('');return cs?`<row r="${r}"${o.at}>${cs}</row>`:`<row r="${r}"${o.at}/>`}).join('');
 return x.slice(0,a+11)+out+x.slice(b)}
function fixMerges(x){const m=x.match(/<mergeCells[^>]*>([\s\S]*?)<\/mergeCells>/);if(!m)return x;
 const keep=[],rc=[];for(const r of m[1].matchAll(/<mergeCell ref="([^"]+)"\s*\/>/g)){const ref=r[1],[a,b]=ref.split(':');if(!b||a===b)continue;
  const c1=colOf(a),r1=rowOf(a),c2=colOf(b),r2=rowOf(b);if(rc.some(q=>!(c2<q[0]||q[2]<c1||r2<q[1]||q[3]<r1)))continue;rc.push([c1,r1,c2,r2]);keep.push(ref)}
 const re=/<mergeCells[^>]*>[\s\S]*?<\/mergeCells>/;return keep.length?x.replace(re,()=>`<mergeCells count="${keep.length}">${keep.map(k=>`<mergeCell ref="${k}"/>`).join('')}</mergeCells>`):x.replace(re,'')}
function sigDrawings(out){SIGP={};
 for(const n in SIG){const list=SIG[n];if(!list||!list.length)continue;const P=`xl/worksheets/sheet${n}.xml`;if(!out[P])continue;let x=td.decode(out[P]);if(/<drawing[\s>\/]/.test(x))continue;
  xlInit();const sh=XC.sh[n];if(!sh)continue;
  const cwE=c=>{const k=sh.cols.find(q=>q[0]<=c&&c<=q[1]);return k&&k[3]?0:Math.round((k?k[2]:sh.dc)*7)},rhE=r=>sh.hid[r]?0:Math.round((sh.rows[r]||sh.dr)*4/3);
  const sm=(f,a,b)=>{let s=0;for(let i=a;i<=b;i++)s+=f(i);return s},loc=(f,p)=>{let i=1;while(i<3000){const s=f(i);if(p<s)break;p-=s;i++}return[i-1,p]},E=v=>Math.round(v*9525);
  const D=[],R=[];let id=0;
  for(const o of list){const c0=colOf(o.a),r0=rowOf(o.a),m=sh.merges.find(q=>q.c1===c0&&q.r1===r0),c9=m?m.c2:c0,r9=m?m.r2:r0,
   g=sigGeom(o,sm(cwE,c0,c9),sm(rhE,r0,r9)),X=Math.max(0,sm(cwE,1,c0-1)+g.l),Y=Math.max(0,sm(rhE,1,r0-1)+g.t),[ci,co]=loc(cwE,X),[ri,ro]=loc(rhE,Y);id++;
   out[`xl/media/sig${n}_${id}.png`]=b64u8(o.src);
   D.push(`<xdr:oneCellAnchor><xdr:from><xdr:col>${ci}</xdr:col><xdr:colOff>${E(co)}</xdr:colOff><xdr:row>${ri}</xdr:row><xdr:rowOff>${E(ro)}</xdr:rowOff></xdr:from><xdr:ext cx="${E(g.w)}" cy="${E(g.h)}"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="${id+1}" name="Signature ${id}"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr><xdr:blipFill><a:blip r:embed="rId${id}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${E(g.w)}" cy="${E(g.h)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`);
   R.push(`<Relationship Id="rId${id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/sig${n}_${id}.png"/>`)}
  const H='<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n',dn=`xl/drawings/drawing${+n+1}.xml`,dr=`xl/drawings/_rels/drawing${+n+1}.xml.rels`,sr=`xl/worksheets/_rels/sheet${n}.xml.rels`,
   rel=`<Relationship Id="rIdSig" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing${+n+1}.xml"/>`;
  out[dn]=te.encode(H+`<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${D.join('')}</xdr:wsDr>`);
  out[dr]=te.encode(H+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${R.join('')}</Relationships>`);
  out[sr]=te.encode(out[sr]?td.decode(out[sr]).replace('</Relationships>',rel+'</Relationships>'):H+`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rel}</Relationships>`);
  if(!/<worksheet[^>]*xmlns:r=/.test(x))x=x.replace('<worksheet ','<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
  const tag='<drawing r:id="rIdSig"/>',m2=x.match(/<(?:legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)[\s>\/]/);
  x=m2?x.replace(m2[0],()=>tag+m2[0]):x.replace('</worksheet>',()=>tag+'</worksheet>');out[P]=te.encode(x);
  let ct=td.decode(out['[Content_Types].xml']);if(!/Extension="png"/.test(ct))ct=ct.replace('<Default ','<Default Extension="png" ContentType="image/png"/><Default ');
  ct=ct.replace('</Types>',`<Override PartName="/${dn}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>`);out['[Content_Types].xml']=te.encode(ct);
  SIGP[n]=[dn,dr,sr,...Object.keys(out).filter(k=>k.startsWith(`xl/media/sig${n}_`))]}}
function patchedFiles(){const out={...FILES},by={};
 for(const k in E){const[n,a]=k.split('!');(by[n]=by[n]||[]).push([a,E[k]])}
 for(const n in by){const p=`xl/worksheets/sheet${n}.xml`;let x=td.decode(out[p]);by[n].forEach(([a,v])=>x=patch(x,a,v));out[p]=te.encode(x)}
 for(const k of Object.keys(out))if(/^xl\/worksheets\/sheet\d+\.xml$/.test(k))out[k]=te.encode(fixMerges(fixRows(td.decode(out[k]))));
 let w=td.decode(out['xl/workbook.xml']);const cp='<calcPr calcId="191029" fullCalcOnLoad="1"/>';
 w=/<calcPr[^>]*\/>/.test(w)?w.replace(/<calcPr[^>]*\/>/,cp):w.replace('</workbook>',cp+'</workbook>');out['xl/workbook.xml']=te.encode(w);
 sigDrawings(out);return out}
async function buildXlsx(){return zip(patchedFiles())}
const g=(n,a)=>{const k=KEY(n,a);return k in E?E[k]:(V[k]??'')};
const num=x=>Number(x)||0,won=x=>num(x).toLocaleString('ko-KR');

const d2s=v=>{if(v===''||v==null)return'';const x=Math.round(Date.parse(v+'T00:00:00Z')/864e5)+25569;return isFinite(x)?x:''};
const s2d=v=>v===''||isNaN(v)?'':new Date((v-25569)*864e5).toISOString().slice(0,10);

/* ===== 엑셀 서식 그대로 미리보기/인쇄 (서식·수식·병합·여백·배율·쪽나눔을 엑셀 파일에서 읽어 재현) ===== */
let XC=null,MEMO={},SIG={},SIGP={};
/* ----- 서명·도장 이미지 (화면·인쇄·엑셀 공통 계산) ----- */
function sigGeom(o,cw,ch){const nw=+o.w||200,nh=+o.h||80,k=Math.min(cw*0.92/nw,ch*0.92/nh)*((+o.sc||100)/100),iw=nw*k,ih=nh*k;return{w:iw,h:ih,l:(cw-iw)/2+(+o.dx||0),t:(ch-ih)/2+(+o.dy||0)}}
const b64u8=s=>{const b=atob(s.slice(s.indexOf(',')+1)),u=new Uint8Array(b.length);for(let i=0;i<b.length;i++)u[i]=b.charCodeAt(i);return u};
const colN=s=>{let n=0;for(const ch of s)n=n*26+ch.charCodeAt(0)-64;return n};
const colL=n=>{let s='';while(n>0){s=String.fromCharCode(65+(n-1)%26)+s;n=Math.floor((n-1)/26)}return s};
const rowOf=a=>+a.match(/\d+/)[0],colOf=a=>colN(a.match(/[A-Z]+/)[0]);
const THEME=['#FFFFFF','#000000','#EEECE1','#1F497D','#4F81BD','#C0504D','#9BBB59','#8064A2','#4BACC6','#F79646'];
const xcol=e=>{if(!e)return null;const r=e.getAttribute('rgb');if(r)return'#'+r.slice(2);const t=e.getAttribute('theme');return t!=null?THEME[+t]||'#000':null};
const BUILTIN={0:'General',1:'0',2:'0.00',3:'#,##0',4:'#,##0.00',9:'0%',10:'0.00%',14:'yyyy-mm-dd'};
const A_=(e,k)=>e?e.getAttribute(k):null;

function shiftF(t,dr,dc){return t.replace(/"(?:[^"]|"")*"|((?:'[^']+'|[\w가-힣.]+)!)?(\$?)([A-Z]{1,3})(\$?)(\d+)(?![\w(])/g,(m,sh,d1,c,d2,r)=>m[0]==='"'?m:(sh||'')+d1+(d1?c:colL(colN(c)+dc))+d2+(d2?r:(+r+dr)))}
function parseStyles(files){const d=new DOMParser().parseFromString(td.decode(files['xl/styles.xml']),'text/xml'),q=p=>[...d.querySelectorAll(p)];
 const nf={};q('numFmts > numFmt').forEach(e=>nf[e.getAttribute('numFmtId')]=e.getAttribute('formatCode'));
 const fonts=q('fonts > font').map(f=>({b:!!f.querySelector('b'),i:!!f.querySelector('i'),u:!!f.querySelector('u'),sz:A_(f.querySelector('sz'),'val')||11,c:xcol(f.querySelector('color'))||'#000',n:A_(f.querySelector('name'),'val')||'맑은 고딕'}));
 const fills=q('fills > fill').map(f=>{const p=f.querySelector('patternFill');return p&&p.getAttribute('patternType')==='solid'?xcol(p.querySelector('fgColor')):null});
 const bs=q('borders > border').map(b=>{const o={};['left','right','top','bottom'].forEach(s=>{const e=[...b.children].find(x=>x.localName===s),st=A_(e,'style');o[s]=st?{st,c:xcol(e.querySelector('color'))||'#000'}:null});return o});
 const xfs=q('cellXfs > xf').map(x=>{const a=x.querySelector('alignment');return{nf:x.getAttribute('numFmtId'),f:fonts[+x.getAttribute('fontId')],fill:fills[+x.getAttribute('fillId')],b:bs[+x.getAttribute('borderId')],h:A_(a,'horizontal'),v:A_(a,'vertical'),w:A_(a,'wrapText')==='1',ind:+A_(a,'indent')||0}});
 return{nf,xfs}}
function parseSheet(files,n){const d=new DOMParser().parseFromString(td.decode(files[`xl/worksheets/sheet${n}.xml`]),'text/xml'),sh={cells:{},rows:{},cols:[],merges:[],brk:[]};
 sh.hid={};const fp=d.querySelector('sheetFormatPr');sh.dr=+A_(fp,'defaultRowHeight')||15;sh.dc=+A_(fp,'defaultColWidth')||9.140625;
 d.querySelectorAll('cols > col').forEach(c=>sh.cols.push([+A_(c,'min'),+A_(c,'max'),+A_(c,'width'),A_(c,'hidden')==='1']));
 const master={};
 d.querySelectorAll('sheetData > row').forEach(r=>{sh.rows[+A_(r,'r')]=A_(r,'ht')?+A_(r,'ht'):null;sh.hid[+A_(r,'r')]=A_(r,'hidden')==='1';
  r.querySelectorAll('c').forEach(c=>{const a=A_(c,'r'),f=c.querySelector('f'),o={s:+A_(c,'s')||0};
   if(f){let t=f.textContent;if(A_(f,'t')==='shared'){const si=A_(f,'si');if(t)master[si]={a,t};else{const m=master[si];t=shiftF(m.t,rowOf(a)-rowOf(m.a),colOf(a)-colOf(m.a))}}o.f=t}
   sh.cells[a]=o})});
 d.querySelectorAll('mergeCells > mergeCell').forEach(m=>{const[x,y0]=m.getAttribute('ref').split(':'),y=y0||x;sh.merges.push({c1:colOf(x),r1:rowOf(x),c2:colOf(y),r2:rowOf(y)})});
 const pm=d.querySelector('pageMargins');sh.mg={};['left','right','top','bottom','footer'].forEach(k=>sh.mg[k]=+A_(pm,k)||0);
 const ps=d.querySelector('pageSetup');sh.land=A_(ps,'orientation')==='landscape';sh.scale=+A_(ps,'scale')||100;sh.fw=A_(ps,'fitToWidth')==null?1:+A_(ps,'fitToWidth');sh.fh=A_(ps,'fitToHeight')==null?1:+A_(ps,'fitToHeight');
 sh.fit=!!d.querySelector('sheetPr > pageSetUpPr[fitToPage="1"]');sh.center=!!d.querySelector('printOptions[horizontalCentered="1"]');
 d.querySelectorAll('rowBreaks > brk').forEach(b=>sh.brk.push(+b.getAttribute('id')));
 const ft=d.querySelector('oddFooter');sh.footer=ft?ft.textContent:'';return sh}
function xlInit(){if(XC&&XC.f===FILES)return XC;const wb=new DOMParser().parseFromString(td.decode(FILES['xl/workbook.xml']),'text/xml');
 const dn={};wb.querySelectorAll('definedName').forEach(e=>dn[e.getAttribute('name')+':'+e.getAttribute('localSheetId')]=e.textContent);
 XC={f:FILES,names:[...wb.querySelectorAll('sheets > sheet')].map(s=>s.getAttribute('name')),dn,st:parseStyles(FILES),sh:{}};
 for(let n=1;n<=XC.names.length;n++)XC.sh[n]=parseSheet(FILES,n);return XC}

/* ----- 수식 엔진 ----- */
const flat=v=>Array.isArray(v)?v:[v],bool=v=>typeof v==='boolean'?v:typeof v==='number'?v!==0:v!=='';
const xn=x=>typeof x==='number'?x:x===''||x==null?0:typeof x==='boolean'?+x:isNaN(x)?0:+x;
const str=v=>Array.isArray(v)?str(v[0]):typeof v==='number'?String(+v.toPrecision(15)):typeof v==='boolean'?(v?'TRUE':'FALSE'):v==null?'':String(v);
const cmpv=(a,b,o)=>{let x=a,y=b;const sa=typeof a==='string'&&a!=='',sb=typeof b==='string'&&b!=='';
 if(typeof a==='string'&&typeof b==='string'){x=a.toLowerCase();y=b.toLowerCase()}else if((sa&&typeof b==='number')||(sb&&typeof a==='number'))return o==='<>';else if(typeof a==='number'||typeof b==='number'){x=xn(a);y=xn(b)}
 switch(o){case'=':return x===y;case'<>':return x!==y;case'<':return x<y;case'>':return x>y;case'<=':return x<=y;default:return x>=y}};
const crit=cr=>{if(typeof cr==='number')return v=>v===cr;let s=String(cr),op='=';const m=s.match(/^(<=|>=|<>|<|>|=)([\s\S]*)$/);if(m){op=m[1];s=m[2]}
 const nn=s!==''&&!isNaN(s),re=new RegExp('^'+s.replace(/[.+^${}()|[\]\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$','i');
 return v=>{if(nn&&typeof v==='number'){const x=+s;return op==='='?v===x:op==='<>'?v!==x:op==='<'?v<x:op==='>'?v>x:op==='<='?v<=x:v>=x}
  const e=re.test(String(v));return op==='<>'?!e:op==='='?e:false}};
const serial=v=>new Date(Math.round((xn(v)-25569)*864e5));
const FN={IF:(a,c)=>bool(a[0](c))?(a[1]?a[1](c):true):(a[2]?a[2](c):false),OR:(a,c)=>a.some(x=>flat(x(c)).some(bool)),AND:(a,c)=>a.every(x=>flat(x(c)).every(bool)),
 SUM:(a,c)=>a.reduce((s,x)=>s+flat(x(c)).reduce((q,v)=>q+(typeof v==='number'?v:0),0),0),
 SUMIF:(a,c)=>{const r=a[0](c),m=crit(a[1](c)),sr=a[2]?a[2](c):r;return r.reduce((s,v,i)=>s+(m(v)&&typeof sr[i]==='number'?sr[i]:0),0)},
 COUNTIF:(a,c)=>{const m=crit(a[1](c));return a[0](c).filter(m).length},COUNTA:(a,c)=>a.reduce((s,x)=>s+flat(x(c)).filter(v=>v!=='').length,0),
 N:(a,c)=>{const v=a[0](c);return typeof v==='number'?v:0},CHAR:(a,c)=>String.fromCharCode(xn(a[0](c))),
 ROUND:(a,c)=>{const p=Math.pow(10,xn(a[1]?a[1](c):0)),v=xn(a[0](c));return Math.sign(v)*Math.round(Math.abs(v)*p+1e-9)/p},
 TEXT:(a,c)=>fmtNum(a[0](c),str(a[1](c))),YEAR:(a,c)=>serial(a[0](c)).getUTCFullYear(),MONTH:(a,c)=>serial(a[0](c)).getUTCMonth()+1,DAY:(a,c)=>serial(a[0](c)).getUTCDate(),ROW:(a,c)=>rowOf(c.a),
 MAX:(a,c)=>{const v=a.flatMap(z=>flat(z(c)).filter(q=>typeof q==='number'));return v.length?Math.max(...v):0},MIN:(a,c)=>{const v=a.flatMap(z=>flat(z(c)).filter(q=>typeof q==='number'));return v.length?Math.min(...v):0},REPT:(a,c)=>str(a[0](c)).repeat(Math.max(0,Math.floor(xn(a[1](c)))))};
function refFn(t){const m=t.match(/^(?:(?:'((?:[^']|'')+)'|([^!]+))!)?(.+)$/),nm=(m[1]||'').replace(/''/g,"'")||m[2],p=m[3].replace(/\$/g,'').split(':');
 const sn=c=>nm?XC.names.indexOf(nm)+1:c.n;if(p.length===1)return c=>cellV(sn(c),p[0]);
 const c1=colOf(p[0]),r1=rowOf(p[0]),c2=colOf(p[1]),r2=rowOf(p[1]);
 return c=>{const o=[],n=sn(c);for(let r=r1;r<=r2;r++)for(let k=c1;k<=c2;k++)o.push(cellV(n,colL(k)+r));return o}}
function compile(t){const re=/\s*(?:("(?:[^"]|"")*")|(\d+\.?\d*(?:[eE][+-]?\d+)?)|((?:(?:'(?:[^']|'')+'|[\w가-힣.]+)!)?\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?)(?![\w(])|([A-Z][A-Z0-9.]*)(?=\()|(<>|<=|>=|[=<>&+\-*\/(),%^]))/y,tk=[];let m;
 while(m=re.exec(t)){if(m[1]!=null)tk.push(['s',m[1].slice(1,-1).replace(/""/g,'"')]);else if(m[2]!=null)tk.push(['n',+m[2]]);else if(m[3]!=null)tk.push(['r',m[3]]);else if(m[4]!=null)tk.push(['f',m[4]]);else tk.push(['o',m[5]])}
 let i=0;const pk=()=>tk[i],nx=()=>tk[i++],isO=(...o)=>pk()&&pk()[0]==='o'&&o.includes(pk()[1]);
 const bin=(sub,ops,mk)=>()=>{let l=sub();while(isO(...ops)){const o=nx()[1],r=sub(),L=l;l=mk(o,L,r)}return l};
 const un=()=>{if(isO('-')){nx();const e=un();return c=>-xn(e(c))}if(isO('+')){nx();return un()}let e=pr();while(isO('%')){nx();const E=e;e=c=>xn(E(c))/100}return e};
 const pw=bin(un,['^'],(o,L,r)=>c=>Math.pow(xn(L(c)),xn(r(c))));
 const mul=bin(pw,['*','/'],(o,L,r)=>o==='*'?c=>xn(L(c))*xn(r(c)):c=>xn(L(c))/xn(r(c)));
 const add=bin(mul,['+','-'],(o,L,r)=>o==='+'?c=>xn(L(c))+xn(r(c)):c=>xn(L(c))-xn(r(c)));
 const cat=bin(add,['&'],(o,L,r)=>c=>str(L(c))+str(r(c)));
 const cmp=bin(cat,['=','<>','<','>','<=','>='],(o,L,r)=>c=>cmpv(L(c),r(c),o));
 function pr(){const x=nx();if(x[0]==='n'||x[0]==='s')return()=>x[1];if(x[0]==='r')return refFn(x[1]);
  if(x[0]==='f'){nx();const a=[];if(!isO(')')){do a.push(cmp());while(isO(',')&&nx())}nx();const f=FN[x[1]];return c=>f(a,c)}
  const e=cmp();nx();return e}
 return cmp()}
function cellV(n,a){const k=n+'!'+a;if(k in E&&!(typeof E[k]==='string'&&E[k][0]==='='))return E[k];if(k in MEMO){const v=MEMO[k];return v===undefined?'':v}
 const c=XC.sh[n]&&XC.sh[n].cells[a],ov=E[k],isOv=typeof ov==='string'&&ov[0]==='=';if(!isOv&&(!c||!c.f))return g(n,a);MEMO[k]=undefined;let v;
 try{let fn;if(isOv)fn=compile(ov.slice(1));else{if(!c.fn)c.fn=compile(c.f);fn=c.fn}v=fn({n,a});if(Array.isArray(v))v=v[0]}catch(e){v='#ERR'}MEMO[k]=v;return v}

/* ----- 표시 형식 ----- */
function fmtNum(v,code){if(typeof v!=='number')return String(v);if(!code||code==='General')return String(+v.toPrecision(12));
 const secs=[];let cur='',q=false;for(const ch of code){if(ch==='"')q=!q;if(ch===';'&&!q){secs.push(cur);cur=''}else cur+=ch}secs.push(cur);
 let s=secs[0],x=v,pre='';if(secs.length>1){if(v<0){s=secs[1];x=-v}else if(v===0&&secs[2]!=null)s=secs[2]}else if(v<0){pre='-';x=-v}
 const dt=new Date(Math.round((x-25569)*864e5)),isDate=/[ymd]/i.test(s.replace(/"[^"]*"|\\./g,'')),parts=[];let pat='',pct=false;
 for(let i=0;i<s.length;i++){const ch=s[i];
  if(ch==='"'){const j=s.indexOf('"',i+1);parts.push(s.slice(i+1,j));i=j}
  else if(ch==='\\'){parts.push(s[++i]||'')}else if(ch==='['){i=s.indexOf(']',i)}else if(ch==='_'||ch==='*'){i++}
  else if(isDate&&/[ymd]/i.test(ch)){let j=i;while(s[j]&&s[j].toLowerCase()===ch.toLowerCase())j++;const L=j-i,Y=dt.getUTCFullYear(),M=dt.getUTCMonth()+1,D=dt.getUTCDate(),k=ch.toLowerCase();
   parts.push(k==='y'?(L>2?Y:String(Y).slice(2)):k==='m'?(L>1?String(M).padStart(2,'0'):M):(L>1?String(D).padStart(2,'0'):D));i=j-1}
  else if(!isDate&&/[#0,.?]/.test(ch)){let j=i;while(/[#0,.?]/.test(s[j]||''))j++;pat=s.slice(i,j);parts.push({pat});i=j-1}
  else{if(ch==='%')pct=true;parts.push(ch)}}
 return pre+parts.map(p=>{if(typeof p==='string'||typeof p==='number')return p;const[ip0,fp0='']=p.pat.split('.'),dec=fp0.length,mi=(ip0.match(/0/g)||[]).length;
  let t=(x*(pct?100:1)).toFixed(dec),[ip,fp]=t.split('.');if(ip==='0'&&mi===0)ip='';ip=ip.padStart(mi,'0');if(p.pat.includes(','))ip=ip.replace(/\B(?=(\d{3})+(?!\d))/g,',');return ip+(dec?'.'+fp:'')}).join('')}

/* ----- 렌더링 ----- */
const BW={thin:'1px solid',medium:'2px solid',thick:'3px solid',hair:'1px dotted',dotted:'1px dotted',dashed:'1px dashed',double:'3px double',mediumDashed:'2px dashed',dashDot:'1px dashed'};
let RAW={};
function xlPages(n){xlInit();MEMO={};RAW={};const sh=XC.sh[n],st=XC.st,E_=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 const DN=XC.dn['_xlnm.Print_Area:'+(n-1)],MS=[...DN.matchAll(/\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)/g)],A0=MS[0],A9=MS[MS.length-1],c1=colN(A0[1]),r1=+A0[2],c2=colN(A0[3]),r2=+A9[4];
 const T=XC.dn['_xlnm.Print_Titles:'+(n-1)],tm=T&&T.match(/\$(\d+):\$(\d+)/),tr=tm?[+tm[1],+tm[2]]:null;
 const cw=c=>{const k=sh.cols.find(x=>x[0]<=c&&c<=x[1]);return k&&k[3]?0:Math.round((k?k[2]:sh.dc)*8)},rh=r=>sh.hid[r]?0:(sh.rows[r]||sh.dr)*4/3;
 const PW=sh.land?1122.5:793.7,PH=sh.land?793.7:1122.5,mg=sh.mg,aw=PW-(mg.left+mg.right)*96,ah=PH-(mg.top+mg.bottom)*96;
 let W=0,H=0;for(let c=c1;c<=c2;c++)W+=cw(c);for(let r=r1;r<=r2;r++)H+=rh(r)+(sh.hid[r]?0:2.0);
 let s=1;if(sh.fit){s=Math.min(1,aw/W);if(sh.fh!==0)s=Math.min(s,ah/H)}else s=sh.scale/100;
 const one=sh.fit&&sh.fh===1&&sh.fw===1,tH=tr?(()=>{let h=0;for(let r=tr[0];r<=tr[1];r++)h+=rh(r);return h})():0,pages=[];
 if(one)pages.push([r1,r2]);else{let st0=r1,acc=0,tt=0;const bk=new Set(sh.brk);
  for(let r=r1;r<=r2;r++){const h=rh(r)*s;if(acc+h>ah-tt+0.5&&r>st0){pages.push([st0,r-1]);st0=r;acc=0;tt=tH*s}acc+=h;if(bk.has(r)&&r<r2){pages.push([st0,r]);st0=r+1;acc=0;tt=tH*s}}pages.push([st0,r2])}
 for(let q=pages.length-1;q>=0;q--){let any=false;for(let r=pages[q][0];r<=pages[q][1];r++)if(!sh.hid[r])any=true;if(!any)pages.splice(q,1)}
 const mm={},cov=new Set();sh.merges.forEach(m=>{mm[colL(m.c1)+m.r1]=m;for(let r=m.r1;r<=m.r2;r++)for(let c=m.c1;c<=m.c2;c++)if(r!==m.r1||c!==m.c1)cov.add(colL(c)+r)});
 const xf=a=>st.xfs[(sh.cells[a]||{}).s||0],bd=(x,m)=>{const M=x.b;let b={...M};if(m){const tr_=st.xfs[(sh.cells[colL(m.c2)+m.r1]||{}).s||0].b,bl=st.xfs[(sh.cells[colL(m.c1)+m.r2]||{}).s||0].b;b.right=tr_.right||M.right;b.bottom=bl.bottom||M.bottom}return b};
 const cell=(a,r,pe)=>{const x=xf(a),m=mm[a],v=cellV(n,a);if(cov.has(a))return'';let cs=1,rs=1,hh=rh(r);
  if(m){cs=0;for(let k=m.c1;k<=Math.min(m.c2,c2);k++)if(cw(k))cs++;if(!cs)return'';rs=Math.min(m.r2,pe)-m.r1+1;hh=0;rs=0;for(let k=m.r1;k<=Math.min(m.r2,pe);k++){hh+=rh(k);if(!sh.hid[k])rs++}}
  let t=v===''?'':fmtNum(v,st.nf[x.nf]||BUILTIN[x.nf]||'General');const b=bd(x,m),f=x.f;
  let col=f.c;if(n===5&&/^[HI]$/.test(a[0])&&(rowOf(a)===10||rowOf(a)>=17)){if(/일치/.test(t))col='#2E7D5B';else if(/차액|입력|초과/.test(t))col='#B7791F'}
  const al=x.h==='center'||x.h==='centerContinuous'?'center':x.h==='right'?'right':x.h==='left'?'left':typeof v==='number'?'right':'left',jc=al==='center'?'center':al==='right'?'flex-end':'flex-start',ai=x.v==='top'?'flex-start':x.v==='center'?'center':'flex-end';
  let at='';const ce=sh.cells[a];if(ce){const k=n+'!'+a,ovr=(k in E)&&!(typeof E[k]==='string'&&E[k][0]==='='),live=!!ce.f&&!ovr,code=st.nf[x.nf]||BUILTIN[x.nf]||'General',isD=/[ymd]/i.test(code.replace(/"[^"]*"|\\./g,''));
   RAW[k]={disp:t,raw:v===''?'':typeof v==='number'?(isD?s2d(v):/%/.test(code)?String(+(v*100).toPrecision(12))+'%':String(v)):String(v),isD,ov:v,w:x.w,fx:!!ce.f};at=` class="ed${live?' fx':''}"${live?' title="수식 칸 — 수정하면 값으로 대체됩니다 (= 만 입력하면 수식 복원)"':''} contenteditable="plaintext-only" spellcheck="false" data-k="${k}"`}
  const bs=['left','right','top','bottom'].map(k=>b[k]?`border-${k}:${BW[b[k].st]||'1px solid'} ${b[k].c};`:'').join('');
  const sgl=(SIG[n]||[]).filter(o=>o.a===a);let ov='';
  if(sgl.length){let cwp=0;const q0=colOf(a),q9=m?Math.min(m.c2,c2):q0;for(let q=q0;q<=q9;q++)cwp+=cw(q);
   ov=sgl.map(o=>{const g=sigGeom(o,cwp,hh);return`<img class="sg" src="${o.src}" alt="" style="position:absolute;left:${g.l.toFixed(1)}px;top:${g.t.toFixed(1)}px;width:${g.w.toFixed(1)}px;height:${g.h.toFixed(1)}px;max-width:none;z-index:3;pointer-events:none">`}).join('')}
  return`<td data-r="${r}" data-rs="${rs}" colspan="${cs}" rowspan="${rs}" style="${bs}${ov?'position:relative;':''}${x.fill?'background:'+x.fill+';':''}"><div style="height:${hh}px;overflow:hidden;display:flex;align-items:${ai};padding:0 ${2}px 0 ${2+x.ind*8}px;font:${f.i?'italic ':''}${f.b?700:400} ${f.sz}pt '${f.n}','Malgun Gothic',sans-serif;color:${col};${f.u?'text-decoration:underline;':''}"><div${at} style="width:100%;min-height:1.2em;text-align:${al};line-height:1.2;white-space:${x.w?'pre-wrap':'pre'};word-break:keep-all;overflow-wrap:anywhere">${E_(t)}</div></div>${ov}</td>`};
 const rowsHtml=(a,b)=>{let h='';for(let r=a;r<=b;r++){if(sh.hid[r])continue;h+=`<tr style="height:${rh(r)}px">`;for(let c=c1;c<=c2;c++){if(!cw(c))continue;h+=cell(colL(c)+r,r,b)}h+='</tr>'}return h};
 return pages.map((pg,i)=>{let body='';if(tr&&i>0&&pg[0]>tr[1])body+=rowsHtml(tr[0],tr[1]);body+=rowsHtml(pg[0],pg[1]);
  const left=mg.left*96+(sh.center?Math.max(0,(aw-W*s)/2):0),tot=pages.length;
  const fm=sh.footer.split(/&([LCR])/),ft={L:'',C:'',R:''};for(let k=1;k<fm.length;k+=2)ft[fm[k]]=fm[k+1];
  const fz=k=>{let t=ft[k].replace('&P',i+1).replace('&N',tot);const z=(t.match(/&(\d+)/)||[])[1]||10;return`<span style="font-size:${z}pt">${E_(t.replace(/&\d+|&"[^"]*"|&[BIUSEXYK]/g,'').trim())}</span>`};
  return`<div class="xp${sh.land?' land':''}"><div class="xa" style="left:${left}px;top:${mg.top*96}px"><div style="zoom:${s};position:relative">${n===7&&i===0&&typeof LOGO!=='undefined'?`<img src="${LOGO}" alt="" style="position:absolute;left:4px;top:44px;height:48px;width:auto;z-index:2">`:''}<table style="width:${W}px"><colgroup>${Array.from({length:c2-c1+1},(_,k)=>cw(c1+k)?`<col style="width:${cw(c1+k)}px">`:'').join('')}</colgroup>${body}</table></div></div>
  ${sh.footer?`<div class="xf" style="left:${mg.left*96}px;right:${mg.left*96}px;bottom:${mg.footer*96}px">${fz('L')}${fz('C')}${fz('R')}</div>`:''}</div>`}).join('')}

/* ----- 인쇄 화면에서 바로 수정 ----- */
function parseIn(s,R){const t=s.replace(/\r/g,'').trim();if(t==='')return'';if(/^=.+/.test(t))return t;
 if(R.isD){const m=t.match(/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/);if(m)return d2s(`${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`)}
 if(typeof R.ov==='string'&&R.ov!==''&&isNaN(R.ov.replace(/,/g,'')))return s.replace(/\r/g,'').replace(/\n+$/,'');
 if(/^-?[\d,]*\.?\d+%$/.test(t))return Number(t.replace(/[,%]/g,''))/100;
 if(/^-?[\d,]*\.?\d+$/.test(t))return Number(t.replace(/,/g,''));return s.replace(/\r/g,'').replace(/\n+$/,'')}
const edTarget=e=>e.target&&e.target.classList&&e.target.classList.contains('ed')?e.target:null;
document.addEventListener('mousedown',e=>{const td=e.target.closest&&e.target.closest('.xp td');if(!td||edTarget(e))return;const ed=td.querySelector('.ed');if(ed){e.preventDefault();ed.focus()}});
document.addEventListener('focusin',e=>{const ed=edTarget(e);if(!ed)return;const R=RAW[ed.dataset.k];if(!R)return;ed.innerText=R.raw;ed.dataset.open=1;
 const rg=document.createRange();rg.selectNodeContents(ed);const s=getSelection();s.removeAllRanges();s.addRange(rg)});
document.addEventListener('keydown',e=>{const ed=edTarget(e);if(!ed)return;const R=RAW[ed.dataset.k]||{};
 if(e.key==='Escape'){ed.dataset.cancel=1;ed.blur()}else if(e.key==='Enter'&&!(e.shiftKey&&R.w)){e.preventDefault();ed.blur()}});
document.addEventListener('focusout',e=>{const ed=edTarget(e);if(!ed||!ed.dataset.open)return;const k=ed.dataset.k,R=RAW[k];delete ed.dataset.open;if(!R)return;
 const raw=ed.innerText.replace(/\n$/,''),nxt=e.relatedTarget&&e.relatedTarget.dataset&&e.relatedTarget.dataset.k;
 if(ed.dataset.cancel||raw===R.raw){delete ed.dataset.cancel;ed.innerText=R.disp;return}
 if(raw.trim()==='='&&R.fx){delete E[k];dirty=true;CB.changed(k)}else commit(k,parseIn(raw,R));const m=document.getElementById('m'),top=m.scrollTop;
 setTimeout(()=>{CB.rerender();m.scrollTop=top;if(nxt){const n=document.querySelector(`.ed[data-k="${nxt}"]`);if(n)n.focus()}},0)});

function fitSheet(n,mode){const e0=E;xlInit();const sh=XC.sh[n],P=`xl/worksheets/sheet${n}.xml`;
 const DN=XC.dn['_xlnm.Print_Area:'+(n-1)],MS=[...DN.matchAll(/\$([A-Z]+)\$(\d+):\$([A-Z]+)\$(\d+)/g)],A0=MS[0],A9=MS[MS.length-1],c1=colN(A0[1]),r1=+A0[2],c2=colN(A0[3]),r2=+A9[4];
 const cw=c=>{const k=sh.cols.find(x=>x[0]<=c&&c<=x[1]);return k&&k[3]?0:Math.round((k?k[2]:sh.dc)*8)},rh=r=>sh.hid[r]?0:(sh.rows[r]||sh.dr)*4/3;
 let W=0,H=0;for(let c=c1;c<=c2;c++)W+=cw(c);for(let r=r1;r<=r2;r++)H+=rh(r)+(sh.hid[r]?0:2.0);
 const PW=sh.land?1122.5:793.7,PH=sh.land?793.7:1122.5,mg=sh.mg,aw=PW-(mg.left+mg.right)*96,ah=PH-(mg.top+mg.bottom)*96;let k,x=td.decode(FILES[P]);
 const ps=f=>x=x.replace(/<pageSetup [^>]*?\/>/,m=>f(m.replace(/ (scale|fitToWidth|fitToHeight)="\d+"/g,'')));
 if(mode==='one'){const s=Math.min(1,aw/W,ah/H);k=(aw/s)/W;if(!/fitToPage="1"/.test(x))x=x.replace(/<sheetPr>([\s\S]*?)<\/sheetPr>/,'<sheetPr>$1<pageSetUpPr fitToPage="1"/></sheetPr>');ps(m=>m.replace('<pageSetup ','<pageSetup fitToWidth="1" fitToHeight="1" '))}
 else{let s=mode.scale/100;const T=XC.dn['_xlnm.Print_Titles:'+(n-1)],tm=T&&T.match(/\$(\d+):\$(\d+)/);let tH=0;if(tm)for(let r=+tm[1];r<=+tm[2];r++)tH+=rh(r);
 const br=new Set(sh.brk);let seg=0,acc=0,idx=0;for(let r=r1;r<=r2;r++){acc+=rh(r);if(br.has(r)||r===r2){seg=Math.max(seg,acc+(idx>0?tH:0));acc=0;idx++}}
 if(seg>0)s=Math.min(s,0.97*ah/seg);const pct=Math.floor(s*100);s=pct/100;k=Math.max(1,aw/(W*s));if(!/fitToPage="1"/.test(x))x=x.replace(/<sheetPr>([\s\S]*?)<\/sheetPr>/,'<sheetPr>$1<pageSetUpPr fitToPage="1"/></sheetPr>');ps(m=>m.replace('<pageSetup ','<pageSetup fitToWidth="1" fitToHeight="0" '));{const bs=[...br].filter(b=>b>=r1&&b<r2).sort((a,b)=>a-b);if(bs.length){const ref=DN.split('!')[0],cl=(u,v)=>ref+'!$'+A0[1]+'$'+u+':$'+A0[3]+'$'+v;let st=r1;const parts=[];bs.forEach(b=>{parts.push(cl(st,b));st=b+1});parts.push(cl(st,r2));let wb=td.decode(FILES['xl/workbook.xml']);wb=wb.replace(/<definedName([^>]*)>([^<]*)<\/definedName>/g,(m,at,t)=>/_xlnm\.Print_Area/.test(at)&&new RegExp('localSheetId="'+(n-1)+'"').test(at)?'<definedName'+at+'>'+parts.join(',')+'</definedName>':m);FILES['xl/workbook.xml']=te.encode(wb)}}}
 if(k>1.001)x=x.replace(/<col min="(\d+)" max="(\d+)" width="([\d.]+)"/g,(m,a,b,w)=>`<col min="${a}" max="${b}" width="${(w*k).toFixed(4)}"`);
 FILES[P]=te.encode(x);parseBook(FILES);E=e0}

function fontScale(f){if(!f||f===1)return;let x=td.decode(FILES['xl/styles.xml']);const a=x.indexOf('<fonts'),b=x.indexOf('</fonts>');if(a<0||b<0)return;
 const bump=z=>z<=12?Math.round(z*f*2)/2:z<=16?Math.round(z*(1+(f-1)*0.6)*2)/2:Math.round(z*(1+(f-1)*0.3)*2)/2;
 const seg=x.slice(a,b).replace(/<sz val="([\d.]+)"\/>/g,(m,z)=>`<sz val="${bump(+z)}"/>`);FILES['xl/styles.xml']=te.encode(x.slice(0,a)+seg+x.slice(b));XC=null}
function autoRows(n){const e0=E;xlInit();const sh=XC.sh[n],html=xlPages(n),box=document.createElement('div');box.className='__m';box.style.cssText='position:absolute;left:-99999px;top:0;width:1400px';
 box.innerHTML='<style>.__m .xp{zoom:1!important;height:auto!important;overflow:visible!important}.__m .xa div{zoom:1!important}</style>'+html;document.body.appendChild(box);
 const need={},lastVis=(r,rs)=>{let k=r,c=1;while(c<rs){k++;if(!sh.hid[k])c++}return k};
 box.querySelectorAll('td[data-r]').forEach(t=>{const o=t.firstElementChild,i=o&&o.firstElementChild;if(!i||!i.textContent.trim())return;const r=+t.dataset.r,rs=+t.dataset.rs,h=i.offsetHeight*1.05,cur=o.clientHeight;
  if(h>cur+0.5){const L=lastVis(r,rs),base=need[L]||(sh.rows[L]||sh.dr)*4/3;need[L]=Math.max(base,(sh.rows[L]||sh.dr)*4/3+(h-cur))}});
 box.remove();const P=`xl/worksheets/sheet${n}.xml`;let x=td.decode(FILES[P]),ch=0;
 for(const r in need){const pt=(Math.ceil(need[r]*0.75*20)/20).toFixed(2);x=x.replace(new RegExp(`<row r="${r}"([^>]*)>`),(m,at)=>{ch++;at=/ ht="/.test(at)?at.replace(/ ht="[\d.]+"/,` ht="${pt}"`):at+` ht="${pt}"`;if(!/customHeight/.test(at))at+=' customHeight="1"';return`<row r="${r}"${at}>`})}
 if(ch){FILES[P]=te.encode(x);parseBook(FILES);E=e0}return ch}

function buildSheet(n){const out=patchedFiles();xlInit();MEMO={};const sh=XC.sh[n],P=`xl/worksheets/sheet${n}.xml`;let x=td.decode(out[P]);
 x=x.replace(/<c r="([A-Z]+\d+)"([^>]*?)(?<!\/)>((?:(?!<\/c>)[\s\S])*?)<\/c>/g,(m,a,at,inner)=>{if(!/<f[\s>\/]/.test(inner))return m;const ov=E[n+'!'+a];let ft=typeof ov==='string'&&ov[0]==='='?ov.slice(1):(sh.cells[a]&&sh.cells[a].f);
  if(ft==null){const mm=inner.match(/<f[^>]*>([^<]*)<\/f>/);ft=mm?mm[1].replace(/&lt;/g,'<').replace(/&gt;/g,'>').replace(/&amp;/g,'&'):null}
  const v=cellV(n,a),keep=ft&&ft.indexOf('!')<0;at=at.replace(/ t="[^"]*"/,'');let t='',b='';
  if(typeof v==='number'&&isFinite(v))b=`<v>${v}</v>`;else if(typeof v==='boolean'){t=' t="b"';b=`<v>${+v}</v>`}else if(v!==''&&v!=null&&typeof v!=='number'){t=' t="str"';b=`<v>${esc(v)}</v>`}
  return `<c r="${a}"${at}${t}>${keep?`<f>${esc(ft)}</f>`:''}${b}</c>`});
 out[P]=te.encode(x);
 const relsX=td.decode(out['xl/_rels/workbook.xml.rels']),rd=new DOMParser().parseFromString(relsX,'text/xml'),tgt={};[...rd.querySelectorAll('Relationship')].forEach(r=>tgt[r.getAttribute('Id')]=r.getAttribute('Target'));
 let w=td.decode(out['xl/workbook.xml']);const wd=new DOMParser().parseFromString(w,'text/xml'),sheets=[...wd.querySelectorAll('sheets > sheet')];let keepIdx=-1,keepRid='';
 sheets.forEach((el,i)=>{const id=el.getAttribute('r:id'),m=(tgt[id]||'').match(/sheet(\d+)\.xml$/);if(m&&+m[1]===n){keepIdx=i;keepRid=id}});
 w=w.replace(/<sheet [^>]*\/>/g,m=>m.includes(`r:id="${keepRid}"`)?m:'');
 w=w.replace(/<definedName([^>]*)>([^<]*)<\/definedName>/g,(m,at,t)=>{const l=at.match(/localSheetId="(\d+)"/);return l&&+l[1]===keepIdx?`<definedName${at.replace(/localSheetId="\d+"/,'localSheetId="0"')}>${t}</definedName>`:''});
 w=w.replace(/ activeTab="\d+"/,'').replace(/ firstSheet="\d+"/,'');out['xl/workbook.xml']=te.encode(w);
 let rx=relsX;for(const id in tgt){const m=tgt[id].match(/worksheets\/sheet(\d+)\.xml$/);if(m&&+m[1]!==n)rx=rx.replace(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*/>`),'')}out['xl/_rels/workbook.xml.rels']=te.encode(rx);
 let ct=td.decode(out['[Content_Types].xml']);for(const k of Object.keys(out)){const m=k.match(/^xl\/worksheets\/sheet(\d+)\.xml$/);if(m&&+m[1]!==n){delete out[k];delete out[`xl/worksheets/_rels/sheet${m[1]}.xml.rels`];ct=ct.replace(new RegExp(`<Override [^>]*PartName="/xl/worksheets/sheet${m[1]}\\.xml"[^>]*/>`),'')}}for(const k in SIGP)if(+k!==n){SIGP[k].forEach(p=>delete out[p]);ct=ct.replace(new RegExp(`<Override [^>]*PartName="/xl/drawings/drawing${+k+1}\\.xml"[^>]*/>`),'')}
 if(n!==1){for(const k of ['xl/drawings/drawing1.xml','xl/drawings/_rels/drawing1.xml.rels','xl/media/image1.jpeg'])delete out[k];ct=ct.replace(/<Override [^>]*PartName="\/xl\/drawings\/drawing1\.xml"[^>]*\/>/,'')}
 out['[Content_Types].xml']=te.encode(ct);
 if(out['docProps/app.xml'])out['docProps/app.xml']=te.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Excel</Application></Properties>');
 return zip(out)}

const CB={rerender(){},changed(){}};
function commit(k,v){E[k]=v;dirty=true;CB.changed(k,v)}
return{CB,buildSheet:n=>buildSheet(n),sheetName:n=>{xlInit();return XC.names[n-1]},fontScale,autoRows,isF:(n,a)=>{const c=xlInit().sh[n].cells[a];return !!(c&&c.f)},fit:fitSheet,merges:n=>xlInit().sh[n].merges,calc:(n,a)=>{xlInit();return cellV(n,a)},resetMemo:()=>{MEMO={}},hideRows:(n,l)=>{const P=`xl/worksheets/sheet${n}.xml`;let x=td.decode(FILES[P]);l.forEach(r=>{x=x.replace(new RegExp(`<row r="${r}"(?!\\d)`),`<row r="${r}" hidden="1"`)});FILES[P]=te.encode(x);const e0=E;parseBook(FILES);E=e0},serial:d2s,fromSerial:s2d,pages:n=>xlPages(n),build:()=>buildXlsx(),
 unzipB64:async b=>unzip(Uint8Array.from(atob(b),c=>c.charCodeAt(0)).buffer),
 open:files=>{parseBook(files);return files},file:n=>td.decode(FILES[n]),putFile:(n,s)=>{FILES[n]=te.encode(s)},reparse:()=>parseBook(FILES),
 setCell:(n,a,v)=>{E[n+'!'+a]=v},tx:(n,map)=>{xlInit();const sh=XC.sh[n];if(!sh)return;const has=o=>Object.prototype.hasOwnProperty.call(map,o);
  for(const k in V){if(k.slice(0,k.indexOf('!'))!==String(n))continue;const a=k.slice(k.indexOf('!')+1),c=sh.cells[a];if(c&&c.f)continue;const v=V[k];if(typeof v==='string'&&has(v))E[k]=map[v]}
  for(const a in sh.cells){const c=sh.cells[a];if(!c||typeof c.f!=='string')continue;let f=c.f,ch=false;for(const o in map){const q='"'+o+'"';if(f.includes(q)){f=f.split(q).join('"'+String(map[o]).replace(/"/g,'""')+'"');ch=true}}if(ch)E[n+'!'+a]='='+f}},setSig:(n,l)=>{if(l&&l.length)SIG[n]=l;else delete SIG[n]},sigGeom,get:(n,a)=>g(n,a),E:()=>E,setE:o=>{E={...o}},clearE:()=>{E={}}};
})();
