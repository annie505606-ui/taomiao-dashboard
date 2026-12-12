/* 桃苗零件實績 計算引擎：輸入各報表的「列陣列」（SheetJS header:1），輸出儀表板資料 */
(function(root){
'use strict';
// ===== 設定（品項規則；明年格式改時改這裡） =====
const CFG={
 virt:['Z5021','X5183','V3166','X5139','X4305','Q9262','Q4006','X5239'],
 junk:['','None','nan','0','00','000','0000','00000','11111'],
 sign:{'一般銷貨':1,'全部退回':-1,'全退取消':1,'保證作廢':-1,'保證補償':1,'銷貨作廢':-1,'他牌退購':-1,'保證全退':-1,'銷貨作廢取消':1},
 eco:['19565R1591HAA01','20555R1691VE70C','21560R1796HES32','22550R1895VES32','22560R18A0HG91H','18560R1584HE70C'],
 sup:['17565R1584HA580','18560R1584HA580','20555R1691VA580','21560R1796HA349','22560R18AHG055','117565R1584HA580'],
 salesAll:'AFNJH6L*#', counter:'A6FHJLN',
 tgtSheet:'當月零件銷售目標', calSheet:'工作日檔', batSheet:'加強電瓶', brakeSheet:'劃線盤',
 transSheet:'8_ 轉送匯整',
 // 目標分頁：區塊標題（正則）＋列名（正則）
 T:{
  sales:/零件銷售目標/, tyre:/輪胎銷售目標/, t18:/輪胎18寸目標/, bat:/電瓶目標/, chem:/化學品促販目標/, nn:/N類.*促販目標/, six:/6類.*重點商品促販目標/
 },
 chem:[['噴油嘴','噴油嘴清洗劑',/^噴油嘴/],['TEFI','TEFI 燃油系清淨劑',/^TEFI/],['AIRCARE','AIR CARE',/^AIR ?CARE/i],['引擎清洗','引擎內部清洗劑',/^引擎清洗/],['橡塑膠','橡塑膠保護劑',/橡.*保護劑/],['玻璃','玻璃清潔液',/^玻璃清潔/]],
 sixT:{'胎壓顯示器':/胎(偵|壓)顯示器/,'行車記錄器':/^行車記錄器/,'PRO DVR':/PRO DVR/,'金屬引擎下護板':/金屬引擎下護板/,'引擎室拉桿':/引擎室拉桿/,'行動電源':/行動電源/,'底盤強化套件':/底盤強化套件/,'汽車警告喇叭':/汽車警告喇叭/,'USB':/USB/,'後座空氣濾網':/後座空氣濾網/},
 bat:{s55b24:{t:510},slnT:80}
};
// ===== 小工具 =====
const S=v=>v==null?'':String(v).trim();
const num=v=>{if(v==null||v==='')return NaN;if(typeof v==='number')return v;const n=Number(String(v).replace(/,/g,''));return n};
const add=(m,k,v)=>{if(k==null)return;m[k]=(m[k]||0)+v};
const rnd=x=>{const f=Math.floor(x),df=x-f;return df>0.5?f+1:df<0.5?f:(f%2===0?f:f+1)};
const sum=o=>Object.values(o).reduce((a,b)=>a+b,0);
const isC3=c=>c.startsWith('C3');
function hdrIdx(rows,test){for(let i=0;i<rows.length;i++){const r=rows[i];if(r&&test(r))return i}return -1}
function cols(h){const m={};h.forEach((c,i)=>{const k=S(c).replace(/[\r\n\s]/g,'');if(k&&!(k in m))m[k]=i});return m}
function serialToYMD(v){if(typeof v==='number'){const d=new Date(Math.round((Math.floor(v)-25569)*86400000));return d.toISOString().slice(0,10)}
 const s=S(v).replace(/\//g,'-');const m=s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);return m?`${m[1]}-${m[2].padStart(2,'0')}-${m[3].padStart(2,'0')}`:s}
// ===== 主計算 =====
function compute(inp){
 const err=[],warn=[];
 // 廠別對應表
 const mrows=inp.map;const mh=hdrIdx(mrows,r=>r.some(c=>S(c)==='廠別歸屬'));if(mh<0)throw new Error('廠別對應表 找不到「廠別歸屬」欄');
 const mc=cols(mrows[mh]);const U={},MOM={},NM={},STREG={};
 for(const r of mrows.slice(mh+1)){const c=S(r[mc['廠別']]);if(!c)continue;const u=S(r[mc['廠別歸屬']]);U[c]=u;MOM[c]=S(r[mc['母廠']]);if(!(u in NM))NM[u]=S(r[mc['廠名']]);if(!(u in STREG))STREG[u]=S(r[mc['區域']])}
 const MOMS={};for(const c in U){const u=U[c];if(!(u in MOMS))MOMS[u]=MOM[c]}
 const codes=Object.keys(NM).sort();const plants=codes.filter(c=>!isC3(c));
 const MOMg=c=>c in MOM?MOM[c]:c; // pandas MOM.get(c,c)
 // ---- PTR007
 const d=[];let last='';
 for(const rows of inp.ptr007){const h=hdrIdx(rows,r=>S(r[0])==='據點');if(h<0){err.push('PTR007 有檔案找不到「據點」表頭');continue}
  const c=cols(rows[h]);for(const k of ['據點','發票異動日','進出種類','零件名稱','商品','零件號碼','數量','金額','技術員','專員','整備區分'])if(!(k in c))err.push('PTR007 缺欄位「'+k+'」');
  for(const r of rows.slice(h+1)){const sh=S(r[c['據點']]);if(!sh)continue;const f=sh.slice(0,3);if(f.startsWith('C5'))continue;
   const cat=S(r[c['商品']]);const kind=S(r[c['進出種類']]);let sg=CFG.sign[kind];if(sg==null)sg=(kind==='他牌進貨'&&cat==='W')?1:0;
   const dt=serialToYMD(r[c['發票異動日']]);if(dt>last)last=dt;
   d.push({f,u:U[f],mom:MOM[f],st:isC3(f),dt,nm:S(r[c['零件名稱']]),cat,pn:S(r[c['零件號碼']]),q:num(r[c['數量']])*sg,amt:(num(r[c['金額']])||0)*sg,ps:S(r[c['專員']]),pt:S(r[c['技術員']]),rc:S(r[c['整備區分']]).slice(0,3)})}}
 if(!d.length)throw new Error('PTR007 沒有讀到任何資料');
 {const ym=last.slice(0,7);const bad=d.filter(x=>x.dt.slice(0,7)!==ym).length;if(bad)err.push(`PTR007 有 ${bad} 列不是 ${ym} 的資料（混到其他月份的檔案？）`)}
 for(const x of d){x.day=x.dt===last;if(!(x.f in U))warn.push('PTR007 據點 '+x.f+' 不在廠別對應表')}
 // 品項
 const sup=new Set(CFG.sup),eco=new Set(CFG.eco);
 const IT={
  '輪胎':x=>x.cat==='H'&&x.nm.startsWith('橫濱'),
  '18吋':x=>x.cat==='H'&&/R1[89]|R2[012]/.test(x.pn)&&x.nm.startsWith('橫濱'),
  '新超經濟':x=>x.cat==='H'&&sup.has(x.pn),'經濟型':x=>x.cat==='H'&&eco.has(x.pn),
  '電瓶':x=>x.cat==='N'&&x.nm.endsWith('電瓶'),
  'TPMS':x=>{const p=x.pn.replace(/^6/,'');return (['N','6'].includes(x.cat)&&['C8DCS00P01B','C8DCS00P02B'].includes(p))||(x.cat==='A'&&x.nm==='胎壓偵測發射器')},
  'O3':x=>{const p=x.pn.replace(/^6/,'');return ['N','6'].includes(x.cat)&&['C8HC800N01B','C8HC800Q01B','C8HC800N51'].includes(p)},
  '噴油嘴':x=>x.cat==='N'&&x.nm==='噴油嘴清洗劑','TEFI':x=>x.cat==='N'&&x.nm.endsWith('燃油系清淨劑'),
  'AIRCARE':x=>x.cat==='A'&&x.nm.toUpperCase().startsWith('AIR CARE'),'引擎清洗':x=>x.cat==='A'&&x.nm==='引擎內部清洗劑',
  '橡塑膠':x=>x.cat==='N'&&x.nm==='橡塑膠保護劑','玻璃':x=>x.cat==='N'&&x.nm==='玻璃清潔液','補充液':x=>x.cat==='N'&&x.nm==='電瓶補充液',
  'S55B24':x=>x.cat==='N'&&(x.pn.endsWith('S55B24LS')||x.pn.endsWith('S55B24RS')),'S55D23':x=>x.cat==='N'&&x.pn.endsWith('S55D23LMF'),
  'SLN':x=>x.cat==='N'&&(x.pn.endsWith('SLN1MF')||x.pn.endsWith('SLN0MF')),'劃線盤':x=>x.cat==='N'&&x.nm.includes('煞車盤')
 };
 const M={};for(const k in IT)M[k]=d.filter(IT[k]);
 const grp=(arr,key,f)=>{const o={};for(const x of arr){if(f&&!f(x))continue;const k=x[key];if(k==null||k===undefined)continue;add(o,k,x.q)}return o};
 const site=(k,f)=>grp(M[k],'u',f);const dayu=(k,f)=>grp(M[k],'u',x=>x.day&&(!f||f(x)));
 // ---- 目標
 const TS=inp.tgt[CFG.tgtSheet];if(!TS)throw new Error('每月目標檔找不到分頁「'+CFG.tgtSheet+'」');
 const isCode=h=>typeof h==='string'&&/^C[0-9A-Z]{2}$/.test(h.trim());
 function block(re){const i=TS.findIndex(r=>r&&r.some(c=>typeof c==='string'&&re.test(c)));if(i<0)throw new Error('目標分頁找不到「'+re.source+'」區塊');
  let j=i+1;while(j<TS.length){const r=TS[j]||[];if(!r.some(isCode)&&r.some(c=>typeof c==='string'&&/\d{4}\s*年/.test(c)))break;j++}return [i,j]}
 function tg(re,lab,strictNum){const [i,j]=block(re);const o={};let hdr=null;
  for(let k=i+1;k<j;k++){const r=TS[k]||[];if(r.filter(isCode).length>=3){hdr=r;continue}if(!hdr)continue;const L=S(r[1])||S(r[0]);if(!lab.test(L))continue;
   hdr.forEach((h,ci)=>{if(!isCode(h))return;const v=r[ci];if(v==null||(strictNum&&typeof v!=='number'))return;const hh=h.trim();o[U[hh]||hh]=num(v)})}
  return o}
 const KT={'全商品含櫃販':tg(CFG.T.sales,/^合計$/,true),'六類':tg(CFG.T.sales,/^6$/,true),'櫃販':tg(CFG.T.sales,/^櫃販$/,true)};
 KT['全商品不含櫃販']={...KT['全商品含櫃販']};for(const k in KT['櫃販'])KT['全商品不含櫃販'][k]=(KT['全商品不含櫃販'][k]||0)-KT['櫃販'][k];
 const tt=tg(CFG.T.tyre,/輪胎條數/),t18=tg(CFG.T.t18,/輪胎條數/),bt=tg(CFG.T.bat,/^目標$/);
 const CT={};for(const [k,,re] of CFG.chem)CT[k]=tg(CFG.T.chem,re);
 const o3t=tg(CFG.T.nn,/空氣清淨機/),tpt=tg(CFG.T.nn,/TPMS/);
 const sixT={};for(const k in CFG.sixT)sixT[k]=tg(CFG.T.six,CFG.sixT[k]);
 const Tp={};for(const c in tt)if(!isC3(c))Tp[c]=tt[c];
 // 加強電瓶、劃線盤分頁
 const norm=h=>{if(typeof h!=='string')return null;h=h.trim();if(h.startsWith('C')&&h.includes('&'))return h;if(/^C[0-9A-Za-z]{2}/.test(h))return h.slice(0,3);return null};
 function rowtg(sheet,lab,valLab,pick){const R=inp.tgt[sheet];const o={};if(!R){warn.push('每月目標檔沒有「'+sheet+'」分頁');return o}
  for(let i=0;i<R.length;i++){const r=R[i]||[];if(!r.some(c=>norm(c)&&typeof c==='string'&&c.includes('C')))continue;if(r.filter(c=>norm(c)).length<3)continue;
   if(!lab.test(S(R[i+1]&&R[i+1][0])))continue;for(let k=i+1;k<Math.min(i+8,R.length);k++){const v=R[k]||[];if(valLab.test(S(v[1]))||valLab.test(S(v[2]))||valLab.test(S(v[0]))){r.forEach((h,ci)=>{const n=norm(h);if(!n||typeof v[ci]!=='number')return;pick(o,n,v[ci])});break}}}
  return o}
 const fold=(o,n,v)=>{o[n.includes('&')?n:(n in MOM?MOM[n]:n)]=v};
 const b24t=rowtg(CFG.batSheet,/S55B24/,/^目標$/,fold),slnt=rowtg(CFG.batSheet,/SLN/,/^目標$/,fold);
 const set=(o,n,v)=>{o[n]=v};
 const mo=+last.slice(5,7),yr=last.slice(0,4),qs=Math.floor((mo-1)/3)*3+1,BQ=`${qs}–${qs+2} 月`;const hist=inp.hist||{};
 const octv={};const BM=[];for(let mm=qs;mm<mo;mm++){const ym=`${yr}-${String(mm).padStart(2,'0')}`;const h=hist[ym]||rowtg(CFG.brakeSheet,/^\d+月$/,new RegExp('^'+mm+'月$'),set);BM.push({n:mm+'月',a:{...h}});if(!hist[ym]&&!Object.keys(h).length)warn.push(`找不到 ${mm} 月劃線盤實績，季累計少算該月`);for(const k in h)add(octv,k,h[k])}
 const Tq=rowtg(CFG.brakeSheet,/^\d+月$/,/^目標$/,set);
 // 工作日
 let wdE=null,wdT=null;const CAL=inp.tgt[CFG.calSheet];
 if(CAL){const ym=last.slice(0,7);for(const r of CAL){if(!r||typeof r[0]!=='number')continue;const dd=serialToYMD(r[0]);if(dd.slice(0,7)!==ym||typeof r[3]!=='number')continue;if(dd<=last)wdE=r[3];wdT=Math.max(wdT||0,r[3])}}
 const WD=inp.wd;if(WD&&WD.t>0){const wdd=String(WD.date||'').replace(/-/g,'/');const ld=last.replace(/-/g,'/');const norm=x=>x.split('/').map((v,i)=>i?v.padStart(2,'0'):v).join('/');if(!wdd||norm(wdd)===norm(ld)){wdE=WD.e;wdT=WD.t}else if(norm(wdd)>norm(ld))err.push('PTR007 只到 '+ld+'，但 TOYOTA服務營業統計表已經是 '+wdd+'：PTR007 可能沒上傳到，或下載成「統計表」，請上傳 PTR007P1 明細');else warn.push('TOYOTA服務營業統計表日期 '+wdd+' 和資料日 '+ld+' 不同，工作天改用日曆')}
 if(wdE==null){warn.push('沒有本月工作天（TOYOTA服務營業統計表或工作日曆），應有進度以 100% 計');wdE=1;wdT=1}
 // ---- SRP801 ＋ 轉送
 const SR=inp.srp801;const sh=hdrIdx(SR,r=>r.some(c=>S(c)==='SUMAMT'));if(sh<0)throw new Error('SRP801 找不到 SUMAMT 欄');const sc=cols(SR[sh]);
 const res={'全商品不含櫃販':{},'櫃販':{},'六類':{}};const AP=new Set(CFG.salesAll),CP=new Set(CFG.counter);
 for(const r of SR.slice(sh+1)){const f=S(r[sc['DLRCD']])+S(r[sc['BRNHCD']]);const u=U[f];if(!u)continue;const a=num(r[sc['SUMAMT']])||0,pc=S(r[sc['PROCD']]),rd=S(r[sc['REDYCD']]);
  const no45=rd!=='400'&&rd!=='500';if(AP.has(pc)&&no45)add(res['全商品不含櫃販'],u,a);if(rd==='400'&&CP.has(pc))add(res['櫃販'],u,a);if(pc==='6'&&no45)add(res['六類'],u,a)}
 res['全商品含櫃販']={...res['全商品不含櫃販']};for(const k in res['櫃販'])add(res['全商品含櫃販'],k,res['櫃販'][k]);
 const tr={};const TRS=inp.trans;
 if(TRS){let hr=-1,vr=-1;for(let i=0;i<TRS.length;i++){const r=TRS[i]||[];if(hr<0&&r.slice(3).filter(c=>typeof c==='string'&&/^C\d/.test(c.trim())).length>=5)hr=i;if(r.some(c=>S(c).replace(/\s/g,'')==='轉送合計')){for(let k=i;k<Math.min(i+20,TRS.length);k++)if((TRS[k]||[]).some(c=>S(c).replace(/\s/g,'')==='零件收入')){vr=k;break}if(vr>=0)break}}
  if(hr<0||vr<0)err.push('鈑噴轉送檔找不到「轉送合計／零件收入」列');else{const H=TRS[hr],V=TRS[vr];for(let ci=3;ci<H.length;ci++){const h=S(H[ci]);if(!/^C/.test(h))continue;const v=num(V[ci]);if(isNaN(v))continue;add(tr,U[h]||h,v)}}}
 else err.push('缺鈑噴轉送檔');
 for(const k of ['全商品不含櫃販','全商品含櫃販'])for(const u in tr)add(res[k],u,tr[u]);
 // ===== D.cards =====
 const pick=(o,k)=>o[k]||0;
 const series=k=>[grp(M[k],'mom',x=>!x.st),grp(M[k],'mom',x=>x.st),grp(M[k],'mom',x=>x.day)];
 const rows=(P,Sx,Dx,T)=>plants.map(c=>[c,NM[c],STREG[c],pick(P,c),pick(Sx,c),T?pick(T,c):0,pick(Dx,c)]);
 const tsum=T=>{let s=0;for(const c in T)if(!isC3(c))s+=T[c];return s};
 const item=(name,P,Sx,Dx,t)=>({name,p:sum(P),s:sum(Sx),day:sum(Dx),t});
 const cards=[];const card=(key,title,unit,items,sites,extra)=>cards.push(Object.assign({key,title,unit,items,sites},extra||{}));
 // tyre
 {const its=[];for(const [k,l,T] of [['輪胎','全輪胎',Tp],['18吋','18吋以上',t18],['新超經濟','新超經濟',null],['經濟型','經濟型',null]]){const [P,Sx,Dx]=series(k);its.push(item(l,P,Sx,Dx,T?tsum(T):null))}
  const [P,Sx,Dx]=series('輪胎');card('tyre','輪胎','條',its,rows(P,Sx,Dx,Tp))}
 // bat
 const bT={};for(const c in bt){const key=(c.length===3?c:c.slice(0,3)) in MOM?MOM[c.length===3?c:c.slice(0,3)]:c;add(bT,key,bt[c])}
 {const [P,Sx,Dx]=series('電瓶');const its=[item('全電瓶',P,Sx,Dx,sum(bt))];
  for(const [k,l,t] of [['S55B24','加強型 S55B24LS/RS',Math.round(sum(b24t))||CFG.bat.s55b24.t],['S55D23','S55D23LMF',null],['SLN','SLN1MF/SLN0MF',Math.round(sum(slnt))||CFG.bat.slnT]]){const [a,b,c]=series(k);its.push(item(l,a,b,c,t))}
  card('bat','電瓶','顆',its,rows(P,Sx,Dx,bT))}
 // chem
 const notAirSt=x=>!(IT.AIRCARE(x)&&x.st);
 const allA={},allT={},dayc={};
 {const its=[];let aP={},aS={},aD={};
  for(const [k,l] of CFG.chem){let [a,b,c]=series(k);if(k==='AIRCARE')b={};its.push(item(l,a,b,c,sum(CT[k])));
   for(const x in a)add(aP,x,a[x]);for(const x in b)add(aS,x,b[x]);for(const x in c)add(aD,x,c[x]);
   const sA=site(k,k==='AIRCARE'?x=>!x.st:null);for(const x in sA)add(allA,x,sA[x]);for(const x in CT[k])add(allT,x,CT[k][x]);
   const dy=dayu(k,k==='AIRCARE'?x=>!x.st:null);for(const x in dy)add(dayc,x,dy[x])}
  {const [a,b,c]=series('補充液');its.push(item('電瓶補充液（不計入）',a,b,c,null))}
  its.unshift(item('全品項',aP,aS,aD,sum(allT)));
  const CTm={};for(const c in allT)add(CTm,MOMg(c),allT[c]);
  card('chem','化學品','瓶',its,rows(aP,aS,aD,CTm))}
 // o3
 {const [P,Sx,Dx]=series('O3');card('o3','O3 空氣清淨機','台',[item('O3',P,Sx,Dx,sum(o3t))],rows(P,Sx,Dx,o3t))}
 // tpms
 const r4=v=>Math.floor(v/4+0.5);
 {const [P,Sx,Dx]=series('TPMS');const tp=rows(P,Sx,Dx,tpt).map(r=>r.slice(0,3).concat([null,null,r[5],r[6],r4(r[3]+r[4])]));
  card('tpms','TPMS 發射器','台份',[{name:'TPMS（台份）',p:null,s:null,day:null,t:sum(tpt),tot:r4(sum(site('TPMS')))}],tp)}
 // brake
 const cum={...octv};{const s=site('劃線盤');for(const k in s)add(cum,k,s[k])}
 {const [P,Sx,Dx]=series('劃線盤');const br=rows(P,Sx,Dx,Tq);for(const r of br){let o=0;for(const k in octv)if(MOMg(k)===r[0])o+=octv[k];r.push(o)}
  card('brake',`劃線盤（${BQ}季目標）`,'片',[{name:monthName(last)+' 月',p:sum(P),s:sum(Sx),day:sum(Dx),t:null},{name:`${BQ}累計`,p:null,s:null,day:null,t:Math.round(sum(Tq)),tot:Math.round(sum(cum))}],br)}
 // sales
 const sumN=(o,f)=>{let s=0;for(const k in o)if(f(k))s+=o[k];return s};
 const stOf=(A,c)=>Object.keys(A).filter(x=>isC3(x)&&MOMg(x)===c);
 const sep=(A,T,Dy,tgtSt=true)=>{const out=[];for(const c of codes){const st=isC3(c);const a=A[c]||0;let t=T&&c in T?T[c]:null;if(t!=null&&isNaN(t))t=null;if(st&&!tgtSt)t=null;const dd=Dy==null?null:(Dy[c]||0);if(st&&a===0&&!t)continue;out.push([c,NM[c],STREG[c],st?'s':'p',a,t,dd])}return out};
 {const ps=[];for(const [k,l] of [['全商品含櫃販','全商品（含櫃販）'],['全商品不含櫃販','全商品（不含櫃販）'],['櫃販','櫃販']]){const A=res[k];ps.push({name:l,p:sumN(A,x=>!isC3(x)),s:sumN(A,isC3),day:null,t:sum(KT[k])})}
  const A=res['全商品含櫃販'],Tg=KT['全商品含櫃販'];
  const sr=plants.map(c=>[c,NM[c],STREG[c],A[c]||0,stOf(A,c).reduce((s,x)=>s+A[x],0),(Tg[c]||0)+stOf(Tg,c).reduce((s,x)=>s+Tg[x],0),null]);
  const sepm={};for(const k of ['全商品不含櫃販','櫃販','全商品含櫃販'])sepm[k]=sep(res[k],KT[k]);
  card('sales','零件銷售','元',ps,sr,{sepm})}
 {const A=res['六類'],Tg=KT['六類'];const sr=plants.map(c=>[c,NM[c],STREG[c],A[c]||0,stOf(A,c).reduce((s,x)=>s+A[x],0),(Tg[c]||0)+stOf(Tg,c).reduce((s,x)=>s+Tg[x],0),null]);
  card('six','六類商品（不含櫃販）','元',[{name:'六類銷售金額',p:sumN(A,x=>!isC3(x)),s:sumN(A,isC3),day:null,t:sum(Tg)}],sr,{sep:sep(A,Tg)})}
 const C={};for(const c of cards)C[c.key]=c;
 C.chem.sep=sep(allA,allT,dayc);
 C.brake.sep=sep(cum,Tq,dayu('劃線盤'),false);
 // ===== X =====
 const NZ=o=>{const r={};if(!o)return r;for(const k in o){const v=o[k];if(v===v&&v)r[k]=v}return r};
 const I=(name,a,t,dd,po)=>({name,a:NZ(a),t:NZ(t),d:dd?NZ(dd):{},po:!!po});
 const X={};
 X.tyre=[I('全輪胎',site('輪胎'),Tp,dayu('輪胎')),I('18吋以上',site('18吋'),t18,dayu('18吋')),I('新超經濟',site('新超經濟'),null,dayu('新超經濟')),I('經濟型',site('經濟型'),null,dayu('經濟型'))];
 X.bat=[I('全電瓶',site('電瓶'),bt,dayu('電瓶')),I('加強型 S55B24LS/RS',site('S55B24'),b24t,dayu('S55B24'),true),I('S55D23LMF',site('S55D23'),null,dayu('S55D23')),I('SLN1MF/SLN0MF',site('SLN'),slnt,dayu('SLN'),true)];
 {const ch=[];const ds={};for(const [k,l] of CFG.chem){const f=k==='AIRCARE'?x=>!x.st:null;const it=I(l,site(k,f),CT[k],dayu(k,f));ch.push(it);for(const x in it.d)add(ds,x,it.d[x])}
  X.chem=[I('全品項',allA,allT,ds)].concat(ch,[I('電瓶補充液（不計入）',site('補充液'),null,dayu('補充液'))])}
 X.o3=[I('O3',site('O3'),o3t,dayu('O3'))];X.tpms=[I('TPMS（顆）',site('TPMS'),tpt,dayu('TPMS'))];
 X.brake=[I(monthName(last)+' 月',site('劃線盤'),null,dayu('劃線盤')),I(`${BQ}累計`,cum,Tq,dayu('劃線盤'),true)];X.brake[1].m=BM.concat([{n:(+monthName(last))+'月',a:{...site('劃線盤')}}]);
 X.sales=[['全商品含櫃販','全商品（含櫃販）'],['全商品不含櫃販','全商品（不含櫃販）'],['櫃販','櫃販']].map(([k,l])=>I(l,res[k],KT[k]));
 X.six=[I('六類銷售金額',res['六類'],KT['六類'])];
 // ===== PTR015：六類重點、人員 =====
 const PR=inp.ptr015;const ph=hdrIdx(PR,r=>S(r[0]).replace(/\s/g,'')==='處理日期');if(ph<0)throw new Error('PTR015 找不到「處理日期」表頭');const pc=cols(PR[ph]);
 const p=[];let plast='';
 for(const r of PR.slice(ph+1)){const f=S(r[pc['據點']]).slice(0,3);const u=U[f];if(!u)continue;const dt=serialToYMD(r[pc['處理日期']]);if(dt>plast)plast=dt;
  p.push({u,st:isC3(f),dt,q:num(r[pc['數量']])||0,amt:num(r[pc['金額(未稅)']])||0,ps:S(r[pc['專員']]),pt:S(r[pc['技術員']]),pn:S(r[pc['零件號碼']]).replace(/^6/,''),c6:S(r[pc['商別']])==='6',rc:S(r[pc['整備區分']]).slice(0,3)})}
 for(const x of p)x.day=x.dt===plast;
 const SX=inp.six;const keyOf={};for(const k in SX.items)for(const pn of SX.items[k])keyOf[pn]=k;const grpOf={};for(const [pn,g] of SX.mp)grpOf[pn]=g;
 const sixA={},oth={};for(const k in SX.items)sixA[k]={};
 for(const x of p){if(!x.c6)continue;const k=keyOf[x.pn];if(k){add(sixA[k],x.u,x.q);continue}const g=grpOf[x.pn];const n=g!=null?SX.gn[g]:'未分類（不在對照表）';(oth[n]=oth[n]||{});add(oth[n],x.u,x.q)}
 const SIX={key:Object.keys(SX.items).map(k=>[k,sixA[k],sixT[k]||{}]),others:Object.entries(oth).map(([n,o])=>[n,sum(o),NZ(o)]).filter(x=>x[1]>0).sort((a,b)=>b[1]-a[1]||(a[0]<b[0]?-1:1))};
 // 人員
 const VIRT=new Set(CFG.virt),JUNK=new Set(CFG.junk);const pid=v=>JUNK.has(v)?'_':VIRT.has(v)?'#':v;
 const m_no=x=>AP.has(x.cat)&&x.rc!=='400'&&x.rc!=='500',m_cnt=x=>x.rc==='400'&&CP.has(x.cat);
 const chemAll=x=>IT['噴油嘴'](x)||IT.TEFI(x)||(IT.AIRCARE(x)&&!x.st)||IT['引擎清洗'](x)||IT['橡塑膠'](x)||IT['玻璃'](x);
 const qd=f=>[d,f,'q'];const SP={
  tyre:[qd(IT['輪胎']),qd(IT['18吋']),qd(IT['新超經濟']),qd(IT['經濟型'])],bat:[qd(IT['電瓶']),qd(IT.S55B24),qd(IT.S55D23),qd(IT.SLN)],
  chem:[qd(chemAll),qd(IT['噴油嘴']),qd(IT.TEFI),qd(x=>IT.AIRCARE(x)&&!x.st),qd(IT['引擎清洗']),qd(IT['橡塑膠']),qd(IT['玻璃']),qd(IT['補充液'])],
  o3:[qd(IT.O3)],tpms:[qd(IT.TPMS)],brake:[qd(IT['劃線盤']),qd(IT['劃線盤'])],
  sales:[[d,x=>m_no(x)||m_cnt(x),'amt'],[d,m_no,'amt'],[d,m_cnt,'amt']],
  six:[[p,x=>x.c6&&x.rc!=='400'&&x.rc!=='500','amt']].concat(Object.keys(SX.items).map(k=>[p,x=>x.c6&&SX.items[k].includes(x.pn),'q']))};
 const AMT=new Set(['sales0','sales1','sales2','six0']);const V={};
 for(const key in SP){V[key]=SP[key].map(([F,m,col],i)=>{const ent={};const amt=col==='amt';
   for(const role of ['ps','pt']){const g={},gd={};for(const x of F){if(!x.u||!m(x))continue;const k=x.u+'\u0001'+pid(x[role]);const v=amt?Math.round(x[col]*100):x[col];add(g,k,v);if(x.day)add(gd,k,v)}
    if(amt){for(const k in g)g[k]/=100;for(const k in gd)gd[k]/=100}
    const R={};for(const k in g){const v=g[k],dv=gd[k]||0;if(Math.abs(v)<1e-9&&Math.abs(dv)<1e-9)continue;const [u,pp]=k.split('\u0001');(R[u]=R[u]||[]).push([pp,rnd(v),rnd(dv)])}
    for(const u in R)R[u].sort((a,b)=>a[0]<b[0]?-1:a[0]>b[0]?1:0).sort((a,b)=>b[1]-a[1]);ent[role]=R}
   if(AMT.has(key+i)){const xa=key==='six'?X.six[0].a:X.sales[i].a;const un={};for(const u in xa){const ps=(ent.ps[u]||[]).reduce((s,r)=>s+r[1],0);un[u]=rnd(xa[u]-ps)}ent.un=un;
    if(key==='sales'&&i<2){const t2={};for(const u in tr)if(u in xa)t2[u]=rnd(tr[u]);ent.tr=t2}}
   return ent})}
 V.brake[1]=V.brake[0];
 const used=new Set();for(const k in V)for(const e of V[k])for(const r of ['ps','pt'])for(const u in e[r])for(const x of e[r][u])used.add(x[0]);
 const EM=inp.emp;const eh=hdrIdx(EM,r=>r.some(c=>S(c)==='姓名'));const ec=cols(EM[eh]);const NMAP={};
 for(const r of EM.slice(eh+1)){const id=S(r[ec['工號']]);if(used.has(id)&&!(id in NMAP))NMAP[id]=S(r[ec['姓名']])}
 const PER={v:V,n:NMAP,pday:plast};
 // ===== 自動核對 =====
 const chk=[];const close=(a,b,t)=>Math.abs(a-b)<=(t||0.5);
 for(const key in X)X[key].forEach((it,i)=>{if(key==='sales'||key==='six')return;const e=V[key][i];if(!e)return;for(const role of ['ps','pt']){for(const u of new Set([...Object.keys(it.a),...Object.keys(e[role])])){const s=(e[role][u]||[]).reduce((s,r)=>s+r[1],0);const want=key==='brake'&&i===1?(X.brake[0].a[u]||0):(it.a[u]||0);if(!close(s,want))chk.push(`${it.name} ${u} ${role==='ps'?'專員':'技師'}加總 ${s} ≠ 實績 ${want}`)}}});
 for(const c of cards){if(c.key==='tpms'||c.key==='brake')continue;const it=c.items[0];const sp=c.sites.reduce((s,r)=>s+(r[3]||0)+(r[4]||0),0);if(!close(sp,it.p+it.s,1))chk.push(`${c.title} 各廠加總 ${sp} ≠ 合計 ${it.p+it.s}`)}
 if(plast&&plast>last)err.push(`PTR007 只到 ${last}，但 PTR015 已經到 ${plast}：PTR007 可能沒上傳到，或下載成「統計表」，請上傳 PTR007P1 明細`);else if(last.slice(0,7)!==plast.slice(0,7))err.push(`PTR007 資料月份（${last}）和 PTR015（${plast}）不同月`);
 const ymT=(S(TS[0]&&TS[0][0]).match(/(\d{4})年(\d{1,2})月/)||[]);if(ymT[1]&&(+ymT[2]!==+last.slice(5,7)))err.push(`目標檔是 ${ymT[1]} 年 ${ymT[2]} 月，資料是 ${last.slice(0,7)}`);
 const D={date:last.replace(/-/g,'/'),month:`${last.slice(0,4)} 年 ${+last.slice(5,7)} 月`,workdays:[wdE,wdT],cards};
 const hist2={...hist,[last.slice(0,7)]:site('劃線盤')};
 return {D,X,SIX,NM,MOMS,STREG,EXP:wdT?wdE/wdT:1,PER,BQ,hist:hist2,tgtMonth:(ymT[1]?ymT[1]+'-'+String(ymT[2]).padStart(2,'0'):''),err,warn,chk:chk.concat(err.length?[]:[]),uniq:[...new Set(warn)]};
}
function monthName(ymd){return String(+ymd.slice(5,7))}
const api={compute,CFG};
if(typeof module!=='undefined')module.exports=api;else root.TMCALC=api;
})(this);
