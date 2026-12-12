/* 桃苗零件實績：GitHub 自動計算。讀「上傳報表」資料夾 → 計算＋核對 → 產生 docs/index.html、docs/data.json */
'use strict';
const fs=require('fs'),path=require('path'),cp=require('child_process');
const XLSX=require('xlsx');
const ROOT=path.resolve(__dirname,'..');
const TMCALC=require('./engine.js');
const IN=path.join(ROOT,'上傳報表'),STATE=path.join(ROOT,'ci','state.json'),TPL=path.join(ROOT,'ci','template.html'),OUT=path.join(ROOT,'docs');
const rows=(wb,n)=>XLSX.utils.sheet_to_json(wb.Sheets[n],{header:1,raw:true,defval:null});
const S=v=>v==null?'':String(v).replace(/\s/g,'');
function classify(buf){const head=XLSX.read(buf,{type:'buffer',sheetRows:30});const names=head.SheetNames;
 if(names.includes('當月零件銷售目標')){const want=['當月零件銷售目標','工作日檔','加強電瓶','劃線盤'].filter(n=>names.includes(n));const wb=XLSX.read(buf,{type:'buffer',sheets:want});const o={};for(const n of want)o[n]=rows(wb,n);
  const t=S(o['當月零件銷售目標'][0]&&o['當月零件銷售目標'][0][0]).match(/(\d{4})年(\d{1,2})月/);return {kind:'tgt',data:o,label:'每月目標檔'+(t?`（${t[1]} 年 ${t[2]} 月）`:''),ym:t?t[1]+'-'+t[2].padStart(2,'0'):''}}
 if(names.includes('銷售目標')){const wb=XLSX.read(buf,{type:'buffer',sheets:['銷售目標']});const r=rows(wb,'銷售目標');const t=S(r[0]&&r[0][0]).match(/(\d{4})年(\d{1,2})月份各廠零件銷/);if(t)return {kind:'tgt',data:{'當月零件銷售目標':r},label:`每月目標通報（${t[1]} 年 ${t[2]} 月）`,ym:t[1]+'-'+t[2].padStart(2,'0')}}
 if(names.includes('8_ 轉送匯整')){let wd=null;for(const n of names){const rr=rows(head,n);for(const r of rr.slice(0,8)){if(!r)continue;const at=k=>{const i=r.findIndex(c=>S(c)===k);return i<0?null:r.slice(i+1).find(c=>c!==null&&c!==undefined&&S(c)!=='')};const e=at('工作天：')??at('已工作天數：'),t=at('應工作天：')??at('應工作天數：');if(e!=null&&t!=null&&isFinite(+e)&&isFinite(+t)){let dt=at('日期：');if(typeof dt==='number'){const d=new Date(Math.round((dt-25569)*864e5));dt=d.toISOString().slice(0,10).replace(/-/g,'/')}wd={e:Math.round(+e*100)/100,t:Math.round(+t*100)/100,date:dt?S(dt):''};break}}if(wd)break}
  const d=rows(XLSX.read(buf,{type:'buffer',sheets:['8_ 轉送匯整']}),'8_ 轉送匯整');d.wd=wd;return {kind:'trans',data:d,label:'鈑噴轉送匯整表'+(wd?`（工作天 ${wd.e} / ${wd.t}）`:'')}}
 const a=rows(head,names[0]);const has=k=>a.some(r=>r&&r.some(c=>S(c)===k));
 const full=()=>XLSX.read(buf,{type:'buffer'});
 if(!has('發票異動日')&&a.some(r=>r&&r.some(c=>/PTR007/.test(String(c==null?'':c)))))throw new Error('這是 PTR007「統計表」，不是明細；請改下載 PTR007P1 明細');if(has('發票異動日')&&has('據點')){const wb=full();return {kind:'ptr007',data:wb.SheetNames.map(n=>rows(wb,n)),label:'PTR007 明細表'}}
 if(has('SUMAMT'))return {kind:'srp801',data:rows(full(),names[0]),label:'SRP801 零件整備區分報表'};
 if(has('處理日期'))return {kind:'ptr015',data:rows(full(),names[0]),label:'PTR015 明細'};
 if(has('廠別歸屬'))return {kind:'map',data:rows(full(),names[0]),label:'廠別對應表'};
 if(has('姓名')&&has('工號'))return {kind:'emp',data:rows(full(),names[0]),label:'員工判別'};
 return null}
function walk(d){let o=[];if(!fs.existsSync(d))return o;for(const n of fs.readdirSync(d)){const p=path.join(d,n);const st=fs.statSync(p);if(st.isDirectory())o=o.concat(walk(p));else o.push(p)}return o}
function gitTime(p){try{return +cp.execFileSync('git',['log','-1','--format=%ct','--',p],{cwd:ROOT,stdio:['ignore','pipe','ignore']}).toString().trim()||0}catch(e){return 0}}
const pad=x=>x.trim().split('/').map((v,i)=>i?v.padStart(2,'0'):v).join('/');
function p7range(data){for(const sh of data){for(const row of sh.slice(0,12)){for(const c of row||[]){const m=String(c||'').match(/日結日期[：:]\s*(\d{4}\/\d{1,2}\/\d{1,2})\s*~\s*(\d{4}\/\d{1,2}\/\d{1,2})/);if(m)return [pad(m[1]),pad(m[2])]}}}return null}
function setStatus(line){const rp=path.join(ROOT,'README.md');let r=fs.readFileSync(rp,'utf8');const blk='<!--STATUS-->\n'+line+'\n<!--/STATUS-->';if(/<!--STATUS-->[\s\S]*?<!--\/STATUS-->/.test(r))r=r.replace(/<!--STATUS-->[\s\S]*?<!--\/STATUS-->/,blk);else r=blk+'\n\n'+r;fs.writeFileSync(rp,r)}
if(process.argv[2]==='--busy'){setStatus('# ⏳ 更新中…請 3 分鐘後重新整理這一頁');process.exit(0)}
function nowTW(){const t=new Date(Date.now()+8*3600e3);return `${t.getUTCFullYear()}/${t.getUTCMonth()+1}/${t.getUTCDate()} ${String(t.getUTCHours()).padStart(2,'0')}:${String(t.getUTCMinutes()).padStart(2,'0')}`}
function main(){
 const state=JSON.parse(fs.readFileSync(STATE,'utf8'));const F=state.FIX;
 const files=walk(IN).filter(p=>/\.xlsx?$/i.test(p)&&!path.basename(p).startsWith('~$'));
 const rel=p=>path.relative(IN,p).split(path.sep).join('/');
 const log=[];const bad=[];const got={ptr007:[]};
 for(const p of files){let c=null;try{c=classify(fs.readFileSync(p))}catch(e){log.push('✗ '+rel(p)+'：讀不到（'+e.message+'）');if(/統計表/.test(e.message))bad.push(rel(p)+'：'+e.message);continue}
  if(!c){log.push('－ '+rel(p)+'：不是需要的報表，略過');continue}
  const t=gitTime(p);const ent={p,name:rel(p),c,t};
  if(c.kind==='ptr007'){ent.r=p7range(c.data);got.ptr007.push(ent);continue}
  const o=got[c.kind];if(o){const keep=(c.ym||'')>(o.c.ym||'')||((c.ym||'')===(o.c.ym||'')&&t>=o.t);log.push('－ '+(keep?o.name:ent.name)+'：'+c.label+'有兩份，用較新的「'+(keep?ent.name:o.name)+'」');if(!keep)continue}
  got[c.kind]=ent}
 // PTR007：只用最新月份；被別份完全涵蓋的舊檔略過
 let p7=got.ptr007;const ymOf=e=>e.r?e.r[1].slice(0,7):'';const lastYm=p7.map(ymOf).sort().pop()||'';
 p7=p7.filter(e=>{if(e.r&&ymOf(e)!==lastYm){log.push('－ '+e.name+'：PTR007 是 '+ymOf(e)+'（不是最新月份），略過');return false}return true});
 p7=p7.filter(e=>{if(!e.r)return true;const big=p7.find(o=>o!==e&&o.r&&o.r[0]<=e.r[0]&&o.r[1]>=e.r[1]&&(o.r[0]<e.r[0]||o.r[1]>e.r[1]||o.t>e.t||(o.t===e.t&&o.name>e.name)));if(big){log.push('－ '+e.name+'：日期已包含在「'+big.name+'」裡，略過');return false}return true});
 for(const e of p7)log.push('✓ '+e.name+'：PTR007 明細表'+(e.r?`（${e.r[0]}～${e.r[1]}）`:''));
 for(const k of ['srp801','ptr015','trans','tgt','map','emp'])if(got[k])log.push('✓ '+got[k].name+'：'+got[k].c.label);
 const res={ok:false,time:nowTW(),log,err:[],chk:[],warn:[]};
 const miss=[['srp801','SRP801'],['ptr015','PTR015'],['trans','鈑噴轉送匯整表']].filter(([k])=>!got[k]).map(x=>x[1]);if(!p7.length)miss.unshift('PTR007 明細表');
 if(miss.length){res.err.push('還缺：'+miss.join('、'));return res}
 const inp={ptr007:p7.flatMap(x=>x.c.data),srp801:got.srp801.c.data,ptr015:got.ptr015.c.data,trans:got.trans.c.data,wd:got.trans.c.data.wd||null,
  map:got.map?got.map.c.data:F.map,emp:got.emp?got.emp.c.data:F.emp,tgt:got.tgt?Object.assign({},F.tgt,got.tgt.c.data):F.tgt,six:F.six,hist:F.hist||{}};
 let o;try{o=TMCALC.compute(inp)}catch(e){res.err.push('無法計算：'+e.message);return res}
 const rng=p7.filter(e=>e.r).map(e=>[e.name,e.r[0],e.r[1]]);for(const e of p7)if(!e.r)o.uniq.push(`「${e.name}」看不到日結日期，無法檢查是否重複`);
 rng.sort((p,q)=>p[1]<q[1]?-1:1);const nx=d=>{const t=new Date(d.replace(/\//g,'-')+'T00:00:00Z');t.setUTCDate(t.getUTCDate()+1);return t.toISOString().slice(0,10).replace(/-/g,'/')};
 const ym=o.D.date.slice(0,7);if(rng.length&&rng[0][1]!==ym+'/01')o.err.push(`PTR007 少了月初：最早只到 ${rng[0][1]}，要從 ${ym}/01 開始`);
 for(let i=1;i<rng.length;i++){if(rng[i][1]<=rng[i-1][2])o.err.push(`PTR007「${rng[i-1][0]}」和「${rng[i][0]}」日結日期重疊（${rng[i][1]}），會重複計算，請刪掉其中一份`);else if(rng[i][1]!==nx(rng[i-1][2])){const pv=new Date(rng[i][1].replace(/\//g,'-')+'T00:00:00Z');pv.setUTCDate(pv.getUTCDate()-1);o.err.push(`PTR007 缺 ${nx(rng[i-1][2])}～${pv.toISOString().slice(0,10).replace(/-/g,'/')} 的資料，請補上傳`)}}
 const tgtYm=got.tgt?got.tgt.c.ym:F.tgtMonth;
 if(tgtYm&&tgtYm!==ym.replace('/','-'))o.err.push(`每月目標是 ${tgtYm}，資料是 ${ym}：新月份請把當月的目標檔（零件及輪胎銷售目標通報）上傳到 05 資料夾`);
 res.err=bad.concat(o.err);res.chk=o.chk;res.warn=o.uniq;res.date=o.D.date;res.wd=o.D.workdays;
 if(res.err.length||o.chk.length)return res;
 const fix={map:inp.map,emp:inp.emp,tgt:inp.tgt,six:F.six,hist:o.hist,tgtMonth:tgtYm};
 const files2=[...p7.map(x=>x.name),...['srp801','ptr015','trans','tgt','map','emp'].filter(k=>got[k]).map(k=>got[k].name)];
 const tm={D:o.D,X:o.X,SIX:o.SIX,NM:o.NM,MOMS:o.MOMS,STREG:o.STREG,EXP:o.EXP,PER:o.PER,BQ:o.BQ,FIX:fix,meta:{updated:res.time,files:files2,auto:true}};
 res.ok=true;res.tm=tm;return res}
const res=main();
fs.mkdirSync(OUT,{recursive:true});
const status={ok:res.ok,time:res.time,date:res.date||'',wd:res.wd||null,log:res.log,err:res.err,chk:res.chk.slice(0,30),warn:[...new Set(res.warn)].slice(0,20)};
let md=`# 最新一次自動更新：${res.ok?'✅ 成功':'❌ 沒有發布'}\n\n時間：${res.time}（台灣時間）${res.date?`　資料日：${res.date}`:''}\n\n`;
if(!res.ok)md+='**這次沒有更新網址，網址仍顯示上一次成功的資料。** 請照下面紅字處理後重新上傳。\n\n';
if(status.err.length)md+='## 要處理的問題\n'+status.err.map(e=>'- '+e).join('\n')+'\n\n';
if(status.chk.length)md+='## 核對沒過\n'+status.chk.map(e=>'- '+e).join('\n')+'\n\n';
if(status.warn.length)md+='## 提醒\n'+status.warn.map(e=>'- '+e).join('\n')+'\n\n';
md+='## 讀到的檔案\n'+status.log.map(e=>'- '+e).join('\n')+'\n';
fs.writeFileSync(path.join(ROOT,'更新結果.md'),md);
{const mmdd=t=>{const m=String(t||'').match(/^\d{4}\/(\d{1,2})\/(\d{1,2})(.*)$/);return m?`${m[1]}/${m[2]}${m[3]}`:t};
 const why=(status.err[0]||(status.chk.length?'數字核對沒過：'+status.chk[0]:'')||'').replace(/\|/g,'／');
 const line=res.ok?`# ✅ 更新成功　${mmdd(res.time)}　｜　資料日 ${mmdd(res.date)}`:`# ❌ 更新失敗（${mmdd(res.time)}）\n**原因：${why}**　網址仍是上一次的資料。[看詳細](更新結果.md)`;
 setStatus(line)}
if(res.ok){
 const tm=res.tm;const j=JSON.stringify(tm);
 fs.writeFileSync(path.join(OUT,'data.json'),j);
 const tpl=fs.readFileSync(TPL,'utf8');
 const html=tpl.replace(/(<script id="tmdata" type="application\/json">)[\s\S]*?(<\/script>)/,(m,a,b)=>a+j.replace(/</g,'\\u003c')+b);
 fs.writeFileSync(path.join(OUT,'index.html'),html);
 const st=JSON.parse(fs.readFileSync(STATE,'utf8'));st.FIX=tm.FIX;st.last={date:tm.D.date,updated:tm.meta.updated};fs.writeFileSync(STATE,JSON.stringify(st));
}
fs.writeFileSync(path.join(OUT,'status.json'),JSON.stringify(status));
console.log(md);
process.exitCode=0;
